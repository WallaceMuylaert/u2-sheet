/**
 * Grava um arquivo composto (OLE / Compound File Binary, versão 3, setores de 512 bytes): o envelope dos
 * .xls e dos pacotes do Office cifrados com senha. A leitura fica em `lerFluxoOle` (xls.ts).
 */
export interface EntradaOle {
  nome: string;
  /** Fluxo (bytes) ou pasta (filhos). */
  dados?: Uint8Array;
  filhos?: EntradaOle[];
}

const SETOR = 512;
const MINI = 64;
const CORTE = 4096;
const LIVRE = 0xffffffff;
const FIM = 0xfffffffe;
const FAT = 0xfffffffd;

interface No {
  nome: string;
  tipo: 1 | 2 | 5; // pasta, fluxo, raiz
  dados: Uint8Array;
  filhos: No[];
  id: number;
  esquerda: number;
  direita: number;
  filho: number;
  inicio: number;
}

/** Ordem do diretório: primeiro o tamanho do nome, depois o nome em maiúsculas. */
const comparar = (a: No, b: No): number => a.nome.length - b.nome.length || (a.nome.toUpperCase() < b.nome.toUpperCase() ? -1 : a.nome.toUpperCase() > b.nome.toUpperCase() ? 1 : 0);

export function escreverOle(raiz: EntradaOle[]): Uint8Array {
  const nos: No[] = [];
  const novo = (e: EntradaOle | null, tipo: 1 | 2 | 5): No => {
    const n: No = { nome: e?.nome ?? "Root Entry", tipo, dados: e?.dados ?? new Uint8Array(0), filhos: [], id: nos.length, esquerda: LIVRE, direita: LIVRE, filho: LIVRE, inicio: FIM };
    if (n.nome.length > 31) throw new Error(`Nome longo demais no arquivo composto: ${n.nome}`);
    nos.push(n);
    for (const f of e?.filhos ?? []) n.filhos.push(novo(f, f.filhos ? 1 : 2));
    return n;
  };
  const r = novo({ nome: "Root Entry", filhos: raiz }, 5);
  // irmãos numa árvore binária equilibrada (todos pretos: os leitores aceitam)
  const arvore = (lista: No[]): number => {
    if (!lista.length) return LIVRE;
    const m = lista.length >> 1;
    const n = lista[m]!;
    n.esquerda = arvore(lista.slice(0, m));
    n.direita = arvore(lista.slice(m + 1));
    return n.id;
  };
  for (const n of nos) n.filho = arvore([...n.filhos].sort(comparar));

  // fluxos pequenos vão no mini fluxo (blocos de 64 bytes), guardado como os dados da raiz
  const pequenos = nos.filter((n) => n.tipo === 2 && n.dados.length < CORTE);
  const miniFat: number[] = [];
  const partesMini: Uint8Array[] = [];
  for (const n of pequenos) {
    if (!n.dados.length) continue;
    const k = Math.ceil(n.dados.length / MINI);
    n.inicio = miniFat.length;
    for (let i = 0; i < k; i++) miniFat.push(i === k - 1 ? FIM : miniFat.length + 1);
    const p = new Uint8Array(k * MINI);
    p.set(n.dados);
    partesMini.push(p);
  }
  const miniFluxo = new Uint8Array(miniFat.length * MINI);
  partesMini.reduce((o, p) => (miniFluxo.set(p, o), o + p.length), 0);
  r.dados = miniFluxo;

  // setores comuns: os fluxos grandes, o mini fluxo, a mini FAT e o diretório
  const fat: number[] = [];
  const conteudo: Uint8Array[] = [];
  const guardar = (b: Uint8Array): number => {
    if (!b.length) return FIM;
    const k = Math.ceil(b.length / SETOR);
    const inicio = fat.length;
    for (let i = 0; i < k; i++) fat.push(i === k - 1 ? FIM : fat.length + 1);
    const p = new Uint8Array(k * SETOR);
    p.set(b);
    conteudo.push(p);
    return inicio;
  };
  for (const n of nos) if (n.tipo === 2 && n.dados.length >= CORTE) n.inicio = guardar(n.dados);
  r.inicio = guardar(miniFluxo);
  const mf = new Uint8Array(miniFat.length * 4);
  miniFat.forEach((x, i) => new DataView(mf.buffer).setUint32(i * 4, x, true));
  const inicioMiniFat = miniFat.length ? guardar(mf) : FIM;
  const setoresMiniFat = Math.ceil(mf.length / SETOR);

  const dir = new Uint8Array(Math.ceil(nos.length / 4) * 4 * 128);
  const dv = new DataView(dir.buffer);
  for (let i = nos.length; i < dir.length / 128; i++) {
    dv.setUint32(i * 128 + 0x44, LIVRE, true);
    dv.setUint32(i * 128 + 0x48, LIVRE, true);
    dv.setUint32(i * 128 + 0x4c, LIVRE, true);
  }
  for (const n of nos) {
    const o = n.id * 128;
    for (let i = 0; i < n.nome.length; i++) dv.setUint16(o + i * 2, n.nome.charCodeAt(i), true);
    dv.setUint16(o + 0x40, (n.nome.length + 1) * 2, true);
    dir[o + 0x42] = n.tipo;
    dir[o + 0x43] = 1; // preto
    dv.setUint32(o + 0x44, n.esquerda, true);
    dv.setUint32(o + 0x48, n.direita, true);
    dv.setUint32(o + 0x4c, n.filho, true);
    dv.setUint32(o + 0x74, n.tipo === 1 ? 0 : n.tipo === 5 && !n.dados.length ? FIM : n.inicio, true);
    dv.setUint32(o + 0x78, n.tipo === 1 ? 0 : n.dados.length, true);
  }
  const inicioDir = guardar(dir);

  // a FAT descreve também os próprios setores e os da DIFAT (acima de 109 setores de FAT, a lista continua na DIFAT)
  let setoresFat = 0;
  let setoresDifat = 0;
  for (;;) {
    const difat = Math.max(0, Math.ceil((setoresFat - 109) / 127));
    const precisa = Math.ceil((fat.length + setoresFat + difat) / (SETOR / 4));
    if (precisa <= setoresFat && difat === setoresDifat) break;
    setoresFat = Math.max(precisa, setoresFat);
    setoresDifat = Math.max(0, Math.ceil((setoresFat - 109) / 127));
  }
  const inicioFat = fat.length;
  for (let i = 0; i < setoresFat; i++) fat.push(FAT);
  const inicioDifat = fat.length;
  for (let i = 0; i < setoresDifat; i++) fat.push(0xfffffffc);
  const tabela = new Uint8Array(setoresFat * SETOR).fill(0xff);
  fat.forEach((x, i) => new DataView(tabela.buffer).setUint32(i * 4, x, true));
  const difat = new Uint8Array(setoresDifat * SETOR).fill(0xff);
  for (let k = 0; k < setoresDifat; k++) {
    const d = new DataView(difat.buffer, k * SETOR, SETOR);
    for (let j = 0; j < 127; j++) {
      const i = 109 + k * 127 + j;
      if (i < setoresFat) d.setUint32(j * 4, inicioFat + i, true);
    }
    d.setUint32(508, k + 1 < setoresDifat ? inicioDifat + k + 1 : FIM, true);
  }

  const cab = new Uint8Array(SETOR);
  const c = new DataView(cab.buffer);
  cab.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  c.setUint16(0x18, 0x3e, true);
  c.setUint16(0x1a, 3, true);
  c.setUint16(0x1c, 0xfffe, true);
  c.setUint16(0x1e, 9, true);
  c.setUint16(0x20, 6, true);
  c.setUint32(0x2c, setoresFat, true);
  c.setUint32(0x30, inicioDir, true);
  c.setUint32(0x38, CORTE, true);
  c.setUint32(0x3c, inicioMiniFat, true);
  c.setUint32(0x40, setoresMiniFat, true);
  c.setUint32(0x44, setoresDifat ? inicioDifat : FIM, true);
  c.setUint32(0x48, setoresDifat, true);
  for (let i = 0; i < 109; i++) c.setUint32(0x4c + i * 4, i < setoresFat ? inicioFat + i : LIVRE, true);

  const total = SETOR + conteudo.reduce((n, p) => n + p.length, 0) + tabela.length + difat.length;
  const saida = new Uint8Array(total);
  saida.set(cab);
  let o = SETOR;
  for (const p of conteudo) {
    saida.set(p, o);
    o += p.length;
  }
  saida.set(tabela, o);
  saida.set(difat, o + tabela.length);
  return saida;
}

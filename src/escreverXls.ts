import { codificarFormula } from "./codificarFormula";
import { INDEXADAS } from "./cores";
import { chave, type Aba, type Celula, type Estilo, type Planilha } from "./model";
import { FORMATOS_EMBUTIDOS } from "./numfmt";
import { escreverOle } from "./ole";
import { BORDAS, ERROS } from "./xls";

/**
 * Grava em .xls (Excel 97–2003, BIFF8): valores, textos, fórmulas (com o resultado salvo; as que o formato antigo
 * não tem vão só com o valor), fontes, cores, formatos de número, bordas, preenchimento, alinhamento, larguras,
 * alturas, linhas e colunas ocultas, mesclagens e painéis congelados. O .xls vai até 65536 linhas e 256 colunas.
 * Gráficos, imagens, formas, tabelas, validação e formatação condicional ficam de fora (ver `perdasNoXls`).
 */

const MAX_LINHAS = 65536;
const MAX_COLUNAS = 256;

class Saida {
  readonly partes: number[] = [];
  get tamanho(): number {
    return this.partes.length;
  }
  registro(tipo: number, dados: number[]): void {
    // registros maiores que 8224 bytes continuam em CONTINUE (a SST tem escritor próprio)
    for (let o = 0; o === 0 || o < dados.length; o += 8224) this.partes.push(...u16(o === 0 ? tipo : 0x003c), ...u16(Math.min(8224, dados.length - o)), ...dados.slice(o, o + 8224));
  }
}
const u16 = (n: number): number[] => [n & 0xff, (n >> 8) & 0xff];
const u32 = (n: number): number[] => [n & 0xff, (n >>> 8) & 0xff, (n >>> 16) & 0xff, (n >>> 24) & 0xff];
const f64 = (n: number): number[] => [...new Uint8Array(new Float64Array([n]).buffer)];
/** Texto com 1 byte de tamanho (nomes de fonte e de aba), sempre em UTF-16. */
const texto8 = (s: string): number[] => {
  const t = s.slice(0, 255);
  return [t.length, 1, ...[...t].flatMap((ch) => u16(ch.charCodeAt(0)))];
};
/** Texto com 2 bytes de tamanho (formatos, SST, resultado de fórmula), sempre em UTF-16. */
const texto16 = (s: string): number[] => {
  const t = s.slice(0, 32767);
  return [...u16(t.length), 1, ...[...t].flatMap((ch) => u16(ch.charCodeAt(0)))];
};

/** Paleta de 56 cores (índices 8 a 63): as cores usadas entram nos lugares, as que sobram vão para a mais parecida. */
class Paleta {
  readonly cores: string[] = Array.from({ length: 56 }, (_, i) => (INDEXADAS[8 + i] ?? "#000000").toUpperCase());
  readonly #proprias = new Map<string, number>();
  #proxima = 0;
  indice(hex: string | null | undefined): number | null {
    if (!hex) return null;
    const h = hex.toUpperCase();
    const ja = this.cores.indexOf(h);
    if (ja >= 0) return ja + 8;
    const p = this.#proprias.get(h);
    if (p !== undefined) return p;
    if (this.#proxima < 56) {
      // ocupa os lugares do fim (as cores menos usadas da paleta padrão)
      const i = 55 - this.#proxima++;
      this.cores[i] = h;
      this.#proprias.set(h, i + 8);
      return i + 8;
    }
    const rgb = (x: string): number[] => [1, 3, 5].map((k) => parseInt(x.slice(k, k + 2), 16));
    const [r, g, b] = rgb(h);
    let melhor = 8;
    let dist = Infinity;
    this.cores.forEach((c, i) => {
      const [x, y, z] = rgb(c);
      const d = (x! - r!) ** 2 + (y! - g!) ** 2 + (z! - b!) ** 2;
      if (d < dist) [dist, melhor] = [d, i + 8];
    });
    return melhor;
  }
}

const HORIZ_XLS: Record<string, number> = { general: 0, left: 1, center: 2, right: 3, fill: 4, justify: 5, centerContinuous: 6, distributed: 7 };
const VERT_XLS: Record<string, number> = { top: 0, center: 1, bottom: 2, justify: 3, distributed: 4 };

/** O que a planilha tem e o .xls do U2 não grava (para avisar antes de salvar). */
export function perdasNoXls(p: Planilha): string[] {
  const r = new Set<string>();
  if (p.macrosProprias?.length) r.add("macros do U2");
  for (const a of p.abas) {
    if (a.linhas > MAX_LINHAS || a.colunas > MAX_COLUNAS) r.add("linhas depois da 65536 ou colunas depois da IV");
    if (a.graficos?.length) r.add("gráficos");
    if (a.imagens?.length) r.add("imagens");
    if (a.preservado?.formas?.length) r.add("formas");
    if (a.controles?.length) r.add("botões, controles giratórios e barras de rolagem");
    if (a.tabelas?.length) r.add("o estilo das tabelas");
    if (a.validacoes?.length) r.add("validação de dados");
    if (a.condicionais?.length) r.add("formatação condicional");
    if (a.comentarios?.size) r.add("notas");
    if (a.links?.size) r.add("links");
    if (a.preservado?.sparklines?.length) r.add("minigráficos");
    if (a.cenarios) r.add("cenários");
    if (a.tabelasDeDados?.length) r.add("tabelas de dados (ficam os resultados)");
  }
  if (p.macros) r.add("macros");
  if (p.estilos.some((e) => e.caixa)) r.add("caixas de seleção (ficam VERDADEIRO e FALSO)");
  return [...r];
}

export function escreverXls(p: Planilha): Uint8Array {
  const abas = p.abas.length ? p.abas : [];
  const paleta = new Paleta();
  // ---- textos compartilhados
  const sst: string[] = [];
  const indiceSst = new Map<string, number>();
  let totalTextos = 0;
  const textoDaSst = (t: string): number => {
    totalTextos++;
    let i = indiceSst.get(t);
    if (i === undefined) {
      i = sst.length;
      sst.push(t);
      indiceSst.set(t, i);
    }
    return i;
  };
  // ---- fontes, formatos e XFs (um XF por estilo usado)
  const fontes: number[][] = [];
  const indiceFonte = new Map<string, number>();
  const fonte = (e: Estilo): number => {
    const cor = e.corAutomatica ? 0x7fff : (paleta.indice(e.cor) ?? 0x7fff);
    const dados = [...u16(Math.round((e.tamanho || 11) * 20)), ...u16((e.italico ? 0x02 : 0) | (e.tachado ? 0x08 : 0)), ...u16(cor), ...u16(e.negrito ? 700 : 400), ...u16(e.posicao === "sobrescrito" ? 1 : e.posicao ? 2 : 0), e.sublinhado ? (e.sublinhadoDuplo ? 2 : 1) : 0, 0, 0, 0, ...texto8(e.fonte || "Calibri")];
    const k = dados.join(",");
    let i = indiceFonte.get(k);
    if (i === undefined) {
      i = fontes.length;
      fontes.push(dados);
      indiceFonte.set(k, i);
    }
    return i;
  };
  const base = p.estilos[0]!;
  fonte(base);
  const formatos = new Map<string, number>();
  const embutidos = new Map(Object.entries(FORMATOS_EMBUTIDOS).map(([id, f]) => [f, Number(id)]));
  const formato = (f: string): number => {
    if (!f || f === "General") return 0;
    const e = embutidos.get(f);
    if (e !== undefined) return e;
    let i = formatos.get(f);
    if (i === undefined) {
      i = 164 + formatos.size;
      formatos.set(f, i);
    }
    return i;
  };
  const usados = new Set<number>([0]);
  for (const a of abas) for (const c of a.celulas.values()) usados.add(c.estilo);
  const xfDe = new Map<number, number>();
  const xfs: number[][] = [];
  const xf = (e: Estilo): number[] => {
    const ifnt = fonte(e);
    const ifmt = formato(e.formato);
    const al = (HORIZ_XLS[e.alinhamentoH] ?? 0) | (e.quebra ? 0x08 : 0) | ((VERT_XLS[e.alinhamentoV] ?? 2) << 4);
    const trot = e.rotacao === 255 ? 255 : e.rotacao && e.rotacao > 0 ? e.rotacao : e.rotacao && e.rotacao < 0 ? 90 - e.rotacao : 0;
    const estiloBorda = (b?: { estilo: string } | undefined): number => (b ? Math.max(0, BORDAS.indexOf(b.estilo)) || 1 : 0);
    const corBorda = (b?: { cor: string } | undefined): number => (b ? (paleta.indice(b.cor) ?? 8) : 0);
    const { esq, dir, cima, baixo } = e.bordas;
    const b1 = estiloBorda(esq) | (estiloBorda(dir) << 4) | (estiloBorda(cima) << 8) | (estiloBorda(baixo) << 12) | (corBorda(esq) << 16) | (corBorda(dir) << 23);
    const fundo = paleta.indice(e.fundo ?? null);
    const b2 = corBorda(cima) | (corBorda(baixo) << 7) | (fundo !== null ? 1 << 26 : 0);
    const cores = (fundo ?? 64) | (65 << 7);
    // a fonte 4 não existe no .xls: as de índice 4 em diante andam uma casa
    return [...u16(ifnt >= 4 ? ifnt + 1 : ifnt), ...u16(ifmt), ...u16(0x0001), al, trot, Math.min(15, e.recuo ?? 0), 0xf8, ...u32(b1 >>> 0), ...u32(b2 >>> 0), ...u16(cores)];
  };
  for (const i of [...usados].sort((a, b) => a - b)) {
    const e = p.estilos[i];
    if (!e) continue;
    xfDe.set(i, 15 + xfs.length);
    xfs.push(xf(e));
  }
  const ixfe = (c: Celula | undefined): number => xfDe.get(c?.estilo ?? 0) ?? 15;

  // ---- abas
  const nomes = abas.map((a) => a.nome);
  const ctxFormula = { b8: true, aba: (n: string): number | null => { const i = nomes.findIndex((x) => x.toLowerCase() === n.toLowerCase()); return i >= 0 ? i : null; } };
  const corpos = abas.map((aba) => corpoDaAba(aba, p, ixfe, textoDaSst, ctxFormula));

  // ---- pasta (globais), com a posição de cada aba preenchida no fim
  const g = new Saida();
  g.registro(0x0809, [...u16(0x0600), ...u16(0x0005), ...u16(0x0dbb), ...u16(0x07cc), ...u32(0), ...u32(0x0106)]);
  g.registro(0x0042, u16(1200)); // CODEPAGE: UTF-16
  g.registro(0x003d, [...u16(0), ...u16(0), ...u16(0x3a5c), ...u16(0x23be), ...u16(0x0038), ...u16(0), ...u16(0), ...u16(1), ...u16(600)]); // WINDOW1
  g.registro(0x0022, u16(0)); // DATEMODE: 1900
  // fontes: as 4 primeiras e depois as outras (o .xls pula a de índice 4)
  const lista = fontes.length >= 4 ? fontes : [...fontes, ...Array.from({ length: 4 - fontes.length }, () => fontes[0]!)];
  for (const f of lista) g.registro(0x0031, f);
  for (const [f, id] of formatos) g.registro(0x041e, [...u16(id), ...texto16(f)]);
  // 15 XFs de estilo e depois os das células
  const xfEstilo = [...u16(0), ...u16(0), ...u16(0xfff5), 0x20, 0, 0, 0xf4, ...u32(0), ...u32(0), ...u16(0x20c0)];
  for (let i = 0; i < 15; i++) g.registro(0x00e0, xfEstilo);
  for (const x of xfs) g.registro(0x00e0, x);
  g.registro(0x0293, [...u16(0x8000), 0, 0xff]); // STYLE: Normal
  g.registro(0x0092, [...u16(56), ...paleta.cores.flatMap((c) => [1, 3, 5].map((k) => parseInt(c.slice(k, k + 2), 16)).concat(0))]); // PALETTE
  const posBoundsheet: number[] = [];
  abas.forEach((a) => {
    posBoundsheet.push(g.tamanho + 4);
    g.registro(0x0085, [...u32(0), a.oculta === "veryHidden" ? 2 : a.oculta ? 1 : 0, 0, ...texto8(a.nome.slice(0, 31))]);
  });
  // referências a outras abas (Plan2!A1): o próprio arquivo e uma entrada por aba
  g.registro(0x01ae, [...u16(abas.length), ...u16(0x0401)]);
  g.registro(0x0017, [...u16(abas.length), ...abas.flatMap((_, i) => [...u16(0), ...u16(i), ...u16(i)])]);
  escreverSst(g, sst, totalTextos);
  g.registro(0x000a, []);

  // ---- junta: globais e as abas, com a posição de cada BOF nos BOUNDSHEET
  const todos = [...g.partes];
  let pos = todos.length;
  corpos.forEach((c, i) => {
    const o = posBoundsheet[i]!;
    const v = u32(pos);
    for (let k = 0; k < 4; k++) todos[o + k] = v[k]!;
    pos += c.length;
  });
  const workbook = new Uint8Array(todos.length + corpos.reduce((n, c) => n + c.length, 0));
  workbook.set(todos);
  let o = todos.length;
  for (const c of corpos) {
    workbook.set(c, o);
    o += c.length;
  }
  return escreverOle([{ nome: "Workbook", dados: workbook }]);
}

/** SST com CONTINUE: um texto que não cabe continua no registro seguinte, com o byte de opções repetido. */
function escreverSst(g: Saida, textos: string[], total: number): void {
  const blocos: number[][] = [[...u32(total), ...u32(textos.length)]];
  const LIM = 8224;
  for (const t of textos) {
    let atual = blocos[blocos.length - 1]!;
    if (atual.length + 3 + 2 > LIM) blocos.push((atual = []));
    atual.push(...u16(t.length), 1);
    let resto = [...t];
    while (resto.length) {
      const cabem = Math.floor((LIM - atual.length) / 2);
      if (cabem <= 0) {
        blocos.push((atual = [1]));
        continue;
      }
      const parte = resto.slice(0, cabem);
      atual.push(...parte.flatMap((ch) => u16(ch.charCodeAt(0))));
      resto = resto.slice(cabem);
      if (resto.length) blocos.push((atual = [1]));
    }
  }
  blocos.forEach((b, i) => g.partes.push(...u16(i === 0 ? 0x00fc : 0x003c), ...u16(b.length), ...b));
}

function corpoDaAba(aba: Aba, p: Planilha, ixfe: (c: Celula | undefined) => number, sst: (t: string) => number, ctx: { b8: boolean; aba: (n: string) => number | null }): Uint8Array {
  const s = new Saida();
  s.registro(0x0809, [...u16(0x0600), ...u16(0x0010), ...u16(0x0dbb), ...u16(0x07cc), ...u32(0), ...u32(0x0106)]);
  const ultimaL = Math.min(MAX_LINHAS, Math.max(1, aba.linhas)) - 1;
  const ultimaC = Math.min(MAX_COLUNAS, Math.max(1, aba.colunas)) - 1;
  s.registro(0x0055, u16(Math.max(1, Math.round((aba.larguraPadrao - 5) / 7))));
  s.registro(0x0225, [...u16(0), ...u16(Math.round((aba.alturaPadrao * 72 * 20) / 96))]);
  // larguras e colunas ocultas
  const colunas = new Set<number>([...aba.largurasColunas.keys(), ...aba.ocultaColunas]);
  for (const c of [...colunas].filter((c) => c < MAX_COLUNAS).sort((a, b) => a - b)) {
    const px = aba.largurasColunas.get(c) ?? aba.larguraPadrao;
    s.registro(0x007d, [...u16(c), ...u16(c), ...u16(Math.max(0, Math.round(((px - 5) / 7) * 256))), ...u16(15), ...u16(aba.ocultaColunas.has(c) ? 1 : 0), ...u16(0)]);
  }
  s.registro(0x0200, [...u32(0), ...u32(ultimaL + 1), ...u16(0), ...u16(ultimaC + 1), ...u16(0)]);
  // linhas (altura e ocultas) e células, linha por linha
  const porLinha = new Map<number, Array<[number, Celula]>>();
  for (const [k, cel] of aba.celulas) {
    const [l, c] = k.split(",").map(Number) as [number, number];
    if (l >= MAX_LINHAS || c >= MAX_COLUNAS) continue;
    (porLinha.get(l) ?? porLinha.set(l, []).get(l)!).push([c, cel]);
  }
  const linhasEspeciais = new Set<number>([...aba.alturasLinhas.keys(), ...aba.ocultaLinhas].filter((l) => l < MAX_LINHAS));
  for (const l of [...new Set([...porLinha.keys(), ...linhasEspeciais])].sort((a, b) => a - b)) {
    const altura = aba.alturasLinhas.get(l);
    const twips = Math.round(((altura ?? aba.alturaPadrao) * 72 * 20) / 96);
    const flags = 0x0100 | (aba.ocultaLinhas.has(l) ? 0x20 : 0) | (altura !== undefined ? 0x40 : 0) | (15 << 16);
    const cs = porLinha.get(l) ?? [];
    const c1 = cs.length ? Math.min(...cs.map(([c]) => c)) : 0;
    const c2 = cs.length ? Math.max(...cs.map(([c]) => c)) + 1 : 0;
    s.registro(0x0208, [...u16(l), ...u16(c1), ...u16(c2), ...u16(twips & 0x7fff), ...u16(0), ...u16(0), ...u32(flags)]);
  }
  for (const l of [...porLinha.keys()].sort((a, b) => a - b)) {
    for (const [c, cel] of porLinha.get(l)!.sort((a, b) => a[0] - b[0])) {
      const cab = [...u16(l), ...u16(c), ...u16(ixfe(cel))];
      const rgce = cel.formula !== undefined ? codificarFormula(cel.formula, ctx) : null;
      const v = cel.valor;
      if (rgce) {
        let valor: number[];
        let depois: number[] | null = null;
        if (cel.erro) valor = [2, 0, ERRO_PARA_COD[String(v)] ?? 0x2a, 0, 0, 0, 0xff, 0xff];
        else if (typeof v === "number") valor = f64(v);
        else if (typeof v === "boolean") valor = [1, 0, v ? 1 : 0, 0, 0, 0, 0xff, 0xff];
        else if (typeof v === "string" && v !== "") { valor = [0, 0, 0, 0, 0, 0, 0xff, 0xff]; depois = texto16(v); }
        else valor = [3, 0, 0, 0, 0, 0, 0xff, 0xff];
        // recalcular ao abrir (fAlwaysCalc): o Excel confere o resultado
        s.registro(0x0006, [...cab, ...valor, ...u16(0x0001), ...u32(0), ...u16(rgce.length), ...rgce]);
        if (depois) s.registro(0x0207, depois);
        continue;
      }
      if (cel.erro) s.registro(0x0205, [...cab, ERRO_PARA_COD[String(v)] ?? 0x2a, 1]);
      else if (typeof v === "number") s.registro(0x0203, [...cab, ...f64(v)]);
      else if (typeof v === "boolean") s.registro(0x0205, [...cab, v ? 1 : 0, 0]);
      else if (typeof v === "string" && v !== "") s.registro(0x00fd, [...cab, ...u32(sst(v))]);
      else s.registro(0x0201, cab);
    }
  }
  // mesclagens (até 1026 por registro)
  const mescl = aba.mesclagens.filter((m) => m.l1 < MAX_LINHAS && m.c1 < MAX_COLUNAS);
  for (let i = 0; i < mescl.length; i += 1026) {
    const parte = mescl.slice(i, i + 1026);
    s.registro(0x00e5, [...u16(parte.length), ...parte.flatMap((m) => [...u16(m.l1), ...u16(Math.min(m.l2, MAX_LINHAS - 1)), ...u16(m.c1), ...u16(Math.min(m.c2, MAX_COLUNAS - 1))])]);
  }
  const congela = aba.congelarLinhas > 0 || aba.congelarColunas > 0;
  const grbit = 0x0002 * (aba.mostrarGrade ? 1 : 0) | 0x0004 | 0x0010 | 0x0020 | (aba.direitaParaEsquerda ? 0x0040 : 0) | 0x0080 | (congela ? 0x0008 | 0x0100 : 0) | (p.abas[0] === aba ? 0x0600 : 0);
  s.registro(0x023e, [...u16(grbit), ...u16(0), ...u16(0), ...u16(64), ...u16(0), ...u16(0), ...u16(0), ...u32(0)]);
  if (congela) s.registro(0x0041, [...u16(aba.congelarColunas), ...u16(aba.congelarLinhas), ...u16(aba.congelarLinhas), ...u16(aba.congelarColunas), aba.congelarLinhas && aba.congelarColunas ? 3 : aba.congelarLinhas ? 2 : 1, 0]);
  s.registro(0x000a, []);
  return new Uint8Array(s.partes);
}

const ERRO_PARA_COD: Record<string, number> = Object.fromEntries(Object.entries(ERROS).map(([k, v]) => [v, Number(k)]));
void chave;

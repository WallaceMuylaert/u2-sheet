import { dataDeSerial } from "./datas";
import { chave, type Aba, type Celula, type Intervalo, type Planilha } from "./model";
import { formatarValor, formatoEhData, PT_BR, type Regiao } from "./numfmt";

/**
 * Tabela dinâmica: agrupa as linhas de um intervalo com cabeçalho por campos nas linhas e nas colunas e resume um ou mais
 * valores. O resultado são células comuns numa aba; a definição fica guardada nela, para editar e atualizar.
 */

export type Resumo = "soma" | "contagem" | "media" | "maximo" | "minimo" | "distintos";
/** Como agrupar um campo de data. */
export type AgruparData = "ano" | "trimestre" | "mes" | "anoMes";
/** Mostrar o valor como parte do total. */
export type MostrarComo = "total" | "linha" | "coluna";

export interface CampoDinamico {
  /** Coluna (índice na planilha de origem). */
  coluna: number;
  agrupar?: AgruparData | undefined;
}
export interface ValorDinamico {
  coluna: number;
  resumo: Resumo;
  mostrar?: MostrarComo | undefined;
}
export interface FiltroDinamico extends CampoDinamico {
  /** Rótulos escondidos, em minúsculas (um valor que aparecer depois entra, como no Excel). */
  ocultos: string[];
}

export interface DefinicaoDinamica {
  /** Aba e intervalo dos dados (a 1ª linha é o cabeçalho). */
  origem: string;
  intervalo: Intervalo;
  /** Se os dados são uma tabela (Ctrl+T), o nome dela: ao atualizar, vale o tamanho atual da tabela. */
  tabela?: string | undefined;
  /** Um número sozinho é a forma da primeira versão (uma coluna só). */
  linhas: number | CampoDinamico[];
  colunas?: number | CampoDinamico[] | undefined;
  valores: number | ValorDinamico[];
  /** Resumo quando `valores` é um número. */
  resumo?: Resumo | undefined;
  filtros?: FiltroDinamico[] | undefined;
  /** Total depois de cada grupo, quando há mais de um campo nas linhas. */
  subtotais?: boolean | undefined;
  /** Ordem das linhas: pelo rótulo (padrão) ou pelo primeiro valor. */
  ordem?: "maior" | "menor" | undefined;
  /** Campos calculados: uma fórmula com os nomes dos campos, feita sobre as somas de cada grupo (como no Excel). */
  calculados?: CampoCalculado[] | undefined;
  /** Grupos recolhidos (chave do grupo nas linhas): mostram só o total deles. */
  recolhidos?: string[] | undefined;
  /** Colunas da origem com segmentação de dados (os botões que filtram). O filtro fica em `filtros`. */
  segmentacoes?: number[] | undefined;
}

export interface CampoCalculado {
  nome: string;
  /** Como "=Receita-Custo" ou "='Preço unitário'*Quantidade*0,9". */
  formula: string;
}

export const NOMES_RESUMO: Record<Resumo, string> = { soma: "Soma", contagem: "Contagem", media: "Média", maximo: "Máx.", minimo: "Mín.", distintos: "Valores distintos" };
export const NOMES_AGRUPAR: Record<AgruparData, string> = { ano: "Ano", trimestre: "Trimestre", mes: "Mês", anoMes: "Ano e mês" };
export const NOMES_MOSTRAR: Record<MostrarComo, string> = { total: "% do total", linha: "% da linha", coluna: "% da coluna" };

export interface DefinicaoCompleta {
  linhas: CampoDinamico[];
  colunas: CampoDinamico[];
  valores: ValorDinamico[];
  filtros: FiltroDinamico[];
}

/** A definição com listas, aceitando a forma da primeira versão. */
export function camposDaDefinicao(d: DefinicaoDinamica): DefinicaoCompleta {
  const campos = (x: number | CampoDinamico[] | undefined): CampoDinamico[] => (x === undefined ? [] : typeof x === "number" ? [{ coluna: x }] : x);
  return {
    linhas: campos(d.linhas),
    colunas: campos(d.colunas),
    valores: typeof d.valores === "number" ? [{ coluna: d.valores, resumo: d.resumo ?? "soma" }] : d.valores,
    filtros: d.filtros ?? [],
  };
}

interface Rotulo {
  texto: string;
  valor: unknown;
}
const textoDe = (cel: Celula | undefined): string => (cel?.texto ?? "").trim();
const VAZIO = "(vazio)";

/** Ordem dos rótulos: números pelo valor, textos em ordem alfabética, "(vazio)" no fim. */
function compararRotulos(x: Rotulo, y: Rotulo): number {
  if (x.texto === VAZIO || y.texto === VAZIO) return x.texto === VAZIO ? (y.texto === VAZIO ? 0 : 1) : -1;
  if (typeof x.valor === "number" && typeof y.valor === "number") return x.valor - y.valor;
  if (typeof x.valor === "number") return -1;
  if (typeof y.valor === "number") return 1;
  return x.texto.localeCompare(y.texto, "pt-BR", { sensitivity: "base", numeric: true });
}

function rotuloDe(cel: Celula | undefined, agrupar: AgruparData | undefined, regiao: Regiao): Rotulo {
  const v = cel?.valor ?? null;
  if (agrupar && typeof v === "number" && !cel?.erro) {
    const d = dataDeSerial(v);
    const [ano, mes] = [d.getUTCFullYear(), d.getUTCMonth()];
    if (!Number.isNaN(ano)) {
      if (agrupar === "ano") return { texto: String(ano), valor: ano };
      if (agrupar === "trimestre") return { texto: `T${Math.floor(mes / 3) + 1}`, valor: Math.floor(mes / 3) };
      if (agrupar === "mes") return { texto: regiao.mesesCurtos[mes]!, valor: mes };
      return { texto: `${String(mes + 1).padStart(2, "0")}/${ano}`, valor: ano * 12 + mes };
    }
  }
  return { texto: textoDe(cel) || VAZIO, valor: v };
}
const chaveRotulo = (r: Rotulo): string => r.texto.toLocaleLowerCase("pt-BR");

class Acumulador {
  soma = 0;
  n = 0;
  numeros = 0;
  max = -Infinity;
  min = Infinity;
  vistos: Set<unknown> | null = null;
  constructor(distintos: boolean) {
    if (distintos) this.vistos = new Set();
  }
  somar(v: unknown): void {
    if (v === null || v === "") return;
    this.n++;
    this.vistos?.add(typeof v === "string" ? v.toLocaleLowerCase("pt-BR") : v);
    if (typeof v !== "number" || !Number.isFinite(v)) return;
    this.numeros++;
    this.soma += v;
    if (v > this.max) this.max = v;
    if (v < this.min) this.min = v;
  }
  resultado(r: Resumo): number | null {
    if (r === "contagem") return this.n;
    if (r === "distintos") return this.vistos?.size ?? 0;
    if (!this.numeros) return r === "soma" ? 0 : null;
    return r === "soma" ? this.soma : r === "media" ? this.soma / this.numeros : r === "maximo" ? this.max : this.min;
  }
}

/** Grupos encaixados: cada nível é um campo. */
interface No {
  rotulo: Rotulo;
  chave: string;
  filhos: Map<string, No>;
}
const novoNo = (rotulo: Rotulo, chaveNo: string): No => ({ rotulo, chave: chaveNo, filhos: new Map() });

export type TipoDeLinha = "cabecalho" | "dado" | "subtotal" | "total" | "nota";

export interface ResultadoDinamica {
  /** Matriz de valores (null = vazio): cabeçalho, linhas e, no fim, o total geral. */
  celulas: Array<Array<string | number | null>>;
  /** O papel de cada linha de `celulas`. */
  tipos: TipoDeLinha[];
  /** Formato do número de cada coluna ("General" nas dos campos). */
  formatos: string[];
  /** A partir desta coluna é total geral das colunas (se houver campo nas colunas). */
  colunaTotal: number | null;
  /** Quantas colunas são dos campos das linhas. */
  colunasDeRotulo: number;
  /** Onde fica o rótulo de cada grupo que pode ser recolhido (linhas com mais de um campo). */
  grupos?: Array<{ l: number; c: number; chave: string; recolhido: boolean }>;
}

/** Maior resultado que cabe numa aba sem travar a tela. */
const MAX_CELULAS = 500_000;

/** Os dados de agora: o intervalo guardado ou, se era uma tabela, o tamanho atual dela (e quanto as colunas andaram). */
function dadosDe(p: Planilha, def: DefinicaoDinamica): { aba: Aba; r: Intervalo; desloc: number } | null {
  if (def.tabela) {
    const alvo = def.tabela.toLowerCase();
    for (const aba of p.abas) {
      const t = aba.tabelas?.find((x) => x.nome.toLowerCase() === alvo);
      if (t && t.cabecalho) return { aba, r: { ...t.intervalo, l2: t.intervalo.l2 - (t.totais ? 1 : 0) }, desloc: t.intervalo.c1 - def.intervalo.c1 };
    }
  }
  const aba = p.abas.find((a) => a.nome.toLowerCase() === def.origem.toLowerCase());
  return aba ? { aba, r: def.intervalo, desloc: 0 } : null;
}

/** Onde estão os dados agora e a definição com as colunas de agora (para editar). null se a origem sumiu. */
export function origemAtual(p: Planilha, def: DefinicaoDinamica): { aba: Aba; area: Intervalo; def: DefinicaoDinamica } | null {
  const d = dadosDe(p, def);
  if (!d) return null;
  const c = camposDaDefinicao(def);
  const anda = <T extends { coluna: number }>(xs: T[]): T[] => xs.map((x) => ({ ...x, coluna: x.coluna + d.desloc })).filter((x) => x.coluna >= d.r.c1 && x.coluna <= d.r.c2);
  return { aba: d.aba, area: d.r, def: { ...def, linhas: anda(c.linhas), colunas: anda(c.colunas), valores: anda(c.valores), filtros: anda(c.filtros) } };
}

export function nomeDoCampo(aba: Aba, l: number, campo: CampoDinamico): string {
  const nome = textoDe(aba.celulas.get(chave(l, campo.coluna))) || `Coluna ${campo.coluna + 1}`;
  return campo.agrupar ? `${nome} (${NOMES_AGRUPAR[campo.agrupar].toLowerCase()})` : nome;
}

/** Os valores que um campo tem nos dados, em ordem (para escolher no filtro). */
export function rotulosDoCampo(aba: Aba, r: Intervalo, campo: CampoDinamico, regiao: Regiao = PT_BR): Array<{ chave: string; texto: string }> {
  const m = new Map<string, Rotulo>();
  for (let l = r.l1 + 1; l <= r.l2; l++) {
    const x = rotuloDe(aba.celulas.get(chave(l, campo.coluna)), campo.agrupar, regiao);
    const k = chaveRotulo(x);
    if (!m.has(k)) m.set(k, x);
  }
  return [...m].sort((a, b) => compararRotulos(a[1], b[1])).map(([k, x]) => ({ chave: k, texto: x.texto }));
}

/** O campo tem datas (e então pode ser agrupado por ano, mês…)? Olha as primeiras linhas preenchidas. */
export function campoEhData(p: Planilha, aba: Aba, r: Intervalo, coluna: number): boolean {
  for (let l = r.l1 + 1, vistas = 0; l <= r.l2 && vistas < 20; l++) {
    const cel = aba.celulas.get(chave(l, coluna));
    if (!cel || cel.valor === null) continue;
    vistas++;
    if (typeof cel.valor === "number") return formatoEhData(p.estilos[cel.estilo]?.formato ?? "General");
  }
  return false;
}

/** Calcula a tabela. null: a origem sumiu ou não sobrou nenhum valor para resumir. Lança DinamicaGrande se não cabe. */
export function calcularDinamica(p: Planilha, def: DefinicaoDinamica, regiao: Regiao = PT_BR): ResultadoDinamica | null {
  const dados = dadosDe(p, def);
  if (!dados) return null;
  const { aba, r } = dados;
  const { l1, l2 } = r;
  const anda = <T extends { coluna: number }>(xs: T[]): T[] => xs.map((x) => ({ ...x, coluna: x.coluna + dados.desloc })).filter((x) => x.coluna >= r.c1 && x.coluna <= r.c2);
  const completa = camposDaDefinicao(def);
  const cLinhas = anda(completa.linhas);
  const cColunas = anda(completa.colunas);
  const valores = anda(completa.valores);
  const filtros = anda(completa.filtros).filter((f) => f.ocultos.length).map((f) => ({ ...f, fora: new Set(f.ocultos) }));
  // campos calculados: cada um precisa da soma dos campos que usa, que entram como valores escondidos
  const camposDaOrigem = Array.from({ length: r.c2 - r.c1 + 1 }, (_, i) => ({ nome: textoDe(aba.celulas.get(chave(l1, r.c1 + i))), coluna: r.c1 + i })).filter((x) => x.nome);
  const calcs = (def.calculados ?? []).flatMap((c) => {
    const comp = compilarCalculado(c.formula, camposDaOrigem);
    return typeof comp === "string" ? [] : [{ nome: c.nome, comp }];
  });
  const todos: ValorDinamico[] = [...valores];
  const indiceDaSoma = (coluna: number): number => {
    let i = todos.findIndex((x) => x.coluna === coluna && x.resumo === "soma" && !x.mostrar);
    if (i < 0) i = todos.push({ coluna, resumo: "soma" }) - 1;
    return i;
  };
  const saida: Array<{ valor: number } | { calc: (typeof calcs)[number]; somas: Map<number, number> }> = [
    ...valores.map((_, i) => ({ valor: i })),
    ...calcs.map((c) => ({ calc: c, somas: new Map(c.comp.colunas.map((col): [number, number] => [col, indiceDaSoma(col)])) })),
  ];
  if (!saida.length) return null;

  const SEP = "\u0000";
  const TUDO = "\u0001";
  const raizL = novoNo({ texto: "", valor: null }, "");
  const raizC = novoNo({ texto: "", valor: null }, "");
  const grade = new Map<string, Acumulador[]>();
  const formatos = todos.map(() => "General");
  const usados = [...cLinhas, ...cColunas, ...todos];
  const descer = (raiz: No, campos: CampoDinamico[], l: number): No[] => {
    const caminho = [raiz];
    let no = raiz;
    for (const campo of campos) {
      const rotulo = rotuloDe(aba.celulas.get(chave(l, campo.coluna)), campo.agrupar, regiao);
      const k = chaveRotulo(rotulo);
      let filho = no.filhos.get(k);
      if (!filho) no.filhos.set(k, (filho = novoNo(rotulo, no.chave + SEP + k)));
      caminho.push((no = filho));
    }
    return caminho;
  };
  for (let l = l1 + 1; l <= l2; l++) {
    // linha toda vazia no intervalo não conta
    if (usados.every((x) => (aba.celulas.get(chave(l, x.coluna))?.valor ?? null) === null)) continue;
    if (filtros.some((f) => f.fora.has(chaveRotulo(rotuloDe(aba.celulas.get(chave(l, f.coluna)), f.agrupar, regiao))))) continue;
    const linhasDoGrupo = descer(raizL, cLinhas, l);
    const caminhoC = descer(raizC, cColunas, l);
    const folhaC = caminhoC[caminhoC.length - 1]!.chave;
    const vs = todos.map((x, i) => {
      const cel = aba.celulas.get(chave(l, x.coluna));
      if (formatos[i] === "General" && typeof cel?.valor === "number") formatos[i] = p.estilos[cel.estilo]?.formato ?? "General";
      return cel?.valor ?? null;
    });
    for (const no of linhasDoGrupo) {
      for (const kc of cColunas.length ? [folhaC, TUDO] : [TUDO]) {
        const k = no.chave + TUDO + kc;
        let ac = grade.get(k);
        if (!ac) grade.set(k, (ac = todos.map((x) => new Acumulador(x.resumo === "distintos"))));
        ac.forEach((a, i) => a.somar(vs[i]));
      }
    }
  }
  todos.forEach((x, i) => {
    if (x.mostrar) formatos[i] = "0.0%";
    else if (x.resumo === "contagem" || x.resumo === "distintos") formatos[i] = "General";
  });

  const bruto = (kl: string, kc: string, i: number): number | null => grade.get(kl + TUDO + kc)?.[i]?.resultado(todos[i]!.resumo) ?? null;
  const valDoValor = (kl: string, kc: string, i: number): number | null => {
    const x = bruto(kl, kc, i);
    const m = todos[i]!.mostrar;
    if (!m || x === null) return x;
    const base = m === "total" ? bruto("", TUDO, i) : m === "linha" ? bruto(kl, TUDO, i) : bruto("", kc, i);
    return base ? x / base : null;
  };
  /** O valor da coluna `j` da saída: um valor comum ou um campo calculado (sobre as somas do grupo). */
  const val = (kl: string, kc: string, j: number): number | string | null => {
    const o = saida[j]!;
    if ("valor" in o) return valDoValor(kl, kc, o.valor);
    if (!grade.has(kl + TUDO + kc)) return null;
    return o.calc.comp.avaliar((col) => bruto(kl, kc, o.somas.get(col)!) ?? 0);
  };
  const emOrdem = (no: No, porValor: boolean): No[] => {
    const xs = [...no.filhos.values()].sort((a, b) => compararRotulos(a.rotulo, b.rotulo));
    if (!porValor || !def.ordem) return xs;
    const s = def.ordem === "maior" ? -1 : 1;
    // sem valor vai para o fim nas duas ordens
    return xs.map((x) => ({ x, v: numero(val(x.chave, TUDO, 0)) })).sort((a, b) => (a.v === null || b.v === null ? +(a.v === null) - +(b.v === null) : s * (a.v - b.v))).map((o) => o.x);
  };

  const folhasC: No[][] = [];
  if (cColunas.length) {
    const andar = (no: No, caminho: No[]): void => {
      if (caminho.length === cColunas.length) folhasC.push(caminho);
      else for (const f of emOrdem(no, false)) andar(f, [...caminho, f]);
    };
    andar(raizC, []);
  }
  const nv = saida.length;
  const nr = Math.max(1, cLinhas.length);
  const nomesValores = saida.map((o) => {
    if (!("valor" in o)) return o.calc.nome;
    const x = valores[o.valor]!;
    return `${NOMES_RESUMO[x.resumo]} de ${nomeDoCampo(aba, l1, { coluna: x.coluna })}${x.mostrar ? ` (${NOMES_MOSTRAR[x.mostrar]})` : ""}`;
  });
  const formatosSaida = saida.map((o) => ("valor" in o ? formatos[o.valor]! : formatos[o.somas.values().next().value ?? -1] ?? "General"));
  const nomesLinhas = cLinhas.map((c) => nomeDoCampo(aba, l1, c));
  const chavesC = [...folhasC.map((f) => f[f.length - 1]!.chave), TUDO];
  const largura = nr + chavesC.length * nv;

  const celulas: ResultadoDinamica["celulas"] = [];
  const tipos: TipoDeLinha[] = [];
  const por = (tipo: TipoDeLinha, linha: Array<string | number | null>): void => {
    if ((celulas.length + 1) * largura > MAX_CELULAS) throw new DinamicaGrande();
    celulas.push(Array.from({ length: largura }, (_, i) => linha[i] ?? null));
    tipos.push(tipo);
  };
  const doGrupo = (kl: string): Array<number | string | null> => chavesC.flatMap((kc) => saida.map((_, j) => val(kl, kc, j)));
  const recolhidos = new Set(def.recolhidos ?? []);
  const grupos: NonNullable<ResultadoDinamica["grupos"]> = [];

  if (!cColunas.length) {
    por("cabecalho", [...(nomesLinhas.length ? nomesLinhas : [null]), ...nomesValores]);
  } else {
    por("cabecalho", [nv === 1 ? nomesValores[0]! : "Valores"]);
    const nomesCols = cColunas.map((c) => nomeDoCampo(aba, l1, c)).join(" / ");
    const canto = (nomesLinhas.length ? nomesLinhas : [""]).map((n, i, xs) => (i === xs.length - 1 ? `${n} \\ ${nomesCols}`.trim() : n));
    cColunas.forEach((_, nivel) => {
      const ultima = nivel === cColunas.length - 1 && nv === 1;
      const linha: Array<string | null> = ultima ? [...canto] : Array.from({ length: nr }, () => null);
      folhasC.forEach((f, j) => {
        // o rótulo de fora só aparece quando muda
        const repete = j > 0 && f.slice(0, nivel + 1).every((x, i) => x === folhasC[j - 1]![i]);
        for (let i = 0; i < nv; i++) linha.push(i === 0 && !repete ? f[nivel]!.rotulo.texto : null);
      });
      if (nivel === cColunas.length - 1) linha.push("Total geral");
      por("cabecalho", linha);
    });
    if (nv > 1) por("cabecalho", [...canto, ...chavesC.flatMap(() => nomesValores)]);
  }

  const escrever = (no: No, nivel: number, antes: string[]): void => {
    emOrdem(no, true).forEach((f, i) => {
      // tabular: o rótulo do grupo só na primeira linha dele
      const rotulos = [...antes.map((x) => (i === 0 ? x : "")), f.rotulo.texto];
      if (nivel === cLinhas.length - 1) {
        por("dado", [...rotulos.map((x) => x || null), ...doGrupo(f.chave)]);
        return;
      }
      grupos.push({ l: celulas.length, c: nivel, chave: f.chave, recolhido: recolhidos.has(f.chave) });
      // recolhido: uma linha só, com o total do grupo (como o "−" do Excel)
      if (recolhidos.has(f.chave)) {
        por("dado", [...rotulos.map((x) => x || null), ...Array.from({ length: nr - nivel - 1 }, () => null), ...doGrupo(f.chave)]);
        return;
      }
      escrever(f, nivel + 1, rotulos);
      if (def.subtotais) por("subtotal", [...antes.map(() => null), `Total ${f.rotulo.texto}`, ...Array.from({ length: nr - nivel - 1 }, () => null), ...doGrupo(f.chave)]);
    });
  };
  if (cLinhas.length) escrever(raizL, 0, []);
  por("total", ["Total geral", ...Array.from({ length: nr - 1 }, () => null), ...doGrupo("")]);
  if (filtros.length) {
    por("nota", []);
    for (const f of filtros) {
      const fica = rotulosDoCampo(aba, r, f, regiao).filter((x) => !f.fora.has(x.chave)).map((x) => x.texto);
      por("nota", [`Filtro: ${nomeDoCampo(aba, l1, f)} = ${fica.length > 6 ? `${fica.slice(0, 6).join(", ")} e mais ${fica.length - 6}` : fica.join(", ") || "(nada)"}`]);
    }
  }
  return {
    celulas,
    tipos,
    formatos: [...Array.from({ length: nr }, () => "General"), ...chavesC.flatMap(() => formatosSaida)],
    colunaTotal: cColunas.length ? nr + folhasC.length * nv : null,
    colunasDeRotulo: nr,
    grupos,
  };
}

const numero = (v: number | string | null): number | null => (typeof v === "number" ? v : null);

type Expr = (campo: (coluna: number) => number) => number;

/**
 * Compila a fórmula de um campo calculado: números (vírgula ou ponto), + − * / ^, parênteses e nomes de campos
 * (sem aspas ou entre aspas simples, sem diferença de maiúsculas). Devolve o erro em português se não der.
 * Nunca executa o texto: é um analisador próprio, só de contas.
 */
export function compilarCalculado(formula: string, campos: Array<{ nome: string; coluna: number }>): { colunas: number[]; avaliar: (campo: (coluna: number) => number) => number | string } | string {
  const t = formula.trim().replace(/^=/, "");
  if (!t) return "A fórmula está vazia.";
  const nomes = [...campos].sort((a, b) => b.nome.length - a.nome.length);
  const usadas = new Set<number>();
  let i = 0;
  const espaco = (): void => {
    while (/\s/.test(t[i] ?? "")) i++;
  };
  const erro = (m: string): never => {
    throw new Error(m);
  };
  const primario = (): Expr => {
    espaco();
    const ch = t[i];
    if (ch === "(") {
      i++;
      const e = soma();
      espaco();
      if (t[i] !== ")") erro("Falta fechar um parêntese.");
      i++;
      return e;
    }
    const num = /^\d+(?:[.,]\d+)?/.exec(t.slice(i));
    if (num) {
      i += num[0].length;
      const n = Number(num[0].replace(",", "."));
      return () => n;
    }
    if (ch === "'") {
      const fim = t.indexOf("'", i + 1);
      if (fim < 0) erro("Falta fechar as aspas do nome do campo.");
      const nome = t.slice(i + 1, fim).trim().toLocaleLowerCase("pt-BR");
      const c = campos.find((x) => x.nome.toLocaleLowerCase("pt-BR") === nome);
      if (!c) erro(`Não há campo chamado "${t.slice(i + 1, fim)}".`);
      i = fim + 1;
      usadas.add(c!.coluna);
      return (campo) => campo(c!.coluna);
    }
    const resto = t.slice(i).toLocaleLowerCase("pt-BR");
    const c = nomes.find((x) => resto.startsWith(x.nome.toLocaleLowerCase("pt-BR")) && !/[\p{L}\p{N}_]/u.test(resto[x.nome.length] ?? ""));
    if (c) {
      i += c.nome.length;
      usadas.add(c.coluna);
      return (campo) => campo(c.coluna);
    }
    const palavra = /^[\p{L}_][\p{L}\p{N}_ ]*/u.exec(t.slice(i))?.[0]?.trim();
    return erro(palavra ? `Não há campo chamado "${palavra}". Nome com espaço vai entre aspas simples: 'Preço unitário'.` : `Não entendi a fórmula perto de "${t.slice(i, i + 10)}".`);
  };
  const unario = (): Expr => {
    espaco();
    if (t[i] === "-" || t[i] === "+") {
      const menos = t[i++] === "-";
      const e = unario();
      return menos ? (c) => -e(c) : e;
    }
    return primario();
  };
  const potencia = (): Expr => {
    const base = unario();
    espaco();
    if (t[i] !== "^") return base;
    i++;
    const exp = potencia();
    return (c) => base(c) ** exp(c);
  };
  const produto = (): Expr => {
    let e = potencia();
    for (espaco(); t[i] === "*" || t[i] === "/"; espaco()) {
      const op = t[i++];
      const a = e;
      const b = potencia();
      e = op === "*" ? (c) => a(c) * b(c) : (c) => a(c) / b(c);
    }
    return e;
  };
  const soma = (): Expr => {
    let e = produto();
    for (espaco(); t[i] === "+" || t[i] === "-"; espaco()) {
      const op = t[i++];
      const a = e;
      const b = produto();
      e = op === "+" ? (c) => a(c) + b(c) : (c) => a(c) - b(c);
    }
    return e;
  };
  try {
    const e = soma();
    espaco();
    if (i < t.length) erro(`Não entendi a fórmula perto de "${t.slice(i, i + 10)}".`);
    if (!usadas.size) erro("A fórmula precisa usar pelo menos um campo.");
    return {
      colunas: [...usadas],
      avaliar: (campo) => {
        const v = e(campo);
        return Number.isFinite(v) ? v : "#DIV/0!";
      },
    };
  } catch (x) {
    return x instanceof Error ? x.message : String(x);
  }
}

/** O resultado teria células demais (campo com valores únicos nas colunas, por exemplo). */
export class DinamicaGrande extends Error {
  constructor() {
    super("O resultado ficou grande demais. Use campos com menos valores diferentes nas colunas.");
  }
}

/** Põe o resultado na aba, no lugar do que havia. */
export function preencherAba(destino: Aba, r: ResultadoDinamica, estilo: (tipo: TipoDeLinha, formato: string) => number, texto: (n: number, formato: string) => string): void {
  destino.celulas = new Map();
  r.celulas.forEach((linha, l) =>
    linha.forEach((v, c) => {
      const tipo = r.tipos[l]!;
      // o cabeçalho e os totais são faixas inteiras, mesmo onde não há valor
      if (v === null && (tipo === "dado" || tipo === "nota")) return;
      const papel = tipo === "dado" && r.colunaTotal !== null && c >= r.colunaTotal ? "total" : tipo;
      const formato = tipo === "cabecalho" || tipo === "nota" ? "General" : r.formatos[c]!;
      destino.celulas.set(chave(l, c), { valor: v, texto: v === null ? "" : typeof v === "number" ? texto(v, formato) : v, estilo: estilo(papel, formato) });
    }),
  );
  destino.linhas = r.celulas.length;
  destino.colunas = Math.max(...r.celulas.map((x) => x.length));
}

// ------------------------------------------------------------------ INFODADOSTABELADINÂMICA

/** Os números de uma tabela dinâmica, achados pelos itens. */
export interface ConsultaDinamica {
  /** Procura um valor. undefined: não há esse campo, esse item ou esse total no relatório. */
  achar(valor: string, itens: Array<[campo: string, item: unknown]>): string | number | null | undefined;
}
interface CampoDaConsulta {
  campo: CampoDinamico;
  /** Como aparece no relatório ("Data (mês)") e o nome da coluna ("Data"). */
  nome: string;
  coluna: string;
  formato: string;
  vistos: Set<string>;
}

/**
 * Prepara a consulta a partir do que a aba mostra. Se o desenho não é o do U2 (relatório que veio do Excel),
 * a tabela é calculada de novo a partir dos dados.
 */
export function consultarDinamica(p: Planilha, aba: Aba, regiao: Regiao = PT_BR): ConsultaDinamica | null {
  const def = aba.dinamica;
  const o = def && origemAtual(p, def);
  if (!def || !o) return null;
  const c = camposDaDefinicao(o.def);
  const min = (s: string): string => s.trim().toLocaleLowerCase("pt-BR");
  const texto = (v: unknown): string => (v === null || v === undefined ? "" : String(v));
  const preparar = (campo: CampoDinamico): CampoDaConsulta => {
    let formato = "General";
    for (let l = o.area.l1 + 1; l <= o.area.l2 && formato === "General"; l++) {
      const cel = o.aba.celulas.get(chave(l, campo.coluna));
      if (typeof cel?.valor === "number") {
        formato = p.estilos[cel.estilo]?.formato ?? "General";
        break;
      }
    }
    return { campo, nome: min(nomeDoCampo(o.aba, o.area.l1, campo)), coluna: min(nomeDoCampo(o.aba, o.area.l1, { coluna: campo.coluna })), formato, vistos: new Set() };
  };
  const linhas = c.linhas.map(preparar);
  const colunas = c.colunas.map(preparar);
  const valores = [
    ...c.valores.map((v) => ({ coluna: min(nomeDoCampo(o.aba, o.area.l1, { coluna: v.coluna })), nome: `${NOMES_RESUMO[v.resumo]} de ${nomeDoCampo(o.aba, o.area.l1, { coluna: v.coluna })}${v.mostrar ? ` (${NOMES_MOSTRAR[v.mostrar]})` : ""}` })),
    ...(def.calculados ?? []).map((x) => ({ coluna: min(x.nome), nome: x.nome })),
  ];
  const nr = Math.max(1, linhas.length);
  const nc = colunas.length;
  const nv = valores.length;
  const SEP = "\u0000";
  type Ler = (l: number, c: number) => string | number | null;

  /** Índice "linha do relatório + coluna + valor" -> número, lendo o desenho do U2. null se não é ele. */
  const indexar = (ler: Ler, nl: number, largura: number): Map<string, string | number | null> | null => {
    const t = (l: number, k: number): string => texto(ler(l, k));
    const cabecalhos = nc ? 1 + nc + (nv > 1 ? 1 : 0) : 1;
    if (nc ? min(t(0, 0)) !== min(nv > 1 ? "Valores" : valores[0]!.nome) : linhas.some((x, i) => min(t(0, i)) !== x.nome) || min(t(0, nr)) !== min(valores[0]!.nome)) return null;
    // de quem é cada coluna de números
    const donos: string[][] = [];
    if (!nc) donos.push([]);
    for (let anterior: string[] = [], k = nr; nc && k < largura; k += nv) {
      const rotulos = colunas.map((_, i) => min(t(i + 1, k)));
      const nova = rotulos.findIndex((x) => x !== "");
      const total = rotulos[nc - 1] === "total geral" && (k + nv >= largura || colunas.every((_, i) => t(i + 1, k + nv) === ""));
      donos.push((anterior = total ? [] : nova < 0 ? anterior : [...anterior.slice(0, nova), ...rotulos.slice(nova)]));
      if (total) break;
      anterior.forEach((x, i) => colunas[i]!.vistos.add(x));
    }
    if (donos[donos.length - 1]!.length) return null; // não achou o total das colunas
    const indice = new Map<string, string | number | null>();
    let anterior: string[] = [];
    for (let l = cabecalhos; l < nl; l++) {
      const rotulos = Array.from({ length: nr }, (_, i) => min(t(l, i)));
      const de = rotulos.findIndex((x) => x !== "");
      if (de < 0) break; // depois do total vêm só as notas
      const ate = rotulos.reduce((s, x, i) => (x ? i : s), 0);
      const fim = de === 0 && ate === 0 && rotulos[0] === "total geral" && Array.from({ length: nr }, (_, i) => t(l + 1, i)).every((x) => x === "");
      const subtotal = !fim && de === ate && anterior[de] !== undefined && rotulos[de] === `total ${anterior[de]}`;
      const dono = fim ? [] : subtotal ? anterior.slice(0, de + 1) : [...anterior.slice(0, de), ...rotulos.slice(de, ate + 1)];
      if (!fim && !subtotal) dono.forEach((x, i) => linhas[i]?.vistos.add(x));
      donos.forEach((col, j) => {
        for (let i = 0; i < nv; i++) indice.set([i, dono.join(SEP), col.join(SEP)].join("\u0001"), ler(l, nr + j * nv + i));
      });
      if (fim) return indice;
      anterior = subtotal ? anterior : dono;
    }
    return null;
  };

  let indice = indexar((l, k) => aba.celulas.get(chave(l, k))?.valor as string | number | null ?? null, aba.linhas, aba.colunas);
  if (!indice) {
    for (const x of [...linhas, ...colunas]) x.vistos.clear();
    let r: ResultadoDinamica | null;
    try {
      r = calcularDinamica(p, def, regiao);
    } catch (e) {
      if (!(e instanceof DinamicaGrande)) throw e;
      return null;
    }
    if (!r) return null;
    const { celulas } = r;
    indice = indexar((l, k) => celulas[l]?.[k] ?? null, celulas.length, celulas[0]?.length ?? 0);
    if (!indice) return null;
  }
  const pronto = indice;

  /** O rótulo do item no relatório: por texto ou, se for número, pelo número, pela data ou pelo mês (1 a 12). */
  const rotuloDoItem = (x: CampoDaConsulta, item: unknown): string | undefined => {
    const tentar: string[] = [];
    if (typeof item === "number") {
      const { agrupar } = x.campo;
      if (agrupar === "mes" && item >= 1 && item <= 12) tentar.push(regiao.mesesCurtos[Math.trunc(item) - 1]!);
      if (agrupar === "trimestre" && item >= 1 && item <= 4) tentar.push(`T${Math.trunc(item)}`);
      if (agrupar && item >= 10_000) tentar.push(rotuloDe({ valor: item, texto: "", estilo: 0 }, agrupar, regiao).texto);
      if (!agrupar) tentar.push(formatarValor(item, x.formato, regiao));
      tentar.push(formatarValor(item, "General", regiao), String(item));
    } else if (typeof item === "boolean") tentar.push(item ? "VERDADEIRO" : "FALSO", String(item));
    else tentar.push(texto(item).trim() || VAZIO);
    return tentar.map(min).find((k) => x.vistos.has(k));
  };

  return {
    achar(valor, itens) {
      const alvo = min(valor);
      let v = valores.findIndex((x) => min(x.nome) === alvo);
      if (v < 0) v = valores.findIndex((x) => x.coluna === alvo);
      if (v < 0) return undefined;
      const escolha = new Map<CampoDaConsulta, string>();
      for (const [campo, item] of itens) {
        const nome = min(campo);
        const todos = [...linhas, ...colunas].filter((x) => !escolha.has(x));
        const exatos = todos.filter((x) => x.nome === nome);
        const achado = (exatos.length ? exatos : todos.filter((x) => x.coluna === nome)).map((x) => [x, rotuloDoItem(x, item)] as const).find(([, r]) => r !== undefined);
        if (!achado) return undefined;
        escolha.set(achado[0], achado[1]!);
      }
      const caminho = (campos: CampoDaConsulta[]): string | undefined => {
        const n = campos.findIndex((x) => !escolha.has(x));
        const usados = n < 0 ? campos : campos.slice(0, n);
        // só há total do campo de fora para dentro: "Produto" sem a "Região" que vem antes não aparece no relatório
        return campos.slice(usados.length).some((x) => escolha.has(x)) ? undefined : usados.map((x) => escolha.get(x)!).join(SEP);
      };
      const [kl, kc] = [caminho(linhas), caminho(colunas)];
      return kl === undefined || kc === undefined ? undefined : pronto.get([v, kl, kc].join("\u0001"));
    },
  };
}

// ------------------------------------------------------------------ a definição acompanha a planilha

/** Linhas ou colunas inseridas ou excluídas na aba de origem. Campos de colunas excluídas saem da definição. */
export function deslocarDinamica(d: DefinicaoDinamica, eixo: "l" | "c", em: number, n: number, modo: "inserir" | "excluir"): DefinicaoDinamica {
  const mapa = (i: number): number => (modo === "inserir" ? (i >= em ? i + n : i) : i < em ? i : i >= em + n ? i - n : -1);
  const [a, b] = eixo === "l" ? (["l1", "l2"] as const) : (["c1", "c2"] as const);
  const ini = d.intervalo[a];
  const fim = d.intervalo[b];
  const ni = modo === "inserir" ? mapa(ini) : ini < em ? ini : Math.max(em, ini - n);
  const nf = modo === "inserir" ? mapa(fim) : fim < em ? fim : fim >= em + n ? fim - n : em - 1;
  const intervalo = { ...d.intervalo, [a]: ni, [b]: Math.max(nf, ni) };
  if (eixo === "l") return { ...d, intervalo };
  const c = camposDaDefinicao(d);
  const andar = <T extends { coluna: number }>(xs: T[]): T[] => xs.map((x) => ({ ...x, coluna: mapa(x.coluna) })).filter((x) => x.coluna >= 0);
  const segmentacoes = d.segmentacoes?.map(mapa).filter((x) => x >= 0);
  return { ...d, intervalo, linhas: andar(c.linhas), colunas: andar(c.colunas), valores: andar(c.valores), filtros: andar(c.filtros), ...(segmentacoes ? { segmentacoes } : {}) };
}

// ------------------------------------------------------------------ no arquivo

/** Extensão própria na aba do .xlsx: o Excel ignora (e mostra as células); o U2 volta a poder atualizar. */
export const URI_DINAMICA = "{6B0A1C52-7F0E-4C55-9A53-55320D1A0001}";

export const definicaoParaTexto = (d: DefinicaoDinamica): string => JSON.stringify(d);

/** Lê a definição guardada no arquivo. Só aceita o que tem a forma certa: o arquivo pode ter vindo de qualquer lugar. */
export function definicaoDeTexto(t: string): DefinicaoDinamica | null {
  let x: unknown;
  try {
    x = JSON.parse(t);
  } catch {
    return null;
  }
  const obj = (o: unknown): o is Record<string, unknown> => typeof o === "object" && o !== null && !Array.isArray(o);
  const col = (n: unknown): n is number => Number.isInteger(n) && (n as number) >= 0 && (n as number) < 16_384;
  const lin = (n: unknown): n is number => Number.isInteger(n) && (n as number) >= 0 && (n as number) < 1_048_576;
  const um = <T extends string>(v: unknown, nomes: Record<T, string>): T | undefined => (typeof v === "string" && Object.prototype.hasOwnProperty.call(nomes, v) ? (v as T) : undefined);
  const lista = <T>(v: unknown, f: (o: Record<string, unknown>) => T | null): T[] => (Array.isArray(v) ? v.slice(0, 64).flatMap((o) => (obj(o) && col(o.coluna) ? (f(o) ?? []) : [])) : []);
  if (!obj(x) || typeof x.origem !== "string" || !obj(x.intervalo)) return null;
  const { l1, c1, l2, c2 } = x.intervalo;
  if (!lin(l1) || !lin(l2) || !col(c1) || !col(c2) || l2 < l1 || c2 < c1) return null;
  const velha = (v: unknown): unknown => (typeof v === "number" ? [{ coluna: v, resumo: x.resumo }] : v);
  const campo = (o: Record<string, unknown>): CampoDinamico => {
    const agrupar = um(o.agrupar, NOMES_AGRUPAR);
    return { coluna: o.coluna as number, ...(agrupar ? { agrupar } : {}) };
  };
  const valores = lista(velha(x.valores), (o): ValorDinamico | null => {
    const resumo = um(o.resumo, NOMES_RESUMO);
    const mostrar = um(o.mostrar, NOMES_MOSTRAR);
    return resumo ? { coluna: o.coluna as number, resumo, ...(mostrar ? { mostrar } : {}) } : null;
  });
  const calculados = Array.isArray(x.calculados)
    ? x.calculados.slice(0, 32).flatMap((o): CampoCalculado[] => (obj(o) && typeof o.nome === "string" && typeof o.formula === "string" && o.formula.length <= 1000 ? [{ nome: o.nome.slice(0, 255), formula: o.formula }] : []))
    : [];
  if (!valores.length && !calculados.length) return null;
  const recolhidos = Array.isArray(x.recolhidos) ? x.recolhidos.slice(0, 10_000).filter((k): k is string => typeof k === "string" && k.length <= 2000) : [];
  const segmentacoes = Array.isArray(x.segmentacoes) ? [...new Set(x.segmentacoes.filter(col))].slice(0, 16) : [];
  const filtros = lista(x.filtros, (o): FiltroDinamico => ({ ...campo(o), ocultos: Array.isArray(o.ocultos) ? o.ocultos.filter((s): s is string => typeof s === "string") : [] }));
  return {
    origem: x.origem,
    intervalo: { l1, c1, l2, c2 },
    ...(typeof x.tabela === "string" ? { tabela: x.tabela } : {}),
    linhas: lista(velha(x.linhas), campo),
    colunas: lista(velha(x.colunas), campo),
    valores,
    ...(filtros.length ? { filtros } : {}),
    ...(x.subtotais === true ? { subtotais: true } : {}),
    ...(x.ordem === "maior" || x.ordem === "menor" ? { ordem: x.ordem } : {}),
    ...(calculados.length ? { calculados } : {}),
    ...(recolhidos.length ? { recolhidos } : {}),
    ...(segmentacoes.length ? { segmentacoes } : {}),
  };
}

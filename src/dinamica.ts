import { chave, type Aba, type Celula, type Intervalo, type Planilha } from "./model";

/**
 * Tabela dinâmica (primeira versão): agrupa as linhas de um intervalo com cabeçalho por um campo (e, se quiser,
 * por um segundo campo nas colunas) e resume um campo de valores. O resultado são células comuns numa aba;
 * a definição fica guardada na aba de destino para "Atualizar".
 */

export type Resumo = "soma" | "contagem" | "media" | "maximo" | "minimo";

export interface DefinicaoDinamica {
  /** Aba e intervalo dos dados (a 1ª linha é o cabeçalho). */
  origem: string;
  intervalo: Intervalo;
  /** Colunas (índice na planilha) usadas como campos. */
  linhas: number;
  colunas?: number | undefined;
  valores: number;
  resumo: Resumo;
}

export const NOMES_RESUMO: Record<Resumo, string> = { soma: "Soma", contagem: "Contagem", media: "Média", maximo: "Máx.", minimo: "Mín." };

type Chave = string;
const textoDe = (cel: Celula | undefined): string => (cel?.texto ?? "").trim();
const VAZIO = "(vazio)";

/** Ordem dos rótulos: números pelo valor, textos em ordem alfabética, "(vazio)" no fim. */
function ordenar(rotulos: Map<Chave, { texto: string; valor: unknown }>): Chave[] {
  return [...rotulos.keys()].sort((a, b) => {
    const x = rotulos.get(a)!;
    const y = rotulos.get(b)!;
    if (x.texto === VAZIO || y.texto === VAZIO) return x.texto === VAZIO ? (y.texto === VAZIO ? 0 : 1) : -1;
    if (typeof x.valor === "number" && typeof y.valor === "number") return x.valor - y.valor;
    if (typeof x.valor === "number") return -1;
    if (typeof y.valor === "number") return 1;
    return x.texto.localeCompare(y.texto, "pt-BR", { sensitivity: "base", numeric: true });
  });
}

class Acumulador {
  soma = 0;
  n = 0;
  numeros = 0;
  max = -Infinity;
  min = Infinity;
  somar(v: unknown): void {
    this.n++;
    if (typeof v !== "number" || !Number.isFinite(v)) return;
    this.numeros++;
    this.soma += v;
    if (v > this.max) this.max = v;
    if (v < this.min) this.min = v;
  }
  resultado(r: Resumo): number | null {
    if (r === "contagem") return this.n;
    if (!this.numeros) return r === "soma" ? 0 : null;
    return r === "soma" ? this.soma : r === "media" ? this.soma / this.numeros : r === "maximo" ? this.max : this.min;
  }
}

export interface ResultadoDinamica {
  /** Matriz de valores (null = vazio), a 1ª linha é o cabeçalho; a última linha e a última coluna (se houver campo de colunas) são os totais. */
  celulas: Array<Array<string | number | null>>;
}

export function calcularDinamica(p: Planilha, def: DefinicaoDinamica): ResultadoDinamica | null {
  const aba = p.abas.find((a) => a.nome === def.origem);
  if (!aba) return null;
  const { l1, l2 } = def.intervalo;
  const cab = (c: number): string => textoDe(aba.celulas.get(chave(l1, c))) || `Coluna ${c + 1}`;
  const rotL = new Map<Chave, { texto: string; valor: unknown }>();
  const rotC = new Map<Chave, { texto: string; valor: unknown }>();
  const grade = new Map<string, Acumulador>();
  const acum = (k: string): Acumulador => grade.get(k) ?? grade.set(k, new Acumulador()).get(k)!;
  const rotulo = (c: number, l: number, m: Map<Chave, { texto: string; valor: unknown }>): Chave => {
    const cel = aba.celulas.get(chave(l, c));
    const texto = textoDe(cel) || VAZIO;
    const k = texto.toLocaleLowerCase("pt-BR");
    if (!m.has(k)) m.set(k, { texto, valor: cel?.valor ?? null });
    return k;
  };
  for (let l = l1 + 1; l <= l2; l++) {
    // linha toda vazia no fim do intervalo não conta
    const v = aba.celulas.get(chave(l, def.valores))?.valor ?? null;
    const kl = rotulo(def.linhas, l, rotL);
    const kc = def.colunas !== undefined ? rotulo(def.colunas, l, rotC) : "";
    if (v === null && kl === VAZIO.toLowerCase() && (def.colunas === undefined || kc === VAZIO.toLowerCase())) continue;
    for (const k of [`${kl}\u0000${kc}`, `${kl}\u0000*`, `*\u0000${kc}`, "*\u0000*"]) acum(k).somar(v);
  }
  const linhas = ordenar(rotL);
  const colunas = def.colunas !== undefined ? ordenar(rotC) : [];
  const nomeValor = `${NOMES_RESUMO[def.resumo]} de ${cab(def.valores)}`;
  const val = (kl: string, kc: string): number | null => grade.get(`${kl}\u0000${kc}`)?.resultado(def.resumo) ?? null;
  const saida: Array<Array<string | number | null>> = [];
  if (def.colunas === undefined) {
    saida.push([cab(def.linhas), nomeValor]);
    for (const kl of linhas) saida.push([rotL.get(kl)!.texto, val(kl, "*")]);
    saida.push(["Total geral", val("*", "*")]);
  } else {
    saida.push([nomeValor, ...colunas.map(() => null), null]);
    saida.push([`${cab(def.linhas)} \\ ${cab(def.colunas)}`, ...colunas.map((kc) => rotC.get(kc)!.texto), "Total geral"]);
    for (const kl of linhas) saida.push([rotL.get(kl)!.texto, ...colunas.map((kc) => val(kl, kc)), val(kl, "*")]);
    saida.push(["Total geral", ...colunas.map((kc) => val("*", kc)), val("*", "*")]);
  }
  return { celulas: saida };
}

/** Aba nova com o resultado; a definição vai junto (para Atualizar). */
export function preencherAba(destino: Aba, r: ResultadoDinamica, estiloCab: number, estiloTotal: number, fmt: (n: number) => string = String): void {
  destino.celulas = new Map();
  r.celulas.forEach((linha, l) =>
    linha.forEach((v, c) => {
      if (v === null) return;
      const total = l === r.celulas.length - 1 || (r.celulas[0]!.length > 2 && c === linha.length - 1 && l > 0);
      const cabecalho = l === 0 || (r.celulas[0]!.length > 2 && l === 1);
      destino.celulas.set(chave(l, c), { valor: v, texto: typeof v === "number" ? fmt(v) : v, estilo: cabecalho ? estiloCab : total ? estiloTotal : 0 });
    }),
  );
  destino.linhas = r.celulas.length;
  destino.colunas = Math.max(...r.celulas.map((x) => x.length));
}

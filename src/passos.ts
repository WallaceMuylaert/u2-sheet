import { analisar, avaliar, contextoDaCelula, ErroF, modoDaRegiao, paraTexto, type Contexto, type Escalar, type Nodo, type V } from "./formulas";
import type { Planilha } from "./model";
import type { Regiao } from "./numfmt";

/** Fórmulas → Avaliar fórmula: resolve uma parte de cada vez, na ordem em que o Excel resolve. */

/** Funções que usam a referência, não o valor dela, ou que criam nomes próprios: resolvidas de uma vez. */
const INTEIRAS = new Set([
  "ROW", "COLUMN", "ROWS", "COLUMNS", "OFFSET", "CELL", "SUBTOTAL", "AGGREGATE", "ISREF", "FORMULATEXT", "ISFORMULA", "AREAS", "SHEET", "SHEETS", "ANCHORARRAY", "SINGLE",
  "LET", "LAMBDA", "MAP", "REDUCE", "SCAN", "BYROW", "BYCOL", "MAKEARRAY", "GROUPBY", "PIVOTBY", "ISOMITTED",
]);
const MARCA = "\u0001";

export interface Trecho {
  antes: string;
  /** A parte que o próximo passo resolve (vazia quando acabou). */
  alvo: string;
  depois: string;
}

export class Passos {
  readonly #raiz: Nodo;
  readonly #c: Contexto;
  readonly #r: Regiao;
  /** Parte da fórmula → o valor que tomou o lugar dela. As contas usam sempre a fórmula original. */
  readonly #feitas = new Map<Nodo, Nodo>();

  constructor(p: Planilha, aba: number, l: number, c: number, formula: string, regiao: Regiao) {
    this.#raiz = analisar(formula);
    this.#c = contextoDaCelula(p, aba, l, c, regiao);
    this.#r = regiao;
  }

  get acabou(): boolean {
    return this.#proximo(this.#raiz) === null;
  }

  /** Resolve a parte marcada. Lança erro se ela usa uma função que não calculamos. */
  avancar(): void {
    const n = this.#proximo(this.#raiz);
    if (n) this.#feitas.set(n, literal(avaliar(n, this.#c), n === this.#raiz));
  }

  reiniciar(): void {
    this.#feitas.clear();
  }

  get texto(): Trecho {
    const escrever = (marcada: Nodo | null): string => paraTexto(this.#montar(this.#raiz, marcada), modoDaRegiao(this.#r), this.#r.funcoes ?? (this.#r.decimal === "," ? "pt" : "tela"));
    const alvo = this.#proximo(this.#raiz);
    const tudo = escrever(null);
    if (!alvo) return { antes: tudo, alvo: "", depois: "" };
    const com = escrever(alvo);
    const i = com.indexOf(MARCA);
    const depois = com.slice(i + 1);
    return { antes: com.slice(0, i), alvo: tudo.slice(i, tudo.length - depois.length), depois };
  }

  /** A fórmula com as partes já resolvidas trocadas pelo valor. */
  #montar(n: Nodo, marcada: Nodo | null): Nodo {
    if (n === marcada) return { t: "nome", nome: MARCA };
    const feita = this.#feitas.get(n);
    if (feita) return feita;
    const m = (x: Nodo): Nodo => this.#montar(x, marcada);
    switch (n.t) {
      case "un": return { ...n, x: m(n.x) };
      case "pct": return { ...n, x: m(n.x) };
      case "bin": return { ...n, a: m(n.a), b: m(n.b) };
      case "fn": return { ...n, args: n.args.map(m) };
      default: return n;
    }
  }

  #proximo(n: Nodo): Nodo | null {
    if (this.#feitas.has(n)) return null;
    switch (n.t) {
      case "num": case "str": case "bool": case "err": case "vazio": case "matriz": case "valor": return null;
      case "un": case "pct": return this.#proximo(n.x) ?? n;
      case "bin": return n.op === ":" || n.op === " " || n.op === "," ? n : (this.#proximo(n.a) ?? this.#proximo(n.b) ?? n);
      case "fn": {
        if (n.local || n.orig || INTEIRAS.has(n.nome)) return n;
        const [a, b, c] = n.args;
        if (n.nome === "IF" && a) {
          const falta = this.#argumento(a);
          if (falta) return falta;
          // só o lado escolhido é resolvido
          const x = avaliar(a, this.#c);
          const v = Array.isArray(x) ? x[0]?.[0] : x;
          const lado = Array.isArray(x) || v instanceof ErroF || typeof v === "string" ? undefined : v ? b : c;
          return (lado && this.#argumento(lado)) ?? n;
        }
        // as outras escolhas: resolve a pergunta e depois a função toda
        if (/^(?:IFERROR|IFNA|IFS|SWITCH|CHOOSE)$/.test(n.nome)) return (a && this.#argumento(a)) ?? n;
        for (const x of n.args) {
          const falta = this.#argumento(x);
          if (falta) return falta;
        }
        return n;
      }
      default: return n;
    }
  }

  /** Dentro de uma função, intervalo continua escrito como intervalo: SOMA(A1:A3). */
  #argumento(x: Nodo): Nodo | null {
    if (x.t === "range" || x.t === "tabelaRef") return null;
    if (x.t === "nome" && !this.#feitas.has(x) && Array.isArray(avaliar(x, this.#c))) return null;
    return this.#proximo(x);
  }
}

/** Valor na forma de um pedaço de fórmula. Matriz grande aparece cortada (é só para mostrar). */
function literal(v: V, final: boolean): Nodo {
  const um = (x: Escalar): Nodo =>
    x instanceof ErroF ? { t: "err", v: x.codigo } : typeof x === "number" ? { t: "num", v: Number(x.toPrecision(15)) } : typeof x === "string" ? { t: "str", v: x } : typeof x === "boolean" ? { t: "bool", v: x } : { t: "num", v: 0 };
  if (!Array.isArray(v)) return um(v);
  if (v.length === 1 && v[0]!.length === 1 && final) return um(v[0]![0]!);
  return { t: "matriz", v: v.slice(0, 20).map((l) => l.slice(0, 10).map((x) => (x instanceof ErroF ? { erro: x.codigo } : (x ?? 0)))) };
}

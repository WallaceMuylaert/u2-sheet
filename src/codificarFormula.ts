import { analisar, type Nodo } from "./formulas";
import { FUNCOES_BIFF } from "./xlsbformula";

/**
 * O caminho inverso de `decodificarFormula`: o texto da fórmula (como guardado, em inglês) vira a lista de "ptgs"
 * do .xls (BIFF8) ou do .xlsb (BIFF12). O que não der para escrever (nomes definidos, tabelas, LET, funções fora da
 * tabela do Excel 2007…) devolve null: a célula vai só com o valor, nunca com uma fórmula errada.
 */
export interface ContextoCodificacao {
  /** .xls (BIFF8): linhas de 2 bytes, colunas de 1 (até 65536 × 256) e texto com byte de opções. */
  b8: boolean;
  /** Índice da referência externa (EXTERNSHEET) da aba com esse nome; null se a aba não existe. */
  aba(nome: string): number | null;
}

class NaoDa extends Error {}

const POR_NOME = new Map<string, [number, number]>(Object.entries(FUNCOES_BIFF).map(([i, [nome, n]]) => [nome, [Number(i), n]]));
const OPERADORES: Record<string, number> = { "+": 3, "-": 4, "*": 5, "/": 6, "^": 7, "&": 8, "<": 9, "<=": 10, "=": 11, ">=": 12, ">": 13, "<>": 14 };
const ERROS: Record<string, number> = { "#NULL!": 0x00, "#DIV/0!": 0x07, "#VALUE!": 0x0f, "#REF!": 0x17, "#NAME?": 0x1d, "#NUM!": 0x24, "#N/A": 0x2a };

export function codificarFormula(formula: string, ctx: ContextoCodificacao): Uint8Array | null {
  let arvore: Nodo;
  try {
    arvore = analisar(formula.replace(/^=/, ""));
  } catch {
    return null;
  }
  const out: number[] = [];
  const u16 = (n: number): void => void out.push(n & 0xff, (n >> 8) & 0xff);
  const u32 = (n: number): void => void out.push(n & 0xff, (n >>> 8) & 0xff, (n >>> 16) & 0xff, (n >>> 24) & 0xff);
  const linha = (l: number): void => (ctx.b8 ? u16(l) : u32(l));
  const maxL = ctx.b8 ? 65535 : 1048575;
  const maxC = ctx.b8 ? 255 : 16383;
  /** Coluna com as bandeiras de relativa (linha: bit 15, coluna: bit 14). */
  const coluna = (c: number, absL: boolean, absC: boolean): void => u16((c & maxC) | (absC ? 0 : 0x4000) | (absL ? 0 : 0x8000));
  const ponto = (p: { l: number; c: number }): void => {
    if (p.l < 0 || p.l > maxL || p.c < 0 || p.c > maxC) throw new NaoDa();
  };
  const ixti = (aba: string | null): number | null => {
    if (aba === null) return null;
    const i = ctx.aba(aba);
    if (i === null) throw new NaoDa();
    return i;
  };
  const emitir = (n: Nodo, comoReferencia: boolean): void => {
    switch (n.t) {
      case "num":
        if (Number.isInteger(n.v) && n.v >= 0 && n.v <= 65535) { out.push(0x1e); u16(n.v); }
        else { out.push(0x1f); out.push(...new Uint8Array(new Float64Array([n.v]).buffer)); }
        return;
      case "str": {
        if (n.v.length > 255) throw new NaoDa();
        out.push(0x17);
        if (ctx.b8) { out.push(n.v.length, 1); for (const ch of n.v) u16(ch.charCodeAt(0)); }
        else { u16(n.v.length); for (const ch of n.v) u16(ch.charCodeAt(0)); }
        return;
      }
      case "bool": out.push(0x1d, n.v ? 1 : 0); return;
      case "err": {
        const k = ERROS[n.v];
        if (k === undefined) throw new NaoDa();
        out.push(0x1c, k);
        return;
      }
      case "vazio": out.push(0x16); return;
      case "ref": {
        ponto(n.p);
        const x = ixti(n.aba);
        const classe = comoReferencia ? 0x20 : 0x40;
        if (x === null) { out.push(0x04 | classe); linha(n.p.l); coluna(n.p.c, n.p.absL, n.p.absC); }
        else { out.push(0x1a | classe); u16(x); linha(n.p.l); coluna(n.p.c, n.p.absL, n.p.absC); }
        return;
      }
      case "range": {
        ponto(n.a);
        ponto(n.b);
        const x = ixti(n.aba);
        if (x === null) out.push(0x25);
        else { out.push(0x3b); u16(x); }
        linha(n.a.l);
        linha(n.b.l);
        coluna(n.a.c, n.a.absL, n.a.absC);
        coluna(n.b.c, n.b.absL, n.b.absC);
        return;
      }
      case "un": emitir(n.x, false); out.push(n.op === "-" ? 0x13 : 0x12); return;
      case "pct": emitir(n.x, false); out.push(0x14); return;
      case "bin": {
        const op = OPERADORES[n.op];
        emitir(n.a, false);
        emitir(n.b, false);
        if (op !== undefined) { out.push(op); return; }
        if (n.op === ":") { out.push(0x11); return; }
        throw new NaoDa();
      }
      case "fn": {
        if (n.local || n.orig !== undefined) throw new NaoDa();
        const f = POR_NOME.get(n.nome);
        if (!f) throw new NaoDa();
        const [idx, fixo] = f;
        for (const a of n.args) emitir(a, true);
        if (fixo >= 0) {
          if (n.args.length !== fixo) throw new NaoDa();
          out.push(0x41);
          u16(idx);
        } else {
          out.push(0x42, n.args.length);
          u16(idx);
        }
        return;
      }
      default:
        throw new NaoDa();
    }
  };
  try {
    emitir(arvore, false);
  } catch (e) {
    if (e instanceof NaoDa) return null;
    throw e;
  }
  return new Uint8Array(out);
}

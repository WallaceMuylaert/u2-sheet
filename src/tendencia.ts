import type { LinhaDeTendencia, TipoTendencia } from "./model";

/** Linha de tendência dos gráficos: a curva que mais se aproxima dos pontos, a equação dela e o R². */

export const NOMES_TENDENCIA: Record<TipoTendencia, string> = { linear: "Linear", exponencial: "Exponencial", logaritmica: "Logarítmica", polinomial: "Polinomial", potencia: "Potência", media: "Média móvel" };

export interface CurvaDeTendencia {
  /** Pontos da média móvel; nas outras, a curva é contínua e vale `f`. */
  pontos?: Array<{ x: number; y: number }>;
  f?: (x: number) => number;
  equacao: string;
  r2: number | null;
}

interface Reta {
  a: number;
  b: number;
  r2: number;
}
function reta(x: number[], y: number[]): Reta | null {
  const n = x.length;
  const mx = x.reduce((s, v) => s + v, 0) / n;
  const my = y.reduce((s, v) => s + v, 0) / n;
  let [sxy, sxx, syy] = [0, 0, 0];
  x.forEach((v, i) => ([sxy, sxx, syy] = [sxy + (v - mx) * (y[i]! - my), sxx + (v - mx) ** 2, syy + (y[i]! - my) ** 2]));
  if (!sxx) return null;
  const b = sxy / sxx;
  return { a: my - b * mx, b, r2: syy ? (sxy * sxy) / (sxx * syy) : 1 };
}

/** Coeficientes (do termo constante para cima) do polinômio de mínimos quadrados, com x centrado para não perder precisão. */
function polinomio(x: number[], y: number[], grau: number): { coef: number[]; meio: number; escala: number } | null {
  const meio = (Math.min(...x) + Math.max(...x)) / 2;
  const escala = (Math.max(...x) - Math.min(...x)) / 2;
  if (!escala) return null;
  const u = x.map((v) => (v - meio) / escala);
  const m = grau + 1;
  const A = Array.from({ length: m }, (_, i) => [...Array.from({ length: m }, (_, j) => u.reduce((s, v) => s + v ** (i + j), 0)), u.reduce((s, v, k) => s + v ** i * y[k]!, 0)]);
  for (let c = 0; c < m; c++) {
    let p = c;
    for (let l = c + 1; l < m; l++) if (Math.abs(A[l]![c]!) > Math.abs(A[p]![c]!)) p = l;
    [A[c], A[p]] = [A[p]!, A[c]!];
    if (Math.abs(A[c]![c]!) < 1e-12) return null;
    for (let l = 0; l < m; l++) {
      if (l === c) continue;
      const k = A[l]![c]! / A[c]![c]!;
      for (let j = c; j <= m; j++) A[l]![j]! -= k * A[c]![j]!;
    }
  }
  return { coef: A.map((l, i) => l[m]! / l[i]!), meio, escala };
}
/** Desfaz a centragem: os coeficientes em x, para mostrar a equação. */
function emX({ coef, meio, escala }: { coef: number[]; meio: number; escala: number }): number[] {
  let r = [0];
  for (let i = coef.length - 1; i >= 0; i--) {
    // r = r · (x − meio) / escala + coef[i]
    const nova = Array.from({ length: r.length + 1 }, () => 0);
    r.forEach((c, k) => {
      nova[k]! -= (c * meio) / escala;
      nova[k + 1]! += c / escala;
    });
    nova[0]! += coef[i]!;
    r = nova;
  }
  return r.slice(0, coef.length);
}

/** Número curto para a equação: 4 algarismos significativos, no máximo. */
function curto(n: number, decimal: string): string {
  const a = Math.abs(n);
  const t = a !== 0 && (a < 1e-4 || a >= 1e7) ? a.toExponential(3).replace("e+", "E+").replace("e-", "E-") : String(a >= 1000 ? Math.round(a * 10) / 10 : Number(a.toPrecision(4)));
  return (n < 0 ? "-" : "") + t.replace(".", decimal);
}
const SOBRESCRITO = ["", "", "²", "³", "⁴", "⁵", "⁶"];

/** null: não dá para traçar (pontos de menos, ou zero e negativos onde a conta usa logaritmo). */
export function calcularTendencia(t: LinhaDeTendencia, xs: Array<number | null>, ys: Array<number | null>, decimal = ","): CurvaDeTendencia | null {
  const pontos = ys.flatMap((y, i) => (y !== null && xs[i] !== null && xs[i] !== undefined ? [{ x: xs[i]!, y }] : []));
  const n = (v: number): string => curto(v, decimal);
  const mais = (v: number): string => `${v < 0 ? " - " : " + "}${n(Math.abs(v))}`;
  if (t.tipo === "media") {
    const p = Math.max(2, Math.trunc(t.periodos ?? 2));
    if (pontos.length < p) return null;
    return { pontos: pontos.slice(p - 1).map((q, i) => ({ x: q.x, y: pontos.slice(i, i + p).reduce((s, v) => s + v.y, 0) / p })), equacao: "", r2: null };
  }
  if (pontos.length < 2) return null;
  const x = pontos.map((p) => p.x);
  const y = pontos.map((p) => p.y);
  const logX = t.tipo === "logaritmica" || t.tipo === "potencia";
  const logY = t.tipo === "exponencial" || t.tipo === "potencia";
  if ((logX && x.some((v) => v <= 0)) || (logY && y.some((v) => v <= 0))) return null;
  if (t.tipo === "polinomial") {
    const grau = Math.min(6, Math.max(2, Math.trunc(t.grau ?? 2)));
    if (new Set(x).size <= grau) return null;
    const p = polinomio(x, y, grau);
    if (!p) return null;
    const f = (v: number): number => p.coef.reduceRight((s, c) => (s * (v - p.meio)) / p.escala + c, 0);
    const my = y.reduce((s, v) => s + v, 0) / y.length;
    const total = y.reduce((s, v) => s + (v - my) ** 2, 0);
    const c = emX(p);
    const equacao = c.map((v, i) => ({ v, i })).reverse().map(({ v, i }, k) => `${k ? mais(v) : n(v)}${i ? `x${SOBRESCRITO[i]}` : ""}`).join("");
    return { f, equacao: `y = ${equacao}`, r2: total ? 1 - y.reduce((s, v, i) => s + (v - f(x[i]!)) ** 2, 0) / total : 1 };
  }
  // reta, ou reta entre os logaritmos
  const r = reta(logX ? x.map(Math.log) : x, logY ? y.map(Math.log) : y);
  if (!r) return null;
  const A = Math.exp(r.a);
  switch (t.tipo) {
    case "exponencial": return { f: (v) => A * Math.exp(r.b * v), equacao: `y = ${n(A)}e^(${n(r.b)}x)`, r2: r.r2 };
    case "potencia": return { f: (v) => A * v ** r.b, equacao: `y = ${n(A)}x^${n(r.b)}`, r2: r.r2 };
    case "logaritmica": return { f: (v) => r.a + r.b * Math.log(v), equacao: `y = ${n(r.b)}ln(x)${mais(r.a)}`, r2: r.r2 };
    default: return { f: (v) => r.a + r.b * v, equacao: `y = ${n(r.b)}x${mais(r.a)}`, r2: r.r2 };
  }
}

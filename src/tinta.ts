import type { Ponto2 } from "./formas";

/** Desenho à mão: cada risco vira uma forma livre (`custGeom`), que o Excel mostra, move e formata. */

/** Tira os pontos que não mudam o risco (Ramer–Douglas–Peucker). */
export function simplificar(p: Ponto2[], tolerancia = 0.6): Ponto2[] {
  if (p.length < 3) return p;
  const fica = new Set([0, p.length - 1]);
  const pilha: Array<[number, number]> = [[0, p.length - 1]];
  while (pilha.length) {
    const [i, j] = pilha.pop()!;
    const [a, b] = [p[i]!, p[j]!];
    const comp = Math.hypot(b[0] - a[0], b[1] - a[1]);
    let [pior, onde] = [tolerancia, -1];
    for (let k = i + 1; k < j; k++) {
      const q = p[k]!;
      const d = comp < 1e-9 ? Math.hypot(q[0] - a[0], q[1] - a[1]) : Math.abs((b[0] - a[0]) * (a[1] - q[1]) - (a[0] - q[0]) * (b[1] - a[1])) / comp;
      if (d > pior) [pior, onde] = [d, k];
    }
    if (onde > 0) {
      fica.add(onde);
      pilha.push([i, onde], [onde, j]);
    }
  }
  return [...fica].sort((a, b) => a - b).map((i) => p[i]!);
}

const EMU = 9525;

/** O caminho em `custGeom` (curvas suaves pelos pontos) e o retângulo que ele ocupa. */
export function geometriaDoRisco(pontos: Ponto2[]): { xml: string; r: { x: number; y: number; w: number; h: number } } {
  const p = simplificar(pontos);
  const [xs, ys] = [p.map((q) => q[0]), p.map((q) => q[1])];
  const r = { x: Math.min(...xs), y: Math.min(...ys), w: Math.max(1, Math.max(...xs) - Math.min(...xs)), h: Math.max(1, Math.max(...ys) - Math.min(...ys)) };
  const pt = ([x, y]: Ponto2): string => `<a:pt x="${Math.round((Math.min(Math.max(x, r.x), r.x + r.w) - r.x) * EMU)}" y="${Math.round((Math.min(Math.max(y, r.y), r.y + r.h) - r.y) * EMU)}"/>`;
  let d = `<a:moveTo>${pt(p[0]!)}</a:moveTo>`;
  if (p.length === 1) d += `<a:lnTo>${pt([p[0]![0] + 0.5, p[0]![1]])}</a:lnTo>`;
  // Catmull-Rom → Bézier: a curva passa por todos os pontos
  for (let i = 0; i < p.length - 1; i++) {
    const [a, b, c, e] = [p[i - 1] ?? p[i]!, p[i]!, p[i + 1]!, p[i + 2] ?? p[i + 1]!];
    d += `<a:cubicBezTo>${pt([b[0] + (c[0] - a[0]) / 6, b[1] + (c[1] - a[1]) / 6])}${pt([c[0] - (e[0] - b[0]) / 6, c[1] - (e[1] - b[1]) / 6])}${pt(c)}</a:cubicBezTo>`;
  }
  return { xml: `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="${Math.round(r.w * EMU)}" h="${Math.round(r.h * EMU)}" fill="none">${d}</a:path></a:pathLst></a:custGeom>`, r };
}

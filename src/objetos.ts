import type { Retangulo } from "./grafico";

/** Alinhar e distribuir objetos (Layout → Alinhar): só a conta das posições novas. */

export type Alinhamento = "esquerda" | "centro" | "direita" | "topo" | "meio" | "base" | "distribuirH" | "distribuirV";

export const ALINHAMENTOS: Array<[Alinhamento, string]> = [
  ["esquerda", "Alinhar à esquerda"], ["centro", "Centralizar na horizontal"], ["direita", "Alinhar à direita"],
  ["topo", "Alinhar em cima"], ["meio", "Centralizar na vertical"], ["base", "Alinhar embaixo"],
  ["distribuirH", "Distribuir na horizontal"], ["distribuirV", "Distribuir na vertical"],
];

/** O canto novo de cada retângulo, na mesma ordem. Como o Excel: a referência é o conjunto todo; distribuir deixa vãos iguais. */
export function alinhar(rs: Retangulo[], como: Alinhamento): Array<{ x: number; y: number }> {
  const x1 = Math.min(...rs.map((r) => r.x));
  const y1 = Math.min(...rs.map((r) => r.y));
  const x2 = Math.max(...rs.map((r) => r.x + r.w));
  const y2 = Math.max(...rs.map((r) => r.y + r.h));
  if (como === "distribuirH" || como === "distribuirV") {
    const [p, t] = como === "distribuirH" ? (["x", "w"] as const) : (["y", "h"] as const);
    const ordem = rs.map((_, i) => i).sort((a, b) => rs[a]![p] + rs[a]![t] / 2 - (rs[b]![p] + rs[b]![t] / 2));
    const total = p === "x" ? x2 - x1 : y2 - y1;
    const vao = (total - rs.reduce((s, r) => s + r[t], 0)) / Math.max(1, rs.length - 1);
    const novos = rs.map((r) => ({ x: r.x, y: r.y }));
    let onde = p === "x" ? x1 : y1;
    for (const i of ordem) {
      novos[i]![p] = onde;
      onde += rs[i]![t] + vao;
    }
    return novos;
  }
  return rs.map((r) => ({
    x: como === "esquerda" ? x1 : como === "direita" ? x2 - r.w : como === "centro" ? (x1 + x2 - r.w) / 2 : r.x,
    y: como === "topo" ? y1 : como === "base" ? y2 - r.h : como === "meio" ? (y1 + y2 - r.h) / 2 : r.y,
  }));
}

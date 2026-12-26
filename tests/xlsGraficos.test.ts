// @ts-ignore sem tipos do node
import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { lerXls } from "../src/xls";
import { biff, desenhoDaAba, ole, rec, workbookComFormulas } from "./biff";

const { u16, f64 } = biff;

describe(".xls: gráficos", () => {
  it("lê os 8 tipos de um .xls gravado pelo LibreOffice (tipo, título, séries, legenda e posição)", () => {
    const p = lerXls(new Uint8Array(readFileSync(new URL("./fixtures/graficos.xls", import.meta.url))));
    const g = p.abas[0]!.graficos ?? [];
    expect(g.map((x) => x.tipo)).toEqual(["coluna", "barra", "linha", "area", "pizza", "dispersao", "radar", "combinacao"]);
    expect(g.map((x) => x.titulo)).toEqual(g.map((x) => `Gráfico ${x.tipo}`));
    expect(g[0]!.series).toEqual([
      { valores: "Vendas!$B$2:$B$4", nomeRef: "Vendas!$B$1", categorias: "Vendas!$A$2:$A$4" },
      { valores: "Vendas!$C$2:$C$4", nomeRef: "Vendas!$C$1", categorias: "Vendas!$A$2:$A$4" },
    ]);
    expect(g[5]!.series[0]).toMatchObject({ x: "Vendas!$B$2:$B$4", valores: "Vendas!$C$2:$C$4" });
    expect(g[7]!.series.map((s) => s.tipoSerie)).toEqual(["coluna", "linha"]);
    expect(g.every((x) => x.legenda === "b")).toBe(true);
    expect(g[2]).toMatchObject({ l: 6, c: 6 });
    expect(g[0]!.largura).toBeGreaterThan(250);
    expect(g[0]!.altura).toBeGreaterThan(150);
  });

  it("a aba continua depois do gráfico (antes parava no fim do gráfico e perdia o resto)", () => {
    const area = (l1: number, l2: number, c: number): number[] => [0x25, ...u16(l1), ...u16(l2), ...u16(c | 0xc000), ...u16(c | 0xc000)];
    const ai = (id: number, rgce: number[]): number[] => rec(0x1051, [id, 2, ...u16(0), ...u16(0), ...u16(rgce.length), ...rgce]);
    const grafico = [
      rec(0x0809, [...u16(0x0600), ...u16(0x0020), ...u16(0), ...u16(1997), 0, 0, 0, 0, 0, 0, 0, 0]),
      rec(0x1003, new Array(12).fill(0)), rec(0x1033, []), ai(1, area(1, 3, 1)), ai(2, area(1, 3, 0)), rec(0x1034, []),
      rec(0x1014, new Array(20).fill(0)), rec(0x1033, []), rec(0x1017, [...u16(0), ...u16(150), ...u16(1 | 2)]),
      rec(0x101f, [...f64(0), ...f64(50), ...f64(0), ...f64(0), ...f64(0), ...u16(0)]),
      rec(0x1034, []),
      rec(0x000a, []),
    ];
    const merge = rec(0x00e5, [...u16(1), ...u16(5), ...u16(6), ...u16(0), ...u16(1)]);
    const wb = workbookComFormulas([], [], { aba: [...desenhoDaAba(0, { c1: 2, dx1: 0, l1: 1, dy1: 0, c2: 6, dx2: 0, l2: 10, dy2: 0 }), ...grafico, merge] });
    const aba = lerXls(ole(wb)).abas[0]!;
    expect(aba.graficos).toHaveLength(1);
    expect(aba.graficos![0]).toMatchObject({ tipo: "barra", empilhado: true, eixoMin: 0, eixoMax: 50, l: 1, c: 2, legenda: null, titulo: null });
    expect(aba.graficos![0]!.series[0]).toMatchObject({ valores: "B2:B4", categorias: "A2:A4" });
    expect(aba.mesclagens).toEqual([{ l1: 5, l2: 6, c1: 0, c2: 1 }]);
  });
});

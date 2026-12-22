import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { escreverXlsx } from "../src/escrever";
import { dadosDoGrafico, degrausDaCascata, desenharGrafico, graficoDaSelecao } from "../src/grafico";
import type { Grafico, TipoGrafico } from "../src/model";
import { lerXlsx } from "../src/xlsx";

const base = () => lerCsv("Mês;Vendas;Meta;Peso\nJan;10;12;3\nFev;-4;12;5\nMar;7;12;1\nAbr;5;12;2");
const area = { l1: 0, c1: 0, l2: 4, c2: 3 };
const ctxFalso = () => new Proxy({ measureText: () => ({ width: 20 }) }, { get: (t, k) => (k in t ? (t as never)[k] : () => undefined), set: () => true }) as never;

const idaEVolta = (tipo: TipoGrafico, i = area): { antes: Grafico; depois: Grafico } => {
  const p = base();
  const g = graficoDaSelecao(p.abas[0]!, i, tipo)!;
  p.abas[0]!.graficos = [g];
  const volta = lerXlsx(escreverXlsx(p));
  return { antes: g, depois: volta.abas[0]!.graficos![0]! };
};

describe("gráficos novos", () => {
  it("combinação: 1ª série em colunas, as outras em linha; volta igual do .xlsx", () => {
    const { antes, depois } = idaEVolta("combinacao");
    expect(antes.series.map((s) => s.tipoSerie)).toEqual(["coluna", "linha", "linha"]);
    expect(depois.tipo).toBe("combinacao");
    expect(depois.series.map((s) => s.tipoSerie)).toEqual(["coluna", "linha", "linha"]);
  });

  it("radar volta como radar", () => {
    expect(idaEVolta("radar").depois.tipo).toBe("radar");
  });

  it("bolhas: X, Y e tamanho de 3 em 3 colunas", () => {
    const { antes, depois } = idaEVolta("bolhas", { l1: 0, c1: 1, l2: 4, c2: 3 });
    expect(antes.series[0]).toMatchObject({ x: "Planilha1!$B$2:$B$5", valores: "Planilha1!$C$2:$C$5", tamanhos: "Planilha1!$D$2:$D$5" });
    expect(depois.tipo).toBe("bolhas");
    expect(depois.series[0]!.tamanhos).toBe("Planilha1!$D$2:$D$5");
  });

  it("cascata: acumula; grava como colunas e volta como cascata", () => {
    expect(degrausDaCascata([10, -4, null, 7])).toEqual([{ ini: 0, fim: 10 }, { ini: 10, fim: 6 }, null, { ini: 6, fim: 13 }]);
    const { antes, depois } = idaEVolta("cascata");
    expect(antes.series).toHaveLength(1);
    expect(depois.tipo).toBe("cascata");
  });

  it("todos desenham sem erro", () => {
    const p = base();
    for (const tipo of ["combinacao", "radar", "bolhas", "cascata"] as TipoGrafico[]) {
      const g = graficoDaSelecao(p.abas[0]!, tipo === "bolhas" ? { l1: 0, c1: 1, l2: 4, c2: 3 } : area, tipo)!;
      const d = dadosDoGrafico(p, 0, g);
      expect(() => desenharGrafico(ctxFalso(), g, d, { x: 0, y: 0, w: 400, h: 300 }, { fundo: "#fff", texto: "#000", grade: "#ccc", borda: "#999" }, String)).not.toThrow();
    }
  });
});

describe("limites do eixo", async () => {
  const { escalaComLimites } = await import("../src/grafico");
  it("respeita mínimo e máximo escolhidos", () => {
    const e = escalaComLimites({ eixoMin: 2, eixoMax: 9 }, 0, 20, true);
    expect([e.min, e.max, e.ticks[0], e.ticks.at(-1)]).toEqual([2, 9, 2, 9]);
  });
  it("grava e lê de volta", () => {
    const p = base();
    const g = graficoDaSelecao(p.abas[0]!, area, "coluna")!;
    Object.assign(g, { eixoMin: -5, eixoMax: 15 });
    p.abas[0]!.graficos = [g];
    const volta = lerXlsx(escreverXlsx(p)).abas[0]!.graficos![0]!;
    expect([volta.eixoMin, volta.eixoMax]).toEqual([-5, 15]);
  });
});

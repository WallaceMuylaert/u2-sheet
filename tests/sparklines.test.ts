// @ts-ignore sem tipos do node
import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { lerSparklines, valoresSparkline } from "../src/sparklines";
import { lerXlsx } from "../src/xlsx";

const grupo = (inner: string, attrs = "") =>
  `<x14:sparklineGroup xmlns:x14="x" xmlns:xm="y"${attrs}><x14:colorSeries rgb="FF00B050"/>${inner}</x14:sparklineGroup>`;

describe("minigráficos (sparklines)", () => {
  it("lê tipo, cor, faixa com aba entre aspas e a célula", () => {
    const [g] = lerSparklines([grupo(`<x14:sparklines><x14:sparkline><xm:f>'Outra aba'!$A$2:$A$6</xm:f><xm:sqref>F3</xm:sqref></x14:sparkline></x14:sparklines>`, ' type="column" negative="1"')], []);
    expect(g!.tipo).toBe("column");
    expect(g!.negativos).toBe(true);
    expect(g!.cor).toBe("#00B050");
    expect(g!.itens).toEqual([{ l: 2, c: 5, aba: "Outra aba", l1: 1, c1: 0, l2: 5, c2: 0 }]);
  });

  it("sem f ou com #REF! fica de fora", () => {
    expect(lerSparklines([grupo(`<x14:sparklines><x14:sparkline><xm:f>#REF!</xm:f><xm:sqref>A1</xm:sqref></x14:sparkline></x14:sparklines>`)], [])).toEqual([]);
  });

  it("os do arquivo de teste viram valores da outra aba", () => {
    const p = lerXlsx(new Uint8Array(readFileSync(new URL("./fixtures/preservar.xlsx", import.meta.url))));
    const a = p.abas.find((x) => x.preservado?.sparklines)!;
    const grupos = lerSparklines(a.preservado!.sparklines!, p.tema ?? []);
    expect(grupos.length).toBeGreaterThan(0);
    const s = grupos[0]!.itens[0]!;
    const v = valoresSparkline(p, a, s);
    expect(v.length).toBe(Math.max(s.l2 - s.l1, s.c2 - s.c1) + 1);
    expect(v.some((x) => typeof x === "number")).toBe(true);
  });
});

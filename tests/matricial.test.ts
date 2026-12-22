import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { comandoCelulas, matrizDaCelula, mudancasMatriz } from "../src/edicao";
import { escreverXlsx } from "../src/escrever";
import { recalcular } from "../src/formulas";
import { chave } from "../src/model";
import { lerXlsx } from "../src/xlsx";

const v = (a: { celulas: Map<string, { valor: unknown }> }, l: number, c: number) => a.celulas.get(chave(l, c))?.valor ?? null;

describe("fórmula matricial (Ctrl+Shift+Enter)", () => {
  const montar = () => {
    const p = lerCsv("1;10\n2;20\n3;30");
    return { p, a: p.abas[0]! };
  };

  it("preenche o intervalo fixo; o que sobra vira #N/D", () => {
    const { p, a } = montar();
    comandoCelulas("", mudancasMatriz(p, a, { l1: 0, c1: 3, l2: 3, c2: 3 }, "=A1:A3*B1:B3")!).fazer();
    recalcular(p);
    expect([0, 1, 2].map((l) => v(a, l, 3))).toEqual([10, 40, 90]);
    expect(v(a, 3, 3)).toBe("#N/A");
    expect(matrizDaCelula(a, 2, 3)).toEqual({ l: 0, c: 3, filas: 4, cols: 1 });
  });

  it("um valor só se repete por todo o intervalo; matriz menor é cortada", () => {
    const { p, a } = montar();
    comandoCelulas("", mudancasMatriz(p, a, { l1: 5, c1: 0, l2: 6, c2: 1 }, "=SUM(A1:A3)")!).fazer();
    comandoCelulas("", mudancasMatriz(p, a, { l1: 8, c1: 0, l2: 8, c2: 0 }, "=A1:A3*2")!).fazer();
    recalcular(p);
    expect([v(a, 5, 0), v(a, 5, 1), v(a, 6, 0), v(a, 6, 1)]).toEqual([6, 6, 6, 6]);
    expect(v(a, 8, 0)).toBe(2);
  });

  it("não dá #SPILL! sobre o próprio intervalo e muda com os dados", () => {
    const { p, a } = montar();
    comandoCelulas("", mudancasMatriz(p, a, { l1: 0, c1: 3, l2: 2, c2: 3 }, "=A1:A3+1")!).fazer();
    recalcular(p);
    a.celulas.get(chave(1, 0))!.valor = 100;
    recalcular(p);
    expect([0, 1, 2].map((l) => v(a, l, 3))).toEqual([2, 101, 4]);
  });

  it("grava t=\"array\" e lê de volta como matricial (não como dinâmica)", () => {
    const { p, a } = montar();
    comandoCelulas("", mudancasMatriz(p, a, { l1: 0, c1: 3, l2: 3, c2: 3 }, "=A1:A3*B1:B3")!).fazer();
    recalcular(p);
    const volta = lerXlsx(escreverXlsx(p));
    const o = volta.abas[0]!.celulas.get(chave(0, 3))!;
    expect(o.matriz).toEqual({ filas: 4, cols: 1 });
    recalcular(volta);
    expect(v(volta.abas[0]!, 3, 3)).toBe("#N/A");
  });

  it("matriz dinâmica salva continua dinâmica", () => {
    const { p, a } = montar();
    a.celulas.set(chave(0, 5), { valor: null, texto: "", estilo: 0, formula: "SORT(A1:A3,1,-1)" });
    recalcular(p);
    const volta = lerXlsx(escreverXlsx(p));
    expect(volta.abas[0]!.celulas.get(chave(0, 5))!.matriz).toBeUndefined();
  });
});

describe("matriz dinâmica do Excel 365 (cm)", async () => {
  const { strFromU8, strToU8, unzipSync, zipSync } = await import("fflate");
  it('t="array" com cm="1" continua dinâmica mesmo sem função que derrama', () => {
    const p = lerCsv("1\n2\n3");
    p.abas[0]!.celulas.set(chave(0, 1), { valor: 2, texto: "2", estilo: 0, formula: "A1:A3*2", derrame: { filas: 3, cols: 1 } });
    const z = unzipSync(escreverXlsx(p));
    const k = "xl/worksheets/sheet1.xml";
    z[k] = strToU8(strFromU8(z[k]!).replace(/<c r="B1"/, '<c r="B1" cm="1"'));
    const com = lerXlsx(zipSync(z)).abas[0]!.celulas.get(chave(0, 1))!;
    expect(com.derrame).toEqual({ filas: 3, cols: 1 });
    expect(com.matriz).toBeUndefined();
  });
});

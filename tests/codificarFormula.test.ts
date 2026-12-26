import { describe, expect, it } from "vitest";
import { codificarFormula } from "../src/codificarFormula";
import { decodificarFormula } from "../src/xlsbformula";

const abas = ["Dados", "Minha aba"];
const ida = (f: string, b8: boolean): string | null => {
  const rgce = codificarFormula(f, { b8, aba: (n) => (abas.includes(n) ? abas.indexOf(n) : null) });
  return rgce ? decodificarFormula(rgce, { b8, l: 0, c: 0, aba: (i) => abas[i] ?? null }) : null;
};

describe("codificar fórmulas para .xls e .xlsb", () => {
  for (const b8 of [true, false]) {
    it(`${b8 ? ".xls" : ".xlsb"}: vai e volta igual`, () => {
      for (const f of [
        "A1+B1*2", "SUM(A1:B10)", "$A$1&\"ok\"", "IF(A1>0,\"sim\",\"não\")", "VLOOKUP(A1,$C$1:$D$9,2,FALSE)", "-A1", "A1%",
        "'Minha aba'!A1", "SUM(Dados!$A$1:$A$5)", "ROUND(A1/3,2)", "AND(A1>=1,A1<=10)", "IFERROR(1/0,#N/A)", "2.5*A1", "TODAY()",
      ]) expect(ida(f, b8), f).toBe(f);
    });
  }
  it("o que não dá para escrever volta null (a célula vai só com o valor)", () => {
    expect(ida("LET(x,1,x+1)", true)).toBeNull();
    expect(ida("Taxa*2", true)).toBeNull(); // nome definido
    expect(ida("XLOOKUP(A1,B:B,C:C)", true)).toBeNull(); // função depois do Excel 2007
    expect(ida("SUM(Outra!A1)", true)).toBeNull(); // aba que não existe
    expect(ida("A70000", true)).toBeNull(); // passa do limite do .xls
    expect(ida("A70000", false)).toBe("A70000");
  });
});

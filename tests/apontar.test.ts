import { describe, expect, it } from "vitest";
import { cabeReferencia, referenciasDaFormula, textoDaReferencia } from "../src/apontar";

describe("montar a fórmula clicando nas células", () => {
  it("cabe referência logo depois de =, (, separador e operador", () => {
    expect(cabeReferencia("=", 1)).toBe(true);
    expect(cabeReferencia("=SOMA(", 6)).toBe(true);
    expect(cabeReferencia("=SOMA(A1;", 9)).toBe(true);
    expect(cabeReferencia("=A1+", 4)).toBe(true);
    expect(cabeReferencia("=A1+ ", 5)).toBe(true);
    expect(cabeReferencia("=SOMA()", 6)).toBe(true); // antes do ")"
  });

  it("não cabe no meio de uma referência, de um número, de um nome, de um texto ou fora de fórmula", () => {
    expect(cabeReferencia("=A1", 3)).toBe(false);
    expect(cabeReferencia("=12", 3)).toBe(false);
    expect(cabeReferencia("=SOMA", 5)).toBe(false);
    expect(cabeReferencia('="a+', 4)).toBe(false);
    expect(cabeReferencia("A1+", 3)).toBe(false);
    expect(cabeReferencia("=A1+B2", 4)).toBe(false); // logo antes de B2
  });

  it("texto da referência: célula, intervalo em qualquer sentido e outra aba", () => {
    expect(textoDaReferencia(2, 1, 2, 1)).toBe("B3");
    expect(textoDaReferencia(6, 3, 2, 1)).toBe("B3:D7");
    expect(textoDaReferencia(0, 0, 0, 0, "Vendas")).toBe("Vendas!A1");
    expect(textoDaReferencia(0, 0, 1, 0, "Contas 2026")).toBe("'Contas 2026'!A1:A2");
  });

  it("referências da fórmula com cores: a mesma referência repete a cor", () => {
    const refs = referenciasDaFormula("=SOMA(A1:B2;$C$3)+A1:B2*LOG10(D4)+\"E5\"+'Outra aba'!F6");
    expect(refs.map((r) => [r.aba, r.l1, r.c1, r.l2, r.c2])).toEqual([
      [null, 0, 0, 1, 1],
      [null, 2, 2, 2, 2],
      [null, 0, 0, 1, 1],
      [null, 3, 3, 3, 3],
      ["Outra aba", 5, 5, 5, 5],
    ]);
    expect(refs[0]!.cor).toBe(refs[2]!.cor);
    expect(refs[0]!.cor).not.toBe(refs[1]!.cor);
    expect(referenciasDaFormula("A1+B2")).toEqual([]);
  });
});

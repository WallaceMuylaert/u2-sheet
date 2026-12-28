import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { comandoCelulas, mudancaTexto } from "../src/edicao";
import { copiarFormula, formulaDeTela, formulaParaTela, recalcular } from "../src/formulas";
import { chave } from "../src/model";
import { EN_US, PT_BR } from "../src/numfmt";

/** A1:C6: Região, Produto, Valor. As fórmulas de teste ficam em H1. */
function montar() {
  const p = lerCsv("Região;Produto;Valor;Qtd\nSul;A;10;1\nNorte;B;5;2\nSul;B;7;3\nNorte;A;3;4\nSul;A;1;5");
  const aba = p.abas[0]!;
  const poe = (l: number, c: number, t: string): void => {
    comandoCelulas("x", [mudancaTexto(p, aba, l, c, t, PT_BR)]).fazer();
    recalcular(p, { mudadas: [{ aba, chaves: [chave(l, c)] }] });
  };
  const v = (l: number, c: number) => aba.celulas.get(chave(l, c))?.valor ?? null;
  /** O resultado espalhado inteiro a partir de H1. */
  const espalhado = (f: string) => {
    poe(0, 7, f);
    const d = aba.celulas.get(chave(0, 7))?.derrame ?? { filas: 1, cols: 1 };
    const out = Array.from({ length: d.filas }, (_, i) => Array.from({ length: d.cols }, (_, j) => v(i, 7 + j)));
    poe(0, 7, "");
    return out;
  };
  return { espalhado };
}

describe("GROUPBY (AGRUPARPOR)", () => {
  it("soma por grupo, em ordem, com a linha de total", () => {
    const { espalhado } = montar();
    expect(espalhado("=GROUPBY(A2:A6;C2:C6;SOMA)")).toEqual([["Norte", 8], ["Sul", 18], ["Total", 26]]);
    expect(espalhado("=AGRUPARPOR(A2:A6;C2:C6;SOMA;0;0)")).toEqual([["Norte", 8], ["Sul", 18]]);
  });

  it("cabeçalhos: 3 = tem e mostra; com dois campos de linha e subtotais (2)", () => {
    const { espalhado } = montar();
    expect(espalhado("=GROUPBY(A1:A6;C1:C6;SOMA;3)")).toEqual([["Região", "Valor"], ["Norte", 8], ["Sul", 18], ["Total", 26]]);
    expect(espalhado("=GROUPBY(A2:B6;C2:C6;SOMA;0;2)")).toEqual([
      ["Norte", "A", 3],
      ["Norte", "B", 5],
      ["Norte", "", 8],
      ["Sul", "A", 11],
      ["Sul", "B", 7],
      ["Sul", "", 18],
      ["Total", "", 26],
    ]);
  });

  it("ordem pelo valor (negativo = decrescente), filtro e função LAMBDA; o total recalcula com a função", () => {
    const { espalhado } = montar();
    expect(espalhado("=GROUPBY(A2:A6;C2:C6;SOMA;0;1;-2)")).toEqual([["Sul", 18], ["Norte", 8], ["Total", 26]]);
    expect(espalhado("=GROUPBY(A2:A6;C2:C6;SOMA;0;1;;B2:B6=\"A\")")).toEqual([["Norte", 3], ["Sul", 11], ["Total", 14]]);
    expect(espalhado("=GROUPBY(A2:A6;C2:C6;LAMBDA(x;MÁXIMO(x)))")).toEqual([["Norte", 5], ["Sul", 10], ["Total", 10]]);
  });

  it("várias colunas de valores", () => {
    const { espalhado } = montar();
    expect(espalhado("=GROUPBY(A2:A6;C2:D6;SOMA;0;0)")).toEqual([["Norte", 8, 6], ["Sul", 18, 9]]);
  });

  it("tamanhos diferentes ou sem função dão #VALUE!", () => {
    const { espalhado } = montar();
    expect(espalhado("=GROUPBY(A2:A5;C2:C6;SOMA)")).toEqual([["#VALUE!"]]);
    expect(espalhado("=GROUPBY(A2:A6;C2:C6;1)")).toEqual([["#VALUE!"]]);
  });
});

describe("PIVOTBY", () => {
  it("cruza linhas e colunas, com totais", () => {
    const { espalhado } = montar();
    expect(espalhado("=PIVOTBY(A2:A6;B2:B6;C2:C6;SOMA)")).toEqual([
      ["", "A", "B", "Total"],
      ["Norte", 3, 5, 8],
      ["Sul", 11, 7, 18],
      ["Total", 14, 12, 26],
    ]);
  });

  it("sem totais (0 e 0) e combinação que não existe fica vazia", () => {
    const { espalhado } = montar();
    expect(espalhado("=PIVOTBY(A2:A6;D2:D6;C2:C6;SOMA;0;0;;0)")).toEqual([
      ["", 1, 2, 3, 4, 5],
      ["Norte", "", 5, "", 3, ""],
      ["Sul", 10, "", 7, "", 1],
    ]);
  });

  it("várias colunas de valores: um bloco por valor, com o nome de cada um", () => {
    const { espalhado } = montar();
    expect(espalhado("=PIVOTBY(A1:A6;B1:B6;C1:D6;SOMA;3;0;;1)")).toEqual([
      ["", "A", "A", "B", "B", "Total", "Total"],
      ["Região", "Valor", "Qtd", "Valor", "Qtd", "Valor", "Qtd"],
      ["Norte", 3, 4, 5, 2, 8, 6],
      ["Sul", 11, 6, 7, 3, 18, 9],
    ]);
  });

  it("dois níveis no campo de coluna: uma linha de cabeçalho por nível", () => {
    const { espalhado } = montar();
    expect(espalhado("=PIVOTBY(A2:A6;B2:C6;D2:D6;SOMA;0;1;;0)")).toEqual([
      ["", "A", "A", "A", "B", "B"],
      ["", 1, 3, 10, 5, 7],
      ["Norte", "", 4, "", 2, ""],
      ["Sul", 5, "", 1, "", 3],
      ["Total", 5, 4, 1, 2, 3],
    ]);
  });
});

describe("PIVOTBY: subtotais e ordem", () => {
  it("total das colunas 2: subtotal de cada grupo do 1º nível e o geral; -2 põe antes", () => {
    const { espalhado } = montar();
    expect(espalhado("=PIVOTBY(A2:A6;B2:C6;D2:D6;SOMA;0;1;;2)")).toEqual([
      ["", "A", "A", "A", "A", "B", "B", "B", "Total"],
      ["", 1, 3, 10, "", 5, 7, "", ""],
      ["Norte", "", 4, "", 4, 2, "", 2, 6],
      ["Sul", 5, "", 1, 6, "", 3, 3, 9],
      ["Total", 5, 4, 1, 10, 2, 3, 5, 15],
    ]);
    expect(espalhado("=PIVOTBY(A2:A6;B2:C6;D2:D6;SOMA;0;0;;-2)")).toEqual([
      ["", "Total", "A", "A", "A", "A", "B", "B", "B"],
      ["", "", "", 1, 3, 10, "", 5, 7],
      ["Norte", 6, 4, "", 4, "", 2, 2, ""],
      ["Sul", 9, 6, 5, "", 1, 3, "", 3],
    ]);
  });

  it("total das linhas 2: subtotal por grupo de linhas", () => {
    const { espalhado } = montar();
    expect(espalhado("=PIVOTBY(A2:B6;B2:B6;D2:D6;SOMA;0;2;;0)")).toEqual([
      ["", "", "A", "B"],
      ["Norte", "A", 4, ""],
      ["Norte", "B", "", 2],
      ["Norte", "", 4, 2],
      ["Sul", "A", 6, ""],
      ["Sul", "B", "", 3],
      ["Sul", "", 6, 3],
      ["Total", "", 10, 5],
    ]);
  });

  it("ordem pelos valores (coluna depois dos campos; negativo = do maior para o menor)", () => {
    const { espalhado } = montar();
    expect(espalhado("=PIVOTBY(A2:A6;B2:B6;C2:C6;SOMA;0;0;-2;0)")?.map((l) => l[0])).toEqual(["", "Sul", "Norte"]);
    expect(espalhado("=PIVOTBY(A2:A6;B2:B6;C2:C6;SOMA;0;0;2;0;-1)")).toEqual([["", "B", "A"], ["Norte", 5, 3], ["Sul", 7, 11]]);
  });
});

describe("texto de GROUPBY e PIVOTBY", () => {
  it("no arquivo, com prefixo e a função passada pelo nome; na tela, sem eles", () => {
    expect(formulaDeTela("AGRUPARPOR(A2:A6;C2:C6;SOMA)", PT_BR)).toBe("_xlfn.GROUPBY(A2:A6,C2:C6,_xleta.SUM)");
    expect(formulaParaTela("_xlfn.GROUPBY(A2:A6,C2:C6,_xleta.SUM)", PT_BR)).toBe("AGRUPARPOR(A2:A6;C2:C6;SOMA)");
    expect(formulaParaTela("_xlfn.PIVOTBY(A2:A6,B2:B6,C2:C6,_xleta.SUM)", EN_US)).toBe("PIVOTBY(A2:A6,B2:B6,C2:C6,SUM)");
    expect(copiarFormula("_xlfn.GROUPBY(A1:A3,B1:B3,_xleta.SUM)", 1, 0)).toBe("_xlfn.GROUPBY(A2:A4,B2:B4,_xleta.SUM)");
  });
});

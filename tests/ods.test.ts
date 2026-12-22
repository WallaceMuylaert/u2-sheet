import { describe, expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import { lerCsv } from "../src/csv";
import { comandoCelulas, estiloDerivado, mudancaTexto } from "../src/edicao";
import { escreverOds, formulaParaOds } from "../src/escreverOds";
import { recalcular } from "../src/formulas";
import { chave } from "../src/model";
import { lerOds } from "../src/ods";

describe("salvar em .ods", () => {
  it("fórmulas no formato OpenFormula", () => {
    expect(formulaParaOds("SUM(A1:B2)*2")).toBe("of:=SUM([.A1:.B2])*2");
    expect(formulaParaOds("'Outra aba'!$A$1+Sheet2!B3")).toBe("of:=['Outra aba'.$A$1]+[Sheet2.B3]");
    expect(formulaParaOds('IF(A1>1,"sim","não")')).toBe('of:=IF([.A1]>1;"sim";"não")');
    expect(formulaParaOds("(1+2)*3")).toBe("of:=(1+2)*3");
  });

  it("grava e o leitor de .ods lê de volta: valores, fórmulas, estilos, mesclagem, largura, nota", () => {
    const p = lerCsv("Nome;Valor;Data\nAna;10,5;01/02/2024\nBia;20;");
    const a = p.abas[0]!;
    comandoCelulas("", [mudancaTexto(p, a, 3, 1, "=SUM(B2:B3)")]).fazer();
    recalcular(p);
    a.celulas.get("0,0")!.estilo = estiloDerivado(p, 0, { negrito: true, fundo: "#FFFF00" });
    a.celulas.get("1,1")!.estilo = estiloDerivado(p, a.celulas.get("1,1")!.estilo, { formato: "#,##0.00" });
    a.mesclagens.push({ l1: 5, c1: 0, l2: 5, c2: 2 });
    a.celulas.set(chave(5, 0), { valor: "título", texto: "título", estilo: 0 });
    a.largurasColunas.set(0, 150);
    a.comentarios = new Map([[chave(2, 0), { autor: "Eu", texto: "nota" }]]);
    const bytes = escreverOds(p);
    const z = unzipSync(bytes);
    expect(strFromU8(z.mimetype!)).toBe("application/vnd.oasis.opendocument.spreadsheet");
    const volta = lerOds(bytes).abas[0]!;
    expect(volta.celulas.get("1,1")?.valor).toBe(10.5);
    expect(volta.celulas.get("3,1")?.formula).toBe("SUM(B2:B3)");
    expect(volta.celulas.get("3,1")?.valor).toBe(30.5);
    expect(typeof volta.celulas.get("1,2")?.valor).toBe("number"); // data como número de série
    expect(volta.celulas.get("1,2")?.valor).toBe(a.celulas.get("1,2")?.valor);
    expect(volta.mesclagens).toContainEqual({ l1: 5, c1: 0, l2: 5, c2: 2 });
    expect(Math.abs((volta.largurasColunas.get(0) ?? 0) - 150)).toBeLessThanOrEqual(1);
    const pv = lerOds(bytes);
    const est = pv.estilos[volta.celulas.get("0,0")!.estilo]!;
    expect([est.negrito, est.fundo?.toUpperCase()]).toEqual([true, "#FFFF00"]);
    expect(pv.estilos[volta.celulas.get("1,1")!.estilo]!.formato).toBe("#,##0.00");
  });
});

describe("formatos e matrizes no .ods", async () => {
  const { perdasNoOds } = await import("../src/escreverOds");
  const conteudo = (fmts: string[]) => {
    const p = lerCsv(fmts.map(() => "1").join("\n"));
    const a = p.abas[0]!;
    fmts.forEach((f, l) => (a.celulas.get(`${l},0`)!.estilo = estiloDerivado(p, 0, { formato: f })));
    return strFromU8(unzipSync(escreverOds(p))["content.xml"]!);
  };
  it("mm:ss e [h]:mm:ss viram minutos e horas corridas", () => {
    const x = conteudo(["mm:ss", "[h]:mm:ss"]);
    expect(x).not.toMatch(/<number:month/);
    expect(x).toContain('number:truncate-on-overflow="false"');
    expect(x.match(/<number:minutes/g)?.length).toBe(2);
  });
  it('texto entre aspas ("kg") é texto depois do número, não moeda; R$ é moeda', () => {
    const x = conteudo(['0.00 "kg"', '"R$" #,##0.00']);
    expect(x).toMatch(/<number:number-style[^>]*>.*<number:text> kg<\/number:text><\/number:number-style>/);
    expect(x).toContain("<number:currency-symbol>R$</number:currency-symbol>");
    expect(x).not.toContain("<number:currency-symbol>kg");
  });
  it("fórmula de matriz leva o tamanho; avisa o que se perde", () => {
    const p = lerCsv("1\n2");
    const a = p.abas[0]!;
    a.celulas.set("0,1", { valor: 2, texto: "2", estilo: 0, formula: "A1:A2*2", matriz: { filas: 2, cols: 1 } });
    expect(strFromU8(unzipSync(escreverOds(p))["content.xml"]!)).toContain('table:number-matrix-columns-spanned="1" table:number-matrix-rows-spanned="2"');
    expect(perdasNoOds(p)).toEqual([]);
    a.filtro = { intervalo: { l1: 0, c1: 0, l2: 1, c2: 0 }, colunas: new Map() };
    expect(perdasNoOds(p)).toEqual(["filtros"]);
  });
});

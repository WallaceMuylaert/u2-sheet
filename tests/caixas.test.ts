import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { comandoCelulas, mudancasApagarCaixas, mudancasMarcarCaixas, mudancasPorCaixas } from "../src/edicao";
import { escreverXlsx } from "../src/escrever";
import { perdasNoXls } from "../src/escreverXls";
import { SIMBOLOS } from "../src/ferramentasInserir";
import { lerXlsx } from "../src/xlsx";

describe("Caixa de seleção", () => {
  it("põe, marca, apaga em dois passos e vai e volta no .xlsx", () => {
    const p = lerCsv(";texto;5");
    const a = p.abas[0]!;
    const todas: Array<[number, number]> = [[0, 0], [0, 1], [0, 2]];
    const rodar = (m: Parameters<typeof comandoCelulas>[1]): void => comandoCelulas("x", m).fazer();
    rodar(mudancasPorCaixas(p, a, todas));
    expect(todas.map(([l, c]) => a.celulas.get(`${l},${c}`)!.valor)).toEqual([false, "texto", 5]);
    rodar(mudancasMarcarCaixas(p, a, todas));
    expect(a.celulas.get("0,0")).toMatchObject({ valor: true, texto: "VERDADEIRO" });
    expect(a.celulas.get("0,1")!.valor).toBe("texto");

    const zip = escreverXlsx(p);
    const partes = unzipSync(zip);
    expect(strFromU8(partes["xl/styles.xml"]!)).toContain("xfpb:xfComplement");
    expect(strFromU8(partes["xl/_rels/workbook.xml.rels"]!)).toContain("relationships/FeaturePropertyBag");
    expect(strFromU8(partes["[Content_Types].xml"]!)).toContain("featurepropertybag+xml");
    const q = lerXlsx(zip);
    const cel = q.abas[0]!.celulas.get("0,0")!;
    expect([cel.valor, q.estilos[cel.estilo]!.caixa]).toEqual([true, true]);
    expect(unzipSync(escreverXlsx(lerCsv("1")))["xl/featurePropertyBag/featurePropertyBag.xml"]).toBeUndefined();
    expect(perdasNoXls(p).join()).toContain("caixas de seleção");

    expect(mudancasApagarCaixas(p, a, [[0, 0], [5, 5]])!.map((m) => m.depois!.valor)).toEqual([false]);
    rodar(mudancasApagarCaixas(p, a, [[0, 0]])!);
    rodar(mudancasApagarCaixas(p, a, [[0, 0]])!);
    expect(p.estilos[a.celulas.get("0,0")!.estilo]!.caixa).toBeUndefined();
    expect(mudancasApagarCaixas(p, a, [[0, 0]])).toBeNull();
  });

  it("símbolos sem repetição dentro do grupo", () => {
    for (const [nome, s] of SIMBOLOS) expect(new Set(s).size, nome).toBe([...s].length);
  });
});

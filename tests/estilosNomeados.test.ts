import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { estiloDerivado } from "../src/edicao";
import { escreverXlsx } from "../src/escrever";
import { ajusteDoEstiloPronto } from "../src/estilosPadrao";
import { lerXlsx } from "../src/xlsx";

describe("estilos de célula com nome", () => {
  const montar = () => {
    const p = lerCsv("a;b;c\n1;2;3");
    const a = p.abas[0]!;
    a.celulas.get("0,0")!.estilo = estiloDerivado(p, 0, { ...ajusteDoEstiloPronto("Bom")!, nomeEstilo: "Bom" });
    a.celulas.get("0,1")!.estilo = estiloDerivado(p, 0, { ...ajusteDoEstiloPronto("Título 1")!, nomeEstilo: "Título 1" });
    a.celulas.get("0,2")!.estilo = estiloDerivado(p, 0, { negrito: true, nomeEstilo: "Meu estilo" });
    return p;
  };

  it("grava cellStyles com builtinId e nome em inglês; estilo próprio sem builtinId", () => {
    const xml = strFromU8(unzipSync(escreverXlsx(montar()))["xl/styles.xml"]!);
    expect(xml).toContain('<cellStyle name="Good" xfId="1" builtinId="26"/>');
    expect(xml).toContain('<cellStyle name="Heading 1" xfId="2" builtinId="16"/>');
    expect(xml).toContain('<cellStyle name="Meu estilo" xfId="3"/>');
    expect(xml).toMatch(/<cellStyleXfs count="4">/);
    expect(xml).toMatch(/<xf [^>]*xfId="1"/);
  });

  it("lê de volta com o nome em português", () => {
    const volta = lerXlsx(escreverXlsx(montar()));
    const nome = (k: string) => volta.estilos[volta.abas[0]!.celulas.get(k)!.estilo]!.nomeEstilo;
    expect([nome("0,0"), nome("0,1"), nome("0,2"), nome("1,0")]).toEqual(["Bom", "Título 1", "Meu estilo", undefined]);
    expect(volta.estilos[volta.abas[0]!.celulas.get("0,0")!.estilo]!.fundo).toBe("#C6EFCE");
  });

  it("estilo embutido que não é dos nossos guarda o builtinId", () => {
    const p = lerCsv("x");
    p.abas[0]!.celulas.get("0,0")!.estilo = estiloDerivado(p, 0, { nomeEstilo: "Hyperlink", idEstilo: 8 });
    const xml = strFromU8(unzipSync(escreverXlsx(p))["xl/styles.xml"]!);
    expect(xml).toContain('<cellStyle name="Hyperlink" xfId="1" builtinId="8"/>');
    const volta = lerXlsx(escreverXlsx(p));
    expect(volta.estilos[volta.abas[0]!.celulas.get("0,0")!.estilo]).toMatchObject({ nomeEstilo: "Hyperlink", idEstilo: 8 });
  });
});

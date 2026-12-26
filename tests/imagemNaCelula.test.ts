// @ts-ignore sem tipos do node
import { readFileSync } from "node:fs";
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { SessaoPlanilha } from "../src/automacao";
import { escreverXlsx } from "../src/escrever";
import { chave } from "../src/model";
import { lerXlsx } from "../src/xlsx";

const foto = new Uint8Array(readFileSync(new URL("./fixtures/foto.png", import.meta.url)));

describe("imagem dentro da célula (valor rico do Excel 365)", () => {
  it("grava e lê de volta: mesma imagem, texto alternativo e #VALUE! no valor, como o Excel", () => {
    const s = SessaoPlanilha.nova();
    s.escrever({ A1: "Foto", C1: "=SEQUÊNCIA(3)" });
    const aba = s.planilha.abas[0]!;
    aba.celulas.set(chave(1, 0), { valor: "#VALUE!", texto: "#VALUE!", erro: true, estilo: 0, imagem: { mime: "image/png", dados: foto, alt: "Logotipo" } });
    aba.celulas.set(chave(2, 0), { valor: "#VALUE!", texto: "#VALUE!", erro: true, estilo: 0, imagem: { mime: "image/png", dados: foto } });
    const bytes = escreverXlsx(s.planilha);
    const zip = unzipSync(bytes);
    const folha = strFromU8(zip["xl/worksheets/sheet1.xml"]!);
    expect(folha).toContain('<c r="A2" t="e" vm="1"><v>#VALUE!</v></c>');
    expect(folha).toContain('<c r="A3" t="e" vm="2"><v>#VALUE!</v></c>');
    const meta = strFromU8(zip["xl/metadata.xml"]!);
    // matriz dinâmica (tipo 1) e imagem (tipo 2) no mesmo metadata.xml
    expect(meta).toMatch(/<metadataTypes count="2"><metadataType name="XLDAPR"[^>]*\/><metadataType name="XLRICHVALUE"/);
    expect(meta).toContain('<valueMetadata count="2"><bk><rc t="2" v="0"/></bk><bk><rc t="2" v="1"/></bk></valueMetadata>');
    expect(strFromU8(zip["[Content_Types].xml"]!)).toContain("application/vnd.ms-excel.rdrichvalue+xml");
    expect(strFromU8(zip["xl/_rels/workbook.xml.rels"]!)).toContain("richData/richValueRel.xml");

    const lida = lerXlsx(bytes).abas[0]!;
    const a2 = lida.celulas.get(chave(1, 0))!;
    expect(a2.imagem?.alt).toBe("Logotipo");
    expect(Array.from(a2.imagem!.dados)).toEqual(Array.from(foto));
    expect(lida.celulas.get(chave(2, 0))!.imagem?.alt).toBeUndefined();
    expect(lida.celulas.get(chave(0, 2))!.dinamica).toBe(true); // a matriz dinâmica continua marcada
  });

  it("sem imagem na célula, o arquivo sai como antes (sem richData)", () => {
    const s = SessaoPlanilha.nova();
    s.escrever({ A1: "=SEQUÊNCIA(2)" });
    const zip = unzipSync(escreverXlsx(s.planilha));
    expect(Object.keys(zip).some((k) => k.includes("richData"))).toBe(false);
    expect(strFromU8(zip["xl/metadata.xml"]!)).not.toContain("XLRICHVALUE");
  });
});

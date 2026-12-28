import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { lerArquivo } from "../src/arquivo";
import { lerCsv } from "../src/csv";
import { escreverXlsx } from "../src/escrever";
import { escreverOds } from "../src/escreverOds";
import { escreverXls } from "../src/escreverXls";
import { escreverXlsb } from "../src/escreverXlsb";
import { daDireita } from "../src/formas";
import { htmlDeImpressao } from "../src/impressao";

describe("da direita para a esquerda", () => {
  it("vai e volta em .xlsx, .xlsb, .xls e .ods, só na aba marcada", () => {
    for (const [nome, escrever] of [["xlsx", escreverXlsx], ["xlsb", escreverXlsb], ["xls", escreverXls], ["ods", escreverOds]] as const) {
      const p = lerCsv("a;b\n1;2");
      p.abas.push({ ...lerCsv("c").abas[0]!, nome: "Outra" });
      p.abas[0]!.direitaParaEsquerda = true;
      const q = lerArquivo(escrever(p), { nome: `x.${nome}` });
      expect(q.abas.map((a) => !!a.direitaParaEsquerda), nome).toEqual([true, false]);
    }
  });

  it("o .xlsb comum não sai mais marcado da direita para a esquerda nem sem os cabeçalhos", () => {
    const folha = unzipSync(escreverXlsb(lerCsv("a")))["xl/worksheets/sheet1.bin"]!;
    // BrtBeginWsView (0x89 0x01), tamanho, 2 bytes de opções
    const i = folha.findIndex((b, k) => b === 0x89 && folha[k + 1] === 0x01);
    const op = folha[i + 3]! | (folha[i + 4]! << 8);
    expect([op & 0x20, op & 0x08, op & 0x04, op & 0x40]).toEqual([0, 8, 4, 0x40]);
  });

  it("impressão: a tabela vira, e o alinhamento de cada célula continua", () => {
    const p = lerCsv("nome;שלום\n1;b");
    p.abas[0]!.direitaParaEsquerda = true;
    const h = htmlDeImpressao(p.abas[0]!, p.estilos);
    expect(h).toContain('<table dir="rtl">');
    expect(h).toMatch(/text-align:left[^>]*>nome</);
    expect(h).toMatch(/text-align:right[^>]*>שלום</);
    expect(strFromU8(unzipSync(escreverXlsx(p))["xl/worksheets/sheet1.xml"]!)).toContain('rightToLeft="1"');
  });

  it("reconhece a escrita pela primeira letra", () => {
    expect(["مرحبا", "123 שלום", "«سلام»"].map(daDireita)).toEqual([true, true, true]);
    expect(["olá مرحبا", "123", ""].map(daDireita)).toEqual([false, false, false]);
  });
});

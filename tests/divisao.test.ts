import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { escreverXlsx } from "../src/escrever";
import { lerXlsx } from "../src/xlsx";

const dividida = () => {
  const p = lerCsv(Array.from({ length: 60 }, (_, i) => `${i};a;b;c`).join("\n"));
  const a = p.abas[0]!;
  // direita/baixo na linha 41 (40 × 20 px) e na coluna C (2 × 64 px); em cima na linha 6
  a.dividir = { x: 128, y: 100, sx: 0, sy: 100, dx: 128, dy: 800 };
  a.largurasColunas = new Map([0, 1, 2, 3].map((c) => [c, 64]));
  return p;
};
const xmlDa = (b: Uint8Array): string => strFromU8(unzipSync(b)["xl/worksheets/sheet1.xml"]!);

describe("janela dividida no .xlsx", () => {
  it("grava como o Excel (1/20 de ponto, com os cabeçalhos) e volta igual", () => {
    const b = escreverXlsx(dividida());
    const xml = xmlDa(b);
    expect(xml).toContain('<pane xSplit="2310" ySplit="1800" topLeftCell="C41" activePane="bottomRight"/>');
    expect(xml).toMatch(/<sheetView [^>]*topLeftCell="A6"/);
    expect(xml).not.toContain('state="frozen"');
    const v = lerXlsx(b).abas[0]!;
    expect(v.dividir).toEqual(dividida().abas[0]!.dividir);
    expect([v.congelarLinhas, v.congelarColunas]).toEqual([0, 0]);
  });

  it("só na horizontal", () => {
    const p = dividida();
    p.abas[0]!.dividir = { x: 0, y: 100, sx: 0, sy: 0, dx: 64, dy: 100 };
    const b = escreverXlsx(p);
    expect(xmlDa(b)).toContain('<pane ySplit="1800" topLeftCell="B6" activePane="bottomLeft"/>');
    expect(lerXlsx(b).abas[0]!.dividir).toEqual(p.abas[0]!.dividir);
  });

  it("congelada continua congelada, e medida sem sentido não quebra", () => {
    const p = dividida();
    p.abas[0]!.dividir = undefined;
    p.abas[0]!.congelarLinhas = 1;
    const b = escreverXlsx(p);
    expect(lerXlsx(b).abas[0]).toMatchObject({ congelarLinhas: 1 });
    expect(lerXlsx(b).abas[0]!.dividir).toBeUndefined();
    const z = unzipSync(b);
    z["xl/worksheets/sheet1.xml"] = strToU8(xmlDa(b).replace(/<pane [^>]*>/, '<pane xSplit="lixo" ySplit="-5"/>'));
    expect(lerXlsx(zipSync(z)).abas[0]!.dividir).toBeUndefined();
  });
});

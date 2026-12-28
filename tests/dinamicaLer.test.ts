// @ts-ignore sem tipos do node
import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { abaVazia } from "../src/abas";
import { lerCsv } from "../src/csv";
import { calcularDinamica, preencherAba, URI_DINAMICA, type DefinicaoDinamica } from "../src/dinamica";
import { escreverXlsx } from "../src/escrever";
import { lerXlsx } from "../src/xlsx";
import { problemasDoPacote } from "./pacoteInteiro";

/** Um .xlsx com tabela dinâmica "de fora": gravado pelo U2 e depois sem a marca do U2, com o XML mexido. */
function deFora(mexer: { tabela?: (x: string) => string; cache?: (x: string) => string; aba?: (x: string) => string } = {}, def: Partial<DefinicaoDinamica> = {}): Uint8Array {
  const p = lerCsv(["Dia;Setor;Item;Valor;Qtd", "1;PS;a;10;1", "2;PS;b;20;2", "3;PG;a;30;3", "4;PG;b;40;4", "5;ps;a;;5"].join("\n"));
  p.abas[0]!.nome = "Vendas";
  const a = abaVazia("Resumo");
  a.dinamica = { origem: "Vendas", intervalo: { l1: 0, c1: 0, l2: 5, c2: 4 }, linhas: [{ coluna: 1 }], valores: [{ coluna: 3, resumo: "soma" }], ...def };
  preencherAba(a, calcularDinamica(p, a.dinamica)!, () => 0, String);
  p.abas.push(a);
  const z = unzipSync(escreverXlsx(p));
  const troca = (n: string, f?: (x: string) => string): void => {
    if (f) z[n] = strToU8(f(strFromU8(z[n]!)));
  };
  troca("xl/worksheets/sheet2.xml", (x) => (mexer.aba ?? ((y) => y))(x.replace(new RegExp(`<ext uri="${URI_DINAMICA.replace(/[{}]/g, "\\$&")}"[\\s\\S]*?</ext>`), "")));
  troca("xl/pivotTables/pivotTable1.xml", mexer.tabela);
  troca("xl/pivotCache/pivotCacheDefinition1.xml", mexer.cache);
  return zipSync(z);
}

/** A tabela dinâmica do arquivo salvo de novo, com o pacote conferido. */
function voltou(p: ReturnType<typeof lerXlsx>): string {
  const b = escreverXlsx(p);
  expect(problemasDoPacote(b)).toEqual([]);
  return Object.entries(unzipSync(b)).filter(([n]) => /pivotTables\/[^/]+\.xml$/.test(n)).map(([, v]) => strFromU8(v)).join("");
}

describe("tabela dinâmica que vem do Excel ou do LibreOffice", () => {
  it("arquivo gravado pelo LibreOffice: as três voltam como dinâmicas do U2, sem aviso", () => {
    const p = lerXlsx(new Uint8Array(readFileSync(new URL("./fixtures/dinamicas-libreoffice.xlsx", import.meta.url))));
    const d = Object.fromEntries(p.abas.filter((a) => a.dinamica).map((a) => [a.nome, a.dinamica]));
    expect(d.Simples).toEqual({ origem: "Vendas", intervalo: { l1: 0, c1: 0, l2: 5, c2: 4 }, linhas: [{ coluna: 1 }], valores: [{ coluna: 3, resumo: "soma" }] });
    expect(d.Cruzada).toMatchObject({ linhas: [{ coluna: 1 }], colunas: [{ coluna: 2 }], valores: [{ coluna: 4, resumo: "contagem" }] });
    expect(d.DoisValores).toMatchObject({ linhas: [{ coluna: 1 }, { coluna: 2 }], valores: [{ coluna: 3, resumo: "soma" }, { coluna: 4, resumo: "media" }], subtotais: true });
    expect(p.naoGravados).toBeUndefined();
  });

  it("datas agrupadas por ano, gravadas pelo LibreOffice, voltam agrupadas", () => {
    const p = lerXlsx(new Uint8Array(readFileSync(new URL("./fixtures/dinamica-ano-libreoffice.xlsx", import.meta.url))));
    expect(p.abas.find((a) => a.dinamica)!.dinamica).toMatchObject({ linhas: [{ coluna: 0, agrupar: "ano" }], valores: [{ coluna: 3, resumo: "soma" }] });
  });

  it("filtro de página e itens escondidos viram filtros do U2 (e a do arquivo volta como veio)", () => {
    const b = deFora({
      tabela: (x) => x
        .replace('<pivotField compact="0" outline="0" showAll="0"/><pivotField axis="axisRow"', '<pivotField compact="0" outline="0" showAll="0"/><pivotField axis="axisRow"')
        .replace(/<pivotField axis="axisRow"([^>]*)><items count="3"><item x="0"\/>/, '<pivotField axis="axisRow"$1><items count="3"><item x="0" h="1"/>')
        .replace('<pivotField compact="0" outline="0" showAll="0"/><pivotField dataField="1"', '<pivotField axis="axisPage" compact="0" outline="0" showAll="0"><items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField><pivotField dataField="1"')
        .replace("<dataFields", '<pageFields count="1"><pageField fld="2" item="0" hier="-1"/></pageFields><dataFields')
        .replace(/<location ref="A1:/, '<location ref="A3:'),
      cache: (x) => x.replace(/<cacheField name="Item" numFmtId="0"><sharedItems\/>/, '<cacheField name="Item" numFmtId="0"><sharedItems count="2"><s v="a"/><s v="B"/></sharedItems>'),
    });
    const p = lerXlsx(b);
    expect(p.abas[1]!.dinamica).toMatchObject({ linhas: [{ coluna: 1 }], filtros: [{ coluna: 2, ocultos: ["b"] }, { coluna: 1, ocultos: ["pg"] }] });
    expect(p.naoGravados).toBeUndefined();
    expect(voltou(p)).toMatch(/<pageField fld="2" item="0"/);
  });

  it("campo calculado do Excel vira campo calculado do U2 (com vírgula decimal)", () => {
    const b = deFora({
      cache: (x) => x.replace("</cacheFields>", '<cacheField name="Meio" numFmtId="0" formula="Valor*0.5" databaseField="0"/></cacheFields>').replace('cacheFields count="5"', 'cacheFields count="6"'),
      tabela: (x) => x.replace('<pivotFields count="5">', '<pivotFields count="6">').replace("</pivotFields>", '<pivotField dataField="1" compact="0" outline="0" showAll="0" dragToRow="0" dragToCol="0" dragToPage="0"/></pivotFields>').replace('<dataFields count="1">', '<dataFields count="2">').replace("</dataFields>", '<dataField name="Soma de Meio" fld="5" baseField="0" baseItem="0"/></dataFields>'),
    });
    expect(lerXlsx(b).abas[1]!.dinamica).toMatchObject({ valores: [{ coluna: 3, resumo: "soma" }], calculados: [{ nome: "Meio", formula: "=Valor*0,5" }] });
  });

  it("o que o U2 não reproduz aparece só com os valores, e a do arquivo volta como veio", () => {
    const casos: Array<[string, Parameters<typeof deFora>[0]]> = [
      ["outra coisa na aba (o U2 apagaria ao atualizar)", { aba: (x) => x.replace("</sheetData>", '<row r="20"><c r="H20" t="inlineStr"><is><t>nota</t></is></c></row></sheetData>') }],
      ["agrupamento que não é de data no próprio campo", { cache: (x) => x.replace("</sharedItems></cacheField>", '</sharedItems><fieldGroup base="1"/></cacheField>') }],
      ["resumo sem equivalente (desvio padrão)", { tabela: (x) => x.replace('subtotal="sum"', 'subtotal="stdDev"') }],
      ["filtro escondendo um número", { tabela: (x) => x.replace('<pivotField compact="0" outline="0" showAll="0"/><pivotField axis="axisRow"', '<pivotField axis="axisPage" compact="0" outline="0" showAll="0"><items count="2"><item x="0" h="1"/><item t="default"/></items></pivotField><pivotField axis="axisRow"').replace("<dataFields", '<pageFields count="1"><pageField fld="0" hier="-1"/></pageFields><dataFields'), cache: (x) => x.replace(/<cacheField name="Dia" numFmtId="0"><sharedItems[^/]*\/>/, '<cacheField name="Dia" numFmtId="0"><sharedItems count="1"><n v="1"/></sharedItems>') }],
    ];
    for (const [nome, mexer] of casos) {
      const p = lerXlsx(deFora(mexer));
      expect(p.abas[1]!.dinamica, nome).toBeUndefined();
      expect(p.naoGravados, nome).toBeUndefined();
      expect(voltou(p), nome).toContain("<pivotTableDefinition");
      expect(p.abas[1]!.celulas.get("1,1")?.valor, nome).toBe(70); // os valores continuam
    }
  });

  it("origem numa tabela (pelo nome)", () => {
    const b = deFora({ cache: (x) => x.replace(/<worksheetSource [^>]*\/>/, '<worksheetSource name="TVendas"/>') });
    const z = unzipSync(b);
    // a aba Vendas ganha a tabela TVendas em A1:E6
    z["xl/tables/table9.xml"] = strToU8('<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="9" name="TVendas" displayName="TVendas" ref="A1:E6"><tableColumns count="5"><tableColumn id="1" name="Dia"/><tableColumn id="2" name="Setor"/><tableColumn id="3" name="Item"/><tableColumn id="4" name="Valor"/><tableColumn id="5" name="Qtd"/></tableColumns></table>');
    z["xl/worksheets/_rels/sheet1.xml.rels"] = strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table9.xml"/></Relationships>');
    z["xl/worksheets/sheet1.xml"] = strToU8(strFromU8(z["xl/worksheets/sheet1.xml"]!).replace("</worksheet>", '<tableParts count="1"><tablePart r:id="rId9" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></tableParts></worksheet>'));
    expect(lerXlsx(zipSync(z)).abas[1]!.dinamica).toMatchObject({ origem: "Vendas", tabela: "TVendas", intervalo: { l1: 0, c1: 0, l2: 5, c2: 4 }, linhas: [{ coluna: 1 }] });
  });
});

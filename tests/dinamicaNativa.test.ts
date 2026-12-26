import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { abaVazia } from "../src/abas";
import { lerCsv } from "../src/csv";
import { calcularDinamica, preencherAba, type DefinicaoDinamica } from "../src/dinamica";
import { semEquivalenteNativo } from "../src/dinamicaNativa";
import { escreverXlsx } from "../src/escrever";
import { lerXlsx } from "../src/xlsx";

const vendas = () => lerCsv(["Dia;Setor;Item;Valor;Qtd", "1;PS;a;10;1", "2;PS;b;20;2", "3;PG;a;30;3", "4;PG;b;40;4", "5;ps;a;;5"].join("\n"));

function comDinamica(x: Partial<DefinicaoDinamica>, csv = vendas()) {
  const p = csv;
  const a = abaVazia("Resumo");
  a.dinamica = { origem: p.abas[0]!.nome, intervalo: { l1: 0, c1: 0, l2: 5, c2: 4 }, linhas: [{ coluna: 1 }], valores: [{ coluna: 3, resumo: "soma" }], ...x };
  preencherAba(a, calcularDinamica(p, a.dinamica)!, () => 0, String);
  p.abas.push(a);
  const bytes = escreverXlsx(p);
  const z = unzipSync(bytes);
  const txt = (n: string): string => (z[n] ? strFromU8(z[n]!) : "");
  return { p, bytes, z, txt };
}

describe("tabela dinâmica do U2 também como a do Excel", () => {
  it("grava cache, registros e tabela, ligados no workbook, nos rels e nos tipos de conteúdo", () => {
    const { txt, z } = comDinamica({});
    expect(Object.keys(z).filter((n) => n.includes("pivot")).sort()).toEqual([
      "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels",
      "xl/pivotCache/pivotCacheDefinition1.xml",
      "xl/pivotCache/pivotCacheRecords1.xml",
      "xl/pivotTables/_rels/pivotTable1.xml.rels",
      "xl/pivotTables/pivotTable1.xml",
    ]);
    expect(txt("xl/workbook.xml")).toMatch(/<\/definedNames>?<pivotCaches><pivotCache cacheId="1" r:id="rId(\d+)"\/><\/pivotCaches><\/workbook>|<\/sheets><pivotCaches><pivotCache cacheId="1" r:id="rId\d+"\/><\/pivotCaches>/);
    const id = /<pivotCache cacheId="1" r:id="(rId\d+)"/.exec(txt("xl/workbook.xml"))![1];
    expect(txt("xl/_rels/workbook.xml.rels")).toContain(`Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"`);
    expect(txt("xl/worksheets/_rels/sheet2.xml.rels")).toContain('relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"');
    for (const parte of ["pivotCacheDefinition1", "pivotCacheRecords1"]) expect(txt("[Content_Types].xml")).toContain(`/xl/pivotCache/${parte}.xml`);
    expect(txt("[Content_Types].xml")).toContain("/xl/pivotTables/pivotTable1.xml");
  });

  it("o cache junta maiúsculas e minúsculas, ordena como o U2 e os registros apontam para os itens", () => {
    const { txt } = comDinamica({});
    const cache = txt("xl/pivotCache/pivotCacheDefinition1.xml");
    expect(cache).toContain('<worksheetSource ref="A1:E6" sheet="');
    expect(cache).toContain('<cacheField name="Setor" numFmtId="0"><sharedItems count="2"><s v="PG"/><s v="PS"/></sharedItems></cacheField>');
    // coluna com vazio: "containsSemiMixedTypes" (texto ou vazio) não pode ser 0
    expect(cache).toContain('<cacheField name="Valor" numFmtId="0"><sharedItems containsString="0" containsNumber="1" containsInteger="1" minValue="10" maxValue="40" containsBlank="1"/>');
    expect(cache).toContain('recordCount="5"');
    const regs = txt("xl/pivotCache/pivotCacheRecords1.xml");
    expect(regs).toContain('count="5"');
    expect(regs).toContain('<r><n v="5"/><x v="1"/><s v="a"/><m/><n v="5"/></r>'); // "ps" é o item 1 (PS)
  });

  it("linhas, colunas, valores, % do total e o campo Valores nas colunas", () => {
    const um = comDinamica({ colunas: [{ coluna: 2 }], valores: [{ coluna: 4, resumo: "contagem" }] }).txt("xl/pivotTables/pivotTable1.xml");
    expect(um).toContain('<rowFields count="1"><field x="1"/></rowFields><colFields count="1"><field x="2"/></colFields>');
    expect(um).toContain('<dataField name="Contagem de Qtd" fld="4" subtotal="count"/>');
    const dois = comDinamica({ linhas: [{ coluna: 1 }, { coluna: 2 }], valores: [{ coluna: 3, resumo: "soma" }, { coluna: 4, resumo: "media", mostrar: "total" }] }).txt("xl/pivotTables/pivotTable1.xml");
    expect(dois).toContain('<colFields count="1"><field x="-2"/></colFields>');
    expect(dois).toContain('<dataField name="Média de Qtd" fld="4" subtotal="average" showDataAs="percentOfTotal" baseField="0" baseItem="0" numFmtId="10"/>');
    const sem = comDinamica({ linhas: [{ coluna: 1 }, { coluna: 2 }], subtotais: false }).txt("xl/pivotTables/pivotTable1.xml");
    expect(sem).toContain('<pivotField axis="axisRow" compact="0" outline="0" showAll="0" defaultSubtotal="0"><items count="2">');
  });

  it("o que não tem equivalente exato continua só como células (como antes)", () => {
    const casos: Array<Partial<DefinicaoDinamica>> = [
      { filtros: [{ coluna: 2, ocultos: ["b"] }] },
      { linhas: [{ coluna: 0, agrupar: "ano" }] },
      { calculados: [{ nome: "Preço", formula: "=Valor/Qtd" }] },
      { valores: [{ coluna: 3, resumo: "distintos" }] },
      { ordem: "maior" },
    ];
    for (const x of casos) {
      const { z, p } = comDinamica(x);
      expect(semEquivalenteNativo(p.abas[1]!.dinamica!)).not.toBeNull();
      expect(Object.keys(z).some((n) => n.includes("pivot"))).toBe(false);
    }
    // cabeçalho repetido: o Excel renomearia o campo e a tabela não bateria
    const repetido = comDinamica({}, lerCsv(["A;Setor;setor;Valor;Qtd", "1;PS;x;10;1", "2;PG;y;5;2", "3;PS;x;1;1", "4;PG;y;1;1", "5;PS;x;1;1"].join("\n")));
    expect(Object.keys(repetido.z).some((n) => n.includes("pivot"))).toBe(false);
  });

  it("o U2 reabre o próprio arquivo sem avisar que perde a tabela dinâmica, e com a definição", () => {
    const { bytes, p } = comDinamica({});
    const volta = lerXlsx(bytes);
    expect(volta.naoGravados).toBeUndefined();
    expect(volta.abas[1]!.dinamica).toMatchObject(p.abas[1]!.dinamica!);
    // e o que foi calculado continua nas células
    expect(volta.abas[1]!.celulas.get("1,0")?.valor).toBe("PG");
    expect(volta.abas[1]!.celulas.get("1,1")?.valor).toBe(70);
  });
});

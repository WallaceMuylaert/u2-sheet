// @ts-ignore sem tipos do node
import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { comandoDuplicarAba, comandoExcluirAba, comandoRenomearAba } from "../src/abas";
import * as edicao from "../src/edicao";
import { comandoCelulas, mudancaEstilo, mudancasLimparFormato, mudancaTexto } from "../src/edicao";
import { escreverXlsx } from "../src/escrever";
import { aplicarFiltro, lerCondicao, valoresMarcados } from "../src/filtro";
import type { Celula, Planilha } from "../src/model";
import { autossuficiente, deslocarPosicoes, xmlFormas } from "../src/preservar";
import { lerXlsx } from "../src/xlsx";
import { xlsxDeTeste } from "./helpers";

const bytes = (n: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/${n}`, import.meta.url)));
const partes = (b: Uint8Array): Record<string, string> => Object.fromEntries(Object.entries(unzipSync(b)).map(([k, v]) => [k, strFromU8(v)]));
/** Troca textos dentro de um .xlsx (e acrescenta arquivos). */
function mexer(b: Uint8Array, trocas: Record<string, (x: string) => string>, novos: Record<string, string> = {}): Uint8Array {
  const zip = unzipSync(b);
  for (const [n, f] of Object.entries(trocas)) zip[n] = strToU8(f(strFromU8(zip[n]!)));
  for (const [n, x] of Object.entries(novos)) zip[n] = strToU8(x);
  return zipSync(zip);
}
const abrir = (): Planilha => lerXlsx(bytes("preservar.xlsx"));
const ABA1 = "xl/worksheets/sheet1.xml";
const cel = (valor: Celula["valor"], texto = String(valor ?? "")): Celula => ({ valor, texto, estilo: 0 });

describe("o que o U2 não edita volta para o arquivo", () => {
  it("abrir e salvar mantém tudo o que foi guardado, e salvar de novo não muda mais nada", () => {
    const p = abrir();
    const salvo = escreverXlsx(p);
    const q = lerXlsx(salvo);
    // os trechos de colunas podem voltar divididos (H:I vira H e I), com o mesmo formato em cada coluna
    const porColuna = (x: Planilha) => x.abas.map((a) => ({
      ...a.preservado,
      estiloColunas: a.preservado?.estiloColunas?.flatMap((f) => Array.from({ length: f.ate - f.de + 1 }, (_, i) => [f.de + i, f.estilo])),
    }));
    expect(porColuna(q)).toEqual(porColuna(p));
    expect(q.abas.map((a) => a.filtro)).toEqual(p.abas.map((a) => a.filtro));
    expect(q.temaXml).toBe(p.temaXml);
    expect(partes(escreverXlsx(q))).toEqual(partes(salvo));
  });

  it("proteção, cor da aba, vista, impressão e quebras, na ordem que o Excel exige", () => {
    const x = partes(escreverXlsx(abrir()))[ABA1]!;
    const ordem = ["<tabColor", 'showZeros="0"', "<cols>", "</sheetData>", "<sheetProtection", "<autoFilter", "<conditionalFormatting", "<printOptions", "<pageMargins", '<pageSetup paperSize="9" scale="80"', "<rowBreaks", "<colBreaks", "<drawing", "<extLst>"].map((t) => (t === "<extLst>" ? x.lastIndexOf(t) : x.indexOf(t)));
    expect(ordem.every((i) => i > 0)).toBe(true);
    expect([...ordem].sort((a, b) => a - b)).toEqual(ordem);
    expect(partes(escreverXlsx(abrir()))["xl/worksheets/sheet2.xml"]).toContain('fitToWidth="2" fitToHeight="3"');
  });

  it("célula liberada, fórmula oculta e célula vazia só com formato", () => {
    const q = lerXlsx(escreverXlsx(abrir()));
    const estilo = (k: string) => q.estilos[q.abas[0]!.celulas.get(k)!.estilo]!;
    expect(estilo("1,5").bloqueada).toBe(false);
    expect(estilo("2,5").formato).toBe("0.00");
    expect(estilo("3,5").formulaOculta).toBe(true);
    expect(estilo("0,0").bloqueada).toBeUndefined();
  });

  it("formato de linha e de coluna inteiras", () => {
    const x = partes(escreverXlsx(abrir()))[ABA1]!;
    expect(x).toMatch(/<row r="21" s="\d+" customFormat="1"/);
    const cols = [...x.matchAll(/<col min="(\d+)" max="(\d+)"[^>]*style="\d+"/g)].map((m) => [Number(m[1]), Number(m[2])]);
    expect(cols.flatMap(([a, b]) => Array.from({ length: b! - a! + 1 }, (_, i) => a! + i))).toEqual([8, 9, 10, 11]);
  });

  it("proteção da pasta e tema voltam; tema com imagem não", () => {
    const b = mexer(xlsxDeTeste(), { "xl/workbook.xml": (x) => x.replace("<sheets>", '<workbookProtection lockStructure="1"/><sheets>') }, { "xl/theme/theme1.xml": "<a:theme xmlns:a=\"a\"/>" });
    const s = partes(escreverXlsx(lerXlsx(b)));
    expect(s["xl/workbook.xml"]).toContain('<workbookProtection lockStructure="1"/><bookViews>');
    expect(s["xl/theme/theme1.xml"]).toContain("<a:theme");
    expect(s["[Content_Types].xml"]).toContain("theme+xml");
    expect(s["xl/_rels/workbook.xml.rels"]).toContain("theme/theme1.xml");
    expect(lerXlsx(mexer(b, { "xl/theme/theme1.xml": () => '<a:theme xmlns:a="a"><a:blip r:embed="rId1"/></a:theme>' })).temaXml).toBeUndefined();
  });

  it("a validação que olha outra aba (bloco x14) é lida como as outras", () => {
    const ext = '<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="u"><x14:dataValidations count="1" xmlns:xm="m"><x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>Oculta!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>B2:B9</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst></worksheet>';
    const v = lerXlsx(mexer(xlsxDeTeste(), { [ABA1]: (x) => x.replace("</worksheet>", ext) })).abas[0]!.validacoes;
    expect(v).toHaveLength(1);
    expect(v![0]).toMatchObject({ formula1: "Oculta!$A$1:$A$3", intervalos: [{ l1: 1, c1: 1, l2: 8, c2: 1 }] });
  });

  it("datas contadas a partir de 1904 não recuam quatro anos", () => {
    const b = mexer(xlsxDeTeste(), { "xl/workbook.xml": (x) => x.replace("<sheets>", '<workbookPr date1904="1"/><sheets>') });
    const [normal, de1904] = [lerXlsx(xlsxDeTeste()), lerXlsx(b)].map((p) => p.abas[0]!.celulas);
    expect(de1904!.get("0,1")!.valor).toBe((normal!.get("0,1")!.valor as number) + 1462);
    expect(de1904!.get("0,3")!.valor).toBe(1234.5);
  });
});

describe("texto com partes formatadas", () => {
  const F1 = "0,5";
  const negrito = (p: Planilha): boolean => /<si><r>.*?<b\/>.*?negrito/.test(partes(escreverXlsx(p))["xl/sharedStrings.xml"]!);
  it("volta igual; mudar o fundo não tira, mudar o texto, a fonte ou limpar o formato tira", () => {
    const muda = (f: (p: Planilha) => edicao.Mudanca[]): boolean => {
      const p = abrir();
      comandoCelulas("x", f(p)).fazer();
      return negrito(p);
    };
    expect(abrir().abas[0]!.celulas.get(F1)!.texto).toBe("normal negrito fim");
    expect(muda(() => [])).toBe(true);
    expect(muda((p) => [mudancaEstilo(p, p.abas[0]!, 0, 5, { fundo: "#FF0000" })])).toBe(true);
    expect(muda((p) => [mudancaTexto(p, p.abas[0]!, 0, 5, "normal negrito fim")])).toBe(true);
    expect(muda((p) => [mudancaTexto(p, p.abas[0]!, 0, 5, "outro")])).toBe(false);
    expect(muda((p) => [mudancaEstilo(p, p.abas[0]!, 0, 5, { italico: true })])).toBe(false);
    expect(muda((p) => mudancasLimparFormato(p, p.abas[0]!, { l1: 0, c1: 5, l2: 0, c2: 5 }))).toBe(false);
  });
});

describe("filtro por condição", () => {
  it("lê, reaplica com as mesmas linhas e grava de volta", () => {
    const p = abrir();
    const a = p.abas[0]!;
    const antes = [...a.ocultaLinhas].sort();
    expect(a.filtro!.condicoes!.size).toBe(1);
    a.ocultaLinhas.clear();
    aplicarFiltro(a, a.filtro!);
    expect([...a.ocultaLinhas].sort()).toEqual(antes);
    expect([...valoresMarcados(a, a.filtro!, 1)!]).toEqual(["40", "50", "60", "70", "80"]);
    expect(partes(escreverXlsx(p))[ABA1]).toContain('<filterColumn colId="1"><customFilters and="1">');
  });

  it("cada tipo de condição", () => {
    const passam = (xml: string, xs: Celula[]): string[] => xs.filter((c) => lerCondicao(xml)!(c)).map((c) => c.texto);
    const um = (op: string, val: string): string => `<customFilters><customFilter${op ? ` operator="${op}"` : ""} val="${val}"/></customFilters>`;
    const textos = [cel("Ana"), cel("Mariana"), cel("a*b"), cel(null)];
    const nums = [cel(5), cel(10), cel(20), cel(null)];
    expect(passam(um("", "*ana"), textos)).toEqual(["Ana", "Mariana"]);
    expect(passam(um("", "a~*b"), textos)).toEqual(["a*b"]);
    expect(passam(um("notEqual", " "), textos)).toEqual(["Ana", "Mariana", "a*b"]);
    expect(passam(um("greaterThanOrEqual", "10"), nums)).toEqual(["10", "20"]);
    expect(passam('<customFilters><customFilter val="5"/><customFilter val="20"/></customFilters>', nums)).toEqual(["5", "20"]);
    expect(passam('<top10 val="1" filterVal="20"/>', nums)).toEqual(["20"]);
    expect(passam('<top10 top="0" val="2" filterVal="10"/>', nums)).toEqual(["5", "10"]);
    expect(passam('<dynamicFilter type="aboveAverage" val="11.6"/>', nums)).toEqual(["20"]);
    expect(passam('<filters><dateGroupItem year="2024" month="1" dateTimeGrouping="month"/></filters>', [cel(45292), cel(45323)])).toEqual(["45292"]);
    expect(lerCondicao('<dynamicFilter type="today"/>')).toBeNull();
  });

  it("inserir uma coluna antes leva a condição junto; filtro por cor fica como está", () => {
    const p = abrir();
    edicao.inserirColunas(p.abas[0]!, 0, 1, p).fazer();
    expect([...p.abas[0]!.filtro!.condicoes!.keys()]).toEqual([2]);
    const cor = lerXlsx(mexer(bytes("preservar.xlsx"), { [ABA1]: (x) => x.replace(/<customFilters[\s\S]*?<\/customFilters>/, '<colorFilter dxfId="0"/>') }));
    expect(cor.naoGravados).toBeUndefined();
    const antes = new Set(cor.abas[0]!.ocultaLinhas);
    aplicarFiltro(cor.abas[0]!, cor.abas[0]!.filtro!);
    expect(cor.abas[0]!.ocultaLinhas).toEqual(antes);
    expect(partes(escreverXlsx(cor))[ABA1]).toContain('<filterColumn colId="1"><colorFilter dxfId="0"/></filterColumn>');
  });
});

describe("o que foi guardado acompanha a edição", () => {
  it("inserir linhas move quebras, formato de linha, sparklines e formas; desfazer volta", () => {
    const p = abrir();
    const [a, outra] = p.abas as [Planilha["abas"][0], Planilha["abas"][0]];
    const antes = [a.preservado, outra.preservado];
    const c = edicao.inserirLinhas(a, 1, 2, p);
    c.fazer();
    const g = a.preservado!;
    expect(g.quebrasLinhas).toEqual([7, 17]);
    expect([...g.estiloLinhas!.keys()]).toEqual([22]);
    const s = g.sparklines!.join("");
    expect(s).toContain("<xm:f>Dados!B4:B13</xm:f><xm:sqref>G4</xm:sqref>");
    expect(s).toContain("<xm:f>'Outra aba'!A1:A5</xm:f><xm:sqref>G5</xm:sqref>");
    expect(g.formas![0]).toMatch(/<xdr:row>6<\/xdr:row>[\s\S]*<xdr:row>14<\/xdr:row>/);
    c.desfazer();
    expect([a.preservado, outra.preservado]).toEqual(antes);
    c.fazer();
    expect(a.preservado).toEqual(g);
  });

  it("excluir a linha do sparkline tira o sparkline; mexer na outra aba ajusta as fórmulas e desfaz", () => {
    const p = abrir();
    const [a, outra] = p.abas as [Planilha["abas"][0], Planilha["abas"][0]];
    const original = a.preservado;
    edicao.excluirLinhas(a, 1, 1, p).fazer();
    expect(a.preservado!.sparklines).toHaveLength(1);
    const meio = a.preservado;
    const c = edicao.inserirLinhas(outra, 0, 1, p);
    c.fazer();
    expect(a.preservado!.sparklines![0]).toContain("'Outra aba'!A2:A6");
    expect(a.preservado!.formas!.join("")).toContain("textlink=\"'Outra aba'!$A$3\"");
    c.desfazer();
    expect(a.preservado).toBe(meio);
    expect(original!.sparklines).toHaveLength(2);
  });

  it("forma inteira dentro do que foi excluído some; quebras não duplicam nem ficam no começo", () => {
    const g = abrir().abas[0]!.preservado!;
    expect(deslocarPosicoes(g, "l", 4, 9, "excluir").formas).toHaveLength(1);
    expect(deslocarPosicoes({ quebrasLinhas: [3, 5, 8] }, "l", 2, 4, "excluir").quebrasLinhas).toEqual([2, 4]);
    expect(deslocarPosicoes({ quebrasLinhas: [1] }, "l", 0, 2, "excluir").quebrasLinhas).toBeUndefined();
    expect(deslocarPosicoes({ estiloColunas: [{ de: 2, ate: 16383, estilo: 1 }] }, "c", 0, 2, "inserir").estiloColunas).toEqual([{ de: 4, ate: 16383, estilo: 1 }]);
  });

  it("renomear, excluir e duplicar aba", () => {
    const p = abrir();
    const outra = p.abas[1]!;
    const antes = p.abas[0]!.preservado;
    const r = comandoRenomearAba(p, outra, "R&D");
    r.fazer();
    expect(p.abas[0]!.preservado!.sparklines!.join("")).toContain("'R&amp;D'!A1:A5");
    expect(p.abas[0]!.preservado!.formas!.join("")).toContain("textlink=\"'R&amp;D'!$A$2\"");
    r.desfazer();
    expect(p.abas[0]!.preservado).toBe(antes);
    const e = comandoExcluirAba(p, outra);
    e.fazer();
    expect(p.abas[0]!.preservado!.sparklines).toHaveLength(1);
    expect(p.abas[0]!.preservado!.formas!.join("")).not.toContain("#REF!");
    e.desfazer();
    comandoDuplicarAba(p, p.abas[0]!).fazer();
    expect(p.abas[1]!.preservado!.sparklines!.join("")).toContain("'Dados (2)'!B2:B11");
    expect(p.abas[0]!.preservado).toBe(antes);
  });

  it("o filtro de uma tabela continua na cópia da aba", () => {
    const p = lerXlsx(bytes("tabelas.xlsx"));
    const a = p.abas.find((x) => x.filtro?.tabela)!;
    comandoDuplicarAba(p, a).fazer();
    const copia = p.abas[p.abas.indexOf(a) + 1]!;
    expect(copia.tabelas!.map((t) => t.nome)).toContain(copia.filtro!.tabela);
  });
});

describe("XML guardado", () => {
  it("leva junto a declaração dos prefixos; sem declaração, não serve", () => {
    expect(autossuficiente('<x:a><y:b z:k="1"/></x:a>', '<r xmlns:x="1" xmlns:y="2" xmlns:z="3">')).toBe('<x:a xmlns:x="1" xmlns:y="2" xmlns:z="3"><y:b z:k="1"/></x:a>');
    expect(autossuficiente("<x:a/>", "<r>")).toBeNull();
    expect(autossuficiente('<x:a xmlns:x="1" xr2:uid="{0}"/>', "<r>")).toBe('<x:a xmlns:x="1"/>');
  });

  it("os números das formas não repetem os dos gráficos, e o conector segue as formas", () => {
    const x = xmlFormas(['<cNvPr id="2" name="a"/>', '<cNvPr id="3" name="c"/><a:stCxn id="2" idx="1"/><a:endCxn id="9" idx="0"/>'], 10);
    expect(x).toBe('<cNvPr id="10" name="a"/><cNvPr id="11" name="c"/><a:stCxn id="10" idx="1"/>');
  });
});

describe("lista do que não é gravado", () => {
  it("vazia num arquivo comum; os detalhes das barras de dados voltam, ligados à regra", () => {
    expect(lerXlsx(xlsxDeTeste()).naoGravados).toBeUndefined();
    const p = abrir();
    expect(p.naoGravados).toBeUndefined();
    const x = partes(escreverXlsx(p))[ABA1]!;
    const id = /<x14:id>([^<]+)<\/x14:id>/.exec(x)![1]!;
    expect(x).toContain(`type="dataBar" id="${id}"`);
    // apagada a regra, os detalhes não ficam sozinhos
    p.abas[0]!.condicionais = p.abas[0]!.condicionais!.filter((r) => r.tipo !== "dataBar");
    expect(partes(escreverXlsx(p))[ABA1]).not.toContain(id);
  });
});

describe("macros intactas", () => {
  it("o VBA, a assinatura e os codeName voltam ao salvar; a pasta vira habilitada para macro", () => {
    const vba = "VBA de teste \u0001\u0002";
    const b = mexer(
      xlsxDeTeste(),
      { "xl/workbook.xml": (x: string) => x.replace(/<workbook([^>]*)>/, '<workbook$1><workbookPr codeName="EstaPasta_de_trabalho"/>'), "xl/worksheets/sheet1.xml": (x: string) => x.replace(/<worksheet([^>]*)>/, '<worksheet$1><sheetPr codeName="Planilha1"/>') },
      { "xl/vbaProject.bin": vba, "xl/vbaProjectSignature.bin": "assinado" },
    );
    const p = lerXlsx(b);
    expect(p.naoGravados ?? []).not.toContain("macros");
    expect(strFromU8(p.macros!.vba)).toBe(vba);
    const z = unzipSync(escreverXlsx(p));
    expect(strFromU8(z["xl/vbaProject.bin"]!)).toBe(vba);
    expect(strFromU8(z["xl/vbaProjectSignature.bin"]!)).toBe("assinado");
    expect(strFromU8(z["[Content_Types].xml"]!)).toContain('<Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/>');
    expect(strFromU8(z["[Content_Types].xml"]!)).toContain('<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>');
    expect(strFromU8(z["xl/_rels/workbook.xml.rels"]!)).toContain('Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"');
    expect(strFromU8(z["xl/workbook.xml"]!)).toContain('<workbookPr codeName="EstaPasta_de_trabalho"/>');
    expect(strFromU8(z["xl/worksheets/sheet1.xml"]!)).toContain('<sheetPr codeName="Planilha1">');
    // e de novo: segunda volta igual
    expect(strFromU8(lerXlsx(escreverXlsx(p)).macros!.vba)).toBe(vba);
  });

  it("arquivo sem macro continua saindo como .xlsx comum", () => {
    const z = unzipSync(escreverXlsx(lerXlsx(xlsxDeTeste())));
    expect(z["xl/vbaProject.bin"]).toBeUndefined();
    expect(strFromU8(z["[Content_Types].xml"]!)).toContain("spreadsheetml.sheet.main+xml");
  });
});

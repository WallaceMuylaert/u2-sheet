import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { comandoDuplicarAba, comandoExcluirAba, comandoRenomearAba } from "../src/abas";
import { lerCsv } from "../src/csv";
import { inserirColunas, inserirLinhas } from "../src/edicao";
import { escreverXlsx } from "../src/escrever";
import { lerFormas } from "../src/formas";
import { xmlDaForma } from "../src/formasEditar";
import type { Planilha } from "../src/model";
import { lerXlsx } from "../src/xlsx";
import { problemasDoPacote } from "./pacoteInteiro";
import { comSmartArt } from "./smartartArquivo";

const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MS = "http://schemas.microsoft.com/office";
const PNG = new Uint8Array([137, 80, 78, 71, 1, 2, 3]);
type Zip = Record<string, Uint8Array>;
const texto = (z: Zip, n: string): string => strFromU8(z[n]!);
const partes = (b: Uint8Array): Record<string, string> => Object.fromEntries(Object.entries(unzipSync(b)).map(([k, v]) => [k, strFromU8(v)]));
const procura = (z: Record<string, string>, re: RegExp): string => Object.entries(z).filter(([k]) => re.test(k)).map(([, v]) => v).join("\n");

function muda(z: Zip, n: string, f: (x: string) => string): void {
  z[n] = strToU8(f(texto(z, n)));
}
function liga(z: Zip, dona: string, id: string, tipo: string, alvo: string, externa = false): void {
  const n = dona.replace(/([^/]+)$/, "_rels/$1.rels");
  const antes = z[n] ? texto(z, n) : '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
  z[n] = strToU8(antes.replace("</Relationships>", `<Relationship Id="${id}" Type="${tipo.includes(":") ? tipo : `${R}/${tipo}`}" Target="${alvo}"${externa ? ' TargetMode="External"' : ""}/></Relationships>`));
}
function parte(z: Zip, n: string, dados: string | Uint8Array, tipo = "application/xml"): void {
  z[n] = typeof dados === "string" ? strToU8(dados) : dados;
  muda(z, "[Content_Types].xml", (x) => x.replace("</Types>", `<Override PartName="/${n}" ContentType="${tipo}"/></Types>`));
}
const ancora = (miolo: string, l = 2): string => `<xdr:twoCellAnchor xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:r="${R}"><xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${l}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${l + 6}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>${miolo}<xdr:clientData/></xdr:twoCellAnchor>`;
const segmentacao = (nome: string, l: number): string => ancora(`<mc:AlternateContent><mc:Choice xmlns:a14="u" Requires="a14"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="9" name="${nome}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${MS}/drawing/2010/slicer"><sle:slicer xmlns:sle="${MS}/drawing/2010/slicer" name="${nome}"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"/></xdr:spPr></xdr:sp></mc:Fallback></mc:AlternateContent>`, l);

const ABA1 = "xl/worksheets/sheet1.xml";
const ABA2 = "xl/worksheets/sheet2.xml";
const DES = "xl/drawings/drawing1.xml";
const PASTA = "xl/workbook.xml";

/** Uma pasta com um exemplo de tudo o que o U2 não edita, montada pela especificação. */
function completo(mexer: (z: Zip) => void = () => {}): Uint8Array {
  const p = lerCsv("Item;Valor;Obs\nPG;10;a\nSG;20;b\nPG;30;c", { nome: "Dados" } as never);
  const [a] = p.abas as [Planilha["abas"][0]];
  a.nome = "Dados";
  a.tabelas = [{ nome: "Vendas", intervalo: { l1: 0, c1: 0, l2: 3, c2: 2 }, estilo: "Meu estilo", cabecalho: true, totais: false, linhasZebradas: true, colunasZebradas: false, primeiraColuna: false, ultimaColuna: false }];
  a.preservado = { formas: [xmlDaForma(a, "rect", { x: 400, y: 300, w: 100, h: 50 })] };
  const b = lerCsv("Item;Soma\nPG;40\nSG;20\nTotal;60").abas[0]!;
  b.nome = "Resumo";
  p.abas.push(b);
  const z = unzipSync(escreverXlsx(p));
  // tabela com números próprios, coluna calculada e consulta
  muda(z, "xl/tables/table1.xml", (x) => x.replace(' id="1" name', ' id="7" tableType="queryTable" dataDxfId="0" name').replace('id="2" name="Valor"/>', 'id="5" uniqueName="5" queryTableFieldId="2" name="Valor"/>').replace('id="3" name="Obs"/>', 'id="6" name="Obs"><calculatedColumnFormula>Vendas[[#This Row],[Valor]]*2</calculatedColumnFormula></tableColumn>'));
  liga(z, "xl/tables/table1.xml", "rId1", "queryTable", "../queryTables/queryTable1.xml");
  parte(z, "xl/queryTables/queryTable1.xml", '<queryTable xmlns="x" name="Consulta" connectionId="1"/>');
  liga(z, PASTA, "rId90", "connections", "connections.xml");
  parte(z, "xl/connections.xml", '<connections xmlns="x"><connection id="1" name="Consulta"/></connections>');
  // vínculo com outro arquivo
  liga(z, PASTA, "rId91", "externalLink", "externalLinks/externalLink1.xml");
  parte(z, "xl/externalLinks/externalLink1.xml", `<externalLink xmlns="x" xmlns:r="${R}"><externalBook r:id="rId1"/></externalLink>`);
  liga(z, "xl/externalLinks/externalLink1.xml", "rId1", "externalLinkPath", "Outro.xlsx", true);
  muda(z, ABA1, (x) => x.replace("</row></sheetData>", '<c r="E4"><f>[1]Plan1!A1*2</f><v>84</v></c></row></sheetData>'));
  // tabela dinâmica (com desvio padrão, que o U2 não faz)
  liga(z, ABA2, "rId50", "pivotTable", "../pivotTables/pivotTable1.xml");
  parte(z, "xl/pivotTables/pivotTable1.xml", '<pivotTableDefinition xmlns="x" name="Dinamica1" cacheId="33"><location ref="A1:B4" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="3"><pivotField axis="axisRow"/><pivotField dataField="1"/><pivotField/></pivotFields><rowFields count="1"><field x="0"/></rowFields><dataFields count="1"><dataField name="d" fld="1" subtotal="stdDev" numFmtId="180"/></dataFields><formats count="1"><format dxfId="1"/></formats></pivotTableDefinition>');
  liga(z, "xl/pivotTables/pivotTable1.xml", "rId1", "pivotCacheDefinition", "../pivotCache/pivotCacheDefinition1.xml");
  parte(z, "xl/pivotCache/pivotCacheDefinition1.xml", `<pivotCacheDefinition xmlns="x" xmlns:r="${R}" r:id="rId1"><cacheSource type="worksheet"><worksheetSource ref="A1:C4" sheet="Dados"/></cacheSource><cacheFields count="3"><cacheField name="Item" numFmtId="0"/><cacheField name="Valor" numFmtId="180"/><cacheField name="Obs" numFmtId="0"/></cacheFields></pivotCacheDefinition>`);
  liga(z, "xl/pivotCache/pivotCacheDefinition1.xml", "rId1", "pivotCacheRecords", "pivotCacheRecords1.xml");
  parte(z, "xl/pivotCache/pivotCacheRecords1.xml", '<pivotCacheRecords xmlns="x" count="0"/>');
  liga(z, PASTA, "rId92", "pivotCacheDefinition", "pivotCache/pivotCacheDefinition1.xml");
  // segmentações: uma da tabela, uma da dinâmica; e uma linha do tempo
  for (const [i, x] of [
    `<slicerCacheDefinition xmlns="x" name="Seg_Valor" sourceName="Valor"><extLst><x:ext xmlns:x="y" uri="{2F}"><x15:tableSlicerCache xmlns:x15="z" tableId="7" column="5"/></x:ext></extLst></slicerCacheDefinition>`,
    `<slicerCacheDefinition xmlns="x" name="Seg_Item" sourceName="Item"><pivotTables><pivotTable tabId="2" name="Dinamica1"/></pivotTables><data><tabular pivotCacheId="33"/></data></slicerCacheDefinition>`,
  ].entries()) {
    liga(z, PASTA, `rId${93 + i}`, `${MS}/2007/relationships/slicerCache`, `slicerCaches/slicerCache${i + 1}.xml`);
    parte(z, `xl/slicerCaches/slicerCache${i + 1}.xml`, x);
  }
  liga(z, PASTA, "rId95", `${MS}/2011/relationships/timelineCache`, "timelineCaches/timelineCache1.xml");
  parte(z, "xl/timelineCaches/timelineCache1.xml", '<timelineCacheDefinition xmlns="x" name="Tempo_Data" sourceName="Data"><pivotTables><pivotTable tabId="2" name="Dinamica1"/></pivotTables></timelineCacheDefinition>');
  liga(z, ABA1, "rId60", `${MS}/2007/relationships/slicer`, "../slicers/slicer1.xml");
  parte(z, "xl/slicers/slicer1.xml", '<slicers xmlns="x"><slicer name="Valor 1" cache="Seg_Valor" caption="Valor"/><slicer name="Item 1" cache="Seg_Item" caption="Item"/></slicers>');
  liga(z, ABA1, "rId61", `${MS}/2011/relationships/timeline`, "../timelines/timeline1.xml");
  parte(z, "xl/timelines/timeline1.xml", '<timelines xmlns="x"><timeline name="Data" cache="Tempo_Data" caption="Data"/></timelines>');
  const extAba = `<extLst><ext uri="{A8}" xmlns:x14="${MS}/spreadsheetml/2009/9/main"><x14:slicerList><x14:slicer r:id="rId60"/></x14:slicerList></ext><ext uri="{7E}" xmlns:x15="w"><x15:timelineRefs><x15:timelineRef r:id="rId61"/></x15:timelineRefs></ext></extLst>`;
  // cabeçalho com imagem, objeto incorporado, caixa de seleção e avisos escondidos
  liga(z, ABA1, "rId62", "vmlDrawing", "../drawings/vmlDrawing9.vml");
  parte(z, "xl/drawings/vmlDrawing9.vml", '<xml xmlns:v="v" xmlns:o="o"><v:shape id="LH"><v:imagedata o:relid="rId1"/></v:shape></xml>', "application/vnd.openxmlformats-officedocument.vmlDrawing");
  liga(z, "xl/drawings/vmlDrawing9.vml", "rId1", "image", "../media/image1.png");
  parte(z, "xl/media/image1.png", PNG, "image/png");
  liga(z, ABA1, "rId63", "vmlDrawing", "../drawings/vmlDrawing8.vml");
  const formaVml = (id: string, tipo: string, extra: string): string => `<v:shape id="${id}" type="#_x0000_t75" style="x">${extra}<x:ClientData ObjectType="${tipo}"><x:Anchor>4, 0, 9, 0, 6, 0, 12, 0</x:Anchor>${tipo === "Checkbox" ? "<x:FmlaLink>Dados!$B$2</x:FmlaLink>" : ""}</x:ClientData></v:shape>`;
  parte(z, "xl/drawings/vmlDrawing8.vml", `<xml xmlns:v="v" xmlns:o="o" xmlns:x="x"><v:shapetype id="_x0000_t75"><v:f/></v:shapetype>${formaVml("_x0000_s1025", "Pict", '<v:imagedata o:relid="rId1"/>')}${formaVml("_x0000_s1026", "Checkbox", "")}</xml>`, "application/vnd.openxmlformats-officedocument.vmlDrawing");
  liga(z, "xl/drawings/vmlDrawing8.vml", "rId1", "image", "../media/image2.emf");
  parte(z, "xl/media/image2.emf", PNG, "image/x-emf");
  liga(z, ABA1, "rId64", "oleObject", "../embeddings/oleObject1.bin");
  parte(z, "xl/embeddings/oleObject1.bin", new Uint8Array([1, 2, 3]), "application/vnd.openxmlformats-officedocument.oleObject");
  liga(z, ABA1, "rId65", "ctrlProp", "../ctrlProps/ctrlProp1.xml");
  parte(z, "xl/ctrlProps/ctrlProp1.xml", '<formControlPr xmlns="x" objectType="CheckBox" fmlaLink="Dados!$B$2"/>', "application/vnd.ms-excel.controlproperties+xml");
  const mc = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
  const x14 = `xmlns:x14="${MS}/spreadsheetml/2009/9/main"`;
  const lugar = '<anchor><from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></from><to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>12</xdr:row><xdr:rowOff>0</xdr:rowOff></to></anchor>';
  const ole = `<oleObjects><mc:AlternateContent ${mc}><mc:Choice Requires="x14"><oleObject progId="Word.Document.12" shapeId="1025" r:id="rId64"><objectPr defaultSize="0">${lugar}</objectPr></oleObject></mc:Choice><mc:Fallback><oleObject progId="Word.Document.12" shapeId="1025" r:id="rId64"/></mc:Fallback></mc:AlternateContent></oleObjects>`;
  const ctl = `<mc:AlternateContent ${mc}><mc:Choice Requires="x14"><controls><mc:AlternateContent ${mc}><mc:Choice Requires="x14"><control shapeId="1026" r:id="rId65" name="Caixa"><controlPr>${lugar}</controlPr></control></mc:Choice></mc:AlternateContent></controls></mc:Choice></mc:AlternateContent>`;
  muda(z, ABA1, (x) => x
    .replace(/<worksheet /, `<worksheet ${x14} xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" `)
    .replace("<drawing", '<ignoredErrors><ignoredError sqref="A2:A3" numberStoredAsText="1"/></ignoredErrors><drawing')
    .replace(/(<drawing[^>]*>)/, `$1<legacyDrawing r:id="rId63"/><legacyDrawingHF r:id="rId62"/>${ole}${ctl}`)
    .replace("</worksheet>", `${extAba}</worksheet>`));
  // desenho: segmentações, link em forma, grupo com figura, imagem cortada e gráfico de mapa
  liga(z, DES, "rId70", "hyperlink", "https://exemplo.com/a?b=1&amp;c=2", true);
  liga(z, DES, "rId71", "image", "../media/image1.png");
  liga(z, DES, "rId72", `${MS}/2014/relationships/chartEx`, "../charts/chartEx9.xml");
  parte(z, "xl/charts/chartEx9.xml", '<cx:chartSpace xmlns:cx="cx"><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="regionMap"/></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>', "application/vnd.ms-office.chartex+xml");
  const pic = (id: number, extra = ""): string => `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="Foto ${id}"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId71"/>${extra}<a:stretch/></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="50" cy="50"/></a:xfrm><a:prstGeom prst="rect"/></xdr:spPr></xdr:pic>`;
  const grupo = `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="20" name="Grupo"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/><a:chOff x="0" y="0"/><a:chExt cx="100" cy="100"/></a:xfrm></xdr:grpSpPr>${pic(21)}<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="22" name="F"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="50" y="0"/><a:ext cx="50" cy="100"/></a:xfrm><a:prstGeom prst="ellipse"/></xdr:spPr></xdr:sp></xdr:grpSp>`;
  const mapa = `<mc:AlternateContent><mc:Choice xmlns:cx4="cx4" Requires="cx4"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="30" name="Mapa"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="cx"><cx:chart xmlns:cx="cx" r:id="rId72"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"/></xdr:spPr></xdr:sp></mc:Fallback></mc:AlternateContent>`;
  muda(z, DES, (x) => x
    .replace(/(<xdr:cNvPr [^>]*?)\/>/, `$1><a:hlinkClick xmlns:r="${R}" r:id="rId70"/></xdr:cNvPr>`)
    .replace("</xdr:wsDr>", `${segmentacao("Valor 1", 2)}${segmentacao("Item 1", 10)}${segmentacao("Data", 18).replace(/sle:slicer/g, "tsle:timeslicer").replace("xmlns:sle", "xmlns:tsle")}${ancora(grupo, 30)}${ancora(pic(40, '<a:srcRect l="25000"/>'), 40)}${ancora(mapa, 50)}</xdr:wsDr>`));
  muda(z, PASTA, (x) => x
    .replace("</sheets>", '</sheets><externalReferences><externalReference r:id="rId91"/></externalReferences>')
    .replace("</workbook>", `<pivotCaches><pivotCache cacheId="33" r:id="rId92"/></pivotCaches><extLst><ext uri="{BB}" xmlns:x14="${MS}/spreadsheetml/2009/9/main"><x14:slicerCaches><x14:slicerCache r:id="rId94"/></x14:slicerCaches></ext><ext uri="{46}" xmlns:x15="w"><x15:slicerCaches xmlns:x14="${MS}/spreadsheetml/2009/9/main"><x14:slicerCache r:id="rId93"/></x15:slicerCaches></ext><ext uri="{D0}" xmlns:x15="w"><x15:timelineCacheRefs><x15:timelineCacheRef r:id="rId95"/></x15:timelineCacheRefs></ext></extLst></workbook>`));
  muda(z, "xl/styles.xml", (x) => x
    .replace(/<fonts/, '<numFmts count="1"><numFmt numFmtId="180" formatCode="0.000&quot; kg&quot;"/></numFmts><fonts')
    .replace("</styleSheet>", '<dxfs count="2"><dxf><font><b/></font></dxf><dxf><font><i/></font></dxf></dxfs><tableStyles count="1"><tableStyle name="Meu estilo" pivot="0" count="1"><tableStyleElement type="headerRow" dxfId="1"/></tableStyle></tableStyles></styleSheet>'));
  // autor e propriedades
  z["_rels/.rels"] = strToU8(texto(z, "_rels/.rels").replace("</Relationships>", '<Relationship Id="rId8" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>'));
  parte(z, "docProps/core.xml", '<cp:coreProperties xmlns:cp="c" xmlns:dc="d"><dc:creator>Autora</dc:creator></cp:coreProperties>');
  mexer(z);
  return zipSync(z);
}

describe("salvar devolve o que o U2 não edita", () => {
  it("o arquivo de teste está inteiro, e abrir não avisa perda nenhuma", () => {
    expect(problemasDoPacote(completo())).toEqual([]);
    expect(lerXlsx(completo()).naoGravados).toBeUndefined();
  });

  it("tudo volta, com as ligações certas; salvar de novo não muda mais nada", () => {
    const salvo = escreverXlsx(lerXlsx(completo()));
    expect(problemasDoPacote(salvo)).toEqual([]);
    const z = partes(salvo);
    const de = (re: RegExp): string => procura(z, re);
    expect(de(/slicers\//)).toMatch(/name="Valor 1"[\s\S]*name="Item 1"/);
    expect(de(/slicerCaches\//)).toMatch(/tabId="2" name="Dinamica1"[\s\S]*tableId="7" column="5"/);
    expect(de(/timelines\//)).toContain('cache="Tempo_Data"');
    expect(de(/tables\/table1\.xml$/)).toMatch(/id="7"[\s\S]*tableType="queryTable"[\s\S]*<tableColumn id="5" name="Valor" uniqueName="5" queryTableFieldId="2"\/>[\s\S]*<calculatedColumnFormula>/);
    expect(de(/queryTables\//)).toContain('connectionId="1"');
    expect(z["xl/connections.xml"]).toContain("Consulta");
    expect(z["xl/externalLinks/_rels/externalLink1.xml.rels"]).toContain('Target="Outro.xlsx" TargetMode="External"');
    expect(z[ABA1]).toContain("<f>[1]Plan1!A1*2</f><v>84</v>");
    expect(de(/pivotTables\/pivotTable\d+\.xml$/)).toContain('subtotal="stdDev"');
    expect(z[PASTA]).toMatch(/<\/sheets><externalReferences>[\s\S]*<pivotCache cacheId="33"/);
    expect(z[ABA1]).toMatch(/<ignoredErrors><ignoredError sqref="A2:A3"[\s\S]*<legacyDrawing [\s\S]*<legacyDrawingHF [\s\S]*<oleObjects>[\s\S]*<controls>[\s\S]*<tableParts[\s\S]*slicerList[\s\S]*timelineRefs/);
    expect(de(/embeddings/)).toBe("\u0001\u0002\u0003");
    expect(z[DES]).toMatch(/hlinkClick[\s\S]*srcRect l="25000"|srcRect l="25000"[\s\S]*hlinkClick/);
    expect(de(/chartEx/)).toContain("regionMap");
    expect(de(/docProps/)).toContain("Autora");
    expect(z["xl/styles.xml"]).toMatch(/<dxfs count="2"><dxf><font><b\/>[\s\S]*tableStyle name="Meu estilo"/);
    // as formas do VML e os elementos da aba têm os mesmos números
    const vml = z["xl/drawings/vmlDrawing1.vml"]!;
    for (const m of z[ABA1]!.matchAll(/shapeId="(\d+)"/g)) expect(vml).toContain(`_x0000_s${m[1]}"`);
    expect(partes(escreverXlsx(lerXlsx(salvo)))).toEqual(z);
  });

  it("o formato de número da dinâmica guardada é o mesmo, com o número do arquivo novo", () => {
    const z = partes(escreverXlsx(lerXlsx(completo())));
    const id = /numFmtId="(\d+)" formatCode="0\.000&quot; kg&quot;"/.exec(z["xl/styles.xml"]!)![1];
    expect(procura(z, /pivotTable\d+\.xml$/)).toContain(`numFmtId="${id}"`);
    expect(procura(z, /pivotCacheDefinition\d+\.xml$/)).toContain(`name="Valor" numFmtId="${id}"`);
  });

  it("na tela: segmentação com o nome, figura dentro do grupo e imagem cortada", () => {
    const p = lerXlsx(completo());
    const f = lerFormas(p.abas[0]!.preservado!.formas!, []);
    expect(f.flatMap((x) => (x.paragrafos[0]?.texto ? [x.paragrafos[0].texto] : []))).toEqual(["Valor 1", "Item 1", "Data"]);
    const figura = f.find((x) => x.imagem && x.noGrupo)!;
    expect(figura.noGrupo).toEqual({ x: 0, y: 0, w: 0.5, h: 0.5 });
    expect(figura.parte).toBeUndefined();
    expect(p.guardado!.partes[p.guardado!.relacoes[figura.imagem!]!.alvo]).toEqual(PNG);
    expect(p.abas[0]!.imagens![0]!.recorte).toEqual({ l: 0.25, t: 0, r: 0, b: 0 });
  });

  it("linhas e colunas novas, aba renomeada e mudada de ordem: tudo acompanha", () => {
    const p = lerXlsx(completo());
    const [dados, resumo] = p.abas as [Planilha["abas"][0], Planilha["abas"][0]];
    const antes = dados.preservado;
    const c = inserirLinhas(dados, 0, 2, p);
    c.fazer();
    inserirColunas(resumo, 0, 1, p).fazer();
    comandoRenomearAba(p, dados, "Base d'água").fazer();
    p.abas.reverse();
    const s = escreverXlsx(p);
    expect(problemasDoPacote(s)).toEqual([]);
    const z = partes(s);
    expect(procura(z, /pivotCacheDefinition\d+\.xml$/)).toContain(`ref="A3:C6" sheet="Base d'água"`);
    expect(procura(z, /pivotTable\d+\.xml$/)).toContain('<location ref="B1:C4"');
    expect(procura(z, /slicerCaches\//)).toContain('tabId="1" name="Dinamica1"'); // "Resumo" agora é a primeira
    expect(procura(z, /ctrlProps/)).toContain("fmlaLink=\"'Base d''água'!$B$4\"");
    expect(z[ABA2]).toContain('sqref="A4:A5"');
    expect(z[ABA2]).toContain("<xdr:row>11</xdr:row>");
    expect(procura(z, /\.vml$/)).toContain("<x:Anchor>4, 0, 11, 0, 6, 0, 14, 0</x:Anchor>");
    p.abas.reverse();
    comandoRenomearAba(p, dados, "Dados").fazer();
    c.desfazer();
    expect(Object.keys(dados.preservado!.guardados!)).toEqual(Object.keys(antes!.guardados!));
  });

  it("segmentação sem o que ela filtra, ou apagada da aba, não deixa pedaço para trás", () => {
    const sem = (f: (p: Planilha) => void): Record<string, string> => {
      const p = lerXlsx(completo());
      f(p);
      const s = escreverXlsx(p);
      expect(problemasDoPacote(s)).toEqual([]);
      return partes(s);
    };
    // sem a aba da dinâmica: sobra só a da tabela
    let z = sem((p) => comandoExcluirAba(p, p.abas[1]!).fazer());
    expect(procura(z, /slicers\//)).toMatch(/Valor 1/);
    expect(procura(z, /slicers\//)).not.toMatch(/Item 1/);
    expect(procura(z, /timeline|pivot/)).toBe("");
    expect(z[DES]).not.toContain('name="Item 1"');
    // sem a tabela: sobram as da dinâmica
    z = sem((p) => void (p.abas[0]!.tabelas = undefined));
    expect(procura(z, /slicerCaches\//)).not.toContain("tableSlicerCache");
    expect(procura(z, /slicers\//)).toContain("Item 1");
    // apagadas da tela
    z = sem((p) => void (p.abas[0]!.preservado = { ...p.abas[0]!.preservado, formas: undefined }));
    expect(procura(z, /slicer|timeline/)).toBe("");
    expect(z[PASTA]).not.toContain("extLst");
    // a dinâmica apagada não volta
    z = sem((p) => p.abas[1]!.celulas.clear());
    expect(procura(z, /pivot/)).toBe("");
  });

  it("coluna da tabela renomeada continua ligada; coluna nova desliga só a consulta", () => {
    const p = lerXlsx(completo());
    const a = p.abas[0]!;
    a.celulas.set("0,1", { ...a.celulas.get("0,1")!, valor: "Preço", texto: "Preço" });
    expect(partes(escreverXlsx(p))["xl/tables/table1.xml"]).toContain('id="5" name="Preço" uniqueName="5"');
    a.tabelas![0]!.intervalo.c2 = 3;
    const s = escreverXlsx(p);
    expect(problemasDoPacote(s)).toEqual([]);
    const t = partes(s)["xl/tables/table1.xml"]!;
    expect(t).not.toMatch(/queryTable/);
    expect([...t.matchAll(/<tableColumn id="(\d+)"/g)].map((m) => m[1])).toEqual(["1", "7", "6", "8"]);
  });

  it("cópia da aba: leva objetos e controles, não o que é único na pasta", () => {
    const p = lerXlsx(completo());
    comandoDuplicarAba(p, p.abas[0]!).fazer();
    const s = escreverXlsx(p);
    expect(problemasDoPacote(s)).toEqual([]);
    const z = partes(s);
    expect(z[ABA2]).toContain("<oleObjects>");
    expect(z[ABA2]).not.toContain("slicerList");
    expect(Object.keys(z).filter((k) => /embeddings\//.test(k))).toHaveLength(2);
    expect(procura(z, /table2\.xml$/)).toMatch(/ id="1" /);
  });

  it("forma colada de outro arquivo: perde o link, não o arquivo", () => {
    const p = lerCsv("a;b");
    p.abas[0]!.preservado = { formas: lerXlsx(completo()).abas[0]!.preservado!.formas };
    const s = escreverXlsx(p);
    expect(problemasDoPacote(s)).toEqual([]);
    expect(partes(s)[DES]).toContain("<xdr:sp ");
    expect(partes(s)[DES]).not.toContain("hlinkClick");
  });
});

describe("folha só de gráfico", () => {
  const CT = "application/vnd.openxmlformats-officedocument.";
  function comFolha(): Uint8Array {
    const p = lerCsv("a;b\n1;2");
    p.abas[0]!.nome = "Um";
    const dois = lerCsv("c;d").abas[0]!;
    dois.nome = "Dois";
    dois.impressao = { area: { l1: 0, c1: 0, l2: 0, c2: 1 } };
    p.abas.push(dois);
    const z = unzipSync(escreverXlsx(p));
    liga(z, PASTA, "rId80", "chartsheet", "chartsheets/sheet1.xml");
    parte(z, "xl/chartsheets/sheet1.xml", `<chartsheet xmlns="x" xmlns:r="${R}"><drawing r:id="rId1"/></chartsheet>`, `${CT}spreadsheetml.chartsheet+xml`);
    liga(z, "xl/chartsheets/sheet1.xml", "rId1", "drawing", "../drawings/drawing9.xml");
    parte(z, "xl/drawings/drawing9.xml", `<xdr:wsDr xmlns:xdr="d" xmlns:c="c" xmlns:r="${R}"><c:chart r:id="rId1"/></xdr:wsDr>`, `${CT}drawing+xml`);
    liga(z, "xl/drawings/drawing9.xml", "rId1", "chart", "../charts/chart9.xml");
    parte(z, "xl/charts/chart9.xml", '<c:chartSpace xmlns:c="c"><c:f>Um!$A$2:$B$2</c:f></c:chartSpace>', `${CT}drawingml.chart+xml`);
    muda(z, PASTA, (x) => x.replace(/(<sheet name="Dois")/, '<sheet name="Gráfico1" sheetId="9" r:id="rId80"/>$1').replace('localSheetId="1"', 'localSheetId="2"'));
    return zipSync(z);
  }
  it("volta no lugar dela; nomes de aba e a área de impressão da aba seguinte ficam certos", () => {
    expect(problemasDoPacote(comFolha())).toEqual([]);
    const p = lerXlsx(comFolha());
    expect(p.abas.map((a) => a.nome)).toEqual(["Um", "Dois"]);
    comandoRenomearAba(p, p.abas[0]!, "Base nova").fazer();
    const s = escreverXlsx(p);
    expect(problemasDoPacote(s)).toEqual([]);
    const z = partes(s);
    expect([...z[PASTA]!.matchAll(/<sheet name="([^"]*)"/g)].map((m) => m[1])).toEqual(["Base nova", "Gráfico1", "Dois"]);
    expect(z[PASTA]).toContain('name="_xlnm.Print_Area" localSheetId="2"');
    expect(procura(z, /charts\/chart/)).toContain("<c:f>'Base nova'!$A$2:$B$2</c:f>");
    expect(lerXlsx(s).abas[1]!.impressao!.area).toEqual({ l1: 0, c1: 0, l2: 0, c2: 1 });
    comandoExcluirAba(p, p.abas[0]!).fazer();
    const y = partes(escreverXlsx(p));
    expect([...y[PASTA]!.matchAll(/<sheet name="([^"]*)"/g)].map((m) => m[1])).toEqual(["Dois", "Gráfico1"]);
    expect(procura(y, /charts\/chart/)).toContain("#REF!");
  });
});

describe("SmartArt continua SmartArt", () => {
  it("com peça faltando no arquivo, vai o grupo de formas", () => {
    const z = unzipSync(comSmartArt());
    delete z["xl/diagrams/layout1.xml"];
    const s = escreverXlsx(lerXlsx(zipSync(z)));
    expect(problemasDoPacote(s)).toEqual([]);
    expect(partes(s)[DES]).toContain("grpSp");
  });
  it("sem mudança (ou só mudado de lugar) volta o diagrama; mexido por dentro, vai o grupo de formas", () => {
    const abrir = (): Planilha => lerXlsx(comSmartArt());
    let p = abrir();
    inserirLinhas(p.abas[0]!, 0, 3, p).fazer();
    const antes = /<xdr:row>(\d+)/.exec(abrir().abas[0]!.preservado!.formas![0]!)![1];
    let s = escreverXlsx(p);
    expect(problemasDoPacote(s)).toEqual([]);
    let z = partes(s);
    expect(z[DES]).toMatch(/dgm:relIds [\s\S]*r:dm="rIdG\d+"/);
    expect(z[DES]).toContain(`<xdr:row>${Number(antes) + 3}</xdr:row>`);
    expect(z[DES]).not.toContain("grpSp");
    // os dados do diagrama apontam para o desenho pronto dele
    const id = /relId="(\w+)"/.exec(procura(z, /diagrams\/data/))![1];
    expect(z["xl/drawings/_rels/drawing1.xml.rels"]).toMatch(new RegExp(`Id="${id}"[^>]*diagramDrawing`));
    expect(lerFormas(lerXlsx(s).abas[0]!.preservado!.formas!, []).length).toBe(3);
    p = abrir();
    p.abas[0]!.preservado = { formas: p.abas[0]!.preservado!.formas!.map((f) => f.replace("Início", "Outro")) };
    s = escreverXlsx(p);
    expect(problemasDoPacote(s)).toEqual([]);
    z = partes(s);
    expect(z[DES]).toContain("Outro");
    expect(z[DES]).not.toContain("relIds");
  });
});

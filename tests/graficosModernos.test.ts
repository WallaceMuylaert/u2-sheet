import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { inserirLinhas } from "../src/edicao";
import { escreverXlsx } from "../src/escrever";
import { dadosDoGrafico, graficoDaSelecao } from "../src/grafico";
import { lerModerno, NS_CHARTEX, REL_CHARTEX } from "../src/graficosModernos";
import type { Planilha } from "../src/model";
import { lerXlsx } from "../src/xlsx";

const serie = (layout: string, id = 0, extra = ""): string =>
  `<cx:series layoutId="${layout}" uniqueId="{0}"><cx:tx><cx:txData><cx:f>_xlchart.v1.2</cx:f><cx:v>Vendas</cx:v></cx:txData></cx:tx><cx:spPr><a:solidFill><a:srgbClr val="FF8800"/></a:solidFill></cx:spPr><cx:dataId val="${id}"/>${extra}</cx:series>`;
const chartEx = (series: string, tipoVal = "val"): string =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cx:chartSpace xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:cx="${NS_CHARTEX}"><cx:chartData><cx:data id="0"><cx:strDim type="cat"><cx:f>_xlchart.v1.0</cx:f><cx:lvl ptCount="4"><cx:pt idx="0">Sul</cx:pt></cx:lvl></cx:strDim><cx:numDim type="${tipoVal}"><cx:f>_xlchart.v1.1</cx:f><cx:lvl ptCount="4"><cx:pt idx="0">10</cx:pt><cx:pt idx="2">7</cx:pt></cx:lvl></cx:numDim></cx:data></cx:chartData><cx:chart><cx:title pos="t"><cx:tx><cx:txData><cx:v>Meu &amp; gráfico</cx:v></cx:txData></cx:tx></cx:title><cx:plotArea><cx:plotAreaRegion>${series}</cx:plotAreaRegion></cx:plotArea><cx:legend pos="t"/></cx:chart></cx:chartSpace>`;

/** Um .xlsx como o Excel grava: nomes escondidos, relacionamento da Microsoft e AlternateContent. */
function arquivo(xml: string): Uint8Array {
  const p = lerCsv("Região;Cidade;Vendas\nSul;Porto;10\nSul;Lages;4\nNorte;Belém;7\nNorte;Manaus;5");
  const aba = p.abas[0]!;
  aba.nome = "Dados";
  aba.graficos = [graficoDaSelecao(aba, { l1: 0, c1: 1, l2: 4, c2: 2 }, "coluna")!];
  const z = unzipSync(escreverXlsx(p));
  delete z["xl/charts/chart1.xml"];
  z["xl/charts/chartEx1.xml"] = strToU8(xml);
  const troca = (c: string, f: (s: string) => string): void => void (z[c] = strToU8(f(strFromU8(z[c]!))));
  troca("xl/workbook.xml", (s) => s.replace("</sheets>", '</sheets><definedNames><definedName name="_xlchart.v1.0" hidden="1">Dados!$A$2:$B$5</definedName><definedName name="_xlchart.v1.1" hidden="1">Dados!$C$2:$C$5</definedName><definedName name="_xlchart.v1.2" hidden="1">Dados!$C$1</definedName></definedNames>'));
  troca("xl/drawings/_rels/drawing1.xml.rels", (s) => s.replace(/Type="[^"]*"/, `Type="${REL_CHARTEX}"`).replace("chart1.xml", "chartEx1.xml"));
  troca("xl/drawings/drawing1.xml", (s) => s
    .replace("<xdr:graphicFrame", '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:cx2="http://schemas.microsoft.com/office/drawing/2015/10/21/chartex" Requires="cx2"><xdr:graphicFrame')
    .replace("</xdr:graphicFrame>", "</xdr:graphicFrame></mc:Choice><mc:Fallback/></mc:AlternateContent>")
    .replace(/<c:chart [^>]*>/, `<cx:chart xmlns:cx="${NS_CHARTEX}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/>`));
  return zipSync(z);
}
const abrir = (series: string, tipoVal?: string): Planilha => lerXlsx(arquivo(chartEx(series, tipoVal)));

describe("gráficos do formato novo do Excel", () => {
  it("cada tipo vira o nosso, com dados, título, cor e legenda", () => {
    for (const [layout, tipo] of [["treemap", "treemap"], ["sunburst", "explosao"], ["funnel", "funil"], ["waterfall", "cascata"], ["boxWhisker", "caixa"]] as const) {
      const p = abrir(serie(layout), "size");
      const g = p.abas[0]!.graficos![0]!;
      expect([g.tipo, g.titulo, g.legenda, g.series[0]!.cor]).toEqual([tipo, "Meu & gráfico", "t", "#FF8800"]);
      expect(g.series[0]).toMatchObject({ valores: "Dados!$C$2:$C$5", categorias: "Dados!$A$2:$B$5", nomeRef: "Dados!$C$1" });
      expect(dadosDoGrafico(p, 0, g).series[0]!.valores).toEqual([10, 4, 7, 5]);
    }
  });

  it("histograma e Pareto: o que separa é a linha do acumulado", () => {
    const faixas = '<cx:layoutPr><cx:binning intervalClosed="r"/></cx:layoutPr>';
    expect(abrir(serie("clusteredColumn", 0, faixas)).abas[0]!.graficos![0]!.tipo).toBe("histograma");
    expect(abrir(serie("clusteredColumn", 0, "<cx:layoutPr><cx:aggregation/></cx:layoutPr>") + serie("paretoLine")).abas[0]!.graficos![0]!).toMatchObject({ tipo: "pareto", series: [{ valores: "Dados!$C$2:$C$5" }] });
  });

  it("sem mudança, volta ao arquivo no formato do Excel, sem depender dos nomes escondidos", () => {
    const p = abrir(serie("funnel"));
    expect(p.nomes ?? []).toEqual([]);
    const z = unzipSync(escreverXlsx(p));
    const volta = strFromU8(z["xl/charts/chartEx1.xml"]!);
    expect(volta).toContain('layoutId="funnel"');
    expect(volta).toContain("<cx:f>Dados!$C$2:$C$5</cx:f>");
    expect(volta).not.toContain("_xlchart");
    expect(strFromU8(z["xl/drawings/drawing1.xml"]!)).toContain('xmlns:cx2="http://schemas.microsoft.com/office/drawing/2015/10/21/chartex" Requires="cx2"');
    expect(strFromU8(z["xl/drawings/_rels/drawing1.xml.rels"]!)).toContain(REL_CHARTEX);
    expect(strFromU8(z["[Content_Types].xml"]!)).toContain('/xl/charts/chartEx1.xml" ContentType="application/vnd.ms-office.chartex+xml"');
    expect(lerXlsx(escreverXlsx(p)).abas[0]!.graficos![0]).toMatchObject({ tipo: "funil", moderno: { prefixo: "cx2" } });
  });

  it("com os dados mudados de lugar, é gerado de novo e continua certo", () => {
    const p = abrir(serie("funnel"));
    inserirLinhas(p.abas[0]!, 0, 1, p).fazer();
    const z = escreverXlsx(p);
    expect(unzipSync(z)["xl/charts/chartEx1.xml"]).toBeUndefined();
    expect(lerXlsx(z).abas[0]!.graficos![0]).toMatchObject({ tipo: "funil", series: [{ valores: "Dados!$C$3:$C$6" }] });
  });

  // o mapa como o Excel grava: valores em "colorVal" e o desenho das regiões (do Bing) guardado no próprio arquivo
  const geografia = '<cx:layoutPr><cx:geography cultureLanguage="pt-BR" cultureRegion="BR" attribution="Powered by Bing"><cx:geoCache provider="{E9337A44-BEBE-4D9F-B70C-5C5E7DAFC167}"><cx:binaryData>QUJD+/9=</cx:binaryData></cx:geoCache></cx:geography></cx:layoutPr>';

  it("mapa: lido com as regiões e os valores, para aparecer na tela", () => {
    const p = abrir(serie("regionMap", 0, geografia), "colorVal");
    const g = p.abas[0]!.graficos![0]!;
    expect([g.tipo, g.titulo]).toEqual(["mapa", "Meu & gráfico"]);
    expect(g.series[0]).toMatchObject({ valores: "Dados!$C$2:$C$5", categorias: "Dados!$A$2:$B$5" });
    expect(dadosDoGrafico(p, 0, g).series[0]!.valores).toEqual([10, 4, 7, 5]);
  });

  it("mapa: sem mudança, volta ao arquivo como veio, com o desenho das regiões", () => {
    const p = abrir(serie("regionMap", 0, geografia), "colorVal");
    const volta = strFromU8(unzipSync(escreverXlsx(p))["xl/charts/chartEx1.xml"]!);
    expect(volta).toContain('layoutId="regionMap"');
    expect(volta).toContain('<cx:geoCache provider="{E9337A44-BEBE-4D9F-B70C-5C5E7DAFC167}"><cx:binaryData>QUJD+/9=</cx:binaryData></cx:geoCache>');
    expect(lerXlsx(escreverXlsx(p)).abas[0]!.graficos![0]!.tipo).toBe("mapa");
  });

  it("mapa mudado: vai como barras para o Excel e volta como mapa no U2", () => {
    const p = abrir(serie("regionMap", 0, geografia), "colorVal");
    inserirLinhas(p.abas[0]!, 0, 1, p).fazer();
    const z = escreverXlsx(p);
    expect(unzipSync(z)["xl/charts/chartEx1.xml"]).toBeUndefined();
    expect(strFromU8(unzipSync(z)["xl/charts/chart1.xml"]!)).toContain('<c:barDir val="bar"/>');
    expect(lerXlsx(z).abas[0]!.graficos![0]).toMatchObject({ tipo: "mapa", series: [{ valores: "Dados!$C$3:$C$6" }] });
  });

  it("lixo não quebra a leitura", () => {
    expect(lerModerno("<cx:chartSpace/>")).toBeNull();
    expect(lerModerno(chartEx(serie("tipoQueNaoExiste")))).toBeNull();
    expect(abrir(serie("tipoQueNaoExiste")).abas[0]!.graficos ?? []).toEqual([]);
  });
});

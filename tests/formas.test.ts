// @ts-ignore sem tipos do node
import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { lerFormas, retanguloDaForma } from "../src/formas";
import { lerXlsx } from "../src/xlsx";

const ancora = (sp: string) =>
  `<xdr:twoCellAnchor xmlns:xdr="x" xmlns:a="y"><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>${sp}<xdr:clientData/></xdr:twoCellAnchor>`;

describe("formas e caixas de texto na tela", () => {
  it("elipse com cor do tema, linha própria e texto centralizado", () => {
    const [f] = lerFormas([ancora(`<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="E"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="ellipse"/><a:ln w="25400"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></xdr:spPr><xdr:style><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></xdr:style><xdr:txBody><a:bodyPr anchor="ctr"/><a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="1400" b="1"/><a:t>Oi &amp; tchau</a:t></a:r></a:p></xdr:txBody></xdr:sp>`)], [])!;
    expect(f).toMatchObject({ geometria: "ellipse", fundo: "#4472C4", linha: "#FF0000", ancoraTexto: "ctr" });
    expect(f!.espessura).toBeCloseTo(25400 / 9525);
    expect(f!.paragrafos[0]).toMatchObject({ texto: "Oi & tchau", negrito: true, tamanho: 14, cor: "#FFFFFF", alinhamento: "center" });
  });

  it("caixa de texto: fundo branco, sem linha, texto preto; tamanho pela âncora", () => {
    const [f] = lerFormas([ancora(`<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="T"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"/></xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>nota</a:t></a:r></a:p></xdr:txBody></xdr:sp>`)], [])!;
    expect(f).toMatchObject({ fundo: "#FFFFFF", linha: null });
    expect(f!.paragrafos[0]!.cor).toBe("#000000");
    const aba = { ocultaColunas: new Set(), ocultaLinhas: new Set(), largurasColunas: new Map(), alturasLinhas: new Map(), larguraPadrao: 64, alturaPadrao: 20 } as never;
    expect(retanguloDaForma(aba, f!)).toEqual({ x: 64, y: 40, w: 128, h: 60 });
  });

  it("grupo: cada forma de dentro aparece no lugar dela, inclusive em grupo dentro de grupo", () => {
    const fs = lerFormas([ancora(`<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="1" name="G"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="1000"/><a:chOff x="0" y="0"/><a:chExt cx="100" cy="100"/></a:xfrm></xdr:grpSpPr><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="9" name="S"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="50" cy="100"/></a:xfrm><a:prstGeom prst="rect"/></xdr:spPr></xdr:sp><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="9" name="S"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="50" y="50"/><a:ext cx="50" cy="50"/></a:xfrm><a:prstGeom prst="ellipse"/></xdr:spPr></xdr:sp><xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="1" name="G"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x="50" y="0"/><a:ext cx="50" cy="50"/><a:chOff x="0" y="0"/><a:chExt cx="10" cy="10"/></a:xfrm></xdr:grpSpPr><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="9" name="S"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></a:xfrm><a:prstGeom prst="triangle"/></xdr:spPr></xdr:sp></xdr:grpSp></xdr:grpSp>`)], []);
    const aba = { ocultaColunas: new Set(), ocultaLinhas: new Set(), largurasColunas: new Map(), alturasLinhas: new Map(), larguraPadrao: 64, alturaPadrao: 20 } as never;
    // as partes e, por último, a moldura do grupo (invisível; é ela que se seleciona)
    expect(fs.map((f) => (f.grupo ? "moldura" : f.geometria))).toEqual(["rect", "ellipse", "triangle", "moldura"]);
    expect(fs.slice(0, 3).every((f) => f.indice === 0 && f.noGrupo)).toBe(true);
    expect(retanguloDaForma(aba, fs[3]!)).toEqual({ x: 64, y: 40, w: 128, h: 60 });
    expect(retanguloDaForma(aba, fs[0]!)).toEqual({ x: 64, y: 40, w: 64, h: 60 });
    expect(retanguloDaForma(aba, fs[1]!)).toEqual({ x: 128, y: 70, w: 64, h: 30 });
    expect(retanguloDaForma(aba, fs[2]!)).toEqual({ x: 128, y: 40, w: 64, h: 30 });
  });

  it("as formas do arquivo de teste são lidas", () => {
    const p = lerXlsx(new Uint8Array(readFileSync(new URL("./fixtures/preservar.xlsx", import.meta.url))));
    const a = p.abas.find((x) => x.preservado?.formas)!;
    expect(lerFormas(a.preservado!.formas!, p.tema ?? []).length).toBeGreaterThan(0);
  });
});

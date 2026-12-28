import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { lerCsv } from "../src/csv";
import { escreverXlsx } from "../src/escrever";
import { xmlDaForma } from "../src/formasEditar";

/** Um .xlsx com um SmartArt montado pela especificação: âncora com `dgm:relIds`, dados e o desenho pronto (`dsp`). */
export function comSmartArt(): Uint8Array {
  const p = lerCsv("a;b\n1;2");
  const aba = p.abas[0]!;
  // parte de um arquivo com uma forma e troca a forma pelo quadro do diagrama
  aba.preservado = { formas: [xmlDaForma(aba, "rect", { x: 100, y: 50, w: 400, h: 200 })] };
  const zip = unzipSync(escreverXlsx(p));
  const nome = Object.keys(zip).find((n) => /^xl\/drawings\/[^/]+\.xml$/.test(n))!;
  const desenho = strFromU8(zip[nome]!);
  const quadro = `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Diagrama 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:dm="rId1" r:lo="rId2" r:qs="rId3" r:cs="rId4"/></a:graphicData></a:graphic></xdr:graphicFrame>`;
  zip[nome] = strToU8(desenho.replace(/<xdr:sp[\s>][\s\S]*<\/xdr:sp>/, quadro));
  const emu = (px: number) => px * 9525;
  const sp = (x: number, texto: string) => `<dsp:sp modelId="{A}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm><a:off x="${emu(x)}" y="${emu(50)}"/><a:ext cx="${emu(100)}" cy="${emu(100)}"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent1"><a:hueOff val="0"/></a:schemeClr></a:solidFill></dsp:spPr><dsp:style><a:lnRef idx="2"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef><a:fillRef idx="1"><a:scrgbClr r="0" g="0" b="0"/></a:fillRef><a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></dsp:style><dsp:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="pt-BR" sz="1400"/><a:t>${texto}</a:t></a:r></a:p></dsp:txBody><dsp:txXfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></dsp:txXfrm></dsp:sp>`;
  zip["xl/diagrams/drawing1.xml"] = strToU8(`<?xml version="1.0"?><dsp:drawing xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>${sp(0, "Início")}${sp(300, "Fim")}</dsp:spTree></dsp:drawing>`);
  zip["xl/diagrams/data1.xml"] = strToU8(`<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dgm:extLst><a:ext uri="x"><dsp:dataModelExt xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" relId="rId6" minVer="x"/></a:ext></dgm:extLst></dgm:dataModel>`);
  zip[nome.replace("drawings/", "drawings/_rels/") + ".rels"] = strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData" Target="../diagrams/data1.xml"/><Relationship Id="rId6" Type="http://schemas.microsoft.com/office/2007/relationships/diagramDrawing" Target="../diagrams/drawing1.xml"/><Relationship Id="rId7" Type="http://schemas.microsoft.com/office/2007/relationships/diagramDrawing" Target="../diagrams/drawing9.xml"/></Relationships>`);
  const rels = nome.replace("drawings/", "drawings/_rels/") + ".rels";
  for (const [i, tipo] of ["Layout", "QuickStyle", "Colors"].entries()) {
    zip[rels] = strToU8(strFromU8(zip[rels]!).replace("</Relationships>", `<Relationship Id="rId${i + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagram${tipo}" Target="../diagrams/${tipo.toLowerCase()}1.xml"/></Relationships>`));
    zip[`xl/diagrams/${tipo.toLowerCase()}1.xml`] = strToU8("<dgm:x xmlns:dgm=\"d\"/>");
  }
  return zipSync(zip);
}

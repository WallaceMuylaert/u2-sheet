import { aplicarTint } from "./cores";
import type { Estilo, EstiloCondicional, Planilha } from "./model";

/**
 * Temas de cor do documento (Layout de Página → Cores, no Excel). As cores ficam na ordem de `Planilha.tema`:
 * claro 1, escuro 1, claro 2, escuro 2, destaques 1 a 6, link e link visitado.
 */
export const TEMAS_DOCUMENTO: Array<{ nome: string; cores: string[] }> = [
  { nome: "Office", cores: ["#FFFFFF", "#000000", "#E7E6E6", "#44546A", "#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47", "#0563C1", "#954F72"] },
  { nome: "Office 2023", cores: ["#FFFFFF", "#000000", "#E8E8E8", "#0E2841", "#156082", "#E97132", "#196B24", "#0F9ED5", "#A02B93", "#4EA72E", "#467886", "#96607D"] },
  { nome: "Office 2007–2010", cores: ["#FFFFFF", "#000000", "#EEECE1", "#1F497D", "#4F81BD", "#C0504D", "#9BBB59", "#8064A2", "#4BACC6", "#F79646", "#0000FF", "#800080"] },
  { nome: "Escala de cinza", cores: ["#FFFFFF", "#000000", "#F8F8F8", "#000000", "#DDDDDD", "#B2B2B2", "#969696", "#808080", "#5F5F5F", "#4D4D4D", "#5F5F5F", "#919191"] },
  { nome: "Azul", cores: ["#FFFFFF", "#000000", "#DBEFF9", "#17406D", "#0F6FC6", "#009DD9", "#0BD0D9", "#10CF9B", "#7CCA62", "#A5C249", "#F49100", "#85DFD0"] },
  { nome: "Verde", cores: ["#FFFFFF", "#000000", "#E3DED1", "#455F51", "#549E39", "#8AB833", "#C0CF3A", "#029676", "#4AB5C4", "#0989B1", "#6B9F25", "#BA6906"] },
  { nome: "Laranja", cores: ["#FFFFFF", "#000000", "#CCDDEA", "#637052", "#E48312", "#BD582C", "#865640", "#9B8357", "#C2BC80", "#94A088", "#2998E3", "#8C8C8C"] },
  { nome: "Vermelho", cores: ["#FFFFFF", "#000000", "#E5C243", "#323232", "#A5300F", "#D55816", "#E19825", "#B19C7D", "#7F5F52", "#B27D49", "#6B9F25", "#B26B02"] },
  { nome: "Violeta", cores: ["#FFFFFF", "#000000", "#DCD8DC", "#373545", "#AD84C6", "#8784C7", "#5D739A", "#6997AF", "#84ACB6", "#6F8183", "#69A020", "#8C8C8C"] },
];

/** Os tons que a paleta do Excel oferece para cada cor do tema (mais claros e mais escuros). */
const TONS = [0, 0.8, 0.6, 0.4, -0.25, -0.5, -0.05, -0.15, -0.35, 0.5, 0.35, 0.25, 0.15, 0.05, -0.1, 0.9, -0.75, -0.9];

/**
 * De-para das cores: cada cor do tema antigo (e os tons dela) vai para a mesma posição do tema novo.
 * Claro 1 e escuro 1 (branco e preto) ficam: o texto preto não vira outra cor.
 */
export function mapaDeCores(antigo: string[], novo: string[]): Map<string, string> {
  const mapa = new Map<string, string>();
  for (let i = 2; i < Math.min(antigo.length, novo.length); i++) {
    for (const t of TONS) {
      const de = aplicarTint(antigo[i]!, t).toUpperCase();
      if (!mapa.has(de)) mapa.set(de, aplicarTint(novo[i]!, t).toUpperCase());
    }
  }
  for (const [k, v] of mapa) if (k === v) mapa.delete(k);
  return mapa;
}

const trocar = (cor: string | undefined, mapa: Map<string, string>): string | undefined => (cor ? (mapa.get(cor.toUpperCase()) ?? cor) : cor);

function estiloTrocado(e: Estilo, mapa: Map<string, string>): Estilo {
  const bordas: Estilo["bordas"] = {};
  for (const [lado, b] of Object.entries(e.bordas) as Array<[keyof Estilo["bordas"], NonNullable<Estilo["bordas"][keyof Estilo["bordas"]]>]>) bordas[lado] = { ...b, cor: trocar(b.cor, mapa) ?? b.cor };
  return { ...e, cor: trocar(e.cor, mapa) ?? e.cor, fundo: trocar(e.fundo ?? undefined, mapa) ?? e.fundo, bordas };
}

function condicionalTrocado(e: EstiloCondicional | undefined, mapa: Map<string, string>): EstiloCondicional | undefined {
  if (!e) return e;
  return { ...e, ...(e.cor ? { cor: trocar(e.cor, mapa) } : {}), ...(e.fundo ? { fundo: trocar(e.fundo, mapa) } : {}) };
}

/** O arquivo theme1.xml com outras cores. Sem tema no arquivo, monta um completo (o Excel exige fontes e efeitos). */
export function temaXmlCom(xml: string | undefined, cores: string[], nome: string): string {
  const ordem = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];
  const esquema = `<a:clrScheme name="${nome.replace(/[<&"]/g, "")}">${ordem.map((n, i) => `<a:${n}><a:srgbClr val="${cores[i]!.slice(1)}"/></a:${n}>`).join("")}</a:clrScheme>`.replace(/<a:lt1>.*?<\/a:lt1>/, `<a:lt1><a:sysClr val="window" lastClr="${cores[0]!.slice(1)}"/></a:lt1>`).replace(/<a:dk1>.*?<\/a:dk1>/, `<a:dk1><a:sysClr val="windowText" lastClr="${cores[1]!.slice(1)}"/></a:dk1>`);
  // a ordem do esquema no arquivo é dk1, lt1, dk2, lt2
  const noArquivo = esquema.replace(/(<a:lt1>.*?<\/a:lt1>)(<a:dk1>.*?<\/a:dk1>)(<a:lt2>.*?<\/a:lt2>)(<a:dk2>.*?<\/a:dk2>)/, "$2$1$4$3");
  if (xml && /<a:clrScheme[\s\S]*?<\/a:clrScheme>/.test(xml)) return xml.replace(/<a:clrScheme[\s\S]*?<\/a:clrScheme>/, noArquivo);
  const fill = (x: string): string => `<a:solidFill><a:schemeClr val="phClr">${x}</a:schemeClr></a:solidFill>`;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme"><a:themeElements>${noArquivo}<a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst>${fill("")}${fill('<a:tint val="50000"/>')}${fill('<a:shade val="80000"/>')}</a:fillStyleLst><a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst>${fill("")}${fill('<a:tint val="95000"/>')}${fill('<a:shade val="90000"/>')}</a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`;
}

/** O que muda na pasta ao trocar o tema (para um comando com desfazer). */
export interface TrocaDeTema {
  estilos: Estilo[];
  tema: string[];
  temaXml: string;
  condicionais: Array<NonNullable<Planilha["abas"][number]["condicionais"]> | undefined>;
}

export function trocaDeTema(p: Planilha, cores: string[], nome: string, atual: string[]): TrocaDeTema {
  const mapa = mapaDeCores(atual, cores);
  return {
    estilos: p.estilos.map((e) => estiloTrocado(e, mapa)),
    tema: [...cores],
    temaXml: temaXmlCom(p.temaXml, cores, nome),
    condicionais: p.abas.map((a) => a.condicionais?.map((r) => ({ ...r, estilo: condicionalTrocado(r.estilo, mapa) }))),
  };
}

// ------------------------------------------------------------------ fontes do tema

/** Pares de fontes (títulos e corpo) de Layout de Página → Fontes, no Excel. */
export const FONTES_DOCUMENTO: Array<{ nome: string; titulo: string; corpo: string }> = [
  { nome: "Office", titulo: "Calibri Light", corpo: "Calibri" },
  { nome: "Office 2023", titulo: "Aptos Display", corpo: "Aptos Narrow" },
  { nome: "Office 2007–2010", titulo: "Cambria", corpo: "Calibri" },
  { nome: "Arial", titulo: "Arial", corpo: "Arial" },
  { nome: "Arial Black–Arial", titulo: "Arial Black", corpo: "Arial" },
  { nome: "Century Gothic", titulo: "Century Gothic", corpo: "Century Gothic" },
  { nome: "Franklin Gothic", titulo: "Franklin Gothic Medium", corpo: "Franklin Gothic Book" },
  { nome: "Garamond", titulo: "Garamond", corpo: "Garamond" },
  { nome: "Georgia", titulo: "Georgia", corpo: "Georgia" },
  { nome: "Segoe UI", titulo: "Segoe UI", corpo: "Segoe UI" },
  { nome: "Times New Roman–Arial", titulo: "Times New Roman", corpo: "Arial" },
  { nome: "Trebuchet MS", titulo: "Trebuchet MS", corpo: "Trebuchet MS" },
  { nome: "Verdana", titulo: "Verdana", corpo: "Verdana" },
];

/** As fontes do tema do arquivo (sem tema: as do Office de sempre). */
export function fontesDoTema(xml: string | undefined): { titulo: string; corpo: string } {
  const de = (parte: string): string | undefined => new RegExp(`<a:${parte}>[\\s\\S]*?<a:latin [^>]*?typeface="([^"]*)"`).exec(xml ?? "")?.[1]?.replace(/&amp;/g, "&");
  return { titulo: de("majorFont") || "Calibri Light", corpo: de("minorFont") || "Calibri" };
}

/** O que muda ao trocar as fontes do tema: quem usava a fonte de título ou de corpo passa para a nova; as outras ficam. */
export function trocaDeFontes(p: Planilha, novo: { nome: string; titulo: string; corpo: string }): { estilos: Estilo[]; temaXml: string } {
  const velho = fontesDoTema(p.temaXml);
  const base = p.temaXml ?? temaXmlCom(undefined, p.tema?.length === 12 ? p.tema : TEMAS_DOCUMENTO[0]!.cores, "Office");
  const seguro = (s: string): string => s.replace(/&/g, "&amp;").replace(/[<"]/g, "");
  const parte = (tag: string, f: string): string => `<a:${tag}><a:latin typeface="${seguro(f)}"/><a:ea typeface=""/><a:cs typeface=""/></a:${tag}>`;
  const esquema = `<a:fontScheme name="${seguro(novo.nome)}">${parte("majorFont", novo.titulo)}${parte("minorFont", novo.corpo)}</a:fontScheme>`;
  const temaXml = /<a:fontScheme[\s\S]*?<\/a:fontScheme>/.test(base) ? base.replace(/<a:fontScheme[\s\S]*?<\/a:fontScheme>/, () => esquema) : base.replace(/<\/a:clrScheme>/, (x) => x + esquema);
  const de = (f: string): string => (f === velho.corpo ? novo.corpo : f === velho.titulo ? novo.titulo : f);
  return { estilos: p.estilos.map((e) => ({ ...e, fonte: de(e.fonte) })), temaXml };
}

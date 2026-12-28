import type { Grafico, SerieGrafico, TipoGrafico } from "./model";
import { attr, decodificar, els, primeiro } from "./xml";

/**
 * Gráficos que o Excel 2016 em diante guarda num formato à parte ("chartEx"): histograma, Pareto, caixa, treemap,
 * explosão solar, funil e cascata. Lidos para os tipos do U2; sem mudança, voltam ao arquivo como vieram.
 */

export const NS_CHARTEX = "http://schemas.microsoft.com/office/drawing/2014/chartex";
export const REL_CHARTEX = "http://schemas.microsoft.com/office/2014/relationships/chartEx";
export const MIME_CHARTEX = "application/vnd.ms-office.chartex+xml";

/** O arquivo pode citar os dados por nomes escondidos (`_xlchart.v1.0`): troca pela referência que eles guardam. */
export function resolverNomes(xml: string, workbook: string | null): string {
  if (!xml.includes("_xlchart.") || !workbook) return xml;
  const nomes = new Map<string, string>();
  for (const d of els(workbook, "definedName")) {
    const n = attr(d, "name");
    if (n?.startsWith("_xlchart.")) nomes.set(n, d.miolo.trim()); // continua escapado: vai de volta para um XML
  }
  return xml.replace(/_xlchart\.v\d+\.\d+/g, (n) => nomes.get(n) ?? n);
}

/** Os espaços de nomes que o desenho exige para mostrar o gráfico (`Requires="cx1"`), para gravar igual. */
export function exigencia(ancora: string, desenho: string): { prefixo: string; uri: string } {
  const choice = /<(?:\w+:)?Choice\s[^>]*>/.exec(ancora)?.[0] ?? "";
  const prefixo = /\sRequires="(\w+)"/.exec(choice)?.[1];
  const raiz = /<(?:\w+:)?wsDr\s[^>]*>/.exec(desenho)?.[0] ?? "";
  const uri = prefixo && (new RegExp(`\\sxmlns:${prefixo}="([^"<>]+)"`).exec(choice) ?? new RegExp(`\\sxmlns:${prefixo}="([^"<>]+)"`).exec(raiz))?.[1];
  return prefixo && uri ? { prefixo, uri } : { prefixo: "cx1", uri: "http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" };
}

const LAYOUTS: Record<string, TipoGrafico> = { clusteredColumn: "histograma", boxWhisker: "caixa", treemap: "treemap", sunburst: "explosao", funnel: "funil", waterfall: "cascata" };

/** Lê o gráfico; null se for de um tipo que não temos (mapa) ou se os dados não derem para entender. */
export function lerModerno(xml: string, avisos: string[] = []): Pick<Grafico, "tipo" | "titulo" | "series" | "legenda" | "empilhado"> | null {
  const area = primeiro(xml, "plotArea");
  if (!area) return null;
  const dados = new Map<string, { cat?: string; val?: string; textos: string[]; numeros: Array<number | null> }>();
  for (const d of els(primeiro(xml, "chartData")?.miolo ?? "", "data")) {
    const cat = primeiro(d.miolo, "strDim");
    const nums = els(d.miolo, "numDim");
    const val = nums.find((n) => attr(n, "type") === "val" || attr(n, "type") === "size") ?? nums[0];
    const ref = (e: typeof cat): string | undefined => {
      const f = decodificar(primeiro(e?.miolo ?? "", "f")?.miolo ?? "").trim();
      return f && !f.startsWith("_xlchart.") ? f : undefined;
    };
    // só o primeiro nível: é o que serve de rótulo quando a referência não pode ser lida
    const nivel = primeiro(cat?.miolo ?? "", "lvl")?.miolo ?? "";
    const pontos = (m: string): string[] => {
      const out: string[] = [];
      for (const p of els(m, "pt")) {
        const i = Number(attr(p, "idx"));
        if (Number.isInteger(i) && i >= 0 && i < 100_000) out[i] = decodificar(p.miolo);
      }
      return Array.from(out, (v) => v ?? "");
    };
    dados.set(attr(d, "id") ?? "", {
      cat: ref(cat), val: ref(val), textos: pontos(nivel),
      numeros: pontos(primeiro(val?.miolo ?? "", "lvl")?.miolo ?? "").map((v) => (v === "" || Number.isNaN(Number(v)) ? null : Number(v))),
    });
  }
  const lidas = els(area.miolo, "series").filter((s) => attr(s, "hidden") !== "1");
  const colunas = lidas.filter((s) => attr(s, "layoutId") !== "paretoLine");
  let tipo = LAYOUTS[attr(colunas[0], "layoutId") ?? ""];
  if (!tipo) return null;
  const primeira = colunas[0]!;
  const faixas = primeiro(primeira.miolo, "binning");
  const daPrimeira = dados.get(attr(primeiro(primeira.miolo, "dataId"), "val") ?? "");
  if (tipo === "histograma" && (lidas.length > colunas.length || !faixas) && (daPrimeira?.cat || daPrimeira?.textos.length)) tipo = "pareto";
  if (tipo === "histograma" && faixas && (primeiro(faixas.miolo, "binSize") || primeiro(faixas.miolo, "binCount") || attr(faixas, "underflow") || attr(faixas, "overflow"))) {
    avisos.push("faixas escolhidas à mão no histograma (a tela usa as automáticas; o arquivo mantém as suas)");
  }
  const series: SerieGrafico[] = [];
  for (const s of colunas) {
    const d = dados.get(attr(primeiro(s.miolo, "dataId"), "val") ?? "");
    if (!d || (!d.val && !d.numeros.length)) continue;
    const tx = primeiro(s.miolo, "tx")?.miolo ?? "";
    const nomeRef = decodificar(primeiro(tx, "f")?.miolo ?? "").trim();
    const nome = decodificar(primeiro(tx, "v")?.miolo ?? "");
    const cor = /<(?:\w+:)?spPr[\s>][\s\S]*?<(?:\w+:)?solidFill>\s*<(?:\w+:)?srgbClr\s[^>]*?val="([0-9A-Fa-f]{6})"/.exec(s.miolo.replace(/<(?:\w+:)?dataPt[\s>][\s\S]*?<\/(?:\w+:)?dataPt>/g, ""))?.[1];
    series.push({
      nome: nome || undefined,
      nomeRef: nomeRef && !nomeRef.startsWith("_xlchart.") ? nomeRef : undefined,
      valores: d.val ?? "",
      cacheValores: d.numeros,
      cacheCategorias: d.textos,
      ...(d.cat && tipo !== "histograma" ? { categorias: d.cat } : {}),
      ...(cor ? { cor: `#${cor}` } : {}),
    });
  }
  if (!series.length) return null;
  const titulo = primeiro(xml.slice(0, xml.search(/<(?:\w+:)?plotArea[\s>]/)).replace(/<(?:\w+:)?chartData[\s>][\s\S]*?<\/(?:\w+:)?chartData>/, ""), "title");
  const rico = titulo ? els(titulo.miolo, "t").map((t) => decodificar(t.miolo)).join("") : "";
  const texto = rico || (titulo ? decodificar(primeiro(titulo.miolo, "v")?.miolo ?? "") : "");
  const leg = primeiro(xml, "legend");
  const pos = attr(leg, "pos");
  return { tipo, titulo: texto || null, series, legenda: !leg ? null : pos === "b" || pos === "t" || pos === "l" ? pos : "r", empilhado: false };
}

/** Pode voltar ao arquivo como veio? Mudado (sem `xmlOriginal`) ou preso a outra parte do arquivo, não. */
export const voltaComoVeio = (g: Grafico): boolean => !!g.moderno && !!g.xmlOriginal && !/\sr:(?:id|embed|link)="/.test(g.xmlOriginal);

/** O quadro do gráfico dentro da âncora. Num Excel antigo aparece o aviso, como o próprio Excel grava. */
export function quadroModerno(g: Grafico, id: number, nome: string, larg: number, alt: number): string {
  const { prefixo, uri } = g.moderno!;
  const X = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/"/g, "&quot;");
  const props = `<xdr:cNvPr id="${id}" name="${X(nome)}"/>`;
  return `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:${prefixo}="${X(uri)}" Requires="${prefixo}"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>${props}<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${NS_CHARTEX}"><cx:chart xmlns:cx="${NS_CHARTEX}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId${id - 1}"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr>${props}<xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${larg}" cy="${alt}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:prstClr val="white"/></a:solidFill></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="pt-BR" sz="1100"/><a:t>Este gráfico só aparece no Excel 2016 ou mais novo.</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent>`;
}

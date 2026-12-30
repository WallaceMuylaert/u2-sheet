import { ancoraDePosicao, PALETA, posicaoAbsoluta } from "./grafico";
import type { DadosGrafico } from "./grafico";
import { comoClassico, marcaDoGrafico, URI_GRAFICO } from "./graficosExtras";
import { quadroModerno, voltaComoVeio } from "./graficosModernos";
import { xmlFormas } from "./preservar";
import { aceitaRotulos, aceitaTabela, aceitaTendencia, aceitaTitulos, noSegundoEixo } from "./recursosDoGrafico";
import { URI_CASCATA, type Aba, type Flutuante, type Grafico, type SerieGrafico, type TipoTendencia } from "./model";

/** Gravação dos gráficos: um drawing por aba (com as âncoras) e um chart por gráfico. */

const EMU = 9525;
const X = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const NS_C = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

const semHex = (c: string): string => c.replace("#", "").toUpperCase().padStart(6, "0").slice(0, 6);


/** Números e textos escritos no próprio gráfico (os calculados, que não estão em célula nenhuma). */
const numerosFixos = (v: Array<number | null>): string => `<c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="${v.length}"/>${v.map((x, i) => (x === null ? "" : `<c:pt idx="${i}"><c:v>${x}</c:v></c:pt>`)).join("")}</c:numLit>`;
const textosFixos = (v: string[]): string => `<c:strLit><c:ptCount val="${v.length}"/>${v.map((x, i) => `<c:pt idx="${i}"><c:v>${X(x)}</c:v></c:pt>`).join("")}</c:strLit>`;

const TENDENCIAS: Record<TipoTendencia, string> = { linear: "linear", exponencial: "exp", logaritmica: "log", polinomial: "poly", potencia: "power", media: "movingAvg" };
function xmlTendencia(g: Grafico, s: SerieGrafico, cor: string): string {
  const t = s.tendencia;
  if (!t || !aceitaTendencia(g)) return "";
  const extra = t.tipo === "polinomial" ? `<c:order val="${t.grau ?? 2}"/>` : t.tipo === "media" ? `<c:period val="${t.periodos ?? 2}"/>` : "";
  const media = t.tipo === "media"; // sem equação; sem as marcas, o LibreOffice escreve uma
  const mostra = `<c:dispRSqr val="${t.r2 && !media ? 1 : 0}"/><c:dispEq val="${t.equacao && !media ? 1 : 0}"/>`;
  return `<c:trendline><c:spPr><a:ln w="19050" cap="rnd"><a:solidFill><a:srgbClr val="${cor}"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr><c:trendlineType val="${TENDENCIAS[t.tipo]}"/>${extra}${mostra}</c:trendline>`;
}
/** Rótulos de dados. A posição só vai nos tipos em que o Excel a aceita (em área, rosca e radar ela invalida o arquivo). */
function xmlRotulos(g: Grafico): string {
  if (!g.rotulos || !aceitaRotulos(g.tipo)) return "";
  const fatias = g.tipo === "pizza" || g.tipo === "rosca";
  const pos = g.tipo === "coluna" || g.tipo === "barra" ? (g.empilhado ? "ctr" : "outEnd") : g.tipo === "linha" || g.tipo === "dispersao" ? "t" : g.tipo === "bolhas" ? "ctr" : g.tipo === "pizza" ? "bestFit" : "";
  return `<c:dLbls>${pos ? `<c:dLblPos val="${pos}"/>` : ""}<c:showLegendKey val="0"/><c:showVal val="${fatias ? 0 : 1}"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="${fatias ? 1 : 0}"/><c:showBubbleSize val="0"/></c:dLbls>`;
}

/** `pontos`: quantas fatias tem a pizza ou a rosca (cada uma leva a sua cor). */
function xmlSerie(gr: Grafico, s: SerieGrafico, i: number, pontos = 0): string {
  // na combinação, cada série é escrita no formato do seu grupo
  const g: Grafico = gr.tipo === "combinacao" ? { ...gr, empilhado: false, tipo: s.tipoSerie === "linha" ? "linha" : "coluna" } : gr.tipo === "cascata" ? { ...gr, empilhado: false, tipo: "coluna" } : gr;
  const cor = semHex(s.cor ?? PALETA[i % PALETA.length]!);
  const tx = s.nomeRef ? `<c:tx><c:strRef><c:f>${X(s.nomeRef)}</c:f></c:strRef></c:tx>` : s.nome ? `<c:tx><c:v>${X(s.nome)}</c:v></c:tx>` : "";
  const preenchimento = `<a:solidFill><a:srgbClr val="${cor}"/></a:solidFill>`;
  // pizza e rosca: a cor é de cada fatia (uma cor na série pintaria todas iguais); dispersão: só os pontos, sem a linha que os ligaria
  const fatias = g.tipo === "pizza" || g.tipo === "rosca";
  const sp = fatias ? "" : g.tipo === "dispersao" ? '<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr>' : g.tipo === "linha" || g.tipo === "radar" ? `<c:spPr><a:ln w="28575" cap="rnd">${preenchimento}<a:round/></a:ln></c:spPr>` : `<c:spPr>${preenchimento}</c:spPr>`;
  const cabeca = `<c:idx val="${i}"/><c:order val="${i}"/>${tx}${sp}`;
  const fixa = !s.valores && s.cacheValores;
  const val = `<c:val>${fixa ? numerosFixos(s.cacheValores!) : `<c:numRef><c:f>${X(s.valores)}</c:f></c:numRef>`}</c:val>`;
  // rótulos em mais de uma coluna: o Excel usa outra marca
  const niveis = /\$([A-Z]+)\$\d+:\$([A-Z]+)\$/.exec(s.categorias ?? "");
  const tipoRef = niveis && niveis[1] !== niveis[2] ? "multiLvlStrRef" : "strRef";
  const cat = s.categorias ? `<c:cat><c:${tipoRef}><c:f>${X(s.categorias)}</c:f></c:${tipoRef}></c:cat>` : fixa && s.cacheCategorias ? `<c:cat>${textosFixos(s.cacheCategorias)}</c:cat>` : "";
  // rótulos e tendência: depois do marcador (ou do invertIfNegative) e antes dos dados, que é a ordem do formato
  const mais = xmlRotulos(g) + (gr.tipo === "cascata" ? "" : xmlTendencia(g, s, cor));
  if (g.tipo === "bolhas") {
    const xv = s.x ? `<c:xVal><c:numRef><c:f>${X(s.x)}</c:f></c:numRef></c:xVal>` : "";
    const tam = s.tamanhos ? `<c:bubbleSize><c:numRef><c:f>${X(s.tamanhos)}</c:f></c:numRef></c:bubbleSize>` : "";
    return `<c:ser>${cabeca}<c:invertIfNegative val="0"/>${mais}${xv}<c:yVal><c:numRef><c:f>${X(s.valores)}</c:f></c:numRef></c:yVal>${tam}<c:bubble3D val="0"/></c:ser>`;
  }
  if (g.tipo === "radar") return `<c:ser>${cabeca}<c:marker><c:symbol val="circle"/><c:size val="5"/></c:marker>${mais}${cat}${val}</c:ser>`;
  if (g.tipo === "dispersao") {
    const xv = s.x ? `<c:xVal><c:numRef><c:f>${X(s.x)}</c:f></c:numRef></c:xVal>` : "";
    return `<c:ser>${cabeca}<c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr>${preenchimento}<a:ln w="9525">${preenchimento}</a:ln></c:spPr></c:marker>${mais}${xv}<c:yVal><c:numRef><c:f>${X(s.valores)}</c:f></c:numRef></c:yVal><c:smooth val="0"/></c:ser>`;
  }
  if (g.tipo === "linha") return `<c:ser>${cabeca}<c:marker><c:symbol val="none"/></c:marker>${mais}${cat}${val}<c:smooth val="0"/></c:ser>`;
  // ações: só os pontos (sem a linha que os ligaria); a caixa e o fio são do próprio gráfico
  if (g.tipo === "acoes") return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx}<c:spPr><a:ln w="28575"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker>${cat}${val}<c:smooth val="0"/></c:ser>`;
  if (fatias) return `<c:ser>${cabeca}${Array.from({ length: pontos }, (_, k) => `<c:dPt><c:idx val="${k}"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="${semHex(PALETA[k % PALETA.length]!)}"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr></c:dPt>`).join("")}${mais}${cat}${val}</c:ser>`;
  if (g.tipo === "area") return `<c:ser>${cabeca}${mais}${cat}${val}</c:ser>`;
  return `<c:ser>${cabeca}<c:invertIfNegative val="0"/>${mais}${cat}${val}</c:ser>`;
}

const xmlTitulo = (t: string, emPe = false): string => `<c:title><c:tx><c:rich><a:bodyPr${emPe ? ' rot="-5400000" vert="horz"' : ""}/><a:p><a:r><a:t>${X(t)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`;
const tituloDoEixo = (t: string | undefined, pos: string): string => (t ? xmlTitulo(t, pos === "l" || pos === "r") : "");
const eixoCat = (pos: string, titulo?: string): string =>
  `<c:catAx><c:axId val="111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${pos}"/>${tituloDoEixo(titulo, pos)}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="222"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>`;
const eixoVal = (id: number, cruza: number, pos: string, grade = true, lim?: Pick<Grafico, "eixoMin" | "eixoMax">, titulo?: string): string =>
  `<c:valAx><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/>${lim?.eixoMax !== undefined ? `<c:max val="${lim.eixoMax}"/>` : ""}${lim?.eixoMin !== undefined ? `<c:min val="${lim.eixoMin}"/>` : ""}</c:scaling><c:delete val="0"/><c:axPos val="${pos}"/>${grade ? "<c:majorGridlines/>" : ""}${tituloDoEixo(titulo, pos)}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${cruza}"/><c:crosses val="autoZero"/><c:crossBetween val="${grade ? "between" : "midCat"}"/></c:valAx>`;

/** O segundo par de eixos: o de categorias escondido (igual ao primeiro) e o de valores à direita. */
const eixosSecundarios = (lim?: Pick<Grafico, "eixoMin" | "eixoMax">, titulo?: string): string =>
  `${eixoCat("b").replace('"111"', '"333"').replace('<c:crossAx val="222"/>', '<c:crossAx val="444"/>').replace('<c:delete val="0"/>', '<c:delete val="1"/>')}${eixoVal(444, 333, "r", true, lim, titulo).replace("<c:majorGridlines/>", "").replace('<c:crosses val="autoZero"/>', '<c:crosses val="max"/>')}`;

/**
 * XML de um gráfico. Se veio de um arquivo e não depende de partes extras, grava como veio (preserva o estilo do Excel).
 * `dados` são os números de agora: os tipos calculados (histograma, Pareto…) vão com eles escritos.
 */
export function xmlDoGrafico(original: Grafico, dados?: DadosGrafico): string {
  if (voltaComoVeio(original)) return original.xmlOriginal!;
  const marca = marcaDoGrafico(original);
  if (!marca && !original.moderno && original.xmlOriginal && !/\sr:id="(?!u2r\d)/.test(original.xmlOriginal)) return original.xmlOriginal;
  const convertido = dados ? comoClassico(original, dados) : original;
  const g = aceitaRotulos(original.tipo) ? convertido : { ...convertido, rotulos: undefined };
  const series = g.series.map((s, i) => xmlSerie(g, s, i, s.valores ? (dados?.categorias.length ?? 0) : (s.cacheValores?.length ?? 0))).join("");
  const [tCat, tVal] = aceitaTitulos(original.tipo) ? [g.tituloCategorias, g.tituloValores] : [];
  // um grupo por eixo: as séries do segundo vão num grupo igual, ligado ao par de eixos da direita
  const no2 = original.tipo === "pareto" ? g.series.map(() => false) : noSegundoEixo(g);
  const doEixo = (segundo: boolean, tipo?: "coluna" | "linha"): string => g.series.map((s, i) => (no2[i] === segundo && (!tipo || (s.tipoSerie === "linha" ? "linha" : "coluna") === tipo) ? xmlSerie(g, s, i) : "")).join("");
  const segundos = no2.includes(true) ? eixosSecundarios(undefined, g.tituloValores2) : "";
  const porEixo = (grupo: (series: string, eixos: string) => string, tipo?: "coluna" | "linha"): string =>
    [false, true].map((x) => ((ser) => (ser ? grupo(ser, x ? '<c:axId val="333"/><c:axId val="444"/>' : '<c:axId val="111"/><c:axId val="222"/>') : ""))(doEixo(x, tipo))).join("");
  let plot = "";
  let ext = marca ? `<c:extLst><c:ext uri="${URI_GRAFICO}" xmlns:u2="urn:u2-sheet:grafico"><u2:marca dados="${X(marca)}"/></c:ext></c:extLst>` : "";
  switch (g.tipo) {
    case "combinacao": {
      if (original.tipo === "pareto") {
        const [cols, lins] = [doEixo(false, "coluna"), doEixo(false, "linha")];
        // a linha do acumulado tem eixo próprio, à direita, de 0 a 100%
        plot = `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${cols}<c:gapWidth val="10"/><c:axId val="111"/><c:axId val="222"/></c:barChart><c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${lins}<c:marker val="1"/><c:axId val="333"/><c:axId val="444"/></c:lineChart>${eixoCat("b", tCat)}${eixoVal(222, 111, "l", true, g, tVal)}${eixosSecundarios({ eixoMin: 0, eixoMax: 1 }).replace(/formatCode="General" sourceLinked="1"(?![\s\S]*formatCode)/, 'formatCode="0%" sourceLinked="0"')}`;
        break;
      }
      plot = `${porEixo((ser, ax) => `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${ser}<c:gapWidth val="150"/>${ax}</c:barChart>`, "coluna")}${porEixo((ser, ax) => `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${ser}<c:marker val="1"/>${ax}</c:lineChart>`, "linha")}${eixoCat("b", tCat)}${eixoVal(222, 111, "l", true, g, tVal)}${segundos}`;
      break;
    }
    case "cascata":
      // o .xlsx de hoje não tem cascata no formato clássico: vai como colunas, com a nossa marca para voltar como cascata
      plot = `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${series}<c:gapWidth val="50"/><c:axId val="111"/><c:axId val="222"/></c:barChart>${eixoCat("b", tCat)}${eixoVal(222, 111, "l", true, g, tVal)}`;
      // o esquema exige um elemento dentro de <c:ext>: um nosso, num espaço de nomes próprio (o Excel ignora)
      ext = `<c:extLst><c:ext uri="${URI_CASCATA}" xmlns:u2="urn:u2-sheet:grafico"><u2:cascata val="1"/></c:ext></c:extLst>`;
      break;
    case "radar":
      plot = `<c:radarChart><c:radarStyle val="marker"/><c:varyColors val="0"/>${series}<c:axId val="111"/><c:axId val="222"/></c:radarChart>${eixoCat("b", tCat)}${eixoVal(222, 111, "l", true, g, tVal)}`;
      break;
    case "bolhas":
      plot = `<c:bubbleChart><c:varyColors val="0"/>${series}<c:bubbleScale val="100"/><c:showNegBubbles val="0"/><c:axId val="111"/><c:axId val="222"/></c:bubbleChart>${eixoVal(111, 222, "b", false, undefined, tCat)}${eixoVal(222, 111, "l", true, g, tVal)}`;
      break;
    case "coluna":
    case "barra":
      plot = `${porEixo((ser, ax) => `<c:barChart><c:barDir val="${g.tipo === "barra" ? "bar" : "col"}"/><c:grouping val="${g.empilhado ? "stacked" : "clustered"}"/><c:varyColors val="0"/>${ser}<c:gapWidth val="${original.tipo === "histograma" ? 0 : original.tipo === "funil" ? 10 : 150}"/>${g.empilhado ? '<c:overlap val="100"/>' : ""}${ax}</c:barChart>`)}${eixoCat(g.tipo === "barra" ? "l" : "b", tCat)}${eixoVal(222, 111, g.tipo === "barra" ? "b" : "l", true, g, tVal)}${segundos}`;
      break;
    case "linha":
      plot = `${porEixo((ser, ax) => `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${ser}<c:marker val="1"/>${ax}</c:lineChart>`)}${eixoCat("b", tCat)}${eixoVal(222, 111, "l", true, g, tVal)}${segundos}`;
      break;
    case "area":
      plot = `${porEixo((ser, ax) => `<c:areaChart><c:grouping val="${g.empilhado ? "stacked" : "standard"}"/><c:varyColors val="0"/>${ser}${ax}</c:areaChart>`)}${eixoCat("b", tCat)}${eixoVal(222, 111, "l", true, g, tVal)}${segundos}`;
      break;
    case "pizza":
      plot = `<c:pieChart><c:varyColors val="1"/>${series}<c:firstSliceAng val="0"/></c:pieChart>`;
      break;
    case "rosca":
      plot = `<c:doughnutChart><c:varyColors val="1"/>${series}<c:firstSliceAng val="0"/><c:holeSize val="50"/></c:doughnutChart>`;
      break;
    case "acoes":
      // o Excel exige 3 ou 4 séries; com abertura, a caixa entre abertura e fechamento
      plot = `<c:stockChart>${series}<c:hiLowLines/>${g.series.length > 3 ? '<c:upDownBars><c:gapWidth val="100"/><c:upBars/><c:downBars/></c:upDownBars>' : ""}<c:axId val="111"/><c:axId val="222"/></c:stockChart>${eixoCat("b", tCat)}${eixoVal(222, 111, "l", true, g, tVal)}`;
      break;
    case "dispersao":
      plot = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${series}<c:axId val="111"/><c:axId val="222"/></c:scatterChart>${eixoVal(111, 222, "b", false, undefined, tCat)}${eixoVal(222, 111, "l", true, g, tVal)}`;
      break;
  }
  if (g.tabela && aceitaTabela(original.tipo)) plot += '<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/><c:showOutline val="1"/><c:showKeys val="1"/></c:dTable>';
  const titulo = g.titulo ? xmlTitulo(g.titulo) : "";
  const legenda = g.legenda ? `<c:legend><c:legendPos val="${g.legenda}"/><c:overlay val="0"/></c:legend>` : "";
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace ${NS_C}><c:roundedCorners val="0"/><c:chart>${titulo}<c:autoTitleDeleted val="${g.titulo ? 0 : 1}"/><c:plotArea><c:layout/>${plot}</c:plotArea>${legenda}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>${ext}</c:chartSpace>`;
}

/** A figura como veio (corte, efeitos, link), com o nome, o tamanho e a relação de agora. */
function quadroDaImagem(quadro: string, rel: string, props: string, larg: number, alt: number): string {
  return quadro
    .replace('"principal"', `"${rel}"`)
    // o link e as extensões moram dentro do cNvPr: só a abertura muda
    .replace(/<(?:\w+:)?cNvPr\s[^>]*?(\/?)>/, (_, fim: string) => (fim ? props : props.replace("/>", ">")))
    .replace(/(<(?:\w+:)?xfrm[\s>][\s\S]*?<(?:\w+:)?ext\s)[^>]*?(\/?>)/, (_, a: string, fim: string) => `${a}cx="${larg}" cy="${alt}"${fim}`);
}

/** XML do drawing de uma aba. O i-ésimo objeto (gráfico ou imagem) usa o relacionamento rId{i+1}. */
export function xmlDoDesenho(aba: Aba, objetos: Array<Exclude<Flutuante, { tipo: "controle" }>>, formas: string[] = []): string {
  const ancoras = objetos.map((g, i) => {
    const p = posicaoAbsoluta(aba, g);
    const a = ancoraDePosicao(aba, p.x, p.y);
    const e = (n: number): number => Math.max(0, Math.round(n * EMU));
    const props = `<xdr:cNvPr id="${i + 2}" name="${X(g.nome ?? `${g.tipo === "imagem" ? "Imagem" : "Gráfico"} ${i + 1}`)}"${g.alt ? ` descr="${X(g.alt).replace(/\r?\n/g, "&#10;")}"` : ""}${g.oculto ? ' hidden="1"' : ""}/>`;
    const corpo =
      g.tipo === "imagem" && g.quadro
        ? quadroDaImagem(g.quadro, `rId${i + 1}`, props, e(g.largura), e(g.altura))
        : g.tipo === "imagem"
        ? `<xdr:pic><xdr:nvPicPr>${props}<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId${i + 1}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${e(g.largura)}" cy="${e(g.altura)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>`
        : voltaComoVeio(g)
          ? quadroModerno(g, i + 2, props, e(g.largura), e(g.altura))
        : `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>${props}<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId${i + 1}"/></a:graphicData></a:graphic></xdr:graphicFrame>`;
    return `<xdr:oneCellAnchor><xdr:from><xdr:col>${a.c}</xdr:col><xdr:colOff>${e(a.dx)}</xdr:colOff><xdr:row>${a.l}</xdr:row><xdr:rowOff>${e(a.dy)}</xdr:rowOff></xdr:from><xdr:ext cx="${e(g.largura)}" cy="${e(g.altura)}"/>${corpo}<xdr:clientData/></xdr:oneCellAnchor>`;
  });
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${ancoras.join("")}${xmlFormas(formas, objetos.length + 2)}</xdr:wsDr>`;
}

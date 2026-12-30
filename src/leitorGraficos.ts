import { diagramaComoGrupo } from "./formasEditar";
import { lerMarca, URI_GRAFICO } from "./graficosExtras";
import { exigencia, lerModerno, REL_CHARTEX, resolverNomes } from "./graficosModernos";
import type { Guardador } from "./guardar";
import { URI_CASCATA } from "./model";
import { attr, decodificar, els, primeiro } from "./xml";
import { autossuficiente } from "./preservar";
import type { Flutuante, Grafico, Imagem, LinhaDeTendencia, SerieGrafico, TipoGrafico, TipoTendencia } from "./model";

/** Leitura dos gráficos de uma aba: planilha → drawing (âncoras) → chart (tipo, séries, título, legenda). */

const EMU_POR_PX = 9525;

/** Resolve o destino de um relacionamento a partir da pasta do arquivo de origem. */
export function resolverCaminho(origem: string, alvo: string): string {
  if (alvo.startsWith("/")) return alvo.slice(1);
  const partes = origem.split("/").slice(0, -1);
  for (const p of alvo.split("/")) {
    if (p === "..") partes.pop();
    else if (p !== "." && p !== "") partes.push(p);
  }
  return partes.join("/");
}

export function caminhoDasRelacoes(arquivo: string): string {
  const i = arquivo.lastIndexOf("/");
  return `${arquivo.slice(0, i)}/_rels/${arquivo.slice(i + 1)}.rels`;
}

export function relacoes(xml: string | null, origem: string): Map<string, { tipo: string; alvo: string }> {
  const m = new Map<string, { tipo: string; alvo: string }>();
  for (const r of els(xml ?? "", "Relationship")) {
    m.set(attr(r, "Id") ?? "", { tipo: attr(r, "Type") ?? "", alvo: resolverCaminho(origem, attr(r, "Target") ?? "") });
  }
  return m;
}

const num = (e: { attrs: string; miolo: string } | undefined, nome: string): number => Number(primeiro(e?.miolo ?? "", nome)?.miolo ?? 0) || 0;

function cache(miolo: string): string[] {
  const pts: string[] = [];
  for (const pt of els(miolo, "pt")) {
    const idx = Number(attr(pt, "idx") ?? pts.length);
    pts[idx] = decodificar(primeiro(pt.miolo, "v")?.miolo ?? "");
  }
  return Array.from(pts, (v) => v ?? "");
}

function refDe(e: { miolo: string } | undefined): { ref: string | null; cache: string[] } {
  if (!e) return { ref: null, cache: [] };
  const f = primeiro(e.miolo, "f");
  return { ref: f ? decodificar(f.miolo) : null, cache: cache(e.miolo) };
}

function corDaSerie(miolo: string): string | undefined {
  const sp = primeiro(miolo, "spPr");
  const cor = sp ? /<(?:\w+:)?solidFill>\s*<(?:\w+:)?srgbClr val="([0-9a-fA-F]{6})"/.exec(sp.miolo) : null;
  if (cor) return `#${cor[1]}`;
  // só os pontos (dispersão sem linha): a cor está no marcador
  const marcador = primeiro(miolo, "marker");
  return marcador ? corDaSerie(marcador.miolo) : undefined;
}

const TIPOS: ReadonlySet<string> = new Set<TipoGrafico>(["coluna", "barra", "linha", "area", "pizza", "dispersao", "radar", "bolhas", "combinacao", "cascata", "rosca", "acoes", "histograma", "pareto", "caixa", "treemap", "explosao", "funil", "mapa"]);

const TENDENCIAS: Record<string, TipoTendencia> = { linear: "linear", exp: "exponencial", log: "logaritmica", poly: "polinomial", power: "potencia", movingAvg: "media" };
const ligado = (e: { attrs: string; miolo: string } | undefined): boolean => !!e && !["0", "false"].includes(attr(e, "val") ?? "1");
function tendenciaDaSerie(miolo: string): LinhaDeTendencia | undefined {
  const t = primeiro(miolo, "trendline");
  const tipo = TENDENCIAS[attr(primeiro(t?.miolo ?? "", "trendlineType"), "val") ?? (t ? "linear" : "")];
  if (!t || !tipo) return undefined;
  const n = (tag: string): number => Number(attr(primeiro(t.miolo, tag), "val") ?? 2) || 2;
  return { tipo, ...(tipo === "polinomial" ? { grau: n("order") } : tipo === "media" ? { periodos: n("period") } : {}), ...(ligado(primeiro(t.miolo, "dispEq")) ? { equacao: true as const } : {}), ...(ligado(primeiro(t.miolo, "dispRSqr")) ? { r2: true as const } : {}) };
}
/** Há rótulos de dados (valor ou porcentagem) na série ou no grupo todo? Os de um ponto só não contam. */
const temRotulos = (miolo: string): boolean =>
  els(miolo, "dLbls").some((d) => ((geral) => !ligado(primeiro(geral, "delete")) && (ligado(primeiro(geral, "showVal")) || ligado(primeiro(geral, "showPercent"))))(d.miolo.replace(/<(?:\w+:)?dLbl[\s>][\s\S]*?<\/(?:\w+:)?dLbl>/g, "")));
const textoDoTitulo = (e: { miolo: string } | undefined): string => (e ? els(primeiro(e.miolo, "title")?.miolo ?? "", "t").map((t) => decodificar(t.miolo)).join("").trim() : "");

export function lerGrafico(xml: string): Pick<Grafico, "tipo" | "titulo" | "series" | "legenda" | "empilhado" | "eixoMin" | "eixoMax" | "dinamico" | "tituloCategorias" | "tituloValores" | "tituloValores2" | "rotulos" | "tabela"> | null {
  const area = primeiro(xml, "plotArea");
  if (!area) return null;
  const tipos: Array<[string, TipoGrafico]> = [
    ["barChart", "coluna"], ["lineChart", "linha"], ["areaChart", "area"], ["pieChart", "pizza"], ["doughnutChart", "rosca"], ["stockChart", "acoes"], ["scatterChart", "dispersao"], ["radarChart", "radar"], ["bubbleChart", "bolhas"],
  ];
  let tipo: TipoGrafico | null = null;
  let miolo = "";
  for (const [tag, t] of tipos) {
    const e = primeiro(area.miolo, tag);
    if (e) {
      tipo = t;
      miolo = e.miolo;
      break;
    }
  }
  if (!tipo) return null;
  const marca = xml.includes(URI_GRAFICO) ? lerMarca(attr(primeiro(xml, "marca"), "dados") ?? "", TIPOS) : null;
  // colunas e linha no mesmo gráfico: combinação (cada série lembra de qual grupo veio)
  const barras = primeiro(area.miolo, "barChart");
  const linhas = primeiro(area.miolo, "lineChart");
  const combinado = tipo !== "acoes" && !!barras && !!linhas && attr(primeiro(barras.miolo, "barDir"), "val") !== "bar";
  const grupoDe = new Map<string, "coluna" | "linha">();
  if (combinado) {
    for (const s of els(barras!.miolo, "ser")) grupoDe.set(s.miolo, "coluna");
    for (const s of els(linhas!.miolo, "ser")) grupoDe.set(s.miolo, "linha");
    miolo = barras!.miolo + linhas!.miolo;
  }
  if (tipo === "coluna" && attr(primeiro(miolo, "barDir"), "val") === "bar") tipo = "barra";
  if (combinado) tipo = "combinacao";
  else if (tipo === "coluna" && xml.includes(URI_CASCATA)) tipo = "cascata";
  // segundo eixo: outro grupo (de colunas, linhas ou áreas) ligado a um eixo de valores que não é o do primeiro
  const eixos = els(area.miolo, "valAx");
  const id = (e: { miolo: string }): string => attr(primeiro(e.miolo, "axId"), "val") ?? "";
  const comDois = tipo === "coluna" || tipo === "linha" || tipo === "area" || tipo === "combinacao";
  const direito = comDois && eixos.length > 1 ? eixos.find((e) => attr(primeiro(e.miolo, "crosses"), "val") === "max" || attr(primeiro(e.miolo, "axPos"), "val") === "r") : undefined;
  const no2 = new Set<string>();
  if (direito) {
    const grupos = (tipo === "combinacao" ? ["barChart", "lineChart"] : [tipo === "coluna" ? "barChart" : tipo === "linha" ? "lineChart" : "areaChart"]).flatMap((tag) => els(area.miolo, tag).map((e) => ({ tag, e })));
    const segundo = grupos.map(({ e }) => els(e.miolo, "axId").some((x) => attr(x, "val") === id(direito)));
    if (segundo.includes(true) && segundo.includes(false)) {
      const ordem = (s: string): number => Number(attr(primeiro(s, "order"), "val") ?? 0);
      const todas = grupos.flatMap(({ tag, e }, i) => els(e.miolo, "ser").map((s) => {
        if (segundo[i]) no2.add(s.miolo);
        if (tipo === "combinacao") grupoDe.set(s.miolo, tag === "lineChart" ? "linha" : "coluna");
        return s.miolo;
      }));
      miolo = miolo.replace(/<(?:\w+:)?ser[\s>][\s\S]*<\/(?:\w+:)?ser>/, "") + todas.sort((a, b) => ordem(a) - ordem(b)).map((s) => `<c:ser>${s}</c:ser>`).join("");
    }
  }
  const xy = tipo === "dispersao" || tipo === "bolhas";
  const grupo = attr(primeiro(miolo, "grouping"), "val") ?? "";
  const empilhado = /stacked/i.test(grupo);

  const series: SerieGrafico[] = [];
  for (const inteira of els(miolo, "ser")) {
    // rótulos, tendência e barras de erro têm nome, cor e números próprios: fora daqui, não se confundem com os da série
    const s = { ...inteira, miolo: inteira.miolo.replace(/<((?:\w+:)?(?:dLbls|trendline|errBars|dPt))[\s>][\s\S]*?<\/\1>/g, "") };
    const tx = refDe(primeiro(s.miolo, "tx"));
    const valEl = primeiro(s.miolo, xy ? "yVal" : "val");
    const catEl = primeiro(s.miolo, xy ? "xVal" : "cat");
    const val = refDe(valEl);
    const cat = refDe(catEl);
    const nomeFixo = tx.ref ? undefined : (decodificar(primeiro(primeiro(s.miolo, "tx")?.miolo ?? "", "v")?.miolo ?? "") || undefined);
    const serie: SerieGrafico = {
      nome: tx.ref ? tx.cache[0] : nomeFixo,
      nomeRef: tx.ref ?? undefined,
      valores: val.ref ?? "",
      cor: corDaSerie(s.miolo.replace(/<(?:\w+:)?(?:cat|val|xVal|yVal|tx|bubbleSize)[\s>][\s\S]*?<\/(?:\w+:)?(?:cat|val|xVal|yVal|tx|bubbleSize)>/g, "")),
      cacheValores: val.cache.map((v) => (v === "" || Number.isNaN(Number(v)) ? null : Number(v))),
    };
    if (tipo === "bolhas") serie.tamanhos = refDe(primeiro(s.miolo, "bubbleSize")).ref ?? undefined;
    if (combinado) serie.tipoSerie = grupoDe.get(inteira.miolo) ?? "coluna";
    if (no2.has(inteira.miolo)) serie.eixo2 = true;
    const tendencia = tendenciaDaSerie(inteira.miolo);
    if (tendencia) serie.tendencia = tendencia;
    if (xy) serie.x = cat.ref ?? undefined;
    else serie.categorias = cat.ref ?? undefined;
    serie.cacheCategorias = cat.cache;
    if (serie.valores || serie.cacheValores?.length) series.push(serie);
  }

  const antes = xml.slice(0, xml.search(/<(?:\w+:)?plotArea[\s>]/));
  const titulo = primeiro(antes, "title");
  const textoTitulo = titulo ? els(titulo.miolo, "t").map((t) => decodificar(t.miolo)).join("") : "";
  const pos = attr(primeiro(xml, "legendPos"), "val");
  const temLegenda = primeiro(xml, "legend") !== undefined;
  const legenda = !temLegenda ? null : pos === "b" || pos === "t" || pos === "l" ? pos : "r";
  // limites do eixo de valores (o vertical; na barra, o horizontal)
  const eixoV = eixos.find((e) => attr(primeiro(e.miolo, "axPos"), "val") === (tipo === "barra" ? "b" : "l")) ?? eixos.filter((e) => !no2.size || e !== direito).at(-1);
  // na dispersão, o eixo X também é de valores: é o que não é o vertical
  const eixoC = xy ? eixos.find((e) => e !== eixoV) : (primeiro(area.miolo, "catAx") ?? primeiro(area.miolo, "dateAx"));
  const [tCat, tVal, tVal2] = [textoDoTitulo(eixoC), textoDoTitulo(eixoV), textoDoTitulo(no2.size ? direito : undefined)];
  const titulos = { ...(tCat ? { tituloCategorias: tCat } : {}), ...(tVal ? { tituloValores: tVal } : {}), ...(tVal2 ? { tituloValores2: tVal2 } : {}) };
  const escala = primeiro(eixoV?.miolo ?? "", "scaling")?.miolo ?? "";
  const num = (n: string): number | undefined => {
    const v = attr(primeiro(escala, n), "val");
    return v !== null && Number.isFinite(Number(v)) ? Number(v) : undefined;
  };
  return { tipo, titulo: textoTitulo || null, series, legenda, empilhado, eixoMin: num("min"), eixoMax: num("max"), ...titulos, ...(temRotulos(miolo) ? { rotulos: true as const } : {}), ...(primeiro(area.miolo, "dTable") ? { tabela: true as const } : {}), ...marca };
}

const MIMES: Record<string, string> = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", svg: "image/svg+xml", webp: "image/webp", tif: "image/tiff", tiff: "image/tiff", emf: "image/x-emf", wmf: "image/x-wmf" };

type ComFim = Flutuante & { _fim?: { l: number; c: number; dx: number; dy: number } };

/** Lê gráficos e imagens de uma aba. `ler` devolve o texto de um arquivo do zip e `bytes` o conteúdo cru. */
export function lerDesenhosDaAba(caminhoDaAba: string, ler: (p: string) => string | null, bytes: (p: string) => Uint8Array | null, guardador: Guardador): { graficos: Grafico[]; imagens: Imagem[]; formas: string[]; avisos: string[]; diagramas: Array<{ forma: number; refazer: (forma: string) => void }> } {
  const relsAba = relacoes(ler(caminhoDasRelacoes(caminhoDaAba)), caminhoDaAba);
  const graficos: Grafico[] = [];
  const imagens: Imagem[] = [];
  const formas: string[] = [];
  const avisos: string[] = [];
  /** SmartArt: qual forma é, e como guardar o original dela depois de medida. */
  const diagramas: Array<{ forma: number; refazer: (forma: string) => void }> = [];
  for (const rel of relsAba.values()) {
    if (!rel.tipo.endsWith("/drawing")) continue;
    const desenho = ler(rel.alvo);
    if (!desenho) continue;
    const relsDes = relacoes(ler(caminhoDasRelacoes(rel.alvo)), rel.alvo);
    const ancoras = /<(?:\w+:)?(oneCellAnchor|twoCellAnchor|absoluteAnchor)[\s>][\s\S]*?<\/(?:\w+:)?\1>/g;
    for (const m of desenho.matchAll(ancoras)) {
      const a = m[0];
      const tipoAncora = m[1]!;
      const ext = primeiro(a, "ext");
      const de = primeiro(a, "from");
      const ate = primeiro(a, "to");
      const pos = primeiro(a, "pos");
      const posicao =
        tipoAncora === "absoluteAnchor"
          ? { l: 0, c: 0, dx: Number(attr(pos, "x") ?? 0) / EMU_POR_PX, dy: Number(attr(pos, "y") ?? 0) / EMU_POR_PX }
          : { c: num(de, "col"), dx: num(de, "colOff") / EMU_POR_PX, l: num(de, "row"), dy: num(de, "rowOff") / EMU_POR_PX };
      // o tamanho de uma âncora de duas células só se sabe com as larguras da aba (resolvido depois)
      const tamanho = { largura: Number(attr(ext, "cx") ?? 0) / EMU_POR_PX, altura: Number(attr(ext, "cy") ?? 0) / EMU_POR_PX };
      const fim = tipoAncora === "twoCellAnchor" && ate ? { c: num(ate, "col"), dx: num(ate, "colOff") / EMU_POR_PX, l: num(ate, "row"), dy: num(ate, "rowOff") / EMU_POR_PX } : null;
      const completar = <T extends Flutuante>(o: T): T => {
        if (fim) (o as ComFim)._fim = fim;
        return o;
      };

      const antes = desenho.slice(0, m.index);
      const alternativas = (antes.match(/<(?:\w+:)?AlternateContent[\s>]/g)?.length ?? 0) > (antes.match(/<\/(?:\w+:)?AlternateContent>/g)?.length ?? 0);
      // a mesma âncora de novo, para os programas antigos
      if (alternativas && antes.lastIndexOf(":Fallback") > antes.lastIndexOf(":Choice")) continue;
      const guardar = (xml: string): void => {
        const forma = lerForma(guardador.marcar(xml, rel.alvo), /<(?![?!])[^>]*>/.exec(desenho)?.[0] ?? "");
        if (forma) formas.push(forma);
        else if (!/compatExt/.test(xml)) avisos.push("algumas formas");
      };

      const ch = /<(?:\w+:)?chart\s[^>]*?r:id="([^"]+)"/.exec(a);
      if (ch) {
        const alvo = relsDes.get(ch[1]!);
        const moderno = !!alvo && alvo.tipo === REL_CHARTEX;
        const cru = alvo ? ler(alvo.alvo) : null;
        const xmlChart = cru && moderno ? resolverNomes(cru, ler("xl/workbook.xml")) : cru;
        const dados = !xmlChart ? null : moderno ? lerModerno(xmlChart, avisos) : lerGrafico(xmlChart);
        if (!alvo || !xmlChart || !dados) {
          // tipo que o U2 não desenha: volta como veio, com os intervalos no lugar dos nomes internos do Excel
          if (alvo && xmlChart && xmlChart !== cru) guardador.trocar(alvo.alvo, xmlChart);
          if (alvo && xmlChart) guardar(a);
          continue;
        }
        const anexos = guardador.naoCitadas(xmlChart, alvo.alvo);
        const g: Grafico = { ...dados, ...posicao, ...tamanho, ...identidade(a), xmlOriginal: guardador.marcar(xmlChart, alvo.alvo), ...(anexos.length ? { anexos } : {}), ...(moderno ? { moderno: exigencia(a, desenho) } : {}) };
        if (fim || (g.largura > 0 && g.altura > 0)) graficos.push(completar(g));
        continue;
      }
      const blip = /<(?:\w+:)?blip\s[^>]*?r:embed="([^"]+)"/.exec(a);
      const diagrama = lerSmartArt(a, rel.alvo, relsDes, ler, guardador);
      if (diagrama) {
        diagramas.push({ forma: formas.length, refazer: diagrama.guardar });
        formas.push(diagrama.grupo);
        continue;
      }
      // só a figura solta é uma imagem do U2; dentro de grupo, forma, objeto ou tinta, é parte do desenho
      if (!blip || !/^<[^>]*>[\s\S]*?<\/(?:\w+:)?(?:to|from|pos)>\s*(?:<(?:\w+:)?ext\s[^>]*\/>\s*)?<(?:\w+:)?pic[\s>]/.test(a)) {
        guardar(a);
        continue;
      }
      const alvo = relsDes.get(blip[1]!);
      const dados = alvo ? bytes(alvo.alvo) : null;
      if (!alvo || !dados) continue;
      const extensao = alvo.alvo.slice(alvo.alvo.lastIndexOf(".") + 1).toLowerCase();
      const img: Imagem = { tipo: "imagem", mime: MIMES[extensao] ?? "application/octet-stream", dados, nome: undefined, ...identidade(a), ...posicao, ...tamanho, ...figura(a, blip[1]!, desenho, guardador, rel.alvo) };
      if (fim || (img.largura > 0 && img.altura > 0)) imagens.push(completar(img));
    }
  }
  return { graficos, imagens, formas, avisos, diagramas };
}

/** O que a figura tem além da imagem: corte, giro, efeitos, contorno, link, versão em SVG. */
function figura(ancora: string, id: string, desenho: string, g: Guardador, parte: string): Pick<Imagem, "recorte" | "giro" | "quadro"> {
  const pic = /<((?:\w+:)?)pic[\s>][\s\S]*<\/\1pic>/.exec(ancora)?.[0] ?? "";
  if (!/srcRect\s+\w|<(?:\w+:)?(?:effectLst|hlinkClick|hlinkHover|lum|duotone|alphaModFix|clrChange|grayscl|biLevel|ln|scene3d|sp3d|svgBlip|imgProps|custGeom)[\s>]|\s(?:rot|flipH|flipV)="|prst="(?!rect")/.test(pic)) return {};
  const quadro = autossuficiente(g.marcar(pic.replace(`"${id}"`, '"principal"'), parte), (/<(?![?!])[^>]*>/.exec(desenho)?.[0] ?? "") + (/^<[^>]*>/.exec(ancora)?.[0] ?? ""));
  const corte = primeiro(pic, "srcRect");
  const n = (k: string): number => Number(attr(corte, k) ?? 0) / 100_000 || 0;
  const recorte = { l: n("l"), t: n("t"), r: n("r"), b: n("b") };
  const giro = Number(attr(primeiro(pic, "xfrm"), "rot") ?? 0) / 60_000;
  return { ...(quadro ? { quadro } : {}), ...(recorte.l || recorte.t || recorte.r || recorte.b ? { recorte } : {}), ...(giro ? { giro } : {}) };
}

/** Nome, texto alternativo e se está escondido (painel de seleção do Excel). */
function identidade(ancora: string): { nome?: string; alt?: string; oculto?: true } {
  const e = primeiro(ancora, "cNvPr");
  const nome = attr(e, "name");
  const alt = attr(e, "descr");
  return { ...(nome ? { nome } : {}), ...(alt ? { alt } : {}), ...(["1", "true"].includes(attr(e, "hidden") ?? "") ? { oculto: true as const } : {}) };
}

/** O plano de fundo da aba (`<picture r:id>`): a imagem que se repete atrás das células. */
export function lerFundoDaAba(caminhoDaAba: string, xml: string, ler: (p: string) => string | null, bytes: (p: string) => Uint8Array | null): { mime: string; dados: Uint8Array } | null {
  const id = attr(primeiro(xml, "picture"), "id");
  const alvo = id ? relacoes(ler(caminhoDasRelacoes(caminhoDaAba)), caminhoDaAba).get(id)?.alvo : undefined;
  const dados = alvo ? bytes(alvo) : null;
  return alvo && dados ? { mime: MIMES[alvo.slice(alvo.lastIndexOf(".") + 1).toLowerCase()] ?? "application/octet-stream", dados } : null;
}

/** SmartArt: a âncora com um grupo de formas no lugar do diagrama (declarações de namespace incluídas), ou null. */
function lerSmartArt(ancora: string, parte: string, rels: ReturnType<typeof relacoes>, ler: (p: string) => string | null, guardador: Guardador): { grupo: string; guardar: (forma: string) => void } | null {
  const ids = primeiro(ancora, "relIds");
  if (!ids) return null;
  // os dados do diagrama dizem qual é o desenho pronto dele; sem isso, só se for o único da aba
  const caminhoDosDados = rels.get(attr(ids, "r:dm") ?? "")?.alvo;
  const dados = ler(caminhoDosDados ?? "") ?? "";
  const doDesenho = attr(primeiro(dados, "dataModelExt"), "relId");
  const desenhos = [...rels.values()].filter((r) => r.tipo.endsWith("/diagramDrawing"));
  const alvo = (doDesenho ? rels.get(doDesenho) : undefined) ?? (desenhos.length === 1 ? desenhos[0] : undefined);
  const xml = alvo ? ler(alvo.alvo) : null;
  const grupo = xml && diagramaComoGrupo(ancora, guardador.marcar(xml, alvo!.alvo));
  const pronto = grupo ? autossuficiente(grupo, `${XMLNS_DESENHO} ${/<dsp:drawing[^>]*>/.exec(xml)?.[0] ?? ""}`) : null;
  if (!pronto) return null;
  const extra = guardador.rels(parte).find((r) => (doDesenho ? r.id === doDesenho : r.alvo === alvo!.alvo));
  return { grupo: pronto, guardar: (forma) => guardador.original(forma, autossuficiente(ancora, XMLNS_DESENHO) ?? ancora, parte, caminhoDosDados ?? null, extra) };
}
const XMLNS_DESENHO = '<x xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">';

/**
 * Forma, caixa de texto, conector, grupo, segmentação, gráfico que o U2 não desenha…: a âncora inteira, para devolver ao
 * salvar. As ligações dela com outras partes já vêm trocadas por fichas (ver `guardar.ts`).
 */
function lerForma(ancora: string, raiz: string): string | null {
  // sombra de um controle: ele vem do VML
  if (/compatExt/.test(ancora) || /\sr:\w+="(?!u2r\d)[^"]+"/.test(ancora)) return null;
  return autossuficiente(ancora, raiz);
}

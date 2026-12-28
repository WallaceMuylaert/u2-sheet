import { aplicarTint } from "./cores";
import type { Aba } from "./model";
import { posicaoAbsoluta } from "./grafico";
import { attr, decodificar, els, primeiro, type El } from "./xml";

/**
 * Formas, caixas de texto e conectores guardados em `Aba.preservado.formas` (a âncora inteira, como veio do arquivo).
 * Lidos aqui só para aparecer na tela; o XML continua sendo o que vai para o arquivo.
 */

const EMU_POR_PX = 9525;

interface Ponto {
  l: number;
  c: number;
  dx: number;
  dy: number;
}

export interface Paragrafo {
  texto: string;
  negrito: boolean;
  italico: boolean;
  /** Pontos. */
  tamanho: number;
  cor: string;
  alinhamento: "left" | "center" | "right";
}

export interface Sombra {
  cor: string;
  dx: number;
  dy: number;
  desfoque: number;
}

export interface Forma {
  de: Ponto;
  /** twoCellAnchor: o canto de baixo; senão, o tamanho em px. */
  ate: Ponto | null;
  largura: number;
  altura: number;
  /** Geometria do Excel (`prst`): rect, roundRect, ellipse, triangle, rightArrow, line... */
  geometria: string;
  fundo: string | null;
  linha: string | null;
  /** px */
  espessura: number;
  conector: boolean;
  virarH: boolean;
  virarV: boolean;
  /** Graus. */
  rotacao: number;
  paragrafos: Paragrafo[];
  ancoraTexto: "t" | "ctr" | "b";
  /** Posição do XML dela na lista lida (`Aba.preservado.formas`). */
  indice: number;
  caixaDeTexto: boolean;
  /** Pontas de seta no começo e no fim (linhas e conectores). */
  setaInicio: boolean;
  setaFim: boolean;
  /** Parte de um grupo: o lugar dela como fração do retângulo do grupo. Dá para escrever, formatar e excluir; mover, só o grupo. */
  noGrupo?: { x: number; y: number; w: number; h: number } | undefined;
  /** Parte de um grupo: qual das formas do XML ela é (0 = a primeira `sp` ou `cxnSp`, na ordem em que aparecem). */
  parte?: number | undefined;
  /** Sombra (ou brilho, que é uma sombra sem deslocamento), em px. */
  sombra?: Sombra | undefined;
  /** Escondida pelo painel de seleção (num grupo, o grupo todo). */
  oculto?: boolean | undefined;
  nome?: string | undefined;
  alt?: string | undefined;
  /** A moldura de um grupo inteiro (invisível): é ela que se seleciona, move, redimensiona e desagrupa. */
  grupo?: boolean | undefined;
}

export const ehLinha = (f: Pick<Forma, "conector" | "geometria">): boolean => f.conector || f.geometria === "line" || f.geometria.startsWith("straightConnector");

/** Ordem de `Planilha.tema` (a do atributo `theme` das células): claro 1, escuro 1, claro 2, escuro 2, destaques 1 a 6, links. */
const INDICE_TEMA: Record<string, number> = { lt1: 0, bg1: 0, dk1: 1, tx1: 1, lt2: 2, bg2: 2, dk2: 3, tx2: 3, accent1: 4, accent2: 5, accent3: 6, accent4: 7, accent5: 8, accent6: 9, hlink: 10, folHlink: 11 };
const TEMA_PADRAO = ["#FFFFFF", "#000000", "#E7E6E6", "#44546A", "#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47", "#0563C1", "#954F72"];

/** Cor de um elemento que contém `srgbClr`, `schemeClr` ou `sysClr` (com lumMod/lumOff aproximados por tint). */
function corDe(miolo: string | undefined, tema: string[]): string | null {
  if (!miolo) return null;
  const el = primeiro(miolo, "srgbClr") ?? primeiro(miolo, "schemeClr") ?? primeiro(miolo, "sysClr") ?? primeiro(miolo, "prstClr");
  if (!el) return null;
  let hex: string | null = null;
  const val = attr(el, "val") ?? "";
  if (/^[0-9A-Fa-f]{6}$/.test(val)) hex = `#${val.toUpperCase()}`;
  else if (attr(el, "lastClr")) hex = `#${attr(el, "lastClr")!.toUpperCase()}`;
  else if (val in INDICE_TEMA) hex = tema[INDICE_TEMA[val]!] ?? TEMA_PADRAO[INDICE_TEMA[val]!]!;
  else if (val === "black") hex = "#000000";
  else if (val === "white") hex = "#FFFFFF";
  if (!hex) return null;
  const shade = Number(attr(primeiro(el.miolo ?? "", "shade"), "val") ?? 100000) / 100000;
  const tint = Number(attr(primeiro(el.miolo ?? "", "tint"), "val") ?? 100000) / 100000;
  if (shade < 1) return aplicarTint(hex, shade - 1);
  if (tint < 1) return aplicarTint(hex, 1 - tint);
  const mod = Number(attr(primeiro(el.miolo ?? "", "lumMod"), "val") ?? 100000) / 100000;
  const off = Number(attr(primeiro(el.miolo ?? "", "lumOff"), "val") ?? 0) / 100000;
  // lumMod < 1 escurece; lumOff > 0 clareia: a mesma ideia do tint
  if (off > 0) return aplicarTint(hex, off);
  if (mod < 1) return aplicarTint(hex, mod - 1);
  return hex;
}

function ponto(e: El | undefined): Ponto {
  const n = (nome: string): number => Number(primeiro(e?.miolo ?? "", nome)?.miolo ?? 0);
  return { c: n("col"), dx: n("colOff") / EMU_POR_PX, l: n("row"), dy: n("rowOff") / EMU_POR_PX };
}

/** Texto de um parágrafo: trechos, campos e quebras de linha (`br`), na ordem. */
export function textoDoParagrafo(miolo: string): string {
  return [...miolo.matchAll(/<(?:\w+:)?(?:r|fld)[\s>][\s\S]*?<\/(?:\w+:)?(?:r|fld)>|<(?:\w+:)?br[\s/>]/g)].map((m) => (/^<(?:\w+:)?br/.test(m[0]) ? "\n" : decodificar(primeiro(m[0], "t")?.miolo ?? ""))).join("");
}

function lerTexto(sp: string, tema: string[], corPadrao: string): { paragrafos: Paragrafo[]; ancora: Forma["ancoraTexto"] } {
  const corpo = primeiro(sp, "txBody");
  if (!corpo?.miolo) return { paragrafos: [], ancora: "t" };
  const a = attr(primeiro(corpo.miolo, "bodyPr"), "anchor");
  const paragrafos = els(corpo.miolo, "p").map((p): Paragrafo => {
    const pPr = primeiro(p.miolo ?? "", "pPr");
    const algn = attr(pPr, "algn");
    // trechos comuns (r) e campos (fld: texto ligado a uma célula, número de página...) na ordem em que aparecem
    const runs = [...(p.miolo ?? "").matchAll(/<(?:\w+:)?(?:r|fld)[\s>][\s\S]*?<\/(?:\w+:)?(?:r|fld)>/g)].map((m) => ({ miolo: m[0] }));
    const rPr = primeiro(runs[0]?.miolo ?? p.miolo ?? "", "rPr") ?? primeiro(p.miolo ?? "", "endParaRPr");
    const sz = Number(attr(rPr, "sz") ?? 1100) / 100;
    return {
      texto: textoDoParagrafo(p.miolo),
      negrito: attr(rPr, "b") === "1",
      italico: attr(rPr, "i") === "1",
      tamanho: Number.isFinite(sz) && sz > 0 ? sz : 11,
      cor: corDe(primeiro(rPr?.miolo ?? "", "solidFill")?.miolo, tema) ?? corPadrao,
      alinhamento: algn === "ctr" ? "center" : algn === "r" ? "right" : "left",
    };
  });
  return { paragrafos, ancora: a === "ctr" ? "ctr" : a === "b" ? "b" : "t" };
}

/** O que a forma tem (cor, contorno, texto…), lido do miolo de `sp` ou `cxnSp`. Posição e tamanho ficam de fora. */
type Visual = Omit<Forma, "de" | "ate" | "largura" | "altura" | "indice" | "noGrupo" | "parte">;

/** Sombra externa (`outerShdw`) ou brilho (`glow`). Reflexo, borda suave, sombra interna e 3D não são desenhados. */
function sombraDe(spPr: string, tema: string[]): Sombra | undefined {
  const efeitos = primeiro(spPr, "effectLst")?.miolo ?? "";
  const externa = primeiro(efeitos, "outerShdw");
  const e = externa ?? primeiro(efeitos, "glow");
  const cor = corDe(e?.miolo, tema);
  if (!e || !cor) return undefined;
  const alfa = Number(attr(primeiro(e.miolo ?? "", "alpha"), "val") ?? 100000) / 100000;
  const n = (nome: string): number => Number(attr(e, nome) ?? 0);
  const angulo = (n("dir") / 60000) * (Math.PI / 180);
  const dist = n("dist") / EMU_POR_PX;
  const [r, g, b] = [1, 3, 5].map((i) => parseInt(cor.slice(i, i + 2), 16));
  return { cor: `rgba(${r},${g},${b},${alfa})`, dx: Math.cos(angulo) * dist, dy: Math.sin(angulo) * dist, desfoque: (externa ? n("blurRad") : n("rad")) / EMU_POR_PX };
}

/** Quanto a sombra passa do retângulo da forma, em px. */
export const alcanceDaSombra = (f: Pick<Forma, "sombra">): number => (f.sombra ? Math.max(Math.abs(f.sombra.dx), Math.abs(f.sombra.dy)) + f.sombra.desfoque : 0);
function visualDoSp(sp: string, conector: boolean, tema: string[]): Visual {
  const spPr = primeiro(sp, "spPr")?.miolo ?? "";
  const estilo = primeiro(sp, "style")?.miolo ?? "";
  const xfrm = primeiro(spPr, "xfrm");
  const caixaDeTexto = attr(primeiro(sp, "cNvSpPr"), "txBox") === "1";
  const geometria = attr(primeiro(spPr, "prstGeom"), "prst") ?? (primeiro(spPr, "custGeom") ? "rect" : "rect");
  // o preenchimento da forma, sem confundir com o do contorno nem com o que o Excel guarda escondido nas extensões
  const soForma = spPr.replace(/<(?:\w+:)?(ln|extLst)[\s>][\s\S]*?<\/(?:\w+:)?\1>/g, "");
  const semFundo = !!primeiro(soForma, "noFill");
  const fundoProprio = corDe((primeiro(soForma, "solidFill") ?? primeiro(soForma, "gradFill"))?.miolo, tema);
  const fundoTema = corDe(primeiro(estilo, "fillRef")?.miolo, tema);
  const ln = primeiro(spPr, "ln");
  const semLinha = !!primeiro(ln?.miolo ?? "", "noFill");
  const linhaPropria = corDe(primeiro(ln?.miolo ?? "", "solidFill")?.miolo, tema);
  const linhaTema = corDe(primeiro(estilo, "lnRef")?.miolo, tema);
  const corFonteTema = corDe(primeiro(estilo, "fontRef")?.miolo, tema);
  const ponta = (nome: string): boolean => (attr(primeiro(ln?.miolo ?? "", nome), "type") ?? "none") !== "none";
  const w = Number(attr(ln, "w") ?? 12700) / EMU_POR_PX;
  const texto = lerTexto(sp, tema, corFonteTema ?? (caixaDeTexto ? "#000000" : "#FFFFFF"));
  return {
    geometria,
    fundo: conector || semFundo ? null : (fundoProprio ?? (caixaDeTexto ? "#FFFFFF" : fundoTema)),
    linha: semLinha ? null : (linhaPropria ?? (caixaDeTexto && !ln ? null : linhaTema)),
    espessura: Math.max(1, w),
    conector,
    virarH: attr(xfrm, "flipH") === "1",
    virarV: attr(xfrm, "flipV") === "1",
    rotacao: Number(attr(xfrm, "rot") ?? 0) / 60000,
    paragrafos: texto.paragrafos,
    ancoraTexto: texto.ancora,
    caixaDeTexto,
    setaInicio: ponta("headEnd"),
    setaFim: ponta("tailEnd"),
    sombra: sombraDe(spPr, tema),
  };
}

/** Retângulo em EMU: x, y, largura, altura. */
type Caixa = [number, number, number, number];
const caixaDoXfrm = (xfrm: El | undefined, filhos = false): Caixa | null => {
  const off = primeiro(xfrm?.miolo ?? "", filhos ? "chOff" : "off");
  const ext = primeiro(xfrm?.miolo ?? "", filhos ? "chExt" : "ext");
  if (!off || !ext) return null;
  return [Number(attr(off, "x") ?? 0), Number(attr(off, "y") ?? 0), Number(attr(ext, "cx") ?? 0), Number(attr(ext, "cy") ?? 0)];
};
const xfrmDoGrupo = (miolo: string): El | undefined => primeiro(primeiro(miolo, "grpSpPr")?.miolo ?? "", "xfrm");

/** Os elementos de primeiro nível de um trecho de XML (aguenta grupos dentro de grupos). */
function filhosDiretos(xml: string): Array<{ nome: string; miolo: string }> {
  const saida: Array<{ nome: string; miolo: string }> = [];
  let nivel = 0;
  let fimAbre = 0;
  let nome = "";
  for (const m of xml.matchAll(/<(\/?)(?:\w+:)?(\w+)(?:\s[^>]*?)?(\/?)>/g)) {
    const fecha = m[1] === "/";
    const sozinho = m[3] === "/";
    if (!fecha && nivel === 0) {
      fimAbre = m.index! + m[0].length;
      nome = m[2]!;
      if (sozinho) {
        saida.push({ nome, miolo: "" });
        continue;
      }
    }
    if (sozinho) continue;
    nivel += fecha ? -1 : 1;
    if (fecha && nivel === 0) saida.push({ nome, miolo: xml.slice(fimAbre, m.index!) });
  }
  return saida;
}

/** Leva as coordenadas dos filhos de um grupo (chOff/chExt) para as de fora (off/ext). */
function mapaDoGrupo(xfrm: El | undefined): ((c: Caixa) => Caixa) | null {
  const fora = caixaDoXfrm(xfrm);
  if (!fora) return null;
  const dentro = caixaDoXfrm(xfrm, true) ?? fora;
  const sx = dentro[2] ? fora[2] / dentro[2] : 1;
  const sy = dentro[3] ? fora[3] / dentro[3] : 1;
  return (c) => [fora[0] + (c[0] - dentro[0]) * sx, fora[1] + (c[1] - dentro[1]) * sy, c[2] * sx, c[3] * sy];
}

/** A abertura de cada forma ou conector. */
export const ABRE_FORMA = /<(?:\w+:)?(?:sp|cxnSp)[\s>]/g;

/** As formas de um grupo (e dos grupos dentro dele), cada uma com a caixa dela nas coordenadas do grupo de cima. */
function formasDoGrupo(miolo: string, mapa: (c: Caixa) => Caixa, tema: string[], saida: Array<{ v: Visual; caixa: Caixa; parte: number }>, conta = { n: 0 }): void {
  for (const f of filhosDiretos(miolo)) {
    if (f.nome === "grpSp") {
      const m = mapaDoGrupo(xfrmDoGrupo(f.miolo));
      if (m) formasDoGrupo(f.miolo, (c) => mapa(m(c)), tema, saida, conta);
      else conta.n += f.miolo.match(ABRE_FORMA)?.length ?? 0;
    } else if (f.nome === "sp" || f.nome === "cxnSp") {
      const c = caixaDoXfrm(primeiro(primeiro(f.miolo, "spPr")?.miolo ?? "", "xfrm"));
      if (c) saida.push({ v: visualDoSp(f.miolo, f.nome === "cxnSp", tema), caixa: mapa(c), parte: conta.n });
      conta.n++;
    }
  }
}

export function lerFormas(xmls: string[], tema: string[]): Forma[] {
  const saida: Forma[] = [];
  for (const [indice, xml] of xmls.entries()) {
    const ancora = /^\s*<(?:\w+:)?(twoCellAnchor|oneCellAnchor|absoluteAnchor)/.exec(xml)?.[1];
    if (!ancora) continue;
    const de = ancora === "absoluteAnchor" ? { l: 0, c: 0, dx: Number(attr(primeiro(xml, "pos"), "x") ?? 0) / EMU_POR_PX, dy: Number(attr(primeiro(xml, "pos"), "y") ?? 0) / EMU_POR_PX } : ponto(primeiro(xml, "from"));
    const ate = ancora === "twoCellAnchor" ? ponto(primeiro(xml, "to")) : null;
    const ext = primeiro(xml, "ext");
    const id = primeiro(xml, "cNvPr");
    const lugar = { de, ate, largura: Number(attr(ext, "cx") ?? 0) / EMU_POR_PX, altura: Number(attr(ext, "cy") ?? 0) / EMU_POR_PX, indice, nome: attr(id, "name") ?? undefined, alt: attr(id, "descr") || undefined, ...(["1", "true"].includes(attr(id, "hidden") ?? "") ? { oculto: true } : {}) };
    // grupo: cada forma de dentro aparece no lugar dela, como fração do retângulo do grupo; o XML fica como veio
    const grupo = filhosDiretos(filhosDiretos(xml)[0]?.miolo ?? "").find((f) => f.nome === "grpSp");
    if (grupo) {
      const xfrm = xfrmDoGrupo(grupo.miolo);
      const topo = caixaDoXfrm(xfrm);
      const mapa = mapaDoGrupo(xfrm);
      if (!topo || !mapa) continue;
      const partes: Array<{ v: Visual; caixa: Caixa; parte: number }> = [];
      formasDoGrupo(grupo.miolo, mapa, tema, partes);
      const fr = (v: number, i: 0 | 1): number => (topo[i + 2] ? (v - topo[i]) / topo[i + 2]! : 0);
      for (const { v, parte, caixa: [x, y, w, h] } of partes)
        saida.push({ ...lugar, ...v, parte, noGrupo: { x: fr(x, 0), y: fr(y, 1), w: topo[2] ? w / topo[2] : 0, h: topo[3] ? h / topo[3] : 0 } });
      // depois das partes: por cima na hora de clicar
      saida.push({
        ...lugar, geometria: "rect", fundo: null, linha: null, espessura: 1, conector: false, virarH: false, virarV: false, rotacao: 0,
        paragrafos: [], ancoraTexto: "ctr", caixaDeTexto: false, setaInicio: false, setaFim: false, grupo: true,
      });
      continue;
    }
    const conector = !!primeiro(xml, "cxnSp");
    const sp = primeiro(xml, conector ? "cxnSp" : "sp");
    // imagens dentro de formas ficam de fora: só formas simples, conectores e grupos deles
    if (!sp?.miolo) continue;
    saida.push({ ...lugar, ...visualDoSp(sp.miolo, conector, tema) });
  }
  return saida;
}

/** Retângulo da forma em px absolutos da planilha (sem rolagem). */
export function retanguloDaForma(aba: Aba, f: Forma): { x: number; y: number; w: number; h: number } {
  const a = posicaoAbsoluta(aba, f.de);
  const b = f.ate ? posicaoAbsoluta(aba, f.ate) : null;
  const r = b ? { x: a.x, y: a.y, w: Math.max(0, b.x - a.x), h: Math.max(0, b.y - a.y) } : { x: a.x, y: a.y, w: f.largura, h: f.altura };
  const g = f.noGrupo;
  return g ? { x: r.x + g.x * r.w, y: r.y + g.y * r.h, w: g.w * r.w, h: g.h * r.h } : r;
}

function poligono(ctx: CanvasRenderingContext2D, x: number, y: number, pontos: Array<[number, number]>): void {
  pontos.forEach(([px, py], i) => (i ? ctx.lineTo(x + px, y + py) : ctx.moveTo(x + px, y + py)));
  ctx.closePath();
}

/** Ponta de seta em (x, y), vinda de (dx, dy). */
function pontaDeSeta(ctx: CanvasRenderingContext2D, x: number, y: number, dx: number, dy: number, espessura: number): void {
  const a = Math.atan2(y - dy, x - dx);
  const t = 4 + espessura * 3;
  ctx.beginPath();
  ctx.moveTo(x, y);
  ctx.lineTo(x - t * Math.cos(a - 0.42), y - t * Math.sin(a - 0.42));
  ctx.lineTo(x - t * Math.cos(a + 0.42), y - t * Math.sin(a + 0.42));
  ctx.closePath();
  ctx.fill();
}

function caminho(ctx: CanvasRenderingContext2D, g: string, x: number, y: number, w: number, h: number): void {
  ctx.beginPath();
  switch (g) {
    case "ellipse":
    case "flowChartConnector":
      ctx.ellipse(x + w / 2, y + h / 2, w / 2, h / 2, 0, 0, Math.PI * 2);
      break;
    case "roundRect":
    case "flowChartAlternateProcess": {
      const r = Math.min(w, h) * 0.16667;
      ctx.roundRect(x, y, w, h, r);
      break;
    }
    case "triangle":
      ctx.moveTo(x + w / 2, y);
      ctx.lineTo(x + w, y + h);
      ctx.lineTo(x, y + h);
      ctx.closePath();
      break;
    case "rtTriangle":
      ctx.moveTo(x, y);
      ctx.lineTo(x + w, y + h);
      ctx.lineTo(x, y + h);
      ctx.closePath();
      break;
    case "diamond":
    case "flowChartDecision":
      ctx.moveTo(x + w / 2, y);
      ctx.lineTo(x + w, y + h / 2);
      ctx.lineTo(x + w / 2, y + h);
      ctx.lineTo(x, y + h / 2);
      ctx.closePath();
      break;
    case "rightArrow":
    case "leftArrow": {
      const ponta = Math.min(w, h) * 0.5;
      const t = h * 0.25;
      ctx.moveTo(x, y + t);
      ctx.lineTo(x + w - ponta, y + t);
      ctx.lineTo(x + w - ponta, y);
      ctx.lineTo(x + w, y + h / 2);
      ctx.lineTo(x + w - ponta, y + h);
      ctx.lineTo(x + w - ponta, y + h - t);
      ctx.lineTo(x, y + h - t);
      ctx.closePath();
      break;
    }
    case "upArrow":
    case "downArrow": {
      const ponta = Math.min(w, h) * 0.5;
      const t = w * 0.25;
      ctx.moveTo(x + t, y + h);
      ctx.lineTo(x + t, y + ponta);
      ctx.lineTo(x, y + ponta);
      ctx.lineTo(x + w / 2, y);
      ctx.lineTo(x + w, y + ponta);
      ctx.lineTo(x + w - t, y + ponta);
      ctx.lineTo(x + w - t, y + h);
      ctx.closePath();
      break;
    }
    case "leftRightArrow": {
      const ponta = Math.min(Math.min(w, h) * 0.5, w / 2);
      poligono(ctx, x, y, [[0, h / 2], [ponta, 0], [ponta, h * 0.25], [w - ponta, h * 0.25], [w - ponta, 0], [w, h / 2], [w - ponta, h], [w - ponta, h * 0.75], [ponta, h * 0.75], [ponta, h]]);
      break;
    }
    case "parallelogram": {
      const d = Math.min(w, h) * 0.25;
      poligono(ctx, x, y, [[d, 0], [w, 0], [w - d, h], [0, h]]);
      break;
    }
    case "hexagon": {
      const d = Math.min(w, h) * 0.25;
      poligono(ctx, x, y, [[d, 0], [w - d, 0], [w, h / 2], [w - d, h], [d, h], [0, h / 2]]);
      break;
    }
    case "homePlate": {
      const d = Math.min(w, h) * 0.5;
      poligono(ctx, x, y, [[0, 0], [w - d, 0], [w, h / 2], [w - d, h], [0, h]]);
      break;
    }
    case "plus": {
      const d = Math.min(w, h) * 0.25;
      poligono(ctx, x, y, [[d, 0], [w - d, 0], [w - d, d], [w, d], [w, h - d], [w - d, h - d], [w - d, h], [d, h], [d, h - d], [0, h - d], [0, d], [d, d]]);
      break;
    }
    case "star5": {
      // a estrela de 5 pontas ocupa a caixa toda: as pontas de baixo encostam na base
      const pts: Array<[number, number]> = [];
      const base = 1 + Math.cos(Math.PI / 5);
      const lado = 2 * Math.sin((2 * Math.PI) / 5);
      for (let i = 0; i < 10; i++) {
        const a = -Math.PI / 2 + (i * Math.PI) / 5;
        const r = i % 2 ? 0.381966 : 1;
        pts.push([(0.5 + (Math.cos(a) * r) / lado) * w, ((1 + Math.sin(a) * r) / base) * h]);
      }
      poligono(ctx, x, y, pts);
      break;
    }
    case "wedgeRectCallout":
      // balão: a ponta sai embaixo, à esquerda, para fora da caixa
      poligono(ctx, x, y, [[0, 0], [w, 0], [w, h], [w * 0.41667, h], [w * 0.29167, h * 1.125], [w * 0.16667, h], [0, h]]);
      break;
    default:
      ctx.rect(x, y, w, h);
  }
}

/** Desenha a forma no retângulo dado (px de tela, já com a rolagem). */
export function desenharForma(ctx: CanvasRenderingContext2D, f: Forma, r: { x: number; y: number; w: number; h: number }, fonte: string): void {
  if (f.grupo || (r.w <= 0 && r.h <= 0)) return; // a moldura do grupo não aparece: as partes já foram desenhadas
  ctx.save();
  if (f.sombra) {
    // a sombra do canvas não segue a escala da tela (zoom, telas de alta densidade): vai já multiplicada
    const m = ctx.getTransform();
    const k = Math.hypot(m.a, m.b);
    ctx.shadowColor = f.sombra.cor;
    ctx.shadowOffsetX = f.sombra.dx * k;
    ctx.shadowOffsetY = f.sombra.dy * k;
    ctx.shadowBlur = f.sombra.desfoque * k;
  }
  ctx.translate(r.x + r.w / 2, r.y + r.h / 2);
  if (f.rotacao) ctx.rotate((f.rotacao * Math.PI) / 180);
  // setas que apontam para a esquerda ou para baixo são a mesma figura espelhada
  const espelhoH = f.virarH !== (f.geometria === "leftArrow");
  const espelhoV = f.virarV !== (f.geometria === "downArrow");
  ctx.scale(espelhoH ? -1 : 1, espelhoV ? -1 : 1);
  const x = -r.w / 2;
  const y = -r.h / 2;
  if (ehLinha(f)) {
    ctx.strokeStyle = ctx.fillStyle = f.linha ?? "#4472C4";
    ctx.lineWidth = f.espessura;
    ctx.beginPath();
    ctx.moveTo(x, y);
    ctx.lineTo(x + r.w, y + r.h);
    ctx.stroke();
    if (f.setaInicio) pontaDeSeta(ctx, x, y, x + r.w, y + r.h, f.espessura);
    if (f.setaFim) pontaDeSeta(ctx, x + r.w, y + r.h, x, y, f.espessura);
    ctx.restore();
    return;
  }
  caminho(ctx, f.geometria, x, y, r.w, r.h);
  if (f.fundo) {
    ctx.fillStyle = f.fundo;
    ctx.fill();
    ctx.shadowColor = "transparent"; // o contorno não faz outra sombra por cima do preenchimento
  }
  if (f.linha) {
    ctx.strokeStyle = f.linha;
    ctx.lineWidth = f.espessura;
    ctx.stroke();
  }
  ctx.restore();
  if (!f.paragrafos.some((p) => p.texto)) return;
  // texto: sem rotação nem espelho, com quebra de linha simples dentro da forma
  ctx.save();
  ctx.beginPath();
  ctx.rect(r.x, r.y, r.w, r.h);
  ctx.clip();
  const margem = 7;
  const larguraUtil = Math.max(1, r.w - 2 * margem);
  const linhas: Array<{ p: Paragrafo; t: string; alt: number }> = [];
  for (const p of f.paragrafos) {
    ctx.font = `${p.italico ? "italic " : ""}${p.negrito ? "bold " : ""}${(p.tamanho * 96) / 72}px ${fonte}`;
    const alt = ((p.tamanho * 96) / 72) * 1.2;
    for (const trecho of p.texto.split("\n")) {
      let atual = "";
      for (const palavra of trecho.split(/(\s+)/)) {
        const tentativa = atual + palavra;
        if (atual && ctx.measureText(tentativa).width > larguraUtil) {
          linhas.push({ p, t: atual.trimEnd(), alt });
          atual = palavra.trimStart();
        } else atual = tentativa;
      }
      linhas.push({ p, t: atual, alt });
    }
  }
  const total = linhas.reduce((s, l) => s + l.alt, 0);
  let topo = f.ancoraTexto === "ctr" ? r.y + (r.h - total) / 2 : f.ancoraTexto === "b" ? r.y + r.h - margem / 2 - total : r.y + margem / 2;
  ctx.textBaseline = "top";
  for (const l of linhas) {
    ctx.font = `${l.p.italico ? "italic " : ""}${l.p.negrito ? "bold " : ""}${(l.p.tamanho * 96) / 72}px ${fonte}`;
    ctx.fillStyle = l.p.cor;
    ctx.textAlign = l.p.alinhamento;
    const tx = l.p.alinhamento === "center" ? r.x + r.w / 2 : l.p.alinhamento === "right" ? r.x + r.w - margem : r.x + margem;
    ctx.fillText(l.t, tx, topo + l.alt * 0.1);
    topo += l.alt;
  }
  ctx.restore();
}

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
}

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
      texto: runs.map((r) => decodificar(primeiro(r.miolo ?? "", "t")?.miolo ?? "")).join(""),
      negrito: attr(rPr, "b") === "1",
      italico: attr(rPr, "i") === "1",
      tamanho: Number.isFinite(sz) && sz > 0 ? sz : 11,
      cor: corDe(primeiro(rPr?.miolo ?? "", "solidFill")?.miolo, tema) ?? corPadrao,
      alinhamento: algn === "ctr" ? "center" : algn === "r" ? "right" : "left",
    };
  });
  return { paragrafos, ancora: a === "ctr" ? "ctr" : a === "b" ? "b" : "t" };
}

export function lerFormas(xmls: string[], tema: string[]): Forma[] {
  const saida: Forma[] = [];
  for (const xml of xmls) {
    const ancora = /^\s*<(?:\w+:)?(twoCellAnchor|oneCellAnchor|absoluteAnchor)/.exec(xml)?.[1];
    if (!ancora) continue;
    const de = ancora === "absoluteAnchor" ? { l: 0, c: 0, dx: Number(attr(primeiro(xml, "pos"), "x") ?? 0) / EMU_POR_PX, dy: Number(attr(primeiro(xml, "pos"), "y") ?? 0) / EMU_POR_PX } : ponto(primeiro(xml, "from"));
    const ate = ancora === "twoCellAnchor" ? ponto(primeiro(xml, "to")) : null;
    const ext = primeiro(xml, "ext");
    const conector = !!primeiro(xml, "cxnSp");
    const sp = primeiro(xml, conector ? "cxnSp" : "sp");
    // grupos e imagens dentro de formas ficam de fora: só formas simples e conectores
    if (!sp?.miolo || primeiro(xml, "grpSp")) continue;
    const spPr = primeiro(sp.miolo, "spPr")?.miolo ?? "";
    const estilo = primeiro(sp.miolo, "style")?.miolo ?? "";
    const xfrm = primeiro(spPr, "xfrm");
    const caixaDeTexto = attr(primeiro(sp.miolo, "cNvSpPr"), "txBox") === "1";
    const geometria = attr(primeiro(spPr, "prstGeom"), "prst") ?? (primeiro(spPr, "custGeom") ? "rect" : "rect");
    const semFundo = !!primeiro(spPr, "noFill") && !primeiro(spPr.replace(/<(?:\w+:)?ln[\s>][\s\S]*?<\/(?:\w+:)?ln>/g, ""), "solidFill");
    const fundoProprio = corDe(primeiro(spPr.replace(/<(?:\w+:)?ln[\s>][\s\S]*?<\/(?:\w+:)?ln>/g, ""), "solidFill")?.miolo, tema);
    const fundoTema = corDe(primeiro(estilo, "fillRef")?.miolo, tema);
    const ln = primeiro(spPr, "ln");
    const semLinha = !!primeiro(ln?.miolo ?? "", "noFill");
    const linhaPropria = corDe(primeiro(ln?.miolo ?? "", "solidFill")?.miolo, tema);
    const linhaTema = corDe(primeiro(estilo, "lnRef")?.miolo, tema);
    const corFonteTema = corDe(primeiro(estilo, "fontRef")?.miolo, tema);
    const w = Number(attr(ln, "w") ?? 12700) / EMU_POR_PX;
    const texto = lerTexto(sp.miolo, tema, corFonteTema ?? (caixaDeTexto ? "#000000" : "#FFFFFF"));
    saida.push({
      de,
      ate,
      largura: Number(attr(ext, "cx") ?? 0) / EMU_POR_PX,
      altura: Number(attr(ext, "cy") ?? 0) / EMU_POR_PX,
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
    });
  }
  return saida;
}

/** Retângulo da forma em px absolutos da planilha (sem rolagem). */
export function retanguloDaForma(aba: Aba, f: Forma): { x: number; y: number; w: number; h: number } {
  const a = posicaoAbsoluta(aba, f.de);
  if (!f.ate) return { x: a.x, y: a.y, w: f.largura, h: f.altura };
  const b = posicaoAbsoluta(aba, f.ate);
  return { x: a.x, y: a.y, w: Math.max(0, b.x - a.x), h: Math.max(0, b.y - a.y) };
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
      const ponta = Math.min(w * 0.5, h);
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
      const ponta = Math.min(h * 0.5, w);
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
    default:
      ctx.rect(x, y, w, h);
  }
}

/** Desenha a forma no retângulo dado (px de tela, já com a rolagem). */
export function desenharForma(ctx: CanvasRenderingContext2D, f: Forma, r: { x: number; y: number; w: number; h: number }, fonte: string): void {
  if (r.w <= 0 && r.h <= 0) return;
  ctx.save();
  ctx.translate(r.x + r.w / 2, r.y + r.h / 2);
  if (f.rotacao) ctx.rotate((f.rotacao * Math.PI) / 180);
  // setas que apontam para a esquerda ou para baixo são a mesma figura espelhada
  const espelhoH = f.virarH !== (f.geometria === "leftArrow");
  const espelhoV = f.virarV !== (f.geometria === "downArrow");
  ctx.scale(espelhoH ? -1 : 1, espelhoV ? -1 : 1);
  const x = -r.w / 2;
  const y = -r.h / 2;
  if (f.conector || f.geometria === "line" || f.geometria.startsWith("straightConnector")) {
    ctx.strokeStyle = f.linha ?? "#4472C4";
    ctx.lineWidth = f.espessura;
    ctx.beginPath();
    ctx.moveTo(x, y);
    ctx.lineTo(x + r.w, y + r.h);
    ctx.stroke();
    ctx.restore();
    return;
  }
  caminho(ctx, f.geometria, x, y, r.w, r.h);
  if (f.fundo) {
    ctx.fillStyle = f.fundo;
    ctx.fill();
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
    let atual = "";
    for (const palavra of p.texto.split(/(\s+)/)) {
      const tentativa = atual + palavra;
      if (atual && ctx.measureText(tentativa).width > larguraUtil) {
        linhas.push({ p, t: atual.trimEnd(), alt });
        atual = palavra.trimStart();
      } else atual = tentativa;
    }
    linhas.push({ p, t: atual, alt });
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

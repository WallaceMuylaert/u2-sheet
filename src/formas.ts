import { aplicarTint } from "./cores";
import { desenharEquacao, lerOmml, temEquacao, type No } from "./equacao";
import { deforma, desenharDeformado } from "./wordart";
import { segmentacaoDaForma } from "./guardar";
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

export type Ponto2 = [number, number];

/** Um caminho de forma livre (`custGeom`): os pontos vão de 0 a 1 na largura e na altura da forma. */
export interface Tracado {
  passos: Array<{ c: "M" | "L" | "C" | "Q" | "Z"; p: Ponto2[] }>;
  preenche: boolean;
  contorna: boolean;
}

export interface Paragrafo {
  texto: string;
  negrito: boolean;
  italico: boolean;
  /** Pontos. */
  tamanho: number;
  cor: string;
  alinhamento: "left" | "center" | "right";
  fonte?: string | undefined;
  /** WordArt: letra vazada, em degradê, com contorno (px) e com sombra. */
  vazado?: boolean | undefined;
  degrade?: string[] | undefined;
  contorno?: { cor: string; espessura: number } | undefined;
  sombra?: Sombra | undefined;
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
  /** Forma livre (desenho à mão, formas editadas): o caminho dela. */
  tracado?: Tracado[] | undefined;
  /** WordArt: por onde o texto passa (`prstTxWarp`). */
  deformacao?: string | undefined;
  equacao?: { no: No; tamanho: number; cor: string } | undefined;
  /** 0 a 1; o marcador de texto é transparente. */
  opacidadeLinha?: number | undefined;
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
  /** Figura que preenche a forma: a ficha dela em `Guardado.relacoes`. */
  imagem?: string | undefined;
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
  const corpo = primeiro(sp.replace(/<(?:\w+:)?m\s[^>]*>\s*<(?:\w+:)?oMath[\s\S]*?<\/(?:\w+:)?oMath(?:Para)?>\s*<\/(?:\w+:)?m>/g, ""), "txBody");
  if (!corpo?.miolo) return { paragrafos: [], ancora: "t" };
  const a = attr(primeiro(corpo.miolo, "bodyPr"), "anchor");
  const paragrafos = els(corpo.miolo, "p").map((p): Paragrafo => {
    const pPr = primeiro(p.miolo ?? "", "pPr");
    const algn = attr(pPr, "algn");
    // trechos comuns (r) e campos (fld: texto ligado a uma célula, número de página...) na ordem em que aparecem
    const runs = [...(p.miolo ?? "").matchAll(/<(?:\w+:)?(?:r|fld)[\s>][\s\S]*?<\/(?:\w+:)?(?:r|fld)>/g)].map((m) => ({ miolo: m[0] }));
    const rPr = primeiro(runs[0]?.miolo ?? p.miolo ?? "", "rPr") ?? primeiro(p.miolo ?? "", "endParaRPr");
    const sz = Number(attr(rPr, "sz") ?? 1100) / 100;
    const ln = primeiro(rPr?.miolo ?? "", "ln");
    const semLn = (rPr?.miolo ?? "").replace(/<(?:\w+:)?ln[\s>][\s\S]*?<\/(?:\w+:)?ln>/, "");
    const corLn = corDe(primeiro(ln?.miolo ?? "", "solidFill")?.miolo, tema);
    const paradas = els(primeiro(semLn, "gradFill")?.miolo ?? "", "gs").map((g) => corDe(g.miolo, tema)).filter((c) => c !== null);
    const fonte = attr(primeiro(semLn, "latin"), "typeface");
    const sombra = sombraDe(semLn, tema);
    return {
      texto: textoDoParagrafo(p.miolo),
      negrito: attr(rPr, "b") === "1",
      italico: attr(rPr, "i") === "1",
      tamanho: Number.isFinite(sz) && sz > 0 ? sz : 11,
      cor: corDe(primeiro(semLn, "solidFill")?.miolo, tema) ?? corPadrao,
      alinhamento: algn === "ctr" ? "center" : algn === "r" ? "right" : "left",
      ...(fonte && !fonte.startsWith("+") ? { fonte } : {}),
      ...(primeiro(semLn.replace(/<(?:\w+:)?effectLst[\s\S]*/, ""), "noFill") ? { vazado: true } : {}),
      ...(paradas.length > 1 ? { degrade: paradas } : {}),
      ...(corLn ? { contorno: { cor: corLn, espessura: Math.max(0.5, Number(attr(ln, "w") ?? 9525) / EMU_POR_PX) } } : {}),
      ...(sombra ? { sombra } : {}),
    };
  });
  return { paragrafos, ancora: a === "ctr" ? "ctr" : a === "b" ? "b" : "t" };
}

/** O que a forma tem (cor, contorno, texto…), lido do miolo de `sp` ou `cxnSp`. Posição e tamanho ficam de fora. */
type Visual = Omit<Forma, "de" | "ate" | "largura" | "altura" | "indice" | "noGrupo" | "parte">;

const caixaSimples = { geometria: "rect", fundo: null, linha: null, espessura: 1, conector: false, virarH: false, virarV: false, rotacao: 0, paragrafos: [], ancoraTexto: "ctr" as const, caixaDeTexto: false, setaInicio: false, setaFim: false };
const figuraDe = (xml: string): string | undefined => /<(?:\w+:)?blip\s[^>]*?r:embed="(u2r\d+)"/.exec(xml)?.[1];
/** Uma figura dentro de um grupo, ou a que fica no lugar de um objeto que o U2 não desenha. */
function visualDaFigura(pic: string): Visual | null {
  const imagem = figuraDe(pic);
  return imagem ? { ...caixaSimples, rotacao: Number(attr(primeiro(pic, "xfrm"), "rot") ?? 0) / 60000, imagem } : null;
}
/** A segmentação do arquivo aparece como um quadro com o nome dela: para filtrar, o U2 usa o filtro ou o painel dele. */
const visualDaSegmentacao = (nome: string): Visual => ({
  ...caixaSimples, fundo: "#FFFFFF", linha: "#A5A5A5", ancoraTexto: "t",
  paragrafos: [{ texto: nome, negrito: true, italico: false, tamanho: 11, cor: "#404040", alinhamento: "left" }],
});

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

/** O caminho de uma forma livre. Os pontos podem ser números ou nomes de guias (`gdLst`), que são contas simples. */
function lerTracado(spPr: string): Tracado[] | undefined {
  const geo = primeiro(spPr, "custGeom")?.miolo;
  if (!geo) return undefined;
  const xfrm = caixaDoXfrm(primeiro(spPr, "xfrm")) ?? [0, 0, 1, 1];
  const [W, H] = [xfrm[2] || 1, xfrm[3] || 1];
  const guias = new Map<string, number>([["w", W], ["h", H], ["l", 0], ["t", 0], ["r", W], ["b", H], ["hc", W / 2], ["vc", H / 2], ["wd2", W / 2], ["hd2", H / 2], ["wd4", W / 4], ["hd4", H / 4], ["ss", Math.min(W, H)], ["ls", Math.max(W, H)],
    ["cd2", 10800000], ["cd4", 5400000], ["cd8", 2700000], ["3cd4", 16200000]]);
  const n = (t: string | null | undefined): number => (t && guias.has(t) ? guias.get(t)! : Number(t) || 0);
  const RAD = Math.PI / 10800000;
  for (const g of els(`${primeiro(geo, "avLst")?.miolo ?? ""}${primeiro(geo, "gdLst")?.miolo ?? ""}`, "gd")) {
    const [op, ...a] = (attr(g, "fmla") ?? "").trim().split(/\s+/);
    const [x, y, z] = [n(a[0]), n(a[1]), n(a[2])];
    const v = { val: x, "*/": z ? (x * y) / z : 0, "+-": x + y - z, "+/": z ? (x + y) / z : 0, "?:": x > 0 ? y : z, abs: Math.abs(x), sqrt: Math.sqrt(Math.max(0, x)), min: Math.min(x, y), max: Math.max(x, y), pin: Math.min(Math.max(y, x), z), mod: Math.hypot(x, y, z), sin: x * Math.sin(y * RAD), cos: x * Math.cos(y * RAD), tan: x * Math.tan(y * RAD), at2: Math.atan2(y, x) / RAD }[op ?? ""];
    guias.set(attr(g, "name") ?? "", v ?? 0);
  }
  const saida = els(primeiro(geo, "pathLst")?.miolo ?? "", "path").map((p): Tracado => {
    const [w, h] = [Number(attr(p, "w")) || W, Number(attr(p, "h")) || H];
    const passos: Tracado["passos"] = [];
    let atual: Ponto2 = [0, 0];
    for (const m of p.miolo.matchAll(/<(?:\w+:)?(moveTo|lnTo|cubicBezTo|quadBezTo|arcTo|close)(\s[^>]*?)?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?\1>)/g)) {
      const pts = els(m[3] ?? "", "pt").map((q): Ponto2 => [n(attr(q, "x")) / w, n(attr(q, "y")) / h]);
      if (m[1] === "close") passos.push({ c: "Z", p: [] });
      else if (m[1] === "arcTo") {
        // arco de elipse que começa no ponto atual: vira pedaços de Bézier
        const e = { attrs: m[2] ?? "", miolo: "" };
        const [rx, ry, ini, giro] = [n(attr(e, "wR")) / w, n(attr(e, "hR")) / h, n(attr(e, "stAng")) * RAD, n(attr(e, "swAng")) * RAD];
        const [cx, cy] = [atual[0] - rx * Math.cos(ini), atual[1] - ry * Math.sin(ini)];
        const partes = Math.max(1, Math.ceil(Math.abs(giro) / (Math.PI / 2)));
        const passo = giro / partes;
        const k = (4 / 3) * Math.tan(passo / 4);
        for (let i = 0; i < partes; i++) {
          const [a, b] = [ini + i * passo, ini + (i + 1) * passo];
          const [ca, sa, cb, sb] = [Math.cos(a), Math.sin(a), Math.cos(b), Math.sin(b)];
          passos.push({ c: "C", p: [[cx + rx * (ca - k * sa), cy + ry * (sa + k * ca)], [cx + rx * (cb + k * sb), cy + ry * (sb - k * cb)], [cx + rx * cb, cy + ry * sb]] });
        }
      } else {
        const c = ({ moveTo: "M", lnTo: "L", cubicBezTo: "C", quadBezTo: "Q" } as const)[m[1] as "moveTo"];
        if (pts.length >= { M: 1, L: 1, C: 3, Q: 2 }[c]) passos.push({ c, p: pts });
      }
      atual = passos.at(-1)?.p.at(-1) ?? atual;
    }
    return { passos, preenche: attr(p, "fill") !== "none", contorna: !["0", "false"].includes(attr(p, "stroke") ?? "1") };
  }).filter((p) => p.passos.length);
  return saida.length ? saida : undefined;
}

/** Pontos do caminho, em frações da forma: para saber se o clique acertou o risco. */
export function pontosDoTracado(ts: Tracado[]): Ponto2[][] {
  return ts.map((t) => {
    const r: Ponto2[] = [];
    let a: Ponto2 = [0, 0];
    for (const { c, p } of t.passos) {
      if (c === "C" || c === "Q") {
        for (let i = 1; i <= 6; i++) {
          const k = i / 6;
          const f = (d: 0 | 1): number => (c === "C" ? (1 - k) ** 3 * a[d] + 3 * (1 - k) ** 2 * k * p[0]![d] + 3 * (1 - k) * k * k * p[1]![d] + k ** 3 * p[2]![d] : (1 - k) ** 2 * a[d] + 2 * (1 - k) * k * p[0]![d] + k * k * p[1]![d]);
          r.push([f(0), f(1)]);
        }
      } else if (c === "Z") {
        if (r[0]) r.push(r[0]);
      } else r.push(p[0]!);
      a = r.at(-1) ?? a;
    }
    return r;
  });
}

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
  const tracado = lerTracado(spPr);
  const imagem = figuraDe(primeiro(spPr, "blipFill")?.miolo ?? "");
  const alfa = Number(attr(primeiro(primeiro(ln?.miolo ?? "", "solidFill")?.miolo ?? "", "alpha"), "val") ?? 100000) / 100000;
  const deformacao = attr(primeiro(primeiro(primeiro(sp, "txBody")?.miolo ?? "", "bodyPr")?.miolo ?? "", "prstTxWarp"), "prst") ?? undefined;
  const eq = temEquacao(sp) ? lerOmml(sp) : null;
  const texto = lerTexto(sp, tema, corFonteTema ?? (caixaDeTexto ? "#000000" : "#FFFFFF"));
  return {
    geometria,
    ...(tracado ? { tracado } : {}),
    ...(imagem ? { imagem } : {}),
    ...(deforma(deformacao) ? { deformacao } : {}),
    ...(eq ? { equacao: { no: eq.no, tamanho: eq.tamanho, cor: eq.cor ?? corFonteTema ?? "#000000" } } : {}),
    ...(alfa < 1 ? { opacidadeLinha: alfa } : {}),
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
function formasDoGrupo(miolo: string, mapa: (c: Caixa) => Caixa, tema: string[], saida: Array<{ v: Visual; caixa: Caixa; parte?: number }>, conta = { n: 0 }): void {
  for (const f of filhosDiretos(miolo)) {
    if (f.nome === "grpSp") {
      const m = mapaDoGrupo(xfrmDoGrupo(f.miolo));
      if (m) formasDoGrupo(f.miolo, (c) => mapa(m(c)), tema, saida, conta);
      else conta.n += f.miolo.match(ABRE_FORMA)?.length ?? 0;
    } else if (f.nome === "sp" || f.nome === "cxnSp") {
      const c = caixaDoXfrm(primeiro(primeiro(f.miolo, "spPr")?.miolo ?? "", "xfrm"));
      if (c) saida.push({ v: visualDoSp(f.miolo, f.nome === "cxnSp", tema), caixa: mapa(c), parte: conta.n });
      conta.n++;
    } else if (f.nome === "pic") {
      const v = visualDaFigura(f.miolo);
      const c = caixaDoXfrm(primeiro(primeiro(f.miolo, "spPr")?.miolo ?? "", "xfrm"));
      if (v && c) saida.push({ v, caixa: mapa(c) });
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
      const partes: Array<{ v: Visual; caixa: Caixa; parte?: number }> = [];
      formasDoGrupo(grupo.miolo, mapa, tema, partes);
      const fr = (v: number, i: 0 | 1): number => (topo[i + 2] ? (v - topo[i]) / topo[i + 2]! : 0);
      for (const { v, parte, caixa: [x, y, w, h] } of partes)
        saida.push({ ...lugar, ...v, ...(parte !== undefined ? { parte } : {}), noGrupo: { x: fr(x, 0), y: fr(y, 1), w: topo[2] ? w / topo[2] : 0, h: topo[3] ? h / topo[3] : 0 } });
      // depois das partes: por cima na hora de clicar
      saida.push({
        ...lugar, geometria: "rect", fundo: null, linha: null, espessura: 1, conector: false, virarH: false, virarV: false, rotacao: 0,
        paragrafos: [], ancoraTexto: "ctr", caixaDeTexto: false, setaInicio: false, setaFim: false, grupo: true,
      });
      continue;
    }
    const conector = !!primeiro(xml, "cxnSp");
    const sp = primeiro(xml, conector ? "cxnSp" : "sp");
    const segmentacao = segmentacaoDaForma(xml);
    const outro = segmentacao ? visualDaSegmentacao(decodificar(attr(id, "name") ?? segmentacao)) : !sp?.miolo ? visualDaFigura(primeiro(xml, "pic")?.miolo ?? "") : null;
    if (outro) {
      saida.push({ ...lugar, ...outro });
      continue;
    }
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

const letraDe = (p: Paragrafo, fonte: string): string => `${p.italico ? "italic " : ""}${p.negrito ? "bold " : ""}${(p.tamanho * 96) / 72}px ${p.fonte ? `"${p.fonte.replace(/["\\]/g, "")}", ` : ""}${fonte}`;

function porSombra(ctx: CanvasRenderingContext2D, s: Sombra): void {
  // a sombra do canvas não segue a escala da tela (zoom, telas de alta densidade): vai já multiplicada
  const m = ctx.getTransform();
  const k = Math.hypot(m.a, m.b);
  ctx.shadowColor = s.cor;
  ctx.shadowOffsetX = s.dx * k;
  ctx.shadowOffsetY = s.dy * k;
  ctx.shadowBlur = s.desfoque * k;
}

/** Uma linha de WordArt: sombra, preenchimento (cor, degradê ou nada) e contorno por cima. (x, y): na linha de base. */
function escreverLetra(ctx: CanvasRenderingContext2D, p: Paragrafo, t: string, x: number, y: number, px: number): void {
  ctx.save();
  if (p.sombra) porSombra(ctx, p.sombra);
  if (!p.vazado) {
    if (p.degrade) {
      const g = ctx.createLinearGradient(0, y - px * 0.75, 0, y + px * 0.1);
      p.degrade.forEach((c, i) => g.addColorStop(i / (p.degrade!.length - 1), c));
      ctx.fillStyle = g;
    } else ctx.fillStyle = p.cor;
    ctx.fillText(t, x, y);
    ctx.shadowColor = "transparent";
  }
  if (p.contorno) {
    ctx.strokeStyle = p.contorno.cor;
    ctx.lineWidth = p.contorno.espessura;
    ctx.lineJoin = "round";
    ctx.strokeText(t, x, y);
  }
  ctx.restore();
}

/** O texto começa por uma letra de escrita da direita para a esquerda (árabe, hebraico…)? */
export const daDireita = (t: string): boolean => /^[^\p{L}]*[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc]/u.test(t);

/** Desenha a forma no retângulo dado (px de tela, já com a rolagem). `figura`: a imagem de uma ficha, quando já estiver pronta. */
export function desenharForma(ctx: CanvasRenderingContext2D, f: Forma, r: { x: number; y: number; w: number; h: number }, fonte: string, figura?: (ficha: string) => CanvasImageSource | null): void {
  if (f.grupo || (r.w <= 0 && r.h <= 0)) return; // a moldura do grupo não aparece: as partes já foram desenhadas
  ctx.save();
  if (f.sombra) porSombra(ctx, f.sombra);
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
  if (f.tracado) {
    ctx.lineCap = ctx.lineJoin = "round";
    if (f.opacidadeLinha !== undefined) ctx.globalAlpha = f.opacidadeLinha;
    for (const t of f.tracado) {
      ctx.beginPath();
      for (const { c, p } of t.passos) {
        const q = p.map(([a, b]) => [x + a * r.w, y + b * r.h] as Ponto2);
        if (c === "M") ctx.moveTo(...q[0]!);
        else if (c === "L") ctx.lineTo(...q[0]!);
        else if (c === "C") ctx.bezierCurveTo(...q[0]!, ...q[1]!, ...q[2]!);
        else if (c === "Q") ctx.quadraticCurveTo(...q[0]!, ...q[1]!);
        else ctx.closePath();
      }
      if (f.fundo && t.preenche) {
        ctx.fillStyle = f.fundo;
        ctx.fill();
      }
      if (f.linha && t.contorna) {
        ctx.strokeStyle = f.linha;
        ctx.lineWidth = f.espessura;
        ctx.stroke();
      }
    }
  } else caminho(ctx, f.geometria, x, y, r.w, r.h);
  if (f.fundo && !f.tracado) {
    ctx.fillStyle = f.fundo;
    ctx.fill();
    ctx.shadowColor = "transparent"; // o contorno não faz outra sombra por cima do preenchimento
  }
  const pronta = f.imagem && figura?.(f.imagem);
  if (pronta) {
    ctx.save();
    if (!f.tracado) ctx.clip();
    ctx.drawImage(pronta, x, y, r.w, r.h);
    ctx.restore();
    if (!f.tracado) caminho(ctx, f.geometria, x, y, r.w, r.h);
  }
  if (f.linha && !f.tracado) {
    ctx.strokeStyle = f.linha;
    ctx.lineWidth = f.espessura;
    ctx.stroke();
  }
  ctx.restore();
  if (f.equacao) return desenharEquacao(ctx, f.equacao.no, (f.equacao.tamanho * 96) / 72, f.equacao.cor, { x: r.x + 4, y: r.y + 2, w: Math.max(1, r.w - 8), h: Math.max(1, r.h - 4) });
  if (!f.paragrafos.some((p) => p.texto)) return;
  if (f.deformacao) {
    const p = f.paragrafos.find((q) => q.texto)!;
    const px = (p.tamanho * 96) / 72;
    desenharDeformado(ctx, f.deformacao, f.paragrafos.flatMap((q) => q.texto.split("\n")), letraDe(p, fonte), px, r, (c, t, tx, ty) => {
      c.textAlign = "center";
      c.textBaseline = "alphabetic";
      escreverLetra(c, p, t, tx, ty, px);
    });
    return;
  }
  // texto: sem rotação nem espelho, com quebra de linha simples dentro da forma
  const enfeitado = f.paragrafos.some((p) => p.contorno || p.vazado || p.degrade || p.sombra);
  ctx.save();
  ctx.beginPath();
  // o WordArt não é cortado na caixa: o contorno e a sombra passam dela
  if (enfeitado) ctx.rect(r.x - 40, r.y - 40, r.w + 80, r.h + 80);
  else ctx.rect(r.x, r.y, r.w, r.h);
  ctx.clip();
  const margem = 7;
  const larguraUtil = Math.max(1, r.w - 2 * margem);
  const linhas: Array<{ p: Paragrafo; t: string; alt: number }> = [];
  for (const p of f.paragrafos) {
    ctx.font = letraDe(p, fonte);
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
    ctx.font = letraDe(l.p, fonte);
    ctx.textAlign = l.p.alinhamento;
    const tx = l.p.alinhamento === "center" ? r.x + r.w / 2 : l.p.alinhamento === "right" ? r.x + r.w - margem : r.x + margem;
    const px = (l.p.tamanho * 96) / 72;
    if (enfeitado) {
      ctx.textBaseline = "alphabetic";
      escreverLetra(ctx, l.p, l.t, tx, topo + px * 0.95, px);
    } else {
      ctx.fillStyle = l.p.cor;
      ctx.fillText(l.t, tx, topo + l.alt * 0.1);
    }
    topo += l.alt;
  }
  ctx.restore();
}

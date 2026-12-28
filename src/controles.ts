import { deslocarReferencias } from "./formulas";
import type { Aba, Controle, EspecieDeControle } from "./model";
import { ancoraDePosicao, posicaoAbsoluta } from "./grafico";
import { attr, decodificar, els, primeiro } from "./xml";

/**
 * Controles de formulário sobre a planilha: botão (roda uma macro), controle giratório e barra de rolagem
 * (mudam o número da célula ligada). No .xlsx ficam no desenho VML da aba, junto com as notas.
 */

const escaparXml = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

/** O Excel só aceita números inteiros de 0 a 30000 nos controles. */
export const MAX_CONTROLE = 30_000;

const NOMES: Record<EspecieDeControle, string> = { botao: "Button", giro: "Spin", rolagem: "Scroll" };
const TAMANHOS: Record<EspecieDeControle, [number, number]> = { botao: [128, 34], giro: [24, 44], rolagem: [180, 20] };

export function controleNovo(especie: EspecieDeControle, l: number, c: number): Controle {
  const [largura, altura] = TAMANHOS[especie];
  return { tipo: "controle", especie, l, c, dx: 0, dy: 0, largura, altura, valor: 0, min: 0, max: 100, passo: 1, pagina: 10, ...(especie === "botao" ? { texto: "Botão" } : {}) };
}

export const deitada = (c: Pick<Controle, "largura" | "altura">): boolean => c.largura >= c.altura;
export const naFaixa = (c: Controle, n: number): number => Math.max(c.min, Math.min(c.max, Math.round(n)));

/** Endereço da célula ligada ("$B$2", "B2" ou "'Minha aba'!$B$2"); null se não é uma célula só. */
export function celulaLigada(ref: string | undefined): { aba: string | null; l: number; c: number } | null {
  const m = /^(?:'((?:[^']|'')+)'!|([^'!]+)!)?\$?([A-Z]{1,3})\$?(\d{1,7})$/i.exec((ref ?? "").trim());
  if (!m) return null;
  let c = 0;
  for (const x of m[3]!.toUpperCase()) c = c * 26 + x.charCodeAt(0) - 64;
  const l = Number(m[4]);
  if (c > 16384 || l < 1 || l > 1_048_576) return null;
  return { aba: m[1]?.replace(/''/g, "'") ?? m[2] ?? null, l: l - 1, c: c - 1 };
}

export type ParteDoControle = "corpo" | "menos" | "mais" | "paginaMenos" | "paginaMais" | "cursor";
type Ret = { x: number; y: number; w: number; h: number };

/** As partes da barra de rolagem: tamanho das setas e onde está o cursor. */
export function geometriaDaBarra(c: Controle, r: Ret, valor: number): { deitada: boolean; seta: number; inicio: number; cursor: number; curso: number } {
  const d = deitada(c);
  const total = d ? r.w : r.h;
  const seta = Math.min(d ? r.h : r.w, total / 3);
  const trilho = total - 2 * seta;
  const cursor = Math.max(8, Math.min(trilho, (trilho * Math.max(1, c.pagina)) / Math.max(1, c.max - c.min + c.pagina)));
  const curso = Math.max(0, trilho - cursor);
  return { deitada: d, seta, cursor, curso, inicio: seta + (c.max > c.min ? (curso * (naFaixa(c, valor) - c.min)) / (c.max - c.min) : 0) };
}

/** A parte sob o ponto (px, py), nas mesmas contas de `r`. */
export function parteDoControle(c: Controle, r: Ret, px: number, py: number, valor: number): ParteDoControle {
  if (c.especie === "botao") return "corpo";
  // giratório: em cima aumenta, embaixo diminui
  if (c.especie === "giro") return py < r.y + r.h / 2 ? "mais" : "menos";
  const g = geometriaDaBarra(c, r, valor);
  const p = g.deitada ? px - r.x : py - r.y;
  const total = g.deitada ? r.w : r.h;
  if (p < g.seta) return "menos";
  if (p > total - g.seta) return "mais";
  return p < g.inicio ? "paginaMenos" : p > g.inicio + g.cursor ? "paginaMais" : "cursor";
}

export function valorAoClicar(c: Controle, parte: ParteDoControle, valor: number): number {
  const anda = parte === "mais" ? c.passo : parte === "menos" ? -c.passo : parte === "paginaMais" ? c.pagina : parte === "paginaMenos" ? -c.pagina : 0;
  return naFaixa(c, valor + anda);
}

export function desenharControle(ctx: CanvasRenderingContext2D, c: Controle, r: Ret, valor: number, apertado: ParteDoControle | null, fonte: string): void {
  const face = "#F0F0F0";
  const peca = (x: number, y: number, w: number, h: number, baixo: boolean): void => {
    ctx.fillStyle = baixo ? "#D0D0D0" : face;
    ctx.fillRect(x, y, w, h);
    ctx.strokeStyle = "#8A8A8A";
    ctx.lineWidth = 1;
    ctx.strokeRect(x + 0.5, y + 0.5, Math.max(0, w - 1), Math.max(0, h - 1));
  };
  const seta = (x: number, y: number, w: number, h: number, para: "cima" | "baixo" | "esq" | "dir"): void => {
    const [cx, cy, t] = [x + w / 2, y + h / 2, Math.max(2, Math.min(w, h) * 0.24)];
    const [dx, dy] = para === "cima" ? [0, -1] : para === "baixo" ? [0, 1] : para === "esq" ? [-1, 0] : [1, 0];
    ctx.fillStyle = "#303030";
    ctx.beginPath();
    ctx.moveTo(cx + dx * t, cy + dy * t);
    ctx.lineTo(cx - dx * t * 0.6 + dy * t, cy - dy * t * 0.6 + dx * t);
    ctx.lineTo(cx - dx * t * 0.6 - dy * t, cy - dy * t * 0.6 - dx * t);
    ctx.fill();
  };
  ctx.save();
  if (c.especie === "botao") {
    peca(r.x, r.y, r.w, r.h, apertado !== null);
    ctx.fillStyle = "#000000";
    ctx.font = `14.67px ${fonte}`;
    ctx.textAlign = "center";
    ctx.textBaseline = "middle";
    ctx.beginPath();
    ctx.rect(r.x + 2, r.y + 2, r.w - 4, r.h - 4);
    ctx.clip();
    const linhas = (c.texto ?? "").split("\n");
    linhas.forEach((t, i) => ctx.fillText(t, r.x + r.w / 2, r.y + r.h / 2 + (i - (linhas.length - 1) / 2) * 18));
  } else if (c.especie === "giro") {
    peca(r.x, r.y, r.w, r.h / 2, apertado === "mais");
    peca(r.x, r.y + r.h / 2, r.w, r.h / 2, apertado === "menos");
    seta(r.x, r.y, r.w, r.h / 2, "cima");
    seta(r.x, r.y + r.h / 2, r.w, r.h / 2, "baixo");
  } else {
    const g = geometriaDaBarra(c, r, valor);
    ctx.fillStyle = "#DADADA";
    ctx.fillRect(r.x, r.y, r.w, r.h);
    if (g.deitada) {
      peca(r.x, r.y, g.seta, r.h, apertado === "menos");
      peca(r.x + r.w - g.seta, r.y, g.seta, r.h, apertado === "mais");
      seta(r.x, r.y, g.seta, r.h, "esq");
      seta(r.x + r.w - g.seta, r.y, g.seta, r.h, "dir");
      peca(r.x + g.inicio, r.y, g.cursor, r.h, apertado === "cursor");
    } else {
      peca(r.x, r.y, r.w, g.seta, apertado === "menos");
      peca(r.x, r.y + r.h - g.seta, r.w, g.seta, apertado === "mais");
      seta(r.x, r.y, r.w, g.seta, "cima");
      seta(r.x, r.y + r.h - g.seta, r.w, g.seta, "baixo");
      peca(r.x, r.y + g.inicio, r.w, g.cursor, apertado === "cursor");
    }
  }
  ctx.restore();
}

// ---------------------------------------------------------------- .xlsx (VML)

const TIPO_VML = '<v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" o:connecttype="rect"/><o:lock v:ext="edit" shapetype="t"/></v:shapetype>';

/** As formas VML dos controles; `primeiro`: número da primeira forma (as notas vêm antes). */
export function vmlDosControles(aba: Aba, idAba: number, primeiroNumero: number): string {
  if (!aba.controles?.length) return "";
  return TIPO_VML + aba.controles.map((c, i) => {
    const p = posicaoAbsoluta(aba, c);
    const fim = ancoraDePosicao(aba, p.x + c.largura, p.y + c.altura);
    const ancora = [c.c, c.dx, c.l, c.dy, fim.c, fim.dx, fim.l, fim.dy].map(Math.round).join(", ");
    const n = primeiroNumero + i;
    const id = `_x0000_s${idAba * 1024 + n}`;
    const pt = (x: number): string => `${Math.round(x * 75) / 100}pt`;
    const estilo = `position:absolute;margin-left:${pt(p.x)};margin-top:${pt(p.y)};width:${pt(c.largura)};height:${pt(c.altura)};z-index:${n}${c.oculto ? ";visibility:hidden" : ""}`;
    const nome = `${c.nome ? ` o:spid="${id}"` : ""}`;
    const idForma = c.nome ? escaparXml(c.nome).replace(/ /g, "_x0020_") : id;
    const alt = c.alt ? ` alt="${escaparXml(c.alt)}"` : "";
    const macro = c.macro ? `<x:FmlaMacro>${escaparXml(c.macro.includes("!") ? c.macro : `[0]!${c.macro}`)}</x:FmlaMacro>` : "";
    if (c.especie === "botao") {
      const linhas = (c.texto ?? "").split("\n").map((t) => `<div style="text-align:center"><font face="Calibri" size="220" color="#000000">${escaparXml(t)}</font></div>`).join("");
      return `<v:shape id="${idForma}"${nome}${alt} type="#_x0000_t201" style="${estilo};mso-wrap-style:tight" o:button="t" fillcolor="buttonFace [67]" strokecolor="windowText [64]" o:insetmode="auto"><v:fill color2="buttonFace [67]" o:detectmouseclick="t"/><o:lock v:ext="edit" rotation="t"/><v:textbox style="mso-direction-alt:auto" o:singleclick="f">${linhas}</v:textbox><x:ClientData ObjectType="Button"><x:Anchor>${ancora}</x:Anchor><x:PrintObject>False</x:PrintObject><x:AutoFill>False</x:AutoFill>${macro}<x:TextHAlign>Center</x:TextHAlign><x:TextVAlign>Center</x:TextVAlign></x:ClientData></v:shape>`;
    }
    const link = c.celula ? `<x:FmlaLink>${escaparXml(c.celula)}</x:FmlaLink>` : "";
    return `<v:shape id="${idForma}"${nome}${alt} type="#_x0000_t201" style="${estilo}" stroked="f" strokecolor="windowText [64]" o:insetmode="auto"><v:path o:connecttype="none"/><x:ClientData ObjectType="${NOMES[c.especie]}"><x:Anchor>${ancora}</x:Anchor><x:PrintObject>False</x:PrintObject>${macro}<x:Val>${naFaixa(c, c.valor)}</x:Val><x:Min>${c.min}</x:Min><x:Max>${c.max}</x:Max><x:Inc>${c.passo}</x:Inc><x:Page>${c.pagina}</x:Page>${link}<x:Dx>16</x:Dx>${c.especie === "rolagem" && deitada(c) ? "<x:Horiz/>" : ""}</x:ClientData></v:shape>`;
  }).join("");
}

/** Lê os botões, giratórios e barras de rolagem do VML da aba. */
export function lerControles(vml: string, aba: Aba): Controle[] {
  const lidos: Controle[] = [];
  for (const m of vml.matchAll(/<v:shape\s([^>]*)>([\s\S]*?)<\/v:shape>/g)) {
    const dados = primeiro(m[2]!, "ClientData");
    const especie = (Object.keys(NOMES) as EspecieDeControle[]).find((e) => NOMES[e] === attr(dados, "ObjectType"));
    if (!dados || !especie) continue;
    const campo = (nome: string): string | null => {
      const e = primeiro(dados.miolo, nome);
      return e ? decodificar(e.miolo).trim() : null;
    };
    const n = (campo("Anchor") ?? "").split(",").map(Number);
    if (n.length !== 8 || !n.every((x) => Number.isFinite(x) && x >= 0)) continue;
    const [c1, dx1, l1, dy1, c2, dx2, l2, dy2] = n as [number, number, number, number, number, number, number, number];
    if (c2 >= 16384 || l2 >= 1_048_576) continue;
    const a = posicaoAbsoluta(aba, { l: l1, c: c1, dx: dx1, dy: dy1 });
    const b = posicaoAbsoluta(aba, { l: l2, c: c2, dx: dx2, dy: dy2 });
    const num = (nome: string, padrao: number, min = 0): number => {
      const t = campo(nome);
      const x = t === null || t === "" ? padrao : Number(t);
      return Number.isFinite(x) ? Math.max(min, Math.min(MAX_CONTROLE, Math.round(x))) : padrao;
    };
    const forma = { attrs: m[1]!, miolo: "" };
    const id = decodificar(/(?:^|\s)id="([^"]*)"/.exec(m[1]!)?.[1] ?? "").replace(/_x0020_/g, " ");
    const min = num("Min", 0);
    const c: Controle = {
      ...controleNovo(especie, l1, c1), dx: dx1, dy: dy1, largura: Math.max(8, b.x - a.x), altura: Math.max(8, b.y - a.y),
      min, max: Math.max(min, num("Max", 100)), passo: num("Inc", 1, 1), pagina: num("Page", 10, 1), valor: num("Val", 0),
    };
    if (especie === "botao") {
      const caixa = primeiro(m[2]!, "textbox")?.miolo ?? "";
      const linhas = els(caixa, "div").map((d) => d.miolo);
      c.texto = (linhas.length ? linhas : [caixa]).map((t) => decodificar(t.replace(/<br\s*\/?>/gi, "\n").replace(/<[^>]*>/g, "").replace(/[ \t\r]*\n[ \t\r]*(?=\S)/g, (x) => (x.includes("\n") && /<br/i.test(t) ? "\n" : " "))).trim()).join("\n");
    }
    if (id && !/^_x0000_s\d+$/.test(id)) c.nome = id;
    const alt = attr(forma, "alt");
    if (alt) c.alt = alt;
    if (/visibility:\s*hidden/.test(attr(forma, "style") ?? "")) c.oculto = true;
    const macro = campo("FmlaMacro")?.replace(/^\[0\]!/, "");
    if (macro) c.macro = macro;
    const celula = campo("FmlaLink");
    if (celula) c.celula = celula;
    lidos.push(c);
  }
  return lidos;
}

/** A célula ligada acompanha linhas e colunas inseridas ou excluídas (`mudada`: a aba em que isso aconteceu). */
export function deslocarControles(lista: Controle[], daAba: string, mudada: string, eixo: "l" | "c", em: number, n: number, modo: "inserir" | "excluir", banda?: readonly [number, number]): void {
  for (const c of lista) {
    if (!c.celula) continue;
    const nova = deslocarReferencias(c.celula, daAba, mudada, eixo, em, n, modo, banda);
    c.celula = /#REF!/.test(nova) ? undefined : nova;
  }
}

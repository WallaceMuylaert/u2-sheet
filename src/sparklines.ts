import { resolverCor, type CorXml } from "./cores";
import { chave, type Aba, type Planilha } from "./model";
import { attr, decodificar, els, primeiro } from "./xml";
import { lerReferencia } from "./xlsx";

/**
 * Minigráficos (sparklines) guardados em `Aba.preservado.sparklines` (o XML do arquivo): lidos aqui só para desenhar.
 * O XML continua sendo o que vai para o arquivo; nada daqui é gravado.
 */

export interface Sparkline {
  /** Célula onde o minigráfico aparece. */
  l: number;
  c: number;
  /** Aba dos dados (null = a própria). */
  aba: string | null;
  l1: number;
  c1: number;
  l2: number;
  c2: number;
}

export interface GrupoSparkline {
  tipo: "line" | "column" | "stacked";
  cor: string;
  corNegativa: string;
  corMarcador: string;
  marcadores: boolean;
  /** Pinta de outra cor os valores negativos (colunas). */
  negativos: boolean;
  /** Espessura da linha em px. */
  espessura: number;
  itens: Sparkline[];
}

function cor(xml: string, nome: string, tema: string[], padrao: string): string {
  const e = primeiro(xml, nome);
  if (!e) return padrao;
  const c: CorXml = { rgb: attr(e, "rgb"), theme: attr(e, "theme"), indexed: attr(e, "indexed"), tint: attr(e, "tint") };
  return resolverCor(c, tema) ?? padrao;
}

/** "Plan1!$A$1:$E$1", "'Minha aba'!A1:A5" ou "A1:E1". */
function lerFaixa(f: string): Omit<Sparkline, "l" | "c"> | null {
  const m = /^(?:(?:'((?:[^']|'')+)'|([^!]+))!)?\$?([A-Za-z]+\$?\d+)(?::\$?([A-Za-z]+\$?\d+))?$/.exec(f.trim());
  if (!m) return null;
  const aba = m[1] !== undefined ? m[1].replace(/''/g, "'") : (m[2] ?? null);
  const a = lerReferencia(m[3]!);
  const b = m[4] ? lerReferencia(m[4]) : a;
  return { aba, l1: Math.min(a.l, b.l), c1: Math.min(a.c, b.c), l2: Math.max(a.l, b.l), c2: Math.max(a.c, b.c) };
}

const ligado = (v: string | null): boolean => v === "1" || v === "true";

export function lerSparklines(xmls: string[], tema: string[]): GrupoSparkline[] {
  const grupos: GrupoSparkline[] = [];
  for (const xml of xmls) {
    const g = primeiro(xml, "sparklineGroup");
    if (!g) continue;
    const tipo = attr(g, "type");
    const peso = Number(attr(g, "lineWeight") ?? "0.75");
    const grupo: GrupoSparkline = {
      tipo: tipo === "column" || tipo === "stacked" ? tipo : "line",
      cor: cor(xml, "colorSeries", tema, "#376092"),
      corNegativa: cor(xml, "colorNegative", tema, "#D00000"),
      corMarcador: cor(xml, "colorMarkers", tema, "#376092"),
      marcadores: ligado(attr(g, "markers")),
      negativos: ligado(attr(g, "negative")),
      espessura: Math.max(1, (Number.isFinite(peso) ? peso : 0.75) * (96 / 72)),
      itens: [],
    };
    for (const s of els(xml, "sparkline")) {
      const f = primeiro(s.miolo ?? "", "f");
      const ref = primeiro(s.miolo ?? "", "sqref");
      if (!f?.miolo || !ref?.miolo) continue;
      const faixa = lerFaixa(decodificar(f.miolo));
      if (!faixa) continue;
      const { l, c } = lerReferencia(decodificar(ref.miolo).trim());
      grupo.itens.push({ l, c, ...faixa });
    }
    if (grupo.itens.length) grupos.push(grupo);
  }
  return grupos;
}

/** Números da faixa, na direção mais comprida (linha ou coluna). Vazio ou texto vira null (lacuna). */
export function valoresSparkline(planilha: Planilha, aba: Aba, s: Sparkline): Array<number | null> {
  const fonte = s.aba === null ? aba : planilha.abas.find((a) => a.nome.toLowerCase() === s.aba!.toLowerCase());
  if (!fonte) return [];
  const numero = (l: number, c: number): number | null => {
    const v = fonte.celulas.get(chave(l, c))?.valor;
    return typeof v === "number" && Number.isFinite(v) ? v : null;
  };
  // uma célula não tem largura para mais pontos que isto; corta faixas enormes (A1:A1048576)
  const MAX = 1000;
  const saida: Array<number | null> = [];
  if (s.c2 - s.c1 >= s.l2 - s.l1) for (let c = s.c1; c <= Math.min(s.c2, s.c1 + MAX - 1); c++) saida.push(numero(s.l1, c));
  else for (let l = s.l1; l <= Math.min(s.l2, s.l1 + MAX - 1); l++) saida.push(numero(l, s.c1));
  return saida;
}

/** Desenha o minigráfico dentro do retângulo da célula. */
export function desenharSparkline(ctx: CanvasRenderingContext2D, g: GrupoSparkline, valores: Array<number | null>, r: { x: number; y: number; w: number; h: number }): void {
  let min = Infinity;
  let max = -Infinity;
  for (const v of valores) {
    if (v === null) continue;
    if (v < min) min = v;
    if (v > max) max = v;
  }
  if (min === Infinity || r.w < 6 || r.h < 4) return;
  const m = 3;
  const x0 = r.x + m;
  const y0 = r.y + m;
  const w = r.w - 2 * m;
  const h = r.h - 2 * m;
  const n = valores.length;
  ctx.save();
  ctx.beginPath();
  ctx.rect(r.x, r.y, r.w, r.h);
  ctx.clip();
  if (g.tipo === "line") {
    const y = (v: number): number => (max === min ? y0 + h / 2 : y0 + h - ((v - min) / (max - min)) * h);
    const x = (i: number): number => (n === 1 ? x0 + w / 2 : x0 + (i / (n - 1)) * w);
    ctx.strokeStyle = g.cor;
    ctx.lineWidth = g.espessura;
    ctx.lineJoin = "round";
    ctx.beginPath();
    let solto = true;
    valores.forEach((v, i) => {
      if (v === null) {
        solto = true;
        return;
      }
      if (solto) ctx.moveTo(x(i), y(v));
      else ctx.lineTo(x(i), y(v));
      solto = false;
    });
    ctx.stroke();
    if (g.marcadores) {
      ctx.fillStyle = g.corMarcador;
      valores.forEach((v, i) => {
        if (v === null) return;
        ctx.beginPath();
        ctx.arc(x(i), y(v), Math.max(1.5, g.espessura), 0, Math.PI * 2);
        ctx.fill();
      });
    }
  } else {
    const passo = w / n;
    const larg = Math.max(1, passo * 0.75);
    if (g.tipo === "stacked") {
      // ganhou/perdeu: positivo sobe meia altura, negativo desce
      const meio = y0 + h / 2;
      valores.forEach((v, i) => {
        if (v === null || v === 0) return;
        ctx.fillStyle = v < 0 ? g.corNegativa : g.cor;
        ctx.fillRect(x0 + i * passo + (passo - larg) / 2, v > 0 ? y0 : meio, larg, h / 2);
      });
    } else {
      const baixo = Math.min(0, min);
      const alto0 = Math.max(0, max);
      const escala = alto0 === baixo ? 0 : h / (alto0 - baixo);
      const zero = y0 + alto0 * escala;
      valores.forEach((v, i) => {
        if (v === null) return;
        ctx.fillStyle = v < 0 && g.negativos ? g.corNegativa : g.cor;
        const alto = Math.max(1, Math.abs(v) * escala);
        ctx.fillRect(x0 + i * passo + (passo - larg) / 2, v >= 0 ? zero - alto : zero, larg, alto);
      });
    }
  }
  ctx.restore();
}

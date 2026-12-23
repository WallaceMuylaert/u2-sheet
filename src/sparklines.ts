import { resolverCor, type CorXml } from "./cores";
import { chave, type Aba, type Planilha } from "./model";
import { attr, decodificar, els, primeiro } from "./xml";
import { lerReferencia } from "./xlsx";

/**
 * Minigráficos (sparklines) guardados em `Aba.preservado.sparklines` (o XML do arquivo): lidos aqui para desenhar.
 * O XML continua sendo o que vai para o arquivo; criar e editar (`minigraficosEditar.ts`) troca esse XML.
 */

/** Pontos que podem ganhar cor própria, com o nome do atributo e o do elemento de cor no arquivo. */
export type Destaque = "alto" | "baixo" | "primeiro" | "ultimo" | "negativos" | "marcadores";
export const DESTAQUES: Record<Destaque, { atributo: string; elemento: string; rotulo: string }> = {
  alto: { atributo: "high", elemento: "colorHigh", rotulo: "Ponto alto" },
  baixo: { atributo: "low", elemento: "colorLow", rotulo: "Ponto baixo" },
  primeiro: { atributo: "first", elemento: "colorFirst", rotulo: "Primeiro ponto" },
  ultimo: { atributo: "last", elemento: "colorLast", rotulo: "Último ponto" },
  negativos: { atributo: "negative", elemento: "colorNegative", rotulo: "Pontos negativos" },
  marcadores: { atributo: "markers", elemento: "colorMarkers", rotulo: "Todos os pontos" },
};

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
  /** Cor do ponto alto, baixo, primeiro e último; só os que estão ligados. */
  pontos?: Partial<Record<"alto" | "baixo" | "primeiro" | "ultimo", string>>;
  /** Cor da linha do eixo (quando os valores passam pelo zero); ausente = sem eixo. */
  eixo?: string | undefined;
  /** Célula vazia: buraco, zero ou liga os vizinhos. */
  vazios?: "gap" | "zero" | "span";
  /** Limites do eixo vertical: um número, ou "group" para o mesmo em todo o grupo. */
  minimo?: number | "group";
  maximo?: number | "group";
  direitaParaEsquerda?: boolean;
}

export function cor(xml: string, nome: string, tema: string[], padrao: string): string {
  const e = primeiro(xml, nome);
  if (!e) return padrao;
  const c: CorXml = { rgb: attr(e, "rgb"), theme: attr(e, "theme"), indexed: attr(e, "indexed"), tint: attr(e, "tint") };
  return resolverCor(c, tema) ?? padrao;
}

/** "Plan1!$A$1:$E$1", "'Minha aba'!A1:A5" ou "A1:E1". */
export function lerFaixa(f: string): Omit<Sparkline, "l" | "c"> | null {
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
      pontos: {},
      vazios: ((v) => (v === "gap" || v === "span" ? v : "zero"))(attr(g, "displayEmptyCellsAs")),
      direitaParaEsquerda: ligado(attr(g, "rightToLeft")),
    };
    for (const d of ["alto", "baixo", "primeiro", "ultimo"] as const) if (ligado(attr(g, DESTAQUES[d].atributo))) grupo.pontos![d] = cor(xml, DESTAQUES[d].elemento, tema, "#D00000");
    if (ligado(attr(g, "displayXAxis"))) grupo.eixo = cor(xml, "colorAxis", tema, "#000000");
    for (const [campo, tipoEixo, manual] of [["minimo", "minAxisType", "manualMin"], ["maximo", "maxAxisType", "manualMax"]] as const) {
      const t = attr(g, tipoEixo);
      const n = Number(attr(g, manual) ?? NaN);
      if (t === "group") grupo[campo] = "group";
      else if (t === "custom" && Number.isFinite(n)) grupo[campo] = n;
    }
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

export interface Limites {
  min?: number | undefined;
  max?: number | undefined;
}

/** Limites fixados pelo grupo (número, ou o menor e o maior valor de todos os minigráficos dele). */
export function limitesDoGrupo(planilha: Planilha, aba: Aba, g: GrupoSparkline): Limites {
  const saida: Limites = {};
  let min = Infinity;
  let max = -Infinity;
  if (g.minimo === "group" || g.maximo === "group") {
    for (const s of g.itens) {
      for (const v of valoresSparkline(planilha, aba, s)) {
        if (v === null) continue;
        if (v < min) min = v;
        if (v > max) max = v;
      }
    }
  }
  if (typeof g.minimo === "number") saida.min = g.minimo;
  else if (g.minimo === "group" && min !== Infinity) saida.min = min;
  if (typeof g.maximo === "number") saida.max = g.maximo;
  else if (g.maximo === "group" && max !== -Infinity) saida.max = max;
  return saida;
}

/** Desenha o minigráfico dentro do retângulo da célula. */
export function desenharSparkline(ctx: CanvasRenderingContext2D, g: GrupoSparkline, crus: Array<number | null>, r: { x: number; y: number; w: number; h: number }, limites: Limites = {}): void {
  if (!crus.some((v) => v !== null) || r.w < 6 || r.h < 4) return;
  const valores = g.vazios === "zero" ? crus.map((v) => v ?? 0) : [...crus];
  if (g.direitaParaEsquerda) valores.reverse();
  let min = Infinity;
  let max = -Infinity;
  let iMin = -1;
  let iMax = -1;
  let primeiroPonto = -1;
  let ultimoPonto = -1;
  valores.forEach((v, i) => {
    if (v === null) return;
    if (primeiroPonto < 0) primeiroPonto = i;
    ultimoPonto = i;
    if (v < min) [min, iMin] = [v, i];
    if (v > max) [max, iMax] = [v, i];
  });
  const [altoReal, baixoReal] = [max, min];
  if (g.direitaParaEsquerda) [primeiroPonto, ultimoPonto] = [ultimoPonto, primeiroPonto];
  min = limites.min ?? min;
  max = Math.max(limites.max ?? max, min);
  /** Cor própria do ponto, ou null. O alto e o baixo ganham dos outros; empates recebem a mesma cor. */
  const destaque = (v: number, i: number): string | null => {
    const p = g.pontos;
    if (p?.alto && (i === iMax || v === altoReal)) return p.alto;
    if (p?.baixo && (i === iMin || v === baixoReal)) return p.baixo;
    if (p?.primeiro && i === primeiroPonto) return p.primeiro;
    if (p?.ultimo && i === ultimoPonto) return p.ultimo;
    return g.negativos && v < 0 ? g.corNegativa : null;
  };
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
  const linhaDoEixo = (y: number): void => {
    if (!g.eixo) return;
    ctx.strokeStyle = g.eixo;
    ctx.lineWidth = 1;
    ctx.beginPath();
    ctx.moveTo(x0, Math.round(y) + 0.5);
    ctx.lineTo(x0 + w, Math.round(y) + 0.5);
    ctx.stroke();
  };
  if (g.tipo === "line") {
    const y = (v: number): number => (max === min ? y0 + h / 2 : y0 + h - ((v - min) / (max - min)) * h);
    const x = (i: number): number => (n === 1 ? x0 + w / 2 : x0 + (i / (n - 1)) * w);
    if (min < 0 && max > 0) linhaDoEixo(y(0));
    ctx.strokeStyle = g.cor;
    ctx.lineWidth = g.espessura;
    ctx.lineJoin = "round";
    ctx.beginPath();
    let solto = true;
    valores.forEach((v, i) => {
      if (v === null) {
        if (g.vazios !== "span") solto = true;
        return;
      }
      if (solto) ctx.moveTo(x(i), y(v));
      else ctx.lineTo(x(i), y(v));
      solto = false;
    });
    ctx.stroke();
    valores.forEach((v, i) => {
      if (v === null) return;
      // um valor só não faz linha: sem o ponto, a célula pareceria vazia
      const c = destaque(v, i) ?? (g.marcadores ? g.corMarcador : primeiroPonto === ultimoPonto ? g.cor : null);
      if (!c) return;
      ctx.fillStyle = c;
      ctx.beginPath();
      ctx.arc(x(i), y(v), Math.max(1.5, g.espessura), 0, Math.PI * 2);
      ctx.fill();
    });
  } else {
    const passo = w / n;
    const larg = Math.max(1, passo * 0.75);
    if (g.tipo === "stacked") {
      // ganhou/perdeu: positivo sobe meia altura, negativo desce
      const meio = y0 + h / 2;
      valores.forEach((v, i) => {
        if (v === null || v === 0) return;
        ctx.fillStyle = destaque(v, i) ?? g.cor;
        ctx.fillRect(x0 + i * passo + (passo - larg) / 2, v > 0 ? y0 : meio, larg, h / 2);
      });
      linhaDoEixo(meio);
    } else {
      // as colunas partem do zero, a menos que o grupo fixe outro mínimo
      const baixo = limites.min ?? Math.min(0, min);
      const alto0 = Math.max(limites.max ?? 0, max, baixo);
      const escala = alto0 === baixo ? 0 : h / (alto0 - baixo);
      const zero = y0 + (alto0 - Math.min(Math.max(0, baixo), alto0)) * escala;
      valores.forEach((v, i) => {
        if (v === null) return;
        ctx.fillStyle = destaque(v, i) ?? g.cor;
        const topo = y0 + (alto0 - v) * escala;
        const alto = Math.max(1, Math.abs(zero - topo));
        ctx.fillRect(x0 + i * passo + (passo - larg) / 2, v >= 0 ? zero - alto : zero, larg, alto);
      });
      if (baixo < 0 && alto0 > 0) linhaDoEixo(zero);
    }
  }
  ctx.restore();
}

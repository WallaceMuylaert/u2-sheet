import type { DadosGrafico, CoresGrafico, Escala, Formatador, Retangulo } from "./grafico";
import type { Grafico, LinhaDeTendencia, SerieGrafico, TipoGrafico, TipoTendencia } from "./model";
import { NOMES_TENDENCIA } from "./tendencia";

/**
 * Os tipos de gráfico que o Excel guarda à parte (histograma, Pareto, caixa, treemap, explosão solar, funil), mais
 * rosca e ações: as contas, o desenho e a versão clássica equivalente que vai para o arquivo.
 */

export type TipoExtra = "rosca" | "acoes" | "histograma" | "pareto" | "caixa" | "treemap" | "explosao" | "funil" | "mapa";
const EXTRAS: ReadonlySet<string> = new Set<TipoExtra>(["rosca", "acoes", "histograma", "pareto", "caixa", "treemap", "explosao", "funil", "mapa"]);
export const ehExtra = (t: TipoGrafico): t is TipoExtra => EXTRAS.has(t);
/** Os que não têm forma clássica própria: vão ao arquivo como o parente mais próximo, com a nossa marca. */
export const semFormaClassica = (t: TipoGrafico): boolean => ehExtra(t) && t !== "rosca" && t !== "acoes";

// ------------------------------------------------------------------ contas

export interface Faixa {
  de: number;
  ate: number;
  n: number;
}

/** Faixas do histograma pela regra de Scott (a do Excel): largura = 3,49·s/∛n. A 1ª inclui o começo; as outras, só o fim. */
export function faixasDoHistograma(valores: Array<number | null>): Faixa[] {
  const v = valores.filter((x): x is number => x !== null);
  if (!v.length) return [];
  const min = v.reduce((a, b) => Math.min(a, b));
  const max = v.reduce((a, b) => Math.max(a, b));
  if (min === max) return [{ de: min, ate: max, n: v.length }];
  const media = v.reduce((a, b) => a + b, 0) / v.length;
  const s = Math.sqrt(v.reduce((a, x) => a + (x - media) ** 2, 0) / Math.max(1, v.length - 1));
  let larg = Number(((3.49 * s) / Math.cbrt(v.length)).toPrecision(2));
  // um valor muito longe dos outros não pode criar milhares de faixas
  if (!(larg > 0) || (max - min) / larg > 100) larg = (max - min) / 100;
  const q = Math.max(1, Math.ceil((max - min) / larg - 1e-9));
  const limpo = (x: number): number => Number(x.toPrecision(12));
  const out: Faixa[] = Array.from({ length: q }, (_, i) => ({ de: limpo(min + i * larg), ate: limpo(min + (i + 1) * larg), n: 0 }));
  for (const x of v) {
    let i = Math.ceil((x - min) / larg - 1e-9) - 1;
    i = Math.max(0, Math.min(q - 1, i));
    out[i]!.n++;
  }
  return out;
}

/** Pareto: soma por categoria, do maior para o menor, e quanto já acumulou (0 a 1). */
export function pareto(categorias: string[], valores: Array<number | null>): Array<{ nome: string; valor: number; acumulado: number }> {
  const soma = new Map<string, number>();
  valores.forEach((v, i) => {
    if (v !== null) soma.set(categorias[i] ?? "", (soma.get(categorias[i] ?? "") ?? 0) + v);
  });
  const ordem = [...soma].sort((a, b) => b[1] - a[1]);
  const total = ordem.reduce((a, [, v]) => a + v, 0);
  let acc = 0;
  return ordem.map(([nome, valor]) => ({ nome, valor, acumulado: total ? (acc += valor) / total : 0 }));
}

export interface Caixa {
  q1: number;
  mediana: number;
  q3: number;
  media: number;
  /** Pontas dos fios: o menor e o maior valor que não são discrepantes. */
  baixo: number;
  cima: number;
  fora: number[];
}

/** Caixa estreita: quartis pela mediana exclusiva (o padrão do Excel); além de 1,5 × (Q3 − Q1) é ponto discrepante. */
export function caixaDe(valores: Array<number | null>): Caixa | null {
  const v = valores.filter((x): x is number => x !== null).sort((a, b) => a - b);
  const n = v.length;
  if (!n) return null;
  const quartil = (p: number): number => {
    const k = p * (n + 1);
    if (k <= 1) return v[0]!;
    if (k >= n) return v[n - 1]!;
    const i = Math.floor(k);
    return v[i - 1]! + (k - i) * (v[i]! - v[i - 1]!);
  };
  const [q1, mediana, q3] = [quartil(0.25), quartil(0.5), quartil(0.75)];
  const alcance = 1.5 * (q3 - q1);
  const dentro = v.filter((x) => x >= q1 - alcance && x <= q3 + alcance);
  return { q1, mediana, q3, media: v.reduce((a, b) => a + b, 0) / n, baixo: dentro[0] ?? q1, cima: dentro.at(-1) ?? q3, fora: v.filter((x) => x < q1 - alcance || x > q3 + alcance) };
}

export interface No {
  nome: string;
  valor: number;
  filhos: No[];
}

/** Árvore das categorias de vários níveis (uma coluna por nível; em branco repete a de cima, como no Excel). */
export function arvore(d: DadosGrafico): No[] {
  const valores = d.series[0]?.valores ?? [];
  const niveis = d.niveis ?? [d.categorias];
  const raiz: No = { nome: "", valor: 0, filhos: [] };
  const atual: string[] = niveis.map(() => "");
  valores.forEach((v, i) => {
    let mudou = false;
    niveis.forEach((nv, k) => {
      const t = nv[i] ?? "";
      if (t) {
        atual[k] = t;
        mudou = true;
      } else if (mudou) atual[k] = ""; // mudou o grupo de fora: o de dentro não se herda
    });
    if (v === null || v <= 0) return;
    let no = raiz;
    raiz.valor += v;
    for (const nome of atual) {
      if (!nome) break;
      let f = no.filhos.find((x) => x.nome === nome);
      if (!f) no.filhos.push((f = { nome, valor: 0, filhos: [] }));
      f.valor += v;
      no = f;
    }
  });
  const ordenar = (n: No): void => {
    n.filhos.sort((a, b) => b.valor - a.valor);
    n.filhos.forEach(ordenar);
  };
  ordenar(raiz);
  return raiz.filhos;
}

/** Divide o retângulo em pedaços proporcionais, o mais perto possível de quadrados ("squarified treemap"). */
export function ladrilhos(valores: number[], r: Retangulo): Retangulo[] {
  const total = valores.reduce((a, b) => a + b, 0);
  const out: Retangulo[] = [];
  if (!(total > 0) || r.w <= 0 || r.h <= 0) return valores.map(() => ({ x: r.x, y: r.y, w: 0, h: 0 }));
  const areas = valores.map((v) => (v / total) * r.w * r.h);
  let { x, y, w, h } = r;
  let i = 0;
  while (i < areas.length) {
    const lado = Math.min(w, h);
    let soma = areas[i]!;
    let j = i + 1;
    const pior = (s: number, a: number, b: number): number => Math.max((lado * lado * a) / (s * s), (s * s) / (lado * lado * b));
    let maior = areas[i]!;
    let menor = areas[i]!;
    while (j < areas.length) {
      const [nm, nn] = [Math.max(maior, areas[j]!), Math.min(menor, areas[j]!)];
      if (pior(soma + areas[j]!, nm, nn) > pior(soma, maior, menor)) break;
      soma += areas[j]!;
      [maior, menor] = [nm, nn];
      j++;
    }
    const fundo = lado > 0 ? soma / lado : 0;
    let p = 0;
    for (; i < j; i++) {
      const t = fundo > 0 ? areas[i]! / fundo : 0;
      out.push(w >= h ? { x, y: y + p, w: fundo, h: t } : { x: x + p, y, w: t, h: fundo });
      p += t;
    }
    if (w >= h) [x, w] = [x + fundo, Math.max(0, w - fundo)];
    else [y, h] = [y + fundo, Math.max(0, h - fundo)];
  }
  return out;
}

// ------------------------------------------------------------------ no arquivo

const rotuloDaFaixa = (f: Faixa, i: number, fmt: Formatador): string => `${i ? "(" : "["}${fmt(f.de)}; ${fmt(f.ate)}]`;
const curto = (n: number): string => String(Math.round(n * 100) / 100);

/**
 * O gráfico clássico mais parecido, com os números já calculados: é o que o Excel e o LibreOffice mostram.
 * O U2 reabre o original pela marca que vai junto (`marcaDoGrafico`).
 */
export function comoClassico(g: Grafico, d: DadosGrafico, fmt: Formatador = curto): Grafico {
  const s0 = g.series[0];
  const literal = (nome: string, categorias: string[], valores: Array<number | null>, extra: Partial<SerieGrafico> = {}): SerieGrafico => ({ nome, valores: "", cacheValores: valores, cacheCategorias: categorias, ...extra });
  const cor = s0?.cor ? { cor: s0.cor } : {};
  if (g.tipo === "histograma") {
    const f = faixasDoHistograma(d.series[0]?.valores ?? []);
    return { ...g, tipo: "coluna", empilhado: false, legenda: null, series: [literal("Frequência", f.map((x, i) => rotuloDaFaixa(x, i, fmt)), f.map((x) => x.n), cor)] };
  }
  if (g.tipo === "pareto") {
    const p = pareto(d.categorias, d.series[0]?.valores ?? []);
    const nomes = p.map((x) => x.nome);
    return { ...g, tipo: "combinacao", series: [literal(d.series[0]?.nome ?? "", nomes, p.map((x) => x.valor), { ...cor, tipoSerie: "coluna" }), literal("% acumulado", nomes, p.map((x) => x.acumulado), { tipoSerie: "linha" })] };
  }
  if (g.tipo === "caixa") {
    const cx = d.series.map((s) => ({ nome: s.nome, c: caixaDe(s.valores) })).filter((x) => x.c);
    const nomes = cx.map((x) => x.nome);
    const de = (n: string, f: (c: Caixa) => number): SerieGrafico => literal(n, nomes, cx.map((x) => f(x.c!)));
    return { ...g, tipo: "acoes", legenda: null, series: [de("1º quartil", (c) => c.q1), de("Máximo", (c) => c.cima), de("Mínimo", (c) => c.baixo), de("3º quartil", (c) => c.q3)] };
  }
  if (g.tipo === "treemap" || g.tipo === "explosao") {
    const folhas: Array<{ nome: string; valor: number }> = [];
    const andar = (nos: No[], antes: string[]): void => {
      for (const n of nos) n.filhos.length ? andar(n.filhos, [...antes, n.nome]) : folhas.push({ nome: [...antes, n.nome].join(" – "), valor: n.valor });
    };
    andar(arvore(d), []);
    return { ...g, tipo: g.tipo === "treemap" ? "pizza" : "rosca", legenda: "r", series: [literal(d.series[0]?.nome ?? "", folhas.map((x) => x.nome), folhas.map((x) => x.valor), cor)] };
  }
  if (g.tipo === "funil" || g.tipo === "mapa") return { ...g, tipo: "barra", empilhado: false, legenda: null };
  return g;
}

/** Marca nossa no gráfico do .xlsx (o Excel ignora): o tipo e as referências de verdade. */
export const URI_GRAFICO = "{5D0A7E1C-3B62-4E0F-9C41-8E5B2F6A7D10}";

export function marcaDoGrafico(g: Grafico): string {
  if (!semFormaClassica(g.tipo) && !g.dinamico) return "";
  const series = g.series.map((s) => ({ nome: s.nome, nomeRef: s.nomeRef, categorias: s.categorias, valores: s.valores, tipoSerie: s.tipoSerie, eixo2: s.eixo2, tendencia: s.tendencia, cor: s.cor }));
  return JSON.stringify({ tipo: g.tipo, legenda: g.legenda, ...(g.dinamico ? { dinamico: true } : {}), series });
}

function tendenciaDe(x: unknown): LinhaDeTendencia | undefined {
  if (typeof x !== "object" || x === null) return undefined;
  const o = x as Record<string, unknown>;
  if (typeof o.tipo !== "string" || !Object.prototype.hasOwnProperty.call(NOMES_TENDENCIA, o.tipo)) return undefined;
  const inteiro = (v: unknown, max: number): number | undefined => (Number.isInteger(v) && (v as number) >= 2 && (v as number) <= max ? (v as number) : undefined);
  const [grau, periodos] = [inteiro(o.grau, 6), inteiro(o.periodos, 255)];
  return { tipo: o.tipo as TipoTendencia, ...(grau ? { grau } : {}), ...(periodos ? { periodos } : {}), ...(o.equacao === true ? { equacao: true as const } : {}), ...(o.r2 === true ? { r2: true as const } : {}) };
}

/** Lê a marca. O arquivo pode ter vindo de qualquer lugar: só passa o que tem a forma certa. */
export function lerMarca(texto: string, tipos: ReadonlySet<string>): Pick<Grafico, "tipo" | "legenda" | "series" | "dinamico"> | null {
  let x: unknown;
  try {
    x = JSON.parse(texto);
  } catch {
    return null;
  }
  const obj = (o: unknown): o is Record<string, unknown> => typeof o === "object" && o !== null && !Array.isArray(o);
  if (!obj(x) || typeof x.tipo !== "string" || !tipos.has(x.tipo) || !Array.isArray(x.series)) return null;
  const txt = (v: unknown): string | undefined => (typeof v === "string" && v.length <= 8192 ? v : undefined);
  const series = x.series.slice(0, 255).flatMap((s): SerieGrafico[] => {
    if (!obj(s)) return [];
    const valores = txt(s.valores);
    if (!valores) return [];
    const cor = typeof s.cor === "string" && /^#[0-9a-f]{6}$/i.test(s.cor) ? s.cor : undefined;
    return [{ nome: txt(s.nome), nomeRef: txt(s.nomeRef), categorias: txt(s.categorias), valores, cor, ...(s.tipoSerie === "linha" || s.tipoSerie === "coluna" ? { tipoSerie: s.tipoSerie } : {}), ...(s.eixo2 === true ? { eixo2: true as const } : {}), ...((t) => (t ? { tendencia: t } : {}))(tendenciaDe(s.tendencia)) }];
  });
  if (!series.length) return null;
  const l = x.legenda;
  return { tipo: x.tipo as TipoGrafico, legenda: l === "r" || l === "b" || l === "t" || l === "l" ? l : null, series, ...(x.dinamico === true ? { dinamico: true as const } : {}) };
}

// ------------------------------------------------------------------ desenho

/** O que o desenho precisa do `grafico.ts` (passado por ele, para um módulo não depender do outro nos dois sentidos). */
export interface Ferramentas {
  paleta: readonly string[];
  escala(min: number, max: number, zero: boolean): Escala;
  textoCurto(ctx: CanvasRenderingContext2D, t: string, max: number): string;
}

export function desenharExtra(ctx: CanvasRenderingContext2D, g: Grafico, d: DadosGrafico, a: Retangulo, cores: CoresGrafico, fmt: Formatador, f: Ferramentas): void {
  switch (g.tipo) {
    case "rosca": return rosca(ctx, d, a, cores, f, !!g.rotulos);
    case "explosao": return explosao(ctx, d, a, cores, f);
    case "treemap": return treemap(ctx, d, a, cores, fmt, f);
    case "funil": return funil(ctx, d, a, cores, fmt, f);
    case "mapa": return mapa(ctx, d, a, cores, fmt, f);
    case "histograma": return histograma(ctx, d, a, cores, fmt, f);
    case "pareto": return desenharPareto(ctx, d, a, cores, fmt, f);
    case "caixa": return caixas(ctx, d, a, cores, fmt, f);
    case "acoes": return acoes(ctx, d, a, cores, fmt, f);
    default:
  }
}

function anel(ctx: CanvasRenderingContext2D, cx: number, cy: number, r0: number, r1: number, ini: number, fim: number, cor: string, borda: string): void {
  if (fim <= ini) return;
  ctx.beginPath();
  ctx.arc(cx, cy, r1, ini - Math.PI / 2, fim - Math.PI / 2);
  ctx.arc(cx, cy, r0, fim - Math.PI / 2, ini - Math.PI / 2, true);
  ctx.closePath();
  ctx.fillStyle = cor;
  ctx.fill();
  ctx.strokeStyle = borda;
  ctx.lineWidth = 1.5;
  ctx.stroke();
}

function rosca(ctx: CanvasRenderingContext2D, d: DadosGrafico, a: Retangulo, cores: CoresGrafico, f: Ferramentas, todos: boolean): void {
  const raio = Math.max(10, Math.min(a.w, a.h) / 2 - 6);
  const [cx, cy] = [a.x + a.w / 2, a.y + a.h / 2];
  const furo = raio / 2;
  const larg = (raio - furo) / Math.max(1, d.series.length);
  d.series.forEach((s, k) => {
    const v = s.valores.map((x) => (x !== null && x > 0 ? x : 0));
    const total = v.reduce((x, y) => x + y, 0);
    if (!total) return;
    let acc = 0;
    v.forEach((x, i) => {
      const ini = (acc / total) * Math.PI * 2;
      acc += x;
      const fim = (acc / total) * Math.PI * 2;
      const r0 = furo + k * larg;
      anel(ctx, cx, cy, r0, r0 + larg, ini, fim, f.paleta[i % f.paleta.length]!, cores.fundo);
      if (!x || (x / total < 0.05 && !todos) || larg < 18) return;
      const m = (ini + fim) / 2 - Math.PI / 2;
      ctx.fillStyle = "#ffffff";
      ctx.font = "600 11px system-ui, sans-serif";
      ctx.textAlign = "center";
      ctx.fillText(`${Math.round((x / total) * 100)}%`, cx + Math.cos(m) * (r0 + larg / 2), cy + Math.sin(m) * (r0 + larg / 2));
    });
  });
}

function clarear(cor: string, quanto: number): string {
  const n = parseInt(cor.slice(1), 16);
  const c = (x: number): string => Math.round(x + (255 - x) * quanto).toString(16).padStart(2, "0");
  return `#${c(n >> 16)}${c((n >> 8) & 255)}${c(n & 255)}`;
}

function explosao(ctx: CanvasRenderingContext2D, d: DadosGrafico, a: Retangulo, cores: CoresGrafico, f: Ferramentas): void {
  const nos = arvore(d);
  const total = nos.reduce((s, n) => s + n.valor, 0);
  if (!total) return;
  const fundura = (ns: No[]): number => (ns.length ? 1 + Math.max(...ns.map((n) => fundura(n.filhos))) : 0);
  const niveis = fundura(nos);
  const raio = Math.max(10, Math.min(a.w, a.h) / 2 - 6);
  const [cx, cy] = [a.x + a.w / 2, a.y + a.h / 2];
  const furo = raio * 0.2;
  const larg = (raio - furo) / niveis;
  const andar = (ns: No[], ini: number, nivel: number, corDoPai: string | null): void => {
    ns.forEach((n, i) => {
      const fim = ini + (n.valor / total) * Math.PI * 2;
      const cor = corDoPai ?? f.paleta[i % f.paleta.length]!;
      const r0 = furo + nivel * larg;
      anel(ctx, cx, cy, r0, r0 + larg, ini, fim, clarear(cor, Math.min(0.6, nivel * 0.22)), cores.fundo);
      const meio = (ini + fim) / 2 - Math.PI / 2;
      const arco = (fim - ini) * (r0 + larg / 2);
      if (arco > 13 && larg > 22) {
        // o texto segue o raio; do lado esquerdo vira, para não ficar de ponta-cabeça
        ctx.save();
        ctx.translate(cx + Math.cos(meio) * (r0 + larg / 2), cy + Math.sin(meio) * (r0 + larg / 2));
        ctx.rotate(Math.cos(meio) < 0 ? meio + Math.PI : meio);
        ctx.fillStyle = nivel ? "#222222" : "#ffffff";
        ctx.font = "11px system-ui, sans-serif";
        ctx.textAlign = "center";
        ctx.fillText(f.textoCurto(ctx, n.nome, larg - 6), 0, 0);
        ctx.restore();
      }
      andar(n.filhos, ini, nivel + 1, cor);
      ini = fim;
    });
  };
  andar(nos, 0, 0, null);
}

function treemap(ctx: CanvasRenderingContext2D, d: DadosGrafico, a: Retangulo, cores: CoresGrafico, fmt: Formatador, f: Ferramentas): void {
  const nos = arvore(d);
  const pintar = (n: No, r: Retangulo, cor: string, nivel: number): void => {
    if (r.w < 1 || r.h < 1) return;
    ctx.fillStyle = clarear(cor, Math.min(0.5, nivel * 0.12));
    ctx.fillRect(r.x, r.y, r.w, r.h);
    ctx.strokeStyle = cores.fundo;
    ctx.lineWidth = nivel ? 1 : 2;
    ctx.strokeRect(r.x, r.y, r.w, r.h);
    ctx.textAlign = "left";
    ctx.fillStyle = "#ffffff";
    const cabe = r.w > 26 && r.h > 16;
    ctx.font = `${n.filhos.length ? "600 " : ""}11px system-ui, sans-serif`;
    if (cabe) ctx.fillText(f.textoCurto(ctx, n.nome, r.w - 8), r.x + 4, r.y + 9);
    if (n.filhos.length) {
      const topo = cabe && r.h > 34 ? 17 : 0;
      ladrilhos(n.filhos.map((x) => x.valor), { x: r.x, y: r.y + topo, w: r.w, h: r.h - topo }).forEach((x, i) => pintar(n.filhos[i]!, x, cor, nivel + 1));
    } else if (cabe && r.h > 32) ctx.fillText(f.textoCurto(ctx, fmt(n.valor), r.w - 8), r.x + 4, r.y + 23);
  };
  ladrilhos(nos.map((n) => n.valor), a).forEach((r, i) => pintar(nos[i]!, r, f.paleta[i % f.paleta.length]!, 0));
}

function funil(ctx: CanvasRenderingContext2D, d: DadosGrafico, a: Retangulo, cores: CoresGrafico, fmt: Formatador, f: Ferramentas): void {
  const s = d.series[0];
  const n = s?.valores.length ?? 0;
  if (!s || !n) return;
  const max = s.valores.reduce((m: number, v) => Math.max(m, v ?? 0), 0);
  if (!max) return;
  ctx.font = "11px system-ui, sans-serif";
  const esq = Math.min(a.w * 0.3, Math.max(...d.categorias.map((c) => ctx.measureText(c).width))) + 8;
  const banda = a.h / n;
  const meio = a.x + esq + (a.w - esq) / 2;
  s.valores.forEach((v, i) => {
    const y = a.y + i * banda;
    ctx.fillStyle = cores.texto;
    ctx.textAlign = "right";
    if (banda > 10 || i % 2 === 0) ctx.fillText(f.textoCurto(ctx, d.categorias[i] ?? "", esq - 8), a.x + esq - 6, y + banda / 2);
    if (v === null || v <= 0) return;
    const w = ((a.w - esq) * v) / max;
    ctx.fillStyle = s.cor;
    ctx.fillRect(meio - w / 2, y + banda * 0.04, w, banda * 0.92);
    if (banda < 12) return;
    const t = fmt(v);
    const dentro = ctx.measureText(t).width + 6 < w;
    ctx.fillStyle = dentro ? "#ffffff" : cores.texto;
    ctx.textAlign = dentro ? "center" : "left";
    ctx.fillText(t, dentro ? meio : meio + w / 2 + 4, y + banda / 2);
  });
}

/**
 * Mapa do Excel em blocos: um quadrado por região, mais escuro onde o valor é maior, e a escala embaixo. O contorno
 * das regiões vem do Bing e fica guardado no arquivo num formato próprio; sem mudança, o mapa volta ao arquivo como veio.
 */
function mapa(ctx: CanvasRenderingContext2D, d: DadosGrafico, a: Retangulo, cores: CoresGrafico, fmt: Formatador, f: Ferramentas): void {
  const s = d.series[0];
  if (!s) return;
  const regioes = d.categorias.map((nome, i) => ({ nome, v: s.valores[i] ?? null })).filter((x) => x.nome);
  if (!regioes.length) return;
  const vals = regioes.flatMap((x) => (x.v === null ? [] : [x.v]));
  const min = vals.length ? Math.min(...vals) : 0;
  const max = vals.length ? Math.max(...vals) : 0;
  const hex = /^#([0-9a-f]{6})$/i.exec(s.cor)?.[1] ?? "2f6fb5";
  const [r, g, b] = [0, 2, 4].map((k) => parseInt(hex.slice(k, k + 2), 16)) as [number, number, number];
  // do quase branco (menor valor) à cor da série (maior)
  const tom = (t: number): string => `rgb(${[r, g, b].map((c) => Math.round(255 - (255 - c) * (0.15 + 0.85 * t))).join(",")})`;
  const escala = 22;
  const area = { x: a.x, y: a.y, w: a.w, h: Math.max(1, a.h - escala) };
  const n = regioes.length;
  const cols = Math.max(1, Math.min(n, Math.round(Math.sqrt((n * area.w) / Math.max(1, area.h)))));
  const linhas = Math.ceil(n / cols);
  const lw = area.w / cols;
  const lh = Math.min(area.h / linhas, lw * 1.2);
  ctx.font = "11px system-ui, sans-serif";
  ctx.textAlign = "center";
  regioes.forEach((x, i) => {
    const cx = area.x + (i % cols) * lw;
    const cy = area.y + Math.floor(i / cols) * lh;
    const t = x.v === null || max === min ? (x.v === null ? -1 : 1) : (x.v - min) / (max - min);
    ctx.fillStyle = t < 0 ? cores.grade : tom(t);
    ctx.fillRect(cx + 1, cy + 1, lw - 2, lh - 2);
    if (lh < 18 || lw < 24) return;
    ctx.fillStyle = t > 0.55 ? "#ffffff" : cores.texto;
    ctx.fillText(f.textoCurto(ctx, x.nome, lw - 6), cx + lw / 2, cy + lh / 2 - (lh >= 32 ? 7 : 0));
    if (lh >= 32 && x.v !== null) ctx.fillText(f.textoCurto(ctx, fmt(x.v), lw - 6), cx + lw / 2, cy + lh / 2 + 8);
  });
  if (!vals.length) return;
  // a escala: do menor ao maior valor
  const ey = a.y + a.h - 14;
  const ew = Math.min(160, a.w * 0.5);
  const ex = a.x + (a.w - ew) / 2;
  const gr = ctx.createLinearGradient(ex, 0, ex + ew, 0);
  gr.addColorStop(0, tom(0));
  gr.addColorStop(1, tom(1));
  ctx.fillStyle = gr;
  ctx.fillRect(ex, ey, ew, 8);
  ctx.fillStyle = cores.texto;
  ctx.textAlign = "right";
  ctx.fillText(fmt(min), ex - 4, ey + 4);
  ctx.textAlign = "left";
  ctx.fillText(fmt(max), ex + ew + 4, ey + 4);
}

/** Eixo de valores à esquerda, com a grade, e as categorias embaixo. Devolve a área e as posições. */
function moldura(ctx: CanvasRenderingContext2D, categorias: string[], e: Escala, a: Retangulo, cores: CoresGrafico, fmt: Formatador, f: Ferramentas, direita = 0): { area: Retangulo; y: (v: number) => number; x: (i: number) => number; banda: number } {
  ctx.font = "11px system-ui, sans-serif";
  const lt = Math.max(...e.ticks.map((t) => ctx.measureText(fmt(t)).width));
  const area = { x: a.x + lt + 8, y: a.y + 6, w: Math.max(1, a.w - lt - 16 - direita), h: Math.max(1, a.h - 28) };
  const y = (v: number): number => area.y + area.h - ((v - e.min) / (e.max - e.min || 1)) * area.h;
  const banda = area.w / Math.max(1, categorias.length);
  const x = (i: number): number => area.x + (i + 0.5) * banda;
  ctx.strokeStyle = cores.grade;
  ctx.fillStyle = cores.texto;
  ctx.lineWidth = 1;
  ctx.textAlign = "right";
  for (const t of e.ticks) {
    ctx.beginPath();
    ctx.moveTo(area.x, Math.round(y(t)) + 0.5);
    ctx.lineTo(area.x + area.w, Math.round(y(t)) + 0.5);
    ctx.stroke();
    ctx.fillText(fmt(t), area.x - 6, y(t));
  }
  ctx.textAlign = "center";
  const passo = Math.max(1, Math.ceil(Math.min(90, Math.max(0, ...categorias.map((c) => ctx.measureText(c).width)) + 8) / banda));
  categorias.forEach((c, i) => {
    if (i % passo === 0) ctx.fillText(f.textoCurto(ctx, c, banda * passo - 4), x(i), area.y + area.h + 12);
  });
  return { area, y, x, banda };
}

function histograma(ctx: CanvasRenderingContext2D, d: DadosGrafico, a: Retangulo, cores: CoresGrafico, fmt: Formatador, f: Ferramentas): void {
  const s = d.series[0];
  const fx = faixasDoHistograma(s?.valores ?? []);
  if (!s || !fx.length) return;
  const m = moldura(ctx, fx.map((x, i) => rotuloDaFaixa(x, i, fmt)), f.escala(0, Math.max(...fx.map((x) => x.n)), true), a, cores, fmt, f);
  fx.forEach((x, i) => {
    ctx.fillStyle = s.cor;
    ctx.fillRect(m.x(i) - m.banda / 2 + 0.5, m.y(x.n), Math.max(1, m.banda - 1), m.y(0) - m.y(x.n));
    if (!x.n || m.banda < 16) return;
    ctx.fillStyle = cores.texto;
    ctx.textAlign = "center";
    ctx.fillText(String(x.n), m.x(i), m.y(x.n) - 6);
  });
}

function desenharPareto(ctx: CanvasRenderingContext2D, d: DadosGrafico, a: Retangulo, cores: CoresGrafico, fmt: Formatador, f: Ferramentas): void {
  const s = d.series[0];
  const p = pareto(d.categorias, s?.valores ?? []);
  if (!s || !p.length) return;
  const m = moldura(ctx, p.map((x) => x.nome), f.escala(Math.min(0, ...p.map((x) => x.valor)), Math.max(...p.map((x) => x.valor)), true), a, cores, fmt, f, 34);
  ctx.fillStyle = s.cor;
  p.forEach((x, i) => ctx.fillRect(m.x(i) - m.banda * 0.45, Math.min(m.y(0), m.y(x.valor)), m.banda * 0.9, Math.max(1, Math.abs(m.y(0) - m.y(x.valor)))));
  const yp = (v: number): number => m.area.y + m.area.h * (1 - v);
  ctx.fillStyle = cores.texto;
  ctx.textAlign = "left";
  for (const t of [0, 0.2, 0.4, 0.6, 0.8, 1]) ctx.fillText(`${t * 100}%`, m.area.x + m.area.w + 5, yp(t));
  ctx.strokeStyle = f.paleta[1]!;
  ctx.lineWidth = 2;
  ctx.beginPath();
  p.forEach((x, i) => (i ? ctx.lineTo(m.x(i), yp(x.acumulado)) : ctx.moveTo(m.x(i), yp(x.acumulado))));
  ctx.stroke();
}

function traco(ctx: CanvasRenderingContext2D, x1: number, y1: number, x2: number, y2: number): void {
  ctx.beginPath();
  ctx.moveTo(x1, y1);
  ctx.lineTo(x2, y2);
  ctx.stroke();
}

function caixas(ctx: CanvasRenderingContext2D, d: DadosGrafico, a: Retangulo, cores: CoresGrafico, fmt: Formatador, f: Ferramentas): void {
  const cx = d.series.map((s) => ({ s, c: caixaDe(s.valores) })).filter((x): x is { s: DadosGrafico["series"][number]; c: Caixa } => x.c !== null);
  if (!cx.length) return;
  const todos = cx.flatMap(({ c }) => [c.baixo, c.cima, ...c.fora]);
  const min = todos.reduce((p, q) => Math.min(p, q));
  const max = todos.reduce((p, q) => Math.max(p, q));
  const m = moldura(ctx, cx.map((x) => x.s.nome), f.escala(min, max, min >= 0 && min < (max - min) * 0.5), a, cores, fmt, f);
  cx.forEach(({ s, c }, i) => {
    const w = Math.min(70, m.banda * 0.5);
    const x = m.x(i);
    ctx.strokeStyle = cores.texto;
    ctx.lineWidth = 1;
    traco(ctx, x, m.y(c.cima), x, m.y(c.q3));
    traco(ctx, x, m.y(c.q1), x, m.y(c.baixo));
    for (const v of [c.cima, c.baixo]) traco(ctx, x - w / 4, m.y(v), x + w / 4, m.y(v));
    ctx.fillStyle = s.cor;
    ctx.fillRect(x - w / 2, m.y(c.q3), w, Math.max(1, m.y(c.q1) - m.y(c.q3)));
    ctx.strokeRect(x - w / 2, m.y(c.q3), w, Math.max(1, m.y(c.q1) - m.y(c.q3)));
    traco(ctx, x - w / 2, m.y(c.mediana), x + w / 2, m.y(c.mediana));
    const ym = m.y(c.media);
    traco(ctx, x - 3, ym - 3, x + 3, ym + 3);
    traco(ctx, x - 3, ym + 3, x + 3, ym - 3);
    ctx.fillStyle = s.cor;
    for (const v of c.fora) {
      ctx.beginPath();
      ctx.arc(x, m.y(v), 3, 0, Math.PI * 2);
      ctx.fill();
    }
  });
}

/** Ações: 3 séries (alta, baixa, fechamento) ou 4 (abertura, alta, baixa, fechamento). */
function acoes(ctx: CanvasRenderingContext2D, d: DadosGrafico, a: Retangulo, cores: CoresGrafico, fmt: Formatador, f: Ferramentas): void {
  if (d.series.length < 3) return;
  const [ab, al, ba, fe] = d.series.length >= 4 ? d.series : [undefined, d.series[0], d.series[1], d.series[2]];
  const todos = [ab, al, ba, fe].flatMap((s) => s?.valores ?? []).filter((v): v is number => v !== null);
  if (!todos.length) return;
  const m = moldura(ctx, d.categorias, f.escala(todos.reduce((p, q) => Math.min(p, q)), todos.reduce((p, q) => Math.max(p, q)), false), a, cores, fmt, f);
  const w = Math.max(2, Math.min(30, m.banda * 0.6));
  d.categorias.forEach((_, i) => {
    const [o, h, l, c] = [ab?.valores[i] ?? null, al?.valores[i] ?? null, ba?.valores[i] ?? null, fe?.valores[i] ?? null];
    ctx.strokeStyle = cores.texto;
    ctx.lineWidth = 1;
    if (h !== null && l !== null) traco(ctx, m.x(i), m.y(h), m.x(i), m.y(l));
    if (c === null) return;
    if (o === null) {
      traco(ctx, m.x(i), m.y(c), m.x(i) + w / 2, m.y(c));
      return;
    }
    const [topo, pe] = [m.y(Math.max(o, c)), m.y(Math.min(o, c))];
    ctx.fillStyle = c >= o ? "#2E9E5B" : "#C0392B";
    ctx.fillRect(m.x(i) - w / 2, topo, w, Math.max(1, pe - topo));
  });
}

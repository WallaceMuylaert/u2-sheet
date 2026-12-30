import { chave, type Aba, type Grafico, type Intervalo, type LinhaDeTendencia, type Planilha, type SerieGrafico, type TipoGrafico } from "./model";
import { analisar, type Nodo } from "./formulas";
import { desenharExtra, ehExtra } from "./graficosExtras";
import { t as tr } from "./idioma";
import { aceitaRotulos, aceitaTabela, aceitaTendencia, aceitaTitulos, noSegundoEixo } from "./recursosDoGrafico";
import { calcularTendencia, NOMES_TENDENCIA } from "./tendencia";
import { indiceParaColuna } from "./xlsx";

/** Gráficos: dados a partir das células, escala dos eixos, criação a partir da seleção e desenho em canvas. */

export const PALETA = ["#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47", "#264478", "#9E480E", "#636363", "#997300"];

export interface SerieResolvida {
  nome: string;
  valores: Array<number | null>;
  x: Array<number | null> | null;
  /** Bolhas: tamanho de cada ponto. */
  tamanhos?: Array<number | null> | null;
  tipoSerie?: "coluna" | "linha" | undefined;
  eixo2?: boolean;
  tendencia?: LinhaDeTendencia | undefined;
  cor: string;
}

export interface DadosGrafico {
  categorias: string[];
  /** Categorias em mais de uma coluna (treemap e explosão solar): uma lista por nível, do grupo de fora para o de dentro. */
  niveis?: string[][];
  series: SerieResolvida[];
}

// ------------------------------------------------------------------ dados

type CelulasLidas = Array<{ texto: string; valor: unknown }> & { colunas?: number };

/** "(A!$B$2:$B$4,A!$B$6)": vários intervalos numa referência só, como o Excel guarda. */
function partesDaUniao(ref: string): string[] | null {
  if (!ref.startsWith("(") || !ref.endsWith(")")) return null;
  const miolo = ref.slice(1, -1);
  const partes = miolo.match(/(?:'(?:[^']|'')*'|[^',])+/g);
  return partes && partes.length > 1 ? partes : null;
}

function celulasDaReferencia(p: Planilha, abaAtual: number, ref: string): CelulasLidas | null {
  const uniao = partesDaUniao(ref);
  if (uniao) {
    const juntas: CelulasLidas = [];
    for (const parte of uniao) {
      const lidas = celulasDaReferencia(p, abaAtual, parte);
      if (!lidas) return null;
      juntas.push(...lidas);
      juntas.colunas = lidas.colunas ?? 1;
    }
    return juntas;
  }
  let n: Nodo;
  try {
    n = analisar(ref);
  } catch {
    return null;
  }
  if (n.t !== "range" && n.t !== "ref") return null;
  const nome = n.aba;
  const idx = nome === null ? abaAtual : p.abas.findIndex((a) => a.nome.toLowerCase() === nome.toLowerCase());
  const aba = p.abas[idx];
  if (!aba) return null;
  const a = n.t === "range" ? n.a : n.p;
  const b = n.t === "range" ? n.b : n.p;
  const l1 = Math.min(a.l, b.l);
  const l2 = Math.min(Math.max(a.l, b.l), Math.max(l1, aba.linhas - 1));
  const c1 = Math.min(a.c, b.c);
  const c2 = Math.min(Math.max(a.c, b.c), Math.max(c1, aba.colunas - 1));
  const out: CelulasLidas = [];
  out.colunas = c2 - c1 + 1;
  for (let l = l1; l <= l2; l++) {
    for (let c = c1; c <= c2; c++) {
      const cel = aba.celulas.get(chave(l, c));
      out.push({ texto: cel?.texto ?? "", valor: cel?.valor ?? null });
    }
  }
  return out;
}

const numero = (v: unknown): number | null => (typeof v === "number" && Number.isFinite(v) ? v : null);

/** Lê os números e os rótulos que o gráfico mostra, direto das células (assim acompanha as edições). */
export function dadosDoGrafico(p: Planilha, abaAtual: number, g: Grafico): DadosGrafico {
  const series: SerieResolvida[] = [];
  let categorias: string[] = [];
  let niveis: string[][] | undefined;
  const segundo = noSegundoEixo(g);
  const comTendencia = aceitaTendencia(g);
  g.series.forEach((s, i) => {
    const vals = celulasDaReferencia(p, abaAtual, s.valores);
    const valores = vals ? vals.map((c) => numero(c.valor)) : (s.cacheValores ?? []);
    let nome = s.nome ?? `Série${i + 1}`;
    if (s.nomeRef) {
      const c = celulasDaReferencia(p, abaAtual, s.nomeRef);
      if (c?.[0]) nome = c[0].texto;
    }
    const x = s.x ? (celulasDaReferencia(p, abaAtual, s.x)?.map((c) => numero(c.valor)) ?? null) : null;
    if (i === 0 || categorias.length === 0) {
      const cats = s.categorias ? celulasDaReferencia(p, abaAtual, s.categorias) : null;
      const k = cats?.colunas ?? 1;
      if (cats && k > 1 && cats.length === k * valores.length) {
        niveis = Array.from({ length: k }, (_, n) => cats.filter((_, j) => j % k === n).map((c) => c.texto));
        categorias = valores.map((_, j) => niveis!.map((nv) => nv[j]!).filter(Boolean).join(" "));
      } else if (cats) categorias = cats.map((c) => c.texto);
      else if (s.cacheCategorias) categorias = s.cacheCategorias;
    }
    const tamanhos = s.tamanhos ? (celulasDaReferencia(p, abaAtual, s.tamanhos)?.map((c) => numero(c.valor)) ?? null) : null;
    series.push({ nome, valores, x, tamanhos, tipoSerie: s.tipoSerie, ...(segundo[i] ? { eixo2: true } : {}), ...(comTendencia && s.tendencia ? { tendencia: s.tendencia } : {}), cor: s.cor ?? PALETA[i % PALETA.length]! });
  });
  const n = Math.max(0, ...series.map((s) => s.valores.length));
  while (categorias.length < n) categorias.push(String(categorias.length + 1));
  return { categorias, series, ...(niveis ? { niveis } : {}) };
}

// ------------------------------------------------------------------ escala

export interface Escala {
  min: number;
  max: number;
  passo: number;
  ticks: number[];
}

function numeroBonito(x: number, arredondar: boolean): number {
  const exp = Math.floor(Math.log10(x));
  const f = x / Math.pow(10, exp);
  const nf = arredondar ? (f < 1.5 ? 1 : f < 3 ? 2 : f < 7 ? 5 : 10) : f <= 1 ? 1 : f <= 2 ? 2 : f <= 5 ? 5 : 10;
  return nf * Math.pow(10, exp);
}

/** Eixo com números "redondos" (0, 20, 40…), como o Excel. `incluirZero` para colunas, barras e áreas. */
/** Escala automática, mas respeitando o mínimo e o máximo escolhidos para o eixo. */
export function escalaComLimites(g: Pick<Grafico, "eixoMin" | "eixoMax">, min: number, max: number, incluirZero: boolean): Escala {
  const lo = g.eixoMin ?? min;
  const hi = g.eixoMax ?? max;
  const e = escalaBonita(Math.min(lo, hi), Math.max(lo, hi), 6, incluirZero && g.eixoMin === undefined);
  if (g.eixoMin === undefined && g.eixoMax === undefined) return e;
  const emin = g.eixoMin ?? e.min;
  const emax = g.eixoMax ?? e.max;
  if (emax <= emin) return e;
  const ticks = e.ticks.filter((t) => t >= emin - 1e-9 && t <= emax + 1e-9);
  if (!ticks.length || ticks[0]! > emin) ticks.unshift(emin);
  if (ticks.at(-1)! < emax) ticks.push(emax);
  return { min: emin, max: emax, passo: e.passo, ticks };
}

export function escalaBonita(min: number, max: number, alvo = 6, incluirZero = true): Escala {
  if (!Number.isFinite(min) || !Number.isFinite(max)) return { min: 0, max: 1, passo: 0.2, ticks: [0, 0.2, 0.4, 0.6, 0.8, 1] };
  if (incluirZero) {
    min = Math.min(min, 0);
    max = Math.max(max, 0);
  }
  if (min === max) {
    if (min === 0) max = 1;
    else {
      min -= Math.abs(min) * 0.1;
      max += Math.abs(max) * 0.1;
    }
  }
  const faixa = numeroBonito(max - min, false);
  const passo = numeroBonito(faixa / (alvo - 1), true);
  const lo = Math.floor(min / passo + 1e-9) * passo;
  const hi = Math.ceil(max / passo - 1e-9) * passo;
  const ticks: number[] = [];
  const casas = Math.max(0, -Math.floor(Math.log10(passo)) + 1);
  for (let v = lo; v <= hi + passo / 2; v += passo) ticks.push(Number(v.toFixed(casas)));
  return { min: lo, max: hi, passo, ticks };
}

/** Ângulos (em radianos, a partir do topo, sentido horário) de cada fatia da pizza. */
export function fatiasDePizza(valores: Array<number | null>): Array<{ ini: number; fim: number; pct: number }> {
  const v = valores.map((x) => (x !== null && x > 0 ? x : 0));
  const total = v.reduce((a, b) => a + b, 0);
  let acc = 0;
  return v.map((x) => {
    const ini = total ? (acc / total) * Math.PI * 2 : 0;
    acc += x;
    return { ini, fim: total ? (acc / total) * Math.PI * 2 : 0, pct: total ? x / total : 0 };
  });
}

// ------------------------------------------------------------------ criar a partir da seleção

const ehTexto = (v: unknown): boolean => typeof v === "string" && v !== "";

function refDe(aba: Aba, l1: number, c1: number, l2: number, c2: number): string {
  const nome = /^[A-Za-z_][\w.]*$/.test(aba.nome) ? aba.nome : `'${aba.nome.replace(/'/g, "''")}'`;
  const um = (l: number, c: number): string => `$${indiceParaColuna(c)}$${l + 1}`;
  return `${nome}!${l1 === l2 && c1 === c2 ? um(l1, c1) : `${um(l1, c1)}:${um(l2, c2)}`}`;
}

/** Monta um gráfico a partir da seleção, adivinhando título (1ª linha), categorias (1ª coluna) e séries, como o Excel. */
export function graficoDaSelecao(aba: Aba, i: Intervalo, tipo: TipoGrafico): Grafico | null {
  const v = (l: number, c: number): unknown => aba.celulas.get(chave(l, c))?.valor ?? null;
  let { l1, c1 } = i;
  const { l2, c2 } = i;
  if (l2 < l1 || c2 < c1) return null;
  // uma célula só: pega o bloco de dados ao redor (feito por quem chama); aqui exigimos ao menos 1 número
  const linhasTit = ehTexto(v(l1, c1)) || ehTexto(v(l1, Math.min(c1 + 1, c2))) ? (c2 > c1 ? (ehTexto(v(l1, c2)) || ehTexto(v(l1, c1 + 1)) ? 1 : 0) : ehTexto(v(l1, c1)) && typeof v(l1 + 1, c1) === "number" ? 1 : 0) : 0;
  const temTitulo = linhasTit === 1 && l2 > l1;
  const primeiraColTexto = c2 > c1 && Array.from({ length: l2 - l1 + (temTitulo ? 0 : 1) }, (_, k) => v(l1 + (temTitulo ? 1 : 0) + k, c1)).every((x) => ehTexto(x));
  const l0 = temTitulo ? l1 + 1 : l1;
  const cat = primeiraColTexto && tipo !== "dispersao";
  const cIni = cat || tipo === "dispersao" ? c1 + 1 : c1;
  if (tipo === "bolhas") {
    // de 3 em 3 colunas: X, Y e tamanho (como o Excel)
    if (c2 < c1 + 2) return null;
    const series: SerieGrafico[] = [];
    for (let c = c1; c + 2 <= c2; c += 3) series.push({ ...(temTitulo ? { nomeRef: refDe(aba, l1, c + 1, l1, c + 1) } : { nome: `Série${series.length + 1}` }), x: refDe(aba, l0, c, l2, c), valores: refDe(aba, l0, c + 1, l2, c + 1), tamanhos: refDe(aba, l0, c + 2, l2, c + 2) });
    return novo(aba, i, tipo, series, null);
  }
  if (tipo === "dispersao") {
    if (c2 < c1 + 1) return null;
    const series: SerieGrafico[] = [];
    for (let c = c1 + 1; c <= c2; c++) series.push({ ...(temTitulo ? { nomeRef: refDe(aba, l1, c, l1, c) } : { nome: `Série${c - c1}` }), x: refDe(aba, l0, c1, l2, c1), valores: refDe(aba, l0, c, l2, c) });
    return novo(aba, i, tipo, series, null);
  }
  // níveis (treemap, explosão solar): todas as colunas de texto do começo; ações: a 1ª coluna são as datas
  let cFim = c1;
  if (tipo === "treemap" || tipo === "explosao") while (cFim + 1 < c2 && ehTexto(v(l0, cFim + 1))) cFim++;
  const datas = tipo === "acoes" && !cat && c2 - c1 >= 3;
  const series: SerieGrafico[] = [];
  const colunasNum: number[] = [];
  for (let c = Math.max(cIni + (datas ? 1 : 0), cat ? cFim + 1 : cIni); c <= c2; c++) {
    let tem = false;
    for (let l = l0; l <= l2; l++) if (typeof v(l, c) === "number") tem = true;
    if (tem) colunasNum.push(c);
  }
  if (!colunasNum.length || (tipo === "acoes" && colunasNum.length < 3)) return null;
  if (tipo === "acoes") colunasNum.splice(4);
  for (const c of colunasNum) {
    series.push({
      ...(temTitulo ? { nomeRef: refDe(aba, l1, c, l1, c) } : { nome: `Série${series.length + 1}` }),
      ...((cat || datas) && tipo !== "histograma" && tipo !== "caixa" ? { categorias: refDe(aba, l0, c1, l2, cFim) } : {}),
      valores: refDe(aba, l0, c, l2, c),
      // combinação: a 1ª série em colunas, as outras em linha (o padrão do Excel)
      ...(tipo === "combinacao" ? { tipoSerie: series.length ? ("linha" as const) : ("coluna" as const) } : {}),
    });
    if (UMA_SERIE.has(tipo)) break;
  }
  void l1;
  void c1;
  return novo(aba, i, tipo, series, temTitulo && series.length === 1 ? String(v(l1, colunasNum[0]!)) : null);
}

/** Tipos que mostram uma série só. */
const UMA_SERIE: ReadonlySet<TipoGrafico> = new Set<TipoGrafico>(["pizza", "cascata", "rosca", "histograma", "pareto", "treemap", "explosao", "funil", "mapa"]);

function novo(aba: Aba, i: Intervalo, tipo: TipoGrafico, series: SerieGrafico[], titulo: string | null): Grafico {
  const g: Grafico = {
    tipo, titulo, series, legenda: tipo === "caixa" || tipo === "acoes" ? null : tipo === "pizza" || tipo === "rosca" || series.length > 1 ? "r" : null, empilhado: false,
    l: i.l1, c: i.c2 + 2, dx: 0, dy: 0, largura: 480, altura: 288,
  };
  void aba;
  return g;
}

// ------------------------------------------------------------------ posição

export interface Retangulo {
  x: number;
  y: number;
  w: number;
  h: number;
}

/** O que o Excel soma à divisão da janela por causa dos cabeçalhos (1/20 de ponto). */
export const CABECALHO_X = 390;
export const CABECALHO_Y = 300;

/** Quantos px do canto (0,0) da planilha até o canto superior esquerdo do gráfico. */
export function posicaoAbsoluta(aba: Aba, g: { l: number; c: number; dx: number; dy: number }): { x: number; y: number } {
  let x = g.dx;
  let y = g.dy;
  for (let c = 0; c < g.c; c++) x += aba.ocultaColunas.has(c) ? 0 : (aba.largurasColunas.get(c) ?? aba.larguraPadrao);
  for (let l = 0; l < g.l; l++) y += aba.ocultaLinhas.has(l) ? 0 : (aba.alturasLinhas.get(l) ?? aba.alturaPadrao);
  return { x, y };
}

/** Inverso: dado um ponto absoluto, acha célula e deslocamento. */
export function ancoraDePosicao(aba: Aba, x: number, y: number): { l: number; c: number; dx: number; dy: number } {
  let c = 0;
  let l = 0;
  x = Math.max(0, x);
  y = Math.max(0, y);
  for (;;) {
    const w = aba.ocultaColunas.has(c) ? 0 : (aba.largurasColunas.get(c) ?? aba.larguraPadrao);
    if (x < w || c >= 16_383) break;
    x -= w;
    c++;
  }
  for (;;) {
    const h = aba.ocultaLinhas.has(l) ? 0 : (aba.alturasLinhas.get(l) ?? aba.alturaPadrao);
    if (y < h || l >= 1_048_575) break;
    y -= h;
    l++;
  }
  return { l, c, dx: x, dy: y };
}

// ------------------------------------------------------------------ desenho

export interface CoresGrafico {
  fundo: string;
  texto: string;
  grade: string;
  borda: string;
}

export type Formatador = (n: number) => string;

function textoCurto(ctx: CanvasRenderingContext2D, t: string, max: number): string {
  if (ctx.measureText(t).width <= max) return t;
  let s = t;
  while (s.length > 1 && ctx.measureText(`${s}…`).width > max) s = s.slice(0, -1);
  return `${s}…`;
}

export function desenharGrafico(ctx: CanvasRenderingContext2D, g: Grafico, d: DadosGrafico, r: Retangulo, cores: CoresGrafico, fmt: Formatador): void {
  ctx.save();
  ctx.beginPath();
  ctx.rect(r.x, r.y, r.w, r.h);
  ctx.clip();
  ctx.fillStyle = cores.fundo;
  ctx.fillRect(r.x, r.y, r.w, r.h);
  ctx.strokeStyle = cores.borda;
  ctx.lineWidth = 1;
  ctx.strokeRect(r.x + 0.5, r.y + 0.5, r.w - 1, r.h - 1);
  ctx.font = "12px system-ui, sans-serif";
  ctx.textBaseline = "middle";

  let { x, y, w, h } = { x: r.x + 10, y: r.y + 8, w: r.w - 20, h: r.h - 16 };
  if (g.titulo) {
    ctx.fillStyle = cores.texto;
    ctx.font = "600 14px system-ui, sans-serif";
    ctx.textAlign = "center";
    ctx.fillText(textoCurto(ctx, g.titulo, w), x + w / 2, y + 10);
    y += 26;
    h -= 26;
  }
  // legenda
  const itensLegenda = g.tipo === "cascata" ? [{ nome: "Aumento", cor: PALETA[0]! }, { nome: "Redução", cor: PALETA[1]! }] : g.tipo === "pizza" || g.tipo === "rosca" ? d.categorias.map((c, i) => ({ nome: c, cor: PALETA[i % PALETA.length]! })) : [...d.series.map((s) => ({ nome: s.nome, cor: s.cor })), ...d.series.filter((s) => s.tendencia).map((s) => ({ nome: `${tr(NOMES_TENDENCIA[s.tendencia!.tipo])} (${s.nome})`, cor: s.cor, fio: true }))];
  const amostra = (it: { cor: string; fio?: boolean }, lx: number, ly: number): void => {
    ctx.fillStyle = it.cor;
    if (it.fio) for (const dx of [0, 6]) ctx.fillRect(lx + dx, ly - 1, 4, 2);
    else ctx.fillRect(lx, ly - 5, 10, 10);
  };
  if (g.legenda && itensLegenda.length) {
    ctx.font = "12px system-ui, sans-serif";
    const lg = g.legenda;
    if (lg === "r" || lg === "l") {
      const lw = Math.min(w * 0.35, Math.max(...itensLegenda.map((i) => ctx.measureText(i.nome).width)) + 26);
      const lx = lg === "r" ? x + w - lw : x;
      itensLegenda.slice(0, Math.max(1, Math.floor(h / 18))).forEach((it, i) => {
        const ly = y + h / 2 - (Math.min(itensLegenda.length, Math.floor(h / 18)) * 18) / 2 + i * 18 + 9;
        amostra(it, lx, ly);
        ctx.fillStyle = cores.texto;
        ctx.textAlign = "left";
        ctx.fillText(textoCurto(ctx, it.nome, lw - 16), lx + 15, ly);
      });
      if (lg === "r") w -= lw + 8;
      else {
        x += lw + 8;
        w -= lw + 8;
      }
    } else {
      const total = itensLegenda.reduce((a, it) => a + ctx.measureText(it.nome).width + 26, 0);
      let lx = x + Math.max(0, (w - total) / 2);
      const ly = lg === "b" ? y + h - 8 : y + 8;
      for (const it of itensLegenda) {
        if (lx + 20 > x + w) break;
        amostra(it, lx, ly);
        ctx.fillStyle = cores.texto;
        ctx.textAlign = "left";
        ctx.fillText(it.nome, lx + 15, ly);
        lx += ctx.measureText(it.nome).width + 26;
      }
      if (lg === "b") h -= 22;
      else {
        y += 22;
        h -= 22;
      }
    }
  }

  // títulos dos eixos: deitado embaixo, em pé dos lados
  if (aceitaTitulos(g.tipo)) {
    const deitado = g.tipo === "barra";
    const [embaixo, esquerda] = deitado ? [g.tituloValores, g.tituloCategorias] : [g.tituloCategorias, g.tituloValores];
    const direita = d.series.some((s) => s.eixo2) ? g.tituloValores2 : undefined;
    ctx.fillStyle = cores.texto;
    ctx.font = "600 12px system-ui, sans-serif";
    ctx.textAlign = "center";
    if (embaixo) h -= 18;
    const emPe = (t: string, px: number): void => {
      ctx.save();
      ctx.translate(px, y + h / 2);
      ctx.rotate(-Math.PI / 2);
      ctx.fillText(textoCurto(ctx, t, h), 0, 0);
      ctx.restore();
    };
    if (esquerda) {
      emPe(esquerda, x + 7);
      x += 18;
      w -= 18;
    }
    if (direita) {
      emPe(direita, x + w - 7);
      w -= 18;
    }
    if (embaixo) ctx.fillText(textoCurto(ctx, embaixo, w), x + w / 2, y + h + 10);
  }

  const rotulos = !!g.rotulos && aceitaRotulos(g.tipo);
  if (g.tipo === "pizza") desenharPizza(ctx, d, { x, y, w, h }, cores, rotulos);
  else if (g.tipo === "dispersao" || g.tipo === "bolhas") desenharDispersao(ctx, g, d, { x, y, w, h }, cores, fmt, rotulos);
  else if (g.tipo === "radar") desenharRadar(ctx, d, { x, y, w, h }, cores, fmt, rotulos);
  else if (ehExtra(g.tipo)) desenharExtra(ctx, g, d, { x, y, w, h }, cores, fmt, { paleta: PALETA, textoCurto, escala: (min, max, zero) => escalaComLimites(g, min, max, zero) });
  else desenharEixos(ctx, g, d, { x, y, w, h }, cores, fmt);
  ctx.restore();
}

/** Rótulo de dados: o texto com um contorno da cor do fundo, para ler por cima de barras e linhas. */
function rotulo(ctx: CanvasRenderingContext2D, t: string, x: number, y: number, cores: CoresGrafico, alinhar: CanvasTextAlign = "center"): void {
  ctx.font = "11px system-ui, sans-serif";
  ctx.textAlign = alinhar;
  ctx.lineJoin = "round";
  ctx.lineWidth = 3;
  ctx.strokeStyle = cores.fundo;
  ctx.strokeText(t, x, y);
  ctx.fillStyle = cores.texto;
  ctx.fillText(t, x, y);
}

/** Linha de tendência de uma série: tracejada, na cor dela, com a equação e o R² perto do fim. */
function desenharTendencia(ctx: CanvasRenderingContext2D, s: SerieResolvida, xs: Array<number | null>, px: (x: number) => number, py: (y: number) => number, area: Retangulo, cores: CoresGrafico, fmt: Formatador, ordem: number, deitado = false): void {
  if (!s.tendencia) return;
  const c = calcularTendencia(s.tendencia, xs, s.valores, fmt(0.5).includes(",") ? "," : ".");
  if (!c) return;
  const usados = xs.filter((v, i): v is number => v !== null && (s.valores[i] ?? null) !== null);
  const [de, ate] = [Math.min(...usados), Math.max(...usados)];
  const pontos = c.pontos ?? Array.from({ length: 61 }, (_, i) => de + ((ate - de) * i) / 60).map((x) => ({ x, y: c.f!(x) }));
  const na = (p: { x: number; y: number }): [number, number] => (deitado ? [py(p.y), px(p.x)] : [px(p.x), py(p.y)]);
  ctx.save();
  ctx.beginPath();
  ctx.rect(area.x, area.y - 4, area.w, area.h + 4);
  ctx.clip();
  ctx.strokeStyle = s.cor;
  ctx.lineWidth = 2;
  ctx.setLineDash([6, 4]);
  ctx.beginPath();
  pontos.forEach((p, i) => (i ? ctx.lineTo(...na(p)) : ctx.moveTo(...na(p))));
  ctx.stroke();
  ctx.restore();
  const texto = [s.tendencia.equacao ? c.equacao : "", s.tendencia.r2 && c.r2 !== null ? `R² = ${String(Number(c.r2.toFixed(4))).replace(".", fmt(0.5).includes(",") ? "," : ".")}` : ""].filter(Boolean);
  // no alto da área, uma linha por texto: não some atrás das barras nem de outra série
  texto.forEach((t, i) => rotulo(ctx, t, area.x + area.w - 4, area.y + 8 + (ordem + i) * 14, cores, "right"));
}

function desenharPizza(ctx: CanvasRenderingContext2D, d: DadosGrafico, a: Retangulo, cores: CoresGrafico, todos: boolean): void {
  const s = d.series[0];
  if (!s) return;
  const raio = Math.max(10, Math.min(a.w, a.h) / 2 - 6);
  const cx = a.x + a.w / 2;
  const cy = a.y + a.h / 2;
  const fatias = fatiasDePizza(s.valores);
  fatias.forEach((f, i) => {
    if (f.fim <= f.ini) return;
    ctx.beginPath();
    ctx.moveTo(cx, cy);
    ctx.arc(cx, cy, raio, f.ini - Math.PI / 2, f.fim - Math.PI / 2);
    ctx.closePath();
    ctx.fillStyle = PALETA[i % PALETA.length]!;
    ctx.fill();
    ctx.strokeStyle = cores.fundo;
    ctx.lineWidth = 1.5;
    ctx.stroke();
    if (f.pct >= 0.05 || todos) {
      const m = (f.ini + f.fim) / 2 - Math.PI / 2;
      ctx.fillStyle = "#ffffff";
      ctx.font = "600 12px system-ui, sans-serif";
      ctx.textAlign = "center";
      ctx.fillText(`${Math.round(f.pct * 100)}%`, cx + Math.cos(m) * raio * 0.65, cy + Math.sin(m) * raio * 0.65);
    }
  });
}

function desenharDispersao(ctx: CanvasRenderingContext2D, g: Grafico, d: DadosGrafico, a: Retangulo, cores: CoresGrafico, fmt: Formatador, rotulos: boolean): void {
  const xs = d.series.flatMap((s) => (s.x ?? s.valores.map((_, i) => i + 1)).filter((v): v is number => v !== null));
  const ys = d.series.flatMap((s) => s.valores.filter((v): v is number => v !== null));
  if (!xs.length || !ys.length) return;
  const ex = escalaBonita(Math.min(...xs), Math.max(...xs), 6, false);
  const ey = escalaComLimites(g, Math.min(...ys), Math.max(...ys), false);
  ctx.font = "11px system-ui, sans-serif";
  const larguraY = Math.max(...ey.ticks.map((t) => ctx.measureText(fmt(t)).width)) + 8;
  const area = { x: a.x + larguraY, y: a.y + 6, w: a.w - larguraY - 8, h: a.h - 28 };
  // bolhas: folga do tamanho da maior, para não cortar as da borda
  const temBolhas = d.series.some((s) => s.tamanhos);
  const folga = temBolhas ? Math.max(6, Math.min(area.w, area.h) / 8) : 0;
  const px = (v: number): number => area.x + folga + ((v - ex.min) / (ex.max - ex.min || 1)) * (area.w - 2 * folga);
  const py = (v: number): number => area.y + area.h - folga - ((v - ey.min) / (ey.max - ey.min || 1)) * (area.h - 2 * folga);
  grade(ctx, ey.ticks.map(py), area, cores);
  ctx.fillStyle = cores.texto;
  ctx.textAlign = "right";
  for (const t of ey.ticks) ctx.fillText(fmt(t), area.x - 6, py(t));
  ctx.textAlign = "center";
  for (const t of ex.ticks) ctx.fillText(fmt(t), px(t), area.y + area.h + 12);
  // bolhas: a área é proporcional ao tamanho (o maior tem ~1/8 do lado menor do gráfico)
  let maiorTam = 0;
  for (const s of d.series) for (const t of s.tamanhos ?? []) if (t !== null && Math.abs(t) > maiorTam) maiorTam = Math.abs(t);
  const raioMax = Math.max(6, Math.min(area.w, area.h) / 8);
  // com limites à mão, os pontos de fora não aparecem
  const cabe = (v: number): boolean => v >= ey.min - 1e-9 && v <= ey.max + 1e-9;
  d.series.forEach((s) => {
    ctx.fillStyle = s.cor;
    s.valores.forEach((v, i) => {
      const xv = s.x?.[i] ?? i + 1;
      if (v === null || xv === null || !cabe(v)) return;
      const t = s.tamanhos?.[i];
      ctx.beginPath();
      if (s.tamanhos) {
        if (t === null || t === undefined || t <= 0 || !maiorTam) return;
        ctx.globalAlpha = 0.65;
        ctx.arc(px(xv), py(v), Math.max(2, raioMax * Math.sqrt(t / maiorTam)), 0, Math.PI * 2);
        ctx.fill();
        ctx.globalAlpha = 1;
        ctx.strokeStyle = s.cor;
        ctx.lineWidth = 1;
        ctx.stroke();
      } else {
        ctx.arc(px(xv), py(v), 4, 0, Math.PI * 2);
        ctx.fill();
      }
    });
  });
  let textos = 0;
  for (const s of d.series) {
    desenharTendencia(ctx, s, s.valores.map((_, i) => (s.x ? (s.x[i] ?? null) : i + 1)), px, py, area, cores, fmt, textos);
    textos += linhasDaTendencia(s);
  }
  if (!rotulos) return;
  for (const s of d.series) {
    s.valores.forEach((v, i) => {
      const xv = s.x ? s.x[i] : i + 1;
      const t = s.tamanhos?.[i];
      // na bolha, dentro dela; no ponto, logo acima
      if (v !== null && cabe(v) && xv !== null && xv !== undefined && (!s.tamanhos || (t && t > 0))) rotulo(ctx, fmt(v), px(xv), s.tamanhos ? py(v) : acima(py(v), area.y), cores);
    });
  }
}
/** Acima do ponto; se ali já é o título do gráfico, abaixo. */
const acima = (p: number, topo: number): number => (p - 11 < topo - 4 ? p + 13 : p - 11);
/** Quantas linhas de texto a tendência da série escreve. */
const linhasDaTendencia = (s: SerieResolvida): number => (s.tendencia ? (s.tendencia.equacao ? 1 : 0) + (s.tendencia.r2 ? 1 : 0) : 0);

/** Radar: um raio por categoria, a escala do centro para fora, uma linha fechada por série. */
function desenharRadar(ctx: CanvasRenderingContext2D, d: DadosGrafico, a: Retangulo, cores: CoresGrafico, fmt: Formatador, rotulos: boolean): void {
  const n = d.categorias.length;
  if (n < 3 || !d.series.length) return;
  let min = Infinity;
  let max = -Infinity;
  for (const s of d.series) for (const v of s.valores) if (v !== null) [min, max] = [Math.min(min, v), Math.max(max, v)];
  if (min === Infinity) return;
  const esc = escalaBonita(Math.min(0, min), max, 5, true);
  ctx.font = "11px system-ui, sans-serif";
  const margem = Math.min(80, Math.max(...d.categorias.map((c) => ctx.measureText(c).width)) + 10);
  const raio = Math.max(10, Math.min(a.w / 2 - margem, a.h / 2 - 18));
  const cx = a.x + a.w / 2;
  const cy = a.y + a.h / 2;
  const ang = (i: number): number => -Math.PI / 2 + (i * 2 * Math.PI) / n;
  const r = (v: number): number => ((v - esc.min) / (esc.max - esc.min || 1)) * raio;
  ctx.strokeStyle = cores.grade;
  ctx.lineWidth = 1;
  for (const t of esc.ticks) {
    ctx.beginPath();
    for (let i = 0; i <= n; i++) {
      const p = [cx + Math.cos(ang(i)) * r(t), cy + Math.sin(ang(i)) * r(t)] as const;
      if (i) ctx.lineTo(...p);
      else ctx.moveTo(...p);
    }
    ctx.stroke();
    ctx.fillStyle = cores.texto;
    ctx.textAlign = "right";
    ctx.fillText(fmt(t), cx - 3, cy - r(t));
  }
  for (let i = 0; i < n; i++) {
    ctx.beginPath();
    ctx.moveTo(cx, cy);
    ctx.lineTo(cx + Math.cos(ang(i)) * raio, cy + Math.sin(ang(i)) * raio);
    ctx.stroke();
    const c = Math.cos(ang(i));
    ctx.textAlign = Math.abs(c) < 0.2 ? "center" : c > 0 ? "left" : "right";
    ctx.fillStyle = cores.texto;
    ctx.fillText(textoCurto(ctx, d.categorias[i]!, margem - 6), cx + c * (raio + 8), cy + Math.sin(ang(i)) * (raio + 10));
  }
  for (const s of d.series) {
    ctx.strokeStyle = s.cor;
    ctx.fillStyle = s.cor;
    ctx.lineWidth = 2;
    ctx.beginPath();
    let primeiro = true;
    s.valores.slice(0, n).forEach((v, i) => {
      if (v === null) return;
      const p = [cx + Math.cos(ang(i)) * r(v), cy + Math.sin(ang(i)) * r(v)] as const;
      if (primeiro) ctx.moveTo(...p);
      else ctx.lineTo(...p);
      primeiro = false;
    });
    ctx.closePath();
    ctx.stroke();
    s.valores.slice(0, n).forEach((v, i) => {
      if (v === null) return;
      ctx.beginPath();
      ctx.arc(cx + Math.cos(ang(i)) * r(v), cy + Math.sin(ang(i)) * r(v), 3, 0, Math.PI * 2);
      ctx.fill();
    });
  }
  if (rotulos) for (const s of d.series) s.valores.slice(0, n).forEach((v, i) => v !== null && rotulo(ctx, fmt(v), cx + Math.cos(ang(i)) * (r(v) + 10), cy + Math.sin(ang(i)) * (r(v) + 10), cores));
}

/** Cascata: cada valor sobe ou desce a partir do total acumulado até ali. */
export function degrausDaCascata(valores: Array<number | null>): Array<{ ini: number; fim: number } | null> {
  let total = 0;
  return valores.map((v) => {
    if (v === null) return null;
    const ini = total;
    total += v;
    return { ini, fim: total };
  });
}

function grade(ctx: CanvasRenderingContext2D, ys: number[], a: Retangulo, cores: CoresGrafico): void {
  ctx.strokeStyle = cores.grade;
  ctx.lineWidth = 1;
  for (const y of ys) {
    ctx.beginPath();
    ctx.moveTo(a.x, Math.round(y) + 0.5);
    ctx.lineTo(a.x + a.w, Math.round(y) + 0.5);
    ctx.stroke();
  }
}

function desenharEixos(ctx: CanvasRenderingContext2D, g: Grafico, d: DadosGrafico, a: Retangulo, cores: CoresGrafico, fmt: Formatador): void {
  const n = d.categorias.length;
  if (!n || !d.series.length) return;
  const horizontal = g.tipo === "barra";
  const empilha = g.empilhado && (g.tipo === "coluna" || g.tipo === "barra" || g.tipo === "area");
  const degraus = g.tipo === "cascata" ? degrausDaCascata(d.series[0]?.valores ?? []) : null;
  const extremos = (series: SerieResolvida[]): [number, number] => {
    let min = Infinity;
    let max = -Infinity;
    if (degraus) for (const dg of degraus) if (dg) [min, max] = [Math.min(min, dg.ini, dg.fim), Math.max(max, dg.ini, dg.fim)];
    for (let i = 0; i < n && !degraus; i++) {
      let pos = 0;
      let neg = 0;
      for (const s of series) {
        const v = s.valores[i];
        if (v === null || v === undefined) continue;
        if (empilha) {
          if (v >= 0) pos += v;
          else neg += v;
        } else {
          min = Math.min(min, v);
          max = Math.max(max, v);
        }
      }
      if (empilha) {
        min = Math.min(min, neg);
        max = Math.max(max, pos);
      }
    }
    return [min, max];
  };
  const segundas = d.series.filter((s) => s.eixo2);
  let [min, max] = extremos(d.series.filter((s) => !s.eixo2));
  const [min2, max2] = segundas.length ? extremos(segundas) : [Infinity, -Infinity];
  if (min === Infinity && min2 === Infinity) return;
  if (min === Infinity) [min, max] = [0, 1]; // só o segundo eixo tem números
  const esc = escalaComLimites(g, min, max, g.tipo !== "linha");
  const esc2 = min2 === Infinity ? null : escalaComLimites({}, min2, max2, g.tipo !== "linha");
  ctx.font = "11px system-ui, sans-serif";
  const rotulosCat = d.categorias;
  const larguraTick = Math.max(...esc.ticks.map((t) => ctx.measureText(fmt(t)).width));
  const larguraTick2 = esc2 ? Math.max(...esc2.ticks.map((t) => ctx.measureText(fmt(t)).width)) + 8 : 0;
  const larguraCat = Math.min(a.w * 0.3, Math.max(...rotulosCat.map((c) => ctx.measureText(c).width)));
  // tabela de dados: uma linha por série embaixo do gráfico (sem altura para ela e para o gráfico, não entra)
  const LINHA = 16;
  const alturaTabela = (d.series.length + 1) * LINHA + 2;
  const tabela = !!g.tabela && aceitaTabela(g.tipo) && a.h - alturaTabela - 28 >= 40;
  const larguraNomes = tabela ? Math.min(a.w * 0.3, Math.max(...d.series.map((s) => ctx.measureText(s.nome).width)) + 20) : 0;
  const esquerda = Math.max(horizontal ? larguraCat : larguraTick, larguraNomes - 8);
  // na vertical, o cabeçalho da tabela faz o papel dos rótulos das categorias
  const area = { x: a.x + esquerda + 8, y: a.y + 6, w: a.w - esquerda - 16 - larguraTick2, h: a.h - 28 - (tabela ? alturaTabela - (horizontal ? 0 : 18) : 0) };
  const naEscala = (e: Escala) => (v: number): number => (horizontal ? area.x + ((v - e.min) / (e.max - e.min)) * area.w : area.y + area.h - ((v - e.min) / (e.max - e.min)) * area.h);
  const val = naEscala(esc);
  const val2 = esc2 ? naEscala(esc2) : val;
  /** Onde fica um valor da série, no eixo dela; e o começo das barras (o zero, ou a borda mais próxima dele). */
  const valDe = (s: SerieResolvida): ((v: number) => number) => (s.eixo2 ? val2 : val);
  const zeroDe = (s: SerieResolvida): number => ((e) => Math.max(e.min, Math.min(0, e.max)))((s.eixo2 && esc2) || esc);
  // grade e rótulos do eixo de valores
  ctx.strokeStyle = cores.grade;
  ctx.fillStyle = cores.texto;
  ctx.lineWidth = 1;
  for (const t of esc.ticks) {
    const p = val(t);
    ctx.beginPath();
    if (horizontal) {
      ctx.moveTo(Math.round(p) + 0.5, area.y);
      ctx.lineTo(Math.round(p) + 0.5, area.y + area.h);
    } else {
      ctx.moveTo(area.x, Math.round(p) + 0.5);
      ctx.lineTo(area.x + area.w, Math.round(p) + 0.5);
    }
    ctx.stroke();
    ctx.textAlign = horizontal ? "center" : "right";
    if (horizontal) ctx.fillText(fmt(t), p, area.y + area.h + 12);
    else ctx.fillText(fmt(t), area.x - 6, p);
  }
  if (esc2) {
    ctx.textAlign = "left";
    for (const t of esc2.ticks) ctx.fillText(fmt(t), area.x + area.w + 6, val2(t));
  }
  // eixo das categorias
  const banda = (horizontal ? area.h : area.w) / n;
  const passoRotulo = Math.max(1, Math.ceil((horizontal ? 16 : Math.max(...rotulosCat.map((c) => ctx.measureText(c).width)) + 8) / banda));
  ctx.fillStyle = cores.texto;
  if (tabela) desenharTabela();
  rotulosCat.forEach((c, i) => {
    if (i % passoRotulo || (tabela && !horizontal)) return;
    if (horizontal) {
      ctx.textAlign = "right";
      ctx.fillText(textoCurto(ctx, c, larguraCat), area.x - 6, area.y + area.h - (i + 0.5) * banda);
    } else {
      ctx.textAlign = "center";
      ctx.fillText(textoCurto(ctx, c, banda * passoRotulo - 4), area.x + (i + 0.5) * banda, area.y + area.h + 12);
    }
  });
  ctx.strokeStyle = cores.texto;
  const zero = val(Math.max(esc.min, Math.min(0, esc.max)));
  ctx.beginPath();
  if (horizontal) {
    ctx.moveTo(Math.round(zero) + 0.5, area.y);
    ctx.lineTo(Math.round(zero) + 0.5, area.y + area.h);
  } else {
    ctx.moveTo(area.x, Math.round(zero) + 0.5);
    ctx.lineTo(area.x + area.w, Math.round(zero) + 0.5);
  }
  ctx.stroke();

  const centro = (i: number): number => (horizontal ? area.y + area.h - (i + 0.5) * banda : area.x + (i + 0.5) * banda);
  // limites à mão podem deixar valores fora: o desenho fica dentro da área do gráfico
  ctx.save();
  ctx.beginPath();
  ctx.rect(area.x, area.y - 4, area.w, area.h + 4);
  ctx.clip();
  try {
    desenharSeries();
  } finally {
    ctx.restore();
  }
  let textos = 0;
  for (const s of d.series) {
    if (!s.tendencia) continue;
    desenharTendencia(ctx, s, s.valores.map((_, i) => i + 1), (x) => centro(x - 1), valDe(s), area, cores, fmt, textos, horizontal);
    textos += linhasDaTendencia(s);
  }
  if (g.rotulos && aceitaRotulos(g.tipo)) desenharRotulos();

  /** Uma coluna por categoria, uma linha por série, com a cor dela ao lado do nome. */
  function desenharTabela(): void {
    const topo = area.y + area.h + (horizontal ? 24 : 0);
    const nomes = area.x - larguraNomes;
    const col = area.w / n;
    const fio = (x1: number, y1: number, x2: number, y2: number): void => {
      ctx.beginPath();
      ctx.moveTo(Math.round(x1) + 0.5, Math.round(y1) + 0.5);
      ctx.lineTo(Math.round(x2) + 0.5, Math.round(y2) + 0.5);
      ctx.stroke();
    };
    ctx.save();
    ctx.strokeStyle = cores.grade;
    ctx.lineWidth = 1;
    const fim = topo + (d.series.length + 1) * LINHA;
    if (horizontal) fio(area.x, topo, area.x + area.w, topo);
    for (let k = 1; k <= d.series.length + 1; k++) fio(nomes, topo + k * LINHA, area.x + area.w, topo + k * LINHA);
    fio(nomes, topo + LINHA, nomes, fim);
    for (let i = 0; i <= n; i++) if (i === n || col >= 8 || i === 0) fio(area.x + i * col, topo, area.x + i * col, fim);
    ctx.fillStyle = cores.texto;
    ctx.textAlign = "center";
    const escrever = (t: string, i: number, k: number): void => {
      if (t && col >= 14) ctx.fillText(textoCurto(ctx, t, col - 4), area.x + (i + 0.5) * col, topo + (k + 0.5) * LINHA + 1);
    };
    rotulosCat.forEach((c, i) => escrever(c, i, 0));
    d.series.forEach((s, k) => {
      const y = topo + (k + 1.5) * LINHA + 1;
      ctx.fillStyle = s.cor;
      ctx.fillRect(nomes + 4, y - 4, 8, 8);
      ctx.fillStyle = cores.texto;
      ctx.textAlign = "left";
      ctx.fillText(textoCurto(ctx, s.nome, larguraNomes - 20), nomes + 16, y);
      ctx.textAlign = "center";
      s.valores.forEach((v, i) => v !== null && escrever(fmt(v), i, k + 1));
    });
    ctx.restore();
  }

  /** O valor de cada ponto: na ponta das barras, no meio das empilhadas, acima das linhas. */
  function desenharRotulos(): void {
    const dentro = (p: number): boolean => (horizontal ? p >= area.x - 1 && p <= area.x + area.w + 1 : p >= area.y - 1 && p <= area.y + area.h + 1);
    const colunasDe = (s2: boolean): SerieResolvida[] => d.series.filter((s) => !!s.eixo2 === s2 && ["coluna", "barra"].includes(tipoDe(s)));
    for (const s of d.series) {
      const irmas = colunasDe(!!s.eixo2);
      const k = irmas.indexOf(s);
      const onde = valDe(s);
      s.valores.forEach((v, i) => {
        if (v === null) return;
        const dg = degraus?.[i];
        const somadas = empilha ? d.series.slice(0, d.series.indexOf(s)).filter((x) => !!x.eixo2 === !!s.eixo2).reduce((t, x) => ((q) => (g.tipo === "area" || (q >= 0) === (v >= 0) ? t + q : t))(x.valores[i] ?? 0), 0) : 0;
        const p = dg ? onde(Math.max(dg.ini, dg.fim)) : onde(somadas + (empilha && k >= 0 ? v / 2 : v));
        if (!dentro(p)) return;
        const grupo = banda / 1.5;
        const off = k < 0 || empilha || dg ? 0 : -grupo / 2 + (k + 0.5) * (grupo / irmas.length);
        const longe = empilha && k >= 0 ? 0 : v < 0 && k >= 0 && !dg ? -1 : 1;
        if (horizontal) rotulo(ctx, fmt(v), p + longe * 5, centro(i) - off, cores, longe === 0 ? "center" : longe > 0 ? "left" : "right");
        else rotulo(ctx, fmt(v), centro(i) + off, k >= 0 || dg ? p - longe * 8 : acima(p, area.y), cores);
      });
    }
  }
  function tipoDe(s: SerieResolvida): string {
    // combinação: cada série no seu tipo; nos outros, todas no tipo do gráfico
    return g.tipo === "combinacao" ? (s.tipoSerie ?? "coluna") : g.tipo;
  }
  function desenharSeries(): void {
  if (degraus) {
    // cascata: barra flutuante de um total ao outro; um fio liga o fim de uma ao começo da próxima
    const larg = banda / 1.5;
    let ultimo: number | null = null;
    degraus.forEach((dg, i) => {
      if (!dg) return;
      ctx.fillStyle = dg.fim >= dg.ini ? PALETA[0]! : PALETA[1]!;
      const [a0, a1] = [val(dg.ini), val(dg.fim)];
      ctx.fillRect(centro(i) - larg / 2, Math.min(a0, a1), larg, Math.max(1, Math.abs(a1 - a0)));
      if (ultimo !== null) {
        ctx.strokeStyle = cores.borda;
        ctx.lineWidth = 1;
        ctx.beginPath();
        ctx.moveTo(centro(ultimo) + larg / 2, Math.round(a0) + 0.5);
        ctx.lineTo(centro(i) - larg / 2, Math.round(a0) + 0.5);
        ctx.stroke();
      }
      ultimo = i;
    });
    return;
  }
  // as do segundo eixo por cima das do primeiro, como no Excel
  for (const segundo of esc2 ? [false, true] : [false]) desenharGrupo(d.series.filter((s) => !!s.eixo2 === segundo));
  }
  function desenharGrupo(series: SerieResolvida[]): void {
  const deColuna = series.filter((s) => ["coluna", "barra"].includes(tipoDe(s)));
  const deLinha = series.filter((s) => tipoDe(s) === "linha");
  const ns = deColuna.length;
  if (ns) {
    const grupo = banda / (1 + 0.5);
    const larg = empilha ? grupo : grupo / ns;
    for (let i = 0; i < n; i++) {
      let pos = 0;
      let neg = 0;
      deColuna.forEach((s, k) => {
        const v = s.valores[i];
        if (v === null || v === undefined) return;
        const ini = empilha ? (v >= 0 ? pos : neg) : 0;
        const fim = ini + v;
        if (empilha) {
          if (v >= 0) pos = fim;
          else neg = fim;
        }
        const a0 = valDe(s)(empilha ? ini : zeroDe(s));
        const a1 = valDe(s)(empilha ? fim : v);
        const off = empilha ? -grupo / 2 : -grupo / 2 + k * larg;
        ctx.fillStyle = s.cor;
        if (horizontal) ctx.fillRect(Math.min(a0, a1), centro(i) - off - larg, Math.abs(a1 - a0), larg);
        else ctx.fillRect(centro(i) + off, Math.min(a0, a1), larg, Math.abs(a1 - a0));
      });
    }
  }
  if (deLinha.length) {
    for (const s of deLinha) {
      ctx.strokeStyle = s.cor;
      ctx.fillStyle = s.cor;
      ctx.lineWidth = 2.2;
      ctx.beginPath();
      let inicio = true;
      s.valores.forEach((v, i) => {
        if (v === null) {
          inicio = true;
          return;
        }
        const px = centro(i);
        const py = valDe(s)(v);
        if (inicio) ctx.moveTo(px, py);
        else ctx.lineTo(px, py);
        inicio = false;
      });
      ctx.stroke();
      s.valores.forEach((v, i) => {
        if (v === null) return;
        ctx.beginPath();
        ctx.arc(centro(i), valDe(s)(v), 3.5, 0, Math.PI * 2);
        ctx.fill();
      });
    }
  }
  if (g.tipo === "area") {
    const base = new Array<number>(n).fill(0);
    series.forEach((s) => {
      const val = valDe(s);
      const topo = s.valores.map((v, i) => (empilha ? base[i]! + (v ?? 0) : (v ?? 0)));
      ctx.beginPath();
      topo.forEach((v, i) => (i ? ctx.lineTo(centro(i), val(v)) : ctx.moveTo(centro(i), val(v))));
      for (let i = n - 1; i >= 0; i--) ctx.lineTo(centro(i), val(empilha ? base[i]! : 0));
      ctx.closePath();
      ctx.globalAlpha = empilha ? 0.9 : 0.65;
      ctx.fillStyle = s.cor;
      ctx.fill();
      ctx.globalAlpha = 1;
      ctx.strokeStyle = s.cor;
      ctx.lineWidth = 2;
      ctx.beginPath();
      topo.forEach((v, i) => (i ? ctx.lineTo(centro(i), val(v)) : ctx.moveTo(centro(i), val(v))));
      ctx.stroke();
      if (empilha) topo.forEach((v, i) => (base[i] = v));
    });
  }
  }
}

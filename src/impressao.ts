/** Impressão: monta uma página HTML com a aba (ou a área de impressão) para o navegador imprimir ou salvar em PDF. */
import { daDireita } from "./formas";
import { PAPEIS, PAPEL_PADRAO } from "./papel";
import { cssDeCabecalhoRodape } from "./cabecalho";
import type { Aba, Borda, ConfigImpressao, Estilo, Intervalo } from "./model";
export type { ConfigImpressao } from "./model";
import { chave } from "./model";
import type { Efeito } from "./condicional";
import { pilhaDeFonte } from "./fontes";
import { ancoraDePosicao, posicaoAbsoluta } from "./grafico";
import { lerFormas, retanguloDaForma } from "./formas";
import { lerSparklines } from "./sparklines";

/** Gráfico ou imagem já convertido em imagem, ancorado como na planilha (célula + deslocamento em px). */
export interface ObjetoImpresso {
  l: number;
  c: number;
  dx: number;
  dy: number;
  largura: number;
  altura: number;
  src: string;
}

const esc = (s: string): string =>
  s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

const cssBorda = (b: Borda | undefined): string | null => {
  if (!b) return null;
  const larg = b.estilo === "thick" ? 3 : b.estilo === "medium" || b.estilo.startsWith("medium") ? 2 : 1;
  const tipo = b.estilo === "double" ? "double" : b.estilo.includes("dash") ? "dashed" : b.estilo === "dotted" || b.estilo === "hair" ? "dotted" : "solid";
  return `${b.estilo === "double" ? 3 : larg}px ${tipo} ${b.cor || "#000"}`;
};

/** Parte usada da aba (ou a área de impressão), já sem passar do que existe. */
export function intervaloDeImpressao(aba: Aba, cfg: ConfigImpressao = {}): Intervalo | null {
  if (cfg.area) return cfg.area;
  let l2 = -1, c2 = -1;
  for (const [k, cel] of aba.celulas) {
    if (cel.valor === null && !cel.texto) continue;
    const i = k.indexOf(",");
    const l = +k.slice(0, i), c = +k.slice(i + 1);
    if (l > l2) l2 = l;
    if (c > c2) c2 = c;
  }
  for (const m of aba.mesclagens) {
    if (m.l2 > l2 && l2 >= m.l1) l2 = m.l2;
    if (m.c2 > c2 && c2 >= m.c1) c2 = m.c2;
  }
  // gráficos e imagens também contam como "usado" (como no Excel)
  for (const o of [...(aba.graficos ?? []), ...(aba.imagens ?? [])]) {
    const pos = posicaoAbsoluta(aba, o);
    const fim = ancoraDePosicao(aba, pos.x + o.largura, pos.y + o.altura);
    if (fim.l > l2) l2 = fim.l;
    if (fim.c > c2) c2 = fim.c;
  }
  for (const f of lerFormas(aba.preservado?.formas ?? [], [])) {
    const r = retanguloDaForma(aba, f);
    const fim = ancoraDePosicao(aba, r.x + r.w, r.y + r.h);
    // a borda que encosta na divisa ainda é da célula anterior
    l2 = Math.max(l2, fim.dy > 0.5 ? fim.l : fim.l - 1);
    c2 = Math.max(c2, fim.dx > 0.5 ? fim.c : fim.c - 1);
  }
  for (const g of lerSparklines(aba.preservado?.sparklines ?? [], [])) {
    for (const s of g.itens) {
      l2 = Math.max(l2, s.l);
      c2 = Math.max(c2, s.c);
    }
  }
  return l2 < 0 ? null : { l1: 0, c1: 0, l2, c2 };
}

/** Largura e altura que cabem numa página (px a 96 dpi) e a escala do "ajustar à largura". */
function folhaUtil(aba: Aba, cfg: ConfigImpressao, r: Intervalo): { larg: number; alt: number; escala: number } {
  const m = cfg.margens ?? { esq: 0.7, dir: 0.7, cima: 0.75, baixo: 0.75 };
  const folha = PAPEIS[cfg.papel ?? PAPEL_PADRAO];
  const [w, h] = cfg.paisagem ? [folha.alt, folha.larg] : [folha.larg, folha.alt];
  const larg = (w - m.esq - m.dir) * 96;
  let total = 0;
  for (let c = r.c1; c <= r.c2; c++) if (!aba.ocultaColunas.has(c)) total += aba.largurasColunas.get(c) ?? aba.larguraPadrao;
  return { larg, alt: (h - m.cima - m.baixo) * 96, escala: cfg.ajustarLargura && total > larg ? larg / total : 1 };
}

/** Colunas de cada página lado a lado: quebra nas manuais e onde a largura do papel acaba (como o Excel). */
export function paginasDeColunas(aba: Aba, cfg: ConfigImpressao, r: Intervalo): number[][] {
  const { larg, escala } = folhaUtil(aba, cfg, r);
  const manuais = new Set(aba.preservado?.quebrasColunas ?? []);
  const blocos: number[][] = [[]];
  let usada = 0;
  for (let c = r.c1; c <= r.c2; c++) {
    if (aba.ocultaColunas.has(c)) continue;
    const w = (aba.largurasColunas.get(c) ?? aba.larguraPadrao) * escala;
    if (blocos.at(-1)!.length && (manuais.has(c) || usada + w > larg + 0.5)) {
      blocos.push([]);
      usada = 0;
    }
    blocos.at(-1)!.push(c);
    usada += w;
  }
  return blocos;
}

/** Onde cada página começa: as quebras manuais e as automáticas. As de linha são as que o papel daria (o navegador pode variar um pouco). */
export function paginasDaAba(aba: Aba, cfg: ConfigImpressao = {}): { area: Intervalo; linhas: number[]; colunas: number[] } | null {
  const area = intervaloDeImpressao(aba, cfg);
  if (!area) return null;
  const { alt, escala } = folhaUtil(aba, cfg, area);
  const altura = (l: number): number => (aba.ocultaLinhas.has(l) ? 0 : (aba.alturasLinhas.get(l) ?? aba.alturaPadrao) * escala);
  const rep = cfg.repetirLinhas;
  let cabecalho = 0;
  if (rep) for (let l = rep.l1; l <= rep.l2; l++) cabecalho += altura(l);
  const manuais = new Set(aba.preservado?.quebrasLinhas ?? []);
  const linhas: number[] = [];
  let usada = 0;
  for (let l = area.l1; l <= area.l2; l++) {
    const h = altura(l);
    if (l > area.l1 && h > 0 && (manuais.has(l) || (usada > 0 && usada + h > alt + 0.5))) {
      linhas.push(l);
      usada = cabecalho;
    }
    usada += h;
  }
  return { area, linhas, colunas: paginasDeColunas(aba, cfg, area).slice(1).map((b) => b[0]!) };
}

/** Página HTML completa para imprimir. `efeito` traz o que tabelas e formatação condicional mudam. */
export function htmlDeImpressao(
  aba: Aba, estilos: Estilo[], cfg: ConfigImpressao = {}, efeito?: (l: number, c: number) => Efeito | null,
  objetos: ObjetoImpresso[] = [],
  contexto: { arquivo?: string | undefined; agora?: Date } = {},
): string {
  const r = intervaloDeImpressao(aba, cfg);
  const m = cfg.margens ?? { esq: 0.7, dir: 0.7, cima: 0.75, baixo: 0.75 };
  const ctxCab = { arquivo: contexto.arquivo, aba: aba.nome, agora: contexto.agora ?? new Date() };
  // cabeçalho e rodapé nas margens da página (caixas de margem do CSS: Chrome e Edge; Firefox ainda ignora)
  const faixas = cssDeCabecalhoRodape(cfg, ctxCab);
  const pagina = `@page{size:${PAPEIS[cfg.papel ?? PAPEL_PADRAO].css} ${cfg.paisagem ? "landscape" : "portrait"};margin:${m.cima}in ${m.dir}in ${m.baixo}in ${m.esq}in;${faixas.dentro}}${faixas.fora}`;
  const cabeca = `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${esc(aba.nome)}</title><style>${pagina}
body{margin:0;-webkit-print-color-adjust:exact;print-color-adjust:exact}
table{border-collapse:collapse;table-layout:fixed}
td{overflow:hidden;padding:0 3px;box-sizing:border-box;font-size:11pt;vertical-align:bottom;white-space:nowrap}
${aba.mostrarGrade ? "td{outline:0.5px solid #d4d4d4;outline-offset:-0.5px}" : ""}
thead{display:table-header-group}
</style></head><body>`;
  if (!r) return `${cabeca}</body></html>`;

  const colunas: number[] = [];
  for (let c = r.c1; c <= r.c2; c++) if (!aba.ocultaColunas.has(c)) colunas.push(c);
  const largura = (c: number): number => aba.largurasColunas.get(c) ?? aba.larguraPadrao;
  const { escala } = folhaUtil(aba, cfg, r);

  // mesclagens: a 1ª célula da mesclagem em cada faixa de colunas (separadas pelas quebras) recebe colspan/rowspan
  // contando só as colunas daquela faixa; o texto fica onde está a âncora; as outras células somem
  const mesclaDe = new Map<string, (typeof aba.mesclagens)[number]>();
  for (const mg of aba.mesclagens) for (let l = mg.l1; l <= mg.l2; l++) for (let c = mg.c1; c <= mg.c2; c++) mesclaDe.set(chave(l, c), mg);
  const linhasVisiveis = (mg: (typeof aba.mesclagens)[number]): number => {
    let rs = 0;
    for (let l = mg.l1; l <= mg.l2; l++) if (!aba.ocultaLinhas.has(l)) rs++;
    return rs;
  };

  // quebras de página manuais (Layout → Quebras no Excel): linha nova começa página; coluna nova divide a tabela
  const quebrasL = new Set((aba.preservado?.quebrasLinhas ?? []).filter((l) => l > r.l1 && l <= r.l2));
  const blocos = paginasDeColunas(aba, cfg, r);

  const linha = (l: number, cols: number[] = colunas, quebra = false): string => {
    const alt = aba.alturasLinhas.get(l) ?? aba.alturaPadrao;
    let h = `<tr style="height:${alt}px${quebra ? ";break-before:page;page-break-before:always" : ""}">`;
    for (const c of cols) {
      const k = chave(l, c);
      const mg = mesclaDe.get(k);
      let span = "";
      let cel = aba.celulas.get(k);
      if (mg) {
        const primeira = cols.find((x) => x >= mg.c1 && x <= mg.c2);
        if (l !== mg.l1 || c !== primeira) continue;
        const cs = cols.filter((x) => x >= mg.c1 && x <= mg.c2).length;
        const rs = linhasVisiveis(mg);
        span = `${cs > 1 ? ` colspan="${cs}"` : ""}${rs > 1 ? ` rowspan="${rs}"` : ""}`;
        // pedaço da mesclagem depois da quebra: sem o texto, com o formato da âncora
        if (c !== mg.c1) {
          const ancora = aba.celulas.get(chave(mg.l1, mg.c1));
          cel = ancora ? { ...ancora, valor: null, texto: "" } : undefined;
        }
      }
      const est = cel ? estilos[cel.estilo] : undefined;
      const ef = efeito?.(l, c) ?? null;
      const css: string[] = [];
      if (est) {
        css.push(`font-family:${pilhaDeFonte(est.fonte)}`.replace(/"/g, "'"), `font-size:${est.posicao ? Math.round(est.tamanho * 6.5) / 10 : est.tamanho}pt`);
        if (!est.corAutomatica) css.push(`color:${est.cor}`);
        if (est.quebra) css.push("white-space:normal;word-wrap:break-word");
        if (est.recuo) css.push(`padding-${est.alinhamentoH === "right" ? "right" : "left"}:${est.recuo * 9 + 3}px`);
        css.push(`vertical-align:${est.posicao === "sobrescrito" ? "top" : est.alinhamentoV === "center" ? "middle" : est.alinhamentoV}`);
      }
      const negrito = ef?.negrito ?? est?.negrito;
      const italico = ef?.italico ?? est?.italico;
      const sub = ef?.sublinhado ?? est?.sublinhado;
      const tach = ef?.tachado ?? est?.tachado;
      if (negrito) css.push("font-weight:bold");
      if (italico) css.push("font-style:italic");
      if (sub || tach) css.push(`text-decoration:${[sub ? "underline" : "", tach ? "line-through" : ""].join(" ").trim()}${sub && est?.sublinhadoDuplo && !tach ? " double" : ""}`);
      if (ef?.cor) css.push(`color:${ef.cor}`);
      const fundo = ef?.fundo ?? est?.fundo;
      if (fundo) css.push(`background:${fundo}`);
      let al = est?.alinhamentoH ?? "general";
      if (al === "general") al = typeof cel?.valor === "number" ? "right" : typeof cel?.valor === "boolean" || cel?.erro ? "center" : daDireita(cel?.texto ?? "") ? "right" : "left";
      if (al !== "left" || aba.direitaParaEsquerda) css.push(`text-align:${al === "fill" ? "left" : al}`);
      const lados = { esq: "left", dir: "right", cima: "top", baixo: "bottom" } as const;
      for (const lado of ["esq", "dir", "cima", "baixo"] as const) {
        const b = cssBorda(ef?.bordas?.[lado] ?? est?.bordas[lado]);
        if (b) css.push(`border-${lados[lado]}:${b}`);
      }
      const texto = ef?.esconderValor ? "" : est?.caixa && typeof cel?.valor === "boolean" ? (cel.valor ? "☑" : "☐") : (cel?.texto ?? "");
      // no papel só ficam o texto de lado (±90°) e o empilhado; os ângulos intermediários saem na horizontal.
      // A rotação vai num <span>, para não girar também o fundo e as bordas da célula.
      const r = est?.rotacao;
      const interno = r === 90 ? `<span style="display:inline-block;writing-mode:vertical-rl;transform:rotate(180deg)">${esc(texto)}</span>`
        : r === -90 ? `<span style="display:inline-block;writing-mode:vertical-rl">${esc(texto)}</span>`
        : r === 255 ? `<span style="display:inline-block;writing-mode:vertical-rl;text-orientation:upright">${esc(texto)}</span>`
        : esc(texto);
      h += `<td${span}${css.length ? ` style="${esc(css.join(";"))}"` : ""}>${interno}</td>`;
    }
    return `${h}</tr>`;
  };

  const rep = cfg.repetirLinhas;
  const montar = (cols: number[]): { thead: string; corpo: string } => {
    let thead = "";
    let corpo = "";
    let quebraPendente = false;
    for (let l = r.l1; l <= r.l2; l++) {
      if (quebrasL.has(l)) quebraPendente = true;
      if (aba.ocultaLinhas.has(l)) continue;
      if (rep && l >= rep.l1 && l <= rep.l2) thead += linha(l, cols);
      else {
        corpo += linha(l, cols, quebraPendente && corpo !== "");
        quebraPendente = false;
      }
    }
    // linhas repetidas fora da área também entram no cabeçalho
    if (rep && (rep.l2 < r.l1 || rep.l1 > r.l2)) {
      thead = "";
      for (let l = rep.l1; l <= rep.l2; l++) if (!aba.ocultaLinhas.has(l)) thead += linha(l, cols);
    }
    return { thead, corpo };
  };
  const dir = aba.direitaParaEsquerda ? ' dir="rtl"' : "";
  const { thead, corpo } = montar(blocos[0]!);
  const largBloco = (cols: number[]): number => cols.reduce((s, c) => s + largura(c), 0);
  const cols = blocos[0]!.map((c) => `<col style="width:${largura(c)}px">`).join("");
  const zoom = escala < 1 ? ` style="zoom:${escala.toFixed(4)}"` : "";

  // gráficos e imagens: posição na página = posição na planilha menos a do canto dela
  const altTotal = (de: number, ate: number): number => {
    let h = 0;
    for (let l = de; l <= ate; l++) if (!aba.ocultaLinhas.has(l)) h += aba.alturasLinhas.get(l) ?? aba.alturaPadrao;
    return h;
  };
  const altCab = rep && (rep.l2 < r.l1 || rep.l1 > r.l2) ? altTotal(rep.l1, rep.l2) : 0;
  const altArea = altTotal(r.l1, r.l2);
  const flutuantesDe = (bloco: number[]): string => {
    let flutuantes = "";
    if (!objetos.length || !bloco.length) return flutuantes;
    const canto = posicaoAbsoluta(aba, { l: r.l1, c: bloco[0]!, dx: 0, dy: 0 });
    for (const o of objetos) {
      const pos = posicaoAbsoluta(aba, o);
      const x = pos.x - canto.x;
      const y = pos.y - canto.y + altCab;
      if (x + o.largura <= 0 || y + o.altura <= 0 || x >= largBloco(bloco) || y >= altArea + altCab) continue;
      flutuantes += `<img alt="" src="${esc(o.src)}" style="position:absolute;${aba.direitaParaEsquerda ? "right" : "left"}:${Math.round(x)}px;top:${Math.round(y)}px;width:${Math.round(o.largura)}px;height:${Math.round(o.altura)}px">`;
    }
    return flutuantes;
  };
  const tabela = `<table${dir}><colgroup>${cols}</colgroup>${thead ? `<thead>${thead}</thead>` : ""}<tbody>${corpo}</tbody></table>`;
  const flutuantes = flutuantesDe(blocos[0]!);
  const envolta = flutuantes ? `<div style="position:relative;width:${largBloco(blocos[0]!)}px;overflow:hidden">${tabela}${flutuantes}</div>` : tabela;
  // as outras faixas de colunas saem em páginas seguintes
  let resto = "";
  for (const b of blocos.slice(1)) {
    const m2 = montar(b);
    const fl = flutuantesDe(b);
    const quebra = "break-before:page;page-break-before:always";
    const t2 = `<table${dir}${fl ? "" : ` style="${quebra}"`}><colgroup>${b.map((c) => `<col style="width:${largura(c)}px">`).join("")}</colgroup>${m2.thead ? `<thead>${m2.thead}</thead>` : ""}<tbody>${m2.corpo}</tbody></table>`;
    resto += fl ? `<div style="position:relative;width:${largBloco(b)}px;overflow:hidden;${quebra}">${t2}${fl}</div>` : t2;
  }
  return `${cabeca}<div${zoom}>${envolta}${resto}</div></body></html>`;
}

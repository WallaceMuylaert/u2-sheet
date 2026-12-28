import { abaVazia } from "./abas";
import { botaoSimples, comRotulo, cor, ESTILO_CAMPO, linha, listaDe, nota, numero } from "./caixa";
import { desenharEquacao, lerLatex, montarEquacao, paraLatex, paraTexto, type No } from "./equacao";
import type { Anfitriao, ModoDeDesenho } from "./ferramentas";
import { desenharForma, ehLinha, lerFormas } from "./formas";
import { comEquacao, comTexto, comWordArt, textoDaForma, xmlDaEquacao, xmlDoWordArt } from "./formasEditar";
import { ESTILOS_WORDART, TRANSFORMACOES, type EstiloWordArt } from "./wordart";
import type { Pecas } from "./ferramentasDados";
import { t as tr } from "./idioma";
import { v } from "./tema";

/** Inserir → Símbolo e Ícones. */

export type FerramentaDeInserir = "simbolo" | "icones" | "wordart" | "equacao" | "desenhar";

export const SIMBOLOS: Array<[string, string]> = [
  ["Moedas", "€£¥¢₩₹₽₿₺₫₪₦₱₲₴₵ƒ¤"],
  ["Matemática", "±×÷≠≈≡≤≥∞√∛∑∏∫∂∆∇∈∉∩∪⊂⊃∅∧∨¬∀∃∝∠⊥∥°′″‰½¼¾⅓⅔⅛¹²³⁴⁵⁶⁷⁸⁹⁰ⁿ₀₁₂₃₄₅₆₇₈₉"],
  ["Letras gregas", "ΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡΣΤΥΦΧΨΩαβγδεζηθικλμνξοπρςστυφχψω"],
  ["Setas", "←↑→↓↔↕↖↗↘↙⇐⇑⇒⇓⇔↩↪↻↺➔➜➤▲▼◀▶△▽◁▷"],
  ["Pontuação", "–—―…•·‣“”‘’«»‹›„‚§¶†‡©®™ªº¿¡№"],
  ["Formas e marcas", "✓✔✗✘☐☑☒★☆●○◉■□▪▫◆◇♥♡♦♣♠♪♫☀☁☂☎✉✈⚠⚡⚙⚑☺☹☼♀♂⌘⌂"],
  ["Letras com acento", "ÁÀÂÃÄÅÆÇÉÈÊËÍÌÎÏÑÓÒÔÕÖØŒÚÙÛÜÝŸßÐÞáàâãäåæçéèêëíìîïñóòôõöøœúùûüýÿðþ"],
];

/** Ícones de traço, num quadro de 24 × 24. */
export const DESENHOS: Array<[string, string]> = [
  ["Pessoa", "M12 12a4 4 0 1 0 0-8 4 4 0 0 0 0 8z M4 21c0-4 3.6-6 8-6s8 2 8 6"],
  ["Pessoas", "M9 11a3.5 3.5 0 1 0 0-7 3.5 3.5 0 0 0 0 7z M2 20c0-3.5 3-5.5 7-5.5s7 2 7 5.5 M16 4.3a3.5 3.5 0 0 1 0 6.4 M18 14.8c2.4.7 4 2.5 4 5.2"],
  ["Casa", "M3 11l9-8 9 8 M5 9.5V21h14V9.5 M10 21v-6h4v6"],
  ["Prédio", "M5 21V3h9v18 M14 9h5v12 M3 21h18 M8 7h3 M8 11h3 M8 15h3 M16.5 13v0 M16.5 17v0"],
  ["Loja", "M4 10v11h16V10 M3 10l2-6h14l2 6z M9 21v-6h6v6"],
  ["Fábrica", "M3 21V10l6 4v-4l6 4V4h5v17z M7 17h2 M12 17h2"],
  ["Carrinho", "M2 4h3l3 11h10l3-8H6.5 M9 20a1 1 0 1 0 0-.1 M17 20a1 1 0 1 0 0-.1"],
  ["Sacola", "M5 8h14l1 13H4z M8.5 10V7a3.5 3.5 0 0 1 7 0v3"],
  ["Dinheiro", "M2 6h20v12H2z M12 15a3 3 0 1 0 0-6 3 3 0 0 0 0 6z M5 9v0 M19 15v0"],
  ["Cartão", "M2 5h20v14H2z M2 10h20 M6 15h4"],
  ["Moeda", "M12 21a9 9 0 1 0 0-18 9 9 0 0 0 0 18z M15 9c-.5-1.3-1.6-2-3-2-1.7 0-3 .9-3 2.4 0 3.4 6 1.8 6 5.1 0 1.6-1.3 2.5-3 2.5-1.5 0-2.7-.7-3.2-2 M12 5v2 M12 17v2"],
  ["Cofre", "M3 4h18v15H3z M12 15a3.5 3.5 0 1 0 0-7 3.5 3.5 0 0 0 0 7z M12 8V6 M6 19v2 M18 19v2"],
  ["Gráfico subindo", "M3 3v18h18 M7 15l4-5 3 3 6-7 M16 6h4v4"],
  ["Gráfico descendo", "M3 3v18h18 M7 7l4 5 3-3 6 7 M16 16h4v-4"],
  ["Colunas", "M4 21V12h4v9z M10 21V4h4v17z M16 21V9h4v12z"],
  ["Pizza", "M11 3a9 9 0 1 0 10 10H11z M15 3a7 7 0 0 1 6 6h-6z"],
  ["Alvo", "M12 21a9 9 0 1 0 0-18 9 9 0 0 0 0 18z M12 16a4 4 0 1 0 0-8 4 4 0 0 0 0 8z M12 12v0"],
  ["Troféu", "M7 3h10v7a5 5 0 0 1-10 0z M7 5H3v2a4 4 0 0 0 4 4 M17 5h4v2a4 4 0 0 1-4 4 M12 15v4 M8 21h8"],
  ["Estrela", "M12 3l2.8 5.8 6.2.9-4.5 4.4 1.1 6.3L12 17.4l-5.6 3 1.1-6.3L3 9.7l6.2-.9z"],
  ["Coração", "M12 20.5C5 15.5 2.5 12 2.5 8.5a4.8 4.8 0 0 1 9.5-1.3 4.8 4.8 0 0 1 9.5 1.3c0 3.5-2.5 7-9.5 12z"],
  ["Joinha", "M7 10v11H3V10z M7 10l4-7c1.7 0 2.8 1.2 2.5 3L13 9h6.5a2 2 0 0 1 2 2.4l-1.5 8a2 2 0 0 1-2 1.6H7"],
  ["Certo", "M12 21a9 9 0 1 0 0-18 9 9 0 0 0 0 18z M8 12l3 3 5-6"],
  ["Errado", "M12 21a9 9 0 1 0 0-18 9 9 0 0 0 0 18z M9 9l6 6 M15 9l-6 6"],
  ["Atenção", "M12 3l10 18H2z M12 10v5 M12 18v0"],
  ["Informação", "M12 21a9 9 0 1 0 0-18 9 9 0 0 0 0 18z M12 11v6 M12 7.5v0"],
  ["Ajuda", "M12 21a9 9 0 1 0 0-18 9 9 0 0 0 0 18z M9.5 9.5a2.5 2.5 0 1 1 3.7 2.2c-.8.4-1.2 1-1.2 1.8v.5 M12 17v0"],
  ["Calendário", "M3 5h18v16H3z M3 10h18 M8 3v4 M16 3v4"],
  ["Relógio", "M12 21a9 9 0 1 0 0-18 9 9 0 0 0 0 18z M12 7v5l3.5 2"],
  ["Cadeado", "M5 11h14v10H5z M8 11V7a4 4 0 0 1 8 0v4 M12 15v2"],
  ["Chave", "M8 16a4 4 0 1 0 0-8 4 4 0 0 0 0 8z M12 12h10v3 M18 12v3"],
  ["Lupa", "M10.5 17a6.5 6.5 0 1 0 0-13 6.5 6.5 0 0 0 0 13z M15.5 15.5L21 21"],
  ["Engrenagem", "M12 15.5a3.5 3.5 0 1 0 0-7 3.5 3.5 0 0 0 0 7z M12 2.5v3 M12 18.5v3 M2.5 12h3 M18.5 12h3 M5.3 5.3l2.1 2.1 M16.6 16.6l2.1 2.1 M5.3 18.7l2.1-2.1 M16.6 7.4l2.1-2.1"],
  ["Lâmpada", "M9 17c0-2-3-3.5-3-7a6 6 0 0 1 12 0c0 3.5-3 5-3 7z M9.5 20h5"],
  ["Raio", "M13 2L4 14h7l-1 8 9-12h-7z"],
  ["Documento", "M5 2h9l5 5v15H5z M14 2v5h5 M8 12h8 M8 16h8"],
  ["Pasta", "M2 5h7l2 3h11v12H2z"],
  ["Lápis", "M4 20l1-5L16 4l4 4L9 19z M13.5 6.5l4 4"],
  ["Lixeira", "M4 6h16 M9 6V3h6v3 M6 6l1 15h10l1-15 M10 10v7 M14 10v7"],
  ["E-mail", "M2 5h20v14H2z M2 6l10 8 10-8"],
  ["Telefone", "M5 3h4l2 5-2.5 1.5a11 11 0 0 0 6 6L16 13l5 2v4a2 2 0 0 1-2 2A16 16 0 0 1 3 5a2 2 0 0 1 2-2z"],
  ["Celular", "M7 2h10v20H7z M11 18.5h2"],
  ["Computador", "M3 4h18v12H3z M8 21h8 M12 16v5"],
  ["Nuvem", "M7 19a5 5 0 0 1-.5-9.9 6 6 0 0 1 11.5 1A4.5 4.5 0 0 1 17.5 19z"],
  ["Sol", "M12 16.5a4.5 4.5 0 1 0 0-9 4.5 4.5 0 0 0 0 9z M12 2v2 M12 20v2 M2 12h2 M20 12h2 M5 5l1.4 1.4 M17.6 17.6L19 19 M5 19l1.4-1.4 M17.6 6.4L19 5"],
  ["Local", "M12 22c-5-6-7-9-7-12a7 7 0 0 1 14 0c0 3-2 6-7 12z M12 12.5a2.5 2.5 0 1 0 0-5 2.5 2.5 0 0 0 0 5z"],
  ["Caminhão", "M2 6h12v11H2z M14 10h4l4 4v3h-8z M6 19.5a2 2 0 1 0 0-.1 M17.5 19.5a2 2 0 1 0 0-.1"],
  ["Avião", "M10.5 13L3 11l1.5-1.5L12 10l5-5.5c1-1 3-1.5 3.5-1s0 2.5-1 3.5L14 12l.5 7.5L13 21l-2.5-8z"],
  ["Caixa", "M3 7l9-4 9 4v10l-9 4-9-4z M3 7l9 4 9-4 M12 11v10"],
  ["Presente", "M3 8h18v4H3z M5 12v9h14v-9 M12 8v13 M12 8C9 8 7 7 7 5s4-2.5 5 3c1-5.5 5-5 5-3s-2 3-5 3z"],
  ["Globo", "M12 21a9 9 0 1 0 0-18 9 9 0 0 0 0 18z M3 12h18 M12 3c3 3 3.5 6 3.5 9s-.5 6-3.5 9c-3-3-3.5-6-3.5-9s.5-6 3.5-9z"],
  ["Bandeira", "M5 22V3 M5 4c4-2 8 2 14 0v10c-6 2-10-2-14 0"],
  ["Sino", "M5 17c2-2 1.5-5 1.5-7.5a5.5 5.5 0 0 1 11 0c0 2.5-.5 5.5 1.5 7.5z M10 20h4"],
];

/** PNG de um ícone, com a cor escolhida. */
export async function pngDoIcone(caminho: string, cor: string, lado = 384): Promise<Uint8Array> {
  const cv = document.createElement("canvas");
  cv.width = cv.height = lado;
  const g = cv.getContext("2d")!;
  g.scale(lado / 24, lado / 24);
  Object.assign(g, { strokeStyle: cor, lineWidth: 1.6, lineCap: "round", lineJoin: "round" });
  g.stroke(new Path2D(caminho));
  const b = await new Promise<Blob | null>((r) => cv.toBlob(r, "image/png"));
  return new Uint8Array(await b!.arrayBuffer());
}

/** Modelos do painel de equações: o que aparece no botão e o que ele escreve (o cursor vai para a primeira chave vazia). */
const MODELOS: Array<[string, string, string]> = [
  ["Fração", "\\frac{a}{b}", "\\frac{}{}"], ["Potência", "x^{2}", "^{}"], ["Índice", "x_{1}", "_{}"], ["Raiz", "\\sqrt{x}", "\\sqrt{}"], ["Raiz com grau", "\\sqrt[3]{x}", "\\sqrt[3]{}"],
  ["Somatório", "\\sum_{i=1}^{n}", "\\sum_{i=1}^{n} "], ["Produto", "\\prod_{i=1}^{n}", "\\prod_{i=1}^{n} "], ["Integral", "\\int_{a}^{b}", "\\int_{a}^{b} "], ["Limite", "\\lim_{x\\to 0}", "\\lim_{x \\to 0} "],
  ["Parênteses", "\\left(x\\right)", "\\left( {} \\right)"], ["Matriz", "\\begin{bmatrix}a&b\\\\c&d\\end{bmatrix}", "\\begin{bmatrix} a & b \\\\ c & d \\end{bmatrix}"], ["Média", "\\bar{x}", "\\bar{}"], ["Vetor", "\\vec{v}", "\\vec{}"],
  ...["\\pi", "\\alpha", "\\beta", "\\Delta", "\\theta", "\\sigma", "\\mu", "\\infty", "\\pm", "\\times", "\\div", "\\leq", "\\geq", "\\neq", "\\approx", "\\to"].map((x): [string, string, string] => [x.slice(1), x, `${x} `]),
];
const PRONTAS: Array<[string, string]> = [
  ["Fórmula de Bhaskara", "x=\\frac{-b\\pm\\sqrt{b^{2}-4ac}}{2a}"], ["Teorema de Pitágoras", "a^{2}+b^{2}=c^{2}"], ["Área do círculo", "A=\\pi r^{2}"], ["Juros compostos", "M=C\\left(1+i\\right)^{t}"],
  ["Desvio-padrão", "\\sigma=\\sqrt{\\frac{\\sum_{i=1}^{n}\\left(x_{i}-\\bar{x}\\right)^{2}}{n}}"], ["Binômio de Newton", "\\left(x+a\\right)^{n}=\\sum_{k=0}^{n}\\left(\\begin{matrix}n\\\\k\\end{matrix}\\right)x^{k}a^{n-k}"], ["Série de Fourier", "f\\left(x\\right)=a_{0}+\\sum_{n=1}^{\\infty}\\left(a_{n}\\cos\\frac{n\\pi x}{L}+b_{n}\\sin\\frac{n\\pi x}{L}\\right)"],
];

const abaDeAmostra = abaVazia("x");

/** Pinta num canvas do tamanho dado (em px de tela), nítido em telas de alta densidade. */
function pintarEm(cv: HTMLCanvasElement, w: number, h: number, f: (g: CanvasRenderingContext2D) => void): void {
  const k = Math.max(1, window.devicePixelRatio || 1);
  cv.width = Math.round(w * k);
  cv.height = Math.round(h * k);
  Object.assign(cv.style, { width: `${w}px`, height: `${h}px`, maxWidth: "100%" });
  const g = cv.getContext("2d")!;
  g.scale(k, k);
  f(g);
}

export function criarInserir(h: Anfitriao, { caixa, erro, alternarPainel }: Pecas): Record<FerramentaDeInserir, () => void> {
  const grade = (rotulo: string, minimo: number): HTMLElement => {
    const d = document.createElement("div");
    d.setAttribute("role", "group");
    d.setAttribute("aria-label", tr(rotulo));
    Object.assign(d.style, { display: "grid", gridTemplateColumns: `repeat(auto-fill, minmax(${minimo}px, 1fr))`, gap: "4px" });
    return d;
  };
  const quadrado = (titulo: string): HTMLButtonElement => {
    const b = document.createElement("button");
    b.type = "button";
    b.title = titulo;
    b.setAttribute("aria-label", titulo);
    Object.assign(b.style, { border: `1px solid ${v("borda")}`, borderRadius: "4px", background: "transparent", color: "inherit", cursor: "pointer", font: "18px system-ui, sans-serif", padding: "3px", lineHeight: "1.3" });
    return b;
  };
  const rolando = (...itens: HTMLElement[]): HTMLElement => {
    const d = document.createElement("div");
    Object.assign(d.style, { overflow: "auto", maxHeight: "50vh", display: "flex", flexDirection: "column", gap: "8px" });
    d.append(...itens);
    return d;
  };

  const simbolo = (): void => {
    if (!h.aba || !h.ativa) return;
    const vinha = h.tirarEdicao();
    const campo = document.createElement("input");
    Object.assign(campo.style, { flex: "1", font: "18px system-ui, sans-serif", padding: "4px 6px", border: `1px solid ${v("borda")}`, borderRadius: "6px", background: "transparent", color: "inherit", minWidth: "0" });
    const partes = SIMBOLOS.flatMap(([nome, letras]) => {
      const t = document.createElement("strong");
      t.textContent = tr(nome);
      const g = grade(nome, 34);
      for (const s of letras) {
        const b = quadrado(s);
        b.title = `U+${s.codePointAt(0)!.toString(16).toUpperCase().padStart(4, "0")}`;
        b.textContent = s;
        b.addEventListener("click", () => void (campo.value += s));
        g.append(b);
      }
      return [t, g];
    });
    caixa("Símbolo", [rolando(...partes), comRotulo(tr("Inserir"), campo)], () => {
      if (!campo.value) return erro("Escolha um símbolo.");
      const [texto, pos] = vinha ? [vinha.texto.slice(0, vinha.pos) + campo.value + vinha.texto.slice(vinha.pos), vinha.pos + campo.value.length] : [campo.value, campo.value.length];
      return () => h.editar(texto, pos);
    }, "480px", () => vinha && h.editar(vinha.texto, vinha.pos));
  };

  const icones = (): void => {
    if (!h.aba || !h.ativa) return;
    let escolhido = -1;
    const c = cor("#107C41", tr("Cor"));
    const g = grade("Ícones", 52);
    g.style.color = c.value;
    c.addEventListener("input", () => void (g.style.color = c.value));
    const ns = "http://www.w3.org/2000/svg";
    const botoes = DESENHOS.map(([nome, d], i) => {
      const b = quadrado(tr(nome));
      const s = document.createElementNS(ns, "svg");
      for (const [k, x] of Object.entries({ viewBox: "0 0 24 24", width: "32", height: "32", fill: "none", stroke: "currentColor", "stroke-width": "1.6", "stroke-linecap": "round", "stroke-linejoin": "round", "aria-hidden": "true" })) s.setAttribute(k, x);
      const p = document.createElementNS(ns, "path");
      p.setAttribute("d", d);
      s.append(p);
      b.append(s);
      b.setAttribute("aria-pressed", "false");
      b.addEventListener("click", () => {
        escolhido = i;
        botoes.forEach((x, k) => {
          x.style.outline = k === i ? "2px solid #107c41" : "none";
          x.setAttribute("aria-pressed", String(k === i));
        });
      });
      return b;
    });
    g.append(...botoes);
    const campoCor = comRotulo(tr("Cor"), c);
    c.style.flex = "none";
    caixa("Ícones", [rolando(g), linha(campoCor), nota("O ícone entra como imagem: dá para mover e redimensionar.")], () => {
      if (escolhido < 0) return erro("Escolha um ícone.");
      const [nome, d] = DESENHOS[escolhido]!;
      const tinta = c.value;
      return () => void pngDoIcone(d, tinta).then((png) => h.inserirImagem(png, tr(nome), 72));
    }, "480px");
  };

  const areaDeTexto = (rotulo: string, valor: string, linhas: number): HTMLTextAreaElement => {
    const a = document.createElement("textarea");
    a.value = valor;
    a.rows = linhas;
    a.setAttribute("aria-label", tr(rotulo));
    Object.assign(a.style, ESTILO_CAMPO, { width: "100%", resize: "vertical" });
    return a;
  };

  /** Amostra de um WordArt, com o mesmo desenho da planilha. */
  const amostra = (cv: HTMLCanvasElement, w: number, altura: number, texto: string, estilo: EstiloWordArt, transformacao: string, tamanho: number): void =>
    pintarEm(cv, w, altura, (g) => {
      const xml = xmlDoWordArt(abaDeAmostra, texto, estilo, tamanho, transformacao, { x: 0, y: 0, w, h: altura });
      const f = lerFormas([xml], [])[0];
      if (f) desenharForma(g, f, { x: 4, y: 4, w: w - 8, h: altura - 8 }, "Calibri, Carlito, sans-serif");
    });

  const wordart = (): void => {
    if (!h.aba) return;
    const sel = h.formas.selecionada();
    const atual = sel && !ehLinha(sel.forma) && !sel.forma.equacao && !sel.forma.tracado && sel.forma.paragrafos.some((p) => p.texto) ? sel : null;
    let estilo = atual ? -1 : 0;
    const texto = areaDeTexto("Texto", atual ? textoDaForma(atual.forma) : tr("Seu texto aqui"), 2);
    const transformacao = listaDe("Transformação", TRANSFORMACOES, atual?.forma.deformacao ?? "textNoShape");
    const tamanho = numero(Math.round(atual?.forma.paragrafos[0]?.tamanho ?? 54), 8, 400, 1);
    const previa = document.createElement("canvas");
    previa.setAttribute("aria-hidden", "true");
    const botoes = ESTILOS_WORDART.map((e, i) => {
      const b = quadrado(tr(e.nome));
      b.setAttribute("aria-pressed", String(i === estilo));
      b.style.background = "#fff";
      const cv = document.createElement("canvas");
      amostra(cv, 72, 48, "Aa", e, "textNoShape", 24);
      b.append(cv);
      b.addEventListener("click", () => {
        estilo = i;
        ver();
      });
      return b;
    });
    const ver = (): void => {
      botoes.forEach((x, k) => {
        x.style.outline = k === estilo ? "2px solid #107c41" : "none";
        x.setAttribute("aria-pressed", String(k === estilo));
      });
      amostra(previa, 420, 110, texto.value || " ", ESTILOS_WORDART[Math.max(0, estilo)]!, transformacao.campo.value, 40);
    };
    texto.addEventListener("input", ver);
    transformacao.campo.addEventListener("change", ver);
    const g = grade("Estilo", 80);
    g.append(...botoes);
    const fundo = document.createElement("div");
    Object.assign(fundo.style, { background: "#fff", borderRadius: "6px", border: `1px solid ${v("borda")}` });
    fundo.append(previa);
    ver();
    caixa("WordArt", [texto, g, linha(transformacao.el, comRotulo(tr("Tamanho"), tamanho)), fundo], () => {
      const t = texto.value.replace(/\s+$/, "");
      if (!t.trim()) return erro("Escreva o texto.");
      const tam = Math.min(400, Math.max(8, Number(tamanho.value) || 54));
      const tr2 = transformacao.campo.value;
      return () => {
        if (atual) {
          h.formas.trocar("WordArt", (xml) => comWordArt(t === textoDaForma(atual.forma) ? xml : comTexto(xml, t), { transformacao: tr2, tamanho: tam, ...(estilo >= 0 ? { estilo: ESTILOS_WORDART[estilo]! } : {}) }));
          return;
        }
        const g2 = document.createElement("canvas").getContext("2d")!;
        g2.font = `bold ${(tam * 96) / 72}px Calibri, Carlito, sans-serif`;
        const ls = t.split("\n");
        const w = Math.max(...ls.map((l) => g2.measureText(l).width)) + 30;
        const alt = ls.length * ((tam * 96) / 72) * 1.2 + 14;
        const arco = /Arch|Circle/.test(tr2);
        h.formas.inserir(arco ? Math.max(160, w * 0.75) : w, tr2 === "textCircle" ? Math.max(160, w * 0.75) : arco ? alt + w * 0.3 : alt, (aba, r) => xmlDoWordArt(aba, t, ESTILOS_WORDART[Math.max(0, estilo)]!, tam, tr2, r));
      };
    }, "470px");
  };

  const equacao = (): void => {
    if (!h.aba) return;
    const sel = h.formas.selecionada();
    const atual = sel?.forma.equacao ? sel : null;
    const eq = atual?.forma.equacao;
    const campo = areaDeTexto("Equação", eq ? paraLatex(eq.no) : "", 3);
    campo.spellcheck = false;
    campo.style.fontFamily = "ui-monospace, Consolas, monospace";
    const tamanho = numero(eq?.tamanho ?? 18, 6, 200, 1);
    const tinta = cor(eq?.cor ?? "#000000", tr("Cor"));
    tinta.style.flex = "none";
    const previa = document.createElement("canvas");
    previa.setAttribute("role", "img");
    const aviso = nota("");
    const ver = (): void => {
      let falha = "";
      pintarEm(previa, 456, 110, (g) => {
        if (!campo.value.trim()) return;
        try {
          const no = lerLatex(campo.value);
          desenharEquacao(g, no, 26, "#000000", { x: 8, y: 6, w: 440, h: 98 });
          previa.setAttribute("aria-label", paraTexto(no));
        } catch (e) {
          falha = tr((e as Error).message);
        }
      });
      aviso.textContent = falha;
    };
    const escrever = (t: string): void => {
      const [a, b] = [campo.selectionStart, campo.selectionEnd];
      const marcado = campo.value.slice(a, b);
      const vaga = t.indexOf("{}");
      const novo = vaga >= 0 && marcado ? t.replace("{}", () => `{${marcado}}`) : t;
      campo.setRangeText(novo, a, b, "end");
      if (vaga >= 0 && !marcado) campo.setSelectionRange(a + vaga + 1, a + vaga + 1);
      campo.focus();
      ver();
    };
    const g = grade("Modelos", 48);
    for (const [nome, exemplo, t] of MODELOS) {
      const b = quadrado(tr(nome));
      const cv = document.createElement("canvas");
      cv.setAttribute("aria-hidden", "true");
      b.style.background = "#fff";
      pintarEm(cv, 40, 34, (x) => desenharEquacao(x, lerLatex(exemplo), 15, "#000000", { x: 2, y: 2, w: 36, h: 30 }));
      b.append(cv);
      b.addEventListener("click", () => escrever(t));
      g.append(b);
    }
    const prontas = listaDe("Equações prontas", [["", "Escolha…"], ...PRONTAS.map(([n, f]): [string, string] => [f, n])], "");
    prontas.campo.addEventListener("change", () => {
      if (!prontas.campo.value) return;
      campo.value = prontas.campo.value;
      ver();
    });
    campo.addEventListener("input", ver);
    const fundo = document.createElement("div");
    Object.assign(fundo.style, { background: "#fff", borderRadius: "6px", border: `1px solid ${v("borda")}` });
    fundo.append(previa);
    ver();
    caixa("Equação", [prontas.el, rolando(g), campo, fundo, aviso, linha(comRotulo(tr("Tamanho"), tamanho), comRotulo(tr("Cor"), tinta))], () => {
      let no: No;
      try {
        no = lerLatex(campo.value);
      } catch (e) {
        return erro((e as Error).message);
      }
      const tam = Math.min(200, Math.max(6, Number(tamanho.value) || 18));
      const m = montarEquacao(document.createElement("canvas").getContext("2d")!, no, (tam * 96) / 72);
      const [w, alt] = [Math.ceil(m.w) + 14, Math.ceil(m.sobe + m.desce) + 10];
      return () => {
        if (atual) h.formas.trocar("Equação", (xml) => comEquacao(xml, no, tam, tinta.value), { w, h: alt });
        else h.formas.inserir(w, alt, (aba, r) => xmlDaEquacao(aba, no, tam, tinta.value, r));
      };
    }, "500px");
  };

  const pincel: Record<"caneta" | "marcador", { cor: string; espessura: number }> = { caneta: { cor: "#C00000", espessura: 2 }, marcador: { cor: "#FFFF00", espessura: 14 } };
  const desenhar = (): void => {
    if (!h.aba) return;
    let tipo: ModoDeDesenho["tipo"] = "caneta";
    alternarPainel("Desenhar", [], (corpo) => {
      if (corpo.childElementCount) return; // refeito a cada mudança: os controles ficam como estão
      const tinta = cor(pincel.caneta.cor, tr("Cor"));
      tinta.style.flex = "none";
      const grossura = numero(pincel.caneta.espessura, 1, 40, 1);
      const ligar = (): void => {
        const p = pincel[tipo === "marcador" ? "marcador" : "caneta"];
        h.formas.desenhar({ tipo, ...p });
        for (const [b, t] of botoes) {
          b.setAttribute("aria-pressed", String(t === tipo));
          b.style.outline = t === tipo ? "2px solid #107c41" : "none";
        }
        tinta.value = p.cor;
        grossura.value = String(p.espessura);
        tinta.disabled = grossura.disabled = tipo === "borracha";
      };
      const botoes = ([["Caneta", "caneta"], ["Marca-texto", "marcador"], ["Borracha", "borracha"]] as const).map(([nome, t]) => [botaoSimples(nome, () => {
        tipo = t;
        ligar();
      }), t] as const);
      for (const c of [tinta, grossura]) c.addEventListener("input", () => {
        if (tipo === "borracha") return;
        pincel[tipo] = { cor: tinta.value, espessura: Math.min(40, Math.max(1, Number(grossura.value) || 1)) };
        h.formas.desenhar({ tipo, ...pincel[tipo] });
      });
      corpo.append(linha(...botoes.map(([b]) => b), comRotulo(tr("Cor"), tinta), comRotulo(tr("Espessura"), grossura)), nota("Risque sobre a planilha. Cada risco é uma forma: dá para mover, mudar e apagar. Feche este painel para voltar às células."));
      ligar();
    }, () => h.formas.desenhar(null));
  };

  return { simbolo, icones, wordart, equacao, desenhar };
}

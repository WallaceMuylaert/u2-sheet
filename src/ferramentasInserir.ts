import { cor, comRotulo, linha, nota } from "./caixa";
import type { Anfitriao } from "./ferramentas";
import type { Pecas } from "./ferramentasDados";
import { t as tr } from "./idioma";
import { v } from "./tema";

/** Inserir → Símbolo e Ícones. */

export type FerramentaDeInserir = "simbolo" | "icones";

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

export function criarInserir(h: Anfitriao, { caixa, erro }: Pecas): Record<FerramentaDeInserir, () => void> {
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

  return { simbolo, icones };
}

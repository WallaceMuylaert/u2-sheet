/** WordArt: o texto da forma enche a caixa, seguindo um contorno (a "transformação" do Excel, `prstTxWarp`). */

/** Nome no arquivo e na tela. */
export const TRANSFORMACOES: Array<[string, string]> = [
  ["textNoShape", "Nenhuma"], ["textPlain", "Esticado"], ["textArchUp", "Arco para cima"], ["textArchDown", "Arco para baixo"], ["textCircle", "Círculo"], ["textWave1", "Onda"], ["textWave2", "Onda ao contrário"],
  ["textInflate", "Inchado"], ["textDeflate", "Espremido"], ["textChevron", "Telhado"], ["textChevronInverted", "Telhado ao contrário"], ["textTriangle", "Triângulo"], ["textTriangleInverted", "Triângulo ao contrário"],
  ["textSlantUp", "Subindo"], ["textSlantDown", "Descendo"], ["textFadeRight", "Some para a direita"], ["textFadeLeft", "Some para a esquerda"],
];

export interface EstiloWordArt {
  nome: string;
  /** Uma cor, ou duas (degradê de cima para baixo). null: vazado. */
  fundo: [string, string?] | null;
  linha: string | null;
  /** Do contorno, em pt. */
  espessura: number;
  /** Cor, distância e desfoque em pt. */
  sombra?: [string, number, number];
}

export const ESTILOS_WORDART: EstiloWordArt[] = [
  { nome: "Azul com sombra", fundo: ["#4472C4"], linha: null, espessura: 0, sombra: ["#7F7F7F", 3, 3] },
  { nome: "Laranja com contorno", fundo: ["#F4B183"], linha: "#C55A11", espessura: 1.25 },
  { nome: "Cinza em degradê", fundo: ["#F2F2F2", "#7F7F7F"], linha: "#595959", espessura: 0.75 },
  { nome: "Dourado", fundo: ["#FFE699", "#BF9000"], linha: "#7F6000", espessura: 1, sombra: ["#A6A6A6", 2, 2] },
  { nome: "Verde", fundo: ["#A9D18E", "#548235"], linha: null, espessura: 0, sombra: ["#7F7F7F", 2, 3] },
  { nome: "Azul vazado", fundo: null, linha: "#2F5597", espessura: 1.5 },
  { nome: "Branco com contorno preto", fundo: ["#FFFFFF"], linha: "#000000", espessura: 1.5, sombra: ["#000000", 2, 0] },
  { nome: "Fogo", fundo: ["#FFD966", "#C00000"], linha: "#833C0B", espessura: 0.75 },
  { nome: "Roxo", fundo: ["#B4A7D6", "#674EA7"], linha: "#351C75", espessura: 0.75, sombra: ["#B4A7D6", 3, 4] },
  { nome: "Preto", fundo: ["#262626"], linha: null, espessura: 0 },
];

const EMU_PT = 12700;
const cor = (c: string, alfa?: number): string => `<a:srgbClr val="${c.replace("#", "").toUpperCase()}">${alfa === undefined ? "" : `<a:alpha val="${alfa}"/>`}</a:srgbClr>`;

/** O miolo do `rPr` de um estilo, na ordem do formato: contorno, preenchimento, efeitos. */
export function xmlEstiloWordArt(e: EstiloWordArt): string {
  const linha = e.linha ? `<a:ln w="${Math.round(e.espessura * EMU_PT)}"><a:solidFill>${cor(e.linha)}</a:solidFill></a:ln>` : "<a:ln><a:noFill/></a:ln>";
  const fundo = !e.fundo ? "<a:noFill/>" : e.fundo[1] ? `<a:gradFill><a:gsLst><a:gs pos="0">${cor(e.fundo[0])}</a:gs><a:gs pos="100000">${cor(e.fundo[1])}</a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill>` : `<a:solidFill>${cor(e.fundo[0])}</a:solidFill>`;
  const sombra = e.sombra ? `<a:effectLst><a:outerShdw blurRad="${e.sombra[2] * EMU_PT}" dist="${e.sombra[1] * EMU_PT}" dir="2700000" algn="tl" rotWithShape="0">${cor(e.sombra[0], 60000)}</a:outerShdw></a:effectLst>` : "";
  return linha + fundo + sombra;
}

type Fita = (u: number) => [number, number];
const onda = (s: number): Fita => (u) => {
  const d = s * 0.11 * Math.sin(2 * Math.PI * u);
  return [0.125 - d, 0.875 - d];
};
/** Onde ficam o topo e a base do texto em cada ponto da largura (0 a 1), como fração da altura. */
const FITAS: Record<string, Fita> = {
  textPlain: () => [0, 1],
  textWave1: onda(1),
  textWave2: onda(-1),
  textInflate: (u) => [0.2 * (1 - Math.sin(Math.PI * u)), 1 - 0.2 * (1 - Math.sin(Math.PI * u))],
  textDeflate: (u) => [0.2 * Math.sin(Math.PI * u), 1 - 0.2 * Math.sin(Math.PI * u)],
  textChevron: (u) => [0.25 * Math.abs(2 * u - 1), 0.75 + 0.25 * Math.abs(2 * u - 1)],
  textChevronInverted: (u) => [0.25 * (1 - Math.abs(2 * u - 1)), 1 - 0.25 * Math.abs(2 * u - 1)],
  textTriangle: (u) => [0.5 * Math.abs(2 * u - 1), 1],
  textTriangleInverted: (u) => [0, 1 - 0.5 * Math.abs(2 * u - 1)],
  textSlantUp: (u) => [0.45 * (1 - u), 1 - 0.45 * u],
  textSlantDown: (u) => [0.45 * u, 1 - 0.45 * (1 - u)],
  textFadeRight: (u) => [0.33 * u, 1 - 0.33 * u],
  textFadeLeft: (u) => [0.33 * (1 - u), 1 - 0.33 * (1 - u)],
};
export const fitaDe = (nome: string): Fita | undefined => FITAS[nome];
const ARCOS = ["textArchUp", "textArchDown", "textCircle"];
/** O texto acompanha a forma da caixa? (Uma transformação que não conhecemos aparece como texto esticado.) */
export const deforma = (nome: string | undefined): nome is string => !!nome && nome !== "textNoShape";

/**
 * Desenha as linhas de texto deformadas dentro de `r`. `pintar(ctx, texto, x, y)` escreve com o contorno, a cor e a sombra
 * da forma, com o centro da linha de base em (x, y); a letra já vem escolhida em `fonte`.
 */
export function desenharDeformado(
  ctx: CanvasRenderingContext2D, nome: string, linhas: string[], fonte: string, px: number, r: { x: number; y: number; w: number; h: number },
  pintar: (c: CanvasRenderingContext2D, texto: string, x: number, y: number) => void,
): void {
  if (ARCOS.includes(nome)) {
    ctx.save();
    ctx.font = fonte;
    const texto = linhas.join(" ");
    const letras = [...texto];
    const larguras = letras.map((l) => ctx.measureText(l).width);
    const total = larguras.reduce((a, b) => a + b, 0);
    const [rx, ry] = [Math.max(1, r.w / 2 - px * 0.8), Math.max(1, (nome === "textCircle" ? r.h / 2 : r.h) - px * 0.8)];
    const [cx, cy] = [r.x + r.w / 2, nome === "textCircle" ? r.y + r.h / 2 : nome === "textArchUp" ? r.y + r.h : r.y];
    const baixo = nome === "textArchDown";
    // a letra anda pelo comprimento do arco, não pelo ângulo: numa elipse achatada elas se amontoariam nas pontas
    const meiaVolta = nome === "textCircle" ? Math.PI : Math.PI / 2;
    const centro = baixo ? Math.PI / 2 : -Math.PI / 2;
    const N = 360;
    const soma = [0];
    const angulo = (i: number): number => centro + (baixo ? -1 : 1) * meiaVolta * ((2 * i) / N - 1);
    for (let i = 1; i <= N; i++) {
      const [a, c] = [angulo(i - 1), angulo(i)];
      soma.push(soma[i - 1]! + Math.hypot(rx * (Math.cos(c) - Math.cos(a)), ry * (Math.sin(c) - Math.sin(a))));
    }
    const k = Math.min(1, soma[N]! / total); // se o texto for maior que o arco, encolhe
    let onde = (soma[N]! - total * k) / 2;
    letras.forEach((l, i) => {
      const alvo = onde + (larguras[i]! * k) / 2;
      const j = Math.max(1, soma.findIndex((x) => x >= alvo));
      const meio = angulo(j - 1 + (alvo - soma[j - 1]!) / Math.max(1e-9, soma[j]! - soma[j - 1]!));
      // de pé sobre a curva: a direção é a da tangente
      const sentido = baixo ? -1 : 1;
      const giro = Math.atan2(sentido * ry * Math.cos(meio), -sentido * rx * Math.sin(meio));
      ctx.save();
      ctx.translate(cx + rx * Math.cos(meio), cy + ry * Math.sin(meio));
      ctx.rotate(giro);
      ctx.scale(k, k);
      pintar(ctx, l, 0, baixo ? px * 0.7 : 0);
      ctx.restore();
      onde += larguras[i]! * k;
    });
    ctx.restore();
    return;
  }
  const fita = FITAS[nome] ?? FITAS.textPlain!;
  ctx.font = fonte;
  const folga = px * 0.12;
  const w = Math.max(1, ...linhas.map((l) => ctx.measureText(l).width)) + 2 * folga;
  const h = linhas.length * px * 1.02 + folga;
  // o texto é desenhado reto, do tamanho em que vai aparecer, e depois passado para a tela em tiras finas
  const m = ctx.getTransform();
  const escala = Math.min(4, Math.max(0.5, Math.hypot(m.a, m.b) * Math.max(r.w / w, r.h / h)), 4000 / w, 4000 / h);
  const reto = document.createElement("canvas");
  reto.width = Math.ceil(w * escala);
  reto.height = Math.ceil(h * escala);
  const c = reto.getContext("2d");
  if (!c) return;
  c.scale(escala, escala);
  c.font = fonte;
  linhas.forEach((l, i) => pintar(c, l, w / 2, px * 0.8 + i * px * 1.02));
  const passo = nome === "textPlain" ? r.w : Math.max(1, r.w / 240);
  for (let x = 0; x < r.w - 1e-6; x += passo) {
    const largo = Math.min(passo, r.w - x);
    const [a, b] = fita((x + largo / 2) / r.w);
    ctx.drawImage(reto, (x / r.w) * reto.width, 0, Math.max(0.01, (largo / r.w) * reto.width), reto.height, r.x + x, r.y + a * r.h, largo + (x + largo < r.w ? 0.6 : 0), (b - a) * r.h);
  }
}

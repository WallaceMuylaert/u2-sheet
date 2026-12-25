import { comRotulo, cor, criarCaixa, ESTILO_CAMPO, linha, lista, marcador, numero } from "./caixa";
import { ehLinha, type Forma } from "./formas";
import { aparenciaDe, FORMAS, textoDaForma, type Aparencia } from "./formasEditar";

export interface MudancaDaForma {
  /** Só o que mudou. */
  aparencia: Partial<Aparencia>;
  texto?: string;
}

/** Formatar forma: texto, letra, tipo, preenchimento e contorno. Chama `fechar` com o que mudou, ou null. */
export function criarDialogoForma(f: Forma, fechar: (m: MudancaDaForma | null) => void): HTMLElement {
  const a = aparenciaDe(f);
  const reta = ehLinha(f);
  const partes: HTMLElement[] = [];
  const leitores: Array<() => Partial<Aparencia>> = [];

  const area = document.createElement("textarea");
  area.rows = 3;
  area.value = textoDaForma(f);
  area.setAttribute("aria-label", "Texto");
  Object.assign(area.style, ESTILO_CAMPO, { width: "100%", resize: "vertical" });
  if (!reta) {
    const tam = numero(a.tamanho, 1, 409, 1);
    const letra = cor(a.corTexto, "Cor do texto");
    const n = marcador("Negrito", a.negrito);
    const i = marcador("Itálico", a.italico);
    const h = lista([["left", "À esquerda"], ["center", "No centro"], ["right", "À direita"]], a.alinhamento);
    const vert = lista([["t", "Em cima"], ["ctr", "No meio"], ["b", "Embaixo"]], a.ancoraTexto);
    partes.push(area, linha(comRotulo("Tamanho", tam), n.el, i.el), linha("Cor da letra", letra), linha(comRotulo("Alinhar", h), comRotulo("Na vertical", vert)));
    leitores.push(() => {
      const t = Number(tam.value);
      if (!(t >= 1 && t <= 409)) throw new Error("O tamanho da letra vai de 1 a 409.");
      return { tamanho: t, corTexto: letra.value.toUpperCase(), negrito: n.campo.checked, italico: i.campo.checked, alinhamento: h.value as Aparencia["alinhamento"], ancoraTexto: vert.value as Aparencia["ancoraTexto"] };
    });
    // uma figura que o menu não oferece (veio do arquivo) continua na lista, para não ser trocada sem querer
    const tipos = FORMAS.some(([t]) => t === a.geometria) ? FORMAS : [[a.geometria, "A do arquivo"] as [string, string], ...FORMAS];
    const tipo = lista(tipos, a.geometria);
    const fundoLigado = marcador("Preenchimento", a.fundo !== null);
    const fundo = cor(a.fundo ?? "#FFFFFF", "Cor do preenchimento");
    fundo.addEventListener("input", () => (fundoLigado.campo.checked = true));
    partes.push(linha(comRotulo("Forma", tipo)), linha(fundoLigado.el, fundo));
    leitores.push(() => ({ geometria: tipo.value, fundo: fundoLigado.campo.checked ? fundo.value.toUpperCase() : null }));
  }
  const pt = Math.round(((a.espessura * 72) / 96) * 100) / 100;
  const grossura = numero(pt, 0.25, 100, 0.25);
  const contorno = cor(a.linha ?? "#000000", reta ? "Cor da linha" : "Cor do contorno");
  const temContorno = marcador("Contorno", a.linha !== null);
  contorno.addEventListener("input", () => (temContorno.campo.checked = true));
  partes.push(linha(...(reta ? ["Cor"] : [temContorno.el]), contorno, comRotulo("Espessura (pt)", grossura)));
  leitores.push(() => {
    const g = Number(grossura.value);
    if (!(g > 0 && g <= 100)) throw new Error("A espessura vai de 0,25 a 100 pontos.");
    return { linha: reta || temContorno.campo.checked ? contorno.value.toUpperCase() : null, espessura: g === pt ? a.espessura : (g * 96) / 72 };
  });
  const giro = numero(a.rotacao, -360, 360, 1);
  partes.push(linha(comRotulo("Girar (graus)", giro)));
  leitores.push(() => {
    const g = Number(giro.value);
    if (!Number.isFinite(g)) throw new Error("O giro é um número de graus (ex.: 90).");
    return { rotacao: ((Math.round(g) % 360) + 360) % 360 };
  });
  if (reta) {
    const pontas = lista([["", "Sem setas"], ["fim", "Seta no fim"], ["inicio", "Seta no começo"], ["ambas", "Seta nas duas pontas"]], a.setaInicio ? (a.setaFim ? "ambas" : "inicio") : a.setaFim ? "fim" : "");
    partes.push(linha(comRotulo("Pontas", pontas)));
    leitores.push(() => ({ setaInicio: /inicio|ambas/.test(pontas.value), setaFim: /fim|ambas/.test(pontas.value) }));
  }
  return criarCaixa(reta ? "Formatar linha" : "Formatar forma", partes, () => {
    const agora: Partial<Aparencia> = Object.assign({}, ...leitores.map((l) => l()));
    const mudou = Object.fromEntries(Object.entries(agora).filter(([k, x]) => String(x).toUpperCase() !== String(a[k as keyof Aparencia]).toUpperCase())) as Partial<Aparencia>;
    fechar({ aparencia: mudou, ...(!reta && area.value !== textoDaForma(f) ? { texto: area.value } : {}) });
  }, () => fechar(null));
}

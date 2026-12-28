import { escreverOmml, lerOmml, paraTexto, temEquacao, type No } from "./equacao";
import { lerFormas, retanguloDaForma, textoDoParagrafo, type Forma, type Ponto2 } from "./formas";
import { geometriaDoRisco } from "./tinta";
import { xmlEstiloWordArt, type EstiloWordArt } from "./wordart";
import { ancoraDePosicao } from "./grafico";
import type { Aba } from "./model";
import { attr, primeiro } from "./xml";

/**
 * Criar e alterar formas e caixas de texto. A forma continua sendo o XML da âncora (`Aba.preservado.formas`): cada função
 * recebe esse texto e devolve outro, mexendo só no que mudou. O que o U2 não conhece (sombra, 3D, efeitos) fica como veio.
 */

const EMU = 9525;
const emu = (px: number): number => Math.round(px * EMU);
const X = (s: string): string => s.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

export interface Retangulo {
  x: number;
  y: number;
  w: number;
  h: number;
}

/** As formas do menu Inserir → Formas. */
export const FORMAS: Array<[string, string]> = [
  ["rect", "Retângulo"], ["roundRect", "Retângulo arredondado"], ["ellipse", "Elipse"], ["triangle", "Triângulo"], ["rtTriangle", "Triângulo retângulo"], ["diamond", "Losango"],
  ["parallelogram", "Paralelogramo"], ["hexagon", "Hexágono"], ["plus", "Cruz"], ["star5", "Estrela"], ["homePlate", "Etiqueta"], ["wedgeRectCallout", "Balão"],
  ["rightArrow", "Seta para a direita"], ["leftArrow", "Seta para a esquerda"], ["upArrow", "Seta para cima"], ["downArrow", "Seta para baixo"], ["leftRightArrow", "Seta dupla"],
];
export const LINHAS: Array<[string, string]> = [["linha", "Linha"], ["seta", "Linha com seta"], ["setaDupla", "Linha com seta nas duas pontas"]];

export interface Aparencia {
  geometria: string;
  /** null = sem preenchimento / sem contorno. */
  fundo: string | null;
  linha: string | null;
  /** Do contorno, em px. */
  espessura: number;
  setaInicio: boolean;
  setaFim: boolean;
  negrito: boolean;
  italico: boolean;
  /** Em pt. */
  tamanho: number;
  corTexto: string;
  alinhamento: "left" | "center" | "right";
  ancoraTexto: "t" | "ctr" | "b";
  /** Giro em graus, no sentido do relógio (0 a 359). */
  rotacao: number;
}

// ------------------------------------------------------------------ pedaços de XML

/** Põe, troca ou tira (null) um atributo na abertura de um elemento. */
function comAtributo(abertura: string, nome: string, valor: string | null): string {
  const re = new RegExp(`\\s${nome}="[^"]*"`);
  if (valor === null) return abertura.replace(re, "");
  if (re.test(abertura)) return abertura.replace(re, () => ` ${nome}="${valor}"`);
  return abertura.replace(/\s*\/?>$/, (fim) => ` ${nome}="${valor}"${fim.trim()}`);
}

/** Nome, texto alternativo e visibilidade: ficam no primeiro `cNvPr` da âncora (num grupo, o do próprio grupo). */
export function comIdentidade(xml: string, m: { nome?: string; alt?: string; oculto?: boolean }): string {
  const X = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  return xml.replace(/<(?:\w+:)?cNvPr\s[^>]*>/, (tag) => {
    let t = tag;
    if (m.nome !== undefined) t = comAtributo(t, "name", X(m.nome));
    if (m.alt !== undefined) t = comAtributo(t, "descr", m.alt ? X(m.alt).replace(/\r?\n/g, "&#10;") : null);
    if (m.oculto !== undefined) t = comAtributo(t, "hidden", m.oculto ? "1" : null);
    return t;
  });
}

/** Troca o primeiro elemento `nome`: `f` recebe a abertura (sempre terminada em `>`), o miolo e o prefixo ("a:"). */
function trocar(xml: string, nome: string, f: (abertura: string, miolo: string, prefixo: string) => string, todos = false): string {
  const re = new RegExp(`<(\\w+:)?${nome}(\\s[^>]*?)?(?:/>|>([\\s\\S]*?)</(?:\\w+:)?${nome}>)`, todos ? "g" : "");
  return xml.replace(re, (_, p: string | undefined, attrs: string | undefined, miolo: string | undefined) => f(`<${p ?? ""}${nome}${attrs ?? ""}>`, miolo ?? "", p ?? ""));
}
const fechar = (abertura: string, miolo: string, prefixo: string, nome: string): string => (miolo ? `${abertura}${miolo}</${prefixo}${nome}>` : abertura.replace(/>$/, "/>"));
const alterar = (xml: string, nome: string, f: (abertura: string, miolo: string, prefixo: string) => [string, string], todos = false): string =>
  trocar(xml, nome, (a, m, p) => {
    const [a2, m2] = f(a, m, p);
    return fechar(a2, m2, p, nome);
  }, todos);

const tem = (xml: string, nome: string): boolean => new RegExp(`<(?:\\w+:)?${nome}[\\s/>]`).test(xml);
/** O prefixo do DrawingML neste trecho ("a:" em quase todo arquivo). */
const prefixoDe = (xml: string): string => /<(\w+:)?(?:prstGeom|custGeom|bodyPr|xfrm)[\s/>]/.exec(xml)?.[1] ?? "a:";

const PREENCHIMENTO = /^\s*<(\w+:)?(noFill|solidFill|gradFill|blipFill|pattFill|grpFill)(?:\s[^>]*?)?(?:\/>|>[\s\S]*?<\/(?:\w+:)?\2>)/;
const xmlCor = (a: string, cor: string | null): string => (cor === null ? `<${a}noFill/>` : `<${a}solidFill><${a}srgbClr val="${cor.replace("#", "").toUpperCase()}"/></${a}solidFill>`);

/** Separa o miolo em [até o fim do elemento `nome`, resto]; sem ele, ["", miolo]. */
function depoisDe(miolo: string, nome: string): [string, string] {
  const m = new RegExp(`<(?:\\w+:)?${nome}(?:\\s[^>]*?)?(?:/>|>[\\s\\S]*?</(?:\\w+:)?${nome}>)`).exec(miolo);
  const fim = m ? m.index + m[0].length : 0;
  return [miolo.slice(0, fim), miolo.slice(fim)];
}

// ------------------------------------------------------------------ posição

/** Põe a forma no retângulo dado (px da planilha). `virar` troca os espelhos (pontas das linhas). */
export function comPosicao(xml: string, aba: Aba, r: Retangulo, virar?: { h: boolean; v: boolean }): string {
  if (ehGrupo(xml)) return comPosicaoDoGrupo(xml, aba, r); // grupo: as partes acompanham
  const x = Math.max(0, r.x);
  const y = Math.max(0, r.y);
  const canto = (px: number, py: number, p: string): string => {
    const a = ancoraDePosicao(aba, px, py);
    return `<${p}col>${a.c}</${p}col><${p}colOff>${emu(a.dx)}</${p}colOff><${p}row>${a.l}</${p}row><${p}rowOff>${emu(a.dy)}</${p}rowOff>`;
  };
  const tamanho = `cx="${emu(r.w)}" cy="${emu(r.h)}"`;
  let s = xml;
  const raiz = /^\s*<(?:\w+:)?(\w+)/.exec(xml)?.[1];
  if (raiz === "absoluteAnchor") s = s.replace(/<((?:\w+:)?pos)\s[^>]*?\/>/, (_, t: string) => `<${t} x="${emu(x)}" y="${emu(y)}"/>`);
  else s = alterar(s, "from", (a, _m, p) => [a, canto(x, y, p)]);
  if (raiz === "twoCellAnchor") s = alterar(s, "to", (a, _m, p) => [a, canto(x + r.w, y + r.h, p)]);
  else s = s.replace(/<((?:\w+:)?ext)\s[^>]*?\/>/, (_, t: string) => `<${t} ${tamanho}/>`);
  return alterar(s, "spPr", (ab, miolo) => {
    const a = prefixoDe(miolo);
    const base = tem(miolo, "xfrm") ? miolo : `<${a}xfrm></${a}xfrm>${miolo}`;
    return [ab, alterar(base, "xfrm", (x1) => {
      let abre = x1;
      if (virar) abre = comAtributo(comAtributo(abre, "flipH", virar.h ? "1" : null), "flipV", virar.v ? "1" : null);
      return [abre, `<${a}off x="${emu(x)}" y="${emu(y)}"/><${a}ext ${tamanho}/>`];
    })];
  }, tem(xml, "AlternateContent")); // a versão de reserva (equações) anda junto
}

// ------------------------------------------------------------------ forma nova

const maiorId = (formas: string[]): number => Math.max(1, ...formas.flatMap((x) => [...x.matchAll(/<(?:\w+:)?cNvPr\s[^>]*?\bid="(\d+)"/g)].map((m) => Number(m[1]))));

/** XML de uma forma nova, como o Excel grava. `tipo`: um de `FORMAS`, de `LINHAS` ou "caixa" (caixa de texto). */
export function xmlDaForma(aba: Aba, tipo: string, r: Retangulo): string {
  const id = maiorId(aba.preservado?.formas ?? []) + 1;
  const tema = (val: string, sombra = ""): string => (sombra ? `<a:schemeClr val="${val}"><a:shade val="${sombra}"/></a:schemeClr>` : `<a:schemeClr val="${val}"/>`);
  const estilo = (ln: string, fundo: string, fonte: string): string =>
    `<xdr:style>${ln}${fundo}<a:effectRef idx="0">${tema("accent1")}</a:effectRef><a:fontRef idx="minor">${tema(fonte)}</a:fontRef></xdr:style>`;
  const geo = (prst: string): string => `<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>`;
  let corpo: string;
  if (LINHAS.some(([t]) => t === tipo)) {
    const pontas = tipo === "linha" ? "" : `<a:ln>${tipo === "setaDupla" ? '<a:headEnd type="triangle"/>' : ""}<a:tailEnd type="triangle"/></a:ln>`;
    corpo = `<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="${id}" name="Conector ${id}"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr>${geo(tipo === "linha" ? "line" : "straightConnector1")}${pontas}</xdr:spPr>${estilo(`<a:lnRef idx="1">${tema("accent1")}</a:lnRef>`, `<a:fillRef idx="0">${tema("accent1")}</a:fillRef>`, "tx1")}</xdr:cxnSp>`;
  } else {
    const caixa = tipo === "caixa";
    const nome = caixa ? "CaixaDeTexto" : (FORMAS.find(([t]) => t === tipo)?.[1] ?? "Forma");
    const pinta = caixa ? `<a:solidFill>${tema("lt1")}</a:solidFill><a:ln w="9525" cmpd="sng"><a:solidFill>${tema("lt1", "50000")}</a:solidFill></a:ln>` : "";
    const st = caixa
      ? estilo(`<a:lnRef idx="0">${tema("accent1")}</a:lnRef>`, `<a:fillRef idx="0">${tema("accent1")}</a:fillRef>`, "dk1")
      : estilo(`<a:lnRef idx="2">${tema("accent1", "50000")}</a:lnRef>`, `<a:fillRef idx="1">${tema("accent1")}</a:fillRef>`, "lt1");
    corpo = `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="${X(nome)} ${id}"/><xdr:cNvSpPr${caixa ? ' txBox="1"' : ""}/></xdr:nvSpPr><xdr:spPr>${geo(caixa ? "rect" : tipo)}${pinta}</xdr:spPr>${st}<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip"${caixa ? ' wrap="square"' : ""} rtlCol="0" anchor="${caixa ? "t" : "ctr"}"/><a:lstStyle/><a:p><a:pPr algn="${caixa ? "l" : "ctr"}"/><a:endParaRPr lang="pt-BR" sz="1100"/></a:p></xdr:txBody></xdr:sp>`;
  }
  const xml = `<xdr:twoCellAnchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:from></xdr:from><xdr:to></xdr:to>${corpo}<xdr:clientData/></xdr:twoCellAnchor>`;
  return comPosicao(xml, aba, r);
}

/** Cópia da forma, com outro número. A identidade única que o Excel dá a cada forma não pode se repetir. */
export function copiaDaForma(aba: Aba, xml: string, r: Retangulo): string {
  const id = maiorId(aba.preservado?.formas ?? []) + 1;
  const sem = xml.replace(/<((?:\w+:)?ext)\s[^>]*>\s*<\w+:creationId[^>]*\/>\s*<\/\1>/g, "").replace(/<((?:\w+:)?extLst)>\s*<\/\1>/g, "");
  return comPosicao(renumerar(sem, id), aba, r);
}

// ------------------------------------------------------------------ texto

export const textoDaForma = (f: Forma): string => f.paragrafos.map((p) => p.texto).join("\n");

const PARAGRAFO = /<(?:\w+:)?p(?:\s[^>]*?)?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?p>)/g;
const ELEMENTO = (nome: string): RegExp => new RegExp(`<(?:\\w+:)?${nome}(?:\\s[^>]*?)?(?:/>|>[\\s\\S]*?</(?:\\w+:)?${nome}>)`);

/** A forma com corpo de texto (as do arquivo podem vir sem). */
function comCorpo(xml: string): string {
  if (tem(xml, "txBody")) return xml;
  const p = /<(\w+:)?sp[\s>]/.exec(xml)?.[1] ?? "xdr:";
  const a = prefixoDe(xml);
  return xml.replace(/<\/(?:\w+:)?sp>/, (fim) => `<${p}txBody><${a}bodyPr rtlCol="0" anchor="ctr"/><${a}lstStyle/><${a}p><${a}pPr algn="ctr"/><${a}endParaRPr lang="pt-BR" sz="1100"/></${a}p></${p}txBody>${fim}`);
}

/** Troca o texto. Linhas iguais às de antes ficam como estavam; as outras herdam o formato do parágrafo no mesmo lugar. */
export function comTexto(xml: string, texto: string): string {
  // o texto deixa de vir da célula à qual a forma estava ligada
  const base = comCorpo(xml).replace(/\stextlink="[^"]+"/, ' textlink=""');
  return alterar(base, "txBody", (ab, miolo) => {
    const a = prefixoDe(miolo);
    const velhos = [...miolo.matchAll(PARAGRAFO)];
    const inicio = velhos[0]?.index ?? miolo.length;
    const novos = texto.replace(/\r\n?/g, "\n").split("\n").map((linha, i) => {
      const mesmo = velhos[i];
      if (mesmo && textoDoParagrafo(mesmo[1] ?? "") === linha) return mesmo[0];
      const modelo = (mesmo ?? velhos.at(-1))?.[1] ?? "";
      const pPr = ELEMENTO("pPr").exec(modelo)?.[0] ?? "";
      const rPr = (ELEMENTO("rPr").exec(modelo) ?? ELEMENTO("endParaRPr").exec(modelo))?.[0].replace(/endParaRPr/g, "rPr") ?? `<${a}rPr lang="pt-BR" sz="1100"/>`;
      return `<${a}p>${pPr}${linha ? `<${a}r>${rPr}<${a}t>${X(linha)}</${a}t></${a}r>` : rPr.replace(/(<\/?(?:\w+:)?)rPr/g, "$1endParaRPr")}</${a}p>`;
    });
    return [ab, miolo.slice(0, inicio) + novos.join("")];
  });
}

// ------------------------------------------------------------------ aparência

/** Aplica só o que foi pedido em `m`; o resto da forma fica como está. */
export function comAparencia(xml: string, m: Partial<Aparencia>): string {
  let s = xml;
  if (m.rotacao !== undefined) {
    // no arquivo, em 60 000 avos de grau no xfrm; 0 tira o atributo (como o Excel grava)
    const graus = ((Math.round(m.rotacao) % 360) + 360) % 360;
    s = alterar(s, "spPr", (ab, miolo) => {
      const a = prefixoDe(miolo);
      const base = tem(miolo, "xfrm") ? miolo : `<${a}xfrm></${a}xfrm>${miolo}`;
      return [ab, alterar(base, "xfrm", (abre, dentro) => [comAtributo(abre, "rot", graus ? String(graus * 60000) : null), dentro])];
    });
  }
  if (m.geometria !== undefined && tem(s, "prstGeom")) s = alterar(s, "prstGeom", (ab, _m, a) => [comAtributo(ab, "prst", m.geometria!), `<${a}avLst/>`]);
  const mexeLinha = m.linha !== undefined || m.espessura !== undefined || m.setaInicio !== undefined || m.setaFim !== undefined;
  if (m.fundo !== undefined || mexeLinha) {
    s = alterar(s, "spPr", (ab, miolo) => {
      const a = prefixoDe(miolo);
      // ordem do formato: posição, geometria, preenchimento, contorno, efeitos
      let [antes, resto] = depoisDe(miolo, tem(miolo, "custGeom") ? "custGeom" : tem(miolo, "prstGeom") ? "prstGeom" : "xfrm");
      const cheio = PREENCHIMENTO.exec(resto)?.[0] ?? "";
      resto = resto.slice(cheio.length);
      antes += m.fundo === undefined ? cheio : xmlCor(a, m.fundo);
      if (mexeLinha) {
        if (!/^\s*<(?:\w+:)?ln[\s/>]/.test(resto)) resto = `<${a}ln/>${resto}`;
        resto = alterar(resto, "ln", (abre, dentro) => {
          let d = dentro;
          if (m.linha !== undefined) d = xmlCor(a, m.linha) + d.replace(PREENCHIMENTO, "");
          for (const [ponta, liga] of [["headEnd", m.setaInicio], ["tailEnd", m.setaFim]] as const) {
            if (liga === undefined) continue;
            d = d.replace(ELEMENTO(ponta), "");
            if (!liga) continue;
            const nova = `<${a}${ponta} type="triangle"/>`;
            const onde = d.search(ponta === "headEnd" ? /<(?:\w+:)?(?:tailEnd|extLst)[\s/>]/ : /<(?:\w+:)?extLst[\s/>]/);
            d = onde < 0 ? d + nova : d.slice(0, onde) + nova + d.slice(onde);
          }
          return [m.espessura === undefined ? abre : comAtributo(abre, "w", String(emu(m.espessura))), d];
        });
      }
      return [ab, antes + resto];
    });
  }
  if (temEquacao(s)) {
    // a letra da equação tem elementos próprios (m:rPr): é escrita de novo inteira
    const eq = lerOmml(s);
    if (eq && (m.tamanho !== undefined || m.corTexto !== undefined)) s = comEquacao(s, eq.no, m.tamanho ?? eq.tamanho, m.corTexto ?? eq.cor ?? "#000000");
    return s;
  }
  const mexeLetra = m.negrito !== undefined || m.italico !== undefined || m.tamanho !== undefined || m.corTexto !== undefined;
  if (mexeLetra || m.alinhamento !== undefined || m.ancoraTexto !== undefined) {
    s = alterar(comCorpo(s), "txBody", (ab, miolo) => {
      const a = prefixoDe(miolo);
      let t = m.ancoraTexto === undefined ? miolo : alterar(miolo, "bodyPr", (x, d) => [comAtributo(x, "anchor", m.ancoraTexto!), d]);
      t = alterar(t, "p", (abre, dentro) => {
        let d = dentro;
        if (m.alinhamento !== undefined) {
          const algn = { left: "l", center: "ctr", right: "r" }[m.alinhamento];
          d = tem(d, "pPr") ? alterar(d, "pPr", (x, k) => [comAtributo(x, "algn", algn), k]) : `<${a}pPr algn="${algn}"/>${d}`;
        }
        if (mexeLetra) {
          // todo trecho precisa ter onde guardar o formato
          d = d.replace(/(<(?:\w+:)?r>)(?!\s*<(?:\w+:)?rPr)/g, (_, r: string) => `${r}<${a}rPr lang="pt-BR"/>`);
          if (!tem(d, "rPr") && !tem(d, "endParaRPr")) d += `<${a}endParaRPr lang="pt-BR" sz="1100"/>`;
          for (const nome of ["rPr", "endParaRPr"]) {
            d = alterar(d, nome, (x, k) => {
              let abreR = x;
              if (m.tamanho !== undefined) abreR = comAtributo(abreR, "sz", String(Math.round(m.tamanho * 100)));
              if (m.negrito !== undefined) abreR = comAtributo(abreR, "b", m.negrito ? "1" : "0");
              if (m.italico !== undefined) abreR = comAtributo(abreR, "i", m.italico ? "1" : "0");
              if (m.corTexto === undefined) return [abreR, k];
              const [contorno, resto] = depoisDe(k, "ln");
              return [abreR, contorno + xmlCor(a, m.corTexto) + resto.replace(PREENCHIMENTO, "")]; // no WordArt, tira o degradê
            }, true);
          }
        }
        return [abre, d];
      }, true);
      return [ab, t];
    });
  }
  return s;
}

/** A aparência de agora, para mostrar na caixa e comparar com o que foi escolhido. */
export function aparenciaDe(f: Forma): Aparencia {
  const p = f.paragrafos[0];
  return {
    geometria: f.geometria, fundo: f.fundo, linha: f.linha, espessura: f.espessura, setaInicio: f.setaInicio, setaFim: f.setaFim,
    negrito: !!p?.negrito, italico: !!p?.italico, tamanho: f.equacao?.tamanho ?? p?.tamanho ?? 11, corTexto: f.equacao?.cor ?? p?.cor ?? (f.caixaDeTexto ? "#000000" : "#FFFFFF"),
    alinhamento: p?.alinhamento ?? "center", ancoraTexto: f.ancoraTexto, rotacao: Math.round(f.rotacao ?? 0),
  };
}

// ------------------------------------------------------------------ grupos

const RAIZ_DESENHO = /<((?:\w+:)?)(sp|cxnSp|grpSp|pic|graphicFrame)[\s>][\s\S]*<\/\1\2>/;

/** O elemento de desenho de dentro da âncora (sp, cxnSp, grpSp…). */
function elementoDaAncora(xml: string): string {
  // from, to, pos e ext da âncora não têm elementos de desenho: basta achar o primeiro
  const semAncora = xml;
  // o primeiro elemento de desenho, inteiro (com os de dentro)
  const abre = /<((?:\w+:)?)(sp|cxnSp|grpSp|pic|graphicFrame)[\s>]/.exec(semAncora);
  if (!abre) return "";
  const nome = `${abre[1]}${abre[2]}`;
  let nivel = 0;
  const re = new RegExp(`<(/?)${nome.replace(":", "\\:")}(?=[\\s>/])([^>]*?)(/?)>`, "g");
  re.lastIndex = abre.index;
  for (let m = re.exec(semAncora); m; m = re.exec(semAncora)) {
    if (m[1]) nivel--;
    else if (!m[3]) nivel++;
    if (nivel === 0) return semAncora.slice(abre.index, m.index + m[0].length);
  }
  return RAIZ_DESENHO.exec(semAncora)?.[0] ?? "";
}

export const ehGrupo = (xml: string): boolean => /^<(?:\w+:)?grpSp[\s>]/.test(elementoDaAncora(xml));

/** Troca off/ext (e, sem `soFora`, chOff/chExt) do xfrm do grupo. */
function comXfrmDoGrupo(grupo: string, x: number, y: number, w: number, h: number, soFora: boolean): string {
  return alterar(grupo, "grpSpPr", (ab, miolo) => {
    const a = prefixoDe(miolo);
    const base = tem(miolo, "xfrm") ? miolo : `<${a}xfrm></${a}xfrm>${miolo}`;
    return [ab, alterar(base, "xfrm", (x1, m) => {
      const ch = soFora ? [/<(?:\w+:)?chOff\s[^>]*\/>/.exec(m)?.[0] ?? `<${a}chOff x="${emu(x)}" y="${emu(y)}"/>`, /<(?:\w+:)?chExt\s[^>]*\/>/.exec(m)?.[0] ?? `<${a}chExt cx="${emu(w)}" cy="${emu(h)}"/>`].join("") : `<${a}chOff x="${emu(x)}" y="${emu(y)}"/><${a}chExt cx="${emu(w)}" cy="${emu(h)}"/>`;
      return [x1, `<${a}off x="${emu(x)}" y="${emu(y)}"/><${a}ext cx="${emu(w)}" cy="${emu(h)}"/>${ch}`];
    })];
  });
}

/** O grupo no retângulo `r`: muda a âncora e o off/ext do grupo; as partes acompanham (chOff/chExt ficam). */
function comPosicaoDoGrupo(xml: string, aba: Aba, r: Retangulo): string {
  const x = Math.max(0, r.x);
  const y = Math.max(0, r.y);
  const canto = (px: number, py: number, p: string): string => {
    const a = ancoraDePosicao(aba, px, py);
    return `<${p}col>${a.c}</${p}col><${p}colOff>${emu(a.dx)}</${p}colOff><${p}row>${a.l}</${p}row><${p}rowOff>${emu(a.dy)}</${p}rowOff>`;
  };
  const el = elementoDaAncora(xml);
  const raiz = /^\s*<(?:\w+:)?(\w+)/.exec(xml)?.[1];
  let ancora = xml.replace(el, "\u0000");
  if (raiz === "absoluteAnchor") ancora = ancora.replace(/<((?:\w+:)?pos)\s[^>]*?\/>/, (_, t: string) => `<${t} x="${emu(x)}" y="${emu(y)}"/>`);
  else ancora = alterar(ancora, "from", (a, _m, p) => [a, canto(x, y, p)]);
  if (raiz === "twoCellAnchor") ancora = alterar(ancora, "to", (a, _m, p) => [a, canto(x + r.w, y + r.h, p)]);
  else ancora = ancora.replace(/<((?:\w+:)?ext)\s[^>]*?\/>/, (_, t: string) => `<${t} cx="${emu(r.w)}" cy="${emu(r.h)}"/>`);
  return ancora.replace("\u0000", comXfrmDoGrupo(el, x, y, r.w, r.h, true));
}

/** Numera de novo todas as formas (cNvPr id) a partir de `id`: cópias e grupos não podem repetir número. */
function renumerar(xml: string, id: number): string {
  let n = id;
  return xml.replace(/(<(?:\w+:)?cNvPr\s[^>]*?\bid=")\d+"/g, (_, a: string) => `${a}${n++}"`);
}

/**
 * Junta formas num grupo (Agrupar do Excel). `itens`: o XML de cada uma (como em `Aba.preservado.formas`) e o
 * retângulo dela na tela. O grupo fica no retângulo que cobre todas, na ordem dada (a última por cima).
 */
export function agruparFormas(aba: Aba, itens: Array<{ xml: string; r: Retangulo }>): string {
  const x = Math.min(...itens.map((i) => i.r.x));
  const y = Math.min(...itens.map((i) => i.r.y));
  const w = Math.max(...itens.map((i) => i.r.x + i.r.w)) - x;
  const h = Math.max(...itens.map((i) => i.r.y + i.r.h)) - y;
  // cada parte com a posição absoluta: o grupo novo usa as mesmas coordenadas dentro e fora (chOff = off)
  const partes = itens.map(({ xml, r }) => elementoDaAncora(ehGrupo(xml) ? comPosicaoDoGrupo(xml, aba, r) : comPosicao(xml, aba, r))).join("");
  const id = maiorId(aba.preservado?.formas ?? []) + 1;
  const grupo = `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="${id}" name="Grupo ${id}"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/><a:chOff x="${emu(x)}" y="${emu(y)}"/><a:chExt cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm></xdr:grpSpPr>${partes}</xdr:grpSp>`;
  const xml = `<xdr:twoCellAnchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:from></xdr:from><xdr:to></xdr:to>${grupo}<xdr:clientData/></xdr:twoCellAnchor>`;
  return comPosicaoDoGrupo(xml, aba, { x, y, w, h });
}

/**
 * Desfaz o grupo (Desagrupar do Excel): cada parte de primeiro nível vira uma forma solta, no mesmo lugar.
 * `r` = o retângulo do grupo na tela. Grupos de dentro continuam grupos.
 */
export function desagruparForma(aba: Aba, xml: string, r: Retangulo): string[] {
  const grupo = elementoDaAncora(xml);
  const xfrm = /<(?:\w+:)?grpSpPr[\s>][\s\S]*?<(?:\w+:)?xfrm[^>]*>([\s\S]*?)<\/(?:\w+:)?xfrm>/.exec(grupo)?.[1] ?? "";
  const num = (nome: string, a: string): number => Number(new RegExp(`<(?:\\w+:)?${nome}\\s[^>]*?\\b${a}="(-?\\d+)"`).exec(xfrm)?.[1] ?? 0);
  const ch = [num("chOff", "x"), num("chOff", "y"), num("chExt", "cx") || num("ext", "cx"), num("chExt", "cy") || num("ext", "cy")] as const;
  const xmlns = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
  // as partes de primeiro nível: tira o cabeçalho do grupo e separa elemento por elemento
  const miolo = grupo.replace(/^<(?:\w+:)?grpSp[^>]*>/, "").replace(/<\/(?:\w+:)?grpSp>$/, "").replace(/<(?:\w+:)?nvGrpSpPr>[\s\S]*?<\/(?:\w+:)?nvGrpSpPr>/, "").replace(/<(?:\w+:)?grpSpPr[\s>][\s\S]*?<\/(?:\w+:)?grpSpPr>|<(?:\w+:)?grpSpPr\/>/, "");
  const saida: string[] = [];
  let resto = miolo;
  for (let parte = elementoDaAncora(resto); parte; parte = elementoDaAncora(resto)) {
    resto = resto.slice(resto.indexOf(parte) + parte.length);
    const filho = /^<(?:\w+:)?grpSp[\s>]/.test(parte);
    const fx = new RegExp(`<(?:\\w+:)?${filho ? "grpSpPr" : "spPr"}[\\s>][\\s\\S]*?<(?:\\w+:)?xfrm[^>]*>([\\s\\S]*?)</(?:\\w+:)?xfrm>`).exec(parte)?.[1] ?? "";
    const n = (nome: string, a: string): number => Number(new RegExp(`<(?:\\w+:)?${nome}\\s[^>]*?\\b${a}="(-?\\d+)"`).exec(fx)?.[1] ?? 0);
    const sx = ch[2] ? r.w / ch[2] : 1;
    const sy = ch[3] ? r.h / ch[3] : 1;
    const rp = { x: r.x + (n("off", "x") - ch[0]) * sx, y: r.y + (n("off", "y") - ch[1]) * sy, w: n("ext", "cx") * sx, h: n("ext", "cy") * sy };
    const ancora = `<xdr:twoCellAnchor ${xmlns}><xdr:from></xdr:from><xdr:to></xdr:to>${parte}<xdr:clientData/></xdr:twoCellAnchor>`;
    saida.push(filho ? comPosicaoDoGrupo(ancora, aba, rp) : comPosicao(ancora, aba, rp));
  }
  return saida;
}

/**
 * Muda só uma das formas de um grupo: `parte` é a posição dela entre as formas do XML (`Forma.parte`), e `f` recebe e
 * devolve o elemento dela. Devolvendo "", a forma sai do grupo.
 */
export function comParte(xml: string, parte: number, f: (elemento: string) => string): string {
  const abre = [...xml.matchAll(/<((?:\w+:)?(?:sp|cxnSp))[\s>]/g)][parte];
  if (!abre) return xml;
  const fecha = `</${abre[1]}>`; // uma forma nunca tem outra dentro
  const fim = xml.indexOf(fecha, abre.index);
  if (fim < 0) return xml;
  return xml.slice(0, abre.index) + f(xml.slice(abre.index, fim + fecha.length)) + xml.slice(fim + fecha.length);
}

// ------------------------------------------------------------------ SmartArt

/** Tamanho de dentro ainda desconhecido: só com as larguras da aba se sabe (`ajustarDiagrama`). */
const A_MEDIR = '<a:chExt cx="0" cy="0"/>';

/**
 * SmartArt vira um grupo de formas comuns: `ancora` é a do arquivo, e `desenho`, a figura pronta que o Excel guarda junto
 * (`xl/diagrams/drawingN.xml`). Aparece, imprime e volta no arquivo salvo, mas deixa de ser editável como SmartArt.
 */
export function diagramaComoGrupo(ancora: string, desenho: string): string | null {
  const arvore = /<dsp:spTree[\s>]([\s\S]*)<\/dsp:spTree>/.exec(desenho)?.[1] ?? "";
  const formas = [...arvore.matchAll(/<dsp:sp[\s>][\s\S]*?<\/dsp:sp>/g)].map(([x]) =>
    x
      .replace(/<dsp:sp(?:\s[^>]*)?>/, '<dsp:sp macro="" textlink="">')
      .replace(/<dsp:txXfrm[\s>][\s\S]*?<\/dsp:txXfrm>/, "")
      // figuras e links moram em arquivos à parte, que não vêm junto
      .replace(/<a:blipFill[\s>][\s\S]*?<\/a:blipFill>/g, "<a:noFill/>")
      .replace(/<a:(hlinkClick|hlinkHover)(\s[^>]*?)?(\/>|>[\s\S]*?<\/a:\1>)/g, "")
      .replace(/<(\/?)dsp:/g, "<$1xdr:"));
  const quadro = elementoDaAncora(ancora);
  if (!formas.length || !/^<(?:\w+:)?graphicFrame[\s>]/.test(quadro)) return null;
  const nome = X(attr(primeiro(quadro, "cNvPr"), "name") ?? "Diagrama");
  const id = Number(attr(primeiro(quadro, "cNvPr"), "id") ?? 1);
  const grupo = `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="${id}" name="${nome}"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/>${A_MEDIR}</a:xfrm></xdr:grpSpPr>${formas.join("")}</xdr:grpSp>`;
  return ancora.replace(quadro, () => renumerar(grupo, id * 1000)); // números próprios: os do diagrama são todos 0
}

/** Dá ao grupo de um SmartArt recém-lido o tamanho que ele ocupa na aba. As outras formas ficam como estão. */
export function ajustarDiagrama(aba: Aba, xml: string): string {
  if (!xml.includes(A_MEDIR)) return xml;
  const f = lerFormas([xml], []).at(-1);
  if (!f) return xml;
  const r = retanguloDaForma(aba, f);
  return comPosicaoDoGrupo(xml.replace(A_MEDIR, `<a:chExt cx="${emu(r.w)}" cy="${emu(r.h)}"/>`), aba, r);
}

export { comPosicaoDoGrupo, renumerar };

// ------------------------------------------------------------------ WordArt, equação e desenho à mão

const NS_FORMA = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const hexa = (c: string): string => c.replace("#", "").toUpperCase();

function xmlSolto(aba: Aba, r: Retangulo, corpo: string): string {
  return comPosicao(`<xdr:twoCellAnchor ${NS_FORMA}><xdr:from></xdr:from><xdr:to></xdr:to>${corpo}<xdr:clientData/></xdr:twoCellAnchor>`, aba, r);
}
const cabeca = (id: number, nome: string, caixa = true, alt = ""): string => `<xdr:nvSpPr><xdr:cNvPr id="${id}" name="${nome} ${id}"${alt ? ` descr="${X(alt)}"` : ""}/><xdr:cNvSpPr${caixa ? ' txBox="1"' : ""}/></xdr:nvSpPr>`;

/** Um risco à mão. `opacidade` menor que 1: marcador de texto. */
export function xmlDoRisco(aba: Aba, pontos: Ponto2[], cor: string, espessura: number, opacidade = 1): string {
  const { xml, r } = geometriaDoRisco(pontos);
  const alfa = opacidade < 1 ? `<a:alpha val="${Math.round(opacidade * 100000)}"/>` : "";
  return xmlSolto(aba, r, `<xdr:sp macro="" textlink="">${cabeca(maiorId(aba.preservado?.formas ?? []) + 1, "Tinta", false)}<xdr:spPr>${xml}<a:noFill/><a:ln w="${emu(espessura)}" cap="rnd"><a:solidFill><a:srgbClr val="${hexa(cor)}">${alfa}</a:srgbClr></a:solidFill><a:round/></a:ln></xdr:spPr></xdr:sp>`);
}

export function xmlDoWordArt(aba: Aba, texto: string, estilo: EstiloWordArt, tamanho: number, transformacao: string, r: Retangulo): string {
  const rPr = (nome: string): string => `<a:${nome} lang="pt-BR" sz="${Math.round(tamanho * 100)}" b="1">${xmlEstiloWordArt(estilo)}</a:${nome}>`;
  const paragrafos = texto.split("\n").map((l) => `<a:p><a:pPr algn="ctr"/>${l ? `<a:r>${rPr("rPr")}<a:t>${X(l)}</a:t></a:r>` : rPr("endParaRPr")}</a:p>`).join("");
  return xmlSolto(aba, r, `<xdr:sp macro="" textlink="">${cabeca(maiorId(aba.preservado?.formas ?? []) + 1, "WordArt")}<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></xdr:spPr><xdr:txBody><a:bodyPr wrap="none" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="ctr">${warp(transformacao)}</a:bodyPr><a:lstStyle/>${paragrafos}</xdr:txBody></xdr:sp>`);
}
const warp = (t: string, a = "a:"): string => (t === "textNoShape" ? "" : `<${a}prstTxWarp prst="${t}"><${a}avLst/></${a}prstTxWarp>`);

/** Troca o estilo da letra, a transformação ou os dois. */
export function comWordArt(xml: string, m: { estilo?: EstiloWordArt | undefined; transformacao?: string | undefined; tamanho?: number | undefined }): string {
  return alterar(comCorpo(xml), "txBody", (ab, miolo) => {
    const a = prefixoDe(miolo);
    let t = miolo;
    if (m.transformacao !== undefined) t = alterar(t, "bodyPr", (x, d) => [x, warp(m.transformacao!, a) + d.replace(ELEMENTO("prstTxWarp"), "")]);
    if (m.estilo) {
      t = t.replace(/(<(?:\w+:)?r>)(?!\s*<(?:\w+:)?rPr)/g, (_, r: string) => `${r}<${a}rPr lang="pt-BR"/>`);
      for (const nome of ["rPr", "endParaRPr"])
        t = alterar(t, nome, (x, d) => [comAtributo(x, "b", "1"), xmlEstiloWordArt(m.estilo!) + depoisDe(d, "ln")[1].replace(PREENCHIMENTO, "").replace(ELEMENTO("effectLst"), "")], true);
    }
    if (m.tamanho !== undefined) for (const nome of ["rPr", "endParaRPr"]) t = alterar(t, nome, (x, d) => [comAtributo(x, "sz", String(Math.round(m.tamanho! * 100))), d], true);
    return [ab, t];
  });
}

const corpoDaEquacao = (dentro: string): string => `<xdr:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"/><a:lstStyle/><a:p>${dentro}</a:p></xdr:txBody>`;
const textoReserva = (no: No, tamanho: number, cor: string): string => `<a:pPr algn="ctr"/><a:r><a:rPr lang="pt-BR" sz="${Math.round(tamanho * 100)}"><a:solidFill><a:srgbClr val="${hexa(cor)}"/></a:solidFill><a:latin typeface="Cambria Math"/></a:rPr><a:t>${X(paraTexto(no))}</a:t></a:r>`;

/** Caixa com uma equação do Office. Programas que não a conhecem mostram o texto corrido (`Fallback`). */
export function xmlDaEquacao(aba: Aba, no: No, tamanho: number, cor: string, r: Retangulo): string {
  const id = maiorId(aba.preservado?.formas ?? []) + 1;
  const sp = (corpo: string): string => `<xdr:sp macro="" textlink="">${cabeca(id, "Equação", true, paraTexto(no))}<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></xdr:spPr>${corpo}</xdr:sp>`;
  return xmlSolto(aba, r, `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">${sp(corpoDaEquacao(escreverOmml(no, tamanho, cor)))}</mc:Choice><mc:Fallback>${sp(corpoDaEquacao(textoReserva(no, tamanho, cor)))}</mc:Fallback></mc:AlternateContent>`);
}

/** Troca a equação da caixa (e o texto de reserva, se houver). */
export function comEquacao(xml: string, no: No, tamanho: number, cor: string): string {
  const nova = escreverOmml(no, tamanho, cor);
  const s = xml.replace(/<((?:\w+:)?m)\s[^>]*>\s*<(?:\w+:)?oMath[\s\S]*?<\/(?:\w+:)?oMath(?:Para)?>\s*<\/\1>/, () => nova);
  const i = s.search(/<(?:\w+:)?Fallback[\s>]/);
  if (i < 0) return comIdentidade(s, { alt: paraTexto(no) });
  const reserva = s.slice(i).replace(/<((?:\w+:)?p)(?:\s[^>]*)?>[\s\S]*<\/\1>/, () => `<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${textoReserva(no, tamanho, cor)}</a:p>`);
  return comIdentidade(s.slice(0, i), { alt: paraTexto(no) }) + reserva;
}

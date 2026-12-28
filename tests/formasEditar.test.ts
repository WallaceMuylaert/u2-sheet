import { describe, expect, it } from "vitest";
import { lerFormas, retanguloDaForma } from "../src/formas";
import { agruparFormas, comParte, comAparencia, comPosicao, comTexto, copiaDaForma, desagruparForma, ehGrupo, FORMAS, LINHAS, textoDaForma, xmlDaForma } from "../src/formasEditar";
import { htmlDeImpressao, intervaloDeImpressao } from "../src/impressao";
import { lerCsv } from "../src/csv";
import { escreverXlsx } from "../src/escrever";
import { lerXlsx } from "../src/xlsx";
import type { Aba } from "../src/model";

const nova = () => lerCsv("a;b\n1;2");
const uma = (xml: string) => lerFormas([xml], [])[0]!;
const R = { x: 100, y: 50, w: 150, h: 90 };
/** Toda tag aberta é fechada na ordem. */
function bemFormado(xml: string): boolean {
  const pilha: string[] = [];
  for (const m of xml.matchAll(/<(\/?)([\w:]+)[^>]*?(\/?)>/g)) {
    if (m[3]) continue;
    if (m[1]) {
      if (pilha.pop() !== m[2]) return false;
    } else pilha.push(m[2]!);
  }
  return !pilha.length;
}

describe("criar formas", () => {
  it("todas as figuras e linhas saem bem formadas, no lugar pedido", () => {
    const aba = nova().abas[0]!;
    for (const [tipo] of [...FORMAS, ...LINHAS, ["caixa", ""]] as Array<[string, string]>) {
      const xml = xmlDaForma(aba, tipo, R);
      expect(bemFormado(xml), tipo).toBe(true);
      const f = uma(xml);
      const r = retanguloDaForma(aba, f);
      for (const k of ["x", "y", "w", "h"] as const) expect(r[k], `${tipo} ${k}`).toBeCloseTo(R[k], 1);
    }
    expect(uma(xmlDaForma(aba, "caixa", R))).toMatchObject({ caixaDeTexto: true, fundo: "#FFFFFF" });
    expect(uma(xmlDaForma(aba, "ellipse", R))).toMatchObject({ geometria: "ellipse", fundo: "#4472C4" });
    expect(uma(xmlDaForma(aba, "setaDupla", R))).toMatchObject({ conector: true, setaInicio: true, setaFim: true });
  });

  it("salvar e reabrir mantém a forma, o texto e as cores", () => {
    const p = nova();
    const aba = p.abas[0]!;
    const xml = comAparencia(comTexto(xmlDaForma(aba, "rect", R), "Olá & <tchau>\nlinha 2"), { fundo: "#FF0000", linha: null, negrito: true });
    aba.preservado = { formas: [xml] };
    const a = lerXlsx(escreverXlsx(p)).abas[0]!;
    const f = lerFormas(a.preservado!.formas!, [])[0]!;
    expect(textoDaForma(f)).toBe("Olá & <tchau>\nlinha 2");
    expect(f).toMatchObject({ fundo: "#FF0000", linha: null });
    expect(f.paragrafos.every((x) => x.negrito)).toBe(true);
  });
});

describe("alterar formas", () => {
  const DO_ARQUIVO = `<xdr:twoCellAnchor editAs="oneCell" xmlns:xdr="x" xmlns:a="y"><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp macro="" textlink="$A$1"><xdr:nvSpPr><xdr:cNvPr id="7" name="Aviso"><a:extLst><a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}"><a16:creationId xmlns:a16="z" id="{1}"/></a:ext></a:extLst></xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 9000"/></a:avLst></a:prstGeom><a:ln w="12700" cap="rnd"><a:noFill/><a:prstDash val="dash"/></a:ln><a:effectLst><a:outerShdw blurRad="1"><a:srgbClr val="123456"/></a:outerShdw></a:effectLst><a:extLst><a:ext uri="{q}"><a14:hiddenFill xmlns:a14="w"><a:solidFill><a:srgbClr val="ABCDEF"/></a:solidFill></a14:hiddenFill></a:ext></a:extLst></xdr:spPr><xdr:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent2"/></a:fillRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></xdr:style><xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400" u="sng"/><a:t>um</a:t></a:r><a:r><a:rPr sz="900" b="1"/><a:t> dois</a:t></a:r></a:p><a:p><a:pPr algn="r"/><a:r><a:t>três</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>`;

  it("sem contorno não quer dizer sem preenchimento, e o preenchimento escondido não conta", () => {
    expect(uma(DO_ARQUIVO)).toMatchObject({ linha: null, fundo: "#ED7D31" });
  });

  it("mudar a cor mantém tracejado, sombra e extensões, na ordem do formato", () => {
    const x = comAparencia(DO_ARQUIVO, { fundo: "#00FF00", linha: "#0000FF", espessura: 2 });
    expect(bemFormado(x)).toBe(true);
    expect(uma(x)).toMatchObject({ fundo: "#00FF00", linha: "#0000FF", espessura: 2 });
    expect(x).toContain('<a:ln w="19050" cap="rnd"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill><a:prstDash val="dash"/></a:ln><a:effectLst>');
    expect(x).toContain("hiddenFill");
    expect(x).toMatch(/<\/a:prstGeom><a:solidFill>/);
    const sem = comAparencia(x, { fundo: null });
    expect(uma(sem).fundo).toBeNull();
    expect(sem.match(/00FF00/)).toBeNull();
  });

  it("mudar só uma linha do texto não toca no formato das outras; a ligação com a célula é desfeita", () => {
    const x = comTexto(DO_ARQUIVO, "um dois\nTRÊS $& ok\nquatro");
    expect(bemFormado(x)).toBe(true);
    expect(x).toContain('<a:rPr sz="900" b="1"/><a:t> dois</a:t>');
    expect(textoDaForma(uma(x))).toBe("um dois\nTRÊS $& ok\nquatro");
    expect(uma(x).paragrafos.map((p) => p.alinhamento)).toEqual(["left", "right", "right"]);
    expect(x).toContain('textlink=""');
    expect(textoDaForma(uma(comTexto(x, "")))).toBe("");
  });

  it("formato da letra vale para todos os trechos e mantém o resto (sublinhado)", () => {
    const x = comAparencia(DO_ARQUIVO, { tamanho: 20, corTexto: "#112233", negrito: false, alinhamento: "center", ancoraTexto: "b" });
    expect(bemFormado(x)).toBe(true);
    expect(x.match(/sz="2000"/g)).toHaveLength(3);
    expect(x).toContain('u="sng"');
    const f = uma(x);
    expect(f.ancoraTexto).toBe("b");
    for (const p of f.paragrafos) expect(p).toMatchObject({ tamanho: 20, cor: "#112233", negrito: false, alinhamento: "center" });
  });

  it("mover e virar uma linha; âncoras de uma célula e absoluta", () => {
    const aba = nova().abas[0]!;
    const l = comPosicao(xmlDaForma(aba, "seta", R), aba, { x: 10, y: 20, w: 30, h: 0 }, { h: true, v: false });
    expect(uma(l)).toMatchObject({ virarH: true, virarV: false });
    expect(uma(comPosicao(l, aba, R)).virarH).toBe(true); // mover não desvira
    const um = DO_ARQUIVO.replace(/twoCellAnchor/g, "oneCellAnchor").replace(/<xdr:to>.*<\/xdr:to>/, '<xdr:ext cx="9525" cy="9525"/>');
    const abs = um.replace(/oneCellAnchor/g, "absoluteAnchor").replace(/<xdr:from>.*<\/xdr:from>/, '<xdr:pos x="0" y="0"/>');
    for (const x of [um, abs, DO_ARQUIVO]) {
      const r = retanguloDaForma(aba, uma(comPosicao(x, aba, R)));
      expect(r.x).toBeCloseTo(R.x, 1);
      expect(r.y).toBeCloseTo(R.y, 1);
      expect(r.w).toBeCloseTo(R.w, 1);
      expect(r.h).toBeCloseTo(R.h, 1);
    }
  });

  it("a cópia tem outro número e perde a identidade única", () => {
    const aba = { ...nova().abas[0]!, preservado: { formas: [DO_ARQUIVO] } } as Aba;
    const c = copiaDaForma(aba, DO_ARQUIVO, R);
    expect(bemFormado(c)).toBe(true);
    expect(c).toContain('id="8" name="Aviso"');
    expect(c).not.toContain("creationId");
    expect(c).toContain("hiddenFill");
  });

  it("a forma fora dos dados entra na área de impressão", () => {
    const aba = nova().abas[0]!;
    expect(intervaloDeImpressao(aba)).toMatchObject({ l2: 1, c2: 1 });
    aba.preservado = { formas: [xmlDaForma(aba, "rect", { x: 0, y: 0, w: [0, 1, 2, 3, 4].reduce((n, c) => n + (aba.largurasColunas.get(c) ?? aba.larguraPadrao), 0), h: aba.alturaPadrao * 8 })] };
    expect(intervaloDeImpressao(aba)).toMatchObject({ l2: 7, c2: 4 });
    expect(htmlDeImpressao(aba, [])).toContain("<table");
  });
});

describe("girar formas", () => {
  it("grava a rotação no xfrm, em 60 000 avos de grau, e ela volta ao ler", () => {
    const aba = nova().abas[0]!;
    const xml = comAparencia(xmlDaForma(aba, "rect", R), { rotacao: 45 });
    expect(bemFormado(xml)).toBe(true);
    expect(xml).toMatch(/<a:xfrm[^>]*\srot="2700000"/);
    expect(uma(xml).rotacao).toBe(45);
  });

  it("normaliza para 0 a 359 (negativo gira para o outro lado) e 0 tira o atributo", () => {
    const aba = nova().abas[0]!;
    const base = xmlDaForma(aba, "rect", R);
    expect(uma(comAparencia(base, { rotacao: -90 })).rotacao).toBe(270);
    expect(uma(comAparencia(base, { rotacao: 450 })).rotacao).toBe(90);
    const zerada = comAparencia(comAparencia(base, { rotacao: 30 }), { rotacao: 0 });
    expect(zerada).not.toMatch(/\srot="/);
    expect(uma(zerada).rotacao).toBe(0);
  });

  it("girar não mexe no espelhamento nem na posição, e o resto da aparência continua", () => {
    const aba = nova().abas[0]!;
    const virada = comPosicao(xmlDaForma(aba, "rect", R), aba, R, { h: true, v: false });
    const g = uma(comAparencia(virada, { rotacao: 90, fundo: "#FF0000" }));
    expect(g.rotacao).toBe(90);
    expect(g.fundo).toBe("#FF0000");
    expect(retanguloDaForma(aba, g)).toEqual(retanguloDaForma(aba, uma(virada)));
    expect(comAparencia(virada, { rotacao: 90 })).toMatch(/flipH="1"/);
  });
});

describe("agrupar e desagrupar formas", () => {
  const perto = (a: { x: number; y: number; w: number; h: number }, b: { x: number; y: number; w: number; h: number }) =>
    expect([a.x, a.y, a.w, a.h].map((v) => Math.round(v))).toEqual([b.x, b.y, b.w, b.h].map((v) => Math.round(v)));
  const A = { x: 100, y: 50, w: 150, h: 90 };
  const B = { x: 300, y: 120, w: 60, h: 60 };

  it("agrupa: uma moldura que cobre as duas e as partes no mesmo lugar", () => {
    const aba = nova().abas[0]!;
    const g = agruparFormas(aba, [{ xml: xmlDaForma(aba, "ellipse", A), r: A }, { xml: xmlDaForma(aba, "rect", B), r: B }]);
    expect(bemFormado(g)).toBe(true);
    expect(ehGrupo(g)).toBe(true);
    const fs = lerFormas([g], []);
    expect(fs.map((f) => (f.grupo ? "moldura" : f.geometria))).toEqual(["ellipse", "rect", "moldura"]);
    perto(retanguloDaForma(aba, fs[0]!), A);
    perto(retanguloDaForma(aba, fs[1]!), B);
    perto(retanguloDaForma(aba, fs[2]!), { x: 100, y: 50, w: 260, h: 130 });
  });

  it("mover e redimensionar o grupo leva as partes junto", () => {
    const aba = nova().abas[0]!;
    const g = agruparFormas(aba, [{ xml: xmlDaForma(aba, "ellipse", A), r: A }, { xml: xmlDaForma(aba, "rect", B), r: B }]);
    const movido = comPosicao(g, aba, { x: 200, y: 100, w: 520, h: 130 }); // 40 px para a direita, 50 para baixo, o dobro da largura
    const fs = lerFormas([movido], []);
    perto(retanguloDaForma(aba, fs[0]!), { x: 200, y: 100, w: 300, h: 90 });
    perto(retanguloDaForma(aba, fs[1]!), { x: 600, y: 170, w: 120, h: 60 });
  });

  it("desagrupa no mesmo lugar, e grupo dentro de grupo continua grupo", () => {
    const aba = nova().abas[0]!;
    const C = { x: 400, y: 300, w: 50, h: 40 };
    const dentro = agruparFormas(aba, [{ xml: xmlDaForma(aba, "ellipse", A), r: A }, { xml: xmlDaForma(aba, "rect", B), r: B }]);
    const fora = agruparFormas(aba, [{ xml: dentro, r: { x: 100, y: 50, w: 260, h: 130 } }, { xml: xmlDaForma(aba, "triangle", C), r: C }]);
    const soltas = desagruparForma(aba, fora, { x: 100, y: 50, w: 350, h: 290 });
    expect(soltas.length).toBe(2);
    expect(soltas.every(bemFormado)).toBe(true);
    expect(ehGrupo(soltas[0]!)).toBe(true);
    perto(retanguloDaForma(aba, lerFormas([soltas[1]!], [])[0]!), C);
    const partes = desagruparForma(aba, soltas[0]!, { x: 100, y: 50, w: 260, h: 130 });
    perto(retanguloDaForma(aba, lerFormas([partes[0]!], [])[0]!), A);
    perto(retanguloDaForma(aba, lerFormas([partes[1]!], [])[0]!), B);
  });

  it("duplicar não repete o número de nenhuma forma do grupo", () => {
    const aba = nova().abas[0]!;
    const g = agruparFormas(aba, [{ xml: xmlDaForma(aba, "ellipse", A), r: A }, { xml: xmlDaForma(aba, "rect", B), r: B }]);
    aba.preservado = { formas: [g] };
    const copia = copiaDaForma(aba, g, { x: 10, y: 10, w: 260, h: 130 });
    const ids = (x: string) => [...x.matchAll(/cNvPr id="(\d+)"/g)].map((m) => m[1]);
    expect(ids(copia).filter((i) => ids(g).includes(i))).toEqual([]);
  });

  it("o grupo vai para o arquivo e volta", () => {
    const p = nova();
    const aba = p.abas[0]!;
    aba.preservado = { formas: [agruparFormas(aba, [{ xml: xmlDaForma(aba, "ellipse", A), r: A }, { xml: xmlDaForma(aba, "rect", B), r: B }])] };
    const lida = lerXlsx(escreverXlsx(p)).abas[0]!;
    expect(lerFormas(lida.preservado!.formas!, []).filter((f) => f.noGrupo).length).toBe(2);
  });
});

describe("uma forma dentro do grupo", () => {
  const aba = nova().abas[0]!;
  const grupo = agruparFormas(aba, [
    { xml: agruparFormas(aba, [{ xml: xmlDaForma(aba, "rect", R), r: R }, { xml: xmlDaForma(aba, "ellipse", { ...R, x: 300 }), r: { ...R, x: 300 } }]), r: { ...R, w: 350 } },
    { xml: xmlDaForma(aba, "diamond", { ...R, x: 500 }), r: { ...R, x: 500 } },
  ]);

  it("escreve e formata só ela, sem mexer no lugar de nenhuma", () => {
    const antes = lerFormas([grupo], []);
    expect(antes.map((f) => [f.geometria, f.parte])).toEqual([["rect", 0], ["ellipse", 1], ["diamond", 2], ["rect", undefined]]);
    const xml = comParte(grupo, 1, (x) => comAparencia(comTexto(x, "Olá & tchau"), { fundo: "#00FF00" }));
    expect(bemFormado(xml)).toBe(true);
    const depois = lerFormas([xml], []);
    expect(depois.map((f) => [textoDaForma(f), f.fundo])).toEqual([["", "#4472C4"], ["Olá & tchau", "#00FF00"], ["", "#4472C4"], ["", null]]);
    expect(depois.map((f) => f.noGrupo)).toEqual(antes.map((f) => f.noGrupo));
  });

  it("excluir uma deixa as outras no lugar", () => {
    const xml = comParte(grupo, 0, () => "");
    expect(bemFormado(xml)).toBe(true);
    const antes = lerFormas([grupo], []);
    expect(lerFormas([xml], []).slice(0, 2).map((f) => [f.geometria, f.noGrupo])).toEqual([["ellipse", antes[1]!.noGrupo], ["diamond", antes[2]!.noGrupo]]);
  });
});

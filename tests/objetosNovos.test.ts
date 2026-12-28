import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { escreverOmml, lerLatex, lerOmml, paraLatex, paraTexto } from "../src/equacao";
import { escreverXlsx } from "../src/escrever";
import { lerFormas, pontosDoTracado, retanguloDaForma, type Forma, type Ponto2 } from "../src/formas";
import { aparenciaDe, comAparencia, comEquacao, comPosicao, comTexto, comWordArt, textoDaForma, xmlDaEquacao, xmlDoRisco, xmlDoWordArt } from "../src/formasEditar";
import { simplificar } from "../src/tinta";
import { ESTILOS_WORDART, fitaDe, TRANSFORMACOES } from "../src/wordart";
import { lerXlsx } from "../src/xlsx";

const aba = lerCsv("a").abas[0]!;
const R = { x: 100, y: 40, w: 300, h: 80 };
const uma = (xml: string): Forma => lerFormas([xml], [])[0]!;

describe("equação", () => {
  const casos = [
    "x=\\frac{-b\\pm \\sqrt{b^{2}-4ac}}{2a}", "\\sum_{i=1}^{n}x_{i}", "\\int_{a}^{b}f\\left(x\\right)dx", "\\sqrt[3]{x+1}", "\\left[\\begin{matrix}1 & 2 \\\\ 3 & 4\\end{matrix}\\right]",
    "\\bar{x}+\\vec{v}", "\\lim_{x\\to 0}\\frac{\\sin x}{x}", "x_{1}^{2}", "\\alpha +\\beta \\leq \\infty", "\\text{taxa}=50\\%", "a(b+c)",
  ];
  it("LaTeX → Office → LaTeX dá a mesma equação", () => {
    for (const c of casos) {
      const no = lerLatex(c);
      const volta = lerOmml(escreverOmml(no, 18, "#112233"))!;
      expect(paraTexto(volta.no), c).toBe(paraTexto(no));
      expect(paraTexto(lerLatex(paraLatex(volta.no))), `${c} → ${paraLatex(volta.no)}`).toBe(paraTexto(no));
      expect([volta.tamanho, volta.cor]).toEqual([18, "#112233"]);
    }
  });

  it("texto corrido e estrutura", () => {
    expect(paraTexto(lerLatex("x=\\frac{-b\\pm\\sqrt{b^2-4ac}}{2a}"))).toBe("x=(−b±√(b^2−4ac))/(2a)");
    const x = escreverOmml(lerLatex("\\sum_{i=1}^n x_i"), 11, "#000000");
    expect(x).toMatch(/<m:nary>.*<m:chr m:val="∑"\/>.*<m:sub>.*<m:sup>.*<m:e>.*<m:sSub>/);
    expect(x.match(/<m:sSub>/g)).toHaveLength(1); // o corpo do somatório não se repete
  });

  it("erros com explicação", () => {
    for (const [t, m] of [["\\frac{a}", "Falta uma parte"], ["{a", "fechar uma chave"], ["a}", "a mais"], ["\\naoexiste", "Comando desconhecido"], ["", "Escreva"], ["\\left(a", "\\right"], ["a^1^2", "Dois índices"], ["a & b", "matriz"]] as const) expect(() => lerLatex(t), t).toThrow(m);
    expect(paraTexto(lerLatex("[0,1)"))).toBe("[0,1)");
    expect(paraTexto(lerLatex("(a"))).toBe("(a"); // parêntese sem par é só um sinal
  });

  it("lê o que o Office escreve: sSubSup, func, eqArr e nary sem limites", () => {
    const m = (x: string): string => paraTexto(lerOmml(`<m:oMath>${x}</m:oMath>`)!.no);
    const r = (t: string): string => `<m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>${t}</m:t></m:r>`;
    expect(m(`<m:func><m:funcPr/><m:fName>${r("sin")}</m:fName><m:e>${r("x")}</m:e></m:func>`)).toBe("sinx");
    expect(m(`<m:nary><m:naryPr><m:subHide m:val="1"/><m:supHide m:val="on"/></m:naryPr><m:sub/><m:sup/><m:e>${r("y &lt; 1")}</m:e></m:nary>`)).toBe("∫ y < 1");
    expect(m(`<m:eqArr><m:e>${r("a")}</m:e><m:e>${r("b")}</m:e></m:eqArr>`)).toBe("[a; b]");
  });

  it("na planilha: vai e volta, muda de lugar, de cor e de texto, sem estragar o XML", () => {
    const p = lerCsv("a");
    const a = p.abas[0]!;
    let xml = xmlDaEquacao(a, lerLatex("x^2"), 18, "#000000", R);
    xml = comPosicao(xml, a, { ...R, x: 200 });
    xml = comAparencia(xml, { corTexto: "#FF0000", tamanho: 24 });
    xml = comEquacao(xml, lerLatex("y^3"), 24, "#FF0000");
    a.preservado = { formas: [xml] };
    const bytes = escreverXlsx(p);
    const d = strFromU8(unzipSync(bytes)["xl/drawings/drawing1.xml"]!);
    expect(d).toContain('Requires="a14"');
    expect(d.match(/y\^3/g)).toHaveLength(2); // texto alternativo e reserva
    expect(new Set([...d.matchAll(/<a:off x="(\d+)"/g)].map((m) => m[1])).size).toBe(1); // a reserva anda junto
    const f = lerFormas(lerXlsx(bytes).abas[0]!.preservado!.formas!, [])[0]!;
    expect(f.equacao).toMatchObject({ tamanho: 24, cor: "#FF0000" });
    expect(paraTexto(f.equacao!.no)).toBe("y^3");
    expect(textoDaForma(f)).toBe("");
    expect(aparenciaDe(f)).toMatchObject({ tamanho: 24, corTexto: "#FF0000" });
  });
});

describe("WordArt", () => {
  it("vai e volta: degradê, contorno, sombra, vazado e transformação", () => {
    const p = lerCsv("a");
    p.abas[0]!.preservado = { formas: [xmlDoWordArt(aba, "Olá & cia\n2", ESTILOS_WORDART[3]!, 54, "textArchUp", R), xmlDoWordArt(aba, "x", ESTILOS_WORDART[5]!, 20, "textNoShape", R)] };
    const [f, g] = lerFormas(lerXlsx(escreverXlsx(p)).abas[0]!.preservado!.formas!, []);
    expect(textoDaForma(f!)).toBe("Olá & cia\n2");
    expect(f!.deformacao).toBe("textArchUp");
    expect(f!.paragrafos[0]).toMatchObject({ tamanho: 54, negrito: true, degrade: ["#FFE699", "#BF9000"], contorno: { cor: "#7F6000" } });
    expect(f!.paragrafos[0]!.sombra!.dx).toBeGreaterThan(1);
    expect([g!.deformacao, g!.paragrafos[0]!.vazado, g!.fundo]).toEqual([undefined, true, null]);
  });

  it("trocar estilo, transformação e texto; a cor da caixa de formatar tira o degradê", () => {
    let xml = xmlDoWordArt(aba, "a", ESTILOS_WORDART[3]!, 54, "textWave1", R);
    xml = comWordArt(comTexto(xml, "novo"), { estilo: ESTILOS_WORDART[0]!, transformacao: "textInflate", tamanho: 30 });
    expect(uma(xml)).toMatchObject({ deformacao: "textInflate", paragrafos: [{ texto: "novo", cor: "#4472C4", tamanho: 30 }] });
    expect(uma(xml).paragrafos[0]!.degrade).toBeUndefined();
    expect(xml.match(/prstTxWarp prst/g)).toHaveLength(1);
    expect(uma(comWordArt(xml, { transformacao: "textNoShape" })).deformacao).toBeUndefined();
    const y = uma(comAparencia(xmlDoWordArt(aba, "a", ESTILOS_WORDART[3]!, 54, "textWave1", R), { corTexto: "#00FF00" })).paragrafos[0]!;
    expect([y.cor, y.degrade, y.contorno?.cor]).toEqual(["#00FF00", undefined, "#7F6000"]);
  });

  it("as faixas ficam dentro da caixa e o topo acima da base", () => {
    for (const [t] of TRANSFORMACOES) for (let u = 0; u <= 1; u += 0.1) {
      const f = fitaDe(t)?.(u);
      if (f) expect(f[0] >= -1e-9 && f[1] <= 1 + 1e-9 && f[0] < f[1], `${t} ${u}`).toBe(true);
    }
  });
});

describe("desenho à mão", () => {
  const onda = Array.from({ length: 60 }, (_, i): Ponto2 => [100 + i * 3, 80 + 20 * Math.sin(i / 6)]);
  it("o risco vira forma livre no lugar certo e volta do arquivo", () => {
    const p = lerCsv("a");
    const a = p.abas[0]!;
    a.preservado = { formas: [xmlDoRisco(a, onda, "#C00000", 3), xmlDoRisco(a, [[50, 50]], "#FFFF00", 14, 0.5)] };
    const b = lerXlsx(escreverXlsx(p)).abas[0]!;
    const [f, g] = lerFormas(b.preservado!.formas!, []);
    expect(f).toMatchObject({ linha: "#C00000", fundo: null, espessura: 3 });
    expect(g!.opacidadeLinha).toBe(0.5);
    const r = retanguloDaForma(b, f!);
    expect([Math.round(r.x), Math.round(r.w)]).toEqual([100, 177]);
    // a curva passa perto de todos os pontos riscados
    const c = pontosDoTracado(f!.tracado!)[0]!.map(([x, y]) => [r.x + x * r.w, r.y + y * r.h] as const);
    for (const [x, y] of onda) expect(Math.min(...c.map((q) => Math.hypot(q[0] - x, q[1] - y)))).toBeLessThan(6);
  });

  it("simplifica sem perder as pontas nem as quinas", () => {
    const reta = Array.from({ length: 100 }, (_, i): Ponto2 => [i, 0]);
    expect(simplificar(reta)).toEqual([[0, 0], [99, 0]]);
    expect(simplificar([...reta, ...Array.from({ length: 50 }, (_, i): Ponto2 => [99, i + 1])])).toEqual([[0, 0], [99, 0], [99, 50]]);
  });

  it("formas livres do Excel: guias, arco e caminhos sem preenchimento", () => {
    const geo = '<a:custGeom><a:avLst/><a:gdLst><a:gd name="m" fmla="*/ w 1 2"/><a:gd name="k" fmla="+- r 0 m"/></a:gdLst><a:pathLst><a:path><a:moveTo><a:pt x="m" y="0"/></a:moveTo><a:lnTo><a:pt x="k" y="h"/></a:lnTo><a:close/></a:path><a:path w="100" h="100" fill="none" stroke="0"><a:moveTo><a:pt x="100" y="50"/></a:moveTo><a:arcTo wR="50" hR="50" stAng="0" swAng="10800000"/></a:path></a:pathLst></a:custGeom>';
    const t = uma(xmlDoRisco(aba, [[0, 0], [100, 100]], "#000000", 1).replace(/<a:custGeom>[\s\S]*<\/a:custGeom>/, geo)).tracado!;
    expect(t[0]!.passos.slice(0, 2)).toEqual([{ c: "M", p: [[0.5, 0]] }, { c: "L", p: [[0.5, 1]] }]);
    expect([t[0]!.preenche, t[1]!.preenche, t[1]!.contorna]).toEqual([true, false, false]);
    const fim = t[1]!.passos.at(-1)!.p.at(-1)!;
    expect([fim[0], fim[1]].map((x) => Math.round(x * 100) / 100)).toEqual([0, 0.5]);
  });
});

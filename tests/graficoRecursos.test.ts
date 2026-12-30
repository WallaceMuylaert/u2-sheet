import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { calcularDinamica, type DefinicaoDinamica } from "../src/dinamica";
import { escreverOds, perdasNoOds, xmlDoGraficoOds } from "../src/escreverOds";
import { xmlDoGrafico } from "../src/escreverGraficos";
import { escreverXlsx } from "../src/escrever";
import { dadosDoGrafico, desenharGrafico, graficoDaSelecao } from "../src/grafico";
import { atualizarGraficosDinamicos } from "../src/graficoDinamico";
import { lerGrafico } from "../src/leitorGraficos";
import type { Grafico, LinhaDeTendencia, TipoGrafico } from "../src/model";
import { calcularTendencia } from "../src/tendencia";
import { lerXlsx } from "../src/xlsx";

const base = () => lerCsv("Mês;Vendas;Meta;Peso\nJan;10;1200;3\nFev;14;1250;5\nMar;17;1300;1\nAbr;25;1200;2\nMai;26;1100;4");
const area = { l1: 0, c1: 0, l2: 5, c2: 3 };
function novo(tipo: TipoGrafico, extra: Partial<Grafico> = {}, i = area): { p: ReturnType<typeof base>; g: Grafico } {
  const p = base();
  const g = { ...graficoDaSelecao(p.abas[0]!, i, tipo)!, ...extra };
  p.abas[0]!.graficos = [g];
  return { p, g };
}
const volta = (p: ReturnType<typeof base>): Grafico => lerXlsx(escreverXlsx(p)).abas[0]!.graficos![0]!;
const editado = (g: Grafico): Grafico => ({ ...g, xmlOriginal: undefined });

/** Contexto que anota o que foi escrito e as linhas tracejadas. */
function anotar(): { ctx: CanvasRenderingContext2D; textos: Array<{ t: string; x: number; y: number }>; tracejadas: () => number } {
  const textos: Array<{ t: string; x: number; y: number }> = [];
  let n = 0;
  const alvo: Record<string, unknown> = {
    measureText: (t: string) => ({ width: t.length * 6 }),
    fillText: (t: string, x: number, y: number) => textos.push({ t, x, y }),
    setLineDash: (d: number[]) => { if (d.length) n++; },
  };
  const ctx = new Proxy(alvo, { get: (o, k) => (k in o ? o[k as string] : () => undefined), set: () => true }) as never;
  return { ctx, textos, tracejadas: () => n };
}
function desenhar(p: ReturnType<typeof base>, g: Grafico, w = 480, h = 300) {
  const a = anotar();
  desenharGrafico(a.ctx, g, dadosDoGrafico(p, 0, g), { x: 0, y: 0, w, h }, { fundo: "#fff", texto: "#000", grade: "#ccc", borda: "#999" }, (v) => String(Math.round(v * 100) / 100).replace(".", ","));
  return { ...a, tem: (t: string) => a.textos.filter((x) => x.t === t).length };
}

describe("linha de tendência: as contas", () => {
  const xs = [1, 2, 3, 4, 5];
  const calc = (t: LinhaDeTendencia, ys: Array<number | null>, x: number[] = xs) => calcularTendencia(t, x, ys)!;
  it("cada tipo acha a curva de onde os pontos saíram, com R² 1", () => {
    const casos: Array<[LinhaDeTendencia, (x: number) => number]> = [
      [{ tipo: "linear" }, (x) => 3 + 2 * x], [{ tipo: "exponencial" }, (x) => 2 * Math.exp(0.3 * x)], [{ tipo: "logaritmica" }, (x) => 5 + 2 * Math.log(x)],
      [{ tipo: "potencia" }, (x) => 3 * x ** 1.5], [{ tipo: "polinomial", grau: 2 }, (x) => 1 - 2 * x + 0.5 * x * x], [{ tipo: "polinomial", grau: 3 }, (x) => 4 + x ** 3],
    ];
    for (const [t, f] of casos) {
      const c = calc(t, xs.map(f));
      expect(c.f!(3.5), t.tipo).toBeCloseTo(f(3.5), 8);
      expect(c.r2, t.tipo).toBeCloseTo(1, 10);
    }
  });
  it("equação escrita como no Excel", () => {
    expect(calc({ tipo: "linear" }, xs.map((x) => 2.5 * x - 1)).equacao).toBe("y = 2,5x - 1");
    expect(calc({ tipo: "polinomial" }, xs.map((x) => 1 - 2 * x + 0.5 * x * x)).equacao).toBe("y = 0,5x² - 2x + 1");
    expect(calc({ tipo: "logaritmica" }, xs.map((x) => 5 + 2 * Math.log(x))).equacao).toBe("y = 2ln(x) + 5");
  });
  it("R² da reta conferido à mão; anos como X não perdem precisão", () => {
    expect(calc({ tipo: "linear" }, [1, 3, 2, 5, 4]).r2).toBeCloseTo(0.64, 12);
    const anos = [2019, 2020, 2021, 2022, 2023, 2024];
    expect(calc({ tipo: "polinomial", grau: 3 }, anos.map((x) => (x - 2020) ** 3), anos).f!(2021.5)).toBeCloseTo(3.375, 6);
  });
  it("média móvel, e quando não dá para traçar", () => {
    expect(calc({ tipo: "media", periodos: 3 }, [3, 6, 9, 12, 15]).pontos).toEqual([{ x: 3, y: 6 }, { x: 4, y: 9 }, { x: 5, y: 12 }]);
    expect(calcularTendencia({ tipo: "exponencial" }, xs, [1, 2, 0, 4, 5])).toBeNull();
    expect(calcularTendencia({ tipo: "linear" }, [1], [5])).toBeNull();
    expect(calcularTendencia({ tipo: "polinomial", grau: 6 }, xs, xs)).toBeNull(); // pontos de menos
    expect(calcularTendencia({ tipo: "linear" }, xs, [1, null, 3, 4, 5])!.f!(2)).toBeCloseTo(2, 10); // vazio não conta como zero
  });
});

describe("recursos dos gráficos vão e voltam do .xlsx", () => {
  it("títulos dos eixos, em todos os tipos com eixos", () => {
    for (const tipo of ["coluna", "barra", "linha", "area", "combinacao", "cascata", "dispersao", "acoes", "histograma", "pareto", "caixa"] as TipoGrafico[]) {
      const { p } = novo(tipo, { titulo: "Geral", tituloCategorias: 'Meses "A" & B', tituloValores: "R$ mil" });
      const g = volta(p);
      expect([g.tipo, g.titulo, g.tituloCategorias, g.tituloValores], tipo).toEqual([tipo, "Geral", 'Meses "A" & B', "R$ mil"]);
    }
  });
  it("rótulos e tabela de dados; sem eles, nada aparece", () => {
    for (const tipo of ["coluna", "barra", "linha", "area", "combinacao", "cascata", "dispersao", "radar", "pizza", "rosca"] as TipoGrafico[]) {
      expect(volta(novo(tipo, { rotulos: true }).p).rotulos, tipo).toBe(true);
      expect(volta(novo(tipo).p).rotulos, tipo).toBeUndefined();
    }
    expect(volta(novo("coluna", { tabela: true }).p).tabela).toBe(true);
    expect(volta(novo("coluna").p).tabela).toBeUndefined();
    expect(volta(novo("pizza", { tabela: true }).p).tabela).toBeUndefined(); // a pizza não tem tabela
  });
  it("tendência de cada tipo, sem trocar a cor da série", () => {
    const todas: LinhaDeTendencia[] = [{ tipo: "linear", equacao: true, r2: true }, { tipo: "exponencial" }, { tipo: "logaritmica", r2: true }, { tipo: "polinomial", grau: 4, equacao: true }, { tipo: "potencia" }, { tipo: "media", periodos: 3 }];
    for (const tipo of ["coluna", "barra", "linha", "area", "dispersao", "combinacao"] as TipoGrafico[]) {
      for (const t of todas) {
        const { p, g } = novo(tipo);
        g.series[0] = { ...g.series[0]!, tendencia: t, cor: "#123456" };
        const s = volta(p).series[0]!;
        expect([s.tendencia, s.cor], `${tipo} ${t.tipo}`).toEqual([t, "#123456"]);
      }
    }
    const { p, g } = novo("coluna", { empilhado: true });
    g.series[0]!.tendencia = { tipo: "linear" };
    expect(volta(p).series[0]!.tendencia).toBeUndefined(); // o Excel não aceita em empilhado
  });
  it("segundo eixo: a série certa volta nele, na mesma ordem", () => {
    for (const tipo of ["coluna", "linha", "area", "combinacao"] as TipoGrafico[]) {
      const { p, g } = novo(tipo, { tituloValores: "Vendas", tituloValores2: "Metas", rotulos: true });
      g.series[1]!.eixo2 = true;
      const v = volta(p);
      expect([v.tipo, v.series.map((s) => !!s.eixo2), v.series.map((s) => s.valores), v.series.map((s) => s.tipoSerie)], tipo).toEqual([tipo, [false, true, false], g.series.map((s) => s.valores), g.series.map((s) => s.tipoSerie)]);
      expect([v.tituloValores, v.tituloValores2, v.rotulos]).toEqual(["Vendas", "Metas", true]);
      // editado e gravado de novo, continua
      p.abas[0]!.graficos = [editado(v)];
      expect(volta(p).series.map((s) => !!s.eixo2)).toEqual([false, true, false]);
    }
  });
  it("todas as séries no segundo eixo: grava como se nenhuma estivesse", () => {
    const { p, g } = novo("coluna");
    for (const s of g.series) s.eixo2 = true;
    expect(volta(p).series.some((s) => s.eixo2)).toBe(false);
  });
  it("os elementos saem na ordem que o formato exige", () => {
    const ordem = (xml: string, pai: string, tags: string[]): void => {
      for (const m of xml.matchAll(new RegExp(`<c:${pai}>([\\s\\S]*?)</c:${pai}>`, "g"))) {
        let miolo = m[1]!;
        const vistos: string[] = [];
        for (let e = /<c:(\w+)(?:\s[^>]*)?(\/)?>/.exec(miolo); e; e = /<c:(\w+)(?:\s[^>]*)?(\/)?>/.exec(miolo)) {
          vistos.push(e[1]!);
          const fim = e[2] ? e.index + e[0].length : miolo.indexOf(`</c:${e[1]}>`, e.index) + `</c:${e[1]}>`.length;
          miolo = miolo.slice(fim);
        }
        const pos = vistos.map((t) => tags.indexOf(t));
        expect(pos.includes(-1) ? vistos : [], `${pai}: elemento fora do esquema`).toEqual([]);
        expect(pos, `${pai}: ${vistos.join(" ")}`).toEqual([...pos].sort((a, b) => a - b));
      }
    };
    for (const tipo of ["coluna", "barra", "linha", "area", "combinacao", "dispersao", "radar", "pizza"] as TipoGrafico[]) {
      const { p, g } = novo(tipo, { rotulos: true, tabela: true, tituloCategorias: "A", tituloValores: "B", tituloValores2: "C", eixoMin: 0, eixoMax: 50 });
      g.series[0]!.tendencia = { tipo: "polinomial", grau: 3, equacao: true, r2: true };
      if (g.series[1]) g.series[1].eixo2 = true;
      const xml = xmlDoGrafico(g, dadosDoGrafico(p, 0, g));
      ordem(xml, "ser", ["idx", "order", "tx", "spPr", "invertIfNegative", "marker", "dPt", "dLbls", "trendline", "errBars", "cat", "xVal", "val", "yVal", "smooth"]);
      ordem(xml, "trendline", ["name", "spPr", "trendlineType", "order", "period", "forward", "backward", "intercept", "dispRSqr", "dispEq", "trendlineLbl"]);
      ordem(xml, "dLbls", ["numFmt", "spPr", "txPr", "dLblPos", "showLegendKey", "showVal", "showCatName", "showSerName", "showPercent", "showBubbleSize"]);
      for (const e of ["catAx", "valAx"]) ordem(xml, e, ["axId", "scaling", "delete", "axPos", "majorGridlines", "title", "numFmt", "majorTickMark", "minorTickMark", "tickLblPos", "crossAx", "crosses", "auto", "lblAlgn", "lblOffset", "noMultiLvlLbl", "crossBetween"]);
      // grupos, depois eixos (a ordem entre eles é livre), depois a tabela
      ordem(xml.replace(/<(\/?)c:(?:catAx|valAx)>/g, "<$1c:eixo>").replace(/<(\/?)c:\w+Chart>/g, "<$1c:grupo>"), "plotArea", ["layout", "grupo", "eixo", "dTable"]);
      // cada grupo aponta para eixos que existem
      const ids = new Set([...xml.matchAll(/<c:(?:catAx|valAx)><c:axId val="(\d+)"/g)].map((m) => m[1]));
      for (const m of xml.matchAll(/<c:axId val="(\d+)"/g)) expect(ids.has(m[1]!)).toBe(true);
    }
    // posição do rótulo em área, rosca e radar faz o Excel recusar o arquivo
    for (const tipo of ["area", "rosca", "radar"] as TipoGrafico[]) expect(xmlDoGrafico(novo(tipo, { rotulos: true }).g)).not.toContain("dLblPos");
  });
  it("arquivo do Excel: rótulos desligados, de um ponto só e tendência sem cor na série", () => {
    const doExcel = (ser: string, grupo = ""): string => `<c:chartSpace xmlns:c="c" xmlns:a="a"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/>${ser}<c:val><c:numRef><c:f>A!$B$2:$B$5</c:f></c:numRef></c:val></c:ser>${grupo}<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:axPos val="b"/></c:catAx><c:valAx><c:axId val="2"/><c:axPos val="l"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`;
    const nada = '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="0"/><c:showPercent val="0"/></c:dLbls>';
    expect(lerGrafico(doExcel("", nada))!.rotulos).toBeUndefined();
    expect(lerGrafico(doExcel("", nada.replace('showVal val="0"', 'showVal val="1"')))!.rotulos).toBe(true);
    expect(lerGrafico(doExcel(`<c:dLbls><c:dLbl><c:idx val="1"/><c:tx><c:v>x</c:v></c:tx><c:showVal val="1"/></c:dLbl><c:showVal val="0"/></c:dLbls>`))!.rotulos).toBeUndefined();
    const s = lerGrafico(doExcel('<c:trendline><c:name>Minha reta</c:name><c:spPr><a:ln><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></c:spPr><c:trendlineType val="linear"/><c:dispRSqr val="1"/><c:dispEq val="0"/></c:trendline>'))!.series[0]!;
    expect(s).toMatchObject({ tendencia: { tipo: "linear", r2: true }, cor: undefined, nome: undefined });
  });
});

describe("defeitos corrigidos", () => {
  it("pizza e rosca: cada fatia leva a sua cor, e a série nenhuma", () => {
    for (const tipo of ["pizza", "rosca"] as TipoGrafico[]) {
      const { p, g } = novo(tipo);
      const xml = xmlDoGrafico(g, dadosDoGrafico(p, 0, g));
      const pontos = [...xml.matchAll(/<c:dPt>.*?<a:srgbClr val="(\w+)"/g)].map((m) => m[1]);
      expect(pontos).toEqual(["4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5"]);
      expect(xml.replace(/<c:dPt>.*?<\/c:dPt>/g, "")).not.toContain("<c:spPr>");
      expect(volta(p).series[0]!.valores).toBe(g.series[0]!.valores);
    }
  });
  it("dispersão: sem linha entre os pontos, e a cor da série volta", () => {
    const { p, g } = novo("dispersao");
    g.series[0]!.cor = "#AB12CD";
    expect(xmlDoGrafico(g)).toContain('<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr><c:marker>');
    expect(volta(p).series[0]!.cor).toBe("#AB12CD");
  });
  it("dispersão respeita o mínimo e o máximo do eixo, e esconde os pontos de fora", () => {
    // Y é a Meta: 1200, 1250, 1300, 1200 e 1100
    const { p, g } = novo("dispersao", { eixoMin: 1150, eixoMax: 1260, rotulos: true, legenda: null }, { l1: 0, c1: 1, l2: 5, c2: 2 });
    const d = desenhar(p, g);
    expect([d.tem("1150"), d.tem("1260"), d.tem("1250") > 0, d.tem("1300"), d.tem("1100")]).toEqual([1, 1, true, 0, 0]);
    expect(desenhar(p, { ...g, eixoMin: undefined, eixoMax: undefined }).tem("1300")).toBeGreaterThan(0);
  });
});

describe("desenho", () => {
  it("rótulos: um por ponto; a tabela traz os nomes e os números", () => {
    const { p, g } = novo("coluna", { legenda: null });
    const sem = desenhar(p, g);
    expect(sem.tem("1250")).toBe(0);
    const com = desenhar(p, { ...g, rotulos: true });
    for (const v of ["1200", "1250", "1300", "1100"]) expect(com.tem(v), v).toBeGreaterThanOrEqual(1);
    const tab = desenhar(p, { ...g, tabela: true });
    for (const v of ["Vendas", "Meta", "Jan", "1250"]) expect(tab.tem(v), v).toBe(1);
    expect(Math.max(...tab.textos.map((x) => x.y))).toBeLessThanOrEqual(300);
  });
  it("sem altura para a tabela, o gráfico continua inteiro", () => {
    const { p, g } = novo("coluna", { tabela: true });
    expect(desenhar(p, g, 300, 110).tem("1250")).toBe(0);
  });
  it("títulos e tendência com equação e R²", () => {
    const { p, g } = novo("dispersao", { tituloCategorias: "Xis", tituloValores: "Ípsilon", tituloValores2: "Outro" }, { l1: 0, c1: 1, l2: 5, c2: 2 });
    g.series[0]!.tendencia = { tipo: "linear", equacao: true, r2: true };
    const d = desenhar(p, g);
    expect([d.tem("Xis"), d.tem("Ípsilon"), d.tem("Outro"), d.tracejadas()]).toEqual([1, 1, 0, 1]);
    expect(d.textos.some((x) => x.t.startsWith("y = ")) && d.textos.some((x) => x.t.startsWith("R² = "))).toBe(true);
  });
  it("segundo eixo: a escala da direita é a da série dela, e a da esquerda não é esticada", () => {
    const { p, g } = novo("combinacao", { tituloValores2: "Metas", legenda: null }, { l1: 0, c1: 0, l2: 5, c2: 2 });
    g.series[1]!.eixo2 = true;
    const d = desenhar(p, g);
    const [e, r] = [d.textos.filter((x) => x.x < 60).map((x) => Number(x.t)).filter((x) => !Number.isNaN(x)), d.textos.filter((x) => x.x > 400).map((x) => Number(x.t)).filter((x) => !Number.isNaN(x))];
    expect(Math.max(...e)).toBeLessThanOrEqual(40);
    expect(Math.max(...r)).toBeGreaterThanOrEqual(1300);
    expect(d.tem("Metas")).toBe(1);
  });
  it("todos os tipos desenham com tudo ligado", () => {
    for (const tipo of ["coluna", "barra", "linha", "area", "combinacao", "cascata", "dispersao", "bolhas", "radar", "pizza", "rosca", "acoes", "histograma", "pareto", "caixa", "treemap", "funil"] as TipoGrafico[]) {
      for (const empilhado of [false, true]) {
        const { p, g } = novo(tipo, { rotulos: true, tabela: true, tituloCategorias: "A", tituloValores: "B", tituloValores2: "C", empilhado }, tipo === "bolhas" ? { l1: 0, c1: 1, l2: 5, c2: 3 } : area);
        g.series.forEach((s, i) => Object.assign(s, { tendencia: { tipo: "linear", equacao: true }, ...(i ? { eixo2: true } : {}) }));
        expect(() => desenhar(p, g), tipo).not.toThrow();
      }
    }
  });
});

describe("gráfico dinâmico e .ods", () => {
  it("a tabela dinâmica muda e a tendência e o segundo eixo ficam; voltam do arquivo também", () => {
    const { p, g } = novo("combinacao", { dinamico: true });
    g.series[0]!.tendencia = { tipo: "media", periodos: 2 };
    g.series[1]!.eixo2 = true;
    const v = volta(p);
    expect(v.dinamico).toBe(true);
    expect([v.series[0]!.tendencia, v.series[1]!.eixo2]).toEqual([{ tipo: "media", periodos: 2 }, true]);
    const def: DefinicaoDinamica = { origem: p.abas[0]!.nome, intervalo: { l1: 0, c1: 0, l2: 5, c2: 3 }, linhas: [{ coluna: 0 }], valores: [{ coluna: 1, resumo: "soma" }, { coluna: 2, resumo: "soma" }] };
    const [novoG] = atualizarGraficosDinamicos({ ...p.abas[0]!, graficos: [g] }, calcularDinamica(p, def)!)!;
    expect([novoG!.series[0]!.tendencia, novoG!.series[1]!.eixo2]).toEqual([{ tipo: "media", periodos: 2 }, true]);
  });
  it(".ods: leva títulos, rótulos, segundo eixo e tendência; avisa do que não leva", () => {
    const { p, g } = novo("combinacao", { rotulos: true, tituloCategorias: "Meses", tituloValores: "R$", tituloValores2: "Meta" });
    g.series[0]!.tendencia = { tipo: "linear", equacao: true };
    g.series[1]!.eixo2 = true;
    const xml = xmlDoGraficoOds(g, "Planilha1")!;
    for (const x of ["<text:p>Meses</text:p>", "<text:p>R$</text:p>", "<text:p>Meta</text:p>", 'chart:data-label-number="value"', 'chart:attached-axis="secondary-y"', 'chart:regression-type="linear"', 'chart:display-equation="true"']) expect(xml).toContain(x);
    expect(perdasNoOds(p)).toEqual([]);
    g.tabela = true;
    g.series[2]!.tendencia = { tipo: "media" };
    expect(perdasNoOds(p)).toEqual(["a tabela de dados dos gráficos", "linhas de tendência polinomial e de média móvel"]);
    expect(escreverOds(p).length).toBeGreaterThan(0);
  });
});

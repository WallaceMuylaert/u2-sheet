import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { inserirLinhas } from "../src/edicao";
import { escreverXlsx } from "../src/escrever";
import { dadosDoGrafico, desenharGrafico, graficoDaSelecao } from "../src/grafico";
import { arvore, caixaDe, faixasDoHistograma, ladrilhos, lerMarca, pareto } from "../src/graficosExtras";
import type { Grafico, TipoGrafico } from "../src/model";
import { lerXlsx } from "../src/xlsx";

const base = () => lerCsv("Região;Cidade;Vendas;Meta;Custo;Peso\nSul;Porto;10;12;3;1\nSul;Lages;4;12;5;2\nNorte;Belém;7;12;1;4\nNorte;Manaus;5;12;2;3");
const area = { l1: 0, c1: 0, l2: 4, c2: 5 };
const ctx = () => new Proxy({ measureText: () => ({ width: 20 }) }, { get: (t, k) => (k in t ? (t as never)[k] : () => undefined), set: () => true }) as never;
const EXTRAS: TipoGrafico[] = ["rosca", "acoes", "histograma", "pareto", "caixa", "treemap", "explosao", "funil"];

function gravar(tipo: TipoGrafico, i = area): { xml: string; volta: Grafico; antes: Grafico } {
  const p = base();
  const antes = graficoDaSelecao(p.abas[0]!, i, tipo)!;
  p.abas[0]!.graficos = [antes];
  const bytes = escreverXlsx(p);
  return { antes, xml: strFromU8(unzipSync(bytes)["xl/charts/chart1.xml"]!), volta: lerXlsx(bytes).abas[0]!.graficos![0]! };
}

describe("contas dos gráficos", () => {
  it("histograma: faixas pela regra de Scott, e nenhum valor fica de fora", () => {
    const v = [1, 2, 2, 3, 3, 3, 4, 4, 5, 9];
    const f = faixasDoHistograma(v);
    expect(f.reduce((a, x) => a + x.n, 0)).toBe(v.length);
    expect(f[0]!.de).toBe(1);
    expect(f.at(-1)!.ate).toBeGreaterThanOrEqual(9);
    expect(faixasDoHistograma([7, 7, 7])).toEqual([{ de: 7, ate: 7, n: 3 }]);
    expect(faixasDoHistograma([null])).toEqual([]);
    // um valor perdido lá longe não cria milhões de faixas
    expect(faixasDoHistograma([...Array.from({ length: 5000 }, (_, i) => i % 3), 1e9]).length).toBeLessThanOrEqual(101);
  });

  it("Pareto: soma as repetidas, ordena e acumula até 100%", () => {
    expect(pareto(["a", "b", "a"], [1, 15, 4])).toEqual([{ nome: "b", valor: 15, acumulado: 0.75 }, { nome: "a", valor: 5, acumulado: 1 }]);
    expect(pareto(["a", "b"], [1, 3]).map((x) => [x.nome, x.acumulado])).toEqual([["b", 0.75], ["a", 1]]);
  });

  it("caixa: quartis exclusivos (como QUARTIL.EXC) e valores discrepantes à parte", () => {
    const c = caixaDe([1, 2, 3, 4, 5, 6, 7, 100])!;
    expect([c.q1, c.mediana, c.q3]).toEqual([2.25, 4.5, 6.75]);
    expect([c.baixo, c.cima, c.fora]).toEqual([1, 7, [100]]);
    expect(caixaDe([])).toBeNull();
  });

  it("árvore: grupo em branco repete o de cima; ladrilhos ocupam a área toda", () => {
    const d = { categorias: [], niveis: [["Sul", "", "Norte"], ["a", "b", "c"]], series: [{ nome: "", valores: [1, 2, 7], x: null, cor: "" }] };
    expect(arvore(d).map((n) => [n.nome, n.valor, n.filhos.map((f) => f.nome)])).toEqual([["Norte", 7, ["c"]], ["Sul", 3, ["b", "a"]]]);
    const r = ladrilhos([6, 6, 4, 3, 2, 2, 1], { x: 0, y: 0, w: 60, h: 40 });
    expect(r.reduce((a, x) => a + x.w * x.h, 0)).toBeCloseTo(2400, 6);
    expect(r[0]!.w * r[0]!.h).toBeCloseTo(600, 6);
  });
});

describe("tipos que o Excel guarda à parte", () => {
  it.each(EXTRAS)("%s: desenha, grava e volta igual", (tipo) => {
    const { antes, volta, xml } = gravar(tipo);
    expect(volta.tipo).toBe(tipo);
    expect(volta.series.map((s) => [s.valores, s.categorias])).toEqual(antes.series.map((s) => [s.valores, s.categorias]));
    const p = base();
    expect(() => desenharGrafico(ctx(), antes, dadosDoGrafico(p, 0, antes), { x: 0, y: 0, w: 400, h: 300 }, { fundo: "", texto: "", grade: "", borda: "" }, String)).not.toThrow();
    expect(xml).not.toContain("NaN");
    // regravar o que foi lido continua dando o mesmo
    const de = lerXlsx(escreverXlsx({ ...p, abas: [{ ...p.abas[0]!, graficos: [volta] }] }));
    expect(de.abas[0]!.graficos![0]!.tipo).toBe(tipo);
  });

  it("treemap e explosão solar usam todas as colunas de texto como níveis", () => {
    const p = base();
    const g = graficoDaSelecao(p.abas[0]!, area, "treemap")!;
    expect(g.series[0]!.categorias).toMatch(/\$A\$2:\$B\$5$/);
    expect(arvore(dadosDoGrafico(p, 0, g)).map((n) => [n.nome, n.valor])).toEqual([["Sul", 14], ["Norte", 12]]);
  });

  it("o Excel recebe um gráfico clássico com os números já calculados", () => {
    expect(gravar("histograma").xml).toMatch(/<c:barChart>.*<c:numLit>/);
    expect(gravar("treemap").xml).toMatch(/<c:pieChart>.*Sul – Porto/);
    expect(gravar("caixa").xml).toContain("<c:stockChart>");
    expect(gravar("pareto").xml).toContain('<c:axId val="444"/>');
    expect(gravar("rosca").xml).toContain("<c:doughnutChart>");
  });

  it("ações precisa de 3 ou 4 colunas de números", () => {
    const p = base();
    expect(graficoDaSelecao(p.abas[0]!, { ...area, c1: 1, c2: 3 }, "acoes")).toBeNull();
    expect(graficoDaSelecao(p.abas[0]!, area, "acoes")!.series).toHaveLength(4);
  });

  it("marca vinda de fora: só passa o que tem a forma certa", () => {
    const tipos = new Set(["funil"]);
    expect(lerMarca("{", tipos)).toBeNull();
    expect(lerMarca('{"tipo":"outro","series":[{"valores":"A1"}]}', tipos)).toBeNull();
    expect(lerMarca('{"tipo":"funil","series":[{"valores":5}]}', tipos)).toBeNull();
    expect(lerMarca('{"tipo":"funil","legenda":"<x>","series":[{"valores":"A1","cor":"red"}]}', tipos)).toMatchObject({ legenda: null, series: [{ valores: "A1", cor: undefined }] });
  });

  it("vários intervalos numa referência só, como o Excel guarda", () => {
    const p = base();
    const nome = p.abas[0]!.nome;
    const g = { ...graficoDaSelecao(p.abas[0]!, area, "coluna")!, series: [{ valores: `('${nome}'!$C$2,'${nome}'!$C$4:$C$5)`, categorias: `('${nome}'!$B$2,'${nome}'!$B$4:$B$5)` }] };
    expect(dadosDoGrafico(p, 0, g)).toMatchObject({ categorias: ["Porto", "Belém", "Manaus"], series: [{ valores: [10, 7, 5] }] });
  });

  it("o gráfico acompanha linhas inseridas, e desfazer volta", () => {
    const p = base();
    const aba = p.abas[0]!;
    const g = graficoDaSelecao(aba, area, "coluna")!;
    aba.graficos = [g];
    const antes = g.series[0]!.valores;
    const c = inserirLinhas(aba, 1, 2, p);
    c.fazer();
    expect(aba.graficos[0]!.series[0]!.valores).toMatch(/\$C\$4:\$C\$7$/);
    c.desfazer();
    expect(aba.graficos[0]!.series[0]!.valores).toBe(antes);
  });
});

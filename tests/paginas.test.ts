import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { calcularDinamica, preencherAba, type DefinicaoDinamica } from "../src/dinamica";
import { escreverXlsx } from "../src/escrever";
import { dadosDoGrafico } from "../src/grafico";
import { atualizarGraficosDinamicos, seriesDaDinamica } from "../src/graficoDinamico";
import { htmlDeImpressao, paginasDaAba } from "../src/impressao";
import type { Grafico } from "../src/model";
import { lerXlsx } from "../src/xlsx";

const grande = (l: number, c: number) => lerCsv(Array.from({ length: l }, (_, i) => Array.from({ length: c }, (_, j) => i + j).join(";")).join("\n"));

describe("páginas da impressão", () => {
  it("planilha larga: cada faixa de colunas que cabe no papel vira uma página, sem perder nenhuma", () => {
    const p = grande(3, 40);
    const a = p.abas[0]!;
    const pg = paginasDaAba(a)!;
    expect(pg.colunas.length).toBeGreaterThan(2);
    const html = htmlDeImpressao(a, p.estilos);
    expect(html.match(/<table/g)).toHaveLength(pg.colunas.length + 1);
    expect(html.match(/<td/g)).toHaveLength(120);
    expect(paginasDaAba(a, { ajustarLargura: true })!.colunas).toEqual([]);
    expect(paginasDaAba(a, { paisagem: true })!.colunas.length).toBeLessThan(pg.colunas.length);
  });

  it("gráfico na segunda página sai nela, na posição certa", () => {
    const p = grande(3, 40);
    const a = p.abas[0]!;
    const c = paginasDaAba(a)!.colunas[0]!;
    const html = htmlDeImpressao(a, p.estilos, {}, undefined, [{ l: 0, c, dx: 7, dy: 0, largura: 50, altura: 20, src: "data:image/png;base64,AA==" }]);
    expect(html.match(/<img/g)).toHaveLength(1);
    expect(html.slice(html.indexOf("break-before"))).toContain("left:7px");
  });

  it("linhas: quebra onde o papel acaba e nas quebras manuais", () => {
    const a = grande(200, 2).abas[0]!;
    const auto = paginasDaAba(a)!.linhas;
    expect(auto.length).toBeGreaterThan(2);
    a.preservado = { quebrasLinhas: [5] };
    const com = paginasDaAba(a)!.linhas;
    expect(com[0]).toBe(5);
    expect(com[1]).toBe(5 + auto[0]!);
  });
});

it("cálculo manual vai para o .xlsx e volta", () => {
  const p = grande(1, 1);
  expect(lerXlsx(escreverXlsx(p)).calculoManual).toBeUndefined();
  p.calculoManual = true;
  expect(lerXlsx(escreverXlsx(p)).calculoManual).toBe(true);
});

describe("gráfico dinâmico", () => {
  const montar = (def: Partial<DefinicaoDinamica>) => {
    const p = lerCsv("Região;Cidade;Vendas\nSul;Porto;5\nSul;Lages;2\nNorte;Belém;3\nNorte;Manaus;1");
    const d = { origem: p.abas[0]!.nome, intervalo: { l1: 0, c1: 0, l2: 4, c2: 2 }, linhas: [{ coluna: 0 }], colunas: [], valores: [{ coluna: 2, resumo: "soma" }], filtros: [], ...def } as DefinicaoDinamica;
    const aba = { ...lerCsv("x").abas[0]!, nome: "Resumo" };
    p.abas.push(aba);
    const refazer = () => {
      const r = calcularDinamica(p, d)!;
      preencherAba(aba, r, () => 0, String);
      return r;
    };
    return { p, d, aba, refazer };
  };

  it("usa só os dados: subtotais e total geral ficam de fora", () => {
    const { p, aba, refazer } = montar({ linhas: [{ coluna: 0 }, { coluna: 1 }] });
    const g = { tipo: "coluna", titulo: null, legenda: null, empilhado: false, l: 0, c: 5, dx: 0, dy: 0, largura: 9, altura: 9, series: seriesDaDinamica(aba, refazer()), dinamico: true } as Grafico;
    const v = dadosDoGrafico(p, 1, g).series[0]!.valores;
    expect([...v].sort()).toEqual([1, 2, 3, 5]);
    expect(dadosDoGrafico(p, 1, g).categorias.join()).toContain("Porto");
  });

  it("dados novos na origem: o gráfico cresce junto e guarda a cor escolhida", () => {
    const { p, aba, refazer, d } = montar({});
    aba.graficos = [{ tipo: "coluna", titulo: null, legenda: null, empilhado: false, l: 0, c: 5, dx: 0, dy: 0, largura: 9, altura: 9, series: seriesDaDinamica(aba, refazer()).map((s) => ({ ...s, cor: "#112233" })), dinamico: true }];
    p.abas[0]!.celulas.set("5,0", { valor: "Leste", texto: "Leste", estilo: 0 });
    p.abas[0]!.celulas.set("5,2", { valor: 9, texto: "9", estilo: 0 });
    p.abas[0]!.linhas = 6;
    d.intervalo.l2 = 5;
    aba.graficos = atualizarGraficosDinamicos(aba, refazer());
    expect([...dadosDoGrafico(p, 1, aba.graficos![0]!).series[0]!.valores].sort()).toEqual([4, 7, 9]);
    expect(aba.graficos![0]!.series[0]!.cor).toBe("#112233");
  });
});

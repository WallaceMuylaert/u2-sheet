import type { ResultadoDinamica } from "./dinamica";
import type { Aba, Grafico, SerieGrafico } from "./model";
import { indiceParaColuna } from "./xlsx";

/** Gráfico dinâmico: as séries saem do resultado da tabela dinâmica (sem subtotais nem totais) e são refeitas com ele. */

/** Séries com os dados da dinâmica que está em `aba`: uma por coluna de valor; os rótulos das linhas são as categorias. */
export function seriesDaDinamica(aba: Aba, r: ResultadoDinamica): SerieGrafico[] {
  const linhas = r.tipos.flatMap((t, l) => (t === "dado" ? [l] : []));
  if (!linhas.length) return [];
  const nome = /^[A-Za-z_][\w.]*$/.test(aba.nome) ? aba.nome : `'${aba.nome.replace(/'/g, "''")}'`;
  const blocos: Array<[number, number]> = [];
  for (const l of linhas) {
    const u = blocos.at(-1);
    if (u && u[1] === l - 1) u[1] = l;
    else blocos.push([l, l]);
  }
  const area = (c1: number, c2: number): string => {
    const uma = (l1: number, l2: number): string => {
      const [a, b] = [`$${indiceParaColuna(c1)}$${l1 + 1}`, `$${indiceParaColuna(c2)}$${l2 + 1}`];
      return `${nome}!${a === b ? a : `${a}:${b}`}`;
    };
    if (blocos.length === 1) return uma(...blocos[0]!);
    const junta = `(${blocos.map((b) => uma(...b)).join(",")})`;
    // a referência tem tamanho máximo no Excel: com grupos demais, vai o trecho todo (com os subtotais)
    return junta.length <= 8000 ? junta : uma(blocos[0]![0], blocos.at(-1)![1]);
  };
  const cab = r.tipos.lastIndexOf("cabecalho");
  const largura = Math.max(...r.celulas.map((x) => x.length));
  const rotulos = r.colunasDeRotulo;
  const series: SerieGrafico[] = [];
  for (let c = rotulos; c < Math.min(largura, r.colunaTotal ?? Infinity) && series.length < 255; c++) {
    series.push({ ...(cab >= 0 ? { nomeRef: `${nome}!$${indiceParaColuna(c)}$${cab + 1}` } : {}), ...(rotulos > 0 ? { categorias: area(0, rotulos - 1) } : {}), valores: area(c, c) });
  }
  return series;
}

/** O que a pessoa escolheu na série e não depende dos dados. */
const escolhas = (s: SerieGrafico | undefined): Partial<SerieGrafico> => ({ ...(s?.cor ? { cor: s.cor } : {}), ...(s?.eixo2 ? { eixo2: true as const } : {}), ...(s?.tendencia ? { tendencia: s.tendencia } : {}) });

/** Os gráficos da aba com as séries refeitas (os que não são dinâmicos ficam como estão). As cores escolhidas ficam. */
export function atualizarGraficosDinamicos(aba: Aba, r: ResultadoDinamica): Grafico[] | undefined {
  if (!aba.graficos?.some((g) => g.dinamico)) return aba.graficos;
  const novas = seriesDaDinamica(aba, r);
  if (!novas.length) return aba.graficos;
  return aba.graficos.map((g) => (g.dinamico ? { ...g, xmlOriginal: undefined, series: novas.map((s, i) => ({ ...s, ...escolhas(g.series[i]), ...(g.tipo === "combinacao" ? { tipoSerie: i ? ("linha" as const) : ("coluna" as const) } : {}) })) } : g));
}

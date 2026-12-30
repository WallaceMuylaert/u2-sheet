import type { Grafico, SerieGrafico, TipoGrafico } from "./model";

/** O que cada tipo de gráfico aceita, como no Excel. A janela, o desenho e o arquivo consultam daqui. */

const conjunto = (t: string): ReadonlySet<string> => new Set(t.split(" "));
const TITULOS = conjunto("coluna barra linha area combinacao cascata dispersao bolhas acoes histograma pareto caixa");
const ROTULOS = conjunto("coluna barra linha area combinacao cascata dispersao bolhas radar pizza rosca");
const TENDENCIA = conjunto("coluna barra linha area combinacao dispersao bolhas");
const SEGUNDO_EIXO = conjunto("coluna linha area combinacao");
const TABELA = conjunto("coluna barra linha area combinacao");

type Quem = Pick<Grafico, "tipo" | "empilhado">;
export const aceitaTitulos = (t: TipoGrafico): boolean => TITULOS.has(t);
export const aceitaRotulos = (t: TipoGrafico): boolean => ROTULOS.has(t);
export const aceitaTabela = (t: TipoGrafico): boolean => TABELA.has(t);
export const aceitaSegundoEixo = (t: TipoGrafico): boolean => SEGUNDO_EIXO.has(t);
/** Séries empilhadas não têm linha de tendência (só a combinação, que nunca empilha, ignora a marca). */
export const aceitaTendencia = (g: Quem): boolean => TENDENCIA.has(g.tipo) && !(g.empilhado && ["coluna", "barra", "area"].includes(g.tipo));

/** Séries no segundo eixo. Se todas estivessem nele, não haveria o primeiro: aí ninguém está. */
export function noSegundoEixo(g: Quem & { series: Array<Pick<SerieGrafico, "eixo2">> }): boolean[] {
  const vale = aceitaSegundoEixo(g.tipo) && g.series.some((s) => !s.eixo2);
  return g.series.map((s) => vale && !!s.eixo2);
}

import type { AjusteEstilo } from "./edicao";

/**
 * Estilos de célula prontos (guia Início → "Estilos"): cada um é um conjunto de ajustes de formato aplicado às
 * células selecionadas. Nomes e cores seguem o que o Excel oferece; o desenho é nosso.
 */
const fio = (cor: string) => ({ estilo: "thin", cor });
const caixa = (cor: string): NonNullable<AjusteEstilo["bordas"]> => ({ esq: fio(cor), dir: fio(cor), cima: fio(cor), baixo: fio(cor) });
const cinzaClaro = "#F2F2F2";

export const ESTILOS_PRONTOS: Array<{ nome: string; grupo: string; ajuste: AjusteEstilo }> = [
  { grupo: "Bom, ruim e neutro", nome: "Normal", ajuste: { negrito: false, italico: false, sublinhado: false, posicao: undefined, tachado: false, corAutomatica: true, fundo: null, bordas: {}, formato: "General" } },
  { grupo: "Bom, ruim e neutro", nome: "Bom", ajuste: { cor: "#006100", fundo: "#C6EFCE" } },
  { grupo: "Bom, ruim e neutro", nome: "Ruim", ajuste: { cor: "#9C0006", fundo: "#FFC7CE" } },
  { grupo: "Bom, ruim e neutro", nome: "Neutro", ajuste: { cor: "#9C5700", fundo: "#FFEB9C" } },
  { grupo: "Dados e modelo", nome: "Entrada", ajuste: { cor: "#3F3F76", fundo: "#FFCC99", bordas: caixa("#7F7F7F") } },
  { grupo: "Dados e modelo", nome: "Saída", ajuste: { cor: "#3F3F3F", negrito: true, fundo: cinzaClaro, bordas: caixa("#3F3F3F") } },
  { grupo: "Dados e modelo", nome: "Cálculo", ajuste: { cor: "#FA7D00", negrito: true, fundo: cinzaClaro, bordas: caixa("#7F7F7F") } },
  { grupo: "Dados e modelo", nome: "Célula de verificação", ajuste: { cor: "#FFFFFF", negrito: true, fundo: "#A5A5A5", bordas: { esq: { estilo: "double", cor: "#3F3F3F" }, dir: { estilo: "double", cor: "#3F3F3F" }, cima: { estilo: "double", cor: "#3F3F3F" }, baixo: { estilo: "double", cor: "#3F3F3F" } } } },
  { grupo: "Dados e modelo", nome: "Nota", ajuste: { fundo: "#FFFFCC", bordas: caixa("#B2B2B2") } },
  { grupo: "Dados e modelo", nome: "Texto de aviso", ajuste: { cor: "#FF0000" } },
  { grupo: "Dados e modelo", nome: "Texto explicativo", ajuste: { cor: "#7F7F7F", italico: true } },
  { grupo: "Títulos", nome: "Título", ajuste: { cor: "#44546A", negrito: true, tamanho: 18 } },
  { grupo: "Títulos", nome: "Título 1", ajuste: { cor: "#44546A", negrito: true, tamanho: 15, bordas: { baixo: { estilo: "thick", cor: "#4472C4" } } } },
  { grupo: "Títulos", nome: "Título 2", ajuste: { cor: "#44546A", negrito: true, tamanho: 13, bordas: { baixo: { estilo: "thick", cor: "#ACCCEA" } } } },
  { grupo: "Títulos", nome: "Título 3", ajuste: { cor: "#44546A", negrito: true, tamanho: 11, bordas: { baixo: { estilo: "medium", cor: "#ACCCEA" } } } },
  { grupo: "Títulos", nome: "Total", ajuste: { negrito: true, bordas: { cima: fio("#4472C4"), baixo: { estilo: "double", cor: "#4472C4" } } } },
  { grupo: "Formato do número", nome: "Moeda", ajuste: { formato: '"R$" #,##0.00' } },
  { grupo: "Formato do número", nome: "Porcentagem", ajuste: { formato: "0%" } },
  { grupo: "Formato do número", nome: "Separador de milhar", ajuste: { formato: "#,##0.00" } },
];

export const ajusteDoEstiloPronto = (nome: string): AjusteEstilo | null => ESTILOS_PRONTOS.find((e) => e.nome === nome)?.ajuste ?? null;

/** `builtinId` do Excel e o nome em inglês gravado no arquivo, para cada estilo pronto. */
export const IDS_DOS_PRONTOS: Record<string, { id: number; ingles: string }> = {
  Bom: { id: 26, ingles: "Good" },
  Ruim: { id: 27, ingles: "Bad" },
  Neutro: { id: 28, ingles: "Neutral" },
  Entrada: { id: 20, ingles: "Input" },
  "Saída": { id: 21, ingles: "Output" },
  "Cálculo": { id: 22, ingles: "Calculation" },
  "Célula de verificação": { id: 23, ingles: "Check Cell" },
  Nota: { id: 10, ingles: "Note" },
  "Texto de aviso": { id: 11, ingles: "Warning Text" },
  "Texto explicativo": { id: 53, ingles: "Explanatory Text" },
  "Título": { id: 15, ingles: "Title" },
  "Título 1": { id: 16, ingles: "Heading 1" },
  "Título 2": { id: 17, ingles: "Heading 2" },
  "Título 3": { id: 18, ingles: "Heading 3" },
  Total: { id: 25, ingles: "Total" },
  Moeda: { id: 4, ingles: "Currency" },
  Porcentagem: { id: 5, ingles: "Percent" },
  "Separador de milhar": { id: 3, ingles: "Comma" },
};

/** Nome em português de um estilo pronto pelo `builtinId` (null se não é um dos nossos). */
export function nomeDoPronto(id: number): string | null {
  for (const [nome, x] of Object.entries(IDS_DOS_PRONTOS)) if (x.id === id) return nome;
  return null;
}

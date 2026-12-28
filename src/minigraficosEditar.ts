import type { Aba, Intervalo, Planilha, Preservado } from "./model";
import { limparSparklines, naoVazia, NS_X14, NS_XM } from "./preservar";
import { DESTAQUES, lerFaixa, type Destaque, type GrupoSparkline } from "./sparklines";
import { copiarFormula } from "./formulas";
import { decodificar } from "./xml";
import { indiceParaColuna, lerReferencia } from "./xlsx";

/** Criar, alterar e apagar minigráficos: funções que recebem o XML dos grupos e devolvem outro (`Aba.preservado.sparklines`). */

export interface OpcoesMinigrafico {
  tipo: GrupoSparkline["tipo"];
  cor: string;
  /** Da linha, em pt. */
  espessura: number;
  ligados: Record<Destaque, boolean>;
  cores: Record<Destaque, string>;
  eixo: boolean;
  /** Todos os minigráficos do grupo com o mesmo mínimo e máximo. */
  mesmaEscala: boolean;
}

export const NOMES_MINIGRAFICO: Record<GrupoSparkline["tipo"], string> = { line: "Linha", column: "Colunas", stacked: "Ganhos/perdas" };
const LISTA = Object.keys(DESTAQUES) as Destaque[];
const cada = <T>(f: (d: Destaque) => T): Record<Destaque, T> => Object.fromEntries(LISTA.map((d) => [d, f(d)])) as Record<Destaque, T>;

export const opcoesNovas = (tipo: GrupoSparkline["tipo"]): OpcoesMinigrafico => ({
  tipo, cor: "#376092", espessura: 0.75, eixo: false, mesmaEscala: false,
  // ganhos/perdas sem as perdas de outra cor não se lê
  ligados: cada((d) => d === "negativos" && tipo === "stacked"),
  cores: cada((d) => (d === "marcadores" ? "#376092" : "#D00000")),
});

export function opcoesDe(g: GrupoSparkline): OpcoesMinigrafico {
  const ligado = (d: Destaque): boolean => (d === "negativos" ? g.negativos : d === "marcadores" ? g.marcadores : !!g.pontos?.[d]);
  return {
    tipo: g.tipo, cor: g.cor, espessura: Math.round((g.espessura / (96 / 72)) * 100) / 100,
    ligados: cada(ligado),
    cores: cada((d) => (d === "negativos" ? g.corNegativa : d === "marcadores" ? g.corMarcador : (g.pontos?.[d] ?? "#D00000"))),
    eixo: !!g.eixo, mesmaEscala: g.minimo === "group" && g.maximo === "group",
  };
}

const X = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const ref = (l: number, c: number): string => `${indiceParaColuna(c)}${l + 1}`;
/** "Plan1!A1:E1", com aspas no nome só quando precisa. */
export const textoDaFaixa = (aba: string, i: Intervalo): string => {
  const nome = /^[A-Za-z_][\w.]*$/.test(aba) && !/^[A-Za-z]{1,3}\d+$/.test(aba) && !/^r\d*c\d*$/i.test(aba) ? aba : `'${aba.replace(/'/g, "''")}'`;
  return `${nome}!${ref(i.l1, i.c1)}${i.l1 === i.l2 && i.c1 === i.c2 ? "" : `:${ref(i.l2, i.c2)}`}`;
};

export interface ItemNovo {
  l: number;
  c: number;
  formula: string;
}

/** Lê um intervalo digitado ("A1:E5", "Vendas!B2:F2"). Lança um erro com a explicação se não servir. */
export function faixaDigitada(p: Planilha, aba: Aba, texto: string, campo: string): { aba: Aba; i: Intervalo } {
  const f = lerFaixa(texto.replace(/^=/, ""));
  if (!f || f.l2 > 1_048_575 || f.c2 > 16_383 || f.l1 < 0) throw new Error(`${campo}: escreva um intervalo, como A1:E5.`);
  const dona = f.aba === null ? aba : p.abas.find((a) => a.nome.toLowerCase() === f.aba!.toLowerCase());
  if (!dona) throw new Error(`${campo}: a aba "${f.aba}" não existe.`);
  return { aba: dona, i: { l1: f.l1, c1: f.c1, l2: f.l2, c2: f.c2 } };
}

/** Reparte os dados pelas células de destino: um minigráfico por linha ou por coluna dos dados. */
export function distribuir(fonte: Aba, dados: Intervalo, onde: Intervalo): ItemNovo[] {
  const nl = dados.l2 - dados.l1 + 1;
  const nc = dados.c2 - dados.c1 + 1;
  const alto = onde.l2 - onde.l1 + 1;
  const largo = onde.c2 - onde.c1 + 1;
  if (alto > 1 && largo > 1) throw new Error("Onde colocar: use células de uma linha só ou de uma coluna só.");
  const n = alto * largo;
  let porLinha: boolean;
  if (n === 1) {
    if (nl > 1 && nc > 1) throw new Error("Para uma célula só, os dados têm que estar numa linha ou numa coluna.");
    porLinha = nl === 1;
  } else if (nl === n && nc === n) porLinha = alto > 1;
  else if (nl === n) porLinha = true;
  else if (nc === n) porLinha = false;
  else throw new Error(`São ${n} células para ${nl} ${nl === 1 ? "linha" : "linhas"} e ${nc} ${nc === 1 ? "coluna" : "colunas"} de dados. O número de células tem que ser igual ao de linhas ou ao de colunas.`);
  return Array.from({ length: n }, (_, i) => ({
    l: onde.l1 + (alto > 1 ? i : 0),
    c: onde.c1 + (alto > 1 ? 0 : i),
    formula: textoDaFaixa(fonte.nome, porLinha ? { ...dados, l1: dados.l1 + i, l2: dados.l1 + i } : { ...dados, c1: dados.c1 + i, c2: dados.c1 + i }),
  }));
}

/** Palpite para a caixa: seleção vazia é o destino (dados à esquerda); seleção com números são os dados (destino à direita). */
export function palpite(aba: Aba, r: Intervalo): { dados: Intervalo | null; onde: Intervalo | null } {
  const numero = (l: number, c: number): boolean => typeof aba.celulas.get(`${l},${c}`)?.valor === "number";
  let achou = false;
  for (let l = r.l1; l <= Math.min(r.l2, r.l1 + 1000) && !achou; l++) for (let c = r.c1; c <= Math.min(r.c2, r.c1 + 200) && !achou; c++) achou = numero(l, c);
  if (achou) {
    // o rótulo na primeira coluna (nome da linha) não é dado
    let c1 = r.c1;
    while (c1 < r.c2 && !numero(r.l1, c1) && !numero(r.l2, c1)) c1++;
    let l1 = r.l1;
    while (l1 < r.l2 && !numero(l1, c1) && !numero(l1, r.c2)) l1++;
    const dados = { ...r, l1, c1 };
    return { dados, onde: { l1, l2: r.l2, c1: r.c2 + 1, c2: r.c2 + 1 } };
  }
  if (r.c1 !== r.c2) return { dados: null, onde: r };
  let c = r.c1 - 1;
  while (c >= 0 && numero(r.l1, c)) c--;
  return { dados: c + 1 < r.c1 ? { l1: r.l1, l2: r.l2, c1: c + 1, c2: r.c1 - 1 } : null, onde: r };
}

// ------------------------------------------------------------------ XML

const ITEM = /<(?:\w+:)?sparkline>[\s\S]*?<\/(?:\w+:)?sparkline>/g;
const posicao = (item: string): { l: number; c: number } | null => {
  const m = /<(?:\w+:)?sqref>([^<]+)</.exec(item);
  return m ? lerReferencia(decodificar(m[1]!).trim()) : null;
};

/** Tira os minigráficos das células do intervalo; grupo que fica vazio some. */
export function semMinigraficos(xmls: string[] | undefined, r: Intervalo): Preservado["sparklines"] {
  if (!xmls) return undefined;
  return naoVazia(xmls.map((x) => limparSparklines(x.replace(ITEM, (s) => {
    const p = posicao(s);
    return p && p.l >= r.l1 && p.l <= r.l2 && p.c >= r.c1 && p.c <= r.c2 ? "" : s;
  }))));
}

/** Índice do grupo que tem um minigráfico na célula (-1 = nenhum). */
export const grupoDaCelula = (xmls: string[] | undefined, l: number, c: number): number =>
  (xmls ?? []).findIndex((x) => [...x.matchAll(ITEM)].some((m) => ((p) => p?.l === l && p.c === c)(posicao(m[0]))));

export function comDados(xml: string, l: number, c: number, formula: string): string {
  return xml.replace(ITEM, (s) => {
    const p = posicao(s);
    return p?.l === l && p.c === c ? s.replace(/(<(\w+:)?f>)[\s\S]*?(<\/(?:\w+:)?f>)/, (_, a: string, _p: string, b: string) => a + X(formula) + b) : s;
  });
}

/** Ordem dos elementos de cor no formato. */
const CORES = ["colorSeries", "colorNegative", "colorAxis", "colorMarkers", "colorFirst", "colorLast", "colorHigh", "colorLow"];

/** Aplica as opções ao grupo. O que não mudou em relação a `antes` (cores do tema, eixo de datas, limites) fica como veio. */
export function comOpcoes(xml: string, o: OpcoesMinigrafico, antes: OpcoesMinigrafico | null): string {
  const m = /^\s*<(\w+:)?sparklineGroup(?:\s[^>]*)?>/.exec(xml);
  if (!m) return xml;
  const p = m[1] ?? "";
  let abre = m[0];
  let resto = xml.slice(m[0].length);
  const por = (nome: string, valor: string | null): void => {
    abre = abre.replace(new RegExp(`\\s${nome}="[^"]*"`), "");
    if (valor !== null) abre = abre.replace(/>$/, () => ` ${nome}="${valor}">`);
  };
  if (o.tipo !== antes?.tipo) por("type", o.tipo === "line" ? null : o.tipo);
  if (o.espessura !== antes?.espessura) por("lineWeight", String(o.espessura));
  for (const d of LISTA) if (o.ligados[d] !== antes?.ligados[d]) por(DESTAQUES[d].atributo, o.ligados[d] ? "1" : null);
  if (o.eixo !== antes?.eixo) por("displayXAxis", o.eixo ? "1" : null);
  if (o.mesmaEscala !== (antes?.mesmaEscala ?? false)) {
    for (const lado of ["min", "max"]) por(`${lado}AxisType`, o.mesmaEscala ? "group" : null);
    por("manualMin", null);
    por("manualMax", null);
  }
  const cores = new Map<string, string>();
  resto = resto.replace(/<(?:\w+:)?(color\w+)(?:\s[^>]*?)?(?:\/>|>\s*<\/(?:\w+:)?\1>)/g, (inteiro, nome: string) => {
    cores.set(nome, inteiro);
    return "";
  });
  const pintar = (nome: string, cor: string, velha: string | undefined): void => {
    if (cor !== velha || !cores.has(nome)) cores.set(nome, `<${p}${nome} rgb="FF${cor.replace("#", "").toUpperCase()}"/>`);
  };
  pintar("colorSeries", o.cor, antes?.cor);
  for (const d of LISTA) if (o.ligados[d] || !antes) pintar(DESTAQUES[d].elemento, o.cores[d], antes?.cores[d]);
  if (!cores.has("colorAxis")) pintar("colorAxis", "#000000", undefined);
  return abre + [...cores].sort(([a], [b]) => CORES.indexOf(a) - CORES.indexOf(b)).map(([, x]) => x).join("") + resto;
}

export function grupoNovo(o: OpcoesMinigrafico, itens: ItemNovo[]): string {
  const vazio = `<x14:sparklineGroup xmlns:x14="${NS_X14}" xmlns:xm="${NS_XM}" displayEmptyCellsAs="gap"><x14:sparklines>${itens.map((i) => `<x14:sparkline><xm:f>${X(i.formula)}</xm:f><xm:sqref>${ref(i.l, i.c)}</xm:sqref></x14:sparkline>`).join("")}</x14:sparklines></x14:sparklineGroup>`;
  return comOpcoes(vazio, o, null);
}

// ------------------------------------------------------------------ copiar e preencher

/** Um minigráfico copiado: onde estava e o XML dele e do grupo (tipo, cores e opções). */
export interface MinigraficoCopiado {
  l: number;
  c: number;
  grupo: string;
  item: string;
}

/** Os minigráficos das células do intervalo. */
export function copiarMinigraficos(xmls: string[] | undefined, r: Intervalo): MinigraficoCopiado[] {
  return (xmls ?? []).flatMap((grupo) => [...grupo.matchAll(ITEM)].flatMap(([item]) => {
    const p = posicao(item);
    return p && p.l >= r.l1 && p.l <= r.l2 && p.c >= r.c1 && p.c <= r.c2 ? [{ ...p, grupo, item }] : [];
  }));
}

export interface DestinoDeMinigrafico {
  de: MinigraficoCopiado;
  l: number;
  c: number;
}

/** O item na célula nova: os dados andam o mesmo que a célula, como numa fórmula (o que tem $ fica). */
const itemEm = ({ de, l, c }: DestinoDeMinigrafico, andar: boolean): string =>
  de.item
    .replace(/(<(?:\w+:)?f>)([\s\S]*?)(<\/(?:\w+:)?f>)/, (_, a: string, f: string, b: string) => a + (andar ? X(copiarFormula(decodificar(f), l - de.l, c - de.c)) : f) + b)
    .replace(/(<(?:\w+:)?sqref>)[^<]*/, (_, a: string) => a + ref(l, c));

/**
 * Põe as cópias nos destinos, no lugar do que houver em `limpar`. Se o grupo de origem está nesta aba e `mesmoGrupo`
 * (preencher), a cópia entra nele, como no Excel; senão (colar), cada grupo de origem vira um grupo novo.
 * Dados que cairiam fora da planilha não geram minigráfico.
 */
export function comCopias(xmls: string[] | undefined, destinos: DestinoDeMinigrafico[], limpar: Intervalo, o: { mesmoGrupo?: boolean; andar?: boolean } = {}): Preservado["sparklines"] {
  const andar = o.andar !== false;
  const porGrupo = new Map<string, string[]>();
  for (const d of destinos) (porGrupo.get(d.de.grupo) ?? porGrupo.set(d.de.grupo, []).get(d.de.grupo)!).push(itemEm(d, andar));
  const com = (xml: string, itens: string[]): string => xml.replace(/<\/(?:\w+:)?sparklines>/, (fim) => itens.join("") + fim);
  const saida: Array<string | null> = [];
  for (const x of xmls ?? []) {
    const sem = semMinigraficos([x], limpar)?.[0] ?? null;
    const novos = o.mesmoGrupo ? porGrupo.get(x) : undefined;
    if (novos) porGrupo.delete(x);
    // o grupo pode ter ficado vazio, mas ainda vai receber as cópias
    saida.push(novos ? limparSparklines(com(sem ?? x.replace(ITEM, ""), novos)) : sem);
  }
  for (const [grupo, itens] of porGrupo) saida.push(limparSparklines(com(grupo.replace(ITEM, ""), itens)));
  return naoVazia(saida);
}

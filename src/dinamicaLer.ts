import { compilarCalculado, type AgruparData, type CampoCalculado, type CampoDinamico, type DefinicaoDinamica, type FiltroDinamico, type MostrarComo, type Resumo, type ValorDinamico } from "./dinamica";
import { caminhoDasRelacoes, relacoes } from "./leitorGraficos";
import type { Aba, Intervalo } from "./model";
import { lerReferencia } from "./xlsx";
import { attr, decodificar, els, primeiro } from "./xml";

/**
 * Tabela dinâmica de um .xlsx do Excel (ou do LibreOffice) virando a definição do U2, para continuar sendo uma
 * tabela dinâmica (editar, atualizar) e não só os valores. Só quando tudo tem equivalente no U2 e quando a aba tem
 * apenas a tabela: o U2 refaz a aba inteira ao atualizar, e nada que estiver nela pode se perder.
 */
export interface DinamicaLida {
  def: Omit<DefinicaoDinamica, "origem" | "intervalo"> & { origem?: string; intervalo?: Intervalo };
  /** A origem é uma tabela ou nome: resolvida depois de ler todas as abas. */
  nomeOrigem?: string;
}

const RESUMOS: Record<string, Resumo> = { sum: "soma", count: "contagem", average: "media", max: "maximo", min: "minimo" };
const MOSTRAR: Record<string, MostrarComo> = { percentOfTotal: "total", percentOfRow: "linha", percentOfCol: "coluna" };

const intervaloDe = (ref: string): Intervalo | null => {
  if (!/^\$?[A-Z]+\$?\d+(:\$?[A-Z]+\$?\d+)?$/i.test(ref)) return null;
  const [a, b = a] = ref.replace(/\$/g, "").split(":") as [string, string?];
  const x = lerReferencia(a);
  const y = lerReferencia(b);
  return { l1: x.l, c1: x.c, l2: y.l, c2: y.c };
};

/** As tabelas dinâmicas da aba (pelas relações dela). null em cada uma que não dá para trazer. */
export function lerDinamicaDaAba(aba: Aba, caminho: string, ler: (p: string) => string | null): DinamicaLida | null {
  const rels = [...relacoes(ler(caminhoDasRelacoes(caminho)), caminho).values()].filter((r) => r.tipo.endsWith("/pivotTable"));
  if (rels.length !== 1) return null; // nenhuma, ou várias na mesma aba (o U2 tem uma por aba)
  const xml = ler(rels[0]!.alvo);
  if (!xml) return null;
  const raiz = primeiro(xml, "pivotTableDefinition");
  if (!raiz) return null;
  const relCache = [...relacoes(ler(caminhoDasRelacoes(rels[0]!.alvo)), rels[0]!.alvo).values()].find((r) => r.tipo.endsWith("/pivotCacheDefinition"));
  const cache = relCache ? ler(relCache.alvo) : null;
  if (!cache) return null;

  // a origem: um intervalo de outra aba, ou uma tabela / nome
  const fonte = primeiro(cache, "worksheetSource");
  if (!fonte || attr(primeiro(cache, "cacheSource"), "type") !== "worksheet") return null;
  const nomeOrigem = attr(fonte, "name");
  const folha = attr(fonte, "sheet");
  const ref = attr(fonte, "ref");
  const intervalo = ref ? intervaloDe(ref) : null;
  if (!nomeOrigem && (!folha || !intervalo)) return null;

  const camposCache = els(primeiro(cache, "cacheFields")?.miolo ?? "", "cacheField");
  // datas agrupadas por ano, trimestre ou mês no próprio campo; outros grupos (números, itens, dois níveis) não
  const AGRUPAR: Record<string, AgruparData> = { years: "ano", quarters: "trimestre", months: "mes" };
  const agrupar: Array<AgruparData | undefined> = [];
  for (const [i, c] of camposCache.entries()) {
    const g = primeiro(c.miolo, "fieldGroup");
    if (!g) continue;
    const por = attr(primeiro(g.miolo, "rangePr"), "groupBy");
    if (attr(g, "base") !== String(i) || attr(g, "par") !== null || !por || !AGRUPAR[por]) return null;
    agrupar[i] = AGRUPAR[por];
  }
  // itens de cada campo, como o U2 compara no filtro: o texto em minúsculas; null se não for texto (número, data…),
  // porque aí o U2 compara pelo texto formatado da célula, que o arquivo não tem
  const itens = camposCache.map((c) => [...(primeiro(c.miolo, "sharedItems")?.miolo ?? "").matchAll(/<(s|n|b|m|d|e)\b([^>]*?)\/?>/g)].map(([, t, a]) =>
    t === "m" ? "(vazio)" : t === "s" ? decodificar(/\sv="([^"]*)"/.exec(a ?? "")?.[1] ?? "").toLocaleLowerCase("pt-BR") : null));
  const nomes = camposCache.map((c) => decodificar(attr(c, "name") ?? ""));
  const calculado = camposCache.map((c) => attr(c, "formula"));
  const nCampos = camposCache.findIndex((_, i) => calculado[i] !== null);
  const naOrigem = nCampos < 0 ? camposCache.length : nCampos;

  const pivotFields = els(primeiro(raiz.miolo, "pivotFields")?.miolo ?? "", "pivotField");
  const indices = (tag: string): number[] => els(primeiro(raiz.miolo, tag)?.miolo ?? "", "field").map((f) => Number(attr(f, "x") ?? "-1"));
  const linhas = indices("rowFields").filter((x) => x !== -2);
  const colunas = indices("colFields").filter((x) => x !== -2);
  if (!linhas.length || [...linhas, ...colunas].some((x) => x < 0 || x >= naOrigem)) return null;

  const valores: ValorDinamico[] = [];
  const calculados: CampoCalculado[] = [];
  for (const d of els(primeiro(raiz.miolo, "dataFields")?.miolo ?? "", "dataField")) {
    const fld = Number(attr(d, "fld") ?? "-1");
    const resumo = RESUMOS[attr(d, "subtotal") ?? "sum"];
    const como = attr(d, "showDataAs");
    const mostrar = como ? MOSTRAR[como] : undefined;
    if (!resumo || (como && como !== "normal" && !mostrar)) return null;
    if (fld >= naOrigem && calculado[fld]) {
      // campo calculado: o Excel guarda sem "=" e com ponto decimal
      const f = calculado[fld]!;
      if (resumo !== "soma" || mostrar || /[(),;]/.test(f)) return null;
      const formula = `=${decodificar(f).replace(/(\d)\.(\d)/g, "$1,$2")}`;
      if (typeof compilarCalculado(formula, nomes.slice(0, naOrigem).map((nome, coluna) => ({ nome, coluna }))) === "string") return null;
      calculados.push({ nome: nomes[fld]!, formula });
      continue;
    }
    if (fld < 0 || fld >= naOrigem) return null;
    valores.push({ coluna: fld, resumo, ...(mostrar ? { mostrar } : {}) });
  }
  if (!valores.length && !calculados.length) return null;

  // filtros: o campo de filtro (página) e os itens escondidos das linhas e colunas
  const filtros: FiltroDinamico[] = [];
  const paginas = els(primeiro(raiz.miolo, "pageFields")?.miolo ?? "", "pageField");
  const ocultosDe = (i: number): string[] => {
    const lista = els(primeiro(pivotFields[i]?.miolo ?? "", "items")?.miolo ?? "", "item");
    return lista.filter((it) => attr(it, "h") === "1" && attr(it, "x") !== null).map((it) => itens[i]?.[Number(attr(it, "x"))] ?? null) as string[];
  };
  for (const pg of paginas) {
    const i = Number(attr(pg, "fld") ?? "-1");
    if (i < 0 || i >= naOrigem) return null;
    const escolhido = attr(pg, "item");
    const ocultos = escolhido !== null ? (itens[i] ?? []).filter((_, k) => k !== Number(escolhido)) as string[] : ocultosDe(i);
    filtros.push({ coluna: i, ocultos });
  }
  for (const i of [...linhas, ...colunas]) {
    const ocultos = ocultosDe(i);
    if (ocultos.length) filtros.push({ coluna: i, ocultos });
  }
  if (filtros.some((f) => f.ocultos.some((t) => t === null || t === undefined))) return null;

  // ordem pelo valor (autoSortScope): o U2 ordena pelo primeiro valor
  let ordem: DefinicaoDinamica["ordem"];
  const primeiraLinha = pivotFields[linhas[0]!];
  if (primeiraLinha && /<autoSortScope\b/.test(primeiraLinha.miolo)) {
    const tipo = attr(primeiraLinha, "sortType");
    ordem = tipo === "descending" ? "maior" : tipo === "ascending" ? "menor" : undefined;
  }
  const semSubtotal = linhas.every((i) => attr(pivotFields[i], "defaultSubtotal") === "0");

  // a aba precisa ter só a tabela (e o filtro em cima dela)
  const local = intervaloDe(attr(primeiro(raiz.miolo, "location"), "ref") ?? "");
  if (!local) return null;
  const topo = local.l1 - (paginas.length ? paginas.length + 1 : 0);
  for (const k of aba.celulas.keys()) {
    const [l, c] = k.split(",").map(Number) as [number, number];
    if (l < topo || l > local.l2 || c < local.c1 || c > local.c2) return null;
  }

  const base = nomeOrigem ? { c1: 0 } : intervalo!;
  const campo = (i: number): CampoDinamico => ({ coluna: base.c1 + i, ...(agrupar[i] ? { agrupar: agrupar[i] } : {}) });
  if (agrupar.some((g, i) => g && !linhas.includes(i) && !colunas.includes(i))) return null;
  if (filtros.some((f) => agrupar[f.coluna])) return null; // filtro em data agrupada: os rótulos são outros
  const def: DinamicaLida["def"] = {
    ...(folha && intervalo && !nomeOrigem ? { origem: folha, intervalo } : {}),
    linhas: linhas.map(campo),
    ...(colunas.length ? { colunas: colunas.map(campo) } : {}),
    valores: valores.map((v) => ({ ...v, coluna: base.c1 + v.coluna })),
    ...(filtros.length ? { filtros: filtros.map((f) => ({ ...f, coluna: base.c1 + f.coluna })) } : {}),
    ...(calculados.length ? { calculados } : {}),
    ...(ordem ? { ordem } : {}),
    ...(linhas.length > 1 ? { subtotais: !semSubtotal } : {}),
  };
  return { def, ...(nomeOrigem ? { nomeOrigem } : {}) };
}

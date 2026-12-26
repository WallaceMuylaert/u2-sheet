import { camposDaDefinicao, origemAtual, type DefinicaoDinamica, type Resumo } from "./dinamica";
import { chave, type Aba, type Planilha } from "./model";

/**
 * A tabela dinâmica do U2 também como tabela dinâmica do Excel (pivotCacheDefinition + pivotTableDefinition), para
 * quem abre no Excel ou no LibreOffice poder mexer nela. O cache vai com os registros e com `refreshOnLoad`: quem abre
 * já vê a tabela e ela se recalcula a partir dos dados. Só sai quando tudo da definição tem equivalente exato no Excel; o resto (filtros,
 * agrupar datas, campo calculado, valores distintos, ordem pelo valor) continua só como células, como antes.
 */
export interface DinamicaNativa {
  cache: string;
  /** pivotCacheRecords: o cache aponta para ele como rId1. */
  registros: string;
  tabela: string;
}

const SUBTOTAL: Partial<Record<Resumo, string>> = { soma: "sum", contagem: "count", media: "average", maximo: "max", minimo: "min" };
const NOME_RESUMO: Partial<Record<Resumo, string>> = { soma: "Soma", contagem: "Contagem", media: "Média", maximo: "Máx.", minimo: "Mín." };
const MOSTRAR = { total: "percentOfTotal", linha: "percentOfRow", coluna: "percentOfCol" } as const;

const X = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "");
const coluna = (c: number): string => {
  let s = "";
  for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
};
const num = (n: number): string => String(Number.isFinite(n) ? n : 0);

/** Por que esta definição não vira tabela dinâmica do Excel; null se vira. */
export function semEquivalenteNativo(def: DefinicaoDinamica): string | null {
  const c = camposDaDefinicao(def);
  if (c.filtros.some((f) => f.ocultos.length) || c.filtros.length) return "filtros";
  if ([...c.linhas, ...c.colunas].some((x) => x.agrupar)) return "datas agrupadas";
  if (def.calculados?.length) return "campo calculado";
  if (c.valores.some((v) => !SUBTOTAL[v.resumo])) return "valores distintos";
  if (def.ordem) return "ordem pelo valor";
  if (!c.linhas.length || !c.valores.length) return "sem linhas ou valores";
  return null;
}

/** O XML do cache e da tabela; null quando não há equivalente (a aba fica só com as células). */
export function dinamicaNativa(p: Planilha, destino: Aba, cacheId: number, n: number): DinamicaNativa | null {
  const def = destino.dinamica;
  if (!def || semEquivalenteNativo(def) || destino.linhas < 2 || destino.colunas < 1) return null;
  const origem = origemAtual(p, def);
  if (!origem) return null;
  const { aba, area } = origem;
  const c = camposDaDefinicao(origem.def);
  // nomes dos campos: o cabeçalho, sem repetir e sem vazio (o Excel renomearia e a tabela não bateria)
  const nomes: string[] = [];
  for (let col = area.c1; col <= area.c2; col++) {
    const cel = aba.celulas.get(chave(area.l1, col));
    const t = cel?.valor === null || cel?.valor === undefined ? "" : String(cel.valor).trim();
    if (!t || nomes.some((x) => x.toLowerCase() === t.toLowerCase())) return null;
    nomes.push(t);
  }
  const eixo = new Set([...c.linhas, ...c.colunas].map((x) => x.coluna - area.c1));
  const itens = new Map<number, Array<string | number | boolean | null>>();
  /** Chave do item: textos sem diferença de maiúsculas (o Excel e o U2 juntam "PS" e "ps"). */
  const chaveItem = (v: unknown): string => (v === null || v === "" ? "\u0000" : typeof v === "string" ? `s:${v.toLowerCase()}` : `${typeof v}:${String(v)}`);
  const posicao = new Map<number, Map<string, number>>();
  const campos = nomes.map((nome, i) => {
    let texto = false, numero = false, inteiro = true, vazio = false, logico = false;
    let min = Infinity, max = -Infinity;
    const vistos = new Map<string, string | number | boolean | null>();
    for (let l = area.l1 + 1; l <= area.l2; l++) {
      const v = aba.celulas.get(chave(l, area.c1 + i))?.valor ?? null;
      if (v === null || v === "") vazio = true;
      else if (typeof v === "number") {
        numero = true;
        if (!Number.isInteger(v)) inteiro = false;
        min = Math.min(min, v);
        max = Math.max(max, v);
      } else if (typeof v === "boolean") logico = true;
      else texto = true;
      if (eixo.has(i)) {
        const k = chaveItem(v);
        if (!vistos.has(k)) vistos.set(k, v === "" ? null : (v as string | number | boolean | null));
      }
    }
    const a: string[] = [];
    // containsSemiMixedTypes quer dizer "tem texto ou vazio": com vazio, fica ligado
    if (numero && !texto && !logico) a.push(...(vazio ? [] : ['containsSemiMixedTypes="0"']), 'containsString="0"');
    else if (numero || logico) a.push('containsMixedTypes="1"');
    if (numero) a.push('containsNumber="1"', ...(inteiro ? ['containsInteger="1"'] : []), `minValue="${num(min)}"`, `maxValue="${num(max)}"`);
    if (vazio) a.push('containsBlank="1"');
    if (!eixo.has(i)) return `<cacheField name="${X(nome)}" numFmtId="0"><sharedItems${a.length ? ` ${a.join(" ")}` : ""}/></cacheField>`;
    // na ordem do U2: números, textos (sem diferença de maiúsculas), verdadeiro/falso e o vazio no fim
    const peso = (v: unknown): number => (v === null ? 3 : typeof v === "number" ? 0 : typeof v === "string" ? 1 : 2);
    const lista = [...vistos.values()].sort((x, y) => peso(x) - peso(y) || (typeof x === "number" && typeof y === "number" ? x - y : String(x).localeCompare(String(y), "pt-BR", { sensitivity: "base" })));
    itens.set(i, lista);
    posicao.set(i, new Map(lista.map((v, k) => [chaveItem(v), k])));
    const xs = lista.map((v) => (v === null ? "<m/>" : typeof v === "number" ? `<n v="${num(v)}"/>` : typeof v === "boolean" ? `<b v="${v ? 1 : 0}"/>` : `<s v="${X(v)}"/>`)).join("");
    return `<cacheField name="${X(nome)}" numFmtId="0"><sharedItems${a.length ? ` ${a.join(" ")}` : ""} count="${lista.length}">${xs}</sharedItems></cacheField>`;
  });
  const fonte = def.tabela ? `<worksheetSource name="${X(def.tabela)}"/>` : `<worksheetSource ref="${coluna(area.c1)}${area.l1 + 1}:${coluna(area.c2)}${area.l2 + 1}" sheet="${X(aba.nome)}"/>`;
  // os registros vão junto: quem abre já vê a tabela montada (o LibreOffice precisa deles para pôr os valores nas colunas)
  const registros: string[] = [];
  for (let l = area.l1 + 1; l <= area.l2; l++) {
    let r = "<r>";
    nomes.forEach((_, i) => {
      const v = aba.celulas.get(chave(l, area.c1 + i))?.valor ?? null;
      const pos = posicao.get(i);
      if (pos) r += `<x v="${pos.get(chaveItem(v)) ?? 0}"/>`;
      else r += v === null || v === "" ? "<m/>" : typeof v === "number" ? `<n v="${num(v)}"/>` : typeof v === "boolean" ? `<b v="${v ? 1 : 0}"/>` : `<s v="${X(String(v))}"/>`;
    });
    registros.push(`${r}</r>`);
  }
  const dadosCache = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" count="${registros.length}">${registros.join("")}</pivotCacheRecords>`;
  const cache = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1" refreshOnLoad="1" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="${registros.length}"><cacheSource type="worksheet">${fonte}</cacheSource><cacheFields count="${campos.length}">${campos.join("")}</cacheFields></pivotCacheDefinition>`;

  const linhas = c.linhas.map((x) => x.coluna - area.c1);
  const colunas = c.colunas.map((x) => x.coluna - area.c1);
  const valores = c.valores.map((v) => ({ ...v, i: v.coluna - area.c1 }));
  const subtotais = def.subtotais !== false;
  const pivotFields = nomes.map((_, i) => {
    const papel = linhas.includes(i) ? ' axis="axisRow"' : colunas.includes(i) ? ' axis="axisCol"' : "";
    const dado = valores.some((v) => v.i === i) ? ' dataField="1"' : "";
    const lista = itens.get(i);
    if (!papel || !lista) return `<pivotField${dado} compact="0" outline="0" showAll="0"/>`;
    // sem subtotais (opção do U2): os campos das linhas vão sem o item de subtotal
    const sub = subtotais || !linhas.includes(i);
    return `<pivotField${papel}${dado} compact="0" outline="0" showAll="0"${sub ? "" : ' defaultSubtotal="0"'}><items count="${lista.length + (sub ? 1 : 0)}">${lista.map((_, k) => `<item x="${k}"/>`).join("")}${sub ? '<item t="default"/>' : ""}</items></pivotField>`;
  });
  const usados = new Set(nomes.map((x) => x.toLowerCase()));
  const dataFields = valores.map((v) => {
    let nome = `${NOME_RESUMO[v.resumo]} de ${nomes[v.i]}`;
    while (usados.has(nome.toLowerCase())) nome += " ";
    usados.add(nome.toLowerCase());
    const mostrar = v.mostrar ? ` showDataAs="${MOSTRAR[v.mostrar]}" baseField="0" baseItem="0" numFmtId="10"` : "";
    return `<dataField name="${X(nome)}" fld="${v.i}" subtotal="${SUBTOTAL[v.resumo]}"${mostrar}/>`;
  });
  const camposColuna = [...colunas, ...(valores.length > 1 ? [-2] : [])];
  const cabecalhos = colunas.length ? (valores.length > 1 ? 2 : 1) + 1 : 1;
  const ref = `A1:${coluna(destino.colunas - 1)}${destino.linhas}`;
  const tabela = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="Tabela dinâmica${n}" cacheId="${cacheId}" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Valores" updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="6" indent="0" compact="0" compactData="0" outline="0" outlineData="0" gridDropZones="1" multipleFieldFilters="0" dataOnRows="0">`
    + `<location ref="${ref}" firstHeaderRow="1" firstDataRow="${cabecalhos}" firstDataCol="${linhas.length}"/>`
    + `<pivotFields count="${nomes.length}">${pivotFields.join("")}</pivotFields>`
    + `<rowFields count="${linhas.length}">${linhas.map((i) => `<field x="${i}"/>`).join("")}</rowFields>`
    + (camposColuna.length ? `<colFields count="${camposColuna.length}">${camposColuna.map((i) => `<field x="${i}"/>`).join("")}</colFields>` : "")
    // só os valores nas colunas: uma coluna por valor (como o Excel grava)
    + (!colunas.length && valores.length > 1 ? `<colItems count="${valores.length}">${valores.map((_, k) => (k ? `<i i="${k}"><x v="${k}"/></i>` : "<i><x/></i>")).join("")}</colItems>` : "")
    + `<dataFields count="${dataFields.length}">${dataFields.join("")}</dataFields>`
    + `<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>`;
  return { cache, registros: dadosCache, tabela };
}

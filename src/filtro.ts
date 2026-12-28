import { dataDeSerial } from "./datas";
import { chave, type Aba, type Celula, type Filtro, type Intervalo } from "./model";
import { attr, els, primeiro } from "./xml";

/** Filtro de linhas, como o do Excel: esconde as linhas cujo texto não está marcado. */

export const textoDoFiltro = (aba: Aba, l: number, c: number): string => aba.celulas.get(chave(l, c))?.texto ?? "";

/** Valores distintos de uma coluna do filtro, na ordem de exibição (números, textos, vazio por último). */
export function valoresDaColuna(aba: Aba, f: Filtro, c: number): string[] {
  const vistos = new Map<string, unknown>();
  const testes = preparar(aba, f, c);
  for (let l = f.intervalo.l1 + 1; l <= f.intervalo.l2; l++) {
    // só o que as OUTRAS colunas deixam passar, como no Excel
    if (!passa(l, testes)) continue;
    const t = textoDoFiltro(aba, l, c);
    if (!vistos.has(t)) vistos.set(t, aba.celulas.get(chave(l, c))?.valor ?? null);
  }
  return [...vistos.keys()].sort((a, b) => {
    if (a === "" || b === "") return a === "" ? 1 : -1;
    const x = vistos.get(a);
    const y = vistos.get(b);
    if (typeof x === "number" && typeof y === "number") return x - y;
    return a.localeCompare(b, undefined, { numeric: true });
  });
}

/** Valores que o filtro da coluna deixa passar; null se ela não está filtrada. */
export function valoresMarcados(aba: Aba, f: Filtro, c: number): Set<string> | null {
  const lista = f.colunas.get(c);
  const xml = f.condicoes?.get(c);
  if (lista || xml === undefined) return lista ?? null;
  const testes = preparar(aba, { ...f, colunas: new Map(), condicoes: new Map([[c, xml]]) });
  const r = new Set<string>();
  for (let l = f.intervalo.l1 + 1; l <= f.intervalo.l2; l++) if (passa(l, testes)) r.add(textoDoFiltro(aba, l, c));
  return r;
}

type Teste = (l: number) => boolean;

const passa = (l: number, testes: Teste[]): boolean => testes.every((t) => t(l));

/** Um teste por coluna filtrada. `ignorar` deixa uma coluna de fora. */
function preparar(aba: Aba, f: Filtro, ignorar = -1): Teste[] {
  const testes: Teste[] = [];
  for (const [c, visiveis] of f.colunas) if (c !== ignorar) testes.push((l) => visiveis.has(textoDoFiltro(aba, l, c)));
  for (const [c, xml] of f.condicoes ?? []) {
    if (c === ignorar) continue;
    const t = lerCondicao(xml);
    // por cor ou ícone, ou condição que depende do dia de hoje e veio sem os limites: a linha fica como está
    testes.push(t ? (l) => t(aba.celulas.get(chave(l, c))) : (l) => !aba.ocultaLinhas.has(l));
  }
  return testes;
}

const ligado = (v: string | null, padrao: boolean): boolean => (v === null ? padrao : v === "1" || v === "true");

/** Texto do Excel com curingas (`*`, `?`, `~*`) para expressão regular. */
function curinga(padrao: string): RegExp {
  let r = "";
  for (let i = 0; i < padrao.length; i++) {
    const x = padrao[i]!;
    if (x === "~" && /[*?~]/.test(padrao[i + 1] ?? "")) r += `\\${padrao[++i]}`;
    else r += x === "*" ? "[\\s\\S]*" : x === "?" ? "[\\s\\S]" : x.replace(/[.+^${}()|[\]\\]/g, "\\$&");
  }
  return new RegExp(`^${r}$`, "i");
}

const numeroDe = (cel: Celula | undefined): number | null => (cel && !cel.erro && typeof cel.valor === "number" ? cel.valor : null);

function umaCondicao(operador: string, val: string): (cel: Celula | undefined) => boolean {
  const n = val.trim() === "" ? NaN : Number(val);
  const vazia = (cel: Celula | undefined): boolean => !cel || cel.valor === null || cel.valor === "";
  if (operador === "equal" || operador === "notEqual") {
    const re = curinga(val);
    // "diferente de espaço" é como o Excel grava "não vazias"
    const igual = val.trim() === "" ? vazia : (cel: Celula | undefined): boolean => (Number.isNaN(n) || numeroDe(cel) === null ? re.test(cel?.texto ?? "") : numeroDe(cel) === n);
    return operador === "equal" ? igual : (cel) => !igual(cel);
  }
  const compara = (d: number): boolean => (operador === "greaterThan" ? d > 0 : operador === "greaterThanOrEqual" ? d >= 0 : operador === "lessThan" ? d < 0 : d <= 0);
  return (cel) => {
    if (vazia(cel)) return false;
    const x = numeroDe(cel);
    if (!Number.isNaN(n)) return x !== null && compara(x - n);
    return x === null && compara(cel!.texto.localeCompare(val, "pt-BR", { sensitivity: "base" }));
  };
}

/** Condições que a tela oferece no filtro de uma coluna. */
export type OperadorFiltro = "igual" | "diferente" | "maior" | "maiorIgual" | "menor" | "menorIgual" | "comeca" | "termina" | "contem" | "naoContem" | "acimaMedia" | "abaixoMedia";

/**
 * Monta o XML da condição como o Excel grava (`customFilters` ou `dynamicFilter`). `valor` vem como a pessoa digitou:
 * "2,5" vira 2.5 quando a coluna é numérica. Média: calculada aqui com os números da coluna (o Excel guarda o valor).
 */
export function xmlCondicao(aba: Aba, f: Filtro, c: number, op: OperadorFiltro, valor: string, comoNumero?: number | null): string | null {
  const X = (t: string): string => t.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  if (op === "acimaMedia" || op === "abaixoMedia") {
    const nums: number[] = [];
    for (let l = f.intervalo.l1 + 1; l <= f.intervalo.l2; l++) {
      const x = numeroDe(aba.celulas.get(chave(l, c)));
      if (x !== null) nums.push(x);
    }
    if (!nums.length) return null;
    const media = nums.reduce((a, b) => a + b, 0) / nums.length;
    return `<dynamicFilter type="${op === "acimaMedia" ? "aboveAverage" : "belowAverage"}" val="${media}"/>`;
  }
  const t = valor.trim();
  if (!t && op !== "igual" && op !== "diferente") return null;
  // número, data, % e milhar já convertidos por quem chama (conforme a região); sem isso, só número simples
  const numero = comoNumero != null && Number.isFinite(comoNumero) ? String(comoNumero) : /^-?\d+([.,]\d+)?$/.test(t) ? t.replace(",", ".") : null;
  const literal = t.replace(/[~*?]/g, "~$&");
  const [operador, val] =
    op === "comeca" ? ["equal", `${literal}*`] :
    op === "termina" ? ["equal", `*${literal}`] :
    op === "contem" ? ["equal", `*${literal}*`] :
    op === "naoContem" ? ["notEqual", `*${literal}*`] :
    op === "igual" ? ["equal", numero ?? t] :
    op === "diferente" ? ["notEqual", numero ?? t] :
    [{ maior: "greaterThan", maiorIgual: "greaterThanOrEqual", menor: "lessThan", menorIgual: "lessThanOrEqual" }[op], numero ?? t];
  return `<customFilters><customFilter${operador === "equal" ? "" : ` operator="${operador}"`} val="${X(val)}"/></customFilters>`;
}

/** Transforma a condição do arquivo num teste; null se ela não pode ser refeita aqui. */
export function lerCondicao(xml: string): ((cel: Celula | undefined) => boolean) | null {
  const custom = primeiro(xml, "customFilters");
  if (custom) {
    const testes = els(custom.miolo, "customFilter").map((x) => umaCondicao(attr(x, "operator") ?? "equal", attr(x, "val") ?? ""));
    if (!testes.length) return null;
    return ligado(attr(custom, "and"), false) ? (cel) => testes.every((t) => t(cel)) : (cel) => testes.some((t) => t(cel));
  }
  const top = primeiro(xml, "top10");
  if (top) {
    const limite = attr(top, "filterVal");
    if (limite === null) return null;
    return umaCondicao(ligado(attr(top, "top"), true) ? "greaterThanOrEqual" : "lessThanOrEqual", limite);
  }
  const din = primeiro(xml, "dynamicFilter");
  if (din) {
    const [tipo, val, max] = [attr(din, "type"), attr(din, "val"), attr(din, "maxVal")];
    if (val === null) return null;
    if (tipo === "aboveAverage") return umaCondicao("greaterThan", val);
    if (tipo === "belowAverage") return umaCondicao("lessThan", val);
    if (max === null) return null;
    const [de, ate] = [umaCondicao("greaterThanOrEqual", val), umaCondicao("lessThan", max)];
    return (cel) => de(cel) && ate(cel);
  }
  const lista = primeiro(xml, "filters");
  if (lista) {
    const marcados = new Set(els(lista.miolo, "filter").map((x) => attr(x, "val") ?? ""));
    if (ligado(attr(lista, "blank"), false)) marcados.add("");
    const campos = ["year", "month", "day", "hour", "minute", "second"] as const;
    const datas = els(lista.miolo, "dateGroupItem").map((d) => campos.map((k) => attr(d, k)).map((v) => (v === null ? null : Number(v))));
    return (cel) => {
      if (marcados.has(cel?.texto ?? "")) return true;
      const x = numeroDe(cel);
      if (x === null) return false;
      const dia = dataDeSerial(x);
      const seg = Math.round((x - Math.floor(x)) * 86400);
      const partes = [dia.getUTCFullYear(), dia.getUTCMonth() + 1, dia.getUTCDate(), Math.floor(seg / 3600), Math.floor(seg / 60) % 60, seg % 60];
      return datas.some((d) => d.every((v, i) => v === null || v === partes[i]));
    };
  }
  return null;
}

/** Lê os `filterColumn` de um `autoFilter` (da aba ou de uma tabela). `c1` é a primeira coluna do intervalo. */
export function lerColunasDoFiltro(xml: string, c1: number, avisar: (o: string) => void): Pick<Filtro, "colunas" | "condicoes"> {
  const colunas = new Map<number, Set<string>>();
  const condicoes = new Map<number, string>();
  for (const fc of els(xml, "filterColumn")) {
    const c = c1 + Number(attr(fc, "colId") ?? 0);
    const lista = primeiro(fc.miolo, "filters");
    if (lista && !primeiro(lista.miolo, "dateGroupItem")) {
      const marcados = new Set(els(lista.miolo, "filter").map((f) => attr(f, "val") ?? ""));
      if (ligado(attr(lista, "blank"), false)) marcados.add("");
      colunas.set(c, marcados);
    } else if (lista || /^\s*<(customFilters|top10|dynamicFilter|colorFilter|iconFilter)[\s>/]/.test(fc.miolo)) condicoes.set(c, fc.miolo.trim());
    // o que vier de novo: as linhas seguem ocultas como vieram, mas a regra não é gravada
    else if (fc.miolo.trim()) avisar("um tipo de filtro que o U2 não conhece");
  }
  return { colunas, ...(condicoes.size ? { condicoes } : {}) };
}

/** `filterColumn` de cada coluna filtrada, na ordem. */
export function xmlColunasDoFiltro(f: Filtro, c1: number): string {
  const X = (t: string): string => t.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  const partes: Array<[number, string]> = [...f.colunas].map(([c, marcados]) => [c, `<filters${marcados.has("") ? ' blank="1"' : ""}>${[...marcados].filter((t) => t !== "").map((t) => `<filter val="${X(t)}"/>`).join("")}</filters>`]);
  for (const [c, xml] of f.condicoes ?? []) if (!f.colunas.has(c)) partes.push([c, xml]);
  return partes.sort((a, b) => a[0] - b[0]).map(([c, xml]) => `<filterColumn colId="${c - c1}">${xml}</filterColumn>`).join("");
}

/** Esconde e mostra as linhas do intervalo conforme o filtro. */
export function aplicarFiltro(aba: Aba, f: Filtro): void {
  const testes = preparar(aba, f);
  for (let l = f.intervalo.l1 + 1; l <= f.intervalo.l2; l++) {
    if (passa(l, testes)) aba.ocultaLinhas.delete(l);
    else aba.ocultaLinhas.add(l);
  }
}

export function mostrarTudo(aba: Aba, f: Filtro): void {
  for (let l = f.intervalo.l1 + 1; l <= f.intervalo.l2; l++) aba.ocultaLinhas.delete(l);
}

export function deslocarFiltro(f: Filtro, eixo: "l" | "c", em: number, n: number, modo: "inserir" | "excluir"): Filtro | undefined {
  const i = f.intervalo;
  const [ini, fim] = eixo === "l" ? [i.l1, i.l2] : [i.c1, i.c2];
  const ni = modo === "inserir" ? (ini >= em ? ini + n : ini) : ini < em ? ini : ini >= em + n ? ini - n : em;
  const nf = modo === "inserir" ? (fim >= em ? fim + n : fim) : fim < em ? fim : fim >= em + n ? fim - n : em - 1;
  // excluiu o cabeçalho ou a tabela toda: o filtro deixa de existir
  if (nf < ni || (eixo === "l" && modo === "excluir" && i.l1 >= em && i.l1 < em + n)) return undefined;
  const intervalo: Intervalo = eixo === "l" ? { ...i, l1: ni, l2: nf } : { ...i, c1: ni, c2: nf };
  const mover = <T,>(m: Map<number, T>): Map<number, T> => {
    const r = new Map<number, T>();
    for (const [c, v] of m) {
      if (eixo === "l") r.set(c, v);
      else if (modo === "inserir") r.set(c >= em ? c + n : c, v);
      else if (c < em || c >= em + n) r.set(c < em ? c : c - n, v);
    }
    return r;
  };
  return { ...f, intervalo, colunas: mover(f.colunas), ...(f.condicoes ? { condicoes: mover(f.condicoes) } : {}) };
}

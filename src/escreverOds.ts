import { strToU8, zipSync } from "fflate";
import { dataDeSerial } from "./datas";
import { analisar, type Nodo } from "./formulas";
import { chave, type Aba, type Borda, type Celula, type Estilo, type EstiloCondicional, type Grafico, type Intervalo, type Planilha, type RegraCondicional, type SerieGrafico, type TipoTendencia, type Validacao } from "./model";
import { aceitaRotulos, aceitaTabela, aceitaTendencia, aceitaTitulos, noSegundoEixo } from "./recursosDoGrafico";
import { posicaoAbsoluta } from "./grafico";
import { formatoEhData } from "./numfmt";
import { indiceParaColuna } from "./xlsx";

/**
 * Gravação em .ods (OpenDocument Planilha, do LibreOffice): valores, fórmulas, estilos, formatos comuns de número e data,
 * mesclagens, larguras, alturas, linhas e colunas ocultas, notas, links, imagens, filtros e tabelas (como intervalos
 * de banco de dados), validação de dados e formatação condicional por valor e por fórmula. Gráficos ficam de fora.
 */

const X = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const CM = (px: number): string => `${(px / (96 / 2.54)).toFixed(3)}cm`;

const NS = [
  'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"',
  'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"',
  'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"',
  'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"',
  'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"',
  'xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0"',
  'xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"',
  'xmlns:dc="http://purl.org/dc/elements/1.1/"',
  'xmlns:xlink="http://www.w3.org/1999/xlink"',
  'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"',
  'xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"',
  'xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"',
  'office:version="1.2"',
].join(" ");

// ------------------------------------------------------------------ fórmulas

const nomeAba = (aba: string | null): string => (aba === null ? "" : /^[A-Za-z_][\w]*$/.test(aba) ? aba : `'${aba.replace(/'/g, "''")}'`);
const ponto = (p: { l: number; c: number; absL: boolean; absC: boolean }): string => `${p.absC ? "$" : ""}${indiceParaColuna(p.c)}${p.absL ? "$" : ""}${p.l + 1}`;

function nodoOds(n: Nodo): string {
  switch (n.t) {
    case "num": return String(n.v);
    case "str": return `"${n.v.replace(/"/g, '""')}"`;
    case "bool": return n.v ? "TRUE()" : "FALSE()";
    case "err": return n.v;
    case "vazio": return "";
    // o OpenFormula não tem LET nem LAMBDA: vai só o resultado
    case "chamar": case "valor": throw new Error("sem equivalente no OpenFormula");
    case "nome":
      if (n.local || n.eta) throw new Error("variável de LET ou LAMBDA");
      return n.nome;
    case "tabelaRef": throw new Error("referência de tabela");
    case "matriz": return `{${n.v.map((l) => l.map((x) => (typeof x === "object" ? x.erro : typeof x === "string" ? `"${x}"` : String(x))).join(";")).join("|")}}`;
    case "ref": return `[${nomeAba(n.aba)}.${ponto(n.p)}]`;
    case "range": return `[${nomeAba(n.aba)}.${ponto(n.a)}:${nomeAba(n.aba) ? nomeAba(n.aba) : ""}.${ponto(n.b)}]`;
    case "un": return `${n.op}${embrulhar(n.x)}`;
    case "pct": return `${embrulhar(n.x)}%`;
    case "fn": {
      if (SEM_EQUIVALENTE_ODS.has(n.nome)) throw new Error("sem equivalente no OpenFormula");
      // conferido no LibreOffice: as do Excel 2010 em diante levam COM.MICROSOFT.; algumas têm outro nome no ODF
      const nome = NOMES_ODS[n.nome] ?? (COM_MICROSOFT.has(n.nome) ? `COM.MICROSOFT.${n.nome}` : n.nome);
      return `${nome}(${n.args.map(nodoOds).join(";")})`;
    }
    case "bin": return `${embrulhar(n.a)}${n.op}${embrulhar(n.b)}`;
  }
}
/**
 * Nomes das funções no .ods, conferidos abrindo no LibreOffice 25.8: sem o prefixo, estas dão #NOME?.
 * As de NOMES_ODS têm nome próprio no ODF; as de SEM_EQUIVALENTE_ODS vão só com o valor.
 */
export const COM_MICROSOFT = new Set(["STDEV.S", "STDEV.P", "VAR.S", "VAR.P", "IFS", "XLOOKUP", "PERCENTILE.INC", "PERCENTILE.EXC", "QUARTILE.INC", "QUARTILE.EXC", "RANK.EQ", "RANK.AVG", "MODE.SNGL", "COVARIANCE.P", "COVARIANCE.S", "FORECAST.ETS", "FORECAST.ETS.CONFINT", "FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT", "FORECAST.LINEAR", "XMATCH", "LET", "EXPAND", "WRAPROWS", "WRAPCOLS", "RANDARRAY", "HSTACK", "VSTACK", "TOCOL", "TOROW", "TAKE", "DROP", "CHOOSECOLS", "CHOOSEROWS", "SORTBY", "TEXTSPLIT", "SEQUENCE", "UNIQUE", "SORT", "FILTER", "CONCAT", "TEXTJOIN", "MAXIFS", "MINIFS", "SWITCH", "TEXTBEFORE", "TEXTAFTER", "CEILING.MATH", "CEILING.PRECISE", "ISO.CEILING", "FLOOR.MATH", "FLOOR.PRECISE", "GAMMALN.PRECISE", "ERF.PRECISE", "ERFC.PRECISE", "ENCODEURL", "NETWORKDAYS.INTL", "WORKDAY.INTL", "NORM.DIST", "NORM.S.DIST", "NORM.INV", "NORM.S.INV", "LOGNORM.DIST", "LOGNORM.INV", "EXPON.DIST", "POISSON.DIST", "BINOM.DIST", "BINOM.INV", "NEGBINOM.DIST", "HYPGEOM.DIST", "GAMMA.DIST", "GAMMA.INV", "BETA.DIST", "BETA.INV", "CHISQ.DIST", "CHISQ.DIST.RT", "CHISQ.INV", "CHISQ.INV.RT", "CHISQ.TEST", "T.DIST", "T.DIST.2T", "T.DIST.RT", "T.INV", "T.INV.2T", "T.TEST", "F.DIST", "F.DIST.RT", "F.INV", "F.INV.RT", "F.TEST", "Z.TEST", "WEIBULL.DIST", "CONFIDENCE.NORM", "CONFIDENCE.T", "PERCENTRANK.INC", "PERCENTRANK.EXC", "MODE.MULT", "BAHTTEXT", "AGGREGATE", "FILTERXML"]);
export const NOMES_ODS: Record<string, string> = { NORMSDIST: "LEGACY.NORMSDIST", NORMSINV: "LEGACY.NORMSINV", CHIDIST: "LEGACY.CHIDIST", CHIINV: "LEGACY.CHIINV", CHITEST: "LEGACY.CHITEST", "SKEW.P": "SKEWP", FORMULATEXT: "FORMULA", DBCS: "JIS", USDOLLAR: "DOLLAR" };
const SEM_EQUIVALENTE_ODS = new Set(["GETPIVOTDATA", "LET", "LAMBDA", "ANCHORARRAY", "SINGLE", "ISOMITTED", "MAP", "REDUCE", "SCAN", "BYROW", "BYCOL", "MAKEARRAY", "GROUPBY", "PIVOTBY", "VALUETOTEXT", "ARRAYTOTEXT", "REGEXTEST", "REGEXEXTRACT", "REGEXREPLACE", "PHONETIC", "TRIMRANGE", "PERCENTOF", "ECMA.CEILING"]);

/** Operações dentro de operações vão entre parênteses: não muda o resultado e dispensa a tabela de precedência. */
const embrulhar = (n: Nodo): string => (n.t === "bin" ? `(${nodoOds(n)})` : nodoOds(n));

/** Fórmula do Excel (como guardada, sem "=") para o OpenFormula do .ods; null se não der para converter. */
export function formulaParaOds(formula: string): string | null {
  try {
    return `of:=${nodoOds(analisar(formula))}`;
  } catch {
    return null;
  }
}

// ------------------------------------------------------------------ formatos

/** Estilo de dados (number:*-style) para um código de formato; null = "Geral". */
function estiloDeDados(nome: string, fmt: string): string | null {
  // [h] (horas corridas) fica; cor, idioma e moeda entre colchetes saem
  const f = fmt.split(";")[0]!.replace(/\[(?![hms]+\])[^\]]*\]/gi, "");
  if (fmt === "General" || !f) return null;
  if (formatoEhData(fmt)) {
    const partes: string[] = [];
    const tokens = [...f.matchAll(/(\[h+\]|\[m+\]|\[s+\]|yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|AM\/PM|"[^"]*"|.)/gi)].map((m) => m[0]);
    let corridas = false;
    for (const [i, t0] of tokens.entries()) {
      const corrida = /^\[/.test(t0);
      const t = t0.replace(/[[\]]/g, "");
      const curto = t.length === 1;
      // m/mm é minuto quando vem depois de hora ou antes de segundo (como no Excel)
      const antes = tokens.slice(0, i).filter((x) => /[a-z]/i.test(x) && !/^"/.test(x)).at(-1) ?? "";
      const depois = tokens.slice(i + 1).find((x) => /[a-z]/i.test(x) && !/^"/.test(x)) ?? "";
      const minutos = /^m{1,2}$/i.test(t) && (/h/i.test(antes) || /^\[?s/i.test(depois) || corrida);
      if (corrida) corridas = true;
      if (corrida && /^h/i.test(t)) {
        partes.push(`<number:hours${curto ? "" : ' number:style="long"'}/>`);
        continue;
      }
      if (/^y/i.test(t)) partes.push(`<number:year${t.length > 2 ? ' number:style="long"' : ""}/>`);
      else if (/^d{3,4}$/i.test(t)) partes.push(`<number:day-of-week${t.length > 3 ? ' number:style="long"' : ""}/>`);
      else if (/^d/i.test(t)) partes.push(`<number:day${curto ? "" : ' number:style="long"'}/>`);
      else if (/^m{3,4}$/i.test(t)) partes.push(`<number:month number:textual="true"${t.length > 3 ? ' number:style="long"' : ""}/>`);
      else if (/^m/i.test(t)) partes.push(minutos ? `<number:minutes${curto ? "" : ' number:style="long"'}/>` : `<number:month${curto ? "" : ' number:style="long"'}/>`);
      else if (/^h/i.test(t)) partes.push(`<number:hours${curto ? "" : ' number:style="long"'}/>`);
      else if (/^s/i.test(t)) partes.push(`<number:seconds${curto ? "" : ' number:style="long"'}/>`);
      else if (/^am\/pm$/i.test(t)) partes.push("<number:am-pm/>");
      else partes.push(`<number:text>${X(t.replace(/^"|"$/g, "").replace(/\\/g, ""))}</number:text>`);
    }
    // só hora (ou horas corridas): estilo de tempo, que é o que o LibreOffice usa para durações
    const soHora = !tokens.some((x) => /^(y+|d+|m{3,})$/i.test(x)) && tokens.some((x) => /^\[?h/i.test(x));
    if (soHora) return `<number:time-style style:name="${nome}"${corridas ? ' number:truncate-on-overflow="false"' : ""}>${partes.join("")}</number:time-style>`;
    return `<number:date-style style:name="${nome}">${partes.join("")}</number:date-style>`;
  }
  const casas = /0\.(0+)/.exec(f)?.[1]?.length ?? 0;
  const grupo = /#,##0|0,000/.test(f);
  const num = `<number:number number:decimal-places="${casas}" number:min-decimal-places="${casas}" number:min-integer-digits="1"${grupo ? ' number:grouping="true"' : ""}/>`;
  if (f.includes("%")) return `<number:percentage-style style:name="${nome}">${num}<number:text>%</number:text></number:percentage-style>`;
  // moeda só com símbolo de verdade ([$R$-416], "R$", €, $...); outro texto entre aspas ("kg") é texto antes ou depois
  const bruto = fmt.split(";")[0]!;
  const simbolo = /\[\$([^\]-]*)/.exec(bruto)?.[1] ?? /"(R\$|US\$|€|£|¥|\$)\s*"/.exec(bruto)?.[1] ?? (/(?:^|[^"])([$€£¥])/.exec(bruto.replace(/"[^"]*"/g, ""))?.[1] ?? null);
  const textos = (pedaco: string): string => [...pedaco.matchAll(/"([^"]*)"|\\(.)|([^0#,.?%"\\])/g)].map((m) => m[1] ?? m[2] ?? m[3] ?? "").join("");
  const corte = f.search(/[0#?]/);
  const fim = Math.max(f.lastIndexOf("0"), f.lastIndexOf("#"));
  const antesNum = corte > 0 ? textos(f.slice(0, corte)) : "";
  const depoisNum = fim >= 0 ? textos(f.slice(fim + 1)) : "";
  const t = (x: string): string => (x ? `<number:text>${X(x)}</number:text>` : "");
  if (simbolo) {
    const resto = (x: string): string => x.replace(simbolo, "").trim();
    return `<number:currency-style style:name="${nome}"><number:currency-symbol>${X(simbolo)}</number:currency-symbol>${t(resto(antesNum) ? ` ${resto(antesNum)}` : " ")}${num}${t(resto(depoisNum))}</number:currency-style>`;
  }
  if (/[0#]/.test(f)) return `<number:number-style style:name="${nome}">${t(antesNum)}${num}${t(depoisNum)}</number:number-style>`;
  return null;
}

const borda = (b: Borda | undefined): string | null => {
  if (!b) return null;
  const larg = /thick/.test(b.estilo) ? "2.5pt" : /medium/.test(b.estilo) ? "1.5pt" : "0.75pt";
  const tipo = /double/.test(b.estilo) ? "double" : /dash|dot/.test(b.estilo) ? "dashed" : "solid";
  return `${larg} ${tipo} ${b.cor}`;
};

function estiloDeCelula(nome: string, e: Estilo, dados: string | null): string {
  const texto = [`fo:font-size="${e.tamanho}pt"`, `style:font-name="${X(e.fonte)}"`];
  if (e.negrito) texto.push('fo:font-weight="bold"');
  if (e.italico) texto.push('fo:font-style="italic"');
  if (e.sublinhado) texto.push(`style:text-underline-style="solid"${e.sublinhadoDuplo ? ' style:text-underline-type="double"' : ""} style:text-underline-width="auto" style:text-underline-color="font-color"`);
  if (e.posicao) texto.push(`style:text-position="${e.posicao === "sobrescrito" ? "super" : "sub"} 58%"`);
  if (e.tachado) texto.push('style:text-line-through-style="solid"');
  if (!e.corAutomatica) texto.push(`fo:color="${e.cor}"`);
  const cel: string[] = [];
  if (e.fundo) cel.push(`fo:background-color="${e.fundo}"`);
  for (const [lado, nomeLado] of [["esq", "left"], ["dir", "right"], ["cima", "top"], ["baixo", "bottom"]] as const) {
    const b = borda(e.bordas[lado]);
    if (b) cel.push(`fo:border-${nomeLado}="${b}"`);
  }
  if (e.quebra) cel.push('fo:wrap-option="wrap"');
  cel.push(`style:vertical-align="${e.alinhamentoV === "center" ? "middle" : e.alinhamentoV}"`);
  if (e.rotacao && e.rotacao !== 255) cel.push(`style:rotation-angle="${(e.rotacao + 360) % 360}"`);
  const par = e.alinhamentoH === "general" ? "" : `<style:paragraph-properties fo:text-align="${e.alinhamentoH === "left" ? "start" : e.alinhamentoH === "right" ? "end" : e.alinhamentoH === "fill" ? "start" : e.alinhamentoH}"${e.recuo ? ` fo:margin-left="${(e.recuo * 0.25).toFixed(2)}cm"` : ""}/>`;
  return `<style:style style:name="${nome}" style:family="table-cell" style:parent-style-name="Default"${dados ? ` style:data-style-name="${dados}"` : ""}><style:table-cell-properties ${cel.join(" ")}/>${par}<style:text-properties ${texto.join(" ")}/></style:style>`;
}

// ------------------------------------------------------------------ células

const ISO = (serial: number): string => {
  const d = dataDeSerial(serial);
  const seg = Math.round((serial - Math.floor(serial)) * 86400);
  const p = (n: number, t = 2): string => String(n).padStart(t, "0");
  return `${p(d.getUTCFullYear(), 4)}-${p(d.getUTCMonth() + 1)}-${p(d.getUTCDate())}${seg ? `T${p(Math.floor(seg / 3600))}:${p(Math.floor(seg / 60) % 60)}:${p(seg % 60)}` : ""}`;
};

function xmlCelula(p: Planilha, aba: Aba, l: number, c: number, cel: Celula | undefined, estiloNome: (i: number) => string, span: string, validacao?: string): string {
  const val = validacao ? ` table:content-validation-name="${validacao}"` : "";
  span = span + val;
  const nota = aba.comentarios?.get(chave(l, c));
  const anotacao = nota ? `<office:annotation><dc:creator>${X(nota.autor)}</dc:creator>${nota.texto.split("\n").map((t) => `<text:p>${X(t)}</text:p>`).join("")}</office:annotation>` : "";
  const st = cel && cel.estilo ? ` table:style-name="${estiloNome(cel.estilo)}"` : "";
  if (!cel || (cel.valor === null && cel.formula === undefined)) return `<table:table-cell${st}${span}>${anotacao}</table:table-cell>`;
  const f = cel.formula !== undefined ? formulaParaOds(cel.formula) : null;
  const at: string[] = [];
  if (f) at.push(`table:formula="${X(f)}"`);
  // fórmula de matriz (Ctrl+Shift+Enter ou derramada): o .ods guarda o tamanho na origem
  const mz = cel.matriz ?? cel.derrame;
  if (f && mz) at.push(`table:number-matrix-columns-spanned="${mz.cols}" table:number-matrix-rows-spanned="${mz.filas}"`);
  const fmt = p.estilos[cel.estilo]?.formato ?? "General";
  const v = cel.valor;
  if (cel.erro) at.push('office:value-type="string" office:string-value=""');
  else if (typeof v === "number") {
    if (formatoEhData(fmt)) at.push(`office:value-type="date" office:date-value="${ISO(v)}"`);
    else if (fmt.includes("%")) at.push(`office:value-type="percentage" office:value="${v}"`);
    else at.push(`office:value-type="float" office:value="${v}"`);
  } else if (typeof v === "boolean") at.push(`office:value-type="boolean" office:boolean-value="${v}"`);
  else at.push('office:value-type="string"');
  // link: o texto da célula vira o link (site, e-mail ou lugar da planilha)
  const link = aba.links?.get(chave(l, c));
  const alvo = link ? (link.url ?? (link.local ? `#${link.local.replace(/!/, ".")}` : null)) : null;
  const texto = cel.texto.split("\n").map((t) => `<text:p>${alvo ? `<text:a xlink:type="simple" xlink:href="${X(alvo)}">${X(t)}</text:a>` : X(t)}</text:p>`).join("");
  return `<table:table-cell${st} ${at.join(" ")}${span}>${anotacao}${texto}</table:table-cell>`;
}

// ------------------------------------------------------------------ validação, condicional, imagens e filtros

/** Uma expressão do Excel no OpenFormula, sem o "of:=" (para condições). */
const expressao = (f: string): string | null => formulaParaOds(f.replace(/^=/, ""))?.slice(4) ?? null;

const OPS: Record<string, string> = { equal: "=", notEqual: "!=", greaterThan: ">", lessThan: "<", greaterThanOrEqual: ">=", lessThanOrEqual: "<=" };

/** A condição de uma validação no formato do ODF (table:condition); null se não der para escrever. */
export function condicaoDeValidacao(v: Validacao): string | null {
  const f1 = v.formula1 !== undefined ? expressao(v.formula1) : null;
  const f2 = v.formula2 !== undefined ? expressao(v.formula2) : null;
  if (v.tipo === "list") {
    if (!v.formula1) return null;
    // lista digitada ("a,b,c") ou intervalo
    const m = /^"(.*)"$/s.exec(v.formula1);
    if (m) return `of:cell-content-is-in-list(${m[1]!.split(",").map((x) => `"${x.trim().replace(/"/g, '""')}"`).join(";")})`;
    return f1 ? `of:cell-content-is-in-list(${f1})` : null;
  }
  if (v.tipo === "custom") return f1 ? `of:is-true-formula(${f1})` : null;
  if (v.tipo === "any") return null;
  const op = v.operador ?? "between";
  const comparar = (sujeito: string, entre: string): string | null => {
    if (op === "between" || op === "notBetween") return f1 && f2 ? `${entre}${op === "notBetween" ? "-not" : ""}-between(${f1};${f2})`.replace(/^of:cell-content-text-length-not-between/, "of:cell-content-text-length-is-not-between").replace(/^of:cell-content-not-between/, "of:cell-content-is-not-between").replace(/^of:cell-content-between/, "of:cell-content-is-between") : null;
    return f1 && OPS[op] ? `${sujeito}${OPS[op]}${f1}` : null;
  };
  if (v.tipo === "textLength") return comparar("of:cell-content-text-length()", "of:cell-content-text-length-is");
  const tipo = v.tipo === "whole" ? "of:cell-content-is-whole-number()" : v.tipo === "decimal" ? "of:cell-content-is-decimal-number()" : v.tipo === "date" ? "of:cell-content-is-date()" : "of:cell-content-is-time()";
  const resto = comparar("of:cell-content()", "of:cell-content");
  return resto ? `${tipo} and ${resto}` : null;
}

/** O valor de uma regra condicional (calcext:value), como o LibreOffice grava; null se o tipo não tem equivalente. */
export function valorDaCondicional(r: RegraCondicional): string | null {
  const fs = (r.formulas ?? []).map(expressao);
  if (fs.some((x) => x === null) || !fs.length) return null;
  if (r.tipo === "expression") return `formula-is(${fs[0]})`;
  if (r.tipo !== "cellIs") return null;
  const op = r.operador ?? "between";
  if (op === "between" || op === "notBetween") return fs.length >= 2 ? `${op === "between" ? "between" : "not-between"}(${fs[0]},${fs[1]})` : null;
  return OPS[op] ? `${OPS[op]}${fs[0]}` : null;
}

/** Escala de cor, barra de dados e conjunto de ícones no formato do LibreOffice (calcext); null se faltar algo. */
export function xmlCondicionalGrafica(r: RegraCondicional): string | null {
  const tipoOds = (t: string, barra: boolean): string =>
    t === "min" ? (barra ? "auto-minimum" : "minimum") : t === "max" ? (barra ? "auto-maximum" : "maximum") : t === "num" ? "number" : t === "percent" ? "percent" : t === "percentile" ? "percentile" : t === "formula" ? "formula" : "number";
  const valor = (v: string | undefined): string => X(v === undefined ? "0" : /^-?[\d.]+$/.test(v) ? v : (expressao(v) ?? "0"));
  const cfvo = r.cfvo ?? [];
  if (r.tipo === "colorScale") {
    if (cfvo.length < 2 || (r.cores?.length ?? 0) < cfvo.length) return null;
    return `<calcext:color-scale>${cfvo.map((c, i) => `<calcext:color-scale-entry calcext:value="${valor(c.valor)}" calcext:type="${tipoOds(c.tipo, false)}" calcext:color="${r.cores![i]}"/>`).join("")}</calcext:color-scale>`;
  }
  if (r.tipo === "dataBar") {
    if (cfvo.length < 2) return null;
    return `<calcext:data-bar calcext:positive-color="${r.cores?.[0] ?? "#638EC6"}" calcext:negative-color="#FF0000" calcext:axis-color="#000000"${r.mostrarValor === false ? ' calcext:show-value="false"' : ""}>${cfvo.slice(0, 2).map((c) => `<calcext:formatting-entry calcext:value="${valor(c.valor)}" calcext:type="${tipoOds(c.tipo, true)}"/>`).join("")}</calcext:data-bar>`;
  }
  if (r.tipo === "iconSet") {
    if (!cfvo.length) return null;
    return `<calcext:icon-set calcext:icon-set-type="${X(r.icones ?? "3TrafficLights1")}"${r.mostrarValor === false ? ' calcext:show-value="false"' : ""}>${cfvo.map((c) => `<calcext:formatting-entry calcext:value="${valor(c.valor)}" calcext:type="${tipoOds(c.tipo, false)}"/>`).join("")}</calcext:icon-set>`;
  }
  return null;
}

/** Estilo nomeado de uma regra condicional (o LibreOffice aplica pelo nome). */
function estiloCondicional(nome: string, e: EstiloCondicional | undefined): string {
  const texto: string[] = [];
  if (e?.negrito) texto.push('fo:font-weight="bold"');
  if (e?.italico) texto.push('fo:font-style="italic"');
  if (e?.sublinhado) texto.push('style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"');
  if (e?.tachado) texto.push('style:text-line-through-style="solid"');
  if (e?.cor) texto.push(`fo:color="${e.cor}"`);
  const cel = e?.fundo ? `<style:table-cell-properties fo:background-color="${e.fundo}"/>` : "";
  return `<style:style style:name="${nome}" style:family="table-cell" style:parent-style-name="Default">${cel}${texto.length ? `<style:text-properties ${texto.join(" ")}/>` : ""}</style:style>`;
}

const enderecoOds = (aba: string, i: Intervalo): string => `${nomeAba(aba)}.${indiceParaColuna(i.c1)}${i.l1 + 1}:${nomeAba(aba)}.${indiceParaColuna(i.c2)}${i.l2 + 1}`;

// ------------------------------------------------------------------ gráficos (objetos de gráfico do ODF)

const CORES_OFFICE = ["#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47", "#264478", "#9E480E", "#636363", "#997300"];
const COR_SERIE = (i: number): string => CORES_OFFICE[i % CORES_OFFICE.length]!;
/** Na pizza, cada fatia com a sua cor (um chart:data-point por valor). */
const pontosDaPizza = (valores: string): string => {
  const m = /\.\$?[A-Z]+\$?(\d+):.*\.\$?[A-Z]+\$?(\d+)$/.exec(valores);
  const n = m ? Math.min(64, Number(m[2]) - Number(m[1]) + 1) : 1;
  return Array.from({ length: n }, (_, i) => `<chart:data-point chart:style-name="p${i}"/>`).join("");
};
const CLASSE_ODS: Record<string, string> = { coluna: "chart:bar", barra: "chart:bar", linha: "chart:line", area: "chart:area", pizza: "chart:circle", rosca: "chart:ring", dispersao: "chart:scatter", radar: "chart:radar", combinacao: "chart:bar" };
/** 'Vendas'!$B$2:$B$5 (como o Excel) para 'Vendas'.$B$2:'Vendas'.$B$5 (como o ODF). */
export function intervaloOds(ref: string | undefined, abaPadrao: string): string | null {
  if (!ref) return null;
  const m = /^(?:(?:'((?:[^']|'')+)'|([^!'\s]+))!)?(\$?[A-Z]+\$?\d+)(?::(\$?[A-Z]+\$?\d+))?$/.exec(ref.trim());
  if (!m) return null;
  const aba = (m[1] ?? m[2] ?? abaPadrao).replace(/''/g, "'");
  const q = /^[A-Za-z_][\w]*$/.test(aba) ? aba : `'${aba.replace(/'/g, "''")}'`;
  return m[4] ? `${q}.${m[3]}:${q}.${m[4]}` : `${q}.${m[3]}`;
}

/** As linhas de tendência que o ODF 1.2 tem; polinomial e média móvel vão para o aviso do que se perde. */
const TENDENCIA_ODS: Partial<Record<TipoTendencia, string>> = { linear: "linear", exponencial: "exponential", logaritmica: "logarithmic", potencia: "power" };

/** O conteúdo de um objeto de gráfico (Object N/content.xml). null se o tipo não tem equivalente. */
export function xmlDoGraficoOds(g: Grafico, aba: string): string | null {
  const classe = CLASSE_ODS[g.tipo];
  if (!classe || !g.series.length) return null;
  const legenda = g.legenda === "r" ? "end" : g.legenda === "l" ? "start" : g.legenda === "t" ? "top" : "bottom";
  const cats = intervaloOds(g.series[0]?.categorias, aba);
  const no2 = noSegundoEixo(g);
  const tendencia = (s: SerieGrafico): string => (s.tendencia && aceitaTendencia(g) ? (TENDENCIA_ODS[s.tendencia.tipo] ?? "") : "");
  const series = g.series.map((s, i) => {
    const valores = intervaloOds(s.valores, aba);
    if (!valores) return "";
    const nome = intervaloOds(s.nomeRef, aba);
    const tipo = g.tipo === "combinacao" && s.tipoSerie === "linha" ? "chart:line" : classe;
    const x = g.tipo === "dispersao" ? intervaloOds(s.x, aba) : null;
    return `<chart:series chart:style-name="s${i}" chart:values-cell-range-address="${X(valores)}"${nome ? ` chart:label-cell-address="${X(nome)}"` : ""} chart:class="${tipo}"${no2.includes(true) ? ` chart:attached-axis="${no2[i] ? "secondary-y" : "primary-y"}"` : ""}>${x ? `<chart:domain table:cell-range-address="${X(x)}"/>` : ""}${g.tipo === "pizza" || g.tipo === "rosca" ? pontosDaPizza(valores) : ""}${tendencia(s) ? `<chart:regression-curve chart:style-name="t${i}">${s.tendencia!.equacao || s.tendencia!.r2 ? `<chart:equation chart:style-name="eq" chart:display-equation="${!!s.tendencia!.equacao}" chart:display-r-square="${!!s.tendencia!.r2}"/>` : ""}</chart:regression-curve>` : ""}</chart:series>`;
  }).join("");
  // cores das séries (as do Office, como o U2 desenha), eixos com os números e rótulos, fundo branco
  const fatias = g.tipo === "pizza" || g.tipo === "rosca";
  const props2 = [g.tipo === "dispersao" ? 'chart:symbol-type="automatic"' : "", g.rotulos && aceitaRotulos(g.tipo) ? `chart:data-label-number="${fatias ? "percentage" : "value"}"` : ""].filter(Boolean);
  const estilosSeries = g.series.map((s, i) => `<style:style style:name="s${i}" style:family="chart"><style:graphic-properties draw:fill="solid" draw:fill-color="${COR_SERIE(i)}" svg:stroke-color="${COR_SERIE(i)}"${g.tipo === "linha" ? ' svg:stroke-width="0.07cm"' : g.tipo === "dispersao" ? ' draw:stroke="none"' : ""}/>${props2.length ? `<style:chart-properties ${props2.join(" ")}/>` : ""}</style:style>${tendencia(s) ? `<style:style style:name="t${i}" style:family="chart"><style:chart-properties chart:regression-type="${tendencia(s)}"/><style:graphic-properties svg:stroke-color="${COR_SERIE(i)}" svg:stroke-width="0.05cm"/></style:style>` : ""}`).join("");
  const pontos = g.tipo === "pizza" || g.tipo === "rosca" ? Array.from({ length: 64 }, (_, i) => `<style:style style:name="p${i}" style:family="chart"><style:graphic-properties draw:fill="solid" draw:fill-color="${COR_SERIE(i)}" svg:stroke-color="#FFFFFF"/></style:style>`).join("") : "";
  const eixo = '<style:style style:name="ex" style:family="chart"><style:chart-properties chart:display-label="true"/><style:text-properties fo:font-size="8pt"/></style:style>';
  const parede = '<style:style style:name="pw" style:family="chart"><style:graphic-properties draw:fill="solid" draw:fill-color="#FFFFFF" svg:stroke-color="#D9D9D9"/></style:style>';
  const props = [g.tipo === "barra" ? 'chart:vertical="true"' : 'chart:vertical="false"', g.empilhado ? 'chart:stacked="true"' : "", g.tipo === "linha" || g.tipo === "combinacao" ? 'chart:symbol-type="automatic"' : ""].filter(Boolean).join(" ");
  const eixoY = `<style:style style:name="ey" style:family="chart"><style:chart-properties${g.eixoMin !== undefined ? ` chart:minimum="${g.eixoMin}" chart:auto-minimum="false"` : ""}${g.eixoMax !== undefined ? ` chart:maximum="${g.eixoMax}" chart:auto-maximum="false"` : ""}/></style:style>`;
  const eixoY2 = '<style:style style:name="e2" style:family="chart"><style:chart-properties chart:display-label="true" chart:axis-position="end"/><style:text-properties fo:font-size="8pt"/></style:style><style:style style:name="tv" style:family="chart"><style:chart-properties style:rotation-angle="90"/></style:style><style:style style:name="eq" style:family="chart"/>';
  // na barra, os eixos trocam de lado: o das categorias é o que fica em pé
  const tituloOds = (t: string | undefined, emPe: boolean): string => (t && aceitaTitulos(g.tipo) ? `<chart:title${emPe ? ' chart:style-name="tv"' : ""}><text:p>${X(t)}</text:p></chart:title>` : "");
  const ns = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:chart="urn:oasis:names:tc:opendocument:xmlns:chart:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" office:version="1.2"';
  return `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${ns}><office:automatic-styles><style:style style:name="pa" style:family="chart"><style:chart-properties ${props}/></style:style>${eixoY.replace('<style:chart-properties', '<style:chart-properties chart:display-label="true"')}${eixo}${eixoY2}${parede}${estilosSeries}${pontos}</office:automatic-styles><office:body><office:chart><chart:chart svg:width="${CM(g.largura)}" svg:height="${CM(g.altura)}" chart:class="${classe}">${g.titulo ? `<chart:title><text:p>${X(g.titulo)}</text:p></chart:title>` : ""}${g.legenda ? `<chart:legend chart:legend-position="${legenda}"/>` : ""}<chart:plot-area chart:style-name="pa"><chart:axis chart:dimension="x" chart:name="primary-x" chart:style-name="ex">${tituloOds(g.tituloCategorias, g.tipo === "barra")}${cats && g.tipo !== "dispersao" ? `<chart:categories table:cell-range-address="${X(cats)}"/>` : ""}</chart:axis><chart:axis chart:dimension="y" chart:name="primary-y" chart:style-name="ey">${tituloOds(g.tituloValores, g.tipo !== "barra")}</chart:axis>${no2.includes(true) ? `<chart:axis chart:dimension="y" chart:name="secondary-y" chart:style-name="e2">${tituloOds(g.tituloValores2, true)}</chart:axis>` : ""}${series}<chart:wall chart:style-name="pw"/></chart:plot-area></chart:chart></office:chart></office:body></office:document-content>`;
}

/** O que a planilha tem e o .ods do U2 não grava (para avisar antes de salvar). */
export function perdasNoOds(p: Planilha): string[] {
  const r = new Set<string>();
  if (p.macrosProprias?.length) r.add("macros do U2");
  for (const a of p.abas) {
    if (a.graficos?.some((g) => !CLASSE_ODS[g.tipo])) r.add("gráficos de bolhas, ações, cascata e os estatísticos e hierárquicos");
    if (a.graficos?.some((g) => CLASSE_ODS[g.tipo] && g.tabela && aceitaTabela(g.tipo))) r.add("a tabela de dados dos gráficos");
    if (a.graficos?.some((g) => CLASSE_ODS[g.tipo] && aceitaTendencia(g) && g.series.some((s) => s.tendencia && !TENDENCIA_ODS[s.tendencia.tipo]))) r.add("linhas de tendência polinomial e de média móvel");
    if (a.controles?.length) r.add("botões, controles giratórios e barras de rolagem");
    if (a.tabelas?.length) r.add("o estilo das tabelas (fica o intervalo com filtro)");
    if (a.condicionais?.some((x) => !["cellIs", "expression", "colorScale", "dataBar", "iconSet"].includes(x.tipo))) r.add("algumas regras de formatação condicional (texto, datas, acima da média, 10 maiores…)");
    if (a.preservado?.formas?.length) r.add("formas e caixas de texto");
    if (a.preservado?.sparklines?.length) r.add("minigráficos");
    if (a.cenarios) r.add("cenários");
    if (p.estilos.some((e) => e.caixa)) r.add("caixas de seleção (ficam VERDADEIRO e FALSO)");
    if (a.tabelasDeDados?.length) r.add("tabelas de dados (ficam os resultados)");
    if (a.preservado?.protecao) r.add("proteção");
  }
  return [...r];
}

export function escreverOds(p: Planilha): Uint8Array {
  // estilos usados (de célula, de dados, de coluna e de linha)
  const usados = new Set<number>();
  for (const aba of p.abas) for (const cel of aba.celulas.values()) if (cel.estilo) usados.add(cel.estilo);
  const nomeEstilo = (i: number): string => `ce${i}`;
  const dados: string[] = [];
  const celulas: string[] = [];
  for (const i of usados) {
    const e = p.estilos[i];
    if (!e) continue;
    const ds = estiloDeDados(`N${i}`, e.formato);
    if (ds) dados.push(ds);
    celulas.push(estiloDeCelula(nomeEstilo(i), e, ds ? `N${i}` : null));
  }
  const colunas = new Map<number, string>();
  const linhas = new Map<number, string>();
  const estCol = (w: number): string => {
    if (!colunas.has(w)) colunas.set(w, `co${colunas.size + 1}`);
    return colunas.get(w)!;
  };
  const estLin = (h: number): string => {
    if (!linhas.has(h)) linhas.set(h, `ro${linhas.size + 1}`);
    return linhas.get(h)!;
  };

  const validacoes: string[] = [];
  const estilosCf: string[] = [];
  const intervalosDb: string[] = [];
  const imagens: Record<string, Uint8Array> = {};
  const graficosOds: Record<string, string> = {};
  const tabelas = p.abas.map((aba) => {
    // validação: cada regra vira uma content-validation; as células apontam para ela pelo nome
    const validaDe = new Map<string, string>();
    for (const v of aba.validacoes ?? []) {
      const cond = condicaoDeValidacao(v);
      if (!cond) continue;
      const nome = `val${validacoes.length + 1}`;
      const msg = (tag: string, titulo: string | undefined, texto: string | undefined, mostrar: boolean, tipo?: string): string =>
        `<table:${tag} table:display="${mostrar}"${tipo ? ` table:message-type="${tipo}"` : ""}${titulo ? ` table:title="${X(titulo)}"` : ""}>${(texto ?? "").split("\n").filter(Boolean).map((t) => `<text:p>${X(t)}</text:p>`).join("")}</table:${tag}>`;
      const tipoErro = v.estiloErro === "warning" ? "warning" : v.estiloErro === "information" ? "information" : "stop";
      validacoes.push(`<table:content-validation table:name="${nome}" table:condition="${X(cond)}" table:allow-empty-cell="${v.permitirVazio}"${v.tipo === "list" ? ` table:display-list="${v.mostrarSeta ? "unsorted" : "none"}"` : ""} table:base-cell-address="${nomeAba(aba.nome)}.${indiceParaColuna(v.intervalos[0]?.c1 ?? 0)}${(v.intervalos[0]?.l1 ?? 0) + 1}">${msg("help-message", v.tituloEntrada, v.mensagemEntrada, v.mostrarEntrada)}${msg("error-message", v.tituloErro, v.mensagemErro, v.mostrarErro, tipoErro)}</table:content-validation>`);
      // coluna inteira (B:B) vale até um pouco depois da área usada: não grava um milhão de células vazias
      const ateLinha = Math.max(aba.linhas, 1) + 500;
      const ateColuna = Math.max(aba.colunas, 1) + 50;
      for (const i of v.intervalos) for (let l = i.l1; l <= Math.min(i.l2, ateLinha); l++) for (let c = i.c1; c <= Math.min(i.c2, ateColuna); c++) if (!validaDe.has(chave(l, c))) validaDe.set(chave(l, c), nome);
    }
    // imagens: quadros soltos na aba, na posição em cm
    const quadros: string[] = (aba.imagens ?? []).map((img) => {
      const ext = img.mime === "image/jpeg" ? "jpg" : img.mime === "image/gif" ? "gif" : img.mime === "image/bmp" ? "bmp" : "png";
      const nome = `Pictures/imagem${Object.keys(imagens).length + 1}.${ext}`;
      imagens[nome] = img.dados;
      const pos = posicaoAbsoluta(aba, img);
      return `<draw:frame draw:z-index="${Object.keys(imagens).length}" svg:width="${CM(img.largura)}" svg:height="${CM(img.altura)}" svg:x="${CM(pos.x)}" svg:y="${CM(pos.y)}"><draw:image xlink:href="${nome}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>`;
    });
    for (const g of aba.graficos ?? []) {
      const conteudo = xmlDoGraficoOds(g, aba.nome);
      if (!conteudo) continue;
      const nome = `Object ${Object.keys(graficosOds).length + 1}`;
      graficosOds[nome] = conteudo;
      const pos = posicaoAbsoluta(aba, g);
      quadros.push(`<draw:frame draw:z-index="${quadros.length + 1}" svg:width="${CM(g.largura)}" svg:height="${CM(g.altura)}" svg:x="${CM(pos.x)}" svg:y="${CM(pos.y)}"><draw:object xlink:href="./${nome}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>`);
    }
    const formas = quadros.length ? `<table:shapes>${quadros.join("")}</table:shapes>` : "";
    // formatação condicional (extensão do LibreOffice): por valor e por fórmula
    const formatos: string[] = [];
    for (const regra of [...(aba.condicionais ?? [])].sort((a, b) => a.prioridade - b.prioridade)) {
      if (!regra.intervalos.length) continue;
      const grafica = xmlCondicionalGrafica(regra);
      if (grafica) {
        formatos.push(`<calcext:conditional-format calcext:target-range-address="${regra.intervalos.map((i) => enderecoOds(aba.nome, i)).join(" ")}">${grafica}</calcext:conditional-format>`);
        continue;
      }
      const valor = valorDaCondicional(regra);
      if (!valor) continue;
      const nome = `CF${estilosCf.length + 1}`;
      estilosCf.push(estiloCondicional(nome, regra.estilo));
      const base = regra.intervalos[0]!;
      formatos.push(`<calcext:conditional-format calcext:target-range-address="${regra.intervalos.map((i) => enderecoOds(aba.nome, i)).join(" ")}"><calcext:condition calcext:apply-style-name="${nome}" calcext:value="${X(valor)}" calcext:base-cell-address="${nomeAba(aba.nome)}.${indiceParaColuna(base.c1)}${base.l1 + 1}"/></calcext:conditional-format>`);
    }
    const condicionais = formatos.length ? `<calcext:conditional-formats>${formatos.join("")}</calcext:conditional-formats>` : "";
    // filtro e tabelas: intervalos de banco de dados com os botões de filtro
    if (aba.filtro) intervalosDb.push(`<table:database-range table:name="__Anonymous_Sheet_DB__${intervalosDb.length}" table:target-range-address="${enderecoOds(aba.nome, aba.filtro.intervalo)}" table:display-filter-buttons="true"/>`);
    for (const t of aba.tabelas ?? []) intervalosDb.push(`<table:database-range table:name="${X(t.nome)}" table:target-range-address="${enderecoOds(aba.nome, t.intervalo)}" table:contains-header="${t.cabecalho}" table:display-filter-buttons="${t.cabecalho}"/>`);
    const cobertas = new Set<string>();
    const ancoras = new Map<string, string>();
    for (const m of aba.mesclagens) {
      ancoras.set(chave(m.l1, m.c1), ` table:number-columns-spanned="${m.c2 - m.c1 + 1}" table:number-rows-spanned="${m.l2 - m.l1 + 1}"`);
      for (let l = m.l1; l <= m.l2; l++) for (let c = m.c1; c <= m.c2; c++) if (l !== m.l1 || c !== m.c1) cobertas.add(chave(l, c));
    }
    // colunas: largura e visibilidade
    let cols = "";
    let ultimaCol = Math.max(aba.colunas - 1, 0);
    for (const m of aba.mesclagens) ultimaCol = Math.max(ultimaCol, m.c2);
    for (const k of aba.celulas.keys()) ultimaCol = Math.max(ultimaCol, +k.slice(k.indexOf(",") + 1));
    for (let c = 0; c <= ultimaCol; c++) {
      const w = aba.largurasColunas.get(c) ?? aba.larguraPadrao;
      cols += `<table:table-column table:style-name="${estCol(w)}"${aba.ocultaColunas.has(c) ? ' table:visibility="collapse"' : ""} table:default-cell-style-name="Default"/>`;
    }
    // linhas: só até a última usada; vazias seguidas viram uma com "repetida"
    const porLinha = new Map<number, Array<[number, Celula]>>();
    for (const [k, cel] of aba.celulas) {
      const v = k.indexOf(",");
      const l = +k.slice(0, v);
      (porLinha.get(l) ?? porLinha.set(l, []).get(l)!).push([+k.slice(v + 1), cel]);
    }
    for (const k of [...(aba.comentarios?.keys() ?? []), ...validaDe.keys()]) {
      const v = k.indexOf(",");
      const l = +k.slice(0, v);
      if (!porLinha.has(l)) porLinha.set(l, []);
      const lista = porLinha.get(l)!;
      if (!lista.some(([c]) => c === +k.slice(v + 1))) lista.push([+k.slice(v + 1), undefined as unknown as Celula]);
    }
    let rows = "";
    let vazias = 0;
    const despejarVazias = (): void => {
      if (vazias) rows += `<table:table-row table:style-name="${estLin(aba.alturaPadrao)}"${vazias > 1 ? ` table:number-rows-repeated="${vazias}"` : ""}><table:table-cell/></table:table-row>`;
      vazias = 0;
    };
    let ultimaLinha = aba.linhas - 1;
    for (const l of porLinha.keys()) ultimaLinha = Math.max(ultimaLinha, l);
    for (const m of aba.mesclagens) ultimaLinha = Math.max(ultimaLinha, m.l2);
    for (const l of aba.alturasLinhas.keys()) ultimaLinha = Math.max(ultimaLinha, l);
    for (let l = 0; l <= ultimaLinha; l++) {
      const lista = (porLinha.get(l) ?? []).sort((a, b) => a[0] - b[0]);
      const especial = aba.alturasLinhas.has(l) || aba.ocultaLinhas.has(l);
      if (!lista.length && !especial && !aba.mesclagens.some((m) => l >= m.l1 && l <= m.l2)) {
        vazias++;
        continue;
      }
      despejarVazias();
      let r = `<table:table-row table:style-name="${estLin(aba.alturasLinhas.get(l) ?? aba.alturaPadrao)}"${aba.ocultaLinhas.has(l) ? ' table:visibility="collapse"' : ""}>`;
      let proxima = 0;
      let ultimaColuna = -1;
      for (const [c] of lista) ultimaColuna = Math.max(ultimaColuna, c);
      for (const m of aba.mesclagens) if (l >= m.l1 && l <= m.l2) ultimaColuna = Math.max(ultimaColuna, m.c2);
      for (let c = 0; c <= ultimaColuna; c++) {
        const k = chave(l, c);
        const cel = aba.celulas.get(k);
        const temAlgo = cobertas.has(k) || ancoras.has(k) || !!cel || aba.comentarios?.has(k) || validaDe.has(k);
        if (!temAlgo) continue;
        if (c > proxima) r += `<table:table-cell${c - proxima > 1 ? ` table:number-columns-repeated="${c - proxima}"` : ""}/>`;
        r += cobertas.has(k) ? "<table:covered-table-cell/>" : xmlCelula(p, aba, l, c, cel, nomeEstilo, ancoras.get(k) ?? "", validaDe.get(k));
        proxima = c + 1;
      }
      if (proxima === 0) r += "<table:table-cell/>";
      rows += `${r}</table:table-row>`;
    }
    despejarVazias();
    return `<table:table table:name="${X(aba.nome)}" table:style-name="${aba.direitaParaEsquerda ? "ta2" : "ta1"}">${formas}${cols}${rows}${condicionais}</table:table>`;
  });

  const automaticos = [
    '<style:style style:name="ta1" style:family="table" style:master-page-name="Default"><style:table-properties table:display="true" style:writing-mode="lr-tb"/></style:style>',
    '<style:style style:name="ta2" style:family="table" style:master-page-name="Default"><style:table-properties table:display="true" style:writing-mode="rl-tb"/></style:style>',
    ...[...colunas].map(([w, n]) => `<style:style style:name="${n}" style:family="table-column"><style:table-column-properties fo:break-before="auto" style:column-width="${CM(w)}"/></style:style>`),
    ...[...linhas].map(([h, n]) => `<style:style style:name="${n}" style:family="table-row"><style:table-row-properties style:row-height="${CM(h)}" fo:break-before="auto" style:use-optimal-row-height="false"/></style:style>`),
    ...dados,
    ...celulas,
  ].join("");
  const conteudo = `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS}><office:automatic-styles>${automaticos}</office:automatic-styles><office:body><office:spreadsheet>${validacoes.length ? `<table:content-validations>${validacoes.join("")}</table:content-validations>` : ""}${tabelas.join("")}${intervalosDb.length ? `<table:database-ranges>${intervalosDb.join("")}</table:database-ranges>` : ""}</office:spreadsheet></office:body></office:document-content>`;
  const estilos = `<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${NS}><office:styles><style:style style:name="Default" style:family="table-cell"><style:text-properties style:font-name="Calibri" fo:font-size="11pt"/></style:style>${estilosCf.join("")}</office:styles><office:master-styles><style:master-page style:name="Default"/></office:master-styles></office:document-styles>`;
  const manifesto = `<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2"><manifest:file-entry manifest:full-path="/" manifest:version="1.2" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/>${Object.keys(imagens).map((n) => `<manifest:file-entry manifest:full-path="${n}" manifest:media-type="${/\.jpg$/.test(n) ? "image/jpeg" : /\.gif$/.test(n) ? "image/gif" : /\.bmp$/.test(n) ? "image/bmp" : "image/png"}"/>`).join("")}${Object.keys(graficosOds).map((n) => `<manifest:file-entry manifest:full-path="${n}/" manifest:version="1.2" manifest:media-type="application/vnd.oasis.opendocument.chart"/><manifest:file-entry manifest:full-path="${n}/content.xml" manifest:media-type="text/xml"/>`).join("")}</manifest:manifest>`;
  const meta = `<?xml version="1.0" encoding="UTF-8"?><office:document-meta ${NS} xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0"><office:meta><meta:generator>U2 Sheet</meta:generator></office:meta></office:document-meta>`;
  // o "mimetype" vem primeiro e sem compressão (é assim que os programas reconhecem o .ods)
  return zipSync({
    mimetype: [strToU8("application/vnd.oasis.opendocument.spreadsheet"), { level: 0 }],
    "content.xml": strToU8(conteudo),
    "styles.xml": strToU8(estilos),
    "meta.xml": strToU8(meta),
    "META-INF/manifest.xml": strToU8(manifesto),
    ...imagens,
    ...Object.fromEntries(Object.entries(graficosOds).map(([n, x]) => [`${n}/content.xml`, strToU8(x)])),
  });
}

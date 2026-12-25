import { dataDeSerial, serialDeAgora, serialDeData } from "./datas";
import { chave, PLANILHAS_COM_DERRAME, type Aba, type Celula, type Planilha, type Tabela } from "./model";
import { nomesDasColunas } from "./tabela";
import { esquecerDependencias, formulasAfetadas, type Mudadas } from "./dependencias";
import { formatarValor, PT_BR, type Regiao } from "./numfmt";
import { colunaParaIndice, indiceParaColuna } from "./xlsx";

/** Motor de fórmulas: lê "=SOMA(A1:A3)*2", entende nomes em português e inglês, e calcula. */

export class ErroF {
  constructor(readonly codigo: string) {}
}
export const E = { NA: new ErroF("#N/A"), VALUE: new ErroF("#VALUE!"), REF: new ErroF("#REF!"), DIV0: new ErroF("#DIV/0!"), NAME: new ErroF("#NAME?"), NUM: new ErroF("#NUM!"), SPILL: new ErroF("#SPILL!"), CALC: new ErroF("#CALC!") };
export type Escalar = number | string | boolean | null | ErroF;
export type V = Escalar | Escalar[][];

// ------------------------------------------------------------------ nomes de funções (português -> inglês)

const PT: Record<string, string> = {
  SOMA: "SUM", MEDIA: "AVERAGE", MINIMO: "MIN", MAXIMO: "MAX", "CONT.NUM": "COUNT", "CONT.VALORES": "COUNTA", "CONTAR.VAZIO": "COUNTBLANK",
  SE: "IF", SEERRO: "IFERROR", SES: "IFS", E: "AND", OU: "OR", NAO: "NOT", ARRED: "ROUND", "ARREDONDAR.PARA.CIMA": "ROUNDUP", "ARREDONDAR.PARA.BAIXO": "ROUNDDOWN",
  POTENCIA: "POWER", RAIZ: "SQRT", "SOMASE": "SUMIF", SOMASES: "SUMIFS", "CONT.SE": "COUNTIF", "CONT.SES": "COUNTIFS", MEDIASE: "AVERAGEIF", SOMARPRODUTO: "SUMPRODUCT",
  PROCV: "VLOOKUP", PROCH: "HLOOKUP", INDICE: "INDEX", CORRESP: "MATCH", ESCOLHER: "CHOOSE", PROCX: "XLOOKUP", ESQUERDA: "LEFT", DIREITA: "RIGHT", "EXT.TEXTO": "MID",
  "NUM.CARACT": "LEN", MAIUSCULA: "UPPER", MINUSCULA: "LOWER", "PRI.MAIUSCULA": "PROPER", ARRUMAR: "TRIM", CONCATENAR: "CONCATENATE", TEXTO: "TEXT", VALOR: "VALUE",
  EXATO: "EXACT", "E.NUM": "ISNUMBER", ENUM: "ISNUMBER", "E.TEXTO": "ISTEXT", ETEXTO: "ISTEXT", "ECEL.VAZIA": "ISBLANK", EERRO: "ISERROR", "E.NAO.DISP": "ISNA", "NAO.DISP": "NA", HOJE: "TODAY", AGORA: "NOW",
  DATA: "DATE", ANO: "YEAR", MES: "MONTH", DIA: "DAY", "DIA.DA.SEMANA": "WEEKDAY", MED: "MEDIAN", MAIOR: "LARGE", MENOR: "SMALL", SUBSTITUIR: "SUBSTITUTE", LOCALIZAR: "SEARCH",
  PROCURAR: "FIND", MUDAR: "REPLACE", INT: "INT", MOD: "MOD", ABS: "ABS", PI: "PI", REPT: "REPT", UNIRTEXTO: "TEXTJOIN", TETO: "CEILING", ASSOALHO: "FLOOR", TRUNCAR: "TRUNC",
  CLASSIFICAR: "SORT", FILTRAR: "FILTER", "ÚNICO": "UNIQUE", UNICO: "UNIQUE", "SEQUÊNCIA": "SEQUENCE", SEQUENCIA: "SEQUENCE", TRANSPOR: "TRANSPOSE",
  PERCENTIL: "PERCENTILE", "PERCENTIL.INC": "PERCENTILE.INC", "PERCENTIL.EXC": "PERCENTILE.EXC", QUARTIL: "QUARTILE", "QUARTIL.INC": "QUARTILE.INC", "QUARTIL.EXC": "QUARTILE.EXC",
  "ORDEM.EQ": "RANK.EQ", "ORDEM.MÉD": "RANK.AVG", "ORDEM.MED": "RANK.AVG", MODO: "MODE", "MODO.SIMPLES": "MODE.SNGL", CORREL: "CORREL", "INCLINAÇÃO": "SLOPE", INCLINACAO: "SLOPE",
  "INTERCEPÇÃO": "INTERCEPT", INTERCEPCAO: "INTERCEPT", RQUAD: "RSQ", "PREVISÃO": "FORECAST", PREVISAO: "FORECAST", "PREVISÃO.LINEAR": "FORECAST.LINEAR", "PREVISAO.LINEAR": "FORECAST.LINEAR",
  "MÉDIA.GEOMÉTRICA": "GEOMEAN", "MEDIA.GEOMETRICA": "GEOMEAN", "MÉDIA.HARMÔNICA": "HARMEAN", "MEDIA.HARMONICA": "HARMEAN", "DESV.MÉDIO": "AVEDEV", "DESV.MEDIO": "AVEDEV", DESVQ: "DEVSQ",
  "COVARIAÇÃO.P": "COVARIANCE.P", "COVARIACAO.P": "COVARIANCE.P", "COVARIAÇÃO.S": "COVARIANCE.S", "COVARIACAO.S": "COVARIANCE.S", COMBIN: "COMBIN", PERMUT: "PERMUT",
  SENH: "SINH", COSH: "COSH", TANH: "TANH", ASENH: "ASINH", ACOSH: "ACOSH", ATANH: "ATANH", IPGTO: "IPMT", PPGTO: "PPMT", DPD: "SLN", SDA: "SYD", EFETIVA: "EFFECT", NOMINAL: "NOMINAL",
  CLASSIFICARPOR: "SORTBY", PEGAR: "TAKE", DESCARTAR: "DROP", ESCOLHERCOLS: "CHOOSECOLS", ESCOLHERLINS: "CHOOSEROWS", EMPILHARH: "HSTACK", EMPILHARV: "VSTACK", PARACOL: "TOCOL", PARALIN: "TOROW",
  CORRESPX: "XMATCH", "MATRIZ.MULT": "MMULT", "DEF.NÚM.DEC": "FIXED", "DEF.NUM.DEC": "FIXED", DIVIDIRTEXTO: "TEXTSPLIT",
  DESLOC: "OFFSET", INDIRETO: "INDIRECT", "ÉOMITIDO": "ISOMITTED", AGRUPARPOR: "GROUPBY",
  SINAL: "SIGN", LN: "LN", LOG: "LOG", LOG10: "LOG10", EXP: "EXP", ORDEM: "RANK", MULT: "PRODUCT",
  "MÉDIASES": "AVERAGEIFS", "MÁXIMOSES": "MAXIFS", "MÍNIMOSES": "MINIFS", "SENÃODISP": "IFNA", "PARÂMETRO": "SWITCH", OUEXCL: "XOR",
  DATAM: "EDATE", "FIMMÊS": "EOMONTH", DATADIF: "DATEDIF", DIAS: "DAYS", DIATRABALHOTOTAL: "NETWORKDAYS", DIATRABALHO: "WORKDAY",
  HORA: "HOUR", MINUTO: "MINUTE", SEGUNDO: "SECOND", TEMPO: "TIME", "DATA.VALOR": "DATEVALUE", "NÚMSEMANA": "WEEKNUM", "NÚMSEMANAISO": "ISOWEEKNUM",
  CARACT: "CHAR", CARACTUNICODE: "UNICHAR", "CÓDIGO": "CODE", UNICODE: "UNICODE", TIRAR: "CLEAN", "VALORNUMÉRICO": "NUMBERVALUE", TEXTOANTES: "TEXTBEFORE", TEXTODEPOIS: "TEXTAFTER",
  MARRED: "MROUND", PAR: "EVEN", "ÍMPAR": "ODD", QUOCIENTE: "QUOTIENT", MDC: "GCD", MMC: "LCM", FATORIAL: "FACT", RADIANOS: "RADIANS", GRAUS: "DEGREES",
  SEN: "SIN", COS: "COS", TAN: "TAN", ASEN: "ASIN", ACOS: "ACOS", ATAN: "ATAN", ATAN2: "ATAN2", "ALEATÓRIO": "RAND", "ALEATÓRIOENTRE": "RANDBETWEEN", SOMAQUAD: "SUMSQ",
  LIN: "ROW", COL: "COLUMN", LINS: "ROWS", COLS: "COLUMNS", PROC: "LOOKUP", "ÉERROS": "ISERR", "ÉLÓGICO": "ISLOGICAL", "ÉNÃOTEXTO": "ISNONTEXT", "ÉPAR": "ISEVEN", "ÉIMPAR": "ISODD", N: "N", T: "T",
  PGTO: "PMT", VF: "FV", VP: "PV", NPER: "NPER", VPL: "NPV", TIR: "IRR", TAXA: "RATE", "DESVPAD.A": "STDEV.S", "DESVPAD.P": "STDEV.P", "VAR.A": "VAR.S", DESVPAD: "STDEV", DESVPADP: "STDEVP", "CONT.NÚM": "COUNT", VERDADEIRO: "TRUE", FALSO: "FALSE",
};
const semAcento = (s: string): string => s.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toUpperCase();
const PT_NORM: Record<string, string> = Object.fromEntries(Object.entries(PT).map(([k, v]) => [semAcento(k), v]));
const EN_PARA_PT: Record<string, string> = {};
for (const [pt, en] of Object.entries(PT)) if (!(en in EN_PARA_PT) && !pt.includes("NÚM")) EN_PARA_PT[en] = pt;
// nomes com acento, como o Excel em português mostra
Object.assign(EN_PARA_PT, { AVERAGE: "MÉDIA", MIN: "MÍNIMO", MAX: "MÁXIMO", NOT: "NÃO", POWER: "POTÊNCIA", SQRT: "RAIZ", INDEX: "ÍNDICE", MATCH: "CORRESP", MID: "EXT.TEXTO", LEN: "NÚM.CARACT", UPPER: "MAIÚSCULA", LOWER: "MINÚSCULA", PROPER: "PRI.MAIÚSCULA", VALUE: "VALOR", ISNUMBER: "ÉNÚM", ISTEXT: "ÉTEXTO", ISBLANK: "ÉCÉL.VAZIA", ISERROR: "ÉERRO", ISNA: "É.NÃO.DISP", NA: "NÃO.DISP", MONTH: "MÊS", COUNT: "CONT.NÚM", COUNTBLANK: "CONTAR.VAZIO", ROUNDUP: "ARREDONDAR.PARA.CIMA", ROUNDDOWN: "ARREDONDAR.PARA.BAIXO" });

export function nomeEmIngles(nome: string): string {
  // o Excel grava as funções criadas depois de 2007 com prefixo: _xlfn.XLOOKUP, _xlfn._xlws.SORT
  const n = semAcento(nome).replace(/^(_XLFN\.)?(_XLWS\.)?/, "");
  return PT_NORM[n] ?? n;
}

/** Funções que o Excel só reconhece no arquivo com o prefixo "_xlfn." (sem ele, viram #NOME?). */
const COM_PREFIXO = new Set(["STDEV.S", "STDEV.P", "VAR.S", "VAR.P", "IFS", "IFNA", "SWITCH", "XOR", "MAXIFS", "MINIFS", "CONCAT", "TEXTJOIN", "XLOOKUP", "DAYS", "ISOWEEKNUM", "NUMBERVALUE", "UNICHAR", "UNICODE", "TEXTBEFORE", "TEXTAFTER", "UNIQUE", "SEQUENCE", "SORTBY", "XMATCH", "TAKE", "DROP", "CHOOSECOLS", "CHOOSEROWS", "HSTACK", "VSTACK", "TOCOL", "TOROW", "TEXTSPLIT", "PERCENTILE.INC", "PERCENTILE.EXC", "QUARTILE.INC", "QUARTILE.EXC", "RANK.EQ", "RANK.AVG", "MODE.SNGL", "COVARIANCE.P", "COVARIANCE.S", "FORECAST.LINEAR", "LET", "LAMBDA", "MAP", "REDUCE", "SCAN", "BYROW", "BYCOL", "MAKEARRAY", "EXPAND", "WRAPROWS", "WRAPCOLS", "RANDARRAY", "ISOMITTED", "ANCHORARRAY", "SINGLE", "GROUPBY", "PIVOTBY"]);
/** SORT e FILTER levem também o "_xlws.": _xlfn._xlws.SORT. */
const COM_XLWS = new Set(["SORT", "FILTER"]);

// ------------------------------------------------------------------ análise (texto -> árvore)

export interface Modo {
  decimal: "." | ",";
  sep: "," | ";";
}
export const MODO_ARQUIVO: Modo = { decimal: ".", sep: "," };
export const modoDaRegiao = (r: Regiao): Modo => (r.decimal === "," ? { decimal: ",", sep: ";" } : MODO_ARQUIVO);

export interface Ponto {
  l: number;
  c: number;
  absL: boolean;
  absC: boolean;
}
export type Nodo =
  | { t: "num"; v: number }
  | { t: "str"; v: string }
  | { t: "bool"; v: boolean }
  | { t: "err"; v: string }
  | { t: "ref"; aba: string | null; p: Ponto }
  | { t: "range"; aba: string | null; a: Ponto; b: Ponto }
  | { t: "un"; op: "-" | "+"; x: Nodo }
  | { t: "pct"; x: Nodo }
  | { t: "bin"; op: string; a: Nodo; b: Nodo }
  /**
   * Chamada pelo nome. `orig`: como foi escrito, quando não é uma função conhecida (pode ser um nome definido com LAMBDA).
   * `local`: é uma variável de LET ou um parâmetro de LAMBDA. `levanta`: guardado no primeiro cálculo, ver `podeLevantar`.
   */
  | { t: "fn"; nome: string; args: Nodo[]; orig?: string | undefined; local?: true; levanta?: boolean | undefined }
  /** Chamada do resultado de outra expressão: LAMBDA(x,x+1)(5). */
  | { t: "chamar"; f: Nodo; args: Nodo[] }
  /** Valor já calculado (só existe durante o cálculo). */
  | { t: "valor"; v: V }
  | { t: "matriz"; v: Array<Array<number | string | boolean | { erro: string }>> }
  /** Referência estruturada: Tabela1[Coluna], Tabela1[[#This Row],[Coluna]], [@Coluna]... `nome` null = a tabela onde a fórmula está. */
  | { t: "tabelaRef"; nome: string | null; esp: string[]; cols: [string, string] | null }
  /**
   * Nome definido (Planilha.nomes / Aba.nomes); resolvido ao avaliar. `local`: variável de LET ou parâmetro de LAMBDA.
   * `eta`: função passada pelo nome, sem LAMBDA (`BYROW(A1:B3,SUM)`), em inglês.
   */
  | { t: "nome"; nome: string; local?: true; eta?: string; opcional?: true }
  | { t: "vazio" };

export class ErroDeSintaxe extends Error {}

const LIM_L = 1_048_575;
const LIM_C = 16_383;

function ponto(txt: string): Ponto | null {
  const m = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/.exec(txt);
  if (!m) return null;
  const c = colunaParaIndice(m[2]!);
  const l = Number(m[4]) - 1;
  if (c > LIM_C || l < 0 || l > LIM_L) return null;
  return { l, c, absC: m[1] === "$", absL: m[3] === "$" };
}

class Leitor {
  i = 0;
  /** Pode ter variáveis (LET, LAMBDA) ou função passada pelo nome: depois de ler, `marcarLocais` passa pela árvore. */
  readonly comLocais: boolean;
  constructor(readonly s: string, readonly modo: Modo) {
    this.comLocais = /(?:LET|LAMBDA|MAP|REDUCE|SCAN|BYROW|BYCOL|MAKEARRAY|GROUPBY|AGRUPARPOR|PIVOTBY)\s*\(/i.test(s);
  }
  esp(): void {
    while (this.i < this.s.length && /\s/.test(this.s[this.i]!)) this.i++;
  }
  prox(): string {
    return this.s[this.i] ?? "";
  }
  casa(re: RegExp): RegExpExecArray | null {
    let r = PEGAJOSAS.get(re.source);
    if (!r) PEGAJOSAS.set(re.source, (r = new RegExp(re.source, "y")));
    r.lastIndex = this.i;
    return r.exec(this.s);
  }
}

// versões "y" (a partir da posição atual) montadas uma vez só: montar a cada token pesava no recálculo
const PEGAJOSAS = new Map<string, RegExp>();

const NIVEIS: string[][] = [["=", "<>", "<", ">", "<=", ">="], ["&"], ["+", "-"], ["*", "/"], ["^"]];

function parseExpr(l: Leitor, nivel = 0): Nodo {
  if (nivel >= NIVEIS.length) return parseUnario(l);
  let a = parseExpr(l, nivel + 1);
  for (;;) {
    l.esp();
    const op = ["<>", "<=", ">=", "=", "<", ">", "&", "+", "-", "*", "/", "^"].find((o) => l.s.startsWith(o, l.i));
    if (!op || !NIVEIS[nivel]!.includes(op)) return a;
    l.i += op.length;
    const b = parseExpr(l, nivel + 1);
    a = { t: "bin", op, a, b };
  }
}

function parseUnario(l: Leitor): Nodo {
  l.esp();
  const c = l.prox();
  if (c === "-" || c === "+") {
    l.i++;
    return { t: "un", op: c, x: parseUnario(l) };
  }
  let x = parsePrimario(l);
  l.esp();
  while (l.prox() === "%") {
    l.i++;
    x = { t: "pct", x };
    l.esp();
  }
  return x;
}

function parseArgs(l: Leitor): Nodo[] {
  const args: Nodo[] = [];
  l.esp();
  if (l.prox() === ")") {
    l.i++;
    return args;
  }
  for (;;) {
    l.esp();
    if (l.prox() === l.modo.sep || l.prox() === ")") args.push({ t: "vazio" });
    else args.push(parseExpr(l));
    l.esp();
    if (l.prox() === l.modo.sep) {
      l.i++;
      continue;
    }
    if (l.prox() === ")") {
      l.i++;
      return args;
    }
    throw new ErroDeSintaxe(`Esperava ${l.modo.sep} ou ) na posição ${l.i}`);
  }
}

/**
 * Constante de matriz: {1,2;3,4}. No arquivo, "," separa colunas e ";" linhas.
 * Na tela em português (decimal ","), "\\" separa colunas e ";" linhas, como no Excel.
 */
function parseMatriz(l: Leitor): Nodo {
  const sepCol = l.modo.decimal === "," ? "\\" : ",";
  const linhas: Array<Array<number | string | boolean | { erro: string }>> = [[]];
  l.i++; // {
  for (;;) {
    l.esp();
    const el = parseUnario(l);
    const v = valorConstante(el);
    if (v === undefined) throw new ErroDeSintaxe("Constante de matriz só aceita números, textos, VERDADEIRO/FALSO e erros");
    linhas[linhas.length - 1]!.push(v);
    l.esp();
    const c = l.prox();
    if (c === sepCol) l.i++;
    else if (c === ";") {
      l.i++;
      linhas.push([]);
    } else if (c === "}") {
      l.i++;
      break;
    } else throw new ErroDeSintaxe(`Esperava ${sepCol}, ; ou } na posição ${l.i}`);
  }
  const n = linhas[0]!.length;
  if (linhas.some((x) => x.length !== n)) throw new ErroDeSintaxe("As linhas da matriz têm tamanhos diferentes");
  return { t: "matriz", v: linhas };
}

function valorConstante(n: Nodo): number | string | boolean | { erro: string } | undefined {
  if (n.t === "num" || n.t === "str" || n.t === "bool") return n.v;
  if (n.t === "err") return { erro: n.v };
  if (n.t === "un" && n.x.t === "num") return n.op === "-" ? -n.x.v : n.x.v;
  return undefined;
}

// ---- referências estruturadas (tabelas)

const ESPECIAIS: Record<string, string> = {
  "#all": "#all", "#todos": "#all",
  "#data": "#data", "#dados": "#data",
  "#headers": "#headers", "#cabeçalhos": "#headers", "#cabecalhos": "#headers",
  "#totals": "#totals", "#totais": "#totals",
  "#this row": "#this row", "#esta linha": "#this row",
};
const NOME_DO_ESPECIAL: Record<string, string> = { "#all": "#All", "#data": "#Data", "#headers": "#Headers", "#totals": "#Totals", "#this row": "#This Row" };

/** Lê "[...]" da posição atual (com ' escapando [ ] # '), devolvendo o miolo sem escapes tratados. */
function lerColchetes(l: Leitor): string {
  let prof = 0;
  const ini = l.i;
  for (let j = l.i; j < l.s.length; j++) {
    const ch = l.s[j];
    if (ch === "'") {
      j++;
      continue;
    }
    if (ch === "[") prof++;
    else if (ch === "]" && --prof === 0) {
      l.i = j + 1;
      return l.s.slice(ini + 1, j);
    }
  }
  throw new ErroDeSintaxe("Falta ] na referência da tabela");
}
const desescapar = (t: string): string => t.replace(/'(.)/g, "$1");
const dividirNoTopo = (t: string): string[] => {
  const out: string[] = [];
  let prof = 0;
  let atual = "";
  for (let j = 0; j < t.length; j++) {
    const ch = t[j]!;
    if (ch === "'") {
      atual += ch + (t[++j] ?? "");
      continue;
    }
    if (ch === "[") prof++;
    if (ch === "]") prof--;
    if (prof === 0 && (ch === "," || ch === ";")) {
      out.push(atual);
      atual = "";
    } else atual += ch;
  }
  out.push(atual);
  return out.map((x) => x.trim());
};

function parseTabelaRef(l: Leitor, nome: string | null): Nodo {
  const miolo = lerColchetes(l);
  const esp: string[] = [];
  let cols: [string, string] | null = null;
  const parte = (txt: string): void => {
    let t = txt.trim();
    if (t.startsWith("[") && t.endsWith("]")) t = t.slice(1, -1);
    const e = ESPECIAIS[t.toLowerCase()];
    if (e) esp.push(e);
    else cols = [desescapar(t), desescapar(t)];
  };
  if (miolo.startsWith("@")) {
    esp.push("#this row");
    const resto = miolo.slice(1).trim();
    if (resto) parte(resto);
  } else if (miolo.startsWith("[")) {
    for (const x of dividirNoTopo(miolo)) {
      // [Col1]:[Col2] = várias colunas
      const par = /^\[((?:[^\]']|'.)*)\]:\[((?:[^\]']|'.)*)\]$/.exec(x);
      if (par) cols = [desescapar(par[1]!), desescapar(par[2]!)];
      else parte(x);
    }
  } else parte(miolo);
  return { t: "tabelaRef", nome, esp, cols };
}

function textoTabelaRef(n: Extract<Nodo, { t: "tabelaRef" }>, sep: string): string {
  const esc = (x: string): string => x.replace(/([[\]#'])/g, "'$1");
  const col = n.cols ? (n.cols[0] === n.cols[1] ? `[${esc(n.cols[0])}]` : `[${esc(n.cols[0])}]:[${esc(n.cols[1])}]`) : "";
  const esps = n.esp.map((e) => `[${NOME_DO_ESPECIAL[e]}]`);
  const partes = [...esps, ...(col ? [col] : [])];
  const nome = n.nome ?? "";
  if (partes.length === 1 && !n.cols?.[0].includes(":") && (esps.length === 1 || n.cols![0] === n.cols![1])) return `${nome}${partes[0]}`;
  return `${nome}[${partes.join(sep)}]`;
}

const ARVORES_DE_NOMES = new Map<string, Nodo | null>();
let profundidadeDeNomes = 0;

/** Acha o nome (primeiro o da aba, depois o global) e devolve a árvore do que ele representa. */
export function resolverNome(n: Extract<Nodo, { t: "nome" }>, c: Contexto): Nodo {
  const alvo = n.nome.toLowerCase();
  const def = c.p.abas[c.aba]?.nomes?.find((x) => x.nome.toLowerCase() === alvo) ?? c.p.nomes?.find((x) => x.nome.toLowerCase() === alvo);
  if (!def) return { t: "err", v: "#NAME?" };
  if (profundidadeDeNomes > 16) return { t: "err", v: "#REF!" }; // nome que cita a si mesmo
  let arvore = ARVORES_DE_NOMES.get(def.ref);
  if (arvore === undefined) {
    try {
      arvore = analisar(def.ref);
    } catch {
      arvore = null;
    }
    ARVORES_DE_NOMES.set(def.ref, arvore);
  }
  if (!arvore) return { t: "err", v: "#NAME?" };
  // quem usa o nome dentro do próprio nome também é resolvido (com limite de profundidade)
  return arvore;
}

/** Para as funções que olham a referência (LIN, COL, LINS, COLS): troca o nome pelo que ele aponta. */
function semNome(n: Nodo | undefined, c: Contexto): Nodo | undefined {
  let x = n;
  if (x?.t === "nome" && x.local) {
    const v = acharLocal(x.nome, c);
    if (!v?.no || !v.ctx) return x;
    const alvo = semNome(v.no, v.ctx);
    return alvo?.t === "ref" || alvo?.t === "range" ? alvo : x;
  }
  if (x?.t === "tabelaRef") return resolverTabelaRef(x, c);
  for (let i = 0; i < 16 && (x?.t === "nome" || (x?.t === "fn" && (x.nome === "OFFSET" || x.nome === "INDIRECT"))); i++) x = x.t === "nome" ? resolverNome(x, c) : referenciaDinamica(x, c);
  return x;
}

const ERRO_REF: Nodo = { t: "err", v: "#REF!" };
const semAncora = (p: Ponto): Ponto => ({ ...p, absL: true, absC: true });

/**
 * OFFSET e INDIRECT devolvem uma referência, não um valor: aqui ela vira o nó de célula ou de intervalo que o
 * resto (SOMA, LIN, COLS…) já sabe usar. Qualquer problema vira #REF!. Nada do texto de INDIRECT é executado:
 * só é aceito se for uma referência ou um nome.
 */
function referenciaDinamica(n: Extract<Nodo, { t: "fn" }>, c: Contexto): Nodo {
  const numero = (x: Nodo | undefined, padrao: number): number | null => {
    if (!x || x.t === "vazio") return padrao;
    const v = paraNumero(primeiro(avaliar(x, c)));
    return ehErro(v) ? null : Math.trunc(v);
  };
  if (n.nome === "INDIRECT") {
    const t = primeiro(avaliar(n.args[0] ?? { t: "vazio" }, c));
    if (typeof t !== "string" || !t.trim()) return ERRO_REF;
    if (n.args[1]) {
      const a1 = paraBool(primeiro(avaliar(n.args[1], c)));
      if (ehErro(a1) || !a1) return ERRO_REF; // estilo L1C1 não é suportado
    }
    let r: Nodo;
    try {
      r = analisar(t.trim());
    } catch {
      return ERRO_REF;
    }
    if (r.t === "ref" || r.t === "range") return r;
    if (r.t === "nome") return semNome(r, c) ?? ERRO_REF;
    return ERRO_REF;
  }
  const base = semNome(n.args[0], c);
  if (!base || (base.t !== "ref" && base.t !== "range")) return ERRO_REF;
  const topo = base.t === "ref" ? base.p.l : Math.min(base.a.l, base.b.l);
  const esq = base.t === "ref" ? base.p.c : Math.min(base.a.c, base.b.c);
  const alt0 = base.t === "ref" ? 1 : Math.abs(base.b.l - base.a.l) + 1;
  const larg0 = base.t === "ref" ? 1 : Math.abs(base.b.c - base.a.c) + 1;
  const dl = numero(n.args[1], 0);
  const dc = numero(n.args[2], 0);
  const alt = numero(n.args[3], alt0);
  const larg = numero(n.args[4], larg0);
  if (dl === null || dc === null || alt === null || larg === null || alt < 1 || larg < 1) return ERRO_REF;
  const l1 = topo + dl;
  const c1 = esq + dc;
  const l2 = l1 + alt - 1;
  const c2 = c1 + larg - 1;
  if (l1 < 0 || c1 < 0 || l2 > LIM_L || c2 > LIM_C) return ERRO_REF;
  const a: Ponto = semAncora({ l: l1, c: c1, absL: false, absC: false });
  if (alt === 1 && larg === 1) return { t: "ref", aba: base.aba, p: a };
  return { t: "range", aba: base.aba, a, b: semAncora({ l: l2, c: c2, absL: false, absC: false }) };
}

/** Troca a referência estruturada pelo intervalo real. `ctx.l`/`ctx.c` dizem onde a fórmula está. */
function resolverTabelaRef(n: Extract<Nodo, { t: "tabelaRef" }>, c: Contexto): Nodo {
  let achada: { t: Tabela; ai: number } | null = null;
  if (n.nome === null) {
    const aba = c.p.abas[c.aba];
    const t = aba?.tabelas?.find((x) => c.l !== undefined && c.c !== undefined && c.l >= x.intervalo.l1 && c.l <= x.intervalo.l2 && c.c >= x.intervalo.c1 && c.c <= x.intervalo.c2);
    if (t) achada = { t, ai: c.aba };
  } else {
    const alvo = n.nome.toLowerCase();
    c.p.abas.forEach((aba, ai) => {
      const t = aba.tabelas?.find((x) => x.nome.toLowerCase() === alvo);
      if (t && !achada) achada = { t, ai };
    });
  }
  if (!achada) return { t: "err", v: "#REF!" };
  const { t, ai } = achada as { t: Tabela; ai: number };
  const aba = c.p.abas[ai]!;
  const r = t.intervalo;
  const primeiraDados = r.l1 + (t.cabecalho ? 1 : 0);
  const ultimaDados = r.l2 - (t.totais ? 1 : 0);
  let c1 = r.c1;
  let c2 = r.c2;
  if (n.cols) {
    const nomes = nomesDasColunas(aba, t).map((x) => x.toLowerCase());
    const i = nomes.indexOf(n.cols[0].toLowerCase());
    const j = nomes.indexOf(n.cols[1].toLowerCase());
    if (i < 0 || j < 0) return { t: "err", v: "#REF!" };
    c1 = r.c1 + Math.min(i, j);
    c2 = r.c1 + Math.max(i, j);
  }
  let l1: number;
  let l2: number;
  const tem = (e: string): boolean => n.esp.includes(e);
  if (tem("#this row")) {
    if (c.l === undefined || ai !== c.aba || c.l < primeiraDados || c.l > ultimaDados) return { t: "err", v: "#VALUE!" };
    l1 = l2 = c.l;
  } else if (tem("#all")) {
    l1 = r.l1;
    l2 = r.l2;
  } else if (n.esp.length === 0 || (n.esp.length === 1 && tem("#data"))) {
    l1 = primeiraDados;
    l2 = ultimaDados;
  } else {
    const ls: number[] = [];
    if (tem("#headers") && t.cabecalho) ls.push(r.l1);
    if (tem("#data")) ls.push(primeiraDados, ultimaDados);
    if (tem("#totals") && t.totais) ls.push(r.l2);
    if (!ls.length) return { t: "err", v: "#REF!" };
    l1 = Math.min(...ls);
    l2 = Math.max(...ls);
  }
  if (l2 < l1) return { t: "err", v: "#REF!" };
  const nomeAba = aba.nome;
  const a = { l: l1, c: c1, absL: true, absC: true };
  const b = { l: l2, c: c2, absL: true, absC: true };
  return l1 === l2 && c1 === c2 ? { t: "ref", aba: nomeAba, p: a } : { t: "range", aba: nomeAba, a, b };
}

/** Um termo e, se ele devolver uma função, as chamadas em seguida: LAMBDA(x,x+1)(5). */
function parsePrimario(l: Leitor): Nodo {
  let n = parseTermo(l);
  while ((n.t === "fn" || n.t === "chamar") && l.prox() === "(") {
    l.i++;
    n = { t: "chamar", f: n, args: parseArgs(l) };
  }
  return n;
}

function parseTermo(l: Leitor): Nodo {
  l.esp();
  const c = l.prox();
  // @x: um valor só (interseção implícita); no arquivo é _xlfn.SINGLE(x)
  if (c === "@") {
    l.i++;
    return { t: "fn", nome: "SINGLE", args: [parsePrimario(l)], orig: undefined, levanta: undefined };
  }
  if (c === "(") {
    l.i++;
    const x = parseExpr(l);
    l.esp();
    if (l.prox() !== ")") throw new ErroDeSintaxe("Falta )");
    l.i++;
    return x;
  }
  if (c === "{") return parseMatriz(l);
  if (c === '"') {
    let j = l.i + 1;
    let t = "";
    for (;;) {
      if (j >= l.s.length) throw new ErroDeSintaxe("Texto sem aspas finais");
      if (l.s[j] === '"') {
        if (l.s[j + 1] === '"') {
          t += '"';
          j += 2;
          continue;
        }
        break;
      }
      t += l.s[j++];
    }
    l.i = j + 1;
    return { t: "str", v: t };
  }
  const num = l.casa(l.modo.decimal === "," ? /(?:\d+(?:,\d*)?|,\d+)(?:[eE][+-]?\d+)?/ : /(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/);
  // um número só vale se não for o começo de uma referência (A1) nem de uma linha inteira (1:1)
  if (num && !l.casa(/\d+:\d+/)) {
    l.i += num[0].length;
    return { t: "num", v: Number(num[0].replace(",", ".")) };
  }
  const er = l.casa(/#(?:N\/A|VALUE!|REF!|DIV\/0!|NAME\?|NUM!|NULL!|N\/D|VALOR!|NOME\?|NÚM!)/i);
  if (er) {
    l.i += er[0].length;
    return { t: "err", v: er[0].toUpperCase() };
  }
  // [planilha!] referência ou intervalo
  const aba = l.casa(/(?:'((?:[^']|'')+)'|([A-Za-zÀ-ÿ_][\wÀ-ÿ.]*))!/);
  let nomeAba: string | null = null;
  const ini = l.i;
  if (aba) {
    nomeAba = (aba[1] !== undefined ? aba[1].replace(/''/g, "'") : aba[2]) ?? null;
    l.i += aba[0].length;
  }
  const colInt = l.casa(/(\$?[A-Za-z]{1,3}):(\$?[A-Za-z]{1,3})(?![\w(])/);
  if (colInt) {
    const a = ponto(`${colInt[1]}1`);
    const b = ponto(`${colInt[2]}1`);
    if (a && b) {
      l.i += colInt[0].length;
      return { t: "range", aba: nomeAba, a: { ...a, l: 0, absL: true }, b: { ...b, l: LIM_L, absL: true } };
    }
  }
  const linInt = l.casa(/(\$?\d+):(\$?\d+)(?![\w(])/);
  if (linInt) {
    l.i += linInt[0].length;
    return { t: "range", aba: nomeAba, a: { l: Number(linInt[1]!.replace("$", "")) - 1, c: 0, absL: linInt[1]!.startsWith("$"), absC: true }, b: { l: Number(linInt[2]!.replace("$", "")) - 1, c: LIM_C, absL: linInt[2]!.startsWith("$"), absC: true } };
  }
  const celula = l.casa(/\$?[A-Za-z]{1,3}\$?\d+(?![\w(.[])/);
  if (celula) {
    const a = ponto(celula[0]);
    if (a) {
      l.i += celula[0].length;
      if (l.prox() === ":") {
        const seg = l.casa(/:(\$?[A-Za-z]{1,3}\$?\d+)(?![\w(.])/);
        const b = seg ? ponto(seg[1]!) : null;
        if (seg && b) {
          l.i += seg[0].length;
          return { t: "range", aba: nomeAba, a, b };
        }
      }
      const ref: Nodo = { t: "ref", aba: nomeAba, p: a };
      // A1#: o resultado espalhado inteiro de A1; no arquivo é _xlfn.ANCHORARRAY(A1)
      if (l.prox() === "#") {
        l.i++;
        return { t: "fn", nome: "ANCHORARRAY", args: [ref], orig: undefined, levanta: undefined };
      }
      return ref;
    }
  }
  if (aba) throw new ErroDeSintaxe(`Referência inválida depois de ${l.s.slice(ini, l.i)}`);
  if (c === "[") return parseTabelaRef(l, null);
  const id = l.casa(/[A-Za-zÀ-ÿ_][\wÀ-ÿ.]*/);
  if (id) {
    l.i += id[0].length;
    if (l.prox() === "[") return parseTabelaRef(l, id[0]);
    if (l.prox() === "(") {
      l.i++;
      const nome = nomeEmIngles(id[0]);
      const args = parseArgs(l);
      return { t: "fn", nome, args, orig: l.comLocais || !conhecida(nome) ? id[0] : undefined, levanta: undefined };
    }
    const n = nomeEmIngles(id[0]);
    if (n === "TRUE") return { t: "bool", v: true };
    if (n === "FALSE") return { t: "bool", v: false };
    return { t: "nome", nome: id[0].replace(PREFIXO_LOCAL, "") };
  }
  throw new ErroDeSintaxe(`Caractere inesperado "${c}" na posição ${l.i}`);
}

/** Lê uma fórmula (sem o "="). Lança ErroDeSintaxe se estiver mal formada. */
export function analisar(texto: string, modo: Modo = MODO_ARQUIVO): Nodo {
  const l = new Leitor(texto, modo);
  const n = parseExpr(l);
  l.esp();
  if (l.i < texto.length) throw new ErroDeSintaxe(`Sobrou "${texto.slice(l.i)}"`);
  if (l.comLocais) marcarLocais(n, SEM_LOCAIS);
  return n;
}

/** O arquivo do Excel escreve `_xlpm.x` nas variáveis de LET/LAMBDA e `_xleta.SUM` na função passada pelo nome. */
const PREFIXO_LOCAL = /^_xlpm\./i;
const PREFIXO_ETA = /^_xleta\./i;
const SEM_LOCAIS: ReadonlySet<string> = new Set();
/** Recebem uma função como último argumento. */
const RECEBE_FUNCAO = new Set(["MAP", "REDUCE", "SCAN", "BYROW", "BYCOL", "MAKEARRAY"]);
/** Recebem a função num argumento do meio: GROUPBY(linhas, valores, SOMA, …), PIVOTBY(linhas, colunas, valores, SOMA, …). */
const FUNCAO_NO_ARGUMENTO: Readonly<Record<string, number>> = { GROUPBY: 2, PIVOTBY: 3 };
const conhecida = (nome: string): boolean => Object.prototype.hasOwnProperty.call(FUNCOES, nome);

/** Depois de ler: diz quais nomes são variáveis (LET, LAMBDA) e tira o `orig` das funções conhecidas. */
function marcarLocais(n: Nodo, escopo: ReadonlySet<string>): void {
  const declarar = (x: Nodo, em: Set<string>): void => {
    if (x.t !== "nome") throw new ErroDeSintaxe("LET e LAMBDA esperam um nome de variável");
    x.local = true;
    em.add(x.nome.toLowerCase());
  };
  switch (n.t) {
    case "nome":
      if (escopo.has(n.nome.toLowerCase())) n.local = true;
      return;
    case "un": case "pct": return marcarLocais(n.x, escopo);
    case "bin":
      marcarLocais(n.a, escopo);
      marcarLocais(n.b, escopo);
      return;
    case "chamar":
      marcarLocais(n.f, escopo);
      for (const a of n.args) marcarLocais(a, escopo);
      return;
    case "fn": {
      const escrito = (n.orig ?? n.nome).replace(PREFIXO_LOCAL, "");
      if (escopo.has(escrito.toLowerCase())) {
        n.local = true;
        n.orig = escrito;
      } else if (conhecida(n.nome)) n.orig = undefined;
      if (!n.local && n.nome === "LET") {
        if (n.args.length < 3 || n.args.length % 2 === 0) throw new ErroDeSintaxe("LET espera pares de nome e valor e, no fim, o cálculo");
        const dentro = new Set(escopo);
        for (let i = 0; i + 1 < n.args.length; i += 2) {
          marcarLocais(n.args[i + 1]!, dentro);
          declarar(n.args[i]!, dentro);
        }
        marcarLocais(n.args[n.args.length - 1]!, dentro);
        return;
      }
      if (!n.local && n.nome === "LAMBDA") {
        if (!n.args.length) throw new ErroDeSintaxe("LAMBDA espera o cálculo");
        const dentro = new Set(escopo);
        // [b]: parâmetro opcional (lido como referência de tabela sem nome); depois dele, todos são.
        let opcionais = false;
        n.args.forEach((a, i) => {
          if (i === n.args.length - 1) return;
          if (a.t === "tabelaRef" && a.nome === null && !a.esp.length && a.cols && a.cols[0] === a.cols[1]) {
            n.args[i] = { t: "nome", nome: a.cols[0].replace(PREFIXO_LOCAL, ""), opcional: true };
            opcionais = true;
          } else if (opcionais) throw new ErroDeSintaxe("Depois de um parâmetro opcional ([x]), os seguintes também precisam ser opcionais");
        });
        for (const a of n.args.slice(0, -1)) declarar(a, dentro);
        marcarLocais(n.args[n.args.length - 1]!, dentro);
        return;
      }
      for (const a of n.args) marcarLocais(a, escopo);
      const posicao = FUNCAO_NO_ARGUMENTO[n.nome];
      const ultimo = posicao !== undefined ? n.args[posicao] : n.args[n.args.length - 1];
      if (!n.local && (RECEBE_FUNCAO.has(n.nome) || posicao !== undefined) && ultimo?.t === "nome" && !ultimo.local) {
        const nome = ultimo.nome.replace(PREFIXO_ETA, "");
        if (conhecida(nomeEmIngles(nome))) {
          ultimo.nome = nome;
          ultimo.eta = nomeEmIngles(nome);
        }
      }
      return;
    }
    default:
  }
}

// ------------------------------------------------------------------ árvore -> texto

const prec = (op: string): number => NIVEIS.findIndex((n) => n.includes(op));

function refTexto(p: Ponto): string {
  return `${p.absC ? "$" : ""}${indiceParaColuna(p.c)}${p.absL ? "$" : ""}${p.l + 1}`;
}
const abaTexto = (a: string | null): string => (a === null ? "" : /^[A-Za-z_][\w.]*$/.test(a) ? `${a}!` : `'${a.replace(/'/g, "''")}'!`);

/** `nomes`: "en" é a forma do arquivo (com os prefixos _xlfn. e _xlpm.); "pt" e "tela" são o que a pessoa vê. */
export function paraTexto(n: Nodo, modo: Modo = MODO_ARQUIVO, nomes: "en" | "pt" | "tela" = "en", pai = -1): string {
  const rec = (x: Nodo, p = -1): string => paraTexto(x, modo, nomes, p);
  switch (n.t) {
    case "num": return String(n.v).replace(".", modo.decimal);
    case "str": return `"${n.v.replace(/"/g, '""')}"`;
    case "bool": return nomes === "pt" ? (n.v ? "VERDADEIRO" : "FALSO") : n.v ? "TRUE" : "FALSE";
    case "err": return n.v;
    case "vazio": return "";
    case "tabelaRef": return textoTabelaRef(n, modo.sep);
    case "nome":
      if (n.eta) return nomes === "pt" ? (EN_PARA_PT[n.eta] ?? n.eta) : nomes === "en" ? `_xleta.${n.eta}` : n.eta;
      if (n.opcional) return `[${n.local && nomes === "en" ? `_xlpm.${n.nome}` : n.nome}]`;
      return n.local && nomes === "en" ? `_xlpm.${n.nome}` : n.nome;
    case "valor": throw new Error("valor de cálculo não tem texto");
    case "chamar": return `${rec(n.f)}(${n.args.map((a) => rec(a)).join(modo.sep)})`;
    case "matriz": {
      const sepCol = modo.decimal === "," ? "\\" : ",";
      const el = (x: number | string | boolean | { erro: string }): string =>
        typeof x === "object" ? x.erro : paraTexto(typeof x === "number" ? { t: "num", v: x } : typeof x === "string" ? { t: "str", v: x } : { t: "bool", v: x }, modo, nomes);
      return `{${n.v.map((linha) => linha.map(el).join(sepCol)).join(";")}}`;
    }
    case "ref": return abaTexto(n.aba) + refTexto(n.p);
    case "range": {
      if (n.a.l === 0 && n.b.l === LIM_L) return `${abaTexto(n.aba)}${n.a.absC ? "$" : ""}${indiceParaColuna(n.a.c)}:${n.b.absC ? "$" : ""}${indiceParaColuna(n.b.c)}`;
      if (n.a.c === 0 && n.b.c === LIM_C) return `${abaTexto(n.aba)}${n.a.absL ? "$" : ""}${n.a.l + 1}:${n.b.absL ? "$" : ""}${n.b.l + 1}`;
      return `${abaTexto(n.aba)}${refTexto(n.a)}:${refTexto(n.b)}`;
    }
    case "un": return `${n.op}${rec(n.x, 9)}`;
    case "pct": return `${rec(n.x, 9)}%`;
    case "fn": {
      // na tela, A1# e @x; no arquivo ficam _xlfn.ANCHORARRAY(A1) e _xlfn.SINGLE(x)
      if (!n.local && !n.orig && nomes !== "en" && n.args.length === 1) {
        if (n.nome === "ANCHORARRAY" && n.args[0]!.t === "ref") return `${rec(n.args[0]!)}#`;
        if (n.nome === "SINGLE") return `@${rec(n.args[0]!, 9)}`;
      }
      const nome = n.local
        ? `${nomes === "en" ? "_xlpm." : ""}${n.orig}`
        : (n.orig ?? (nomes === "pt" ? (EN_PARA_PT[n.nome] ?? n.nome) : nomes === "tela" ? n.nome : COM_XLWS.has(n.nome) ? `_xlfn._xlws.${n.nome}` : COM_PREFIXO.has(n.nome) ? `_xlfn.${n.nome}` : n.nome));
      return `${nome}(${n.args.map((a) => rec(a)).join(modo.sep)})`;
    }
    case "bin": {
      const p = prec(n.op);
      const s = `${rec(n.a, p)}${n.op}${rec(n.b, p + 1)}`;
      return p < pai ? `(${s})` : s;
    }
  }
}

/** Fórmula guardada no arquivo (inglês) -> o que se mostra ao editar (idioma da região). */
export function formulaParaTela(formula: string, r: Regiao): string {
  try {
    return paraTexto(analisar(formula), modoDaRegiao(r), r.decimal === "," ? "pt" : "tela");
  } catch {
    return formula;
  }
}

/** O que a pessoa digitou (sem "=") -> forma guardada. Devolve null se estiver mal formada. */
export function formulaDeTela(texto: string, r: Regiao): string | null {
  try {
    return paraTexto(analisar(texto, modoDaRegiao(r)));
  } catch {
    return null;
  }
}

// ------------------------------------------------------------------ ajuste de referências (inserir/excluir)

/** Reescreve as referências de uma fórmula quando linhas/colunas de `abaAlvo` são inseridas ou excluídas. */
export function deslocarReferencias(formula: string, abaDaFormula: string, abaAlvo: string, eixo: "l" | "c", em: number, n: number, modo: "inserir" | "excluir"): string {
  let ast: Nodo;
  try {
    ast = analisar(formula);
  } catch {
    return formula;
  }
  const mapa = (i: number): number => (modo === "inserir" ? (i >= em ? i + n : i) : i < em ? i : i >= em + n ? i - n : -1);
  const visita = (x: Nodo): Nodo => {
    switch (x.t) {
      case "ref": {
        if ((x.aba ?? abaDaFormula) !== abaAlvo) return x;
        const j = mapa(x.p[eixo]);
        return j < 0 ? { t: "err", v: "#REF!" } : { ...x, p: { ...x.p, [eixo]: j } };
      }
      case "range": {
        if ((x.aba ?? abaDaFormula) !== abaAlvo) return x;
        const ini = x.a[eixo];
        const fim = x.b[eixo];
        let ni: number;
        let nf: number;
        if (modo === "inserir") {
          ni = ini >= em ? ini + n : ini;
          nf = fim >= em ? Math.min(fim + n, eixo === "l" ? LIM_L : LIM_C) : fim;
        } else {
          ni = ini < em ? ini : ini >= em + n ? ini - n : em;
          nf = fim < em ? fim : fim >= em + n ? fim - n : em - 1;
          if (nf < ni) return { t: "err", v: "#REF!" };
        }
        return { ...x, a: { ...x.a, [eixo]: ni }, b: { ...x.b, [eixo]: nf } };
      }
      default: return mapearFilhos(x, visita);
    }
  };
  return paraTexto(visita(ast));
}

/** Cópia do nó com `f` aplicada a cada filho direto. */
function mapearFilhos(n: Nodo, f: (x: Nodo) => Nodo): Nodo {
  switch (n.t) {
    case "un": case "pct": return { ...n, x: f(n.x) };
    case "bin": return { ...n, a: f(n.a), b: f(n.b) };
    case "fn": return { ...n, args: n.args.map(f) };
    case "chamar": return { ...n, f: f(n.f), args: n.args.map(f) };
    default: return n;
  }
}

/** Aplica `f` a cada referência da árvore. */
function mapearRefs(n: Nodo, f: (x: Extract<Nodo, { t: "ref" | "range" }>) => Nodo): Nodo {
  return n.t === "ref" || n.t === "range" ? f(n) : mapearFilhos(n, (x) => mapearRefs(x, f));
}

/** Move as referências relativas (sem $), como o Excel ao copiar ou arrastar uma fórmula. */
export function deslocarRelativas(n: Nodo, dl: number, dc: number): Nodo {
  return mapearRefs(n, (x) => {
    // coluna inteira (A:A) não anda para baixo, nem linha inteira (1:1) para o lado
    const colunaInteira = x.t === "range" && x.a.l === 0 && x.b.l === LIM_L;
    const linhaInteira = x.t === "range" && x.a.c === 0 && x.b.c === LIM_C;
    const ponto = (p: Ponto): Ponto => ({ ...p, l: p.absL || colunaInteira ? p.l : p.l + dl, c: p.absC || linhaInteira ? p.c : p.c + dc });
    const fora = (p: Ponto): boolean => p.l < 0 || p.c < 0 || p.l > LIM_L || p.c > LIM_C;
    if (x.t === "ref") {
      const p = ponto(x.p);
      return fora(p) ? { t: "err", v: "#REF!" } : { ...x, p };
    }
    const a = ponto(x.a);
    const b = ponto(x.b);
    return fora(a) || fora(b) ? { t: "err", v: "#REF!" } : { ...x, a, b };
  });
}

export function copiarFormula(formula: string, dl: number, dc: number): string {
  try {
    return paraTexto(deslocarRelativas(analisar(formula), dl, dc));
  } catch {
    return formula;
  }
}

/** Ajusta as referências quando uma aba é renomeada (`para`) ou excluída (`para` null vira #REF!). */
export function renomearAbaNaFormula(formula: string, de: string, para: string | null): string {
  let n: Nodo;
  try {
    n = analisar(formula);
  } catch {
    return formula;
  }
  let mudou = false;
  const novo = mapearRefs(n, (x) => {
    if (x.aba === null || x.aba.toLowerCase() !== de.toLowerCase()) return x;
    mudou = true;
    return para === null ? { t: "err", v: "#REF!" } : { ...x, aba: para };
  });
  return mudou ? paraTexto(novo) : formula;
}

/** Troca o nome definido `de` por `para` dentro de uma fórmula (só o uso do nome, nunca texto ou funções). */
export function renomearNomeNaFormula(formula: string, de: string, para: string): string {
  let n: Nodo;
  try {
    n = analisar(formula);
  } catch {
    return formula;
  }
  let mudou = false;
  const v = (x: Nodo): Nodo => {
    if (x.t === "nome") {
      if (x.local || x.nome.toLowerCase() !== de.toLowerCase()) return x;
      mudou = true;
      return { ...x, nome: para };
    }
    // nome definido com LAMBDA, usado como função: =Dobro(A1)
    if (x.t === "fn" && !x.local && x.orig?.toLowerCase() === de.toLowerCase()) {
      mudou = true;
      return mapearFilhos({ ...x, orig: para }, v);
    }
    return mapearFilhos(x, v);
  };
  const novo = v(n);
  return mudou ? paraTexto(novo) : formula;
}

// ------------------------------------------------------------------ cálculo

class NaoSuportada extends Error {}

export interface Contexto {
  p: Planilha;
  aba: number;
  regiao: Regiao;
  agora: Date;
  valorDe(aba: number, l: number, c: number): Escalar;
  /** Onde está a fórmula que se avalia (para "esta linha" nas referências de tabela). */
  l?: number | undefined;
  c?: number | undefined;
  /** Variáveis de LET e parâmetros de LAMBDA visíveis aqui (a mais recente primeiro). */
  locais?: Local | undefined;
}

/** Função criada por LAMBDA (ou passada pelo nome), com as variáveis de onde foi criada. */
/** `obrigatorios`: quantos parâmetros do começo não podem faltar (os outros são [opcionais]). */
type Funcao = { params: string[]; obrigatorios: number; corpo: Nodo; ctx: Contexto } | { nativa: string };
interface Local {
  nome: string;
  v: V;
  f?: Funcao | undefined;
  /** De onde veio o valor: LINS, DESLOC… precisam da referência, não só do valor. */
  no?: Nodo | undefined;
  ctx?: Contexto | undefined;
  /** Parâmetro [opcional] que não veio (ou veio vazio): vale vazio e ISOMITTED dá VERDADEIRO. */
  omitido?: true;
  pai: Local | undefined;
}

const ehErro = (x: unknown): x is ErroF => x instanceof ErroF;
const ehMatriz = (x: V): x is Escalar[][] => Array.isArray(x);
const primeiro = (x: V): Escalar => (ehMatriz(x) ? (x[0]?.[0] ?? null) : x);

function paraNumero(x: V): number | ErroF {
  const v = primeiro(x);
  if (ehErro(v)) return v;
  if (v === null) return 0;
  if (typeof v === "number") return v;
  if (typeof v === "boolean") return v ? 1 : 0;
  const t = v.trim().replace(",", ".");
  if (t !== "" && /^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?%?$/i.test(t)) return t.endsWith("%") ? Number(t.slice(0, -1)) / 100 : Number(t);
  return E.VALUE;
}

function paraTextoV(x: V, r: Regiao): string | ErroF {
  const v = primeiro(x);
  if (ehErro(v)) return v;
  if (v === null) return "";
  if (typeof v === "number") return formatarValor(v, "General", r);
  if (typeof v === "boolean") return r.decimal === "," ? (v ? "VERDADEIRO" : "FALSO") : v ? "TRUE" : "FALSE";
  return v;
}

function paraBool(x: V): boolean | ErroF {
  const v = primeiro(x);
  if (ehErro(v)) return v;
  if (v === null) return false;
  if (typeof v === "boolean") return v;
  if (typeof v === "number") return v !== 0;
  const u = semAcento(v);
  if (u === "TRUE" || u === "VERDADEIRO") return true;
  if (u === "FALSE" || u === "FALSO") return false;
  return E.VALUE;
}

const ordemTipo = (v: Escalar): number => (typeof v === "number" || v === null ? 0 : typeof v === "string" ? 1 : 2);

function comparar(a: Escalar, b: Escalar): number {
  const va = a === null ? (typeof b === "string" ? "" : 0) : a;
  const vb = b === null ? (typeof a === "string" ? "" : 0) : b;
  const ta = ordemTipo(va as Escalar);
  const tb = ordemTipo(vb as Escalar);
  if (ta !== tb) return ta - tb;
  if (typeof va === "string" && typeof vb === "string") return va.localeCompare(vb, "pt-BR", { sensitivity: "base" });
  return Number(va) - Number(vb);
}

function achatar(x: V): Escalar[] {
  return ehMatriz(x) ? x.flat() : [x];
}

function mapear(x: V, y: V, f: (a: Escalar, b: Escalar) => Escalar): V {
  if (!ehMatriz(x) && !ehMatriz(y)) return f(x, y);
  const lx = ehMatriz(x) ? x.length : 1;
  const ly = ehMatriz(y) ? y.length : 1;
  const cx = ehMatriz(x) ? (x[0]?.length ?? 0) : 1;
  const cy = ehMatriz(y) ? (y[0]?.length ?? 0) : 1;
  const nl = Math.max(lx, ly);
  const nc = Math.max(cx, cy);
  const pega = (m: V, l: number, c: number, nlm: number, ncm: number): Escalar => (ehMatriz(m) ? (m[nlm === 1 ? 0 : l]?.[ncm === 1 ? 0 : c] ?? E.NA) : m);
  const out: Escalar[][] = [];
  for (let l = 0; l < nl; l++) {
    const linha: Escalar[] = [];
    for (let c = 0; c < nc; c++) linha.push(f(pega(x, l, c, lx, cx), pega(y, l, c, ly, cy)));
    out.push(linha);
  }
  return out;
}

function operar(op: string, x: V, y: V, r: Regiao): V {
  return mapear(x, y, (a, b) => {
    if (ehErro(a)) return a;
    if (ehErro(b)) return b;
    if (op === "&") {
      const ta = paraTextoV(a, r);
      const tb = paraTextoV(b, r);
      return ehErro(ta) ? ta : ehErro(tb) ? tb : ta + tb;
    }
    if (["=", "<>", "<", ">", "<=", ">="].includes(op)) {
      const k = comparar(a, b);
      return op === "=" ? k === 0 : op === "<>" ? k !== 0 : op === "<" ? k < 0 : op === ">" ? k > 0 : op === "<=" ? k <= 0 : k >= 0;
    }
    const na = paraNumero(a);
    const nb = paraNumero(b);
    if (ehErro(na)) return na;
    if (ehErro(nb)) return nb;
    switch (op) {
      case "+": return na + nb;
      case "-": return na - nb;
      case "*": return na * nb;
      case "/": return nb === 0 ? E.DIV0 : na / nb;
      default: {
        const p = Math.pow(na, nb);
        return Number.isFinite(p) ? p : E.NUM;
      }
    }
  });
}

// critérios de SOMASE / CONT.SE ...
function criterio(c: Escalar): (v: Escalar) => boolean {
  if (typeof c === "number") return (v) => typeof v === "number" && v === c;
  if (typeof c === "boolean") return (v) => v === c;
  if (c === null) return (v) => v === null || v === "";
  if (ehErro(c)) return (v) => ehErro(v) && v.codigo === c.codigo;
  const m = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/.exec(c)!;
  const op = m[1] ?? "=";
  const resto = m[2]!;
  const n = Number(resto.replace(",", "."));
  const numerico = resto.trim() !== "" && Number.isFinite(n);
  if (numerico) {
    return (v) => {
      const x = typeof v === "number" ? v : null;
      if (x === null) return op === "<>";
      return op === "=" ? x === n : op === "<>" ? x !== n : op === "<" ? x < n : op === ">" ? x > n : op === "<=" ? x <= n : x >= n;
    };
  }
  const re = new RegExp(`^${resto.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/~\*/g, "\u0001").replace(/~\?/g, "\u0002").replace(/\*/g, ".*").replace(/\?/g, ".").replace(/\u0001/g, "\\*").replace(/\u0002/g, "\\?")}$`, "i");
  if (op === "=" || op === "<>") {
    return (v) => {
      const t = v === null ? "" : typeof v === "string" ? v : null;
      const ok = t !== null && re.test(t);
      return op === "=" ? ok : !ok;
    };
  }
  return (v) => {
    if (typeof v !== "string") return false;
    const k = v.localeCompare(resto, "pt-BR", { sensitivity: "base" });
    return op === "<" ? k < 0 : op === ">" ? k > 0 : op === "<=" ? k <= 0 : k >= 0;
  };
}

type Fn = (a: Nodo[], c: Contexto) => V;

export function avaliar(n: Nodo, c: Contexto): V {
  const ev = (x: Nodo): V => avaliar(x, c);
  switch (n.t) {
    case "num": return n.v;
    case "str": return n.v;
    case "bool": return n.v;
    case "vazio": return null;
    case "tabelaRef": return avaliar(resolverTabelaRef(n, c), c);
    case "valor": return n.v;
    case "chamar": {
      const f = funcaoDe(n.f, c);
      return f ? aplicarNodos(f, n.args, c) : E.VALUE;
    }
    case "nome": {
      if (n.local) {
        const x = acharLocal(n.nome, c);
        return !x ? E.NAME : x.f ? E.CALC : x.v;
      }
      if (n.eta) return E.CALC;
      profundidadeDeNomes++;
      try {
        return avaliar(resolverNome(n, c), c);
      } finally {
        profundidadeDeNomes--;
      }
    }
    case "matriz": return n.v.map((linha) => linha.map((x) => (typeof x === "object" ? new ErroF(x.erro) : x)));
    case "err": return new ErroF(n.v === "#N/D" ? "#N/A" : n.v === "#VALOR!" ? "#VALUE!" : n.v === "#NOME?" ? "#NAME?" : n.v === "#NÚM!" ? "#NUM!" : n.v);
    case "ref": {
      const i = abaIndice(c, n.aba);
      return i < 0 ? E.REF : c.valorDe(i, n.p.l, n.p.c);
    }
    case "range": {
      const i = abaIndice(c, n.aba);
      if (i < 0) return E.REF;
      const aba = c.p.abas[i]!;
      const l1 = Math.min(n.a.l, n.b.l);
      const l2 = Math.min(Math.max(n.a.l, n.b.l), Math.max(l1, aba.linhas - 1));
      const c1 = Math.min(n.a.c, n.b.c);
      const c2 = Math.min(Math.max(n.a.c, n.b.c), Math.max(c1, aba.colunas - 1));
      const out: Escalar[][] = [];
      for (let l = l1; l <= l2; l++) {
        const linha: Escalar[] = [];
        for (let k = c1; k <= c2; k++) linha.push(c.valorDe(i, l, k));
        out.push(linha);
      }
      return out;
    }
    case "un": {
      const x = ev(n.x);
      return n.op === "+" ? x : mapear(x, 0, (a) => {
        const k = paraNumero(a);
        return ehErro(k) ? k : -k;
      });
    }
    case "pct": return mapear(ev(n.x), 0, (a) => {
      const k = paraNumero(a);
      return ehErro(k) ? k : k / 100;
    });
    case "bin": return operar(n.op, ev(n.a), ev(n.b), c.regiao);
    case "fn": {
      const f = n.local ? undefined : FUNCOES[n.nome];
      if (f) return (n.levanta ??= podeLevantar(n)) ? comLevantamento(n.nome, f, n.args, c) : f(n.args, c);
      const propria = funcaoDe({ t: "nome", nome: n.orig ?? n.nome, ...(n.local ? { local: true as const } : {}) }, c);
      if (propria) return aplicarNodos(propria, n.args, c);
      if (n.local) return E.VALUE;
      throw new NaoSuportada(n.nome);
    }
  }
}

// ---- LET, LAMBDA e as funções que recebem função

function acharLocal(nome: string, c: Contexto): Local | null {
  const alvo = nome.toLowerCase();
  for (let x = c.locais; x; x = x.pai) if (x.nome === alvo) return x;
  return null;
}

const tamanho = (v: V): number => (ehMatriz(v) ? v.length * (v[0]?.length ?? 0) : 1);
const valorNo = (v: V): Nodo => ({ t: "valor", v });

/** Limites do que uma fórmula pode chamar: recursão sem fim (ou que se multiplica) vira #NUM! em vez de travar a página. */
const MAX_PROFUNDIDADE = 400;
const MAX_CHAMADAS = 1_000_000;
let profundidadeDeChamadas = 0;
let chamadas = 0;

/** A função que o nó representa, ou null se ele é um valor comum. */
function funcaoDe(n: Nodo, c: Contexto): Funcao | null {
  if (n.t === "nome") {
    if (n.local) return acharLocal(n.nome, c)?.f ?? null;
    if (n.eta) return { nativa: n.eta };
    const alvo = resolverNome(n, c);
    // um nome não enxerga as variáveis de quem o chama
    return alvo.t === "fn" && alvo.nome === "LAMBDA" ? funcaoDe(alvo, { ...c, locais: undefined }) : null;
  }
  if (n.t === "fn" && !n.local && n.nome === "LAMBDA") {
    const params = n.args.slice(0, -1);
    const primeiroOpcional = params.findIndex((x) => x.t === "nome" && x.opcional);
    return {
      params: params.map((x) => (x.t === "nome" ? x.nome.toLowerCase() : "")),
      obrigatorios: primeiroOpcional < 0 ? params.length : primeiroOpcional,
      corpo: n.args[n.args.length - 1]!,
      ctx: c,
    };
  }
  if (n.t === "fn" && !n.local && n.nome === "LET" && n.args[n.args.length - 1]?.t === "fn" && (n.args[n.args.length - 1] as { nome: string }).nome === "LAMBDA") {
    return funcaoDe(n.args[n.args.length - 1]!, comVariaveis(n.args, c));
  }
  if (n.t === "chamar") {
    // LAMBDA(x,LAMBDA(y,x+y))(1)(2): a primeira chamada devolve outra função
    const f = funcaoDe(n.f, c);
    if (!f || "nativa" in f || f.corpo.t !== "fn" || f.corpo.nome !== "LAMBDA") return null;
    const valores = completarArgumentos(f, n.args.map((a) => variavel("", a, c)));
    return valores ? funcaoDe(f.corpo, ligarParametros(f, valores)) : null;
  }
  return null;
}

const variavel = (nome: string, n: Nodo, c: Contexto): Local => {
  const f = funcaoDe(n, c);
  return f ? { nome, v: null, f, pai: undefined } : { nome, v: avaliar(n, c), no: n, ctx: c, pai: undefined };
};

function comVariaveis(args: Nodo[], c: Contexto): Contexto {
  let ctx = c;
  for (let i = 0; i + 1 < args.length; i += 2) {
    const nome = args[i]!;
    ctx = { ...ctx, locais: { ...variavel(nome.t === "nome" ? nome.nome.toLowerCase() : "", args[i + 1]!, ctx), pai: ctx.locais } };
  }
  return ctx;
}

/**
 * Os argumentos de uma chamada, com os [opcionais] que faltaram (ou vieram vazios) marcados como
 * omitidos. null se falta um obrigatório ou sobra argumento (#VALUE!, como no Excel).
 */
function completarArgumentos(f: Extract<Funcao, { corpo: Nodo }>, valores: Local[]): Local[] | null {
  if (valores.length > f.params.length || valores.length < f.obrigatorios) return null;
  return f.params.map((_, i): Local => {
    const v = valores[i];
    const vazio = !v || (v.no?.t === "vazio" && !v.f);
    return i >= f.obrigatorios && vazio ? { nome: "", v: null, omitido: true, pai: undefined } : v!;
  });
}

function ligarParametros(f: Extract<Funcao, { corpo: Nodo }>, valores: Local[]): Contexto {
  let locais = f.ctx.locais;
  f.params.forEach((nome, i) => (locais = { ...valores[i]!, nome, pai: locais }));
  return { ...f.ctx, locais };
}

function aplicar(f: Funcao, valores: Local[], c: Contexto): V {
  if ("nativa" in f) return avaliar({ t: "fn", nome: f.nativa, args: valores.map((x) => valorNo(x.v)) }, c);
  const completos = completarArgumentos(f, valores);
  if (!completos) return E.VALUE;
  valores = completos;
  if (profundidadeDeChamadas >= MAX_PROFUNDIDADE || ++chamadas > MAX_CHAMADAS) return E.NUM;
  profundidadeDeChamadas++;
  try {
    return avaliar(f.corpo, ligarParametros(f, valores));
  } finally {
    profundidadeDeChamadas--;
  }
}
const aplicarNodos = (f: Funcao, args: Nodo[], c: Contexto): V => aplicar(f, args.map((a) => variavel("", a, c)), c);
const aplicarValores = (f: Funcao, vs: V[], c: Contexto): V => aplicar(f, vs.map((v) => ({ nome: "", v, pai: undefined })), c);
/** O resultado de cada item precisa ser um valor só (matriz dentro de matriz é #CALC!, como no Excel). */
const umValor = (v: V): Escalar => (tamanho(v) > 1 ? E.CALC : primeiro(v));

// ---- funções de um valor só recebendo uma matriz: calculam item a item

const TODOS = (): boolean => true;
const em = (...is: number[]) => (i: number): boolean => is.includes(i);
/** Quais argumentos de cada função são "um valor só". Se um deles vier como matriz, a função é repetida para cada item. */
const UM_VALOR = new Map<string, (i: number) => boolean>([
  ..."ABS SQRT EXP LN LOG10 LOG INT SIGN MOD POWER ROUND ROUNDUP ROUNDDOWN TRUNC CEILING FLOOR NOT COMBIN PERMUT SINH COSH TANH ASINH ACOSH ATANH RADIANS DEGREES SIN COS TAN ASIN ACOS ATAN ATAN2 MROUND EVEN ODD QUOTIENT FACT LEFT RIGHT MID LEN UPPER LOWER PROPER TRIM CONCATENATE SUBSTITUTE REPLACE FIND SEARCH REPT EXACT TEXT VALUE FIXED ISNUMBER ISTEXT ISBLANK ISERROR ISNA ISERR ISLOGICAL ISNONTEXT ISEVEN ISODD DATE YEAR MONTH DAY WEEKDAY EDATE EOMONTH DATEDIF DAYS HOUR MINUTE SECOND TIME DATEVALUE WEEKNUM ISOWEEKNUM CHAR UNICHAR CODE UNICODE CLEAN NUMBERVALUE TEXTBEFORE TEXTAFTER PMT FV PV NPER IPMT PPMT SLN SYD EFFECT NOMINAL RANDBETWEEN"
    .split(" ").map((n): [string, (i: number) => boolean] => [n, TODOS]),
  ..."MATCH XMATCH XLOOKUP RANK RANK.EQ RANK.AVG FORECAST FORECAST.LINEAR".split(" ").map((n): [string, (i: number) => boolean] => [n, em(0)]),
  ..."COUNTIF SUMIF AVERAGEIF LARGE SMALL PERCENTILE PERCENTILE.INC PERCENTILE.EXC QUARTILE QUARTILE.INC QUARTILE.EXC".split(" ").map((n): [string, (i: number) => boolean] => [n, em(1)]),
  ..."SUMIFS AVERAGEIFS MAXIFS MINIFS".split(" ").map((n): [string, (i: number) => boolean] => [n, (i) => i > 0 && i % 2 === 0]),
  ["COUNTIFS", (i) => i % 2 === 1],
  ["VLOOKUP", em(0, 2)],
  ["HLOOKUP", em(0, 2)],
  ["NETWORKDAYS", em(0, 1)],
  ["WORKDAY", em(0, 1)],
  ["INDEX", em(1, 2)],
]);
/** Escolhem entre os argumentos: só passam a item a item se a condição (estes argumentos) for uma matriz. */
const CONDICIONAIS = new Map<string, (i: number, n: number) => boolean>([
  ["IF", (i) => i === 0], ["IFERROR", (i) => i === 0], ["IFNA", (i) => i === 0], ["CHOOSE", (i) => i === 0],
  ["IFS", (i) => i % 2 === 0],
  ["SWITCH", (i, n) => i === 0 || (i % 2 === 1 && i + 1 < n)],
]);
const ehSimples = (n: Nodo): boolean => n.t === "num" || n.t === "str" || n.t === "bool" || n.t === "ref" || n.t === "vazio" || n.t === "err";

/** Algum argumento de "um valor só" pode vir como matriz? (Depende só da forma da fórmula: decidido uma vez por nó.) */
function podeLevantar(n: Extract<Nodo, { t: "fn" }>): boolean {
  const escolhe = CONDICIONAIS.get(n.nome);
  const um = escolhe ?? UM_VALOR.get(n.nome);
  return !!um && n.args.some((a, i) => um(i, n.args.length) && podeDarMatriz(a));
}

function comLevantamento(nome: string, f: Fn, args: Nodo[], c: Contexto): V {
  const escolhe = CONDICIONAIS.get(nome);
  const um = escolhe ? (i: number): boolean => escolhe(i, args.length) : UM_VALOR.get(nome)!;
  const prontos = args.map((a, i) => (um(i) && !ehSimples(a) ? valorNo(avaliar(a, c)) : a));
  const grande = (n: Nodo): boolean => n.t === "valor" && tamanho(n.v) > 1;
  if (!prontos.some((a, i) => um(i) && grande(a))) return f(prontos, c);
  // numa escolha, os resultados também podem ser matrizes e andam junto com a condição
  const cheios = escolhe ? prontos.map((a) => (ehSimples(a) || a.t === "valor" ? a : valorNo(avaliar(a, c)))) : prontos;
  const anda = cheios.map((a, i) => (escolhe || um(i)) && grande(a));
  let filas = 1;
  let cols = 1;
  cheios.forEach((a, i) => {
    if (!anda[i]) return;
    const m = (a as { v: Escalar[][] }).v;
    filas = Math.max(filas, m.length);
    cols = Math.max(cols, m[0]!.length);
  });
  if (filas * cols > MAX_ITENS) return E.NUM;
  return Array.from({ length: filas }, (_, l) => Array.from({ length: cols }, (_, k) => primeiro(f(cheios.map((a, i) => {
    if (!anda[i]) return a;
    const m = (a as { v: Escalar[][] }).v;
    const linha = m[m.length === 1 ? 0 : l];
    return valorNo(linha ? (linha.length === 1 ? linha[0]! : k < linha.length ? linha[k]! : E.NA) : E.NA);
  }), c))));
}
const MAX_ITENS = 1_000_000;

/**
 * A fórmula pode devolver mais de um valor? Só olha a forma dela; na dúvida, sim.
 * `nomes`: o que dizer de um nome definido (não se sabe para onde aponta).
 */
export function podeDarMatriz(n: Nodo, nomes = true, locais: ReadonlyMap<string, boolean> = new Map()): boolean {
  const v = (x: Nodo | undefined): boolean => !!x && podeDarMatriz(x, nomes, locais);
  switch (n.t) {
    case "range": case "matriz": return true;
    case "valor": return tamanho(n.v) > 1;
    case "tabelaRef": return !(n.esp.includes("#this row") && (!n.cols || n.cols[0] === n.cols[1]));
    case "nome": return n.local ? (locais.get(n.nome.toLowerCase()) ?? true) : nomes;
    case "un": case "pct": return v(n.x);
    case "bin": return v(n.a) || v(n.b);
    case "chamar": return true;
    case "fn": {
      if (n.local) return true;
      if (n.orig) return nomes;
      if (n.nome === "LET") {
        const dentro = new Map(locais);
        for (let i = 0; i + 1 < n.args.length; i += 2) {
          const x = n.args[i]!;
          if (x.t === "nome") dentro.set(x.nome.toLowerCase(), podeDarMatriz(n.args[i + 1]!, nomes, dentro));
        }
        return podeDarMatriz(n.args[n.args.length - 1]!, nomes, dentro);
      }
      if (n.nome === "INDEX") return n.args.slice(1).some((a) => v(a) || a.t === "vazio" || (a.t === "num" && a.v === 0)) || n.args.length < 2;
      if (n.nome === "XLOOKUP") {
        const ret = n.args[2];
        return v(n.args[0]) || (ret?.t === "range" ? ret.a.c !== ret.b.c && ret.a.l !== ret.b.l : !!ret && ret.t !== "ref");
      }
      if (n.nome === "ROW" || n.nome === "COLUMN") return v(n.args[0]);
      if (RAIZ_DERRAMA.has(n.nome) || n.nome === "OFFSET" || n.nome === "INDIRECT") return true;
      if (CONDICIONAIS.has(n.nome)) return n.args.some(v);
      const um = UM_VALOR.get(n.nome);
      return !!um && n.args.some((a, i) => um(i) && v(a));
    }
    default: return false;
  }
}

/** A fórmula digitada agora se espalha se der uma matriz (`Celula.dinamica`)? */
export function formulaPodeEspalhar(formula: string): boolean {
  try {
    return podeDarMatriz(analisar(formula));
  } catch {
    return false;
  }
}

/** Ao gravar uma dinâmica que hoje dá um valor só: precisa da marca do Excel 365 para continuar dinâmica? */
export function precisaDeMarcaDinamica(formula: string): boolean {
  try {
    return podeDarMatriz(analisar(formula), false);
  } catch {
    return false;
  }
}

/**
 * Fórmula comum de um arquivo antigo (sem a marca de dinâmica): onde se espera um valor, o intervalo vale pela célula
 * da mesma linha ou coluna da fórmula, como o Excel sempre fez (`=A1:A9*2` em C5 usa A5).
 */
function intersetar(n: Nodo, l: number, c: number): Nodo {
  const v = (x: Nodo): Nodo => intersetar(x, l, c);
  switch (n.t) {
    case "range": {
      const [l1, l2, c1, c2] = [Math.min(n.a.l, n.b.l), Math.max(n.a.l, n.b.l), Math.min(n.a.c, n.b.c), Math.max(n.a.c, n.b.c)];
      const li = l1 === l2 ? l1 : c1 === c2 && l >= l1 && l <= l2 ? l : -1;
      const ci = c1 === c2 ? c1 : l1 === l2 && c >= c1 && c <= c2 ? c : -1;
      return li < 0 || ci < 0 ? { t: "err", v: "#VALUE!" } : { t: "ref", aba: n.aba, p: { l: li, c: ci, absL: true, absC: true } };
    }
    case "un": case "pct": case "bin": return mapearFilhos(n, v);
    case "fn": {
      const um = CONDICIONAIS.has(n.nome) ? TODOS : n.local ? undefined : UM_VALOR.get(n.nome);
      return um ? { ...n, args: n.args.map((a, i) => (um(i) ? v(a) : a)) } : n;
    }
    default: return n;
  }
}

function abaIndice(c: Contexto, nome: string | null): number {
  if (nome === null) return c.aba;
  return c.p.abas.findIndex((a) => a.nome.toLowerCase() === nome.toLowerCase());
}

// ---- funções

const forte = (f: (v: V[], c: Contexto) => V): Fn => (a, c) => f(a.map((x) => avaliar(x, c)), c);
const numeros = (vs: V[], contarTexto = false): number[] | ErroF => {
  const out: number[] = [];
  for (const v of vs) {
    for (const x of achatar(v)) {
      if (ehErro(x)) return x;
      if (typeof x === "number") out.push(x);
      else if (!ehMatriz(v) && contarTexto) {
        const k = paraNumero(x);
        if (ehErro(k)) return k;
        out.push(k);
      }
    }
  }
  return out;
};
const comNum = (f: (n: number[]) => V, contarTexto = true): Fn => forte((vs) => {
  const n = numeros(vs, contarTexto);
  return ehErro(n) ? n : f(n);
});
const um = (f: (x: number) => number | ErroF): Fn => forte(([a]) => {
  const x = paraNumero(a ?? null);
  if (ehErro(x)) return x;
  const r = f(x);
  return typeof r === "number" && !Number.isFinite(r) ? E.NUM : r;
});
const dois = (f: (x: number, y: number) => number | ErroF): Fn => forte(([a, b]) => {
  const x = paraNumero(a ?? null);
  const y = paraNumero(b ?? null);
  if (ehErro(x)) return x;
  if (ehErro(y)) return y;
  const r = f(x, y);
  return typeof r === "number" && !Number.isFinite(r) ? E.NUM : r;
});
const arred = (x: number, d: number, modo: "r" | "c" | "b"): number => {
  const k = Math.pow(10, d);
  const y = x * k;
  const v = modo === "r" ? Math.sign(y) * Math.round(Math.abs(y) + 1e-9) : modo === "c" ? Math.sign(y) * Math.ceil(Math.abs(y) - 1e-9) : Math.sign(y) * Math.floor(Math.abs(y) + 1e-9);
  return v / k;
};
const texto1 = (f: (t: string, c: Contexto) => V): Fn => (a, c) => {
  const t = paraTextoV(avaliar(a[0] ?? { t: "vazio" }, c), c.regiao);
  return ehErro(t) ? t : f(t, c);
};
const matriz = (x: V): Escalar[][] => (ehMatriz(x) ? x : [[x]]);

function condicoes(args: V[], ini: number): Array<(l: number, k: number) => boolean> | ErroF {
  const out: Array<(l: number, k: number) => boolean> = [];
  for (let i = ini; i + 1 < args.length; i += 2) {
    const m = matriz(args[i]!);
    const f = criterio(primeiro(args[i + 1]!));
    out.push((l, k) => f(m[l]?.[k] ?? null));
  }
  return out;
}

function procurar(alvo: Escalar, lista: Escalar[], tipo: number): number {
  if (tipo === 0) {
    const i = lista.findIndex((x) => x !== null && typeof x === typeof alvo && comparar(x, alvo) === 0);
    if (i >= 0) return i;
    return typeof alvo === "string" && /[*?]/.test(alvo) ? lista.findIndex((x) => typeof x === "string" && criterio(alvo)(x)) : -1;
  }
  let achou = -1;
  for (let i = 0; i < lista.length; i++) {
    const x = lista[i]!;
    if (x === null || typeof x !== typeof alvo) continue;
    const k = comparar(x, alvo);
    if (tipo > 0 ? k <= 0 : k >= 0) achou = i;
    else break;
  }
  return achou;
}

function variancia(n: number[], amostra: boolean): number | ErroF {
  if (n.length < (amostra ? 2 : 1)) return E.DIV0;
  const m = n.reduce((s, x) => s + x, 0) / n.length;
  return n.reduce((s, x) => s + (x - m) ** 2, 0) / (n.length - (amostra ? 1 : 0));
}
function desvio(n: number[], amostra: boolean): number | ErroF {
  const v = variancia(n, amostra);
  return ehErro(v) ? v : Math.sqrt(v);
}

// ---- apoio das funções novas

/** Valores numéricos de `alvo` nas posições em que todas as condições (pares intervalo, critério) valem. */
function agregarSe(alvo: V | undefined, resto: V[]): number[] | ErroF {
  const cs = condicoes(resto, 0);
  if (ehErro(cs)) return cs;
  const m = matriz(alvo ?? null);
  const r: number[] = [];
  m.forEach((linha, l) => linha.forEach((y, k) => {
    if (typeof y === "number" && cs.every((f) => f(l, k))) r.push(y);
  }));
  return r;
}

function somarMeses(serial: number, meses: number, fimDoMes: boolean): number | ErroF {
  const d = dataDeSerial(serial);
  const ano = d.getUTCFullYear();
  const mes = d.getUTCMonth() + Math.trunc(meses);
  const ultimo = new Date(Date.UTC(ano, mes + 1, 0)).getUTCDate();
  const alvo = new Date(Date.UTC(ano, mes, fimDoMes ? ultimo : Math.min(d.getUTCDate(), ultimo)));
  return serialDeData(alvo.getUTCFullYear(), alvo.getUTCMonth() + 1, alvo.getUTCDate()) ?? E.NUM;
}

const segundosDoDia = (x: number): number => Math.round((x - Math.floor(x)) * 86400) % 86400;

function semanaIso(serial: number): number {
  const d = dataDeSerial(serial);
  const t = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate()));
  t.setUTCDate(t.getUTCDate() + 4 - (t.getUTCDay() || 7));
  const inicio = Date.UTC(t.getUTCFullYear(), 0, 1);
  return Math.ceil(((t.getTime() - inicio) / 86_400_000 + 1) / 7);
}

function feriadosDe(x: V | undefined): Set<number> | ErroF {
  const s = new Set<number>();
  if (x === undefined) return s;
  for (const v of achatar(x)) {
    if (v === null || v === "") continue;
    const n = paraNumero(v);
    if (ehErro(n)) return n;
    s.add(Math.floor(n));
  }
  return s;
}

const diaUtil = (serial: number, feriados: Set<number>): boolean => {
  const d = dataDeSerial(serial).getUTCDay();
  return d !== 0 && d !== 6 && !feriados.has(serial);
};

function textoAntesDepois(a: V | undefined, b: V | undefined, n: V | undefined, c: Contexto, antes: boolean): V {
  const t = paraTextoV(a ?? "", c.regiao);
  const d = paraTextoV(b ?? "", c.regiao);
  if (ehErro(t)) return t;
  if (ehErro(d)) return d;
  const k = n === undefined ? 1 : paraNumero(n);
  if (ehErro(k)) return k;
  if (k === 0) return E.VALUE;
  if (d === "") return antes ? "" : t;
  let pos = -1;
  if (k > 0) {
    for (let i = 0, de = 0; i < k; i++, de = pos + d.length) if ((pos = t.indexOf(d, de)) < 0) return E.NA;
  } else {
    for (let i = 0, ate = t.length; i < -k; i++, ate = pos - 1) if ((pos = ate < 0 ? -1 : t.lastIndexOf(d, ate)) < 0) return E.NA;
  }
  return antes ? t.slice(0, pos) : t.slice(pos + d.length);
}

const mdc = (a: number, b: number): number => {
  a = Math.abs(a);
  b = Math.abs(b);
  while (b) [a, b] = [b, a % b];
  return a;
};

/** Converte os argumentos para número (os `obrigatorios` primeiros têm de existir) e chama a conta. */
function financeira(vs: V[], obrigatorios: number, f: (n: Array<number | undefined> & number[]) => number | ErroF): V {
  if (vs.length < obrigatorios) return E.VALUE;
  const n: number[] = [];
  for (const x of vs) {
    const y = paraNumero(x);
    if (ehErro(y)) return y;
    n.push(y);
  }
  const r = f(n as Array<number | undefined> & number[]);
  return typeof r === "number" && !Number.isFinite(r) ? E.NUM : r;
}

/** Raiz de f perto de `x0` (Newton com derivada numérica), como a TIR e a TAXA do Excel. */
function newton(f: (x: number) => number, x0: number): number | ErroF {
  let x = x0;
  for (let i = 0; i < 100; i++) {
    const y = f(x);
    if (Math.abs(y) < 1e-10) return x;
    const h = 1e-7;
    const d = (f(x + h) - y) / h;
    if (!Number.isFinite(d) || d === 0) return E.NUM;
    const novo = x - y / d;
    if (Math.abs(novo - x) < 1e-12) return novo;
    x = novo;
    if (x <= -1) x = -0.999999;
  }
  return E.NUM;
}


// ---- apoio das funções estatísticas e financeiras
function percentil(a: V | undefined, k: V | undefined, inclusivo: boolean): V {
  const n = numeros([a ?? null]);
  const p = paraNumero(k ?? null);
  if (ehErro(n)) return n;
  if (ehErro(p)) return p;
  if (!n.length) return E.NUM;
  const s = [...n].sort((x, y) => x - y);
  const r = inclusivo ? p * (s.length - 1) : p * (s.length + 1) - 1;
  if (inclusivo ? p < 0 || p > 1 : p <= 0 || p >= 1 || r < 0 || r > s.length - 1) return E.NUM;
  const i = Math.floor(r);
  return s[i]! + (r - i) * ((s[i + 1] ?? s[i]!) - s[i]!);
}
function quartil(a: V | undefined, q: V | undefined, inclusivo: boolean): V {
  const x = paraNumero(q ?? null);
  if (ehErro(x)) return x;
  const i = Math.trunc(x);
  if (inclusivo ? i < 0 || i > 4 : i < 1 || i > 3) return E.NUM;
  return percentil(a, i / 4, inclusivo);
}
function posto(x: V | undefined, ref: V | undefined, ord: V | undefined, media: boolean): V {
  const v = paraNumero(x ?? null);
  const n = numeros([ref ?? null]);
  if (ehErro(v)) return v;
  if (ehErro(n)) return n;
  if (!n.includes(v)) return E.NA;
  const cresc = ord !== undefined && primeiro(ord) !== null && paraNumero(ord) !== 0;
  const antes = n.filter((y) => (cresc ? y < v : y > v)).length + 1;
  if (!media) return antes;
  const iguais = n.filter((y) => y === v).length;
  return antes + (iguais - 1) / 2;
}
function moda(vs: V[]): V {
  const n = numeros(vs);
  if (ehErro(n)) return n;
  const cont = new Map<number, number>();
  for (const x of n) cont.set(x, (cont.get(x) ?? 0) + 1);
  let melhor: number | null = null;
  let max = 1;
  for (const [x, k] of cont) if (k > max) {
    max = k;
    melhor = x;
  }
  return melhor ?? E.NA;
}
/** Soma de produtos e médias dos pares (x, y) em que os dois são números; as séries têm de ter o mesmo tamanho. */
function regressao(a: V | undefined, b: V | undefined, f: (n: { n: number; mx: number; my: number; sxx: number; syy: number; sxy: number }) => number | ErroF): V {
  if (ehErro(a)) return a;
  if (ehErro(b)) return b;
  const xs = achatar(a ?? null);
  const ys = achatar(b ?? null);
  if (xs.length !== ys.length) return E.NA;
  const px: number[] = [];
  const py: number[] = [];
  xs.forEach((x, i) => {
    const y = ys[i];
    if (typeof x === "number" && typeof y === "number") {
      px.push(x);
      py.push(y);
    }
  });
  const n = px.length;
  if (n < 1) return E.DIV0;
  const mx = px.reduce((s, v) => s + v, 0) / n;
  const my = py.reduce((s, v) => s + v, 0) / n;
  let sxx = 0;
  let syy = 0;
  let sxy = 0;
  for (let i = 0; i < n; i++) {
    sxx += (px[i]! - mx) ** 2;
    syy += (py[i]! - my) ** 2;
    sxy += (px[i]! - mx) * (py[i]! - my);
  }
  const r = f({ n, mx, my, sxx, syy, sxy });
  return typeof r === "number" && !Number.isFinite(r) ? E.DIV0 : r;
}
function prestacao(taxa: number, n: number, pv: number, fv: number, tipo: number): number {
  if (taxa === 0) return -(pv + fv) / n;
  const f = (1 + taxa) ** n;
  return -(taxa * (pv * f + fv)) / ((1 + taxa * tipo) * (f - 1));
}
function juros(taxa: number, per: number, n: number, pv: number, fv: number, tipo: number): number | ErroF {
  if (per < 1 || per > n || n <= 0) return E.NUM;
  if (tipo === 1 && per === 1) return 0;
  const pmt = prestacao(taxa, n, pv, fv, tipo);
  const valorFuturo = (k: number, t: number): number => (taxa === 0 ? -(pv + pmt * k) : -(pv * (1 + taxa) ** k + (pmt * (1 + taxa * t) * ((1 + taxa) ** k - 1)) / taxa));
  return tipo === 1 ? (valorFuturo(per - 2, 1) - pmt) * taxa : valorFuturo(per - 1, 0) * taxa;
}
function cortar(m: Escalar[][], nl: V | undefined, nc: V | undefined, pegar: boolean): V {
  const l = nl === undefined || primeiro(nl) === null ? null : paraNumero(nl);
  const c = nc === undefined ? null : paraNumero(nc);
  if (ehErro(l)) return l;
  if (ehErro(c)) return c;
  const H = m.length;
  const W = m[0]?.length ?? 0;
  const faixa = (n: number | null, total: number): [number, number] => {
    if (n === null) return [0, total];
    const k = Math.trunc(n);
    if (pegar) return k >= 0 ? [0, Math.min(k, total)] : [Math.max(total + k, 0), total];
    return k >= 0 ? [Math.min(k, total), total] : [0, Math.max(total + k, 0)];
  };
  const [l1, l2] = faixa(l, H);
  const [c1, c2] = faixa(c, W);
  if (l2 <= l1 || c2 <= c1) return E.VALUE;
  return m.slice(l1, l2).map((linha) => linha.slice(c1, c2));
}

/** REDUCE e SCAN: percorre a matriz levando o acumulado. Sem valor inicial, começa pelo primeiro item. `passos` recebe cada parcial. */
function acumular(a: Nodo[], c: Contexto, passos: Escalar[] | null): V {
  const f = a.length === 3 ? funcaoDe(a[2]!, c) : null;
  if (!f) return E.VALUE;
  const itens = achatar(avaliar(a[1]!, c));
  const semInicio = a[0]!.t === "vazio";
  let acc: V = semInicio ? (itens[0] ?? null) : avaliar(a[0]!, c);
  if (semInicio) passos?.push(primeiro(acc));
  for (const x of semInicio ? itens.slice(1) : itens) {
    acc = aplicarValores(f, [acc, x], c);
    if (passos) {
      acc = umValor(acc);
      passos.push(acc);
    }
  }
  return acc;
}

/** WRAPROWS: uma linha (ou coluna) de valores em linhas de `n`. */
function quebrar(x: V | undefined, n: V | undefined, resto: V | undefined): V {
  if (ehErro(x)) return x;
  const m = matriz(x ?? null);
  const k = paraNumero(n ?? null);
  if (ehErro(k)) return k;
  if (m.length > 1 && m[0]!.length > 1) return E.VALUE;
  const w = Math.trunc(k);
  if (w < 1) return E.NUM;
  const itens = m.flat();
  const vazio = resto === undefined ? E.NA : primeiro(resto);
  return Array.from({ length: Math.ceil(itens.length / w) }, (_, l) => Array.from({ length: w }, (_, j) => (l * w + j < itens.length ? itens[l * w + j]! : vazio)));
}

// ---- GROUPBY e PIVOTBY

/** Argumento opcional: ausente ou vazio (`f(a;;b)`) = undefined. */
function opcional(a: Nodo[], i: number, c: Contexto): V | undefined {
  const x = a[i];
  return !x || x.t === "vazio" ? undefined : avaliar(x, c);
}
function inteiroOpcional(a: Nodo[], i: number, c: Contexto, padrao: number): number | ErroF {
  const v = opcional(a, i, c);
  if (v === undefined) return padrao;
  const n = paraNumero(v);
  return ehErro(n) ? n : Math.trunc(n);
}
/** Mesma chave para o mesmo valor (texto sem diferenciar maiúsculas, como o Excel agrupa). */
const chaveDe = (vs: Escalar[]): string =>
  JSON.stringify(vs.map((v) => (v instanceof ErroF ? `#${v.codigo}` : typeof v === "string" ? `s${v.toLocaleLowerCase("pt-BR")}` : v)));
const compararChaves = (a: Escalar[], b: Escalar[]): number => {
  for (let i = 0; i < a.length; i++) {
    const d = comparar(a[i] ?? null, b[i] ?? null);
    if (d) return d;
  }
  return 0;
};
/** Grupos na ordem em que aparecem (chave, valor do 1º visto, índices das linhas). */
function agrupar(linhas: Escalar[][], idx: number[]): Array<{ chave: Escalar[]; linhas: number[] }> {
  const mapa = new Map<string, { chave: Escalar[]; linhas: number[] }>();
  for (const i of idx) {
    const k = chaveDe(linhas[i]!);
    const g = mapa.get(k);
    if (g) g.linhas.push(i);
    else mapa.set(k, { chave: linhas[i]!, linhas: [i] });
  }
  return [...mapa.values()];
}

/**
 * Cabeçalhos (field_headers): 0 = não tem; 1 = tem e não mostra; 2 = não tem e cria; 3 = tem e mostra.
 * Sem o argumento: tem, se a 1ª linha dos valores é texto e a 2ª é número.
 */
function modoCabecalho(a: Nodo[], i: number, c: Contexto, valores: Escalar[][]): number | ErroF {
  const auto = typeof valores[0]?.[0] === "string" && typeof valores[1]?.[0] === "number" ? 3 : 0;
  const m = inteiroOpcional(a, i, c, auto);
  return ehErro(m) || [0, 1, 2, 3].includes(m) ? m : E.VALUE;
}

/** Linhas que entram: as do filtro (VERDADEIRO), sem a de cabeçalho. */
function linhasQueEntram(total: number, inicio: number, filtro: V | undefined): number[] | ErroF {
  const idx: number[] = [];
  const f = filtro === undefined ? null : matriz(filtro);
  if (f && f.length !== total && f.length !== total - inicio) return E.VALUE;
  const desloc = f && f.length === total - inicio ? inicio : 0;
  for (let i = inicio; i < total; i++) {
    if (f) {
      const b = paraBool(f[i - desloc]?.[0] ?? null);
      if (ehErro(b)) return b;
      if (!b) continue;
    }
    idx.push(i);
  }
  return idx;
}

/** GROUPBY(campos de linha; valores; função; [cabeçalhos]; [totais]; [ordem]; [filtro]) do Excel 365. */
function agruparPor(a: Nodo[], c: Contexto): V {
  if (a.length < 3) return E.VALUE;
  const linhas = matriz(avaliar(a[0]!, c));
  const valores = matriz(avaliar(a[1]!, c));
  const f = funcaoDe(a[2]!, c);
  if (!f || linhas.length !== valores.length) return E.VALUE;
  const cab = modoCabecalho(a, 3, c, valores);
  const totais = inteiroOpcional(a, 4, c, 1);
  const ordem = inteiroOpcional(a, 5, c, 0);
  if (ehErro(cab)) return cab;
  if (ehErro(totais)) return totais;
  if (ehErro(ordem)) return ordem;
  const temCab = cab === 1 || cab === 3;
  const idx = linhasQueEntram(linhas.length, temCab ? 1 : 0, opcional(a, 6, c));
  if (ehErro(idx)) return idx;
  const nk = linhas[0]?.length ?? 0;
  const nv = valores[0]?.length ?? 0;
  const resumo = (is: number[]): Escalar[] =>
    Array.from({ length: nv }, (_, k) => umValor(aplicarValores(f, [is.map((i) => [valores[i]![k] ?? null])], c)));
  const vazios = (n: number): Escalar[] => Array.from({ length: n }, () => "");
  const subniveis = Math.min(Math.abs(totais) - 1, nk - 1);
  const noTopo = totais < 0;
  const out: Escalar[][] = [];

  // ordem: pela coluna |ordem| do resultado (campos e depois valores); negativo = decrescente
  const col = Math.abs(ordem) - 1;
  const sinal = ordem < 0 ? -1 : 1;
  const nivel = (is: number[], prof: number, prefixo: Escalar[]): void => {
    const grupos = agrupar(is.map((i) => [linhas[i]![prof] ?? null]) as Escalar[][], is.map((_, j) => j)).map((g) => ({
      chave: g.chave,
      linhas: g.linhas.map((j) => is[j]!),
    }));
    const resumos = new Map(grupos.map((g) => [g, col >= nk ? resumo(g.linhas) : []]));
    grupos.sort((x, y) => {
      if (col >= nk) return sinal * comparar(resumos.get(x)![col - nk] ?? null, resumos.get(y)![col - nk] ?? null);
      return (col === prof ? sinal : 1) * compararChaves(x.chave, y.chave);
    });
    for (const g of grupos) {
      const chave = [...prefixo, g.chave[0] ?? null];
      const sub = prof < subniveis ? [...chave, ...vazios(nk - chave.length), ...resumo(g.linhas)] : null;
      if (sub && noTopo) out.push(sub);
      if (prof + 1 < nk) nivel(g.linhas, prof + 1, chave);
      else out.push([...chave, ...resumo(g.linhas)]);
      if (sub && !noTopo) out.push(sub);
    }
  };
  const total = totais !== 0 ? ["Total", ...vazios(nk - 1), ...resumo(idx)] : null;
  if (total && noTopo) out.push(total);
  nivel(idx, 0, []);
  if (total && !noTopo) out.push(total);
  if (cab === 3) out.unshift([...linhas[0]!, ...valores[0]!]);
  else if (cab === 2) out.unshift([...Array.from({ length: nk }, (_, i) => `Campo ${i + 1}`), ...Array.from({ length: nv }, (_, i) => `Valor ${i + 1}`)]);
  return out.length ? out : E.CALC;
}

/**
 * PIVOTBY(linhas; colunas; valores; função; [cabeçalhos]; [total das linhas]; [ordem das linhas];
 * [total das colunas]; [ordem das colunas]; [filtro]). Uma coluna de valores e um nível de campo de
 * coluna (o Excel aceita mais); combinação sem dados fica vazia.
 */
function pivotarPor(a: Nodo[], c: Contexto): V {
  if (a.length < 4) return E.VALUE;
  const linhas = matriz(avaliar(a[0]!, c));
  const colunas = matriz(avaliar(a[1]!, c));
  const valores = matriz(avaliar(a[2]!, c));
  const f = funcaoDe(a[3]!, c);
  const nv = valores[0]?.length ?? 0;
  if (!f || linhas.length !== valores.length || colunas.length !== valores.length || !nv) return E.VALUE;
  const cab = modoCabecalho(a, 4, c, valores);
  const totalLinhas = inteiroOpcional(a, 5, c, 1);
  const ordemLinhas = inteiroOpcional(a, 6, c, 1);
  const totalColunas = inteiroOpcional(a, 7, c, 1);
  const ordemColunas = inteiroOpcional(a, 8, c, 1);
  if (ehErro(cab)) return cab;
  if (ehErro(totalLinhas)) return totalLinhas;
  if (ehErro(ordemLinhas)) return ordemLinhas;
  if (ehErro(totalColunas)) return totalColunas;
  if (ehErro(ordemColunas)) return ordemColunas;
  const temCab = cab === 1 || cab === 3;
  const idx = linhasQueEntram(valores.length, temCab ? 1 : 0, opcional(a, 9, c));
  if (ehErro(idx)) return idx;
  // v: qual coluna de valores (várias colunas de valores = um bloco de colunas para cada uma)
  const resumo = (is: number[], v: number): Escalar => (is.length ? umValor(aplicarValores(f, [is.map((i) => [valores[i]![v] ?? null])], c)) : "");
  const nk = linhas[0]?.length ?? 0;
  const nn = colunas[0]?.length ?? 0;
  const ordenar = (gs: Array<{ chave: Escalar[] }>, o: number): void => void gs.sort((x, y) => (o < 0 ? -1 : 1) * compararChaves(x.chave, y.chave));
  const gl = agrupar(linhas, idx);
  const gc = agrupar(colunas, idx);
  ordenar(gl, ordemLinhas);
  ordenar(gc, ordemColunas);
  const em = (is: number[], outros: Set<number>): number[] => is.filter((i) => outros.has(i));
  const vs = Array.from({ length: nv }, (_, v) => v);
  const nomeValor = (v: number): Escalar => (cab === 3 ? valores[0]![v] ?? "" : `Valor${v + 1}`);
  // Cabeçalho: uma linha por nível do campo de coluna e, com mais de um valor, uma com o nome de cada valor.
  const out: Escalar[][] = [];
  const niveis = nv > 1 ? nn + 1 : nn;
  for (let n = 0; n < niveis; n++) {
    const ultima = n === niveis - 1;
    const linha: Escalar[] = ultima && cab === 3 ? linhas[0]!.map((x) => x) : Array.from({ length: nk }, () => "");
    for (const g of gc) for (const v of vs) linha.push(n < nn ? g.chave[n] ?? null : nomeValor(v));
    if (totalColunas !== 0) for (const v of vs) linha.push(n === 0 ? "Total" : n < nn ? "" : nomeValor(v));
    out.push(linha);
  }
  for (const g of gl) {
    const daLinha = new Set(g.linhas);
    const linha: Escalar[] = [...g.chave];
    for (const k of gc) for (const v of vs) linha.push(resumo(em(k.linhas, daLinha), v));
    if (totalColunas !== 0) for (const v of vs) linha.push(resumo(g.linhas, v));
    out.push(linha);
  }
  if (totalLinhas !== 0) {
    const linha: Escalar[] = ["Total", ...Array.from({ length: nk - 1 }, () => "")];
    for (const k of gc) for (const v of vs) linha.push(resumo(k.linhas, v));
    if (totalColunas !== 0) for (const v of vs) linha.push(resumo(idx, v));
    if (totalLinhas < 0) out.splice(niveis, 0, linha);
    else out.push(linha);
  }
  return out;
}

/** O intervalo de um SUBTOTAL, sem as células que ele não deve contar (ver SUBTOTAL). */
function semSubtotais(n: Nodo, c: Contexto, ignoraOcultas: boolean): Nodo {
  if (n.t !== "ref" && n.t !== "range") return n;
  const i = abaIndice(c, n.aba);
  if (i < 0) return n;
  const aba = c.p.abas[i]!;
  const [a, b] = n.t === "ref" ? [n.p, n.p] : [n.a, n.b];
  const l1 = Math.min(a.l, b.l);
  const l2 = Math.min(Math.max(a.l, b.l), Math.max(l1, aba.linhas - 1));
  const c1 = Math.min(a.c, b.c);
  const c2 = Math.min(Math.max(a.c, b.c), Math.max(c1, aba.colunas - 1));
  const f = aba.filtro?.intervalo;
  const fora = (l: number): boolean =>
    aba.ocultaLinhas.has(l) && (ignoraOcultas || (!!f && l > f.l1 && l <= f.l2 && c1 >= f.c1 && c2 <= f.c2));
  const v: Escalar[][] = [];
  for (let l = l1; l <= l2; l++) {
    const linha: Escalar[] = [];
    for (let k = c1; k <= c2; k++) {
      const formula = aba.celulas.get(chave(l, k))?.formula;
      linha.push(fora(l) || (formula && /\b(?:SUBTOTAL|AGGREGATE)\(/i.test(formula)) ? null : c.valorDe(i, l, k));
    }
    v.push(linha);
  }
  return { t: "valor", v };
}

const FUNCOES: Record<string, Fn> = {
  SUM: comNum((n) => n.reduce((s, x) => s + x, 0)),
  AVERAGE: comNum((n) => (n.length ? n.reduce((s, x) => s + x, 0) / n.length : E.DIV0)),
  MIN: comNum((n) => (n.length ? Math.min(...n) : 0)),
  MAX: comNum((n) => (n.length ? Math.max(...n) : 0)),
  MEDIAN: comNum((n) => {
    if (!n.length) return E.NUM;
    const s = [...n].sort((a, b) => a - b);
    const m = s.length >> 1;
    return s.length % 2 ? s[m]! : (s[m - 1]! + s[m]!) / 2;
  }),
  COUNT: forte((vs) => vs.reduce<number>((s, v) => s + achatar(v).filter((x) => typeof x === "number").length, 0)),
  COUNTA: forte((vs) => vs.reduce<number>((s, v) => s + achatar(v).filter((x) => x !== null && x !== "").length, 0)),
  PRODUCT: comNum((n) => n.reduce((s, x) => s * x, 1)),
  "STDEV.S": comNum((n) => desvio(n, true)),
  "STDEV.P": comNum((n) => desvio(n, false)),
  "VAR.S": comNum((n) => variancia(n, true)),
  "VAR.P": comNum((n) => variancia(n, false)),
  STDEV: comNum((n) => desvio(n, true)),
  STDEVP: comNum((n) => desvio(n, false)),
  VAR: comNum((n) => variancia(n, true)),
  VARP: comNum((n) => variancia(n, false)),
  /** SUBTOTAL(código; intervalos): 1–11 (ou 101–111) = MÉDIA, CONT.NÚM, CONT.VALORES, MÁXIMO, MÍNIMO, MULT, DESVPAD, DESVPADP, SOMA, VAR, VARP. */
  SUBTOTAL: (a, c) => {
    const cod = paraNumero(primeiro(avaliar(a[0] ?? { t: "vazio" }, c)));
    if (ehErro(cod)) return cod;
    const nome = ["AVERAGE", "COUNT", "COUNTA", "MAX", "MIN", "PRODUCT", "STDEV.S", "STDEV.P", "SUM", "VAR.S", "VAR.P"][(Math.trunc(cod) % 100) - 1];
    const f = nome ? FUNCOES[nome] : undefined;
    if (!f) return E.VALUE;
    // Como no Excel: outro SUBTOTAL dentro do intervalo não conta (o total geral não soma os parciais
    // em dobro); linha escondida pelo filtro nunca conta; ocultada à mão, só fica fora em 101 a 111.
    const ignoraOcultas = Math.trunc(cod) > 100;
    return f(a.slice(1).map((x) => semSubtotais(x, c, ignoraOcultas)), c);
  },
  COUNTBLANK: forte((vs) => vs.reduce<number>((s, v) => s + achatar(v).filter((x) => x === null || x === "").length, 0)),
  LARGE: forte(([a, k]) => {
    const n = numeros([a ?? null]);
    const i = paraNumero(k ?? null);
    if (ehErro(n)) return n;
    if (ehErro(i)) return i;
    return [...n].sort((x, y) => y - x)[i - 1] ?? E.NUM;
  }),
  SMALL: forte(([a, k]) => {
    const n = numeros([a ?? null]);
    const i = paraNumero(k ?? null);
    if (ehErro(n)) return n;
    if (ehErro(i)) return i;
    return [...n].sort((x, y) => x - y)[i - 1] ?? E.NUM;
  }),
  RANK: forte(([x, ref, ord]) => {
    const v = paraNumero(x ?? null);
    const n = numeros([ref ?? null]);
    if (ehErro(v)) return v;
    if (ehErro(n)) return n;
    if (!n.includes(v)) return E.NA;
    const cresc = ord !== undefined && primeiro(ord) !== null && paraNumero(ord) !== 0;
    return n.filter((y) => (cresc ? y < v : y > v)).length + 1;
  }),
  IF: (a, c) => {
    const t = paraBool(avaliar(a[0] ?? { t: "vazio" }, c));
    if (ehErro(t)) return t;
    if (t) return a[1] ? avaliar(a[1], c) : true;
    return a[2] ? avaliar(a[2], c) : false;
  },
  IFERROR: (a, c) => {
    const v = avaliar(a[0] ?? { t: "vazio" }, c);
    return ehErro(primeiro(v)) ? avaliar(a[1] ?? { t: "vazio" }, c) : v;
  },
  IFS: (a, c) => {
    for (let i = 0; i + 1 < a.length; i += 2) {
      const t = paraBool(avaliar(a[i]!, c));
      if (ehErro(t)) return t;
      if (t) return avaliar(a[i + 1]!, c);
    }
    return E.NA;
  },
  CHOOSE: (a, c) => {
    const i = paraNumero(avaliar(a[0] ?? { t: "vazio" }, c));
    if (ehErro(i)) return i;
    const x = a[Math.trunc(i)];
    return i < 1 || !x ? E.VALUE : avaliar(x, c);
  },
  AND: forte((vs) => {
    let r = true;
    for (const x of vs.flatMap(achatar)) {
      if (x === null || typeof x === "string" && !(semAcento(x) in { TRUE: 1, FALSE: 1, VERDADEIRO: 1, FALSO: 1 })) continue;
      const b = paraBool(x);
      if (ehErro(b)) return b;
      r = r && b;
    }
    return r;
  }),
  OR: forte((vs) => {
    let r = false;
    for (const x of vs.flatMap(achatar)) {
      if (x === null || typeof x === "string" && !(semAcento(x) in { TRUE: 1, FALSE: 1, VERDADEIRO: 1, FALSO: 1 })) continue;
      const b = paraBool(x);
      if (ehErro(b)) return b;
      r = r || b;
    }
    return r;
  }),
  NOT: forte(([a]) => {
    const b = paraBool(a ?? null);
    return ehErro(b) ? b : !b;
  }),
  TRUE: () => true,
  FALSE: () => false,
  ABS: um((x) => Math.abs(x)),
  SQRT: um((x) => (x < 0 ? E.NUM : Math.sqrt(x))),
  EXP: um((x) => Math.exp(x)),
  LN: um((x) => (x <= 0 ? E.NUM : Math.log(x))),
  LOG10: um((x) => (x <= 0 ? E.NUM : Math.log10(x))),
  LOG: forte(([a, b]) => {
    const x = paraNumero(a ?? null);
    const base = b === undefined ? 10 : paraNumero(b);
    if (ehErro(x)) return x;
    if (ehErro(base)) return base;
    return x <= 0 || base <= 0 || base === 1 ? E.NUM : Math.log(x) / Math.log(base);
  }),
  INT: um((x) => Math.floor(x)),
  SIGN: um((x) => Math.sign(x)),
  PI: () => Math.PI,
  MOD: dois((x, y) => (y === 0 ? E.DIV0 : x - y * Math.floor(x / y))),
  POWER: dois((x, y) => Math.pow(x, y)),
  ROUND: forte(([a, d]) => {
    const x = paraNumero(a ?? null);
    const k = paraNumero(d ?? 0);
    return ehErro(x) ? x : ehErro(k) ? k : arred(x, Math.trunc(k), "r");
  }),
  ROUNDUP: forte(([a, d]) => {
    const x = paraNumero(a ?? null);
    const k = paraNumero(d ?? 0);
    return ehErro(x) ? x : ehErro(k) ? k : arred(x, Math.trunc(k), "c");
  }),
  ROUNDDOWN: forte(([a, d]) => {
    const x = paraNumero(a ?? null);
    const k = paraNumero(d ?? 0);
    return ehErro(x) ? x : ehErro(k) ? k : arred(x, Math.trunc(k), "b");
  }),
  TRUNC: forte(([a, d]) => {
    const x = paraNumero(a ?? null);
    const k = paraNumero(d ?? 0);
    return ehErro(x) ? x : ehErro(k) ? k : arred(x, Math.trunc(k), "b");
  }),
  CEILING: dois((x, s) => (s === 0 ? 0 : Math.ceil(x / s - 1e-12) * s)),
  FLOOR: dois((x, s) => (s === 0 ? E.DIV0 : Math.floor(x / s + 1e-12) * s)),
  SUMIF: forte(([r, crit, soma]) => {
    const m = matriz(r ?? null);
    const s = soma === undefined ? m : matriz(soma);
    const f = criterio(primeiro(crit ?? null));
    let t = 0;
    m.forEach((linha, l) => linha.forEach((x, k) => {
      const y = s[l]?.[k];
      if (f(x) && typeof y === "number") t += y;
    }));
    return t;
  }),
  SUMIFS: forte(([soma, ...resto]) => {
    const cs = condicoes(resto, 0);
    if (ehErro(cs)) return cs;
    const s = matriz(soma ?? null);
    let t = 0;
    s.forEach((linha, l) => linha.forEach((y, k) => {
      if (typeof y === "number" && cs.every((f) => f(l, k))) t += y;
    }));
    return t;
  }),
  COUNTIF: forte(([r, crit]) => {
    const f = criterio(primeiro(crit ?? null));
    return achatar(r ?? null).filter(f).length;
  }),
  COUNTIFS: forte((vs) => {
    const cs = condicoes(vs, 0);
    if (ehErro(cs)) return cs;
    const m = matriz(vs[0] ?? null);
    let t = 0;
    m.forEach((linha, l) => linha.forEach((_, k) => { if (cs.every((f) => f(l, k))) t++; }));
    return t;
  }),
  AVERAGEIF: forte(([r, crit, media]) => {
    const m = matriz(r ?? null);
    const s = media === undefined ? m : matriz(media);
    const f = criterio(primeiro(crit ?? null));
    const n: number[] = [];
    m.forEach((linha, l) => linha.forEach((x, k) => {
      const y = s[l]?.[k];
      if (f(x) && typeof y === "number") n.push(y);
    }));
    return n.length ? n.reduce((a, b) => a + b, 0) / n.length : E.DIV0;
  }),
  SUMPRODUCT: forte((vs) => {
    const ms = vs.map(matriz);
    const l0 = ms[0]?.length ?? 0;
    const c0 = ms[0]?.[0]?.length ?? 0;
    if (ms.some((m) => m.length !== l0 || (m[0]?.length ?? 0) !== c0)) return E.VALUE;
    let t = 0;
    for (let l = 0; l < l0; l++) {
      for (let k = 0; k < c0; k++) {
        let p = 1;
        for (const m of ms) {
          const x = m[l]![k]!;
          if (ehErro(x)) return x;
          p *= typeof x === "number" ? x : typeof x === "boolean" ? Number(x) : 0;
        }
        t += p;
      }
    }
    return t;
  }),
  VLOOKUP: forte(([alvo, tab, col, aprox]) => {
    const m = matriz(tab ?? null);
    const k = paraNumero(col ?? null);
    if (ehErro(k)) return k;
    if (k < 1 || k > (m[0]?.length ?? 0)) return E.REF;
    const exato = aprox !== undefined && primeiro(aprox) !== null && paraBool(aprox) === false;
    const i = procurar(primeiro(alvo ?? null), m.map((l) => l[0] ?? null), exato ? 0 : 1);
    return i < 0 ? E.NA : (m[i]![Math.trunc(k) - 1] ?? null);
  }),
  HLOOKUP: forte(([alvo, tab, lin, aprox]) => {
    const m = matriz(tab ?? null);
    const k = paraNumero(lin ?? null);
    if (ehErro(k)) return k;
    if (k < 1 || k > m.length) return E.REF;
    const exato = aprox !== undefined && primeiro(aprox) !== null && paraBool(aprox) === false;
    const i = procurar(primeiro(alvo ?? null), m[0] ?? [], exato ? 0 : 1);
    return i < 0 ? E.NA : (m[Math.trunc(k) - 1]![i] ?? null);
  }),
  XLOOKUP: forte(([alvo, busca, ret, nao]) => {
    const b = achatar(busca ?? null);
    const i = procurar(primeiro(alvo ?? null), b, 0);
    if (i < 0) return nao !== undefined ? nao : E.NA;
    const r = matriz(ret ?? null);
    // o retorno pode ter várias colunas (ou linhas): vem a linha (ou coluna) inteira
    if (matriz(busca ?? null).length > 1) return (r[i]?.length ?? 0) > 1 ? [r[i]!] : (r[i]?.[0] ?? null);
    return r.length > 1 ? r.map((linha) => [linha[i] ?? null]) : (r[0]?.[i] ?? null);
  }),
  MATCH: forte(([alvo, lista, tipo]) => {
    const t = tipo === undefined ? 1 : paraNumero(tipo);
    if (ehErro(t)) return t;
    const i = procurar(primeiro(alvo ?? null), achatar(lista ?? null), Math.sign(t));
    return i < 0 ? E.NA : i + 1;
  }),
  // ---- estatística
  "PERCENTILE.INC": forte(([a, k]) => percentil(a, k, true)),
  PERCENTILE: forte(([a, k]) => percentil(a, k, true)),
  "PERCENTILE.EXC": forte(([a, k]) => percentil(a, k, false)),
  "QUARTILE.INC": forte(([a, q]) => quartil(a, q, true)),
  QUARTILE: forte(([a, q]) => quartil(a, q, true)),
  "QUARTILE.EXC": forte(([a, q]) => quartil(a, q, false)),
  "RANK.EQ": forte(([x, ref, ord]) => posto(x, ref, ord, false)),
  "RANK.AVG": forte(([x, ref, ord]) => posto(x, ref, ord, true)),
  MODE: forte((vs) => moda(vs)),
  "MODE.SNGL": forte((vs) => moda(vs)),
  CORREL: forte(([a, b]) => regressao(a, b, (n) => n.sxy / Math.sqrt(n.sxx * n.syy))),
  SLOPE: forte(([y, x]) => regressao(x, y, (n) => n.sxy / n.sxx)),
  INTERCEPT: forte(([y, x]) => regressao(x, y, (n) => n.my - (n.sxy / n.sxx) * n.mx)),
  RSQ: forte(([y, x]) => regressao(x, y, (n) => (n.sxy * n.sxy) / (n.sxx * n.syy))),
  "COVARIANCE.P": forte(([a, b]) => regressao(a, b, (n) => n.sxy / n.n)),
  "COVARIANCE.S": forte(([a, b]) => regressao(a, b, (n) => (n.n < 2 ? E.DIV0 : n.sxy / (n.n - 1)))),
  FORECAST: forte(([x, y, xs]) => {
    const alvo = paraNumero(x ?? null);
    if (ehErro(alvo)) return alvo;
    return regressao(xs, y, (n) => n.my + (n.sxy / n.sxx) * (alvo - n.mx));
  }),
  "FORECAST.LINEAR": (a, c) => FUNCOES.FORECAST!(a, c),
  GEOMEAN: comNum((n) => (!n.length || n.some((x) => x <= 0) ? E.NUM : Math.exp(n.reduce((s, x) => s + Math.log(x), 0) / n.length)), false),
  HARMEAN: comNum((n) => (!n.length || n.some((x) => x <= 0) ? E.NUM : n.length / n.reduce((s, x) => s + 1 / x, 0)), false),
  AVEDEV: comNum((n) => {
    if (!n.length) return E.NUM;
    const m = n.reduce((s, x) => s + x, 0) / n.length;
    return n.reduce((s, x) => s + Math.abs(x - m), 0) / n.length;
  }, false),
  DEVSQ: comNum((n) => {
    if (!n.length) return E.NUM;
    const m = n.reduce((s, x) => s + x, 0) / n.length;
    return n.reduce((s, x) => s + (x - m) ** 2, 0);
  }, false),
  // ---- matemática
  COMBIN: dois((n, k) => {
    n = Math.trunc(n);
    k = Math.trunc(k);
    if (n < 0 || k < 0 || k > n) return E.NUM;
    let r = 1;
    for (let i = 1; i <= Math.min(k, n - k); i++) r = (r * (n - i + 1)) / i;
    return Math.round(r);
  }),
  PERMUT: dois((n, k) => {
    n = Math.trunc(n);
    k = Math.trunc(k);
    if (n < 0 || k < 0 || k > n) return E.NUM;
    let r = 1;
    for (let i = 0; i < k; i++) r *= n - i;
    return r;
  }),
  SINH: um(Math.sinh),
  COSH: um(Math.cosh),
  TANH: um(Math.tanh),
  ASINH: um(Math.asinh),
  ACOSH: um((x) => (x < 1 ? E.NUM : Math.acosh(x))),
  ATANH: um((x) => (Math.abs(x) >= 1 ? E.NUM : Math.atanh(x))),
  // ---- financeiras
  IPMT: forte((vs) => financeira(vs, 4, ([taxa, per, n, pv, fv = 0, tipo = 0]) => juros(taxa!, per!, n!, pv!, fv, tipo))),
  PPMT: forte((vs) => financeira(vs, 4, ([taxa, per, n, pv, fv = 0, tipo = 0]) => {
    const j = juros(taxa!, per!, n!, pv!, fv, tipo);
    if (ehErro(j)) return j;
    return prestacao(taxa!, n!, pv!, fv, tipo) - j;
  })),
  SLN: forte((vs) => financeira(vs, 3, ([custo, residual, vida]) => (vida === 0 ? E.DIV0 : (custo! - residual!) / vida!))),
  SYD: forte((vs) => financeira(vs, 4, ([custo, residual, vida, per]) => (vida! <= 0 || per! < 1 || per! > vida! ? E.NUM : ((custo! - residual!) * (vida! - per! + 1) * 2) / (vida! * (vida! + 1))))),
  EFFECT: forte((vs) => financeira(vs, 2, ([nominal, np]) => (nominal! <= 0 || Math.trunc(np!) < 1 ? E.NUM : (1 + nominal! / Math.trunc(np!)) ** Math.trunc(np!) - 1))),
  NOMINAL: forte((vs) => financeira(vs, 2, ([efetiva, np]) => (efetiva! <= 0 || Math.trunc(np!) < 1 ? E.NUM : Math.trunc(np!) * ((1 + efetiva!) ** (1 / Math.trunc(np!)) - 1)))),
  // ---- procura e texto
  XMATCH: forte(([x, lista, modo, busca]) => {
    const m = modo === undefined ? 0 : paraNumero(modo);
    const s = busca === undefined ? 1 : paraNumero(busca);
    if (ehErro(m)) return m;
    if (ehErro(s)) return s;
    const alvo = primeiro(x ?? null);
    const itens = achatar(lista ?? null);
    const ordem = Math.abs(s) === 1 ? (s === 1 ? itens.map((_, i) => i) : itens.map((_, i) => itens.length - 1 - i)) : itens.map((_, i) => i);
    const igual = (v: Escalar): boolean => v !== null && typeof v === typeof alvo && comparar(v, alvo) === 0;
    for (const i of ordem) if (igual(itens[i]!)) return i + 1;
    if (m === 0) return E.NA;
    if (m !== -1 && m !== 1) return E.VALUE;
    let melhor = -1;
    for (const i of ordem) {
      const v = itens[i]!;
      if (v === null || typeof v !== typeof alvo) continue;
      const k = comparar(v, alvo);
      if (m === -1 ? k < 0 : k > 0) if (melhor < 0 || (m === -1 ? comparar(v, itens[melhor]!) > 0 : comparar(v, itens[melhor]!) < 0)) melhor = i;
    }
    return melhor < 0 ? E.NA : melhor + 1;
  }),
  FIXED: forte(([n, dec, semMilhar], c) => {
    const x = paraNumero(n ?? null);
    const d = dec === undefined ? 2 : paraNumero(dec);
    if (ehErro(x)) return x;
    if (ehErro(d)) return d;
    const sem = semMilhar !== undefined && paraBool(semMilhar) === true;
    const casas = Math.max(0, Math.trunc(d));
    const r = arred(x, Math.trunc(d), "r");
    return formatarValor(r, `${sem ? "0" : "#,##0"}${casas ? "." + "0".repeat(casas) : ""}`, c.regiao);
  }),
  // ---- LET, LAMBDA e as que recebem uma função
  LET: (a, c) => avaliar(a[a.length - 1]!, comVariaveis(a, c)),
  /** Uma função sozinha na célula, sem ser chamada: #CALC!, como no Excel. */
  LAMBDA: () => E.CALC,
  // A1#: o resultado espalhado inteiro da célula; sem resultado espalhado, #REF! (como no Excel).
  ANCHORARRAY: (a, c) => {
    const x = a[0];
    if (a.length !== 1 || x?.t !== "ref") return E.REF;
    const i = abaIndice(c, x.aba);
    const d = i < 0 ? undefined : c.p.abas[i]!.celulas.get(chave(x.p.l, x.p.c))?.derrame;
    if (!d) return E.REF;
    return avaliar({ t: "range", aba: x.aba, a: x.p, b: { ...x.p, l: x.p.l + d.filas - 1, c: x.p.c + d.cols - 1 } }, c);
  },
  // @x: um valor só. Intervalo: a célula da mesma linha (ou coluna) da fórmula; matriz: a primeira.
  SINGLE: (a, c) => {
    const x = a[0];
    if (a.length !== 1 || !x) return E.VALUE;
    if (x.t === "range") {
      const l1 = Math.min(x.a.l, x.b.l), l2 = Math.max(x.a.l, x.b.l);
      const c1 = Math.min(x.a.c, x.b.c), c2 = Math.max(x.a.c, x.b.c);
      const linha = l1 === l2 ? l1 : c.l !== undefined && c.l >= l1 && c.l <= l2 ? c.l : -1;
      const coluna = c1 === c2 ? c1 : c.c !== undefined && c.c >= c1 && c.c <= c2 ? c.c : -1;
      if (linha < 0 || coluna < 0) return E.VALUE;
      return avaliar({ t: "ref", aba: x.aba, p: { l: linha, c: coluna, absL: true, absC: true } }, c);
    }
    const v = avaliar(x, c);
    return ehMatriz(v) ? (v[0]?.[0] ?? null) : v;
  },
  // Só faz sentido dentro de LAMBDA: VERDADEIRO se o parâmetro [opcional] não veio.
  ISOMITTED: (a, c) => {
    if (a.length !== 1) return E.VALUE;
    const x = a[0]!;
    return x.t === "nome" && x.local ? Boolean(acharLocal(x.nome, c)?.omitido) : false;
  },
  MAP: (a, c) => {
    const f = a.length > 1 ? funcaoDe(a[a.length - 1]!, c) : null;
    if (!f) return E.VALUE;
    const ms = a.slice(0, -1).map((x) => matriz(avaliar(x, c)));
    const filas = Math.max(...ms.map((m) => m.length));
    const cols = Math.max(...ms.map((m) => m[0]?.length ?? 0));
    return Array.from({ length: filas }, (_, l) => Array.from({ length: cols }, (_, k) => {
      const itens = ms.map((m) => (m.length === 1 && m[0]!.length === 1 ? m[0]![0]! : l < m.length && k < m[l]!.length ? m[l]![k]! : E.NA));
      return umValor(aplicarValores(f, itens, c));
    }));
  },
  REDUCE: (a, c) => acumular(a, c, null),
  SCAN: (a, c) => {
    const passos: Escalar[] = [];
    const r = acumular(a, c, passos);
    if (!passos.length) return r;
    const m = matriz(avaliar(a[1]!, c));
    const w = m[0]!.length;
    return m.map((_, l) => passos.slice(l * w, (l + 1) * w));
  },
  BYROW: (a, c) => {
    const f = a.length === 2 ? funcaoDe(a[1]!, c) : null;
    return f ? matriz(avaliar(a[0]!, c)).map((linha) => [umValor(aplicarValores(f, [[linha]], c))]) : E.VALUE;
  },
  BYCOL: (a, c) => {
    const f = a.length === 2 ? funcaoDe(a[1]!, c) : null;
    if (!f) return E.VALUE;
    const m = matriz(avaliar(a[0]!, c));
    return [(m[0] ?? []).map((_, k) => umValor(aplicarValores(f, [m.map((linha) => [linha[k] ?? null])], c)))];
  },
  MAKEARRAY: (a, c) => {
    const f = a.length === 3 ? funcaoDe(a[2]!, c) : null;
    if (!f) return E.VALUE;
    const filas = paraNumero(avaliar(a[0]!, c));
    const cols = paraNumero(avaliar(a[1]!, c));
    if (ehErro(filas)) return filas;
    if (ehErro(cols)) return cols;
    const [nl, nc] = [Math.trunc(filas), Math.trunc(cols)];
    if (nl < 1 || nc < 1) return E.VALUE;
    if (nl * nc > MAX_ITENS) return E.NUM;
    return Array.from({ length: nl }, (_, l) => Array.from({ length: nc }, (_, k) => umValor(aplicarValores(f, [l + 1, k + 1], c))));
  },
  GROUPBY: (a, c) => agruparPor(a, c),
  PIVOTBY: (a, c) => pivotarPor(a, c),
  // ---- matrizes
  EXPAND: forte(([x, nl, nc, resto]) => {
    if (ehErro(x)) return x;
    const m = matriz(x ?? null);
    const larg = m[0]?.length ?? 0;
    const L = nl === undefined || nl === null ? m.length : paraNumero(nl);
    const C = nc === undefined || nc === null ? larg : paraNumero(nc);
    if (ehErro(L)) return L;
    if (ehErro(C)) return C;
    if (Math.trunc(L) < m.length || Math.trunc(C) < larg) return E.VALUE;
    if (L * C > MAX_ITENS) return E.NUM;
    const vazio = resto === undefined ? E.NA : primeiro(resto);
    return Array.from({ length: Math.trunc(L) }, (_, l) => Array.from({ length: Math.trunc(C) }, (_, k) => (l < m.length && k < larg ? m[l]![k]! : vazio)));
  }),
  WRAPROWS: forte(([x, n, resto]) => quebrar(x, n, resto)),
  WRAPCOLS: forte(([x, n, resto]) => {
    const m = quebrar(x, n, resto);
    return ehMatriz(m) ? m[0]!.map((_, k) => m.map((linha) => linha[k]!)) : m;
  }),
  RANDARRAY: forte(([nl, nc, min, max, inteiro]) => {
    const n = [nl ?? 1, nc ?? 1, min ?? 0, max ?? 1].map(paraNumero);
    for (const x of n) if (ehErro(x)) return x;
    const [L, C, a, b] = n as [number, number, number, number];
    const so = inteiro !== undefined && paraBool(inteiro) === true;
    if (Math.trunc(L) < 1 || Math.trunc(C) < 1 || a > b || (so && !(Number.isInteger(a) && Number.isInteger(b)))) return E.VALUE;
    if (L * C > MAX_ITENS) return E.NUM;
    return Array.from({ length: Math.trunc(L) }, () => Array.from({ length: Math.trunc(C) }, () => (so ? a + Math.floor(Math.random() * (b - a + 1)) : a + Math.random() * (b - a))));
  }),
  MMULT: forte(([a, b]) => {
    if (ehErro(a)) return a;
    if (ehErro(b)) return b;
    const A = matriz(a ?? null);
    const B = matriz(b ?? null);
    const k = A[0]?.length ?? 0;
    if (!k || B.length !== k) return E.VALUE;
    const out: Escalar[][] = [];
    for (let i = 0; i < A.length; i++) {
      const linha: Escalar[] = [];
      for (let j = 0; j < (B[0]?.length ?? 0); j++) {
        let s = 0;
        for (let t = 0; t < k; t++) {
          const x = A[i]![t];
          const y = B[t]![j];
          if (typeof x !== "number" || typeof y !== "number") return E.VALUE;
          s += x * y;
        }
        linha.push(s);
      }
      out.push(linha);
    }
    return out;
  }),
  HSTACK: forte((vs) => {
    const ms = vs.map(matriz);
    const altura = Math.max(...ms.map((m) => m.length));
    return Array.from({ length: altura }, (_, i) => ms.flatMap((m) => (m[0] ?? [null]).map((_, j) => (i < m.length ? (m[i]![j] ?? null) : E.NA))));
  }),
  VSTACK: forte((vs) => {
    const ms = vs.map(matriz);
    const largura = Math.max(...ms.map((m) => m[0]?.length ?? 0));
    return ms.flatMap((m) => m.map((linha) => Array.from({ length: largura }, (_, j) => (j < linha.length ? (linha[j] ?? null) : E.NA))));
  }),
  TOCOL: forte(([x]) => matriz(x ?? null).flat().map((v) => [v])),
  TOROW: forte(([x]) => [matriz(x ?? null).flat()]),
  TAKE: forte(([x, nl, nc]) => cortar(matriz(x ?? null), nl, nc, true)),
  DROP: forte(([x, nl, nc]) => cortar(matriz(x ?? null), nl, nc, false)),
  CHOOSECOLS: forte(([x, ...cols]) => {
    const m = matriz(x ?? null);
    const idx = cols.flatMap((c) => achatar(c)).map((c) => paraNumero(c));
    for (const i of idx) if (ehErro(i)) return i;
    const w = m[0]?.length ?? 0;
    const sel = (idx as number[]).map((i) => (i < 0 ? w + i : i - 1));
    if (!sel.length || sel.some((i) => !Number.isInteger(i) || i < 0 || i >= w)) return E.VALUE;
    return m.map((linha) => sel.map((i) => linha[i] ?? null));
  }),
  CHOOSEROWS: forte(([x, ...ls]) => {
    const m = matriz(x ?? null);
    const idx = ls.flatMap((c) => achatar(c)).map((c) => paraNumero(c));
    for (const i of idx) if (ehErro(i)) return i;
    const sel = (idx as number[]).map((i) => (i < 0 ? m.length + i : i - 1));
    if (!sel.length || sel.some((i) => !Number.isInteger(i) || i < 0 || i >= m.length)) return E.VALUE;
    return sel.map((i) => m[i]!);
  }),
  SORTBY: forte(([x, ...resto]) => {
    if (ehErro(x)) return x;
    const m = matriz(x ?? null);
    const chaves: Array<{ v: Escalar[]; o: number }> = [];
    for (let i = 0; i < resto.length; i += 2) {
      const v = matriz(resto[i] ?? null).flat();
      const o = resto[i + 1] === undefined ? 1 : paraNumero(resto[i + 1]!);
      if (ehErro(o)) return o;
      if (v.length !== m.length || (o !== 1 && o !== -1)) return E.VALUE;
      chaves.push({ v, o });
    }
    if (!chaves.length) return E.VALUE;
    const peso = (v: Escalar): number => (v instanceof ErroF ? 3 : v === null ? 2 : 0);
    return m
      .map((linha, i) => ({ linha, i }))
      .sort((a, b) => {
        for (const k of chaves) {
          const va = k.v[a.i] ?? null;
          const vb = k.v[b.i] ?? null;
          const d = peso(va) || peso(vb) ? peso(va) - peso(vb) : k.o * comparar(va, vb);
          if (d) return d;
        }
        return a.i - b.i;
      })
      .map((x) => x.linha);
  }),
  TEXTSPLIT: forte(([t, colSep, linSep], c) => {
    const s = paraTextoV(t ?? null, c.regiao);
    if (ehErro(s)) return s;
    const cs = colSep === undefined ? null : paraTextoV(colSep, c.regiao);
    const ls = linSep === undefined ? null : paraTextoV(linSep, c.regiao);
    if (ehErro(cs) || ehErro(ls)) return E.VALUE;
    if (!cs && !ls) return E.VALUE;
    const linhas = ls ? s.split(ls) : [s];
    const m = linhas.map((l) => (cs ? l.split(cs) : [l]));
    const w = Math.max(...m.map((r) => r.length));
    return m.map((r) => Array.from({ length: w }, (_, j) => r[j] ?? E.NA));
  }),
  TRANSPOSE: forte(([x]) => {
    const m = matriz(x ?? null);
    return (m[0] ?? []).map((_, c) => m.map((linha) => linha[c] ?? null));
  }),
  SEQUENCE: forte(([nl, nc, ini, passo]) => {
    const n = [nl === undefined ? 1 : paraNumero(nl), nc === undefined ? 1 : paraNumero(nc), ini === undefined ? 1 : paraNumero(ini), passo === undefined ? 1 : paraNumero(passo)];
    for (const x of n) if (ehErro(x)) return x;
    const [L, C, I, P] = n.map(Number) as [number, number, number, number];
    const filas = Math.trunc(L);
    const cols = Math.trunc(C);
    if (filas < 1 || cols < 1) return E.VALUE;
    if (filas * cols > 1_000_000) return E.NUM;
    return Array.from({ length: filas }, (_, i) => Array.from({ length: cols }, (_, j) => I + (i * cols + j) * P));
  }),
  UNIQUE: forte(([x, porCol, unica]) => {
    if (ehErro(x)) return x;
    let m = matriz(x ?? null);
    const colunas = porCol !== undefined && paraBool(porCol) === true;
    const exatamente = unica !== undefined && paraBool(unica) === true;
    if (colunas) m = (m[0] ?? []).map((_, c) => m.map((linha) => linha[c] ?? null));
    const chaveDe = (linha: Escalar[]): string => JSON.stringify(linha.map((v) => (typeof v === "string" ? v.toLowerCase() : v instanceof ErroF ? v.codigo : v)));
    const contagem = new Map<string, number>();
    for (const linha of m) contagem.set(chaveDe(linha), (contagem.get(chaveDe(linha)) ?? 0) + 1);
    const vistos = new Set<string>();
    const fora: Escalar[][] = [];
    for (const linha of m) {
      const k = chaveDe(linha);
      if (exatamente ? contagem.get(k) !== 1 : vistos.has(k)) continue;
      vistos.add(k);
      fora.push(linha);
    }
    if (!fora.length) return E.NA; // o Excel devolve #CALC!; aqui, #N/D
    return colunas ? (fora[0] ?? []).map((_, c) => fora.map((linha) => linha[c] ?? null)) : fora;
  }),
  SORT: forte(([x, indice, ordem, porCol]) => {
    if (ehErro(x)) return x;
    let m = matriz(x ?? null);
    const colunas = porCol !== undefined && paraBool(porCol) === true;
    const k = indice === undefined ? 1 : paraNumero(indice);
    const o = ordem === undefined ? 1 : paraNumero(ordem);
    if (ehErro(k)) return k;
    if (ehErro(o)) return o;
    if (o !== 1 && o !== -1) return E.VALUE;
    if (colunas) m = (m[0] ?? []).map((_, c) => m.map((linha) => linha[c] ?? null));
    if (!Number.isInteger(k) || k < 1 || k > (m[0]?.length ?? 0)) return E.VALUE;
    // erros vão para o fim; vazios depois dos valores
    const peso = (v: Escalar): number => (v instanceof ErroF ? 3 : v === null ? 2 : 0);
    const fora = m
      .map((linha, i) => ({ linha, i }))
      .sort((a, b) => {
        const va = a.linha[k - 1] ?? null;
        const vb = b.linha[k - 1] ?? null;
        const pa = peso(va);
        const pb = peso(vb);
        if (pa || pb) return pa - pb || a.i - b.i;
        return o * comparar(va, vb) || a.i - b.i;
      })
      .map((x) => x.linha);
    return colunas ? (fora[0] ?? []).map((_, c) => fora.map((linha) => linha[c] ?? null)) : fora;
  }),
  FILTER: forte(([x, inclui, vazio]) => {
    if (ehErro(x)) return x;
    if (ehErro(inclui)) return inclui;
    const m = matriz(x ?? null);
    const t = matriz(inclui ?? null);
    const porLinha = t.length === m.length && (t[0]?.length ?? 0) === 1;
    const porColuna = !porLinha && t.length === 1 && (t[0]?.length ?? 0) === (m[0]?.length ?? 0);
    if (!porLinha && !porColuna) return E.VALUE;
    const marcas = porLinha ? t.map((r) => r[0] ?? null) : (t[0] ?? []);
    const ok: boolean[] = [];
    for (const v of marcas) {
      if (v instanceof ErroF) return v;
      const n = typeof v === "string" ? E.VALUE : paraNumero(v ?? 0);
      if (ehErro(n)) return n;
      ok.push(n !== 0);
    }
    const fora = porLinha ? m.filter((_, i) => ok[i]) : m.map((linha) => linha.filter((_, j) => ok[j]));
    if (!fora.length || !(fora[0]?.length)) return vazio === undefined ? E.NA : vazio;
    return fora;
  }),
  INDEX: forte(([tab, l, k]) => {
    const m = matriz(tab ?? null);
    let li = l === undefined ? 0 : paraNumero(l);
    let ci = k === undefined ? 0 : paraNumero(k);
    if (ehErro(li)) return li;
    if (ehErro(ci)) return ci;
    if (m.length === 1 && k === undefined) {
      ci = li;
      li = 1;
    }
    if (li < 0 || ci < 0 || li > m.length || ci > (m[0]?.length ?? 0)) return E.REF;
    if (li === 0 && ci === 0) return m;
    if (li === 0) return m.map((r) => [r[ci - 1] ?? null]);
    if (ci === 0) return [m[li - 1] ?? []];
    return m[li - 1]![ci - 1] ?? null;
  }),
  LEFT: forte(([t, n], c) => {
    const s = paraTextoV(t ?? null, c.regiao);
    const k = n === undefined ? 1 : paraNumero(n);
    return ehErro(s) ? s : ehErro(k) ? k : k < 0 ? E.VALUE : s.slice(0, Math.trunc(k));
  }),
  RIGHT: forte(([t, n], c) => {
    const s = paraTextoV(t ?? null, c.regiao);
    const k = n === undefined ? 1 : paraNumero(n);
    return ehErro(s) ? s : ehErro(k) ? k : k < 0 ? E.VALUE : k === 0 ? "" : s.slice(-Math.trunc(k));
  }),
  MID: forte(([t, i, n], c) => {
    const s = paraTextoV(t ?? null, c.regiao);
    const a = paraNumero(i ?? null);
    const k = paraNumero(n ?? null);
    return ehErro(s) ? s : ehErro(a) ? a : ehErro(k) ? k : a < 1 || k < 0 ? E.VALUE : s.substr(Math.trunc(a) - 1, Math.trunc(k));
  }),
  LEN: texto1((t) => [...t].length),
  UPPER: texto1((t) => t.toUpperCase()),
  LOWER: texto1((t) => t.toLowerCase()),
  PROPER: texto1((t) => t.toLowerCase().replace(/(^|[^\p{L}])(\p{L})/gu, (_, a: string, b: string) => a + b.toUpperCase())),
  TRIM: texto1((t) => t.trim().replace(/ +/g, " ")),
  CONCATENATE: forte((vs, c) => {
    let s = "";
    for (const v of vs) {
      const t = paraTextoV(v, c.regiao);
      if (ehErro(t)) return t;
      s += t;
    }
    return s;
  }),
  CONCAT: forte((vs, c) => {
    let s = "";
    for (const x of vs.flatMap(achatar)) {
      const t = paraTextoV(x, c.regiao);
      if (ehErro(t)) return t;
      s += t;
    }
    return s;
  }),
  TEXTJOIN: forte(([sep, ign, ...vs], c) => {
    const d = paraTextoV(sep ?? "", c.regiao);
    if (ehErro(d)) return d;
    const ignora = ign !== undefined && paraBool(ign) === true;
    const partes: string[] = [];
    for (const x of vs.flatMap(achatar)) {
      const t = paraTextoV(x, c.regiao);
      if (ehErro(t)) return t;
      if (!(ignora && t === "")) partes.push(t);
    }
    return partes.join(d);
  }),
  SUBSTITUTE: forte(([t, de, para, n], c) => {
    const s = paraTextoV(t ?? null, c.regiao);
    const a = paraTextoV(de ?? null, c.regiao);
    const b = paraTextoV(para ?? null, c.regiao);
    if (ehErro(s)) return s;
    if (ehErro(a)) return a;
    if (ehErro(b)) return b;
    if (a === "") return s;
    if (n === undefined) return s.split(a).join(b);
    const k = paraNumero(n);
    if (ehErro(k)) return k;
    let achados = 0;
    let i = -1;
    for (;;) {
      i = s.indexOf(a, i + 1);
      if (i < 0) return s;
      if (++achados === k) return s.slice(0, i) + b + s.slice(i + a.length);
    }
  }),
  REPLACE: forte(([t, i, n, novo], c) => {
    const s = paraTextoV(t ?? null, c.regiao);
    const a = paraNumero(i ?? null);
    const k = paraNumero(n ?? null);
    const b = paraTextoV(novo ?? null, c.regiao);
    if (ehErro(s)) return s;
    if (ehErro(a)) return a;
    if (ehErro(k)) return k;
    if (ehErro(b)) return b;
    return s.slice(0, Math.trunc(a) - 1) + b + s.slice(Math.trunc(a) - 1 + Math.trunc(k));
  }),
  FIND: forte(([q, t, i], c) => {
    const a = paraTextoV(q ?? null, c.regiao);
    const s = paraTextoV(t ?? null, c.regiao);
    const k = i === undefined ? 1 : paraNumero(i);
    if (ehErro(a)) return a;
    if (ehErro(s)) return s;
    if (ehErro(k)) return k;
    const p = s.indexOf(a, Math.trunc(k) - 1);
    return p < 0 ? E.VALUE : p + 1;
  }),
  SEARCH: forte(([q, t, i], c) => {
    const a = paraTextoV(q ?? null, c.regiao);
    const s = paraTextoV(t ?? null, c.regiao);
    const k = i === undefined ? 1 : paraNumero(i);
    if (ehErro(a)) return a;
    if (ehErro(s)) return s;
    if (ehErro(k)) return k;
    const re = new RegExp(a.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/\*/g, ".*").replace(/\?/g, "."), "i");
    const m = re.exec(s.slice(Math.trunc(k) - 1));
    return m ? m.index + Math.trunc(k) : E.VALUE;
  }),
  REPT: forte(([t, n], c) => {
    const s = paraTextoV(t ?? null, c.regiao);
    const k = paraNumero(n ?? null);
    return ehErro(s) ? s : ehErro(k) ? k : k < 0 ? E.VALUE : s.repeat(Math.trunc(k));
  }),
  EXACT: forte(([a, b], c) => {
    const x = paraTextoV(a ?? null, c.regiao);
    const y = paraTextoV(b ?? null, c.regiao);
    return ehErro(x) ? x : ehErro(y) ? y : x === y;
  }),
  TEXT: forte(([v, f], c) => {
    const x = primeiro(v ?? null);
    const fmt = paraTextoV(f ?? "", c.regiao);
    if (ehErro(x)) return x;
    if (ehErro(fmt)) return fmt;
    return formatarValor(x, fmt, c.regiao);
  }),
  VALUE: forte(([v]) => paraNumero(v ?? null)),
  ISNUMBER: forte(([v]) => typeof primeiro(v ?? null) === "number"),
  ISTEXT: forte(([v]) => typeof primeiro(v ?? null) === "string"),
  ISBLANK: forte(([v]) => primeiro(v ?? null) === null),
  ISERROR: forte(([v]) => ehErro(primeiro(v ?? null))),
  ISNA: forte(([v]) => {
    const x = primeiro(v ?? null);
    return ehErro(x) && x.codigo === "#N/A";
  }),
  NA: () => E.NA,
  TODAY: (_, c) => serialDeAgora(c.agora, false),
  NOW: (_, c) => serialDeAgora(c.agora, true),
  DATE: forte(([a, m, d]) => {
    const y = paraNumero(a ?? null);
    const mo = paraNumero(m ?? null);
    const di = paraNumero(d ?? null);
    if (ehErro(y)) return y;
    if (ehErro(mo)) return mo;
    if (ehErro(di)) return di;
    const dt = new Date(Date.UTC(Math.trunc(y), Math.trunc(mo) - 1, Math.trunc(di)));
    return serialDeData(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate()) ?? E.NUM;
  }),
  YEAR: um((x) => dataDeSerial(x).getUTCFullYear()),
  MONTH: um((x) => dataDeSerial(x).getUTCMonth() + 1),
  DAY: um((x) => dataDeSerial(x).getUTCDate()),
  WEEKDAY: forte(([a, t]) => {
    const x = paraNumero(a ?? null);
    const tipo = t === undefined ? 1 : paraNumero(t);
    if (ehErro(x)) return x;
    if (ehErro(tipo)) return tipo;
    const d = dataDeSerial(x).getUTCDay();
    return tipo === 2 ? ((d + 6) % 7) + 1 : tipo === 3 ? (d + 6) % 7 : d + 1;
  }),
  // ---- mais funções (condições, datas, texto, matemática, procura, finanças)
  AVERAGEIFS: forte(([media, ...resto]) => {
    const r = agregarSe(media, resto);
    return ehErro(r) ? r : r.length ? r.reduce((x, y) => x + y, 0) / r.length : E.DIV0;
  }),
  MAXIFS: forte(([alvo, ...resto]) => {
    const r = agregarSe(alvo, resto);
    return ehErro(r) ? r : r.length ? Math.max(...r) : 0;
  }),
  MINIFS: forte(([alvo, ...resto]) => {
    const r = agregarSe(alvo, resto);
    return ehErro(r) ? r : r.length ? Math.min(...r) : 0;
  }),
  IFNA: (a, c) => {
    const v = avaliar(a[0] ?? { t: "vazio" }, c);
    const p = primeiro(v);
    return ehErro(p) && p.codigo === "#N/A" ? avaliar(a[1] ?? { t: "vazio" }, c) : v;
  },
  SWITCH: (a, c) => {
    const x = primeiro(avaliar(a[0] ?? { t: "vazio" }, c));
    if (ehErro(x)) return x;
    let i = 1;
    for (; i + 1 < a.length; i += 2) {
      const y = primeiro(avaliar(a[i]!, c));
      if (!ehErro(y) && ordemTipo(x) === ordemTipo(y) && comparar(x, y) === 0) return avaliar(a[i + 1]!, c);
    }
    return i < a.length ? avaliar(a[i]!, c) : E.NA;
  },
  XOR: forte((vs) => {
    let n = 0;
    for (const x of vs.flatMap(achatar)) {
      if (x === null || typeof x === "string") continue;
      const b = paraBool(x);
      if (ehErro(b)) return b;
      if (b) n++;
    }
    return n % 2 === 1;
  }),
  EDATE: dois((d, m) => somarMeses(d, m, false)),
  EOMONTH: dois((d, m) => somarMeses(d, m, true)),
  DATEDIF: forte(([a, b, u], c) => {
    const x = paraNumero(a ?? null);
    const y = paraNumero(b ?? null);
    const unidade = paraTextoV(u ?? "", c.regiao);
    if (ehErro(x)) return x;
    if (ehErro(y)) return y;
    if (ehErro(unidade)) return unidade;
    if (y < x) return E.NUM;
    const d1 = dataDeSerial(x);
    const d2 = dataDeSerial(y);
    const meses = (d2.getUTCFullYear() - d1.getUTCFullYear()) * 12 + d2.getUTCMonth() - d1.getUTCMonth() - (d2.getUTCDate() < d1.getUTCDate() ? 1 : 0);
    switch (unidade.toUpperCase()) {
      case "D": return Math.floor(y) - Math.floor(x);
      case "M": return meses;
      case "Y": return Math.floor(meses / 12);
      case "YM": return meses % 12;
      case "MD": {
        const ref = new Date(Date.UTC(d2.getUTCFullYear(), d2.getUTCMonth() - (d2.getUTCDate() < d1.getUTCDate() ? 1 : 0), d1.getUTCDate()));
        return Math.round((d2.getTime() - ref.getTime()) / 86_400_000);
      }
      case "YD": {
        let ref = new Date(Date.UTC(d2.getUTCFullYear(), d1.getUTCMonth(), d1.getUTCDate()));
        if (ref > d2) ref = new Date(Date.UTC(d2.getUTCFullYear() - 1, d1.getUTCMonth(), d1.getUTCDate()));
        return Math.round((d2.getTime() - ref.getTime()) / 86_400_000);
      }
      default: return E.NUM;
    }
  }),
  DAYS: dois((fim, ini) => Math.floor(fim) - Math.floor(ini)),
  NETWORKDAYS: forte(([a, b, f]) => {
    const x = paraNumero(a ?? null);
    const y = paraNumero(b ?? null);
    if (ehErro(x)) return x;
    if (ehErro(y)) return y;
    const feriados = feriadosDe(f);
    if (ehErro(feriados)) return feriados;
    const [ini, fim, sinal] = x <= y ? [Math.floor(x), Math.floor(y), 1] : [Math.floor(y), Math.floor(x), -1];
    let n = 0;
    for (let d = ini; d <= fim; d++) if (diaUtil(d, feriados)) n++;
    return n * sinal;
  }),
  WORKDAY: forte(([a, b, f]) => {
    const x = paraNumero(a ?? null);
    const dias = paraNumero(b ?? null);
    if (ehErro(x)) return x;
    if (ehErro(dias)) return dias;
    const feriados = feriadosDe(f);
    if (ehErro(feriados)) return feriados;
    let d = Math.floor(x);
    const passo = dias < 0 ? -1 : 1;
    for (let falta = Math.abs(Math.trunc(dias)); falta > 0; ) {
      d += passo;
      if (diaUtil(d, feriados)) falta--;
    }
    return d;
  }),
  HOUR: um((x) => Math.floor(segundosDoDia(x) / 3600)),
  MINUTE: um((x) => Math.floor(segundosDoDia(x) / 60) % 60),
  SECOND: um((x) => segundosDoDia(x) % 60),
  TIME: forte(([h, m, sg]) => {
    const n = [h, m, sg].map((x) => paraNumero(x ?? null));
    for (const x of n) if (ehErro(x)) return x;
    const [hh, mm, ss] = n as number[];
    const t = (Math.trunc(hh!) * 3600 + Math.trunc(mm!) * 60 + Math.trunc(ss!)) / 86400;
    return t < 0 ? E.NUM : t - Math.floor(t);
  }),
  DATEVALUE: texto1((t) => {
    const x = t.trim();
    let m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(x);
    if (m) return serialDeData(+m[1]!, +m[2]!, +m[3]!) ?? E.VALUE;
    m = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})/.exec(x);
    if (m) {
      const ano = m[3]!.length === 2 ? 2000 + +m[3]! - (+m[3]! >= 30 ? 100 : 0) : +m[3]!;
      return serialDeData(ano, +m[2]!, +m[1]!) ?? E.VALUE;
    }
    return E.VALUE;
  }),
  WEEKNUM: forte(([a, t]) => {
    const x = paraNumero(a ?? null);
    const tipo = t === undefined ? 1 : paraNumero(t);
    if (ehErro(x)) return x;
    if (ehErro(tipo)) return tipo;
    if (tipo === 21) return semanaIso(x);
    const d = dataDeSerial(x);
    const inicioAno = Date.UTC(d.getUTCFullYear(), 0, 1);
    const diaSemana1 = new Date(inicioAno).getUTCDay();
    const comeca = tipo === 2 || tipo === 11 ? 1 : 0;
    const desloc = (diaSemana1 - comeca + 7) % 7;
    return Math.floor((Math.round((d.getTime() - inicioAno) / 86_400_000) + desloc) / 7) + 1;
  }),
  ISOWEEKNUM: um((x) => semanaIso(x)),
  CHAR: forte(([a]) => {
    const n = paraNumero(a ?? null);
    if (ehErro(n)) return n;
    const k = Math.trunc(n);
    // 128–159 no Windows-1252 (o "ANSI" do Excel) não são os mesmos do Unicode
    return k < 1 || k > 255 ? E.VALUE : k >= 128 && k < 160 ? "€\u0081‚ƒ„…†‡ˆ‰Š‹Œ\u008DŽ\u008F\u0090‘’“”•–—˜™š›œ\u009DžŸ"[k - 128]! : String.fromCharCode(k);
  }),
  UNICHAR: forte(([a]) => {
    const n = paraNumero(a ?? null);
    return ehErro(n) ? n : n < 1 || n > 0x10ffff ? E.VALUE : String.fromCodePoint(Math.trunc(n));
  }),
  CODE: texto1((t) => (t === "" ? E.VALUE : t.charCodeAt(0))),
  UNICODE: texto1((t) => (t === "" ? E.VALUE : t.codePointAt(0)!)),
  CLEAN: texto1((t) => t.replace(/[\x00-\x1f]/g, "")),
  NUMBERVALUE: forte(([a, d, m], c) => {
    const t = paraTextoV(a ?? "", c.regiao);
    if (ehErro(t)) return t;
    const dec = d === undefined ? c.regiao.decimal : paraTextoV(d, c.regiao);
    const mil = m === undefined ? (c.regiao.decimal === "," ? "." : ",") : paraTextoV(m, c.regiao);
    if (ehErro(dec)) return dec;
    if (ehErro(mil)) return mil;
    let x = t.replace(/\s/g, "").split(mil || "\0").join("");
    const pct = (x.match(/%/g) ?? []).length;
    x = x.replace(/%/g, "").replace(dec || ".", ".");
    if (x === "") return 0;
    const n = Number(x);
    return Number.isFinite(n) ? n / 100 ** pct : E.VALUE;
  }),
  TEXTBEFORE: forte(([a, b, n], c) => textoAntesDepois(a, b, n, c, true)),
  TEXTAFTER: forte(([a, b, n], c) => textoAntesDepois(a, b, n, c, false)),
  MROUND: dois((x, m) => (m === 0 ? 0 : x * m < 0 ? E.NUM : Math.round(x / m + 1e-12 * Math.sign(x / m)) * m)),
  EVEN: um((x) => Math.sign(x) * Math.ceil(Math.abs(x) / 2) * 2),
  ODD: um((x) => {
    const y = Math.ceil(Math.abs(x));
    return (x < 0 ? -1 : 1) * (y % 2 === 1 ? y : y + 1);
  }),
  QUOTIENT: dois((a, b) => (b === 0 ? E.DIV0 : Math.trunc(a / b))),
  GCD: comNum((n) => n.reduce((a, b) => mdc(Math.trunc(a), Math.trunc(b)), 0)),
  LCM: comNum((n) => n.reduce((a, b) => (a === 0 || b === 0 ? 0 : Math.abs(Math.trunc(a) * Math.trunc(b)) / mdc(Math.trunc(a), Math.trunc(b))), 1)),
  FACT: um((x) => {
    if (x < 0) return E.NUM;
    let r = 1;
    for (let i = 2; i <= Math.trunc(x); i++) r *= i;
    return r;
  }),
  RADIANS: um((x) => (x * Math.PI) / 180),
  DEGREES: um((x) => (x * 180) / Math.PI),
  SIN: um(Math.sin),
  COS: um(Math.cos),
  TAN: um(Math.tan),
  ASIN: um((x) => (Math.abs(x) > 1 ? E.NUM : Math.asin(x))),
  ACOS: um((x) => (Math.abs(x) > 1 ? E.NUM : Math.acos(x))),
  ATAN: um(Math.atan),
  ATAN2: dois((x, y) => (x === 0 && y === 0 ? E.DIV0 : Math.atan2(y, x))),
  RAND: () => Math.random(),
  RANDBETWEEN: dois((a, b) => (a > b ? E.NUM : Math.ceil(a) + Math.floor(Math.random() * (Math.floor(b) - Math.ceil(a) + 1)))),
  SUMSQ: comNum((n) => n.reduce((s, x) => s + x * x, 0)),
  OFFSET: (a, c) => avaliar(referenciaDinamica({ t: "fn", nome: "OFFSET", args: a }, c), c),
  INDIRECT: (a, c) => avaliar(referenciaDinamica({ t: "fn", nome: "INDIRECT", args: a }, c), c),
  ROW: (a, c) => {
    if (!a.length) return c.l === undefined ? E.VALUE : c.l + 1;
    const n = semNome(a[0], c);
    if (n?.t === "ref") return n.p.l + 1;
    if (n?.t !== "range") return E.VALUE;
    const l1 = Math.min(n.a.l, n.b.l);
    const l2 = Math.max(n.a.l, n.b.l);
    if (l1 === l2) return l1 + 1;
    // coluna inteira: só até onde a planilha tem linhas
    const fim = l2 === LIM_L ? Math.max(l1, (c.p.abas[abaIndice(c, n.aba)]?.linhas ?? 1) - 1) : l2;
    return Array.from({ length: fim - l1 + 1 }, (_, i) => [l1 + i + 1]);
  },
  COLUMN: (a, c) => {
    if (!a.length) return c.c === undefined ? E.VALUE : c.c + 1;
    const n = semNome(a[0], c);
    if (n?.t === "ref") return n.p.c + 1;
    if (n?.t !== "range") return E.VALUE;
    const c1 = Math.min(n.a.c, n.b.c);
    const c2 = Math.max(n.a.c, n.b.c);
    if (c1 === c2) return c1 + 1;
    return [Array.from({ length: c2 - c1 + 1 }, (_, i) => c1 + i + 1)];
  },
  ROWS: (a, c) => {
    const n = semNome(a[0], c);
    if (n?.t === "ref") return 1;
    if (n?.t === "range") return Math.abs(n.b.l - n.a.l) + 1;
    const v = n ? avaliar(n, c) : E.VALUE;
    return ehErro(v) ? v : matriz(v).length;
  },
  COLUMNS: (a, c) => {
    const n = semNome(a[0], c);
    if (n?.t === "ref") return 1;
    if (n?.t === "range") return Math.abs(n.b.c - n.a.c) + 1;
    const v = n ? avaliar(n, c) : E.VALUE;
    return ehErro(v) ? v : (matriz(v)[0]?.length ?? 1);
  },
  LOOKUP: forte(([alvo, vetor, resultado]) => {
    const x = primeiro(alvo ?? null);
    if (ehErro(x)) return x;
    const lista = achatar(vetor ?? null);
    const i = procurar(x, lista, 1);
    if (i < 0) return E.NA;
    const r = resultado === undefined ? lista : achatar(resultado);
    return r[i] ?? E.NA;
  }),
  ISERR: forte(([a]) => {
    const x = primeiro(a ?? null);
    return ehErro(x) && x.codigo !== "#N/A";
  }),
  ISLOGICAL: forte(([a]) => typeof primeiro(a ?? null) === "boolean"),
  ISNONTEXT: forte(([a]) => typeof primeiro(a ?? null) !== "string"),
  ISEVEN: forte(([a]) => {
    const x = paraNumero(a ?? null);
    return ehErro(x) ? x : Math.trunc(Math.abs(x)) % 2 === 0;
  }),
  ISODD: forte(([a]) => {
    const x = paraNumero(a ?? null);
    return ehErro(x) ? x : Math.trunc(Math.abs(x)) % 2 === 1;
  }),
  N: forte(([a]) => {
    const x = primeiro(a ?? null);
    return typeof x === "number" ? x : typeof x === "boolean" ? +x : ehErro(x) ? x : 0;
  }),
  T: forte(([a]) => {
    const x = primeiro(a ?? null);
    return typeof x === "string" ? x : ehErro(x) ? x : "";
  }),
  PMT: forte((vs) => financeira(vs, 3, ([taxa, n, pv, fv = 0, tipo = 0]) => {
    if (n === 0) return E.NUM;
    if (taxa === 0) return -(pv! + fv) / n!;
    const f = (1 + taxa!) ** n!;
    return -(taxa! * (pv! * f + fv)) / ((1 + taxa! * tipo) * (f - 1));
  })),
  FV: forte((vs) => financeira(vs, 3, ([taxa, n, pmt, pv = 0, tipo = 0]) => {
    if (taxa === 0) return -(pv + pmt! * n!);
    const f = (1 + taxa!) ** n!;
    return -(pv * f + (pmt! * (1 + taxa! * tipo) * (f - 1)) / taxa!);
  })),
  PV: forte((vs) => financeira(vs, 3, ([taxa, n, pmt, fv = 0, tipo = 0]) => {
    if (taxa === 0) return -(fv + pmt! * n!);
    const f = (1 + taxa!) ** n!;
    return -(fv + (pmt! * (1 + taxa! * tipo) * (f - 1)) / taxa!) / f;
  })),
  NPER: forte((vs) => financeira(vs, 3, ([taxa, pmt, pv, fv = 0, tipo = 0]) => {
    if (taxa === 0) return pmt === 0 ? E.NUM : -(pv! + fv) / pmt!;
    const k = pmt! * (1 + taxa! * tipo);
    const r = (k - fv * taxa!) / (k + pv! * taxa!);
    return r <= 0 ? E.NUM : Math.log(r) / Math.log(1 + taxa!);
  })),
  NPV: forte(([taxa, ...vs]) => {
    const t = paraNumero(taxa ?? null);
    if (ehErro(t)) return t;
    const n = numeros(vs);
    if (ehErro(n)) return n;
    return n.reduce((s, x, i) => s + x / (1 + t) ** (i + 1), 0);
  }),
  IRR: forte(([vs, palpite]) => {
    const n = numeros([vs ?? null]);
    if (ehErro(n)) return n;
    const g = palpite === undefined ? 0.1 : paraNumero(palpite);
    if (ehErro(g)) return g;
    if (!n.some((x) => x > 0) || !n.some((x) => x < 0)) return E.NUM;
    return newton((r) => n.reduce((s, x, i) => s + x / (1 + r) ** i, 0), g);
  }),
  RATE: forte((vs) => financeira(vs, 3, ([n, pmt, pv, fv = 0, tipo = 0, palpite = 0.1]) =>
    newton((r) => (r === 0 ? pv! + pmt! * n! + fv : pv! * (1 + r) ** n! + (pmt! * (1 + r * tipo) * ((1 + r) ** n! - 1)) / r + fv), palpite))),
};

/** Nomes (em inglês) de todas as funções que o U2 calcula. */
export const NOMES_DAS_FUNCOES: readonly string[] = Object.keys(FUNCOES);

// ------------------------------------------------------------------ recálculo da planilha

export interface OpcoesRecalculo {
  regiao?: Regiao;
  /** Só calcula fórmulas que não têm valor guardado (ao abrir um arquivo): o que já vem calculado do Excel não é tocado. */
  somenteSemValor?: boolean;
  agora?: Date;
  /**
   * Só o que mudou: recalcula as fórmulas que dependem dessas células (e as próprias, se tiverem fórmula).
   * Quem usa isto garante que nada além dessas células mudou desde o último `recalcular`.
   */
  mudadas?: Mudadas[];
}

const valorDaCelula = (cel: Celula | undefined): Escalar => (!cel ? null : cel.erro ? new ErroF(String(cel.valor)) : cel.valor);

/** Recalcula as fórmulas. Funções ainda não suportadas mantêm o valor guardado. Devolve quantas células mudaram. */
/** Formato e texto do último cálculo de cada célula com fórmula. */
const FORMATADAS = new WeakMap<Celula, { fmt: string; texto: string; regiao: Regiao }>();

// árvore de cada fórmula guardada entre um recálculo e outro (as árvores não são alteradas depois de prontas)
const ARVORES = new Map<string, Nodo>();
function arvoreDe(formula: string): Nodo {
  let n = ARVORES.get(formula);
  if (!n) {
    if (ARVORES.size > 300_000) ARVORES.clear();
    ARVORES.set(formula, (n = analisar(formula)));
  }
  return n;
}

/** Funções cujo resultado, se for uma matriz, se espalha pelas células vizinhas (derrame). */
const RAIZ_DERRAMA = new Set(["GROUPBY", "PIVOTBY", "SORT", "FILTER", "UNIQUE", "SEQUENCE", "TRANSPOSE", "SORTBY", "TAKE", "DROP", "CHOOSECOLS", "CHOOSEROWS", "HSTACK", "VSTACK", "TOCOL", "TOROW", "TEXTSPLIT", "MMULT", "MAP", "SCAN", "BYROW", "BYCOL", "MAKEARRAY", "REDUCE", "EXPAND", "WRAPROWS", "WRAPCOLS", "RANDARRAY"]);
/** Fórmulas que dependem de onde estão: tabela (`[@Coluna]`), LIN() e COL() sem argumento (também pela função passada pelo nome). */
const precisaDoLugar = (formula: string): boolean => formula.includes("[") || /\b(?:ROW|COLUMN)\(\)|SINGLE\(/.test(formula);
/** Teste barato antes de analisar a fórmula: só quem cita uma dessas funções pode derramar. */
const PODE_DERRAMAR = /(?:GROUPBY|PIVOTBY|SORT|FILTER|UNIQUE|SEQUENCE|TRANSPOSE|SORTBY|TAKE|DROP|CHOOSECOLS|CHOOSEROWS|HSTACK|VSTACK|TOCOL|TOROW|TEXTSPLIT|MMULT|MAP|SCAN|BYROW|BYCOL|MAKEARRAY|REDUCE|EXPAND|WRAPROWS|WRAPCOLS|RANDARRAY)\(/;
const raizDerrama = (formula: string): boolean => {
  try {
    const n = arvoreDe(formula);
    return n.t === "fn" && RAIZ_DERRAMA.has(n.nome);
  } catch {
    return false;
  }
};

/** A fórmula começa por uma função que derrama sozinha (matriz dinâmica)? Senão, `t="array"` no arquivo é Ctrl+Shift+Enter. */
export const ehMatrizDinamica = (formula: string): boolean => raizDerrama(formula);

/**
 * Fórmula matricial clássica: preenche o intervalo fixo a partir da origem. Uma linha (ou coluna) só se repete
 * pelas outras, como no Excel; o que não tem valor vira #N/D. Devolve o valor da origem.
 */
function preencherMatriz(p: Planilha, aba: Aba, l0: number, c0: number, cel: Celula, r: Escalar | Escalar[][], regiao: Regiao): Escalar {
  const { filas, cols } = cel.matriz!;
  const m: Escalar[][] = ehMatriz(r) ? r : [[r]];
  const ponto = (i: number, j: number): Escalar => {
    const li = m.length === 1 ? 0 : i;
    const linha = m[li];
    if (!linha) return E.NA;
    const cj = linha.length === 1 ? 0 : j;
    return cj < linha.length ? (linha[cj] ?? null) : E.NA;
  };
  for (let i = 0; i < filas; i++) {
    for (let j = 0; j < cols; j++) {
      if (i === 0 && j === 0) continue;
      const k = chave(l0 + i, c0 + j);
      const x: Celula = aba.celulas.get(k) ?? { valor: null, texto: "", estilo: 0 };
      delete x.formula;
      const v = ponto(i, j);
      if (ehErro(v)) {
        x.valor = v.codigo;
        x.texto = v.codigo;
        x.erro = true;
      } else {
        x.valor = v;
        x.texto = formatarValor(v, p.estilos[x.estilo]?.formato ?? "General", regiao);
        delete x.erro;
      }
      x.deOrigem = { l: l0, c: c0 };
      aba.celulas.set(k, x);
    }
  }
  // o derrame do mesmo tamanho faz o resto do programa (gravar t="array", varrer órfãs) tratar igual
  cel.derrame = { filas, cols };
  PLANILHAS_COM_DERRAME.add(p);
  return ponto(0, 0);
}

/** Tira o derrame antigo da origem (só as células marcadas como dela) e devolve as vazias para o estado de antes. */
function limparDerrame(aba: Aba, l0: number, c0: number, cel: Celula): void {
  const d = cel.derrame;
  delete cel.derrame;
  if (!d) return;
  for (let l = l0; l < l0 + d.filas; l++) {
    for (let c = c0; c < c0 + d.cols; c++) {
      if (l === l0 && c === c0) continue;
      const k = chave(l, c);
      const x = aba.celulas.get(k);
      if (!x || x.deOrigem?.l !== l0 || x.deOrigem?.c !== c0) continue;
      if (x.estilo === 0) aba.celulas.delete(k);
      else {
        x.valor = null;
        x.texto = "";
        delete x.erro;
        delete x.deOrigem;
      }
    }
  }
}

/** Espalha a matriz a partir da origem. Devolve o valor da origem (ou #SPILL! se algo ocupa o caminho). */
function derramar(p: Planilha, aba: Aba, l0: number, c0: number, cel: Celula, m: Escalar[][], regiao: Regiao): Escalar {
  if (!m.length || !m[0]?.length) return E.CALC;
  limparDerrame(aba, l0, c0, cel);
  const filas = m.length;
  const cols = m[0]?.length ?? 0;
  if (filas * cols <= 1) return m[0]?.[0] ?? null;
  if (l0 + filas - 1 > LIM_L || c0 + cols - 1 > LIM_C) return E.SPILL;
  for (let l = l0; l < l0 + filas; l++) {
    for (let c = c0; c < c0 + cols; c++) {
      if (l === l0 && c === c0) continue;
      const x = aba.celulas.get(chave(l, c));
      if (x && (x.formula !== undefined || x.valor !== null)) {
        PLANILHAS_COM_DERRAME.add(p); // liberar o caminho precisa recalcular esta célula, que não depende dele
        return E.SPILL;
      }
    }
  }
  for (let l = 0; l < filas; l++) {
    for (let c = 0; c < cols; c++) {
      if (l === 0 && c === 0) continue;
      const k = chave(l0 + l, c0 + c);
      const x: Celula = aba.celulas.get(k) ?? { valor: null, texto: "", estilo: 0 };
      const v = m[l]?.[c] ?? null;
      if (ehErro(v)) {
        x.valor = v.codigo;
        x.texto = v.codigo;
        x.erro = true;
      } else {
        x.valor = v;
        x.texto = formatarValor(v, p.estilos[x.estilo]?.formato ?? "General", regiao);
        delete x.erro;
      }
      x.deOrigem = { l: l0, c: c0 };
      aba.celulas.set(k, x);
    }
  }
  cel.derrame = { filas, cols };
  PLANILHAS_COM_DERRAME.add(p);
  return m[0]![0] ?? null;
}

/** Células marcadas como derramadas cuja origem sumiu (apagada, desfeita) ou não as alcança mais: viram vazias. */
function varrerOrfas(aba: Aba): void {
  for (const [k, x] of aba.celulas) {
    const o = x.deOrigem;
    if (!o) continue;
    const i = k.indexOf(",");
    const l = +k.slice(0, i);
    const c = +k.slice(i + 1);
    const origem = aba.celulas.get(chave(o.l, o.c));
    const d = origem?.derrame;
    if (origem && origem.formula !== undefined && d && l >= o.l && l < o.l + d.filas && c >= o.c && c < o.c + d.cols) continue;
    if (x.estilo === 0) aba.celulas.delete(k);
    else {
      x.valor = null;
      x.texto = "";
      delete x.erro;
      delete x.deOrigem;
    }
  }
}

export function recalcular(p: Planilha, o: OpcoesRecalculo = {}): number {
  const regiao = o.regiao ?? PT_BR;
  const tinhaDerrame = PLANILHAS_COM_DERRAME.has(p);
  if (tinhaDerrame && !o.somenteSemValor) for (const aba of p.abas) varrerOrfas(aba);
  // com derrame, a ordem e as vizinhas importam: recalcula tudo
  const afetadas = o.mudadas && !o.somenteSemValor && !tinhaDerrame ? formulasAfetadas(p, o.mudadas, arvoreDe) : null;
  if (!afetadas) esquecerDependencias(p);
  const sujas = afetadas ? new Set(afetadas.map((e) => e.cel)) : null;
  const feito = new Map<Celula, Escalar>();
  const emCurso = new Set<Celula>();
  /** Células sem fórmula (vazias ou preenchidas por um derrame) que alguma fórmula leu: se um derrame as mudar, é preciso outra passada. */
  const lidas = new Set<string>();
  let anotar = false;
  let relerDerrames = false;
  /** Faz a mudança num derrame e vê se ela mexeu em algo que já tinha sido lido. */
  const comDerrame = (ai: number, l: number, c: number, cel: Celula, f: () => Escalar): Escalar => {
    const aba = p.abas[ai]!;
    const retrato = (d: { filas: number; cols: number } | undefined, para: Map<string, unknown>): void => {
      for (let i = 0; d && i < d.filas; i++) {
        for (let j = 0; j < d.cols; j++) {
          const k = chave(l + i, c + j);
          if ((i || j) && lidas.has(`${ai}|${k}`)) para.set(k, aba.celulas.get(k)?.valor ?? null);
        }
      }
    };
    const antes = new Map<string, unknown>();
    if (lidas.size) retrato(cel.derrame, antes);
    const v = f();
    if (!lidas.size || relerDerrames) return v;
    const depois = new Map<string, unknown>();
    retrato(cel.derrame, depois);
    for (const k of new Set([...antes.keys(), ...depois.keys()])) if ((antes.get(k) ?? null) !== (depois.get(k) ?? null)) relerDerrames = true;
    return v;
  };
  const ctx: Contexto = {
    p, aba: 0, regiao, agora: o.agora ?? new Date(),
    valorDe(ai, l, c) {
      const aba = p.abas[ai];
      const cel = aba?.celulas.get(chave(l, c));
      if (anotar && cel?.formula === undefined && (!cel || cel.deOrigem || cel.valor === null)) lidas.add(`${ai}|${chave(l, c)}`);
      if (!aba || !cel) return null;
      if (cel.formula === undefined || (o.somenteSemValor && cel.valor !== null) || (sujas && !sujas.has(cel))) return valorDaCelula(cel);
      if (feito.has(cel)) return feito.get(cel)!;
      if (emCurso.has(cel)) return E.REF;
      emCurso.add(cel);
      let v: Escalar;
      try {
        const local = ai === ctx.aba && !precisaDoLugar(cel.formula) ? ctx : { ...ctx, aba: ai, l, c };
        if (profundidadeDeChamadas === 0) chamadas = 0;
        const r = avaliar(arvoreDe(cel.formula), local);
        const espalha = !cel.matriz && (ehMatriz(r) || cel.derrame) && (cel.dinamica || cel.derrame || raizDerrama(cel.formula));
        if (cel.matriz) v = comDerrame(ai, l, c, cel, () => preencherMatriz(p, aba, l, c, cel, r, regiao));
        else if (ehMatriz(r) && espalha) v = comDerrame(ai, l, c, cel, () => derramar(p, aba, l, c, cel, r, regiao));
        else {
          if (cel.derrame && espalha) comDerrame(ai, l, c, cel, () => (limparDerrame(aba, l, c, cel), null));
          v = tamanho(r) > 1 ? primeiro(avaliar(intersetar(arvoreDe(cel.formula), l, c), local)) : primeiro(r);
        }
      } catch (e) {
        // RangeError: contas aninhadas demais para a pilha do navegador
        v = e instanceof NaoSuportada ? valorDaCelula(cel) : e instanceof RangeError ? E.NUM : E.NAME;
      }
      emCurso.delete(cel);
      feito.set(cel, v);
      return v;
    },
  };
  let mudou = 0;
  const atualizar = (ai: number, l: number, c: number, cel: Celula): void => {
    ctx.aba = ai;
    const v = ctx.valorDe(ai, l, c);
    const fmt = p.estilos[cel.estilo]?.formato ?? "General";
    if (ehErro(v)) {
      if (cel.erro && cel.valor === v.codigo && cel.texto === v.codigo) return;
      cel.valor = v.codigo;
      cel.texto = v.codigo;
      cel.erro = true;
      mudou++;
      return;
    }
    // mesmo valor e mesmo formato do último cálculo: o texto já está certo (formatar é o que mais pesa)
    const ultimo = FORMATADAS.get(cel);
    if (!cel.erro && cel.valor === v && ultimo && ultimo.fmt === fmt && ultimo.texto === cel.texto && ultimo.regiao === regiao) return;
    const texto = formatarValor(v, fmt, regiao);
    if (cel.valor !== v || cel.texto !== texto || cel.erro) mudou++;
    cel.valor = v;
    delete cel.erro;
    cel.texto = texto;
    FORMATADAS.set(cel, { fmt, texto, regiao });
  };
  if (afetadas) {
    for (const e of afetadas) atualizar(e.ai, e.l, e.c, e.cel);
  } else {
    // as que derramam primeiro: as outras fórmulas já enxergam as células preenchidas
    const primeiras: Array<[number, string, Celula]> = [];
    const depois: Array<[number, string, Celula]> = [];
    p.abas.forEach((aba, ai) => {
      for (const [k, cel] of aba.celulas) {
        if (cel.formula === undefined) continue;
        if (o.somenteSemValor && cel.valor !== null) continue;
        (cel.dinamica || cel.derrame !== undefined || cel.matriz !== undefined || (PODE_DERRAMAR.test(cel.formula) && raizDerrama(cel.formula)) ? primeiras : depois).push([ai, k, cel]);
      }
    });
    anotar = primeiras.length > 0;
    // um derrame pode mudar o que outra fórmula já leu (um que usa o resultado do outro): repete até assentar
    for (let passada = 0; passada < 6; passada++) {
      relerDerrames = false;
      for (const lista of [primeiras, depois]) {
        for (const [ai, k, cel] of lista) {
          const virgula = k.indexOf(",");
          atualizar(ai, +k.slice(0, virgula), +k.slice(virgula + 1), cel);
        }
      }
      if (!relerDerrames) break;
      feito.clear();
    }
  }
  // o primeiro derrame da pasta: as vizinhas já calculadas podem ter lido antes de ele chegar
  if (afetadas && !tinhaDerrame && PLANILHAS_COM_DERRAME.has(p)) return mudou + recalcular(p, { ...o, mudadas: undefined });
  return mudou;
}

export type { Aba };

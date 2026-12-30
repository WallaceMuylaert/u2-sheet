import { dataDeSerial, serialDeAgora, serialDeData } from "./datas";
import { consultarDinamica, type ConsultaDinamica } from "./dinamica";
import { atualizarTabelasDeDados } from "./hipoteses";
import { margemEm, medidas, modelar, montarSerie, preverEm } from "./previsao";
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
  // as novas (estatística, engenharia, banco de dados, títulos…), como no Excel em português
  "DIST.NORM.N": "NORM.DIST", "DIST.NORMP.N": "NORM.S.DIST", "INV.NORM.N": "NORM.INV", "INV.NORMP.N": "NORM.S.INV", "DIST.NORM": "NORMDIST", "DIST.NORMP": "NORMSDIST", "INV.NORM": "NORMINV", "INV.NORMP": "NORMSINV", "PADRONIZAR": "STANDARDIZE", "DIST.LOGNORMAL.N": "LOGNORM.DIST", "INV.LOGNORMAL": "LOGNORM.INV", "DIST.LOGNORMAL": "LOGNORMDIST", "INV.LOG": "LOGINV", "DISTR.EXPON": "EXPON.DIST", "DISTEXPON": "EXPONDIST", "DIST.POISSON": "POISSON.DIST", "DISTR.BINOM": "BINOM.DIST", "DISTRBINOM": "BINOMDIST", "INV.BINOM": "BINOM.INV", "CRIT.BINOM": "CRITBINOM", "DIST.BIN.NEG.N": "NEGBINOM.DIST", "DIST.BIN.NEG": "NEGBINOMDIST", "DIST.HIPERGEOM.N": "HYPGEOM.DIST", "DIST.HIPERGEOM": "HYPGEOMDIST", "DIST.GAMA": "GAMMA.DIST", "DISTGAMA": "GAMMADIST", "INV.GAMA": "GAMMA.INV", "INVGAMA": "GAMMAINV", "LNGAMA": "GAMMALN", "LNGAMA.PRECISO": "GAMMALN.PRECISE", "GAMA": "GAMMA", "DIST.BETA": "BETA.DIST", "DISTBETA": "BETADIST", "INV.BETA": "BETA.INV", "BETA.ACUM.INV": "BETAINV", "DIST.QUIQUA": "CHISQ.DIST", "DIST.QUIQUA.CD": "CHISQ.DIST.RT", "DIST.QUI": "CHIDIST", "INV.QUIQUA": "CHISQ.INV", "INV.QUIQUA.CD": "CHISQ.INV.RT", "INV.QUI": "CHIINV", "TESTE.QUIQUA": "CHISQ.TEST", "TESTE.QUI": "CHITEST", "DIST.T": "T.DIST", "DIST.T.BC": "T.DIST.2T", "DIST.T.CD": "T.DIST.RT", "DISTT": "TDIST", "INV.T": "T.INV", "INV.T.BC": "T.INV.2T", "INVT": "TINV", "TESTE.T": "T.TEST", "TESTET": "TTEST", "DIST.F": "F.DIST", "DIST.F.CD": "F.DIST.RT", "DISTF": "FDIST", "INV.F": "F.INV", "INV.F.CD": "F.INV.RT", "INVF": "FINV", "TESTE.F": "F.TEST", "TESTEF": "FTEST", "TESTE.Z": "Z.TEST", "TESTEZ": "ZTEST", "DIST.WEIBULL": "WEIBULL.DIST", "INT.CONFIANÇA.NORM": "CONFIDENCE.NORM", "INT.CONFIANÇA": "CONFIDENCE", "INT.CONFIANÇA.T": "CONFIDENCE.T", "DISTORÇÃO": "SKEW", "DISTORÇÃO.P": "SKEW.P", "CURT": "KURT", "MÉDIA.INTERNA": "TRIMMEAN", "EPADYX": "STEYX", "ORDEM.PORCENTUAL": "PERCENTRANK", "ORDEM.PORCENTUAL.INC": "PERCENTRANK.INC", "ORDEM.PORCENTUAL.EXC": "PERCENTRANK.EXC", "MÉDIAA": "AVERAGEA", "MÁXIMOA": "MAXA", "MÍNIMOA": "MINA", "DESVPADA": "STDEVA", "DESVPADPA": "STDEVPA", "MODO.MULT": "MODE.MULT", "FREQÜÊNCIA": "FREQUENCY", "FREQUÊNCIA": "FREQUENCY", "TENDÊNCIA": "TREND", "CRESCIMENTO": "GROWTH", "PROJ.LIN": "LINEST", "PROJ.LOG": "LOGEST", "COSEC": "CSC", "COSECH": "CSCH", "RAIZPI": "SQRTPI", "FATDUPLO": "FACTDOUBLE", "SOMASEQÜÊNCIA": "SERIESSUM", "SOMASEQUENCIA": "SERIESSUM", "SOMAX2DY2": "SUMX2MY2", "SOMAX2SY2": "SUMX2PY2", "SOMAXMY2": "SUMXMY2", "ROMANO": "ROMAN", "ARÁBICO": "ARABIC", "MATRIZ.DETERM": "MDETERM", "MATRIZ.INVERSO": "MINVERSE", "TETO.MAT": "CEILING.MATH", "ARREDMULTB.MAT": "FLOOR.MATH", "TETO.PRECISO": "CEILING.PRECISE", "ARREDMULTB.PRECISO": "FLOOR.PRECISE", "PERMUTAS": "PERMUTATIONA", "AGREGAR": "AGGREGATE", "BINADEC": "BIN2DEC", "BINAHEX": "BIN2HEX", "BINAOCT": "BIN2OCT", "DECABIN": "DEC2BIN", "DECAHEX": "DEC2HEX", "DECAOCT": "DEC2OCT", "HEXABIN": "HEX2BIN", "HEXADEC": "HEX2DEC", "HEXAOCT": "HEX2OCT", "OCTABIN": "OCT2BIN", "OCTADEC": "OCT2DEC", "OCTAHEX": "OCT2HEX", "DEGRAU": "GESTEP", "FUNERRO": "ERF", "FUNERROCOMPL": "ERFC", "FUNERRO.PRECISO": "ERF.PRECISE", "FUNERROCOMPL.PRECISO": "ERFC.PRECISE", "COMPLEXO": "COMPLEX", "IMAGINÁRIO": "IMAGINARY", "IMARG": "IMARGUMENT", "IMCONJ": "IMCONJUGATE", "IMSOMA": "IMSUM", "IMSUBTR": "IMSUB", "IMPROD": "IMPRODUCT", "IMPOT": "IMPOWER", "IMRAIZ": "IMSQRT", "IMSENO": "IMSIN", "IMSENH": "IMSINH", "CONVERTER": "CONVERT", "BDSOMA": "DSUM", "BDMÉDIA": "DAVERAGE", "BDCONTAR": "DCOUNT", "BDCONTARA": "DCOUNTA", "BDMÁX": "DMAX", "BDMÍN": "DMIN", "BDEXTRAIR": "DGET", "BDMULTIPL": "DPRODUCT", "BDEST": "DSTDEV", "BDDESVPA": "DSTDEVP", "BDVAREST": "DVAR", "BDVARP": "DVARP", "MOEDA": "DOLLAR", "VALORPARATEXTO": "VALUETOTEXT", "MATRIZPARATEXTO": "ARRAYTOTEXT", "CODIFURL": "ENCODEURL", "FILTROXML": "FILTERXML", "NÚM.CARACTB": "LENB", "ESQUERDAB": "LEFTB", "DIREITAB": "RIGHTB", "EXT.TEXTOB": "MIDB", "PROCURARB": "FINDB", "LOCALIZARB": "SEARCHB", "MUDARB": "REPLACEB", "FONÉTICA": "PHONETIC", "DIAS360": "DAYS360", "FRAÇÃOANO": "YEARFRAC", "VALOR.TEMPO": "TIMEVALUE", "DIATRABALHOTOTAL.INTL": "NETWORKDAYS.INTL", "DIATRABALHO.INTL": "WORKDAY.INTL", "ÉFÓRMULA": "ISFORMULA", "FÓRMULATEXTO": "FORMULATEXT", "ÉREF": "ISREF", "TIPO.ERRO": "ERROR.TYPE", "TIPO": "TYPE", "PLAN": "SHEET", "PLANS": "SHEETS", "ÁREAS": "AREAS", "ENDEREÇO": "ADDRESS", "HIPERLINK": "HYPERLINK", "INFORMAÇÃO": "INFO", "CÉL": "CELL", "VFPLANO": "FVSCHEDULE", "ÉPGTO": "ISPMT", "MTIR": "MIRR", "XVPL": "XNPV", "XTIR": "XIRR", "PDURAÇÃO": "PDURATION", "BD": "DB", "BDD": "DDB", "BDV": "VDB", "PGTOJURACUM": "CUMIPMT", "PGTOCAPACUM": "CUMPRINC", "MOEDADEC": "DOLLARDE", "MOEDAFRA": "DOLLARFR", "OTNVALOR": "TBILLPRICE", "OTNLUCRO": "TBILLYIELD", "OTN": "TBILLEQ", "JUROSACUM": "ACCRINT", "JUROSACUMV": "ACCRINTM", "DESC": "DISC", "TAXAJUROS": "INTRATE", "RECEBER": "RECEIVED", "PREÇODESC": "PRICEDISC", "LUCRODESC": "YIELDDISC", "PREÇOVENC": "PRICEMAT", "LUCROVENC": "YIELDMAT", "CUPNÚM": "COUPNUM", "CUPDATAANT": "COUPPCD", "CUPDATAPRÓX": "COUPNCD", "CUPDIASINLIQ": "COUPDAYBS", "CUPDIAS": "COUPDAYS", "CUPDIASPRÓX": "COUPDAYSNC", "PREÇO": "PRICE", "LUCRO": "YIELD", "DURAÇÃO": "DURATION", "MDURAÇÃO": "MDURATION",
  "PREVISÃO.ETS": "FORECAST.ETS", "PREVISÃO.ETS.CONFINT": "FORECAST.ETS.CONFINT", "PREVISÃO.ETS.SAZONALIDADE": "FORECAST.ETS.SEASONALITY", "PREVISÃO.ETS.STAT": "FORECAST.ETS.STAT",
  "PREÇOPRIMINC": "ODDFPRICE", LUCROPRIMINC: "ODDFYIELD", "PREÇOÚLTINC": "ODDLPRICE", "LUCROÚLTINC": "ODDLYIELD", "INFODADOSTABELADINÂMICA": "GETPIVOTDATA",
  PGTO: "PMT", VF: "FV", VP: "PV", NPER: "NPER", VPL: "NPV", TIR: "IRR", TAXA: "RATE", "DESVPAD.A": "STDEV.S", "DESVPAD.P": "STDEV.P", "VAR.A": "VAR.S", DESVPAD: "STDEV", DESVPADP: "STDEVP", "CONT.NÚM": "COUNT", VERDADEIRO: "TRUE", FALSO: "FALSE",
};
const semAcento = (s: string): string => s.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toUpperCase();
const PT_NORM: Record<string, string> = Object.fromEntries(Object.entries(PT).map(([k, v]) => [semAcento(k), v]));
const EN_PARA_PT: Record<string, string> = {};
for (const [pt, en] of Object.entries(PT)) if (!(en in EN_PARA_PT) && !pt.includes("NÚM")) EN_PARA_PT[en] = pt;
// nomes com acento, como o Excel em português mostra
Object.assign(EN_PARA_PT, { AVERAGE: "MÉDIA", MIN: "MÍNIMO", MAX: "MÁXIMO", NOT: "NÃO", POWER: "POTÊNCIA", SQRT: "RAIZ", INDEX: "ÍNDICE", MATCH: "CORRESP", MID: "EXT.TEXTO", LEN: "NÚM.CARACT", UPPER: "MAIÚSCULA", LOWER: "MINÚSCULA", PROPER: "PRI.MAIÚSCULA", VALUE: "VALOR", ISNUMBER: "ÉNÚM", ISTEXT: "ÉTEXTO", ISBLANK: "ÉCÉL.VAZIA", ISERROR: "ÉERRO", ISNA: "É.NÃO.DISP", NA: "NÃO.DISP", MONTH: "MÊS", COUNT: "CONT.NÚM", COUNTBLANK: "CONTAR.VAZIO", ROUNDUP: "ARREDONDAR.PARA.CIMA", ROUNDDOWN: "ARREDONDAR.PARA.BAIXO" });

/** Nomes das funções em espanhol (Excel em espanhol) -> inglês. Nenhum coincide com um nome em português de outra função. */
const ES: Record<string, string> = {
  SUMA: "SUM", PROMEDIO: "AVERAGE", MIN: "MIN", MAX: "MAX", CONTAR: "COUNT", CONTARA: "COUNTA", "CONTAR.BLANCO": "COUNTBLANK", SI: "IF", "SI.ERROR": "IFERROR", "SI.CONJUNTO": "IFS",
  "SI.ND": "IFNA", Y: "AND", O: "OR", NO: "NOT", XO: "XOR", REDONDEAR: "ROUND", "REDONDEAR.MAS": "ROUNDUP", "REDONDEAR.MENOS": "ROUNDDOWN", POTENCIA: "POWER", RAIZ: "SQRT",
  "SUMAR.SI": "SUMIF", "SUMAR.SI.CONJUNTO": "SUMIFS", "CONTAR.SI": "COUNTIF", "CONTAR.SI.CONJUNTO": "COUNTIFS", "PROMEDIO.SI": "AVERAGEIF", "PROMEDIO.SI.CONJUNTO": "AVERAGEIFS",
  "MAX.SI.CONJUNTO": "MAXIFS", "MIN.SI.CONJUNTO": "MINIFS", SUMAPRODUCTO: "SUMPRODUCT", BUSCARV: "VLOOKUP", BUSCARH: "HLOOKUP", BUSCARX: "XLOOKUP", BUSCAR: "LOOKUP", INDICE: "INDEX",
  COINCIDIR: "MATCH", "COINCIDIRX": "XMATCH", ELEGIR: "CHOOSE", IZQUIERDA: "LEFT", DERECHA: "RIGHT", EXTRAE: "MID", LARGO: "LEN", MAYUSC: "UPPER", MINUSC: "LOWER", NOMPROPIO: "PROPER",
  ESPACIOS: "TRIM", CONCATENAR: "CONCATENATE", CONCAT: "CONCAT", TEXTO: "TEXT", VALOR: "VALUE", IGUAL: "EXACT", ESNUMERO: "ISNUMBER", ESTEXTO: "ISTEXT", ESBLANCO: "ISBLANK",
  ESERROR: "ISERROR", ESERR: "ISERR", ESNOD: "ISNA", ESLOGICO: "ISLOGICAL", ESNOTEXTO: "ISNONTEXT", "ES.PAR": "ISEVEN", "ES.IMPAR": "ISODD", NOD: "NA", HOY: "TODAY", AHORA: "NOW",
  FECHA: "DATE", "AÑO": "YEAR", MES: "MONTH", DIA: "DAY", DIASEM: "WEEKDAY", HORA: "HOUR", MINUTO: "MINUTE", SEGUNDO: "SECOND", NSHORA: "TIME", FECHANUMERO: "DATEVALUE",
  "FECHA.MES": "EDATE", "FIN.MES": "EOMONTH", SIFECHA: "DATEDIF", DIAS: "DAYS", "DIAS.LAB": "NETWORKDAYS", "DIA.LAB": "WORKDAY", "NUM.DE.SEMANA": "WEEKNUM", "ISO.NUM.DE.SEMANA": "ISOWEEKNUM",
  MEDIANA: "MEDIAN", "K.ESIMO.MAYOR": "LARGE", "K.ESIMO.MENOR": "SMALL", SUSTITUIR: "SUBSTITUTE", HALLAR: "SEARCH", ENCONTRAR: "FIND", REEMPLAZAR: "REPLACE", ENTERO: "INT", RESIDUO: "MOD",
  ABS: "ABS", PI: "PI", REPETIR: "REPT", UNIRCADENAS: "TEXTJOIN", "MULTIPLO.SUPERIOR": "CEILING", "MULTIPLO.INFERIOR": "FLOOR", TRUNCAR: "TRUNC", ORDENAR: "SORT", ORDENARPOR: "SORTBY",
  FILTRAR: "FILTER", UNICOS: "UNIQUE", SECUENCIA: "SEQUENCE", TRANSPONER: "TRANSPOSE", PERCENTIL: "PERCENTILE", "PERCENTIL.INC": "PERCENTILE.INC", "PERCENTIL.EXC": "PERCENTILE.EXC",
  CUARTIL: "QUARTILE", "CUARTIL.INC": "QUARTILE.INC", "CUARTIL.EXC": "QUARTILE.EXC", JERARQUIA: "RANK", "JERARQUIA.EQV": "RANK.EQ", "JERARQUIA.MEDIA": "RANK.AVG", MODA: "MODE", "MODA.UNO": "MODE.SNGL",
  "COEF.DE.CORREL": "CORREL", PENDIENTE: "SLOPE", "INTERSECCION.EJE": "INTERCEPT", PRONOSTICO: "FORECAST", DESVEST: "STDEV", "DESVEST.M": "STDEV.S", "DESVEST.P": "STDEV.P", DESVESTP: "STDEVP",
  VAR: "VAR", "VAR.S": "VAR.S", "VAR.P": "VAR.P", VARP: "VARP", PRODUCTO: "PRODUCT", "SUMA.CUADRADOS": "SUMSQ", COMBINAT: "COMBIN", FACT: "FACT", "M.C.D": "GCD", "M.C.M": "LCM",
  SIGNO: "SIGN", LN: "LN", LOG: "LOG", LOG10: "LOG10", EXP: "EXP", SENO: "SIN", COS: "COS", TAN: "TAN", ASENO: "ASIN", ACOS: "ACOS", ATAN: "ATAN", ATAN2: "ATAN2", GRADOS: "DEGREES", RADIANES: "RADIANS",
  ALEATORIO: "RAND", "ALEATORIO.ENTRE": "RANDBETWEEN", MATRIZALEAT: "RANDARRAY", "REDOND.MULT": "MROUND", "REDONDEA.PAR": "EVEN", "REDONDEA.IMPAR": "ODD", COCIENTE: "QUOTIENT",
  FILA: "ROW", COLUMNA: "COLUMN", FILAS: "ROWS", COLUMNAS: "COLUMNS", DESREF: "OFFSET", INDIRECTO: "INDIRECT", CARACTER: "CHAR", UNICAR: "UNICHAR", CODIGO: "CODE", LIMPIAR: "CLEAN",
  "VALOR.NUMERO": "NUMBERVALUE", TEXTOANTES: "TEXTBEFORE", TEXTODESPUES: "TEXTAFTER", DIVIDIRTEXTO: "TEXTSPLIT", APILARV: "VSTACK", APILARH: "HSTACK", TOMAR: "TAKE",
  EXCLUIR: "DROP", ELEGIRCOLS: "CHOOSECOLS", ELEGIRFILAS: "CHOOSEROWS", ENFILA: "TOROW", ENCOL: "TOCOL", AJUSTARFILAS: "WRAPROWS", AJUSTARCOLS: "WRAPCOLS", EXPANDIR: "EXPAND", "MMULT": "MMULT",
  PAGO: "PMT", VF: "FV", VA: "PV", NPER: "NPER", VNA: "NPV", TIR: "IRR", TASA: "RATE", PAGOINT: "IPMT", PAGOPRIN: "PPMT", SUBTOTALES: "SUBTOTAL", AGREGAR: "AGGREGATE", CAMBIAR: "SWITCH",
  VERDADERO: "TRUE", FALSO: "FALSE", AGRUPARPOR: "GROUPBY", PIVOTARPOR: "PIVOTBY", LET: "LET", LAMBDA: "LAMBDA", MAP: "MAP", REDUCE: "REDUCE", SCAN: "SCAN", BYROW: "BYROW", BYCOL: "BYCOL",
  "ISOMITTED": "ISOMITTED", N: "N", T: "T",
  "PRONOSTICO.ETS": "FORECAST.ETS", "PRONOSTICO.ETS.CONFINT": "FORECAST.ETS.CONFINT", "PRONOSTICO.ETS.ESTACIONALIDAD": "FORECAST.ETS.SEASONALITY", "PRONOSTICO.ETS.ESTADISTICA": "FORECAST.ETS.STAT",
  "PRECIO.PER.IRREGULAR.1": "ODDFPRICE", "RENDTO.PER.IRREGULAR.1": "ODDFYIELD", "PRECIO.PER.IRREGULAR.2": "ODDLPRICE", "RENDTO.PER.IRREGULAR.2": "ODDLYIELD", IMPORTARDATOSDINAMICOS: "GETPIVOTDATA",
};
const ES_NORM: Record<string, string> = Object.fromEntries(Object.entries(ES).map(([k, v]) => [semAcento(k), v]));
const EN_PARA_ES: Record<string, string> = {};
for (const [es, en] of Object.entries(ES)) if (!(en in EN_PARA_ES) && true) EN_PARA_ES[en] = es;

export function nomeEmIngles(nome: string): string {
  // o Excel grava as funções criadas depois de 2007 com prefixo: _xlfn.XLOOKUP, _xlfn._xlws.SORT
  const n = semAcento(nome).replace(/^(_XLFN\.)?(_XLWS\.)?/, "");
  // português primeiro (é a região padrão); o espanhol só quando o nome não é de função em português
  return PT_NORM[n] ?? ES_NORM[n] ?? n;
}

/** Funções que o Excel só reconhece no arquivo com o prefixo "_xlfn." (sem ele, viram #NOME?). */
const COM_PREFIXO = new Set(["STDEV.S", "STDEV.P", "VAR.S", "VAR.P", "IFS", "IFNA", "SWITCH", "XOR", "MAXIFS", "MINIFS", "CONCAT", "TEXTJOIN", "XLOOKUP", "DAYS", "ISOWEEKNUM", "NUMBERVALUE", "UNICHAR", "UNICODE", "TEXTBEFORE", "TEXTAFTER", "UNIQUE", "SEQUENCE", "SORTBY", "XMATCH", "TAKE", "DROP", "CHOOSECOLS", "CHOOSEROWS", "HSTACK", "VSTACK", "TOCOL", "TOROW", "TEXTSPLIT", "PERCENTILE.INC", "PERCENTILE.EXC", "QUARTILE.INC", "QUARTILE.EXC", "RANK.EQ", "RANK.AVG", "MODE.SNGL", "COVARIANCE.P", "COVARIANCE.S", "FORECAST.LINEAR", "FORECAST.ETS", "FORECAST.ETS.CONFINT", "FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT", "LET", "LAMBDA", "MAP", "REDUCE", "SCAN", "BYROW", "BYCOL", "MAKEARRAY", "EXPAND", "WRAPROWS", "WRAPCOLS", "RANDARRAY", "ISOMITTED", "ANCHORARRAY", "SINGLE", "GROUPBY", "PIVOTBY",
  // as do Excel 2010 em diante (sem o prefixo, o Excel mostra #NOME?)
  "NORM.DIST", "NORM.S.DIST", "NORM.INV", "NORM.S.INV", "LOGNORM.DIST", "LOGNORM.INV", "EXPON.DIST", "POISSON.DIST", "BINOM.DIST", "BINOM.DIST.RANGE", "BINOM.INV", "NEGBINOM.DIST", "HYPGEOM.DIST", "GAMMA.DIST", "GAMMA.INV", "BETA.DIST", "BETA.INV", "CHISQ.DIST", "CHISQ.DIST.RT", "CHISQ.INV", "CHISQ.INV.RT", "CHISQ.TEST", "T.DIST", "T.DIST.2T", "T.DIST.RT", "T.INV", "T.INV.2T", "T.TEST", "F.DIST", "F.DIST.RT", "F.INV", "F.INV.RT", "F.TEST", "Z.TEST", "WEIBULL.DIST", "CONFIDENCE.NORM", "CONFIDENCE.T", "PERCENTRANK.INC", "PERCENTRANK.EXC", "MODE.MULT", "GAMMA", "GAMMALN.PRECISE", "PHI", "GAUSS", "SKEW.P", "CEILING.MATH", "CEILING.PRECISE", "FLOOR.MATH", "FLOOR.PRECISE", "ISO.CEILING", "ECMA.CEILING", "COMBINA", "PERMUTATIONA", "ACOT", "ACOTH", "COT", "COTH", "CSC", "CSCH", "SEC", "SECH", "ARABIC", "BASE", "DECIMAL", "MUNIT", "BITAND", "BITOR", "BITXOR", "BITLSHIFT", "BITRSHIFT", "ERF.PRECISE", "ERFC.PRECISE", "IMCOSH", "IMCOT", "IMCSC", "IMCSCH", "IMSEC", "IMSECH", "IMSINH", "IMTAN", "NETWORKDAYS.INTL", "WORKDAY.INTL", "AGGREGATE", "FORMULATEXT", "ISFORMULA", "SHEET", "SHEETS", "PDURATION", "RRI", "ENCODEURL", "FILTERXML", "VALUETOTEXT", "ARRAYTOTEXT", "REGEXTEST", "REGEXEXTRACT", "REGEXREPLACE", "TRIMRANGE", "PERCENTOF"]);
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
export function paraTexto(n: Nodo, modo: Modo = MODO_ARQUIVO, nomes: "en" | "pt" | "es" | "tela" = "en", pai = -1): string {
  const rec = (x: Nodo, p = -1): string => paraTexto(x, modo, nomes, p);
  switch (n.t) {
    case "num": return String(n.v).replace(".", modo.decimal);
    case "str": return `"${n.v.replace(/"/g, '""')}"`;
    case "bool": return nomes === "pt" ? (n.v ? "VERDADEIRO" : "FALSO") : nomes === "es" ? (n.v ? "VERDADERO" : "FALSO") : n.v ? "TRUE" : "FALSE";
    case "err": return n.v;
    case "vazio": return "";
    case "tabelaRef": return textoTabelaRef(n, modo.sep);
    case "nome":
      if (n.eta) return nomes === "pt" ? (EN_PARA_PT[n.eta] ?? n.eta) : nomes === "es" ? (EN_PARA_ES[n.eta] ?? n.eta) : nomes === "en" ? `_xleta.${n.eta}` : n.eta;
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
        : (n.orig ?? (nomes === "pt" ? (EN_PARA_PT[n.nome] ?? n.nome) : nomes === "es" ? (EN_PARA_ES[n.nome] ?? n.nome) : nomes === "tela" ? n.nome : COM_XLWS.has(n.nome) ? `_xlfn._xlws.${n.nome}` : COM_PREFIXO.has(n.nome) ? `_xlfn.${n.nome}` : n.nome));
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
    return paraTexto(analisar(formula), modoDaRegiao(r), r.funcoes ?? (r.decimal === "," ? "pt" : "tela"));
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
/**
 * `banda`: só as referências que cabem inteiras nessas colunas (eixo "l") ou linhas (eixo "c") andam. É o caso de
 * inserir ou excluir células empurrando as vizinhas, em vez da linha ou coluna inteira.
 */
export function deslocarReferencias(formula: string, abaDaFormula: string, abaAlvo: string, eixo: "l" | "c", em: number, n: number, modo: "inserir" | "excluir", banda?: readonly [number, number]): string {
  let ast: Nodo;
  try {
    ast = analisar(formula);
  } catch {
    return formula;
  }
  const mapa = (i: number): number => (modo === "inserir" ? (i >= em ? i + n : i) : i < em ? i : i >= em + n ? i - n : -1);
  const outro = eixo === "l" ? "c" : "l";
  const fora = (a: Ponto, b: Ponto): boolean => !!banda && (Math.min(a[outro], b[outro]) < banda[0] || Math.max(a[outro], b[outro]) > banda[1]);
  const visita = (x: Nodo): Nodo => {
    switch (x.t) {
      case "ref": {
        if ((x.aba ?? abaDaFormula) !== abaAlvo || fora(x.p, x.p)) return x;
        const j = mapa(x.p[eixo]);
        return j < 0 ? { t: "err", v: "#REF!" } : { ...x, p: { ...x.p, [eixo]: j } };
      }
      case "range": {
        if ((x.aba ?? abaDaFormula) !== abaAlvo || fora(x.a, x.b)) return x;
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
  if (typeof v === "boolean") return r.funcoes === "es" ? (v ? "VERDADERO" : "FALSO") : r.decimal === "," ? (v ? "VERDADEIRO" : "FALSO") : v ? "TRUE" : "FALSE";
  return v;
}

function paraBool(x: V): boolean | ErroF {
  const v = primeiro(x);
  if (ehErro(v)) return v;
  if (v === null) return false;
  if (typeof v === "boolean") return v;
  if (typeof v === "number") return v !== 0;
  const u = semAcento(v);
  if (u === "TRUE" || u === "VERDADEIRO" || u === "VERDADERO") return true;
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
export function criterio(c: Escalar): (v: Escalar) => boolean {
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

/** Para calcular um pedaço de fórmula como se estivesse na célula: as outras células valem o que mostram. */
export function contextoDaCelula(p: Planilha, aba: number, l: number, c: number, regiao: Regiao): Contexto {
  return { p, aba, regiao, agora: new Date(), l, c, valorDe: (a, ll, cc) => valorDaCelula(p.abas[a]?.celulas.get(chave(ll, cc))) };
}

/** Faz uma conta solta (fora de célula) e devolve um valor só. Lança erro se ela está mal escrita ou dá erro. */
export function valorDaFormula(p: Planilha, aba: number, l: number, c: number, formula: string, regiao: Regiao): Exclude<Escalar, ErroF> {
  let x: V;
  try {
    x = avaliar(analisar(formula), contextoDaCelula(p, aba, l, c, regiao));
  } catch {
    throw new Error("a conta deu erro");
  }
  const um = Array.isArray(x) ? (x[0]?.[0] ?? null) : x;
  if (um instanceof ErroF) throw new Error("a conta deu erro");
  return um;
}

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
  ..."MATCH XMATCH XLOOKUP RANK RANK.EQ RANK.AVG FORECAST FORECAST.LINEAR FORECAST.ETS FORECAST.ETS.CONFINT".split(" ").map((n): [string, (i: number) => boolean] => [n, em(0)]),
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

interface BlocoDeGrupo {
  /** Um valor por campo; nos subtotais e no total, o resto vem vazio. */
  chave: Escalar[];
  linhas: number[];
  /** O total geral: entram todas as linhas. */
  geral?: boolean;
}

/**
 * Os grupos na ordem em que aparecem, com subtotais por nível e o total geral. `total` como no Excel: 0 = nenhum,
 * 1 = só o geral, 2 ou mais = também os subtotais dos primeiros níveis; negativo = antes dos itens em vez de depois.
 * `ordem`: a coluna do resultado (campos e depois valores, a partir de 1); negativo = decrescente.
 */
function blocosDe(campos: Escalar[][], idx: number[], total: number, ordem: number, resumo: (is: number[], v: number) => Escalar): BlocoDeGrupo[] {
  const nk = campos[0]?.length ?? 0;
  const completa = (chave: Escalar[]): Escalar[] => [...chave, ...Array.from({ length: nk - chave.length }, () => "")];
  const subniveis = Math.min(Math.abs(total) - 1, nk - 1);
  const noTopo = total < 0;
  const col = Math.abs(ordem) - 1;
  const sinal = ordem < 0 ? -1 : 1;
  const out: BlocoDeGrupo[] = [];
  const nivel = (is: number[], prof: number, prefixo: Escalar[]): void => {
    const grupos = agrupar(is.map((i) => [campos[i]![prof] ?? null]), is.map((_, j) => j)).map((g) => ({ chave: g.chave, linhas: g.linhas.map((j) => is[j]!) }));
    const resumos = new Map(grupos.map((g) => [g, col >= nk ? resumo(g.linhas, col - nk) : null]));
    grupos.sort((x, y) => (col >= nk ? sinal * comparar(resumos.get(x)!, resumos.get(y)!) : (col === prof ? sinal : 1) * compararChaves(x.chave, y.chave)));
    for (const g of grupos) {
      const chave = [...prefixo, g.chave[0] ?? null];
      const sub = prof < subniveis ? { chave: completa(chave), linhas: g.linhas } : null;
      if (sub && noTopo) out.push(sub);
      if (prof + 1 < nk) nivel(g.linhas, prof + 1, chave);
      else out.push({ chave, linhas: g.linhas });
      if (sub && !noTopo) out.push(sub);
    }
  };
  nivel(idx, 0, []);
  if (total !== 0) out[noTopo ? "unshift" : "push"]({ chave: completa(["Total"]), linhas: idx, geral: true });
  return out;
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
  const resumo = (is: number[], k: number): Escalar => umValor(aplicarValores(f, [is.map((i) => [valores[i]![k] ?? null])], c));
  const out: Escalar[][] = blocosDe(linhas, idx, totais, ordem, resumo).map((g) => [...g.chave, ...Array.from({ length: nv }, (_, k) => resumo(g.linhas, k))]);
  if (cab === 3) out.unshift([...linhas[0]!, ...valores[0]!]);
  else if (cab === 2) out.unshift([...Array.from({ length: nk }, (_, i) => `Campo ${i + 1}`), ...Array.from({ length: nv }, (_, i) => `Valor ${i + 1}`)]);
  return out.length ? out : E.CALC;
}

/**
 * PIVOTBY(linhas; colunas; valores; função; [cabeçalhos]; [total das linhas]; [ordem das linhas];
 * [total das colunas]; [ordem das colunas]; [filtro]). Totais em 2 ou mais (ou -2…) trazem também os
 * subtotais por nível, nas linhas e nas colunas; combinação sem dados fica vazia.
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
  const gl = blocosDe(linhas, idx, totalLinhas, ordemLinhas, resumo);
  const gc = blocosDe(colunas, idx, totalColunas, ordemColunas, resumo);
  const vs = Array.from({ length: nv }, (_, v) => v);
  const nomeValor = (v: number): Escalar => (cab === 3 ? valores[0]![v] ?? "" : `Valor${v + 1}`);
  // Cabeçalho: uma linha por nível do campo de coluna e, com mais de um valor, uma com o nome de cada valor.
  const out: Escalar[][] = [];
  const niveis = nv > 1 ? nn + 1 : nn;
  for (let n = 0; n < niveis; n++) {
    const ultima = n === niveis - 1;
    const linha: Escalar[] = ultima && cab === 3 ? linhas[0]!.map((x) => x) : Array.from({ length: nk }, () => "");
    for (const g of gc) for (const v of vs) linha.push(n < nn ? g.chave[n] ?? null : nomeValor(v));
    out.push(linha);
  }
  for (const g of gl) {
    const daLinha = new Set(g.linhas);
    const linha: Escalar[] = [...g.chave];
    for (const k of gc) {
      const is = k.geral ? g.linhas : g.geral ? k.linhas : k.linhas.filter((i) => daLinha.has(i));
      for (const v of vs) linha.push(resumo(is, v));
    }
    out.push(linha);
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


// ------------------------------------------------------------------ mais funções (matemática, engenharia, banco de dados, texto, datas, informação, financeiras)

const umInt = (f: (x: number) => number | ErroF): Fn => um((x) => f(Math.trunc(x)));
const ehNum = (x: Escalar): x is number => typeof x === "number";
/** Lista de números de um argumento, sem texto nem vazio (como SOMA). */
const nums = (x: V | undefined): number[] => (x === undefined ? [] : achatar(x).filter(ehNum));

// ---- bases (binário, octal, hexadecimal) com complemento de dois em 10 dígitos, como o Excel
function deBase(t: string, base: number, nome: string): number | ErroF {
  const s = t.trim().toUpperCase();
  const valido = base === 2 ? /^[01]{1,10}$/ : base === 8 ? /^[0-7]{1,10}$/ : /^[0-9A-F]{1,10}$/;
  if (!valido.test(s)) return E.NUM;
  const n = parseInt(s, base);
  const total = base ** 10;
  void nome;
  return s.length === 10 && n >= total / 2 ? n - total : n;
}
function paraBase(n: number, base: number, casas: number | undefined): string | ErroF {
  const lim = base === 2 ? 512 : base === 8 ? 536870912 : 549755813888;
  if (!Number.isFinite(n) || n < -lim || n >= lim) return E.NUM;
  const v = Math.trunc(n);
  if (v < 0) return (base ** 10 + v).toString(base).toUpperCase();
  const t = v.toString(base).toUpperCase();
  if (casas === undefined) return t;
  if (casas < t.length || casas > 10) return E.NUM;
  return t.padStart(Math.trunc(casas), "0");
}
const conversaoDeBase = (de: number, para: number | null): Fn => forte(([a, k]) => {
  const t = paraTextoV(a ?? null, PT_BR);
  if (ehErro(t)) return t;
  const n = de === 10 ? paraNumero(a ?? null) : deBase(t, de, "");
  if (ehErro(n)) return n;
  if (para === null) return n;
  const casas = k === undefined || k === null ? undefined : paraNumero(k);
  if (ehErro(casas)) return casas;
  return paraBase(n, para, casas);
});

// ---- números complexos em texto ("3+4i"), como o Excel
type Cx = [number, number, string];
function lerComplexo(x: Escalar): Cx | ErroF {
  if (typeof x === "number") return [x, 0, "i"];
  const t = String(x ?? "").replace(/\s/g, "");
  if (t === "") return [0, 0, "i"];
  const m = /^([+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)?(?:([+-](?:\d+\.?\d*|\.\d+)?(?:[eE][+-]?\d+)?)?([ij]))?$/.exec(t);
  if (!m || (m[1] === undefined && m[3] === undefined)) return E.NUM;
  const re = m[1] !== undefined && m[3] === undefined ? Number(m[1]) : m[3] !== undefined && m[2] === undefined && m[1] !== undefined ? 0 : Number(m[1] ?? 0);
  let im = 0;
  if (m[3] !== undefined) {
    const coef = m[2] ?? (m[1] !== undefined && m[2] === undefined ? m[1] : "+");
    im = coef === "+" || coef === "" ? 1 : coef === "-" ? -1 : Number(coef);
    if (m[2] === undefined && m[1] !== undefined) return [0, Number(m[1]), m[3]];
  }
  return [re, im, m[3] ?? "i"];
}
function textoComplexo(re: number, im: number, suf = "i"): string | ErroF {
  if (!Number.isFinite(re) || !Number.isFinite(im)) return E.NUM;
  const f = (n: number): string => String(Math.round(n * 1e15) / 1e15);
  if (im === 0) return f(re);
  const i = im === 1 ? "" : im === -1 ? "-" : f(im);
  if (re === 0) return `${i}${suf}`;
  return `${f(re)}${im > 0 ? "+" : ""}${i}${suf}`;
}
const cx1 = (f: (a: number, b: number) => [number, number] | number | ErroF): Fn => forte(([x]) => {
  const z = lerComplexo(primeiro(x ?? null));
  if (ehErro(z)) return z;
  const r = f(z[0], z[1]);
  return ehErro(r) ? r : typeof r === "number" ? r : textoComplexo(r[0], r[1], z[2]);
});
const cxMul = (a: number, b: number, c: number, d: number): [number, number] => [a * c - b * d, a * d + b * c];
const cxExp = (a: number, b: number): [number, number] => [Math.exp(a) * Math.cos(b), Math.exp(a) * Math.sin(b)];
const cxLn = (a: number, b: number): [number, number] | ErroF => (a === 0 && b === 0 ? E.NUM : [Math.log(Math.hypot(a, b)), Math.atan2(b, a)]);
const cxDiv = (a: number, b: number, c: number, d: number): [number, number] | ErroF => {
  const q = c * c + d * d;
  return q === 0 ? E.NUM : [(a * c + b * d) / q, (b * c - a * d) / q];
};

// ---- romanos
const ROMANOS: Array<[number, string]> = [[1000, "M"], [900, "CM"], [500, "D"], [400, "CD"], [100, "C"], [90, "XC"], [50, "L"], [40, "XL"], [10, "X"], [9, "IX"], [5, "V"], [4, "IV"], [1, "I"]];

// ---- banco de dados (BDSOMA…): banco com cabeçalho, campo (nome ou número) e critérios (cabeçalho + linhas: linha = OU, colunas = E)
function linhasDoBanco(banco: V, campo: V, crit: V): { valores: Escalar[] } | ErroF {
  const b = matriz(banco);
  const k = matriz(crit);
  if (b.length < 1 || k.length < 1) return E.VALUE;
  const cab = b[0]!.map((x) => String(x ?? "").trim().toLowerCase());
  const f = primeiro(campo);
  let col: number;
  if (typeof f === "number") col = Math.trunc(f) - 1;
  else col = cab.indexOf(String(f ?? "").trim().toLowerCase());
  if (col < 0 || col >= cab.length) return E.VALUE;
  const kcab = k[0]!.map((x) => cab.indexOf(String(x ?? "").trim().toLowerCase()));
  const regras = k.slice(1).map((linha) => linha.map((v, j) => (v === null || v === "" || kcab[j]! < 0 ? null : { c: kcab[j]!, f: criterio(v) })).filter((x): x is { c: number; f: (v: Escalar) => boolean } => x !== null));
  const valores: Escalar[] = [];
  for (const linha of b.slice(1)) {
    const passa = !regras.length || regras.some((r) => r.every(({ c, f: teste }) => teste(linha[c] ?? null)));
    if (passa) valores.push(linha[col] ?? null);
  }
  return { valores };
}
const bd = (f: (valores: Escalar[]) => V): Fn => forte(([b, campo, crit]) => {
  const r = linhasDoBanco(b ?? null, campo ?? null, crit ?? null);
  return ehErro(r) ? r : f(r.valores);
});
const media = (n: number[]): number => n.reduce((s, x) => s + x, 0) / n.length;
const varianciaDe = (n: number[], amostra: boolean): number | ErroF => {
  if (n.length < (amostra ? 2 : 1)) return E.DIV0;
  const m = media(n);
  return n.reduce((s, x) => s + (x - m) ** 2, 0) / (n.length - (amostra ? 1 : 0));
};

// ---- datas
const dias360 = (ini: number, fim: number, europeu: boolean): number => {
  const a = dataDeSerial(Math.floor(ini));
  const b = dataDeSerial(Math.floor(fim));
  let [d1, m1, y1] = [a.getUTCDate(), a.getUTCMonth() + 1, a.getUTCFullYear()];
  let [d2, m2, y2] = [b.getUTCDate(), b.getUTCMonth() + 1, b.getUTCFullYear()];
  const ultimoDia = (d: Date): boolean => new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + 1, 0)).getUTCDate() === d.getUTCDate();
  if (europeu) {
    if (d1 === 31) d1 = 30;
    if (d2 === 31) d2 = 30;
  } else {
    const fev = (d: Date): boolean => d.getUTCMonth() === 1 && ultimoDia(d);
    if (fev(a) && fev(b)) d2 = 30;
    if (fev(a)) d1 = 30;
    if (d2 === 31 && d1 >= 30) d2 = 30;
    if (d1 === 31) d1 = 30;
  }
  void m1, y1, m2, y2;
  return (y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1);
};
/** Fim de semana do .INTL: número (1 = sábado e domingo…) ou "0000011". */
function fimDeSemana(x: V | undefined): boolean[] | ErroF {
  const v = x === undefined ? 1 : primeiro(x);
  const dias = [false, false, false, false, false, false, false]; // segunda … domingo
  if (typeof v === "string") {
    if (!/^[01]{7}$/.test(v) || v === "1111111") return E.VALUE;
    return [...v].map((ch) => ch === "1");
  }
  const n = v === null ? 1 : paraNumero(v);
  if (ehErro(n)) return n;
  const pares: Record<number, [number, number]> = { 1: [5, 6], 2: [6, 0], 3: [0, 1], 4: [1, 2], 5: [2, 3], 6: [3, 4], 7: [4, 5] };
  if (pares[n]) for (const i of pares[n]!) dias[i] = true;
  else if (n >= 11 && n <= 17) dias[(n - 11 + 6) % 7] = true;
  else return E.NUM;
  return dias;
}
const ehDiaUtilIntl = (serial: number, fim: boolean[], feriados: Set<number>): boolean => !fim[(dataDeSerial(serial).getUTCDay() + 6) % 7] && !feriados.has(serial);

const MAIS_FUNCOES: Record<string, Fn> = {
  // matemática e trigonometria
  ACOT: um((x) => Math.PI / 2 - Math.atan(x)),
  ACOTH: um((x) => (Math.abs(x) <= 1 ? E.NUM : 0.5 * Math.log((x + 1) / (x - 1)))),
  COT: um((x) => (x === 0 ? E.DIV0 : 1 / Math.tan(x))),
  COTH: um((x) => (x === 0 ? E.DIV0 : 1 / Math.tanh(x))),
  CSC: um((x) => (Math.sin(x) === 0 ? E.DIV0 : 1 / Math.sin(x))),
  CSCH: um((x) => (x === 0 ? E.DIV0 : 1 / Math.sinh(x))),
  SEC: um((x) => 1 / Math.cos(x)),
  SECH: um((x) => 1 / Math.cosh(x)),
  SQRTPI: um((x) => (x < 0 ? E.NUM : Math.sqrt(x * Math.PI))),
  FACTDOUBLE: um((x) => {
    const n = Math.trunc(x);
    if (n < -1) return E.NUM;
    let r = 1;
    for (let k = n; k > 1; k -= 2) r *= k;
    return r;
  }),
  MULTINOMIAL: comNum((n) => {
    if (n.some((x) => x < 0)) return E.NUM;
    const ks = n.map(Math.trunc);
    const fat = (k: number): number => { let r = 1; for (let i = 2; i <= k; i++) r *= i; return r; };
    return fat(ks.reduce((s, x) => s + x, 0)) / ks.reduce((s, x) => s * fat(x), 1);
  }, false),
  SERIESSUM: forte(([x, n, m, coef]) => {
    const [a, b, c] = [paraNumero(x ?? null), paraNumero(n ?? null), paraNumero(m ?? null)];
    if (ehErro(a)) return a;
    if (ehErro(b)) return b;
    if (ehErro(c)) return c;
    const cs = achatar(coef ?? null);
    let s = 0;
    for (const [i, k] of cs.entries()) {
      const v = paraNumero(k);
      if (ehErro(v)) return v;
      s += v * a ** (b + i * c);
    }
    return s;
  }),
  SUMX2MY2: forte(([a, b]) => somaDePares(a, b, (x, y) => x * x - y * y)),
  SUMX2PY2: forte(([a, b]) => somaDePares(a, b, (x, y) => x * x + y * y)),
  SUMXMY2: forte(([a, b]) => somaDePares(a, b, (x, y) => (x - y) ** 2)),
  BASE: forte(([n, b, k]) => {
    const [x, base] = [paraNumero(n ?? null), paraNumero(b ?? null)];
    if (ehErro(x)) return x;
    if (ehErro(base)) return base;
    if (x < 0 || x >= 2 ** 53 || base < 2 || base > 36) return E.NUM;
    const t = Math.trunc(x).toString(Math.trunc(base)).toUpperCase();
    const casas = k === undefined || k === null ? 0 : paraNumero(k);
    if (ehErro(casas)) return casas;
    return t.padStart(Math.trunc(casas), "0");
  }),
  DECIMAL: forte(([t, b]) => {
    const texto = paraTextoV(t ?? null, PT_BR);
    const base = paraNumero(b ?? null);
    if (ehErro(texto)) return texto;
    if (ehErro(base)) return base;
    const k = Math.trunc(base);
    if (k < 2 || k > 36 || !texto.trim()) return E.NUM;
    let r = 0;
    for (const ch of texto.trim().toUpperCase()) {
      const d = parseInt(ch, 36);
      if (Number.isNaN(d) || d >= k) return E.NUM;
      r = r * k + d;
    }
    return r;
  }),
  ROMAN: forte(([n]) => {
    const x = paraNumero(n ?? null);
    if (ehErro(x)) return x;
    let v = Math.trunc(x);
    if (v < 0 || v > 3999) return E.VALUE;
    let r = "";
    for (const [k, s] of ROMANOS) while (v >= k) { r += s; v -= k; }
    return r;
  }),
  ARABIC: texto1((t) => {
    const s = t.trim().toUpperCase();
    const neg = s.startsWith("-");
    const corpo = neg ? s.slice(1) : s;
    if (!/^[MDCLXVI]*$/.test(corpo)) return E.VALUE;
    const val: Record<string, number> = { M: 1000, D: 500, C: 100, L: 50, X: 10, V: 5, I: 1 };
    let r = 0;
    for (let i = 0; i < corpo.length; i++) {
      const a = val[corpo[i]!]!;
      const b = val[corpo[i + 1] ?? ""] ?? 0;
      r += a < b ? -a : a;
    }
    return neg ? -r : r;
  }),
  MDETERM: forte(([a]) => {
    const m = matriz(a ?? null);
    const n = m.length;
    if (!n || m.some((l) => l.length !== n)) return E.VALUE;
    const x = m.map((l) => l.map((v) => (typeof v === "number" ? v : NaN)));
    if (x.flat().some(Number.isNaN)) return E.VALUE;
    let det = 1;
    for (let i = 0; i < n; i++) {
      let p = i;
      for (let k = i + 1; k < n; k++) if (Math.abs(x[k]![i]!) > Math.abs(x[p]![i]!)) p = k;
      if (x[p]![i] === 0) return 0;
      if (p !== i) { [x[p], x[i]] = [x[i]!, x[p]!]; det = -det; }
      det *= x[i]![i]!;
      for (let k = i + 1; k < n; k++) {
        const f = x[k]![i]! / x[i]![i]!;
        for (let j = i; j < n; j++) x[k]![j]! -= f * x[i]![j]!;
      }
    }
    return det;
  }),
  MINVERSE: forte(([a]) => {
    const m = matriz(a ?? null);
    const n = m.length;
    if (!n || m.some((l) => l.length !== n)) return E.VALUE;
    const x = m.map((l, i) => [...l.map((v) => (typeof v === "number" ? v : NaN)), ...Array.from({ length: n }, (_, j) => (i === j ? 1 : 0))]);
    if (x.flat().some(Number.isNaN)) return E.VALUE;
    for (let i = 0; i < n; i++) {
      let p = i;
      for (let k = i + 1; k < n; k++) if (Math.abs(x[k]![i]!) > Math.abs(x[p]![i]!)) p = k;
      if (Math.abs(x[p]![i]!) < 1e-15) return E.NUM;
      [x[p], x[i]] = [x[i]!, x[p]!];
      const piv = x[i]![i]!;
      for (let j = 0; j < 2 * n; j++) x[i]![j]! /= piv;
      for (let k = 0; k < n; k++) {
        if (k === i) continue;
        const f = x[k]![i]!;
        for (let j = 0; j < 2 * n; j++) x[k]![j]! -= f * x[i]![j]!;
      }
    }
    return x.map((l) => l.slice(n));
  }),
  MUNIT: forte(([a]) => {
    const n = paraNumero(a ?? null);
    if (ehErro(n)) return n;
    const k = Math.trunc(n);
    if (k < 1 || k > 1000) return E.VALUE;
    return Array.from({ length: k }, (_, i) => Array.from({ length: k }, (_, j) => (i === j ? 1 : 0)));
  }),
  "CEILING.MATH": forte(([x, s, modo]) => arredondarMultiplo(x, s, modo, "cima")),
  "CEILING.PRECISE": forte(([x, s]) => arredondarMultiplo(x, s === undefined ? null : [[Math.abs(Number(primeiro(s) ?? 1))]], undefined, "cimaPreciso")),
  "ISO.CEILING": forte(([x, s]) => arredondarMultiplo(x, s === undefined ? null : [[Math.abs(Number(primeiro(s) ?? 1))]], undefined, "cimaPreciso")),
  "FLOOR.MATH": forte(([x, s, modo]) => arredondarMultiplo(x, s, modo, "baixo")),
  "FLOOR.PRECISE": forte(([x, s]) => arredondarMultiplo(x, s === undefined ? null : [[Math.abs(Number(primeiro(s) ?? 1))]], undefined, "baixoPreciso")),
  COMBINA: dois((n, k) => {
    const [a, b] = [Math.trunc(n), Math.trunc(k)];
    if (a < 0 || b < 0 || (a === 0 && b > 0)) return E.NUM;
    let r = 1;
    for (let i = 1; i <= b; i++) r = (r * (a + b - i)) / i;
    return Math.round(r);
  }),
  PERMUTATIONA: dois((n, k) => (n < 0 || k < 0 ? E.NUM : Math.trunc(n) ** Math.trunc(k))),
  GAMMA: um((x) => (x <= 0 && Number.isInteger(x) ? E.NUM : gama(x))),
  GAMMALN: um((x) => (x <= 0 ? E.NUM : lnGama(x))),
  "GAMMALN.PRECISE": um((x) => (x <= 0 ? E.NUM : lnGama(x))),

  // engenharia
  BIN2DEC: conversaoDeBase(2, null),
  BIN2HEX: conversaoDeBase(2, 16),
  BIN2OCT: conversaoDeBase(2, 8),
  DEC2BIN: conversaoDeBase(10, 2),
  DEC2HEX: conversaoDeBase(10, 16),
  DEC2OCT: conversaoDeBase(10, 8),
  HEX2BIN: conversaoDeBase(16, 2),
  HEX2DEC: conversaoDeBase(16, null),
  HEX2OCT: conversaoDeBase(16, 8),
  OCT2BIN: conversaoDeBase(8, 2),
  OCT2DEC: conversaoDeBase(8, null),
  OCT2HEX: conversaoDeBase(8, 16),
  BITAND: dois((a, b) => bits(a, b, (x, y) => x & y)),
  BITOR: dois((a, b) => bits(a, b, (x, y) => x | y)),
  BITXOR: dois((a, b) => bits(a, b, (x, y) => x ^ y)),
  BITLSHIFT: dois((a, k) => (a < 0 || a >= 2 ** 48 || Math.abs(k) > 53 || !Number.isInteger(a) ? E.NUM : ((r) => (r >= 2 ** 48 ? E.NUM : r))(k >= 0 ? a * 2 ** Math.trunc(k) : Math.floor(a / 2 ** -Math.trunc(k))))),
  BITRSHIFT: dois((a, k) => (a < 0 || a >= 2 ** 48 || Math.abs(k) > 53 || !Number.isInteger(a) ? E.NUM : ((r) => (r >= 2 ** 48 ? E.NUM : r))(k >= 0 ? Math.floor(a / 2 ** Math.trunc(k)) : a * 2 ** -Math.trunc(k)))),
  DELTA: forte(([a, b]) => {
    const x = paraNumero(a ?? null);
    const y = b === undefined || b === null ? 0 : paraNumero(b);
    if (ehErro(x)) return x;
    if (ehErro(y)) return y;
    return x === y ? 1 : 0;
  }),
  GESTEP: forte(([a, b]) => {
    const x = paraNumero(a ?? null);
    const y = b === undefined || b === null ? 0 : paraNumero(b);
    if (ehErro(x)) return x;
    if (ehErro(y)) return y;
    return x >= y ? 1 : 0;
  }),
  ERF: forte(([a, b]) => {
    const x = paraNumero(a ?? null);
    if (ehErro(x)) return x;
    if (b === undefined || b === null) return erf(x);
    const y = paraNumero(b);
    return ehErro(y) ? y : erf(y) - erf(x);
  }),
  "ERF.PRECISE": um(erf),
  ERFC: um((x) => 1 - erf(x)),
  "ERFC.PRECISE": um((x) => 1 - erf(x)),
  COMPLEX: forte(([a, b, suf]) => {
    const [re, im] = [paraNumero(a ?? null), paraNumero(b ?? null)];
    if (ehErro(re)) return re;
    if (ehErro(im)) return im;
    const s = suf === undefined || suf === null ? "i" : String(primeiro(suf));
    if (s !== "i" && s !== "j") return E.VALUE;
    return textoComplexo(re, im, s);
  }),
  IMREAL: cx1((a) => a),
  IMAGINARY: cx1((_, b) => b),
  IMABS: cx1((a, b) => Math.hypot(a, b)),
  IMARGUMENT: cx1((a, b) => (a === 0 && b === 0 ? E.DIV0 : Math.atan2(b, a))),
  IMCONJUGATE: cx1((a, b) => [a, -b]),
  IMSQRT: cx1((a, b) => { const r = Math.sqrt(Math.hypot(a, b)); const t = Math.atan2(b, a) / 2; return [r * Math.cos(t), r * Math.sin(t)]; }),
  IMEXP: cx1(cxExp),
  IMLN: cx1(cxLn),
  IMLOG10: cx1((a, b) => { const l = cxLn(a, b); return ehErro(l) ? l : [l[0] / Math.LN10, l[1] / Math.LN10]; }),
  IMLOG2: cx1((a, b) => { const l = cxLn(a, b); return ehErro(l) ? l : [l[0] / Math.LN2, l[1] / Math.LN2]; }),
  IMSIN: cx1((a, b) => [Math.sin(a) * Math.cosh(b), Math.cos(a) * Math.sinh(b)]),
  IMCOS: cx1((a, b) => [Math.cos(a) * Math.cosh(b), -Math.sin(a) * Math.sinh(b)]),
  IMTAN: cx1((a, b) => cxDiv(Math.sin(a) * Math.cosh(b), Math.cos(a) * Math.sinh(b), Math.cos(a) * Math.cosh(b), -Math.sin(a) * Math.sinh(b))),
  IMSINH: cx1((a, b) => [Math.sinh(a) * Math.cos(b), Math.cosh(a) * Math.sin(b)]),
  IMCOSH: cx1((a, b) => [Math.cosh(a) * Math.cos(b), Math.sinh(a) * Math.sin(b)]),
  IMSEC: cx1((a, b) => cxDiv(1, 0, Math.cos(a) * Math.cosh(b), -Math.sin(a) * Math.sinh(b))),
  IMCSC: cx1((a, b) => cxDiv(1, 0, Math.sin(a) * Math.cosh(b), Math.cos(a) * Math.sinh(b))),
  IMCOT: cx1((a, b) => cxDiv(Math.cos(a) * Math.cosh(b), -Math.sin(a) * Math.sinh(b), Math.sin(a) * Math.cosh(b), Math.cos(a) * Math.sinh(b))),
  IMSECH: cx1((a, b) => cxDiv(1, 0, Math.cosh(a) * Math.cos(b), Math.sinh(a) * Math.sin(b))),
  IMCSCH: cx1((a, b) => cxDiv(1, 0, Math.sinh(a) * Math.cos(b), Math.cosh(a) * Math.sin(b))),
  IMPOWER: forte(([z, n]) => {
    const c = lerComplexo(primeiro(z ?? null));
    const k = paraNumero(n ?? null);
    if (ehErro(c)) return c;
    if (ehErro(k)) return k;
    if (c[0] === 0 && c[1] === 0) return k > 0 ? "0" : E.NUM;
    const r = Math.hypot(c[0], c[1]) ** k;
    const t = Math.atan2(c[1], c[0]) * k;
    return textoComplexo(r * Math.cos(t), r * Math.sin(t), c[2]);
  }),
  IMSUM: forte((vs) => imVarios(vs, (a, b) => [a[0] + b[0], a[1] + b[1]])),
  IMPRODUCT: forte((vs) => imVarios(vs, (a, b) => cxMul(a[0], a[1], b[0], b[1]))),
  IMSUB: forte(([x, y]) => imVarios([x ?? null, y ?? null], (a, b) => [a[0] - b[0], a[1] - b[1]])),
  IMDIV: forte(([x, y]) => imVarios([x ?? null, y ?? null], (a, b) => cxDiv(a[0], a[1], b[0], b[1]))),

  // banco de dados
  DSUM: bd((v) => v.filter(ehNum).reduce((s, x) => s + x, 0)),
  DAVERAGE: bd((v) => { const n = v.filter(ehNum); return n.length ? media(n) : E.DIV0; }),
  DCOUNT: bd((v) => v.filter(ehNum).length),
  DCOUNTA: bd((v) => v.filter((x) => x !== null && x !== "").length),
  DMAX: bd((v) => { const n = v.filter(ehNum); return n.length ? Math.max(...n) : 0; }),
  DMIN: bd((v) => { const n = v.filter(ehNum); return n.length ? Math.min(...n) : 0; }),
  DPRODUCT: bd((v) => v.filter(ehNum).reduce((s, x) => s * x, 1)),
  DGET: bd((v) => (v.length === 0 ? E.VALUE : v.length > 1 ? E.NUM : (v[0] ?? null))),
  DSTDEV: bd((v) => { const r = varianciaDe(v.filter(ehNum), true); return ehErro(r) ? r : Math.sqrt(r); }),
  DSTDEVP: bd((v) => { const r = varianciaDe(v.filter(ehNum), false); return ehErro(r) ? r : Math.sqrt(r); }),
  DVAR: bd((v) => varianciaDe(v.filter(ehNum), true)),
  DVARP: bd((v) => varianciaDe(v.filter(ehNum), false)),

  // texto
  DOLLAR: forte(([n, d], c) => {
    const x = paraNumero(n ?? null);
    const casas = d === undefined || d === null ? 2 : paraNumero(d);
    if (ehErro(x)) return x;
    if (ehErro(casas)) return casas;
    const k = Math.trunc(casas);
    const v = k >= 0 ? x : Math.round(x / 10 ** -k) * 10 ** -k;
    const cod = `"R$ "#,##0${k > 0 ? `.${"0".repeat(k)}` : ""}`;
    return formatarValor(v, `${cod};-${cod}`, c.regiao);
  }),
  LENB: texto1((t) => new TextEncoder().encode(t).length),
  LEFTB: forte(([t, n], c) => { const s = paraTextoV(t ?? null, c.regiao); const k = n === undefined ? 1 : paraNumero(n); return ehErro(s) ? s : ehErro(k) ? k : s.slice(0, Math.max(0, k)); }),
  RIGHTB: forte(([t, n], c) => { const s = paraTextoV(t ?? null, c.regiao); const k = n === undefined ? 1 : paraNumero(n); return ehErro(s) ? s : ehErro(k) ? k : k <= 0 ? "" : s.slice(-k); }),
  MIDB: forte(([t, i, n], c) => { const s = paraTextoV(t ?? null, c.regiao); const a = paraNumero(i ?? null); const k = paraNumero(n ?? null); return ehErro(s) ? s : ehErro(a) ? a : ehErro(k) ? k : a < 1 || k < 0 ? E.VALUE : s.substr(a - 1, k); }),
  VALUETOTEXT: forte(([v, f], c) => {
    const x = primeiro(v ?? null);
    const estrito = f !== undefined && paraNumero(f) === 1;
    if (ehErro(x)) return x.codigo;
    if (typeof x === "string") return estrito ? `"${x.replace(/"/g, '""')}"` : x;
    return paraTextoV(x, c.regiao);
  }),
  ARRAYTOTEXT: forte(([v, f], c) => {
    const m = matriz(v ?? null);
    const estrito = f !== undefined && paraNumero(f) === 1;
    const t = (x: Escalar): string => (ehErro(x) ? x.codigo : typeof x === "string" ? (estrito ? `"${x}"` : x) : (paraTextoV(x, c.regiao) as string));
    if (!estrito) return m.flat().map(t).join(", ");
    const sep = c.regiao.decimal === "," ? ";" : ",";
    return `{${m.map((l) => l.map(t).join(sep)).join(c.regiao.decimal === "," ? "\\" : ";")}}`;
  }),
  ENCODEURL: texto1((t) => encodeURIComponent(t)),
  REGEXTEST: forte(([t, p, m], c) => {
    const s = paraTextoV(t ?? null, c.regiao);
    const re = regex(p, m);
    return ehErro(s) ? s : ehErro(re) ? re : re.test(s);
  }),
  REGEXEXTRACT: forte(([t, p, modo, m], c) => {
    const s = paraTextoV(t ?? null, c.regiao);
    const k = modo === undefined || modo === null ? 0 : paraNumero(modo);
    if (ehErro(s)) return s;
    if (ehErro(k)) return k;
    const re = regex(p, m, k === 1);
    if (ehErro(re)) return re;
    if (k === 1) {
      const todos = [...s.matchAll(re)].map((x) => [x[0]]);
      return todos.length ? todos : E.NA;
    }
    const x = re.exec(s);
    if (!x) return E.NA;
    return k === 2 ? [x.slice(1).map((g) => g ?? "")] : x[0];
  }),
  REGEXREPLACE: forte(([t, p, troca, ocorr, m], c) => {
    const s = paraTextoV(t ?? null, c.regiao);
    const r = paraTextoV(troca ?? null, c.regiao);
    const n = ocorr === undefined || ocorr === null ? 0 : paraNumero(ocorr);
    if (ehErro(s)) return s;
    if (ehErro(r)) return r;
    if (ehErro(n)) return n;
    const re = regex(p, m, true);
    if (ehErro(re)) return re;
    if (n === 0) return s.replace(re, r);
    let i = 0;
    const alvo = n > 0 ? n : [...s.matchAll(re)].length + n + 1;
    return s.replace(re, (x) => (++i === alvo ? x.replace(new RegExp(re.source, re.flags.replace("g", "")), r) : x));
  }),

  // datas
  DAYS360: forte(([a, b, m]) => {
    const x = paraNumero(a ?? null);
    const y = paraNumero(b ?? null);
    if (ehErro(x)) return x;
    if (ehErro(y)) return y;
    return dias360(x, y, m !== undefined && !!primeiro(m));
  }),
  YEARFRAC: forte(([a, b, base]) => {
    let x = paraNumero(a ?? null);
    let y = paraNumero(b ?? null);
    const k = base === undefined || base === null ? 0 : paraNumero(base);
    if (ehErro(x)) return x;
    if (ehErro(y)) return y;
    if (ehErro(k)) return k;
    [x, y] = [Math.floor(Math.min(x, y)), Math.floor(Math.max(x, y))];
    switch (Math.trunc(k)) {
      case 0: return dias360(x, y, false) / 360;
      case 1: {
        const a1 = dataDeSerial(x).getUTCFullYear();
        const a2 = dataDeSerial(y).getUTCFullYear();
        const bis = (ano: number): boolean => (ano % 4 === 0 && ano % 100 !== 0) || ano % 400 === 0;
        let dias: number;
        if (a1 === a2) dias = bis(a1) ? 366 : 365;
        else if (y - x <= 366 && a2 === a1 + 1) {
          const d1 = dataDeSerial(x);
          const d2 = dataDeSerial(y);
          const fev29 = (ano: number): number => serialDeData(ano, 2, 29) ?? -1;
          const temBis = (bis(a1) && x <= fev29(a1)) || (bis(a2) && y >= fev29(a2) && (d2.getUTCMonth() > 1 || (d2.getUTCMonth() === 1 && d2.getUTCDate() === 29)));
          void d1;
          dias = temBis ? 366 : 365;
        } else {
          let total = 0;
          for (let ano = a1; ano <= a2; ano++) total += bis(ano) ? 366 : 365;
          dias = total / (a2 - a1 + 1);
        }
        return (y - x) / dias;
      }
      case 2: return (y - x) / 360;
      case 3: return (y - x) / 365;
      case 4: return dias360(x, y, true) / 360;
      default: return E.NUM;
    }
  }),
  TIMEVALUE: texto1((t) => {
    const m = /(\d{1,2}):(\d{2})(?::(\d{2}(?:[.,]\d+)?))?\s*(AM|PM|a\.?\s?m\.?|p\.?\s?m\.?)?/i.exec(t);
    if (!m) return E.VALUE;
    let h = +m[1]!;
    const mi = +m[2]!;
    const se = m[3] ? Number(m[3].replace(",", ".")) : 0;
    const ap = m[4]?.toLowerCase().replace(/[.\s]/g, "");
    if (ap === "pm" && h < 12) h += 12;
    if (ap === "am" && h === 12) h = 0;
    if (h > 23 || mi > 59 || se >= 60) return E.VALUE;
    return (h * 3600 + mi * 60 + se) / 86400;
  }),
  "NETWORKDAYS.INTL": forte(([a, b, fds, f]) => {
    const x = paraNumero(a ?? null);
    const y = paraNumero(b ?? null);
    if (ehErro(x)) return x;
    if (ehErro(y)) return y;
    const fim = fimDeSemana(fds === null ? undefined : fds);
    if (ehErro(fim)) return fim;
    const feriados = feriadosDe(f);
    if (ehErro(feriados)) return feriados;
    const [ini, fi, sinal] = x <= y ? [Math.floor(x), Math.floor(y), 1] : [Math.floor(y), Math.floor(x), -1];
    let n = 0;
    for (let d = ini; d <= fi; d++) if (ehDiaUtilIntl(d, fim, feriados)) n++;
    return n * sinal;
  }),
  "WORKDAY.INTL": forte(([a, b, fds, f]) => {
    const x = paraNumero(a ?? null);
    const dias = paraNumero(b ?? null);
    if (ehErro(x)) return x;
    if (ehErro(dias)) return dias;
    const fim = fimDeSemana(fds === null ? undefined : fds);
    if (ehErro(fim)) return fim;
    const feriados = feriadosDe(f);
    if (ehErro(feriados)) return feriados;
    let d = Math.floor(x);
    let falta = Math.trunc(dias);
    const passo = falta >= 0 ? 1 : -1;
    for (let guarda = 0; falta !== 0 && guarda < 1e6; guarda++) {
      d += passo;
      if (ehDiaUtilIntl(d, fim, feriados)) falta -= passo;
    }
    return d;
  }),

  // informação e procura
  ISFORMULA: (a, c) => {
    const n = a[0];
    if (!n || n.t !== "ref") return E.VALUE;
    const i = abaIndice(c, n.aba);
    return i >= 0 && c.p.abas[i]!.celulas.get(chave(n.p.l, n.p.c))?.formula !== undefined;
  },
  FORMULATEXT: (a, c) => {
    const n = a[0];
    if (!n || (n.t !== "ref" && n.t !== "range")) return E.NA;
    const p = n.t === "ref" ? n.p : n.a;
    const i = abaIndice(c, n.aba);
    const f = i >= 0 ? c.p.abas[i]!.celulas.get(chave(p.l, p.c))?.formula : undefined;
    return f === undefined ? E.NA : `=${formulaParaTela(f, c.regiao)}`;
  },
  ISREF: (a) => !!a[0] && (a[0].t === "ref" || a[0].t === "range"),
  "ERROR.TYPE": forte(([x]) => {
    const v = primeiro(x ?? null);
    if (!ehErro(v)) return E.NA;
    const tipos: Record<string, number> = { "#NULL!": 1, "#DIV/0!": 2, "#VALUE!": 3, "#REF!": 4, "#NAME?": 5, "#NUM!": 6, "#N/A": 7, "#GETTING_DATA": 8, "#SPILL!": 9, "#CALC!": 14 };
    return tipos[v.codigo] ?? E.NA;
  }),
  TYPE: forte(([x]) => (x !== undefined && ehMatriz(x) ? 64 : typeof x === "number" || x === null || x === undefined ? 1 : typeof x === "string" ? 2 : typeof x === "boolean" ? 4 : ehErro(x) ? 16 : 1)),
  SHEET: (a, c) => {
    const n = a[0];
    if (!n) return c.aba + 1;
    if (n.t === "ref" || n.t === "range") { const i = abaIndice(c, n.aba); return i >= 0 ? i + 1 : E.REF; }
    const nome = avaliar(n, c);
    const i = c.p.abas.findIndex((x) => x.nome.toLowerCase() === String(primeiro(nome) ?? "").toLowerCase());
    return i >= 0 ? i + 1 : E.NA;
  },
  SHEETS: (a, c) => (a[0] ? 1 : c.p.abas.length),
  AREAS: (a) => (!a[0] ? E.VALUE : a[0].t === "ref" || a[0].t === "range" ? 1 : E.VALUE),
  ADDRESS: forte(([l, col, abs, a1, aba], c) => {
    const [r, k] = [paraNumero(l ?? null), paraNumero(col ?? null)];
    if (ehErro(r)) return r;
    if (ehErro(k)) return k;
    const tipo = abs === undefined || abs === null ? 1 : paraNumero(abs);
    if (ehErro(tipo)) return tipo;
    if (r < 1 || k < 1 || tipo < 1 || tipo > 4) return E.VALUE;
    const estiloA1 = a1 === undefined || a1 === null ? true : !!primeiro(a1);
    const [absL, absC] = [tipo === 1 || tipo === 2, tipo === 1 || tipo === 3];
    const ref = estiloA1 ? `${absC ? "$" : ""}${indiceParaColuna(Math.trunc(k) - 1)}${absL ? "$" : ""}${Math.trunc(r)}` : `R${absL ? Math.trunc(r) : `[${Math.trunc(r)}]`}C${absC ? Math.trunc(k) : `[${Math.trunc(k)}]`}`;
    const nomeAba = aba === undefined || aba === null ? "" : String(primeiro(aba));
    void c;
    return nomeAba ? `${/^[A-Za-z_][\w.]*$/.test(nomeAba) ? nomeAba : `'${nomeAba.replace(/'/g, "''")}'`}!${ref}` : ref;
  }),
  HYPERLINK: forte(([url, nome]) => (nome === undefined || nome === null ? primeiro(url ?? null) : primeiro(nome))),

  // financeiras
  FVSCHEDULE: forte(([pv, taxas]) => {
    const x = paraNumero(pv ?? null);
    if (ehErro(x)) return x;
    let r = x;
    for (const t of achatar(taxas ?? null)) {
      const k = t === null ? 0 : paraNumero(t);
      if (ehErro(k)) return k;
      r *= 1 + k;
    }
    return r;
  }),
  ISPMT: forte((vs) => financeira(vs, 4, ([r, per, n, pv]) => (n === 0 ? E.DIV0 : pv! * r! * (per! / n! - 1)))),
  MIRR: forte(([vs, fin, re]) => {
    const n = nums(vs);
    const [f, r] = [paraNumero(fin ?? null), paraNumero(re ?? null)];
    if (ehErro(f)) return f;
    if (ehErro(r)) return r;
    const k = n.length;
    const pos = n.reduce((s, x, i) => s + (x > 0 ? x * (1 + r) ** (k - 1 - i) : 0), 0);
    const neg = n.reduce((s, x, i) => s + (x < 0 ? x / (1 + f) ** i : 0), 0);
    if (pos === 0 || neg === 0) return E.DIV0;
    return (-pos / neg) ** (1 / (k - 1)) - 1;
  }),
  XNPV: forte(([taxa, vs, ds]) => {
    const r = paraNumero(taxa ?? null);
    if (ehErro(r)) return r;
    const v = achatar(vs ?? null);
    const d = achatar(ds ?? null);
    if (v.length !== d.length || !v.length) return E.NUM;
    if (v.some((x) => !ehNum(x)) || d.some((x) => !ehNum(x))) return E.VALUE;
    const d0 = d[0] as number;
    return v.reduce<number>((s, x, i) => s + (x as number) / (1 + r) ** (((d[i] as number) - d0) / 365), 0);
  }),
  XIRR: forte(([vs, ds, palpite]) => {
    const v = achatar(vs ?? null);
    const d = achatar(ds ?? null);
    if (v.length !== d.length || v.length < 2) return E.NUM;
    if (v.some((x) => !ehNum(x)) || d.some((x) => !ehNum(x))) return E.VALUE;
    const g = palpite === undefined || palpite === null ? 0.1 : paraNumero(palpite);
    if (ehErro(g)) return g;
    const d0 = d[0] as number;
    if (!v.some((x) => (x as number) > 0) || !v.some((x) => (x as number) < 0)) return E.NUM;
    return newton((r) => v.reduce<number>((s, x, i) => s + (x as number) / (1 + r) ** (((d[i] as number) - d0) / 365), 0), g);
  }),
  RRI: forte((vs) => financeira(vs, 3, ([n, pv, fv]) => (n! <= 0 || pv === 0 ? E.NUM : (fv! / pv!) ** (1 / n!) - 1))),
  PDURATION: forte((vs) => financeira(vs, 3, ([r, pv, fv]) => (r! <= 0 || pv! <= 0 || fv! <= 0 ? E.NUM : (Math.log(fv!) - Math.log(pv!)) / Math.log(1 + r!)))),
  DB: forte((vs) => financeira(vs, 4, ([custo, residual, vida, per, mes = 12]) => {
    if (custo! < 0 || vida! <= 0 || per! <= 0 || mes! < 1 || mes! > 12 || per! > vida! + 1) return E.NUM;
    const taxa = Math.round((1 - (residual! / custo!) ** (1 / vida!)) * 1000) / 1000;
    let total = 0;
    let dep = 0;
    for (let p = 1; p <= Math.trunc(per!); p++) {
      dep = p === 1 ? (custo! * taxa * mes!) / 12 : p === Math.trunc(vida!) + 1 ? ((custo! - total) * taxa * (12 - mes!)) / 12 : (custo! - total) * taxa;
      total += dep;
    }
    return dep;
  })),
  DDB: forte((vs) => financeira(vs, 4, ([custo, residual, vida, per, fator = 2]) => {
    if (custo! < 0 || residual! < 0 || vida! <= 0 || per! <= 0 || per! > vida! || fator <= 0) return E.NUM;
    let valor = custo!;
    let dep = 0;
    for (let p = 1; p <= Math.ceil(per!); p++) {
      dep = Math.min(valor * (fator / vida!), Math.max(0, valor - residual!));
      valor -= dep;
    }
    return dep;
  })),
  VDB: forte((vs) => financeira(vs, 5, ([custo, residual, vida, ini, fim, fator = 2, semTroca = 0]) => {
    if (ini! < 0 || fim! < ini! || fim! > vida!) return E.NUM;
    let valor = custo!;
    let total = 0;
    for (let p = 0; p < Math.ceil(fim!); p++) {
      const ddb = valor * (fator / vida!);
      const linear = (valor - residual!) / (vida! - p);
      const dep = Math.max(0, Math.min(valor - residual!, semTroca ? ddb : Math.max(ddb, linear)));
      const ini0 = Math.max(p, ini!);
      const fim0 = Math.min(p + 1, fim!);
      if (fim0 > ini0) total += dep * (fim0 - ini0);
      valor -= dep;
    }
    return total;
  })),
  CUMIPMT: forte((vs) => financeira(vs, 6, ([r, n, pv, ini, fim, tipo]) => {
    if (r! <= 0 || n! <= 0 || pv! <= 0 || ini! < 1 || fim! < ini! || fim! > n! || (tipo !== 0 && tipo !== 1)) return E.NUM;
    let s = 0;
    for (let p = Math.trunc(ini!); p <= Math.trunc(fim!); p++) s += jurosDoPeriodo(r!, p, n!, pv!, tipo!);
    return s;
  })),
  CUMPRINC: forte((vs) => financeira(vs, 6, ([r, n, pv, ini, fim, tipo]) => {
    if (r! <= 0 || n! <= 0 || pv! <= 0 || ini! < 1 || fim! < ini! || fim! > n! || (tipo !== 0 && tipo !== 1)) return E.NUM;
    const pmt = (-pv! * r! * (1 + r!) ** n!) / (((1 + r!) ** n! - 1) * (1 + r! * tipo!));
    let s = 0;
    for (let p = Math.trunc(ini!); p <= Math.trunc(fim!); p++) s += pmt - jurosDoPeriodo(r!, p, n!, pv!, tipo!);
    return s;
  })),
  DOLLARDE: dois((x, f) => { const k = Math.trunc(f); if (k < 0) return E.NUM; if (k === 0) return E.DIV0; const i = Math.trunc(x); const d = 10 ** Math.ceil(Math.log10(k)); return i + ((x - i) * d) / k; }),
  DOLLARFR: dois((x, f) => { const k = Math.trunc(f); if (k < 0) return E.NUM; if (k === 0) return E.DIV0; const i = Math.trunc(x); const d = 10 ** Math.ceil(Math.log10(k)); return i + ((x - i) * k) / d; }),
  TBILLPRICE: forte((vs) => financeira(vs, 3, ([liq, venc, desc]) => (venc! <= liq! || venc! - liq! > 366 || desc! <= 0 ? E.NUM : 100 * (1 - (desc! * (venc! - liq!)) / 360)))),
  TBILLYIELD: forte((vs) => financeira(vs, 3, ([liq, venc, preco]) => (venc! <= liq! || venc! - liq! > 366 || preco! <= 0 ? E.NUM : ((100 - preco!) / preco!) * (360 / (venc! - liq!))))),
  TBILLEQ: forte((vs) => financeira(vs, 3, ([liq, venc, desc]) => (venc! <= liq! || venc! - liq! > 366 || desc! <= 0 ? E.NUM : (365 * desc!) / (360 - desc! * (venc! - liq!))))),
};
Object.assign(FUNCOES, MAIS_FUNCOES);

function somaDePares(a: V | undefined, b: V | undefined, f: (x: number, y: number) => number): V {
  const x = achatar(a ?? null);
  const y = achatar(b ?? null);
  if (x.length !== y.length) return E.NA;
  let s = 0;
  for (let i = 0; i < x.length; i++) if (ehNum(x[i]!) && ehNum(y[i]!)) s += f(x[i] as number, y[i] as number);
  return s;
}
function bits(a: number, b: number, f: (x: bigint, y: bigint) => bigint): number | ErroF {
  if (a < 0 || b < 0 || a >= 2 ** 48 || b >= 2 ** 48 || !Number.isInteger(a) || !Number.isInteger(b)) return E.NUM;
  return Number(f(BigInt(a), BigInt(b)));
}
function imVarios(vs: V[], f: (a: [number, number], b: [number, number]) => [number, number] | ErroF): V {
  let acc: [number, number] | null = null;
  let suf = "i";
  for (const v of vs) for (const x of achatar(v)) {
    if (x === null || x === "") continue;
    const z = lerComplexo(x);
    if (ehErro(z)) return z;
    suf = z[2];
    if (acc === null) acc = [z[0], z[1]];
    else {
      const r = f(acc, [z[0], z[1]]);
      if (ehErro(r)) return r;
      acc = r;
    }
  }
  return acc === null ? E.VALUE : textoComplexo(acc[0], acc[1], suf);
}
function arredondarMultiplo(x: V | undefined, s: V | null | undefined, modo: V | undefined, tipo: "cima" | "baixo" | "cimaPreciso" | "baixoPreciso"): V {
  const n = paraNumero(x ?? null);
  if (ehErro(n)) return n;
  const sig = s === undefined || s === null ? 1 : paraNumero(primeiro(s));
  if (ehErro(sig)) return sig;
  const k = Math.abs(sig);
  if (k === 0) return 0;
  const m = modo === undefined || modo === null ? 0 : paraNumero(primeiro(modo));
  if (ehErro(m)) return m;
  if (tipo === "cimaPreciso") return Math.ceil(n / k) * k;
  if (tipo === "baixoPreciso") return Math.floor(n / k) * k;
  // .MATH: negativos vão para o zero, a menos que o modo seja diferente de zero
  if (tipo === "cima") return n < 0 && m !== 0 ? Math.floor(n / k) * k : Math.ceil(n / k) * k;
  return n < 0 && m !== 0 ? Math.ceil(n / k) * k : Math.floor(n / k) * k;
}
function regex(p: V | undefined, m: V | undefined, global = false): RegExp | ErroF {
  const padrao = String(primeiro(p ?? null) ?? "");
  const maiusculas = m === undefined || m === null ? 0 : paraNumero(primeiro(m));
  if (ehErro(maiusculas)) return maiusculas;
  try {
    return new RegExp(padrao, `${global ? "g" : ""}${maiusculas === 1 ? "i" : ""}u`);
  } catch {
    return E.VALUE;
  }
}
/** Juros do período `per` (como IPGTO), para PGTOJURACUM e PGTOCAPACUM. */
function jurosDoPeriodo(r: number, per: number, n: number, pv: number, tipo: number): number {
  if (tipo === 1 && per === 1) return 0;
  const pmt = (-pv * r * (1 + r) ** n) / (((1 + r) ** n - 1) * (1 + r * tipo));
  const k = per - 1;
  const juros = -(pv * (1 + r) ** k + (pmt * (1 + r * tipo) * ((1 + r) ** k - 1)) / r) * r;
  return tipo === 1 ? juros / (1 + r) : juros;
}

// ---- funções especiais: gama, erro (para as distribuições)
const LANCZOS = [676.5203681218851, -1259.1392167224028, 771.32342877765313, -176.61502916214059, 12.507343278686905, -0.13857109526572012, 9.9843695780195716e-6, 1.5056327351493116e-7];
function lnGama(x: number): number {
  if (x < 0.5) return Math.log(Math.PI / Math.abs(Math.sin(Math.PI * x))) - lnGama(1 - x);
  const z = x - 1;
  let a = 0.99999999999980993;
  const t = z + 7.5;
  for (let i = 0; i < 8; i++) a += LANCZOS[i]! / (z + i + 1);
  return 0.5 * Math.log(2 * Math.PI) + (z + 0.5) * Math.log(t) - t + Math.log(a);
}
function gama(x: number): number {
  if (x < 0.5) return Math.PI / (Math.sin(Math.PI * x) * gama(1 - x));
  return Math.exp(lnGama(x));
}
/** P(a, x): gama incompleta regularizada (série e fração contínua). */
function gamaInc(a: number, x: number): number {
  if (x <= 0) return 0;
  const gln = lnGama(a);
  if (x < a + 1) {
    let ap = a;
    let soma = 1 / a;
    let del = soma;
    for (let n = 0; n < 1000; n++) {
      ap++;
      del *= x / ap;
      soma += del;
      if (Math.abs(del) < Math.abs(soma) * 1e-16) break;
    }
    return soma * Math.exp(-x + a * Math.log(x) - gln);
  }
  let b = x + 1 - a;
  let c = 1e300;
  let d = 1 / b;
  let h = d;
  for (let i = 1; i < 1000; i++) {
    const an = -i * (i - a);
    b += 2;
    d = an * d + b;
    if (Math.abs(d) < 1e-300) d = 1e-300;
    c = b + an / c;
    if (Math.abs(c) < 1e-300) c = 1e-300;
    d = 1 / d;
    const del = d * c;
    h *= del;
    if (Math.abs(del - 1) < 1e-16) break;
  }
  return 1 - Math.exp(-x + a * Math.log(x) - gln) * h;
}
function erf(x: number): number {
  return x >= 0 ? gamaInc(0.5, x * x) : -gamaInc(0.5, x * x);
}


// ------------------------------------------------------------------ estatística: distribuições, inversas e testes

/** I_x(a, b): beta incompleta regularizada (fração contínua de Lentz). */
function betaInc(x: number, a: number, b: number): number {
  if (x <= 0) return 0;
  if (x >= 1) return 1;
  const bt = Math.exp(lnGama(a + b) - lnGama(a) - lnGama(b) + a * Math.log(x) + b * Math.log(1 - x));
  const fc = (x: number, a: number, b: number): number => {
    const [qab, qap, qam] = [a + b, a + 1, a - 1];
    let c = 1;
    let d = 1 - (qab * x) / qap;
    if (Math.abs(d) < 1e-300) d = 1e-300;
    d = 1 / d;
    let h = d;
    for (let m = 1; m <= 1000; m++) {
      const m2 = 2 * m;
      let aa = (m * (b - m) * x) / ((qam + m2) * (a + m2));
      d = 1 + aa * d; if (Math.abs(d) < 1e-300) d = 1e-300;
      c = 1 + aa / c; if (Math.abs(c) < 1e-300) c = 1e-300;
      d = 1 / d; h *= d * c;
      aa = (-(a + m) * (qab + m) * x) / ((a + m2) * (qap + m2));
      d = 1 + aa * d; if (Math.abs(d) < 1e-300) d = 1e-300;
      c = 1 + aa / c; if (Math.abs(c) < 1e-300) c = 1e-300;
      d = 1 / d;
      const del = d * c;
      h *= del;
      if (Math.abs(del - 1) < 1e-16) break;
    }
    return h;
  };
  return x < (a + 1) / (a + b + 2) ? (bt * fc(x, a, b)) / a : 1 - (bt * fc(1 - x, b, a)) / b;
}
const normalPadrao = (z: number): number => 0.5 * (1 + erf(z / Math.SQRT2));
const densidadeNormal = (z: number): number => Math.exp(-0.5 * z * z) / Math.sqrt(2 * Math.PI);
/** Inversa da normal padrão (Acklam) com um passo de Halley: precisão perto de 1e-15. */
function normalInv(p: number): number {
  const a = [-3.969683028665376e1, 2.209460984245205e2, -2.759285104469687e2, 1.38357751867269e2, -3.066479806614716e1, 2.506628277459239];
  const b = [-5.447609879822406e1, 1.615858368580409e2, -1.556989798598866e2, 6.680131188771972e1, -1.328068155288572e1];
  const c = [-7.784894002430293e-3, -3.223964580411365e-1, -2.400758277161838, -2.549732539343734, 4.374664141464968, 2.938163982698783];
  const d = [7.784695709041462e-3, 3.224671290700398e-1, 2.445134137142996, 3.754408661907416];
  let x: number;
  if (p < 0.02425) {
    const q = Math.sqrt(-2 * Math.log(p));
    x = (((((c[0]! * q + c[1]!) * q + c[2]!) * q + c[3]!) * q + c[4]!) * q + c[5]!) / ((((d[0]! * q + d[1]!) * q + d[2]!) * q + d[3]!) * q + 1);
  } else if (p <= 1 - 0.02425) {
    const q = p - 0.5;
    const r = q * q;
    x = ((((((a[0]! * r + a[1]!) * r + a[2]!) * r + a[3]!) * r + a[4]!) * r + a[5]!) * q) / (((((b[0]! * r + b[1]!) * r + b[2]!) * r + b[3]!) * r + b[4]!) * r + 1);
  } else {
    const q = Math.sqrt(-2 * Math.log(1 - p));
    x = -(((((c[0]! * q + c[1]!) * q + c[2]!) * q + c[3]!) * q + c[4]!) * q + c[5]!) / ((((d[0]! * q + d[1]!) * q + d[2]!) * q + d[3]!) * q + 1);
  }
  const e = normalPadrao(x) - p;
  const u = e * Math.sqrt(2 * Math.PI) * Math.exp((x * x) / 2);
  return x - u / (1 + (x * u) / 2);
}
/** Inversa de uma distribuição contínua crescente por bisseção (precisa e segura), entre `lo` e `hi`. */
function inversa(cdf: (x: number) => number, p: number, lo: number, hi: number): number | ErroF {
  if (!(p >= 0 && p <= 1)) return E.NUM;
  let [a, b] = [lo, hi];
  while (cdf(b) < p && b < 1e300) b *= 2;
  for (let i = 0; i < 300; i++) {
    const m = (a + b) / 2;
    if (cdf(m) < p) a = m; else b = m;
    if (b - a <= 1e-15 * Math.max(1, Math.abs(m))) break;
  }
  return (a + b) / 2;
}
const cdfT = (t: number, n: number): number => { const x = n / (n + t * t); const p = 0.5 * betaInc(x, n / 2, 0.5); return t >= 0 ? 1 - p : p; };
const cdfF = (x: number, d1: number, d2: number): number => (x <= 0 ? 0 : betaInc((d1 * x) / (d1 * x + d2), d1 / 2, d2 / 2));
const cdfQui = (x: number, k: number): number => (x <= 0 ? 0 : gamaInc(k / 2, x / 2));
const lnComb = (n: number, k: number): number => lnGama(n + 1) - lnGama(k + 1) - lnGama(n - k + 1);
const pmfBinom = (k: number, n: number, p: number): number => (k < 0 || k > n ? 0 : p === 0 ? (k === 0 ? 1 : 0) : p === 1 ? (k === n ? 1 : 0) : Math.exp(lnComb(n, k) + k * Math.log(p) + (n - k) * Math.log(1 - p)));
const acumulada = (x: V | undefined): boolean | ErroF => { const v = primeiro(x ?? null); if (typeof v === "boolean") return v; const n = paraNumero(v); return ehErro(n) ? n : n !== 0; };
/** Lê os n primeiros argumentos como números; `f` recebe já sem erros. */
const nArgs = (n: number, f: (x: number[], resto: V[]) => V): Fn => forte((vs) => {
  if (vs.length < n) return E.VALUE;
  const x: number[] = [];
  for (let i = 0; i < n; i++) { const v = paraNumero(vs[i]!); if (ehErro(v)) return v; x.push(v); }
  const r = f(x, vs.slice(n));
  return typeof r === "number" && !Number.isFinite(r) ? E.NUM : r;
});
const comCumul = (n: number, f: (x: number[], cumul: boolean) => number | ErroF): Fn => nArgs(n, (x, resto) => { const c = acumulada(resto[0]); return ehErro(c) ? c : f(x, c); });
/** Valores com texto e lógicos contando (MÉDIAA, MÁXIMOA…): texto = 0, VERDADEIRO = 1. */
const valoresA = (vs: V[]): number[] => vs.flatMap((v) => achatar(v)).flatMap((x) => (typeof x === "number" ? [x] : typeof x === "boolean" ? [x ? 1 : 0] : typeof x === "string" ? [0] : []));
const pares = (a: V | undefined, b: V | undefined): [number[], number[]] | ErroF => {
  const x = achatar(a ?? null);
  const y = achatar(b ?? null);
  if (x.length !== y.length) return E.NA;
  const xs: number[] = [];
  const ys: number[] = [];
  for (let i = 0; i < x.length; i++) if (ehNum(x[i]!) && ehNum(y[i]!)) { xs.push(x[i] as number); ys.push(y[i] as number); }
  return [xs, ys];
};
const desvioDe = (n: number[], amostra: boolean): number | ErroF => { const v = varianciaDe(n, amostra); return ehErro(v) ? v : Math.sqrt(v); };
function retaDeAjuste(ys: number[], xs: number[]): { a: number; b: number } | ErroF {
  const n = ys.length;
  if (n < 1 || xs.length !== n) return E.REF;
  const mx = media(xs);
  const my = media(ys);
  let sxx = 0;
  let sxy = 0;
  for (let i = 0; i < n; i++) { sxx += (xs[i]! - mx) ** 2; sxy += (xs[i]! - mx) * (ys[i]! - my); }
  if (sxx === 0) return E.DIV0;
  const b = sxy / sxx;
  return { a: my - b * mx, b };
}
function testeT(a: V | undefined, b: V | undefined, caudas: number, tipo: number): number | ErroF {
  if (tipo === 1) {
    const p = pares(a, b);
    if (ehErro(p)) return p;
    const d = p[0].map((x, i) => x - p[1][i]!);
    const n = d.length;
    const s = desvioDe(d, true);
    if (ehErro(s)) return s;
    if (s === 0) return E.DIV0;
    const t = media(d) / (s / Math.sqrt(n));
    return caudas * (1 - cdfT(Math.abs(t), n - 1));
  }
  const x = nums(a);
  const y = nums(b);
  if (x.length < 2 || y.length < 2) return E.DIV0;
  const [vx, vy] = [varianciaDe(x, true) as number, varianciaDe(y, true) as number];
  let t: number;
  let gl: number;
  if (tipo === 2) {
    const sp = ((x.length - 1) * vx + (y.length - 1) * vy) / (x.length + y.length - 2);
    t = (media(x) - media(y)) / Math.sqrt(sp * (1 / x.length + 1 / y.length));
    gl = x.length + y.length - 2;
  } else {
    const [qx, qy] = [vx / x.length, vy / y.length];
    t = (media(x) - media(y)) / Math.sqrt(qx + qy);
    gl = (qx + qy) ** 2 / (qx ** 2 / (x.length - 1) + qy ** 2 / (y.length - 1));
  }
  return caudas * (1 - cdfT(Math.abs(t), gl));
}

const ESTATISTICA: Record<string, Fn> = {
  "NORM.DIST": comCumul(3, ([x, m, s], c) => (s! <= 0 ? E.NUM : c ? normalPadrao((x! - m!) / s!) : densidadeNormal((x! - m!) / s!) / s!)),
  NORMDIST: comCumul(3, ([x, m, s], c) => (s! <= 0 ? E.NUM : c ? normalPadrao((x! - m!) / s!) : densidadeNormal((x! - m!) / s!) / s!)),
  "NORM.S.DIST": comCumul(1, ([z], c) => (c ? normalPadrao(z!) : densidadeNormal(z!))),
  NORMSDIST: nArgs(1, ([z]) => normalPadrao(z!)),
  "NORM.INV": nArgs(3, ([p, m, s]) => (p! <= 0 || p! >= 1 || s! <= 0 ? E.NUM : m! + s! * normalInv(p!))),
  NORMINV: nArgs(3, ([p, m, s]) => (p! <= 0 || p! >= 1 || s! <= 0 ? E.NUM : m! + s! * normalInv(p!))),
  "NORM.S.INV": nArgs(1, ([p]) => (p! <= 0 || p! >= 1 ? E.NUM : normalInv(p!))),
  NORMSINV: nArgs(1, ([p]) => (p! <= 0 || p! >= 1 ? E.NUM : normalInv(p!))),
  STANDARDIZE: nArgs(3, ([x, m, s]) => (s! <= 0 ? E.NUM : (x! - m!) / s!)),
  PHI: nArgs(1, ([x]) => densidadeNormal(x!)),
  GAUSS: nArgs(1, ([x]) => normalPadrao(x!) - 0.5),
  "LOGNORM.DIST": comCumul(3, ([x, m, s], c) => (x! <= 0 || s! <= 0 ? E.NUM : c ? normalPadrao((Math.log(x!) - m!) / s!) : densidadeNormal((Math.log(x!) - m!) / s!) / (x! * s!))),
  LOGNORMDIST: nArgs(3, ([x, m, s]) => (x! <= 0 || s! <= 0 ? E.NUM : normalPadrao((Math.log(x!) - m!) / s!))),
  "LOGNORM.INV": nArgs(3, ([p, m, s]) => (p! <= 0 || p! >= 1 || s! <= 0 ? E.NUM : Math.exp(m! + s! * normalInv(p!)))),
  LOGINV: nArgs(3, ([p, m, s]) => (p! <= 0 || p! >= 1 || s! <= 0 ? E.NUM : Math.exp(m! + s! * normalInv(p!)))),
  "EXPON.DIST": comCumul(2, ([x, l], c) => (x! < 0 || l! <= 0 ? E.NUM : c ? 1 - Math.exp(-l! * x!) : l! * Math.exp(-l! * x!))),
  EXPONDIST: comCumul(2, ([x, l], c) => (x! < 0 || l! <= 0 ? E.NUM : c ? 1 - Math.exp(-l! * x!) : l! * Math.exp(-l! * x!))),
  "POISSON.DIST": comCumul(2, ([x, m], c) => {
    const k = Math.trunc(x!);
    if (k < 0 || m! < 0) return E.NUM;
    const pmf = (i: number): number => Math.exp(i * Math.log(m!) - m! - lnGama(i + 1));
    if (!c) return pmf(k);
    return 1 - gamaInc(k + 1, m!);
  }),
  POISSON: comCumul(2, ([x, m], c) => { const k = Math.trunc(x!); if (k < 0 || m! < 0) return E.NUM; return c ? 1 - gamaInc(k + 1, m!) : Math.exp(k * Math.log(m!) - m! - lnGama(k + 1)); }),
  "BINOM.DIST": comCumul(3, ([x, n, p], c) => {
    const [k, t] = [Math.trunc(x!), Math.trunc(n!)];
    if (k < 0 || k > t || p! < 0 || p! > 1) return E.NUM;
    if (!c) return pmfBinom(k, t, p!);
    return k === t ? 1 : 1 - betaInc(p!, k + 1, t - k);
  }),
  BINOMDIST: comCumul(3, ([x, n, p], c) => { const [k, t] = [Math.trunc(x!), Math.trunc(n!)]; if (k < 0 || k > t || p! < 0 || p! > 1) return E.NUM; return c ? (k === t ? 1 : 1 - betaInc(p!, k + 1, t - k)) : pmfBinom(k, t, p!); }),
  "BINOM.DIST.RANGE": forte((vs) => {
    const n = vs.map((v) => paraNumero(v));
    for (const x of n) if (ehErro(x)) return x;
    const [t, p, s1, s2 = s1] = (n as number[]).map((x, i) => (i === 1 ? x : Math.trunc(x)));
    if (t! < 0 || p! < 0 || p! > 1 || s1! < 0 || s2! < s1! || s2! > t!) return E.NUM;
    let r = 0;
    for (let k = s1!; k <= s2!; k++) r += pmfBinom(k, t!, p!);
    return r;
  }),
  "BINOM.INV": nArgs(3, ([n, p, a]) => {
    const t = Math.trunc(n!);
    if (t < 0 || p! < 0 || p! > 1 || a! < 0 || a! > 1) return E.NUM;
    let acum = 0;
    for (let k = 0; k <= t; k++) { acum += pmfBinom(k, t, p!); if (acum >= a! - 1e-14) return k; }
    return t;
  }),
  CRITBINOM: nArgs(3, ([n, p, a]) => {
    const t = Math.trunc(n!);
    if (t < 0 || p! < 0 || p! > 1 || a! < 0 || a! > 1) return E.NUM;
    let acum = 0;
    for (let k = 0; k <= t; k++) { acum += pmfBinom(k, t, p!); if (acum >= a! - 1e-14) return k; }
    return t;
  }),
  "NEGBINOM.DIST": comCumul(3, ([f, s, p], c) => {
    const [k, r] = [Math.trunc(f!), Math.trunc(s!)];
    if (k < 0 || r < 1 || p! <= 0 || p! >= 1) return E.NUM;
    return c ? betaInc(p!, r, k + 1) : Math.exp(lnComb(k + r - 1, r - 1) + r * Math.log(p!) + k * Math.log(1 - p!));
  }),
  NEGBINOMDIST: nArgs(3, ([f, s, p]) => { const [k, r] = [Math.trunc(f!), Math.trunc(s!)]; if (k < 0 || r < 1 || p! <= 0 || p! >= 1) return E.NUM; return Math.exp(lnComb(k + r - 1, r - 1) + r * Math.log(p!) + k * Math.log(1 - p!)); }),
  "HYPGEOM.DIST": comCumul(4, ([x, n, M, N], c) => {
    const [k, a, b, t] = [x!, n!, M!, N!].map(Math.trunc) as [number, number, number, number];
    if (k < 0 || k > a || k > b || a > t || b > t || a - k > t - b) return E.NUM;
    const pmf = (i: number): number => Math.exp(lnComb(b, i) + lnComb(t - b, a - i) - lnComb(t, a));
    if (!c) return pmf(k);
    let s = 0;
    for (let i = Math.max(0, a - (t - b)); i <= k; i++) s += pmf(i);
    return s;
  }),
  HYPGEOMDIST: nArgs(4, ([x, n, M, N]) => { const [k, a, b, t] = [x!, n!, M!, N!].map(Math.trunc) as [number, number, number, number]; if (k < 0 || k > a || k > b || a > t || b > t) return E.NUM; return Math.exp(lnComb(b, k) + lnComb(t - b, a - k) - lnComb(t, a)); }),
  "GAMMA.DIST": comCumul(3, ([x, a, b], c) => (x! < 0 || a! <= 0 || b! <= 0 ? E.NUM : c ? gamaInc(a!, x! / b!) : Math.exp((a! - 1) * Math.log(x!) - x! / b! - lnGama(a!) - a! * Math.log(b!)))),
  GAMMADIST: comCumul(3, ([x, a, b], c) => (x! < 0 || a! <= 0 || b! <= 0 ? E.NUM : c ? gamaInc(a!, x! / b!) : Math.exp((a! - 1) * Math.log(x!) - x! / b! - lnGama(a!) - a! * Math.log(b!)))),
  "GAMMA.INV": nArgs(3, ([p, a, b]) => (p! < 0 || p! >= 1 || a! <= 0 || b! <= 0 ? E.NUM : inversa((x) => gamaInc(a!, x / b!), p!, 0, Math.max(1, a! * b! * 4)))),
  GAMMAINV: nArgs(3, ([p, a, b]) => (p! < 0 || p! >= 1 || a! <= 0 || b! <= 0 ? E.NUM : inversa((x) => gamaInc(a!, x / b!), p!, 0, Math.max(1, a! * b! * 4)))),
  "BETA.DIST": forte((vs) => {
    const n: number[] = [];
    for (const [i, v] of vs.entries()) { if (i === 3) continue; const x = paraNumero(v); if (ehErro(x)) return x; n.push(x); }
    const c = acumulada(vs[3]);
    if (ehErro(c)) return c;
    const [x, a, b, A = 0, B = 1] = n;
    if (a! <= 0 || b! <= 0 || x! < A || x! > B || A === B) return E.NUM;
    const z = (x! - A) / (B - A);
    return c ? betaInc(z, a!, b!) : Math.exp((a! - 1) * Math.log(z) + (b! - 1) * Math.log(1 - z) - (lnGama(a!) + lnGama(b!) - lnGama(a! + b!))) / (B - A);
  }),
  BETADIST: forte((vs) => {
    const n: number[] = [];
    for (const v of vs) { const x = paraNumero(v); if (ehErro(x)) return x; n.push(x); }
    const [x, a, b, A = 0, B = 1] = n;
    if (a! <= 0 || b! <= 0 || x! < A || x! > B || A === B) return E.NUM;
    return betaInc((x! - A) / (B - A), a!, b!);
  }),
  "BETA.INV": forte((vs) => {
    const n: number[] = [];
    for (const v of vs) { const x = paraNumero(v); if (ehErro(x)) return x; n.push(x); }
    const [p, a, b, A = 0, B = 1] = n;
    if (p! < 0 || p! > 1 || a! <= 0 || b! <= 0 || A >= B) return E.NUM;
    const z = inversa((x) => betaInc(Math.min(1, x), a!, b!), p!, 0, 1);
    return ehErro(z) ? z : A + z * (B - A);
  }),
  BETAINV: forte((vs) => {
    const n: number[] = [];
    for (const v of vs) { const x = paraNumero(v); if (ehErro(x)) return x; n.push(x); }
    const [p, a, b, A = 0, B = 1] = n;
    if (p! < 0 || p! > 1 || a! <= 0 || b! <= 0 || A >= B) return E.NUM;
    const z = inversa((x) => betaInc(Math.min(1, x), a!, b!), p!, 0, 1);
    return ehErro(z) ? z : A + z * (B - A);
  }),
  "CHISQ.DIST": comCumul(2, ([x, k], c) => (x! < 0 || k! < 1 ? E.NUM : c ? cdfQui(x!, Math.trunc(k!)) : x === 0 && k === 2 ? 0.5 : Math.exp((k! / 2 - 1) * Math.log(x!) - x! / 2 - lnGama(k! / 2) - (k! / 2) * Math.LN2))),
  "CHISQ.DIST.RT": nArgs(2, ([x, k]) => (x! < 0 || k! < 1 ? E.NUM : 1 - cdfQui(x!, Math.trunc(k!)))),
  CHIDIST: nArgs(2, ([x, k]) => (x! < 0 || k! < 1 ? E.NUM : 1 - cdfQui(x!, Math.trunc(k!)))),
  "CHISQ.INV": nArgs(2, ([p, k]) => (p! < 0 || p! >= 1 || k! < 1 ? E.NUM : inversa((x) => cdfQui(x, Math.trunc(k!)), p!, 0, Math.max(1, k! * 4)))),
  "CHISQ.INV.RT": nArgs(2, ([p, k]) => (p! <= 0 || p! > 1 || k! < 1 ? E.NUM : inversa((x) => cdfQui(x, Math.trunc(k!)), 1 - p!, 0, Math.max(1, k! * 4)))),
  CHIINV: nArgs(2, ([p, k]) => (p! <= 0 || p! > 1 || k! < 1 ? E.NUM : inversa((x) => cdfQui(x, Math.trunc(k!)), 1 - p!, 0, Math.max(1, k! * 4)))),
  "CHISQ.TEST": forte(([o, e]) => {
    const ob = matriz(o ?? null);
    const es = matriz(e ?? null);
    if (ob.length !== es.length || ob[0]?.length !== es[0]?.length) return E.NA;
    let x2 = 0;
    for (let i = 0; i < ob.length; i++) for (let j = 0; j < ob[0]!.length; j++) {
      const [a, b] = [ob[i]![j], es[i]![j]];
      if (!ehNum(a ?? null) || !ehNum(b ?? null)) continue;
      if (b === 0) return E.DIV0;
      x2 += ((a as number) - (b as number)) ** 2 / (b as number);
    }
    const [r, c] = [ob.length, ob[0]!.length];
    const gl = r > 1 && c > 1 ? (r - 1) * (c - 1) : r * c - 1;
    return 1 - cdfQui(x2, gl);
  }),
  "T.DIST": comCumul(2, ([t, n], c) => (n! < 1 ? E.NUM : c ? cdfT(t!, n!) : Math.exp(lnGama((n! + 1) / 2) - lnGama(n! / 2)) / Math.sqrt(n! * Math.PI) * (1 + t! * t! / n!) ** (-(n! + 1) / 2))),
  "T.DIST.2T": nArgs(2, ([t, n]) => (t! < 0 || n! < 1 ? E.NUM : 2 * (1 - cdfT(t!, n!)))),
  "T.DIST.RT": nArgs(2, ([t, n]) => (n! < 1 ? E.NUM : 1 - cdfT(t!, n!))),
  TDIST: nArgs(3, ([t, n, k]) => (t! < 0 || n! < 1 || (k !== 1 && k !== 2) ? E.NUM : Math.trunc(k!) * (1 - cdfT(t!, Math.trunc(n!))))),
  "T.INV": nArgs(2, ([p, n]) => (p! <= 0 || p! >= 1 || n! < 1 ? E.NUM : ((x) => (ehErro(x) ? x : p! < 0.5 ? -x : x))(inversa((t) => cdfT(t, n!), p! < 0.5 ? 1 - p! : p!, 0, 10)))),
  "T.INV.2T": nArgs(2, ([p, n]) => (p! <= 0 || p! > 1 || n! < 1 ? E.NUM : inversa((t) => cdfT(t, n!), 1 - p! / 2, 0, 10))),
  TINV: nArgs(2, ([p, n]) => (p! <= 0 || p! > 1 || n! < 1 ? E.NUM : inversa((t) => cdfT(t, Math.trunc(n!)), 1 - p! / 2, 0, 10))),
  "T.TEST": forte(([a, b, k, t]) => { const [c, tp] = [paraNumero(k ?? null), paraNumero(t ?? null)]; if (ehErro(c)) return c; if (ehErro(tp)) return tp; if ((c !== 1 && c !== 2) || tp < 1 || tp > 3) return E.NUM; return testeT(a, b, c, Math.trunc(tp)); }),
  TTEST: forte(([a, b, k, t]) => { const [c, tp] = [paraNumero(k ?? null), paraNumero(t ?? null)]; if (ehErro(c)) return c; if (ehErro(tp)) return tp; if ((c !== 1 && c !== 2) || tp < 1 || tp > 3) return E.NUM; return testeT(a, b, c, Math.trunc(tp)); }),
  "F.DIST": comCumul(3, ([x, a, b], c) => {
    if (x! < 0 || a! < 1 || b! < 1) return E.NUM;
    const [d1, d2] = [Math.trunc(a!), Math.trunc(b!)];
    if (c) return cdfF(x!, d1, d2);
    return Math.exp(0.5 * (d1 * Math.log(d1 * x!) + d2 * Math.log(d2) - (d1 + d2) * Math.log(d1 * x! + d2)) - Math.log(x!) - (lnGama(d1 / 2) + lnGama(d2 / 2) - lnGama((d1 + d2) / 2)));
  }),
  "F.DIST.RT": nArgs(3, ([x, a, b]) => (x! < 0 || a! < 1 || b! < 1 ? E.NUM : 1 - cdfF(x!, Math.trunc(a!), Math.trunc(b!)))),
  FDIST: nArgs(3, ([x, a, b]) => (x! < 0 || a! < 1 || b! < 1 ? E.NUM : 1 - cdfF(x!, Math.trunc(a!), Math.trunc(b!)))),
  "F.INV": nArgs(3, ([p, a, b]) => (p! < 0 || p! >= 1 || a! < 1 || b! < 1 ? E.NUM : inversa((x) => cdfF(x, Math.trunc(a!), Math.trunc(b!)), p!, 0, 10))),
  "F.INV.RT": nArgs(3, ([p, a, b]) => (p! <= 0 || p! > 1 || a! < 1 || b! < 1 ? E.NUM : inversa((x) => cdfF(x, Math.trunc(a!), Math.trunc(b!)), 1 - p!, 0, 10))),
  FINV: nArgs(3, ([p, a, b]) => (p! <= 0 || p! > 1 || a! < 1 || b! < 1 ? E.NUM : inversa((x) => cdfF(x, Math.trunc(a!), Math.trunc(b!)), 1 - p!, 0, 10))),
  "F.TEST": forte(([a, b]) => {
    const [x, y] = [nums(a), nums(b)];
    if (x.length < 2 || y.length < 2) return E.DIV0;
    const [vx, vy] = [varianciaDe(x, true) as number, varianciaDe(y, true) as number];
    if (vx === 0 || vy === 0) return E.DIV0;
    const f = vx / vy;
    const p = cdfF(f, x.length - 1, y.length - 1);
    return 2 * Math.min(p, 1 - p);
  }),
  FTEST: forte(([a, b]) => {
    const [x, y] = [nums(a), nums(b)];
    if (x.length < 2 || y.length < 2) return E.DIV0;
    const [vx, vy] = [varianciaDe(x, true) as number, varianciaDe(y, true) as number];
    if (vx === 0 || vy === 0) return E.DIV0;
    const p = cdfF(vx / vy, x.length - 1, y.length - 1);
    return 2 * Math.min(p, 1 - p);
  }),
  "Z.TEST": forte(([a, x0, sg]) => {
    const n = nums(a);
    const m = paraNumero(x0 ?? null);
    if (ehErro(m)) return m;
    if (!n.length) return E.NA;
    const s = sg === undefined || sg === null ? desvioDe(n, true) : paraNumero(sg);
    if (ehErro(s)) return s;
    if (s === 0) return E.DIV0;
    return 1 - normalPadrao((media(n) - m) / (s / Math.sqrt(n.length)));
  }),
  ZTEST: forte(([a, x0, sg]) => {
    const n = nums(a);
    const m = paraNumero(x0 ?? null);
    if (ehErro(m)) return m;
    if (!n.length) return E.NA;
    const s = sg === undefined || sg === null ? desvioDe(n, true) : paraNumero(sg);
    if (ehErro(s)) return s;
    if (s === 0) return E.DIV0;
    return 1 - normalPadrao((media(n) - m) / (s / Math.sqrt(n.length)));
  }),
  "WEIBULL.DIST": comCumul(3, ([x, a, b], c) => (x! < 0 || a! <= 0 || b! <= 0 ? E.NUM : c ? 1 - Math.exp(-((x! / b!) ** a!)) : (a! / b! ** a!) * x! ** (a! - 1) * Math.exp(-((x! / b!) ** a!)))),
  WEIBULL: comCumul(3, ([x, a, b], c) => (x! < 0 || a! <= 0 || b! <= 0 ? E.NUM : c ? 1 - Math.exp(-((x! / b!) ** a!)) : (a! / b! ** a!) * x! ** (a! - 1) * Math.exp(-((x! / b!) ** a!)))),
  "CONFIDENCE.NORM": nArgs(3, ([a, s, n]) => (a! <= 0 || a! >= 1 || s! <= 0 || n! < 1 ? E.NUM : normalInv(1 - a! / 2) * s! / Math.sqrt(Math.trunc(n!)))),
  CONFIDENCE: nArgs(3, ([a, s, n]) => (a! <= 0 || a! >= 1 || s! <= 0 || n! < 1 ? E.NUM : normalInv(1 - a! / 2) * s! / Math.sqrt(Math.trunc(n!)))),
  "CONFIDENCE.T": nArgs(3, ([a, s, n]) => {
    const k = Math.trunc(n!);
    if (a! <= 0 || a! >= 1 || s! <= 0 || k < 1) return E.NUM;
    if (k === 1) return E.DIV0;
    const t = inversa((x) => cdfT(x, k - 1), 1 - a! / 2, 0, 10);
    return ehErro(t) ? t : (t * s!) / Math.sqrt(k);
  }),
  FISHER: nArgs(1, ([x]) => (x! <= -1 || x! >= 1 ? E.NUM : 0.5 * Math.log((1 + x!) / (1 - x!)))),
  FISHERINV: nArgs(1, ([y]) => Math.tanh(y!)),
  SKEW: comNum((n) => {
    const k = n.length;
    if (k < 3) return E.DIV0;
    const s = desvioDe(n, true) as number;
    if (s === 0) return E.DIV0;
    const m = media(n);
    return (k / ((k - 1) * (k - 2))) * n.reduce((t, x) => t + ((x - m) / s) ** 3, 0);
  }, false),
  "SKEW.P": comNum((n) => {
    if (n.length < 1) return E.DIV0;
    const s = desvioDe(n, false) as number;
    if (s === 0) return E.DIV0;
    const m = media(n);
    return n.reduce((t, x) => t + ((x - m) / s) ** 3, 0) / n.length;
  }, false),
  KURT: comNum((n) => {
    const k = n.length;
    if (k < 4) return E.DIV0;
    const s = desvioDe(n, true) as number;
    if (s === 0) return E.DIV0;
    const m = media(n);
    const soma = n.reduce((t, x) => t + ((x - m) / s) ** 4, 0);
    return ((k * (k + 1)) / ((k - 1) * (k - 2) * (k - 3))) * soma - (3 * (k - 1) ** 2) / ((k - 2) * (k - 3));
  }, false),
  TRIMMEAN: forte(([a, p]) => {
    const n = nums(a).sort((x, y) => x - y);
    const f = paraNumero(p ?? null);
    if (ehErro(f)) return f;
    if (f < 0 || f >= 1 || !n.length) return E.NUM;
    const tirar = Math.floor((n.length * f) / 2);
    return media(n.slice(tirar, n.length - tirar));
  }),
  PEARSON: forte(([a, b]) => {
    const p = pares(a, b);
    if (ehErro(p)) return p;
    const [x, y] = p;
    if (x.length < 2) return E.DIV0;
    const [mx, my] = [media(x), media(y)];
    let [sxy, sxx, syy] = [0, 0, 0];
    for (let i = 0; i < x.length; i++) { sxy += (x[i]! - mx) * (y[i]! - my); sxx += (x[i]! - mx) ** 2; syy += (y[i]! - my) ** 2; }
    return sxx === 0 || syy === 0 ? E.DIV0 : sxy / Math.sqrt(sxx * syy);
  }),
  STEYX: forte(([ya, xa]) => {
    const p = pares(xa, ya);
    if (ehErro(p)) return p;
    const [x, y] = p;
    const n = x.length;
    if (n < 3) return E.DIV0;
    const [mx, my] = [media(x), media(y)];
    let [sxy, sxx, syy] = [0, 0, 0];
    for (let i = 0; i < n; i++) { sxy += (x[i]! - mx) * (y[i]! - my); sxx += (x[i]! - mx) ** 2; syy += (y[i]! - my) ** 2; }
    if (sxx === 0) return E.DIV0;
    return Math.sqrt((syy - (sxy * sxy) / sxx) / (n - 2));
  }),
  COVAR: forte(([a, b]) => {
    const p = pares(a, b);
    if (ehErro(p)) return p;
    const [x, y] = p;
    if (!x.length) return E.DIV0;
    const [mx, my] = [media(x), media(y)];
    return x.reduce((s, v, i) => s + (v - mx) * (y[i]! - my), 0) / x.length;
  }),
  "PERCENTRANK.INC": forte(([a, x, s]) => postoPercentual(a, x, s, false)),
  PERCENTRANK: forte(([a, x, s]) => postoPercentual(a, x, s, false)),
  "PERCENTRANK.EXC": forte(([a, x, s]) => postoPercentual(a, x, s, true)),
  PROB: forte(([xa, pa, li, ls]) => {
    const p = pares(xa, pa);
    if (ehErro(p)) return p;
    const [x, pr] = p;
    if (pr.some((v) => v < 0 || v > 1) || Math.abs(pr.reduce((s, v) => s + v, 0) - 1) > 1e-9) return E.NUM;
    const a = paraNumero(li ?? null);
    if (ehErro(a)) return a;
    const b = ls === undefined || ls === null ? a : paraNumero(ls);
    if (ehErro(b)) return b;
    return x.reduce((s, v, i) => s + (v >= a && v <= b ? pr[i]! : 0), 0);
  }),
  AVERAGEA: forte((vs) => { const n = valoresA(vs); return n.length ? media(n) : E.DIV0; }),
  MAXA: forte((vs) => { const n = valoresA(vs); return n.length ? Math.max(...n) : 0; }),
  MINA: forte((vs) => { const n = valoresA(vs); return n.length ? Math.min(...n) : 0; }),
  STDEVA: forte((vs) => desvioDe(valoresA(vs), true)),
  STDEVPA: forte((vs) => desvioDe(valoresA(vs), false)),
  VARA: forte((vs) => varianciaDe(valoresA(vs), true)),
  VARPA: forte((vs) => varianciaDe(valoresA(vs), false)),
  "MODE.MULT": forte((vs) => {
    const n = vs.flatMap((v) => nums(v));
    const cont = new Map<number, number>();
    for (const x of n) cont.set(x, (cont.get(x) ?? 0) + 1);
    const max = Math.max(0, ...cont.values());
    if (max < 2) return E.NA;
    return [...cont].filter(([, k]) => k === max).map(([x]) => [x]);
  }),
  FREQUENCY: forte(([d, b]) => {
    const dados = nums(d);
    const limites = nums(b);
    const ordem = limites.map((x, i) => [x, i] as const).sort((p, q) => p[0] - q[0]);
    const cont = new Array<number>(limites.length + 1).fill(0);
    for (const x of dados) {
      const k = ordem.findIndex(([l]) => x <= l);
      cont[k < 0 ? limites.length : ordem[k]![1]]!++;
    }
    return cont.map((x) => [x]);
  }),
  TREND: forte(([ya, xa, novos]) => tendencia(ya, xa, novos, false)),
  GROWTH: forte(([ya, xa, novos]) => tendencia(ya, xa, novos, true)),
};
Object.assign(FUNCOES, ESTATISTICA);

function postoPercentual(a: V | undefined, x: V | undefined, s: V | undefined, exc: boolean): V {
  const n = nums(a).sort((p, q) => p - q);
  const v = paraNumero(x ?? null);
  if (ehErro(v)) return v;
  const casas = s === undefined || s === null ? 3 : paraNumero(s);
  if (ehErro(casas)) return casas;
  if (!n.length || casas < 1 || v < n[0]! || v > n[n.length - 1]!) return E.NA;
  let pos: number;
  const i = n.findIndex((y) => y >= v);
  if (n[i] === v) pos = i;
  else pos = i - 1 + (v - n[i - 1]!) / (n[i]! - n[i - 1]!);
  const r = exc ? (pos + 1) / (n.length + 1) : n.length === 1 ? 1 : pos / (n.length - 1);
  const k = 10 ** Math.trunc(casas);
  return Math.floor(r * k + 1e-9) / k;
}
function tendencia(ya: V | undefined, xa: V | undefined, novos: V | undefined, exponencial: boolean): V {
  const y = achatar(ya ?? null).filter(ehNum);
  const x = xa === undefined || xa === null ? y.map((_, i) => i + 1) : achatar(xa).filter(ehNum);
  if (exponencial && y.some((v) => v <= 0)) return E.NUM;
  const r = retaDeAjuste(exponencial ? y.map(Math.log) : y, x);
  if (ehErro(r)) return r;
  const alvo = novos === undefined || novos === null ? (xa === undefined || xa === null ? x.map((v) => [v]) : matriz(xa)) : matriz(novos);
  return alvo.map((l) => l.map((v) => (ehNum(v) ? (exponencial ? Math.exp(r.a + r.b * v) : r.a + r.b * v) : E.VALUE)));
}


// ------------------------------------------------------------------ títulos, Bessel, regressão, conversão de unidades e o restante

/** Fração do ano entre duas datas na base de contagem do Excel (0 30/360 US, 1 real, 2 real/360, 3 real/365, 4 30/360 europeu). */
function fracAno(x: number, y: number, base: number): number | ErroF {
  const [a, b] = [Math.floor(Math.min(x, y)), Math.floor(Math.max(x, y))];
  switch (base) {
    case 0: return dias360(a, b, false) / 360;
    case 1: {
      const bis = (ano: number): boolean => (ano % 4 === 0 && ano % 100 !== 0) || ano % 400 === 0;
      const a1 = dataDeSerial(a).getUTCFullYear();
      const a2 = dataDeSerial(b).getUTCFullYear();
      if (a1 === a2) return (b - a) / (bis(a1) ? 366 : 365);
      let total = 0;
      for (let ano = a1; ano <= a2; ano++) total += bis(ano) ? 366 : 365;
      return (b - a) / (total / (a2 - a1 + 1));
    }
    case 2: return (b - a) / 360;
    case 3: return (b - a) / 365;
    case 4: return dias360(a, b, true) / 360;
    default: return E.NUM;
  }
}
const diasEntre = (a: number, b: number, base: number): number => (base === 0 ? dias360(a, b, false) : base === 4 ? dias360(a, b, true) : b - a);
/** A data `meses` depois (ou antes) de `ref`; o último dia do mês continua sendo o último. */
function andarMeses(ref: number, meses: number): number {
  const v = dataDeSerial(ref);
  const d = new Date(Date.UTC(v.getUTCFullYear(), v.getUTCMonth() + meses, 1));
  const ultimo = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + 1, 0)).getUTCDate();
  const ultimoV = new Date(Date.UTC(v.getUTCFullYear(), v.getUTCMonth() + 1, 0)).getUTCDate();
  const dia = v.getUTCDate() === ultimoV ? ultimo : Math.min(v.getUTCDate(), ultimo);
  return serialDeData(d.getUTCFullYear(), d.getUTCMonth() + 1, dia) ?? 0;
}
/** Datas de cupom: anterior e seguinte à liquidação, andando do vencimento para trás em 12/freq meses. */
function cupons(liq: number, venc: number, freq: number): { anterior: number; seguinte: number; quantos: number } | ErroF {
  if (![1, 2, 4].includes(freq) || liq >= venc) return E.NUM;
  let k = 0;
  let data = venc;
  let anterior = venc;
  while (data > liq) {
    k++;
    anterior = data;
    data = andarMeses(venc, (-k * 12) / freq);
  }
  return { anterior: data, seguinte: anterior, quantos: k };
}
const argsTitulo = (vs: V[], n: number): number[] | ErroF => {
  const x: number[] = [];
  for (let i = 0; i < vs.length; i++) {
    const v = vs[i] === null || vs[i] === undefined ? (i >= n ? 0 : null) : paraNumero(vs[i]!);
    if (v === null) return E.VALUE;
    if (ehErro(v)) return v;
    x.push(i < 2 ? Math.floor(v) : v);
  }
  return x;
};
const titulo = (n: number, f: (x: number[]) => number | ErroF): Fn => forte((vs) => {
  const x = argsTitulo(vs, n);
  if (ehErro(x)) return x;
  const base = Math.trunc(x[n] ?? 0);
  if (base < 0 || base > 4) return E.NUM;
  const r = f(x);
  return typeof r === "number" && !Number.isFinite(r) ? E.NUM : r;
});
function precoTitulo(liq: number, venc: number, taxa: number, rend: number, resgate: number, freq: number, base: number): number | ErroF {
  const c = cupons(liq, venc, freq);
  if (ehErro(c)) return c;
  const E2 = base === 1 ? c.seguinte - c.anterior : base === 3 ? 365 / freq : 360 / freq;
  const A = diasEntre(c.anterior, liq, base);
  const DSC = base === 0 || base === 4 ? E2 - A : c.seguinte - liq;
  const N = c.quantos;
  const cupom = (100 * taxa) / freq;
  if (N === 1) return (resgate + cupom) / (1 + (DSC / E2) * (rend / freq)) - (A / E2) * cupom;
  let s = resgate / (1 + rend / freq) ** (N - 1 + DSC / E2);
  for (let k = 1; k <= N; k++) s += cupom / (1 + rend / freq) ** (k - 1 + DSC / E2);
  return s - (A / E2) * cupom;
}
function duracao(liq: number, venc: number, taxa: number, rend: number, freq: number, base: number): number | ErroF {
  const c = cupons(liq, venc, freq);
  if (ehErro(c)) return c;
  const E2 = base === 1 ? c.seguinte - c.anterior : base === 3 ? 365 / freq : 360 / freq;
  const DSC = base === 0 || base === 4 ? E2 - diasEntre(c.anterior, liq, base) : c.seguinte - liq;
  const N = c.quantos;
  const cupom = (100 * taxa) / freq;
  let num = 0;
  let den = 0;
  for (let k = 1; k <= N; k++) {
    const t = k - 1 + DSC / E2;
    const fluxo = cupom + (k === N ? 100 : 0);
    const pv = fluxo / (1 + rend / freq) ** t;
    num += t * pv;
    den += pv;
  }
  return num / den / freq;
}

// ---- títulos com o primeiro ou o último período de tamanho diferente
interface PrimeiroIrregular {
  liq: number;
  venc: number;
  emissao: number;
  cupom1: number;
  taxa: number;
  resgate: number;
  freq: number;
  base: number;
}
/** Preço de um título com o 1º período irregular, em função do rendimento. */
function precoPrimeiroIrregular({ liq, venc, emissao, cupom1, taxa, resgate, freq, base }: PrimeiroIrregular): ((rend: number) => number) | ErroF {
  if (!(emissao < liq && liq < cupom1 && cupom1 < venc)) return E.NUM;
  const resto = cupons(cupom1, venc, freq);
  if (ehErro(resto)) return resto;
  let [primeiroCupom, corrido, inteiros, fracao] = [0, 0, 0, 0];
  // períodos normais de cupom, do 1º pagamento para trás até a emissão
  for (let i = 0, fim = cupom1; fim > emissao; i++) {
    const ini = andarMeses(cupom1, (-(i + 1) * 12) / freq);
    const n = base === 1 ? fim - ini : (base === 3 ? 365 : 360) / freq;
    const dias = (x: number, y: number): number => (y > x ? diasEntre(x, y, base) / n : 0);
    const de = Math.max(ini, emissao);
    // nas bases 2 e 3, o Excel conta como 1 os períodos inteiros depois do que tem a emissão
    primeiroCupom += ini > emissao && (base === 2 || base === 3) ? 1 : dias(de, fim);
    corrido += dias(de, Math.min(liq, fim));
    if (liq < ini) inteiros++;
    else if (liq < fim) fracao = dias(liq, fim);
    fim = ini;
  }
  const cupom = (100 * taxa) / freq;
  return (rend) => {
    const f = 1 + rend / freq;
    const t = inteiros + fracao;
    let s = resgate / f ** (resto.quantos + t) + (cupom * primeiroCupom) / f ** t - cupom * corrido;
    for (let k = 1; k <= resto.quantos; k++) s += cupom / f ** (k + t);
    return s;
  };
}
/** Título com o último período irregular: juros até o vencimento, juros corridos e tempo que falta, em períodos de cupom. */
function ultimoIrregular(liq: number, venc: number, juros: number, freq: number, base: number): { ate: number; corrido: number; falta: number } | ErroF {
  if (!(juros < liq && liq < venc) || ![1, 2, 4].includes(freq)) return E.NUM;
  let [ate, corrido, falta] = [0, 0, 0];
  for (let i = 0, ini = juros; ini < venc; i++) {
    const fim = andarMeses(juros, ((i + 1) * 12) / freq);
    if (fim <= ini) return E.NUM; // passou da última data que existe
    const n = base === 0 || base === 4 ? 360 / freq : fim - ini;
    const parte = (a: number, b: number): number => (a >= b ? 0 : diasEntre(a, b, base) / n);
    ate += parte(ini, Math.min(venc, fim));
    corrido += parte(ini, Math.min(liq, fim));
    falta += parte(Math.max(liq, ini), Math.min(venc, fim));
    ini = fim;
  }
  return { ate, corrido, falta };
}
const primeiroIrregular = ([liq, venc, emissao, cupom1, taxa, , resgate, freq, base = 0]: number[]): ((rend: number) => number) | ErroF =>
  taxa! < 0 || resgate! <= 0 ? E.NUM : precoPrimeiroIrregular({ liq: liq!, venc: venc!, emissao: Math.floor(emissao!), cupom1: Math.floor(cupom1!), taxa: taxa!, resgate: resgate!, freq: Math.trunc(freq!), base: Math.trunc(base) });

// ---- PREVISÃO.ETS e companhia
/** Lê valores, linha do tempo e as opções do fim; `estacao` undefined = descobrir. */
function lerEts(valores: V | undefined, tempo: V | undefined, sazonal: V | undefined, completar: V | undefined, agregar: V | undefined): { y: number[]; serie: NonNullable<ReturnType<typeof montarSerie>>; estacao: number | undefined } | ErroF {
  const opcao = (v: V | undefined, padrao: number, max: number): number | ErroF => {
    const x = v === undefined || v === null ? padrao : paraNumero(v);
    return ehErro(x) ? x : x < 0 || Math.trunc(x) > max ? E.NUM : Math.trunc(x);
  };
  const s = opcao(sazonal, 1, 8760);
  if (ehErro(s)) return s;
  const comp = opcao(completar, 1, 1);
  if (ehErro(comp)) return comp;
  const agr = opcao(agregar, 1, 7);
  if (ehErro(agr)) return agr;
  const [vs, ts] = [achatar(valores ?? null), achatar(tempo ?? null)];
  if (vs.length !== ts.length) return E.NA;
  const [y, t]: [number[], number[]] = [[], []];
  for (let i = 0; i < vs.length; i++) {
    const [v, x] = [vs[i]!, ts[i]!];
    if (ehErro(v)) return v;
    if (ehErro(x)) return x;
    if (v === null) continue; // sem valor: conta como ponto que falta
    if (!ehNum(v) || !ehNum(x)) return E.VALUE;
    y.push(v);
    t.push(x);
  }
  const serie = montarSerie(y, t, comp === 1, agr);
  return serie ? { y: serie.y, serie, estacao: s === 1 ? undefined : s } : E.NUM;
}
/** O modelo e a quantos passos do último ponto está a data pedida. */
function etsNaData(alvo: V | undefined, d: ReturnType<typeof lerEts>): { modelo: NonNullable<ReturnType<typeof modelar>>; n: number; h: number } | ErroF {
  if (ehErro(d)) return d;
  const x = paraNumero(alvo ?? null);
  if (ehErro(x)) return x;
  const h = d.serie.eixo.posicao(x) - (d.y.length - 1);
  if (!Number.isFinite(h) || h < -1e-9 || h > 100_000) return E.NUM;
  const modelo = modelar(d.y, d.estacao);
  return modelo ? { modelo, n: d.y.length, h: Math.max(0, Math.abs(h - Math.round(h)) < 1e-9 ? Math.round(h) : h) } : E.NUM;
}

/** As consultas às tabelas dinâmicas de uma passada do cálculo: cada passada tem o seu `valorDe`, então a próxima relê tudo. */
const CONSULTAS = new WeakMap<Contexto["valorDe"], Map<number, ConsultaDinamica | null>>();

// ---- Bessel (ordem inteira)
function besselJ(x: number, n: number): number {
  let s = 0;
  for (let k = 0; k < 60; k++) {
    const t = ((-1) ** k * (x / 2) ** (2 * k + n)) / Math.exp(lnGama(k + 1) + lnGama(k + n + 1));
    s += t;
    if (Math.abs(t) < 1e-17 * Math.abs(s) && k > 5) break;
  }
  return s;
}
function besselI(x: number, n: number): number {
  let s = 0;
  for (let k = 0; k < 200; k++) {
    const t = (x / 2) ** (2 * k + n) / Math.exp(lnGama(k + 1) + lnGama(k + n + 1));
    s += t;
    if (t < 1e-17 * s && k > 5) break;
  }
  return s;
}
/** Y e K por integral numérica (Simpson), boas a 1e-9 para x moderado. */
function besselY(x: number, n: number): number {
  const passos = 2000;
  const h = Math.PI / passos;
  let s1 = 0;
  for (let i = 0; i <= passos; i++) {
    const t = i * h;
    const f = Math.sin(x * Math.sin(t) - n * t);
    s1 += (i === 0 || i === passos ? 1 : i % 2 ? 4 : 2) * f;
  }
  s1 *= h / 3 / Math.PI;
  const lim = 20 + 40 / Math.max(x, 0.1);
  const H = lim / passos;
  let s2 = 0;
  for (let i = 0; i <= passos; i++) {
    const t = i * H;
    const f = (Math.exp(n * t) + (-1) ** n * Math.exp(-n * t)) * Math.exp(-x * Math.sinh(t));
    s2 += (i === 0 || i === passos ? 1 : i % 2 ? 4 : 2) * f;
  }
  s2 *= H / 3 / Math.PI;
  return s1 - s2;
}
function besselK(x: number, n: number): number {
  const passos = 4000;
  const lim = Math.max(10, Math.log(1e17 / x) + 5);
  const H = Math.min(lim, 30) / passos;
  let s = 0;
  for (let i = 0; i <= passos; i++) {
    const t = i * H;
    const f = Math.exp(-x * Math.cosh(t)) * Math.cosh(n * t);
    s += (i === 0 || i === passos ? 1 : i % 2 ? 4 : 2) * f;
  }
  return (s * H) / 3;
}

// ---- CONVERTER: unidades mais usadas (fator para a unidade base de cada grupo)
const UNIDADES: Record<string, [string, number]> = {
  g: ["massa", 1], kg: ["massa", 1000], mg: ["massa", 1e-3], lbm: ["massa", 453.59237], ozm: ["massa", 28.349523125], ton: ["massa", 907184.74], stone: ["massa", 6350.29318],
  m: ["dist", 1], km: ["dist", 1000], cm: ["dist", 0.01], mm: ["dist", 0.001], mi: ["dist", 1609.344], Nmi: ["dist", 1852], in: ["dist", 0.0254], ft: ["dist", 0.3048], yd: ["dist", 0.9144], ang: ["dist", 1e-10], ly: ["dist", 9460730472580800],
  yr: ["tempo", 31557600], day: ["tempo", 86400], d: ["tempo", 86400], hr: ["tempo", 3600], mn: ["tempo", 60], min: ["tempo", 60], sec: ["tempo", 1], s: ["tempo", 1],
  Pa: ["pressao", 1], atm: ["pressao", 101325], mmHg: ["pressao", 133.322], psi: ["pressao", 6894.757], Torr: ["pressao", 133.322368421],
  N: ["forca", 1], dyn: ["forca", 1e-5], lbf: ["forca", 4.4482216152605],
  J: ["energia", 1], e: ["energia", 1e-7], cal: ["energia", 4.1868], eV: ["energia", 1.602176487e-19], HPh: ["energia", 2684519.537696], Wh: ["energia", 3600], BTU: ["energia", 1055.05585262],
  W: ["potencia", 1], HP: ["potencia", 745.69987158227], PS: ["potencia", 735.49875],
  l: ["volume", 0.001], L: ["volume", 0.001], ml: ["volume", 1e-6], tsp: ["volume", 4.92892159375e-6], tbs: ["volume", 1.478676478125e-5], oz: ["volume", 2.95735295625e-5], cup: ["volume", 2.365882365e-4], pt: ["volume", 4.73176473e-4], qt: ["volume", 9.46352946e-4], gal: ["volume", 3.785411784e-3], m3: ["volume", 1],
  m2: ["area", 1], ha: ["area", 10000], km2: ["area", 1e6], ft2: ["area", 0.09290304], in2: ["area", 0.00064516], ar: ["area", 100], uk_acre: ["area", 4046.8564224], us_acre: ["area", 4046.87261],
  "m/s": ["vel", 1], "m/h": ["vel", 1 / 3600], "km/h": ["vel", 1 / 3.6], mph: ["vel", 0.44704], kn: ["vel", 0.514444444],
  bit: ["info", 1], byte: ["info", 8],
};

const MAIS_AINDA: Record<string, Fn> = {
  BESSELJ: dois((x, n) => (n < 0 ? E.NUM : besselJ(x, Math.trunc(n)))),
  BESSELI: dois((x, n) => (n < 0 ? E.NUM : besselI(x, Math.trunc(n)))),
  BESSELY: dois((x, n) => (n < 0 || x <= 0 ? E.NUM : besselY(x, Math.trunc(n)))),
  BESSELK: dois((x, n) => (n < 0 || x <= 0 ? E.NUM : besselK(x, Math.trunc(n)))),
  CONVERT: forte(([v, de, para]) => {
    const x = paraNumero(v ?? null);
    if (ehErro(x)) return x;
    const [a, b] = [String(primeiro(de ?? null) ?? ""), String(primeiro(para ?? null) ?? "")];
    const temp = (u: string): ((k: number) => number) | null => (u === "C" || u === "cel" ? (k) => k + 273.15 : u === "F" || u === "fah" ? (k) => ((k - 32) * 5) / 9 + 273.15 : u === "K" || u === "kel" ? (k) => k : null);
    const tempDe = (u: string): ((k: number) => number) | null => (u === "C" || u === "cel" ? (k) => k - 273.15 : u === "F" || u === "fah" ? (k) => ((k - 273.15) * 9) / 5 + 32 : u === "K" || u === "kel" ? (k) => k : null);
    const [ta, tb] = [temp(a), tempDe(b)];
    if (ta && tb) return tb(ta(x));
    const [ua, ub] = [UNIDADES[a], UNIDADES[b]];
    if (!ua || !ub || ua[0] !== ub[0]) return E.NA;
    return (x * ua[1]) / ub[1];
  }),
  ACCRINTM: titulo(4, ([emissao, venc, taxa, par, base = 0]) => (taxa! <= 0 || par! <= 0 || emissao! >= venc! ? E.NUM : ((f) => (ehErro(f) ? f : par! * taxa! * f))(fracAno(emissao!, venc!, Math.trunc(base))))),
  ACCRINT: forte((vs) => {
    const x = argsTitulo(vs.slice(0, 7), 7);
    if (ehErro(x)) return x;
    const [emissao, , liq, taxa, par, freq, base = 0] = x;
    if (taxa! <= 0 || par! <= 0 || emissao! >= liq! || ![1, 2, 4].includes(freq!)) return E.NUM;
    const f = fracAno(emissao!, liq!, Math.trunc(base));
    return ehErro(f) ? f : par! * taxa! * f;
  }),
  DISC: titulo(4, ([liq, venc, preco, resgate, base = 0]) => (preco! <= 0 || resgate! <= 0 || liq! >= venc! ? E.NUM : ((f) => (ehErro(f) ? f : ((resgate! - preco!) / resgate!) / f))(fracAno(liq!, venc!, Math.trunc(base))))),
  INTRATE: titulo(4, ([liq, venc, inv, resgate, base = 0]) => (inv! <= 0 || resgate! <= 0 || liq! >= venc! ? E.NUM : ((f) => (ehErro(f) ? f : ((resgate! - inv!) / inv!) / f))(fracAno(liq!, venc!, Math.trunc(base))))),
  RECEIVED: titulo(4, ([liq, venc, inv, desc, base = 0]) => (inv! <= 0 || desc! <= 0 || liq! >= venc! ? E.NUM : ((f) => (ehErro(f) ? f : inv! / (1 - desc! * f)))(fracAno(liq!, venc!, Math.trunc(base))))),
  PRICEDISC: titulo(4, ([liq, venc, desc, resgate, base = 0]) => (desc! <= 0 || resgate! <= 0 || liq! >= venc! ? E.NUM : ((f) => (ehErro(f) ? f : resgate! * (1 - desc! * f)))(fracAno(liq!, venc!, Math.trunc(base))))),
  YIELDDISC: titulo(4, ([liq, venc, preco, resgate, base = 0]) => (preco! <= 0 || resgate! <= 0 || liq! >= venc! ? E.NUM : ((f) => (ehErro(f) ? f : ((resgate! - preco!) / preco!) / f))(fracAno(liq!, venc!, Math.trunc(base))))),
  PRICEMAT: titulo(5, ([liq, venc, emissao, taxa, rend, base = 0]) => {
    if (taxa! < 0 || rend! < 0 || liq! >= venc!) return E.NUM;
    const b = Math.trunc(base);
    const [dim, dsm, a] = [fracAno(emissao!, venc!, b), fracAno(liq!, venc!, b), fracAno(emissao!, liq!, b)];
    if (ehErro(dim)) return dim;
    if (ehErro(dsm)) return dsm;
    if (ehErro(a)) return a;
    return (100 + dim * taxa! * 100) / (1 + dsm * rend!) - a * taxa! * 100;
  }),
  YIELDMAT: titulo(5, ([liq, venc, emissao, taxa, preco, base = 0]) => {
    if (taxa! < 0 || preco! <= 0 || liq! >= venc!) return E.NUM;
    const b = Math.trunc(base);
    const [dim, dsm, a] = [fracAno(emissao!, venc!, b), fracAno(liq!, venc!, b), fracAno(emissao!, liq!, b)];
    if (ehErro(dim)) return dim;
    if (ehErro(dsm)) return dsm;
    if (ehErro(a)) return a;
    return ((1 + dim * taxa!) - (preco! / 100 + a * taxa!)) / ((preco! / 100 + a * taxa!) * dsm);
  }),
  COUPNUM: titulo(3, ([liq, venc, freq]) => ((c) => (ehErro(c) ? c : c.quantos))(cupons(liq!, venc!, Math.trunc(freq!)))),
  COUPPCD: titulo(3, ([liq, venc, freq]) => ((c) => (ehErro(c) ? c : c.anterior))(cupons(liq!, venc!, Math.trunc(freq!)))),
  COUPNCD: titulo(3, ([liq, venc, freq]) => ((c) => (ehErro(c) ? c : c.seguinte))(cupons(liq!, venc!, Math.trunc(freq!)))),
  COUPDAYBS: titulo(3, ([liq, venc, freq, base = 0]) => ((c) => (ehErro(c) ? c : diasEntre(c.anterior, liq!, Math.trunc(base))))(cupons(liq!, venc!, Math.trunc(freq!)))),
  COUPDAYS: titulo(3, ([liq, venc, freq, base = 0]) => ((c) => (ehErro(c) ? c : Math.trunc(base) === 1 ? c.seguinte - c.anterior : (Math.trunc(base) === 3 ? 365 : 360) / Math.trunc(freq!)))(cupons(liq!, venc!, Math.trunc(freq!)))),
  COUPDAYSNC: titulo(3, ([liq, venc, freq, base = 0]) => ((c) => {
    if (ehErro(c)) return c;
    const b = Math.trunc(base);
    if (b === 0 || b === 4) return 360 / Math.trunc(freq!) - diasEntre(c.anterior, liq!, b);
    return c.seguinte - liq!;
  })(cupons(liq!, venc!, Math.trunc(freq!)))),
  PRICE: titulo(6, ([liq, venc, taxa, rend, resgate, freq, base = 0]) => (taxa! < 0 || rend! < 0 || resgate! <= 0 ? E.NUM : precoTitulo(liq!, venc!, taxa!, rend!, resgate!, Math.trunc(freq!), Math.trunc(base)))),
  YIELD: titulo(6, ([liq, venc, taxa, preco, resgate, freq, base = 0]) => {
    if (taxa! < 0 || preco! <= 0 || resgate! <= 0) return E.NUM;
    let [lo, hi] = [-0.99, 10];
    const f = (r: number): number => { const p = precoTitulo(liq!, venc!, taxa!, r, resgate!, Math.trunc(freq!), Math.trunc(base)); return ehErro(p) ? NaN : p - preco!; };
    if (Number.isNaN(f(0))) return E.NUM;
    for (let i = 0; i < 200; i++) { const m = (lo + hi) / 2; if (f(m) > 0) lo = m; else hi = m; }
    return (lo + hi) / 2;
  }),
  ODDFPRICE: titulo(8, (x) => {
    const f = primeiroIrregular(x);
    return ehErro(f) ? f : x[5]! < 0 ? E.NUM : f(x[5]!);
  }),
  ODDFYIELD: titulo(8, (x) => {
    const f = primeiroIrregular(x);
    if (ehErro(f)) return f;
    const preco = x[5]!;
    // o preço só cai quando o rendimento sobe
    let [lo, hi] = [-0.99, 1];
    while (hi < 1e6 && f(hi) > preco) hi *= 10;
    if (preco <= 0 || f(hi) > preco || f(lo) < preco) return E.NUM;
    for (let i = 0; i < 200; i++) {
      const m = (lo + hi) / 2;
      if (f(m) > preco) lo = m;
      else hi = m;
    }
    return (lo + hi) / 2;
  }),
  ODDLPRICE: titulo(7, ([liq, venc, juros, taxa, rend, resgate, freq, base = 0]) => {
    if (taxa! < 0 || rend! < 0 || resgate! <= 0) return E.NUM;
    const u = ultimoIrregular(liq!, venc!, Math.floor(juros!), Math.trunc(freq!), Math.trunc(base));
    if (ehErro(u)) return u;
    const cupom = (100 * taxa!) / Math.trunc(freq!);
    return (resgate! + u.ate * cupom) / (1 + (u.falta * rend!) / Math.trunc(freq!)) - u.corrido * cupom;
  }),
  ODDLYIELD: titulo(7, ([liq, venc, juros, taxa, preco, resgate, freq, base = 0]) => {
    if (taxa! < 0 || preco! <= 0 || resgate! <= 0) return E.NUM;
    const u = ultimoIrregular(liq!, venc!, Math.floor(juros!), Math.trunc(freq!), Math.trunc(base));
    if (ehErro(u)) return u;
    const cupom = (100 * taxa!) / Math.trunc(freq!);
    const pago = preco! + u.corrido * cupom;
    return (((resgate! + u.ate * cupom - pago) / pago) * Math.trunc(freq!)) / u.falta;
  }),
  /** PREVISÃO.ETS(data; valores; linha do tempo; [sazonalidade]; [completar]; [agregar]) */
  "FORECAST.ETS": forte(([alvo, valores, tempo, sazonal, completar, agregar]) => {
    const r = etsNaData(alvo, lerEts(valores, tempo, sazonal, completar, agregar));
    return ehErro(r) ? r : preverEm(r.modelo, r.n, r.h);
  }),
  "FORECAST.ETS.CONFINT": forte(([alvo, valores, tempo, confianca, sazonal, completar, agregar]) => {
    const k = confianca === undefined || confianca === null ? 0.95 : paraNumero(confianca);
    if (ehErro(k)) return k;
    if (k <= 0 || k >= 1) return E.NUM;
    const r = etsNaData(alvo, lerEts(valores, tempo, sazonal, completar, agregar));
    return ehErro(r) ? r : margemEm(r.modelo, r.h, k);
  }),
  "FORECAST.ETS.SEASONALITY": forte(([valores, tempo, completar, agregar]) => {
    const d = lerEts(valores, tempo, undefined, completar, agregar);
    if (ehErro(d)) return d;
    const m = modelar(d.y)?.m ?? 1;
    return m > 1 ? m : 0;
  }),
  "FORECAST.ETS.STAT": forte(([valores, tempo, tipo, sazonal, completar, agregar]) => {
    const k = paraNumero(tipo ?? null);
    if (ehErro(k)) return k;
    const i = Math.trunc(k);
    if (i < 1 || i > 8) return E.NUM;
    const d = lerEts(valores, tempo, sazonal, completar, agregar);
    if (ehErro(d)) return d;
    if (i === 8) return d.serie.eixo.passo;
    const m = modelar(d.y, d.estacao);
    return m ? medidas(m, d.y)[i - 1]! : E.NUM;
  }),
  /** INFODADOSTABELADINÂMICA(valor; célula da tabela dinâmica; [campo; item]…) */
  GETPIVOTDATA: (a, c) => {
    if (a.length < 2 || a.length % 2) return E.VALUE;
    const alvo = semNome(a[1], c);
    if (alvo?.t !== "ref" && alvo?.t !== "range") return E.REF;
    const i = abaIndice(c, alvo.aba);
    const aba = c.p.abas[i];
    if (!aba?.dinamica) return E.REF;
    const args = a.map((x, k) => (k === 1 ? null : primeiro(avaliar(x, c))));
    const erro = args.find(ehErro);
    if (erro) return erro;
    let feitas = CONSULTAS.get(c.valorDe);
    if (!feitas) CONSULTAS.set(c.valorDe, (feitas = new Map()));
    let q = feitas.get(i);
    if (q === undefined) feitas.set(i, (q = consultarDinamica(c.p, aba, c.regiao)));
    const pares: Array<[string, Escalar]> = [];
    for (let k = 2; k < args.length; k += 2) pares.push([String(args[k] ?? ""), args[k + 1]!]);
    const v = q?.achar(String(args[0] ?? ""), pares);
    return v === undefined ? E.REF : v === "#DIV/0!" ? E.DIV0 : (v ?? 0);
  },
  DURATION: titulo(5, ([liq, venc, taxa, rend, freq, base = 0]) => (taxa! < 0 || rend! < 0 ? E.NUM : duracao(liq!, venc!, taxa!, rend!, Math.trunc(freq!), Math.trunc(base)))),
  MDURATION: titulo(5, ([liq, venc, taxa, rend, freq, base = 0]) => (taxa! < 0 || rend! < 0 ? E.NUM : ((d) => (ehErro(d) ? d : d / (1 + rend! / Math.trunc(freq!))))(duracao(liq!, venc!, taxa!, rend!, Math.trunc(freq!), Math.trunc(base))))),
  AMORLINC: forte((vs) => amortizacaoFrancesa(vs, false)),
  AMORDEGRC: forte((vs) => amortizacaoFrancesa(vs, true)),
  BAHTTEXT: forte(([v]) => {
    const x = paraNumero(v ?? null);
    return ehErro(x) ? x : bahtTexto(x);
  }),
  LINEST: forte(([ya, xa]) => {
    const y = achatar(ya ?? null).filter(ehNum);
    const x = xa === undefined || xa === null ? y.map((_, i) => i + 1) : achatar(xa).filter(ehNum);
    const r = retaDeAjuste(y, x);
    return ehErro(r) ? r : [[r.b, r.a]];
  }),
  LOGEST: forte(([ya, xa]) => {
    const y = achatar(ya ?? null).filter(ehNum);
    if (y.some((v) => v <= 0)) return E.NUM;
    const x = xa === undefined || xa === null ? y.map((_, i) => i + 1) : achatar(xa).filter(ehNum);
    const r = retaDeAjuste(y.map(Math.log), x);
    return ehErro(r) ? r : [[Math.exp(r.b), Math.exp(r.a)]];
  }),
  AGGREGATE: (a, c) => {
    const cod = paraNumero(primeiro(avaliar(a[0] ?? { t: "vazio" }, c)));
    const op = paraNumero(primeiro(avaliar(a[1] ?? { t: "vazio" }, c)));
    if (ehErro(cod)) return cod;
    if (ehErro(op)) return op;
    const nomes = ["AVERAGE", "COUNT", "COUNTA", "MAX", "MIN", "PRODUCT", "STDEV.S", "STDEV.P", "SUM", "VAR.S", "VAR.P", "MEDIAN", "MODE.SNGL", "LARGE", "SMALL", "PERCENTILE.INC", "QUARTILE.INC", "PERCENTILE.EXC", "QUARTILE.EXC"];
    const nome = nomes[Math.trunc(cod) - 1];
    if (!nome) return E.VALUE;
    const ignoraErros = [2, 3, 6, 7].includes(Math.trunc(op));
    const ignoraOcultas = [1, 3, 5, 7].includes(Math.trunc(op));
    const limpo = (n: Nodo): Nodo => {
      const sem = semSubtotais(n, c, ignoraOcultas);
      if (!ignoraErros || sem.t !== "valor") return sem;
      const v = sem.v;
      return { t: "valor", v: ehMatriz(v) ? v.map((l) => l.map((x) => (ehErro(x) ? null : x))) : ehErro(v) ? null : v };
    };
    const args = Math.trunc(cod) >= 14 ? [limpo(a[2] ?? { t: "vazio" }), ...a.slice(3)] : a.slice(2).map(limpo);
    return FUNCOES[nome]!(args, c);
  },
  CHITEST: (a, c) => FUNCOES["CHISQ.TEST"]!(a, c),
  ASC: texto1((t) => t.replace(/[！-～]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xfee0)).replace(/　/g, " ")),
  DBCS: texto1((t) => t.replace(/[!-~]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) + 0xfee0)).replace(/ /g, "　")),
  JIS: texto1((t) => t.replace(/[!-~]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) + 0xfee0)).replace(/ /g, "　")),
  PHONETIC: texto1((t) => t),
  FINDB: (a, c) => FUNCOES["FIND"]!(a, c),
  SEARCHB: (a, c) => FUNCOES["SEARCH"]!(a, c),
  REPLACEB: (a, c) => FUNCOES["REPLACE"]!(a, c),
  INFO: forte(([t], c) => {
    const k = String(primeiro(t ?? null) ?? "").toLowerCase();
    return k === "numfile" ? c.p.abas.length : k === "recalc" ? "Automatic" : k === "release" ? "16.0" : k === "system" ? "pcdos" : k === "osversion" ? "U2 Sheet" : k === "origin" ? "$A:$A$1" : k === "directory" ? "" : E.VALUE;
  }),
  CELL: (a, c) => {
    const tipo = String(primeiro(avaliar(a[0] ?? { t: "vazio" }, c)) ?? "").toLowerCase();
    const n = a[1];
    const p = n && (n.t === "ref" || n.t === "range") ? (n.t === "ref" ? n.p : n.a) : { l: c.l ?? 0, c: c.c ?? 0 };
    const i = n && (n.t === "ref" || n.t === "range") ? abaIndice(c, n.aba) : c.aba;
    if (i < 0) return E.REF;
    const aba = c.p.abas[i]!;
    const cel = aba.celulas.get(chave(p.l, p.c));
    switch (tipo) {
      case "address": return `$${indiceParaColuna(p.c)}$${p.l + 1}`;
      case "row": return p.l + 1;
      case "col": return p.c + 1;
      case "contents": return c.valorDe(i, p.l, p.c);
      case "type": return !cel || cel.valor === null ? "b" : typeof cel.valor === "string" ? "l" : "v";
      case "filename": return "";
      case "sheetname": return aba.nome;
      case "format": return c.p.estilos[cel?.estilo ?? 0]?.formato ?? "General";
      case "width": return Math.round(((aba.largurasColunas.get(p.c) ?? aba.larguraPadrao) - 5) / 7);
      case "protect": return 1;
      default: return E.VALUE;
    }
  },
  TRIMRANGE: forte(([x]) => {
    const m = matriz(x ?? null);
    const vazia = (v: Escalar | undefined): boolean => v === null || v === "" || v === undefined;
    let [l1, l2] = [0, m.length - 1];
    while (l1 <= l2 && m[l1]!.every(vazia)) l1++;
    while (l2 >= l1 && m[l2]!.every(vazia)) l2--;
    if (l1 > l2) return E.CALC;
    const cols = m[0]?.length ?? 0;
    let [c1, c2] = [0, cols - 1];
    while (c1 <= c2 && m.slice(l1, l2 + 1).every((l) => vazia(l[c1]))) c1++;
    while (c2 >= c1 && m.slice(l1, l2 + 1).every((l) => vazia(l[c2]))) c2--;
    return m.slice(l1, l2 + 1).map((l) => l.slice(c1, c2 + 1));
  }),
  PERCENTOF: forte(([a, b]) => {
    const [x, y] = [nums(a).reduce((s, v) => s + v, 0), nums(b).reduce((s, v) => s + v, 0)];
    return y === 0 ? E.DIV0 : x / y;
  }),
  EUROCONVERT: forte(([v, de, para]) => {
    const taxas: Record<string, number> = { EUR: 1, BEF: 40.3399, LUF: 40.3399, DEM: 1.95583, ESP: 166.386, FRF: 6.55957, IEP: 0.787564, ITL: 1936.27, NLG: 2.20371, ATS: 13.7603, PTE: 200.482, FIM: 5.94573, GRD: 340.75, SIT: 239.64, MTL: 0.4293, CYP: 0.585274, SKK: 30.126, EEK: 15.6466, LVL: 0.702804, LTL: 3.4528 };
    const x = paraNumero(v ?? null);
    if (ehErro(x)) return x;
    const [a, b] = [taxas[String(primeiro(de ?? null) ?? "").toUpperCase()], taxas[String(primeiro(para ?? null) ?? "").toUpperCase()]];
    if (!a || !b) return E.VALUE;
    return (x / a) * b;
  }),
  "ECMA.CEILING": forte(([x, s]) => arredondarMultiplo(x, s === undefined ? null : [[Math.abs(Number(primeiro(s) ?? 1))]], undefined, "cimaPreciso")),
  USDOLLAR: (a, c) => FUNCOES["DOLLAR"]!(a, c),
  FILTERXML: forte(([x, caminho]) => {
    const xml = String(primeiro(x ?? null) ?? "");
    const q = String(primeiro(caminho ?? null) ?? "");
    const m = /^\/\/?([\w:-]+)(?:\/@([\w:-]+))?$/.exec(q);
    if (!m) return E.VALUE;
    const [, tag, at] = m;
    const out: Escalar[] = [];
    const re = new RegExp(`<${tag}(\\s[^>]*)?(?:/>|>([\\s\\S]*?)</${tag}>)`, "g");
    for (const e of xml.matchAll(re)) {
      if (at) { const v = new RegExp(`${at}="([^"]*)"`).exec(e[1] ?? ""); if (v) out.push(v[1]!); }
      else out.push((e[2] ?? "").replace(/<[^>]+>/g, ""));
    }
    if (!out.length) return E.VALUE;
    const num = out.map((v) => (typeof v === "string" && v.trim() !== "" && Number.isFinite(Number(v)) ? Number(v) : v));
    return num.length === 1 ? num[0]! : num.map((v) => [v]);
  }),
};
Object.assign(FUNCOES, MAIS_AINDA);

/** AMORLINC (linear) e AMORDEGRC (degressiva), a amortização francesa, como o Excel e o LibreOffice calculam. */
function amortizacaoFrancesa(vs: V[], degressiva: boolean): V {
  const x: number[] = [];
  for (let i = 0; i < 7; i++) {
    const v = vs[i] === undefined || vs[i] === null ? (i === 6 ? 0 : null) : paraNumero(vs[i]!);
    if (v === null) return E.VALUE;
    if (ehErro(v)) return v;
    x.push(v);
  }
  const [custo, compra, primeiroPer, residual, perBruto, taxaBruta, base] = x as [number, number, number, number, number, number, number];
  const per = Math.trunc(perBruto);
  if (custo < 0 || residual < 0 || residual > custo || per < 0 || taxaBruta <= 0 || compra > primeiroPer || base === 2 || base < 0 || base > 4) return E.NUM;
  const f0 = fracAno(compra, primeiroPer, Math.trunc(base));
  if (ehErro(f0)) return f0;
  if (!degressiva) {
    const umPer = custo * taxaBruta;
    const delta = custo - residual;
    const primeira = f0 * taxaBruta * custo;
    const cheios = Math.trunc((custo - residual - primeira) / umPer);
    if (per === 0) return primeira;
    if (per <= cheios) return umPer;
    if (per === cheios + 1) return delta - umPer * cheios - primeira;
    return 0;
  }
  const vida = 1 / taxaBruta;
  const coef = vida < 3 ? 1 : vida < 5 ? 1.5 : vida <= 6 ? 2 : 2.5;
  const taxa = taxaBruta * coef;
  let dep = Math.round(f0 * taxa * custo);
  let valor = custo - dep;
  let resto = valor - residual;
  for (let n = 0; n < per; n++) {
    dep = Math.round(taxa * valor);
    resto -= dep;
    if (resto < 0) return per - n <= 1 ? Math.round(valor * 0.5) : 0;
    valor -= dep;
  }
  return dep;
}

/** BAHTTEXT: o número por extenso em tailandês, em bahts e satangs. */
function bahtTexto(x: number): string {
  const DIG = ["ศูนย์", "หนึ่ง", "สอง", "สาม", "สี่", "ห้า", "หก", "เจ็ด", "แปด", "เก้า"];
  const POS = ["", "สิบ", "ร้อย", "พัน", "หมื่น", "แสน"];
  const ate6 = (n: number): string => {
    const d = String(n).split("").map(Number);
    let t = "";
    d.forEach((k, i) => {
      const pos = d.length - 1 - i;
      if (k === 0) return;
      if (pos === 1 && k === 1) t += "สิบ";
      else if (pos === 1 && k === 2) t += "ยี่สิบ";
      else if (pos === 0 && k === 1 && d.length > 1) t += "เอ็ด";
      else t += DIG[k]! + POS[pos]!;
    });
    return t;
  };
  const porExtenso = (n: number): string => {
    if (n === 0) return "";
    const partes: string[] = [];
    let resto = n;
    while (resto > 0) { partes.unshift(ate6(resto % 1e6)); resto = Math.floor(resto / 1e6); }
    return partes.map((p, i) => p + (i < partes.length - 1 ? "ล้าน" : "")).join("");
  };
  const neg = x < 0;
  const v = Math.round(Math.abs(x) * 100);
  const [baht, satang] = [Math.floor(v / 100), v % 100];
  if (baht === 0 && satang === 0) return "ศูนย์บาทถ้วน";
  const texto = (baht ? `${porExtenso(baht)}บาท` : "") + (satang ? `${porExtenso(satang)}สตางค์` : "ถ้วน");
  return (neg ? "ลบ" : "") + texto;
}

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
const RAIZ_DERRAMA = new Set(["GROUPBY", "PIVOTBY", "SORT", "FILTER", "UNIQUE", "SEQUENCE", "TRANSPOSE", "SORTBY", "TAKE", "DROP", "CHOOSECOLS", "CHOOSEROWS", "HSTACK", "VSTACK", "TOCOL", "TOROW", "TEXTSPLIT", "MMULT", "MAP", "SCAN", "BYROW", "BYCOL", "MAKEARRAY", "REDUCE", "EXPAND", "WRAPROWS", "WRAPCOLS", "RANDARRAY", "FREQUENCY", "MINVERSE", "MUNIT", "TREND", "GROWTH", "LINEST", "LOGEST", "MODE.MULT", "REGEXEXTRACT", "FILTERXML", "TRIMRANGE"]);
/** Fórmulas que dependem de onde estão: tabela (`[@Coluna]`), LIN() e COL() sem argumento (também pela função passada pelo nome). */
const precisaDoLugar = (formula: string): boolean => formula.includes("[") || /\b(?:ROW|COLUMN)\(\)|SINGLE\(/.test(formula);
/** Teste barato antes de analisar a fórmula: só quem cita uma dessas funções pode derramar. */
const PODE_DERRAMAR = /(?:GROUPBY|PIVOTBY|SORT|FILTER|UNIQUE|SEQUENCE|TRANSPOSE|SORTBY|TAKE|DROP|CHOOSECOLS|CHOOSEROWS|HSTACK|VSTACK|TOCOL|TOROW|TEXTSPLIT|MMULT|MAP|SCAN|BYROW|BYCOL|MAKEARRAY|REDUCE|EXPAND|WRAPROWS|WRAPCOLS|RANDARRAY|FREQUENCY|MINVERSE|MUNIT|TREND|GROWTH|LINEST|LOGEST|MODE\.MULT|REGEXEXTRACT|FILTERXML|TRIMRANGE)\(/;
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
  const n = calcularFormulas(p, o);
  if (!o.somenteSemValor && p.abas.some((a) => a.tabelasDeDados)) atualizarTabelasDeDados(p, o.regiao ?? PT_BR);
  return n;
}

function calcularFormulas(p: Planilha, o: OpcoesRecalculo): number {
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
  if (afetadas && !tinhaDerrame && PLANILHAS_COM_DERRAME.has(p)) return mudou + calcularFormulas(p, { ...o, mudadas: undefined });
  return mudou;
}

export type { Aba };

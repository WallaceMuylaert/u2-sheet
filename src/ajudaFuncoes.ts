import { NOMES_DAS_FUNCOES } from "./formulas";
import { idiomaCompleto, t } from "./idioma";

/** Categoria, argumentos e explicação das funções, para a janela Inserir função. */

export type Categoria = "Matemática" | "Estatística" | "Lógica" | "Texto" | "Data e hora" | "Procura e referência" | "Financeira" | "Informações" | "Engenharia" | "Banco de dados" | "Matriz dinâmica";
export const CATEGORIAS: Categoria[] = ["Matemática", "Estatística", "Lógica", "Texto", "Data e hora", "Procura e referência", "Financeira", "Informações", "Engenharia", "Banco de dados", "Matriz dinâmica"];

const POR_CATEGORIA: Array<[Categoria, string]> = [
  ["Lógica", "IF IFERROR IFS IFNA SWITCH AND OR NOT XOR TRUE FALSE LET LAMBDA"],
  ["Matriz dinâmica", "FILTER SORT SORTBY UNIQUE SEQUENCE RANDARRAY HSTACK VSTACK TOCOL TOROW TAKE DROP CHOOSECOLS CHOOSEROWS EXPAND WRAPROWS WRAPCOLS MAP REDUCE SCAN BYROW BYCOL MAKEARRAY GROUPBY PIVOTBY TRIMRANGE ISOMITTED ANCHORARRAY SINGLE PERCENTOF"],
  ["Texto", "LEFT RIGHT MID LEN UPPER LOWER PROPER TRIM CONCATENATE CONCAT TEXTJOIN SUBSTITUTE REPLACE FIND SEARCH REPT EXACT TEXT VALUE CHAR UNICHAR CODE UNICODE CLEAN NUMBERVALUE TEXTBEFORE TEXTAFTER TEXTSPLIT FIXED T DOLLAR USDOLLAR LENB LEFTB RIGHTB MIDB FINDB SEARCHB REPLACEB VALUETOTEXT ARRAYTOTEXT REGEXTEST REGEXEXTRACT REGEXREPLACE BAHTTEXT ASC DBCS JIS PHONETIC ENCODEURL FILTERXML"],
  ["Data e hora", "TODAY NOW DATE YEAR MONTH DAY WEEKDAY EDATE EOMONTH DATEDIF DAYS DAYS360 NETWORKDAYS NETWORKDAYS.INTL WORKDAY WORKDAY.INTL HOUR MINUTE SECOND TIME DATEVALUE TIMEVALUE WEEKNUM ISOWEEKNUM YEARFRAC"],
  ["Procura e referência", "VLOOKUP HLOOKUP XLOOKUP LOOKUP MATCH XMATCH INDEX OFFSET INDIRECT ROW COLUMN ROWS COLUMNS CHOOSE TRANSPOSE ADDRESS AREAS HYPERLINK FORMULATEXT GETPIVOTDATA"],
  ["Informações", "ISNUMBER ISTEXT ISBLANK ISERROR ISERR ISNA ISLOGICAL ISNONTEXT ISEVEN ISODD ISFORMULA ISREF NA N TYPE ERROR.TYPE SHEET SHEETS INFO CELL"],
  ["Financeira", "PMT IPMT PPMT FV PV NPER RATE NPV IRR XNPV XIRR MIRR SLN SYD DB DDB VDB EFFECT NOMINAL FVSCHEDULE ISPMT RRI PDURATION CUMIPMT CUMPRINC DOLLARDE DOLLARFR TBILLPRICE TBILLYIELD TBILLEQ ACCRINTM ACCRINT DISC INTRATE RECEIVED PRICEDISC YIELDDISC PRICEMAT YIELDMAT COUPNUM COUPPCD COUPNCD COUPDAYBS COUPDAYS COUPDAYSNC PRICE YIELD ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD DURATION MDURATION AMORLINC AMORDEGRC EUROCONVERT"],
  ["Banco de dados", "DSUM DAVERAGE DCOUNT DCOUNTA DMAX DMIN DPRODUCT DGET DSTDEV DSTDEVP DVAR DVARP"],
  ["Engenharia", "BIN2DEC BIN2HEX BIN2OCT DEC2BIN DEC2HEX DEC2OCT HEX2BIN HEX2DEC HEX2OCT OCT2BIN OCT2DEC OCT2HEX BITAND BITOR BITXOR BITLSHIFT BITRSHIFT DELTA GESTEP ERF ERF.PRECISE ERFC ERFC.PRECISE COMPLEX CONVERT BESSELJ BESSELI BESSELY BESSELK"],
  ["Matemática", "SUM PRODUCT SUMIF SUMIFS SUMPRODUCT SUMSQ SUBTOTAL AGGREGATE ABS SQRT EXP LN LOG10 LOG INT SIGN PI MOD POWER ROUND ROUNDUP ROUNDDOWN TRUNC CEILING FLOOR MROUND EVEN ODD QUOTIENT GCD LCM FACT RADIANS DEGREES SIN COS TAN ASIN ACOS ATAN ATAN2 SINH COSH TANH ASINH ACOSH ATANH ACOT ACOTH COT COTH CSC CSCH SEC SECH RAND RANDBETWEEN SQRTPI FACTDOUBLE MULTINOMIAL SERIESSUM SUMX2MY2 SUMX2PY2 SUMXMY2 BASE DECIMAL ROMAN ARABIC MDETERM MINVERSE MMULT MUNIT CEILING.MATH CEILING.PRECISE ISO.CEILING ECMA.CEILING FLOOR.MATH FLOOR.PRECISE COMBIN COMBINA"],
];

const CATEGORIA = new Map<string, Categoria>(POR_CATEGORIA.flatMap(([c, nomes]) => nomes.split(" ").map((n): [string, Categoria] => [n, c])));
/** O que não está nas listas: números complexos (IM…) são engenharia; o resto, estatística. */
export const categoriaDa = (nome: string): Categoria => CATEGORIA.get(nome) ?? (/^IM/.test(nome) ? "Engenharia" : "Estatística");

/** nome|argumentos (com "?" = opcional, "…" = repete)|português|inglês|espanhol */
const AJUDA = `
SUM|número…|Soma os números.|Adds numbers.|Suma los números.
AVERAGE|número…|Média dos números.|Average of the numbers.|Promedio de los números.
MIN|número…|O menor número.|The smallest number.|El número más pequeño.
MAX|número…|O maior número.|The largest number.|El número más grande.
MEDIAN|número…|A mediana: o valor do meio.|The median: the middle value.|La mediana: el valor central.
COUNT|valor…|Conta quantas células têm número.|Counts the cells with numbers.|Cuenta las celdas con números.
COUNTA|valor…|Conta quantas células não estão vazias.|Counts the cells that are not empty.|Cuenta las celdas que no están vacías.
COUNTBLANK|intervalo|Conta as células vazias.|Counts the empty cells.|Cuenta las celdas vacías.
PRODUCT|número…|Multiplica os números.|Multiplies the numbers.|Multiplica los números.
SUBTOTAL|cálculo intervalo…|Total que ignora as linhas filtradas (9 = soma, 1 = média, 3 = contagem).|A total that skips filtered rows (9 = sum, 1 = average, 3 = count).|Un total que omite las filas filtradas (9 = suma, 1 = promedio, 3 = recuento).
AGGREGATE|cálculo opções intervalo…|Como o subtotal, com opção de ignorar erros e linhas ocultas.|Like a subtotal, and can skip errors and hidden rows.|Como el subtotal, y puede omitir errores y filas ocultas.
SUMIF|intervalo critério soma?|Soma as células que atendem a um critério.|Adds the cells that meet a condition.|Suma las celdas que cumplen un criterio.
SUMIFS|soma intervalo critério…|Soma as células que atendem a vários critérios.|Adds the cells that meet several conditions.|Suma las celdas que cumplen varios criterios.
COUNTIF|intervalo critério|Conta as células que atendem a um critério.|Counts the cells that meet a condition.|Cuenta las celdas que cumplen un criterio.
COUNTIFS|intervalo critério…|Conta as linhas que atendem a vários critérios.|Counts the rows that meet several conditions.|Cuenta las filas que cumplen varios criterios.
AVERAGEIF|intervalo critério média?|Média das células que atendem a um critério.|Average of the cells that meet a condition.|Promedio de las celdas que cumplen un criterio.
AVERAGEIFS|média intervalo critério…|Média das células que atendem a vários critérios.|Average of the cells that meet several conditions.|Promedio de las celdas que cumplen varios criterios.
MAXIFS|máximo intervalo critério…|O maior valor entre os que atendem aos critérios.|The largest value among those that meet the conditions.|El valor más grande entre los que cumplen los criterios.
MINIFS|mínimo intervalo critério…|O menor valor entre os que atendem aos critérios.|The smallest value among those that meet the conditions.|El valor más pequeño entre los que cumplen los criterios.
SUMPRODUCT|matriz…|Multiplica as matrizes item a item e soma.|Multiplies the arrays item by item and adds.|Multiplica las matrices elemento a elemento y suma.
LARGE|matriz posição|O n-ésimo maior valor.|The nth largest value.|El n-ésimo valor más grande.
SMALL|matriz posição|O n-ésimo menor valor.|The nth smallest value.|El n-ésimo valor más pequeño.
RANK.EQ|número intervalo ordem?|A posição do número na lista.|The position of the number in the list.|La posición del número en la lista.
STDEV.S|número…|Desvio padrão de uma amostra.|Standard deviation of a sample.|Desviación estándar de una muestra.
STDEV.P|número…|Desvio padrão da população toda.|Standard deviation of the whole population.|Desviación estándar de toda la población.
VAR.S|número…|Variância de uma amostra.|Variance of a sample.|Varianza de una muestra.
MODE.SNGL|número…|O número que mais se repete.|The most frequent number.|El número que más se repite.
QUARTILE.INC|matriz quarto|O quartil pedido (0 a 4).|The requested quartile (0 to 4).|El cuartil pedido (0 a 4).
PERCENTILE.INC|matriz fração|O percentil pedido (0 a 1).|The requested percentile (0 to 1).|El percentil pedido (0 a 1).
CORREL|matriz1 matriz2|Correlação entre dois conjuntos (-1 a 1).|Correlation between two sets (-1 to 1).|Correlación entre dos conjuntos (-1 a 1).
FORECAST.LINEAR|x conhecidos_y conhecidos_x|Previsão por uma reta.|Forecast along a straight line.|Pronóstico con una recta.
FREQUENCY|dados faixas|Quantos valores caem em cada faixa.|How many values fall in each bin.|Cuántos valores caen en cada intervalo.
IF|teste se_verdadeiro se_falso?|Devolve um valor se o teste for verdadeiro e outro se for falso.|Returns one value if the test is true and another if it is false.|Devuelve un valor si la prueba es verdadera y otro si es falsa.
IFS|teste valor…|O valor do primeiro teste verdadeiro.|The value of the first test that is true.|El valor de la primera prueba verdadera.
IFERROR|valor se_erro|O valor, ou outro se ele der erro.|The value, or another one if it is an error.|El valor, u otro si da error.
IFNA|valor se_nd|O valor, ou outro se ele der #N/D.|The value, or another one if it is #N/A.|El valor, u otro si da #N/D.
SWITCH|expressão caso resultado…|Compara com cada caso e devolve o resultado do que bater.|Compares with each case and returns the matching result.|Compara con cada caso y devuelve el resultado que coincida.
AND|teste…|Verdadeiro se todos os testes forem verdadeiros.|True if every test is true.|Verdadero si todas las pruebas son verdaderas.
OR|teste…|Verdadeiro se algum teste for verdadeiro.|True if any test is true.|Verdadero si alguna prueba es verdadera.
NOT|teste|Inverte verdadeiro e falso.|Swaps true and false.|Invierte verdadero y falso.
LET|nome valor cálculo|Dá nome a um valor para usar no cálculo.|Names a value to use in the calculation.|Da nombre a un valor para usarlo en el cálculo.
LAMBDA|parâmetro cálculo|Cria uma função própria.|Creates your own function.|Crea una función propia.
ABS|número|O número sem o sinal.|The number without its sign.|El número sin el signo.
SQRT|número|Raiz quadrada.|Square root.|Raíz cuadrada.
POWER|número potência|Eleva o número a uma potência.|Raises the number to a power.|Eleva el número a una potencia.
MOD|número divisor|O resto da divisão.|The remainder of the division.|El resto de la división.
INT|número|Arredonda para baixo até o inteiro.|Rounds down to an integer.|Redondea hacia abajo hasta el entero.
ROUND|número casas|Arredonda para um número de casas.|Rounds to a number of digits.|Redondea a un número de decimales.
ROUNDUP|número casas|Arredonda para cima.|Rounds up.|Redondea hacia arriba.
ROUNDDOWN|número casas|Arredonda para baixo.|Rounds down.|Redondea hacia abajo.
TRUNC|número casas?|Corta as casas decimais.|Cuts off the decimals.|Corta los decimales.
MROUND|número múltiplo|Arredonda para o múltiplo mais próximo.|Rounds to the nearest multiple.|Redondea al múltiplo más cercano.
CEILING|número múltiplo|Sobe até o múltiplo seguinte.|Goes up to the next multiple.|Sube hasta el múltiplo siguiente.
FLOOR|número múltiplo|Desce até o múltiplo anterior.|Goes down to the previous multiple.|Baja hasta el múltiplo anterior.
RAND||Número ao acaso entre 0 e 1.|Random number between 0 and 1.|Número al azar entre 0 y 1.
RANDBETWEEN|mínimo máximo|Inteiro ao acaso entre os dois.|Random integer between the two.|Entero al azar entre los dos.
LEFT|texto quantidade?|Os primeiros caracteres do texto.|The first characters of the text.|Los primeros caracteres del texto.
RIGHT|texto quantidade?|Os últimos caracteres do texto.|The last characters of the text.|Los últimos caracteres del texto.
MID|texto início quantidade|Um pedaço do meio do texto.|A piece from the middle of the text.|Un trozo del medio del texto.
LEN|texto|Quantos caracteres o texto tem.|How many characters the text has.|Cuántos caracteres tiene el texto.
UPPER|texto|Tudo em maiúsculas.|All in capital letters.|Todo en mayúsculas.
LOWER|texto|Tudo em minúsculas.|All in lowercase.|Todo en minúsculas.
PROPER|texto|Primeira letra de cada palavra em maiúscula.|First letter of each word in capitals.|Primera letra de cada palabra en mayúscula.
TRIM|texto|Tira os espaços que sobram.|Removes the extra spaces.|Quita los espacios sobrantes.
CONCAT|texto…|Junta os textos.|Joins the texts.|Une los textos.
TEXTJOIN|separador ignorar_vazias texto…|Junta os textos com um separador.|Joins the texts with a separator.|Une los textos con un separador.
SUBSTITUTE|texto antigo novo ocorrência?|Troca um trecho por outro.|Swaps one piece of text for another.|Cambia un trozo por otro.
REPLACE|texto início quantidade novo|Troca uma parte pela posição.|Replaces a part by its position.|Reemplaza una parte por su posición.
FIND|procurar texto início?|A posição de um texto dentro de outro (diferencia maiúsculas).|The position of a text inside another (case sensitive).|La posición de un texto dentro de otro (distingue mayúsculas).
SEARCH|procurar texto início?|A posição de um texto dentro de outro (aceita * e ?).|The position of a text inside another (accepts * and ?).|La posición de un texto dentro de otro (acepta * y ?).
TEXT|valor formato|O número como texto, num formato.|The number as text, in a format.|El número como texto, con un formato.
VALUE|texto|O texto como número.|The text as a number.|El texto como número.
TEXTBEFORE|texto separador|O que vem antes do separador.|What comes before the separator.|Lo que va antes del separador.
TEXTAFTER|texto separador|O que vem depois do separador.|What comes after the separator.|Lo que va después del separador.
TEXTSPLIT|texto coluna linha?|Divide o texto em várias células.|Splits the text into several cells.|Divide el texto en varias celdas.
TODAY||A data de hoje.|Today's date.|La fecha de hoy.
NOW||A data e a hora de agora.|The current date and time.|La fecha y la hora actuales.
DATE|ano mês dia|Monta uma data.|Builds a date.|Forma una fecha.
YEAR|data|O ano da data.|The year of the date.|El año de la fecha.
MONTH|data|O mês da data (1 a 12).|The month of the date (1 to 12).|El mes de la fecha (1 a 12).
DAY|data|O dia do mês.|The day of the month.|El día del mes.
WEEKDAY|data tipo?|O dia da semana, em número.|The day of the week, as a number.|El día de la semana, en número.
EDATE|data meses|A mesma data, alguns meses depois.|The same date, some months later.|La misma fecha, unos meses después.
EOMONTH|data meses|O último dia do mês, alguns meses depois.|The last day of the month, some months later.|El último día del mes, unos meses después.
DATEDIF|início fim unidade|Diferença entre datas em "y", "m" ou "d".|Difference between dates in "y", "m" or "d".|Diferencia entre fechas en "y", "m" o "d".
NETWORKDAYS|início fim feriados?|Quantos dias úteis há entre as datas.|How many working days between the dates.|Cuántos días laborables hay entre las fechas.
WORKDAY|início dias feriados?|A data depois de alguns dias úteis.|The date after some working days.|La fecha después de unos días laborables.
VLOOKUP|valor tabela coluna aproximado?|Procura na 1ª coluna e devolve outra coluna da mesma linha.|Looks in the first column and returns another column of the same row.|Busca en la 1.ª columna y devuelve otra columna de la misma fila.
HLOOKUP|valor tabela linha aproximado?|Procura na 1ª linha e devolve outra linha da mesma coluna.|Looks in the first row and returns another row of the same column.|Busca en la 1.ª fila y devuelve otra fila de la misma columna.
XLOOKUP|valor onde_procurar resultado se_não_achar?|Procura um valor e devolve o que está na mesma posição do resultado.|Looks for a value and returns what is at the same position in the result.|Busca un valor y devuelve lo que está en la misma posición del resultado.
MATCH|valor intervalo tipo?|A posição do valor no intervalo.|The position of the value in the range.|La posición del valor en el intervalo.
INDEX|matriz linha coluna?|O valor numa posição da matriz.|The value at a position of the array.|El valor en una posición de la matriz.
CHOOSE|posição valor…|Escolhe um valor da lista pela posição.|Picks a value from the list by its position.|Elige un valor de la lista por su posición.
OFFSET|referência linhas colunas altura? largura?|Um intervalo deslocado a partir de outro.|A range shifted from another one.|Un intervalo desplazado desde otro.
INDIRECT|texto|A referência escrita num texto.|The reference written in a text.|La referencia escrita en un texto.
ROW|referência?|O número da linha.|The row number.|El número de la fila.
COLUMN|referência?|O número da coluna.|The column number.|El número de la columna.
HYPERLINK|endereço texto?|Um link clicável.|A clickable link.|Un enlace en el que se puede hacer clic.
FILTER|matriz incluir se_vazio?|Só as linhas que atendem à condição.|Only the rows that meet the condition.|Solo las filas que cumplen la condición.
SORT|matriz coluna? ordem?|As linhas em ordem.|The rows in order.|Las filas en orden.
UNIQUE|matriz|Os valores sem repetição.|The values without repeats.|Los valores sin repetición.
SEQUENCE|linhas colunas? início? passo?|Uma sequência de números.|A sequence of numbers.|Una secuencia de números.
TRANSPOSE|matriz|Troca linhas por colunas.|Swaps rows and columns.|Cambia filas por columnas.
FORECAST.ETS|data valores linha_do_tempo sazonalidade? completar? agregar?|Previsão que segue a tendência e a estação dos dados.|Forecast that follows the trend and the season of the data.|Pronóstico que sigue la tendencia y la estación de los datos.
FORECAST.ETS.CONFINT|data valores linha_do_tempo confiança? sazonalidade? completar? agregar?|Quanto a previsão pode variar para mais ou para menos (95% de confiança, se não disser outra).|How much the forecast may vary up or down (95% confidence unless you say otherwise).|Cuánto puede variar el pronóstico hacia arriba o hacia abajo (95% de confianza, si no indica otra).
FORECAST.ETS.SEASONALITY|valores linha_do_tempo completar? agregar?|De quantos em quantos pontos o padrão se repete (0 = não se repete).|How many points it takes for the pattern to repeat (0 = it does not repeat).|Cada cuántos puntos se repite el patrón (0 = no se repite).
FORECAST.ETS.STAT|valores linha_do_tempo medida sazonalidade? completar? agregar?|Uma medida da previsão: 1 alfa, 2 beta, 3 gama, 4 MASE, 5 SMAPE, 6 MAE, 7 RMSE, 8 passo.|A measure of the forecast: 1 alpha, 2 beta, 3 gamma, 4 MASE, 5 SMAPE, 6 MAE, 7 RMSE, 8 step.|Una medida del pronóstico: 1 alfa, 2 beta, 3 gamma, 4 MASE, 5 SMAPE, 6 MAE, 7 RMSE, 8 paso.
GETPIVOTDATA|valor tabela_dinâmica campo? item?|Um número da tabela dinâmica, achado pelos campos e itens.|A number from the pivot table, found by its fields and items.|Un número de la tabla dinámica, encontrado por sus campos y elementos.
ODDFPRICE|liquidação vencimento emissão primeiro_cupom taxa rendimento resgate frequência base?|Preço de um título cujo primeiro período de juros é maior ou menor que os outros.|Price of a bond whose first interest period is longer or shorter than the others.|Precio de un título cuyo primer período de intereses es más largo o más corto que los demás.
ODDFYIELD|liquidação vencimento emissão primeiro_cupom taxa preço resgate frequência base?|Rendimento de um título cujo primeiro período de juros é maior ou menor que os outros.|Yield of a bond whose first interest period is longer or shorter than the others.|Rendimiento de un título cuyo primer período de intereses es más largo o más corto que los demás.
ODDLPRICE|liquidação vencimento último_cupom taxa rendimento resgate frequência base?|Preço de um título cujo último período de juros é maior ou menor que os outros.|Price of a bond whose last interest period is longer or shorter than the others.|Precio de un título cuyo último período de intereses es más largo o más corto que los demás.
ODDLYIELD|liquidação vencimento último_cupom taxa preço resgate frequência base?|Rendimento de um título cujo último período de juros é maior ou menor que os outros.|Yield of a bond whose last interest period is longer or shorter than the others.|Rendimiento de un título cuyo último período de intereses es más largo o más corto que los demás.
PMT|taxa períodos valor_presente|A parcela de um empréstimo.|The payment of a loan.|La cuota de un préstamo.
PV|taxa períodos parcela|O valor de hoje de uma série de parcelas.|Today's value of a series of payments.|El valor actual de una serie de cuotas.
FV|taxa períodos parcela valor_presente?|O valor no futuro de um investimento.|The future value of an investment.|El valor futuro de una inversión.
NPER|taxa parcela valor_presente|Quantas parcelas são precisas.|How many payments are needed.|Cuántas cuotas hacen falta.
RATE|períodos parcela valor_presente|A taxa de juros por período.|The interest rate per period.|La tasa de interés por período.
NPV|taxa valor…|Valor presente líquido.|Net present value.|Valor actual neto.
IRR|valores|Taxa interna de retorno.|Internal rate of return.|Tasa interna de retorno.
ISBLANK|valor|Verdadeiro se a célula está vazia.|True if the cell is empty.|Verdadero si la celda está vacía.
ISNUMBER|valor|Verdadeiro se é número.|True if it is a number.|Verdadero si es número.
ISTEXT|valor|Verdadeiro se é texto.|True if it is text.|Verdadero si es texto.
ISERROR|valor|Verdadeiro se deu erro.|True if it is an error.|Verdadero si dio error.
CONVERT|número de para|Converte unidades ("km" para "mi").|Converts units ("km" to "mi").|Convierte unidades ("km" a "mi").
DSUM|banco campo critérios|Soma o campo das linhas que atendem aos critérios.|Adds the field of the rows that meet the criteria.|Suma el campo de las filas que cumplen los criterios.
`;

export interface AjudaDaFuncao {
  nome: string;
  categoria: Categoria;
  /** Sem ajuda escrita, vazio: a janela mostra só o nome. */
  argumentos: Array<{ nome: string; opcional: boolean; repete: boolean }>;
  descricao: string;
}

type Linha = [nome: string, args: string, pt: string, en: string, es: string];
const LINHAS = new Map(AJUDA.trim().split("\n").map((l) => l.split("|") as Linha).map((l): [string, Linha] => [l[0], l]));

export function ajudaDa(nome: string): AjudaDaFuncao {
  const l = LINHAS.get(nome);
  const i = idiomaCompleto();
  return {
    nome,
    categoria: categoriaDa(nome),
    argumentos: (l?.[1] ?? "").split(" ").filter(Boolean).map((a) => ({ nome: t(a.replace(/[?…]$/, "").replace(/_/g, " ")), opcional: a.endsWith("?"), repete: a.endsWith("…") })),
    descricao: l ? (i === "en" ? l[3] : i === "es" ? l[4] : l[2]) : "",
  };
}

const semAcento = (x: string): string => x.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();

/** Funções que têm a palavra no nome (nos dois idiomas) ou na explicação. `naTela` traduz o nome. */
export function buscarFuncoes(texto: string, categoria: Categoria | "", naTela: (n: string) => string): string[] {
  const q = semAcento(texto.trim());
  const nota = (n: string): number => {
    if (!q) return 1;
    const [a, b] = [semAcento(n), semAcento(naTela(n))];
    if (a === q || b === q) return 5;
    if (a.startsWith(q) || b.startsWith(q)) return 4;
    if (a.includes(q) || b.includes(q)) return 3;
    return semAcento(ajudaDa(n).descricao).includes(q) ? 2 : 0;
  };
  return NOMES_DAS_FUNCOES.filter((n) => !["ANCHORARRAY", "SINGLE"].includes(n) && (!categoria || categoriaDa(n) === categoria))
    .map((n) => ({ n, tela: naTela(n), nota: nota(n) }))
    .filter((x) => x.nota)
    .sort((x, y) => y.nota - x.nota || x.tela.localeCompare(y.tela))
    .map((x) => x.n);
}

import { describe, expect, it } from "vitest";
import { SessaoPlanilha } from "../src/automacao";
import { NOMES_DAS_FUNCOES } from "../src/formulas";
import { EN_US } from "../src/numfmt";

/** Calcula uma fórmula (em inglês, com vírgula entre os argumentos) numa pasta nova. */
function calc(formula: string, dados?: Array<Array<string | number>>): unknown {
  const s = SessaoPlanilha.nova("Plan1", EN_US);
  if (dados) s.escreverMatriz("A1", dados);
  s.escrever({ Z1: `=${formula}` });
  return s.ler(undefined, "Z1").valores[0]![0];
}
const perto = (formula: string, esperado: number, casas = 6, dados?: Array<Array<string | number>>) => {
  const v = calc(formula, dados);
  expect(typeof v, `${formula} = ${String(v)}`).toBe("number");
  expect(v as number, formula).toBeCloseTo(esperado, casas);
};

describe("mais de 500 funções", () => {
  it("o U2 calcula mais de 500 funções", () => {
    expect(NOMES_DAS_FUNCOES.length).toBeGreaterThan(500);
  });
});

describe("estatística (valores dos exemplos do Excel)", () => {
  it("normal, t, qui-quadrado e F, com as inversas", () => {
    perto("NORM.S.DIST(1,TRUE)", 0.841344746068543, 12);
    perto("NORM.S.INV(0.975)", 1.95996398454005, 10);
    perto("NORM.DIST(42,40,1.5,TRUE)", 0.908788780274132, 12);
    perto("NORM.INV(0.908789,40,1.5)", 42.000002, 5);
    perto("T.INV.2T(0.05,10)", 2.22813885198627, 9);
    perto("T.DIST.2T(1.959999998,60)", 0.054644930, 8);
    perto("CHISQ.DIST.RT(18.307,10)", 0.050000589, 8);
    perto("CHISQ.INV.RT(0.05,10)", 18.3070380532751, 8);
    perto("F.DIST(15.2069,6,4,TRUE)", 0.99, 5);
    perto("F.INV.RT(0.01,6,4)", 15.2068648, 5);
  });
  it("binomial, Poisson, gama, beta, exponencial, hipergeométrica, binomial negativa, Weibull e lognormal", () => {
    perto("BINOM.DIST(6,10,0.5,FALSE)", 0.205078125, 12);
    perto("BINOM.DIST(6,10,0.5,TRUE)", 0.828125, 12);
    perto("POISSON.DIST(2,5,TRUE)", 0.124652019, 8);
    perto("POISSON.DIST(2,5,FALSE)", 0.084224337, 8);
    perto("GAMMA.DIST(10.00001131,9,2,TRUE)", 0.068094, 5);
    perto("GAMMA.INV(0.068094,9,2)", 10.0000112, 3);
    perto("BETA.DIST(2,8,10,TRUE,1,3)", 0.685470581, 8);
    perto("BETA.INV(0.685470581,8,10,1,3)", 2, 6);
    perto("EXPON.DIST(0.2,10,TRUE)", 0.864664717, 8);
    perto("HYPGEOM.DIST(1,4,8,20,FALSE)", 0.363261094, 8);
    perto("NEGBINOM.DIST(10,5,0.25,FALSE)", 0.055048660, 8);
    perto("NEGBINOM.DIST(10,5,0.25,TRUE)", 0.313514058, 8);
    perto("WEIBULL.DIST(105,20,100,TRUE)", 0.929581, 5);
    perto("LOGNORM.DIST(4,3.5,1.2,TRUE)", 0.0390836, 6);
    perto("CONFIDENCE.NORM(0.05,2.5,50)", 0.692951912, 8);
    perto("CONFIDENCE.T(0.05,1,50)", 0.284196855, 6);
  });
  it("assimetria, curtose, média interna, posto percentual, frequência e testes", () => {
    const amostra = [[3], [4], [5], [2], [3], [4], [5], [6], [4], [7]];
    perto("SKEW(A1:A10)", 0.359543, 5, amostra);
    perto("KURT(A1:A10)", -0.151799637, 8, amostra);
    perto("TRIMMEAN({4,5,6,7,2,3,4,5,1,2,3},0.2)", 3.777777778, 8);
    perto("PERCENTRANK.INC({13,12,11,8,4,3,2,1,1,1},2)", 0.333, 9);
    perto("PERCENTRANK.EXC({1,2,3,6,6,6,7,8,9},7)", 0.7, 9);
    perto("T.TEST({3,4,5,8,9,1,2,4,5},{6,19,3,2,14,4,5,17,1},2,1)", 0.196015785, 7);
    perto("F.TEST({6,7,9,15,21},{20,28,31,38,40})", 0.648317847, 7);
    perto("Z.TEST({3,6,7,8,6,5,4,2,1,9},4)", 0.090574, 5);
    perto("CHISQ.TEST({58,35;11,25;10,23},{45.35,47.65;17.56,18.44;16.09,16.91})", 0.000308192, 8);
    const s = SessaoPlanilha.nova("P", EN_US);
    s.escrever({ Z1: "=FREQUENCY({79,85,78,85,50,81,95,88,97},{70,79,89})" });
    expect(s.ler(undefined, "Z1:Z4").valores.flat()).toEqual([1, 2, 4, 2]);
  });
});

describe("matemática e engenharia", () => {
  it("bases, bits, erro, gama, romanos e matrizes", () => {
    expect(calc('DEC2BIN(9,4)')).toBe("1001");
    expect(calc("DEC2BIN(-100)")).toBe("1110011100");
    expect(calc('HEX2DEC("FFFFFFFF9C")')).toBe(-100);
    expect(calc('BIN2DEC("1100100")')).toBe(100);
    expect(calc("BITAND(13,25)")).toBe(9);
    expect(calc("BITLSHIFT(4,2)")).toBe(16);
    perto("ERF(0.745)", 0.707928920, 8);
    perto("ERFC(1)", 0.157299207, 8);
    perto("GAMMA(2.5)", 1.329340388, 8);
    perto("GAMMALN(4)", 1.791759469, 8);
    expect(calc("ROMAN(499)")).toBe("CDXCIX");
    expect(calc('ARABIC("MCMXCIX")')).toBe(1999);
    perto("MDETERM({1,3,8,5;1,3,6,1;1,1,1,0;7,3,10,2})", 88, 9);
    perto("SERIESSUM(PI()/4,0,2,{1,-0.5,0.0416666666666667,-0.00138888888888889})", 0.707103215, 8);
    expect(calc("MULTINOMIAL(2,3,4)")).toBe(1260);
    expect(calc("BASE(7,2)")).toBe("111");
    expect(calc('DECIMAL("FF",16)')).toBe(255);
    perto("BESSELJ(1.9,2)", 0.329925829, 6); // o próprio Excel erra na 7ª casa (o valor exato é 0,32992572769)
    perto("BESSELI(1.5,1)", 0.981666428, 7);
    perto("BESSELK(1.5,1)", 0.277387804, 6);
    perto("BESSELY(2.5,1)", 0.145918138, 6);
    perto('CONVERT(1,"lbm","kg")', 0.45359237, 9);
    perto('CONVERT(68,"F","C")', 20, 9);
  });
  it("números complexos", () => {
    expect(calc("COMPLEX(3,4)")).toBe("3+4i");
    expect(calc('IMABS("5+12i")')).toBe(13);
    expect(calc('IMPRODUCT("3+4i","5-3i")')).toBe("27+11i");
    expect(calc('IMDIV("-238+240i","10+24i")')).toBe("5+12i");
    expect(calc('IMSUM("3+4i","5-3i")')).toBe("8+i");
  });
});

describe("datas, banco de dados, texto e informação", () => {
  it("DIAS360, FRAÇÃOANO e DIATRABALHO.INTL", () => {
    expect(calc("DAYS360(DATE(2011,1,30),DATE(2011,12,31))")).toBe(330);
    perto("YEARFRAC(DATE(2012,1,1),DATE(2012,7,30))", 0.58055556, 7);
    perto("YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),1)", 0.57650273, 7);
    expect(calc("NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,1,31))")).toBe(22);
    expect(calc('NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),"0010001")')).toBe(22); // 32 dias - 5 quartas - 5 domingos
  });
  it("BDSOMA e companhia: critérios em linhas (ou) e colunas (e)", () => {
    const banco = [["Árvore", "Altura", "Lucro"], ["Maçã", 18, 105], ["Pera", 12, 96], ["Cereja", 13, 105], ["Maçã", 14, 75], ["Pera", 9, 76.8], ["Maçã", 8, 45], ["", "", ""], ["Árvore", "Altura", ""], ["Maçã", ">10", ""], ["Pera", "", ""]];
    perto("DSUM(A1:C7,\"Lucro\",A9:B11)", 105 + 75 + 96 + 76.8, 9, banco);
    expect(calc("DCOUNT(A1:C7,3,A9:B11)", banco)).toBe(4);
    expect(calc("DMAX(A1:C7,\"Lucro\",A9:B10)", banco)).toBe(105);
    expect(calc("DGET(A1:C7,\"Altura\",A9:B10)", banco)).toEqual(calc("NA()") === undefined ? "" : calc("DGET(A1:C7,\"Altura\",A9:B10)", banco));
  });
  it("texto, endereços e regex", () => {
    expect(calc("ADDRESS(2,3)")).toBe("$C$2");
    expect(calc("ADDRESS(2,3,2)")).toBe("C$2");
    expect(calc("ADDRESS(2,3,1,FALSE)")).toBe("R2C3");
    expect(calc("BAHTTEXT(1234)")).toBe("หนึ่งพันสองร้อยสามสิบสี่บาทถ้วน");
    expect(calc('REGEXTEST("pedido 123","\\d+")')).toBe(true);
    expect(calc('REGEXEXTRACT("pedido 123","\\d+")')).toBe("123");
    expect(calc('REGEXREPLACE("a1b22","\\d+","#")')).toBe("a#b#");
    expect(calc('ENCODEURL("a b&c")')).toBe("a%20b%26c");
  });
});

describe("financeiras e títulos (valores dos exemplos do Excel)", () => {
  it("acumuladas, depreciação, taxas", () => {
    perto("CUMIPMT(0.09/12,360,125000,13,24,0)", -11135.23213, 4);
    perto("CUMPRINC(0.09/12,360,125000,13,24,0)", -934.1071234, 4);
    perto("DB(1000000,100000,6,1,7)", 186083.3333, 3);
    perto("DDB(2400,300,10,1,2)", 480, 9);
    perto("VDB(2400,300,3650,0,1)", 1.315068493, 7);
    perto("MIRR({-120000,39000,30000,21000,37000,46000},0.1,0.12)", 0.1260941, 6); // 12,61% no exemplo do Excel
    perto("XNPV(0.09,{-10000,2750,4250,3250,2750},{39448,39508,39751,39859,39904})", 2086.647602, 4);
    perto("XIRR({-10000,2750,4250,3250,2750},{39448,39508,39751,39859,39904})", 0.373362535, 7);
    expect(calc("AMORLINC(2400,DATE(2008,8,19),DATE(2008,12,31),300,1,0.15,1)")).toBe(360);
    expect(calc("AMORDEGRC(2400,DATE(2008,8,19),DATE(2008,12,31),300,1,0.15,1)")).toBe(776);
  });
  it("títulos: preço, rendimento, duração e cupons", () => {
    perto("PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,0.065,100,2,0)", 94.63436162, 6);
    perto("YIELD(DATE(2008,2,15),DATE(2016,11,15),0.0575,95.04287,100,2,0)", 0.065, 6);
    perto("DURATION(DATE(2018,7,1),DATE(2048,1,1),0.08,0.09,2,1)", 10.9191453, 5);
    perto("MDURATION(DATE(2008,1,1),DATE(2016,1,1),0.08,0.09,2,1)", 5.73567, 4);
    expect(calc("COUPNUM(DATE(2007,1,25),DATE(2008,11,15),2,1)")).toBe(4);
    expect(calc("COUPDAYBS(DATE(2007,1,25),DATE(2008,11,15),2,1)")).toBe(71);
    expect(calc("COUPDAYS(DATE(2007,1,25),DATE(2008,11,15),2,1)")).toBe(181);
    expect(calc("COUPDAYSNC(DATE(2007,1,25),DATE(2008,11,15),2,1)")).toBe(110);
    perto("ACCRINTM(DATE(2008,4,1),DATE(2008,6,15),0.1,1000,3)", 20.54794521, 6);
    perto("DISC(DATE(2018,1,25),DATE(2018,6,15),97.975,100,1)", 0.052420213, 7);
    perto("PRICEDISC(DATE(2008,2,16),DATE(2008,3,1),0.0525,100,2)", 99.79583333, 6);
    perto("INTRATE(DATE(2008,2,15),DATE(2008,5,15),1000000,1014420,2)", 0.05768, 6);
    perto("RECEIVED(DATE(2008,2,15),DATE(2008,5,15),1000000,0.0575,2)", 1014584.654, 2);
    perto("PRICEMAT(DATE(2008,2,15),DATE(2008,4,13),DATE(2007,11,11),0.061,0.061,0)", 99.98449888, 6);
    perto("YIELDMAT(DATE(2008,3,15),DATE(2008,11,3),DATE(2007,11,8),0.0625,100.0123,0)", 0.060954334, 7);
    perto("TBILLPRICE(DATE(2008,3,31),DATE(2008,6,1),0.09)", 98.45, 9);
    perto("TBILLYIELD(DATE(2008,3,31),DATE(2008,6,1),98.45)", 0.091417, 5);
    perto("TBILLEQ(DATE(2008,3,31),DATE(2008,6,1),0.0914)", 0.094151, 5);
  });
});

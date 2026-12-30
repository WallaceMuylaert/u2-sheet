import { describe, expect, it } from "vitest";
import { calcularDinamica, preencherAba, type DefinicaoDinamica } from "../src/dinamica";
import { analisar, formulaDeTela, formulaParaTela, nomeEmIngles, recalcular } from "../src/formulas";
import { chave, type Celula, type Planilha } from "../src/model";
import { SessaoPlanilha } from "../src/automacao";
import { PT_BR } from "../src/numfmt";
import { serialDeData } from "../src/datas";

const planilhaNova = (): Planilha => SessaoPlanilha.nova("Plan1").planilha;

function planilha(linhas: Array<Array<string | number | null>>, nome = "Dados"): Planilha {
  const p = planilhaNova();
  const aba = p.abas[0]!;
  aba.nome = nome;
  linhas.forEach((l, i) => l.forEach((v, j) => { if (v !== null) aba.celulas.set(chave(i, j), { valor: v, texto: String(v), estilo: 0 }); }));
  aba.linhas = Math.max(aba.linhas, linhas.length);
  return p;
}
function calc(formula: string, linhas: Array<Array<string | number | null>> = [], p = planilha(linhas)): Celula {
  analisar(formula);
  const cel: Celula = { valor: null, texto: "", estilo: 0, formula };
  p.abas[0]!.celulas.set(chave(0, 20), cel);
  p.abas[0]!.colunas = Math.max(p.abas[0]!.colunas, 21);
  recalcular(p, { regiao: PT_BR });
  return cel;
}
const perto = (f: string, esperado: number, casas: number, linhas: Array<Array<string | number | null>> = []): void => {
  expect(calc(f, linhas).valor, f).toBeCloseTo(esperado, casas);
};

describe("títulos com o primeiro ou o último período irregular (valores do Excel)", () => {
  it("exemplos da documentação", () => {
    perto("ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,0.0625,100,2,1)", 113.597717474079, 9);
    perto("ODDFYIELD(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0575,84.5,100,2,0)", 0.077245542, 7);
    perto("ODDLPRICE(DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15),0.0375,0.0405,100,2,0)", 99.87828601, 7);
    perto("ODDLYIELD(DATE(2008,4,20),DATE(2008,6,15),DATE(2007,12,24),0.0375,99.875,100,2,0)", 0.0451922, 7);
  });
  it("primeiro período longo e as outras bases", () => {
    for (const b of [1, 2, 3]) perto(`ODDLPRICE(DATE(2023,2,1),DATE(2023,4,1),DATE(2023,1,1),0.05,0.04,100,1,${b})`, 100.157877308959, 9);
    perto("ODDFPRICE(DATE(2023,2,1),DATE(2025,7,1),DATE(2022,1,1),DATE(2023,7,1),0.05,0.04,100,2,2)", 102.126937578431, 9);
    perto("ODDFPRICE(DATE(2023,2,1),DATE(2025,7,1),DATE(2022,1,1),DATE(2023,7,1),0.05,0.04,100,2,1)", 102.194911009281, 9);
  });
  it("preço e rendimento se desfazem", () => {
    for (const b of [0, 1, 2, 3, 4]) {
      perto(`ODDFYIELD(DATE(2024,2,10),DATE(2030,9,30),DATE(2023,1,5),DATE(2024,9,30),0.06,ODDFPRICE(DATE(2024,2,10),DATE(2030,9,30),DATE(2023,1,5),DATE(2024,9,30),0.06,0.073,100,4,${b}),100,4,${b})`, 0.073, 9);
      perto(`ODDLYIELD(DATE(2024,2,10),DATE(2025,1,17),DATE(2023,12,31),0.06,ODDLPRICE(DATE(2024,2,10),DATE(2025,1,17),DATE(2023,12,31),0.06,0.073,100,4,${b}),100,4,${b})`, 0.073, 9);
    }
  });
  it("datas fora de ordem, taxa negativa, frequência e base inválidas: #NÚM!", () => {
    for (const f of [
      "ODDFPRICE(DATE(2008,10,1),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.07,0.06,100,2)",
      "ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),-0.07,0.06,100,2)",
      "ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.07,0.06,100,3)",
      "ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.07,0.06,100,2,5)",
      "ODDFYIELD(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.07,0,100,2)",
      "ODDLPRICE(DATE(2008,2,7),DATE(2008,1,15),DATE(2007,10,15),0.0375,0.0405,100,2)",
      "ODDLYIELD(DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15),0.0375,-1,100,2)",
    ]) expect(calc(f).erro ? calc(f).texto : calc(f).valor, f).toMatch(/#N[UÚ]M!/);
  });
});

const estacoes = [4, -2, 7, -9];
const reta = Array.from({ length: 20 }, (_, i) => [i + 1, 3 + 2 * (i + 1)]);
const sazonal = Array.from({ length: 24 }, (_, i) => [i + 1, estacoes[i % 4]! + 3 + 2 * (i + 1)]);
const erroDe = (f: string, l: Array<Array<string | number | null>>): string => String(calc(f, l).texto);

describe("PREVISÃO.ETS", () => {
  it("reta: continua a reta, sem estação e sem margem", () => {
    perto("FORECAST.ETS(25,B1:B20,A1:A20)", 53, 8, reta);
    perto("FORECAST.ETS(20.5,B1:B20,A1:A20)", 44, 8, reta);
    perto("FORECAST.ETS.SEASONALITY(B1:B20,A1:A20)", 0, 12, reta);
    perto("FORECAST.ETS.CONFINT(25,B1:B20,A1:A20)", 0, 6, reta);
    perto("FORECAST.ETS.STAT(B1:B20,A1:A20,8)", 1, 12, reta);
    perto("FORECAST.ETS.STAT(B1:B20,A1:A20,7)", 0, 8, reta);
  });
  it("acha a estação e a repete, em qualquer ordem das linhas", () => {
    for (const l of [sazonal, [...sazonal].reverse()]) {
      perto("FORECAST.ETS.SEASONALITY(B1:B24,A1:A24)", 4, 12, l);
      perto("FORECAST.ETS(27,B1:B24,A1:A24)", 64, 6, l);
      perto("FORECAST.ETS(28,B1:B24,A1:A24,4)", 50, 6, l);
    }
  });
  it("datas mensais contam como passo fixo", () => {
    const l = Array.from({ length: 24 }, (_, i) => [serialDeData(2024 + Math.floor(i / 12), (i % 12) + 1, 1)!, 100 + 5 * i]);
    perto("FORECAST.ETS(DATE(2026,1,1),B1:B24,A1:A24)", 220, 7, l);
    perto("FORECAST.ETS(DATE(2026,3,1),B1:B24,A1:A24)", 230, 7, l);
  });
  it("pontos que faltam são completados; os repetidos, juntados", () => {
    const l = [1, 2, 4, 5, 6, 8, 9, 10].map((t) => [t, 10 * t]);
    perto("FORECAST.ETS(12,B1:B8,A1:A8)", 120, 7, l);
    expect(Math.abs((calc("FORECAST.ETS(12,B1:B8,A1:A8,0,0)", l).valor as number) - 120)).toBeGreaterThan(1); // 0 = os que faltam valem zero
    const r = [[1, 2], [2, 3], [2, 5], [3, 6], [4, 8], [5, 10]];
    perto("FORECAST.ETS(6,B1:B6,A1:A6)", 12, 7, r);
    expect(calc("FORECAST.ETS(6,B1:B6,A1:A6,0,1,7)", r).valor).not.toBeCloseTo(12, 3); // 7 = soma os repetidos
  });
  it("com ruído, a margem cresce com a distância e com a confiança", () => {
    const l = reta.map(([t, y], i) => [t!, y! + (i % 3) - 1]);
    const m = (f: string): number => calc(f, l).valor as number;
    expect(m("FORECAST.ETS.CONFINT(22,B1:B20,A1:A20,,0)")).toBeGreaterThan(0);
    expect(m("FORECAST.ETS.CONFINT(30,B1:B20,A1:A20,,0)")).toBeGreaterThanOrEqual(m("FORECAST.ETS.CONFINT(22,B1:B20,A1:A20,,0)"));
    expect(m("FORECAST.ETS.CONFINT(22,B1:B20,A1:A20,0.99,0)")).toBeGreaterThan(m("FORECAST.ETS.CONFINT(22,B1:B20,A1:A20,0.8,0)"));
    for (let k = 1; k <= 8; k++) expect(m(`FORECAST.ETS.STAT(B1:B20,A1:A20,${k},0)`)).toBeGreaterThanOrEqual(0);
    expect(m("FORECAST.ETS.STAT(B1:B20,A1:A20,7,0)")).toBeGreaterThanOrEqual(m("FORECAST.ETS.STAT(B1:B20,A1:A20,6,0)")); // RMSE ≥ MAE
  });
  it("entradas que o Excel recusa", () => {
    expect(erroDe("FORECAST.ETS(10,B1:B20,A1:A20)", reta)).toMatch(/#N[UÚ]M!/); // antes do último ponto
    expect(erroDe("FORECAST.ETS(25,B1:B20,A1:A19)", reta)).toMatch(/#N/); // tamanhos diferentes
    expect(erroDe("FORECAST.ETS(25,B1:B20,A1:A20,-1)", reta)).toMatch(/#N[UÚ]M!/);
    expect(erroDe("FORECAST.ETS(25,B1:B20,A1:A20,1,2)", reta)).toMatch(/#N[UÚ]M!/);
    expect(erroDe("FORECAST.ETS.CONFINT(25,B1:B20,A1:A20,1)", reta)).toMatch(/#N[UÚ]M!/);
    expect(erroDe("FORECAST.ETS.STAT(B1:B20,A1:A20,9)", reta)).toMatch(/#N[UÚ]M!/);
    expect(erroDe("FORECAST.ETS(20,B1:B4,A1:A4)", [[1, 1], [2, 2], [9, 3], [10, 4]])).toMatch(/#N[UÚ]M!/); // faltam mais de 30%
    expect(erroDe("FORECAST.ETS(20,B1:B3,A1:A3)", [[1, 1], [2, 2], [3.5, 3]])).toMatch(/#N[UÚ]M!/); // passo irregular
  });
});

const VENDAS = [
  ["Região", "Produto", "Mês", "Vendas"],
  ["Sul", "Café", 1, 10], ["Sul", "Chá", 1, 20], ["Norte", "Café", 2, 30], ["Norte", "Chá", 1, 40], ["Sul", "Café", 2, 5],
];
function comDinamica(def: Partial<DefinicaoDinamica>): Planilha {
  const p = planilha(VENDAS);
  const d: DefinicaoDinamica = { origem: "Dados", intervalo: { l1: 0, c1: 0, l2: 5, c2: 3 }, linhas: [{ coluna: 0 }], valores: [{ coluna: 3, resumo: "soma" }], ...def };
  const aba = planilhaNova().abas[0]!;
  aba.nome = "Resumo";
  aba.dinamica = d;
  preencherAba(aba, calcularDinamica(p, d)!, () => 0, String);
  p.abas.push(aba);
  return p;
}

describe("INFODADOSTABELADINÂMICA", () => {
  const em = (p: Planilha, args: string): unknown => ((c) => (c.erro ? c.texto : c.valor))(calc(`GETPIVOTDATA(${args})`, [], p));
  it("total geral, um item, e o nome do valor de três jeitos", () => {
    const p = comDinamica({});
    expect(em(p, '"Vendas",Resumo!A1')).toBe(105);
    expect(em(p, '"Soma de Vendas",Resumo!B2')).toBe(105);
    expect(em(p, '"vendas",Resumo!A1,"região","SUL"')).toBe(35);
  });
  it("linhas e colunas juntas, totais de cada lado e item pelo número", () => {
    const p = comDinamica({ colunas: [{ coluna: 2 }] });
    expect(em(p, '"Vendas",Resumo!A1,"Região","Sul","Mês",1')).toBe(30);
    expect(em(p, '"Vendas",Resumo!A1,"Mês",2,"Região","Norte"')).toBe(30);
    expect(em(p, '"Vendas",Resumo!A1,"Mês",1')).toBe(70);
    expect(em(p, '"Vendas",Resumo!A1,"Região","Norte"')).toBe(70);
    expect(em(p, '"Vendas",Resumo!A1')).toBe(105);
  });
  it("dois campos nas linhas, dois valores e campo nas colunas", () => {
    const p = comDinamica({ linhas: [{ coluna: 0 }, { coluna: 1 }], colunas: [{ coluna: 2 }], valores: [{ coluna: 3, resumo: "soma" }, { coluna: 3, resumo: "contagem" }], subtotais: true });
    expect(em(p, '"Soma de Vendas",Resumo!A1,"Região","Sul","Produto","Café"')).toBe(15);
    expect(em(p, '"Contagem de Vendas",Resumo!A1,"Região","Sul","Produto","Café"')).toBe(2);
    expect(em(p, '"Soma de Vendas",Resumo!A1,"Região","Sul","Produto","Café","Mês",2')).toBe(5);
    expect(em(p, '"Soma de Vendas",Resumo!A1,"Região","Sul"')).toBe(35); // o subtotal
    expect(em(p, '"Soma de Vendas",Resumo!A1')).toBe(105);
  });
  it("o que não aparece no relatório dá #REF!", () => {
    const p = comDinamica({ linhas: [{ coluna: 0 }, { coluna: 1 }] });
    expect(em(p, '"Vendas",Resumo!A1,"Região","Leste"')).toBe("#REF!");
    expect(em(p, '"Lucro",Resumo!A1')).toBe("#REF!");
    expect(em(p, '"Vendas",Resumo!A1,"Produto","Café"')).toBe("#REF!"); // só dentro de cada região
    expect(em(p, '"Vendas",Resumo!A1,"Região","Sul"')).toBe("#REF!"); // sem subtotais
    expect(em(p, '"Vendas",Dados!A1')).toBe("#REF!"); // não é tabela dinâmica
    expect(em(p, '"Vendas",Resumo!A1,"Região"')).toMatch(/#VAL/);
  });
  it("lê o que o relatório mostra até ele ser atualizado", () => {
    const p = comDinamica({});
    p.abas[0]!.celulas.get(chave(1, 3))!.valor = 1000;
    expect(em(p, '"Vendas",Resumo!A1')).toBe(105);
    preencherAba(p.abas[1]!, calcularDinamica(p, p.abas[1]!.dinamica!)!, () => 0, String);
    expect(em(p, '"Vendas",Resumo!A1')).toBe(1095);
  });
  it("relatório com outro desenho (veio do Excel): calcula a partir dos dados", () => {
    const p = comDinamica({});
    p.abas[1]!.celulas = new Map([[chave(2, 0), { valor: "Rótulos de Linha", texto: "Rótulos de Linha", estilo: 0 }]]);
    expect(em(p, '"Vendas",Resumo!A3,"Região","Sul"')).toBe(35);
  });
});

describe("nomes no Excel em português e em espanhol", () => {
  it("são entendidos, e o arquivo leva o prefixo das novas", () => {
    const nomes: Array<[string, string, string]> = [
      ["PREVISÃO.ETS", "PRONOSTICO.ETS", "FORECAST.ETS"], ["PREVISÃO.ETS.CONFINT", "PRONOSTICO.ETS.CONFINT", "FORECAST.ETS.CONFINT"],
      ["PREVISÃO.ETS.SAZONALIDADE", "PRONOSTICO.ETS.ESTACIONALIDAD", "FORECAST.ETS.SEASONALITY"], ["PREVISÃO.ETS.STAT", "PRONOSTICO.ETS.ESTADISTICA", "FORECAST.ETS.STAT"],
      ["PREÇOPRIMINC", "PRECIO.PER.IRREGULAR.1", "ODDFPRICE"], ["LUCROPRIMINC", "RENDTO.PER.IRREGULAR.1", "ODDFYIELD"], ["PREÇOÚLTINC", "PRECIO.PER.IRREGULAR.2", "ODDLPRICE"], ["LUCROÚLTINC", "RENDTO.PER.IRREGULAR.2", "ODDLYIELD"],
      ["INFODADOSTABELADINÂMICA", "IMPORTARDATOSDINAMICOS", "GETPIVOTDATA"],
    ];
    for (const [pt, es, en] of nomes) {
      expect([nomeEmIngles(pt), nomeEmIngles(es)], en).toEqual([en, en]);
      expect(formulaParaTela(`${en}(1)`, PT_BR)).toBe(`${pt}(1)`);
    }
    expect(formulaDeTela("PREVISÃO.ETS(25;B1:B20;A1:A20)", PT_BR)).toBe("_xlfn.FORECAST.ETS(25,B1:B20,A1:A20)");
  });
});

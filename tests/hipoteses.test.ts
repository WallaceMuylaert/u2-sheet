import { describe, expect, it } from "vitest";
import { comandoNovaAba, copiarAba } from "../src/abas";
import { lerCsv } from "../src/csv";
import { inserirLinhas, excluirLinhas } from "../src/edicao";
import { escreverXlsx } from "../src/escrever";
import { recalcular } from "../src/formulas";
import { criarTabelaDeDados, excluirTabelaDeDados, mudancasDoCenario, resolverNaPlanilha, resumoDosCenarios, tabelaDeDadosEm, trocarCenarios } from "../src/hipoteses";
import { chave, type Planilha } from "../src/model";
import { acharEstacao, normalInversa, prever, proximasDatas } from "../src/previsao";
import { resolver, type Problema } from "../src/solver";
import * as est from "../src/estatistica";
import { lerXlsx } from "../src/xlsx";
import { serialDeData } from "../src/datas";
import { strFromU8, unzipSync } from "fflate";

const pos = (ref: string): [number, number] => {
  const m = /^([A-Z])(\d+)$/.exec(ref)!;
  return [Number(m[2]) - 1, m[1]!.charCodeAt(0) - 65];
};
const v = (p: Planilha, ref: string, aba = 0) => p.abas[aba]!.celulas.get(chave(...pos(ref)))?.valor ?? null;
const f = (p: Planilha, ref: string, formula: string): void => {
  const [l, c] = pos(ref);
  const a = p.abas[0]!;
  a.celulas.set(chave(l, c), { valor: null, texto: "", formula, estilo: 0 });
  a.linhas = Math.max(a.linhas, l + 1);
  a.colunas = Math.max(a.colunas, c + 1);
};
const valor = (p: Planilha, ref: string, x: number): void => {
  const k = chave(...pos(ref));
  p.abas[0]!.celulas.set(k, { valor: x, texto: String(x), estilo: 0 });
  recalcular(p, { mudadas: [{ aba: p.abas[0]!, chaves: [k] }] });
};
const i = (de: string, ate: string) => {
  const [[l1, c1], [l2, c2]] = [pos(de), pos(ate)];
  return { l1, c1, l2, c2 };
};

describe("Tabela de dados", () => {
  const nova = (): Planilha => {
    const p = lerCsv("10;;;;\n3;;;1;2\n;;;;\n;;1;;\n;;2;;\n;;5;;");
    f(p, "A3", "A1*A2+1");
    return p;
  };
  it("uma entrada na coluna, com duas fórmulas, e uma na linha", () => {
    const p = nova();
    const a = p.abas[0]!;
    f(p, "D3", "A3");
    f(p, "E3", "A3*2");
    recalcular(p);
    const c = criarTabelaDeDados(p, a, i("C3", "E6"), undefined, "A1");
    if (typeof c === "string") throw new Error(c);
    c.fazer();
    f(p, "F1", "SUM(D4:D6)");
    recalcular(p);
    expect([v(p, "D4"), v(p, "D5"), v(p, "D6"), v(p, "E6")]).toEqual([4, 7, 16, 32]);
    expect(v(p, "F1")).toBe(27); // quem depende dela também anda
    expect([v(p, "A1"), v(p, "A3")]).toEqual([10, 31]);
    // muda junto
    valor(p, "A2", 4);
    expect([v(p, "D6"), v(p, "F1"), v(p, "A3")]).toEqual([21, 35, 41]);
    valor(p, "C6", 100);
    expect(v(p, "D6")).toBe(401);
    c.desfazer();
    recalcular(p);
    expect([v(p, "D4"), a.tabelasDeDados]).toEqual([null, undefined]);

    const q = lerCsv("10;;1;2\n3;;;");
    f(q, "B2", "A1*A2");
    const d = criarTabelaDeDados(q, q.abas[0]!, i("B1", "D2"), "A1", undefined);
    if (typeof d === "string") throw new Error(d);
    d.fazer();
    recalcular(q);
    expect([v(q, "C2"), v(q, "D2")]).toEqual([3, 6]);
  });

  it("duas entradas; vai e volta no .xlsx; anda com as linhas; recusas", () => {
    const p = nova();
    const a = p.abas[0]!;
    f(p, "C2", "A3");
    recalcular(p);
    a.celulas.set("2,2", { valor: 7, texto: "7", estilo: 0 });
    const c = criarTabelaDeDados(p, a, i("C2", "E6"), "A2", "A1");
    if (typeof c === "string") throw new Error(c);
    c.fazer();
    recalcular(p);
    expect([v(p, "D4"), v(p, "E6"), v(p, "E3")]).toEqual([2, 11, 15]);
    expect(tabelaDeDadosEm(p, a, 3, 3)).toBeTruthy();
    expect(tabelaDeDadosEm(p, a, 3, 2)).toBeUndefined();

    const zip = escreverXlsx(p);
    expect(strFromU8(unzipSync(zip)["xl/worksheets/sheet1.xml"]!)).toContain('<f t="dataTable" ref="D3:E6" dt2D="1" dtr="1" r1="A2" r2="A1"/>');
    const q = lerXlsx(zip);
    expect(q.abas[0]!.tabelasDeDados).toEqual([{ ref: "D3:E6", linha: "A2", coluna: "A1" }]);
    expect(v(q, "E6")).toBe(11);
    q.abas[0]!.celulas.set("5,2", { valor: 9, texto: "9", estilo: 0 });
    recalcular(q);
    expect(v(q, "E6")).toBe(19);
    expect(copiarAba(p, a).tabelasDeDados).toEqual(a.tabelasDeDados);

    const ins = inserirLinhas(a, 0, 2, p);
    ins.fazer();
    recalcular(p);
    expect(a.tabelasDeDados).toEqual([{ ref: "D5:E8", linha: "A4", coluna: "A3" }]);
    expect(v(p, "E8")).toBe(11);
    ins.desfazer();
    expect(a.tabelasDeDados![0]!.ref).toBe("D3:E6");
    const exc = excluirLinhas(a, 0, 1, p);
    exc.fazer();
    expect(a.tabelasDeDados).toEqual([]);
    exc.desfazer();
    excluirTabelaDeDados(p, a, a.tabelasDeDados![0]!).fazer();
    expect([a.tabelasDeDados, v(p, "D4")]).toEqual([undefined, null]);

    expect(criarTabelaDeDados(p, a, i("C2", "E6"), undefined, undefined)).toContain("Informe");
    expect(criarTabelaDeDados(p, a, i("C2", "E6"), "D4", undefined)).toContain("dentro");
    expect(criarTabelaDeDados(p, a, i("C2", "E6"), "A3", undefined)).toContain("fórmula");
    expect(criarTabelaDeDados(p, a, i("C3", "E6"), "A2", "A1")).toContain("canto");
  });
});

describe("Cenários", () => {
  it("mostrar, resumo, .xlsx, linhas e desfazer", () => {
    const p = lerCsv("10\n3");
    const a = p.abas[0]!;
    f(p, "A3", "A1*A2");
    recalcular(p);
    const cs = [{ nome: "Bom & melhor", comentario: 'com "aspas"', celulas: [{ ref: "A1", valor: "20.5" }, { ref: "A2", valor: "4" }] }, { nome: "Ruim", celulas: [{ ref: "A1", valor: "1" }] }];
    const c = trocarCenarios(a, "x", cs);
    c.fazer();
    const m = mudancasDoCenario(p, a, cs[0]!);
    expect(m.map((x) => [x.chave, x.depois.valor, x.depois.texto])).toEqual([["0,0", 20.5, "20,5"], ["1,0", 4, "4"]]);
    const r = resumoDosCenarios(p, a, i("A3", "A3"));
    comandoNovaAba(p, 1, r).fazer();
    const linha = (l: number) => [0, 1, 2, 3].map((k) => r.celulas.get(chave(l, k))?.valor ?? null);
    expect([0, 2, 3, 5].map(linha)).toEqual([[null, "Valores atuais", "Bom & melhor", "Ruim"], ["A1", 10, 20.5, 1], ["A2", 3, 4, 3], ["A3", 30, 82, 3]]);
    expect(v(p, "A3")).toBe(30);
    expect(lerXlsx(escreverXlsx(p)).abas[0]!.cenarios).toEqual(cs);
    const ins = inserirLinhas(a, 0, 1, p);
    ins.fazer();
    expect(a.cenarios![0]!.celulas.map((x) => x.ref)).toEqual(["A2", "A3"]);
    ins.desfazer();
    expect(a.cenarios![0]!.celulas[0]!.ref).toBe("A1");
    c.desfazer();
    expect(a.cenarios).toBeUndefined();
  });
});

describe("Solver", () => {
  const prob = (x: Partial<Problema> & { inicio: number[] }): Problema => ({ objetivo: "max", relacoes: [], minimos: x.inicio.map(() => 0), ...x });
  it("linear, inteiro, binário, impossível e sem limite", () => {
    const conta = (x: number[]) => ({ obj: 3 * x[0]! + 5 * x[1]!, g: [x[0]! - 4, 2 * x[1]! - 12, 3 * x[0]! + 2 * x[1]! - 18] });
    expect(resolver(conta, prob({ inicio: [0, 0], relacoes: ["<=", "<=", "<="] }))).toEqual({ x: [2, 6], valor: 36, estado: "otima" });
    expect(resolver(conta, prob({ inicio: [0, 0], relacoes: ["<=", "<=", ">="] })).x).toEqual([4, 6]);
    // mistura: custo mínimo com ≥ e =
    expect(resolver((x) => ({ obj: 2 * x[0]! + 3 * x[1]! + 7, g: [x[0]! + x[1]! - 10, x[0]! - 6] }), prob({ inicio: [1, 1], objetivo: "min", relacoes: ["=", "<="] }))).toEqual({ x: [6, 4], valor: 31, estado: "otima" });
    // inteiros: a relaxação daria 2,25 e 3,75 (41,25)
    expect(resolver((x) => ({ obj: 5 * x[0]! + 8 * x[1]!, g: [x[0]! + x[1]! - 6, 5 * x[0]! + 9 * x[1]! - 45] }), prob({ inicio: [0, 0], relacoes: ["<=", "<="], inteiras: [true, true] }))).toMatchObject({ x: [0, 5], valor: 40, estado: "otima" });
    // mochila, conferida contra a força bruta
    const peso = [12, 7, 11, 8, 9, 6, 7, 3, 5, 10];
    const vale = [24, 13, 23, 15, 16, 11, 12, 5, 9, 19];
    let melhor = 0;
    for (let b = 0; b < 1024; b++) {
      const w = peso.reduce((s, x, k) => s + ((b >> k) & 1) * x, 0);
      if (w <= 35) melhor = Math.max(melhor, vale.reduce((s, x, k) => s + ((b >> k) & 1) * x, 0));
    }
    const m = resolver((x) => ({ obj: x.reduce((s, y, k) => s + y * vale[k]!, 0), g: [x.reduce((s, y, k) => s + y * peso[k]!, -35)] }), prob({ inicio: peso.map(() => 0), relacoes: ["<="], inteiras: peso.map(() => true), maximos: peso.map(() => 1) }));
    expect([m.valor, m.estado]).toEqual([melhor, "otima"]);
    expect(resolver((x) => ({ obj: x[0]!, g: [x[0]! - 1, x[0]! - 2] }), prob({ inicio: [0], relacoes: ["<=", ">="] })).estado).toBe("impossivel");
    expect(resolver((x) => ({ obj: x[0]!, g: [] }), prob({ inicio: [0] })).estado).toBe("semLimite");
    // livre para ser negativa
    expect(resolver((x) => ({ obj: x[0]! + 2, g: [x[0]!] }), { inicio: [5], objetivo: { valor: -8 }, relacoes: ["<="] })).toMatchObject({ x: [-10], valor: -8 });
  });

  it("não linear: Rosenbrock, com restrição, produto e valor certo", () => {
    const r = resolver((x) => ({ obj: (1 - x[0]!) ** 2 + 100 * (x[1]! - x[0]! ** 2) ** 2, g: [] }), { inicio: [-1.2, 1], objetivo: "min", relacoes: [] });
    expect(r.x[0]).toBeCloseTo(1, 4);
    expect(r.x[1]).toBeCloseTo(1, 4);
    // caixa de maior volume com 60 de papelão: cubo de √10
    const c = resolver((x) => ({ obj: x[0]! * x[1]! * x[2]!, g: [2 * (x[0]! * x[1]! + x[1]! * x[2]! + x[0]! * x[2]!) - 60] }), prob({ inicio: [1, 1, 1], relacoes: ["<="] }));
    for (const x of c.x) expect(x).toBeCloseTo(Math.sqrt(10), 3);
    // começa parado em zero, onde o produto não tem inclinação
    expect(resolver((x) => ({ obj: x[0]! * x[1]!, g: [x[0]! + x[1]! - 10] }), prob({ inicio: [0, 0], relacoes: ["<="] })).valor).toBeCloseTo(25, 4);
    expect(resolver((x) => ({ obj: x[0]! ** 2, g: [] }), prob({ inicio: [1], objetivo: { valor: 2 } })).x[0]).toBeCloseTo(Math.SQRT2, 5);
    expect(resolver((x) => ({ obj: x[0]! ** 2, g: [] }), prob({ inicio: [1], objetivo: { valor: -3 } })).estado).toBe("semSolucao");
    // inteiro com curva: o melhor real é 2,6
    expect(resolver((x) => ({ obj: (x[0]! - 2.6) ** 2, g: [] }), prob({ inicio: [0], objetivo: "min", inteiras: [true] })).x).toEqual([3]);
  });

  it("na planilha: intervalos dos dois lados, inteiro, e tudo volta", () => {
    const p = lerCsv("0;0;0\n3;2;4\n1;1;2\n2;0;3\n0;1;1\n;;\n4;5;7");
    f(p, "D2", "SUMPRODUCT(A1:C1,A2:C2)");
    f(p, "E1", "SUMPRODUCT(A1:C1,A3:C3)");
    f(p, "E2", "SUMPRODUCT(A1:C1,A4:C4)");
    f(p, "E3", "SUMPRODUCT(A1:C1,A5:C5)");
    recalcular(p);
    valor(p, "F1", 4);
    valor(p, "F2", 5);
    valor(p, "F3", 7);
    const q = { objetivo: "D2", sentido: "max" as const, variaveis: ["A1:C1"], restricoes: [{ esquerda: "E1:E3", relacao: "<=" as const, direita: "F1:F3" }], naoNegativas: true };
    const s = resolverNaPlanilha(p, p.abas[0]!, q);
    if (typeof s === "string") throw new Error(s);
    expect([s.valor, s.estado]).toEqual([10.5, "otima"]);
    const t = resolverNaPlanilha(p, p.abas[0]!, { ...q, restricoes: [...q.restricoes, { esquerda: "A1:C1", relacao: "int", direita: "" }] });
    expect(t).toMatchObject({ valor: 10, estado: "otima" });
    expect([v(p, "A1"), v(p, "D2")]).toEqual([0, 0]);
    expect(resolverNaPlanilha(p, p.abas[0]!, { ...q, objetivo: "A1" })).toContain("fórmula");
    expect(resolverNaPlanilha(p, p.abas[0]!, { ...q, restricoes: [{ esquerda: "E1:E3", relacao: "<=", direita: "F1:F2" }] })).toContain("lado direito");
    expect(resolverNaPlanilha(p, p.abas[0]!, { ...q, variaveis: ["A1"], restricoes: [{ esquerda: "A1", relacao: "<=", direita: "2,5" }] })).toMatchObject({ x: [2.5], valor: 7.5 });
  });
});

describe("Previsão", () => {
  it("reta, estação, confiança e datas", () => {
    const reta = prever(Array.from({ length: 12 }, (_, k) => 5 + 3 * k), 3, 0.95);
    reta.previsto.forEach((x, k) => expect(x).toBeCloseTo(5 + 3 * (12 + k), 6));
    expect(reta.margem[2]).toBeCloseTo(0, 6);
    const onda = [10, -4, 2, -8];
    const y = Array.from({ length: 24 }, (_, k) => 100 + 2 * k + onda[k % 4]!);
    expect(acharEstacao(y)).toBe(4);
    prever(y, 6, 0.95).previsto.forEach((x, k) => expect(x).toBeCloseTo(100 + 2 * (24 + k) + onda[(24 + k) % 4]!, 3));
    // com ruído: a faixa cresce com a distância e com a confiança
    const r = y.map((x, k) => x + Math.sin(k * 7.3) * 3);
    const [a, b] = [prever(r, 5, 0.95), prever(r, 5, 0.8)];
    expect(a.margem[4]!).toBeGreaterThan(a.margem[0]!);
    expect(a.margem[0]!).toBeGreaterThan(b.margem[0]!);
    expect(normalInversa(0.975)).toBeCloseTo(1.959964, 6);
    expect(normalInversa(0.001)).toBeCloseTo(-3.090232, 6);
    const d = (a: number, m: number, dia: number): number => serialDeData(a, m, dia)!;
    expect(proximasDatas([d(2026, 1, 31), d(2026, 2, 28), d(2026, 3, 31)])!(1)).toBe(d(2026, 4, 30));
    expect(proximasDatas([1, 3, 5])!(2)).toBe(9);
    expect(proximasDatas([1, 3, 4])).toBeNull();
  });
});

describe("Análise de dados", () => {
  const A = { nome: "A", v: [12, 15, 11, 18, 20, 14, 16, 19] };
  const B = { nome: "B", v: [22, 25, 17, 30, 34, 26, 24, 33] };
  const C = { nome: "C", v: [3, 1, 4, 1, 5, 9, 2, 6] };
  const linha = (r: est.Relatorio | null, l: number, esperado: number[], de = 1): void => esperado.forEach((x, k) => expect(r!.linhas[l]![de + k], `${r!.linhas[l]![0]} ${k}`).toBeCloseTo(x, 7));

  it("descritiva, correlação, covariância e regressão, iguais às do SciPy", () => {
    const d = est.descritiva([A, { nome: "D", v: [2, 2, 3] }]);
    linha(d, 7, [-1.312808884537092]);
    linha(d, 8, [-0.08594027447512011]);
    linha(d, 14, [2.715919372123146]);
    expect(d.linhas[4]).toEqual(["Modo", "#N/A", 2]);
    linha(est.matrizDe([A, B], "correlacao"), 2, [0.9524992523080282, 1]);
    linha(est.matrizDe([A, B], "covariancia"), 2, [15.515625, 28.734375]);
    const r = est.regressao(B, [A, C]);
    linha(r, 2, [0.941245282006211]);
    linha(r, 8, [40.049774475375365, 0.0008367714717912183], 4);
    linha(r, 14, [1.67695065, 0.19122964], 1);
    linha(r, 15, [0.38443321, 0.2260366], 1);
    linha(r, 15, [0.1497307, -0.19661237], 4);
    expect(est.regressao(B, [A, { nome: "2A", v: A.v.map((x) => 2 * x + 1) }])).toBeNull();
    expect(est.regressao({ nome: "y", v: [1, 2] }, [{ nome: "x", v: [1, 2] }])).toBeNull();
  });

  it("anova e testes t e F, iguais aos do SciPy", () => {
    linha(est.anova([A, B, C]), 6, [59.66070802663867, 2.1802235583150454e-9, 3.4668001115424154], 4);
    const t = (tipo: est.TipoT): est.Relatorio => est.testeT(A, B, tipo);
    linha(t("par"), 5, [-10.798314850179338]);
    linha(t("par"), 8, [1.2866662895208396e-5]);
    linha(t("iguais"), 8, [0.00040027484614929744]);
    expect(t("diferentes").linhas[4]![1]).toBe(11); // o Excel arredonda os graus de liberdade
    linha(est.testeF(A, B), 6, [0.078649357751187]);
    linha(est.testeF(A, B), 7, [0.26405822628038605]);
    linha(est.testeF(B, A), 7, [3.7870435399280677]);
  });

  it("média móvel, suavização, ordem, amostra e sorteio", () => {
    expect(est.mediaMovel({ nome: "x", v: [1, 2, 3, 7] }, 3).linhas.map((l) => l[1])).toEqual(["Média móvel", "#N/A", "#N/A", 2, 4]);
    expect(est.suavizar({ nome: "x", v: [10, 20, 30] }, 0.5).linhas.map((l) => l[1])).toEqual(["Suavização exponencial", "#N/A", 10, 15]);
    expect(est.ordemEPercentil([{ nome: "x", v: [5, 9, 5, 1] }]).linhas.slice(1)).toEqual([[2, 9, 1, 1], [1, 5, 2, 1 / 3], [3, 5, 2, 1 / 3], [4, 1, 4, 0]]);
    expect(est.amostra({ nome: "x", v: [1, 2, 3, 4, 5] }, "periodica", 2).linhas.slice(1)).toEqual([[2], [4]]);
    const n = est.aleatorios(1, 4000, "normal", 50, 2).linhas.map((l) => l[0] as number);
    expect(Math.abs(est.media(n) - 50)).toBeLessThan(0.3);
    expect(Math.sqrt(est.variancia(n))).toBeCloseTo(2, 0);
    expect(est.aleatorios(2, 50, "uniforme", 3, 4).linhas.flat().every((x) => (x as number) >= 3 && (x as number) < 4)).toBe(true);
  });
});

import { describe, expect, it } from "vitest";
import { lerArquivo } from "../src/arquivo";
import { biff, ole, rec, workbookComFormulas } from "./biff";

// ---- fórmulas do .xls (BIFF8): ptgs montados à mão, como no teste do .xlsb
const { u16, u32, f64, celula } = biff;
const ref = (l: number, c: number, rel = true): number[] => [...u16(l), ...u16(c | (rel ? 0xc000 : 0))];
const area = (l1: number, c1: number, l2: number, c2: number): number[] => [...u16(l1), ...u16(l2), ...u16(c1 | 0xc000), ...u16(c2 | 0xc000)];
const form = (l: number, c: number, v: number, rgce: number[]): number[] => rec(0x0006, [...celula(l, c, 0), ...f64(v), ...u16(0), ...u32(0), ...u16(rgce.length), ...rgce]);
const num = (l: number, c: number, n: number): number[] => rec(0x0203, [...celula(l, c, 0), ...f64(n)]);
const funcVar = (n: number, idx: number): number[] => [0x42, n, ...u16(idx)];
const ler = (cels: number[][]) => lerArquivo(ole(workbookComFormulas(cels)), { nome: "f.xls" });
const f = (p: ReturnType<typeof ler>, l: number, c: number) => p.abas[0]!.celulas.get(`${l},${c}`)?.formula;

describe("xls: fórmulas", () => {
  it("operadores, referências, função, outra aba e texto", () => {
    const p = ler([
      num(0, 0, 5), num(0, 1, 7),
      form(0, 2, 19, [0x44, ...ref(0, 0), 0x44, ...ref(0, 1), 0x1e, ...u16(2), 0x05, 0x03]),
      form(0, 3, 12, [0x45, ...area(0, 0, 0, 1), ...funcVar(1, 4)]),
      form(0, 4, 9, [0x44, ...ref(0, 0, false), 0x15, 0x17, 2, 0, 0x6f, 0x6b, 0x08]),
      form(0, 5, 9, [0x3a, ...u16(1), ...ref(0, 0)]),
      form(0, 6, 1, [0x45, ...area(0, 0, 3, 0), 0x19, 0x10, ...u16(0)]),
    ]);
    expect(f(p, 0, 2)).toBe("A1+B1*2");
    expect(f(p, 0, 3)).toBe("SUM(A1:B1)");
    expect(f(p, 0, 4)).toBe('($A$1)&"ok"');
    expect(f(p, 0, 5)).toBe("'Minha aba'!A1");
    expect(f(p, 0, 6)).toBe("SUM(A1:A4)");
    expect(p.abas[0]!.celulas.get("0,2")?.valor).toBe(19);
  });
  it("fórmula compartilhada e o que não conhecemos", () => {
    const p = ler([
      num(0, 0, 1), num(1, 0, 2),
      form(0, 2, 2, [0x01, ...u16(0), ...u16(2)]),
      rec(0x04bc, [...u16(0), ...u16(1), 2, 2, 0, 0, ...u16(9), 0x2c, ...u16(0), ...u16(0xc0fe), 0x1e, ...u16(2), 0x05]), // C1:C2 = (2 colunas à esquerda)*2
      form(1, 2, 4, [0x01, ...u16(1), ...u16(2)]),
      form(2, 2, 3, [0x43, ...u32(1)]), // nome definido
      form(3, 2, 3, [0x44, ...ref(0, 0), ...funcVar(1, 255)]), // função do usuário
    ]);
    expect(f(p, 0, 2)).toBe("A1*2");
    expect(f(p, 1, 2)).toBe("A2*2");
    expect(f(p, 2, 2)).toBeUndefined();
    expect(f(p, 3, 2)).toBeUndefined();
    expect(p.abas[0]!.celulas.get("2,2")?.valor).toBe(3);
  });
  it("nomes definidos: lê os globais e os de aba, ignora os embutidos, e a fórmula que usa o nome fica com o nome", () => {
    const area3d = (l1: number, c1: number, l2: number, c2: number): number[] => [0x3b, ...u16(0), ...u16(l1), ...u16(l2), ...u16(c1), ...u16(c2)];
    const ref3d = (l: number, c: number): number[] => [0x3a, ...u16(0), ...u16(l), ...u16(c)];
    const nome = (n: string, itab: number, rgce: number[], embutido = false): number[] =>
      rec(0x0018, [...u16(embutido ? 0x20 : 0), 0, n.length, ...u16(rgce.length), ...u16(0), ...u16(itab), ...u32(0), 0, ...[...n].map((c) => c.charCodeAt(0)), ...rgce]);
    const nomes = [
      nome("Taxa", 0, area3d(0, 0, 4, 0)),
      nome("\u0006", 1, area3d(0, 0, 9, 3), true), // área de impressão: embutido
      nome("Local", 1, ref3d(0, 1)),
    ];
    const pn = lerArquivo(ole(workbookComFormulas([
      form(0, 0, 6, [0x43, ...u16(1), ...u16(0), ...funcVar(1, 4)]), // SUM(Taxa)
      form(0, 1, 4, [0x43, ...u16(3), ...u16(0), 0x1e, ...u16(2), 0x05]), // Local*2
      form(0, 2, 1, [0x43, ...u16(2), ...u16(0)]), // o nome número 2 é embutido
    ], nomes)), { nome: "n.xls" });
    expect(pn.nomes).toEqual([{ nome: "Taxa", ref: "Dados!$A$1:$A$5" }]);
    expect(pn.abas[0]!.nomes).toEqual([{ nome: "Local", ref: "Dados!$B$1" }]);
    expect(f(pn, 0, 0)).toBe("SUM(Taxa)");
    expect(f(pn, 0, 1)).toBe("Local*2");
    expect(f(pn, 0, 2)).toBeUndefined();
  });
});

describe("xls: formatação condicional e validação de dados", () => {
  const sq = (l1: number, l2: number, c1: number, c2: number): number[] => [...u16(1), ...u16(l1), ...u16(l2), ...u16(c1), ...u16(c2)];
  const condfmt = rec(0x01b0, [...u16(2), ...u16(0), ...u16(0), ...u16(9), ...u16(0), ...u16(0), ...sq(0, 9, 0, 0)]);
  // fonte (118 bytes): negrito (bls 700, blsNinch 0), cor 10 (vermelho da paleta); itálico e sublinhado "não mexe"
  const fonte = (): number[] => {
    const b = new Array(118).fill(0);
    const pos = (o: number, bytes: number[]) => bytes.forEach((x, i) => (b[o + i] = x));
    pos(72, u16(700));
    pos(80, u32(10));
    pos(88, u32(0x82)); // itálico e tachado: sem mudança
    pos(96, u32(1)); // sublinhado: sem mudança
    pos(100, u32(0));
    return b;
  };
  const padrao = (fundo: number): number[] => [...u16(1 << 10), ...u16((fundo << 7) | 64)];
  const cf = (tipo: number, op: number, f1: number[], comFonte: boolean, fundo?: number): number[] => {
    const flags = (comFonte ? 1 << 26 : 0) | (fundo !== undefined ? 1 << 29 : 0);
    return rec(0x01b1, [tipo, op, ...u16(f1.length), ...u16(0), ...u32(flags), ...u16(0), ...(comFonte ? fonte() : []), ...(fundo !== undefined ? padrao(fundo) : []), ...f1]);
  };
  const texto = (t: string): number[] => [...u16(t.length), 0, ...[...t].map((c) => c.charCodeAt(0))];
  const dv = (f: number, f1: number[], intervalo: number[], textos = ["\u0000", "\u0000", "\u0000", "\u0000"]): number[] =>
    rec(0x01be, [...u32(f), ...textos.flatMap(texto), ...u16(f1.length), ...u16(0), ...f1, ...u16(0), ...u16(0), ...intervalo]);
  const lista = [0x17, 7, 0, ..."Sim\u0000Não".split("").map((c) => c.charCodeAt(0))];
  const p = ler([
    num(0, 0, 1),
    condfmt,
    cf(1, 5, [0x1e, ...u16(5)], true, 13), // maior que 5: negrito, vermelho, fundo amarelo
    cf(2, 0, [0x44, ...ref(0, 0), 0x1e, ...u16(3), 0x0d], false, 13), // fórmula A1>3
    dv(3 | 0x100 | 0x80000, lista, sq(1, 9, 1, 1), ["\u0000", "Ops", "\u0000", "Escolha"]),
    dv(1 | 0x40000 | (6 << 20), [0x1e, ...u16(10)], sq(1, 9, 2, 2), ["Idade", "\u0000", "Maior ou igual a 10", "\u0000"]),
  ]);
  const aba = p.abas[0]!;

  it("regras por valor e por fórmula, com o estilo (negrito, cor, fundo)", () => {
    expect(aba.condicionais!.map((r) => [r.tipo, r.operador ?? null, r.formulas])).toEqual([["cellIs", "greaterThan", ["5"]], ["expression", null, ["A1>3"]]]);
    expect(aba.condicionais![0]!.estilo).toEqual({ negrito: true, cor: "#FF0000", fundo: "#FFFF00" });
    expect(aba.condicionais![0]!.intervalos).toEqual([{ l1: 0, l2: 9, c1: 0, c2: 0 }]);
  });

  it("validação: lista digitada e número inteiro com operador e mensagens", () => {
    expect(aba.validacoes![0]).toMatchObject({ tipo: "list", formula1: '"Sim,Não"', permitirVazio: true, mostrarErro: true, tituloErro: "Ops", mensagemErro: "Escolha", intervalos: [{ l1: 1, l2: 9, c1: 1, c2: 1 }] });
    expect(aba.validacoes![1]).toMatchObject({ tipo: "whole", operador: "greaterThanOrEqual", formula1: "10", mostrarEntrada: true, tituloEntrada: "Idade", mensagemEntrada: "Maior ou igual a 10" });
  });

  it("registro cortado não impede abrir", () => {
    const q = ler([num(0, 0, 1), rec(0x01b0, [1]), rec(0x01b1, [1, 2, 3]), rec(0x01be, [1, 2])]);
    expect(q.abas[0]!.condicionais).toBeUndefined();
    expect(q.abas[0]!.validacoes).toBeUndefined();
    expect(q.abas[0]!.celulas.get("0,0")?.valor).toBe(1);
  });
});

describe("xls mal formado", () => {
  it("PALETTE curto não impede abrir (lê só as cores inteiras)", () => {
    // diz que tem 56 cores, mas só traz uma e meia
    const paletaCurta = rec(0x0092, [...u16(56), 255, 0, 0, 0, 0, 255]);
    const p = lerArquivo(ole(workbookComFormulas([num(0, 0, 7)], [paletaCurta])), { nome: "p.xls" });
    expect(p.abas[0]!.celulas.get("0,0")?.valor).toBe(7);
  });
});

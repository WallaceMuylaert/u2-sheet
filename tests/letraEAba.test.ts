import { describe, expect, it } from "vitest";
import { comandoCorDaAba, comandoRenomearAba, corDaAba } from "../src/abas";
import { lerCsv } from "../src/csv";
import { inserirLinhas, estiloDerivado, mudancaEstilo } from "../src/edicao";
import { escreverOds } from "../src/escreverOds";
import { escreverXls } from "../src/escreverXls";
import { escreverXlsb } from "../src/escreverXlsb";
import { escreverXlsx } from "../src/escrever";
import type { Planilha } from "../src/model";
import { lerOds } from "../src/ods";
import { Passos } from "../src/passos";
import { recalcular } from "../src/formulas";
import { EN_US, PT_BR } from "../src/numfmt";
import { lerXls } from "../src/xls";
import { lerXlsb } from "../src/xlsb";
import { lerXlsx } from "../src/xlsx";

const comLetras = (): Planilha => {
  const p = lerCsv("m2;H2O;total;normal");
  const a = p.abas[0]!;
  for (const [c, ajuste] of [[0, { posicao: "sobrescrito" }], [1, { posicao: "subscrito" }], [2, { sublinhado: true, sublinhadoDuplo: true }], [3, { sublinhado: true }]] as const) {
    const m = mudancaEstilo(p, a, 0, c, ajuste);
    a.celulas.set(m.chave, m.depois!);
  }
  return p;
};
const letras = (p: Planilha) => [0, 1, 2, 3].map((c) => {
  const e = p.estilos[p.abas[0]!.celulas.get(`0,${c}`)!.estilo]!;
  return [e.posicao, e.sublinhado, e.sublinhadoDuplo];
});

describe("sobrescrito, subscrito e sublinhado duplo", () => {
  const certo = [["sobrescrito", false, undefined], ["subscrito", false, undefined], [undefined, true, true], [undefined, true, undefined]];
  it("vão e voltam em .xlsx, .xlsb, .xls e .ods", () => {
    expect(letras(lerXlsx(escreverXlsx(comLetras())))).toEqual(certo);
    expect(letras(lerXlsb(escreverXlsb(comLetras())))).toEqual(certo);
    expect(letras(lerXls(escreverXls(comLetras())))).toEqual(certo);
    expect(letras(lerOds(escreverOds(comLetras())))).toEqual(certo);
  });
  it("tirar o sublinhado tira o traço duplo", () => {
    const p = comLetras();
    const i = estiloDerivado(p, p.abas[0]!.celulas.get("0,2")!.estilo, { sublinhado: false });
    expect(p.estilos[i]!.sublinhadoDuplo).toBeUndefined();
  });
});

describe("cor da aba", () => {
  it("põe, desfaz, grava e lê (inclusive cor do tema)", () => {
    const p = lerCsv("a");
    const a = p.abas[0]!;
    const c = comandoCorDaAba(a, "#ff8800");
    c.fazer();
    expect(corDaAba(p, a)).toBe("#FF8800");
    const v = lerXlsx(escreverXlsx(p));
    expect(corDaAba(v, v.abas[0]!)).toBe("#FF8800");
    c.desfazer();
    expect(corDaAba(p, a)).toBeNull();
    a.preservado = { corAba: '<tabColor theme="4"/>' };
    expect(corDaAba(p, a)).toMatch(/^#[0-9A-F]{6}$/);
  });
});

describe("avaliar fórmula, passo a passo", () => {
  const passos = (f: string, regiao = EN_US): string[] => {
    const p = lerCsv("2,3,x\n4,5,0", { separador: "," } as never);
    const a = p.abas[0]!;
    a.celulas.set("0,3", { valor: null, texto: "", estilo: 0, formula: f });
    recalcular(p, { regiao });
    const x = new Passos(p, 0, 0, 3, f, regiao);
    const out: string[] = [];
    for (let i = 0; i < 30; i++) {
      const t = x.texto;
      out.push(`${t.antes}[${t.alvo}]${t.depois}`);
      if (x.acabou) break;
      x.avancar();
    }
    return out;
  };
  it("resolve de dentro para fora e deixa intervalo escrito dentro da função", () => {
    expect(passos("SUM(A1:B1)*(A2+1)")).toEqual(["[SUM(A1:B1)]*(A2+1)", "5*([A2]+1)", "5*[(4+1)]", "[5*5]", "25[]"]);
  });
  it("SE só resolve o lado escolhido", () => {
    expect(passos("IF(A1>1,B1*2,1/0)")).toEqual(["IF([A1]>1,B1*2,1/0)", "IF([2>1],B1*2,1/0)", "IF(TRUE,[B1]*2,1/0)", "IF(TRUE,[3*2],1/0)", "[IF(TRUE,6,1/0)]", "6[]"]);
  });
  it("função que usa a referência não a perde; erro aparece como erro", () => {
    expect(passos("ROW(A2)+1")).toEqual(["[ROW(A2)]+1", "[2+1]", "3[]"]);
    expect(passos("A1/C2").at(-1)).toBe("#DIV/0![]");
  });
  it("em português, com ponto e vírgula", () => {
    expect(passos("SUM(A1,1.5)", PT_BR)).toEqual(["SOMA([A1];1,5)", "[SOMA(2;1,5)]", "3,5[]"]);
  });
});

describe("janela de inspeção", () => {
  it("a célula acompanhada anda com as linhas e com o nome da aba, e o desfazer volta", () => {
    const p = lerCsv("1\n2\n3");
    const a = p.abas[0]!;
    a.nome = "Dados";
    p.inspecao = [{ nome: "", ref: "Dados!$A$3" }];
    const c = inserirLinhas(a, 1, 2, p);
    c.fazer();
    expect(p.inspecao[0]!.ref).toBe("Dados!$A$5");
    const r = comandoRenomearAba(p, a, "Outra");
    r.fazer();
    expect(p.inspecao[0]!.ref).toBe("Outra!$A$5");
    r.desfazer();
    c.desfazer();
    expect(p.inspecao[0]!.ref).toBe("Dados!$A$3");
  });
});

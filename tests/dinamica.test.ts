import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { calcularDinamica } from "../src/dinamica";

const dados = () => lerCsv("Setor;Mês;Valor\nPS;Jan;10\nPG;Jan;5\nPS;Fev;7\nps;Jan;3\n;Fev;1\nPG;Fev;x");

describe("tabela dinâmica", () => {
  const area = { l1: 0, c1: 0, l2: 6, c2: 2 };
  it("soma por um campo, maiúsculas juntas, vazio no fim, total geral", () => {
    const p = dados();
    const r = calcularDinamica(p, { origem: p.abas[0]!.nome, intervalo: area, linhas: 0, valores: 2, resumo: "soma" })!;
    expect(r.celulas).toEqual([["Setor", "Soma de Valor"], ["PG", 5], ["PS", 20], ["(vazio)", 1], ["Total geral", 26]]);
  });

  it("linhas × colunas com contagem (texto também conta)", () => {
    const p = dados();
    const r = calcularDinamica(p, { origem: p.abas[0]!.nome, intervalo: area, linhas: 0, colunas: 1, valores: 2, resumo: "contagem" })!;
    expect(r.celulas[1]).toEqual(["Setor \\ Mês", "Fev", "Jan", "Total geral"]);
    expect(r.celulas.slice(2)).toEqual([["PG", 1, 1, 2], ["PS", 1, 2, 3], ["(vazio)", 1, null, 1], ["Total geral", 3, 3, 6]]);
  });

  it("média, máximo e mínimo ignoram texto", () => {
    const p = dados();
    const def = { origem: p.abas[0]!.nome, intervalo: area, linhas: 0, valores: 2 } as const;
    expect(calcularDinamica(p, { ...def, resumo: "media" })!.celulas[1]).toEqual(["PG", 5]);
    expect(calcularDinamica(p, { ...def, resumo: "maximo" })!.celulas[2]).toEqual(["PS", 10]);
    expect(calcularDinamica(p, { ...def, resumo: "minimo" })!.celulas.at(-1)).toEqual(["Total geral", 1]);
  });
});

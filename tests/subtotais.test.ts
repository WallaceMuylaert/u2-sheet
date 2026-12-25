import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { comandoCelulas, mudancaTexto } from "../src/edicao";
import { recalcular } from "../src/formulas";
import { chave } from "../src/model";
import { PT_BR } from "../src/numfmt";
import { comandoSubtotais } from "../src/subtotais";

function montar(csv: string) {
  const p = lerCsv(csv);
  const aba = p.abas[0]!;
  const poe = (l: number, c: number, t: string): void => {
    comandoCelulas("x", [mudancaTexto(p, aba, l, c, t, PT_BR)]).fazer();
    recalcular(p);
  };
  const v = (l: number, c: number) => aba.celulas.get(chave(l, c))?.valor ?? null;
  const coluna = (c: number, n: number) => Array.from({ length: n }, (_, l) => v(l, c));
  return { p, aba, poe, v, coluna };
}

describe("SUBTOTAL ignora outros subtotais e linhas ocultas", () => {
  it("células com SUBTOTAL dentro do intervalo não contam (o total geral não soma em dobro)", () => {
    const { poe, v } = montar("1\n2\n0\n4");
    poe(2, 0, "=SUBTOTAL(9;A1:A2)");
    poe(5, 0, "=SUBTOTAL(9;A1:A4)");
    expect(v(2, 0)).toBe(3);
    expect(v(5, 0)).toBe(7);
  });

  it("101 a 111 ignoram linha ocultada à mão; 1 a 11 contam com ela", () => {
    const { aba, poe, v } = montar("1\n2\n3\n4");
    aba.ocultaLinhas.add(1);
    poe(5, 0, "=SUBTOTAL(9;A1:A4)");
    poe(6, 0, "=SUBTOTAL(109;A1:A4)");
    expect(v(5, 0)).toBe(10);
    expect(v(6, 0)).toBe(8);
  });

  it("linha escondida pelo filtro fica fora em todos os códigos", () => {
    const { aba, poe, v } = montar("Valor\n1\n2\n3");
    aba.filtro = { intervalo: { l1: 0, c1: 0, l2: 3, c2: 0 }, colunas: new Map() };
    aba.ocultaLinhas.add(2);
    poe(5, 0, "=SUBTOTAL(9;A2:A4)");
    expect(v(5, 0)).toBe(4);
  });
});

describe("Dados → Subtotal", () => {
  const dados = "Região;Valor\nNorte;5\nNorte;3\nSul;10\nSul;7\nSul;1";

  it("grupo de data leva o nome como aparece na célula, não o número de série", () => {
    const { p, aba, poe, coluna } = montar("Dia;Valor\nx;5\nx;3");
    poe(1, 0, "15/03/2023");
    poe(2, 0, "15/03/2023");
    comandoSubtotais(p, aba, { l1: 0, c1: 0, l2: 2, c2: 1 }, { porColuna: 0, funcao: 9, colunas: [1] }, PT_BR)!.fazer();
    expect(coluna(0, 5)[3]).toBe("Total 15/03/2023");
  });

  it("insere o total de cada grupo e o total geral, com SUBTOTAL", () => {
    const { p, aba, coluna } = montar(dados);
    const cmd = comandoSubtotais(p, aba, { l1: 0, c1: 0, l2: 5, c2: 1 }, { porColuna: 0, funcao: 9, colunas: [1] }, PT_BR)!;
    cmd.fazer();
    recalcular(p);
    expect(coluna(0, 9)).toEqual(["Região", "Norte", "Norte", "Total Norte", "Sul", "Sul", "Sul", "Total Sul", "Total Geral"]);
    expect(coluna(1, 9)).toEqual(["Valor", 5, 3, 8, 10, 7, 1, 18, 26]);
    expect(aba.celulas.get(chave(3, 1))?.formula).toBe("SUBTOTAL(9,B2:B3)");
    expect(aba.celulas.get(chave(8, 1))?.formula).toBe("SUBTOTAL(9,B2:B8)");
  });

  it("desfazer volta exatamente como estava; refazer repete", () => {
    const { p, aba, coluna } = montar(dados);
    const cmd = comandoSubtotais(p, aba, { l1: 0, c1: 0, l2: 5, c2: 1 }, { porColuna: 0, funcao: 9, colunas: [1] }, PT_BR)!;
    cmd.fazer();
    cmd.desfazer();
    recalcular(p);
    expect(coluna(0, 9)).toEqual(["Região", "Norte", "Norte", "Sul", "Sul", "Sul", null, null, null]);
    cmd.fazer();
    recalcular(p);
    expect(coluna(1, 9)).toEqual(["Valor", 5, 3, 8, 10, 7, 1, 18, 26]);
  });

  it("contagem (3) e média (1) também; sem linhas de dados não faz nada", () => {
    const { p, aba, v } = montar(dados);
    comandoSubtotais(p, aba, { l1: 0, c1: 0, l2: 5, c2: 1 }, { porColuna: 0, funcao: 1, colunas: [1] }, PT_BR)!.fazer();
    recalcular(p);
    expect(v(3, 1)).toBe(4);
    expect(v(8, 1)).toBe(5.2);
    expect(comandoSubtotais(p, aba, { l1: 0, c1: 0, l2: 0, c2: 1 }, { porColuna: 0, funcao: 9, colunas: [1] }, PT_BR)).toBeNull();
  });
});

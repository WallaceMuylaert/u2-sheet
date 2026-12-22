import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { dependentesDe, precedentesDe } from "../src/dependencias";
import { analisar } from "../src/formulas";
import { chave } from "../src/model";

const arvore = (f: string) => analisar(f);

describe("auditoria de fórmulas", () => {
  const montar = () => {
    const p = lerCsv("1;2\n3;4");
    const outra = { ...p.abas[0]!, nome: "Outra", celulas: new Map(p.abas[0]!.celulas) };
    p.abas.push(outra);
    p.abas[0]!.celulas.set(chave(2, 0), { valor: 0, texto: "", estilo: 0, formula: "SUM(A1:B2)+Outra!A1" });
    outra.celulas.set(chave(5, 5), { valor: 0, texto: "", estilo: 0, formula: "Sheet1!A3*2" });
    p.abas[0]!.nome = "Sheet1";
    return p;
  };

  it("precedentes: intervalos da própria aba e de outra", () => {
    const p = montar();
    expect(precedentesDe(p, 0, p.abas[0]!.celulas.get(chave(2, 0)), arvore)).toEqual([
      { ai: 0, l1: 0, c1: 0, l2: 1, c2: 1 },
      { ai: 1, l1: 0, c1: 0, l2: 0, c2: 0 },
    ]);
    expect(precedentesDe(p, 0, p.abas[0]!.celulas.get(chave(0, 0)), arvore)).toEqual([]);
  });

  it("dependentes: quem lê a célula, mesmo dentro de um intervalo ou em outra aba", () => {
    const p = montar();
    expect(dependentesDe(p, 0, 1, 1, arvore)).toEqual([{ ai: 0, l: 2, c: 0 }]);
    expect(dependentesDe(p, 0, 2, 0, arvore)).toEqual([{ ai: 1, l: 5, c: 5 }]);
    expect(dependentesDe(p, 0, 5, 5, arvore)).toEqual([]);
  });
});

import { describe, expect, it } from "vitest";
import { aprenderPadrao, preencherComPadrao } from "../src/relampago";

const linhas = [["Ana Maria Souza"], ["Bruno Lima"], ["carla dias"], ["Diego Alves Prado"]];

function preencher(exemplos: string[], fontes: string[][] = linhas): Array<string | null> {
  const p = aprenderPadrao(fontes.slice(0, exemplos.length), exemplos);
  return p ? fontes.map((f) => preencherComPadrao(p, f)) : [];
}

describe("preenchimento relâmpago", () => {
  it("primeira palavra e última palavra (contando do fim, para nomes com tamanhos diferentes)", () => {
    expect(preencher(["Ana"])).toEqual(["Ana", "Bruno", "carla", "Diego"]);
    expect(preencher(["Souza", "Lima"])).toEqual(["Souza", "Lima", "dias", "Prado"]);
  });

  it("junta partes com separadores e muda maiúsculas", () => {
    expect(preencher(["Souza, Ana", "Lima, Bruno"])).toEqual(["Souza, Ana", "Lima, Bruno", "dias, carla", "Prado, Diego"]);
    expect(preencher(["ana.souza", "bruno.lima"])).toEqual(["ana.souza", "bruno.lima", "carla.dias", "diego.prado"]);
    expect(preencher(["ANA"])).toEqual(["ANA", "BRUNO", "CARLA", "DIEGO"]);
    expect(preencher(["Ana", "Bruno", "Carla"])).toEqual(["Ana", "Bruno", "Carla", "Diego"]);
  });

  it("iniciais", () => {
    expect(preencher(["A. Souza", "B. Lima"])).toEqual(["A. Souza", "B. Lima", "c. dias", "D. Prado"]);
  });

  it("e-mail e números de várias colunas", () => {
    const fontes = [["ana@pge.rj.gov.br", "2026"], ["bruno@pge.rj.gov.br", "2025"]];
    expect(preencher(["ana-2026"], fontes)).toEqual(["ana-2026", "bruno-2025"]);
  });

  it("sem padrão que explique todos os exemplos, não inventa", () => {
    expect(aprenderPadrao([["Ana Souza"], ["Bruno Lima"]], ["Souza", "Pedro"])).toBeNull();
    expect(aprenderPadrao([["Ana Souza"]], ["Xyz"])).toBeNull();
  });
});

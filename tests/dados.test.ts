import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { comandoCelulas, dividirTexto, mudancasRemoverDuplicados, mudancasTextoParaColunas } from "../src/edicao";
import { chave } from "../src/model";

const texto = (a: ReturnType<typeof lerCsv>["abas"][number], l: number, c: number) => a.celulas.get(chave(l, c))?.texto ?? "";
const valor = (a: ReturnType<typeof lerCsv>["abas"][number], l: number, c: number) => a.celulas.get(chave(l, c))?.valor ?? null;

describe("remover duplicados", () => {
  const base = () => lerCsv("Nome;Setor;X\nAna;PS;1\nana;PS;2\nBia;PG;3\nAna;PG;4\nBia;PG;5\nZé;PS;6").abas[0]!;
  const area = { l1: 1, c1: 0, l2: 6, c2: 1 };

  it("todas as colunas: mantém a primeira, sobe as outras e limpa o fim", () => {
    const a = base();
    const { mudancas, removidas } = mudancasRemoverDuplicados(a, area, [0, 1]);
    expect(removidas).toBe(2); // "ana;PS" (maiúsculas não contam) e a 2ª "Bia;PG"
    const cmd = comandoCelulas("", mudancas);
    cmd.fazer();
    expect([1, 2, 3, 4, 5, 6].map((l) => texto(a, l, 0))).toEqual(["Ana", "Bia", "Ana", "Zé", "", ""]);
    expect([1, 2, 3, 4].map((l) => texto(a, l, 1))).toEqual(["PS", "PG", "PG", "PS"]);
    // a coluna C está fora do intervalo e não se mexe
    expect([1, 2, 3, 4, 5, 6].map((l) => texto(a, l, 2))).toEqual(["1", "2", "3", "4", "5", "6"]);
    cmd.desfazer();
    expect(texto(a, 2, 0)).toBe("ana");
  });

  it("por uma coluna só", () => {
    const a = base();
    const { removidas } = mudancasRemoverDuplicados(a, area, [1]);
    expect(removidas).toBe(4);
  });

  it("sem duplicados não muda nada", () => {
    const a = base();
    const r = mudancasRemoverDuplicados(a, { l1: 1, c1: 2, l2: 6, c2: 2 }, [2]);
    expect(r).toEqual({ mudancas: [], removidas: 0 });
  });

  it("nota e link acompanham a linha", () => {
    const a = base();
    a.comentarios = new Map([[chave(6, 0), { autor: "", texto: "nota do Zé" } as never]]);
    comandoCelulas("", mudancasRemoverDuplicados(a, area, [0, 1]).mudancas).fazer();
    expect(a.comentarios.get(chave(4, 0))).toBeTruthy();
    expect(a.comentarios.get(chave(6, 0))).toBeUndefined();
  });
});

describe("texto para colunas", () => {
  it("divide e respeita aspas e separadores seguidos", () => {
    expect(dividirTexto('a;"b;c";d', [";"], false)).toEqual(["a", "b;c", "d"]);
    expect(dividirTexto("a  b", [" "], false)).toEqual(["a", "", "b"]);
    expect(dividirTexto("a  b", [" "], true)).toEqual(["a", "b"]);
    expect(dividirTexto("a,b;c", [",", ";"], false)).toEqual(["a", "b", "c"]);
  });

  it("as partes viram número quando parecem número", () => {
    const p = lerCsv("x\tSaldo\nAna-10-2,5\tfica\nBia-3");
    const a = p.abas[0]!;
    const r = mudancasTextoParaColunas(p, a, { l1: 1, c1: 0, l2: 2, c2: 0 }, ["-"], false);
    expect(r.ocupadas).toBe(1); // "fica" em B2
    expect(r.colunas).toBe(3);
    comandoCelulas("", r.mudancas).fazer();
    expect(valor(a, 1, 0)).toBe("Ana");
    expect(valor(a, 1, 1)).toBe(10);
    expect(valor(a, 1, 2)).toBe(2.5);
    expect(valor(a, 2, 1)).toBe(3);
  });
});

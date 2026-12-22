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

describe("filtro por condição criado pela tela", async () => {
  const { xmlCondicao, aplicarFiltro, lerCondicao } = await import("../src/filtro");
  const montar = () => {
    const a = lerCsv("Nome;Valor\nAna;10\nBia;2,5\nCaio;30\nana maria;4").abas[0]!;
    const f = { intervalo: { l1: 0, c1: 0, l2: 4, c2: 1 }, colunas: new Map<number, Set<string>>() };
    return { a, f };
  };
  const visiveis = (a: ReturnType<typeof montar>["a"]) => [1, 2, 3, 4].filter((l) => !a.ocultaLinhas.has(l));

  it("maior que, com vírgula decimal", () => {
    const { a, f } = montar();
    const xml = xmlCondicao(a, f, 1, "maior", "3,5")!;
    expect(xml).toBe('<customFilters><customFilter operator="greaterThan" val="3.5"/></customFilters>');
    aplicarFiltro(a, { ...f, condicoes: new Map([[1, xml]]) });
    expect(visiveis(a)).toEqual([1, 3, 4]);
  });

  it("contém e começa com, sem diferença de maiúsculas; curinga digitado vale como texto", () => {
    const { a, f } = montar();
    aplicarFiltro(a, { ...f, condicoes: new Map([[0, xmlCondicao(a, f, 0, "contem", "AN")!]]) });
    expect(visiveis(a)).toEqual([1, 4]);
    aplicarFiltro(a, { ...f, condicoes: new Map([[0, xmlCondicao(a, f, 0, "comeca", "c")!]]) });
    expect(visiveis(a)).toEqual([3]);
    expect(lerCondicao(xmlCondicao(a, f, 0, "contem", "a*")!)!({ valor: "xa*y", texto: "xa*y", estilo: 0 })).toBe(true);
    expect(lerCondicao(xmlCondicao(a, f, 0, "contem", "a*")!)!({ valor: "xaby", texto: "xaby", estilo: 0 })).toBe(false);
  });

  it("acima da média e valor vazio", () => {
    const { a, f } = montar();
    aplicarFiltro(a, { ...f, condicoes: new Map([[1, xmlCondicao(a, f, 1, "acimaMedia", "")!]]) });
    expect(visiveis(a)).toEqual([3]); // média 11,625
    expect(xmlCondicao(a, f, 1, "maior", " ")).toBeNull();
  });
});

describe("correções do review", async () => {
  const { xmlCondicao } = await import("../src/filtro");
  const { interpretar } = await import("../src/edicao");

  it("remover duplicados: a fórmula que sobe aponta para a própria linha", () => {
    const a = lerCsv("A;B\n1;2\n1;2\n3;4\n5;6").abas[0]!;
    for (let l = 1; l <= 4; l++) a.celulas.set(chave(l, 2), { valor: 0, texto: "0", estilo: 0, formula: `A${l + 1}*B${l + 1}` });
    comandoCelulas("", mudancasRemoverDuplicados(a, { l1: 1, c1: 0, l2: 4, c2: 2 }, [0, 1]).mudancas).fazer();
    expect(a.celulas.get(chave(2, 2))?.formula).toBe("A3*B3");
    expect(a.celulas.get(chave(3, 2))?.formula).toBe("A4*B4");
  });

  it("aspas no meio do campo são texto (polegada)", () => {
    expect(dividirTexto('Monitor 24" ;preto;novo', [";"], false)).toEqual(['Monitor 24" ', "preto", "novo"]);
    expect(dividirTexto('"a;b";c', [";"], false)).toEqual(["a;b", "c"]);
  });

  it("condição com data usa o número de série", () => {
    const a = lerCsv("D\n1").abas[0]!;
    const f = { intervalo: { l1: 0, c1: 0, l2: 1, c2: 0 }, colunas: new Map<number, Set<string>>() };
    const n = interpretar("01/01/2024").valor as number;
    expect(xmlCondicao(a, f, 0, "maior", "01/01/2024", n)).toBe(`<customFilters><customFilter operator="greaterThan" val="${n}"/></customFilters>`);
  });
});

// @ts-ignore sem tipos do node
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { formulaDeTela, formulaParaTela } from "../src/formulas";
import { definirIdioma, idiomaCompleto, idiomaDaDireita, NOMES_IDIOMAS, t, tamanhoDoDicionario } from "../src/idioma";
import { EN } from "../src/idiomas/en";
import { ES } from "../src/idiomas/es";
import { ORDEM, TABELA } from "../src/idiomas/outros";
import { ES_ES, formatarValor } from "../src/numfmt";

afterEach(() => definirIdioma("pt-BR"));

describe("idioma da interface", () => {
  it("português é o padrão e não muda nada; inglês e espanhol traduzem", () => {
    expect(t("Inserir")).toBe("Inserir");
    definirIdioma("en");
    expect(t("Inserir")).toBe("Insert");
    expect(t("Colar especial… (Ctrl+Alt+V)")).toBe("Paste special… (Ctrl+Alt+V)");
    definirIdioma("es");
    expect(t("Inserir")).toBe("Insertar");
    expect(t("Tabela dinâmica")).toBe("Tabla dinámica");
  });

  it("texto sem tradução continua em português (nunca some); partes que mudam também são traduzidas", () => {
    definirIdioma("en");
    expect(t("Texto que ninguém traduziu")).toBe("Texto que ninguém traduziu");
    expect(t("Agrupar (3 formas)")).toBe("Group (3 shapes)");
    definirIdioma("es");
    expect(t("Cores do tema: Verde")).toBe("Colores del tema: Verde");
  });

  it("inglês e espanhol traduzem os mesmos textos (nenhum fica para trás)", () => {
    expect(Object.keys(EN).sort()).toEqual(Object.keys(ES).sort());
    expect(tamanhoDoDicionario("en")).toBeGreaterThan(400);
  });

  it("idiomas parciais: uma coluna por idioma, só chaves que existem, e o que falta aparece em inglês", () => {
    const linhas = TABELA.trim().split("\n").map((l) => l.split("|"));
    expect(linhas.filter((l) => l.length !== ORDEM.length + 1 || l.some((x) => !x || x !== x.trim())).map((l) => l[0])).toEqual([]);
    expect(linhas.map((l) => l[0]!).filter((k) => !(k in EN))).toEqual([]);
    expect(new Set(linhas.map((l) => l[0])).size).toBe(linhas.length);
    expect(NOMES_IDIOMAS.length).toBeGreaterThan(20);
    // cada idioma na escrita dele: uma coluna trocada de lugar apareceria aqui
    const escrita: Partial<Record<(typeof ORDEM)[number], RegExp>> = { ru: /\p{Script=Cyrillic}/u, uk: /\p{Script=Cyrillic}/u, el: /\p{Script=Greek}/u, ar: /\p{Script=Arabic}/u, he: /\p{Script=Hebrew}/u, ja: /[\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Han}]/u, ko: /\p{Script=Hangul}/u, "zh-CN": /\p{Script=Han}/u };
    ORDEM.forEach((i, k) => {
      const re = escrita[i];
      for (const l of linhas) expect(re ? re.test(l[k + 1]!) : !/[\p{Script=Cyrillic}\p{Script=Greek}\p{Script=Arabic}\p{Script=Hebrew}\p{Script=Han}\p{Script=Hangul}\p{Script=Katakana}]/u.test(l[k + 1]!), `${i}: ${l[0]} = ${l[k + 1]}`).toBe(true);
    });
    definirIdioma("fr");
    expect(t("Inserir")).toBe("Insertion");
    expect(t("Atingir meta…")).toBe(EN["Atingir meta…"]);
    expect(t("Agrupar (3 formas)")).toBe("Group (3 shapes)");
    expect(idiomaCompleto()).toBe("en");
    expect(idiomaDaDireita()).toBe(false);
    definirIdioma("ar");
    expect(idiomaDaDireita()).toBe(true);
    definirIdioma("xx" as never);
    expect(t("Inserir")).toBe("Inserir"); // idioma desconhecido: português
  });

  it("todo ícone usado na faixa existe no mapa (nenhum botão sai em branco)", () => {
    const fonte = readFileSync(new URL("../src/faixa.ts", import.meta.url), "utf8") as string;
    const fim = fonte.indexOf("function icone(");
    const mapa = new Set([...fonte.slice(fonte.indexOf("const ICONES"), fim).matchAll(/^  (\w+): "M/gm)].map((m) => m[1]!));
    const usados = [...fonte.slice(fim).matchAll(/(?:icone: |icone\()"(\w+)"|(?:grandes|pagina)\("[^"]+", "[^"]+", "(\w+)"/g)].map((m) => (m[1] ?? m[2])!);
    expect(usados.length).toBeGreaterThan(80); // a busca acima continua achando os botões
    expect(usados.filter((n) => !mapa.has(n))).toEqual([]);
  });

  it("todo texto da faixa (botões, dicas, menus) tem tradução", () => {
    const fonte = readFileSync(new URL("../src/faixa.ts", import.meta.url), "utf8") as string;
    const textos = new Set<string>();
    for (const m of fonte.matchAll(/(?:botao|grandes|pagina)\(\s*"([^"]+)",\s*"([^"]+)"/g)) textos.add(m[1]!).add(m[2]!);
    for (const m of fonte.matchAll(/rotulo:\s*"([^"]+)"/g)) textos.add(m[1]!);
    const faltam = [...textos].filter((x) => /\p{L}/u.test(x) && !(x in EN)); // "+", "−" e "100%" não são texto
    expect(faltam).toEqual([]);
  });
});

describe("funções e região em espanhol", () => {
  it("digitar em espanhol grava em inglês; ao editar, volta em espanhol com ; e vírgula decimal", () => {
    expect(formulaDeTela("SUMA(A1:A3)", ES_ES)).toBe("SUM(A1:A3)");
    expect(formulaDeTela('SI(A1>0,5;"sí";"no")', ES_ES)).toBe('IF(A1>0.5,"sí","no")');
    expect(formulaDeTela("BUSCARV(A1;B:C;2;FALSO)", ES_ES)).toBe("VLOOKUP(A1,B:C,2,FALSE)");
    expect(formulaParaTela("VLOOKUP(A1,B:C,2,FALSE)", ES_ES)).toBe("BUSCARV(A1;B:C;2;FALSO)");
    expect(formulaParaTela("IFERROR(AVERAGE(A1:A9),0)", ES_ES)).toBe("SI.ERROR(PROMEDIO(A1:A9);0)");
  });

  it("português continua igual (os nomes em espanhol não atrapalham)", async () => {
    const { PT_BR } = await import("../src/numfmt");
    expect(formulaDeTela("SOMA(A1:A3)", PT_BR)).toBe("SUM(A1:A3)");
    expect(formulaParaTela("VLOOKUP(A1,B:C,2,FALSE)", PT_BR)).toBe("PROCV(A1;B:C;2;FALSO)");
    expect(formulaDeTela("SE(A1>0;1;2)", PT_BR)).toBe("IF(A1>0,1,2)");
  });

  it("datas e números no formato espanhol", () => {
    expect(formatarValor(45000, "d mmmm yyyy", ES_ES)).toBe("15 marzo 2023");
    expect(formatarValor(1234.5, "#,##0.00", ES_ES)).toBe("1.234,50");
  });
});

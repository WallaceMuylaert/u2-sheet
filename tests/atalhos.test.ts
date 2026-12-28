import { afterEach, describe, expect, it } from "vitest";
import { atalhosDaTecla, atalhosDe, COMANDOS_DE_TECLADO, definirAtalho, definirAtalhosDasDicas, dicaComAtalho, lerAtalhos, mapaDeTeclas, motivoDaRecusa, normalizarAtalho, soMudancas, voltarAoPadrao } from "../src/atalhos";

const tecla = (key: string, mods = "", code = ""): Parameters<typeof atalhosDaTecla>[0] => ({ key, code, ctrlKey: mods.includes("c"), metaKey: mods.includes("m"), altKey: mods.includes("a"), shiftKey: mods.includes("s") });
const comando = (id: string) => COMANDOS_DE_TECLADO.find((c) => c.id === id)!;

afterEach(() => definirAtalhosDasDicas({}));

describe("atalhos de teclado", () => {
  it("cada comando tem id, nome e teclas padrão que ninguém repete", () => {
    expect(new Set(COMANDOS_DE_TECLADO.map((c) => c.id)).size).toBe(COMANDOS_DE_TECLADO.length);
    expect(new Set(COMANDOS_DE_TECLADO.map((c) => c.nome)).size).toBe(COMANDOS_DE_TECLADO.length);
    const teclas = COMANDOS_DE_TECLADO.flatMap((c) => c.padrao);
    expect(new Set(teclas).size).toBe(teclas.length);
    for (const t of teclas) expect(normalizarAtalho(t)).toBe(t);
  });

  it("lê a combinação de uma tecla apertada", () => {
    expect(atalhosDaTecla(tecla("k", "c", "KeyK"))).toEqual(["Ctrl+K"]);
    expect(atalhosDaTecla(tecla("K", "ms", "KeyK"))).toEqual(["Ctrl+Shift+K"]); // Cmd vale como Ctrl
    expect(atalhosDaTecla(tecla("л", "c", "KeyK"))[0]).toBe("Ctrl+K"); // teclado russo
    expect(atalhosDaTecla(tecla("˚", "a", "KeyK"))[0]).toBe("Alt+K"); // Alt no Mac
    expect(atalhosDaTecla(tecla("!", "cs", "Digit1"))[0]).toBe("Ctrl+Shift+1");
    expect(atalhosDaTecla(tecla("/", "cs", "Digit7"))).toContain("Ctrl+/"); // teclado alemão: "/" é Shift+7
    expect(atalhosDaTecla(tecla("F9"))).toEqual(["F9"]);
    expect(atalhosDaTecla(tecla("a"))).toEqual([]);
    expect(atalhosDaTecla(tecla("ArrowUp", "c"))).toEqual([]);
    expect(atalhosDaTecla(tecla("Control", "c"))).toEqual([]);
    expect(atalhosDaTecla({ ...tecla("°", "ca", "KeyE"), getModifierState: (n) => n === "AltGraph" })).toEqual([]);
  });

  it("normaliza o texto e recusa o que não serve", () => {
    expect(normalizarAtalho("shift + ctrl + m")).toBe("Ctrl+Shift+M");
    expect(normalizarAtalho("Ctrl++")).toBe("Ctrl++");
    expect(normalizarAtalho("Ctrl+")).toBeNull();
    expect(normalizarAtalho("Ctrl+Enter")).toBeNull();
    expect(motivoDaRecusa("Ctrl+W")).toContain("navegador");
    expect(motivoDaRecusa("Ctrl+C")).toContain("fixa");
    expect(motivoDaRecusa("Shift+M")).toContain("Use Ctrl");
    expect(motivoDaRecusa("Ctrl+M")).toBeNull();
    expect(motivoDaRecusa("F4")).toBeNull();
  });

  it("aproveita só o que entende do que veio de fora", () => {
    expect(lerAtalhos({ mesclar: "ctrl+m", link: [], negrito: ["Ctrl+W"], naoExiste: ["Ctrl+J"], italico: 5, salvar: ["Ctrl+S"] })).toEqual({ mesclar: ["Ctrl+M"], link: [], salvar: ["Ctrl+S"] });
    expect(lerAtalhos({ tabela: ["Ctrl+T"] })).toEqual({ tabela: ["Ctrl+T"] }); // a tecla padrão do próprio comando pode voltar
    for (const x of [null, 3, "a", [], JSON.parse('{"__proto__":["Ctrl+K"]}')]) expect(lerAtalhos(x)).toEqual({});
  });

  it("trocar tira a tecla de quem a usava, e voltar ao padrão não rouba de volta", () => {
    let u = definirAtalho({}, "mesclar", "Ctrl+K");
    expect(u).toEqual({ mesclar: ["Ctrl+K"], link: [] });
    expect(mapaDeTeclas(u).get("Ctrl+K")!.id).toBe("mesclar");
    u = voltarAoPadrao(u, "link");
    expect(atalhosDe(comando("link"), u)).toEqual([]);
    u = voltarAoPadrao(voltarAoPadrao(u, "mesclar"), "link");
    expect(u).toEqual({});
    // quem tinha duas teclas fica com a outra
    expect(definirAtalho({}, "mesclar", "Ctrl+Y").refazer).toEqual(["Ctrl+Shift+Z"]);
    expect(definirAtalho({}, "link", null)).toEqual({ link: [] });
    expect(soMudancas({ link: ["Ctrl+K"] })).toEqual({});
  });

  it("as dicas mostram a tecla que vale", () => {
    expect(dicaComAtalho("Negrito (Ctrl+B)", "Negrito")).toBe("Negrito (Ctrl+B)");
    definirAtalhosDasDicas({ negrito: ["Ctrl+M"], mesclar: ["Ctrl+J"], link: [], substituir: ["F4"] });
    expect(dicaComAtalho("Bold (Ctrl+B)", "Negrito")).toBe("Bold (Ctrl+M)");
    expect(dicaComAtalho("Liga a célula (Ctrl+K)", "Link")).toBe("Liga a célula");
    expect(dicaComAtalho("Localizar e substituir (Ctrl+F / Ctrl+H)", "Localizar")).toBe("Localizar e substituir (Ctrl+F / F4)");
    expect(dicaComAtalho("Une as células", "Mesclar")).toBe("Une as células (Ctrl+J)");
    expect(dicaComAtalho("Copia a seleção (Ctrl+C)", "Copiar")).toBe("Copia a seleção (Ctrl+C)");
    expect(dicaComAtalho("Vários (Ctrl + clique marca vários)", "Alinhar")).toBe("Vários (Ctrl + clique marca vários)");
  });
});

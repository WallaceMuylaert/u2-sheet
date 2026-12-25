import { describe, expect, it } from "vitest";
import { atribuirLetras, LETRAS_DAS_GUIAS } from "../src/teclasAcesso";

describe("teclas de acesso da faixa", () => {
  it("letra única quando só um botão começa com ela; duas letras quando há empate", () => {
    expect(atribuirLetras(["Negrito", "Itálico", "Sublinhado"])).toEqual(["N", "I", "S"]);
    const t = atribuirLetras(["Filtro", "Formatar", "Fonte", "Colar"]);
    expect(t[3]).toBe("C");
    expect(t.slice(0, 3).every((x) => x.length === 2 && x.startsWith("F"))).toBe(true);
    expect(new Set(t).size).toBe(4);
  });

  it("nenhuma tecla é o começo de outra, mesmo com muitos botões", () => {
    const rotulos = ["Colunas", "Barras", "Linhas", "Áreas", "Pizza", "Dispersão", "Combinação", "Radar", "Bolhas", "Cascata", "Editar gráfico", "Cópia", "Colar", ""];
    const t = atribuirLetras(rotulos);
    expect(new Set(t).size).toBe(rotulos.length);
    for (const a of t) for (const b of t) if (a !== b) expect(b.startsWith(a)).toBe(false);
    expect(t[3]).toBe("A"); // acento não atrapalha
  });

  it("as guias seguem o Excel em português", () => {
    expect(LETRAS_DAS_GUIAS["Início"]).toBe("C");
    expect(new Set(Object.values(LETRAS_DAS_GUIAS)).size).toBe(Object.keys(LETRAS_DAS_GUIAS).length);
  });
});

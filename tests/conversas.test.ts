import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { escreverXlsx } from "../src/escrever";
import { lerConversas, lerPessoas } from "../src/notas";
import { chave } from "../src/model";
import { lerXlsx } from "../src/xlsx";

describe("comentários em conversa", () => {
  it("lê conversa com respostas, autores e resolvido", () => {
    const pessoas = lerPessoas('<personList><person displayName="Ana" id="{P1}"/><person displayName="Bia &amp; Cia" id="{P2}"/></personList>');
    const m = lerConversas(
      '<ThreadedComments><threadedComment ref="B2" dT="2024-01-02T10:00:00.00" personId="{P1}" id="{T1}" done="1"><text>Confere?</text></threadedComment><threadedComment ref="B2" dT="2024-01-02T11:00:00.00" personId="{P2}" id="{T2}" parentId="{T1}"><text>Sim</text></threadedComment></ThreadedComments>',
      pessoas,
      (r) => ({ l: Number(r.slice(1)) - 1, c: r.charCodeAt(0) - 65 }),
    );
    expect(m.get("1,1")).toEqual({ autor: "Ana", texto: "Confere?", conversa: true, data: "2024-01-02T10:00:00.00", resolvido: true, respostas: [{ autor: "Bia & Cia", texto: "Sim", data: "2024-01-02T11:00:00.00" }] });
  });

  it("grava no formato do Excel 365 (com a versão antiga junto) e lê de volta", () => {
    const p = lerCsv("a;b");
    const a = p.abas[0]!;
    a.comentarios = new Map([
      [chave(0, 1), { autor: "Ana", texto: "Confere?", conversa: true, data: "2024-01-02T10:00:00.000Z", respostas: [{ autor: "Bia", texto: "Sim" }] }],
      [chave(0, 0), { autor: "Caio", texto: "nota comum" }],
    ]);
    const bytes = escreverXlsx(p);
    const z = unzipSync(bytes);
    expect(Object.keys(z)).toEqual(expect.arrayContaining(["xl/persons/person.xml", "xl/threadedComments/threadedComment1.xml"]));
    expect(strFromU8(z["xl/comments1.xml"]!)).toMatch(/<author>tc=\{[0-9A-F-]+\}<\/author>/);
    expect(strFromU8(z["xl/comments1.xml"]!)).toContain("[Threaded comment]");
    expect(strFromU8(z["[Content_Types].xml"]!)).toContain("application/vnd.ms-excel.threadedcomments+xml");
    const volta = lerXlsx(bytes).abas[0]!.comentarios!;
    expect(volta.get("0,1")).toMatchObject({ autor: "Ana", texto: "Confere?", conversa: true, respostas: [{ autor: "Bia", texto: "Sim" }] });
    expect(volta.get("0,0")).toEqual({ autor: "Caio", texto: "nota comum" });
  });
});

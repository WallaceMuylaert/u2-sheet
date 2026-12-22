import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { estiloDerivado } from "../src/edicao";
import { escreverXlsx } from "../src/escrever";
import { celulaBloqueada, hashAntigo, protecaoDa, senhaConfere, xmlProtecao } from "../src/protecao";
import { lerXlsx } from "../src/xlsx";

const comProtecao = (xml: string) => {
  const p = lerCsv("a;b");
  p.abas[0]!.preservado = { protecao: xml };
  return p;
};

describe("proteção da planilha", () => {
  it("lê o que fica liberado (0 no arquivo = permitido)", () => {
    const p = comProtecao('<sheetProtection sheet="1" formatCells="0" sort="0" objects="1"/>');
    const prot = protecaoDa(p.abas[0])!;
    expect([...prot.permite].sort()).toEqual(["formatCells", "sort"]);
    expect(protecaoDa(comProtecao('<sheetProtection sheet="0"/>').abas[0])).toBeNull();
  });

  it("células bloqueadas por padrão; liberada pelo estilo", () => {
    const p = lerCsv("a;b");
    const a = p.abas[0]!;
    a.celulas.get("0,1")!.estilo = estiloDerivado(p, 0, { bloqueada: false });
    expect(celulaBloqueada(p, a, 0, 0)).toBe(true);
    expect(celulaBloqueada(p, a, 0, 1)).toBe(false);
    expect(celulaBloqueada(p, a, 9, 9)).toBe(true);
  });

  it("senha antiga de 16 bits igual à do Excel (conferida com o openpyxl)", async () => {
    expect(hashAntigo("test")).toBe("CBEB");
    expect(hashAntigo("Senha123")).toBe("E0E1");
    const p = comProtecao('<sheetProtection password="CBEB" sheet="1"/>');
    expect(await senhaConfere(p.abas[0]!, "test")).toBe(true);
    expect(await senhaConfere(p.abas[0]!, "Test")).toBe(false);
  });

  it("senha SHA-512 com sal e giros (conferida com hashlib)", async () => {
    const p = comProtecao('<sheetProtection algorithmName="SHA-512" hashValue="PwK/REX4B4wD61fLAi5FNCluq3HSUTmlNNc9uADJ9/fs3pun71531M6iVlnHAk/pvkozmARWVwDBrEHm6XkYhg==" saltValue="ZHVtbXlzYWx0MTIzNDU2Nw==" spinCount="1000" sheet="1"/>');
    expect(protecaoDa(p.abas[0])!.temSenha).toBe(true);
    expect(await senhaConfere(p.abas[0]!, "abc")).toBe(true);
    expect(await senhaConfere(p.abas[0]!, "abd")).toBe(false);
  });

  it("protege com senha nova, grava e confere depois de reler", async () => {
    const p = comProtecao(await xmlProtecao("segredo", ["formatCells"]));
    const volta = lerXlsx(escreverXlsx(p));
    const prot = protecaoDa(volta.abas[0])!;
    expect(prot.permite.has("formatCells")).toBe(true);
    expect(await senhaConfere(volta.abas[0]!, "segredo")).toBe(true);
    expect(await senhaConfere(volta.abas[0]!, "outra")).toBe(false);
  }, 20000);
});

describe("proteção: linha e coluna liberadas inteiras", () => {
  it("célula vazia herda o formato da linha ou da coluna", () => {
    const p = lerCsv("a;b");
    const a = p.abas[0]!;
    const livre = estiloDerivado(p, 0, { bloqueada: false });
    a.preservado = { estiloColunas: [{ de: 1, ate: 1, estilo: livre }], estiloLinhas: new Map([[5, livre]]) };
    expect(celulaBloqueada(p, a, 9, 1)).toBe(false);
    expect(celulaBloqueada(p, a, 5, 3)).toBe(false);
    expect(celulaBloqueada(p, a, 9, 3)).toBe(true);
  });
});

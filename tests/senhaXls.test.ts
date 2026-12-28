// @ts-ignore sem tipos do node
import { createHash } from "node:crypto";
// @ts-ignore sem tipos do node
import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { lerArquivo, lerArquivoComSenha } from "../src/arquivo";
import { SessaoPlanilha } from "../src/automacao";
import { estaCriptografado, SenhaNecessaria } from "../src/senha";
import { md5 } from "../src/senhaXls";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
declare const Buffer: any;

// os .xls daqui foram cifrados com as funções do msoffcrypto-tool (e abertos por ele), não com o código do U2
const ler = (n: string) => new Uint8Array(readFileSync(new URL(`./fixtures/${n}.xls`, import.meta.url)));
const conteudo = (p: ReturnType<typeof lerArquivo>) => p.abas.map((a) => [a.nome, [...a.celulas]]);
const original = conteudo(lerArquivo(ler("formulas")));

describe(".xls com senha para abrir", () => {
  it.each([["senha-rc4", "Açaí 123"], ["senha-cryptoapi", "Açaí 123"], ["senha-xor", "Segredo7"]])("%s: abre com a senha certa e recusa a errada", async (nome, senha) => {
    const b = ler(nome);
    expect(estaCriptografado(b)).toBe(true);
    expect(() => lerArquivo(b)).toThrow(SenhaNecessaria);
    expect(conteudo(await lerArquivoComSenha(b, senha))).toEqual(original);
    for (const errada of ["", "açaí 123", "Segredo8", "uma senha bem comprida, com mais de 15 letras"]) await expect(lerArquivoComSenha(b, errada)).rejects.toMatchObject({ name: "SenhaNecessaria", errada: true });
  });

  it("com a senha que o Excel põe sozinho, abre sem perguntar; com outra, avisa", async () => {
    expect(conteudo((await SessaoPlanilha.abrir(ler("senha-do-excel"))).planilha)).toEqual(original);
    await expect(SessaoPlanilha.abrir(ler("senha-rc4"))).rejects.toMatchObject({ name: "SenhaNecessaria", errada: false });
  });

  it("sem senha continua abrindo como antes", () => expect(estaCriptografado(ler("formulas"))).toBe(false));

  it("MD5 igual ao do Node em todos os tamanhos de bloco", () => {
    for (let n = 0; n < 130; n++) {
      const b = Uint8Array.from({ length: n }, (_, i) => (i * 7 + n) & 255);
      expect(Buffer.from(md5(b)).toString("hex")).toBe(createHash("md5").update(b).digest("hex"));
    }
  });
});

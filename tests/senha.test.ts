// @ts-ignore sem tipos do node
import { createCipheriv, createHash, randomBytes } from "node:crypto";
import { describe, expect, it } from "vitest";
// eslint-disable-next-line @typescript-eslint/no-explicit-any
declare const Buffer: any;
import { lerCsv } from "../src/csv";
import { escreverXlsx } from "../src/escrever";
import { descriptografar, estaCriptografado, SenhaNecessaria } from "../src/senha";
import { lerXlsx } from "../src/xlsx";

const u16 = (n: number) => [n & 0xff, (n >> 8) & 0xff];
const u32 = (n: number) => [n & 0xff, (n >> 8) & 0xff, (n >> 16) & 0xff, (n >>> 24) & 0xff];

/** Arquivo composto com vários fluxos, todos na FAT comum (corte do mini-fluxo em 0). */
function ole(fluxos: Array<[string, Uint8Array]>): Uint8Array {
  const S = 512, FREE = 0xffffffff, END = 0xfffffffe, FATSECT = 0xfffffffd;
  const setores: Uint8Array[] = [];
  const nFat = 4;
  const fat: number[] = Array(nFat).fill(FATSECT);
  fat.push(END); // diretório
  const dir = new Uint8Array(S);
  const entrada = (i: number, nome: string, tipo: number, inicio: number, tamanho: number, filho = FREE, direita = FREE) => {
    const o = i * 128;
    [...nome].forEach((c, k) => dir.set(u16(c.charCodeAt(0)), o + k * 2));
    dir.set(u16((nome.length + 1) * 2), o + 64);
    dir[o + 66] = tipo;
    dir[o + 67] = 1;
    dir.set(u32(FREE), o + 68);
    dir.set(u32(direita), o + 72);
    dir.set(u32(filho), o + 76);
    dir.set(u32(inicio), o + 116);
    dir.set(u32(tamanho), o + 120);
  };
  const encadear = (dados: Uint8Array): number => {
    const n = Math.max(1, Math.ceil(dados.length / S));
    const inicio = nFat + 1 + setores.length;
    for (let k = 0; k < n; k++) {
      const s = new Uint8Array(S);
      s.set(dados.subarray(k * S, (k + 1) * S));
      setores.push(s);
      fat.push(k === n - 1 ? END : inicio + k + 1);
    }
    return inicio;
  };
  entrada(0, "Root Entry", 5, END, 0, 1);
  fluxos.forEach(([nome, dados], i) => entrada(i + 1, nome, 2, encadear(dados), dados.length, FREE, i + 1 < fluxos.length ? i + 2 : FREE));
  const fatBytes = new Uint8Array(S * nFat).fill(0xff);
  fat.forEach((v, i) => fatBytes.set(u32(v), i * 4));
  const cab = new Uint8Array(S);
  cab.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  cab.set(u16(0x3e), 0x18); cab.set(u16(3), 0x1a); cab.set(u16(0xfffe), 0x1c); cab.set(u16(9), 0x1e); cab.set(u16(6), 0x20);
  cab.set(u32(nFat), 0x2c); cab.set(u32(nFat), 0x30); cab.set(u32(0), 0x38); cab.set(u32(END), 0x3c); cab.set(u32(0), 0x40); cab.set(u32(END), 0x44);
  for (let i = 0; i < 109; i++) cab.set(u32(i < nFat ? i : FREE), 0x4c + i * 4);
  const partes = [cab, ...Array.from({ length: nFat }, (_, i) => fatBytes.subarray(i * S, (i + 1) * S)), dir, ...setores];
  const saida = new Uint8Array(partes.length * S);
  partes.forEach((p, i) => saida.set(p, i * S));
  return saida;
}

const sha512 = (...p: Uint8Array[]) => new Uint8Array(createHash("sha512").update(Buffer.concat(p.map((x) => Buffer.from(x)))).digest());
const le32 = (n: number) => new Uint8Array(u32(n));
const pw = (s: string) => new Uint8Array(Buffer.from(s, "utf16le"));
const cbc = (k: Uint8Array, iv: Uint8Array, d: Uint8Array) => {
  const c = createCipheriv("aes-256-cbc", k, iv);
  c.setAutoPadding(false);
  return new Uint8Array(Buffer.concat([c.update(d), c.final()]));
};
const pad = (b: Uint8Array, n: number, v = 0) => { const r = new Uint8Array(Math.ceil(b.length / n) * n || n).fill(v); r.set(b); return r; };
const b64 = (b: Uint8Array) => Buffer.from(b).toString("base64");

/** Cifra um pacote no formato Agile (AES-256, SHA-512), como o Excel 2010+. */
function cifrarAgile(pacote: Uint8Array, senha: string, giros = 1000): Uint8Array {
  const salKd = new Uint8Array(randomBytes(16)), salEk = new Uint8Array(randomBytes(16)), segredo = new Uint8Array(randomBytes(32));
  let h = sha512(salEk, pw(senha));
  for (let i = 0; i < giros; i++) h = sha512(le32(i), h);
  const chave = (bloco: number[]) => sha512(h, new Uint8Array(bloco)).slice(0, 32);
  const entrada = new Uint8Array(randomBytes(16));
  const vIn = cbc(chave([0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79]), salEk, entrada);
  const vVal = cbc(chave([0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e]), salEk, sha512(entrada));
  const kVal = cbc(chave([0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6]), salEk, segredo);
  const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password"><keyData saltSize="16" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512" saltValue="${b64(salKd)}"/><keyEncryptors><keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password"><p:encryptedKey spinCount="${giros}" saltSize="16" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512" saltValue="${b64(salEk)}" encryptedVerifierHashInput="${b64(vIn)}" encryptedVerifierHashValue="${b64(vVal)}" encryptedKeyValue="${b64(kVal)}"/></keyEncryptor></keyEncryptors></encryption>`;
  const info = new Uint8Array([4, 0, 4, 0, 0x40, 0, 0, 0, ...Buffer.from(xml)]);
  const partes: Uint8Array[] = [new Uint8Array([...u32(pacote.length), 0, 0, 0, 0])];
  for (let i = 0, o = 0; o < pacote.length; i++, o += 4096) partes.push(cbc(segredo, sha512(salKd, le32(i)).slice(0, 16), pad(pacote.subarray(o, o + 4096), 16)));
  return ole([["EncryptionInfo", info], ["EncryptedPackage", new Uint8Array(Buffer.concat(partes))]]);
}

describe("arquivo com senha para abrir", () => {
  it.skipIf(!(globalThis as { process?: { env: Record<string, string> } }).process?.env.GERAR_SENHA)("gera o arquivo de teste", async () => {
    // @ts-ignore sem tipos do node
    const { writeFileSync } = await import("node:fs");
    writeFileSync(new URL("./fixtures/senha.xlsx", import.meta.url), cifrarAgile(original(), "abc123"));
  });

  const original = () => {
    const p = lerCsv("Nome;Valor\nAna;10\n" + Array.from({ length: 400 }, (_, i) => `linha ${i};${i}`).join("\n"));
    return escreverXlsx(p);
  };

  it("reconhece, decifra com a senha certa e abre o .xlsx de dentro", async () => {
    const xlsx = original();
    const cifrado = cifrarAgile(xlsx, "Segredo#1");
    expect(xlsx.length).toBeGreaterThan(4096); // mais de um bloco
    expect(estaCriptografado(cifrado)).toBe(true);
    expect(estaCriptografado(xlsx)).toBe(false);
    const aberto = await descriptografar(cifrado, "Segredo#1");
    expect(aberto).toEqual(xlsx);
    expect(lerXlsx(aberto).abas[0]!.celulas.get("1,0")?.valor).toBe("Ana");
  });

  it("senha errada avisa sem abrir", async () => {
    const cifrado = cifrarAgile(original(), "certa");
    await expect(descriptografar(cifrado, "errada")).rejects.toBeInstanceOf(SenhaNecessaria);
  });
});

describe("AES-ECB numa chamada só", async () => {
  // @ts-ignore sem tipos do node
  const { createCipheriv } = await import("node:crypto");
  const { aesEcb } = await import("../src/senha");
  it("igual ao aes-128-ecb do Node", async () => {
    const chave = new Uint8Array(16).map((_, i) => i * 7);
    const claro = new Uint8Array(16 * 40).map((_, i) => (i * 31) & 0xff);
    const c = createCipheriv("aes-128-ecb", chave, null);
    c.setAutoPadding(false);
    const cifrado = new Uint8Array(Buffer.concat([c.update(claro), c.final()]));
    expect(await aesEcb(chave, cifrado)).toEqual(claro);
  });
});

describe("gravar com senha (Agile, AES-256)", () => {
  it("cifra, abre de volta só com a senha certa, e o arquivo composto tem o que o Excel exige", async () => {
    const { criptografar, descriptografar, estaCriptografado, SenhaNecessaria } = await import("../src/senha");
    const { lerFluxoOle } = await import("../src/xls");
    const { SessaoPlanilha } = await import("../src/automacao");
    const s = SessaoPlanilha.nova();
    // mais de 4096 bytes: vários blocos e o fluxo fora do mini fluxo
    s.escreverMatriz("A1", Array.from({ length: 300 }, (_, i) => [`linha ${i}`, i]));
    const xlsx = s.salvar("xlsx");
    const c = await criptografar(xlsx, "Segredo!", 1000);
    expect(estaCriptografado(c)).toBe(true);
    expect(lerFluxoOle(c, ["\u0006DataSpaces", "DataSpaceMap"])).not.toBeNull();
    expect(lerFluxoOle(c, ["\u0006DataSpaces", "TransformInfo", "StrongEncryptionTransform", "\u0006Primary"])).not.toBeNull();
    expect(new TextDecoder().decode(lerFluxoOle(c, ["EncryptionInfo"])!.subarray(8))).toContain('hashAlgorithm="SHA512"');
    expect(Array.from(await descriptografar(c, "Segredo!"))).toEqual(Array.from(xlsx));
    await expect(descriptografar(c, "segredo!")).rejects.toBeInstanceOf(SenhaNecessaria);
    await expect(criptografar(xlsx, "")).rejects.toThrow(/vazia/);
  });
});

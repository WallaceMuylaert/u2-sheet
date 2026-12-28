import { girarSha512 } from "./sha512";
import { lerFluxoOle, ehOle } from "./xls";
import { escreverOle, type EntradaOle } from "./ole";
import { descriptografarXls, xlsComSenha } from "./senhaXls";
import { attr, primeiro } from "./xml";

/**
 * Arquivo do Office protegido por senha para abrir (Arquivo → Proteger pasta de trabalho → Criptografar com senha).
 * O .xlsx fica dentro de um arquivo composto (OLE), cifrado com AES. Aqui: o formato "Agile" (Office 2010 em diante)
 * e o "Standard" (Office 2007), com a WebCrypto do navegador ou do Node 18+. O .xls (Excel 5 a 2003) está em `senhaXls.ts`.
 */

/** Erro de quem precisa pedir a senha (ou dizer que ela está errada). */
export class SenhaNecessaria extends Error {
  constructor(readonly errada = false) {
    super(errada ? "A senha está incorreta." : "Este arquivo está protegido por senha.");
    this.name = "SenhaNecessaria";
  }
}

/**
 * A senha que o Excel usa por conta própria quando a pessoa só protege a estrutura da pasta ou marca "somente leitura":
 * o arquivo sai cifrado, mas o Excel abre sem perguntar nada.
 */
export const SENHA_DO_EXCEL = "VelvetSweatshop";

/** O arquivo (pacote do Office ou .xls) está cifrado com senha? */
export function estaCriptografado(bytes: Uint8Array): boolean {
  if (!ehOle(bytes)) return false;
  try {
    return (lerFluxoOle(bytes, ["EncryptionInfo"]) !== null && lerFluxoOle(bytes, ["EncryptedPackage"]) !== null) || xlsComSenha(bytes);
  } catch {
    return false;
  }
}

const HASHES: Record<string, string> = { SHA512: "SHA-512", "SHA-512": "SHA-512", SHA384: "SHA-384", SHA256: "SHA-256", SHA1: "SHA-1", "SHA-1": "SHA-1" };

const sutil = (): SubtleCrypto => globalThis.crypto.subtle;
const buf = (b: Uint8Array): Uint8Array<ArrayBuffer> => (b.buffer instanceof ArrayBuffer && b.byteOffset === 0 && b.byteLength === b.buffer.byteLength ? (b as Uint8Array<ArrayBuffer>) : new Uint8Array(b));

async function hash(nome: string, ...partes: Uint8Array[]): Promise<Uint8Array> {
  const total = partes.reduce((n, p) => n + p.length, 0);
  const junto = new Uint8Array(total);
  let o = 0;
  for (const p of partes) {
    junto.set(p, o);
    o += p.length;
  }
  return new Uint8Array(await sutil().digest(nome, junto));
}

const utf16le = (s: string): Uint8Array => {
  const b = new Uint8Array(s.length * 2);
  for (let i = 0; i < s.length; i++) {
    b[2 * i] = s.charCodeAt(i) & 0xff;
    b[2 * i + 1] = s.charCodeAt(i) >> 8;
  }
  return b;
};
const u32le = (n: number): Uint8Array => {
  const b = new Uint8Array(4);
  new DataView(b.buffer).setUint32(0, n >>> 0, true);
  return b;
};
const deBase64 = (t: string): Uint8Array => Uint8Array.from(atob(t), (ch) => ch.charCodeAt(0));
/** Corta ou completa (com 0x36, como manda a especificação) até `n` bytes. */
const ajustar = (b: Uint8Array, n: number, enche = 0x36): Uint8Array => {
  if (b.length >= n) return b.slice(0, n);
  const r = new Uint8Array(n).fill(enche);
  r.set(b);
  return r;
};

/**
 * AES-CBC sem preenchimento (a WebCrypto só decifra com PKCS#7): cifra um bloco de preenchimento válido
 * encadeado ao último bloco do texto e o acrescenta, para que a decifragem tire exatamente esse bloco.
 */
async function aesCbcSemPreenchimento(chave: Uint8Array, iv: Uint8Array, dados: Uint8Array): Promise<Uint8Array> {
  const k = await sutil().importKey("raw", buf(chave), "AES-CBC", false, ["encrypt", "decrypt"]);
  const ultimo = dados.length >= 16 ? dados.slice(dados.length - 16) : iv;
  const extra = new Uint8Array(await sutil().encrypt({ name: "AES-CBC", iv: buf(ultimo) }, k, new Uint8Array(16).fill(16))).slice(0, 16);
  const tudo = new Uint8Array(dados.length + 16);
  tudo.set(dados);
  tudo.set(extra, dados.length);
  return new Uint8Array(await sutil().decrypt({ name: "AES-CBC", iv: buf(iv) }, k, tudo));
}

/**
 * AES-ECB (Standard) numa chamada só: decifra tudo como CBC com vetor zero e desfaz o encadeamento
 * (no CBC, cada bloco decifrado sai misturado, por XOR, com o bloco cifrado anterior).
 */
export async function aesEcb(chave: Uint8Array, dados: Uint8Array): Promise<Uint8Array> {
  const saida = await aesCbcSemPreenchimento(chave, new Uint8Array(16), dados);
  for (let o = 16; o < saida.length; o++) saida[o] = saida[o]! ^ dados[o - 16]!;
  return saida;
}

const iguais = (a: Uint8Array, b: Uint8Array): boolean => a.length === b.length && a.every((x, i) => x === b[i]);

// ------------------------------------------------------------------ Agile

const BLOCO_VERIFICADOR_ENTRADA = new Uint8Array([0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79]);
const BLOCO_VERIFICADOR_VALOR = new Uint8Array([0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e]);
const BLOCO_CHAVE = new Uint8Array([0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6]);

async function agile(info: Uint8Array, pacote: Uint8Array, senha: string): Promise<Uint8Array> {
  const xml = new TextDecoder().decode(info.subarray(8));
  const kd = primeiro(xml, "keyData");
  const ek = primeiro(xml, "encryptedKey");
  if (!kd || !ek) throw new Error("Criptografia não reconhecida.");
  const nomeHash = HASHES[(attr(ek, "hashAlgorithm") ?? "SHA512").toUpperCase()];
  const nomeHashDados = HASHES[(attr(kd, "hashAlgorithm") ?? "SHA512").toUpperCase()];
  if (!nomeHash || !nomeHashDados || !/AES/i.test(attr(ek, "cipherAlgorithm") ?? "AES")) throw new Error("Criptografia não suportada.");
  const giros = Number(attr(ek, "spinCount") ?? 100000);
  const bitsChave = Number(attr(ek, "keyBits") ?? 256) / 8;
  const blocoEk = Number(attr(ek, "blockSize") ?? 16);
  const salEk = deBase64(attr(ek, "saltValue") ?? "");
  // H0 = H(sal + senha); Hn = H(n + Hn-1)
  let h = await hash(nomeHash, salEk, utf16le(senha));
  if (nomeHash === "SHA-512") h = await girarSha512(h, giros, true);
  else for (let i = 0; i < giros; i++) h = await hash(nomeHash, u32le(i), h);
  const chaveDe = async (bloco: Uint8Array): Promise<Uint8Array> => ajustar(await hash(nomeHash, h, bloco), bitsChave);
  const iv = ajustar(salEk, blocoEk);
  // confere a senha antes de decifrar o pacote inteiro
  const entrada = await aesCbcSemPreenchimento(await chaveDe(BLOCO_VERIFICADOR_ENTRADA), iv, deBase64(attr(ek, "encryptedVerifierHashInput") ?? ""));
  const valor = await aesCbcSemPreenchimento(await chaveDe(BLOCO_VERIFICADOR_VALOR), iv, deBase64(attr(ek, "encryptedVerifierHashValue") ?? ""));
  const esperado = await hash(nomeHash, entrada.subarray(0, salEk.length));
  if (!iguais(esperado, valor.subarray(0, esperado.length))) throw new SenhaNecessaria(true);
  const segredo = (await aesCbcSemPreenchimento(await chaveDe(BLOCO_CHAVE), iv, deBase64(attr(ek, "encryptedKeyValue") ?? ""))).subarray(0, Number(attr(kd, "keyBits") ?? 256) / 8);
  // o pacote: 8 bytes com o tamanho e blocos de 4096, cada um com o seu vetor
  const tamanho = Number(new DataView(pacote.buffer, pacote.byteOffset, 8).getBigUint64(0, true));
  const salKd = deBase64(attr(kd, "saltValue") ?? "");
  const blocoKd = Number(attr(kd, "blockSize") ?? 16);
  const dados = pacote.subarray(8);
  const saida = new Uint8Array(Math.ceil(dados.length / 16) * 16);
  for (let i = 0, o = 0; o < dados.length; i++, o += 4096) {
    let pedaco = dados.subarray(o, Math.min(o + 4096, dados.length));
    if (pedaco.length % 16) pedaco = ajustar(pedaco, Math.ceil(pedaco.length / 16) * 16, 0);
    const ivSeg = ajustar(await hash(nomeHashDados, salKd, u32le(i)), blocoKd);
    saida.set(await aesCbcSemPreenchimento(segredo, ivSeg, pedaco), o);
  }
  return saida.subarray(0, tamanho);
}

// ------------------------------------------------------------------ Standard (Office 2007)

async function standard(info: Uint8Array, pacote: Uint8Array, senha: string): Promise<Uint8Array> {
  const d = new DataView(info.buffer, info.byteOffset, info.byteLength);
  const tamCabecalho = d.getUint32(8, true);
  const cab = 12;
  const bitsChave = d.getUint32(cab + 16, true) || 128;
  const v = cab + tamCabecalho;
  const tamSal = d.getUint32(v, true);
  const sal = info.subarray(v + 4, v + 4 + tamSal);
  const verificador = info.subarray(v + 20, v + 36);
  const tamHashVer = d.getUint32(v + 36, true);
  const hashVer = info.subarray(v + 40, v + 40 + 32);
  let h = await hash("SHA-1", sal, utf16le(senha));
  for (let i = 0; i < 50000; i++) h = await hash("SHA-1", u32le(i), h);
  const final = await hash("SHA-1", h, u32le(0));
  const x1 = await hash("SHA-1", new Uint8Array(64).fill(0x36).map((b, i) => b ^ (final[i] ?? 0)));
  const x2 = await hash("SHA-1", new Uint8Array(64).fill(0x5c).map((b, i) => b ^ (final[i] ?? 0)));
  const chave = new Uint8Array([...x1, ...x2]).subarray(0, bitsChave / 8);
  const ver = await aesEcb(chave, verificador);
  const hv = await aesEcb(chave, hashVer);
  if (!iguais(await hash("SHA-1", ver), hv.subarray(0, tamHashVer))) throw new SenhaNecessaria(true);
  const tamanho = Number(new DataView(pacote.buffer, pacote.byteOffset, 8).getBigUint64(0, true));
  let dados = pacote.subarray(8);
  if (dados.length % 16) dados = ajustar(dados, Math.ceil(dados.length / 16) * 16, 0);
  return (await aesEcb(chave, dados)).subarray(0, tamanho);
}

/** Decifra e devolve o arquivo de dentro (.xlsx, .xlsb) ou o .xls sem a senha. Senha errada: `SenhaNecessaria(true)`. */
export async function descriptografar(bytes: Uint8Array, senha: string): Promise<Uint8Array> {
  const info = lerFluxoOle(bytes, ["EncryptionInfo"]);
  const pacote = lerFluxoOle(bytes, ["EncryptedPackage"]);
  if (!info || !pacote) {
    const claro = await descriptografarXls(bytes, senha);
    if (!claro) throw new SenhaNecessaria(true);
    return claro;
  }
  const maior = info[0]! | (info[1]! << 8);
  const menor = info[2]! | (info[3]! << 8);
  if (maior === 4 && menor === 4) return agile(info, pacote, senha);
  if ((maior === 3 || maior === 4) && menor === 2) return standard(info, pacote, senha);
  throw new Error("Este tipo de criptografia não é suportado.");
}

/** Abre sem perguntar o que o Excel também abre sem perguntar (`SENHA_DO_EXCEL`); null = precisa mesmo da senha da pessoa. */
export async function descriptografarSemPerguntar(bytes: Uint8Array): Promise<Uint8Array | null> {
  try {
    return await descriptografar(bytes, SENHA_DO_EXCEL);
  } catch (e) {
    if (e instanceof SenhaNecessaria) return null;
    throw e;
  }
}

// ------------------------------------------------------------------ gravar com senha (Agile, como o Excel 365)

const BLOCO_INTEGRIDADE_CHAVE = new Uint8Array([0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6]);
const BLOCO_INTEGRIDADE_VALOR = new Uint8Array([0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33]);

/** AES-CBC sem preenchimento: os dados já vêm em blocos de 16; a WebCrypto põe um bloco de PKCS#7 no fim, que sai. */
async function cifrarCbc(chave: Uint8Array, iv: Uint8Array, dados: Uint8Array): Promise<Uint8Array> {
  const k = await sutil().importKey("raw", buf(chave), "AES-CBC", false, ["encrypt"]);
  const c = new Uint8Array(await sutil().encrypt({ name: "AES-CBC", iv: buf(iv) }, k, buf(dados)));
  return c.subarray(0, dados.length);
}

const paraBase64 = (b: Uint8Array): string => {
  let s = "";
  for (const x of b) s += String.fromCharCode(x);
  return btoa(s);
};
const aleatorio = (n: number): Uint8Array => globalThis.crypto.getRandomValues(new Uint8Array(n));
const emBlocos = (b: Uint8Array): Uint8Array => ajustar(b, Math.ceil(b.length / 16) * 16, 0);

/** Texto com o tamanho em bytes na frente e completado até múltiplo de 4 (UNICODE-LP-P4). */
const textoLp = (s: string): Uint8Array => {
  const t = utf16le(s);
  const r = new Uint8Array(4 + Math.ceil(t.length / 4) * 4);
  new DataView(r.buffer).setUint32(0, t.length, true);
  r.set(t, 4);
  return r;
};
const juntar = (...partes: Uint8Array[]): Uint8Array => {
  const r = new Uint8Array(partes.reduce((n, p) => n + p.length, 0));
  partes.reduce((o, p) => (r.set(p, o), o + p.length), 0);
  return r;
};
const versao = (): Uint8Array => new Uint8Array([1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0]); // leitor, atualizador e gravador 1.0

/** A pasta \x06DataSpaces que diz ao Excel que o pacote está cifrado (MS-OFFCRYPTO 2.1). */
function dataSpaces(): EntradaOle {
  const mapa = (() => {
    const entrada = juntar(u32le(1), u32le(0), textoLp("EncryptedPackage"), textoLp("StrongEncryptionDataSpace"));
    return juntar(u32le(8), u32le(1), u32le(entrada.length + 4), entrada);
  })();
  const id = textoLp("{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}");
  const primario = juntar(u32le(8 + id.length), u32le(1), id, textoLp("Microsoft.Container.EncryptionTransform"), versao(), u32le(0), u32le(0), u32le(0), u32le(4));
  return {
    nome: "\u0006DataSpaces",
    filhos: [
      { nome: "Version", dados: juntar(textoLp("Microsoft.Container.DataSpaces"), versao()) },
      { nome: "DataSpaceMap", dados: mapa },
      { nome: "DataSpaceInfo", filhos: [{ nome: "StrongEncryptionDataSpace", dados: juntar(u32le(8), u32le(1), textoLp("StrongEncryptionTransform")) }] },
      { nome: "TransformInfo", filhos: [{ nome: "StrongEncryptionTransform", filhos: [{ nome: "\u0006Primary", dados: primario }] }] },
    ],
  };
}

/**
 * Cifra um pacote do Office (o .xlsx) com senha para abrir: AES-256, SHA-512 com 100.000 giros e o
 * código de integridade (HMAC), como o Excel 365 grava. `giros` menor só para testes.
 */
export async function criptografar(pacote: Uint8Array, senha: string, giros = 100000): Promise<Uint8Array> {
  if (!senha) throw new Error("A senha não pode ficar vazia.");
  if (senha.length > 255) throw new Error("A senha pode ter no máximo 255 caracteres.");
  const salSenha = aleatorio(16);
  const salDados = aleatorio(16);
  const segredo = aleatorio(32);
  // a chave da senha: H0 = SHA512(sal + senha); Hn = SHA512(n + Hn-1)
  let h = await hash("SHA-512", salSenha, utf16le(senha));
  h = await girarSha512(h, giros, true);
  const chaveDe = async (bloco: Uint8Array): Promise<Uint8Array> => ajustar(await hash("SHA-512", h, bloco), 32);
  const verificador = aleatorio(16);
  const ekEntrada = await cifrarCbc(await chaveDe(BLOCO_VERIFICADOR_ENTRADA), salSenha, verificador);
  const ekValor = await cifrarCbc(await chaveDe(BLOCO_VERIFICADOR_VALOR), salSenha, emBlocos(await hash("SHA-512", verificador)));
  const ekChave = await cifrarCbc(await chaveDe(BLOCO_CHAVE), salSenha, segredo);

  // o pacote: tamanho (8 bytes) e blocos de 4096 cifrados, cada um com o vetor SHA512(salDados + número)
  const tamanho = new Uint8Array(8);
  new DataView(tamanho.buffer).setBigUint64(0, BigInt(pacote.length), true);
  const partes: Uint8Array[] = [tamanho];
  for (let i = 0, o = 0; o < pacote.length; i++, o += 4096) {
    const iv = ajustar(await hash("SHA-512", salDados, u32le(i)), 16);
    partes.push(await cifrarCbc(segredo, iv, emBlocos(pacote.subarray(o, Math.min(o + 4096, pacote.length)))));
  }
  const cifrado = juntar(...partes);

  // integridade: HMAC-SHA512 do fluxo cifrado inteiro, com uma chave aleatória guardada cifrada
  const chaveHmac = aleatorio(64);
  const k = await sutil().importKey("raw", buf(chaveHmac), { name: "HMAC", hash: "SHA-512" }, false, ["sign"]);
  const hmac = new Uint8Array(await sutil().sign("HMAC", k, buf(cifrado)));
  const ivDe = async (bloco: Uint8Array): Promise<Uint8Array> => ajustar(await hash("SHA-512", salDados, bloco), 16);
  const hmacChaveCifrada = await cifrarCbc(segredo, await ivDe(BLOCO_INTEGRIDADE_CHAVE), chaveHmac);
  const hmacValorCifrado = await cifrarCbc(segredo, await ivDe(BLOCO_INTEGRIDADE_VALOR), hmac);

  const xml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password" xmlns:c="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate">` +
    `<keyData saltSize="16" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512" saltValue="${paraBase64(salDados)}"/>` +
    `<dataIntegrity encryptedHmacKey="${paraBase64(hmacChaveCifrada)}" encryptedHmacValue="${paraBase64(hmacValorCifrado)}"/>` +
    `<keyEncryptors><keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password"><p:encryptedKey spinCount="${giros}" saltSize="16" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512" saltValue="${paraBase64(salSenha)}" encryptedVerifierHashInput="${paraBase64(ekEntrada)}" encryptedVerifierHashValue="${paraBase64(ekValor)}" encryptedKeyValue="${paraBase64(ekChave)}"/></keyEncryptor></keyEncryptors></encryption>`;
  const info = juntar(new Uint8Array([4, 0, 4, 0, 0x40, 0, 0, 0]), new TextEncoder().encode(xml));
  return escreverOle([dataSpaces(), { nome: "EncryptionInfo", dados: info }, { nome: "EncryptedPackage", dados: cifrado }]);
}

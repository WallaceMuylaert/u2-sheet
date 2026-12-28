import { lerFluxoOle } from "./xls";
import { escreverOle } from "./ole";

/**
 * .xls (Excel 5 a 2003) protegido por senha para abrir. O arquivo continua sendo o mesmo; só o miolo dos registros vem
 * cifrado, e o registro FILEPASS diz como: RC4 de 40 bits (Excel 97/2000), RC4 com a CryptoAPI (2002/2003) ou a máscara
 * XOR (Excel 95 e o modo compatível). Descrito em [MS-OFFCRYPTO] 2.3.5 a 2.3.7 e [MS-XLS] 2.2.10.
 */

const FILEPASS = 0x002f;
const BOF = 0x0809;
const BOUNDSHEET = 0x0085;
/** Registros que nunca vêm cifrados: BOF, FILEPASS, UsrExcl, FileLock, InterfaceHdr, RRDInfo e RRDHead. */
const EM_CLARO = new Set([BOF, FILEPASS, 0x0194, 0x0195, 0x00e1, 0x0196, 0x0138]);
/** A cada 1024 bytes do fluxo a chave do RC4 muda. */
const BLOCO = 1024;

interface FluxoXls {
  nome: "Workbook" | "Book";
  dados: Uint8Array;
}

function fluxoDe(bytes: Uint8Array): FluxoXls | null {
  for (const nome of ["Workbook", "Book"] as const) {
    const dados = lerFluxoOle(bytes, [nome]);
    if (dados) return { nome, dados };
  }
  return null;
}

/** Onde está o FILEPASS (a posição do cabeçalho dele); -1 se o arquivo não tem senha. */
function posicaoDoFilepass(f: Uint8Array): number {
  // vem logo no começo; no máximo um WRITEPROTECT antes dele
  for (let o = 0, n = 0; o + 4 <= f.length && n < 8; n++) {
    const tipo = f[o]! | (f[o + 1]! << 8);
    if (n === 0 && tipo !== BOF) return -1;
    if (tipo === FILEPASS) return o;
    o += 4 + (f[o + 2]! | (f[o + 3]! << 8));
  }
  return -1;
}

export function xlsComSenha(bytes: Uint8Array): boolean {
  const f = fluxoDe(bytes);
  return !!f && posicaoDoFilepass(f.dados) >= 0;
}

// ------------------------------------------------------------------ MD5 e RC4 (a WebCrypto não tem nenhum dos dois)

const GIROS = [7, 12, 17, 22, 5, 9, 14, 20, 4, 11, 16, 23, 6, 10, 15, 21];
const SENOS = Array.from({ length: 64 }, (_, i) => Math.floor(Math.abs(Math.sin(i + 1)) * 2 ** 32) >>> 0);

export function md5(b: Uint8Array): Uint8Array {
  const tam = (((b.length + 8) >> 6) + 1) << 6;
  const m = new Uint8Array(tam);
  m.set(b);
  m[b.length] = 0x80;
  const d = new DataView(m.buffer);
  d.setUint32(tam - 8, (b.length * 8) >>> 0, true);
  d.setUint32(tam - 4, Math.floor(b.length / 2 ** 29), true);
  const h = [0x67452301, 0xefcdab89, 0x98badcfe, 0x10325476];
  for (let o = 0; o < tam; o += 64) {
    let [a, e, c, g] = h as [number, number, number, number];
    for (let i = 0; i < 64; i++) {
      const volta = i >> 4;
      const f = volta === 0 ? (e & c) | (~e & g) : volta === 1 ? (g & e) | (~g & c) : volta === 2 ? e ^ c ^ g : c ^ (e | ~g);
      const k = volta === 0 ? i : volta === 1 ? (5 * i + 1) % 16 : volta === 2 ? (3 * i + 5) % 16 : (7 * i) % 16;
      const x = (a + f + SENOS[i]! + d.getUint32(o + k * 4, true)) | 0;
      const s = GIROS[volta * 4 + (i % 4)]!;
      [a, g, c, e] = [g, c, e, (e + ((x << s) | (x >>> (32 - s)))) | 0];
    }
    h[0] = (h[0]! + a) | 0;
    h[1] = (h[1]! + e) | 0;
    h[2] = (h[2]! + c) | 0;
    h[3] = (h[3]! + g) | 0;
  }
  const r = new DataView(new ArrayBuffer(16));
  h.forEach((x, i) => r.setInt32(i * 4, x, true));
  return new Uint8Array(r.buffer);
}

/** O RC4 com a chave dada: cada chamada devolve o próximo byte da máscara. */
function rc4(chave: Uint8Array): () => number {
  const s = Uint8Array.from({ length: 256 }, (_, i) => i);
  for (let i = 0, j = 0; i < 256; i++) {
    j = (j + s[i]! + chave[i % chave.length]!) & 255;
    [s[i], s[j]] = [s[j]!, s[i]!];
  }
  let i = 0;
  let j = 0;
  return () => {
    i = (i + 1) & 255;
    j = (j + s[i]!) & 255;
    [s[i], s[j]] = [s[j]!, s[i]!];
    return s[(s[i]! + s[j]!) & 255]!;
  };
}

const juntar = (...p: Uint8Array[]): Uint8Array => {
  const r = new Uint8Array(p.reduce((n, x) => n + x.length, 0));
  p.reduce((o, x) => (r.set(x, o), o + x.length), 0);
  return r;
};
const le32 = (n: number): Uint8Array => new Uint8Array([n & 255, (n >>> 8) & 255, (n >>> 16) & 255, (n >>> 24) & 255]);
const utf16 = (s: string): Uint8Array => new Uint8Array([...Array(s.length).keys()].flatMap((i) => [s.charCodeAt(i) & 255, s.charCodeAt(i) >> 8]));
const sha1 = async (b: Uint8Array): Promise<Uint8Array> => new Uint8Array(await globalThis.crypto.subtle.digest("SHA-1", new Uint8Array(b)));
const iguais = (a: Uint8Array, b: Uint8Array): boolean => a.length === b.length && a.every((x, i) => x === b[i]);

type ChaveDoBloco = (bloco: number) => Uint8Array | Promise<Uint8Array>;

/** Excel 97/2000: 40 bits. */
function chaveRc4(senha: string, sal: Uint8Array): ChaveDoBloco {
  const parte = juntar(md5(utf16(senha)).subarray(0, 5), sal);
  const h = md5(juntar(...Array.from({ length: 16 }, () => parte))).slice(0, 5);
  return (bloco) => md5(juntar(h, le32(bloco)));
}

/** Excel 2002/2003 (CryptoAPI): de 40 a 128 bits; a de 40 é completada com zeros. */
async function chaveCryptoApi(senha: string, sal: Uint8Array, bits: number): Promise<ChaveDoBloco> {
  const h = await sha1(juntar(sal, utf16(senha)));
  return async (bloco) => {
    const k = (await sha1(juntar(h, le32(bloco)))).subarray(0, bits / 8);
    return bits === 40 ? juntar(k, new Uint8Array(11)) : k;
  };
}

// ------------------------------------------------------------------ máscara XOR

const INICIAIS = [0xe1f0, 0x1d0f, 0xcc9c, 0x84c0, 0x110c, 0x0e10, 0xf1ce, 0x313e, 0x1872, 0xe139, 0xd40f, 0x84f9, 0x280c, 0xa96a, 0x4ec3];
const MATRIZ = [
  0xaefc, 0x4dd9, 0x9bb2, 0x2745, 0x4e8a, 0x9d14, 0x2a09, 0x7b61, 0xf6c2, 0xfda5, 0xeb6b, 0xc6f7, 0x9dcf, 0x2bbf, 0x4563, 0x8ac6, 0x05ad, 0x0b5a, 0x16b4, 0x2d68, 0x5ad0,
  0x0375, 0x06ea, 0x0dd4, 0x1ba8, 0x3750, 0x6ea0, 0xdd40, 0xd849, 0xa0b3, 0x5147, 0xa28e, 0x553d, 0xaa7a, 0x44d5, 0x6f45, 0xde8a, 0xad35, 0x4a4b, 0x9496, 0x390d, 0x721a,
  0xeb23, 0xc667, 0x9cef, 0x29ff, 0x53fe, 0xa7fc, 0x5fd9, 0x47d3, 0x8fa6, 0x0f6d, 0x1eda, 0x3db4, 0x7b68, 0xf6d0, 0xb861, 0x60e3, 0xc1c6, 0x93ad, 0x377b, 0x6ef6, 0xddec,
  0x45a0, 0x8b40, 0x06a1, 0x0d42, 0x1a84, 0x3508, 0x6a10, 0xaa51, 0x4483, 0x8906, 0x022d, 0x045a, 0x08b4, 0x1168, 0x76b4, 0xed68, 0xcaf1, 0x85c3, 0x1ba7, 0x374e, 0x6e9c,
  0x3730, 0x6e60, 0xdcc0, 0xa9a1, 0x4363, 0x86c6, 0x1dad, 0x3331, 0x6662, 0xccc4, 0x89a9, 0x0373, 0x06e6, 0x0dcc, 0x1021, 0x2042, 0x4084, 0x8108, 0x1231, 0x2462, 0x48c4,
];
const ENCHE = [0xbb, 0xff, 0xff, 0xba, 0xff, 0xff, 0xb9, 0x80, 0x00, 0xbe, 0x0f, 0x00, 0xbf, 0x0f, 0x00];

/** A chave, o conferidor e os 16 bytes da máscara para a senha (até 15 bytes). */
function mascaraXor(senha: Uint8Array): { chave: number; conferidor: number; mascara: Uint8Array } {
  const n = senha.length;
  let v = 0;
  for (const x of [...senha].reverse().concat(n)) v = ((v & 0x4000 ? 1 : 0) | ((v << 1) & 0x7fff)) ^ x;
  let chave = INICIAIS[n - 1]!;
  let k = MATRIZ.length - 1;
  for (const x of [...senha].reverse()) for (let bit = 0x40; bit; bit >>= 1) {
    if (x & bit) chave ^= MATRIZ[k]!;
    k--;
  }
  const girar = (x: number): number => ((x >> 1) | (x << 7)) & 255;
  // a senha completada até 16 bytes, com os bytes da chave alternados (o de baixo nas posições pares)
  const mascara = Uint8Array.from({ length: 16 }, (_, i) => girar((i < n ? senha[i]! : ENCHE[i - n]!) ^ (i % 2 ? chave >> 8 : chave & 255)));
  return { chave, conferidor: v ^ 0xce4b, mascara };
}

/** A senha como o Excel a guarda na máscara XOR: um byte por letra, até 15. */
const bytesDaSenha = (s: string): Uint8Array => Uint8Array.from([...s].slice(0, 15), (c) => c.charCodeAt(0) & 255 || c.charCodeAt(0) >> 8);

// ------------------------------------------------------------------ o fluxo

/** Percorre os trechos cifrados do fluxo (o miolo dos registros; do BoundSheet, tudo menos a posição da aba). */
function* trechosCifrados(f: Uint8Array): Generator<{ de: number; ate: number; registro: number }> {
  for (let o = 0; o + 4 <= f.length; ) {
    const tipo = f[o]! | (f[o + 1]! << 8);
    const tam = f[o + 2]! | (f[o + 3]! << 8);
    const ate = Math.min(f.length, o + 4 + tam);
    if (!EM_CLARO.has(tipo)) yield { de: o + 4 + (tipo === BOUNDSHEET ? 4 : 0), ate, registro: tam };
    o += 4 + tam;
  }
}

/** O RC4 é simétrico: a mesma conta cifra e decifra. A máscara anda com a posição no fluxo, mesmo nos bytes em claro. */
async function aplicarRc4(f: Uint8Array, chaveDoBloco: ChaveDoBloco): Promise<Uint8Array> {
  const mascara = new Uint8Array(f.length);
  for (let o = 0; o < f.length; o += BLOCO) {
    const k = chaveDoBloco(o / BLOCO);
    const proximo = rc4(k instanceof Uint8Array ? k : await k);
    for (let i = o; i < Math.min(f.length, o + BLOCO); i++) mascara[i] = proximo();
  }
  const saida = f.slice();
  for (const { de, ate } of trechosCifrados(f)) for (let i = de; i < ate; i++) saida[i] = f[i]! ^ mascara[i]!;
  return saida;
}

/**
 * Decifra um .xls: devolve o arquivo sem a senha (só com o fluxo da pasta de trabalho, que é o que o U2 lê),
 * ou null se a senha está errada.
 */
export async function descriptografarXls(bytes: Uint8Array, senha: string): Promise<Uint8Array | null> {
  const fluxo = fluxoDe(bytes);
  const pos = fluxo ? posicaoDoFilepass(fluxo.dados) : -1;
  if (!fluxo || pos < 0) throw new Error("Este arquivo não está criptografado.");
  const f = fluxo.dados;
  const r = f.slice(pos + 4, pos + 4 + (f[pos + 2]! | (f[pos + 3]! << 8)));
  const d = new DataView(r.buffer);
  const pronto = (claro: Uint8Array): Uint8Array => {
    claro.set([0, 0], pos); // sem o FILEPASS (as posições das abas continuam valendo)
    return escreverOle([{ nome: fluxo.nome, dados: claro }]);
  };
  const desconhecida = (): never => {
    throw new Error("Este tipo de criptografia de .xls não é suportado. Abra no Excel e salve como .xlsx.");
  };

  // Excel 5/95: só a chave e o conferidor; do 97 em diante, antes vem o tipo (0 = XOR, 1 = RC4)
  const xor = r.length === 4 ? 0 : r.length >= 6 && d.getUint16(0, true) === 0 ? 2 : -1;
  if (xor >= 0) {
    const s = bytesDaSenha(senha);
    if (!s.length) return null;
    const m = mascaraXor(s);
    if (m.chave !== d.getUint16(xor, true) || m.conferidor !== d.getUint16(xor + 2, true)) return null;
    const claro = f.slice();
    // a posição na máscara conta do fim do registro
    for (const { de, ate, registro } of trechosCifrados(f)) for (let i = de; i < ate; i++) {
      const x = f[i]! ^ m.mascara[(i + registro) % 16]!;
      claro[i] = ((x << 3) | (x >> 5)) & 255;
    }
    return pronto(claro);
  }
  if (r.length < 6 || d.getUint16(0, true) !== 1) return desconhecida();
  const maior = d.getUint16(2, true);
  const menor = d.getUint16(4, true);
  let chave: ChaveDoBloco;
  let conferidor: Uint8Array;
  let resumoCifrado: Uint8Array;
  let resumo: (b: Uint8Array) => Uint8Array | Promise<Uint8Array>;
  if (maior === 1 && menor === 1 && r.length >= 54) {
    chave = chaveRc4(senha, r.subarray(6, 22));
    conferidor = r.subarray(22, 38);
    resumoCifrado = r.subarray(38, 54);
    resumo = md5;
  } else if (maior >= 2 && maior <= 4 && menor === 2 && r.length >= 14) {
    const tamCab = d.getUint32(10, true);
    const v = 14 + tamCab;
    if (tamCab < 32 || v + 60 > r.length) return desconhecida();
    if (d.getUint32(14 + 8, true) !== 0x6801) return desconhecida(); // só RC4 existe no .xls
    chave = await chaveCryptoApi(senha, r.subarray(v + 4, v + 20), d.getUint32(14 + 16, true) || 40);
    conferidor = r.subarray(v + 20, v + 36);
    resumoCifrado = r.subarray(v + 40, v + 60);
    resumo = sha1;
  } else return desconhecida();
  const proximo = rc4(await chave(0));
  const claro = conferidor.map((x) => x ^ proximo());
  if (!iguais(await resumo(claro), resumoCifrado.map((x) => x ^ proximo()))) return null;
  return pronto(await aplicarRc4(f, chave));
}

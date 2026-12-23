/**
 * Os "giros" das senhas do Excel: SHA-512 repetido 100 mil vezes ou mais sobre 68 bytes (hash + contador).
 * A WebCrypto faz um por chamada assíncrona, e a espera custa muito mais que a conta. Aqui é tudo direto, em pares de
 * 32 bits, com uma pausa de vez em quando para a página não travar. Só para isto: o resto usa a WebCrypto.
 */

/** Primeiros 64 bits da parte fracionária da raiz (quadrada ou cúbica) de cada primo, como manda o FIPS 180-4. */
function constantes(quantos: number, grau: 2n | 3n): Int32Array {
  const r = new Int32Array(quantos * 2);
  let achados = 0;
  for (let n = 2; achados < quantos; n++) {
    let primo = true;
    for (let d = 2; d * d <= n; d++) if (n % d === 0) primo = false;
    if (!primo) continue;
    // raiz inteira de n * 2^(64 * grau), por bisseção
    const alvo = BigInt(n) << (64n * grau);
    let a = 0n;
    let b = 1n << 70n;
    while (b - a > 1n) {
      const m = (a + b) >> 1n;
      if (m ** grau <= alvo) a = m;
      else b = m;
    }
    r[achados * 2] = Number((a >> 32n) & 0xffffffffn) | 0;
    r[achados * 2 + 1] = Number(a & 0xffffffffn) | 0;
    achados++;
  }
  return r;
}

let K: Int32Array | null = null;
let H0: Int32Array | null = null;
const W = new Int32Array(160);

/** SHA-512 de uma mensagem que cabe num bloco só, já montada em `W` (32 palavras). Deixa o resultado em `s`. */
function bloco(s: Int32Array, k: Int32Array, h0: Int32Array): void {
  for (let i = 32; i < 160; i += 2) {
    const ah = W[i - 30]!, al = W[i - 29]!, bh = W[i - 4]!, bl = W[i - 3]!;
    const s0h = ((ah >>> 1) | (al << 31)) ^ ((ah >>> 8) | (al << 24)) ^ (ah >>> 7);
    const s0l = ((al >>> 1) | (ah << 31)) ^ ((al >>> 8) | (ah << 24)) ^ ((al >>> 7) | (ah << 25));
    const s1h = ((bh >>> 19) | (bl << 13)) ^ ((bl >>> 29) | (bh << 3)) ^ (bh >>> 6);
    const s1l = ((bl >>> 19) | (bh << 13)) ^ ((bh >>> 29) | (bl << 3)) ^ ((bl >>> 6) | (bh << 26));
    const lo = (W[i - 31]! >>> 0) + (s0l >>> 0) + (W[i - 13]! >>> 0) + (s1l >>> 0);
    W[i + 1] = lo | 0;
    W[i] = (W[i - 32]! + s0h + W[i - 14]! + s1h + Math.floor(lo / 4294967296)) | 0;
  }
  let ah = h0[0]!, al = h0[1]!, bh = h0[2]!, bl = h0[3]!, ch = h0[4]!, cl = h0[5]!, dh = h0[6]!, dl = h0[7]!;
  let eh = h0[8]!, el = h0[9]!, fh = h0[10]!, fl = h0[11]!, gh = h0[12]!, gl = h0[13]!, hh = h0[14]!, hl = h0[15]!;
  for (let i = 0; i < 160; i += 2) {
    const S1h = ((eh >>> 14) | (el << 18)) ^ ((eh >>> 18) | (el << 14)) ^ ((el >>> 9) | (eh << 23));
    const S1l = ((el >>> 14) | (eh << 18)) ^ ((el >>> 18) | (eh << 14)) ^ ((eh >>> 9) | (el << 23));
    const t1l = (hl >>> 0) + (S1l >>> 0) + (((el & fl) ^ (~el & gl)) >>> 0) + (k[i + 1]! >>> 0) + (W[i + 1]! >>> 0);
    const t1h = (hh + S1h + ((eh & fh) ^ (~eh & gh)) + k[i]! + W[i]! + Math.floor(t1l / 4294967296)) | 0;
    const S0h = ((ah >>> 28) | (al << 4)) ^ ((al >>> 2) | (ah << 30)) ^ ((al >>> 7) | (ah << 25));
    const S0l = ((al >>> 28) | (ah << 4)) ^ ((ah >>> 2) | (al << 30)) ^ ((ah >>> 7) | (al << 25));
    const t2l = (S0l >>> 0) + (((al & bl) ^ (al & cl) ^ (bl & cl)) >>> 0);
    const t2h = (S0h + ((ah & bh) ^ (ah & ch) ^ (bh & ch)) + Math.floor(t2l / 4294967296)) | 0;
    hh = gh; hl = gl; gh = fh; gl = fl; fh = eh; fl = el;
    const el2 = (dl >>> 0) + ((t1l | 0) >>> 0);
    eh = (dh + t1h + Math.floor(el2 / 4294967296)) | 0;
    el = el2 | 0;
    dh = ch; dl = cl; ch = bh; cl = bl; bh = ah; bl = al;
    const al2 = ((t1l | 0) >>> 0) + ((t2l | 0) >>> 0);
    ah = (t1h + t2h + Math.floor(al2 / 4294967296)) | 0;
    al = al2 | 0;
  }
  const v = [ah, al, bh, bl, ch, cl, dh, dl, eh, el, fh, fl, gh, gl, hh, hl];
  for (let i = 0; i < 16; i += 2) {
    const lo = (h0[i + 1]! >>> 0) + (v[i + 1]! >>> 0);
    s[i + 1] = lo | 0;
    s[i] = (h0[i]! + v[i]! + Math.floor(lo / 4294967296)) | 0;
  }
}

const POR_VEZ = 5000;
const trocar = (n: number): number => ((n & 0xff) << 24) | ((n & 0xff00) << 8) | ((n >>> 8) & 0xff00) | (n >>> 24);

/** Repete `giros` vezes h = SHA-512(h + i) ou, com `contadorAntes`, SHA-512(i + h); i são 4 bytes, o menor primeiro. */
export async function girarSha512(inicial: Uint8Array, giros: number, contadorAntes: boolean): Promise<Uint8Array> {
  K ??= constantes(80, 3n);
  H0 ??= constantes(8, 2n);
  const s = new Int32Array(16);
  const entrada = new DataView(inicial.buffer, inicial.byteOffset, 64);
  for (let i = 0; i < 16; i++) s[i] = entrada.getInt32(i * 4);
  for (let i = 0; i < giros; ) {
    // `W` é compartilhada, mas só entre pausas: cada volta a monta de novo
    for (const fim = Math.min(giros, i + POR_VEZ); i < fim; i++) {
      const o = contadorAntes ? 1 : 0;
      for (let j = 0; j < 16; j++) W[j + o] = s[j]!;
      W[contadorAntes ? 0 : 16] = trocar(i);
      W[17] = 0x80000000 | 0;
      W.fill(0, 18, 31);
      W[31] = 68 * 8;
      bloco(s, K, H0);
    }
    if (i < giros) await new Promise((r) => setTimeout(r));
  }
  const saida = new Uint8Array(64);
  const d = new DataView(saida.buffer);
  s.forEach((x, i) => d.setInt32(i * 4, x));
  return saida;
}

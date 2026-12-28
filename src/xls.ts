import { LIMITE_DE_CELULAS } from "./model";
import { Construtor } from "./construir";
import { INDEXADAS } from "./cores";
import type { Borda, Celula, Estilo, EstiloCondicional, Intervalo, Planilha, RegraCondicional, Validacao } from "./model";
import { decodificarFormula } from "./xlsbformula";
import { lerDicaDeLink, lerFormas, lerGrupoDeDesenhos, lerHlink, ultimaAncora } from "./xlsdesenho";
import { lerGraficoXls } from "./xlsgrafico";
import { resolverTamanho } from "./xlsx";
import type { Grafico, Imagem, Link } from "./model";
import { FORMATOS_EMBUTIDOS, PT_BR, type Regiao } from "./numfmt";

/** Leitor de .xls (Excel 97-2003, BIFF8 dentro de um arquivo composto OLE): valores, formatos, fontes, cores, bordas, mesclagens, tamanhos e painéis. Fórmulas vêm só com o resultado salvo. */

const ASSINATURA_OLE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
export const ehOle = (b: Uint8Array): boolean => ASSINATURA_OLE.every((x, i) => b[i] === x);

// ------------------------------------------------------------------ arquivo composto (CFB)

const FIM = 0xfffffffe;

export function lerFluxoOle(bytes: Uint8Array, nomes: string[]): Uint8Array | null {
  const d = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const u32 = (o: number): number => d.getUint32(o, true);
  const tamSetor = 1 << d.getUint16(0x1e, true);
  const tamMini = 1 << d.getUint16(0x20, true);
  const corte = u32(0x38);
  const setor = (n: number): number => (n + 1) * tamSetor;
  // DIFAT: 109 no cabeçalho e o resto encadeado
  const difat: number[] = [];
  for (let i = 0; i < 109; i++) difat.push(u32(0x4c + i * 4));
  for (let s = u32(0x44), voltas = 0; s < FIM && voltas < 10_000; voltas++) {
    const o = setor(s);
    for (let i = 0; i < tamSetor / 4 - 1; i++) difat.push(u32(o + i * 4));
    s = u32(o + tamSetor - 4);
  }
  const fat: number[] = [];
  for (const s of difat.slice(0, u32(0x2c))) {
    const o = setor(s);
    if (o + tamSetor > bytes.length) break;
    for (let i = 0; i < tamSetor / 4; i++) fat.push(u32(o + i * 4));
  }
  const cadeia = (inicio: number, tabela: number[]): number[] => {
    const lista: number[] = [];
    const vistos = new Set<number>();
    for (let s = inicio; s < FIM && !vistos.has(s) && s < tabela.length + 1; s = tabela[s] ?? FIM) {
      vistos.add(s);
      lista.push(s);
    }
    return lista;
  };
  const juntar = (setores: number[], tam: number, base: (n: number) => number, fonte: Uint8Array): Uint8Array => {
    const saida = new Uint8Array(setores.length * tam);
    setores.forEach((s, i) => saida.set(fonte.subarray(base(s), base(s) + tam), i * tam));
    return saida;
  };
  const diretorio = juntar(cadeia(u32(0x30), fat), tamSetor, setor, bytes);
  const dd = new DataView(diretorio.buffer);
  const entradas: Array<{ nome: string; tipo: number; inicio: number; tamanho: number }> = [];
  for (let o = 0; o + 128 <= diretorio.length; o += 128) {
    const len = dd.getUint16(o + 64, true);
    let nome = "";
    for (let i = 0; i < Math.max(0, len / 2 - 1); i++) nome += String.fromCharCode(dd.getUint16(o + i * 2, true));
    entradas.push({ nome, tipo: diretorio[o + 66]!, inicio: dd.getUint32(o + 116, true), tamanho: dd.getUint32(o + 120, true) });
  }
  const raiz = entradas.find((e) => e.tipo === 5);
  const alvo = entradas.find((e) => e.tipo === 2 && nomes.includes(e.nome));
  if (!alvo) return null;
  if (alvo.tamanho >= corte || !raiz) return juntar(cadeia(alvo.inicio, fat), tamSetor, setor, bytes).subarray(0, alvo.tamanho);
  const miniFat: number[] = [];
  const mf = juntar(cadeia(u32(0x3c), fat), tamSetor, setor, bytes);
  for (let i = 0; i + 4 <= mf.length; i += 4) miniFat.push(new DataView(mf.buffer).getUint32(i, true));
  const miniFluxo = juntar(cadeia(raiz.inicio, fat), tamSetor, setor, bytes);
  return juntar(cadeia(alvo.inicio, miniFat), tamMini, (n) => n * tamMini, miniFluxo).subarray(0, alvo.tamanho);
}

// ------------------------------------------------------------------ BIFF8

interface Registro {
  tipo: number;
  dados: Uint8Array;
  /** Registros CONTINUE que vêm logo depois (textos longos da SST). */
  continuacoes: Uint8Array[];
  pos: number;
}

function registros(fluxo: Uint8Array): Registro[] {
  const d = new DataView(fluxo.buffer, fluxo.byteOffset, fluxo.byteLength);
  const lista: Registro[] = [];
  for (let o = 0; o + 4 <= fluxo.length; ) {
    const tipo = d.getUint16(o, true);
    const len = d.getUint16(o + 2, true);
    const dados = fluxo.subarray(o + 4, o + 4 + len);
    if (tipo === 0x003c && lista.length) lista[lista.length - 1]!.continuacoes.push(dados);
    else lista.push({ tipo, dados, continuacoes: [], pos: o });
    o += 4 + len;
  }
  return lista;
}

/** Os dados de um registro com as continuações emendadas (desenhos grandes vêm em vários CONTINUE). */
function juntarRegistro(r: Registro): Uint8Array {
  if (!r.continuacoes.length) return r.dados;
  const partes = [r.dados, ...r.continuacoes];
  const out = new Uint8Array(partes.reduce((s, p) => s + p.length, 0));
  let o = 0;
  for (const p of partes) {
    out.set(p, o);
    o += p.length;
  }
  return out;
}

/** Leitor que atravessa as continuações: no começo de cada uma, um texto em andamento traz de novo o byte de compressão. */
class Cursor {
  #partes: Uint8Array[];
  #i = 0;
  #o = 0;
  constructor(partes: Uint8Array[]) {
    this.#partes = partes;
  }
  get #atual(): Uint8Array {
    return this.#partes[this.#i] ?? new Uint8Array();
  }
  #avancarSeFim(): boolean {
    if (this.#o >= this.#atual.length && this.#i < this.#partes.length - 1) {
      this.#i++;
      this.#o = 0;
      return true;
    }
    return false;
  }
  get fim(): boolean {
    return this.#i >= this.#partes.length - 1 && this.#o >= this.#atual.length;
  }
  u8(): number {
    this.#avancarSeFim();
    return this.#atual[this.#o++] ?? 0;
  }
  u16(): number {
    return this.u8() | (this.u8() << 8);
  }
  u32(): number {
    return (this.u16() | (this.u16() << 16)) >>> 0;
  }
  pular(n: number): void {
    for (let k = 0; k < n; k++) this.u8();
  }
  caracteres(n: number, largo: boolean): string {
    let s = "";
    let wide = largo;
    for (let k = 0; k < n; k++) {
      if (this.#o >= this.#atual.length && this.#avancarSeFim()) wide = (this.u8() & 1) === 1;
      s += String.fromCharCode(wide ? this.u16() : this.u8());
    }
    return s;
  }
  /** XLUnicodeString (com u16 ou u8 de tamanho). */
  texto(tam8 = false): string {
    const n = tam8 ? this.u8() : this.u16();
    const f = this.u8();
    const runs = f & 0x08 ? this.u16() : 0;
    const ext = f & 0x04 ? this.u32() : 0;
    const s = this.caracteres(n, (f & 1) === 1);
    this.pular(runs * 4 + ext);
    return s;
  }
}

export const ERROS: Record<number, string> = { 0x00: "#NULL!", 0x07: "#DIV/0!", 0x0f: "#VALUE!", 0x17: "#REF!", 0x1d: "#NAME?", 0x24: "#NUM!", 0x2a: "#N/A" };
export const BORDAS = ["", "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot", "mediumDashDotDot", "slantDashDot"];
export const HORIZ: Array<Estilo["alinhamentoH"]> = ["general", "left", "center", "right", "fill", "justify", "center", "justify"];

export function rk(v: number): number {
  const n = v & 2 ? v >> 2 : (() => {
    const b = new DataView(new ArrayBuffer(8));
    b.setUint32(4, v & 0xfffffffc, true);
    return b.getFloat64(0, true);
  })();
  return v & 1 ? n / 100 : n;
}

// ------------------------------------------------------------------ formatação condicional e validação (BIFF8)

/** SqRefU: quantidade (2 bytes) e intervalos de 8 bytes (linha 1, linha 2, coluna 1, coluna 2). */
function sqrefDe(dados: Uint8Array, o: number): Intervalo[] | null {
  if (o + 2 > dados.length) return null;
  const d = new DataView(dados.buffer, dados.byteOffset, dados.byteLength);
  const n = d.getUint16(o, true);
  const lista: Intervalo[] = [];
  for (let i = 0; i < n && o + 2 + i * 8 + 8 <= dados.length; i++) {
    const p = o + 2 + i * 8;
    lista.push({ l1: d.getUint16(p, true), l2: d.getUint16(p + 2, true), c1: d.getUint16(p + 4, true), c2: d.getUint16(p + 6, true) });
  }
  return lista;
}

type Decod = (rgce: Uint8Array, l: number, c: number) => string | null;
const OPERADORES_BIFF = ["", "between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"];

/**
 * CF (0x01B1): tipo (1 valor da célula, 2 fórmula), operador, tamanhos das fórmulas, o estilo (DXFN) e as fórmulas.
 * Do estilo: cor e estilo da letra e o preenchimento.
 */
function regraCondicionalBiff8(dados: Uint8Array, intervalos: Intervalo[], cor: (i: number) => string | undefined, decod: Decod, prioridade: number): RegraCondicional | null {
  if (dados.length < 12) return null;
  const d = new DataView(dados.buffer, dados.byteOffset, dados.byteLength);
  const tipo = dados[0]!;
  const op = dados[1]!;
  const cce1 = d.getUint16(2, true);
  const cce2 = d.getUint16(4, true);
  const flags = d.getUint32(6, true);
  const flags2 = d.getUint16(10, true);
  let o = 12;
  const estilo: EstiloCondicional = {};
  try {
    if (flags & (1 << 25)) o += flags2 & 1 ? 2 + d.getUint16(o, true) : 2; // formato de número
    if (flags & (1 << 26)) { // fonte (118 bytes)
      const ts = d.getUint32(o + 68, true);
      const bls = d.getUint16(o + 72, true);
      const uls = dados[o + 76]!;
      const icv = d.getInt32(o + 80, true);
      const tsNinch = d.getUint32(o + 88, true);
      const ulsNinch = d.getUint32(o + 96, true);
      const blsNinch = d.getUint32(o + 100, true);
      if (!(tsNinch & 2)) estilo.italico = (ts & 2) !== 0;
      if (!(tsNinch & 0x80)) estilo.tachado = (ts & 0x80) !== 0;
      if (!blsNinch) estilo.negrito = bls >= 700;
      if (!ulsNinch) estilo.sublinhado = uls !== 0;
      const c = icv >= 0 && icv !== 0x7fff ? cor(icv) : undefined;
      if (c) estilo.cor = c;
      o += 118;
    }
    if (flags & (1 << 27)) o += 8; // alinhamento
    if (flags & (1 << 28)) o += 8; // bordas
    if (flags & (1 << 29)) { // preenchimento
      const cores = d.getUint16(o + 2, true);
      const fundo = cor((cores >> 7) & 0x7f) ?? cor(cores & 0x7f);
      if (fundo) estilo.fundo = fundo;
      o += 4;
    }
    if (flags & (1 << 30)) o += 2; // proteção
    if (o + cce1 + cce2 > dados.length) return null;
    const { l1, c1 } = intervalos[0]!;
    const formulas = [cce1 ? decod(dados.subarray(o, o + cce1), l1, c1) : null, cce2 ? decod(dados.subarray(o + cce1, o + cce1 + cce2), l1, c1) : null].filter((x): x is string => x !== null);
    if ((tipo !== 1 && tipo !== 2) || !formulas.length) return null;
    return {
      intervalos,
      tipo: tipo === 1 ? "cellIs" : "expression",
      prioridade,
      formulas: tipo === 1 ? formulas : formulas.slice(0, 1),
      ...(tipo === 1 ? { operador: OPERADORES_BIFF[op] || "between" } : {}),
      ...(Object.keys(estilo).length ? { estilo } : {}),
    };
  } catch {
    return null;
  }
}

/** DV (0x01BE): bandeiras, os quatro textos, as duas fórmulas e os intervalos. */
function validacaoBiff8(dados: Uint8Array, decod: Decod): Validacao | null {
  try {
    const d = new DataView(dados.buffer, dados.byteOffset, dados.byteLength);
    const f = d.getUint32(0, true);
    let o = 4;
    const texto = (): string => {
      const n = d.getUint16(o, true);
      const largo = dados[o + 2]! & 1;
      let t = "";
      for (let i = 0; i < n; i++) t += String.fromCharCode(largo ? d.getUint16(o + 3 + i * 2, true) : dados[o + 3 + i]!);
      o += 3 + n * (largo ? 2 : 1);
      return t === "\u0000" ? "" : t;
    };
    const tituloEntrada = texto();
    const tituloErro = texto();
    const mensagemEntrada = texto();
    const mensagemErro = texto();
    const rgces: Uint8Array[] = [];
    for (let k = 0; k < 2; k++) {
      const cce = d.getUint16(o, true);
      rgces.push(dados.subarray(o + 4, o + 4 + cce));
      o += 4 + cce;
    }
    const intervalos = sqrefDe(dados, o);
    if (!intervalos?.length) return null;
    const { l1, c1 } = intervalos[0]!;
    const tipos: Array<Validacao["tipo"]> = ["any", "whole", "decimal", "list", "date", "time", "textLength", "custom"];
    const tipo = tipos[f & 0x0f] ?? "any";
    let formula1 = rgces[0]!.length ? (decod(rgces[0]!, l1, c1) ?? undefined) : undefined;
    const formula2 = rgces[1]!.length ? (decod(rgces[1]!, l1, c1) ?? undefined) : undefined;
    if (tipo === "list" && formula1 && /^".*"$/s.test(formula1)) formula1 = formula1.replace(/\u0000/g, ",");
    const operador = OPERADORES_BIFF[((f >>> 20) & 0x0f) + 1];
    const estilos: Array<Validacao["estiloErro"]> = ["stop", "warning", "information"];
    const est = (f >>> 4) & 7;
    return {
      intervalos,
      tipo,
      ...(operador && operador !== "between" && tipo !== "list" && tipo !== "custom" && tipo !== "any" ? { operador } : {}),
      ...(formula1 !== undefined ? { formula1 } : {}),
      ...(formula2 !== undefined ? { formula2 } : {}),
      permitirVazio: (f & 0x100) !== 0,
      mostrarSeta: (f & 0x200) === 0,
      mostrarErro: (f & 0x80000) !== 0,
      ...(est ? { estiloErro: estilos[est] } : {}),
      ...(tituloErro ? { tituloErro } : {}),
      ...(mensagemErro ? { mensagemErro } : {}),
      mostrarEntrada: (f & 0x40000) !== 0,
      ...(tituloEntrada ? { tituloEntrada } : {}),
      ...(mensagemEntrada ? { mensagemEntrada } : {}),
    };
  } catch {
    return null;
  }
}

/** Páginas de código do registro CODEPAGE (BIFF5) para o TextDecoder. */
const PAGINAS_DE_CODIGO: Record<number, string> = {
  437: "windows-1252", 850: "windows-1252", 874: "windows-874", 932: "shift_jis", 936: "gbk", 949: "euc-kr", 950: "big5",
  1250: "windows-1250", 1251: "windows-1251", 1252: "windows-1252", 1253: "windows-1253", 1254: "windows-1254",
  1255: "windows-1255", 1256: "windows-1256", 1257: "windows-1257", 1258: "windows-1258", 10000: "macintosh", 32769: "windows-1252",
};

/**
 * XF do BIFF5 (16 bytes): fonte, formato, alinhamento (byte 6) e, nos bytes 8 a 15, preenchimento e bordas
 * em outra ordem que a do BIFF8.
 */
function xfBiff5(dados: Uint8Array, fontes: Array<Partial<Estilo>>, formatos: Map<number, string>, cor: (i: number) => string | undefined): Partial<Estilo> {
  const d = new DataView(dados.buffer, dados.byteOffset, dados.byteLength);
  const ifnt = d.getUint16(0, true);
  const ifmt = d.getUint16(2, true);
  const al = dados[6] ?? 0;
  const e: Partial<Estilo> = { ...(fontes[ifnt >= 4 ? ifnt - 1 : ifnt] ?? {}) };
  e.formato = formatos.get(ifmt) ?? FORMATOS_EMBUTIDOS[ifmt] ?? "General";
  e.alinhamentoH = HORIZ[al & 7] ?? "general";
  e.alinhamentoV = ((al >> 4) & 7) === 0 ? "top" : ((al >> 4) & 7) === 1 ? "center" : "bottom";
  if (al & 8) e.quebra = true;
  if (dados.length < 16) return e;
  const a = d.getUint32(8, true); // cor da frente (0-6), de fundo (7-13), padrão (16-21), linha de baixo (22-24) e cor (25-31)
  const b = d.getUint32(12, true); // em cima (0-2), esquerda (3-5), direita (6-8) e as cores (9-15, 16-22, 23-29)
  const lado = (estilo: number, icv: number): Borda | undefined => (estilo ? { estilo: BORDAS[estilo] ?? "thin", cor: cor(icv) ?? "#000000" } : undefined);
  const bordas: Estilo["bordas"] = {};
  const baixo = lado((a >>> 22) & 7, (a >>> 25) & 0x7f);
  const cima = lado(b & 7, (b >>> 9) & 0x7f);
  const esq = lado((b >>> 3) & 7, (b >>> 16) & 0x7f);
  const dir = lado((b >>> 6) & 7, (b >>> 23) & 0x7f);
  if (esq) bordas.esq = esq;
  if (dir) bordas.dir = dir;
  if (cima) bordas.cima = cima;
  if (baixo) bordas.baixo = baixo;
  e.bordas = bordas;
  if ((a >>> 16) & 0x3f) {
    const fundo = cor(a & 0x7f);
    if (fundo) e.fundo = fundo;
  }
  return e;
}

export interface OpcoesXls {
  regiao?: Regiao;
  maxCelulas?: number;
}

export function lerXls(bytes: Uint8Array, opcoes: OpcoesXls = {}): Planilha {
  const fluxo = lerFluxoOle(bytes, ["Workbook", "Book"]);
  if (!fluxo) throw new Error("Arquivo .xls inválido (ou é outro documento do Office).");
  const regs = registros(fluxo);
  const bof = regs[0];
  const versao = bof && bof.dados.length >= 2 ? new DataView(bof.dados.buffer, bof.dados.byteOffset).getUint16(0, true) : 0;
  if (!bof || bof.tipo !== 0x0809 || (versao !== 0x0600 && versao !== 0x0500)) {
    throw new Error("Esta versão do .xls (Excel 4 ou anterior) não é suportada. Abra no Excel e salve como .xlsx.");
  }
  // Excel 5 e 95 (BIFF5): textos de 8 bits na página de código do arquivo, sem tabela de textos, e referências menores
  // nas fórmulas
  const b5 = versao === 0x0500;
  let decodificador = new TextDecoder("windows-1252");
  /** Texto do BIFF5: tamanho (1 ou 2 bytes) e os bytes na página de código. */
  const texto5 = (dados: Uint8Array, o: number, tam: 1 | 2): string => {
    if (o + tam > dados.length) return "";
    const n = tam === 1 ? dados[o]! : dados[o]! | (dados[o + 1]! << 8);
    return decodificador.decode(dados.subarray(o + tam, Math.min(dados.length, o + tam + n)));
  };
  const b = new Construtor(opcoes.regiao ?? PT_BR);
  const maxCelulas = opcoes.maxCelulas ?? LIMITE_DE_CELULAS;

  const paleta = [...INDEXADAS];
  const fontes: Array<Partial<Estilo>> = [];
  const formatos = new Map<number, string>();
  const xfs: Array<Partial<Estilo>> = [];
  const sst: string[] = [];
  const abas: Array<{ nome: string; pos: number; oculta: boolean }> = [];
  let base1904 = false;
  const todasAbas: string[] = [];
  const nomesBrutos: Array<{ nome: string; rgce: Uint8Array; itab: number; embutido: boolean }> = []; // na ordem do arquivo: PtgName usa o número
  const supInterna: boolean[] = [];
  const xtis: Array<{ sup: number; a: number; b: number }> = [];
  let figuras: Array<{ mime: string; dados: Uint8Array } | null> = [];

  const cor = (i: number): string | undefined => (i >= 8 && i < 64 ? paleta[i] : i < 8 ? paleta[i] : undefined);

  // a paleta (PALETTE) vem depois das fontes e dos XFs no arquivo do Excel: lida antes, para as cores saírem certas
  for (let i = 1; i < regs.length && regs[i]!.tipo !== 0x000a; i++) {
    const r = regs[i]!;
    if (r.tipo !== 0x0092 || r.dados.length < 2) continue;
    const n = new DataView(r.dados.buffer, r.dados.byteOffset, r.dados.byteLength).getUint16(0, true);
    for (let j = 0; j < n && 2 + j * 4 + 3 <= r.dados.length; j++) paleta[8 + j] = `#${[0, 1, 2].map((x) => r.dados[2 + j * 4 + x]!.toString(16).padStart(2, "0")).join("").toUpperCase()}`;
  }
  let k = 1;
  for (; k < regs.length && regs[k]!.tipo !== 0x000a; k++) {
    const r = regs[k]!;
    const d = new DataView(r.dados.buffer, r.dados.byteOffset, r.dados.byteLength);
    const c = new Cursor([r.dados, ...r.continuacoes]);
    switch (r.tipo) {
      case 0x002f: throw new Error("Este .xls está protegido por senha.");
      case 0x0042: { // CODEPAGE
        const cp = d.getUint16(0, true);
        const nome = PAGINAS_DE_CODIGO[cp];
        if (nome) {
          try {
            decodificador = new TextDecoder(nome);
          } catch {
            /* página que o ambiente não conhece: fica a 1252 */
          }
        }
        break;
      }
      case 0x0022: base1904 = d.getUint16(0, true) === 1; break;
      case 0x0092: {
        const n = d.getUint16(0, true);
        // registro curto (arquivo mal formado): lê só as cores que vieram inteiras
        for (let i = 0; i < n && 2 + i * 4 + 3 <= r.dados.length; i++) paleta[8 + i] = `#${[0, 1, 2].map((j) => r.dados[2 + i * 4 + j]!.toString(16).padStart(2, "0")).join("").toUpperCase()}`;
        break;
      }
      case 0x0031: {
        c.pular(14);
        const grbit = d.getUint16(2, true);
        const icv = d.getUint16(4, true);
        const f: Partial<Estilo> = { tamanho: d.getUint16(0, true) / 20, fonte: b5 ? texto5(r.dados, 14, 1) : c.texto(true) };
        if (d.getUint16(6, true) >= 700) f.negrito = true;
        if (grbit & 0x02) f.italico = true;
        if (grbit & 0x08) f.tachado = true;
        const u = r.dados[10];
        if (u) f.sublinhado = true;
        if (u === 2 || u === 0x22) f.sublinhadoDuplo = true;
        const pos = d.getUint16(8, true);
        if (pos === 1 || pos === 2) f.posicao = pos === 1 ? "sobrescrito" : "subscrito";
        const hex = icv !== 0x7fff && icv !== 64 ? cor(icv) : undefined;
        if (hex && hex !== "#000000") f.cor = hex;
        fontes.push(f);
        break;
      }
      case 0x041e: {
        const id = c.u16();
        formatos.set(id, b5 ? texto5(r.dados, 2, 1) : c.texto());
        break;
      }
      case 0x00e0: if (b5) {
        xfs.push(xfBiff5(r.dados, fontes, formatos, cor));
        break;
      } else {
        const ifnt = d.getUint16(0, true);
        const ifmt = d.getUint16(2, true);
        const al = r.dados[6]!;
        const b1 = d.getUint32(10, true);
        const b2 = d.getUint32(14, true);
        const cores = d.getUint16(18, true);
        const e: Partial<Estilo> = { ...(fontes[ifnt >= 4 ? ifnt - 1 : ifnt] ?? {}) };
        e.formato = formatos.get(ifmt) ?? FORMATOS_EMBUTIDOS[ifmt] ?? "General";
        e.alinhamentoH = HORIZ[al & 7] ?? "general";
        e.alinhamentoV = ((al >> 4) & 7) === 0 ? "top" : ((al >> 4) & 7) === 1 ? "center" : "bottom";
        if (al & 8) e.quebra = true;
        const bordas: Estilo["bordas"] = {};
        const lado = (estilo: number, icv: number): Borda | undefined => (estilo ? { estilo: BORDAS[estilo] ?? "thin", cor: cor(icv) ?? "#000000" } : undefined);
        const esq = lado(b1 & 15, (b1 >>> 16) & 0x7f);
        const dir = lado((b1 >>> 4) & 15, (b1 >>> 23) & 0x7f);
        const cima = lado((b1 >>> 8) & 15, b2 & 0x7f);
        const baixo = lado((b1 >>> 12) & 15, (b2 >>> 7) & 0x7f);
        if (esq) bordas.esq = esq;
        if (dir) bordas.dir = dir;
        if (cima) bordas.cima = cima;
        if (baixo) bordas.baixo = baixo;
        e.bordas = bordas;
        if ((b2 >>> 26) & 0x3f) {
          const fundo = cor(cores & 0x7f);
          if (fundo) e.fundo = fundo;
        }
        xfs.push(e);
        break;
      }
      case 0x00fc: {
        c.pular(4);
        const n = c.u32();
        for (let i = 0; i < n && !c.fim; i++) sst.push(c.texto());
        break;
      }
      case 0x0018: if (b5) { // NAME do BIFF5: o nome em bytes logo depois dos 14 do começo
        const inteiro = r.dados.length >= 14 && !r.continuacoes.length;
        const cch = inteiro ? r.dados[3]! : 0;
        const cce = inteiro ? d.getUint16(4, true) : 0;
        const ok = cch > 0 && 14 + cch + cce <= r.dados.length;
        nomesBrutos.push({
          nome: ok ? decodificador.decode(r.dados.subarray(14, 14 + cch)) : "", rgce: r.dados.subarray(14 + cch, 14 + cch + cce),
          itab: ok ? d.getUint16(8, true) : 0, embutido: !ok || (d.getUint16(0, true) & 0x20) !== 0,
        });
        break;
      } else if (r.dados.length < 16 || r.continuacoes.length) nomesBrutos.push({ nome: "", rgce: new Uint8Array(0), itab: 0, embutido: true }); // ilegível: ocupa o número, mas não vira nome
      else { // NAME: bandeiras, tamanhos, aba (1 = primeira, 0 = todas), nome e fórmula
        const flags = d.getUint16(0, true);
        const cch = r.dados[3]!;
        const cce = d.getUint16(4, true);
        const largo = (r.dados[14] ?? 0) & 1;
        const fimNome = 15 + cch * (largo ? 2 : 1);
        let nome = "";
        for (let i = 0; i < cch; i++) nome += String.fromCharCode(largo ? d.getUint16(15 + i * 2, true) : r.dados[15 + i]!);
        if (fimNome + cce <= r.dados.length) nomesBrutos.push({ nome, rgce: r.dados.subarray(fimNome, fimNome + cce), itab: d.getUint16(8, true), embutido: (flags & 0x20) !== 0 });
        else nomesBrutos.push({ nome, rgce: new Uint8Array(0), itab: 0, embutido: true });
        break;
      }
      case 0x00eb: figuras = lerGrupoDeDesenhos(juntarRegistro(r)); break; // grupo de desenhos: as imagens da pasta
      case 0x01ae: supInterna.push(r.dados.length >= 4 && d.getUint16(2, true) === 0x0401); break; // SupBook: 0x0401 = esta pasta de trabalho
      case 0x0017: { // ExternSheet: (livro, primeira aba, última aba)
        const n = d.getUint16(0, true);
        for (let i = 0; i < n && 2 + i * 6 + 6 <= r.dados.length; i++) xtis.push({ sup: d.getUint16(2 + i * 6, true), a: d.getUint16(4 + i * 6, true), b: d.getUint16(6 + i * 6, true) });
        break;
      }
      case 0x0085: {
        const pos = d.getUint32(0, true);
        const tipoAba = r.dados[5]!;
        const cc = new Cursor([r.dados.subarray(6)]);
        // tipo 0 = planilha; gráficos e macros em abas próprias ficam de fora
        const nomeAba = b5 ? texto5(r.dados, 6, 1) : cc.texto(true);
        todasAbas.push(nomeAba);
        if (tipoAba === 0) abas.push({ nome: nomeAba, pos, oculta: r.dados[4]! !== 0 });
        break;
      }
      default: break;
    }
  }

  const indiceDoXf = new Map<number, number>();
  const estiloDoXf = (i: number): number => {
    let e = indiceDoXf.get(i);
    if (e === undefined) {
      e = xfs[i] ? b.estilo(xfs[i]!) : 0;
      indiceDoXf.set(i, e);
    }
    return e;
  };
  const nomeDaRef = (i: number): string | null => {
    const x = xtis[i];
    if (!x || !supInterna[x.sup] || x.a !== x.b) return null;
    return todasAbas[x.a] ?? null;
  };
  /** Decifra uma fórmula do arquivo, na versão dele. */
  const decodificarAqui = (rgce: Uint8Array, l: number, c: number): string | null =>
    decodificarFormula(rgce, {
      aba: nomeDaRef, nome: nomeDeFormula, l, c, b8: true,
      // no BIFF5 a referência diz as abas pelo número; negativa = desta pasta de trabalho
      ...(b5 ? { b5: { texto: (x) => decodificador.decode(x), aba: (ext, de, ate) => (ext < 0 && de === ate ? (todasAbas[de] ?? null) : null) } } : {}),
    });
  const textoDoNome: Array<string | null> = nomesBrutos.map((x) => (x.embutido || !x.nome ? null : x.nome));
  const nomeDeFormula = (i: number): string | null => textoDoNome[i - 1] ?? null;
  const nomesDefinidos: Array<{ nome: string; ref: string; aba: string | null }> = [];
  nomesBrutos.forEach((x, i) => {
    if (!textoDoNome[i]) return;
    const ref = x.rgce.length ? decodificarAqui(x.rgce, 0, 0) : null;
    if (ref) nomesDefinidos.push({ nome: x.nome, ref, aba: x.itab === 0 ? null : (todasAbas[x.itab - 1] ?? null) });
    else textoDoNome[i] = null; // sem decifrar a definição, quem usa o nome fica só com o valor salvo
  });
  const porPosicao = new Map(regs.map((r, i) => [r.pos, i]));
  let total = 0;
  for (const info of abas) {
    const inicio = porPosicao.get(info.pos);
    if (inicio === undefined) continue;
    const aba = b.aba(info.nome.slice(0, 31));
    if (info.oculta) aba.oculta = "hidden";
    let congelado = false;
    let painel: [number, number] = [0, 0];
    let formulaPendente: { l: number; c: number; xf: number; rgce: Uint8Array | null } | null = null;
    let intervalosCf: Intervalo[] | null = null;
    let prioridadeCf = 0;
    const pendentes: Array<{ l: number; c: number; cel: Celula }> = [];
    const links = new Map<string, Link>();
    const dicas: Array<{ l: number; c: number; dica: string }> = [];
    const formas: ReturnType<typeof lerFormas> = [];
    let ancora: ReturnType<typeof ultimaAncora> = null;
    const graficos: Array<{ g: NonNullable<ReturnType<typeof lerGraficoXls>["grafico"]>; a: NonNullable<ReturnType<typeof ultimaAncora>> }> = [];
    const compartilhadas: Array<{ l1: number; l2: number; c1: number; c2: number; rgce: Uint8Array }> = [];
    const comFormula = (cel: Celula | undefined, l: number, c: number, rgce: Uint8Array | null): void => {
      if (!cel || !rgce || !rgce.length) return;
      if (rgce[0] === 0x01) pendentes.push({ l, c, cel });
      else {
        const f = decodificarAqui(rgce, l, c);
        if (f) cel.formula = f;
      }
    };
    const pôr = (l: number, c: number, xf: number, valor: string | number | boolean | null, erro = false): Celula | undefined => {
      if (++total > maxCelulas) {
        aba.cortada = true;
        return undefined;
      }
      const est = estiloDoXf(xf);
      const v = typeof valor === "number" && base1904 && /[dmy]/i.test(b.planilha.estilos[est]?.formato.replace(/"[^"]*"|\[[^\]]*\]/g, "") ?? "") ? valor + 1462 : valor;
      return b.celula(aba, l, c, v, est, erro ? { erro: true } : {});
    };
    for (let k2 = inicio + 1; k2 < regs.length; k2++) {
      const r = regs[k2]!;
      if (r.tipo === 0x0809) { // gráfico (ou outra sub-sequência) dentro da aba: lê até o EOF dele e segue a aba
        const x = lerGraficoXls(regs, k2, (rgce) => decodificarAqui(rgce, 0, 0));
        if (x.grafico && ancora && !b5) graficos.push({ g: x.grafico, a: ancora });
        ancora = null;
        k2 = x.fim;
        continue;
      }
      if (r.tipo === 0x000a) break;
      const d = new DataView(r.dados.buffer, r.dados.byteOffset, r.dados.byteLength);
      const l = r.dados.length >= 4 ? d.getUint16(0, true) : 0;
      const c = r.dados.length >= 4 ? d.getUint16(2, true) : 0;
      const xf = r.dados.length >= 6 ? d.getUint16(4, true) : 0;
      switch (r.tipo) {
        case 0x00fd: pôr(l, c, xf, sst[d.getUint32(6, true)] ?? ""); break;
        case 0x0204: case 0x00d6: pôr(l, c, xf, b5 ? texto5(r.dados, 6, 2) : new Cursor([r.dados.subarray(6), ...r.continuacoes]).texto()); break;
        case 0x0203: pôr(l, c, xf, d.getFloat64(6, true)); break;
        case 0x027e: pôr(l, c, xf, rk(d.getUint32(6, true))); break;
        case 0x00bd: {
          const ultima = d.getUint16(r.dados.length - 2, true);
          for (let col = c, o = 4; col <= ultima; col++, o += 6) pôr(l, col, d.getUint16(o, true), rk(d.getUint32(o + 2, true)));
          break;
        }
        case 0x0205: {
          const v = r.dados[6]!;
          if (r.dados[7]) pôr(l, c, xf, ERROS[v] ?? "#N/A", true);
          else pôr(l, c, xf, v === 1);
          break;
        }
        case 0x0201: {
          const e = xfs[xf];
          if (e?.fundo || Object.keys(e?.bordas ?? {}).length) pôr(l, c, xf, null);
          break;
        }
        case 0x0006: { // fórmula: valor salvo (8 bytes), bandeiras, tamanho (2) e a fórmula; emendada em CONTINUE = ignorada
          const cce = r.dados.length >= 22 ? d.getUint16(20, true) : 0;
          const rgce = !r.continuacoes.length && 22 + cce <= r.dados.length ? r.dados.subarray(22, 22 + cce) : null;
          if (d.getUint16(12, true) === 0xffff) {
            const t = r.dados[6]!;
            if (t === 0) formulaPendente = { l, c, xf, rgce };
            else if (t === 1) comFormula(pôr(l, c, xf, r.dados[8] === 1), l, c, rgce);
            else if (t === 2) comFormula(pôr(l, c, xf, ERROS[r.dados[8]!] ?? "#N/A", true), l, c, rgce);
            else comFormula(pôr(l, c, xf, ""), l, c, rgce);
          } else comFormula(pôr(l, c, xf, d.getFloat64(6, true)), l, c, rgce);
          break;
        }
        case 0x04bc: if (r.dados.length >= 10) { // fórmula compartilhada: intervalo (6), 2 de uso e a fórmula
          const cce = d.getUint16(8, true);
          if (!r.continuacoes.length && 10 + cce <= r.dados.length) compartilhadas.push({ l1: d.getUint16(0, true), l2: d.getUint16(2, true), c1: r.dados[4]!, c2: r.dados[5]!, rgce: r.dados.subarray(10, 10 + cce) });
          break;
        }
        case 0x0207: {
          if (formulaPendente) comFormula(pôr(formulaPendente.l, formulaPendente.c, formulaPendente.xf, b5 ? texto5(r.dados, 0, 2) : new Cursor([r.dados, ...r.continuacoes]).texto()), formulaPendente.l, formulaPendente.c, formulaPendente.rgce);
          formulaPendente = null;
          break;
        }
        case 0x00e5: {
          const n = d.getUint16(0, true);
          for (let i = 0; i < n; i++) {
            const o = 2 + i * 8;
            aba.mesclagens.push({ l1: d.getUint16(o, true), l2: d.getUint16(o + 2, true), c1: d.getUint16(o + 4, true), c2: d.getUint16(o + 6, true) });
          }
          break;
        }
        case 0x007d: {
          const [ini, fim, largura, , grbit] = [0, 2, 4, 6, 8].map((o) => d.getUint16(o, true)) as [number, number, number, number, number];
          for (let col = ini; col <= Math.min(fim, 1000); col++) {
            aba.largurasColunas.set(col, Math.round((largura / 256) * 7 + 5));
            if (grbit & 1) aba.ocultaColunas.add(col);
          }
          break;
        }
        case 0x0055: aba.larguraPadrao = Math.round(d.getUint16(0, true) * 7 + 5); break;
        case 0x0225: aba.alturaPadrao = Math.round((d.getUint16(2, true) / 20) * (96 / 72)); break;
        case 0x0208: {
          const altura = d.getUint16(6, true);
          const flags = d.getUint32(12, true);
          if (flags & 0x40 && !(altura & 0x8000)) aba.alturasLinhas.set(l, Math.round(((altura & 0x7fff) / 20) * (96 / 72)));
          if (flags & 0x20) aba.ocultaLinhas.add(l);
          break;
        }
        case 0x023e: {
          const g = d.getUint16(0, true);
          congelado = (g & 0x08) !== 0;
          aba.mostrarGrade = (g & 0x02) !== 0;
          if (g & 0x40) aba.direitaParaEsquerda = true;
          break;
        }
        case 0x01b8: { // HLINK
          const h = lerHlink(r.dados);
          if (!h) break;
          for (let ll = h.l1; ll <= Math.min(h.l2, h.l1 + 999); ll++) for (let cc = h.c1; cc <= Math.min(h.c2, h.c1 + 99); cc++) links.set(`${ll},${cc}`, h.link);
          break;
        }
        case 0x0800: { // dica do link
          const t = lerDicaDeLink(r.dados);
          if (t) dicas.push(t);
          break;
        }
        case 0x00ec: { // MSODRAWING: figuras e onde ficam
          const bruto = juntarRegistro(r);
          formas.push(...lerFormas(bruto));
          ancora = ultimaAncora(bruto) ?? ancora;
          break;
        }
        case 0x0041: painel = [d.getUint16(2, true), d.getUint16(0, true)]; break;
        case 0x01b0: intervalosCf = b5 ? null : sqrefDe(r.dados, 12); break; // CONDFMT: os intervalos das regras CF a seguir
        case 0x01b1: if (intervalosCf?.length) { // CF: valor da célula ou fórmula
          const regra = regraCondicionalBiff8(r.dados, intervalosCf, cor, (rgce, ll, cc) => decodificarAqui(rgce, ll, cc), ++prioridadeCf);
          if (regra) (aba.condicionais ??= []).push(regra);
          break;
        }
        case 0x01be: if (!b5) { // DV: validação de dados
          const v = validacaoBiff8(r.dados, (rgce, ll, cc) => decodificarAqui(rgce, ll, cc));
          if (v) (aba.validacoes ??= []).push(v);
          break;
        }
        default: break;
      }
    }
    for (const p of pendentes) {
      const m = compartilhadas.find((x) => p.l >= x.l1 && p.l <= x.l2 && p.c >= x.c1 && p.c <= x.c2);
      if (!m) continue;
      const f = decodificarAqui(m.rgce, p.l, p.c);
      if (f) p.cel.formula = f;
    }
    if (congelado) [aba.congelarLinhas, aba.congelarColunas] = painel;
    for (const t of dicas) {
      const l = links.get(`${t.l},${t.c}`);
      if (l) for (const [k, x] of links) if (x === l) links.set(k, { ...l, dica: t.dica });
    }
    if (links.size) aba.links = links;
    const imagens: Imagem[] = [];
    const larg = (c: number): number => aba.largurasColunas.get(c) ?? aba.larguraPadrao;
    const alt = (l: number): number => aba.alturasLinhas.get(l) ?? aba.alturaPadrao;
    for (const f of formas) {
      const fig = figuras[f.figura - 1];
      if (!fig) continue;
      const img: Imagem & { _fim?: { l: number; c: number; dx: number; dy: number } } = {
        tipo: "imagem", mime: fig.mime, dados: fig.dados, l: f.l1, c: f.c1, dx: (f.dx1 / 1024) * larg(f.c1), dy: (f.dy1 / 256) * alt(f.l1), largura: 0, altura: 0,
        _fim: { l: f.l2, c: f.c2, dx: (f.dx2 / 1024) * larg(f.c2), dy: (f.dy2 / 256) * alt(f.l2) },
      };
      imagens.push(resolverTamanho(aba, img));
    }
    if (imagens.length) aba.imagens = imagens;
    if (graficos.length) aba.graficos = graficos.map(({ g, a }) => resolverTamanho(aba, Object.assign({ ...g }, {
      l: a.l1, c: a.c1, dx: (a.dx1 / 1024) * larg(a.c1), dy: (a.dy1 / 256) * alt(a.l1), largura: 0, altura: 0,
      _fim: { l: a.l2, c: a.c2, dx: (a.dx2 / 1024) * larg(a.c2), dy: (a.dy2 / 256) * alt(a.l2) },
    }) as Grafico));
  }
  for (const n of nomesDefinidos) {
    if (n.aba === null) (b.planilha.nomes ??= []).push({ nome: n.nome, ref: n.ref });
    else {
      const dona = b.planilha.abas.find((a) => a.nome === n.aba!.slice(0, 31));
      if (dona) (dona.nomes ??= []).push({ nome: n.nome, ref: n.ref });
    }
  }
  if (!b.planilha.abas.length) throw new Error("Nenhuma planilha visível neste .xls.");
  return b.planilha;
}

import type { Cfvo, EstiloCondicional, Intervalo, RegraCondicional, Tabela, Validacao } from "./model";

/**
 * Partes do .xlsb além das células (MS-XLSB): validação de dados (BrtDVal), formatação condicional
 * (BrtBeginConditionalFormatting, BrtBeginCFRule e os estilos BrtDXF) e tabelas (xl/tables/*.bin).
 * Cada leitor devolve null se o registro não tiver a forma esperada: um registro estranho não impede abrir.
 */

/** Lê os bytes em sequência; passar do fim lança, e quem chama devolve null. */
class Leitor {
  readonly #d: DataView;
  o: number;
  constructor(dados: Uint8Array, o = 0) {
    this.#d = new DataView(dados.buffer, dados.byteOffset, dados.byteLength);
    this.o = o;
  }
  #tem(n: number): void {
    if (this.o + n > this.#d.byteLength) throw new RangeError("registro curto");
  }
  u16(): number {
    this.#tem(2);
    const v = this.#d.getUint16(this.o, true);
    this.o += 2;
    return v;
  }
  u32(): number {
    this.#tem(4);
    const v = this.#d.getUint32(this.o, true);
    this.o += 4;
    return v;
  }
  bytes(n: number): Uint8Array {
    this.#tem(n);
    const b = new Uint8Array(this.#d.buffer, this.#d.byteOffset + this.o, n);
    this.o += n;
    return b;
  }
  /** XLNullableWideString: tamanho (0xFFFFFFFF = nada) e UTF-16. */
  texto(): string | null {
    const n = this.u32();
    if (n === 0xffffffff) return null;
    if (n > 32767) throw new RangeError("texto grande demais");
    this.#tem(n * 2);
    let t = "";
    for (let i = 0; i < n; i++) t += String.fromCharCode(this.#d.getUint16(this.o + i * 2, true));
    this.o += n * 2;
    return t;
  }
  rfx(): Intervalo {
    const l1 = this.u32();
    const l2 = this.u32();
    const c1 = this.u32();
    const c2 = this.u32();
    return { l1, l2, c1, c2 };
  }
  sqrfx(): Intervalo[] {
    const n = this.u32();
    if (n > 10000) throw new RangeError("intervalos demais");
    return Array.from({ length: n }, () => this.rfx());
  }
}

export type Decodificar = (rgce: Uint8Array, l: number, c: number) => string | null;

const TIPOS_DV: Array<Validacao["tipo"]> = ["any", "whole", "decimal", "list", "date", "time", "textLength", "custom"];
const OPERADORES_DV = ["between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"];
const ESTILOS_ERRO: Array<Validacao["estiloErro"]> = ["stop", "warning", "information"];

/** BrtDVal (0x40): uma regra de validação de dados. */
export function lerValidacao(dados: Uint8Array, decodificar: Decodificar): Validacao | null {
  try {
    const r = new Leitor(dados);
    const f = r.u32();
    const intervalos = r.sqrfx();
    if (!intervalos.length) return null;
    const tituloErro = r.texto();
    const mensagemErro = r.texto();
    const tituloEntrada = r.texto();
    const mensagemEntrada = r.texto();
    const { l1, c1 } = intervalos[0]!;
    const formula = (): string | undefined => {
      const cce = r.u32();
      const rgce = r.bytes(cce);
      r.bytes(r.u32()); // dados extras da fórmula
      if (!cce) return undefined;
      return decodificar(rgce, l1, c1) ?? undefined;
    };
    const tipo = TIPOS_DV[f & 0x0f] ?? "any";
    let formula1 = formula();
    const formula2 = formula();
    // lista digitada: o Excel guarda "a\0b\0c" num texto só; no U2 (e no .xlsx) é "a,b,c"
    if (tipo === "list" && formula1 && /^".*"$/s.test(formula1)) formula1 = formula1.replace(/\u0000/g, ",");
    const operador = OPERADORES_DV[(f >>> 20) & 0x0f];
    return {
      intervalos,
      tipo,
      ...(operador && operador !== "between" && tipo !== "list" && tipo !== "custom" && tipo !== "any" ? { operador } : {}),
      ...(formula1 !== undefined ? { formula1 } : {}),
      ...(formula2 !== undefined ? { formula2 } : {}),
      permitirVazio: (f & 0x100) !== 0,
      mostrarSeta: (f & 0x200) === 0,
      mostrarErro: (f & 0x80000) !== 0,
      ...(ESTILOS_ERRO[(f >>> 4) & 7] && ((f >>> 4) & 7) !== 0 ? { estiloErro: ESTILOS_ERRO[(f >>> 4) & 7] } : {}),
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

/** BrtBeginConditionalFormatting (0x1CD): os intervalos das regras que vêm a seguir. */
export function lerIntervalosCondicionais(dados: Uint8Array): Intervalo[] | null {
  try {
    const r = new Leitor(dados);
    r.u32(); // quantas regras
    r.u32(); // de tabela dinâmica?
    return r.sqrfx();
  } catch {
    return null;
  }
}

const OPERADORES_CF = ["", "between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"];

/**
 * BrtBeginCFRule (0x1CF). Por ora, os dois tipos mais usados: "valor da célula" (cellIs) e "fórmula"
 * (expression). Os outros (escalas, barras, ícones, top 10…) devolvem null e ficam de fora.
 */
export function lerRegraCondicional(dados: Uint8Array, intervalos: Intervalo[], dxfs: EstiloCondicional[], decodificar: Decodificar): RegraCondicional | null {
  try {
    const r = new Leitor(dados);
    const tipo = r.u32();
    r.u32(); // modelo
    const dxf = r.u32();
    const prioridade = r.u32();
    const param = r.u32();
    r.u32();
    r.u32();
    const bandeiras = r.u16();
    const tamanhos = [r.u32(), r.u32(), r.u32()];
    r.texto();
    const { l1, c1 } = intervalos[0] ?? { l1: 0, c1: 0 };
    const formulas = tamanhos.map((n) => (n ? decodificar(r.bytes(n), l1, c1) : null)).filter((x): x is string => x !== null);
    if (tipo !== 1 && tipo !== 2) return null;
    if (!formulas.length) return null;
    const estilo = dxfs[dxf];
    const regra: RegraCondicional = {
      intervalos,
      tipo: tipo === 1 ? "cellIs" : "expression",
      prioridade,
      formulas: tipo === 1 ? formulas : formulas.slice(0, 1),
      ...(estilo ? { estilo } : {}),
      ...(bandeiras & 0x02 ? { pararSeVerdadeiro: true } : {}),
    };
    if (tipo === 1) regra.operador = OPERADORES_CF[param] || "between";
    return regra;
  } catch {
    return null;
  }
}

const TIPOS_CFVO = ["", "num", "min", "max", "percent", "percentile", "formula", "min", "max"];
/** Na mesma ordem do .xlsx (KPISets). */
const ICONES_XLSB = ["3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2", "4Arrows", "4ArrowsGray", "4RedToBlack", "4Rating", "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating", "5Quarters"];

/**
 * Escalas de cor, barras de dados e conjuntos de ícones: a regra (BrtBeginCFRule) abre um bloco BrtBeginColorScale
 * (469), BrtBeginDatabar (467) ou BrtBeginIconSet (465) com os pontos (BrtCFVO, 471) e as cores (BrtColor, 564),
 * e fecha em BrtEndCFRule (464). O tipo vem do bloco; de cada registro, só os campos do começo.
 */
export class EscalaXlsb {
  #regra: RegraCondicional | null = null;
  constructor(private readonly cor: (d: DataView, o: number) => string | null, private readonly decodificar: Decodificar) {}

  /** Trata o registro se ele for de uma escala; devolve a regra pronta no BrtEndCFRule. */
  registro(tipo: number, dados: Uint8Array, intervalos: Intervalo[] | null): RegraCondicional | null {
    const d = new DataView(dados.buffer, dados.byteOffset, dados.byteLength);
    try {
      if (tipo === 0x1cf) { // BrtBeginCFRule: guarda a prioridade e o intervalo; o tipo vem depois
        this.#regra = intervalos?.length && dados.length >= 16 ? { intervalos, tipo: "", prioridade: d.getUint32(12, true) } : null;
        return null;
      }
      const r = this.#regra;
      if (!r) return null;
      switch (tipo) {
        case 469: r.tipo = "colorScale"; break;
        case 467: // BrtBeginDatabar: tamanho mínimo, máximo e se mostra o valor
          r.tipo = "dataBar";
          if (dados.length >= 3 && !dados[2]) r.mostrarValor = false;
          break;
        case 465: // BrtBeginIconSet: o conjunto (na ordem do .xlsx)
          r.tipo = "iconSet";
          r.icones = ICONES_XLSB[dados.length >= 4 ? d.getInt32(0, true) : 3] ?? "3TrafficLights1";
          break;
        case 471: if (dados.length >= 12) { // BrtCFVO: tipo, número e (se fórmula) a fórmula
          const t = TIPOS_CFVO[d.getUint32(0, true)] ?? "num";
          const p: Cfvo = { tipo: t };
          if (t === "formula") {
            const n = dados.length >= 16 ? d.getUint32(12, true) : 0;
            const { l1, c1 } = r.intervalos[0]!;
            const f = n && 16 + n <= dados.length ? this.decodificar(dados.subarray(16, 16 + n), l1, c1) : null;
            if (f) p.valor = f;
          } else if (t !== "min" && t !== "max") p.valor = String(d.getFloat64(4, true));
          (r.cfvo ??= []).push(p);
          break;
        }
        case 564: if (dados.length >= 8) { // BrtColor
          const c = this.cor(d, 0);
          if (c) (r.cores ??= []).push(c);
          break;
        }
        case 0x1d0: // BrtEndCFRule
          this.#regra = null;
          if (!r.tipo || !r.cfvo?.length || (r.tipo !== "iconSet" && !r.cores?.length)) return null;
          return r;
        default: break;
      }
      return null;
    } catch {
      this.#regra = null;
      return null;
    }
  }
}

/**
 * BrtDXF (0x1FB): o estilo de uma regra (cor da letra, negrito, itálico, sublinhado, tachado, preenchimento).
 * `cor(dados, o)` lê uma cor de 8 bytes como o BrtColor.
 */
export function lerDxf(dados: Uint8Array, cor: (d: DataView, o: number) => string | null): EstiloCondicional {
  const e: EstiloCondicional = {};
  try {
    const r = new Leitor(dados);
    r.u16();
    r.u16();
    const n = r.u16();
    const d = new DataView(dados.buffer, dados.byteOffset, dados.byteLength);
    let frente: string | null = null;
    let fundo: string | null = null;
    for (let i = 0; i < n && i < 100; i++) {
      const tipo = r.u16();
      const tam = r.u16();
      const o = r.o;
      if (tam < 4) break;
      r.bytes(tam - 4);
      if (tipo === 0x01) frente = cor(d, o);
      else if (tipo === 0x02) fundo = cor(d, o);
      else if (tipo === 0x05) {
        const c = cor(d, o);
        if (c) e.cor = c;
      } else if (tipo === 0x19 && tam >= 6) e.negrito = d.getUint16(o, true) >= 700;
      else if (tipo === 0x1a && tam >= 6) e.sublinhado = d.getUint16(o, true) !== 0;
      else if (tipo === 0x1c && tam >= 5) e.italico = d.getUint8(o) !== 0;
      else if (tipo === 0x1d && tam >= 5) e.tachado = d.getUint8(o) !== 0;
    }
    // preenchimento sólido: o Excel usa a cor de fundo do padrão (e a de frente quando só ela vem)
    const preenche = fundo ?? frente;
    if (preenche) e.fundo = preenche;
  } catch {
    /* o que deu para ler fica */
  }
  return e;
}

/** Uma tabela (xl/tables/tableN.bin): BrtBeginList e o estilo (BrtTableStyleClient). */
export function lerTabelaXlsb(bytes: Uint8Array, registros: (b: Uint8Array) => Iterable<{ tipo: number; dados: Uint8Array }>): Tabela | null {
  let tabela: Tabela | null = null;
  try {
    for (const reg of registros(bytes)) {
      if (reg.tipo === 0x15f) {
        const r = new Leitor(reg.dados);
        const intervalo = r.rfx();
        r.u32(); // tipo de fonte de dados
        r.u32(); // número
        const cabecalho = r.u32();
        const totais = r.u32();
        r.u32(); // bandeiras
        for (let i = 0; i < 7; i++) r.u32(); // estilos e conexão
        const nome = r.texto();
        const exibido = r.texto();
        tabela = { nome: exibido || nome || "Tabela", intervalo, estilo: null, cabecalho: cabecalho > 0, totais: totais > 0, linhasZebradas: false, colunasZebradas: false, primeiraColuna: false, ultimaColuna: false };
      } else if (reg.tipo === 0x201 && tabela) {
        const r = new Leitor(reg.dados);
        const b = r.u16();
        const estilo = r.texto();
        Object.assign(tabela, { primeiraColuna: (b & 1) !== 0, ultimaColuna: (b & 2) !== 0, linhasZebradas: (b & 4) !== 0, colunasZebradas: (b & 8) !== 0, estilo: estilo || null });
      }
    }
  } catch {
    return tabela;
  }
  return tabela;
}

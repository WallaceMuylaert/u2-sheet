import { Construtor } from "./construir";
import { formulaDeR1C1 } from "./htmlxml";
import { chave, LIMITE_DE_CELULAS, type Aba, type Estilo, type Planilha, type Valor } from "./model";
import { PT_BR, type Regiao } from "./numfmt";

/** SYLK (.slk): o formato de texto de troca do Multiplan e dos Excel antigos. Um registro por linha, campos separados por ";". */

/** Separa os campos de um registro (";;" é um ";" dentro do texto). */
export function camposSylk(linha: string): string[] {
  const s: string[] = [""];
  for (let i = 0; i < linha.length; i++) {
    if (linha[i] !== ";") s[s.length - 1]! += linha[i]!;
    else if (linha[i + 1] === ";") {
      s[s.length - 1] += ";";
      i++;
    } else s.push("");
  }
  return s;
}

/** Escapes do SYLK: ESC N + acento + letra ("ESC N B e" = é) e ESC + dois caracteres (controle, como a quebra de linha). */
function semEscapes(t: string): string {
  if (!t.includes("\x1b")) return t;
  const marcas: Record<string, string> = { A: "\u0300", B: "\u0301", C: "\u0302", D: "\u0303", H: "\u0308", J: "\u030a", K: "\u0327" };
  const soltos: Record<string, string> = { q: "æ", a: "Æ", l: "ø", i: "Ø", "{": "ß", "!": "¡", "?": "¿", "+": "«", ";": "»", "0": "°", "5": "µ", "%": "¥", "#": "£", "'": "§", k: "ª", K: "º" };
  return t
    .replace(/\x1bN([ABCDHJK])([A-Za-z])/g, (_, m: string, letra: string) => (letra + marcas[m]!).normalize("NFC"))
    .replace(/\x1bN(.)/g, (tudo, c: string) => soltos[c] ?? tudo.slice(2))
    .replace(/\x1b([ -/])([0-?])/g, (_, a: string, b: string) => String.fromCharCode(((a.charCodeAt(0) & 15) << 4) | (b.charCodeAt(0) & 15)))
    .replace(/\r\n?/g, "\n");
}

/** "FF2C" (letra, casas, alinhamento) → formato de número. */
function formatoDoCodigo(f: string): Partial<Estilo> {
  const m = /^([A-Z$*%])(\d*)([A-Z])?$/.exec(f);
  if (!m) return {};
  const casas = "0".repeat(Math.min(10, Number(m[2] || 0)));
  const dec = casas ? `.${casas}` : "";
  const formato = { F: `0${dec}`, "$": `"R$" #,##0${dec}`, "%": `0${dec}%`, E: `0${dec}E+00` }[m[1]!];
  const alinhamentoH = ({ C: "center", L: "left", R: "right" } as const)[m[3] as "C"];
  return { ...(formato ? { formato } : {}), ...(alinhamentoH ? { alinhamentoH } : {}) };
}

export function lerSylk(texto: string, opcoes: { regiao?: Regiao | undefined; maxCelulas?: number | undefined; nome?: string | undefined } = {}): Planilha {
  const b = new Construtor(opcoes.regiao ?? PT_BR);
  const aba: Aba = b.aba((opcoes.nome ?? "").replace(/^.*[\\/]/, "").replace(/\.[^.]*$/, "").replace(/[[\]:*?/\\]/g, "_").slice(0, 31) || "Planilha1");
  const max = opcoes.maxCelulas ?? LIMITE_DE_CELULAS;
  const formatos: string[] = [];
  const fontes: Array<Partial<Estilo>> = [];
  const estilos = new Map<string, Partial<Estilo>>();
  const daColuna = new Map<number, Partial<Estilo>>();
  const daLinha = new Map<number, Partial<Estilo>>();
  /** As fórmulas como vieram, em R1C1. */
  const relativas = new Map<string, string>();
  let padrao: Partial<Estilo> = {};
  let l = 0;
  let c = 0;
  const celulas: Array<{ l: number; c: number; valor: Valor; erro: boolean; formula?: string }> = [];
  const lugar = (campos: string[]): void => {
    for (const x of campos) {
      if (/^Y\d+$/.test(x)) l = Number(x.slice(1)) - 1;
      else if (/^X\d+$/.test(x)) c = Number(x.slice(1)) - 1;
    }
  };
  const estiloDe = (campos: string[]): Partial<Estilo> => {
    const e: Partial<Estilo> = {};
    for (const x of campos) {
      const resto = x.slice(1);
      if (x[0] === "P" && /^\d+$/.test(resto) && formatos[+resto]) e.formato = formatos[+resto]!;
      else if (x[0] === "F") Object.assign(e, formatoDoCodigo(resto));
      else if (x[0] === "S") {
        const fonte = /M(\d+)/.exec(resto);
        if (fonte) Object.assign(e, fontes[Number(fonte[1])] ?? {});
        const letras = resto.replace(/M\d+/, "");
        if (letras.includes("D")) e.negrito = true;
        if (letras.includes("I")) e.italico = true;
        const fina = { estilo: "thin", cor: "#000000" };
        const bordas = { ...(letras.includes("T") ? { cima: fina } : {}), ...(letras.includes("B") ? { baixo: fina } : {}), ...(letras.includes("L") ? { esquerda: fina } : {}), ...(letras.includes("R") ? { direita: fina } : {}) } as Estilo["bordas"];
        if (Object.keys(bordas).length) e.bordas = bordas;
      }
    }
    return e;
  };
  for (const crua of texto.split(/\r\n|\n|\r(?!\n)/)) {
    const campos = camposSylk(crua);
    const [tipo, ...resto] = campos as [string, ...string[]];
    if (tipo === "E") break;
    if (tipo === "P") {
      const f = resto[0] ?? "";
      if (f[0] === "P") formatos.push(semEscapes(f.slice(1)).replace(/\\(.)/g, (t, x: string) => (/[-/ ()]/.test(x) ? x : t)));
      else if (f[0] === "F" || f[0] === "E") {
        const x: Partial<Estilo> = { fonte: f.slice(1) };
        for (const y of resto.slice(1)) {
          if (/^M\d+$/.test(y)) x.tamanho = Number(y.slice(1)) / 20;
          else if (y[0] === "S") Object.assign(x, y.includes("B") ? { negrito: true } : {}, y.includes("I") ? { italico: true } : {}, y.includes("U") ? { sublinhado: true } : {}, y.includes("S", 1) ? { tachado: true } : {});
        }
        fontes.push(x);
      }
    } else if (tipo === "F") {
      lugar(resto);
      const larg = resto.map((x) => /^W(\d+) (\d+) (\d+)$/.exec(x)).find(Boolean);
      if (larg) for (let k = Number(larg[1]) - 1; k < Math.min(Number(larg[2]), 16_384); k++) aba.largurasColunas.set(k, Number(larg[3]) * 7 + 5);
      const alt = resto.find((x) => /^M\d+$/.test(x));
      const coluna = resto.find((x) => /^C\d+$/.test(x));
      const fila = resto.find((x) => /^R\d+$/.test(x));
      if (alt && fila) aba.alturasLinhas.set(Number(fila.slice(1)) - 1, Math.round(Number(alt.slice(1)) / 15));
      const e = estiloDe(resto);
      if (resto.some((x) => x[0] === "D") && !Object.keys(e).length) {
        const d = resto.find((x) => x[0] === "D")!;
        padrao = formatoDoCodigo(d.slice(1).replace(/^(.\d*.)\d+$/, "$1"));
      } else if (Object.keys(e).length) {
        if (coluna) daColuna.set(Number(coluna.slice(1)) - 1, e);
        else if (fila) daLinha.set(Number(fila.slice(1)) - 1, e);
        else if (resto.some((x) => /^[XY]\d+$/.test(x))) estilos.set(chave(l, c), { ...estilos.get(chave(l, c)), ...e });
      }
    } else if (tipo === "C") {
      lugar(resto);
      if (celulas.length >= max) {
        aba.cortada = true;
        break;
      }
      let valor: Valor = null;
      let erro = false;
      let formula: string | undefined;
      // o K é o último campo, e o texto dele pode ter vindo com um ";" solto
      const ik = resto.findIndex((x) => x[0] === "K");
      if (ik >= 0) {
        let k = resto[ik]!.slice(1);
        if (k[0] === '"') {
          for (let j = ik + 1; !k.endsWith('"') && j < resto.length; j++) k += `;${resto[j]}`;
          valor = semEscapes(k.replace(/^"/, "").replace(/"$/, "")).replace(/""/g, '"');
        } else if (k === "TRUE" || k === "FALSE") valor = k === "TRUE";
        else if (k[0] === "#") {
          valor = k;
          erro = true;
        } else if (k !== "" && Number.isFinite(Number(k))) valor = Number(k);
        else valor = semEscapes(k);
      }
      for (const x of resto) {
        if (x[0] === "E" && x.length > 1) relativas.set(chave(l, c), semEscapes(x.slice(1)));
      }
      if (resto.includes("S")) {
        // a fórmula é a de outra célula (compartilhada), lida a partir desta
        const n = (q: string): number => Number(resto.find((x) => new RegExp(`^${q}\\d+$`).test(x))?.slice(1) ?? 0) - 1;
        const dona = relativas.get(chave(n("R") < 0 ? l : n("R"), n("C") < 0 ? c : n("C")));
        if (dona) relativas.set(chave(l, c), dona);
      }
      const relativa = relativas.get(chave(l, c));
      if (relativa) formula = formulaDeR1C1(relativa, l, c);
      const nota = resto.find((x, i) => x[0] === "A" && i !== ik);
      if (nota) (aba.comentarios ??= new Map()).set(chave(l, c), { autor: "", texto: semEscapes(nota.slice(1)) });
      if (ik >= 0 || formula) celulas.push({ l, c, valor, erro, ...(formula ? { formula } : {}) });
    } else if (tipo === "NN") {
      const nome = resto.find((x) => x[0] === "N")?.slice(1);
      const ref = resto.find((x) => x[0] === "E")?.slice(1);
      if (nome && ref) (b.planilha.nomes ??= []).push({ nome, ref: formulaDeR1C1(ref, 0, 0).replace(/(^|[,(])(\$[A-Z]+\$\d+)/g, `$1'${aba.nome.replace(/'/g, "''")}'!$2`) });
    }
  }
  const estiloEm = (li: number, co: number): number => b.estilo({ ...padrao, ...daColuna.get(co), ...daLinha.get(li), ...estilos.get(chave(li, co)) });
  for (const x of celulas) b.celula(aba, x.l, x.c, x.valor, estiloEm(x.l, x.c), { ...(x.erro ? { erro: true } : {}), ...(x.formula ? { formula: x.formula } : {}) });
  for (const k of estilos.keys()) {
    if (aba.celulas.has(k)) continue;
    const [li, co] = k.split(",").map(Number) as [number, number];
    if (aba.celulas.size < max) b.celula(aba, li, co, null, estiloEm(li, co));
  }
  return b.planilha;
}

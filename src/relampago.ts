/**
 * Preenchimento relâmpago (Ctrl+E): aprende com os exemplos digitados como montar o texto a partir
 * das colunas ao lado e preenche o resto. Cobre o que mais aparece: uma palavra de uma coluna
 * (contando do começo ou do fim), iniciais, partes juntadas com texto fixo, maiúsculas e minúsculas.
 * Só devolve um padrão que reproduz todos os exemplos e usa alguma coluna; senão, null.
 */

type Caso = "igual" | "maiusc" | "minusc" | "titulo";
export type Parte =
  | { t: "fixo"; s: string }
  /** Palavra `idx` da coluna `col` (do fim se `fim`); `inicial`: só a primeira letra. */
  | { t: "palavra"; col: number; idx: number; fim: boolean; caso: Caso; inicial: boolean };
export interface Padrao {
  partes: Parte[];
}

const CASOS: Caso[] = ["igual", "minusc", "maiusc", "titulo"];
const palavras = (s: string): string[] => s.match(/[\p{L}\p{N}]+/gu) ?? [];
const aplicarCaso = (s: string, c: Caso): string =>
  c === "maiusc" ? s.toLocaleUpperCase("pt-BR")
  : c === "minusc" ? s.toLocaleLowerCase("pt-BR")
  : c === "titulo" ? s.charAt(0).toLocaleUpperCase("pt-BR") + s.slice(1).toLocaleLowerCase("pt-BR")
  : s;

function textoDaParte(p: Parte, fontes: string[]): string | null {
  if (p.t === "fixo") return p.s;
  const ws = palavras(fontes[p.col] ?? "");
  const w = ws[p.fim ? ws.length - 1 - p.idx : p.idx];
  if (w === undefined) return null;
  return aplicarCaso(p.inicial ? w.charAt(0) : w, p.caso);
}

/** Texto do padrão para uma linha; null se falta alguma palavra nela. */
export function preencherComPadrao(padrao: Padrao, fontes: string[]): string | null {
  let out = "";
  for (const p of padrao.partes) {
    const t = textoDaParte(p, fontes);
    if (t === null) return null;
    out += t;
  }
  return out;
}

/** Custo para escolher entre padrões que servem: o mais simples ganha. */
const custo = (ps: Parte[]): number =>
  ps.reduce((s, p) => s + (p.t === "fixo" ? 10 * p.s.length : 1 + (p.caso === "igual" ? 0 : 0.5) + (p.fim ? 0.25 : 0) + (p.inicial ? 0.1 : 0)), 0);

/** Aprende o padrão com os exemplos: `fontes[i]` são as colunas da linha i, `exemplos[i]` o que se digitou. */
export function aprenderPadrao(fontes: string[][], exemplos: string[]): Padrao | null {
  if (!exemplos.length || exemplos.length !== fontes.length || exemplos.some((e) => !e)) return null;
  const alvo = exemplos[0]!;
  const base = fontes[0]!;
  let melhor: Parte[] | null = null;
  let melhorCusto = Infinity;
  let passos = 0;

  // Prefixo do padrão já montado bate com o começo de todos os exemplos?
  const posicoes = (ps: Parte[]): number[] | null => {
    const out: number[] = [];
    for (let k = 0; k < exemplos.length; k++) {
      const t = preencherComPadrao({ partes: ps }, fontes[k]!);
      if (t === null || !exemplos[k]!.startsWith(t)) return null;
      out.push(t.length);
    }
    return out;
  };

  const buscar = (ps: Parte[], pos: number): void => {
    if (++passos > 20_000 || custo(ps) >= melhorCusto) return;
    if (pos === alvo.length) {
      const fim = posicoes(ps);
      if (fim && fim.every((n, k) => n === exemplos[k]!.length) && ps.some((p) => p.t === "palavra")) {
        melhor = ps;
        melhorCusto = custo(ps);
      }
      return;
    }
    const candidatas: Parte[] = [];
    base.forEach((texto, col) => {
      const ws = palavras(texto);
      ws.forEach((w, idx) => {
        for (const caso of CASOS)
          for (const inicial of [false, true]) {
            const t = aplicarCaso(inicial ? w.charAt(0) : w, caso);
            if (!t || !alvo.startsWith(t, pos)) continue;
            candidatas.push({ t: "palavra", col, idx, fim: false, caso, inicial });
            candidatas.push({ t: "palavra", col, idx: ws.length - 1 - idx, fim: true, caso, inicial });
          }
      });
    });
    for (const p of candidatas) {
      const ps2 = [...ps, p];
      if (posicoes(ps2)) buscar(ps2, pos + textoDaParte(p, base)!.length);
    }
    // texto fixo: junta com o anterior se também for fixo
    const ultimo = ps[ps.length - 1];
    const ch = alvo[pos]!;
    const ps2 = ultimo?.t === "fixo" ? [...ps.slice(0, -1), { t: "fixo" as const, s: ultimo.s + ch }] : [...ps, { t: "fixo" as const, s: ch }];
    if (posicoes(ps2)) buscar(ps2, pos + 1);
  };
  buscar([], 0);
  return melhor ? { partes: melhor } : null;
}

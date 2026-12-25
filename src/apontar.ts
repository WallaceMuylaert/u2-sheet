import { colunaParaIndice, indiceParaColuna } from "./xlsx";

/**
 * Montar a fórmula clicando nas células (como no Excel): com o cursor logo depois de "=", "(", do
 * separador ou de um operador, clicar numa célula põe a referência dela no texto; arrastar faz um
 * intervalo. E as referências da fórmula em edição ganham uma cor cada, para desenhar na grade.
 */

/** Cores das referências, na ordem do Excel (azul, vermelho, roxo, verde, …). */
export const CORES_REFERENCIA = ["#4472c4", "#c0504d", "#8064a2", "#4f9a55", "#c55a11", "#2e8fa6", "#b04d9c"];

/** Depois destes, uma referência pode entrar. */
const ANTES = new Set(["=", "(", ";", ",", "+", "-", "*", "/", "^", "&", "<", ">", ":", "{"]);
/** Antes destes (ou no fim), também. */
const DEPOIS = new Set([")", ";", ",", "+", "-", "*", "/", "^", "&", "<", ">", "}", " "]);

/** O cursor está num lugar onde clicar numa célula põe a referência? */
export function cabeReferencia(texto: string, cursor: number): boolean {
  if (!texto.startsWith("=") || cursor < 1) return false;
  if (dentroDeTexto(texto, cursor)) return false;
  let i = cursor - 1;
  while (i > 0 && texto[i] === " ") i--;
  const antes = texto[i]!;
  const depois = texto[cursor];
  return ANTES.has(antes) && (depois === undefined || DEPOIS.has(depois));
}

/** Entre aspas (texto da fórmula) não se aponta. */
function dentroDeTexto(texto: string, cursor: number): boolean {
  let aberto = false;
  for (let i = 0; i < cursor; i++) if (texto[i] === '"') aberto = !aberto;
  return aberto;
}

/** "B3", "B3:D7" ou "'Outra aba'!B3:D7" para o intervalo apontado. */
export function textoDaReferencia(l1: number, c1: number, l2: number, c2: number, aba: string | null = null): string {
  const [la, lb] = [Math.min(l1, l2), Math.max(l1, l2)];
  const [ca, cb] = [Math.min(c1, c2), Math.max(c1, c2)];
  const ponto = (l: number, c: number): string => `${indiceParaColuna(c)}${l + 1}`;
  const ref = la === lb && ca === cb ? ponto(la, ca) : `${ponto(la, ca)}:${ponto(lb, cb)}`;
  if (!aba) return ref;
  return `${/^[A-Za-zÀ-ÿ_][\wÀ-ÿ.]*$/.test(aba) ? aba : `'${aba.replace(/'/g, "''")}'`}!${ref}`;
}

export interface ReferenciaNaFormula {
  /** Posição no texto (para trocar a referência). */
  inicio: number;
  fim: number;
  /** Nome da aba escrito na referência; null = a da própria fórmula. */
  aba: string | null;
  l1: number;
  c1: number;
  l2: number;
  c2: number;
  cor: string;
}

const REF = /(?:('(?:[^']|'')+'|[A-Za-zÀ-ÿ_][\wÀ-ÿ.]*)!)?\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?(?![\w(!])/g;

/** As referências de célula e de intervalo da fórmula, com a cor de cada (a mesma referência, a mesma cor). */
export function referenciasDaFormula(texto: string): ReferenciaNaFormula[] {
  if (!texto.startsWith("=")) return [];
  const out: ReferenciaNaFormula[] = [];
  const cores = new Map<string, string>();
  for (const m of texto.matchAll(REF)) {
    const inicio = m.index!;
    const anterior = texto[inicio - 1];
    if (anterior && /[\wÀ-ÿ.$]/.test(anterior)) continue; // meio de um nome (ex.: LOG10)
    if (dentroDeTexto(texto, inicio)) continue;
    const c1 = colunaParaIndice(m[2]!.toUpperCase());
    const l1 = Number(m[3]) - 1;
    const c2 = m[4] ? colunaParaIndice(m[4].toUpperCase()) : c1;
    const l2 = m[5] ? Number(m[5]) - 1 : l1;
    if (l1 < 0 || l2 < 0 || c1 > 16_383 || c2 > 16_383) continue;
    const aba = m[1] ? m[1].replace(/^'|'$/g, "").replace(/''/g, "'") : null;
    const chaveRef = m[0].replace(/\$/g, "").toUpperCase();
    if (!cores.has(chaveRef)) cores.set(chaveRef, CORES_REFERENCIA[cores.size % CORES_REFERENCIA.length]!);
    out.push({ inicio, fim: inicio + m[0].length, aba, l1: Math.min(l1, l2), c1: Math.min(c1, c2), l2: Math.max(l1, l2), c2: Math.max(c1, c2), cor: cores.get(chaveRef)! });
  }
  return out;
}

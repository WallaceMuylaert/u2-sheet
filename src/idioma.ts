import { EN } from "./idiomas/en";
import { ES } from "./idiomas/es";

/**
 * Idioma da interface (textos de tela). Os textos do código estão em português; os dicionários levam cada um
 * para o inglês e o espanhol. Texto sem tradução aparece em português (nunca some).
 */
export type Idioma = "pt-BR" | "en" | "es";

const DICIONARIOS: Record<Exclude<Idioma, "pt-BR">, Record<string, string>> = { en: EN, es: ES };

/** Partes que mudam no meio do texto ("Agrupar (3 formas)"): o padrão e a tradução com $1, $2… */
const PADROES: Record<Exclude<Idioma, "pt-BR">, Array<[RegExp, string]>> = {
  en: [
    [/^Agrupar \((\d+) formas\)$/, "Group ($1 shapes)"],
    [/^Cores do tema: (.+)$/, "Theme colors: $1"],
    [/^Fontes do tema: (.+)$/, "Theme fonts: $1"],
    [/^(\d+) erros nesta aba$/, "$1 errors in this sheet"],
    [/^Segmentação: (.+)$/, "Slicer: $1"],
    [/^Limpar o filtro de (.+)$/, "Clear the $1 filter"],
    [/^Tirar a segmentação de (.+)$/, "Remove the $1 slicer"],
    [/^(.+) — Automática$/, "$1 — Automatic"],
    [/^(.+) — Salva$/, "$1 — Saved"],
    [/^(.+) — Antes de restaurar$/, "$1 — Before restoring"],
  ],
  es: [
    [/^Agrupar \((\d+) formas\)$/, "Agrupar ($1 formas)"],
    [/^Cores do tema: (.+)$/, "Colores del tema: $1"],
    [/^Fontes do tema: (.+)$/, "Fuentes del tema: $1"],
    [/^(\d+) erros nesta aba$/, "$1 errores en esta hoja"],
    [/^Segmentação: (.+)$/, "Segmentación: $1"],
    [/^Limpar o filtro de (.+)$/, "Borrar el filtro de $1"],
    [/^Tirar a segmentação de (.+)$/, "Quitar la segmentación de $1"],
    [/^(.+) — Automática$/, "$1 — Automática"],
    [/^(.+) — Salva$/, "$1 — Guardada"],
    [/^(.+) — Antes de restaurar$/, "$1 — Antes de restaurar"],
  ],
};

let atual: Idioma = "pt-BR";

export function definirIdioma(i: Idioma): void {
  atual = i === "en" || i === "es" ? i : "pt-BR";
}

export const idiomaAtual = (): Idioma => atual;

/** O texto no idioma da interface. */
export function t(texto: string): string {
  if (atual === "pt-BR" || !texto) return texto;
  const d = DICIONARIOS[atual][texto];
  if (d !== undefined) return d;
  for (const [re, troca] of PADROES[atual]) if (re.test(texto)) return texto.replace(re, troca);
  return texto;
}

/** Nomes dos idiomas, para o menu de escolha (cada um no próprio idioma). */
export const NOMES_IDIOMAS: Array<[Idioma, string]> = [["pt-BR", "Português"], ["en", "English"], ["es", "Español"]];

/** Quantos textos cada idioma traduz (para conferir cobertura nos testes). */
export const tamanhoDoDicionario = (i: Exclude<Idioma, "pt-BR">): number => Object.keys(DICIONARIOS[i]).length;

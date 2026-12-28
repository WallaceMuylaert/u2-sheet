import { EN } from "./idiomas/en";
import { ES } from "./idiomas/es";
import { dicionarioParcial, ORDEM, type IdiomaParcial } from "./idiomas/outros";

/**
 * Idioma da interface (textos de tela). Os textos do código estão em português; os dicionários levam cada um
 * para o inglês e o espanhol. Texto sem tradução aparece em português (nunca some). Os outros idiomas são
 * parciais: o que falta neles aparece em inglês.
 */
export type IdiomaCompleto = "pt-BR" | "en" | "es";
export type Idioma = IdiomaCompleto | IdiomaParcial;

const DICIONARIOS: Record<Exclude<IdiomaCompleto, "pt-BR">, Record<string, string>> = { en: EN, es: ES };

/** Partes que mudam no meio do texto ("Agrupar (3 formas)"): o padrão e a tradução com $1, $2… */
const PADROES: Record<Exclude<IdiomaCompleto, "pt-BR">, Array<[RegExp, string]>> = {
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
  atual = NOMES_IDIOMAS.some(([x]) => x === i) ? i : "pt-BR";
}

export const idiomaAtual = (): Idioma => atual;

/** O idioma completo mais perto do atual: textos longos, listas de palavras e ajuda das funções só existem nesses. */
export const idiomaCompleto = (): IdiomaCompleto => (atual === "pt-BR" || atual === "es" ? atual : "en");

/** Árabe e hebraico: a faixa se lê da direita para a esquerda. */
export const idiomaDaDireita = (): boolean => atual === "ar" || atual === "he";

/** O texto no idioma da interface. */
export function t(texto: string): string {
  if (atual === "pt-BR" || !texto) return texto;
  const base = atual === "es" ? "es" : "en";
  const d = (atual !== base ? dicionarioParcial(atual as IdiomaParcial)[texto] : undefined) ?? DICIONARIOS[base][texto];
  if (d !== undefined) return d;
  for (const [re, troca] of PADROES[base]) if (re.test(texto)) return texto.replace(re, troca);
  return texto;
}

/** Nomes dos idiomas, para o menu de escolha (cada um no próprio idioma). */
export const IDIOMAS_COMPLETOS: Array<[IdiomaCompleto, string]> = [["pt-BR", "Português"], ["en", "English"], ["es", "Español"]];
const NOMES_PARCIAIS: Record<IdiomaParcial, string> = {
  fr: "Français", de: "Deutsch", it: "Italiano", ca: "Català", nl: "Nederlands", sv: "Svenska", da: "Dansk", nb: "Norsk bokmål", fi: "Suomi", pl: "Polski", cs: "Čeština", ro: "Română", hu: "Magyar", tr: "Türkçe",
  ru: "Русский", uk: "Українська", el: "Ελληνικά", ar: "العربية", he: "עברית", id: "Bahasa Indonesia", vi: "Tiếng Việt", ja: "日本語", ko: "한국어", "zh-CN": "中文（简体）",
};
export const NOMES_IDIOMAS: Array<[Idioma, string]> = [...IDIOMAS_COMPLETOS, ...ORDEM.map((i): [Idioma, string] => [i, NOMES_PARCIAIS[i]])];

/** Quantos textos cada idioma traduz (para conferir cobertura nos testes). */
export const tamanhoDoDicionario = (i: Exclude<IdiomaCompleto, "pt-BR">): number => Object.keys(DICIONARIOS[i]).length;

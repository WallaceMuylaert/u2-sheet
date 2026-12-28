/**
 * Teclas de acesso da faixa (como o Alt do Excel): uma ou duas letras por botão, sem que uma seja o
 * começo de outra (digitar "F" nunca fica em dúvida entre "F" e "FS").
 */

/** Letras de uma guia, como no Excel em português (Página Inicial = C, Inserir = T…). */
export const LETRAS_DAS_GUIAS: Readonly<Record<string, string>> = {
  "Início": "C", Inserir: "T", Dados: "S", "Fórmulas": "U", "Revisão": "R", Layout: "P", Exibir: "K", Desenvolvedor: "V",
};

const limpar = (s: string): string => s.normalize("NFD").replace(/[̀-ͯ]/g, "").toUpperCase().replace(/[^A-Z0-9]/g, "");

/** Uma tecla de acesso para cada rótulo (mesma ordem). Rótulo vazio ganha um número. */
export function atribuirLetras(rotulos: string[]): string[] {
  const out: string[] = new Array(rotulos.length).fill("");
  const porLetra = new Map<string, number[]>();
  rotulos.forEach((r, i) => {
    const l = limpar(r)[0] ?? "";
    if (!porLetra.has(l)) porLetra.set(l, []);
    porLetra.get(l)!.push(i);
  });
  for (const [letra, is] of porLetra) {
    if (letra && is.length === 1) {
      out[is[0]!] = letra;
      continue;
    }
    // várias com a mesma letra (ou sem letra): duas teclas, a 2ª tirada do próprio rótulo quando dá
    const usadas = new Set<string>();
    for (const i of is) {
      const resto = limpar(rotulos[i]!).slice(1) + "123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ";
      const segunda = [...resto].find((ch) => !usadas.has((letra || "0") + ch))!;
      const t = (letra || "0") + segunda;
      usadas.add(t);
      out[i] = t;
    }
  }
  return out;
}

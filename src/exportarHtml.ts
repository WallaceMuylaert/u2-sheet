import { htmlDeImpressao, type ObjetoImpresso } from "./impressao";
import type { Efeito } from "./condicional";
import type { Aba, Planilha } from "./model";

/** Salvar como página da Web (.html): todas as abas visíveis, com formatos, gráficos e imagens, num arquivo só e sem scripts. */

const esc = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

/** Margem negativa: a "folha" fica larga o bastante para a tabela nunca ser dividida em páginas. */
const SEM_PAPEL = { esq: -1e6, dir: 0, cima: 0, baixo: 0 };

export interface PecasDaAba {
  efeito?: ((l: number, c: number) => Efeito | null) | undefined;
  objetos?: ObjetoImpresso[] | undefined;
}

export function escreverHtml(p: Planilha, titulo: string, pecas: (aba: Aba) => PecasDaAba = () => ({}), idioma = "pt-BR"): string {
  const abas = p.abas.filter((a) => !a.oculta);
  const partes = abas.map((aba, i) => {
    const x = pecas(aba);
    // sem papel: nada de quebras, títulos repetidos nem encolher
    const limpa: Aba = { ...aba, preservado: { ...aba.preservado, quebrasLinhas: undefined, quebrasColunas: undefined, escala: undefined, ajustePagina: undefined } };
    const html = htmlDeImpressao(limpa, p.estilos, { margens: SEM_PAPEL }, x.efeito, x.objetos ?? []);
    const corpo = html.slice(html.indexOf("<body>") + 6, html.lastIndexOf("</body>"));
    return `<section id="aba${i + 1}" aria-label="${esc(aba.nome)}"${aba.mostrarGrade ? ' class="grade"' : ""}><h2>${esc(aba.nome)}</h2>${corpo}</section>`;
  });
  const indice = abas.length > 1 ? `<nav>${abas.map((a, i) => `<a href="#aba${i + 1}">${esc(a.nome)}</a>`).join("")}</nav>` : "";
  return `<!DOCTYPE html>
<html lang="${idioma}"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>${esc(titulo)}</title><style>
body{margin:0;padding:0 16px 48px;font-family:Calibri,Carlito,Arial,sans-serif;background:#fff;color:#000}
nav{position:sticky;top:0;z-index:2;display:flex;gap:4px;overflow-x:auto;margin:0 -16px;padding:8px 16px;background:#f3f3f3;border-bottom:1px solid #d4d4d4}
nav a{padding:4px 12px;border-radius:4px;color:#107c41;text-decoration:none;white-space:nowrap}nav a:hover{background:#e2efe7}
section{overflow-x:auto;scroll-margin-top:48px}h2{font-size:18px;margin:20px 0 8px}
table{border-collapse:collapse;table-layout:fixed}
td{overflow:hidden;padding:0 3px;box-sizing:border-box;font-size:11pt;vertical-align:bottom;white-space:nowrap}
.grade td{outline:0.5px solid #d4d4d4;outline-offset:-0.5px}
</style></head><body>${indice}${partes.join("\n")}</body></html>`;
}

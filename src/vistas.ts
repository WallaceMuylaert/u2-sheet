import type { Aba, Filtro, Planilha } from "./model";
import { indiceParaColuna } from "./xlsx";
import { attr, decodificar, els, primeiro } from "./xml";

/**
 * Modos de exibição personalizados (Exibir → Modos de exibição, no Excel): um nome para o zoom, a grade, os painéis,
 * o filtro e as linhas e colunas ocultas de cada aba. No arquivo: `customWorkbookViews`, `customSheetViews` e os nomes
 * ocultos `Z_…_.wvu.Rows` e `.wvu.Cols`.
 */

/** Como uma aba fica num modo de exibição. */
export interface VistaDaAba {
  /** GUID do modo, sem chaves. */
  id: string;
  /** A aba que fica aberta. */
  ativa?: true | undefined;
  zoom: number;
  grade: boolean;
  cabecalhos: boolean;
  congelarLinhas: number;
  congelarColunas: number;
  ocultaLinhas: Set<number>;
  ocultaColunas: Set<number>;
  filtro?: Filtro | undefined;
  celula?: { l: number; c: number } | undefined;
}

export const semVista = (p: Planilha, id: string): { vistas: Planilha["vistas"]; abas: Array<[Aba, VistaDaAba[] | undefined]> } => ({
  vistas: p.vistas?.filter((x) => x.id !== id),
  abas: p.abas.map((a) => [a, a.vistas?.filter((x) => x.id !== id)]),
});

const X = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const nomeOculto = (id: string, parte: string): string => `Z_${id.replace(/-/g, "_")}_.wvu.${parte}`;
export const ehNomeDeVista = (nome: string): boolean => /^Z_[0-9A-F]{8}(_[0-9A-F]{4}){3}_[0-9A-F]{12}_\.wvu\./i.test(nome);

/** 0,1,2,5 → [[0,2],[5,5]] */
function faixas(s: Set<number>): Array<[number, number]> {
  const r: Array<[number, number]> = [];
  for (const i of [...s].sort((a, b) => a - b)) {
    const u = r.at(-1);
    if (u && u[1] === i - 1) u[1] = i;
    else r.push([i, i]);
  }
  return r;
}

// ------------------------------------------------------------------ gravação

export const xmlVistasDaPasta = (p: Planilha, abas: Aba[]): string =>
  p.vistas?.length
    ? `<customWorkbookViews>${p.vistas.map((x) => `<customWorkbookView name="${X(x.nome)}" guid="{${x.id}}" windowWidth="1200" windowHeight="800" activeSheetId="${Math.max(0, abas.findIndex((a) => a.vistas?.some((y) => y.id === x.id && y.ativa))) + 1}"/>`).join("")}</customWorkbookViews>`
    : "";

export function xmlVistasDaAba(aba: Aba, xmlFiltro: (a: Aba) => string): string {
  if (!aba.vistas?.length) return "";
  const vistas = aba.vistas.map((x) => {
    const [cl, cc] = [x.congelarLinhas, x.congelarColunas];
    const pane = cl || cc ? `<pane${cc ? ` xSplit="${cc}"` : ""}${cl ? ` ySplit="${cl}"` : ""} topLeftCell="${indiceParaColuna(cc)}${cl + 1}" activePane="${cl && cc ? "bottomRight" : cl ? "bottomLeft" : "topRight"}" state="frozen"/>` : "";
    const onde = x.celula ? `${indiceParaColuna(x.celula.c)}${x.celula.l + 1}` : "";
    const sel = onde ? `<selection${pane ? ` pane="${cl && cc ? "bottomRight" : cl ? "bottomLeft" : "topRight"}"` : ""} activeCell="${onde}" sqref="${onde}"/>` : "";
    const filtro = x.filtro ? xmlFiltro({ ...aba, filtro: x.filtro }) : "";
    return `<customSheetView guid="{${x.id}}" scale="${Math.round(Math.min(4, Math.max(0.1, x.zoom)) * 100)}"${x.grade ? "" : ' showGridLines="0"'}${x.cabecalhos ? "" : ' showRowCol="0"'}${filtro ? ' showAutoFilter="1"' : ""}${x.ocultaLinhas.size ? ' hiddenRows="1"' : ""}${x.ocultaColunas.size ? ' hiddenColumns="1"' : ""}>${pane}${sel}${filtro}</customSheetView>`;
  });
  return `<customSheetViews>${vistas.join("")}</customSheetViews>`;
}

/** Os nomes ocultos onde o Excel guarda as linhas e colunas escondidas de cada modo. */
export function nomesDasVistas(aba: Aba, indice: number): string[] {
  const nome = `'${aba.nome.slice(0, 31).replace(/'/g, "''")}'`;
  const um = (id: string, parte: string, refs: string[]): string[] => (refs.length ? [`<definedName name="${nomeOculto(id, parte)}" localSheetId="${indice}" hidden="1">${X(refs.map((r) => `${nome}!${r}`).join(","))}</definedName>`] : []);
  return (aba.vistas ?? []).flatMap((x) => [
    ...um(x.id, "Cols", faixas(x.ocultaColunas).map(([a, b]) => `$${indiceParaColuna(a)}:$${indiceParaColuna(b)}`)),
    ...um(x.id, "Rows", faixas(x.ocultaLinhas).map(([a, b]) => `$${a + 1}:$${b + 1}`)),
  ]);
}

// ------------------------------------------------------------------ leitura

const guid = (s: string | null): string => (s ?? "").replace(/[{}]/g, "").toUpperCase();
const ligado = (v: string | null, padrao: boolean): boolean => (v === null ? padrao : v === "1" || v === "true");

/** `lerFiltro` recebe o XML de um `<autoFilter>`. */
export function lerVistasDaAba(xmlVistas: string, lerFiltro: (e: { attrs: string; miolo: string }) => Filtro | undefined, lerRef: (r: string) => { l: number; c: number }): VistaDaAba[] {
  return els(xmlVistas, "customSheetView").flatMap((e) => {
    const id = guid(attr(e, "guid"));
    if (!id) return [];
    const pane = primeiro(e.miolo, "pane");
    const preso = /^frozen/.test(attr(pane, "state") ?? "");
    const celula = attr(primeiro(e.miolo, "selection"), "activeCell");
    const f = primeiro(e.miolo, "autoFilter");
    const filtro = f && ligado(attr(e, "showAutoFilter"), false) ? lerFiltro(f) : undefined;
    return [{
      id, zoom: Number(attr(e, "scale") ?? 100) / 100 || 1, grade: ligado(attr(e, "showGridLines"), true), cabecalhos: ligado(attr(e, "showRowCol"), true),
      congelarLinhas: preso ? Number(attr(pane, "ySplit") ?? 0) : 0, congelarColunas: preso ? Number(attr(pane, "xSplit") ?? 0) : 0,
      ocultaLinhas: new Set<number>(), ocultaColunas: new Set<number>(),
      ...(filtro ? { filtro } : {}), ...(celula ? { celula: lerRef(celula) } : {}),
    }];
  });
}

/** Os nomes dos modos e o que cada um esconde (nomes ocultos do workbook). */
export function completarVistas(p: Planilha, workbook: string, porIndice: Map<number, Aba>, coluna: (s: string) => number): void {
  const vistas = els(primeiro(workbook, "customWorkbookViews")?.miolo ?? "", "customWorkbookView").flatMap((e) => {
    const id = guid(attr(e, "guid"));
    const nome = attr(e, "name");
    if (!id || !nome) return [];
    // activeSheetId é o número (sheetId) da aba, não a posição
    const pos = els(workbook, "sheet").findIndex((s) => attr(s, "sheetId") === attr(e, "activeSheetId"));
    const ativa = porIndice.get(pos)?.vistas?.find((x) => x.id === id);
    if (ativa) ativa.ativa = true;
    return [{ id, nome }];
  });
  if (vistas.length) p.vistas = vistas;
  const ids = new Set(vistas.map((x) => x.id));
  for (const a of p.abas) {
    const boas = a.vistas?.filter((x) => ids.has(x.id));
    if (boas?.length) a.vistas = boas;
    else delete a.vistas;
  }
  for (const d of els(workbook, "definedName")) {
    const m = /^Z_([0-9A-F_]+)_\.wvu\.(Rows|Cols)$/i.exec(attr(d, "name") ?? "");
    const x = m && porIndice.get(Number(attr(d, "localSheetId") ?? -1))?.vistas?.find((y) => y.id === m[1]!.replace(/_/g, "-").toUpperCase());
    if (!m || !x) continue;
    for (const r of decodificar(d.miolo).matchAll(m[2]!.toLowerCase() === "rows" ? /\$(\d+):\$(\d+)/g : /\$([A-Z]+):\$([A-Z]+)/g)) {
      const linhas = m[2]!.toLowerCase() === "rows";
      const [a, b] = linhas ? [Number(r[1]) - 1, Number(r[2]) - 1] : [coluna(r[1]!), coluna(r[2]!)];
      for (let i = a; i <= Math.min(b, a + 100_000); i++) (linhas ? x.ocultaLinhas : x.ocultaColunas).add(i);
    }
  }
}

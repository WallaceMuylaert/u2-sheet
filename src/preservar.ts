import { deslocarReferencias, renomearAbaNaFormula } from "./formulas";
import { deslocarVml } from "./guardar";
import type { Aba, FaixaDeEstilo, GuardadosDaAba, Preservado } from "./model";
import { indiceParaColuna, lerReferencia } from "./xlsx";
import { attr, decodificar, els, primeiro } from "./xml";

/**
 * O que o U2 não edita, mas não pode perder ao salvar: proteção, cor da aba, quebras de página, sparklines, formas...
 * Fica guardado em `Aba.preservado` quase sempre como veio no arquivo e volta para ele ao gravar. O objeto nunca é
 * alterado no lugar (as funções daqui devolvem outro), então o desfazer só precisa guardar a referência.
 */

type Eixo = "l" | "c";
type Modo = "inserir" | "excluir";

const X = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const ligado = (v: string | null): boolean => v === "1" || v === "true";

export const NS_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
export const NS_XM = "http://schemas.microsoft.com/office/excel/2006/main";
const URI_SPARKLINES = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";
const URI_CONDICIONAIS = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}";

/**
 * Deixa um trecho de XML valendo sozinho: declara nele os prefixos (`xmlns:x`) que estavam declarados mais acima.
 * `contexto` são as aberturas dos elementos de fora. Devolve null se algum prefixo não tiver declaração.
 */
export function autossuficiente(xml: string, contexto: string): string | null {
  const limpo = xml.replace(/\sxr\d*:uid="[^"]*"/g, "");
  const usados = new Set<string>();
  for (const m of limpo.matchAll(/<\/?([\w.-]+):/g)) usados.add(m[1]!);
  for (const tag of limpo.matchAll(/<[^!?/][^>]*>/g)) {
    for (const m of tag[0].matchAll(/\s([\w.-]+):[\w.-]+="/g)) usados.add(m[1]!);
    for (const m of tag[0].matchAll(/\sRequires="([^"]*)"/g)) for (const p of m[1]!.split(/\s+/)) if (p) usados.add(p);
  }
  usados.delete("xmlns");
  usados.delete("xml");
  const fim = limpo.search(/[\s/>]/);
  const abertura = limpo.slice(0, limpo.indexOf(">") + 1);
  let novas = "";
  for (const p of usados) {
    if (abertura.includes(` xmlns:${p}="`)) continue;
    const fora = [...contexto.matchAll(new RegExp(`\\sxmlns:${p.replace(/[.-]/g, "\\$&")}="([^"]*)"`, "g"))].at(-1);
    if (fora) novas += ` xmlns:${p}="${fora[1]}"`;
    else if (!limpo.includes(` xmlns:${p}="`)) return null;
  }
  return limpo.slice(0, fim) + novas + limpo.slice(fim);
}

// ------------------------------------------------------------------ leitura

/** Abertura do elemento raiz (com as declarações de namespace). */
const raizDe = (xml: string): string => /<(?![?!])[^>]*>/.exec(xml)?.[0] ?? "";

/** O elemento inteiro (com a tag), como veio no arquivo; só vale para elementos sem filhos. */
function vazioComoVeio(nome: string, attrs: string | undefined): string | undefined {
  if (attrs === undefined) return undefined;
  const a = attrs.replace(/\s[\w.-]+:[\w.-]+="[^"]*"/g, "").replace(/\/$/, "").trim();
  return a ? `<${nome} ${a}/>` : undefined;
}

const VISTA = ["showFormulas", "showRowColHeaders", "showZeros", "zoomScale", "zoomScaleNormal"];

/** Lê o que vai em `Aba.preservado` a partir do XML da aba (sem as células). `avisar` recebe o que não será gravado. */
export function lerPreservado(xml: string, avisar: (o: string) => void): Preservado {
  const p: Preservado = {};
  const poe = <K extends keyof Preservado>(k: K, v: Preservado[K]): void => void (v !== undefined && (p[k] = v));
  poe("protecao", vazioComoVeio("sheetProtection", primeiro(xml, "sheetProtection")?.attrs));
  poe("corAba", vazioComoVeio("tabColor", primeiro(primeiro(xml, "sheetPr")?.miolo ?? "", "tabColor")?.attrs));
  poe("opcoesImpressao", vazioComoVeio("printOptions", primeiro(xml, "printOptions")?.attrs));
  const vista = primeiro(xml, "sheetView");
  const daVista = VISTA.map((k) => [k, attr(vista, k)] as const).filter(([, v]) => v !== null).map(([k, v]) => ` ${k}="${X(v!)}"`).join("");
  if (daVista) p.vista = daVista;
  const ps = primeiro(xml, "pageSetup");
  const escala = Number(attr(ps, "scale") ?? 100);
  if (escala >= 10 && escala <= 400 && escala !== 100) p.escala = Math.trunc(escala);
  if (ligado(attr(primeiro(xml, "pageSetUpPr"), "fitToPage"))) p.ajustePagina = { largura: Number(attr(ps, "fitToWidth") ?? 1), altura: Number(attr(ps, "fitToHeight") ?? 1) };
  const quebras = (nome: string): number[] | undefined => {
    const ids = els(primeiro(xml, nome)?.miolo ?? "", "brk").map((b) => Number(attr(b, "id"))).filter((n) => Number.isInteger(n) && n > 0);
    return ids.length ? [...new Set(ids)] : undefined;
  };
  poe("quebrasLinhas", quebras("rowBreaks"));
  poe("quebrasColunas", quebras("colBreaks"));
  const estilosCol = els(primeiro(xml, "cols")?.miolo ?? "", "col").flatMap((c): FaixaDeEstilo[] => {
    const estilo = Number(attr(c, "style") ?? 0);
    return estilo ? [{ de: Number(attr(c, "min")) - 1, ate: Number(attr(c, "max")) - 1, estilo }] : [];
  });
  if (estilosCol.length) p.estiloColunas = estilosCol;
  const liberados = els(primeiro(xml, "protectedRanges")?.miolo ?? "", "protectedRange").flatMap((e) => vazioComoVeio("protectedRange", e.attrs) ?? []);
  if (liberados.length) p.intervalosEditaveis = liberados;
  lerExtensoes(xml, p, avisar);
  return p;
}

/** O `<extLst>` da própria aba (o último elemento), não o de dentro de uma regra condicional. */
export function extensoesDaAba(xml: string): string {
  const m = /<\/((?:\w+:)?)extLst>\s*<\/(?:\w+:)?worksheet>\s*$/.exec(xml);
  if (!m) return "";
  const i = xml.lastIndexOf(`<${m[1]}extLst`);
  return i < 0 ? "" : xml.slice(i, m.index);
}

function lerExtensoes(xml: string, p: Preservado, avisar: (o: string) => void): void {
  const lista = extensoesDaAba(xml);
  if (!lista) return;
  const raiz = raizDe(xml);
  for (const ext of lista.matchAll(/<(?:\w+:)?ext(\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?ext>/g)) {
    const miolo = ext[2]!;
    const contexto = raiz + ext[0].slice(0, ext[0].indexOf(">") + 1) + (/^\s*<[^>]*>/.exec(miolo)?.[0] ?? "");
    for (const g of miolo.matchAll(/<(?:\w+:)?sparklineGroup[\s>][\s\S]*?<\/(?:\w+:)?sparklineGroup>/g)) {
      const x = autossuficiente(g[0], contexto);
      if (x) (p.sparklines ??= []).push(x);
    }
    for (const c of miolo.matchAll(/<(?:\w+:)?conditionalFormatting[\s>][\s\S]*?<\/(?:\w+:)?conditionalFormatting>/g)) {
      const x = autossuficiente(c[0], contexto);
      if (x) (p.condicionais14 ??= []).push(x);
    }
  }
}

// ------------------------------------------------------------------ inserir e excluir, renomear

function faixa(ini: number, fim: number, em: number, n: number, modo: Modo): [number, number] | null {
  const a = modo === "inserir" ? (ini >= em ? ini + n : ini) : ini < em ? ini : ini >= em + n ? ini - n : em;
  const b = modo === "inserir" ? (fim >= em ? fim + n : fim) : fim < em ? fim : fim >= em + n ? fim - n : em - 1;
  return b < a ? null : [a, b];
}

/** Desloca um `sqref` ("A1:B2 D4"). Vazio se todas as células sumiram. */
function deslocarSqref(sqref: string, eixo: Eixo, em: number, n: number, modo: Modo): string {
  return sqref.split(/\s+/).filter(Boolean).flatMap((ref) => {
    const [a, b = a] = ref.split(":") as [string, string?];
    const x = lerReferencia(a);
    const y = lerReferencia(b);
    const r = faixa(x[eixo], y[eixo], em, n, modo);
    if (!r) return [];
    x[eixo] = r[0];
    y[eixo] = r[1];
    const ini = `${indiceParaColuna(x.c)}${x.l + 1}`;
    const fim = `${indiceParaColuna(y.c)}${y.l + 1}`;
    return [ref.includes(":") ? `${ini}:${fim}` : ini];
  }).join(" ");
}

const FORMULA_XM = /(<(?:\w+:)?f>)([^<]*)(<\/(?:\w+:)?f>)/g;
const SQREF_XM = /(<(?:\w+:)?sqref>)([^<]*)(<\/(?:\w+:)?sqref>)/g;

/** Tira do grupo os sparklines sem célula ou sem dados; null se não sobrou nenhum. */
export function limparSparklines(xml: string): string | null {
  const r = xml.replace(/<(?:\w+:)?sparkline>[\s\S]*?<\/(?:\w+:)?sparkline>/g, (s) => (/#REF!/.test(s) || /<(?:\w+:)?sqref>\s*</.test(s) ? "" : s));
  return /<(?:\w+:)?sparkline>/.test(r) ? r : null;
}

/** Leva uma ponta de desenho (índice e deslocamento) para depois da mudança; `final`: a ponta de baixo ou da direita. */
function movedor(em: number, n: number, modo: Modo): (i: number, off: number, final: boolean) => [number, number] {
  const sumiu = (i: number): boolean => modo === "excluir" && i >= em && i < em + n;
  // a ponta que termina exatamente na divisa não cresce quando se insere ali
  return (i, off, final) => (sumiu(i) ? [em, 0] : modo === "inserir" ? [i > em || (i === em && !(final && off === 0)) ? i + n : i, off] : [i < em ? i : i - n, off]);
}

/** O que aponta para outras partes do arquivo, no lugar novo. */
function deslocarGuardados(g: GuardadosDaAba, eixo: Eixo, em: number, n: number, modo: Modo): GuardadosDaAba | undefined {
  const r: GuardadosDaAba = { ...g };
  const mover = movedor(em, n, modo);
  const some = (i: number): boolean => modo === "excluir" && i >= em && i < em + n;
  if (g.objetos) {
    const l = g.objetos.flatMap((o) => {
      const vml = deslocarVml(o.vml, (i, off, final) => (some(i) ? null : mover(i, off, final)), eixo);
      const xml = o.xml === undefined ? undefined : /<(?:\w+:)?from>/.test(o.xml) ? deslocarAncora(o.xml, eixo, em, n, modo) : o.xml;
      return vml === null || xml === null ? [] : [{ ...o, vml, ...(xml !== undefined ? { xml } : {}) }];
    });
    r.objetos = l.length ? l : undefined;
  }
  if (g.dinamicas) {
    const [a, b] = eixo === "l" ? (["l1", "l2"] as const) : (["c1", "c2"] as const);
    // mexer no meio de uma tabela dinâmica muda o tamanho dela: aí ficam só os valores
    const l = g.dinamicas.flatMap((d) => {
      const f = faixa(d.local[a], d.local[b], em, n, modo);
      return f && f[1] - f[0] === d.local[b] - d.local[a] ? [{ ...d, local: { ...d.local, [a]: f[0], [b]: f[1] } }] : [];
    });
    r.dinamicas = l.length ? l : undefined;
  }
  if (g.erros) r.erros = naoVazia(g.erros.map((x) => noSqref(x, eixo, em, n, modo)));
  return Object.values(r).some((v) => v !== undefined) ? r : undefined;
}

/** O elemento com o atributo `sqref` deslocado; null se não sobrou célula. */
function noSqref(x: string, eixo: Eixo, em: number, n: number, modo: Modo): string | null {
  const novo = x.replace(/(\ssqref=")([^"]*)/, (_, a: string, s: string) => a + deslocarSqref(s, eixo, em, n, modo));
  return /\ssqref="\s*"/.test(novo) ? null : novo;
}

function deslocarAncora(xml: string, eixo: Eixo, em: number, n: number, modo: Modo): string | null {
  const raiz = raizDe(xml);
  if (/absoluteAnchor/.test(raiz) || /\seditAs="absolute"/.test(raiz)) return xml;
  const tag = eixo === "l" ? "row" : "col";
  const re = (ponta: string): RegExp => new RegExp(`(<(?:\\w+:)?${ponta}>[\\s\\S]*?<(?:\\w+:)?${tag}>)(\\d+)(</(?:\\w+:)?${tag}>\\s*<(?:\\w+:)?${tag}Off>)(-?\\d+)`);
  const de = re("from").exec(xml);
  if (!de) return xml;
  const ate = re("to").exec(xml);
  const sumiu = (i: number): boolean => modo === "excluir" && i >= em && i < em + n;
  const mover = movedor(em, n, modo);
  const f = Number(de[2]);
  const [nf, of] = mover(f, Number(de[4]), false);
  const troca = (x: string, ponta: string, i: number, off: number): string => x.replace(re(ponta), (_, a: string, _i: string, b: string) => `${a}${i}${b}${off}`);
  let saida = troca(xml, "from", nf, of);
  if (ate) {
    const t = Number(ate[2]);
    if (sumiu(f) && sumiu(t)) return null;
    const [nt, ot] = /\seditAs="oneCell"/.test(raiz) ? [t + nf - f, Number(ate[4])] : mover(t, Number(ate[4]), true);
    saida = troca(saida, "to", nt, ot);
  }
  return saida;
}

/** Posições (quebras, estilos de linha e coluna, sparklines, formas) quando linhas ou colunas da própria aba mudam. */
export function deslocarPosicoes(p: Preservado, eixo: Eixo, em: number, n: number, modo: Modo): Preservado {
  const r: Preservado = { ...p };
  const kq = eixo === "l" ? "quebrasLinhas" : "quebrasColunas";
  if (p[kq]) {
    const q = [...new Set(p[kq].map((i) => (modo === "inserir" ? (i >= em ? i + n : i) : i < em ? i : Math.max(em, i - n))))].filter((i) => i > 0);
    r[kq] = q.length ? q : undefined;
  }
  if (eixo === "l" && p.estiloLinhas) {
    const m = new Map<number, number>();
    for (const [l, e] of p.estiloLinhas) {
      const f = faixa(l, l, em, n, modo);
      if (f) m.set(f[0], e);
    }
    r.estiloLinhas = m.size ? m : undefined;
  }
  if (eixo === "c" && p.estiloColunas) {
    const l = p.estiloColunas.flatMap((x) => {
      const f = faixa(x.de, x.ate, em, n, modo);
      return f && f[0] <= 16383 ? [{ ...x, de: f[0], ate: Math.min(16383, f[1]) }] : [];
    });
    r.estiloColunas = l.length ? l : undefined;
  }
  const comSqref = (x: string): string => x.replace(SQREF_XM, (_, a: string, s: string, b: string) => a + deslocarSqref(s, eixo, em, n, modo) + b);
  if (p.sparklines) r.sparklines = naoVazia(p.sparklines.map((x) => limparSparklines(comSqref(x))));
  if (p.condicionais14) r.condicionais14 = naoVazia(p.condicionais14.map(comSqref).map((x) => (/<(?:\w+:)?sqref>\s*</.test(x) ? null : x)));
  if (p.formas) r.formas = naoVazia(p.formas.map((x) => deslocarAncora(x, eixo, em, n, modo)));
  if (p.intervalosEditaveis) r.intervalosEditaveis = naoVazia(p.intervalosEditaveis.map((x) => noSqref(x, eixo, em, n, modo)));
  if (p.guardados) r.guardados = deslocarGuardados(p.guardados, eixo, em, n, modo);
  return r;
}

export const naoVazia = (l: Array<string | null>): string[] | undefined => {
  const r = l.filter((x): x is string => x !== null);
  return r.length ? r : undefined;
};

/** Aplica `f` a todas as fórmulas guardadas (dados dos sparklines, regras, texto de forma ligado a uma célula). */
function trocarFormulas(p: Preservado, f: (formula: string) => string): Preservado {
  let mudou = false;
  const troca = (bruta: string): string => {
    const antes = decodificar(bruta);
    const depois = f(antes);
    if (depois === antes) return bruta;
    mudou = true;
    return X(depois);
  };
  const xm = (x: string): string => x.replace(FORMULA_XM, (_, a: string, s: string, b: string) => a + troca(s) + b);
  const r: Preservado = { ...p };
  if (p.sparklines) r.sparklines = naoVazia(p.sparklines.map((x) => limparSparklines(xm(x))));
  if (p.condicionais14) r.condicionais14 = p.condicionais14.map(xm);
  if (p.formas) {
    r.formas = p.formas.map((x) =>
      x.replace(/(\stextlink=")([^"]+)(")/g, (_, a: string, s: string, b: string) => {
        const nova = troca(s);
        return nova.includes("#REF!") ? "" : a + nova + b;
      }),
    );
  }
  const g = p.guardados;
  if (g?.dinamicas || g?.objetos) {
    r.guardados = {
      ...g,
      ...(g.dinamicas ? { dinamicas: g.dinamicas.map((d) => {
        const fonte = d.fonte && f(d.fonte);
        if (fonte === d.fonte) return d;
        mudou = true;
        return { ...d, fonte };
      }) } : {}),
      // célula ligada e lista de um controle
      ...(g.objetos ? { objetos: g.objetos.map((o) => ({ ...o, vml: o.vml.replace(/<x:(FmlaLink|FmlaRange)>([^<]*)<\/x:\1>/g, (_, tag: string, s: string) => {
        const nova = troca(s);
        return nova.includes("#REF!") ? "" : `<x:${tag}>${nova}</x:${tag}>`;
      }) })) } : {}),
    };
  }
  return mudou ? r : p;
}

/** Fórmulas guardadas na aba `dona`, depois de inserir ou excluir linhas ou colunas na aba `alvo`. */
export const deslocarFormulasPreservadas = (p: Preservado, dona: string, alvo: string, eixo: Eixo, em: number, n: number, modo: Modo): Preservado =>
  trocarFormulas(p, (f) => deslocarReferencias(f, dona, alvo, eixo, em, n, modo));

export const renomearNoPreservado = (p: Preservado, de: string, para: string | null): Preservado => trocarFormulas(p, (f) => renomearAbaNaFormula(f, de, para));

// ------------------------------------------------------------------ gravação

/** Os ids das barras de dados que têm um bloco x14. */
export const barrasComDetalhes = (p: Preservado | undefined): Set<string> => new Set((p?.condicionais14 ?? []).flatMap((x) => [...x.matchAll(/<(?:\w+:)?cfRule\s[^>]*type="dataBar"[^>]*>/g)].flatMap((m) => /\sid="([^"]*)"/.exec(m[0])?.[1] ?? [])));

/** `barras`: os ids que as regras comuns da aba ainda usam (a regra apagada leva os detalhes junto). */
export function xmlExtensoes(p: Preservado | undefined, outras: string[] = [], barras: Set<string> = new Set()): string {
  const partes = [...outras];
  const c14 = (p?.condicionais14 ?? []).flatMap((x) => {
    const limpo = x.replace(/<((?:\w+:)?)cfRule\s[^>]*type="dataBar"[\s\S]*?<\/\1cfRule>/g, (e) => (barras.has(/\sid="([^"]*)"/.exec(e)?.[1] ?? "") ? e : ""));
    return /<(?:\w+:)?cfRule[\s>]/.test(limpo) ? [limpo] : [];
  });
  if (c14.length) partes.push(`<ext uri="${URI_CONDICIONAIS}" xmlns:x14="${NS_X14}"><x14:conditionalFormattings>${c14.join("")}</x14:conditionalFormattings></ext>`);
  if (p?.sparklines) partes.push(`<ext uri="${URI_SPARKLINES}" xmlns:x14="${NS_X14}"><x14:sparklineGroups xmlns:xm="${NS_XM}">${p.sparklines.join("")}</x14:sparklineGroups></ext>`);
  return partes.length ? `<extLst>${partes.join("")}</extLst>` : "";
}

export function xmlQuebras(p: Preservado | undefined): string {
  const lista = (tag: string, ids: number[] | undefined, max: number): string =>
    ids?.length ? `<${tag} count="${ids.length}" manualBreakCount="${ids.length}">${[...ids].sort((a, b) => a - b).map((i) => `<brk id="${i}" max="${max}" man="1"/>`).join("")}</${tag}>` : "";
  return lista("rowBreaks", p?.quebrasLinhas, 16383) + lista("colBreaks", p?.quebrasColunas, 1048575);
}

/** Âncoras das formas, com os números (`id`) refeitos a partir de `primeiroId` para não repetir os dos gráficos e imagens. */
export function xmlFormas(formas: string[], primeiroId: number): string {
  const novos = new Map<string, number>();
  let proximo = primeiroId;
  const comIds = formas.map((x) =>
    x.replace(/(<(?:\w+:)?cNvPr\s[^>]*?\bid=")(\d+)(")/g, (_, a: string, id: string, b: string) => {
      novos.set(id, proximo);
      return `${a}${proximo++}${b}`;
    }),
  );
  // o conector aponta para as formas que liga
  return comIds.map((x) => x.replace(/<((?:\w+:)?(?:st|end)Cxn)\s([^>]*?)\bid="(\d+)"([^>]*?)\/>/g, (_, tag: string, a: string, id: string, b: string) => (novos.has(id) ? `<${tag} ${a}id="${novos.get(id)}"${b}/>` : ""))).join("");
}

/** Guarda na aba só se houver algo (a maioria dos arquivos não tem nada disso). */
export function guardarPreservado(aba: Aba, p: Preservado): void {
  if (Object.values(p).some((v) => v !== undefined)) aba.preservado = p;
}

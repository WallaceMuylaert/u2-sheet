import { strFromU8, strToU8, unzipSync } from "fflate";
import { renomearAbaNaFormula } from "./formulas";
import type { Aba, DinamicaGuardada, GuardadosDaAba, Guardado, Intervalo, ObjetoGuardado, Planilha, Relacionado, Tabela } from "./model";
import { aberturaDe, caminhoDasRels, comAtributos, filhosDe, lerRelacoes, lerTipos, tipoCurto, xmlRelacao, xmlRelacoes, type Relacao } from "./pacote";
import { autossuficiente, extensoesDaAba } from "./preservar";
import { indiceParaColuna, lerReferencia } from "./xlsx";
import { attr, decodificar, els, primeiro } from "./xml";

/**
 * As partes do .xlsx que o U2 não edita (segmentações, linhas do tempo, vínculos com outros arquivos, objetos
 * incorporados, conexões, tabelas dinâmicas que ele não entende, SmartArt…) voltam ao arquivo como vieram.
 *
 * No arquivo, um elemento aponta para outra parte por um `rId` que só vale dentro da parte em que está. Na leitura cada
 * um vira uma ficha que vale na pasta inteira ("u2r12", em `Planilha.guardado.relacoes`); o elemento pode então mudar
 * de lugar, e na gravação a ficha volta a ser um `rId`, com a parte e tudo de que ela depende. `Planilha.guardado`
 * nunca é alterado depois de aberto o arquivo.
 */

const X = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const NS_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const NS_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";

const APONTA = /(\s[\w.-]+:(?:id|embed|link|pict|dm|lo|qs|cs|relid|href)=")([^"]*)(")/g;
const FICHA = /"(u2r\d+)"/g;
/** Segmentação ou linha do tempo no desenho da aba: o nome dela. */
const SEGMENTACAO = /<(?:\w+:)?(?:slicer|timeslicer)\s[^>]*?\bname="([^"]*)"/;
export const segmentacaoDaForma = (xml: string): string | null => (/<(?:\w+:)?graphicFrame[\s>]/.test(xml) && SEGMENTACAO.exec(xml)?.[1]) || null;

const intervaloDe = (ref: string): Intervalo | null => {
  if (!/^\$?[A-Z]{1,3}\$?\d+(:\$?[A-Z]{1,3}\$?\d+)?$/i.test(ref)) return null;
  const [a, b = a] = ref.replace(/\$/g, "").split(":") as [string, string?];
  const x = lerReferencia(a);
  const y = lerReferencia(b);
  return { l1: x.l, c1: x.c, l2: y.l, c2: y.c };
};
const refDe = (i: Intervalo): string => `${indiceParaColuna(i.c1)}${i.l1 + 1}:${indiceParaColuna(i.c2)}${i.l2 + 1}`;

/** O desenho sem o lugar e os números dele: igual ao que veio do arquivo, o original pode voltar. */
function assinatura(forma: string): string {
  const x = forma
    .replace(/<(?:\w+:)?(from|to|ext|pos)(?:\s[^>]*)?(?:\/>|>[\s\S]*?<\/(?:\w+:)?\1>)/, "")
    .replace(/<(?:\w+:)?to>[\s\S]*?<\/(?:\w+:)?to>/, "")
    .replace(/(<(?:\w+:)?grpSpPr(?:\s[^>]*)?>)\s*<(?:\w+:)?xfrm[\s\S]*?<\/(?:\w+:)?xfrm>/, "$1")
    .replace(/(<(?:\w+:)?cNvPr\s[^>]*?\bid=")\d+/g, "$1");
  let a = 0x811c9dc5;
  let b = 0x1234567;
  for (let i = 0; i < x.length; i++) {
    a = Math.imul(a ^ x.charCodeAt(i), 0x01000193);
    b = Math.imul(b ^ x.charCodeAt(i), 0x5bd1e995) + i;
  }
  return `${x.length}-${(a >>> 0).toString(36)}-${(b >>> 0).toString(36)}`;
}

// ------------------------------------------------------------------ leitura

/** Relações da pasta de trabalho que não são regravadas pelo U2. */
const SOLTAS_DA_PASTA = new Set(["connections", "xmlMaps", "customXml", "powerPivotData"]);
const DA_RAIZ = new Set(["core-properties", "custom-properties", "extended-properties", "classificationlabels"]);
const SOLTAS_DA_ABA = new Set(["queryTable", "tableSingleCells"]);

export class Guardador {
  readonly #ler: (p: string) => string | null;
  readonly #relacoes: Record<string, Relacionado> = {};
  readonly #fichas = new Map<string, string>();
  readonly #rels = new Map<string, Relacao[]>();
  readonly #trocadas: Record<string, string> = {};
  readonly #originais: NonNullable<Guardado["originais"]> = {};
  #n = 0;

  constructor(ler: (p: string) => string | null) {
    this.#ler = ler;
  }

  rels(parte: string): Relacao[] {
    let r = this.#rels.get(parte);
    if (!r) this.#rels.set(parte, (r = lerRelacoes(this.#ler(caminhoDasRels(parte)), parte)));
    return r;
  }

  ficha(parte: string, r: Relacao): string {
    const k = `${parte}|${r.id}`;
    let f = this.#fichas.get(k);
    if (!f) {
      f = `u2r${++this.#n}`;
      this.#fichas.set(k, f);
      this.#relacoes[f] = { tipo: r.tipo, alvo: r.alvo, ...(r.externa ? { externa: true as const } : {}), ...(r.crua ? { crua: true as const } : {}) };
    }
    return f;
  }

  /** Troca os `rId` do trecho (que está em `parte`) pelas fichas. */
  marcar(xml: string, parte: string): string {
    const rels = this.rels(parte);
    if (!rels.length) return xml;
    return xml.replace(APONTA, (tudo, a: string, id: string, b: string) => {
      const r = rels.find((x) => x.id === id);
      return r ? a + this.ficha(parte, r) + b : tudo;
    });
  }

  /** As fichas das relações que o XML da parte não cita (o estilo e as cores de um gráfico). */
  naoCitadas(xml: string, parte: string): string[] {
    return this.rels(parte).filter((r) => !xml.includes(`"${r.id}"`)).map((r) => this.ficha(parte, r));
  }

  /** A parte volta com outro conteúdo. */
  trocar(caminho: string, xml: string): void {
    this.#trocadas[caminho] = xml;
  }

  /** `forma` está no lugar de `ancora` (um SmartArt): sem mudança, volta a `ancora`. `extra`: a relação que só os dados do diagrama citam. */
  original(forma: string, ancora: string, parte: string, dados: string | null, extra: Relacao | undefined): void {
    const xml = this.marcar(ancora, parte);
    if (/\sr:\w+="(?!u2r\d)/.test(xml)) return; // falta uma peça do diagrama: fica o grupo de formas
    this.#originais[assinatura(forma)] = { xml, ...(dados && extra ? { dados, desenho: this.ficha(parte, extra) } : {}) };
  }

  /** Reúne as partes das fichas e as de que elas dependem. */
  concluir(bytes: Uint8Array, zip: Record<string, Uint8Array>, pasta: Omit<Guardado, "relacoes" | "partes" | "tipos" | "originais">): Guardado | undefined {
    if (!this.#n && !pasta.dxfs && !pasta.estilosDeTabela && !pasta.extensoesDeEstilo) return undefined;
    const quero = new Set<string>();
    const fila = Object.values(this.#relacoes).filter((r) => !r.externa && !r.crua).map((r) => r.alvo);
    for (let p = fila.pop(); p !== undefined; p = fila.pop()) {
      if (quero.has(p) || /^xl\/(workbook\.xml|worksheets\/)/.test(p)) continue;
      quero.add(p);
      for (const r of this.rels(p)) if (!r.externa && !r.crua) fila.push(r.alvo);
    }
    const nomes = [...quero];
    for (const p of nomes) quero.add(caminhoDasRels(p));
    const faltam = new Set([...quero].filter((p) => !zip[p]));
    const lidas = { ...zip, ...(faltam.size ? unzipSync(bytes, { filter: (f) => faltam.has(f.name) }) : {}) };
    const partes: Guardado["partes"] = {};
    for (const p of quero) if (lidas[p]) partes[p] = this.#trocadas[p] !== undefined ? strToU8(this.#trocadas[p]!) : lidas[p]!;
    return { relacoes: this.#relacoes, partes, tipos: lerTipos(this.#ler("[Content_Types].xml"), nomes), ...(Object.keys(this.#originais).length ? { originais: this.#originais } : {}), ...pasta };
  }
}

/** O que a pasta de trabalho tem e o U2 não edita. `nossas`: partes de customXml que são do próprio U2. */
export function lerGuardadosDaPasta(workbook: string, estilos: string | null, g: Guardador, nossas: (parte: string) => boolean): Omit<Guardado, "relacoes" | "partes" | "tipos" | "originais"> {
  const parte = "xl/workbook.xml";
  const rels = g.rels(parte);
  const deId = (id: string | null): Relacao | undefined => rels.find((r) => r.id === id);
  const abre = aberturaDe(workbook);
  const vinculos = els(primeiro(workbook, "externalReferences")?.miolo ?? "", "externalReference").flatMap((e) => {
    const r = deId(attr(e, "id"));
    return r ? [g.ficha(parte, r)] : [];
  });
  const soltas = rels.filter((r) => SOLTAS_DA_PASTA.has(tipoCurto(r)) && !nossas(r.alvo)).map((r) => g.ficha(parte, r));
  const filhos = filhosDe(workbook);
  const extensoes = filhosDe(filhos.find((f) => f.nome === "extLst")?.xml ?? "").flatMap(({ xml }) => {
    if (!/<(?:\w+:)?(slicerCaches|timelineCacheRefs|pivotCaches|timelineCachePivotCaches|dataModel)[\s>]/.test(xml)) return [];
    const x = autossuficiente(xml, abre);
    return x ? [g.marcar(x, parte)] : [];
  });
  const caches = els(primeiro(workbook.replace(/<(?:\w+:)?extLst[\s>][\s\S]*$/, ""), "pivotCaches")?.miolo ?? "", "pivotCache").flatMap((e) => {
    const r = deId(attr(e, "id"));
    return r ? [{ id: Number(attr(e, "cacheId")), ficha: g.ficha(parte, r) }] : [];
  });
  let anterior = 0;
  const nomesDasAbas: Record<number, string> = {};
  const folhas = els(workbook, "sheet").flatMap((e) => {
    const r = deId(attr(e, "id"));
    const [id, nome, estado] = [Number(attr(e, "sheetId")), attr(e, "name") ?? "", attr(e, "state")];
    if (!r || tipoCurto(r) === "worksheet" || !/sheet$/i.test(tipoCurto(r))) {
      anterior = id;
      nomesDasAbas[id] = nome;
      return [];
    }
    return [{ nome, ficha: g.ficha(parte, r), depoisDe: anterior, ...(estado ? { estado } : {}) }];
  });
  return {
    vinculos, soltas, extensoes, caches, folhas, ...(folhas.length ? { nomesDasAbas } : {}),
    raiz: lerRelacoesDaRaiz(g).filter((r) => DA_RAIZ.has(tipoCurto(r))).map((r) => g.ficha("", r)),
    ...lerEstilosGuardados(estilos),
  };
}
const lerRelacoesDaRaiz = (g: Guardador): Relacao[] => g.rels("");

/** Formatos parciais, estilos de tabela e de segmentação próprios do arquivo: quem é guardado aponta para eles pelo número. */
function lerEstilosGuardados(xml: string | null): Pick<Guardado, "dxfs" | "estilosDeTabela" | "extensoesDeEstilo" | "formatos"> {
  if (!xml) return {};
  const abre = aberturaDe(xml);
  const filhos = filhosDe(xml);
  const inteiro = (nome: string): string => filhos.find((f) => f.nome === nome)?.xml ?? "";
  const dxfs = filhosDe(inteiro("dxfs")).map((d) => autossuficiente(d.xml, abre) ?? "<dxf/>");
  const tabelas = inteiro("tableStyles");
  const proprios = filhosDe(tabelas).length ? autossuficiente(tabelas, abre) : null;
  const extensoes = filhosDe(inteiro("extLst")).flatMap(({ xml: x }) => (/<(?:\w+:)?(slicerStyles?|timelineStyles?|dxfs)[\s>]/.test(x) && filhosDe(filhosDe(x)[0]?.xml ?? "").length ? (autossuficiente(x, abre) ?? []) : []));
  const formatos = Object.fromEntries(els(inteiro("numFmts"), "numFmt").map((n) => [attr(n, "numFmtId") ?? "", attr(n, "formatCode") ?? ""]));
  return { ...(dxfs.length ? { dxfs } : {}), ...(proprios ? { estilosDeTabela: proprios } : {}), ...(extensoes.length ? { extensoesDeEstilo: extensoes } : {}), ...(Object.keys(formatos).length ? { formatos } : {}) };
}

/** Os filhos de `<controls>` ou `<oleObjects>`, com ou sem o `mc:AlternateContent` em volta, pelo número da forma. */
function porForma(xml: string, lista: "controls" | "oleObjects"): Map<string, string> {
  const m = new Map<string, string>();
  const i = xml.search(new RegExp(`<(?:\\w+:)?${lista}[\\s>]`));
  if (i < 0) return m;
  for (const f of filhosDe(xml.slice(i))) {
    const id = /\sshapeId="(\d+)"/.exec(f.xml)?.[1];
    if (id) m.set(id, f.xml);
  }
  return m;
}

const numeroDaForma = (vml: string): string | null => (/\so:spid="_x0000_s(\d+)"/.exec(aberturaDe(vml)) ?? /\sid="_x0000_s(\d+)"/.exec(aberturaDe(vml)))?.[1] ?? null;

/** O que a aba tem e o U2 não edita. `conhecido`: esta forma do VML já é um controle ou uma nota do U2? `comId`: guarda o número da aba. */
export function lerGuardadosDaAba(aba: Aba, idDaAba: number, parte: string, xml: string, ler: (p: string) => string | null, g: Guardador, conhecido: (forma: string) => boolean, comId: boolean): GuardadosDaAba | undefined {
  const saida: GuardadosDaAba = {};
  const raiz = aberturaDe(xml);
  const rels = g.rels(parte);
  const pronto = (x: string): string | null => {
    const y = autossuficiente(x, raiz);
    return y && g.marcar(y, parte);
  };

  const extensoes = filhosDe(extensoesDaAba(xml)).flatMap((f) => (/<(?:\w+:)?(slicerList|timelineRefs)[\s>]/.test(f.xml) ? (pronto(f.xml) ?? []) : []));
  if (extensoes.length) saida.extensoes = extensoes;

  // a dinâmica que o próprio U2 gravou é gerada de novo; a de fora volta como veio
  if (!aba.dinamica) {
    const dinamicas = rels.filter((r) => tipoCurto(r) === "pivotTable").flatMap((r): DinamicaGuardada[] => {
      const t = primeiro(ler(r.alvo) ?? "", "pivotTableDefinition");
      const local = intervaloDe(attr(primeiro(t?.miolo ?? "", "location"), "ref") ?? "");
      if (!t || !local) return [];
      const cache = g.rels(r.alvo).find((x) => tipoCurto(x) === "pivotCacheDefinition");
      const fonte = primeiro((cache && ler(cache.alvo)) || "", "worksheetSource");
      const [folha, ref, nome] = [attr(fonte, "sheet"), attr(fonte, "ref"), attr(fonte, "name")];
      return [{ ficha: g.ficha(parte, r), nome: attr(t, "name") ?? "", local, ...(attr(fonte, "id") ? {} : folha && ref && intervaloDe(ref) ? { fonte: `'${folha.replace(/'/g, "''")}'!${ref}` } : nome ? { tabela: nome } : {}) }];
    });
    if (dinamicas.length) saida.dinamicas = dinamicas;
  }
  if (saida.dinamicas || comId) saida.id = idDaAba;

  const soltas = rels.filter((r) => SOLTAS_DA_ABA.has(tipoCurto(r))).map((r) => g.ficha(parte, r));
  if (soltas.length) saida.soltas = soltas;
  const filhos = filhosDe(xml);
  const propriedades = filhos.find((f) => f.nome === "customProperties");
  const prop = propriedades && pronto(propriedades.xml);
  if (prop) saida.propriedades = prop;
  const erros = filhosDe(filhos.find((f) => f.nome === "ignoredErrors")?.xml ?? "").flatMap((f) => (f.nome === "ignoredError" ? (autossuficiente(f.xml, raiz) ?? []) : []));
  if (erros.length) saida.erros = erros;
  const relDe = (nome: string): Relacao | undefined => {
    const id = attr(primeiro(xml, nome), "id");
    return id ? rels.find((r) => r.id === id) : undefined;
  };
  const cabecalho = relDe("legacyDrawingHF");
  if (cabecalho && ler(cabecalho.alvo) !== null) saida.cabecalhoVml = g.ficha(parte, cabecalho);

  // objetos incorporados e controles que o U2 não conhece: a forma do VML e o elemento da aba andam juntos
  const legado = relDe("legacyDrawing");
  const vml = legado ? (ler(legado.alvo) ?? "") : "";
  if (vml) {
    const controles = porForma(xml, "controls");
    const incorporados = porForma(xml, "oleObjects");
    const tipos = new Map([...vml.matchAll(/<v:shapetype\s[^>]*?\bid="([^"]*)"[\s\S]*?<\/v:shapetype>/g)].map((m) => [m[1]!, m[0]]));
    const objetos = [...vml.matchAll(/<v:(shape|rect|oval|group)\s[\s\S]*?<\/v:\1>/g)].flatMap(([forma]): ObjetoGuardado[] => {
      if (conhecido(forma)) return [];
      const n = numeroDaForma(forma);
      const [controle, objeto] = [controles.get(n ?? ""), incorporados.get(n ?? "")];
      const elemento = controle ?? objeto;
      const pronta = elemento && pronto(elemento);
      const tipo = tipos.get(/\stype="#([^"]*)"/.exec(aberturaDe(forma))?.[1] ?? "");
      return [{ vml: g.marcar(forma, legado!.alvo), ...(tipo ? { tipo } : {}), ...(pronta ? { xml: pronta, especie: controle ? ("controle" as const) : ("objeto" as const) } : {}) }];
    });
    if (objetos.length) saida.objetos = objetos;
  }
  return Object.keys(saida).length ? saida : undefined;
}

/** O que a tabela tem e o U2 não edita: consulta ligada, colunas calculadas, estilos por parte e os números que outros citam. */
export function lerGuardadosDaTabela(xml: string, parte: string, g: Guardador): Tabela["guardada"] {
  const t = primeiro(xml, "table");
  if (!t) return undefined;
  const tira = (attrs: string, nomes: RegExp): string => attrs.replace(/\/$/, "").replace(/\s([\w:.-]+)="[^"]*"/g, (x, n: string) => (n.includes(":") || n === "xmlns" || nomes.test(n) ? "" : x)).trim();
  const consulta = g.rels(parte).find((r) => tipoCurto(r) === "queryTable");
  return {
    id: Number(attr(t, "id")) || 0,
    nome: attr(t, "displayName") ?? undefined,
    attrs: tira(t.attrs, /^(id|name|displayName|ref|headerRowCount|totalsRowCount|totalsRowShown|\w*CellStyle)$/),
    colunas: els(primeiro(t.miolo, "tableColumns")?.miolo ?? "", "tableColumn").map((c, i) => {
      const calculada = primeiro(c.miolo, "calculatedColumnFormula");
      const total = primeiro(c.miolo, "totalsRowFormula");
      return {
        nome: attr(c, "name") ?? "", id: Number(attr(c, "id")) || i + 1, attrs: tira(c.attrs, /^(id|name|totalsRowFunction|totalsRowLabel|\w*CellStyle)$/),
        // com endereços comuns, a fórmula teria de acompanhar as células: fica só a que usa os nomes da tabela
        ...(calculada && !temEndereco(calculada.miolo) ? { calculada: calculada.miolo } : {}),
        ...(total && !temEndereco(total.miolo) ? { total: total.miolo } : {}),
      };
    }),
    ...(consulta ? { consulta: g.ficha(parte, consulta) } : {}),
  };
}
const temEndereco = (f: string): boolean => /!|(?<![\w.])\$?[A-Z]{1,3}\$?\d+(?![\w.(])/i.test(f.replace(/\[[^\]]*\]/g, "").replace(/"[^"]*"/g, "")) || !f.trim();

/** A cópia de uma aba não leva o que é único na pasta (segmentações, dinâmicas e consultas ligadas à original). */
export function semVinculosUnicos(aba: Aba): void {
  for (const t of aba.tabelas ?? []) if (t.guardada) t.guardada = undefined;
  const p = aba.preservado;
  if (!p) return;
  const { objetos, erros, cabecalhoVml } = p.guardados ?? {};
  const resto: GuardadosDaAba = { ...(objetos ? { objetos } : {}), ...(erros ? { erros } : {}), ...(cabecalhoVml ? { cabecalhoVml } : {}) };
  const formas = p.formas?.filter((f) => !segmentacaoDaForma(f));
  aba.preservado = { ...p, guardados: Object.keys(resto).length ? resto : undefined, formas: formas?.length ? formas : undefined };
}

// ------------------------------------------------------------------ gravação

/** Pastas em que o U2 cria arquivos com os mesmos nomes: ali os guardados recebem números altos. */
const DISPUTADAS = /^(xl\/(media|charts|drawings|tables|pivotTables|pivotCache|comments|threadedComments|persons|theme|worksheets)\/|xl\/comments|customXml\/)/;
/** Partes que não podem ter dois donos: a segunda referência ganha uma cópia. */
const DE_UM_DONO = /^xl\/(charts|ctrlProps|embeddings|activeX|diagrams)\//;

export class Devolucao {
  readonly #g: Guardado | undefined;
  readonly #arquivos: Record<string, Uint8Array>;
  readonly #tipos: string[];
  readonly #nomes = new Map<string, string>();
  readonly #trocas = new Map<string, (xml: string) => string>();
  readonly #dono = new Set<string>();
  #n = 1000;
  #ids = 0;
  #usadas = new Set<string>();
  /** As dinâmicas de cada aba que voltam como vieram. */
  readonly #dinamicas = new Map<Aba, DinamicaGuardada[]>();
  readonly #tabelas = new Map<Tabela, number>();
  readonly #segmentacoes = new Set<string>();
  readonly #caches = new Set<string>();

  constructor(p: Planilha, arquivos: Record<string, Uint8Array>, tipos: string[]) {
    this.#g = p.guardado;
    this.#arquivos = arquivos;
    this.#tipos = tipos;
    this.#numerarTabelas(p);
    this.#escolherDinamicas(p);
    this.#escolherSegmentacoes(p);
  }

  #texto(ficha: string): string {
    const r = this.#g?.relacoes[ficha];
    const b = r && this.#g!.partes[r.alvo];
    return b ? strFromU8(b) : "";
  }

  tem(ficha: string): boolean {
    const r = this.#g?.relacoes[ficha];
    return !!r && (!!r.externa || !!r.crua || !!this.#g!.partes[r.alvo]);
  }

  /** Todas as fichas do trecho têm a parte delas? */
  serve(xml: string | undefined): boolean {
    return !!xml && [...xml.matchAll(FICHA)].every((m) => this.tem(m[1]!));
  }

  #copiar(caminho: string): string {
    const pronta = this.#nomes.get(caminho);
    if (pronta && !(DE_UM_DONO.test(caminho) && this.#dono.has(caminho))) {
      this.#dono.add(caminho);
      return pronta;
    }
    const m = /^(.*?)(\d*)(\.[^./]+)?$/.exec(caminho)!;
    const nome = !pronta && !DISPUTADAS.test(caminho) ? caminho : `${m[1]}${++this.#n}${m[3] ?? ""}`;
    this.#nomes.set(caminho, nome);
    this.#dono.add(caminho);
    const g = this.#g!;
    const troca = this.#trocas.get(caminho);
    this.#arquivos[nome] = troca ? strToU8(troca(strFromU8(g.partes[caminho]!))) : g.partes[caminho]!;
    this.#tipos.push(`<Override PartName="/${X(nome)}" ContentType="${X(g.tipos[caminho] ?? "application/octet-stream")}"/>`);
    const rels = lerRelacoes(g.partes[caminhoDasRels(caminho)] ? strFromU8(g.partes[caminhoDasRels(caminho)]!) : null, caminho).flatMap((r): Relacao[] => {
      if (r.externa || r.crua) return [r];
      return g.partes[r.alvo] ? [{ ...r, alvo: this.#copiar(r.alvo) }] : [];
    });
    if (rels.length) this.#arquivos[caminhoDasRels(nome)] = strToU8(xmlRelacoes(rels, nome));
    return nome;
  }

  /** Liga a parte `dona` à da ficha: devolve o `rId` e põe a relação em `rels`. */
  ligar(ficha: string, dona: string, rels: string[]): string | null {
    if (!this.tem(ficha)) return null;
    const r = this.#g!.relacoes[ficha]!;
    const id = `rIdG${++this.#ids}`;
    rels.push(xmlRelacao({ id, tipo: r.tipo, alvo: r.externa || r.crua ? r.alvo : this.#copiar(r.alvo), ...(r.externa ? { externa: true as const } : {}), ...(r.crua ? { crua: true as const } : {}) }, dona));
    return id;
  }

  /** O trecho com `rId` no lugar das fichas; null se falta alguma parte. */
  resolver(xml: string, dona: string, rels: string[]): string | null {
    if (!this.serve(xml)) return null;
    const ids = new Map<string, string>();
    return xml.replace(FICHA, (_, f: string) => {
      if (!ids.has(f)) ids.set(f, this.ligar(f, dona, rels)!);
      return `"${ids.get(f)!}"`;
    });
  }

  // ---- o que vale a pena devolver

  #numerarTabelas(p: Planilha): void {
    const todas = p.abas.flatMap((a) => a.tabelas ?? []);
    const usados = new Set<number>();
    for (const t of todas) {
      const id = t.guardada?.id;
      if (id && !usados.has(id)) {
        usados.add(id);
        this.#tabelas.set(t, id);
      }
    }
    let n = 1;
    for (const t of todas) {
      if (this.#tabelas.has(t)) continue;
      while (usados.has(n)) n++;
      usados.add(n);
      this.#tabelas.set(t, n);
    }
  }

  idDaTabela(t: Tabela): number {
    return this.#tabelas.get(t)!;
  }

  #escolherDinamicas(p: Planilha): void {
    const tabelas = new Set(p.abas.flatMap((a) => (a.tabelas ?? []).map((t) => t.nome.toLowerCase())));
    const nomes = new Set([...(p.nomes ?? []), ...p.abas.flatMap((a) => a.nomes ?? [])].map((n) => n.nome.toLowerCase()));
    for (const a of p.abas) {
      const ficam = (a.preservado?.guardados?.dinamicas ?? []).filter((d) => {
        if (!this.tem(d.ficha) || d.fonte?.includes("#REF!") || !this.#cacheDa(d)) return false;
        const { l1, c1, l2, c2 } = d.local;
        // apagada pela pessoa: não volta
        const vazia = [...a.celulas].every(([k, x]) => {
          if (x.valor === null && x.formula === undefined) return true;
          const [l, c] = k.split(",").map(Number) as [number, number];
          return l < l1 || l > l2 || c < c1 || c > c2;
        });
        return !vazia;
      });
      if (!ficam.length) continue;
      this.#dinamicas.set(a, ficam);
      for (const d of ficam) {
        const alvo = this.#g!.relacoes[d.ficha]!.alvo;
        this.#trocas.set(alvo, (x) => x.replace(/(<(?:\w+:)?location\s[^>]*?\bref=")[^"]*/, (_, a1: string) => a1 + refDe(d.local)));
        const cache = this.#cacheDa(d)!;
        const fonte = /^(?:'((?:[^']|'')*)'|([^'!]+))!(.+)$/.exec(d.fonte ?? "");
        const sumiu = d.tabela !== undefined && !tabelas.has(d.tabela.toLowerCase()) && !nomes.has(d.tabela.toLowerCase());
        // a tabela de origem mudou de nome: a que tinha aquele nome quando o arquivo abriu
        const nova = sumiu ? p.abas.flatMap((b) => b.tabelas ?? []).find((t) => t.guardada?.nome?.toLowerCase() === d.tabela!.toLowerCase())?.nome : undefined;
        this.#trocas.set(cache, (x) => {
          let y = x;
          if (fonte) y = y.replace(/<(?:\w+:)?worksheetSource\s[^>]*>/, (e) => comAtributos(e, { sheet: (fonte[1] ?? fonte[2]!).replace(/''/g, "'"), ref: fonte[3]!.replace(/\$/g, "") }));
          if (nova) y = y.replace(/<(?:\w+:)?worksheetSource\s[^>]*>/, (e) => comAtributos(e, { name: nova }));
          return d.atualizada ? comAtributos(y, { refreshOnLoad: 1 }) : y;
        });
      }
    }
  }

  #cacheDa(d: DinamicaGuardada): string | null {
    const alvo = this.#g!.relacoes[d.ficha]!.alvo;
    const rels = this.#g!.partes[caminhoDasRels(alvo)];
    const c = lerRelacoes(rels ? strFromU8(rels) : null, alvo).find((r) => tipoCurto(r) === "pivotCacheDefinition")?.alvo;
    return c && this.#g!.partes[c] && this.#g!.caches.some((x) => this.#g!.relacoes[x.ficha]?.alvo === c) ? c : null;
  }

  dinamicasDe(aba: Aba): DinamicaGuardada[] {
    return this.#dinamicas.get(aba) ?? [];
  }

  /** Segmentação só volta inteira: o desenho na aba, a definição dela e o que ela filtra (tabela ou dinâmica). */
  #escolherSegmentacoes(p: Planilha): void {
    const g = this.#g;
    if (!g) return;
    const desenhadas = new Set(p.abas.flatMap((a) => (a.preservado?.formas ?? []).flatMap((f) => segmentacaoDaForma(f) ?? [])));
    if (!desenhadas.size) return;
    const tabelas = new Map(p.abas.flatMap((a) => (a.tabelas ?? []).map((t) => [this.idDaTabela(t), { a, t }] as const)));
    const doCache = new Map<string, string>();
    for (const x of g.extensoes) {
      if (!/<(?:\w+:)?(slicerCaches|timelineCacheRefs)[\s>]/.test(x)) continue;
      for (const m of x.matchAll(FICHA)) {
        const xml = this.#texto(m[1]!);
        const abre = aberturaDe(xml);
        const nome = decodificar(/\sname="([^"]*)"/.exec(abre)?.[1] ?? "");
        const daTabela = primeiro(xml, "tableSlicerCache");
        const alvo = tabelas.get(Number(attr(daTabela, "tableId")));
        const dinamicas = els(primeiro(xml, "pivotTables")?.miolo ?? "", "pivotTable");
        const viva = (e: { attrs: string; miolo: string }): boolean => p.abas.some((a) => a.preservado?.guardados?.id === Number(attr(e, "tabId")) && this.dinamicasDe(a).some((d) => d.nome === attr(e, "name")));
        const serve = daTabela ? !!alvo && colunasGuardadas(alvo.a, alvo.t).some((c) => c.id === Number(attr(daTabela, "column"))) : dinamicas.length ? dinamicas.every(viva) : /<(?:\w+:)?olap[\s>]/.test(xml);
        if (!nome || !serve) continue;
        doCache.set(nome, m[1]!);
        // no arquivo novo as abas são numeradas na ordem
        this.#trocas.set(g.relacoes[m[1]!]!.alvo, (y) => y.replace(/<(?:\w+:)?pivotTable\s[^>]*>/g, (e) => comAtributos(e, { tabId: p.abas.findIndex((a) => a.preservado?.guardados?.id === Number(/\stabId="(\d+)"/.exec(e)?.[1])) + 1 })));
      }
    }
    for (const a of p.abas) {
      for (const x of a.preservado?.guardados?.extensoes ?? []) {
        for (const m of x.matchAll(FICHA)) {
          if (!this.tem(m[1]!)) continue;
          const dela = (e: string): boolean => {
            const n = /\sname="([^"]*)"/.exec(e)?.[1] ?? "";
            return desenhadas.has(n) && doCache.has(decodificar(/\s(?:cache)="([^"]*)"/.exec(e)?.[1] ?? ""));
          };
          const lista = filhosDe(this.#texto(m[1]!)).filter((f) => dela(aberturaDe(f.xml)));
          if (!lista.length) continue;
          this.#usadas.add(m[1]!);
          for (const f of lista) {
            this.#segmentacoes.add(/\sname="([^"]*)"/.exec(aberturaDe(f.xml))![1]!);
            this.#caches.add(doCache.get(decodificar(/\scache="([^"]*)"/.exec(aberturaDe(f.xml))![1]!))!);
          }
          this.#trocas.set(g.relacoes[m[1]!]!.alvo, (y) => filhosDe(y).reduce((z, f) => (dela(aberturaDe(f.xml)) || f.nome === "extLst" ? z : z.replace(f.xml, "")), y));
        }
      }
    }
  }

  /** Extensões da aba (as listas de segmentações), sem o que não volta. */
  extensoesDe(aba: Aba, dona: string, rels: string[]): string[] {
    return (aba.preservado?.guardados?.extensoes ?? []).flatMap((x) => {
      const limpa = x.replace(/<(?:\w+:)?(?:slicer|timelineRef)\s[^>]*?"(u2r\d+)"[^>]*?(?:\/>|><\/(?:\w+:)?(?:slicer|timelineRef)>)/g, (e, f: string) => (this.#usadas.has(f) ? e : ""));
      return /"u2r\d+"/.test(limpa) ? (this.resolver(limpa, dona, rels) ?? []) : [];
    });
  }

  /** As formas da aba prontas para o desenho dela. */
  formasDe(formas: string[], dona: string, rels: string[]): string[] {
    const usados = new Set<string>();
    return formas.flatMap((f) => {
      const nome = segmentacaoDaForma(f);
      if (nome && !this.#segmentacoes.has(nome)) return [];
      const chave = this.#g?.originais && /<(?:\w+:)?grpSp[\s>]/.test(f) ? assinatura(f) : "";
      const o = chave ? this.#g!.originais![chave] : undefined;
      if (o && !usados.has(chave) && this.serve(o.xml) && (!o.desenho || this.tem(o.desenho))) {
        usados.add(chave);
        if (o.dados && o.desenho) {
          const id = this.ligar(o.desenho, dona, rels)!;
          this.#trocas.set(o.dados, (x) => x.replace(/(<(?:\w+:)?dataModelExt\s[^>]*?\brelId=")[^"]*/, (_, a: string) => a + id));
        }
        return [noLugarDe(this.resolver(o.xml, dona, rels)!, f)];
      }
      // sem a parte: perde-se só o link; a figura que falta leva a forma junto
      const limpa = this.serve(f) ? f : f.replace(/<(\w+:)?(hlinkClick|hlinkHover)\s[^>]*?"u2r\d+"[^>]*?(\/>|>[\s\S]*?<\/(\w+:)?\2>)/g, "");
      return this.resolver(limpa, dona, rels) ?? [];
    });
  }

  /**
   * As formas VML dos objetos e controles guardados e os elementos deles na aba. `primeiro`: número da primeira forma;
   * `idAba`: cada aba tem a sua faixa de números.
   */
  objetosDe(aba: Aba, idAba: number, primeiroNumero: number, dona: string, rels: string[], donaVml: string, relsVml: string[]): { vml: string; tipos: string[]; controles: string; incorporados: string } {
    const tipos = new Set<string>();
    const listas = { controle: "", objeto: "" };
    let n = primeiroNumero;
    let vml = "";
    for (const o of aba.preservado?.guardados?.objetos ?? []) {
      if (!this.serve(o.vml) || (o.xml !== undefined && !this.serve(o.xml))) continue;
      const id = idAba * 1024 + n++;
      vml += this.resolver(o.vml, donaVml, relsVml)!.replace(/_x0000_s\d+/g, `_x0000_s${id}`);
      if (o.tipo) tipos.add(o.tipo);
      if (!o.xml) continue;
      for (const m of o.xml.matchAll(FICHA)) {
        const alvo = this.#g!.relacoes[m[1]!]!.alvo;
        if (/^xl\/ctrlProps\//.test(alvo)) this.#trocas.set(alvo, (x) => propriedadesDoControle(x, o.vml));
      }
      listas[o.especie ?? "objeto"] += this.resolver(o.xml, dona, rels)!.replace(/(\sshapeId=")\d+/g, (_, a: string) => a + id);
    }
    return {
      vml, tipos: [...tipos],
      incorporados: listas.objeto ? `<oleObjects>${listas.objeto}</oleObjects>` : "",
      controles: listas.controle ? `<mc:AlternateContent xmlns:mc="${NS_MC}"><mc:Choice xmlns:x14="${NS_X14}" Requires="x14"><controls>${listas.controle}</controls></mc:Choice></mc:AlternateContent>` : "",
    };
  }

  /** As abas e as folhas guardadas, na ordem do arquivo: o `<sheets>` e a posição de cada aba entre elas. */
  listaDeAbas(p: Planilha, abas: Aba[], rels: string[]): { xml: string; posicoes: number[] } {
    const folhas = (this.#g?.folhas ?? []).filter((f) => this.tem(f.ficha));
    const idDe = (a: Aba): number | undefined => a.preservado?.guardados?.id;
    const nomes = this.#g?.nomesDasAbas ?? {};
    const usados = new Set(abas.map((a) => a.nome.slice(0, 31).toLowerCase()));
    const itens: string[] = [];
    let n = abas.length;
    const por = (de: (f: (typeof folhas)[number]) => boolean): void => {
      for (const f of folhas.filter(de)) {
        let nome = f.nome;
        for (let k = 2; usados.has(nome.toLowerCase()); k++) nome = `${f.nome.slice(0, 26)} (${k})`;
        usados.add(nome.toLowerCase());
        this.#seguirNomes(this.#g!.relacoes[f.ficha]!.alvo, (id) => p.abas.find((a) => idDe(a) === id)?.nome ?? null, nomes);
        itens.push(`<sheet name="${X(nome)}" sheetId="${++n}"${f.estado ? ` state="${X(f.estado)}"` : ""} r:id="${this.ligar(f.ficha, "xl/workbook.xml", rels)}"/>`);
      }
    };
    por((f) => f.depoisDe === 0);
    const posicoes = abas.map((a, i) => {
      const posicao = itens.length;
      itens.push(`<sheet name="${X(a.nome.slice(0, 31))}" sheetId="${i + 1}"${a.oculta ? ` state="${a.oculta}"` : ""} r:id="rId${i + 1}"/>`);
      if (idDe(a) !== undefined) por((f) => f.depoisDe === idDe(a));
      return posicao;
    });
    por((f) => f.depoisDe !== 0 && !abas.some((a) => idDe(a) === f.depoisDe));
    return { xml: itens.join(""), posicoes };
  }

  /** Os gráficos de uma folha guardada citam as abas pelo nome: acompanham as que mudaram de nome ou saíram. */
  #seguirNomes(folha: string, atual: (id: number) => string | null, nomes: Record<number, string>): void {
    const mudadas = Object.entries(nomes).map(([id, de]) => [de, atual(Number(id))] as const).filter(([de, para]) => de !== para);
    const g = this.#g!;
    const vistos = new Set<string>();
    const visitar = (parte: string): void => {
      if (vistos.has(parte) || !g.partes[parte]) return;
      vistos.add(parte);
      if (mudadas.length && /^xl\/charts\/chart[^/]*\.xml$/.test(parte)) {
        this.#trocas.set(parte, (x) => x.replace(/(<(?:\w+:)?f(?:\s[^>]*)?>)([^<]*)(<\/)/g, (_, a: string, f: string, b: string) => a + X(mudadas.reduce((y, [de, para]) => renomearAbaNaFormula(y, de, para), decodificar(f))) + b));
      }
      const rels = g.partes[caminhoDasRels(parte)];
      for (const r of lerRelacoes(rels ? strFromU8(rels) : null, parte)) if (!r.externa && !r.crua) visitar(r.alvo);
    };
    visitar(folha);
  }

  /** O que vai no workbook.xml, já com as relações. */
  daPasta(rels: string[]): { vinculos: string; caches: string; extensoes: string } {
    const g = this.#g;
    if (!g) return { vinculos: "", caches: "", extensoes: "" };
    const dona = "xl/workbook.xml";
    const vinculos = g.vinculos.flatMap((f) => this.ligar(f, dona, rels) ?? []).map((id) => `<externalReference r:id="${id}"/>`).join("");
    for (const f of g.soltas) this.ligar(f, dona, rels);
    const usados = new Set([...this.#dinamicas.values()].flat().map((d) => this.#cacheDa(d)));
    const caches = g.caches.filter((c) => usados.has(g.relacoes[c.ficha]!.alvo)).map((c) => `<pivotCache cacheId="${c.id}" r:id="${this.ligar(c.ficha, dona, rels)}"/>`).join("");
    const extensoes = g.extensoes.flatMap((x) => {
      if (/<(?:\w+:)?dataModel[\s>]/.test(x)) return g.soltas.some((f) => tipoCurto(g.relacoes[f]!) === "powerPivotData") ? [x] : [];
      if (!/<(?:\w+:)?(slicerCaches|timelineCacheRefs)[\s>]/.test(x)) return this.#caches.size ? (this.resolver(x, dona, rels) ?? []) : [];
      const limpa = x.replace(/<(?:\w+:)?(?:slicerCache|timelineCacheRef)\s[^>]*?"(u2r\d+)"[^>]*?(?:\/>|><\/(?:\w+:)?(?:slicerCache|timelineCacheRef)>)/g, (e, f: string) => (this.#caches.has(f) ? e : ""));
      return /"u2r\d+"/.test(limpa) ? (this.resolver(limpa, dona, rels) ?? []) : [];
    });
    return { vinculos: vinculos && `<externalReferences>${vinculos}</externalReferences>`, caches, extensoes: extensoes.length ? `<extLst>${extensoes.join("")}</extLst>` : "" };
  }

  /** Autor, título, empresa e propriedades personalizadas. */
  daRaiz(rels: string[]): void {
    for (const f of this.#g?.raiz ?? []) {
      const r = this.#g!.relacoes[f]!;
      // a lista de abas do app.xml ficaria velha
      if (tipoCurto(r) === "extended-properties") this.#trocas.set(r.alvo, (x) => x.replace(/<(?:\w+:)?(HeadingPairs|TitlesOfParts)>[\s\S]*?<\/(?:\w+:)?\1>/g, ""));
      this.ligar(f, "", rels);
    }
  }

  /** Primeiro número de cache livre para as dinâmicas que o U2 gera. */
  get primeiroCache(): number {
    return 1 + Math.max(0, ...(this.#dinamicas.size ? this.#g!.caches.map((c) => c.id) : []));
  }

  /** Os formatos de número que as dinâmicas guardadas citam. */
  get formatos(): string[] {
    return this.#dinamicas.size ? Object.values(this.#g!.formatos ?? {}) : [];
  }

  /** Os formatos de número têm outros números no arquivo novo: acerta os citados nas dinâmicas. */
  acertarFormatos(novo: (codigo: string) => number): void {
    if (!this.#dinamicas.size) return;
    for (const [antes, depois] of this.#nomes) {
      if (!/^xl\/pivot(Tables|Cache)\/pivot(Table|CacheDefinition)[^/]*\.xml$/.test(antes)) continue;
      const x = strFromU8(this.#arquivos[depois]!);
      this.#arquivos[depois] = strToU8(x.replace(/(\snumFmtId=")(\d+)/g, (tudo, a: string, id: string) => (this.#g!.formatos?.[id] ? a + novo(this.#g!.formatos[id]!) : tudo)));
    }
  }
}

/** A âncora guardada, na posição em que o desenho está agora. */
function noLugarDe(original: string, atual: string): string {
  let x = original;
  for (const ponta of ["from", "to"]) {
    const re = new RegExp(`<((?:\\w+:)?)${ponta}>[\\s\\S]*?</(?:\\w+:)?${ponta}>`);
    const novo = re.exec(atual)?.[0];
    if (novo && re.test(x)) x = x.replace(re, () => novo.replace(/<(\/?)(?:\w+:)?(\w+)/g, "<$1xdr:$2"));
  }
  return x.includes(` xmlns:xdr="`) ? x : x.replace(/^<[\w:]+/, (a) => `${a} xmlns:xdr="${NS_XDR}"`);
}

/** As propriedades do controle repetem o que está no VML, que é o que acompanha as edições. */
function propriedadesDoControle(xml: string, vml: string): string {
  const campo = (n: string): string | undefined => {
    const e = primeiro(vml, n);
    return e ? decodificar(e.miolo).trim() : undefined;
  };
  const abre = aberturaDe(xml);
  const novos = Object.fromEntries([["fmlaLink", "FmlaLink"], ["fmlaRange", "FmlaRange"]].filter(([a]) => abre.includes(` ${a}=`)).map(([a, n]) => [a!, campo(n!) ?? null]));
  return comAtributos(xml, novos);
}

/** Os dados guardados de cada coluna da tabela, pelo nome; coluna que só mudou de nome continua a mesma. */
export function colunasGuardadas(aba: Aba, t: Tabela): Array<Partial<NonNullable<Tabela["guardada"]>["colunas"][number]> & { id: number }> {
  const antigas = t.guardada?.colunas ?? [];
  const n = t.intervalo.c2 - t.intervalo.c1 + 1;
  const nomes = Array.from({ length: n }, (_, i) => (t.cabecalho ? (aba.celulas.get(`${t.intervalo.l1},${t.intervalo.c1 + i}`)?.texto.trim() ?? "") : "").toLowerCase());
  const tem = new Set(nomes);
  let proximo = 1 + Math.max(0, ...antigas.map((c) => c.id));
  const usadas = new Set<number>();
  return nomes.map((nome, i) => {
    const mesma = antigas.length === n ? antigas[i] : undefined;
    const c = antigas.find((x) => x.nome.toLowerCase() === nome && !usadas.has(x.id)) ?? (mesma && !usadas.has(mesma.id) && (!t.cabecalho || !tem.has(mesma.nome.toLowerCase())) ? mesma : undefined);
    if (c) usadas.add(c.id);
    return c ?? { id: antigas.length ? proximo++ : i + 1 };
  });
}

/** A posição nova de uma forma do VML (`x:Anchor`: coluna, px, linha, px de cada canto). */
export function deslocarVml(vml: string, mover: (i: number, off: number, final: boolean) => [number, number] | null, eixo: "l" | "c"): string | null {
  const m = /(<x:Anchor>)([^<]*)(<\/x:Anchor>)/.exec(vml);
  const n = m?.[2]!.split(",").map(Number);
  if (!m || !n || n.length !== 8 || /<x:MoveWithCells\s*>\s*False/i.test(vml)) return vml;
  const k = eixo === "c" ? 0 : 2;
  const a = mover(n[k]!, n[k + 1]!, false);
  const b = mover(n[k + 4]!, n[k + 5]!, true);
  if (!a && !b) return null;
  [n[k], n[k + 1]] = a ?? [mover(n[k]!, 0, true)?.[0] ?? n[k]!, 0];
  [n[k + 4], n[k + 5]] = b ?? [n[k + 4]!, 0];
  return vml.replace(m[0], `${m[1]}${n.join(", ")}${m[3]}`);
}


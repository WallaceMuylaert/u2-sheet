import { attr, els } from "./xml";

/** Leitura e escrita das peças de um pacote .xlsx: elementos soltos, relações entre as partes e tipos de conteúdo. */

/** Ligação entre duas partes. `alvo` é o caminho no arquivo (interna) ou o endereço (externa). */
export interface Relacao {
  id: string;
  tipo: string;
  alvo: string;
  externa?: true;
  /** Destino que não é uma parte ("#Plan2!A1"): vai como está. */
  crua?: true;
}

const NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const X = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

/** Fim do tipo de uma relação: "worksheet", "drawing"... */
export const tipoCurto = (r: { tipo: string }): string => r.tipo.slice(r.tipo.lastIndexOf("/") + 1);

export interface Filho {
  /** Nome sem prefixo. */
  nome: string;
  xml: string;
}

const TAGS = /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<(\/?)([\w.:-]+)((?:[^>"']|"[^"]*"|'[^']*')*?)(\/?)>/g;

/** Filhos diretos do primeiro elemento de `xml` (serve também para elementos que se aninham). */
export function filhosDe(xml: string): Filho[] {
  const saida: Filho[] = [];
  let nivel = 0;
  let ini = 0;
  let nome = "";
  for (const m of xml.matchAll(TAGS)) {
    if (m[2] === undefined) continue;
    const local = m[2].slice(m[2].indexOf(":") + 1);
    if (m[1]) {
      nivel--;
      if (nivel === 1) saida.push({ nome, xml: xml.slice(ini, m.index + m[0].length) });
      if (nivel <= 0) break;
      continue;
    }
    if (nivel === 1) {
      ini = m.index;
      nome = local;
      if (m[4]) saida.push({ nome, xml: m[0] });
    }
    if (!m[4]) nivel++;
    else if (nivel === 0) break;
  }
  return saida;
}

/** Abertura do elemento raiz (com as declarações de namespace). */
export const aberturaDe = (xml: string): string => /<(?![?!])(?:[^>"']|"[^"]*"|'[^']*')*>/.exec(xml)?.[0] ?? "";


/** Troca, põe ou tira (null) atributos na abertura do elemento. Os valores novos vêm sem escapar. */
export function comAtributos(xml: string, novos: Record<string, string | number | null | undefined>): string {
  const a = aberturaDe(xml);
  let b = a;
  for (const [k, v] of Object.entries(novos)) {
    if (v === undefined) continue;
    const re = new RegExp(`\\s${k.replace(/[.-]/g, "\\$&")}\\s*=\\s*(?:"[^"]*"|'[^']*')`);
    const texto = v === null ? "" : ` ${k}="${X(String(v))}"`;
    b = re.test(b) ? b.replace(re, () => texto) : b.replace(/\s*(\/?>)$/, (_, fim: string) => texto + fim);
  }
  return a === b ? xml : xml.replace(a, () => b);
}

/** Resolve o alvo de uma relação a partir da parte que a contém ("" = raiz do arquivo). */
function resolver(parte: string, alvo: string): string {
  if (alvo.startsWith("/")) return alvo.slice(1);
  const pilha = parte.split("/").slice(0, -1);
  for (const x of alvo.split("/")) {
    if (x === "..") pilha.pop();
    else if (x !== "." && x !== "") pilha.push(x);
  }
  return pilha.join("/");
}

/** Caminho de `alvo` visto da pasta em que está `parte`. */
function relativo(parte: string, alvo: string): string {
  const de = parte.split("/").slice(0, -1);
  const para = alvo.split("/");
  let i = 0;
  while (i < de.length && i < para.length - 1 && de[i] === para[i]) i++;
  return "../".repeat(de.length - i) + para.slice(i).join("/");
}

export function caminhoDasRels(parte: string): string {
  const i = parte.lastIndexOf("/");
  return `${parte.slice(0, i + 1)}_rels/${parte.slice(i + 1)}.rels`;
}

export function lerRelacoes(xml: string | null, parte: string): Relacao[] {
  return els(xml ?? "", "Relationship").map((r) => {
    const externa = attr(r, "TargetMode") === "External";
    const alvo = attr(r, "Target") ?? "";
    const crua = !externa && alvo.startsWith("#");
    return { id: attr(r, "Id") ?? "", tipo: semNamespacesEstritos(attr(r, "Type") ?? ""), alvo: externa || crua ? alvo : resolver(parte, alvo.replace(/#.*$/, "")), ...(externa ? { externa: true as const } : {}), ...(crua ? { crua: true as const } : {}) };
  });
}

export const xmlRelacao = (r: Relacao, parte: string): string => `<Relationship Id="${X(r.id)}" Type="${X(r.tipo)}" Target="${X(r.externa || r.crua ? r.alvo : relativo(parte, r.alvo))}"${r.externa ? ' TargetMode="External"' : ""}/>`;

export function xmlRelacoes(rels: Relacao[], parte: string): string {
  const itens = rels.map((r) => xmlRelacao(r, parte));
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS_REL}">${itens.join("")}</Relationships>`;
}

const extensaoDe = (caminho: string): string => /\.([^./]+)$/.exec(caminho)?.[1]?.toLowerCase() ?? "";

/** Tipo de conteúdo de cada parte, a partir do `[Content_Types].xml`. */
export function lerTipos(xml: string | null, partes: string[]): Record<string, string> {
  const padrao = new Map(els(xml ?? "", "Default").map((d) => [(attr(d, "Extension") ?? "").toLowerCase(), attr(d, "ContentType") ?? ""] as const));
  const proprio = new Map(els(xml ?? "", "Override").map((d) => [(attr(d, "PartName") ?? "").replace(/^\//, "").toLowerCase(), attr(d, "ContentType") ?? ""] as const));
  const saida: Record<string, string> = {};
  for (const p of partes) {
    const t = proprio.get(p.toLowerCase()) ?? padrao.get(extensaoDe(p));
    if (t) saida[p] = t;
  }
  return saida;
}

/** O formato "estrito" do .xlsx só muda os endereços dos namespaces: vira o comum, que é o que o U2 grava. */
export function semNamespacesEstritos(xml: string): string {
  if (!xml.includes("http://purl.oclc.org/ooxml/")) return xml;
  return xml
    .replace(/http:\/\/purl\.oclc\.org\/ooxml\/officeDocument\/relationships\/extendedProperties/g, `http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties`)
    .replace(/http:\/\/purl\.oclc\.org\/ooxml\/officeDocument\/relationships\/customProperties/g, `http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties`)
    .replace(/http:\/\/purl\.oclc\.org\/ooxml\/officeDocument\/extendedProperties/g, "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties")
    .replace(/http:\/\/purl\.oclc\.org\/ooxml\/officeDocument\/customProperties/g, "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties")
    .replace(/http:\/\/purl\.oclc\.org\/ooxml\/(officeDocument|spreadsheetml|drawingml|schemaLibrary)\//g, "http://schemas.openxmlformats.org/$1/2006/");
}

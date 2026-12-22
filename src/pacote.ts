import { strFromU8, strToU8 } from "fflate";
import { attr, els } from "./xml";

/**
 * As partes do .xlsx aberto que o U2 não edita (macros, tabelas dinâmicas, segmentações, vínculos, propriedades...),
 * guardadas como vieram para voltar ao arquivo na gravação. O pacote nunca é alterado no lugar: quem precisa mudar
 * uma parte faz outro (`comPartes`), e o desfazer só guarda a referência.
 */

/** Ligação entre duas partes. `alvo` é o caminho no arquivo (interna) ou o endereço (externa). */
export interface Relacao {
  id: string;
  tipo: string;
  alvo: string;
  externa?: true;
}

/** Folha que não é de células (só um gráfico, diálogo ou macro antiga): fica no lugar dela, como veio. */
export interface FolhaGuardada {
  nome: string;
  id: number;
  estado?: string | undefined;
  tipo: string;
  caminho: string;
  /** Aba que vinha logo antes (`sheetId`); 0 = era a primeira. */
  depoisDe: number;
}

export interface Pacote {
  partes: Record<string, Uint8Array>;
  /** Tipo de conteúdo de cada parte. */
  tipos: Record<string, string>;
  /** Tipo da pasta de trabalho (diz se o arquivo aceita macros). */
  tipoDaPasta?: string | undefined;
  /** Filhos do `<workbook>` que não são regravados pelo U2, por nome. */
  pasta: Record<string, string>;
  relacoesDaPasta: Relacao[];
  relacoesDaRaiz: Relacao[];
  folhas: FolhaGuardada[];
  /** Quantos estilos (`cellXfs`) e formatos condicionais (`dxfs`) o arquivo tinha. */
  estilos: number;
  dxfs: number;
}

export const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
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

/** O que está dentro do elemento (sem a abertura e o fechamento dele). */
export function dentroDe(xml: string): string {
  const a = aberturaDe(xml);
  if (!a || a.endsWith("/>")) return "";
  return xml.slice(xml.indexOf(a) + a.length, xml.lastIndexOf("</"));
}

/** Atributos de uma abertura, na ordem, com o valor como está no arquivo (sem decodificar). */
export function atributosDe(abertura: string): Map<string, string> {
  const m = new Map<string, string>();
  for (const x of abertura.replace(/^<[\w.:-]+/, "").matchAll(/([\w.:-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) m.set(x[1]!, x[2] ?? x[3]!.replace(/"/g, "&quot;"));
  return m;
}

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
    return { id: attr(r, "Id") ?? "", tipo: attr(r, "Type") ?? "", alvo: externa ? alvo : resolver(parte, alvo.replace(/#.*$/, "")), ...(externa ? { externa: true as const } : {}) };
  });
}

export function xmlRelacoes(rels: Relacao[], parte: string): string {
  const itens = rels.map((r) => `<Relationship Id="${X(r.id)}" Type="${X(r.tipo)}" Target="${X(r.externa ? r.alvo : relativo(parte, r.alvo))}"${r.externa ? ' TargetMode="External"' : ""}/>`);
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

/** O mesmo pacote com algumas partes trocadas. */
export const comPartes = (pacote: Pacote, novas: Record<string, string>): Pacote => ({ ...pacote, partes: { ...pacote.partes, ...Object.fromEntries(Object.entries(novas).map(([k, v]) => [k, strToU8(v)])) } });

export const textoDaParte = (pacote: Pacote | undefined, caminho: string | undefined): string | null => {
  const b = caminho ? pacote?.partes[caminho] : undefined;
  return b ? strFromU8(b) : null;
};

/** O formato "estrito" do .xlsx só muda os endereços dos namespaces: vira o comum, que é o que o U2 grava. */
export function semNamespacesEstritos(xml: string): string {
  if (!xml.includes("http://purl.oclc.org/ooxml/")) return xml;
  return xml
    .replace(/http:\/\/purl\.oclc\.org\/ooxml\/officeDocument\/relationships\/extendedProperties/g, `${REL}/extended-properties`)
    .replace(/http:\/\/purl\.oclc\.org\/ooxml\/officeDocument\/relationships\/customProperties/g, `${REL}/custom-properties`)
    .replace(/http:\/\/purl\.oclc\.org\/ooxml\/officeDocument\/extendedProperties/g, "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties")
    .replace(/http:\/\/purl\.oclc\.org\/ooxml\/officeDocument\/customProperties/g, "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties")
    .replace(/http:\/\/purl\.oclc\.org\/ooxml\/(officeDocument|spreadsheetml|drawingml|schemaLibrary)\//g, "http://schemas.openxmlformats.org/$1/2006/");
}

const PRIMEIRO_TIPO: Record<string, string> = { rels: "application/vnd.openxmlformats-package.relationships+xml", xml: "application/xml" };

/** Junta as partes do arquivo que está sendo gravado: as novas, geradas pelo U2, e as guardadas, com tudo de que elas dependem. */
export class Montagem {
  readonly arquivos: Record<string, Uint8Array> = {};
  readonly #tipos = new Map<string, string>();
  readonly #pacote: Pacote | undefined;
  readonly #ocupados: Set<string>;

  constructor(pacote: Pacote | undefined) {
    this.#pacote = pacote;
    this.#ocupados = new Set(Object.keys(pacote?.partes ?? {}).map((x) => x.toLowerCase()));
  }

  tem(caminho: string): boolean {
    return this.arquivos[caminho] !== undefined;
  }

  por(caminho: string, dados: string | Uint8Array, tipo: string): void {
    this.arquivos[caminho] = typeof dados === "string" ? strToU8(dados) : dados;
    this.#ocupados.add(caminho.toLowerCase());
    this.#tipos.set(caminho, tipo);
  }

  porRelacoes(parte: string, rels: Relacao[]): void {
    if (rels.length) this.arquivos[caminhoDasRels(parte)] = strToU8(xmlRelacoes(rels, parte));
  }

  /** Primeiro nome livre: nem gravado agora, nem de uma parte guardada do arquivo aberto. */
  nomeNovo(prefixo: string, extensao: string): string {
    for (let n = 1; ; n++) {
      const nome = `${prefixo}${n}.${extensao}`;
      if (!this.#ocupados.has(nome.toLowerCase())) return nome;
    }
  }

  /** Copia uma parte guardada (com outro conteúdo, se vier `dados`) e tudo a que ela está ligada. */
  copiar(caminho: string, dados?: string): boolean {
    if (this.tem(caminho)) return true;
    const guardada = this.#pacote?.partes[caminho];
    if (!guardada) return false;
    this.por(caminho, dados ?? guardada, this.#pacote!.tipos[caminho] ?? "application/octet-stream");
    const rels = lerRelacoes(textoDaParte(this.#pacote, caminhoDasRels(caminho)), caminho);
    if (rels.length) {
      for (const r of rels) if (!r.externa) this.copiar(r.alvo);
      this.arquivos[caminhoDasRels(caminho)] = this.#pacote!.partes[caminhoDasRels(caminho)]!;
    }
    return true;
  }

  copiarAlvos(rels: Relacao[]): void {
    for (const r of rels) if (!r.externa) this.copiar(r.alvo);
  }

  /** `[Content_Types].xml`: um tipo padrão por extensão e os demais por parte. */
  xmlTipos(): string {
    const padrao = new Map(Object.entries(PRIMEIRO_TIPO));
    const proprios: string[] = [];
    for (const [caminho, tipo] of [...this.#tipos].sort((a, b) => (a[0] < b[0] ? -1 : 1))) {
      const ext = extensaoDe(caminho);
      if (ext && !padrao.has(ext)) padrao.set(ext, tipo);
      if (!ext || padrao.get(ext) !== tipo) proprios.push(`<Override PartName="/${X(caminho)}" ContentType="${X(tipo)}"/>`);
    }
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${[...padrao].map(([e, t]) => `<Default Extension="${X(e)}" ContentType="${X(t)}"/>`).join("")}${proprios.join("")}</Types>`;
  }
}

/** Numeração dos `rId`: os do arquivo ficam como eram e os novos continuam depois do maior. */
export class Ids {
  readonly lista: Relacao[] = [];
  #proximo: number;

  constructor(guardadas: Relacao[] = [], todas: Relacao[] = guardadas) {
    this.lista.push(...guardadas);
    this.#proximo = 1 + Math.max(0, ...todas.map((r) => Number(/^rId(\d+)$/i.exec(r.id)?.[1] ?? 0)));
  }

  manter(r: Relacao): void {
    if (!this.lista.some((x) => x.id === r.id)) this.lista.push(r);
  }

  nova(tipo: string, alvo: string, externa = false): string {
    const id = `rId${this.#proximo++}`;
    this.lista.push({ id, tipo: tipo.includes(":") ? tipo : `${REL}/${tipo}`, alvo, ...(externa ? { externa: true as const } : {}) });
    return id;
  }
}

const TIPO_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
const TIPO_XLSM = "application/vnd.ms-excel.sheet.macroEnabled.main+xml";

/** O arquivo tem (ou aceita) macros: só abre no Excel com a extensão .xlsm. */
export const comMacros = (p: Pacote | undefined): boolean => !!p && (/macroEnabled/i.test(p.tipoDaPasta ?? "") || p.relacoesDaPasta.some((r) => tipoCurto(r) === "vbaProject"));

export const tipoDaPasta = (p: Pacote | undefined): string => (comMacros(p) ? TIPO_XLSM : TIPO_XLSX);

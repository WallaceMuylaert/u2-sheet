import { girarSha512 } from "./sha512";
import type { Aba, Planilha } from "./model";
import { attr, primeiro, type El } from "./xml";
import { lerReferencia } from "./xlsx";

/**
 * Proteção da aba (Revisão → Proteger planilha no Excel). O XML `<sheetProtection>` fica em `Aba.preservado.protecao`;
 * aqui ele é lido para impedir a edição de células bloqueadas e para conferir a senha ao desproteger.
 */

/** O que a pessoa pode fazer com a aba protegida. No arquivo, "0" num destes atributos quer dizer "permitido". */
export type Permissao = "formatCells" | "formatColumns" | "formatRows" | "insertColumns" | "insertRows" | "insertHyperlinks" | "deleteColumns" | "deleteRows" | "sort" | "autoFilter" | "pivotTables" | "objects";

const BLOQUEADAS_POR_PADRAO: Permissao[] = ["formatCells", "formatColumns", "formatRows", "insertColumns", "insertRows", "insertHyperlinks", "deleteColumns", "deleteRows", "sort", "autoFilter", "pivotTables"];

export interface Protecao {
  permite: Set<Permissao>;
  temSenha: boolean;
}

/** null se a aba não está protegida. */
export function protecaoDa(aba: Aba | null | undefined): Protecao | null {
  const xml = aba?.preservado?.protecao;
  if (!xml) return null;
  const e = primeiro(xml, "sheetProtection");
  const ligado = (v: string | null): boolean => v === "1" || v === "true";
  if (!e || !ligado(attr(e, "sheet"))) return null;
  const permite = new Set<Permissao>();
  for (const p of BLOQUEADAS_POR_PADRAO) {
    const v = attr(e, p);
    if (v === "0" || v === "false") permite.add(p);
  }
  // objetos: o padrão é liberado
  const obj = attr(e, "objects");
  if (!ligado(obj)) permite.add("objects");
  return { permite, temSenha: !!(attr(e, "password") || attr(e, "hashValue")) };
}

/** A célula está bloqueada? (o padrão do Excel é bloqueada; só `Estilo.bloqueada === false` libera) */
export function celulaBloqueada(p: Planilha, aba: Aba, l: number, c: number): boolean {
  const cel = aba.celulas.get(`${l},${c}`);
  // célula que não existe herda o formato da linha inteira e, sem ele, o da coluna inteira (como no Excel)
  const daLinha = aba.preservado?.estiloLinhas?.get(l);
  const daColuna = aba.preservado?.estiloColunas?.find((f) => c >= f.de && c <= f.ate)?.estilo;
  const estilo = p.estilos[cel ? cel.estilo : (daLinha ?? daColuna ?? 0)];
  return estilo?.bloqueada !== false;
}

// ------------------------------------------------------------------ senha

const utf16le = (s: string): Uint8Array => {
  const b = new Uint8Array(s.length * 2);
  for (let i = 0; i < s.length; i++) {
    b[2 * i] = s.charCodeAt(i) & 0xff;
    b[2 * i + 1] = s.charCodeAt(i) >> 8;
  }
  return b;
};
const base64 = (b: Uint8Array): string => btoa(String.fromCharCode(...b));
const deBase64 = (t: string): Uint8Array => Uint8Array.from(atob(t), (ch) => ch.charCodeAt(0));
const juntar = (a: Uint8Array, b: Uint8Array): Uint8Array => {
  const r = new Uint8Array(a.length + b.length);
  r.set(a);
  r.set(b, a.length);
  return r;
};

/** Senha antiga do Excel (atributo `password`): 16 bits, em hexadecimal. */
export function hashAntigo(senha: string): string {
  let h = 0;
  for (let i = senha.length - 1; i >= 0; i--) {
    h = ((h >> 14) & 1) | ((h << 1) & 0x7fff);
    h ^= senha.charCodeAt(i) & 0xff;
  }
  h = ((h >> 14) & 1) | ((h << 1) & 0x7fff);
  h ^= senha.length;
  h ^= 0xce4b;
  return h.toString(16).toUpperCase().padStart(4, "0");
}

const NOMES_HASH: Record<string, string> = { "SHA-512": "SHA-512", "SHA-384": "SHA-384", "SHA-256": "SHA-256", "SHA-1": "SHA-1" };

/** Hash moderno (ECMA-376): H(sal + senha), depois `giros` vezes H(hash + contador). */
async function hashModerno(algoritmo: string, sal: Uint8Array, senha: string, giros: number): Promise<Uint8Array> {
  const nome = NOMES_HASH[algoritmo.toUpperCase()];
  if (!nome) throw new Error(`algoritmo ${algoritmo}`);
  let h = new Uint8Array(await crypto.subtle.digest(nome, juntar(sal, utf16le(senha)) as Uint8Array<ArrayBuffer>));
  if (nome === "SHA-512") return girarSha512(h, giros, false);
  const contador = new Uint8Array(4);
  for (let i = 0; i < giros; i++) {
    new DataView(contador.buffer).setUint32(0, i, true);
    h = new Uint8Array(await crypto.subtle.digest(nome, juntar(h, contador) as Uint8Array<ArrayBuffer>));
  }
  return h;
}

/** Confere a senha contra os atributos de um elemento de proteção. `pre`: prefixo dos nomes ("workbook" na pasta). */
async function confere(e: El | undefined, senha: string, pre = ""): Promise<boolean> {
  if (!e) return true;
  const at = (n: string): string | null => attr(e, pre ? pre + n[0]!.toUpperCase() + n.slice(1) : n);
  const antiga = at("password");
  if (antiga) return antiga.toUpperCase() === hashAntigo(senha);
  const valor = at("hashValue");
  if (!valor) return true;
  try {
    const h = await hashModerno(at("algorithmName") ?? "SHA-512", deBase64(at("saltValue") ?? ""), senha, Number(at("spinCount") ?? 100000));
    return base64(h) === valor;
  } catch {
    return false;
  }
}

/** Os atributos de uma senha nova, no formato que o Excel de hoje grava. */
async function atributosDaSenha(senha: string, pre = ""): Promise<string> {
  const sal = crypto.getRandomValues(new Uint8Array(16));
  const giros = 100000;
  const h = await hashModerno("SHA-512", sal, senha, giros);
  const n = (x: string): string => (pre ? pre + x[0]!.toUpperCase() + x.slice(1) : x);
  return `${n("algorithmName")}="SHA-512" ${n("hashValue")}="${base64(h)}" ${n("saltValue")}="${base64(sal)}" ${n("spinCount")}="${giros}"`;
}

/** A senha abre a proteção? Sem senha no arquivo, qualquer uma (inclusive vazia) abre. */
export const senhaConfere = (aba: Aba, senha: string): Promise<boolean> => confere(primeiro(aba.preservado?.protecao ?? "", "sheetProtection"), senha);

/** `<sheetProtection>` para proteger a aba agora (com senha, no formato que o Excel de hoje grava). */
export async function xmlProtecao(senha: string, permite: Iterable<Permissao> = []): Promise<string> {
  const livres = new Set(permite);
  const at: string[] = [];
  if (senha) at.push(await atributosDaSenha(senha));
  at.push('sheet="1" objects="1" scenarios="1"');
  for (const p of livres) if (p !== "objects") at.push(`${p}="0"`);
  return `<sheetProtection ${at.join(" ")}/>`;
}

// ------------------------------------------------------------------ estrutura da pasta (Revisão → Proteger pasta de trabalho)

const daPasta = (p: Planilha | null | undefined): El | undefined => primeiro(p?.protecao ?? "", "workbookProtection");

/** null se a estrutura (criar, renomear, mover, ocultar e excluir abas) está livre. */
export function estruturaProtegida(p: Planilha | null | undefined): { temSenha: boolean } | null {
  const e = daPasta(p);
  if (!["1", "true"].includes(attr(e, "lockStructure") ?? "")) return null;
  return { temSenha: !!(attr(e, "workbookPassword") || attr(e, "workbookHashValue")) };
}

export const senhaDaPastaConfere = (p: Planilha, senha: string): Promise<boolean> => confere(daPasta(p), senha, "workbook");

export const xmlProtecaoDaPasta = async (senha: string): Promise<string> => `<workbookProtection ${senha ? `${await atributosDaSenha(senha, "workbook")} ` : ""}lockStructure="1"/>`;

// ------------------------------------------------------------------ intervalos editáveis (Revisão → Permitir edição de intervalos)

export interface IntervaloEditavel {
  nome: string;
  sqref: string;
  temSenha: boolean;
  xml: string;
}

export const intervalosEditaveis = (aba: Aba): IntervaloEditavel[] =>
  (aba.preservado?.intervalosEditaveis ?? []).map((xml) => {
    const e = primeiro(xml, "protectedRange");
    return { nome: attr(e, "name") ?? "", sqref: attr(e, "sqref") ?? "", temSenha: !!(attr(e, "password") || attr(e, "hashValue")), xml };
  });

export const senhaDoIntervaloConfere = (i: IntervaloEditavel, senha: string): Promise<boolean> => confere(primeiro(i.xml, "protectedRange"), senha);

export async function xmlIntervaloEditavel(nome: string, sqref: string, senha: string): Promise<string> {
  const X = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  return `<protectedRange ${senha ? `${await atributosDaSenha(senha)} ` : ""}sqref="${X(sqref)}" name="${X(nome)}"/>`;
}

/** Os intervalos editáveis que contêm a célula. */
export const intervalosDaCelula = (lista: IntervaloEditavel[], l: number, c: number): IntervaloEditavel[] =>
  lista.filter((i) => i.sqref.split(/\s+/).some((ref) => {
    const [a, b = a] = ref.split(":") as [string, string?];
    const x = lerReferencia(a);
    const y = lerReferencia(b);
    return l >= x.l && l <= y.l && c >= x.c && c <= y.c;
  }));

// ------------------------------------------------------------------ senha para modificar (Salvar como → Ferramentas → Opções gerais)

const deModificar = (p: Planilha): El | undefined => primeiro(p.compartilhamento ?? "", "fileSharing");

/** O arquivo pede senha para modificar, ou só recomenda abrir para ler? null: nenhum dos dois. */
export function restricaoDeModificar(p: Planilha): { temSenha: boolean; quem: string } | null {
  const e = deModificar(p);
  const temSenha = !!(attr(e, "reservationPassword") || attr(e, "hashValue"));
  return temSenha || ["1", "true"].includes(attr(e, "readOnlyRecommended") ?? "") ? { temSenha, quem: attr(e, "userName") ?? "" } : null;
}

export async function senhaDeModificarConfere(p: Planilha, senha: string): Promise<boolean> {
  const e = deModificar(p);
  const antiga = attr(e, "reservationPassword");
  return antiga ? antiga.toUpperCase() === hashAntigo(senha) : confere(e, senha);
}

export async function xmlSenhaDeModificar(senha: string, quem: string): Promise<string> {
  const X = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  return `<fileSharing${quem ? ` userName="${X(quem)}"` : ""} ${await atributosDaSenha(senha)}/>`;
}

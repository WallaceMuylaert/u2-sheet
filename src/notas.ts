import { chave, type Comentario, type Link } from "./model";
import { attr, decodificar, els, primeiro, textoT } from "./xml";

/** Notas (comments + desenho VML que o Excel exige para mostrá-las) e hiperlinks do .xlsx. */

const escaparXml = (t: string): string => t.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const col = (c: number): string => {
  let s = "";
  for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
};
const ref = (k: string): string => {
  const [l, c] = k.split(",").map(Number) as [number, number];
  return `${col(c)}${l + 1}`;
};

// ------------------------------------------------------------------ comentários em conversa (Excel 365)

const NS_TC = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";

/** Pessoas (xl/persons/person.xml): id -> nome. */
export function lerPessoas(xml: string): Map<string, string> {
  return new Map(els(xml, "person").map((p) => [attr(p, "id") ?? "", decodificar(attr(p, "displayName") ?? "")] as const));
}

/** Lê xl/threadedComments/threadedCommentN.xml: uma conversa por célula, com as respostas em ordem. */
export function lerConversas(xml: string, pessoas: Map<string, string>, lerRef: (r: string) => { l: number; c: number }): Map<string, Comentario> {
  const m = new Map<string, Comentario>();
  const porId = new Map<string, Comentario>();
  const itens = els(xml, "threadedComment").map((e) => ({
    ref: attr(e, "ref") ?? "",
    id: attr(e, "id") ?? "",
    pai: attr(e, "parentId"),
    autor: pessoas.get(attr(e, "personId") ?? "") ?? "",
    data: attr(e, "dT") ?? undefined,
    feito: attr(e, "done") === "1",
    texto: decodificar(primeiro(e.miolo ?? "", "text")?.miolo ?? ""),
  }));
  for (const t of itens) {
    if (t.pai || !t.ref) continue;
    const { l, c } = lerRef(t.ref.split(":")[0]!);
    const x: Comentario = { autor: t.autor, texto: t.texto, conversa: true, respostas: [], ...(t.data ? { data: t.data } : {}), ...(t.feito ? { resolvido: true } : {}) };
    m.set(chave(l, c), x);
    porId.set(t.id, x);
  }
  for (const t of itens) if (t.pai) porId.get(t.pai)?.respostas!.push({ autor: t.autor, texto: t.texto, ...(t.data ? { data: t.data } : {}) });
  return m;
}

let contadorGuid = 0;
/** GUID no formato do Excel ({8-4-4-4-12}, maiúsculas). */
export function novoGuid(): string {
  const h = (n: number): string => Array.from({ length: n }, () => Math.floor(Math.random() * 16).toString(16)).join("");
  contadorGuid++;
  return `{${h(8)}-${h(4)}-4${h(3)}-${"89AB"[contadorGuid % 4]}${h(3)}-${h(12)}}`.toUpperCase();
}

/** Texto da versão antiga que o Excel grava junto (Excel 2016 e anteriores, e outros programas, leem esta). */
export function textoLegado(x: Comentario): string {
  const resp = (x.respostas ?? []).map((r) => `\nReply:\n    ${r.texto}`).join("");
  return `[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924\n\nComment:\n    ${x.texto}${resp}`;
}

/** XML das conversas de uma aba e o id (GUID) de cada uma, para a versão antiga apontar ("tc={id}"). */
export function xmlConversas(m: Map<string, Comentario>, idPessoa: (nome: string) => string): { xml: string; ids: Map<string, string> } {
  const ids = new Map<string, string>();
  const itens: string[] = [];
  const data = (d?: string): string => (d ?? new Date().toISOString()).replace(/Z$/, "").replace(/(\.\d{2})\d*$/, "$1");
  for (const [k, x] of m) {
    if (!x.conversa) continue;
    const id = novoGuid();
    ids.set(k, id);
    itens.push(`<threadedComment ref="${ref(k)}" dT="${data(x.data)}" personId="${idPessoa(x.autor)}" id="${id}"${x.resolvido ? ' done="1"' : ""}><text>${escaparXml(x.texto)}</text></threadedComment>`);
    for (const r of x.respostas ?? []) itens.push(`<threadedComment ref="${ref(k)}" dT="${data(r.data)}" personId="${idPessoa(r.autor)}" id="${novoGuid()}" parentId="${id}"><text>${escaparXml(r.texto)}</text></threadedComment>`);
  }
  return { xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><ThreadedComments xmlns="${NS_TC}" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${itens.join("")}</ThreadedComments>`, ids };
}

export function xmlPessoas(pessoas: Map<string, string>): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><personList xmlns="${NS_TC}" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${[...pessoas].map(([nome, id]) => `<person displayName="${escaparXml(nome || "Autor")}" id="${id}" userId="${escaparXml(nome || "Autor")}" providerId="None"/>`).join("")}</personList>`;
}

/** Lê xl/commentsN.xml. `lerRef` converte "B3" em {l, c}. */
export function lerComentarios(xml: string, lerRef: (r: string) => { l: number; c: number }): Map<string, Comentario> {
  const autores = els(primeiro(xml, "authors")?.miolo ?? "", "author").map((a) => decodificar(a.miolo));
  const m = new Map<string, Comentario>();
  for (const e of els(primeiro(xml, "commentList")?.miolo ?? "", "comment")) {
    const r = attr(e, "ref");
    if (!r) continue;
    const autor = autores[Number(attr(e, "authorId") ?? 0)] ?? "";
    let texto = textoT(primeiro(e.miolo, "text")?.miolo ?? "");
    // comentário "moderno" (em conversa): o Excel grava uma versão antiga com um aviso antes do texto
    const conversa = /^\[Threaded comment\][\s\S]*?\n(?:Comment|Comentário):\s*\n\s*([\s\S]*)$/.exec(texto);
    if (conversa) texto = conversa[1]!.replace(/\n\s*(?:Reply|Resposta):\s*\n\s*/g, "\n— ").trim();
    // a nota clássica começa com "Autor:" em negrito
    else if (autor && texto.startsWith(`${autor}:`)) texto = texto.slice(autor.length + 1).replace(/^\s*\n/, "");
    const { l, c } = lerRef(r.split(":")[0]!);
    m.set(chave(l, c), { autor, texto });
  }
  return m;
}

export function xmlComentarios(m: Map<string, Comentario>, conversas: Map<string, string> = new Map()): string {
  const autorDe = (k: string, x: Comentario): string => (conversas.has(k) ? `tc=${conversas.get(k)}` : x.autor);
  const autores = [...new Set([...m].map(([k, x]) => autorDe(k, x)))];
  const itens = [...m].map(([k, x]) => {
    if (conversas.has(k)) return `<comment ref="${ref(k)}" authorId="${autores.indexOf(autorDe(k, x))}" shapeId="0"><text><t xml:space="preserve">${escaparXml(textoLegado(x))}</t></text></comment>`;
    const nome = x.autor ? `<r><rPr><b/><sz val="9"/><rFont val="Tahoma"/></rPr><t xml:space="preserve">${escaparXml(x.autor)}:\n</t></r>` : "";
    return `<comment ref="${ref(k)}" authorId="${autores.indexOf(x.autor)}"><text>${nome}<r><rPr><sz val="9"/><rFont val="Tahoma"/></rPr><t xml:space="preserve">${escaparXml(x.texto)}</t></r></text></comment>`;
  });
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors>${autores.map((a) => `<author>${escaparXml(a)}</author>`).join("")}</authors><commentList>${itens.join("")}</commentList></comments>`;
}

/** Desenho VML das notas (sem ele o Excel não mostra a caixinha). `idAba`: 1, 2, 3... único no arquivo. */
export function xmlVmlDasNotas(m: Map<string, Comentario>, idAba: number, controles = ""): string {
  const formas = [...m.keys()].map((k, i) => {
    const [l, c] = k.split(",").map(Number) as [number, number];
    return `<v:shape id="_x0000_s${idAba * 1024 + i + 1}" type="#_x0000_t202" style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:${i + 1};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${c + 1}, 15, ${Math.max(0, l - 1)}, 10, ${c + 3}, 15, ${l + 3}, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${l}</x:Row><x:Column>${c}</x:Column></x:ClientData></v:shape>`;
  });
  return `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${idAba}"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>${formas.join("")}${controles}</xml>`;
}

/** Lê os hiperlinks da aba. `alvoDoRel`: destino de um r:id nas relações da aba. */
export function lerLinks(xmlAba: string, alvoDoRel: (id: string) => string | null, lerIntervalo: (r: string) => { l1: number; c1: number; l2: number; c2: number }): Map<string, Link> {
  const m = new Map<string, Link>();
  for (const e of els(primeiro(xmlAba, "hyperlinks")?.miolo ?? "", "hyperlink")) {
    const r = attr(e, "ref");
    if (!r) continue;
    const id = attr(e, "id");
    let url = id ? alvoDoRel(id) : null;
    let local = attr(e, "location");
    // alguns programas gravam o destino interno como "#Aba!A1" na relação externa
    if (url?.startsWith("#")) {
      local = url.slice(1);
      url = null;
    }
    const dica = attr(e, "tooltip");
    if (!url && !local) continue;
    const link: Link = {};
    if (url) link.url = url + (local ? `#${local}` : "");
    else if (local) link.local = local;
    if (dica) link.dica = dica;
    const i = lerIntervalo(r);
    // um link pode cobrir várias células: guarda em todas (limitado, para não estourar)
    for (let l = i.l1; l <= Math.min(i.l2, i.l1 + 999); l++) for (let c = i.c1; c <= Math.min(i.c2, i.c1 + 99); c++) m.set(chave(l, c), link);
  }
  return m;
}

/** XML dos links e as relações externas que eles pedem (ids a partir de `primeiroId`). */
export function xmlLinks(m: Map<string, Link>, primeiroId: number): { xml: string; rels: string[] } {
  if (!m.size) return { xml: "", rels: [] };
  const rels: string[] = [];
  const itens = [...m].map(([k, x]) => {
    const dica = x.dica ? ` tooltip="${escaparXml(x.dica)}"` : "";
    if (x.url) {
      const id = `rId${primeiroId + rels.length}`;
      rels.push(`<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${escaparXml(x.url)}" TargetMode="External"/>`);
      return `<hyperlink ref="${ref(k)}" r:id="${id}"${dica}/>`;
    }
    return `<hyperlink ref="${ref(k)}" location="${escaparXml(x.local ?? "")}" display="${escaparXml(x.local ?? "")}"${dica}/>`;
  });
  return { xml: `<hyperlinks>${itens.join("")}</hyperlinks>`, rels };
}

/**
 * Endereço que pode ser aberto: só http(s), mailto e tel. Um link "javascript:" ou "file:" de um arquivo
 * recebido executaria código ou abriria arquivos do computador: esses ficam bloqueados.
 * Endereço sem esquema ("www.pge.rj.gov.br") ganha https://.
 */
export function urlSegura(url: string): string | null {
  const u = url.trim();
  if (!u) return null;
  if (/^(https?:\/\/|mailto:|tel:)/i.test(u)) return u;
  if (/^[a-z][a-z0-9+.-]*:/i.test(u)) return null;
  if (/^[\w-]+(\.[\w-]+)+(\/|$|\?|#|:)/.test(u)) return `https://${u}`;
  if (/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(u)) return `mailto:${u}`;
  return null;
}

/** "Aba!B3" ou "'Minha aba'!B3" → nome da aba e referência. */
export function destinoLocal(local: string): { aba: string | null; ref: string } {
  const m = /^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(local.replace(/\$/g, ""));
  if (!m) return { aba: null, ref: local.replace(/\$/g, "") };
  return { aba: (m[1] ?? m[2] ?? "").replace(/''/g, "'"), ref: m[3]! };
}

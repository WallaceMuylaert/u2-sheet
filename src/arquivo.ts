import { unzipSync } from "fflate";
import { decodificarTexto, lerCsv } from "./csv";
import { lerHtml, lerXml2003 } from "./htmlxml";
import type { Planilha } from "./model";
import { lerOds } from "./ods";
import { ehOle, lerXls } from "./xls";
import { lerSylk } from "./sylk";
import { lerXlsb } from "./xlsb";
import { lerXlsx, type OpcoesLeitura } from "./xlsx";
import { descriptografar, estaCriptografado, SenhaNecessaria } from "./senha";

/** Abre qualquer formato que o Excel abre (e que já sabemos ler): o conteúdo decide, a extensão só desempata. */

export type Formato = "xlsx" | "xls" | "ods" | "csv" | "tsv" | "html" | "xml2003" | "xlsb" | "sylk";

export const EXTENSOES_DE_PLANILHA = ["xlsx", "xlsm", "xltx", "xltm", "xlsb", "xls", "xlt", "ods", "csv", "tsv", "tab", "txt", "prn", "htm", "html", "xml", "slk"];

const extensao = (nome?: string): string => (nome ?? "").toLowerCase().replace(/^.*\./, "");

/** Pelo conteúdo: zip (xlsx/ods/xlsb), OLE (xls), XML 2003, HTML; o resto é texto (CSV/TSV). null = não é planilha. */
export function detectarFormato(bytes: Uint8Array, nome?: string): Formato | null {
  if (bytes[0] === 0x50 && bytes[1] === 0x4b) {
    let nomes: string[] = [];
    let tipo = "";
    try {
      unzipSync(bytes, {
        filter: (f) => {
          nomes.push(f.name);
          return f.name === "mimetype";
        },
      });
      const z = unzipSync(bytes, { filter: (f) => f.name === "mimetype" });
      tipo = z.mimetype ? new TextDecoder().decode(z.mimetype) : "";
    } catch {
      nomes = [];
    }
    if (tipo.includes("opendocument.spreadsheet") || nomes.includes("content.xml")) return "ods";
    if (nomes.includes("xl/workbook.bin")) return "xlsb";
    if (nomes.some((n) => /^xl\/workbook\.xml$/.test(n) || n === "[Content_Types].xml")) return "xlsx";
    return null;
  }
  if (ehOle(bytes)) return "xls";
  // texto: quantidade de bytes nulos denuncia binário (PDF, imagem...)
  const amostra = bytes.subarray(0, 4096);
  const nulos = amostra.reduce((n, x) => n + (x === 0 ? 1 : 0), 0);
  const utf16 = (bytes[0] === 0xff && bytes[1] === 0xfe) || (bytes[0] === 0xfe && bytes[1] === 0xff);
  if (!utf16 && (nulos > 8 || (bytes[0] === 0x25 && bytes[1] === 0x50))) return null;
  const inicio = decodificarTexto(bytes.subarray(0, 65536)).replace(/^\s*(<!--[\s\S]*?-->\s*)*/, "").slice(0, 2000).toLowerCase();
  if (inicio.startsWith("<?xml") || inicio.startsWith("<workbook")) {
    if (inicio.includes("urn:schemas-microsoft-com:office:spreadsheet") || /<\??mso-application[^>]*excel/.test(inicio)) return "xml2003";
    if (/<html|<table/.test(inicio)) return "html";
    return null;
  }
  if (/^<(!doctype html|html|table|head|body|meta)/.test(inicio)) return "html";
  // ID;P é a primeira linha de todo SYLK (o Excel também decide por ela)
  if (/^id;p/.test(inicio)) return "sylk";
  const ext = extensao(nome);
  return ext === "tsv" || ext === "tab" ? "tsv" : "csv";
}

export interface OpcoesArquivo extends OpcoesLeitura {
  nome?: string;
}

export function lerArquivo(bytes: Uint8Array, opcoes: OpcoesArquivo = {}): Planilha {
  // com senha para abrir: quem chama pede a senha e usa lerArquivoComSenha
  if (estaCriptografado(bytes)) throw new SenhaNecessaria();
  const formato = detectarFormato(bytes, opcoes.nome);
  switch (formato) {
    case "xlsx": return lerXlsx(bytes, opcoes);
    case "xls": return lerXls(bytes, opcoes);
    case "ods": return lerOds(bytes, opcoes);
    case "xml2003": return lerXml2003(decodificarTexto(bytes), opcoes);
    case "html": return lerHtml(decodificarTexto(bytes), opcoes);
    case "csv": return lerCsv(bytes, opcoes);
    case "tsv": return lerCsv(bytes, { ...opcoes, separador: "\t" });
    case "xlsb": return lerXlsb(bytes, opcoes);
    case "sylk": return lerSylk(decodificarTexto(bytes), opcoes);
    default: throw new Error("Este arquivo não parece ser uma planilha.");
  }
}

/** Abre um arquivo protegido por senha (.xlsx, .xlsb ou .xls cifrado). Senha errada: rejeita com `SenhaNecessaria(true)`. */
export async function lerArquivoComSenha(bytes: Uint8Array, senha: string, opcoes: OpcoesArquivo = {}): Promise<Planilha> {
  return lerArquivo(estaCriptografado(bytes) ? await descriptografar(bytes, senha) : bytes, opcoes);
}

/** Formatos que só abrimos (.xls, .xlsb...): ao salvar, viram .xlsx. CSV, TSV e ODS podem ser salvos como vieram. */
export const formatoDeGravacao = (nome?: string): "csv" | "tsv" | "xlsx" | "ods" => {
  const e = extensao(nome);
  return e === "csv" ? "csv" : e === "tsv" || e === "tab" ? "tsv" : e === "ods" ? "ods" : "xlsx";
};

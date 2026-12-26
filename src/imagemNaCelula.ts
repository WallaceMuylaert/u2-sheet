import { strToU8 } from "fflate";
import { attr, els, primeiro } from "./xml";

/**
 * Imagem dentro da célula (Excel 365: Inserir → Imagem → Colocar na célula). No .xlsx ela é um "valor rico":
 * a célula tem `vm="N"`, que aponta, pelo metadata.xml, para um valor de xl/richData, que aponta para a imagem.
 */
export interface ImagemNaCelula {
  mime: string;
  dados: Uint8Array;
  /** Texto alternativo. */
  alt?: string | undefined;
}

const MIMES: Record<string, string> = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", webp: "image/webp", svg: "image/svg+xml", tif: "image/tiff", tiff: "image/tiff" };
const EXT: Record<string, string> = { "image/png": "png", "image/jpeg": "jpeg", "image/gif": "gif", "image/bmp": "bmp", "image/webp": "webp", "image/svg+xml": "svg", "image/tiff": "tiff" };

/** As imagens pelo número do `vm` da célula (1 = o primeiro). Partes faltando: mapa vazio (a célula fica como estava). */
export function lerImagensNaCelula(ler: (p: string) => string | null, binario: (p: string) => Uint8Array | null): Map<number, ImagemNaCelula> {
  const saida = new Map<number, ImagemNaCelula>();
  const meta = ler("xl/metadata.xml");
  const valores = ler("xl/richData/rdrichvalue.xml");
  if (!meta || !valores) return saida;
  const tipos = els(primeiro(meta, "metadataTypes")?.miolo ?? "", "metadataType").map((t) => attr(t, "name"));
  const tipoRico = tipos.indexOf("XLRICHVALUE") + 1;
  if (!tipoRico) return saida;
  const futuro = [...meta.matchAll(/<(?:\w+:)?futureMetadata\b([^>]*)>([\s\S]*?)<\/(?:\w+:)?futureMetadata>/g)].find((m) => /name="XLRICHVALUE"/.test(m[1] ?? ""));
  const blocosRicos = futuro ? els(futuro[2] ?? "", "bk").map((b) => Number(attr(primeiro(b.miolo, "rvb"), "i") ?? -1)) : [];
  const blocosValor = els(primeiro(meta, "valueMetadata")?.miolo ?? "", "bk");

  const estruturas = els(ler("xl/richData/rdrichvaluestructure.xml") ?? "", "s").map((s) => ({ tipo: attr(s, "t") ?? "", chaves: els(s.miolo, "k").map((k) => attr(k, "n") ?? "") }));
  const rvs = els(valores, "rv").map((rv) => ({ s: Number(attr(rv, "s") ?? 0), v: els(rv.miolo, "v").map((v) => v.miolo) }));
  const ids = els(ler("xl/richData/richValueRel.xml") ?? "", "rel").map((r) => attr(r, "id") ?? "");
  const alvos = new Map<string, string>();
  for (const r of els(ler("xl/richData/_rels/richValueRel.xml.rels") ?? "", "Relationship")) alvos.set(attr(r, "Id") ?? "", attr(r, "Target") ?? "");

  blocosValor.forEach((bk, i) => {
    const rc = primeiro(bk.miolo, "rc");
    if (Number(attr(rc, "t")) !== tipoRico) return;
    const rv = rvs[blocosRicos[Number(attr(rc, "v") ?? -1)] ?? -1];
    const est = rv ? estruturas[rv.s] : undefined;
    if (!rv || !est || !/_localImage/i.test(est.tipo)) return;
    const valor = (n: string): string | undefined => rv.v[est.chaves.indexOf(n)];
    const rel = Number(valor("_rvRel:LocalImageIdentifier") ?? -1);
    const alvo = alvos.get(ids[rel] ?? "");
    if (!alvo) return;
    const caminho = alvo.startsWith("/") ? alvo.slice(1) : `xl/${alvo.replace(/^\.\.\//, "")}`;
    const dados = binario(caminho);
    if (!dados) return;
    const mime = MIMES[/\.(\w+)$/.exec(caminho)?.[1]?.toLowerCase() ?? ""] ?? "image/png";
    const alt = valor("Text");
    saida.set(i + 1, { mime, dados, ...(alt ? { alt } : {}) });
  });
  return saida;
}

const NS_RD = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata";
const escapar = (t: string): string => t.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

/** Junta as imagens das células na gravação: cada imagem diferente vira um valor rico (`vm` a partir de 1). */
export class GravadorDeImagens {
  readonly #lista: ImagemNaCelula[] = [];
  readonly #indice = new Map<ImagemNaCelula, number>();

  /** O `vm` da célula com esta imagem. */
  vm(img: ImagemNaCelula): number {
    let i = this.#indice.get(img);
    if (i === undefined) {
      i = this.#lista.length;
      this.#lista.push(img);
      this.#indice.set(img, i);
    }
    return i + 1;
  }

  get vazio(): boolean {
    return !this.#lista.length;
  }

  /**
   * As partes do pacote (richData, mídias) e o que o metadata.xml precisa: o tipo XLRICHVALUE, um bloco
   * futuro por imagem e um valueMetadata por imagem. `tipo` = número do XLRICHVALUE em metadataTypes.
   */
  partes(tipo: number): { arquivos: Record<string, Uint8Array>; tiposConteudo: string[]; extensoes: Set<string>; metadataType: string; futureMetadata: string; valueMetadata: string } {
    const arquivos: Record<string, Uint8Array> = {};
    const extensoes = new Set<string>();
    const rels: string[] = [];
    const relIds: string[] = [];
    const rvs: string[] = [];
    this.#lista.forEach((img, i) => {
      const ext = EXT[img.mime] ?? "png";
      extensoes.add(`<Default Extension="${ext}" ContentType="${img.mime}"/>`);
      arquivos[`xl/media/imagemCelula${i + 1}.${ext}`] = img.dados;
      rels.push(`<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/imagemCelula${i + 1}.${ext}"/>`);
      relIds.push(`<rel r:id="rId${i + 1}"/>`);
      // CalcOrigin 5: colocada na célula pela pessoa (não por fórmula)
      rvs.push(`<rv s="${img.alt ? 1 : 0}"><v>${i}</v><v>5</v>${img.alt ? `<v>${escapar(img.alt)}</v>` : ""}</rv>`);
    });
    const xml = (s: string): Uint8Array => strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n${s}`);
    arquivos["xl/richData/rdrichvalue.xml"] = xml(`<rvData xmlns="${NS_RD}" count="${rvs.length}">${rvs.join("")}</rvData>`);
    arquivos["xl/richData/rdrichvaluestructure.xml"] = xml(`<rvStructures xmlns="${NS_RD}" count="2"><s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/></s><s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/><k n="Text" t="s"/></s></rvStructures>`);
    arquivos["xl/richData/richValueRel.xml"] = xml(`<richValueRels xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${relIds.join("")}</richValueRels>`);
    arquivos["xl/richData/_rels/richValueRel.xml.rels"] = xml(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join("")}</Relationships>`);
    return {
      arquivos,
      extensoes,
      tiposConteudo: [
        '<Override PartName="/xl/richData/rdrichvalue.xml" ContentType="application/vnd.ms-excel.rdrichvalue+xml"/>',
        '<Override PartName="/xl/richData/rdrichvaluestructure.xml" ContentType="application/vnd.ms-excel.rdrichvaluestructure+xml"/>',
        '<Override PartName="/xl/richData/richValueRel.xml" ContentType="application/vnd.ms-excel.richvaluerel+xml"/>',
      ],
      metadataType: '<metadataType name="XLRICHVALUE" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"/>',
      futureMetadata: `<futureMetadata name="XLRICHVALUE" count="${this.#lista.length}">${this.#lista.map((_, i) => `<bk><extLst><ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb i="${i}"/></ext></extLst></bk>`).join("")}</futureMetadata>`,
      valueMetadata: `<valueMetadata count="${this.#lista.length}">${this.#lista.map((_, i) => `<bk><rc t="${tipo}" v="${i}"/></bk>`).join("")}</valueMetadata>`,
    };
  }
}

/** Relações do workbook para as partes de valores ricos. */
export const RELS_DO_WORKBOOK: Array<[string, string]> = [
  ["http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue", "richData/rdrichvalue.xml"],
  ["http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure", "richData/rdrichvaluestructure.xml"],
  ["http://schemas.microsoft.com/office/2022/10/relationships/richValueRel", "richData/richValueRel.xml"],
];

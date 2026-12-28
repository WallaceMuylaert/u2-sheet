import { strToU8, zipSync } from "fflate";
import { codificarFormula } from "./codificarFormula";
import type { Aba, Celula, Estilo, Planilha } from "./model";
import { FORMATOS_EMBUTIDOS } from "./numfmt";
import { BORDAS, ERROS } from "./xls";

/**
 * Grava em .xlsb (pasta de trabalho binária do Excel, BIFF12): valores, textos, fórmulas (com o resultado salvo;
 * as que não dão para escrever vão só com o valor), fontes, cores, formatos de número, bordas, preenchimento,
 * alinhamento, larguras, alturas, linhas e colunas ocultas, mesclagens, painéis congelados e o tema.
 * Gráficos, imagens, formas, tabelas, validação e formatação condicional ficam de fora (ver `perdasNoXlsb`).
 */

const u16 = (n: number): number[] => [n & 0xff, (n >> 8) & 0xff];
const u32 = (n: number): number[] => [n & 0xff, (n >>> 8) & 0xff, (n >>> 16) & 0xff, (n >>> 24) & 0xff];
const f64 = (n: number): number[] => [...new Uint8Array(new Float64Array([n]).buffer)];
/** XLWideString: tamanho (4 bytes) e UTF-16. */
const largo = (s: string): number[] => [...u32(s.length), ...[...s].flatMap((ch) => u16(ch.charCodeAt(0)))];
/** Registro: tipo e tamanho em grupos de 7 bits. */
function rec(tipo: number, dados: number[] = []): number[] {
  const t = tipo < 0x80 ? [tipo] : [(tipo & 0x7f) | 0x80, tipo >> 7];
  const tam: number[] = [];
  let n = dados.length;
  do {
    const b = n & 0x7f;
    n = Math.floor(n / 128);
    tam.push(n ? b | 0x80 : b);
  } while (n);
  return [...t, ...tam, ...dados];
}
/** BrtColor em RGB (ou automática). */
const cor = (hex: string | null | undefined): number[] => {
  if (!hex) return [0, 0, 0, 0, 0, 0, 0, 0xff];
  const [r, g, b] = [1, 3, 5].map((k) => parseInt(hex.slice(k, k + 2), 16));
  return [(2 << 1) | 1, 0, 0, 0, r!, g!, b!, 0xff];
};

const MAX_LINHAS = 1048576;
const MAX_COLUNAS = 16384;
const HORIZ: Record<string, number> = { general: 0, left: 1, center: 2, right: 3, fill: 4, justify: 5, centerContinuous: 6, distributed: 7 };
const VERT: Record<string, number> = { top: 0, center: 1, bottom: 2, justify: 3, distributed: 4 };
const ERRO_PARA_COD: Record<string, number> = Object.fromEntries(Object.entries(ERROS).map(([k, v]) => [v, Number(k)]));

/** O que a planilha tem e o .xlsb do U2 não grava (para avisar antes de salvar). */
export function perdasNoXlsb(p: Planilha): string[] {
  const r = new Set<string>();
  if (p.macrosProprias?.length) r.add("macros do U2");
  for (const a of p.abas) {
    if (a.graficos?.length) r.add("gráficos");
    if (a.imagens?.length) r.add("imagens");
    if (a.preservado?.formas?.length) r.add("formas");
    if (a.controles?.length) r.add("botões, controles giratórios e barras de rolagem");
    if (a.tabelas?.length) r.add("o estilo das tabelas");
    if (a.validacoes?.length) r.add("validação de dados");
    if (a.condicionais?.length) r.add("formatação condicional");
    if (a.comentarios?.size) r.add("notas");
    if (a.links?.size) r.add("links");
    if (a.preservado?.sparklines?.length) r.add("minigráficos");
    if (a.cenarios) r.add("cenários");
    if (a.tabelasDeDados?.length) r.add("tabelas de dados (ficam os resultados)");
  }
  if (p.macros) r.add("macros");
  if (p.estilos.some((e) => e.caixa)) r.add("caixas de seleção (ficam VERDADEIRO e FALSO)");
  return [...r];
}

export function escreverXlsb(p: Planilha): Uint8Array {
  const abas = p.abas;
  // ---- textos compartilhados
  const sst: string[] = [];
  const indiceSst = new Map<string, number>();
  let total = 0;
  const isst = (t: string): number => {
    total++;
    let i = indiceSst.get(t);
    if (i === undefined) {
      i = sst.length;
      sst.push(t);
      indiceSst.set(t, i);
    }
    return i;
  };
  // ---- estilos: fontes, preenchimentos, bordas, formatos e XFs (um por estilo usado)
  const pool = <T>(): { itens: T[]; id: (x: T) => number } => {
    const itens: T[] = [];
    const mapa = new Map<string, number>();
    return {
      itens,
      id(x: T): number {
        const k = JSON.stringify(x);
        let i = mapa.get(k);
        if (i === undefined) {
          i = itens.length;
          itens.push(x);
          mapa.set(k, i);
        }
        return i;
      },
    };
  };
  const fontes = pool<number[]>();
  const fundos = pool<string | null>();
  const bordas = pool<Estilo["bordas"]>();
  fundos.id(null);
  fundos.id("cinza125"); // o Excel espera os dois primeiros preenchimentos
  bordas.id({});
  const formatos = new Map<string, number>();
  const embutidos = new Map(Object.entries(FORMATOS_EMBUTIDOS).map(([id, f]) => [f, Number(id)]));
  const formato = (f: string): number => {
    if (!f || f === "General") return 0;
    const e = embutidos.get(f);
    if (e !== undefined) return e;
    let i = formatos.get(f);
    if (i === undefined) formatos.set(f, (i = 164 + formatos.size));
    return i;
  };
  const fonte = (e: Estilo): number =>
    fontes.id([...u16(Math.round((e.tamanho || 11) * 20)), ...u16((e.italico ? 0x02 : 0) | (e.tachado ? 0x08 : 0)), ...u16(e.negrito ? 700 : 400), ...u16(e.posicao === "sobrescrito" ? 1 : e.posicao ? 2 : 0), e.sublinhado ? (e.sublinhadoDuplo ? 2 : 1) : 0, 2, 0, 0, ...(e.corAutomatica ? [(1 << 1) | 1, 0, 0, 0, 0, 0, 0, 0xff] : cor(e.cor)), 0, ...largo(e.fonte || "Calibri")]);
  fonte(p.estilos[0]!);
  const usados = new Set<number>([0]);
  for (const a of abas) for (const c of a.celulas.values()) usados.add(c.estilo);
  const xfDe = new Map<number, number>();
  const xfs: number[][] = [];
  for (const i of [...usados].sort((a, b) => a - b)) {
    const e = p.estilos[i];
    if (!e) continue;
    const al = (HORIZ[e.alinhamentoH] ?? 0) | ((VERT[e.alinhamentoV] ?? 2) << 3) | (e.quebra ? 0x40 : 0);
    const trot = e.rotacao === 255 ? 255 : e.rotacao && e.rotacao > 0 ? e.rotacao : e.rotacao && e.rotacao < 0 ? 90 - e.rotacao : 0;
    xfDe.set(i, xfs.length);
    xfs.push([...u16(0), ...u16(formato(e.formato)), ...u16(fonte(e)), ...u16(fundos.id(e.fundo ?? null)), ...u16(bordas.id(e.bordas)), trot, Math.min(15, e.recuo ?? 0), ...u16(al), ...u16(0xfc00)]);
  }
  const estiloRef = (c: Celula | undefined): number => xfDe.get(c?.estilo ?? 0) ?? 0;

  const estilos = [
    ...rec(0x116),
    ...rec(0x267, u32(formatos.size)), ...[...formatos].flatMap(([f, id]) => rec(0x2c, [...u16(id), ...largo(f)])), ...rec(0x268),
    ...rec(0x263, u32(fontes.itens.length)), ...fontes.itens.flatMap((f) => rec(0x2b, f)), ...rec(0x264),
    ...rec(0x25b, u32(fundos.itens.length)),
    ...fundos.itens.flatMap((f) => rec(0x2d, [...u32(f === null ? 0 : f === "cinza125" ? 17 : 1), ...cor(f === null || f === "cinza125" ? null : f), ...cor(null), ...u32(0), ...new Array(40).fill(0), ...u32(0)])),
    ...rec(0x25c),
    ...rec(0x265, u32(bordas.itens.length)),
    ...bordas.itens.flatMap((b) => {
      const lado = (x: { estilo: string; cor: string } | undefined): number[] => [...cor(x?.cor ?? null), ...u16(x ? Math.max(1, BORDAS.indexOf(x.estilo)) : 0)];
      return rec(0x2e, [0, ...lado(b.cima), ...lado(b.baixo), ...lado(b.esq), ...lado(b.dir), ...lado(undefined)]);
    }),
    ...rec(0x266),
    ...rec(0x272, u32(1)), ...rec(0x2f, [...u16(0xffff), ...u16(0), ...u16(0), ...u16(0), ...u16(0), 0, 0, ...u16(0x10), ...u16(0)]), ...rec(0x273),
    ...rec(0x269, u32(xfs.length)), ...xfs.flatMap((x) => rec(0x2f, x)), ...rec(0x26a),
    ...rec(0x26b, u32(1)), ...rec(0x30, [...u32(0), ...u16(1), 0, 0xff, ...largo("Normal")]), ...rec(0x26c),
    ...rec(0x117),
  ];

  // ---- abas
  const nomes = abas.map((a) => a.nome);
  const ctx = { b8: false, aba: (n: string): number | null => { const i = nomes.findIndex((x) => x.toLowerCase() === n.toLowerCase()); return i >= 0 ? i : null; } };
  const folhas = abas.map((a) => new Uint8Array(folhaDaAba(a, estiloRef, isst, ctx, a === abas[0])));

  const workbook = [
    ...rec(0x83),
    ...rec(0x99, [...u32(0), ...u32(0), ...largo("")]),
    ...rec(0x8f),
    ...abas.flatMap((a, i) => rec(0x9c, [...u32(a.oculta === "veryHidden" ? 2 : a.oculta ? 1 : 0), ...u32(i + 1), ...largo(`rId${i + 1}`), ...largo(a.nome.slice(0, 31))])),
    ...rec(0x90),
    // referências a outras abas (Plan2!A1): o próprio arquivo e uma entrada por aba
    ...rec(0x161), ...rec(0x165), ...rec(0x16a, [...u32(abas.length), ...abas.flatMap((_, i) => [...u32(0), ...u32(i), ...u32(i)])]), ...rec(0x162),
    ...rec(0x84),
  ];
  const sstBin = [...rec(0x9f, [...u32(total), ...u32(sst.length)]), ...sst.flatMap((t) => rec(0x13, [0, ...largo(t)])), ...rec(0xa0)];

  const n = abas.length;
  const arquivos: Record<string, Uint8Array> = {
    "[Content_Types].xml": strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.bin" ContentType="application/vnd.ms-excel.sheet.binary.macroEnabled.main"/>${abas.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.bin" ContentType="application/vnd.ms-excel.worksheet"/>`).join("")}<Override PartName="/xl/styles.bin" ContentType="application/vnd.ms-excel.styles"/><Override PartName="/xl/sharedStrings.bin" ContentType="application/vnd.ms-excel.sharedStrings"/>${p.temaXml ? '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>' : ""}</Types>`),
    "_rels/.rels": strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.bin"/></Relationships>'),
    "xl/_rels/workbook.bin.rels": strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${abas.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.bin"/>`).join("")}<Relationship Id="rId${n + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.bin"/><Relationship Id="rId${n + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.bin"/>${p.temaXml ? `<Relationship Id="rId${n + 3}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>` : ""}</Relationships>`),
    "xl/workbook.bin": new Uint8Array(workbook),
    "xl/styles.bin": new Uint8Array(estilos),
    "xl/sharedStrings.bin": new Uint8Array(sstBin),
  };
  folhas.forEach((f, i) => (arquivos[`xl/worksheets/sheet${i + 1}.bin`] = f));
  if (p.temaXml) arquivos["xl/theme/theme1.xml"] = strToU8(p.temaXml);
  return zipSync(arquivos);
}

function folhaDaAba(aba: Aba, estilo: (c: Celula | undefined) => number, isst: (t: string) => number, ctx: { b8: boolean; aba: (n: string) => number | null }, primeira: boolean): number[] {
  const out: number[] = [...rec(0x81)];
  const ultimaL = Math.max(0, Math.min(MAX_LINHAS, aba.linhas) - 1);
  const ultimaC = Math.max(0, Math.min(MAX_COLUNAS, aba.colunas) - 1);
  out.push(...rec(0x94, [...u32(0), ...u32(ultimaL), ...u32(0), ...u32(ultimaC)]));
  // vista: grade, cabeçalhos e o painel congelado
  // na ordem do sheetView: grade, cabeçalhos, zeros, da direita para a esquerda, aba escolhida, régua, tópicos, cor padrão da grade
  const flags = (aba.mostrarGrade ? 0x0004 : 0) | 0x0008 | 0x0010 | (aba.direitaParaEsquerda ? 0x0020 : 0) | (primeira ? 0x0040 : 0) | 0x0080 | 0x0100 | 0x0200;
  out.push(...rec(0x85), ...rec(0x89, [...u16(flags), ...u32(0), ...u32(0), ...u32(0), 64, 0, ...u16(100), ...u16(0), ...u16(0), ...u16(0), ...u32(0)]));
  if (aba.congelarLinhas > 0 || aba.congelarColunas > 0) {
    out.push(...rec(0x97, [...f64(aba.congelarColunas), ...f64(aba.congelarLinhas), ...u32(aba.congelarLinhas), ...u32(aba.congelarColunas), ...u32(aba.congelarLinhas && aba.congelarColunas ? 0 : aba.congelarLinhas ? 2 : 1), 0x03]));
  }
  out.push(...rec(0x8a), ...rec(0x86));
  out.push(...rec(0x1e5, [...u32(0xffffffff), ...u16(Math.round((aba.larguraPadrao - 5) / 7)), ...u16(Math.round((aba.alturaPadrao * 72 * 20) / 96)), ...u16(0)]));
  const colunas = [...new Set<number>([...aba.largurasColunas.keys(), ...aba.ocultaColunas])].filter((c) => c < MAX_COLUNAS).sort((a, b) => a - b);
  if (colunas.length) {
    out.push(...rec(0x186));
    for (const c of colunas) {
      const px = aba.largurasColunas.get(c) ?? aba.larguraPadrao;
      // como no .xlsx: largura em caracteres = px / 7 (em 1/256 de caractere)
      out.push(...rec(0x3c, [...u32(c), ...u32(c), ...u32(Math.max(0, Math.round((px / 7) * 256))), ...u32(0), ...u16(aba.ocultaColunas.has(c) ? 1 : 0)]));
    }
    out.push(...rec(0x187));
  }
  out.push(...rec(0x91));
  const porLinha = new Map<number, Array<[number, Celula]>>();
  for (const [k, cel] of aba.celulas) {
    const [l, c] = k.split(",").map(Number) as [number, number];
    if (l >= MAX_LINHAS || c >= MAX_COLUNAS) continue;
    (porLinha.get(l) ?? porLinha.set(l, []).get(l)!).push([c, cel]);
  }
  const especiais = [...aba.alturasLinhas.keys(), ...aba.ocultaLinhas];
  for (const l of [...new Set([...porLinha.keys(), ...especiais])].sort((a, b) => a - b)) {
    const altura = aba.alturasLinhas.get(l);
    const twips = Math.round(((altura ?? aba.alturaPadrao) * 72 * 20) / 96);
    const f = (aba.ocultaLinhas.has(l) ? 0x1000 : 0) | (altura !== undefined ? 0x2000 : 0);
    out.push(...rec(0x00, [...u32(l), ...u32(0), ...u16(twips), ...u16(f), 0, ...u32(0)]));
    for (const [c, cel] of (porLinha.get(l) ?? []).sort((a, b) => a[0] - b[0])) {
      const cab = [...u32(c), ...u32(estilo(cel))];
      const rgce = cel.formula !== undefined ? codificarFormula(cel.formula, ctx) : null;
      const v = cel.valor;
      if (rgce) {
        const formula = [...u16(0x0002), ...u32(rgce.length), ...rgce, ...u32(0)]; // recalcular ao abrir
        if (cel.erro) out.push(...rec(0x0b, [...cab, ERRO_PARA_COD[String(v)] ?? 0x2a, ...formula]));
        else if (typeof v === "number") out.push(...rec(0x09, [...cab, ...f64(v), ...formula]));
        else if (typeof v === "boolean") out.push(...rec(0x0a, [...cab, v ? 1 : 0, ...formula]));
        else out.push(...rec(0x08, [...cab, ...largo(typeof v === "string" ? v : ""), ...formula]));
        continue;
      }
      if (cel.erro) out.push(...rec(0x03, [...cab, ERRO_PARA_COD[String(v)] ?? 0x2a]));
      else if (typeof v === "number") out.push(...rec(0x05, [...cab, ...f64(v)]));
      else if (typeof v === "boolean") out.push(...rec(0x04, [...cab, v ? 1 : 0]));
      else if (typeof v === "string" && v !== "") out.push(...rec(0x07, [...cab, ...u32(isst(v))]));
      else out.push(...rec(0x01, cab));
    }
  }
  out.push(...rec(0x92));
  if (aba.mesclagens.length) {
    out.push(...rec(0xb1, u32(aba.mesclagens.length)));
    for (const m of aba.mesclagens) out.push(...rec(0xb0, [...u32(m.l1), ...u32(m.l2), ...u32(m.c1), ...u32(m.c2)]));
    out.push(...rec(0xb2));
  }
  out.push(...rec(0x82));
  return out;
}

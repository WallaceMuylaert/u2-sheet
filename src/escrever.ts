import { vmlDosControles } from "./controles";
import { colunasGuardadas, Devolucao } from "./guardar";
import { NS_MACROS, xmlDasMacros } from "./macros";
import { nomesDasVistas, xmlVistasDaAba, xmlVistasDaPasta } from "./vistas";
import { dadosDoGrafico } from "./grafico";
import { GravadorDeImagens, RELS_DO_WORKBOOK } from "./imagemNaCelula";
import { IDS_DOS_PRONTOS } from "./estilosPadrao";
import { strFromU8, strToU8, zipSync } from "fflate";
import { PAPEIS, PAPEL_PADRAO } from "./papel";
import { grupoDoResumo, nivelMaximo, recolhido, type Eixo } from "./grupos";

/** O Excel marca com `collapsed` o resumo de um grupo recolhido. */
function recolhidaAbaixo(aba: Aba, eixo: Eixo, k: number): boolean {
  const g = grupoDoResumo(aba, eixo, k);
  return !!g && recolhido(aba, eixo, g);
}
import { indiceParaColuna } from "./xlsx";
import { ancoraDePosicao, CABECALHO_X, CABECALHO_Y } from "./grafico";
import type { Aba, Borda, Celula, Divisao, Estilo, Planilha, TabelaDeDados } from "./model";
import { precisaDeMarcaDinamica } from "./formulas";
import { FORMATOS_EMBUTIDOS } from "./numfmt";
import { xmlCondicionais } from "./condicionalXlsx";
import { xmlColunasDoFiltro } from "./filtro";
import { definicaoParaTexto, URI_DINAMICA } from "./dinamica";
import { dinamicaNativa } from "./dinamicaNativa";
import { barrasComDetalhes, xmlExtensoes, xmlQuebras } from "./preservar";
import { xmlValidacoes } from "./validacao";
import { xmlTabela } from "./tabela";
import { novoGuid, xmlComentarios, xmlConversas, xmlLinks, xmlPessoas, xmlVmlDasNotas } from "./notas";
import { xmlDoDesenho, xmlDoGrafico } from "./escreverGraficos";
import { MIME_CHARTEX, REL_CHARTEX, voltaComoVeio } from "./graficosModernos";

/** Grava a planilha em .xlsx. Guarda o que o leitor entende: valores, fórmulas, estilos, mesclagens, tamanhos, painéis congelados. */

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
const NS_R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

export function escaparXml(s: string): string {
  return s
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;")
    // caracteres de controle não existem em XML 1.0
    // eslint-disable-next-line no-control-regex
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "");
}

const argb = (cor: string): string => `FF${cor.replace("#", "").toUpperCase().padStart(6, "0").slice(0, 6)}`;

class Pool {
  readonly itens: string[] = [];
  readonly #idx = new Map<string, number>();
  /** `fixos` ocupam os primeiros números, na ordem deles (mesmo repetidos). */
  constructor(fixos: string[] = []) {
    for (const x of fixos) {
      if (!this.#idx.has(x)) this.#idx.set(x, this.itens.length);
      this.itens.push(x);
    }
  }
  id(xml: string): number {
    const i = this.#idx.get(xml);
    if (i !== undefined) return i;
    this.#idx.set(xml, this.itens.length);
    this.itens.push(xml);
    return this.itens.length - 1;
  }
}

const IDS_EMBUTIDOS = new Map<string, number>();
for (const [id, f] of Object.entries(FORMATOS_EMBUTIDOS)) if (!IDS_EMBUTIDOS.has(f)) IDS_EMBUTIDOS.set(f, Number(id));

function xmlFonte(e: Estilo): string {
  return `<font>${e.negrito ? "<b/>" : ""}${e.italico ? "<i/>" : ""}${e.tachado ? "<strike/>" : ""}${e.sublinhado ? (e.sublinhadoDuplo ? '<u val="double"/>' : "<u/>") : ""}${e.posicao ? `<vertAlign val="${e.posicao === "sobrescrito" ? "superscript" : "subscript"}"/>` : ""}<sz val="${e.tamanho}"/>${e.corAutomatica ? '<color theme="1"/>' : `<color rgb="${argb(e.cor)}"/>`}<name val="${escaparXml(e.fonte)}"/></font>`;
}

function xmlBorda(b: Estilo["bordas"]): string {
  const lado = (nome: string, x: Borda | undefined): string => (x ? `<${nome} style="${escaparXml(x.estilo)}"><color rgb="${argb(x.cor)}"/></${nome}>` : `<${nome}/>`);
  return `<border>${lado("left", b.esq)}${lado("right", b.dir)}${lado("top", b.cima)}${lado("bottom", b.baixo)}<diagonal/></border>`;
}

// caixa de seleção do Excel 365: o estilo aponta para o "saco de propriedades" que diz que a célula é uma caixa
const NS_CAIXA = "http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag";
const XML_CAIXA = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><FeaturePropertyBags xmlns="${NS_CAIXA}"><bag type="Checkbox"/><bag type="XFControls"><bagId k="CellControl">0</bagId></bag><bag type="XFComplement"><bagId k="XFControls">1</bagId></bag><bag type="XFComplements" extRef="XFComplementsMapperExtRef"><a k="MappedFeaturePropertyBags"><bagId>2</bagId></a></bag></FeaturePropertyBags>`;

/** `extra`: formatos de número que outras partes citam (recebe o número de cada um) e estilos próprios do arquivo. */
function xmlEstilos(estilos: Estilo[], dxfs: string[], extra: { formatos: string[]; numeros: Map<string, number>; tabelas: string; extensoes: string[] }): string {
  const fontes = new Pool();
  const fundos = new Pool();
  const bordas = new Pool();
  fundos.id('<fill><patternFill patternType="none"/></fill>');
  fundos.id('<fill><patternFill patternType="gray125"/></fill>');
  const formatos = new Map<string, number>();
  // estilos de célula com nome: um xf em cellStyleXfs e um cellStyle para cada nome
  const nomeados = new Map<string, { xf: number; nome: string; id?: number | undefined; base: Estilo }>();
  for (const e of estilos) {
    if (!e.nomeEstilo || nomeados.has(e.nomeEstilo)) continue;
    const pronto = IDS_DOS_PRONTOS[e.nomeEstilo];
    const id = e.idEstilo ?? pronto?.id;
    nomeados.set(e.nomeEstilo, { xf: nomeados.size + 1, nome: pronto && id === pronto.id ? pronto.ingles : e.nomeEstilo, id, base: e });
  }
  const xfs = (estilos.length ? estilos : [] as Estilo[]).map((e) => {
    const f = fontes.id(xmlFonte(e));
    const fu = e.fundo ? fundos.id(`<fill><patternFill patternType="solid"><fgColor rgb="${argb(e.fundo)}"/><bgColor indexed="64"/></patternFill></fill>`) : 0;
    const b = bordas.id(xmlBorda(e.bordas));
    let nf = IDS_EMBUTIDOS.get(e.formato) ?? (e.formato === "General" ? 0 : -1);
    if (nf < 0) {
      if (!formatos.has(e.formato)) formatos.set(e.formato, 164 + formatos.size);
      nf = formatos.get(e.formato)!;
    }
    const alinha = e.alinhamentoH !== "general" || e.alinhamentoV !== "bottom" || e.quebra || !!e.recuo || !!e.rotacao;
    const rot = e.rotacao === 255 ? 255 : e.rotacao ? (e.rotacao > 0 ? e.rotacao : 90 - e.rotacao) : 0; // abaixo da horizontal: 90 + graus
    const al = alinha ? `<alignment${e.alinhamentoH !== "general" ? ` horizontal="${e.alinhamentoH}"` : ""}${e.alinhamentoV !== "bottom" ? ` vertical="${e.alinhamentoV}"` : ""}${rot ? ` textRotation="${rot}"` : ""}${e.quebra ? ' wrapText="1"' : ""}${e.recuo ? ` indent="${e.recuo}"` : ""}/>` : "";
    const prot = `${e.bloqueada === false ? ' locked="0"' : ""}${e.formulaOculta ? ' hidden="1"' : ""}`;
    const miolo = al + (prot ? `<protection${prot}/>` : "") + (e.caixa ? `<extLst><ext uri="{C7286773-470A-42A8-94C5-96B5CB345126}" xmlns:xfpb="${NS_CAIXA}"><xfpb:xfComplement i="0"/></ext></extLst>` : "");
    const attrs = `numFmtId="${nf}" fontId="${f}" fillId="${fu}" borderId="${b}" xfId="${(e.nomeEstilo && nomeados.get(e.nomeEstilo)?.xf) || 0}" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"${alinha ? ' applyAlignment="1"' : ""}${prot ? ' applyProtection="1"' : ""}`;
    return miolo ? `<xf ${attrs}>${miolo}</xf>` : `<xf ${attrs}/>`;
  });
  // o xf de cada estilo nomeado repete a aparência da primeira célula que o usa (é o que o Excel aplica ao escolher o estilo)
  const xfsDeEstilo = [...nomeados.values()].map(({ base }) => {
    const nf = IDS_EMBUTIDOS.get(base.formato) ?? (base.formato === "General" ? 0 : (formatos.get(base.formato) ?? 0));
    const fu = base.fundo ? fundos.id(`<fill><patternFill patternType="solid"><fgColor rgb="${argb(base.fundo)}"/><bgColor indexed="64"/></patternFill></fill>`) : 0;
    return `<xf numFmtId="${nf}" fontId="${fontes.id(xmlFonte(base))}" fillId="${fu}" borderId="${bordas.id(xmlBorda(base.bordas))}"/>`;
  });
  const cellStyles = [`<cellStyle name="Normal" xfId="0" builtinId="0"/>`, ...[...nomeados.values()].map((n) => `<cellStyle name="${escaparXml(n.nome)}" xfId="${n.xf}"${n.id !== undefined ? ` builtinId="${n.id}"` : ""}/>`)];
  for (const f of extra.formatos) {
    const pronto = f === "General" ? 0 : IDS_EMBUTIDOS.get(f);
    if (pronto === undefined && !formatos.has(f)) formatos.set(f, 164 + formatos.size);
    extra.numeros.set(f, pronto ?? formatos.get(f)!);
  }
  const nfXml = [...formatos].map(([cod, id]) => `<numFmt numFmtId="${id}" formatCode="${escaparXml(cod)}"/>`).join("");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet ${NS}>${formatos.size ? `<numFmts count="${formatos.size}">${nfXml}</numFmts>` : ""}<fonts count="${fontes.itens.length}">${fontes.itens.join("")}</fonts><fills count="${fundos.itens.length}">${fundos.itens.join("")}</fills><borders count="${bordas.itens.length}">${bordas.itens.join("")}</borders><cellStyleXfs count="${1 + xfsDeEstilo.length}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>${xfsDeEstilo.join("")}</cellStyleXfs><cellXfs count="${xfs.length}">${xfs.join("")}</cellXfs><cellStyles count="${cellStyles.length}">${cellStyles.join("")}</cellStyles>${dxfs.length ? `<dxfs count="${dxfs.length}">${dxfs.join("")}</dxfs>` : ""}${extra.tabelas}${extra.extensoes.length ? `<extLst>${extra.extensoes.join("")}</extLst>` : ""}</styleSheet>`;
}

const EXTENSOES: Record<string, string> = { "image/png": "png", "image/jpeg": "jpeg", "image/gif": "gif", "image/bmp": "bmp", "image/svg+xml": "svg", "image/webp": "webp", "image/tiff": "tiff", "image/x-emf": "emf", "image/x-wmf": "wmf" };

const larguraEmCaracteres = (px: number): number => Math.round((px / 7) * 1e6) / 1e6;

function xmlAba(aba: Aba, compartilhadas: Map<string, number>, lista: string[], temDesenho = false, condicionais = "", tabelas: string[] = [], links = "", vml: string | null = null, imagens?: GravadorDeImagens, fundo: string | null = null, volta: { extensoes: string[]; cabecalho: string; incorporados: string; controles: string; propriedades: string; comoVeio?: boolean } = { extensoes: [], cabecalho: "", incorporados: "", controles: "", propriedades: "" }): string {
  const guardado = aba.preservado;
  // a lista guarda o miolo pronto do <si>: texto comum e texto com partes formatadas nunca se confundem
  const sst = (cel: import("./model").Celula, t: string): number => {
    const si = cel.rico?.texto === t ? cel.rico.xml : `<t xml:space="preserve">${escaparXml(t)}</t>`;
    let i = compartilhadas.get(si);
    if (i === undefined) {
      i = lista.length;
      lista.push(si);
      compartilhadas.set(si, i);
    }
    return i;
  };
  const porLinha = new Map<number, Array<[number, import("./model").Celula]>>();
  for (const [k, cel] of aba.celulas) {
    const [l, c] = k.split(",").map(Number) as [number, number];
    if (!porLinha.has(l)) porLinha.set(l, []);
    porLinha.get(l)!.push([c, cel]);
  }
  for (const l of aba.alturasLinhas.keys()) if (!porLinha.has(l)) porLinha.set(l, []);
  for (const l of aba.ocultaLinhas) if (!porLinha.has(l)) porLinha.set(l, []);
  for (const l of guardado?.estiloLinhas?.keys() ?? []) if (!porLinha.has(l)) porLinha.set(l, []);
  // o resumo (a linha depois do grupo) também precisa existir: é nela que o Excel guarda `collapsed`
  for (const l of aba.nivelLinhas?.keys() ?? []) for (const k of [l, l + 1]) if (!porLinha.has(k)) porLinha.set(k, []);

  const dados = new Map((aba.tabelasDeDados ?? []).map((t) => [t.ref.split(":")[0]!, t]));
  const linhas = [...porLinha.keys()].sort((a, b) => a - b).map((l) => {
    const ht = aba.alturasLinhas.get(l);
    const cels = porLinha.get(l)!.sort((a, b) => a[0] - b[0]).map(([c, cel]) => {
      const ref = `${indiceParaColuna(c)}${l + 1}`;
      const dinamica = ehDinamica(cel);
      const s = `${cel.estilo ? ` s="${cel.estilo}"` : ""}${dinamica ? ' cm="1"' : ""}`;
      const f = dados.has(ref)
        ? xmlTabelaDeDados(dados.get(ref)!)
        : cel.formula !== undefined
        ? (dinamica || cel.matriz) && (cel.derrame ?? cel.matriz ?? UMA).filas * (cel.derrame ?? cel.matriz ?? UMA).cols === 1
          ? `<f t="array" ref="${ref}">${escaparXml(cel.formula)}</f>`
          : (cel.derrame ?? cel.matriz)
          ? `<f t="array" ref="${ref}:${indiceParaColuna(c + (cel.derrame ?? cel.matriz)!.cols - 1)}${l + (cel.derrame ?? cel.matriz)!.filas}">${escaparXml(cel.formula)}</f>`
          : `<f>${escaparXml(cel.formula)}</f>`
        : "";
      const v = cel.valor;
      // imagem na célula: o Excel grava #VALUE! e o vm aponta a imagem (ver imagemNaCelula.ts)
      if (cel.imagem && imagens && !f) return `<c r="${ref}"${s} t="e" vm="${imagens.vm(cel.imagem)}"><v>#VALUE!</v></c>`;
      if (cel.erro) return `<c r="${ref}"${s} t="e">${f}<v>${escaparXml(String(v ?? "#VALUE!"))}</v></c>`;
      if (typeof v === "number") return `<c r="${ref}"${s}>${f}<v>${Number.isFinite(v) ? String(v) : "0"}</v></c>`;
      if (typeof v === "boolean") return `<c r="${ref}"${s} t="b">${f}<v>${v ? 1 : 0}</v></c>`;
      if (typeof v === "string" && v !== "") return f ? `<c r="${ref}"${s} t="str">${f}<v>${escaparXml(v)}</v></c>` : `<c r="${ref}"${s} t="s"><v>${sst(cel, v)}</v></c>`;
      return f ? `<c r="${ref}"${s}>${f}</c>` : `<c r="${ref}"${s}/>`;
    });
    const estiloLinha = guardado?.estiloLinhas?.get(l);
    const attrs = `r="${l + 1}"${estiloLinha ? ` s="${estiloLinha}" customFormat="1"` : ""}${ht !== undefined ? ` ht="${ht * 0.75}" customHeight="1"` : ""}${aba.ocultaLinhas.has(l) ? ' hidden="1"' : ""}${aba.nivelLinhas?.get(l) ? ` outlineLevel="${aba.nivelLinhas.get(l)}"` : ""}${recolhidaAbaixo(aba, "linhas", l) ? ' collapsed="1"' : ""}`;
    return `<row ${attrs}>${cels.join("")}</row>`;
  });

  const colunas = new Set<number>([...aba.largurasColunas.keys(), ...aba.ocultaColunas, ...[...(aba.nivelColunas?.keys() ?? [])].flatMap((k) => [k, k + 1])]);
  const estilosCol = guardado?.estiloColunas ?? [];
  const estiloAttr = (e: number | undefined): string => (e ? ` style="${e}"` : "");
  const colsXml = [...colunas].sort((a, b) => a - b).map((c): [number, string] => {
    const w = aba.largurasColunas.get(c);
    return [c, `<col min="${c + 1}" max="${c + 1}" width="${larguraEmCaracteres(w ?? aba.larguraPadrao)}" customWidth="1"${estiloAttr(estilosCol.find((x) => c >= x.de && c <= x.ate)?.estilo)}${aba.ocultaColunas.has(c) ? ' hidden="1"' : ""}${aba.nivelColunas?.get(c) ? ` outlineLevel="${aba.nivelColunas.get(c)}"` : ""}${recolhidaAbaixo(aba, "colunas", c) ? ' collapsed="1"' : ""}/>`];
  });
  // colunas só com formato padrão: os trechos entre as que já saíram acima
  const jaEscritas = colsXml.map(([c]) => c);
  for (const x of estilosCol) {
    let de = x.de;
    for (const c of [...jaEscritas.filter((k) => k >= x.de && k <= x.ate), x.ate + 1]) {
      if (c > de) colsXml.push([de, `<col min="${de + 1}" max="${c}" width="${larguraEmCaracteres(aba.larguraPadrao)}"${estiloAttr(x.estilo)}/>`]);
      de = c + 1;
    }
  }
  const cols = colsXml.sort((a, b) => a[0] - b[0]).map(([, x]) => x);

  const congelado = aba.congelarLinhas > 0 || aba.congelarColunas > 0;
  const topo = `${indiceParaColuna(aba.congelarColunas)}${aba.congelarLinhas + 1}`;
  const painel = congelado
    ? `<pane${aba.congelarColunas ? ` xSplit="${aba.congelarColunas}"` : ""}${aba.congelarLinhas ? ` ySplit="${aba.congelarLinhas}"` : ""} topLeftCell="${topo}" activePane="${aba.congelarLinhas && aba.congelarColunas ? "bottomRight" : aba.congelarLinhas ? "bottomLeft" : "topRight"}" state="frozen"/>`
    : aba.dividir
      ? xmlDivisao(aba, aba.dividir)
      : "";
  const mesclas = aba.mesclagens.map((m) => `<mergeCell ref="${indiceParaColuna(m.c1)}${m.l1 + 1}:${indiceParaColuna(m.c2)}${m.l2 + 1}"/>`);

  const ajuste = ajusteDePagina(aba);
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet ${NS} ${NS_R}>${guardado?.corAba || ajuste || aba.codigoVba ? `<sheetPr${aba.codigoVba ? ` codeName="${escaparXml(aba.codigoVba)}"` : ""}>${guardado?.corAba ?? ""}${ajuste ? '<pageSetUpPr fitToPage="1"/>' : ""}</sheetPr>` : ""}<sheetViews><sheetView workbookViewId="0"${aba.mostrarGrade ? "" : ' showGridLines="0"'}${aba.direitaParaEsquerda ? ' rightToLeft="1"' : ""}${aba.dividir && !congelado ? ` topLeftCell="${cantoDaDivisao(aba, aba.dividir).cima}"` : ""}${guardado?.vista ?? ""}>${painel}</sheetView></sheetViews><sheetFormatPr defaultRowHeight="${aba.alturaPadrao * 0.75}" defaultColWidth="${larguraEmCaracteres(aba.larguraPadrao)}"${nivelMaximo(aba, "linhas") ? ` outlineLevelRow="${nivelMaximo(aba, "linhas")}"` : ""}${nivelMaximo(aba, "colunas") ? ` outlineLevelCol="${nivelMaximo(aba, "colunas")}"` : ""}/>${cols.length ? `<cols>${cols.join("")}</cols>` : ""}<sheetData>${linhas.join("")}</sheetData>${guardado?.protecao ?? ""}${guardado?.intervalosEditaveis?.length ? `<protectedRanges>${guardado.intervalosEditaveis.join("")}</protectedRanges>` : ""}${xmlCenarios(aba)}${xmlFiltro(aba)}${xmlVistasDaAba(aba, xmlFiltro)}${mesclas.length ? `<mergeCells count="${mesclas.length}">${mesclas.join("")}</mergeCells>` : ""}${condicionais}${xmlValidacoes(aba.validacoes ?? [], (m) => `${indiceParaColuna(m.c1)}${m.l1 + 1}:${indiceParaColuna(m.c2)}${m.l2 + 1}`)}${links}${xmlPagina(aba)}${volta.propriedades}${guardado?.guardados?.erros ? `<ignoredErrors>${guardado.guardados.erros.join("")}</ignoredErrors>` : ""}${temDesenho ? '<drawing r:id="rId1"/>' : ""}${vml ? `<legacyDrawing r:id="${vml}"/>` : ""}${volta.cabecalho}${fundo ? `<picture r:id="${fundo}"/>` : ""}${volta.incorporados}${volta.controles}${tabelas.length ? `<tableParts count="${tabelas.length}">${tabelas.map((id) => `<tablePart r:id="${id}"/>`).join("")}</tableParts>` : ""}${xmlExtensoes(guardado, [...volta.extensoes, ...(volta.comoVeio ? [] : xmlDinamica(aba))], new Set((aba.condicionais ?? []).flatMap((r) => r.detalhes ?? [])))}</worksheet>`;
}

function xmlCenarios(aba: Aba): string {
  if (!aba.cenarios?.length) return "";
  return `<scenarios current="0">${aba.cenarios.map((c) => `<scenario name="${escaparXml(c.nome.slice(0, 255))}" locked="1" count="${c.celulas.length}"${c.comentario ? ` comment="${escaparXml(c.comentario.slice(0, 255))}"` : ""}>${c.celulas.map((x) => `<inputCells r="${x.ref}" val="${escaparXml(x.valor)}"/>`).join("")}</scenario>`).join("")}</scenarios>`;
}

/** Marca da tabela de dados, na primeira célula dos resultados. */
function xmlTabelaDeDados(t: TabelaDeDados): string {
  const duas = !!t.linha && !!t.coluna;
  return `<f t="dataTable" ref="${t.ref}" dt2D="${duas ? 1 : 0}" dtr="${t.linha ? 1 : 0}" r1="${t.linha ?? t.coluna}"${duas ? ` r2="${t.coluna}"` : ""}/>`;
}

/** Células do canto de cima de cada lado da divisão. */
function cantoDaDivisao(aba: Aba, d: Divisao): { cima: string; baixo: string } {
  const ref = (x: number, y: number): string => {
    const a = ancoraDePosicao(aba, x, y);
    return `${indiceParaColuna(a.c)}${a.l + 1}`;
  };
  return { cima: ref(d.x ? d.sx : d.dx, d.y ? d.sy : d.dy), baixo: ref(d.dx, d.dy) };
}

/** Divisão que rola: medida em 1/20 de ponto, contando os cabeçalhos (como o Excel grava). */
function xmlDivisao(aba: Aba, d: Divisao): string {
  const x = d.x ? ` xSplit="${Math.round(d.x * 15) + CABECALHO_X}"` : "";
  const y = d.y ? ` ySplit="${Math.round(d.y * 15) + CABECALHO_Y}"` : "";
  return `<pane${x}${y} topLeftCell="${cantoDaDivisao(aba, d).baixo}" activePane="${d.x && d.y ? "bottomRight" : d.y ? "bottomLeft" : "topRight"}"/>`;
}

/** A definição da tabela dinâmica do U2, numa extensão que os outros programas ignoram. */
const xmlDinamica = (aba: Aba): string[] => (aba.dinamica ? [`<ext uri="${URI_DINAMICA}" xmlns:u2="urn:u2-sheet:dinamica"><u2:dinamica def="${escaparXml(definicaoParaTexto(aba.dinamica))}"/></ext>`] : []);

function xmlFiltro(aba: Aba): string {
  const f = aba.filtro;
  // filtro de tabela: vai dentro do arquivo da tabela, não da aba
  if (!f || (f.tabela && aba.tabelas?.some((t) => t.nome === f.tabela))) return "";
  const i = f.intervalo;
  return `<autoFilter ref="${indiceParaColuna(i.c1)}${i.l1 + 1}:${indiceParaColuna(i.c2)}${i.l2 + 1}">${xmlColunasDoFiltro(f, i.c1)}</autoFilter>`;
}

const UMA = { filas: 1, cols: 1 };

/** Fórmula que o Excel 365 deve abrir como dinâmica (se espalha), não como Ctrl+Shift+Enter. */
const ehDinamica = (cel: Celula): boolean =>
  cel.formula !== undefined && !cel.matriz && (cel.derrame !== undefined || (!!cel.dinamica && (cel.valor === "#SPILL!" || precisaDeMarcaDinamica(cel.formula))));

/** metadata.xml com imagens na célula (XLRICHVALUE) e, se houver, as matrizes dinâmicas (XLDAPR, tipo 1). */
function xmlMetadados(comDinamicas: boolean, pt: { metadataType: string; futureMetadata: string; valueMetadata: string }): string {
  const tipoDinamico = XML_METADADOS.match(/<metadataType name="XLDAPR"[^>]*\/>/)![0];
  const futuroDinamico = XML_METADADOS.match(/<futureMetadata name="XLDAPR"[\s\S]*?<\/futureMetadata>/)![0];
  const celulas = XML_METADADOS.match(/<cellMetadata[\s\S]*?<\/cellMetadata>/)![0];
  const tipos = comDinamicas ? [tipoDinamico, pt.metadataType] : [pt.metadataType];
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><metadata ${NS} xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray" xmlns:xlrd="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata"><metadataTypes count="${tipos.length}">${tipos.join("")}</metadataTypes>${comDinamicas ? futuroDinamico : ""}${pt.futureMetadata}${comDinamicas ? celulas : ""}${pt.valueMetadata}</metadata>`;
}

/** O que o `cm="1"` das células dinâmicas quer dizer: "matriz dinâmica" (XLDAPR), como o Excel 365 grava. */
const XML_METADADOS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><metadata ${NS} xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>`;

/** Gera os bytes de um .xlsx. */
export function escreverXlsx(p: Planilha): Uint8Array {
  const compartilhadas = new Map<string, number>();
  const lista: string[] = [];
  const abas = p.abas.length ? p.abas : [];
  const arquivos: Record<string, Uint8Array> = {};
  const extras: string[] = [];
  let nGraficos = 0;
  let nDesenhos = 0;
  let nTabelas = 0;
  let nNotas = 0;
  const dev = new Devolucao(p, arquivos, extras);
  const dxfs = new Pool(p.guardado?.dxfs);
  const midias = new Set<string>();
  let nImagens = 0;
  const imagensCel = new GravadorDeImagens();
  // pessoas dos comentários em conversa (uma lista para o arquivo todo)
  const pessoas = new Map<string, string>();
  const idPessoa = (nome: string): string => {
    if (!pessoas.has(nome)) pessoas.set(nome, novoGuid());
    return pessoas.get(nome)!;
  };
  const rel = (id: number, tipo: string, alvo: string): string => `<Relationship Id="rId${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${tipo}" Target="${alvo}"/>`;
  const relacoes = (xs: string[]): Uint8Array => strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${xs.join("")}</Relationships>`);
  /** Tabelas dinâmicas gravadas também como as do Excel (o número de cada cache). */
  const caches: number[] = [];
  abas.forEach((a, i) => {
    const folha = `xl/worksheets/sheet${i + 1}.xml`;
    // gráfico ligado a partes que não vieram junto (colado de outro arquivo): é gerado de novo
    const relsFormas: string[] = [];
    const desenho = `xl/drawings/drawing${nDesenhos + 1}.xml`;
    const objetos = [...(a.imagens ?? []).map((x) => (x.quadro ? { ...x, quadro: dev.resolver(x.quadro, desenho, relsFormas) ?? undefined } : x)), ...(a.graficos ?? []).map((g) => (!g.xmlOriginal || dev.serve(g.xmlOriginal) ? g : { ...g, xmlOriginal: undefined }))];
    const regras = xmlCondicionais(a.condicionais ?? [], (m) => `${indiceParaColuna(m.c1)}${m.l1 + 1}:${indiceParaColuna(m.c2)}${m.l2 + 1}`, (x) => dxfs.id(x), barrasComDetalhes(a.preservado));
    const relsAba: string[] = [];
    const idsTabelas: string[] = [];
    const formas = a.preservado?.formas ?? [];
    const temDesenho = objetos.length > 0 || formas.length > 0;
    let proximo = temDesenho ? 2 : 1;
    const ref = (m: { l1: number; c1: number; l2: number; c2: number }): string => `${indiceParaColuna(m.c1)}${m.l1 + 1}:${indiceParaColuna(m.c2)}${m.l2 + 1}`;
    for (const t of a.tabelas ?? []) {
      const n = ++nTabelas;
      // a consulta cita as colunas pelo número: só continua ligada se forem as mesmas
      const antes = t.guardada?.colunas ?? [];
      const relsTabela: string[] = [];
      const mesmas = colunasGuardadas(a, t).map((c) => c.id).sort((x, y) => x - y).join() === antes.map((c) => c.id).sort((x, y) => x - y).join();
      const consulta = t.guardada?.consulta && mesmas ? dev.ligar(t.guardada.consulta, `xl/tables/table${n}.xml`, relsTabela) : null;
      if (consulta) arquivos[`xl/tables/_rels/table${n}.xml.rels`] = relacoes(relsTabela);
      arquivos[`xl/tables/table${n}.xml`] = strToU8(xmlTabela(a, t, dev.idDaTabela(t), ref, !!consulta));
      extras.push(`<Override PartName="/xl/tables/table${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>`);
      const id = proximo++;
      relsAba.push(rel(id, "table", `../tables/table${n}.xml`));
      idsTabelas.push(`rId${id}`);
    }
    const guardados = a.preservado?.guardados;
    const comoVieram = dev.dinamicasDe(a);
    for (const d of comoVieram) dev.ligar(d.ficha, folha, relsAba);
    for (const f of guardados?.soltas ?? []) dev.ligar(f, folha, relsAba);
    const nativa = comoVieram.length ? null : dinamicaNativa(p, a, caches.length + dev.primeiroCache, caches.length + 1);
    if (nativa) {
      const n = caches.length + 1;
      caches.push(n);
      arquivos[`xl/pivotCache/pivotCacheDefinition${n}.xml`] = strToU8(nativa.cache);
      arquivos[`xl/pivotCache/pivotCacheRecords${n}.xml`] = strToU8(nativa.registros);
      arquivos[`xl/pivotCache/_rels/pivotCacheDefinition${n}.xml.rels`] = relacoes([rel(1, "pivotCacheRecords", `pivotCacheRecords${n}.xml`)]);
      arquivos[`xl/pivotTables/pivotTable${n}.xml`] = strToU8(nativa.tabela);
      arquivos[`xl/pivotTables/_rels/pivotTable${n}.xml.rels`] = relacoes([rel(1, "pivotCacheDefinition", `../pivotCache/pivotCacheDefinition${n}.xml`)]);
      extras.push(`<Override PartName="/xl/pivotCache/pivotCacheDefinition${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>`, `<Override PartName="/xl/pivotCache/pivotCacheRecords${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"/>`, `<Override PartName="/xl/pivotTables/pivotTable${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/>`);
      relsAba.push(rel(proximo++, "pivotTable", `../pivotTables/pivotTable${n}.xml`));
    }
    const links = xmlLinks(a.links ?? new Map(), proximo);
    proximo += links.rels.length;
    relsAba.push(...links.rels);
    let idVml: string | null = null;
    if (a.comentarios?.size) {
      const n = ++nNotas;
      // conversas: a parte nova (threadedComments) e, junto, a versão antiga que os outros programas leem
      let idsConversas = new Map<string, string>();
      if ([...a.comentarios.values()].some((x) => x.conversa)) {
        const t = xmlConversas(a.comentarios, idPessoa);
        idsConversas = t.ids;
        arquivos[`xl/threadedComments/threadedComment${n}.xml`] = strToU8(t.xml);
        extras.push(`<Override PartName="/xl/threadedComments/threadedComment${n}.xml" ContentType="application/vnd.ms-excel.threadedcomments+xml"/>`);
        relsAba.push(`<Relationship Id="rId${proximo++}" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment${n}.xml"/>`);
      }
      arquivos[`xl/comments${n}.xml`] = strToU8(xmlComentarios(a.comentarios, idsConversas));
      extras.push(`<Override PartName="/xl/comments${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>`);
      relsAba.push(rel(proximo++, "comments", `../comments${n}.xml`));
    }
    // notas e controles dividem o mesmo desenho VML (o Excel só aceita um por aba)
    const nComuns = (a.comentarios?.size ?? 0) + (a.controles?.length ?? 0);
    const relsVml: string[] = [];
    const objs = dev.objetosDe(a, i + 1, nComuns + 1, folha, relsAba, `xl/drawings/vmlDrawing${i + 1}.vml`, relsVml);
    if (nComuns || objs.vml) {
      const n = i + 1;
      arquivos[`xl/drawings/vmlDrawing${n}.vml`] = strToU8(xmlVmlDasNotas(a.comentarios ?? new Map(), n, (objs.vml ? objs.tipos.filter((t) => !(a.controles?.length && /\bid="_x0000_t201"/.test(t))).join("") : "") + vmlDosControles(a, n, (a.comentarios?.size ?? 0) + 1) + objs.vml));
      if (relsVml.length) arquivos[`xl/drawings/_rels/vmlDrawing${n}.vml.rels`] = relacoes(relsVml);
      midias.add('<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>');
      idVml = `rId${proximo}`;
      relsAba.push(rel(proximo++, "vmlDrawing", `../drawings/vmlDrawing${n}.vml`));
    }
    let idFundo: string | null = null;
    if (a.fundoImagem) {
      const extensao = EXTENSOES[a.fundoImagem.mime] ?? "bin";
      midias.add(`<Default Extension="${extensao}" ContentType="${extensao === "bin" ? "application/octet-stream" : a.fundoImagem.mime}"/>`);
      const nome = `image${++nImagens}.${extensao}`;
      arquivos[`xl/media/${nome}`] = a.fundoImagem.dados;
      idFundo = `rId${proximo}`;
      relsAba.push(rel(proximo++, "image", `../media/${nome}`));
    }
    const cabecalho = guardados?.cabecalhoVml ? dev.ligar(guardados.cabecalhoVml, folha, relsAba) : null;
    const volta = {
      extensoes: dev.extensoesDe(a, folha, relsAba),
      cabecalho: cabecalho ? `<legacyDrawingHF r:id="${cabecalho}"/>` : "",
      comoVeio: comoVieram.length > 0,
      incorporados: objs.incorporados, controles: objs.controles,
      propriedades: (guardados?.propriedades && dev.resolver(guardados.propriedades, folha, relsAba)) || "",
    };
    arquivos[folha] = strToU8(xmlAba(a, compartilhadas, lista, temDesenho, regras, idsTabelas, links.xml, idVml, imagensCel, idFundo, volta));
    if (!temDesenho) {
      if (relsAba.length) arquivos[`xl/worksheets/_rels/sheet${i + 1}.xml.rels`] = relacoes(relsAba);
      return;
    }
    const d = ++nDesenhos;
    arquivos[desenho] = strToU8(xmlDoDesenho(a, objetos, dev.formasDe(formas, desenho, relsFormas)));
    extras.push(`<Override PartName="/xl/drawings/drawing${d}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`);
    arquivos[`xl/worksheets/_rels/sheet${i + 1}.xml.rels`] = relacoes([rel(1, "drawing", `../drawings/drawing${d}.xml`), ...relsAba]);
    const rels = objetos.map((g, k) => {
      if (g.tipo === "imagem") {
        const extensao = EXTENSOES[g.mime] ?? "bin";
        midias.add(`<Default Extension="${extensao}" ContentType="${extensao === "bin" ? "application/octet-stream" : g.mime}"/>`);
        const nome = `image${++nImagens}.${extensao}`;
        arquivos[`xl/media/${nome}`] = g.dados;
        return rel(k + 1, "image", `../media/${nome}`);
      }
      const n = ++nGraficos;
      const relsGrafico: string[] = [];
      const parte = `xl/charts/chart${voltaComoVeio(g) ? "Ex" : ""}${n}.xml`;
      const gravar = (xml: string): void => {
        arquivos[parte] = strToU8(dev.resolver(xml, parte, relsGrafico) ?? xml);
        if (xml === g.xmlOriginal) for (const f of g.anexos ?? []) dev.ligar(f, parte, relsGrafico);
        if (relsGrafico.length) arquivos[`xl/charts/_rels/${parte.slice(10)}.rels`] = relacoes(relsGrafico);
      };
      if (voltaComoVeio(g)) {
        gravar(g.xmlOriginal!);
        extras.push(`<Override PartName="/xl/charts/chartEx${n}.xml" ContentType="${MIME_CHARTEX}"/>`);
        return rel(k + 1, "chart", `../charts/chartEx${n}.xml`).replace(/Type="[^"]*"/, `Type="${REL_CHARTEX}"`);
      }
      gravar(xmlDoGrafico(g, dadosDoGrafico(p, i, g)));
      extras.push(`<Override PartName="/xl/charts/chart${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`);
      return rel(k + 1, "chart", `../charts/chart${n}.xml`);
    });
    arquivos[`xl/drawings/_rels/drawing${d}.xml.rels`] = relacoes([...rels, ...relsFormas]);
  });
  const sst = lista.map((si) => `<si>${si}</si>`).join("");
  arquivos["xl/sharedStrings.xml"] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst ${NS} count="${lista.length}" uniqueCount="${lista.length}">${sst}</sst>`);
  const numeros = new Map<string, number>();
  arquivos["xl/styles.xml"] = strToU8(xmlEstilos(p.estilos, dxfs.itens, { formatos: dev.formatos, numeros, tabelas: p.guardado?.estilosDeTabela ?? "", extensoes: p.guardado?.extensoesDeEstilo ?? [] }));
  const relsPasta: string[] = [];
  const relsRaiz: string[] = [];
  const folhas = dev.listaDeAbas(p, abas, relsPasta);
  const daPasta = dev.daPasta(relsPasta);
  dev.daRaiz(relsRaiz);
  dev.acertarFormatos((f) => numeros.get(f) ?? 0);
  if (p.temaXml) {
    arquivos["xl/theme/theme1.xml"] = strToU8(p.temaXml);
    extras.push('<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>');
  }
  if (pessoas.size) {
    arquivos["xl/persons/person.xml"] = strToU8(xmlPessoas(pessoas));
    extras.push('<Override PartName="/xl/persons/person.xml" ContentType="application/vnd.ms-excel.person+xml"/>');
  }
  const comDinamicas = abas.some((a) => [...a.celulas.values()].some(ehDinamica));
  const comImagens = !imagensCel.vazio;
  if (comImagens) {
    const pt = imagensCel.partes(comDinamicas ? 2 : 1);
    Object.assign(arquivos, pt.arquivos);
    for (const m of pt.extensoes) midias.add(m);
    extras.push(...pt.tiposConteudo);
    arquivos["xl/metadata.xml"] = strToU8(xmlMetadados(comDinamicas, pt));
  } else if (comDinamicas) arquivos["xl/metadata.xml"] = strToU8(XML_METADADOS);
  if (comDinamicas || comImagens) extras.push('<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>');
  arquivos["xl/workbook.xml"] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook ${NS} ${NS_R}>${p.compartilhamento ?? ""}${p.macros?.codigoPasta ? `<workbookPr codeName="${escaparXml(p.macros.codigoPasta)}"/>` : ""}${p.protecao ?? ""}<bookViews><workbookView/></bookViews><sheets>${folhas.xml}</sheets>${daPasta.vinculos}${xmlNomesDefinidos(p, abas, folhas.posicoes)}${p.calculoManual ? '<calcPr calcId="191029" calcMode="manual"/>' : ""}${xmlVistasDaPasta(p, abas)}${caches.length || daPasta.caches ? `<pivotCaches>${daPasta.caches}${caches.map((n) => `<pivotCache cacheId="${n + dev.primeiroCache - 1}" r:id="rId${abas.length + 20 + n}"/>`).join("")}</pivotCaches>` : ""}${daPasta.extensoes}</workbook>`);
  arquivos["xl/_rels/workbook.xml.rels"] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${abas.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join("")}<Relationship Id="rId${abas.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId${abas.length + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>${p.temaXml ? `<Relationship Id="rId${abas.length + 3}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>` : ""}${pessoas.size ? `<Relationship Id="rId${abas.length + 4}" Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="persons/person.xml"/>` : ""}${comDinamicas || comImagens ? `<Relationship Id="rId${abas.length + 5}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>` : ""}${comImagens ? RELS_DO_WORKBOOK.map(([t, alvo], k) => `<Relationship Id="rId${abas.length + 6 + k}" Type="${t}" Target="${alvo}"/>`).join("") : ""}${p.macros ? `<Relationship Id="rId${abas.length + 10}" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>` : ""}${caches.map((n) => `<Relationship Id="rId${abas.length + 20 + n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition${n}.xml"/>`).join("")}${relsPasta.join("")}</Relationships>`);
  if (p.estilos.some((e) => e.caixa)) {
    arquivos["xl/featurePropertyBag/featurePropertyBag.xml"] = strToU8(XML_CAIXA);
    extras.push('<Override PartName="/xl/featurePropertyBag/featurePropertyBag.xml" ContentType="application/vnd.ms-excel.featurepropertybag+xml"/>');
    const rels = "xl/_rels/workbook.xml.rels";
    arquivos[rels] = strToU8(strFromU8(arquivos[rels]!).replace("</Relationships>", '<Relationship Id="rIdCaixa" Type="http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag" Target="featurePropertyBag/featurePropertyBag.xml"/></Relationships>'));
  }
  // macros do próprio U2: uma parte XML à parte, que o Excel não usa e conserva
  if (p.macrosProprias?.length) {
    arquivos["customXml/item1.xml"] = strToU8(xmlDasMacros(p.macrosProprias));
    arquivos["customXml/itemProps1.xml"] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="no"?><ds:datastoreItem ds:itemID="{7C1E6B0A-5B0F-4B57-9E0B-6A2D3C5E8F21}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="${NS_MACROS}"/></ds:schemaRefs></ds:datastoreItem>`);
    arquivos["customXml/_rels/item1.xml.rels"] = strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps1.xml"/></Relationships>');
    extras.push('<Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>');
    const rels = "xl/_rels/workbook.xml.rels";
    arquivos[rels] = strToU8(strFromU8(arquivos[rels]!).replace("</Relationships>", '<Relationship Id="rIdMacros" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/></Relationships>'));
  }
  // macros: o arquivo de VBA volta intacto (e a assinatura digital, se havia), e a pasta vira "habilitada para macro"
  if (p.macros) {
    arquivos["xl/vbaProject.bin"] = p.macros.vba;
    // Override (e não Default): uma imagem .bin desconhecida não pode brigar com o tipo do VBA
    extras.push('<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>');
    if (p.macros.assinatura) {
      arquivos["xl/vbaProjectSignature.bin"] = p.macros.assinatura;
      arquivos["xl/_rels/vbaProject.bin.rels"] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature" Target="vbaProjectSignature.bin"/></Relationships>`);
      extras.push('<Override PartName="/xl/vbaProjectSignature.bin" ContentType="application/vnd.ms-office.vbaProjectSignature"/>');
    }
  }
  arquivos["_rels/.rels"] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>${relsRaiz.join("")}</Relationships>`);
  arquivos["[Content_Types].xml"] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${[...midias].join("")}<Override PartName="/xl/workbook.xml" ContentType="${p.macros ? "application/vnd.ms-excel.sheet.macroEnabled.main+xml" : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"}"/>${abas.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("")}<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>${extras.join("")}</Types>`);
  return zipSync(arquivos);
}

/** "Ajustar para N páginas": o que foi escolhido no U2 (uma de largura) ou, sem isso, o que veio no arquivo. */
function ajusteDePagina(aba: Aba): { largura: number; altura: number } | null {
  const doArquivo = aba.preservado?.ajustePagina;
  if (aba.impressao?.ajustarLargura) return { largura: 1, altura: doArquivo?.altura ?? 0 };
  // largura 1 e o ajuste desligado: foi desligado aqui
  return doArquivo && doArquivo.largura !== 1 ? doArquivo : null;
}

/** Opções, margens, papel, cabeçalho, rodapé e quebras (só o que a aba tiver). */
function xmlPagina(aba: Aba): string {
  const cfg = aba.impressao ?? {};
  const guardado = aba.preservado;
  const ajuste = ajusteDePagina(aba);
  const escala = ajuste ? undefined : guardado?.escala;
  let pagina = "";
  if (cfg.paisagem || ajuste || escala || cfg.margens || cfg.papel || cfg.cabecalho || cfg.rodape || cfg.primeiraDiferente || cfg.paresDiferentes) {
    const m = cfg.margens ?? { esq: 0.7, dir: 0.7, cima: 0.75, baixo: 0.75 };
    const ps = [escala ? ` scale="${escala}"` : "", ajuste ? ` fitToWidth="${ajuste.largura}" fitToHeight="${ajuste.altura}"` : "", cfg.paisagem ? ' orientation="landscape"' : ""].join("");
    pagina = `<pageMargins left="${m.esq}" right="${m.dir}" top="${m.cima}" bottom="${m.baixo}" header="0.3" footer="0.3"/>${ps || cfg.papel ? `<pageSetup paperSize="${PAPEIS[cfg.papel ?? PAPEL_PADRAO].codigo}"${ps}/>` : ""}${xmlCabecalhoRodape(cfg)}`;
  }
  return (guardado?.opcoesImpressao ?? "") + pagina + xmlQuebras(guardado);
}

/** `headerFooter`: ímpares (odd), pares (even) e primeira página (first), na ordem que o Excel exige. */
function xmlCabecalhoRodape(cfg: NonNullable<Aba["impressao"]>): string {
  const t = (tag: string, v: string | undefined): string => (v ? `<${tag}>${escaparXml(v)}</${tag}>` : "");
  const corpo = t("oddHeader", cfg.cabecalho) + t("oddFooter", cfg.rodape) + (cfg.paresDiferentes ? t("evenHeader", cfg.cabecalhoPar) + t("evenFooter", cfg.rodapePar) : "") + (cfg.primeiraDiferente ? t("firstHeader", cfg.cabecalhoPrimeira) + t("firstFooter", cfg.rodapePrimeira) : "");
  if (!corpo && !cfg.primeiraDiferente && !cfg.paresDiferentes) return "";
  return `<headerFooter${cfg.paresDiferentes ? ' differentOddEven="1"' : ""}${cfg.primeiraDiferente ? ' differentFirst="1"' : ""}>${corpo}</headerFooter>`;
}

/** Nomes definidos; a área de impressão e as linhas repetidas também viram nomes do workbook. */
function xmlNomesDefinidos(p: Planilha, abas: Aba[], posicoes: number[]): string {
  const nomes: string[] = [];
  const nomeXml = (n: { nome: string; ref: string }, local?: number): string => `<definedName name="${escaparXml(n.nome)}"${local === undefined ? "" : ` localSheetId="${local}"`}>${escaparXml(n.ref)}</definedName>`;
  for (const n of p.nomes ?? []) nomes.push(nomeXml(n));
  abas.forEach((a, k) => {
    const i = posicoes[k]!;
    for (const n of a.nomes ?? []) nomes.push(nomeXml(n, i));
    nomes.push(...nomesDasVistas(a, i));
    const cfg = a.impressao;
    if (!cfg) return;
    const aba = `'${a.nome.slice(0, 31).replace(/'/g, "''")}'`;
    if (cfg.area) {
      const r = cfg.area;
      nomes.push(`<definedName name="_xlnm.Print_Area" localSheetId="${i}">${escaparXml(`${aba}!$${indiceParaColuna(r.c1)}$${r.l1 + 1}:$${indiceParaColuna(r.c2)}$${r.l2 + 1}`)}</definedName>`);
    }
    if (cfg.repetirLinhas) {
      nomes.push(`<definedName name="_xlnm.Print_Titles" localSheetId="${i}">${escaparXml(`${aba}!$${cfg.repetirLinhas.l1 + 1}:$${cfg.repetirLinhas.l2 + 1}`)}</definedName>`);
    }
  });
  return nomes.length ? `<definedNames>${nomes.join("")}</definedNames>` : "";
}

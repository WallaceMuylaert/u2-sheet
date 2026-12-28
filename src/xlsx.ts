import { lerControles } from "./controles";
import { lerXmlDasMacros } from "./macros";
import { ajustarDiagrama } from "./formasEditar";
import { nomeDoPronto } from "./estilosPadrao";
import { strFromU8, unzipSync } from "fflate";
import { lerImagensNaCelula, type ImagemNaCelula } from "./imagemNaCelula";
import { PAPEL_PADRAO, papelDoCodigo } from "./papel";
import { ancoraDePosicao, CABECALHO_X, CABECALHO_Y, posicaoAbsoluta } from "./grafico";
import { lerCondicionais, lerDxfs } from "./condicionalXlsx";
import { lerValidacoes } from "./validacao";
import { caminhoDasRelacoes, lerDesenhosDaAba, lerFundoDaAba, relacoes } from "./leitorGraficos";
import { lerTabela } from "./tabela";
import { lerComentarios, lerConversas, lerLinks, lerPessoas } from "./notas";
import { lerTema, resolverCor, type CorXml } from "./cores";
import { chave, marcarDerrames, LIMITE_DE_CELULAS, type Filtro, type NomeDefinido, type Aba, type Borda, type Celula, type ConfigImpressao, type Estilo, type Flutuante, type Planilha, type TextoRico, type Valor } from "./model";
import { FORMATOS_EMBUTIDOS, PT_BR, formatarValor, type Regiao } from "./numfmt";
import { completarVistas, ehNomeDeVista, lerVistasDaAba } from "./vistas";
import { attr, decodificar, els, primeiro, textoT, type El } from "./xml";
import { copiarFormula, ehMatrizDinamica } from "./formulas";
import { lerColunasDoFiltro } from "./filtro";
import { calcularDinamica, definicaoDeTexto, type CampoDinamico, type DefinicaoDinamica, type ValorDinamico } from "./dinamica";
import { lerDinamicaDaAba, type DinamicaLida } from "./dinamicaLer";
import { semEquivalenteNativo } from "./dinamicaNativa";
import { extensoesDaAba, guardarPreservado, lerPreservado } from "./preservar";

export interface OpcoesLeitura {
  regiao?: Regiao;
  /** Teto de células lidas por aba, para não travar o navegador com arquivo gigante. */
  maxCelulas?: number;
}

export const ESTILO_PADRAO: Estilo = {
  negrito: false, italico: false, sublinhado: false, tachado: false,
  fonte: "Calibri", tamanho: 11, cor: "#000000", corAutomatica: true, fundo: null,
  alinhamentoH: "general", alinhamentoV: "bottom", quebra: false, formato: "General", bordas: {},
};

const PX_POR_PONTO = 96 / 72;

function corDe(e: El | undefined, tema: string[]): string | null {
  if (!e) return null;
  const c: CorXml = { rgb: attr(e, "rgb"), theme: attr(e, "theme"), indexed: attr(e, "indexed"), tint: attr(e, "tint") };
  return resolverCor(c, tema);
}

function lerBorda(xml: string, lado: string, tema: string[]): Borda | undefined {
  const e = primeiro(xml, lado);
  const estilo = attr(e, "style");
  if (!e || !estilo) return undefined;
  return { estilo, cor: corDe(primeiro(e.miolo, "color"), tema) ?? "#000000" };
}

function lerEstilos(xml: string | null, tema: string[]): Estilo[] {
  if (!xml) return [ESTILO_PADRAO];
  const personalizados = new Map<number, string>();
  for (const nf of els(xml, "numFmt")) personalizados.set(Number(attr(nf, "numFmtId")), attr(nf, "formatCode") ?? "General");

  const fontes = els(primeiro(xml, "fonts")?.miolo ?? "", "font").map((f) => ({
    negrito: /<(?:\w+:)?b(\s[^>]*)?\/?>/.test(f.miolo) && !/<(?:\w+:)?b\s[^>]*val="0"/.test(f.miolo),
    italico: /<(?:\w+:)?i(\s[^>]*)?\/?>/.test(f.miolo) && !/<(?:\w+:)?i\s[^>]*val="0"/.test(f.miolo),
    sublinhado: /<(?:\w+:)?u[\s/>]/.test(f.miolo),
    sublinhadoDuplo: /^double/.test(attr(primeiro(f.miolo, "u"), "val") ?? ""),
    posicao: ({ superscript: "sobrescrito", subscript: "subscrito" } as const)[attr(primeiro(f.miolo, "vertAlign"), "val") ?? ""],
    tachado: /<(?:\w+:)?strike[\s/>]/.test(f.miolo),
    tamanho: Number(attr(primeiro(f.miolo, "sz"), "val") ?? 11),
    nome: attr(primeiro(f.miolo, "name"), "val") ?? "Calibri",
    cor: corDe(primeiro(f.miolo, "color"), tema),
    // "Texto 1" do tema (ou cor automática) é a cor padrão: o tema claro/escuro é quem decide.
    automatica: ((c) => !c || attr(c, "auto") === "1" || (attr(c, "theme") === "1" && !attr(c, "tint")))(primeiro(f.miolo, "color")),
  }));

  const fundos = els(primeiro(xml, "fills")?.miolo ?? "", "fill").map((f) => {
    const padrao = primeiro(f.miolo, "patternFill");
    if (!padrao || attr(padrao, "patternType") === "none" || attr(padrao, "patternType") === null) return null;
    return corDe(primeiro(padrao.miolo, "fgColor"), tema) ?? (attr(padrao, "patternType") === "solid" ? "#FFFFFF" : null);
  });

  const bordas = els(primeiro(xml, "borders")?.miolo ?? "", "border").map((b) => ({
    esq: lerBorda(b.miolo, "left", tema) ?? lerBorda(b.miolo, "start", tema),
    dir: lerBorda(b.miolo, "right", tema) ?? lerBorda(b.miolo, "end", tema),
    cima: lerBorda(b.miolo, "top", tema),
    baixo: lerBorda(b.miolo, "bottom", tema),
  }));

  const xfs = els(primeiro(xml, "cellXfs")?.miolo ?? "", "xf");
  if (xfs.length === 0) return [ESTILO_PADRAO];
  // estilos de célula com nome (cellStyles): xfId -> nome e builtinId
  const nomesDeEstilo = new Map<number, { nome: string; id?: number }>();
  for (const cs of els(primeiro(xml, "cellStyles")?.miolo ?? "", "cellStyle")) {
    const xfId = Number(attr(cs, "xfId") ?? -1);
    const bi = attr(cs, "builtinId");
    const nome = attr(cs, "name") ?? "";
    if (xfId > 0 && nome && bi !== "0") nomesDeEstilo.set(xfId, bi === null ? { nome } : { nome, id: Number(bi) });
  }
  return xfs.map((xf) => {
    const fonte = fontes[Number(attr(xf, "fontId") ?? 0)];
    const id = Number(attr(xf, "numFmtId") ?? 0);
    const al = primeiro(xf.miolo, "alignment");
    const h = attr(al, "horizontal");
    const v = attr(al, "vertical");
    const b: { esq?: Borda | undefined; dir?: Borda | undefined; cima?: Borda | undefined; baixo?: Borda | undefined } = bordas[Number(attr(xf, "borderId") ?? 0)] ?? {};
    const est: Estilo = {
      negrito: fonte?.negrito ?? false,
      italico: fonte?.italico ?? false,
      sublinhado: fonte?.sublinhado ?? false,
      tachado: fonte?.tachado ?? false,
      fonte: fonte?.nome ?? "Calibri",
      tamanho: fonte?.tamanho ?? 11,
      cor: fonte?.cor ?? "#000000",
      corAutomatica: fonte?.automatica ?? true,
      fundo: fundos[Number(attr(xf, "fillId") ?? 0)] ?? null,
      alinhamentoH: h === "left" || h === "center" || h === "right" || h === "justify" || h === "fill" ? h : h === "centerContinuous" ? "center" : "general",
      alinhamentoV: v === "top" ? "top" : v === "center" ? "center" : "bottom",
      quebra: attr(al, "wrapText") === "1" || attr(al, "wrapText") === "true",
      formato: personalizados.get(id) ?? FORMATOS_EMBUTIDOS[id] ?? "General",
      bordas: {},
    };
    if (fonte?.sublinhadoDuplo) est.sublinhadoDuplo = true;
    if (fonte?.posicao) est.posicao = fonte.posicao;
    if (b.esq) est.bordas.esq = b.esq;
    if (b.dir) est.bordas.dir = b.dir;
    if (b.cima) est.bordas.cima = b.cima;
    if (b.baixo) est.bordas.baixo = b.baixo;
    const recuo = Math.min(15, Math.trunc(Number(attr(al, "indent") ?? 0)));
    if (recuo > 0) est.recuo = recuo;
    const rot = Number(attr(al, "textRotation") ?? 0);
    // no arquivo: 1 a 90 sobe, 91 a 180 desce (graus - 90), 255 empilha
    if (rot === 255) est.rotacao = 255;
    else if (rot >= 1 && rot <= 90) est.rotacao = rot;
    else if (rot >= 91 && rot <= 180) est.rotacao = 90 - rot;
    const nomeado = nomesDeEstilo.get(Number(attr(xf, "xfId") ?? 0));
    if (nomeado) {
      est.nomeEstilo = (nomeado.id !== undefined ? nomeDoPronto(nomeado.id) : null) ?? nomeado.nome;
      if (nomeado.id !== undefined) est.idEstilo = nomeado.id;
    }
    const prot = primeiro(xf.miolo, "protection");
    if (["0", "false"].includes(attr(prot, "locked") ?? "")) est.bloqueada = false;
    if (["1", "true"].includes(attr(prot, "hidden") ?? "")) est.formulaOculta = true;
    if (/<(?:\w+:)?xfComplement[\s/>]/.test(xf.miolo)) est.caixa = true;
    return est;
  });
}

export function colunaParaIndice(letras: string): number {
  let n = 0;
  for (const c of letras.toUpperCase()) n = n * 26 + (c.charCodeAt(0) - 64);
  return n - 1;
}

export function indiceParaColuna(i: number): string {
  let s = "";
  let n = i + 1;
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function lerReferencia(ref: string): { l: number; c: number } {
  const m = /^([A-Za-z]+)(\d+)$/.exec(ref.replace(/\$/g, ""));
  if (!m) return { l: 0, c: 0 };
  return { l: Number(m[2]) - 1, c: colunaParaIndice(m[1]!) };
}

export function larguraPx(w: number): number {
  return Math.trunc(((256 * w + Math.trunc(128 / 7)) / 256) * 7);
}

/** Valor de um atributo sem expressão regular (rápido; os nomes do OOXML aqui não têm prefixo). */
function valorAttr(attrs: string, nome: string): string | null {
  let i = attrs.indexOf(`${nome}="`);
  while (i > 0 && !/\s/.test(attrs[i - 1]!)) i = attrs.indexOf(`${nome}="`, i + 1);
  if (i < 0) return null;
  const ini = i + nome.length + 2;
  const v = attrs.slice(ini, attrs.indexOf('"', ini));
  return v.includes("&") ? decodificar(v) : v;
}

/** Texto de <nome>…</nome> (primeiro), ou null. */
function conteudo(xml: string, nome: string): string | null {
  const i = xml.indexOf(`<${nome}`);
  if (i < 0) return null;
  const fim = xml.indexOf(">", i);
  if (xml[fim - 1] === "/") return "";
  const j = xml.indexOf(`</${nome}>`, fim);
  return j < 0 ? null : xml.slice(fim + 1, j);
}

/** Percorre elementos <tag …>…</tag> (ou <tag …/>) sem expressão regular. `tag` sem prefixo de namespace. */
function* percorrer(xml: string, tag: string): Generator<El> {
  const abre = `<${tag}`;
  const fecha = `</${tag}>`;
  let pos = 0;
  for (;;) {
    let i = xml.indexOf(abre, pos);
    // "<c" também casa com "<col"; exige espaço, ">" ou "/" depois do nome
    while (i >= 0 && !/[\s/>]/.test(xml[i + abre.length] ?? "")) i = xml.indexOf(abre, i + 1);
    if (i < 0) return;
    const fimTag = xml.indexOf(">", i);
    if (fimTag < 0) return;
    if (xml[fimTag - 1] === "/") {
      yield { attrs: xml.slice(i + abre.length, fimTag - 1), miolo: "" };
      pos = fimTag + 1;
    } else {
      const j = xml.indexOf(fecha, fimTag);
      if (j < 0) return;
      yield { attrs: xml.slice(i + abre.length, fimTag), miolo: xml.slice(fimTag + 1, j) };
      pos = j + fecha.length;
    }
  }
}

// arquivos com prefixo (<x:row>) são raros: esses vão pelo caminho antigo, com expressão regular
const linhasDoXml = (dados: string): Iterable<El> => (/<\w+:row[\s>]/.test(dados.slice(0, 2000)) ? els(dados, "row") : percorrer(dados, "row"));
const celulasDoXml = (linha: string): Iterable<El> => (linha.includes(":c ") || linha.includes(":c>") ? els(linha, "c") : percorrer(linha, "c"));

/** O XML da aba sem as células: as buscas de filtro, links, tabelas etc. não precisam varrer milhões de células. */
const VISTAS = /<(?:\w+:)?customSheetViews[\s>][\s\S]*?<\/(?:\w+:)?customSheetViews>/;
function semDadosDaAba(xml: string): string {
  const i = xml.indexOf("<sheetData");
  const j = xml.lastIndexOf("</sheetData>");
  const semCelulas = i < 0 || j < 0 ? xml : `${xml.slice(0, i)}<sheetData/>${xml.slice(j + 12)}`;
  // os modos de exibição repetem painéis, filtro e margens: quem lê a aba não pode pegar os deles (ver vistasDaAba)
  return semCelulas.replace(VISTAS, "");
}

function dadosDaAba(xml: string): string {
  const i = xml.indexOf("<sheetData");
  const j = xml.lastIndexOf("</sheetData>");
  if (i < 0 || j < 0) return "";
  return xml.slice(xml.indexOf(">", i) + 1, j);
}

/** Células vazias só com formato (número, fonte, liberada na proteção) guardadas por aba; o resto delas não faz falta. */
const LIMITE_DE_VAZIAS = 200_000;

/** Texto de um `<si>` ou `<is>`; com partes em formatos diferentes, guarda também o XML, para devolver ao salvar. */
function lerTexto(miolo: string): string | TextoRico {
  const texto = textoT(miolo);
  if (!/<r[\s>]/.test(miolo)) return texto;
  return { texto, xml: miolo.replace(/<rPh[\s\S]*?<\/rPh>/g, "").replace(/<phoneticPr(\s[^>]*)?(\/>|>[\s\S]*?<\/phoneticPr>)/g, "") };
}

interface ContextoDaAba {
  compartilhadas: Array<string | TextoRico>;
  estilos: Estilo[];
  regiao: Regiao;
  maxCelulas: number;
  /** Datas contadas a partir de 1904 (arquivos de Mac antigos). */
  base1904: boolean;
  avisar: (o: string) => void;
  /** Imagens dentro de células, pelo `vm` da célula. */
  imagensVm?: Map<number, ImagemNaCelula>;
}

/** Janela dividida: a medida vem em 1/20 de ponto e conta os cabeçalhos. Só depois de ler larguras e alturas. */
function lerDivisao(aba: Aba, pane: El, cima: string | null): void {
  const px = (k: string, cab: number): number => {
    const n = Number(attr(pane, k) ?? 0);
    return n > 0 && Number.isFinite(n) ? Math.max(8, (n - cab) / 15) : 0;
  };
  const [x, y] = [px("xSplit", CABECALHO_X), px("ySplit", CABECALHO_Y)];
  if (!x && !y) return;
  const canto = (ref: string | null): { x: number; y: number } => posicaoAbsoluta(aba, { ...lerReferencia(ref ?? "A1"), dx: 0, dy: 0 });
  const [a, b] = [canto(cima), canto(attr(pane, "topLeftCell"))];
  aba.dividir = { x, y, sx: x ? a.x : 0, sy: y ? a.y : 0, dx: b.x, dy: b.y };
}

function lerAba(nome: string, xmlCompleto: string, { compartilhadas, estilos, regiao, maxCelulas, base1904, avisar, imagensVm }: ContextoDaAba): Aba {
  const aba: Aba = {
    nome, linhas: 0, colunas: 0, celulas: new Map(), largurasColunas: new Map(), alturasLinhas: new Map(),
    larguraPadrao: 64, alturaPadrao: Math.round(15 * PX_POR_PONTO), mesclagens: [],
    congelarLinhas: 0, congelarColunas: 0, ocultaLinhas: new Set(), ocultaColunas: new Set(), mostrarGrade: true,
  };
  const xml = semDadosDaAba(xmlCompleto);
  const fmt = primeiro(xml, "sheetFormatPr");
  if (attr(fmt, "defaultColWidth")) aba.larguraPadrao = larguraPx(Number(attr(fmt, "defaultColWidth")));
  else if (attr(fmt, "baseColWidth")) aba.larguraPadrao = larguraPx(Number(attr(fmt, "baseColWidth")) + 0.7109375);
  if (attr(fmt, "defaultRowHeight")) aba.alturaPadrao = Math.round(Number(attr(fmt, "defaultRowHeight")) * PX_POR_PONTO);

  const view = primeiro(xml, "sheetView");
  if (attr(view, "showGridLines") === "0" || attr(view, "showGridLines") === "false") aba.mostrarGrade = false;
  if (["1", "true"].includes(attr(view, "rightToLeft") ?? "")) aba.direitaParaEsquerda = true;
  const pane = primeiro(view?.miolo ?? "", "pane");
  if (pane && /^frozen/.test(attr(pane, "state") ?? "")) {
    aba.congelarColunas = Number(attr(pane, "xSplit") ?? 0);
    aba.congelarLinhas = Number(attr(pane, "ySplit") ?? 0);
  }

  for (const col of els(primeiro(xml, "cols")?.miolo ?? "", "col")) {
    const min = Number(attr(col, "min")) - 1;
    const max = Math.min(Number(attr(col, "max")) - 1, min + 2000);
    const w = attr(col, "width");
    const oculta = attr(col, "hidden") === "1" || attr(col, "hidden") === "true";
    const nivelCol = Number(attr(col, "outlineLevel") ?? 0);
    for (let c = min; c <= max; c++) {
      if (w !== null) aba.largurasColunas.set(c, larguraPx(Number(w)));
      if (oculta) aba.ocultaColunas.add(c);
      if (nivelCol >= 1 && nivelCol <= 7) (aba.nivelColunas ??= new Map()).set(c, Math.trunc(nivelCol));
    }
  }

  const preservado = lerPreservado(xml, avisar);
  // tabela dinâmica do U2: a definição vai junto, para continuar podendo atualizar
  const textoDinamica = attr(primeiro(extensoesDaAba(xml), "dinamica"), "def");
  const dinamica = textoDinamica ? definicaoDeTexto(textoDinamica) : null;
  const ehData = base1904 ? estilos.map((e) => /[dmy]/i.test(e.formato.replace(/"[^"]*"|\[[^\]]*\]/g, ""))) : [];
  let vazias = 0;
  let total = 0;
  const dados = dadosDaAba(xmlCompleto);
  // fórmula compartilhada: a 1ª célula traz o texto; as outras só o número do grupo (si)
  const mestres = new Map<string, { formula: string; l: number; c: number }>();
  const lerCelula = (l: number, c: number, attrs: string, miolo: string): boolean => {
    aba.colunas = Math.max(aba.colunas, c + 1);
    const estilo = Number(valorAttr(attrs, "s") ?? 0);
    const tipo = valorAttr(attrs, "t");
    const vBruto = conteudo(miolo, "v") ?? "";
    let valor: Valor = null;
    let erro = false;
    let rico: TextoRico | undefined;
    const texto = (t: string | TextoRico): string => {
      if (typeof t === "string") return t;
      rico = t;
      return t.texto;
    };
    if (tipo === "s") valor = texto(compartilhadas[Number(vBruto)] ?? "");
    else if (tipo === "inlineStr") valor = texto(lerTexto(primeiro(miolo, "is")?.miolo ?? miolo));
    else if (tipo === "b") valor = vBruto === "1";
    else if (tipo === "str") valor = decodificar(vBruto);
    else if (tipo === "e") {
      valor = decodificar(vBruto);
      erro = true;
    } else if (vBruto !== "") valor = Number(vBruto) + (ehData[estilo] ? 1462 : 0);
    let f: string | undefined;
    let derrameLido: { filas: number; cols: number } | undefined;
    const ef = miolo.includes("<f") ? primeiro(miolo, "f") : undefined;
    if (ef) {
      f = ef.miolo ? decodificar(ef.miolo) : undefined;
      if (attr(ef, "t") === "array") {
        const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(attr(ef, "ref") ?? "");
        if (m && f) {
          const filas = Number(m[4]) - Number(m[2]) + 1;
          const cols = colunaParaIndice(m[3]!) - colunaParaIndice(m[1]!) + 1;
          if (filas >= 1 && cols >= 1 && filas * cols > 1 && filas * cols <= 1_000_000) derrameLido = { filas, cols };
        }
      }
      if (attr(ef, "t") === "dataTable") {
        // tabela de dados do Excel: uma célula traz a definição; as outras, só o valor
        const [ref, r1, r2] = [attr(ef, "ref"), attr(ef, "r1"), attr(ef, "r2")];
        const duas = /^(1|true)$/.test(attr(ef, "dt2D") ?? "");
        const naLinha = /^(1|true)$/.test(attr(ef, "dtr") ?? "");
        const celula = /^[A-Z]{1,3}\d{1,7}$/;
        if (ref && /^[A-Z]{1,3}\d{1,7}(:[A-Z]{1,3}\d{1,7})?$/.test(ref) && r1 && celula.test(r1) && (!duas || (r2 && celula.test(r2)))) {
          (aba.tabelasDeDados ??= []).push({ ref, linha: duas || naLinha ? r1 : undefined, coluna: duas ? r2! : naLinha ? undefined : r1 });
        }
        f = undefined;
      }
      if (attr(ef, "t") === "shared") {
        const si = attr(ef, "si") ?? "";
        const m = mestres.get(si);
        if (f) mestres.set(si, { formula: f, l, c });
        else if (m) f = copiarFormula(m.formula, l - m.l, c - m.c);
      }
    }
    const vm = imagensVm?.size ? valorAttr(attrs, "vm") : null;
    const imagem = vm !== null ? imagensVm!.get(Number(vm)) : undefined;
    if (valor === null && !f && !imagem && !aba.celulas.has(chave(l, c)) && !estilos[estilo]?.fundo && !Object.keys(estilos[estilo]?.bordas ?? {}).length) {
      if (estilo && estilos[estilo] && vazias++ < LIMITE_DE_VAZIAS) aba.celulas.set(chave(l, c), { valor: null, texto: "", estilo });
      return true;
    }
    if (++total > maxCelulas) {
      aba.cortada = true;
      return false;
    }
    const cel: Celula = { valor, texto: "", estilo };
    if (erro) cel.erro = true;
    if (imagem) cel.imagem = imagem;
    if (f) cel.formula = f;
    // o Excel 365 marca a fórmula dinâmica com metadados da célula (cm)
    if (f && ef && attr(ef, "t") === "array" && valorAttr(attrs, "cm") !== null) cel.dinamica = true;
    // Ctrl+Shift+Enter numa célula só
    if (f && ef && attr(ef, "t") === "array" && !derrameLido && !cel.dinamica && !ehMatrizDinamica(f)) cel.matriz = { filas: 1, cols: 1 };
    if (derrameLido) {
      cel.derrame = derrameLido;
      // t="array" de uma fórmula que não derrama sozinha: é Ctrl+Shift+Enter, de tamanho fixo
      // o Excel 365 marca a matriz dinâmica com metadados (cm="1"); sem eles, e sem função que derrama, é Ctrl+Shift+Enter
      if (f && valorAttr(attrs, "cm") === null && !ehMatrizDinamica(f)) cel.matriz = { ...derrameLido };
    }
    if (rico) cel.rico = rico;
    cel.texto = erro ? String(valor) : formatarValor(valor, estilos[estilo]?.formato ?? "General", regiao);
    aba.celulas.set(chave(l, c), cel);
    return true;
  };
  let seqLinha = 0;
  // leitura direta (sem expressão regular por célula): planilhas com centenas de milhares de linhas
  for (const row of linhasDoXml(dados)) {
    const rAttr = valorAttr(row.attrs, "r");
    const l = rAttr !== null ? Number(rAttr) - 1 : seqLinha;
    seqLinha = l + 1;
    aba.linhas = Math.max(aba.linhas, l + 1);
    const ht = valorAttr(row.attrs, "ht");
    if (ht !== null) aba.alturasLinhas.set(l, Math.round(Number(ht) * PX_POR_PONTO));
    const oc = valorAttr(row.attrs, "hidden");
    if (oc === "1" || oc === "true") aba.ocultaLinhas.add(l);
    const nl = Number(valorAttr(row.attrs, "outlineLevel") ?? 0);
    if (nl >= 1 && nl <= 7) (aba.nivelLinhas ??= new Map()).set(l, Math.trunc(nl));
    const estiloDaLinha = Number(valorAttr(row.attrs, "s") ?? 0);
    if (estiloDaLinha && ["1", "true"].includes(valorAttr(row.attrs, "customFormat") ?? "")) (preservado.estiloLinhas ??= new Map()).set(l, estiloDaLinha);
    let seqCol = 0;
    for (const c of celulasDoXml(row.miolo)) {
      const ref = valorAttr(c.attrs, "r");
      const col = ref ? lerReferencia(ref).c : seqCol;
      seqCol = col + 1;
      if (!lerCelula(l, col, c.attrs, c.miolo)) {
        guardarPreservado(aba, preservado);
        if (dinamica) aba.dinamica = dinamica;
        return aba;
      }
    }
  }

  const cenarios = els(primeiro(xml, "scenarios")?.miolo ?? "", "scenario").flatMap((s) => {
    const celulas = els(s.miolo, "inputCells").flatMap((x) => {
      const ref = attr(x, "r");
      return ref && /^[A-Z]{1,3}\d{1,7}$/.test(ref) ? [{ ref, valor: decodificar(attr(x, "val") ?? "") }] : [];
    });
    const nome = decodificar(attr(s, "name") ?? "");
    const comentario = decodificar(attr(s, "comment") ?? "");
    return nome && celulas.length ? [{ nome, celulas, ...(comentario ? { comentario } : {}) }] : [];
  });
  if (cenarios.length) aba.cenarios = cenarios;
  guardarPreservado(aba, preservado);
  if (dinamica) aba.dinamica = dinamica;
  for (const m of els(xml, "mergeCell")) {
    const ref = attr(m, "ref");
    if (!ref) continue;
    const [a, b = a] = ref.split(":") as [string, string?];
    const i = lerReferencia(a);
    const f = lerReferencia(b ?? a);
    aba.mesclagens.push({ l1: i.l, c1: i.c, l2: f.l, c2: f.c });
  }
  if (pane && !/^frozen/.test(attr(pane, "state") ?? "")) lerDivisao(aba, pane, attr(view, "topLeftCell"));
  return aba;
}

/** Lê um .xlsx (bytes) e devolve as abas com valores já formatados e estilos resolvidos. */
/** Orientação, ajuste à largura e margens da aba (`pageSetup`, `pageMargins`, `sheetPr/pageSetUpPr`). */
function lerPagina(xml: string): ConfigImpressao | null {
  const cfg: ConfigImpressao = {};
  const ps = primeiro(xml, "pageSetup");
  if (attr(ps, "orientation") === "landscape") cfg.paisagem = true;
  const papel = papelDoCodigo(Number(attr(ps, "paperSize")));
  if (papel && papel !== PAPEL_PADRAO) cfg.papel = papel;
  const ajuste = attr(primeiro(xml, "pageSetUpPr"), "fitToPage");
  if ((ajuste === "1" || ajuste === "true") && (attr(ps, "fitToWidth") ?? "1") === "1") cfg.ajustarLargura = true;
  const hf = primeiro(xml, "headerFooter");
  if (hf) {
    const texto = (nome: string): string | undefined => {
      const x = primeiro(hf.miolo, nome)?.miolo;
      return x ? decodificar(x) : undefined;
    };
    const ligado = (a: string): boolean => ["1", "true"].includes(attr(hf, a) ?? "");
    const poe = <K extends keyof ConfigImpressao>(k: K, v: ConfigImpressao[K]): void => void (v !== undefined && (cfg[k] = v));
    poe("cabecalho", texto("oddHeader"));
    poe("rodape", texto("oddFooter"));
    if (ligado("differentFirst")) {
      cfg.primeiraDiferente = true;
      poe("cabecalhoPrimeira", texto("firstHeader"));
      poe("rodapePrimeira", texto("firstFooter"));
    }
    if (ligado("differentOddEven")) {
      cfg.paresDiferentes = true;
      poe("cabecalhoPar", texto("evenHeader"));
      poe("rodapePar", texto("evenFooter"));
    }
  }
  const pm = primeiro(xml, "pageMargins");
  if (pm) {
    const n = (a: string, p: number): number => {
      const v = Number(attr(pm, a));
      return Number.isFinite(v) && v >= 0 ? v : p;
    };
    cfg.margens = { esq: n("left", 0.7), dir: n("right", 0.7), cima: n("top", 0.75), baixo: n("bottom", 0.75) };
  }
  return Object.keys(cfg).length ? cfg : null;
}

/** Nomes definidos (menos os da impressão): globais vão para a pasta de trabalho, os de uma aba para a aba. */
function lerNomesDefinidos(workbook: string, porIndice: Map<number, Aba>): NomeDefinido[] {
  const globais: NomeDefinido[] = [];
  for (const d of els(workbook, "definedName")) {
    const nome = attr(d, "name");
    const ref = decodificar(d.miolo).trim();
    if (!nome || nome.startsWith("_xlnm.") || nome.startsWith("_xlchart.") || ehNomeDeVista(nome) || !ref || /#REF!/.test(ref)) continue;
    const local = attr(d, "localSheetId");
    if (local === null || local === undefined) globais.push({ nome, ref });
    else {
      const aba = porIndice.get(Number(local));
      if (aba) (aba.nomes ??= []).push({ nome, ref });
    }
  }
  return globais;
}

/** `_xlnm.Print_Area` e `_xlnm.Print_Titles` do workbook (nomes definidos por aba). */
function lerNomesDeImpressao(workbook: string, porIndice: Map<number, Aba>): void {
  for (const d of els(workbook, "definedName")) {
    const nome = attr(d, "name");
    const aba = porIndice.get(Number(attr(d, "localSheetId") ?? -1));
    if (!aba || (nome !== "_xlnm.Print_Area" && nome !== "_xlnm.Print_Titles")) continue;
    const texto = decodificar(d.miolo);
    for (const parte of texto.split(",")) {
      const ref = parte.slice(parte.lastIndexOf("!") + 1).replace(/\$/g, "");
      const linhas = /^(\d+):(\d+)$/.exec(ref);
      try {
        if (nome === "_xlnm.Print_Titles") {
          if (linhas) (aba.impressao ??= {}).repetirLinhas = { l1: +linhas[1]! - 1, l2: +linhas[2]! - 1 };
        } else if (/^[A-Z]+\d+(:[A-Z]+\d+)?$/i.test(ref)) {
          const [a, b = a] = ref.split(":") as [string, string?];
          const x = lerReferencia(a), y = lerReferencia(b);
          (aba.impressao ??= {}).area = { l1: x.l, c1: x.c, l2: y.l, c2: y.c };
          break; // várias áreas: só a primeira
        }
      } catch {
        // nome mal formado não impede abrir
      }
    }
  }
}

/** Arquivos dentro do .xlsx que o U2 não sabe gravar de volta. */
const AVISO_DINAMICA = "tabela dinâmica (os valores ficam)";
const PARTES_NAO_GRAVADAS: Array<[RegExp, string]> = [
  [/^xl\/pivotTables\//, AVISO_DINAMICA],
  [/^xl\/(slicers|timelines)\//, "segmentação de dados e linha do tempo"],
  [/^xl\/externalLinks\//, "vínculos com outros arquivos"],
  [/^xl\/(activeX|embeddings)\//, "controles e objetos incorporados"],
  [/^xl\/charts\/chartEx/, "gráficos de tipos que o U2 não conhece"],
  [/^xl\/(connections\.xml$|queryTables\/)/, "conexões e consultas a dados"],
];

export function lerXlsx(bytes: Uint8Array, opcoes: OpcoesLeitura = {}): Planilha {
  const regiao = opcoes.regiao ?? PT_BR;
  const maxCelulas = opcoes.maxCelulas ?? LIMITE_DE_CELULAS;
  const naoGravados = new Set<string>();
  const avisar = (o: string): void => void naoGravados.add(o);
  let tabelasDinamicas = 0;
  const dinamicasLidas: Array<{ aba: Aba; lida: DinamicaLida }> = [];
  const zip = unzipSync(bytes, { filter: (f) => {
    if (/^xl\/pivotTables\/[^/]+\.xml$/.test(f.name)) tabelasDinamicas++;
    for (const [re, o] of PARTES_NAO_GRAVADAS) if (re.test(f.name)) avisar(o);
    return /^customXml\/item\d+\.xml$|^xl\/drawings\/[^/]+\.vml$/.test(f.name) || /^xl\/(workbook\.xml|_rels\/workbook\.xml\.rels|sharedStrings\.xml|styles\.xml|theme\/theme1\.xml|worksheets\/[^/]+\.xml|worksheets\/_rels\/[^/]+\.rels|drawings\/[^/]+\.xml|drawings\/_rels\/[^/]+\.rels|charts\/chart[^/]*\.xml|diagrams\/(?:data|drawing)[^/]*\.xml|tables\/[^/]+\.xml|comments[^/]*\.xml|comments\/[^/]+\.xml|threadedComments\/[^/]+\.xml|persons\/[^/]+\.xml|media\/[^/]+|metadata\.xml|richData\/[^/]+\.xml|richData\/_rels\/[^/]+\.rels|vbaProject\.bin|vbaProjectSignature\.bin|pivotTables\/[^/]+\.xml|pivotTables\/_rels\/[^/]+\.rels|pivotCache\/pivotCacheDefinition[^/]*\.xml)$/.test(f.name);
  } });
  const ler = (p: string): string | null => (zip[p] ? strFromU8(zip[p]!) : null);
  const workbook = ler("xl/workbook.xml");
  if (!workbook) throw new Error("Arquivo .xlsx inválido: falta xl/workbook.xml.");

  const compartilhadas = els(ler("xl/sharedStrings.xml") ?? "", "si").map((si) => lerTexto(si.miolo));
  const temaXml = ler("xl/theme/theme1.xml");
  const tema = lerTema(temaXml);
  const estilos = lerEstilos(ler("xl/styles.xml"), tema);
  const dxfs = lerDxfs(ler("xl/styles.xml"), (e) => corDe(e, tema));

  const rels = new Map<string, string>();
  for (const r of els(ler("xl/_rels/workbook.xml.rels") ?? "", "Relationship")) {
    rels.set(attr(r, "Id") ?? "", (attr(r, "Target") ?? "").replace(/^\/?(xl\/)?/, ""));
  }

  const imagensVm = lerImagensNaCelula(ler, (p) => zip[p] ?? null);
  const base1904 = ["1", "true"].includes(attr(primeiro(workbook, "workbookPr"), "date1904") ?? "");
  const abas: Aba[] = [];
  const porIndice = new Map<number, Aba>();
  let indiceDaAba = -1;
  for (const s of els(workbook, "sheet")) {
    indiceDaAba++;
    const alvo = rels.get(attr(s, "id") ?? "");
    const xmlCompleto = alvo ? ler(`xl/${alvo}`) : null;
    if (xmlCompleto === null) continue;
    const xml = semDadosDaAba(xmlCompleto);
    const aba = lerAba(attr(s, "name") ?? "Planilha", xmlCompleto, { compartilhadas, estilos, regiao, maxCelulas, base1904, avisar, imagensVm });
    const estado = attr(s, "state");
    if (estado === "hidden" || estado === "veryHidden") aba.oculta = estado;
    porIndice.set(indiceDaAba, aba);
    const imp = lerPagina(xml);
    if (imp) aba.impressao = imp;
    try {
      const d = lerDesenhosDaAba(`xl/${alvo}`, ler, (c) => zip[c] ?? null);
      if (d.graficos.length) aba.graficos = d.graficos.map((g) => resolverTamanho(aba, g));
      if (d.imagens.length) aba.imagens = d.imagens.map((g) => resolverTamanho(aba, g));
      if (d.formas.length) aba.preservado = { ...aba.preservado, formas: d.formas.map((x) => ajustarDiagrama(aba, x)) };
      d.avisos.forEach(avisar);
    } catch {
      // Desenho mal formado não pode impedir a abertura da planilha.
    }
    // controles de formulário: vêm do VML; o "espelho" deles no desenho comum não é uma forma de verdade
    if (aba.preservado?.formas?.some((f) => f.includes("compatExt"))) aba.preservado = { ...aba.preservado, formas: aba.preservado.formas.filter((f) => !f.includes("compatExt")) };
    const noVml = lerControlesDaAba(aba, `xl/${alvo}`, xml, ler);
    if (noVml < new Set(els(primeiro(xml, "controls")?.miolo ?? "", "control").map((e) => attr(e, "shapeId"))).size) avisar("alguns controles (só botão, controle giratório e barra de rolagem são gravados)");
    const fundoImagem = lerFundoDaAba(`xl/${alvo}`, xml, ler, (c) => zip[c] ?? null);
    if (fundoImagem) aba.fundoImagem = fundoImagem;
    const regras = lerCondicionais(xml, dxfs, (e) => corDe(e, tema), (ref) => {
      const [a, b = a] = ref.split(":") as [string, string?];
      const x = lerReferencia(a);
      const y = lerReferencia(b);
      return { l1: x.l, c1: x.c, l2: y.l, c2: y.c };
    });
    if (regras.length) aba.condicionais = regras;
    const validacoes = lerValidacoes(xml, (ref) => {
      const [a, b = a] = ref.split(":") as [string, string?];
      const x = lerReferencia(a);
      const y = lerReferencia(b);
      return { l1: x.l, c1: x.c, l2: y.l, c2: y.c };
    });
    if (validacoes.length) aba.validacoes = validacoes;
    const auto = primeiro(xml, "autoFilter");
    const refFiltro = attr(auto, "ref");
    const lerFiltro = (e: { attrs: string; miolo: string }): Filtro | undefined => {
      const ref = attr(e, "ref");
      if (!ref) return undefined;
      const [a, b = a] = ref.split(":") as [string, string?];
      const x = lerReferencia(a);
      const y = lerReferencia(b);
      return { intervalo: { l1: x.l, c1: x.c, l2: y.l, c2: y.c }, ...lerColunasDoFiltro(e.miolo, x.c, avisar) };
    };
    if (auto && refFiltro) aba.filtro = lerFiltro(auto);
    const vistas = VISTAS.exec(xmlCompleto.slice(Math.max(0, xmlCompleto.lastIndexOf("</sheetData>"))))?.[0];
    if (vistas) aba.vistas = lerVistasDaAba(vistas, lerFiltro, lerReferencia);
    try {
      lerNotasELinks(aba, `xl/${alvo}`, xml, ler);
    } catch {
      // nota ou link mal formado não impede abrir
    }
    try {
      lerTabelasDaAba(aba, `xl/${alvo}`, xml, ler, avisar);
    } catch {
      // tabela mal formada: as células continuam lá, só sem o estilo de tabela
    }
    if (!aba.dinamica && tabelasDinamicas) {
      try {
        const lida = lerDinamicaDaAba(aba, `xl/${alvo}`, ler);
        if (lida) dinamicasLidas.push({ aba, lida });
      } catch {
        // tabela dinâmica que não deu para entender: ficam os valores, como antes
      }
    }
    abas.push(aba);
  }
  lerNomesDeImpressao(workbook, porIndice);
  const nomes = lerNomesDefinidos(workbook, porIndice);
  const pasta: Planilha = { abas, estilos, tema, ...(nomes.length ? { nomes } : {}), ...(/^manual$/i.test(attr(primeiro(workbook, "calcPr"), "calcMode") ?? "") ? { calculoManual: true as const } : {}) };
  // tema com imagem de fundo depende de outro arquivo: fica o padrão
  if (temaXml && !/\sr:embed="/.test(temaXml)) pasta.temaXml = temaXml;
  completarVistas(pasta, workbook, porIndice, colunaParaIndice);
  const leitura = primeiro(workbook, "fileSharing");
  if (leitura?.attrs.trim()) pasta.compartilhamento = `<fileSharing ${leitura.attrs.replace(/\s[\w.-]+:[\w.-]+="[^"]*"/g, "").trim()}/>`;
  const protecao = primeiro(workbook, "workbookProtection");
  if (protecao?.attrs.trim()) pasta.protecao = `<workbookProtection ${protecao.attrs.replace(/\s[\w.-]+:[\w.-]+="[^"]*"/g, "").trim()}/>`;
  for (const caminho of Object.keys(zip)) {
    if (!/^customXml\/item\d+\.xml$/.test(caminho)) continue;
    const proprias = lerXmlDasMacros(ler(caminho) ?? "");
    if (proprias.length) pasta.macrosProprias = proprias;
  }
  // macros: vão de volta ao salvar, intactas (nunca são executadas)
  if (zip["xl/vbaProject.bin"]) {
    els(workbook, "sheet").forEach((s, i) => {
      const alvo = rels.get(attr(s, "id") ?? "");
      const x = alvo ? ler(`xl/${alvo}`) : null;
      const codigo = x ? attr(primeiro(x.slice(0, 2000), "sheetPr"), "codeName") : null;
      const aba = porIndice.get(i);
      if (aba && codigo) aba.codigoVba = codigo;
    });
    const codigoPasta = attr(primeiro(workbook, "workbookPr"), "codeName") ?? undefined;
    pasta.macros = { vba: zip["xl/vbaProject.bin"]!, ...(zip["xl/vbaProjectSignature.bin"] ? { assinatura: zip["xl/vbaProjectSignature.bin"] } : {}), ...(codigoPasta ? { codigoPasta } : {}) };
  }
  // tabelas dinâmicas do Excel que o U2 entende: continuam dinâmicas (editar, atualizar), não só os valores
  for (const { aba, lida } of dinamicasLidas) {
    let def: DefinicaoDinamica | null = null;
    if (lida.nomeOrigem) {
      const alvo = lida.nomeOrigem.toLowerCase();
      for (const a of abas) {
        const t = a.tabelas?.find((x) => x.nome.toLowerCase() === alvo);
        if (!t || !t.cabecalho) continue;
        const anda = <T extends { coluna: number }>(xs: T[] | undefined): T[] | undefined => xs?.map((x) => ({ ...x, coluna: x.coluna + t.intervalo.c1 }));
        const d = lida.def;
        def = { ...d, origem: a.nome, tabela: t.nome, intervalo: { ...t.intervalo, l2: t.intervalo.l2 - (t.totais ? 1 : 0) }, linhas: anda(d.linhas as CampoDinamico[])!, ...(d.colunas ? { colunas: anda(d.colunas as CampoDinamico[]) } : {}), valores: anda(d.valores as ValorDinamico[])!, ...(d.filtros ? { filtros: anda(d.filtros) } : {}) };
      }
    } else if (lida.def.origem && lida.def.intervalo) def = lida.def as DefinicaoDinamica;
    if (!def || !abas.some((a) => a.nome.toLowerCase() === def!.origem.toLowerCase())) continue;
    try {
      if (calcularDinamica(pasta, def)) aba.dinamica = def;
    } catch {
      // grande demais ou estranha: ficam os valores
    }
  }
  // o aviso sai só se toda tabela dinâmica do arquivo volta como tabela dinâmica ao salvar
  if (tabelasDinamicas && abas.filter((a) => a.dinamica && semEquivalenteNativo(a.dinamica) === null).length >= tabelasDinamicas) naoGravados.delete(AVISO_DINAMICA);
  if (naoGravados.size) pasta.naoGravados = [...naoGravados];
  marcarDerrames(pasta);
  return pasta;
}

/** Quantos controles foram lidos. */
function lerControlesDaAba(aba: Aba, caminho: string, xml: string, ler: (p: string) => string | null): number {
  if (!/<(?:\w+:)?legacyDrawing[\s/>]/.test(xml)) return 0;
  const id = attr(primeiro(xml, "legacyDrawing"), "id");
  const alvo = id ? relacoes(ler(caminhoDasRelacoes(caminho)), caminho).get(id)?.alvo : undefined;
  const lidos = lerControles((alvo && ler(alvo)) || "", aba);
  if (lidos.length) aba.controles = lidos;
  return lidos.length;
}

function lerNotasELinks(aba: Aba, caminho: string, xml: string, ler: (p: string) => string | null): void {
  const temLinks = /<(?:\w+:)?hyperlinks[\s>]/.test(xml);
  const relsXml = ler(caminhoDasRelacoes(caminho));
  if (!relsXml && !temLinks) return;
  const intervalo = (r: string) => {
    const [a, b = a] = r.split(":") as [string, string?];
    const x = lerReferencia(a);
    const y = lerReferencia(b);
    return { l1: x.l, c1: x.c, l2: y.l, c2: y.c };
  };
  if (temLinks) {
    // link externo: o destino é o endereço como está (não é caminho dentro do arquivo)
    const brutos = new Map(els(relsXml ?? "", "Relationship").map((r) => [attr(r, "Id") ?? "", attr(r, "Target") ?? ""] as const));
    const links = lerLinks(xml, (id) => brutos.get(id) ?? null, intervalo);
    if (links.size) aba.links = links;
  }
  for (const r of relacoes(relsXml, caminho).values()) {
    if (!r.tipo.endsWith("/comments")) continue;
    const c = ler(r.alvo);
    if (!c) continue;
    const m = lerComentarios(c, (ref) => lerReferencia(ref));
    if (m.size) aba.comentarios = m;
  }
  // comentários em conversa (Excel 365): substituem a versão antiga das mesmas células
  for (const r of relacoes(relsXml, caminho).values()) {
    if (!/\/threadedComment$/.test(r.tipo)) continue;
    const c = ler(r.alvo);
    if (!c) continue;
    const relWb = els(ler("xl/_rels/workbook.xml.rels") ?? "", "Relationship").find((x) => /\/person$/.test(attr(x, "Type") ?? ""));
    const alvoPessoas = relWb ? `xl/${(attr(relWb, "Target") ?? "").replace(/^\/?xl\//, "").replace(/^\//, "")}` : "xl/persons/person.xml";
    const conversas = lerConversas(c, lerPessoas(ler(alvoPessoas) ?? ""), (ref) => lerReferencia(ref));
    if (conversas.size) aba.comentarios = new Map([...(aba.comentarios ?? []), ...conversas]);
  }
}

function lerTabelasDaAba(aba: Aba, caminho: string, xml: string, ler: (p: string) => string | null, avisar: (o: string) => void): void {
  const partes = els(primeiro(xml, "tableParts")?.miolo ?? "", "tablePart");
  if (!partes.length) return;
  const rels = relacoes(ler(caminhoDasRelacoes(caminho)), caminho);
  const intervalo = (ref: string) => {
    const [a, b = a] = ref.split(":") as [string, string?];
    const x = lerReferencia(a);
    const y = lerReferencia(b);
    return { l1: x.l, c1: x.c, l2: y.l, c2: y.c };
  };
  for (const parte of partes) {
    const alvo = rels.get(attr(parte, "id") ?? "")?.alvo;
    const lida = alvo ? lerTabela(ler(alvo) ?? "", intervalo, avisar) : null;
    if (!lida) continue;
    (aba.tabelas ??= []).push(lida.tabela);
    // o ▼ do cabeçalho da tabela vira o filtro da aba (se a aba não tiver outro)
    if (lida.filtro && !aba.filtro) {
      const t = lida.tabela;
      aba.filtro = { intervalo: { ...t.intervalo, l2: t.totais ? t.intervalo.l2 - 1 : t.intervalo.l2 }, ...lida.filtro, tabela: t.nome };
    }
  }
}

/** Âncora de duas células: o tamanho é a distância entre o canto inicial e o final. */
export function resolverTamanho<T extends Flutuante>(aba: Aba, g: T): T {
  const fim = (g as T & { _fim?: { l: number; c: number; dx: number; dy: number } })._fim;
  if (!fim) {
    const p = posicaoAbsoluta(aba, g);
    return Object.assign(g, ancoraDePosicao(aba, p.x, p.y));
  }
  delete (g as { _fim?: unknown })._fim;
  const ini = posicaoAbsoluta(aba, g);
  const f = posicaoAbsoluta(aba, { ...g, l: fim.l, c: fim.c, dx: fim.dx, dy: fim.dy });
  g.largura = Math.max(40, f.x - ini.x);
  g.altura = Math.max(40, f.y - ini.y);
  return g;
}

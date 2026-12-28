import { deslocarFiltro } from "./filtro";
import { deslocarFormulasPreservadas, deslocarPosicoes } from "./preservar";
import { chave, type NomeDefinido, type Aba, type Borda, type Celula, type Controle, type Estilo, type Intervalo, type Flutuante, type Grafico, type SerieGrafico, type RegraCondicional, type Validacao, type Tabela, type Comentario, type Link, type Filtro, type Planilha, type Preservado, type Valor } from "./model";
import { formatarValor, PT_BR, type Regiao } from "./numfmt";
import { serialDeData } from "./datas";
import { indiceParaColuna } from "./xlsx";
import { deslocarDinamica } from "./dinamica";
import { deslocarControles } from "./controles";
import { deslocarReferencias, formulaDeTela, copiarFormula, formulaPodeEspalhar } from "./formulas";

export { serialDeData };

/** Operações de edição sobre o modelo. Tudo aqui é lógica pura (sem tela), para poder ser testada. */

// ---------------------------------------------------------------- texto digitado -> valor

export interface Interpretado {
  valor: Valor;
  /** Formato sugerido pelo que foi digitado (data, porcentagem). Só vale se a célula está em "Geral". */
  formato?: string;
  /** Digitou algo que começa com "=". */
  formula?: string;
}

function escaparRegex(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

/** Interpreta o texto digitado como o Excel faz: número, porcentagem, data, verdadeiro/falso, fórmula ou texto. */
export function interpretar(texto: string, regiao: Regiao = PT_BR): Interpretado {
  const t = texto.trim();
  if (t === "") return { valor: null };
  if (t.startsWith("=") && t.length > 1) return { valor: null, formula: t.slice(1) };
  if (/^(true|verdadeiro|verdadero)$/i.test(t)) return { valor: true };
  if (/^(false|falso)$/i.test(t)) return { valor: false };

  const dec = escaparRegex(regiao.decimal);
  const mil = escaparRegex(regiao.milhar);
  const numero = new RegExp(`^([+-]?)(\\d{1,3}(?:${mil}\\d{3})+|\\d+)(?:${dec}(\\d+))?(%?)$`);
  const m = numero.exec(t);
  if (m) {
    const inteiro = m[2]!.split(regiao.milhar).join("");
    let n = Number(`${inteiro}${m[3] ? `.${m[3]}` : ""}`);
    if (m[1] === "-") n = -n;
    if (m[4] === "%") return { valor: n / 100, formato: m[3] ? "0.00%" : "0%" };
    return { valor: n };
  }
  const nc = /^([+-]?)(\d+)?(?:[.,](\d+))?[eE]([+-]?\d+)$/.exec(t);
  if (nc && (nc[2] || nc[3])) return { valor: Number(t.replace(",", ".")) };

  const data = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(t);
  if (data) {
    const [d, mes] = regiao.decimal === "," ? [Number(data[1]), Number(data[2])] : [Number(data[2]), Number(data[1])];
    const serial = serialDeData(Number(data[3]), mes, d);
    if (serial !== null) return { valor: serial, formato: regiao.decimal === "," ? "dd/mm/yyyy" : "mm/dd/yyyy" };
  }
  return { valor: t };
}

// ---------------------------------------------------------------- estilos

export type AjusteEstilo = Partial<Omit<Estilo, "bordas">> & { bordas?: Estilo["bordas"] };

/** Devolve o índice do estilo igual ao de `base` com o ajuste aplicado (reaproveita um igual, se já existir). */
export function estiloDerivado(planilha: Planilha, base: number, ajuste: AjusteEstilo): number {
  const atual = planilha.estilos[base] ?? planilha.estilos[0]!;
  const novo: Estilo = { ...atual, ...ajuste, bordas: ajuste.bordas ? { ...ajuste.bordas } : { ...atual.bordas } };
  if (ajuste.cor !== undefined && ajuste.corAutomatica === undefined) novo.corAutomatica = false;
  if (!novo.sublinhado) delete novo.sublinhadoDuplo;
  const alvo = JSON.stringify(novo);
  const i = planilha.estilos.findIndex((e) => JSON.stringify(e) === alvo);
  if (i >= 0) return i;
  planilha.estilos.push(novo);
  return planilha.estilos.length - 1;
}

// ---------------------------------------------------------------- mudanças de célula

export interface Mudanca {
  aba: Aba;
  chave: string;
  antes: Celula | undefined;
  depois: Celula | undefined;
  /** Nota e link que acompanham a célula (na classificação eles vão junto com a linha). */
  anexos?: { antes: Anexos; depois: Anexos } | undefined;
}

export interface Anexos {
  nota?: Comentario | undefined;
  link?: Link | undefined;
}

export interface Comando {
  rotulo: string;
  fazer(): void;
  desfazer(): void;
  /**
   * Quais células o comando mexe (fazendo ou desfazendo). Só quem muda apenas células informa isto:
   * com isso o recálculo é parcial; sem isso, recalcula tudo.
   */
  afetadas?: Array<{ aba: Aba; chaves: string[] }> | undefined;
  /** Só muda o formato (estilo) das células: numa aba protegida, vale se ela permitir formatar. */
  soEstilo?: boolean | undefined;
}

/**
 * Aumenta linhas/colunas usadas para caber as células alteradas (o tamanho só cresce aqui).
 * Antes varria todas as células da aba a cada mudança: numa planilha de 100 mil linhas, cada edição levava segundos.
 */
function recontar(aba: Aba, chaves: Iterable<string>): void {
  let l = 0;
  let c = 0;
  for (const k of chaves) {
    const virgula = k.indexOf(",");
    const kl = +k.slice(0, virgula);
    const kc = +k.slice(virgula + 1);
    if (kl + 1 > l) l = kl + 1;
    if (kc + 1 > c) c = kc + 1;
  }
  for (const m of aba.mesclagens) {
    if (m.l2 + 1 > l) l = m.l2 + 1;
    if (m.c2 + 1 > c) c = m.c2 + 1;
  }
  aba.linhas = Math.max(aba.linhas, l);
  aba.colunas = Math.max(aba.colunas, c);
}

function gravar(m: Mudanca, cel: Celula | undefined, anexos?: Anexos): void {
  if (cel) m.aba.celulas.set(m.chave, cel);
  else m.aba.celulas.delete(m.chave);
  if (!anexos) return;
  const guardar = <T>(mapa: Map<string, T> | undefined, v: T | undefined): void => {
    if (v) mapa?.set(m.chave, v);
    else mapa?.delete(m.chave);
  };
  if (anexos.nota || m.aba.comentarios) guardar((m.aba.comentarios ??= new Map()), anexos.nota);
  if (anexos.link || m.aba.links) guardar((m.aba.links ??= new Map()), anexos.link);
}

/** Comando que aplica (e desfaz) um lote de mudanças de célula. */
export function comandoCelulas(rotulo: string, mudancas: Mudanca[]): Comando {
  const porAbaTodas = new Map<Aba, string[]>();
  for (const m of mudancas) (porAbaTodas.get(m.aba) ?? porAbaTodas.set(m.aba, []).get(m.aba)!).push(m.chave);
  const mesmoConteudo = (a: Celula | undefined, b: Celula | undefined): boolean => (a?.valor ?? null) === (b?.valor ?? null) && a?.formula === b?.formula;
  return {
    rotulo,
    soEstilo: mudancas.every((m) => mesmoConteudo(m.antes, m.depois) && !m.anexos),
    afetadas: [...porAbaTodas].map(([aba, chaves]) => ({ aba, chaves })),
    fazer() {
      for (const m of mudancas) gravar(m, m.depois, m.anexos?.depois);
      const porAba = new Map<Aba, string[]>();
      for (const m of mudancas) if (m.depois) (porAba.get(m.aba) ?? porAba.set(m.aba, []).get(m.aba)!).push(m.chave);
      for (const [aba, chaves] of porAba) recontar(aba, chaves);
    },
    desfazer() {
      for (const m of [...mudancas].reverse()) gravar(m, m.antes, m.anexos?.antes);
    },
  };
}

function mudanca(aba: Aba, l: number, c: number, depois: Celula | undefined): Mudanca {
  const k = chave(l, c);
  return { aba, chave: k, antes: aba.celulas.get(k), depois };
}

/** Escreve o que a pessoa digitou numa célula. Mantém o estilo; sugere data/% só se estava em "Geral". */
export function mudancaTexto(planilha: Planilha, aba: Aba, l: number, c: number, texto: string, regiao: Regiao = PT_BR): Mudanca {
  const antes = aba.celulas.get(chave(l, c));
  const it = interpretar(texto, regiao);
  let estilo = antes?.estilo ?? 0;
  if (it.formato && (planilha.estilos[estilo]?.formato ?? "General") === "General") estilo = estiloDerivado(planilha, estilo, { formato: it.formato });
  if (it.valor === null && !it.formula && !antes) return mudanca(aba, l, c, undefined);
  const fmt = planilha.estilos[estilo]?.formato ?? "General";
  const cel: Celula = { valor: it.valor, texto: "", estilo };
  if (antes?.rico && it.valor === antes.rico.texto) cel.rico = antes.rico; // confirmou sem mudar o texto
  if (it.formula !== undefined) {
    // Guarda no formato do arquivo (inglês); o valor é calculado por `recalcular`. Fórmula mal escrita fica como #NAME?.
    const guardada = formulaDeTela(it.formula, regiao);
    cel.formula = guardada ?? it.formula;
    if (guardada !== null && formulaPodeEspalhar(guardada)) cel.dinamica = true;
    if (guardada === null) {
      cel.texto = "#NAME?";
      cel.erro = true;
      cel.valor = "#NAME?";
    }
  } else cel.texto = formatarValor(it.valor, fmt, regiao);
  return mudanca(aba, l, c, cel);
}

/** Põe um valor pronto na célula, sem interpretar como texto digitado. Mantém o estilo. */
export function mudancaValor(planilha: Planilha, aba: Aba, l: number, c: number, valor: Celula["valor"], regiao: Regiao = PT_BR): Mudanca {
  const estilo = aba.celulas.get(chave(l, c))?.estilo ?? 0;
  return mudanca(aba, l, c, { valor, texto: formatarValor(valor, planilha.estilos[estilo]?.formato ?? "General", regiao), estilo });
}

/** Remove a célula por inteiro (conteúdo e formato). */
export function mudancaRemover(aba: Aba, l: number, c: number): Mudanca {
  return mudanca(aba, l, c, undefined);
}

/** Apaga o conteúdo e mantém o estilo (como a tecla Delete no Excel). */
export function mudancaLimpar(aba: Aba, l: number, c: number): Mudanca {
  const antes = aba.celulas.get(chave(l, c));
  if (!antes) return mudanca(aba, l, c, undefined);
  return mudanca(aba, l, c, { valor: null, texto: "", estilo: antes.estilo });
}

const ehCaixa = (p: Planilha, cel: Celula | undefined): boolean => !!cel && !!p.estilos[cel.estilo]?.caixa;

/** Inserir → Caixa de seleção: as vazias viram FALSO; onde já há texto ou número, só aparece se o valor for lógico. */
export function mudancasPorCaixas(p: Planilha, aba: Aba, onde: Array<[number, number]>, regiao: Regiao = PT_BR): Mudanca[] {
  return onde.map(([l, c]) => {
    const m = mudancaEstilo(p, aba, l, c, { caixa: true }, regiao);
    if (m.depois!.valor === null && m.depois!.formula === undefined) Object.assign(m.depois!, { valor: false, texto: formatarValor(false, "General", regiao) });
    return m;
  });
}

/** Marca ou desmarca. Vão todas para o contrário da primeira; as de fórmula ficam. */
export function mudancasMarcarCaixas(p: Planilha, aba: Aba, onde: Array<[number, number]>, regiao: Regiao = PT_BR, para?: boolean): Mudanca[] {
  const alvos = onde.filter(([l, c]) => {
    const cel = aba.celulas.get(chave(l, c));
    return ehCaixa(p, cel) && cel!.formula === undefined && (typeof cel!.valor === "boolean" || cel!.valor === null);
  });
  if (!alvos.length) return [];
  const novo = para ?? aba.celulas.get(chave(...alvos[0]!))!.valor !== true;
  return alvos.map(([l, c]) => mudanca(aba, l, c, { ...aba.celulas.get(chave(l, c))!, valor: novo, texto: formatarValor(novo, "General", regiao) }));
}

/** Delete: primeiro desmarca; se já estão todas desmarcadas, tira as caixas (como o Excel). null: a seleção não é só de caixas. */
export function mudancasApagarCaixas(p: Planilha, aba: Aba, onde: Array<[number, number]>, regiao: Regiao = PT_BR): Mudanca[] | null {
  const cheias = onde.filter(([l, c]) => aba.celulas.has(chave(l, c)));
  if (!cheias.length || !cheias.every(([l, c]) => ehCaixa(p, aba.celulas.get(chave(l, c))))) return null;
  if (cheias.some(([l, c]) => aba.celulas.get(chave(l, c))!.valor === true)) return mudancasMarcarCaixas(p, aba, cheias, regiao, false);
  return cheias.map(([l, c]) => {
    const m = mudancaEstilo(p, aba, l, c, { caixa: undefined }, regiao);
    return { ...m, depois: { valor: null, texto: "", estilo: m.depois!.estilo } };
  });
}

/** Troca o estilo de uma célula (cria a célula vazia se preciso). */
export function mudancaEstilo(planilha: Planilha, aba: Aba, l: number, c: number, ajuste: AjusteEstilo, regiao: Regiao = PT_BR): Mudanca {
  const antes = aba.celulas.get(chave(l, c));
  const estilo = estiloDerivado(planilha, antes?.estilo ?? 0, ajuste);
  const depois: Celula = { valor: antes?.valor ?? null, texto: "", estilo };
  if (antes?.erro) depois.erro = true;
  if (antes?.formula !== undefined) {
    depois.formula = antes.formula;
    // mudar a aparência não muda o tipo da fórmula (matricial, dinâmica) nem o tamanho que ela ocupa
    if (antes.dinamica) depois.dinamica = true;
    if (antes.matriz) depois.matriz = antes.matriz;
    if (antes.derrame) depois.derrame = antes.derrame;
  }
  if (antes?.deOrigem) depois.deOrigem = antes.deOrigem;
  // mexer na fonte vale para o texto todo; fundo, bordas e alinhamento não tocam nas partes formatadas
  if (antes?.rico && !(["negrito", "italico", "sublinhado", "tachado", "fonte", "tamanho", "cor", "posicao", "sublinhadoDuplo"] as const).some((k) => ajuste[k] !== undefined)) depois.rico = antes.rico;
  depois.texto = antes?.erro ? antes.texto : formatarValor(depois.valor, planilha.estilos[estilo]?.formato ?? "General", regiao);
  return mudanca(aba, l, c, depois);
}

export function celulasDoIntervalo(i: Intervalo): Array<[number, number]> {
  const r: Array<[number, number]> = [];
  for (let l = i.l1; l <= i.l2; l++) for (let c = i.c1; c <= i.c2; c++) r.push([l, c]);
  return r;
}

/** Alterna uma propriedade booleana: se TODAS as células já têm, desliga; senão liga (regra do Excel). */
export function alternarEstilo(planilha: Planilha, aba: Aba, i: Intervalo, campo: "negrito" | "italico" | "sublinhado" | "tachado", regiao: Regiao = PT_BR): Mudanca[] {
  const todas = celulasDoIntervalo(i).every(([l, c]) => planilha.estilos[aba.celulas.get(chave(l, c))?.estilo ?? 0]?.[campo]);
  return celulasDoIntervalo(i).map(([l, c]) => mudancaEstilo(planilha, aba, l, c, { [campo]: !todas }, regiao));
}

export type TipoBorda = "todas" | "contorno" | "nenhuma";

/** Bordas finas pretas: em todas as células, só no contorno da seleção, ou nenhuma. */
export function mudancasBordas(planilha: Planilha, aba: Aba, i: Intervalo, tipo: TipoBorda, regiao: Regiao = PT_BR): Mudanca[] {
  const linha: Borda = { estilo: "thin", cor: "#000000" };
  return celulasDoIntervalo(i).map(([l, c]) => {
    if (tipo === "nenhuma") return mudancaEstilo(planilha, aba, l, c, { bordas: {} }, regiao);
    const atual = planilha.estilos[aba.celulas.get(chave(l, c))?.estilo ?? 0]?.bordas ?? {};
    const b = { ...atual };
    const todas = tipo === "todas";
    if (todas || c === i.c1) b.esq = linha;
    if (todas || c === i.c2) b.dir = linha;
    if (todas || l === i.l1) b.cima = linha;
    if (todas || l === i.l2) b.baixo = linha;
    return mudancaEstilo(planilha, aba, l, c, { bordas: b }, regiao);
  });
}

// ---------------------------------------------------------------- ordenar, preencher, ocultar

const vazioV = (x: Valor | undefined): boolean => x === null || x === undefined || x === "";
const rank = (x: Valor | undefined): number => (vazioV(x) ? 3 : typeof x === "number" ? 0 : typeof x === "string" ? 1 : 2);

/** Ordena as linhas do intervalo pela coluna `col`. Números, depois texto, depois lógicos; vazias sempre por último (como o Excel). */
export function mudancasOrdenar(aba: Aba, i: Intervalo, col: number, crescente: boolean): Mudanca[] {
  return mudancasOrdenarPor(aba, i, [{ c: col, crescente }]);
}

/** Um critério da classificação: coluna (índice da planilha) e sentido. */
export interface NivelOrdem {
  c: number;
  crescente: boolean;
}

/** Classifica as linhas do intervalo por vários critérios (o 2º desempata o 1º, e assim por diante). Vazias vão para o fim. */
export function mudancasOrdenarPor(aba: Aba, i: Intervalo, niveis: NivelOrdem[]): Mudanca[] {
  if (!niveis.length) return [];
  if (aba.mesclagens.some((m) => m.l1 <= i.l2 && m.l2 >= i.l1 && m.c1 <= i.c2 && m.c2 >= i.c1)) return [];
  const linhas: Array<{ de: number; cels: Array<Celula | undefined> }> = [];
  for (let l = i.l1; l <= i.l2; l++) {
    const cels: Array<Celula | undefined> = [];
    for (let c = i.c1; c <= i.c2; c++) cels.push(aba.celulas.get(chave(l, c)));
    linhas.push({ de: l, cels });
  }
  const comparar = (a: (typeof linhas)[number], b: (typeof linhas)[number], k: number, crescente: boolean): number => {
    const va = a.cels[k]?.valor;
    const vb = b.cels[k]?.valor;
    const ra = rank(va);
    const rb = rank(vb);
    if (ra === 3 || rb === 3) return ra === rb ? 0 : ra === 3 ? 1 : -1;
    let r: number;
    if (ra !== rb) r = ra - rb;
    else if (typeof va === "string" && typeof vb === "string") r = va.localeCompare(vb, "pt-BR", { sensitivity: "base", numeric: true });
    else r = Number(va) - Number(vb);
    return crescente ? r : -r;
  };
  const ordenadas = [...linhas].sort((a, b) => {
    for (const n of niveis) {
      const r = comparar(a, b, n.c - i.c1, n.crescente);
      if (r) return r;
    }
    return a.de - b.de;
  });
  return mudancasReordenar(aba, i, ordenadas.map((o) => o.de));
}

/**
 * Põe nas linhas do intervalo, de cima para baixo, as linhas `origens` (números de linha da planilha), com nota e link.
 * Se vierem menos origens que linhas, o que sobra embaixo fica vazio.
 */
function mudancasReordenar(aba: Aba, i: Intervalo, origens: number[]): Mudanca[] {
  const m: Mudanca[] = [];
  for (let n = 0; n <= i.l2 - i.l1; n++) {
    const l = i.l1 + n;
    const de = origens[n];
    for (let c = i.c1; c <= i.c2; c++) {
      const aqui = chave(l, c);
      const k = de === undefined ? undefined : chave(de, c);
      const original = k === undefined ? undefined : aba.celulas.get(k);
      // fórmula que muda de linha anda junto, como no Excel: =A5*B5 vindo da linha 5 para a 4 vira =A4*B4
      const cel = original?.formula !== undefined && de !== l ? { ...original, formula: copiarFormula(original.formula, l - de!, 0) } : original;
      const antes: Anexos = { nota: aba.comentarios?.get(aqui), link: aba.links?.get(aqui) };
      const depois: Anexos = k === undefined ? {} : { nota: aba.comentarios?.get(k), link: aba.links?.get(k) };
      const anexoMudou = antes.nota !== depois.nota || antes.link !== depois.link;
      if (aba.celulas.get(aqui) !== cel || anexoMudou) {
        const mu = mudanca(aba, l, c, cel);
        if (anexoMudou) mu.anexos = { antes, depois };
        m.push(mu);
      }
    }
  }
  return m;
}

/** Valor de uma célula para comparar duplicados: texto sem diferença de maiúsculas (como o Excel). */
function chaveDuplicado(cel: Celula | undefined): string {
  const v = cel?.valor;
  if (v === null || v === undefined || v === "") return "v";
  if (typeof v === "string") return "s" + v.toLocaleLowerCase("pt-BR");
  return typeof v + String(v);
}

/**
 * "Remover duplicados": mantém a primeira linha de cada combinação de valores nas `colunas` e sobe as outras,
 * só dentro do intervalo (as células fora dele não se mexem). Devolve as mudanças e quantas linhas saíram.
 */
export function mudancasRemoverDuplicados(aba: Aba, i: Intervalo, colunas: number[]): { mudancas: Mudanca[]; removidas: number } {
  if (!colunas.length || aba.mesclagens.some((m) => m.l1 <= i.l2 && m.l2 >= i.l1 && m.c1 <= i.c2 && m.c2 >= i.c1)) return { mudancas: [], removidas: 0 };
  const vistas = new Set<string>();
  const ficam: number[] = [];
  for (let l = i.l1; l <= i.l2; l++) {
    const k = JSON.stringify(colunas.map((c) => chaveDuplicado(aba.celulas.get(chave(l, c)))));
    if (vistas.has(k)) continue;
    vistas.add(k);
    ficam.push(l);
  }
  const removidas = i.l2 - i.l1 + 1 - ficam.length;
  return { mudancas: removidas ? mudancasReordenar(aba, i, ficam) : [], removidas };
}

/** Divide uma linha de texto pelos separadores; aspas duplas protegem o separador ("a;b" fica junto). */
export function dividirTexto(texto: string, separadores: string[], juntarSeguidos: boolean): string[] {
  const partes: string[] = [];
  let atual = "";
  let aspas = false;
  let ultimoFoiSep = false;
  for (let k = 0; k < texto.length; k++) {
    const ch = texto[k]!;
    // aspas só protegem quando abrem o campo (24" no meio do texto é polegada)
    if (ch === '"' && (aspas || atual === "")) {
      if (aspas && texto[k + 1] === '"') {
        atual += '"';
        k++;
      } else aspas = !aspas;
      ultimoFoiSep = false;
      continue;
    }
    if (!aspas && separadores.includes(ch)) {
      if (!(juntarSeguidos && ultimoFoiSep)) partes.push(atual);
      atual = "";
      ultimoFoiSep = true;
      continue;
    }
    atual += ch;
    ultimoFoiSep = false;
  }
  partes.push(atual);
  return partes;
}

/**
 * "Texto para colunas": o texto de cada célula da 1ª coluna do intervalo é dividido e as partes vão para ela e as da direita,
 * interpretadas como se digitadas (número, data, %). `ocupadas` conta as células da direita que já tinham algo e serão sobrescritas.
 */
export function mudancasTextoParaColunas(planilha: Planilha, aba: Aba, i: Intervalo, separadores: string[], juntarSeguidos: boolean, regiao: Regiao = PT_BR): { mudancas: Mudanca[]; ocupadas: number; colunas: number } {
  const m: Mudanca[] = [];
  let ocupadas = 0;
  let colunas = 1;
  if (!separadores.length) return { mudancas: m, ocupadas, colunas };
  for (let l = i.l1; l <= i.l2; l++) {
    const cel = aba.celulas.get(chave(l, i.c1));
    if (!cel || cel.formula !== undefined || typeof cel.valor !== "string") continue;
    const partes = dividirTexto(cel.valor, separadores, juntarSeguidos);
    if (partes.length < 2) continue;
    colunas = Math.max(colunas, partes.length);
    partes.forEach((t, j) => {
      const c = i.c1 + j;
      if (j > 0) {
        const ali = aba.celulas.get(chave(l, c));
        if (ali && (ali.valor !== null || ali.formula !== undefined)) ocupadas++;
      }
      m.push(mudancaTexto(planilha, aba, l, c, t.trim() === "" ? "" : t, regiao));
    });
  }
  return { mudancas: m, ocupadas, colunas };
}

/** A origem da fórmula matricial (Ctrl+Shift+Enter) que cobre a célula, se houver. */
export function matrizDaCelula(aba: Aba, l: number, c: number): { l: number; c: number; filas: number; cols: number } | null {
  const cel = aba.celulas.get(chave(l, c));
  const o = cel?.matriz ? { l, c } : cel?.deOrigem;
  if (!o) return null;
  const m = aba.celulas.get(chave(o.l, o.c))?.matriz;
  if (!m || l >= o.l + m.filas || c >= o.c + m.cols) return null;
  return { ...o, ...m };
}

/**
 * Ctrl+Shift+Enter: a fórmula vai para o canto do intervalo como matricial de tamanho fixo; as outras células do intervalo
 * ficam vazias (o cálculo as preenche). Devolve null se o texto não é fórmula.
 */
export function mudancasMatriz(planilha: Planilha, aba: Aba, i: Intervalo, texto: string, regiao: Regiao = PT_BR): Mudanca[] | null {
  const origem = mudancaTexto(planilha, aba, i.l1, i.c1, texto, regiao);
  if (origem.depois?.formula === undefined) return null;
  const filas = i.l2 - i.l1 + 1;
  const cols = i.c2 - i.c1 + 1;
  origem.depois = { ...origem.depois };
  origem.depois.matriz = { filas, cols };
  delete origem.depois.derrame;
  delete origem.depois.dinamica;
  const m: Mudanca[] = [origem];
  for (let l = i.l1; l <= i.l2; l++) {
    for (let c = i.c1; c <= i.c2; c++) {
      if (l === i.l1 && c === i.c1) continue;
      const antes = aba.celulas.get(chave(l, c));
      if (!antes) continue;
      m.push(mudanca(aba, l, c, antes.estilo ? { valor: null, texto: "", estilo: antes.estilo } : undefined));
    }
  }
  return m;
}

/** Ctrl+D / Ctrl+R: repete a primeira linha (ou coluna) da seleção nas demais. */
export function mudancasPreencher(aba: Aba, i: Intervalo, sentido: "baixo" | "direita"): Mudanca[] {
  const m: Mudanca[] = [];
  const copia = (origem: Celula | undefined, dl: number, dc: number): Celula | undefined =>
    !origem ? undefined : origem.formula === undefined ? { ...origem } : { ...origem, formula: copiarFormula(origem.formula, dl, dc) };
  if (sentido === "baixo") {
    for (let c = i.c1; c <= i.c2; c++) {
      const origem = aba.celulas.get(chave(i.l1, c));
      for (let l = i.l1 + 1; l <= i.l2; l++) m.push(mudanca(aba, l, c, copia(origem, l - i.l1, 0)));
    }
  } else {
    for (let l = i.l1; l <= i.l2; l++) {
      const origem = aba.celulas.get(chave(l, i.c1));
      for (let c = i.c1 + 1; c <= i.c2; c++) m.push(mudanca(aba, l, c, copia(origem, 0, c - i.c1)));
    }
  }
  return m;
}

/** Oculta ou reexibe linhas/colunas. Reexibir também alcança as vizinhas, porque uma oculta não dá para selecionar. */
export function ocultarReexibir(aba: Aba, eixo: "linhas" | "colunas", de: number, ate: number, ocultar: boolean): Comando {
  const alvo = (): Set<number> => (eixo === "linhas" ? aba.ocultaLinhas : aba.ocultaColunas);
  const antes = new Set(alvo());
  return {
    rotulo: ocultar ? "Ocultar" : "Reexibir",
    fazer() {
      const s = alvo();
      for (let k = ocultar ? de : Math.max(0, de - 1); k <= (ocultar ? ate : ate + 1); k++) {
        if (ocultar) s.add(k);
        else s.delete(k);
      }
    },
    desfazer() {
      const s = alvo();
      s.clear();
      for (const k of antes) s.add(k);
    },
  };
}

/** Tira só a formatação (volta ao estilo padrão) e mantém o valor. */
export function mudancasLimparFormato(planilha: Planilha, aba: Aba, i: Intervalo, regiao: Regiao = PT_BR): Mudanca[] {
  const m: Mudanca[] = [];
  for (const [l, c] of celulasDoIntervalo(i)) {
    const antes = aba.celulas.get(chave(l, c));
    if (!antes || (antes.estilo === 0 && !antes.rico)) continue;
    const depois: Celula = { ...antes, estilo: 0 };
    delete depois.rico;
    depois.texto = antes.erro ? antes.texto : formatarValor(antes.valor, planilha.estilos[0]?.formato ?? "General", regiao);
    m.push(mudanca(aba, l, c, depois));
  }
  return m;
}

/** Σ: com várias células selecionadas, soma cada coluna na linha de baixo; com uma só, soma os números acima (ou à esquerda). */
export function mudancasAutoSoma(planilha: Planilha, aba: Aba, i: Intervalo, regiao: Regiao = PT_BR): Mudanca[] {
  const num = (l: number, c: number): boolean => typeof aba.celulas.get(chave(l, c))?.valor === "number";
  const ref = (l1: number, c1: number, l2: number, c2: number): string => `${indiceParaColuna(c1)}${l1 + 1}:${indiceParaColuna(c2)}${l2 + 1}`;
  const unica = i.l1 === i.l2 && i.c1 === i.c2;
  if (!unica) {
    const m: Mudanca[] = [];
    for (let c = i.c1; c <= i.c2; c++) {
      let tem = false;
      for (let l = i.l1; l <= i.l2; l++) if (num(l, c)) tem = true;
      if (tem) m.push(mudancaTexto(planilha, aba, i.l2 + 1, c, `=SUM(${ref(i.l1, c, i.l2, c)})`, regiao));
    }
    return m;
  }
  let l = i.l1 - 1;
  while (l >= 0 && num(l, i.c1)) l--;
  if (l + 1 < i.l1) return [mudancaTexto(planilha, aba, i.l1, i.c1, `=SUM(${ref(l + 1, i.c1, i.l1 - 1, i.c1)})`, regiao)];
  let c = i.c1 - 1;
  while (c >= 0 && num(i.l1, c)) c--;
  if (c + 1 < i.c1) return [mudancaTexto(planilha, aba, i.l1, i.c1, `=SUM(${ref(i.l1, c + 1, i.l1, i.c1 - 1)})`, regiao)];
  return [];
}

// ---------------------------------------------------------------- mesclagem

export function mesclar(aba: Aba, i: Intervalo): Comando {
  const antes = aba.mesclagens.map((m) => ({ ...m }));
  const conteudo = [...aba.celulas.entries()].filter(([k]) => {
    const [l, c] = k.split(",").map(Number) as [number, number];
    return l >= i.l1 && l <= i.l2 && c >= i.c1 && c <= i.c2 && !(l === i.l1 && c === i.c1);
  });
  const removidas = conteudo.filter(([, cel]) => cel.valor !== null).map(([k, cel]) => [k, cel] as const);
  return {
    rotulo: "Mesclar células",
    fazer() {
      aba.mesclagens = aba.mesclagens.filter((m) => !(m.l1 <= i.l2 && m.l2 >= i.l1 && m.c1 <= i.c2 && m.c2 >= i.c1));
      aba.mesclagens.push({ ...i });
      for (const [k] of removidas) aba.celulas.delete(k); // o Excel mantém só o valor do canto superior esquerdo
    },
    desfazer() {
      aba.mesclagens = antes.map((m) => ({ ...m }));
      for (const [k, cel] of removidas) aba.celulas.set(k, cel);
    },
  };
}

export function desmesclar(aba: Aba, i: Intervalo): Comando {
  const antes = aba.mesclagens.map((m) => ({ ...m }));
  return {
    rotulo: "Desfazer mesclagem",
    fazer() {
      aba.mesclagens = aba.mesclagens.filter((m) => !(m.l1 <= i.l2 && m.l2 >= i.l1 && m.c1 <= i.c2 && m.c2 >= i.c1));
    },
    desfazer() {
      aba.mesclagens = antes.map((m) => ({ ...m }));
    },
  };
}

// ---------------------------------------------------------------- inserir / excluir linhas e colunas

interface FotoAba {
  celulas: Map<string, Celula>;
  largurasColunas: Map<number, number>;
  alturasLinhas: Map<number, number>;
  mesclagens: Intervalo[];
  ocultaLinhas: Set<number>;
  ocultaColunas: Set<number>;
  nivelLinhas: Map<number, number> | undefined;
  nivelColunas: Map<number, number> | undefined;
  congelarLinhas: number;
  congelarColunas: number;
  linhas: number;
  colunas: number;
  condicionais: RegraCondicional[];
  validacoes: Validacao[];
  tabelas: Tabela[];
  comentarios: Map<string, Comentario> | undefined;
  links: Map<string, Link> | undefined;
  filtro: Filtro | undefined;
  preservado: Preservado | undefined;
  tabelasDeDados: Aba["tabelasDeDados"];
  cenarios: Aba["cenarios"];
  vistas: Aba["vistas"];
  objetos: Array<[Flutuante, Partial<Pick<Grafico, "l" | "c" | "series" | "xmlOriginal">>]>;
}

function foto(a: Aba): FotoAba {
  return {
    celulas: new Map(a.celulas), largurasColunas: new Map(a.largurasColunas), alturasLinhas: new Map(a.alturasLinhas),
    mesclagens: a.mesclagens.map((m) => ({ ...m })), ocultaLinhas: new Set(a.ocultaLinhas), ocultaColunas: new Set(a.ocultaColunas),
    nivelLinhas: a.nivelLinhas ? new Map(a.nivelLinhas) : undefined, nivelColunas: a.nivelColunas ? new Map(a.nivelColunas) : undefined,
    congelarLinhas: a.congelarLinhas, congelarColunas: a.congelarColunas, linhas: a.linhas, colunas: a.colunas,
    condicionais: [...(a.condicionais ?? [])],
    validacoes: [...(a.validacoes ?? [])],
    tabelas: [...(a.tabelas ?? [])],
    comentarios: a.comentarios ? new Map(a.comentarios) : undefined,
    links: a.links ? new Map(a.links) : undefined,
    filtro: a.filtro,
    preservado: a.preservado,
    tabelasDeDados: a.tabelasDeDados,
    cenarios: a.cenarios,
    vistas: a.vistas,
    objetos: [...(a.graficos ?? []), ...(a.imagens ?? []), ...(a.controles ?? [])].map((o) => [o, o.tipo === "imagem" ? { l: o.l, c: o.c } : o.tipo === "controle" ? { l: o.l, c: o.c, celula: o.celula } : { l: o.l, c: o.c, series: o.series, xmlOriginal: o.xmlOriginal }]),
  };
}

function restaurar(a: Aba, f: FotoAba): void {
  a.celulas = new Map(f.celulas);
  a.largurasColunas = new Map(f.largurasColunas);
  a.alturasLinhas = new Map(f.alturasLinhas);
  a.mesclagens = f.mesclagens.map((m) => ({ ...m }));
  a.ocultaLinhas = new Set(f.ocultaLinhas);
  a.ocultaColunas = new Set(f.ocultaColunas);
  a.nivelLinhas = f.nivelLinhas ? new Map(f.nivelLinhas) : undefined;
  a.nivelColunas = f.nivelColunas ? new Map(f.nivelColunas) : undefined;
  if (a.tabelasDeDados || f.tabelasDeDados) a.tabelasDeDados = f.tabelasDeDados;
  if (a.cenarios || f.cenarios) a.cenarios = f.cenarios;
  if (a.vistas || f.vistas) a.vistas = f.vistas;
  a.congelarLinhas = f.congelarLinhas;
  a.congelarColunas = f.congelarColunas;
  a.linhas = f.linhas;
  a.colunas = f.colunas;
  if (a.condicionais || f.condicionais.length) a.condicionais = [...f.condicionais];
  if (a.validacoes || f.validacoes.length) a.validacoes = [...f.validacoes];
  if (a.tabelas || f.tabelas.length) a.tabelas = [...f.tabelas];
  if (a.comentarios || f.comentarios) a.comentarios = f.comentarios ? new Map(f.comentarios) : undefined;
  if (a.links || f.links) a.links = f.links ? new Map(f.links) : undefined;
  for (const [o, p] of f.objetos) Object.assign(o, p);
  if (a.filtro || f.filtro) a.filtro = f.filtro;
  if (a.preservado || f.preservado) a.preservado = f.preservado;
}

/** Comando de mudança de estrutura: guarda uma foto antes/depois, então desfazer é sempre exato. */
function comandoEstrutura(aba: Aba, rotulo: string, operar: () => void, planilha?: Planilha): Comando {
  let antes: FotoAba | null = null;
  let depois: FotoAba | null = null;
  // Fórmulas de outras abas também são reescritas, então elas entram na foto.
  type FotoDeOutra = [Aba, Map<string, Celula>, Preservado | undefined];
  const graficosAgora = (): Array<[Grafico, SerieGrafico[], string | undefined]> => (planilha ? planilha.abas.flatMap((a) => (a.graficos ?? []).map((g): [Grafico, SerieGrafico[], string | undefined] => [g, g.series, g.xmlOriginal])) : []);
  // as células ligadas aos controles são referências também
  const ligadasAgora = (): Array<[Controle, string | undefined]> => (planilha ? planilha.abas.flatMap((a) => (a.controles ?? []).map((c): [Controle, string | undefined] => [c, c.celula])) : []);
  const voltaLigadas = (l: ReturnType<typeof ligadasAgora>): void => l.forEach(([c, r]) => void (c.celula = r));
  let ligadasAntes: ReturnType<typeof ligadasAgora> = [];
  let ligadasDepois: ReturnType<typeof ligadasAgora> = [];
  const voltaGraficos = (l: ReturnType<typeof graficosAgora>): void => l.forEach(([g, s, x]) => Object.assign(g, { series: s, xmlOriginal: x }));
  let graficosAntes: ReturnType<typeof graficosAgora> = [];
  let graficosDepois: ReturnType<typeof graficosAgora> = [];
  const outras = (): FotoDeOutra[] => (planilha ? planilha.abas.filter((a) => a !== aba).map((a): FotoDeOutra => [a, new Map(a.celulas), a.preservado]) : []);
  // listas de nomes são trocadas por inteiro (nunca mexidas no lugar), então guardar a referência basta
  // (as definições de tabela dinâmica também: apontam para células de outra aba)
  type Dono = { nomes?: NomeDefinido[] | undefined; dinamica?: Aba["dinamica"] };
  let inspecaoAntes: NomeDefinido[] | undefined;
  let inspecaoDepois: NomeDefinido[] | undefined;
  const nomesAgora = (): Array<[Dono, NomeDefinido[] | undefined, Aba["dinamica"]]> => (planilha ? [planilha as Dono, ...planilha.abas].map((d) => [d, d.nomes, d.dinamica]) : []);
  let nomesAntes: ReturnType<typeof nomesAgora> = [];
  let nomesDepois: ReturnType<typeof nomesAgora> = [];
  const voltaNomes = (l: ReturnType<typeof nomesAgora>): void => {
    for (const [d, n, din] of l) {
      d.nomes = n;
      if (d.dinamica || din) d.dinamica = din;
    }
  };
  let outrasAntes: FotoDeOutra[] = [];
  let outrasDepois: FotoDeOutra[] = [];
  const volta = (l: FotoDeOutra[]): void => {
    for (const [a, m, p] of l) {
      a.celulas = new Map(m);
      if (a.preservado || p) a.preservado = p;
    }
  };
  return {
    rotulo,
    fazer() {
      if (!depois) {
        antes = foto(aba);
        outrasAntes = outras();
        nomesAntes = nomesAgora();
        graficosAntes = graficosAgora();
        ligadasAntes = ligadasAgora();
        inspecaoAntes = planilha?.inspecao;
        operar();
        inspecaoDepois = planilha?.inspecao;
        depois = foto(aba);
        outrasDepois = outras();
        nomesDepois = nomesAgora();
        graficosDepois = graficosAgora();
        ligadasDepois = ligadasAgora();
      } else {
        restaurar(aba, depois);
        volta(outrasDepois);
        voltaNomes(nomesDepois);
        voltaGraficos(graficosDepois);
        voltaLigadas(ligadasDepois);
        if (planilha && inspecaoDepois) planilha.inspecao = inspecaoDepois;
      }
    },
    desfazer() {
      if (antes) restaurar(aba, antes);
      volta(outrasAntes);
      voltaNomes(nomesAntes);
      voltaGraficos(graficosAntes);
      voltaLigadas(ligadasAntes);
      if (planilha && inspecaoAntes) planilha.inspecao = inspecaoAntes;
    },
  };
}

/** Reescreve as referências das fórmulas de todas as abas depois de inserir/excluir linhas ou colunas. */
function ajustarFormulas(planilha: Planilha | undefined, aba: Aba, eixo: "l" | "c", em: number, n: number, modo: "inserir" | "excluir", banda?: readonly [number, number]): void {
  if (!planilha) return;
  for (const a of planilha.abas) {
    for (const [k, cel] of a.celulas) {
      if (cel.formula === undefined) continue;
      const nova = deslocarReferencias(cel.formula, a.nome, aba.nome, eixo, em, n, modo, banda);
      if (nova !== cel.formula) a.celulas.set(k, { ...cel, formula: nova });
    }
  }
  // os dados dos gráficos também são referências (listas trocadas por inteiro, para o desfazer devolver a original)
  for (const a of planilha.abas) {
    for (const g of a.graficos ?? []) {
      let mudou = false;
      const series = g.series.map((s) => {
        const nova = { ...s };
        for (const k of ["nomeRef", "categorias", "valores", "x", "tamanhos"] as const) {
          const antes = s[k];
          if (!antes) continue;
          const depois = deslocarReferencias(antes, a.nome, aba.nome, eixo, em, n, modo, banda);
          if (depois === antes || depois.includes("#REF!")) continue; // dados apagados: fica o que o gráfico já mostrava
          nova[k] = depois;
          mudou = true;
        }
        return nova;
      });
      if (!mudou) continue;
      g.series = series;
      delete g.xmlOriginal;
    }
  }
  for (const a of planilha.abas) if (a.controles) deslocarControles(a.controles, a.nome, aba.nome, eixo, em, n, modo, banda);
  if (!banda) for (const a of planilha.abas) if (a.preservado) a.preservado = deslocarFormulasPreservadas(a.preservado, a.nome, aba.nome, eixo, em, n, modo);
  if (!banda) for (const a of planilha.abas) if (a.dinamica && a.dinamica.origem.toLowerCase() === aba.nome.toLowerCase()) a.dinamica = deslocarDinamica(a.dinamica, eixo, em, n, modo);
  // cenários e tabelas de dados guardam endereços da própria aba
  const andar = (r: string): string => deslocarReferencias(r, aba.nome, aba.nome, eixo, em, n, modo, banda);
  const valido = (r: string | undefined): boolean => !r?.includes("#REF!");
  if (aba.tabelasDeDados) {
    aba.tabelasDeDados = aba.tabelasDeDados.map((t) => ({ ref: andar(t.ref), linha: t.linha && andar(t.linha), coluna: t.coluna && andar(t.coluna) })).filter((t) => valido(t.ref) && valido(t.linha) && valido(t.coluna));
  }
  if (aba.cenarios) aba.cenarios = aba.cenarios.map((c) => ({ ...c, celulas: c.celulas.map((x) => ({ ...x, ref: andar(x.ref) })).filter((x) => valido(x.ref)) })).filter((c) => c.celulas.length);
  // nomes definidos também apontam para células
  const ajustar = (dono: { nomes?: NomeDefinido[] | undefined }, abaDoNome: string): void => {
    if (dono.nomes) dono.nomes = dono.nomes.map((x) => ({ ...x, ref: deslocarReferencias(x.ref, abaDoNome, aba.nome, eixo, em, n, modo, banda) }));
  };
  ajustar(planilha, "\u0000");
  if (planilha.inspecao) planilha.inspecao = planilha.inspecao.map((x) => ({ ...x, ref: deslocarReferencias(x.ref, "\u0000", aba.nome, eixo, em, n, modo, banda) }));
  for (const a of planilha.abas) ajustar(a, a.nome);
}

function deslocar(aba: Aba, eixo: "l" | "c", em: number, n: number, modo: "inserir" | "excluir"): void {
  const mapa = (i: number): number => {
    if (modo === "inserir") return i >= em ? i + n : i;
    return i < em ? i : i >= em + n ? i - n : -1;
  };
  const novas = new Map<string, Celula>();
  for (const [k, cel] of aba.celulas) {
    const [l, c] = k.split(",").map(Number) as [number, number];
    const i = mapa(eixo === "l" ? l : c);
    if (i < 0) continue;
    novas.set(eixo === "l" ? chave(i, c) : chave(l, i), cel);
  }
  aba.celulas = novas;
  // notas e links andam com a célula
  const remapCelulas = <T,>(m: Map<string, T> | undefined): Map<string, T> | undefined => {
    if (!m) return m;
    const r = new Map<string, T>();
    for (const [k, x] of m) {
      const [l, c] = k.split(",").map(Number) as [number, number];
      const i = mapa(eixo === "l" ? l : c);
      if (i >= 0) r.set(eixo === "l" ? chave(i, c) : chave(l, i), x);
    }
    return r.size ? r : undefined;
  };
  aba.comentarios = remapCelulas(aba.comentarios);
  aba.links = remapCelulas(aba.links);
  const remapMapa = (m: Map<number, number>): Map<number, number> => {
    const r = new Map<number, number>();
    for (const [i, v] of m) {
      const j = mapa(i);
      if (j >= 0) r.set(j, v);
    }
    return r;
  };
  const remapSet = (s: Set<number>): Set<number> => {
    const r = new Set<number>();
    for (const i of s) {
      const j = mapa(i);
      if (j >= 0) r.add(j);
    }
    return r;
  };
  const a1 = eixo === "l" ? "l1" : "c1";
  const a2 = eixo === "l" ? "l2" : "c2";
  const novasM: Intervalo[] = [];
  for (const m of aba.mesclagens) {
    const ini = m[a1];
    const fim = m[a2];
    let ni: number;
    let nf: number;
    if (modo === "inserir") {
      ni = ini >= em ? ini + n : ini;
      nf = fim >= em ? fim + n : fim;
    } else {
      ni = ini < em ? ini : ini >= em + n ? ini - n : em;
      nf = fim < em ? fim : fim >= em + n ? fim - n : em - 1;
    }
    if (nf < ni) continue;
    const nm = { ...m, [a1]: ni, [a2]: nf };
    if (nm.l1 === nm.l2 && nm.c1 === nm.c2) continue;
    novasM.push(nm);
  }
  aba.mesclagens = novasM;
  if (aba.condicionais) {
    const mover = (i: Intervalo): Intervalo | null => {
      const ini = i[a1];
      const fim = i[a2];
      const ni = modo === "inserir" ? (ini >= em ? ini + n : ini) : ini < em ? ini : ini >= em + n ? ini - n : em;
      const nf = modo === "inserir" ? (fim >= em ? fim + n : fim) : fim < em ? fim : fim >= em + n ? fim - n : em - 1;
      return nf < ni ? null : { ...i, [a1]: ni, [a2]: nf };
    };
    aba.condicionais = aba.condicionais.flatMap((r) => {
      const intervalos = r.intervalos.map(mover).filter((x): x is Intervalo => x !== null);
      if (!intervalos.length) return [];
      const formulas = r.formulas?.map((f) => deslocarReferencias(f, aba.nome, aba.nome, eixo, em, n, modo));
      return [{ ...r, intervalos, ...(formulas ? { formulas } : {}) }];
    });
  }
  if (aba.tabelas) {
    aba.tabelas = aba.tabelas.flatMap((t) => {
      const i = t.intervalo;
      const ini = i[a1];
      const fim = i[a2];
      const ni = modo === "inserir" ? (ini >= em ? ini + n : ini) : ini < em ? ini : ini >= em + n ? ini - n : em;
      const nf = modo === "inserir" ? (fim >= em ? fim + n : fim) : fim < em ? fim : fim >= em + n ? fim - n : em - 1;
      // sem o cabeçalho ou sem corpo, a tabela deixa de existir (as células ficam)
      if (nf < ni || (eixo === "l" && t.cabecalho && modo === "excluir" && i.l1 >= em && i.l1 < em + n)) return [];
      const novo = { ...i, [a1]: ni, [a2]: nf };
      let totaisColunas = t.totaisColunas;
      if (eixo === "c" && totaisColunas) {
        const lista = [...totaisColunas];
        if (modo === "inserir" && em > i.c1 && em <= i.c2) lista.splice(em - i.c1, 0, ...Array.from({ length: n }, () => ({})));
        if (modo === "excluir") lista.splice(Math.max(0, em - i.c1), Math.max(0, Math.min(em + n, i.c2 + 1) - Math.max(em, i.c1)));
        totaisColunas = lista;
      }
      return [{ ...t, intervalo: novo, ...(totaisColunas ? { totaisColunas } : {}) }];
    });
  }
  if (aba.validacoes) {
    const mover = (i: Intervalo): Intervalo | null => {
      const ini = i[a1];
      const fim = i[a2];
      const ni = modo === "inserir" ? (ini >= em ? ini + n : ini) : ini < em ? ini : ini >= em + n ? ini - n : em;
      const nf = modo === "inserir" ? (fim >= em ? fim + n : fim) : fim < em ? fim : fim >= em + n ? fim - n : em - 1;
      return nf < ni ? null : { ...i, [a1]: ni, [a2]: nf };
    };
    const ref = (f: string | undefined): string | undefined => (f === undefined || /^"/.test(f) ? f : deslocarReferencias(f, aba.nome, aba.nome, eixo, em, n, modo));
    aba.validacoes = aba.validacoes.flatMap((v) => {
      const intervalos = v.intervalos.map(mover).filter((x): x is Intervalo => x !== null);
      return intervalos.length ? [{ ...v, intervalos, formula1: ref(v.formula1), formula2: ref(v.formula2) }] : [];
    });
  }
  if (aba.filtro) aba.filtro = deslocarFiltro(aba.filtro, eixo, em, n, modo);
  if (aba.preservado) aba.preservado = deslocarPosicoes(aba.preservado, eixo, em, n, modo);
  for (const o of [...(aba.graficos ?? []), ...(aba.imagens ?? []), ...(aba.controles ?? [])]) {
    const i = o[eixo];
    o[eixo] = modo === "inserir" ? (i >= em ? i + n : i) : i < em ? i : Math.max(em, i - n);
  }
  if (aba.vistas) {
    aba.vistas = aba.vistas.map((x) => ({
      ...x,
      ...(eixo === "l" ? { ocultaLinhas: remapSet(x.ocultaLinhas) } : { ocultaColunas: remapSet(x.ocultaColunas) }),
      ...(x.filtro ? { filtro: deslocarFiltro(x.filtro, eixo, em, n, modo) } : {}),
    }));
  }
  if (eixo === "l") {
    aba.alturasLinhas = remapMapa(aba.alturasLinhas);
    aba.ocultaLinhas = remapSet(aba.ocultaLinhas);
    if (aba.nivelLinhas) aba.nivelLinhas = remapMapa(aba.nivelLinhas);
    aba.congelarLinhas = modo === "inserir" ? (em < aba.congelarLinhas ? aba.congelarLinhas + n : aba.congelarLinhas) : Math.max(0, aba.congelarLinhas - Math.max(0, Math.min(aba.congelarLinhas, em + n) - em));
    aba.linhas = Math.max(0, modo === "inserir" ? aba.linhas + n : aba.linhas - n);
  } else {
    aba.largurasColunas = remapMapa(aba.largurasColunas);
    aba.ocultaColunas = remapSet(aba.ocultaColunas);
    if (aba.nivelColunas) aba.nivelColunas = remapMapa(aba.nivelColunas);
    aba.congelarColunas = modo === "inserir" ? (em < aba.congelarColunas ? aba.congelarColunas + n : aba.congelarColunas) : Math.max(0, aba.congelarColunas - Math.max(0, Math.min(aba.congelarColunas, em + n) - em));
    aba.colunas = Math.max(0, modo === "inserir" ? aba.colunas + n : aba.colunas - n);
  }
}

const estruturar = (aba: Aba, rotulo: string, eixo: "l" | "c", em: number, n: number, modo: "inserir" | "excluir", planilha?: Planilha): Comando =>
  comandoEstrutura(aba, rotulo, () => {
    deslocar(aba, eixo, em, n, modo);
    ajustarFormulas(planilha, aba, eixo, em, n, modo);
  }, planilha);

/** Com `planilha`, as referências nas fórmulas (de qualquer aba) acompanham o deslocamento. */
export const inserirLinhas = (aba: Aba, em: number, n = 1, planilha?: Planilha): Comando => estruturar(aba, "Inserir linhas", "l", em, n, "inserir", planilha);
export const excluirLinhas = (aba: Aba, em: number, n = 1, planilha?: Planilha): Comando => estruturar(aba, "Excluir linhas", "l", em, n, "excluir", planilha);
export const inserirColunas = (aba: Aba, em: number, n = 1, planilha?: Planilha): Comando => estruturar(aba, "Inserir colunas", "c", em, n, "inserir", planilha);
export const excluirColunas = (aba: Aba, em: number, n = 1, planilha?: Planilha): Comando => estruturar(aba, "Excluir colunas", "c", em, n, "excluir", planilha);

export type EmpurrarCelulas = "direita" | "baixo" | "esquerda" | "cima";

/**
 * Inserir (`direita`, `baixo`) ou excluir (`esquerda`, `cima`) só as células do intervalo, empurrando as vizinhas.
 * Fórmulas, nomes, gráficos, notas, links, mesclagens, validações e regras que cabem na faixa empurrada acompanham.
 * Devolve o motivo quando não dá (tabela, matriz ou mesclagem cortada ao meio), como o Excel.
 */
export function empurrarCelulas(planilha: Planilha, aba: Aba, r: Intervalo, para: EmpurrarCelulas): Comando | string {
  const eixo = para === "baixo" || para === "cima" ? "l" : "c";
  const modo = para === "baixo" || para === "direita" ? "inserir" : "excluir";
  const [a1, a2, b1, b2] = eixo === "l" ? (["l1", "l2", "c1", "c2"] as const) : (["c1", "c2", "l1", "l2"] as const);
  const em = r[a1];
  const n = r[a2] - em + 1;
  const banda = [r[b1], r[b2]] as const;
  const naBanda = (i: Intervalo): boolean => i[b1] >= banda[0] && i[b2] <= banda[1];
  const toca = (i: Intervalo): boolean => i[a2] >= em && i[b1] <= banda[1] && i[b2] >= banda[0];
  // o que é uma peça só tem de andar inteiro, ou ficar fora do caminho
  const inteiro = (i: Intervalo): boolean => !toca(i) || (naBanda(i) && i[a1] >= (modo === "inserir" ? em : em + n)) || (modo === "excluir" && naBanda(i) && i[a1] >= em && i[a2] < em + n);
  if (aba.dinamica) return "Não dá para empurrar células numa tabela dinâmica.";
  if (aba.mesclagens.some((m) => !inteiro(m))) return "Há células mescladas no caminho. Desfaça a mesclagem e tente de novo.";
  if (aba.tabelas?.some((t) => !inteiro(t.intervalo)) || (aba.filtro && !inteiro(aba.filtro.intervalo))) return "Isso cortaria uma tabela ou um filtro ao meio. Insira ou exclua a linha ou a coluna inteira.";
  const limite = eixo === "l" ? 1_048_576 : 16_384;
  for (const [k, cel] of aba.celulas) {
    const v = k.indexOf(",");
    const p = { l: +k.slice(0, v), c: +k.slice(v + 1) };
    if (cel.matriz && !inteiro({ l1: p.l, c1: p.c, l2: p.l + cel.matriz.filas - 1, c2: p.c + cel.matriz.cols - 1 })) return "Isso cortaria uma fórmula matricial ao meio.";
    const outro = eixo === "l" ? p.c : p.l;
    if (modo === "inserir" && outro >= banda[0] && outro <= banda[1] && p[eixo] >= em && p[eixo] + n >= limite && (cel.valor !== null || cel.formula)) return "Há dados no fim da planilha, e eles sairiam dela.";
  }
  const mover = (i: Intervalo): Intervalo | null => {
    if (!naBanda(i) || i[a2] < em) return i;
    const ini = i[a1], fim = i[a2];
    const ni = modo === "inserir" ? (ini >= em ? ini + n : ini) : ini < em ? ini : ini >= em + n ? ini - n : em;
    const nf = modo === "inserir" ? Math.min(fim + n, limite - 1) : fim >= em + n ? fim - n : em - 1;
    return nf < ni ? null : { ...i, [a1]: ni, [a2]: nf };
  };
  const moverChaves = <T,>(m: Map<string, T>): Map<string, T> => {
    const novo = new Map<string, T>();
    for (const [k, x] of m) {
      const v = k.indexOf(",");
      const l = +k.slice(0, v), c = +k.slice(v + 1);
      const j = mover({ l1: l, c1: c, l2: l, c2: c });
      if (j) novo.set(chave(j.l1, j.c1), x);
    }
    return novo;
  };
  const moverLista = <T extends { intervalos: Intervalo[] }>(lista: T[]): T[] =>
    lista.flatMap((x) => {
      const intervalos = x.intervalos.map(mover).filter((i): i is Intervalo => i !== null);
      return intervalos.length ? [{ ...x, intervalos }] : [];
    });
  const ref = (f: string): string => (f.startsWith('"') ? f : deslocarReferencias(f, aba.nome, aba.nome, eixo, em, n, modo, banda));
  return comandoEstrutura(aba, modo === "inserir" ? "Inserir células" : "Excluir células", () => {
    aba.celulas = moverChaves(aba.celulas);
    if (aba.comentarios) aba.comentarios = moverChaves(aba.comentarios);
    if (aba.links) aba.links = moverChaves(aba.links);
    aba.mesclagens = aba.mesclagens.map(mover).filter((i): i is Intervalo => i !== null);
    if (aba.condicionais) aba.condicionais = moverLista(aba.condicionais).map((x) => (x.formulas ? { ...x, formulas: x.formulas.map(ref) } : x));
    if (aba.validacoes) aba.validacoes = moverLista(aba.validacoes).map((x) => ({ ...x, formula1: x.formula1 && ref(x.formula1), formula2: x.formula2 && ref(x.formula2) }));
    if (aba.tabelas) aba.tabelas = aba.tabelas.flatMap((t) => {
      const intervalo = mover(t.intervalo);
      return intervalo ? [{ ...t, intervalo }] : [];
    });
    if (aba.filtro) {
      const f = aba.filtro;
      const intervalo = mover(f.intervalo);
      const dc = (intervalo?.c1 ?? 0) - f.intervalo.c1;
      const andar = <T,>(m: Map<number, T>): Map<number, T> => new Map([...m].map(([c, x]) => [c + dc, x]));
      aba.filtro = intervalo ? { ...f, intervalo, colunas: andar(f.colunas), ...(f.condicoes ? { condicoes: andar(f.condicoes) } : {}) } : undefined;
    }
    recontar(aba, aba.celulas.keys());
    ajustarFormulas(planilha, aba, eixo, em, n, modo, banda);
  }, planilha);
}

// ---------------------------------------------------------------- histórico

/** Pilha de desfazer/refazer. Fazer algo novo descarta o "refazer", como em qualquer editor. */
export class Historico {
  #passados: Comando[] = [];
  #futuros: Comando[] = [];
  readonly #limite: number;

  constructor(limite = 200) {
    this.#limite = limite;
  }

  executar(c: Comando): void {
    c.fazer();
    if (this.#grupo) this.#grupo.push(c);
    else this.#guardar(c);
  }

  #grupo: Comando[] | null = null;

  /** Daqui até `fecharGrupo`, tudo vira um passo só de desfazer (uma macro, um arrasto da barra de rolagem). */
  abrirGrupo(): void {
    this.#grupo ??= [];
  }

  fecharGrupo(rotulo: string): void {
    const cs = this.#grupo;
    this.#grupo = null;
    if (!cs?.length) return;
    const afetadas = cs.every((c) => c.afetadas) ? cs.flatMap((c) => c.afetadas!) : undefined;
    this.#guardar({ rotulo, fazer: () => cs.forEach((c) => c.fazer()), desfazer: () => [...cs].reverse().forEach((c) => c.desfazer()), ...(afetadas ? { afetadas } : {}) });
  }

  #guardar(c: Comando): void {
    this.#passados.push(c);
    if (this.#passados.length > this.#limite) this.#passados.shift();
    this.#futuros = [];
  }

  get podeDesfazer(): boolean {
    return this.#passados.length > 0;
  }

  get podeRefazer(): boolean {
    return this.#futuros.length > 0;
  }

  desfazer(): Comando | null {
    if (this.#grupo) return null;
    const c = this.#passados.pop();
    if (!c) return null;
    c.desfazer();
    this.#futuros.push(c);
    return c;
  }

  refazer(): Comando | null {
    if (this.#grupo) return null;
    const c = this.#futuros.pop();
    if (!c) return null;
    c.fazer();
    this.#passados.push(c);
    return c;
  }

  limpar(): void {
    this.#passados = [];
    this.#futuros = [];
  }
}

// ---------------------------------------------------------------- colar com fórmulas e formatos

export type ModoDeColar = "tudo" | "valores" | "formulas" | "formatos";

/** Células copiadas dentro da própria planilha: a grade (linhas × colunas) e onde ela estava. */
export interface CopiaInterna {
  celulas: Array<Array<Celula | undefined>>;
  l1: number;
  c1: number;
}

/** Guarda uma cópia das células do intervalo (os objetos são clonados: editar depois não muda a cópia). */
export function copiarCelulas(aba: Aba, i: Intervalo): CopiaInterna {
  const celulas: CopiaInterna["celulas"] = [];
  for (let l = i.l1; l <= i.l2; l++) {
    const linha: Array<Celula | undefined> = [];
    for (let c = i.c1; c <= i.c2; c++) {
      const x = aba.celulas.get(chave(l, c));
      if (x) {
        const { derrame: _d, deOrigem: _o, matriz: _m, ...resto } = x; // o derrame é da origem, não de quem copia
        // a matricial de uma célula só vai junto; a de várias não se copia em parte
        linha.push(_m && _m.filas * _m.cols === 1 ? { ...resto, matriz: _m } : resto);
      } else linha.push(undefined);
    }
    celulas.push(linha);
  }
  return { celulas, l1: i.l1, c1: i.c1 };
}

/**
 * Cola uma cópia interna a partir de `destino`. `tudo` leva fórmulas (referências deslocadas) e formatos;
 * `valores` leva só o resultado; `formulas` leva fórmulas e valores sem o formato; `formatos` só o formato.
 * Uma célula só copiada se repete por todo o intervalo `alvo` (como no Excel).
 */
export function mudancasColar(planilha: Planilha, aba: Aba, copia: CopiaInterna, alvo: Intervalo, modo: ModoDeColar, regiao: Regiao = PT_BR): Mudanca[] {
  const nl = copia.celulas.length;
  const nc = copia.celulas[0]?.length ?? 0;
  if (!nl || !nc) return [];
  const unica = nl === 1 && nc === 1;
  const l2 = unica ? Math.max(alvo.l2, alvo.l1) : alvo.l1 + nl - 1;
  const c2 = unica ? Math.max(alvo.c2, alvo.c1) : alvo.c1 + nc - 1;
  const m: Mudanca[] = [];
  for (let l = alvo.l1; l <= Math.min(l2, LIM_LINHAS_COLAR); l++) {
    for (let c = alvo.c1; c <= Math.min(c2, LIM_COLUNAS_COLAR); c++) {
      const dl = unica ? 0 : l - alvo.l1;
      const dc = unica ? 0 : c - alvo.c1;
      const origem = copia.celulas[dl]?.[dc];
      const destino = aba.celulas.get(chave(l, c));
      const fmtDe = (estilo: number): string => planilha.estilos[estilo]?.formato ?? "General";
      if (modo === "formatos") {
        const estilo = origem?.estilo ?? 0;
        if (!destino && estilo === 0) continue;
        const cel: Celula = { valor: destino?.valor ?? null, texto: "", estilo };
        if (destino?.erro) cel.erro = true;
        if (destino?.formula !== undefined) {
          cel.formula = destino.formula;
          if (destino.dinamica) cel.dinamica = true;
          if (destino.matriz) cel.matriz = destino.matriz;
          if (destino.derrame) cel.derrame = destino.derrame;
        }
        if (destino?.deOrigem) cel.deOrigem = destino.deOrigem;
        if (destino?.rico) cel.rico = destino.rico;
        cel.texto = destino?.erro ? destino.texto : formatarValor(cel.valor, fmtDe(estilo), regiao);
        m.push(mudanca(aba, l, c, cel));
        continue;
      }
      if (modo === "tudo") {
        if (!origem) {
          m.push(mudanca(aba, l, c, undefined));
          continue;
        }
        const cel: Celula = { ...origem };
        if (origem.formula !== undefined) cel.formula = copiarFormula(origem.formula, l - (copia.l1 + dl), c - (copia.c1 + dc));
        m.push(mudanca(aba, l, c, cel));
        continue;
      }
      // valores ou fórmulas: mantém o formato de quem recebe
      const estilo = destino?.estilo ?? 0;
      if (!origem) {
        m.push(destino ? mudancaLimpar(aba, l, c) : mudanca(aba, l, c, undefined));
        continue;
      }
      const cel: Celula = { valor: origem.valor, texto: origem.texto, estilo };
      if (origem.erro) cel.erro = true;
      if (modo === "formulas" && origem.formula !== undefined) {
        cel.formula = copiarFormula(origem.formula, l - (copia.l1 + dl), c - (copia.c1 + dc));
        if (origem.dinamica) cel.dinamica = true;
        if (origem.matriz) cel.matriz = origem.matriz;
      }
      if (!origem.erro) cel.texto = formatarValor(origem.valor, fmtDe(estilo), regiao);
      m.push(mudanca(aba, l, c, cel));
    }
  }
  return m;
}

export type OperacaoColar = "nenhuma" | "somar" | "subtrair" | "multiplicar" | "dividir";

/**
 * Colar especial completo (Ctrl+Alt+V): o modo de sempre e, como no Excel, transpor (linhas viram colunas),
 * pular células vazias da cópia e fazer uma conta com o que já estava no destino (somar, subtrair, multiplicar, dividir).
 */
export function mudancasColarEspecial(
  planilha: Planilha,
  aba: Aba,
  copia: CopiaInterna,
  alvo: Intervalo,
  o: { modo: ModoDeColar; transpor?: boolean; pularVazias?: boolean; operacao?: OperacaoColar },
  regiao: Regiao = PT_BR,
): Mudanca[] {
  let fonte = copia;
  if (o.transpor) {
    const nl = copia.celulas.length;
    const nc = copia.celulas[0]?.length ?? 0;
    // a célula que estava em (i, j) vai para (j, i); a fórmula anda o mesmo que a célula
    const celulas = Array.from({ length: nc }, (_, dl) =>
      Array.from({ length: nl }, (_, dc) => {
        const x = copia.celulas[dc]?.[dl];
        return x && x.formula !== undefined ? { ...x, formula: copiarFormula(x.formula, dl - dc, dc - dl) } : x;
      }),
    );
    fonte = { celulas, l1: copia.l1, c1: copia.c1 };
  }
  let m = mudancasColar(planilha, aba, fonte, alvo, o.modo, regiao);
  const nl = fonte.celulas.length;
  const nc = fonte.celulas[0]?.length ?? 0;
  const unica = nl === 1 && nc === 1;
  const origemDe = (k: string): Celula | undefined => {
    const [l, c] = k.split(",").map(Number) as [number, number];
    return unica ? fonte.celulas[0]?.[0] : fonte.celulas[l - alvo.l1]?.[c - alvo.c1];
  };
  if (o.pularVazias) m = m.filter((x) => {
    const org = origemDe(x.chave);
    return org !== undefined && org.valor !== null && org.valor !== "";
  });
  const op = o.operacao ?? "nenhuma";
  if (op !== "nenhuma" && o.modo !== "formatos") {
    const conta = (a: number, b: number): number => (op === "somar" ? a + b : op === "subtrair" ? a - b : op === "multiplicar" ? a * b : a / b);
    const sinal = op === "somar" ? "+" : op === "subtrair" ? "-" : op === "multiplicar" ? "*" : "/";
    m = m.map((x) => {
      const org = origemDe(x.chave);
      const antes = x.antes;
      // só número com número (texto do destino ou da cópia fica como o colar comum faria)
      if (!org || typeof org.valor !== "number" || org.formula !== undefined) return x;
      if (antes?.formula !== undefined) {
        const cel: Celula = { valor: antes.valor, texto: antes.texto, estilo: x.depois?.estilo ?? antes.estilo, formula: `(${antes.formula})${sinal}${org.valor}` };
        return { ...x, depois: cel };
      }
      const base = antes?.valor ?? 0;
      if (typeof base !== "number" && base !== null) return x;
      if (op === "dividir" && org.valor === 0) return { ...x, depois: { valor: "#DIV/0!", texto: "#DIV/0!", erro: true, estilo: x.depois?.estilo ?? antes?.estilo ?? 0 } };
      const valor = conta(typeof base === "number" ? base : 0, org.valor);
      const estilo = x.depois?.estilo ?? antes?.estilo ?? 0;
      return { ...x, depois: { valor, texto: formatarValor(valor, planilha.estilos[estilo]?.formato ?? "General", regiao), estilo } };
    });
  }
  return m;
}

const LIM_LINHAS_COLAR = 1048575;
const LIM_COLUNAS_COLAR = 16383;

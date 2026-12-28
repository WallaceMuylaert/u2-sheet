import { abaVazia, comandoExcluirAba, comandoNovaAba, erroDoNome } from "./abas";
import { lerArquivo, lerArquivoComSenha } from "./arquivo";
import { descriptografarSemPerguntar, estaCriptografado } from "./senha";
import { Construtor } from "./construir";
import { escreverCsv } from "./csv";
import { comandoCelulas, desmesclar, excluirColunas, excluirLinhas, Historico, inserirColunas, inserirLinhas, mesclar, mudancaEstilo, mudancasOrdenar, mudancaTexto, type AjusteEstilo, type Comando } from "./edicao";
import { comandoRenomearAba } from "./abas";
import { nomeDeTabelaLivre } from "./tabela";
import { escreverXlsx } from "./escrever";
import { escreverOds } from "./escreverOds";
import { escreverXls } from "./escreverXls";
import { escreverXlsb } from "./escreverXlsb";
import { formulaParaTela, recalcular } from "./formulas";
import { localizar } from "./localizar";
import { chave, type Aba, type Planilha, type Valor } from "./model";
import { PT_BR, type Regiao } from "./numfmt";
import { criptografar } from "./senha";
import { indiceParaColuna, lerReferencia } from "./xlsx";

/**
 * Comandos de planilha sem tela, para scripts e agentes de IA (o `u2-sheet` da linha de comando e o
 * servidor MCP usam isto). Cada mudança entra no histórico: `desfazer` e `refazer` funcionam como na tela.
 */
export interface Retangulo {
  l1: number;
  c1: number;
  l2: number;
  c2: number;
}

export interface Leitura {
  aba: string;
  /** Como "A1:C3". */
  intervalo: string;
  valores: Valor[][];
  /** Como aparece na célula (número formatado, data…). */
  textos: string[][];
  /** Fórmula de cada célula ("" se não tem), na região escolhida (`=SOMA(A1:A3)`). */
  formulas: string[][];
}

export type FormatoSaida = "xlsx" | "ods" | "csv" | "xls" | "xlsb";

export interface Formatacao {
  negrito?: boolean;
  italico?: boolean;
  sublinhado?: boolean;
  /** "#RRGGBB" ou nome simples (vermelho, azul, verde, amarelo, laranja, cinza, preto, branco). */
  cor?: string;
  fundo?: string | null;
  /** Código de formato do Excel: "0.00", "#,##0", "0%", "dd/mm/yyyy", '"R$" #,##0.00'… */
  formato?: string;
  alinhamento?: "esquerda" | "centro" | "direita" | "geral";
  tamanho?: number;
  fonte?: string;
  quebra?: boolean;
  bordas?: "todas" | "nenhuma";
}

export type OperadorRealce = "maior" | "menor" | "igual" | "diferente" | "maiorOuIgual" | "menorOuIgual" | "entre";

const CORES_POR_NOME: Record<string, string> = { vermelho: "#FF0000", azul: "#0070C0", verde: "#00B050", amarelo: "#FFFF00", laranja: "#FFC000", cinza: "#A6A6A6", preto: "#000000", branco: "#FFFFFF", roxo: "#7030A0", rosa: "#FF66CC" };
/** "#rgb", "#rrggbb" ou um nome de cor em português; outra coisa dá erro claro. */
function cor(x: string): string {
  const n = CORES_POR_NOME[x.trim().toLowerCase()];
  if (n) return n;
  const m = /^#?([0-9a-f]{6}|[0-9a-f]{3})$/i.exec(x.trim());
  if (!m) throw new Error(`Cor não reconhecida: "${x}". Use #RRGGBB ou um nome (vermelho, azul, verde…).`);
  const h = m[1]!.length === 3 ? [...m[1]!].map((d) => d + d).join("") : m[1]!;
  return `#${h.toUpperCase()}`;
}

/** Quando a planilha está na tela: as mudanças passam pelo visualizador (proteção, histórico do Ctrl+Z, redesenho). */
export interface Ganchos {
  executar(c: Comando): void;
  desfazer(): void;
  refazer(): void;
}

/** "A1", "A1:C3", "B:B" (coluna inteira até a última linha usada) ou "2:2". */
export function lerIntervalo(texto: string, aba: Aba): Retangulo {
  const [a = "", b = a] = texto.replace(/\$/g, "").toUpperCase().split(":");
  const ponta = (t: string, fim: boolean): { l: number; c: number } => {
    if (/^[A-Z]+$/.test(t)) return lerReferencia(`${t}${fim ? Math.max(1, aba.linhas) : 1}`);
    if (/^\d+$/.test(t)) return { l: Number(t) - 1, c: fim ? Math.max(0, aba.colunas - 1) : 0 };
    if (!/^[A-Z]+\d+$/.test(t)) throw new Error(`Referência inválida: "${texto}"`);
    return lerReferencia(t);
  };
  const p = ponta(a, false);
  const q = ponta(b, true);
  return { l1: Math.min(p.l, q.l), c1: Math.min(p.c, q.c), l2: Math.max(p.l, q.l), c2: Math.max(p.c, q.c) };
}

const textoDoIntervalo = (r: Retangulo): string => {
  const a = `${indiceParaColuna(r.c1)}${r.l1 + 1}`;
  const b = `${indiceParaColuna(r.c2)}${r.l2 + 1}`;
  return a === b ? a : `${a}:${b}`;
};

/** Limite de células numa leitura: protege a memória (e o contexto do agente). */
export const MAX_CELULAS_LIDAS = 20000;

export class SessaoPlanilha {
  readonly planilha: Planilha;
  readonly regiao: Regiao;
  readonly historico = new Historico();

  readonly #ganchos: Ganchos | null;

  constructor(planilha: Planilha, regiao: Regiao = PT_BR, ganchos?: Ganchos) {
    this.planilha = planilha;
    this.regiao = regiao;
    this.#ganchos = ganchos ?? null;
    recalcular(planilha, { regiao, somenteSemValor: true });
  }

  /** Abre um arquivo (xlsx, xlsm, xls, xlsb, ods, csv, html...). `senha` para os criptografados. */
  static async abrir(bytes: Uint8Array, nome?: string, senha?: string, regiao: Regiao = PT_BR): Promise<SessaoPlanilha> {
    const opcoes = nome ? { nome } : {};
    const p = senha ? await lerArquivoComSenha(bytes, senha, opcoes) : lerArquivo((estaCriptografado(bytes) && (await descriptografarSemPerguntar(bytes))) || bytes, opcoes);
    return new SessaoPlanilha(p, regiao);
  }

  /** Pasta nova, com uma aba vazia. */
  static nova(nomeDaAba = "Planilha1", regiao: Regiao = PT_BR): SessaoPlanilha {
    const k = new Construtor(regiao);
    k.aba(nomeDaAba);
    return new SessaoPlanilha(k.planilha, regiao);
  }

  /** A aba pelo nome (sem diferença de maiúsculas) ou pela posição (0 = primeira); sem nada, a primeira. */
  aba(nome?: string | number): Aba {
    const abas = this.planilha.abas;
    const a = nome === undefined || nome === "" ? abas[0] : typeof nome === "number" ? abas[nome] : abas.find((x) => x.nome.toLowerCase() === nome.toLowerCase());
    if (!a) throw new Error(`Aba não encontrada: ${String(nome)}. Abas: ${abas.map((x) => x.nome).join(", ")}`);
    return a;
  }

  abas(): Array<{ nome: string; usado: string; oculta: boolean }> {
    return this.planilha.abas.map((a) => ({
      nome: a.nome,
      usado: a.linhas && a.colunas ? textoDoIntervalo({ l1: 0, c1: 0, l2: a.linhas - 1, c2: a.colunas - 1 }) : "",
      oculta: !!a.oculta,
    }));
  }

  /** Lê um intervalo (sem intervalo: a área usada da aba). */
  ler(nomeDaAba?: string, intervalo?: string): Leitura {
    const aba = this.aba(nomeDaAba);
    const r = intervalo ? lerIntervalo(intervalo, aba) : { l1: 0, c1: 0, l2: Math.max(0, aba.linhas - 1), c2: Math.max(0, aba.colunas - 1) };
    if ((r.l2 - r.l1 + 1) * (r.c2 - r.c1 + 1) > MAX_CELULAS_LIDAS) throw new Error(`Intervalo grande demais (mais de ${MAX_CELULAS_LIDAS} células). Leia em partes.`);
    const valores: Valor[][] = [];
    const textos: string[][] = [];
    const formulas: string[][] = [];
    for (let l = r.l1; l <= r.l2; l++) {
      const v: Valor[] = [];
      const t: string[] = [];
      const f: string[] = [];
      for (let c = r.c1; c <= r.c2; c++) {
        const cel = aba.celulas.get(chave(l, c));
        v.push(cel?.valor ?? null);
        t.push(cel ? cel.texto || (cel.valor === null ? "" : String(cel.valor)) : "");
        f.push(cel?.formula ? `=${formulaParaTela(cel.formula, this.regiao)}` : "");
      }
      valores.push(v);
      textos.push(t);
      formulas.push(f);
    }
    return { aba: aba.nome, intervalo: textoDoIntervalo(r), valores, textos, formulas };
  }

  /**
   * Escreve células como se fossem digitadas: `{ A1: "Nome", B2: "=SOMA(B1:B9)", C3: "15/03/2023" }`.
   * Também aceita uma matriz a partir de uma célula: `escreverMatriz("A1", [["a", 1], ["b", 2]])`.
   */
  escrever(celulas: Record<string, string | number | boolean | null>, nomeDaAba?: string): void {
    const aba = this.aba(nomeDaAba);
    const mudancas = Object.entries(celulas).map(([ref, v]) => {
      const { l1, c1 } = lerIntervalo(ref, aba);
      return mudancaTexto(this.planilha, aba, l1, c1, v === null ? "" : typeof v === "number" ? String(v).replace(".", this.regiao.decimal) : String(v), this.regiao);
    });
    if (mudancas.length) this.executar(comandoCelulas("Escrever", mudancas), mudancas.map((m) => ({ aba, chaves: [m.chave] })));
  }

  escreverMatriz(inicio: string, linhas: Array<Array<string | number | boolean | null>>, nomeDaAba?: string): void {
    const aba = this.aba(nomeDaAba);
    const { l1, c1 } = lerIntervalo(inicio, aba);
    const celulas: Record<string, string | number | boolean | null> = {};
    linhas.forEach((linha, i) => linha.forEach((v, j) => (celulas[`${indiceParaColuna(c1 + j)}${l1 + i + 1}`] = v)));
    this.escrever(celulas, aba.nome);
  }

  /** Apaga o conteúdo de um intervalo (o formato fica). */
  limpar(intervalo: string, nomeDaAba?: string): void {
    const aba = this.aba(nomeDaAba);
    const r = lerIntervalo(intervalo, aba);
    const celulas: Record<string, null> = {};
    for (const k of aba.celulas.keys()) {
      const [l, c] = k.split(",").map(Number) as [number, number];
      if (l >= r.l1 && l <= r.l2 && c >= r.c1 && c <= r.c2) celulas[`${indiceParaColuna(c)}${l + 1}`] = null;
    }
    this.escrever(celulas, aba.nome);
  }

  novaAba(nome: string): void {
    const erro = erroDoNome(this.planilha, nome);
    if (erro) throw new Error(erro);
    this.executar(comandoNovaAba(this.planilha, this.planilha.abas.length, abaVazia(nome)));
  }

  /** Linhas ("3:5" ou "3") ou colunas ("B:C" ou "B"): inserir antes delas ou excluir. */
  estrutura(acao: "inserir" | "excluir", quais: string, nomeDaAba?: string): void {
    const aba = this.aba(nomeDaAba);
    const t = quais.replace(/\$/g, "").toUpperCase();
    const [a = "", b = a] = t.split(":");
    if (/^\d+$/.test(a) && /^\d+$/.test(b)) {
      const de = Math.min(Number(a), Number(b)) - 1;
      const n = Math.abs(Number(b) - Number(a)) + 1;
      if (de < 0) throw new Error(`Linha inválida: "${quais}"`);
      this.executar((acao === "inserir" ? inserirLinhas : excluirLinhas)(aba, de, n, this.planilha));
    } else if (/^[A-Z]+$/.test(a) && /^[A-Z]+$/.test(b)) {
      const x = lerReferencia(`${a}1`).c;
      const y = lerReferencia(`${b}1`).c;
      this.executar((acao === "inserir" ? inserirColunas : excluirColunas)(aba, Math.min(x, y), Math.abs(y - x) + 1, this.planilha));
    } else throw new Error(`Use linhas ("3:5") ou colunas ("B:C"), não "${quais}".`);
  }

  excluirAba(nome: string): void {
    if (this.planilha.abas.length < 2) throw new Error("A pasta precisa de pelo menos uma aba.");
    this.executar(comandoExcluirAba(this.planilha, this.aba(nome)));
  }

  // ---- comandos da faixa (formatar, classificar, mesclar, congelar…), cada um com desfazer

  /** Formata um intervalo: negrito, itálico, sublinhado, cor da letra e de fundo, formato de número, alinhamento, tamanho, fonte, quebra, bordas. */
  formatar(intervalo: string, f: Formatacao, nomeDaAba?: string): void {
    const aba = this.aba(nomeDaAba);
    const r = lerIntervalo(intervalo, aba);
    if ((r.l2 - r.l1 + 1) * (r.c2 - r.c1 + 1) > 100_000) throw new Error("Intervalo grande demais para formatar de uma vez (mais de 100 mil células).");
    const ajuste: AjusteEstilo = {};
    if (f.negrito !== undefined) ajuste.negrito = f.negrito;
    if (f.italico !== undefined) ajuste.italico = f.italico;
    if (f.sublinhado !== undefined) ajuste.sublinhado = f.sublinhado;
    if (f.cor) ajuste.cor = cor(f.cor);
    if (f.fundo !== undefined) ajuste.fundo = f.fundo ? cor(f.fundo) : null;
    if (f.formato) ajuste.formato = f.formato;
    if (f.alinhamento) ajuste.alinhamentoH = f.alinhamento === "esquerda" ? "left" : f.alinhamento === "direita" ? "right" : f.alinhamento === "centro" ? "center" : "general";
    if (f.tamanho) ajuste.tamanho = Math.max(1, Math.min(409, f.tamanho));
    if (f.fonte) ajuste.fonte = f.fonte;
    if (f.quebra !== undefined) ajuste.quebra = f.quebra;
    if (f.bordas === "todas") {
      const b = { estilo: "thin", cor: "#000000" };
      ajuste.bordas = { cima: b, baixo: b, esq: b, dir: b };
    } else if (f.bordas === "nenhuma") ajuste.bordas = {};
    if (!Object.keys(ajuste).length) throw new Error("Nada para formatar.");
    const mudancas = [];
    for (let l = r.l1; l <= r.l2; l++) for (let c = r.c1; c <= r.c2; c++) mudancas.push(mudancaEstilo(this.planilha, aba, l, c, ajuste, this.regiao));
    this.executar(comandoCelulas("Formatar", mudancas), [{ aba, chaves: mudancas.map((m) => m.chave) }]);
  }

  /** Classifica as linhas do intervalo pela coluna (letra), sem mexer na 1ª linha se `cabecalho`. */
  classificar(intervalo: string, coluna: string, crescente = true, cabecalho = true, nomeDaAba?: string): void {
    const aba = this.aba(nomeDaAba);
    const r = lerIntervalo(intervalo, aba);
    const c = lerReferencia(`${coluna.replace(/\d+/g, "").toUpperCase()}1`).c;
    if (c < r.c1 || c > r.c2) throw new Error(`A coluna ${coluna} não está dentro de ${intervalo}.`);
    const area = cabecalho ? { ...r, l1: r.l1 + 1 } : r;
    if (area.l2 <= area.l1) return;
    if (aba.mesclagens.some((m) => m.l2 >= area.l1 && m.l1 <= area.l2 && m.c2 >= area.c1 && m.c1 <= area.c2)) throw new Error("Não dá para classificar um intervalo com células mescladas.");
    const ms = mudancasOrdenar(aba, area, c, crescente);
    this.executar(comandoCelulas("Classificar", ms), [{ aba, chaves: ms.map((m) => m.chave) }]);
  }

  mesclar(intervalo: string, unir = true, nomeDaAba?: string): void {
    const aba = this.aba(nomeDaAba);
    const r = lerIntervalo(intervalo, aba);
    this.executar(unir ? mesclar(aba, r) : desmesclar(aba, r));
  }

  /** Largura (px) das colunas ("B" ou "B:D"). */
  larguraDasColunas(colunas: string, px: number, nomeDaAba?: string): void {
    const aba = this.aba(nomeDaAba);
    const [a = "", b = a] = colunas.toUpperCase().split(":");
    const x = lerReferencia(`${a}1`).c;
    const y = lerReferencia(`${b}1`).c;
    const largura = Math.max(0, Math.min(2000, Math.round(px)));
    const antes = new Map<number, number | undefined>();
    for (let c = Math.min(x, y); c <= Math.max(x, y); c++) antes.set(c, aba.largurasColunas.get(c));
    this.executar({
      rotulo: "Largura da coluna",
      afetadas: [],
      fazer: () => antes.forEach((_, c) => aba.largurasColunas.set(c, largura)),
      desfazer: () => antes.forEach((w, c) => (w === undefined ? aba.largurasColunas.delete(c) : aba.largurasColunas.set(c, w))),
    });
  }

  /** Congela as linhas acima e as colunas à esquerda da célula ("B2"); sem célula, descongela. */
  congelar(celula: string | null, nomeDaAba?: string): void {
    const aba = this.aba(nomeDaAba);
    const p = celula ? lerReferencia(celula.toUpperCase()) : { l: 0, c: 0 };
    const antes = [aba.congelarLinhas, aba.congelarColunas] as const;
    const dividida = aba.dividir;
    this.executar({
      rotulo: celula ? "Congelar painéis" : "Descongelar painéis",
      afetadas: [],
      fazer: () => {
        [aba.congelarLinhas, aba.congelarColunas] = [p.l, p.c];
        aba.dividir = undefined;
      },
      desfazer: () => {
        [aba.congelarLinhas, aba.congelarColunas] = antes;
        aba.dividir = dividida;
      },
    });
  }

  renomearAba(atual: string, novo: string): void {
    const aba = this.aba(atual);
    const erro = erroDoNome(this.planilha, novo, aba);
    if (erro) throw new Error(erro);
    this.executar(comandoRenomearAba(this.planilha, aba, novo));
  }

  /** Formatar como tabela: cabeçalho na 1ª linha, filtro e linhas em faixas. */
  criarTabela(intervalo: string, nome?: string, nomeDaAba?: string): string {
    const aba = this.aba(nomeDaAba);
    const r = lerIntervalo(intervalo, aba);
    if (r.l2 <= r.l1) throw new Error("A tabela precisa de cabeçalho e pelo menos uma linha.");
    if ((aba.tabelas ?? []).some((t) => t.intervalo.l2 >= r.l1 && t.intervalo.l1 <= r.l2 && t.intervalo.c2 >= r.c1 && t.intervalo.c1 <= r.c2)) throw new Error("O intervalo encosta em outra tabela.");
    const n = nome && /^[A-Za-z_\u00C0-\u017F][\w.\u00C0-\u017F]*$/.test(nome) ? nome : nomeDeTabelaLivre(this.planilha);
    const tabela = { nome: n, intervalo: r, estilo: "TableStyleMedium2", cabecalho: true, totais: false, linhasZebradas: true, colunasZebradas: false, primeiraColuna: false, ultimaColuna: false };
    this.executar({
      rotulo: "Formatar como tabela",
      afetadas: [],
      fazer: () => void (aba.tabelas = [...(aba.tabelas ?? []), tabela]),
      desfazer: () => void (aba.tabelas = (aba.tabelas ?? []).filter((t) => t !== tabela)),
    });
    return n;
  }

  /** Lista suspensa: só aceita os itens dados. */
  validacaoLista(intervalo: string, itens: string[], nomeDaAba?: string): void {
    const aba = this.aba(nomeDaAba);
    const r = lerIntervalo(intervalo, aba);
    const limpos = itens.map((x) => String(x).replace(/[",]/g, "").trim()).filter(Boolean);
    if (!limpos.length) throw new Error("A lista precisa de pelo menos um item.");
    const v = { intervalos: [r], tipo: "list" as const, formula1: `"${limpos.join(",")}"`, permitirVazio: true, mostrarSeta: true, mostrarErro: true, mostrarEntrada: false };
    this.executar({
      rotulo: "Validação de dados",
      afetadas: [],
      fazer: () => void (aba.validacoes = [...(aba.validacoes ?? []), v]),
      desfazer: () => void (aba.validacoes = (aba.validacoes ?? []).filter((x) => x !== v)),
    });
  }

  /** Realça as células do intervalo que cumprem a condição ("maior que 100", "igual a texto"…). */
  realcar(intervalo: string, operador: OperadorRealce, valor: string, valor2: string | undefined, estilo: { fundo?: string; cor?: string; negrito?: boolean }, nomeDaAba?: string): void {
    const aba = this.aba(nomeDaAba);
    const r = lerIntervalo(intervalo, aba);
    const ops: Record<OperadorRealce, string> = { maior: "greaterThan", menor: "lessThan", igual: "equal", diferente: "notEqual", maiorOuIgual: "greaterThanOrEqual", menorOuIgual: "lessThanOrEqual", entre: "between" };
    const formula = (x: string): string => (/^-?\d+([.,]\d+)?$/.test(x.trim()) ? x.trim().replace(",", ".") : `"${x.replace(/"/g, '""')}"`);
    if (operador === "entre" && valor2 === undefined) throw new Error('"entre" precisa de dois valores.');
    const est = { ...(estilo.fundo ? { fundo: cor(estilo.fundo) } : {}), ...(estilo.cor ? { cor: cor(estilo.cor) } : {}), ...(estilo.negrito ? { negrito: true } : {}) };
    const prioridade = Math.max(0, ...(aba.condicionais ?? []).map((x) => x.prioridade)) + 1;
    const regra = { intervalos: [r], tipo: "cellIs", operador: ops[operador], formulas: operador === "entre" ? [formula(valor), formula(valor2!)] : [formula(valor)], prioridade, estilo: Object.keys(est).length ? est : { fundo: "#FFC7CE", cor: "#9C0006" } };
    this.executar({
      rotulo: "Formatação condicional",
      afetadas: [],
      fazer: () => void (aba.condicionais = [...(aba.condicionais ?? []), regra]),
      desfazer: () => void (aba.condicionais = (aba.condicionais ?? []).filter((x) => x !== regra)),
    });
  }

  /** Células com o texto (ou o valor) procurado, como "A1". */
  localizar(termo: string, nomeDaAba?: string): string[] {
    const aba = this.aba(nomeDaAba);
    return localizar(aba, termo, {}, this.regiao).map((p) => `${indiceParaColuna(p.c)}${p.l + 1}`);
  }

  desfazer(): boolean {
    if (this.#ganchos) {
      this.#ganchos.desfazer();
      return true;
    }
    const c = this.historico.desfazer();
    if (c) recalcular(this.planilha, { regiao: this.regiao });
    return !!c;
  }

  refazer(): boolean {
    if (this.#ganchos) {
      this.#ganchos.refazer();
      return true;
    }
    const c = this.historico.refazer();
    if (c) recalcular(this.planilha, { regiao: this.regiao });
    return !!c;
  }

  /** O .xlsx com senha para abrir (AES-256, como o Excel). */
  salvarComSenha(senha: string): Promise<Uint8Array> {
    return criptografar(this.salvar("xlsx"), senha);
  }

  /** Grava no formato pedido. CSV: só a aba escolhida (ou a primeira). */
  salvar(formato: FormatoSaida = "xlsx", nomeDaAba?: string): Uint8Array {
    if (formato === "ods") return escreverOds(this.planilha);
    if (formato === "xls") return escreverXls(this.planilha);
    if (formato === "xlsb") return escreverXlsb(this.planilha);
    if (formato === "csv") return escreverCsv(this.aba(nomeDaAba), this.regiao);
    return escreverXlsx(this.planilha);
  }

  executar(c: Comando, mudadas?: Array<{ aba: Aba; chaves: string[] }>): void {
    if (this.#ganchos) return this.#ganchos.executar(c);
    this.historico.executar(c);
    recalcular(this.planilha, { regiao: this.regiao, ...(mudadas ? { mudadas } : {}) });
  }
}

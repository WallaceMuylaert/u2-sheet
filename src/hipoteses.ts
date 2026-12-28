import { abaVazia, nomeLivreComo } from "./abas";
import { lerIntervalo } from "./analise";
import { estiloDerivado, interpretar, type Comando } from "./edicao";
import { recalcular } from "./formulas";
import { chave, type Aba, type Cenario, type Celula, type Intervalo, type Planilha, type TabelaDeDados, type Valor } from "./model";
import { formatarValor, PT_BR, type Regiao } from "./numfmt";
import { resolver, type Relacao, type Solucao } from "./solver";
import { indiceParaColuna } from "./xlsx";

/** Dados → Teste de hipóteses: tabela de dados e cenários. */

const endereco = (l: number, c: number): string => `${indiceParaColuna(c)}${l + 1}`;
export const enderecoDoIntervalo = (i: Intervalo): string => (i.l1 === i.l2 && i.c1 === i.c2 ? endereco(i.l1, i.c1) : `${endereco(i.l1, i.c1)}:${endereco(i.l2, i.c2)}`);

/** Põe valores em células, refaz as contas que dependem delas, lê o que interessa e deixa tudo como estava. */
export function comValores<T>(p: Planilha, regiao: Regiao, trocas: Array<{ aba: Aba; chave: string; valor: Valor }>, ler: () => T): T {
  const antes = trocas.map((t) => [t, t.aba.celulas.get(t.chave)] as const);
  const mudadas = trocas.map((t) => ({ aba: t.aba, chaves: [t.chave] }));
  for (const [t, cel] of antes) t.aba.celulas.set(t.chave, { valor: t.valor, texto: String(t.valor ?? ""), estilo: cel?.estilo ?? 0 });
  try {
    calcular(p, regiao, mudadas);
    return ler();
  } finally {
    for (const [t, cel] of antes) {
      if (cel) t.aba.celulas.set(t.chave, cel);
      else t.aba.celulas.delete(t.chave);
    }
    calcular(p, regiao, mudadas);
  }
}

/** Planilhas no meio de uma simulação: nelas as tabelas de dados não se refazem (seria sem fim). */
const SIMULANDO = new WeakSet<Planilha>();
function calcular(p: Planilha, regiao: Regiao, mudadas: Array<{ aba: Aba; chaves: string[] }>): void {
  const ja = SIMULANDO.has(p);
  SIMULANDO.add(p);
  try {
    recalcular(p, { regiao, mudadas });
  } finally {
    if (!ja) SIMULANDO.delete(p);
  }
}

// ------------------------------------------------------------------ tabela de dados

export const tabelaDeDadosEm = (p: Planilha, aba: Aba, l: number, c: number): TabelaDeDados | undefined =>
  aba.tabelasDeDados?.find((t) => {
    const i = lerIntervalo(p, aba, t.ref)?.intervalo;
    return !!i && l >= i.l1 && l <= i.l2 && c >= i.c1 && c <= i.c2;
  });

/** Refaz as tabelas de dados. Chamado no fim de cada recálculo. */
export function atualizarTabelasDeDados(p: Planilha, regiao: Regiao): void {
  if (SIMULANDO.has(p)) return;
  for (const aba of p.abas) {
    for (const t of aba.tabelasDeDados ?? []) {
      const i = lerIntervalo(p, aba, t.ref)?.intervalo;
      const entrada = (r: string | undefined): string | null => {
        const x = r ? lerIntervalo(p, aba, r)?.intervalo : null;
        return x ? chave(x.l1, x.c1) : null;
      };
      const [kl, kc] = [entrada(t.linha), entrada(t.coluna)];
      if (!i || i.l1 < 1 || i.c1 < 1 || (!kl && !kc)) continue;
      const valor = (l: number, c: number): Valor => aba.celulas.get(chave(l, c))?.valor ?? null;
      const novos: Array<[number, number, Celula | undefined]> = [];
      const copia = (l: number, c: number): Celula | undefined => {
        const x = aba.celulas.get(chave(l, c));
        return x && { ...x };
      };
      const simular = (trocas: Array<[string, Valor]>, ler: () => void): void => comValores(p, regiao, trocas.map(([k, v]) => ({ aba, chave: k, valor: v })), ler);
      if (kl && kc) {
        for (let l = i.l1; l <= i.l2; l++) for (let c = i.c1; c <= i.c2; c++) simular([[kl, valor(i.l1 - 1, c)], [kc, valor(l, i.c1 - 1)]], () => novos.push([l, c, copia(i.l1 - 1, i.c1 - 1)]));
      } else if (kc) {
        for (let l = i.l1; l <= i.l2; l++) simular([[kc, valor(l, i.c1 - 1)]], () => { for (let c = i.c1; c <= i.c2; c++) novos.push([l, c, copia(i.l1 - 1, c)]); });
      } else {
        for (let c = i.c1; c <= i.c2; c++) simular([[kl!, valor(i.l1 - 1, c)]], () => { for (let l = i.l1; l <= i.l2; l++) novos.push([l, c, copia(l, i.c1 - 1)]); });
      }
      const mexidas: string[] = [];
      for (const [l, c, r] of novos) {
        const k = chave(l, c);
        const atual = aba.celulas.get(k);
        const v = r?.valor ?? 0;
        const estilo = atual?.estilo ?? 0;
        const texto = r?.erro ? String(v) : formatarValor(v, p.estilos[estilo]?.formato ?? "General", regiao);
        if (atual && atual.valor === v && atual.texto === texto && !!atual.erro === !!r?.erro) continue;
        aba.celulas.set(k, { valor: v, texto, estilo, ...(r?.erro ? { erro: true } : {}) });
        mexidas.push(k);
      }
      if (mexidas.length) calcular(p, regiao, [{ aba, chaves: mexidas }]);
    }
  }
}

/** Cria a tabela na área escolhida (com a linha e a coluna de entrada). Devolve o motivo quando não dá. */
export function criarTabelaDeDados(p: Planilha, aba: Aba, i: Intervalo, linha: string | undefined, coluna: string | undefined): Comando | string {
  if (!linha && !coluna) return "Informe a célula de entrada da linha, da coluna ou das duas.";
  if (i.l2 <= i.l1 || i.c2 <= i.c1) return "Selecione a tabela com os valores de entrada e a fórmula: pelo menos duas linhas e duas colunas.";
  const corpo = { l1: i.l1 + 1, c1: i.c1 + 1, l2: i.l2, c2: i.c2 };
  if ((corpo.l2 - corpo.l1 + 1) * (corpo.c2 - corpo.c1 + 1) > 2000) return "A tabela é grande demais (o máximo é 2.000 resultados).";
  for (const r of [linha, coluna]) {
    const x = r && lerIntervalo(p, aba, r);
    if (r && (!x || x.aba !== aba)) return "A célula de entrada precisa estar nesta aba.";
    if (x && x.intervalo.l1 >= i.l1 && x.intervalo.l1 <= i.l2 && x.intervalo.c1 >= i.c1 && x.intervalo.c1 <= i.c2) return "A célula de entrada não pode ficar dentro da tabela.";
    if (x && aba.celulas.get(chave(x.intervalo.l1, x.intervalo.c1))?.formula !== undefined) return "A célula de entrada não pode ter fórmula.";
  }
  const temFormula = (l: number, c: number): boolean => aba.celulas.get(chave(l, c))?.formula !== undefined;
  const ok = linha && coluna ? temFormula(i.l1, i.c1)
    : coluna ? Array.from({ length: i.c2 - i.c1 }, (_, k) => temFormula(i.l1, i.c1 + 1 + k)).some(Boolean)
      : Array.from({ length: i.l2 - i.l1 }, (_, k) => temFormula(i.l1 + 1 + k, i.c1)).some(Boolean);
  if (!ok) return linha && coluna ? "O canto de cima, à esquerda, precisa ter a fórmula." : coluna ? "A primeira linha, a partir da segunda coluna, precisa ter a fórmula." : "A primeira coluna, a partir da segunda linha, precisa ter a fórmula.";
  const ref = enderecoDoIntervalo(corpo);
  return trocarTabelas(aba, corpo, "Tabela de dados", [...(aba.tabelasDeDados ?? []).filter((t) => t.ref !== ref), { ref, linha, coluna }], false);
}

export function excluirTabelaDeDados(p: Planilha, aba: Aba, t: TabelaDeDados): Comando {
  return trocarTabelas(aba, lerIntervalo(p, aba, t.ref)!.intervalo, "Excluir tabela de dados", aba.tabelasDeDados!.filter((x) => x !== t), true);
}

function trocarTabelas(aba: Aba, i: Intervalo, rotulo: string, depois: TabelaDeDados[], limpar: boolean): Comando {
  const antes = aba.tabelasDeDados;
  const guardadas = new Map<string, Celula | undefined>();
  for (let l = i.l1; l <= i.l2; l++) for (let c = i.c1; c <= i.c2; c++) guardadas.set(chave(l, c), aba.celulas.get(chave(l, c)));
  return {
    rotulo,
    fazer: () => {
      aba.tabelasDeDados = depois.length ? depois : undefined;
      for (const [k, cel] of guardadas) {
        if (limpar || cel?.formula !== undefined) cel?.estilo ? aba.celulas.set(k, { valor: null, texto: "", estilo: cel.estilo }) : aba.celulas.delete(k);
      }
      aba.linhas = Math.max(aba.linhas, i.l2 + 1);
      aba.colunas = Math.max(aba.colunas, i.c2 + 1);
    },
    desfazer: () => {
      aba.tabelasDeDados = antes;
      for (const [k, cel] of guardadas) cel ? aba.celulas.set(k, cel) : aba.celulas.delete(k);
    },
  };
}

// ------------------------------------------------------------------ cenários

/** Valor como fica no arquivo (ponto decimal) → valor de célula. */
export const valorDoCenario = (t: string): Valor => (t.trim() !== "" && Number.isFinite(Number(t)) ? Number(t) : t === "" ? null : t);

export function trocarCenarios(aba: Aba, rotulo: string, novos: Cenario[]): Comando {
  const antes = aba.cenarios;
  return { rotulo, afetadas: [], fazer: () => void (aba.cenarios = novos.length ? novos : undefined), desfazer: () => void (aba.cenarios = antes) };
}

const trocasDo = (p: Planilha, aba: Aba, c: Cenario): Array<{ aba: Aba; chave: string; valor: Valor }> =>
  c.celulas.flatMap((x) => {
    const i = lerIntervalo(p, aba, x.ref)?.intervalo;
    return i ? [{ aba, chave: chave(i.l1, i.c1), valor: valorDoCenario(x.valor) }] : [];
  });

export function mudancasDoCenario(p: Planilha, aba: Aba, c: Cenario, regiao: Regiao = PT_BR): Array<{ aba: Aba; chave: string; antes: Celula | undefined; depois: Celula }> {
  return trocasDo(p, aba, c).map((t) => {
    const antes = aba.celulas.get(t.chave);
    const estilo = antes?.estilo ?? 0;
    return { aba, chave: t.chave, antes, depois: { valor: t.valor, texto: formatarValor(t.valor, p.estilos[estilo]?.formato ?? "General", regiao), estilo } };
  });
}

/** Resumo: uma coluna por cenário, com o que muda e no que dá. */
export function resumoDosCenarios(p: Planilha, aba: Aba, resultados: Intervalo | null, regiao: Regiao = PT_BR, textos = { nome: "Resumo do cenário", mudam: "Células que mudam", dao: "Resultados", atual: "Valores atuais" }): Aba {
  const cs = aba.cenarios ?? [];
  const mudam = [...new Set(cs.flatMap((c) => c.celulas.map((x) => x.ref)))];
  const saem: string[] = [];
  if (resultados) for (let l = resultados.l1; l <= resultados.l2; l++) for (let c = resultados.c1; c <= resultados.c2; c++) saem.push(endereco(l, c));
  const ler = (r: string): Valor => {
    const i = lerIntervalo(p, aba, r)!.intervalo;
    return aba.celulas.get(chave(i.l1, i.c1))?.valor ?? null;
  };
  const colunas = [[...mudam, ...saem].map(ler), ...cs.map((c) => comValores(p, regiao, trocasDo(p, aba, c), () => [...mudam, ...saem].map(ler)))];
  const linha = (r: string, k: number): Valor[] => [r, ...colunas.map((c) => c[k]!)];
  return abaCom(p, textos.nome, [["", textos.atual, ...cs.map((c) => c.nome)], [textos.mudam], ...mudam.map(linha), [textos.dao], ...saem.map((r, k) => linha(r, mudam.length + k))], [0, 1, 2 + mudam.length], regiao, aba);
}

/** Uma aba nova com estas linhas; `negritos` são as linhas de título. */
export function abaCom(p: Planilha, nome: string, linhas: Valor[][], negritos: number[], regiao: Regiao = PT_BR, modelo?: Aba): Aba {
  const nova = abaVazia(nomeLivreComo(p, nome), modelo);
  const forte = estiloDerivado(p, 0, { negrito: true });
  linhas.forEach((ls, l) => ls.forEach((v, c) => {
    if (v === null || v === "") return;
    nova.celulas.set(chave(l, c), { valor: v, texto: formatarValor(v, "General", regiao), estilo: negritos.includes(l) ? forte : 0 });
  }));
  nova.linhas = linhas.length;
  nova.colunas = linhas.reduce((m, l) => Math.max(m, l.length), 1);
  for (let c = 0; c < nova.colunas; c++) {
    const maior = linhas.reduce((m, l) => Math.max(m, typeof l[c] === "number" ? 11 : String(l[c] ?? "").length), 0);
    nova.largurasColunas.set(c, Math.min(260, Math.max(76, maior * 7.5 + 14)));
  }
  return nova;
}

// ------------------------------------------------------------------ Solver

export interface RestricaoSolver {
  esquerda: string;
  relacao: Relacao;
  /** Endereço (do mesmo tamanho, ou uma célula) ou número. Sem uso em `int` e `bin`. */
  direita: string;
}
export interface ProblemaNaPlanilha {
  objetivo: string;
  sentido: "max" | "min" | { valor: number };
  variaveis: string[];
  restricoes: RestricaoSolver[];
  naoNegativas: boolean;
  tempo?: number;
}

/** Monta o problema com as fórmulas da planilha e resolve. A planilha fica como estava. Texto: o motivo de não dar. */
export function resolverNaPlanilha(p: Planilha, aba: Aba, q: ProblemaNaPlanilha, regiao: Regiao = PT_BR): (Solucao & { chaves: string[] }) | string {
  const chavesDe = (r: string): string[] | null => {
    const x = lerIntervalo(p, aba, r);
    if (!x || x.aba !== aba) return null;
    const out: string[] = [];
    const { l1, c1, l2, c2 } = x.intervalo;
    if ((l2 - l1 + 1) * (c2 - c1 + 1) > 1000) return null;
    for (let l = l1; l <= l2; l++) for (let c = c1; c <= c2; c++) out.push(chave(l, c));
    return out;
  };
  const kObj = chavesDe(q.objetivo);
  if (!kObj || kObj.length !== 1) return "O objetivo precisa ser uma célula desta aba.";
  if (aba.celulas.get(kObj[0]!)?.formula === undefined) return "A célula do objetivo precisa ter uma fórmula.";
  const listas = q.variaveis.map(chavesDe);
  if (!listas.length || listas.some((x) => !x)) return "As células que mudam precisam estar nesta aba.";
  const chaves = [...new Set(listas.flatMap((x) => x!))];
  if (chaves.length > 200) return "São células demais para mudar (o máximo é 200).";
  if (chaves.some((k) => aba.celulas.get(k)?.formula !== undefined)) return "As células que mudam não podem ter fórmula.";
  const n = chaves.length;
  const minimos = Array.from({ length: n }, () => (q.naoNegativas ? 0 : -Infinity));
  const maximos = Array.from({ length: n }, () => Infinity);
  const inteiras = Array.from({ length: n }, () => false);
  const lados: Array<{ e: string; d: string | number }> = [];
  const relacoes: Array<"<=" | ">=" | "="> = [];
  // limite negativo escrito pela pessoa vale mais que o "não negativas"
  const livres = new Set<number>();
  for (const r of q.restricoes) {
    const e = chavesDe(r.esquerda);
    if (!e) return "Uma restrição tem um endereço que não é desta aba.";
    if (r.relacao === "int" || r.relacao === "bin") {
      for (const k of e) {
        const i = chaves.indexOf(k);
        if (i < 0) return "Inteiro e binário só valem para as células que mudam.";
        inteiras[i] = true;
        if (r.relacao === "bin") [minimos[i], maximos[i]] = [Math.max(0, minimos[i]!), Math.min(1, maximos[i]!)];
      }
      continue;
    }
    const lido = interpretar(r.direita, regiao);
    const num = typeof lido.valor === "number" ? lido.valor : null;
    const d = num === null ? chavesDe(r.direita) : null;
    if (num === null && (!d || (d.length !== 1 && d.length !== e.length))) return "O lado direito da restrição precisa ser um número, uma célula ou um intervalo do mesmo tamanho.";
    e.forEach((k, j) => {
      const i = chaves.indexOf(k);
      if (i >= 0 && num !== null && r.relacao !== "=") {
        if (r.relacao === "<=") maximos[i] = Math.min(maximos[i]!, num);
        else {
          minimos[i] = livres.has(i) || !q.naoNegativas ? Math.max(minimos[i]!, num) : num;
          livres.add(i);
        }
        return;
      }
      lados.push({ e: k, d: num ?? (d!.length === 1 ? d![0]! : d![j]!) });
      relacoes.push(r.relacao as "<=");
    });
  }
  if (minimos.some((m, i) => m > maximos[i]!)) return { x: [], valor: NaN, estado: "impossivel", chaves };

  const antes = chaves.map((k) => aba.celulas.get(k));
  const mudadas = [{ aba, chaves }];
  const ler = (k: string): number => {
    const c = aba.celulas.get(k);
    const v = c?.valor ?? 0;
    return c?.erro ? NaN : typeof v === "number" ? v : typeof v === "boolean" ? Number(v) : v === "" ? 0 : NaN;
  };
  try {
    const s = resolver((x) => {
      x.forEach((v, i) => aba.celulas.set(chaves[i]!, { valor: v, texto: "", estilo: antes[i]?.estilo ?? 0 }));
      calcular(p, regiao, mudadas);
      const obj = ler(kObj[0]!);
      const g = lados.map((r) => ler(r.e) - (typeof r.d === "number" ? r.d : ler(r.d)));
      return Number.isFinite(obj) && g.every(Number.isFinite) ? { obj, g } : null;
    }, { inicio: antes.map((c) => (typeof c?.valor === "number" ? c.valor : 0)), objetivo: q.sentido, relacoes, inteiras, minimos, maximos, tempo: q.tempo });
    return { ...s, chaves };
  } finally {
    antes.forEach((c, i) => (c ? aba.celulas.set(chaves[i]!, c) : aba.celulas.delete(chaves[i]!)));
    calcular(p, regiao, mudadas);
  }
}

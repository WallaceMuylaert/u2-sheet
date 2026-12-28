import { semVinculosUnicos } from "./guardar";
import { resolverCor, TEMA_PADRAO } from "./cores";
import type { Comando } from "./edicao";
import { renomearAbaNaFormula } from "./formulas";
import type { Aba, Planilha } from "./model";
import { renomearNoPreservado } from "./preservar";

/** Criar, renomear e excluir abas, ajustando as fórmulas e os gráficos que apontam para elas. */

/** "Dinâmica1", "Dinâmica2"...: o primeiro nome livre com o prefixo. */
export function nomeLivreComo(p: Planilha, prefixo: string): string {
  const usados = new Set(p.abas.map((a) => a.nome.toLowerCase()));
  for (let i = 1; ; i++) if (!usados.has(`${prefixo}${i}`.toLowerCase())) return `${prefixo}${i}`;
}

export function nomeLivre(p: Planilha): string {
  const usados = new Set(p.abas.map((a) => a.nome.toLowerCase()));
  for (let i = p.abas.length + 1; ; i++) if (!usados.has(`planilha${i}`)) return `Planilha${i}`;
}

/** Regras de nome do Excel. Devolve o motivo da recusa, ou null se pode. */
export function erroDoNome(p: Planilha, nome: string, atual?: Aba): string | null {
  const n = nome.trim();
  if (!n) return "O nome não pode ficar vazio.";
  if (n.length > 31) return "Use no máximo 31 caracteres.";
  if (/[[\]:*?/\\]/.test(n) || n.startsWith("'") || n.endsWith("'")) return "O nome não pode ter [ ] : * ? / \\ nem começar ou terminar com apóstrofo.";
  if (p.abas.some((a) => a !== atual && a.nome.toLowerCase() === n.toLowerCase())) return "Já existe uma aba com esse nome.";
  return null;
}

export function abaVazia(nome: string, modelo?: Aba): Aba {
  return {
    nome, linhas: 0, colunas: 0, celulas: new Map(), largurasColunas: new Map(), alturasLinhas: new Map(),
    larguraPadrao: modelo?.larguraPadrao ?? 64, alturaPadrao: modelo?.alturaPadrao ?? 20, mesclagens: [],
    congelarLinhas: 0, congelarColunas: 0, ocultaLinhas: new Set(), ocultaColunas: new Set(), mostrarGrade: true,
  };
}

export function comandoNovaAba(p: Planilha, em: number, aba: Aba): Comando {
  return {
    rotulo: "Nova aba",
    fazer: () => void (p.abas.includes(aba) || p.abas.splice(em, 0, aba)),
    desfazer: () => {
      const i = p.abas.indexOf(aba);
      if (i >= 0) p.abas.splice(i, 1);
    },
  };
}

/** Troca `de` por `para` (null = excluída) em tudo que referencia abas, guardando como desfazer. */
function trocarReferencias(p: Planilha, de: string, para: string | null): () => void {
  const desfazer: Array<() => void> = [];
  const trocar = <T extends object, K extends keyof T>(o: T, k: K): boolean => {
    const antes = o[k];
    if (typeof antes !== "string") return false;
    const depois = renomearAbaNaFormula(antes, de, para);
    if (depois === antes) return false;
    o[k] = depois as T[K];
    desfazer.push(() => void (o[k] = antes));
    return true;
  };
  for (const dono of [p, ...p.abas]) {
    if (!dono.nomes) continue;
    // listas de nomes são trocadas por inteiro, para o desfazer poder devolver a original
    const antes = dono.nomes;
    const novos = antes.map((x) => ({ ...x }));
    let mudou = false;
    for (const x of novos) mudou = trocar(x, "ref") || mudou;
    if (mudou) {
      dono.nomes = novos;
      desfazer.push(() => void (dono.nomes = antes));
    }
  }
  if (p.inspecao) {
    const antes = p.inspecao;
    p.inspecao = antes.map((x) => ({ ...x, ref: renomearAbaNaFormula(x.ref, de, para) }));
    desfazer.push(() => void (p.inspecao = antes));
  }
  for (const aba of p.abas) {
    for (const [k, cel] of aba.celulas) {
      if (cel.formula === undefined) continue;
      const copia = { ...cel };
      if (!trocar(copia as { formula: string }, "formula")) continue;
      aba.celulas.set(k, copia);
      desfazer.pop();
      desfazer.push(() => void aba.celulas.set(k, cel));
    }
    for (const c of aba.controles ?? []) {
      const antes = c.celula;
      if (!antes) continue;
      c.celula = renomearAbaNaFormula(antes, de, para);
      desfazer.push(() => void (c.celula = antes));
    }
    for (const g of aba.graficos ?? []) {
      let mudou = false;
      for (const s of g.series) for (const k of ["nomeRef", "categorias", "valores", "x"] as const) mudou = trocar(s, k) || mudou;
      if (!mudou) continue;
      // o XML original ainda cita o nome antigo: o gráfico é gerado de novo ao salvar
      const xml = g.xmlOriginal;
      g.xmlOriginal = undefined;
      desfazer.push(() => void (g.xmlOriginal = xml));
    }
    if (aba.dinamica && para !== null && aba.dinamica.origem.toLowerCase() === de.toLowerCase()) {
      const antes = aba.dinamica;
      aba.dinamica = { ...antes, origem: para };
      desfazer.push(() => void (aba.dinamica = antes));
    }
    if (aba.preservado) {
      const antes = aba.preservado;
      aba.preservado = renomearNoPreservado(antes, de, para);
      desfazer.push(() => void (aba.preservado = antes));
    }
    for (const r of aba.condicionais ?? []) r.formulas?.forEach((_, i) => trocar(r.formulas as unknown as Record<number, string>, i));
    for (const v of aba.validacoes ?? []) for (const k of ["formula1", "formula2"] as const) if (v[k] && !v[k]!.startsWith('"')) trocar(v, k);
  }
  return () => {
    for (const d of desfazer.reverse()) d();
  };
}

export function comandoRenomearAba(p: Planilha, aba: Aba, nome: string): Comando {
  const antigo = aba.nome;
  const novo = nome.trim();
  let voltar = (): void => {};
  return {
    rotulo: "Renomear aba",
    fazer() {
      voltar = trocarReferencias(p, antigo, novo);
      aba.nome = novo;
    },
    desfazer() {
      voltar();
      aba.nome = antigo;
    },
  };
}

/** Abas que aparecem na barra (pelo menos uma precisa ficar visível). */
export const abasVisiveis = (p: Planilha): Aba[] => p.abas.filter((a) => !a.oculta);

/** Oculta ou reexibe uma aba. Não oculta a última visível (o Excel também não deixa). */
/** Cor da guia da aba (null: sem cor). */
export function comandoCorDaAba(aba: Aba, cor: string | null): Comando {
  const antes = aba.preservado;
  const corAba = cor ? `<tabColor rgb="FF${cor.replace("#", "").toUpperCase()}"/>` : undefined;
  return {
    rotulo: "Cor da aba",
    afetadas: [],
    fazer: () => void (aba.preservado = { ...antes, corAba }),
    desfazer: () => void (aba.preservado = antes),
  };
}

/** A cor da guia em #rrggbb, ou null. */
export function corDaAba(p: Planilha, aba: Aba): string | null {
  const xml = aba.preservado?.corAba;
  if (!xml) return null;
  const v = (k: string): string | null => new RegExp(`\\s${k}="([^"]*)"`).exec(xml)?.[1] ?? null;
  return resolverCor({ rgb: v("rgb"), theme: v("theme"), indexed: v("indexed"), tint: v("tint") }, p.tema ?? TEMA_PADRAO);
}

export function comandoOcultarAba(p: Planilha, aba: Aba, ocultar: boolean): Comando | null {
  if (ocultar && (aba.oculta || abasVisiveis(p).length < 2)) return null;
  if (!ocultar && !aba.oculta) return null;
  const antes = aba.oculta;
  return {
    rotulo: ocultar ? "Ocultar aba" : "Reexibir aba",
    fazer() {
      aba.oculta = ocultar ? "hidden" : undefined;
    },
    desfazer() {
      aba.oculta = antes;
    },
  };
}

export function comandoExcluirAba(p: Planilha, aba: Aba): Comando {
  const em = p.abas.indexOf(aba);
  let voltar = (): void => {};
  return {
    rotulo: "Excluir aba",
    fazer() {
      p.abas.splice(p.abas.indexOf(aba), 1);
      voltar = trocarReferencias(p, aba.nome, null);
    },
    desfazer() {
      voltar();
      p.abas.splice(em, 0, aba);
    },
  };
}

/** Muda a aba de lugar: `para` é a posição final (0 = primeira). As fórmulas usam o nome, então não mudam. */
export function comandoMoverAba(p: Planilha, aba: Aba, para: number): Comando | null {
  const de = p.abas.indexOf(aba);
  const alvo = Math.max(0, Math.min(para, p.abas.length - 1));
  if (de < 0 || de === alvo) return null;
  const mover = (a: number, b: number): void => {
    const [x] = p.abas.splice(a, 1);
    p.abas.splice(b, 0, x!);
  };
  return {
    rotulo: "Mover aba",
    fazer: () => mover(de, alvo),
    desfazer: () => mover(alvo, de),
  };
}

/** "Dados" → "Dados (2)"; cabe em 31 caracteres e não repete nome. */
export function nomeDaCopia(p: Planilha, nome: string): string {
  const usados = new Set(p.abas.map((a) => a.nome.toLowerCase()));
  const base = nome.replace(/ \(\d+\)$/, "");
  for (let i = 2; ; i++) {
    const sufixo = ` (${i})`;
    const candidato = base.slice(0, 31 - sufixo.length) + sufixo;
    if (!usados.has(candidato.toLowerCase())) return candidato;
  }
}

/**
 * Cópia da aba, logo depois dela. As fórmulas sem nome de aba passam a olhar a própria cópia; os gráficos da cópia
 * apontam para a cópia; tabelas ganham nome novo (o Excel exige nomes únicos) e as referências a elas na cópia acompanham.
 */
export function copiarAba(p: Planilha, aba: Aba): Aba {
  const copia = structuredClone(aba);
  copia.nome = nomeDaCopia(p, aba.nome);
  copia.oculta = undefined;
  const usados = new Set(p.abas.flatMap((a) => (a.tabelas ?? []).map((t) => t.nome.toLowerCase())));
  const trocas: Array<[string, string]> = [];
  for (const t of copia.tabelas ?? []) {
    let n = 2;
    while (usados.has(`${t.nome}_${n}`.toLowerCase())) n++;
    const novo = `${t.nome}_${n}`;
    usados.add(novo.toLowerCase());
    trocas.push([t.nome, novo]);
    if (copia.filtro?.tabela === t.nome) copia.filtro.tabela = novo;
    t.nome = novo;
  }
  if (trocas.length) {
    for (const cel of copia.celulas.values()) {
      if (cel.formula === undefined) continue;
      for (const [de, para] of trocas) cel.formula = cel.formula.replace(new RegExp(`\\b${de.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}(?=\\[)`, "g"), para);
    }
  }
  semVinculosUnicos(copia);
  if (copia.preservado) copia.preservado = renomearNoPreservado(copia.preservado, aba.nome, copia.nome);
  for (const c of copia.controles ?? []) if (c.celula) c.celula = renomearAbaNaFormula(c.celula, aba.nome, copia.nome);
  for (const g of copia.graficos ?? []) {
    for (const s of g.series) for (const k of ["nomeRef", "categorias", "valores", "x"] as const) if (typeof s[k] === "string") s[k] = renomearAbaNaFormula(s[k] as string, aba.nome, copia.nome) as never;
    g.xmlOriginal = undefined; // o gráfico é gerado de novo ao salvar
  }
  return copia;
}

export function comandoDuplicarAba(p: Planilha, aba: Aba): Comando {
  const copia = copiarAba(p, aba);
  const c = comandoNovaAba(p, p.abas.indexOf(aba) + 1, copia);
  return { ...c, rotulo: "Duplicar aba" };
}

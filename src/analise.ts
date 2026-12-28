import type { Mudanca } from "./edicao";
import { analisar, criterio, recalcular, type Nodo } from "./formulas";
import { chave, type Aba, type Celula, type Intervalo, type Planilha, type Valor } from "./model";
import { erroDoNomeDefinido, refDoIntervalo } from "./nomes";
import { dataDeSerial, serialDeData } from "./datas";
import { formatarValor, PT_BR, type Regiao } from "./numfmt";
import { valorValido } from "./validacao";
import { indiceParaColuna } from "./xlsx";

/** Ferramentas de análise e seleção (guias Dados e Fórmulas): só lógica, sem tela. */

// ------------------------------------------------------------------ intervalos escritos

/** Lê "A1:C9", "Aba!A1:C9", "'Minha aba'!B2" ou um nome definido que aponte para células. null = não é um intervalo. */
export function lerIntervalo(p: Planilha, abaPadrao: Aba, texto: string): { aba: Aba; intervalo: Intervalo } | null {
  let n: Nodo;
  try {
    n = analisar(texto.trim().replace(/^=/, ""));
  } catch {
    return null;
  }
  if (n.t === "nome") {
    const nome = n.nome.toLowerCase();
    const def = [...(abaPadrao.nomes ?? []), ...(p.nomes ?? [])].find((x) => x.nome.toLowerCase() === nome);
    if (!def || def.ref.toLowerCase() === nome) return null;
    try {
      n = analisar(def.ref);
    } catch {
      return null;
    }
  }
  if (n.t !== "ref" && n.t !== "range") return null;
  const nomeAba = n.aba;
  const aba = nomeAba === null ? abaPadrao : p.abas.find((a) => a.nome.toLowerCase() === nomeAba.toLowerCase());
  if (!aba) return null;
  const a = n.t === "ref" ? n.p : n.a;
  const b = n.t === "ref" ? n.p : n.b;
  return { aba, intervalo: { l1: Math.min(a.l, b.l), c1: Math.min(a.c, b.c), l2: Math.max(a.l, b.l), c2: Math.max(a.c, b.c) } };
}

/** Coluna ou linha inteira: só até onde há dados. */
export function aparar(aba: Aba, i: Intervalo): Intervalo {
  return { l1: i.l1, c1: i.c1, l2: Math.max(i.l1, Math.min(i.l2, aba.linhas - 1)), c2: Math.max(i.c1, Math.min(i.c2, aba.colunas - 1)) };
}

/** Junta células soltas em retângulos (primeiro as vizinhas da linha, depois as linhas iguais). */
export function juntarEmIntervalos(celulas: Iterable<readonly [number, number]>): Intervalo[] {
  const porLinha = new Map<number, number[]>();
  for (const [l, c] of celulas) (porLinha.get(l) ?? porLinha.set(l, []).get(l)!).push(c);
  const abertos = new Map<string, Intervalo>();
  const out: Intervalo[] = [];
  for (const l of [...porLinha.keys()].sort((a, b) => a - b)) {
    const cs = [...new Set(porLinha.get(l)!)].sort((a, b) => a - b);
    for (let i = 0; i < cs.length; ) {
      let j = i;
      while (cs[j + 1] === cs[j]! + 1) j++;
      const k = `${cs[i]},${cs[j]}`;
      const acima = abertos.get(k);
      if (acima && acima.l2 === l - 1) acima.l2 = l;
      else {
        const novo = { l1: l, c1: cs[i]!, l2: l, c2: cs[j]! };
        abertos.set(k, novo);
        out.push(novo);
      }
      i = j + 1;
    }
  }
  return out;
}

// ------------------------------------------------------------------ Atingir meta

/**
 * Acha x para f(x) = alvo: secante, e bisseção quando os sinais se opõem. `f` devolve null onde não dá para calcular.
 * Para como o Excel, a 0,001 do alvo, mas continua enquanto melhora, para o resultado sair redondo.
 */
export function acharMeta(f: (x: number) => number | null, alvo: number, inicio: number): { x: number; valor: number; achou: boolean } {
  const g = (x: number): number | null => {
    const y = f(x);
    return y === null || !Number.isFinite(y) ? null : y - alvo;
  };
  const tolerancia = Math.max(1e-9, Math.abs(alvo) * 1e-12);
  let melhor = { x: inicio, y: g(inicio) ?? Infinity };
  const olhar = (x: number): number | null => {
    const y = g(x);
    if (y !== null && Math.abs(y) < Math.abs(melhor.y)) melhor = { x, y };
    return y;
  };
  const passo0 = Math.max(Math.abs(inicio) * 0.01, 0.01);
  let a = inicio;
  let ya = g(a);
  let b = inicio + passo0;
  let yb = olhar(b);
  for (let k = 0; k < 60 && Math.abs(melhor.y) > tolerancia; k++) {
    if (ya === null || yb === null || ya === yb) break;
    let x = b - (yb * (b - a)) / (yb - ya);
    if (!Number.isFinite(x)) break;
    let y = olhar(x);
    // caiu onde a conta não existe (log de negativo, divisão por zero): volta metade do caminho
    for (let t = 0; y === null && t < 20; t++) y = olhar((x = (x + b) / 2));
    [a, ya, b, yb] = [b, yb, x, y];
  }
  if (Math.abs(melhor.y) > Math.max(1e-3, tolerancia)) {
    // a secante não chegou: procura uma troca de sinal cada vez mais longe e divide ao meio
    const pontos: Array<[number, number]> = [];
    for (let k = -4; k <= 40; k++) {
      for (const s of [1, -1]) {
        const x = inicio + s * passo0 * 2 ** k;
        const y = olhar(x);
        if (y !== null) pontos.push([x, y]);
      }
    }
    pontos.sort((p, q) => p[0] - q[0]);
    let par: [[number, number], [number, number]] | null = null;
    for (let i = 1; i < pontos.length; i++) {
      const [p, q] = [pontos[i - 1]!, pontos[i]!];
      if (p[1] * q[1] > 0) continue;
      if (!par || Math.min(Math.abs(p[0] - inicio), Math.abs(q[0] - inicio)) < Math.min(Math.abs(par[0][0] - inicio), Math.abs(par[1][0] - inicio))) par = [p, q];
    }
    if (par) {
      let [[xa, y1], [xb]] = par;
      for (let k = 0; k < 200 && Math.abs(melhor.y) > tolerancia; k++) {
        const m = (xa + xb) / 2;
        const y = olhar(m);
        if (y === null || m === xa || m === xb) break;
        if (y1 * y <= 0) xb = m;
        else [xa, y1] = [m, y];
      }
    }
  }
  // 3,0000000000004 → 3, se a conta continuar batendo
  for (let casas = 0; casas <= 10; casas++) {
    const x = Number(melhor.x.toFixed(casas));
    const y = g(x);
    if (y !== null && Math.abs(y) <= Math.max(tolerancia, Math.abs(melhor.y))) {
      melhor = { x, y };
      break;
    }
  }
  return { x: melhor.x, valor: melhor.y + alvo, achou: Math.abs(melhor.y) <= Math.max(1e-3, tolerancia) };
}

/** Atingir meta na planilha: muda `variavel` até a fórmula de `objetivo` dar `alvo`. A planilha fica como estava. */
export function atingirMeta(p: Planilha, aba: Aba, objetivo: string, alvo: number, variavel: string, regiao: Regiao = PT_BR): { x: number; valor: number; achou: boolean } {
  const antes = aba.celulas.get(variavel);
  const mudadas = [{ aba, chaves: [variavel] }];
  const por = (cel: Celula | undefined): void => {
    if (cel) aba.celulas.set(variavel, cel);
    else aba.celulas.delete(variavel);
    recalcular(p, { regiao, mudadas });
  };
  try {
    return acharMeta(
      (x) => {
        por({ valor: x, texto: "", estilo: antes?.estilo ?? 0 });
        const cel = aba.celulas.get(objetivo);
        return cel && !cel.erro && typeof cel.valor === "number" ? cel.valor : null;
      },
      alvo,
      typeof antes?.valor === "number" ? antes.valor : 0,
    );
  } finally {
    por(antes);
  }
}

// ------------------------------------------------------------------ Consolidar

export type FuncaoConsolidar = "SUM" | "COUNT" | "AVERAGE" | "MAX" | "MIN" | "PRODUCT" | "COUNTNUMS" | "STDEV" | "STDEVP" | "VAR" | "VARP";
export const FUNCOES_CONSOLIDAR: Array<[FuncaoConsolidar, string]> = [
  ["SUM", "Soma"], ["COUNT", "Contagem"], ["AVERAGE", "Média"], ["MAX", "Máximo"], ["MIN", "Mínimo"], ["PRODUCT", "Produto"],
  ["COUNTNUMS", "Contar números"], ["STDEV", "Desvio padrão"], ["STDEVP", "Desvio padrão (população)"], ["VAR", "Variância"], ["VARP", "Variância (população)"],
];

function resumir(vs: Valor[], f: FuncaoConsolidar): Valor {
  const cheias = vs.filter((v) => v !== null && v !== "");
  const n = vs.filter((v): v is number => typeof v === "number");
  if (f === "COUNT") return cheias.length;
  if (f === "COUNTNUMS") return n.length;
  if (!n.length) return null;
  const soma = n.reduce((a, b) => a + b, 0);
  if (f === "SUM") return soma;
  if (f === "AVERAGE") return soma / n.length;
  if (f === "MAX") return n.reduce((a, b) => Math.max(a, b));
  if (f === "MIN") return n.reduce((a, b) => Math.min(a, b));
  if (f === "PRODUCT") return n.reduce((a, b) => a * b, 1);
  const amostra = f === "STDEV" || f === "VAR";
  if (n.length < (amostra ? 2 : 1)) return null;
  const m = soma / n.length;
  const v = n.reduce((a, x) => a + (x - m) ** 2, 0) / (n.length - (amostra ? 1 : 0));
  return f === "VAR" || f === "VARP" ? v : Math.sqrt(v);
}

/**
 * Dados → Consolidar: junta vários intervalos num só. Sem rótulos, por posição; com rótulos na linha de cima e/ou na
 * coluna da esquerda, por nome (a ordem é a de aparição).
 */
export function mudancasConsolidar(
  p: Planilha, destino: { aba: Aba; l: number; c: number }, fontes: Array<{ aba: Aba; intervalo: Intervalo }>,
  o: { funcao: FuncaoConsolidar; linhaDeCima: boolean; colunaDaEsquerda: boolean }, regiao: Regiao = PT_BR,
): Mudanca[] {
  const linhas: string[] = [];
  const colunas: string[] = [];
  const rotuloL = new Map<string, string>();
  const rotuloC = new Map<string, string>();
  const grupos = new Map<string, Valor[]>();
  const formatos = new Map<string, number>();
  const texto = (aba: Aba, l: number, c: number): string => aba.celulas.get(chave(l, c))?.texto ?? "";
  for (const { aba, intervalo } of fontes) {
    const i = aparar(aba, intervalo);
    const l0 = i.l1 + (o.linhaDeCima ? 1 : 0);
    const c0 = i.c1 + (o.colunaDaEsquerda ? 1 : 0);
    for (let l = l0; l <= i.l2; l++) {
      const rl = o.colunaDaEsquerda ? texto(aba, l, i.c1) : String(l - l0);
      if (o.colunaDaEsquerda && !rl) continue;
      const kl = rl.toLowerCase();
      if (!rotuloL.has(kl)) {
        rotuloL.set(kl, rl);
        linhas.push(kl);
      }
      for (let c = c0; c <= i.c2; c++) {
        const rc = o.linhaDeCima ? texto(aba, i.l1, c) : String(c - c0);
        if (o.linhaDeCima && !rc) continue;
        const kc = rc.toLowerCase();
        if (!rotuloC.has(kc)) {
          rotuloC.set(kc, rc);
          colunas.push(kc);
        }
        const cel = aba.celulas.get(chave(l, c));
        if (!cel || cel.erro) continue;
        const k = `${kl}\u0000${kc}`;
        (grupos.get(k) ?? grupos.set(k, []).get(k)!).push(cel.valor);
        if (!formatos.has(kc) && typeof cel.valor === "number") formatos.set(kc, cel.estilo);
      }
    }
  }
  const { aba, l: l0, c: c0 } = destino;
  const m: Mudanca[] = [];
  const contagem = o.funcao === "COUNT" || o.funcao === "COUNTNUMS";
  const por = (l: number, c: number, valor: Valor, formatoDe?: number): void => {
    const k = chave(l, c);
    const antes = aba.celulas.get(k);
    if (valor === null && !antes) return;
    const formato = formatoDe !== undefined && !contagem ? p.estilos[formatoDe]?.formato : undefined;
    // o número leva o formato da origem (moeda, %) quando o destino está em Geral
    const estilo = formato && formato !== "General" && (p.estilos[antes?.estilo ?? 0]?.formato ?? "General") === "General" ? estiloComFormato(p, antes?.estilo ?? 0, formato) : (antes?.estilo ?? 0);
    m.push({ aba, chave: k, antes, depois: { valor, texto: formatarValor(valor, p.estilos[estilo]?.formato ?? "General", regiao), estilo } });
  };
  const dl = o.linhaDeCima ? 1 : 0;
  const dc = o.colunaDaEsquerda ? 1 : 0;
  if (o.linhaDeCima) colunas.forEach((k, j) => por(l0, c0 + dc + j, rotuloC.get(k)!));
  linhas.forEach((kl, i) => {
    if (o.colunaDaEsquerda) por(l0 + dl + i, c0, rotuloL.get(kl)!);
    colunas.forEach((kc, j) => por(l0 + dl + i, c0 + dc + j, resumir(grupos.get(`${kl}\u0000${kc}`) ?? [], o.funcao), formatos.get(kc)));
  });
  return m;
}

function estiloComFormato(p: Planilha, base: number, formato: string): number {
  const novo = { ...p.estilos[base]!, formato };
  const alvo = JSON.stringify(novo);
  const i = p.estilos.findIndex((e) => JSON.stringify(e) === alvo);
  return i >= 0 ? i : p.estilos.push(novo) - 1;
}

// ------------------------------------------------------------------ Filtro avançado

/**
 * Linhas da lista (a 1ª é o cabeçalho) que passam nos critérios: cada linha de critérios é um OU, as colunas dela são E.
 * Texto sem operador vale para o que COMEÇA com ele, como no Excel. null = algum título de critério não existe na lista.
 */
export function linhasDoFiltroAvancado(lista: { aba: Aba; intervalo: Intervalo }, crit: { aba: Aba; intervalo: Intervalo }, unicas: boolean): { linhas: number[]; desconhecido?: string } {
  const li = aparar(lista.aba, lista.intervalo);
  const ci = crit.intervalo;
  const cel = (a: Aba, l: number, c: number): Celula | undefined => a.celulas.get(chave(l, c));
  const normal = (t: string): string => t.trim().toLowerCase();
  const colunaDe = new Map<string, number>();
  for (let c = li.c1; c <= li.c2; c++) {
    const t = normal(cel(lista.aba, li.l1, c)?.texto ?? "");
    if (t && !colunaDe.has(t)) colunaDe.set(t, c);
  }
  const regras: Array<Array<{ c: number; f: (v: Valor) => boolean }>> = [];
  for (let l = ci.l1 + 1; l <= Math.min(ci.l2, Math.max(ci.l1 + 1, crit.aba.linhas - 1)); l++) {
    const regra: Array<{ c: number; f: (v: Valor) => boolean }> = [];
    for (let c = ci.c1; c <= ci.c2; c++) {
      const x = cel(crit.aba, l, c);
      if (!x || x.valor === null || x.valor === "") continue;
      const titulo = cel(crit.aba, ci.l1, c)?.texto ?? "";
      const alvo = colunaDe.get(normal(titulo));
      if (alvo === undefined) return { linhas: [], desconhecido: titulo || `${indiceParaColuna(c)}${ci.l1 + 1}` };
      const v = x.valor;
      const comeca = typeof v === "string" && !/^[<>=]/.test(v) && !Number.isFinite(Number(v.replace(",", ".")));
      regra.push({ c: alvo, f: criterio(comeca ? `${v}*` : v) });
    }
    regras.push(regra); // linha em branco: passa tudo, como no Excel
  }
  const vistas = new Set<string>();
  const linhas: number[] = [];
  for (let l = li.l1 + 1; l <= li.l2; l++) {
    if (regras.length && !regras.some((r) => r.every(({ c, f }) => f(cel(lista.aba, l, c)?.valor ?? null)))) continue;
    if (unicas) {
      const k = JSON.stringify(Array.from({ length: li.c2 - li.c1 + 1 }, (_, i) => normal(cel(lista.aba, l, li.c1 + i)?.texto ?? "")));
      if (vistas.has(k)) continue;
      vistas.add(k);
    }
    linhas.push(l);
  }
  return { linhas };
}

// ------------------------------------------------------------------ Ir para especial, inválidos e erros

export type TipoEspecial = "constantes" | "formulas" | "vazias" | "erros" | "numeros" | "textos" | "notas" | "validacao" | "condicional" | "ultima" | "diferencasLinha" | "diferencasColuna";
export const TIPOS_ESPECIAIS: Array<[TipoEspecial, string]> = [
  ["constantes", "Constantes"], ["numeros", "Números digitados"], ["textos", "Textos digitados"], ["formulas", "Fórmulas"], ["erros", "Erros"], ["vazias", "Em branco"],
  ["notas", "Notas e comentários"], ["validacao", "Validação de dados"], ["condicional", "Formatos condicionais"],
  ["diferencasLinha", "Diferenças na linha"], ["diferencasColuna", "Diferenças na coluna"], ["ultima", "Última célula"],
];

/** Células do intervalo que são do tipo pedido. `ativa` é a referência das diferenças. */
export function celulasEspeciais(aba: Aba, i: Intervalo, tipo: TipoEspecial, ativa: { l: number; c: number }): Array<[number, number]> {
  if (tipo === "ultima") return [[Math.max(0, aba.linhas - 1), Math.max(0, aba.colunas - 1)]];
  const r = aparar(aba, i);
  const out: Array<[number, number]> = [];
  const dentro = (l: number, c: number): boolean => l >= r.l1 && l <= r.l2 && c >= r.c1 && c <= r.c2;
  if (tipo === "validacao" || tipo === "condicional") {
    const lista = (tipo === "validacao" ? aba.validacoes : aba.condicionais) ?? [];
    for (const v of lista) for (const x of v.intervalos) {
      for (let l = Math.max(x.l1, r.l1); l <= Math.min(x.l2, r.l2); l++) for (let c = Math.max(x.c1, r.c1); c <= Math.min(x.c2, r.c2); c++) out.push([l, c]);
    }
    return out;
  }
  if (tipo === "notas") {
    for (const k of aba.comentarios?.keys() ?? []) {
      const [l, c] = k.split(",").map(Number) as [number, number];
      if (dentro(l, c)) out.push([l, c]);
    }
    return out;
  }
  const v = (l: number, c: number): Valor => aba.celulas.get(chave(l, c))?.valor ?? null;
  for (let l = r.l1; l <= r.l2; l++) {
    for (let c = r.c1; c <= r.c2; c++) {
      const x = aba.celulas.get(chave(l, c));
      const cheia = !!x && (x.valor !== null || x.formula !== undefined) && x.valor !== "";
      const ok =
        tipo === "vazias" ? !cheia
        : tipo === "formulas" ? x?.formula !== undefined
        : tipo === "erros" ? !!x?.erro
        : tipo === "constantes" ? cheia && x!.formula === undefined && !x!.deOrigem
        : tipo === "numeros" ? cheia && x!.formula === undefined && !x!.deOrigem && typeof x!.valor === "number"
        : tipo === "textos" ? cheia && x!.formula === undefined && !x!.deOrigem && typeof x!.valor === "string" && !x!.erro
        : tipo === "diferencasLinha" ? v(l, c) !== v(l, ativa.c)
        : v(l, c) !== v(ativa.l, c);
      if (ok) out.push([l, c]);
    }
  }
  return out;
}

/** Células com valor que a validação delas não aceita (Circular dados inválidos). Vai até 255, como o Excel. */
export function celulasInvalidas(p: Planilha, ai: number, regiao: Regiao = PT_BR): Array<[number, number]> {
  const aba = p.abas[ai];
  const out: Array<[number, number]> = [];
  for (const v of aba?.validacoes ?? []) {
    if (v.tipo === "any") continue;
    for (const i of v.intervalos) {
      const r = aparar(aba!, i);
      for (let l = r.l1; l <= r.l2; l++) {
        for (let c = r.c1; c <= r.c2; c++) {
          const cel = aba!.celulas.get(chave(l, c));
          if (!cel || cel.valor === null || cel.valor === "") continue;
          if (!valorValido(p, ai, v, l, c, cel.valor, regiao)) out.push([l, c]);
          if (out.length >= 255) return out;
        }
      }
    }
  }
  return out;
}

/** O que cada erro quer dizer, em palavras. */
export const EXPLICACAO_DO_ERRO: Record<string, string> = {
  "#DIV/0!": "A fórmula divide por zero ou por uma célula vazia.",
  "#VALUE!": "Um dos valores é de um tipo que a conta não aceita (por exemplo, texto no lugar de número).",
  "#REF!": "A fórmula aponta para uma célula que não existe mais.",
  "#NAME?": "Há um nome ou uma função que não foi reconhecida. Confira a escrita.",
  "#N/A": "O valor procurado não foi encontrado.",
  "#NUM!": "O número é inválido ou grande demais para a conta.",
  "#NULL!": "Os intervalos da fórmula não têm nenhuma célula em comum.",
  "#SPILL!": "O resultado ocupa várias células, e alguma delas já está preenchida.",
  "#CALC!": "A conta não pôde ser feita (por exemplo, um filtro sem nenhum resultado).",
};

export function celulasComErro(aba: Aba): Array<{ l: number; c: number; codigo: string }> {
  const out: Array<{ l: number; c: number; codigo: string }> = [];
  for (const [k, cel] of aba.celulas) {
    if (!cel.erro || cel.imagem) continue;
    const v = k.indexOf(",");
    out.push({ l: +k.slice(0, v), c: +k.slice(v + 1), codigo: String(cel.valor) });
  }
  return out.sort((a, b) => a.l - b.l || a.c - b.c);
}

// ------------------------------------------------------------------ Nomes a partir da seleção

/** Texto de um rótulo como nome válido: espaços e sinais viram "_". */
export function nomeDoRotulo(t: string): string | null {
  let n = t.trim().replace(/[^\p{L}\p{N}_.\\]+/gu, "_").replace(/^_+|_+$/g, "");
  if (!n) return null;
  if (/^[\d.]/.test(n) || erroDoNomeDefinido(n)) n = `_${n}`;
  return erroDoNomeDefinido(n) ? null : n;
}

/** Fórmulas → Criar a partir da seleção: cada rótulo da borda dá nome às células ao lado dele. */
export function nomesDaSelecao(aba: Aba, i: Intervalo, de: { cima: boolean; esquerda: boolean; baixo: boolean; direita: boolean }): Array<{ nome: string; ref: string }> {
  const r = aparar(aba, i);
  const l1 = r.l1 + (de.cima ? 1 : 0), l2 = r.l2 - (de.baixo ? 1 : 0);
  const c1 = r.c1 + (de.esquerda ? 1 : 0), c2 = r.c2 - (de.direita ? 1 : 0);
  if (l2 < l1 || c2 < c1) return [];
  const out = new Map<string, { nome: string; ref: string }>();
  const por = (l: number, c: number, alvo: Intervalo): void => {
    const cel = aba.celulas.get(chave(l, c));
    const nome = typeof cel?.valor === "string" && !cel.erro ? nomeDoRotulo(cel.valor) : null;
    if (nome) out.set(nome.toLowerCase(), { nome, ref: refDoIntervalo(aba, alvo) });
  };
  for (let c = c1; c <= c2; c++) {
    if (de.cima) por(r.l1, c, { l1, c1: c, l2, c2: c });
    if (de.baixo) por(r.l2, c, { l1, c1: c, l2, c2: c });
  }
  for (let l = l1; l <= l2; l++) {
    if (de.esquerda) por(l, r.c1, { l1: l, c1, l2: l, c2 });
    if (de.direita) por(l, r.c2, { l1: l, c1, l2: l, c2 });
  }
  return [...out.values()];
}

// ------------------------------------------------------------------ Série

export interface OpcoesSerie {
  sentido: "linhas" | "colunas";
  tipo: "linear" | "crescimento" | "dia" | "diaUtil" | "mes" | "ano";
  incremento: number;
  limite?: number | undefined;
}

/** Valores da série a partir de `ini`: até `max` itens ou até o limite. */
export function valoresDaSerie(ini: number, o: OpcoesSerie, max: number): number[] {
  const out = [ini];
  const passou = (x: number): boolean => o.limite !== undefined && (o.incremento < 0 || (o.tipo === "crescimento" && o.incremento < 1) ? x < o.limite - 1e-9 : x > o.limite + 1e-9);
  if (passou(ini)) return [];
  const base = dataDeSerial(Math.floor(ini));
  const emMeses = (n: number): number => {
    // 31/jan + 1 mês = último dia de fevereiro
    const alvo = new Date(Date.UTC(base.getUTCFullYear(), base.getUTCMonth() + n, 1));
    const ultimo = new Date(Date.UTC(alvo.getUTCFullYear(), alvo.getUTCMonth() + 1, 0)).getUTCDate();
    return serialDeData(alvo.getUTCFullYear(), alvo.getUTCMonth() + 1, Math.min(base.getUTCDate(), ultimo)) ?? NaN;
  };
  for (let k = 1; k < max; k++) {
    const ant = out[k - 1]!;
    let x: number;
    if (o.tipo === "linear" || o.tipo === "dia") x = Number((ini + k * o.incremento).toPrecision(15));
    else if (o.tipo === "crescimento") x = ant * o.incremento;
    else if (o.tipo === "mes") x = emMeses(Math.trunc(k * o.incremento));
    else if (o.tipo === "ano") x = emMeses(Math.trunc(k * o.incremento) * 12);
    else {
      x = ant;
      for (let falta = Math.abs(Math.trunc(o.incremento)); falta > 0; ) {
        x += Math.sign(o.incremento);
        const dia = dataDeSerial(x).getUTCDay();
        if (dia !== 0 && dia !== 6) falta--;
      }
    }
    if (!Number.isFinite(x) || passou(x) || (x === ant && o.limite !== undefined)) break;
    out.push(x);
  }
  return out;
}

/** Início → Preencher → Série: cada coluna (ou linha) da seleção parte da sua primeira célula. */
export function mudancasSerie(p: Planilha, aba: Aba, i: Intervalo, o: OpcoesSerie, regiao: Regiao = PT_BR): Mudanca[] {
  const m: Mudanca[] = [];
  const emColuna = o.sentido === "colunas";
  // com uma célula só, a série vai até o limite
  const unica = i.l1 === i.l2 && i.c1 === i.c2;
  const quantos = unica ? (o.limite === undefined ? 1 : 10_000) : emColuna ? i.l2 - i.l1 + 1 : i.c2 - i.c1 + 1;
  const [de, ate] = emColuna ? [i.c1, i.c2] : [i.l1, i.l2];
  for (let j = de; j <= ate; j++) {
    const primeira = aba.celulas.get(emColuna ? chave(i.l1, j) : chave(j, i.c1));
    if (typeof primeira?.valor !== "number") continue;
    valoresDaSerie(primeira.valor, o, quantos).forEach((valor, k) => {
      if (!k) return;
      const [l, c] = emColuna ? [i.l1 + k, j] : [j, i.c1 + k];
      if (l > 1_048_575 || c > 16_383) return;
      const kk = chave(l, c);
      const estilo = primeira.estilo;
      m.push({ aba, chave: kk, antes: aba.celulas.get(kk), depois: { valor, texto: formatarValor(valor, p.estilos[estilo]?.formato ?? "General", regiao), estilo } });
    });
  }
  return m;
}


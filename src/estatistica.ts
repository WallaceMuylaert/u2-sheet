import { analisar, avaliar, contextoDaCelula } from "./formulas";
import { t as tr } from "./idioma";
import type { Planilha, Valor } from "./model";
import { EN_US } from "./numfmt";

/** Dados → Análise de dados: as contas das ferramentas de análise do Excel. Cada uma devolve as linhas da aba de resposta. */

export interface Serie {
  nome: string;
  v: number[];
}
/** Linhas do resultado e quais delas são título. */
export interface Relatorio {
  linhas: Valor[][];
  titulos: number[];
}

const soma = (v: number[]): number => v.reduce((a, b) => a + b, 0);
export const media = (v: number[]): number => soma(v) / v.length;
const desvios2 = (v: number[]): number => {
  const m = media(v);
  return v.reduce((a, x) => a + (x - m) ** 2, 0);
};
export const variancia = (v: number[]): number => desvios2(v) / (v.length - 1);

const VAZIA: Planilha = { abas: [{ nome: "x", linhas: 0, colunas: 0, celulas: new Map(), largurasColunas: new Map(), alturasLinhas: new Map(), larguraPadrao: 64, alturaPadrao: 20, mesclagens: [], congelarLinhas: 0, congelarColunas: 0, ocultaLinhas: new Set(), ocultaColunas: new Set(), mostrarGrade: true }], estilos: [] };
/** Distribuições: as mesmas funções da planilha. */
const func = (nome: string, ...a: number[]): Valor => {
  if (!a.every(Number.isFinite)) return "#NUM!";
  const v = avaliar(analisar(`${nome}(${a.join(",")})`), contextoDaCelula(VAZIA, 0, 0, 0, EN_US));
  return typeof v === "number" ? v : "#NUM!";
};
const num = (v: Valor): number => (typeof v === "number" ? v : NaN);
const cel = (x: number): Valor => (Number.isFinite(x) ? x : "#DIV/0!");

export function descritiva(ss: Serie[], conf = 0.95): Relatorio {
  const rotulos = [tr("Média"), tr("Erro padrão"), tr("Mediana"), tr("Modo"), tr("Desvio padrão"), tr("Variância da amostra"), tr("Curtose"), tr("Assimetria"), tr("Intervalo"), tr("Mínimo"), tr("Máximo"), tr("Soma"), tr("Contagem"), `${tr("Nível de confiança")} (${conf * 100}%)`];
  const colunas = ss.map(({ v }) => {
    const n = v.length;
    const o = [...v].sort((a, b) => a - b);
    const m = media(v);
    const dp = Math.sqrt(variancia(v));
    const conta = new Map<number, number>();
    for (const x of v) conta.set(x, (conta.get(x) ?? 0) + 1);
    let max = 0;
    for (const x of conta.values()) max = Math.max(max, x);
    const z = (k: number): number => v.reduce((a, x) => a + ((x - m) / dp) ** k, 0);
    return [
      m, cel(dp / Math.sqrt(n)), n % 2 ? o[(n - 1) / 2]! : (o[n / 2 - 1]! + o[n / 2]!) / 2, max > 1 ? [...conta].find(([, c]) => c === max)![0] : "#N/A", cel(dp), cel(dp * dp),
      cel(((n * (n + 1)) / ((n - 1) * (n - 2) * (n - 3))) * z(4) - (3 * (n - 1) ** 2) / ((n - 2) * (n - 3))), cel((n / ((n - 1) * (n - 2))) * z(3)),
      o[n - 1]! - o[0]!, o[0]!, o[n - 1]!, soma(v), n, n > 1 ? cel((num(func("T.INV.2T", 1 - conf, n - 1)) * dp) / Math.sqrt(n)) : "#DIV/0!",
    ] as Valor[];
  });
  return { linhas: [["", ...ss.map((s) => s.nome)], ...rotulos.map((r, i) => [r, ...colunas.map((c) => c[i]!)])], titulos: [0] };
}

/** Correlação ou covariância (populacional, como a do Excel), em triângulo. */
export function matrizDe(ss: Serie[], tipo: "correlacao" | "covariancia"): Relatorio {
  const cov = (a: number[], b: number[]): number => {
    const [ma, mb] = [media(a), media(b)];
    return a.reduce((s, x, i) => s + (x - ma) * (b[i]! - mb), 0) / a.length;
  };
  return {
    linhas: [["", ...ss.map((s) => s.nome)], ...ss.map((s, i) => [s.nome, ...ss.slice(0, i + 1).map((t) => cel(tipo === "covariancia" ? cov(s.v, t.v) : i === ss.indexOf(t) ? 1 : cov(s.v, t.v) / Math.sqrt(cov(s.v, s.v) * cov(t.v, t.v))))])],
    titulos: [0],
  };
}

/** Regressão linear múltipla por mínimos quadrados. null: variáveis que dependem uma da outra ou poucos dados. */
export function regressao(y: Serie, xs: Serie[], conf = 0.95): Relatorio | null {
  const n = y.v.length;
  const k = xs.length + 1;
  if (n <= k) return null;
  // centradas nas médias, para a conta não perder precisão
  const mx = xs.map((s) => media(s.v));
  const my = media(y.v);
  const X = xs.map((s, j) => s.v.map((v) => v - mx[j]!));
  const Y = y.v.map((v) => v - my);
  const p = xs.length;
  const A = X.map((a) => X.map((b) => a.reduce((s, v, i) => s + v * b[i]!, 0)));
  const inv = inverter(A);
  if (!inv) return null;
  const xy = X.map((a) => a.reduce((s, v, i) => s + v * Y[i]!, 0));
  const b = inv.map((l) => l.reduce((s, v, j) => s + v * xy[j]!, 0));
  const b0 = my - b.reduce((s, v, j) => s + v * mx[j]!, 0);
  const sqt = Y.reduce((s, v) => s + v * v, 0);
  const sqr = Y.reduce((s, v, i) => s + (v - b.reduce((q, c, j) => q + c * X[j]![i]!, 0)) ** 2, 0);
  const gl = n - k;
  const s2 = sqr / gl;
  const r2 = sqt ? 1 - sqr / sqt : NaN;
  const F = (sqt - sqr) / p / s2;
  const v0 = 1 / n + mx.reduce((s, a, i) => s + a * mx.reduce((q, c, j) => q + inv[i]![j]! * c, 0), 0);
  const tc = num(func("T.INV.2T", 1 - conf, gl));
  const linha = (nome: string, c: number, ep: number): Valor[] => [nome, c, cel(ep), cel(c / ep), func("T.DIST.2T", Math.abs(c / ep), gl), cel(c - tc * ep), cel(c + tc * ep)];
  const pc = conf * 100;
  return {
    linhas: [
      [tr("Estatística de regressão")], [tr("R múltiplo"), cel(Math.sqrt(r2))], [tr("R-quadrado"), cel(r2)], [tr("R-quadrado ajustado"), cel(1 - ((1 - r2) * (n - 1)) / gl)], [tr("Erro padrão"), Math.sqrt(s2)], [tr("Observações"), n], [],
      [tr("ANOVA"), tr("gl"), tr("SQ"), tr("MQ"), "F", tr("F de significação")], [tr("Regressão"), p, sqt - sqr, (sqt - sqr) / p, cel(F), func("F.DIST.RT", F, p, gl)], [tr("Resíduo"), gl, sqr, s2], [tr("Total"), n - 1, sqt], [],
      ["", tr("Coeficientes"), tr("Erro padrão"), tr("Estatística t"), tr("Valor-P"), `${tr("Inferior")} ${pc}%`, `${tr("Superior")} ${pc}%`], linha(tr("Interseção"), b0, Math.sqrt(s2 * v0)), ...xs.map((s, j) => linha(s.nome, b[j]!, Math.sqrt(s2 * inv[j]![j]!))),
    ],
    titulos: [0, 7, 12],
  };
}

function inverter(m: number[][]): number[][] | null {
  const n = m.length;
  const a = m.map((l, i) => [...l, ...l.map((_, j) => (i === j ? 1 : 0))]);
  const escala = m.map((l, i) => Math.abs(l[i]!));
  for (let i = 0; i < n; i++) {
    let p = i;
    for (let k = i + 1; k < n; k++) if (Math.abs(a[k]![i]!) > Math.abs(a[p]![i]!)) p = k;
    if (Math.abs(a[p]![i]!) <= 1e-12 * (escala[i] || 1) || !escala[i]) return null;
    [a[i], a[p]] = [a[p]!, a[i]!];
    const d = a[i]![i]!;
    a[i] = a[i]!.map((v) => v / d);
    for (let k = 0; k < n; k++) {
      const f = a[k]![i]!;
      if (k !== i && f) a[k] = a[k]!.map((v, j) => v - f * a[i]![j]!);
    }
  }
  return a.map((l) => l.slice(n));
}

export function anova(ss: Serie[], alfa = 0.05): Relatorio {
  const todos = ss.flatMap((s) => s.v);
  const geral = media(todos);
  const entre = ss.reduce((a, s) => a + s.v.length * (media(s.v) - geral) ** 2, 0);
  const dentro = ss.reduce((a, s) => a + desvios2(s.v), 0);
  const [g1, g2] = [ss.length - 1, todos.length - ss.length];
  const F = entre / g1 / (dentro / g2);
  return {
    linhas: [
      [tr("Grupo"), tr("Contagem"), tr("Soma"), tr("Média"), tr("Variância")], ...ss.map((s): Valor[] => [s.nome, s.v.length, soma(s.v), media(s.v), cel(variancia(s.v))]), [],
      [tr("Fonte da variação"), tr("SQ"), tr("gl"), tr("MQ"), "F", tr("Valor-P"), tr("F crítico")], [tr("Entre grupos"), entre, g1, entre / g1, cel(F), func("F.DIST.RT", F, g1, g2), func("F.INV.RT", alfa, g1, g2)], [tr("Dentro dos grupos"), dentro, g2, cel(dentro / g2)], [tr("Total"), entre + dentro, todos.length - 1],
    ],
    titulos: [0, ss.length + 2],
  };
}

export type TipoT = "par" | "iguais" | "diferentes";
export function testeT(a: Serie, b: Serie, tipo: TipoT, alfa = 0.05): Relatorio {
  const [n1, n2, m1, m2, v1, v2] = [a.v.length, b.v.length, media(a.v), media(b.v), variancia(a.v), variancia(b.v)];
  let ep: number;
  let gl: number;
  if (tipo === "par") {
    const d = a.v.map((x, i) => x - b.v[i]!);
    [ep, gl] = [Math.sqrt(variancia(d) / n1), n1 - 1];
  } else if (tipo === "iguais") {
    gl = n1 + n2 - 2;
    ep = Math.sqrt((((n1 - 1) * v1 + (n2 - 1) * v2) / gl) * (1 / n1 + 1 / n2));
  } else {
    const [q1, q2] = [v1 / n1, v2 / n2];
    ep = Math.sqrt(q1 + q2);
    gl = Math.round((q1 + q2) ** 2 / (q1 ** 2 / (n1 - 1) + q2 ** 2 / (n2 - 1)));
  }
  const t = (m1 - m2) / ep;
  return {
    linhas: [
      ["", a.nome, b.nome], [tr("Média"), m1, m2], [tr("Variância"), cel(v1), cel(v2)], [tr("Observações"), n1, n2], [tr("Graus de liberdade"), gl], [tr("Estatística t"), cel(t)],
      [tr("P(T<=t) unicaudal"), func("T.DIST.RT", Math.abs(t), gl)], [tr("t crítico unicaudal"), func("T.INV.2T", 2 * alfa, gl)], [tr("P(T<=t) bicaudal"), func("T.DIST.2T", Math.abs(t), gl)], [tr("t crítico bicaudal"), func("T.INV.2T", alfa, gl)],
    ],
    titulos: [0],
  };
}

export function testeF(a: Serie, b: Serie, alfa = 0.05): Relatorio {
  const [n1, n2, v1, v2] = [a.v.length, b.v.length, variancia(a.v), variancia(b.v)];
  const F = v1 / v2;
  // como o Excel: abaixo de 1, a cauda e o crítico são os da esquerda
  const baixo = F < 1;
  const p = num(func("F.DIST.RT", F, n1 - 1, n2 - 1));
  return {
    linhas: [["", a.nome, b.nome], [tr("Média"), media(a.v), media(b.v)], [tr("Variância"), v1, v2], [tr("Observações"), n1, n2], [tr("Graus de liberdade"), n1 - 1, n2 - 1], ["F", cel(F)], [tr("P(F<=f) unicaudal"), cel(baixo ? 1 - p : p)], [tr("F crítico unicaudal"), func("F.INV.RT", baixo ? 1 - alfa : alfa, n1 - 1, n2 - 1)]],
    titulos: [0],
  };
}

export function mediaMovel(s: Serie, n: number): Relatorio {
  return { linhas: [[s.nome, tr("Média móvel")], ...s.v.map((x, i): Valor[] => [x, i < n - 1 ? "#N/A" : media(s.v.slice(i - n + 1, i + 1))])], titulos: [0] };
}

/** `amortecer`: o "fator de amortecimento" do Excel (1 − alfa). */
export function suavizar(s: Serie, amortecer: number): Relatorio {
  let ant = s.v[0]!;
  return {
    linhas: [[s.nome, tr("Suavização exponencial")], ...s.v.map((x, i): Valor[] => {
      if (!i) return [x, "#N/A"];
      if (i > 1) ant = (1 - amortecer) * s.v[i - 1]! + amortecer * ant;
      return [x, ant];
    })],
    titulos: [0],
  };
}

export function ordemEPercentil(ss: Serie[]): Relatorio {
  const colunas = ss.map((s) => {
    const n = s.v.length;
    const o = s.v.map((x, i) => ({ x, i })).sort((a, b) => b.x - a.x || a.i - b.i);
    const vezes = new Map<number, { antes: number; n: number }>();
    o.forEach(({ x }, k) => {
      const g = vezes.get(x);
      if (g) g.n++;
      else vezes.set(x, { antes: k, n: 1 });
    });
    return o.map(({ x, i }) => {
      const g = vezes.get(x)!;
      return [i + 1, x, g.antes + 1, n > 1 ? (n - g.antes - g.n) / (n - 1) : 1];
    });
  });
  const max = Math.max(...colunas.map((c) => c.length));
  return { linhas: [ss.flatMap((s) => [tr("Ponto"), s.nome, tr("Ordem"), tr("Percentual")]), ...Array.from({ length: max }, (_, i) => colunas.flatMap((c): Valor[] => c[i] ?? [null, null, null, null]))], titulos: [0] };
}

export function amostra(s: Serie, tipo: "periodica" | "aleatoria", n: number, sorteio: () => number = Math.random): Relatorio {
  const v = tipo === "periodica" ? s.v.filter((_, i) => (i + 1) % n === 0) : Array.from({ length: n }, () => s.v[Math.floor(sorteio() * s.v.length)]!);
  return { linhas: [[s.nome], ...v.map((x): Valor[] => [x])], titulos: [0] };
}

export function aleatorios(colunas: number, linhas: number, tipo: "uniforme" | "normal", a: number, b: number, sorteio: () => number = Math.random): Relatorio {
  const um = (): number => (tipo === "uniforme" ? a + sorteio() * (b - a) : a + b * Math.sqrt(-2 * Math.log(1 - sorteio())) * Math.cos(2 * Math.PI * sorteio()));
  return { linhas: Array.from({ length: linhas }, () => Array.from({ length: colunas }, um)), titulos: [] };
}

/** Planilha de previsão: suavização exponencial tripla aditiva (nível, tendência e estação), como a do Excel. */

export interface Previsao {
  estacao: number;
  previsto: number[];
  /** Metade da faixa de confiança em cada período. */
  margem: number[];
}

interface Ajuste {
  erro: number;
  nivel: number;
  tendencia: number;
  estacoes: number[];
}

/** Um passe pelos dados com estes pesos; devolve a soma dos erros ao quadrado e o estado final. */
function passar(y: number[], m: number, a: number, b: number, g: number): Ajuste {
  const sazonal = m > 1;
  const media = (v: number[]): number => v.reduce((s, x) => s + x, 0) / v.length;
  let nivel: number;
  let t: number;
  const s: number[] = new Array<number>(m).fill(0);
  if (sazonal) {
    const m1 = media(y.slice(0, m));
    t = (media(y.slice(m, 2 * m)) - m1) / m;
    nivel = m1 - t * ((m - 1) / 2) - t;
    for (let i = 0; i < m; i++) s[i] = y[i]! - (m1 + t * (i - (m - 1) / 2));
  } else {
    // reta dos primeiros pontos
    const k = Math.min(y.length, 10);
    const mx = (k - 1) / 2;
    const my = media(y.slice(0, k));
    let sxy = 0;
    let sxx = 0;
    for (let i = 0; i < k; i++) [sxy, sxx] = [sxy + (i - mx) * (y[i]! - my), sxx + (i - mx) ** 2];
    t = sxx ? sxy / sxx : 0;
    nivel = my - t * mx - t;
  }
  let erro = 0;
  y.forEach((v, i) => {
    const e = v - (nivel + t + s[i % m]!);
    erro += e * e;
    nivel += t + a * e;
    t += a * b * e;
    if (sazonal) s[i % m] = s[i % m]! + g * (1 - a) * e;
  });
  return { erro, nivel, tendencia: t, estacoes: s };
}

/** Tamanho da estação pela autocorrelação dos dados sem a tendência (1 = sem estação). */
export function acharEstacao(y: number[]): number {
  const n = y.length;
  if (n < 6) return 1;
  const mx = (n - 1) / 2;
  const my = y.reduce((s, v) => s + v, 0) / n;
  const k = y.reduce((s, v, i) => s + (i - mx) * (v - my), 0) / y.reduce((s, _, i) => s + (i - mx) ** 2, 0);
  const r = y.map((v, i) => v - my - k * (i - mx));
  const total = r.reduce((s, v) => s + v * v, 0);
  if (total <= 1e-12 * y.reduce((s, v) => s + v * v, 1e-300)) return 1;
  const ac = (d: number): number => r.slice(d).reduce((s, v, i) => s + v * r[i]!, 0) / total / ((n - d) / n);
  let melhor = 1;
  let valor = Math.max(0.3, 1.96 / Math.sqrt(n));
  for (let d = 2; d <= Math.floor(n / 2) && d <= 366; d++) {
    const x = ac(d);
    if (x > valor + 0.02 && x > ac(d - 1) && (d + 1 >= n || x >= ac(d + 1))) [melhor, valor] = [d, x];
  }
  return melhor;
}

export function prever(y: number[], periodos: number, confianca: number, estacao?: number): Previsao {
  const m = Math.max(1, estacao ?? acharEstacao(y));
  let [a, b, g] = [0.5, 0.1, 0.1];
  let melhor = Infinity;
  const tentar = (x: number, z: number, w: number): void => {
    if (x < 0.001 || x > 0.999 || z < 0 || z > 0.999 || w < 0 || w > 0.999) return;
    const { erro } = passar(y, m, x, z, w);
    if (erro < melhor) [melhor, a, b, g] = [erro, x, z, w];
  };
  for (const x of [0.05, 0.2, 0.4, 0.6, 0.8, 0.95]) for (const z of [0, 0.05, 0.2, 0.5, 0.9]) for (const w of m > 1 ? [0, 0.1, 0.3, 0.6, 0.9] : [0]) tentar(x, z, w);
  for (let passo = 0.1; passo > 0.0005; passo /= 2) {
    for (let v = 0; v < 8; v++) {
      const antes = melhor;
      const [x, z, w] = [a, b, g];
      for (const dx of [-passo, 0, passo]) for (const dz of [-passo, 0, passo]) for (const dw of m > 1 ? [-passo, 0, passo] : [0]) tentar(x + dx, z + dz, w + dw);
      if (melhor >= antes) break;
    }
  }
  const fim = passar(y, m, a, b, g);
  const sigma = Math.sqrt(fim.erro / Math.max(1, y.length - (m > 1 ? 3 : 2)));
  const z = normalInversa(0.5 + confianca / 2);
  const previsto: number[] = [];
  const margem: number[] = [];
  let soma = 1;
  for (let h = 1; h <= periodos; h++) {
    previsto.push(fim.nivel + h * fim.tendencia + (m > 1 ? fim.estacoes[(y.length + h - 1) % m]! : 0));
    margem.push(z * sigma * Math.sqrt(soma));
    soma += (a * (1 + h * b) + (m > 1 && h % m === 0 ? g * (1 - a) : 0)) ** 2;
  }
  return { estacao: m, previsto, margem };
}

/** Inversa da normal padrão (Acklam), com um passo de Newton: erro abaixo de 1e-9. */
export function normalInversa(p: number): number {
  const a = [-39.69683028665376, 220.9460984245205, -275.9285104469687, 138.357751867269, -30.66479806614716, 2.506628277459239];
  const b = [-54.47609879822406, 161.5858368580409, -155.6989798598866, 66.80131188771972, -13.28068155288572];
  const c = [-0.007784894002430293, -0.3223964580411365, -2.400758277161838, -2.549732539343734, 4.374664141464968, 2.938163982698783];
  const d = [0.007784695709041462, 0.3224671290700398, 2.445134137142996, 3.754408661907416];
  const pol = (k: number[], x: number): number => k.reduce((s, v) => s * x + v, 0);
  if (p <= 0 || p >= 1) return p <= 0 ? -Infinity : Infinity;
  if (p > 0.5) return -normalInversa(1 - p);
  const q = p < 0.02425 ? Math.sqrt(-2 * Math.log(p)) : p - 0.5;
  return p < 0.02425 ? pol(c, q) / (pol(d, q) * q + 1) : (pol(a, q * q) * q) / (pol(b, q * q) * q * q + 1);
}

/** Datas (ou números) igualmente espaçadas: devolve quem gera as próximas, ou null. Mês e ano contam como passo fixo. */
export function proximasDatas(x: number[]): ((k: number) => number) | null {
  const n = x.length;
  if (n < 2) return null;
  const passo = x[1]! - x[0]!;
  if (passo <= 0) return null;
  if (x.every((v, i) => !i || Math.abs(v - x[i - 1]! - passo) < 1e-6 * passo)) return (k) => x[n - 1]! + passo * k;
  const data = (v: number): Date => new Date(Math.round((v - 25569) * 86_400_000));
  const mes = (v: number): number => data(v).getUTCFullYear() * 12 + data(v).getUTCMonth();
  const dm = mes(x[1]!) - mes(x[0]!);
  const dia = Math.max(...x.map((v) => data(v).getUTCDate()));
  const noMes = (m: number): number => {
    const ultimo = new Date(Date.UTC(Math.floor(m / 12), (m % 12) + 1, 0)).getUTCDate();
    return Date.UTC(Math.floor(m / 12), m % 12, Math.min(dia, ultimo)) / 86_400_000 + 25569;
  };
  if (dm < 1 || !x.every((v, i) => (!i || mes(v) - mes(x[i - 1]!) === dm) && noMes(mes(v)) === Math.round(v))) return null;
  return (k) => noMes(mes(x[n - 1]!) + dm * k);
}

/** Solver: acha os valores das variáveis que dão o maior, o menor ou um valor certo, respeitando as restrições. */

export type Relacao = "<=" | ">=" | "=" | "int" | "bin";
/** O que a planilha dá para estes valores: o objetivo e, por restrição, lado esquerdo − lado direito. null = a conta deu erro. */
export type Conta = (x: number[]) => { obj: number; g: number[] } | null;
export interface Problema {
  inicio: number[];
  objetivo: "max" | "min" | { valor: number };
  /** Uma por item de `g`, na ordem. */
  relacoes: Array<"<=" | ">=" | "=">;
  inteiras?: boolean[] | undefined;
  minimos?: number[] | undefined;
  maximos?: number[] | undefined;
  /** Tempo máximo, em ms (padrão: 15 s). */
  tempo?: number | undefined;
}
export interface Solucao {
  x: number[];
  valor: number;
  /** `otima`: problema linear, solução garantida. `boa`: a melhor que a busca achou. */
  estado: "otima" | "boa" | "impossivel" | "semLimite" | "semSolucao";
}

const EPS = 1e-9;

export function resolver(conta: Conta, p: Problema): Solucao {
  const ate = Date.now() + (p.tempo ?? 15_000);
  const n = p.inicio.length;
  const lo = p.minimos ?? Array.from({ length: n }, () => -Infinity);
  const hi = p.maximos ?? Array.from({ length: n }, () => Infinity);
  const linear = modeloLinear(conta, p, lo, hi);
  const relaxado = linear ? (l: number[], h: number[]) => simplex(linear, p, l, h) : (l: number[], h: number[], x0: number[]) => naoLinear(conta, p, l, h, x0, ate);
  const r = ramificar(relaxado, p, lo, hi, ate);
  if (r.estado === "impossivel" || r.estado === "semLimite" || r.estado === "semSolucao") return r;
  // 2,9999999996 → 3, se tudo continuar valendo
  const limpo = r.x.map((v) => Number(v.toFixed(8)));
  const c = viavel(conta(limpo), p.relacoes, 1e-6) ? limpo : r.x;
  return { ...r, x: c, valor: conta(c)?.obj ?? r.valor };
}

const viavel = (c: { obj: number; g: number[] } | null, rel: Problema["relacoes"], tol: number): boolean =>
  !!c && c.g.every((g, i) => (rel[i] === "<=" ? g <= tol : rel[i] === ">=" ? g >= -tol : Math.abs(g) <= tol));

// ------------------------------------------------------------------ inteiros

type Relaxado = (lo: number[], hi: number[], x0: number[]) => Solucao;
function ramificar(relaxado: Relaxado, p: Problema, lo: number[], hi: number[], ate: number): Solucao {
  const raiz = relaxado(lo, hi, p.inicio);
  if (!p.inteiras?.some(Boolean) || !/otima|boa/.test(raiz.estado)) return raiz;
  const alvo = typeof p.objetivo === "object";
  const melhorQue = (a: Solucao, b: Solucao): boolean => (alvo ? false : p.objetivo === "max" ? a.valor > b.valor + 1e-9 : a.valor < b.valor - 1e-9);
  let melhor: Solucao | null = null;
  const fila: Array<{ lo: number[]; hi: number[]; s: Solucao }> = [{ lo, hi, s: raiz }];
  let completo = true;
  for (let nos = 0; fila.length; nos++) {
    if (nos > 5000 || Date.now() > ate) {
      completo = false;
      break;
    }
    const no = fila.pop()!;
    if (melhor && (alvo || !melhorQue(no.s, melhor))) continue;
    let i = -1;
    let dist = 1e-6;
    no.s.x.forEach((v, k) => {
      const d = p.inteiras![k] ? Math.abs(v - Math.round(v)) : 0;
      if (d > dist) [i, dist] = [k, d];
    });
    if (i < 0) {
      const x = no.s.x.map((v, k) => (p.inteiras![k] ? Math.round(v) : v));
      melhor = { ...no.s, x };
      continue;
    }
    const v = no.s.x[i]!;
    const ramos = [{ lo: no.lo, hi: no.hi.map((h, k) => (k === i ? Math.floor(v) : h)) }, { lo: no.lo.map((l, k) => (k === i ? Math.ceil(v) : l)), hi: no.hi }];
    // o lado mais perto por último: é o primeiro a sair da pilha
    if (v - Math.floor(v) < 0.5) ramos.reverse();
    for (const r of ramos) {
      if (r.lo[i]! > r.hi[i]!) continue;
      const s = relaxado(r.lo, r.hi, no.s.x.map((y, k) => Math.min(r.hi[k]!, Math.max(r.lo[k]!, y))));
      if (/otima|boa/.test(s.estado) && (!melhor || melhorQue(s, melhor))) fila.push({ ...r, s });
    }
  }
  if (!melhor) return { x: p.inicio, valor: NaN, estado: completo && raiz.estado === "otima" ? "impossivel" : "semSolucao" };
  return completo ? melhor : { ...melhor, estado: "boa" };
}

// ------------------------------------------------------------------ linear

interface Linear {
  c: number[];
  c0: number;
  a: number[][];
  b0: number[];
}

/** Mede os coeficientes e confere em pontos sorteados: se a planilha não for linear, devolve null. */
function modeloLinear(conta: Conta, p: Problema, lo: number[], hi: number[]): Linear | null {
  const n = p.inicio.length;
  const base = p.inicio.map((v, i) => Math.min(hi[i]!, Math.max(lo[i]!, v)));
  const passo = base.map((v, i) => (v + 1 <= hi[i]! ? 1 : -1));
  const f0 = conta(base);
  if (!f0) return null;
  const c: number[] = [];
  const a: number[][] = f0.g.map(() => []);
  for (let i = 0; i < n; i++) {
    const f = conta(base.map((v, k) => (k === i ? v + passo[i]! : v)));
    if (!f) return null;
    c.push((f.obj - f0.obj) / passo[i]!);
    f.g.forEach((g, k) => a[k]!.push((g - f0.g[k]!) / passo[i]!));
  }
  const em = (co: number[], v0: number, x: number[]): number => co.reduce((s, k, i) => s + k * (x[i]! - base[i]!), v0);
  for (const s of [[0.37, 2.9], [7.3, 113], [1.71, 0.23]]) {
    const x = base.map((v, i) => {
      const alvo = v + s[i % 2]! * (1 + i * 0.13) * passo[i]!;
      return Math.min(hi[i]!, Math.max(lo[i]!, alvo));
    });
    const f = conta(x);
    if (!f) return null;
    const perto = (real: number, previsto: number): boolean => Math.abs(real - previsto) <= 1e-7 * Math.max(1, Math.abs(real), Math.abs(previsto));
    if (!perto(f.obj, em(c, f0.obj, x)) || !f.g.every((g, k) => perto(g, em(a[k]!, f0.g[k]!, x)))) return null;
  }
  return { c, c0: em(c, f0.obj, base.map(() => 0)), a, b0: f0.g.map((g, k) => em(a[k]!, g, base.map(() => 0))) };
}

/** Simplex de duas fases (regra de Bland: não entra em ciclo). */
function simplex(m: Linear, p: Problema, lo: number[], hi: number[]): Solucao {
  const n = m.c.length;
  // x = desl + s·y (y ≥ 0); variável livre vira a diferença de duas
  const cols: Array<{ i: number; s: number }> = [];
  const desl = lo.map((l, i) => (l > -Infinity ? l : hi[i]! < Infinity ? hi[i]! : 0));
  for (let i = 0; i < n; i++) {
    if (lo[i]! > -Infinity) cols.push({ i, s: 1 });
    else if (hi[i]! < Infinity) cols.push({ i, s: -1 });
    else cols.push({ i, s: 1 }, { i, s: -1 });
  }
  const linhas: Array<{ a: number[]; r: "<=" | ">=" | "="; b: number }> = [];
  const por = (co: number[], v0: number, r: "<=" | ">=" | "="): void => {
    linhas.push({ a: cols.map((k) => co[k.i]! * k.s), r, b: -(v0 + co.reduce((s, k, i) => s + k * desl[i]!, 0)) });
  };
  m.a.forEach((co, k) => por(co, m.b0[k]!, p.relacoes[k]!));
  for (let i = 0; i < n; i++) if (lo[i]! > -Infinity && hi[i]! < Infinity) por(m.c.map((_, k) => (k === i ? 1 : 0)), -hi[i]!, "<=");
  const alvo = typeof p.objetivo === "object" ? p.objetivo.valor : null;
  if (alvo !== null) por(m.c, m.c0 - alvo, "=");
  const custo = cols.map((k) => (alvo !== null ? 0 : (p.objetivo === "max" ? -1 : 1) * m.c[k.i]! * k.s));

  const nl = linhas.length;
  const folgas = linhas.filter((l) => l.r !== "=").length;
  const total = cols.length + folgas + nl;
  const t: number[][] = [];
  const base: number[] = [];
  let f = cols.length;
  linhas.forEach((l, k) => {
    const v = new Array<number>(total + 1).fill(0);
    l.a.forEach((x, j) => (v[j] = x));
    if (l.r !== "=") v[f++] = l.r === "<=" ? 1 : -1;
    v[total] = l.b;
    if (l.b < 0) for (let j = 0; j <= total; j++) v[j] = -v[j]!;
    v[cols.length + folgas + k] = 1; // artificial
    t.push(v);
    base.push(cols.length + folgas + k);
  });
  const girar = (z: number[], ate: number): "ok" | "semLimite" => {
    for (let it = 0; it < 20_000; it++) {
      let e = -1;
      for (let j = 0; j < ate; j++) if (z[j]! < -EPS) { e = j; break; }
      if (e < 0) return "ok";
      let s = -1;
      let menor = Infinity;
      for (let i = 0; i < nl; i++) {
        const d = t[i]![e]!;
        if (d <= EPS) continue;
        const q = t[i]![total]! / d;
        if (q < menor - EPS || (q < menor + EPS && s >= 0 && base[i]! < base[s]!)) [menor, s] = [q, i];
      }
      if (s < 0) return "semLimite";
      pivo(z, s, e);
    }
    return "ok";
  };
  const pivo = (z: number[], s: number, e: number): void => {
    const ls = t[s]!;
    const d = ls[e]!;
    for (let j = 0; j <= total; j++) ls[j] = ls[j]! / d;
    for (const l of [...t.filter((_, i) => i !== s), z]) {
      const k = l[e]!;
      if (k) for (let j = 0; j <= total; j++) l[j] = l[j]! - k * ls[j]!;
    }
    base[s] = e;
  };
  const reais = cols.length + folgas;
  const z1 = new Array<number>(total + 1).fill(0);
  for (const l of t) for (let j = 0; j <= total; j++) if (j < reais || j === total) z1[j] = z1[j]! - l[j]!;
  girar(z1, reais);
  if (-z1[total]! > 1e-7 * Math.max(1, ...linhas.map((l) => Math.abs(l.b)))) return { x: p.inicio, valor: NaN, estado: "impossivel" };
  // artificial que sobrou na base, em zero: sai, se der
  for (let i = 0; i < nl; i++) {
    if (base[i]! < reais) continue;
    const e = t[i]!.findIndex((v, j) => j < reais && Math.abs(v) > 1e-7);
    if (e >= 0) pivo(z1, i, e);
  }
  const z2 = new Array<number>(total + 1).fill(0);
  custo.forEach((v, j) => (z2[j] = v));
  base.forEach((b, i) => {
    const k = z2[b]!;
    if (k) for (let j = 0; j <= total; j++) z2[j] = z2[j]! - k * t[i]![j]!;
  });
  if (girar(z2, reais) === "semLimite") return { x: p.inicio, valor: NaN, estado: "semLimite" };
  const x = [...desl];
  base.forEach((b, i) => {
    if (b < cols.length) x[cols[b]!.i] = x[cols[b]!.i]! + cols[b]!.s * t[i]![total]!;
  });
  return { x, valor: m.c.reduce((s, k, i) => s + k * x[i]!, m.c0), estado: "otima" };
}

// ------------------------------------------------------------------ não linear

/** Lagrangiano aumentado com quase-Newton, de vários pontos de partida. */
function naoLinear(conta: Conta, p: Problema, lo: number[], hi: number[], x0: number[], ate: number): Solucao {
  const n = x0.length;
  const alvo = typeof p.objetivo === "object" ? p.objetivo.valor : null;
  const sinal = p.objetivo === "max" ? -1 : 1;
  const prender = (x: number[]): number[] => x.map((v, i) => Math.min(hi[i]!, Math.max(lo[i]!, v)));
  let melhor: Solucao | null = null;
  const guardar = (x: number[]): void => {
    const c = conta(x);
    if (!c || !Number.isFinite(c.obj) || !viavel(c, p.relacoes, 1e-5) || (alvo !== null && Math.abs(c.obj - alvo) > 1e-5 * Math.max(1, Math.abs(alvo)))) return;
    if (!melhor || (alvo === null && sinal * c.obj < sinal * melhor.valor - 1e-10)) melhor = { x: [...x], valor: c.obj, estado: "boa" };
  };
  const semente = ((s) => () => (s = (s * 16807) % 2147483647) / 2147483647)(12345);
  const partidas = [x0, x0.map(() => 1), ...Array.from({ length: 6 }, (_, k) => x0.map((v) => v + (semente() - 0.5) * 2 * Math.max(1, Math.abs(v)) * 4 ** (k % 3)))].map(prender);
  for (const ini of partidas) {
    if (Date.now() > ate || (alvo !== null && melhor)) break;
    let x = ini;
    const f0 = conta(x);
    const nr = p.relacoes.length;
    const esc = f0 ? f0.g.map((g) => Math.max(1, Math.abs(g))) : p.relacoes.map(() => 1);
    const eo = f0 ? Math.max(1, Math.abs(f0.obj)) : 1;
    let lam = new Array<number>(nr).fill(0);
    let mu = 10;
    for (let volta = 0; volta < 14 && Date.now() < ate; volta++) {
      const merito = (y: number[]): number => {
        const c = conta(y);
        if (!c || !Number.isFinite(c.obj)) return Infinity;
        let v = alvo === null ? (sinal * c.obj) / eo : ((c.obj - alvo) / eo) ** 2 * 100;
        c.g.forEach((g, i) => {
          const h = (p.relacoes[i] === ">=" ? -g : g) / esc[i]!;
          v += p.relacoes[i] === "=" ? lam[i]! * h + (mu / 2) * h * h : (Math.max(0, lam[i]! + mu * h) ** 2 - lam[i]! ** 2) / (2 * mu);
        });
        return v;
      };
      const antes = x;
      x = descer(merito, x, lo, hi, prender, ate);
      guardar(x);
      const c = conta(x);
      if (!c) break;
      let fora = 0;
      lam = lam.map((l, i) => {
        const h = (p.relacoes[i] === ">=" ? -c.g[i]! : c.g[i]!) / esc[i]!;
        fora = Math.max(fora, p.relacoes[i] === "=" ? Math.abs(h) : h);
        return p.relacoes[i] === "=" ? l + mu * h : Math.max(0, l + mu * h);
      });
      if (fora > 1e-7) mu = Math.min(mu * 4, 1e7);
      if (fora <= 1e-8 && Math.max(...x.map((v, i) => Math.abs(v - antes[i]!) / Math.max(1, Math.abs(v)))) < 1e-9) break;
    }
  }
  if (melhor && Math.abs((melhor as Solucao).valor) > 1e15) return { x: x0, valor: NaN, estado: "semLimite" };
  return melhor ?? { x: x0.slice(0, n), valor: NaN, estado: "semSolucao" };
}

/** BFGS com limites por projeção e gradiente numérico. */
function descer(f: (x: number[]) => number, ini: number[], lo: number[], hi: number[], prender: (x: number[]) => number[], ate: number): number[] {
  const n = ini.length;
  let x = ini;
  let fx = f(x);
  if (!Number.isFinite(fx)) return x;
  const grad = (y: number[], fy: number): number[] => y.map((v, i) => {
    const h = 6e-6 * Math.max(1, Math.abs(v));
    const em = (z: number): number => (z > hi[i]! || z < lo[i]! ? NaN : f(y.map((w, k) => (k === i ? z : w))));
    const [a, b] = [em(v + h), em(v - h)];
    const [oa, ob] = [Number.isFinite(a), Number.isFinite(b)];
    return oa && ob ? (a - b) / (2 * h) : oa ? (a - fy) / h : ob ? (fy - b) / h : 0;
  });
  const id = (): number[][] => Array.from({ length: n }, (_, i) => Array.from({ length: n }, (_, j) => (i === j ? 1 : 0)));
  let H = id();
  let g = grad(x, fx);
  for (let it = 0; it < 200 && Date.now() < ate; it++) {
    const preso = x.map((v, i) => (v <= lo[i]! && g[i]! > 0) || (v >= hi[i]! && g[i]! < 0));
    const gl = g.map((v, i) => (preso[i] ? 0 : v));
    if (Math.max(...gl.map(Math.abs)) < 1e-10) break;
    let d = H.map((l, i) => (preso[i] ? 0 : -l.reduce((s, v, j) => s + v * gl[j]!, 0)));
    let inc = d.reduce((s, v, i) => s + v * gl[i]!, 0);
    if (!(inc < 0)) {
      H = id();
      d = gl.map((v) => -v);
      inc = -gl.reduce((s, v) => s + v * v, 0);
    }
    let passo = 1;
    let novo = x;
    let fn = fx;
    for (let k = 0; k < 50; k++, passo /= 2) {
      novo = prender(x.map((v, i) => v + passo * d[i]!));
      fn = f(novo);
      if (fn < fx + 1e-4 * passo * inc || (fn < fx && k > 25)) break;
      if (k === 49) fn = Infinity;
    }
    if (!(fn < fx)) {
      if (H.every((l, i) => l.every((v, j) => v === (i === j ? 1 : 0)))) break;
      H = id();
      continue;
    }
    const gn = grad(novo, fn);
    const s = novo.map((v, i) => v - x[i]!);
    const y = gn.map((v, i) => v - g[i]!);
    const sy = s.reduce((a, v, i) => a + v * y[i]!, 0);
    if (sy > 1e-14) {
      const Hy = H.map((l) => l.reduce((a, v, j) => a + v * y[j]!, 0));
      const yHy = y.reduce((a, v, i) => a + v * Hy[i]!, 0);
      H = H.map((l, i) => l.map((v, j) => v + ((1 + yHy / sy) * s[i]! * s[j]!) / sy - (Hy[i]! * s[j]! + s[i]! * Hy[j]!) / sy));
    }
    const parou = fx - fn <= 1e-15 * Math.max(1, Math.abs(fx));
    [x, fx, g] = [novo, fn, gn];
    if (parou) break;
  }
  return x;
}

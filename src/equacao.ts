import { decodificar } from "./xml";

/**
 * Equações (Inserir → Equação). Quem escreve usa a notação do LaTeX (`\frac{a}{b}`, `x^2`), que o editor de equações do
 * Office também aceita; no arquivo vai o OMML, o formato do Office. Aqui: ler e escrever os dois e desenhar.
 */

export type No =
  | { t: "texto"; s: string; reto?: boolean }
  | { t: "linha"; x: No[] }
  | { t: "fracao"; n: No; d: No }
  | { t: "indice"; base: No; sub?: No | undefined; sup?: No | undefined }
  | { t: "raiz"; x: No; grau?: No | undefined }
  /** Somatório, integral, produto… `lados`: limites ao lado (integral), não em cima e embaixo. */
  | { t: "grande"; op: string; sub?: No | undefined; sup?: No | undefined; lados?: boolean }
  | { t: "delimitador"; abre: string; fecha: string; x: No }
  | { t: "acento"; c: string; x: No }
  | { t: "matriz"; x: No[][] };

const LETRAS: Record<string, string> = {
  alpha: "α", beta: "β", gamma: "γ", delta: "δ", epsilon: "ε", zeta: "ζ", eta: "η", theta: "θ", iota: "ι", kappa: "κ", lambda: "λ", mu: "μ", nu: "ν", xi: "ξ", pi: "π", rho: "ρ", sigma: "σ", tau: "τ", upsilon: "υ", phi: "φ", chi: "χ", psi: "ψ", omega: "ω",
  Gamma: "Γ", Delta: "Δ", Theta: "Θ", Lambda: "Λ", Xi: "Ξ", Pi: "Π", Sigma: "Σ", Phi: "Φ", Psi: "Ψ", Omega: "Ω",
};
const SINAIS: Record<string, string> = {
  times: "×", div: "÷", cdot: "·", pm: "±", mp: "∓", leq: "≤", le: "≤", geq: "≥", ge: "≥", neq: "≠", ne: "≠", approx: "≈", equiv: "≡", sim: "∼", propto: "∝", infty: "∞", partial: "∂", nabla: "∇",
  to: "→", rightarrow: "→", leftarrow: "←", Rightarrow: "⇒", Leftrightarrow: "⇔", in: "∈", notin: "∉", subset: "⊂", subseteq: "⊆", cup: "∪", cap: "∩", emptyset: "∅", forall: "∀", exists: "∃", neg: "¬", wedge: "∧", vee: "∨",
  ldots: "…", cdots: "⋯", degree: "°", angle: "∠", perp: "⊥", therefore: "∴", quad: "\u2003", ast: "∗", circ: "∘", hbar: "ℏ", ell: "ℓ",
};
const GRANDES: Record<string, [string, boolean]> = { sum: ["∑", false], prod: ["∏", false], int: ["∫", true], iint: ["∬", true], iiint: ["∭", true], oint: ["∮", true], bigcup: ["⋃", false], bigcap: ["⋂", false], lim: ["lim", false], max: ["max", false], min: ["min", false] };
const FUNCOES = ["sin", "cos", "tan", "sen", "tg", "cot", "sec", "csc", "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh", "log", "ln", "exp", "det"];
const ACENTOS: Record<string, string> = { hat: "\u0302", bar: "\u0305", overline: "\u0305", vec: "\u20d7", dot: "\u0307", ddot: "\u0308", tilde: "\u0303" };
const MATRIZES: Record<string, [string, string]> = { matrix: ["", ""], pmatrix: ["(", ")"], bmatrix: ["[", "]"], vmatrix: ["|", "|"], cases: ["{", ""] };

const linha = (x: No[]): No => (x.length === 1 ? x[0]! : { t: "linha", x });
const vazio = (n: No | undefined): boolean => !n || (n.t === "linha" && !n.x.length) || (n.t === "texto" && !n.s);

// ------------------------------------------------------------------ LaTeX → árvore

export function lerLatex(fonte: string): No {
  const s = fonte.replace(/^\s*\$+|\$+\s*$/g, "");
  let i = 0;
  const falha = (m: string): never => {
    throw new Error(m);
  };
  const espacos = (): void => {
    while (/\s/.test(s[i] ?? "")) i++;
  };
  const comando = (): string => {
    const m = /^\\([A-Za-z]+|.)/.exec(s.slice(i));
    if (!m) return "";
    i += m[0].length;
    return m[1]!;
  };
  const abreChave = (): void => {
    espacos();
    if (s[i] !== "{") falha("Falta uma chave { na equação.");
    i++;
  };
  /** Um argumento: {…} ou um termo só. */
  const argumento = (): No => {
    espacos();
    if (s[i] === "{") {
      i++;
      const r = sequencia(() => s[i] === "}");
      if (s[i] !== "}") falha("Falta fechar uma chave } na equação.");
      i++;
      return linha(r);
    }
    return termo() ?? falha("Falta uma parte da equação.");
  };
  const textoCru = (): string => {
    abreChave();
    const fim = s.indexOf("}", i);
    if (fim < 0) falha("Falta fechar uma chave } na equação.");
    const r = s.slice(i, fim);
    i = fim + 1;
    return r;
  };
  const delimitador = (): string => {
    espacos();
    if (s[i] === "\\") {
      const c = comando();
      return { "{": "{", "}": "}", "|": "‖", langle: "⟨", rangle: "⟩", lfloor: "⌊", rfloor: "⌋", lceil: "⌈", rceil: "⌉" }[c] ?? c;
    }
    const c = s[i++] ?? "";
    return c === "." ? "" : c;
  };
  const termo = (): No | null => {
    espacos();
    const c = s[i];
    if (c === undefined) return null;
    if (c === "{") return argumento();
    if (c === "^" || c === "_") return { t: "linha", x: [] }; // índice sem base: fica vazia
    if (c !== "\\") {
      if (c === "}") return falha("Há uma chave } a mais na equação.");
      if (c === "&") return falha("O & só vale dentro de uma matriz.");
      i++;
      if (/\d/.test(c)) {
        let n = c;
        while (/\d/.test(s[i] ?? "") || (/[.,]/.test(s[i] ?? "") && /\d/.test(s[i + 1] ?? ""))) n += s[i++];
        return { t: "texto", s: n, reto: true };
      }
      if (c === "(" || c === "[") {
        // parênteses que crescem com o que está dentro (como no editor do Office); sem par, valem como letra
        const [volta, fecha] = [i, c === "(" ? ")" : "]"];
        try {
          const r = sequencia(() => s[i] === fecha || s[i] === (c === "(" ? "]" : ")"));
          if (s[i] === ")" || s[i] === "]") {
            const f = s[i++]!;
            return { t: "delimitador", abre: c, fecha: f, x: linha(r) };
          }
        } catch { /* sem par */ }
        i = volta;
      }
      return { t: "texto", s: { "*": "∗", "-": "−", "'": "′" }[c] ?? c, ...(/\p{L}/u.test(c) ? {} : { reto: true }) };
    }
    const nome = comando();
    if (LETRAS[nome]) return { t: "texto", s: LETRAS[nome]! };
    if (SINAIS[nome]) return { t: "texto", s: SINAIS[nome]!, reto: true };
    if (FUNCOES.includes(nome)) return { t: "texto", s: nome, reto: true };
    if (GRANDES[nome]) return { t: "grande", op: GRANDES[nome]![0], ...(GRANDES[nome]![1] ? { lados: true } : {}) };
    if (ACENTOS[nome]) return { t: "acento", c: ACENTOS[nome]!, x: argumento() };
    if (nome === "frac" || nome === "dfrac" || nome === "tfrac") return { t: "fracao", n: argumento(), d: argumento() };
    if (nome === "sqrt") {
      espacos();
      let grau: No | undefined;
      if (s[i] === "[") {
        i++;
        grau = linha(sequencia(() => s[i] === "]"));
        i++;
      }
      return { t: "raiz", x: argumento(), ...(grau ? { grau } : {}) };
    }
    if (nome === "text" || nome === "mathrm") return { t: "texto", s: textoCru(), reto: true };
    if (nome === "left") {
      const abre = delimitador();
      const x = linha(sequencia(() => s.startsWith("\\right", i) && !/[a-z]/i.test(s[i + 6] ?? "")));
      if (!s.startsWith("\\right", i)) falha("Falta o \\right do \\left.");
      i += 6;
      return { t: "delimitador", abre, fecha: delimitador(), x };
    }
    if (nome === "begin") {
      const tipo = textoCru();
      const par = MATRIZES[tipo] ?? falha("Este tipo de matriz não é conhecido.");
      const filas: No[][] = [[]];
      for (;;) {
        filas.at(-1)!.push(linha(sequencia(() => s[i] === "&" || s.startsWith("\\\\", i) || s.startsWith("\\end", i))));
        if (s[i] === "&") i++;
        else if (s.startsWith("\\\\", i)) {
          i += 2;
          filas.push([]);
        } else break;
      }
      if (!s.startsWith("\\end", i)) falha("Falta o \\end da matriz.");
      i += 4;
      textoCru();
      if (filas.length > 1 && filas.at(-1)!.every(vazio)) filas.pop();
      const m: No = { t: "matriz", x: filas };
      return par[0] || par[1] ? { t: "delimitador", abre: par[0], fecha: par[1], x: m } : m;
    }
    if (nome === "," || nome === ";" || nome === " " || nome === ":") return { t: "texto", s: "\u2009", reto: true };
    if (nome === "!") return { t: "linha", x: [] };
    if (nome.length === 1 && !/[A-Za-z]/.test(nome)) return { t: "texto", s: nome, reto: true };
    return falha(`Comando desconhecido na equação: \\${nome}`);
  };
  const sequencia = (fim: () => boolean): No[] => {
    const r: No[] = [];
    for (;;) {
      espacos();
      if (i >= s.length || fim()) return r;
      let n = termo();
      if (!n) return r;
      let sub: No | undefined;
      let sup: No | undefined;
      for (espacos(); s[i] === "^" || s[i] === "_"; espacos()) {
        const alto = s[i++] === "^";
        const a = argumento();
        if (alto ? sup : sub) falha("Dois índices no mesmo lugar: use chaves para separar.");
        if (alto) sup = a;
        else sub = a;
      }
      if (sub || sup) n = n.t === "grande" ? { ...n, ...(sub ? { sub } : {}), ...(sup ? { sup } : {}) } : { t: "indice", base: n, ...(sub ? { sub } : {}), ...(sup ? { sup } : {}) };
      const u = r.at(-1);
      // letras seguidas do mesmo jeito viram um trecho só
      if (n.t === "texto" && u?.t === "texto" && !!u.reto === !!n.reto && !s.slice(i).match(/^\s*[\^_]/)) u.s += n.s;
      else if (!(n.t === "linha" && !n.x.length)) r.push(n.t === "texto" ? { ...n } : n);
    }
  };
  const r = sequencia(() => false);
  if (!r.length) falha("Escreva a equação.");
  return linha(r);
}

// ------------------------------------------------------------------ árvore → LaTeX

const inverso = (o: Record<string, string>): Map<string, string> => new Map(Object.entries(o).reverse().map(([k, x]) => [x, k]));
const NOMES = new Map([...inverso(SINAIS), ...inverso(LETRAS)]);
const DELIM: Record<string, string> = { "": ".", "{": "\\{", "}": "\\}", "‖": "\\|", "⟨": "\\langle", "⟩": "\\rangle", "⌊": "\\lfloor", "⌋": "\\rfloor", "⌈": "\\lceil", "⌉": "\\rceil" };

export function paraLatex(n: No | undefined): string {
  if (!n) return "";
  const g = (x: No | undefined): string => `{${paraLatex(x)}}`;
  const idx = (x: { sub?: No | undefined; sup?: No | undefined }): string => (x.sub ? `_${g(x.sub)}` : "") + (x.sup ? `^${g(x.sup)}` : "");
  switch (n.t) {
    case "texto": {
      if (FUNCOES.includes(n.s)) return `\\${n.s} `;
      const cru = [...n.s].map((c) => ({ "−": "-", "′": "'", "\u2009": "\\, " })[c] ?? (NOMES.has(c) ? `\\${NOMES.get(c)} ` : /[{}%$&#_\\]/.test(c) ? `\\${c}` : c)).join("");
      return n.reto && /\p{L}{1}/u.test(n.s.replace(/[α-ωΑ-Ω]/g, "")) && ![...n.s].some((c) => NOMES.has(c)) ? `\\text{${n.s}}` : cru;
    }
    case "linha": return n.x.map(paraLatex).join("");
    case "fracao": return `\\frac${g(n.n)}${g(n.d)}`;
    case "indice": return `${n.base.t === "texto" && [...n.base.s].length === 1 ? paraLatex(n.base).trim() : g(n.base)}${idx(n)}`;
    case "raiz": return `\\sqrt${vazio(n.grau) ? "" : `[${paraLatex(n.grau)}]`}${g(n.x)}`;
    case "grande": return `\\${Object.entries(GRANDES).find(([, [op]]) => op === n.op)?.[0] ?? "sum"}${idx(n)} `;
    case "delimitador": return `\\left${DELIM[n.abre] ?? n.abre} ${paraLatex(n.x)}\\right${DELIM[n.fecha] ?? n.fecha} `;
    case "acento": return `\\${Object.entries(ACENTOS).find(([, c]) => c === n.c)?.[0] ?? "hat"}${g(n.x)}`;
    case "matriz": return `\\begin{matrix}${n.x.map((f) => f.map(paraLatex).join(" & ")).join(" \\\\ ")}\\end{matrix}`;
  }
}

/** O texto corrido, para o leitor de tela e para quem abre num programa que não mostra equações. */
export function paraTexto(n: No | undefined): string {
  if (!n) return "";
  const p = (x: No | undefined): string => {
    const s = paraTexto(x);
    return [...s].length > 1 ? `(${s})` : s;
  };
  switch (n.t) {
    case "texto": return n.s;
    case "linha": return n.x.map(paraTexto).join("");
    case "fracao": return `${p(n.n)}/${p(n.d)}`;
    case "indice": return `${paraTexto(n.base)}${n.sub ? `_${p(n.sub)}` : ""}${n.sup ? `^${p(n.sup)}` : ""}`;
    case "raiz": return `${vazio(n.grau) ? "" : p(n.grau)}√${p(n.x)}`;
    case "grande": return `${n.op}${n.sub ? `_${p(n.sub)}` : ""}${n.sup ? `^${p(n.sup)}` : ""} `;
    case "delimitador": return `${n.abre}${paraTexto(n.x)}${n.fecha}`;
    case "acento": return paraTexto(n.x) + n.c;
    case "matriz": return `[${n.x.map((f) => f.map(paraTexto).join(", ")).join("; ")}]`;
  }
}

// ------------------------------------------------------------------ OMML

const X = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

/** `<a14:m>` com a equação, com os namespaces de que ela precisa. */
export function escreverOmml(no: No, tamanho: number, cor: string): string {
  const letra = (reto: boolean): string => `<a:rPr lang="pt-BR" sz="${Math.round(tamanho * 100)}"${reto ? ' i="0"' : ' i="1"'}><a:solidFill><a:srgbClr val="${cor.replace("#", "").toUpperCase()}"/></a:solidFill><a:latin typeface="Cambria Math" panose="02040503050406030204" pitchFamily="18" charset="0"/></a:rPr>`;
  const controle = `<m:ctrlPr>${letra(false)}</m:ctrlPr>`;
  const e = (nome: string, x: No | undefined): string => (vazio(x) ? `<m:${nome}/>` : `<m:${nome}>${w(x!)}</m:${nome}>`);
  const run = (s: string, reto: boolean): string => `<m:r><m:rPr>${reto ? '<m:sty m:val="p"/>' : ""}</m:rPr>${letra(reto)}<m:t>${X(s)}</m:t></m:r>`.replace("<m:rPr></m:rPr>", "");
  const w = (n: No): string => {
    switch (n.t) {
      case "texto": return run(n.s, !!n.reto);
      case "linha": {
        // o que vem depois do somatório é o corpo dele
        const i = n.x.findIndex((x) => x.t === "grande" && [...x.op].length === 1);
        const antes = (i < 0 ? n.x : n.x.slice(0, i)).map(w).join("");
        return i < 0 ? antes : antes + grande(n.x[i] as Extract<No, { t: "grande" }>, n.x.slice(i + 1));
      }
      case "fracao": return `<m:f><m:fPr>${controle}</m:fPr>${e("num", n.n)}${e("den", n.d)}</m:f>`;
      case "indice": {
        const nome = n.sub && n.sup ? "sSubSup" : n.sub ? "sSub" : "sSup";
        return `<m:${nome}><m:${nome}Pr>${controle}</m:${nome}Pr>${e("e", n.base)}${n.sub ? e("sub", n.sub) : ""}${n.sup ? e("sup", n.sup) : ""}</m:${nome}>`;
      }
      case "raiz": return `<m:rad><m:radPr>${vazio(n.grau) ? '<m:degHide m:val="1"/>' : ""}${controle}</m:radPr>${e("deg", n.grau)}${e("e", n.x)}</m:rad>`;
      case "grande": return grande(n, []);
      case "delimitador": return `<m:d><m:dPr><m:begChr m:val="${X(n.abre)}"/><m:endChr m:val="${X(n.fecha)}"/>${controle}</m:dPr>${e("e", n.x)}</m:d>`;
      case "acento": return n.c === "\u0305" ? `<m:bar><m:barPr><m:pos m:val="top"/>${controle}</m:barPr>${e("e", n.x)}</m:bar>` : `<m:acc><m:accPr><m:chr m:val="${n.c}"/>${controle}</m:accPr>${e("e", n.x)}</m:acc>`;
      case "matriz": {
        const colunas = Math.max(...n.x.map((f) => f.length));
        return `<m:m><m:mPr><m:mcs><m:mc><m:mcPr><m:count m:val="${colunas}"/><m:mcJc m:val="center"/></m:mcPr></m:mc></m:mcs>${controle}</m:mPr>${n.x.map((f) => `<m:mr>${Array.from({ length: colunas }, (_, i) => e("e", f[i])).join("")}</m:mr>`).join("")}</m:m>`;
      }
    }
  };
  const grande = (n: Extract<No, { t: "grande" }>, corpo: No[]): string => {
    if ([...n.op].length > 1) {
      // lim, max, min: um nome com o limite embaixo
      const nome = run(n.op, true);
      return n.sub ? `<m:limLow><m:limLowPr>${controle}</m:limLowPr><m:e>${nome}</m:e>${e("lim", n.sub)}</m:limLow>` : nome;
    }
    return `<m:nary><m:naryPr><m:chr m:val="${n.op}"/><m:limLoc m:val="${n.lados ? "subSup" : "undOvr"}"/>${n.sub ? "" : '<m:subHide m:val="1"/>'}${n.sup ? "" : '<m:supHide m:val="1"/>'}${controle}</m:naryPr>${e("sub", n.sub)}${e("sup", n.sup)}${e("e", { t: "linha", x: corpo })}</m:nary>`;
  };
  return `<a14:m xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:oMathParaPr><m:jc m:val="centerGroup"/></m:oMathParaPr><m:oMath>${w(no)}</m:oMath></m:oMathPara></a14:m>`;
}

interface Tag {
  nome: string;
  attrs: string;
  filhos: Tag[];
  texto: string;
}
function arvore(xml: string): Tag {
  const raiz: Tag = { nome: "", attrs: "", filhos: [], texto: "" };
  const pilha = [raiz];
  let ultimo = 0;
  for (const m of xml.matchAll(/<(\/?)(?:\w+:)?(\w+)((?:\s[^>]*?)?)(\/?)>/g)) {
    pilha.at(-1)!.texto += xml.slice(ultimo, m.index);
    ultimo = m.index + m[0].length;
    if (m[1]) {
      if (pilha.length > 1) pilha.pop();
    } else {
      const t: Tag = { nome: m[2]!, attrs: m[3] ?? "", filhos: [], texto: "" };
      pilha.at(-1)!.filhos.push(t);
      if (!m[4]) pilha.push(t);
    }
  }
  return raiz;
}

export const temEquacao = (xml: string): boolean => /<(?:\w+:)?oMath[\s>]/.test(xml);

/** Lê a primeira equação de um trecho de XML. O que não tem tradução aparece pelo conteúdo de dentro. */
export function lerOmml(xml: string): { no: No; tamanho: number; cor: string | null } | null {
  const m = /<((?:\w+:)?oMath)(?:\s[^>]*)?>([\s\S]*?)<\/\1>/.exec(xml);
  if (!m) return null;
  const filho = (t: Tag | undefined, nome: string): Tag | undefined => t?.filhos.find((x) => x.nome === nome);
  const val = (t: Tag | undefined): string | undefined => {
    const r = /(?:^|\s)(?:\w+:)?val="([^"]*)"/.exec(t?.attrs ?? "")?.[1];
    return r === undefined ? undefined : decodificar(r);
  };
  const ligado = (t: Tag | undefined): boolean => !!t && !["0", "off", "false"].includes(val(t) ?? "1");
  const dentro = (t: Tag | undefined): No => linha((t?.filhos ?? []).flatMap(um));
  const talvez = (t: Tag | undefined): No | undefined => {
    const n = dentro(t);
    return vazio(n) ? undefined : n;
  };
  const um = (t: Tag): No[] => {
    const e = (nome: string): No => dentro(filho(t, nome));
    const pr = filho(t, `${t.nome}Pr`);
    switch (t.nome) {
      case "r": {
        const s = decodificar(t.filhos.filter((x) => x.nome === "t").map((x) => x.texto).join(""));
        const props = t.filhos.filter((x) => x.nome === "rPr");
        const reto = props.some((x) => ["p", "b"].includes(val(filho(x, "sty")) ?? "") || !!filho(x, "nor")) || !/\p{L}/u.test(s);
        return s ? [{ t: "texto", s, ...(reto ? { reto: true } : {}) }] : [];
      }
      case "f": return val(filho(pr, "type")) === "noBar" ? [{ t: "matriz", x: [[e("num")], [e("den")]] }] : [{ t: "fracao", n: e("num"), d: e("den") }];
      case "sSup": return [{ t: "indice", base: e("e"), sup: e("sup") }];
      case "sSub": return [{ t: "indice", base: e("e"), sub: e("sub") }];
      case "sSubSup": return [{ t: "indice", base: e("e"), sub: e("sub"), sup: e("sup") }];
      case "sPre": return [{ t: "indice", base: { t: "linha", x: [] }, sub: e("sub"), sup: e("sup") }, e("e")];
      case "rad": {
        const grau = ligado(filho(pr, "degHide")) ? undefined : talvez(filho(t, "deg"));
        return [{ t: "raiz", x: e("e"), ...(grau ? { grau } : {}) }];
      }
      case "nary": {
        const sub = ligado(filho(pr, "subHide")) ? undefined : talvez(filho(t, "sub"));
        const sup = ligado(filho(pr, "supHide")) ? undefined : talvez(filho(t, "sup"));
        const op = val(filho(pr, "chr")) ?? "∫";
        const lados = (val(filho(pr, "limLoc")) ?? (/[∫-∳]/.test(op) ? "subSup" : "undOvr")) === "subSup";
        const corpo = e("e");
        return [{ t: "grande", op, ...(sub ? { sub } : {}), ...(sup ? { sup } : {}), ...(lados ? { lados } : {}) }, ...(corpo.t === "linha" ? corpo.x : [corpo])];
      }
      case "d": {
        const sep = val(filho(pr, "sepChr")) ?? "|";
        const partes = t.filhos.filter((x) => x.nome === "e").flatMap((x, i): No[] => [...(i ? [{ t: "texto", s: sep, reto: true } as No] : []), dentro(x)]);
        return [{ t: "delimitador", abre: val(filho(pr, "begChr")) ?? "(", fecha: val(filho(pr, "endChr")) ?? ")", x: linha(partes) }];
      }
      case "acc": return [{ t: "acento", c: val(filho(pr, "chr")) ?? "\u0302", x: e("e") }];
      case "bar": return [{ t: "acento", c: "\u0305", x: e("e") }];
      case "m": return [{ t: "matriz", x: t.filhos.filter((x) => x.nome === "mr").map((f) => f.filhos.filter((x) => x.nome === "e").map(dentro)) }];
      case "eqArr": return [{ t: "matriz", x: t.filhos.filter((x) => x.nome === "e").map((x) => [dentro(x)]) }];
      case "limLow": case "limUpp": {
        const base = e("e");
        const lim = e("lim");
        return base.t === "texto" ? [{ t: "grande", op: base.s, ...(t.nome === "limLow" ? { sub: lim } : { sup: lim }) }] : [{ t: "indice", base, ...(t.nome === "limLow" ? { sub: lim } : { sup: lim }) }];
      }
      case "func": return [e("fName"), e("e")];
      default: return /Pr$/.test(t.nome) ? [] : t.filhos.flatMap(um);
    }
  };
  const no = linha(arvore(m[2]!).filhos.flatMap(um));
  return { no, tamanho: Number(/<a:rPr\s[^>]*?\bsz="(\d+)"/.exec(m[2]!)?.[1] ?? 1100) / 100, cor: /<a:rPr[\s>](?:(?!<\/a:rPr>)[\s\S])*?<a:srgbClr val="([0-9A-Fa-f]{6})"/.exec(m[2]!)?.[1]?.replace(/^/, "#") ?? null };
}

// ------------------------------------------------------------------ desenho

export interface CaixaDeEquacao {
  w: number;
  /** Acima e abaixo da linha de base. */
  sobe: number;
  desce: number;
  pintar(x: number, y: number): void;
}

const FONTE = '"Cambria Math", "STIX Two Math", "Latin Modern Math", Cambria, "Times New Roman", serif';

/** Mede a equação em `px` de letra; `pintar` desenha com o canto esquerdo da linha de base em (x, y). */
export function montarEquacao(ctx: CanvasRenderingContext2D, no: No, px: number): CaixaDeEquacao {
  const fonte = (t: number, reto: boolean): string => `${reto ? "" : "italic "}${t}px ${FONTE}`;
  const nada: CaixaDeEquacao = { w: 0, sobe: 0, desce: 0, pintar: () => undefined };
  const texto = (s: string, t: number, reto: boolean): CaixaDeEquacao => {
    ctx.font = fonte(t, reto);
    // operadores respiram dos dois lados
    const ar = reto && /^[=+−×÷±∓·≤≥≠≈≡∼∝→←⇒⇔∈∉⊂⊆∪∩∧∨<>]$/.test(s) ? t * 0.22 : 0;
    const w = ctx.measureText(s).width + 2 * ar;
    return { w, sobe: t * 0.72, desce: t * 0.22, pintar: (x, y) => {
      ctx.font = fonte(t, reto);
      ctx.textAlign = "left";
      ctx.textBaseline = "alphabetic";
      ctx.fillText(s, x + ar, y);
    } };
  };
  const risco = (x1: number, y1: number, x2: number, y2: number, t: number): void => {
    ctx.lineWidth = Math.max(0.8, t * 0.055);
    ctx.beginPath();
    ctx.moveTo(x1, y1);
    ctx.lineTo(x2, y2);
    ctx.stroke();
  };
  const lado = (partes: CaixaDeEquacao[]): CaixaDeEquacao => ({
    w: partes.reduce((s, p) => s + p.w, 0), sobe: Math.max(0, ...partes.map((p) => p.sobe)), desce: Math.max(0, ...partes.map((p) => p.desce)),
    pintar: (x, y) => {
      let k = x;
      for (const p of partes) {
        p.pintar(k, y);
        k += p.w;
      }
    },
  });
  /** O sinal esticado até a altura do que ele cerca. */
  const cerca = (c: string, t: number, sobe: number, desce: number): CaixaDeEquacao => {
    if (!c) return { ...nada, w: t * 0.08 };
    ctx.font = fonte(t, true);
    const w = ctx.measureText(c).width;
    const k = Math.max(1, (sobe + desce) / (t * 0.98));
    return { w: w + t * 0.06, sobe, desce, pintar: (x, y) => {
      ctx.save();
      ctx.translate(x + t * 0.03, y - (sobe - desce) / 2);
      ctx.scale(1, k);
      ctx.font = fonte(t, true);
      ctx.textAlign = "left";
      ctx.textBaseline = "alphabetic";
      ctx.fillText(c, 0, t * 0.27);
      ctx.restore();
    } };
  };
  const montar = (n: No | undefined, t: number): CaixaDeEquacao => {
    if (!n) return nada;
    const menor = Math.max(t * 0.7, px * 0.45);
    const eixo = t * 0.27; // a altura do traço da fração e do meio dos sinais
    switch (n.t) {
      case "texto": return n.reto ? lado((n.s.match(/[=+−×÷±∓·≤≥≠≈≡∼∝→←⇒⇔∈∉⊂⊆∪∩∧∨<>]|[^=+−×÷±∓·≤≥≠≈≡∼∝→←⇒⇔∈∉⊂⊆∪∩∧∨<>]+/g) ?? []).map((s) => texto(s, t, true))) : texto(n.s, t, false);
      case "linha": return lado(n.x.map((x) => montar(x, t)));
      case "fracao": {
        const [a, b] = [montar(n.n, t * 0.92), montar(n.d, t * 0.92)];
        const w = Math.max(a.w, b.w) + t * 0.3;
        const ar = t * 0.12;
        return { w: w + t * 0.12, sobe: eixo + ar + a.sobe + a.desce, desce: ar + b.sobe + b.desce - eixo, pintar: (x0, y) => {
          const x = x0 + t * 0.06;
          a.pintar(x + (w - a.w) / 2, y - eixo - ar - a.desce);
          b.pintar(x + (w - b.w) / 2, y - eixo + ar + b.sobe);
          risco(x, y - eixo, x + w, y - eixo, t);
        } };
      }
      case "indice": {
        const [b, sub, sup] = [montar(n.base, t), montar(n.sub, menor), montar(n.sup, menor)];
        const sobe = Math.max(b.sobe - menor * 0.32, t * 0.36);
        const desce = Math.max(b.desce, t * 0.16) + (n.sup ? menor * 0.12 : 0);
        return { w: b.w + Math.max(sub.w, sup.w) + t * 0.05, sobe: Math.max(b.sobe, n.sup ? sobe + sup.sobe : 0), desce: Math.max(b.desce, n.sub ? desce + sub.desce : 0), pintar: (x, y) => {
          b.pintar(x, y);
          sup.pintar(x + b.w + t * 0.04, y - sobe);
          sub.pintar(x + b.w, y + desce);
        } };
      }
      case "raiz": {
        const [b, g] = [montar(n.x, t), montar(n.grau, t * 0.55)];
        const cima = b.sobe + t * 0.16;
        const pe = t * 0.5;
        const antes = Math.max(0, g.w - pe * 0.45);
        return { w: antes + pe + b.w + t * 0.12, sobe: Math.max(cima + t * 0.05, n.grau ? cima * 0.5 + g.sobe + g.desce : 0), desce: b.desce, pintar: (x0, y) => {
          const x = x0 + antes;
          if (n.grau) g.pintar(x + pe * 0.45 - g.w, y - cima * 0.5 - g.desce);
          ctx.lineWidth = Math.max(0.8, t * 0.055);
          ctx.beginPath();
          ctx.moveTo(x + pe * 0.08, y - cima * 0.36);
          ctx.lineTo(x + pe * 0.28, y - cima * 0.46);
          ctx.lineTo(x + pe * 0.55, y + b.desce);
          ctx.lineTo(x + pe * 0.92, y - cima);
          ctx.lineTo(x + pe + b.w + t * 0.08, y - cima);
          ctx.stroke();
          b.pintar(x + pe, y);
        } };
      }
      case "grande": {
        const nome = [...n.op].length > 1;
        const tam = nome ? t : t * (n.lados ? 1.7 : 1.5);
        ctx.font = fonte(tam, true);
        const w = ctx.measureText(n.op).width;
        const m = ctx.measureText(n.op);
        const [acima, abaixo] = [m.actualBoundingBoxAscent ?? tam * 0.75, m.actualBoundingBoxDescent ?? tam * 0.25];
        const [meia, meio] = nome ? [t * 0.5, t * 0.25] : [(acima + abaixo) / 2, eixo];
        const [sub, sup] = [montar(n.sub, menor), montar(n.sup, menor)];
        const sinal = (x: number, y: number): void => {
          ctx.font = fonte(tam, true);
          ctx.textAlign = "left";
          // centrado no eixo pela altura real do sinal (cada fonte desenha num lugar)
          ctx.textBaseline = "alphabetic";
          ctx.fillText(n.op, x, nome ? y : y - meio + (acima - abaixo) / 2);
        };
        if (n.lados) return { w: w + Math.max(sub.w, sup.w) + t * 0.12, sobe: meio + meia + sup.sobe * 0.4, desce: meia - meio + sub.desce + sub.sobe * 0.2, pintar: (x, y) => {
          sinal(x, y);
          sup.pintar(x + w + t * 0.06, y - meio - meia + sup.sobe * 0.6);
          sub.pintar(x + w * 0.85, y - meio + meia + sub.sobe * 0.2);
        } };
        const total = Math.max(w, sub.w, sup.w);
        return { w: total + t * 0.18, sobe: meio + meia + (n.sup ? sup.sobe + sup.desce + t * 0.05 : 0), desce: Math.max(t * 0.2, meia - meio) + (n.sub ? sub.sobe + sub.desce + t * 0.05 : 0), pintar: (x, y) => {
          sinal(x + (total - w) / 2, y);
          sup.pintar(x + (total - sup.w) / 2, y - meio - meia - t * 0.05 - sup.desce);
          sub.pintar(x + (total - sub.w) / 2, y + Math.max(t * 0.2, meia - meio) + t * 0.05 + sub.sobe);
        } };
      }
      case "delimitador": {
        const b = montar(n.x, t);
        const meia = Math.max(b.sobe - eixo, b.desce + eixo, t * 0.5) * 1.04;
        return lado([cerca(n.abre, t, meia + eixo, meia - eixo), b, cerca(n.fecha, t, meia + eixo, meia - eixo)]);
      }
      case "acento": {
        const b = montar(n.x, t);
        const alto = t * 0.2;
        return { w: b.w, sobe: b.sobe + alto, desce: b.desce, pintar: (x, y) => {
          b.pintar(x, y);
          const [cx, cy] = [x + b.w / 2, y - Math.min(b.sobe, b.sobe) - alto * 0.3];
          const m = Math.min(b.w / 2, t * 0.22);
          ctx.lineWidth = Math.max(0.8, t * 0.055);
          ctx.beginPath();
          if (n.c === "\u0305" || n.c === "\u20d7") {
            ctx.moveTo(x, cy);
            ctx.lineTo(x + b.w, cy);
            if (n.c === "\u20d7") {
              ctx.moveTo(x + b.w - t * 0.14, cy - t * 0.09);
              ctx.lineTo(x + b.w, cy);
              ctx.lineTo(x + b.w - t * 0.14, cy + t * 0.09);
            }
          } else if (n.c === "\u0303") {
            ctx.moveTo(cx - m, cy + t * 0.04);
            ctx.bezierCurveTo(cx - m * 0.3, cy - t * 0.14, cx + m * 0.3, cy + t * 0.14, cx + m, cy - t * 0.04);
          } else if (n.c === "\u0307" || n.c === "\u0308") {
            for (const d of n.c === "\u0307" ? [0] : [-t * 0.12, t * 0.12]) ctx.rect(cx + d - t * 0.025, cy - t * 0.025, t * 0.05, t * 0.05);
          } else {
            ctx.moveTo(cx - m, cy + t * 0.07);
            ctx.lineTo(cx, cy - t * 0.07);
            ctx.lineTo(cx + m, cy + t * 0.07);
          }
          ctx.stroke();
        } };
      }
      case "matriz": {
        const cx = n.x.map((f) => f.map((c) => montar(c, t)));
        const colunas = Math.max(0, ...cx.map((f) => f.length));
        const larg = Array.from({ length: colunas }, (_, c) => Math.max(0, ...cx.map((f) => f[c]?.w ?? 0)));
        const filas = cx.map((f) => ({ sobe: Math.max(t * 0.6, ...f.map((c) => c.sobe)), desce: Math.max(t * 0.15, ...f.map((c) => c.desce)) }));
        const [vao, entre] = [t * 0.25, t * 0.6];
        const alt = filas.reduce((s, f) => s + f.sobe + f.desce, 0) + vao * Math.max(0, filas.length - 1);
        return { w: larg.reduce((s, x) => s + x, 0) + entre * Math.max(0, colunas - 1) + t * 0.2, sobe: alt / 2 + eixo, desce: alt / 2 - eixo, pintar: (x, y) => {
          let topo = y - eixo - alt / 2;
          cx.forEach((f, i) => {
            let k = x + t * 0.1;
            f.forEach((c, j) => {
              c.pintar(k + (larg[j]! - c.w) / 2, topo + filas[i]!.sobe);
              k += larg[j]! + entre;
            });
            topo += filas[i]!.sobe + filas[i]!.desce + vao;
          });
        } };
      }
    }
  };
  return montar(no, px);
}

/** No meio do retângulo; se não couber, encolhe. */
export function desenharEquacao(ctx: CanvasRenderingContext2D, no: No, px: number, cor: string, r: { x: number; y: number; w: number; h: number }): void {
  const c = montarEquacao(ctx, no, px);
  const k = Math.min(1, r.w / (c.w || 1), r.h / (c.sobe + c.desce || 1));
  ctx.save();
  ctx.fillStyle = ctx.strokeStyle = cor;
  ctx.lineCap = ctx.lineJoin = "round";
  ctx.translate(r.x + (r.w - c.w * k) / 2, r.y + (r.h - (c.sobe + c.desce) * k) / 2 + c.sobe * k);
  ctx.scale(k, k);
  c.pintar(0, 0);
  ctx.restore();
}

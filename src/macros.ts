import type { AjusteEstilo } from "./edicao";
import type { MacroPropria, Valor } from "./model";
import { decodificar, els, attr } from "./xml";

/**
 * Macros do U2: uma lista de comandos em texto, um por linha ("selecionar A1", "negrito sim"…).
 * Não é VBA nem JavaScript: só existem os comandos desta lista, então uma macro nunca sai da planilha
 * (não acessa a rede, os arquivos nem a página). Rodam só quando a pessoa pede.
 */

export type Lado = "linhas" | "colunas";

/** O que a tela oferece a uma macro. */
export interface Maquina {
  /** Resultado de uma fórmula (sem o "="), vista da célula ativa. Lança erro se ela está mal escrita. */
  avaliar(expressao: string): Valor;
  irParaAba(nome: string): void;
  novaAba(nome: string): void;
  renomearAba(nome: string): void;
  selecionar(ref: string): void;
  /** Anda a partir da célula ativa; `nl` × `nc` é o tamanho da seleção nova. */
  deslocar(l: number, c: number, nl: number, nc: number): void;
  /** Como se a pessoa digitasse: na célula ativa, ou em `ref`. */
  escrever(texto: string, ref?: string): void;
  /** Põe um valor pronto na célula, sem interpretar. */
  porValor(valor: Valor, ref: string): void;
  formatar(a: AjusteEstilo): void;
  casas(delta: 1 | -1): void;
  estilo(nome: string): void;
  bordas(tipo: "todas" | "contorno" | "nenhuma"): void;
  mesclar(): void;
  estrutura(acao: "inserirLinha" | "excluirLinha" | "inserirColuna" | "excluirColuna"): void;
  limpar(modo: "tudo" | "conteudo" | "formatos"): void;
  ordenar(crescente: boolean): void;
  preencher(sentido: "baixo" | "direita"): void;
  autoSoma(): void;
  filtro(): void;
  ocultar(eixo: Lado, ocultar: boolean): void;
  agrupar(eixo: Lado, agrupar: boolean): void;
  copiar(): void;
  colar(modo: "tudo" | "valores" | "formulas" | "formatos"): void;
  recalcular(): void;
  mensagem(texto: string): Promise<void>;
  /** null: a pessoa cancelou. */
  perguntar(texto: string): Promise<string | null>;
  macro(nome: string): MacroPropria | undefined;
  /** Dá a vez à tela de tempos em tempos; true = a pessoa pediu para parar. */
  respirar(): Promise<boolean>;
}

export class ErroDeMacro extends Error {
  constructor(readonly linha: number, readonly motivo: string, readonly detalhe = "") {
    super(`Linha ${linha}: ${motivo}${detalhe}`);
  }
}
class Parada extends Error {}

const semAcento = (s: string): string => s.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();
const REF = /^\$?[A-Z]{1,3}\$?[1-9]\d{0,6}(?::\$?[A-Z]{1,3}\$?[1-9]\d{0,6})?$|^\$?[A-Z]{1,3}:\$?[A-Z]{1,3}$|^\$?[1-9]\d{0,6}:\$?[1-9]\d{0,6}$/i;
const UMA = /^\$?[A-Z]{1,3}\$?[1-9]\d{0,6}$/i;

/** Erro no que veio depois do comando (a linha entra por fora). */
class Arg extends Error {
  constructor(readonly motivo: string, readonly detalhe = "") {
    super(motivo + detalhe);
  }
}
const falta = (motivo: string, detalhe = ""): never => {
  throw new Arg(motivo, detalhe);
};
const um = <T>(arg: string, opcoes: Record<string, T>): T => {
  const k = semAcento(arg.trim());
  return Object.hasOwn(opcoes, k) ? opcoes[k]! : falta("use um destes: ", Object.keys(opcoes).filter(Boolean).join(", "));
};
const ligado = (arg: string): boolean => um(arg, { "": true, sim: true, nao: false });
const inteiro = (arg: string, min: number, max: number): number => {
  const n = Number(arg.trim().replace(",", "."));
  return arg.trim() && Number.isFinite(n) && n >= min && n <= max ? n : falta("escreva um número de ", `${min} a ${max}`);
};
const aCor = (arg: string): string => (/^#[0-9a-f]{6}$/i.test(arg.trim()) ? arg.trim().toUpperCase() : falta("a cor é assim: ", "#FF0000"));
const aRef = (arg: string, uma = false): string => ((uma ? UMA : REF).test(arg.trim()) ? arg.trim().toUpperCase() : falta(uma ? "escreva uma célula, como " : "escreva um intervalo, como ", uma ? "B2" : "A1:C3"));
const cheio = (arg: string): string => arg.trim() || falta("falta o texto depois do comando");
const LADOS: Record<string, Lado> = { linhas: "linhas", colunas: "colunas" };

/** `prever`: confere o que vem depois do comando sem rodar nada e devolve o que fazer. */
type Preparar = (arg: string) => (m: Maquina) => void | Promise<void>;

/** Palavra(s) do comando, exemplo e para que serve (aparecem na ajuda do editor). */
export const COMANDOS: Array<{ nome: string; exemplo: string; para: string; preparar: Preparar }> = [
  { nome: "aba", exemplo: "aba Dados", para: "Vai para a aba", preparar: (a) => { const n = cheio(a); return (m) => m.irParaAba(n.trim()); } },
  { nome: "nova aba", exemplo: "nova aba Resumo", para: "Cria uma aba", preparar: (a) => (m) => m.novaAba(a.trim()) },
  { nome: "renomear aba", exemplo: "renomear aba Janeiro", para: "Muda o nome da aba atual", preparar: (a) => { const n = cheio(a); return (m) => m.renomearAba(n.trim()); } },
  { nome: "selecionar", exemplo: "selecionar A1:C3", para: "Seleciona células", preparar: (a) => { const r = aRef(a); return (m) => m.selecionar(r); } },
  {
    nome: "deslocar", exemplo: "deslocar 1 0", para: "Anda linhas e colunas a partir da célula ativa (e, se quiser, o tamanho da seleção: deslocar 1 0 3 2)",
    preparar: (a) => {
      const n = a.trim().split(/\s+/).map((x) => inteiro(x, -1_048_576, 1_048_576));
      if (n.length !== 2 && n.length !== 4) falta("escreva quantas linhas e colunas, como ", "1 0");
      return (m) => m.deslocar(n[0]!, n[1]!, n[2] ?? 1, n[3] ?? 1);
    },
  },
  { nome: "escrever", exemplo: "escrever =SOMA(B2:B9)", para: "Escreve na célula ativa, como se fosse digitado", preparar: (a) => (m) => m.escrever(a) },
  {
    nome: "calcular", exemplo: "calcular B2 = B2+1", para: "Faz a conta e guarda só o resultado na célula",
    preparar: (a) => {
      const x = /^\s*(\S+)\s*=\s*(.+)$/.exec(a) ?? falta("escreva assim: ", "calcular B2 = B2+1");
      const r = aRef(x[1]!, true);
      return (m) => m.porValor(m.avaliar(x[2]!), r);
    },
  },
  { nome: "negrito", exemplo: "negrito sim", para: "Liga ou desliga (sim ou não)", preparar: (a) => { const x = ligado(a); return (m) => m.formatar({ negrito: x }); } },
  { nome: "italico", exemplo: "itálico sim", para: "Liga ou desliga (sim ou não)", preparar: (a) => { const x = ligado(a); return (m) => m.formatar({ italico: x }); } },
  { nome: "sublinhado", exemplo: "sublinhado sim", para: "Liga ou desliga (sim ou não)", preparar: (a) => { const x = ligado(a); return (m) => m.formatar({ sublinhado: x }); } },
  { nome: "tachado", exemplo: "tachado não", para: "Liga ou desliga (sim ou não)", preparar: (a) => { const x = ligado(a); return (m) => m.formatar({ tachado: x }); } },
  { nome: "fonte", exemplo: "fonte Arial", para: "Fonte da letra", preparar: (a) => { const x = cheio(a).trim(); return (m) => m.formatar({ fonte: x }); } },
  { nome: "tamanho", exemplo: "tamanho 14", para: "Tamanho da letra", preparar: (a) => { const x = inteiro(a, 1, 409); return (m) => m.formatar({ tamanho: x }); } },
  { nome: "cor da letra", exemplo: "cor da letra #C00000", para: "Cor da letra", preparar: (a) => { const x = aCor(a); return (m) => m.formatar({ cor: x, corAutomatica: false }); } },
  { nome: "cor de fundo", exemplo: "cor de fundo #FFFF00", para: "Cor de fundo (ou: nenhuma)", preparar: (a) => { const x = semAcento(a.trim()) === "nenhuma" ? null : aCor(a); return (m) => m.formatar({ fundo: x }); } },
  {
    nome: "alinhar", exemplo: "alinhar centro", para: "esquerda, centro, direita, acima, meio ou abaixo",
    preparar: (a) => {
      const x = um<AjusteEstilo>(a, { esquerda: { alinhamentoH: "left" }, centro: { alinhamentoH: "center" }, direita: { alinhamentoH: "right" }, normal: { alinhamentoH: "general" }, acima: { alinhamentoV: "top" }, meio: { alinhamentoV: "center" }, abaixo: { alinhamentoV: "bottom" } });
      return (m) => m.formatar(x);
    },
  },
  { nome: "quebrar texto", exemplo: "quebrar texto sim", para: "Liga ou desliga (sim ou não)", preparar: (a) => { const x = ligado(a); return (m) => m.formatar({ quebra: x }); } },
  { nome: "recuo", exemplo: "recuo 1", para: "Recuo do texto, de 0 a 15", preparar: (a) => { const x = inteiro(a, 0, 15); return (m) => m.formatar({ recuo: x || undefined }); } },
  { nome: "girar texto", exemplo: "girar texto 45", para: "Inclina o texto, em graus", preparar: (a) => { const x = inteiro(a, -90, 255); return (m) => m.formatar({ rotacao: x || undefined }); } },
  { nome: "formato", exemplo: "formato #,##0.00", para: "Formato de número, com o código do Excel", preparar: (a) => { const x = cheio(a).trim(); return (m) => m.formatar({ formato: x }); } },
  { nome: "casas", exemplo: "casas +1", para: "Uma casa decimal a mais ou a menos", preparar: (a) => { const x = um(a, { "+1": 1, "1": 1, "-1": -1 }) as 1 | -1; return (m) => m.casas(x); } },
  { nome: "estilo", exemplo: "estilo Bom", para: "Estilo de célula pelo nome", preparar: (a) => { const x = cheio(a).trim(); return (m) => m.estilo(x); } },
  { nome: "bordas", exemplo: "bordas todas", para: "todas, contorno ou nenhuma", preparar: (a) => { const x = um(a, { todas: "todas", contorno: "contorno", nenhuma: "nenhuma" } as const); return (m) => m.bordas(x); } },
  { nome: "mesclar", exemplo: "mesclar", para: "Junta as células da seleção (ou separa, se já estão juntas)", preparar: () => (m) => m.mesclar() },
  { nome: "inserir", exemplo: "inserir linha", para: "linha ou coluna, antes da seleção", preparar: (a) => { const x = um(a, { linha: "inserirLinha", coluna: "inserirColuna" } as const); return (m) => m.estrutura(x); } },
  { nome: "excluir", exemplo: "excluir linha", para: "linha ou coluna da seleção", preparar: (a) => { const x = um(a, { linha: "excluirLinha", coluna: "excluirColuna" } as const); return (m) => m.estrutura(x); } },
  { nome: "limpar", exemplo: "limpar conteúdo", para: "tudo, conteúdo ou formatos", preparar: (a) => { const x = um(a, { tudo: "tudo", conteudo: "conteudo", formatos: "formatos" } as const); return (m) => m.limpar(x); } },
  { nome: "ordenar", exemplo: "ordenar crescente", para: "crescente ou decrescente, pela coluna da célula ativa", preparar: (a) => { const x = um(a, { crescente: true, decrescente: false }); return (m) => m.ordenar(x); } },
  { nome: "preencher", exemplo: "preencher baixo", para: "Repete a primeira linha (baixo) ou coluna (direita) da seleção", preparar: (a) => { const x = um(a, { baixo: "baixo", direita: "direita" } as const); return (m) => m.preencher(x); } },
  { nome: "autosoma", exemplo: "autosoma", para: "Soma os números acima ou à esquerda", preparar: () => (m) => m.autoSoma() },
  { nome: "filtro", exemplo: "filtro", para: "Liga ou desliga o filtro", preparar: () => (m) => m.filtro() },
  { nome: "ocultar", exemplo: "ocultar colunas", para: "linhas ou colunas da seleção", preparar: (a) => { const x = um(a, LADOS); return (m) => m.ocultar(x, true); } },
  { nome: "reexibir", exemplo: "reexibir colunas", para: "linhas ou colunas da seleção", preparar: (a) => { const x = um(a, LADOS); return (m) => m.ocultar(x, false); } },
  { nome: "agrupar", exemplo: "agrupar linhas", para: "linhas ou colunas da seleção", preparar: (a) => { const x = um(a, LADOS); return (m) => m.agrupar(x, true); } },
  { nome: "desagrupar", exemplo: "desagrupar linhas", para: "linhas ou colunas da seleção", preparar: (a) => { const x = um(a, LADOS); return (m) => m.agrupar(x, false); } },
  { nome: "copiar", exemplo: "copiar", para: "Copia a seleção", preparar: () => (m) => m.copiar() },
  { nome: "colar", exemplo: "colar valores", para: "Cola o que foi copiado: tudo, valores, fórmulas ou formatos", preparar: (a) => { const x = um(a, { "": "tudo", tudo: "tudo", valores: "valores", formulas: "formulas", formatos: "formatos" } as const); return (m) => m.colar(x); } },
  { nome: "recalcular", exemplo: "recalcular", para: "Refaz todas as fórmulas", preparar: () => (m) => m.recalcular() },
  { nome: "mensagem", exemplo: "mensagem Pronto!", para: "Mostra um aviso (com = no começo, o resultado da conta)", preparar: (a) => { const x = cheio(a).trim(); return (m) => m.mensagem(x.startsWith("=") ? textoDe(m.avaliar(x.slice(1))) : x); } },
  {
    nome: "perguntar", exemplo: "perguntar B2 Qual é o mês?", para: "Pergunta e escreve a resposta na célula; cancelar para a macro",
    preparar: (a) => {
      const x = /^\s*(\S+)\s+(.+)$/.exec(a) ?? falta("escreva a célula e a pergunta: ", "perguntar B2 Qual é o mês?");
      const r = aRef(x[1]!, true);
      return async (m) => {
        const t = await m.perguntar(x[2]!.trim());
        if (t === null) throw new Parada();
        m.escrever(t, r);
      };
    },
  },
  { nome: "parar", exemplo: "parar", para: "Termina a macro", preparar: () => () => { throw new Parada(); } },
];
/** Do nome mais comprido para o mais curto: "nova aba" antes de "aba". */
const POR_TAMANHO = [...COMANDOS].sort((a, b) => b.nome.length - a.nome.length);

/** Blocos, para a ajuda. */
export const BLOCOS: Array<{ exemplo: string; para: string }> = [
  { exemplo: "repetir 10 … fim", para: "Repete os comandos de dentro (o número pode ser uma conta)" },
  { exemplo: "enquanto A1<>\"\" … fim", para: "Repete enquanto a condição valer" },
  { exemplo: "se B2>100 … senão … fim", para: "Só faz se a condição valer" },
  { exemplo: "rodar Outra macro", para: "Roda outra macro da pasta" },
  { exemplo: "# lembrete", para: "Comentário: a linha é ignorada" },
];

const textoDe = (v: Valor): string => (v === null ? "" : typeof v === "boolean" ? (v ? "VERDADEIRO" : "FALSO") : String(v));

type Passo =
  | { tipo: "fazer"; n: number; f: (m: Maquina) => void | Promise<void> }
  | { tipo: "rodar"; n: number; nome: string }
  | { tipo: "se"; n: number; cond: string; sim: Passo[]; nao: Passo[] }
  | { tipo: "repetir"; n: number; vezes: string; corpo: Passo[] }
  | { tipo: "enquanto"; n: number; cond: string; corpo: Passo[] };

/** Lê a macro inteira antes de rodar: um erro de escrita não deixa a planilha pela metade. */
export function lerMacro(texto: string): Passo[] {
  const raiz: Passo[] = [];
  const pilha: Array<{ passo: Passo; lista: Passo[]; senao?: boolean }> = [];
  let lista = raiz;
  texto.split(/\r?\n/).forEach((bruta, i) => {
    const n = i + 1;
    const l = bruta.trimStart();
    if (!l.trim() || l.startsWith("#")) return;
    // sem acento a posição das letras é a mesma (só vale para letras já compostas, por isso o NFC)
    const linha = l.normalize("NFC");
    const chaveDe = [...linha].map((ch) => semAcento(ch)).join("");
    const resto = (nome: string): string | null => (chaveDe === nome || (chaveDe.startsWith(nome) && /\s/.test(chaveDe[nome.length]!)) ? linha.slice(nome.length).replace(/^\s/, "") : null);
    const abrir = (passo: Passo, corpo: Passo[]): void => {
      lista.push(passo);
      pilha.push({ passo, lista });
      lista = corpo;
    };
    const exige = (t: string): string => t.trim() || (() => { throw new ErroDeMacro(n, "falta a condição ou o número de vezes"); })();
    let r: string | null;
    if ((r = resto("se")) !== null) {
      const p: Passo = { tipo: "se", n, cond: exige(r), sim: [], nao: [] };
      return abrir(p, p.sim);
    }
    if ((r = resto("repetir")) !== null) {
      const p: Passo = { tipo: "repetir", n, vezes: exige(r).replace(/\s+vezes$/i, ""), corpo: [] };
      return abrir(p, p.corpo);
    }
    if ((r = resto("enquanto")) !== null) {
      const p: Passo = { tipo: "enquanto", n, cond: exige(r), corpo: [] };
      return abrir(p, p.corpo);
    }
    if (resto("senao") !== null) {
      const topo = pilha.at(-1);
      if (topo?.passo.tipo !== "se" || topo.senao) throw new ErroDeMacro(n, "este senão não tem um se aberto");
      topo.senao = true;
      lista = topo.passo.nao;
      return;
    }
    if (resto("fim") !== null) {
      const topo = pilha.pop();
      if (!topo) throw new ErroDeMacro(n, "este fim não fecha nada");
      lista = topo.lista;
      return;
    }
    if ((r = resto("rodar")) !== null) {
      if (!r.trim()) throw new ErroDeMacro(n, "falta o texto depois do comando");
      lista.push({ tipo: "rodar", n, nome: r.trim() });
      return;
    }
    for (const c of POR_TAMANHO) {
      if ((r = resto(c.nome)) === null) continue;
      try {
        lista.push({ tipo: "fazer", n, f: c.preparar(r) });
      } catch (e) {
        if (e instanceof Arg) throw new ErroDeMacro(n, e.motivo, e.detalhe);
        throw e;
      }
      return;
    }
    throw new ErroDeMacro(n, "não conheço o comando ", linha.trim().split(/\s+/)[0]);
  });
  const aberto = pilha.at(-1);
  if (aberto) throw new ErroDeMacro(aberto.passo.n, "falta o fim deste bloco");
  return raiz;
}

export const MAX_PASSOS = 100_000;
const verdadeiro = (v: Valor): boolean => v === true || (typeof v === "number" && v !== 0);

/** Roda a macro. Lança `ErroDeMacro`; "parar", cancelar uma pergunta e o Esc terminam sem erro. */
export async function rodarMacro(m: Maquina, texto: string): Promise<void> {
  let passos = 0;
  const lista = async (ps: Passo[], fundo: number): Promise<void> => {
    for (const p of ps) {
      const contar = async (): Promise<void> => {
        if (++passos > MAX_PASSOS) throw new ErroDeMacro(p.n, "a macro passou do limite de comandos (o laço termina?)");
        if (await m.respirar()) throw new Parada();
      };
      await contar();
      try {
        if (p.tipo === "fazer") await p.f(m);
        else if (p.tipo === "se") await lista(verdadeiro(m.avaliar(p.cond)) ? p.sim : p.nao, fundo);
        else if (p.tipo === "enquanto") {
          while (verdadeiro(m.avaliar(p.cond))) {
            await contar();
            await lista(p.corpo, fundo);
          }
        } else if (p.tipo === "repetir") {
          const n = m.avaliar(p.vezes);
          if (typeof n !== "number") throw new ErroDeMacro(p.n, "o número de vezes não é um número");
          for (let i = 0; i < Math.floor(n); i++) {
            await contar();
            await lista(p.corpo, fundo);
          }
        } else {
          const outra = m.macro(p.nome);
          if (!outra) throw new ErroDeMacro(p.n, "não achei a macro ", p.nome);
          if (fundo >= 20) throw new ErroDeMacro(p.n, "as macros estão chamando umas às outras sem fim");
          await lista(lerMacro(outra.texto), fundo + 1);
        }
      } catch (e) {
        if (e instanceof Parada || e instanceof ErroDeMacro) throw e;
        throw new ErroDeMacro(p.n, e instanceof Error ? e.message : String(e));
      }
    }
  };
  try {
    await lista(lerMacro(texto), 0);
  } catch (e) {
    if (!(e instanceof Parada)) throw e;
  }
}

const simNao = (x: boolean | undefined): string => (x ? "sim" : "não");
/** As linhas que refazem uma formatação (para o gravador); null se alguma parte não tem comando. */
export function linhasDoAjuste(a: AjusteEstilo): string[] | null {
  const out: string[] = [];
  for (const k of Object.keys(a) as Array<keyof AjusteEstilo>) {
    const x = a[k] as never as string & number & boolean;
    if (k === "negrito" || k === "italico" || k === "sublinhado" || k === "tachado") out.push(`${k === "italico" ? "itálico" : k} ${simNao(x)}`);
    else if (k === "fonte") out.push(`fonte ${x}`);
    else if (k === "tamanho") out.push(`tamanho ${x}`);
    else if (k === "cor") out.push(`cor da letra ${x}`);
    else if (k === "corAutomatica" && !x) continue;
    else if (k === "fundo") out.push(`cor de fundo ${x ?? "nenhuma"}`);
    else if (k === "alinhamentoH") out.push(`alinhar ${({ left: "esquerda", center: "centro", right: "direita", general: "normal" } as Record<string, string>)[x] ?? "normal"}`);
    else if (k === "alinhamentoV") out.push(`alinhar ${({ top: "acima", center: "meio", bottom: "abaixo" } as Record<string, string>)[x] ?? "abaixo"}`);
    else if (k === "quebra") out.push(`quebrar texto ${simNao(x)}`);
    else if (k === "recuo") out.push(`recuo ${x ?? 0}`);
    else if (k === "rotacao") out.push(`girar texto ${x ?? 0}`);
    else if (k === "formato") out.push(`formato ${x}`);
    else return null;
  }
  return out;
}

/** Nome de macro: começa com letra e só tem letras, números e _ (como no Excel, para o botão poder citá-la). */
export function erroDoNomeDeMacro(nome: string, outras: MacroPropria[]): string | null {
  if (!/^[\p{L}_][\p{L}\p{N}_]{0,63}$/u.test(nome)) return "O nome começa com letra e só leva letras, números e _ (sem espaço).";
  if (outras.some((m) => m.nome.toLowerCase() === nome.toLowerCase())) return "Já existe uma macro com este nome.";
  return null;
}

// ---------------------------------------------------------------- dentro do .xlsx (parte customXml, que o Excel conserva)

export const NS_MACROS = "urn:u2-sheet:macros";
/** Tab, quebra de linha e aspas também vão escapadas: a leitura não pode mexer nelas. */
const X = (s: string): string => s.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

export function xmlDasMacros(ms: MacroPropria[]): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><macros xmlns="${NS_MACROS}">${ms.map((m) => `<macro nome="${X(m.nome)}"${m.atalho ? ` atalho="${X(m.atalho)}"` : ""}>${X(m.texto)}</macro>`).join("")}</macros>`;
}

export function lerXmlDasMacros(xml: string): MacroPropria[] {
  if (!xml.includes(NS_MACROS)) return [];
  const lidas: MacroPropria[] = [];
  for (const e of els(xml, "macro")) {
    const nome = attr(e, "nome") ?? "";
    if (erroDoNomeDeMacro(nome, lidas)) continue;
    const atalho = attr(e, "atalho");
    lidas.push({ nome, texto: decodificar(e.miolo), ...(atalho && /^[A-Z]$/.test(atalho) ? { atalho } : {}) });
  }
  return lidas;
}

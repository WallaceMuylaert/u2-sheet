import type { AcoesEdicao, AcoesFaixa } from "./faixa";

/** Atalhos de teclado: os comandos, a tecla padrão de cada um e a que a pessoa escolheu. */

/** O que a pessoa mudou: id do comando → as combinações dele (lista vazia = nenhuma). Quem não aparece segue o padrão. */
export type AtalhosDoUsuario = Record<string, string[]>;

/** Ações que não estão na faixa. */
export interface AcoesDeTela {
  selecionarTudo(): void;
  localizar(substituir: boolean): void;
  colarEspecial(): void;
  colarValores(): void;
}

export interface ComandoDeTeclado {
  id: string;
  /** Em português; a tela traduz. É também o texto do botão ou do item de menu, que mostra o atalho na dica. */
  nome: string;
  guia: string;
  padrao: readonly string[];
  /** Funciona também só para leitura. */
  leitura: boolean;
  acao(faixa: AcoesFaixa, tela: AcoesDeTela, ed: AcoesEdicao): void;
}

type Acao = ComandoDeTeclado["acao"];
const comandos: ComandoDeTeclado[] = [];
const guia = (nome: string, itens: Array<[id: string, nome: string, acao: Acao, padrao?: string, leitura?: "leitura"]>): void => {
  for (const [id, n, acao, padrao, leitura] of itens) comandos.push({ id, nome: n, guia: nome, padrao: padrao ? padrao.split(" ") : [], leitura: !!leitura, acao });
};

guia("Início", [
  ["salvar", "Salvar", (_f, _t, e) => e.salvar(), "Ctrl+S"],
  ["salvarComo", "Salvar como", (_f, _t, e) => e.salvarComo?.(), "Ctrl+Shift+S"],
  ["desfazer", "Desfazer", (_f, _t, e) => e.desfazer(), "Ctrl+Z"],
  ["refazer", "Refazer", (_f, _t, e) => e.refazer(), "Ctrl+Y Ctrl+Shift+Z"],
  ["selecionarTudo", "Selecionar tudo", (_f, t) => t.selecionarTudo(), "Ctrl+A", "leitura"],
  ["localizar", "Localizar", (_f, t) => t.localizar(false), "Ctrl+F", "leitura"],
  ["substituir", "Substituir", (_f, t) => t.localizar(true), "Ctrl+H"],
  ["colarEspecial", "Colar especial", (_f, t) => t.colarEspecial(), "Ctrl+Alt+V"],
  ["colarValores", "Colar só os valores", (_f, t) => t.colarValores(), "Ctrl+Shift+V"],
  ["pincel", "Pincel de formatação", (_f, _t, e) => e.pincel()],
  ["negrito", "Negrito", (_f, _t, e) => e.alternar("negrito"), "Ctrl+B"],
  ["italico", "Itálico", (_f, _t, e) => e.alternar("italico"), "Ctrl+I"],
  ["sublinhado", "Sublinhado", (_f, _t, e) => e.alternar("sublinhado"), "Ctrl+U"],
  ["tachado", "Tachado", (_f, _t, e) => e.alternar("tachado")],
  ["fonteMaior", "Aumentar fonte", (_f, _t, e) => e.tamanhoPasso(1)],
  ["fonteMenor", "Diminuir fonte", (_f, _t, e) => e.tamanhoPasso(-1)],
  ["bordas", "Todas as bordas", (_f, _t, e) => e.bordas("todas")],
  ["contorno", "Contorno", (_f, _t, e) => e.bordas("contorno")],
  ["semBordas", "Sem bordas", (_f, _t, e) => e.bordas("nenhuma")],
  ["esquerda", "Alinhar à esquerda", (_f, _t, e) => e.alinharH("left")],
  ["centro", "Centralizar", (_f, _t, e) => e.alinharH("center")],
  ["direita", "Alinhar à direita", (_f, _t, e) => e.alinharH("right")],
  ["quebrar", "Quebrar texto", (_f, _t, e) => e.quebra()],
  ["mesclar", "Mesclar", (_f, _t, e) => e.mesclar()],
  ["geral", "Formato geral", (_f, _t, e) => e.formato("General")],
  ["moeda", "Moeda", (_f, _t, e) => e.formato('"R$" #,##0.00')],
  ["porcentagem", "Porcentagem", (_f, _t, e) => e.formato("0%")],
  ["milhar", "Separador de milhar", (_f, _t, e) => e.formato("#,##0.00")],
  ["data", "Formato de data", (_f, _t, e) => e.formato("dd/mm/yyyy")],
  ["maisCasas", "Aumentar casas decimais", (_f, _t, e) => e.casas(1)],
  ["menosCasas", "Diminuir casas decimais", (_f, _t, e) => e.casas(-1)],
  ["inserirLinha", "Inserir linha acima", (_f, _t, e) => e.estrutura("inserirLinha")],
  ["inserirColuna", "Inserir coluna à esquerda", (_f, _t, e) => e.estrutura("inserirColuna")],
  ["excluirLinha", "Excluir linhas", (_f, _t, e) => e.estrutura("excluirLinha")],
  ["excluirColuna", "Excluir colunas", (_f, _t, e) => e.estrutura("excluirColuna")],
  ["preencherBaixo", "Para baixo", (_f, _t, e) => e.preencher("baixo"), "Ctrl+D"],
  ["preencherDireita", "À direita", (_f, _t, e) => e.preencher("direita"), "Ctrl+R"],
  ["limparTudo", "Limpar tudo", (_f, _t, e) => e.limpar("tudo")],
  ["limparFormatos", "Limpar formatos", (_f, _t, e) => e.limpar("formatos")],
  ["irParaEspecial", "Ir para especial", (_f, _t, e) => e.ferramenta("irParaEspecial")],
]);
guia("Inserir", [
  ["tabela", "Tabela", (_f, _t, e) => e.tabela("criar"), "Ctrl+T Ctrl+L"],
  ["dinamica", "Tabela dinâmica", (_f, _t, e) => e.dinamica()],
  ["graficoColunas", "Gráfico de colunas", (_f, _t, e) => e.grafico("coluna")],
  ["graficoLinhas", "Gráfico de linhas", (_f, _t, e) => e.grafico("linha")],
  ["graficoPizza", "Gráfico de pizza", (_f, _t, e) => e.grafico("pizza")],
  ["recomendados", "Gráficos recomendados", (_f, _t, e) => e.ferramenta("graficosRecomendados")],
  ["imagem", "Imagem", (_f, _t, e) => e.imagem()],
  ["caixaDeTexto", "Caixa de texto", (_f, _t, e) => e.forma("caixa")],
  ["link", "Link", (_f, _t, e) => e.link(), "Ctrl+K"],
  ["simbolo", "Símbolo", (_f, _t, e) => e.ferramenta("simbolo")],
  ["caixaDeSelecao", "Caixa de seleção", (_f, _t, e) => e.caixasDeSelecao()],
]);
guia("Dados", [
  ["filtro", "Filtro", (_f, _t, e) => e.filtro(), "Ctrl+Shift+L"],
  ["classificarAZ", "Classificar A→Z", (_f, _t, e) => e.ordenar(true)],
  ["classificarZA", "Classificar Z→A", (_f, _t, e) => e.ordenar(false)],
  ["classificar", "Classificação personalizada", (_f, _t, e) => e.ordenarPersonalizado()],
  ["relampago", "Relâmpago", (_f, _t, e) => e.relampago(), "Ctrl+E"],
  ["validacao", "Validação", (_f, _t, e) => e.validacao()],
  ["duplicados", "Remover duplicados", (_f, _t, e) => e.removerDuplicados()],
  ["textoParaColunas", "Texto para colunas", (_f, _t, e) => e.textoParaColunas()],
  ["agruparLinhas", "Agrupar linhas selecionadas", (_f, _t, e) => e.grupo("agruparLinhas")],
  ["agruparColunas", "Agrupar colunas selecionadas", (_f, _t, e) => e.grupo("agruparColunas")],
  ["desagruparLinhas", "Desagrupar linhas selecionadas", (_f, _t, e) => e.grupo("desagruparLinhas")],
  ["desagruparColunas", "Desagrupar colunas selecionadas", (_f, _t, e) => e.grupo("desagruparColunas")],
  ["atualizarDinamica", "Atualizar", (_f, _t, e) => e.atualizarDinamica()],
]);
guia("Fórmulas", [
  ["autoSoma", "AutoSoma", (_f, _t, e) => e.autoSoma(), "Alt+="],
  ["inserirFuncao", "Inserir função", (_f, _t, e) => e.ferramenta("inserirFuncao"), "Shift+F3"],
  ["nomes", "Nomes", (_f, _t, e) => e.nomes(), "Ctrl+F3"],
  ["mostrarFormulas", "Mostrar fórmulas", (_f, _t, e) => e.mostrarFormulas(), "Ctrl+`"],
  ["calcularAgora", "Calcular agora", (_f, _t, e) => e.calcularAgora(), "F9"],
  ["precedentes", "Precedentes", (_f, _t, e) => e.rastrear("precedentes")],
  ["dependentes", "Dependentes", (_f, _t, e) => e.rastrear("dependentes")],
  ["removerSetas", "Remover setas", (_f, _t, e) => e.rastrear("remover")],
]);
guia("Revisão", [
  ["nota", "Nota", (_f, _t, e) => e.comentario(), "Shift+F2"],
  ["comentario", "Comentário", (_f, _t, e) => e.comentar()],
  ["ortografia", "Ortografia", (_f, _t, e) => e.ferramenta("ortografia")],
  ["protegerPlanilha", "Proteger planilha", (_f, _t, e) => e.protecao()],
]);
guia("Layout", [
  ["imprimir", "Imprimir", (f) => f.imprimir(), "Ctrl+P", "leitura"],
  ["congelar", "Congelar painéis", (f) => f.alternarCongelar(), "", "leitura"],
  ["ocultarLinhas", "Ocultar linhas", (_f, _t, e) => e.ocultar("linhas", true)],
  ["reexibirLinhas", "Reexibir linhas", (_f, _t, e) => e.ocultar("linhas", false)],
  ["ocultarColunas", "Ocultar colunas", (_f, _t, e) => e.ocultar("colunas", true)],
  ["reexibirColunas", "Reexibir colunas", (_f, _t, e) => e.ocultar("colunas", false)],
]);
guia("Exibir", [
  ["zoomMais", "Aumentar zoom", (f) => f.zoomMais(), "", "leitura"],
  ["zoomMenos", "Diminuir zoom", (f) => f.zoomMenos(), "", "leitura"],
  ["zoom100", "Voltar para 100%", (f) => f.zoom100(), "", "leitura"],
  ["zoomSelecao", "Zoom na seleção", (f) => f.zoomSelecao(), "", "leitura"],
  ["grade", "Linhas de grade", (f) => f.alternarGrade(), "", "leitura"],
  ["tema", "Tema escuro", (f) => f.alternarTema(), "", "leitura"],
  ["atalhos", "Atalhos do teclado", (_f, _t, e) => e.ferramenta("atalhos"), "Ctrl+/"],
]);

export const COMANDOS_DE_TECLADO: readonly ComandoDeTeclado[] = comandos;
const PADRAO = new Map(comandos.flatMap((c) => c.padrao.map((t): [string, ComandoDeTeclado] => [t, c])));
const POR_NOME = new Map(comandos.map((c) => [c.nome, c]));

/** "shift+ctrl+k" → "Ctrl+Shift+K"; null se não der para entender. */
export function normalizarAtalho(texto: string): string | null {
  let resto = texto.trim();
  const m = { ctrl: false, alt: false, shift: false };
  for (let r: RegExpExecArray | null; (r = /^(ctrl|control|cmd|meta|alt|shift)\s*\+\s*(?=\S)/i.exec(resto)); resto = resto.slice(r[0].length)) {
    const n = r[1]!.toLowerCase();
    if (n === "alt" || n === "shift") m[n] = true;
    else m.ctrl = true;
  }
  const tecla = /^f([1-9]|1[0-2])$/i.test(resto) || resto.length === 1 ? resto.toUpperCase() : null;
  return tecla && tecla !== " " ? combinar(m.ctrl, m.alt, m.shift, tecla) : null;
}

const combinar = (ctrl: boolean, alt: boolean, shift: boolean, tecla: string): string => `${ctrl ? "Ctrl+" : ""}${alt ? "Alt+" : ""}${shift ? "Shift+" : ""}${tecla}`;

type Tecla = Pick<KeyboardEvent, "key" | "code" | "ctrlKey" | "metaKey" | "altKey" | "shiftKey"> & { getModifierState?: (n: string) => boolean };

/**
 * As combinações que a tecla apertada pode ser, da mais exata para a menos: em alguns teclados "=" ou "/" só saem
 * com Shift, e aí vale também a escrita sem ele. Vazio: não é uma tecla de atalho.
 */
export function atalhosDaTecla(e: Tecla): string[] {
  if (e.getModifierState?.("AltGraph")) return []; // AltGr escreve um caractere
  const ctrl = e.ctrlKey || e.metaKey;
  const { altKey: alt, shiftKey: shift } = e;
  if (/^F([1-9]|1[0-2])$/.test(e.key)) return [combinar(ctrl, alt, shift, e.key)];
  if (!ctrl && !alt) return [];
  // a letra e o número pela posição quando a tecla dá outra coisa: teclado cirílico, Alt no Mac, Shift+1
  const daPosicao = /^(?:Key|Digit)([A-Z0-9])$/.exec(e.code ?? "")?.[1] ?? (e.code === "Backquote" ? "`" : undefined);
  const daTecla = e.key.length === 1 && e.key !== " " ? e.key.toUpperCase() : undefined;
  const letra = daTecla && /^[A-Z0-9]$/.test(daTecla) ? daTecla : undefined;
  const principal = letra ?? daPosicao ?? daTecla;
  if (!principal) return [];
  const todas = [combinar(ctrl, alt, shift, principal)];
  if (!letra && daTecla) todas.push(combinar(ctrl, alt, shift, daTecla), combinar(ctrl, alt, false, daTecla));
  return [...new Set(todas)];
}

const DO_NAVEGADOR = new Set(["Ctrl+W", "Ctrl+T", "Ctrl+N", "Ctrl+Q", "Ctrl+Shift+W", "Ctrl+Shift+T", "Ctrl+Shift+N", "Ctrl+Shift+Q", "Alt+F4", "Ctrl+F4", "F11", "F12"]);
const FIXOS = new Set(["Ctrl+C", "Ctrl+X", "Ctrl+V", "F2", "F6", "F10"]);

/** Por que a combinação não serve para um comando (em português), ou null. */
export function motivoDaRecusa(atalho: string): string | null {
  if (DO_NAVEGADOR.has(atalho)) return "O navegador usa esta combinação e não a entrega para a planilha.";
  if (FIXOS.has(atalho)) return "Esta combinação é fixa e não muda.";
  if (!/^(Ctrl\+|Alt\+)/.test(atalho) && !/F\d+$/.test(atalho)) return "Use Ctrl ou Alt com outra tecla, ou uma tecla de F1 a F12.";
  return null;
}

/** Aproveita o que veio de fora (opção ou navegador): só comandos conhecidos e combinações que servem. */
export function lerAtalhos(x: unknown): AtalhosDoUsuario {
  const out: AtalhosDoUsuario = {};
  if (!x || typeof x !== "object") return out;
  for (const c of comandos) {
    const bruto = Object.prototype.hasOwnProperty.call(x, c.id) ? (x as Record<string, unknown>)[c.id] : undefined;
    const lista = typeof bruto === "string" ? [bruto] : Array.isArray(bruto) ? bruto : null;
    if (!lista) continue;
    const boas = [...new Set(lista.map((t) => (typeof t === "string" ? normalizarAtalho(t) : null)).filter((t): t is string => !!t && (c.padrao.includes(t) || !motivoDaRecusa(t))))];
    if (boas.length || !lista.some((t) => t !== "")) out[c.id] = boas; // tudo ilegível: fica o padrão
  }
  return out;
}

export const atalhosDe = (c: ComandoDeTeclado, u: AtalhosDoUsuario): readonly string[] => u[c.id] ?? c.padrao;

/** Combinação → comando. O que a pessoa escolheu ganha do padrão de outro comando. */
export function mapaDeTeclas(u: AtalhosDoUsuario): Map<string, ComandoDeTeclado> {
  const m = new Map<string, ComandoDeTeclado>();
  for (const c of comandos) if (!u[c.id]) for (const t of c.padrao) m.set(t, c);
  for (const c of comandos) for (const t of u[c.id] ?? []) m.set(t, c);
  return m;
}

/** Só o que difere do padrão, para guardar. */
export function soMudancas(u: AtalhosDoUsuario): AtalhosDoUsuario {
  return Object.fromEntries(comandos.filter((c) => u[c.id] && u[c.id]!.join(" ") !== c.padrao.join(" ")).map((c) => [c.id, [...u[c.id]!]]));
}

/** `atalho` passa a ser do comando (no lugar dos que ele tinha) e sai de quem o usava. */
export function definirAtalho(u: AtalhosDoUsuario, id: string, atalho: string | null): AtalhosDoUsuario {
  const novo: AtalhosDoUsuario = { ...u, [id]: atalho ? [atalho] : [] };
  for (const c of comandos) if (atalho && c.id !== id && atalhosDe(c, u).includes(atalho)) novo[c.id] = atalhosDe(c, u).filter((t) => t !== atalho);
  return soMudancas(novo);
}

/** Volta ao padrão; a tecla padrão que hoje é de outro comando fica com ele. */
export function voltarAoPadrao(u: AtalhosDoUsuario, id: string): AtalhosDoUsuario {
  const { [id]: _, ...resto } = u;
  const c = comandos.find((x) => x.id === id);
  if (!c) return resto;
  const livres = c.padrao.filter((t) => !Object.values(resto).some((l) => l.includes(t)));
  return soMudancas({ ...resto, [id]: livres });
}

// ---- as dicas da faixa. Como o idioma, vale para a tela inteira.
let emUso: AtalhosDoUsuario = {};
let teclasEmUso = mapaDeTeclas({});
export function definirAtalhosDasDicas(u: AtalhosDoUsuario): void {
  emUso = u;
  teclasEmUso = mapaDeTeclas(u);
}

/** As teclas que valem mesmo para o comando (sem a que outro tomou). */
const valendo = (c: ComandoDeTeclado): string[] => atalhosDe(c, emUso).filter((t) => teclasEmUso.get(t) === c);

const TECLA = String.raw`(?:(?:Ctrl|Alt|Shift)\+)*(?:F\d{1,2}|[^\s()])`;
const ENTRE_PARENTESES = new RegExp(String.raw`\s*\((${TECLA}(?: / ${TECLA})*)\)`, "g");

/** Troca o atalho padrão escrito na dica, já traduzida, pelo que vale agora. `nome`: o botão, em português. */
export function dicaComAtalho(dica: string, nome: string): string {
  let achou = false;
  const nova = dica.replace(ENTRE_PARENTESES, (tudo: string, lista: string) => {
    const cs = lista.split(" / ").map((t) => PADRAO.get(t));
    if (cs.some((c) => !c)) return tudo;
    achou = true;
    const agora = [...new Set(cs.map((c) => valendo(c!)[0]).filter(Boolean))];
    return agora.length ? ` (${agora.join(" / ")})` : "";
  });
  const c = achou ? undefined : POR_NOME.get(nome.replace(/…$/, "").trim());
  const t = c && valendo(c)[0];
  return t ? `${nova} (${t})` : nova;
}

// ---- guardados no navegador, quando quem embute não cuida disso
const CHAVE = "u2-sheet:atalhos";
export function atalhosGuardados(): AtalhosDoUsuario {
  try {
    return lerAtalhos(JSON.parse(localStorage.getItem(CHAVE) ?? "null"));
  } catch {
    return {}; // sem armazenamento (guia anônima, bloqueio) ou texto estragado
  }
}
export function guardarAtalhos(u: AtalhosDoUsuario): void {
  try {
    if (Object.keys(u).length) localStorage.setItem(CHAVE, JSON.stringify(u));
    else localStorage.removeItem(CHAVE);
  } catch { /* sem armazenamento: vale até fechar a página */ }
}

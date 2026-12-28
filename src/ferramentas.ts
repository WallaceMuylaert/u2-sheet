import type { Forma } from "./formas";
import { ajudaDa, buscarFuncoes, CATEGORIAS, type Categoria } from "./ajudaFuncoes";
import {
  aparar, atingirMeta, celulasComErro, celulasEspeciais, celulasInvalidas, EXPLICACAO_DO_ERRO, FUNCOES_CONSOLIDAR, juntarEmIntervalos, lerIntervalo, linhasDoFiltroAvancado,
  mudancasConsolidar, mudancasSerie, nomesDaSelecao, TIPOS_ESPECIAIS, type FuncaoConsolidar, type OpcoesSerie, type TipoEspecial,
} from "./analise";
import { comandoCorDaAba, corDaAba } from "./abas";
import { botaoSimples, campoDe, comRotulo, cor, criarCaixa, ESTILO_CAMPO, linha, lista, listaDe, marca, nota, texto } from "./caixa";
import { empurrarCelulas, mesclar, type Comando, type Mudanca } from "./edicao";
import { analisar, formulaDeTela, formulaParaTela } from "./formulas";
import { criarAnalise, type AlternarPainel, type FerramentaDeAnalise } from "./ferramentasDados";
import { criarInserir, type FerramentaDeInserir } from "./ferramentasInserir";
import type { AtalhosDoUsuario } from "./atalhos";
import { janelaDeAtalhos } from "./ferramentasAtalhos";
import { criarMacros, type FerramentaDeMacros } from "./ferramentasMacros";
import { criarRevisao, type FerramentaDeRevisao } from "./ferramentasRevisao";
import { dadosDoGrafico, desenharGrafico, graficoDaSelecao } from "./grafico";
import { t as tr } from "./idioma";
import { chave, type Aba, type Comentario, type Controle, type Grafico, type Intervalo, type MacroPropria, type Planilha, type RegraCondicional, type TipoGrafico } from "./model";
import { comandoDefinirNome } from "./nomes";
import type { Alinhamento } from "./objetos";
import { formatarValor, type Regiao } from "./numfmt";
import { Passos } from "./passos";
import { regiaoAtual, type Posicao } from "./selecao";
import { v } from "./tema";
import { indiceParaColuna } from "./xlsx";

/** Comandos com janela das guias Início, Inserir, Dados e Fórmulas. A tela (viewer) entra pela interface `Anfitriao`. */

export type Ferramenta =
  | "inserirCelulas" | "excluirCelulas" | "mesclarAtraves" | "regras" | "irParaEspecial" | "serie"
  | "inserirFuncao" | "verificarErros" | "nomesDaSelecao"
  | "atingirMeta" | "filtroAvancado" | "consolidar" | "circularInvalidos" | "limparCirculos"
  | "graficosRecomendados" | "corDaAba" | "avaliarFormula" | "inspecao" | FerramentaDeAnalise | FerramentaDeInserir | FerramentaDeRevisao | FerramentaDeMacros | "modosDeExibicao" | "salvarComo" | "atalhos";

/** Tipos do Salvar como: os formatos e as duas cópias `.xlsx` com senha. */
export type TipoDeCopia = "xlsx" | "xls" | "xlsb" | "ods" | "csv" | "html" | "senha" | "modificar";

export interface Anfitriao {
  readonly planilha: Planilha | null;
  readonly aba: Aba | null;
  readonly regiao: Regiao;
  readonly ativa: Posicao | null;
  /** Seleção cortada na parte usada da aba. */
  readonly selecao: Intervalo | null;
  executar(c: Comando): void;
  aplicar(rotulo: string, mudancas: Mudanca[]): void;
  trocarRegras(novas: RegraCondicional[]): void;
  avisar(titulo: string, mensagem: string): void;
  escolher(titulo: string, mensagem: string, botoes: string[]): Promise<string | null>;
  /** Nome do arquivo aberto, sem a extensão. */
  readonly nomeDoArquivo: string;
  salvarComo(tipo: TipoDeCopia, nome: string): void;
  mostrar(caixa: HTMLElement): void;
  fechar(caixa: HTMLElement): void;
  selecionar(intervalos: Intervalo[], ativa?: Posicao): void;
  /** Texto que estava sendo digitado (célula ou barra) e onde estava o cursor; sai da edição sem gravar. */
  tirarEdicao(): { texto: string; pos: number } | null;
  editar(texto: string, pos?: number): void;
  gravar(texto: string): void;
  rastrearPrecedentes(): void;
  circular(celulas: Array<[number, number]>): void;
  irPara(aba: Aba, l: number, c: number): void;
  /** Chamado depois de cada mudança ou recálculo (null: para de avisar). */
  aoMudar(f: (() => void) | null): void;
  inserirGrafico(g: Grafico): void;
  inserirImagem(png: Uint8Array, nome: string, lado: number): void;
  /** Gráficos, imagens e formas da aba (painel de seleção), de cima para baixo. */
  readonly objetos: {
    lista(): ItemDeObjeto[];
    /** Marca vários (o primeiro vira o selecionado). */
    marcar(refs: object[]): void;
    identificar(refs: object[], m: { nome?: string; alt?: string; oculto?: boolean }): void;
    /** Alinha os marcados; devolve o motivo se não der. */
    alinhar(como: Alinhamento): string | null;
  };
  /** Formas soltas: WordArt, equação e desenho à mão. */
  readonly formas: {
    /** A forma selecionada (fora de grupo). */
    selecionada(): { forma: Forma; largura: number; altura: number } | null;
    /** Põe uma forma nova no lugar da célula ativa. */
    inserir(largura: number, altura: number, xml: (aba: Aba, r: { x: number; y: number; w: number; h: number }) => string): void;
    /** Troca o XML da selecionada; `tamanho` muda também a caixa. */
    trocar(rotulo: string, f: (xml: string) => string, tamanho?: { w: number; h: number }): void;
    /** Liga a caneta, o marcador ou a borracha; null desliga. */
    desenhar(modo: ModoDeDesenho | null): void;
  };
  /** Macros do U2. */
  readonly macros: {
    gravando(): boolean;
    gravar(m: { nome: string; atalho?: string }, relativas: boolean): void;
    pararDeGravar(): void;
    rodar(nome: string): Promise<void>;
    /** `renomeada`: [de, para], para os botões que a usam acompanharem. */
    trocar(rotulo: string, lista: MacroPropria[], renomeada?: [string, string]): void;
  };
  /** Botões, controles giratórios e barras de rolagem. */
  readonly controles: { selecionado(): Controle | null; inserir(c: Controle): void; trocar(c: Controle, novo: Controle): void };
  /** Atalhos de teclado escolhidos pela pessoa. */
  readonly atalhos: { atuais(): AtalhosDoUsuario; trocar(novos: AtalhosDoUsuario): void };
  /** Modos de exibição personalizados. */
  readonly modos: { adicionar(nome: string): void; mostrar(id: string): void; excluir(id: string): void };
  /** Comenta (ou responde) na célula ativa. */
  comentar(): Promise<void>;
  trocarComentario(aba: Aba, k: string, novo: Comentario | null, rotulo: string): void;
  /** Dicionários do sistema que usa o componente, se ele ligou algum. */
  readonly dicionario?: DicionarioExterno | undefined;
}

export interface ModoDeDesenho {
  tipo: "caneta" | "marcador" | "borracha";
  cor: string;
  /** px */
  espessura: number;
}

export interface ItemDeObjeto {
  ref: object;
  tipo: "imagem" | "grafico" | "forma" | "controle";
  /** Posição na lista do tipo dele (`Aba.imagens`, `Aba.graficos`, `Aba.controles` ou `Preservado.formas`). */
  indice: number;
  nome: string;
  alt: string;
  oculto: boolean;
  marcado: boolean;
}

export interface DicionarioExterno {
  /** Recebe palavras em minúsculas; devolve só as erradas, com sugestões. */
  verificar?: (palavras: string[], idioma: string) => Promise<Record<string, string[]>>;
  sinonimos?: (palavra: string, idioma: string) => Promise<string[]>;
}

export const enderecoDe = (l: number, c: number): string => `${indiceParaColuna(c)}${l + 1}`;
const deIntervalo = (i: Intervalo): string => (i.l1 === i.l2 && i.c1 === i.c2 ? enderecoDe(i.l1, i.c1) : `${enderecoDe(i.l1, i.c1)}:${enderecoDe(i.l2, i.c2)}`);

/** Vários comandos como um só no desfazer. */
export function comandoJunto(rotulo: string, cs: Comando[]): Comando {
  return { rotulo, fazer: () => cs.forEach((c) => c.fazer()), desfazer: () => [...cs].reverse().forEach((c) => c.desfazer()) };
}

export function criarFerramentas(h: Anfitriao): (f: Ferramenta) => void {
  /** Abre uma caixa; `ok` roda no OK (erro lançado aparece na caixa, que continua aberta). */
  const caixa = (titulo: string, conteudo: HTMLElement[], ok: () => (() => void) | void, largura?: string, aoCancelar?: () => void): HTMLElement => {
    const el = criarCaixa(tr(titulo), conteudo, () => {
      const depois = ok();
      h.fechar(el);
      depois?.();
    }, () => {
      h.fechar(el);
      aoCancelar?.();
    });
    if (largura) (el.querySelector("form") as HTMLElement).style.width = largura;
    h.mostrar(el);
    return el;
  };
  let painel: { nome: string; el: HTMLElement; ver: () => void; aoFechar?: (() => void) | undefined } | null = null;
  const fecharPainel = (): void => {
    const aoFechar = painel?.aoFechar;
    painel?.el.remove();
    painel = null;
    h.aoMudar(null);
    aoFechar?.();
  };
  /** Painel solto no canto, refeito a cada mudança. Só um de cada vez; pedir o que está aberto fecha. */
  const alternarPainel: AlternarPainel = Object.assign((nome: string, botoes: HTMLElement[], ver: (corpo: HTMLElement) => void, aoFechar?: () => void): void => {
    const aberto = painel?.nome === nome;
    if (painel) fecharPainel();
    if (aberto) return;
    const el = document.createElement("div");
    el.setAttribute("role", "region");
    el.setAttribute("aria-label", tr(nome));
    Object.assign(el.style, {
      position: "absolute", right: "24px", bottom: "48px", zIndex: "20", width: "460px", maxWidth: "calc(100% - 32px)", maxHeight: "50%", display: "flex", flexDirection: "column", gap: "8px", boxSizing: "border-box",
      padding: "10px", borderRadius: "10px", border: `1px solid ${v("borda")}`, background: v("faixaBg"), color: v("botaoTexto"), boxShadow: "0 8px 24px rgba(0,0,0,.25)", font: "13px system-ui, sans-serif",
    });
    const corpo = document.createElement("div");
    corpo.style.overflow = "auto";
    const titulo = document.createElement("strong");
    titulo.textContent = tr(nome);
    titulo.style.flex = "1";
    el.append(linha(titulo, ...botoes, botaoSimples("Fechar", fecharPainel)), corpo);
    el.addEventListener("keydown", (e) => {
      e.stopPropagation();
      if (e.key === "Escape") fecharPainel();
    });
    painel = { nome, el, ver: () => ver(corpo), aoFechar };
    h.aoMudar(painel.ver);
    painel.ver();
    h.mostrar(el);
  }, { refazer: () => painel?.ver() });
  const erro = (m: string): never => {
    throw new Error(tr(m));
  };
  const lerNumero = (t: string, rotulo: string): number => {
    const s = t.trim().replace(/\s/g, "");
    const n = Number(h.regiao.decimal === "," ? s.replace(/\.(?=\d{3}(\D|$))/g, "").replace(",", ".") : s.replace(/,/g, ""));
    return s && Number.isFinite(n) ? n : erro(`${tr(rotulo)}: ${tr("escreva um número.")}`);
  };
  const lerArea = (t: string, rotulo: string): { aba: Aba; intervalo: Intervalo } => {
    const r = h.planilha && h.aba ? lerIntervalo(h.planilha, h.aba, formulaDeTela(t.trim().replace(/^=/, ""), h.regiao) ?? t) : null;
    return r ?? erro(`${tr(rotulo)}: ${tr("não é um intervalo válido (exemplo: A1:C10).")}`);
  };
  /** A tabela em volta da célula ativa, ou a seleção se ela tiver mais de uma célula. */
  const areaDeDados = (): Intervalo | null => {
    const { aba, ativa, selecao: r } = h;
    if (!aba || !ativa || !r) return null;
    return r.l1 === r.l2 && r.c1 === r.c2 ? regiaoAtual(aba, ativa) : r;
  };

  // ---------------------------------------------------------------- Início

  const celulas = (inserir: boolean): void => {
    const { planilha: p, aba, selecao: r } = h;
    if (!p || !aba || !r) return;
    const s = listaDe("Mover", inserir ? [["direita", "As células para a direita"], ["baixo", "As células para baixo"]] : [["esquerda", "As células para a esquerda"], ["cima", "As células para cima"]], inserir ? "baixo" : "cima");
    caixa(inserir ? "Inserir células" : "Excluir células", [nota("Só as colunas (ou linhas) da seleção andam; o resto fica no lugar."), s.el], () => {
      const c = empurrarCelulas(p, aba, r, s.campo.value as "direita");
      if (typeof c === "string") return erro(c);
      return () => h.executar(c);
    });
  };

  const mesclarAtraves = (): void => {
    const { aba, selecao: r } = h;
    if (!aba || !r || r.c1 === r.c2) return h.avisar("Mesclar através", "Selecione duas colunas ou mais.");
    h.executar(comandoJunto("Mesclar através", Array.from({ length: r.l2 - r.l1 + 1 }, (_, i) => mesclar(aba, { ...r, l1: r.l1 + i, l2: r.l1 + i }))));
  };

  const irParaEspecial = (): void => {
    const { aba, ativa, selecao: r } = h;
    if (!aba || !ativa || !r) return;
    const s = listaDe("Selecionar", TIPOS_ESPECIAIS, "constantes");
    caixa("Ir para especial", [nota("Procura na seleção; com uma célula só, na aba toda."), s.el], () => {
      const tipo = s.campo.value as TipoEspecial;
      const uma = r.l1 === r.l2 && r.c1 === r.c2;
      const onde = !uma ? r : tipo.startsWith("diferencas") ? regiaoAtual(aba, ativa) : { l1: 0, c1: 0, l2: Math.max(0, aba.linhas - 1), c2: Math.max(0, aba.colunas - 1) };
      const achadas = juntarEmIntervalos(celulasEspeciais(aba, onde, tipo, ativa));
      if (!achadas.length) return erro("Nenhuma célula encontrada.");
      if (achadas.length > 5000) return erro("Há grupos demais para selecionar. Escolha uma área menor.");
      return () => h.selecionar(achadas);
    });
  };

  const serie = (): void => {
    const { planilha: p, aba, selecao: r } = h;
    if (!p || !aba || !r) return;
    const sentido = listaDe("Série em", [["colunas", "Colunas"], ["linhas", "Linhas"]], r.c2 - r.c1 > r.l2 - r.l1 ? "linhas" : "colunas");
    const tipo = listaDe("Tipo", [["linear", "Linear (soma)"], ["crescimento", "Crescimento (multiplica)"], ["dia", "Data: dia"], ["diaUtil", "Data: dia útil"], ["mes", "Data: mês"], ["ano", "Data: ano"]], "linear");
    const inc = campoDe("Incremento", "1");
    const lim = campoDe("Limite", "", tr("opcional"));
    caixa("Série", [nota("Começa pelo número (ou data) da primeira célula."), linha(sentido.el, tipo.el), linha(inc.el, lim.el)], () => {
      const data = tipo.campo.value.startsWith("d") || tipo.campo.value === "mes" || tipo.campo.value === "ano";
      const limite = lim.campo.value.trim();
      const doTexto = (t: string): number => {
        const d = data ? /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(t) : null;
        return d ? Math.round(Date.UTC(+d[3]!, +d[2]! - 1, +d[1]!) / 86_400_000) + 25569 : lerNumero(t, "Limite");
      };
      const o: OpcoesSerie = { sentido: sentido.campo.value as "linhas", tipo: tipo.campo.value as "linear", incremento: lerNumero(inc.campo.value, "Incremento"), limite: limite ? doTexto(limite) : undefined };
      if (o.incremento === 0 && o.tipo !== "crescimento") return erro("O incremento não pode ser zero.");
      const m = mudancasSerie(p, aba, r, o, h.regiao);
      if (!m.length) return erro("Nada a preencher: a primeira célula precisa ter um número, e a seleção mais de uma célula (ou um limite).");
      return () => h.aplicar("Série", m);
    });
  };

  // ---------------------------------------------------------------- regras da formatação condicional

  const nomeDaRegra = (r: RegraCondicional): string => {
    const f = (r.formulas ?? []).map((x) => formulaParaTela(x, h.regiao));
    const ops: Record<string, string> = { greaterThan: ">", lessThan: "<", greaterThanOrEqual: "≥", lessThanOrEqual: "≤", equal: "=", notEqual: "≠" };
    if (r.tipo === "cellIs") return r.operador === "between" || r.operador === "notBetween" ? `${tr(r.operador === "between" ? "Entre" : "Fora de")} ${f[0]} – ${f[1]}` : `${tr("Valor da célula")} ${ops[r.operador ?? ""] ?? ""} ${f[0] ?? ""}`;
    if (r.tipo === "expression") return `${tr("Fórmula")}: =${f[0] ?? ""}`;
    if (r.tipo === "top10") return `${r.rank ?? 10}${r.percentual ? "%" : ""} ${tr(r.inferior ? "menores" : "maiores")}`;
    if (r.tipo === "aboveAverage") return tr(r.acima === false ? "Abaixo da média" : "Acima da média");
    const nomes: Record<string, string> = { colorScale: "Escala de cores", dataBar: "Barras de dados", iconSet: "Conjunto de ícones", duplicateValues: "Valores duplicados", uniqueValues: "Valores únicos", containsBlanks: "Em branco", notContainsBlanks: "Preenchidas", containsErrors: "Erros", notContainsErrors: "Sem erros", timePeriod: "Data" };
    const textos: Record<string, string> = { containsText: "Contém", notContainsText: "Não contém", beginsWith: "Começa com", endsWith: "Termina com" };
    return textos[r.tipo] ? `${tr(textos[r.tipo]!)} "${r.texto ?? ""}"` : tr(nomes[r.tipo] ?? r.tipo);
  };

  const regras = (): void => {
    const aba = h.aba;
    if (!aba) return;
    const atuais = [...(aba.condicionais ?? [])].sort((a, b) => a.prioridade - b.prioridade);
    if (!atuais.length) return h.avisar("Gerenciar regras", "Esta aba não tem regras de formatação condicional.");
    type Item = { r: RegraCondicional; onde: HTMLInputElement; para: HTMLInputElement; formulas: HTMLInputElement[]; el: HTMLElement };
    const itens: Item[] = [];
    const quadro = document.createElement("div");
    Object.assign(quadro.style, { display: "flex", flexDirection: "column", gap: "6px", maxHeight: "50vh", overflow: "auto" });
    const pintar = (): void => quadro.replaceChildren(...itens.map((x) => x.el));
    const mini = (t: string, titulo: string, f: () => void): HTMLButtonElement => {
      const b = Object.assign(document.createElement("button"), { type: "button", textContent: t, title: tr(titulo) });
      b.setAttribute("aria-label", tr(titulo));
      Object.assign(b.style, ESTILO_CAMPO, { cursor: "pointer", padding: "2px 7px" });
      b.addEventListener("click", f);
      return b;
    };
    for (const r of atuais) {
      const el = document.createElement("div");
      el.dataset.u2Regra = "";
      Object.assign(el.style, { display: "flex", flexDirection: "column", gap: "4px", padding: "6px", border: ESTILO_CAMPO.border, borderRadius: "6px" });
      const amostra = Object.assign(document.createElement("span"), { textContent: "AaBb" });
      Object.assign(amostra.style, { padding: "1px 8px", borderRadius: "4px", background: r.estilo?.fundo ?? (r.cores?.length ? (r.cores.length > 1 ? `linear-gradient(90deg, ${r.cores.join(",")})` : r.cores[0]!) : "transparent"), color: r.estilo?.cor ?? "inherit", fontWeight: r.estilo?.negrito ? "700" : "400" });
      const onde = campoDe("Aplica-se a", r.intervalos.map(deIntervalo).join("; "));
      const para = marca("Parar se verdadeira", !!r.pararSeVerdadeiro);
      const editaveis = r.tipo === "cellIs" || r.tipo === "expression" ? (r.formulas ?? []) : [];
      const formulas = editaveis.map((f, i) => campoDe(i ? "e" : r.tipo === "expression" ? "Fórmula" : "Valor", `=${formulaParaTela(f, h.regiao)}`));
      const item: Item = { r, onde: onde.campo, para: para.campo, formulas: formulas.map((x) => x.campo), el };
      const mover = (d: number): void => {
        const i = itens.indexOf(item);
        if (i + d < 0 || i + d >= itens.length) return;
        itens.splice(i + d, 0, ...itens.splice(i, 1));
        pintar();
      };
      const nome = Object.assign(document.createElement("strong"), { textContent: nomeDaRegra(r) });
      Object.assign(nome.style, { flex: "1", fontWeight: "600" });
      el.append(linha(amostra, nome, mini("↑", "Subir a regra", () => mover(-1)), mini("↓", "Descer a regra", () => mover(1)), mini("✕", "Excluir a regra", () => {
        itens.splice(itens.indexOf(item), 1);
        pintar();
      })), ...(formulas.length ? [linha(...formulas.map((x) => x.el))] : []), linha(onde.el, para.el));
      itens.push(item);
    }
    pintar();
    caixa("Gerenciar regras", [nota("A de cima vale primeiro."), quadro], () => {
      const novas = itens.map(({ r, onde, para, formulas }, i): RegraCondicional => {
        const intervalos = onde.value.split(/[;,\s]+/).filter(Boolean).map((t) => lerArea(t, "Aplica-se a").intervalo);
        if (!intervalos.length) erro("Escreva onde cada regra se aplica.");
        const { pararSeVerdadeiro: _, ...resto } = r;
        const fs = formulas.map((c) => {
          const f = formulaDeTela(c.value.trim().replace(/^=/, ""), h.regiao);
          try {
            analisar(f ?? "");
          } catch {
            erro(`${tr("A fórmula não é válida:")} ${c.value}`);
          }
          return f!;
        });
        return { ...resto, intervalos, prioridade: i + 1, ...(para.checked ? { pararSeVerdadeiro: true } : {}), ...(fs.length ? { formulas: fs } : {}) };
      });
      return () => h.trocarRegras(novas);
    }, "560px");
  };

  // ---------------------------------------------------------------- Fórmulas

  const inserirFuncao = (): void => {
    if (!h.aba || !h.ativa) return;
    const emEdicao = h.tirarEdicao();
    const naTela = (n: string): string => formulaParaTela(`${n}()`, h.regiao).replace(/\(\)$/, "");
    const busca = campoDe("Procurar", "", tr("nome ou o que ela faz"));
    const cat = listaDe("Categoria", [["", "Todas"], ...CATEGORIAS.map((c): [string, string] => [c, c])], "");
    const sel = document.createElement("select");
    sel.size = 8;
    sel.setAttribute("aria-label", tr("Funções"));
    Object.assign(sel.style, ESTILO_CAMPO, { width: "100%", minHeight: "150px" });
    const sintaxe = document.createElement("strong");
    const oQue = document.createElement("div");
    oQue.setAttribute("aria-live", "polite");
    const args = document.createElement("div");
    Object.assign(args.style, { display: "flex", flexDirection: "column", gap: "4px" });
    let campos: HTMLInputElement[] = [];
    const sep = h.regiao.decimal === "," ? ";" : ",";
    const detalhar = (): void => {
      const a = ajudaDa(sel.value);
      const nomes = a.argumentos.map((x) => (x.repete ? `${x.nome}…` : x.opcional ? `[${x.nome}]` : x.nome));
      sintaxe.textContent = sel.value ? `${naTela(sel.value)}(${nomes.join(`${sep} `)})` : "";
      oQue.textContent = sel.value ? a.descricao || tr("Sem explicação para esta função ainda. Ela funciona como no Excel.") : tr("Nenhuma função encontrada.");
      campos = [];
      args.replaceChildren(...a.argumentos.map((x) => {
        const c = campoDe(x.nome, "", x.opcional ? tr("opcional") : "");
        campos.push(c.campo);
        return c.el;
      }));
    };
    const listar = (): void => {
      sel.replaceChildren(...buscarFuncoes(busca.campo.value, cat.campo.value as Categoria | "", naTela).map((n) => new Option(naTela(n), n)));
      sel.selectedIndex = 0;
      detalhar();
    };
    busca.campo.addEventListener("input", listar);
    busca.campo.addEventListener("keydown", (e) => {
      if (e.key !== "ArrowDown" && e.key !== "ArrowUp") return;
      e.preventDefault();
      sel.selectedIndex = Math.max(0, Math.min(sel.options.length - 1, sel.selectedIndex + (e.key === "ArrowDown" ? 1 : -1)));
      detalhar();
    });
    cat.campo.addEventListener("change", listar);
    sel.addEventListener("change", detalhar);
    listar();
    const el = caixa("Inserir função", [linha(busca.el, cat.el), sel, sintaxe, oQue, args], () => {
      if (!sel.value) return erro("Escolha uma função.");
      const valores = campos.map((c) => c.value.trim());
      while (valores.length && !valores.at(-1)) valores.pop();
      const obrigatorios = ajudaDa(sel.value).argumentos.filter((x) => !x.opcional).length;
      const completa = campos.length ? valores.length >= obrigatorios && valores.slice(0, obrigatorios).every(Boolean) : ajudaDa(sel.value).descricao !== "";
      const chamada = `${naTela(sel.value)}(${valores.join(sep)}`;
      if (completa && !emEdicao) {
        const f = `=${chamada})`;
        try {
          analisar(formulaDeTela(f.slice(1), h.regiao) ?? "");
        } catch {
          return erro("Há um argumento que não dá para entender. Textos vão entre aspas.");
        }
        return () => h.gravar(f);
      }
      const antes = emEdicao ? emEdicao.texto.slice(0, emEdicao.pos) || "=" : "=";
      const resto = emEdicao ? emEdicao.texto.slice(emEdicao.pos) : "";
      const meio = completa ? `${chamada})` : chamada;
      return () => h.editar(antes + meio + (completa || !resto ? resto : `)${resto}`), antes.length + meio.length);
    }, "480px", () => {
      if (emEdicao) h.editar(emEdicao.texto, emEdicao.pos);
    });
    (el.querySelector("input") as HTMLInputElement).focus();
  };

  const verificarErros = (): void => {
    const aba = h.aba;
    if (!aba) return;
    const erros = celulasComErro(aba);
    if (!erros.length) return h.avisar("Verificação de erros", "Nenhum erro encontrado nesta aba.");
    const sel = document.createElement("select");
    sel.size = Math.min(8, Math.max(3, erros.length));
    sel.setAttribute("aria-label", tr("Erros"));
    Object.assign(sel.style, ESTILO_CAMPO, { width: "100%" });
    sel.append(...erros.slice(0, 1000).map((e, i) => new Option(`${enderecoDe(e.l, e.c)}   ${aba.celulas.get(chave(e.l, e.c))?.texto ?? e.codigo}`, String(i))));
    const formula = document.createElement("code");
    formula.style.wordBreak = "break-all";
    const porque = document.createElement("div");
    porque.setAttribute("aria-live", "polite");
    const ver = (): void => {
      const e = erros[Number(sel.value)]!;
      const f = aba.celulas.get(chave(e.l, e.c))?.formula;
      formula.textContent = f === undefined ? "" : `=${formulaParaTela(f, h.regiao)}`;
      porque.textContent = tr(EXPLICACAO_DO_ERRO[e.codigo] ?? "A fórmula deu erro.");
      h.selecionar([{ l1: e.l, c1: e.c, l2: e.l, c2: e.c }]);
    };
    sel.addEventListener("change", ver);
    const setas = marca("Mostrar de onde vêm os dados (setas)", false);
    sel.selectedIndex = 0;
    caixa("Verificação de erros", [nota(erros.length === 1 ? "1 erro nesta aba" : `${erros.length} erros nesta aba`), sel, formula, porque, setas.el], () => () => {
      if (setas.campo.checked) h.rastrearPrecedentes();
    });
    ver();
    sel.focus();
  };

  const avaliarFormula = (): void => {
    const { planilha: p, aba, ativa } = h;
    if (!p || !aba || !ativa) return;
    const f = aba.celulas.get(chave(ativa.l, ativa.c))?.formula;
    if (f === undefined) return h.avisar("Avaliar fórmula", "Selecione uma célula com fórmula.");
    const passos = new Passos(p, p.abas.indexOf(aba), ativa.l, ativa.c, f, h.regiao);
    const quadro = document.createElement("div");
    quadro.setAttribute("aria-live", "polite");
    quadro.setAttribute("aria-label", tr("Fórmula em avaliação"));
    Object.assign(quadro.style, ESTILO_CAMPO, { font: "14px Consolas, monospace", minHeight: "64px", maxHeight: "200px", overflow: "auto", wordBreak: "break-word", padding: "8px" });
    const aviso = nota("");
    const passo = botaoSimples("Avaliar", () => {
      try {
        if (passos.acabou) passos.reiniciar();
        else passos.avancar();
        ver();
      } catch {
        aviso.textContent = tr("O U2 não calcula esta parte da fórmula.");
      }
    });
    const ver = (): void => {
      const x = passos.texto;
      const alvo = document.createElement("u");
      alvo.textContent = x.alvo;
      alvo.style.fontWeight = "600";
      quadro.replaceChildren(passos.acabou ? "" : "=", x.antes, alvo, x.depois);
      passo.textContent = tr(passos.acabou ? "Reiniciar" : "Avaliar");
      aviso.textContent = tr(passos.acabou ? "Este é o resultado." : "O próximo passo resolve a parte sublinhada.");
    };
    ver();
    caixa("Avaliar fórmula", [nota(`${aba.nome}!${enderecoDe(ativa.l, ativa.c)}`), quadro, aviso, linha(passo)], () => undefined, "480px");
    passo.focus();
  };

  // ---- janela de inspeção: fica aberta enquanto se trabalha

  const inspecao = (): void => {
    const ver = (corpo: HTMLElement): void => {
      const p = h.planilha;
      const itens = p?.inspecao ?? [];
      if (!p || !itens.length) {
        corpo.replaceChildren(nota("Selecione células e use Adicionar para acompanhar o valor delas daqui."));
        return;
      }
      const tabela = document.createElement("table");
      Object.assign(tabela.style, { width: "100%", borderCollapse: "collapse" });
      const fila = (tag: "th" | "td", textos: string[]): HTMLTableRowElement => {
        const f = document.createElement("tr");
        for (const t of textos) {
          const c = document.createElement(tag);
          c.textContent = t;
          Object.assign(c.style, { textAlign: "left", padding: "4px 6px", borderBottom: `1px solid ${v("borda")}`, maxWidth: "150px", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" });
          f.append(c);
        }
        return f;
      };
      tabela.append(fila("th", [tr("Célula"), tr("Valor"), tr("Fórmula"), ""]));
      for (const it of itens) {
        const onde = p.abas[0] ? lerIntervalo(p, p.abas[0], it.ref) : null;
        const cel = onde?.aba.celulas.get(chave(onde.intervalo.l1, onde.intervalo.c1));
        const f = fila("td", [onde ? `${onde.aba.nome}!${enderecoDe(onde.intervalo.l1, onde.intervalo.c1)}` : "#REF!", cel?.texto ?? "", cel?.formula === undefined ? "" : `=${formulaParaTela(cel.formula, h.regiao)}`, ""]);
        const tirar = botaoSimples("Tirar", () => {
          p.inspecao = itens.filter((x) => x !== it);
          alternarPainel.refazer();
        });
        f.lastElementChild!.append(tirar);
        if (onde) {
          const ir = document.createElement("button");
          ir.type = "button";
          ir.textContent = f.cells[0]!.textContent;
          ir.title = tr("Ir para a célula");
          Object.assign(ir.style, { border: "none", background: "transparent", color: v("selecao"), cursor: "pointer", font: "inherit", padding: "0", textDecoration: "underline" });
          ir.addEventListener("click", () => h.irPara(onde.aba, onde.intervalo.l1, onde.intervalo.c1));
          f.cells[0]!.replaceChildren(ir);
        }
        tabela.append(f);
      }
      corpo.replaceChildren(tabela);
    };
    const adicionar = botaoSimples("Adicionar seleção", () => {
      const { planilha: p, aba, selecao: r } = h;
      if (!p || !aba || !r) return;
      const novas: Array<{ nome: string; ref: string }> = [];
      const ja = new Set((p.inspecao ?? []).map((x) => x.ref));
      for (let l = r.l1; l <= r.l2 && novas.length < 200; l++) {
        for (let c = r.c1; c <= r.c2 && novas.length < 200; c++) {
          const ref = `'${aba.nome.replace(/'/g, "''")}'!$${indiceParaColuna(c)}$${l + 1}`;
          if (!ja.has(ref)) novas.push({ nome: "", ref });
        }
      }
      p.inspecao = [...(p.inspecao ?? []), ...novas];
      alternarPainel.refazer();
    });
    alternarPainel("Janela de inspeção", [adicionar], ver);
  };

  const corAba = (): void => {
    const { planilha: p, aba } = h;
    if (!p || !aba) return;
    const atual = corDaAba(p, aba);
    const c = cor(atual ?? "#1F4E9E", tr("Cor da aba"));
    const sem = marca("Sem cor", false);
    c.addEventListener("input", () => (sem.campo.checked = false));
    const prontas = linha(...["#C00000", "#FF0000", "#FFC000", "#FFFF00", "#92D050", "#00B050", "#00B0F0", "#0070C0", "#7030A0", "#7F7F7F"].map((x) => {
      const b = document.createElement("button");
      b.type = "button";
      b.title = x;
      b.setAttribute("aria-label", x);
      Object.assign(b.style, { width: "24px", height: "24px", borderRadius: "5px", border: `1px solid ${v("borda")}`, background: x, cursor: "pointer" });
      b.addEventListener("click", () => {
        c.value = x.toLowerCase();
        sem.campo.checked = false;
      });
      return b;
    }));
    caixa("Cor da aba", [nota(aba.nome), prontas, comRotulo(tr("Outra cor"), c), sem.el], () => () => h.executar(comandoCorDaAba(aba, sem.campo.checked ? null : c.value)));
  };

  const criarNomes = (): void => {
    const { planilha: p, aba, selecao } = h;
    if (!p || !aba || !selecao) return;
    const r = areaDeDados()!;
    const txt = (l: number, c: number): boolean => typeof aba.celulas.get(chave(l, c))?.valor === "string";
    const cima = marca("Linha de cima", r.l2 > r.l1 && txt(r.l1, r.c2));
    const esq = marca("Coluna da esquerda", r.c2 > r.c1 && txt(r.l2, r.c1));
    const baixo = marca("Linha de baixo", false);
    const dir = marca("Coluna da direita", false);
    caixa("Criar nomes da seleção", [nota("Usa os rótulos como nome das células ao lado. Rótulos em:"), linha(cima.el, esq.el, baixo.el, dir.el), nota(deIntervalo(r))], () => {
      const nomes = nomesDaSelecao(aba, r, { cima: cima.campo.checked, esquerda: esq.campo.checked, baixo: baixo.campo.checked, direita: dir.campo.checked });
      if (!nomes.length) return erro("Nenhum rótulo de texto encontrado onde você marcou.");
      const ja = nomes.filter((n) => p.nomes?.some((x) => x.nome.toLowerCase() === n.nome.toLowerCase()));
      return () => {
        const criar = (): void => h.executar(comandoJunto("Criar nomes da seleção", nomes.map((n) => comandoDefinirNome(p, n.nome, n.ref))));
        if (!ja.length) return criar();
        void h.escolher("Criar nomes da seleção", `${tr("Estes nomes já existem:")} ${ja.map((x) => x.nome).join(", ")}`, ["Substituir", "Cancelar"]).then((x) => x === "Substituir" && criar());
      };
    });
  };

  // ---------------------------------------------------------------- Dados

  const meta = (): void => {
    const { planilha: p, aba, ativa } = h;
    if (!p || !aba || !ativa) return;
    const temFormula = aba.celulas.get(chave(ativa.l, ativa.c))?.formula !== undefined;
    const obj = campoDe("Célula com a fórmula", temFormula ? enderecoDe(ativa.l, ativa.c) : "");
    const para = campoDe("Valor desejado", "");
    const varia = campoDe("Mudando a célula", "");
    caixa("Atingir meta", [nota("Acha o valor de uma célula que faz a fórmula dar o resultado que você quer."), obj.el, para.el, varia.el], () => {
      const uma = (c: HTMLInputElement, rotulo: string): string => {
        const a = lerArea(c.value, rotulo);
        if (a.aba !== aba) return erro("As duas células precisam estar nesta aba.");
        return chave(a.intervalo.l1, a.intervalo.c1);
      };
      const k = uma(obj.campo, "Célula com a fórmula");
      const alvo = lerNumero(para.campo.value, "Valor desejado");
      const kv = uma(varia.campo, "Mudando a célula");
      if (aba.celulas.get(k)?.formula === undefined) return erro("A primeira célula precisa ter uma fórmula.");
      if (aba.celulas.get(kv)?.formula !== undefined) return erro("A célula que muda não pode ter fórmula.");
      const r = atingirMeta(p, aba, k, alvo, kv, h.regiao);
      const antes = aba.celulas.get(kv);
      const est = antes?.estilo ?? 0;
      const fmt = p.estilos[est]?.formato ?? "General";
      const n = (x: number): string => formatarValor(Number(x.toPrecision(10)), "General", h.regiao);
      if (!r.achou) return erro(`${tr("Não achei um valor que dê esse resultado. O mais perto foi")} ${n(r.valor)}.`);
      return () => void h.escolher("Atingir meta", `${tr("Achei:")} ${varia.campo.value.trim().toUpperCase()} = ${n(r.x)}\n${tr("A fórmula dá")} ${n(r.valor)}.`, ["Aplicar", "Cancelar"]).then((x) => {
        if (x === "Aplicar") h.aplicar("Atingir meta", [{ aba, chave: kv, antes, depois: { valor: r.x, texto: formatarValor(r.x, fmt, h.regiao), estilo: est } }]);
      });
    });
  };

  const filtroAvancado = (): void => {
    const { planilha: p, aba } = h;
    const area = areaDeDados();
    if (!p || !aba || !area) return;
    const acao = listaDe("Ação", [["aqui", "Filtrar a lista no local"], ["copiar", "Copiar para outro lugar"], ["limpar", "Mostrar todas as linhas da lista"]], "aqui");
    const li = campoDe("Lista", deIntervalo(area));
    const cr = campoDe("Critérios", "", "F1:G3");
    const de = campoDe("Copiar para", "", "J1");
    const un = marca("Só registros sem repetição", false);
    const ver = (): void => {
      de.el.style.display = acao.campo.value === "copiar" ? "flex" : "none";
      cr.el.style.display = un.el.style.display = acao.campo.value === "limpar" ? "none" : "flex";
    };
    acao.campo.addEventListener("change", ver);
    ver();
    caixa("Filtro avançado", [nota("Os critérios têm os títulos da lista em cima e as condições embaixo (>10, Rio…). Na mesma linha valem juntas; em linhas diferentes, uma ou outra."), acao.el, li.el, cr.el, de.el, un.el], () => {
      const l = lerArea(li.campo.value, "Lista");
      const i = aparar(l.aba, l.intervalo);
      const todas = Array.from({ length: Math.max(0, i.l2 - i.l1) }, (_, k) => i.l1 + 1 + k);
      const esconder = (rotulo: string, visiveis: Set<number>) => (): void => {
        const antes = new Set(l.aba.ocultaLinhas);
        const depois = new Set(antes);
        for (const k of todas) visiveis.has(k) ? depois.delete(k) : depois.add(k);
        h.executar({ rotulo, fazer: () => void (l.aba.ocultaLinhas = new Set(depois)), desfazer: () => void (l.aba.ocultaLinhas = new Set(antes)) });
      };
      if (acao.campo.value !== "copiar" && l.aba !== aba) return erro("A lista precisa estar nesta aba.");
      if (acao.campo.value === "limpar") return esconder("Mostrar todas", new Set(todas));
      const semCriterio = !cr.campo.value.trim();
      if (semCriterio && !un.campo.checked) return erro("Diga onde estão os critérios, ou marque só registros sem repetição.");
      const c = semCriterio ? { aba: l.aba, intervalo: { ...i, l2: i.l1 } } : lerArea(cr.campo.value, "Critérios");
      const res = linhasDoFiltroAvancado(l, c, un.campo.checked);
      if (res.desconhecido !== undefined) return erro(`${tr("O título do critério não existe na lista:")} ${res.desconhecido}`);
      if (acao.campo.value === "aqui") return esconder("Filtro avançado", new Set(res.linhas));
      const d = lerArea(de.campo.value, "Copiar para");
      const m: Mudanca[] = [];
      const linhas = [i.l1, ...res.linhas];
      if (d.intervalo.l1 + linhas.length > 1_048_576 || d.intervalo.c1 + i.c2 - i.c1 >= 16_384) return erro("O resultado não cabe a partir dessa célula.");
      let ocupadas = 0;
      linhas.forEach((lo, a) => {
        for (let co = i.c1; co <= i.c2; co++) {
          const k = chave(d.intervalo.l1 + a, d.intervalo.c1 + co - i.c1);
          const antes = d.aba.celulas.get(k);
          const o = l.aba.celulas.get(chave(lo, co));
          if (!o && !antes) continue;
          if (antes && (antes.valor !== null || antes.formula !== undefined)) ocupadas++;
          m.push({ aba: d.aba, chave: k, antes, depois: o && { valor: o.valor, texto: o.texto, estilo: o.estilo, ...(o.erro ? { erro: true } : {}) } });
        }
      });
      return () => {
        const ir = (): void => h.aplicar("Filtro avançado", m);
        if (!ocupadas) return ir();
        void h.escolher("Filtro avançado", "Já há dados no lugar do resultado. Substituir?", ["Substituir", "Cancelar"]).then((x) => x === "Substituir" && ir());
      };
    });
  };

  const consolidar = (): void => {
    const { planilha: p, aba, ativa } = h;
    if (!p || !aba || !ativa) return;
    const f = listaDe("Cálculo", FUNCOES_CONSOLIDAR, "SUM");
    const refs = document.createElement("textarea");
    refs.rows = 4;
    refs.placeholder = "Jan!A1:C10\nFev!A1:C10";
    refs.setAttribute("aria-label", tr("Intervalos"));
    Object.assign(refs.style, ESTILO_CAMPO, { resize: "vertical" });
    const cima = marca("Rótulos na linha de cima", true);
    const esq = marca("Rótulos na coluna da esquerda", true);
    caixa("Consolidar", [nota(`${tr("O resultado começa em")} ${enderecoDe(ativa.l, ativa.c)}. ${tr("Um intervalo por linha:")}`), refs, f.el, linha(cima.el, esq.el)], () => {
      const fontes = refs.value.split("\n").map((x) => x.trim()).filter(Boolean).map((x) => lerArea(x, x));
      if (!fontes.length) return erro("Escreva pelo menos um intervalo.");
      const m = mudancasConsolidar(p, { aba, ...ativa }, fontes, { funcao: f.campo.value as FuncaoConsolidar, linhaDeCima: cima.campo.checked, colunaDaEsquerda: esq.campo.checked }, h.regiao);
      if (!m.length) return erro("Nada para juntar nesses intervalos.");
      const dentro = (k: string, x: { aba: Aba; intervalo: Intervalo }): boolean => {
        const [l, c] = k.split(",").map(Number) as [number, number];
        const i = x.intervalo;
        return x.aba === aba && l >= i.l1 && l <= i.l2 && c >= i.c1 && c <= i.c2;
      };
      if (m.some((x) => fontes.some((y) => dentro(x.chave, y)))) return erro("O resultado cairia em cima dos dados de origem. Escolha outra célula antes de abrir esta janela.");
      const ocupadas = m.some((x) => x.antes && (x.antes.valor !== null || x.antes.formula !== undefined));
      return () => {
        const ir = (): void => h.aplicar("Consolidar", m);
        if (!ocupadas) return ir();
        void h.escolher("Consolidar", "Já há dados no lugar do resultado. Substituir?", ["Substituir", "Cancelar"]).then((x) => x === "Substituir" && ir());
      };
    });
  };

  const circular = (): void => {
    const { planilha: p, aba } = h;
    if (!p || !aba) return;
    const achadas = celulasInvalidas(p, p.abas.indexOf(aba), h.regiao);
    h.circular(achadas);
    if (!achadas.length) h.avisar("Circular dados inválidos", aba.validacoes?.length ? "Todos os dados estão dentro das regras de validação." : "Esta aba não tem validação de dados.");
  };

  // ---------------------------------------------------------------- Inserir

  const graficosRecomendados = (): void => {
    const { planilha: p, aba } = h;
    const area = areaDeDados();
    if (!p || !aba || !area) return;
    const opcoes = recomendar(p, aba, area);
    if (!opcoes.length) return h.avisar("Gráficos recomendados", "Selecione os dados com pelo menos uma coluna de números.");
    let escolhido = 0;
    const grade = document.createElement("div");
    grade.setAttribute("role", "listbox");
    grade.setAttribute("aria-label", tr("Gráficos recomendados"));
    Object.assign(grade.style, { display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(170px, 1fr))", gap: "8px", maxHeight: "60vh", overflow: "auto" });
    const botoes = opcoes.map((o, i) => {
      const b = Object.assign(document.createElement("button"), { type: "button" });
      b.setAttribute("role", "option");
      Object.assign(b.style, ESTILO_CAMPO, { cursor: "pointer", padding: "6px", display: "flex", flexDirection: "column", gap: "4px", alignItems: "center" });
      const tela = document.createElement("canvas");
      [tela.width, tela.height] = [480, 300];
      Object.assign(tela.style, { width: "100%", borderRadius: "4px" });
      const ctx = tela.getContext("2d");
      const fmt = (n: number): string => String(Math.round(n * 100) / 100).replace(".", h.regiao.decimal);
      if (ctx) desenharGrafico(ctx, o.g, dadosDoGrafico(p, p.abas.indexOf(aba), o.g), { x: 0, y: 0, w: 480, h: 300 }, { fundo: "#ffffff", texto: "#222222", grade: "#dddddd", borda: "#cccccc" }, fmt);
      const nome = Object.assign(document.createElement("strong"), { textContent: tr(o.nome) });
      const porque = Object.assign(document.createElement("small"), { textContent: tr(o.porque) });
      b.append(tela, nome, porque);
      b.addEventListener("click", () => marcar(i));
      return b;
    });
    const marcar = (i: number): void => {
      escolhido = i;
      botoes.forEach((b, k) => {
        b.setAttribute("aria-selected", String(k === i));
        b.style.outline = k === i ? "2px solid #107c41" : "none";
      });
    };
    marcar(0);
    grade.append(...botoes);
    caixa("Gráficos recomendados", [grade], () => () => h.inserirGrafico(opcoes[escolhido]!.g), "600px");
    botoes[0]!.focus();
  };

  const salvarComo = (): void => {
    const nome = texto(h.nomeDoArquivo);
    const xlsx = h.planilha?.macros ? ".xlsm" : ".xlsx";
    const tipos: Array<[TipoDeCopia, string]> = [
      ["xlsx", `Pasta de trabalho (${xlsx})`], ["xls", "Formato antigo, 97–2003 (.xls)"], ["xlsb", "Pasta de trabalho binária (.xlsb)"], ["ods", "OpenDocument (.ods)"],
      ["csv", "Texto separado (.csv, só esta aba)"], ["html", "Página da Web (.html)"], ["senha", "Com senha para abrir (.xlsx)"], ["modificar", `Com senha para modificar (${xlsx})`],
    ];
    const tipo = lista(tipos.map(([val, rotulo]) => [val, tr(rotulo)]), "xlsx");
    caixa("Salvar como", [comRotulo("Nome do arquivo", nome), comRotulo("Tipo", tipo)], () => {
      // tira a extensão conhecida que a pessoa digitou e o que o sistema não aceita em nome de arquivo
      const limpo = nome.value.replace(/\.(xlsx|xlsm|xlsb|xls|ods|csv|html?)$/i, "").replace(/[\\/:*?"<>|\u0000-\u001f]/g, "").trim();
      if (!limpo) return erro("Escreva um nome para o arquivo.");
      return () => h.salvarComo(tipo.value as TipoDeCopia, limpo);
    });
    nome.select();
  };

  const modosDeExibicao = (): void => {
    const p = h.planilha;
    if (!p) return;
    const vistas = p.vistas ?? [];
    let el: HTMLElement | null = null;
    const fecharE = (f: () => void) => (): void => {
      if (el) h.fechar(el);
      f();
    };
    const nome = campoDe("Nome do modo novo", "");
    const itens = vistas.map((x) => {
      const rotulo = document.createElement("span");
      rotulo.textContent = x.nome;
      rotulo.style.flex = "1";
      return linha(rotulo, botaoSimples("Mostrar", fecharE(() => h.modos.mostrar(x.id))), botaoSimples("Excluir", fecharE(() => h.modos.excluir(x.id))));
    });
    el = caixa("Modos de exibição", [
      nota("Um modo guarda o zoom, a grade, os cabeçalhos, os painéis congelados, o filtro e as linhas e colunas ocultas de todas as abas."),
      ...(itens.length ? itens : [nota("Nenhum modo ainda.")]), nome.el,
      nota("Escreva um nome e dê OK para guardar como a planilha está agora."),
    ], () => {
      const n = nome.campo.value.trim();
      if (!n) return;
      if (vistas.some((x) => x.nome.toLowerCase() === n.toLowerCase())) return erro("Já existe um modo com este nome.");
      return () => h.modos.adicionar(n);
    }, "460px");
  };

  const pecas = { alternarPainel, caixa, erro, lerNumero, lerArea, areaDeDados };
  const acoes: Record<Ferramenta, () => void> = {
    inserirCelulas: () => celulas(true), excluirCelulas: () => celulas(false), mesclarAtraves, regras, irParaEspecial, serie,
    inserirFuncao, verificarErros, nomesDaSelecao: criarNomes,
    atingirMeta: meta, filtroAvancado, consolidar, circularInvalidos: circular, limparCirculos: () => h.circular([]), corDaAba: corAba, avaliarFormula, inspecao,
    graficosRecomendados,
    ...criarAnalise(h, pecas),
    ...criarInserir(h, pecas),
    ...criarRevisao(h, pecas),
    ...criarMacros(h, pecas),
    atalhos: () => janelaDeAtalhos(h, pecas),
    modosDeExibicao,
    salvarComo,
  };
  return (f) => acoes[f]();
}

/** Gráficos que combinam com os dados, do mais para o menos indicado (até 6). */
export function recomendar(p: Planilha, aba: Aba, area: Intervalo): Array<{ g: Grafico; nome: string; porque: string }> {
  const base = graficoDaSelecao(aba, area, "coluna");
  if (!base) return [];
  const d = dadosDoGrafico(p, p.abas.indexOf(aba), base);
  const n = d.categorias.length;
  const temCategorias = !!base.series[0]?.categorias;
  const numeros = d.series[0]?.valores.filter((v): v is number => v !== null) ?? [];
  const positivos = numeros.length > 0 && numeros.every((v) => v >= 0);
  const tempo = temCategorias && d.categorias.filter((c) => /^\d{1,2}[/-]\d{1,2}|^(19|20)\d\d$|^(jan|fev|feb|mar|abr|apr|mai|may|ene|jun|jul|ago|aug|set|sep|out|oct|nov|dez|dec|dic)/i.test(c)).length > n / 2;
  const varias = d.series.length > 1;
  const curtas = d.categorias.every((c) => c.length <= 12);
  const out: Array<[TipoGrafico, string, string, number]> = [];
  if (tempo) out.push(["linha", "Linhas", "Mostra como os valores mudam com o tempo", 10], ["area", "Áreas", "Mostra o volume ao longo do tempo", 5]);
  if (temCategorias || varias) {
    out.push(["coluna", "Colunas", "Compara os valores lado a lado", curtas && n <= 20 ? 8 : 4]);
    out.push(["barra", "Barras", "Bom para nomes compridos", !curtas || n > 12 ? 9 : 3]);
  }
  if (temCategorias && !varias && positivos && !tempo && n >= 2) {
    if (n <= 7) out.push(["pizza", "Pizza", "Mostra a parte de cada um no total", 7], ["rosca", "Rosca", "Mostra a parte de cada um no total", 4]);
    if (n >= 5) out.push(["pareto", "Pareto", "Mostra o que mais pesa no total", 6]);
    if (n >= 3 && n <= 10 && numeros.every((v, i) => !i || v <= numeros[i - 1]!)) out.push(["funil", "Funil", "Mostra a queda de etapa em etapa", 6.5]);
  }
  if (temCategorias && !varias && !positivos) out.push(["cascata", "Cascata", "Mostra entradas e saídas somadas", 9]);
  if (varias && temCategorias) out.push(["combinacao", "Combinação", "Uma série em colunas e as outras em linha", 5]);
  if (varias && temCategorias && n >= 3 && n <= 8) out.push(["radar", "Radar", "Compara vários aspectos de uma vez", 2]);
  if (!temCategorias && numeros.length >= 10) out.push(["histograma", "Histograma", "Mostra quantos valores caem em cada faixa", 9]);
  if (!temCategorias && numeros.length >= 5) out.push(["caixa", "Caixa", "Mostra a distribuição dos valores", 7]);
  if (!temCategorias && varias) out.push(["dispersao", "Dispersão", "Mostra a relação entre duas medidas", 9]);
  if (!out.length) out.push(["coluna", "Colunas", "Compara os valores lado a lado", 1]);
  return out.sort((a, b) => b[3] - a[3]).slice(0, 6).flatMap(([tipo, nome, porque]) => {
    const g = graficoDaSelecao(aba, area, tipo);
    return g ? [{ g, nome, porque }] : [];
  });
}


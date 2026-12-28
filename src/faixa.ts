import { dicaComAtalho } from "./atalhos";
import { idiomaAtual, idiomaDaDireita, NOMES_IDIOMAS, t, type Idioma } from "./idioma";
import { ALINHAMENTOS, type Alinhamento } from "./objetos";
import { FONTES_DOCUMENTO, TEMAS_DOCUMENTO } from "./temasDocumento";
import { FORMAS, LINHAS } from "./formasEditar";
import { atribuirLetras, LETRAS_DAS_GUIAS } from "./teclasAcesso";
import { ESTILOS_PRONTOS } from "./estilosPadrao";
import type { Ferramenta } from "./ferramentas";
import { ESTILOS_DE_TABELA } from "./tabela";
import { v } from "./tema";
import { FONTES_GRATUITAS } from "./fontes";
import type { TipoGrafico } from "./model";
import type { TipoRapido } from "./regrasRapidas";

/** Faixa de opções no estilo do Excel moderno: abas de texto, cartão arredondado, ícones compactos, menus. Só monta DOM e chama as ações. */

export type CampoBooleano = "negrito" | "italico" | "sublinhado" | "tachado";

export interface AcoesEdicao {
  /** Configuração de página: orientação, ajuste, área de impressão e linhas repetidas. */
  pagina(acao: AcaoPagina): void;
  /** Layout → Cores: troca as cores do tema do documento (as das células que usam o tema acompanham). */
  coresDoTema(nome: string): void;
  /** Layout → Fontes: troca as fontes do tema do documento. */
  fontesDoTema(nome: string): void;
  /** Escolhe a imagem do plano de fundo da aba (true) ou tira (false). */
  planoDeFundo(por: boolean): void;
  alinhar(como: Alinhamento): void;
  protegerPasta(): void;
  /** Abre (ou fecha) uma segunda janela da mesma planilha, ao lado. */
  novaJanela(): void;
  /** Põe a coluna A à direita (ou de volta à esquerda). */
  direitaParaEsquerda(): void;
  desfazer(): void;
  refazer(): void;
  salvar(): void;
  /** Salvar como: outro formato (.xls, .xlsb, .ods, .csv) ou com senha. */
  salvarComo?: () => void;
  /** Texto do botão de salvar; sem isso, "Salvar .xlsx" (baixa o arquivo). */
  rotuloSalvar?: string;
  colar(): void;
  recortar(): void;
  pincel(): void;
  alternar(campo: CampoBooleano): void;
  fonte(nome: string): void;
  fontesDoComputador(): void;
  tamanho(n: number): void;
  tamanhoPasso(delta: 1 | -1): void;
  corFonte(cor: string): void;
  corFundo(cor: string | null): void;
  alinharH(h: "left" | "center" | "right"): void;
  alinharV(a: "top" | "center" | "bottom"): void;
  /** Aumenta (+1) ou diminui (-1) o recuo do texto. */
  recuo(delta: 1 | -1): void;
  /** Orientação do texto em graus (-90 a 90; 0 = horizontal; 255 = letras empilhadas). */
  orientar(graus: number): void;
  quebra(): void;
  formato(codigo: string): void;
  /** Aplica um estilo de célula pronto ("Bom", "Ruim", "Título 1"…) à seleção. */
  estiloPronto(nome: string): void;
  /** Nomes dos estilos de célula próprios da planilha (fora os prontos). */
  estilosProprios(): string[];
  /** Guarda o formato da célula ativa como um estilo com nome e o aplica à seleção. */
  novoEstilo(): void;
  casas(delta: 1 | -1): void;
  mesclar(): void;
  bordas(tipo: "todas" | "contorno" | "nenhuma"): void;
  estrutura(acao: "inserirLinha" | "excluirLinha" | "inserirColuna" | "excluirColuna"): void;
  limpar(modo: "tudo" | "conteudo" | "formatos"): void;
  ordenar(crescente: boolean): void;
  ordenarPersonalizado(): void;
  /** Dados → Remover duplicados: escolhe as colunas e apaga as linhas repetidas da seleção. */
  removerDuplicados(): void;
  /** Dados → Texto para colunas: divide a coluna selecionada por um separador. */
  textoParaColunas(): void;
  /** Dados → Subtotal: total de cada grupo (pela coluna da célula ativa) e o total geral. */
  subtotal(): void;
  /** Auditoria: setas de precedentes ou dependentes da célula ativa, ou apagá-las. */
  rastrear(acao: "precedentes" | "dependentes" | "remover"): void;
  /** Protege a aba ativa (com senha opcional) ou tira a proteção. */
  protecao(): void;
  /** Revisão → Criptografar com senha: salva o .xlsx com senha para abrir. */
  salvarComSenha(): void;
  /** Revisão → Histórico de versões (só com a opção `versoes`). */
  versoes?: () => void;
  /** Liga ou desliga o "Bloqueada" das células selecionadas (só vale com a aba protegida). */
  bloquearCelulas(): void;
  preencher(sentido: "baixo" | "direita"): void;
  /** Preenchimento relâmpago (Ctrl+E): completa a coluna seguindo os exemplos digitados. */
  relampago(): void;
  autoSoma(): void;
  filtro(): void;
  validacao(): void;
  limparValidacao(): void;
  nomes(): void;
  /** Agrupar, desagrupar e mostrar níveis (estrutura de tópicos). */
  grupo(acao: "agruparLinhas" | "agruparColunas" | "desagruparLinhas" | "desagruparColunas" | { nivel: "linhas" | "colunas"; n: number }): void;
  /** Maior nível de agrupamento em uso nas linhas e nas colunas. */
  niveisDeGrupo(): { linhas: number; colunas: number };
  localizar(substituir: boolean): void;
  grafico(tipo: TipoGrafico): void;
  /** Abre o editor do gráfico selecionado (título, tipo, séries, cores, eixo). */
  editarGrafico(): void;
  imagem(): void;
  /** Inserir → Imagem na célula: a imagem vira o conteúdo da célula ativa (acompanha linhas e colunas). */
  imagemNaCelula(): void;
  /** Inserir → Formas: um de `FORMAS`, de `LINHAS` ou "caixa" (caixa de texto). */
  forma(tipo: string): void;
  /** Texto, cores e contorno da forma selecionada. */
  formatarForma(): void;
  minigrafico(acao: "line" | "column" | "stacked" | "editar" | "limpar"): void;
  condicional(tipo: TipoRapido): void;
  tabela(acao: AcaoTabela): void;
  comentario(): void;
  /** Comentário em conversa: começa ou responde. */
  comentar(): void;
  /** Inserir → Tabela dinâmica (cria uma aba com o resumo). */
  dinamica(): void;
  /** Dados → Atualizar a tabela dinâmica da aba ativa. */
  atualizarDinamica(): void;
  link(): void;
  /** Como está a tabela da célula ativa (null = a célula não está numa tabela). */
  estadoTabela(): EstadoTabela | null;
  limparCondicional(escopo: "selecao" | "planilha"): void;
  ocultar(eixo: "linhas" | "colunas", ocultar: boolean): void;
  /** Comandos com janela própria (Atingir meta, Inserir função, Consolidar…). */
  ferramenta(qual: Ferramenta): void;
  /** Gráfico com os dados da tabela dinâmica da aba; muda junto com ela. */
  graficoDinamico(): void;
  /** Põe caixas de seleção nas células selecionadas. */
  caixasDeSelecao(): void;
  /** Painel de botões que filtra a tabela (ou a tabela dinâmica). */
  segmentacao(): void;
  /** Fórmulas → Mostrar fórmulas (Ctrl+`). */
  mostrarFormulas(): void;
  /** Refaz todas as fórmulas agora (F9). */
  calcularAgora(): void;
  calculoManual(manual: boolean): void;
  /** Liga ou desliga na seleção. */
  letra(qual: "duplo" | "sobrescrito" | "subscrito"): void;
  /** Depois de usar um controle da faixa, o teclado volta para a grade. */
  devolverFoco(): void;
}

export interface EstadoEdicao {
  podeDesfazer: boolean;
  podeRefazer: boolean;
  negrito: boolean;
  italico: boolean;
  sublinhado: boolean;
  tachado: boolean;
  fonte: string;
  fontesLocais: string[];
  acessoAsFontes: "pedir" | "liberado" | "negado" | "indisponivel";
  tamanho: number;
  alinhamentoH: string;
  alinhamentoV: string;
  quebra: boolean;
  formato: string;
  mesclada: boolean;
  corFonte: string;
  corFundo: string;
  pincelAtivo: boolean;
}

export const FORMATOS_DA_FAIXA: Array<[string, string]> = [
  ["Geral", "General"],
  ["Número", "0.00"],
  ["Milhar", "#,##0.00"],
  ["Moeda (R$)", '"R$" #,##0.00'],
  ["Porcentagem", "0%"],
  ["Porcentagem 0,00%", "0.00%"],
  ["Data", "dd/mm/yyyy"],
  ["Hora", "hh:mm"],
];

export const FONTES_DA_FAIXA = ["Calibri", "Arial", "Times New Roman", "Courier New", "Verdana", "Georgia", "Tahoma", "Segoe UI", "Roboto", "Cambria", "Trebuchet MS", "Comic Sans MS"];
export const TAMANHOS_DA_FAIXA = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72];
export const CORES_DA_FAIXA = [
  "#000000", "#7F7F7F", "#C00000", "#FF0000", "#FFC000", "#FFFF00", "#92D050", "#00B050", "#00B0F0", "#0070C0", "#002060", "#7030A0",
  "#FFFFFF", "#D9D9D9", "#F8CBAD", "#FFE699", "#FFF2CC", "#E2EFDA", "#C6E0B4", "#BDD7EE", "#DDEBF7", "#D9E1F2", "#E4DFEC", "#FCE4D6",
];

export interface AcoesFaixa {
  edicao?: AcoesEdicao;
  /** Só com o assistente de IA configurado: botão no fim do Início, como o Copilot do Excel 365. */
  assistente?: () => void;
  copiar(): void;
  ajustarColunas(): void;
  ajustarLinhas(): void;
  zoomMais(): void;
  zoomMenos(): void;
  zoom100(): void;
  alternarGrade(): void;
  alternarCabecalhos(): void;
  alternarBarraDeFormula(): void;
  alternarCongelar(): void;
  /** Congela só a primeira linha ou a primeira coluna. */
  congelarPrimeira(qual: "linha" | "coluna"): void;
  /** Aumenta (ou diminui) o zoom até a seleção encher a tela. */
  zoomSelecao(): void;
  alternarDivisao(): void;
  /** Mostra onde cada página impressa começa e termina. */
  alternarPaginas(): void;
  alternarTema(): void;
  /** Exibir → Idioma: troca o idioma da interface. */
  idioma?: (i: Idioma) => void;
  /** Imprime ou salva em PDF (funciona também só para leitura). */
  imprimir(): void;
}

export type AcaoPagina = "paisagem" | "retrato" | "ajustar" | "area" | "limparArea" | "repetir" | "limparRepetir" | "cabecalho" | "margens" | "quebra" | "semQuebra" | "limparQuebras";

export interface EstadoFaixa {
  zoom: number;
  grade: boolean;
  cabecalhos: boolean;
  barraDeFormula: boolean;
  congelado: boolean;
  paginas: boolean;
  dividida: boolean;
  mostrarFormulas: boolean;
  calculoManual: boolean;
  temSelecao: boolean;
  escuro: boolean;
  edicao?: EstadoEdicao | undefined;
}

export interface Faixa {
  el: HTMLElement;
  /** Painel com todos os comandos, embaixo da planilha (só no modo compacto). */
  folha: HTMLElement;
  /** Tela estreita: uma linha com os comandos mais usados, e o resto na `folha`. */
  compactar(sim: boolean): void;
  atualizar(estado: EstadoFaixa): void;
  /**
   * Teclas de acesso (Alt ou F10, como no Excel): o visualizador repassa keydown e keyup.
   * true = a tecla foi usada aqui (quem chamou cancela o evento).
   */
  teclaDeAcesso(e: KeyboardEvent): boolean;
}

/** Ícones (traços de 24x24, estilo contorno). */
const ICONES: Record<string, string> = {
  assistente: "M12 3l1.8 4.7 4.7 1.8-4.7 1.8L12 16l-1.8-4.7-4.7-1.8 4.7-1.8z M18 15l.8 2.2 2.2.8-2.2.8L18 21l-.8-2.2-2.2-.8 2.2-.8z",
  funil: "M4 5h16l-6 7v6l-4 2v-8z",
  gravar: "M12 20a8 8 0 1 0 0-16 8 8 0 0 0 0 16z M12 15a3 3 0 1 0 0-6 3 3 0 0 0 0 6z",
  macros: "M4 5h16v14H4z M7 9l3 3-3 3 M12 15h5",
  controleBotao: "M3 8h18v8H3z M8 12h8",
  controleGiro: "M7 3h10v18H7z M7 12h10 M10 9l2-2.500 2 2.500 M10 15l2 2.500 2-2.500",
  controleRolagem: "M2 9h20v6H2z M6 9v6 M18 9v6 M10 9v6 M13 9v6",
  controleFormato: "M3 6h12v6H3z M14 20l6-6-2-2-6 6v2z",
  precedentes: "M4 6h6v4H4z M12 15l6 3 M10 8l8 8 M15 17l3 1-1-3",
  dependentes: "M14 14h6v4h-6z M4 6l8 8 M9 13l3 1-1-3 M4 4v4h4",
  semSetas: "M4 18L18 4 M14 4h4v4 M4 4l16 16",
  cadeado: "M7 11V8a5 5 0 0 1 10 0v3 M5 11h14v9H5z M12 15v2",
  duplicados: "M4 5h10v4H4z M4 11h10v4H4z M16 12l4 4 M20 12l-4 4 M4 17h10",
  colunasTexto: "M4 5h16v14H4z M12 5v14 M7 9l-2 3 2 3 M17 9l2 3-2 3",
  link: "M10 14a4 4 0 0 0 5.7 0l3-3a4 4 0 0 0-5.7-5.7l-1 1M14 10a4 4 0 0 0-5.7 0l-3 3a4 4 0 0 0 5.7 5.7l1-1",
  nota: "M4 4h16v12H9l-5 4z M8 9h8 M8 12h5",
  orientacaoTexto: "M5 19l7-7 M12 12l2-5 5 5-5 2z M4 20h6",
  imprimir: "M7 9V3h10v6 M7 17H4V9h16v8h-3 M7 13h10v8H7z",
  orientacao: "M6 3h9l3 3v15H6z M14 3v4h4",
  area: "M4 4h16v16H4z M4 9h16 M9 4v16",
  tabela: "M3 4h18v16H3zM3 9h18M3 14h18M9 9v11M15 9v11",
  validar: "M4 4h12v4H4zM4 10h7v4H4zM4 16h7v4H4zM13 16l3 3 5-6",
  globo: "M12 3a9 9 0 100 18 9 9 0 000-18z M3 12h18 M12 3c3 2.5 4 5.5 4 9s-1 6.5-4 9c-3-2.5-4-5.5-4-9s1-6.5 4-9z",
  nomes: "M4 6h16v12H4z M4 10h16 M9 10v8 M13 13h5 M13 16h3",
  lupa: "M10.5 4a6.5 6.5 0 110 13 6.5 6.5 0 010-13z M15.5 15.5L20 20",
  imagem: "M4 5h16v14H4z M4 16l5-5 4 4 3-3 4 4 M15.5 9h.01",
  condicional: "M4 4h16v16H4z M4 9.500h16 M4 14.500h16",
  gColuna: "M4 20h16 M6 20v-8h3v8 M11 20V6h3v14 M16 20v-5h3v5",
  gBarra: "M4 4v16 M4 6h9v3H4z M4 11h14v3H4z M4 16h6v3H4z",
  gLinha: "M3 19l5-7 4 3 8-10 M3 4v16h18",
  gArea: "M3 20V12l5-4 4 3 8-6v15z",
  gPizza: "M12 3v9h9 M20.5 14A9 9 0 119 3.5",
  gDispersao: "M3 3v18h18 M8 15h.01 M12 10h.01 M16 13h.01 M18 7h.01 M7 8h.01",
  gRadar: "M12 3l8 6-3 10H7L4 9z M12 8l4 3-1.5 5h-5L8 11z",
  gBolhas: "M3 3v18h18 M8 14a2 2 0 1 0 0.01 0 M15 9a4 4 0 1 0 0.01 0 M17 17a1.5 1.5 0 1 0 0.01 0",
  formas: "M3 3h10v10H3z M15 9a6 6 0 1 1-6 6",
  wordart: "M4 5h16v4 M12 5v14 M8 19h8 M4 5v4 M17 15l1 2.500 2.500 1-2.500 1-1 2.500-1-2.500-2.500-1 2.500-1z",
  equacao: "M3 13h3l3 7 4-16h8 M14 11l6 8 M20 11l-6 8",
  desenhar: "M4 20c4 0 3-5 6-5s1 4 4 4 M12 12l7-8 2 2-8 7z M12 12l-1 3 2-1.500",
  daDireita: "M3 4h18v16H3z M15 4v16 M3 9h18 M12 14.500H6 M8.500 12L6 14.500 8.500 17",
  caixaTexto: "M4 4h16v16H4z M8 8h8 M12 8v8",
  formatar: "M4 4h12v12H4z M20 9l-7 7-1 4 4-1 7-7z",
  mini: "M3 6h18v12H3z M6 15l3-5 3 3 3-5 3 4",
  maisComandos: "M5 5h5v5H5z M14 5h5v5h-5z M5 14h5v5H5z M14 14h5v5h-5z",
  gRosca: "M12 3a9 9 0 100 18 9 9 0 000-18z M12 8a4 4 0 100 8 4 4 0 000-8z M12 3v5 M16 12h5",
  gHistograma: "M3 3v18h18 M6 21v-5h4v5 M10 21V8h4v13 M14 21v-9h4v9",
  gTreemap: "M3 4h18v16H3z M12 4v16 M12 11h9 M16 11v9 M3 14h9",
  gAcoes: "M6 4v16 M4 8h4v7H4z M12 3v14 M10 6h4v7h-4z M18 7v14 M16 10h4v7h-4z",
  circulo: "M12 5c5 0 9 3 9 7s-4 7-9 7-9-3-9-7 4-7 9-7z M9 9l6 6 M15 9l-6 6",
  alvo: "M12 3a9 9 0 100 18 9 9 0 000-18z M12 8a4 4 0 100 8 4 4 0 000-8z M12 12h.01",
  funcao: "M15 4c-2 0-3 1-3.500 3L9 18c-.5 2-1.500 3-3.500 3 M7 10h8 M15 14l5 6 M20 14l-5 6",
  alerta: "M12 4L2.500 20h19z M12 10v5 M12 17.500h.01",
  calculo: "M5 3h14v18H5z M8 6h8v3H8z M8 13h.01 M12 13h.01 M16 13h.01 M8 17h.01 M12 17h.01 M16 17h.01",
  gCascata: "M3 3v18h18 M6 17v-6h3v6 M10 11V7h3v4 M14 7v6h3V7",
  gCombo: "M3 3v18h18 M6 18v-6 M11 18v-9 M16 18v-4 M5 10l5-4 5 3 5-5",
  soma: "M18 7V4H6l7 8-7 8h12v-3",
  agrupar: "M9 4H4v16h5 M12 6h8 M12 12h8 M12 18h8",
  desagrupar: "M9 4H4v5 M4 15v5h5 M12 6h8 M12 12h8 M12 18h8 M2 10l4 4 M6 10l-4 4",
  nivel: "M3 4h5v5H3z M11 6.500h9 M8 13h5v5H8z M16 15.500h5 M5.500 9v6.500H8",
  subtotal: "M4 4h16v4H4z M4 11h16 M4 14.500h16 M4 18h16v3H4z",
  consolidar: "M3 4h7v6H3z M14 4h7v6h-7z M8 15h8v6H8z M6.500 10v2.500h11V10 M12 12.500V15",
  relampago: "M13 2L5 13h6l-1 9 9-12h-6z",
  atualizar: "M20 11a8 8 0 0 0-14.500-3.500L4 9 M4 4v5h5 M4 13a8 8 0 0 0 14.500 3.500L20 15 M20 20v-5h-5",
  historico: "M12 3a9 9 0 100 18 9 9 0 000-18z M12 7v5l3.500 2",
  chave: "M8 9a5 5 0 1 0 0.01 0 M12 10.500L20 3 M17 6l3 3 M14.500 8.500l2 2",
  celulaCadeado: "M3 4h18v6H3z M10 15v-1.500a2 2 0 0 1 4 0V15 M8 15h8v6H8z",
  pasta: "M3 5h6l2 3h10v12H3z",
  paleta: "M12 3a9 9 0 1 0 0 18c2 0 2-1.500 1.500-2.500-.600-1.500.500-2.500 2-2.500H18a3 3 0 0 0 3-3c0-5.500-4-10-9-10z M7.500 11h.01 M10.500 7.500h.01 M15 7.500h.01",
  letraA: "M5 20L12 4l7 16 M7.500 14.500h9",
  modos: "M3 5h18v14H3z M3 9h18 M7 13h6 M7 16h4",
  estilos: "M4 4h16v5H4z M4 11h16v4H4z M4 17h16v3.500H4z",
  localizar: "M10.5 4a6.5 6.5 0 110 13 6.5 6.5 0 010-13z M15.5 15.5L20 20",
  maisRecuo: "M4 5h16 M11 10h9 M11 14h9 M4 19h16 M4 9l3 3-3 3",
  menosRecuo: "M4 5h16 M11 10h9 M11 14h9 M4 19h16 M7 9l-3 3 3 3",
  salvarComo: "M10 21H5V3h11l3 3v4 M8 3v5h7V3 M8 21v-7h4 M13 21l1-3.500 5.500-5.500 2.500 2.500-5.500 5.500z",
  salvar: "M5 3h11l3 3v15H5z M8 3v6h8V3 M8 21v-7h8v7",
  desfazer: "M9 14L4 9l5-5 M4 9h10a6 6 0 010 12h-3",
  refazer: "M15 14l5-5-5-5 M20 9H10a6 6 0 000 12h3",
  copiar: "M8 8h11v13H8z M5 16V3h11",
  recortar: "M6 3l12 14 M18 3L6 17 M5 17a2.5 2.5 0 105 0 2.5 2.5 0 10-5 0 M14 17a2.5 2.5 0 105 0 2.5 2.5 0 10-5 0",
  colar: "M9 3h6v4H9z M9 5H5v16h14V5h-4 M9 12h6 M9 16h6",
  pincel: "M14 4l6 6-8 8H6v-6z M4 20h6",
  esq: "M4 6h16 M4 10h10 M4 14h16 M4 18h10",
  cen: "M4 6h16 M7 10h10 M4 14h16 M7 18h10",
  dir: "M4 6h16 M10 10h10 M4 14h16 M10 18h10",
  topo: "M4 4h16 M8 9h8v6H8z",
  meio: "M4 12h4 M16 12h4 M8 8h8v8H8z",
  baixo: "M4 20h16 M8 9h8v6H8z",
  quebra: "M4 6h16 M4 12h12a3 3 0 010 6h-4 M14 15l-2 3 2 3",
  mesclar: "M3 5h18v14H3z M12 5v4 M12 15v4 M8 12h8 M10 10l-2 2 2 2 M14 10l2 2-2 2",
  maisLinha: "M4 4h16v5H4z M4 15h7v5H4z M17.500 13v8 M13.500 17h8",
  menosLinha: "M4 4h16v5H4z M4 15h7v5H4z M14.500 14l6 6 M20.500 14l-6 6",
  maisColuna: "M4 3h8v18H4z M15 12h6 M18 9v6",
  menosColuna: "M4 3h8v18H4z M15 12h6",
  limpar: "M7 21h13 M5 15l9-9 5 5-6 6H8z",
  az: "M4 6h7 M4 12h5 M4 18h3 M16 5v14 M13 16l3 3 3-3",
  za: "M4 6h3 M4 12h5 M4 18h7 M16 5v14 M13 8l3-3 3 3",
  preencherBaixo: "M12 4v14 M7 13l5 5 5-5 M5 21h14",
  direita: "M4 12h14 M13 7l5 5-5 5 M21 5v14",
  congelar: "M3 4h18v16H3z M3 10h18 M9 10v10",
  caixaMarcada: "M4 4h16v16H4z M8 12l3 3 5-6",
  omega: "M4 20h6v-3a7 7 0 1 1 4 0v3h6",
  icones: "M12 3l2.5 5 5.5.8-4 3.9.9 5.5-4.9-2.6-4.9 2.6.9-5.5-4-3.9 5.5-.8z",
  dividir: "M3 4h18v6H3z M3 14h18v6H3z",
  ocultar: "M3 12s4-7 9-7 9 7 9 7-4 7-9 7-9-7-9-7z M4 4l16 16",
  reexibir: "M3 12s4-7 9-7 9 7 9 7-4 7-9 7-9-7-9-7z M12 9a3 3 0 100 6 3 3 0 000-6",
  larguras: "M4 12h16 M7 9l-3 3 3 3 M17 9l3 3-3 3 M12 4v16",
  alturas: "M12 4v16 M9 7l3-3 3 3 M9 17l3 3 3-3 M4 12h16",
  grade: "M3 3h18v18H3z M3 9h18 M3 15h18 M9 3v18 M15 3v18",
  cabecalhos: "M3 3h18v18H3z M3 9h18 M9 3v18",
  tema: "M21 13A9 9 0 1111 3a7 7 0 0010 10z",
  borda: "M4 4h16v16H4z M4 12h16 M12 4v16",
  balde: "M5 11l6-6 8 8-6 6z M19 16s2 2.5 2 4a2 2 0 01-4 0c0-1.500 2-4 2-4z",
  seta: "M7 10l5 5 5-5",
  teclado: "M3 6h18v12H3z M7 10h.01 M10.5 10h.01 M14 10h.01 M17.500 10h.01 M8 14.500h8",
  maisFonte: "M4 18l5-12 5 12 M6 14h6 M17 8v6 M14 11h6",
  menosFonte: "M4 18l5-12 5 12 M6 14h6 M14 11h6",
};

const AZUL = "#4a90d9", VERDE = "#3fa66b", LARANJA = "#eb9b34", VERMELHO = "#df5a4e", ROXO = "#8e6cc9", AMARELO = "#f0c330", ROSA = "#e58aa8";
/** Cor por baixo do traço de cada ícone: [caminho, cor]. "" = o próprio desenho. Tons médios, que servem aos dois temas. */
const PINTURA: Record<string, Array<[string, string]>> = {
  assistente: [["", ROXO]], funil: [["", LARANJA]], gravar: [["M12 15a3 3 0 1 0 0-6 3 3 0 0 0 0 6z", VERMELHO]], macros: [["M4 5h16v14H4z", ROXO]],
  controleBotao: [["", AZUL]], controleGiro: [["M7 3h10v18H7z", AZUL]], controleRolagem: [["M10 9h3v6h-3z", AZUL]], controleFormato: [["", LARANJA]],
  precedentes: [["M4 6h6v4H4z", AZUL]], dependentes: [["M14 14h6v4h-6z", AZUL]], cadeado: [["M5 11h14v9H5z", AMARELO]],
  duplicados: [["M4 5h10v4H4z", AZUL], ["M4 11h10v4H4z", VERMELHO]], colunasTexto: [["M4 5h8v14H4z", AZUL]], nota: [["M4 4h16v12H9l-5 4z", AMARELO]],
  imprimir: [["M4 9h16v8H4z", AZUL]], teclado: [["M3 6h18v12H3z", AZUL]], orientacao: [["", AZUL]], area: [["M9 9h11v11H9z", AZUL]], tabela: [["M3 4h18v5H3z", AZUL]],
  validar: [["M4 4h12v4H4z", VERDE], ["M4 10h7v4H4z", VERDE], ["M4 16h7v4H4z", VERMELHO]], globo: [["M12 3a9 9 0 100 18 9 9 0 000-18z", AZUL]],
  nomes: [["M4 6h16v4H4z", LARANJA]], lupa: [["M10.5 4a6.5 6.5 0 110 13 6.5 6.5 0 010-13z", AZUL]], localizar: [["M10.5 4a6.5 6.5 0 110 13 6.5 6.5 0 010-13z", AZUL]],
  imagem: [["M4 16l5-5 4 4 3-3 4 4v3H4z", VERDE]], condicional: [["M4 4h11v5.500H4z", VERMELHO], ["M4 9.500h7v5H4z", AZUL], ["M4 14.500h14v5.500H4z", AMARELO]],
  estilos: [["M4 4h16v5H4z", VERDE], ["M4 11h16v4H4z", AMARELO], ["M4 17h16v3.500H4z", VERMELHO]],
  gColuna: [["M6 20v-8h3v8z", AZUL], ["M11 20V6h3v14z", LARANJA], ["M16 20v-5h3v5z", VERDE]], gBarra: [["M4 6h9v3H4z", AZUL], ["M4 11h14v3H4z", LARANJA], ["M4 16h6v3H4z", VERDE]],
  gArea: [["", AZUL]], gPizza: [["M12 12V3a9 9 0 1 0 8.500 11z", AZUL], ["M12 3v9h9a9 9 0 0 0-9-9z", LARANJA]], gRadar: [["M12 8l4 3-1.500 5h-5L8 11z", AZUL]],
  gBolhas: [["M8 14a2 2 0 1 0 0.01 0", LARANJA], ["M15 9a4 4 0 1 0 0.01 0", AZUL]], gRosca: [["M12 3a9 9 0 1 0 9 9h-5a4 4 0 1 1-4-4z", AZUL], ["M12 3a9 9 0 0 1 9 9h-5a4 4 0 0 0-4-4z", LARANJA]],
  gHistograma: [["M6 21v-5h4v5z M10 21V8h4v13z M14 21v-9h4v9z", AZUL]], gTreemap: [["M3 4h9v10H3z", AZUL], ["M12 4h9v7h-9z", LARANJA], ["M12 11h4v9h-4z", VERDE]],
  gAcoes: [["M4 8h4v7H4z", VERDE], ["M10 6h4v7h-4z", VERMELHO], ["M16 10h4v7h-4z", VERDE]], gCascata: [["M6 11h3v6H6z", AZUL], ["M10 7h3v4h-3z", VERDE], ["M14 7h3v6h-3z", VERMELHO]], gCombo: [["M5 12h3v6H5z M10 9h3v9h-3z M15 14h3v4h-3z", AZUL]],
  formas: [["M3 3h10v10H3z", AZUL], ["M15 9a6 6 0 1 1-6 6h6z", LARANJA]], caixaTexto: [["", AZUL]], formatar: [["M4 4h12v12H4z", AZUL]], desenhar: [["M12 12l7-8 2 2-8 7z", LARANJA]], mini: [["M3 6h18v12H3z", AZUL]],
  circulo: [["M12 5c5 0 9 3 9 7s-4 7-9 7-9-3-9-7 4-7 9-7z", VERMELHO]], alvo: [["M12 8a4 4 0 100 8 4 4 0 000-8z", VERMELHO]], alerta: [["M12 4L2.500 20h19z", AMARELO]], calculo: [["M5 3h14v18H5z", AZUL]],
  salvar: [["M5 3h11l3 3v15H5z", ROXO]], salvarComo: [["M10 21H5V3h11l3 3v4z", ROXO], ["M13 21l1-3.500 5.500-5.500 2.500 2.500-5.500 5.500z", LARANJA]], tema: [["", AMARELO]],
  colar: [["M5 5h14v16H5z", LARANJA]], subtotal: [["M4 4h16v4H4z", AZUL], ["M4 18h16v3H4z", VERDE]], consolidar: [["M3 4h7v6H3z M14 4h7v6h-7z", AZUL], ["M8 15h8v6H8z", VERDE]],
  relampago: [["", AMARELO]], historico: [["M12 3a9 9 0 100 18 9 9 0 000-18z", AZUL]], chave: [["M8 9a5 5 0 1 0 0.01 0", AMARELO]], celulaCadeado: [["M3 4h18v6H3z", AZUL], ["M8 15h8v6H8z", AMARELO]], pasta: [["", AMARELO]],
  paleta: [["M12 3a9 9 0 1 0 0 18c2 0 2-1.500 1.500-2.500-.600-1.500.500-2.500 2-2.500H18a3 3 0 0 0 3-3c0-5.500-4-10-9-10z", LARANJA]], modos: [["M3 5h18v4H3z", ROXO]], nivel: [["M3 4h5v5H3z", AZUL], ["M8 13h5v5H8z", VERDE]], pincel: [["M14 4l6 6-8 8H6v-6z", AMARELO]], copiar: [["M8 8h11v13H8z", AZUL]], balde: [["M5 11l6-6 8 8-6 6z", AZUL]],
  maisLinha: [["M4 4h16v5H4z M4 15h7v5H4z", VERDE]], menosLinha: [["M4 4h16v5H4z M4 15h7v5H4z", VERMELHO]], limpar: [["M5 15l9-9 5 5-6 6H8z", ROSA]], mesclar: [["M3 5h18v14H3z", AZUL]],
  congelar: [["M4 4h16v5H4z", AZUL]], dividir: [["M4 4h8v16H4z", AZUL]], grade: [["", AZUL]], cabecalhos: [["M4 4h16v5H4z", AZUL]], daDireita: [["M15 4h6v16h-6z", AZUL]],
};
/** Parte do traço que ganha cor própria (setas e sinais). */
const TRACO: Record<string, [string, string]> = {
  soma: ["M18 7V4H6l7 8-7 8h12v-3", AZUL], agrupar: ["M9 4H4v16h5", VERDE], desagrupar: ["M2 10l4 4 M6 10l-4 4", VERMELHO], atualizar: ["M20 11a8 8 0 0 0-14.500-3.500L4 9 M4 4v5h5", VERDE], letraA: ["M7.500 14.500h9", VERMELHO],
  maisLinha: ["M17.500 13v8 M13.500 17h8", VERDE], menosLinha: ["M14.500 14l6 6 M20.500 14l-6 6", VERMELHO], az: ["M4 6h7 M4 12h5 M4 18h3", AZUL], za: ["M4 6h3 M4 12h5 M4 18h7", AZUL],
  preencherBaixo: ["M12 4v14 M7 13l5 5 5-5", AZUL], direita: ["M4 12h14 M13 7l5 5-5 5", AZUL], larguras: ["M4 12h16 M7 9l-3 3 3 3 M17 9l3 3-3 3", AZUL], gLinha: ["M3 19l5-7 4 3 8-10", AZUL],
  gDispersao: ["M8 15h.01 M12 10h.01 M16 13h.01 M18 7h.01 M7 8h.01", LARANJA], semSetas: ["M4 4l16 16", VERMELHO], maisRecuo: ["M4 9l3 3-3 3", AZUL], menosRecuo: ["M7 9l-3 3 3 3", AZUL], quebra: ["M4 12h12a3 3 0 010 6h-4 M14 15l-2 3 2 3", AZUL],
  link: ["M10 14a4 4 0 0 0 5.7 0l3-3a4 4 0 0 0-5.7-5.7l-1 1", AZUL], funcao: ["M15 14l5 6 M20 14l-5 6", ROXO], equacao: ["M14 11l6 8 M20 11l-6 8", ROXO], wordart: ["M4 5h16v4 M12 5v14 M8 19h8 M4 5v4", AZUL], orientacaoTexto: ["M5 19l7-7", AZUL],
};

function icone(nome: string, tam: number): SVGElement {
  const s = document.createElementNS("http://www.w3.org/2000/svg", "svg");
  s.setAttribute("viewBox", "0 0 24 24");
  s.setAttribute("width", String(tam));
  s.setAttribute("height", String(tam));
  s.setAttribute("fill", "none");
  s.setAttribute("stroke", "currentColor");
  s.setAttribute("stroke-width", tam > 20 ? "1.3" : "1.6");
  s.setAttribute("stroke-linecap", "round");
  s.setAttribute("stroke-linejoin", "round");
  const caminho = (d: string, cor?: string, cheio = false): void => {
    const p = document.createElementNS("http://www.w3.org/2000/svg", "path");
    p.setAttribute("d", d);
    if (cor) p.setAttribute(cheio ? "fill" : "stroke", cor);
    if (cheio) Object.entries({ stroke: "none", "fill-opacity": "0.75" }).forEach(([k, x]) => p.setAttribute(k, x));
    s.append(p);
  };
  const d = ICONES[nome] ?? "";
  for (const [parte, cor] of PINTURA[nome] ?? []) caminho(parte || d, cor, true);
  caminho(d);
  s.lastElementChild!.setAttribute("stroke-opacity", "0.85");
  const traco = TRACO[nome];
  if (traco) caminho(...traco);
  return s;
}

interface OpcoesBotao {
  icone?: string;
  texto?: string; // glifo de texto no lugar do ícone (N, I, S…)
  rotulo?: string; // texto ao lado/embaixo
  curto?: string; // nome quando o botão grande encolhe
  grande?: boolean;
  seta?: boolean;
}

/** Nome comprido em duas linhas parecidas: quebra só no espaço que deixa a maior delas mais curta. */
export function emDuasLinhas(nome: string): string {
  const palavras = nome.split(" ");
  if (palavras.length < 2 || nome.length <= 9) return palavras.join("\u00a0");
  let melhor = 1;
  const maior = (k: number): number => Math.max(palavras.slice(0, k).join(" ").length, palavras.slice(k).join(" ").length);
  for (let k = 2; k < palavras.length; k++) if (maior(k) < maior(melhor)) melhor = k;
  return `${palavras.slice(0, melhor).join("\u00a0")} ${palavras.slice(melhor).join("\u00a0")}`;
}

function escreverRotulo(b: HTMLElement, nome: string): void {
  const r = b.querySelector<HTMLElement>("[data-rotulo]");
  if (!r) return;
  const seta = r.querySelector("svg");
  if (nome !== b.dataset.curto) b.dataset.nome = nome;
  r.textContent = b.dataset.u2Grande === undefined ? nome : emDuasLinhas(nome);
  if (seta) r.append("\u00a0", seta);
  if (b.dataset.u2Grande !== undefined) Object.assign(r.style, { width: "min-content", wordBreak: "keep-all", whiteSpace: b.dataset.u2Apertado ? "nowrap" : "normal" });
}

function botao(nome: string, titulo: string, aoClicar: (e: MouseEvent) => void, o: OpcoesBotao = {}): HTMLButtonElement {
  const b = document.createElement("button");
  b.type = "button";
  b.title = dicaComAtalho(t(titulo), nome);
  b.setAttribute("aria-label", t(nome));
  const grande = !!o.grande;
  if (grande) b.dataset.u2Grande = "";
  Object.assign(b.style, {
    border: "1px solid transparent", background: "transparent", borderRadius: "4px", font: "inherit",
    color: v("botaoTexto"), cursor: "pointer", whiteSpace: "nowrap", display: "flex", alignItems: "center", justifyContent: "center",
    flexDirection: grande ? "column" : "row", gap: grande ? "3px" : "5px", padding: grande ? "4px" : "2px 4px", minWidth: grande ? "46px" : "26px", height: grande ? "" : "26px", boxSizing: "border-box",
  });
  if (grande) apertarBotao(b, false);
  if (o.icone) b.append(icone(o.icone, grande ? 26 : 17));
  if (o.texto) {
    const t = document.createElement("span");
    t.textContent = o.texto;
    t.style.minWidth = "12px";
    if (grande) Object.assign(t.style, { height: "26px", lineHeight: "26px", fontSize: "17px", fontStyle: "italic", fontFamily: "Georgia, serif" });
    b.append(t);
  }
  if (o.rotulo) {
    const r = document.createElement("span");
    r.style.fontSize = grande ? "11px" : "12px";
    r.dataset.rotulo = "1";
    if (grande) Object.assign(r.style, { textAlign: "center", lineHeight: "14px" });
    b.append(r);
    if (o.curto) b.dataset.curto = t(o.curto);
    escreverRotulo(b, t(o.rotulo));
  }
  if (o.seta) {
    const s = icone("seta", 10);
    s.style.opacity = "0.7";
    // no botão grande a seta fica no fim do nome, na mesma linha da última palavra
    const r = grande ? b.querySelector("[data-rotulo]") : null;
    if (r) {
      Object.assign(s.style, { display: "inline", verticalAlign: "-1px" });
      r.append("\u00a0", s);
    } else b.append(s);
  }
  b.addEventListener("mouseenter", () => { if (!b.disabled) b.style.background = v("hover"); });
  b.addEventListener("mouseleave", () => { b.style.background = b.dataset.ativo === "1" ? v("marcado") : "transparent"; });
  b.addEventListener("click", aoClicar);
  return b;
}

function seletor(titulo: string, opcoes: Array<[string, string]>, aoMudar: (valor: string) => void, largura = "auto"): HTMLSelectElement {
  const s = document.createElement("select");
  s.title = t(titulo);
  s.setAttribute("aria-label", t(titulo));
  Object.assign(s.style, { border: `1px solid ${v("borda")}`, background: v("fundo"), color: v("botaoTexto"), borderRadius: "4px", padding: "2px 18px 2px 6px", font: "inherit", height: "26px", boxSizing: "border-box", width: largura, maxWidth: "160px", textOverflow: "ellipsis",
    appearance: "none", backgroundImage: `url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='10' height='6'%3E%3Cpath d='M1 1l4 4 4-4' fill='none' stroke='%23888' stroke-width='1.5'/%3E%3C/svg%3E")`, backgroundRepeat: "no-repeat", backgroundPosition: idiomaDaDireita() ? "6px center" : "right 6px center" });
  if (idiomaDaDireita()) s.style.padding = "2px 6px 2px 18px";
  for (const [rotulo, valor] of opcoes) s.append(new Option(t(rotulo), valor));
  s.addEventListener("change", () => aoMudar(s.value));
  return s;
}

const linha = (...itens: HTMLElement[]): HTMLElement => {
  const d = document.createElement("div");
  Object.assign(d.style, { display: "flex", gap: "2px", alignItems: "center" });
  d.append(...itens);
  return d;
};

const coluna = (...itens: HTMLElement[]): HTMLElement => {
  const d = document.createElement("div");
  Object.assign(d.style, { display: "flex", flexDirection: "column", gap: itens.length > 2 ? "0" : "8px", justifyContent: "center" });
  // três andares ocupam a mesma altura de dois
  if (itens.length > 2) for (const b of itens) Object.assign(b.style, { height: "21px", justifyContent: "flex-start" });
  d.append(...itens);
  return d;
};

const espaco = (largura: number): HTMLElement => {
  const d = document.createElement("span");
  d.style.width = `${largura}px`;
  return d;
};

const semDivisa = (g: HTMLElement): HTMLElement => {
  Object.assign(g.style, { borderRight: "none", paddingRight: "0" });
  return g;
};

function grupo(...itens: HTMLElement[]): HTMLElement {
  const g = document.createElement("div");
  Object.assign(g.style, { display: "flex", gap: "4px", alignItems: "center", flexShrink: "0", minHeight: "66px", padding: "0 6px", borderRight: `1px solid ${v("borda")}` });
  g.dataset.u2Grupo = "";
  g.append(...itens);
  return g;
}

/** Botão grande ↔ uma linha pequena (ícone ao lado do nome), para caber três na altura de um. */
function apertarBotao(b: HTMLElement, sim: boolean): void {
  Object.assign(b.style, sim
    ? { flexDirection: "row", gap: "5px", padding: "0 5px", height: "20px", justifyContent: "flex-start" }
    : { flexDirection: "column", gap: "3px", padding: "4px 4px 2px", height: "66px", justifyContent: "flex-start" });
  b.dataset.u2Apertado = sim ? "1" : "";
  if (b.dataset.nome) escreverRotulo(b, sim ? (b.dataset.curto ?? b.dataset.nome) : b.dataset.nome);
  const glifo = b.firstElementChild as HTMLElement | null;
  if (glifo?.tagName === "SPAN" && glifo.dataset.rotulo === undefined) Object.assign(glifo.style, sim ? { height: "18px", lineHeight: "18px", fontSize: "12px" } : { height: "26px", lineHeight: "26px", fontSize: "17px" });
  const desenho = b.querySelector<SVGElement>("svg");
  if (desenho && b.childElementCount > 1) Object.assign(desenho.style, sim ? { width: "15px", height: "15px", flex: "none" } : { width: "", height: "" });
}

/** Trocar de guia ou abrir uma janela que escreve no que está sendo digitado não encerra a edição da célula. */
const ficarNaEdicao = (e: Event): void => e.preventDefault();
const semTirarOFoco = (b: HTMLElement): HTMLElement => {
  b.addEventListener("mousedown", ficarNaEdicao);
  return b;
};

function apertarGrupo(g: HTMLElement, sim: boolean): void {
  if ((g.dataset.u2Apertado === "1") === sim) return;
  g.dataset.u2Apertado = sim ? "1" : "";
  Object.assign(g.style, sim ? { display: "grid", gridTemplateRows: "repeat(3, 20px)", gridAutoFlow: "column", gridAutoColumns: "max-content", gap: "0 2px", alignContent: "center" } : { display: "flex", gridTemplateRows: "", gridAutoFlow: "", gridAutoColumns: "", gap: "4px" });
  for (const b of Array.from(g.querySelectorAll<HTMLElement>("[data-u2-grande]"))) apertarBotao(b, sim);
}

/**
 * Faz a guia caber na largura, como o Excel: aperta os grupos, do fim para o começo, só até caber.
 * No dedo não: botão pequeno é difícil de acertar, e a faixa rola.
 */
function encaixar(cartao: HTMLElement, apertar: boolean): void {
  const grupos = Array.from(cartao.querySelectorAll<HTMLElement>("[data-u2-grupo]"));
  const cedem = Array.from(cartao.querySelectorAll<HTMLElement>("[data-u2-cede] [data-rotulo]"));
  for (const g of grupos) apertarGrupo(g, false);
  for (const c of cedem) c.style.display = "";
  const rotulos = Array.from(cartao.querySelectorAll<HTMLElement>("[data-rotulo]"));
  for (const r of rotulos) Object.assign(r.style, { maxWidth: "", overflow: "", textOverflow: "" });
  if (!apertar || !cartao.clientWidth || (typeof matchMedia === "function" && matchMedia("(pointer: coarse)").matches)) return;
  const sobra = (): boolean => cartao.scrollWidth > cartao.clientWidth + 1;
  for (const c of cedem) {
    if (!sobra()) return;
    c.style.display = "none"; // fica o ícone, com o nome na dica
  }
  for (const g of grupos.reverse()) {
    if (!sobra()) return;
    if (g.querySelectorAll("[data-u2-grande]").length > 1) apertarGrupo(g, true);
  }
  // idiomas de palavras compridas: os nomes maiores são cortados com reticências (inteiros na dica)
  for (const max of [120, 100, 84, 70]) {
    if (!sobra()) return;
    for (const r of rotulos) Object.assign(r.style, { maxWidth: `${max}px`, overflow: "hidden", textOverflow: "ellipsis" });
  }
}

/** Texto, ação e, nos menus de escolha, se é a opção em uso (ganha um ✓). */
type ItemMenu = [string, () => void, boolean?] | "-";

export type AcaoTabela = { estilo: string } | "criar" | "totais" | "zebradas" | "primeira" | "ultima" | "remover";
export interface EstadoTabela {
  nome: string;
  totais: boolean;
  zebradas: boolean;
  primeira: boolean;
  ultima: boolean;
}

export function criarFaixa(a: AcoesFaixa): Faixa {
  const raiz = document.createElement("div");
  Object.assign(raiz.style, { background: v("faixaBg"), borderBottom: `1px solid ${v("faixaBorda")}`, font: "12px system-ui, sans-serif", color: v("botaoTexto"), padding: "4px 8px 8px" });
  const abas = document.createElement("div");
  Object.assign(abas.style, { display: "flex", gap: "2px", padding: "0 4px 4px" });
  const cartao = document.createElement("div");
  Object.assign(cartao.style, { display: "flex", alignItems: "center", padding: "6px 4px", minHeight: "66px", overflowX: "auto", overflowY: "hidden", background: v("fundo"), border: `1px solid ${v("borda")}`, borderRadius: "10px" });

  // ---- menus suspensos
  let menuAberto: HTMLElement | null = null;
  const fecharMenu = (): void => {
    menuAberto?.remove();
    menuAberto = null;
  };
  const abrirPopup = (ancora: HTMLElement, conteudo: HTMLElement): void => {
    conteudo.dataset.u2Popup = "";
    fecharMenu();
    const r = ancora.getBoundingClientRect();
    Object.assign(conteudo.style, { position: "fixed", left: `${r.left}px`, top: `${r.bottom + 2}px`, zIndex: "50", background: v("fundo"), border: `1px solid ${v("borda")}`, borderRadius: "6px", boxShadow: "0 4px 14px rgba(0,0,0,.2)", padding: "4px", font: "12px system-ui, sans-serif", color: v("botaoTexto") });
    raiz.append(conteudo);
    menuAberto = conteudo;
    const fora = (e: Event): void => {
      if (menuAberto && !menuAberto.contains(e.target as Node)) {
        fecharMenu();
        document.removeEventListener("pointerdown", fora, true);
      }
    };
    setTimeout(() => document.addEventListener("pointerdown", fora, true), 0);
  };
  const menu = (ancora: HTMLElement, itens: ItemMenu[]): void => {
    const m = document.createElement("div");
    Object.assign(m.style, { minWidth: "170px", maxHeight: "70vh", overflowY: "auto" });
    for (const it of itens) {
      if (it === "-") {
        const s = document.createElement("div");
        s.style.cssText = `height:1px;margin:4px 0;background:${v("borda")}`;
        m.append(s);
        continue;
      }
      const b = document.createElement("button");
      b.type = "button";
      b.textContent = dicaComAtalho(t(it[0]), it[0]);
      b.dataset.u2Item = "";
      if (it[2] !== undefined) {
        const marca = document.createElement("span");
        marca.textContent = it[2] ? "✓" : "";
        marca.setAttribute("aria-hidden", "true");
        Object.assign(marca.style, { display: "inline-block", width: "18px" });
        b.prepend(marca);
        if (it[2]) b.setAttribute("aria-current", "true");
      }
      Object.assign(b.style, { display: "block", width: "100%", textAlign: "left", border: "none", background: "transparent", color: "inherit", font: "inherit", padding: "5px 10px", borderRadius: "4px", cursor: "pointer" });
      b.addEventListener("mouseenter", () => (b.style.background = v("hover")));
      b.addEventListener("mouseleave", () => (b.style.background = "transparent"));
      b.addEventListener("click", () => {
        fecharMenu();
        it[1]();
        ed?.devolverFoco();
      });
      m.append(b);
    }
    abrirPopup(ancora, m);
  };
  const paleta = (ancora: HTMLElement, aoEscolher: (cor: string | null) => void, semCor: string | null): void => {
    const m = document.createElement("div");
    const grade = document.createElement("div");
    grade.dataset.u2Cores = "";
    grade.style.cssText = "display:grid;grid-template-columns:repeat(12,18px);gap:3px;padding:4px";
    for (const c of CORES_DA_FAIXA) {
      const s = document.createElement("button");
      s.type = "button";
      s.title = c;
      s.style.cssText = `width:18px;height:18px;border:1px solid ${v("borda")};border-radius:3px;background:${c};cursor:pointer;padding:0`;
      s.addEventListener("click", () => {
        fecharMenu();
        aoEscolher(c);
        ed?.devolverFoco();
      });
      grade.append(s);
    }
    m.append(grade);
    if (semCor !== null) {
      const b = document.createElement("button");
      b.type = "button";
      b.textContent = semCor;
      Object.assign(b.style, { display: "block", width: "100%", textAlign: "left", border: "none", background: "transparent", color: "inherit", font: "inherit", padding: "5px 8px", cursor: "pointer" });
      b.addEventListener("click", () => {
        fecharMenu();
        aoEscolher(null);
        ed?.devolverFoco();
      });
      m.append(b);
    }
    const personalizada = document.createElement("input");
    personalizada.type = "color";
    personalizada.title = t("Outra cor");
    personalizada.style.cssText = "width:100%;height:24px;border:none;padding:0;margin-top:2px;background:transparent";
    personalizada.addEventListener("change", () => {
      fecharMenu();
      aoEscolher(personalizada.value);
      ed?.devolverFoco();
    });
    m.append(personalizada);
    abrirPopup(ancora, m);
  };

  const ed = a.edicao;
  const depois = (f: () => void) => () => {
    f();
    ed?.devolverFoco();
  };

  // ---- controles que precisam de estado
  let manual = false;
  const bCopiar = botao("Copiar", "Copia a seleção (Ctrl+C)", a.copiar, { icone: "copiar" });
  const bColunas = botao("Ajustar colunas", "Ajusta a largura de todas as colunas ao conteúdo", a.ajustarColunas, { icone: "larguras", grande: true, rotulo: "Ajustar colunas" });
  const bLinhas = botao("Ajustar linhas", "Ajusta a altura de todas as linhas ao conteúdo", a.ajustarLinhas, { icone: "alturas", grande: true, rotulo: "Ajustar linhas" });
  const bMenos = botao("−", "Diminuir zoom", a.zoomMenos, { texto: "−" });
  const bZoom = botao("100%", "Voltar para 100%", a.zoom100, { texto: "100%" });
  bZoom.style.minWidth = "52px";
  const bMais = botao("+", "Aumentar zoom", a.zoomMais, { texto: "+" });
  const bGrade = botao("Linhas de grade", "Mostra ou esconde as linhas de grade", a.alternarGrade, { icone: "grade", grande: true, rotulo: "Linhas de grade" });
  const bCab = botao("Cabeçalhos", "Mostra ou esconde as letras das colunas e os números das linhas", a.alternarCabecalhos, { icone: "cabecalhos", grande: true, rotulo: "Cabeçalhos" });
  const bBarra = botao("Barra de fórmulas", "Mostra ou esconde a barra com o conteúdo da célula", a.alternarBarraDeFormula, { texto: "fx", grande: true, rotulo: "Barra de fórmulas" });
  const bTema = botao("Tema escuro", "Alterna entre o tema claro e o escuro", a.alternarTema, { icone: "tema", grande: true, rotulo: "Tema escuro" });
  const bZoomSel = botao("Zoom na seleção", "Ajusta o zoom para a seleção encher a tela", a.zoomSelecao, { icone: "lupa", grande: true, rotulo: "Zoom na seleção" });
  const bDividir = botao("Dividir janela", "Divide a tela em painéis que rolam separados, na célula selecionada (F6 passa de um para o outro)", a.alternarDivisao, { icone: "dividir", grande: true, rotulo: "Dividir janela" });
  const bPaginas = botao("Quebras de página", "Mostra onde cada página impressa começa e termina", a.alternarPaginas, { icone: "area", grande: true, rotulo: "Quebras de página" });
  const bCongLinha = botao("Congelar linha de cima", "Mantém visível só a primeira linha", () => a.congelarPrimeira("linha"), { icone: "congelar", grande: true, rotulo: "Linha de cima" });
  const bCongColuna = botao("Congelar primeira coluna", "Mantém visível só a primeira coluna", () => a.congelarPrimeira("coluna"), { icone: "congelar", grande: true, rotulo: "Primeira coluna" });
  const bImprimir = botao("Imprimir", "Imprime a aba ou salva em PDF (Ctrl+P). Usa a área de impressão, se houver", a.imprimir, { icone: "imprimir", grande: true, rotulo: "Imprimir" });
  const bCongelar = botao("Congelar painéis", "Mantém visíveis as linhas acima e as colunas à esquerda da célula selecionada", a.alternarCongelar, { icone: "congelar", grande: true, rotulo: "Congelar painéis" });

  const ctl: Partial<Record<"desfazer" | "refazer" | "n" | "i" | "u" | "t" | "esq" | "cen" | "dir" | "topo" | "meio" | "baixo" | "quebra" | "mesclar" | "pincel" | "verFormulas", HTMLButtonElement>> & {
    fonte?: HTMLSelectElement; tamanho?: HTMLSelectElement; formato?: HTMLSelectElement; barraFonte?: HTMLElement; barraFundo?: HTMLElement;
  } = {};
  const dependemDeSelecao: HTMLButtonElement[] = [];
  const g = (b: HTMLButtonElement): HTMLButtonElement => {
    dependemDeSelecao.push(b);
    return b;
  };

  let inicio: HTMLElement[] = [];
  /** Botões repetidos na linha do modo compacto. */
  let rapidos: HTMLButtonElement[] = [];
  let atalhos: HTMLButtonElement[] = [bCopiar, bMenos, bMais, bImprimir];
  let dados: HTMLElement[] = [];
  let inserir: HTMLElement[] = [];
  let layout: HTMLElement[] = [];
  let formulas: HTMLElement[] = [];
  let revisao: HTMLElement[] = [];
  let desenvolvedor: HTMLElement[] = [];
  if (ed) {
    ctl.desfazer = botao("Desfazer", "Desfaz a última alteração (Ctrl+Z)", depois(ed.desfazer), { icone: "desfazer" });
    ctl.refazer = botao("Refazer", "Refaz o que foi desfeito (Ctrl+Y)", depois(ed.refazer), { icone: "refazer" });
    const salvar = botao(ed.rotuloSalvar ?? "Salvar .xlsx", ed.rotuloSalvar ? "Salva a planilha (Ctrl+S)" : "Baixa a planilha como arquivo do Excel (Ctrl+S)", depois(ed.salvar), { icone: "salvar", rotulo: "Salvar" });
    const colar = g(botao("Colar", "Cola o que está na área de transferência (Ctrl+V)", depois(ed.colar), { icone: "colar", grande: true, rotulo: "Colar" }));
    const recortar = g(botao("Recortar", "Recorta a seleção (Ctrl+X)", depois(ed.recortar), { icone: "recortar" }));
    ctl.pincel = g(botao("Pincel de formatação", "Copia a formatação da célula e aplica na próxima seleção", depois(ed.pincel), { icone: "pincel" }));
    dependemDeSelecao.push(bCopiar);

    ctl.fonte = seletor("Fonte", FONTES_DA_FAIXA.map((f) => [f, f] as [string, string]), (x) => {
      if (x !== "__computador") return depois(() => ed.fonte(x))();
      ctl.fonte!.value = fonteAtual;
      ed.fontesDoComputador(); // direto do evento: o navegador só pede permissão a partir de um clique
    }, "112px");
    ctl.tamanho = seletor("Tamanho da fonte", TAMANHOS_DA_FAIXA.map((n) => [String(n), String(n)] as [string, string]), (x) => depois(() => ed.tamanho(Number(x)))(), "52px");
    const maisF = g(botao("Aumentar fonte", "Aumenta o tamanho da fonte", depois(() => ed.tamanhoPasso(1)), { icone: "maisFonte" }));
    const menosF = g(botao("Diminuir fonte", "Diminui o tamanho da fonte", depois(() => ed.tamanhoPasso(-1)), { icone: "menosFonte" }));
    ctl.n = g(botao("Negrito", "Negrito (Ctrl+B)", depois(() => ed.alternar("negrito")), { texto: "N" }));
    ctl.n.style.fontWeight = "700";
    ctl.i = g(botao("Itálico", "Itálico (Ctrl+I)", depois(() => ed.alternar("italico")), { texto: "I" }));
    ctl.i.style.fontStyle = "italic";
    ctl.u = g(botao("Sublinhado", "Sublinhado (Ctrl+U)", depois(() => ed.alternar("sublinhado")), { texto: "S" }));
    ctl.u.style.textDecoration = "underline";
    ctl.t = g(botao("Tachado", "Tachado", depois(() => ed.alternar("tachado")), { texto: "T" }));
    ctl.t.style.textDecoration = "line-through";
    const bBordas = g(botao("Bordas", "Bordas", (e) => menu(e.currentTarget as HTMLElement, [["Todas as bordas", () => ed.bordas("todas")], ["Contorno", () => ed.bordas("contorno")], ["Sem bordas", () => ed.bordas("nenhuma")]]), { icone: "borda", seta: true }));
    const comBarra = (b: HTMLButtonElement, cor: string): HTMLElement => {
      const barra = document.createElement("span");
      barra.style.cssText = `display:block;height:3px;width:16px;background:${cor};border-radius:1px;flex:none`;
      b.style.flexDirection = "column";
      b.style.gap = "0";
      b.append(barra);
      return barra;
    };
    const bFundo = g(botao("Cor de preenchimento", "Cor de preenchimento", (e) => paleta(e.currentTarget as HTMLElement, (c) => ed.corFundo(c), "Sem preenchimento"), { icone: "balde", seta: false }));
    ctl.barraFundo = comBarra(bFundo, "#ffff00");
    const bCorFonte = g(botao("Cor da fonte", "Cor da fonte", (e) => paleta(e.currentTarget as HTMLElement, (c) => c && ed.corFonte(c), null), { texto: "A" }));
    bCorFonte.style.fontWeight = "700";
    ctl.barraFonte = comBarra(bCorFonte, "#ff0000");

    ctl.topo = g(botao("Alinhar em cima", "Alinhar em cima", depois(() => ed.alinharV("top")), { icone: "topo" }));
    ctl.meio = g(botao("Centralizar verticalmente", "Alinhar no meio", depois(() => ed.alinharV("center")), { icone: "meio" }));
    ctl.baixo = g(botao("Alinhar embaixo", "Alinhar embaixo", depois(() => ed.alinharV("bottom")), { icone: "baixo" }));
    ctl.quebra = g(botao("Quebrar texto", "Quebra o texto em várias linhas dentro da célula", depois(ed.quebra), { icone: "quebra", rotulo: "Quebrar texto" }));
    ctl.quebra.dataset.u2Cede = "";
    const mOrientar = g(botao("Orientação do texto", "Texto inclinado ou vertical", (e) => menu(e.currentTarget as HTMLElement, [
      ["Horizontal", () => ed.orientar(0)], ["Ângulo no sentido anti-horário", () => ed.orientar(45)], ["Ângulo no sentido horário", () => ed.orientar(-45)],
      ["Texto vertical (empilhado)", () => ed.orientar(255)], ["Girar texto para cima", () => ed.orientar(90)], ["Girar texto para baixo", () => ed.orientar(-90)],
    ]), { icone: "orientacaoTexto" }));
    const recuoMenos = g(botao("Diminuir recuo", "Diminui o recuo do texto", depois(() => ed.recuo(-1)), { icone: "menosRecuo" }));
    const recuoMais = g(botao("Aumentar recuo", "Aumenta o recuo do texto", depois(() => ed.recuo(1)), { icone: "maisRecuo" }));
    ctl.esq = g(botao("Alinhar à esquerda", "Alinhar à esquerda", depois(() => ed.alinharH("left")), { icone: "esq" }));
    ctl.cen = g(botao("Centralizar", "Centralizar", depois(() => ed.alinharH("center")), { icone: "cen" }));
    ctl.dir = g(botao("Alinhar à direita", "Alinhar à direita", depois(() => ed.alinharH("right")), { icone: "dir" }));
    ctl.mesclar = g(botao("Mesclar", "Une as células selecionadas (ou desfaz a união)", depois(ed.mesclar), { icone: "mesclar", rotulo: "Mesclar e centralizar" }));
    ctl.mesclar.dataset.u2Cede = "";

    ctl.formato = seletor("Formato do número", [...FORMATOS_DA_FAIXA, ["Personalizado", "__outro"]], (x) => {
      if (x !== "__outro") depois(() => ed.formato(x))();
    }, "142px");
    const moeda = g(botao("Moeda", "Formato de moeda (R$)", depois(() => ed.formato('"R$" #,##0.00')), { texto: "R$" }));
    const pct = g(botao("Porcentagem", "Estilo de porcentagem", depois(() => ed.formato("0%")), { texto: "%" }));
    const mil = g(botao("Separador de milhar", "Separador de milhar", depois(() => ed.formato("#,##0.00")), { texto: "," }));
    const maisC = g(botao("Aumentar casas decimais", "Aumentar casas decimais", depois(() => ed.casas(1)), { texto: "+.0" }));
    const menosC = g(botao("Diminuir casas decimais", "Diminuir casas decimais", depois(() => ed.casas(-1)), { texto: "−.0" }));

    const mInserir = g(botao("Inserir", "Inserir linhas ou colunas", (e) => menu(e.currentTarget as HTMLElement, [["Inserir linha acima", () => ed.estrutura("inserirLinha")], ["Inserir coluna à esquerda", () => ed.estrutura("inserirColuna")], ["Inserir células…", () => ed.ferramenta("inserirCelulas")]]), { icone: "maisLinha", rotulo: "Inserir", seta: true }));
    const mExcluir = g(botao("Excluir", "Excluir linhas ou colunas", (e) => menu(e.currentTarget as HTMLElement, [["Excluir linhas", () => ed.estrutura("excluirLinha")], ["Excluir colunas", () => ed.estrutura("excluirColuna")], ["Excluir células…", () => ed.ferramenta("excluirCelulas")]]), { icone: "menosLinha", rotulo: "Excluir", seta: true }));
    const galeria = (ancora: HTMLElement): void => {
      const itens: ItemMenu[] = [];
      let grupoAtual = "";
      for (const x of ESTILOS_PRONTOS) {
        if (x.grupo !== grupoAtual) {
          if (grupoAtual) itens.push("-");
          grupoAtual = x.grupo;
        }
        itens.push([x.nome, () => ed.estiloPronto(x.nome)]);
      }
      // estilos próprios (do arquivo ou criados aqui)
      const proprios = ed.estilosProprios();
      if (proprios.length) {
        itens.push("-");
        for (const nome of proprios) itens.push([nome, () => ed.estiloPronto(nome)]);
      }
      itens.push("-", ["Novo estilo de célula…", () => ed.novoEstilo()]);
      menu(ancora, itens);
    };
    const mEstilos = g(botao("Estilos de célula", "Aplica um estilo pronto: título, bom, ruim, moeda…", (e) => galeria(e.currentTarget as HTMLElement), { icone: "estilos", grande: true, rotulo: "Estilos de célula", curto: "Estilos", seta: true }));
    const mFormato = g(botao("Formatar", "Tamanho, ocultar, reexibir e estilos de célula", (e) => { const ancora = e.currentTarget as HTMLElement; menu(ancora, [["Sublinhado duplo", () => ed.letra("duplo")], ["Sobrescrito", () => ed.letra("sobrescrito")], ["Subscrito", () => ed.letra("subscrito")], ["Cor da aba…", () => ed.ferramenta("corDaAba")], "-", ["Mesclar através (cada linha)", () => ed.ferramenta("mesclarAtraves")], "-", ["Ajustar largura das colunas", a.ajustarColunas], ["Ajustar altura das linhas", a.ajustarLinhas], "-", ["Ocultar linhas", () => ed.ocultar("linhas", true)], ["Reexibir linhas", () => ed.ocultar("linhas", false)], ["Ocultar colunas", () => ed.ocultar("colunas", true)], ["Reexibir colunas", () => ed.ocultar("colunas", false)]]); }, { icone: "larguras", rotulo: "Formatar", seta: true }));

    const soma = g(botao("Soma automática", "Soma automática (Σ)", depois(ed.autoSoma), { icone: "soma" }));
    const mPreencher = g(botao("Preencher", "Preencher para baixo ou à direita", (e) => menu(e.currentTarget as HTMLElement, [["Para baixo (Ctrl+D)", () => ed.preencher("baixo")], ["À direita (Ctrl+R)", () => ed.preencher("direita")], ["Série…", () => ed.ferramenta("serie")]]), { icone: "preencherBaixo", seta: true }));
    const mLimpar = g(botao("Limpar", "Limpar", (e) => menu(e.currentTarget as HTMLElement, [["Limpar tudo", () => ed.limpar("tudo")], ["Limpar conteúdo (Delete)", () => ed.limpar("conteudo")], ["Limpar formatos", () => ed.limpar("formatos")]]), { icone: "limpar", seta: true }));
    const mCondicional = g(botao("Formatação condicional", "Realça células conforme o valor", (e) => menu(e.currentTarget as HTMLElement, [
      ["Maior que…", () => ed.condicional("maior")], ["Menor que…", () => ed.condicional("menor")], ["Entre…", () => ed.condicional("entre")], ["Igual a…", () => ed.condicional("igual")], ["Texto que contém…", () => ed.condicional("contem")], ["Valores duplicados", () => ed.condicional("duplicados")], "-",
      ["10 maiores", () => ed.condicional("top10")], ["Acima da média", () => ed.condicional("acimaMedia")], "-",
      ["Barras de dados", () => ed.condicional("barras")], ["Escala de cores", () => ed.condicional("escala")], ["Conjunto de ícones", () => ed.condicional("icones")], "-",
      ["Gerenciar regras…", () => ed.ferramenta("regras")], ["Limpar regras da seleção", () => ed.limparCondicional("selecao")], ["Limpar regras da planilha", () => ed.limparCondicional("planilha")],
    ]), { icone: "condicional", grande: true, rotulo: "Formatação condicional", curto: "Condicional", seta: true }));
    const itensTabela = (): ItemMenu[] => {
      const t = ed.estadoTabela();
      const estilos: ItemMenu[] = ESTILOS_DE_TABELA.map(([nome, rotulo]) => [rotulo, () => ed.tabela({ estilo: nome })]);
      if (!t) return estilos;
      const marca = (x: boolean, r: string): string => `${x ? "✓ " : "    "}${r}`;
      return [...estilos, "-", [marca(t.totais, "Linha de totais"), () => ed.tabela("totais")], [marca(t.zebradas, "Linhas em faixas"), () => ed.tabela("zebradas")], [marca(t.primeira, "Primeira coluna em negrito"), () => ed.tabela("primeira")], [marca(t.ultima, "Última coluna em negrito"), () => ed.tabela("ultima")], "-", [`Converter ${t.nome} em intervalo`, () => ed.tabela("remover")]];
    };
    const mTabela = g(botao("Formatar como tabela", "Formatar como tabela: cabeçalho, filtro e linhas em faixas (Ctrl+T)", (e) => menu(e.currentTarget as HTMLElement, itensTabela()), { icone: "tabela", grande: true, rotulo: "Formatar como tabela", curto: "Tabela", seta: true }));
    const mOrdenar = g(botao("Classificar e filtrar", "Classificar", (e) => menu(e.currentTarget as HTMLElement, [["Classificar de A a Z", () => ed.ordenar(true)], ["Classificar de Z a A", () => ed.ordenar(false)], ["Classificação personalizada…", () => ed.ordenarPersonalizado()], "-", ["Filtro (Ctrl+Shift+L)", () => ed.filtro()]]), { icone: "az", rotulo: "Classificar e filtrar", curto: "Classificar", grande: true, seta: true }));
    const mLocalizar = g(botao("Localizar e selecionar", "Localizar, substituir e ir para células de um tipo", (e) => menu(e.currentTarget as HTMLElement, [["Localizar (Ctrl+F)", () => ed.localizar(false)], ["Substituir (Ctrl+H)", () => ed.localizar(true)], ["Ir para especial…", () => ed.ferramenta("irParaEspecial")]]), { icone: "localizar", grande: true, rotulo: "Localizar e selecionar", curto: "Localizar", seta: true }));

    inicio = [
      grupo(colar, coluna(recortar, bCopiar, ctl.pincel)),
      grupo(coluna(linha(ctl.fonte, ctl.tamanho, maisF, menosF), linha(ctl.n, ctl.i, ctl.u, ctl.t, bBordas, bFundo, bCorFonte))),
      grupo(coluna(linha(ctl.topo, ctl.meio, ctl.baixo, mOrientar, espaco(26), ctl.quebra), linha(ctl.esq, ctl.cen, ctl.dir, recuoMenos, recuoMais, ctl.mesclar))),
      grupo(coluna(linha(ctl.formato), linha(moeda, pct, mil, maisC, menosC))),
      grupo(mCondicional, mTabela, mEstilos),
      grupo(coluna(mInserir, mExcluir, mFormato)),
      semDivisa(grupo(coluna(soma, mPreencher, mLimpar))),
      grupo(mOrdenar, mLocalizar),
    ];
    const grandes = (rot: string, titulo: string, ic: string, acao: () => void): HTMLButtonElement => g(botao(rot, titulo, depois(acao), { icone: ic, grande: true, rotulo: rot }));
    dados = [
      grupo(
        grandes("Validação", "Limita o que pode ser digitado nas células selecionadas (lista suspensa, números, datas...)", "validar", () => ed.validacao()),
        g(botao("Remover validação", "Tira a validação das células selecionadas", depois(() => ed.limparValidacao()), { icone: "semSetas", grande: true, rotulo: "Remover" })),
        g(botao("Dados inválidos", "Circula as células que não seguem a validação", (e) => menu(e.currentTarget as HTMLElement, [["Circular dados inválidos", () => ed.ferramenta("circularInvalidos")], ["Limpar círculos", () => ed.ferramenta("limparCirculos")]]), { icone: "circulo", grande: true, rotulo: "Dados inválidos", seta: true })),
      ),
      grupo(
        g(botao("Agrupar", "Agrupa as linhas ou colunas selecionadas: dá para recolher e expandir o grupo", (e) => menu(e.currentTarget as HTMLElement, [["Agrupar linhas selecionadas", () => ed.grupo("agruparLinhas")], ["Agrupar colunas selecionadas", () => ed.grupo("agruparColunas")]]), { icone: "agrupar", grande: true, rotulo: "Agrupar", seta: true })),
        g(botao("Desagrupar", "Tira um nível de agrupamento das linhas ou colunas selecionadas", (e) => menu(e.currentTarget as HTMLElement, [["Desagrupar linhas selecionadas", () => ed.grupo("desagruparLinhas")], ["Desagrupar colunas selecionadas", () => ed.grupo("desagruparColunas")]]), { icone: "desagrupar", grande: true, rotulo: "Desagrupar", seta: true })),
        g(botao("Mostrar nível", "Mostra só até um nível dos grupos (1 = tudo recolhido)", (e) => {
          const n = ed.niveisDeGrupo();
          const itens: ItemMenu[] = [];
          for (const eixo of ["linhas", "colunas"] as const) {
            if (!n[eixo]) continue;
            if (itens.length) itens.push("-");
            for (let i = 1; i <= n[eixo] + 1; i++) itens.push([`Nível ${i} das ${eixo}`, () => ed.grupo({ nivel: eixo, n: i })]);
          }
          menu(e.currentTarget as HTMLElement, itens.length ? itens : [["Nenhum grupo ainda", () => undefined]]);
        }, { icone: "nivel", grande: true, rotulo: "Nível", seta: true })),
      ),
      grupo(grandes("Filtro", "Liga ou desliga o filtro na tabela selecionada (Ctrl+Shift+L)", "funil", () => ed.filtro()), grandes("Localizar", "Localizar e substituir (Ctrl+F / Ctrl+H)", "lupa", () => ed.localizar(true)), grandes("Filtro avançado", "Filtra ou copia por critérios escritos na planilha, e tira registros repetidos", "funil", () => ed.ferramenta("filtroAvancado"))),
      grupo(grandes("Classificar A→Z", "Ordena as linhas da seleção pela coluna da célula ativa, do menor para o maior", "az", () => ed.ordenar(true)), grandes("Classificar Z→A", "Ordena as linhas da seleção pela coluna da célula ativa, do maior para o menor", "za", () => ed.ordenar(false)), grandes("Personalizada", "Classifica por mais de uma coluna (ex.: setor e depois nome)", "az", () => ed.ordenarPersonalizado())),
      grupo(grandes("Atualizar", "Refaz a tabela dinâmica desta aba com os dados de agora", "atualizar", () => ed.atualizarDinamica())),
      grupo(grandes("Remover duplicados", "Apaga as linhas repetidas da seleção, mantendo a primeira", "duplicados", () => ed.removerDuplicados()), grandes("Texto para colunas", "Divide o texto de uma coluna em várias, por um separador (vírgula, ponto e vírgula…)", "colunasTexto", () => ed.textoParaColunas()), grandes("Subtotal", "Põe o total de cada grupo (as linhas seguidas com o mesmo valor na coluna da célula ativa) e o total geral. Classifique antes", "subtotal", () => ed.subtotal()), grandes("Consolidar", "Junta vários intervalos, de uma ou mais abas, num resumo só", "consolidar", () => ed.ferramenta("consolidar"))),
      grupo(
        g(botao("Teste de hipóteses", "O que acontece se… : cenários, atingir meta e tabela de dados", (e) => menu(e.currentTarget as HTMLElement, [["Cenários…", () => ed.ferramenta("cenarios")], ["Atingir meta…", () => ed.ferramenta("atingirMeta")], ["Tabela de dados…", () => ed.ferramenta("tabelaDeDados")]]), { icone: "alvo", grande: true, rotulo: "Hipóteses", seta: true })),
        grandes("Previsão", "Continua uma série de datas e valores para a frente, com a faixa de confiança, numa aba nova", "gLinha", () => ed.ferramenta("previsao")),
        g(botao("Análise", "Solver e ferramentas de estatística", (e) => menu(e.currentTarget as HTMLElement, [["Solver…", () => ed.ferramenta("solver")], ["Análise de dados…", () => ed.ferramenta("analiseDeDados")]]), { icone: "gHistograma", grande: true, rotulo: "Análise", seta: true })),
      ),
      grupo(grandes("Para baixo", "Repete a primeira linha da seleção nas outras (Ctrl+D)", "preencherBaixo", () => ed.preencher("baixo")), grandes("À direita", "Repete a primeira coluna da seleção nas outras (Ctrl+R)", "direita", () => ed.preencher("direita")), grandes("Relâmpago", "Preenchimento relâmpago (Ctrl+E): digite um ou dois exemplos e o resto da coluna segue o padrão (ex.: o sobrenome a partir do nome completo)", "relampago", () => ed.relampago())),
    ];
    inserir = [
      grupo(grandes("Tabela dinâmica", "Resume os dados selecionados numa aba nova: campos nas linhas e colunas, valores e filtros. Numa tabela dinâmica, edita os campos", "tabela", () => ed.dinamica()), grandes("Tabela", "Transforma a seleção em tabela, com cabeçalho e filtro (Ctrl+T)", "tabela", () => ed.tabela("criar")), grandes("Segmentação", "Um painel de botões que filtra a tabela ou a tabela dinâmica", "funil", () => ed.segmentacao())),
      grupo(
        grandes("Imagem", "Insere uma imagem do computador na célula ativa", "imagem", () => ed.imagem()),
        grandes("Colocar na célula", "Imagem dentro da célula ativa, como conteúdo: acompanha a célula ao classificar, filtrar, inserir e excluir", "imagem", () => ed.imagemNaCelula()),
        grandes("Ícones", "Desenhos prontos (pessoas, setas, avisos…) na cor que você escolher", "icones", () => ed.ferramenta("icones")),
        g(botao("Formas", "Retângulos, elipses, setas, linhas… na célula ativa", (e) => menu(e.currentTarget as HTMLElement, [...FORMAS.map(([t, n]) => [n, () => ed.forma(t)] as [string, () => void]), "-", ...LINHAS.map(([t, n]) => [n, () => ed.forma(t)] as [string, () => void]), "-", ["Formatar forma", () => ed.formatarForma()]]), { icone: "formas", grande: true, rotulo: "Formas", seta: true })),
        grandes("Caixa de texto", "Um quadro de texto solto sobre a planilha; já abre para escrever", "caixaTexto", () => ed.forma("caixa")),
        g(botao("WordArt", "Texto grande com cor, contorno, sombra e forma de arco ou onda. Com um texto solto selecionado, muda o estilo dele", () => ed.ferramenta("wordart"), { icone: "wordart", grande: true, rotulo: "WordArt" })),
        g(botao("Equação", "Escreve uma equação matemática: frações, raízes, somatórios, matrizes…", () => ed.ferramenta("equacao"), { icone: "equacao", grande: true, rotulo: "Equação" })),
        g(botao("Desenhar", "Risca à mão sobre a planilha com caneta ou marca-texto, e apaga com a borracha", () => ed.ferramenta("desenhar"), { icone: "desenhar", grande: true, rotulo: "Desenhar" })),
        grandes("Link", "Liga a célula a um site, e-mail ou outra parte da planilha (Ctrl+K)", "link", () => ed.link()),
        g(botao("Minigráfico", "Um gráfico pequeno dentro da célula, com os dados de uma linha ou coluna", (e) => menu(e.currentTarget as HTMLElement, [
        ["Linha", () => ed.minigrafico("line")], ["Colunas", () => ed.minigrafico("column")], ["Ganhos/perdas", () => ed.minigrafico("stacked")], "-",
        ["Editar minigráfico…", () => ed.minigrafico("editar")], ["Limpar minigráficos da seleção", () => ed.minigrafico("limpar")],
      ]), { icone: "mini", grande: true, rotulo: "Minigráfico", seta: true })),
        semTirarOFoco(grandes("Símbolo", "Insere um símbolo no texto: moedas, setas, letras gregas, matemática…", "omega", () => ed.ferramenta("simbolo"))),
        grandes("Caixa de seleção", "Uma caixa para marcar em cada célula selecionada: vale VERDADEIRO ou FALSO nas fórmulas", "caixaMarcada", () => ed.caixasDeSelecao()),
      ),
      grupo(
        grandes("Recomendados", "Mostra os gráficos que combinam com os dados selecionados, já prontos", "gCombo", () => ed.ferramenta("graficosRecomendados")),
        grandes("Gráfico dinâmico", "Gráfico com os dados da tabela dinâmica desta aba; muda junto com ela", "gColuna", () => ed.graficoDinamico()),
        grandes("Colunas", "Gráfico de colunas com os dados selecionados", "gColuna", () => ed.grafico("coluna")),
        grandes("Barras", "Gráfico de barras com os dados selecionados", "gBarra", () => ed.grafico("barra")),
        grandes("Linhas", "Gráfico de linhas com os dados selecionados", "gLinha", () => ed.grafico("linha")),
        grandes("Áreas", "Gráfico de áreas com os dados selecionados", "gArea", () => ed.grafico("area")),
        grandes("Pizza", "Gráfico de pizza com os dados selecionados", "gPizza", () => ed.grafico("pizza")),
        grandes("Dispersão", "Gráfico de dispersão (X e Y) com os dados selecionados", "gDispersao", () => ed.grafico("dispersao")),
        grandes("Combinação", "Colunas e linha juntas: a 1ª série em colunas, as outras em linha", "gCombo", () => ed.grafico("combinacao")),
        grandes("Cascata", "Gráfico de cascata: entradas e saídas acumuladas", "gCascata", () => ed.grafico("cascata")),
        grandes("Rosca", "Gráfico de rosca: a parte de cada um no total", "gRosca", () => ed.grafico("rosca")),
        g(botao("Estatísticos", "Histograma, Pareto e caixa: como os valores se distribuem", (e) => menu(e.currentTarget as HTMLElement, [["Histograma", () => ed.grafico("histograma")], ["Pareto", () => ed.grafico("pareto")], ["Caixa (quartis)", () => ed.grafico("caixa")]]), { icone: "gHistograma", grande: true, rotulo: "Estatísticos", seta: true })),
        g(botao("Hierarquia e funil", "Treemap, explosão solar e funil", (e) => menu(e.currentTarget as HTMLElement, [["Treemap", () => ed.grafico("treemap")], ["Explosão solar", () => ed.grafico("explosao")], ["Funil", () => ed.grafico("funil")]]), { icone: "gTreemap", grande: true, rotulo: "Hierarquia", seta: true })),
        g(botao("Mais gráficos", "Ações, bolhas e radar", (e) => menu(e.currentTarget as HTMLElement, [["Ações (alta, baixa e fechamento)", () => ed.grafico("acoes")], ["Bolhas (X, Y e tamanho)", () => ed.grafico("bolhas")], ["Radar (teia)", () => ed.grafico("radar")]]), { icone: "gRadar", grande: true, rotulo: "Mais", seta: true })),
        grandes("Editar gráfico", "Título, tipo, legenda, séries, cores e limites do eixo do gráfico selecionado (ou dê dois cliques nele)", "gCombo", () => ed.editarGrafico()),
      ),
    ];
    const pagina = (rot: string, titulo: string, ic: string, itens: () => ItemMenu[]): HTMLButtonElement =>
      g(botao(rot, titulo, (e) => menu(e.currentTarget as HTMLElement, itens()), { icone: ic, grande: true, rotulo: rot }));
    const configPagina = grupo(
      pagina("Orientação", "Página em pé (retrato) ou deitada (paisagem)", "orientacao", () => [["Retrato", () => ed.pagina("retrato")], ["Paisagem", () => ed.pagina("paisagem")]]),
      pagina("Área de impressão", "Imprime só as células selecionadas", "area", () => [["Definir área de impressão", () => ed.pagina("area")], ["Limpar área de impressão", () => ed.pagina("limparArea")]]),
      pagina("Imprimir títulos", "Repete linhas no alto de cada página impressa", "tabela", () => [["Repetir as linhas selecionadas", () => ed.pagina("repetir")], ["Não repetir linhas", () => ed.pagina("limparRepetir")]]),
      pagina("Quebras", "Começa uma página nova na célula ativa (acima da linha e à esquerda da coluna)", "area", () => [["Inserir quebra de página", () => ed.pagina("quebra")], ["Remover quebra de página", () => ed.pagina("semQuebra")], ["Redefinir todas as quebras", () => ed.pagina("limparQuebras")]]),
      grandes("Margens e papel", "Margens da página e tamanho do papel (A4, Carta…)", "area", () => ed.pagina("margens")),
      grandes("Cabeçalho e rodapé", "Texto no alto e no pé de cada página impressa: número da página, data, nome da aba…", "area", () => ed.pagina("cabecalho")),
      grandes("Ajustar à largura", "Encolhe para caber na largura de uma página (clique de novo para desfazer)", "direita", () => ed.pagina("ajustar")),
    );
    layout = [
      configPagina,
      grupo(grandes("Ocultar linhas", "Esconde as linhas da seleção", "ocultar", () => ed.ocultar("linhas", true)), grandes("Reexibir linhas", "Mostra as linhas ocultas ao redor da seleção", "reexibir", () => ed.ocultar("linhas", false)), grandes("Ocultar colunas", "Esconde as colunas da seleção", "ocultar", () => ed.ocultar("colunas", true)), grandes("Reexibir colunas", "Mostra as colunas ocultas ao redor da seleção", "reexibir", () => ed.ocultar("colunas", false))),
      // não depende da seleção: vale para o documento inteiro
      grupo(botao("Cores", "Cores do tema do documento: as células, gráficos e formas que usam as cores do tema mudam juntas", (e) => menu(e.currentTarget as HTMLElement, TEMAS_DOCUMENTO.map((t): ItemMenu => [t.nome, () => ed.coresDoTema(t.nome)])), { icone: "paleta", grande: true, rotulo: "Cores" }),
        botao("Fontes", "Fontes do tema do documento: os textos que usam a fonte do tema mudam juntos", (e) => menu(e.currentTarget as HTMLElement, FONTES_DOCUMENTO.map((f): ItemMenu => [f.nome, () => ed.fontesDoTema(f.nome)])), { icone: "letraA", grande: true, rotulo: "Fontes" }),
        botao("Plano de fundo", "Imagem repetida atrás das células desta aba (não sai na impressão)", (e) => menu(e.currentTarget as HTMLElement, [["Escolher imagem…", () => ed.planoDeFundo(true)], ["Tirar o plano de fundo", () => ed.planoDeFundo(false)]]), { icone: "imagem", grande: true, rotulo: "Plano de fundo" }),
        botao("Painel de seleção", "Lista os gráficos, imagens e formas da aba: marcar, ocultar, renomear e texto alternativo", () => ed.ferramenta("painelDeSelecao"), { icone: "formas", grande: true, rotulo: "Painel de seleção" }),
        botao("Alinhar", "Alinha ou distribui os objetos marcados (Ctrl + clique marca vários)", (e) => menu(e.currentTarget as HTMLElement, ALINHAMENTOS.map(([como, nome]): ItemMenu => [nome, () => ed.alinhar(como)])), { icone: "esq", grande: true, rotulo: "Alinhar", seta: true }),
      ),
    ];
    // Guias Fórmulas e Revisão (como no Excel): os mesmos comandos, reunidos onde se espera achá-los.
    ctl.verFormulas = g(botao("Mostrar fórmulas", "Mostra as fórmulas no lugar dos resultados (Ctrl+`)", depois(ed.mostrarFormulas), { texto: "=fx", grande: true, rotulo: "Mostrar fórmulas" }));
    formulas = [
      grupo(semTirarOFoco(grandes("Inserir função", "Procura uma função e ajuda a preencher (Shift+F3)", "funcao", () => ed.ferramenta("inserirFuncao")))),
      grupo(grandes("AutoSoma", "Soma os números acima (ou à esquerda) da célula ativa (Alt+=)", "soma", () => ed.autoSoma())),
      grupo(grandes("Nomes", "Dá nome a células e intervalos e gerencia os nomes definidos", "nomes", () => ed.nomes()), grandes("Criar da seleção", "Usa os rótulos da borda da seleção como nomes das células ao lado", "nomes", () => ed.ferramenta("nomesDaSelecao"))),
      grupo(
        grandes("Precedentes", "Setas para as células que a fórmula ativa lê (clique de novo para ir mais longe)", "precedentes", () => ed.rastrear("precedentes")),
        grandes("Dependentes", "Setas para as fórmulas que leem a célula ativa", "dependentes", () => ed.rastrear("dependentes")),
        grandes("Remover setas", "Apaga as setas de precedentes e dependentes", "semSetas", () => ed.rastrear("remover")),
      ),
      grupo(ctl.verFormulas, g(botao("Verificar fórmulas", "Erros desta aba, cálculo passo a passo e janela de inspeção", (e) => menu(e.currentTarget as HTMLElement, [
        ["Verificação de erros…", () => ed.ferramenta("verificarErros")], ["Avaliar fórmula…", () => ed.ferramenta("avaliarFormula")], ["Janela de inspeção", () => ed.ferramenta("inspecao")],
      ]), { icone: "alerta", grande: true, rotulo: "Verificar", seta: true }))),
      grupo(
        grandes("Calcular agora", "Refaz todas as fórmulas (F9)", "calculo", () => ed.calcularAgora()),
        botao("Opções de cálculo", "Automático (a cada mudança) ou manual (só com F9)", (e) => menu(e.currentTarget as HTMLElement, [["Automático", () => ed.calculoManual(false), !manual], ["Manual (F9)", () => ed.calculoManual(true), manual]]), { icone: "calculo", grande: true, rotulo: "Opções de cálculo", seta: true }),
      ),
    ];
    revisao = [
      // não depende da seleção: vale para o arquivo
      ...(ed.versoes ? [grupo(botao("Histórico de versões", "Volta a uma cópia guardada antes (de tempos em tempos e ao salvar). A de agora também fica guardada", () => ed.versoes!(), { icone: "historico", grande: true, rotulo: "Histórico de versões" }))] : []),
      grupo(
        grandes("Nota", "Escreve uma nota na célula; o triângulo vermelho mostra que ela tem nota (Shift+F2)", "nota", () => ed.comentario()),
        grandes("Comentário", "Começa uma conversa na célula, ou responde à que já existe (como os comentários do Excel 365)", "nota", () => ed.comentar()),
        botao("Painel de comentários", "Lista as notas e conversas da pasta, com anterior e próximo", () => ed.ferramenta("comentarios"), { icone: "nota", grande: true, rotulo: "Painel de comentários" }),
      ),
      grupo(
        grandes("Proteger planilha", "Impede alterar as células bloqueadas; clique de novo para desproteger", "cadeado", () => ed.protecao()),
        grandes("Criptografar com senha", "Salva uma cópia .xlsx que só abre com senha (AES-256, como o Excel). Sem a senha, não há como recuperar", "chave", () => ed.salvarComSenha()),
        botao("Proteger pasta", "Impede criar, renomear, mover, ocultar e excluir abas; clique de novo para desproteger", () => ed.protegerPasta(), { icone: "pasta", grande: true, rotulo: "Proteger pasta" }),
        grandes("Intervalos editáveis", "Células que continuam editáveis (com ou sem senha) na planilha protegida", "area", () => ed.ferramenta("intervalosEditaveis")),
        grandes("Bloquear célula", "Libera (ou trava de novo) as células selecionadas para edição quando a planilha estiver protegida", "celulaCadeado", () => ed.bloquearCelulas()),
      ),
      grupo(
        botao("Ortografia", "Acha erros comuns e palavras repetidas nos textos da aba", () => ed.ferramenta("ortografia"), { icone: "validar", grande: true, rotulo: "Ortografia" }),
        grandes("Sinônimos", "Palavras parecidas com a da célula ativa", "nomes", () => ed.ferramenta("sinonimos")),
        grandes("Localizar", "Localizar e substituir (Ctrl+F / Ctrl+H)", "lupa", () => ed.localizar(true)),
        // não dependem da seleção: valem para a pasta
        botao("Acessibilidade", "Verifica o que atrapalha quem usa leitor de tela ou enxerga pouco", () => ed.ferramenta("acessibilidade"), { icone: "reexibir", grande: true, rotulo: "Acessibilidade" }),
        botao("Estatísticas", "Quantas células, fórmulas, tabelas e gráficos há na aba e na pasta", () => ed.ferramenta("estatisticas"), { icone: "gColuna", grande: true, rotulo: "Estatísticas" }),
      ),
    ];
    const dev = (rot: string, titulo: string, ic: string, f: Ferramenta): HTMLButtonElement => botao(rot, titulo, () => ed.ferramenta(f), { icone: ic, grande: true, rotulo: rot });
    desenvolvedor = [
      grupo(
        dev("Gravar macro", "Transforma o que você fizer em comandos que dá para repetir (clique de novo para parar)", "gravar", "gravarMacro"),
        dev("Macros", "Lista as macros desta pasta: rodar, escrever, editar e excluir", "macros", "macros"),
      ),
      grupo(
        dev("Botão", "Um botão sobre a planilha que roda uma macro", "controleBotao", "controleBotao"),
        dev("Controle giratório", "Setas para aumentar e diminuir o número da célula ativa", "controleGiro", "controleGiro"),
        dev("Barra de rolagem", "Arraste para mudar o número da célula ativa", "controleRolagem", "controleRolagem"),
        dev("Formatar controle", "Texto, macro, célula ligada e limites do controle selecionado (selecione com o botão direito ou Ctrl + clique)", "controleFormato", "formatarControle"),
      ),
    ];
    // "Salvar" fica no começo do Início, antes do restante
    const salvarComo = ed.salvarComo ? botao("Salvar como", "Escolhe o nome e o tipo do arquivo (Ctrl+Shift+S)", depois(() => ed.salvarComo!()), { icone: "salvarComo", rotulo: "Salvar como" }) : null;
    // acesso rápido: ao lado das guias, à mão em qualquer uma delas
    rapidos = [ctl.desfazer, ctl.refazer, salvar, ...(salvarComo ? [salvarComo] : [])];
    atalhos = [salvar, ctl.desfazer, ctl.refazer, ctl.n, bFundo, soma];
  } else inicio = [grupo(bCopiar)];

  if (a.assistente) inicio.push(grupo(botao("Assistente", "Assistente de IA: pergunte sobre a planilha ou peça mudanças (cada mudança pede confirmação)", a.assistente, { icone: "assistente", grande: true, rotulo: "Assistente" })));

  const [daPagina, deOcultar, ...doTema] = layout;
  daPagina?.prepend(bImprimir);
  deOcultar?.prepend(bColunas, bLinhas);
  layout = [daPagina ?? grupo(bImprimir), grupo(bCongelar, bCongLinha, bCongColuna), deOcultar ?? grupo(bColunas, bLinhas), ...doTema];
  const bIdioma = a.idioma ? botao("Idioma", "Idioma da interface", (e) => menu(e.currentTarget as HTMLElement, NOMES_IDIOMAS.map(([i, nome]): ItemMenu => [nome, () => a.idioma!(i), i === idiomaAtual()])), { icone: "globo", grande: true, rotulo: "Idioma" }) : null;
  const daEdicao = ed ? [
    botao("Nova janela", "A mesma planilha em duas janelas lado a lado: cada uma na sua aba e no seu lugar (clique de novo para fechar)", () => ed.novaJanela(), { icone: "copiar", grande: true, rotulo: "Nova janela" }),
    botao("Modos de exibição", "Guarda e mostra jeitos de ver a planilha: zoom, filtro, painéis, linhas e colunas ocultas", () => ed.ferramenta("modosDeExibicao"), { icone: "modos", grande: true, rotulo: "Modos de exibição" }),
  ] : [];
  if (ed) daEdicao.push(botao("Da direita para a esquerda", "Põe a coluna A do lado direito, para árabe, hebraico e outras escritas da direita para a esquerda (clique de novo para voltar)", () => ed.direitaParaEsquerda(), { icone: "daDireita", grande: true, rotulo: "Direita → esquerda" }));
  const exibir = [grupo(bMenos, bZoom, bMais, bZoomSel), grupo(bPaginas, bDividir, ...daEdicao), grupo(bGrade, bCab, bBarra), grupo(bTema, ...(bIdioma ? [bIdioma] : []), ...(ed ? [botao("Atalhos do teclado", "Escolhe as teclas de cada comando", () => ed.ferramenta("atalhos"), { icone: "teclado", grande: true, rotulo: "Atalhos" })] : []))];

  const nomes = ["Início", ...(ed ? ["Inserir", "Dados", "Fórmulas", "Revisão"] : []), "Layout", "Exibir", ...(ed ? ["Desenvolvedor"] : [])];
  const paineis = [inicio, ...(ed ? [inserir, dados, formulas, revisao] : []), layout, exibir, ...(ed ? [desenvolvedor] : [])];
  const botoesAba = nomes.map((nome, i) => {
    const b = document.createElement("button");
    b.type = "button";
    b.textContent = t(nome);
    Object.assign(b.style, { border: "none", background: "transparent", padding: "4px 10px", font: "inherit", cursor: "pointer", borderBottom: "2px solid transparent", borderRadius: "0" });
    b.addEventListener("mousedown", ficarNaEdicao);
    b.addEventListener("click", () => mostrar(i));
    return b;
  });
  let aberta = 0;
  let compacta = false;
  const acesso = linha(...rapidos);
  acesso.dataset.u2Rapidos = "";
  Object.assign(acesso.style, { flex: "none", padding: "0 4px 4px" });
  function mostrar(i: number): void {
    fecharMenu();
    aberta = i;
    botoesAba.forEach((b, k) => {
      if (k === i) b.setAttribute("aria-current", "true");
      else b.removeAttribute("aria-current");
      b.style.color = k === i ? v("botaoTexto") : v("abaTexto");
      b.style.fontWeight = k === i ? "700" : "400";
      b.style.borderBottom = k === i ? `2px solid ${v("botaoTexto")}` : "2px solid transparent";
    });
    cartao.replaceChildren(...(compacta && i === 0 && rapidos.length ? [acesso] : []), ...paineis[i]!);
    const ultimo = cartao.lastElementChild as HTMLElement | null;
    if (ultimo) ultimo.style.borderRight = "none";
    acomodar();
  }
  abas.append(...botoesAba);
  raiz.dataset.u2Faixa = "";
  raiz.dir = idiomaDaDireita() ? "rtl" : "ltr";
  abas.dataset.u2Guias = "";
  cartao.dataset.u2Cartao = "";
  /** Guias à esquerda e acesso rápido à direita; no modo compacto o acesso rápido vai para dentro do Início. */
  const topo = document.createElement("div");
  Object.assign(topo.style, { display: "flex", alignItems: "center", justifyContent: "space-between", gap: "8px" });
  raiz.append(topo, cartao);
  topo.append(abas, acesso);

  // ---- modo compacto: cópias dos botões mais usados numa linha; clicar na cópia é clicar no original
  const folha = document.createElement("div");
  folha.dataset.u2Folha = "";
  folha.dir = raiz.dir;
  folha.hidden = true;
  folha.setAttribute("role", "region");
  folha.setAttribute("aria-label", t("Comandos"));
  Object.assign(folha.style, { background: v("faixaBg"), borderTop: `1px solid ${v("faixaBorda")}`, font: "12px system-ui, sans-serif", color: v("botaoTexto") });
  const linhaCompacta = document.createElement("div");
  linhaCompacta.dataset.u2Linha = "";
  const espelhos = atalhos.map((b) => {
    const copia = b.cloneNode(true) as HTMLButtonElement;
    copia.addEventListener("click", () => b.click());
    return [b, copia] as const;
  });
  const cAtalhos = document.createElement("div");
  cAtalhos.dataset.u2Atalhos = "";
  cAtalhos.append(...espelhos.map(([, c]) => c));
  const bMaisComandos = botao("Mais comandos", "Mostra ou esconde todos os comandos", () => abrirFolha(folha.hidden), { icone: "maisComandos" });
  const abrirFolha = (sim: boolean): void => {
    fecharMenu();
    folha.hidden = !sim;
    bMaisComandos.setAttribute("aria-expanded", String(sim));
    bMaisComandos.dataset.ativo = sim ? "1" : "0";
    bMaisComandos.style.background = sim ? v("marcado") : "transparent";
  };
  bMaisComandos.setAttribute("aria-expanded", "false");
  linhaCompacta.append(cAtalhos, bMaisComandos);
  const espelhar = (): void => {
    for (const [b, c] of espelhos) {
      c.disabled = b.disabled;
      c.style.cssText = b.style.cssText;
      c.dataset.ativo = b.dataset.ativo ?? "0";
      if (c.innerHTML !== b.innerHTML) c.innerHTML = b.innerHTML;
    }
  };

  const marcar = (b: HTMLButtonElement | undefined, ligado: boolean): void => {
    if (!b) return;
    b.dataset.ativo = ligado ? "1" : "0";
    b.style.background = ligado ? v("marcado") : "transparent";
    b.style.borderColor = ligado ? v("marcadoBorda") : "transparent";
  };
  const habilitar = (b: HTMLButtonElement | undefined, ok: boolean): void => {
    if (!b) return;
    b.disabled = !ok;
    b.style.opacity = ok ? "1" : "0.45";
  };
  let fonteAtual = "Calibri";
  let chaveDasFontes = "";
  const montarFontes = (x: EstadoEdicao): void => {
    fonteAtual = x.fonte;
    const todas = [...FONTES_DA_FAIXA, ...FONTES_GRATUITAS, ...x.fontesLocais];
    const extra = todas.includes(x.fonte) ? "" : x.fonte;
    const chave = `${x.acessoAsFontes}|${x.fontesLocais.length}|${extra}`;
    if (chave === chaveDasFontes) return;
    chaveDasFontes = chave;
    const grupoDe = (rotulo: string, nomes: string[]): HTMLOptGroupElement => {
      const g = document.createElement("optgroup");
      g.label = t(rotulo);
      g.append(...nomes.map((n) => new Option(n, n)));
      return g;
    };
    const comuns = new Set(FONTES_DA_FAIXA);
    const itens: Node[] = [grupoDe("Comuns", [...(extra ? [extra] : []), ...FONTES_DA_FAIXA]), grupoDe("Gratuitas", FONTES_GRATUITAS.filter((f) => !comuns.has(f)))];
    if (x.acessoAsFontes === "liberado") itens.push(grupoDe("Deste computador", x.fontesLocais));
    else {
      const texto = x.acessoAsFontes === "pedir" ? "Usar fontes deste computador…" : x.acessoAsFontes === "negado" ? "Fontes do computador: permissão negada" : "Fontes do computador: precisa de Chrome/Edge e HTTPS";
      const o = new Option(t(texto), "__computador");
      o.disabled = x.acessoAsFontes !== "pedir";
      itens.push(o);
    }
    ctl.fonte!.replaceChildren(...itens);
  };
  // ---- teclas de acesso: Alt (sozinho) ou F10 mostra a letra das guias; a letra abre a guia e mostra
  // a de cada botão; a do botão aciona. Esc volta um nível; clicar em qualquer lugar fecha.
  const camada = document.createElement("div");
  camada.dataset.u2Teclas = "";
  Object.assign(camada.style, { position: "absolute", inset: "0", pointerEvents: "none", zIndex: "20" });
  let modoTeclas: null | "guias" | "botoes" = null;
  let alvos: Array<{ tecla: string; el: HTMLElement; acao: () => void }> = [];
  let digitado = "";
  let altSozinho = false;
  const fecharTeclas = (): void => {
    modoTeclas = null;
    alvos = [];
    digitado = "";
    camada.remove();
    document.removeEventListener("pointerdown", fecharTeclas, true);
  };
  const desenharTeclas = (): void => {
    if (!raiz.style.position) raiz.style.position = "relative";
    const base = raiz.getBoundingClientRect();
    camada.replaceChildren(...alvos.map((a) => {
      const r = a.el.getBoundingClientRect();
      const s = document.createElement("span");
      s.textContent = a.tecla;
      s.dataset.tecla = a.tecla;
      Object.assign(s.style, {
        position: "absolute", left: `${Math.round(r.left - base.left + r.width / 2 - 7)}px`, top: `${Math.round(r.top - base.top + r.height - 12)}px`,
        font: "600 11px system-ui, sans-serif", padding: "0 4px", borderRadius: "3px",
        background: v("faixaBg"), color: v("botaoTexto"), border: `1px solid ${v("faixaBorda")}`, boxShadow: "0 1px 3px rgba(0,0,0,.25)",
      });
      return s;
    }));
    if (!camada.isConnected) raiz.append(camada);
  };
  const mostrarTeclasDosBotoes = (): void => {
    modoTeclas = "botoes";
    digitado = "";
    const bs = Array.from(cartao.querySelectorAll<HTMLElement>("button, select")).filter((b) => b.offsetParent !== null && !(b as HTMLButtonElement).disabled);
    const teclas = atribuirLetras(bs.map((b) => b.getAttribute("aria-label") || b.textContent?.trim() || b.title));
    alvos = bs.map((el, i) => ({
      tecla: teclas[i]!,
      el,
      acao: () => {
        fecharTeclas();
        if (el instanceof HTMLSelectElement) el.focus();
        else el.click();
      },
    }));
    desenharTeclas();
  };
  const mostrarTeclasDasGuias = (): void => {
    modoTeclas = "guias";
    digitado = "";
    alvos = botoesAba.map((b, i) => ({
      tecla: LETRAS_DAS_GUIAS[nomes[i]!] ?? String(i + 1),
      el: b,
      acao: () => {
        mostrar(i);
        mostrarTeclasDosBotoes();
      },
    }));
    desenharTeclas();
    document.addEventListener("pointerdown", fecharTeclas, true);
  };
  const alternarTeclas = (): void => (modoTeclas ? fecharTeclas() : mostrarTeclasDasGuias());

  /** Na tela estreita os comandos ficam na folha, em tamanho normal. */
  function acomodar(): void {
    encaixar(cartao, raiz.contains(cartao));
  }
  mostrar(0);
  if (typeof ResizeObserver !== "undefined") {
    let largura = 0;
    new ResizeObserver(() => {
      if (cartao.clientWidth === largura) return;
      largura = cartao.clientWidth;
      acomodar();
    }).observe(cartao);
  }

  return {
    teclaDeAcesso(e) {
      if (!raiz.contains(abas)) return false; // modo compacto: as guias estão na folha
      const semOutras = !e.ctrlKey && !e.shiftKey && !e.metaKey;
      if (e.type === "keyup") {
        if (e.key !== "Alt" || !altSozinho) return false;
        altSozinho = false;
        alternarTeclas();
        return true;
      }
      if (e.type !== "keydown") return false;
      if (e.key === "Alt") {
        altSozinho = semOutras;
        return false;
      }
      altSozinho = false;
      if (e.key === "F10" && semOutras && !e.altKey) {
        alternarTeclas();
        return true;
      }
      if (!modoTeclas) return false;
      if (e.key === "Escape") {
        if (modoTeclas === "botoes") mostrarTeclasDasGuias();
        else fecharTeclas();
        return true;
      }
      if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
        digitado += e.key.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toUpperCase();
        const exato = alvos.find((a) => a.tecla === digitado);
        if (exato) exato.acao();
        else if (!alvos.some((a) => a.tecla.startsWith(digitado))) digitado = "";
        return true;
      }
      fecharTeclas();
      return false;
    },
    el: raiz,
    folha,
    compactar(sim) {
      if (sim === raiz.contains(linhaCompacta)) return;
      abrirFolha(false);
      if (sim) {
        raiz.replaceChildren(linhaCompacta);
        folha.replaceChildren(abas, cartao);
        espelhar();
      } else {
        raiz.replaceChildren(topo, cartao);
        topo.replaceChildren(abas, acesso);
      }
      compacta = sim;
      mostrar(aberta);
    },
    atualizar(e) {
      bZoom.textContent = `${Math.round(e.zoom * 100)}%`;
        marcar(bGrade, e.grade);
      marcar(bCab, e.cabecalhos);
      marcar(bBarra, e.barraDeFormula);
      marcar(bTema, e.escuro);
      marcar(bPaginas, e.paginas);
      marcar(bDividir, e.dividida);
      manual = e.calculoManual;
      if (ctl.verFormulas) marcar(ctl.verFormulas, e.mostrarFormulas);
      const rot = bCongelar.querySelector<HTMLElement>("[data-rotulo]");
      if (rot) escreverRotulo(bCongelar, t(e.congelado ? "Descongelar painéis" : "Congelar painéis"));
      habilitar(bCongelar, e.congelado || e.temSelecao);
      habilitar(bCopiar, e.temSelecao);
      const x = e.edicao;
      if (x && ed) {
        habilitar(ctl.desfazer, x.podeDesfazer);
        habilitar(ctl.refazer, x.podeRefazer);
        for (const b of dependemDeSelecao) habilitar(b, e.temSelecao);
        marcar(ctl.n, x.negrito);
        marcar(ctl.i, x.italico);
        marcar(ctl.u, x.sublinhado);
        marcar(ctl.t, x.tachado);
        marcar(ctl.esq, x.alinhamentoH === "left");
        marcar(ctl.cen, x.alinhamentoH === "center");
        marcar(ctl.dir, x.alinhamentoH === "right");
        marcar(ctl.topo, x.alinhamentoV === "top");
        marcar(ctl.meio, x.alinhamentoV === "center");
        marcar(ctl.baixo, x.alinhamentoV === "bottom");
        marcar(ctl.quebra, x.quebra);
        marcar(ctl.mesclar, x.mesclada);
        marcar(ctl.pincel, x.pincelAtivo);
        montarFontes(x);
        ctl.fonte!.value = x.fonte;
        if (!Array.from(ctl.tamanho!.options).some((o) => o.value === String(x.tamanho))) ctl.tamanho!.append(new Option(String(x.tamanho), String(x.tamanho)));
        ctl.tamanho!.value = String(x.tamanho);
        ctl.formato!.value = FORMATOS_DA_FAIXA.some(([, c]) => c === x.formato) ? x.formato : "__outro";
        if (ctl.barraFonte) ctl.barraFonte.style.background = x.corFonte;
        if (ctl.barraFundo) ctl.barraFundo.style.background = x.corFundo;
      }
      espelhar();
    },
  };
}

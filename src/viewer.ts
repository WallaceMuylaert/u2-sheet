import { chave, type Aba, type Celula, type Controle, type Estilo, type MacroPropria, type Flutuante, type Grafico, type Imagem, type RegraCondicional, type Intervalo, type Validacao, type Tabela, type EstiloCondicional, type Comentario, type Divisao, type Link, type TipoGrafico, type TipoTendencia, type Planilha, type Preservado, type Filtro } from "./model";
import { ajusteDoEstiloPronto } from "./estilosPadrao";
import { comandoAgrupar, comandoAlternarGrupo, comandoDesagrupar, comandoMostrarNivel, grupoDoResumo, nivelDe, nivelMaximo, recolhido } from "./grupos";
import { MARGENS_PRONTAS, PAPEIS, PAPEL_PADRAO, POLEGADA_EM_CM, type Papel } from "./papel";
import { interpretar, matrizDaCelula, mudancasMatriz, mudancasOrdenarPor, mudancasRemoverDuplicados, mudancasTextoParaColunas, type NivelOrdem, mudancaRemover, mudancasApagarCaixas, mudancasMarcarCaixas, mudancasPorCaixas, mudancasAutoSoma, mudancasLimparFormato, Historico, alternarEstilo, celulasDoIntervalo, comandoCelulas, desmesclar, estiloDerivado, excluirColunas, excluirLinhas, inserirColunas, inserirLinhas, mesclar, mudancaEstilo, mudancaLimpar, mudancaTexto, mudancaValor, mudancasBordas, mudancasOrdenar, mudancasPreencher, mudancasColar, mudancasColarEspecial, copiarCelulas, type OperacaoColar, type CopiaInterna, type ModoDeColar, ocultarReexibir, type AjusteEstilo, type Comando, type Mudanca } from "./edicao";
import { escreverXlsx } from "./escrever";
import { SessaoPlanilha } from "./automacao";
import { celulaLigada, deitada, desenharControle, geometriaDaBarra, naFaixa, parteDoControle, valorAoClicar, type ParteDoControle } from "./controles";
import { textoDoErro } from "./ferramentasMacros";
import { linhasDoAjuste, rodarMacro, type Maquina } from "./macros";
import { escreverXls, perdasNoXls } from "./escreverXls";
import { escreverXlsb, perdasNoXlsb } from "./escreverXlsb";
import { escreverHtml } from "./exportarHtml";
import { semVista, type VistaDaAba } from "./vistas";
import { definirIdioma, idiomaAtual, NOMES_IDIOMAS, t as tr, type Idioma } from "./idioma";
import { corDaPessoa, estiloLocal, novoIdDeSessao, paraRede, type CanalColaboracao, type MensagemColaboracao } from "./colaboracao";
import { ArmazemIndexedDB, podar, quandoEmTexto, type ArmazemVersoes } from "./versoes";
import { FONTES_DOCUMENTO, TEMAS_DOCUMENTO, trocaDeFontes, trocaDeTema } from "./temasDocumento";
import type { ImagemNaCelula } from "./imagemNaCelula";
import { criarPainelAssistente, type ConfigAssistente } from "./painelAssistente";
import { analisar, formulaDeTela, formulaParaTela, recalcular, valorDaFormula } from "./formulas";
import { dependentesDe, precedentesDe } from "./dependencias";
import { deTSV, paraTSV } from "./colar";
import { pareceCabecalho, expandirMesclagens, intervaloEntre, moverSeta, regiaoAtual, semCabecalho, type Posicao, type Tecla } from "./selecao";
import { comandoSubtotais } from "./subtotais";
import { aprenderPadrao, preencherComPadrao } from "./relampago";
import { cabeReferencia, referenciasDaFormula, textoDaReferencia } from "./apontar";
import { carregarFonte, fontesDoComputador, permissaoDeFontesConcedida, pilhaDeFonte, podeLerFontesDoComputador } from "./fontes";
import { excluirTabelaDeDados, tabelaDeDadosEm } from "./hipoteses";
import { dividirCabecalho, juntarCabecalho, type PartesDoTexto } from "./cabecalho";
import { acharNome, comandoDefinirNome, comandoExcluirNome, comandoRenomearNome, erroDeRenomear, destinoDoNome, erroDoNomeDefinido, refDoIntervalo } from "./nomes";
import { abasVisiveis, comandoOcultarAba, abaVazia, comandoDuplicarAba, comandoExcluirAba, comandoMoverAba, comandoNovaAba, comandoRenomearAba, corDaAba, erroDoNome, nomeLivre, nomeLivreComo } from "./abas";
import { areaDaAlca, mudancasAutoPreencher, type Sentido } from "./autopreencher";
import { criptografar, descriptografar, descriptografarSemPerguntar, estaCriptografado, SenhaNecessaria } from "./senha";
import { celulaBloqueada, estruturaProtegida, intervalosDaCelula, intervalosEditaveis, protecaoDa, senhaConfere, senhaDaPastaConfere, senhaDoIntervaloConfere, xmlProtecao, xmlProtecaoDaPasta, restricaoDeModificar, senhaDeModificarConfere, xmlSenhaDeModificar, type IntervaloEditavel, type Permissao } from "./protecao";
import { criarDialogoDinamica } from "./dialogoDinamica";
import { calcularDinamica, compilarCalculado, DinamicaGrande, nomeDoCampo, origemAtual, preencherAba, rotulosDoCampo, type DefinicaoDinamica, type TipoDeLinha } from "./dinamica";
import { alcanceDaSombra, daDireita, desenharForma, ehLinha, lerFormas, pontosDoTracado, retanguloDaForma, type Forma, type Ponto2 } from "./formas";
import { comParte, agruparFormas, comAparencia, comIdentidade, comPosicao, comTexto, copiaDaForma, desagruparForma, LINHAS, textoDaForma, xmlDaForma, xmlDoRisco } from "./formasEditar";
import { criarDialogoForma, type MudancaDaForma } from "./dialogoForma";
import { criarDialogoMinigrafico } from "./dialogoMinigrafico";
import { comCopias, comDados, comOpcoes, copiarMinigraficos, type DestinoDeMinigrafico, type MinigraficoCopiado, distribuir, faixaDigitada, grupoDaCelula, grupoNovo, opcoesDe, opcoesNovas, palpite, semMinigraficos, textoDaFaixa, type OpcoesMinigrafico } from "./minigraficosEditar";
import { desenharSparkline, lerSparklines, limitesDoGrupo, valoresSparkline, type GrupoSparkline, type Limites } from "./sparklines";
import { aplicarFiltro, mostrarTudo, valoresDaColuna, valoresMarcados, xmlCondicao, type OperadorFiltro } from "./filtro";
import { localizar, mudancasSubstituir, type OpcoesBusca, type Posicionada } from "./localizar";
import { formatoDeGravacao } from "./arquivo";
import { escreverOds, perdasNoOds } from "./escreverOds";
import { aceitaRotulos, aceitaSegundoEixo, aceitaTabela, aceitaTendencia, aceitaTitulos } from "./recursosDoGrafico";
import { NOMES_TENDENCIA } from "./tendencia";
import { lerEmSegundoPlano } from "./segundoPlano";
import { escreverCsv } from "./csv";
import { destinoLocal, urlSegura, novoGuid } from "./notas";
import { htmlDeImpressao, paginasDaAba, type ObjetoImpresso } from "./impressao";
import { efeitoDaTabela, nomeDeTabelaLivre, nomesDasColunas, tabelaEm } from "./tabela";
import { mensagemDeErro, opcoesDaLista, validacaoDaCelula, valorValido } from "./validacao";
import { criarAvaliador, type Avaliador, type Efeito } from "./condicional";
import { PERGUNTAS, regraRapida, type TipoRapido } from "./regrasRapidas";
import { ancoraDePosicao, PALETA, dadosDoGrafico, desenharGrafico, graficoDaSelecao, posicaoAbsoluta } from "./grafico";
import { PT_BR, ajustarCasasDecimais, formatarValor, formatoEhData } from "./numfmt";
import { criarCarregando, type Carregando, type OpcoesCarregando } from "./carregando";
import { copiarTexto } from "./clipboard";
import { atualizarGraficosDinamicos, seriesDaDinamica } from "./graficoDinamico";
import { criarFerramentas, type DicionarioExterno, type Ferramenta, type ItemDeObjeto, type ModoDeDesenho, type TipoDeCopia } from "./ferramentas";
import { alinhar, type Alinhamento } from "./objetos";
import { celulasInvalidas } from "./analise";
import { atalhosDaTecla, atalhosGuardados, definirAtalhosDasDicas, guardarAtalhos, lerAtalhos, mapaDeTeclas, soMudancas, type AtalhosDoUsuario } from "./atalhos";
import { criarFaixa, TAMANHOS_DA_FAIXA, type AcaoTabela, type AcoesFaixa, type EstadoTabela, type AcoesEdicao, type EstadoEdicao, type Faixa } from "./faixa";
import { aplicarVariaveis, corContraste, legivelNoFundo, resolverTema, TEMAS, v, type NomeTema, type OpcaoTema, type Tema } from "./tema";
import { quebrarTexto, textoDeNumero } from "./texto";
import { cobertoPeloTeclado, ehCompacto, ESTILOS_COMPACTOS } from "./compacto";
import { limitarZoom, proximoZoom } from "./zoom";
import { divisaProxima, larguraIdeal, tamanhoArrastado } from "./redimensionar";
import { indiceParaColuna, lerReferencia, lerXlsx, type OpcoesLeitura } from "./xlsx";

export interface OpcoesVisualizador extends OpcoesLeitura {
  /** Mostra a barra com o endereço e o conteúdo da célula selecionada. Padrão: sim. */
  barraDeFormula?: boolean;
  /** Mostra as abas embaixo. Padrão: sim. */
  abas?: boolean;
  /** Mostra a faixa de ferramentas (Início e Exibir) no alto. Padrão: não. */
  faixa?: boolean;
  /** "claro", "escuro" ou "auto" (segue o sistema). Padrão: "claro". */
  tema?: OpcaoTema;
  /** Tela de carregamento ao abrir arquivo: ligada por padrão; `false` desliga; objeto personaliza. */
  carregando?: boolean | OpcoesCarregando;
  /** Permite editar células (digitar, formatar, desfazer, colar, salvar). Padrão: não — só visualiza. */
  editavel?: boolean;
  /** Baixar do Google Fonts as gratuitas que faltarem (e as equivalentes das do Office). Ligado por padrão. */
  fontesDaWeb?: boolean;
  /** Chamado depois de qualquer alteração feita pela pessoa. */
  aoAlterar?: () => void;
  /** Chamado ao salvar com os bytes do .xlsx. Sem isso, o navegador baixa o arquivo. */
  aoSalvar?: (bytes: Uint8Array, nome: string) => void;
  /** Texto do botão de salvar da faixa. Padrão: "Salvar .xlsx", ou "Salvar" quando há `aoSalvar`. */
  rotuloSalvar?: string;
  /** Nome do arquivo ao baixar. Padrão: "planilha.xlsx". */
  nomeDoArquivo?: string;
  /** Nome gravado como autor das notas novas. */
  autor?: string;
  /** Layout de tela estreita (celular). Padrão: "auto", pelo tamanho do componente. */
  compacto?: boolean | "auto";
  /** Chamado ao abrir um link externo (padrão: nova aba do navegador). Só recebe http(s), mailto e tel. */
  aoAbrirLink?: (url: string) => void;
  /**
   * Assistente de IA (como o Copilot do Excel 365): com um servidor compatível com a API da OpenAI,
   * aparece o botão "Assistente" no Início e o painel à direita. Cada mudança pede confirmação. Sem isto, nada aparece.
   */
  assistente?: ConfigAssistente;
  /**
   * Histórico de versões: guarda cópias de tempos em tempos (`minutos`, padrão 5) e ao salvar, até `maximo` (padrão 30).
   * `true` guarda no navegador (IndexedDB); `armazem` guarda onde o sistema quiser (um servidor). `chave` separa os
   * arquivos (padrão: o nome do arquivo). Aparece o botão Revisão → Histórico de versões.
   */
  versoes?: boolean | { chave?: string; minutos?: number; maximo?: number; armazem?: ArmazemVersoes };
  /**
   * Edição em tempo real: quem usa o mesmo `canal` vê as mudanças dos outros e onde cada um está.
   * `CanalNavegador` liga guias do mesmo navegador; um canal próprio (WebSocket) liga computadores.
   */
  colaboracao?: { canal: CanalColaboracao; nome: string; cor?: string };
  /**
   * Dicionário do sistema para Revisão → Ortografia e Sinônimos. `verificar` recebe as palavras do texto e devolve só as
   * erradas, com sugestões. Sem isto, valem a lista de erros comuns e a lista pequena de sinônimos que vêm junto.
   */
  dicionario?: DicionarioExterno;
  /**
   * Atalhos de teclado que diferem do padrão: `{ mesclar: ["Ctrl+M"], link: [] }` (lista vazia = nenhum). Os nomes dos
   * comandos estão em `COMANDOS_DE_TECLADO`. Sem isto e sem `aoMudarAtalhos`, o que a pessoa escolher em
   * Exibir → Atalhos fica guardado no navegador.
   */
  atalhos?: AtalhosDoUsuario;
  /** Chamado quando a pessoa muda os atalhos, para o sistema guardar na conta dela. */
  aoMudarAtalhos?: (atalhos: AtalhosDoUsuario) => void;
  /** Idioma da interface: "pt-BR" (padrão), "en", "es" ou um dos parciais ("fr", "de", "ja"…: o que falta aparece em inglês). Troca depois com `definirIdioma` ou Exibir → Idioma. */
  idioma?: Idioma;
}

const LARG_CAB_PADRAO = 46;
/** Lado do quadradinho de + e − do resumo de um grupo. */
const SINAL = 10;
const ALT_CAB_PADRAO = 24;
/** Grossura da barra que divide a janela, em px da tela. */
const BARRA_DIVISAO = 5;
const PX = 96 / 72;
/** Teto de linhas/colunas desenhadas na rolagem (o navegador limita a altura de uma área rolável). */
/** p1 e p2 são as duas pontas de uma linha. */
type ModoGrafico = "mover" | "n" | "s" | "e" | "w" | "ne" | "nw" | "se" | "sw" | "p1" | "p2" | "girar";
/** Forma do arquivo como objeto da tela: posição refeita a cada consulta (acompanha a largura das colunas que ela cobre). */
interface FormaNaTela {
  tipo: "forma";
  forma: Forma;
  l: number;
  c: number;
  dx: number;
  dy: number;
  largura: number;
  altura: number;
  /** A lista de que faz parte: diz se ainda é a mesma leitura do XML. */
  irmas: FormaNaTela[];
}
type Objeto = Flutuante | FormaNaTela;
interface ToqueAtivo {
  id: number;
  x: number;
  y: number;
  rolou: boolean;
  evento: PointerEvent;
  timer: ReturnType<typeof setTimeout> | null;
  /** O que fazer se for só um toque (botão do filtro, objeto…), em vez de selecionar a célula. */
  aoTocar?: () => void;
}
type Ret = { x: number; y: number; w: number; h: number };
interface ArrasteGrafico {
  g: Objeto;
  modo: ModoGrafico;
  cx: number;
  cy: number;
  orig: { x: number; y: number; w: number; h: number };
  antes: { l: number; c: number; dx: number; dy: number; largura: number; altura: number };
  /** O grupo já estava selecionado: um clique sem arrastar escolhe a forma de dentro. */
  escolherParte?: boolean;
  /** Como a forma era ao começar (o arrasto das pontas de uma linha vira os espelhos). */
  forma?: Forma;
}
/** Imagens ficam por baixo, gráficos por cima. */
/** A imagem com o corte e o giro que veio do arquivo. */
function desenharFigura(ctx: CanvasRenderingContext2D, b: ImageBitmap, img: Imagem, r: { x: number; y: number; w: number; h: number }): void {
  const c = img.recorte ?? { l: 0, t: 0, r: 0, b: 0 };
  const [fw, fh] = [1 - c.l - c.r, 1 - c.t - c.b];
  if (fw <= 0 || fh <= 0) return;
  ctx.save();
  ctx.translate(r.x + r.w / 2, r.y + r.h / 2);
  if (img.giro) ctx.rotate((img.giro * Math.PI) / 180);
  ctx.beginPath();
  ctx.rect(-r.w / 2, -r.h / 2, r.w, r.h);
  if (img.recorte) ctx.clip();
  ctx.drawImage(b, -r.w / 2 - (c.l / fw) * r.w, -r.h / 2 - (c.t / fh) * r.h, r.w / fw, r.h / fh);
  ctx.restore();
}

const flutuantesDe = (aba: Aba): Flutuante[] => [...(aba.imagens ?? []), ...(aba.graficos ?? []), ...(aba.controles ?? [])];
/** Uma célula com quebras de linha cabe numa linha da macro. */
const linhaEscrever = (t: string): string => `escrever ${t.replace(/\r?\n/g, "↵")}`;
const MIN_GRAF_W = 120;
const MIN_GRAF_H = 80;
const CURSOR_ALCA: Record<ModoGrafico, string> = { mover: "move", n: "ns-resize", s: "ns-resize", e: "ew-resize", w: "ew-resize", ne: "nesw-resize", sw: "nesw-resize", nw: "nwse-resize", se: "nwse-resize", p1: "crosshair", p2: "crosshair", girar: "grab" };
/** Distância da alça de girar (a bolinha acima da forma) até a borda de cima. */
const ALCA_GIRAR = 20;
const alcas = (r: { x: number; y: number; w: number; h: number }): Array<[ModoGrafico, number, number]> => [
  ["nw", r.x, r.y], ["n", r.x + r.w / 2, r.y], ["ne", r.x + r.w, r.y],
  ["w", r.x, r.y + r.h / 2], ["e", r.x + r.w, r.y + r.h / 2],
  ["sw", r.x, r.y + r.h], ["s", r.x + r.w / 2, r.y + r.h], ["se", r.x + r.w, r.y + r.h],
];
/** As pontas de uma linha dentro do retângulo dela. */
/** `rtl`: nas contas da aba espelhada, a direita da forma é a esquerda. */
const pontasDaLinha = (f: Forma, r: Ret, rtl = false): [[number, number], [number, number]] => {
  const xs = f.virarH !== rtl ? [r.x + r.w, r.x] : [r.x, r.x + r.w];
  const ys = f.virarV ? [r.y + r.h, r.y] : [r.y, r.y + r.h];
  return [[xs[0]!, ys[0]!], [xs[1]!, ys[1]!]];
};
const alcasDe = (g: Objeto, r: Ret, rtl = false): Array<[ModoGrafico, number, number]> => {
  if (g.tipo !== "forma") return alcas(r);
  if (g.forma.grupo) return alcas(r);
  if (g.forma.noGrupo) return []; // escolhida dentro do grupo: move-se e redimensiona-se o grupo
  if (!ehLinha(g.forma)) return [...alcas(r), ["girar", r.x + r.w / 2, r.y - ALCA_GIRAR]];
  const [a, b] = pontasDaLinha(g.forma, r, rtl);
  return [["p1", ...a], ["p2", ...b]];
};
/** O ponto acerta o objeto? Linha: perto do traço. Forma vazada: só a borda, para dar para clicar nas células de dentro. */
function acerta(g: Objeto, r: Ret, x: number, py: number, FOLGA = 6, rtl = false): boolean {
  const px = rtl ? 2 * r.x + r.w - x : x; // a forma aparece desvirada

  const dentro = (d: number): boolean => px >= r.x - d && px <= r.x + r.w + d && py >= r.y - d && py <= r.y + r.h + d;
  if (g.tipo !== "forma") return dentro(0);
  if (ehLinha(g.forma)) {
    const [[ax, ay], [bx, by]] = pontasDaLinha(g.forma, r);
    const q = (bx - ax) ** 2 + (by - ay) ** 2;
    const k = q ? Math.max(0, Math.min(1, ((px - ax) * (bx - ax) + (py - ay) * (by - ay)) / q)) : 0;
    return Math.hypot(px - ax - k * (bx - ax), py - ay - k * (by - ay)) <= FOLGA + g.forma.espessura / 2;
  }
  if (g.forma.equacao) return dentro(0);
  if (g.forma.tracado && !g.forma.fundo && !g.forma.paragrafos.some((p) => p.texto)) {
    // desenho à mão: só o risco recebe o clique (no espaço da forma sem o giro nem o espelho)
    if (!dentro(FOLGA + g.forma.espessura + (g.forma.rotacao ? Math.max(r.w, r.h) / 2 : 0))) return false;
    const [mx, my, a] = [r.x + r.w / 2, r.y + r.h / 2, (-g.forma.rotacao * Math.PI) / 180];
    let [dx, dy] = [(px - mx) * Math.cos(a) - (py - my) * Math.sin(a), (px - mx) * Math.sin(a) + (py - my) * Math.cos(a)];
    if (g.forma.virarH) dx = -dx;
    if (g.forma.virarV) dy = -dy;
    return pontosDoTracado(g.forma.tracado).some((ps) => ps.some((q, i) => {
      const [b, c] = [ps[Math.max(0, i - 1)]!, q].map(([u, w]) => [(u - 0.5) * r.w, (w - 0.5) * r.h]) as [Ponto2, Ponto2];
      const comp = (c[0] - b[0]) ** 2 + (c[1] - b[1]) ** 2;
      const k = comp ? Math.max(0, Math.min(1, ((dx - b[0]) * (c[0] - b[0]) + (dy - b[1]) * (c[1] - b[1])) / comp)) : 0;
      return Math.hypot(dx - b[0] - k * (c[0] - b[0]), dy - b[1] - k * (c[1] - b[1])) <= FOLGA + g.forma.espessura / 2;
    }));
  }
  if (g.forma.grupo || g.forma.fundo || g.forma.paragrafos.some((p) => p.texto)) return dentro(0);
  return dentro(FOLGA) && !(px > r.x + FOLGA && px < r.x + r.w - FOLGA && py > r.y + FOLGA && py < r.y + r.h - FOLGA);
}
const LIM_LINHAS = 100_000;
const LIM_COLUNAS = 1_000;
/** A última linha e a última coluna de uma planilha do Excel. */
const LIM_LINHAS_EXCEL = 1_048_575;
const LIM_COLUNAS_EXCEL = 16_383;

interface Geometria {
  x: number[]; // início de cada coluna (px, sem cabeçalho); x[n] = total
  y: number[];
}

function acumular(n: number, tam: (i: number) => number): number[] {
  const out = new Array<number>(n + 1);
  out[0] = 0;
  for (let i = 0; i < n; i++) out[i + 1] = out[i]! + tam(i);
  return out;
}

/** Primeiro índice i com pos[i+1] > valor. */
function buscar(pos: number[], valor: number): number {
  let lo = 0;
  let hi = pos.length - 2;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (pos[mid + 1]! > valor) hi = mid;
    else lo = mid + 1;
  }
  return lo;
}

function fonteCss(est: Estilo): string {
  return `${est.italico ? "italic " : ""}${est.negrito ? "bold " : ""}${est.tamanho * PX}px ${pilhaDeFonte(est.fonte)}`;
}

/** O que a pessoa ajusta arrastando na tela e que vai para o arquivo. */
interface FotoVista {
  larguras: Map<number, number>;
  alturas: Map<number, number>;
  recolhidas: Set<number>;
  congelar: [number, number];
  dividir: Divisao | undefined;
}

const diferencas = (a: Map<number, number>, b: Map<number, number>): number[] => [...new Set([...a.keys(), ...b.keys()])].filter((k) => a.get(k) !== b.get(k));

function repor(mapa: Map<number, number>, k: number, n: number | undefined): void {
  if (n === undefined) mapa.delete(k);
  else mapa.set(k, n);
}

/** Seta da auditoria: `de` é o intervalo lido, `para` a fórmula que lê (índices de aba). */
interface Seta {
  de: { ai: number; l1: number; c1: number; l2: number; c2: number };
  para: { ai: number; l: number; c: number };
}

/** Montando a fórmula com o mouse (ver #apontar). */
interface Apontando {
  campo: HTMLInputElement;
  inicio: number;
  fim: number;
  ancora: { l: number; c: number };
  arrastando: boolean;
}

export class VisualizadorPlanilha {
  readonly #raiz: HTMLElement;
  readonly #opcoes: OpcoesVisualizador;
  #linhaDaArea: HTMLElement | null = null;
  #armazemVersoes: ArmazemVersoes | null = null;
  readonly #idSessao = novoIdDeSessao();
  readonly #outrosNaPlanilha = new Map<string, { nome: string; cor: string; aba: string; l: number; c: number }>();
  #aplicandoRemoto = false;
  #sincronizado = false;
  #ultimoCursor = "";
  #ultimaVersao = Date.now();
  #mudouDesdeVersao = false;
  #painelSegmentacao: HTMLElement | null = null;
  #painelAssistente: HTMLElement | null = null;
  /** Muda em `definirEditavel`; `opcoes.editavel` é só o valor inicial. */
  #editavel: boolean;
  /** A pessoa digitou na barra de fórmulas e ainda não confirmou. */
  #barraMexida = false;
  readonly #canvas: HTMLCanvasElement;
  readonly #rolagem: HTMLDivElement;
  readonly #espaco: HTMLDivElement;
  readonly #endereco: HTMLInputElement;
  readonly #conteudo: HTMLInputElement;
  #pincel: Estilo | null = null;
  #copia: { texto: string; dados: CopiaInterna; minis: MinigraficoCopiado[]; cortada: boolean } | null = null;
  readonly #barraAbas: HTMLDivElement;
  readonly #observador: ResizeObserver;
  #planilha: Planilha | null = null;
  #abaAtual = 0;
  /** Região "viva" com a descrição da célula ativa, para leitor de tela. */
  #anuncio!: HTMLElement;
  #ultimoAnuncio = "";
  #geo: Geometria = { x: [0], y: [0] };
  #sel: { l: number; c: number } | null = null;
  /** Ponta móvel da seleção (a outra é #sel, a célula ativa). */
  #foco: { l: number; c: number } | null = null;
  /** Outras faixas da seleção múltipla (Ctrl + clique), além da atual. */
  #outras: Intervalo[] = [];
  #odsConfirmado = false;
  #selecionando = false;
  // --- toque (celular e tablet): toque seleciona, arrastar rola, dois toques editam, segurar e arrastar seleciona um intervalo, pinça muda o zoom
  #toques = new Map<number, { x: number; y: number }>();
  #toque: ToqueAtivo | null = null;
  /** O último ponteiro foi um dedo: alças grandes, áreas de toque maiores e barra de ações. */
  #dedo = false;
  /** Distância entre o dedo e a célula que a alça de seleção segura. */
  #desvio = { x: 0, y: 0 };
  /** A alça do canto preenche (em vez de ajustar a seleção): pedido na barra de ações. */
  #modoPreencher = false;
  #acoes: HTMLElement | null = null;
  #tocouEm = 0;
  /** Onde começou a seleção com o ponteiro: arrastar de um cabeçalho continua pegando colunas (ou linhas) inteiras. */
  #zonaInicial: "celula" | "coluna" | "linha" | "canto" = "celula";
  #compacto = false;
  #teclado = 0;
  #alturaVista = 0;
  readonly #aoMudarVista = (): void => this.#medirTela();
  #selecionandoPorToque = false;
  #ultimoToque: { t: number; l: number; c: number; objeto?: Objeto } | null = null;
  #duploToqueEm = 0;
  #pinca: { dist: number; zoom: number } | null = null;
  /** As janelas da mesma planilha usam o mesmo histórico. */
  #historico = new Historico();
  readonly #editor: HTMLInputElement;
  #editando: { l: number; c: number; inicial: string } | null = null;
  /**
   * Montando a fórmula com o mouse: em qual campo, o trecho da referência posta e a célula onde o
   * clique começou. Clicar de novo sem digitar troca a referência; digitar encerra.
   */
  #apontando: Apontando | null = null;
  #cancelando = false;
  readonly #area: HTMLDivElement;
  readonly #calco: HTMLDivElement;
  #quadro = 0;
  #lc = LARG_CAB_PADRAO;
  #ac = ALT_CAB_PADRAO;
  #zoom = 1;
  #t: Tema = TEMAS.claro;
  #nomeTema: NomeTema = "claro";
  readonly #carregando: Carregando | null;
  /** Colunas que a pessoa redimensionou à mão: o texto delas fica na célula, sem se espalhar pelas vizinhas. */
  readonly #colunasRecolhidas = new WeakMap<Aba, Set<number>>();
  #grade: boolean | null = null;
  #cabecalhos = true;
  #barraVisivel = true;
  readonly #barra: HTMLDivElement;
  #faixa: Faixa | null;
  #arraste: { tipo: "col" | "lin"; indice: number; inicio: number; tamanho: number; antes: FotoVista } | null = null;
  #graficoSel: Objeto | null = null;
  /** Formas marcadas com Ctrl+clique, para agrupar. */
  #marcadas: Objeto[] = [];
  #avaliador: Avaliador | null = null;
  #nomeAberto: string | null = null;
  #dica: HTMLElement | null = null;
  #balao: HTMLElement | null = null;
  #notaAberta: string | null = null;
  /** Arraste da alça de preenchimento: a seleção de origem e até onde vai. */
  #alca: { origem: Intervalo; destino: { sentido: Sentido; area: Intervalo } | null } | null = null;
  #menu: HTMLElement | null = null;
  #busca: HTMLElement | null = null;
  #fontesLocais: string[] = [];
  #fontesNegadas = false;
  readonly #imagens = new WeakMap<Uint8Array, ImageBitmap | null>();
  #arrasteGrafico: ArrasteGrafico | null = null;

  constructor(container: HTMLElement, opcoes: OpcoesVisualizador = {}) {
    this.#opcoes = opcoes;
    definirIdioma(opcoes.idioma ?? "pt-BR");
    this.#atalhos = this.#guardaAtalhos ? atalhosGuardados() : soMudancas(lerAtalhos(opcoes.atalhos));
    this.#teclas = mapaDeTeclas(this.#atalhos);
    this.#editavel = !!opcoes.editavel;
    this.#raiz = container;
    this.#nomeTema = resolverTema(opcoes.tema, typeof matchMedia === "function" && matchMedia("(prefers-color-scheme: dark)").matches);
    this.#t = TEMAS[this.#nomeTema];
    aplicarVariaveis(container, this.#t);
    this.#carregando = opcoes.carregando === false ? null : criarCarregando(typeof opcoes.carregando === "object" ? opcoes.carregando : {});
    container.replaceChildren();
    Object.assign(container.style, { display: "flex", flexDirection: "column", overflow: "hidden", position: "relative", background: v("fundo"), color: v("barraTexto"), font: "12px system-ui, sans-serif" });

    const barra = document.createElement("div");
    this.#barra = barra;
    Object.assign(barra.style, { display: opcoes.barraDeFormula === false ? "none" : "flex", gap: "8px", alignItems: "center", padding: "4px 8px", borderBottom: `1px solid ${v("borda")}`, background: v("barraBg"), color: v("barraTexto"), minHeight: "24px" });
    const campo = (): HTMLInputElement => {
      const c = document.createElement("input");
      c.type = "text";
      c.spellcheck = false;
      Object.assign(c.style, { border: `1px solid ${v("borda")}`, background: v("fundo"), color: v("barraTexto"), font: "inherit", padding: "3px 6px", borderRadius: "4px", outline: "none", minWidth: "0" });
      return c;
    };
    const icone = (t: string, titulo: string, cor: string): HTMLSpanElement => {
      const s = document.createElement("span");
      s.textContent = t;
      s.title = titulo;
      Object.assign(s.style, { color: cor, cursor: "pointer", padding: "0 3px", userSelect: "none", fontStyle: t === "fx" ? "italic" : "normal", fontWeight: t === "fx" ? "600" : "400" });
      return s;
    };
    this.#endereco = campo();
    this.#endereco.style.width = "84px";
    this.#endereco.style.fontWeight = "600";
    this.#conteudo = campo();
    this.#conteudo.style.flex = "1";
    this.#conteudo.readOnly = !this.#editavel;
    this.#conteudo.addEventListener("input", () => {
      this.#barraMexida = true;
      this.#apontando = null;
      this.#agendar();
    });
    const cancelar = icone("✕", "Cancelar (Esc)", "#c0392b");
    const confirmar = icone("✓", "Confirmar (Enter)", "#107c41");
    cancelar.addEventListener("click", () => this.#cancelarBarra());
    confirmar.addEventListener("click", () => this.#confirmarBarra());
    this.#conteudo.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        this.#confirmarBarra();
      } else if (e.key === "Escape") {
        e.preventDefault();
        this.#cancelarBarra();
      }
    });
    this.#endereco.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        this.#irParaEndereco(this.#endereco.value);
      } else if (e.key === "Escape") {
        e.preventDefault();
        this.#atualizarBarra();
        this.#rolagem.focus({ preventScroll: true });
      }
    });
    barra.dataset.u2Barra = "";
    this.#conteudo.enterKeyHint = "done";
    this.#conteudo.autocapitalize = "off";
    const fx = icone("fx", "Inserir função", v("barraTexto"));
    fx.addEventListener("pointerdown", (e) => e.preventDefault()); // não tira o cursor do que está sendo digitado
    fx.addEventListener("click", () => this.ferramenta("inserirFuncao"));
    barra.append(this.#endereco, cancelar, confirmar, fx, this.#conteudo);
    fx.dataset.u2Fx = "";
    // guarda a dica em português: ao trocar o idioma, ela é traduzida de novo
    this.#dicasDaBarra = [[this.#endereco, "Caixa de nome: digite uma célula (ex.: B7), um intervalo (A1:C5) ou um nome definido e tecle Enter; um nome novo dá nome à seleção"], [cancelar, "Cancelar (Esc)"], [confirmar, "Confirmar (Enter)"], [fx, "Inserir função"]];
    this.#traduzirBarra();

    const area = document.createElement("div");
    Object.assign(area.style, { position: "relative", flex: "1", minHeight: "0" });
    this.#canvas = document.createElement("canvas");
    Object.assign(this.#canvas.style, { position: "absolute", inset: "0", width: "100%", height: "100%" });
    this.#rolagem = document.createElement("div");
    Object.assign(this.#rolagem.style, { position: "absolute", inset: "0", overflow: "auto" });
    this.#espaco = document.createElement("div");
    this.#rolagem.append(this.#espaco);
    this.#rolagem.dataset.u2Rolagem = "";
    this.#area = area;
    this.#rolagem.tabIndex = 0;
    this.#rolagem.style.outline = "none";
    // a grade é desenhada em canvas, que o leitor de tela não enxerga: a região abaixo diz a célula ativa
    this.#canvas.setAttribute("aria-hidden", "true");
    this.#rolagem.setAttribute("role", "application");
    this.#rolagem.setAttribute("aria-roledescription", "planilha");
    this.#rolagem.setAttribute("aria-label", tr("Planilha. Use as setas para andar pelas células."));
    this.#anuncio = document.createElement("div");
    this.#anuncio.setAttribute("role", "status");
    this.#anuncio.setAttribute("aria-live", "polite");
    this.#anuncio.setAttribute("aria-atomic", "true");
    Object.assign(this.#anuncio.style, { position: "absolute", width: "1px", height: "1px", overflow: "hidden", clip: "rect(0 0 0 0)", whiteSpace: "nowrap" });
    this.#editor = document.createElement("input");
    this.#editor.dataset.editor = "1";
    Object.assign(this.#editor.style, { position: "absolute", display: "none", boxSizing: "border-box", border: `2px solid ${v("selecao")}`, padding: "0 3px", margin: "0", outline: "none", background: v("fundo"), color: v("barraTexto"), zIndex: "5" });
    this.#editor.addEventListener("keydown", (e) => this.#teclarEditor(e));
    this.#editor.addEventListener("blur", () => this.#confirmarEdicao());
    // digitou: a referência apontada fica; as cores das referências acompanham o texto
    this.#editor.addEventListener("input", () => {
      this.#apontando = null;
      // a barra de fórmulas acompanha o que se digita na célula, e o campo cresce com o texto
      this.#conteudo.value = this.#editor.value;
      this.#posicionarEditor();
      this.#agendar();
    });
    this.#editor.enterKeyHint = "next";
    this.#editor.dir = "auto";
    this.#editor.autocapitalize = "off";
    this.#editor.autocomplete = "off";
    area.dataset.u2Area = "";
    area.append(this.#canvas, this.#rolagem, this.#editor, this.#anuncio);

    this.#barraAbas = document.createElement("div");
    Object.assign(this.#barraAbas.style, { display: opcoes.abas === false ? "none" : "flex", gap: "2px", padding: "0 6px", borderTop: `1px solid ${v("borda")}`, background: v("abasBg"), overflowX: "auto" });

    this.#faixa = opcoes.faixa ? this.#criarFaixa() : null;
    this.#barraAbas.dataset.u2Abas = "";
    const estilos = document.createElement("style");
    estilos.textContent = `${ESTILOS_COMPACTOS}
[data-u2-area][data-u2-rtl],[data-u2-area][data-u2-rtl]>*:not(canvas):not([data-u2-rolagem]){transform:scaleX(-1)}`;
    container.append(estilos);
    if (this.#faixa) container.append(this.#faixa.el);
    if (opcoes.assistente) {
      // grade e painel do assistente lado a lado (o painel entra só quando abrir)
      this.#linhaDaArea = document.createElement("div");
      Object.assign(this.#linhaDaArea.style, { display: "flex", flex: "1", minHeight: "0" });
      area.style.minWidth = "0";
      this.#linhaDaArea.append(area);
      container.append(barra, this.#linhaDaArea, this.#barraAbas);
    } else container.append(barra, area, this.#barraAbas);
    if (this.#faixa) container.append(this.#faixa.folha);
    // espaço do teclado virtual: encolhe a grade em vez de deixar o teclado por cima dela
    this.#calco = document.createElement("div");
    this.#calco.style.flex = "none";
    container.append(this.#calco);
    // teclas de acesso da faixa (Alt ou F10): a faixa decide se a tecla é dela
    for (const tipo of ["keydown", "keyup"] as const)
      container.addEventListener(tipo, (e) => {
        if (this.#faixa?.teclaDeAcesso(e)) {
          e.preventDefault();
          e.stopPropagation();
        }
      }, true);
    container.addEventListener("pointerdown", (e) => {
      const dedo = e.pointerType === "touch";
      if (dedo === this.#dedo) return;
      this.#dedo = dedo;
      if (!dedo) this.#esconderAcoes();
      this.#medirTela();
      this.#agendar();
    }, true);
    if (this.#carregando) container.append(this.#carregando.el);
    if (opcoes.colaboracao) this.#iniciarColaboracao(opcoes.colaboracao);
    this.#rolagem.addEventListener("scroll", () => {
      const aba = this.#aba;
      if (aba?.dividir) aba.dividir = { ...aba.dividir, dx: this.#rolagem.scrollLeft / this.#zoom, dy: this.#rolagem.scrollTop / this.#zoom };
      this.#agendar();
    });
    this.#rolagem.addEventListener("wheel", (e) => this.#rodinha(e), { passive: false });
    this.#rolagem.addEventListener("pointerdown", (e) => {
      if (this.#desenhando(e)) return;
      const barra = e.button === 0 ? this.#barraSob(e) : null;
      if (barra && this.#aba) {
        e.preventDefault();
        this.#confirmarEdicao();
        this.#esconderAcoes();
        // a barra não pula para baixo do ponteiro: guarda a distância de onde foi pega
        const p = this.#pontoDe(e);
        this.#arrasteDivisao = { ...barra, px: this.#divisao!.x - p.px, py: this.#divisao!.y - p.py, antes: this.#fotoDaVista(this.#aba) };
        this.#rolagem.setPointerCapture(e.pointerId);
        return;
      }
      if (this.#divisao && !this.#toques.size) {
        const novo = this.#painelSob(e);
        // o texto que está sendo digitado é gravado antes de a célula ativa mudar de painel
        if (novo.d !== this.#painel.d || novo.b !== this.#painel.b) {
          if (!this.#apontando) this.#confirmarEdicao();
          this.#painel = novo;
          this.#agendar();
        }
        this.#dedoNoPainel = e.pointerType === "touch" && !(novo.d && novo.b) ? { x: e.clientX, y: e.clientY } : null;
      }
      this.#apertar(e);
    });
    this.#rolagem.addEventListener("pointermove", (e) => {
      if (this.#desenhando(e)) return;
      if (this.#arrasteDivisao) return this.#moverDivisao(e);
      if (!this.#divisao || e.buttons) return this.#mover(e);
      this.#noPainel(this.#painelSob(e), () => this.#mover(e));
      const barra = this.#barraSob(e);
      if (barra) this.#rolagem.style.cursor = barra.x && barra.y ? "move" : barra.x ? "col-resize" : "row-resize";
    });
    this.#rolagem.addEventListener("pointerup", (e) => {
      if (this.#desenhando(e)) return;
      this.#dedoNoPainel = null;
      if (this.#arrasteDivisao) this.#soltarDivisao();
      else this.#soltar(e);
    });
    this.#rolagem.addEventListener("dblclick", (e) => {
      if (this.#desenho) return;
      if (Date.now() - this.#duploToqueEm < 800) return; // o duplo toque já editou a célula
      if (this.#barraSob(e)) return this.alternarDivisao();
      this.#duploClique(e);
    });
    // deixa o navegador rolar com um dedo, mas a pinça é nossa (zoom da planilha, não da página)
    this.#rolagem.style.touchAction = "pan-x pan-y";
    this.#rolagem.style.userSelect = "none";
    this.#rolagem.style.setProperty("-webkit-touch-callout", "none");
    // o toque já foi tratado: sem o clique de mouse que o navegador inventa depois (ele tiraria o foco do editor)
    this.#rolagem.addEventListener("touchend", (e) => {
      if (Date.now() - this.#tocouEm < 50 && e.cancelable) e.preventDefault();
    }, { passive: false });
    this.#rolagem.addEventListener("pointercancel", (e) => {
      if (this.#desenhando(e)) return;
      this.#dedoNoPainel = null;
      if (this.#arrasteDivisao) this.#soltarDivisao();
      this.#cancelarToque(e);
    });
    // segurando e arrastando para selecionar, o dedo não pode rolar a página
    this.#rolagem.addEventListener("touchmove", (e) => {
      if ((this.#dedoNoPainel || this.#arrasteDivisao || this.#selecionandoPorToque || this.#selecionando || this.#arraste || this.#alca || this.#arrasteGrafico || this.#usando) && e.cancelable) e.preventDefault();
    }, { passive: false });
    this.#rolagem.addEventListener("keydown", (e) => this.#teclar(e));
    this.#rolagem.addEventListener("copy", (e) => this.#aoCopiar(e, false));
    this.#rolagem.addEventListener("cut", (e) => this.#aoCopiar(e, true));
    this.#rolagem.addEventListener("paste", (e) => this.#aoColar(e));
    this.#rolagem.addEventListener("contextmenu", (e) => {
      // segurar o dedo seleciona um intervalo; o menu dele é a barra de ações
      if (this.#dedo) e.preventDefault();
      else this.#menuDeCelula(e);
    });
    this.#observador = new ResizeObserver(() => {
      this.#medirTela();
      const h = this.#rolagem.clientHeight;
      // a grade encolheu (teclado, painel de comandos): a célula ativa continua à vista
      if (h < this.#alturaVista && this.#dedo && this.#foco && this.#foco.l < LIM_LINHAS - 1 && this.#foco.c < LIM_COLUNAS - 1) this.#garantirVisivel(this.#foco.l, this.#foco.c);
      this.#alturaVista = h;
      this.#agendar();
    });
    this.#observador.observe(area);
    this.#observador.observe(container);
    window.visualViewport?.addEventListener("resize", this.#aoMudarVista);
    window.visualViewport?.addEventListener("scroll", this.#aoMudarVista);
    this.#medirTela();
    this.#atualizarFaixa();
    this.#fontesJaPermitidas();
  }

  /** Está no layout de tela estreita? */
  get compacto(): boolean {
    return this.#compacto;
  }

  /** Acerta o layout ao tamanho do componente e ao teclado virtual. */
  #medirTela(): void {
    const raiz = this.#raiz;
    const dedo = this.#dedo || (typeof matchMedia === "function" && matchMedia("(pointer: coarse)").matches);
    const modo = this.#opcoes.compacto ?? "auto";
    const compacto = modo === "auto" ? ehCompacto(raiz.clientWidth, raiz.clientHeight, dedo) : modo;
    if (compacto !== this.#compacto) {
      this.#compacto = compacto;
      raiz.toggleAttribute("data-u2-compacto", compacto);
      this.#faixa?.compactar(compacto);
      this.#agendar();
    }
    const r = raiz.getBoundingClientRect();
    const alturaPagina = document.documentElement.clientHeight;
    // só quem encosta na beirada da tela precisa fugir do recorte e da barra do aparelho
    raiz.toggleAttribute("data-u2-beirada", r.bottom >= alturaPagina - 1);
    const ativo = document.activeElement;
    const digitando = !!ativo && raiz.contains(ativo) && /^(INPUT|TEXTAREA)$/.test(ativo.tagName);
    const vv = window.visualViewport;
    const coberto = digitando && vv ? Math.min(cobertoPeloTeclado(r.bottom, alturaPagina, vv), Math.max(0, r.height - 120)) : 0;
    if (coberto !== this.#teclado) {
      this.#teclado = coberto;
      raiz.toggleAttribute("data-u2-digitando", coberto > 0);
      raiz.style.setProperty("--u2-teclado", `${coberto}px`);
      this.#calco.style.height = `${coberto}px`;
    }
  }

  #criarFaixa(): Faixa {
    definirAtalhosDasDicas(this.#atalhos);
    return criarFaixa(this.#acoesDaFaixa());
  }

  #acoesDaFaixa(): AcoesFaixa {
    return {
      copiar: () => void this.copiarSelecao(),
      idioma: (i) => this.definirIdioma(i),
      ...(this.#opcoes.assistente ? { assistente: () => this.alternarAssistente() } : {}),
      ajustarColunas: () => this.ajustarColunas(),
      ajustarLinhas: () => this.ajustarLinhas(),
      zoomMais: () => this.definirZoom(proximoZoom(this.#zoom, 1)),
      zoomMenos: () => this.definirZoom(proximoZoom(this.#zoom, -1)),
      zoom100: () => this.definirZoom(1),
      alternarGrade: () => this.alternarGrade(),
      alternarCabecalhos: () => this.alternarCabecalhos(),
      alternarBarraDeFormula: () => this.alternarBarraDeFormula(),
      alternarCongelar: () => this.alternarCongelar(),
      congelarPrimeira: (q) => this.congelarPrimeira(q),
      zoomSelecao: () => this.zoomNaSelecao(),
      alternarDivisao: () => this.alternarDivisao(),
      alternarPaginas: () => this.alternarPaginas(),
      imprimir: () => this.imprimir(),
      alternarTema: () => this.definirTema(this.#nomeTema === "escuro" ? "claro" : "escuro"),
      ...(this.#editavel ? { edicao: this.#acoesDeEdicao() } : {}),
    };
  }

  #avisoFechadoPara: Planilha | null = null;

  /** Permissão dada numa visita anterior: já mostra as fontes do computador, sem perguntar. */
  #fontesJaPermitidas(): void {
    if (!this.#editavel || !this.#faixa || !podeLerFontesDoComputador()) return;
    void permissaoDeFontesConcedida().then((sim) => {
      if (sim) void this.usarFontesDoComputador();
    });
  }

  get editavel(): boolean {
    return this.#editavel;
  }

  /**
   * Alterna entre ver e editar sem reabrir o arquivo: a aba, a seleção, a rolagem, o zoom e o
   * histórico do Ctrl+Z continuam. Ao desligar, o que estava sendo digitado é gravado.
   */
  definirEditavel(sim: boolean): void {
    if (sim === this.#editavel) return;
    if (!sim) {
      this.#confirmarEdicao();
      this.#gravarBarra();
      this.#pincel = null;
      this.#alca = null;
      this.#graficoSel = null;
      this.fecharLocalizar();
    }
    this.#fecharMenu();
    this.#editavel = sim;
    this.#conteudo.readOnly = !sim;
    if (this.#faixa) this.#trocarFaixa(true);
    const rolagem = this.#barraAbas.scrollLeft;
    this.#montarAbas();
    this.#pintarAbas();
    this.#barraAbas.scrollLeft = rolagem;
    this.#atualizarBarra();
    this.#avisoNaoGravados();
    this.#agendar();
    this.#fontesJaPermitidas();
  }

  /** Mostra ou esconde a faixa de opções, sem perder nada do que está na tela. */
  /**
   * Troca o idioma da interface (faixa, menus, avisos). Os números e datas seguem a `regiao`; os nomes das
   * funções seguem a região também (es: SUMA, BUSCARV…).
   */
  definirIdioma(i: Idioma): void {
    definirIdioma(i);
    this.#opcoes.idioma = i;
    this.#traduzirBarra();
    if (this.#faixa) this.#trocarFaixa(true);
    // o painel do assistente é refeito na próxima vez que abrir
    if (this.#painelAssistente) {
      const aberto = !this.#painelAssistente.hidden;
      this.#painelAssistente.remove();
      this.#painelAssistente = null;
      if (aberto) this.alternarAssistente(true);
    }
    this.#rolagem.setAttribute("aria-label", tr("Planilha. Use as setas para andar pelas células."));
    this.#pintarAbas();
    this.#agendar();
  }

  #atalhos: AtalhosDoUsuario = {};
  #teclas = mapaDeTeclas({});
  /** Quem embute não passou os atalhos: ficam no navegador. */
  get #guardaAtalhos(): boolean {
    return !this.#opcoes.atalhos && !this.#opcoes.aoMudarAtalhos;
  }

  #dicasDaBarra: Array<[HTMLElement, string]> = [];
  #traduzirBarra(): void {
    for (const [el, dica] of this.#dicasDaBarra) el.title = tr(dica);
  }

  get idioma(): Idioma {
    return this.#opcoes.idioma ?? "pt-BR";
  }

  definirFaixa(sim: boolean): void {
    if (sim === !!this.#faixa) return;
    this.#trocarFaixa(sim);
    this.#agendar();
    this.#fontesJaPermitidas();
  }

  #trocarFaixa(sim: boolean): void {
    // refazer a faixa (idioma, tema) não tira a pessoa da guia em que estava
    const guias = (): HTMLButtonElement[] => Array.from(this.#faixa?.el.querySelectorAll<HTMLButtonElement>("[data-u2-guias] button") ?? []);
    const aberta = guias().findIndex((b) => b.getAttribute("aria-current") === "true");
    this.#faixa?.el.remove();
    this.#faixa?.folha.remove();
    this.#faixa = sim ? this.#criarFaixa() : null;
    if (this.#faixa) {
      this.#raiz.prepend(this.#faixa.el);
      this.#calco.before(this.#faixa.folha);
      if (aberta > 0) guias()[aberta]?.click();
      this.#faixa.compactar(this.#compacto);
    }
    this.#atualizarFaixa();
  }

  /** Abre a partir dos bytes de um .xlsx. Mostra a tela de carregamento enquanto lê. */
  /**
   * Abre um arquivo de planilha: .xlsx/.xlsm, .xls, .ods, .csv/.tsv/.txt, HTML com tabela ou XML 2003.
   * O conteúdo decide o formato; `nome` só desempata (ex.: .tsv) e vira o nome usado ao salvar.
   */
  async abrir(bytes: Uint8Array | ArrayBuffer, nome?: string): Promise<void> {
    let b = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    // protegido por senha para abrir: pede a senha (de novo, se errada) e abre o que estava cifrado
    if (estaCriptografado(b)) {
      let aberto: Uint8Array | null = null;
      try {
        aberto = await descriptografarSemPerguntar(b);
      } catch (e) {
        void this.#escolher("Arquivo protegido", e instanceof Error ? e.message : String(e), ["OK"]);
        return;
      }
      let pergunta = `"${nome ?? "Este arquivo"}" está protegido. Senha:`;
      if (aberto) b = aberto;
      while (!aberto) {
        const senha = await this.#perguntar(pergunta, "", false, true);
        if (senha === null) return;
        try {
          this.mostrarCarregando("Abrindo arquivo protegido…");
          b = aberto = await descriptografar(b, senha);
        } catch (e) {
          if (!(e instanceof SenhaNecessaria)) {
            this.ocultarCarregando();
            void this.#escolher("Arquivo protegido", e instanceof Error ? e.message : String(e), ["OK"]);
            return;
          }
          pergunta = "A senha está incorreta. Tente de novo (maiúsculas e minúsculas contam):";
        } finally {
          this.ocultarCarregando();
        }
      }
    }
    if (nome) this.#nomeAberto = nome;
    // o arquivo de antes tinha ficado só para leitura por causa da senha: este começa como o programa pediu
    if (this.#soLeituraPor) {
      this.#soLeituraPor = null;
      this.definirEditavel(true);
    }
    this.mostrarCarregando();
    try {
      // cede o quadro para a tela de carregamento aparecer antes da leitura (que trava a página)
      await new Promise<void>((ok) => setTimeout(ok, 30));
      this.definirPlanilha(await lerEmSegundoPlano(b, { ...this.#opcoes, ...(nome ? { nome } : {}) }));
    } finally {
      this.ocultarCarregando();
    }
    if (this.#editavel && this.#planilha && restricaoDeModificar(this.#planilha)) {
      this.#soLeituraPor = this.#planilha;
      void this.#perguntarSeModifica().then(() => this.#editavel && (this.#soLeituraPor = null));
    }
  }

  /** A planilha que está só para leitura porque a senha para modificar não foi dada. */
  #soLeituraPor: Planilha | null = null;

  /** Mostra a tela de carregamento. `progresso`: 0 a 1, ou omitido para barra sem fim. */
  mostrarCarregando(rotulo?: string, progresso?: number | null): void {
    this.#carregando?.mostrar(rotulo, progresso);
  }

  ocultarCarregando(): void {
    this.#carregando?.ocultar();
  }

  get tema(): NomeTema {
    return this.#nomeTema;
  }

  definirTema(nome: NomeTema): void {
    if (nome === this.#nomeTema) return;
    this.#nomeTema = nome;
    this.#t = TEMAS[nome];
    aplicarVariaveis(this.#raiz, this.#t);
    this.#atualizarFaixa();
    this.#agendar();
  }

  definirPlanilha(p: Planilha): void {
    this.#definirPlanilha(p);
    // em tempo real: a primeira vez pede o que os outros já têm; depois, abrir outro arquivo vale para todos
    const cfg = this.#opcoes.colaboracao;
    if (cfg && !this.#aplicandoRemoto) {
      if (!this.#sincronizado) cfg.canal.enviar({ tipo: "ola", de: this.#idSessao, nome: cfg.nome, cor: cfg.cor ?? corDaPessoa(cfg.nome) });
      else cfg.canal.enviar({ tipo: "pasta", de: this.#idSessao, bytes: escreverXlsx(p) });
    }
  }

  #definirPlanilha(p: Planilha): void {
    this.fecharNovaJanela();
    this.#outras = [];
    this.#setas = [];
    this.#carregarFontes(["Calibri", ...p.estilos.map((e) => e.fonte)]);
    this.#planilha = p;
    // Planilha gerada por script costuma trazer fórmulas sem o valor calculado: calcula só essas.
    recalcular(p, { regiao: this.#regiao, somenteSemValor: true });
    this.#historico.limpar();
    this.#editando = null;
    // abre na primeira aba visível (as ocultas continuam no arquivo)
    const primeira = Math.max(0, p.abas.findIndex((a) => !a.oculta));
    this.#abaAtual = primeira;
    this.#montarAbas();
    this.#trocarAba(primeira);
    this.#avisoCortada(p);
    this.#avisoNaoGravados();
  }

  /** Faixa discreta no alto da grade quando o arquivo era maior que o limite de leitura. */
  #avisoCortada(p: Planilha): void {
    const cortadas = p.abas.filter((a) => a.cortada).map((a) => a.nome);
    this.#aviso("avisoCortada", cortadas.length ? `Arquivo muito grande: só uma parte foi carregada (${cortadas.join(", ")}). Salvar agora gravaria só essa parte.` : null, { top: "8px" });
  }

  /** O que o arquivo aberto tem e que o U2 não grava, em palavras (vazio se nada se perde ao salvar). */
  get naoGravados(): string[] {
    return [...(this.#planilha?.naoGravados ?? [])];
  }

  /** Ao editar, avisa uma vez por arquivo o que não será gravado. */
  #avisoNaoGravados(): void {
    const itens = this.#editavel && this.#avisoFechadoPara !== this.#planilha ? this.naoGravados : [];
    this.#aviso("avisoNaoGravados", itens.length ? `Ao salvar, este arquivo perde: ${itens.join("; ")}. Guarde o original.` : null, { bottom: "44px" }, () => (this.#avisoFechadoPara = this.#planilha));
  }

  #aviso(marca: "avisoCortada" | "avisoNaoGravados", mensagem: string | null, posicao: { top?: string; bottom?: string }, aoFechar?: () => void): void {
    this.#raiz.querySelectorAll<HTMLElement>("[role=status]").forEach((x) => x.dataset[marca] && x.remove());
    if (!mensagem) return;
    const aviso = document.createElement("div");
    aviso.dataset[marca] = "1";
    aviso.setAttribute("role", "status");
    Object.assign(aviso.style, { position: "absolute", left: "50%", transform: "translateX(-50%)", zIndex: "800", display: "flex", gap: "10px", alignItems: "center", maxWidth: "90%", padding: "6px 10px", borderRadius: "8px", background: "#FFF4CE", color: "#3B2E00", border: "1px solid #E0C25A", font: "12px system-ui, sans-serif", boxShadow: "0 2px 8px rgba(0,0,0,.15)", ...posicao });
    const texto = document.createElement("span");
    texto.textContent = mensagem;
    const fechar = document.createElement("button");
    fechar.type = "button";
    fechar.textContent = "✕";
    fechar.setAttribute("aria-label", "Fechar aviso");
    Object.assign(fechar.style, { border: "none", background: "transparent", cursor: "pointer", font: "inherit", color: "inherit" });
    fechar.addEventListener("click", () => {
      aviso.remove();
      aoFechar?.();
    });
    aviso.append(texto, fechar);
    if (getComputedStyle(this.#raiz).position === "static") this.#raiz.style.position = "relative";
    this.#raiz.append(aviso);
  }

  destruir(): void {
    this.fecharNovaJanela();
    if (this.#opcoes.colaboracao) {
      this.#opcoes.colaboracao.canal.enviar({ tipo: "tchau", de: this.#idSessao });
      this.#opcoes.colaboracao.canal.fechar();
    }
    this.#observador.disconnect();
    window.visualViewport?.removeEventListener("resize", this.#aoMudarVista);
    window.visualViewport?.removeEventListener("scroll", this.#aoMudarVista);
    cancelAnimationFrame(this.#quadro);
    this.#raiz.replaceChildren();
  }

  get #aba(): Aba | null {
    return this.#planilha?.abas[this.#abaAtual] ?? null;
  }

  #montarAbas(): void {
    this.#abasNaBarra = this.#assinaturaDasAbas();
    this.#barraAbas.replaceChildren();
    const editar = !!this.#editavel;
    (this.#planilha?.abas ?? []).forEach((a, i) => {
      if (a.oculta) return;
      const b = document.createElement("button");
      b.type = "button";
      b.textContent = a.nome;
      b.dataset.aba = String(i);
      Object.assign(b.style, { border: "none", padding: "5px 14px", cursor: "pointer", background: "transparent", color: v("abaTexto"), font: "inherit", whiteSpace: "nowrap" });
      b.addEventListener("click", () => {
        this.#trocarAba(i);
        // como no Excel: depois de escolher a aba o foco volta para a grade (Ctrl+Z, setas…)
        this.#rolagem.focus({ preventScroll: true });
      });
      if (editar) {
        b.title = tr("Duplo clique para renomear; botão direito (ou segurar o dedo) para mais opções");
        b.style.setProperty("-webkit-touch-callout", "none");
        b.style.userSelect = "none";
        b.addEventListener("dblclick", () => void this.renomearAba(i));
        // arrastar a aba para outro lugar da barra
        b.draggable = true;
        b.addEventListener("dragstart", (e) => {
          e.dataTransfer?.setData("text/plain", `u2-aba:${i}`);
          if (e.dataTransfer) e.dataTransfer.effectAllowed = "move";
        });
        b.addEventListener("dragover", (e) => {
          if (e.dataTransfer?.types.includes("text/plain")) {
            e.preventDefault();
            b.style.outline = `2px solid ${v("selecao")}`;
          }
        });
        b.addEventListener("dragleave", () => (b.style.outline = ""));
        b.addEventListener("drop", (e) => {
          b.style.outline = "";
          const m = /^u2-aba:(\d+)$/.exec(e.dataTransfer?.getData("text/plain") ?? "");
          if (!m) return;
          e.preventDefault();
          this.moverAba(Number(m[1]), i);
        });
        const menu = (x: number, y: number): void => {
          const p = this.#planilha;
          const visiveis = p ? abasVisiveis(p).length : 0;
          const ocultas = p ? p.abas.filter((x) => x.oculta === "hidden") : [];
          this.#abrirMenu(x, y, [
            ["Renomear", () => void this.renomearAba(i)],
            ["Duplicar", () => this.duplicarAba(i)],
            ["Cor da aba…", () => {
              this.#trocarAba(i);
              this.ferramenta("corDaAba");
            }],
            ["Mover para a esquerda", () => this.moverAba(i, i - 1), i > 0],
            ["Mover para a direita", () => this.moverAba(i, i + 1), !!p && i < p.abas.length - 1],
            ["Ocultar", () => this.ocultarAba(i, true), visiveis > 1],
            [ocultas.length ? `Reexibir… (${ocultas.length})` : "Reexibir…", () => this.#menuReexibir(x, y), ocultas.length > 0],
            ["Excluir", () => this.excluirAba(i), visiveis > 1],
          ]);
        };
        b.addEventListener("contextmenu", (e) => {
          e.preventDefault();
          if (!this.#dedo) menu(e.clientX, e.clientY);
        });
        // no toque: segurar abre o menu (o arrastar do navegador atrapalharia rolar as abas)
        let espera: ReturnType<typeof setTimeout> | undefined;
        let segurou = false;
        const soltar = (): void => clearTimeout(espera);
        b.addEventListener("pointerdown", (e) => {
          const dedo = e.pointerType === "touch";
          b.draggable = !dedo;
          segurou = false;
          if (dedo) espera = setTimeout(() => { segurou = true; menu(e.clientX, e.clientY); }, 500);
        });
        for (const ev of ["pointerup", "pointercancel", "pointerleave"] as const) b.addEventListener(ev, soltar);
        // o clique que vem ao levantar o dedo trocaria de aba e fecharia o menu
        // (ou cairia no item do menu que apareceu debaixo do dedo)
        b.addEventListener("touchend", (e) => { if (segurou && e.cancelable) e.preventDefault(); }, { passive: false });
      }
      this.#barraAbas.append(b);
    });
    if (editar && this.#planilha) {
      const mais = document.createElement("button");
      mais.type = "button";
      mais.textContent = "+";
      mais.title = tr("Nova aba");
      mais.setAttribute("aria-label", tr("Nova aba"));
      Object.assign(mais.style, { border: "none", padding: "3px 12px", cursor: "pointer", background: "transparent", color: v("abaTexto"), font: "inherit", fontSize: "16px" });
      mais.addEventListener("click", () => this.novaAba());
      this.#barraAbas.append(mais);
    }
  }

  #pintarAbas(): void {
    for (const b of Array.from(this.#barraAbas.children) as HTMLElement[]) {
      const ativa = b.dataset.aba === String(this.#abaAtual);
      b.style.background = ativa ? v("abaAtivaBg") : "transparent";
      b.style.fontWeight = ativa ? "600" : "400";
      b.style.color = ativa ? v("selecao") : v("abaTexto");
      b.style.borderBottom = ativa ? `2px solid ${v("selecao")}` : "2px solid transparent";
      const aba = this.#planilha?.abas[Number(b.dataset.aba)];
      const cor = b.dataset.aba && aba && this.#planilha ? corDaAba(this.#planilha, aba) : null;
      b.style.boxShadow = cor ? `inset 0 4px 0 ${cor}` : "";
    }
  }

  /** Inserir → Tabela dinâmica: escolhe os campos e cria uma aba com o resumo. Numa aba que já é dinâmica, edita os campos. */
  async tabelaDinamica(): Promise<void> {
    const p = this.#planilha;
    const aba = this.#aba;
    if (!p || !aba || !this.#editavel) return;
    if (aba.dinamica) return this.editarDinamica();
    const r = this.#intervaloUtil();
    const a = this.#sel;
    if (!r || !a) return;
    const naTabela = tabelaEm(aba, a.l, a.c);
    const t = naTabela?.cabecalho ? naTabela : null;
    const area = t ? { ...t.intervalo, l2: t.intervalo.l2 - (t.totais ? 1 : 0) } : r.l1 === r.l2 && r.c1 === r.c2 ? regiaoAtual(aba, a) : r;
    if (area.l2 <= area.l1) {
      void this.#escolher("Tabela dinâmica", "Selecione os dados com a linha de cabeçalho (ou uma célula dentro deles).", ["OK"]);
      return;
    }
    const def = await this.#dialogoDinamica(aba, area, null, t?.nome);
    if (!def) return;
    const nova = abaVazia(nomeLivreComo(p, "Dinâmica"), aba);
    if (!this.#calcularNaAba(nova, def)) return;
    this.#cancelarEdicao();
    this.#executar(comandoNovaAba(p, this.#abaAtual + 1, nova));
    this.#trocarAba(p.abas.indexOf(nova));
  }

  /** Muda os campos, os valores e os filtros da tabela dinâmica da aba ativa. */
  async editarDinamica(): Promise<void> {
    const p = this.#planilha;
    const aba = this.#aba;
    if (!p || !aba?.dinamica || !this.#editavel) return;
    const o = origemAtual(p, aba.dinamica);
    if (!o) {
      void this.#escolher("Tabela dinâmica", `Os dados de origem (aba "${aba.dinamica.origem}") não existem mais.`, ["OK"]);
      return;
    }
    const def = await this.#dialogoDinamica(o.aba, o.area, o.def, aba.dinamica.tabela);
    if (def) this.#refazerDinamica(aba, def, "Editar tabela dinâmica");
  }

  /** Dados → Atualizar: refaz a tabela dinâmica da aba ativa com os dados de agora. */
  atualizarDinamica(): void {
    const aba = this.#aba;
    if (!this.#planilha || !aba || !this.#editavel) return;
    if (!aba.dinamica) {
      void this.#escolher("Atualizar", "Esta aba não é uma tabela dinâmica criada no U2.", ["OK"]);
      return;
    }
    this.#refazerDinamica(aba, aba.dinamica, "Atualizar tabela dinâmica");
  }

  /** Os grupos que podem ser recolhidos (precisa de dois ou mais campos nas linhas). */
  #gruposDinamicos(aba: Aba): NonNullable<ReturnType<typeof calcularDinamica>>["grupos"] & object {
    if (!aba.dinamica || !this.#planilha) return [];
    try {
      return calcularDinamica(this.#planilha, aba.dinamica, this.#regiao)?.grupos ?? [];
    } catch {
      return [];
    }
  }

  #grupoDinamico(aba: Aba, l: number, c: number): { chave: string; recolhido: boolean } | null {
    return this.#gruposDinamicos(aba).find((g) => g.l === l && g.c === c) ?? null;
  }

  /**
   * Layout → Cores: troca o tema de cores do documento. As cores que vinham do tema (e os tons delas, como na paleta
   * do Excel) passam para as do tema novo; preto, branco e cores próprias ficam. Um passo só de desfazer.
   */
  trocarCoresDoTema(nome: string): void {
    const p = this.#planilha;
    const t = TEMAS_DOCUMENTO.find((x) => x.nome === nome);
    if (!p || !t || !this.#editavel) return;
    const atual = p.tema ?? TEMAS_DOCUMENTO[0]!.cores;
    const depois = trocaDeTema(p, t.cores, t.nome, atual);
    const antes = { estilos: p.estilos, tema: p.tema, temaXml: p.temaXml, condicionais: p.abas.map((a) => a.condicionais) };
    const abas = [...p.abas];
    const por = (x: { estilos: typeof p.estilos; tema: string[] | undefined; temaXml: string | undefined; condicionais: Array<(typeof abas)[number]["condicionais"]> }): void => {
      p.estilos = x.estilos;
      p.tema = x.tema;
      p.temaXml = x.temaXml;
      abas.forEach((a, i) => (a.condicionais = x.condicionais[i]));
      // formas com cor do tema: lidas de novo com as cores novas
      for (const a of abas) if (a.preservado?.formas) this.#cacheFormas.delete(a.preservado.formas);
    };
    this.#executar({ rotulo: `Cores do tema: ${t.nome}`, fazer: () => por(depois), desfazer: () => por(antes) });
  }

  /** Layout → Fontes: troca as fontes do tema. Quem usava a fonte de título ou de corpo acompanha; as outras ficam. */
  trocarFontesDoTema(nome: string): void {
    const p = this.#planilha;
    const f = FONTES_DOCUMENTO.find((x) => x.nome === nome);
    if (!p || !f || !this.#editavel) return;
    const depois = trocaDeFontes(p, f);
    const antes = { estilos: p.estilos, temaXml: p.temaXml };
    this.#executar({ rotulo: `Fontes do tema: ${f.nome}`, fazer: () => void Object.assign(p, depois), desfazer: () => void Object.assign(p, antes) });
  }

  /** Layout → Plano de fundo: imagem repetida atrás das células (null tira). Não é impressa. */
  async definirPlanoDeFundo(imagem: { mime: string; dados: Uint8Array } | null): Promise<boolean> {
    const aba = this.#aba;
    if (!aba || !this.#editavel) return false;
    if (imagem) {
      try {
        this.#imagens.set(imagem.dados, await createImageBitmap(new Blob([imagem.dados as Uint8Array<ArrayBuffer>], { type: imagem.mime })));
      } catch {
        void this.#escolher("Plano de fundo", "Não consegui ler esta imagem. Use PNG, JPEG, GIF ou BMP.", ["OK"]);
        return false;
      }
    }
    const antes = aba.fundoImagem;
    if (!imagem && !antes) return false;
    this.#executar({ rotulo: "Plano de fundo", fazer: () => void (aba.fundoImagem = imagem ?? undefined), desfazer: () => void (aba.fundoImagem = antes) });
    return true;
  }

  // ---- modos de exibição personalizados

  adicionarModoDeExibicao(nome: string): void {
    const p = this.#planilha;
    if (!p || !this.#editavel || !nome.trim()) return;
    const id = novoGuid().replace(/[{}]/g, "").toUpperCase();
    const antes = { vistas: p.vistas, abas: p.abas.map((a) => [a, a.vistas] as const) };
    const novas = p.abas.map((a): [Aba, VistaDaAba] => [a, {
      id, ...(a === this.#aba ? { ativa: true as const } : {}), zoom: this.#zoom, grade: this.#grade ?? a.mostrarGrade, cabecalhos: this.#cabecalhos,
      congelarLinhas: a.congelarLinhas, congelarColunas: a.congelarColunas, ocultaLinhas: new Set(a.ocultaLinhas), ocultaColunas: new Set(a.ocultaColunas),
      ...(a.filtro ? { filtro: a.filtro } : {}), ...(a === this.#aba && this.#sel ? { celula: { ...this.#sel } } : {}),
    }]);
    const depois = [...(p.vistas ?? []), { id, nome: nome.trim() }];
    this.#executar({
      rotulo: "Modo de exibição novo", afetadas: [],
      fazer: () => {
        p.vistas = depois;
        for (const [a, x] of novas) a.vistas = [...(a.vistas ?? []), x];
      },
      desfazer: () => {
        p.vistas = antes.vistas;
        for (const [a, x] of antes.abas) a.vistas = x;
      },
    });
  }

  excluirModoDeExibicao(id: string): void {
    const p = this.#planilha;
    if (!p || !this.#editavel) return;
    const antes = { vistas: p.vistas, abas: p.abas.map((a): [Aba, VistaDaAba[] | undefined] => [a, a.vistas]) };
    const depois = semVista(p, id);
    const por = (x: typeof antes): void => {
      p.vistas = x.vistas?.length ? x.vistas : undefined;
      for (const [a, y] of x.abas) a.vistas = y?.length ? y : undefined;
    };
    this.#executar({ rotulo: "Excluir modo de exibição", afetadas: [], fazer: () => por(depois), desfazer: () => por(antes) });
  }

  mostrarModoDeExibicao(id: string): void {
    const p = this.#planilha;
    if (!p) return;
    type Estado = Pick<Aba, "mostrarGrade" | "congelarLinhas" | "congelarColunas" | "ocultaLinhas" | "ocultaColunas" | "filtro" | "dividir">;
    const trocas = p.abas.flatMap((a): Array<[Aba, Estado, Estado]> => {
      const x = a.vistas?.find((y) => y.id === id);
      if (!x) return [];
      const { mostrarGrade, congelarLinhas, congelarColunas, ocultaLinhas, ocultaColunas, filtro, dividir } = a;
      const congela = x.congelarLinhas > 0 || x.congelarColunas > 0;
      return [[a, { mostrarGrade, congelarLinhas, congelarColunas, ocultaLinhas, ocultaColunas, filtro, dividir },
        { mostrarGrade: x.grade, congelarLinhas: x.congelarLinhas, congelarColunas: x.congelarColunas, ocultaLinhas: new Set(x.ocultaLinhas), ocultaColunas: new Set(x.ocultaColunas), filtro: x.filtro, dividir: congela ? undefined : dividir }]];
    });
    if (!trocas.length) return;
    const ativa = p.abas.findIndex((a) => !a.oculta && a.vistas?.some((y) => y.id === id && y.ativa));
    this.#executar({
      rotulo: "Mostrar modo de exibição",
      fazer: () => trocas.forEach(([a, , novo]) => Object.assign(a, novo)),
      desfazer: () => trocas.forEach(([a, velho]) => Object.assign(a, velho)),
    });
    if (trocas[0]![0].ocultaLinhas === trocas[0]![1].ocultaLinhas) return; // a proteção barrou
    if (ativa >= 0) this.#trocarAba(ativa);
    const x = this.#aba?.vistas?.find((y) => y.id === id);
    this.#grade = null;
    if (x) {
      if (x.cabecalhos !== this.#cabecalhos) this.alternarCabecalhos();
      this.definirZoom(x.zoom);
      if (x.celula) this.#irPara(x.celula, false);
    }
    this.#atualizarFaixa();
    this.#agendar();
  }

  /** Recolhe ou expande o grupo cujo rótulo está na célula (tabela dinâmica da aba ativa). */
  alternarGrupoDinamico(l: number, c: number): void {
    const aba = this.#aba;
    const g = aba ? this.#grupoDinamico(aba, l, c) : null;
    if (!aba?.dinamica || !g || !this.#editavel) return;
    const atuais = new Set(aba.dinamica.recolhidos ?? []);
    if (g.recolhido) atuais.delete(g.chave);
    else atuais.add(g.chave);
    this.#refazerDinamica(aba, { ...aba.dinamica, recolhidos: [...atuais] }, g.recolhido ? "Expandir grupo" : "Recolher grupo");
  }

  /** Recolher tudo (true) ou expandir tudo (false). */
  recolherDinamica(recolher: boolean): void {
    const aba = this.#aba;
    if (!aba?.dinamica || !this.#editavel) return;
    const recolhidos = recolher ? this.#gruposDinamicos(aba).filter((g) => g.c === 0).map((g) => g.chave) : [];
    this.#refazerDinamica(aba, { ...aba.dinamica, recolhidos }, recolher ? "Recolher tudo" : "Expandir tudo");
  }

  /** Campo calculado: uma conta com os campos da origem (ex.: =Receita-Custo), feita sobre as somas de cada grupo. */
  async inserirCampoCalculado(): Promise<void> {
    const p = this.#planilha;
    const aba = this.#aba;
    if (!p || !aba?.dinamica || !this.#editavel) return;
    const o = origemAtual(p, aba.dinamica);
    if (!o) return;
    const campos = Array.from({ length: o.area.c2 - o.area.c1 + 1 }, (_, i) => ({ nome: nomeDoCampo(o.aba, o.area.l1, { coluna: o.area.c1 + i }), coluna: o.area.c1 + i }));
    const nome = (await this.#perguntar("Nome do campo calculado:", `Campo${(aba.dinamica.calculados?.length ?? 0) + 1}`))?.trim();
    if (!nome) return;
    const exemplo = campos.slice(0, 2).map((c) => (/\s/.test(c.nome) ? `'${c.nome}'` : c.nome));
    let formula = `=${exemplo.join("-") || "0"}`;
    for (;;) {
      const f = await this.#perguntar(`Fórmula (feita sobre as somas de cada grupo). Campos: ${campos.map((c) => c.nome).join(", ")}. Nome com espaço vai entre aspas simples.`, formula);
      if (f === null) return;
      const comp = compilarCalculado(f, campos);
      if (typeof comp !== "string") {
        formula = f.trim().startsWith("=") ? f.trim() : `=${f.trim()}`;
        break;
      }
      formula = f;
      await this.#escolher("Campo calculado", comp, ["Corrigir"]);
    }
    this.#refazerDinamica(aba, { ...aba.dinamica, calculados: [...(aba.dinamica.calculados ?? []), { nome, formula }] }, "Inserir campo calculado");
  }

  async removerCampoCalculado(): Promise<void> {
    const aba = this.#aba;
    const lista = aba?.dinamica?.calculados ?? [];
    if (!aba?.dinamica || !lista.length || !this.#editavel) return;
    const qual = await this.#escolher("Remover campo calculado", "Qual campo calculado sai da tabela?", [...lista.map((c) => c.nome), "Cancelar"]);
    const k = lista.findIndex((c) => c.nome === qual);
    if (k < 0) return;
    const calculados = lista.filter((_, i) => i !== k);
    this.#refazerDinamica(aba, { ...aba.dinamica, calculados }, "Remover campo calculado");
  }

  /** Segmentação de dados: um painel com um botão por valor do campo, que filtra a tabela. */
  async inserirSegmentacao(): Promise<void> {
    const p = this.#planilha;
    const aba = this.#aba;
    if (!p || !aba || !this.#editavel) return;
    if (!aba.dinamica) return this.#segmentarTabela(aba);
    const o = origemAtual(p, aba.dinamica);
    if (!o) return;
    const ja = new Set(aba.dinamica.segmentacoes ?? []);
    const campos = Array.from({ length: o.area.c2 - o.area.c1 + 1 }, (_, i) => o.area.c1 + i).filter((c) => !ja.has(c));
    if (!campos.length) return;
    const nomes = campos.map((c) => nomeDoCampo(o.aba, o.area.l1, { coluna: c }));
    const qual = await this.#escolher("Segmentação de dados", "Filtrar a tabela por qual campo?", [...nomes, "Cancelar"]);
    const k = nomes.indexOf(qual ?? "");
    if (k < 0) return;
    this.#refazerDinamica(aba, { ...aba.dinamica, segmentacoes: [...ja, campos[k]!] }, "Inserir segmentação de dados");
  }

  async #segmentarTabela(aba: Aba): Promise<void> {
    const a = this.#sel;
    const t = (a && tabelaEm(aba, a.l, a.c)) ?? (aba.tabelas?.length === 1 ? aba.tabelas[0]! : null);
    if (!t?.cabecalho) return void this.#escolher("Segmentação de dados", "Clique numa tabela (Inserir → Tabela) ou numa tabela dinâmica antes.", ["OK"]);
    const ja = t.segmentacoes ?? [];
    const campos = nomesDasColunas(aba, t).filter((n) => !ja.includes(n));
    if (!campos.length) return;
    const qual = await this.#escolher("Segmentação de dados", "Filtrar a tabela por qual campo?", [...campos, "Cancelar"]);
    if (qual && campos.includes(qual)) this.#trocarSegmentacoes(aba, t, [...ja, qual], "Inserir segmentação de dados");
  }

  /** Troca os painéis da tabela e, se vier, o filtro de uma coluna (null: sem filtro), num passo só. */
  #trocarSegmentacoes(aba: Aba, t: Tabela, segmentacoes: string[], rotulo: string, filtrar?: { c: number; textos: string[] | null }): void {
    const antes = t.segmentacoes;
    const filtroAntes = aba.filtro;
    const ocultas = new Set(aba.ocultaLinhas);
    let novo = filtroAntes;
    if (filtrar) {
      const base = filtroAntes?.tabela === t.nome ? filtroAntes : { intervalo: { ...t.intervalo, l2: t.intervalo.l2 - (t.totais ? 1 : 0) }, colunas: new Map<number, Set<string>>(), tabela: t.nome };
      const colunas = new Map(base.colunas);
      const condicoes = new Map((base as Filtro).condicoes);
      condicoes.delete(filtrar.c);
      if (filtrar.textos) colunas.set(filtrar.c, new Set(filtrar.textos));
      else colunas.delete(filtrar.c);
      novo = { ...base, colunas, condicoes: condicoes.size ? condicoes : undefined };
    }
    // a tabela é procurada pelo nome: desfazer uma linha inserida troca o objeto dela
    const por = (x: string[] | undefined): void => {
      const atual = aba.tabelas?.find((y) => y.nome === t.nome);
      if (atual) atual.segmentacoes = x;
    };
    this.#executar({
      rotulo,
      fazer: () => {
        por(segmentacoes.length ? segmentacoes : undefined);
        if (!novo || novo === filtroAntes) return;
        // a aba tem um filtro só: o de outro lugar sai
        if (filtroAntes && filtroAntes.tabela !== t.nome) mostrarTudo(aba, filtroAntes);
        aba.filtro = novo;
        aplicarFiltro(aba, novo);
      },
      desfazer: () => {
        por(antes);
        aba.filtro = filtroAntes;
        aba.ocultaLinhas = new Set(ocultas);
      },
    });
    this.#rolagem.focus({ preventScroll: true });
  }

  /** Mostra os painéis de segmentação da aba ativa (some nas outras). */
  #atualizarSegmentacoes(): void {
    const rolado = this.#painelSegmentacao?.scrollTop ?? 0;
    this.#painelSegmentacao?.remove();
    this.#painelSegmentacao = null;
    const p = this.#planilha;
    const aba = this.#aba;
    if (!p || !aba) return;
    const raiz = document.createElement("div");
    raiz.dataset.u2Segmentacao = "";
    Object.assign(raiz.style, { position: "absolute", top: "8px", right: "16px", zIndex: "4", display: "flex", flexDirection: "column", gap: "8px", maxHeight: "calc(100% - 16px)", overflowY: "auto", font: "12px system-ui, sans-serif" });
    const def = aba.dinamica;
    const o = def?.segmentacoes?.length ? origemAtual(p, def) : null;
    if (def && o) {
      for (const coluna of def.segmentacoes!) {
        const campo = { coluna: coluna + (o.area.c1 - def.intervalo.c1) };
        const ocultos = new Set(def.filtros?.find((f) => f.coluna === coluna && !f.agrupar)?.ocultos ?? []);
        const mudar = (ocultosNovos: string[], rotulo: string, semSegmentacao = false): void => {
          const resto = (def.filtros ?? []).filter((f) => !(f.coluna === coluna && !f.agrupar));
          const filtros = ocultosNovos.length ? [...resto, { coluna, ocultos: ocultosNovos }] : resto;
          const segmentacoes = semSegmentacao ? def.segmentacoes!.filter((x) => x !== coluna) : def.segmentacoes;
          this.#refazerDinamica(aba, { ...def, filtros, segmentacoes }, rotulo);
          // o painel é refeito: o foco volta para a grade (Ctrl+Z e as setas continuam valendo)
          this.#rolagem.focus({ preventScroll: true });
        };
        raiz.append(this.#painelDeValores(nomeDoCampo(o.aba, o.area.l1, campo), rotulosDoCampo(o.aba, o.area, campo, this.#regiao), ocultos, (fora) => mudar(fora, "Filtrar pela segmentação"), () => mudar([], "Limpar filtro da segmentação"), () => mudar([], "Tirar segmentação de dados", true)));
      }
    }
    for (const t of this.#editavel ? (aba.tabelas ?? []) : []) {
      if (!t.segmentacoes || !t.cabecalho) continue;
      const nomes = nomesDasColunas(aba, t);
      const area: Filtro = { intervalo: { ...t.intervalo, l2: t.intervalo.l2 - (t.totais ? 1 : 0) }, colunas: new Map() };
      for (const nome of t.segmentacoes) {
        const k = nomes.indexOf(nome);
        if (k < 0) continue; // a coluna foi excluída ou mudou de nome
        const c = t.intervalo.c1 + k;
        const textos = valoresDaColuna(aba, area, c);
        const marcados = aba.filtro?.tabela === t.nome ? valoresMarcados(aba, aba.filtro, c) : null;
        const ocultos = new Set(marcados ? textos.filter((x) => !marcados.has(x)) : []);
        raiz.append(this.#painelDeValores(nome, textos.map((x) => ({ chave: x, texto: x || tr("(vazio)") })), ocultos,
          (fora) => this.#trocarSegmentacoes(aba, t, t.segmentacoes!, "Filtrar pela segmentação", { c, textos: fora.length ? textos.filter((x) => !fora.includes(x)) : null }),
          () => this.#trocarSegmentacoes(aba, t, t.segmentacoes!, "Limpar filtro da segmentação", { c, textos: null }),
          () => this.#trocarSegmentacoes(aba, t, t.segmentacoes!.filter((x) => x !== nome), "Tirar segmentação de dados", { c, textos: null })));
      }
    }
    if (!raiz.childElementCount) return;
    this.#area.append(raiz);
    raiz.scrollTop = rolado;
    this.#painelSegmentacao = raiz;
  }

  #painelDeValores(nome: string, rotulos: Array<{ chave: string; texto: string }>, ocultos: Set<string>, esconder: (fora: string[]) => void, aoLimpar: () => void, aoTirar: () => void): HTMLElement {
    const caixa = document.createElement("section");
    caixa.setAttribute("aria-label", tr(`Segmentação: ${nome}`));
    Object.assign(caixa.style, { width: "180px", flex: "none", background: v("fundo"), color: v("barraTexto"), border: `1px solid ${v("faixaBorda")}`, borderRadius: "6px", boxShadow: "0 2px 8px rgba(0,0,0,.15)", padding: "6px" });
    const topo = document.createElement("div");
    Object.assign(topo.style, { display: "flex", alignItems: "center", gap: "4px", marginBottom: "4px" });
    const t = document.createElement("strong");
    t.textContent = nome;
    t.style.flex = "1";
    const limpar = document.createElement("button");
    limpar.type = "button";
    limpar.textContent = "⨯";
    limpar.title = tr("Limpar o filtro");
    limpar.setAttribute("aria-label", tr(`Limpar o filtro de ${nome}`));
    limpar.disabled = !ocultos.size;
    const fechar = document.createElement("button");
    fechar.type = "button";
    fechar.textContent = "✕";
    fechar.title = tr("Tirar esta segmentação (o filtro sai junto)");
    fechar.setAttribute("aria-label", tr(`Tirar a segmentação de ${nome}`));
    for (const b of [limpar, fechar]) Object.assign(b.style, { border: "none", background: "transparent", color: "inherit", cursor: "pointer", font: "inherit", padding: "2px 4px" });
    topo.append(t, limpar, fechar);
    limpar.addEventListener("click", aoLimpar);
    fechar.addEventListener("click", aoTirar);
    const valores = document.createElement("div");
    Object.assign(valores.style, { maxHeight: "240px", overflowY: "auto" });
    const todos = rotulos.map((y) => y.chave);
    for (const x of rotulos.slice(0, 500)) {
      const b = document.createElement("button");
      b.type = "button";
      b.textContent = x.texto;
      const marcado = !ocultos.has(x.chave);
      b.setAttribute("aria-pressed", String(marcado && ocultos.size > 0));
      Object.assign(b.style, { display: "block", width: "100%", textAlign: "left", margin: "2px 0", padding: "4px 8px", borderRadius: "4px", cursor: "pointer", font: "inherit", border: `1px solid ${v("faixaBorda")}`, background: marcado ? v("marcado") : v("fundo"), color: marcado ? v("barraTexto") : v("rotulo") });
      // clique: só este (como no Excel); Ctrl+clique: junta ou tira este da seleção
      b.addEventListener("click", (e) => {
        let fora: string[];
        if (e.ctrlKey || e.metaKey) fora = ocultos.has(x.chave) ? [...ocultos].filter((k) => k !== x.chave) : [...ocultos, x.chave];
        else fora = ocultos.size && !ocultos.has(x.chave) && todos.filter((k) => !ocultos.has(k)).length === 1 ? [] : todos.filter((k) => k !== x.chave);
        if (fora.length >= todos.length) return; // nada escolhido: não deixa a tabela vazia
        esconder(fora);
      });
      valores.append(b);
    }
    caixa.append(topo, valores);
    return caixa;
  }

  /** Calcula e preenche a aba; false (com aviso) se não deu. */
  #calcularNaAba(aba: Aba, def: DefinicaoDinamica): boolean {
    const p = this.#planilha!;
    try {
      const res = calcularDinamica(p, def, this.#regiao);
      if (!res) {
        void this.#escolher("Tabela dinâmica", `Os dados de origem (aba "${def.origem}") ou as colunas dos valores não existem mais.`, ["OK"]);
        return false;
      }
      const estilos = new Map<string, number>();
      const estilo = (tipo: TipoDeLinha, formato: string): number => {
        const k = `${tipo}|${formato}`;
        let e = estilos.get(k);
        if (e === undefined) {
          const base = tipo === "cabecalho" ? { negrito: true, fundo: "#DDEBF7" } : tipo === "total" || tipo === "subtotal" ? { negrito: true } : tipo === "nota" ? { italico: true } : {};
          estilos.set(k, (e = tipo === "dado" && formato === "General" ? 0 : estiloDerivado(p, 0, { ...base, formato })));
        }
        return e;
      };
      preencherAba(aba, res, estilo, (n, f) => formatarValor(n, f, this.#regiao));
      const graficos = atualizarGraficosDinamicos(aba, res);
      if (graficos) aba.graficos = graficos;
      aba.dinamica = def;
      // largura pelo conteúdo (só na primeira vez de cada coluna: a que a pessoa ajustou fica)
      for (let c = 0; c < aba.colunas; c++) {
        if (aba.largurasColunas.has(c)) continue;
        let n = 0;
        res.tipos.forEach((t, l) => {
          const x = aba.celulas.get(chave(l, c));
          // o título de cima e as notas podem passar por cima das vizinhas
          if (x && t !== "nota" && !(l === 0 && res.colunaTotal !== null)) n = Math.max(n, x.texto.length);
        });
        aba.largurasColunas.set(c, Math.min(320, Math.max(72, n * 7.5 + 16)));
      }
      return true;
    } catch (e) {
      if (!(e instanceof DinamicaGrande)) throw e;
      void this.#escolher("Tabela dinâmica", e.message, ["OK"]);
      return false;
    }
  }

  #refazerDinamica(aba: Aba, def: DefinicaoDinamica, rotulo: string): void {
    type Foto = Pick<Aba, "celulas" | "linhas" | "colunas" | "largurasColunas" | "dinamica" | "graficos" | "preservado">;
    const foto = (a: Aba): Foto => ({ celulas: a.celulas, linhas: a.linhas, colunas: a.colunas, largurasColunas: a.largurasColunas, dinamica: a.dinamica, graficos: a.graficos, preservado: a.preservado });
    const molde: Aba = { ...aba, largurasColunas: new Map(aba.largurasColunas) };
    if (!this.#calcularNaAba(molde, def)) return;
    // a dinâmica que veio do Excel continua a dele se só foi atualizada, no mesmo tamanho; senão vai a que o U2 gera
    const g = aba.preservado?.guardados;
    if (g?.dinamicas) {
      const mesma = JSON.stringify(def) === JSON.stringify(aba.dinamica) && molde.linhas === aba.linhas && molde.colunas === aba.colunas;
      molde.preservado = { ...aba.preservado, guardados: { ...g, dinamicas: mesma ? g.dinamicas.map((d) => ({ ...d, atualizada: true as const })) : undefined } };
    }
    const antes = foto(aba);
    const depois = foto(molde);
    const por = (x: Foto): void => {
      Object.assign(aba, x);
      if (this.#graficoSel?.tipo !== "forma" && this.#graficoSel?.tipo !== "imagem" && this.#graficoSel?.tipo !== "controle" && this.#graficoSel && !aba.graficos?.includes(this.#graficoSel)) this.#graficoSel = null;
      this.#montarGeometria(aba);
    };
    this.#executar({ rotulo, fazer: () => por(depois), desfazer: () => por(antes) });
  }

  #dialogoDinamica(aba: Aba, area: Intervalo, atual: DefinicaoDinamica | null, tabela: string | undefined): Promise<DefinicaoDinamica | null> {
    return new Promise((responder) => {
      const el = criarDialogoDinamica(this.#planilha!, aba, area, atual, tabela, this.#regiao, (d) => {
        el.remove();
        this.#rolagem.focus({ preventScroll: true });
        responder(d);
      });
      this.#raiz.append(el);
      el.querySelector("select")?.focus();
    });
  }

  novaAba(): void {
    const p = this.#planilha;
    if (!p || !this.#editavel || !this.#estruturaLivre()) return;
    const aba = abaVazia(nomeLivre(p), this.#aba ?? undefined);
    if (this.#gravar([`nova aba ${aba.nome}`], () => this.novaAba())) {
      if (this.#gravador) this.#gravador.aba = this.#aba?.nome ?? "";
      return;
    }
    this.#cancelarEdicao();
    this.#executar(comandoNovaAba(p, this.#abaAtual + 1, aba));
    this.#trocarAba(p.abas.indexOf(aba));
    this.#rolagem.focus({ preventScroll: true });
  }

  /** Duplica a aba `i` (logo depois dela) e vai para a cópia. Desfazível. */
  duplicarAba(i: number): void {
    const p = this.#planilha;
    const aba = p?.abas[i];
    if (!p || !aba || !this.#editavel || !this.#estruturaLivre()) return;
    this.#cancelarEdicao();
    const c = comandoDuplicarAba(p, aba);
    this.#executar(c);
    const copia = p.abas[i + 1];
    if (copia) this.#trocarAba(i + 1);
    this.#rolagem.focus({ preventScroll: true });
  }

  /** Renomeia a aba `i`; sem `nome`, pergunta. As fórmulas que a citam acompanham. */
  async renomearAba(i: number, nome?: string): Promise<boolean> {
    const p = this.#planilha;
    const aba = p?.abas[i];
    if (!p || !aba || !this.#editavel || !this.#estruturaLivre()) return false;
    let novo = nome ?? (await this.#perguntar("Novo nome da aba:", aba.nome));
    while (novo !== null) {
      const erro = erroDoNome(p, novo, aba);
      if (!erro) break;
      if (nome !== undefined) return false;
      novo = await this.#perguntar(`${erro} Outro nome:`, novo);
    }
    if (novo === null || novo.trim() === aba.nome || !p.abas.includes(aba)) return false;
    const nomeNovo = novo.trim();
    const comando = comandoRenomearAba(p, aba, novo);
    if (aba === this.#aba && this.#gravar([`renomear aba ${nomeNovo}`], () => this.#executar(comando))) {
      if (this.#gravador) this.#gravador.aba = aba.nome;
    } else this.#executar(comando);
    this.#rolagem.focus({ preventScroll: true });
    return true;
  }

  /** Oculta (ou reexibe) a aba `i`. A última aba visível não pode ser ocultada. */
  ocultarAba(i: number, ocultar: boolean): void {
    const p = this.#planilha;
    const aba = p?.abas[i];
    if (!p || !aba || !this.#editavel || !this.#estruturaLivre()) return;
    const c = comandoOcultarAba(p, aba, ocultar);
    if (!c) return;
    this.#cancelarEdicao();
    this.#executar(c);
    if (!ocultar) this.#trocarAba(i);
    this.#rolagem.focus({ preventScroll: true });
  }

  #menuReexibir(x: number, y: number): void {
    const p = this.#planilha;
    if (!p) return;
    const itens = p.abas.map((a, i) => [a, i] as const).filter(([a]) => a.oculta === "hidden").map(([a, i]) => [a.nome, () => this.ocultarAba(i, false)] as [string, () => void]);
    this.#abrirMenu(x, y, itens);
  }

  /** Muda a aba `de` para a posição `para` (0-based, contando as ocultas). Desfazível. */
  moverAba(de: number, para: number): void {
    const p = this.#planilha;
    const aba = p?.abas[de];
    if (!p || !aba || !this.#editavel || !this.#estruturaLivre()) return;
    const c = comandoMoverAba(p, aba, para);
    if (!c) return;
    this.#cancelarEdicao();
    this.#executar(c);
    this.#rolagem.focus({ preventScroll: true });
  }

  excluirAba(i: number): void {
    const p = this.#planilha;
    const aba = p?.abas[i];
    if (!p || !aba || aba.oculta || abasVisiveis(p).length < 2 || !this.#editavel || !this.#estruturaLivre()) return;
    this.#cancelarEdicao();
    this.#executar(comandoExcluirAba(p, aba));
    this.#rolagem.focus({ preventScroll: true });
  }

  /** Depois de um comando que mexeu nas abas: refaz a barra e continua na mesma aba (ou na vizinha). */
  #sincronizarAbas(mostrada: Aba | null): void {
    const abas = this.#planilha?.abas ?? [];
    this.#montarAbas();
    const i = mostrada && !mostrada.oculta ? abas.indexOf(mostrada) : -1;
    if (i < 0) {
      // a aba mostrada sumiu ou foi ocultada: vai para a visível mais próxima
      const perto = abas.map((a, k) => [a, k] as const).filter(([a]) => !a.oculta).sort((x, y) => Math.abs(x[1] - this.#abaAtual) - Math.abs(y[1] - this.#abaAtual))[0];
      this.#trocarAba(perto ? perto[1] : 0);
    }
    else {
      this.#abaAtual = i;
      this.#pintarAbas();
    }
  }

  #abrirMenu(x: number, y: number, itens: Array<[string, () => void, boolean?]>): void {
    this.#fecharMenu();
    const menu = document.createElement("div");
    menu.setAttribute("role", "menu");
    Object.assign(menu.style, { position: "fixed", zIndex: "1000", minWidth: "140px", padding: "4px", borderRadius: "8px", background: v("faixaBg"), border: `1px solid ${v("borda")}`, boxShadow: "0 6px 20px rgba(0,0,0,.25)", font: "13px system-ui, sans-serif" });
    for (const [texto, acao, ativo = true] of itens) {
      const b = document.createElement("button");
      b.type = "button";
      b.setAttribute("role", "menuitem");
      b.textContent = tr(texto);
      b.disabled = !ativo;
      Object.assign(b.style, { display: "block", width: "100%", textAlign: "left", border: "none", background: "transparent", color: v("botaoTexto"), padding: "6px 10px", cursor: ativo ? "pointer" : "default", opacity: ativo ? "1" : "0.45", font: "inherit" });
      b.addEventListener("click", () => {
        this.#fecharMenu();
        acao();
      });
      menu.append(b);
    }
    this.#raiz.append(menu);
    this.#posicionarFlutuante(menu, x, y);
    this.#fecharAoClicarFora(menu);
  }

  #posicionarFlutuante(el: HTMLElement, x: number, y: number): void {
    el.style.left = `${Math.max(4, Math.min(x, window.innerWidth - el.offsetWidth - 4))}px`;
    el.style.top = `${Math.max(4, y + el.offsetHeight > window.innerHeight ? y - el.offsetHeight : y)}px`;
  }

  #fecharAoClicarFora(el: HTMLElement): void {
    this.#menu = el;
    const fora = (e: Event): void => {
      if (!el.isConnected) document.removeEventListener("pointerdown", fora, true);
      else if (!el.contains(e.target as Node)) {
        document.removeEventListener("pointerdown", fora, true);
        this.#fecharMenu();
      }
    };
    document.addEventListener("pointerdown", fora, true);
    el.addEventListener("keydown", (e) => {
      e.stopPropagation();
      if (e.key === "Escape") this.#fecharMenu();
    });
  }

  #fecharMenu(): void {
    this.#menu?.remove();
    this.#menu = null;
  }

  // ---- localizar e substituir

  /** Abre a caixa de localizar (com `substituir`, também troca; só na edição). */
  abrirLocalizar(substituir = false): void {
    this.fecharLocalizar();
    const trocar = substituir && !!this.#editavel;
    const caixa = document.createElement("div");
    caixa.setAttribute("role", "search");
    Object.assign(caixa.style, { position: "absolute", top: "6px", right: "22px", zIndex: "20", display: "flex", flexDirection: "column", gap: "8px", width: "330px", maxWidth: "calc(100% - 40px)", padding: "10px", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), border: `1px solid ${v("borda")}`, boxShadow: "0 6px 20px rgba(0,0,0,.25)", font: "13px system-ui, sans-serif" });
    const linha = (...els: HTMLElement[]): HTMLDivElement => {
      const d = document.createElement("div");
      Object.assign(d.style, { display: "flex", gap: "6px", alignItems: "center", flexWrap: "wrap" });
      d.append(...els);
      return d;
    };
    const campo = (rotulo: string): HTMLInputElement => {
      const i = document.createElement("input");
      i.placeholder = rotulo;
      i.setAttribute("aria-label", rotulo);
      Object.assign(i.style, { flex: "1", minWidth: "0", padding: "5px 8px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit" });
      return i;
    };
    const botao = (texto: string, acao: () => void, rotulo = texto): HTMLButtonElement => {
      const b = document.createElement("button");
      b.type = "button";
      b.textContent = texto;
      b.setAttribute("aria-label", rotulo);
      Object.assign(b.style, { padding: "4px 10px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", cursor: "pointer", font: "inherit" });
      b.addEventListener("click", acao);
      return b;
    };
    const marca = (texto: string): [HTMLLabelElement, HTMLInputElement] => {
      const r = document.createElement("label");
      const i = document.createElement("input");
      i.type = "checkbox";
      Object.assign(r.style, { display: "flex", gap: "4px", alignItems: "center" });
      r.append(i, texto);
      return [r, i];
    };
    const termo = campo("Localizar");
    const por = campo("Substituir por");
    const [rMaius, maius] = marca("Maiúsculas");
    const [rInteira, inteira] = marca("Célula inteira");
    const aviso = document.createElement("span");
    aviso.setAttribute("aria-live", "polite");
    const opcoes = (): OpcoesBusca => ({ maiusculas: maius.checked, celulaInteira: inteira.checked });
    const achar = (): Posicionada[] => (this.#aba ? localizar(this.#aba, termo.value, opcoes(), this.#regiao) : []);
    const ir = (passo: 1 | -1 | 0): void => {
      const lista = achar();
      if (!lista.length) {
        aviso.textContent = termo.value ? "Nada encontrado" : "";
        return;
      }
      const s0 = this.#sel ?? { l: 0, c: -1 };
      const depois = (p: Posicionada): number => p.l - s0.l || p.c - s0.c;
      let i = passo === -1 ? lista.map((p) => depois(p) < 0).lastIndexOf(true) : lista.findIndex((p) => (passo === 0 ? depois(p) >= 0 : depois(p) > 0));
      if (i < 0) i = passo === -1 ? lista.length - 1 : 0;
      const p = lista[i]!;
      this.#sel = { ...p };
      this.#foco = { ...p };
      this.#graficoSel = null;
      this.#aoMudarSelecao();
      aviso.textContent = `${i + 1} de ${lista.length}`;
    };
    const substituirEm = (todas: boolean): void => {
      const aba = this.#aba;
      const p = this.#planilha;
      if (!aba || !p) return;
      const lista = achar();
      const alvo = todas ? lista : lista.filter((x) => x.l === this.#sel?.l && x.c === this.#sel?.c);
      const mudancas = mudancasSubstituir(p, aba, alvo, termo.value, por.value, opcoes(), this.#regiao);
      this.#aplicar("Substituir", mudancas);
      if (todas) aviso.textContent = mudancas.length === 1 ? "1 célula alterada" : `${mudancas.length} células alteradas`;
      else ir(1);
    };
    termo.addEventListener("input", () => ir(0));
    for (const m of [maius, inteira]) m.addEventListener("change", () => ir(0));
    caixa.append(linha(termo, botao("↑", () => ir(-1), "Anterior"), botao("↓", () => ir(1), "Próximo"), botao("✕", () => this.fecharLocalizar(), "Fechar")));
    if (trocar) caixa.append(linha(por, botao("Substituir", () => substituirEm(false)), botao("Todos", () => substituirEm(true), "Substituir tudo")));
    caixa.append(linha(rMaius, rInteira, aviso));
    caixa.addEventListener("keydown", (e) => {
      e.stopPropagation();
      if (e.key === "Escape") this.fecharLocalizar();
      else if (e.key === "Enter" && e.target === termo) {
        e.preventDefault();
        ir(e.shiftKey ? -1 : 1);
      }
    });
    this.#area.append(caixa);
    this.#busca = caixa;
    termo.focus();
  }

  fecharLocalizar(): void {
    if (!this.#busca) return;
    this.#busca.remove();
    this.#busca = null;
    this.#rolagem.focus({ preventScroll: true });
  }

  // ---- filtro

  /** Liga o filtro na seleção (ou no bloco de dados em volta da célula ativa); se já houver, desliga. */
  alternarFiltro(): void {
    if (this.#gravar(["filtro"], () => this.alternarFiltro())) return;
    const aba = this.#aba;
    if (!aba || !this.#editavel) return;
    const antes = aba.filtro;
    const ocultas = new Set(aba.ocultaLinhas);
    let novo = antes;
    if (antes) novo = undefined;
    else {
      let r = this.#intervaloUtil();
      if (!r) return;
      if (r.l1 === r.l2 && r.c1 === r.c2) r = regiaoAtual(aba, { l: r.l1, c: r.c1 });
      if (r.l2 <= r.l1) return;
      novo = { intervalo: r, colunas: new Map() };
    }
    this.#executar({
      rotulo: "Filtro",
      fazer: () => {
        if (antes) mostrarTudo(aba, antes);
        aba.filtro = novo;
      },
      desfazer: () => {
        aba.filtro = antes;
        aba.ocultaLinhas = new Set(ocultas);
      },
    });
  }

  /** Mostra só as linhas cujo texto na coluna está em `marcados` (null = todas). */
  filtrarColuna(c: number, marcados: Iterable<string> | null): void {
    const f = this.#aba?.filtro;
    if (!f) return;
    const colunas = new Map(f.colunas);
    if (marcados === null) colunas.delete(c);
    else colunas.set(c, new Set(marcados));
    const condicoes = new Map(f.condicoes);
    condicoes.delete(c);
    this.#trocarFiltro({ ...f, colunas, condicoes: condicoes.size ? condicoes : undefined });
  }

  /** Filtra a coluna por uma condição ("maior que 10", "contém ana"…). Devolve false se a condição não vale. */
  filtrarPorCondicao(c: number, op: OperadorFiltro, valor: string): boolean {
    const aba = this.#aba;
    const f = aba?.filtro;
    if (!aba || !f) return false;
    const n = interpretar(valor, this.#regiao).valor;
    const xml = xmlCondicao(aba, f, c, op, valor, typeof n === "number" ? n : null);
    if (!xml) return false;
    const colunas = new Map(f.colunas);
    colunas.delete(c);
    this.#trocarFiltro({ ...f, colunas, condicoes: new Map(f.condicoes).set(c, xml) });
    return true;
  }

  #trocarFiltro(novo: Filtro): void {
    const aba = this.#aba;
    const f = aba?.filtro;
    if (!aba || !f) return;
    const ocultas = new Set(aba.ocultaLinhas);
    const fazer = (): void => {
      aba.filtro = novo;
      aplicarFiltro(aba, novo);
    };
    if (this.#editavel) {
      this.#executar({
        rotulo: "Filtrar",
        fazer,
        desfazer: () => {
          aba.filtro = f;
          aba.ocultaLinhas = new Set(ocultas);
        },
      });
    } else {
      // só leitura: filtrar muda o que se vê, não o arquivo
      fazer();
      this.#montarGeometria(aba);
      this.#agendar();
    }
  }

  /** Retângulos (px sem zoom) dos botões ▼ no cabeçalho filtrado. */
  #botoesDoFiltro(aba: Aba): Array<{ c: number; x: number; y: number; lado: number }> {
    const f = aba.filtro;
    if (!f) return [];
    const { x, y } = this.#geo;
    const l = f.intervalo.l1;
    if (l + 1 >= y.length || aba.ocultaLinhas.has(l)) return [];
    const fc = Math.min(aba.congelarColunas, x.length - 1);
    const fr = Math.min(aba.congelarLinhas, y.length - 1);
    const sx = this.#sx;
    const sy = this.#sy;
    const saida: Array<{ c: number; x: number; y: number; lado: number }> = [];
    for (let c = f.intervalo.c1; c <= Math.min(f.intervalo.c2, x.length - 2); c++) {
      const largura = x[c + 1]! - x[c]!;
      const lado = Math.min(16, y[l + 1]! - y[l]! - 2, largura - 2);
      if (lado < 8) continue;
      const px = this.#lc + x[c + 1]! - (c < fc ? 0 : sx) - lado - 1;
      const py = this.#ac + y[l + 1]! - (l < fr ? 0 : sy) - lado - 1;
      if ((c >= fc && px < this.#lc + this.#bordaX(x[fc]!)) || (l >= fr && py < this.#ac + this.#bordaY(y[fr]!))) continue;
      saida.push({ c, x: px, y: py, lado });
    }
    return saida;
  }

  #desenharFiltro(ctx: CanvasRenderingContext2D, aba: Aba): void {
    for (const b of this.#botoesDoFiltro(aba)) {
      const filtrada = aba.filtro!.colunas.has(b.c) || !!aba.filtro!.condicoes?.has(b.c);
      ctx.fillStyle = this.#t.cab;
      ctx.fillRect(b.x, b.y, b.lado, b.lado);
      ctx.strokeStyle = this.#t.cabLinha;
      ctx.lineWidth = 1;
      ctx.strokeRect(b.x + 0.5, b.y + 0.5, b.lado - 1, b.lado - 1);
      ctx.fillStyle = filtrada ? this.#t.selecao : this.#t.cabTexto;
      const cx = b.x + b.lado / 2;
      const cy = b.y + b.lado / 2;
      ctx.beginPath();
      ctx.moveTo(cx - 4, cy - 2);
      ctx.lineTo(cx + 4, cy - 2);
      ctx.lineTo(cx, cy + 3);
      ctx.closePath();
      ctx.fill();
    }
  }

  /** A aba aberta vai da direita para a esquerda? */
  get #rtl(): boolean {
    return this.#aba?.direitaParaEsquerda === true;
  }

  /**
   * Da direita para a esquerda, a área da grade é espelhada por CSS e todas as contas continuam as mesmas: a posição do
   * ponteiro é espelhada aqui, e no canvas só textos, imagens e objetos são desvirados (ver `#prepararEspelho`).
   */
  #clienteX(e: { clientX: number }): number {
    if (!this.#rtl) return e.clientX;
    const r = this.#rolagem.getBoundingClientRect();
    return r.left + r.right - e.clientX;
  }

  /** Falso enquanto se desenha um objeto já desvirado inteiro. */
  #espelhando = false;

  #prepararEspelho(ctx: CanvasRenderingContext2D): void {
    const rtl = this.#rtl;
    if (this.#area.hasAttribute("data-u2-rtl") !== rtl) this.#area.toggleAttribute("data-u2-rtl", rtl);
    this.#espelhando = rtl;
    const c = ctx as { fillText?: unknown; strokeText?: unknown; drawImage?: unknown };
    if (rtl === Object.hasOwn(ctx, "fillText")) return;
    if (!rtl) {
      delete c.fillText;
      delete c.strokeText;
      delete c.drawImage;
      return;
    }
    const P = CanvasRenderingContext2D.prototype;
    const letra = (f: typeof P.fillText) => (t: string, x: number, y: number, max?: number): void => {
      if (!this.#espelhando) return max === undefined ? f.call(ctx, t, x, y) : f.call(ctx, t, x, y, max);
      ctx.save();
      ctx.translate(x, y);
      ctx.scale(-1, 1);
      // o texto continua para o mesmo lado das contas: o que ia para a direita agora vai para a esquerda da tela
      const a = ctx.textAlign;
      ctx.textAlign = a === "right" || a === "end" ? "left" : a === "center" ? "center" : "right";
      if (max === undefined) f.call(ctx, t, 0, 0);
      else f.call(ctx, t, 0, 0, max);
      ctx.restore();
    };
    Object.assign(ctx, {
      fillText: letra(P.fillText), strokeText: letra(P.strokeText),
      drawImage: (img: CanvasImageSource, ...n: number[]): void => {
        const desenhar = P.drawImage as (...a: unknown[]) => void;
        if (!this.#espelhando || n.length < 4) return desenhar.call(ctx, img, ...n);
        const [x, w] = n.length >= 8 ? [n[4]!, n[6]!] : [n[0]!, n[2]!];
        ctx.save();
        ctx.translate(2 * x + w, 0);
        ctx.scale(-1, 1);
        desenhar.call(ctx, img, ...n);
        ctx.restore();
      },
    });
  }

  /** Desenha `f` como ele é, sem espelho, no mesmo retângulo. */
  #desvirado(ctx: CanvasRenderingContext2D, r: { x: number; w: number }, f: () => void): void {
    if (!this.#espelhando) return f();
    ctx.save();
    ctx.translate(2 * r.x + r.w, 0);
    ctx.scale(-1, 1);
    this.#espelhando = false;
    try {
      f();
    } finally {
      this.#espelhando = true;
      ctx.restore();
    }
  }

  /** Exibir → Da direita para a esquerda. */
  alternarDireitaParaEsquerda(): void {
    const aba = this.#aba;
    if (!aba || !this.#editavel) return;
    this.#confirmarEdicao();
    const antes = aba.direitaParaEsquerda;
    const por = (x: boolean | undefined): void => void (x ? (aba.direitaParaEsquerda = true) : delete aba.direitaParaEsquerda);
    this.#executar({ rotulo: "Da direita para a esquerda", afetadas: [], fazer: () => por(!antes), desfazer: () => por(antes) });
  }

  #pontoDe(e: MouseEvent): { px: number; py: number } {
    const r = this.#rolagem.getBoundingClientRect();
    return { px: (this.#clienteX(e) - r.left) / this.#zoom, py: (e.clientY - r.top) / this.#zoom };
  }

  #botaoSob(e: MouseEvent, aba: Aba): number | null {
    const { px, py } = this.#pontoDe(e);
    const f = this.#dedo ? 10 : 0;
    const b = this.#botoesDoFiltro(aba).find((x) => px >= x.x - f && px <= x.x + x.lado + f && py >= x.y - f && py <= x.y + x.lado + f);
    return b ? b.c : null;
  }

  #abrirFiltro(c: number, x: number, y: number): void {
    const aba = this.#aba;
    const f = aba?.filtro;
    if (!aba || !f) return;
    this.#fecharMenu();
    const caixa = document.createElement("div");
    caixa.setAttribute("role", "dialog");
    caixa.setAttribute("aria-label", "Filtro da coluna");
    Object.assign(caixa.style, { position: "fixed", zIndex: "1000", display: "flex", flexDirection: "column", gap: "6px", width: "230px", padding: "10px", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), border: `1px solid ${v("borda")}`, boxShadow: "0 6px 20px rgba(0,0,0,.25)", font: "13px system-ui, sans-serif" });
    const botao = (texto: string, acao: () => void): HTMLButtonElement => {
      const b = document.createElement("button");
      b.type = "button";
      b.textContent = texto;
      Object.assign(b.style, { padding: "5px 10px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", cursor: "pointer", font: "inherit", textAlign: "left" });
      b.addEventListener("click", () => {
        this.#fecharMenu();
        acao();
        this.#rolagem.focus({ preventScroll: true });
      });
      return b;
    };
    if (this.#editavel) {
      const area = { ...f.intervalo, l1: f.intervalo.l1 + 1 };
      caixa.append(botao("Classificar de A a Z", () => this.#aplicar("Classificar", mudancasOrdenar(aba, area, c, true))), botao("Classificar de Z a A", () => this.#aplicar("Classificar", mudancasOrdenar(aba, area, c, false))));
    }
    const valores = valoresDaColuna(aba, f, c);
    const atuais = valoresMarcados(aba, f, c);
    const porCondicao = !!f.condicoes?.has(c);
    const lista = document.createElement("div");
    Object.assign(lista.style, { maxHeight: "200px", overflow: "auto", border: `1px solid ${v("borda")}`, borderRadius: "6px", padding: "4px 6px" });
    const item = (rotulo: string, marcado: boolean): HTMLInputElement => {
      const r = document.createElement("label");
      const i = document.createElement("input");
      i.type = "checkbox";
      i.checked = marcado;
      Object.assign(r.style, { display: "flex", gap: "6px", alignItems: "center", padding: "2px 0", whiteSpace: "nowrap" });
      r.append(i, rotulo);
      lista.append(r);
      return i;
    };
    const todos = item("(Selecionar tudo)", !atuais);
    const caixas = valores.map((t) => [t, item(t === "" ? "(Vazias)" : t, !atuais || atuais.has(t))] as const);
    todos.addEventListener("change", () => caixas.forEach(([, i]) => (i.checked = todos.checked)));
    lista.addEventListener("change", () => (todos.checked = caixas.every(([, i]) => i.checked)));
    const aplicar = botao("Aplicar", () => {
      const marcados = caixas.filter(([, i]) => i.checked).map(([t]) => t);
      // coluna filtrada por condição e nada mudou: a condição do arquivo continua
      if (porCondicao && caixas.every(([t, i]) => i.checked === atuais!.has(t))) return;
      this.filtrarColuna(c, marcados.length === valores.length ? null : marcados);
    });
    // condição: operador + valor
    const cond = document.createElement("div");
    Object.assign(cond.style, { display: "grid", gridTemplateColumns: "1fr 1fr", gap: "4px" });
    const campo = { padding: "3px 6px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", minWidth: "0" };
    const op = document.createElement("select");
    op.setAttribute("aria-label", "Condição");
    Object.assign(op.style, campo);
    const ops: Array<[OperadorFiltro, string]> = [["igual", "É igual a"], ["diferente", "É diferente de"], ["maior", "Maior que"], ["maiorIgual", "Maior ou igual a"], ["menor", "Menor que"], ["menorIgual", "Menor ou igual a"], ["comeca", "Começa com"], ["termina", "Termina com"], ["contem", "Contém"], ["naoContem", "Não contém"], ["acimaMedia", "Acima da média"], ["abaixoMedia", "Abaixo da média"]];
    for (const [val, t] of ops) {
      const o = new Option(t, val);
      Object.assign(o.style, { background: v("faixaBg"), color: v("botaoTexto") });
      op.append(o);
    }
    op.value = "maior";
    const val = document.createElement("input");
    val.setAttribute("aria-label", "Valor da condição");
    Object.assign(val.style, campo);
    op.addEventListener("change", () => (val.disabled = op.value === "acimaMedia" || op.value === "abaixoMedia"));
    const porCond = botao("Filtrar por condição", () => this.filtrarPorCondicao(c, op.value as OperadorFiltro, val.value));
    val.addEventListener("keydown", (e) => {
      if (e.key === "Enter") porCond.click();
    });
    cond.append(op, val);
    caixa.append(lista, aplicar, cond, porCond, botao("Limpar filtro desta coluna", () => this.filtrarColuna(c, null)));
    this.#raiz.append(caixa);
    this.#posicionarFlutuante(caixa, x, y);
    this.#fecharAoClicarFora(caixa);
    aplicar.focus();
  }

  // ---- notas (comentários) e links

  #linkEm(l: number, c: number): Link | null {
    return this.#aba?.links?.get(chave(l, c)) ?? null;
  }

  /** Mostra a nota (ou o endereço do link) da célula sob o mouse. Devolve true se há link ali. */
  #mostrarNotaSob(e: PointerEvent): boolean {
    const aba = this.#aba;
    const alvo = aba && (aba.comentarios?.size || aba.links?.size) ? this.#alvo(e) : null;
    const k = alvo?.zona === "celula" ? chave(alvo.l, alvo.c) : null;
    if (k === this.#notaAberta) return !!(k && aba?.links?.has(k));
    this.#notaAberta = k;
    this.#balao?.remove();
    this.#balao = null;
    if (!aba || !alvo || !k) return false;
    const nota = aba.comentarios?.get(k);
    const link = aba.links?.get(k);
    if (!nota && !link) return false;
    const b = document.createElement("div");
    b.setAttribute("role", "tooltip");
    Object.assign(b.style, { position: "fixed", zIndex: "950", maxWidth: "280px", padding: "6px 9px", borderRadius: "4px", background: nota ? "#FFFFE1" : v("faixaBg"), color: nota ? "#222" : v("botaoTexto"), border: `1px solid ${nota ? "#A0A0A0" : v("borda")}`, boxShadow: "0 3px 10px rgba(0,0,0,.2)", font: "12px system-ui, sans-serif", pointerEvents: "none", whiteSpace: "pre-wrap", overflowWrap: "anywhere" });
    if (nota) {
      // conversa: cada mensagem com o autor e a data; nota: autor e texto
      const quando = (d?: string): string => (d ? ` · ${new Date(d.endsWith("Z") ? d : `${d}Z`).toLocaleDateString(this.#regiao.decimal === "," ? "pt-BR" : "en-US")}` : "");
      const msgs = nota.conversa ? [{ autor: nota.autor, texto: nota.texto, data: nota.data }, ...(nota.respostas ?? [])] : [{ autor: nota.autor, texto: nota.texto, data: undefined }];
      msgs.forEach((m, i) => {
        const bloco = document.createElement("div");
        if (i) Object.assign(bloco.style, { marginTop: "6px", paddingTop: "6px", borderTop: "1px solid #ddd" });
        if (m.autor || m.data) {
          const a = document.createElement("strong");
          a.textContent = `${m.autor || "Anônimo"}${nota.conversa ? quando(m.data) : ""}:`;
          a.style.display = "block";
          bloco.append(a);
        }
        bloco.append(m.texto);
        b.append(bloco);
      });
      if (nota.resolvido) b.append(Object.assign(document.createElement("div"), { textContent: "✓ Resolvido" }));
    }
    if (link) {
      const t = document.createElement("div");
      if (nota) t.style.marginTop = "6px";
      t.textContent = `${link.dica ?? link.url ?? link.local ?? ""}\n${this.#editavel ? "Ctrl + clique para abrir" : "Clique para abrir"}`;
      b.append(t);
    }
    this.#raiz.append(b);
    this.#balao = b;
    this.#posicionarFlutuante(b, e.clientX + 14, e.clientY + 16);
    return !!link;
  }

  /** Abre um link: endereço externo numa aba nova (só http, https, mailto e tel) ou a célula de destino. */
  abrirLink(link: Link): void {
    if (link.url) {
      const url = urlSegura(link.url);
      if (!url) {
        void this.#escolher("Link bloqueado", `Este link não foi aberto porque não é um endereço da internet ou de e-mail:\n${link.url}`, ["OK"]);
        return;
      }
      if (this.#opcoes.aoAbrirLink) this.#opcoes.aoAbrirLink(url);
      else window.open(url, "_blank", "noopener,noreferrer");
      return;
    }
    if (!link.local) return;
    const p = this.#planilha;
    const { aba, ref } = destinoLocal(link.local);
    const i = aba === null ? this.#abaAtual : (p?.abas.findIndex((a) => a.nome.toLowerCase() === aba.toLowerCase()) ?? -1);
    if (i < 0) return;
    if (i !== this.#abaAtual) this.#trocarAba(i);
    this.#irParaEndereco(ref);
  }

  /** Um estilo de cada nome próprio (os prontos ficam de fora), na ordem em que aparecem. */
  #estilosProprios(): Estilo[] {
    const vistos = new Map<string, Estilo>();
    for (const e of this.#planilha?.estilos ?? []) if (e.nomeEstilo && !ajusteDoEstiloPronto(e.nomeEstilo) && !vistos.has(e.nomeEstilo)) vistos.set(e.nomeEstilo, e);
    return [...vistos.values()];
  }

  /** Início → Estilos → Novo estilo de célula: o formato da célula ativa ganha um nome (e a seleção passa a usá-lo). */
  async novoEstilo(): Promise<void> {
    if (!this.#editavel || !this.#planilha) return;
    const nome = (await this.#perguntar("Nome do estilo (usa o formato da célula ativa):", ""))?.trim();
    if (!nome) return;
    if (ajusteDoEstiloPronto(nome)) {
      void this.#escolher("Novo estilo de célula", `"${nome}" é um estilo pronto. Escolha outro nome.`, ["OK"]);
      return;
    }
    const base = this.#estiloAtivo();
    if (!base) return;
    const { bloqueada: _b, formulaOculta: _f, ...ajuste } = base;
    this.#formatar({ ...ajuste, nomeEstilo: nome, idEstilo: undefined });
  }

  /** Comentário em conversa: começa uma na célula ativa ou responde à que já existe. */
  async comentar(): Promise<void> {
    const aba = this.#aba;
    const a = this.#sel;
    if (!aba || !a || !this.#editavel) return;
    const k = chave(a.l, a.c);
    const atual = aba.comentarios?.get(k);
    const autor = this.#opcoes.autor ?? "";
    const agora = new Date().toISOString();
    if (atual && !atual.conversa) {
      void this.#escolher("Comentário", "Esta célula já tem uma nota. Edite a nota (Shift+F2) ou apague-a para começar uma conversa.", ["OK"]);
      return;
    }
    const texto = await this.#perguntar(atual ? "Responder:" : "Comentário (começa uma conversa):", "", true);
    if (texto === null || !texto.trim()) return;
    const novo: Comentario = atual
      ? { ...atual, respostas: [...(atual.respostas ?? []), { autor, texto: texto.trim(), data: agora }] }
      : { autor, texto: texto.trim(), conversa: true, data: agora, respostas: [] };
    this.#trocarPorCelula("comentarios", k, novo, atual ? "Responder comentário" : "Novo comentário");
  }

  /** Cria, troca ou apaga (texto vazio) a nota da célula ativa. */
  async editarComentario(): Promise<void> {
    const aba = this.#aba;
    const a = this.#sel;
    if (!aba || !a || !this.#editavel) return;
    const k = chave(a.l, a.c);
    const atual = aba.comentarios?.get(k);
    const texto = await this.#perguntar(atual ? "Nota da célula (apague o texto para excluir):" : "Nota da célula:", atual?.texto ?? "", true);
    if (texto === null || texto === (atual?.texto ?? "")) return;
    // numa conversa, editar troca só o texto da 1ª mensagem (as respostas ficam)
    const novo: Comentario | null = texto.trim() ? { ...(atual ?? {}), autor: atual?.autor ?? this.#opcoes.autor ?? "", texto } : null;
    this.#trocarPorCelula("comentarios", k, novo, novo ? (atual ? "Editar nota" : "Nova nota") : "Excluir nota");
  }

  /** Cria, troca ou apaga (texto vazio) o link da célula ativa. Aceita endereço da internet, e-mail ou Aba!A1. */
  async editarLink(): Promise<void> {
    const aba = this.#aba;
    const p = this.#planilha;
    const a = this.#sel;
    if (!aba || !p || !a || !this.#editavel) return;
    const k = chave(a.l, a.c);
    const atual = aba.links?.get(k);
    let texto = await this.#perguntar("Endereço do link (site, e-mail ou Aba!A1):", atual?.url ?? atual?.local ?? "");
    while (texto !== null && texto.trim()) {
      const t = texto.trim();
      const local = /^(?:'[^']+'|[^!]+)!\$?[A-Za-z]{1,3}\$?\d+$/.test(t) && !/^[a-z]+:\/\//i.test(t);
      const url = local ? null : urlSegura(t);
      if (local || url) {
        const link: Link = local ? { local: t } : { url: url! };
        // como o Excel: a célula vazia recebe o endereço, e o texto fica azul e sublinhado (se não tiver cor própria)
        const cel = aba.celulas.get(k);
        let depois = cel?.texto ? cel : mudancaTexto(p, aba, a.l, a.c, t, this.#regiao).depois;
        const est = p.estilos[depois?.estilo ?? 0];
        if (depois && est?.corAutomatica) depois = { ...depois, estilo: estiloDerivado(p, depois.estilo, { cor: "#0563C1", sublinhado: true }) };
        const mudancas: Mudanca[] = depois !== cel ? [{ aba, chave: k, antes: cel, depois }] : [];
        this.#trocarPorCelula("links", k, link, atual ? "Editar link" : "Inserir link", mudancas.length ? comandoCelulas("", mudancas) : null);
        return;
      }
      texto = await this.#perguntar("Esse endereço não pode ser usado. Escreva um site (https://…), um e-mail ou Aba!A1:", t);
    }
    if (texto !== null && atual) this.#trocarPorCelula("links", k, null, "Remover link");
  }

  #trocarPorCelula<K extends "comentarios" | "links">(campo: K, k: string, valor: (K extends "comentarios" ? Comentario : Link) | null, rotulo: string, celulas?: Comando | null): void {
    const aba = this.#aba;
    if (!aba) return;
    const antes = aba[campo] as Map<string, unknown> | undefined;
    const depois = new Map(antes ?? []);
    if (valor) depois.set(k, valor);
    else depois.delete(k);
    const fixar = (m: Map<string, unknown> | undefined): void => {
      (aba as unknown as Record<string, unknown>)[campo] = m && m.size ? m : undefined;
      this.#notaAberta = null;
      this.#balao?.remove();
      this.#balao = null;
      this.#agendar();
    };
    this.#executar({
      rotulo,
      fazer: () => {
        celulas?.fazer();
        fixar(depois);
      },
      desfazer: () => {
        celulas?.desfazer();
        fixar(antes);
      },
    });
  }

  // ---- tabelas ("Formatar como tabela")

  #estadoTabela(): EstadoTabela | null {
    const a = this.#sel;
    const t = a ? tabelaEm(this.#aba ?? undefined, a.l, a.c) : null;
    return t ? { nome: t.nome, totais: t.totais, zebradas: t.linhasZebradas, primeira: t.primeiraColuna, ultima: t.ultimaColuna } : null;
  }

  /** Cria a tabela na seleção (ou na região de dados em volta da célula), troca o estilo ou liga/desliga opções. */
  tabela(acao: AcaoTabela): void {
    const aba = this.#aba;
    const p = this.#planilha;
    const a = this.#sel;
    if (!aba || !p || !a || !this.#editavel) return;
    const atual = tabelaEm(aba, a.l, a.c);
    if (!atual) {
      if (acao === "remover" || acao === "totais" || acao === "zebradas" || acao === "primeira" || acao === "ultima") return;
      let r = this.#intervaloUtil();
      if (!r) return;
      if (r.l1 === r.l2 && r.c1 === r.c2) r = regiaoAtual(aba, { l: r.l1, c: r.c1 });
      if (aba.tabelas?.some((t) => !(t.intervalo.l2 < r!.l1 || t.intervalo.l1 > r!.l2 || t.intervalo.c2 < r!.c1 || t.intervalo.c1 > r!.c2))) {
        void this.#escolher("Formatar como tabela", "A seleção encosta em outra tabela. Escolha células fora dela.", ["OK"]);
        return;
      }
      if (aba.mesclagens.some((m) => !(m.l2 < r!.l1 || m.l1 > r!.l2 || m.c2 < r!.c1 || m.c1 > r!.c2))) {
        void this.#escolher("Formatar como tabela", "Tabelas não podem ter células mescladas. Desfaça a mesclagem e tente de novo.", ["OK"]);
        return;
      }
      if (r.l2 === r.l1) r = { ...r, l2: r.l1 + 1 }; // só o cabeçalho: ganha uma linha de dados
      const nova: Tabela = { nome: nomeDeTabelaLivre(p), intervalo: r, estilo: typeof acao === "object" ? acao.estilo : "TableStyleMedium2", cabecalho: true, totais: false, linhasZebradas: true, colunasZebradas: false, primeiraColuna: false, ultimaColuna: false };
      // cabeçalho vazio ganha "Coluna1", "Coluna2"... como no Excel
      const mudancas: Mudanca[] = [];
      for (let c = r.c1; c <= r.c2; c++) if (!aba.celulas.get(chave(r.l1, c))?.texto) mudancas.push(mudancaTexto(p, aba, r.l1, c, `Coluna${c - r.c1 + 1}`, this.#regiao));
      const filtroAntes = aba.filtro;
      const ocultas = new Set(aba.ocultaLinhas);
      const tabelasAntes = aba.tabelas;
      const celulas = mudancas.length ? comandoCelulas("", mudancas) : null;
      this.#executar({
        rotulo: "Formatar como tabela",
        fazer: () => {
          celulas?.fazer();
          aba.tabelas = [...(tabelasAntes ?? []), nova];
          if (!aba.filtro) aba.filtro = { intervalo: { ...r! }, colunas: new Map(), tabela: nova.nome };
          this.#montarGeometria(aba);
        },
        desfazer: () => {
          celulas?.desfazer();
          aba.tabelas = tabelasAntes;
          aba.filtro = filtroAntes;
          aba.ocultaLinhas = new Set(ocultas);
          this.#montarGeometria(aba);
        },
      });
      return;
    }
    if (acao === "remover") {
      // converter em intervalo: as células ficam, mas com as cores gravadas nelas (como o Excel faz)
      const tabelasAntes = aba.tabelas;
      const filtroAntes = aba.filtro;
      const ocultas = new Set(aba.ocultaLinhas);
      const mudancas = this.#mudancasParaFixarEstilo(atual);
      const celulas = mudancas.length ? comandoCelulas("", mudancas) : null;
      this.#executar({
        rotulo: "Converter em intervalo",
        fazer: () => {
          celulas?.fazer();
          aba.tabelas = (tabelasAntes ?? []).filter((t) => t !== atual);
          if (!aba.tabelas.length) aba.tabelas = undefined;
          if (aba.filtro?.tabela === atual.nome) {
            mostrarTudo(aba, aba.filtro);
            aba.filtro = undefined;
          }
          this.#montarGeometria(aba);
        },
        desfazer: () => {
          celulas?.desfazer();
          aba.tabelas = tabelasAntes;
          aba.filtro = filtroAntes;
          aba.ocultaLinhas = new Set(ocultas);
          this.#montarGeometria(aba);
        },
      });
      return;
    }
    if (acao === "totais") {
      this.#alternarTotais(atual);
      return;
    }
    const nova: Tabela = { ...atual };
    if (typeof acao === "object") nova.estilo = acao.estilo;
    else if (acao === "zebradas") nova.linhasZebradas = !atual.linhasZebradas;
    else if (acao === "primeira") nova.primeiraColuna = !atual.primeiraColuna;
    else if (acao === "ultima") nova.ultimaColuna = !atual.ultimaColuna;
    else return;
    this.#trocarTabela(atual, nova, typeof acao === "object" ? "Estilo da tabela" : "Opções da tabela");
  }

  #trocarTabela(antes: Tabela, depois: Tabela, rotulo: string, celulas?: Comando | null): void {
    const aba = this.#aba;
    if (!aba) return;
    const lista = aba.tabelas ?? [];
    this.#executar({
      rotulo,
      fazer: () => {
        celulas?.fazer();
        aba.tabelas = lista.map((t) => (t === antes ? depois : t));
        this.#montarGeometria(aba);
      },
      desfazer: () => {
        celulas?.desfazer();
        aba.tabelas = lista;
        this.#montarGeometria(aba);
      },
    });
  }

  /** Liga a linha de totais (uma linha a mais, com "Total" e a soma da última coluna) ou desliga (apaga essa linha). */
  #alternarTotais(t: Tabela): void {
    const aba = this.#aba;
    const p = this.#planilha;
    if (!aba || !p) return;
    const i = t.intervalo;
    if (t.totais) {
      const mudancas: Mudanca[] = [];
      for (let c = i.c1; c <= i.c2; c++) if (aba.celulas.has(chave(i.l2, c))) mudancas.push(mudancaRemover(aba, i.l2, c));
      this.#trocarTabela(t, { ...t, totais: false, intervalo: { ...i, l2: i.l2 - 1 }, totaisColunas: undefined }, "Tirar linha de totais", mudancas.length ? comandoCelulas("", mudancas) : null);
      return;
    }
    const l = i.l2 + 1;
    for (let c = i.c1; c <= i.c2; c++) {
      if (aba.celulas.get(chave(l, c))?.texto) {
        void this.#escolher("Linha de totais", "A linha logo abaixo da tabela tem dados. Libere essa linha e tente de novo.", ["OK"]);
        return;
      }
    }
    const ini = t.cabecalho ? i.l1 + 1 : i.l1;
    const col = indiceParaColuna(i.c2);
    const mudancas = [mudancaTexto(p, aba, l, i.c1, "Total", this.#regiao)];
    if (i.c2 > i.c1) mudancas.push(mudancaTexto(p, aba, l, i.c2, `=SUBTOTAL(109;${col}${ini + 1}:${col}${i.l2 + 1})`, this.#regiao));
    const totaisColunas = Array.from({ length: i.c2 - i.c1 + 1 }, (_, k) => (k === 0 ? { rotulo: "Total" } : {}));
    this.#trocarTabela(t, { ...t, totais: true, intervalo: { ...i, l2: l }, totaisColunas }, "Linha de totais", comandoCelulas("", mudancas));
  }

  /** Grava nas células as cores que vinham da tabela, para não sumirem ao converter em intervalo. */
  #mudancasParaFixarEstilo(t: Tabela): Mudanca[] {
    const aba = this.#aba;
    const p = this.#planilha;
    if (!aba || !p) return [];
    const mudancas: Mudanca[] = [];
    const i = t.intervalo;
    for (let l = i.l1; l <= i.l2; l++) {
      for (let c = i.c1; c <= i.c2; c++) {
        const e = efeitoDaTabela(t, l, c, p.tema);
        if (!e) continue;
        const cel = aba.celulas.get(chave(l, c));
        const est = p.estilos[cel?.estilo ?? 0]!;
        const ajuste: AjusteEstilo = {};
        if (e.fundo && !est.fundo) ajuste.fundo = e.fundo;
        if (e.cor && est.corAutomatica) ajuste.cor = e.cor;
        if (e.negrito && !est.negrito) ajuste.negrito = true;
        if (e.bordas) {
          const b = { ...est.bordas };
          for (const lado of ["esq", "dir", "cima", "baixo"] as const) if (!b[lado] && e.bordas[lado]) b[lado] = e.bordas[lado];
          ajuste.bordas = b;
        }
        if (Object.keys(ajuste).length) mudancas.push(mudancaEstilo(p, aba, l, c, ajuste));
      }
    }
    return mudancas;
  }

  // ---- validação de dados

  /** Regra de lista da célula ativa (com seta visível), ou null. */
  #regraDaLista(): Validacao | null {
    const a = this.#sel;
    const v = a ? validacaoDaCelula(this.#aba ?? undefined, a.l, a.c) : null;
    return v && v.tipo === "list" && v.mostrarSeta && this.#editavel ? v : null;
  }

  /** Botão ▼ ao lado da célula ativa (px sem zoom), como no Excel. */
  #setaLista(): { x: number; y: number; lado: number } | null {
    const aba = this.#aba;
    const a = this.#sel;
    if (!aba || !a || this.#editando || !this.#regraDaLista()) return null;
    const m = expandirMesclagens(aba, { l1: a.l, c1: a.c, l2: a.l, c2: a.c });
    const { x, y } = this.#geo;
    if (m.c2 + 1 >= x.length || m.l2 + 1 >= y.length) return null;
    const fc = Math.min(aba.congelarColunas, x.length - 1);
    const fr = Math.min(aba.congelarLinhas, y.length - 1);
    const lado = Math.max(12, Math.min(18, y[m.l2 + 1]! - y[m.l1]!));
    const px = this.#lc + x[m.c2 + 1]! - (m.c2 < fc ? 0 : this.#sx) + 2;
    const py = this.#ac + y[m.l2 + 1]! - (m.l2 < fr ? 0 : this.#sy) - lado;
    return { x: px, y: py, lado };
  }

  #desenharSetaLista(ctx: CanvasRenderingContext2D): void {
    const b = this.#setaLista();
    if (!b) return;
    ctx.fillStyle = this.#t.cab;
    ctx.fillRect(b.x, b.y, b.lado, b.lado);
    ctx.strokeStyle = this.#t.cabLinha;
    ctx.lineWidth = 1;
    ctx.strokeRect(b.x + 0.5, b.y + 0.5, b.lado - 1, b.lado - 1);
    ctx.fillStyle = this.#t.cabTexto;
    const cx = b.x + b.lado / 2;
    const cy = b.y + b.lado / 2;
    ctx.beginPath();
    ctx.moveTo(cx - 4, cy - 2);
    ctx.lineTo(cx + 4, cy - 2);
    ctx.lineTo(cx, cy + 3);
    ctx.closePath();
    ctx.fill();
  }

  #sobSetaLista(e: MouseEvent): boolean {
    const b = this.#setaLista();
    if (!b) return false;
    const { px, py } = this.#pontoDe(e);
    const f = this.#dedo ? 10 : 0;
    return px >= b.x - f && px <= b.x + b.lado + f && py >= b.y - f && py <= b.y + b.lado + f;
  }

  /** Abre a lista suspensa da célula ativa (clique na ▼ ou Alt+↓). */
  abrirLista(): void {
    const aba = this.#aba;
    const p = this.#planilha;
    const a = this.#sel;
    const regra = this.#regraDaLista();
    if (!aba || !p || !a || !regra) return;
    const opcoes = opcoesDaLista(p, this.#abaAtual, regra, a.l, a.c, this.#regiao);
    this.#fecharMenu();
    const caixa = document.createElement("div");
    caixa.setAttribute("role", "listbox");
    caixa.setAttribute("aria-label", "Opções da célula");
    Object.assign(caixa.style, { position: "fixed", zIndex: "1000", minWidth: "140px", maxHeight: "220px", overflow: "auto", padding: "4px", borderRadius: "8px", background: v("faixaBg"), color: v("botaoTexto"), border: `1px solid ${v("borda")}`, boxShadow: "0 6px 20px rgba(0,0,0,.25)", font: "13px system-ui, sans-serif" });
    const atual = aba.celulas.get(chave(a.l, a.c))?.texto ?? "";
    const itens = opcoes.map((t) => {
      const o = document.createElement("div");
      o.setAttribute("role", "option");
      o.tabIndex = -1;
      o.textContent = t;
      o.setAttribute("aria-selected", String(t === atual));
      Object.assign(o.style, { padding: "4px 8px", borderRadius: "4px", cursor: "pointer", whiteSpace: "nowrap" });
      o.addEventListener("click", () => escolher(t));
      o.addEventListener("pointerenter", () => o.focus());
      o.addEventListener("focus", () => (o.style.background = v("hover")));
      o.addEventListener("blur", () => (o.style.background = "transparent"));
      caixa.append(o);
      return o;
    });
    if (!itens.length) {
      const vazio = document.createElement("div");
      vazio.textContent = "(lista vazia)";
      Object.assign(vazio.style, { padding: "4px 8px", opacity: ".7" });
      caixa.append(vazio);
    }
    const escolher = (t: string): void => {
      this.#fecharMenu();
      this.#rolagem.focus({ preventScroll: true });
      this.#aplicar("Escolher da lista", [mudancaTexto(p, aba, a.l, a.c, t, this.#regiao)]);
    };
    caixa.addEventListener("keydown", (e) => {
      const i = itens.indexOf(document.activeElement as HTMLDivElement);
      if (e.key === "ArrowDown" || e.key === "ArrowUp") {
        e.preventDefault();
        itens[Math.max(0, Math.min(itens.length - 1, i + (e.key === "ArrowDown" ? 1 : -1)))]?.focus();
      } else if (e.key === "Enter" && i >= 0) {
        e.preventDefault();
        escolher(opcoes[i]!);
      } else if (e.key === "Escape") this.#rolagem.focus({ preventScroll: true });
    });
    this.#raiz.append(caixa);
    const r = this.#rolagem.getBoundingClientRect();
    const b = this.#setaLista();
    const m = expandirMesclagens(aba, { l1: a.l, c1: a.c, l2: a.l, c2: a.c });
    const { x } = this.#geo;
    const fc = Math.min(aba.congelarColunas, x.length - 1);
    const esquerda = this.#lc + x[m.c1]! - (m.c1 < fc ? 0 : this.#sx);
    this.#posicionarFlutuante(caixa, this.#rtl ? r.right - esquerda * this.#zoom - caixa.offsetWidth : r.left + esquerda * this.#zoom, r.top + ((b?.y ?? 0) + (b?.lado ?? 0)) * this.#zoom + 2);
    this.#fecharAoClicarFora(caixa);
    (itens.find((o) => o.getAttribute("aria-selected") === "true") ?? itens[0])?.focus();
  }

  /** A regra de validação que recusa a mudança, ou null se pode gravar. */
  #regraQueBarra(l: number, c: number, m: Mudanca): Validacao | null {
    const p = this.#planilha;
    const regra = validacaoDaCelula(this.#aba ?? undefined, l, c);
    if (!p || !regra || !regra.mostrarErro || m.depois?.formula !== undefined) return null;
    return valorValido(p, this.#abaAtual, regra, l, c, m.depois?.valor ?? null, this.#regiao) ? null : regra;
  }

  /** Valor fora da regra: "Parar" recusa (tentar de novo / cancelar); "Aviso" e "Informação" deixam gravar. */
  async #avisarInvalido(regra: Validacao, l: number, c: number, m: Mudanca, texto: string): Promise<void> {
    const msg = mensagemDeErro(regra);
    const titulo = regra.tituloErro || "Valor não permitido";
    const estilo = regra.estiloErro ?? "stop";
    const botoes = estilo === "stop" ? ["Tentar de novo", "Cancelar"] : estilo === "warning" ? ["Gravar assim mesmo", "Corrigir", "Cancelar"] : ["OK", "Cancelar"];
    const r = await this.#escolher(titulo, estilo === "warning" ? `${msg} Deseja continuar?` : msg, botoes);
    if (r === "Gravar assim mesmo" || r === "OK") {
      if (!this.#gravar([linhaEscrever(texto)], () => this.#aplicar("Editar célula", [m]))) this.#aplicar("Editar célula", [m]);
      return;
    }
    if (r === "Tentar de novo" || r === "Corrigir") {
      this.#sel = { l, c };
      this.#foco = { l, c };
      this.#aoMudarSelecao();
      this.editarCelula(texto);
    }
  }

  /** Caixa com botões (sem o `confirm` do navegador). Devolve o texto do botão, ou null (Esc). */
  #escolher(titulo: string, mensagem: string, botoes: string[]): Promise<string | null> {
    return new Promise((responder) => {
      const fundo = document.createElement("div");
      Object.assign(fundo.style, { position: "fixed", inset: "0", zIndex: "1000", display: "flex", alignItems: "center", justifyContent: "center", background: "rgba(0,0,0,.35)" });
      const caixa = document.createElement("div");
      caixa.setAttribute("role", "alertdialog");
      caixa.setAttribute("aria-label", tr(titulo));
      Object.assign(caixa.style, { display: "flex", flexDirection: "column", gap: "12px", width: "340px", maxWidth: "90%", padding: "16px", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), border: `1px solid ${v("borda")}`, font: "13px system-ui, sans-serif" });
      const t = document.createElement("strong");
      t.textContent = tr(titulo);
      const corpo = document.createElement("div");
      corpo.textContent = tr(mensagem);
      corpo.style.whiteSpace = "pre-wrap";
      const linha = document.createElement("div");
      Object.assign(linha.style, { display: "flex", justifyContent: "flex-end", gap: "8px", flexWrap: "wrap" });
      const fechar = (x: string | null): void => {
        fundo.remove();
        this.#rolagem.focus({ preventScroll: true });
        responder(x);
      };
      const els = botoes.map((rotulo) => {
        const b = document.createElement("button");
        b.type = "button";
        b.textContent = tr(rotulo);
        Object.assign(b.style, { padding: "5px 14px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", cursor: "pointer" });
        b.addEventListener("click", () => fechar(rotulo));
        return b;
      });
      linha.append(...els);
      caixa.append(t, corpo, linha);
      fundo.append(caixa);
      fundo.addEventListener("keydown", (e) => {
        e.stopPropagation();
        if (e.key === "Escape") fechar(null);
      });
      this.#raiz.append(fundo);
      els[0]?.focus();
    });
  }

  /** Abre o editor da célula ativa já com um texto (usado ao "tentar de novo"). */
  editarCelula(texto: string): void {
    const a = this.#sel;
    if (!a || !this.#editavel) return;
    this.#iniciarEdicao(texto);
  }

  #mostrarMensagemDeEntrada(): void {
    this.#dica?.remove();
    this.#dica = null;
    const aba = this.#aba;
    const a = this.#sel;
    const regra = a ? validacaoDaCelula(aba ?? undefined, a.l, a.c) : null;
    if (!aba || !a || !regra?.mostrarEntrada || !(regra.tituloEntrada || regra.mensagemEntrada)) return;
    const dica = document.createElement("div");
    dica.setAttribute("role", "tooltip");
    Object.assign(dica.style, { position: "fixed", zIndex: "900", maxWidth: "260px", padding: "6px 9px", borderRadius: "6px", background: v("faixaBg"), color: v("botaoTexto"), border: `1px solid ${v("borda")}`, boxShadow: "0 3px 10px rgba(0,0,0,.2)", font: "12px system-ui, sans-serif", pointerEvents: "none", whiteSpace: "pre-wrap" });
    if (regra.tituloEntrada) {
      const t = document.createElement("strong");
      t.textContent = regra.tituloEntrada;
      t.style.display = "block";
      dica.append(t);
    }
    if (regra.mensagemEntrada) dica.append(regra.mensagemEntrada);
    const { x, y } = this.#geo;
    const m = expandirMesclagens(aba, { l1: a.l, c1: a.c, l2: a.l, c2: a.c });
    if (m.c2 + 1 >= x.length || m.l2 + 1 >= y.length) return;
    const fc = Math.min(aba.congelarColunas, x.length - 1);
    const fr = Math.min(aba.congelarLinhas, y.length - 1);
    const r = this.#rolagem.getBoundingClientRect();
    const px = this.#lc + x[m.c1]! - (m.c1 < fc ? 0 : this.#sx);
    const py = this.#ac + y[m.l2 + 1]! - (m.l2 < fr ? 0 : this.#sy);
    this.#raiz.append(dica);
    this.#dica = dica;
    dica.style.left = `${this.#rtl ? r.right - px * this.#zoom - 12 - dica.offsetWidth : r.left + px * this.#zoom + 12}px`;
    dica.style.top = `${r.top + py * this.#zoom + 6}px`;
  }

  /** Cria ou troca a validação das células selecionadas (caixa própria, sem `prompt`). */
  async editarValidacao(): Promise<void> {
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    if (!aba || !r || !this.#editavel) return;
    const atual = validacaoDaCelula(aba, r.l1, r.c1);
    const nova = await this.#dialogoValidacao(r, atual);
    if (nova === undefined) return;
    this.#trocarValidacoes("Validação de dados", nova ? [...this.#semValidacaoEm(aba, r), nova] : this.#semValidacaoEm(aba, r));
  }

  /** Tira a validação das células selecionadas. */
  limparValidacao(): void {
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    if (!aba || !r || !aba.validacoes?.length) return;
    this.#trocarValidacoes("Remover validação", this.#semValidacaoEm(aba, r));
  }

  /** Validações da aba sem a parte que cai no intervalo (um intervalo cortado vira pedaços). */
  #semValidacaoEm(aba: Aba, r: Intervalo): Validacao[] {
    const cortar = (i: Intervalo): Intervalo[] => {
      if (i.l2 < r.l1 || i.l1 > r.l2 || i.c2 < r.c1 || i.c1 > r.c2) return [i];
      const pedacos: Intervalo[] = [];
      if (i.l1 < r.l1) pedacos.push({ ...i, l2: r.l1 - 1 });
      if (i.l2 > r.l2) pedacos.push({ ...i, l1: r.l2 + 1 });
      const l1 = Math.max(i.l1, r.l1);
      const l2 = Math.min(i.l2, r.l2);
      if (i.c1 < r.c1) pedacos.push({ l1, l2, c1: i.c1, c2: r.c1 - 1 });
      if (i.c2 > r.c2) pedacos.push({ l1, l2, c1: r.c2 + 1, c2: i.c2 });
      return pedacos;
    };
    return (aba.validacoes ?? []).flatMap((x) => {
      const intervalos = x.intervalos.flatMap(cortar);
      return intervalos.length ? [{ ...x, intervalos }] : [];
    });
  }

  #trocarValidacoes(rotulo: string, novas: Validacao[]): void {
    const aba = this.#aba;
    if (!aba) return;
    const antes = aba.validacoes;
    const depois = novas.length ? novas : undefined;
    this.#executar({
      rotulo,
      fazer: () => {
        aba.validacoes = depois;
        this.#mostrarMensagemDeEntrada();
        this.#agendar();
      },
      desfazer: () => {
        aba.validacoes = antes;
        this.#mostrarMensagemDeEntrada();
        this.#agendar();
      },
    });
  }

  /** Formulário da validação. undefined = cancelou; null = "Qualquer valor" (remove). */
  #dialogoValidacao(r: Intervalo, atual: Validacao | null): Promise<Validacao | null | undefined> {
    return new Promise((responder) => {
      const fundo = document.createElement("div");
      Object.assign(fundo.style, { position: "fixed", inset: "0", zIndex: "1000", display: "flex", alignItems: "center", justifyContent: "center", background: "rgba(0,0,0,.35)" });
      const caixa = document.createElement("form");
      caixa.setAttribute("role", "dialog");
      caixa.setAttribute("aria-label", "Validação de dados");
      Object.assign(caixa.style, { display: "flex", flexDirection: "column", gap: "10px", width: "360px", maxWidth: "92%", padding: "16px", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), border: `1px solid ${v("borda")}`, font: "13px system-ui, sans-serif" });
      const estiloCampo = { padding: "5px 8px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit" };
      const campo = <T extends HTMLElement>(rotulo: string, el: T): { linha: HTMLLabelElement; el: T } => {
        const l = document.createElement("label");
        Object.assign(l.style, { display: "flex", flexDirection: "column", gap: "4px" });
        Object.assign(el.style, estiloCampo);
        l.append(rotulo, el);
        return { linha: l, el };
      };
      const select = (opcoes: Array<[string, string]>, valor: string): HTMLSelectElement => {
        const s = document.createElement("select");
        for (const [v1, t] of opcoes) s.append(new Option(t, v1));
        s.value = valor;
        for (const o of Array.from(s.options)) Object.assign(o.style, { background: v("faixaBg"), color: v("botaoTexto") });
        return s;
      };
      const input = (valor = ""): HTMLInputElement => {
        const i = document.createElement("input");
        i.value = valor;
        return i;
      };
      const titulo = document.createElement("strong");
      titulo.textContent = "Validação de dados";
      const tipo = campo("Permitir", select([["any", "Qualquer valor"], ["list", "Lista"], ["whole", "Número inteiro"], ["decimal", "Decimal"], ["date", "Data"], ["time", "Hora"], ["textLength", "Tamanho do texto"], ["custom", "Personalizado (fórmula)"]], atual?.tipo ?? "list"));
      const op = campo("Dados", select([["between", "Entre"], ["notBetween", "Não está entre"], ["equal", "Igual a"], ["notEqual", "Diferente de"], ["greaterThan", "Maior que"], ["lessThan", "Menor que"], ["greaterThanOrEqual", "Maior ou igual a"], ["lessThanOrEqual", "Menor ou igual a"]], atual?.operador ?? "between"));
      const paraTela = (f: string | undefined): string => {
        if (f === undefined) return "";
        const itens = /^"([\s\S]*)"$/.exec(f);
        if (itens) return itens[1]!.replace(/""/g, '"').split(",").join("; ");
        return f.startsWith("=") ? f : `=${formulaParaTela(f, this.#regiao)}`;
      };
      const f1 = campo("Itens (separados por ;) ou intervalo, ex.: =$A$1:$A$5", input(paraTela(atual?.formula1)));
      const f2 = campo("Máximo", input(paraTela(atual?.formula2)));
      const erro = campo("Mensagem se o valor não for aceito (opcional)", input(atual?.mensagemErro ?? ""));
      const entrada = campo("Mensagem ao selecionar a célula (opcional)", input(atual?.mensagemEntrada ?? ""));
      const atualizar = (): void => {
        const t = tipo.el.value;
        const usaOp = !["any", "list", "custom"].includes(t);
        op.linha.style.display = usaOp ? "flex" : "none";
        f1.linha.style.display = t === "any" ? "none" : "flex";
        f2.linha.style.display = usaOp && (op.el.value === "between" || op.el.value === "notBetween") ? "flex" : "none";
        f1.linha.firstChild!.textContent = t === "list" ? "Itens (separados por ;) ou intervalo, ex.: =$A$1:$A$5" : t === "custom" ? "Fórmula que deve dar VERDADEIRO, ex.: =A1>0" : usaOp && (op.el.value === "between" || op.el.value === "notBetween") ? "Mínimo" : "Valor";
        erro.linha.style.display = entrada.linha.style.display = t === "any" ? "none" : "flex";
      };
      tipo.el.addEventListener("change", atualizar);
      op.el.addEventListener("change", atualizar);
      atualizar();
      const aviso = document.createElement("div");
      aviso.setAttribute("role", "alert");
      aviso.style.color = "#d13438";
      const botoes = document.createElement("div");
      Object.assign(botoes.style, { display: "flex", justifyContent: "flex-end", gap: "8px" });
      const botao = (texto: string, t: "submit" | "button"): HTMLButtonElement => {
        const b = document.createElement("button");
        b.type = t;
        b.textContent = texto;
        Object.assign(b.style, { padding: "5px 14px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", cursor: "pointer" });
        return b;
      };
      const cancelar = botao("Cancelar", "button");
      botoes.append(cancelar, botao("OK", "submit"));
      caixa.append(titulo, tipo.linha, op.linha, f1.linha, f2.linha, erro.linha, entrada.linha, aviso, botoes);
      fundo.append(caixa);
      const fechar = (x: Validacao | null | undefined): void => {
        fundo.remove();
        this.#rolagem.focus({ preventScroll: true });
        responder(x);
      };
      /** Texto da tela → fórmula do arquivo: "=A1:A5" vira referência; "10" ou "31/12/2026" vira número. */
      const paraArquivo = (texto: string, t: string): string | null => {
        const x = texto.trim();
        if (x === "") return null;
        if (x.startsWith("=")) return formulaDeTela(x.slice(1), this.#regiao);
        if (t === "list") return `"${x.split(";").map((i) => i.trim()).filter(Boolean).join(",").replace(/"/g, '""')}"`;
        if (t === "date" || t === "time") {
          const it = interpretar(x, this.#regiao);
          return typeof it.valor === "number" ? String(it.valor) : null;
        }
        const n = Number(x.replace(/\./g, "").replace(",", "."));
        return Number.isFinite(n) ? String(n) : null;
      };
      caixa.addEventListener("submit", (e) => {
        e.preventDefault();
        const t = tipo.el.value as Validacao["tipo"];
        if (t === "any") return fechar(null);
        const a1 = paraArquivo(f1.el.value, t);
        const usa2 = f2.linha.style.display !== "none";
        const a2 = usa2 ? paraArquivo(f2.el.value, t) : null;
        if (a1 === null || (usa2 && a2 === null)) {
          aviso.textContent = t === "list" ? "Escreva os itens da lista ou um intervalo." : "Preencha os valores com números, datas ou uma fórmula começando com =.";
          return;
        }
        const nova: Validacao = { intervalos: [{ ...r }], tipo: t, permitirVazio: true, mostrarSeta: true, mostrarErro: true, mostrarEntrada: !!entrada.el.value.trim(), formula1: a1 };
        if (!["list", "custom"].includes(t)) nova.operador = op.el.value;
        if (usa2 && a2 !== null) nova.formula2 = a2;
        if (erro.el.value.trim()) nova.mensagemErro = erro.el.value.trim();
        if (entrada.el.value.trim()) nova.mensagemEntrada = entrada.el.value.trim();
        if (atual?.estiloErro) nova.estiloErro = atual.estiloErro;
        if (atual?.tituloErro) nova.tituloErro = atual.tituloErro;
        if (atual?.tituloEntrada) nova.tituloEntrada = atual.tituloEntrada;
        fechar(nova);
      });
      cancelar.addEventListener("click", () => fechar(undefined));
      fundo.addEventListener("keydown", (e) => {
        e.stopPropagation();
        if (e.key === "Escape") fechar(undefined);
      });
      this.#raiz.append(fundo);
      tipo.el.focus();
    });
  }

  // ---- alça de preenchimento

  /** Canto inferior direito da seleção (px sem zoom), onde fica a alça. */
  #posicaoDaAlca(): { x: number; y: number } | null {
    const aba = this.#aba;
    const r = this.#intervalo;
    if (!aba || !r || !this.#editavel || this.#editando) return null;
    const { x, y } = this.#geo;
    if (r.c2 >= x.length - 1 || r.l2 >= y.length - 1) return null; // coluna ou linha inteira
    const fc = Math.min(aba.congelarColunas, x.length - 1);
    const fr = Math.min(aba.congelarLinhas, y.length - 1);
    const px = this.#lc + x[r.c2 + 1]! - (r.c2 < fc ? 0 : this.#sx);
    const py = this.#ac + y[r.l2 + 1]! - (r.l2 < fr ? 0 : this.#sy);
    return { x: px, y: py };
  }

  #sobAlca(e: MouseEvent): boolean {
    const a = this.#posicaoDaAlca();
    if (!a) return false;
    if (this.#dedo && !this.#modoPreencher) return false;
    const { px, py } = this.#pontoDe(e);
    const f = this.#dedo ? 20 : 5;
    return Math.abs(px - a.x) <= f && Math.abs(py - a.y) <= f;
  }

  /** Alças redondas dos dois cantos da seleção, no toque: [canto, x, y]. */
  #alcasDaSelecao(): Array<["ini" | "fim", number, number]> {
    const aba = this.#aba;
    const r = this.#intervalo;
    if (!this.#dedo || !aba || !r || this.#modoPreencher || this.#editando || this.#graficoSel) return [];
    const { x, y } = this.#geo;
    if (r.c2 >= x.length - 1 || r.l2 >= y.length - 1) return []; // coluna ou linha inteira
    const fc = Math.min(aba.congelarColunas, x.length - 1);
    const fr = Math.min(aba.congelarLinhas, y.length - 1);
    const px = (c: number, borda: number): number => this.#lc + x[borda]! - (c < fc ? 0 : this.#sx);
    const py = (l: number, borda: number): number => this.#ac + y[borda]! - (l < fr ? 0 : this.#sy);
    // rolada para trás dos painéis congelados (ou dos cabeçalhos), a alça some
    const visivel = (l: number, c: number, ax: number, ay: number): boolean => ax >= (c < fc ? this.#lc : this.#lc + this.#bordaX(x[fc]!)) - 1 && ay >= (l < fr ? this.#ac : this.#ac + this.#bordaY(y[fr]!)) - 1;
    const saida: Array<["ini" | "fim", number, number]> = [["ini", px(r.c1, r.c1), py(r.l1, r.l1)], ["fim", px(r.c2, r.c2 + 1), py(r.l2, r.l2 + 1)]];
    return saida.filter(([q, ax, ay]) => (q === "ini" ? visivel(r.l1, r.c1, ax, ay) : visivel(r.l2, r.c2, ax, ay)));
  }

  /** Dedo numa alça da seleção: o canto oposto fica parado e este acompanha o dedo. */
  #apertarAlcaDaSelecao(e: PointerEvent): boolean {
    const r = this.#intervalo;
    if (!r) return false;
    const { px, py } = this.#pontoDe(e);
    const perto = this.#alcasDaSelecao().map(([q, x, y]) => ({ q, x, y, d: Math.hypot(px - x, py - y) })).sort((a, b) => a.d - b.d)[0];
    if (!perto || perto.d > 18) return false;
    this.#esconderAcoes();
    this.#sel = perto.q === "ini" ? { l: r.l2, c: r.c2 } : { l: r.l1, c: r.c1 };
    this.#foco = perto.q === "ini" ? { l: r.l1, c: r.c1 } : { l: r.l2, c: r.c2 };
    const dentro = perto.q === "ini" ? 3 : -3;
    this.#desvio = { x: (perto.x + dentro - px) * this.#zoom, y: (perto.y + dentro - py) * this.#zoom };
    this.#selecionando = true;
    this.#rolagem.setPointerCapture(e.pointerId);
    return true;
  }

  #soltarAlca(): void {
    const a = this.#alca;
    this.#alca = null;
    this.#modoPreencher = false;
    if (a?.destino) this.#preencherAte(a.origem, a.destino);
    else this.#agendar();
  }

  #preencherAte(origem: Intervalo, destino: { sentido: Sentido; area: Intervalo }): void {
    const aba = this.#aba;
    const p = this.#planilha;
    if (!aba || !p) return;
    this.#sel = { l: Math.min(origem.l1, destino.area.l1), c: Math.min(origem.c1, destino.area.c1) };
    this.#foco = { l: Math.max(origem.l2, destino.area.l2), c: Math.max(origem.c2, destino.area.c2) };
    this.#aplicar("Preencher", mudancasAutoPreencher(p, aba, origem, destino, this.#regiao), this.#minigraficosPreenchidos(aba, origem, destino.area));
  }

  /** Duplo clique na alça: preenche até onde vai a coluna vizinha. */
  #preencherAteAVizinha(): void {
    const aba = this.#aba;
    const r = this.#intervalo;
    if (!aba || !r) return;
    const temDado = (l: number, c: number): boolean => c >= 0 && (aba.celulas.get(chave(l, c))?.texto ?? "") !== "";
    let fim = r.l2;
    for (const c of [r.c1 - 1, r.c2 + 1]) {
      let l = r.l2;
      while (temDado(l + 1, c)) l++;
      fim = Math.max(fim, l);
      if (fim > r.l2) break;
    }
    if (fim > r.l2) this.#preencherAte(r, { sentido: "baixo", area: { ...r, l1: r.l2 + 1, l2: fim } });
  }

  #trocarAba(i: number): void {
    if (!this.#planilha?.abas[i]) return; // aba que não chegou a ser criada (a estrutura da pasta está protegida)
    // seleção múltipla, setas e círculos são da aba que estava aberta
    this.#outras = [];
    this.#circulos = null;
    this.#setas = [];
    this.#abaAtual = i;
    const aba = this.#aba;
    this.#mostrada = aba;
    this.#pintarAbas();
    this.#fecharMenu();
    this.#cancelarEdicao();
    this.#sel = null;
    this.#foco = null;
    this.#graficoSel = null;
    this.#avaliador = null;
    this.#atualizarBarra();
    if (aba) this.#montarGeometria(aba);
    this.#painel = { d: true, b: true };
    this.#rolagem.scrollTo((aba?.dividir?.dx ?? 0) * this.#zoom, (aba?.dividir?.dy ?? 0) * this.#zoom);
    this.#atualizarSegmentacoes();
    this.#agendar();
    this.#aoRecalcular?.();
  }

  get #cw(): number {
    return this.#rolagem.clientWidth / this.#zoom;
  }

  get #ch(): number {
    return this.#rolagem.clientHeight / this.#zoom;
  }

  #montarGeometria(aba: Aba): void {
    let nl = Math.min(LIM_LINHAS, Math.max(aba.linhas + 20, 60, (this.#foco?.l ?? 0) + 20, (this.#sel?.l ?? 0) + 20));
    let nc = Math.min(LIM_COLUNAS, Math.max(aba.colunas + 5, 26, (this.#foco?.c ?? 0) + 5, (this.#sel?.c ?? 0) + 5));
    for (const g of this.#objetosDe(aba)) {
      // a área rolável tem que alcançar o fim de cada gráfico
      const p = posicaoAbsoluta(aba, g);
      const fim = ancoraDePosicao(aba, p.x + g.largura, p.y + g.altura);
      nl = Math.min(LIM_LINHAS, Math.max(nl, fim.l + 3));
      nc = Math.min(LIM_COLUNAS, Math.max(nc, fim.c + 2));
    }
    this.#geo = {
      x: acumular(nc, (c) => (aba.ocultaColunas.has(c) ? 0 : (aba.largurasColunas.get(c) ?? aba.larguraPadrao))),
      y: acumular(nl, (l) => (aba.ocultaLinhas.has(l) ? 0 : (aba.alturasLinhas.get(l) ?? aba.alturaPadrao))),
    };
    this.#espaco.style.width = `${(this.#lc + this.#geo.x[nc]! + (aba.dividir?.x ?? 0)) * this.#zoom}px`;
    this.#espaco.style.height = `${(this.#ac + this.#geo.y[nl]! + (aba.dividir?.y ?? 0)) * this.#zoom}px`;
  }

  /** Divisas visíveis nos cabeçalhos, em px na tela, para achar onde o mouse pode arrastar. */
  #divisaSob(e: PointerEvent): { tipo: "col" | "lin"; indice: number } | null {
    const aba = this.#aba;
    if (!aba) return null;
    const r = this.#rolagem.getBoundingClientRect();
    const px = (this.#clienteX(e) - r.left) / this.#zoom;
    const py = (e.clientY - r.top) / this.#zoom;
    if (px < 0 || py < 0 || px > this.#cw || py > this.#ch) return null;
    const { x, y } = this.#geo;
    const sx = this.#sx;
    const sy = this.#sy;
    const fc = Math.min(aba.congelarColunas, x.length - 1);
    const fr = Math.min(aba.congelarLinhas, y.length - 1);
    if (py < this.#ac && px >= this.#lc) {
      const bordas: Array<{ indice: number; pos: number; tamanho: number }> = [];
      for (let c = 0; c < x.length - 1; c++) {
        const pos = this.#lc + x[c + 1]! - (c < fc ? 0 : sx);
        if (c >= fc && pos < this.#lc + this.#bordaX(x[fc]!)) continue;
        if (pos > px + 20) break;
        bordas.push({ indice: c, pos, tamanho: x[c + 1]! - x[c]! });
      }
      const d = divisaProxima(bordas, px, this.#dedo ? 12 : 4);
      return d ? { tipo: "col", indice: d.indice } : null;
    }
    if (px < this.#lc && py >= this.#ac) {
      const bordas: Array<{ indice: number; pos: number; tamanho: number }> = [];
      for (let l = 0; l < y.length - 1; l++) {
        const pos = this.#ac + y[l + 1]! - (l < fr ? 0 : sy);
        if (l >= fr && pos < this.#ac + this.#bordaY(y[fr]!)) continue;
        if (pos > py + 20) break;
        bordas.push({ indice: l, pos, tamanho: y[l + 1]! - y[l]! });
      }
      const d = divisaProxima(bordas, py, this.#dedo ? 7 : 4);
      return d ? { tipo: "lin", indice: d.indice } : null;
    }
    return null;
  }

  #mover(e: PointerEvent): void {
    if (e.pointerType === "touch" && this.#moverToque(e)) return;
    if (this.#apontando?.arrastando) {
      const alvo = this.#alvo(e, true);
      if (alvo) this.#porReferencia(this.#apontando, alvo.l, alvo.c);
      return;
    }
    const aba = this.#aba;
    if (this.#usando) return this.#moverNoControle(e);
    if (this.#arrasteGrafico && aba) {
      this.#moverGrafico(e, aba);
      return;
    }
    if (this.#alca) {
      const alvo = this.#alvo(e, true);
      if (alvo) {
        this.#alca.destino = areaDaAlca(this.#alca.origem, alvo.l, alvo.c);
        this.#agendar();
      }
      return;
    }
    if (this.#arraste && aba) {
      const a = this.#arraste;
      const atual = a.tipo === "col" ? this.#clienteX(e) : e.clientY;
      const novo = tamanhoArrastado(a.tamanho, (atual - a.inicio) / this.#zoom);
      (a.tipo === "col" ? aba.largurasColunas : aba.alturasLinhas).set(a.indice, novo);
      if (a.tipo === "col") {
        const marcadas = this.#colunasRecolhidas.get(aba) ?? new Set<number>();
        marcadas.add(a.indice);
        this.#colunasRecolhidas.set(aba, marcadas);
      }
      this.#montarGeometria(aba);
      this.#agendar();
      return;
    }
    if (this.#selecionando) {
      const alvo = this.#alvo({ clientX: e.clientX + this.#desvio.x * (this.#rtl ? -1 : 1), clientY: e.clientY + this.#desvio.y } as PointerEvent, true);
      if (alvo && this.#sel && this.#zonaInicial !== "canto") {
        const nf = this.#zonaInicial === "coluna" ? { l: LIM_LINHAS - 1, c: alvo.c } : this.#zonaInicial === "linha" ? { l: alvo.l, c: LIM_COLUNAS - 1 } : { l: alvo.l, c: alvo.c };
        if (!this.#foco || nf.l !== this.#foco.l || nf.c !== this.#foco.c) {
          this.#foco = nf;
          this.#aoMudarSelecao();
        }
      }
      return;
    }
    const d = this.#divisaSob(e);
    const sobGrafico = !d && aba && this.#editavel ? this.#sobGrafico(e, aba) : null;
    const sobLink = !d && !sobGrafico ? this.#mostrarNotaSob(e) : false;
    this.#rolagem.style.cursor = sobLink && (!this.#editavel || e.ctrlKey || e.metaKey) ? "pointer" : d ? (d.tipo === "col" ? "col-resize" : "row-resize") : sobGrafico ? (sobGrafico.g.tipo === "controle" && sobGrafico.g !== this.#graficoSel && !e.ctrlKey && !e.metaKey ? "pointer" : sobGrafico.modo === "mover" ? "move" : CURSOR_ALCA[this.#rtl ? (({ ne: "nw", nw: "ne", se: "sw", sw: "se" } as Partial<Record<ModoGrafico, ModoGrafico>>)[sobGrafico.modo] ?? sobGrafico.modo) : sobGrafico.modo]) : aba && this.#botaoSob(e, aba) !== null ? "pointer" : this.#sobAlca(e) ? "crosshair" : "default";
  }

  #soltar(e: PointerEvent): void {
    if (e.pointerType === "touch" && this.#soltarToque(e)) return;
    if (this.#apontando?.arrastando) {
      if (this.#rolagem.hasPointerCapture(e.pointerId)) this.#rolagem.releasePointerCapture(e.pointerId);
      this.#apontando.arrastando = false;
      return;
    }
    if (this.#usando) return this.#soltarControle(e);
    const aba = this.#aba;
    if (this.#alca) {
      if (this.#rolagem.hasPointerCapture(e.pointerId)) this.#rolagem.releasePointerCapture(e.pointerId);
      this.#soltarAlca();
      return;
    }
    if (this.#arrasteGrafico) {
      this.#soltarGrafico(e);
      return;
    }
    if (this.#selecionando) {
      this.#selecionando = false;
      if (this.#rolagem.hasPointerCapture(e.pointerId)) this.#rolagem.releasePointerCapture(e.pointerId);
      if (this.#pincel && this.#editavel) {
        const estilo = this.#pincel;
        this.#pincel = null;
        this.#formatar({ sublinhadoDuplo: undefined, posicao: undefined, ...estilo });
      }
      this.#desvio = { x: 0, y: 0 };
      if (e.pointerType === "touch") {
        const zona = this.#alvo(e)?.zona;
        const r = this.#intervalo;
        this.#tocouEm = Date.now();
        // segurar um cabeçalho sem arrastar abre logo o menu (inserir, excluir…), como nas abas
        if (e.type === "pointerup" && this.#editavel && r && ((zona === "coluna" && r.c1 === r.c2) || (zona === "linha" && r.l1 === r.l2))) this.#abrirMenu(e.clientX, e.clientY, this.#itensDaCelula());
        else this.#mostrarAcoes();
      }
      return;
    }
    if (!this.#arraste) return;
    const { tipo, antes, inicio, indice } = this.#arraste;
    this.#arraste = null;
    if (this.#rolagem.hasPointerCapture(e.pointerId)) this.#rolagem.releasePointerCapture(e.pointerId);
    if (e.pointerType === "touch" && e.type === "pointerup" && Math.abs((tipo === "col" ? this.#clienteX(e) : e.clientY) - inicio) < 4) {
      // a área da divisa é larga no toque: sem arrastar, era um toque no cabeçalho
      if (aba) {
        repor(tipo === "col" ? aba.largurasColunas : aba.alturasLinhas, indice, (tipo === "col" ? antes.larguras : antes.alturas).get(indice));
        if (tipo === "col" && !antes.recolhidas.has(indice)) this.#colunasRecolhidas.get(aba)?.delete(indice);
        this.#montarGeometria(aba);
      }
      this.#clicar(e);
      this.#selecionando = false;
      this.#mostrarAcoes();
      return;
    }
    if (aba) this.#registrarVista(tipo === "col" ? "Largura da coluna" : "Altura da linha", aba, antes);
  }

  #apertar(e: PointerEvent): void {
    if (e.pointerType === "touch" && this.#apertarToque(e)) return;
    if (e.button === 0 && this.#apontar(e)) return;
    const aba = this.#aba;
    const d = this.#divisaSob(e);
    if (d && aba && e.button === 0) {
      const { x, y } = this.#geo;
      this.#arraste = {
        tipo: d.tipo,
        indice: d.indice,
        inicio: d.tipo === "col" ? this.#clienteX(e) : e.clientY,
        tamanho: d.tipo === "col" ? x[d.indice + 1]! - x[d.indice]! : y[d.indice + 1]! - y[d.indice]!,
        antes: this.#fotoDaVista(aba),
      };
      this.#rolagem.setPointerCapture(e.pointerId);
      e.preventDefault();
      return;
    }
    if (aba && e.button === 0 && !d && this.#sobSetaLista(e)) {
      e.preventDefault();
      this.#confirmarEdicao();
      this.abrirLista();
      return;
    }
    const caixa = aba && e.button === 0 && !d && !e.shiftKey && !e.ctrlKey && !e.metaKey && !this.#sobGrafico(e, aba) ? this.#caixaSob(e) : null;
    if (caixa) {
      e.preventDefault();
      this.#clicarNaCaixa(caixa.l, caixa.c);
      return;
    }
    if (aba && e.button === 0 && !d) {
      const coluna = this.#botaoSob(e, aba);
      if (coluna !== null) {
        e.preventDefault();
        this.#confirmarEdicao();
        this.#abrirFiltro(coluna, e.clientX, e.clientY + 8);
        return;
      }
    }
    if (aba && e.button === 0 && !d && this.#apertarSinalDeGrupo(e, aba)) return;
    if (aba && e.button === 0 && this.#apertarGrafico(e, aba)) return;
    const origem = this.#intervalo;
    if (origem && e.button === 0 && this.#sobAlca(e)) {
      e.preventDefault();
      this.#confirmarEdicao();
      this.#rolagem.focus({ preventScroll: true });
      this.#alca = { origem, destino: null };
      this.#rolagem.setPointerCapture(e.pointerId);
      return;
    }
    if (aba && e.button === 2 && !d && this.#editavel) {
      // botão direito num objeto: seleciona e deixa o menu dele abrir
      const sob = this.#sobGrafico(e, aba);
      if (sob) {
        this.#confirmarEdicao();
        // a forma já escolhida dentro do grupo continua escolhida
        if (!this.#dentroDoGrupo(sob.g)) this.#graficoSel = sob.g;
        this.#agendar();
        return;
      }
    }
    if (this.#graficoSel) {
      this.#graficoSel = null;
      this.#agendar();
    }
    this.#clicar(e);
  }

  /** Dedo na tela. Devolve true se tratou sozinho (toque simples, segurar, pinça); false deixa o fluxo do mouse cuidar (divisas, alças, gráficos). */
  #apertarToque(e: PointerEvent): boolean {
    const aba = this.#aba;
    this.#toques.set(e.pointerId, { x: e.clientX, y: e.clientY });
    if (this.#toques.size === 2) {
      // dois dedos: pinça
      if (this.#toque?.timer) clearTimeout(this.#toque.timer);
      this.#toque = null;
      const [a, b] = [...this.#toques.values()] as [{ x: number; y: number }, { x: number; y: number }];
      this.#pinca = { dist: Math.max(1, Math.hypot(a.x - b.x, a.y - b.y)), zoom: this.#zoom };
      return true;
    }
    if (this.#toques.size > 2) return true;
    if (!aba || this.#sobAlca(e)) return false;
    // a alça da seleção vem antes das divisas: a da primeira linha encosta no cabeçalho
    if (this.#apertarAlcaDaSelecao(e)) return true;
    if (this.#divisaSob(e)) return false;
    const objeto = this.#editavel ? this.#sobGrafico(e, aba)?.g : undefined;
    // objeto já selecionado: arrastar move ou redimensiona. Os outros só depois de um toque, para dar para rolar por cima deles
    if (objeto && objeto === this.#graficoSel) {
      this.#esconderAcoes();
      return false;
    }
    const toque: ToqueAtivo = { id: e.pointerId, x: e.clientX, y: e.clientY, rolou: false, evento: e, timer: null };
    this.#toque = toque;
    const coluna = this.#botaoSob(e, aba);
    const caixa = objeto ? null : this.#caixaSob(e);
    if (objeto?.tipo === "controle") {
      // o cursor da barra se arrasta; o resto espera o dedo levantar, para dar para rolar a planilha por cima
      if (this.#parteSobPonteiro(e, aba, objeto) === "cursor") {
        this.#toque = null;
        return false;
      }
      toque.aoTocar = () => this.#clicarNoControle(e, aba, objeto);
    } else if (objeto) toque.aoTocar = () => this.#tocarObjeto(objeto);
    else if (caixa) toque.aoTocar = () => this.#clicarNaCaixa(caixa.l, caixa.c);
    else if (this.#sobSetaLista(e)) toque.aoTocar = () => { this.#confirmarEdicao(); this.abrirLista(); };
    else if (coluna !== null) toque.aoTocar = () => { this.#confirmarEdicao(); this.#abrirFiltro(coluna, e.clientX, e.clientY + 8); };
    if (objeto) {
      // segurar o objeto abre o menu dele, como nas abas; ao soltar não há mais nada a fazer
      toque.timer = setTimeout(() => {
        toque.timer = null;
        if (this.#toque !== toque || toque.rolou) return;
        this.#tocarObjeto(objeto);
        this.#esconderAcoes();
        toque.aoTocar = () => {};
        this.#abrirMenu(e.clientX, e.clientY, this.#itensDoObjeto(objeto));
        if (typeof navigator.vibrate === "function") navigator.vibrate(15);
      }, 450);
    }
    if (toque.aoTocar) return true;
    // segurar sem mexer: a partir daqui arrastar seleciona um intervalo, em vez de rolar
    toque.timer = setTimeout(() => {
      toque.timer = null;
      if (this.#toque !== toque || toque.rolou) return;
      this.#clicar(toque.evento);
      this.#selecionandoPorToque = true;
      this.#selecionando = true;
      try {
        this.#rolagem.setPointerCapture(toque.id);
      } catch {
        // dedo já saiu: o toque termina como uma seleção simples
      }
      if (typeof navigator.vibrate === "function") navigator.vibrate(15);
    }, 450);
    return true;
  }

  /** Dedo andou: rola (o navegador cuida), seleciona (se estava segurando) ou muda o zoom (dois dedos). */
  #moverToque(e: PointerEvent): boolean {
    if (this.#toques.has(e.pointerId)) this.#toques.set(e.pointerId, { x: e.clientX, y: e.clientY });
    if (this.#pinca && this.#toques.size === 2) {
      const [a, b] = [...this.#toques.values()] as [{ x: number; y: number }, { x: number; y: number }];
      this.definirZoom(this.#pinca.zoom * (Math.hypot(a.x - b.x, a.y - b.y) / this.#pinca.dist));
      return true;
    }
    const t = this.#toque;
    if (t && t.id === e.pointerId && !this.#selecionandoPorToque && Math.hypot(e.clientX - t.x, e.clientY - t.y) > 8) {
      t.rolou = true;
      if (t.timer) clearTimeout(t.timer);
      t.timer = null;
    }
    const d = this.#dedoNoPainel;
    if (d && t?.rolou && !this.#selecionandoPorToque) {
      this.#rolarX(this.#sx + ((d.x - e.clientX) * (this.#rtl ? -1 : 1)) / this.#zoom);
      this.#rolarY(this.#sy + (d.y - e.clientY) / this.#zoom);
      this.#dedoNoPainel = { x: e.clientX, y: e.clientY };
    }
    return false;
  }

  /** Dedo levantado. Devolve true se era um toque tratado aqui. */
  #soltarToque(e: PointerEvent): boolean {
    this.#toques.delete(e.pointerId);
    if (this.#pinca) {
      if (this.#toques.size < 2) this.#pinca = null;
      return true;
    }
    const t = this.#toque;
    if (!t || t.id !== e.pointerId) return false;
    if (t.timer) clearTimeout(t.timer);
    this.#toque = null;
    if (this.#selecionandoPorToque) {
      this.#selecionandoPorToque = false;
      return false; // o fim da seleção é o mesmo do mouse
    }
    if (t.rolou) return true;
    this.#tocouEm = Date.now();
    if (t.aoTocar) {
      t.aoTocar();
      return true;
    }
    if (this.#editavel && this.#aba && this.#apertarSinalDeGrupo(t.evento, this.#aba)) return true;
    // toque simples: seleciona; o segundo toque logo em seguida na mesma célula edita; mais tarde, abre a barra de ações
    const alvo = this.#alvo(t.evento);
    const r = this.#intervalo;
    const dentro = !!r && !this.#graficoSel && !this.#editando && alvo?.zona === "celula" && alvo.l >= r.l1 && alvo.l <= r.l2 && alvo.c >= r.c1 && alvo.c <= r.c2;
    const agora = Date.now();
    const u = this.#ultimoToque;
    if (dentro && u && !u.objeto && agora - u.t < 350 && u.l === alvo.l && u.c === alvo.c) {
      this.#ultimoToque = null;
      this.#duploToqueEm = agora;
      this.#clicar(t.evento);
      this.#selecionando = false;
      if (this.#editavel) this.#iniciarEdicao();
      return true;
    }
    this.#ultimoToque = alvo ? { t: agora, l: alvo.l, c: alvo.c } : null;
    const abrir = (dentro && !this.#acoes) || (alvo !== null && alvo.zona !== "celula");
    // tocar dentro de um intervalo mostra as ações dele, sem desmanchar a seleção
    if (!dentro || !abrir || !this.#editavel) {
      this.#graficoSel = null;
      this.#clicar(t.evento);
      this.#selecionando = false;
    }
    if (abrir) this.#mostrarAcoes();
    return true;
  }

  /** Toque num gráfico, imagem ou forma: seleciona e mostra as ações; dois toques editam. */
  #tocarObjeto(o: Objeto): void {
    this.#confirmarEdicao();
    this.#rolagem.focus({ preventScroll: true });
    this.#graficoSel = o;
    this.#ultimoToque = { t: Date.now(), l: -1, c: -1, objeto: o };
    this.#mostrarAcoes();
    this.#agendar();
  }

  #editarObjeto(o: Objeto): void {
    if (o.tipo === "forma") {
      if (ehLinha(o.forma)) void this.formatarForma();
      else this.#escreverNaForma(o);
    } else if (o.tipo === "controle") this.ferramenta("formatarControle");
    else if (o.tipo !== "imagem") void this.editarGrafico();
  }

  // ---- barra de ações do toque (o que no computador fica no botão direito)

  #mostrarAcoes(): void {
    this.#esconderAcoes();
    const aba = this.#aba;
    const o = this.#graficoSel;
    if (!aba || this.#editando || (!o && !this.#sel)) return;
    const itens: Array<[string, (b: HTMLElement) => void]> = [];
    const onde = (b: HTMLElement): { x: number; y: number } => ((r) => ({ x: r.left, y: r.bottom + 4 }))(b.getBoundingClientRect());
    if (o) {
      if (o.tipo !== "imagem") itens.push(["Editar", () => this.#editarObjeto(o)]);
      itens.push(["Excluir", () => this.#apagarGrafico()], ["Mais", (b) => this.#abrirMenu(onde(b).x, onde(b).y, this.#itensDoObjeto(o))]);
    } else {
      const r = this.#intervalo;
      const uma = r && r.l1 === r.l2 && r.c1 === r.c2;
      if (this.#editavel && uma) itens.push(["Editar", () => this.#iniciarEdicao()]);
      itens.push(["Copiar", () => void this.copiarSelecao()]);
      if (this.#editavel) {
        itens.push(["Colar", () => void this.#colarDaAreaDeTransferencia()], ["Limpar", () => this.#limpar("conteudo")]);
        const preencher: Array<[string, () => void]> = this.#posicaoDaAlca() ? [["Preencher arrastando", () => { this.#modoPreencher = true; this.#agendar(); }]] : [];
        itens.push(["Mais", (b) => this.#abrirMenu(onde(b).x, onde(b).y, [...preencher, ...this.#itensDaCelula()])]);
      }
    }
    const barra = document.createElement("div");
    barra.setAttribute("role", "toolbar");
    barra.setAttribute("aria-label", "Ações da seleção");
    Object.assign(barra.style, { position: "absolute", zIndex: "4", display: "flex", maxWidth: "calc(100% - 8px)", overflowX: "auto", scrollbarWidth: "none", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), border: `1px solid ${v("borda")}`, boxShadow: "0 4px 16px rgba(0,0,0,.28)" });
    for (const [texto, acao] of itens) {
      const b = document.createElement("button");
      b.type = "button";
      b.textContent = texto;
      Object.assign(b.style, { border: "none", background: "transparent", color: "inherit", font: "14px system-ui, sans-serif", minHeight: "44px", padding: "0 11px", flex: "none", cursor: "pointer" });
      b.addEventListener("click", () => {
        const alvo = { getBoundingClientRect: ((q) => () => q)(b.getBoundingClientRect()) } as HTMLElement;
        this.#esconderAcoes();
        this.#rolagem.focus({ preventScroll: true });
        acao(alvo);
      });
      barra.append(b);
    }
    this.#acoes = barra;
    this.#area.append(barra);
    this.#posicionarAcoes();
  }

  #esconderAcoes(): void {
    this.#acoes?.remove();
    this.#acoes = null;
  }

  /** Acima da seleção; sem espaço, abaixo; com a seleção maior que a tela, no pé da grade. */
  #posicionarAcoes(): void {
    const barra = this.#acoes;
    if (!barra) return;
    const aba = this.#aba;
    const o = this.#graficoSel;
    const s = this.#intervalo;
    if (!aba || this.#editando || (!o && !s)) return this.#esconderAcoes();
    const z = this.#zoom;
    let q: Ret;
    if (o) q = this.#retGrafico(aba, o);
    else {
      const { x, y } = this.#geo;
      const n = { l2: Math.min(s!.l2, y.length - 2), c2: Math.min(s!.c2, x.length - 2) };
      const px = (c: number, b: number): number => this.#lc + x[b]! - (c < aba.congelarColunas ? 0 : this.#sx);
      const py = (l: number, b: number): number => this.#ac + y[b]! - (l < aba.congelarLinhas ? 0 : this.#sy);
      const [x1, y1] = [px(s!.c1, s!.c1), py(s!.l1, s!.l1)];
      q = { x: x1, y: y1, w: px(n.c2, n.c2 + 1) - x1, h: py(n.l2, n.l2 + 1) - y1 };
    }
    const [w, h] = [barra.offsetWidth, barra.offsetHeight];
    const [larg, alt] = [this.#rolagem.clientWidth, this.#rolagem.clientHeight];
    const topo = q.y * z;
    const base = (q.y + q.h) * z;
    const fora = base < this.#ac * z || topo > alt || (q.x + q.w) * z < this.#lc * z || q.x * z > larg;
    barra.style.visibility = fora ? "hidden" : "";
    const acima = topo - h - 14;
    const y = acima >= this.#ac * z ? acima : base + 14 + h <= alt ? base + 14 : alt - h - 6;
    barra.style.top = `${y}px`;
    barra.style.left = `${Math.max(4, Math.min((q.x + q.w / 2) * z - w / 2, larg - w - 4))}px`;
  }

  #cancelarToque(e: PointerEvent): void {
    if (e.pointerType !== "touch") return;
    this.#toques.delete(e.pointerId);
    if (this.#toques.size < 2) this.#pinca = null;
    if (this.#toque?.id === e.pointerId) {
      if (this.#toque.timer) clearTimeout(this.#toque.timer);
      this.#toque = null;
    }
    if (this.#selecionandoPorToque) {
      this.#selecionandoPorToque = false;
      this.#selecionando = false;
    }
    // o sistema interrompeu um arrasto (ligação, gesto da borda): vale até onde foi
    this.#desvio = { x: 0, y: 0 };
    this.#selecionando = false;
    if (this.#usando) this.#soltarControle(e, true);
    if (this.#arraste || this.#alca || this.#arrasteGrafico) this.#soltar(e);
  }

  #ajustarColuna(aba: Aba, planilha: Planilha, ctx: CanvasRenderingContext2D, coluna: number): void {
    const ancoras = new Set(aba.mesclagens.map((m) => chave(m.l1, m.c1)));
    this.#colunasRecolhidas.get(aba)?.delete(coluna);
    const medidas: number[] = [];
    for (const [k, cel] of aba.celulas) {
      const [l, c] = k.split(",").map(Number) as [number, number];
      if (c !== coluna || cel.texto === "" || ancoras.has(chave(l, c))) continue;
      const est = planilha.estilos[cel.estilo];
      if (!est) continue;
      ctx.font = fonteCss(est);
      medidas.push(Math.max(...cel.texto.split("\n").map((t) => ctx.measureText(t).width)));
    }
    if (medidas.length) aba.largurasColunas.set(coluna, larguraIdeal(medidas));
    else aba.largurasColunas.delete(coluna);
  }

  #ajustarLinha(aba: Aba, planilha: Planilha, ctx: CanvasRenderingContext2D, linha: number): void {
    const ancoras = new Set(aba.mesclagens.map((m) => chave(m.l1, m.c1)));
    const largCol = (c: number): number => aba.largurasColunas.get(c) ?? aba.larguraPadrao;
    let maior = aba.alturaPadrao;
    for (const [k, cel] of aba.celulas) {
      const [l, c] = k.split(",").map(Number) as [number, number];
      if (l !== linha || cel.texto === "" || ancoras.has(chave(l, c))) continue;
      const est = planilha.estilos[cel.estilo];
      if (!est) continue;
      ctx.font = fonteCss(est);
      const n = est.quebra ? quebrarTexto((t) => ctx.measureText(t).width, cel.texto, largCol(c) - 6).length : cel.texto.split("\n").length;
      maior = Math.max(maior, Math.ceil(est.tamanho * PX * 1.2 * n + 4));
    }
    if (maior === aba.alturaPadrao) aba.alturasLinhas.delete(linha);
    else aba.alturasLinhas.set(linha, maior);
  }

  /** Ajusta a largura de todas as colunas que têm conteúdo. */
  ajustarColunas(): void {
    const aba = this.#aba;
    const ctx = this.#canvas.getContext("2d");
    if (!aba || !this.#planilha || !ctx) return;
    const antes = this.#fotoDaVista(aba);
    for (let c = 0; c < aba.colunas; c++) this.#ajustarColuna(aba, this.#planilha, ctx, c);
    this.#montarGeometria(aba);
    this.#agendar();
    this.#registrarVista("Ajustar colunas", aba, antes);
  }

  /** Ajusta a altura de todas as linhas que têm conteúdo. */
  ajustarLinhas(): void {
    const aba = this.#aba;
    const ctx = this.#canvas.getContext("2d");
    if (!aba || !this.#planilha || !ctx) return;
    const antes = this.#fotoDaVista(aba);
    for (let l = 0; l < aba.linhas; l++) this.#ajustarLinha(aba, this.#planilha, ctx, l);
    this.#montarGeometria(aba);
    this.#agendar();
    this.#registrarVista("Ajustar linhas", aba, antes);
  }

  get zoom(): number {
    return this.#zoom;
  }

  /** Zoom em fração (1 = 100%), de 25% a 400%. */
  definirZoom(z: number): void {
    const novo = limitarZoom(z);
    if (novo === this.#zoom) return;
    const razao = novo / this.#zoom;
    this.#zoom = novo;
    const aba = this.#aba;
    if (aba) this.#montarGeometria(aba);
    this.#rolagem.scrollLeft *= razao;
    this.#rolagem.scrollTop *= razao;
    this.#atualizarFaixa();
    this.#agendar();
  }

  alternarGrade(): void {
    const atual = this.#grade ?? this.#aba?.mostrarGrade ?? true;
    this.#grade = !atual;
    this.#atualizarFaixa();
    this.#agendar();
  }

  alternarCabecalhos(): void {
    this.#cabecalhos = !this.#cabecalhos;
    this.#lc = this.#cabecalhos ? LARG_CAB_PADRAO : 0;
    this.#ac = this.#cabecalhos ? ALT_CAB_PADRAO : 0;
    const aba = this.#aba;
    if (aba) this.#montarGeometria(aba);
    this.#atualizarFaixa();
    this.#agendar();
  }

  alternarBarraDeFormula(): void {
    this.#barraVisivel = !this.#barraVisivel;
    this.#barra.style.display = this.#barraVisivel ? "flex" : "none";
    this.#atualizarFaixa();
    this.#agendar();
  }

  /** Congela as linhas acima e as colunas à esquerda da célula selecionada; se já houver painéis congelados, descongela. */
  alternarCongelar(): void {
    const aba = this.#aba;
    if (!aba) return;
    const antes = this.#fotoDaVista(aba);
    if (aba.congelarLinhas > 0 || aba.congelarColunas > 0) {
      aba.congelarLinhas = 0;
      aba.congelarColunas = 0;
    } else if (this.#sel) {
      aba.dividir = undefined;
      aba.congelarLinhas = this.#sel.l;
      aba.congelarColunas = this.#sel.c;
    }
    this.#montarGeometria(aba);
    this.#atualizarFaixa();
    this.#agendar();
    this.#registrarVista("Congelar painéis", aba, antes);
  }

  /** Congela só a primeira linha ou a primeira coluna que aparece (de novo: descongela). */
  congelarPrimeira(qual: "linha" | "coluna"): void {
    const aba = this.#aba;
    if (!aba) return;
    const antes = this.#fotoDaVista(aba);
    const ja = qual === "linha" ? aba.congelarLinhas === 1 && !aba.congelarColunas : aba.congelarColunas === 1 && !aba.congelarLinhas;
    aba.congelarLinhas = !ja && qual === "linha" ? 1 : 0;
    aba.congelarColunas = !ja && qual === "coluna" ? 1 : 0;
    if (!ja) aba.dividir = undefined;
    this.#montarGeometria(aba);
    this.#atualizarFaixa();
    this.#agendar();
    this.#registrarVista("Congelar painéis", aba, antes);
  }

  /** A divisão da janela, já presa ao tamanho da tela; null sem divisão. */
  get #divisao(): Divisao | null {
    const d = this.#aba?.dividir;
    if (!d) return null;
    const x = d.x ? Math.max(8, Math.min(d.x, this.#cw - this.#lc - 24)) : 0;
    const y = d.y ? Math.max(8, Math.min(d.y, this.#ch - this.#ac - 24)) : 0;
    return { ...d, x, y };
  }

  /** O painel onde a pessoa está trabalhando (`d` = o da direita, `b` = o de baixo). */
  #painel = { d: true, b: true };
  /** Painel em uso só durante um desenho ou uma passada do mouse. */
  #painelDaVez: { d: boolean; b: boolean } | null = null;

  #noPainel(p: { d: boolean; b: boolean }, f: () => void): void {
    const antes = this.#painelDaVez;
    this.#painelDaVez = p;
    try {
      f();
    } finally {
      this.#painelDaVez = antes;
    }
  }

  /** Na esquerda (em cima) da divisão? Sem divisão naquele sentido, nunca. */
  get #naEsquerda(): boolean {
    return !!this.#aba?.dividir?.x && !(this.#painelDaVez ?? this.#painel).d;
  }

  get #emCima(): boolean {
    return !!this.#aba?.dividir?.y && !(this.#painelDaVez ?? this.#painel).b;
  }

  /** Quanto o conteúdo do painel em uso está rolado (px sem zoom): na tela, x = cabeçalho + x da coluna - isto. */
  get #sx(): number {
    if (this.#naEsquerda) return this.#aba!.dividir!.sx;
    return this.#rolagem.scrollLeft / this.#zoom - (this.#divisao?.x ?? 0);
  }

  get #sy(): number {
    if (this.#emCima) return this.#aba!.dividir!.sy;
    return this.#rolagem.scrollTop / this.#zoom - (this.#divisao?.y ?? 0);
  }

  #rolarX(v: number): void {
    const aba = this.#aba;
    if (this.#naEsquerda && aba) {
      aba.dividir = { ...aba.dividir!, sx: Math.max(0, Math.min(v, this.#geo.x[this.#geo.x.length - 1]! - this.#divisao!.x)) };
      this.#agendar();
    } else this.#rolagem.scrollLeft = Math.max(0, (v + (this.#divisao?.x ?? 0)) * this.#zoom);
  }

  #rolarY(v: number): void {
    const aba = this.#aba;
    if (this.#emCima && aba) {
      aba.dividir = { ...aba.dividir!, sy: Math.max(0, Math.min(v, this.#geo.y[this.#geo.y.length - 1]! - this.#divisao!.y)) };
      this.#agendar();
    } else this.#rolagem.scrollTop = Math.max(0, (v + (this.#divisao?.y ?? 0)) * this.#zoom);
  }

  /** Onde o painel em uso começa, depois do cabeçalho; sem divisão, no fim da parte congelada. */
  #bordaX(congelado: number): number {
    const d = this.#divisao;
    return d?.x ? (this.#naEsquerda ? 0 : d.x) : congelado;
  }

  #bordaY(congelado: number): number {
    const d = this.#divisao;
    return d?.y ? (this.#emCima ? 0 : d.y) : congelado;
  }

  /** Onde o painel em uso termina. */
  get #fimX(): number {
    return this.#naEsquerda ? this.#lc + this.#divisao!.x - BARRA_DIVISAO / this.#zoom : this.#cw;
  }

  get #fimY(): number {
    return this.#emCima ? this.#ac + this.#divisao!.y - BARRA_DIVISAO / this.#zoom : this.#ch;
  }

  #painelSob(e: MouseEvent): { d: boolean; b: boolean } {
    const dv = this.#divisao;
    const { px, py } = this.#pontoDe(e);
    return { d: !dv?.x || px >= this.#lc + dv.x, b: !dv?.y || py >= this.#ac + dv.y };
  }

  /** Divide a janela na célula selecionada, em painéis que rolam separados; se já estiver dividida, junta. */
  alternarDivisao(): void {
    const aba = this.#aba;
    if (!aba) return;
    this.#confirmarEdicao();
    const antes = this.#fotoDaVista(aba);
    if (aba.dividir) this.#juntarPaineis(aba);
    else {
      const [sx, sy] = [this.#sx, this.#sy];
      const { x, y } = this.#geo;
      const [larg, alt] = [this.#cw - this.#lc, this.#ch - this.#ac];
      const solta = aba.congelarLinhas > 0 || aba.congelarColunas > 0;
      const a = this.#sel ?? { l: 0, c: 0 };
      let dx = solta ? 0 : (x[a.c] ?? 0) - sx;
      let dy = solta ? 0 : (y[a.l] ?? 0) - sy;
      // célula fora da tela ou no canto: divide no meio, na borda da célula mais próxima
      const meio = (v: number[], s: number, t: number): number => v[buscar(v, s + t / 2)]! - s;
      if (dx < 0 || dx > larg - 40) dx = 0;
      if (dy < 0 || dy > alt - 40) dy = 0;
      if (dx < 8 && dy < 8) [dx, dy] = [meio(x, sx, larg), meio(y, sy, alt)];
      dx = dx < 8 ? 0 : dx;
      dy = dy < 8 ? 0 : dy;
      if (!dx && !dy) return;
      aba.congelarLinhas = 0;
      aba.congelarColunas = 0;
      // nada sai do lugar: cada painel começa mostrando o que já estava ali
      const novo: Divisao = { x: dx, y: dy, sx: dx ? sx : 0, sy: dy ? sy : 0, dx: sx + dx, dy: sy + dy };
      aba.dividir = novo;
      this.#painel = { d: true, b: true };
      this.#montarGeometria(aba);
      this.#rolagem.scrollTo(novo.dx * this.#zoom, novo.dy * this.#zoom);
    }
    this.#atualizarFaixa();
    this.#agendar();
    this.#registrarVista("Dividir janela", aba, antes);
  }

  /** Fica o que o painel de cima e da esquerda mostrava. */
  #juntarPaineis(aba: Aba): void {
    const d = aba.dividir;
    if (!d) return;
    aba.dividir = undefined;
    this.#painel = { d: true, b: true };
    this.#montarGeometria(aba);
    if (d.x) this.#rolagem.scrollLeft = d.sx * this.#zoom;
    if (d.y) this.#rolagem.scrollTop = d.sy * this.#zoom;
  }

  #arrasteDivisao: { x: boolean; y: boolean; px: number; py: number; antes: FotoVista } | null = null;

  /** A barra da divisão sob o ponteiro (no cruzamento, as duas). */
  #barraSob(e: PointerEvent | MouseEvent): { x: boolean; y: boolean } | null {
    const dv = this.#divisao;
    if (!dv) return null;
    const { px, py } = this.#pontoDe(e);
    if (px < 0 || py < 0 || px > this.#cw || py > this.#ch) return null;
    const meia = BARRA_DIVISAO / this.#zoom / 2;
    const folga = meia + (this.#dedo ? 10 : 1);
    const x = !!dv.x && Math.abs(px - (this.#lc + dv.x - meia)) <= folga;
    const y = !!dv.y && Math.abs(py - (this.#ac + dv.y - meia)) <= folga;
    return x || y ? { x, y } : null;
  }

  #moverDivisao(e: PointerEvent): void {
    const a = this.#arrasteDivisao;
    const aba = this.#aba;
    if (!a || !aba?.dividir) return;
    const { px, py } = this.#pontoDe(e);
    const d = { ...aba.dividir };
    if (a.x) d.x = Math.max(1, Math.min(px + a.px, this.#cw - this.#lc));
    if (a.y) d.y = Math.max(1, Math.min(py + a.py, this.#ch - this.#ac));
    aba.dividir = d;
    this.#montarGeometria(aba);
    this.#agendar();
  }

  /** Soltou a barra: encostada na borda, a divisão daquele sentido some. */
  #soltarDivisao(): void {
    const a = this.#arrasteDivisao;
    const aba = this.#aba;
    this.#arrasteDivisao = null;
    if (!a || !aba?.dividir) return;
    const d = { ...aba.dividir };
    const fora = (v: number, t: number): boolean => v < 16 || v > t - 24;
    if (a.x && fora(d.x, this.#cw - this.#lc)) d.x = 0;
    if (a.y && fora(d.y, this.#ch - this.#ac)) d.y = 0;
    if (!d.x && !d.y) this.#juntarPaineis(aba);
    else aba.dividir = d;
    this.#montarGeometria(aba);
    this.#atualizarFaixa();
    this.#agendar();
    this.#registrarVista("Dividir janela", aba, a.antes);
  }

  /** F6: passa para o próximo painel e deixa a célula ativa à vista nele. */
  #proximoPainel(): void {
    const dv = this.#divisao;
    if (!dv) return;
    const ordem = (dv.y ? [false, true] : [true]).flatMap((b) => (dv.x ? [false, true] : [true]).map((d) => ({ d, b })));
    const i = ordem.findIndex((p) => p.d === (this.#painel.d || !dv.x) && p.b === (this.#painel.b || !dv.y));
    this.#painel = ordem[(i + 1) % ordem.length]!;
    if (this.#sel) this.#garantirVisivel(this.#sel.l, this.#sel.c);
    this.#agendar();
  }

  /** Rodinha sobre um painel de cima ou da esquerda: rola só ele. */
  #rodinha(e: WheelEvent): void {
    if (this.#rtl && e.deltaX && !e.ctrlKey && !e.metaKey && !e.shiftKey && !this.#divisao) {
      // na área espelhada, o navegador rolaria de lado ao contrário
      e.preventDefault();
      const passo = e.deltaMode === 1 ? 20 : e.deltaMode === 2 ? 300 : 1;
      this.#rolagem.scrollBy(-e.deltaX * passo, e.deltaY * passo);
      return;
    }
    if (!this.#divisao || e.ctrlKey || e.metaKey) return;
    const p = this.#painelSob(e);
    if (p.d && p.b) return; // o navegador cuida
    e.preventDefault();
    const passo = e.deltaMode === 1 ? 20 : e.deltaMode === 2 ? 300 : 1;
    let [dx, dy] = [e.deltaX * passo * (this.#rtl ? -1 : 1), e.deltaY * passo];
    if (e.shiftKey && !dx) [dx, dy] = [dy, 0];
    this.#noPainel(p, () => {
      if (dx) this.#rolarX(this.#sx + dx / this.#zoom);
      if (dy) this.#rolarY(this.#sy + dy / this.#zoom);
    });
  }

  /** Dedo rolando um painel que não é o do navegador: última posição. */
  #dedoNoPainel: { x: number; y: number } | null = null;

  /** Zoom em que a seleção enche a tela (de 25% a 400%), já rolada até ela. */
  zoomNaSelecao(): void {
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    if (!aba || !r) return;
    this.#montarGeometria(aba);
    const { x, y } = this.#geo;
    const [c2, l2] = [Math.min(r.c2 + 1, x.length - 1), Math.min(r.l2 + 1, y.length - 1)];
    const [w, h] = [x[c2]! - x[Math.min(r.c1, c2)]!, y[l2]! - y[Math.min(r.l1, l2)]!];
    if (w <= 0 || h <= 0) return;
    this.definirZoom(Math.min(this.#rolagem.clientWidth / (w + this.#lc), this.#rolagem.clientHeight / (h + this.#ac)) * 0.98);
    const g = this.#geo;
    this.#rolarX(g.x[r.c1]! - this.#bordaX(g.x[Math.min(aba.congelarColunas, r.c1)]!));
    this.#rolarY(g.y[r.l1]! - this.#bordaY(g.y[Math.min(aba.congelarLinhas, r.l1)]!));
    this.#agendar();
  }

  #verPaginas = false;

  /** Exibir → Quebras de página: mostra onde cada página impressa começa, e apaga o que fica de fora. */
  alternarPaginas(): void {
    this.#verPaginas = !this.#verPaginas;
    this.#atualizarFaixa();
    this.#agendar();
  }

  get #mostrandoFormulas(): boolean {
    return / showFormulas="(1|true)"/.test(this.#aba?.preservado?.vista ?? "");
  }

  /** Fórmulas no lugar dos resultados (Ctrl+`). Fica guardado no arquivo, por aba, como no Excel. */
  alternarFormulas(): void {
    const aba = this.#aba;
    if (!aba || !this.#editavel) return;
    const antes = aba.preservado;
    const vista = (antes?.vista ?? "").replace(/ showFormulas="[^"]*"/, "") + (this.#mostrandoFormulas ? "" : ' showFormulas="1"');
    const depois = { ...antes, vista: vista || undefined };
    this.#executar({ rotulo: "Mostrar fórmulas", afetadas: [], fazer: () => void (aba.preservado = depois), desfazer: () => void (aba.preservado = antes) });
  }

  /** Cálculo manual: as fórmulas só são refeitas com F9 (`recalcularTudo`). Voltar ao automático já refaz. */
  definirCalculoManual(manual: boolean): void {
    const p = this.#planilha;
    if (!p || !this.#editavel || !!p.calculoManual === manual) return;
    if (manual) p.calculoManual = true;
    else delete p.calculoManual;
    this.#atualizarFaixa();
    this.#opcoes.aoAlterar?.();
    if (!manual) this.recalcularTudo();
  }

  /** F9: refaz todas as fórmulas. */
  recalcularTudo(): void {
    if (!this.#planilha) return;
    this.#confirmarEdicao();
    this.#gravarBarra();
    recalcular(this.#planilha, { regiao: this.#regiao });
    this.#aoRecalcular?.();
    this.#avaliador = null;
    this.#atualizarBarra();
    this.#agendar();
  }

  /** Inserir → Gráfico dinâmico: os dados da tabela dinâmica da aba; atualiza com ela. */
  inserirGraficoDinamico(tipo: TipoGrafico = "coluna"): Grafico | null {
    const aba = this.#aba;
    const p = this.#planilha;
    if (!aba || !p || !this.#editavel) return null;
    if (!aba.dinamica) {
      void this.#escolher("Gráfico dinâmico", "Crie uma tabela dinâmica primeiro (Inserir → Tabela dinâmica) e abra a aba dela.", ["OK"]);
      return null;
    }
    const res = calcularDinamica(p, aba.dinamica, this.#regiao);
    const series = res ? seriesDaDinamica(aba, res) : [];
    if (!series.length) {
      void this.#escolher("Gráfico dinâmico", "A tabela dinâmica desta aba não tem dados para o gráfico.", ["OK"]);
      return null;
    }
    const g: Grafico = { tipo, titulo: null, series, legenda: series.length > 1 ? "r" : null, empilhado: false, l: 1, c: aba.colunas + 1, dx: 0, dy: 0, largura: 480, altura: 288, dinamico: true };
    this.#porGrafico(aba, g);
    return g;
  }

  #circulos: Array<[number, number]> | null = null;

  #desenharCirculos(ctx: CanvasRenderingContext2D, fx: (c: number) => number, fy: (l: number) => number): void {
    if (!this.#circulos?.length) return;
    const { x, y } = this.#geo;
    ctx.save();
    ctx.beginPath();
    ctx.rect(this.#lc, this.#ac, this.#cw, this.#ch);
    ctx.clip();
    ctx.strokeStyle = "#E81123";
    ctx.lineWidth = 2;
    for (const [l, c] of this.#circulos) {
      if (l + 1 >= y.length || c + 1 >= x.length) continue;
      const [w, h] = [x[c + 1]! - x[c]!, y[l + 1]! - y[l]!];
      if (!w || !h) continue;
      ctx.beginPath();
      ctx.ellipse(fx(c) + w / 2, fy(l) + h / 2, w / 2 + 3, h / 2 + 2, 0, 0, Math.PI * 2);
      ctx.stroke();
    }
    ctx.restore();
  }

  #abrirFerramenta: ((f: Ferramenta) => void) | null = null;
  /** Quem mostra valores fora da grade (janela de inspeção) é avisado a cada mudança. */
  #aoRecalcular: (() => void) | null = null;

  /** Abre um comando com janela (Atingir meta, Inserir função, Consolidar, Filtro avançado…). */
  ferramenta(qual: Ferramenta): void {
    if (!this.#editavel || !this.#aba) return;
    if (qual !== "inserirFuncao" && qual !== "simbolo") {
      this.#confirmarEdicao();
      this.#gravarBarra();
    }
    const eu = this;
    this.#abrirFerramenta ??= criarFerramentas({
      get planilha() { return eu.#planilha; },
      get aba() { return eu.#aba; },
      get regiao() { return eu.#regiao; },
      get ativa() { return eu.#sel; },
      get selecao() { return eu.#intervaloUtil(); },
      executar: (c) => this.#executar(c),
      aplicar: (r, m) => this.#aplicar(r, m),
      trocarRegras: (r) => this.#trocarRegras("Gerenciar regras", r),
      avisar: (t, m) => void this.#escolher(t, m, ["OK"]),
      escolher: (t, m, b) => this.#escolher(t, m, b),
      get nomeDoArquivo() { return eu.#nomeDoArquivo.replace(/\.[^.\\/]*$/, ""); },
      salvarComo: (tipo, nome) => void this.salvarComo(tipo, nome),
      mostrar: (el) => {
        this.#raiz.append(el);
        el.querySelector<HTMLElement>("input:not([type=checkbox]), select, textarea, button")?.focus();
      },
      fechar: (el) => {
        el.remove();
        this.#rolagem.focus({ preventScroll: true });
      },
      selecionar: (is) => {
        const [primeiro, ...resto] = is;
        if (!primeiro) return;
        this.#outras = resto;
        this.#sel = { l: primeiro.l1, c: primeiro.c1 };
        this.#foco = { l: primeiro.l2, c: primeiro.c2 };
        this.#aoMudarSelecao();
      },
      tirarEdicao: () => {
        const campo = this.#editando ? this.#editor : this.#barraMexida ? this.#conteudo : null;
        if (!campo) return null;
        const r = { texto: campo.value, pos: campo.selectionStart ?? campo.value.length };
        this.#cancelarEdicao();
        this.#atualizarBarra();
        return r;
      },
      editar: (texto, pos) => {
        this.#iniciarEdicao(texto);
        if (pos !== undefined) this.#editor.setSelectionRange(pos, pos);
      },
      gravar: (texto) => {
        this.#iniciarEdicao(texto);
        this.#confirmarEdicao();
        this.#rolagem.focus({ preventScroll: true });
      },
      rastrearPrecedentes: () => this.rastrear("precedentes"),
      irPara: (aba, l, c) => {
        const i = this.#planilha?.abas.indexOf(aba) ?? -1;
        if (i < 0 || aba.oculta) return;
        if (i !== this.#abaAtual) this.#trocarAba(i);
        this.#irPara({ l, c }, false);
      },
      aoMudar: (f) => void (this.#aoRecalcular = f),
      circular: (celulas) => {
        this.#circulos = celulas.length ? celulas : null;
        this.#agendar();
      },
      inserirImagem: (png, nome, lado) => void this.inserirImagem(png, "image/png", nome, lado),
      inserirGrafico: (g) => this.#aba && this.#porGrafico(this.#aba, g),
      objetos: {
        lista: () => this.#listaDeObjetos(),
        marcar: (refs) => this.#marcarObjetos(refs),
        identificar: (refs, m) => this.#identificarObjetos(refs, m),
        alinhar: (como) => this.alinharObjetos(como),
      },
      formas: {
        selecionada: () => {
          const g = this.#graficoSel;
          return g?.tipo === "forma" && !g.forma.grupo && !g.forma.noGrupo ? { forma: g.forma, largura: g.largura, altura: g.altura } : null;
        },
        inserir: (w, alt, xml) => this.#inserirXml(w, alt, xml),
        trocar: (rotulo, f, t) => {
          const [aba, g] = [this.#aba, this.#graficoSel];
          if (!aba || g?.tipo !== "forma" || !this.#podeMexerNasFormas(aba)) return;
          const p = posicaoAbsoluta(aba, g);
          this.#trocarForma(rotulo, aba, g, (xml) => (t ? comPosicao(f(xml), aba, { ...p, ...t }) : f(xml)));
        },
        desenhar: (modo) => this.#ligarDesenho(modo),
      },
      atalhos: {
        atuais: () => this.#atalhos,
        trocar: (novos) => this.#mudarAtalhos(novos),
      },
      macros: {
        gravando: () => this.#gravador !== null,
        gravar: (m, relativas) => this.gravarMacro(m, relativas),
        pararDeGravar: () => this.pararDeGravar(),
        rodar: (nome) => this.rodarMacro(nome),
        trocar: (rotulo, lista, renomeada) => this.#trocarMacros(rotulo, lista, renomeada),
      },
      controles: {
        selecionado: () => (this.#graficoSel?.tipo === "controle" ? this.#graficoSel : null),
        inserir: (c) => this.inserirControle(c),
        trocar: (c, novo) => this.#trocarControle(c, novo),
      },
      modos: { adicionar: (n) => this.adicionarModoDeExibicao(n), mostrar: (id) => this.mostrarModoDeExibicao(id), excluir: (id) => this.excluirModoDeExibicao(id) },
      comentar: () => this.comentar(),
      trocarComentario: (aba, k, novo, rotulo) => {
        const i = this.#planilha?.abas.indexOf(aba) ?? -1;
        if (i < 0) return;
        if (i !== this.#abaAtual) this.#trocarAba(i);
        this.#trocarPorCelula("comentarios", k, novo, rotulo);
      },
      get dicionario() { return eu.#opcoes.dicionario; },
    });
    this.#abrirFerramenta(qual);
  }

  /** Copia a seleção (texto separado por tabulações, como o Excel). */
  async copiarSelecao(): Promise<void> {
    const texto = this.#textoDaSelecao();
    if (texto === null) return;
    this.#guardarCopia(texto);
    try {
      await copiarTexto(texto);
    } catch {
      /* sem permissão para copiar: nada a fazer */
    }
  }

  /** Seleção limitada à área usada (selecionar uma coluna inteira não gera 100 mil linhas de texto). */
  /** Todas as faixas da seleção (as do Ctrl + clique e a atual), cortadas na parte usada da aba. */
  #intervalosUteis(): Intervalo[] {
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    if (!aba || !r) return [];
    const cortar = (x: Intervalo): Intervalo => ({ ...x, l2: x.l2 >= LIM_LINHAS - 1 ? Math.max(aba.linhas - 1, x.l1) : x.l2, c2: x.c2 >= LIM_COLUNAS - 1 ? Math.max(aba.colunas - 1, x.c1) : x.c2 });
    return [...this.#outras.map(cortar), r];
  }

  /** Células de todas as faixas, sem repetir as que se sobrepõem. */
  #celulasDasFaixas(): Array<[number, number]> {
    const vistas = new Set<string>();
    const saida: Array<[number, number]> = [];
    for (const r of this.#intervalosUteis()) {
      for (const [l, c] of celulasDoIntervalo(r)) {
        const k = chave(l, c);
        if (vistas.has(k)) continue;
        vistas.add(k);
        saida.push([l, c]);
      }
    }
    return saida;
  }

  #intervaloUtil(): Intervalo | null {
    const aba = this.#aba;
    const r = this.#intervalo;
    if (!aba || !r) return null;
    return { ...r, l2: r.l2 >= LIM_LINHAS - 1 ? Math.max(aba.linhas - 1, r.l1) : r.l2, c2: r.c2 >= LIM_COLUNAS - 1 ? Math.max(aba.colunas - 1, r.c1) : r.c2 };
  }

  #textoDaSelecao(): string | null {
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    if (!aba || !r) return null;
    // célula só com minigráfico: sem nenhum texto, o navegador não teria o que colar
    return paraTSV(aba, r) || (copiarMinigraficos(aba.preservado?.sparklines, r).length ? "\n" : "");
  }

  // ------------------------------------------------------------ edição

  get #regiao() {
    return this.#opcoes.regiao ?? PT_BR;
  }

  /** A planilha em memória (com as edições). */
  get planilha(): Planilha | null {
    return this.#planilha;
  }

  /** Célula ativa e o intervalo selecionado (0-based), ou null se nada está selecionado. */
  /** `outras`: as faixas a mais da seleção múltipla (Ctrl + clique); vazio na seleção comum. */
  get selecao(): { ativa: Posicao; intervalo: Intervalo; outras: Intervalo[] } | null {
    const r = this.#intervalo;
    return r && this.#sel ? { ativa: { ...this.#sel }, intervalo: r, outras: this.#outras.map((x) => ({ ...x })) } : null;
  }

  get podeDesfazer(): boolean {
    return this.#historico.podeDesfazer;
  }

  get podeRefazer(): boolean {
    return this.#historico.podeRefazer;
  }

  #fotoDaVista(aba: Aba): FotoVista {
    return {
      larguras: new Map(aba.largurasColunas),
      alturas: new Map(aba.alturasLinhas),
      recolhidas: new Set(this.#colunasRecolhidas.get(aba)),
      congelar: [aba.congelarLinhas, aba.congelarColunas],
      dividir: aba.dividir,
    };
  }

  /**
   * Larguras, alturas e painéis já mudaram na tela: guarda a diferença no histórico e avisa `aoAlterar`.
   * Só na edição: quem está apenas vendo pode esticar uma coluna sem "alterar" o arquivo.
   */
  #registrarVista(rotulo: string, aba: Aba, antes: FotoVista): void {
    if (!this.#editavel) return;
    const depois = this.#fotoDaVista(aba);
    const larguras = diferencas(antes.larguras, depois.larguras);
    const alturas = diferencas(antes.alturas, depois.alturas);
    const congelou = antes.congelar.some((n, i) => n !== depois.congelar[i]) || antes.dividir?.x !== depois.dividir?.x || antes.dividir?.y !== depois.dividir?.y;
    if (!larguras.length && !alturas.length && !congelou) return;
    const aplicar = (foto: FotoVista): void => {
      const marcadas = this.#colunasRecolhidas.get(aba) ?? new Set<number>();
      for (const c of larguras) {
        repor(aba.largurasColunas, c, foto.larguras.get(c));
        if (foto.recolhidas.has(c)) marcadas.add(c);
        else marcadas.delete(c);
      }
      this.#colunasRecolhidas.set(aba, marcadas);
      for (const l of alturas) repor(aba.alturasLinhas, l, foto.alturas.get(l));
      if (congelou) {
        [aba.congelarLinhas, aba.congelarColunas] = foto.congelar;
        aba.dividir = foto.dividir;
      }
    };
    // o texto ainda não confirmado na barra de fórmulas não pode sumir por causa de um ajuste de largura
    const digitado = this.#barraMexida ? this.#conteudo.value : null;
    this.#executar({ rotulo, afetadas: [], fazer: () => aplicar(depois), desfazer: () => aplicar(antes) });
    if (digitado !== null) {
      this.#conteudo.value = digitado;
      this.#barraMexida = true;
    }
  }

  /** Aplica um comando, registra no histórico e redesenha. */
  #executar(c: Comando): void {
    if (!this.#protecaoPermite(c) || !this.#matrizPermite(c) || !this.#estruturaPermite(c)) {
      this.#barrado = true;
      return;
    }
    if (this.#gravador && !this.#gravador.dentro) this.#gravar([`# ${tr("não gravado")}: ${tr(c.rotulo)}`], () => {});
    this.#setas = [];
    this.#comAbas(() => {
      this.#historico.executar(c);
      return c;
    });
  }

  /** A estrutura da pasta deixa criar, renomear, mover, ocultar e excluir abas? Se não, avisa. */
  #estruturaLivre(): boolean {
    if (!estruturaProtegida(this.#planilha)) return true;
    void this.#escolher("Pasta protegida", "A estrutura da pasta de trabalho está protegida: não dá para criar, renomear, mover, ocultar nem excluir abas. Para isso, use Revisão → Proteger pasta e desproteja.", ["OK"]);
    return false;
  }

  /** Comandos que criam abas por outros caminhos (tabela dinâmica, resumo de cenários…): experimenta e volta atrás. */
  #estruturaPermite(c: Comando): boolean {
    const p = this.#planilha;
    if (!p || c.afetadas || !estruturaProtegida(p)) return true;
    const abas = (): string => p.abas.map((a) => `${a.nome}\u0001${a.oculta ?? ""}`).join("\0");
    const antes = abas();
    c.fazer();
    const mudou = abas() !== antes;
    c.desfazer();
    return !mudou || this.#estruturaLivre();
  }

  /** Revisão → Proteger pasta: trava (ou libera) a estrutura das abas, com senha opcional. */
  async alternarProtecaoDaPasta(): Promise<void> {
    const p = this.#planilha;
    if (!p || !this.#editavel) return;
    const trocar = (xml: string | undefined): void => {
      const antes = p.protecao;
      this.#executar({ rotulo: xml ? "Proteger pasta" : "Desproteger pasta", afetadas: [], fazer: () => void (p.protecao = xml), desfazer: () => void (p.protecao = antes) });
    };
    const prot = estruturaProtegida(p);
    if (prot) {
      if (prot.temSenha) {
        const senha = await this.#perguntar("Senha para desproteger a pasta de trabalho:", "", false, true);
        if (senha === null) return;
        if (!(await senhaDaPastaConfere(p, senha))) {
          void this.#escolher("Desproteger pasta", "A senha fornecida não está correta. Verifique se a tecla CAPS LOCK está desativada e use as letras maiúsculas e minúsculas corretas.", ["OK"]);
          return;
        }
      }
      trocar(undefined);
      void this.#escolher("Proteger pasta", "A estrutura da pasta está liberada: dá para criar, renomear, mover, ocultar e excluir abas.", ["OK"]);
      return;
    }
    const senha = await this.#perguntar("Senha para desproteger a pasta (opcional). Ninguém poderá criar, renomear, mover, ocultar ou excluir abas:", "", false, true);
    if (senha === null) return;
    if (senha) {
      const conf = await this.#perguntar("Digite a senha de novo:", "", false, true);
      if (conf === null) return;
      if (conf !== senha) {
        void this.#escolher("Proteger pasta", "A senha de confirmação não é idêntica.", ["OK"]);
        return;
      }
    }
    trocar(await xmlProtecaoDaPasta(senha));
    this.#historico.limpar(); // sem isto, Ctrl+Z tiraria a proteção sem a senha
  }

  // ---- intervalos editáveis na aba protegida

  /** Os intervalos que a pessoa já abriu com a senha (o XML de cada um). */
  readonly #abertos = new Set<string>();

  /** null: pode mudar. Senão, os intervalos com senha que liberariam a célula (nenhum = bloqueada de vez). */
  #travaDaCelula(aba: Aba, l: number, c: number, lista = intervalosEditaveis(aba)): IntervaloEditavel[] | null {
    if (!celulaBloqueada(this.#planilha!, aba, l, c)) return null;
    const dela = lista.length ? intervalosDaCelula(lista, l, c) : [];
    return dela.some((i) => !i.temSenha || this.#abertos.has(i.xml)) ? null : dela;
  }

  /** Pede a senha do intervalo; depois de acertar, continua o que a pessoa ia fazer. */
  async #abrirIntervalo(i: IntervaloEditavel, continuar: () => void): Promise<void> {
    const senha = await this.#perguntar(`${tr("Senha para editar o intervalo")} ${i.nome}:`, "", false, true);
    if (senha === null) return;
    if (!(await senhaDoIntervaloConfere(i, senha))) {
      void this.#escolher("Intervalo protegido", "A senha fornecida não está correta. Verifique se a tecla CAPS LOCK está desativada e use as letras maiúsculas e minúsculas corretas.", ["OK"]);
      return;
    }
    this.#abertos.add(i.xml);
    continuar();
  }

  // ---- nova janela: a mesma planilha em dois lugares ao mesmo tempo

  /** As outras janelas da mesma planilha (a principal conhece a segunda, e a segunda, a principal). */
  #janelas: VisualizadorPlanilha[] = [];
  #mostrada: Aba | null = null;
  #segunda: { v: VisualizadorPlanilha; el: HTMLElement } | null = null;

  /** Abre a mesma planilha numa segunda janela, ao lado (ou embaixo, na tela estreita). As duas editam o mesmo arquivo. */
  novaJanela(): VisualizadorPlanilha | null {
    const p = this.#planilha;
    if (!p || this.#segunda) return this.#segunda?.v ?? null;
    this.#confirmarEdicao();
    this.#gravarBarra();
    if (!this.#linhaDaArea) {
      // tirar a grade do lugar zera a rolagem: guarda e repõe
      const { scrollLeft, scrollTop } = this.#rolagem;
      this.#linhaDaArea = document.createElement("div");
      Object.assign(this.#linhaDaArea.style, { display: "flex", flex: "1", minHeight: "0" });
      this.#area.replaceWith(this.#linhaDaArea);
      this.#area.style.minWidth = "0";
      this.#linhaDaArea.append(this.#area);
      this.#rolagem.scrollTo(scrollLeft, scrollTop);
    }
    const el = document.createElement("section");
    el.setAttribute("aria-label", tr("Segunda janela"));
    Object.assign(el.style, { display: "flex", flexDirection: "column", flex: "1", minWidth: "0", minHeight: "0", borderLeft: `3px solid ${v("borda")}` });
    const topo = document.createElement("div");
    Object.assign(topo.style, { display: "flex", alignItems: "center", padding: "2px 8px", background: v("barraBg"), color: v("barraTexto"), borderBottom: `1px solid ${v("borda")}` });
    const titulo = document.createElement("span");
    titulo.textContent = `${this.#nomeDoArquivo} — 2`;
    Object.assign(titulo.style, { flex: "1", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" });
    const fechar = document.createElement("button");
    fechar.type = "button";
    fechar.textContent = "✕";
    fechar.setAttribute("aria-label", tr("Fechar a segunda janela"));
    Object.assign(fechar.style, { border: "none", background: "transparent", color: "inherit", cursor: "pointer", font: "inherit", padding: "2px 6px" });
    fechar.addEventListener("click", () => this.fecharNovaJanela());
    topo.append(titulo, fechar);
    const corpo = document.createElement("div");
    Object.assign(corpo.style, { flex: "1", minHeight: "0" });
    el.append(topo, corpo);
    this.#linhaDaArea.style.flexDirection = this.#compacto ? "column" : "row";
    this.#area.after(el);
    const { assistente: _a, colaboracao: _c, versoes: _v, ...resto } = this.#opcoes;
    const outra = new VisualizadorPlanilha(corpo, { ...resto, faixa: false, carregando: false, editavel: this.#editavel, tema: this.#nomeTema, idioma: idiomaAtual(), atalhos: this.#atalhos, aoMudarAtalhos: (novos) => this.#mudarAtalhos(novos) });
    outra.#nomeAberto = this.#nomeAberto;
    outra.#historico = this.#historico;
    outra.#planilha = p;
    outra.#janelas = [this];
    this.#janelas = [outra];
    this.#segunda = { v: outra, el };
    outra.#montarAbas();
    outra.#trocarAba(this.#abaAtual);
    outra.definirZoom(this.#zoom);
    this.#agendar();
    return outra;
  }

  fecharNovaJanela(): void {
    const s = this.#segunda;
    if (!s) return;
    s.v.#confirmarEdicao();
    s.v.#gravarBarra();
    this.#segunda = null;
    this.#janelas = [];
    s.v.#janelas = [];
    s.v.destruir();
    s.el.remove();
    this.#rolagem.focus({ preventScroll: true });
    this.#agendar();
  }

  /** Outra janela mudou a planilha: conta para quem precisa e redesenha (o cálculo já foi feito lá). */
  #refletir(mudadas?: Array<{ aba: Aba; chaves: string[] }>): void {
    this.#contarMudanca(mudadas);
    this.#avaliador = null;
    const aba = this.#mostrada;
    if (aba !== this.#aba || aba?.oculta || this.#assinaturaDasAbas() !== this.#abasNaBarra) this.#sincronizarAbas(aba);
    if (this.#aba) this.#montarGeometria(this.#aba);
    if (this.#graficoSel?.tipo === "forma") this.#graficoSel = null; // o XML das formas é outro
    this.#marcadas = [];
    this.#pintarAbas();
    this.#aoRecalcular?.();
    if (!this.#editando && !this.#barraMexida) this.#atualizarBarra();
    this.#agendar();
  }

  #abasNaBarra = "";
  #assinaturaDasAbas(): string {
    return (this.#planilha?.abas ?? []).map((a) => `${a.nome}${a.oculta ? "\u0001" : ""}`).join("\0");
  }

  /** Executa algo que pode mexer nas abas e mantém a tela na aba certa. */
  #comAbas(acao: () => Comando | boolean | null): void {
    const mostrada = this.#aba;
    const assinatura = (): string | undefined => this.#planilha?.abas.map((a) => `${a.nome}${a.oculta ? "\u0001" : ""}`).join("\0");
    const antes = assinatura();
    const feito = acao();
    if (!feito) return;
    const mudouAbas = assinatura() !== antes;
    if (mudouAbas) this.#sincronizarAbas(mostrada);
    // comando que só mexe em células diz quais: recalcula só o que depende delas
    this.#aposMudanca(!mudouAbas && typeof feito === "object" ? feito.afetadas : undefined);
  }

  /** Tempo real e histórico de versões ficam sabendo da mudança. */
  #contarMudanca(mudadas?: Array<{ aba: Aba; chaves: string[] }>): void {
    this.#contarAosOutros(mudadas);
    if (this.#opcoes.versoes) {
      this.#mudouDesdeVersao = true;
      if (Date.now() - this.#ultimaVersao >= this.#configVersoes().minutos * 60_000) void this.#guardarVersao("Automática");
    }
  }

  #aposMudanca(mudadas?: Array<{ aba: Aba; chaves: string[] }>): void {
    this.#avaliador = null;
    this.#contarMudanca(mudadas);
    if (this.#aba?.dinamica?.segmentacoes?.length || this.#aba?.tabelas?.some((t) => t.segmentacoes) || this.#painelSegmentacao) queueMicrotask(() => this.#atualizarSegmentacoes());
    const aba = this.#aba;
    // no cálculo manual só as fórmulas novas (sem valor) são calculadas; as outras esperam o F9
    if (this.#planilha?.calculoManual) recalcular(this.#planilha, { regiao: this.#regiao, somenteSemValor: true });
    else if (this.#planilha) recalcular(this.#planilha, { regiao: this.#regiao, ...(mudadas ? { mudadas } : {}) });
    // dado corrigido perde o círculo; errado ganha
    if (this.#circulos && this.#planilha && aba) this.#circulos = celulasInvalidas(this.#planilha, this.#abaAtual, this.#regiao);
    if (aba && (this.#graficoSel?.tipo === "forma" || this.#marcadas.length)) {
      // o XML das formas é outro: a seleção passa para a leitura nova, se for a mesma forma
      const lista = this.#formasDa(aba);
      const nova = (o: Objeto): Objeto | null => (o.tipo !== "forma" || lista === o.irmas ? o : lista.length === o.irmas.length ? (lista[o.irmas.indexOf(o)] ?? null) : null);
      if (this.#graficoSel) this.#graficoSel = nova(this.#graficoSel);
      const visiveis = this.#objetosDe(aba);
      this.#marcadas = this.#marcadas.flatMap((o) => nova(o) ?? []).filter((o) => visiveis.includes(o));
      if (this.#graficoSel && !visiveis.includes(this.#graficoSel)) this.#graficoSel = null;
    }
    if (aba) this.#montarGeometria(aba);
    this.#pintarAbas();
    this.#aoRecalcular?.();
    for (const j of this.#janelas) j.#refletir(mudadas);
    this.#atualizarBarra();
    this.#agendar();
    this.#opcoes.aoAlterar?.();
  }

  // ---- proteção da aba

  /** Comandos que não mexem no conteúdo da aba: valem mesmo com ela protegida. */
  static readonly #LIVRES = new Set(["Renomear aba", "Nova aba", "Mover aba", "Excluir aba", "Duplicar aba", "Congelar painéis", "Linhas de grade", "Cabeçalhos", "Barra de fórmulas", "Tema escuro", "Imprimir", "Configurar página", "Cabeçalho e rodapé", "Definir nome", "Renomear nome", "Excluir nome", "Proteger planilha", "Desproteger planilha", "Nível", "Quebra de página", "Mostrar fórmulas", "Criar nomes da seleção", "Ocultar aba", "Reexibir aba", "Proteger pasta", "Desproteger pasta", "Modo de exibição novo", "Excluir modo de exibição", "Nova macro", "Editar macro", "Excluir macro", "Gravar macro", "Mexer no controle"]);
  /** Comandos que chegam depois de a mudança já estar na tela (arrastar). */
  static readonly #AO_VIVO = new Set(["Largura da coluna", "Altura da linha", "Mover gráfico", "Redimensionar gráfico", "Mover forma", "Redimensionar forma"]);
  static readonly #PRECISA: Record<string, Permissao> = {
    "Inserir linhas": "insertRows", "Excluir linhas": "deleteRows", "Inserir colunas": "insertColumns", "Excluir colunas": "deleteColumns",
    "Largura da coluna": "formatColumns", "Ajustar colunas": "formatColumns", "Ajustar coluna": "formatColumns",
    "Altura da linha": "formatRows", "Ajustar linhas": "formatRows", "Ajustar linha": "formatRows",
    Ocultar: "formatRows", Reexibir: "formatRows", Filtrar: "autoFilter", Filtro: "autoFilter", Classificar: "sort",
    "Mover gráfico": "objects", "Redimensionar gráfico": "objects", "Editar gráfico": "objects", "Excluir gráfico": "objects", "Excluir imagem": "objects", "Inserir imagem": "objects", "Inserir gráfico": "objects",
    "Inserir forma": "objects", "Mover forma": "objects", "Redimensionar forma": "objects", "Editar forma": "objects", "WordArt": "objects", "Equação": "objects", "Excluir forma": "objects", "Ordem da forma": "objects", "Alinhar objetos": "objects", "Texto alternativo": "objects", "Ocultar objeto": "objects", "Mostrar objeto": "objects",
    "Inserir controle": "objects", "Formatar controle": "objects", "Excluir controle": "objects",
  };

  /** Barra o comando se a aba está protegida e ele mexe no que a proteção trava. Avisa como o Excel. */
  #protecaoPermite(c: Comando): boolean {
    const aba = this.#aba;
    const p = this.#planilha;
    const prot = protecaoDa(aba);
    if (!prot || !aba || !p || VisualizadorPlanilha.#LIVRES.has(c.rotulo)) return true;
    let ok: boolean;
    let comSenha: IntervaloEditavel | undefined;
    const precisa = VisualizadorPlanilha.#PRECISA[c.rotulo];
    if (c.afetadas?.some((a) => a.chaves.length) && c.rotulo !== "Classificar") {
      // células: só as liberadas (Formatar células → Proteção), ou só formato quando formatar é permitido
      const lista = intervalosEditaveis(aba);
      const soFormato = !!c.soEstilo && prot.permite.has("formatCells");
      let bloqueada = false;
      for (const a of soFormato ? [] : c.afetadas) {
        if (a.aba !== aba) continue;
        for (const k of a.chaves) {
          const v = k.indexOf(",");
          const trava = this.#travaDaCelula(aba, +k.slice(0, v), +k.slice(v + 1), lista);
          if (!trava) continue;
          if (trava[0]) comSenha ??= trava[0];
          else bloqueada = true;
        }
      }
      ok = !bloqueada && !comSenha;
      if (bloqueada) comSenha = undefined;
    } else ok = precisa ? prot.permite.has(precisa) : false;
    if (!ok) {
      // arrastar (largura, altura, gráfico) já mudou a tela antes do comando chegar aqui: volta como estava
      if (VisualizadorPlanilha.#AO_VIVO.has(c.rotulo)) {
        c.desfazer();
        this.#montarGeometria(aba);
        this.#agendar();
      }
      if (comSenha) void this.#abrirIntervalo(comSenha, () => this.#executar(c));
      else this.#avisarProtegida();
    }
    return ok;
  }

  /** Como o Excel: não deixa mexer só em parte de uma fórmula matricial (colar, preencher, classificar...). */
  #matrizPermite(c: Comando): boolean {
    if (!c.afetadas?.length || c.rotulo === "Fórmula matricial") return true;
    for (const { aba, chaves } of c.afetadas) {
      const p = this.#planilha!;
      if (aba.tabelasDeDados && !c.soEstilo) {
        for (const k of chaves) {
          const v = k.indexOf(",");
          const t = tabelaDeDadosEm(p, aba, +k.slice(0, v), +k.slice(v + 1));
          if (!t) continue;
          void this.#escolher("Tabela de dados", "Estes resultados são refeitos pela tabela de dados e não podem ser mudados à mão.", ["Excluir tabela de dados", "Cancelar"]).then((r) => {
            if (r === "Excluir tabela de dados" && aba.tabelasDeDados?.includes(t)) this.#executar(excluirTabelaDeDados(p, aba, t));
          });
          return false;
        }
      }
      const tocadas = new Set(chaves);
      for (const k of chaves) {
        const v = k.indexOf(",");
        const m = matrizDaCelula(aba, +k.slice(0, v), +k.slice(v + 1));
        if (!m || m.filas * m.cols < 2) continue;
        for (let l = m.l; l < m.l + m.filas; l++) {
          for (let cc = m.c; cc < m.c + m.cols; cc++) {
            if (tocadas.has(chave(l, cc))) continue;
            void this.#escolher("Fórmula matricial", "Não é possível alterar só parte de uma matriz. Selecione a matriz inteira.", ["OK"]);
            return false;
          }
        }
      }
    }
    return true;
  }

  #avisarProtegida(): void {
    void this.#escolher("Planilha protegida", "A célula ou o gráfico que você está tentando alterar está em uma planilha protegida. Para fazer alterações, desproteja a planilha (Layout → Desproteger planilha). Pode ser preciso digitar uma senha.", ["OK"]);
  }

  /** Layout → Proteger / Desproteger planilha. */
  async alternarProtecao(): Promise<void> {
    const aba = this.#aba;
    if (!this.#editavel || !aba) return;
    const prot = protecaoDa(aba);
    const trocar = (xml: string | undefined, rotulo: string): void => {
      const antes = aba.preservado;
      const depois = { ...(antes ?? {}), protecao: xml };
      this.#executar({ rotulo, afetadas: [], fazer: () => (aba.preservado = depois), desfazer: () => (aba.preservado = antes) });
      this.#atualizarFaixa();
    };
    if (prot) {
      if (prot.temSenha) {
        const senha = await this.#perguntar("Senha para desproteger a planilha:", "", false, true);
        if (senha === null) return;
        if (!(await senhaConfere(aba, senha))) {
          void this.#escolher("Desproteger planilha", "A senha fornecida não está correta. Verifique se a tecla CAPS LOCK está desativada e use as letras maiúsculas e minúsculas corretas.", ["OK"]);
          return;
        }
      }
      trocar(undefined, "Desproteger planilha");
      return;
    }
    const senha = await this.#perguntar("Senha para desproteger (opcional). Só as células liberadas em Layout → Bloquear célula continuarão editáveis:", "", false, true);
    if (senha === null) return;
    if (senha) {
      const conf = await this.#perguntar("Digite a senha de novo:", "", false, true);
      if (conf === null) return;
      if (conf !== senha) {
        void this.#escolher("Proteger planilha", "A senha de confirmação não é idêntica.", ["OK"]);
        return;
      }
    }
    trocar(await xmlProtecao(senha), "Proteger planilha");
    // sem isto, Ctrl+Z tiraria a proteção (ou desfaria edições antigas) sem a senha
    this.#historico.limpar();
  }

  /** A aba ativa está protegida? (a faixa troca o rótulo do botão) */
  get protegida(): boolean {
    return !!protecaoDa(this.#aba);
  }

  /** Muda células e, junto (um Ctrl+Z só), os minigráficos da aba, se `minis` vier. */
  #aplicar(rotulo: string, mudancas: Mudanca[], minis?: { aba: Aba; sparklines: Preservado["sparklines"] } | null): void {
    if (!minis) {
      if (mudancas.length) this.#executar(comandoCelulas(rotulo, mudancas));
      return;
    }
    const cmd = comandoCelulas(rotulo, mudancas);
    const { aba } = minis;
    const antes = aba.preservado;
    const depois: Preservado = { ...antes, sparklines: minis.sparklines };
    if (!depois.sparklines?.length) delete depois.sparklines;
    this.#executar({
      ...cmd,
      soEstilo: false,
      fazer: () => {
        cmd.fazer();
        aba.preservado = depois;
      },
      desfazer: () => {
        cmd.desfazer();
        if (antes) aba.preservado = antes;
        else delete aba.preservado;
      },
    });
  }

  /** Mais que isto de uma vez travaria a tela e o arquivo. */
  static readonly #MAX_MINIGRAFICOS = 10_000;

  /** Os minigráficos da aba com as cópias no lugar; null = nada a copiar. */
  #comMinigraficos(aba: Aba, destinos: DestinoDeMinigrafico[], limpar: Intervalo, o: Parameters<typeof comCopias>[3]): { aba: Aba; sparklines: Preservado["sparklines"] } | null {
    if (!destinos.length) return null;
    if (destinos.length > VisualizadorPlanilha.#MAX_MINIGRAFICOS) {
      void this.#escolher("Minigráficos", "São minigráficos demais de uma vez (o limite é 10.000). As células foram copiadas sem eles.", ["OK"]);
      return null;
    }
    return { aba, sparklines: comCopias(aba.preservado?.sparklines, destinos, limpar, o) };
  }

  /** Preencher: os minigráficos de `origem` se repetem por `area`, no mesmo grupo. */
  #minigraficosPreenchidos(aba: Aba, origem: Intervalo, area: Intervalo): { aba: Aba; sparklines: Preservado["sparklines"] } | null {
    const nl = origem.l2 - origem.l1 + 1;
    const nc = origem.c2 - origem.c1 + 1;
    const destinos: DestinoDeMinigrafico[] = [];
    for (const de of copiarMinigraficos(aba.preservado?.sparklines, origem)) {
      // a primeira célula da área que repete esta, e dali de tanto em tanto
      const l0 = area.l1 + ((((de.l - area.l1) % nl) + nl) % nl);
      const c0 = area.c1 + ((((de.c - area.c1) % nc) + nc) % nc);
      for (let l = l0; l <= area.l2; l += nl) for (let c = c0; c <= area.c2 && destinos.length <= VisualizadorPlanilha.#MAX_MINIGRAFICOS; c += nc) destinos.push({ de, l, c });
    }
    return this.#comMinigraficos(aba, destinos, area, { mesmoGrupo: true });
  }

  /** Colar: os minigráficos copiados junto com as células, a partir de `alvo` (uma célula só se repete por ele). */
  #minigraficosColados(aba: Aba, copia: { dados: CopiaInterna; minis: MinigraficoCopiado[]; cortada: boolean }, alvo: Intervalo, transpor = false): { aba: Aba; sparklines: Preservado["sparklines"] } | null {
    const { l1, c1, celulas } = copia.dados;
    const alto = celulas.length;
    const largo = celulas[0]?.length ?? 0;
    const [nl, nc] = transpor ? [largo, alto] : [alto, largo];
    const area = nl === 1 && nc === 1 ? alvo : { l1: alvo.l1, c1: alvo.c1, l2: alvo.l1 + nl - 1, c2: alvo.c1 + nc - 1 };
    const destinos: DestinoDeMinigrafico[] = [];
    for (const de of copia.minis) {
      const [dl, dc] = transpor ? [de.c - c1, de.l - l1] : [de.l - l1, de.c - c1];
      for (let l = area.l1 + dl; l <= Math.min(area.l2, LIM_LINHAS_EXCEL); l += nl) for (let c = area.c1 + dc; c <= Math.min(area.c2, LIM_COLUNAS_EXCEL) && destinos.length <= VisualizadorPlanilha.#MAX_MINIGRAFICOS; c += nc) destinos.push({ de, l, c });
    }
    // recortar é mover: os dados continuam os mesmos
    return this.#comMinigraficos(aba, destinos, area, { andar: !copia.cortada });
  }

  #configVersoes(): { chave: string; minutos: number; maximo: number } {
    const o = typeof this.#opcoes.versoes === "object" ? this.#opcoes.versoes : {};
    return { chave: o.chave ?? this.#nomeDoArquivo, minutos: Math.max(1, o.minutos ?? 5), maximo: Math.max(1, o.maximo ?? 30) };
  }

  #armazem(): ArmazemVersoes | null {
    const o = this.#opcoes.versoes;
    if (!o) return null;
    if (!this.#armazemVersoes) {
      if (typeof o === "object" && o.armazem) this.#armazemVersoes = o.armazem;
      else if (typeof indexedDB !== "undefined") this.#armazemVersoes = new ArmazemIndexedDB();
    }
    return this.#armazemVersoes;
  }

  /** Guarda uma versão agora (se mudou algo desde a última, ou se `sempre`). */
  async #guardarVersao(rotulo: string, sempre = false): Promise<void> {
    const a = this.#armazem();
    const p = this.#planilha;
    if (!a || !p || (!this.#mudouDesdeVersao && !sempre)) return;
    this.#mudouDesdeVersao = false;
    this.#ultimaVersao = Date.now();
    const { chave, maximo } = this.#configVersoes();
    try {
      await a.gravar(chave, escreverXlsx(p), rotulo);
      await podar(a, chave, maximo);
    } catch {
      // sem espaço ou sem permissão: o trabalho continua; só não fica a cópia
    }
  }

  /** Revisão → Histórico de versões: escolhe uma cópia guardada e volta a ela (a de agora também fica guardada). */
  async historicoDeVersoes(): Promise<void> {
    const a = this.#armazem();
    if (!a || !this.#planilha) return;
    await this.#guardarVersao("Automática");
    const { chave } = this.#configVersoes();
    const lista = await a.listar(chave);
    if (!lista.length) {
      void this.#escolher("Histórico de versões", "Ainda não há versões guardadas deste arquivo. Elas são guardadas de tempos em tempos e ao salvar.", ["OK"]);
      return;
    }
    const rotulos = lista.slice(0, 20).map((v) => `${quandoEmTexto(v.quando)} — ${v.rotulo}`);
    const qual = await this.#escolher("Histórico de versões", "Qual versão você quer abrir? A planilha de agora também fica guardada.", [...rotulos, "Cancelar"]);
    const v = lista[rotulos.indexOf(qual ?? "")];
    if (!v) return;
    const bytes = await a.ler(chave, v.id);
    if (!bytes) return;
    await this.#guardarVersao("Antes de restaurar", true);
    // o mesmo nome: a chave do histórico e o formato de salvar continuam os de antes
    await this.abrir(bytes, this.#nomeDoArquivo);
  }

  // ---- edição em tempo real

  #iniciarColaboracao(cfg: NonNullable<OpcoesVisualizador["colaboracao"]>): void {
    cfg.canal.aoReceber((m) => this.#receber(m));
    // o "olá" vai quando a planilha daqui abrir (definirPlanilha): antes disso, abrir o arquivo apagaria o que veio dos outros
    window.addEventListener("pagehide", () => cfg.canal.enviar({ tipo: "tchau", de: this.#idSessao }));
  }

  /** Quem está na planilha agora (sem você). */
  get pessoasNaPlanilha(): Array<{ nome: string; cor: string }> {
    return [...this.#outrosNaPlanilha.values()].map(({ nome, cor }) => ({ nome, cor }));
  }

  #receber(m: MensagemColaboracao): void {
    const cfg = this.#opcoes.colaboracao;
    if (!cfg || m.de === this.#idSessao) return;
    switch (m.tipo) {
      case "ola":
        this.#outrosNaPlanilha.set(m.de, { nome: m.nome, cor: m.cor, aba: "", l: -1, c: -1 });
        // quem já tinha a planilha antes conta como sincronizado (a pasta dele é a da sala)
        if (this.#planilha) this.#sincronizado = true;
        // quem chegou recebe a planilha de agora e o meu lugar
        if (this.#planilha) cfg.canal.enviar({ tipo: "pasta", de: this.#idSessao, para: m.de, bytes: escreverXlsx(this.#planilha) });
        this.#ultimoCursor = "";
        this.#enviarCursor(true);
        break;
      case "pasta":
        if (m.para && (m.para !== this.#idSessao || this.#sincronizado)) break;
        this.#sincronizado = true;
        this.#comoRemoto(() => {
          const aba = this.#aba?.nome;
          this.definirPlanilha(lerXlsx(m.bytes));
          const i = this.#planilha?.abas.findIndex((a) => a.nome === aba) ?? -1;
          if (i >= 0 && i !== this.#abaAtual) this.#trocarAba(i);
        });
        break;
      case "celulas": {
        const p = this.#planilha;
        const aba = p?.abas.find((a) => a.nome === m.aba);
        if (!p || !aba) break;
        const chaves: string[] = [];
        for (const { l, c, cel } of m.celulas) {
          const k = chave(l, c);
          chaves.push(k);
          if (!cel) aba.celulas.delete(k);
          else aba.celulas.set(k, { valor: cel.valor, texto: "", estilo: estiloLocal(p, cel.estilo), ...(cel.formula !== undefined ? { formula: cel.formula } : {}), ...(cel.erro ? { erro: true } : {}) });
          aba.linhas = Math.max(aba.linhas, l + 1);
          aba.colunas = Math.max(aba.colunas, c + 1);
        }
        this.#comoRemoto(() => this.#aposMudanca([{ aba, chaves }]));
        break;
      }
      case "cursor":
        this.#outrosNaPlanilha.set(m.de, { nome: m.nome, cor: m.cor, aba: m.aba, l: m.l, c: m.c });
        this.#agendar();
        break;
      case "tchau":
        this.#outrosNaPlanilha.delete(m.de);
        this.#agendar();
        break;
    }
  }

  #comoRemoto(f: () => void): void {
    this.#aplicandoRemoto = true;
    try {
      f();
    } finally {
      this.#aplicandoRemoto = false;
    }
  }

  /** Depois de uma mudança daqui: as células mudadas vão aos outros; mudança de estrutura manda a planilha inteira. */
  #contarAosOutros(mudadas?: Array<{ aba: Aba; chaves: string[] }>): void {
    const cfg = this.#opcoes.colaboracao;
    const p = this.#planilha;
    if (!cfg || !p || this.#aplicandoRemoto) return;
    // sem lista de células (estrutura, formas, página…): vai a planilha inteira
    if (!mudadas || !mudadas.some((x) => x.chaves.length)) {
      cfg.canal.enviar({ tipo: "pasta", de: this.#idSessao, bytes: escreverXlsx(p) });
      return;
    }
    for (const { aba, chaves } of mudadas) {
      const celulas = chaves.map((k) => {
        const [l, c] = k.split(",").map(Number) as [number, number];
        return { l, c, cel: paraRede(p, aba.celulas.get(k)) };
      });
      if (celulas.length) cfg.canal.enviar({ tipo: "celulas", de: this.#idSessao, aba: aba.nome, celulas });
    }
  }

  /** Onde estou: vai a cada mudança de célula; com `sempre`, mesmo sem célula escolhida (para quem acabou de chegar me ver). */
  #enviarCursor(sempre = false): void {
    const cfg = this.#opcoes.colaboracao;
    const aba = this.#aba;
    const sel = this.#sel ?? (sempre ? { l: -1, c: -1 } : null);
    if (!cfg || !aba || !sel) return;
    const k = `${aba.nome}|${sel.l}|${sel.c}`;
    if (k === this.#ultimoCursor) return;
    this.#ultimoCursor = k;
    cfg.canal.enviar({ tipo: "cursor", de: this.#idSessao, nome: cfg.nome, cor: cfg.cor ?? corDaPessoa(cfg.nome), aba: aba.nome, l: sel.l, c: sel.c });
  }

  /** A célula onde cada outra pessoa está, com a cor e o nome dela (como no Excel 365). */
  #desenharOutros(ctx: CanvasRenderingContext2D, aba: Aba, fx: (c: number) => number, fy: (l: number) => number): void {
    if (!this.#outrosNaPlanilha.size) return;
    const { x, y } = this.#geo;
    ctx.save();
    ctx.beginPath();
    ctx.rect(this.#lc, this.#ac, this.#cw, this.#ch);
    ctx.clip();
    for (const o of this.#outrosNaPlanilha.values()) {
      if (o.aba !== aba.nome || o.l < 0 || o.c >= x.length - 1 || o.l >= y.length - 1) continue;
      const rx = fx(o.c);
      const ry = fy(o.l);
      const rw = x[o.c + 1]! - x[o.c]!;
      const rh = y[o.l + 1]! - y[o.l]!;
      ctx.strokeStyle = o.cor;
      ctx.lineWidth = 2;
      ctx.strokeRect(rx + 1, ry + 1, rw - 2, rh - 2);
      ctx.font = "11px system-ui, sans-serif";
      const tw = ctx.measureText(o.nome).width + 8;
      ctx.fillStyle = o.cor;
      ctx.fillRect(rx + rw - 2, ry - 14, tw, 14);
      ctx.fillStyle = "#FFFFFF";
      ctx.textBaseline = "middle";
      ctx.textAlign = "left";
      ctx.fillText(o.nome, rx + rw + 2, ry - 7);
    }
    ctx.restore();
  }

  /** Abre ou fecha o painel do assistente de IA (só com a opção `assistente`). */
  alternarAssistente(abrir?: boolean): void {
    const cfg = this.#opcoes.assistente;
    if (!cfg || !this.#linhaDaArea) return;
    if (!this.#painelAssistente) {
      this.#painelAssistente = criarPainelAssistente(cfg, () => this.sessao(), () => this.alternarAssistente(false));
      this.#painelAssistente.hidden = true;
      this.#linhaDaArea.append(this.#painelAssistente);
    }
    const mostrar = abrir ?? this.#painelAssistente.hidden;
    this.#painelAssistente.hidden = !mostrar;
    this.#painelAssistente.style.display = mostrar ? "flex" : "none";
    if (mostrar) this.#painelAssistente.querySelector("textarea")?.focus();
    else this.#rolagem.focus({ preventScroll: true });
  }

  /**
   * Comandos sem tela (os do `u2-sheet` e do servidor MCP) sobre a planilha aberta: o que mudam aparece
   * na hora e entra no Ctrl+Z. null sem planilha ou sem edição.
   */
  sessao(): SessaoPlanilha | null {
    const p = this.#planilha;
    if (!p || !this.#editavel) return null;
    return new SessaoPlanilha(p, this.#regiao, { executar: (c) => this.#executar(c), desfazer: () => this.desfazer(), refazer: () => this.refazer() });
  }

  desfazer(): void {
    if (!this.#editavel) return;
    this.#cancelarEdicao();
    // gravando: o que foi desfeito sai da macro
    if (this.#gravador?.marcas.length) this.#gravador.linhas.length = this.#gravador.marcas.pop()!;
    this.#comAbas(() => this.#historico.desfazer());
  }

  refazer(): void {
    if (!this.#editavel) return;
    this.#cancelarEdicao();
    this.#comAbas(() => this.#historico.refazer());
  }

  /** Escreve na célula como se tivesse sido digitado (aceita número, data, porcentagem, texto e "=fórmula"). */
  definirCelula(l: number, c: number, texto: string): void {
    const aba = this.#aba;
    const p = this.#planilha;
    if (!this.#editavel || !aba || !p) return;
    this.#aplicar("Editar célula", [mudancaTexto(p, aba, l, c, texto, this.#regiao)]);
  }

  #formatar(ajuste: AjusteEstilo): void {
    if (this.#gravar(linhasDoAjuste(ajuste), () => this.#formatar(ajuste))) return;
    const aba = this.#aba;
    const p = this.#planilha;
    const r = this.#intervaloUtil();
    if (!this.#editavel || !aba || !p || !r) return;
    this.#aplicar("Formatar", this.#celulasDasFaixas().map(([l, c]) => mudancaEstilo(p, aba, l, c, ajuste, this.#regiao)));
  }

  #alternar(campo: "negrito" | "italico" | "sublinhado" | "tachado"): void {
    if (this.#gravar(() => linhasDoAjuste({ [campo]: !!this.#estiloAtivo()?.[campo] })!, () => this.#alternar(campo))) return;
    const aba = this.#aba;
    const p = this.#planilha;
    const r = this.#intervaloUtil();
    if (!this.#editavel || !aba || !p || !r) return;
    // várias faixas: o estado da célula ativa decide (liga em todas ou desliga em todas)
    if (this.#outras.length) {
      const ligar = !this.#estiloAtivo()?.[campo];
      this.#aplicar("Formatar", this.#celulasDasFaixas().map(([l, c]) => mudancaEstilo(p, aba, l, c, { [campo]: ligar }, this.#regiao)));
      return;
    }
    this.#aplicar("Formatar", alternarEstilo(p, aba, r, campo, this.#regiao));
  }

  #letra(qual: "duplo" | "sobrescrito" | "subscrito"): void {
    const e = this.#estiloAtivo();
    if (qual === "duplo") {
      const ja = !!e?.sublinhado && !!e.sublinhadoDuplo;
      this.#formatar({ sublinhado: !ja, sublinhadoDuplo: ja ? undefined : true });
    } else this.#formatar({ posicao: e?.posicao === qual ? undefined : qual });
  }

  #limparSelecao(): void {
    if (this.#gravar(["limpar conteúdo"], () => this.#limparSelecao())) return;
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    if (!this.#editavel || !aba || !r) return;
    this.#aplicar("Limpar", mudancasApagarCaixas(this.#planilha!, aba, this.#celulasDasFaixas(), this.#regiao) ?? this.#mudancasDeLimpar(aba));
  }

  /** Inserir → Caixa de seleção, nas células selecionadas. */
  inserirCaixas(): void {
    const aba = this.#aba;
    if (!this.#editavel || !aba || !this.#sel || !this.#planilha) return;
    this.#aplicar("Caixa de seleção", mudancasPorCaixas(this.#planilha, aba, this.#celulasDasFaixas(), this.#regiao));
  }

  /** Onde fica o quadradinho da caixa de seleção dentro da célula. */
  #quadradoDaCaixa(est: Estilo, r: { x: number; y: number; w: number; h: number }): { x: number; y: number; lado: number } {
    const lado = Math.max(6, Math.min(est.tamanho * PX * 0.95, r.h - 4, r.w - 4));
    const [esq, dir] = this.#rtl ? ["right", "left"] : ["left", "right"];
    const x = est.alinhamentoH === esq ? r.x + 3 : est.alinhamentoH === dir ? r.x + r.w - lado - 3 : r.x + (r.w - lado) / 2;
    const y = est.alinhamentoV === "top" ? r.y + 2 : est.alinhamentoV === "center" ? r.y + (r.h - lado) / 2 : r.y + r.h - lado - 2;
    return { x, y, lado };
  }

  /** A célula cuja caixa de seleção está sob o ponteiro. */
  #caixaSob(e: MouseEvent): { l: number; c: number } | null {
    const aba = this.#aba;
    const p = this.#planilha;
    const alvo = this.#editavel && aba && p ? this.#alvo(e as PointerEvent) : null;
    if (!aba || !p || !alvo || alvo.zona !== "celula") return null;
    const m = expandirMesclagens(aba, { l1: alvo.l, c1: alvo.c, l2: alvo.l, c2: alvo.c });
    const cel = aba.celulas.get(chave(m.l1, m.c1));
    const est = cel && p.estilos[cel.estilo];
    if (!est?.caixa || typeof cel?.valor !== "boolean") return null;
    const { x, y } = this.#geo;
    if (m.c2 + 1 >= x.length || m.l2 + 1 >= y.length) return null;
    const q = this.#quadradoDaCaixa(est, {
      x: this.#lc + x[m.c1]! - (m.c1 < aba.congelarColunas ? 0 : this.#sx), y: this.#ac + y[m.l1]! - (m.l1 < aba.congelarLinhas ? 0 : this.#sy),
      w: x[m.c2 + 1]! - x[m.c1]!, h: y[m.l2 + 1]! - y[m.l1]!,
    });
    const { px, py } = this.#pontoDe(e);
    const f = this.#dedo ? 8 : 1;
    return px >= q.x - f && px <= q.x + q.lado + f && py >= q.y - f && py <= q.y + q.lado + f ? { l: m.l1, c: m.c1 } : null;
  }

  #marcarCaixas(onde: Array<[number, number]>): boolean {
    const aba = this.#aba;
    if (!this.#editavel || !aba || !this.#planilha) return false;
    const m = mudancasMarcarCaixas(this.#planilha, aba, onde, this.#regiao);
    if (m.length) this.#aplicar(m[0]!.depois!.valor ? "Marcar" : "Desmarcar", m);
    return m.length > 0;
  }

  /** Clique no quadradinho: seleciona a célula e troca. */
  #clicarNaCaixa(l: number, c: number): void {
    this.#confirmarEdicao();
    this.#rolagem.focus({ preventScroll: true });
    this.#outras = [];
    this.#sel = { l, c };
    this.#foco = { l, c };
    this.#graficoSel = null;
    this.#aoMudarSelecao();
    this.#marcarCaixas([[l, c]]);
  }

  #mudancasDeLimpar(aba: Aba): Mudanca[] {
    return this.#celulasDasFaixas().filter(([l, c]) => aba.celulas.get(chave(l, c))?.valor != null || aba.celulas.get(chave(l, c))?.formula !== undefined).map(([l, c]) => mudancaLimpar(aba, l, c));
  }

  #ordenar(crescente: boolean): void {
    if (this.#gravar([`ordenar ${crescente ? "crescente" : "decrescente"}`], () => this.#ordenar(crescente))) return;
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    const ativa = this.#sel;
    if (!this.#editavel || !aba || !r || !ativa) return;
    const unica = r.l1 === r.l2 && r.c1 === r.c2;
    const area = unica ? semCabecalho(aba, regiaoAtual(aba, ativa), ativa.c) : r;
    this.#aplicar("Classificar", mudancasOrdenar(aba, area, ativa.c, crescente));
  }

  /** "Classificação personalizada": até 3 critérios, com ou sem linha de cabeçalho. */
  async classificarPersonalizado(): Promise<void> {
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    const ativa = this.#sel;
    if (!this.#editavel || !aba || !r || !ativa) return;
    const unica = r.l1 === r.l2 && r.c1 === r.c2;
    let area = unica ? regiaoAtual(aba, ativa) : r;
    // cabeçalho: a 1ª linha é texto e a 2ª não é só texto (mesmo palpite do Excel)
    const p = this.#planilha;
    const palpite = pareceCabecalho(aba, area, (e) => !!p?.estilos[e]?.negrito);
    const escolha = await this.#dialogoOrdem(area, palpite, ativa.c);
    if (!escolha) return;
    if (escolha.cabecalho) area = { ...area, l1: area.l1 + 1 };
    if (area.l2 <= area.l1) return;
    const m = mudancasOrdenarPor(aba, area, escolha.niveis);
    if (!m.length && aba.mesclagens.some((x) => x.l1 <= area.l2 && x.l2 >= area.l1 && x.c1 <= area.c2 && x.c2 >= area.c1)) {
      void this.#escolher("Classificar", "Não dá para classificar um intervalo com células mescladas. Desfaça a mesclagem e tente de novo.", ["OK"]);
      return;
    }
    this.#aplicar("Classificar", m);
  }

  /** Dados → Remover duplicados: a pessoa escolhe as colunas; fica a primeira linha de cada combinação. */
  async removerDuplicados(): Promise<void> {
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    const ativa = this.#sel;
    if (!this.#editavel || !aba || !r || !ativa) return;
    let area = r.l1 === r.l2 && r.c1 === r.c2 ? regiaoAtual(aba, ativa) : r;
    const p = this.#planilha;
    const palpite = pareceCabecalho(aba, area, (e) => !!p?.estilos[e]?.negrito);
    const escolha = await this.#dialogoColunas("Remover duplicados", "Linhas iguais nas colunas marcadas são apagadas; fica a primeira.", area, palpite);
    if (!escolha) return;
    if (escolha.cabecalho) area = { ...area, l1: area.l1 + 1 };
    if (area.l2 <= area.l1) return;
    if (aba.mesclagens.some((x) => x.l1 <= area.l2 && x.l2 >= area.l1 && x.c1 <= area.c2 && x.c2 >= area.c1)) {
      void this.#escolher("Remover duplicados", "Não dá para remover duplicados de um intervalo com células mescladas. Desfaça a mesclagem e tente de novo.", ["OK"]);
      return;
    }
    for (let l = area.l1; l <= area.l2; l++) {
      if (aba.ocultaLinhas.has(l)) {
        void this.#escolher("Remover duplicados", "A seleção tem linhas ocultas ou filtradas. Mostre todas as linhas (ou limpe o filtro) e tente de novo.", ["OK"]);
        return;
      }
    }
    const { mudancas, removidas } = mudancasRemoverDuplicados(aba, area, escolha.colunas);
    if (mudancas.length) this.#aplicar("Remover duplicados", mudancas);
    const ficaram = area.l2 - area.l1 + 1 - removidas;
    void this.#escolher("Remover duplicados", removidas ? `${removidas} ${removidas === 1 ? "linha duplicada removida" : "linhas duplicadas removidas"}; ${ficaram} ${ficaram === 1 ? "valor único ficou" : "valores únicos ficaram"}.` : "Nenhuma linha duplicada encontrada.", ["OK"]);
  }

  /**
   * Preenchimento relâmpago (Ctrl+E): na coluna da célula ativa, o que já foi digitado ensina o padrão
   * (a partir das outras colunas da região) e as linhas vazias seguem; onde falta dado, fica vazia.
   */
  async relampago(): Promise<void> {
    const aba = this.#aba;
    const p = this.#planilha;
    const ativa = this.#sel;
    if (!this.#editavel || !aba || !p || !ativa) return;
    const area = regiaoAtual(aba, ativa);
    const alvo = ativa.c;
    // como aparece na célula (data formatada, número com vírgula), que é o que a pessoa copia
    const texto = (l: number, c: number): string => {
      const cel = aba.celulas.get(chave(l, c));
      if (!cel || cel.valor === null) return "";
      return cel.texto || String(cel.valor);
    };
    const inicio = pareceCabecalho(aba, area, (e) => !!p.estilos[e]?.negrito) ? area.l1 + 1 : area.l1;
    const fontes = (l: number): string[] => Array.from({ length: area.c2 - area.c1 + 1 }, (_, i) => (area.c1 + i === alvo ? "" : texto(l, area.c1 + i)));
    // exemplos: o que já está preenchido na coluna (em qualquer linha); o resto, vazio, é preenchido
    const exemplosL: number[] = [];
    for (let l = inicio; l <= area.l2; l++) if (texto(l, alvo)) exemplosL.push(l);
    const padrao = exemplosL.length ? aprenderPadrao(exemplosL.map(fontes), exemplosL.map((l) => texto(l, alvo))) : null;
    if (!padrao) {
      void this.#escolher("Preenchimento relâmpago", "Não achei um padrão. Digite o resultado na primeira linha (ou em mais uma) e tente de novo.", ["OK"]);
      return;
    }
    const mudancas: Mudanca[] = [];
    for (let l = inicio; l <= area.l2; l++) {
      if (texto(l, alvo)) continue;
      const t = preencherComPadrao(padrao, fontes(l));
      // começando com "=" viraria fórmula: essa linha fica para a pessoa
      if (t && !t.startsWith("=")) mudancas.push(mudancaTexto(p, aba, l, alvo, t, this.#regiao));
    }
    if (mudancas.length) this.#aplicar("Preenchimento relâmpago", mudancas);
  }

  /**
   * Dados → Subtotal: agrupa pela coluna da célula ativa (linhas seguidas com o mesmo valor; classifique
   * antes) e põe um total em cada grupo e o geral, com SUBTOTAL. A 1ª linha da área é o cabeçalho.
   */
  async subtotal(): Promise<void> {
    const aba = this.#aba;
    const p = this.#planilha;
    const r = this.#intervaloUtil();
    const ativa = this.#sel;
    if (!this.#editavel || !aba || !p || !r || !ativa) return;
    const area = r.l1 === r.l2 && r.c1 === r.c2 ? regiaoAtual(aba, ativa) : r;
    if (area.l2 <= area.l1) {
      void this.#escolher("Subtotal", "Selecione os dados com o cabeçalho na primeira linha.", ["OK"]);
      return;
    }
    const calculos: Array<[string, number]> = [["Soma", 9], ["Contagem", 3], ["Média", 1], ["Máximo", 4], ["Mínimo", 5]];
    const qual = await this.#escolher("Subtotal", `Agrupa pela coluna ${indiceParaColuna(ativa.c)} (classifique antes). Qual cálculo em cada grupo?`, calculos.map(([t]) => t));
    const funcao = calculos.find(([t]) => t === qual)?.[1];
    if (funcao === undefined) return;
    const escolha = await this.#dialogoColunas("Subtotal", "Marque as colunas que recebem o total.", area, true);
    const colunas = escolha?.colunas.filter((c) => c !== ativa.c) ?? [];
    if (!colunas.length) return;
    const cmd = comandoSubtotais(p, aba, area, { porColuna: ativa.c, funcao, colunas }, this.#regiao);
    if (cmd) this.#executar(cmd);
  }

  /** Dados → Texto para colunas: divide a coluna selecionada pelos separadores escolhidos. */
  async textoParaColunas(): Promise<void> {
    const aba = this.#aba;
    const p = this.#planilha;
    const r = this.#intervaloUtil();
    const ativa = this.#sel;
    if (!this.#editavel || !aba || !p || !r || !ativa) return;
    if (r.c1 !== r.c2) {
      void this.#escolher("Texto para colunas", "Selecione uma coluna só (as partes vão para as colunas da direita).", ["OK"]);
      return;
    }
    const area = r.l1 === r.l2 ? { ...regiaoAtual(aba, ativa), c1: ativa.c, c2: ativa.c } : r;
    const escolha = await this.#dialogoSeparadores();
    if (!escolha) return;
    const { mudancas, ocupadas } = mudancasTextoParaColunas(p, aba, area, escolha.separadores, escolha.juntar, this.#regiao);
    if (!mudancas.length) {
      void this.#escolher("Texto para colunas", "Nenhuma célula da seleção tem esse separador.", ["OK"]);
      return;
    }
    if (ocupadas && (await this.#escolher("Texto para colunas", `Já existem dados em ${ocupadas} ${ocupadas === 1 ? "célula" : "células"} à direita. Substituir?`, ["Substituir", "Cancelar"])) !== "Substituir") return;
    this.#aplicar("Texto para colunas", mudancas);
  }

  #dialogoSeparadores(): Promise<{ separadores: string[]; juntar: boolean } | null> {
    return new Promise((responder) => {
      const fundo = document.createElement("div");
      Object.assign(fundo.style, { position: "fixed", inset: "0", zIndex: "1000", display: "flex", alignItems: "center", justifyContent: "center", background: "rgba(0,0,0,.35)" });
      const caixa = document.createElement("form");
      caixa.setAttribute("role", "dialog");
      caixa.setAttribute("aria-label", "Texto para colunas");
      Object.assign(caixa.style, { display: "flex", flexDirection: "column", gap: "8px", width: "320px", maxWidth: "92%", padding: "16px", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), border: `1px solid ${v("borda")}`, font: "13px system-ui, sans-serif" });
      const titulo = document.createElement("strong");
      titulo.textContent = "Texto para colunas";
      const opcao = (t: string, marcada: boolean): { l: HTMLLabelElement; el: HTMLInputElement } => {
        const el = document.createElement("input");
        el.type = "checkbox";
        el.checked = marcada;
        const l = document.createElement("label");
        l.append(el, " " + t);
        Object.assign(l.style, { display: "flex", gap: "6px", alignItems: "center" });
        return { l, el };
      };
      const fixos: Array<[string, string, boolean]> = [["Tabulação", "\t", true], ["Ponto e vírgula", ";", true], ["Vírgula", ",", false], ["Espaço", " ", false]];
      const marcas = fixos.map(([t, sep, m]) => ({ sep, ...opcao(t, m) }));
      const outro = opcao("Outro:", false);
      const outroTexto = document.createElement("input");
      outroTexto.maxLength = 1;
      outroTexto.setAttribute("aria-label", "Outro separador");
      Object.assign(outroTexto.style, { width: "3em", padding: "2px 6px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit" });
      outroTexto.addEventListener("input", () => (outro.el.checked = outroTexto.value !== ""));
      outro.l.append(outroTexto);
      const juntar = opcao("Separadores seguidos contam como um", false);
      const botoes = document.createElement("div");
      Object.assign(botoes.style, { display: "flex", justifyContent: "flex-end", gap: "8px" });
      const botao = (t: string, tipo: "submit" | "button"): HTMLButtonElement => {
        const b = document.createElement("button");
        b.type = tipo;
        b.textContent = t;
        Object.assign(b.style, { padding: "5px 14px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", cursor: "pointer" });
        return b;
      };
      const cancelar = botao("Cancelar", "button");
      botoes.append(cancelar, botao("OK", "submit"));
      caixa.append(titulo, ...marcas.map((x) => x.l), outro.l, juntar.l, botoes);
      fundo.append(caixa);
      const fechar = (x: { separadores: string[]; juntar: boolean } | null): void => {
        fundo.remove();
        this.#rolagem.focus({ preventScroll: true });
        responder(x);
      };
      caixa.addEventListener("submit", (e) => {
        e.preventDefault();
        const separadores = marcas.filter((x) => x.el.checked).map((x) => x.sep);
        if (outro.el.checked && outroTexto.value) separadores.push(outroTexto.value);
        if (separadores.length) fechar({ separadores, juntar: juntar.el.checked });
      });
      cancelar.addEventListener("click", () => fechar(null));
      fundo.addEventListener("keydown", (e) => {
        e.stopPropagation();
        if (e.key === "Escape") fechar(null);
      });
      this.#raiz.append(fundo);
      marcas[0]!.el.focus();
    });
  }

  /** Caixa com "tem cabeçalho" e uma caixinha por coluna do intervalo (todas marcadas). */
  #dialogoColunas(tituloTexto: string, explicacao: string, area: Intervalo, cabecalho: boolean): Promise<{ cabecalho: boolean; colunas: number[] } | null> {
    const aba = this.#aba!;
    return new Promise((responder) => {
      const fundo = document.createElement("div");
      Object.assign(fundo.style, { position: "fixed", inset: "0", zIndex: "1000", display: "flex", alignItems: "center", justifyContent: "center", background: "rgba(0,0,0,.35)" });
      const caixa = document.createElement("form");
      caixa.setAttribute("role", "dialog");
      caixa.setAttribute("aria-label", tituloTexto);
      Object.assign(caixa.style, { display: "flex", flexDirection: "column", gap: "10px", width: "360px", maxWidth: "92%", padding: "16px", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), border: `1px solid ${v("borda")}`, font: "13px system-ui, sans-serif" });
      const titulo = document.createElement("strong");
      titulo.textContent = tituloTexto;
      const texto = document.createElement("div");
      texto.textContent = explicacao;
      const rotulo = (input: HTMLInputElement, t: string): HTMLLabelElement => {
        const l = document.createElement("label");
        l.append(input, " " + t);
        Object.assign(l.style, { display: "flex", gap: "6px", alignItems: "center" });
        return l;
      };
      const cab = document.createElement("input");
      cab.type = "checkbox";
      cab.checked = cabecalho;
      const lista = document.createElement("div");
      Object.assign(lista.style, { display: "flex", flexDirection: "column", gap: "4px", maxHeight: "240px", overflow: "auto", padding: "6px", border: `1px solid ${v("borda")}`, borderRadius: "6px" });
      const caixas: Array<{ c: number; el: HTMLInputElement }> = [];
      const montar = (): void => {
        const marcadas = new Map(caixas.map((x) => [x.c, x.el.checked]));
        caixas.length = 0;
        lista.replaceChildren();
        for (let c = area.c1; c <= area.c2; c++) {
          const el = document.createElement("input");
          el.type = "checkbox";
          el.checked = marcadas.get(c) ?? true;
          const t = cab.checked ? aba.celulas.get(chave(area.l1, c))?.texto : "";
          lista.append(rotulo(el, t ? `${t} (coluna ${indiceParaColuna(c)})` : `Coluna ${indiceParaColuna(c)}`));
          caixas.push({ c, el });
        }
      };
      montar();
      cab.addEventListener("change", montar);
      const botoes = document.createElement("div");
      Object.assign(botoes.style, { display: "flex", justifyContent: "flex-end", gap: "8px" });
      const botao = (t: string, tipo: "submit" | "button"): HTMLButtonElement => {
        const b = document.createElement("button");
        b.type = tipo;
        b.textContent = t;
        Object.assign(b.style, { padding: "5px 14px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", cursor: "pointer" });
        return b;
      };
      const cancelar = botao("Cancelar", "button");
      botoes.append(cancelar, botao("OK", "submit"));
      caixa.append(titulo, texto, rotulo(cab, "Meus dados têm cabeçalho"), lista, botoes);
      fundo.append(caixa);
      const fechar = (x: { cabecalho: boolean; colunas: number[] } | null): void => {
        fundo.remove();
        this.#rolagem.focus({ preventScroll: true });
        responder(x);
      };
      caixa.addEventListener("submit", (e) => {
        e.preventDefault();
        const colunas = caixas.filter((x) => x.el.checked).map((x) => x.c);
        if (colunas.length) fechar({ cabecalho: cab.checked, colunas });
      });
      cancelar.addEventListener("click", () => fechar(null));
      fundo.addEventListener("keydown", (e) => {
        e.stopPropagation();
        if (e.key === "Escape") fechar(null);
      });
      this.#raiz.append(fundo);
      cab.focus();
    });
  }

  #dialogoOrdem(area: Intervalo, cabecalho: boolean, colAtiva: number): Promise<{ cabecalho: boolean; niveis: NivelOrdem[] } | null> {
    const aba = this.#aba!;
    return new Promise((responder) => {
      const fundo = document.createElement("div");
      Object.assign(fundo.style, { position: "fixed", inset: "0", zIndex: "1000", display: "flex", alignItems: "center", justifyContent: "center", background: "rgba(0,0,0,.35)" });
      const caixa = document.createElement("form");
      caixa.setAttribute("role", "dialog");
      caixa.setAttribute("aria-label", "Classificação personalizada");
      Object.assign(caixa.style, { display: "flex", flexDirection: "column", gap: "10px", width: "400px", maxWidth: "92%", padding: "16px", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), border: `1px solid ${v("borda")}`, font: "13px system-ui, sans-serif" });
      const estilo = { padding: "5px 8px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit" };
      const titulo = document.createElement("strong");
      titulo.textContent = "Classificação personalizada";
      const rotCab = document.createElement("label");
      const cab = document.createElement("input");
      cab.type = "checkbox";
      cab.checked = cabecalho;
      rotCab.append(cab, " Meus dados têm cabeçalho");
      Object.assign(rotCab.style, { display: "flex", gap: "6px", alignItems: "center" });
      const nomes = (): Array<[string, string]> => {
        const saida: Array<[string, string]> = [];
        for (let c = area.c1; c <= area.c2; c++) {
          const t = cab.checked ? aba.celulas.get(chave(area.l1, c))?.texto : "";
          saida.push([String(c), t ? `${t} (coluna ${indiceParaColuna(c)})` : `Coluna ${indiceParaColuna(c)}`]);
        }
        return saida;
      };
      const niveis: Array<{ col: HTMLSelectElement; ordem: HTMLSelectElement }> = [];
      const listaNiveis = document.createElement("div");
      Object.assign(listaNiveis.style, { display: "flex", flexDirection: "column", gap: "6px" });
      const preencherColunas = (s: HTMLSelectElement, vazio: boolean): void => {
        const atual = s.value;
        s.replaceChildren();
        if (vazio) s.append(new Option("(nenhum)", ""));
        for (const [val, t] of nomes()) s.append(new Option(t, val));
        if (atual !== undefined && [...Array.from(s.options)].some((o) => o.value === atual)) s.value = atual;
      };
      ["Classificar por", "Depois por", "Depois por"].forEach((rotulo, k) => {
        const linha = document.createElement("div");
        Object.assign(linha.style, { display: "grid", gridTemplateColumns: "90px 1fr 110px", gap: "6px", alignItems: "center" });
        const r = document.createElement("span");
        r.textContent = rotulo;
        const col = document.createElement("select");
        col.setAttribute("aria-label", `${rotulo} (${k + 1})`);
        Object.assign(col.style, estilo);
        preencherColunas(col, k > 0);
        if (k === 0) col.value = String(colAtiva >= area.c1 && colAtiva <= area.c2 ? colAtiva : area.c1);
        const ordem = document.createElement("select");
        ordem.setAttribute("aria-label", `Ordem (${k + 1})`);
        Object.assign(ordem.style, estilo);
        ordem.append(new Option("A → Z", "1"), new Option("Z → A", "0"));
        for (const s of [col, ordem]) for (const o of Array.from(s.options)) Object.assign(o.style, { background: v("faixaBg"), color: v("botaoTexto") });
        linha.append(r, col, ordem);
        listaNiveis.append(linha);
        niveis.push({ col, ordem });
      });
      cab.addEventListener("change", () => niveis.forEach((n, k) => preencherColunas(n.col, k > 0)));
      const botoes = document.createElement("div");
      Object.assign(botoes.style, { display: "flex", justifyContent: "flex-end", gap: "8px" });
      const botao = (texto: string, t: "submit" | "button"): HTMLButtonElement => {
        const b = document.createElement("button");
        b.type = t;
        b.textContent = texto;
        Object.assign(b.style, { padding: "5px 14px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", cursor: "pointer" });
        return b;
      };
      const cancelar = botao("Cancelar", "button");
      botoes.append(cancelar, botao("OK", "submit"));
      caixa.append(titulo, rotCab, listaNiveis, botoes);
      fundo.append(caixa);
      const fechar = (x: { cabecalho: boolean; niveis: NivelOrdem[] } | null): void => {
        fundo.remove();
        this.#rolagem.focus({ preventScroll: true });
        responder(x);
      };
      caixa.addEventListener("submit", (e) => {
        e.preventDefault();
        const vistos = new Set<number>();
        const lista: NivelOrdem[] = [];
        for (const n of niveis) {
          if (n.col.value === "") continue;
          const c = Number(n.col.value);
          if (vistos.has(c)) continue;
          vistos.add(c);
          lista.push({ c, crescente: n.ordem.value === "1" });
        }
        fechar({ cabecalho: cab.checked, niveis: lista });
      });
      cancelar.addEventListener("click", () => fechar(null));
      fundo.addEventListener("keydown", (e) => {
        e.stopPropagation();
        if (e.key === "Escape") fechar(null);
      });
      this.#raiz.append(fundo);
      niveis[0]!.col.focus();
    });
  }

  #preencher(sentido: "baixo" | "direita"): void {
    if (this.#gravar([`preencher ${sentido}`], () => this.#preencher(sentido))) return;
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    if (!this.#editavel || !aba || !r) return;
    const [origem, area] = sentido === "baixo" ? [{ ...r, l2: r.l1 }, { ...r, l1: r.l1 + 1 }] : [{ ...r, c2: r.c1 }, { ...r, c1: r.c1 + 1 }];
    this.#aplicar("Preencher", mudancasPreencher(aba, r, sentido), this.#minigraficosPreenchidos(aba, origem, area));
  }

  #limpar(modo: "tudo" | "conteudo" | "formatos"): void {
    if (this.#gravar([`limpar ${modo === "conteudo" ? "conteúdo" : modo}`], () => this.#limpar(modo))) return;
    const aba = this.#aba;
    const p = this.#planilha;
    const r = this.#intervaloUtil();
    if (!this.#editavel || !aba || !p || !r) return;
    if (modo === "conteudo") this.#limparSelecao();
    else if (modo === "formatos") this.#aplicar("Limpar formatos", mudancasLimparFormato(p, aba, r, this.#regiao));
    else this.#aplicar("Limpar tudo", celulasDoIntervalo(r).filter(([l, c]) => aba.celulas.has(chave(l, c))).map(([l, c]) => mudancaRemover(aba, l, c)));
  }

  async #colarDaAreaDeTransferencia(): Promise<void> {
    try {
      const t = await navigator.clipboard.readText();
      if (t) this.#colarCom(t, "tudo");
    } catch {
      // o navegador não deixou ler a área de transferência: no computador resta o Ctrl+V; no toque, o que foi copiado aqui dentro
      if (this.#dedo && this.#copia) this.#colarCom(this.#copia.texto, "tudo");
    }
  }

  #mesclarOuDesfazer(): void {
    if (this.#gravar(["mesclar"], () => this.#mesclarOuDesfazer())) return;
    const aba = this.#aba;
    const r = this.#intervalo;
    if (!this.#editavel || !aba || !r) return;
    const jaMesclada = aba.mesclagens.some((m) => m.l1 <= r.l2 && m.l2 >= r.l1 && m.c1 <= r.c2 && m.c2 >= r.c1);
    if (jaMesclada) this.#executar(desmesclar(aba, r));
    else if (r.l1 !== r.l2 || r.c1 !== r.c2) this.#executar(mesclar(aba, r));
  }

  #estrutura(acao: "inserirLinha" | "excluirLinha" | "inserirColuna" | "excluirColuna"): void {
    if (this.#gravar([acao.replace(/([LC])/, (x) => ` ${x.toLowerCase()}`)], () => this.#estrutura(acao))) return;
    const aba = this.#aba;
    const r = this.#intervalo;
    if (!this.#editavel || !aba || !r) return;
    const nl = r.l2 - r.l1 + 1;
    const nc = r.c2 - r.c1 + 1;
    if (acao === "inserirLinha") this.#executar(inserirLinhas(aba, r.l1, Math.min(nl, 1000), this.#planilha ?? undefined));
    else if (acao === "excluirLinha") this.#executar(excluirLinhas(aba, r.l1, Math.min(nl, 1000), this.#planilha ?? undefined));
    else if (acao === "inserirColuna") this.#executar(inserirColunas(aba, r.c1, Math.min(nc, 100), this.#planilha ?? undefined));
    else this.#executar(excluirColunas(aba, r.c1, Math.min(nc, 100), this.#planilha ?? undefined));
  }

  /** Gera os bytes de um .xlsx com o estado atual. */
  /** Bytes do arquivo: .xlsx, ou CSV/TSV da aba atual se `formato` pedir (ou se foi aberto um CSV/TSV). */
  exportar(formato: "xlsx" | "csv" | "tsv" | "ods" | "xls" | "xlsb" | "html" = formatoDeGravacao(this.#nomeDoArquivo)): Uint8Array {
    if (!this.#planilha) throw new Error("Nenhuma planilha aberta.");
    this.#confirmarEdicao();
    this.#gravarBarra();
    if (formato === "ods") return escreverOds(this.#planilha);
    if (formato === "html") {
      const p = this.#planilha;
      return new TextEncoder().encode(escreverHtml(p, this.#nomeDoArquivo.replace(/\.[^.\\/]*$/, ""), (aba) => ({ efeito: this.#criarEfeito(aba, p.estilos), objetos: this.#objetosParaImprimir(aba, p) }), idiomaAtual()));
    }
    if (formato === "xls") return escreverXls(this.#planilha);
    if (formato === "xlsb") return escreverXlsb(this.#planilha);
    if (formato !== "xlsx" && this.#aba) return escreverCsv(this.#aba, this.#regiao, formato === "tsv" ? "\t" : undefined);
    return escreverXlsx(this.#planilha);
  }

  /** Nome para salvar: o das opções, o do arquivo aberto (formatos só de leitura viram .xlsx) ou "planilha.xlsx". */
  get #nomeDoArquivo(): string {
    const nome = this.#opcoes.nomeDoArquivo ?? this.#nomeAberto ?? "planilha.xlsx";
    const formato = formatoDeGravacao(nome);
    // com macros, o Excel só abre como .xlsm (o tipo do arquivo muda)
    if (formato === "xlsx" && this.#planilha?.macros) return /\.xlsm$/i.test(nome) ? nome : `${nome.replace(/\.[^.\\/]*$/, "")}.xlsm`;
    return formato === "xlsx" && !/\.(xlsx|xlsm)$/i.test(nome) ? `${nome.replace(/\.[^.\\/]*$/, "")}.xlsx` : nome;
  }

  /**
   * Salvar como: grava uma cópia em outro formato (avisa antes o que aquele formato não guarda).
   * O nome do arquivo aberto não muda: o "Salvar" de sempre continua no formato de antes.
   */
  async salvarComo(formato: TipoDeCopia, nome = this.#nomeDoArquivo.replace(/\.[^.\\/]*$/, "")): Promise<boolean> {
    const p = this.#planilha;
    if (!p) return false;
    if (formato === "senha") return this.salvarComSenha(undefined, nome);
    if (formato === "modificar") return this.salvarComSenhaParaModificar(undefined, nome);
    const perdas = formato === "xls" ? perdasNoXls(p) : formato === "xlsb" ? perdasNoXlsb(p) : formato === "ods" ? perdasNoOds(p) : [];
    if (perdas.length) {
      const r = await this.#escolher("Salvar como", `O formato .${formato} não guarda: ${perdas.join(", ")}. O arquivo de agora continua com tudo.`, [`Salvar .${formato} assim mesmo`, "Cancelar"]);
      if (r !== `Salvar .${formato} assim mesmo`) return false;
    }
    // com macros, a extensão tem de ser .xlsm
    this.#entregar(this.exportar(formato), `${nome}.${formato === "xlsx" && p.macros ? "xlsm" : formato}`, formato);
    return true;
  }

  /** Salva: chama `aoSalvar` (se houver) ou baixa o arquivo pelo navegador. */
  salvar(): void {
    if (!this.#planilha) return;
    void this.#guardarVersao("Salva");
    const nome = this.#nomeDoArquivo;
    const formato = formatoDeGravacao(nome);
    // .ods não guarda tudo: avisa e deixa salvar como .xlsx
    const perdas = formato === "ods" ? perdasNoOds(this.#planilha) : [];
    if (perdas.length && !this.#odsConfirmado) {
      void this.#escolher("Salvar como .ods", `O formato .ods do U2 não guarda: ${perdas.join(", ")}. Salvar como .xlsx mantém tudo.`, ["Salvar como .xlsx", "Salvar .ods assim mesmo", "Cancelar"]).then((r) => {
        if (r === "Salvar como .xlsx") {
          this.#nomeAberto = nome.replace(/\.ods$/i, ".xlsx");
          this.salvar();
        } else if (r === "Salvar .ods assim mesmo") {
          this.#odsConfirmado = true;
          this.salvar();
          this.#odsConfirmado = false;
        }
      });
      return;
    }
    this.#entregar(this.exportar(formato), nome, formato);
  }

  /**
   * Salva o .xlsx com senha para abrir (como Arquivo → Proteger pasta de trabalho → Criptografar com senha
   * do Excel: AES-256). Sem `senha`, pergunta duas vezes. Vai para `aoSalvar` ou é baixado.
   */
  async salvarComSenha(senha?: string, nome = this.#nomeDoArquivo.replace(/\.[^.]+$/, "")): Promise<boolean> {
    if (!this.#planilha) return false;
    let s = senha;
    if (s === undefined) {
      const a = await this.#perguntar("Senha para abrir o arquivo (sem ela não há como recuperar o conteúdo):", "", false, true);
      if (!a) return false;
      const b = await this.#perguntar("Digite a senha de novo:", "", false, true);
      if (b === null) return false;
      if (a !== b) {
        void this.#escolher("Criptografar com senha", "As senhas não são iguais. Nada foi salvo.", ["OK"]);
        return false;
      }
      s = a;
    }
    this.#entregar(await criptografar(this.exportar("xlsx"), s), `${nome}.xlsx`, "xlsx");
    return true;
  }

  /** Salva um .xlsx que qualquer um abre para ler, mas pede a senha para modificar (como o Excel: não é criptografia). */
  async salvarComSenhaParaModificar(senha?: string, nome = this.#nomeDoArquivo.replace(/\.[^.]+$/, "")): Promise<boolean> {
    const p = this.#planilha;
    if (!p) return false;
    let s = senha;
    if (s === undefined) {
      const a = await this.#perguntar("Senha para modificar (sem ela, o arquivo abre só para leitura; o conteúdo não fica cifrado):", "", false, true);
      if (!a) return false;
      const b = await this.#perguntar("Digite a senha de novo:", "", false, true);
      if (b === null) return false;
      if (a !== b) {
        void this.#escolher("Senha para modificar", "As senhas não são iguais. Nada foi salvo.", ["OK"]);
        return false;
      }
      s = a;
    }
    const antes = p.compartilhamento;
    p.compartilhamento = await xmlSenhaDeModificar(s, this.#opcoes.autor ?? "");
    try {
      this.#entregar(this.exportar("xlsx"), nome + (p.macros ? ".xlsm" : ".xlsx"), "xlsx");
    } finally {
      p.compartilhamento = antes; // só a cópia salva tem a senha
    }
    return true;
  }

  /** Arquivo com senha para modificar (ou "somente leitura recomendado"): pergunta antes de deixar editar. */
  async #perguntarSeModifica(): Promise<void> {
    const p = this.#planilha;
    const restricao = p && restricaoDeModificar(p);
    if (!p || !restricao || !this.#editavel) return;
    this.definirEditavel(false);
    const ler = "Só ler";
    if (!restricao.temSenha) {
      const r = await this.#escolher("Somente leitura recomendado", "Quem salvou este arquivo recomenda abrir só para ler, a não ser que você precise mudar algo.", [ler, "Editar"]);
      if (r === "Editar" && this.#planilha === p) this.definirEditavel(true);
      return;
    }
    let pergunta = "Este arquivo pede uma senha para modificar. Senha (cancele para abrir só para leitura):";
    for (;;) {
      const senha = await this.#perguntar(pergunta, "", false, true);
      if (senha === null || this.#planilha !== p) return;
      if (await senhaDeModificarConfere(p, senha)) break;
      pergunta = "A senha está incorreta. Tente de novo (maiúsculas e minúsculas contam):";
    }
    this.definirEditavel(true);
  }

  #entregar(bytes: Uint8Array, nome: string, formato: string): void {
    if (this.#opcoes.aoSalvar) {
      this.#opcoes.aoSalvar(bytes, nome);
      return;
    }
    const url = URL.createObjectURL(new Blob([bytes as BlobPart], { type: formato === "xls" ? "application/vnd.ms-excel" : formato === "xlsb" ? "application/vnd.ms-excel.sheet.binary.macroEnabled.12" : formato === "ods" ? "application/vnd.oasis.opendocument.spreadsheet" : formato === "xlsx" ? "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" : formato === "html" ? "text/html" : formato === "csv" ? "text/csv" : "text/tab-separated-values" }));
    const a = document.createElement("a");
    a.href = url;
    a.download = nome;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  #acoesDeEdicao(): AcoesEdicao {
    return {
      pagina: (acao) => (acao === "cabecalho" ? void this.editarCabecalhoRodape() : acao === "margens" ? void this.editarMargensEPapel() : acao === "quebra" || acao === "semQuebra" || acao === "limparQuebras" ? this.quebraDePagina(acao) : this.configurarImpressao(acao)),
      desfazer: () => this.desfazer(),
      refazer: () => this.refazer(),
      salvar: () => this.salvar(),
      salvarComo: () => this.ferramenta("salvarComo"),
      ...(this.#opcoes.versoes ? { versoes: () => void this.historicoDeVersoes() } : {}),
      ...(this.#opcoes.rotuloSalvar || this.#opcoes.aoSalvar ? { rotuloSalvar: this.#opcoes.rotuloSalvar ?? "Salvar" } : {}),
      alternar: (campo) => this.#alternar(campo),
      tamanho: (n) => this.#formatar({ tamanho: n }),
      corFonte: (c) => this.#formatar({ cor: c, corAutomatica: false }),
      corFundo: (c) => this.#formatar({ fundo: c }),
      alinharH: (h) => this.#formatar({ alinhamentoH: h }),
      quebra: () => this.#formatar({ quebra: !this.#estiloAtivo()?.quebra }),
      recuo: (delta) => {
        const e = this.#estiloAtivo();
        const n = Math.max(0, Math.min(15, (e?.recuo ?? 0) + delta));
        // como o Excel: recuar um texto "geral" o alinha à esquerda
        this.#formatar({ recuo: n || undefined, ...(n > 0 && (!e || e.alinhamentoH === "general") ? { alinhamentoH: "left" as const } : {}) });
      },
      orientar: (graus) => {
        this.#formatar({ rotacao: graus || undefined });
        if (graus) this.#crescerLinhasParaTextoInclinado();
      },
      grupo: (acao) => {
        if (typeof acao === "object") this.mostrarNivelDeGrupo(acao.nivel, acao.n);
        else if (acao.startsWith("agrupar")) this.agrupar(acao === "agruparLinhas" ? "linhas" : "colunas");
        else this.desagrupar(acao === "desagruparLinhas" ? "linhas" : "colunas");
      },
      niveisDeGrupo: () => ({ linhas: this.#aba ? nivelMaximo(this.#aba, "linhas") : 0, colunas: this.#aba ? nivelMaximo(this.#aba, "colunas") : 0 }),
      formato: (cod) => this.#formatar({ formato: cod }),
      estilosProprios: () => this.#estilosProprios().map((e) => e.nomeEstilo!),
      novoEstilo: () => void this.novoEstilo(),
      estiloPronto: (nome) => {
        if (this.#gravar([`estilo ${nome}`], () => this.#estiloPronto(nome))) return;
        this.#estiloPronto(nome);
      },
      mesclar: () => this.#mesclarOuDesfazer(),
      bordas: (t) => {
        if (this.#gravar([`bordas ${t}`], () => this.#acoesDeEdicao().bordas(t))) return;
        const aba = this.#aba;
        const p = this.#planilha;
        const r = this.#intervaloUtil();
        if (aba && p && r) this.#aplicar("Bordas", mudancasBordas(p, aba, r, t, this.#regiao));
      },
      estrutura: (a) => this.#estrutura(a),
      limpar: (modo) => this.#limpar(modo),
      colar: () => void this.#colarDaAreaDeTransferencia(),
      recortar: () => {
        void this.copiarSelecao().then(() => this.#recortarSelecao());
      },
      pincel: () => {
        this.#pincel = this.#pincel ? null : (this.#estiloAtivo() ?? null);
        this.#atualizarFaixa();
      },
      fonte: (nome) => {
        this.#formatar({ fonte: nome });
        this.#carregarFontes([nome]);
      },
      fontesDoComputador: () => void this.usarFontesDoComputador(),
      tamanhoPasso: (d) => {
        const atual = this.#estiloAtivo()?.tamanho ?? 11;
        const lista = TAMANHOS_DA_FAIXA;
        const prox = d > 0 ? lista.find((n) => n > atual) : [...lista].reverse().find((n) => n < atual);
        if (prox !== undefined) this.#formatar({ tamanho: prox });
      },
      alinharV: (a) => this.#formatar({ alinhamentoV: a }),
      casas: (d) => {
        const atual = this.#estiloAtivo()?.formato ?? "General";
        this.#formatar({ formato: ajustarCasasDecimais(atual, d) });
      },
      autoSoma: () => {
        if (this.#gravar(["autosoma"], () => this.#acoesDeEdicao().autoSoma())) return;
        const aba = this.#aba;
        const p = this.#planilha;
        const r = this.#intervaloUtil();
        if (aba && p && r) this.#aplicar("Soma automática", mudancasAutoSoma(p, aba, r, this.#regiao));
      },
      ordenar: (cresc) => this.#ordenar(cresc),
      ordenarPersonalizado: () => void this.classificarPersonalizado(),
      removerDuplicados: () => void this.removerDuplicados(),
      textoParaColunas: () => void this.textoParaColunas(),
      subtotal: () => void this.subtotal(),
      rastrear: (acao) => this.rastrear(acao),
      protecao: () => void this.alternarProtecao(),
      salvarComSenha: () => void this.salvarComSenha(),
      coresDoTema: (nome) => this.trocarCoresDoTema(nome),
      fontesDoTema: (nome) => this.trocarFontesDoTema(nome),
      planoDeFundo: (por) => (por ? this.#escolherImagem("fundo") : void this.definirPlanoDeFundo(null)),
      alinhar: (como) => {
        const motivo = this.alinharObjetos(como);
        if (motivo) void this.#escolher("Alinhar", motivo, ["OK"]);
      },
      direitaParaEsquerda: () => this.alternarDireitaParaEsquerda(),
      novaJanela: () => void (this.#segunda ? this.fecharNovaJanela() : this.novaJanela()),
      protegerPasta: () => void this.alternarProtecaoDaPasta(),
      bloquearCelulas: () => {
        // com a aba protegida, liberar células seria um jeito de driblar a proteção
        if (protecaoDa(this.#aba)) {
          this.#avisarProtegida();
          return;
        }
        const est = this.#estiloAtivo();
        // a ativa diz o sentido: bloqueada vira liberada e vice-versa, para toda a seleção
        this.#formatar({ bloqueada: est?.bloqueada === false ? undefined : false });
      },
      grafico: (tipo) => void this.inserirGrafico(tipo),
      editarGrafico: () => void this.editarGrafico(),
      filtro: () => this.alternarFiltro(),
      validacao: () => void this.editarValidacao(),
      nomes: () => void this.gerenciarNomes(),
      tabela: (acao) => this.tabela(acao),
      comentario: () => void this.editarComentario(),
      comentar: () => void this.comentar(),
      dinamica: () => void this.tabelaDinamica(),
      atualizarDinamica: () => this.atualizarDinamica(),
      link: () => void this.editarLink(),
      estadoTabela: () => this.#estadoTabela(),
      limparValidacao: () => this.limparValidacao(),
      localizar: (substituir) => this.abrirLocalizar(substituir),
      imagem: () => this.#escolherImagem(),
      imagemNaCelula: () => this.#escolherImagem(true),
      caixasDeSelecao: () => this.inserirCaixas(),
      segmentacao: () => void this.inserirSegmentacao(),
      forma: (tipo) => void this.inserirForma(tipo),
      formatarForma: () => void this.formatarForma(),
      minigrafico: (acao) => {
        if (acao === "editar") void this.editarMinigrafico();
        else if (acao === "limpar") this.limparMinigraficos();
        else void this.inserirMinigrafico(acao);
      },
      condicional: (tipo) => void this.formatarCondicional(tipo),
      limparCondicional: (escopo) => this.limparCondicionais(escopo),
      preencher: (sentido) => this.#preencher(sentido),
      relampago: () => void this.relampago(),
      ocultar: (eixo, ocultar) => {
        if (this.#gravar([`${ocultar ? "ocultar" : "reexibir"} ${eixo}`], () => this.#acoesDeEdicao().ocultar(eixo, ocultar))) return;
        const aba = this.#aba;
        const r = this.#intervalo;
        if (!aba || !r) return;
        this.#executar(ocultarReexibir(aba, eixo, eixo === "linhas" ? r.l1 : r.c1, eixo === "linhas" ? Math.min(r.l2, aba.linhas + 100) : Math.min(r.c2, aba.colunas + 100), ocultar));
      },
      ferramenta: (qual) => this.ferramenta(qual),
      letra: (qual) => this.#letra(qual),
      graficoDinamico: () => void this.inserirGraficoDinamico(),
      mostrarFormulas: () => this.alternarFormulas(),
      calcularAgora: () => this.recalcularTudo(),
      calculoManual: (m) => this.definirCalculoManual(m),
      devolverFoco: () => {
        // a ação abriu uma caixa ou o texto de uma forma: o teclado é dela
        const ativo = document.activeElement;
        if (ativo && this.#raiz.contains(ativo) && ativo.closest("[role=dialog], [role=alertdialog], textarea")) return;
        this.#rolagem.focus({ preventScroll: true });
      },
    };
  }

  #estiloPronto(nome: string): void {
    const proprio = this.#estilosProprios().find((e) => e.nomeEstilo === nome);
    if (proprio) {
      // estilo próprio: aplica a aparência guardada nele (menos a proteção, que é da célula)
      const { bloqueada: _b, formulaOculta: _f, ...ajuste } = proprio;
      this.#formatar(ajuste);
      return;
    }
    const a = ajusteDoEstiloPronto(nome);
    // o nome vai junto: ao salvar, a célula fica com o estilo "Bom" (e não só com as cores dele)
    if (a) this.#formatar({ ...a, nomeEstilo: nome === "Normal" ? undefined : nome, idEstilo: undefined });
  }

  #estiloAtivo(): Estilo | undefined {
    const aba = this.#aba;
    if (!aba || !this.#sel || !this.#planilha) return undefined;
    return this.#planilha.estilos[aba.celulas.get(chave(this.#sel.l, this.#sel.c))?.estilo ?? 0];
  }

  #estadoDeEdicao(): EstadoEdicao {
    const e = this.#estiloAtivo();
    const aba = this.#aba;
    const r = this.#intervalo;
    return {
      podeDesfazer: this.#historico.podeDesfazer,
      podeRefazer: this.#historico.podeRefazer,
      negrito: !!e?.negrito,
      italico: !!e?.italico,
      sublinhado: !!e?.sublinhado,
      tachado: !!e?.tachado,
      fonte: e?.fonte ?? "Calibri",
      fontesLocais: this.#fontesLocais,
      acessoAsFontes: !podeLerFontesDoComputador() ? "indisponivel" : this.#fontesLocais.length ? "liberado" : this.#fontesNegadas ? "negado" : "pedir",
      tamanho: e?.tamanho ?? 11,
      alinhamentoH: e?.alinhamentoH ?? "general",
      alinhamentoV: e?.alinhamentoV ?? "bottom",
      pincelAtivo: this.#pincel !== null,
      quebra: !!e?.quebra,
      formato: e?.formato ?? "General",
      mesclada: !!aba && !!r && aba.mesclagens.some((m) => m.l1 <= r.l2 && m.l2 >= r.l1 && m.c1 <= r.c2 && m.c2 >= r.c1),
      corFonte: e && !e.corAutomatica ? e.cor : "#000000",
      corFundo: e?.fundo ?? "#ffffff",
    };
  }

  // ---- teclado

  #moverDe(p: Posicao, tecla: Tecla, ctrl: boolean, unir: boolean): Posicao {
    const aba = this.#aba!;
    const m = aba.mesclagens.find((mm) => p.l >= mm.l1 && p.l <= mm.l2 && p.c >= mm.c1 && p.c <= mm.c2);
    let de = p;
    if (m && unir) de = tecla === "ArrowDown" ? { l: m.l2, c: p.c } : tecla === "ArrowRight" ? { l: p.l, c: m.c2 } : { l: m.l1, c: m.c1 };
    let n = moverSeta(aba, de, tecla, ctrl);
    n = { l: Math.min(n.l, LIM_LINHAS - 1), c: Math.min(n.c, LIM_COLUNAS - 1) };
    const m2 = unir ? aba.mesclagens.find((mm) => n.l >= mm.l1 && n.l <= mm.l2 && n.c >= mm.c1 && n.c <= mm.c2) : undefined;
    return m2 ? { l: m2.l1, c: m2.c1 } : n;
  }

  #irPara(p: Posicao, estender: boolean): void {
    const aba = this.#aba;
    if (!aba) return;
    // mover com o teclado (ou ir para um endereço) desfaz a seleção múltipla
    this.#outras = [];
    const n = { l: Math.max(0, Math.min(p.l, LIM_LINHAS - 1)), c: Math.max(0, Math.min(p.c, LIM_COLUNAS - 1)) };
    if (estender && this.#sel) this.#foco = n;
    else {
      const m = aba.mesclagens.find((mm) => n.l >= mm.l1 && n.l <= mm.l2 && n.c >= mm.c1 && n.c <= mm.c2);
      this.#sel = m ? { l: m.l1, c: m.c1 } : n;
      this.#foco = this.#sel;
    }
    this.#aoMudarSelecao();
  }

  /** Atalho de comando (os padrões ou os que a pessoa escolheu). `so`: só estes valem agora. */
  #teclarComando(e: KeyboardEvent, so?: readonly string[]): boolean {
    const possiveis = atalhosDaTecla(e);
    if (!possiveis.length) return false;
    const letra = /^Ctrl\+Shift\+([A-Z])$/.exec(possiveis[0]!)?.[1];
    const macro = letra && this.#editavel && !so ? this.#planilha?.macrosProprias?.find((m) => m.atalho?.toUpperCase() === letra) : undefined;
    if (macro) {
      e.preventDefault();
      void this.rodarMacro(macro.nome);
      return true;
    }
    const c = possiveis.map((t) => this.#teclas.get(t)).find(Boolean);
    if (!c || (so && !so.includes(c.id)) || (!this.#editavel && !c.leitura)) return false;
    e.preventDefault();
    if (so) this.#confirmarEdicao();
    c.acao(this.#acoesDaFaixa(), {
      selecionarTudo: () => this.#selecionarTudo(),
      localizar: (sub) => this.abrirLocalizar(sub),
      colarEspecial: () => void this.colarEspecialCompleto(),
      colarValores: () => void this.colarEspecial("valores"),
    }, this.#acoesDeEdicao());
    return true;
  }

  #selecionarTudo(): void {
    const aba = this.#aba;
    if (!aba) return;
    this.#sel = { l: 0, c: 0 };
    this.#foco = { l: Math.max(0, aba.linhas - 1), c: Math.max(0, aba.colunas - 1) };
    this.#aoMudarSelecao();
  }

  /** Atalhos que diferem do padrão: comando → combinações (lista vazia = nenhuma). */
  get atalhos(): AtalhosDoUsuario {
    return structuredClone(this.#atalhos);
  }

  /** Troca os atalhos (`{}` volta ao padrão). Não chama `aoMudarAtalhos` nem guarda no navegador. */
  definirAtalhos(novos: AtalhosDoUsuario): void {
    this.#atalhos = soMudancas(lerAtalhos(novos));
    this.#teclas = mapaDeTeclas(this.#atalhos);
    definirAtalhosDasDicas(this.#atalhos);
    if (this.#faixa) this.#trocarFaixa(true);
    this.#segunda?.v.definirAtalhos(this.#atalhos);
  }

  /** A pessoa mudou os atalhos na janela. */
  #mudarAtalhos(novos: AtalhosDoUsuario): void {
    this.definirAtalhos(novos);
    if (this.#guardaAtalhos) guardarAtalhos(this.#atalhos);
    this.#opcoes.aoMudarAtalhos?.(this.atalhos);
  }

  #teclar(e: KeyboardEvent): void {
    const aba = this.#aba;
    if (!aba) return;
    const ctrl = e.ctrlKey || e.metaKey;
    const k = this.#rtl && e.key === "ArrowLeft" ? "ArrowRight" : this.#rtl && e.key === "ArrowRight" ? "ArrowLeft" : e.key;
    const ed = !!this.#editavel;
    if (!this.#sel && ["ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight", "Home", "End", "PageUp", "PageDown", "Tab", "Enter"].includes(k)) {
      this.#sel = { l: 0, c: 0 };
      this.#foco = { l: 0, c: 0 };
      this.#aoMudarSelecao();
      e.preventDefault();
      return;
    }
    if (ed && this.#graficoSel?.tipo === "forma" && this.#teclarForma(e, this.#graficoSel)) return;
    if (this.#teclarComando(e)) return;
    if (e.altKey && k === "ArrowDown" && this.#regraDaLista()) {
      e.preventDefault();
      this.abrirLista();
      return;
    }
    if (k === "ArrowUp" || k === "ArrowDown" || k === "ArrowLeft" || k === "ArrowRight") {
      e.preventDefault();
      const base = e.shiftKey ? (this.#foco ?? this.#sel!) : this.#sel!;
      this.#irPara(this.#moverDe(base, k, ctrl, !e.shiftKey), e.shiftKey);
      return;
    }
    if (this.#graficoSel && ed && (k === "Delete" || k === "Backspace")) {
      e.preventDefault();
      this.#apagarGrafico();
      return;
    }
    if (this.#graficoSel && k === "Escape") {
      // da forma de dentro para o grupo; do grupo para fora
      const g = this.#graficoSel;
      this.#graficoSel = (g.tipo === "forma" && g.forma.noGrupo && g.irmas.find((o) => o.forma.grupo && o.forma.indice === g.forma.indice)) || null;
      this.#agendar();
      return;
    }
    const ativa = this.#sel;
    if (!ativa) return;
    if (k === "Home") {
      e.preventDefault();
      this.#irPara(ctrl ? { l: 0, c: 0 } : { l: (this.#foco ?? ativa).l, c: 0 }, e.shiftKey);
    } else if (k === "End" && ctrl) {
      e.preventDefault();
      this.#irPara({ l: Math.max(0, aba.linhas - 1), c: Math.max(0, aba.colunas - 1) }, e.shiftKey);
    } else if (k === "PageDown" || k === "PageUp") {
      e.preventDefault();
      const passo = Math.max(1, Math.floor((this.#emCima ? this.#fimY : this.#ch - this.#bordaY(0)) / aba.alturaPadrao) - 1);
      const f = e.shiftKey ? (this.#foco ?? ativa) : ativa;
      this.#irPara({ l: f.l + (k === "PageDown" ? passo : -passo), c: f.c }, e.shiftKey);
    } else if (k === "Enter" || k === "Tab") {
      e.preventDefault();
      const f = this.#foco && !e.shiftKey ? ativa : ativa;
      const r = k === "Enter" ? (e.shiftKey ? "ArrowUp" : "ArrowDown") : e.shiftKey ? "ArrowLeft" : "ArrowRight";
      this.#irPara(this.#moverDe(f, r, false, true), false);
    } else if (k === "F6" && !ctrl && aba.dividir) {
      e.preventDefault();
      this.#proximoPainel();
    } else if (ed && k === "F2") {
      e.preventDefault();
      this.#iniciarEdicao();
    } else if (ed && (k === "Delete" || k === "Backspace")) {
      e.preventDefault();
      if (this.#graficoSel) this.#apagarGrafico();
      else this.#limparSelecao();
    } else if (ed && k === " " && !ctrl && !e.altKey && !e.shiftKey && this.#estiloAtivo()?.caixa && this.#marcarCaixas(this.#celulasDasFaixas())) {
      e.preventDefault();
    } else if (ed && k.length === 1 && !ctrl && !e.altKey) {
      e.preventDefault();
      this.#iniciarEdicao(k);
    }
  }

  // ---- editor de célula

  #textoParaEditar(l: number, c: number): string {
    const aba = this.#aba;
    const p = this.#planilha;
    const cel = aba?.celulas.get(chave(l, c));
    if (!cel || !p) return "";
    if (cel.formula !== undefined) return `=${formulaParaTela(cel.formula, this.#regiao)}`;
    const mz = aba && matrizDaCelula(aba, l, c);
    if (mz) return this.#textoParaEditar(mz.l, mz.c);
    const fmt = p.estilos[cel.estilo]?.formato ?? "General";
    const v = cel.valor;
    if (typeof v === "number") {
      if (formatoEhData(fmt)) return cel.texto;
      if (fmt.includes("%")) return `${String(Math.round(v * 1e10) / 1e8).replace(".", this.#regiao.decimal)}%`;
      return String(v).replace(".", this.#regiao.decimal);
    }
    if (typeof v === "boolean") return v ? "VERDADEIRO" : "FALSO";
    return v === null ? "" : String(v);
  }

  #iniciarEdicao(inicial?: string): void {
    this.#esconderAcoes();
    const aba = this.#aba;
    if (!this.#editavel || !aba || !this.#sel) return;
    const { l, c } = this.#sel;
    const trava = protecaoDa(aba) && this.#planilha ? this.#travaDaCelula(aba, l, c) : null;
    if (trava) {
      if (trava[0]) void this.#abrirIntervalo(trava[0], () => this.#iniciarEdicao(inicial));
      else this.#avisarProtegida();
      return;
    }
    const base = this.#textoParaEditar(l, c);
    this.#editando = { l, c, inicial: inicial === undefined ? base : base };
    this.#editor.value = inicial ?? base;
    this.#editor.style.display = "block";
    this.#conteudo.value = this.#editor.value;
    this.#posicionarEditor();
    this.#garantirVisivel(l, c);
    this.#editor.focus();
    const n = this.#editor.value.length;
    this.#editor.setSelectionRange(n, n);
  }

  #posicionarEditor(): void {
    const e = this.#editando;
    const aba = this.#aba;
    if (!e || !aba) return;
    const { x, y } = this.#geo;
    const fc = Math.min(aba.congelarColunas, x.length - 1);
    const fr = Math.min(aba.congelarLinhas, y.length - 1);
    const sx = this.#sx;
    const sy = this.#sy;
    const m = aba.mesclagens.find((mm) => mm.l1 === e.l && mm.c1 === e.c);
    const c2 = Math.min(m ? m.c2 : e.c, x.length - 2);
    const l2 = Math.min(m ? m.l2 : e.l, y.length - 2);
    const esq = this.#lc + x[e.c]! - (e.c < fc ? 0 : sx);
    const topo = this.#ac + y[e.l]! - (e.l < fr ? 0 : sy);
    const z = this.#zoom;
    const est = this.#estiloAtivo();
    const st = this.#editor.style;
    st.left = `${esq * z}px`;
    // no toque, letra de 16 px ou mais: abaixo disso o iPhone amplia a página ao focar
    const minimo = this.#dedo || this.#compacto ? 16 : 0;
    const altura = Math.max((y[l2 + 1]! - y[e.l]!) * z, minimo && 30);
    // o campo pode ser mais alto que a linha: na última à vista, sobe em vez de passar para baixo do teclado
    st.top = `${minimo && topo * z < this.#rolagem.clientHeight ? Math.min(topo * z, this.#rolagem.clientHeight - altura) : topo * z}px`;
    st.height = `${altura}px`;
    st.font = `${Math.max((est?.tamanho ?? 11) * PX * z, minimo)}px ${pilhaDeFonte(est?.fonte ?? "Calibri")}`;
    // o campo cresce com o texto, até a borda da tela (como no Excel)
    const ctx = this.#canvas.getContext("2d");
    let texto = 0;
    if (ctx) {
      ctx.save();
      ctx.font = st.font;
      texto = ctx.measureText(this.#editor.value).width + 14;
      ctx.restore();
    }
    const larg = Math.max(x[c2 + 1]! - x[e.c]!, 80) * z;
    st.width = `${Math.max(larg, Math.min(texto, this.#rolagem.clientWidth - esq * z - 4))}px`;
  }

  #teclarEditor(e: KeyboardEvent): void {
    const k = this.#rtl && e.key === "ArrowLeft" ? "ArrowRight" : this.#rtl && e.key === "ArrowRight" ? "ArrowLeft" : e.key;
    if (k === "Enter" && (e.ctrlKey || e.metaKey) && e.shiftKey) {
      e.preventDefault();
      e.stopPropagation();
      this.#confirmarMatriz();
    } else if (k === "Enter" || k === "Tab") {
      e.preventDefault();
      e.stopPropagation();
      const r = k === "Enter" ? (e.shiftKey ? "ArrowUp" : "ArrowDown") : e.shiftKey ? "ArrowLeft" : "ArrowRight";
      this.#confirmarEdicao(r);
    } else if (k === "Escape") {
      e.preventDefault();
      this.#cancelarEdicao();
      this.#atualizarBarra();
      this.#rolagem.focus({ preventScroll: true });
    } else if (this.#teclarComando(e, ["inserirFuncao"])) return;
    else if (this.#teclarComando(e, ["salvar", "salvarComo", "imprimir"])) return;
  }

  /** Ctrl+Shift+Enter: fórmula matricial no intervalo selecionado (ou na matriz inteira, se a célula está numa). */
  #confirmarMatriz(): void {
    const ed = this.#editando;
    const aba = this.#aba;
    const p = this.#planilha;
    if (!ed || !aba || !p) return;
    const texto = this.#editor.value;
    const existente = matrizDaCelula(aba, ed.l, ed.c);
    const sel = this.#intervalo;
    const area = existente
      ? { l1: existente.l, c1: existente.c, l2: existente.l + existente.filas - 1, c2: existente.c + existente.cols - 1 }
      : sel && ed.l >= sel.l1 && ed.l <= sel.l2 && ed.c >= sel.c1 && ed.c <= sel.c2 ? sel : { l1: ed.l, c1: ed.c, l2: ed.l, c2: ed.c };
    if ((area.l2 - area.l1 + 1) * (area.c2 - area.c1 + 1) > 100_000) {
      void this.#escolher("Fórmula matricial", "O intervalo é grande demais para uma fórmula matricial.", ["OK"]);
      return;
    }
    const m = mudancasMatriz(p, aba, area, texto, this.#regiao);
    if (!m) {
      this.#confirmarEdicao("ArrowDown");
      return;
    }
    this.#editando = null;
    this.#editor.style.display = "none";
    this.#aplicar("Fórmula matricial", m);
    this.#rolagem.focus({ preventScroll: true });
  }

  #confirmarEdicao(depois?: Tecla): void {
    this.#apontando = null;
    this.#fecharTextoDaForma();
    const ed = this.#editando;
    const aba = this.#aba;
    const p = this.#planilha;
    if (!ed || !aba || !p || this.#cancelando) return;
    const naMatriz = this.#editor.value !== ed.inicial ? matrizDaCelula(aba, ed.l, ed.c) : null;
    if (naMatriz && (naMatriz.filas > 1 || naMatriz.cols > 1)) {
      this.#cancelarEdicao();
      void this.#escolher("Fórmula matricial", "Não é possível alterar só parte de uma matriz. Use Ctrl+Shift+Enter para mudar a matriz inteira, ou selecione toda ela e apague.", ["OK"]);
      return;
    }
    this.#editando = null;
    const texto = this.#editor.value;
    this.#editor.style.display = "none";
    if (texto !== ed.inicial) {
      const m = mudancaTexto(p, aba, ed.l, ed.c, texto, this.#regiao);
      const regra = this.#regraQueBarra(ed.l, ed.c, m);
      if (regra) {
        void this.#avisarInvalido(regra, ed.l, ed.c, m, texto);
        return;
      }
      if (!this.#gravar([linhaEscrever(texto)], () => this.#aplicar("Editar célula", [m]))) this.#aplicar("Editar célula", [m]);
    }
    if (depois) {
      this.#rolagem.focus({ preventScroll: true });
      this.#irPara(this.#moverDe({ l: ed.l, c: ed.c }, depois, false, true), false);
    }
  }

  #cancelarEdicao(): void {
    this.#fecharTextoDaForma();
    if (!this.#editando) return;
    this.#cancelando = true;
    this.#editando = null;
    this.#editor.style.display = "none";
    this.#cancelando = false;
  }

  // ---- área de transferência

  #aoCopiar(e: ClipboardEvent, cortar: boolean): void {
    if (this.#editando) return;
    if (this.#outras.length) {
      e.preventDefault();
      void this.#escolher(cortar ? "Recortar" : "Copiar", "Este comando não pode ser usado em várias seleções. Selecione uma faixa só.", ["OK"]);
      return;
    }
    const texto = this.#textoDaSelecao();
    if (texto === null || !e.clipboardData) return;
    e.clipboardData.setData("text/plain", texto);
    this.#guardarCopia(texto);
    e.preventDefault();
    if (cortar) this.#recortarSelecao();
  }

  /** Depois de copiar: limpa as células e tira os minigráficos delas (Delete sozinho não tira, como no Excel). */
  #recortarSelecao(): void {
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    if (!this.#editavel || !aba || !r) return;
    if (this.#copia?.minis.length) {
      this.#copia.cortada = true;
      this.#aplicar("Limpar", this.#mudancasDeLimpar(aba), { aba, sparklines: semMinigraficos(aba.preservado?.sparklines, r) });
    } else this.#limparSelecao();
  }

  #aoColar(e: ClipboardEvent): void {
    if (!this.#editavel || this.#editando) return;
    const t = e.clipboardData?.getData("text/plain") ?? "";
    if (t === "") return;
    e.preventDefault();
    this.#colarCom(t, "tudo");
  }

  /** Botão direito numa célula (ao editar): copiar, colar, colar especial, estrutura, limpar, nota e link. */
  #menuDeCelula(e: MouseEvent): void {
    if (!this.#editavel || !this.#aba) return;
    const objeto = this.#sobGrafico(e as PointerEvent, this.#aba)?.g;
    if (objeto) {
      e.preventDefault();
      const alvo = (this.#dentroDoGrupo(objeto) && this.#graficoSel?.tipo === "forma" && this.#graficoSel.forma.noGrupo && this.#parteSob(e, this.#aba, objeto)) || objeto;
      this.#graficoSel = alvo;
      this.#menuDeObjeto(e, alvo);
      return;
    }
    const alvo = this.#alvo(e as PointerEvent);
    if (!alvo || alvo.zona !== "celula") return;
    e.preventDefault();
    this.#confirmarEdicao();
    const r = this.#intervalo;
    if (!r || alvo.l < r.l1 || alvo.l > r.l2 || alvo.c < r.c1 || alvo.c > r.c2) {
      this.#sel = { l: alvo.l, c: alvo.c };
      this.#foco = { l: alvo.l, c: alvo.c };
      this.#aoMudarSelecao();
    }
    this.#rolagem.focus({ preventScroll: true });
    this.#abrirMenu(e.clientX, e.clientY, this.#itensDaCelula());
  }

  #itensDaCelula(): Array<[string, () => void]> {
    const itens: Array<[string, () => void]> = [
      ["Recortar", () => void this.copiarSelecao().then(() => this.#recortarSelecao())],
      ["Copiar", () => void this.copiarSelecao()],
      ["Colar", () => void this.#colarDaAreaDeTransferencia()],
      ["Colar só valores", () => void this.colarEspecial("valores")],
      ["Colar só fórmulas", () => void this.colarEspecial("formulas")],
      ["Colar só formatos", () => void this.colarEspecial("formatos")],
      ["Colar especial… (Ctrl+Alt+V)", () => void this.colarEspecialCompleto()],
      ["Inserir células…", () => this.ferramenta("inserirCelulas")],
      ["Excluir células…", () => this.ferramenta("excluirCelulas")],
      ["Inserir linha", () => this.#estrutura("inserirLinha")],
      ["Inserir coluna", () => this.#estrutura("inserirColuna")],
      ["Excluir linha", () => this.#estrutura("excluirLinha")],
      ["Excluir coluna", () => this.#estrutura("excluirColuna")],
      ["Limpar conteúdo", () => this.#limpar("conteudo")],
      ["Nota…", () => void this.editarComentario()],
      ["Link…", () => void this.editarLink()],
    ];
    if (this.#aba?.dinamica && this.#editavel) {
      const def = this.#aba.dinamica;
      const g = this.#sel ? this.#grupoDinamico(this.#aba, this.#sel.l, this.#sel.c) : null;
      itens.unshift(
        ["Editar tabela dinâmica…", () => void this.editarDinamica()],
        ["Atualizar tabela dinâmica", () => this.atualizarDinamica()],
        ...(g ? [[g.recolhido ? "Expandir grupo" : "Recolher grupo", () => this.alternarGrupoDinamico(this.#sel!.l, this.#sel!.c)] as [string, () => void]] : []),
        ...(this.#gruposDinamicos(this.#aba).length ? [["Recolher tudo", () => this.recolherDinamica(true)], ["Expandir tudo", () => this.recolherDinamica(false)]] as Array<[string, () => void]> : []),
        ["Inserir campo calculado…", () => void this.inserirCampoCalculado()],
        ...(def.calculados?.length ? [["Remover campo calculado…", () => void this.removerCampoCalculado()]] as Array<[string, () => void]> : []),
        ["Inserir segmentação de dados…", () => void this.inserirSegmentacao()],
      );
    }
    if (this.#sel && this.#aba && this.#sparklinesDa(this.#aba)?.has(chave(this.#sel.l, this.#sel.c))) itens.push(["Editar minigráfico…", () => void this.editarMinigrafico()], ["Limpar minigráficos", () => this.limparMinigraficos()]);
    // depois da ação o foco volta para a grade (Ctrl+Z, setas etc. continuam valendo)
    return itens.map(([t, f]) => [t, () => { f(); if (!this.#raiz.querySelector("[role=dialog]")) this.#rolagem.focus({ preventScroll: true }); }]);
  }

  /** Guarda as células copiadas (com fórmulas e formatos) para colar dentro da própria planilha. */
  #guardarCopia(texto: string): void {
    this.#gravar(["copiar"], () => {});
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    this.#copia = aba && r ? { texto, dados: copiarCelulas(aba, r), minis: copiarMinigraficos(aba.preservado?.sparklines, r), cortada: false } : null;
  }

  /** Se o texto é o que copiamos daqui, cola as células (fórmulas e formatos); senão cola o texto. */
  #colarCom(texto: string, modo: ModoDeColar): void {
    if (this.#gravar(this.#copia?.texto === texto ? [`colar ${modo === "formulas" ? "fórmulas" : modo}`] : null, () => this.#colarCom(texto, modo))) return;
    const aba = this.#aba;
    const p = this.#planilha;
    const r = this.#intervaloUtil();
    const copia = this.#copia;
    if (!copia || copia.texto !== texto || !this.#editavel || !aba || !p || !r) {
      if (modo !== "formatos") this.colarTexto(texto);
      return;
    }
    const ms = mudancasColar(p, aba, copia.dados, r, modo, this.#regiao);
    if (!ms.length) return;
    this.#aplicar(modo === "tudo" ? "Colar" : "Colar especial", ms, modo === "tudo" ? this.#minigraficosColados(aba, copia, r) : null);
    const nl = copia.dados.celulas.length;
    const nc = copia.dados.celulas[0]?.length ?? 0;
    const unica = nl === 1 && nc === 1;
    this.#sel = { l: r.l1, c: r.c1 };
    this.#foco = unica ? { l: r.l2, c: r.c2 } : { l: r.l1 + nl - 1, c: r.c1 + nc - 1 };
    this.#aoMudarSelecao();
  }

  /** Colar especial: `valores`, `formulas` ou `formatos` do que foi copiado; `tudo` é o colar comum. */
  async colarEspecial(modo: ModoDeColar): Promise<void> {
    try {
      const t = await navigator.clipboard.readText();
      if (t) this.#colarCom(t, modo);
    } catch {
      /* o navegador não deixou ler a área de transferência */
    }
  }

  /**
   * Colar especial (Ctrl+Alt+V): o que colar (tudo, valores, fórmulas, formatos), a conta com o destino
   * (somar, subtrair, multiplicar, dividir), pular vazias e transpor. Vale para o que foi copiado aqui mesmo.
   */
  async colarEspecialCompleto(escolha?: Parameters<typeof mudancasColarEspecial>[4]): Promise<void> {
    const aba = this.#aba;
    const p = this.#planilha;
    const r = this.#intervaloUtil();
    if (!this.#editavel || !aba || !p || !r) return;
    const copia = this.#copia;
    if (!copia) {
      void this.#escolher("Colar especial", "Copie células desta planilha primeiro (Ctrl+C). Para texto de fora, use Ctrl+V ou Ctrl+Shift+V.", ["OK"]);
      return;
    }
    const o = escolha ?? (await this.#dialogoColarEspecial());
    if (!o) return;
    const ms = mudancasColarEspecial(p, aba, copia.dados, r, o, this.#regiao);
    if (!ms.length) return;
    this.#aplicar("Colar especial", ms, o.modo === "tudo" ? this.#minigraficosColados(aba, copia, r, o.transpor) : null);
  }

  #dialogoColarEspecial(): Promise<Parameters<typeof mudancasColarEspecial>[4] | null> {
    return new Promise((responder) => {
      const fundo = document.createElement("div");
      Object.assign(fundo.style, { position: "fixed", inset: "0", zIndex: "1000", display: "flex", alignItems: "center", justifyContent: "center", background: "rgba(0,0,0,.35)" });
      const caixa = document.createElement("form");
      caixa.setAttribute("role", "dialog");
      caixa.setAttribute("aria-label", "Colar especial");
      Object.assign(caixa.style, { display: "flex", flexDirection: "column", gap: "10px", width: "360px", maxWidth: "90%", padding: "16px", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), border: `1px solid ${v("borda")}`, font: "13px system-ui, sans-serif" });
      const grupo = (titulo: string, nome: string, itens: Array<[string, string]>): HTMLFieldSetElement => {
        const f = document.createElement("fieldset");
        Object.assign(f.style, { border: `1px solid ${v("borda")}`, borderRadius: "6px", display: "grid", gridTemplateColumns: "1fr 1fr", gap: "4px", padding: "6px 10px" });
        const l = document.createElement("legend");
        l.textContent = titulo;
        f.append(l);
        itens.forEach(([valor, rotulo], i) => {
          const lab = document.createElement("label");
          const inp = document.createElement("input");
          inp.type = "radio";
          inp.name = nome;
          inp.value = valor;
          inp.checked = i === 0;
          lab.append(inp, ` ${rotulo}`);
          f.append(lab);
        });
        return f;
      };
      const caixinha = (nome: string, rotulo: string): HTMLLabelElement => {
        const lab = document.createElement("label");
        const inp = document.createElement("input");
        inp.type = "checkbox";
        inp.name = nome;
        lab.append(inp, ` ${rotulo}`);
        return lab;
      };
      const titulo = document.createElement("strong");
      titulo.textContent = "Colar especial";
      const botoes = document.createElement("div");
      Object.assign(botoes.style, { display: "flex", gap: "8px", justifyContent: "flex-end" });
      const ok = document.createElement("button");
      ok.type = "submit";
      ok.textContent = "OK";
      const cancelar = document.createElement("button");
      cancelar.type = "button";
      cancelar.textContent = "Cancelar";
      botoes.append(cancelar, ok);
      caixa.append(
        titulo,
        grupo("Colar", "modo", [["tudo", "Tudo"], ["valores", "Valores"], ["formulas", "Fórmulas"], ["formatos", "Formatos"]]),
        grupo("Operação", "operacao", [["nenhuma", "Nenhuma"], ["somar", "Somar"], ["subtrair", "Subtrair"], ["multiplicar", "Multiplicar"], ["dividir", "Dividir"]]),
        caixinha("pularVazias", "Ignorar células em branco"),
        caixinha("transpor", "Transpor"),
        botoes,
      );
      const fechar = (x: Parameters<typeof mudancasColarEspecial>[4] | null): void => {
        fundo.remove();
        this.#rolagem.focus({ preventScroll: true });
        responder(x);
      };
      caixa.addEventListener("submit", (e) => {
        e.preventDefault();
        const d = new FormData(caixa);
        fechar({ modo: d.get("modo") as ModoDeColar, operacao: d.get("operacao") as OperacaoColar, pularVazias: d.get("pularVazias") === "on", transpor: d.get("transpor") === "on" });
      });
      cancelar.addEventListener("click", () => fechar(null));
      caixa.addEventListener("keydown", (e) => {
        e.stopPropagation();
        if (e.key === "Escape") fechar(null);
      });
      fundo.append(caixa);
      this.#raiz.append(fundo);
      caixa.querySelector("input")?.focus();
    });
  }

  /** Cola texto (tabulação entre colunas, quebra de linha entre linhas) a partir da célula selecionada. */
  colarTexto(texto: string): void {
    const aba = this.#aba;
    const p = this.#planilha;
    const r = this.#intervaloUtil();
    if (!this.#editavel || !aba || !p || !r) return;
    const m = deTSV(texto);
    if (m.length === 0) return;
    const mudancas: Mudanca[] = [];
    const unico = m.length === 1 && m[0]!.length === 1;
    const alvo = unico ? r : { l1: r.l1, c1: r.c1, l2: Math.min(r.l1 + m.length - 1, LIM_LINHAS - 1), c2: Math.min(r.c1 + Math.max(...m.map((x) => x.length)) - 1, LIM_COLUNAS - 1) };
    for (let l = alvo.l1; l <= alvo.l2; l++) {
      for (let c = alvo.c1; c <= alvo.c2; c++) {
        const linha = m[unico ? 0 : l - alvo.l1];
        const t = unico ? m[0]![0]! : linha?.[c - alvo.c1];
        if (t === undefined) continue;
        mudancas.push(mudancaTexto(p, aba, l, c, t, this.#regiao));
      }
    }
    if (!mudancas.length) return;
    // autoajuste: coluna ainda na largura padrão alarga para caber o que foi colado (nunca estreita); é o mesmo passo do Ctrl+Z
    const ctx = this.#canvas.getContext("2d");
    const larguras = new Map<number, number>();
    if (ctx) {
      for (const m of mudancas) {
        const cel = m.depois;
        const v = m.chave.indexOf(",");
        const c = +m.chave.slice(v + 1);
        if (!cel || cel.texto === "" || aba.largurasColunas.has(c)) continue;
        const est = p.estilos[cel.estilo];
        if (!est || est.quebra) continue;
        ctx.font = fonteCss(est);
        const w = larguraIdeal([Math.max(...cel.texto.split("\n").map((t) => ctx.measureText(t).width))]);
        if (w > aba.larguraPadrao && w > (larguras.get(c) ?? 0)) larguras.set(c, Math.min(w, 500));
      }
    }
    const cmd = comandoCelulas("Colar", mudancas);
    if (larguras.size) {
      this.#executar({
        rotulo: "Colar",
        afetadas: cmd.afetadas,
        soEstilo: false,
        fazer: () => {
          cmd.fazer();
          for (const [c, w] of larguras) aba.largurasColunas.set(c, w);
          this.#montarGeometria(aba);
        },
        desfazer: () => {
          for (const c of larguras.keys()) aba.largurasColunas.delete(c);
          cmd.desfazer();
          this.#montarGeometria(aba);
        },
      });
    } else this.#executar(cmd);
    this.#sel = { l: alvo.l1, c: alvo.c1 };
    this.#foco = { l: alvo.l2, c: alvo.c2 };
    this.#aoMudarSelecao();
  }

  #atualizarFaixa(): void {
    const aba = this.#aba;
    this.#faixa?.atualizar({
      zoom: this.#zoom,
      grade: this.#grade ?? aba?.mostrarGrade ?? true,
      cabecalhos: this.#cabecalhos,
      barraDeFormula: this.#barraVisivel,
      congelado: !!aba && (aba.congelarLinhas > 0 || aba.congelarColunas > 0),
      temSelecao: this.#sel !== null,
      paginas: this.#verPaginas,
      dividida: !!aba?.dividir,
      mostrarFormulas: this.#mostrandoFormulas,
      calculoManual: !!this.#planilha?.calculoManual,
      escuro: this.#nomeTema === "escuro",
      edicao: this.#editavel ? this.#estadoDeEdicao() : undefined,
    });
  }

  /** Duplo clique na divisa: ajusta ao conteúdo (como no Excel). */
  #duploClique(e: MouseEvent): void {
    if (this.#sobAlca(e)) {
      this.#preencherAteAVizinha();
      return;
    }
    const aba = this.#aba;
    const planilha = this.#planilha;
    const ctx = this.#canvas.getContext("2d");
    const d = this.#divisaSob(e as PointerEvent);
    const sob = !d && this.#editavel && aba ? this.#sobGrafico(e as PointerEvent, aba)?.g : undefined;
    const objeto = (sob && aba && this.#parteSob(e, aba, sob)) ?? sob;
    if (objeto?.tipo === "controle") {
      if (objeto === this.#graficoSel) this.ferramenta("formatarControle");
      return; // clicar depressa num controle não edita a célula de baixo
    }
    if (objeto?.tipo === "forma") {
      if (ehLinha(objeto.forma)) void this.formatarForma();
      else this.#escreverNaForma(objeto);
      return;
    }
    // dois cliques num gráfico: editar gráfico
    if (!d && this.#editavel && aba && this.graficoSelecionado && this.#sobGrafico(e as PointerEvent, aba)?.g === this.graficoSelecionado) {
      void this.editarGrafico();
      return;
    }
    if (!d && this.#editavel && aba && this.#alvo(e as PointerEvent)?.zona === "celula") {
      // tabela dinâmica: dois cliques no rótulo de um grupo recolhem ou expandem (como no Excel)
      const a = this.#alvo(e as PointerEvent)!;
      if (aba.dinamica && this.#grupoDinamico(aba, a.l, a.c)) {
        this.alternarGrupoDinamico(a.l, a.c);
        return;
      }
      this.#iniciarEdicao();
      return;
    }
    if (!d || !aba || !planilha || !ctx) return;
    this.#arraste = null;
    const antes = this.#fotoDaVista(aba);
    if (d.tipo === "col") this.#ajustarColuna(aba, planilha, ctx, d.indice);
    else this.#ajustarLinha(aba, planilha, ctx, d.indice);
    this.#montarGeometria(aba);
    this.#agendar();
    this.#registrarVista(d.tipo === "col" ? "Ajustar coluna" : "Ajustar linha", aba, antes);
  }

  /** O que está sob o ponteiro: célula, cabeçalho de coluna/linha ou o canto. `preso` mantém dentro da área (ao arrastar). */
  #alvo(e: PointerEvent, preso = false): { l: number; c: number; zona: "celula" | "coluna" | "linha" | "canto" } | null {
    const aba = this.#aba;
    if (!aba) return null;
    const r = this.#rolagem.getBoundingClientRect();
    let px = (this.#clienteX(e) - r.left) / this.#zoom;
    let py = (e.clientY - r.top) / this.#zoom;
    if (preso) {
      px = Math.min(Math.max(px, this.#lc + this.#bordaX(0)), this.#fimX - 1);
      py = Math.min(Math.max(py, this.#ac + this.#bordaY(0)), this.#fimY - 1);
    } else if (px < 0 || py < 0 || px > this.#cw || py > this.#ch) return null;
    const { x, y } = this.#geo;
    const sx = this.#sx;
    const sy = this.#sy;
    const fc = aba.congelarColunas;
    const fr = aba.congelarLinhas;
    const gx = Math.max(0, px - this.#lc);
    const gy = Math.max(0, py - this.#ac);
    const c = gx < x[fc]! ? buscar(x, gx) : buscar(x, gx + sx);
    const l = gy < y[fr]! ? buscar(y, gy) : buscar(y, gy + sy);
    if (px < this.#lc && py < this.#ac) return { l: 0, c: 0, zona: "canto" };
    if (py < this.#ac) return { l: 0, c, zona: "coluna" };
    if (px < this.#lc) return { l, c: 0, zona: "linha" };
    return { l, c, zona: "celula" };
  }

  #clicar(e: PointerEvent): void {
    this.#esconderAcoes();
    this.#modoPreencher = false;
    const aba = this.#aba;
    const alvo = this.#alvo(e);
    if (!aba || !alvo) return;
    this.#zonaInicial = alvo.zona;
    this.#confirmarEdicao();
    this.#rolagem.focus({ preventScroll: true });
    if (alvo.zona === "celula" && e.button === 0 && (!this.#editavel || e.ctrlKey || e.metaKey)) {
      const link = this.#linkEm(alvo.l, alvo.c);
      if (link) {
        this.abrirLink(link);
        return;
      }
    }
    let nova: Posicao;
    let foco: Posicao;
    if (alvo.zona === "canto") {
      nova = { l: 0, c: 0 };
      foco = { l: Math.max(0, aba.linhas - 1), c: Math.max(0, aba.colunas - 1) };
    } else if (alvo.zona === "coluna") {
      nova = { l: 0, c: alvo.c };
      foco = { l: LIM_LINHAS - 1, c: alvo.c };
    } else if (alvo.zona === "linha") {
      nova = { l: alvo.l, c: 0 };
      foco = { l: alvo.l, c: LIM_COLUNAS - 1 };
    } else {
      // Dentro de uma mesclagem, a seleção vai para a célula de origem.
      const m = aba.mesclagens.find((mm) => alvo.l >= mm.l1 && alvo.l <= mm.l2 && alvo.c >= mm.c1 && alvo.c <= mm.c2);
      nova = m ? { l: m.l1, c: m.c1 } : { l: alvo.l, c: alvo.c };
      foco = nova;
    }
    const somar = (e.ctrlKey || e.metaKey) && e.button === 0 && this.#editavel && !e.shiftKey;
    if (somar) {
      // Ctrl + clique: a faixa atual fica guardada e começa outra
      const atual = this.#intervalo;
      if (atual) this.#outras.push(atual);
    } else if (e.button === 0) this.#outras = [];
    if (e.shiftKey && this.#sel && alvo.zona === "celula") this.#foco = alvo.l === nova.l && alvo.c === nova.c ? nova : { l: alvo.l, c: alvo.c };
    else {
      this.#sel = nova;
      this.#foco = foco;
    }
    this.#selecionando = e.button === 0;
    if (this.#selecionando) {
      try {
        this.#rolagem.setPointerCapture(e.pointerId);
      } catch {
        // dedo já levantado (toque simples): nada a capturar
      }
    }
    this.#aoMudarSelecao();
  }

  /** Seleção atual como intervalo (já ampliado para conter mesclagens por inteiro). */
  get #intervalo(): Intervalo | null {
    const aba = this.#aba;
    if (!aba || !this.#sel) return null;
    const r = intervaloEntre(this.#sel, this.#foco ?? this.#sel);
    // coluna ou linha inteira não cresce por causa de um título mesclado (como no Excel): "Excluir coluna" apagaria as vizinhas
    if ((r.l1 === 0 && r.l2 >= LIM_LINHAS - 1) || (r.c1 === 0 && r.c2 >= LIM_COLUNAS - 1)) return r;
    return expandirMesclagens(aba, r);
  }

  #aoMudarSelecao(): void {
    const aba = this.#aba;
    if (aba) {
      const { x, y } = this.#geo;
      const f = this.#foco ?? this.#sel;
      if (f && (f.l + 5 >= y.length - 1 || f.c + 3 >= x.length - 1)) this.#montarGeometria(aba);
      // coluna, linha ou planilha inteira: a tela não vai atrás do fim da seleção (-1 = não rolar nesse sentido)
      const tudo = this.#selecionando && this.#zonaInicial === "canto";
      if (f) this.#garantirVisivel(tudo || f.l >= LIM_LINHAS - 1 ? -1 : f.l, tudo || f.c >= LIM_COLUNAS - 1 ? -1 : f.c);
    }
    this.#atualizarBarra();
    this.#mostrarMensagemDeEntrada();
    this.#agendar();
  }

  /** Rola a tela para a célula aparecer (respeitando os painéis congelados); -1 não rola naquele sentido. */
  #garantirVisivel(l: number, c: number): void {
    const aba = this.#aba;
    if (!aba) return;
    const { x, y } = this.#geo;
    const fc = Math.min(aba.congelarColunas, x.length - 1);
    const fr = Math.min(aba.congelarLinhas, y.length - 1);
    const ci = Math.min(c, x.length - 2);
    const li = Math.min(l, y.length - 2);
    if (ci >= fc) {
      let sx = this.#sx;
      if (sx > x[ci]! - this.#bordaX(x[fc]!)) sx = x[ci]! - this.#bordaX(x[fc]!);
      else if (sx < this.#lc + x[ci + 1]! - this.#fimX) sx = this.#lc + x[ci + 1]! - this.#fimX;
      this.#rolarX(sx);
    }
    if (li >= fr) {
      let sy = this.#sy;
      if (sy > y[li]! - this.#bordaY(y[fr]!)) sy = y[li]! - this.#bordaY(y[fr]!);
      else if (sy < this.#ac + y[li + 1]! - this.#fimY) sy = this.#ac + y[li + 1]! - this.#fimY;
      this.#rolarY(sy);
    }
  }

  /** "B3, 1.234,50. Fórmula =SOMA(A1:A2). Nota de Ana: ..." — o que o leitor de tela fala ao mudar de célula. */
  #descreverCelula(): string {
    const aba = this.#aba;
    const a = this.#sel;
    if (!aba || !a) return "";
    const cel = aba.celulas.get(chave(a.l, a.c));
    const end = `${indiceParaColuna(a.c)}${a.l + 1}`;
    const partes = [end, cel && (cel.texto || cel.formula !== undefined) ? cel.texto || "vazia" : "vazia"];
    if (cel?.formula !== undefined) partes.push(`fórmula =${formulaParaTela(cel.formula, this.#regiao)}`);
    const nota = aba.comentarios?.get(chave(a.l, a.c));
    if (nota) partes.push(`nota${nota.autor ? ` de ${nota.autor}` : ""}: ${nota.texto}`);
    if (aba.links?.get(chave(a.l, a.c))) partes.push("link");
    if (aba.validacoes && validacaoDaCelula(aba, a.l, a.c)?.tipo === "list") partes.push("lista suspensa, Alt mais seta para baixo");
    const r = this.#intervalo;
    if (r && (r.l1 !== r.l2 || r.c1 !== r.c2)) partes.push(`seleção ${indiceParaColuna(r.c1)}${r.l1 + 1} a ${indiceParaColuna(r.c2)}${r.l2 + 1}`);
    return partes.join(". ");
  }

  #atualizarBarra(): void {
    this.#barraMexida = false;
    this.#enviarCursor();
    this.#atualizarFaixa();
    const texto = this.#descreverCelula();
    if (texto !== this.#ultimoAnuncio) {
      this.#ultimoAnuncio = texto;
      this.#anuncio.textContent = texto;
    }
    const aba = this.#aba;
    if (!this.#sel || !aba) {
      this.#endereco.value = "";
      this.#conteudo.value = "";
      return;
    }
    const r = this.#intervalo;
    const ini = `${indiceParaColuna(this.#sel.c)}${this.#sel.l + 1}`;
    this.#endereco.value = r && (r.l1 !== r.l2 || r.c1 !== r.c2) && !(this.#foco === null) && r.l2 < 99_000 && r.c2 < 900 ? `${indiceParaColuna(r.c1)}${r.l1 + 1}:${indiceParaColuna(r.c2)}${r.l2 + 1}` : ini;
    const t = this.#textoParaEditar(this.#sel.l, this.#sel.c);
    // como no Excel: a fórmula matricial aparece entre chaves na barra
    this.#conteudo.value = matrizDaCelula(aba, this.#sel.l, this.#sel.c) ? `{${t}}` : t;
  }

  /** Grava na célula ativa o que foi digitado na barra de fórmulas. Devolve false se uma validação barrou. */
  #gravarBarra(): boolean {
    const aba = this.#aba;
    const p = this.#planilha;
    const a = this.#sel;
    if (!this.#editavel || !this.#barraMexida || !aba || !p || !a) return true;
    const texto = this.#conteudo.value;
    this.#barraMexida = false;
    const mz = matrizDaCelula(aba, a.l, a.c);
    if (mz && (mz.filas * mz.cols > 1 || texto.trim().startsWith("{="))) {
      // a barra mostra {=...}: sem as chaves, mexer na matriz é mexer nela inteira
      const sem = /^\{(=[\s\S]*)\}$/.exec(texto.trim())?.[1] ?? texto;
      if (sem === this.#textoParaEditar(a.l, a.c)) return true;
      const m = mudancasMatriz(p, aba, { l1: mz.l, c1: mz.c, l2: mz.l + mz.filas - 1, c2: mz.c + mz.cols - 1 }, sem, this.#regiao);
      if (!m) {
        void this.#escolher("Fórmula matricial", "Não é possível alterar só parte de uma matriz. Selecione toda ela e apague.", ["OK"]);
        return false;
      }
      this.#aplicar("Fórmula matricial", m);
      return true;
    }
    if (texto === this.#textoParaEditar(a.l, a.c)) return true;
    const m = mudancaTexto(p, aba, a.l, a.c, texto, this.#regiao);
    const regra = this.#regraQueBarra(a.l, a.c, m);
    if (regra) {
      void this.#avisarInvalido(regra, a.l, a.c, m, texto);
      return false;
    }
    if (!this.#gravar([linhaEscrever(texto)], () => this.#aplicar("Editar célula", [m]))) this.#aplicar("Editar célula", [m]);
    return true;
  }

  /** Enter na barra de fórmulas: grava na célula ativa e desce. */
  #confirmarBarra(): void {
    const a = this.#sel;
    if (!this.#editavel || !this.#aba || !a) return;
    if (!this.#gravarBarra()) return;
    this.#rolagem.focus({ preventScroll: true });
    this.#irPara(this.#moverDe(a, "ArrowDown", false, true), false);
  }

  #cancelarBarra(): void {
    this.#atualizarBarra();
    this.#rolagem.focus({ preventScroll: true });
  }

  /** Define (ou troca) um nome para um intervalo da aba atual; sem `intervalo`, usa a seleção. Devolve o motivo da recusa ou null. */
  definirNome(nome: string, intervalo?: Intervalo, soNestaAba = false): string | null {
    const p = this.#planilha;
    const aba = this.#aba;
    const r = intervalo ?? this.#intervaloUtil();
    if (!p || !aba || !r || !this.#editavel) return "Não dá para definir nomes agora.";
    const erro = erroDoNomeDefinido(nome);
    if (erro) return erro;
    this.#executar(comandoDefinirNome(p, nome, refDoIntervalo(aba, r), soNestaAba ? aba : null));
    return null;
  }

  /** Como `definirNome`, mas com a referência escrita (ex.: `Dados!$A$1:$B$5`, `1.5`, `SOMA(A1:A3)`), no formato da tela. */
  definirNomeComRef(nome: string, refDaTela: string, soNestaAba = false): string | null {
    const p = this.#planilha;
    if (!p || !this.#editavel) return "Não dá para definir nomes agora.";
    const erro = erroDoNomeDefinido(nome);
    if (erro) return erro;
    const ref = formulaDeTela(refDaTela.trim().replace(/^=/, ""), this.#regiao);
    if (!ref) return "A referência não é válida. Exemplos: Dados!$A$1:$B$5, 1,5 ou SOMA(A1:A3).";
    this.#executar(comandoDefinirNome(p, nome, ref, soNestaAba ? this.#aba : null));
    return null;
  }

  /** Janela com todos os nomes: trocar a referência, excluir e criar. Cada mudança entra no histórico (Ctrl+Z). */
  gerenciarNomes(): Promise<void> {
    const p = this.#planilha;
    if (!p || !this.#editavel) return Promise.resolve();
    this.#confirmarEdicao();
    return new Promise((fim) => {
      const fundo = document.createElement("div");
      Object.assign(fundo.style, { position: "fixed", inset: "0", zIndex: "1000", display: "flex", alignItems: "center", justifyContent: "center", background: "rgba(0,0,0,.35)" });
      const caixa = document.createElement("div");
      caixa.setAttribute("role", "dialog");
      caixa.setAttribute("aria-label", "Gerenciador de nomes");
      Object.assign(caixa.style, { display: "flex", flexDirection: "column", gap: "10px", width: "640px", maxWidth: "94%", maxHeight: "86%", padding: "16px", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), boxShadow: "0 10px 30px rgba(0,0,0,.35)", font: "13px system-ui, sans-serif" });
      const estiloCampo = { padding: "5px 8px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", minWidth: "0" };
      const botao = (texto: string): HTMLButtonElement => {
        const b = document.createElement("button");
        b.type = "button";
        b.textContent = texto;
        Object.assign(b.style, { padding: "4px 10px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", cursor: "pointer" });
        return b;
      };
      const aviso = document.createElement("div");
      aviso.setAttribute("role", "alert");
      aviso.style.color = "#d13438";
      const lista = document.createElement("div");
      Object.assign(lista.style, { display: "flex", flexDirection: "column", gap: "6px", overflow: "auto", minHeight: "60px" });
      const aoTeclar = (e: KeyboardEvent): void => {
        if (e.key === "Escape") {
          e.stopPropagation();
          sair();
        }
      };
      // no documento (e não na janela): o foco some quando a lista é redesenhada
      document.addEventListener("keydown", aoTeclar, true);
      const sair = (): void => {
        document.removeEventListener("keydown", aoTeclar, true);
        fundo.remove();
        this.#rolagem.focus({ preventScroll: true });
        fim();
      };
      const desenhar = (): void => {
        lista.replaceChildren();
        const itens = [
          ...(this.#planilha?.abas.flatMap((a) => (a.nomes ?? []).map((x) => ({ ...x, aba: a }))) ?? []),
          ...(this.#planilha?.nomes ?? []).map((x) => ({ ...x, aba: null as Aba | null })),
        ];
        if (!itens.length) {
          const vazio = document.createElement("div");
          vazio.textContent = "Nenhum nome definido ainda. Crie um abaixo ou digite um nome na caixa de nome.";
          vazio.style.opacity = "0.75";
          lista.append(vazio);
        }
        for (const it of itens) {
          const linha = document.createElement("div");
          linha.dataset.u2Ficha = "";
          Object.assign(linha.style, { display: "grid", gridTemplateColumns: "130px 1fr 110px auto auto", gap: "6px", alignItems: "center" });
          const nome = document.createElement("input");
          nome.value = it.nome;
          nome.setAttribute("aria-label", `Nome ${it.nome}`);
          Object.assign(nome.style, estiloCampo, { fontWeight: "600" });
          const ref = document.createElement("input");
          ref.value = formulaParaTela(it.ref, this.#regiao);
          ref.setAttribute("aria-label", `Refere-se a, nome ${it.nome}`);
          Object.assign(ref.style, estiloCampo);
          const escopo = document.createElement("span");
          escopo.textContent = it.aba ? it.aba.nome : "Pasta de trabalho";
          escopo.style.opacity = "0.75";
          escopo.style.overflow = "hidden";
          escopo.style.textOverflow = "ellipsis";
          const salvar = botao("Salvar");
          salvar.addEventListener("click", () => {
            const novoNome = nome.value.trim();
            const mudaNome = novoNome !== it.nome;
            const mudaRef = formulaDeTela(ref.value.trim().replace(/^=/, ""), this.#regiao) !== it.ref;
            if (!mudaNome && !mudaRef) return;
            const alvo = it.aba;
            let erro: string | null = null;
            if (mudaRef && alvo && alvo !== this.#aba) erro = "Para trocar a referência de um nome de outra aba, vá até ela.";
            if (!erro && mudaNome && this.#planilha) {
              erro = erroDeRenomear(this.#planilha, it.nome, novoNome, alvo);
              if (!erro) this.#executar(comandoRenomearNome(this.#planilha, it.nome, novoNome, alvo));
            }
            if (!erro && mudaRef) erro = this.definirNomeComRef(novoNome, ref.value, !!alvo);
            aviso.textContent = erro ?? "";
            if (!erro || mudaNome) desenhar();
          });
          const excluir = botao("Excluir");
          excluir.addEventListener("click", () => {
            const c = this.#planilha ? comandoExcluirNome(this.#planilha, it.nome, it.aba) : null;
            if (c) this.#executar(c);
            aviso.textContent = "";
            desenhar();
          });
          linha.append(nome, ref, escopo, salvar, excluir);
          lista.append(linha);
        }
      };
      // criar
      const novo = document.createElement("form");
      novo.dataset.u2Ficha = "";
      Object.assign(novo.style, { display: "grid", gridTemplateColumns: "130px 1fr 110px auto", gap: "6px", alignItems: "center", borderTop: `1px solid ${v("borda")}`, paddingTop: "10px" });
      const nNome = document.createElement("input");
      nNome.placeholder = tr("Novo nome");
      nNome.setAttribute("aria-label", "Novo nome");
      const nRef = document.createElement("input");
      nRef.placeholder = tr("Refere-se a");
      nRef.setAttribute("aria-label", "Refere-se a (novo nome)");
      const sel = this.#intervaloUtil();
      if (sel && this.#aba) nRef.value = formulaParaTela(refDoIntervalo(this.#aba, sel), this.#regiao);
      const nEscopo = document.createElement("select");
      nEscopo.setAttribute("aria-label", "Escopo do novo nome");
      nEscopo.append(new Option("Pasta de trabalho", "pasta"), new Option("Esta aba", "aba"));
      for (const o of Array.from(nEscopo.options)) Object.assign(o.style, { background: v("faixaBg"), color: v("botaoTexto") });
      for (const el of [nNome, nRef, nEscopo]) Object.assign(el.style, estiloCampo);
      const criar = botao("Criar");
      criar.type = "submit";
      novo.append(nNome, nRef, nEscopo, criar);
      novo.addEventListener("submit", (e) => {
        e.preventDefault();
        const erro = this.definirNomeComRef(nNome.value.trim(), nRef.value, nEscopo.value === "aba");
        aviso.textContent = erro ?? "";
        if (!erro) {
          nNome.value = "";
          desenhar();
        }
      });
      const rodape = document.createElement("div");
      Object.assign(rodape.style, { display: "flex", justifyContent: "flex-end" });
      const fechar = botao("Fechar");
      fechar.addEventListener("click", sair);
      rodape.append(fechar);
      const titulo = document.createElement("strong");
      titulo.textContent = "Gerenciador de nomes";
      caixa.append(titulo, lista, aviso, novo, rodape);
      fundo.append(caixa);
      fundo.addEventListener("pointerdown", (e) => e.target === fundo && sair());
      desenhar();
      this.#raiz.append(fundo);
      nNome.focus();
    });
  }

  excluirNome(nome: string): boolean {
    const p = this.#planilha;
    const c = p && this.#editavel ? comandoExcluirNome(p, nome, this.#aba) : null;
    if (!c) return false;
    this.#executar(c);
    return true;
  }

  /** Os nomes que valem na aba atual (os da aba primeiro). */
  get nomes(): Array<{ nome: string; ref: string; escopo: "aba" | "pasta" }> {
    return [
      ...(this.#aba?.nomes ?? []).map((x) => ({ ...x, escopo: "aba" as const })),
      ...(this.#planilha?.nomes ?? []).map((x) => ({ ...x, escopo: "pasta" as const })),
    ];
  }

  /** Caixa de nome: "B7", "A1:C5", um nome definido (vai até ele) ou um nome novo (define para a seleção). */
  #irParaEndereco(texto: string): void {
    const t = texto.trim().replace(/\$/g, "");
    const p = this.#planilha;
    if (p && /^[A-Za-zÀ-ÿ_\\][\wÀ-ÿ.\\]*$/.test(t) && !/^[A-Za-z]{1,3}\d{1,7}$/.test(t)) {
      const d = acharNome(p, t, this.#aba) ? destinoDoNome(p, t, this.#aba) : null;
      if (d) {
        if (p.abas[d.aba] !== this.#aba && !p.abas[d.aba]!.oculta) this.#trocarAba(d.aba);
        this.#sel = { l: d.intervalo.l1, c: d.intervalo.c1 };
        this.#foco = { l: d.intervalo.l2, c: d.intervalo.c2 };
        this.#rolagem.focus({ preventScroll: true });
        this.#aoMudarSelecao();
        return;
      }
      if (this.#editavel && !acharNome(p, t, this.#aba) && !erroDoNomeDefinido(t)) {
        this.definirNome(t);
        this.#atualizarBarra();
        this.#rolagem.focus({ preventScroll: true });
        return;
      }
    }
    if (!/^[A-Za-z]{1,3}\d{1,7}(:[A-Za-z]{1,3}\d{1,7})?$/.test(t)) {
      this.#atualizarBarra();
      return;
    }
    const [a, b] = t.split(":") as [string, string?];
    const i = lerReferencia(a);
    const f = lerReferencia(b ?? a);
    this.#sel = { l: Math.min(i.l, LIM_LINHAS - 1), c: Math.min(i.c, LIM_COLUNAS - 1) };
    this.#foco = { l: Math.min(f.l, LIM_LINHAS - 1), c: Math.min(f.c, LIM_COLUNAS - 1) };
    this.#rolagem.focus({ preventScroll: true });
    this.#aoMudarSelecao();
  }

  #agendar(): void {
    cancelAnimationFrame(this.#quadro);
    this.#quadro = requestAnimationFrame(() => this.#desenhar());
  }

  #desenhar(): void {
    const aba = this.#aba;
    const planilha = this.#planilha;
    const area = this.#canvas.parentElement!;
    const dpr = window.devicePixelRatio || 1;
    const z = this.#zoom;
    const w = area.clientWidth / z;
    const h = area.clientHeight / z;
    if (this.#canvas.width !== Math.round(area.clientWidth * dpr) || this.#canvas.height !== Math.round(area.clientHeight * dpr)) {
      this.#canvas.width = Math.round(area.clientWidth * dpr);
      this.#canvas.height = Math.round(area.clientHeight * dpr);
    }
    const ctx = this.#canvas.getContext("2d");
    if (!ctx) return;
    this.#prepararEspelho(ctx);
    ctx.setTransform(dpr * z, 0, 0, dpr * z, 0, 0);
    ctx.fillStyle = this.#t.fundo;
    ctx.fillRect(0, 0, w, h);
    if (!aba || !planilha) return;

    if (this.#divisao) {
      this.#desenharDividida(ctx, aba, planilha, w, h);
      this.#posicionarFlutuantes();
      return;
    }
    const larguraVisivel = this.#cw;
    const alturaVisivel = this.#ch;
    const sx = this.#sx;
    const sy = this.#sy;
    const { x, y } = this.#geo;
    const fc = Math.min(aba.congelarColunas, x.length - 1);
    const fr = Math.min(aba.congelarLinhas, y.length - 1);
    const nCol = x.length - 1;
    const nLin = y.length - 1;
    const fx = (c: number): number => this.#lc + x[c]! - (c < fc ? 0 : sx);
    const fy = (l: number): number => this.#ac + y[l]! - (l < fr ? 0 : sy);

    const colIni = buscar(x, x[fc]! + sx);
    const colFim = Math.min(nCol - 1, buscar(x, sx + larguraVisivel));
    const linIni = buscar(y, y[fr]! + sy);
    const linFim = Math.min(nLin - 1, buscar(y, sy + alturaVisivel));

    const quadrantes: Array<{ l1: number; l2: number; c1: number; c2: number; clip: [number, number, number, number] }> = [
      { l1: linIni, l2: linFim, c1: colIni, c2: colFim, clip: [this.#lc + x[fc]!, this.#ac + y[fr]!, w, h] },
    ];
    if (fc > 0) quadrantes.push({ l1: linIni, l2: linFim, c1: 0, c2: fc - 1, clip: [this.#lc, this.#ac + y[fr]!, x[fc]!, h] });
    if (fr > 0) quadrantes.push({ l1: 0, l2: fr - 1, c1: colIni, c2: colFim, clip: [this.#lc + x[fc]!, this.#ac, w, y[fr]!] });
    if (fr > 0 && fc > 0) quadrantes.push({ l1: 0, l2: fr - 1, c1: 0, c2: fc - 1, clip: [this.#lc, this.#ac, x[fc]!, y[fr]!] });

    for (const q of quadrantes) {
      ctx.save();
      ctx.beginPath();
      ctx.rect(q.clip[0], q.clip[1], q.clip[2] - (q.clip[0] === this.#lc && q.clip[2] !== w ? 0 : 0), q.clip[3]);
      ctx.clip();
      this.#desenharRegiao(ctx, aba, planilha.estilos, q.l1, q.l2, q.c1, q.c2, fx, fy, larguraVisivel, alturaVisivel);
      ctx.restore();
    }

    this.#desenharGraficos(ctx, aba, planilha);
    this.#pintarRisco(ctx, aba);

    // linhas de separação dos painéis congelados
    ctx.strokeStyle = this.#t.separador;
    ctx.lineWidth = 1;
    if (fc > 0) this.#linha(ctx, this.#lc + x[fc]!, this.#ac, this.#lc + x[fc]!, h);
    if (fr > 0) this.#linha(ctx, this.#lc, this.#ac + y[fr]!, w, this.#ac + y[fr]!);

    if (this.#cabecalhos) this.#desenharCabecalhos(ctx, aba, w, h, fx, fy, colIni, colFim, linIni, linFim, fc, fr);
    this.#desenharPorCima(ctx, aba, fx, fy);
    this.#posicionarFlutuantes();
  }

  /** Seleção, setas, filtro… o que vai por cima das células. */
  #desenharPorCima(ctx: CanvasRenderingContext2D, aba: Aba, fx: (c: number) => number, fy: (l: number) => number): void {
    this.#desenharFiltro(ctx, aba);
    this.#desenharQuebras(ctx, aba, fx, fy);
    this.#desenharCirculos(ctx, fx, fy);
    this.#desenharSelecao(ctx, aba, fx, fy);
    this.#desenharReferencias(ctx, aba, fx, fy);
    this.#desenharOutros(ctx, aba, fx, fy);
    this.#desenharSetas(ctx, fx, fy);
    this.#desenharSetaLista(ctx);
  }

  /** Janela dividida: a mesma aba em 2 ou 4 painéis, cada um com a sua rolagem. */
  #desenharDividida(ctx: CanvasRenderingContext2D, aba: Aba, planilha: Planilha, w: number, h: number): void {
    const dv = this.#divisao!;
    const { x, y } = this.#geo;
    for (const b of dv.y ? [false, true] : [true]) {
      for (const d of dv.x ? [false, true] : [true]) {
        this.#noPainel({ d, b }, () => {
          const [sx, sy] = [this.#sx, this.#sy];
          const [x0, y0, x1, y1] = [this.#lc + this.#bordaX(0), this.#ac + this.#bordaY(0), this.#fimX, this.#fimY];
          const fx = (c: number): number => this.#lc + x[c]! - sx;
          const fy = (l: number): number => this.#ac + y[l]! - sy;
          const c1 = buscar(x, Math.max(0, x0 - this.#lc + sx));
          const c2 = Math.min(x.length - 2, buscar(x, Math.max(0, x1 - this.#lc + sx)));
          const l1 = buscar(y, Math.max(0, y0 - this.#ac + sy));
          const l2 = Math.min(y.length - 2, buscar(y, Math.max(0, y1 - this.#ac + sy)));
          ctx.save();
          ctx.beginPath();
          ctx.rect(x0, y0, x1 - x0, y1 - y0);
          ctx.clip();
          this.#desenharRegiao(ctx, aba, planilha.estilos, l1, l2, c1, c2, fx, fy, x1, y1);
          this.#desenharGraficos(ctx, aba, planilha);
          this.#pintarRisco(ctx, aba);
          this.#desenharPorCima(ctx, aba, fx, fy);
          ctx.restore();
          if (!this.#cabecalhos) return;
          ctx.save();
          ctx.beginPath();
          ctx.rect(x0, 0, x1 - x0, this.#ac + 1);
          ctx.rect(0, y0, this.#lc + 1, y1 - y0);
          ctx.rect(0, 0, this.#lc, this.#ac);
          ctx.clip();
          this.#desenharCabecalhos(ctx, aba, w, h, fx, fy, c1, c2, l1, l2, 0, 0);
          ctx.restore();
        });
      }
    }
    // a barra que separa (e que se arrasta)
    const g = BARRA_DIVISAO / this.#zoom;
    ctx.fillStyle = this.#t.cab;
    ctx.strokeStyle = this.#t.separador;
    ctx.lineWidth = 1;
    if (dv.x) {
      const px = this.#lc + dv.x - g;
      ctx.fillRect(px, 0, g, h);
      this.#linha(ctx, px, 0, px, h);
      this.#linha(ctx, px + g, 0, px + g, h);
    }
    if (dv.y) {
      const py = this.#ac + dv.y - g;
      ctx.fillRect(0, py, w, g);
      this.#linha(ctx, 0, py, w, py);
      this.#linha(ctx, 0, py + g, w, py + g);
    }
  }

  #linha(ctx: CanvasRenderingContext2D, x1: number, y1: number, x2: number, y2: number): void {
    ctx.beginPath();
    ctx.moveTo(Math.round(x1) + 0.5, Math.round(y1) + 0.5);
    ctx.lineTo(Math.round(x2) + 0.5, Math.round(y2) + 0.5);
    ctx.stroke();
  }

  /** Efeito de tabelas e formatação condicional por célula (o mesmo na tela e na impressão). */
  #criarEfeito(aba: Aba, estilos: Estilo[]): (l: number, c: number) => Efeito | null {
    const planilha = this.#planilha;
    const avaliar = aba.condicionais?.length && planilha ? (this.#avaliador ??= criarAvaliador(planilha, this.#abaAtual, this.#regiao)) : null;
    const tabelas = aba.tabelas?.length ? aba.tabelas : null;
    const cacheEf = new Map<string, Efeito | null>();
    return (l: number, c: number): Efeito | null => {
      if (!tabelas) return avaliar ? avaliar(l, c) : null;
      const k = chave(l, c);
      if (cacheEf.has(k)) return cacheEf.get(k)!;
      const cond = avaliar ? avaliar(l, c) : null;
      let t: EstiloCondicional | null = null;
      for (const tb of tabelas) if ((t = efeitoDaTabela(tb, l, c, planilha?.tema))) break;
      let r: Efeito | null = cond;
      if (t) {
        // o que a própria célula define vale mais que o estilo da tabela; a formatação condicional vale mais que os dois
        const est = estilos[aba.celulas.get(k)?.estilo ?? -1];
        const base: Efeito = { ...t };
        if (est?.fundo) delete base.fundo;
        if (est && !est.corAutomatica) delete base.cor;
        if (est?.negrito) delete base.negrito;
        if (t.bordas) {
          const b = { ...t.bordas };
          for (const lado of ["esq", "dir", "cima", "baixo"] as const) if (est?.bordas[lado]) delete b[lado];
          base.bordas = b;
        }
        r = cond ? { ...base, ...cond, bordas: { ...base.bordas, ...cond.bordas } } : base;
      }
      cacheEf.set(k, r);
      return r;
    };
  }

  /** Gráficos (desenhados em claro, em canvas) e imagens da aba, prontos como `<img>` para a impressão. */
  #objetosParaImprimir(aba: Aba, p: Planilha): ObjetoImpresso[] {
    const saida: ObjetoImpresso[] = [];
    const cores = { fundo: "#ffffff", texto: "#222222", grade: "#dddddd", borda: "#cccccc" };
    const fmt = (n: number): string => String(Math.round(n * 100) / 100).replace(".", this.#regiao.decimal);
    for (const g of flutuantesDe(aba)) {
      if (g.oculto || g.tipo === "controle") continue; // os controles são da tela: não saem no papel
      try {
        if (g.tipo === "imagem") {
          if (!/^image\/(png|jpe?g|gif|webp|bmp|svg\+xml)$/.test(g.mime)) continue;
          const b = g.recorte || g.giro ? this.#bitmap(g) : null;
          if (b) {
            const tela = document.createElement("canvas");
            const [w, h] = g.giro ? [Math.hypot(g.largura, g.altura), Math.hypot(g.largura, g.altura)] : [g.largura, g.altura];
            tela.width = Math.max(1, Math.round(w * 2));
            tela.height = Math.max(1, Math.round(h * 2));
            const cx = tela.getContext("2d");
            if (!cx) continue;
            cx.scale(2, 2);
            const [fx, fy] = [(w - g.largura) / 2, (h - g.altura) / 2];
            desenharFigura(cx, b, g, { x: fx, y: fy, w: g.largura, h: g.altura });
            saida.push({ l: g.l, c: g.c, dx: g.dx - fx, dy: g.dy - fy, largura: w, altura: h, src: tela.toDataURL("image/png") });
            continue;
          }
          let bin = "";
          for (let i = 0; i < g.dados.length; i += 0x8000) bin += String.fromCharCode(...g.dados.subarray(i, i + 0x8000));
          saida.push({ l: g.l, c: g.c, dx: g.dx, dy: g.dy, largura: g.largura, altura: g.altura, src: `data:${g.mime};base64,${btoa(bin)}` });
          continue;
        }
        const tela = document.createElement("canvas");
        const k = 2; // 2x para sair nítido no papel
        tela.width = Math.max(1, Math.round(g.largura * k));
        tela.height = Math.max(1, Math.round(g.altura * k));
        const cx = tela.getContext("2d");
        if (!cx) continue;
        cx.scale(k, k);
        desenharGrafico(cx, g, dadosDoGrafico(p, p.abas.indexOf(aba), g), { x: 0, y: 0, w: g.largura, h: g.altura }, cores, fmt);
        saida.push({ l: g.l, c: g.c, dx: g.dx, dy: g.dy, largura: g.largura, altura: g.altura, src: tela.toDataURL("image/png") });
      } catch {
        // um gráfico que não desenha não impede a impressão do resto
      }
    }
    /** Pinta numa tela à parte; `folga` é o que o desenho passa do retângulo (contorno, pontas de seta). */
    const pintar = (x: { l: number; c: number; dx: number; dy: number }, w: number, h: number, folga: number, f: (cx: CanvasRenderingContext2D) => void): ObjetoImpresso | null => {
      const tela = document.createElement("canvas");
      const larg = w + 2 * folga;
      const alt = h + 2 * folga;
      const k = Math.min(2, 8000 / Math.max(larg, alt, 1)); // 2x para sair nítido, sem passar do que o navegador aceita
      tela.width = Math.max(1, Math.round(larg * k));
      tela.height = Math.max(1, Math.round(alt * k));
      const cx = tela.getContext("2d");
      if (!cx) return null;
      cx.scale(k, k);
      cx.translate(folga, folga);
      f(cx);
      return { l: x.l, c: x.c, dx: x.dx - folga, dy: x.dy - folga, largura: larg, altura: alt, src: tela.toDataURL("image/png") };
    };
    // formas por baixo das imagens e dos gráficos, como na tela
    const formas = this.#formasDa(aba).filter((o) => !o.forma.oculto).flatMap((o) => {
      const folga = (o.forma.geometria === "wedgeRectCallout" ? o.altura * 0.13 + 2 : ehLinha(o.forma) ? 4 + o.forma.espessura * 3 : o.forma.espessura + 1) + (o.forma.rotacao ? Math.max(o.largura, o.altura) / 2 : 0) + alcanceDaSombra(o.forma);
      return pintar(o, o.largura, o.altura, folga, (cx) => desenharForma(cx, o.forma, { x: 0, y: 0, w: o.largura, h: o.altura }, pilhaDeFonte("Calibri"), this.#figura)) ?? [];
    });
    const minis: ObjetoImpresso[] = [];
    const limites = new Map<GrupoSparkline, Limites>();
    for (const { g, s } of this.#sparklinesDa(aba)?.values() ?? []) {
      const m = aba.mesclagens.find((x) => x.l1 === s.l && x.c1 === s.c) ?? { l1: s.l, c1: s.c, l2: s.l, c2: s.c };
      let w = 0;
      let h = 0;
      for (let c = m.c1; c <= m.c2; c++) w += aba.ocultaColunas.has(c) ? 0 : (aba.largurasColunas.get(c) ?? aba.larguraPadrao);
      for (let l = m.l1; l <= m.l2; l++) h += aba.ocultaLinhas.has(l) ? 0 : (aba.alturasLinhas.get(l) ?? aba.alturaPadrao);
      if (!w || !h) continue;
      let lim = limites.get(g);
      if (!lim) limites.set(g, (lim = limitesDoGrupo(p, aba, g)));
      const o = pintar({ l: s.l, c: s.c, dx: 0, dy: 0 }, w, h, 0, (cx) => desenharSparkline(cx, g, valoresSparkline(p, aba, s), { x: 0, y: 0, w, h }, lim));
      if (o) minis.push(o);
    }
    return [...minis, ...formas, ...saida];
  }

  /** Como o Excel: ao inclinar ou empilhar o texto, a linha cresce o bastante para ele caber (nunca diminui). */
  #crescerLinhasParaTextoInclinado(): void {
    const aba = this.#aba;
    const p = this.#planilha;
    const r = this.#intervalo;
    const ctx = this.#canvas.getContext("2d");
    if (!aba || !p || !r || !ctx) return;
    let mudou = false;
    for (let l = r.l1; l <= Math.min(r.l2, r.l1 + 500); l++) {
      let precisa = 0;
      for (let c = r.c1; c <= Math.min(r.c2, r.c1 + 100); c++) {
        const cel = aba.celulas.get(chave(l, c));
        const est = cel && p.estilos[cel.estilo];
        if (!cel || !est?.rotacao || !cel.texto) continue;
        ctx.font = fonteCss(est);
        if (est.rotacao === 255) {
          // letras empilhadas: uma por linha
          precisa = Math.max(precisa, [...cel.texto.replace(/\n/g, "")].length * est.tamanho * PX * 1.2 + 6);
          continue;
        }
        const rad = (est.rotacao * Math.PI) / 180;
        const larg = ctx.measureText(cel.texto.replace(/\n/g, " ")).width;
        precisa = Math.max(precisa, Math.abs(larg * Math.sin(rad)) + est.tamanho * PX * 1.2 * Math.abs(Math.cos(rad)) + 6);
      }
      const alvo = Math.min(400, Math.ceil(precisa));
      if (alvo > (aba.alturasLinhas.get(l) ?? aba.alturaPadrao)) {
        aba.alturasLinhas.set(l, alvo);
        mudou = true;
      }
    }
    if (mudou) {
      this.#montarGeometria(aba);
      this.#agendar();
    }
  }

  /** Imprime a aba atual (ou a área de impressão). No diálogo do navegador dá para escolher "Salvar como PDF". */
  imprimir(): void {
    const aba = this.#aba;
    const p = this.#planilha;
    if (!aba || !p) return;
    const html = htmlDeImpressao(aba, p.estilos, aba.impressao ?? {}, this.#criarEfeito(aba, p.estilos), this.#objetosParaImprimir(aba, p), { arquivo: this.#nomeDoArquivo, agora: new Date() });
    const quadro = document.createElement("iframe");
    quadro.setAttribute("aria-hidden", "true");
    quadro.title = "Impressão";
    Object.assign(quadro.style, { position: "fixed", right: "0", bottom: "0", width: "0", height: "0", border: "0", visibility: "hidden" });
    document.body.append(quadro);
    const doc = quadro.contentDocument;
    const janela = quadro.contentWindow;
    if (!doc || !janela) {
      quadro.remove();
      return;
    }
    doc.open();
    doc.write(html);
    doc.close();
    const remover = (): void => setTimeout(() => quadro.remove(), 500) as unknown as void;
    janela.addEventListener("afterprint", remover, { once: true });
    setTimeout(() => {
      try {
        janela.focus();
        janela.print();
      } finally {
        // navegadores sem "afterprint" (ou que imprimem sem bloquear): o quadro some depois de um tempo
        setTimeout(() => quadro.isConnected && quadro.remove(), 60_000);
      }
    }, 50);
  }

  /**
   * Muda a configuração de página da aba atual (desfaz com Ctrl+Z).
   * "area" usa a seleção atual; "limparArea" tira a área; "repetir" repete as linhas selecionadas em cada página.
   */
  /** Layout → Quebras: insere (antes da linha e da coluna da célula ativa), remove ou zera as quebras manuais. */
  quebraDePagina(acao: "quebra" | "semQuebra" | "limparQuebras"): void {
    const aba = this.#aba;
    const a = this.#sel;
    if (!aba || !a || !this.#editavel) return;
    const antes = aba.preservado;
    const atual = antes ?? {};
    const mexer = (lista: number[] | undefined, n: number): number[] | undefined => {
      const s = new Set(lista ?? []);
      if (acao === "quebra" && n > 0) s.add(n);
      else if (acao === "semQuebra") s.delete(n);
      const r = [...s].sort((x, y) => x - y);
      return r.length ? r : undefined;
    };
    const depois = acao === "limparQuebras" ? { ...atual, quebrasLinhas: undefined, quebrasColunas: undefined } : { ...atual, quebrasLinhas: mexer(atual.quebrasLinhas, a.l), quebrasColunas: mexer(atual.quebrasColunas, a.c) };
    if (JSON.stringify(depois.quebrasLinhas) === JSON.stringify(atual.quebrasLinhas) && JSON.stringify(depois.quebrasColunas) === JSON.stringify(atual.quebrasColunas)) return;
    this.#executar({ rotulo: "Quebra de página", afetadas: [], fazer: () => (aba.preservado = depois), desfazer: () => (aba.preservado = antes) });
  }

  configurarImpressao(acao: "paisagem" | "retrato" | "ajustar" | "area" | "limparArea" | "repetir" | "limparRepetir"): void {
    const aba = this.#aba;
    if (!aba || !this.#editavel) return;
    const antes = aba.impressao ? { ...aba.impressao } : undefined;
    const novo = { ...(aba.impressao ?? {}) };
    const r = this.#intervalo;
    if (acao === "paisagem") novo.paisagem = true;
    else if (acao === "retrato") delete novo.paisagem;
    else if (acao === "ajustar") novo.ajustarLargura ? delete novo.ajustarLargura : (novo.ajustarLargura = true);
    else if (acao === "area") {
      if (!r) return;
      novo.area = { ...r };
    } else if (acao === "limparArea") delete novo.area;
    else if (acao === "repetir") {
      if (!r) return;
      novo.repetirLinhas = { l1: r.l1, l2: r.l2 };
    } else delete novo.repetirLinhas;
    const depois = Object.keys(novo).length ? novo : undefined;
    this.#cancelarEdicao();
    this.#executar({
      rotulo: "Configurar página",
      fazer() {
        aba.impressao = depois;
      },
      desfazer() {
        aba.impressao = antes;
      },
    });
  }

  /** Janela das margens (em centímetros) e do tamanho do papel. Entra no histórico como "Configurar página". */
  editarMargensEPapel(): Promise<void> {
    const aba = this.#aba;
    if (!aba || !this.#editavel) return Promise.resolve();
    this.#confirmarEdicao();
    return new Promise((fim) => {
      const fundo = document.createElement("div");
      Object.assign(fundo.style, { position: "fixed", inset: "0", zIndex: "1000", display: "flex", alignItems: "center", justifyContent: "center", background: "rgba(0,0,0,.35)" });
      const caixa = document.createElement("form");
      caixa.setAttribute("role", "dialog");
      caixa.setAttribute("aria-label", "Margens e papel");
      Object.assign(caixa.style, { display: "flex", flexDirection: "column", gap: "10px", width: "380px", maxWidth: "94%", padding: "16px", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), boxShadow: "0 10px 30px rgba(0,0,0,.35)", font: "13px system-ui, sans-serif" });
      const estiloCampo = { padding: "5px 8px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", minWidth: "0" };
      const atual = aba.impressao ?? {};
      const m0 = atual.margens ?? MARGENS_PRONTAS.Normal;
      const emCm = (pol: number): string => (Math.round(pol * POLEGADA_EM_CM * 100) / 100).toString().replace(".", this.#regiao.decimal);
      const campos = {} as Record<"esq" | "dir" | "cima" | "baixo", { i: HTMLInputElement; original: number; mostrado: string }>;
      const grade = document.createElement("div");
      Object.assign(grade.style, { display: "grid", gridTemplateColumns: "minmax(0, 1fr) minmax(0, 1fr)", gap: "8px" });
      for (const [k, rotulo] of [["cima", "Superior (cm)"], ["baixo", "Inferior (cm)"], ["esq", "Esquerda (cm)"], ["dir", "Direita (cm)"]] as const) {
        const l = document.createElement("label");
        Object.assign(l.style, { display: "flex", flexDirection: "column", gap: "3px" });
        const i = document.createElement("input");
        i.value = emCm(m0[k]);
        i.inputMode = "decimal";
        i.setAttribute("aria-label", rotulo);
        Object.assign(i.style, estiloCampo);
        l.append(rotulo, i);
        grade.append(l);
        campos[k] = { i, original: m0[k], mostrado: i.value };
      }
      const pronta = document.createElement("select");
      pronta.setAttribute("aria-label", "Margens prontas");
      pronta.append(new Option("Personalizadas", ""), ...(Object.keys(MARGENS_PRONTAS) as Array<keyof typeof MARGENS_PRONTAS>).map((n) => new Option(n, n)));
      const papel = document.createElement("select");
      papel.setAttribute("aria-label", "Tamanho do papel");
      for (const n of Object.keys(PAPEIS) as Papel[]) papel.append(new Option(n, n));
      papel.value = atual.papel ?? PAPEL_PADRAO;
      for (const s of [pronta, papel]) {
        Object.assign(s.style, estiloCampo);
        for (const o of Array.from(s.options)) Object.assign(o.style, { background: v("faixaBg"), color: v("botaoTexto") });
      }
      pronta.addEventListener("change", () => {
        const m = MARGENS_PRONTAS[pronta.value as keyof typeof MARGENS_PRONTAS];
        if (!m) return;
        for (const k of ["esq", "dir", "cima", "baixo"] as const) {
          campos[k].i.value = emCm(m[k]);
          campos[k].mostrado = campos[k].i.value;
          campos[k].original = m[k];
        }
      });
      const rotular = (t: string, el: HTMLElement): HTMLLabelElement => {
        const l = document.createElement("label");
        Object.assign(l.style, { display: "flex", flexDirection: "column", gap: "3px" });
        l.append(t, el);
        return l;
      };
      const aviso = document.createElement("div");
      aviso.setAttribute("role", "alert");
      aviso.style.color = "#d13438";
      const botoes = document.createElement("div");
      Object.assign(botoes.style, { display: "flex", justifyContent: "flex-end", gap: "8px" });
      const botao = (t: string, tipo: "submit" | "button"): HTMLButtonElement => {
        const b = document.createElement("button");
        b.type = tipo;
        b.textContent = t;
        Object.assign(b.style, { padding: "5px 14px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", cursor: "pointer" });
        return b;
      };
      const cancelar = botao("Cancelar", "button");
      botoes.append(cancelar, botao("OK", "submit"));
      const titulo = document.createElement("strong");
      titulo.textContent = "Margens e papel";
      caixa.append(titulo, rotular("Tamanho do papel", papel), rotular("Margens prontas", pronta), grade, aviso, botoes);
      fundo.append(caixa);
      const aoTeclar = (e: KeyboardEvent): void => {
        if (e.key === "Escape") {
          e.stopPropagation();
          sair();
        }
      };
      document.addEventListener("keydown", aoTeclar, true);
      const sair = (): void => {
        document.removeEventListener("keydown", aoTeclar, true);
        fundo.remove();
        this.#rolagem.focus({ preventScroll: true });
        fim();
      };
      cancelar.addEventListener("click", sair);
      fundo.addEventListener("pointerdown", (e) => e.target === fundo && sair());
      caixa.addEventListener("submit", (e) => {
        e.preventDefault();
        const m = { esq: 0, dir: 0, cima: 0, baixo: 0 };
        for (const k of ["esq", "dir", "cima", "baixo"] as const) {
          const c = campos[k];
          if (c.i.value === c.mostrado) m[k] = c.original; // não mexeu: guarda o valor exato do arquivo
          else {
            const cm = Number(c.i.value.trim().replace(",", "."));
            if (!c.i.value.trim() || !Number.isFinite(cm) || cm < 0 || cm > 20) {
              aviso.textContent = "Use um número de 0 a 20 centímetros em cada margem.";
              c.i.focus();
              return;
            }
            m[k] = Math.round((cm / POLEGADA_EM_CM) * 1000) / 1000;
          }
        }
        const antes = aba.impressao ? { ...aba.impressao } : undefined;
        const novo = { ...(aba.impressao ?? {}) };
        const padrao = MARGENS_PRONTAS.Normal;
        if (m.esq === padrao.esq && m.dir === padrao.dir && m.cima === padrao.cima && m.baixo === padrao.baixo && !atual.margens) delete novo.margens;
        else novo.margens = m;
        if (papel.value === PAPEL_PADRAO) delete novo.papel;
        else novo.papel = papel.value as Papel;
        const depois = Object.keys(novo).length ? novo : undefined;
        sair();
        this.#cancelarEdicao();
        this.#executar({
          rotulo: "Configurar página",
          fazer() {
            aba.impressao = depois;
          },
          desfazer() {
            aba.impressao = antes;
          },
        });
      });
      this.#raiz.append(fundo);
      papel.focus();
    });
  }

  /** Janela para o cabeçalho e o rodapé da impressão (códigos do Excel: &P página, &N total, &D data, &A aba, &F arquivo). */
  editarCabecalhoRodape(): Promise<void> {
    const aba = this.#aba;
    if (!aba || !this.#editavel) return Promise.resolve();
    this.#confirmarEdicao();
    return new Promise((fim) => {
      const fundo = document.createElement("div");
      Object.assign(fundo.style, { position: "fixed", inset: "0", zIndex: "1000", display: "flex", alignItems: "center", justifyContent: "center", background: "rgba(0,0,0,.35)" });
      const caixa = document.createElement("form");
      caixa.setAttribute("role", "dialog");
      caixa.setAttribute("aria-label", "Cabeçalho e rodapé");
      Object.assign(caixa.style, { display: "flex", flexDirection: "column", gap: "10px", width: "520px", maxWidth: "94%", padding: "16px", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), boxShadow: "0 10px 30px rgba(0,0,0,.35)", font: "13px system-ui, sans-serif" });
      const estiloCampo = { padding: "5px 8px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", minWidth: "0" };
      const atual = aba.impressao ?? {};
      const grupo = (titulo: string, cru: string | undefined): { el: HTMLElement; ler: () => string } => {
        const partes = dividirCabecalho(cru ?? "");
        const g = document.createElement("fieldset");
        Object.assign(g.style, { display: "grid", gridTemplateColumns: "repeat(3, 1fr)", gap: "6px", border: `1px solid ${v("borda")}`, borderRadius: "8px", padding: "8px" });
        const lg = document.createElement("legend");
        lg.textContent = titulo;
        g.append(lg);
        const campos = (["esq", "cen", "dir"] as const).map((k) => {
          const i = document.createElement("input");
          i.value = partes[k];
          i.setAttribute("aria-label", `${titulo}, ${k === "esq" ? "esquerda" : k === "cen" ? "centro" : "direita"}`);
          i.placeholder = k === "esq" ? "Esquerda" : k === "cen" ? "Centro" : "Direita";
          Object.assign(i.style, estiloCampo);
          g.append(i);
          return [k, i] as const;
        });
        return { el: g, ler: () => juntarCabecalho(Object.fromEntries(campos.map(([k, i]) => [k, i.value])) as unknown as PartesDoTexto) };
      };
      const cab = grupo("Cabeçalho", atual.cabecalho);
      const rod = grupo("Rodapé", atual.rodape);
      const caixaMarcar = (texto: string, marcada: boolean): { el: HTMLLabelElement; i: HTMLInputElement } => {
        const l = document.createElement("label");
        Object.assign(l.style, { display: "flex", alignItems: "center", gap: "6px" });
        const i = document.createElement("input");
        i.type = "checkbox";
        i.checked = marcada;
        l.append(i, texto);
        return { el: l, i };
      };
      const umaPrimeira = caixaMarcar("Primeira página diferente", !!atual.primeiraDiferente);
      const primC = grupo("Cabeçalho da primeira página", atual.cabecalhoPrimeira);
      const primR = grupo("Rodapé da primeira página", atual.rodapePrimeira);
      const paresMarcar = caixaMarcar("Páginas pares diferentes", !!atual.paresDiferentes);
      const parC = grupo("Cabeçalho das páginas pares", atual.cabecalhoPar);
      const parR = grupo("Rodapé das páginas pares", atual.rodapePar);
      const mostrar = (): void => {
        for (const g of [primC, primR]) g.el.style.display = umaPrimeira.i.checked ? "grid" : "none";
        for (const g of [parC, parR]) g.el.style.display = paresMarcar.i.checked ? "grid" : "none";
      };
      umaPrimeira.i.addEventListener("change", mostrar);
      paresMarcar.i.addEventListener("change", mostrar);
      mostrar();
      const dica = document.createElement("div");
      dica.textContent = "Códigos: &P número da página · &N total de páginas · &D data · &T hora · &A nome da aba · &F nome do arquivo · && um & de verdade. Aparece ao imprimir ou salvar em PDF (Chrome e Edge).";
      Object.assign(dica.style, { opacity: "0.75", fontSize: "12px" });
      const botoes = document.createElement("div");
      Object.assign(botoes.style, { display: "flex", justifyContent: "flex-end", gap: "8px" });
      const botao = (t: string, tipo: "submit" | "button"): HTMLButtonElement => {
        const b = document.createElement("button");
        b.type = tipo;
        b.textContent = t;
        Object.assign(b.style, { padding: "5px 14px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", cursor: "pointer" });
        return b;
      };
      const cancelar = botao("Cancelar", "button");
      botoes.append(cancelar, botao("OK", "submit"));
      const titulo = document.createElement("strong");
      titulo.textContent = "Cabeçalho e rodapé";
      Object.assign(caixa.style, { maxHeight: "90%", overflow: "auto" });
      caixa.append(titulo, cab.el, rod.el, umaPrimeira.el, primC.el, primR.el, paresMarcar.el, parC.el, parR.el, dica, botoes);
      fundo.append(caixa);
      const aoTeclar = (e: KeyboardEvent): void => {
        if (e.key === "Escape") {
          e.stopPropagation();
          sair();
        }
      };
      document.addEventListener("keydown", aoTeclar, true);
      const sair = (): void => {
        document.removeEventListener("keydown", aoTeclar, true);
        fundo.remove();
        this.#rolagem.focus({ preventScroll: true });
        fim();
      };
      cancelar.addEventListener("click", sair);
      fundo.addEventListener("pointerdown", (e) => e.target === fundo && sair());
      caixa.addEventListener("submit", (e) => {
        e.preventDefault();
        const antes = aba.impressao ? { ...aba.impressao } : undefined;
        const novo = { ...(aba.impressao ?? {}) };
        const c = cab.ler();
        const r = rod.ler();
        if (c) novo.cabecalho = c;
        else delete novo.cabecalho;
        if (r) novo.rodape = r;
        else delete novo.rodape;
        const marcar = (ligado: boolean, flag: "primeiraDiferente" | "paresDiferentes", a: "cabecalhoPrimeira" | "cabecalhoPar", b: "rodapePrimeira" | "rodapePar", ca: string, rb: string): void => {
          if (!ligado) {
            delete novo[flag];
            delete novo[a];
            delete novo[b];
            return;
          }
          novo[flag] = true;
          if (ca) novo[a] = ca;
          else delete novo[a];
          if (rb) novo[b] = rb;
          else delete novo[b];
        };
        marcar(umaPrimeira.i.checked, "primeiraDiferente", "cabecalhoPrimeira", "rodapePrimeira", primC.ler(), primR.ler());
        marcar(paresMarcar.i.checked, "paresDiferentes", "cabecalhoPar", "rodapePar", parC.ler(), parR.ler());
        const depois = Object.keys(novo).length ? novo : undefined;
        if (JSON.stringify(depois) !== JSON.stringify(antes)) {
          this.#executar({
            rotulo: "Cabeçalho e rodapé",
            fazer() {
              aba.impressao = depois;
            },
            desfazer() {
              aba.impressao = antes;
            },
          });
        }
        sair();
      });
      this.#raiz.append(fundo);
      (cab.el.querySelector("input") as HTMLInputElement).focus();
    });
  }

  /** Minigráficos da aba por célula; refeito só quando o XML guardado muda (o objeto nunca é alterado no lugar). */
  readonly #cacheSparklines = new WeakMap<string[], Map<string, { g: GrupoSparkline; s: GrupoSparkline["itens"][number] }>>();
  #sparklinesDa(aba: Aba): Map<string, { g: GrupoSparkline; s: GrupoSparkline["itens"][number] }> | null {
    const xmls = aba.preservado?.sparklines;
    if (!xmls?.length) return null;
    let m = this.#cacheSparklines.get(xmls);
    if (!m) {
      m = new Map();
      for (const g of lerSparklines(xmls, this.#planilha?.tema ?? [])) for (const s of g.itens) m.set(chave(s.l, s.c), { g, s });
      this.#cacheSparklines.set(xmls, m);
    }
    return m;
  }

  #desenharRegiao(
    ctx: CanvasRenderingContext2D, aba: Aba, estilos: Estilo[], l1: number, l2: number, c1: number, c2: number,
    fx: (c: number) => number, fy: (l: number) => number, larguraVisivel: number, alturaVisivel: number,
  ): void {
    const { x, y } = this.#geo;
    const larg = (c: number): number => x[c + 1]! - x[c]!;
    const alt = (l: number): number => y[l + 1]! - y[l]!;

    const efeito = this.#criarEfeito(aba, estilos);

    // 0) imagem de fundo, repetida a partir do canto da planilha (rola junto)
    const papel = aba.fundoImagem ? this.#bitmap(aba.fundoImagem) : null;
    const comPapel = (r: { x: number; y: number; w: number; h: number }): boolean => {
      const desenho = papel && ctx.createPattern(papel, "repeat");
      if (!desenho) return false;
      const [ox, oy] = [fx(c1) - x[c1]!, fy(l1) - y[l1]!];
      ctx.save();
      ctx.translate(ox, oy);
      ctx.fillStyle = desenho;
      ctx.fillRect(r.x - ox, r.y - oy, r.w, r.h);
      ctx.restore();
      return true;
    };
    if (papel) comPapel({ x: fx(c1), y: fy(l1), w: x[c2 + 1]! - x[c1]!, h: y[l2 + 1]! - y[l1]! });

    // 1) fundos
    const cobertas = new Set<string>();
    const ancoras = new Map<string, (typeof aba.mesclagens)[number]>();
    for (const m of aba.mesclagens) {
      ancoras.set(chave(m.l1, m.c1), m);
      for (let l = m.l1; l <= m.l2; l++) for (let c = m.c1; c <= m.c2; c++) if (l !== m.l1 || c !== m.c1) cobertas.add(chave(l, c));
    }
    const retangulo = (l: number, c: number): { x: number; y: number; w: number; h: number } => {
      const m = ancoras.get(chave(l, c));
      const lf = m ? m.l2 : l;
      const cf = m ? m.c2 : c;
      return { x: fx(c), y: fy(l), w: x[cf + 1]! - x[c]!, h: y[lf + 1]! - y[l]! };
    };

    // mesclagens que começam fora da região mas entram nela também precisam ser desenhadas
    const lista: Array<{ l: number; c: number }> = [];
    for (let l = l1; l <= l2; l++) for (let c = c1; c <= c2; c++) lista.push({ l, c });
    for (const m of aba.mesclagens) {
      const dentro = m.l1 >= l1 && m.l1 <= l2 && m.c1 >= c1 && m.c1 <= c2;
      if (!dentro && m.l2 >= l1 && m.l1 <= l2 && m.c2 >= c1 && m.c1 <= c2) lista.push({ l: m.l1, c: m.c1 });
    }

    for (const { l, c } of lista) {
      if (cobertas.has(chave(l, c))) continue;
      const cel = aba.celulas.get(chave(l, c));
      const est = cel ? estilos[cel.estilo] : undefined;
      const fundo = efeito(l, c)?.fundo ?? est?.fundo;
      if (fundo) {
        const r = retangulo(l, c);
        ctx.fillStyle = fundo;
        ctx.fillRect(r.x, r.y, r.w, r.h);
      }
    }

    // 2) grade (só onde não há fundo próprio)
    if (this.#grade ?? aba.mostrarGrade) {
      ctx.strokeStyle = this.#t.grade;
      ctx.lineWidth = 1;
      ctx.beginPath();
      for (let c = c1; c <= c2 + 1; c++) {
        const px = Math.round(fx(c)) + 0.5;
        ctx.moveTo(px, fy(l1));
        ctx.lineTo(px, fy(l2 + 1));
      }
      for (let l = l1; l <= l2 + 1; l++) {
        const py = Math.round(fy(l)) + 0.5;
        ctx.moveTo(fx(c1), py);
        ctx.lineTo(fx(c2 + 1), py);
      }
      ctx.stroke();
      // apaga a grade dentro de mesclagens
      for (const m of aba.mesclagens) {
        // só as desta região: uma mescla que rolou para baixo dos painéis congelados não pode pintar por cima deles
        if (m.l2 < l1 || m.l1 > l2 || m.c2 < c1 || m.c1 > c2) continue;
        const r = retangulo(m.l1, m.c1);
        const cel = aba.celulas.get(chave(m.l1, m.c1));
        const proprio = efeito(m.l1, m.c1)?.fundo ?? ((cel && estilos[cel.estilo]?.fundo) || null);
        const dentro = { x: r.x + 1, y: r.y + 1, w: r.w - 1, h: r.h - 1 };
        if (!proprio && comPapel(dentro)) continue;
        ctx.fillStyle = proprio ?? this.#t.fundo;
        ctx.fillRect(dentro.x, dentro.y, dentro.w, dentro.h);
      }
    }

    // linha ou coluna oculta tem tamanho zero: barra, ícone e triângulo não podem vazar para a vizinha
    const aparece = (r: { w: number; h: number }): boolean => r.w > 0 && r.h > 0;

    // 3) minigráficos, barras de dados, ícones e texto
    const minis = this.#sparklinesDa(aba);
    const limites = new Map<GrupoSparkline, Limites>();
    const formulas = this.#mostrandoFormulas;
    for (const { l, c } of lista) {
      if (cobertas.has(chave(l, c))) continue;
      const mini = minis?.get(chave(l, c));
      if (mini && this.#planilha && aparece(retangulo(l, c))) {
        let lim = limites.get(mini.g);
        if (!lim) limites.set(mini.g, (lim = limitesDoGrupo(this.#planilha, aba, mini.g)));
        const [p, q, limite] = [this.#planilha, retangulo(l, c), lim];
        this.#desvirado(ctx, q, () => desenharSparkline(ctx, mini.g, valoresSparkline(p, aba, mini.s), q, limite));
      }
      const ef = efeito(l, c);
      if (ef?.barra && aparece(retangulo(l, c))) {
        const r = retangulo(l, c);
        ctx.save();
        ctx.globalAlpha = 0.55;
        ctx.fillStyle = ef.barra.cor;
        ctx.fillRect(r.x + 2, r.y + 2, Math.max(2, (r.w - 4) * ef.barra.fracao), r.h - 4);
        ctx.restore();
      }
      const cel = aba.celulas.get(chave(l, c));
      // imagem na célula: cabe inteira, sem distorcer, centralizada (como "Colocar na célula" do Excel)
      if (cel?.imagem) {
        const r = retangulo(l, c);
        if (aparece(r)) this.#desenharImagemNaCelula(ctx, cel.imagem, r);
        continue;
      }
      const verFormula = formulas && cel?.formula !== undefined;
      if (!cel || (cel.texto === "" && !verFormula)) continue;
      let est = estilos[cel.estilo];
      if (!est) continue;
      let r = retangulo(l, c);
      let mostrada = cel;
      if (ef) {
        if (ef.icone) {
          if (aparece(r)) this.#desvirado(ctx, { x: r.x + 3, w: 12 }, () => this.#icone(ctx, ef.icone!, r.x + 9, r.y + r.h / 2));
          r = { ...r, x: r.x + 16, w: Math.max(0, r.w - 16) };
        }
        if (ef.esconderValor) continue;
        est = {
          ...est,
          negrito: ef.negrito ?? est.negrito,
          italico: ef.italico ?? est.italico,
          sublinhado: ef.sublinhado ?? est.sublinhado,
          tachado: ef.tachado ?? est.tachado,
          fundo: ef.fundo ?? est.fundo,
          cor: ef.cor ?? est.cor,
          corAutomatica: ef.cor ? false : est.corAutomatica,
        };
        if (ef.formato && !cel.erro) mostrada = { ...cel, texto: formatarValor(cel.valor, ef.formato, this.#regiao) };
      }
      if (verFormula) {
        const f = `=${formulaParaTela(cel.formula!, this.#regiao)}`;
        mostrada = { valor: f, texto: f, estilo: cel.estilo };
      }
      this.#texto(ctx, aba, mostrada, est, r, l, c, !ancoras.has(chave(l, c)) && !ef?.icone, larg, larguraVisivel, fx, c2);
    }

    // 4) bordas
    for (const { l, c } of lista) {
      if (cobertas.has(chave(l, c))) continue;
      const cel = aba.celulas.get(chave(l, c));
      const est = cel ? estilos[cel.estilo] : undefined;
      const extras = efeito(l, c)?.bordas;
      if (!est && !extras) continue;
      const b = { ...est?.bordas, ...extras };
      if (!b.esq && !b.dir && !b.cima && !b.baixo) continue;
      const r = retangulo(l, c);
      if (b.esq) this.#borda(ctx, b.esq, r.x, r.y, r.x, r.y + r.h);
      if (b.dir) this.#borda(ctx, b.dir, r.x + r.w, r.y, r.x + r.w, r.y + r.h);
      if (b.cima) this.#borda(ctx, b.cima, r.x, r.y, r.x + r.w, r.y);
      if (b.baixo) this.#borda(ctx, b.baixo, r.x, r.y + r.h, r.x + r.w, r.y + r.h);
    }
    // 5) notas: triângulo vermelho no canto
    if (aba.comentarios?.size) {
      ctx.fillStyle = "#E81123";
      for (const { l, c } of lista) {
        if (cobertas.has(chave(l, c)) || !aba.comentarios.has(chave(l, c))) continue;
        const r = retangulo(l, c);
        if (!aparece(r)) continue;
        ctx.beginPath();
        ctx.moveTo(r.x + r.w - 7, r.y + 1);
        ctx.lineTo(r.x + r.w - 1, r.y + 1);
        ctx.lineTo(r.x + r.w - 1, r.y + 7);
        ctx.closePath();
        ctx.fill();
      }
    }
    void alt;
    void alturaVisivel;
  }

  /** Cor do texto: a do arquivo; se for "automática", preta no claro e clara no escuro (ou a que contrasta com o fundo da célula). */
  #corDoTexto(est: Estilo): string {
    if (!est.corAutomatica) return est.fundo ? est.cor : legivelNoFundo(est.cor, this.#t.fundo);
    if (est.fundo) return corContraste(est.fundo);
    return this.#t.textoAuto;
  }

  /** Ícone de conjunto (setas ou bolinhas): o nível 0 é o pior. */
  #icone(ctx: CanvasRenderingContext2D, i: { conjunto: string; nivel: number; total: number }, x: number, y: number): void {
    const t = i.total > 1 ? i.nivel / (i.total - 1) : 1;
    ctx.save();
    ctx.fillStyle = /gray/i.test(i.conjunto) ? "#808080" : t < 0.34 ? "#E0453A" : t < 0.67 ? "#F2B200" : "#3CA64C";
    ctx.beginPath();
    if (/arrow|triangle/i.test(i.conjunto)) {
      ctx.translate(x, y);
      ctx.rotate((1 - t) * Math.PI); // baixo, lado, cima
      ctx.moveTo(0, -6);
      ctx.lineTo(6, 0);
      ctx.lineTo(2.5, 0);
      ctx.lineTo(2.5, 6);
      ctx.lineTo(-2.5, 6);
      ctx.lineTo(-2.5, 0);
      ctx.lineTo(-6, 0);
      ctx.closePath();
    } else ctx.arc(x, y, 5.5, 0, Math.PI * 2);
    ctx.fill();
    ctx.restore();
  }

  #borda(ctx: CanvasRenderingContext2D, b: { estilo: string; cor: string }, x1: number, y1: number, x2: number, y2: number): void {
    ctx.save();
    ctx.strokeStyle = b.cor;
    ctx.lineWidth = b.estilo === "medium" || b.estilo === "mediumDashed" ? 2 : b.estilo === "thick" ? 3 : 1;
    if (/dash/i.test(b.estilo)) ctx.setLineDash([4, 2]);
    else if (/dot|hair/i.test(b.estilo)) ctx.setLineDash([1, 2]);
    const off = ctx.lineWidth % 2 ? 0.5 : 0;
    if (b.estilo === "double") {
      const horizontal = y1 === y2;
      ctx.lineWidth = 1;
      ctx.beginPath();
      if (horizontal) {
        ctx.moveTo(x1, Math.round(y1) - 1 + off); ctx.lineTo(x2, Math.round(y1) - 1 + off);
        ctx.moveTo(x1, Math.round(y1) + 1 + off); ctx.lineTo(x2, Math.round(y1) + 1 + off);
      } else {
        ctx.moveTo(Math.round(x1) - 1 + off, y1); ctx.lineTo(Math.round(x1) - 1 + off, y2);
        ctx.moveTo(Math.round(x1) + 1 + off, y1); ctx.lineTo(Math.round(x1) + 1 + off, y2);
      }
      ctx.stroke();
    } else {
      ctx.beginPath();
      ctx.moveTo(Math.round(x1) + off, Math.round(y1) + off);
      ctx.lineTo(Math.round(x2) + off, Math.round(y2) + off);
      ctx.stroke();
    }
    ctx.restore();
  }

  #texto(
    ctx: CanvasRenderingContext2D, aba: Aba, cel: Celula, est: Estilo, r: { x: number; y: number; w: number; h: number },
    l: number, c: number, podeEspalhar: boolean, larg: (c: number) => number, larguraVisivel: number,
    fx: (c: number) => number, ultimaColuna: number,
  ): void {
    const tam = est.tamanho * PX;
    if (est.caixa && typeof cel.valor === "boolean") {
      const q = this.#quadradoDaCaixa(est, r);
      ctx.save();
      if (this.#espelhando) {
        ctx.translate(2 * q.x + q.lado, 0);
        ctx.scale(-1, 1); // o ✓ não vira
      }
      const tinta = this.#corDoTexto(est);
      ctx.lineWidth = Math.max(1, q.lado / 12);
      ctx.strokeStyle = tinta;
      ctx.beginPath();
      ctx.roundRect(q.x, q.y, q.lado, q.lado, q.lado * 0.15);
      if (cel.valor) {
        ctx.fillStyle = tinta;
        ctx.fill();
        ctx.beginPath();
        ctx.moveTo(q.x + q.lado * 0.22, q.y + q.lado * 0.52);
        ctx.lineTo(q.x + q.lado * 0.43, q.y + q.lado * 0.72);
        ctx.lineTo(q.x + q.lado * 0.8, q.y + q.lado * 0.28);
        ctx.strokeStyle = est.fundo ?? this.#t.fundo;
        ctx.lineWidth = Math.max(1.5, q.lado / 7);
      }
      ctx.stroke();
      ctx.restore();
      return;
    }
    ctx.font = fonteCss(est.posicao ? { ...est, tamanho: est.tamanho * 0.65 } : est);
    /** Quanto a letra sobe (negativo) ou desce em relação à linha do texto. */
    const desvio = est.posicao === "sobrescrito" ? -tam * 0.35 : est.posicao ? tam * 0.12 : 0;
    ctx.fillStyle = cel.erro ? (this.#nomeTema === "escuro" ? "#ff6b6b" : "#c00") : this.#corDoTexto(est);
    ctx.textBaseline = "alphabetic";
    const ehNumero = typeof cel.valor === "number";
    const arabe = !ehNumero && daDireita(cel.texto);
    ctx.direction = arabe ? "rtl" : "ltr";
    const naTela = est.alinhamentoH === "general" ? (ehNumero ? "right" : typeof cel.valor === "boolean" || cel.erro ? "center" : arabe ? "right" : "left") : est.alinhamentoH;
    // esquerda e direita são as da tela; nas contas da aba espelhada, trocam
    const h = !this.#rtl ? naTela : naTela === "right" ? "left" : naTela === "left" || naTela === "fill" || naTela === "justify" ? "right" : naTela;
    const pad = 3;
    const medir = (t: string): number => ctx.measureText(t).width;
    const texto = ehNumero && !est.quebra ? textoDeNumero(medir, cel.texto, r.w - 2 * pad) : cel.texto;
    let largTexto = ctx.measureText(texto).width;
    let areaX = r.x;
    let areaW = r.w;

    // Texto que não cabe se espalha pelas células vazias ao lado (como no Excel), se não for número.
    if (!est.quebra && podeEspalhar && !this.#colunasRecolhidas.get(aba)?.has(c) && !ehNumero && largTexto + 2 * pad > r.w && (h === "left" || h === "center" || h === "right")) {
      let extra = 0;
      let cc = c + 1;
      while (h === "left" && cc <= ultimaColuna + 60 && fx(cc) < larguraVisivel + this.#lc && !aba.celulas.get(chave(l, cc))?.texto && extra + r.w < largTexto + 2 * pad) {
        extra += larg(cc);
        cc++;
      }
      // encostado à direita: espalha para trás
      let antes = 0;
      cc = c - 1;
      while (h === "right" && cc >= 0 && fx(cc) + larg(cc) > this.#lc && !aba.celulas.get(chave(l, cc))?.texto && antes + r.w < largTexto + 2 * pad) {
        antes += larg(cc);
        cc--;
      }
      areaX = r.x - antes;
      areaW = r.w + extra + antes;
    }

    const rotacao = est.rotacao && est.rotacao !== 255 ? est.rotacao : 0;
    if (rotacao) {
      // texto inclinado: uma linha, centrada (ou encostada de lado) na célula, e cortada nas bordas dela
      ctx.save();
      ctx.beginPath();
      ctx.rect(r.x, r.y, r.w, r.h);
      ctx.clip();
      const rad = (rotacao * Math.PI) / 180;
      const ocupaW = Math.abs(largTexto * Math.cos(rad)) + Math.abs(tam * 1.2 * Math.sin(rad));
      const ocupaH = Math.abs(largTexto * Math.sin(rad)) + Math.abs(tam * 1.2 * Math.cos(rad));
      const cx = h === "left" ? r.x + pad + ocupaW / 2 : h === "right" ? r.x + r.w - pad - ocupaW / 2 : r.x + r.w / 2;
      const cy = est.alinhamentoV === "top" ? r.y + ocupaH / 2 : est.alinhamentoV === "center" ? r.y + r.h / 2 : r.y + r.h - ocupaH / 2;
      ctx.translate(cx, cy);
      ctx.rotate(this.#espelhando ? rad : -rad);
      ctx.textAlign = "center";
      ctx.textBaseline = "middle";
      ctx.fillText(texto.replace(/\n/g, " "), 0, desvio);
      if (est.sublinhado) ctx.fillRect(-largTexto / 2, tam * 0.55, largTexto, 1);
      if (est.sublinhado && est.sublinhadoDuplo) ctx.fillRect(-largTexto / 2, tam * 0.55 + 2, largTexto, 1);
      if (est.tachado) ctx.fillRect(-largTexto / 2, 0, largTexto, 1);
      ctx.restore();
      return;
    }
    // recuo: 3 espaços por nível, só para texto à esquerda ou à direita
    const recuoPx = est.recuo && (h === "left" || h === "right") ? est.recuo * 3 * ctx.measureText(" ").width : 0;

    ctx.save();
    ctx.beginPath();
    ctx.rect(areaX, r.y, areaW, r.h);
    ctx.clip();

    const linhas: string[] = est.rotacao === 255 ? [...texto.replace(/\n/g, "")] : est.quebra ? quebrarTexto((t) => ctx.measureText(t).width, texto, r.w - 2 * pad) : [texto.replace(/\n/g, " ")];

    const alturaLinha = tam * 1.2;
    const blocoH = alturaLinha * linhas.length;
    let yy = est.alinhamentoV === "top" ? r.y + alturaLinha - 3 : est.alinhamentoV === "center" ? r.y + (r.h - blocoH) / 2 + alturaLinha - 3 : r.y + r.h - blocoH + alturaLinha - 3;
    for (const linha of linhas) {
      largTexto = ctx.measureText(linha).width;
      let xx = areaX + pad + recuoPx;
      if (h === "center" || est.rotacao === 255) xx = r.x + (r.w - largTexto) / 2;
      else if (h === "right") xx = r.x + r.w - pad - recuoPx - largTexto;
      ctx.fillText(linha, xx, yy + desvio);
      if (est.sublinhado) ctx.fillRect(xx, yy + (est.sublinhadoDuplo ? 1 : 1.5), largTexto, 1);
      if (est.sublinhado && est.sublinhadoDuplo) ctx.fillRect(xx, yy + 3, largTexto, 1);
      if (est.tachado) ctx.fillRect(xx, yy - tam * 0.3, largTexto, 1);
      yy += alturaLinha;
    }
    ctx.restore();
  }

  #desenharCabecalhos(
    ctx: CanvasRenderingContext2D, aba: Aba, w: number, h: number, fx: (c: number) => number, fy: (l: number) => number,
    colIni: number, colFim: number, linIni: number, linFim: number, fc: number, fr: number,
  ): void {
    const { x, y } = this.#geo;
    const sel = this.#intervalo;
    ctx.save();
    ctx.font = `11px system-ui, sans-serif`;
    ctx.textAlign = "center";
    ctx.textBaseline = "middle";

    // faixa de cima (colunas)
    ctx.fillStyle = this.#t.cab;
    ctx.fillRect(0, 0, w, this.#ac);
    ctx.strokeStyle = this.#t.cabLinha;
    const colunas = [...Array.from({ length: fc }, (_, i) => i), ...Array.from({ length: Math.max(0, colFim - colIni + 1) }, (_, i) => colIni + i)];
    for (const c of colunas) {
      const cx = fx(c);
      const cw = x[c + 1]! - x[c]!;
      if (cw === 0 || (fc > 0 && c >= fc && cx < this.#lc + x[fc]!)) continue;
      const ativo = !!sel && c >= sel.c1 && c <= sel.c2;
      if (ativo) {
        ctx.fillStyle = this.#t.cabAtivo;
        ctx.fillRect(cx, 0, cw, this.#ac);
      }
      ctx.fillStyle = ativo ? this.#t.selecao : this.#t.cabTexto;
      ctx.fillText(indiceParaColuna(c), cx + cw / 2, this.#ac / 2 + 1);
      this.#marcaDeGrupo(ctx, aba, "colunas", c, cx, 0, cw, this.#ac);
      this.#linha(ctx, cx + cw, 0, cx + cw, this.#ac);
    }
    // faixa da esquerda (linhas)
    ctx.fillStyle = this.#t.cab;
    ctx.fillRect(0, this.#ac, this.#lc, h);
    const linhas = [...Array.from({ length: fr }, (_, i) => i), ...Array.from({ length: Math.max(0, linFim - linIni + 1) }, (_, i) => linIni + i)];
    for (const l of linhas) {
      const ly = fy(l);
      const lh = y[l + 1]! - y[l]!;
      if (lh === 0 || (fr > 0 && l >= fr && ly < this.#ac + y[fr]!)) continue;
      const ativo = !!sel && l >= sel.l1 && l <= sel.l2;
      if (ativo) {
        ctx.fillStyle = this.#t.cabAtivo;
        ctx.fillRect(0, ly, this.#lc, lh);
      }
      ctx.fillStyle = ativo ? this.#t.selecao : this.#t.cabTexto;
      ctx.fillText(String(l + 1), this.#lc / 2, ly + lh / 2 + 1);
      this.#marcaDeGrupo(ctx, aba, "linhas", l, 0, ly, this.#lc, lh);
      this.#linha(ctx, 0, ly + lh, this.#lc, ly + lh);
    }
    // canto
    ctx.fillStyle = this.#t.cab;
    ctx.fillRect(0, 0, this.#lc, this.#ac);
    this.#linha(ctx, 0, this.#ac, w, this.#ac);
    this.#linha(ctx, this.#lc, 0, this.#lc, h);
    ctx.restore();
    void aba;
  }

  // ---- grupos (estrutura de tópicos)

  /** Barra no canto do cabeçalho de quem está num grupo, e o quadradinho de + ou − no resumo do grupo. */
  #marcaDeGrupo(ctx: CanvasRenderingContext2D, aba: Aba, eixo: "linhas" | "colunas", k: number, x0: number, y0: number, larg: number, alt: number): void {
    if (!aba.nivelLinhas && !aba.nivelColunas) return;
    const linhas = eixo === "linhas";
    const nivel = nivelDe(aba, eixo, k);
    if (nivel > 0) {
      ctx.fillStyle = this.#t.selecao;
      if (linhas) ctx.fillRect(x0, y0, 2 + Math.min(nivel, 4), alt);
      else ctx.fillRect(x0, y0, larg, 2 + Math.min(nivel, 4));
    }
    if (nivelDe(aba, eixo, k - 1) <= nivel) return;
    const grupo = grupoDoResumo(aba, eixo, k);
    if (!grupo) return;
    const bx = x0 + 3;
    const by = linhas ? y0 + (alt - SINAL) / 2 : y0 + (alt - SINAL) / 2;
    ctx.save();
    ctx.lineWidth = 1;
    ctx.strokeStyle = this.#t.cabTexto;
    ctx.fillStyle = this.#t.fundo;
    ctx.fillRect(bx, by, SINAL, SINAL);
    ctx.strokeRect(bx + 0.5, by + 0.5, SINAL - 1, SINAL - 1);
    ctx.beginPath();
    ctx.moveTo(bx + 2.5, by + SINAL / 2);
    ctx.lineTo(bx + SINAL - 2.5, by + SINAL / 2);
    if (recolhido(aba, eixo, grupo)) {
      ctx.moveTo(bx + SINAL / 2, by + 2.5);
      ctx.lineTo(bx + SINAL / 2, by + SINAL - 2.5);
    }
    ctx.stroke();
    ctx.restore();
  }

  /** Clique no quadradinho do resumo: recolhe ou expande o grupo. Devolve true se o clique foi dele. */
  #apertarSinalDeGrupo(e: PointerEvent, aba: Aba): boolean {
    if (!this.#editavel || (!aba.nivelLinhas && !aba.nivelColunas)) return false;
    const alvo = this.#alvo(e);
    if (!alvo || (alvo.zona !== "linha" && alvo.zona !== "coluna")) return false;
    const r = this.#rolagem.getBoundingClientRect();
    const px = (this.#clienteX(e) - r.left) / this.#zoom;
    const py = (e.clientY - r.top) / this.#zoom;
    const { x, y } = this.#geo;
    const f = this.#dedo ? 8 : 0;
    let cmd: Comando | null = null;
    if (alvo.zona === "linha") {
      const fr = aba.congelarLinhas;
      const topo = this.#ac + y[alvo.l]! - (alvo.l < fr ? 0 : this.#sy);
      if (px >= 2 - f && px <= 5 + SINAL + f && py >= topo + (y[alvo.l + 1]! - y[alvo.l]! - SINAL) / 2 - 2 - f && py <= topo + (y[alvo.l + 1]! - y[alvo.l]! + SINAL) / 2 + 2 + f) cmd = comandoAlternarGrupo(aba, "linhas", alvo.l);
    } else {
      const fc = aba.congelarColunas;
      const esq = this.#lc + x[alvo.c]! - (alvo.c < fc ? 0 : this.#sx);
      if (px - esq >= 2 - f && px - esq <= 5 + SINAL + f && py >= (this.#ac - SINAL) / 2 - 2 - f && py <= (this.#ac + SINAL) / 2 + 2 + f) cmd = comandoAlternarGrupo(aba, "colunas", alvo.c);
    }
    if (!cmd) return false;
    e.preventDefault();
    this.#confirmarEdicao();
    this.#executar(cmd);
    return true;
  }

  /** Agrupa as linhas ou colunas da seleção (cada chamada sobe um nível). */
  agrupar(eixo: "linhas" | "colunas"): void {
    if (this.#gravar([`agrupar ${eixo}`], () => this.agrupar(eixo))) return;
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    if (!this.#editavel || !aba || !r) return;
    this.#cancelarEdicao();
    this.#executar(comandoAgrupar(aba, eixo, eixo === "linhas" ? r.l1 : r.c1, eixo === "linhas" ? r.l2 : r.c2));
  }

  /** Tira um nível de agrupamento das linhas ou colunas da seleção. */
  desagrupar(eixo: "linhas" | "colunas"): void {
    if (this.#gravar([`desagrupar ${eixo}`], () => this.desagrupar(eixo))) return;
    const aba = this.#aba;
    const r = this.#intervaloUtil();
    if (!this.#editavel || !aba || !r) return;
    this.#cancelarEdicao();
    this.#executar(comandoDesagrupar(aba, eixo, eixo === "linhas" ? r.l1 : r.c1, eixo === "linhas" ? r.l2 : r.c2));
  }

  /** Mostra só até o nível `n` dos grupos (1 = tudo recolhido). */
  mostrarNivelDeGrupo(eixo: "linhas" | "colunas", n: number): void {
    const aba = this.#aba;
    if (!this.#editavel || !aba) return;
    this.#cancelarEdicao();
    this.#executar(comandoMostrarNivel(aba, eixo, n));
  }

  // ---- gráficos

  /** Retângulo do gráfico na tela (px sem zoom) e a área onde ele pode aparecer (o painel da célula âncora). */
  #retGrafico(aba: Aba, g: Pick<Objeto, "l" | "c" | "dx" | "dy" | "largura" | "altura">): { x: number; y: number; w: number; h: number; clip: [number, number, number, number] } {
    const { x, y } = this.#geo;
    const fc = Math.min(aba.congelarColunas, x.length - 1);
    const fr = Math.min(aba.congelarLinhas, y.length - 1);
    const sx = this.#sx;
    const sy = this.#sy;
    const p = posicaoAbsoluta(aba, g);
    const presoX = g.c < fc;
    const presoY = g.l < fr;
    return {
      x: this.#lc + p.x - (presoX ? 0 : sx),
      y: this.#ac + p.y - (presoY ? 0 : sy),
      w: g.largura,
      h: g.altura,
      clip: [
        presoX ? this.#lc : this.#lc + this.#bordaX(x[fc]!),
        presoY ? this.#ac : this.#ac + this.#bordaY(y[fr]!),
        presoX ? this.#lc + x[fc]! : this.#fimX,
        presoY ? this.#ac + y[fr]! : this.#fimY,
      ],
    };
  }

  /** Formas e caixas de texto da aba; relidas só quando o XML guardado muda. */
  readonly #cacheFormas = new WeakMap<string[], FormaNaTela[]>();

  #formasDa(aba: Aba): FormaNaTela[] {
    const xmls = aba.preservado?.formas;
    if (!xmls?.length) return [];
    let formas = this.#cacheFormas.get(xmls);
    if (!formas) {
      formas = [];
      for (const forma of lerFormas(xmls, this.#planilha?.tema ?? [])) formas.push({ tipo: "forma", forma, ...forma.de, largura: 0, altura: 0, irmas: formas });
      this.#cacheFormas.set(xmls, formas);
    }
    for (const o of formas) {
      if (this.#arrasteGrafico?.g === o) continue; // a posição é a do ponteiro até soltar
      const r = retanguloDaForma(aba, o.forma);
      Object.assign(o, o.forma.de, { largura: r.w, altura: r.h });
      if (!o.forma.noGrupo) continue;
      // parte de um grupo: o lugar dela, contado a partir do canto do grupo (fica no mesmo painel congelado que ele)
      const vivo = this.#arrasteGrafico?.g;
      if (vivo?.tipo === "forma" && vivo.irmas === formas && vivo.forma.grupo && vivo.forma.indice === o.forma.indice) {
        // o grupo está sendo arrastado: a parte acompanha
        const g = o.forma.noGrupo;
        Object.assign(o, { l: vivo.l, c: vivo.c, dx: vivo.dx + (aba.direitaParaEsquerda ? 1 - g.x - g.w : g.x) * vivo.largura, dy: vivo.dy + g.y * vivo.altura, largura: g.w * vivo.largura, altura: g.h * vivo.altura });
        continue;
      }
      const canto = posicaoAbsoluta(aba, o.forma.de);
      // o grupo aparece desvirado: por dentro, a parte da esquerda continua à esquerda
      const inteiro = aba.direitaParaEsquerda ? retanguloDaForma(aba, { ...o.forma, noGrupo: undefined }).w : 0;
      o.dx += aba.direitaParaEsquerda ? inteiro - (r.x - canto.x) - r.w : r.x - canto.x;
      o.dy += r.y - canto.y;
    }
    return formas;
  }

  /** Gráficos, imagens e formas (também os ocultos), do que está por cima para o que está por baixo: o painel de seleção. */
  #listaDeObjetos(): ItemDeObjeto[] {
    const aba = this.#aba;
    if (!aba) return [];
    const marcado = (o: Objeto): boolean => o === this.#graficoSel || this.#marcadas.includes(o);
    const itens: ItemDeObjeto[] = this.#formasDa(aba).filter((o) => !o.forma.noGrupo).map((o) => ({ ref: o, tipo: "forma", indice: o.forma.indice, nome: o.forma.nome ?? `${tr("Forma")} ${o.forma.indice + 1}`, alt: o.forma.alt ?? "", oculto: !!o.forma.oculto, marcado: marcado(o) }));
    (aba.imagens ?? []).forEach((o, indice) => itens.push({ ref: o, tipo: "imagem", indice, nome: o.nome ?? `${tr("Imagem")} ${indice + 1}`, alt: o.alt ?? "", oculto: !!o.oculto, marcado: marcado(o) }));
    (aba.graficos ?? []).forEach((o, indice) => itens.push({ ref: o, tipo: "grafico", indice, nome: o.nome ?? `${tr("Gráfico")} ${indice + 1}${o.titulo ? ` (${o.titulo})` : ""}`, alt: o.alt ?? "", oculto: !!o.oculto, marcado: marcado(o) }));
    const ESPECIES = { botao: "Botão", giro: "Controle giratório", rolagem: "Barra de rolagem" };
    (aba.controles ?? []).forEach((o, indice) => itens.push({ ref: o, tipo: "controle", indice, nome: o.nome ?? `${tr(ESPECIES[o.especie])} ${indice + 1}${o.texto ? ` (${o.texto})` : ""}`, alt: o.alt ?? "", oculto: !!o.oculto, marcado: marcado(o) }));
    return itens.reverse();
  }

  #marcarObjetos(refs: object[]): void {
    const aba = this.#aba;
    if (!aba) return;
    const lista = this.#objetosDe(aba).filter((o) => refs.includes(o));
    this.#graficoSel = lista[0] ?? null;
    this.#marcadas = lista.length > 1 ? lista : [];
    this.#agendar();
    this.#aoRecalcular?.();
  }

  /** Muda vários objetos num passo só de desfazer: `forma` devolve o XML novo; `solto`, o que muda na imagem ou no gráfico. */
  #mudarObjetos(rotulo: string, objetos: Objeto[], forma: (xml: string, o: FormaNaTela) => string, solto: (o: Flutuante) => Partial<Imagem>): void {
    const aba = this.#aba;
    if (!aba || !objetos.length) return;
    const antes = aba.preservado;
    let formas = antes?.formas;
    const trocas: Array<[Flutuante, Partial<Imagem>, Partial<Imagem>]> = [];
    for (const o of objetos) {
      if (o.tipo === "forma") formas = formas?.map((x, i) => (i === o.forma.indice ? forma(x, o) : x));
      else {
        const novo = solto(o);
        trocas.push([o, novo, Object.fromEntries(Object.keys(novo).map((k) => [k, (o as unknown as Record<string, unknown>)[k]]))]);
      }
    }
    const mudou = formas !== antes?.formas;
    this.#executar({
      rotulo,
      fazer: () => {
        if (mudou) aba.preservado = { ...antes, formas };
        for (const [o, novo] of trocas) Object.assign(o, novo);
      },
      desfazer: () => {
        if (mudou) aba.preservado = antes;
        for (const [o, , velho] of trocas) Object.assign(o, velho);
      },
    });
  }

  #identificarObjetos(refs: object[], m: { nome?: string; alt?: string; oculto?: boolean }): void {
    const aba = this.#aba;
    if (!aba || !refs.length || !this.#podeMexerNasFormas(aba)) return;
    const { alt, oculto, ...resto } = m;
    const solto: Partial<Imagem> = { ...resto, ...(alt === undefined ? {} : { alt: alt || undefined }), ...(oculto === undefined ? {} : { oculto: oculto || undefined }) };
    this.#mudarObjetos(oculto === undefined ? "Texto alternativo" : oculto ? "Ocultar objeto" : "Mostrar objeto", [...this.#formasDa(aba), ...flutuantesDe(aba)].filter((o) => refs.includes(o)), (xml) => comIdentidade(xml, m), () => solto);
  }

  /** Layout → Alinhar: move os objetos marcados. Devolve o motivo se não der. */
  alinharObjetos(como: Alinhamento): string | null {
    const aba = this.#aba;
    if (!aba || !this.#editavel || !this.#podeMexerNasFormas(aba)) return null;
    const lista = this.#objetosDe(aba).filter((o) => (o === this.#graficoSel || this.#marcadas.includes(o)) && !(o.tipo === "forma" && o.forma.noGrupo));
    const minimo = como.startsWith("distribuir") ? 3 : 2;
    if (lista.length < minimo) return minimo === 3 ? "Marque três objetos ou mais (Ctrl + clique, ou pelo painel de seleção)." : "Marque dois objetos ou mais (Ctrl + clique, ou pelo painel de seleção).";
    const rs = lista.map((o) => ({ ...posicaoAbsoluta(aba, o), w: o.largura, h: o.altura }));
    const novos = alinhar(rs, como);
    const de = (o: Objeto): { x: number; y: number } => novos[lista.indexOf(o)]!;
    this.#mudarObjetos("Alinhar objetos", lista, (xml, o) => comPosicao(xml, aba, { ...de(o), w: o.largura, h: o.altura }), (o) => ancoraDePosicao(aba, de(o).x, de(o).y));
    return null;
  }

  /** Tudo que fica solto sobre as células, de baixo para cima (sem os ocultos). */
  #objetosDe(aba: Aba): Objeto[] {
    return [...this.#formasDa(aba), ...flutuantesDe(aba)].filter((o) => !(o.tipo === "forma" ? o.forma.oculto : o.oculto));
  }

  #desenharGraficos(ctx: CanvasRenderingContext2D, aba: Aba, planilha: Planilha): void {
    const lista = this.#objetosDe(aba);
    if (!lista.length) return;
    const cores = { fundo: this.#t.fundo, texto: this.#t.textoAuto, grade: this.#t.grade, borda: this.#t.separador };
    const fmt = (n: number): string => String(Math.round(n * 100) / 100).replace(".", this.#regiao.decimal);
    for (const g of lista) {
      const r = this.#retGrafico(aba, g);
      const passa = g.tipo === "forma" ? 24 + alcanceDaSombra(g.forma) + r.h * 0.13 + (g.forma.rotacao ? Math.max(r.w, r.h) / 2 : 0) : 0; // pontas de seta, de balão e forma girada saem do retângulo
      if (r.x - passa > this.#cw || r.y - passa > this.#ch || r.x + r.w + passa < 0 || r.y + r.h + passa < 0) continue;
      ctx.save();
      ctx.beginPath();
      ctx.rect(r.clip[0], r.clip[1], Math.max(0, r.clip[2] - r.clip[0]), Math.max(0, r.clip[3] - r.clip[1]));
      ctx.clip();
      this.#desvirado(ctx, r, () => {
        if (g.tipo === "forma") desenharForma(ctx, g.forma, r, pilhaDeFonte("Calibri"), this.#figura);
        else if (g.tipo === "imagem") this.#desenharImagem(ctx, g, r);
        else if (g.tipo === "controle") desenharControle(ctx, g, r, this.#valorDoControle(g), this.#usando?.c === g ? this.#usando.parte : null, pilhaDeFonte("Calibri"));
        else desenharGrafico(ctx, g, dadosDoGrafico(planilha, this.#abaAtual, g), r, cores, fmt);
      });
      if (this.#marcadas.includes(g) && g !== this.#graficoSel && this.#editavel) {
        ctx.strokeStyle = this.#t.selecao;
        ctx.lineWidth = 1.5;
        ctx.setLineDash([4, 3]);
        ctx.strokeRect(r.x, r.y, r.w, r.h);
        ctx.setLineDash([]);
      }
      if (g === this.#graficoSel && this.#editavel) {
        ctx.strokeStyle = this.#t.selecao;
        ctx.lineWidth = 2;
        if (g.tipo !== "forma" || !ehLinha(g.forma)) ctx.strokeRect(r.x, r.y, r.w, r.h);
        for (const [modo, hx, hy] of alcasDe(g, r, this.#rtl)) {
          ctx.fillStyle = this.#t.fundo;
          if (modo === "girar") {
            ctx.lineWidth = 1.5;
            ctx.beginPath();
            ctx.moveTo(hx, hy + 5);
            ctx.lineTo(hx, r.y);
            ctx.stroke();
            ctx.beginPath();
            ctx.arc(hx, hy, 5, 0, Math.PI * 2);
            ctx.fill();
            ctx.stroke();
            continue;
          }
          ctx.fillRect(hx - 4, hy - 4, 8, 8);
          ctx.lineWidth = 1.5;
          ctx.strokeRect(hx - 4, hy - 4, 8, 8);
        }
      }
      ctx.restore();
    }
  }

  /** A imagem pronta para desenhar; na primeira vez, manda decodificar e redesenha quando ficar pronta. */
  #bitmap(img: { mime: string; dados: Uint8Array }): ImageBitmap | null {
    const pronta = this.#imagens.get(img.dados);
    if (pronta === undefined) {
      this.#imagens.set(img.dados, null);
      createImageBitmap(new Blob([img.dados as Uint8Array<ArrayBuffer>], { type: img.mime })).then(
        (b) => {
          this.#imagens.set(img.dados, b);
          this.#agendar();
        },
        () => {}, // formato que o navegador não desenha
      );
    }
    return pronta ?? null;
  }

  /** A figura de uma ficha (dentro de grupos e formas), pela parte guardada do arquivo. */
  readonly #figura = (ficha: string): ImageBitmap | null => {
    const g = this.#planilha?.guardado;
    const alvo = g?.relacoes[ficha]?.alvo;
    const dados = alvo && g.partes[alvo];
    return dados ? this.#bitmap({ dados, mime: g.tipos[alvo] ?? "image/png" }) : null;
  };

  #desenharImagemNaCelula(ctx: CanvasRenderingContext2D, img: ImagemNaCelula, r: { x: number; y: number; w: number; h: number }): void {
    const pronta = this.#bitmap(img);
    if (!pronta) return;
    const folga = 2;
    const escala = Math.min((r.w - 2 * folga) / pronta.width, (r.h - 2 * folga) / pronta.height);
    if (!(escala > 0)) return;
    const w = pronta.width * escala;
    const h = pronta.height * escala;
    ctx.drawImage(pronta, r.x + (r.w - w) / 2, r.y + (r.h - h) / 2, w, h);
  }

  #desenharImagem(ctx: CanvasRenderingContext2D, img: Imagem, r: { x: number; y: number; w: number; h: number }): void {
    const pronta = this.#imagens.get(img.dados);
    if (pronta) {
      desenharFigura(ctx, pronta, img, r);
      return;
    }
    if (pronta === undefined) {
      this.#imagens.set(img.dados, null);
      createImageBitmap(new Blob([img.dados as Uint8Array<ArrayBuffer>], { type: img.mime })).then(
        (b) => {
          this.#imagens.set(img.dados, b);
          this.#agendar();
        },
        () => {}, // formato que o navegador não desenha (EMF, WMF...): fica o quadro, e o arquivo é preservado
      );
    }
    ctx.strokeStyle = this.#t.separador;
    ctx.strokeRect(r.x + 0.5, r.y + 0.5, r.w - 1, r.h - 1);
    ctx.fillStyle = this.#t.textoAuto;
    ctx.font = "12px system-ui, sans-serif";
    ctx.textAlign = "center";
    ctx.textBaseline = "middle";
    ctx.fillText("Imagem", r.x + r.w / 2, r.y + r.h / 2);
  }

  /** O que está sob o ponteiro entre os gráficos: uma alça do gráfico selecionado ou o corpo de algum. */
  #sobGrafico(e: PointerEvent, aba: Aba): { g: Objeto; modo: ModoGrafico } | null {
    const lista = this.#objetosDe(aba);
    if (!lista.length) return null;
    const rb = this.#rolagem.getBoundingClientRect();
    const px = (this.#clienteX(e) - rb.left) / this.#zoom;
    const py = (e.clientY - rb.top) / this.#zoom;
    const sel = this.#graficoSel;
    const folga = this.#dedo ? 16 : 6;
    if (sel && lista.includes(sel)) {
      const r = this.#retGrafico(aba, sel);
      for (const [modo, hx, hy] of alcasDe(sel, r, this.#rtl)) if (Math.abs(px - hx) <= folga && Math.abs(py - hy) <= folga) return { g: sel, modo };
    }
    for (let i = lista.length - 1; i >= 0; i--) {
      const g = lista[i]!;
      if (g.tipo === "forma" && g.forma.noGrupo) continue; // quem recebe o clique é o grupo; a parte, por #parteSob
      const r = this.#retGrafico(aba, g);
      const dentroDoPainel = px >= r.clip[0] && px <= r.clip[2] && py >= r.clip[1] && py <= r.clip[3];
      if (dentroDoPainel && acerta(g, r, px, py, this.#dedo ? 14 : 6, this.#rtl)) return { g, modo: "mover" };
    }
    return null;
  }

  /** A forma de dentro do grupo `o` que está sob o ponteiro. */
  #parteSob(e: MouseEvent, aba: Aba, o: Objeto): FormaNaTela | null {
    if (o.tipo !== "forma" || !(o.forma.grupo || o.forma.noGrupo)) return null;
    const rb = this.#rolagem.getBoundingClientRect();
    const px = (this.#clienteX(e) - rb.left) / this.#zoom;
    const py = (e.clientY - rb.top) / this.#zoom;
    return this.#formasDa(aba).filter((x) => x.forma.noGrupo && x.forma.parte !== undefined && x.forma.indice === o.forma.indice && acerta(x, this.#retGrafico(aba, x), px, py, this.#dedo ? 14 : 6, this.#rtl)).at(-1) ?? null;
  }

  /** O grupo `o`, ou uma forma dele, é o que está selecionado? */
  #dentroDoGrupo(o: Objeto): boolean {
    const sel = this.#graficoSel;
    return o.tipo === "forma" && !!o.forma.grupo && sel?.tipo === "forma" && sel.irmas === o.irmas && sel.forma.indice === o.forma.indice;
  }

  #apertarGrafico(e: PointerEvent, aba: Aba): boolean {
    if (!this.#editavel) return false;
    const alvo = this.#sobGrafico(e, aba);
    if (!alvo) {
      if (this.#marcadas.length) {
        this.#marcadas = [];
        this.#agendar();
      }
      return false;
    }
    // Ctrl (ou Shift) + clique: marca vários, para agrupar formas ou alinhar (como no Excel)
    if ((e.ctrlKey || e.metaKey || e.shiftKey) && alvo.modo === "mover") {
      e.preventDefault();
      this.#confirmarEdicao();
      const atual = this.#graficoSel;
      if (atual && atual !== alvo.g && !this.#marcadas.includes(atual)) this.#marcadas.push(atual);
      const k = this.#marcadas.indexOf(alvo.g);
      if (k >= 0) this.#marcadas.splice(k, 1);
      else this.#marcadas.push(alvo.g);
      this.#graficoSel = alvo.g;
      this.#rolagem.focus({ preventScroll: true });
      this.#agendar();
      return true;
    }
    if (alvo.g.tipo === "controle" && alvo.g !== this.#graficoSel) {
      this.#usarControle(e, aba, alvo.g);
      return true;
    }
    if (!this.#marcadas.includes(alvo.g)) this.#marcadas = [];
    this.#confirmarEdicao();
    this.#rolagem.focus({ preventScroll: true });
    const escolherParte = this.#dentroDoGrupo(alvo.g);
    this.#graficoSel = alvo.g;
    const p = posicaoAbsoluta(aba, alvo.g);
    this.#arrasteGrafico = {
      g: alvo.g,
      modo: alvo.modo,
      cx: this.#clienteX(e),
      cy: e.clientY,
      orig: { x: p.x, y: p.y, w: alvo.g.largura, h: alvo.g.altura },
      antes: { l: alvo.g.l, c: alvo.g.c, dx: alvo.g.dx, dy: alvo.g.dy, largura: alvo.g.largura, altura: alvo.g.altura },
      ...(alvo.g.tipo === "forma" ? { forma: alvo.g.forma, escolherParte } : {}),
    };
    this.#rolagem.setPointerCapture(e.pointerId);
    e.preventDefault();
    this.#agendar();
    return true;
  }

  #moverGrafico(e: PointerEvent, aba: Aba): void {
    const a = this.#arrasteGrafico!;
    const dx = (this.#clienteX(e) - a.cx) / this.#zoom;
    const dy = (e.clientY - a.cy) / this.#zoom;
    let { x, y, w, h } = a.orig;
    const m = a.modo;
    // a forma pode ser bem menor que um gráfico
    const minW = a.g.tipo === "forma" || a.g.tipo === "controle" ? 8 : MIN_GRAF_W;
    const minH = a.g.tipo === "forma" || a.g.tipo === "controle" ? 8 : MIN_GRAF_H;
    if (m === "girar" && a.g.tipo === "forma") {
      // ângulo do ponteiro em volta do centro (a alça começa em cima, a 0°); Shift: de 15 em 15
      const ccx = a.cx;
      const ccy = a.cy + (a.orig.h / 2 + ALCA_GIRAR) * this.#zoom;
      let graus = (Math.atan2((this.#clienteX(e) - ccx) * (this.#rtl ? -1 : 1), ccy - e.clientY) * 180) / Math.PI;
      if (e.shiftKey) graus = Math.round(graus / 15) * 15;
      const rot = Math.round((((a.forma!.rotacao ?? 0) + graus) % 360) + 360) % 360;
      a.g.forma = { ...a.forma!, rotacao: rot };
      this.#agendar();
      return;
    }
    if (m === "mover") {
      x += dx;
      y += dy;
    } else if ((m === "p1" || m === "p2") && a.g.tipo === "forma") {
      const pontas = pontasDaLinha(a.forma!, a.orig, this.#rtl);
      const [fx, fy] = pontas[m === "p1" ? 1 : 0];
      const [ox, oy] = pontas[m === "p1" ? 0 : 1];
      let nx = Math.max(0, ox + dx);
      let ny = Math.max(0, oy + dy);
      if (e.shiftKey) {
        // Shift: na horizontal, na vertical ou a 45 graus
        const [lx, ly] = [Math.abs(nx - fx), Math.abs(ny - fy)];
        if (lx > 2 * ly) ny = fy;
        else if (ly > 2 * lx) nx = fx;
        else ny = Math.max(0, fy + Math.sign(ny - fy) * lx);
      }
      [x, y, w, h] = [Math.min(fx, nx), Math.min(fy, ny), Math.abs(nx - fx), Math.abs(ny - fy)];
      const [ini, fim] = m === "p1" ? [[nx, ny], [fx, fy]] : [[fx, fy], [nx, ny]];
      a.g.forma = { ...a.forma!, virarH: fim[0]! < ini[0]! !== this.#rtl, virarV: fim[1]! < ini[1]! };
    } else {
      if (m.includes("w")) {
        const nx = Math.min(x + dx, x + w - minW);
        w += x - nx;
        x = nx;
      }
      if (m.includes("e")) w = Math.max(minW, w + dx);
      if (m.includes("n")) {
        const ny = Math.min(y + dy, y + h - minH);
        h += y - ny;
        y = ny;
      }
      if (m.includes("s")) h = Math.max(minH, h + dy);
    }
    if (a.g.tipo === "imagem" && m.length === 2 && m !== "mover") {
      const h2 = (w * a.orig.h) / a.orig.w;
      if (m.includes("n")) y += h - h2;
      h = h2;
    }
    const ancora = ancoraDePosicao(aba, Math.max(0, x), Math.max(0, y));
    Object.assign(a.g, ancora, { largura: w, altura: h });
    this.#montarGeometria(aba);
    this.#agendar();
  }

  #soltarGrafico(e: PointerEvent): void {
    const a = this.#arrasteGrafico!;
    this.#arrasteGrafico = null;
    if (this.#rolagem.hasPointerCapture(e.pointerId)) this.#rolagem.releasePointerCapture(e.pointerId);
    const depois = { l: a.g.l, c: a.g.c, dx: a.g.dx, dy: a.g.dy, largura: a.g.largura, altura: a.g.altura };
    if (e.pointerType === "touch") {
      const u = this.#ultimoToque;
      this.#ultimoToque = null;
      if (a.modo !== "girar" && JSON.stringify(depois) === JSON.stringify(a.antes) && u?.objeto === a.g && Date.now() - u.t < 450) {
        this.#tocouEm = Date.now();
        this.#editarObjeto((this.#aba && this.#parteSob(e, this.#aba, a.g)) ?? a.g);
        return;
      }
      queueMicrotask(() => this.#mostrarAcoes()); // depois de o comando trocar a forma pela leitura nova
    }
    if (a.g.tipo === "forma") {
      const aba = this.#aba;
      const virada = a.g.forma;
      a.g.forma = a.forma!;
      if (a.modo === "girar") {
        const rot = virada.rotacao ?? 0;
        if (aba && rot !== (a.forma!.rotacao ?? 0)) this.#trocarForma("Girar forma", aba, a.g, (xml) => comAparencia(xml, { rotacao: rot }));
        else this.#agendar();
        return;
      }
      if (!aba) return;
      if (JSON.stringify(depois) === JSON.stringify(a.antes)) {
        if (a.escolherParte) this.#graficoSel = this.#parteSob(e, aba, a.g) ?? a.g;
        this.#agendar();
        return;
      }
      const p = posicaoAbsoluta(aba, depois);
      const linhaReta = a.modo === "p1" || a.modo === "p2";
      this.#trocarForma(a.modo === "mover" ? "Mover forma" : "Redimensionar forma", aba, a.g, (xml) =>
        comPosicao(xml, aba, { ...p, w: depois.largura, h: depois.altura }, linhaReta ? { h: virada.virarH, v: virada.virarV } : undefined));
      return;
    }
    if (JSON.stringify(depois) === JSON.stringify(a.antes)) return;
    const g = a.g;
    this.#executar({
      rotulo: a.modo === "mover" ? "Mover gráfico" : "Redimensionar gráfico",
      fazer: () => Object.assign(g, depois),
      desfazer: () => Object.assign(g, a.antes),
    });
  }

  /** Editar gráfico: título, tipo, legenda, empilhado, limites do eixo e as séries (nome, valores, cor, coluna/linha). */
  async editarGrafico(): Promise<void> {
    const g = this.graficoSelecionado;
    if (!this.#editavel) return;
    if (!g) {
      void this.#escolher("Editar gráfico", "Clique num gráfico para selecioná-lo e tente de novo (ou dê dois cliques nele).", ["OK"]);
      return;
    }
    const novo = await this.#dialogoGrafico(g);
    if (!novo) return;
    const antes = { ...g, series: g.series.map((s) => ({ ...s })) };
    const depois = { ...novo, xmlOriginal: undefined };
    const aplicar = (x: Grafico): void => {
      Object.assign(g, x, { series: x.series.map((s) => ({ ...s })) });
      // campos que sumiram (ex.: limite apagado) não podem ficar do estado anterior
      for (const k of ["eixoMin", "eixoMax", "tituloCategorias", "tituloValores", "tituloValores2", "rotulos", "tabela", "xmlOriginal"] as const) if (x[k] === undefined) delete g[k];
    };
    this.#executar({ rotulo: "Editar gráfico", fazer: () => aplicar(depois), desfazer: () => aplicar(antes) });
  }

  #dialogoGrafico(g: Grafico): Promise<Grafico | null> {
    return new Promise((responder) => {
      const fundo = document.createElement("div");
      Object.assign(fundo.style, { position: "fixed", inset: "0", zIndex: "1000", display: "flex", alignItems: "center", justifyContent: "center", background: "rgba(0,0,0,.35)" });
      const caixa = document.createElement("form");
      caixa.setAttribute("role", "dialog");
      caixa.setAttribute("aria-label", "Editar gráfico");
      caixa.noValidate = true; // os avisos são os da própria janela, no idioma do U2
      Object.assign(caixa.style, { display: "flex", flexDirection: "column", gap: "8px", width: "560px", maxWidth: "94%", maxHeight: "90%", overflow: "auto", padding: "16px", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), border: `1px solid ${v("borda")}`, font: "13px system-ui, sans-serif" });
      const campo = { padding: "4px 6px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", minWidth: "0" };
      const opcoes = (s: HTMLSelectElement, lista: Array<[string, string]>, atual: string): void => {
        for (const [val, t] of lista) {
          const o = new Option(t, val);
          Object.assign(o.style, { background: v("faixaBg"), color: v("botaoTexto") });
          s.append(o);
        }
        s.value = atual;
      };
      const linha = (rotulo: string, ...els: HTMLElement[]): HTMLLabelElement => {
        const l = document.createElement("label");
        Object.assign(l.style, { display: "grid", gridTemplateColumns: "110px 1fr", gap: "8px", alignItems: "center" });
        const t = document.createElement("span");
        t.textContent = rotulo;
        const d = document.createElement("div");
        Object.assign(d.style, { display: "flex", gap: "6px", alignItems: "center" });
        d.append(...els);
        l.append(t, d);
        return l;
      };
      const titulo = document.createElement("strong");
      titulo.textContent = "Editar gráfico";
      const tTitulo = Object.assign(document.createElement("input"), { value: g.titulo ?? "" });
      tTitulo.setAttribute("aria-label", "Título do gráfico");
      Object.assign(tTitulo.style, campo, { flex: "1" });
      const tTipo = document.createElement("select");
      tTipo.setAttribute("aria-label", "Tipo do gráfico");
      Object.assign(tTipo.style, campo);
      opcoes(tTipo, [["coluna", "Colunas"], ["barra", "Barras"], ["linha", "Linhas"], ["area", "Áreas"], ["pizza", "Pizza"], ["dispersao", "Dispersão"], ["combinacao", "Combinação"], ["radar", "Radar"], ["bolhas", "Bolhas"], ["rosca", "Rosca"], ["acoes", "Ações"], ["histograma", "Histograma"], ["pareto", "Pareto"], ["caixa", "Caixa"], ["treemap", "Treemap"], ["explosao", "Explosão solar"], ["funil", "Funil"], ["cascata", "Cascata"], ...(g.tipo === "mapa" ? [["mapa", "Mapa"] as [string, string]] : [])], g.tipo);
      const tLeg = document.createElement("select");
      tLeg.setAttribute("aria-label", "Legenda");
      Object.assign(tLeg.style, campo);
      opcoes(tLeg, [["", "Sem legenda"], ["r", "À direita"], ["b", "Embaixo"], ["t", "Em cima"], ["l", "À esquerda"]], g.legenda ?? "");
      const tEmp = Object.assign(document.createElement("input"), { type: "checkbox", checked: g.empilhado });
      tEmp.setAttribute("aria-label", "Empilhado");
      const numTexto = (n: number | undefined): string => (n === undefined ? "" : String(n).replace(".", this.#regiao.decimal));
      // o rótulo e o campo dele não se separam quando a linha quebra na tela estreita
      const par = (rotulo: string, campoDoPar: HTMLElement): HTMLSpanElement => {
        const s = document.createElement("span");
        Object.assign(s.style, { display: "inline-flex", gap: "6px", alignItems: "center" });
        s.append(Object.assign(document.createElement("span"), { textContent: rotulo }), campoDoPar);
        return s;
      };
      const tMin = Object.assign(document.createElement("input"), { value: numTexto(g.eixoMin), placeholder: "automático" });
      const tMax = Object.assign(document.createElement("input"), { value: numTexto(g.eixoMax), placeholder: "automático" });
      tMin.setAttribute("aria-label", "Mínimo do eixo");
      tMax.setAttribute("aria-label", "Máximo do eixo");
      for (const x of [tMin, tMax]) Object.assign(x.style, campo, { width: "90px" });
      // títulos dos eixos, rótulos e tabela de dados: cada um só aparece nos tipos que o aceitam
      const texto = (rotulo: string, valor: string | undefined): HTMLInputElement => {
        const x = Object.assign(document.createElement("input"), { value: valor ?? "", maxLength: 255, placeholder: tr("título do eixo") });
        x.setAttribute("aria-label", rotulo);
        Object.assign(x.style, campo, { flex: "1", width: "100%" });
        return x;
      };
      const tCat = texto("Título do eixo das categorias", g.tituloCategorias);
      const tVal = texto("Título do eixo dos valores", g.tituloValores);
      const tVal2 = texto("Título do segundo eixo", g.tituloValores2);
      const marcar = (rotulo: string, ligado: boolean, nome = rotulo): { el: HTMLLabelElement; x: HTMLInputElement } => {
        const el = document.createElement("label");
        Object.assign(el.style, { display: "inline-flex", gap: "4px", alignItems: "center", whiteSpace: "nowrap" });
        const x = Object.assign(document.createElement("input"), { type: "checkbox", checked: ligado });
        x.setAttribute("aria-label", nome);
        el.append(x, Object.assign(document.createElement("span"), { textContent: rotulo }));
        return { el, x };
      };
      const mRotulos = marcar("Rótulos de dados", !!g.rotulos);
      const mTabela = marcar("Tabela de dados", !!g.tabela);
      const lCat = linha("Eixo categorias", tCat);
      const lVal = linha("Eixo valores", tVal);
      const lVal2 = linha("Segundo eixo", tVal2);
      const lMostrar = document.createElement("div");
      Object.assign(lMostrar.style, { display: "grid", gridTemplateColumns: "110px 1fr", gap: "8px", alignItems: "center" });
      const cMostrar = document.createElement("div");
      Object.assign(cMostrar.style, { display: "flex", gap: "14px", flexWrap: "wrap" });
      cMostrar.append(mRotulos.el, mTabela.el);
      lMostrar.append(Object.assign(document.createElement("span"), { textContent: "Mostrar" }), cMostrar);
      const ver = (el: HTMLElement, sim: boolean, como: string): void => void (el.style.display = sim ? como : "none");
      /** Mostra só o que o tipo escolhido aceita. */
      const conferirTipo = (): void => {
        const quem = { tipo: tTipo.value as TipoGrafico, empilhado: tEmp.checked };
        ver(lCat, aceitaTitulos(quem.tipo), "grid");
        ver(lVal, aceitaTitulos(quem.tipo), "grid");
        ver(mRotulos.el, aceitaRotulos(quem.tipo), "inline-flex");
        ver(mTabela.el, aceitaTabela(quem.tipo), "inline-flex");
        ver(lMostrar, aceitaRotulos(quem.tipo) || aceitaTabela(quem.tipo), "grid");
        const dois = aceitaSegundoEixo(quem.tipo) && linhas.length > 1;
        ver(lVal2, dois && linhas.some((l) => l.eixo2.x.checked), "grid");
        for (const l of linhas) {
          const tendencia = aceitaTendencia(quem);
          ver(l.extras, tendencia || dois, "flex");
          ver(l.tendencia, tendencia, "");
          ver(l.eixo2.el, dois, "inline-flex");
          const t = tendencia ? l.tendencia.value : "";
          ver(l.numero, t === "polinomial" || t === "media", "");
          l.numero.title = t === "polinomial" ? "Grau (2 a 6)" : "Períodos";
          l.numero.setAttribute("max", t === "polinomial" ? "6" : "255");
          ver(l.equacao.el, !!t && t !== "media", "inline-flex");
          ver(l.r2.el, !!t && t !== "media", "inline-flex");
        }
      };
      tTipo.addEventListener("change", () => conferirTipo());
      tEmp.addEventListener("change", () => conferirTipo());
      // séries
      const lista = document.createElement("div");
      Object.assign(lista.style, { display: "flex", flexDirection: "column", gap: "6px", border: `1px solid ${v("borda")}`, borderRadius: "6px", padding: "6px" });
      type Linha = { nome: HTMLInputElement; valores: HTMLInputElement; cor: HTMLInputElement; tipo: HTMLSelectElement; base: Grafico["series"][number]; el: HTMLDivElement; extras: HTMLDivElement; tendencia: HTMLSelectElement; numero: HTMLInputElement; equacao: Marca; r2: Marca; eixo2: Marca };
      type Marca = ReturnType<typeof marcar>;
      const linhas: Linha[] = [];
      const addSerie = (s: Grafico["series"][number], i: number): void => {
        const el = document.createElement("div");
        el.dataset.u2Ficha = "";
        Object.assign(el.style, { display: "grid", gridTemplateColumns: "1fr 1.4fr 36px 90px 24px", gap: "4px", alignItems: "center" });
        const nome = Object.assign(document.createElement("input"), { value: s.nomeRef ? `=${s.nomeRef}` : (s.nome ?? "") });
        nome.setAttribute("aria-label", `Nome da série ${i + 1}`);
        const valores = Object.assign(document.createElement("input"), { value: s.valores ? `=${s.valores}` : "" });
        nome.placeholder = tr("Nome");
        valores.placeholder = tr("Valores (=Aba!$B$2:$B$9)");
        valores.setAttribute("aria-label", `Valores da série ${i + 1}`);
        const cor = Object.assign(document.createElement("input"), { type: "color", value: (s.cor ?? PALETA[i % PALETA.length]!).toLowerCase() });
        cor.setAttribute("aria-label", `Cor da série ${i + 1}`);
        const tipo = document.createElement("select");
        tipo.setAttribute("aria-label", `Tipo da série ${i + 1}`);
        opcoes(tipo, [["coluna", "Coluna"], ["linha", "Linha"]], s.tipoSerie ?? (i ? "linha" : "coluna"));
        const tirar = document.createElement("button");
        tirar.type = "button";
        tirar.textContent = "✕";
        tirar.title = "Tirar a série";
        for (const x of [nome, valores, tipo, tirar]) Object.assign(x.style, campo);
        Object.assign(cor.style, { width: "36px", height: "26px", padding: "0", border: "none", background: "transparent" });
        // segunda linha da série: tendência e eixo da direita
        const extras = document.createElement("div");
        Object.assign(extras.style, { gridColumn: "1 / -1", display: "flex", flexWrap: "wrap", gap: "6px 12px", alignItems: "center", fontSize: "12px" });
        const tendencia = document.createElement("select");
        tendencia.setAttribute("aria-label", `Tendência da série ${i + 1}`);
        opcoes(tendencia, [["", "Sem tendência"], ...(Object.entries(NOMES_TENDENCIA) as Array<[string, string]>)], s.tendencia?.tipo ?? "");
        const numero = Object.assign(document.createElement("input"), { type: "number", min: "2", value: String((s.tendencia?.tipo === "media" ? s.tendencia.periodos : s.tendencia?.grau) ?? 2) });
        numero.setAttribute("aria-label", `Grau ou períodos da série ${i + 1}`);
        for (const x of [tendencia, numero]) Object.assign(x.style, campo);
        numero.style.width = "56px";
        const equacao = marcar("Equação", !!s.tendencia?.equacao, `Equação da série ${i + 1}`);
        const r2 = marcar("R²", !!s.tendencia?.r2, `R² da série ${i + 1}`);
        const eixo2 = marcar("Eixo da direita", !!s.eixo2, `Eixo da direita na série ${i + 1}`);
        extras.append(tendencia, numero, equacao.el, r2.el, eixo2.el);
        tendencia.addEventListener("change", () => conferirTipo());
        eixo2.x.addEventListener("change", () => conferirTipo());
        const l: Linha = { nome, valores, cor, tipo, base: s, el, extras, tendencia, numero, equacao, r2, eixo2 };
        tirar.addEventListener("click", () => {
          linhas.splice(linhas.indexOf(l), 1);
          el.remove();
          conferirTipo();
        });
        el.append(nome, valores, cor, tipo, tirar, extras);
        lista.append(el);
        linhas.push(l);
      };
      g.series.forEach(addSerie);
      conferirTipo();
      const cab = document.createElement("div");
      cab.dataset.u2Titulos = "";
      Object.assign(cab.style, { display: "grid", gridTemplateColumns: "1fr 1.4fr 36px 90px 24px", gap: "4px", fontSize: "11px", opacity: "0.75" });
      for (const t of ["Nome (texto ou =célula)", "Valores (=Aba!$B$2:$B$9)", "Cor", "Na combinação", ""]) cab.append(Object.assign(document.createElement("span"), { textContent: t }));
      lista.prepend(cab);
      const mais = document.createElement("button");
      mais.type = "button";
      mais.textContent = "+ Série";
      Object.assign(mais.style, campo, { alignSelf: "flex-start", cursor: "pointer" });
      mais.addEventListener("click", () => {
        addSerie({ valores: g.series[0]?.valores ?? "", ...(g.series[0]?.categorias ? { categorias: g.series[0].categorias } : {}) }, linhas.length);
        conferirTipo();
      });
      const aviso = document.createElement("div");
      Object.assign(aviso.style, { color: "#c0392b", minHeight: "1em" });
      const botoes = document.createElement("div");
      Object.assign(botoes.style, { display: "flex", justifyContent: "flex-end", gap: "8px" });
      const botao = (t: string, tipo: "submit" | "button"): HTMLButtonElement => {
        const b = document.createElement("button");
        b.type = tipo;
        b.textContent = t;
        Object.assign(b.style, { padding: "5px 14px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", cursor: "pointer" });
        return b;
      };
      const cancelar = botao("Cancelar", "button");
      botoes.append(cancelar, botao("OK", "submit"));
      caixa.append(titulo, linha("Título", tTitulo), linha("Tipo", tTipo), linha("Legenda", tLeg), linha("Empilhado", tEmp), linha("Eixo de valores", par("mín.", tMin), par("máx.", tMax)), lCat, lVal, lVal2, lMostrar, lista, mais, aviso, botoes);
      fundo.append(caixa);
      const fechar = (x: Grafico | null): void => {
        fundo.remove();
        this.#rolagem.focus({ preventScroll: true });
        responder(x);
      };
      const lerNumero = (t: string): number | undefined | null => {
        const s = t.trim();
        if (!s) return undefined;
        const n = Number(s.replace(/\./g, this.#regiao.decimal === "," ? "" : ".").replace(this.#regiao.decimal, "."));
        return Number.isFinite(n) ? n : null;
      };
      caixa.addEventListener("submit", (e) => {
        e.preventDefault();
        const eixoMin = lerNumero(tMin.value);
        const eixoMax = lerNumero(tMax.value);
        if (eixoMin === null || eixoMax === null || (eixoMin !== undefined && eixoMax !== undefined && eixoMin >= eixoMax)) {
          aviso.textContent = "O mínimo e o máximo do eixo precisam ser números, com o mínimo menor que o máximo.";
          return;
        }
        if (!linhas.length) {
          aviso.textContent = "O gráfico precisa de ao menos uma série.";
          return;
        }
        const tipo = tTipo.value as TipoGrafico;
        const quem = { tipo, empilhado: tEmp.checked };
        const ruim = linhas.find((l) => aceitaTendencia(quem) && ["polinomial", "media"].includes(l.tendencia.value) && !(Number.isInteger(Number(l.numero.value)) && Number(l.numero.value) >= 2 && Number(l.numero.value) <= (l.tendencia.value === "media" ? 255 : 6)));
        if (ruim) {
          aviso.textContent = ruim.tendencia.value === "media" ? "Os períodos da média móvel vão de 2 a 255." : "O grau da tendência polinomial vai de 2 a 6.";
          ruim.numero.focus();
          return;
        }
        if (aceitaSegundoEixo(tipo) && linhas.length > 1 && linhas.every((l) => l.eixo2.x.checked)) {
          aviso.textContent = "Deixe ao menos uma série no eixo da esquerda.";
          return;
        }
        const series = linhas.map((l) => {
          const nome = l.nome.value.trim();
          const s: Grafico["series"][number] = { ...l.base, valores: l.valores.value.trim().replace(/^=/, ""), cor: l.cor.value.toUpperCase() };
          delete s.nome;
          delete s.nomeRef;
          if (nome.startsWith("=")) s.nomeRef = nome.slice(1);
          else if (nome) s.nome = nome;
          if (s.valores !== l.base.valores) delete s.cacheValores;
          if (tTipo.value === "combinacao") s.tipoSerie = l.tipo.value === "linha" ? "linha" : "coluna";
          else delete s.tipoSerie;
          delete s.eixo2;
          delete s.tendencia;
          if (aceitaSegundoEixo(tipo) && linhas.length > 1 && l.eixo2.x.checked) s.eixo2 = true;
          const t = l.tendencia.value as TipoTendencia | "";
          if (t && aceitaTendencia(quem)) {
            s.tendencia = {
              tipo: t,
              ...(t === "polinomial" ? { grau: Number(l.numero.value) } : t === "media" ? { periodos: Number(l.numero.value) } : {}),
              ...(t !== "media" && l.equacao.x.checked ? { equacao: true as const } : {}),
              ...(t !== "media" && l.r2.x.checked ? { r2: true as const } : {}),
            };
          }
          return s;
        });
        const eixos = aceitaTitulos(tipo);
        fechar({
          ...g, tipo, titulo: tTitulo.value.trim() || null, legenda: (tLeg.value || null) as Grafico["legenda"], empilhado: tEmp.checked, eixoMin, eixoMax, series,
          tituloCategorias: (eixos && tCat.value.trim()) || undefined,
          tituloValores: (eixos && tVal.value.trim()) || undefined,
          tituloValores2: (series.some((s) => s.eixo2) && tVal2.value.trim()) || undefined,
          rotulos: (aceitaRotulos(tipo) && mRotulos.x.checked) || undefined,
          tabela: (aceitaTabela(tipo) && mTabela.x.checked) || undefined,
        });
      });
      cancelar.addEventListener("click", () => fechar(null));
      fundo.addEventListener("keydown", (e) => {
        e.stopPropagation();
        if (e.key === "Escape") fechar(null);
      });
      this.#raiz.append(fundo);
      tTitulo.focus();
    });
  }

  #apagarGrafico(): void {
    const aba = this.#aba;
    const g = this.#graficoSel;
    if (!aba || !g) return;
    if (g.tipo === "forma" && g.forma.noGrupo && this.#formasDa(aba).some((o) => o !== g && o.forma.noGrupo && o.forma.indice === g.forma.indice)) {
      this.#graficoSel = this.#formasDa(aba).find((o) => o.forma.grupo && o.forma.indice === g.forma.indice) ?? null;
      this.#trocarForma("Excluir forma", aba, g, () => "");
      return;
    }
    if (g.tipo === "forma") {
      this.#trocarPreservado("Excluir forma", aba, { formas: aba.preservado?.formas?.filter((_, k) => k !== g.forma.indice) });
      return;
    }
    const lista: Flutuante[] | undefined = g.tipo === "imagem" ? aba.imagens : g.tipo === "controle" ? aba.controles : aba.graficos;
    const i = lista?.indexOf(g) ?? -1;
    if (!lista || i < 0) return;
    this.#graficoSel = null;
    this.#executar({
      rotulo: g.tipo === "imagem" ? "Excluir imagem" : g.tipo === "controle" ? "Excluir controle" : "Excluir gráfico",
      fazer: () => {
        const k = lista.indexOf(g);
        if (k >= 0) lista.splice(k, 1);
      },
      desfazer: () => {
        lista.splice(Math.min(i, lista.length), 0, g);
      },
    });
  }

  /** Coloca uma imagem na célula ativa, no tamanho natural (limitado a 480 px de largura). */
  async inserirImagem(dados: Uint8Array, mime: string, nome?: string, lado?: number): Promise<Imagem | null> {
    const aba = this.#aba;
    if (!aba || !this.#editavel) return null;
    let bitmap: ImageBitmap;
    try {
      bitmap = await createImageBitmap(new Blob([dados as Uint8Array<ArrayBuffer>], { type: mime }));
    } catch {
      return null;
    }
    if (this.#aba !== aba) return null;
    const escala = lado ? lado / Math.max(bitmap.width, bitmap.height) : Math.min(1, 480 / bitmap.width, 360 / bitmap.height);
    const img: Imagem = { tipo: "imagem", mime, dados, nome, l: this.#sel?.l ?? 0, c: this.#sel?.c ?? 0, dx: 0, dy: 0, largura: Math.round(bitmap.width * escala), altura: Math.round(bitmap.height * escala) };
    this.#imagens.set(dados, bitmap);
    const lista = (aba.imagens ??= []);
    this.#executar({
      rotulo: "Inserir imagem",
      fazer: () => {
        if (!lista.includes(img)) lista.push(img);
      },
      desfazer: () => {
        const k = lista.indexOf(img);
        if (k >= 0) lista.splice(k, 1);
      },
    });
    this.#graficoSel = img;
    this.#agendar();
    return img;
  }

  #escolherImagem(naCelula: boolean | "fundo" = false): void {
    const entrada = document.createElement("input");
    entrada.type = "file";
    entrada.accept = "image/png,image/jpeg,image/gif,image/bmp";
    entrada.addEventListener("change", () => {
      const f = entrada.files?.[0];
      if (!f) return;
      void f.arrayBuffer().then((b): unknown => (naCelula === "fundo" ? this.definirPlanoDeFundo({ mime: f.type || "image/png", dados: new Uint8Array(b) }) : naCelula ? this.inserirImagemNaCelula(new Uint8Array(b), f.type || "image/png", f.name.replace(/\.[^.]+$/, "")) : this.inserirImagem(new Uint8Array(b), f.type || "image/png", f.name)));
    });
    entrada.click();
  }

  /** Põe a imagem dentro da célula ativa (Excel 365: Colocar na célula). `alt`: texto alternativo. */
  async inserirImagemNaCelula(dados: Uint8Array, mime: string, alt?: string): Promise<boolean> {
    const aba = this.#aba;
    const sel = this.#sel;
    if (!aba || !sel || !this.#editavel) return false;
    try {
      this.#imagens.set(dados, await createImageBitmap(new Blob([dados as Uint8Array<ArrayBuffer>], { type: mime })));
    } catch {
      void this.#escolher("Imagem na célula", "Não consegui ler esta imagem. Use PNG, JPEG, GIF ou BMP.", ["OK"]);
      return false;
    }
    if (this.#aba !== aba) return false;
    const k = chave(sel.l, sel.c);
    const antes = aba.celulas.get(k);
    const depois: Celula = { valor: "#VALUE!", texto: "#VALUE!", erro: true, estilo: antes?.estilo ?? 0, imagem: { mime, dados, ...(alt ? { alt } : {}) } };
    this.#executar(comandoCelulas("Imagem na célula", [{ aba, chave: k, antes, depois }]));
    return true;
  }

  // ---- formas e caixas de texto

  /** Troca parte do que a aba guarda como XML (formas, minigráficos). Nenhuma célula muda, então nada é recalculado. */
  #trocarPreservado(rotulo: string, aba: Aba, mudanca: Partial<Preservado>): void {
    const antes = aba.preservado;
    const depois: Preservado = { ...antes, ...mudanca };
    if (!depois.formas?.length) delete depois.formas;
    if (!depois.sparklines?.length) delete depois.sparklines;
    this.#executar({
      rotulo,
      afetadas: [],
      fazer: () => void (aba.preservado = depois),
      desfazer: () => {
        if (antes) aba.preservado = antes;
        else delete aba.preservado;
      },
    });
  }

  #trocarForma(rotulo: string, aba: Aba, o: FormaNaTela, f: (xml: string) => string): void {
    const formas = aba.preservado?.formas;
    const xml = formas?.[o.forma.indice];
    if (!formas || xml === undefined) return;
    const novo = o.forma.parte === undefined ? f(xml) : comParte(xml, o.forma.parte, f);
    if (novo !== xml) this.#trocarPreservado(rotulo, aba, { formas: formas.map((x, i) => (i === o.forma.indice ? novo : x)) });
  }

  /** A aba protegida deixa mexer nas formas? Se não, avisa. */
  #podeMexerNasFormas(aba: Aba): boolean {
    const prot = protecaoDa(aba);
    if (!prot || prot.permite.has("objects")) return true;
    this.#avisarProtegida();
    return false;
  }

  /** Acrescenta a forma por cima das outras e a deixa selecionada. */
  #acrescentarForma(aba: Aba, xml: string): FormaNaTela | null {
    const antes = aba.preservado?.formas ?? [];
    this.#trocarPreservado("Inserir forma", aba, { formas: [...antes, xml] });
    if (aba.preservado?.formas?.length !== antes.length + 1) return null; // a proteção barrou
    this.#graficoSel = this.#formasDa(aba).at(-1) ?? null;
    this.#agendar();
    return this.#graficoSel?.tipo === "forma" ? this.#graficoSel : null;
  }

  /** Um lugar livre perto da célula ativa: uma forma nova não pode esconder a anterior. */
  #lugarLivre(aba: Aba): { x: number; y: number } {
    const { l, c } = this.#sel ?? { l: 0, c: 0 };
    let { x, y } = posicaoAbsoluta(aba, { l, c, dx: 0, dy: 0 });
    while (this.#formasDa(aba).some((o) => ((p) => Math.abs(p.x - x) < 2 && Math.abs(p.y - y) < 2)(posicaoAbsoluta(aba, o)))) {
      x += 14;
      y += 14;
    }
    return { x, y };
  }

  #inserirXml(w: number, h: number, xml: (aba: Aba, r: { x: number; y: number; w: number; h: number }) => string): void {
    const aba = this.#aba;
    if (!aba || !this.#editavel || !this.#podeMexerNasFormas(aba)) return;
    this.#confirmarEdicao();
    if (!this.#acrescentarForma(aba, xml(aba, { ...this.#lugarLivre(aba), w, h }))) return;
    this.#garantirVisivel(this.#sel?.l ?? 0, this.#sel?.c ?? 0);
    this.#rolagem.focus({ preventScroll: true });
  }

  // ---- desenho à mão

  #desenho: { modo: ModoDeDesenho; pontos: Ponto2[] | null; cursor: string } | null = null;

  #ligarDesenho(modo: ModoDeDesenho | null): void {
    if (modo) this.#confirmarEdicao();
    this.#desenho = modo ? { modo, pontos: null, cursor: modo.tipo === "borracha" ? "cell" : "crosshair" } : null;
    // com a caneta na mão, o dedo risca em vez de rolar
    this.#rolagem.style.touchAction = modo ? "none" : "pan-x pan-y";
    this.#rolagem.style.cursor = this.#desenho?.cursor ?? "default";
    if (modo) this.#graficoSel = null;
    this.#agendar();
  }

  /** O ponteiro em px da planilha (sem cabeçalhos, com a rolagem e os painéis congelados). */
  #pontoNaAba(e: PointerEvent, aba: Aba): Ponto2 {
    const { px, py } = this.#pontoDe(e);
    const { x, y } = this.#geo;
    const [ax, ay] = [px - this.#lc, py - this.#ac];
    return [Math.max(0, ax < x[Math.min(aba.congelarColunas, x.length - 1)]! ? ax : ax + this.#sx), Math.max(0, ay < y[Math.min(aba.congelarLinhas, y.length - 1)]! ? ay : ay + this.#sy)];
  }

  /** Eventos do ponteiro enquanto se desenha. Devolve true se o evento era do desenho. */
  #desenhando(e: PointerEvent): boolean {
    const d = this.#desenho;
    const aba = this.#aba;
    if (!d || !aba) return false;
    this.#rolagem.style.cursor = d.cursor;
    if (e.type === "pointerdown") {
      if (e.button !== 0 || !e.isPrimary) return true;
      const { px, py } = this.#pontoDe(e);
      // a barra de rolagem e os cabeçalhos continuam valendo
      if (px < this.#lc || py < this.#ac || px > this.#cw || py > this.#ch) return false;
      if (!this.#editavel || !this.#podeMexerNasFormas(aba)) return true;
      e.preventDefault();
      this.#rolagem.setPointerCapture(e.pointerId);
      d.pontos = [this.#pontoNaAba(e, aba)];
      if (d.modo.tipo === "borracha") this.#apagarRisco(aba, px, py);
    } else if (e.type === "pointermove") {
      if (!d.pontos || !e.isPrimary) return true;
      if (d.modo.tipo === "borracha") {
        const { px, py } = this.#pontoDe(e);
        this.#apagarRisco(aba, px, py);
        return true;
      }
      const todos = e.getCoalescedEvents?.() ?? [];
      for (const x of todos.length ? todos : [e]) d.pontos.push(this.#pontoNaAba(x, aba));
      this.#agendar();
    } else {
      const p = d.pontos;
      d.pontos = null;
      if (this.#rolagem.hasPointerCapture(e.pointerId)) this.#rolagem.releasePointerCapture(e.pointerId);
      if (p && e.type === "pointerup" && d.modo.tipo !== "borracha") {
        // o risco foi feito na tela espelhada, e a forma aparece desvirada no mesmo retângulo
        const xs = p.map((q) => q[0]);
        const eixo = Math.min(...xs) + Math.max(...xs);
        this.#acrescentarForma(aba, xmlDoRisco(aba, this.#rtl ? p.map(([a, b]): Ponto2 => [eixo - a, b]) : p, d.modo.cor, d.modo.espessura, d.modo.tipo === "marcador" ? 0.5 : 1));
        this.#graficoSel = null;
      }
      this.#agendar();
    }
    return true;
  }

  #apagarRisco(aba: Aba, px: number, py: number): void {
    const o = this.#formasDa(aba).filter((x) => x.forma.tracado && !x.forma.fundo && !x.forma.noGrupo && !x.forma.oculto && acerta(x, this.#retGrafico(aba, x), px, py, this.#dedo ? 12 : 6, this.#rtl)).at(-1);
    if (o) this.#trocarPreservado("Excluir forma", aba, { formas: aba.preservado?.formas?.filter((_, k) => k !== o.forma.indice) });
  }

  /** O risco que está sendo feito. */
  #pintarRisco(ctx: CanvasRenderingContext2D, aba: Aba): void {
    const d = this.#desenho;
    if (!d?.pontos || d.modo.tipo === "borracha") return;
    const { x, y } = this.#geo;
    const [cx, cy] = [x[Math.min(aba.congelarColunas, x.length - 1)]!, y[Math.min(aba.congelarLinhas, y.length - 1)]!];
    ctx.save();
    Object.assign(ctx, { strokeStyle: d.modo.cor, lineWidth: d.modo.espessura, lineCap: "round", lineJoin: "round", globalAlpha: d.modo.tipo === "marcador" ? 0.5 : 1 });
    ctx.beginPath();
    d.pontos.forEach(([a, b], i) => {
      const [p, q] = [this.#lc + (a < cx ? a : a - this.#sx), this.#ac + (b < cy ? b : b - this.#sy)];
      if (i) ctx.lineTo(p, q);
      else ctx.moveTo(p, q);
    });
    ctx.stroke();
    ctx.restore();
  }

  /** Inserir → Formas: `tipo` é o nome da figura no Excel (rect, ellipse, rightArrow…), linha, seta, setaDupla ou caixa (caixa de texto). */
  inserirForma(tipo: string): Forma | null {
    const aba = this.#aba;
    if (!aba || !this.#editavel || !this.#podeMexerNasFormas(aba)) return null;
    this.#confirmarEdicao();
    const { l, c } = this.#sel ?? { l: 0, c: 0 };
    const { x, y } = this.#lugarLivre(aba);
    const reta = LINHAS.some(([t]) => t === tipo);
    const o = this.#acrescentarForma(aba, xmlDaForma(aba, tipo, { x, y, w: tipo === "caixa" ? 200 : 150, h: reta ? 60 : 90 }));
    if (!o) return null;
    this.#garantirVisivel(l, c);
    if (tipo === "caixa") this.#escreverNaForma(o);
    else this.#rolagem.focus({ preventScroll: true });
    return o.forma;
  }

  /** Texto, letra, figura, preenchimento e contorno da forma selecionada. */
  async formatarForma(): Promise<void> {
    const aba = this.#aba;
    if (!aba || !this.#editavel) return;
    this.#confirmarEdicao();
    const o = this.#graficoSel;
    if (o?.tipo !== "forma") {
      void this.#escolher("Formatar forma", "Clique numa forma ou caixa de texto para selecioná-la e tente de novo.", ["OK"]);
      return;
    }
    if (o.forma.grupo) {
      void this.#escolher("Formatar forma", "Isto é um grupo. Clique de novo numa das formas dele para escolher só ela e tente outra vez.", ["OK"]);
      return;
    }
    if (!this.#podeMexerNasFormas(aba)) return;
    const m = await new Promise<MudancaDaForma | null>((responder) => {
      const el = criarDialogoForma(o.forma, (x) => {
        el.remove();
        this.#rolagem.focus({ preventScroll: true });
        responder(x);
      });
      this.#raiz.append(el);
      el.querySelector<HTMLElement>("textarea, input, select")?.focus();
    });
    if (!m || this.#aba !== aba) return;
    this.#trocarForma("Editar forma", aba, o, (xml) => comAparencia(m.texto === undefined ? xml : comTexto(xml, m.texto), m.aparencia));
  }

  /** Escrevendo direto na forma. */
  #textoForma: { el: HTMLTextAreaElement; o: FormaNaTela; aba: Aba } | null = null;

  #escreverNaForma(o: FormaNaTela, acrescentar = ""): void {
    const aba = this.#aba;
    if (!aba || !this.#editavel || !this.#podeMexerNasFormas(aba) || o.forma.grupo) return;
    this.#confirmarEdicao();
    this.#graficoSel = o;
    if (o.forma.equacao) return this.ferramenta("equacao");
    const el = document.createElement("textarea");
    el.setAttribute("aria-label", "Texto da forma");
    el.dataset.livre = "";
    el.value = textoDaForma(o.forma) + acrescentar;
    const p = o.forma.paragrafos[0];
    Object.assign(el.style, {
      position: "absolute", zIndex: "5", boxSizing: "border-box", resize: "none", overflow: "auto", margin: "0", border: `2px solid ${v("selecao")}`, outline: "none",
      background: o.forma.fundo ?? v("fundo"), color: p?.cor ?? (o.forma.fundo ? corContraste(o.forma.fundo) : v("barraTexto")), textAlign: p?.alinhamento ?? "left",
      fontWeight: p?.negrito ? "bold" : "normal", fontStyle: p?.italico ? "italic" : "normal", fontFamily: pilhaDeFonte("Calibri"), lineHeight: "1.2",
    });
    el.addEventListener("keydown", (e) => {
      e.stopPropagation();
      const salvar = (e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "s";
      if (e.key !== "Escape" && !salvar) return;
      e.preventDefault();
      this.#fecharTextoDaForma();
      this.#rolagem.focus({ preventScroll: true });
      if (salvar) this.salvar();
    });
    el.addEventListener("blur", () => this.#fecharTextoDaForma());
    this.#textoForma = { el, o, aba };
    this.#area.append(el);
    this.#posicionarTextoDaForma();
    el.focus({ preventScroll: true });
    el.setSelectionRange(el.value.length, el.value.length);
    this.#agendar();
  }

  #posicionarTextoDaForma(): void {
    const t = this.#textoForma;
    if (!t) return;
    const r = this.#retGrafico(t.aba, t.o);
    const z = this.#zoom;
    const margem = 7;
    Object.assign(t.el.style, { left: `${r.x * z}px`, top: `${r.y * z}px`, width: `${Math.max(60, r.w) * z}px`, height: `${Math.max(28, r.h) * z}px`, padding: `${(margem / 2) * z}px ${margem * z - 2}px`, fontSize: `${Math.max((t.o.forma.paragrafos[0]?.tamanho ?? 11) * PX * z, this.#dedo || this.#compacto ? 16 : 0)}px` });
  }

  /** Grava o texto (Esc também grava, como no Excel). Se a aba já é outra, o texto é descartado. */
  #fecharTextoDaForma(): void {
    const t = this.#textoForma;
    if (!t) return;
    this.#textoForma = null;
    const texto = t.el.value;
    t.el.remove();
    if (this.#aba !== t.aba || texto === textoDaForma(t.o.forma)) return;
    this.#trocarForma("Editar forma", t.aba, t.o, (xml) => comTexto(xml, texto));
  }

  /** Teclas com uma forma selecionada: setas movem, Enter/F2 ou uma letra escrevem, Ctrl+D duplica. */
  #teclarForma(e: KeyboardEvent, o: FormaNaTela): boolean {
    const aba = this.#aba;
    if (!aba) return false;
    const ctrl = e.ctrlKey || e.metaKey;
    const reta = ehLinha(o.forma);
    const passo = ctrl ? 1 : 10;
    const anda = { ArrowLeft: [-passo, 0], ArrowRight: [passo, 0], ArrowUp: [0, -passo], ArrowDown: [0, passo] }[this.#rtl && /^Arrow[LR]/.test(e.key) ? (e.key === "ArrowLeft" ? "ArrowRight" : "ArrowLeft") : e.key];
    if (o.forma.noGrupo && (anda || (ctrl && e.key.toLowerCase() === "d"))) {
      e.preventDefault(); // mover e duplicar valem para o grupo inteiro
      return true;
    }
    if (anda && !e.altKey) {
      const p = posicaoAbsoluta(aba, o);
      this.#trocarForma("Mover forma", aba, o, (xml) => comPosicao(xml, aba, { x: p.x + anda[0]!, y: p.y + anda[1]!, w: o.largura, h: o.altura }));
    } else if (ctrl && !e.altKey && !e.shiftKey && e.key.toLowerCase() === "d") this.#duplicarForma(o);
    else if ((e.key === "Enter" || e.key === "F2") && !ctrl) {
      if (reta) void this.formatarForma();
      else this.#escreverNaForma(o);
    } else if (!reta && e.key.length === 1 && !ctrl && !e.altKey) this.#escreverNaForma(o, e.key);
    else return false;
    e.preventDefault();
    return true;
  }

  #duplicarForma(o: FormaNaTela): void {
    const aba = this.#aba;
    const xml = aba?.preservado?.formas?.[o.forma.indice];
    if (!aba || xml === undefined) return;
    const p = posicaoAbsoluta(aba, o);
    this.#acrescentarForma(aba, copiaDaForma(aba, xml, { x: p.x + 14, y: p.y + 14, w: o.largura, h: o.altura }));
  }

  /** As formas marcadas, com a do menu, ainda na leitura atual (o XML pode ter mudado). */
  #marcadasCom(o: Objeto): FormaNaTela[] {
    const aba = this.#aba;
    if (!aba || o.tipo !== "forma") return [];
    const atuais = this.#formasDa(aba);
    const lista = [...this.#marcadas, ...(this.#marcadas.includes(o) ? [] : [o])].filter((x): x is FormaNaTela => x.tipo === "forma" && atuais.includes(x) && !x.forma.noGrupo);
    return lista.length >= 2 ? lista : [];
  }

  /** Agrupar: as marcadas viram um grupo, no lugar da que estava mais à frente. */
  #agrupar(lista: FormaNaTela[]): void {
    const aba = this.#aba;
    const formas = aba?.preservado?.formas;
    if (!aba || !formas || !this.#podeMexerNasFormas(aba)) return;
    if (lista.some((o) => o.forma.equacao)) return void this.#escolher("Agrupar", "Equações não entram em grupos. Tire a equação da seleção e tente de novo.", ["OK"]);
    const indices = [...new Set(lista.map((o) => o.forma.indice))].sort((a, b) => a - b);
    if (indices.length < 2) return;
    const itens = indices.map((i) => {
      const o = lista.find((x) => x.forma.indice === i)!;
      const p = posicaoAbsoluta(aba, o);
      return { xml: formas[i]!, r: { x: p.x, y: p.y, w: o.largura, h: o.altura } };
    });
    const grupo = agruparFormas(aba, itens);
    const topo = indices.at(-1)!;
    const novas = formas.flatMap((x, i) => (i === topo ? [grupo] : indices.includes(i) ? [] : [x]));
    this.#marcadas = [];
    this.#trocarPreservado("Agrupar", aba, { formas: novas });
    if (aba.preservado?.formas === formas) return; // a proteção barrou
    const pos = novas.indexOf(grupo);
    this.#graficoSel = this.#formasDa(aba).find((o) => o.forma.indice === pos && o.forma.grupo) ?? null;
    this.#agendar();
  }

  /** Desagrupar: cada parte do grupo volta a ser uma forma solta, no mesmo lugar e na mesma ordem. */
  #desagrupar(o: FormaNaTela): void {
    const aba = this.#aba;
    const formas = aba?.preservado?.formas;
    const xml = formas?.[o.forma.indice];
    if (!aba || !formas || xml === undefined || !o.forma.grupo || !this.#podeMexerNasFormas(aba)) return;
    const p = posicaoAbsoluta(aba, o);
    const partes = desagruparForma(aba, xml, { x: p.x, y: p.y, w: o.largura, h: o.altura });
    if (!partes.length) return;
    this.#trocarPreservado("Desagrupar", aba, { formas: formas.flatMap((x, i) => (i === o.forma.indice ? partes : [x])) });
    this.#graficoSel = null;
    this.#agendar();
  }

  /** Gira a forma `graus` a mais (positivo = sentido do relógio). */
  #girarForma(o: FormaNaTela, graus: number): void {
    const aba = this.#aba;
    if (!aba || !this.#podeMexerNasFormas(aba) || o.forma.grupo) return;
    this.#trocarForma("Girar forma", aba, o, (xml) => comAparencia(xml, { rotacao: (o.forma.rotacao ?? 0) + graus }));
  }

  /** Põe a forma na frente ou atrás das outras (gráficos e imagens continuam por cima). */
  #ordenarForma(o: FormaNaTela, frente: boolean): void {
    const aba = this.#aba;
    const formas = aba?.preservado?.formas;
    const xml = formas?.[o.forma.indice];
    if (!aba || !formas || xml === undefined || formas.length < 2) return;
    const outras = formas.filter((_, i) => i !== o.forma.indice);
    this.#trocarPreservado("Ordem da forma", aba, { formas: frente ? [...outras, xml] : [xml, ...outras] });
    if (aba.preservado?.formas === formas) return;
    this.#graficoSel = this.#formasDa(aba).at(frente ? -1 : 0) ?? null;
    this.#agendar();
  }

  /** Botão direito numa forma, imagem ou gráfico. */
  #menuDeObjeto(e: MouseEvent, o: Objeto): void {
    this.#agendar();
    this.#rolagem.focus({ preventScroll: true });
    this.#abrirMenu(e.clientX, e.clientY, this.#itensDoObjeto(o));
  }

  #itensDoObjeto(o: Objeto): Array<[string, () => void]> {
    const itens: Array<[string, () => void]> = [];
    const marcadas = this.#marcadasCom(o);
    if (this.#marcadas.length >= 2) itens.push(["Alinhar…", () => this.ferramenta("painelDeSelecao")]);
    if (marcadas.length >= 2) itens.push([`Agrupar (${marcadas.length} formas)`, () => this.#agrupar(marcadas)]);
    if (o.tipo === "forma" && o.forma.grupo) {
      itens.push(["Desagrupar", () => this.#desagrupar(o)], ["Duplicar", () => this.#duplicarForma(o)], ["Trazer para a frente", () => this.#ordenarForma(o, true)], ["Enviar para trás", () => this.#ordenarForma(o, false)]);
    } else if (o.tipo === "forma" && o.forma.noGrupo) {
      if (!ehLinha(o.forma)) itens.push(["Editar texto", () => this.#escreverNaForma(o)]);
      itens.push([ehLinha(o.forma) ? "Formatar linha…" : "Formatar forma…", () => void this.formatarForma()]);
    } else if (o.tipo === "forma") {
      if (!ehLinha(o.forma)) itens.push(["Editar texto", () => this.#escreverNaForma(o)]);
      itens.push([ehLinha(o.forma) ? "Formatar linha…" : "Formatar forma…", () => void this.formatarForma()], ["Duplicar", () => this.#duplicarForma(o)], ["Trazer para a frente", () => this.#ordenarForma(o, true)], ["Enviar para trás", () => this.#ordenarForma(o, false)],
        ["Girar 90° para a direita", () => this.#girarForma(o, 90)], ["Girar 90° para a esquerda", () => this.#girarForma(o, -90)]);
    } else if (o.tipo === "controle") itens.push(["Formatar controle…", () => this.ferramenta("formatarControle")]);
    else if (o.tipo !== "imagem") itens.push(["Editar gráfico…", () => void this.editarGrafico()]);
    if (!(o.tipo === "forma" && o.forma.noGrupo)) itens.push(["Ocultar", () => this.#identificarObjetos([o], { oculto: true })]);
    itens.push(["Excluir", () => this.#apagarGrafico()]);
    return itens;
  }

  // ---- minigráficos

  #abrirCaixaDeMinigrafico(o: OpcoesMinigrafico, dados: string, onde: string | null, aceitar: Parameters<typeof criarDialogoMinigrafico>[3]): Promise<void> {
    return new Promise((responder) => {
      const sair = (): void => {
        el.remove();
        this.#rolagem.focus({ preventScroll: true });
        responder();
      };
      const el = criarDialogoMinigrafico(o, dados, onde, (x) => {
        aceitar(x);
        sair();
      }, sair);
      this.#raiz.append(el);
      const campo = Array.from(el.querySelectorAll<HTMLInputElement>("input")).find((i) => i.type === "text" && !i.value) ?? el.querySelector<HTMLElement>("select");
      campo?.focus();
    });
  }

  /** Inserir → Minigráfico: pergunta os dados e onde colocar (já com um palpite pela seleção). */
  async inserirMinigrafico(tipo: GrupoSparkline["tipo"]): Promise<void> {
    const aba = this.#aba;
    const p = this.#planilha;
    const r = this.#intervaloUtil();
    if (!aba || !p || !r || !this.#editavel) return;
    if (protecaoDa(aba)) return this.#avisarProtegida();
    this.#confirmarEdicao();
    const sugestao = palpite(aba, r);
    const curto = (i: Intervalo | null): string => (i ? textoDaFaixa(aba.nome, i).replace(/^.*!/, "") : "");
    await this.#abrirCaixaDeMinigrafico(opcoesNovas(tipo), curto(sugestao.dados), curto(sugestao.onde), (x) => {
      const fonte = faixaDigitada(p, aba, x.dados, "Dados");
      const destino = faixaDigitada(p, aba, x.onde, "Onde colocar");
      if (destino.aba !== aba) throw new Error("Onde colocar: os minigráficos têm que ficar na aba aberta.");
      const itens = distribuir(fonte.aba, fonte.i, destino.i);
      if (itens.length > 10_000) throw new Error("São minigráficos demais de uma vez (o limite é 10.000).");
      this.#trocarPreservado("Inserir minigráfico", aba, { sparklines: [...(semMinigraficos(aba.preservado?.sparklines, destino.i) ?? []), grupoNovo(x.opcoes, itens)] });
    });
  }

  /** Tipo, cores e pontos do grupo do minigráfico da célula ativa, e os dados dele. */
  async editarMinigrafico(): Promise<void> {
    const aba = this.#aba;
    const p = this.#planilha;
    const s = this.#sel;
    if (!aba || !p || !this.#editavel) return;
    this.#confirmarEdicao();
    const atual = s && this.#sparklinesDa(aba)?.get(chave(s.l, s.c));
    if (!s || !atual) {
      void this.#escolher("Editar minigráfico", "Selecione uma célula que tenha um minigráfico e tente de novo.", ["OK"]);
      return;
    }
    if (protecaoDa(aba)) return this.#avisarProtegida();
    const antes = opcoesDe(atual.g);
    const dados = textoDaFaixa(atual.s.aba ?? aba.nome, atual.s);
    await this.#abrirCaixaDeMinigrafico(antes, dados, null, (x) => {
      const xmls = aba.preservado?.sparklines ?? [];
      const i = grupoDaCelula(xmls, s.l, s.c);
      let xml = xmls[i];
      if (xml === undefined) return;
      const original = xml;
      if (x.dados !== dados) {
        const f = faixaDigitada(p, aba, x.dados, "Dados");
        const [item] = distribuir(f.aba, f.i, { l1: s.l, c1: s.c, l2: s.l, c2: s.c });
        xml = comDados(xml, s.l, s.c, item!.formula);
      }
      xml = comOpcoes(xml, x.opcoes, antes);
      if (xml !== original) this.#trocarPreservado("Editar minigráfico", aba, { sparklines: xmls.map((y, k) => (k === i ? xml! : y)) });
    });
  }

  /** Tira os minigráficos das células selecionadas. */
  limparMinigraficos(): void {
    const aba = this.#aba;
    const r = this.#intervalo;
    const xmls = aba?.preservado?.sparklines;
    if (!aba || !r || !xmls || !this.#editavel) return;
    const novos = semMinigraficos(xmls, r);
    if (novos?.join() !== xmls.join()) this.#trocarPreservado("Limpar minigráficos", aba, { sparklines: novos });
  }

  // ---- formatação condicional

  #trocarRegras(rotulo: string, novas: RegraCondicional[]): void {
    const aba = this.#aba;
    if (!aba || !this.#editavel) return;
    const antes = aba.condicionais ?? [];
    this.#executar({
      rotulo,
      fazer: () => {
        aba.condicionais = novas;
      },
      desfazer: () => {
        aba.condicionais = antes;
      },
    });
  }

  /** Cria uma regra pronta na seleção. Sem `respostas`, pergunta os valores à pessoa. */
  async formatarCondicional(tipo: TipoRapido, respostas?: string[]): Promise<void> {
    const aba = this.#aba;
    const r = this.#intervalo;
    if (!aba || !r || !this.#editavel) return;
    const dadas = respostas ?? [];
    if (!respostas) {
      for (const pergunta of PERGUNTAS[tipo]) {
        const x = await this.#perguntar(pergunta);
        if (x === null || x.trim() === "") return;
        dadas.push(x);
      }
      // a pessoa pode ter trocado de aba enquanto a caixa estava aberta
      if (this.#aba !== aba) return;
    }
    // coluna ou linha inteira: guarda só até onde há dados, para não pesar
    const intervalo = { l1: r.l1, c1: r.c1, l2: r.l2 >= LIM_LINHAS - 1 ? Math.max(r.l1, aba.linhas - 1) : r.l2, c2: r.c2 >= LIM_COLUNAS - 1 ? Math.max(r.c1, aba.colunas - 1) : r.c2 };
    const atuais = aba.condicionais ?? [];
    // a regra nova passa na frente das que já existem
    const regra = regraRapida(tipo, intervalo, dadas, 1, this.#regiao.decimal);
    this.#trocarRegras("Formatação condicional", [regra, ...atuais.map((x) => ({ ...x, prioridade: x.prioridade + 1 }))]);
  }

  /** Baixa as gratuitas que faltam e redesenha quando chegarem. */
  #carregarFontes(nomes: string[]): void {
    if (this.#opcoes.fontesDaWeb === false) return;
    for (const nome of new Set(nomes)) {
      void carregarFonte(nome).then((ok) => {
        if (ok) this.#agendar();
      });
    }
  }

  /** Lê as fontes instaladas no computador de quem está usando (o navegador pede a permissão). */
  async usarFontesDoComputador(): Promise<boolean> {
    const nomes = await fontesDoComputador();
    this.#fontesNegadas = !nomes;
    if (nomes) this.#fontesLocais = nomes;
    this.#atualizarBarra();
    this.#agendar();
    return !!nomes;
  }

  /** Caixa própria para pedir um valor (o `prompt` do navegador trava a página e não segue o tema). null = cancelou. */
  #perguntar(pergunta: string, inicial = "", varias = false, senha = false): Promise<string | null> {
    return new Promise((responder) => {
      const fundo = document.createElement("div");
      Object.assign(fundo.style, { position: "fixed", inset: "0", zIndex: "1000", display: "flex", alignItems: "center", justifyContent: "center", background: "rgba(0,0,0,.35)" });
      const caixa = document.createElement("form");
      caixa.setAttribute("role", "dialog");
      caixa.setAttribute("aria-label", pergunta);
      Object.assign(caixa.style, { display: "flex", flexDirection: "column", gap: "10px", width: "320px", maxWidth: "90%", padding: "16px", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), border: `1px solid ${v("borda")}`, font: "13px system-ui, sans-serif" });
      const rotulo = document.createElement("label");
      rotulo.textContent = tr(pergunta);
      const campo = document.createElement(varias ? "textarea" : "input");
      if (varias) Object.assign((campo as HTMLTextAreaElement).style, { minHeight: "90px", resize: "vertical" });
      // na nota, Ctrl+Enter confirma (Enter quebra a linha)
      if (varias) campo.addEventListener("keydown", (e) => (e as KeyboardEvent).key === "Enter" && ((e as KeyboardEvent).ctrlKey || (e as KeyboardEvent).metaKey) && caixa.requestSubmit());
      campo.dataset.pergunta = "1";
      if (senha) (campo as HTMLInputElement).type = "password";
      campo.value = inicial;
      Object.assign(campo.style, { padding: "6px 8px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit" });
      rotulo.append(campo);
      Object.assign(rotulo.style, { display: "flex", flexDirection: "column", gap: "8px" });
      const botoes = document.createElement("div");
      Object.assign(botoes.style, { display: "flex", justifyContent: "flex-end", gap: "8px" });
      const botao = (texto: string, tipo: "submit" | "button"): HTMLButtonElement => {
        const b = document.createElement("button");
        b.type = tipo;
        b.textContent = texto;
        Object.assign(b.style, { padding: "5px 14px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", cursor: "pointer" });
        return b;
      };
      const cancelar = botao("Cancelar", "button");
      botoes.append(cancelar, botao("OK", "submit"));
      caixa.append(rotulo, botoes);
      fundo.append(caixa);
      const fechar = (valor: string | null): void => {
        fundo.remove();
        this.#rolagem.focus({ preventScroll: true });
        responder(valor);
      };
      caixa.addEventListener("submit", (e) => {
        e.preventDefault();
        fechar(campo.value);
      });
      cancelar.addEventListener("click", () => fechar(null));
      fundo.addEventListener("keydown", (e) => {
        e.stopPropagation();
        if (e.key === "Escape") fechar(null);
      });
      this.#raiz.append(fundo);
      campo.focus();
      campo.select();
    });
  }

  limparCondicionais(escopo: "selecao" | "planilha"): void {
    const aba = this.#aba;
    const r = this.#intervalo;
    if (!aba?.condicionais?.length) return;
    const cruza = (i: Intervalo): boolean => !!r && i.l1 <= r.l2 && i.l2 >= r.l1 && i.c1 <= r.c2 && i.c2 >= r.c1;
    this.#trocarRegras("Limpar regras", escopo === "planilha" ? [] : aba.condicionais.filter((x) => !x.intervalos.some(cruza)));
  }

  get objetoSelecionado(): Flutuante | null {
    return this.#graficoSel?.tipo === "forma" ? null : this.#graficoSel;
  }

  /** A forma ou caixa de texto selecionada. */
  get formaSelecionada(): Forma | null {
    return this.#graficoSel?.tipo === "forma" ? this.#graficoSel.forma : null;
  }

  /** Cria um gráfico com os dados selecionados (ou o bloco de dados em volta da célula ativa) e o seleciona. */
  inserirGrafico(tipo: TipoGrafico): Grafico | null {
    const aba = this.#aba;
    if (!aba || !this.#editavel) return null;
    let r = this.#intervalo;
    if (!r) return null;
    if (r.l1 === r.l2 && r.c1 === r.c2) r = regiaoAtual(aba, { l: r.l1, c: r.c1 });
    const g = graficoDaSelecao(aba, r, tipo);
    if (!g) {
      if (tipo === "acoes") void this.#escolher("Gráfico de ações", "Selecione as datas e 3 ou 4 colunas de números, nesta ordem: (abertura), alta, baixa e fechamento.", ["OK"]);
      return null;
    }
    this.#porGrafico(aba, g);
    return g;
  }

  #porGrafico(aba: Aba, g: Grafico): void {
    const lista = (aba.graficos ??= []);
    this.#executar({
      rotulo: "Inserir gráfico",
      fazer: () => {
        if (!lista.includes(g)) lista.push(g);
      },
      desfazer: () => {
        const k = lista.indexOf(g);
        if (k >= 0) lista.splice(k, 1);
      },
    });
    this.#graficoSel = g;
    this.#agendar();
  }

  get graficoSelecionado(): Grafico | null {
    return this.#graficoSel && this.#graficoSel.tipo !== "imagem" && this.#graficoSel.tipo !== "forma" && this.#graficoSel.tipo !== "controle" ? this.#graficoSel : null;
  }

  // ---- controles de formulário: botão, controle giratório e barra de rolagem

  /** O controle que o ponteiro está apertando. */
  #usando: { c: Controle; aba: Aba; parte: ParteDoControle; relogio: number; p0: number; valor0: number; ponto: { x: number; y: number }; fora: boolean } | null = null;
  /** O último comando foi recusado (planilha protegida, matriz…)? */
  #barrado = false;

  /** A célula ligada ao controle, se ela existe. */
  #ligadaA(c: Controle, dona?: Aba): { aba: Aba; l: number; c: number } | null {
    const p = this.#planilha;
    const x = celulaLigada(c.celula);
    const sua = dona ?? p?.abas.find((a) => a.controles?.includes(c));
    const aba = x?.aba ? p?.abas.find((a) => a.nome.toLowerCase() === x.aba!.toLowerCase()) : sua;
    return x && aba ? { aba, l: x.l, c: x.c } : null;
  }

  #valorDoControle(c: Controle): number {
    const x = this.#ligadaA(c);
    if (!x) return naFaixa(c, c.valor);
    const v = x.aba.celulas.get(chave(x.l, x.c))?.valor;
    return naFaixa(c, typeof v === "number" ? v : 0);
  }

  #porNoControle(c: Controle, valor: number): boolean {
    if (valor === this.#valorDoControle(c)) return true;
    this.#barrado = false;
    const x = this.#ligadaA(c);
    if (!x) {
      const antes = c.valor;
      this.#executar({ rotulo: "Mexer no controle", afetadas: [], fazer: () => void (c.valor = valor), desfazer: () => void (c.valor = antes) });
    } else if (x.aba !== this.#aba && protecaoDa(x.aba) && celulaBloqueada(this.#planilha!, x.aba, x.l, x.c)) {
      this.#avisarProtegida();
      return false;
    } else this.#executar(comandoCelulas("Usar controle", [mudancaValor(this.#planilha!, x.aba, x.l, x.c, valor, this.#regiao)]));
    return !this.#barrado;
  }

  #pontoNoControle(e: PointerEvent, aba: Aba, c: Controle): { x: number; y: number; r: Ret } {
    const rb = this.#rolagem.getBoundingClientRect();
    const r = this.#retGrafico(aba, c);
    const x = (this.#clienteX(e) - rb.left) / this.#zoom;
    return { x: this.#rtl ? 2 * r.x + r.w - x : x, y: (e.clientY - rb.top) / this.#zoom, r };
  }

  #parteSobPonteiro(e: PointerEvent, aba: Aba, c: Controle): ParteDoControle {
    const p = this.#pontoNoControle(e, aba, c);
    return parteDoControle(c, p.r, p.x, p.y, this.#valorDoControle(c));
  }

  /** Um toque: uma mudança só (ou a macro do botão). */
  #clicarNoControle(e: PointerEvent, aba: Aba, c: Controle): void {
    this.#confirmarEdicao();
    const ok = c.especie === "botao" || this.#porNoControle(c, valorAoClicar(c, this.#parteSobPonteiro(e, aba, c), this.#valorDoControle(c)));
    if (ok) this.#rodarMacroDo(c);
  }

  #usarControle(e: PointerEvent, aba: Aba, c: Controle): void {
    e.preventDefault();
    this.#confirmarEdicao();
    this.#gravarBarra();
    this.#rolagem.focus({ preventScroll: true });
    this.#graficoSel = null;
    this.#marcadas = [];
    this.#rolagem.setPointerCapture(e.pointerId);
    const p = this.#pontoNoControle(e, aba, c);
    const valor0 = this.#valorDoControle(c);
    const parte = parteDoControle(c, p.r, p.x, p.y, valor0);
    this.#usando = { c, aba, parte, relogio: 0, p0: deitada(c) ? p.x : p.y, valor0, ponto: p, fora: false };
    if (c.especie !== "botao") {
      this.#historico.abrirGrupo();
      if (parte !== "cursor") {
        this.#andarControle();
        // segurar repete, como no Excel
        if (this.#usando) this.#usando.relogio = window.setTimeout(() => {
          if (this.#usando) this.#usando.relogio = window.setInterval(() => this.#andarControle(), 60);
        }, 400);
      }
    }
    this.#agendar();
  }

  #andarControle(): void {
    const u = this.#usando;
    if (!u || u.fora) return;
    const valor = this.#valorDoControle(u.c);
    // a página para quando o cursor chega ao ponteiro
    if (u.parte.startsWith("pagina") && parteDoControle(u.c, this.#retGrafico(u.aba, u.c), u.ponto.x, u.ponto.y, valor) !== u.parte) return;
    if (!this.#porNoControle(u.c, valorAoClicar(u.c, u.parte, valor))) this.#pararRelogio();
  }

  #pararRelogio(): void {
    if (this.#usando) clearInterval(this.#usando.relogio); // vale também para o setTimeout
  }

  #moverNoControle(e: PointerEvent): void {
    const u = this.#usando!;
    const { r, ...p } = this.#pontoNoControle(e, u.aba, u.c);
    u.ponto = p;
    if (u.parte === "cursor") {
      const g = geometriaDaBarra(u.c, r, u.valor0);
      if (g.curso > 0) this.#porNoControle(u.c, naFaixa(u.c, u.valor0 + (((g.deitada ? p.x : p.y) - u.p0) * (u.c.max - u.c.min)) / g.curso));
      return;
    }
    const fora = p.x < r.x || p.x > r.x + r.w || p.y < r.y || p.y > r.y + r.h;
    if (fora !== u.fora) this.#agendar();
    u.fora = fora;
  }

  #soltarControle(e: PointerEvent, interrompido = false): void {
    const u = this.#usando!;
    this.#pararRelogio();
    this.#usando = null;
    if (this.#rolagem.hasPointerCapture(e.pointerId)) this.#rolagem.releasePointerCapture(e.pointerId);
    const mudou = this.#valorDoControle(u.c) !== u.valor0;
    if (u.c.especie !== "botao") {
      this.#historico.fecharGrupo("Usar controle");
      this.#atualizarFaixa();
    }
    this.#agendar();
    if (!interrompido && (u.c.especie === "botao" ? !u.fora : mudou)) this.#rodarMacroDo(u.c);
  }

  #rodarMacroDo(c: Controle): void {
    if (c.macro) return void this.rodarMacro(c.macro);
    if (c.especie !== "botao") return;
    this.#graficoSel = c;
    this.ferramenta("formatarControle"); // botão ainda sem macro: escolher qual
  }

  /** Põe um botão, controle giratório ou barra de rolagem na aba. */
  inserirControle(c: Controle): void {
    const aba = this.#aba;
    if (!aba || !this.#editavel) return;
    const lista = (aba.controles ??= []);
    this.#executar({
      rotulo: "Inserir controle",
      fazer: () => void (lista.includes(c) || lista.push(c)),
      desfazer: () => {
        const k = lista.indexOf(c);
        if (k >= 0) lista.splice(k, 1);
        if (this.#graficoSel === c) this.#graficoSel = null;
      },
    });
  }

  #trocarControle(c: Controle, novo: Controle): void {
    const antes = { ...c };
    const por = (x: Controle): void => void Object.assign(c, { macro: undefined, celula: undefined }, x);
    this.#executar({ rotulo: "Formatar controle", fazer: () => por(novo), desfazer: () => por(antes) });
    this.#graficoSel = null; // já pode ser usado
    this.#agendar();
  }

  // ---- macros do U2: gravar, escrever e rodar

  #gravador: { nome: string; atalho?: string; relativas: boolean; linhas: string[]; marcas: number[]; aba: string; sel: string; ativa: Posicao; dentro: number; aviso: HTMLElement } | null = null;
  #rodando = false;

  #trocarMacros(rotulo: string, lista: MacroPropria[], renomeada?: [string, string]): void {
    const p = this.#planilha;
    if (!p || !this.#editavel) return;
    const antes = p.macrosProprias;
    const botoes = renomeada ? p.abas.flatMap((a) => a.controles ?? []).filter((c) => c.macro?.toLowerCase() === renomeada[0].toLowerCase()) : [];
    this.#executar({
      rotulo, afetadas: [],
      fazer: () => {
        p.macrosProprias = lista.length ? lista : undefined;
        for (const c of botoes) c.macro = renomeada![1];
      },
      desfazer: () => {
        p.macrosProprias = antes;
        for (const c of botoes) c.macro = renomeada![0];
      },
    });
  }

  /** Começa a gravar: daqui até `pararDeGravar`, o que a pessoa fizer vira comandos. */
  gravarMacro(m: { nome: string; atalho?: string }, relativas = false): void {
    if (!this.#editavel || !this.#aba || this.#gravador || this.#rodando) return;
    this.#sel ??= { l: 0, c: 0 };
    this.#foco ??= this.#sel;
    const aviso = document.createElement("div");
    aviso.setAttribute("role", "status");
    aviso.dataset.u2Gravando = "";
    Object.assign(aviso.style, { position: "absolute", left: "50%", transform: "translateX(-50%)", bottom: "44px", zIndex: "25", display: "flex", gap: "10px", alignItems: "center", padding: "6px 12px", borderRadius: "10px", border: `1px solid ${v("borda")}`, background: v("faixaBg"), color: v("botaoTexto"), boxShadow: "0 6px 18px rgba(0,0,0,.25)", font: "13px system-ui, sans-serif" });
    const ponto = document.createElement("span");
    Object.assign(ponto.style, { width: "10px", height: "10px", borderRadius: "50%", background: "#D13438" });
    const parar = document.createElement("button");
    parar.type = "button";
    parar.textContent = tr("Parar gravação");
    Object.assign(parar.style, { border: `1px solid ${v("borda")}`, borderRadius: "6px", background: "transparent", color: "inherit", font: "inherit", padding: "4px 10px", cursor: "pointer" });
    parar.addEventListener("click", () => this.pararDeGravar());
    aviso.append(ponto, `${tr("Gravando")}: ${m.nome}`, parar);
    this.#raiz.append(aviso);
    this.#gravador = { ...m, relativas, linhas: [], marcas: [], aba: this.#aba.nome, sel: "", ativa: { ...this.#sel }, dentro: 0, aviso };
    this.#rolagem.focus({ preventScroll: true });
  }

  /** Termina a gravação e guarda a macro na pasta. */
  pararDeGravar(): void {
    this.#confirmarEdicao();
    this.#gravarBarra();
    const g = this.#gravador;
    if (!g) return;
    this.#gravador = null;
    g.aviso.remove();
    this.#rolagem.focus({ preventScroll: true });
    if (!g.linhas.length) return void this.#escolher("Gravar macro", "Nada foi feito na planilha, então nenhuma macro foi guardada.", ["OK"]);
    this.#trocarMacros("Gravar macro", [...(this.#planilha?.macrosProprias ?? []), { nome: g.nome, texto: g.linhas.join("\n"), ...(g.atalho ? { atalho: g.atalho } : {}) }]);
  }

  /**
   * Gravando uma macro? Anota as linhas (e, antes, a aba e a seleção, se mudaram), faz `f` e devolve true.
   * Sem gravador, dentro de outro comando já anotado ou sem linhas (null), devolve false e não faz nada.
   */
  #gravar(linhas: string[] | null | (() => string[]), f: () => void): boolean {
    const g = this.#gravador;
    if (!g || g.dentro || !linhas) return false;
    const marca = g.linhas.length;
    const aba = this.#aba;
    if (aba && this.#sel) {
      if (aba.nome !== g.aba) g.linhas.push(`aba ${aba.nome}`);
      const [a, b] = [this.#sel, this.#foco ?? this.#sel];
      const r = this.#intervalo ?? { l1: a.l, c1: a.c, l2: b.l, c2: b.c };
      const cels = (l: number, c: number): string => `${indiceParaColuna(c)}${l + 1}`;
      const uma = r.l1 === r.l2 && r.c1 === r.c2;
      const sel = g.relativas ? `${a.l},${a.c},${b.l},${b.c}` : uma || (a.l === r.l1 && a.c === r.c1 && !this.#temMesclada(aba, r)) ? (r.l1 === 0 && r.l2 >= LIM_LINHAS - 1 ? `${indiceParaColuna(r.c1)}:${indiceParaColuna(r.c2)}` : r.c1 === 0 && r.c2 >= LIM_COLUNAS - 1 ? `${r.l1 + 1}:${r.l2 + 1}` : uma ? cels(a.l, a.c) : `${cels(r.l1, r.c1)}:${cels(r.l2, r.c2)}`) : `${cels(a.l, a.c)}:${cels(b.l, b.c)}`;
      if (sel !== g.sel || aba.nome !== g.aba) {
        if (!g.relativas) g.linhas.push(`selecionar ${sel}`);
        else {
          const [dl, dc, nl, nc] = [r.l1 - g.ativa.l, r.c1 - g.ativa.c, r.l2 - r.l1 + 1, r.c2 - r.c1 + 1];
          if (dl || dc || g.sel || nl > 1 || nc > 1) g.linhas.push(`deslocar ${dl} ${dc}${nl > 1 || nc > 1 ? ` ${nl} ${nc}` : ""}`);
          g.ativa = { l: r.l1, c: r.c1 };
        }
        if (this.#outras.length) g.linhas.push(`# ${tr("não gravado")}: ${tr("as outras faixas da seleção")}`);
      }
      [g.aba, g.sel] = [aba.nome, sel];
    }
    if (Array.isArray(linhas)) g.linhas.push(...linhas);
    g.dentro++;
    try {
      f();
    } finally {
      g.dentro--;
    }
    if (!Array.isArray(linhas)) g.linhas.push(...linhas());
    // copiar não entra no desfazer: a marca fica com o comando seguinte
    if (!(Array.isArray(linhas) && linhas[0] === "copiar")) g.marcas.push(marca);
    return true;
  }

  #temMesclada(aba: Aba, r: Intervalo): boolean {
    return aba.mesclagens.some((m) => m.l1 <= r.l2 && m.l2 >= r.l1 && m.c1 <= r.c2 && m.c2 >= r.c1);
  }

  /** Roda uma macro da pasta. Tudo o que ela fizer se desfaz com um Ctrl+Z só. */
  async rodarMacro(nome: string): Promise<void> {
    const p = this.#planilha;
    if (!p || !this.#editavel || this.#rodando || !this.#aba) return;
    const achar = (n: string): MacroPropria | undefined => p.macrosProprias?.find((m) => m.nome.toLowerCase() === n.toLowerCase());
    const macro = achar(nome);
    if (!macro) return void this.#escolher("Macro", p.macros ? "Esta macro é VBA: ela fica guardada para o Excel, mas não roda aqui." : `${tr("Não achei a macro")} ${nome}.`, ["OK"]);
    if (this.#gravador) return void this.#escolher("Macro", "Pare a gravação antes de rodar uma macro.", ["OK"]);
    this.#confirmarEdicao();
    if (!this.#gravarBarra()) return;
    this.#sel ??= { l: 0, c: 0 };
    this.#foco ??= this.#sel;
    this.#rodando = true;
    let parar = false;
    // por cima de tudo: enquanto a macro roda, clique e tecla não mexem na planilha
    const capa = document.createElement("div");
    capa.tabIndex = -1;
    Object.assign(capa.style, { position: "absolute", inset: "0", zIndex: "900", outline: "none", display: "flex", alignItems: "flex-end", justifyContent: "center", paddingBottom: "44px", boxSizing: "border-box" });
    const aviso = document.createElement("div");
    aviso.setAttribute("role", "status");
    Object.assign(aviso.style, { padding: "6px 12px", borderRadius: "10px", border: `1px solid ${v("borda")}`, background: v("faixaBg"), color: v("botaoTexto"), font: "13px system-ui, sans-serif", visibility: "hidden" });
    aviso.textContent = tr("Rodando a macro… Esc para parar");
    capa.append(aviso);
    capa.addEventListener("keydown", (e) => {
      e.preventDefault();
      e.stopPropagation();
      if (e.key === "Escape") parar = true;
    });
    this.#raiz.append(capa);
    capa.focus({ preventScroll: true });
    const mostrar = setTimeout(() => (aviso.style.visibility = ""), 500);
    this.#historico.abrirGrupo();
    let falha: unknown = null;
    let ultima = performance.now();
    try {
      await rodarMacro(this.#maquina(achar, async () => {
        if (performance.now() - ultima > 40) {
          await new Promise((r) => setTimeout(r));
          ultima = performance.now();
        }
        return parar || this.#planilha !== p; // outro arquivo foi aberto no meio
      }, () => capa.focus({ preventScroll: true })), macro.texto);
    } catch (e) {
      falha = e;
    } finally {
      clearTimeout(mostrar);
      this.#historico.fecharGrupo("Macro");
      this.#rodando = false;
      capa.remove();
      this.#rolagem.focus({ preventScroll: true });
      this.#atualizarFaixa();
      this.#agendar();
    }
    if (falha) void this.#escolher("Macro", textoDoErro(falha), ["OK"]);
  }

  #maquina(macro: Maquina["macro"], respirar: Maquina["respirar"], voltar: () => void): Maquina {
    const a = this.#acoesDeEdicao();
    /** Recusado (planilha protegida, parte de uma matriz…): a macro para aqui. */
    const f = <A extends unknown[]>(g: (...x: A) => void) => (...x: A): void => {
      this.#barrado = false;
      g(...x);
      if (this.#barrado) throw new Error("a planilha não deixou fazer isto (proteção ou matriz)");
    };
    const abaDe = (): Aba => this.#aba!;
    const irPara = (l: number, c: number, l2: number, c2: number): void => {
      if (l < 0 || c < 0 || l2 >= LIM_LINHAS || c2 >= LIM_COLUNAS) throw new Error("saiu da planilha");
      this.#outras = [];
      this.#irPara({ l, c }, false);
      if (l2 !== l || c2 !== c) this.#irPara({ l: l2, c: c2 }, true);
    };
    const escreverEm = (l: number, c: number, t: string): void => {
      const mz = matrizDaCelula(abaDe(), l, c);
      if (mz && mz.filas * mz.cols > 1) throw new Error("a planilha não deixou fazer isto (proteção ou matriz)");
      this.#aplicar("Editar célula", [mudancaTexto(this.#planilha!, abaDe(), l, c, t.replace(/↵/g, "\n"), this.#regiao)]);
    };
    const posicao = (ref: string): { l: number; c: number } => {
      const x = lerReferencia(ref.replace(/\$/g, ""));
      if (x.l >= LIM_LINHAS || x.c >= LIM_COLUNAS) throw new Error("saiu da planilha");
      return x;
    };
    return {
      macro, respirar,
      avaliar: (expressao) => {
        const arquivo = formulaDeTela(expressao.replace(/^\s*=/, "").trim(), this.#regiao);
        if (arquivo === null) throw new Error("a conta está mal escrita");
        const s = this.#sel ?? { l: 0, c: 0 };
        return valorDaFormula(this.#planilha!, this.#abaAtual, s.l, s.c, arquivo, this.#regiao);
      },
      irParaAba: (nome) => {
        const i = this.#planilha!.abas.findIndex((x) => x.nome.toLowerCase() === nome.toLowerCase());
        if (i < 0 || this.#planilha!.abas[i]!.oculta) throw new Error("não achei esta aba");
        if (i !== this.#abaAtual) this.#trocarAba(i);
        if (!this.#sel) irPara(0, 0, 0, 0);
      },
      novaAba: f((nome) => {
        const erro = nome && erroDoNome(this.#planilha!, nome);
        if (erro) throw new Error(erro);
        const n = this.#planilha!.abas.length;
        this.novaAba();
        if (this.#planilha!.abas.length === n) return void (this.#barrado = true);
        if (nome) this.#executar(comandoRenomearAba(this.#planilha!, abaDe(), nome));
        irPara(0, 0, 0, 0);
      }),
      renomearAba: f((nome) => {
        const erro = erroDoNome(this.#planilha!, nome, abaDe());
        if (erro) throw new Error(erro);
        if (!this.#estruturaLivre()) return void (this.#barrado = true);
        if (nome !== abaDe().nome) this.#executar(comandoRenomearAba(this.#planilha!, abaDe(), nome));
      }),
      selecionar: (ref) => {
        const [x = "", y = x] = ref.replace(/\$/g, "").split(":");
        if (/^[A-Z]+$/.test(x)) return irPara(0, posicao(`${x}1`).c, LIM_LINHAS - 1, posicao(`${y}1`).c);
        if (/^\d+$/.test(x)) return irPara(Number(x) - 1, 0, Number(y) - 1, LIM_COLUNAS - 1);
        const [p, q] = [posicao(x), posicao(y)];
        irPara(p.l, p.c, q.l, q.c);
      },
      deslocar: (l, c, nl, nc) => {
        const s = this.#sel!;
        irPara(s.l + l, s.c + c, s.l + l + Math.max(1, nl) - 1, s.c + c + Math.max(1, nc) - 1);
      },
      escrever: f((t, ref) => {
        const x = ref ? posicao(ref) : this.#sel!;
        escreverEm(x.l, x.c, t);
      }),
      porValor: f((valor, ref) => {
        const x = posicao(ref);
        this.#aplicar("Editar célula", [mudancaValor(this.#planilha!, abaDe(), x.l, x.c, valor, this.#regiao)]);
      }),
      formatar: f((x) => this.#formatar(x)),
      casas: f(a.casas), estilo: f(a.estiloPronto), bordas: f(a.bordas), mesclar: f(a.mesclar), estrutura: f(a.estrutura), limpar: f(a.limpar), ordenar: f(a.ordenar), preencher: f(a.preencher), autoSoma: f(a.autoSoma), filtro: f(a.filtro), ocultar: f(a.ocultar),
      agrupar: f((eixo, sim) => (sim ? this.agrupar(eixo) : this.desagrupar(eixo))),
      copiar: () => {
        const t = this.#textoDaSelecao();
        if (t !== null) this.#guardarCopia(t);
      },
      colar: f((modo) => {
        if (!this.#copia) throw new Error("não há nada copiado para colar");
        this.#colarCom(this.#copia.texto, modo);
      }),
      recalcular: () => this.recalcularTudo(),
      mensagem: async (t) => {
        await this.#escolher("Macro", t, ["OK"]);
        voltar();
      },
      perguntar: async (t) => {
        const r = await this.#perguntar(t);
        voltar();
        return r;
      },
    };
  }

  // ---- auditoria de fórmulas (setas de precedentes e dependentes)

  /** Setas: `de` é o que é lido (intervalo), `para` a fórmula que lê. Somem ao editar ou trocar de aba. */
  #setas: Seta[] = [];

  /** Dados → Precedentes / Dependentes / Remover setas. Clicar de novo vai um nível mais longe. */
  rastrear(acao: "precedentes" | "dependentes" | "remover"): void {
    const p = this.#planilha;
    const a = this.#sel;
    if (acao === "remover" || !p || !a) {
      this.#setas = [];
      this.#agendar();
      return;
    }
    const ai = this.#abaAtual;
    const arvore = (f: string) => analisar(f);
    const ja = new Set(this.#setas.map((s) => `${s.de.ai},${s.de.l1},${s.de.c1},${s.de.l2},${s.de.c2}>${s.para.ai},${s.para.l},${s.para.c}`));
    const novas: Seta[] = [];
    const por = (s: Seta): void => {
      const k = `${s.de.ai},${s.de.l1},${s.de.c1},${s.de.l2},${s.de.c2}>${s.para.ai},${s.para.l},${s.para.c}`;
      if (!ja.has(k)) {
        ja.add(k);
        novas.push(s);
      }
    };
    if (acao === "precedentes") {
      // o próximo nível parte das pontas atuais (os intervalos lidos), ou da célula ativa
      const pontas = this.#setas.length ? this.#setas.map((s) => s.de) : [{ ai, l1: a.l, c1: a.c, l2: a.l, c2: a.c }];
      for (const ponta of pontas) {
        for (let l = ponta.l1; l <= Math.min(ponta.l2, ponta.l1 + 200); l++) {
          for (let c = ponta.c1; c <= Math.min(ponta.c2, ponta.c1 + 50); c++) {
            const cel = p.abas[ponta.ai]?.celulas.get(chave(l, c));
            for (const de of precedentesDe(p, ponta.ai, cel, arvore)) por({ de, para: { ai: ponta.ai, l, c } });
          }
        }
      }
    } else {
      const pontas = this.#setas.length ? this.#setas.map((s) => s.para) : [{ ai, l: a.l, c: a.c }];
      for (const ponta of pontas) for (const d of dependentesDe(p, ponta.ai, ponta.l, ponta.c, arvore)) por({ de: { ai: ponta.ai, l1: ponta.l, c1: ponta.c, l2: ponta.l, c2: ponta.c }, para: d });
    }
    if (!novas.length && !this.#setas.length) {
      void this.#escolher(acao === "precedentes" ? "Precedentes" : "Dependentes", acao === "precedentes" ? "A célula ativa não tem fórmula que leia outras células." : "Nenhuma fórmula lê a célula ativa.", ["OK"]);
      return;
    }
    this.#setas.push(...novas);
    this.#agendar();
  }

  /** Quebras de página manuais: tracejado azul, como na visualização de quebras do Excel. */
  #desenharQuebras(ctx: CanvasRenderingContext2D, aba: Aba, fx: (c: number) => number, fy: (l: number) => number): void {
    if (this.#verPaginas) {
      this.#desenharPaginas(ctx, aba, fx, fy);
      return;
    }
    const p = aba.preservado;
    if (!p?.quebrasLinhas?.length && !p?.quebrasColunas?.length) return;
    const { x, y } = this.#geo;
    ctx.save();
    ctx.beginPath();
    ctx.rect(this.#lc, this.#ac, this.#cw, this.#ch);
    ctx.clip();
    ctx.strokeStyle = "#1F4E9E";
    ctx.lineWidth = 1.5;
    ctx.setLineDash([6, 4]);
    ctx.beginPath();
    for (const l of p.quebrasLinhas ?? []) {
      if (l >= y.length) continue;
      const py = Math.round(fy(l)) + 0.5;
      ctx.moveTo(this.#lc, py);
      ctx.lineTo(this.#lc + this.#cw, py);
    }
    for (const c of p.quebrasColunas ?? []) {
      if (c >= x.length) continue;
      const px = Math.round(fx(c)) + 0.5;
      ctx.moveTo(px, this.#ac);
      ctx.lineTo(px, this.#ac + this.#ch);
    }
    ctx.stroke();
    ctx.restore();
  }

  /** Exibir → Quebras de página: linha cheia nas quebras manuais, tracejada nas automáticas, número de cada página e o resto apagado. */
  #desenharPaginas(ctx: CanvasRenderingContext2D, aba: Aba, fx: (c: number) => number, fy: (l: number) => number): void {
    const pg = paginasDaAba(aba, aba.impressao);
    if (!pg) return;
    const { x, y } = this.#geo;
    const [ultimaC, ultimaL] = [x.length - 1, y.length - 1];
    const px = (c: number): number => fx(Math.min(c, ultimaC));
    const py = (l: number): number => fy(Math.min(l, ultimaL));
    const manuaisL = new Set(aba.preservado?.quebrasLinhas ?? []);
    const manuaisC = new Set(aba.preservado?.quebrasColunas ?? []);
    const linhas = [pg.area.l1, ...pg.linhas, pg.area.l2 + 1];
    const colunas = [pg.area.c1, ...pg.colunas, pg.area.c2 + 1];
    const [x0, x1, y0, y1] = [px(colunas[0]!), px(colunas.at(-1)!), py(linhas[0]!), py(linhas.at(-1)!)];
    ctx.save();
    ctx.beginPath();
    ctx.rect(this.#lc, this.#ac, this.#cw, this.#ch);
    ctx.clip();
    const [dir, pe] = [this.#lc + this.#cw, this.#ac + this.#ch];
    ctx.fillStyle = "rgba(128,128,128,.28)";
    ctx.fillRect(this.#lc, this.#ac, Math.max(0, x0 - this.#lc), this.#ch);
    ctx.fillRect(x1, this.#ac, Math.max(0, dir - x1), this.#ch);
    ctx.fillRect(x0, this.#ac, x1 - x0, Math.max(0, y0 - this.#ac));
    ctx.fillRect(x0, y1, x1 - x0, Math.max(0, pe - y1));
    ctx.strokeStyle = "#1F4E9E";
    const risco = (a: number, b: number, c: number, d: number, cheio: boolean): void => {
      ctx.setLineDash(cheio ? [] : [6, 4]);
      ctx.lineWidth = cheio ? 2.5 : 1.5;
      this.#linha(ctx, a, b, c, d);
    };
    linhas.forEach((l, i) => risco(x0, py(l), x1, py(l), i === 0 || i === linhas.length - 1 || manuaisL.has(l)));
    colunas.forEach((c, i) => risco(px(c), y0, px(c), y1, i === 0 || i === colunas.length - 1 || manuaisC.has(c)));
    // número da página, na ordem do Excel: desce e depois vai para o lado
    ctx.fillStyle = "rgba(31,78,158,.35)";
    ctx.textAlign = "center";
    ctx.textBaseline = "middle";
    for (let c = 0; c < colunas.length - 1; c++) {
      const [a, b] = [Math.max(px(colunas[c]!), this.#lc), Math.min(px(colunas[c + 1]!), dir)];
      if (b - a < 30) continue;
      for (let l = 0; l < linhas.length - 1; l++) {
        const [t, u] = [py(linhas[l]!), py(linhas[l + 1]!)];
        if (u < this.#ac) continue;
        if (t > pe) break;
        const [topo, fim] = [Math.max(t, this.#ac), Math.min(u, pe)];
        if (fim - topo < 20) continue;
        ctx.font = `600 ${Math.min(28, (b - a) / 6, (fim - topo) / 2)}px system-ui, sans-serif`;
        ctx.fillText(`${tr("Página")} ${c * (linhas.length - 1) + l + 1}`, (a + b) / 2, (topo + fim) / 2);
      }
    }
    ctx.restore();
  }

  #desenharSetas(ctx: CanvasRenderingContext2D, fx: (c: number) => number, fy: (l: number) => number): void {
    if (!this.#setas.length) return;
    const ai = this.#abaAtual;
    const { x, y } = this.#geo;
    const nc = x.length - 1;
    const nl = y.length - 1;
    const centro = (l: number, c: number): [number, number] => {
      const cc = Math.min(c, nc - 1);
      const ll = Math.min(l, nl - 1);
      return [fx(cc) + (x[cc + 1]! - x[cc]!) / 2, fy(ll) + (y[ll + 1]! - y[ll]!) / 2];
    };
    const cor = "#2B5797";
    ctx.save();
    ctx.beginPath();
    ctx.rect(this.#lc, this.#ac, this.#cw, this.#ch);
    ctx.clip();
    ctx.strokeStyle = cor;
    ctx.fillStyle = cor;
    ctx.lineWidth = 1.5;
    for (const s of this.#setas) {
      const deAqui = s.de.ai === ai;
      const paraAqui = s.para.ai === ai;
      if (!deAqui && !paraAqui) continue;
      const [x2, y2] = paraAqui ? centro(s.para.l, s.para.c) : centro(s.de.l1, s.de.c1);
      // ponta em outra aba: um quadradinho acima e à esquerda (como o ícone de planilha do Excel), com traço
      const fora: [number, number] = [x2 - 40, y2 - 28];
      let ax: number, ay: number, bx: number, by: number;
      if (deAqui && paraAqui) {
        if (s.de.l1 !== s.de.l2 || s.de.c1 !== s.de.c2) {
          const c2 = Math.min(s.de.c2, nc - 1);
          const l2 = Math.min(s.de.l2, nl - 1);
          ctx.strokeRect(fx(s.de.c1) + 1, fy(s.de.l1) + 1, x[c2 + 1]! - x[s.de.c1]! - 2, y[l2 + 1]! - y[s.de.l1]! - 2);
        }
        [ax, ay] = centro(s.de.l1, s.de.c1);
        [bx, by] = [x2, y2];
      } else {
        ctx.strokeRect(fora[0] - 6, fora[1] - 5, 12, 10);
        ctx.setLineDash([4, 3]);
        [ax, ay, bx, by] = paraAqui ? [fora[0], fora[1], x2, y2] : [x2, y2, fora[0], fora[1]];
      }
      ctx.beginPath();
      ctx.moveTo(ax, ay);
      ctx.lineTo(bx, by);
      ctx.stroke();
      ctx.setLineDash([]);
      ctx.beginPath();
      ctx.arc(ax, ay, 2.5, 0, Math.PI * 2);
      ctx.fill();
      const ang = Math.atan2(by - ay, bx - ax);
      ctx.beginPath();
      ctx.moveTo(bx, by);
      ctx.lineTo(bx - 8 * Math.cos(ang - 0.4), by - 8 * Math.sin(ang - 0.4));
      ctx.lineTo(bx - 8 * Math.cos(ang + 0.4), by - 8 * Math.sin(ang + 0.4));
      ctx.closePath();
      ctx.fill();
    }
    ctx.restore();
  }

  /** O campo em que se monta uma fórmula agora: o da célula ou o da barra de fórmula. */
  #campoDaFormula(): HTMLInputElement | null {
    if (!this.#editavel) return null;
    if (this.#editando && this.#editor.style.display !== "none") return this.#editor;
    return document.activeElement === this.#conteudo && this.#conteudo.value.startsWith("=") ? this.#conteudo : null;
  }

  /** Clique numa célula com o cursor da fórmula num ponto de referência: põe a referência (ver apontar.ts). */
  #apontar(e: PointerEvent): boolean {
    const campo = this.#campoDaFormula();
    const alvo = campo ? this.#alvo(e) : null;
    if (!campo || !alvo || alvo.zona !== "celula") return false;
    const pos = campo.selectionStart ?? campo.value.length;
    const antes = this.#apontando;
    let trecho: { inicio: number; fim: number };
    if (antes && antes.campo === campo && pos === antes.fim) trecho = antes;
    else if (cabeReferencia(campo.value, pos)) trecho = { inicio: pos, fim: campo.selectionEnd ?? pos };
    else return false;
    e.preventDefault(); // o campo continua com o foco: a célula não é confirmada
    this.#apontando = { campo, inicio: trecho.inicio, fim: trecho.fim, ancora: { l: alvo.l, c: alvo.c }, arrastando: true };
    this.#rolagem.setPointerCapture(e.pointerId);
    this.#porReferencia(this.#apontando, alvo.l, alvo.c);
    return true;
  }

  #porReferencia(ap: Apontando, l: number, c: number): void {
    const ref = textoDaReferencia(ap.ancora.l, ap.ancora.c, l, c);
    const v = ap.campo.value;
    ap.campo.value = v.slice(0, ap.inicio) + ref + v.slice(ap.fim);
    ap.fim = ap.inicio + ref.length;
    ap.campo.focus({ preventScroll: true });
    ap.campo.setSelectionRange(ap.fim, ap.fim);
    if (ap.campo === this.#conteudo) this.#barraMexida = true;
    this.#agendar();
  }

  /** As referências da fórmula em edição, cada uma com a sua cor (como no Excel). */
  #desenharReferencias(ctx: CanvasRenderingContext2D, aba: Aba, fx: (c: number) => number, fy: (l: number) => number): void {
    const campo = this.#campoDaFormula();
    if (!campo) return;
    const { x, y } = this.#geo;
    const nc = x.length - 1;
    const nl = y.length - 1;
    ctx.save();
    ctx.beginPath();
    ctx.rect(this.#lc, this.#ac, this.#cw, this.#ch);
    ctx.clip();
    for (const r of referenciasDaFormula(campo.value)) {
      if (r.aba !== null && r.aba.toLowerCase() !== aba.nome.toLowerCase()) continue;
      const c2 = Math.min(r.c2, nc - 1);
      const l2 = Math.min(r.l2, nl - 1);
      if (r.c1 > c2 || r.l1 > l2) continue;
      const rx = fx(r.c1);
      const ry = fy(r.l1);
      const rw = x[c2 + 1]! - x[r.c1]!;
      const rh = y[l2 + 1]! - y[r.l1]!;
      ctx.globalAlpha = 0.12;
      ctx.fillStyle = r.cor;
      ctx.fillRect(rx, ry, rw, rh);
      ctx.globalAlpha = 1;
      ctx.strokeStyle = r.cor;
      ctx.lineWidth = 2;
      ctx.strokeRect(rx + 1, ry + 1, rw - 2, rh - 2);
    }
    ctx.restore();
  }

  #desenharSelecao(ctx: CanvasRenderingContext2D, aba: Aba, fx: (c: number) => number, fy: (l: number) => number): void {
    const r = this.#intervalo;
    if (!r || !this.#sel) return;
    const { x, y } = this.#geo;
    const nc = x.length - 1;
    const nl = y.length - 1;
    const c2 = Math.min(r.c2, nc - 1);
    const l2 = Math.min(r.l2, nl - 1);
    const ativo = this.#sel;
    const m = aba.mesclagens.find((mm) => mm.l1 === ativo.l && mm.c1 === ativo.c);
    const ac = Math.min(m ? m.c2 : ativo.c, nc - 1);
    const al = Math.min(m ? m.l2 : ativo.l, nl - 1);
    const rx = fx(r.c1);
    const ry = fy(r.l1);
    const rw = x[c2 + 1]! - x[r.c1]!;
    const rh = y[l2 + 1]! - y[r.l1]!;
    const multipla = r.c2 > ativo.c || r.l2 > ativo.l || r.c1 < ativo.c || r.l1 < ativo.l ? !(m && r.l1 === m.l1 && r.c1 === m.c1 && r.l2 === m.l2 && r.c2 === m.c2) : false;
    ctx.save();
    ctx.beginPath();
    ctx.rect(this.#lc, this.#ac, this.#cw, this.#ch);
    ctx.clip();
    // faixas do Ctrl + clique: só o sombreado (como no Excel)
    for (const o of this.#outras) {
      const oc2 = Math.min(o.c2, nc - 1);
      const ol2 = Math.min(o.l2, nl - 1);
      if (o.c1 > oc2 || o.l1 > ol2) continue;
      ctx.globalAlpha = 0.18;
      ctx.fillStyle = this.#t.selecao;
      ctx.fillRect(fx(o.c1), fy(o.l1), x[oc2 + 1]! - x[o.c1]!, y[ol2 + 1]! - y[o.l1]!);
      ctx.globalAlpha = 1;
    }
    if (multipla) {
      ctx.globalAlpha = 0.14;
      ctx.fillStyle = this.#t.selecao;
      ctx.beginPath();
      ctx.rect(rx, ry, rw, rh);
      ctx.rect(fx(ativo.c), fy(ativo.l), x[ac + 1]! - x[ativo.c]!, y[al + 1]! - y[ativo.l]!);
      ctx.fill("evenodd");
      ctx.globalAlpha = 1;
      ctx.strokeStyle = this.#t.selecao;
      ctx.lineWidth = 1;
      ctx.strokeRect(rx + 0.5, ry + 0.5, rw, rh);
    }
    ctx.strokeStyle = this.#t.selecao;
    ctx.lineWidth = 2;
    ctx.strokeRect(fx(ativo.c) + 0.5, fy(ativo.l) + 0.5, x[ac + 1]! - x[ativo.c]!, y[al + 1]! - y[ativo.l]!);
    const destino = this.#alca?.destino?.area;
    if (destino) {
      ctx.setLineDash([4, 3]);
      ctx.lineWidth = 1.5;
      const ate = (v: number, max: number): number => Math.min(v, max - 1);
      ctx.strokeRect(fx(destino.c1) + 0.5, fy(destino.l1) + 0.5, x[ate(destino.c2, nc) + 1]! - x[destino.c1]!, y[ate(destino.l2, nl) + 1]! - y[destino.l1]!);
      ctx.setLineDash([]);
    }
    const alca = this.#posicaoDaAlca();
    const z = this.#zoom;
    for (const [, ax, ay] of this.#alcasDaSelecao()) {
      ctx.beginPath();
      ctx.arc(ax, ay, 7 / z, 0, Math.PI * 2);
      ctx.fillStyle = this.#t.selecao;
      ctx.fill();
      ctx.lineWidth = 2 / z;
      ctx.strokeStyle = this.#t.fundo;
      ctx.stroke();
    }
    if (alca && this.#dedo && this.#modoPreencher) {
      ctx.fillStyle = this.#t.fundo;
      ctx.fillRect(alca.x - 10 / z, alca.y - 10 / z, 20 / z, 20 / z);
      ctx.fillStyle = this.#t.selecao;
      ctx.fillRect(alca.x - 8 / z, alca.y - 8 / z, 16 / z, 16 / z);
    } else if (alca && !this.#graficoSel && !this.#dedo) {
      ctx.fillStyle = this.#t.fundo;
      ctx.fillRect(alca.x - 4, alca.y - 4, 8, 8);
      ctx.fillStyle = this.#t.selecao;
      ctx.fillRect(alca.x - 3, alca.y - 3, 6, 6);
    }
    ctx.restore();
  }

  /** O que flutua sobre a grade segue a célula no painel em uso. */
  #posicionarFlutuantes(): void {
    if (!this.#sel) return;
    this.#posicionarEditor();
    this.#posicionarTextoDaForma();
    this.#posicionarAcoes();
  }
}

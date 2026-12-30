/** Modelo em memória de uma planilha. Só o que o visualizador precisa por enquanto. */

export interface Borda {
  estilo: string; // thin, medium, thick, dashed, dotted, double, hair...
  cor: string;
}

export interface Estilo {
  negrito: boolean;
  italico: boolean;
  sublinhado: boolean;
  /** Só com `sublinhado`: dois traços. */
  sublinhadoDuplo?: true | undefined;
  /** Letra menor, levantada ou rebaixada. */
  posicao?: "sobrescrito" | "subscrito" | undefined;
  tachado: boolean;
  fonte: string;
  tamanho: number; // pontos
  cor: string; // #rrggbb
  /** O arquivo não definiu cor para a fonte ("automática"): o tema escolhe. */
  corAutomatica: boolean;
  fundo: string | null;
  alinhamentoH: "general" | "left" | "center" | "right" | "justify" | "fill";
  alinhamentoV: "top" | "center" | "bottom";
  quebra: boolean;
  /** Recuo do texto (níveis do Excel, de 1 a 15), à esquerda ou à direita. */
  recuo?: number | undefined;
  /** Caixa de seleção (Excel 365): VERDADEIRO e FALSO aparecem como um quadradinho que se marca com um clique. */
  caixa?: true | undefined;
  /** Orientação do texto em graus: de -90 a 90 (positivo sobe); 255 = letras empilhadas. */
  rotacao?: number | undefined;
  formato: string; // código de formato numérico
  /** Só `false`: célula liberada para edição quando a aba está protegida (o padrão é bloqueada). O U2 não impõe a proteção. */
  bloqueada?: false | undefined;
  /** A fórmula não aparece no Excel quando a aba está protegida. */
  formulaOculta?: true | undefined;
  bordas: { esq?: Borda | undefined; dir?: Borda | undefined; cima?: Borda | undefined; baixo?: Borda | undefined };
  /** Estilo de célula com nome ("Bom", "Título 1", ou um criado no Excel), gravado em `cellStyles`. Sem ele: "Normal". */
  nomeEstilo?: string | undefined;
  /** `builtinId` do Excel quando o estilo é um dos prontos (o Excel mostra o nome no idioma dele). */
  idEstilo?: number | undefined;
}

export type Valor = string | number | boolean | null;

export interface Celula {
  valor: Valor;
  /** Texto já formatado pelo código de formato. */
  texto: string;
  estilo: number; // índice em Planilha.estilos
  erro?: boolean;
  /** Fórmula como está no arquivo, sem o "=" (guardada para não se perder ao salvar). */
  formula?: string;
  /** Só na célula de origem de um resultado que se espalha (`=CLASSIFICAR(...)`): quantas linhas e colunas ele ocupa. */
  derrame?: { filas: number; cols: number };
  /** Imagem dentro da célula (Excel 365: Colocar na célula). O valor fica como o Excel grava (#VALUE!). */
  imagem?: import("./imagemNaCelula").ImagemNaCelula;
  /**
   * Fórmula dinâmica (digitada no U2 ou marcada pelo Excel 365): se der uma matriz, ela se espalha.
   * Sem isto, é a fórmula comum de um arquivo antigo, que dá um valor só.
   */
  dinamica?: true;
  /**
   * Fórmula matricial clássica (Ctrl+Shift+Enter), só na célula de origem: o tamanho fixo que ela ocupa.
   * Diferente do derrame, não cresce nem dá #SPILL!: o que sobra fica #N/D e o que não cabe é cortado.
   */
  matriz?: { filas: number; cols: number };
  /** Só nas células preenchidas por um derrame: a origem. Não é dado do usuário; some e volta a cada cálculo. */
  deOrigem?: { l: number; c: number };
  /** Texto com partes em formatos diferentes, como veio do arquivo. Vale enquanto o texto for o mesmo; a tela mostra sem as diferenças. */
  rico?: TextoRico | undefined;
}

export interface TextoRico {
  texto: string;
  /** Miolo do `<si>` do arquivo. */
  xml: string;
}

/** Planilhas que têm resultados derramados: nelas todo recálculo é completo (a ordem e as células vizinhas importam). */
export const PLANILHAS_COM_DERRAME = new WeakSet<object>();

/** Depois de ler um arquivo: marca as células cobertas por fórmulas de matriz (`t="array" ref=...`) como derramadas. */
export function marcarDerrames(p: { abas: Aba[] }): void {
  for (const aba of p.abas) {
    for (const [k, cel] of aba.celulas) {
      const d = cel.derrame;
      if (!d) continue;
      const i = k.indexOf(",");
      const l0 = +k.slice(0, i);
      const c0 = +k.slice(i + 1);
      PLANILHAS_COM_DERRAME.add(p);
      for (let l = l0; l < l0 + d.filas; l++) {
        for (let c = c0; c < c0 + d.cols; c++) {
          if (l === l0 && c === c0) continue;
          const x = aba.celulas.get(`${l},${c}`);
          if (x && x.formula === undefined) x.deOrigem = { l: l0, c: c0 };
        }
      }
    }
  }
}

export interface Intervalo {
  l1: number;
  c1: number;
  l2: number;
  c2: number;
}

export interface Mesclagem {
  l1: number;
  c1: number;
  l2: number;
  c2: number;
}

/** Marca nossa (ignorada pelo Excel) para reler como cascata o gráfico que o .xlsx guarda como colunas. */
export const URI_CASCATA = "{9B3D7C51-2E4A-4C2B-8F0D-55A2C0CA5CDE}";

/** `combinacao`: colunas e linhas juntas (cada série diz o seu em `tipoSerie`); `cascata`: entradas e saídas acumuladas. */
export type TipoGrafico = "coluna" | "barra" | "linha" | "area" | "pizza" | "dispersao" | "radar" | "bolhas" | "combinacao" | "cascata" | "rosca" | "acoes" | "histograma" | "pareto" | "caixa" | "treemap" | "explosao" | "funil" | "mapa";

export type TipoTendencia = "linear" | "exponencial" | "logaritmica" | "polinomial" | "potencia" | "media";
export interface LinhaDeTendencia {
  tipo: TipoTendencia;
  /** Só na polinomial: de 2 a 6 (padrão 2). */
  grau?: number | undefined;
  /** Só na média móvel: quantos pontos entram em cada média (padrão 2). */
  periodos?: number | undefined;
  /** Mostrar a equação e o R² no gráfico. */
  equacao?: true | undefined;
  r2?: true | undefined;
}

export interface SerieGrafico {
  /** Nome fixo (quando não vem de uma célula). */
  nome?: string | undefined;
  /** Referência da célula com o nome, ex.: 'Vendas'!$B$1 */
  nomeRef?: string | undefined;
  /** Referência dos rótulos (categorias), ex.: 'Vendas'!$A$2:$A$5 */
  categorias?: string | undefined;
  /** Referência dos valores (no de dispersão, o eixo Y). */
  valores: string;
  /** Só na dispersão e nas bolhas: referência do eixo X. */
  x?: string | undefined;
  /** Só nas bolhas: referência do tamanho de cada bolha. */
  tamanhos?: string | undefined;
  /** Só na combinação: esta série sai como coluna ou como linha. */
  tipoSerie?: "coluna" | "linha" | undefined;
  /** Medida pelo eixo da direita (o secundário). */
  eixo2?: true | undefined;
  tendencia?: LinhaDeTendencia | undefined;
  cor?: string | undefined;
  /** Valores guardados no arquivo, usados se a referência não puder ser lida. */
  cacheValores?: Array<number | null> | undefined;
  cacheCategorias?: string[] | undefined;
}

export interface Grafico {
  tipo: TipoGrafico;
  titulo: string | null;
  series: SerieGrafico[];
  /** "r" direita, "b" embaixo, "t" em cima, "l" esquerda; null sem legenda. */
  legenda: "r" | "b" | "t" | "l" | null;
  empilhado: boolean;
  /** Limites do eixo de valores escolhidos à mão (sem eles, automáticos). */
  eixoMin?: number | undefined;
  eixoMax?: number | undefined;
  /** Títulos dos eixos: categorias (na dispersão e nas bolhas, o X), valores e o segundo eixo de valores. */
  tituloCategorias?: string | undefined;
  tituloValores?: string | undefined;
  tituloValores2?: string | undefined;
  /** Rótulos de dados: o valor escrito em cada ponto (na pizza e na rosca, a porcentagem). */
  rotulos?: true | undefined;
  /** Tabela com os números embaixo do gráfico. */
  tabela?: true | undefined;
  /** Gráfico dinâmico: as séries são refeitas quando a tabela dinâmica da aba muda. */
  dinamico?: true | undefined;
  /** Canto superior esquerdo: célula + deslocamento em px dentro dela. */
  l: number;
  c: number;
  dx: number;
  dy: number;
  /** Tamanho em px. */
  largura: number;
  altura: number;
  /** XML original do arquivo: se o gráfico não foi alterado na estrutura, é gravado como veio (preserva o estilo do Excel). */
  xmlOriginal?: string | undefined;
  /** Partes que acompanham `xmlOriginal` sem serem citadas nele (cores e estilo do gráfico). */
  anexos?: string[] | undefined;
  /** Veio no formato novo do Excel ("chartEx"): o que o desenho exige para ele aparecer. Só vale junto com `xmlOriginal`. */
  moderno?: { prefixo: string; uri: string } | undefined;
  /** Nome no painel de seleção. */
  nome?: string | undefined;
  /** Texto alternativo (lido por leitores de tela). */
  alt?: string | undefined;
  /** Escondido pelo painel de seleção: continua no arquivo. */
  oculto?: boolean | undefined;
}

export interface Aba {
  nome: string;
  /** A coluna A fica do lado direito (árabe, hebraico, persa…). */
  direitaParaEsquerda?: boolean | undefined;
  /** Como a aba fica em cada modo de exibição personalizado (`Planilha.vistas`). Lista trocada por inteiro. */
  vistas?: VistaDaAba[] | undefined;
  /** Plano de fundo: a imagem se repete atrás das células; não é impressa (como no Excel). */
  fundoImagem?: { mime: string; dados: Uint8Array } | undefined;
  /** Aba oculta: não aparece na barra de abas, mas os dados continuam (e são gravados). */
  oculta?: "hidden" | "veryHidden" | undefined;
  /** O arquivo tinha mais células que o limite da leitura: só uma parte foi carregada. */
  cortada?: boolean | undefined;
  linhas: number; // quantidade usada
  colunas: number;
  celulas: Map<string, Celula>; // chave "l,c" (0-based)
  largurasColunas: Map<number, number>; // px
  alturasLinhas: Map<number, number>; // px
  larguraPadrao: number;
  alturaPadrao: number;
  mesclagens: Mesclagem[];
  congelarLinhas: number;
  congelarColunas: number;
  /** Janela dividida em painéis que rolam separados (não vale junto com os congelados). */
  dividir?: Divisao | undefined;
  /** Listas trocadas por inteiro, nunca mexidas no lugar. */
  tabelasDeDados?: TabelaDeDados[] | undefined;
  cenarios?: Cenario[] | undefined;
  ocultaLinhas: Set<number>;
  ocultaColunas: Set<number>;
  /** Nível de agrupamento de cada linha e coluna (1 a 7); o que não está no mapa está fora de grupos. */
  nivelLinhas?: Map<number, number> | undefined;
  nivelColunas?: Map<number, number> | undefined;
  mostrarGrade: boolean;
  graficos?: Grafico[] | undefined;
  imagens?: Imagem[] | undefined;
  /** Botões, controles giratórios e barras de rolagem. */
  controles?: Controle[] | undefined;
  condicionais?: RegraCondicional[] | undefined;
  filtro?: Filtro | undefined;
  validacoes?: Validacao[] | undefined;
  tabelas?: Tabela[] | undefined;
  /** Notas (comentários) por célula, chave "l,c". */
  comentarios?: Map<string, Comentario> | undefined;
  /** Hiperlinks por célula, chave "l,c". */
  links?: Map<string, Link> | undefined;
  /** Configuração de página (orientação, ajuste, área de impressão, linhas repetidas). */
  impressao?: ConfigImpressao | undefined;
  /** Nomes definidos só desta aba (escopo local). */
  nomes?: NomeDefinido[] | undefined;
  /** Aba criada como tabela dinâmica: a definição, para Atualizar (no arquivo ela vai como células comuns). */
  dinamica?: import("./dinamica").DefinicaoDinamica | undefined;
  /** codeName da aba (o VBA das macros acha a aba por ele). */
  codigoVba?: string | undefined;
  /** O que o U2 não edita nem mostra, mas devolve ao salvar (ver `preservar.ts`). Nunca é alterado no lugar. */
  preservado?: Preservado | undefined;
}

/** Formato padrão de uma faixa de colunas (0-based, inclusiva). */
export interface FaixaDeEstilo {
  de: number;
  ate: number;
  estilo: number;
}

/** Partes do arquivo guardadas para não se perderem ao salvar. Os textos são XML do próprio arquivo. */
/** Tabela de dados: os resultados (`ref`) são refeitos trocando as células de entrada. Endereços desta aba. */
export interface TabelaDeDados {
  ref: string;
  /** Recebe os valores da linha de cima. */
  linha?: string | undefined;
  /** Recebe os valores da coluna da esquerda. */
  coluna?: string | undefined;
}

export interface Cenario {
  nome: string;
  comentario?: string | undefined;
  /** `valor` como fica no arquivo: ponto decimal. */
  celulas: Array<{ ref: string; valor: string }>;
}

/** Medidas em px sem zoom. */
export interface Divisao {
  /** Largura do painel da esquerda e altura do de cima (0 = sem divisão naquele sentido). */
  x: number;
  y: number;
  /** Rolagem do painel da esquerda e do de cima. */
  sx: number;
  sy: number;
  /** Rolagem do painel da direita e do de baixo. */
  dx: number;
  dy: number;
}

export interface Preservado {
  protecao?: string | undefined;
  /** `<protectedRange …/>`: intervalos que continuam editáveis (com ou sem senha) na aba protegida. */
  intervalosEditaveis?: string[] | undefined;
  corAba?: string | undefined;
  opcoesImpressao?: string | undefined;
  /** Atributos da vista (zoom, zeros, da direita para a esquerda). */
  vista?: string | undefined;
  /** Escala da impressão, em %. */
  escala?: number | undefined;
  /** "Ajustar para N páginas" como estava no arquivo (0 = quantas precisar). */
  ajustePagina?: { largura: number; altura: number } | undefined;
  /** Quebras de página manuais: índice da primeira linha (ou coluna) da página nova. */
  quebrasLinhas?: number[] | undefined;
  quebrasColunas?: number[] | undefined;
  /** Formato padrão de linhas e colunas inteiras. */
  estiloLinhas?: Map<number, number> | undefined;
  estiloColunas?: FaixaDeEstilo[] | undefined;
  sparklines?: string[] | undefined;
  /** Formatação condicional dos Excel mais novos (ícones extras, regra que olha outra aba). */
  condicionais14?: string[] | undefined;
  /** Formas, caixas de texto e conectores (âncora inteira). */
  formas?: string[] | undefined;
  /** O que aponta para outras partes do arquivo (ver `guardar.ts`). */
  guardados?: GuardadosDaAba | undefined;
}

/** Trechos da aba que o U2 devolve como vieram. Os `rId` deles são fichas de `Guardado.relacoes`. */
export interface GuardadosDaAba {
  /** `sheetId` no arquivo: é por ele que as segmentações acham a tabela dinâmica e as folhas de gráfico, o lugar delas. */
  id?: number | undefined;
  /** `<ext>` com as listas de segmentações e linhas do tempo. */
  extensoes?: string[] | undefined;
  dinamicas?: DinamicaGuardada[] | undefined;
  /** Partes ligadas à aba que nenhum elemento cita (consultas). */
  soltas?: string[] | undefined;
  propriedades?: string | undefined;
  /** `<ignoredError …/>`: avisos de erro que a pessoa mandou esconder no Excel. */
  erros?: string[] | undefined;
  /** Imagens do cabeçalho e do rodapé. */
  cabecalhoVml?: string | undefined;
  /** Objetos incorporados e controles que o U2 não conhece. */
  objetos?: ObjetoGuardado[] | undefined;
}

export interface ObjetoGuardado {
  /** A forma no desenho VML e o `shapetype` que ela usa. */
  vml: string;
  tipo?: string | undefined;
  /** O elemento dela em `<controls>` ou `<oleObjects>`. */
  xml?: string | undefined;
  especie?: "controle" | "objeto" | undefined;
}

/** Tabela dinâmica que veio pronta do arquivo. */
export interface DinamicaGuardada {
  ficha: string;
  nome: string;
  /** O lugar dela na aba. */
  local: Intervalo;
  /** Os dados de origem, como fórmula ('Vendas'!A1:D9), ou o nome da tabela de origem. */
  fonte?: string | undefined;
  tabela?: string | undefined;
  /** Atualizada no U2: o Excel deve refazer ao abrir. */
  atualizada?: true | undefined;
}

export interface Relacionado {
  tipo: string;
  alvo: string;
  externa?: true;
  crua?: true;
}

/** Partes do .xlsx aberto que o U2 não edita. Nunca muda depois de lido. */
export interface Guardado {
  relacoes: Record<string, Relacionado>;
  partes: Record<string, Uint8Array>;
  tipos: Record<string, string>;
  /** Vínculos com outros arquivos, na ordem das fórmulas ([1], [2]…). */
  vinculos: string[];
  soltas: string[];
  extensoes: string[];
  caches: Array<{ id: number; ficha: string }>;
  raiz: string[];
  /** Folhas que não são de células (só um gráfico, diálogo): não aparecem no U2. `depoisDe`: a aba de antes (0 = era a primeira). */
  folhas: Array<{ nome: string; ficha: string; estado?: string; depoisDe: number }>;
  /** Nome que cada aba tinha, pelo id dela, quando há folhas: os gráficos delas citam as abas. */
  nomesDasAbas?: Record<number, string> | undefined;
  dxfs?: string[] | undefined;
  estilosDeTabela?: string | undefined;
  extensoesDeEstilo?: string[] | undefined;
  /** Formatos de número pelo id que tinham. */
  formatos?: Record<string, string> | undefined;
  /** SmartArt que na tela é um grupo de formas, pela assinatura do grupo. */
  originais?: Record<string, { xml: string; dados?: string; desenho?: string }> | undefined;
}

/** Nome definido: `ref` é a fórmula do Excel que ele representa (ex.: Dados!$A$1:$B$5, ou 1.21), sem o "=". */
export interface NomeDefinido {
  nome: string;
  ref: string;
}

import type { Papel } from "./papel";
import type { VistaDaAba } from "./vistas";

export interface ConfigImpressao {
  paisagem?: boolean | undefined;
  /** Encolhe para caber na largura de uma página. */
  ajustarLargura?: boolean | undefined;
  /** Só este intervalo é impresso. */
  area?: Intervalo | undefined;
  /** Linhas repetidas no alto de cada página (0-based, inclusivas). */
  repetirLinhas?: { l1: number; l2: number } | undefined;
  /** Cabeçalho e rodapé no formato do Excel (`&LEsq&CCentro&RDir`, `&P` página, `&N` total, `&D` data, `&A` aba, `&F` arquivo). */
  cabecalho?: string | undefined;
  rodape?: string | undefined;
  /** Primeira página com cabeçalho e rodapé próprios (podem ficar vazios). */
  primeiraDiferente?: boolean | undefined;
  cabecalhoPrimeira?: string | undefined;
  rodapePrimeira?: string | undefined;
  /** Páginas pares com cabeçalho e rodapé próprios (podem ficar vazios). */
  paresDiferentes?: boolean | undefined;
  cabecalhoPar?: string | undefined;
  rodapePar?: string | undefined;
  /** Tamanho do papel (o padrão é A4). */
  papel?: Papel | undefined;
  /** Margens em polegadas, como no .xlsx. */
  margens?: { esq: number; dir: number; cima: number; baixo: number } | undefined;
}

export interface Planilha {
  abas: Aba[];
  /** Nomes definidos da pasta de trabalho (escopo global). */
  nomes?: NomeDefinido[] | undefined;
  /** Células da janela de inspeção (só na tela). Lista trocada por inteiro, como a de nomes. */
  inspecao?: NomeDefinido[] | undefined;
  estilos: Estilo[];
  /** Cores do tema do arquivo (12, na ordem do .xlsx: escuro 1, claro 1, escuro 2, claro 2, destaque 1 a 6...). */
  tema?: string[] | undefined;
  /**
   * Macros (VBA) do .xlsm: guardadas como vieram e devolvidas ao salvar. O U2 nunca as executa.
   * `codigos`: o codeName da pasta e de cada aba (o VBA liga os módulos por eles).
   */
  macros?: { vba: Uint8Array; assinatura?: Uint8Array | undefined; codigoPasta?: string | undefined } | undefined;
  /** Macros do próprio U2. Lista trocada por inteiro. */
  macrosProprias?: MacroPropria[] | undefined;
  /** Arquivo do tema (`theme1.xml`), devolvido ao salvar. */
  temaXml?: string | undefined;
  /** Proteção da estrutura da pasta (`workbookProtection`), devolvida ao salvar. */
  protecao?: string | undefined;
  /** `<fileSharing …/>`: senha para modificar, ou "somente leitura recomendado". */
  compartilhamento?: string | undefined;
  /** Modos de exibição personalizados; o que cada aba mostra em cada um fica em `Aba.vistas`. */
  vistas?: Array<{ id: string; nome: string }> | undefined;
  /** Cálculo manual (Fórmulas → Opções de cálculo): as fórmulas só são refeitas com F9. */
  calculoManual?: true | undefined;
  /** O que o U2 não edita e devolve ao salvar. */
  guardado?: Guardado | undefined;
  /** O que o arquivo tinha e que o U2 não grava, em palavras (ex.: "tabela dinâmica"). */
  naoGravados?: string[] | undefined;
}

/** Quantas células a leitura carrega por padrão (cerca de 250 mil linhas de 8 colunas). */
export const LIMITE_DE_CELULAS = 2_000_000;

export const chave = (l: number, c: number): string => `${l},${c}`;

/** Imagem solta sobre a planilha (mesma ancoragem dos gráficos). */
export interface Imagem {
  tipo: "imagem";
  mime: string;
  dados: Uint8Array;
  nome?: string | undefined;
  alt?: string | undefined;
  oculto?: boolean | undefined;
  l: number;
  c: number;
  dx: number;
  dy: number;
  largura: number;
  altura: number;
  /** Parte cortada de cada lado, de 0 a 1 (negativa: sobra). */
  recorte?: { l: number; t: number; r: number; b: number } | undefined;
  /** Graus. */
  giro?: number | undefined;
  /** O `<xdr:pic>` do arquivo, quando tem mais do que a figura: corte, efeitos, link. A figura é "principal". */
  quadro?: string | undefined;
}

export type EspecieDeControle = "botao" | "giro" | "rolagem";

/** Controle de formulário sobre a planilha: botão, controle giratório ou barra de rolagem. */
export interface Controle {
  tipo: "controle";
  especie: EspecieDeControle;
  nome?: string | undefined;
  alt?: string | undefined;
  oculto?: boolean | undefined;
  l: number;
  c: number;
  dx: number;
  dy: number;
  largura: number;
  altura: number;
  /** O que está escrito no botão. */
  texto?: string | undefined;
  /** Macro que roda ao clicar. */
  macro?: string | undefined;
  /** Célula que recebe o valor, como "$B$2" ou "Dados!$B$2". */
  celula?: string | undefined;
  /** Valor quando não há célula ligada. */
  valor: number;
  min: number;
  max: number;
  passo: number;
  pagina: number;
}

/** Macro escrita ou gravada no U2 (não é VBA): uma lista de comandos em texto, ver `macros.ts`. */
export interface MacroPropria {
  nome: string;
  texto: string;
  /** Letra do atalho Ctrl+Shift+letra. */
  atalho?: string | undefined;
}

/** Objeto que flutua sobre as células: gráfico, imagem ou controle. */
export type Flutuante = Grafico | Imagem | Controle;

/** O que uma regra condicional muda na aparência da célula ("dxf" do Excel). */
export interface EstiloCondicional {
  cor?: string | undefined;
  fundo?: string | undefined;
  negrito?: boolean | undefined;
  italico?: boolean | undefined;
  sublinhado?: boolean | undefined;
  tachado?: boolean | undefined;
  formato?: string | undefined;
  bordas?: Estilo["bordas"] | undefined;
}

/** Ponto de referência das escalas, barras e ícones: min, max, num, percent, percentile ou formula. */
export interface Cfvo {
  tipo: string;
  valor?: string | undefined;
  /** false = "maior que" em vez de "maior ou igual" (conjuntos de ícones). */
  gte?: boolean | undefined;
}

/** Regra de formatação condicional. `tipo` usa os nomes do .xlsx (cellIs, expression, colorScale...). */
export interface RegraCondicional {
  intervalos: Intervalo[];
  tipo: string;
  prioridade: number;
  pararSeVerdadeiro?: boolean | undefined;
  operador?: string | undefined;
  formulas?: string[] | undefined;
  estilo?: EstiloCondicional | undefined;
  texto?: string | undefined;
  periodo?: string | undefined;
  rank?: number | undefined;
  percentual?: boolean | undefined;
  inferior?: boolean | undefined;
  acima?: boolean | undefined;
  igual?: boolean | undefined;
  desvio?: number | undefined;
  cfvo?: Cfvo[] | undefined;
  cores?: string[] | undefined;
  icones?: string | undefined;
  inverter?: boolean | undefined;
  mostrarValor?: boolean | undefined;
  /** Barra de dados: o id do bloco x14 (em `Preservado.condicionais14`) com a cor dos negativos, o eixo… */
  detalhes?: string | undefined;
}

/** Filtro da aba: a primeira linha do intervalo é o cabeçalho. Em cada coluna, os textos que continuam visíveis. */
export interface Filtro {
  intervalo: Intervalo;
  /** Filtro do cabeçalho de uma tabela (gravado dentro dela, não na aba). */
  tabela?: string | undefined;
  colunas: Map<number, Set<string>>;
  /** Colunas filtradas por condição ("maior que", "contém", 10 maiores, datas): o XML do arquivo, usado também para filtrar. */
  condicoes?: Map<number, string> | undefined;
}

/** Validação de dados (lista suspensa, número inteiro, data...). Nomes de `tipo` e `operador` iguais aos do .xlsx. */
export interface Validacao {
  intervalos: Intervalo[];
  tipo: "list" | "whole" | "decimal" | "date" | "time" | "textLength" | "custom" | "any";
  /** between (padrão), notBetween, equal, notEqual, greaterThan, lessThan, greaterThanOrEqual, lessThanOrEqual. */
  operador?: string | undefined;
  /** Sem o "=". Na lista: `"Sim,Não"` (itens entre aspas) ou uma referência como `$A$1:$A$5`. */
  formula1?: string | undefined;
  formula2?: string | undefined;
  permitirVazio: boolean;
  /** Mostrar a seta da lista suspensa (no arquivo é o contrário: showDropDown="1" esconde). */
  mostrarSeta: boolean;
  mostrarErro: boolean;
  estiloErro?: "stop" | "warning" | "information" | undefined;
  tituloErro?: string | undefined;
  mensagemErro?: string | undefined;
  mostrarEntrada: boolean;
  tituloEntrada?: string | undefined;
  mensagemEntrada?: string | undefined;
}

/** Tabela do Excel ("Formatar como tabela"): intervalo com cabeçalho, nome, estilo e faixas. */
export interface Tabela {
  /** Nome usado nas fórmulas (displayName), ex.: Tabela1. */
  nome: string;
  intervalo: Intervalo;
  /** Estilo do Excel, ex.: TableStyleMedium2; null = sem estilo. */
  estilo: string | null;
  cabecalho: boolean;
  totais: boolean;
  linhasZebradas: boolean;
  colunasZebradas: boolean;
  primeiraColuna: boolean;
  ultimaColuna: boolean;
  /** Na linha de totais: função (sum, average...) ou rótulo, por coluna. */
  /** Colunas (pelo título) com um painel de segmentação aberto. É do U2: não vai para o arquivo. */
  segmentacoes?: string[] | undefined;
  totaisColunas?: Array<{ funcao?: string | undefined; rotulo?: string | undefined }> | undefined;
  /** O que veio no arquivo e o U2 não edita: números que segmentações e consultas citam, colunas calculadas… */
  guardada?:
    | {
        id: number;
        /** Nome que tinha no arquivo. */
        nome?: string | undefined;
        attrs: string;
        colunas: Array<{ nome: string; id: number; attrs: string; calculada?: string; total?: string }>;
        consulta?: string | undefined;
      }
    | undefined;
}

/** Nota presa a uma célula (o "comentário" clássico do Excel). */
export interface Comentario {
  autor: string;
  texto: string;
  /** Comentário em conversa (Excel 365): tem data e respostas; sem isto é a nota clássica. */
  conversa?: boolean | undefined;
  /** ISO 8601. */
  data?: string | undefined;
  respostas?: Array<{ autor: string; texto: string; data?: string | undefined }> | undefined;
  /** Conversa marcada como resolvida. */
  resolvido?: boolean | undefined;
}

/** Hiperlink: endereço externo (https, mailto) ou lugar da própria planilha ("Aba!A1"). */
export interface Link {
  url?: string | undefined;
  local?: string | undefined;
  dica?: string | undefined;
}

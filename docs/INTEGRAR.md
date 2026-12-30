# Integrar o U2 Sheet

Opções, API, assistente de IA, MCP e linha de comando. Para o que a pessoa faz na planilha, veja [RECURSOS.md](RECURSOS.md).

[Instalação](#instalação) · [Uso](#uso) · [Faixa de ferramentas, tema e tela de carregamento](#faixa-de-ferramentas-tema-e-tela-de-carregamento) · [Atalhos do teclado](#atalhos-do-teclado) · [Idiomas](#idiomas) · [Assistente de IA, MCP e linha de comando](#assistente-de-ia-mcp-e-linha-de-comando) · [Versões, tempo real e macros](#versões-tempo-real-e-macros) · [API](#api) · [Desenvolvimento](#desenvolvimento)

## Instalação

```bash
npm install u2-sheet
```

Pacote ESM com tipos; a única dependência é o `fflate`. A tela precisa de um navegador. A leitura e a gravação (`lerArquivo`, `escreverXlsx`) também rodam no Node 18+.

## Uso

```ts
import { VisualizadorPlanilha } from "u2-sheet";

const v = new VisualizadorPlanilha(document.getElementById("grade")!);
await v.abrir(await arquivo.arrayBuffer(), arquivo.name); // assíncrono: mostra o carregamento
```

Só precisa de uma `div` com altura definida. Para editar:

```ts
const v = new VisualizadorPlanilha(div, {
  editavel: true,
  faixa: true,
  nomeDoArquivo: "vendas.xlsx",
  autor: "Maria",                                  // autor das notas novas
  aoAlterar: () => marcarComoNaoSalvo(),
  aoSalvar: (bytes, nome) => enviar(bytes, nome),  // sem isso, o navegador baixa o arquivo
  aoAbrirLink: (url) => abrirNoMeuApp(url),        // sem isso, abre numa nova aba
});
```

Ao tirar da tela, chame `v.destruir()`. Para só ler os dados, sem tela: `lerArquivo(bytes, { nome })` devolve as abas, as células (valor e texto já formatado) e os estilos.

### Opções

| Opção | Para que serve | Padrão |
| --- | --- | --- |
| `editavel` | permite editar | `false` (só visualiza) |
| `faixa` | faixa de ferramentas no alto | `false` |
| `barraDeFormula`, `abas` | barra de fórmula e abas embaixo | `true` |
| `tema` | `"claro"`, `"escuro"` ou `"auto"` (segue o sistema) | `"claro"` |
| `carregando` | tela de carregamento; `false` desliga, objeto personaliza | ligada |
| `idioma` | interface em `"pt-BR"`, `"en"`, `"es"` e [mais 24](#idiomas) | `"pt-BR"` |
| `regiao` | `PT_BR`, `EN_US` ou `ES_ES` (decimal, separador, meses e dias) | `PT_BR` |
| `assistente` | assistente de IA na tela ([detalhes](#assistente-de-ia-mcp-e-linha-de-comando)) | desligado |
| `versoes` | histórico de versões | desligado |
| `colaboracao` | edição em tempo real | desligada |
| `compacto` | layout de tela estreita | `"auto"` |
| `maxCelulas` | teto de células lidas por aba | 2 milhões |
| `fontesDaWeb` | baixa fontes gratuitas que faltarem (Google Fonts) | `true` |
| `nomeDoArquivo`, `autor` | nome ao salvar; autor das notas | — |
| `rotuloSalvar` | texto do botão de salvar | `"Salvar .xlsx"` (com `aoSalvar`, `"Salvar"`) |
| `atalhos`, `aoMudarAtalhos` | [atalhos do teclado](#atalhos-do-teclado) de cada pessoa | guardados no navegador |
| `aoAlterar`, `aoSalvar`, `aoAbrirLink` | ganchos | — |

## Faixa de ferramentas, tema e tela de carregamento

Com `faixa: true` aparece a faixa de opções. **Desfazer, Refazer, Salvar e Salvar como** ficam ao lado das guias, à mão em qualquer uma: **Início** (fonte, alinhamento, número, formatação condicional, tabela, estilos, classificar e localizar), **Inserir** (gráficos, imagem, formas, equação, WordArt, desenho, minigráficos, tabela, link), **Dados** (classificar, filtro, validação, subtotal, relâmpago, hipóteses, previsão, Solver), **Fórmulas** (AutoSoma, nomes, precedentes e dependentes), **Revisão** (notas, comentários, proteção, ortografia, acessibilidade), **Layout** (impressão, congelar, ocultar, cores e fontes do tema), **Exibir** (zoom de 25% a 400%, grade, cabeçalhos, barra de fórmulas, tema, idioma, atalhos) e **Desenvolvedor** (macros e controles). Os botões encolhem conforme a largura, sem sair da tela.

![Faixa de ferramentas, aba Exibir](faixa-exibir.png)

`tema: "claro" | "escuro" | "auto"`. No escuro, o texto "automático" do arquivo fica claro, textos de cor escura são clareados até ficarem legíveis, e as células com fundo colorido mantêm o texto que contrasta.

![Tema escuro](tema-escuro.png)

A tela de carregamento (logo, texto e barra) é personalizável:

```ts
new VisualizadorPlanilha(div, {
  carregando: { rotulo: "Abrindo a planilha…", logo: "/meu-logo.svg", classe: "minha-classe", estilo: { background: "#000" } },
});               // carregando: false desliga
v.mostrarCarregando("Baixando…", 0.4); // 0 a 1; sem número, a barra anda sem fim
v.ocultarCarregando();
```

![Tela de carregamento](carregando.png)

**Fontes:** as do Office têm equivalentes gratuitas (Calibri → Carlito, Arial → Arimo…), baixadas do Google Fonts quando faltam. Com a permissão da pessoa, a lista também mostra as fontes instaladas no computador (`usarFontesDoComputador`).

## Atalhos do teclado

Os de sempre já vêm prontos (Ctrl+C, Ctrl+Z, Ctrl+B, Ctrl+F, F2…). Em **Exibir → Atalhos** (Ctrl+/), cada pessoa escolhe os seus: busque o comando, clique e aperte as teclas. Se a combinação já tem dono, a janela diz qual é antes de trocar, e as dicas dos botões mostram a tecla nova.

![Janela de atalhos do teclado](atalhos.png)

Ficam guardados no navegador. Para guardar na conta da pessoa:

```ts
new VisualizadorPlanilha(el, {
  atalhos: { mesclar: ["Ctrl+M"], link: [] },          // só o que difere do padrão; [] = sem atalho
  aoMudarAtalhos: (atalhos) => salvarNaConta(atalhos), // chamado quando a pessoa muda
});
v.definirAtalhos({}); // volta ao padrão
```

Os nomes dos comandos estão em `COMANDOS_DE_TECLADO`.

## Idiomas

`idioma: "pt-BR" | "en" | "es"`, ou **Exibir → Idioma**, troca a faixa, os menus e os avisos na hora (`v.definirIdioma("en")` no código). As guias e os comandos do dia a dia também falam `fr`, `de`, `it`, `ca`, `nl`, `sv`, `da`, `nb`, `fi`, `pl`, `cs`, `ro`, `hu`, `tr`, `ru`, `uk`, `el`, `ar`, `he`, `id`, `vi`, `ja`, `ko` e `zh-CN`, com inglês no resto; em árabe e hebraico a faixa vai da direita para a esquerda. Os números, as datas e os nomes das funções seguem a `regiao`: com `ES_ES`, `=SUMA(2;3,5)` funciona como na Espanha. No arquivo, tudo fica no formato padrão do Excel.

## Assistente de IA, MCP e linha de comando

**Assistente na tela.** Só aparece se você configurar um servidor compatível com a API da OpenAI (vLLM, Ollama, OpenAI…):

```ts
new VisualizadorPlanilha(el, { faixa: true, assistente: { url: "http://servidor:8000", modelo: "opcional" } });
```

O botão **Assistente** fica no fim do Início e abre o painel à direita. O assistente lê a planilha sozinho, mas **antes de cada mudança** (escrever, apagar, inserir ou excluir linhas, colunas e abas) mostra o que vai fazer e espera **Fazer** ou **Não fazer**. O que ele faz entra no Ctrl+Z. Pedido de até 255 caracteres; Enter envia, Shift+Enter quebra a linha, Esc fecha, **Parar** interrompe. A resposta aceita negrito, código e listas, sem HTML. No demo: `?ia=http://servidor:8000`.

**Servidor MCP** (Model Context Protocol), para agentes de IA (Claude, Copilot, Cursor…): `npx u2-sheet mcp` (stdio). Ferramentas: `abrir`, `nova`, `abas`, `ler` (cada célula pelo endereço), `escrever`, `escrever_matriz`, `limpar`, `inserir_linhas`, `excluir_linhas`, `inserir_colunas`, `excluir_colunas`, `nova_aba`, `excluir_aba`, `renomear_aba`, `formatar`, `classificar`, `mesclar`, `largura_colunas`, `congelar`, `criar_tabela`, `lista_suspensa`, `realcar`, `localizar`, `desfazer`, `refazer` e `salvar` (`.xlsx`, `.xls`, `.xlsb`, `.ods`, `.csv`).

**Linha de comando:**

```bash
npx u2-sheet abas vendas.xlsx
npx u2-sheet ler vendas.xlsx A1:D10 --aba Vendas [--json] [--formulas]
npx u2-sheet escrever vendas.xlsx "B11==SOMA(B2:B10)" A11=Total [-o saida.xlsx]
npx u2-sheet converter vendas.xls vendas.xlsx
```

No código: `SessaoPlanilha` (ler, escrever, limpar, linhas, colunas, abas, desfazer, salvar sem tela) e `viewer.sessao()` (os mesmos comandos na planilha aberta, com Ctrl+Z).

**Dicionário do seu sistema:** Revisão → Ortografia e Sinônimos funcionam com listas pequenas que já vêm junto. Para um dicionário completo, passe `dicionario`:

```ts
new VisualizadorPlanilha(el, {
  dicionario: {
    verificar: async (palavras, idioma) => ({ exenplo: ["exemplo"] }), // só as erradas, com sugestões
    sinonimos: async (palavra, idioma) => ["parecida"],
  },
});
```

## Versões, tempo real e macros

- **Histórico de versões:** `versoes: true` guarda cópias no navegador (a cada 5 minutos e ao salvar); `versoes: { armazem }` guarda onde você quiser (um servidor), com a interface `ArmazemVersoes`. Revisão → Histórico de versões volta a uma delas, e a de agora também fica guardada.
- **Edição em tempo real:** `colaboracao: { canal, nome }`. `new CanalNavegador("sala")` liga as guias do mesmo navegador; para computadores diferentes, passe um canal próprio (por exemplo, um WebSocket do seu servidor) com `enviar`, `aoReceber` e `fechar`. No demo: `?sala=orcamento&nome=Ana` em duas guias.
- **Macros:** o VBA de um `.xlsm` é guardado e volta intacto ao salvar (o arquivo sai como `.xlsm`). O U2 nunca executa macros.

## API

Métodos mais usados do `VisualizadorPlanilha` (todos documentados nos tipos):

- **Arquivo:** `abrir`, `definirPlanilha`, `salvar`, `exportar`, `imprimir`, `destruir`, `naoGravados` (o que o arquivo aberto perderia ao salvar).
- **Ver ou editar:** `definirEditavel(sim)`, `definirFaixa(sim)` e `editavel`; trocar não perde a seleção, a rolagem nem o Ctrl+Z.
- **Células:** `definirCelula`, `colarTexto`, `editarCelula`, `selecao`, `desfazer`, `refazer`.
- **Assistente e automação:** `alternarAssistente`, `sessao()`.
- **Visual:** `definirZoom`, `definirTema`, `alternarGrade`, `alternarCabecalhos`, `alternarBarraDeFormula`, `alternarCongelar`, `ajustarColunas`, `ajustarLinhas`.
- **Recursos:** `tabela`, `editarValidacao`, `editarComentario`, `editarLink`, `classificarPersonalizado`, `alternarFiltro`, `inserirGrafico`, `inserirImagem`, `inserirForma`, `formatarForma`, `inserirMinigrafico`, `editarMinigrafico`, `limparMinigraficos`, `formatarCondicional`, `configurarImpressao`, `ocultarAba`.

Funções soltas (rodam sem tela): `lerArquivo`, `lerXlsx`, `escreverXlsx`, `lerEmSegundoPlano`, `recalcular`, `analisar`, `avaliar`, `htmlDeImpressao`, `localizar`.

## Desenvolvimento

```bash
npm install
npm run dev        # playground local
npm test           # testes de lógica
npm run typecheck
npm run build      # gera ./dist (o que vai para o npm)
npm run build:demo # gera ./site (o que vai para o GitHub Pages)
npm run e2e        # verificações no navegador de verdade
```

O `e2e` precisa do `npm run dev -- --port 5199` ligado e de `PLAYWRIGHT_CHROMIUM=/caminho/do/chrome`. Para ir mais rápido, rode fatias ao mesmo tempo: `PARTE=1/6 npm run e2e`, `PARTE=2/6 npm run e2e`…; `SECAO=tabela` roda só as seções com esse texto. O playground é publicado pelo GitHub Actions a cada push na `main` (`.github/workflows/pages.yml`; em **Settings → Pages → Source: GitHub Actions**).

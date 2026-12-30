# U2 Sheet

**Uma planilha completa dentro da sua página, com uma `div` e três linhas de código.**

Abre o arquivo que a pessoa já tem, deixa editar e salva de volta como planilha de verdade. Sem instalar nada e sem servidor de conversão: **o arquivo é lido, calculado e gravado no próprio navegador**.

[**▶ Experimente agora**](https://wallacemuylaert.github.io/u2-sheet/) (arraste uma planilha sua para a página) · `npm install u2-sheet` · código aberto, licença MIT

![Painel de vendas aberto no U2: tabela com filtros, barras de dados, ícones, minigráficos e dois gráficos](docs/tela.png)

**Também faz isto.** Barras de rolagem ligadas às células, fórmula financeira, equação e gráfico, tudo se refazendo enquanto você arrasta:

![Simulador de financiamento: ao arrastar as barras, a parcela e o gráfico mudam na hora](docs/simulador.gif)

É a aba **Simulador** da [demonstração](https://wallacemuylaert.github.io/u2-sheet/), um `.xlsx` comum que você pode baixar pelo botão Salvar.

## Por que o U2

- **Abre o que chega por e-mail.** `.xlsx`, `.xlsm`, `.xlsb`, `.xls` (até os dos anos 90), `.ods`, `.csv`, HTML e XML 2003 e SYLK. Abre também `.xlsx` e `.xls` com senha. E salva em `.xlsx`, `.xls`, `.xlsb`, `.ods`, `.csv` e página da Web (`.html`).
- **Fala português de verdade.** Interface, `=PROCV`, `=SOMASES`, vírgula decimal e `;`. Em inglês e espanhol também, e em mais 24 idiomas nos comandos do dia a dia, trocando na hora.
- **510 funções**, com matrizes dinâmicas, `LET`, `LAMBDA`, `PROCX`, `FILTRAR`, `AGRUPARPOR` e `PIVOTBY`.
- **A faixa que todo mundo já conhece.** Tabela dinâmica, gráficos, minigráficos, formatação condicional, validação, comentários, impressão e PDF.
- **Ferramentas de gente grande.** Solver, atingir meta, cenários, previsão com sazonalidade, regressão, anova e testes t, com contas conferidas com o SciPy.
- **Macros sem programar.** Grave o que você faz e rode por um botão na planilha. É texto simples, em português, e um Ctrl+Z desfaz a macro inteira.
- **Capricho na apresentação.** Equações, WordArt, formas, ícones, desenho à mão e fontes do tema.
- **Várias pessoas no mesmo arquivo**, em tempo real, e histórico de versões. Você escolhe o canal e onde guardar.
- **Pronto para IA.** Assistente na tela, que pede confirmação antes de cada mudança, servidor **MCP** com 26 ferramentas e linha de comando.
- **Aguenta arquivo grande.** Com 800 mil células, editar uma leva cerca de 5 ms, porque só recalcula o que depende dela.
- **Leve para embutir.** TypeScript com tipos, uma única dependência (`fflate`), e funciona com qualquer framework. Leitura e gravação também rodam no Node.
- **Cuida do arquivo.** Segmentações, SmartArt, vínculos, conexões e macros VBA que já vieram no arquivo voltam ao salvar, e nenhuma macro VBA é executada; se algo do original não puder ser gravado, ele avisa antes.

**Serve para:** sistemas internos que hoje mandam baixar a planilha para editar, portais que recebem `.xls` antigo, conferência de dados antes de importar e agentes de IA que precisam ler e escrever planilhas.

> **Versão 0.x, em evolução rápida.** São 750 testes de lógica e mais de 770 verificações num navegador de verdade.

## Sumário

[Uso](#uso) · [Edição](#edição) · [Fórmulas](#fórmulas) · [Tabelas, validação, notas e links](#tabelas-validação-notas-e-links) · [Tabela dinâmica](#tabela-dinâmica) · [Gráficos, imagens e formas](#gráficos-imagens-formas-e-minigráficos) · [Imprimir e PDF](#imprimir-e-pdf) · [Formatos](#formatos-que-abre) · [Arquivos grandes](#arquivos-grandes-e-desempenho) · [Celular e acessibilidade](#celular-e-acessibilidade) · [Faixa, tema e carregamento](#faixa-de-ferramentas-tema-e-tela-de-carregamento) · [Idiomas](#idiomas) · [Assistente de IA](#assistente-de-ia-mcp-e-linha-de-comando) · [Tempo real e versões](#versões-tempo-real-e-macros) · [API](#api) · [Desenvolvimento](#desenvolvimento) · [Apoie](#-me-pague-um-café)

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

## Edição

- **Selecionar:** clique, arraste, Shift + clique/setas, clique na letra/número para a coluna/linha inteira, Ctrl+A. Ctrl+setas pula para a borda dos dados; Home, Ctrl+Home, Ctrl+End, PageUp/PageDown.
- **Digitar:** comece a digitar numa célula (ou F2 / duplo clique). Enter desce, Tab vai à direita, Esc cancela. Números, datas (`01/02/2024`), porcentagens (`25%`) e verdadeiro/falso são entendidos conforme a `regiao`.
- **Desfazer/refazer:** Ctrl+Z / Ctrl+Y. Colar ou formatar muitas células é um passo só.
- **Copiar, recortar e colar:** Ctrl+C / X / V. Dentro da planilha a cola leva **fórmulas (com as referências deslocadas) e formatos**; para fora, vai como texto separado por tabulações (cola em outros programas e vem deles). **Colar especial** (Ctrl+Alt+V: valores, fórmulas, formatos, transpor, somar, multiplicar…; Ctrl+Shift+V cola só valores) e `colarEspecial(modo)` na API.
- **Menu de botão direito** na célula: recortar, copiar, colar, colar especial, inserir e excluir linha ou coluna, limpar, nota e link.
- **Formatar:** negrito, itálico, sublinhado, tachado, fonte, tamanho, cores, alinhamento, **recuo e orientação do texto** (inclinado, vertical, empilhado), quebra de texto, mesclar, bordas, formato do número (moeda, %, data…) e pincel.
- **Estrutura:** inserir, excluir, ocultar e reexibir linhas e colunas; redimensionar arrastando a divisa (duplo clique ajusta ao conteúdo); congelar painéis.
- **Abas:** `+` cria; duplo clique renomeia; **arrastar muda a aba de lugar** (ou botão direito → mover para a esquerda/direita; Ctrl+Z desfaz); botão direito também **duplica**, renomeia, oculta, reexibe e exclui. As fórmulas acompanham o nome novo.
- **Alça de preenchimento:** arraste o quadradinho da seleção para continuar números, datas, "Item 1", dias e meses, ou copiar fórmulas; duplo clique preenche até o fim dos dados vizinhos. Ctrl+D e Ctrl+R repetem para baixo e para a direita.
- **Preenchimento relâmpago** (Ctrl+E, ou Dados → Relâmpago): digite o resultado em uma ou duas linhas (ex.: o sobrenome a partir do nome completo, `Souza, Ana`, `ana.souza`, iniciais) e o resto da coluna segue o padrão, a partir das colunas ao lado. Só preenche se o padrão reproduz todos os exemplos.
- **Subtotal** (Dados → Subtotal): agrupa pela coluna da célula ativa (linhas seguidas com o mesmo valor; classifique antes) e insere o total de cada grupo e o total geral com `SUBTOTAL`, em um passo só de desfazer. Soma, contagem, média, máximo ou mínimo.
- **Localizar e substituir:** Ctrl+F e Ctrl+H.
- **Agrupar linhas e colunas** (guia Dados): selecione e use Agrupar; o quadradinho **−/+** no cabeçalho, logo depois do grupo, recolhe e expande; **Nível** mostra só até um nível. Até 7 níveis, lido e gravado no `.xlsx`; o resumo fica sempre depois do grupo.
- **Filtro** (Ctrl+Shift+L) e **classificação** de A a Z, de Z a A ou **personalizada** (até 3 critérios). Notas e links acompanham a linha ao classificar.
- **Salvar:** `salvar()` baixa um `.xlsx` (ou chama `aoSalvar(bytes, nome)`); `exportar()` devolve os bytes. O arquivo gravado abre no Excel e no LibreOffice (conferido com openpyxl).

![Edição: seleção de várias células e a faixa de edição](docs/edicao.png)

## Fórmulas

Digite `=` numa célula. Funciona com **nomes em português ou inglês** (`=SOMA(A1:A3)`, `=SUM(A1:A3)`) e com o separador da região. No arquivo fica sempre no formato do Excel (inglês, com o prefixo `_xlfn.` das funções novas) e volta ao idioma da região ao editar.

- **Operadores:** `+ - * / ^ & = <> < > <= >=`, `%`, parênteses; intervalos (`A1:B5`, `A:A`, `1:3`), outras abas (`Aba2!A1`, `'Minha aba'!A1`), `$` absoluto.
- **Constantes de matriz:** `{1,2;3,4}` (na tela em português: `{1\2;3\4}`), por exemplo `=SOMA({1,2,3}*{10,20,30})`.
- **Nomes definidos:** `=SOMA(Vendas)`, `=Total*Taxa`. Digite um nome novo na **caixa de nome** (ao lado da barra de fórmula) com um intervalo selecionado para dar nome a ele; digitar um nome existente leva até ele. Valem para a pasta toda ou só para uma aba, acompanham inserir/excluir linhas e colunas e renomear abas, e são lidos e gravados no `.xlsx`. O **gerenciador de nomes** (guia Dados → Nomes, ou Ctrl+F3) lista, cria, troca a referência e exclui; cada passo entra no histórico (`definirNome`, `excluirNome`, `gerenciarNomes` e `nomes` na API).
- **Tabelas:** `Tabela1[Coluna]`, `Tabela1[[#This Row],[Coluna]]`, `[@Coluna]`, `[#All]`, `[#Headers]`, `[#Totals]`, `[[Col1]:[Col2]]`.
- **Matrizes dinâmicas:** qualquer fórmula digitada que dê mais de um valor se espalha pelas células vizinhas (`=A1:A9*2`, `=NÚM.CARACT(A1:A9)`, `=FILTRAR(...)`), com `#SPILL!` se algo atrapalha. O `.xlsx` sai com a marca que o Excel 365 usa. A fórmula comum de um arquivo antigo continua dando um valor só. **Ctrl+Shift+Enter** faz a matricial de tamanho fixo.
- **`LET` e `LAMBDA`:** `=LET(x;A1*2;x+x^2)`, `=MAP(A1:A9;LAMBDA(x;x*2))`, `=BYROW(A1:C9;SOMA)`; também `REDUCE`, `SCAN`, `BYCOL` e `MAKEARRAY`. Um nome definido com `LAMBDA` vira função (`=Dobro(A1)`), inclusive recursiva; recursão sem fim dá `#NUM!`. Parâmetro opcional entre colchetes: `=LAMBDA(a;[b];SE(ÉOMITIDO(b);a;a+b))`.
- **`A1#` e `@`:** `=SOMA(F1#)` pega o resultado espalhado inteiro de F1 (acompanha quando ele muda de tamanho); `=@A1:A9` pega o valor da mesma linha da fórmula. No arquivo, `ANCHORARRAY` e `SINGLE`, como o Excel grava.
- **`AGRUPARPOR` (`GROUPBY`) e `PIVOTBY`:** `=AGRUPARPOR(A2:A9;C2:C9;SOMA)` resume por grupo, com total, cabeçalhos, subtotais, ordem pelo valor, filtro e função `LAMBDA`; `=PIVOTBY(A2:A9;B2:B9;C2:C9;SOMA)` cruza linhas e colunas, com totais; aceita várias colunas de valores e vários níveis de coluna.
- **Montar a fórmula com o mouse:** depois de `=`, `(`, do separador ou de um operador, clicar numa célula põe a referência dela (arrastar faz um intervalo; clicar de novo troca). As referências da fórmula em edição ficam coloridas na grade.
- **`SUBTOTAL`** não conta outros `SUBTOTAL` do intervalo nem as linhas escondidas pelo filtro; de 101 a 111, também as ocultadas à mão.
- **510 funções:** matemática, engenharia (`DECABIN`, `BITAND`, números complexos, `BESSELJ`, `CONVERTER`), banco de dados (`BDSOMA`, `BDCONTAR`…), estatística com distribuições e testes (`DIST.NORM.N`, `INV.T`, `TESTE.T`, `TESTE.QUIQUA`, `DISTR.BINOM`…), títulos (`PREÇO`, `LUCRO`, `DURAÇÃO`, cupons, primeiro ou último período irregular), texto (inclusive `REGEXEXTRACT`), lógica, procura (`PROCV`, `PROCX`, `ÍNDICE`, `CORRESP`, `LOOKUP`…), data e hora (`DATADIF`, `DIATRABALHO`, `FIMMÊS`, `NÚMSEMANA`…), estatística (`MÉDIASES`, `MÁXIMOSES`, `DESVPAD`, `VAR`, `PERCENTIL`, `QUARTIL`, `CORREL`, `INCLINAÇÃO`, `PREVISÃO`, `PREVISÃO.ETS`…), matrizes (`CLASSIFICARPOR`, `PEGAR`, `EMPILHARV`, `MATRIZ.MULT`…), financeiras (`PGTO`, `VF`, `VP`, `NPER`, `VPL`, `TIR`, `TAXA`, `IPGTO`, `PPGTO`) e informação (`É.NÚM`, `ÉERRO`…). `DESLOC` e `INDIRETO` devolvem referências (servem em `SOMA`, `LIN`, `COLS`…); `INDIRETO` só aceita referências e nomes (nunca executa o texto) e não suporta o estilo L1C1.
- **Erros** (`#DIV/0!`, `#VALUE!`, `#REF!`, `#NAME?`, `#N/A`, `#NUM!`); referência circular vira erro em vez de travar.
- **Recalcula só o que depende** do que mudou (inclusive ao desfazer). **Inserir ou excluir linhas e colunas reescreve as referências**, em todas as abas.
- **Ao abrir**, o que o Excel já calculou não é tocado; só as fórmulas que vieram sem valor são calculadas. Fórmulas compartilhadas do Excel são expandidas.
- **Função que o motor ainda não conhece** mantém o valor guardado no arquivo, em vez de virar erro.

**Análise e ajuda:** Inserir função (`fx` ou Shift+F3: procura pelo que a função faz), Atingir meta, Consolidar, Filtro avançado, Verificação de erros, Mostrar fórmulas (Ctrl+`) e cálculo manual (F9).

## Tabelas, validação, notas e links

- **Tabelas** (Ctrl+T): cabeçalho, filtro, linhas em faixas, estilos claros, médios e escuros, linha de totais com `SUBTOTAL`. Gravadas como tabela de verdade: abrem no Excel como tabela.
- **Validação de dados:** lista (digitada ou de um intervalo, com a seta ▼ na célula e Alt+↓), número inteiro e decimal, data, hora, tamanho do texto e fórmula personalizada. Mensagem de entrada e de erro, nos três estilos (parar, aviso, informação).
- **Notas** (Shift+F2): triângulo vermelho na célula e balão ao passar o mouse; gravadas como notas do Excel.
- **Links** (Ctrl+K): externos (`http`, `https`, `mailto`, `tel`) ou para um lugar da planilha. Ctrl+clique abre (no modo só leitura, o clique simples). `javascript:`, `file:` e `data:` são bloqueados.
- **Abas ocultas** continuam no arquivo, ainda ocultas.

## Tabela dinâmica

**Inserir → Tabela dinâmica** resume os dados selecionados (ou a tabela onde está a célula) numa aba nova:

- vários campos nas **linhas** e nas **colunas**; datas agrupadas por ano, trimestre, mês ou ano e mês;
- vários **valores**: soma, contagem, média, máximo, mínimo ou valores distintos, também como % do total, da linha ou da coluna;
- **filtros** por valor, subtotais e ordem pelo nome ou pelo maior ou menor valor;
- **campo calculado** (botão direito → Inserir campo calculado…): uma conta com os nomes dos campos, como `=Valor/Qtd` ou `='Preço unitário'*Qtd`, feita sobre as somas de cada grupo;
- **recolher e expandir** grupos (com dois ou mais campos nas linhas): dois cliques no rótulo do grupo, ou o botão direito (também Recolher tudo e Expandir tudo);
- **segmentação de dados** (botão direito → Inserir segmentação…): um painel com um botão por valor; clique filtra só aquele, Ctrl+clique junta mais um, ⨯ limpa e ✕ tira o painel.

O mesmo botão, dentro da aba dela, edita os campos; **Dados → Atualizar** refaz com os dados de agora. A definição acompanha renomear a origem e inserir ou excluir linhas e colunas, e volta ao reabrir o `.xlsx` no U2.

## Gráficos, imagens, formas e minigráficos

Colunas, barras, linhas, áreas, pizza, rosca, dispersão, combinação, radar, bolhas, cascata, ações, histograma, Pareto, caixa, treemap, explosão solar e funil aparecem no lugar certo (o mapa do Excel aparece em blocos, um por região), nos temas claro e escuro, e acompanham as edições. Na aba **Inserir** dá para criar um gráfico com os dados selecionados; clique para selecionar, arraste para mover, use as alças para redimensionar e Delete para apagar. Imagens (PNG, JPEG, GIF, WebP…) são exibidas e podem ser inseridas. Gráficos e imagens são gravados no `.xlsx`.

**Dois cliques no gráfico** abrem a edição: título, tipo, legenda, limites e **títulos dos eixos**, **rótulos de dados**, **tabela de dados** e, em cada série, a cor, a **linha de tendência** (linear, exponencial, logarítmica, polinomial, potência ou média móvel, com equação e R²) e o **eixo da direita**, para juntar medidas de tamanhos diferentes.

**Formas e caixas de texto** (Inserir → Formas, Caixa de texto): 17 figuras e linhas com ou sem seta. Digite para escrever na forma selecionada; arraste para mover, use as alças (ou as pontas da linha, com Shift para alinhar) e as setas do teclado para ajustar. O botão direito, ou **Formatar forma**, muda a letra, o preenchimento, o contorno e o giro (em graus), duplica, põe na frente ou atrás e gira (arrastando a bolinha acima da forma, com Shift de 15 em 15°, ou 90° pelo menu). As que vieram do Excel também podem ser editadas, e o que o U2 não conhece nelas é mantido. Sombra e brilho aparecem na tela e na impressão, e o SmartArt aparece como um grupo de formas.

**Minigráficos** (Inserir → Minigráfico): linha, colunas ou ganhos/perdas dentro da célula, um por linha ou por coluna dos dados, com cor para o ponto alto, o baixo, o primeiro, o último e os negativos, eixo e escala igual para todos. Acompanham copiar, colar e preencher, como uma fórmula.

Os dois são gravados no `.xlsx`, saem na impressão e podem ser desfeitos.

**Formatação condicional:** realce de células por regra (maior que, texto, duplicados, top N, acima da média…), escalas de cores, barras de dados e conjuntos de ícones.

### Imagem na célula, grupos e senha

- **Imagem dentro da célula:** Inserir → Colocar na célula. A imagem vira o conteúdo da célula e vai junto ao classificar, filtrar, inserir e excluir. Lida e gravada no `.xlsx`.
- **Agrupar formas:** Ctrl+clique (ou Shift+clique) para marcar, botão direito → Agrupar. Desagrupar pelo mesmo menu. Com o grupo selecionado, outro clique escolhe uma forma de dentro para escrever, formatar ou excluir.
- **Senha para abrir:** Revisão → Criptografar com senha salva uma cópia `.xlsx` cifrada (AES-256), que o Excel abre pedindo a senha.

## Imprimir e PDF

**Ctrl+P** ou o botão **Imprimir** (guia Layout, também no modo só leitura) abre o diálogo do navegador, onde dá para escolher **Salvar como PDF**. Sai a aba atual com estilos, bordas, mesclagens, efeitos de tabela e de formatação condicional, gráficos e imagens; linhas e colunas ocultas ficam de fora.

Na guia Layout (ao editar): **orientação** (retrato/paisagem), **margens e papel** (A4, A3, A5, Carta, Legal; margens em centímetros), **ajustar à largura**, **área de impressão**, **repetir linhas** no alto de cada página e **cabeçalho e rodapé** (esquerda, centro e direita, com opção de primeira página e páginas pares diferentes; `&P` página, `&N` total de páginas, `&D` data, `&A` aba, `&F` arquivo). Tudo isso é lido e gravado no `.xlsx` (`pageSetup`, `pageMargins`, `headerFooter`, `Print_Area`, `Print_Titles`). O cabeçalho e o rodapé saem no Chrome e no Edge; o Firefox ainda não desenha texto nas margens da página.

Um gráfico na divisa de duas páginas pode ser cortado pelo navegador.

## Formatos que abre

`abrir(bytes, nome)` (ou `lerArquivo(bytes, { nome })`) olha o **conteúdo**, não só a extensão:

- **.xlsx / .xlsm / .xltx / .xltm**: completo (estilos, fórmulas, gráficos, imagens, condicional, filtro, tabelas, validação, notas, links, impressão).
- **.xlsb** (pasta de trabalho binária do Excel): valores, textos, estilos (fonte, cores e tema, preenchimento, bordas, alinhamento, formato), mesclagens, larguras, alturas, linhas, colunas e abas ocultas, painéis congelados. Fórmulas simples (operadores, referências, funções comuns, outras abas, nomes definidos, compartilhadas) são lidas como fórmula; as com matrizes literais vêm com o resultado salvo; imagens, gráficos, links, formatação condicional (inclusive escalas de cor, barras de dados e ícones), validação e tabelas também.
- **.xls** (Excel 97–2003, e também o do Excel 5 e 95): valores, fórmulas simples, nomes definidos, estilos, bordas, mesclagens, larguras, painéis congelados, links (externos, internos e e-mail), imagens PNG/JPEG, formatação condicional (por valor e por fórmula), validação e gráficos (colunas, barras, linhas, área, pizza, dispersão, bolhas, radar e combinação). Imagens em outros formatos ainda não.
- **.ods** (LibreOffice/OpenOffice): valores, fórmulas, formatos, estilos, mesclagens, tamanhos, painéis. Ao salvar em `.ods` vão também validação, formatação condicional, filtros, imagens, links e gráficos (menos bolhas e cascata), com os nomes de função que o LibreOffice entende.
- **.slk** (SYLK): valores, fórmulas, formatos, larguras, nomes e notas.
- **.csv / .tsv / .txt**: separador e codificação (UTF-8, UTF-16, Windows-1252) descobertos sozinhos; linha `sep=`; zero à esquerda e números longos (CPF, processo) ficam como texto.
- **HTML com tabela** e **Planilha XML 2003** (o "xls" que muitos sistemas exportam).

Salvar: CSV/TSV voltam como CSV/TSV (UTF-8 com BOM, para o Excel ler os acentos); os demais formatos são salvos como `.xlsx` (**Salvar como**, ou Ctrl+Shift+S, escolhe o nome e também grava `.xls`, `.xlsb` e `.ods`, avisando o que o formato não guarda). Arquivos abertos como `.ods` voltam como `.ods`. Arquivos com senha para abrir (`.xlsx` e `.xls`) pedem a senha; ao salvar, a senha vale para o `.xlsx`.

## Arquivos grandes e desempenho

Medido com 100 mil linhas × 8 colunas (800 mil células, com fórmulas):

| | |
| --- | --- |
| Rolagem | ~33 ms por passo |
| Editar uma célula | ~5 ms (só recalcula as fórmulas que dependem dela) |
| Abrir | a página não trava: arquivos acima de 256 KB são lidos num Worker |

Se o arquivo passar de `maxCelulas`, só uma parte é carregada e aparece um aviso amarelo. Sem Worker (Node, testes), a leitura acontece na própria página.

## Celular e acessibilidade

- **Toque:** um toque seleciona; dois toques seguidos editam; arrastar rola; **segurar e arrastar** seleciona um intervalo; a **pinça** muda o zoom. As bolinhas nos cantos ajustam a seleção; tocar de novo na seleção abre a barra **Editar, Copiar, Colar, Limpar, Mais**; segurar uma aba, um cabeçalho de linha ou coluna, um gráfico, uma imagem ou uma forma abre o menu dele.
- **Tela estreita:** abaixo de 640 px de largura do componente (não da página), ou com o celular deitado, a faixa vira uma linha com os comandos mais usados e um botão para os outros, os menus sobem de baixo, os diálogos ocupam a largura toda e, com o teclado aberto, a célula em edição continua à vista. `compacto: true | false | "auto"` força ou desliga. Para respeitar o recorte da câmera, use `viewport-fit=cover` na página: `<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">`.
- Testado em celular simulado; falta conferir em aparelhos de verdade ([lista](docs/CELULAR.md)).
- **Leitor de tela:** como a grade é um canvas, uma região invisível anuncia a célula ativa (endereço, valor, fórmula, nota, link, lista suspensa e intervalo selecionado). Testado pelo texto anunciado; falta testar com NVDA ou VoiceOver.
- Tudo funciona pelo teclado. **Teclas de acesso** da faixa: Alt (ou F10) mostra a letra de cada guia (C Início, T Inserir, S Dados, U Fórmulas, R Revisão, P Layout, K Exibir, V Desenvolvedor); a letra abre a guia e mostra a de cada botão; Esc volta.

## Faixa de ferramentas, tema e tela de carregamento

Com `faixa: true` aparece a faixa de opções. **Desfazer, Refazer, Salvar e Salvar como** ficam ao lado das guias, à mão em qualquer uma: **Início** (fonte, alinhamento, número, formatação condicional, tabela, estilos, classificar e localizar), **Inserir** (gráficos, imagem, formas, equação, WordArt, desenho, minigráficos, tabela, link), **Dados** (classificar, filtro, validação, subtotal, relâmpago, hipóteses, previsão, Solver), **Fórmulas** (AutoSoma, nomes, precedentes e dependentes), **Revisão** (notas, comentários, proteção, ortografia, acessibilidade), **Layout** (impressão, congelar, ocultar, cores e fontes do tema), **Exibir** (zoom de 25% a 400%, grade, cabeçalhos, barra de fórmulas, tema, idioma, atalhos) e **Desenvolvedor** (macros e controles). Os botões encolhem conforme a largura, sem sair da tela.

![Faixa de ferramentas, aba Exibir](docs/faixa-exibir.png)

`tema: "claro" | "escuro" | "auto"`. No escuro, o texto "automático" do arquivo fica claro, textos de cor escura são clareados até ficarem legíveis, e as células com fundo colorido mantêm o texto que contrasta.

![Tema escuro](docs/tema-escuro.png)

A tela de carregamento (logo, texto e barra) é personalizável:

```ts
new VisualizadorPlanilha(div, {
  carregando: { rotulo: "Abrindo a planilha…", logo: "/meu-logo.svg", classe: "minha-classe", estilo: { background: "#000" } },
});               // carregando: false desliga
v.mostrarCarregando("Baixando…", 0.4); // 0 a 1; sem número, a barra anda sem fim
v.ocultarCarregando();
```

![Tela de carregamento](docs/carregando.png)

**Fontes:** as do Office têm equivalentes gratuitas (Calibri → Carlito, Arial → Arimo…), baixadas do Google Fonts quando faltam. Com a permissão da pessoa, a lista também mostra as fontes instaladas no computador (`usarFontesDoComputador`).

## Atalhos do teclado

Os de sempre já vêm prontos (Ctrl+C, Ctrl+Z, Ctrl+B, Ctrl+F, F2…). Em **Exibir → Atalhos** (Ctrl+/), cada pessoa escolhe os seus: busque o comando, clique e aperte as teclas. Se a combinação já tem dono, a janela diz qual é antes de trocar, e as dicas dos botões mostram a tecla nova.

![Janela de atalhos do teclado](docs/atalhos.png)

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

## Contribua

Achou uma planilha que não abre direito, ou sentiu falta de algo? [Abra uma issue](https://github.com/WallaceMuylaert/u2-sheet/issues), de preferência com um arquivo de exemplo sem dados pessoais. Se o U2 foi útil, uma ⭐ no repositório ajuda outras pessoas a encontrá-lo.

## ☕ Me pague um café

O U2 é gratuito e de código aberto, e vai continuar assim. Se ele ajudou você e puder apoiar, qualquer valor ajuda a manter o projeto:

[**☕ Apoiar pelo GitHub Sponsors**](https://github.com/sponsors/WallaceMuylaert) (cartão, em dólar, de qualquer país)

*Enjoying U2 Sheet? You can [buy me a coffee on GitHub Sponsors](https://github.com/sponsors/WallaceMuylaert).*

## Licença

MIT. Veja `LICENSE` e `NOTICE`.

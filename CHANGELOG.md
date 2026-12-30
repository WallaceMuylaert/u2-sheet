# Histórico de mudanças do U2 Sheet

Segue [Versionamento Semântico](https://semver.org/lang/pt-BR/). Enquanto a versão começa com `0.`, a API pode mudar entre versões.

## [0.7.15] - 2026-12-30

### Mudou

- README em inglês e mais curto, com o apoio num selo pequeno no topo.

## [0.7.14] - 2026-12-30

### Novo

- **Gráficos:** títulos dos eixos, rótulos de dados, tabela de dados, linha de tendência (linear, exponencial, logarítmica, polinomial, potência e média móvel, com equação e R²) e segundo eixo de valores, à direita. Dois cliques no gráfico abrem a janela com tudo. São lidos do `.xlsx` e gravados nele; no `.ods`, a tabela de dados e as tendências polinomial e de média móvel não vão, e o U2 avisa.
- **9 funções (agora são 510):** `INFODADOSTABELADINÂMICA`, `PREVISÃO.ETS`, `PREVISÃO.ETS.CONFINT`, `PREVISÃO.ETS.SAZONALIDADE`, `PREVISÃO.ETS.STAT`, `PREÇOPRIMINC`, `LUCROPRIMINC`, `PREÇOÚLTINC` e `LUCROÚLTINC`.

### Corrigido

- Editar um gráfico do Excel com segundo eixo juntava tudo num eixo só, ou perdia as séries do segundo.
- Pizza e rosca salvas em `.xlsx` perdiam a cor das fatias em outros programas.
- A dispersão salva em `.xlsx` aparecia com linhas ligando os pontos; agora são só os pontos, como no U2.
- Na dispersão e nas bolhas, o mínimo e o máximo escolhidos para o eixo de valores não mudavam o desenho.

### Mudou

- README curto, só com a apresentação e o começo rápido. O texto completo está em `docs/RECURSOS.md` e `docs/INTEGRAR.md`.

## [0.7.13] - 2026-12-28

### Novo

- **Gráfico de mapa do Excel** agora aparece: em blocos, um quadrado por região, mais escuro onde o valor é maior, com a escala embaixo. Antes não aparecia. Sem mudança, volta ao arquivo como veio (com o desenho das regiões), e o Excel continua mostrando o mapa.

## [0.7.12] - 2026-12-28

### Novo

- **Atalhos do teclado do seu jeito:** Exibir → Atalhos (ou Ctrl+/) lista os comandos, com busca. Clique num deles e aperte as teclas novas; dá para tirar um atalho e voltar ao padrão. A janela avisa quando a combinação já é de outro comando ou de uma macro, ou quando é do navegador.
- Mais de 50 comandos que não tinham atalho podem ganhar um (mesclar, bordas, moeda, inserir linha, gráficos…). As dicas dos botões mostram a tecla em uso.
- Os atalhos ficam guardados no navegador. Quem embute pode passar e guardar por conta própria: opções `atalhos` e `aoMudarAtalhos`, método `definirAtalhos` e a lista `COMANDOS_DE_TECLADO`.
- Alt+= insere a AutoSoma.

### Mudou

- **Abrir e salvar não perde mais o que o U2 não edita.** Voltam ao `.xlsx`: segmentações e linhas do tempo, tabelas dinâmicas com recursos que o U2 não tem, vínculos com outros arquivos, objetos incorporados, controles desconhecidos, conexões e consultas de dados, gráficos de mapa, folhas só de gráfico, imagens de cabeçalho, estilos de tabela próprios, colunas calculadas, filtros por cor e as propriedades do documento. Eles acompanham linhas e colunas inseridas ou excluídas e abas renomeadas.
- **SmartArt continua SmartArt** ao salvar, se não for editado por dentro.
- Figuras dentro de grupos e imagens cortadas ou giradas aparecem como no arquivo.
- Ctrl+S, Ctrl+Shift+S e Ctrl+P no meio da digitação gravam a célula antes; Ctrl+S abria a janela de salvar do navegador.

### Corrigido

- Atalhos em teclados de outros alfabetos (russo, grego…) e com Alt no Mac.
- A lista de atalhos das macros oferecia Ctrl+Shift+S, que é do Salvar como.

## [0.7.11] - 2026-12-28

### Novo

- **Salvar como** (Ctrl+Shift+S) abre uma janela para escolher o nome e o tipo do arquivo, e tem ícone próprio; antes havia dois disquetes iguais.
- No código, `salvarComo(tipo, nome)` aceita o nome do arquivo.

### Mudou

- **Faixa reorganizada:** ícones com cor, todos os grupos na mesma altura e nomes em até duas linhas. Formatação condicional, Formatar como tabela, Estilos de célula e Localizar viraram botões grandes no Início, e o recuo ganhou botões próprios.
- **Desfazer, Refazer, Salvar e Salvar como** ficam ao lado das guias, visíveis em qualquer uma.
- A demonstração abre com uma planilha nova: painel de vendas e um simulador de financiamento com barras de rolagem, equação e gráfico.
- README e página do npm com imagens novas e o que entrou desde a 0.7.0.

## [0.7.10] - 2026-12-28

### Novo

- **Mais 24 idiomas** nas guias, nos botões e nos comandos do dia a dia: francês, alemão, italiano, catalão, holandês, sueco, dinamarquês, norueguês, finlandês, polonês, tcheco, romeno, húngaro, turco, russo, ucraniano, grego, árabe, hebraico, indonésio, vietnamita, japonês, coreano e chinês simplificado. O que falta neles aparece em inglês.
- Em árabe e hebraico, a faixa vai da direita para a esquerda.
- No código: `NOMES_IDIOMAS`, com o código e o nome de cada idioma.

### Mudou

- Trocar o idioma ou o tema mantém a guia aberta.
- Quando as palavras do idioma são compridas demais para a tela, os nomes dos botões são cortados com reticências, em vez de saírem da faixa.
- A guia aberta é anunciada aos leitores de tela.

### Corrigido

- Em inglês e espanhol, ainda apareciam em português: “Descongelar painéis”, os formatos de número, os grupos de fontes, a caixa de nome, os botões da barra de fórmulas e as dicas das abas.

## [0.7.9] - 2026-12-28

### Novo

- Guia **Desenvolvedor**.
- **Macros próprias**: gravar o que você faz (com referências fixas ou relativas), escrever e editar em texto simples, rodar pela lista, por Ctrl+Shift+letra ou por um botão. Têm laço, condição, conta, mensagem e pergunta. Um Ctrl+Z desfaz a macro inteira e Esc para uma que não termina.
- **Botão, controle giratório e barra de rolagem** sobre a planilha, ligados a uma macro ou a uma célula. Segurar repete, arrastar o cursor muda na hora, e tudo se desfaz de uma vez.
- Os controles são lidos e gravados no `.xlsx` como os do Excel; as macros vão junto, numa parte XML do arquivo.
- No código: `gravarMacro`, `pararDeGravar`, `rodarMacro` e `inserirControle`.

### Mudou

- Ao abrir um arquivo com controles, o aviso de perda só aparece se houver algum que o U2 não grava.

## [0.7.8] - 2026-12-28

### Novo

- **Da direita para a esquerda (Exibir):** a coluna A passa para o lado direito, para árabe, hebraico e persa. Cliques, setas, rolagem, seleção, painéis, formas e impressão acompanham. Lido e gravado em `.xlsx`, `.xlsb`, `.xls` e `.ods`.
- Texto em árabe ou hebraico, sem alinhamento escolhido, encosta à direita e é escrito na ordem certa, em qualquer planilha.

### Corrigido

- Os `.xlsb` salvos saíam marcados como "da direita para a esquerda" e sem os cabeçalhos de linha e coluna.
- Texto alinhado à direita que não cabe agora se espalha para as células vazias da esquerda, como no Excel.

## [0.7.7] - 2026-12-28

### Novo

- **WordArt (Inserir):** 10 estilos com degradê, contorno e sombra, e 16 transformações (arcos, círculo, ondas, telhado, triângulo…), com prévia. Os do Excel agora aparecem como são.
- **Equação (Inserir):** frações, raízes, somatórios, integrais, matrizes, letras gregas, por botões ou na notação do LaTeX, com prévia e modelos prontos. Vai e volta como equação do Office.
- **Desenhar (Inserir):** caneta, marca-texto e borracha, com mouse, caneta ou dedo. Cada risco é uma forma livre, que o Excel move e formata.
- Formas livres do Excel (editadas ponto a ponto) aparecem com o contorno certo; antes viravam um retângulo.

### Mudou

- **Formatar forma** foi para dentro do menu Formas; **Nota** e **Comentário** ficam só em Revisão.

## [0.7.6] - 2026-12-28

### Novo

- **Nova janela (Exibir):** a mesma planilha em duas janelas lado a lado, cada uma na sua aba e no seu lugar. O que muda numa aparece na outra, e o desfazer é o mesmo.
- **Modos de exibição (Exibir):** guarda com um nome o zoom, a grade, os cabeçalhos, os painéis congelados, o filtro e as linhas e colunas ocultas. Lidos e gravados no `.xlsx` no formato do Excel; os do arquivo antes se perdiam.
- **Salvar como página da Web (.html):** todas as abas visíveis, com formatos, gráficos e imagens, num arquivo só e sem scripts. Na API, `exportar("html")`.
- **Abre SYLK (.slk):** valores, fórmulas, formatos, larguras, nomes e notas.
- **Senha para modificar:** salva uma cópia que qualquer um lê, mas pede a senha para editar; e respeita a dos arquivos que chegam, também o "somente leitura recomendado".

### Mudou

- O que o U2 ainda não faz saiu do README e está todo em `docs/PARIDADE.md`.

### Corrigido

- Formas ocultas não saem mais na impressão.
- Gráficos de outra aba, na impressão, usavam a aba aberta para achar os dados.
- Referências R1C1 de linhas e colunas inteiras (`C1:C3`) nos arquivos HTML e XML 2003.

## [0.7.5] - 2026-12-28

### Novo

- **Layout → Fontes:** 13 pares de fontes do tema; os textos que usam a fonte do tema mudam juntos.
- **Plano de fundo da aba:** uma imagem repetida atrás das células, lida e gravada no `.xlsx` (não sai na impressão, como no Excel).
- **Painel de seleção e alinhar:** lista os gráficos, imagens e formas para marcar, renomear, ocultar e escrever o texto alternativo; alinha e distribui os marcados. Ctrl + clique marca também gráficos e imagens. Nome, texto alternativo e oculto vão e voltam no arquivo.
- **Proteger pasta:** a proteção da estrutura (criar, renomear, mover, ocultar e excluir abas) agora vale na tela, com senha.
- **Intervalos editáveis:** células que continuam livres na planilha protegida, com ou sem senha. Os do arquivo agora são mantidos.
- **Painel de comentários:** todas as notas e conversas da pasta, com anterior, próximo, responder, resolver e excluir.
- **Ortografia e sinônimos:** acha erros comuns e palavras repetidas em português, inglês e espanhol, e troca numa célula ou em todas. São listas pequenas; a opção `dicionario` liga um dicionário completo do seu sistema.
- **Acessibilidade e estatísticas:** aponta imagem sem texto alternativo, pouco contraste, mesclagens e outros problemas, e leva até cada um; conta células, fórmulas, tabelas e gráficos da aba e da pasta.

### Mudou

- Os botões de Layout foram reagrupados para caber em 1200 px.

## [0.7.4] - 2026-12-28

### Novo

- **Caixa de seleção na célula** (Inserir → Caixa de seleção): marca com um clique, com o toque ou com Espaço, e vale VERDADEIRO ou FALSO nas fórmulas. Vai e volta no `.xlsx` no formato do Excel 365.
- **Segmentação de tabela:** o painel de botões, que só existia na tabela dinâmica, agora filtra também as tabelas comuns. O filtro vai no arquivo; o painel é do U2.
- **Símbolo:** moedas, matemática, letras gregas, setas, marcas e letras com acento, no ponto em que você está digitando.
- **Ícones:** 52 desenhos prontos, na cor que você escolher. Entram como imagem.

### Mudou

- Os botões de Inserir foram reagrupados para tudo caber em 1200 px; Gráfico dinâmico ficou junto dos gráficos.

## [0.7.3] - 2026-12-28

### Novo

- **Cenários** (Dados → Hipóteses): guarda conjuntos de valores com nome, troca de um para outro e monta um resumo com uma coluna por cenário. Vão e voltam no `.xlsx`.
- **Tabela de dados** com uma ou duas entradas: mostra o resultado de uma fórmula para vários valores e se refaz sozinha. Vai e volta no `.xlsx` como a do Excel.
- **Planilha de previsão:** continua uma série de datas e valores, acha a sazonalidade e mostra a faixa de confiança, com gráfico.
- **Solver** (Dados → Análise): maior, menor ou um valor certo, com restrições (≤, ≥, =, inteiro, binário). Em problema linear, a solução é a melhor que existe; nos outros, é uma boa solução, e a janela diz isso.
- **Análise de dados:** estatística descritiva, correlação, covariância, regressão, anova de um fator, testes t e F, média móvel, suavização, ordem e percentil, amostragem e números aleatórios. Contas conferidas com o SciPy.

## [0.7.2] - 2026-12-28

### Novo

- **Início → Formatar:** sublinhado duplo, sobrescrito e subscrito (vão e voltam em `.xlsx`, `.xlsb`, `.xls` e `.ods`) e **cor da aba**, que também está no menu da guia (vai no `.xlsx`).
- **Avaliar fórmula** (Fórmulas → Verificar): resolve a conta uma parte de cada vez, com a próxima parte sublinhada.
- **Janela de inspeção:** acompanha o valor de células de qualquer aba enquanto você trabalha. Clicar no endereço leva até a célula. A lista vale enquanto o arquivo está aberto.

### Mudou

- **A faixa se ajusta à largura da tela**, como no Excel: quando não cabe, os botões ficam pequenos, em colunas. Em Inserir, Dados e Layout era preciso rolar para achar os últimos.
- Nomes e setas de precedentes ficam só em Fórmulas; proteger planilha e bloquear célula, só em Revisão (antes se repetiam em Dados e Layout). Ações, bolhas e radar foram para Inserir → Mais.

## [0.7.1] - 2026-12-28

### Novo

- **Dividir a janela** (Exibir → Dividir janela) em 2 ou 4 painéis que rolam separados. A barra se arrasta, dois cliques nela juntam de novo, F6 passa de um painel para o outro e Ctrl+Z desfaz. Abre e grava no `.xlsx`; nos outros formatos a divisão não vai para o arquivo.
- **Gráficos do Excel 2016 em diante** (histograma, Pareto, caixa, treemap, explosão solar, funil e cascata) agora aparecem ao abrir um `.xlsx`. Antes ficavam de fora, com um aviso. Sem mudança, voltam ao arquivo no formato do Excel; mudados aqui, vão como o gráfico comum mais parecido. O gráfico de mapa ainda não abre.

## [0.7.0] - 2026-12-28

### Novo

- **Dados:** Atingir meta, Filtro avançado (no local ou copiando), Consolidar (por rótulos ou por posição) e Circular dados inválidos.
- **Fórmulas:** janela Inserir função (`fx`, Shift+F3) com busca, categorias e explicação; Mostrar fórmulas (Ctrl+`); Verificação de erros; cálculo manual com F9 (vai no `.xlsx`); Criar nomes da seleção.
- **Início:** inserir e excluir células empurrando as outras, Série, Ir para especial, Mesclar através e Gerenciar regras da formatação condicional.
- **Gráficos:** rosca, ações, histograma, Pareto, caixa, treemap, explosão solar e funil; Gráficos recomendados, com miniaturas; e **gráfico dinâmico**, que muda junto com a tabela dinâmica.
- **Exibir e Layout:** Quebras de página (com o número de cada uma), Zoom na seleção, Congelar linha de cima e Congelar primeira coluna.
- Tudo em português, inglês e espanhol.

Histograma, Pareto, caixa, treemap, explosão solar e funil vão para o `.xlsx` como o gráfico comum mais parecido, com os números do momento (rosca e ações vão no formato do Excel). O U2 reabre o tipo original.

### Corrigido

- **Gráficos não acompanhavam** linhas e colunas inseridas ou excluídas: continuavam apontando para as células de antes.
- **Impressão de planilha larga:** as colunas que não cabem no papel vão para as páginas seguintes, e os gráficos saem na página deles.
- Ao digitar na célula, a barra de fórmulas mostra o texto, e o campo cresce com ele.
- Gráfico de rosca do Excel abria como pizza.
- O servidor MCP informava a versão antiga.

## [0.6.0] - 2026-12-28

### Novo

- **`.xls` com senha para abrir** (Excel 95 a 2003: RC4, CryptoAPI e XOR). Arquivos que o Excel cifra sozinho (só a estrutura protegida) abrem sem perguntar, em qualquer formato.
- **`.xls` do Excel 5/95 com as fórmulas** e os nomes definidos, e não só o resultado.
- **Minigráficos acompanham** copiar, recortar, colar (também transposto) e preencher; os dados andam junto, como numa fórmula.
- **`PIVOTBY` com subtotais** por nível nas linhas e nas colunas, e ordem pelos valores.
- **Forma dentro de um grupo:** com o grupo selecionado, outro clique escolhe só ela, para escrever, formatar ou excluir sem desagrupar.
- **Sombra e brilho** das formas aparecem na tela e na impressão.
- **SmartArt aparece** e continua no arquivo salvo, como um grupo de formas (antes sumia ao salvar).

### Corrigido

- README refeito, com fotos atuais e a lista do que ainda falta.
- **Exibir → Idioma** aparecia sem ícone; ganhou um globo, e o menu marca o idioma em uso.
- As formas de um grupo apareciam todas empilhadas no canto dele, na tela e na impressão; agora cada uma fica no seu lugar e acompanha o grupo ao arrastar.

## [0.5.0] - 2026-12-26

### Novo

- **Assistente de IA** no Início e num painel à direita, como o Copilot do Excel 365. Só aparece com a opção `assistente` (servidor compatível com a API da OpenAI). Lê sozinho e pede **Fazer** / **Não fazer** antes de cada mudança; pedido de até 255 caracteres; Parar, Esc e Ctrl+Z.
- **Servidor MCP** (`u2-sheet mcp`) e **linha de comando** (`u2-sheet abas | ler | escrever | converter`); `SessaoPlanilha` e `viewer.sessao()` para automatizar sem tela.
- **Agrupar e desagrupar formas:** Ctrl+clique para marcar várias, botão direito → Agrupar. O grupo se seleciona, move, redimensiona, duplica, ordena e exclui como uma peça só; Desagrupar devolve as formas no mesmo lugar. Grupos vindos do Excel (inclusive grupo dentro de grupo) aparecem e funcionam igual.
- **Imagem dentro da célula** (Inserir → Colocar na célula), como no Excel 365: lê e grava o formato do Excel (valores ricos), cabe na célula sem distorcer, Ctrl+Z desfaz.
- **Salvar com senha para abrir** (Revisão → Criptografar com senha; `u2-sheet … --nova-senha`; `salvar` com `senha` no MCP): AES-256 e SHA-512, como o Excel 365, conferido com uma ferramenta independente (msoffcrypto-tool).
- **Tabela dinâmica:** campo calculado (`=Valor/Qtd`, sobre as somas, como no Excel), recolher e expandir grupos (dois cliques no rótulo), e segmentação de dados (painel com um botão por valor). Tudo com Ctrl+Z e guardado no arquivo.
- **Salvar como .xls e .xlsb** (Início → Salvar como; `u2-sheet` e MCP pela extensão), com aviso do que o formato não guarda. Conferidos com leitores independentes (xlrd e pyxlsb).
- **Corrigido:** no .xls, as cores personalizadas (paleta do arquivo) saíam erradas, porque a paleta vem depois das fontes e estilos; e um registro de paleta curto impedia abrir o arquivo.
- **501 funções** (eram 228): estatística completa (distribuições normal, t, qui-quadrado, F, binomial, Poisson, gama, beta… com inversas e testes), engenharia (bases, bits, números complexos, Bessel, CONVERTER), banco de dados (BDSOMA…), títulos (PREÇO, LUCRO, DURAÇÃO, cupons), financeiras (XTIR, MTIR, BD, BDD…), datas (DIAS360, FRAÇÃOANO, .INTL), texto (regex), informação. Resultados conferidos com os exemplos da documentação do Excel.
- **MCP e assistente** ganham os comandos da faixa: formatar, classificar, mesclar, larguras, congelar, renomear aba, tabela, lista suspensa e realçar.
- **Idiomas:** interface em inglês e espanhol (opção `idioma`, Exibir → Idioma ou `definirIdioma`), região espanhola `ES_ES` e uns 200 nomes de funções em espanhol (`SUMA`, `BUSCARV`, `SI.ERROR`…).
- **Colar especial pelo teclado:** Ctrl+Alt+V (com transpor, ignorar em branco e somar, subtrair, multiplicar ou dividir) e Ctrl+Shift+V (só valores).
- **.ods** grava também escalas de cor, barras de dados e conjuntos de ícones.
- **Macros intactas:** o VBA de um `.xlsm` volta igual ao salvar (com assinatura), e o arquivo sai como `.xlsm`. O U2 nunca executa macros.
- **Histórico de versões** (opção `versoes`): cópias automáticas e ao salvar, Revisão → Histórico de versões para voltar; no navegador ou num armazém próprio.
- **Edição em tempo real** (opção `colaboracao`): as mudanças e a célula de cada pessoa aparecem para os outros; `CanalNavegador` liga guias, e um canal próprio liga computadores.
- **Layout → Cores:** troca o tema de cores do documento (9 temas); as células, regras condicionais e formas com cor do tema acompanham.
- **.xlsb e .xls** passam a abrir validação de dados e formatação condicional (por valor e por fórmula); o .xlsb também as tabelas.
- **.ods** passa a gravar validação, formatação condicional, filtros, tabelas, imagens e links.
- **Tabelas dinâmicas do Excel e do LibreOffice abrem como dinâmicas do U2** (editar, atualizar), e não só com os valores: linhas, colunas, soma/contagem/média/máx./mín., %, filtros, subtotais, ordem pelo valor, campo calculado e datas por ano, trimestre ou mês. Se a aba tiver outras coisas além da dinâmica, ficam só os valores (atualizar apagaria o resto).
- **Tabela dinâmica de verdade no .xlsx** passa a incluir ordem pelo valor, campo calculado, filtro em campo das linhas ou colunas e datas por ano, trimestre ou mês.
- **Tabela dinâmica de verdade no .xlsx:** quem abre no Excel ou no LibreOffice encontra uma tabela dinâmica (não só células), quando ela usa linhas, colunas, soma, contagem, média, máximo, mínimo, % e subtotais. Conferida no LibreOffice (mesmos números do U2). As com filtro, datas agrupadas, campo calculado, valores distintos ou ordem pelo valor continuam indo como células, como antes.
- **.xlsb** passa a abrir escalas de cor, barras de dados e conjuntos de ícones.
- **.xls** passa a abrir **gráficos** (colunas, barras, linhas, área, pizza, dispersão, bolhas, radar e combinação), conferido com `.xls` gravado pelo LibreOffice.
- **.ods** passa a gravar **gráficos** (colunas, barras, linhas, área, pizza, dispersão, radar e combinação), com as cores do Office; conferido abrindo no LibreOffice.
- **Corrigido:** no .xls, a aba parava de ser lida no primeiro gráfico; o que vinha depois (mesclagens, formatação condicional, validação, painéis) se perdia.
- **Corrigido:** no .ods, funções mais novas (DESVPAD.A, SES, PROCX, CLASSIFICAR, FILTRO, ÚNICO, SEQUÊNCIA, UNIRTEXTO, MÁXIMOSES, DIST.NORM.N…) davam #NOME? no LibreOffice; agora saem com o nome que ele entende (`COM.MICROSOFT.…`, `LEGACY.…`). As sem equivalente (LET, LAMBDA, regex…) saem só com o valor.
- **Abre .xls do Excel 5 e 95** (BIFF5): textos com acento (página de código), números, formatos, fontes, cores, bordas, larguras. As fórmulas vêm com o resultado salvo.

## [0.4.0] - 2026-12-25

### Novo

- **Preenchimento relâmpago** (Ctrl+E ou Dados → Relâmpago).
- **Subtotal** (Dados → Subtotal): totais por grupo e total geral com `SUBTOTAL`, num passo só de desfazer.
- **Montar a fórmula clicando nas células**, com as referências coloridas na grade.
- `LAMBDA` com parâmetro opcional (`[b]`) e `ÉOMITIDO`; `A1#` e `@` digitados; `AGRUPARPOR` (`GROUPBY`) e `PIVOTBY` (com várias colunas de valores e vários níveis de coluna).
- Guias **Fórmulas** e **Revisão** na faixa; **teclas de acesso** (Alt ou F10) em todas as guias.
- **Girar formas:** arrastando a bolinha acima da forma (Shift: de 15 em 15°), 90° pelo menu ou qualquer ângulo no diálogo "Formatar forma".

### Corrigido

- Subtotal de uma coluna de datas mostra "Total 15/03/2023", não o número da data; o relâmpago lê datas e números como aparecem na célula.
- `SUBTOTAL` contava outros `SUBTOTAL` do intervalo e as linhas escondidas pelo filtro.

## [0.3.0] - 2026-12-23

### Novo

- **`LET` e `LAMBDA`**, com `MAP`, `REDUCE`, `SCAN`, `BYROW`, `BYCOL` e `MAKEARRAY`; nome definido com `LAMBDA` usado como função, inclusive recursiva.
- **Qualquer fórmula digitada se espalha** se der uma matriz (`=A1:A9*2`), não só as que começam por certas funções. A fórmula comum de um arquivo antigo dá o valor da própria linha ou coluna, como no Excel.
- **Matriz dentro de funções de um valor:** `=SOMARPRODUTO(NÚM.CARACT(A1:A9))`, `=SOMA(MAIOR(A1:A9;{1\2\3}))`, `=SOMA(SE(A1:A9>1;B1:B9))`. Antes só a primeira célula contava.
- `EXPAND`, `WRAPROWS`, `WRAPCOLS` e `RANDARRAY`; `PROCX` devolve a linha inteira; `LIN()` e `COL()` sem argumento; `LIN` de um intervalo; `LINS` e `COLS` de uma matriz calculada.
- **Matrizes dinâmicas no `.xlsx`** saem com os metadados do Excel 365 (antes saíam como Ctrl+Shift+Enter).
- **Formas e caixas de texto:** criar (17 figuras e linhas com seta), escrever, mover, redimensionar, formatar, duplicar, ordenar e apagar, inclusive as que vieram do Excel, sem perder sombra e efeitos. Saem na impressão.
- **Minigráficos:** criar, editar e limpar (linha, colunas, ganhos/perdas; ponto alto, baixo, primeiro, último e negativos; eixo; mesma escala). Saem na impressão.
- **Celular:** em tela estreita, faixa de uma linha com painel "Mais comandos", menus que sobem de baixo, diálogos na largura toda, botões de 44 px e campos sem o zoom do iOS; alças para ajustar a seleção, barra de ações, menu ao segurar o dedo (aba, cabeçalho de linha ou coluna, gráfico, imagem e forma), e a célula em edição fica acima do teclado. Opção `compacto` (`"auto"`, `true` ou `false`).
- Botão direito num gráfico ou imagem abre o menu dele.
- **Tabela dinâmica completa:** vários campos nas linhas e nas colunas, vários valores, % do total, da linha ou da coluna, valores distintos, datas por ano, trimestre ou mês, filtros, subtotais e ordem pelo valor. Dá para editar depois de criada, e a definição volta ao reabrir o `.xlsx` no U2.
- **Senha bem mais rápida:** proteger uma planilha, conferir a senha e abrir arquivos criptografados com SHA-512 (cerca de 12 vezes no teste de proteção).

### Corrigido

- Clicar no cabeçalho de uma coluna ou linha rolava a tela até o fim da planilha; arrastar pelos cabeçalhos perdia as colunas inteiras; e uma célula mesclada fazia a seleção pegar as colunas vizinhas.
- Célula mesclada que rolava para baixo das linhas ou colunas congeladas pintava por cima delas.
- Forma do Excel sem contorno aparecia também sem preenchimento; as linhas apareciam sem a ponta de seta; quebra de linha dentro do parágrafo sumia.
- Minigráfico do arquivo: ponto alto, baixo, primeiro e último, eixo, limites fixos e célula vazia (zero, buraco ou ligada) agora são respeitados.
- Caixa aberta pela faixa perdia o teclado para a grade.
- Renomear a aba de origem, ou inserir linhas e colunas nela, fazia a tabela dinâmica parar de atualizar ou ler o lugar errado.
- A contagem da tabela dinâmica incluía células vazias.
- O pacote listava a si mesmo como dependência (`u2-sheet` dentro de `u2-sheet`), e instalava uma cópia à toa.
- `ÉNÚM` e `ÉTEXTO`, como a tela mostra, não eram aceitos de volta: editar a célula estragava a fórmula.
- `#SPILL!` não sumia ao liberar o caminho.
- Um resultado espalhado que lê outro assenta na mesma edição.
- Mudar o formato de uma matriz ou de células espalhadas perdia o tipo da fórmula.
- Fórmula matricial de uma célula só (`{=MÁXIMO(SE(...))}`) virava fórmula comum ao salvar.
- Em inglês, a barra mostrava o prefixo do arquivo (`_xlfn.XLOOKUP`).
- Função que o U2 não conhece perdia o prefixo `_xlfn.` quando a fórmula era reescrita.

## [0.2.0] - 2026-12-22

### Novo

- **Formatos:** abre `.xlsb` (pasta de trabalho binária do Excel, com valores, estilos, mesclagens, tamanhos, ocultos, painéis, links, imagens e gráficos; fórmulas simples lidas como fórmula; as com nomes ou matrizes literais, só com o resultado salvo), `.xls` (Excel 97–2003, com as fórmulas simples lidas como fórmula), `.ods`, `.csv`/`.tsv`/`.txt`, HTML com tabela e Planilha XML 2003, além de `.xlsx`/`.xlsm`. O formato é descoberto pelo conteúdo. CSV e TSV são salvos de volta como CSV e TSV.
- **Validação de dados:** lista (com seta ▼ e Alt+↓), número, data, hora, tamanho do texto e fórmula; mensagens de entrada e de erro.
- **Tabelas** (Ctrl+T): estilos do Excel, linhas em faixas, linha de totais, filtro; gravadas como tabelas de verdade.
- **Notas e links:** notas com balão e triângulo, links externos e internos (com bloqueio de `javascript:`, `file:` e `data:`); acompanham a linha ao classificar.
- **Abas ocultas** (ocultar e reexibir); continuam no arquivo.
- **Recuo e orientação do texto:** aumentar e diminuir recuo; texto inclinado (±45°), girado (±90°) e empilhado; a linha cresce para o texto inclinado caber. Lido e gravado no `.xlsx` e lido no `.xlsb`; na impressão saem o recuo, o texto de lado e o empilhado.
- **Colar com fórmulas e formatos** dentro da planilha, **colar especial** (valores, fórmulas, formatos) e **menu de botão direito** nas células.
- **Cabeçalho e rodapé de impressão** (guia Layout): esquerda, centro e direita, com número da página, total, data, aba e arquivo, e opção de primeira página e páginas pares diferentes; lidos e gravados no `.xlsx`.
- **Nomes definidos:** `=SOMA(Vendas)`; criados pela caixa de nome ou pelo **gerenciador de nomes** (Ctrl+F3: lista, cria, renomeia atualizando as fórmulas, troca a referência e exclui), globais ou de uma aba, lidos e gravados no `.xlsx`, acompanham inserir/excluir e renomear aba; também lidos do `.xls` e do `.xlsb`.
- **Matrizes dinâmicas:** `CLASSIFICAR`, `FILTRAR`, `ÚNICO`, `SEQUÊNCIA` e `TRANSPOR` espalham o resultado nas células de baixo e da direita; `#SPILL!` quando uma célula ocupada atrapalha; gravadas no `.xlsx` como fórmula de matriz e lidas de volta.
- **Estilos de célula** (Início → Formatar → Estilos de célula…): Bom, Ruim, Neutro, Entrada, Saída, Cálculo, Nota, Títulos, Total, Moeda e outros, desfazíveis; aplicam o formato direto na seleção (não criam estilo com nome no arquivo).
- **54 funções novas:** `PERCENTIL`, `QUARTIL`, `ORDEM.EQ/MÉD`, `MODO`, `CORREL`, `INCLINAÇÃO`, `INTERCEPÇÃO`, `RQUAD`, `PREVISÃO`, `COVARIAÇÃO`, médias geométrica e harmônica, `DESV.MÉDIO`, `DESVQ`, `COMBIN`, `PERMUT`, hiperbólicas, `IPGTO`, `PPGTO`, `DPD`, `SDA`, `EFETIVA`, `NOMINAL`, `CORRESPX`, `DEF.NÚM.DEC`, `MATRIZ.MULT`, `CLASSIFICARPOR`, `PEGAR`, `DESCARTAR`, `ESCOLHERCOLS/LINS`, `EMPILHARH/V`, `PARACOL`, `PARALIN`, `DIVIDIRTEXTO`. As de matriz espalham o resultado.
- **Correção:** `CLASSIFICAR` e `FILTRAR` (e as funções novas de 2010 em diante) agora vão para o `.xlsx` com o prefixo `_xlfn.` que o Excel exige; sem ele o Excel mostrava `#NOME?`.
- **.xls:** lê links (externos, internos, e-mail, com dica) e imagens PNG/JPEG com a posição entre células. Gráficos do `.xls` ainda não.
- **`DESLOC` (OFFSET) e `INDIRETO` (INDIRECT):** recalculam sempre que algo muda; `#REF!` para fora da planilha ou texto que não é referência.
- **Margens e papel** (guia Layout): margens em centímetros (Normal, Larga, Estreita ou personalizadas) e tamanho do papel (A4, A3, A5, Carta, Legal); a impressão e o ajuste à largura usam o papel escolhido; lido e gravado no `.xlsx`.
- **Agrupar linhas e colunas** (guia Dados → Agrupar, Desagrupar, Nível): até 7 níveis, quadradinho de + e − no cabeçalho do resumo do grupo para recolher e expandir, desfazível; acompanha inserir e excluir linhas; lido e gravado no `.xlsx` (`outlineLevel`, `collapsed`).
- **Duplicar aba** (menu da aba): fórmulas, gráficos e tabelas da cópia ficam independentes da original.
- **Foco na grade** depois de escolher uma aba (Ctrl+Z e as setas funcionam logo em seguida).
- **Mover abas** arrastando ou pelo menu da aba; desfazível.
- **Classificação personalizada** com até 3 critérios.
- **Fórmulas:** de ~90 para 155 funções (data, estatística, financeiras, texto, informação); constantes de matriz (`{1,2;3,4}`); referências de tabela (`Tabela1[Coluna]`, `[@Coluna]`); prefixo `_xlfn.` do Excel; fórmulas compartilhadas.
- **Impressão e PDF** (Ctrl+P): estilos, mesclagens, tabelas, condicional, gráficos e imagens; orientação, ajustar à largura, área de impressão e linhas repetidas, lidas e gravadas no `.xlsx`.
- **Salvar sem perder o que o U2 não edita:** ao gravar o `.xlsx`, continuam no arquivo o texto com partes formatadas na mesma célula, a proteção (da aba, da pasta e das células), a cor da aba, os minigráficos (sparklines), as formas e caixas de texto, as quebras de página, a escala e as opções de impressão, o tema, o formato de linhas e colunas inteiras e o de células vazias. Acompanham inserir e excluir linhas e colunas e renomear, duplicar e excluir abas.
- **Aviso do que não será gravado:** se o arquivo tem algo que se perderia ao salvar (tabela dinâmica, macros, segmentação de dados…), um aviso aparece ao editar; na API, `naoGravados`.
- **Filtro por condição** ("maior que", "contém", 10 primeiros, acima da média, por mês…) vindo do arquivo é lido, reaplicado e gravado. Pela seta do filtro dá para criar uma condição (igual, maior, contém, acima da média…).
- **Validação que olha outra aba** (o formato novo do Excel) é lida.
- **Alternar entre ver e editar** sem recriar a planilha: `definirEditavel(sim)` e `definirFaixa(sim)` mantêm a seleção, a rolagem e o Ctrl+Z; `editavel` diz como está; `rotuloSalvar` troca o texto do botão de salvar.
- **Minigráficos (sparklines)** do arquivo aparecem nas células: linha, colunas e ganhos/perdas.
- **Impressão respeita as quebras de página** do arquivo (de linha e de coluna).
- **Auditoria de fórmulas:** setas de precedentes e dependentes (guia Dados).
- **Fórmulas matriciais** com Ctrl+Shift+Enter, lidas e gravadas no `.xlsx`.
- **Estilos de célula com nome:** "Bom", "Título 1"… são gravados com o nome no `.xlsx` e lidos de volta.
- **Formas e caixas de texto** do arquivo aparecem na tela.
- **Proteger planilha:** impede editar as células bloqueadas, com senha compatível com o Excel; Bloquear célula libera as que podem ser editadas.
- **Várias seleções** com Ctrl + clique: formatar e limpar valem em todas as faixas.
- **Colar alarga a coluna** que ainda está na largura padrão, para caber o texto.
- **Gráficos de combinação, radar, bolhas e cascata.**
- **Editar gráfico:** título, tipo, legenda, séries, cores e limites do eixo (dois cliques no gráfico).
- **Abrir arquivo com senha** (`.xlsx` criptografado do Office 2007 em diante); na API, `lerArquivoComSenha`.
- **Salvar em `.ods`**: o arquivo aberto como `.ods` é salvo como `.ods`; na API, `exportar("ods")` e `escreverOds`.
- **Comentários em conversa** (Excel 365): lidos, mostrados com as respostas, respondidos e gravados.
- **Quebras de página pela tela** (Layout → Quebras), tracejadas na grade.
- **Estilos de célula próprios:** Novo estilo de célula… guarda o formato com um nome.
- **Tabela dinâmica** (versão simples): linhas, colunas e um valor resumido, numa aba nova; Dados → Atualizar.
- **Remover duplicados** e **Texto para colunas** na guia Dados.
- **Ctrl+Z também para** largura de coluna, altura de linha, ajuste ao conteúdo e congelar painéis.
- **Celular:** toque, rolar, segurar e arrastar para selecionar, pinça para o zoom.
- **Leitor de tela:** anúncio da célula ativa.
- **Faixa de ferramentas** com as guias Início, Inserir, Dados, Layout e Exibir.
- **Gráficos** (colunas, barras, linhas, áreas, pizza e dispersão), **imagens** e **formatação condicional** (regras, escalas, barras, ícones).
- **Fontes:** equivalentes gratuitas das fontes do Office e, com permissão, as fontes do computador.
- **Tema escuro** e tela de carregamento personalizável.
- **Desempenho:** recálculo só do que depende da célula editada (edição em 100 mil linhas: de ~460 ms para ~5 ms); leitura de arquivos grandes em Worker (a página não trava); limite de células de 500 mil para 2 milhões.

### Corrigido

- Células seguintes de uma fórmula compartilhada do Excel perdiam a fórmula.
- Arquivos com mais de 500 mil células eram cortados sem aviso; agora aparece um aviso.
- `CHAR(128)` e CSVs em Windows-1252 saíam errados no intervalo 128–159.
- Lista de validação vinda de um intervalo (`=$A$1:$A$5`) era recusada.
- Salvar apagava os dados das abas ocultas.
- Arquivos com datas contadas a partir de 1904 (Excel antigo do Mac) mostravam as datas quatro anos antes.
- Barras de dados, ícones e o triângulo das notas de linhas ocultas deixavam um risco na linha vizinha.
- Salvar com um texto ainda aberto na barra de fórmulas deixava esse texto de fora.
- Na cópia de uma aba com tabela filtrada, o filtro apontava para a tabela original.

## [0.1.0]

Primeira versão: visualizador de `.xlsx` em canvas, edição básica, fórmulas, gráficos, salvar `.xlsx`.

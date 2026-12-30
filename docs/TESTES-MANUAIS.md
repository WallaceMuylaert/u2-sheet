# Testes manuais pendentes

O que os testes automáticos não cobrem: Excel de verdade, servidor de IA de verdade, outros navegadores e celular.
Marque `[x]` ao conferir e anote o que deu errado logo abaixo do item.

Para abrir o demo: `npx vite demo --port 5199`, e depois `http://localhost:5199/`.
Com o assistente: `http://localhost:5199/?ia=http://servidor:8000`.

## 1. Arquivos gravados pelo U2 abertos no Excel 365

- [ ] Fórmulas novas: `=LAMBDA(a;[b];SE(ÉOMITIDO(b);a;a+b))(2)`, `=SOMA(F1#)`, `=@A1:A9`, `=AGRUPARPOR(...)`, `=PIVOTBY(...)` com várias colunas de valores e dois níveis de coluna. Salvar em .xlsx e abrir no Excel: mesmo resultado, sem "reparar arquivo".
- [ ] Dados → Subtotal: salvar e abrir no Excel. Os totais por grupo e o geral batem; o geral não soma em dobro.
- [ ] Forma girada (pela bolinha, pelo menu 90° e pelo diálogo, ex.: 30°): no Excel, o mesmo ângulo.
- [ ] Arquivo do Excel com **formas agrupadas** (e grupo dentro de grupo): no U2 aparecem no lugar certo; salvar no U2 e reabrir no Excel: o grupo continua igual.
- [ ] Arquivo do Excel com matriz dinâmica + LAMBDA gravado pelo U2 (pendência antiga).
- [ ] **Senha:** Revisão → Criptografar com senha; abrir no Excel 365 com a senha certa (abre) e a errada (recusa). Também um arquivo grande (mais de 7 MB).
- [ ] **Imagem na célula:** inserir no U2, salvar e abrir no Excel (a imagem está na célula, não flutuando); e o contrário: arquivo do Excel com "Colocar na célula" aberto no U2.
- [ ] **Grupos:** agrupar no U2, salvar e abrir no Excel (é um grupo só, as partes no lugar); desagrupar no Excel.
- [ ] **.xls com senha:** abrir um .xls salvo com senha pelo Excel (97–2003): pede a senha, recusa a errada, abre com a certa. Um só com a estrutura protegida abre sem perguntar.
- [ ] **SmartArt:** abrir um .xlsx do Excel com SmartArt: aparece no lugar, com textos e cores; salvar no U2 e reabrir no Excel: está lá como grupo de formas, sem "reparar arquivo".
- [ ] **Minigráficos copiados e preenchidos** no U2: no Excel, cada um lê a linha dele.
- [ ] **Forma dentro de grupo:** formatar uma no U2 e abrir no Excel: o grupo continua inteiro, só ela muda.
- [ ] **Excel 95:** abrir um .xls salvo pelo Excel 95 (ou "Pasta de trabalho do Microsoft Excel 5.0/95" num Excel novo): acentos, números, datas, cores, bordas e fórmulas.

- [x] **.ods no LibreOffice:** validação, formatação condicional, filtro, tabela, imagem, link, funções novas e os 8 tipos de gráfico conferidos no LibreOffice 25.8 (26/12/2026). Falta conferir num Calc instalado de verdade, com a tela.
- [ ] **.xls e .xlsb reais do Excel** com formatação condicional, validação e tabelas e **gráficos no .xls** (os gráficos já foram conferidos com .xls gravado pelo LibreOffice; o resto, só arquivos montados pela especificação).

## 2. Edição na tela

- [ ] Ctrl+E (relâmpago) com nomes, e-mails, datas e números formatados (R$, %, datas).
- [ ] Montar fórmula clicando: arrastar um intervalo, clicar em outra aba no meio da fórmula, usar a barra de fórmula em vez da célula.
- [ ] Alt e F10: letras das guias e dos botões em todas as guias; Esc volta; clicar fora some.
- [ ] Girar forma pela bolinha com zoom de 50% e de 200%; com Shift (15 em 15°); Ctrl+Z.
- [ ] Guias Fórmulas e Revisão: cada botão faz o que diz.

- [ ] **Tabela dinâmica no Excel (a mais importante):** no U2, fazer dinâmicas com (1) linhas, colunas e dois valores com % do total; (2) ordem do maior para o menor; (3) um campo calculado, ex.: `=Valor*0,5`; (4) datas agrupadas por ano, por trimestre e por mês; (5) um filtro escondendo um item das linhas. Salvar como .xlsx e abrir no Excel: abre sem "reparar arquivo", aparece a lista de campos e os números batem com o U2. O campo calculado não dá para conferir no LibreOffice (ele não tem).
- [ ] **Dinâmica feita no Excel aberta no U2:** criar no Excel uma dinâmica numa aba nova (com filtro, ordem e datas por ano) e abrir no U2: aparece como dinâmica (dá para editar e atualizar) e os números batem.
- Coisas do LibreOffice (não do U2): uma coluna chamada exatamente "Data" se confunde com o campo Valores dele; e várias dinâmicas da mesma origem com agrupamentos de data diferentes ficam todas com o mesmo agrupamento.
- [ ] **.xlsb do Excel com escalas de cor, barras e ícones:** abrir e ver as cores, barras e ícones iguais aos do Excel.
- [ ] **Tabela dinâmica:** campo calculado com nome que tem espaço e acento; recolher/expandir com três campos nas linhas; segmentação com muitos valores (rolagem do painel) e em tema escuro; salvar, fechar e reabrir: tudo volta.

### Novidades da 0.7.12 no Excel de verdade

- [ ] Abrir no U2 um arquivo com segmentação, linha do tempo, tabela dinâmica com desvio padrão, vínculo com outro arquivo, objeto do Word incorporado e consulta de dados; mudar uma célula e salvar: o Excel abre **sem pedir reparo** e tudo continua funcionando.
- [ ] O mesmo com um SmartArt: ele continua editável como SmartArt.
- [ ] O mesmo com uma folha só de gráfico e um gráfico de mapa.
- [ ] Inserir uma linha acima da tabela com segmentação e salvar: a segmentação ainda filtra a tabela.

### Novidades da 0.7.9 no Excel de verdade

- [ ] Abrir no Excel um `.xlsx` com botão, controle giratório e barra de rolagem feitos no U2: aparecem no lugar certo, o giratório e a barra mudam a célula ligada, e uma nota na mesma aba continua lá.
- [ ] Salvar esse arquivo no Excel e reabrir no U2: os controles e as macros do U2 continuam.
- [ ] Abrir no U2 um arquivo com esses três controles feitos no Excel e conferir posição, limites e célula ligada.

### Novidades da 0.7.8 no Excel de verdade

- [ ] Planilha da direita para a esquerda: salvar em `.xlsx` com bordas e alinhamentos diferentes de cada lado e comparar com o Excel.
- [ ] Um `.xlsb` salvo pelo U2: abrir no Excel e conferir que os cabeçalhos aparecem.

### Novidades da 0.7.7 no Excel de verdade

- [ ] WordArt de cada estilo, com arco e com onda: salvar em `.xlsx` e comparar com o Excel.
- [ ] Equação (Bhaskara e uma matriz): abrir no Excel, conferir que é editável como equação, mudar e abrir de novo no U2.
- [ ] Desenho à mão feito com caneta e com o dedo num celular ou tablet.

### Novidades da 0.7.6 no Excel de verdade

- [ ] Modos de exibição: criar dois no U2, salvar em `.xlsx` e mostrar cada um no Excel (Exibição → Modos de Exibição Personalizados); e o contrário.
- [ ] Senha para modificar: salvar no U2 e abrir no Excel com e sem a senha; e o contrário.
- [ ] Um `.slk` salvo pelo Excel.

### Novidades da 0.7.5 no Excel de verdade

- [ ] Plano de fundo, texto alternativo e objeto oculto: salvar em `.xlsx` e conferir no Excel.
- [ ] Proteger pasta com senha no U2 e desproteger no Excel, e o contrário.
- [ ] Intervalos editáveis com e sem senha: conferir em Revisão → Permitir a edição de intervalos.

### Novidades da 0.7.4 no Excel de verdade

- [ ] Caixas de seleção: salvar em `.xlsx` e abrir no Excel 365, sem pedir reparo e com as caixas clicáveis. Depois o contrário.

### Novidades da 0.7.3 no Excel de verdade

- [ ] Cenários e tabela de dados (uma e duas entradas): salvar em `.xlsx` e abrir no Excel, sem pedir reparo, com os cenários no Gerenciador e a tabela mostrando `{=TABELA(…)}`.
- [ ] O contrário: abrir no U2 um arquivo do Excel com os dois.

### Novidades da 0.7.2 no Excel de verdade

- [ ] Sublinhado duplo, sobrescrito, subscrito e cor da aba: salvar em `.xlsx` e abrir no Excel.

### Novidades da 0.7.1 no Excel de verdade

- [ ] Abrir no U2 um `.xlsx` do Excel com histograma, treemap, funil e cascata, salvar sem mexer neles e abrir no Excel: **sem pedir reparo** e com os gráficos iguais.
- [ ] Dividir a janela no U2, salvar e abrir no Excel (e o contrário): a divisão aparece no mesmo lugar.
- [ ] No celular, com a janela dividida: o dedo rola cada painel separado.

### Novidades da 0.7.0 no Excel de verdade

- [ ] Salvar um `.xlsx` com rosca, ações, histograma, Pareto, caixa, treemap, explosão solar e funil: o Excel abre **sem pedir reparo** e mostra o gráfico comum equivalente.
- [ ] Gráfico dinâmico: idem; depois reabrir no U2 e atualizar a tabela dinâmica.
- [ ] Cálculo manual e Mostrar fórmulas: o Excel abre do mesmo jeito.
- [ ] Imprimir uma planilha larga: as colunas que não cabem vão para as páginas seguintes, no Chrome e no Firefox.

### Gráficos e funções de 30/12/2026 no Excel de verdade

- [ ] Gráfico de cada tipo com títulos dos eixos, rótulos e tabela de dados: o Excel abre **sem pedir reparo** e mostra tudo.
- [ ] Combinação com uma série no eixo da direita; colunas, linhas e áreas também.
- [ ] Linha de tendência de cada um dos 6 tipos, com equação e R² iguais aos do U2.
- [ ] Arquivo feito no Excel com esses recursos: abrir, editar o título no U2, salvar e abrir de novo no Excel.
- [ ] As 9 funções novas: o Excel recalcula (Ctrl+Alt+F9) sem `#NOME?`. Comparar `PREVISÃO.ETS` com dados reais e anotar a diferença.
- [ ] `INFODADOSTABELADINÂMICA` numa tabela dinâmica criada no U2.

## 3. Assistente de IA (servidor real)

- [ ] Sem `?ia=`, não aparece botão nenhum.
- [ ] "Resuma esta planilha": só lê, não pede confirmação.
- [ ] "Some a coluna Total e ponha embaixo": mostra o cartão com a célula e a fórmula; **Fazer** muda, **Não fazer** não muda nada e ele pergunta o que você prefere.
- [ ] "Exclua a linha 7": o cartão diz EXCLUIR; conferir que as fórmulas que usavam a linha se ajustam.
- [ ] Ctrl+Z na grade desfaz o que ele fez; no campo do painel, desfaz o texto digitado.
- [ ] **Parar** no meio de uma resposta longa e com um cartão esperando: nada mais muda.
- [ ] Pedido com mais de 255 caracteres: o campo não aceita; o contador fica vermelho.
- [ ] Tema escuro (`?tema=escuro`): o painel fica legível.
- [ ] Planilha protegida: ele tenta escrever, a proteção barra e ele avisa.
- [ ] Servidor desligado ou endereço errado: aparece a mensagem de erro, sem travar a tela.
- [ ] Celular (tela estreita): o painel cabe e dá para usar.

## 4. MCP e linha de comando

- [ ] `npx u2-sheet ajuda`, `abas`, `ler --json`, `escrever` e `converter` (.xls → .xlsx, .xlsx → .ods e .csv).
- [ ] MCP num cliente de verdade (Claude Desktop, Claude Code ou Cursor), com `"command": "npx", "args": ["u2-sheet", "mcp"]`: abrir, ler, escrever, salvar, e o arquivo abre no Excel.
- [ ] Arquivo com senha: `--senha` na linha de comando e `"senha"` no `abrir` do MCP.

## 5. Navegadores

- [ ] Firefox e Safari: tudo da seção 2 e o painel do assistente.

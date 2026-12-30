# Paridade: ArtCraft × U2 Sheet

Lista para ir riscando. **Estado no U2** foi conferido no código e nos testes (atualizado em 28/12/2026, depois da 0.5.0).
A coluna **ArtCraft** (o GridCraft) foi preenchida em 18/12/2026 a partir do **README público** do projeto
(https://github.com/storytold/gridcraft). São **alegações do próprio projeto, não testadas**: ninguém abriu o programa. `não citado` quer
dizer que o README não menciona o recurso, **não** que ele não exista. O README se declara em alpha e "cerca de 50% pronto".

Legenda do U2: ✅ feito · 🟡 parcial · ❌ falta. Caixinha: `[x]` quando o U2 já cobre ou a diferença foi decidida.

## O que o ArtCraft cita e não está na lista abaixo

- ✅ **Preenchimento relâmpago** (Ctrl+E) e **subtotais** (Dados → Subtotal).
- ✅ Mais de 500 funções (o U2 tem 510, já com LET, LAMBDA com parâmetro opcional, MAP, REDUCE, SCAN, BYROW, BYCOL, MAKEARRAY, GROUPBY e PIVOTBY).
- ✅ **Entrada de fórmula clicando nas células**, com as referências coloridas.
- ✅ **Imagem dentro da célula** (Inserir → Colocar na célula), lida e gravada no formato do Excel 365.
- ✅ **MCP e CLI** (`u2-sheet mcp`, `u2-sheet ler/escrever/converter`) e assistente de IA na tela com confirmação antes de cada mudança. Também os comandos da faixa (formatar, classificar, mesclar, congelar, tabela, validação, realce…).
- ✅ **Idioma da interface** (inglês e espanhol), nomes de função em espanhol, vírgula decimal e `;` como separador.
- ✅ **Teclas de acesso da faixa** (Alt ou F10, letras em todas as guias e botões). Atalhos de colar especial: Ctrl+Alt+V e Ctrl+Shift+V.

## Comparação com o checklist do próprio GridCraft (28/12/2026)

Fonte: `docs/parity-checklist.md` e `docs/file-format-parity.md` do repositório deles (commit `62c8582`). Eles listam 296 comandos do Excel e
declaram 282 prontos. O programa não foi aberto. **O U2 não tem tudo o que eles têm.** O que faltava aqui, conferido no nosso código (o marcado entrou na 0.7.0 ou depois):

| Área | Tem no GridCraft e falta no U2 | Prioridade | OK |
| --- | --- | --- | --- |
| Início | inserir/excluir células deslocando, mesclar através, gerenciar regras da formatação condicional, Ir para especial, série por diálogo | A | [x] |
| Início | sublinhado duplo pela faixa, sobrescrito e subscrito, cor da aba pela tela | M | [x] |
| Fórmulas | janela Inserir função, mostrar fórmulas, verificação de erros, cálculo manual, criar nomes a partir da seleção | A | [x] |
| Fórmulas | avaliar fórmula, janela de inspeção | M | [x] |
| Dados | Atingir meta, filtro avançado, consolidar, circular dados inválidos | A | [x] |
| Dados | cenários, tabela de dados, planilha de previsão, Solver, análise de dados | M | [x] |
| Inserir | criar rosca, histograma, Pareto, caixa, treemap, explosão solar, funil e ações; gráficos recomendados e gráfico dinâmico | A | [x] |
| Inserir | caixa de seleção na célula, símbolo, ícones, segmentação de tabela | M | [x] |
| Inserir | equação, WordArt, desenho à mão | B | [x] |
| Inserir | botão, controle giratório e barra de rolagem | B | [x] |
| Layout | fontes do tema, plano de fundo, painel de seleção, alinhar objetos | M | [x] |
| Revisão | proteger a estrutura da pasta, intervalos editáveis, painel de comentários (próximo, anterior) | M | [x] |
| Revisão | ortografia, sinônimos, estatísticas da pasta, verificar acessibilidade | M | [x] |
| Exibir | visualização de quebra de página, congelar só a linha de cima ou a primeira coluna, zoom na seleção | A | [x] |
| Exibir | dividir a janela em painéis que rolam separados | A | [x] |
| Exibir | modos de exibição personalizados, nova janela, da direita para a esquerda | B | [x] |
| Automação | gravar, editar e rodar macros próprias | B | [x] |
| Arquivo | exportar HTML, abrir SYLK, senha para modificar | B | [x] |
| Idiomas | mais de 20 idiomas (a maioria só em parte; o U2 tem 3 completos e 24 em parte) | B | [x] |

Ressalva: histograma, Pareto, caixa, treemap, explosão solar e funil são gravados no `.xlsx` como o gráfico comum mais parecido (o U2 reabre o original). Os que o Excel cria nesses tipos abrem e, sem mudança, voltam ao arquivo como vieram, inclusive o de mapa.

O que o **U2 tem e eles declaram não ter ou ter só em parte**:

- `.xlsb` e `.ods` com fórmulas, formatação e gráficos (lá, só os valores), e gravação em `.xlsb`, `.xls` e `.ods` (lá não grava).
- Salvar com senha (lá só abre) e XML 2003.
- Edição em tempo real e histórico de versões (os documentos deles não citam).
- Componente para embutir numa página, pelo npm.

O seletor de idioma deles (View → Interface language) é uma lista sem ícone que mostra o idioma atual; o nosso é um botão com ícone, e o menu marca o atual.

## Nova conferência (30/12/2026)

Comparado com o commit `f78c99a6` do GridCraft e com o Excel. **O U2 não está em 100%.** A lista de funções foi comparada inteira; dos comandos, só os que pareciam faltar foram procurados no nosso código (não os 296).

Entrou nesta rodada: títulos dos eixos, rótulos de dados, linha de tendência, segundo eixo, tabela de dados e as funções `INFODADOSTABELADINÂMICA`, `PREVISÃO.ETS` (e `.CONFINT`, `.SAZONALIDADE`, `.STAT`), `PREÇOPRIMINC`, `LUCROPRIMINC`, `PREÇOÚLTINC` e `LUCROÚLTINC`.

| Área | Ainda falta no U2 | Quem tem | OK |
| --- | --- | --- | --- |
| Exibir | modo de layout de página com régua | GridCraft e Excel | [ ] |
| Layout | botões para imprimir linhas de grade e títulos | GridCraft e Excel | [ ] |
| Início | formato contábil, desenhar borda, preencher para cima e para a esquerda | GridCraft e Excel | [ ] |
| Dados | reaplicar filtro, obter dados de outras fontes | GridCraft e Excel | [ ] |
| Inserir | redimensionar tabela, tabelas dinâmicas recomendadas | GridCraft e Excel | [ ] |
| Fórmulas | cálculo iterativo | GridCraft e Excel | [ ] |
| Fórmulas | funções de cubo (`CUBO…`) e `SERVIÇOWEB` | Excel (no GridCraft, só o nome) | [ ] |
| Gráficos | barras de erro, escala logarítmica, rótulos por série, limites do segundo eixo | Excel | [ ] |
| Automação | VBA | Excel | [ ] |

Limites do que entrou: em dados com ruído, `PREVISÃO.ETS` pode dar números um pouco diferentes dos do Excel, porque o ajuste dele não é público; `INFODADOSTABELADINÂMICA` só acha totais que aparecem no relatório; no `.ods`, a tabela de dados e as tendências polinomial e de média móvel não vão (o U2 avisa).

## Como usar

1. A coluna do ArtCraft vem do README dele. Quem puder, confira no programa o que estiver como `sim` e corrija.
2. Onde o ArtCraft tem e o U2 está 🟡 ou ❌, vira tarefa: marque a prioridade na última coluna (A alta, M média, B baixa).
3. Ao entregar, troque o estado, marque a caixinha e anote o commit.

## Formatos

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Abrir `.xlsx` / `.xlsm` / `.xltx` | sim | ✅ | completo | [x] |
| Abrir `.xlsb` | parcial (só valores salvos) | ✅ | valores, estilos, fórmulas simples, imagens, gráficos, links, validação de dados, tabelas e formatação condicional (por valor, por fórmula, escalas de cor, barras de dados e conjuntos de ícones). Os números dos registros conferidos com o pyxlsb2; os arquivos de teste foram montados pela especificação (o LibreOffice não lê formatação condicional de `.xlsb`, então falta um arquivo do Excel) | [x] |
| Abrir `.xls` (97–2003) | parcial (valores, fórmulas, formato de número; sem estilos e objetos) | ✅ | valores, fórmulas simples, nomes, estilos, links, imagens PNG/JPEG, formatação condicional (por valor e por fórmula), validação de dados e gráficos (colunas, barras, linhas, área, pizza, dispersão, bolhas, radar e combinação: tipo, título, séries, legenda, empilhado, limites do eixo e posição; conferido com `.xls` gravado pelo LibreOffice 25.8) | [x] |
| Abrir `.xls` do Excel 95 | não citado | ✅ | Excel 5 e 95 (BIFF5): textos com acento, números, formatos, fontes, cores, bordas, larguras, nomes e fórmulas (também as compartilhadas e as de outra aba); os arquivos de teste foram montados pela especificação; Excel 4 e anteriores não | [x] |
| Abrir `.ods` | parcial (só valores salvos) | ✅ | valores, fórmulas, estilos, mesclagens | [x] |
| Abrir `.csv` / `.tsv` / `.txt` | sim | ✅ | separador e codificação descobertos | [x] |
| Abrir HTML com tabela e XML 2003 | não citado | ✅ | | [x] |
| Arquivo com senha | não citado | ✅ | grava `.xlsx` com senha (AES-256, conferido com msoffcrypto-tool); abre `.xlsx` com senha para abrir (criptografia Agile do Office 2010+ e Standard do 2007), pedindo a senha de novo se errada; testado com arquivo cifrado conforme a especificação, **falta conferir com um arquivo do Excel**; `.xls` com senha abre nos três tipos de cifra (RC4 de 40 bits, RC4 da CryptoAPI e XOR), testado com arquivos cifrados pelo msoffcrypto-tool; não grava `.xls` com senha | [ ] |
| Salvar `.xlsx` | sim | ✅ | conferido com openpyxl | [x] |
| Salvar `.csv` / `.tsv` | sim | ✅ | UTF-8 com BOM | [x] |
| Salvar `.ods` | não citado | ✅ | valores, fórmulas (OpenFormula, com os nomes que o LibreOffice entende, ex.: `COM.MICROSOFT.XLOOKUP`), estilos, formatos, mesclagens, tamanhos, ocultas, notas, links, imagens, filtros e tabelas (como intervalo com filtro), validação de dados, formatação condicional (valor, fórmula, escalas de cor, barras e ícones) e gráficos (colunas, barras, linhas, área, pizza, dispersão, radar e combinação); conferido abrindo no LibreOffice 25.8; bolhas e cascata ficam de fora (avisado ao salvar) | [x] |
| Salvar `.xls` (97–2003) | não citado | ✅ | Início → Salvar como (e `u2-sheet`/MCP pela extensão): valores, fórmulas (as do Excel 2007 para trás; as outras vão com o valor), estilos, cores, formatos, larguras, alturas, mesclagens, painéis; avisa o que fica de fora; conferido com o xlrd | [x] |
| Salvar `.xlsb` | não citado | ✅ | Salvar como: valores, fórmulas, estilos, formatos, larguras, alturas, mesclagens, painéis e o tema, até 1 milhão de linhas; conferido com o pyxlsb | [x] |
| Arquivo grande sem travar a página | parcial (grade virtual; arquivos enormes são prioridade futura) | ✅ | Worker acima de 256 KB | [x] |

## Edição

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Selecionar (clique, arrastar, linha, coluna, tudo) | não citado | ✅ | | [x] |
| Digitar e interpretar número, data, %, lógico | não citado | ✅ | conforme a região | [x] |
| Desfazer e refazer | sim | ✅ | colar/formatar é um passo | [x] |
| Copiar, recortar e colar (com o Excel) | sim | ✅ | texto por tabulação | [x] |
| Alça de preenchimento (séries, datas, dias, meses) | sim | ✅ | duplo clique preenche até o fim | [x] |
| Ctrl+D e Ctrl+R | não citado | ✅ | | [x] |
| Localizar e substituir | não citado | ✅ | | [x] |
| Inserir, excluir, ocultar linhas e colunas | não citado | ✅ | fórmulas reescritas | [x] |
| Redimensionar e ajustar ao conteúdo | sim (ajuste automático) | ✅ | | [x] |
| Congelar painéis | sim | ✅ | | [x] |
| Abas: criar, renomear, ocultar, excluir | sim | ✅ | | [x] |
| Mover abas (arrastar) | não citado | ✅ | também pelo menu da aba; desfazível | [x] |
| Duplicar aba | não citado | ✅ | tabelas ganham nome novo; gráficos apontam para a cópia | [x] |
| Colar especial (só valores, fórmulas, formatos) | sim | ✅ | por menu; copiar dentro da planilha leva fórmula deslocada e formato | [x] |
| Colar especial pelo teclado (Ctrl+Alt+V, Ctrl+Shift+V) e transpor, somar, multiplicar ao colar | sim (atalhos) | ✅ | Ctrl+Alt+V abre a janela (tudo, valores, fórmulas, formatos; somar, subtrair, multiplicar, dividir; ignorar em branco; transpor); Ctrl+Shift+V cola só valores | [x] |
| Pincel de formatação | não citado | ✅ | | [x] |
| Autoajuste inteligente ao colar | não citado | ✅ | colar texto alarga a coluna que ainda está na largura padrão (até 500 px; nunca estreita); o Ctrl+Z desfaz junto | [x] |
| Várias seleções (Ctrl + clique) | não citado | ✅ | Ctrl + clique ou arrastar soma faixas; formatar, negrito/itálico/sublinhado/tachado e limpar valem em todas; copiar/recortar avisa como o Excel; outros comandos usam a faixa ativa | [x] |
| Proteger planilha / células | não citado | ✅ | Layout → Proteger planilha (senha SHA-512 como o Excel, ou a antiga de 16 bits) e Bloquear célula; impede editar células bloqueadas, inserir/excluir, ocultar, filtrar, classificar e mexer em objetos conforme o que o arquivo libera; a estrutura da pasta também (Revisão → Proteger pasta), e intervalos editáveis com ou sem senha | [x] |

## Idiomas

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Interface em português | não citado | ✅ | todos os textos de tela | [x] |
| Interface em inglês | sim | ✅ | faixa, menus, avisos, perguntas e o painel do assistente (opção `idioma: "en"`) | [x] |
| Interface em espanhol | sim | ✅ | idem (`idioma: "es"`) | [x] |
| Mais 24 idiomas, em parte | sim | ✅ | guias, botões e comandos do dia a dia; árabe e hebraico com a faixa espelhada | [x] |
| Trocar o idioma pela tela (e pela opção `idioma`) | sim | ✅ | Exibir → Idioma e `definirIdioma()`, na hora | [x] |
| Nomes de funções em espanhol (`SUMA`, `BUSCARV`…) | sim | ✅ | uns 200 nomes; digitar em qualquer idioma funciona; ao editar, aparecem no idioma da região | [x] |
| Região: separador decimal e de argumentos, datas, moeda | sim | ✅ | pt-BR, en-US e es-ES (`ES_ES`: vírgula decimal, `;`, meses e dias em espanhol, VERDADERO/FALSO) | [x] |

## Formatação

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Negrito, itálico, sublinhado, tachado | sim (Formatar células) | ✅ | | [x] |
| Fonte, tamanho, cor do texto e do fundo | sim (Formatar células) | ✅ | fontes do Office com equivalentes gratuitas | [x] |
| Alinhamento, quebra de texto, mesclar | sim (Formatar células) | ✅ | | [x] |
| Recuo e orientação do texto | não citado | ✅ | inclinado, vertical, empilhado | [x] |
| Bordas | sim (Formatar células) | ✅ | | [x] |
| Formato do número (moeda, %, data, hora) | sim | ✅ | | [x] |
| Formatação condicional (regras, escalas, barras, ícones) | sim (regras, escalas, barras, ícones) | ✅ | | [x] |
| Estilos de célula ("Bom", "Ruim", "Título") | sim | ✅ | 18 prontos em Formatar → Estilos de célula…; o nome é gravado no `.xlsx` (`cellStyles`, com o `builtinId` do Excel) e lido de volta; Novo estilo de célula… guarda o formato da célula ativa com um nome, e os próprios aparecem no menu para aplicar | [x] |
| Temas de cor do documento | sim | ✅ | lê e grava o tema; Layout → Cores troca entre 9 temas (Office, Office 2023, 2007–2010, cinza, azul, verde, laranja, vermelho, violeta): as cores do tema e seus tons acompanham, com desfazer. As cores das séries de gráficos já gravadas não mudam | [x] |
| Tema claro e escuro da tela | sim | ✅ | `claro`, `escuro`, `auto` | [x] |

## Fórmulas

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Funções em português e inglês | parcial (inglês e espanhol; não cita português) | ✅ | 228 funções | [x] |
| Mais de 500 funções | sim | ✅ | 510: matemática, engenharia (bases, bits, complexos, Bessel, CONVERTER), banco de dados (BD*), estatística (distribuições, inversas e testes), financeiras e títulos (inclusive com período irregular), previsão ETS, `INFODADOSTABELADINÂMICA`, datas, texto (regex), informação; resultados conferidos com os exemplos do Excel; nomes em português e espanhol; prefixo `_xlfn.` ao gravar | [x] |
| Recalcular só o que depende | sim | ✅ | | [x] |
| Referências entre abas | não citado | ✅ | | [x] |
| Referências de tabela (`Tabela1[Col]`, `[@Col]`) | sim | ✅ | | [x] |
| Constantes de matriz `{1,2;3,4}` | não citado | ✅ | só números, textos, lógicos e erros | [x] |
| Nomes definidos | não citado | ✅ | caixa de nome, gerenciador (Ctrl+F3), escopo de aba, gravar no `.xlsx`; lê também nos `.xls`/`.xlsb` (só com arquivos montados por nós); renomear pelo gerenciador (atualiza as fórmulas) | [ ] |
| Matriz dinâmica (`FILTRAR`, `CLASSIFICAR`, `ÚNICO`, `SEQUÊNCIA`, `TRANSPOR`) | sim (e LET, LAMBDA, MAP, REDUCE…) | ✅ | qualquer fórmula digitada se espalha, `#SPILL!` se algo atrapalha; LET, LAMBDA, MAP, REDUCE, SCAN, BYROW, BYCOL, MAKEARRAY; gravada com os metadados do Excel 365 (**falta conferir abrindo no Excel**); `A1#` e `@` digitados | [x] |
| Fórmulas matriciais (Ctrl+Shift+Enter) | não citado | ✅ | tamanho fixo, `{=...}` na barra, #N/D no que sobra, valor único repetido; não deixa mudar só parte; lidas e gravadas no `.xlsx` (`t="array"`) sem confundir com as dinâmicas | [x] |
| Referência circular sem travar | não citado | ✅ | vira erro | [x] |
| Auditoria (precedentes e dependentes) | não citado | ✅ | Dados → Precedentes / Dependentes / Remover setas; clicar de novo vai um nível além; outra aba aparece como seta tracejada; nomes e tabelas não entram | [x] |

## Dados

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Filtro por valores | sim | ✅ | | [x] |
| Filtro por condição ("maior que…") | não citado | ✅ | pela seta do filtro: igual, diferente, maior, menor, começa, termina, contém, não contém, acima/abaixo da média; também lê e grava as do arquivo (10 primeiros, por mês…) | [x] |
| Classificar (A–Z, Z–A, personalizada até 3 critérios) | sim | ✅ | notas e links acompanham | [x] |
| Tabelas (estilos, totais, filtro) | sim | ✅ | gravadas como tabela de verdade | [x] |
| Validação de dados (lista, número, data, fórmula) | sim | ✅ | | [x] |
| Tabela dinâmica | sim | ✅ | vários campos nas linhas e colunas, vários valores, %, distintos, datas por ano/trimestre/mês, filtros, subtotais, ordem, campo calculado, recolher e expandir grupos e segmentação (painel do U2). **No `.xlsx` vai como tabela dinâmica de verdade** (cache com os registros), inclusive ordem pelo valor, campo calculado, filtro em campo das linhas/colunas e datas por ano, trimestre ou mês; **as do Excel e do LibreOffice abrem como dinâmicas do U2** (editar, atualizar). Conferido no LibreOffice 25.8 (mesmos números do U2) e no openpyxl. Vão só como células (sem equivalente no Excel comum): valores distintos, ano e mês juntos, filtro de campo fora das linhas e colunas, campo calculado com função. Falta abrir no Excel (lista em TESTES-MANUAIS) | [x] |
| Remover duplicados | não citado | ✅ | Dados → Remover duplicados: escolhe as colunas, com ou sem cabeçalho; maiúsculas não contam; só mexe dentro da seleção; nota e link vão junto | [x] |
| Texto para colunas | não citado | ✅ | Dados → Texto para colunas: tabulação, `;`, `,`, espaço ou outro; aspas protegem o separador; as partes viram número/data; avisa antes de sobrescrever | [x] |
| Agrupar linhas e colunas (estrutura de tópicos) | sim (tópicos e subtotais) | ✅ | guia Dados → Agrupar/Desagrupar/Nível; quadradinho + e − no resumo; até 7 níveis; lido e gravado no `.xlsx`; o resumo fica sempre depois do grupo; `.xls`, `.xlsb` e `.ods` ainda não leem os níveis | [x] |

## Objetos

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Gráficos: colunas, barras, linhas, áreas, pizza, dispersão | sim (17 tipos) | ✅ | | [x] |
| Inserir gráfico pela faixa | sim | ✅ | | [x] |
| Editar séries, eixos e cores do gráfico | parcial (painel de formato; profundidade é prioridade futura) | ✅ | dois cliques no gráfico (ou Inserir → Editar gráfico): título, tipo, legenda, empilhado, mínimo/máximo do eixo, séries (nome, valores, cor, coluna/linha na combinação, incluir e tirar), títulos dos eixos, rótulos de dados, tabela de dados, linha de tendência (6 tipos, equação e R²) e segundo eixo de valores; desfazível; gravado no `.xlsx` | [x] |
| Combinação, radar, bolhas, cascata | não citado (cita 17 tipos, sem a lista) | ✅ | guia Inserir; combinação (colunas + linha), radar e bolhas lidos e gravados no `.xlsx`; a cascata vai para o arquivo como colunas (o formato clássico não tem cascata) e volta como cascata no U2 | [x] |
| Imagens (inserir, mover, redimensionar) | sim (e imagem dentro da célula) | ✅ | | [x] |
| Formas e caixas de texto | sim | ✅ | 17 figuras, linhas com seta e caixa de texto: criar, escrever, mover, redimensionar, formatar, duplicar, ordenar, apagar, imprimir; o que o U2 não conhece na forma é mantido. Gira arrastando, pelo menu (90°) e pelo diálogo (graus); agrupar e desagrupar (Ctrl+clique); com o grupo selecionado, outro clique escolhe a forma de dentro para escrever, formatar ou excluir; sombra externa e brilho; SmartArt aparece e é salvo como grupo de formas | [x] |
| Sparklines | sim | ✅ | linha, colunas, ganhos/perdas; pontos destacados, eixo, mesma escala; criar, editar, limpar e imprimir. Acompanham copiar, recortar, colar e preencher (os dados andam junto, como numa fórmula) | [x] |
| Notas (comentários simples) | sim (comentários) | ✅ | | [x] |
| Comentários em conversa (threads) | não citado | ✅ | lidos e gravados no formato do Excel 365 (`threadedComments` e pessoas, com a versão antiga junto); balão mostra autor, data e respostas; Inserir → Comentário começa ou responde; resolvido é mantido | [x] |
| Links externos e internos | sim | ✅ | `javascript:`, `file:`, `data:` bloqueados | [x] |

## Impressão

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Imprimir e salvar em PDF | sim | ✅ | diálogo do navegador | [x] |
| Orientação, ajustar à largura, área, linhas repetidas | sim (configurações de impressão) | ✅ | lido e gravado no `.xlsx` | [x] |
| Margens e tamanho do papel pela tela | sim (configurações de impressão) | ✅ | Layout → Margens e papel: margens em cm (Normal, Larga, Estreita ou as suas) e papel A4, A3, A5, Carta ou Legal; no `.xlsx` | [x] |
| Cabeçalho e rodapé, numeração de páginas | não citado | ✅ | esquerda/centro/direita, &P &N &D &A &F, no `.xlsx`; sai no Chrome/Edge (Firefox ignora); primeira página e páginas pares diferentes também | [x] |
| Quebras de página manuais e visualização | sim (visualização de quebras) | ✅ | Layout → Quebras (inserir, remover, redefinir); aparecem tracejadas na grade; a impressão respeita; gravadas no `.xlsx`; as quebras automáticas não aparecem | [x] |

## Tela, celular e acessibilidade

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Faixa de ferramentas (Início, Inserir, Dados, Fórmulas, Revisão, Layout, Exibir) | sim | ✅ | | [x] |
| Barra de fórmula, zoom, grade, cabeçalhos | sim | ✅ | | [x] |
| Tela de carregamento personalizável | não citado | ✅ | | [x] |
| Tela estreita: faixa compacta, menus e diálogos adaptados | não citado | 🟡 | testado só em celular simulado; ver [CELULAR.md](CELULAR.md) | [ ] |
| Toque: rolar, selecionar, ajustar a seleção, barra de ações, pinça de zoom | não citado | 🟡 | testado só com toque simulado, não em aparelho | [ ] |
| Leitor de tela | não citado | 🟡 | anuncia a célula ativa; falta testar com NVDA ou VoiceOver | [ ] |
| Teclado completo | parcial (teclas de acesso da faixa, só Início) | ✅ | Alt ou F10 mostram as letras de todas as guias e botões | [x] |
| Menu de contexto (botão direito) nas células | não citado | ✅ | copiar, colar, colar especial, estrutura, limpar, nota, link | [x] |

## Colaboração e integração

| Recurso | ArtCraft | U2 | Nota | OK |
| --- | --- | --- | --- | --- |
| Edição em tempo real com várias pessoas | não citado | ✅ | opção `colaboracao`: mudanças e o lugar de cada pessoa (cor e nome) aparecem para os outros; entre guias do navegador pronto, entre computadores com um canal do servidor (mesma interface); a mesma célula mudada por dois: vale a última | [x] |
| Histórico de versões | não citado | ✅ | opção `versoes`: cópias a cada 5 min e ao salvar (até 30), Revisão → Histórico de versões; no navegador (IndexedDB) ou num armazém do servidor | [x] |
| API para embutir (opções, ganchos, métodos) | outro modelo (MCP, CLI e canal de controle) | ✅ | `aoAlterar`, `aoSalvar`, `aoAbrirLink` | [x] |
| Uso sem tela (ler e gravar no Node) | sim (CLI e MCP sem tela) | ✅ | Node 18+ | [x] |
| Macros (VBA) | não citado (terceiros dizem que não) | ✅ | a macro volta intacta ao salvar (com a assinatura e os nomes das abas no VBA), e o arquivo sai como `.xlsm`; o U2 nunca executa VBA (decisão de segurança, como o Excel por padrão) | [x] |
| Rodar qualquer comando da faixa por MCP | sim | ✅ | 26 ferramentas: ler, escrever, formatar, classificar, mesclar, larguras, congelar, renomear aba, tabela, lista suspensa, realçar, linhas, colunas, abas, desfazer, salvar…; o assistente da tela usa as mesmas, com confirmação | [x] |

## Erros e limites conhecidos

Coisas que funcionam pela metade ou de um jeito diferente do Excel. Cada uma vira tarefa.

| Onde | O que acontece | OK |
| --- | --- | --- |
| Tabela dinâmica | vão só como células: valores distintos, ano e mês juntos, filtro de campo fora das linhas e colunas, campo calculado com função; a segmentação só aparece no U2 | [ ] |
| Formas em grupo | dá para escrever, formatar e excluir uma forma de dentro; mover ou redimensionar só ela pede desagrupar antes | [ ] |
| Formas | reflexo, borda suave, sombra interna, 3D e efeitos que vêm do tema não aparecem (são mantidos no arquivo) | [ ] |
| SmartArt | aparece e volta como SmartArt ao salvar; se for editado por dentro no U2, vira um grupo de formas | [x] |
| `.xls` do Excel 5/95 | fórmulas com referências, funções, nomes e outras abas | [x] |
| `.xls` com senha | abre (RC4, CryptoAPI e XOR) | [x] |
| Minigráficos | acompanham copiar, recortar, colar e preencher | [x] |
| `PIVOTBY` | subtotais por nível nas linhas e nas colunas, e ordem pelos valores | [x] |
| Tabela dinâmica vinda do Excel | com algo que o U2 não reproduz (outros resumos, grupos de números, várias na mesma aba ou a aba com outras coisas), abre só com os valores, mas volta ao arquivo como veio. Mudada no U2, passa a ser a do U2 e perde a segmentação do Excel ligada a ela | [ ] |
| Segmentação, linha do tempo, vínculos com outros arquivos, objetos incorporados, conexões de dados e gráficos desconhecidos | voltam ao salvar (`.xlsx`), mas não funcionam no U2: a segmentação do arquivo aparece só como um quadro com o nome; objetos incorporados e folhas só de gráfico não aparecem | [ ] |
| Análise | o problema do Solver não vai para o arquivo; previsão, resumo de cenários e análise de dados são valores, que não se atualizam sozinhos | [ ] |
| Gráficos modernos | histograma, Pareto, caixa, treemap, explosão solar e funil são salvos como o gráfico comum mais parecido (no U2 voltam iguais); os que vêm do Excel, sem mudança, voltam como vieram | [ ] |
| Gráfico de mapa | aparece como mapa em blocos (um quadrado por região, a cor pelo valor), não com o contorno das regiões, que vem do Bing e fica no arquivo num formato próprio; sem mudança, volta ao arquivo como veio e o Excel mostra o mapa. Mudado, vai como barras para o Excel (no U2 continua mapa). Não dá para criar um mapa novo no U2 | [ ] |
| Gráfico dinâmico | no Excel, é um gráfico comum | [ ] |
| Ortografia e sinônimos | são listas pequenas; a opção `dicionario` liga um dicionário completo | [ ] |
| Formatos antigos | não abre Excel 4 e anteriores; não grava `.xls` com senha; matrizes literais dos `.xls` e `.xlsb` não são lidas | [ ] |
| `.ods` | formas e minigráficos não são gravados | [ ] |
| Fontes no Linux | sem a Calibri, usa a Carlito (de mesma medida), se houver acesso ao Google Fonts | [ ] |
| Equações | o que o U2 não conhece (cor de fundo, equações numeradas, letras góticas) aparece sem o enfeite; editar a equação escreve de novo só o que ele conhece. Não entram em grupos | [ ] |
| Desenho à mão | cada risco é uma forma livre; a tinta feita na guia Desenhar do Excel (outro formato) não é lida | [ ] |
| WordArt | as transformações raras do Excel aparecem como texto esticado (o arquivo mantém a original) | [ ] |
| Controles | só botão, controle giratório e barra de rolagem funcionam; caixa de seleção solta, botão de opção, listas e controles ActiveX voltam ao salvar, mas não aparecem. Só no `.xlsx`, e não saem na impressão | [ ] |
| Macros | são do U2, com comandos em português: não são VBA, não rodam no Excel, e as VBA não rodam aqui. A gravação anota digitação, formatação, copiar e colar, linhas, colunas, abas, ordenar e filtro; o resto vira um comentário na macro. Números e nomes de função seguem o idioma em que ela foi escrita | [ ] |
| Idiomas | completos só português, inglês e espanhol. Os outros 24 têm uns 110 textos cada e o resto em inglês, e nenhum falante nativo revisou as traduções. Números, datas e nomes de função seguem a `regiao` | [ ] |
| Página da Web | é uma cópia para ver: o U2 não a lê de volta com fórmulas nem gráficos | [ ] |
| Senha para modificar | como no Excel, é um pedido de senha, não criptografia: quem tem o arquivo consegue ler tudo | [ ] |
| Arquivos gravados pelo U2 | nada conferido ainda no Excel 365 de verdade (lista em [TESTES-MANUAIS.md](TESTES-MANUAIS.md)) | [ ] |

## Plano para os 100% (e além)

Na ordem, do que mais aparece para quem usa ao que é mais raro:

1. **Idiomas:** interface em inglês e espanhol (troca pela tela e pela opção `idioma`), região espanhola e nomes de funções em espanhol.
2. **Colar especial pelo teclado** e colar transposto, somando ou multiplicando.
3. **Salvar `.xls` e `.xlsb`** (valores e formatação, depois fórmulas).
4. **Mais funções**, por família, até passar de 500.
5. **Tabela dinâmica nativa** no arquivo (o Excel abre como tabela dinâmica).
6. **Os erros e limites acima**, um por um.
7. **Comandos da faixa pelo MCP.**
8. **Histórico de versões** e **edição em tempo real** (precisam de um servidor: definir onde).
9. **Macros:** decidir. Rodar VBA no navegador é arriscado; a alternativa segura é manter a macro intacta no arquivo e avisar.

## Pendências de recursos

- [x] **Atalhos de teclado do usuário:** cada pessoa define os próprios atalhos (Exibir → Atalhos, ou Ctrl+/).
  - Uma janela lista os comandos com o atalho de cada um; dá para buscar, trocar (apertando as teclas), tirar e voltar ao padrão.
  - Avisa quando a combinação já está em uso (outro comando ou macro com Ctrl+Shift+letra) ou quando o navegador não a libera (Ctrl+W, Ctrl+T, Ctrl+N).
  - Fica guardado no navegador; quem embute o U2 pode passar e guardar os atalhos por uma opção.
  - As dicas dos botões mostram o atalho escolhido.

## Pendências de validação (vale para qualquer linha acima)

- Abrir arquivos **reais do Excel** (`.xls` do Excel 95 e com senha, SmartArt, `.xlsb` e `.xls` com fórmulas, imagens e links): hoje só temos arquivos montados por nós e um gerado pelo SheetJS.
- Abrir no Excel 365 um arquivo com matriz dinâmica e LAMBDA gravado pelo U2.
- Testar em aparelho de toque de verdade (lista em [CELULAR.md](CELULAR.md)) e com leitor de tela.
- Confirmar que `u2-sheet` está livre no npmjs.com antes do `npm publish`.

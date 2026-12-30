# U2 Sheet

**Uma planilha completa dentro da sua página, com uma `div` e três linhas de código.**

Abre o arquivo que a pessoa já tem, deixa editar e salva de volta como planilha de verdade. Sem instalar nada e sem servidor de conversão: **o arquivo é lido, calculado e gravado no próprio navegador**.

[**▶ Experimente agora**](https://wallacemuylaert.github.io/u2-sheet/) (arraste uma planilha sua para a página) · `npm install u2-sheet` · código aberto, licença MIT

![Painel de vendas aberto no U2: tabela com filtros, barras de dados, ícones, minigráficos e dois gráficos](docs/tela.png)

**Também faz isto.** Barras de rolagem ligadas às células, fórmula financeira, equação e gráfico, tudo se refazendo enquanto você arrasta:

![Simulador de financiamento: ao arrastar as barras, a parcela e o gráfico mudam na hora](docs/simulador.gif)

É a aba **Simulador** da [demonstração](https://wallacemuylaert.github.io/u2-sheet/), um `.xlsx` comum que você pode baixar pelo botão Salvar.

## Por que o U2

- **Abre o que chega por e-mail:** `.xlsx`, `.xlsb`, `.xls` (até os dos anos 90), `.ods`, `.csv` e outros, também com senha. Salva em `.xlsx`, `.xls`, `.xlsb`, `.ods`, `.csv` e `.html`.
- **Fala português de verdade:** `=PROCV`, `=SOMASES`, vírgula decimal e `;`. Também em inglês, espanhol e, em parte, mais 24 idiomas.
- **510 funções**, com matrizes dinâmicas, `LET`, `LAMBDA` e `PROCX`.
- **A faixa que todo mundo já conhece:** tabela dinâmica, gráficos com tendência e dois eixos, formatação condicional, validação, comentários, impressão e PDF.
- **Várias pessoas no mesmo arquivo**, em tempo real, e histórico de versões.
- **Pronto para IA:** assistente que pede confirmação antes de cada mudança, servidor **MCP** e linha de comando.
- **Leve e rápido:** TypeScript, uma única dependência, qualquer framework. Com 800 mil células, editar uma leva cerca de 5 ms.
- **Cuida do arquivo:** o que veio do Excel volta ao salvar, nenhuma macro VBA é executada, e ele avisa antes se algo não puder ser gravado.

> **Versão 0.x, em evolução rápida.** São mais de 800 testes de lógica e mais de 800 verificações num navegador de verdade. O que ainda falta em relação ao Excel está em [PARIDADE.md](https://github.com/WallaceMuylaert/u2-sheet/blob/main/docs/PARIDADE.md).

## Começar

```bash
npm install u2-sheet
```

```ts
import { VisualizadorPlanilha } from "u2-sheet";

// só precisa de uma div com altura definida
const v = new VisualizadorPlanilha(document.getElementById("grade")!, {
  editavel: true,
  faixa: true,
  aoSalvar: (bytes, nome) => enviar(bytes, nome), // sem isso, o navegador baixa o arquivo
});
await v.abrir(await arquivo.arrayBuffer(), arquivo.name);
```

Sem opções, ele só visualiza. Ao tirar da tela, chame `v.destruir()`.

Para ler sem tela, no navegador ou no Node 18+: `lerArquivo(bytes, { nome })`.

Para agentes de IA e para o terminal:

```bash
npx u2-sheet mcp                                  # servidor MCP
npx u2-sheet converter vendas.xls vendas.xlsx     # linha de comando
```

## Documentação

- [**Recursos**](https://github.com/WallaceMuylaert/u2-sheet/blob/main/docs/RECURSOS.md): edição, fórmulas, tabela dinâmica, gráficos, impressão, formatos de arquivo e celular.
- [**Integrar**](https://github.com/WallaceMuylaert/u2-sheet/blob/main/docs/INTEGRAR.md): opções, API, tema, idiomas, atalhos, assistente de IA, MCP, tempo real e como desenvolver.
- [**Mudanças**](https://github.com/WallaceMuylaert/u2-sheet/blob/main/CHANGELOG.md) de cada versão.

## Contribua

Achou uma planilha que não abre direito, ou sentiu falta de algo? [Abra uma issue](https://github.com/WallaceMuylaert/u2-sheet/issues), de preferência com um arquivo de exemplo sem dados pessoais. Se o U2 foi útil, uma ⭐ no repositório ajuda outras pessoas a encontrá-lo.

## ☕ Me pague um café

O U2 é gratuito e de código aberto, e vai continuar assim. Se ele ajudou você e puder apoiar, qualquer valor ajuda a manter o projeto:

[**☕ Apoiar pelo GitHub Sponsors**](https://github.com/sponsors/WallaceMuylaert) (cartão, em dólar, de qualquer país)

*Enjoying U2 Sheet? You can [buy me a coffee on GitHub Sponsors](https://github.com/sponsors/WallaceMuylaert).*

## Licença

MIT. Veja `LICENSE` e `NOTICE`.

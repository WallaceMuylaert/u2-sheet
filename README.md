# U2 Sheet

[![Sponsor](https://img.shields.io/badge/Sponsor-%E2%9D%A4-ea4aaa?logo=githubsponsors&logoColor=white)](https://github.com/sponsors/WallaceMuylaert)

An embeddable spreadsheet for the web. It opens, edits and saves real Excel files entirely in the browser, with no conversion server.

**[Live demo](https://wallacemuylaert.github.io/u2-sheet/)** (drop your own file on the page)

![U2 Sheet with a sales dashboard: filtered table, data bars, sparklines and charts](docs/tela.png)

## Features

- **Files:** opens `.xlsx`, `.xlsb`, `.xls`, `.ods` and `.csv`, including password-protected Excel files, and saves back to the same formats.
- **Formulas:** 510 functions, with dynamic arrays, `LET`, `LAMBDA` and `XLOOKUP`.
- **Familiar ribbon:** pivot tables, charts, conditional formatting, validation, comments, printing and PDF.
- **Collaboration:** real-time editing and version history over the channel you choose.
- **AI ready:** built-in assistant, MCP server and command line.
- **Light:** TypeScript, one dependency, works with any framework.

## Install

```bash
npm install u2-sheet
```

## Quick start

```ts
import { EN_US, VisualizadorPlanilha } from "u2-sheet";

// any div with a defined height
const sheet = new VisualizadorPlanilha(document.getElementById("grid")!, {
  editavel: true, // editable (read-only by default)
  faixa: true,    // show the ribbon
  idioma: "en",   // UI language (default: "pt-BR")
  regiao: EN_US,  // English formulas, numbers and dates (default: PT_BR)
});

await sheet.abrir(await file.arrayBuffer(), file.name); // open
```

Call `sheet.destruir()` when you remove it from the page. The API uses Portuguese names.

## Documentation

In Portuguese: [features](https://github.com/WallaceMuylaert/u2-sheet/blob/main/docs/RECURSOS.md) · [integration, API and MCP](https://github.com/WallaceMuylaert/u2-sheet/blob/main/docs/INTEGRAR.md) · [changelog](https://github.com/WallaceMuylaert/u2-sheet/blob/main/CHANGELOG.md)

U2 is at version 0.x, so the API may still change. Found a file that does not open correctly? [Open an issue](https://github.com/WallaceMuylaert/u2-sheet/issues).

## License

MIT. See `LICENSE` and `NOTICE`.

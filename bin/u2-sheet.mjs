#!/usr/bin/env node
// Linha de comando do U2 Sheet. `u2-sheet ajuda` mostra os comandos.
import { readFile, writeFile } from "node:fs/promises";
import { createInterface } from "node:readline";
import { SessaoPlanilha } from "../dist/automacao.js";
import { ServidorMcp } from "../dist/mcp.js";

const AJUDA = `u2-sheet: planilhas na linha de comando

  u2-sheet abas <arquivo>                          lista as abas
  u2-sheet ler <arquivo> [intervalo] [--aba X] [--json] [--formulas]
                                                   mostra as células (separadas por tabulação)
  u2-sheet escrever <arquivo> A1=valor B2==SOMA(A1:A9) ... [--aba X] [-o saida]
                                                   escreve como se digitasse e salva (no mesmo arquivo, sem -o)
  u2-sheet converter <entrada> <saida>             .xlsx, .xls, .xlsb, .ods ou .csv, pela extensão da saída
  u2-sheet mcp                                     servidor MCP para agentes de IA (stdio)

  --senha S        para abrir arquivo protegido
  --nova-senha S   grava o .xlsx com senha para abrir (escrever e converter)`;

const disco = { ler: async (c) => new Uint8Array(await readFile(c)), gravar: (c, b) => writeFile(c, b) };

function opcoes(args) {
  const o = { soltos: [] };
  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    if (a === "--aba" || a === "--senha" || a === "--nova-senha" || a === "-o") o[a.replace(/^-+/, "")] = args[++i];
    else if (a === "--json" || a === "--formulas") o[a.slice(2)] = true;
    else o.soltos.push(a);
  }
  return o;
}

const formato = (c) => {
  const e = /\.(\w+)$/.exec(c)?.[1]?.toLowerCase();
  if (e === "ods" || e === "csv" || e === "xls" || e === "xlsb") return e;
  if (e === "xlsx" || e === "xlsm") return "xlsx";
  throw new Error("Salvar só em .xlsx, .xls, .xlsb, .ods ou .csv.");
};

/** --nova-senha: grava o .xlsx com senha para abrir. */
async function gravar(s, saida, o) {
  if (!o["nova-senha"]) return s.salvar(formato(saida), o.aba);
  if (formato(saida) !== "xlsx") throw new Error("Com senha, só .xlsx.");
  return s.salvarComSenha(o["nova-senha"]);
}

async function abrir(caminho, senha) {
  if (!caminho) throw new Error("Falta o arquivo.");
  return SessaoPlanilha.abrir(await disco.ler(caminho), caminho, senha);
}

async function mcp() {
  const servidor = new ServidorMcp(disco);
  const rl = createInterface({ input: process.stdin, crlfDelay: Infinity });
  for await (const linha of rl) {
    if (!linha.trim()) continue;
    let msg;
    try {
      msg = JSON.parse(linha);
    } catch {
      process.stdout.write(JSON.stringify({ jsonrpc: "2.0", id: null, error: { code: -32700, message: "JSON inválido" } }) + "\n");
      continue;
    }
    const r = await servidor.tratar(msg);
    if (r) process.stdout.write(JSON.stringify(r) + "\n");
  }
}

async function principal([cmd, ...resto]) {
  const o = opcoes(resto);
  switch (cmd) {
    case "abas": {
      const s = await abrir(o.soltos[0], o.senha);
      for (const a of s.abas()) console.log(`${a.nome}\t${a.usado}${a.oculta ? "\t(oculta)" : ""}`);
      return;
    }
    case "ler": {
      const s = await abrir(o.soltos[0], o.senha);
      const r = s.ler(o.aba, o.soltos[1]);
      if (o.json) console.log(JSON.stringify(r, null, 2));
      else for (const linha of (o.formulas ? r.formulas.map((f, l) => f.map((x, c) => x || r.textos[l][c])) : r.textos)) console.log(linha.join("\t"));
      return;
    }
    case "escrever": {
      const [arquivo, ...pares] = o.soltos;
      const s = await abrir(arquivo, o.senha);
      const celulas = {};
      for (const p of pares) {
        const i = p.indexOf("=");
        if (i < 1) throw new Error(`Use REF=valor (recebi "${p}").`);
        celulas[p.slice(0, i)] = p.slice(i + 1);
      }
      s.escrever(celulas, o.aba);
      const saida = o.o ?? arquivo;
      await disco.gravar(saida, await gravar(s, saida, o));
      for (const ref of Object.keys(celulas)) console.log(`${ref.toUpperCase()}\t${s.ler(o.aba, ref).textos[0][0]}`);
      return;
    }
    case "converter": {
      const [entrada, saida] = o.soltos;
      if (!saida) throw new Error("Use: u2-sheet converter <entrada> <saida>");
      const s = await abrir(entrada, o.senha);
      await disco.gravar(saida, await gravar(s, saida, o));
      return;
    }
    case "mcp":
      return mcp();
    case undefined:
    case "ajuda":
    case "--help":
    case "-h":
      console.log(AJUDA);
      return;
    default:
      throw new Error(`Comando desconhecido: ${cmd}\n\n${AJUDA}`);
  }
}

principal(process.argv.slice(2)).catch((e) => {
  console.error(e instanceof Error ? e.message : String(e));
  process.exit(1);
});

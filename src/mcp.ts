import { SessaoPlanilha, type FormatoSaida, type Formatacao, type Leitura, type OperadorRealce } from "./automacao";
import { colunaParaIndice, indiceParaColuna } from "./xlsx";

/**
 * Servidor MCP (Model Context Protocol) do U2 Sheet: agentes de IA abrem, leem, editam e salvam
 * planilhas pelas ferramentas abaixo. Aqui fica só o protocolo (JSON-RPC 2.0); ler e gravar arquivos
 * vem de fora (`Disco`), para funcionar no Node (`u2-sheet mcp`) e nos testes.
 */
export interface Disco {
  ler(caminho: string): Promise<Uint8Array>;
  gravar(caminho: string, bytes: Uint8Array): Promise<void>;
}

interface Ferramenta {
  name: string;
  description: string;
  inputSchema: { type: "object"; properties: Record<string, unknown>; required?: string[] };
}

const aba = { type: "string", description: "Nome da aba (sem ela: a primeira)." };
const FERRAMENTAS: Ferramenta[] = [
  { name: "abrir", description: "Abre uma planilha (xlsx, xlsm, xls, xlsb, ods, csv). Fecha a que estava aberta sem salvar.", inputSchema: { type: "object", properties: { caminho: { type: "string" }, senha: { type: "string", description: "Para arquivo protegido por senha." } }, required: ["caminho"] } },
  { name: "nova", description: "Começa uma planilha vazia, com uma aba.", inputSchema: { type: "object", properties: { aba: { type: "string" } } } },
  { name: "abas", description: "Lista as abas, com a área usada de cada uma.", inputSchema: { type: "object", properties: {} } },
  { name: "ler", description: "Lê as células preenchidas de um intervalo (\"A1:C10\", \"B:B\"), cada uma pelo endereço: o valor, ou {valor, texto, formula} quando tem fórmula ou formato. Sem intervalo: a área usada.", inputSchema: { type: "object", properties: { aba, intervalo: { type: "string" } } } },
  { name: "escrever", description: "Escreve células como se fossem digitadas. Fórmulas começam com \"=\" e usam nomes em português ou inglês, com \";\" entre os argumentos: {\"A1\": \"Total\", \"B1\": \"=SOMA(B2:B9)\"}.", inputSchema: { type: "object", properties: { aba, celulas: { type: "object", additionalProperties: { type: ["string", "number", "boolean", "null"] } } }, required: ["celulas"] } },
  { name: "escrever_matriz", description: "Escreve uma tabela (lista de linhas) a partir de uma célula.", inputSchema: { type: "object", properties: { aba, inicio: { type: "string" }, linhas: { type: "array", items: { type: "array" } } }, required: ["inicio", "linhas"] } },
  { name: "limpar", description: "Apaga o conteúdo de um intervalo (o formato fica).", inputSchema: { type: "object", properties: { aba, intervalo: { type: "string" } }, required: ["intervalo"] } },
  { name: "nova_aba", description: "Acrescenta uma aba no fim.", inputSchema: { type: "object", properties: { nome: { type: "string" } }, required: ["nome"] } },
  { name: "inserir_linhas", description: "Insere linhas vazias antes das indicadas (\"3\" ou \"3:5\" = três linhas). Fórmulas acompanham.", inputSchema: { type: "object", properties: { aba, linhas: { type: "string" } }, required: ["linhas"] } },
  { name: "excluir_linhas", description: "Exclui linhas (\"3\" ou \"3:5\"); as de baixo sobem.", inputSchema: { type: "object", properties: { aba, linhas: { type: "string" } }, required: ["linhas"] } },
  { name: "inserir_colunas", description: "Insere colunas vazias antes das indicadas (\"B\" ou \"B:C\").", inputSchema: { type: "object", properties: { aba, colunas: { type: "string" } }, required: ["colunas"] } },
  { name: "excluir_colunas", description: "Exclui colunas (\"B\" ou \"B:C\"); as da direita vêm para a esquerda.", inputSchema: { type: "object", properties: { aba, colunas: { type: "string" } }, required: ["colunas"] } },
  { name: "excluir_aba", description: "Exclui uma aba inteira.", inputSchema: { type: "object", properties: { nome: { type: "string" } }, required: ["nome"] } },
  { name: "formatar", description: "Formata um intervalo: negrito, italico, sublinhado, cor (da letra), fundo, formato (código do Excel: \"0.00\", \"#,##0\", \"0%\", \"dd/mm/yyyy\"), alinhamento (esquerda, centro, direita), tamanho, fonte, quebra, bordas (todas ou nenhuma). Cores: #RRGGBB ou nome (vermelho, azul, verde, amarelo…).", inputSchema: { type: "object", properties: { aba, intervalo: { type: "string" }, negrito: { type: "boolean" }, italico: { type: "boolean" }, sublinhado: { type: "boolean" }, cor: { type: "string" }, fundo: { type: ["string", "null"] }, formato: { type: "string" }, alinhamento: { type: "string", enum: ["esquerda", "centro", "direita", "geral"] }, tamanho: { type: "number" }, fonte: { type: "string" }, quebra: { type: "boolean" }, bordas: { type: "string", enum: ["todas", "nenhuma"] } }, required: ["intervalo"] } },
  { name: "classificar", description: "Classifica as linhas de um intervalo pela coluna indicada (letra). Com cabecalho (padrão), a 1ª linha fica no lugar.", inputSchema: { type: "object", properties: { aba, intervalo: { type: "string" }, coluna: { type: "string" }, crescente: { type: "boolean" }, cabecalho: { type: "boolean" } }, required: ["intervalo", "coluna"] } },
  { name: "mesclar", description: "Mescla as células de um intervalo (ou desfaz a mesclagem com desfazer_mesclagem: true).", inputSchema: { type: "object", properties: { aba, intervalo: { type: "string" }, desfazer_mesclagem: { type: "boolean" } }, required: ["intervalo"] } },
  { name: "largura_colunas", description: "Largura das colunas (\"B\" ou \"B:D\") em pixels (64 é o padrão).", inputSchema: { type: "object", properties: { aba, colunas: { type: "string" }, pixels: { type: "number" } }, required: ["colunas", "pixels"] } },
  { name: "congelar", description: "Congela as linhas acima e as colunas à esquerda da célula (\"B2\" congela a linha 1 e a coluna A). Sem célula, descongela.", inputSchema: { type: "object", properties: { aba, celula: { type: ["string", "null"] } } } },
  { name: "renomear_aba", description: "Muda o nome de uma aba.", inputSchema: { type: "object", properties: { aba: { type: "string" }, novo_nome: { type: "string" } }, required: ["aba", "novo_nome"] } },
  { name: "criar_tabela", description: "Formata um intervalo como tabela (cabeçalho na 1ª linha, filtro e linhas em faixas).", inputSchema: { type: "object", properties: { aba, intervalo: { type: "string" }, nome: { type: "string" } }, required: ["intervalo"] } },
  { name: "lista_suspensa", description: "Validação de dados: as células do intervalo só aceitam os itens da lista (com seta para escolher).", inputSchema: { type: "object", properties: { aba, intervalo: { type: "string" }, itens: { type: "array", items: { type: "string" } } }, required: ["intervalo", "itens"] } },
  { name: "realcar", description: "Formatação condicional: realça as células do intervalo que cumprem a condição. operador: maior, menor, igual, diferente, maiorOuIgual, menorOuIgual, entre (com valor2).", inputSchema: { type: "object", properties: { aba, intervalo: { type: "string" }, operador: { type: "string", enum: ["maior", "menor", "igual", "diferente", "maiorOuIgual", "menorOuIgual", "entre"] }, valor: { type: "string" }, valor2: { type: "string" }, fundo: { type: "string" }, cor: { type: "string" }, negrito: { type: "boolean" } }, required: ["intervalo", "operador", "valor"] } },
  { name: "localizar", description: "Células que contêm o texto procurado.", inputSchema: { type: "object", properties: { aba, termo: { type: "string" } }, required: ["termo"] } },
  { name: "desfazer", description: "Desfaz a última mudança.", inputSchema: { type: "object", properties: {} } },
  { name: "refazer", description: "Refaz a última mudança desfeita.", inputSchema: { type: "object", properties: {} } },
  { name: "salvar", description: "Grava a planilha. Formato pela extensão (.xlsx, .xls, .xlsb, .ods, .csv); no .csv vai só uma aba. Com \"senha\", grava o .xlsx com senha para abrir.", inputSchema: { type: "object", properties: { caminho: { type: "string" }, aba, senha: { type: "string" } }, required: ["caminho"] } },
];

type Args = Record<string, unknown>;

/** Ferramentas que só leem: as outras mudam a planilha (quem usa pode pedir confirmação antes). */
export const SO_LEITURA = new Set(["abas", "ler", "localizar"]);
const texto = (a: Args, k: string): string | undefined => (typeof a[k] === "string" ? (a[k] as string) : undefined);
const exigir = (a: Args, k: string): string => {
  const v = texto(a, k);
  if (!v) throw new Error(`Falta o argumento "${k}".`);
  return v;
};
const formatoDe = (caminho: string): FormatoSaida => {
  const ext = /\.(\w+)$/.exec(caminho)?.[1]?.toLowerCase();
  if (ext === "ods" || ext === "csv" || ext === "xls" || ext === "xlsb") return ext;
  if (ext === "xlsx" || ext === "xlsm") return "xlsx";
  throw new Error("Salvar só em .xlsx, .xls, .xlsb, .ods ou .csv.");
};

/**
 * A leitura para o agente: só as células preenchidas, cada uma pelo endereço ("C20": 30). Uma matriz
 * obriga o modelo a contar colunas, e ele erra (chamava de B a coluna C).
 */
export function porEndereco(r: Leitura): { aba: string; intervalo: string; celulas: Record<string, unknown> } {
  const [inicio = "A1"] = r.intervalo.split(":");
  const m = /^([A-Z]+)(\d+)$/.exec(inicio)!;
  const c0 = colunaParaIndice(m[1]!);
  const l0 = Number(m[2]);
  const celulas: Record<string, unknown> = {};
  r.valores.forEach((linha, i) =>
    linha.forEach((v, j) => {
      const f = r.formulas[i]![j]!;
      const t = r.textos[i]![j]!;
      if (v === null && !f && !t) return;
      const ref = `${indiceParaColuna(c0 + j)}${l0 + i}`;
      // só o valor quando basta; com fórmula ou formato (R$, data…), os três
      celulas[ref] = !f && (t === "" || t === String(v)) ? v : { valor: v, texto: t, ...(f ? { formula: f } : {}) };
    }),
  );
  return { aba: r.aba, intervalo: r.intervalo, celulas };
}

export class ServidorMcp {
  #sessao: SessaoPlanilha | null = null;
  readonly #disco: Disco;

  constructor(disco: Disco, sessao?: SessaoPlanilha) {
    this.#disco = disco;
    this.#sessao = sessao ?? null;
  }

  get sessao(): SessaoPlanilha | null {
    return this.#sessao;
  }

  #aberta(): SessaoPlanilha {
    if (!this.#sessao) throw new Error('Nenhuma planilha aberta: use "abrir" ou "nova".');
    return this.#sessao;
  }

  async #chamar(nome: string, a: Args): Promise<unknown> {
    switch (nome) {
      case "abrir": {
        const caminho = exigir(a, "caminho");
        this.#sessao = await SessaoPlanilha.abrir(await this.#disco.ler(caminho), caminho, texto(a, "senha"));
        return { abas: this.#sessao.abas() };
      }
      case "nova":
        this.#sessao = SessaoPlanilha.nova(texto(a, "aba"));
        return { abas: this.#sessao.abas() };
      case "abas":
        return this.#aberta().abas();
      case "ler":
        return porEndereco(this.#aberta().ler(texto(a, "aba"), texto(a, "intervalo")));
      case "escrever": {
        const celulas = a["celulas"];
        if (!celulas || typeof celulas !== "object" || Array.isArray(celulas)) throw new Error('"celulas" deve ser um objeto, como {"A1": "texto"}.');
        this.#aberta().escrever(celulas as Record<string, string>, texto(a, "aba"));
        return this.#releitura(Object.keys(celulas), texto(a, "aba"));
      }
      case "escrever_matriz": {
        const linhas = a["linhas"];
        if (!Array.isArray(linhas) || !linhas.every(Array.isArray)) throw new Error('"linhas" deve ser uma lista de listas.');
        this.#aberta().escreverMatriz(exigir(a, "inicio"), linhas as Array<Array<string>>, texto(a, "aba"));
        return "ok";
      }
      case "limpar":
        this.#aberta().limpar(exigir(a, "intervalo"), texto(a, "aba"));
        return "ok";
      case "nova_aba":
        this.#aberta().novaAba(exigir(a, "nome"));
        return { abas: this.#aberta().abas() };
      case "inserir_linhas":
      case "excluir_linhas":
        this.#aberta().estrutura(nome.startsWith("inserir") ? "inserir" : "excluir", exigir(a, "linhas"), texto(a, "aba"));
        return "ok";
      case "inserir_colunas":
      case "excluir_colunas":
        this.#aberta().estrutura(nome.startsWith("inserir") ? "inserir" : "excluir", exigir(a, "colunas"), texto(a, "aba"));
        return "ok";
      case "excluir_aba":
        this.#aberta().excluirAba(exigir(a, "nome"));
        return { abas: this.#aberta().abas() };
      case "formatar": {
        const f: Formatacao = {};
        for (const k of ["negrito", "italico", "sublinhado", "quebra"] as const) if (typeof a[k] === "boolean") f[k] = a[k] as boolean;
        for (const k of ["cor", "formato", "fonte"] as const) if (typeof a[k] === "string") f[k] = a[k] as string;
        if (typeof a["fundo"] === "string" || a["fundo"] === null) f.fundo = a["fundo"] as string | null;
        if (typeof a["tamanho"] === "number") f.tamanho = a["tamanho"] as number;
        if (a["alinhamento"] === "esquerda" || a["alinhamento"] === "centro" || a["alinhamento"] === "direita" || a["alinhamento"] === "geral") f.alinhamento = a["alinhamento"];
        if (a["bordas"] === "todas" || a["bordas"] === "nenhuma") f.bordas = a["bordas"];
        this.#aberta().formatar(exigir(a, "intervalo"), f, texto(a, "aba"));
        return "ok";
      }
      case "classificar":
        this.#aberta().classificar(exigir(a, "intervalo"), exigir(a, "coluna"), a["crescente"] !== false, a["cabecalho"] !== false, texto(a, "aba"));
        return "ok";
      case "mesclar":
        this.#aberta().mesclar(exigir(a, "intervalo"), a["desfazer_mesclagem"] !== true, texto(a, "aba"));
        return "ok";
      case "largura_colunas":
        if (typeof a["pixels"] !== "number") throw new Error('Falta o argumento "pixels".');
        this.#aberta().larguraDasColunas(exigir(a, "colunas"), a["pixels"] as number, texto(a, "aba"));
        return "ok";
      case "congelar":
        this.#aberta().congelar(texto(a, "celula") ?? null, texto(a, "aba"));
        return "ok";
      case "renomear_aba":
        this.#aberta().renomearAba(exigir(a, "aba"), exigir(a, "novo_nome"));
        return { abas: this.#aberta().abas() };
      case "criar_tabela":
        return { tabela: this.#aberta().criarTabela(exigir(a, "intervalo"), texto(a, "nome"), texto(a, "aba")) };
      case "lista_suspensa": {
        const itens = a["itens"];
        if (!Array.isArray(itens) || !itens.length) throw new Error('"itens" deve ser uma lista com pelo menos um item.');
        this.#aberta().validacaoLista(exigir(a, "intervalo"), itens.map(String), texto(a, "aba"));
        return "ok";
      }
      case "realcar": {
        const op = exigir(a, "operador") as OperadorRealce;
        if (!["maior", "menor", "igual", "diferente", "maiorOuIgual", "menorOuIgual", "entre"].includes(op)) throw new Error(`Operador desconhecido: ${op}`);
        const estilo = { ...(texto(a, "fundo") ? { fundo: texto(a, "fundo")! } : {}), ...(texto(a, "cor") ? { cor: texto(a, "cor")! } : {}), ...(a["negrito"] === true ? { negrito: true } : {}) };
        this.#aberta().realcar(exigir(a, "intervalo"), op, exigir(a, "valor"), texto(a, "valor2"), estilo, texto(a, "aba"));
        return "ok";
      }
      case "localizar":
        return this.#aberta().localizar(exigir(a, "termo"), texto(a, "aba"));
      case "desfazer":
        return this.#aberta().desfazer() ? "desfeito" : "nada para desfazer";
      case "refazer":
        return this.#aberta().refazer() ? "refeito" : "nada para refazer";
      case "salvar": {
        const caminho = exigir(a, "caminho");
        const senha = texto(a, "senha");
        if (senha && formatoDe(caminho) !== "xlsx") throw new Error("Com senha, só .xlsx.");
        const bytes = senha ? await this.#aberta().salvarComSenha(senha) : this.#aberta().salvar(formatoDe(caminho), texto(a, "aba"));
        await this.#disco.gravar(caminho, bytes);
        return { caminho, bytes: bytes.length };
      }
      default:
        throw new Error(`Ferramenta desconhecida: ${nome}`);
    }
  }

  /** Depois de escrever: o valor calculado de cada célula escrita (o agente vê na hora se a fórmula deu erro). */
  #releitura(refs: string[], nomeDaAba?: string): Record<string, unknown> {
    const s = this.#aberta();
    const saida: Record<string, unknown> = {};
    for (const ref of refs.slice(0, 200)) saida[ref.toUpperCase()] = s.ler(nomeDaAba, ref).valores[0]?.[0] ?? null;
    return saida;
  }

  /** Uma mensagem JSON-RPC; devolve a resposta (null para notificações). */
  async tratar(msg: { jsonrpc?: string; id?: number | string | null; method?: string; params?: Args }): Promise<object | null> {
    const id = msg.id ?? null;
    const notificacao = msg.id === undefined;
    const ok = (result: unknown): object => ({ jsonrpc: "2.0", id, result });
    try {
      switch (msg.method) {
        case "initialize":
          return ok({
            protocolVersion: typeof msg.params?.["protocolVersion"] === "string" ? msg.params["protocolVersion"] : "2025-06-18",
            capabilities: { tools: {} },
            serverInfo: { name: "u2-sheet", version: "0.7.10" },
          });
        case "notifications/initialized":
        case "notifications/cancelled":
          return null;
        case "ping":
          return ok({});
        case "tools/list":
          return ok({ tools: FERRAMENTAS });
        case "tools/call": {
          const nome = String(msg.params?.["name"] ?? "");
          const args = (msg.params?.["arguments"] ?? {}) as Args;
          try {
            const r = await this.#chamar(nome, args);
            return ok({ content: [{ type: "text", text: typeof r === "string" ? r : JSON.stringify(r) }] });
          } catch (e) {
            // erro da ferramenta vai como resultado, para o agente ler e corrigir
            return ok({ content: [{ type: "text", text: e instanceof Error ? e.message : String(e) }], isError: true });
          }
        }
        default:
          if (notificacao) return null;
          return { jsonrpc: "2.0", id, error: { code: -32601, message: `Método desconhecido: ${String(msg.method)}` } };
      }
    } catch (e) {
      return { jsonrpc: "2.0", id, error: { code: -32603, message: e instanceof Error ? e.message : String(e) } };
    }
  }
}

import { ServidorMcp, SO_LEITURA } from "./mcp";

/**
 * Assistente de IA dentro da planilha: manda o pedido a um modelo compatível com a API da OpenAI
 * (vLLM, Ollama, OpenAI…) com as ferramentas do servidor MCP do U2 e executa o que ele pedir na
 * planilha aberta. Cada mudança passa pelo visualizador: aparece na hora e o Ctrl+Z desfaz.
 */
export interface OpcoesAssistente {
  /** Endereço do servidor, como "http://10.120.191.20:8000" (com ou sem "/v1"). */
  url: string;
  /** Sem ele: o primeiro de /v1/models. */
  modelo?: string;
  chave?: string;
  /** Rodadas de ferramenta antes de desistir. */
  maxPassos?: number;
  /** A cada ferramenta chamada (para mostrar o andamento). */
  aoPasso?: (p: { ferramenta: string; argumentos: unknown; resultado: string; erro: boolean }) => void;
  /**
   * Antes de cada ferramenta que muda a planilha (escrever, limpar, excluir…), como no Levi Chat:
   * true faz, false não faz (o modelo fica sabendo que a pessoa recusou). Sem ele, faz direto.
   */
  confirmar?: (p: { ferramenta: string; argumentos: Record<string, unknown>; descricao: string }) => Promise<boolean>;
  sinal?: AbortSignal;
  /** Para testes. */
  fetch?: typeof fetch;
}

export interface Mensagem {
  role: "system" | "user" | "assistant" | "tool";
  content: string | null;
  tool_calls?: Array<{ id: string; type: "function"; function: { name: string; arguments: string } }>;
  tool_call_id?: string;
}

/** Tamanho máximo do pedido (o campo do painel tem o mesmo limite). */
export const MAX_PEDIDO = 255;

/** Ferramentas que não fazem sentido na tela: abrir, criar e salvar arquivo ficam com a pessoa. */
const SO_FORA_DA_TELA = new Set(["abrir", "nova", "salvar"]);

const INSTRUCAO = `Você é o assistente de uma planilha aberta na tela (U2 Sheet). Use as ferramentas para ler antes de mudar.
Fórmulas em português do Brasil, com ";" entre os argumentos e vírgula decimal (=SOMA(B2:B9); =SE(A1>0;"sim";"não")).
Toda mudança é mostrada à pessoa, que autoriza ou não: faça uma mudança por vez, agrupando o que for do mesmo pedido numa chamada só.
Leia só o necessário (intervalos pequenos). Depois de mudar, confira o resultado. Responda em português, curto, dizendo o que mudou e onde.`;

/** O que a ferramenta vai fazer, em português, para a pessoa decidir. */
export function descrever(nome: string, a: Record<string, unknown>): string {
  const naAba = typeof a["aba"] === "string" && a["aba"] ? ` na aba "${a["aba"]}"` : "";
  const celulas = a["celulas"] && typeof a["celulas"] === "object" ? Object.entries(a["celulas"] as object) : [];
  switch (nome) {
    case "escrever":
      return `Escrever${naAba}:\n${celulas.slice(0, 12).map(([k, v]) => `${k.toUpperCase()} ← ${v === null || v === "" ? "(vazio)" : String(v)}`).join("\n")}${celulas.length > 12 ? `\n… e mais ${celulas.length - 12}` : ""}`;
    case "escrever_matriz": {
      const linhas = Array.isArray(a["linhas"]) ? (a["linhas"] as unknown[][]) : [];
      return `Escrever uma tabela de ${linhas.length} linha(s) a partir de ${String(a["inicio"] ?? "?").toUpperCase()}${naAba}.`;
    }
    case "limpar":
      return `Apagar o conteúdo de ${String(a["intervalo"] ?? "?").toUpperCase()}${naAba}.`;
    case "inserir_linhas":
      return `Inserir linha(s) ${String(a["linhas"] ?? "?")}${naAba}.`;
    case "excluir_linhas":
      return `EXCLUIR a(s) linha(s) ${String(a["linhas"] ?? "?")}${naAba}.`;
    case "inserir_colunas":
      return `Inserir coluna(s) ${String(a["colunas"] ?? "?").toUpperCase()}${naAba}.`;
    case "excluir_colunas":
      return `EXCLUIR a(s) coluna(s) ${String(a["colunas"] ?? "?").toUpperCase()}${naAba}.`;
    case "nova_aba":
      return `Criar a aba "${String(a["nome"] ?? "?")}".`;
    case "excluir_aba":
      return `EXCLUIR a aba "${String(a["nome"] ?? "?")}" inteira.`;
    case "formatar": {
      const o: string[] = [];
      if (a["negrito"] !== undefined) o.push(a["negrito"] ? "negrito" : "sem negrito");
      if (a["italico"] !== undefined) o.push(a["italico"] ? "itálico" : "sem itálico");
      if (a["sublinhado"] !== undefined) o.push(a["sublinhado"] ? "sublinhado" : "sem sublinhado");
      if (a["cor"]) o.push(`letra ${String(a["cor"])}`);
      if (a["fundo"] !== undefined) o.push(a["fundo"] ? `fundo ${String(a["fundo"])}` : "sem fundo");
      if (a["formato"]) o.push(`formato ${String(a["formato"])}`);
      if (a["alinhamento"]) o.push(`alinhado ${String(a["alinhamento"])}`);
      if (a["tamanho"]) o.push(`tamanho ${String(a["tamanho"])}`);
      if (a["fonte"]) o.push(`fonte ${String(a["fonte"])}`);
      if (a["quebra"] !== undefined) o.push(a["quebra"] ? "quebrar texto" : "sem quebra");
      if (a["bordas"]) o.push(a["bordas"] === "todas" ? "todas as bordas" : "sem bordas");
      return `Formatar ${String(a["intervalo"] ?? "?").toUpperCase()}${naAba}: ${o.join(", ") || "(nada)"}.`;
    }
    case "classificar":
      return `Classificar ${String(a["intervalo"] ?? "?").toUpperCase()}${naAba} pela coluna ${String(a["coluna"] ?? "?").toUpperCase()}, ${a["crescente"] === false ? "do maior para o menor" : "do menor para o maior"}.`;
    case "mesclar":
      return `${a["desfazer_mesclagem"] ? "Desfazer a mesclagem de" : "Mesclar"} ${String(a["intervalo"] ?? "?").toUpperCase()}${naAba}.`;
    case "largura_colunas":
      return `Largura das colunas ${String(a["colunas"] ?? "?").toUpperCase()}${naAba}: ${String(a["pixels"] ?? "?")} px.`;
    case "congelar":
      return a["celula"] ? `Congelar painéis em ${String(a["celula"]).toUpperCase()}${naAba}.` : `Descongelar painéis${naAba}.`;
    case "renomear_aba":
      return `Renomear a aba "${String(a["aba"] ?? "?")}" para "${String(a["novo_nome"] ?? "?")}".`;
    case "criar_tabela":
      return `Formatar ${String(a["intervalo"] ?? "?").toUpperCase()}${naAba} como tabela.`;
    case "lista_suspensa":
      return `Lista suspensa em ${String(a["intervalo"] ?? "?").toUpperCase()}${naAba}: ${Array.isArray(a["itens"]) ? (a["itens"] as unknown[]).join(", ") : "?"}.`;
    case "realcar":
      return `Realçar em ${String(a["intervalo"] ?? "?").toUpperCase()}${naAba} as células ${String(a["operador"] ?? "?")} ${String(a["valor"] ?? "?")}${a["valor2"] ? ` e ${String(a["valor2"])}` : ""}.`;
    case "desfazer":
      return "Desfazer a última mudança.";
    case "refazer":
      return "Refazer a última mudança desfeita.";
    default:
      return `${nome} ${JSON.stringify(a)}`;
  }
}

const base = (url: string): string => url.replace(/\/+$/, "").replace(/\/v1$/, "");

export async function primeiroModelo(url: string, f: typeof fetch = fetch, chave?: string): Promise<string> {
  const r = await f(`${base(url)}/v1/models`, chave ? { headers: { Authorization: `Bearer ${chave}` } } : {});
  if (!r.ok) throw new Error(`O servidor de IA respondeu ${r.status}.`);
  const id = ((await r.json()) as { data?: Array<{ id: string }> }).data?.[0]?.id;
  if (!id) throw new Error("O servidor de IA não tem modelo.");
  return id;
}

/** Continua a conversa: `historico` recebe as mensagens novas (o pedido, as ferramentas e a resposta). */
export async function perguntarAoAssistente(servidor: ServidorMcp, pedido: string, historico: Mensagem[], o: OpcoesAssistente): Promise<string> {
  if (pedido.length > MAX_PEDIDO) throw new Error(`O pedido passa de ${MAX_PEDIDO} caracteres. Resuma ou divida em partes.`);
  const f = o.fetch ?? fetch.bind(globalThis);
  const modelo = o.modelo || (await primeiroModelo(o.url, f, o.chave));
  const lista = (await servidor.tratar({ jsonrpc: "2.0", id: 0, method: "tools/list" })) as { result: { tools: Array<{ name: string; description: string; inputSchema: object }> } };
  const tools = lista.result.tools
    .filter((t) => !SO_FORA_DA_TELA.has(t.name))
    .map((t) => ({ type: "function" as const, function: { name: t.name, description: t.description, parameters: t.inputSchema } }));
  if (!historico.length) historico.push({ role: "system", content: INSTRUCAO });
  historico.push({ role: "user", content: pedido });
  for (let passo = 0; passo < (o.maxPassos ?? 12); passo++) {
    const r = await f(`${base(o.url)}/v1/chat/completions`, {
      method: "POST",
      headers: { "Content-Type": "application/json", ...(o.chave ? { Authorization: `Bearer ${o.chave}` } : {}) },
      body: JSON.stringify({ model: modelo, messages: historico, tools, temperature: 0.2, max_tokens: 2000 }),
      ...(o.sinal ? { signal: o.sinal } : {}),
    });
    if (!r.ok) throw new Error(`O servidor de IA respondeu ${r.status}: ${(await r.text()).slice(0, 300)}`);
    const msg = ((await r.json()) as { choices?: Array<{ message: Mensagem }> }).choices?.[0]?.message;
    if (!msg) throw new Error("Resposta vazia do servidor de IA.");
    historico.push({ role: "assistant", content: msg.content ?? null, ...(msg.tool_calls?.length ? { tool_calls: msg.tool_calls } : {}) });
    if (!msg.tool_calls?.length) return msg.content ?? "";
    for (const chamada of msg.tool_calls) {
      if (o.sinal?.aborted) throw new DOMException("Interrompido", "AbortError");
      let argumentos: unknown = {};
      let resultado: string;
      let erro = false;
      try {
        argumentos = JSON.parse(chamada.function.arguments || "{}");
      } catch {
        argumentos = null;
      }
      if (argumentos === null || SO_FORA_DA_TELA.has(chamada.function.name)) {
        resultado = argumentos === null ? "Argumentos não são JSON válido." : "Essa ferramenta não está disponível na tela.";
        erro = true;
      } else if (o.confirmar && !SO_LEITURA.has(chamada.function.name) && !(await o.confirmar({ ferramenta: chamada.function.name, argumentos: argumentos as Record<string, unknown>, descricao: descrever(chamada.function.name, argumentos as Record<string, unknown>) }))) {
        resultado = "A pessoa NÃO autorizou esta mudança. Não tente de novo do mesmo jeito; pergunte o que ela prefere.";
        erro = true;
      } else {
        const res = (await servidor.tratar({ jsonrpc: "2.0", id: chamada.id, method: "tools/call", params: { name: chamada.function.name, arguments: argumentos as Record<string, unknown> } })) as { result: { content: Array<{ text: string }>; isError?: boolean } };
        resultado = res.result.content[0]?.text ?? "";
        erro = !!res.result.isError;
      }
      o.aoPasso?.({ ferramenta: chamada.function.name, argumentos, resultado, erro });
      historico.push({ role: "tool", tool_call_id: chamada.id, content: resultado.slice(0, 20000) });
    }
  }
  return "Parei: foram muitos passos. Peça de novo, em partes menores.";
}

import { describe, expect, it } from "vitest";
import { descrever, perguntarAoAssistente, type Mensagem } from "../src/assistente";
import { SessaoPlanilha } from "../src/automacao";
import { ServidorMcp } from "../src/mcp";

/** Servidor de IA de mentira: devolve as respostas na ordem e guarda o que recebeu. */
function falso(respostas: Array<Partial<Mensagem>>) {
  const recebidos: Array<{ messages: Mensagem[]; tools: Array<{ function: { name: string } }> }> = [];
  const f = (async (_url: string, init?: { body?: string }) => {
    recebidos.push(JSON.parse(init!.body!));
    const message = respostas.shift() ?? { role: "assistant", content: "fim" };
    return new Response(JSON.stringify({ choices: [{ message }] }));
  }) as unknown as typeof fetch;
  return { f, recebidos };
}
const chamada = (name: string, args: object) => ({ role: "assistant" as const, content: null, tool_calls: [{ id: name, type: "function" as const, function: { name, arguments: JSON.stringify(args) } }] });
const disco = { ler: () => Promise.reject(new Error("x")), gravar: () => Promise.reject(new Error("x")) };

describe("assistente de IA na planilha", () => {
  it("lê sem perguntar; muda só depois de a pessoa autorizar", async () => {
    const s = SessaoPlanilha.nova();
    s.escrever({ A1: 5 });
    const { f, recebidos } = falso([chamada("ler", { intervalo: "A1" }), chamada("escrever", { celulas: { A2: "=A1*2" } }), { role: "assistant", content: "Pronto." }]);
    const pedidos: string[] = [];
    const r = await perguntarAoAssistente(new ServidorMcp(disco, s), "dobre A1 em A2", [], {
      url: "http://ia:8000/v1",
      modelo: "m",
      fetch: f,
      confirmar: async (p) => (pedidos.push(p.descricao), true),
    });
    expect(r).toBe("Pronto.");
    expect(pedidos).toEqual(["Escrever:\nA2 ← =A1*2"]);
    expect(s.ler(undefined, "A2").valores[0]![0]).toBe(10);
    // abrir, nova e salvar não vão para o modelo na tela
    expect(recebidos[0]!.tools.map((t) => t.function.name)).not.toContain("salvar");
    expect(recebidos[1]!.messages.at(-1)!.content).toContain('"A1":5');
  });

  it("recusado: não muda nada e o modelo fica sabendo", async () => {
    const s = SessaoPlanilha.nova();
    s.escreverMatriz("A1", [[1], [2], [3]]);
    const { f, recebidos } = falso([chamada("excluir_linhas", { linhas: "1:2" }), { role: "assistant", content: "Tudo bem, não excluí." }]);
    const r = await perguntarAoAssistente(new ServidorMcp(disco, s), "apague as linhas 1 e 2", [], { url: "http://ia:8000", modelo: "m", fetch: f, confirmar: async () => false });
    expect(r).toBe("Tudo bem, não excluí.");
    expect(s.ler(undefined, "A1:A3").valores).toEqual([[1], [2], [3]]);
    expect(recebidos[1]!.messages.at(-1)!.content).toContain("NÃO autorizou");
  });

  it("pedido acima de 255 caracteres é recusado antes de ir ao servidor", async () => {
    const { f, recebidos } = falso([]);
    await expect(perguntarAoAssistente(new ServidorMcp(disco, SessaoPlanilha.nova()), "x".repeat(256), [], { url: "http://ia", modelo: "m", fetch: f })).rejects.toThrow(/255/);
    expect(recebidos.length).toBe(0);
  });

  it("descreve as mudanças em português", () => {
    expect(descrever("excluir_colunas", { colunas: "b:c", aba: "Vendas" })).toBe('EXCLUIR a(s) coluna(s) B:C na aba "Vendas".');
    expect(descrever("limpar", { intervalo: "a1:b2" })).toBe("Apagar o conteúdo de A1:B2.");
  });
});

describe("linhas, colunas e abas sem tela", () => {
  it("excluir linha leva as fórmulas junto; inserir coluna também; desfazer volta", () => {
    const s = SessaoPlanilha.nova();
    s.escreverMatriz("A1", [[1], [2], [3]]);
    s.escrever({ B1: "=SOMA(A1:A3)" });
    s.estrutura("excluir", "2");
    expect(s.ler(undefined, "B1").formulas[0]![0]).toBe("=SOMA(A1:A2)");
    expect(s.ler(undefined, "B1").valores[0]![0]).toBe(4);
    s.estrutura("inserir", "A");
    expect(s.ler(undefined, "C1").formulas[0]![0]).toBe("=SOMA(B1:B2)");
    s.desfazer();
    s.desfazer();
    expect(s.ler(undefined, "B1").valores[0]![0]).toBe(6);
    expect(() => s.estrutura("excluir", "A1")).toThrow(/linhas/);
    s.novaAba("X");
    s.excluirAba("X");
    expect(s.abas().length).toBe(1);
    expect(() => s.excluirAba("Planilha1")).toThrow(/pelo menos uma/);
  });
});

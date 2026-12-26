import { describe, expect, it } from "vitest";
import { lerIntervalo, SessaoPlanilha } from "../src/automacao";
import { lerArquivo } from "../src/arquivo";
import { ServidorMcp } from "../src/mcp";

describe("SessaoPlanilha (sem tela)", () => {
  it("escreve como se digitasse, recalcula, desfaz e refaz", () => {
    const s = SessaoPlanilha.nova("Dados");
    s.escreverMatriz("A1", [["Nome", "Valor"], ["A", 5], ["B", 7.5]]);
    s.escrever({ B4: "=SOMA(B2:B3)", C2: "15/03/2023" });
    const r = s.ler("Dados", "A1:C4");
    expect(r.valores[3]![1]).toBe(12.5);
    expect(r.formulas[3]![1]).toBe("=SOMA(B2:B3)");
    expect(r.textos[1]![2]).toBe("15/03/2023");
    expect(r.intervalo).toBe("A1:C4");
    s.escrever({ B2: 10 });
    expect(s.ler(undefined, "B4").valores[0]![0]).toBe(17.5);
    expect(s.desfazer()).toBe(true);
    expect(s.ler(undefined, "B4").valores[0]![0]).toBe(12.5);
    expect(s.refazer()).toBe(true);
    expect(s.ler(undefined, "B4").valores[0]![0]).toBe(17.5);
  });

  it("limpar, localizar, nova aba e erros claros", () => {
    const s = SessaoPlanilha.nova();
    s.escreverMatriz("A1", [["maçã", 1], ["pera", 2]]);
    expect(s.localizar("pera")).toEqual(["A2"]);
    s.limpar("A1:B1");
    expect(s.ler(undefined, "A1:B1").valores).toEqual([[null, null]]);
    s.novaAba("Resumo");
    expect(s.abas().map((a) => a.nome)).toEqual(["Planilha1", "Resumo"]);
    expect(() => s.aba("Nada")).toThrow(/Aba não encontrada/);
    expect(() => s.ler(undefined, "A1:ZZ100000")).toThrow(/grande demais/);
  });

  it("salva e o arquivo volta igual", () => {
    const s = SessaoPlanilha.nova();
    s.escrever({ A1: "x", A2: "=1+1" });
    const p = lerArquivo(s.salvar("xlsx"));
    expect(new SessaoPlanilha(p).ler(undefined, "A1:A2").valores).toEqual([["x"], [2]]);
  });

  it("intervalos: célula, coluna inteira e linha inteira", () => {
    const aba = { linhas: 10, colunas: 4 } as never;
    expect(lerIntervalo("b2", aba)).toEqual({ l1: 1, c1: 1, l2: 1, c2: 1 });
    expect(lerIntervalo("C:C", aba)).toEqual({ l1: 0, c1: 2, l2: 9, c2: 2 });
    expect(lerIntervalo("3:3", aba)).toEqual({ l1: 2, c1: 0, l2: 2, c2: 3 });
    expect(() => lerIntervalo("1A", aba)).toThrow(/inválida/);
  });
});

describe("servidor MCP", () => {
  const arquivos = new Map<string, Uint8Array>();
  const disco = { ler: async (c: string) => arquivos.get(c) ?? Promise.reject(new Error("não existe")), gravar: async (c: string, b: Uint8Array) => void arquivos.set(c, b) };
  const chamar = async (s: ServidorMcp, name: string, args: object = {}) => (await s.tratar({ jsonrpc: "2.0", id: 1, method: "tools/call", params: { name, arguments: args } })) as { result: { content: Array<{ text: string }>; isError?: boolean } };

  it("initialize e tools/list", async () => {
    const s = new ServidorMcp(disco);
    const ini = (await s.tratar({ jsonrpc: "2.0", id: 1, method: "initialize", params: { protocolVersion: "2025-06-18" } })) as { result: { capabilities: object } };
    expect(ini.result.capabilities).toEqual({ tools: {} });
    expect(await s.tratar({ jsonrpc: "2.0", method: "notifications/initialized" })).toBeNull();
    const lista = (await s.tratar({ jsonrpc: "2.0", id: 2, method: "tools/list" })) as { result: { tools: Array<{ name: string }> } };
    expect(lista.result.tools.map((t) => t.name)).toContain("escrever");
    const nada = (await s.tratar({ jsonrpc: "2.0", id: 3, method: "nao/existe" })) as { error: { code: number } };
    expect(nada.error.code).toBe(-32601);
  });

  it("nova, escrever (devolve o valor calculado), salvar e abrir de novo", async () => {
    const s = new ServidorMcp(disco);
    expect((await chamar(s, "ler")).result.isError).toBe(true); // nada aberto ainda
    await chamar(s, "nova");
    await chamar(s, "escrever", { celulas: { A1: 2, A2: "=A1*10" } });
    const r = await chamar(s, "escrever", { celulas: { A3: "=A2+1" } });
    expect(JSON.parse(r.result.content[0]!.text)).toEqual({ A3: 21 });
    await chamar(s, "salvar", { caminho: "/x/a.xlsx" });
    const outro = new ServidorMcp(disco);
    await chamar(outro, "abrir", { caminho: "/x/a.xlsx" });
    const lido = JSON.parse((await chamar(outro, "ler", { intervalo: "A1:B3" })).result.content[0]!.text);
    // pelo endereço (sem a coluna B vazia), para o modelo não errar a coluna
    expect(lido.celulas).toEqual({ A1: 2, A2: { valor: 20, texto: "20", formula: "=A1*10" }, A3: { valor: 21, texto: "21", formula: "=A2+1" } });
    const erro = await chamar(outro, "salvar", { caminho: "/x/a.pdf" });
    expect(erro.result.isError).toBe(true);
  });
});

describe("comandos da faixa sem tela (e pelo MCP)", () => {
  const nova = () => {
    const s = SessaoPlanilha.nova("Dados");
    s.escreverMatriz("A1", [["Nome", "Valor"], ["Bia", 30], ["Ana", 10], ["Caio", 20]]);
    return s;
  };
  const estilo = (s: SessaoPlanilha, ref: string) => {
    const { l1, c1 } = lerIntervalo(ref, s.aba());
    return s.planilha.estilos[s.aba().celulas.get(`${l1},${c1}`)?.estilo ?? 0]!;
  };
  it("formatar: negrito, cores por nome, formato, alinhamento e bordas; desfazer volta", () => {
    const s = nova();
    s.formatar("A1:B1", { negrito: true, fundo: "amarelo", cor: "#036", alinhamento: "centro", bordas: "todas" });
    expect(estilo(s, "B1")).toMatchObject({ negrito: true, fundo: "#FFFF00", cor: "#003366", alinhamentoH: "center" });
    expect(estilo(s, "B1").bordas.baixo?.estilo).toBe("thin");
    s.formatar("B2:B4", { formato: "#,##0.00" });
    expect(s.ler(undefined, "B2").textos[0]![0]).toBe("30,00");
    s.desfazer();
    s.desfazer();
    expect(estilo(s, "B1").negrito).toBe(false);
    expect(() => s.formatar("A1", { cor: "magenta-claro" })).toThrow(/Cor não reconhecida/);
  });
  it("classificar com cabeçalho, mesclar, largura, congelar e renomear", () => {
    const s = nova();
    s.classificar("A1:B4", "B", false);
    expect(s.ler(undefined, "A1:A4").valores.flat()).toEqual(["Nome", "Bia", "Caio", "Ana"]);
    s.mesclar("A6:B6");
    expect(s.aba().mesclagens).toEqual([{ l1: 5, c1: 0, l2: 5, c2: 1 }]);
    s.larguraDasColunas("A:B", 120);
    expect(s.aba().largurasColunas.get(1)).toBe(120);
    s.congelar("B2");
    expect([s.aba().congelarLinhas, s.aba().congelarColunas]).toEqual([1, 1]);
    s.renomearAba("Dados", "Vendas");
    expect(s.abas()[0]!.nome).toBe("Vendas");
    for (let i = 0; i < 5; i++) s.desfazer();
    expect(s.abas()[0]!.nome).toBe("Dados");
    expect(s.aba().mesclagens).toEqual([]);
    expect(s.ler(undefined, "A2").valores[0]![0]).toBe("Bia");
  });
  it("tabela, lista suspensa e realce", () => {
    const s = nova();
    expect(s.criarTabela("A1:B4")).toMatch(/^Tabela/);
    expect(() => s.criarTabela("B2:C5")).toThrow(/outra tabela/);
    s.validacaoLista("C2:C4", ["Sim", "Não"]);
    expect(s.aba().validacoes![0]).toMatchObject({ tipo: "list", formula1: '"Sim,Não"' });
    s.realcar("B2:B4", "maior", "15", undefined, { fundo: "verde" });
    expect(s.aba().condicionais![0]).toMatchObject({ tipo: "cellIs", operador: "greaterThan", formulas: ["15"], estilo: { fundo: "#00B050" } });
  });
  it("pelo MCP, com os nomes das ferramentas", async () => {
    const servidor = new ServidorMcp({ ler: async () => new Uint8Array(), gravar: async () => {} }, nova());
    const chamar = async (name: string, args: object) => ((await servidor.tratar({ jsonrpc: "2.0", id: 1, method: "tools/call", params: { name, arguments: args } })) as { result: { isError?: boolean } }).result;
    expect((await chamar("formatar", { intervalo: "A1:B1", negrito: true })).isError).toBeUndefined();
    expect((await chamar("classificar", { intervalo: "A1:B4", coluna: "A" })).isError).toBeUndefined();
    expect(servidor.sessao!.ler(undefined, "A2").valores[0]![0]).toBe("Ana");
    expect((await chamar("realcar", { intervalo: "B2:B4", operador: "qualquer", valor: "1" })).isError).toBe(true);
  });
});

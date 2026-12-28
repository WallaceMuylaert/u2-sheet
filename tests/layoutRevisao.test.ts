import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { comandoNovaAba, abaVazia } from "../src/abas";
import { lerCsv } from "../src/csv";
import { estiloDerivado, inserirLinhas } from "../src/edicao";
import { escreverXlsx } from "../src/escrever";
import { xmlDaForma, comIdentidade } from "../src/formasEditar";
import { alinhar } from "../src/objetos";
import { estruturaProtegida, hashAntigo, intervalosDaCelula, intervalosEditaveis, senhaDaPastaConfere, senhaDoIntervaloConfere, xmlIntervaloEditavel, xmlProtecaoDaPasta } from "../src/protecao";
import { celulasDeTexto, comentariosDaPasta, contraste, corrigirTexto, estatisticasDaAba, sinonimosDe, verificarAcessibilidade, verificarTexto } from "../src/revisao";
import { FONTES_DOCUMENTO, fontesDoTema, trocaDeFontes } from "../src/temasDocumento";
import type { Grafico, Imagem } from "../src/model";
import { lerXlsx } from "../src/xlsx";

const PNG = Uint8Array.from(atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="), (c) => c.charCodeAt(0));
const imagem = (m: Partial<Imagem> = {}): Imagem => ({ tipo: "imagem", mime: "image/png", dados: PNG, l: 1, c: 1, dx: 0, dy: 0, largura: 50, altura: 40, ...m });
const grafico = (m: Partial<Grafico> = {}): Grafico => ({ tipo: "coluna", titulo: null, legenda: null, empilhado: false, series: [{ valores: "$A$1:$A$2" }], l: 3, c: 3, dx: 0, dy: 0, largura: 200, altura: 100, ...m }) as Grafico;

describe("layout", () => {
  it("fontes do tema: quem usa a do corpo ou do título acompanha; a própria fica; volta do arquivo", () => {
    const p = lerCsv("a;b;c");
    const a = p.abas[0]!;
    a.celulas.get("0,1")!.estilo = estiloDerivado(p, 0, { fonte: "Calibri Light" });
    a.celulas.get("0,2")!.estilo = estiloDerivado(p, 0, { fonte: "Courier New" });
    const t = trocaDeFontes(p, FONTES_DOCUMENTO.find((f) => f.nome === "Times New Roman–Arial")!);
    const fonte = (k: string): string => t.estilos[a.celulas.get(k)!.estilo]!.fonte;
    expect([fonte("0,0"), fonte("0,1"), fonte("0,2")]).toEqual(["Arial", "Times New Roman", "Courier New"]);
    expect(p.estilos[0]!.fonte).toBe("Calibri"); // quem aplica é o comando
    Object.assign(p, t);
    const q = lerXlsx(escreverXlsx(p));
    expect(fontesDoTema(q.temaXml)).toEqual({ titulo: "Times New Roman", corpo: "Arial" });
    expect(q.estilos[q.abas[0]!.celulas.get("0,0")!.estilo]!.fonte).toBe("Arial");
  });

  it("plano de fundo: vai e volta, junto com desenho e notas, na ordem que o Excel exige", () => {
    const p = lerCsv("a");
    const a = p.abas[0]!;
    a.fundoImagem = { mime: "image/png", dados: PNG };
    a.imagens = [imagem()];
    a.comentarios = new Map([["0,0", { autor: "x", texto: "y" }]]);
    const bytes = escreverXlsx(p);
    const z = unzipSync(bytes);
    const xml = strFromU8(z["xl/worksheets/sheet1.xml"]!);
    expect(xml.indexOf("<drawing")).toBeLessThan(xml.indexOf("<legacyDrawing"));
    expect(xml.indexOf("<legacyDrawing")).toBeLessThan(xml.indexOf("<picture"));
    const q = lerXlsx(bytes).abas[0]!;
    expect(q.fundoImagem?.mime).toBe("image/png");
    expect([...q.fundoImagem!.dados]).toEqual([...PNG]);
    expect(q.imagens).toHaveLength(1);
  });

  it("nome, texto alternativo e oculto de imagem, gráfico e forma vão e voltam", () => {
    const p = lerCsv("1\n2");
    const a = p.abas[0]!;
    a.imagens = [imagem({ nome: 'Logo "A"', alt: "Linha 1\nLinha & 2", oculto: true })];
    a.graficos = [grafico({ nome: "Vendas", alt: "Sobe" })];
    a.preservado = { formas: [comIdentidade(xmlDaForma(a, "rect", { x: 5, y: 5, w: 40, h: 40 }), { nome: "Caixa", alt: "Um <quadro>", oculto: true })] };
    const q = lerXlsx(escreverXlsx(p)).abas[0]!;
    expect(q.imagens![0]).toMatchObject({ nome: 'Logo "A"', alt: "Linha 1\nLinha & 2", oculto: true });
    expect(q.graficos![0]).toMatchObject({ nome: "Vendas", alt: "Sobe" });
    expect(q.graficos![0]!.oculto).toBeUndefined();
    const forma = q.preservado!.formas![0]!;
    expect(forma).toMatch(/cNvPr[^>]*name="Caixa"[^>]*hidden="1"|cNvPr[^>]*hidden="1"[^>]*name="Caixa"/);
    expect(comIdentidade(forma, { oculto: false, alt: "" })).not.toMatch(/hidden=|descr=/);
  });

  it("alinhar e distribuir", () => {
    const rs = [{ x: 10, y: 0, w: 20, h: 10 }, { x: 50, y: 30, w: 10, h: 20 }, { x: 100, y: 10, w: 40, h: 10 }];
    expect(alinhar(rs, "esquerda").map((r) => r.x)).toEqual([10, 10, 10]);
    expect(alinhar(rs, "direita").map((r) => r.x)).toEqual([120, 130, 100]);
    expect(alinhar(rs, "centro").map((r) => r.x)).toEqual([65, 70, 55]);
    expect(alinhar(rs, "base").map((r) => r.y)).toEqual([40, 30, 40]);
    // sobram 130 - 70 = 60 px: dois vãos de 30
    expect(alinhar(rs, "distribuirH").map((r) => r.x)).toEqual([10, 60, 100]);
    expect(alinhar(rs, "distribuirV").map((r) => r.y)).toEqual([0, 30, 15]);
  });
});

describe("proteção da pasta e intervalos editáveis", () => {
  it("estrutura com senha: grava, lê e confere; a senha antiga também", async () => {
    const p = lerCsv("a");
    expect(estruturaProtegida(p)).toBeNull();
    p.protecao = await xmlProtecaoDaPasta("segredo");
    const q = lerXlsx(escreverXlsx(p));
    expect(estruturaProtegida(q)).toEqual({ temSenha: true });
    expect(await senhaDaPastaConfere(q, "segredo")).toBe(true);
    expect(await senhaDaPastaConfere(q, "Segredo")).toBe(false);
    q.protecao = `<workbookProtection workbookPassword="${hashAntigo("abc")}" lockStructure="1"/>`;
    expect(await senhaDaPastaConfere(q, "abc")).toBe(true);
    expect(await senhaDaPastaConfere(q, "abd")).toBe(false);
    q.protecao = '<workbookProtection lockWindows="1"/>';
    expect(estruturaProtegida(q)).toBeNull();
  });

  it("intervalos: gravados logo depois da proteção, lidos, com senha, e andam quando se inserem linhas", async () => {
    const p = lerCsv("a;b\nc;d");
    const a = p.abas[0]!;
    a.preservado = { protecao: '<sheetProtection sheet="1"/>', intervalosEditaveis: [await xmlIntervaloEditavel("Livre", "A1:B1", ""), await xmlIntervaloEditavel("Com_senha", "A2", "x")] };
    const bytes = escreverXlsx(p);
    expect(strFromU8(unzipSync(bytes)["xl/worksheets/sheet1.xml"]!)).toMatch(/<sheetProtection[^>]*\/><protectedRanges><protectedRange /);
    const q = lerXlsx(bytes);
    const lista = intervalosEditaveis(q.abas[0]!);
    expect(lista.map((i) => [i.nome, i.sqref, i.temSenha])).toEqual([["Livre", "A1:B1", false], ["Com_senha", "A2", true]]);
    expect(await senhaDoIntervaloConfere(lista[1]!, "x")).toBe(true);
    expect(await senhaDoIntervaloConfere(lista[1]!, "y")).toBe(false);
    expect(intervalosDaCelula(lista, 0, 1).map((i) => i.nome)).toEqual(["Livre"]);
    expect(intervalosDaCelula(lista, 1, 1)).toEqual([]);
    const c = inserirLinhas(q.abas[0]!, 0, 2, q);
    c.fazer();
    expect(intervalosEditaveis(q.abas[0]!).map((i) => i.sqref)).toEqual(["A3:B3", "A4"]);
    c.desfazer();
    expect(intervalosEditaveis(q.abas[0]!).map((i) => i.sqref)).toEqual(["A1:B1", "A2"]);
  });
});

describe("revisão", () => {
  it("ortografia: erros comuns com a caixa do original, repetidas, e nada em códigos e endereços", () => {
    const ver = (t: string, i: "pt-BR" | "en" | "es" = "pt-BR"): string[] => verificarTexto(t, i).map((a) => `${a.palavra}>${a.sugestoes[0]}`);
    expect(ver("Relatorio de PRODUCAO e preco")).toEqual(["Relatorio>Relatório", "PRODUCAO>PRODUÇÃO", "preco>preço"]);
    expect(ver("Relatório de produção: média, mês, só")).toEqual([]);
    expect(ver("ver nao@site.com, http://nao.com e NAO123")).toEqual([]);
    const [r] = verificarTexto("o valor valor total", "pt-BR");
    expect(r!.motivo).toBe("Palavra repetida");
    expect(corrigirTexto("o valor valor total", r!, "")).toBe("o valor total");
    expect(ver("muito muito bom")).toEqual([]);
    expect(ver("We recieved teh invoce", "en")).toEqual(["recieved>received", "teh>the", "invoce>invoice"]);
    expect(ver("La direccion y el telefono", "es")).toEqual(["direccion>dirección", "telefono>teléfono"]);
    expect(verificarTexto("xpto abc", "pt-BR", new Map([["xpto", ["texto"]]]))[0]).toMatchObject({ palavra: "xpto", sugestoes: ["texto"], motivo: "Fora do dicionário" });
    expect(verificarTexto("nao", "pt-BR", undefined, new Set(["nao"]))).toEqual([]);
  });

  it("textos da aba em ordem, sem fórmulas nem números; sinônimos com a caixa do original", () => {
    const p = lerCsv("b1;10\na2;ab cd");
    p.abas[0]!.celulas.get("1,0")!.formula = "A1";
    expect(celulasDeTexto(p.abas[0]!).map((x) => x.texto)).toEqual(["ab cd"]);
    expect(sinonimosDe("Cliente", "pt-BR")[0]).toContain("Comprador");
    expect(sinonimosDe("price", "en").length).toBeGreaterThan(1);
    expect(sinonimosDe("empleado", "es").flat()).toContain("trabajador");
    expect(sinonimosDe("zzz", "pt-BR")).toEqual([]);
  });

  it("estatísticas", () => {
    const p = lerCsv("a;1\n;2");
    const a = p.abas[0]!;
    a.celulas.set("4,2", { valor: 3, texto: "3", estilo: 0, formula: "B1+B2" });
    a.imagens = [imagem()];
    expect(estatisticasDaAba(a)).toMatchObject({ fim: "C5", celulas: 4, formulas: 1, imagens: 1, graficos: 0 });
    expect(estatisticasDaAba(abaVazia("x"))).toMatchObject({ fim: "A1", celulas: 0 });
  });

  it("acessibilidade: acha cada problema e não reclama do que está certo", () => {
    expect(contraste("#000000", "#FFFFFF")).toBeCloseTo(21, 5);
    expect(contraste("#777777", "#FFFFFF")).toBeCloseTo(4.48, 1);
    const p = lerCsv("a;b\nc;d");
    const a = p.abas[0]!;
    a.nome = "Vendas";
    expect(verificarAcessibilidade(p)).toEqual([]);
    a.celulas.get("0,0")!.estilo = estiloDerivado(p, 0, { cor: "#FFFF00", corAutomatica: false });
    a.celulas.get("0,1")!.estilo = estiloDerivado(p, 0, { cor: "#FFFFFF", corAutomatica: false, fundo: "#1F4E9E" });
    a.mesclagens = [{ l1: 1, c1: 0, l2: 1, c2: 1 }];
    a.imagens = [imagem(), imagem({ alt: "Logo" }), imagem({ oculto: true })];
    a.graficos = [grafico(), grafico({ titulo: "Vendas" })];
    const nova = abaVazia("Planilha2");
    nova.celulas.set("0,0", { valor: 1, texto: "1", estilo: 0 });
    comandoNovaAba(p, 1, nova).fazer();
    expect(verificarAcessibilidade(p).map((x) => `${x.tipo}@${x.aba.nome}!${x.l},${x.c}`).sort()).toEqual([
      "Aba com nome padrão@Planilha2!0,0", "Células mescladas@Vendas!1,0", "Falta o texto alternativo@Vendas!1,1", "Falta o texto alternativo@Vendas!3,3", "Texto difícil de ler (pouco contraste)@Vendas!0,0",
    ]);
  });

  it("comentários da pasta: ordem das abas e da leitura, sem abas ocultas", () => {
    const p = lerCsv("a");
    const c = { autor: "", texto: "t" };
    p.abas[0]!.comentarios = new Map([["2,0", c], ["0,3", c], ["0,1", c]]);
    const b = abaVazia("B");
    b.comentarios = new Map([["1,1", c]]);
    const o = { ...abaVazia("C"), oculta: "hidden" as const, comentarios: new Map([["0,0", c]]) };
    p.abas.push(b, o);
    expect(comentariosDaPasta(p).map((x) => `${x.aba.nome}${x.k}`)).toEqual([`${p.abas[0]!.nome}0,1`, `${p.abas[0]!.nome}0,3`, `${p.abas[0]!.nome}2,0`, "B1,1"]);
  });
});

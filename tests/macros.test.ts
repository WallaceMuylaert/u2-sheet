import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { comandoDuplicarAba, comandoRenomearAba } from "../src/abas";
import { SessaoPlanilha } from "../src/automacao";
import { celulaLigada, controleNovo, geometriaDaBarra, parteDoControle, valorAoClicar } from "../src/controles";
import { comandoCelulas, excluirLinhas, Historico, inserirLinhas, mudancaValor } from "../src/edicao";
import { ErroDeMacro, erroDoNomeDeMacro, lerMacro, linhasDoAjuste, rodarMacro, type Maquina } from "../src/macros";
import { lerXlsx } from "../src/xlsx";
import { escreverXlsx } from "../src/escrever";
import { perdasNoXls } from "../src/escreverXls";
import type { MacroPropria, Valor } from "../src/model";

/** Uma máquina de mentira: anota o que a macro pediu. `n` sobe a cada "calcular". */
function maquina(o: { macros?: MacroPropria[]; resposta?: string | null; pararEm?: number } = {}): { feito: string[]; m: Maquina } {
  const feito: string[] = [];
  let n = 0;
  let voltas = 0;
  const nota = (nome: string) => (...a: unknown[]): void => void feito.push([nome, ...a.map((x) => (typeof x === "object" ? JSON.stringify(x) : String(x)))].join(" "));
  const m = new Proxy({} as Record<string, unknown>, {
    get: (_, k: string) => {
      if (k === "avaliar") return (e: string): Valor => (e === "n" ? n : e === "n<3" ? n < 3 : e === "ruim" ? (() => { throw new Error("a conta deu erro"); })() : Number.isNaN(Number(e)) ? e : Number(e));
      if (k === "porValor") return (v: Valor, r: string) => { n++; feito.push(`porValor ${v} ${r}`); };
      if (k === "macro") return (nome: string) => o.macros?.find((x) => x.nome === nome);
      if (k === "respirar") return async () => ++voltas === o.pararEm;
      if (k === "perguntar") return async () => o.resposta ?? null;
      return nota(k);
    },
  });
  return { feito, m: m as unknown as Maquina };
}
const roda = async (texto: string, o?: Parameters<typeof maquina>[0]): Promise<string[]> => {
  const x = maquina(o);
  await rodarMacro(x.m, texto);
  return x.feito;
};
const erroDe = (texto: string): ErroDeMacro => {
  try {
    lerMacro(texto);
  } catch (e) {
    return e as ErroDeMacro;
  }
  throw new Error("devia ter dado erro");
};

describe("macros: a linguagem", () => {
  it("roda os comandos na ordem, sem ligar para acento, maiúscula e comentário", async () => {
    expect(await roda("# começo\nSelecionar a1:c3\n\n  Negrito sim\nITÁLICO não\ncor de fundo #ffff00\ncor de fundo nenhuma\nescrever =SOMA(A1:A2)\ncolar fórmulas\nnova aba Resumo\naba Dados")).toEqual([
      "selecionar A1:C3", 'formatar {"negrito":true}', 'formatar {"italico":false}', 'formatar {"fundo":"#FFFF00"}', 'formatar {"fundo":null}', "escrever =SOMA(A1:A2)", "colar formulas", "novaAba Resumo", "irParaAba Dados",
    ]);
  });

  it("conserva os espaços do texto escrito e aceita escrever vazio", async () => {
    expect(await roda("escrever   dois  espaços \nescrever")).toEqual(["escrever   dois  espaços ", "escrever "]);
  });

  it("blocos: repetir, enquanto, se e senão, um dentro do outro", async () => {
    expect(await roda("repetir 2\n se 1\n  copiar\n senão\n  mesclar\n fim\n se 0\n  copiar\n senao\n  mesclar\n fim\nfim")).toEqual(["copiar", "mesclar", "copiar", "mesclar"]);
    expect(await roda("enquanto n<3\ncalcular B2 = n\nfim")).toEqual(["porValor 0 B2", "porValor 1 B2", "porValor 2 B2"]);
    expect(await roda("repetir 0 vezes\ncopiar\nfim")).toEqual([]);
  });

  it("parar, cancelar a pergunta e o Esc terminam sem erro", async () => {
    expect(await roda("copiar\nparar\nmesclar")).toEqual(["copiar"]);
    expect(await roda("perguntar B2 Qual?\ncopiar", { resposta: null })).toEqual([]);
    expect(await roda("perguntar B2 Qual?\ncopiar", { resposta: "março" })).toEqual(["escrever março B2", "copiar"]);
    expect(await roda("copiar\ncopiar\ncopiar", { pararEm: 3 })).toEqual(["copiar", "copiar"]);
  });

  it("roda outra macro; chamar-se sem fim e laço infinito dão erro", async () => {
    expect(await roda("rodar Outra\ncopiar", { macros: [{ nome: "Outra", texto: "mesclar" }] })).toEqual(["mesclar", "copiar"]);
    await expect(roda("rodar A", { macros: [{ nome: "A", texto: "rodar A" }] })).rejects.toThrow(/sem fim/);
    await expect(roda("rodar B")).rejects.toThrow("Linha 1: não achei a macro B");
    await expect(roda("enquanto 1\ncopiar\nfim")).rejects.toThrow(/limite de comandos/);
    await expect(roda("copiar\nse ruim\nfim")).rejects.toThrow("Linha 2: a conta deu erro");
  });

  it("confere tudo antes de rodar e diz a linha", async () => {
    expect(erroDe("copiar\nvoar alto").message).toBe("Linha 2: não conheço o comando voar");
    expect(erroDe("selecionar banana").linha).toBe(1);
    expect(erroDe("se 1\ncopiar").message).toMatch(/Linha 1: falta o fim/);
    expect(erroDe("fim").message).toMatch(/não fecha nada/);
    expect(erroDe("repetir 2\nsenão\nfim").linha).toBe(2);
    expect(erroDe("se 1\nsenão\nsenão\nfim").linha).toBe(3);
    expect(erroDe("cor da letra vermelho").message).toMatch(/#FF0000/);
    expect(erroDe("alinhar torto").message).toMatch(/esquerda, centro/);
    expect(erroDe("alinhar constructor").message).toMatch(/esquerda, centro/);
    expect(erroDe("copiartudo").message).toMatch(/copiartudo/);
    const x = maquina();
    await expect(rodarMacro(x.m, "copiar\nvoar")).rejects.toThrow();
    expect(x.feito).toEqual([]); // nada rodou
  });

  it("a formatação vira linhas que voltam a ser a mesma formatação", async () => {
    const a = { negrito: true, fonte: "Arial", tamanho: 14, cor: "#C00000", fundo: null, alinhamentoH: "center", alinhamentoV: "top", quebra: true, formato: "#,##0.00", recuo: 2, rotacao: 45 } as const;
    const linhas = linhasDoAjuste(a)!;
    const feito = await roda(linhas.join("\n"));
    expect(Object.assign({}, ...feito.map((x) => JSON.parse(x.slice("formatar ".length))))).toEqual({ ...a, corAutomatica: false });
    expect(linhasDoAjuste({ nomeEstilo: "Bom" })).toBeNull();
  });

  it("nomes: começam com letra, sem espaço e sem repetir", () => {
    expect(erroDoNomeDeMacro("Relatório_2", [])).toBeNull();
    expect(erroDoNomeDeMacro("2a", [])).not.toBeNull();
    expect(erroDoNomeDeMacro("a b", [])).not.toBeNull();
    expect(erroDoNomeDeMacro("ABC", [{ nome: "abc", texto: "" }])).not.toBeNull();
  });
});

describe("macros e controles no .xlsx", () => {
  const pasta = () => {
    const s = SessaoPlanilha.nova("Dados");
    s.escrever({ A1: 1, B2: 5 });
    s.novaAba("Outra aba");
    const p = s.planilha;
    p.macrosProprias = [{ nome: "Relatório", texto: 'selecionar A1\nescrever  <b> & "aspas"\tfim ', atalho: "M" }, { nome: "Vazia", texto: "" }];
    p.abas[0]!.controles = [
      { ...controleNovo("botao", 3, 1), dx: 7, dy: 3, texto: "Gerar & <ver>\nagora", macro: "Relatório", nome: "Meu botão", alt: "Gera o relatório" },
      { ...controleNovo("giro", 1, 2), celula: "$B$2", min: 1, max: 12, passo: 2, valor: 1, macro: "Relatório" },
      { ...controleNovo("rolagem", 6, 1), celula: "'Outra aba'!$C$3", max: 500, pagina: 50, valor: 7, oculto: true },
      { ...controleNovo("rolagem", 8, 1), largura: 20, altura: 150 },
    ];
    return p;
  };

  it("vão e voltam iguais, junto com uma nota", () => {
    const p = pasta();
    p.abas[0]!.comentarios = new Map([["0,0", { autor: "Ana", texto: "oi" }]]);
    const bytes = escreverXlsx(p);
    const q = lerXlsx(bytes);
    expect(q.macrosProprias).toEqual(p.macrosProprias);
    const limpo = (cs: object[] | undefined): unknown => cs?.map((c) => Object.fromEntries(Object.entries(c).filter(([, v]) => v !== undefined)));
    expect(limpo(q.abas[0]!.controles)).toEqual(limpo(p.abas[0]!.controles));
    expect(q.abas[0]!.comentarios?.get("0,0")?.texto).toBe("oi");
    expect(q.abas[1]!.controles).toBeUndefined();
    expect(q.naoGravados ?? []).toEqual([]);
    // cada forma do VML com um número só, e a barra deitada marcada como tal
    const z = unzipSync(bytes);
    const vml = strFromU8(z["xl/drawings/vmlDrawing1.vml"]!);
    const ids = [...vml.matchAll(/_x0000_s\d+/g)].map((m) => m[0]);
    expect(new Set(ids).size).toBe(ids.length);
    expect(vml.match(/<x:Horiz\/>/g)).toHaveLength(1);
    expect(vml).toContain("<x:FmlaMacro>[0]!Relatório</x:FmlaMacro>");
  });

  it("sem nota também: o desenho VML vai ligado à aba, sem arquivo de notas", () => {
    const z = unzipSync(escreverXlsx(pasta()));
    expect(strFromU8(z["xl/worksheets/sheet1.xml"]!)).toContain("<legacyDrawing r:id=");
    expect(Object.keys(z).filter((k) => /comments/.test(k))).toEqual([]);
    expect(strFromU8(z["[Content_Types].xml"]!)).toContain('Extension="vml"');
    expect(strFromU8(z["xl/_rels/workbook.xml.rels"]!)).toContain("../customXml/item1.xml");
  });

  it("arquivo do Excel: lê o controle do VML, não a sombra dele no desenho, e devolve os que não conhece", () => {
    const z = unzipSync(escreverXlsx(pasta()));
    const folha = "xl/worksheets/sheet1.xml";
    z[folha] = strToU8(strFromU8(z[folha]!).replace("</worksheet>", '<controls><control shapeId="1025"/><control shapeId="1026"/><control shapeId="1027"/><control shapeId="1028"/><control shapeId="1029"/></controls></worksheet>'));
    const vml = "xl/drawings/vmlDrawing1.vml";
    z[vml] = strToU8(strFromU8(z[vml]!).replace("</xml>", '<v:shape id="Check Box 1" style="x"><x:ClientData ObjectType="Checkbox"><x:Anchor>1, 0, 1, 0, 2, 0, 2, 0</x:Anchor></x:ClientData></v:shape></xml>'));
    const q = lerXlsx(zipSync(z));
    expect(q.abas[0]!.controles).toHaveLength(4);
    expect(q.naoGravados).toBeUndefined();
    expect(strFromU8(unzipSync(escreverXlsx(q))["xl/drawings/vmlDrawing1.vml"]!)).toContain('ObjectType="Checkbox"');
  });

  it("um XML qualquer em customXml não vira macro, e nome inválido é ignorado", () => {
    const z = unzipSync(escreverXlsx(pasta()));
    z["customXml/item1.xml"] = strToU8("<outro><macro nome='x'>copiar</macro></outro>");
    expect(lerXlsx(zipSync(z)).macrosProprias).toBeUndefined();
    z["customXml/item1.xml"] = strToU8('<macros xmlns="urn:u2-sheet:macros"><macro nome="a b">copiar</macro><macro nome="ok">copiar</macro></macros>');
    expect(lerXlsx(zipSync(z)).macrosProprias).toEqual([{ nome: "ok", texto: "copiar" }]);
  });

  it("salvar em .xls avisa que os controles e as macros não vão", () => {
    expect(perdasNoXls(pasta()).join()).toMatch(/macros do U2.*botões/);
  });

  it("a célula ligada acompanha linhas, troca de nome da aba e cópia da aba", () => {
    const p = pasta();
    const [a, b] = p.abas as [typeof p.abas[0], typeof p.abas[0]];
    const ligadas = (): Array<string | undefined> => a!.controles!.map((c) => c.celula);
    const h = new Historico();
    h.executar(inserirLinhas(a!, 0, 2, p));
    expect(ligadas()).toEqual([undefined, "$B$4", "'Outra aba'!$C$3", undefined]);
    expect(a!.controles![0]!.l).toBe(5);
    h.executar(inserirLinhas(b!, 0, 1, p));
    expect(ligadas()[2]).toBe("'Outra aba'!$C$4");
    h.executar(excluirLinhas(a!, 3, 1, p));
    expect(ligadas()[1]).toBeUndefined(); // a célula ligada foi embora
    h.executar(comandoRenomearAba(p, b!, "Nova"));
    expect(ligadas()[2]).toBe("Nova!$C$4");
    for (let i = 0; i < 4; i++) h.desfazer();
    expect(ligadas()).toEqual([undefined, "$B$2", "'Outra aba'!$C$3", undefined]);
    expect(a!.controles![0]!.l).toBe(3);
    h.executar(comandoDuplicarAba(p, a!));
    p.abas[1]!.controles![1]!.min = 9;
    expect(a!.controles![1]!.min).toBe(1); // a cópia tem os controles dela
  });
});

describe("controles: contas", () => {
  it("endereço da célula ligada", () => {
    expect(celulaLigada("$B$2")).toEqual({ aba: null, l: 1, c: 1 });
    expect(celulaLigada("'D''água'!c10")).toEqual({ aba: "D'água", l: 9, c: 2 });
    for (const x of ["A1:B2", "XFE1", "A0", "", undefined, "banana"]) expect(celulaLigada(x)).toBeNull();
  });

  it("partes e valores: setas, página, cursor e os limites", () => {
    const r = { x: 100, y: 50, w: 200, h: 20 };
    const c = { ...controleNovo("rolagem", 0, 0), largura: 200, altura: 20 };
    expect([105, 125, 200, 295].map((x) => parteDoControle(c, r, x, 60, 0))).toEqual(["menos", "cursor", "paginaMais", "mais"]);
    expect(parteDoControle(c, r, 130, 60, 100)).toBe("paginaMenos");
    const g = geometriaDaBarra(c, r, 100);
    expect(g.inicio + g.cursor).toBeCloseTo(180); // no máximo, encosta na seta
    expect(valorAoClicar(c, "paginaMais", 95)).toBe(100);
    expect(valorAoClicar(c, "menos", 0)).toBe(0);
    const giro = controleNovo("giro", 0, 0);
    expect(parteDoControle(giro, { x: 0, y: 0, w: 20, h: 40 }, 10, 5, 0)).toBe("mais");
    expect(parteDoControle(giro, { x: 0, y: 0, w: 20, h: 40 }, 10, 35, 0)).toBe("menos");
    // mínimo igual ao máximo não divide por zero
    expect(geometriaDaBarra({ ...c, min: 5, max: 5 }, r, 5).inicio).toBe(20);
  });

  it("vários comandos num grupo são um passo de desfazer, mesmo passando do limite do histórico", () => {
    const s = SessaoPlanilha.nova();
    const a = s.planilha.abas[0]!;
    const h = new Historico(3);
    const por = (v: number): void => h.executar(comandoCelulas("x", [mudancaValor(s.planilha, a, 0, 0, v)]));
    por(1);
    h.abrirGrupo();
    for (let i = 2; i < 12; i++) por(i);
    expect(h.desfazer()).toBeNull(); // com o grupo aberto não se desfaz
    h.fecharGrupo("Macro");
    expect(a.celulas.get("0,0")?.valor).toBe(11);
    h.desfazer();
    expect(a.celulas.get("0,0")?.valor).toBe(1);
    h.refazer();
    expect(a.celulas.get("0,0")?.valor).toBe(11);
    h.abrirGrupo();
    h.fecharGrupo("vazio");
    h.desfazer();
    expect(a.celulas.get("0,0")?.valor).toBe(1); // grupo vazio não vira passo
  });
});

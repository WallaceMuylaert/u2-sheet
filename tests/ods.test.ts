import { lerArquivo } from "../src/arquivo";
import { describe, expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import { lerCsv } from "../src/csv";
import { comandoCelulas, estiloDerivado, mudancaTexto } from "../src/edicao";
import { escreverOds, formulaParaOds } from "../src/escreverOds";
import { recalcular } from "../src/formulas";
import { chave } from "../src/model";
import { lerOds } from "../src/ods";

describe("salvar em .ods", () => {
  it("fórmulas no formato OpenFormula", () => {
    expect(formulaParaOds("SUM(A1:B2)*2")).toBe("of:=SUM([.A1:.B2])*2");
    expect(formulaParaOds("'Outra aba'!$A$1+Sheet2!B3")).toBe("of:=['Outra aba'.$A$1]+[Sheet2.B3]");
    expect(formulaParaOds('IF(A1>1,"sim","não")')).toBe('of:=IF([.A1]>1;"sim";"não")');
    expect(formulaParaOds("(1+2)*3")).toBe("of:=(1+2)*3");
  });

  it("grava e o leitor de .ods lê de volta: valores, fórmulas, estilos, mesclagem, largura, nota", () => {
    const p = lerCsv("Nome;Valor;Data\nAna;10,5;01/02/2024\nBia;20;");
    const a = p.abas[0]!;
    comandoCelulas("", [mudancaTexto(p, a, 3, 1, "=SUM(B2:B3)")]).fazer();
    recalcular(p);
    a.celulas.get("0,0")!.estilo = estiloDerivado(p, 0, { negrito: true, fundo: "#FFFF00" });
    a.celulas.get("1,1")!.estilo = estiloDerivado(p, a.celulas.get("1,1")!.estilo, { formato: "#,##0.00" });
    a.mesclagens.push({ l1: 5, c1: 0, l2: 5, c2: 2 });
    a.celulas.set(chave(5, 0), { valor: "título", texto: "título", estilo: 0 });
    a.largurasColunas.set(0, 150);
    a.comentarios = new Map([[chave(2, 0), { autor: "Eu", texto: "nota" }]]);
    const bytes = escreverOds(p);
    const z = unzipSync(bytes);
    expect(strFromU8(z.mimetype!)).toBe("application/vnd.oasis.opendocument.spreadsheet");
    const volta = lerOds(bytes).abas[0]!;
    expect(volta.celulas.get("1,1")?.valor).toBe(10.5);
    expect(volta.celulas.get("3,1")?.formula).toBe("SUM(B2:B3)");
    expect(volta.celulas.get("3,1")?.valor).toBe(30.5);
    expect(typeof volta.celulas.get("1,2")?.valor).toBe("number"); // data como número de série
    expect(volta.celulas.get("1,2")?.valor).toBe(a.celulas.get("1,2")?.valor);
    expect(volta.mesclagens).toContainEqual({ l1: 5, c1: 0, l2: 5, c2: 2 });
    expect(Math.abs((volta.largurasColunas.get(0) ?? 0) - 150)).toBeLessThanOrEqual(1);
    const pv = lerOds(bytes);
    const est = pv.estilos[volta.celulas.get("0,0")!.estilo]!;
    expect([est.negrito, est.fundo?.toUpperCase()]).toEqual([true, "#FFFF00"]);
    expect(pv.estilos[volta.celulas.get("1,1")!.estilo]!.formato).toBe("#,##0.00");
  });
});

describe("formatos e matrizes no .ods", async () => {
  const { perdasNoOds } = await import("../src/escreverOds");
  const conteudo = (fmts: string[]) => {
    const p = lerCsv(fmts.map(() => "1").join("\n"));
    const a = p.abas[0]!;
    fmts.forEach((f, l) => (a.celulas.get(`${l},0`)!.estilo = estiloDerivado(p, 0, { formato: f })));
    return strFromU8(unzipSync(escreverOds(p))["content.xml"]!);
  };
  it("mm:ss e [h]:mm:ss viram minutos e horas corridas", () => {
    const x = conteudo(["mm:ss", "[h]:mm:ss"]);
    expect(x).not.toMatch(/<number:month/);
    expect(x).toContain('number:truncate-on-overflow="false"');
    expect(x.match(/<number:minutes/g)?.length).toBe(2);
  });
  it('texto entre aspas ("kg") é texto depois do número, não moeda; R$ é moeda', () => {
    const x = conteudo(['0.00 "kg"', '"R$" #,##0.00']);
    expect(x).toMatch(/<number:number-style[^>]*>.*<number:text> kg<\/number:text><\/number:number-style>/);
    expect(x).toContain("<number:currency-symbol>R$</number:currency-symbol>");
    expect(x).not.toContain("<number:currency-symbol>kg");
  });
  it("fórmula de matriz leva o tamanho; avisa o que se perde", () => {
    const p = lerCsv("1\n2");
    const a = p.abas[0]!;
    a.celulas.set("0,1", { valor: 2, texto: "2", estilo: 0, formula: "A1:A2*2", matriz: { filas: 2, cols: 1 } });
    expect(strFromU8(unzipSync(escreverOds(p))["content.xml"]!)).toContain('table:number-matrix-columns-spanned="1" table:number-matrix-rows-spanned="2"');
    expect(perdasNoOds(p)).toEqual([]);
    // o filtro agora vai para o .ods (intervalo de banco de dados com botões); gráfico continua de fora
    a.filtro = { intervalo: { l1: 0, c1: 0, l2: 1, c2: 0 }, colunas: new Map() };
    expect(perdasNoOds(p)).toEqual([]);
    a.graficos = [{} as never];
    expect(perdasNoOds(p)).toEqual(["gráficos"]);
  });
});

describe(".ods: validação, condicional, filtros, tabelas, imagens e links", async () => {
  const { condicaoDeValidacao, valorDaCondicional } = await import("../src/escreverOds");
  const base = { intervalos: [{ l1: 1, l2: 5, c1: 1, c2: 1 }], permitirVazio: true, mostrarSeta: true, mostrarErro: true, mostrarEntrada: false };

  it("condições de validação no formato do ODF", () => {
    expect(condicaoDeValidacao({ ...base, tipo: "list", formula1: '"Sim,Não"' })).toBe('of:cell-content-is-in-list("Sim";"Não")');
    expect(condicaoDeValidacao({ ...base, tipo: "list", formula1: "$D$1:$D$3" })).toBe("of:cell-content-is-in-list([.$D$1:.$D$3])");
    expect(condicaoDeValidacao({ ...base, tipo: "whole", formula1: "1", formula2: "10" })).toBe("of:cell-content-is-whole-number() and of:cell-content-is-between(1;10)");
    expect(condicaoDeValidacao({ ...base, tipo: "decimal", operador: "greaterThanOrEqual", formula1: "0" })).toBe("of:cell-content-is-decimal-number() and of:cell-content()>=0");
    expect(condicaoDeValidacao({ ...base, tipo: "textLength", operador: "lessThanOrEqual", formula1: "5" })).toBe("of:cell-content-text-length()<=5");
    expect(condicaoDeValidacao({ ...base, tipo: "custom", formula1: "B2>A2" })).toBe("of:is-true-formula([.B2]>[.A2])");
    expect(condicaoDeValidacao({ ...base, tipo: "any" })).toBeNull();
  });

  it("valores das regras condicionais como o LibreOffice grava", () => {
    const r = { intervalos: [{ l1: 0, l2: 9, c1: 0, c2: 0 }], prioridade: 1 };
    expect(valorDaCondicional({ ...r, tipo: "cellIs", operador: "greaterThan", formulas: ["5"] })).toBe(">5");
    expect(valorDaCondicional({ ...r, tipo: "cellIs", operador: "between", formulas: ["1", "3"] })).toBe("between(1,3)");
    expect(valorDaCondicional({ ...r, tipo: "expression", formulas: ["A1>3"] })).toBe("formula-is([.A1]>3)");
    expect(valorDaCondicional({ ...r, tipo: "colorScale" })).toBeNull();
  });

  it("tudo entra no content.xml, bem formado; a imagem vai para Pictures e o manifesto", () => {
    const p = lerCsv("Nome;Valor\na;1\nb;7");
    const a = p.abas[0]!;
    a.validacoes = [{ ...base, tipo: "whole", formula1: "1", formula2: "10", tituloErro: "Ops", mensagemErro: "De 1 a 10" }];
    a.condicionais = [{ intervalos: [{ l1: 1, l2: 2, c1: 1, c2: 1 }], prioridade: 1, tipo: "cellIs", operador: "greaterThan", formulas: ["5"], estilo: { negrito: true, fundo: "#FFC7CE" } }];
    a.filtro = { intervalo: { l1: 0, c1: 0, l2: 2, c2: 1 }, colunas: new Map() };
    a.tabelas = [{ nome: "Vendas", intervalo: { l1: 0, c1: 0, l2: 2, c2: 1 }, estilo: null, cabecalho: true, totais: false, linhasZebradas: false, colunasZebradas: false, primeiraColuna: false, ultimaColuna: false }];
    a.links = new Map([["1,0", { url: "https://exemplo.com" }]]);
    a.imagens = [{ tipo: "imagem", mime: "image/png", dados: new Uint8Array([137, 80, 78, 71]), l: 0, c: 3, dx: 0, dy: 0, largura: 96, altura: 48 }];
    const zip = unzipSync(escreverOds(p));
    const c = strFromU8(zip["content.xml"]!);
    expect(c).toContain('<table:content-validation table:name="val1" table:condition="of:cell-content-is-whole-number() and of:cell-content-is-between(1;10)"');
    expect(c).toContain('table:message-type="stop" table:title="Ops"><text:p>De 1 a 10</text:p>');
    expect(c).toContain('table:content-validation-name="val1"');
    expect(c).toContain('<calcext:condition calcext:apply-style-name="CF1" calcext:value="&gt;5" calcext:base-cell-address="Planilha1.B2"/>');
    expect(c).toContain('table:target-range-address="Planilha1.A1:Planilha1.B3" table:display-filter-buttons="true"');
    expect(c).toContain('table:name="Vendas"');
    expect(c).toContain('<text:a xlink:type="simple" xlink:href="https://exemplo.com">a</text:a>');
    expect(c).toContain('svg:width="2.540cm" svg:height="1.270cm"');
    expect(strFromU8(zip["styles.xml"]!)).toContain('<style:style style:name="CF1" style:family="table-cell" style:parent-style-name="Default"><style:table-cell-properties fo:background-color="#FFC7CE"/><style:text-properties fo:font-weight="bold"/>');
    expect(zip["Pictures/imagem1.png"]).toBeDefined();
    expect(strFromU8(zip["META-INF/manifest.xml"]!)).toContain('manifest:full-path="Pictures/imagem1.png" manifest:media-type="image/png"');
    // bem formado: toda tag aberta fecha na ordem
    const pilha: string[] = [];
    for (const m of c.matchAll(/<(\/?)([\w:-]+)[^>]*?(\/?)>/g)) {
      if (m[0].startsWith("<?") || m[3]) continue;
      if (m[1]) expect(pilha.pop()).toBe(m[2]);
      else pilha.push(m[2]!);
    }
    expect(pilha).toEqual([]);
    // e o .ods continua abrindo no U2
    expect(lerArquivo(escreverOds(p), { nome: "x.ods" }).abas[0]!.celulas.get("2,1")?.valor).toBe(7);
  });

  it("validação na coluna inteira não grava um milhão de células", () => {
    const p = lerCsv("a\nb");
    p.abas[0]!.validacoes = [{ ...base, intervalos: [{ l1: 0, l2: 1048575, c1: 0, c2: 0 }], tipo: "whole", formula1: "1", formula2: "9" }];
    const c = strFromU8(unzipSync(escreverOds(p))["content.xml"]!);
    expect(c.length).toBeLessThan(200_000);
  });
});

describe(".ods: escalas de cor, barras de dados e ícones", async () => {
  const { xmlCondicionalGrafica } = await import("../src/escreverOds");
  const r = { intervalos: [{ l1: 0, l2: 9, c1: 0, c2: 0 }], prioridade: 1 };
  it("escala de 3 cores, barra e ícones como o LibreOffice grava", () => {
    expect(xmlCondicionalGrafica({ ...r, tipo: "colorScale", cfvo: [{ tipo: "min" }, { tipo: "percentile", valor: "50" }, { tipo: "max" }], cores: ["#F8696B", "#FFEB84", "#63BE7B"] })).toBe(
      '<calcext:color-scale><calcext:color-scale-entry calcext:value="0" calcext:type="minimum" calcext:color="#F8696B"/><calcext:color-scale-entry calcext:value="50" calcext:type="percentile" calcext:color="#FFEB84"/><calcext:color-scale-entry calcext:value="0" calcext:type="maximum" calcext:color="#63BE7B"/></calcext:color-scale>',
    );
    expect(xmlCondicionalGrafica({ ...r, tipo: "dataBar", cfvo: [{ tipo: "min" }, { tipo: "max" }], cores: ["#638EC6"] })).toContain('calcext:type="auto-minimum"');
    expect(xmlCondicionalGrafica({ ...r, tipo: "iconSet", icones: "3Arrows", cfvo: [{ tipo: "percent", valor: "0" }, { tipo: "percent", valor: "33" }, { tipo: "percent", valor: "67" }] })).toContain('calcext:icon-set-type="3Arrows"');
    expect(xmlCondicionalGrafica({ ...r, tipo: "colorScale", cfvo: [{ tipo: "min" }] })).toBeNull();
  });
});

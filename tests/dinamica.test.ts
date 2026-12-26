import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { comandoRenomearAba, abaVazia } from "../src/abas";
import { calcularDinamica, campoEhData, compilarCalculado, definicaoDeTexto, preencherAba, rotulosDoCampo, type DefinicaoDinamica } from "../src/dinamica";
import { excluirColunas, inserirColunas, inserirLinhas } from "../src/edicao";
import { escreverXlsx } from "../src/escrever";
import { lerXlsx } from "../src/xlsx";

const dados = () => lerCsv("Setor;Mês;Valor\nPS;Jan;10\nPG;Jan;5\nPS;Fev;7\nps;Jan;3\n;Fev;1\nPG;Fev;x");

describe("tabela dinâmica", () => {
  const area = { l1: 0, c1: 0, l2: 6, c2: 2 };
  it("soma por um campo, maiúsculas juntas, vazio no fim, total geral", () => {
    const p = dados();
    const r = calcularDinamica(p, { origem: p.abas[0]!.nome, intervalo: area, linhas: 0, valores: 2, resumo: "soma" })!;
    expect(r.celulas).toEqual([["Setor", "Soma de Valor"], ["PG", 5], ["PS", 20], ["(vazio)", 1], ["Total geral", 26]]);
  });

  it("linhas × colunas com contagem (texto também conta)", () => {
    const p = dados();
    const r = calcularDinamica(p, { origem: p.abas[0]!.nome, intervalo: area, linhas: 0, colunas: 1, valores: 2, resumo: "contagem" })!;
    expect(r.celulas[1]).toEqual(["Setor \\ Mês", "Fev", "Jan", "Total geral"]);
    expect(r.celulas.slice(2)).toEqual([["PG", 1, 1, 2], ["PS", 1, 2, 3], ["(vazio)", 1, null, 1], ["Total geral", 3, 3, 6]]);
  });

  it("média, máximo e mínimo ignoram texto", () => {
    const p = dados();
    const def = { origem: p.abas[0]!.nome, intervalo: area, linhas: 0, valores: 2 } as const;
    expect(calcularDinamica(p, { ...def, resumo: "media" })!.celulas[1]).toEqual(["PG", 5]);
    expect(calcularDinamica(p, { ...def, resumo: "maximo" })!.celulas[2]).toEqual(["PS", 10]);
    expect(calcularDinamica(p, { ...def, resumo: "minimo" })!.celulas.at(-1)).toEqual(["Total geral", 1]);
  });
});

describe("tabela dinâmica completa", () => {
  const vendas = () => lerCsv(["Data;Setor;Item;Valor;Qtd", "10/01/2025;PS;a;10;1", "15/02/2025;PS;b;20;2", "20/02/2026;PG;a;30;3", "05/05/2026;PG;b;40;4", "06/05/2026;PS;a;;5"].join("\n"));
  const def = (p: ReturnType<typeof vendas>, x: Partial<DefinicaoDinamica>): DefinicaoDinamica => ({ origem: p.abas[0]!.nome, intervalo: { l1: 0, c1: 0, l2: 5, c2: 4 }, linhas: [{ coluna: 1 }], valores: [{ coluna: 3, resumo: "soma" }], ...x });

  it("vários campos nas linhas, com subtotais", () => {
    const p = vendas();
    const r = calcularDinamica(p, def(p, { linhas: [{ coluna: 1 }, { coluna: 2 }], subtotais: true }))!;
    expect(r.celulas).toEqual([
      ["Setor", "Item", "Soma de Valor"],
      ["PG", "a", 30], [null, "b", 40], ["Total PG", null, 70],
      ["PS", "a", 10], [null, "b", 20], ["Total PS", null, 30],
      ["Total geral", null, 100],
    ]);
    expect(r.tipos).toEqual(["cabecalho", "dado", "dado", "subtotal", "dado", "dado", "subtotal", "total"]);
  });

  it("vários valores, também com campo nas colunas", () => {
    const p = vendas();
    const valores = [{ coluna: 3, resumo: "soma" as const }, { coluna: 4, resumo: "maximo" as const }];
    expect(calcularDinamica(p, def(p, { valores }))!.celulas).toEqual([["Setor", "Soma de Valor", "Máx. de Qtd"], ["PG", 70, 4], ["PS", 30, 5], ["Total geral", 100, 5]]);
    expect(calcularDinamica(p, def(p, { valores, colunas: [{ coluna: 2 }] }))!.celulas).toEqual([
      ["Valores", null, null, null, null, null, null],
      [null, "a", null, "b", null, "Total geral", null],
      ["Setor \\ Item", "Soma de Valor", "Máx. de Qtd", "Soma de Valor", "Máx. de Qtd", "Soma de Valor", "Máx. de Qtd"],
      ["PG", 30, 3, 40, 4, 70, 4],
      ["PS", 10, 5, 20, 2, 30, 5],
      ["Total geral", 40, 5, 60, 4, 100, 5],
    ]);
  });

  it("datas por ano, trimestre e mês, na ordem do calendário", () => {
    const p = vendas();
    expect(campoEhData(p, p.abas[0]!, { l1: 0, c1: 0, l2: 5, c2: 4 }, 0)).toBe(true);
    expect(campoEhData(p, p.abas[0]!, { l1: 0, c1: 0, l2: 5, c2: 4 }, 3)).toBe(false);
    const r = calcularDinamica(p, def(p, { linhas: [{ coluna: 0, agrupar: "ano" }, { coluna: 0, agrupar: "mes" }] }))!;
    expect(r.celulas).toEqual([["Data (ano)", "Data (mês)", "Soma de Valor"], ["2025", "jan", 10], [null, "fev", 20], ["2026", "fev", 30], [null, "mai", 40], ["Total geral", null, 100]]);
    expect(calcularDinamica(p, def(p, { linhas: [{ coluna: 0, agrupar: "trimestre" }] }))!.celulas.slice(1, 3)).toEqual([["T1", 60], ["T2", 40]]);
  });

  it("filtro esconde e aparece embaixo; valor novo entra", () => {
    const p = vendas();
    const d = def(p, { filtros: [{ coluna: 2, ocultos: ["b"] }] });
    const r = calcularDinamica(p, d)!;
    expect(r.celulas.map((x) => x[0])).toEqual(["Setor", "PG", "PS", "Total geral", null, "Filtro: Item = a"]);
    expect(r.celulas[3]![1]).toBe(40);
    p.abas[0]!.celulas.set("5,2", { valor: "c", texto: "c", estilo: 0 });
    p.abas[0]!.celulas.set("5,3", { valor: 5, texto: "5", estilo: 0 });
    expect(calcularDinamica(p, d)!.celulas[3]![1]).toBe(45);
    expect(rotulosDoCampo(p.abas[0]!, d.intervalo, { coluna: 2 }).map((x) => x.texto)).toEqual(["a", "b", "c"]);
  });

  it("porcentagens, distintos, ordem pelo valor; contagem não conta vazias", () => {
    const p = vendas();
    const r = calcularDinamica(p, def(p, { ordem: "menor", valores: [{ coluna: 3, resumo: "soma", mostrar: "total" }, { coluna: 3, resumo: "contagem" }, { coluna: 2, resumo: "distintos" }] }))!;
    expect(r.celulas.slice(1)).toEqual([["PS", 0.3, 2, 2], ["PG", 0.7, 2, 2], ["Total geral", 1, 4, 2]]);
    expect(r.formatos).toEqual(["General", "0.0%", "General", "General"]);
    const l = calcularDinamica(p, def(p, { colunas: [{ coluna: 2 }], valores: [{ coluna: 3, resumo: "soma", mostrar: "coluna" }] }))!;
    expect(l.celulas[2]).toEqual(["PG", 0.75, 40 / 60, 0.7]);
  });

  it("a definição acompanha renomear a origem e inserir ou excluir linhas e colunas; desfazer volta", () => {
    const p = vendas();
    const base = p.abas[0]!;
    const nova = abaVazia("D");
    nova.dinamica = def(p, {});
    p.abas.push(nova);
    const total = () => calcularDinamica(p, nova.dinamica!)?.celulas.at(-1)?.[1];
    comandoRenomearAba(p, base, "Base").fazer();
    expect(total()).toBe(100);
    const l = inserirLinhas(base, 0, 2, p);
    l.fazer();
    const c = inserirColunas(base, 1, 1, p);
    c.fazer();
    expect(nova.dinamica!.intervalo).toEqual({ l1: 2, c1: 0, l2: 7, c2: 5 });
    expect(total()).toBe(100);
    const x = excluirColunas(base, 4, 1, p);
    x.fazer();
    expect(calcularDinamica(p, nova.dinamica!)).toBeNull(); // a coluna do valor sumiu
    x.desfazer();
    c.desfazer();
    l.desfazer();
    expect(nova.dinamica!.intervalo).toEqual({ l1: 0, c1: 0, l2: 5, c2: 4 });
    expect(total()).toBe(100);
  });

  it("dados numa tabela: atualizar usa o tamanho de agora", () => {
    const p = vendas();
    const a = p.abas[0]!;
    const t = { nome: "Vendas", intervalo: { l1: 0, c1: 0, l2: 3, c2: 4 }, estilo: null, cabecalho: true, totais: false, linhasZebradas: false, colunasZebradas: false, primeiraColuna: false, ultimaColuna: false };
    a.tabelas = [t];
    const d = def(p, { tabela: "Vendas", intervalo: { l1: 0, c1: 0, l2: 3, c2: 4 } });
    expect(calcularDinamica(p, d)!.celulas.at(-1)![1]).toBe(60);
    t.intervalo.l2 = 4;
    expect(calcularDinamica(p, d)!.celulas.at(-1)![1]).toBe(100);
  });

  it("vai para o .xlsx e volta; definição estragada é ignorada", () => {
    const p = vendas();
    const nova = abaVazia("D");
    nova.dinamica = def(p, { filtros: [{ coluna: 2, ocultos: ['b "<&'] }], ordem: "maior", subtotais: true, colunas: [] });
    preencherAba(nova, calcularDinamica(p, nova.dinamica)!, () => 0, String);
    p.abas.push(nova);
    const volta = lerXlsx(escreverXlsx(p));
    expect(volta.abas[1]!.dinamica).toEqual(nova.dinamica);
    expect(volta.abas[0]!.dinamica).toBeUndefined();
    expect(definicaoDeTexto("{")).toBeNull();
    expect(definicaoDeTexto('{"origem":"A","intervalo":{"l1":0,"c1":0,"l2":1e12,"c2":1},"linhas":[],"valores":[{"coluna":0,"resumo":"soma"}]}')).toBeNull();
    expect(definicaoDeTexto('{"origem":"A","intervalo":{"l1":0,"c1":0,"l2":9,"c2":1},"linhas":0,"valores":1,"resumo":"constructor"}')).toBeNull();
    expect(definicaoDeTexto('{"origem":"A","intervalo":{"l1":0,"c1":0,"l2":9,"c2":1},"linhas":0,"valores":1,"resumo":"media"}')?.valores).toEqual([{ coluna: 1, resumo: "media" }]);
  });

  it("coluna com valores únicos demais avisa em vez de travar", () => {
    const p = lerCsv(["k;v", ...Array.from({ length: 900 }, (_, i) => `${i};1`)].join("\n"));
    const d: DefinicaoDinamica = { origem: p.abas[0]!.nome, intervalo: { l1: 0, c1: 0, l2: 900, c2: 1 }, linhas: [{ coluna: 0 }], colunas: [{ coluna: 0 }], valores: [{ coluna: 1, resumo: "soma" }] };
    expect(() => calcularDinamica(p, d)).toThrow(/grande demais/);
  });
});

describe("tabela dinâmica: campo calculado, recolher e segmentação", () => {
  const vendas = () => lerCsv(["Data;Setor;Item;Valor;Qtd", "10/01/2025;PS;a;10;1", "15/02/2025;PS;b;20;2", "20/02/2026;PG;a;30;3", "05/05/2026;PG;b;40;4", "06/05/2026;PS;a;;5"].join("\n"));
  const def = (p: ReturnType<typeof vendas>, x: Partial<DefinicaoDinamica>): DefinicaoDinamica => ({ origem: p.abas[0]!.nome, intervalo: { l1: 0, c1: 0, l2: 5, c2: 4 }, linhas: [{ coluna: 1 }], valores: [{ coluna: 3, resumo: "soma" }], ...x });

  it("campo calculado faz a conta sobre as somas do grupo (como o Excel), inclusive no total", () => {
    const p = vendas();
    const r = calcularDinamica(p, def(p, { calculados: [{ nome: "Preço médio", formula: "=Valor/Qtd" }] }))!;
    expect(r.celulas[0]).toEqual(["Setor", "Soma de Valor", "Preço médio"]);
    expect(r.celulas.slice(1)).toEqual([["PG", 70, 10], ["PS", 30, 3.75], ["Total geral", 100, 100 / 15]]);
  });

  it("campo calculado sozinho, com número, parênteses, potência e nome entre aspas", () => {
    const p = vendas();
    const r = calcularDinamica(p, def(p, { valores: [], calculados: [{ nome: "Conta", formula: "=('Valor' + Qtd*2) * 0,5 - 2^2" }] }))!;
    expect(r.celulas.slice(1)).toEqual([["PG", (70 + 14) * 0.5 - 4], ["PS", (30 + 16) * 0.5 - 4], ["Total geral", (100 + 30) * 0.5 - 4]]);
  });

  it("divisão por zero mostra #DIV/0!; fórmula errada explica em português", () => {
    const p = vendas();
    const r = calcularDinamica(p, def(p, { calculados: [{ nome: "x", formula: "=Valor/(Qtd-Qtd)" }] }))!;
    expect(r.celulas[1]![2]).toBe("#DIV/0!");
    const campos = [{ nome: "Valor", coluna: 3 }, { nome: "Preço unitário", coluna: 4 }];
    expect(compilarCalculado("=Valor*", campos)).toMatch(/Não entendi/);
    expect(compilarCalculado("=Custo-1", campos)).toMatch(/Não há campo chamado "Custo"/);
    expect(compilarCalculado("=(Valor", campos)).toMatch(/parêntese/);
    expect(compilarCalculado("=2+2", campos)).toMatch(/pelo menos um campo/);
    expect(compilarCalculado("=Preço unitário*2", campos)).not.toBeTypeOf("string"); // o nome com espaço também é achado sem aspas
  });

  it("recolher um grupo mostra só a linha com o total dele", () => {
    const p = vendas();
    const d = def(p, { linhas: [{ coluna: 1 }, { coluna: 2 }] });
    const aberto = calcularDinamica(p, d)!;
    expect(aberto.grupos!.map((g) => [g.l, g.c, g.recolhido])).toEqual([[1, 0, false], [3, 0, false]]);
    const pg = aberto.grupos![0]!.chave;
    const fechado = calcularDinamica(p, { ...d, recolhidos: [pg] })!;
    expect(fechado.celulas.slice(1)).toEqual([["PG", null, 70], ["PS", "a", 10], [null, "b", 20], ["Total geral", null, 100]]);
    expect(fechado.grupos![0]!.recolhido).toBe(true);
  });

  it("segmentação, recolhidos e calculados vão para o arquivo e voltam; lixo é recusado", () => {
    const p = vendas();
    const d = def(p, { calculados: [{ nome: "Médio", formula: "=Valor/Qtd" }], recolhidos: ["\u0000ps"], segmentacoes: [1, 2] });
    expect(definicaoDeTexto(JSON.stringify(d))).toEqual({ ...d, colunas: [] });
    const lixo = definicaoDeTexto(JSON.stringify({ ...d, calculados: [{ nome: 1 }], segmentacoes: [-1, "a", 99999], recolhidos: [5] }))!;
    expect(lixo.calculados).toBeUndefined();
    expect(lixo.segmentacoes).toBeUndefined();
    expect(lixo.recolhidos).toBeUndefined();
  });
});

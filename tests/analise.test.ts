import { describe, expect, it } from "vitest";
import { acharMeta, atingirMeta, celulasComErro, celulasEspeciais, celulasInvalidas, juntarEmIntervalos, lerIntervalo, linhasDoFiltroAvancado, mudancasConsolidar, mudancasSerie, nomeDoRotulo, nomesDaSelecao, valoresDaSerie } from "../src/analise";
import { lerCsv } from "../src/csv";
import { empurrarCelulas, type Comando } from "../src/edicao";
import { recalcular } from "../src/formulas";
import { chave, type Planilha } from "../src/model";
import { serialDeData } from "../src/datas";

const cel = (p: Planilha, ref: string, aba = 0) => {
  const m = /^([A-Z])(\d+)$/.exec(ref)!;
  return p.abas[aba]!.celulas.get(chave(Number(m[2]) - 1, m[1]!.charCodeAt(0) - 65));
};
const por = (p: Planilha, ref: string, formula: string, aba = 0): void => {
  const m = /^([A-Z])(\d+)$/.exec(ref)!;
  const [l, c] = [Number(m[2]) - 1, m[1]!.charCodeAt(0) - 65];
  p.abas[aba]!.celulas.set(chave(l, c), { valor: null, texto: "", formula, estilo: 0 });
  p.abas[aba]!.linhas = Math.max(p.abas[aba]!.linhas, l + 1);
  p.abas[aba]!.colunas = Math.max(p.abas[aba]!.colunas, c + 1);
  recalcular(p);
};
const i = (l1: number, c1: number, l2: number, c2: number) => ({ l1, c1, l2, c2 });

describe("Atingir meta", () => {
  it("reta, curva, e o que não tem solução", () => {
    expect(acharMeta((x) => 2 * x + 1, 7, 0)).toMatchObject({ x: 3, achou: true });
    expect(acharMeta((x) => x * x, 2, 1).x).toBeCloseTo(Math.SQRT2, 9);
    expect(acharMeta((x) => x * x * x - x, 0.5, 100).achou).toBe(true);
    expect(acharMeta((x) => x * x + 1, 0, 5).achou).toBe(false);
    expect(acharMeta(() => null, 1, 0).achou).toBe(false);
    // onde a conta não existe (log de negativo), volta
    expect(acharMeta((x) => (x > 0 ? Math.log(x) : null), -3, 1).x).toBeCloseTo(Math.exp(-3), 6);
    // degrau: só a bisseção acha
    expect(acharMeta((x) => Math.atan(x - 500), 1, 0).achou).toBe(true);
  });

  it("na planilha: acha a taxa e deixa tudo como estava", () => {
    const p = lerCsv("10;5;0");
    por(p, "C1", "A1*B1+2");
    const r = atingirMeta(p, p.abas[0]!, "0,2", 102, "0,0");
    expect(r).toMatchObject({ x: 20, achou: true });
    expect(cel(p, "A1")!.valor).toBe(10);
    expect(cel(p, "C1")!.valor).toBe(52);
  });
});

describe("Consolidar", () => {
  const p = lerCsv("Produto;Jan;Fev\nBola;1;2\nRede;3;4");
  const outra = lerCsv("Produto;Fev;Mar\nrede;10;20\nMeia;5;6").abas[0]!;
  outra.nome = "Outra";
  p.abas.push(outra);
  const destino = { aba: p.abas[0]!, l: 10, c: 0 };
  const fontes = [{ aba: p.abas[0]!, intervalo: i(0, 0, 2, 2) }, { aba: outra, intervalo: i(0, 0, 2, 2) }];
  const tabela = (ms: ReturnType<typeof mudancasConsolidar>) => Object.fromEntries(ms.map((m) => [m.chave, m.depois?.valor]));

  it("pelos rótulos, mesmo em ordem diferente", () => {
    const t = tabela(mudancasConsolidar(p, destino, fontes, { funcao: "SUM", linhaDeCima: true, colunaDaEsquerda: true }));
    expect([t["10,1"], t["10,2"], t["10,3"]]).toEqual(["Jan", "Fev", "Mar"]);
    expect([t["12,0"], t["12,1"], t["12,2"], t["12,3"]]).toEqual(["Rede", 3, 14, 20]);
    expect(t["13,1"]).toBeUndefined();
  });

  it("por posição e com outras contas", () => {
    const so = fontes.map((f) => ({ ...f, intervalo: i(1, 1, 2, 2) }));
    expect(tabela(mudancasConsolidar(p, destino, so, { funcao: "MAX", linhaDeCima: false, colunaDaEsquerda: false }))).toEqual({ "10,0": 10, "10,1": 20, "11,0": 5, "11,1": 6 });
    expect(tabela(mudancasConsolidar(p, destino, so, { funcao: "AVERAGE", linhaDeCima: false, colunaDaEsquerda: false }))["10,0"]).toBe(5.5);
  });
});

describe("Filtro avançado", () => {
  const p = lerCsv("Nome;Idade;Cidade;;Idade;Cidade\nAna;30;Rio;;>25;Rio\nBeto;20;Rio;;<21;\nCaio;40;Lages;;;\nAna;30;Rio;;;");
  const a = p.abas[0]!;
  const lista = { aba: a, intervalo: i(0, 0, 4, 2) };
  it("colunas são E, linhas são OU", () => {
    expect(linhasDoFiltroAvancado(lista, { aba: a, intervalo: i(0, 4, 2, 5) }, false).linhas).toEqual([1, 2, 4]);
    expect(linhasDoFiltroAvancado(lista, { aba: a, intervalo: i(0, 4, 1, 5) }, true).linhas).toEqual([1]);
  });
  it("texto vale para o que começa com ele, e título errado é avisado", () => {
    const q = lerCsv("Nome;;Nome;Cor\nAnabela;;Ana;x\nMariana;;;");
    const l = { aba: q.abas[0]!, intervalo: i(0, 0, 2, 0) };
    expect(linhasDoFiltroAvancado(l, { aba: q.abas[0]!, intervalo: i(0, 2, 1, 2) }, false).linhas).toEqual([1]);
    expect(linhasDoFiltroAvancado(l, { aba: q.abas[0]!, intervalo: i(0, 2, 1, 3) }, false).desconhecido).toBe("Cor");
  });
});

describe("Ir para especial, inválidos e erros", () => {
  it("separa constantes, fórmulas, vazias e erros", () => {
    const p = lerCsv("1;a;;x\n2;;3;y");
    por(p, "A3", "A1/0");
    const a = p.abas[0]!;
    const t = (tipo: Parameters<typeof celulasEspeciais>[2]) => celulasEspeciais(a, i(0, 0, 2, 3), tipo, { l: 0, c: 0 });
    expect(t("numeros")).toEqual([[0, 0], [1, 0], [1, 2]]);
    expect(t("textos")).toEqual([[0, 1], [0, 3], [1, 3]]);
    expect(t("formulas")).toEqual([[2, 0]]);
    expect(t("erros")).toEqual([[2, 0]]);
    expect(t("vazias")).toContainEqual([0, 2]);
    expect(t("ultima")).toEqual([[2, 3]]);
    expect(celulasComErro(a)).toEqual([{ l: 2, c: 0, codigo: "#DIV/0!" }]);
  });
  it("junta células em retângulos", () => {
    expect(juntarEmIntervalos([[0, 0], [0, 1], [1, 0], [1, 1], [3, 5]])).toEqual([i(0, 0, 1, 1), i(3, 5, 3, 5)]);
  });
  it("dados inválidos", () => {
    const p = lerCsv("5\n50\n7");
    p.abas[0]!.validacoes = [{ intervalos: [i(0, 0, 9, 0)], tipo: "whole", operador: "between", formula1: "1", formula2: "10" } as never];
    expect(celulasInvalidas(p, 0)).toEqual([[1, 0]]);
  });
});

describe("nomes, intervalos e séries", () => {
  it("rótulos viram nomes válidos", () => {
    expect(nomeDoRotulo("Total geral (R$)")).toBe("Total_geral_R");
    expect(nomeDoRotulo("2024")).toBe("_2024");
    expect(nomeDoRotulo("A1")).toBe("_A1");
    expect(nomeDoRotulo("  ")).toBeNull();
    const p = lerCsv("Item;Preço\nBola;3\nRede;4");
    expect(nomesDaSelecao(p.abas[0]!, i(0, 0, 2, 1), { cima: true, esquerda: true, baixo: false, direita: false }).map((x) => x.nome).sort()).toEqual(["Bola", "Preço", "Rede"]);
  });
  it("lê intervalos escritos", () => {
    const p = lerCsv("1;2");
    const a = p.abas[0]!;
    expect(lerIntervalo(p, a, "=$B$2:A1")!.intervalo).toEqual(i(0, 0, 1, 1));
    expect(lerIntervalo(p, a, "Nada!A1")).toBeNull();
    expect(lerIntervalo(p, a, "1+")).toBeNull();
    p.nomes = [{ nome: "Base", ref: "$A$1:$B$1" }];
    expect(lerIntervalo(p, a, "base")!.intervalo).toEqual(i(0, 0, 0, 1));
  });
  it("série linear, geométrica e por datas", () => {
    expect(valoresDaSerie(1, { sentido: "colunas", tipo: "linear", incremento: 0.1 }, 4)).toEqual([1, 1.1, 1.2, 1.3]);
    expect(valoresDaSerie(1, { sentido: "colunas", tipo: "crescimento", incremento: 2, limite: 10 }, 99)).toEqual([1, 2, 4, 8]);
    const jan = serialDeData(2026, 1, 31)!;
    expect(valoresDaSerie(jan, { sentido: "colunas", tipo: "mes", incremento: 1 }, 3)).toEqual([jan, serialDeData(2026, 2, 28), serialDeData(2026, 3, 31)]);
    const sexta = serialDeData(2026, 1, 2)!;
    expect(valoresDaSerie(sexta, { sentido: "colunas", tipo: "diaUtil", incremento: 1 }, 2)).toEqual([sexta, serialDeData(2026, 1, 5)]);
  });
  it("na planilha: uma célula só vai até o limite", () => {
    const p = lerCsv("1");
    expect(mudancasSerie(p, p.abas[0]!, i(0, 0, 0, 0), { sentido: "colunas", tipo: "linear", incremento: 2, limite: 7 }).map((m) => m.depois!.valor)).toEqual([3, 5, 7]);
    expect(mudancasSerie(p, p.abas[0]!, i(0, 0, 0, 2), { sentido: "linhas", tipo: "linear", incremento: 1 }).map((m) => m.chave)).toEqual(["0,1", "0,2"]);
  });
});

describe("inserir e excluir células empurrando", () => {
  it("empurra só as colunas da seleção, e as fórmulas acompanham", () => {
    const p = lerCsv("1;10\n2;20\n3;30");
    por(p, "D1", "A2+B2");
    const a = p.abas[0]!;
    const c = empurrarCelulas(p, a, i(1, 0, 1, 0), "baixo") as Comando;
    c.fazer();
    expect(cel(p, "A2")).toBeUndefined();
    expect([cel(p, "A3")!.valor, cel(p, "A4")!.valor, cel(p, "B2")!.valor]).toEqual([2, 3, 20]);
    expect(cel(p, "D1")!.formula).toBe("A3+B2");
    c.desfazer();
    expect(cel(p, "D1")!.formula).toBe("A2+B2");
    expect(cel(p, "A2")!.valor).toBe(2);
  });
  it("exclui puxando para a esquerda; o que sumiu vira #REF!", () => {
    const p = lerCsv("1;2;3\n4;5;6");
    por(p, "A5", "B1+C1");
    const c = empurrarCelulas(p, p.abas[0]!, i(0, 1, 0, 1), "esquerda") as Comando;
    c.fazer();
    expect(cel(p, "B1")!.valor).toBe(3);
    expect(cel(p, "C1")).toBeUndefined();
    expect(cel(p, "C2")!.valor).toBe(6);
    expect(cel(p, "A5")!.formula).toBe("#REF!+B1");
  });
  it("não corta mesclagem ao meio", () => {
    const p = lerCsv("1;2\n3;4");
    p.abas[0]!.mesclagens = [i(1, 0, 1, 1)];
    expect(typeof empurrarCelulas(p, p.abas[0]!, i(0, 0, 0, 0), "baixo")).toBe("string");
    expect(typeof empurrarCelulas(p, p.abas[0]!, i(0, 0, 0, 1), "baixo")).toBe("object");
  });
});

import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { escreverXlsx } from "../src/escrever";
import { comCopias, copiarMinigraficos, comDados, comOpcoes, distribuir, faixaDigitada, grupoDaCelula, grupoNovo, opcoesDe, opcoesNovas, palpite, semMinigraficos } from "../src/minigraficosEditar";
import { desenharSparkline, lerSparklines, limitesDoGrupo } from "../src/sparklines";
import { lerXlsx } from "../src/xlsx";

const plan = () => lerCsv("Nome;Jan;Fev;Mar\nAna;1;-2;3\nBia;4;5;60");
const F = (l1: number, c1: number, l2: number, c2: number) => ({ l1, c1, l2, c2 });

describe("criar minigráficos", () => {
  it("reparte os dados por linha ou por coluna", () => {
    const a = plan().abas[0]!;
    const n = a.nome;
    expect(distribuir(a, F(1, 1, 2, 3), F(1, 4, 2, 4)).map((x) => [x.l, x.c, x.formula.replace(/^.*!/, "")])).toEqual([[1, 4, "B2:D2"], [2, 4, "B3:D3"]]);
    expect(distribuir(a, F(1, 1, 2, 3), F(3, 1, 3, 3)).map((x) => x.formula.replace(/^.*!/, ""))).toEqual(["B2:B3", "C2:C3", "D2:D3"]);
    // quadrado: a direção do destino decide
    expect(distribuir(a, F(0, 0, 1, 1), F(5, 0, 5, 1))[0]!.formula).toMatch(/A1:A2$/);
    expect(distribuir(a, F(0, 0, 1, 1), F(5, 0, 6, 0))[0]!.formula).toMatch(/A1:B1$/);
    expect(() => distribuir(a, F(1, 1, 2, 3), F(1, 4, 1, 4))).toThrow(/uma célula só/);
    expect(() => distribuir(a, F(1, 1, 2, 3), F(1, 4, 9, 4))).toThrow(/9 células/);
    expect(() => distribuir(a, F(1, 1, 2, 3), F(1, 4, 2, 5))).toThrow(/uma linha só/);
    expect(n).toBeTruthy();
  });

  it("palpite pela seleção: os números à esquerda, ou o destino à direita dos dados", () => {
    const a = plan().abas[0]!;
    expect(palpite(a, F(1, 4, 2, 4))).toEqual({ dados: F(1, 1, 2, 3), onde: F(1, 4, 2, 4) });
    expect(palpite(a, F(0, 0, 2, 3))).toEqual({ dados: F(1, 1, 2, 3), onde: F(1, 4, 2, 4) });
    expect(palpite(a, F(9, 9, 9, 9)).dados).toBeNull();
  });

  it("intervalo digitado: com aba, com = e com erro explicado", () => {
    const p = plan();
    const a = p.abas[0]!;
    a.nome = "P&D d'água";
    expect(faixaDigitada(p, a, "='P&D d''água'!$B$2:$D$2", "Dados")).toEqual({ aba: a, i: F(1, 1, 1, 3) });
    expect(() => faixaDigitada(p, a, "Nada!A1", "Dados")).toThrow(/não existe/);
    expect(() => faixaDigitada(p, a, "abc", "Dados")).toThrow(/escreva um intervalo/);
  });

  it("salvar e reabrir mantém tipo, cores, pontos e escala", () => {
    const p = plan();
    const a = p.abas[0]!;
    a.nome = "P&D d'água";
    const o = opcoesNovas("column");
    Object.assign(o, { cor: "#112233", eixo: true, mesmaEscala: true });
    o.ligados.alto = true;
    o.cores.alto = "#00AA00";
    a.preservado = { sparklines: [grupoNovo(o, distribuir(a, F(1, 1, 2, 3), F(1, 4, 2, 4)))] };
    const q = lerXlsx(escreverXlsx(p));
    const b = q.abas[0]!;
    const [g] = lerSparklines(b.preservado!.sparklines!, []);
    expect(g).toMatchObject({ tipo: "column", cor: "#112233", eixo: "#000000", pontos: { alto: "#00AA00" }, minimo: "group", maximo: "group", vazios: "gap" });
    expect(g!.itens.map((i) => i.aba)).toEqual(["P&D d'água", "P&D d'água"]);
    expect(limitesDoGrupo(q, b, g!)).toEqual({ min: -2, max: 60 });
    expect(opcoesDe(g!)).toMatchObject({ tipo: "column", cor: "#112233", eixo: true, mesmaEscala: true });
  });
});

describe("alterar minigráficos", () => {
  const DO_ARQUIVO = `<x14:sparklineGroup manualMax="9" type="column" maxAxisType="custom" high="1" xmlns:x14="x" xmlns:xm="y"><x14:colorSeries theme="4" tint="-0.5"/><x14:colorNegative theme="5"/><x14:colorAxis rgb="FF000000"/><x14:colorHigh theme="6"/><x14:sparklines><x14:sparkline><xm:f>P!A1:C1</xm:f><xm:sqref>D1</xm:sqref></x14:sparkline><x14:sparkline><xm:f>P!A2:C2</xm:f><xm:sqref>D2</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>`;

  it("mudar uma opção mantém as cores do tema e o limite fixo do eixo", () => {
    const antes = opcoesDe(lerSparklines([DO_ARQUIVO], [])[0]!);
    expect(comOpcoes(DO_ARQUIVO, antes, antes)).toBe(DO_ARQUIVO);
    const x = comOpcoes(DO_ARQUIVO, { ...antes, tipo: "line", ligados: { ...antes.ligados, marcadores: true }, cores: { ...antes.cores, marcadores: "#ABCDEF" } }, antes);
    expect(x).toContain('<x14:colorSeries theme="4" tint="-0.5"/>');
    expect(x).toContain('manualMax="9"');
    expect(x).not.toContain("type=\"column\"");
    // a ordem do formato: marcadores entre o eixo e o ponto alto
    expect(x).toMatch(/colorAxis[^>]*><x14:colorMarkers rgb="FFABCDEF"\/><x14:colorHigh/);
    expect(lerSparklines([x], [])[0]).toMatchObject({ tipo: "line", marcadores: true, corMarcador: "#ABCDEF", maximo: 9 });
  });

  it("trocar os dados de uma célula e apagar", () => {
    expect(grupoDaCelula([DO_ARQUIVO], 1, 3)).toBe(0);
    expect(grupoDaCelula([DO_ARQUIVO], 5, 3)).toBe(-1);
    const x = comDados(DO_ARQUIVO, 1, 3, "'P&D'!A9:C9");
    expect(lerSparklines([x], [])[0]!.itens.map((i) => [i.aba, i.l1])).toEqual([["P", 0], ["P&D", 8]]);
    const um = semMinigraficos([DO_ARQUIVO], F(0, 3, 0, 3))!;
    expect(lerSparklines(um, [])[0]!.itens).toHaveLength(1);
    expect(semMinigraficos([DO_ARQUIVO], F(0, 0, 5, 5))).toBeUndefined();
  });

  it("o ponto alto e o negativo ganham a cor escolhida; vazio como zero ou ligado", () => {
    const pintou: string[] = [];
    let linhas = 0;
    const ctx = new Proxy({ fillStyle: "" } as Record<string, unknown>, {
      get: (t, k) => (k === "fillStyle" ? t.fillStyle : (): void => {
        if (k === "fillRect") pintou.push(String(t.fillStyle));
        if (k === "lineTo") linhas++;
      }),
    }) as unknown as CanvasRenderingContext2D;
    const g = { ...lerSparklines([DO_ARQUIVO], [])[0]!, cor: "azul", corNegativa: "vermelho", negativos: true, pontos: { alto: "verde" }, vazios: "gap" as const };
    const r = { x: 0, y: 0, w: 60, h: 20 };
    desenharSparkline(ctx, g, [1, -2, null, 3], r);
    expect(pintou).toEqual(["azul", "vermelho", "verde"]);
    const reta = (vazios: "gap" | "zero" | "span"): number => {
      linhas = 0;
      desenharSparkline(ctx, { ...g, tipo: "line", vazios }, [1, 2, null, 3, 4], r);
      return linhas;
    };
    expect([reta("gap"), reta("span"), reta("zero")]).toEqual([2, 3, 4]);
  });
});

describe("copiar e preencher minigráficos", () => {
  const cel = (l: number, c: number) => ({ l1: l, c1: c, l2: l, c2: c });
  const grupo = grupoNovo(opcoesNovas("line"), [{ l: 0, c: 5, formula: "Dados!A1:E1" }, { l: 1, c: 5, formula: "'Minha & aba'!$A$2:E2" }]);
  const onde = (xmls: string[] | undefined) => (xmls ?? []).map((x) => [...x.matchAll(/<xm:f>([^<]*)<\/xm:f><xm:sqref>([^<]*)</g)].map((m) => `${m[2]}=${m[1]}`));

  it("preencher: entra no mesmo grupo, os dados andam e o que tem $ fica", () => {
    const [a, b] = copiarMinigraficos([grupo], { l1: 0, c1: 5, l2: 1, c2: 5 });
    const r = comCopias([grupo], [{ de: a!, l: 2, c: 5 }, { de: b!, l: 3, c: 5 }], { l1: 2, c1: 5, l2: 3, c2: 5 }, { mesmoGrupo: true });
    expect(onde(r)).toEqual([["F1=Dados!A1:E1", "F2='Minha &amp; aba'!$A$2:E2", "F3=Dados!A3:E3", "F4='Minha &amp; aba'!$A$2:E4"]]);
  });

  it("colar: grupo novo com a mesma aparência, no lugar do que havia", () => {
    const [a] = copiarMinigraficos([grupo], cel(0, 5));
    const r = comCopias([grupo], [{ de: a!, l: 1, c: 5 }], cel(1, 5));
    expect(onde(r)).toEqual([["F1=Dados!A1:E1"], ["F2=Dados!A2:E2"]]);
    expect(r![1]!.slice(0, r![1]!.indexOf("<x14:sparklines>"))).toBe(grupo.slice(0, grupo.indexOf("<x14:sparklines>")));
  });

  it("dados fora da planilha não geram minigráfico; mover não troca os dados", () => {
    const [a] = copiarMinigraficos([grupo], cel(0, 5));
    expect(onde(comCopias([grupo], [{ de: a!, l: 0, c: 3 }], cel(0, 3)))).toHaveLength(1);
    expect(onde(comCopias(undefined, [{ de: a!, l: 0, c: 3 }], cel(0, 3), { andar: false }))).toEqual([["D1=Dados!A1:E1"]]);
  });
});

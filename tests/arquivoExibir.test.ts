import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { lerArquivo } from "../src/arquivo";
import { lerCsv } from "../src/csv";
import { inserirColunas, inserirLinhas } from "../src/edicao";
import { escreverXlsx } from "../src/escrever";
import { escreverHtml } from "../src/exportarHtml";
import { formulaDeR1C1 } from "../src/htmlxml";
import { hashAntigo, restricaoDeModificar, senhaDeModificarConfere, xmlSenhaDeModificar } from "../src/protecao";
import { camposSylk, lerSylk } from "../src/sylk";
import { lerXlsx } from "../src/xlsx";

describe("SYLK", () => {
  const SLK = [
    "ID;PWXL;N;E", "P;PGeneral", "P;P0.00", "P;Pdd/mm/yyyy", "P;FArial;M200", "P;FArial;M280;SB",
    "F;P0;DG0G8;M300", "F;W1 1 20", "F;SM1;Y1;X1", "C;K\"Pre\x1bNKco;; total\"", "C;X2;K\"a;;b\"",
    "F;P1;FG0G;Y2;X1", "C;K1.5", "C;X2;K3;ER[0]C[-1]*2;D", "C;Y3;X1;K4", "C;X2;K8;S;R2;C2", "C;Y4;X1;K#N/A", "C;X2;KTRUE", "C;X3;K12;ESUM(C1:C2)", "E", "C;Y9;X9;K1",
  ].join("\r\n");

  it("campos com ;; e escapes", () => {
    expect(camposSylk('C;X1;K"a;;b"')).toEqual(["C", "X1", 'K"a;b"']);
  });

  it("valores, fórmulas (também a compartilhada), formatos e larguras", () => {
    const p = lerSylk(SLK, { nome: "vendas.slk" });
    const a = p.abas[0]!;
    const v = (k: string): unknown => a.celulas.get(k)?.valor;
    expect(a.nome).toBe("vendas");
    expect([v("0,0"), v("0,1"), v("1,0"), v("3,0"), v("3,1"), v("8,8")]).toEqual(["Preço; total", "a;b", 1.5, "#N/A", true, undefined]);
    expect([a.celulas.get("1,1")!.formula, a.celulas.get("2,1")!.formula, a.celulas.get("3,2")!.formula]).toEqual(["A2*2", "A3*2", "SUM($A:$B)"]);
    expect(p.estilos[a.celulas.get("1,0")!.estilo]!.formato).toBe("0.00");
    expect(p.estilos[a.celulas.get("0,0")!.estilo]).toMatchObject({ negrito: true, tamanho: 14, fonte: "Arial" });
    expect(a.largurasColunas.get(0)).toBe(145);
  });

  it("abre pelo conteúdo, seja qual for a extensão", async () => {
    const p = lerArquivo(new TextEncoder().encode(SLK), { nome: "dados.csv" });
    expect(p.abas[0]!.celulas.get("1,0")!.valor).toBe(1.5);
  });

  it("R1C1 de linhas e colunas inteiras, sem mexer em nomes, funções e textos", () => {
    expect(formulaDeR1C1("SUM(C1:C3)+SUM(R2)+SUM(C[-1])", 4, 2)).toBe("SUM($A:$C)+SUM($2:$2)+SUM(B:B)");
    expect(formulaDeR1C1('RC[1]&"C1"&RC1_x', 0, 0)).toContain('B1&"C1"');
    expect(formulaDeR1C1("R1C1:R[1]C[1]", 0, 0)).toBe("$A$1:B2");
  });
});

describe("página da Web", () => {
  it("todas as abas visíveis, sem dividir a tabela larga e sem deixar passar HTML", () => {
    const p = lerCsv(`<b>x</b>;${Array.from({ length: 60 }, (_, i) => `c${i}`).join(";")}\n1;2`);
    p.abas.push({ ...lerCsv("dois").abas[0]!, nome: "A & B" }, { ...lerCsv("segredo").abas[0]!, nome: "Oculta", oculta: "hidden" });
    const h = escreverHtml(p, "Rel <1>");
    expect(h).toContain("<title>Rel &lt;1&gt;</title>");
    expect(h).toContain("&lt;b&gt;x&lt;/b&gt;");
    expect(h).not.toMatch(/<b>x<\/b>|segredo|<script/);
    expect(h.match(/<table/g)).toHaveLength(2);
    expect(h).toContain("A &amp; B</a>");
    expect(h).toContain("c59");
  });
});

describe("senha para modificar", () => {
  it("vai e volta; a errada não passa; antes de workbookPr", async () => {
    const p = lerCsv("a");
    expect(restricaoDeModificar(p)).toBeNull();
    p.compartilhamento = await xmlSenhaDeModificar("abc", 'Zé "&"');
    const bytes = escreverXlsx(p);
    const wb = strFromU8(unzipSync(bytes)["xl/workbook.xml"]!);
    expect(wb.indexOf("<fileSharing")).toBeGreaterThan(0);
    expect(wb.indexOf("<fileSharing")).toBeLessThan(wb.indexOf("<sheets"));
    const q = lerXlsx(bytes);
    expect(restricaoDeModificar(q)).toEqual({ temSenha: true, quem: 'Zé "&"' });
    expect(await senhaDeModificarConfere(q, "abc")).toBe(true);
    expect(await senhaDeModificarConfere(q, "abC")).toBe(false);
  });

  it("a antiga (reservationPassword) e a só recomendada", async () => {
    const p = lerCsv("a");
    p.compartilhamento = `<fileSharing userName="x" reservationPassword="${hashAntigo("abc")}"/>`;
    expect(await senhaDeModificarConfere(p, "abc")).toBe(true);
    expect(await senhaDeModificarConfere(p, "x")).toBe(false);
    p.compartilhamento = '<fileSharing readOnlyRecommended="1"/>';
    expect(restricaoDeModificar(p)).toEqual({ temSenha: false, quem: "" });
  });
});

describe("modos de exibição", () => {
  const ID = "0A1B2C3D-1111-4222-8333-0123456789AB";
  const pasta = () => {
    const p = lerCsv("a;b;c\n1;2;3\n4;5;6\n7;8;9");
    p.vistas = [{ id: ID, nome: "Resumo & total" }];
    p.abas[0]!.vistas = [{
      id: ID, ativa: true, zoom: 1.5, grade: false, cabecalhos: false, congelarLinhas: 1, congelarColunas: 0, ocultaLinhas: new Set([1, 2]), ocultaColunas: new Set([2]),
      filtro: { intervalo: { l1: 0, c1: 0, l2: 3, c2: 2 }, colunas: new Map([[0, new Set(["1"])]]) }, celula: { l: 3, c: 1 },
    }];
    return p;
  };

  it("vão e voltam no xlsx, sem virar nomes definidos nem mudar a aba", () => {
    const p = pasta();
    const bytes = escreverXlsx(p);
    const xml = strFromU8(unzipSync(bytes)["xl/worksheets/sheet1.xml"]!);
    expect(xml).toContain("<customSheetViews>");
    const q = lerXlsx(bytes);
    const a = q.abas[0]!;
    expect(q.vistas).toEqual(p.vistas);
    expect(a.vistas![0]).toMatchObject({ id: ID, ativa: true, zoom: 1.5, grade: false, cabecalhos: false, congelarLinhas: 1, ocultaLinhas: new Set([1, 2]), ocultaColunas: new Set([2]), celula: { l: 3, c: 1 } });
    expect(a.vistas![0]!.filtro!.intervalo).toEqual({ l1: 0, c1: 0, l2: 3, c2: 2 });
    expect([a.filtro, a.congelarLinhas, a.ocultaLinhas.size, q.nomes?.length ?? 0]).toEqual([undefined, 0, 0, 0]);
    expect(lerXlsx(escreverXlsx(q)).abas[0]!.vistas).toEqual(a.vistas);
  });

  it("acompanham linhas e colunas inseridas, e o desfazer", () => {
    const p = pasta();
    const a = p.abas[0]!;
    const c = inserirLinhas(a, 0, 1, p);
    c.fazer();
    expect([...a.vistas![0]!.ocultaLinhas]).toEqual([2, 3]);
    inserirColunas(a, 0, 1, p).fazer();
    expect([...a.vistas![0]!.ocultaColunas]).toEqual([3]);
    expect(a.vistas![0]!.filtro!.intervalo).toMatchObject({ l1: 1, c1: 1 });
  });
});

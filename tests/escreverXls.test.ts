import { describe, expect, it } from "vitest";
import { lerArquivo } from "../src/arquivo";
import { SessaoPlanilha } from "../src/automacao";
import { escreverXls, perdasNoXls } from "../src/escreverXls";
import { chave } from "../src/model";
import { lerFluxoOle } from "../src/xls";

function pasta() {
  const s = SessaoPlanilha.nova("Vendas");
  s.escreverMatriz("A1", [["Região", "Valor", "Ok"], ["Norte", 10.5, true], ["Sul", 20, false]]);
  s.escrever({ B4: "=SOMA(B2:B3)", C4: '=SE(B4>25;"alto";"baixo")', D4: "=1/0", E1: "texto longo ".repeat(50) });
  s.formatar("A1:C1", { negrito: true, fundo: "#1F6F8B", cor: "#FFFFFF" });
  s.formatar("B2:B4", { formato: "#,##0.00" });
  s.mesclar("A6:C6");
  s.larguraDasColunas("A", 150);
  s.congelar("A2");
  s.novaAba("Outra");
  s.escrever({ A1: "=Vendas!B4*2" }, "Outra");
  return s;
}

describe("gravar .xls (Excel 97–2003)", () => {
  it("é um arquivo composto com o fluxo Workbook (BIFF8)", () => {
    const b = escreverXls(pasta().planilha);
    const wb = lerFluxoOle(b, ["Workbook"])!;
    expect(wb[0]).toBe(0x09);
    expect(wb[1]).toBe(0x08);
    expect(wb[4]! | (wb[5]! << 8)).toBe(0x0600);
  });

  it("abre de volta igual: valores, fórmulas (com o resultado), estilos, mesclagem, largura e painel", () => {
    const s = pasta();
    const q = lerArquivo(escreverXls(s.planilha), { nome: "x.xls" });
    const a = q.abas[0]!;
    const v = (l: number, c: number) => a.celulas.get(chave(l, c));
    expect([v(1, 0)?.valor, v(1, 1)?.valor, v(1, 2)?.valor, v(2, 2)?.valor]).toEqual(["Norte", 10.5, true, false]);
    expect(v(3, 1)).toMatchObject({ valor: 30.5, formula: "SUM(B2:B3)" });
    expect(v(3, 2)).toMatchObject({ valor: "alto", formula: 'IF(B4>25,"alto","baixo")' });
    expect(v(3, 3)).toMatchObject({ valor: "#DIV/0!", erro: true });
    expect(v(0, 4)?.valor).toBe(s.aba().celulas.get(chave(0, 4))?.valor); // texto longo
    const e = q.estilos[v(0, 0)!.estilo]!;
    expect(e).toMatchObject({ negrito: true, fundo: "#1F6F8B", cor: "#FFFFFF" });
    expect(q.estilos[v(1, 1)!.estilo]!.formato).toBe("#,##0.00");
    expect(a.mesclagens).toEqual([{ l1: 5, l2: 5, c1: 0, c2: 2 }]);
    expect(a.largurasColunas.get(0)).toBe(150);
    expect([a.congelarLinhas, a.congelarColunas]).toEqual([1, 0]);
    expect(q.abas[1]!.celulas.get(chave(0, 0))).toMatchObject({ valor: 61, formula: "Vendas!B4*2" });
  });

  it("muitos textos diferentes (SST maior que um registro) voltam todos", () => {
    const s = SessaoPlanilha.nova();
    s.escreverMatriz("A1", Array.from({ length: 3000 }, (_, i) => [`texto número ${i} com acentuação ção`]));
    const q = lerArquivo(escreverXls(s.planilha), { nome: "x.xls" });
    expect(q.abas[0]!.celulas.get(chave(2999, 0))?.valor).toBe("texto número 2999 com acentuação ção");
    expect(q.abas[0]!.celulas.get(chave(1500, 0))?.valor).toBe("texto número 1500 com acentuação ção");
  });

  it("fórmula que o .xls não tem vai só com o valor; avisa o que fica de fora", () => {
    const s = SessaoPlanilha.nova();
    s.escrever({ A1: "=PROCX(1;{1};{5})", A2: "x" });
    s.validacaoLista("B1:B3", ["a", "b"]);
    const q = lerArquivo(escreverXls(s.planilha), { nome: "x.xls" });
    expect(q.abas[0]!.celulas.get(chave(0, 0))).toMatchObject({ valor: 5 });
    expect(q.abas[0]!.celulas.get(chave(0, 0))?.formula).toBeUndefined();
    expect(perdasNoXls(s.planilha)).toEqual(["validação de dados"]);
  });
});

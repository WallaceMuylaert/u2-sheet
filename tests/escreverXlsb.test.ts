import { describe, expect, it } from "vitest";
import { lerArquivo } from "../src/arquivo";
import { SessaoPlanilha } from "../src/automacao";
import { escreverXlsb, perdasNoXlsb } from "../src/escreverXlsb";
import { chave } from "../src/model";

function pasta() {
  const s = SessaoPlanilha.nova("Vendas");
  s.escreverMatriz("A1", [["Região", "Valor", "Ok"], ["Norte", 10.5, true], ["Sul", 20, false]]);
  s.escrever({ B4: "=SOMA(B2:B3)", C4: '=SE(B4>25;"alto";"baixo")', D4: "=1/0", A70000: "longe" });
  s.formatar("A1:C1", { negrito: true, italico: true, fundo: "#1F6F8B", cor: "#FFFFFF", bordas: "todas", alinhamento: "centro" });
  s.formatar("B2:B4", { formato: "#,##0.00" });
  s.mesclar("A6:C6");
  s.larguraDasColunas("A", 150);
  s.congelar("B2");
  s.novaAba("Outra");
  s.escrever({ A1: "=Vendas!B4*2" }, "Outra");
  return s;
}

describe("gravar .xlsb (pasta binária do Excel)", () => {
  it("abre de volta igual: valores, fórmulas, estilos, mesclagem, largura, painel e mais de 65536 linhas", () => {
    const q = lerArquivo(escreverXlsb(pasta().planilha), { nome: "x.xlsb" });
    const a = q.abas[0]!;
    const v = (l: number, c: number) => a.celulas.get(chave(l, c));
    expect([v(1, 0)?.valor, v(1, 1)?.valor, v(1, 2)?.valor, v(2, 2)?.valor]).toEqual(["Norte", 10.5, true, false]);
    expect(v(3, 1)).toMatchObject({ valor: 30.5, formula: "SUM(B2:B3)" });
    expect(v(3, 2)).toMatchObject({ valor: "alto", formula: 'IF(B4>25,"alto","baixo")' });
    expect(v(3, 3)).toMatchObject({ valor: "#DIV/0!", erro: true });
    expect(v(69999, 0)?.valor).toBe("longe");
    const e = q.estilos[v(0, 0)!.estilo]!;
    expect(e).toMatchObject({ negrito: true, italico: true, fundo: "#1F6F8B", cor: "#FFFFFF", alinhamentoH: "center" });
    expect(e.bordas.baixo?.estilo).toBe("thin");
    expect(q.estilos[v(1, 1)!.estilo]!.formato).toBe("#,##0.00");
    expect(a.mesclagens).toEqual([{ l1: 5, l2: 5, c1: 0, c2: 2 }]);
    expect(a.largurasColunas.get(0)).toBe(150);
    expect([a.congelarLinhas, a.congelarColunas]).toEqual([1, 1]);
    expect(q.abas[1]!.celulas.get(chave(0, 0))).toMatchObject({ valor: 61, formula: "Vendas!B4*2" });
  });
  it("avisa o que fica de fora", () => {
    const s = pasta();
    expect(perdasNoXlsb(s.planilha)).toEqual([]);
    s.validacaoLista("E1:E2", ["a"]);
    expect(perdasNoXlsb(s.planilha)).toEqual(["validação de dados"]);
  });
});

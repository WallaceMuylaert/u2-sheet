import { describe, expect, it } from "vitest";
import { corDaPessoa, estiloLocal, parDeCanais, paraRede, type MensagemColaboracao } from "../src/colaboracao";
import { lerCsv } from "../src/csv";
import { estiloDerivado } from "../src/edicao";

describe("edição em tempo real: peças", () => {
  it("o estilo viaja inteiro e vira o número certo do outro lado (reaproveita um igual)", () => {
    const a = lerCsv("x");
    const b = lerCsv("y");
    const e = estiloDerivado(a, 0, { negrito: true, fundo: "#FFFF00" });
    a.abas[0]!.celulas.get("0,0")!.estilo = e;
    const rede = paraRede(a, a.abas[0]!.celulas.get("0,0"))!;
    const n = b.estilos.length;
    const i = estiloLocal(b, rede.estilo);
    expect(b.estilos[i]).toMatchObject({ negrito: true, fundo: "#FFFF00" });
    expect(b.estilos.length).toBe(n + 1);
    expect(estiloLocal(b, rede.estilo)).toBe(i); // igual: não duplica
    expect(paraRede(a, undefined)).toBeNull();
  });

  it("cada pessoa tem sempre a mesma cor", () => {
    expect(corDaPessoa("Ana")).toBe(corDaPessoa("Ana"));
    expect(corDaPessoa("Ana")).toMatch(/^#[0-9A-F]{6}$/);
  });

  it("par de canais: o que um manda o outro recebe (cópia, nunca o mesmo objeto)", async () => {
    const [a, b] = parDeCanais();
    const recebidas: MensagemColaboracao[] = [];
    b.aoReceber((m) => recebidas.push(m));
    const m: MensagemColaboracao = { tipo: "cursor", de: "1", nome: "Ana", cor: "#000000", aba: "A", l: 1, c: 2 };
    a.enviar(m);
    await Promise.resolve();
    expect(recebidas).toEqual([m]);
    expect(recebidas[0]).not.toBe(m);
  });
});

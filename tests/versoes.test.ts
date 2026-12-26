import { describe, expect, it } from "vitest";
import { ArmazemNaMemoria, podar } from "../src/versoes";

describe("histórico de versões", () => {
  it("grava, lista da mais nova para a mais velha, lê e apaga por arquivo", async () => {
    let t = 1000;
    const a = new ArmazemNaMemoria(() => t++);
    const v1 = await a.gravar("vendas.xlsx", new Uint8Array([1]), "Automática");
    await a.gravar("vendas.xlsx", new Uint8Array([2]), "Salva");
    await a.gravar("outro.xlsx", new Uint8Array([9]), "Salva");
    expect((await a.listar("vendas.xlsx")).map((v) => v.rotulo)).toEqual(["Salva", "Automática"]);
    expect(Array.from((await a.ler("vendas.xlsx", v1.id))!)).toEqual([1]);
    await a.apagar("vendas.xlsx", v1.id);
    expect((await a.listar("vendas.xlsx")).length).toBe(1);
    expect((await a.listar("outro.xlsx")).length).toBe(1);
  });

  it("podar deixa só as mais novas", async () => {
    let t = 0;
    const a = new ArmazemNaMemoria(() => t++);
    for (let i = 0; i < 5; i++) await a.gravar("x", new Uint8Array([i]), `v${i}`);
    await podar(a, "x", 2);
    expect((await a.listar("x")).map((v) => v.rotulo)).toEqual(["v4", "v3"]);
  });

  it("a cópia guardada não muda se os bytes de fora mudarem", async () => {
    const a = new ArmazemNaMemoria();
    const b = new Uint8Array([1, 2]);
    const v = await a.gravar("x", b, "Salva");
    b[0] = 9;
    expect(Array.from((await a.ler("x", v.id))!)).toEqual([1, 2]);
  });
});

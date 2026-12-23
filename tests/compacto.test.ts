import { describe, expect, it } from "vitest";
import { cobertoPeloTeclado, ehCompacto } from "../src/compacto";

describe("modo compacto", () => {
  it("vale pela largura do componente", () => {
    expect(ehCompacto(390, 664, true)).toBe(true);
    expect(ehCompacto(640, 900, false)).toBe(true); // coluna estreita no computador
    expect(ehCompacto(768, 1024, true)).toBe(false);
  });
  it("celular deitado conta; painel baixo no computador, não", () => {
    expect(ehCompacto(844, 390, true)).toBe(true);
    expect(ehCompacto(844, 390, false)).toBe(false);
    expect(ehCompacto(1200, 390, true)).toBe(false);
  });
  it("componente ainda sem tamanho não é compacto", () => {
    expect(ehCompacto(0, 0, true)).toBe(false);
  });
});

describe("teclado virtual", () => {
  const vv = (height: number, offsetTop = 0, scale = 1): { height: number; offsetTop: number; scale: number } => ({ height, offsetTop, scale });
  it("mede só a parte do componente que ficou coberta", () => {
    expect(cobertoPeloTeclado(664, 664, vv(364))).toBe(300);
    expect(cobertoPeloTeclado(500, 664, vv(364))).toBe(136); // o componente acaba antes do fim da página
    expect(cobertoPeloTeclado(300, 664, vv(364))).toBe(0);
    expect(cobertoPeloTeclado(664, 664, vv(364, 100))).toBe(200); // o iOS empurrou a página
  });
  it("barra do navegador e zoom da página não são teclado", () => {
    expect(cobertoPeloTeclado(664, 664, vv(600))).toBe(0);
    expect(cobertoPeloTeclado(664, 664, vv(332, 0, 2))).toBe(0);
  });
});

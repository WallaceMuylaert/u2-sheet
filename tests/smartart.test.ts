import { describe, expect, it } from "vitest";
import { escreverXlsx } from "../src/escrever";
import { lerFormas, retanguloDaForma } from "../src/formas";
import { textoDaForma } from "../src/formasEditar";
import { lerXlsx } from "../src/xlsx";
import { comSmartArt } from "./smartartArquivo";

describe("SmartArt", () => {
  const confere = (b: Uint8Array) => {
    const p = lerXlsx(b);
    const aba = p.abas[0]!;
    const formas = lerFormas(aba.preservado?.formas ?? [], p.tema ?? []);
    expect(formas.map((f) => [f.geometria, textoDaForma(f), !!f.grupo])).toEqual([["roundRect", "Início", false], ["roundRect", "Fim", false], ["rect", "", true]]);
    const r = formas.map((f) => retanguloDaForma(aba, f));
    [[100, 100, 100, 100], [400, 100, 100, 100], [100, 50, 400, 200]].forEach(([x, y, w, h], i) => {
      expect(r[i]!.x).toBeCloseTo(x!, 0);
      expect(r[i]!.y).toBeCloseTo(y!, 0);
      expect(r[i]!.w).toBeCloseTo(w!, 0);
      expect(r[i]!.h).toBeCloseTo(h!, 0);
    });
    return p;
  };
  it("aparece como um grupo de formas, no lugar e no tamanho certos, e volta no arquivo salvo", () => {
    const p = confere(comSmartArt());
    const xml = p.abas[0]!.preservado!.formas![0]!;
    const ids = [...xml.matchAll(/cNvPr id="(\d+)"/g)].map((m) => m[1]);
    expect(new Set(ids).size).toBe(ids.length);
    expect(xml).not.toMatch(/dsp:|modelId/);
    confere(escreverXlsx(p));
  });
});

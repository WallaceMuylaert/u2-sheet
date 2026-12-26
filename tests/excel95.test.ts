import { describe, expect, it } from "vitest";
import { lerArquivo } from "../src/arquivo";
import { chave } from "../src/model";
import { escreverOle } from "../src/ole";

/** Monta um .xls do Excel 95 (BIFF5) registro por registro, como o Excel 5/95 grava. */
export function excel95(): Uint8Array {
  const reg = (tipo: number, ...partes: number[][]): number[] => {
    const dados = partes.flat();
    return [tipo & 0xff, tipo >> 8, dados.length & 0xff, dados.length >> 8, ...dados];
  };
  const u16 = (n: number) => [n & 0xff, (n >> 8) & 0xff];
  const u32 = (n: number) => [...u16(n & 0xffff), ...u16(n >>> 16)];
  const f64 = (n: number) => Array.from(new Uint8Array(new Float64Array([n]).buffer));
  const t8 = (s: string, tam: 1 | 2) => {
    const b = Array.from(s, (ch) => (ch === "ç" ? 0xe7 : ch === "ã" ? 0xe3 : ch.charCodeAt(0))); // página 1252
    return [...(tam === 1 ? [b.length] : u16(b.length)), ...b];
  };
  const fonte = (nome: string, negrito: boolean, icv = 0x7fff) => reg(0x0031, u16(220), u16(0), u16(icv), u16(negrito ? 700 : 400), u16(0), [0, 0, 0, 0], t8(nome, 1));
  // XF: fonte, formato, tipo, alinhamento, e 8 bytes de preenchimento e bordas
  const xf = (ifnt: number, ifmt: number, al = 0, a = 0, b = 0) => reg(0x00e0, u16(ifnt), u16(ifmt), u16(0x0001), [al, 0], u32(a), u32(b));
  const bof = (dt: number) => reg(0x0809, u16(0x0500), u16(dt), u16(0x0dbb), u16(0x07cc));
  const globais = (posAba: number) => [
    ...bof(0x0005),
    ...reg(0x0042, u16(1252)),
    ...fonte("Arial", false), ...fonte("Arial", true), ...fonte("Arial", false), ...fonte("Arial", false), ...fonte("Times New Roman", true, 10),
    ...reg(0x041e, u16(164), t8("0.00%", 1)),
    ...Array.from({ length: 15 }, () => xf(0, 0)).flat(),
    ...xf(0, 0), // 15: padrão das células
    ...xf(5, 0, 2), // 16: Times, negrito, vermelho, centralizado
    ...xf(0, 164), // 17: porcentagem
    // 18: fundo amarelo (paleta 13), padrão sólido; borda de baixo fina preta (8) e em cima média
    ...xf(0, 0, 0, 13 | (64 << 7) | (1 << 16) | (1 << 22) | (8 << 25), 2 | (8 << 9)),
    ...reg(0x0085, u32(posAba), [0, 0], t8("Relatório", 1)),
    ...reg(0x000a),
  ];
  const semPos = globais(0).length;
  const aba = [
    ...bof(0x0010),
    ...reg(0x007d, u16(0), u16(0), u16(20 * 256), u16(15), u16(0), u16(0)), // coluna A mais larga
    ...reg(0x0204, u16(0), u16(0), u16(16), t8("Situação", 2)),
    ...reg(0x0203, u16(1), u16(0), u16(15), f64(1234.5)),
    ...reg(0x027e, u16(2), u16(0), u16(17), u32((25 << 2) | 2 | 1)), // RK inteiro 25 / 100 = 0,25
    // fórmula com o resultado salvo (=A2*2): o valor vem; a fórmula do BIFF5 fica de fora
    ...reg(0x0006, u16(3), u16(0), u16(15), f64(2469), u16(0), u32(0), u16(3), [0x24, 1, 0]),
    // fórmula de texto: o resultado vem no registro STRING logo depois
    ...reg(0x0006, u16(4), u16(0), u16(18), [0, 0, 0, 0, 0, 0, 0xff, 0xff], u16(0), u32(0), u16(0)),
    ...reg(0x0207, t8("ação", 2)),
    ...reg(0x000a),
  ];
  return escreverOle([{ nome: "Book", dados: new Uint8Array([...globais(semPos), ...aba]) }]);
}

describe("Excel 95 (BIFF5)", () => {
  const p = lerArquivo(excel95(), { nome: "antigo.xls" });
  const aba = p.abas[0]!;
  const cel = (l: number, c: number) => aba.celulas.get(chave(l, c));
  const estilo = (l: number, c: number) => p.estilos[cel(l, c)!.estilo]!;

  it("abre, com o nome da aba e os textos na página de código (ç, ã)", () => {
    expect(aba.nome).toBe("Relatório");
    expect(cel(0, 0)?.valor).toBe("Situação");
    expect(cel(4, 0)?.valor).toBe("ação");
  });

  it("números, RK e o resultado salvo das fórmulas", () => {
    expect(cel(1, 0)?.valor).toBe(1234.5);
    expect(cel(2, 0)?.valor).toBe(0.25);
    expect(cel(3, 0)?.valor).toBe(2469);
  });

  it("fonte, formato, alinhamento, fundo, bordas e largura", () => {
    expect(estilo(0, 0)).toMatchObject({ fonte: "Times New Roman", negrito: true, alinhamentoH: "center" });
    expect(estilo(0, 0).cor).toBeDefined();
    expect(estilo(2, 0).formato).toBe("0.00%");
    expect(cel(2, 0)?.texto).toBe("25,00%");
    expect(estilo(4, 0).fundo).toBe("#FFFF00");
    expect(estilo(4, 0).bordas.baixo).toEqual({ estilo: "thin", cor: "#000000" });
    expect(estilo(4, 0).bordas.cima?.estilo).toBe("medium");
    expect(aba.largurasColunas.get(0)).toBeGreaterThan(140);
  });

});

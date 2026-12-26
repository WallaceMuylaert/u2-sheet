import { describe, expect, it } from "vitest";
import { aplicarTint, lerTema } from "../src/cores";
import { lerCsv } from "../src/csv";
import { estiloDerivado } from "../src/edicao";
import { escreverXlsx } from "../src/escrever";
import { mapaDeCores, TEMAS_DOCUMENTO, temaXmlCom, trocaDeTema } from "../src/temasDocumento";
import { lerXlsx } from "../src/xlsx";

const office = TEMAS_DOCUMENTO.find((t) => t.nome === "Office")!.cores;
const verde = TEMAS_DOCUMENTO.find((t) => t.nome === "Verde")!.cores;

describe("cores do tema do documento", () => {
  it("cada cor do tema e os tons dela vão para a mesma posição do tema novo; preto e branco ficam", () => {
    const m = mapaDeCores(office, verde);
    expect(m.get("#4472C4")).toBe("#549E39"); // destaque 1
    expect(m.get(aplicarTint("#4472C4", 0.8).toUpperCase())).toBe(aplicarTint("#549E39", 0.8).toUpperCase());
    expect(m.get(aplicarTint("#ED7D31", -0.25).toUpperCase())).toBe(aplicarTint("#8AB833", -0.25).toUpperCase());
    expect(m.has("#000000")).toBe(false);
    expect(m.has("#FFFFFF")).toBe(false);
  });

  it("troca as cores dos estilos e das regras condicionais; a cor própria (fora do tema) fica", () => {
    const p = lerCsv("a;b;c");
    const aba = p.abas[0]!;
    aba.celulas.get("0,0")!.estilo = estiloDerivado(p, 0, { fundo: "#4472C4", cor: "#FFFFFF" });
    aba.celulas.get("0,1")!.estilo = estiloDerivado(p, 0, { fundo: "#123456" });
    aba.condicionais = [{ intervalos: [{ l1: 0, l2: 0, c1: 0, c2: 2 }], prioridade: 1, tipo: "cellIs", operador: "greaterThan", formulas: ["1"], estilo: { fundo: "#ED7D31" } }];
    const t = trocaDeTema(p, verde, "Verde", office);
    expect(t.estilos[aba.celulas.get("0,0")!.estilo]!.fundo).toBe("#549E39");
    expect(t.estilos[aba.celulas.get("0,0")!.estilo]!.cor).toBe("#FFFFFF");
    expect(t.estilos[aba.celulas.get("0,1")!.estilo]!.fundo).toBe("#123456");
    expect(t.condicionais[0]![0]!.estilo!.fundo).toBe("#8AB833");
    expect(p.estilos[aba.celulas.get("0,0")!.estilo]!.fundo).toBe("#4472C4"); // não mexe na planilha: quem aplica é o comando
  });

  it("o theme1.xml novo (ou trocado) lê de volta as mesmas cores e vai para o .xlsx", () => {
    expect(lerTema(temaXmlCom(undefined, verde, "Verde"))).toEqual(verde);
    const comFontes = '<a:theme xmlns:a="x"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1></a:clrScheme><a:fontScheme name="Meu"/></a:themeElements></a:theme>';
    const trocado = temaXmlCom(comFontes, verde, "Verde");
    expect(trocado).toContain('<a:fontScheme name="Meu"/>'); // o resto do tema do arquivo fica
    expect(lerTema(trocado)).toEqual(verde);
    const p = lerCsv("a");
    const t = trocaDeTema(p, verde, "Verde", office);
    Object.assign(p, { estilos: t.estilos, tema: t.tema, temaXml: t.temaXml });
    expect(lerXlsx(escreverXlsx(p)).tema).toEqual(verde);
  });
});

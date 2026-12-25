import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { lerCsv } from "../src/csv";
import { comandoCelulas, copiarCelulas, mudancaEstilo, mudancaTexto, mudancasColar, mudancasMatriz } from "../src/edicao";
import { formulaParaOds } from "../src/escreverOds";
import { escreverXlsx } from "../src/escrever";
import { NOMES_DAS_FUNCOES, copiarFormula, deslocarReferencias, formulaDeTela, formulaParaTela, recalcular, renomearNomeNaFormula } from "../src/formulas";
import { chave, type Planilha } from "../src/model";
import { EN_US, PT_BR } from "../src/numfmt";
import { lerXlsx } from "../src/xlsx";

/** A1:B4 = 1..4 e 10..40; C1:C4 = textos. As fórmulas de teste ficam a partir de F. */
function montar(csv = "1;10;aa\n2;20;b\n3;30;cccc\n4;40;d") {
  const p = lerCsv(csv);
  const aba = p.abas[0]!;
  const poe = (l: number, c: number, t: string): void => {
    comandoCelulas("x", [mudancaTexto(p, aba, l, c, t, PT_BR)]).fazer();
    recalcular(p, { mudadas: [{ aba, chaves: [chave(l, c)] }] });
  };
  const v = (l: number, c: number) => aba.celulas.get(chave(l, c))?.valor ?? null;
  const bloco = (l: number, c: number, nl: number, nc: number) => Array.from({ length: nl }, (_, i) => Array.from({ length: nc }, (_, j) => v(l + i, c + j)));
  /** Calcula numa célula solta e devolve só o valor da origem. */
  const calc = (f: string) => {
    poe(20, 5, f);
    const x = v(20, 5);
    poe(20, 5, "");
    return x;
  };
  return { p, aba, poe, v, bloco, calc };
}

describe("LET e LAMBDA", () => {
  it("LET: variáveis, uma usando a outra, e a mais de dentro esconde a de fora", () => {
    const { calc } = montar();
    expect(calc("=LET(x;5;x*2)")).toBe(10);
    expect(calc("=LET(x;2;y;x+1;x*y)")).toBe(6);
    expect(calc("=LET(x;1;LET(x;10;x)+x)")).toBe(11);
    expect(calc("=LET(dados;A1:A4;SOMA(dados)/LINS(dados))")).toBe(2.5);
    expect(calc("=LET(d;A1:A2;SOMA(DESLOC(d;1;0)))")).toBe(5);
  });

  it("a variável ganha da função e do nome definido de mesmo nome", () => {
    const { p, calc } = montar();
    p.nomes = [{ nome: "taxa", ref: "100" }];
    expect(calc("=LET(taxa;2;taxa*3)")).toBe(6);
    expect(calc("=LET(e;LAMBDA(x;x+1);e(3))")).toBe(4); // E( é AND em português
    expect(calc("=taxa*2")).toBe(200);
  });

  it("LAMBDA: chamada direta, guardada em variável, com captura e devolvendo outra função", () => {
    const { calc } = montar();
    expect(calc("=LAMBDA(x;y;x*y)(3;4)")).toBe(12);
    expect(calc("=LET(k;10;f;LAMBDA(x;x*k);f(2)+f(3))")).toBe(50);
    expect(calc("=LAMBDA(x;LAMBDA(y;x-y))(10)(3)")).toBe(7);
    expect(calc("=LAMBDA(x;x+1)")).toBe("#CALC!");
    expect(calc("=LAMBDA(x;y;x)(1)")).toBe("#VALUE!");
  });

  it("nome definido com LAMBDA, inclusive recursivo; recursão sem fim dá erro e não trava", () => {
    const { p, aba, poe, v, calc } = montar();
    p.nomes = [
      { nome: "Dobro", ref: "_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)" },
      { nome: "Fat", ref: "_xlfn.LAMBDA(_xlpm.n,IF(_xlpm.n<2,1,_xlpm.n*Fat(_xlpm.n-1)))" },
      { nome: "Sempre", ref: "_xlfn.LAMBDA(_xlpm.n,Sempre(_xlpm.n+1))" },
      { nome: "Explode", ref: "_xlfn.LAMBDA(_xlpm.n,Explode(_xlpm.n+1)+Explode(_xlpm.n+2))" },
      { nome: "ComA1", ref: "_xlfn.LAMBDA(_xlpm.x,_xlpm.x+Planilha1!$A$1)" },
    ];
    aba.nome = "Planilha1";
    expect(calc("=Dobro(21)")).toBe(42);
    expect(calc("=Fat(10)")).toBe(3628800);
    expect(calc("=Fat(200)")).toBeGreaterThan(1e300);
    expect(calc("=Sempre(1)")).toBe("#NUM!");
    expect(calc("=Explode(1)")).toBe("#NUM!");
    expect(calc("=Dobro(2)+LET(x;1;Dobro(x))")).toBe(6);
    // quem usa a função recalcula quando muda a célula lida lá dentro
    poe(8, 0, "=ComA1(1)");
    poe(0, 0, "50");
    expect(v(8, 0)).toBe(51);
  }, 60_000);

  it("MAP, REDUCE, SCAN, BYROW, BYCOL e MAKEARRAY", () => {
    const { poe, bloco, calc } = montar();
    poe(0, 5, "=MAP(A1:A4;B1:B4;LAMBDA(a;b;a+b))");
    expect(bloco(0, 5, 4, 1)).toEqual([[11], [22], [33], [44]]);
    poe(0, 6, "=SCAN(0;A1:A4;LAMBDA(t;x;t+x))");
    expect(bloco(0, 6, 4, 1)).toEqual([[1], [3], [6], [10]]);
    poe(0, 7, "=BYROW(A1:B4;LAMBDA(l;SOMA(l)))");
    expect(bloco(0, 7, 4, 1)).toEqual([[11], [22], [33], [44]]);
    poe(6, 5, "=BYCOL(A1:B4;SOMA)"); // função passada pelo nome
    expect(bloco(6, 5, 1, 2)).toEqual([[10, 100]]);
    poe(8, 5, "=MAKEARRAY(2;3;LAMBDA(l;c;l*10+c))");
    expect(bloco(8, 5, 2, 3)).toEqual([[11, 12, 13], [21, 22, 23]]);
    expect(calc("=REDUCE(100;A1:A4;LAMBDA(t;x;t+x))")).toBe(110);
    expect(calc("=REDUCE(;A1:A4;LAMBDA(t;x;t*x))")).toBe(24);
    expect(calc("=MAP(A1:A2;LAMBDA(x;A1:A3))")).toBe("#CALC!");
  });

  it("texto da fórmula: arquivo com prefixos, tela sem eles", () => {
    const f = "LET(x;1;f;LAMBDA(y;y+x);f(x)+SOMA(BYROW(A1:B2;SOMA)))";
    const g = "_xlfn.LET(_xlpm.x,1,_xlpm.f,_xlfn.LAMBDA(_xlpm.y,_xlpm.y+_xlpm.x),_xlpm.f(_xlpm.x)+SUM(_xlfn.BYROW(A1:B2,_xleta.SUM)))";
    expect(formulaDeTela(f, PT_BR)).toBe(g);
    expect(formulaParaTela(g, PT_BR)).toBe(f);
    expect(formulaParaTela(g, EN_US)).toBe("LET(x,1,f,LAMBDA(y,y+x),f(x)+SUM(BYROW(A1:B2,SUM)))");
    expect(formulaParaTela("_xlfn.XLOOKUP(1,A1:A2,B1:B2)", EN_US)).toBe("XLOOKUP(1,A1:A2,B1:B2)");
    expect(copiarFormula(g, 1, 0)).toBe(g.replace("A1:B2", "A2:B3"));
    expect(deslocarReferencias("_xlfn.LAMBDA(_xlpm.x,_xlpm.x+A5)(A6)", "P", "P", "l", 0, 1, "inserir")).toBe("_xlfn.LAMBDA(_xlpm.x,_xlpm.x+A6)(A7)");
    expect(renomearNomeNaFormula("Dobro(x)+_xlfn.LET(_xlpm.x,1,_xlpm.x)", "x", "y")).toBe("Dobro(y)+_xlfn.LET(_xlpm.x,1,_xlpm.x)");
    expect(renomearNomeNaFormula("Dobro(1)", "Dobro", "Duplo")).toBe("Duplo(1)");
    expect(formulaDeTela("LET(1;2;3)", PT_BR)).toBeNull();
    expect(formulaParaOds(g)).toBeNull(); // o .ods não tem LET: vai o resultado
  });

  it("função que o U2 não conhece mantém o prefixo ao reescrever a fórmula", () => {
    expect(copiarFormula("_xlfn.GROUPBY(A1:A3,B1:B3)", 1, 0)).toBe("_xlfn.GROUPBY(A2:A4,B2:B4)");
  });
});

describe("LAMBDA com parâmetros opcionais e ISOMITTED", () => {
  it("parâmetro entre colchetes pode faltar; ISOMITTED (ÉOMITIDO) diz se faltou", () => {
    const { calc } = montar();
    const f = "LAMBDA(a;[b];SE(ÉOMITIDO(b);a;a+b))";
    expect(calc(`=${f}(1)`)).toBe(1);
    expect(calc(`=${f}(1;2)`)).toBe(3);
    // passado vazio também conta como omitido
    expect(calc(`=${f}(5;)`)).toBe(5);
    expect(calc("=LAMBDA(a;[b];ISOMITTED(a))(1)")).toBe(false);
  });

  it("omitido vale vazio nas contas; faltar obrigatório ou sobrar argumento dá #VALUE!", () => {
    const { calc } = montar();
    expect(calc("=LAMBDA(a;[b];a+b)(4)")).toBe(4);
    expect(calc("=LAMBDA(a;[b];[c];a)()")).toBe("#VALUE!");
    expect(calc("=LAMBDA(a;[b];a)(1;2;3)")).toBe("#VALUE!");
  });

  it("nome definido com parâmetro opcional; obrigatório depois de opcional é erro de sintaxe", () => {
    const { p, calc } = montar();
    p.nomes = [{ nome: "Somar", ref: "_xlfn.LAMBDA(_xlpm.a,[_xlpm.b],IF(_xlfn.ISOMITTED(_xlpm.b),_xlpm.a,_xlpm.a+_xlpm.b))" }];
    expect(calc("=Somar(2)")).toBe(2);
    expect(calc("=Somar(2;3)")).toBe(5);
    expect(formulaDeTela("LAMBDA([a];b;a)", PT_BR)).toBeNull();
  });

  it("texto: [b] na tela e [_xlpm.b] no arquivo, ida e volta", () => {
    const f = "LAMBDA(a;[b];SE(ÉOMITIDO(b);a;a+b))(1)";
    const g = "_xlfn.LAMBDA(_xlpm.a,[_xlpm.b],IF(_xlfn.ISOMITTED(_xlpm.b),_xlpm.a,_xlpm.a+_xlpm.b))(1)";
    expect(formulaDeTela(f, PT_BR)).toBe(g);
    expect(formulaParaTela(g, PT_BR)).toBe(f);
    expect(formulaParaTela(g, EN_US)).toBe("LAMBDA(a,[b],IF(ISOMITTED(b),a,a+b))(1)");
  });
});

describe("A1# (resultado espalhado) e @ (um valor só) digitados", () => {
  it("A1# pega o resultado espalhado inteiro e acompanha quando ele muda de tamanho", () => {
    const { poe, v, calc } = montar();
    poe(0, 5, "=SEQUÊNCIA(3)");
    expect(calc("=SOMA(F1#)")).toBe(6);
    expect(calc("=LINS(F1#)")).toBe(3);
    poe(0, 7, "=SOMA(F1#)");
    expect(v(0, 7)).toBe(6);
    poe(0, 5, "=SEQUÊNCIA(4)");
    expect(v(0, 7)).toBe(10);
    // célula que não espalha: #REF!, como no Excel
    expect(calc("=SOMA(A1#)")).toBe("#REF!");
  });

  it("A1# no arquivo é _xlfn.ANCHORARRAY, ida e volta, também com outra aba", () => {
    expect(formulaDeTela("SOMA(F1#)", PT_BR)).toBe("SUM(_xlfn.ANCHORARRAY(F1))");
    expect(formulaParaTela("SUM(_xlfn.ANCHORARRAY(F1))", PT_BR)).toBe("SOMA(F1#)");
    expect(formulaParaTela("SUM(_xlfn.ANCHORARRAY(Plan2!$F$1))", EN_US)).toBe("SUM(Plan2!$F$1#)");
    expect(copiarFormula("SUM(_xlfn.ANCHORARRAY(F1))", 1, 0)).toBe("SUM(_xlfn.ANCHORARRAY(F2))");
  });

  it("@ pega o valor da mesma linha ou coluna da fórmula; fora do intervalo dá #VALUE!", () => {
    const { poe, v, calc } = montar();
    poe(1, 7, "=@A1:A4*2"); // linha 2: A2 = 2
    expect(v(1, 7)).toBe(4);
    poe(1, 7, "");
    expect(calc("=@A1:A4")).toBe("#VALUE!"); // a fórmula de teste fica na linha 21
    expect(calc("=@A1")).toBe(1);
    expect(calc("=@{5\\6}")).toBe(5);
  });

  it("@ no arquivo é _xlfn.SINGLE, ida e volta", () => {
    expect(formulaDeTela("@A1:A4*2", PT_BR)).toBe("_xlfn.SINGLE(A1:A4)*2");
    expect(formulaParaTela("_xlfn.SINGLE(A1:A4)*2", PT_BR)).toBe("@A1:A4*2");
    expect(formulaParaTela("_xlfn.SINGLE(Dobro(A1:A4))", EN_US)).toBe("@Dobro(A1:A4)");
  });
});

describe("nomes das funções", () => {
  it("o nome que a tela mostra é aceito de volta", () => {
    const erradas = NOMES_DAS_FUNCOES.filter((n) => {
      const arquivo = n === "LET" ? "_xlfn.LET(_xlpm.x,1,_xlpm.x)" : `${n}(1)`;
      const guardada = formulaDeTela(formulaParaTela(arquivo, PT_BR), PT_BR);
      return guardada?.replace(/_xl[a-z]+\./g, "") !== arquivo.replace(/_xl[a-z]+\./g, "");
    });
    expect(erradas).toEqual([]);
  });
});

describe("Ctrl+Shift+Enter numa célula só", () => {
  it("continua matricial ao salvar e reabrir, e calcula a matriz inteira", () => {
    const { p, aba } = montar();
    comandoCelulas("x", mudancasMatriz(p, aba, { l1: 9, c1: 5, l2: 9, c2: 5 }, "=MÁXIMO(SE(A1:A4<3;B1:B4))", PT_BR)!).fazer();
    recalcular(p);
    expect(aba.celulas.get(chave(9, 5))?.valor).toBe(20);
    const bytes = escreverXlsx(p);
    expect(strFromU8(unzipSync(bytes)["xl/worksheets/sheet1.xml"]!)).toContain('<c r="F10"><f t="array" ref="F10">');
    const cel = lerXlsx(bytes).abas[0]!.celulas.get(chave(9, 5))!;
    expect(cel.matriz).toEqual({ filas: 1, cols: 1 });
    expect(cel.dinamica).toBeUndefined();
  });
});

describe("qualquer fórmula digitada se espalha", () => {
  it("contas com intervalos, funções de um valor e condições", () => {
    const { poe, bloco } = montar();
    poe(0, 5, "=A1:A4*2");
    expect(bloco(0, 5, 4, 1)).toEqual([[2], [4], [6], [8]]);
    poe(0, 6, "=NÚM.CARACT(C1:C4)");
    expect(bloco(0, 6, 4, 1)).toEqual([[2], [1], [4], [1]]);
    poe(0, 7, '=SE(A1:A4>2;"alto";"baixo")');
    expect(bloco(0, 7, 4, 1)).toEqual([["baixo"], ["baixo"], ["alto"], ["alto"]]);
    poe(6, 5, "=PROCX(3;A1:A4;A1:C4)");
    expect(bloco(6, 5, 1, 3)).toEqual([[3, 30, "cccc"]]);
    poe(8, 5, "=LIN(A1:A3)");
    expect(bloco(8, 5, 3, 1)).toEqual([[1], [2], [3]]);
    poe(12, 5, "=A1:A2+{10\\20}");
    expect(bloco(12, 5, 2, 2)).toEqual([[11, 21], [12, 22]]);
  });

  it("dentro de quem resume, a matriz inteira conta", () => {
    const { calc } = montar();
    expect(calc("=SOMARPRODUTO(NÚM.CARACT(C1:C4))")).toBe(8);
    expect(calc("=SOMARPRODUTO(--ÉNÚM(A1:C4))")).toBe(8);
    expect(calc("=SOMA(MAIOR(A1:A4;{1\\2}))")).toBe(7);
    expect(calc("=SOMA(CONT.SE(A1:A4;A1:A4))")).toBe(4);
    expect(calc("=SOMA(SE(A1:A4>1;B1:B4))")).toBe(90);
    expect(calc("=SOMA(SEERRO(1/(A1:A4-1);0))")).toBeCloseTo(1 + 1 / 2 + 1 / 3);
    expect(calc("=LINS(FILTRAR(A1:A4;A1:A4>2))")).toBe(2);
    expect(calc("=LIN()*100+COL()")).toBe(2106);
  });

  it("espalhamento que lê outro espalhamento assenta na mesma edição", () => {
    const { poe, bloco } = montar();
    poe(0, 7, "=F1:F4+1"); // lê o que ainda não existe
    poe(0, 5, "=A1:A4*2");
    expect(bloco(0, 7, 4, 1)).toEqual([[3], [5], [7], [9]]);
    poe(0, 0, "100");
    expect(bloco(0, 7, 4, 1)).toEqual([[201], [5], [7], [9]]);
  });

  it("obstáculo dá #SPILL! e some quando o caminho libera; apagar a origem limpa tudo", () => {
    const { poe, v, bloco } = montar();
    poe(2, 5, "x");
    poe(0, 5, "=A1:A4*2");
    expect(v(0, 5)).toBe("#SPILL!");
    poe(2, 5, "");
    expect(bloco(0, 5, 4, 1)).toEqual([[2], [4], [6], [8]]);
    poe(0, 5, "");
    expect(bloco(0, 5, 4, 1)).toEqual([[null], [null], [null], [null]]);
  });

  it("formatar as células espalhadas não quebra o resultado", () => {
    const { p, aba, poe, bloco } = montar();
    poe(0, 5, "=A1:A4*2");
    comandoCelulas("x", [0, 1, 2, 3].map((l) => mudancaEstilo(p, aba, l, 5, { negrito: true }))).fazer();
    recalcular(p);
    expect(bloco(0, 5, 4, 1)).toEqual([[2], [4], [6], [8]]);
  });

  it("copiar e colar a fórmula continua espalhando", () => {
    const { p, aba, poe, bloco } = montar();
    poe(0, 5, "=$A1:$A4*2");
    const alvo = { l1: 0, c1: 8, l2: 0, c2: 8 };
    comandoCelulas("x", mudancasColar(p, aba, copiarCelulas(aba, { l1: 0, c1: 5, l2: 0, c2: 5 }), alvo, "formulas")).fazer();
    recalcular(p);
    expect(bloco(0, 8, 4, 1)).toEqual([[2], [4], [6], [8]]);
  });

  it("fórmula comum de arquivo antigo dá um valor só, o da própria linha", () => {
    const { p, aba } = montar();
    aba.celulas.set(chave(2, 5), { valor: null, texto: "", estilo: 0, formula: "A1:A4*2" });
    aba.celulas.set(chave(9, 5), { valor: null, texto: "", estilo: 0, formula: "A1:A4*2" });
    recalcular(p);
    expect(aba.celulas.get(chave(2, 5))?.valor).toBe(6);
    expect(aba.celulas.get(chave(3, 5))).toBeUndefined();
    expect(aba.celulas.get(chave(9, 5))?.valor).toBe("#VALUE!");
  });
});

describe("EXPAND, WRAPROWS, WRAPCOLS e RANDARRAY", () => {
  it("mudam o formato da matriz", () => {
    const { poe, bloco, calc } = montar();
    poe(0, 5, "=EXPAND(A1:A2;3;2;0)");
    expect(bloco(0, 5, 3, 2)).toEqual([[1, 0], [2, 0], [0, 0]]);
    poe(6, 5, '=WRAPROWS(A1:A4;3;"-")');
    expect(bloco(6, 5, 2, 3)).toEqual([[1, 2, 3], [4, "-", "-"]]);
    poe(10, 5, "=WRAPCOLS(A1:A4;2)");
    expect(bloco(10, 5, 2, 2)).toEqual([[1, 3], [2, 4]]);
    poe(14, 5, "=RANDARRAY(2;2;5;6;VERDADEIRO)");
    expect(bloco(14, 5, 2, 2).flat().every((x) => x === 5 || x === 6)).toBe(true);
    expect(calc("=EXPAND(A1:A4;2)")).toBe("#VALUE!");
  });
});

describe("gravar e ler matrizes dinâmicas", () => {
  const reler = (p: Planilha) => {
    const bytes = escreverXlsx(p);
    const z = unzipSync(bytes);
    const txt = (k: string) => (z[k] ? strFromU8(z[k]!) : "");
    return { volta: lerXlsx(bytes), txt };
  };

  it("saem com a marca do Excel 365 e voltam dinâmicas", () => {
    const { p, poe } = montar();
    poe(0, 5, "=A1:A4*2");
    poe(0, 6, "=SOMA(A1:A4)");
    const { volta, txt } = reler(p);
    const folha = txt("xl/worksheets/sheet1.xml");
    expect(folha).toContain('<c r="F1" cm="1"><f t="array" ref="F1:F4">A1:A4*2</f>');
    expect(folha).toContain('<c r="G1"><f>SUM(A1:A4)</f>');
    expect(txt("xl/metadata.xml")).toContain('fDynamic="1"');
    expect(txt("[Content_Types].xml")).toContain("sheetMetadata+xml");
    expect(txt("xl/_rels/workbook.xml.rels")).toContain('Target="metadata.xml"');
    const a = volta.abas[0]!;
    expect(a.celulas.get(chave(0, 5))).toMatchObject({ dinamica: true, derrame: { filas: 4, cols: 1 } });
    expect(a.celulas.get(chave(0, 5))?.matriz).toBeUndefined();
    a.celulas.get(chave(1, 0))!.valor = 50;
    recalcular(volta);
    expect(a.celulas.get(chave(1, 5))?.valor).toBe(100);
  });

  it("a que hoje dá um valor só continua dinâmica depois de salvar", () => {
    const { p, poe } = montar();
    poe(0, 5, "=FILTRAR(A1:A4;A1:A4>3)");
    const { volta } = reler(p);
    const a = volta.abas[0]!;
    expect(a.celulas.get(chave(0, 5))).toMatchObject({ valor: 4, dinamica: true });
    a.celulas.get(chave(2, 0))!.valor = 9;
    recalcular(volta);
    expect([a.celulas.get(chave(0, 5))?.valor, a.celulas.get(chave(1, 5))?.valor]).toEqual([9, 4]);
  });

  it("sem fórmula dinâmica, nada muda no arquivo", () => {
    const { p, poe } = montar();
    poe(0, 5, "=SOMA(A1:A4)");
    const { txt } = reler(p);
    expect(txt("xl/metadata.xml")).toBe("");
    expect(txt("xl/worksheets/sheet1.xml")).not.toContain("cm=");
  });
});

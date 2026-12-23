import { comRotulo, cor, criarCaixa, linha, lista, marcador, numero, texto } from "./caixa";
import { NOMES_MINIGRAFICO, type OpcoesMinigrafico } from "./minigraficosEditar";
import { DESTAQUES, type Destaque } from "./sparklines";

export interface PedidoDeMinigrafico {
  opcoes: OpcoesMinigrafico;
  dados: string;
  /** Só ao criar. */
  onde: string;
}

/** Caixa do minigráfico. `onde` null = editando (a célula já está escolhida). `aceitar` lança um erro se algo não servir. */
export function criarDialogoMinigrafico(o: OpcoesMinigrafico, dados: string, onde: string | null, aceitar: (p: PedidoDeMinigrafico) => void, cancelar: () => void): HTMLElement {
  const tipo = lista(Object.entries(NOMES_MINIGRAFICO), o.tipo);
  const cDados = texto(dados);
  cDados.placeholder = "ex.: B2:F6";
  const cOnde = texto(onde ?? "");
  cOnde.placeholder = "ex.: G2:G6";
  const serie = cor(o.cor, "Cor da série");
  const peso = numero(o.espessura, 0.25, 6, 0.25);
  const rPeso = comRotulo("Espessura (pt)", peso);
  const pontos = (Object.keys(DESTAQUES) as Destaque[]).map((d) => {
    const m = marcador(DESTAQUES[d].rotulo, o.ligados[d]);
    const c = cor(o.cores[d], `Cor: ${DESTAQUES[d].rotulo}`);
    c.addEventListener("input", () => (m.campo.checked = true));
    const el = linha(m.el, c);
    Object.assign(el.style, { justifyContent: "space-between", flexWrap: "nowrap" });
    return { d, m, c, el };
  });
  const grade = document.createElement("div");
  Object.assign(grade.style, { display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(170px, 1fr))", gap: "2px 18px" });
  grade.append(...pontos.map((p) => p.el));
  const eixo = marcador("Mostrar o eixo no zero", o.eixo);
  const escala = marcador("Mesma escala em todos do grupo", o.mesmaEscala);
  const ajustar = (): void => {
    const reta = tipo.value === "line";
    rPeso.style.visibility = reta ? "" : "hidden";
    pontos.find((p) => p.d === "marcadores")!.el.style.visibility = reta ? "" : "hidden";
    escala.el.style.visibility = tipo.value === "stacked" ? "hidden" : "";
  };
  tipo.addEventListener("change", () => {
    // sem as perdas de outra cor, o ganhos/perdas não se lê
    if (tipo.value === "stacked") pontos.find((p) => p.d === "negativos")!.m.campo.checked = true;
    ajustar();
  });
  ajustar();
  return criarCaixa(onde === null ? "Editar minigráfico" : "Criar minigráfico", [
    linha(comRotulo("Tipo", tipo)), linha(comRotulo("Dados", cDados)), ...(onde === null ? [] : [linha(comRotulo("Onde colocar", cOnde))]),
    linha("Cor", serie, rPeso), grade, eixo.el, escala.el,
  ], () => {
    const e = Number(peso.value);
    if (!(e >= 0.25 && e <= 6)) throw new Error("A espessura vai de 0,25 a 6 pontos.");
    const de = <T>(f: (p: (typeof pontos)[number]) => T): Record<Destaque, T> => Object.fromEntries(pontos.map((p) => [p.d, f(p)])) as Record<Destaque, T>;
    aceitar({
      dados: cDados.value.trim(), onde: cOnde.value.trim(),
      opcoes: {
        tipo: tipo.value as OpcoesMinigrafico["tipo"], cor: serie.value.toUpperCase(), espessura: e, eixo: eixo.campo.checked, mesmaEscala: escala.campo.checked,
        ligados: de((p) => p.m.campo.checked), cores: de((p) => p.c.value.toUpperCase()),
      },
    });
  }, cancelar);
}

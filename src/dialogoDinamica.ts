import { camposDaDefinicao, campoEhData, NOMES_AGRUPAR, NOMES_MOSTRAR, NOMES_RESUMO, rotulosDoCampo, type AgruparData, type DefinicaoDinamica, type MostrarComo, type Resumo } from "./dinamica";
import { chave, type Aba, type Intervalo, type Planilha } from "./model";
import type { Regiao } from "./numfmt";
import { v } from "./tema";
import { indiceParaColuna } from "./xlsx";

interface Base {
  coluna: number;
  agrupar?: AgruparData | undefined;
}
interface LinhaDeCampo extends Base {
  resumo: Resumo;
  mostrar?: MostrarComo | undefined;
  ocultos: Set<string>;
}
type Area = "linhas" | "colunas" | "valores" | "filtros";

/** Caixa da tabela dinâmica: campos nas linhas, nas colunas, valores e filtros. Chama `fechar` com a definição, ou null. */
export function criarDialogoDinamica(
  p: Planilha,
  aba: Aba,
  area: Intervalo,
  atual: DefinicaoDinamica | null,
  tabela: string | undefined,
  regiao: Regiao,
  fechar: (d: DefinicaoDinamica | null) => void,
): HTMLElement {
  const fundo = document.createElement("div");
  Object.assign(fundo.style, { position: "fixed", inset: "0", zIndex: "1000", display: "flex", alignItems: "center", justifyContent: "center", background: "rgba(0,0,0,.35)" });
  const caixa = document.createElement("form");
  caixa.setAttribute("role", "dialog");
  caixa.setAttribute("aria-label", "Tabela dinâmica");
  Object.assign(caixa.style, { display: "flex", flexDirection: "column", gap: "10px", width: "460px", maxWidth: "92%", maxHeight: "90%", overflow: "auto", boxSizing: "border-box", padding: "16px", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), border: `1px solid ${v("borda")}`, font: "13px system-ui, sans-serif" });
  const estilo = { padding: "4px 6px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", minWidth: "0" };

  const nomes: Array<[string, string]> = [];
  for (let c = area.c1; c <= area.c2; c++) nomes.push([String(c), aba.celulas.get(chave(area.l1, c))?.texto || `Coluna ${indiceParaColuna(c)}`]);
  const datas = new Map<number, boolean>();
  const ehData = (c: number): boolean => datas.get(c) ?? datas.set(c, campoEhData(p, aba, area, c)).get(c)!;
  const numerica = (c: number): boolean => {
    for (let l = area.l1 + 1; l <= Math.min(area.l2, area.l1 + 50); l++) {
      const x = aba.celulas.get(chave(l, c))?.valor ?? null;
      if (x !== null) return typeof x === "number" && !ehData(c);
    }
    return false;
  };

  const novo = (coluna: number, extra: Partial<LinhaDeCampo> = {}): LinhaDeCampo => ({ coluna, resumo: numerica(coluna) ? "soma" : "contagem", ocultos: new Set(), ...extra });
  // palpite: linhas = 1ª coluna; valores = última coluna com número
  let cNum = area.c2;
  while (cNum > area.c1 && !numerica(cNum)) cNum--;
  if (!numerica(cNum)) cNum = area.c2;
  const listas: Record<Area, LinhaDeCampo[]> = { linhas: [novo(area.c1)], colunas: [], valores: [novo(cNum)], filtros: [] };
  if (atual) {
    const d = camposDaDefinicao(atual);
    listas.linhas = d.linhas.map((x) => novo(x.coluna, { agrupar: x.agrupar }));
    listas.colunas = d.colunas.map((x) => novo(x.coluna, { agrupar: x.agrupar }));
    listas.valores = d.valores.map((x) => novo(x.coluna, { resumo: x.resumo, mostrar: x.mostrar }));
    listas.filtros = d.filtros.map((x) => novo(x.coluna, { agrupar: x.agrupar, ocultos: new Set(x.ocultos) }));
  }

  const seletor = (rotulo: string, opcoes: Array<[string, string]>, valor: string, mudar: (x: string) => void): HTMLSelectElement => {
    const s = document.createElement("select");
    s.setAttribute("aria-label", rotulo);
    Object.assign(s.style, estilo, { flex: "1 1 90px" });
    for (const [val, t] of opcoes) {
      const o = new Option(t, val);
      Object.assign(o.style, { background: v("faixaBg"), color: v("botaoTexto") });
      s.append(o);
    }
    s.value = valor;
    s.addEventListener("change", () => mudar(s.value));
    return s;
  };
  const botao = (t: string, titulo: string, f?: () => void): HTMLButtonElement => {
    const b = document.createElement("button");
    b.type = f ? "button" : "submit";
    b.textContent = t;
    if (titulo) {
      b.title = titulo;
      b.setAttribute("aria-label", titulo);
    }
    Object.assign(b.style, estilo, { cursor: "pointer", flex: "none" });
    if (f) b.addEventListener("click", f);
    return b;
  };

  const TITULOS: Record<Area, [string, string]> = { linhas: ["Linhas", "linha"], colunas: ["Colunas", "coluna"], valores: ["Valores", "valor"], filtros: ["Filtros", "filtro"] };
  const montarArea = (qual: Area, secao: HTMLElement): void => {
    const lista = listas[qual];
    const refazer = (): void => montarArea(qual, secao);
    const [titulo, um] = TITULOS[qual];
    const cab = document.createElement("div");
    Object.assign(cab.style, { display: "flex", justifyContent: "space-between", alignItems: "center" });
    cab.append(Object.assign(document.createElement("span"), { textContent: titulo }), botao("+", `Adicionar ${um}`, () => {
      // o próximo campo ainda sem uso nesta área; se todos estão, repete o primeiro (data por ano e por mês)
      const livre = nomes.find(([c]) => !lista.some((x) => x.coluna === Number(c)));
      lista.push(novo(Number((livre ?? nomes[0]!)[0])));
      refazer();
      (secao.querySelectorAll(":scope > [data-campo]")[lista.length - 1]?.querySelector("select") as HTMLElement | null)?.focus();
    }));
    const filas = lista.map((x, i) => {
      const bloco = document.createElement("div");
      bloco.dataset.campo = "";
      const fila = document.createElement("div");
      Object.assign(fila.style, { display: "flex", flexWrap: "wrap", gap: "6px" });
      const n = `${titulo} ${i + 1}`;
      fila.append(seletor(`${n}: campo`, nomes, String(x.coluna), (s) => {
        lista[i] = novo(Number(s));
        refazer();
      }));
      if (qual === "valores") {
        fila.append(
          seletor(`${n}: resumir por`, Object.entries(NOMES_RESUMO), x.resumo, (s) => void (x.resumo = s as Resumo)),
          seletor(`${n}: mostrar como`, [["", "Valor"], ...Object.entries(NOMES_MOSTRAR)], x.mostrar ?? "", (s) => void (x.mostrar = (s || undefined) as MostrarComo | undefined)),
        );
      } else if (ehData(x.coluna)) {
        fila.append(seletor(`${n}: agrupar data`, [["", "Cada data"], ...Object.entries(NOMES_AGRUPAR)], x.agrupar ?? "", (s) => {
          x.agrupar = (s || undefined) as AgruparData | undefined;
          x.ocultos.clear();
          if (qual === "filtros") refazer();
        }));
      }
      if (i > 0) fila.append(botao("↑", `Subir ${n}`, () => {
        lista.splice(i - 1, 2, lista[i]!, lista[i - 1]!);
        refazer();
      }));
      fila.append(botao("✕", `Tirar ${n}`, () => {
        lista.splice(i, 1);
        refazer();
      }));
      bloco.append(fila);
      if (qual === "filtros") bloco.append(marcadores(x, n));
      return bloco;
    });
    secao.replaceChildren(cab, ...filas);
  };

  const MAX_MARCADORES = 500;
  const marcadores = (x: LinhaDeCampo, n: string): HTMLElement => {
    const div = document.createElement("div");
    div.setAttribute("role", "group");
    div.setAttribute("aria-label", `${n}: valores`);
    Object.assign(div.style, { display: "flex", flexDirection: "column", gap: "3px", maxHeight: "130px", overflow: "auto", marginTop: "4px", padding: "6px", border: `1px solid ${v("borda")}`, borderRadius: "6px" });
    const rotulos = rotulosDoCampo(aba, area, x, regiao);
    const caixas: HTMLInputElement[] = [];
    const marca = (texto: string, ligada: boolean, mudar: (sim: boolean) => void): HTMLInputElement => {
      const l = document.createElement("label");
      const c = document.createElement("input");
      c.type = "checkbox";
      c.checked = ligada;
      c.addEventListener("change", () => mudar(c.checked));
      l.append(c, ` ${texto}`);
      div.append(l);
      return c;
    };
    const todos = marca("(Selecionar tudo)", !x.ocultos.size, (sim) => {
      for (const r of rotulos) if (sim) x.ocultos.delete(r.chave); else x.ocultos.add(r.chave);
      for (const c of caixas) c.checked = sim;
    });
    for (const r of rotulos.slice(0, MAX_MARCADORES)) caixas.push(marca(r.texto, !x.ocultos.has(r.chave), (sim) => {
      if (sim) x.ocultos.delete(r.chave); else x.ocultos.add(r.chave);
      todos.checked = !x.ocultos.size;
    }));
    if (rotulos.length > MAX_MARCADORES) div.append(`Mostrando ${MAX_MARCADORES} de ${rotulos.length} valores.`);
    return div;
  };

  const secoes = (Object.keys(TITULOS) as Area[]).map((qual) => {
    const s = document.createElement("section");
    s.setAttribute("aria-label", TITULOS[qual][0]);
    Object.assign(s.style, { display: "flex", flexDirection: "column", gap: "6px" });
    montarArea(qual, s);
    return s;
  });

  const sub = document.createElement("input");
  sub.type = "checkbox";
  sub.checked = atual ? !!atual.subtotais : true;
  const rSub = document.createElement("label");
  rSub.append(sub, " Subtotal de cada grupo (com mais de um campo nas linhas)");
  let ordem: DefinicaoDinamica["ordem"] | "" = atual?.ordem ?? "";
  const rOrdem = document.createElement("label");
  Object.assign(rOrdem.style, { display: "flex", gap: "8px", alignItems: "center" });
  rOrdem.append("Ordem das linhas", seletor("Ordem das linhas", [["", "Pelo nome"], ["maior", "Maior valor primeiro"], ["menor", "Menor valor primeiro"]], ordem, (s) => void (ordem = s as typeof ordem)));

  const aviso = document.createElement("div");
  aviso.setAttribute("role", "alert");
  aviso.style.color = "#c0392b";
  const botoes = document.createElement("div");
  Object.assign(botoes.style, { display: "flex", justifyContent: "flex-end", gap: "8px" });
  botoes.append(botao("Cancelar", "", () => fechar(null)), botao("OK", ""));
  caixa.append(Object.assign(document.createElement("strong"), { textContent: "Tabela dinâmica" }), ...secoes, rSub, rOrdem, aviso, botoes);
  fundo.append(caixa);
  caixa.addEventListener("submit", (e) => {
    e.preventDefault();
    if (!listas.valores.length) {
      aviso.textContent = "Escolha pelo menos um valor para resumir.";
      return;
    }
    const campo = (x: LinhaDeCampo): Base => ({ coluna: x.coluna, ...(x.agrupar ? { agrupar: x.agrupar } : {}) });
    fechar({
      origem: aba.nome,
      intervalo: { ...area },
      ...(tabela ? { tabela } : {}),
      linhas: listas.linhas.map(campo),
      colunas: listas.colunas.map(campo),
      valores: listas.valores.map((x) => ({ coluna: x.coluna, resumo: x.resumo, ...(x.mostrar ? { mostrar: x.mostrar } : {}) })),
      ...(listas.filtros.length ? { filtros: listas.filtros.map((x) => ({ ...campo(x), ocultos: [...x.ocultos] })) } : {}),
      ...(sub.checked ? { subtotais: true } : {}),
      ...(ordem ? { ordem } : {}),
    });
  });
  fundo.addEventListener("keydown", (e) => {
    e.stopPropagation();
    if (e.key === "Escape") fechar(null);
  });
  return fundo;
}

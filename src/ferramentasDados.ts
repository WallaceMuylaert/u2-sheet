import { comandoNovaAba } from "./abas";
import { botaoSimples, campoDe, comRotulo, ESTILO_CAMPO, linha, lista, listaDe, marca, nota, texto } from "./caixa";
import { interpretar } from "./edicao";
import * as est from "./estatistica";
import type { Anfitriao } from "./ferramentas";
import { graficoDaSelecao } from "./grafico";
import {
  abaCom, criarTabelaDeDados, enderecoDoIntervalo, excluirTabelaDeDados, mudancasDoCenario, resolverNaPlanilha, resumoDosCenarios, tabelaDeDadosEm, trocarCenarios, valorDoCenario,
  type ProblemaNaPlanilha, type RestricaoSolver,
} from "./hipoteses";
import { t as tr } from "./idioma";
import { chave, type Aba, type Cenario, type Intervalo, type Valor } from "./model";
import { formatarValor } from "./numfmt";
import { prever, proximasDatas } from "./previsao";
import type { Relacao } from "./solver";

/** Janelas da guia Dados: cenários, tabela de dados, previsão, Solver e análise de dados. */

export type FerramentaDeAnalise = "cenarios" | "tabelaDeDados" | "previsao" | "solver" | "analiseDeDados";

export type AlternarPainel = ((nome: string, botoes: HTMLElement[], ver: (corpo: HTMLElement) => void, aoFechar?: () => void) => void) & { refazer(): void };

export interface Pecas {
  alternarPainel: AlternarPainel;
  caixa(titulo: string, conteudo: HTMLElement[], ok: () => (() => void) | void, largura?: string, aoCancelar?: () => void): HTMLElement;
  erro(m: string): never;
  lerNumero(t: string, rotulo: string): number;
  lerArea(t: string, rotulo: string): { aba: Aba; intervalo: Intervalo };
  areaDeDados(): Intervalo | null;
}

/** Endereços separados por ";" (ou "," quando a vírgula não é decimal). */
const separar = (t: string): string[] => t.split(/[;,\n]/).map((x) => x.trim()).filter(Boolean);
/** O último problema do Solver em cada aba, para a janela reabrir preenchida. */
const PROBLEMAS = new WeakMap<Aba, ProblemaNaPlanilha>();

export function criarAnalise(h: Anfitriao, { caixa, erro, lerNumero, lerArea, areaDeDados }: Pecas): Record<FerramentaDeAnalise, () => void> {
  const naAba = (t: string, rotulo: string): Intervalo => {
    const r = lerArea(t, rotulo);
    return r.aba === h.aba ? r.intervalo : erro(`${tr(rotulo)}: ${tr("precisa estar nesta aba.")}`);
  };
  const numeroEscrito = (x: number): string => formatarValor(Number(x.toPrecision(12)), "General", h.regiao);
  const inteiro = (t: string, rotulo: string, min: number, max: number): number => {
    const n = lerNumero(t, rotulo);
    return Number.isInteger(n) && n >= min && n <= max ? n : erro(`${tr(rotulo)}: ${tr("escreva um número inteiro de")} ${min} ${tr("a")} ${max}.`);
  };
  const abrirAba = (nova: Aba): void => {
    const { planilha: p, aba } = h;
    if (!p || !aba) return;
    h.executar(comandoNovaAba(p, p.abas.indexOf(aba) + 1, nova));
    h.irPara(nova, 0, 0);
  };

  // -------------------------------------------------------------- cenários

  const editarCenario = (atual?: Cenario): void => {
    const { planilha: p, aba, selecao } = h;
    if (!p || !aba) return;
    const nome = campoDe("Nome do cenário", atual?.nome ?? "");
    const onde = campoDe("Células que mudam", atual ? atual.celulas.map((x) => x.ref).join("; ") : selecao ? enderecoDoIntervalo(selecao) : "", "B1:B3; D5");
    const com = campoDe("Comentário", atual?.comentario ?? "");
    caixa(atual ? "Editar cenário" : "Adicionar cenário", [nome.el, onde.el, com.el], () => {
      const n = nome.campo.value.trim();
      if (!n) return erro("Dê um nome ao cenário.");
      if ((aba.cenarios ?? []).some((c) => c !== atual && c.nome.toLowerCase() === n.toLowerCase())) return erro("Já existe um cenário com esse nome.");
      const refs = [...new Set(separar(onde.campo.value).flatMap((t) => {
        const i = naAba(t, "Células que mudam");
        const out: string[] = [];
        for (let l = i.l1; l <= i.l2 && out.length < 33; l++) for (let c = i.c1; c <= i.c2 && out.length < 33; c++) out.push(enderecoDoIntervalo({ l1: l, c1: c, l2: l, c2: c }));
        return out;
      }))];
      if (!refs.length || refs.length > 32) return erro("Escolha de 1 a 32 células que mudam.");
      const cel = (r: string) => {
        const i = naAba(r, "Células que mudam");
        return aba.celulas.get(chave(i.l1, i.c1));
      };
      if (refs.some((r) => cel(r)?.formula !== undefined)) return erro("As células que mudam não podem ter fórmula.");
      const campos = refs.map((r) => {
        const guardado = atual?.celulas.find((x) => x.ref === r);
        const v = guardado ? valorDoCenario(guardado.valor) : (cel(r)?.valor ?? null);
        const campo = texto(typeof v === "number" ? numeroEscrito(v) : String(v ?? ""));
        return { r, campo, el: comRotulo(r, campo) };
      });
      const lista = document.createElement("div");
      Object.assign(lista.style, { display: "flex", flexDirection: "column", gap: "8px", maxHeight: "50vh", overflow: "auto" });
      lista.append(...campos.map((c) => c.el));
      return () => void caixa("Valores do cenário", [nota("Escreva o valor de cada célula neste cenário."), lista], () => {
        const celulas = campos.map(({ r, campo }) => {
          const v = interpretar(campo.value, h.regiao);
          return { ref: r, valor: v.formula !== undefined ? erro("Use valores, não fórmulas.") : String(v.valor ?? "") };
        });
        const novo: Cenario = { nome: n, celulas, ...(com.campo.value.trim() ? { comentario: com.campo.value.trim() } : {}) };
        const cs = aba.cenarios ?? [];
        return () => {
          h.executar(trocarCenarios(aba, atual ? "Editar cenário" : "Adicionar cenário", atual ? cs.map((c) => (c === atual ? novo : c)) : [...cs, novo]));
          cenarios(n);
        };
      }, undefined, () => cenarios(atual?.nome));
    }, undefined, () => cenarios(atual?.nome));
  };

  const cenarios = (marcado?: string): void => {
    const { planilha: p, aba } = h;
    if (!p || !aba) return;
    const cs = aba.cenarios ?? [];
    const sel = lista(cs.map((c) => [c.nome, c.nome]), marcado ?? cs[0]?.nome ?? "");
    sel.size = 6;
    sel.setAttribute("aria-label", tr("Cenários"));
    const sobre = document.createElement("div");
    sobre.style.cssText = "opacity:.8;min-height:1.4em;overflow-wrap:anywhere";
    const atual = (): Cenario => cs.find((c) => c.nome === sel.value) ?? erro("Escolha um cenário.");
    const ver = (): void => {
      const c = cs.find((x) => x.nome === sel.value);
      sobre.textContent = !cs.length ? tr("Nenhum cenário ainda. Um cenário guarda valores para algumas células; mostrar troca todos de uma vez.") : c ? [c.celulas.map((x) => `${x.ref} = ${((v) => (typeof v === "number" ? numeroEscrito(v) : (v ?? "")))(valorDoCenario(x.valor))}`).join("; "), c.comentario].filter(Boolean).join(" · ") : "";
    };
    sel.addEventListener("change", ver);
    ver();
    const e = (f: () => void) => (): void => {
      if (cs.length) sel.value ||= cs[0]!.nome;
      h.fechar(el);
      f();
    };
    const comUm = (rotulo: string, f: (c: Cenario) => void): HTMLButtonElement => {
      const b = botaoSimples(rotulo, () => {
        const c = atual();
        h.fechar(el);
        f(c);
      });
      b.disabled = !cs.length;
      if (b.disabled) b.style.opacity = "0.5";
      return b;
    };
    const mostrar = (c: Cenario): void => h.aplicar("Mostrar cenário", mudancasDoCenario(p, aba, c, h.regiao));
    sel.addEventListener("dblclick", () => {
      if (!sel.value) return;
      const c = atual();
      h.fechar(el);
      mostrar(c);
    });
    const el = caixa("Cenários", [sel, sobre, linha(
      comUm("Mostrar", mostrar),
      botaoSimples("Adicionar…", e(() => editarCenario())),
      comUm("Editar…", (c) => editarCenario(c)),
      comUm("Excluir", (c) => {
        h.executar(trocarCenarios(aba, "Excluir cenário", cs.filter((x) => x !== c)));
        cenarios();
      }),
      comUm("Resumo…", () => resumo(aba)),
    )], () => undefined, "480px");
  };

  const resumo = (aba: Aba): void => {
    const { planilha: p, selecao } = h;
    if (!p) return;
    const temFormula = selecao && aba.celulas.get(chave(selecao.l1, selecao.c1))?.formula !== undefined;
    const res = campoDe("Células de resultado", temFormula ? enderecoDoIntervalo(selecao!) : "", "B5");
    caixa("Resumo do cenário", [nota("Cria uma aba com uma coluna para cada cenário: o que muda e no que dá. São valores: não se atualizam sozinhos."), res.el], () => {
      const i = res.campo.value.trim() ? naAba(res.campo.value, "Células de resultado") : null;
      if (i && (i.l2 - i.l1 + 1) * (i.c2 - i.c1 + 1) > 200) return erro("Escolha no máximo 200 células de resultado.");
      return () => {
        const nova = resumoDosCenarios(p, aba, i, h.regiao, { nome: tr("Resumo do cenário"), mudam: tr("Células que mudam"), dao: tr("Resultados"), atual: tr("Valores atuais") });
        abrirAba(nova);
      };
    });
  };

  // -------------------------------------------------------------- tabela de dados

  const tabelaDeDados = (): void => {
    const { planilha: p, aba, ativa } = h;
    if (!p || !aba || !ativa) return;
    const existente = tabelaDeDadosEm(p, aba, ativa.l, ativa.c);
    if (existente) {
      void h.escolher("Tabela de dados", `${tr("Esta célula é de uma tabela de dados:")} ${existente.ref}`, ["Excluir tabela de dados", "Cancelar"]).then((r) => {
        if (r === "Excluir tabela de dados") h.executar(excluirTabelaDeDados(p, aba, existente));
      });
      return;
    }
    const area = areaDeDados();
    const onde = campoDe("Tabela (valores e fórmula)", area ? enderecoDoIntervalo(area) : "", "D1:E6");
    const li = campoDe("Célula de entrada da linha", "", "B1");
    const co = campoDe("Célula de entrada da coluna", "", "B2");
    caixa("Tabela de dados", [nota("Mostra o resultado de uma fórmula para vários valores. Valores na coluna da esquerda com a fórmula em cima, valores na linha de cima com a fórmula à esquerda, ou os dois com a fórmula no canto."), onde.el, li.el, co.el], () => {
      const i = naAba(onde.campo.value, "Tabela (valores e fórmula)");
      const uma = (c: HTMLInputElement, r: string): string | undefined => {
        if (!c.value.trim()) return undefined;
        const x = naAba(c.value, r);
        return enderecoDoIntervalo({ l1: x.l1, c1: x.c1, l2: x.l1, c2: x.c1 });
      };
      const c = criarTabelaDeDados(p, aba, i, uma(li.campo, "Célula de entrada da linha"), uma(co.campo, "Célula de entrada da coluna"));
      if (typeof c === "string") return erro(c);
      return () => h.executar(c);
    });
  };

  // -------------------------------------------------------------- previsão

  const previsao = (): void => {
    const { planilha: p, aba } = h;
    const area = areaDeDados();
    if (!p || !aba) return;
    const onde = campoDe("Datas e valores", area ? enderecoDoIntervalo(area) : "", "A1:B24");
    const per = campoDe("Períodos para a frente", "");
    const conf = campoDe("Confiança (%)", "95");
    const saz = campoDe("Sazonalidade (períodos)", "", tr("automática"));
    caixa("Planilha de previsão", [nota("A primeira coluna tem as datas (ou números) em ordem e com o mesmo intervalo; a segunda, os valores. O resultado vai para uma aba nova, com gráfico. São valores: não se atualizam sozinhos."), onde.el, per.el, conf.el, saz.el], () => {
      const i = naAba(onde.campo.value, "Datas e valores");
      if (i.c2 !== i.c1 + 1) return erro("Escolha duas colunas: datas e valores.");
      const v = (l: number, c: number) => aba.celulas.get(chave(l, c));
      const l0 = typeof v(i.l1, i.c2)?.valor === "number" ? i.l1 : i.l1 + 1;
      const xs: number[] = [];
      const ys: number[] = [];
      for (let l = l0; l <= i.l2; l++) {
        const [x, y] = [v(l, i.c1)?.valor, v(l, i.c2)?.valor];
        if (typeof x !== "number" || typeof y !== "number") return erro(`${tr("Falta uma data ou um valor na linha")} ${l + 1}.`);
        xs.push(x);
        ys.push(y);
      }
      if (ys.length < 3) return erro("São precisos pelo menos 3 valores.");
      if (ys.length > 10_000) return erro("São valores demais (o máximo é 10.000).");
      const prox = proximasDatas(xs) ?? erro("As datas precisam estar em ordem e com o mesmo intervalo entre elas.");
      const n = per.campo.value.trim() ? inteiro(per.campo.value, "Períodos para a frente", 1, 2000) : Math.max(1, Math.round(ys.length / 4));
      const cf = lerNumero(conf.campo.value, "Confiança (%)");
      if (cf <= 0 || cf >= 100) return erro("A confiança fica entre 0 e 100.");
      const s = saz.campo.value.trim() ? inteiro(saz.campo.value, "Sazonalidade (períodos)", 1, Math.floor(ys.length / 2)) : undefined;
      const r = prever(ys, n, cf / 100, s);
      const titulo = (c: number, padrao: string): string => (l0 > i.l1 && v(i.l1, c)?.texto) || tr(padrao);
      const linhas: Valor[][] = [[titulo(i.c1, "Data"), titulo(i.c2, "Valores"), tr("Previsão"), tr("Limite inferior"), tr("Limite superior")]];
      ys.forEach((y, k) => linhas.push(k === ys.length - 1 ? [xs[k]!, y, y, y, y] : [xs[k]!, y]));
      r.previsto.forEach((y, k) => linhas.push([prox(k + 1), null, y, y - r.margem[k]!, y + r.margem[k]!]));
      return () => {
        const nova = abaCom(p, tr("Previsão"), linhas, [0], h.regiao, aba);
        const estilos = [v(l0, i.c1)?.estilo ?? 0, ...[1, 2, 3, 4].map(() => v(l0, i.c2)?.estilo ?? 0)];
        for (const [k, cel] of nova.celulas) {
          const [l, c] = k.split(",").map(Number) as [number, number];
          if (l) nova.celulas.set(k, { ...cel, estilo: estilos[c]!, texto: formatarValor(cel.valor, p.estilos[estilos[c]!]?.formato ?? "General", h.regiao) });
        }
        const g = graficoDaSelecao(nova, { l1: 0, c1: 1, l2: linhas.length - 1, c2: 4 }, "linha");
        if (g) {
          const nome = `'${nova.nome.replace(/'/g, "''")}'`;
          const letras = ["B", "C", "D", "E"];
          g.series = letras.map((c) => ({ nomeRef: `${nome}!$${c}$1`, categorias: `${nome}!$A$2:$A$${linhas.length}`, valores: `${nome}!$${c}$2:$${c}$${linhas.length}` }));
          Object.assign(g, { l: 1, c: 6, legenda: "b", largura: 600, altura: 320 });
          nova.graficos = [g];
        }
        abrirAba(nova);
      };
    });
  };

  // -------------------------------------------------------------- Solver

  const solver = (): void => {
    const { planilha: p, aba, ativa } = h;
    if (!p || !aba || !ativa) return;
    const antes = PROBLEMAS.get(aba);
    const eFormula = aba.celulas.get(chave(ativa.l, ativa.c))?.formula !== undefined;
    const obj = campoDe("Célula do objetivo", antes?.objetivo ?? (eFormula ? enderecoDoIntervalo({ l1: ativa.l, c1: ativa.c, l2: ativa.l, c2: ativa.c }) : ""), "B5");
    const alvo = typeof antes?.sentido === "object" ? antes.sentido : null;
    const sentido = listaDe("Para", [["max", "O maior valor"], ["min", "O menor valor"], ["valor", "Um valor certo"]], alvo ? "valor" : ((antes?.sentido as string) ?? "max"));
    const valor = campoDe("Valor desejado", alvo ? numeroEscrito(alvo.valor) : "0");
    const ver = (): void => void (valor.el.style.display = sentido.campo.value === "valor" ? "flex" : "none");
    sentido.campo.addEventListener("change", ver);
    ver();
    const varia = campoDe("Mudando as células", antes?.variaveis.join("; ") ?? "", "B1:B3");
    const naoNeg = marca("Células que mudam não podem ser negativas", antes?.naoNegativas ?? true);
    const quadro = document.createElement("div");
    quadro.setAttribute("role", "group");
    quadro.setAttribute("aria-label", tr("Restrições"));
    Object.assign(quadro.style, { display: "flex", flexDirection: "column", gap: "6px", maxHeight: "30vh", overflow: "auto" });
    const linhas: Array<{ e: HTMLInputElement; r: HTMLSelectElement; d: HTMLInputElement }> = [];
    const por = (x?: RestricaoSolver): void => {
      const e = texto(x?.esquerda ?? "");
      const r = lista([["<=", "≤"], [">=", "≥"], ["=", "="], ["int", tr("inteiro")], ["bin", tr("binário (0 ou 1)")]], x?.relacao ?? "<=");
      const d = texto(x?.direita ?? "");
      e.placeholder = "B1:B3";
      d.placeholder = "100";
      e.setAttribute("aria-label", tr("Célula da restrição"));
      r.setAttribute("aria-label", tr("Comparação"));
      d.setAttribute("aria-label", tr("Limite da restrição"));
      for (const c of [e, d]) c.style.flex = "1 1 80px";
      const mostra = (): void => void (d.style.visibility = r.value === "int" || r.value === "bin" ? "hidden" : "visible");
      r.addEventListener("change", mostra);
      mostra();
      const um = { e, r, d };
      const fora = botaoSimples("Tirar", () => {
        linhas.splice(linhas.indexOf(um), 1);
        l.remove();
      });
      const l = linha(e, r, d, fora);
      l.style.flexWrap = "nowrap";
      linhas.push(um);
      quadro.append(l);
    };
    antes?.restricoes.forEach(por);
    const mais = botaoSimples("Adicionar restrição", () => {
      por();
      linhas[linhas.length - 1]!.e.focus();
    });
    const tit = document.createElement("strong");
    tit.textContent = tr("Restrições");
    caixa("Solver", [nota("Acha os valores que dão o melhor resultado, respeitando as restrições."), obj.el, sentido.el, valor.el, varia.el, tit, quadro, linha(mais), naoNeg.el], () => {
      const problema: ProblemaNaPlanilha = {
        objetivo: obj.campo.value.trim(),
        sentido: sentido.campo.value === "valor" ? { valor: lerNumero(valor.campo.value, "Valor desejado") } : (sentido.campo.value as "max"),
        variaveis: separar(varia.campo.value),
        restricoes: linhas.filter((l) => l.e.value.trim()).map((l) => ({ esquerda: l.e.value.trim(), relacao: l.r.value as Relacao, direita: l.d.value.trim() })),
        naoNegativas: naoNeg.campo.checked,
        tempo: 10_000,
      };
      const s = resolverNaPlanilha(p, aba, problema, h.regiao);
      if (typeof s === "string") return erro(s);
      PROBLEMAS.set(aba, problema);
      if (s.estado === "impossivel") return erro("Não há valores que respeitem todas as restrições.");
      if (s.estado === "semLimite") return erro("O resultado cresce sem limite. Falta alguma restrição.");
      if (s.estado === "semSolucao") return erro("Não achei uma solução. Tente começar com outros valores nas células que mudam.");
      const nomes = s.chaves.map((k) => {
        const [l, c] = k.split(",").map(Number) as [number, number];
        return enderecoDoIntervalo({ l1: l, c1: c, l2: l, c2: c });
      });
      const texto = [
        tr(s.estado === "otima" ? "Achei a melhor solução." : "Achei uma boa solução, mas não dá para garantir que é a melhor que existe."),
        `${problema.objetivo.toUpperCase()} = ${numeroEscrito(s.valor)}`,
        ...s.x.slice(0, 12).map((v, i) => `${nomes[i]} = ${numeroEscrito(v)}`), ...(s.x.length > 12 ? ["…"] : []),
      ].join("\n");
      return () => void h.escolher("Solver", texto, ["Aplicar", "Cancelar"]).then((r) => {
        if (r !== "Aplicar") return;
        h.aplicar("Solver", s.chaves.map((k, i) => {
          const cel = aba.celulas.get(k);
          const estilo = cel?.estilo ?? 0;
          return { aba, chave: k, antes: cel, depois: { valor: s.x[i]!, texto: formatarValor(s.x[i]!, p.estilos[estilo]?.formato ?? "General", h.regiao), estilo } };
        }));
      });
    }, "480px");
  };

  // -------------------------------------------------------------- análise de dados

  type Conta = "descritiva" | "correlacao" | "covariancia" | "regressao" | "anova" | "tPar" | "tIguais" | "tDiferentes" | "f" | "movel" | "suavizar" | "ordem" | "amostra" | "aleatorios";
  const CONTAS: Array<[Conta, string]> = [
    ["descritiva", "Estatística descritiva"], ["correlacao", "Correlação"], ["covariancia", "Covariância"], ["regressao", "Regressão"], ["anova", "Anova: fator único"],
    ["tPar", "Teste t: duas amostras em par"], ["tIguais", "Teste t: variâncias iguais"], ["tDiferentes", "Teste t: variâncias diferentes"], ["f", "Teste F: duas amostras para variâncias"],
    ["movel", "Média móvel"], ["suavizar", "Suavização exponencial"], ["ordem", "Ordem e percentil"], ["amostra", "Amostragem"], ["aleatorios", "Números aleatórios"],
  ];
  const COM_CONFIANCA: Conta[] = ["descritiva", "regressao", "anova", "tPar", "tIguais", "tDiferentes", "f"];

  const analiseDeDados = (): void => {
    const { planilha: p, aba } = h;
    if (!p || !aba) return;
    const area = areaDeDados();
    const qual = listaDe("Ferramenta", CONTAS, "descritiva");
    const onde = campoDe("Intervalo de entrada", area ? enderecoDoIntervalo(area) : "", "A1:C20");
    const explica = nota("");
    const primeira = area && Array.from({ length: area.c2 - area.c1 + 1 }, (_, k) => aba.celulas.get(chave(area.l1, area.c1 + k))?.valor).some((v) => typeof v === "string" && v !== "");
    const rot = marca("A primeira linha tem os títulos", !!primeira);
    const conf = campoDe("Confiança (%)", "95");
    const n = campoDe("Intervalo (quantos valores)", "3");
    const fator = campoDe("Fator de amortecimento (0 a 1)", numeroEscrito(0.3));
    const modo = listaDe("Tipo", [["aleatoria", "Aleatória"], ["periodica", "De tantos em tantos"]], "aleatoria");
    const qtd = campoDe("Quantidade ou período", "10");
    const cols = campoDe("Colunas", "1");
    const lins = campoDe("Linhas", "10");
    const dist = listaDe("Distribuição", [["uniforme", "Uniforme"], ["normal", "Normal"]], "uniforme");
    const a = campoDe("De (ou média)", "0");
    const b = campoDe("Até (ou desvio padrão)", "1");
    const ver = (): void => {
      const c = qual.campo.value as Conta;
      const mostrar = (el: HTMLElement, sim: boolean): void => void (el.style.display = sim ? "flex" : "none");
      mostrar(onde.el, c !== "aleatorios");
      mostrar(rot.el, c !== "aleatorios");
      mostrar(conf.el, COM_CONFIANCA.includes(c));
      mostrar(n.el, c === "movel");
      mostrar(fator.el, c === "suavizar");
      for (const x of [modo, qtd]) mostrar(x.el, c === "amostra");
      for (const x of [cols, lins, dist, a, b]) mostrar(x.el, c === "aleatorios");
      explica.textContent = tr(c === "regressao" ? "Cada coluna é uma variável. A primeira é a que se quer explicar (Y); as outras são as que explicam (X)."
        : /^t|^f$/.test(c) ? "São duas colunas, uma para cada amostra."
          : c === "movel" || c === "suavizar" || c === "amostra" ? "Uma coluna de números." : c === "aleatorios" ? "Os números são sorteados uma vez e não mudam mais." : "Cada coluna é um grupo de números.");
    };
    qual.campo.addEventListener("change", ver);
    ver();
    caixa("Análise de dados", [qual.el, explica, onde.el, rot.el, conf.el, n.el, fator.el, modo.el, qtd.el, cols.el, lins.el, dist.el, a.el, b.el, nota("O resultado vai para uma aba nova. São valores: não se atualizam sozinhos.")], () => {
      const c = qual.campo.value as Conta;
      const nome = CONTAS.find((x) => x[0] === c)![1];
      const sair = (r: est.Relatorio) => (): void => abrirAba(abaCom(p, tr(nome).replace(/[[\]:*?/\\]/g, "").slice(0, 27).trim(), r.linhas, r.titulos, h.regiao, aba));
      if (c === "aleatorios") {
        const [x, y] = [lerNumero(a.campo.value, "De (ou média)"), lerNumero(b.campo.value, "Até (ou desvio padrão)")];
        const [nc, nl] = [inteiro(cols.campo.value, "Colunas", 1, 100), inteiro(lins.campo.value, "Linhas", 1, 100_000)];
        if (nc * nl > 200_000) return erro("São números demais (o máximo é 200.000).");
        if (dist.campo.value === "uniforme" ? y <= x : y <= 0) return erro(dist.campo.value === "uniforme" ? "O fim precisa ser maior que o começo." : "O desvio padrão precisa ser maior que zero.");
        return sair(est.aleatorios(nc, nl, dist.campo.value as "uniforme", x, y));
      }
      const { aba: origem, intervalo: i } = lerArea(onde.campo.value, "Intervalo de entrada");
      const juntas = ["correlacao", "covariancia", "regressao", "tPar"].includes(c);
      const l0 = i.l1 + (rot.campo.checked ? 1 : 0);
      const fim = Math.min(i.l2, origem.linhas - 1);
      const ss: est.Serie[] = [];
      for (let cc = i.c1; cc <= Math.min(i.c2, origem.colunas - 1); cc++) {
        const v: number[] = [];
        for (let l = l0; l <= fim; l++) {
          const x = origem.celulas.get(chave(l, cc))?.valor ?? null;
          if (typeof x === "number") v.push(x);
          else if (juntas || (x !== null && x !== "")) return erro(`${enderecoDoIntervalo({ l1: l, c1: cc, l2: l, c2: cc })}: ${tr("precisa ser um número.")}`);
        }
        const letra = enderecoDoIntervalo({ l1: 0, c1: cc, l2: 0, c2: cc }).slice(0, -1);
        if (v.length) ss.push({ nome: (rot.campo.checked && origem.celulas.get(chave(i.l1, cc))?.texto) || `${tr("Coluna")} ${letra}`, v });
      }
      if (!ss.length) return erro("Não há números no intervalo.");
      const cf = COM_CONFIANCA.includes(c) ? lerNumero(conf.campo.value, "Confiança (%)") / 100 : 0.95;
      if (cf <= 0 || cf >= 1) return erro("A confiança fica entre 0 e 100.");
      const alfa = Number((1 - cf).toFixed(10));
      const duas = (): [est.Serie, est.Serie] => {
        if (ss.length !== 2) return erro("Este teste usa duas colunas.");
        if (ss.some((s) => s.v.length < 2)) return erro("Cada coluna precisa de pelo menos 2 números.");
        return [ss[0]!, ss[1]!];
      };
      const uma = (): est.Serie => (ss.length === 1 ? ss[0]! : erro("Escolha uma coluna só."));
      switch (c) {
        case "descritiva": return sair(est.descritiva(ss, cf));
        case "correlacao":
        case "covariancia":
          return ss.length < 2 ? erro("Escolha pelo menos duas colunas.") : sair(est.matrizDe(ss, c));
        case "regressao": {
          if (ss.length < 2) return erro("Escolha pelo menos duas colunas.");
          const r = est.regressao(ss[0]!, ss.slice(1), cf);
          return r ? sair(r) : erro("Não dá para calcular: há poucas linhas, ou uma coluna depende das outras.");
        }
        case "anova": return ss.length < 2 || ss.reduce((t, s) => t + s.v.length, 0) <= ss.length ? erro("São precisas duas colunas ou mais, com mais de um número.") : sair(est.anova(ss, alfa));
        case "tPar": return sair(est.testeT(...duas(), "par", alfa));
        case "tIguais": return sair(est.testeT(...duas(), "iguais", alfa));
        case "tDiferentes": return sair(est.testeT(...duas(), "diferentes", alfa));
        case "f": return sair(est.testeF(...duas(), alfa));
        case "movel": return sair(est.mediaMovel(uma(), inteiro(n.campo.value, "Intervalo (quantos valores)", 1, uma().v.length)));
        case "suavizar": {
          const f = lerNumero(fator.campo.value, "Fator de amortecimento (0 a 1)");
          return f < 0 || f > 1 ? erro("O fator fica entre 0 e 1.") : sair(est.suavizar(uma(), f));
        }
        case "ordem": return sair(est.ordemEPercentil(ss));
        case "amostra": return sair(est.amostra(uma(), modo.campo.value as "aleatoria", inteiro(qtd.campo.value, "Quantidade ou período", 1, modo.campo.value === "periodica" ? uma().v.length : 100_000)));
      }
    }, "440px");
  };

  return { cenarios: () => cenarios(), tabelaDeDados, previsao, solver, analiseDeDados };
}

import { botaoSimples, campoDe, ESTILO_CAMPO, linha, listaDe, marca, nota } from "./caixa";
import { comandoCelulas, mudancaTexto, type Mudanca } from "./edicao";
import type { Anfitriao, ItemDeObjeto } from "./ferramentas";
import type { Pecas } from "./ferramentasDados";
import { idiomaAtual, idiomaCompleto, IDIOMAS_COMPLETOS, t as tr, type IdiomaCompleto } from "./idioma";
import { chave, type Aba, type Comentario } from "./model";
import { ALINHAMENTOS, type Alinhamento } from "./objetos";
import { intervalosEditaveis, protecaoDa, xmlIntervaloEditavel } from "./protecao";
import { celulasDeTexto, comentariosDaPasta, corrigirTexto, estatisticasDaAba, palavrasDe, sinonimosDe, verificarAcessibilidade, verificarTexto, type Achado, type ProblemaDeAcesso } from "./revisao";
import { v } from "./tema";
import { indiceParaColuna } from "./xlsx";

/** Janelas e painéis de Revisão, e o painel de seleção de Layout. */

export type FerramentaDeRevisao = "painelDeSelecao" | "comentarios" | "intervalosEditaveis" | "estatisticas" | "acessibilidade" | "ortografia" | "sinonimos";

const tabela = (cabecas: string[], filas: Array<Array<string | HTMLElement>>): HTMLTableElement => {
  const t = document.createElement("table");
  Object.assign(t.style, { width: "100%", borderCollapse: "collapse" });
  const fila = (tag: "th" | "td", itens: Array<string | HTMLElement>): void => {
    const f = t.insertRow();
    itens.forEach((x, i) => {
      const c = document.createElement(tag);
      c.append(x);
      Object.assign(c.style, { textAlign: i && typeof x === "string" && /^[\d.,]+$/.test(x) ? "right" : "left", padding: "4px 6px", borderBottom: `1px solid ${v("borda")}` });
      f.append(c);
    });
  };
  if (cabecas.length) fila("th", cabecas.map((x) => tr(x)));
  for (const f of filas) fila("td", f);
  return t;
};
const comoLink = (texto: string, f: () => void): HTMLButtonElement => {
  const b = document.createElement("button");
  b.type = "button";
  b.textContent = texto;
  Object.assign(b.style, { border: "none", background: "transparent", color: v("selecao"), cursor: "pointer", font: "inherit", padding: "0", textDecoration: "underline", textAlign: "left" });
  b.addEventListener("click", f);
  return b;
};
const endereco = (aba: Aba, l: number, c: number): string => `${aba.nome}!${indiceParaColuna(c)}${l + 1}`;

export function criarRevisao(h: Anfitriao, { caixa, erro, lerArea, alternarPainel }: Pecas): Record<FerramentaDeRevisao, () => void> {
  // ---------------------------------------------------------------- objetos

  const textoAlternativo = (o: ItemDeObjeto, depois: () => void): void => {
    const nome = campoDe("Nome do objeto", o.nome);
    const area = document.createElement("textarea");
    area.value = o.alt;
    area.rows = 4;
    area.setAttribute("aria-label", tr("Texto alternativo"));
    Object.assign(area.style, ESTILO_CAMPO, { resize: "vertical", width: "100%" });
    caixa("Texto alternativo", [nota("Descreva o que a imagem ou o gráfico mostra. É o que o leitor de tela lê para quem não enxerga."), area, nome.el], () => {
      const m: { nome?: string; alt?: string } = {};
      if (area.value.trim() !== o.alt) m.alt = area.value.trim();
      if (nome.campo.value.trim() && nome.campo.value.trim() !== o.nome) m.nome = nome.campo.value.trim();
      return () => {
        if (Object.keys(m).length) h.objetos.identificar([o.ref], m);
        depois();
      };
    });
  };

  const painelDeSelecao = (): void => {
    const marcados = (): object[] => h.objetos.lista().filter((o) => o.marcado).map((o) => o.ref);
    const alinha = listaDe("Alinhar", [["", "Escolha…"], ...ALINHAMENTOS], "");
    alinha.campo.setAttribute("aria-label", tr("Alinhar"));
    alinha.campo.addEventListener("change", () => {
      const como = alinha.campo.value;
      alinha.campo.value = "";
      if (!como) return;
      const motivo = h.objetos.alinhar(como as Alinhamento);
      if (motivo) h.avisar("Alinhar", motivo);
    });
    alternarPainel("Painel de seleção", [alinha.el, botaoSimples("Mostrar tudo", () => h.objetos.identificar(h.objetos.lista().filter((o) => o.oculto).map((o) => o.ref), { oculto: false }))], (corpo) => {
      const itens = h.objetos.lista();
      if (!itens.length) return corpo.replaceChildren(nota("Esta aba não tem gráficos, imagens nem formas."));
      corpo.replaceChildren(...itens.map((o) => {
        const m = document.createElement("input");
        m.type = "checkbox";
        m.checked = o.marcado;
        m.setAttribute("aria-label", `${tr("Marcar")} ${o.nome}`);
        m.addEventListener("change", () => {
          const refs = marcados().filter((x) => x !== o.ref);
          h.objetos.marcar(m.checked ? [...refs, o.ref] : refs);
        });
        const nome = document.createElement("button");
        nome.type = "button";
        nome.textContent = o.nome;
        nome.title = tr("Selecionar só este");
        Object.assign(nome.style, { flex: "1", border: "none", background: "transparent", color: "inherit", font: "inherit", cursor: "pointer", textAlign: "left", opacity: o.oculto ? "0.55" : "1", fontWeight: o.marcado ? "600" : "400", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" });
        nome.addEventListener("click", () => h.objetos.marcar([o.ref]));
        const alt = botaoSimples("Texto alternativo…", () => textoAlternativo(o, () => {}));
        const olho = botaoSimples(o.oculto ? "Mostrar" : "Ocultar", () => h.objetos.identificar([o.ref], { oculto: !o.oculto }));
        olho.setAttribute("aria-label", `${tr(o.oculto ? "Mostrar" : "Ocultar")} ${o.nome}`);
        const f = document.createElement("div");
        Object.assign(f.style, { display: "flex", gap: "6px", alignItems: "center", padding: "3px 0", borderBottom: `1px solid ${v("borda")}` });
        f.append(m, nome, alt, olho);
        return f;
      }));
    });
  };

  // ---------------------------------------------------------------- comentários

  const comentarios = (): void => {
    const andar = (passo: 1 | -1): void => {
      const p = h.planilha;
      if (!p || !h.aba) return;
      const todos = comentariosDaPasta(p);
      if (!todos.length) return;
      const ia = p.abas.indexOf(h.aba);
      const { l, c } = h.ativa ?? { l: passo > 0 ? -1 : Infinity, c: 0 };
      const depois = (x: (typeof todos)[number]): number => p.abas.indexOf(x.aba) - ia || x.l - l || x.c - c;
      const alvo = passo > 0 ? (todos.find((x) => depois(x) > 0) ?? todos[0]!) : (todos.filter((x) => depois(x) < 0).at(-1) ?? todos.at(-1)!);
      h.irPara(alvo.aba, alvo.l, alvo.c);
      alternarPainel.refazer();
    };
    alternarPainel("Comentários", [botaoSimples("Anterior", () => andar(-1)), botaoSimples("Próximo", () => andar(1))], (corpo) => {
      const p = h.planilha;
      const todos = p ? comentariosDaPasta(p) : [];
      if (!todos.length) return corpo.replaceChildren(nota("Esta pasta não tem notas nem comentários."));
      corpo.replaceChildren(...todos.map(({ aba, l, c, k }) => {
        const x = aba.comentarios!.get(k)!;
        const el = document.createElement("div");
        const aqui = aba === h.aba && h.ativa?.l === l && h.ativa.c === c;
        Object.assign(el.style, { padding: "6px 8px", borderBottom: `1px solid ${v("borda")}`, borderLeft: `3px solid ${aqui ? v("selecao") : "transparent"}`, opacity: x.resolvido ? "0.65" : "1" });
        if (aqui) el.setAttribute("aria-current", "true");
        const ir = (): void => {
          h.irPara(aba, l, c);
          alternarPainel.refazer();
        };
        const cabeca = linha(comoLink(endereco(aba, l, c), ir), `${tr(x.conversa ? "Comentário" : "Nota")}${x.resolvido ? ` · ${tr("resolvido")}` : ""}`);
        const fala = (autor: string, texto: string): HTMLElement => {
          const d = document.createElement("div");
          const a = document.createElement("b");
          a.textContent = autor ? `${autor}: ` : "";
          d.append(a, texto);
          Object.assign(d.style, { whiteSpace: "pre-wrap", overflowWrap: "anywhere" });
          return d;
        };
        const trocar = (novo: Comentario | null, rotulo: string): void => h.trocarComentario(aba, k, novo, rotulo);
        const botoes = [botaoSimples("Excluir", () => trocar(null, x.conversa ? "Excluir comentário" : "Excluir nota"))];
        if (x.conversa) {
          botoes.unshift(botaoSimples("Responder", () => {
            ir();
            void h.comentar();
          }), botaoSimples(x.resolvido ? "Reabrir" : "Resolver", () => trocar({ ...x, resolvido: !x.resolvido }, x.resolvido ? "Reabrir comentário" : "Resolver comentário")));
        }
        el.append(cabeca, fala(x.autor, x.texto), ...(x.respostas ?? []).map((r) => fala(`↳ ${r.autor}`, r.texto)), linha(...botoes));
        return el;
      }));
    });
  };

  // ---------------------------------------------------------------- intervalos editáveis

  const intervalos = (): void => {
    const aba = h.aba;
    if (!aba) return;
    if (protecaoDa(aba)) return h.avisar("Intervalos editáveis", "Desproteja a planilha para mudar os intervalos.");
    let lista = [...(aba.preservado?.intervalosEditaveis ?? [])];
    const inicial = lista.join("");
    const corpo = document.createElement("div");
    const ver = (): void => {
      const itens = intervalosEditaveis({ ...aba, preservado: { intervalosEditaveis: lista } });
      corpo.replaceChildren(itens.length
        ? tabela(["Nome", "Células", "Senha", ""], itens.map((x, i) => [x.nome, x.sqref, tr(x.temSenha ? "sim" : "não"), botaoSimples("Tirar", () => {
          lista = lista.filter((_, j) => j !== i);
          ver();
        })]))
        : nota("Nenhum intervalo ainda."));
    };
    ver();
    const r = h.selecao;
    const nome = campoDe("Nome", `${tr("Intervalo")}${lista.length + 1}`);
    const onde = campoDe("Células", r ? `${indiceParaColuna(r.c1)}${r.l1 + 1}:${indiceParaColuna(r.c2)}${r.l2 + 1}` : "");
    const senha = campoDe("Senha", "", tr("opcional"));
    senha.campo.type = "password";
    senha.campo.autocomplete = "new-password";
    const aviso = document.createElement("div");
    aviso.setAttribute("role", "status");
    const adicionar = botaoSimples("Adicionar", () => {
      aviso.textContent = "";
      void (async () => {
        try {
          const n = nome.campo.value.trim();
          if (!/^[\p{L}_][\p{L}\p{N}_.]*$/u.test(n)) erro("Nome: use letras e números, sem espaços, começando por letra.");
          if (intervalosEditaveis({ ...aba, preservado: { intervalosEditaveis: lista } }).some((x) => x.nome.toLowerCase() === n.toLowerCase())) erro("Já existe um intervalo com este nome.");
          const a = lerArea(onde.campo.value, "Células");
          if (a.aba !== aba) erro("Escolha células desta aba.");
          const i = a.intervalo;
          const ref = `${indiceParaColuna(i.c1)}${i.l1 + 1}${i.l1 === i.l2 && i.c1 === i.c2 ? "" : `:${indiceParaColuna(i.c2)}${i.l2 + 1}`}`;
          lista = [...lista, await xmlIntervaloEditavel(n, ref, senha.campo.value)];
          senha.campo.value = "";
          nome.campo.value = `${tr("Intervalo")}${lista.length + 1}`;
          ver();
        } catch (e) {
          aviso.textContent = e instanceof Error ? e.message : String(e);
        }
      })();
    });
    caixa("Intervalos editáveis", [nota("Estas células continuam editáveis depois de Proteger planilha. Com senha, ela é pedida na primeira mudança."), corpo, linha(nome.el, onde.el), linha(senha.el, adicionar), aviso], () => () => {
      if (lista.join("") === inicial) return;
      const antes = aba.preservado;
      const depois = { ...(antes ?? {}), intervalosEditaveis: lista.length ? lista : undefined };
      h.executar({ rotulo: "Intervalos editáveis", afetadas: [], fazer: () => void (aba.preservado = depois), desfazer: () => void (aba.preservado = antes) });
    }, "520px");
  };

  // ---------------------------------------------------------------- estatísticas e acessibilidade

  const estatisticas = (): void => {
    const { planilha: p, aba } = h;
    if (!p || !aba) return;
    const todas = p.abas.map((a) => estatisticasDaAba(a, p.tema));
    const desta = todas[p.abas.indexOf(aba)]!;
    const campos: Array<[keyof typeof desta, string]> = [["celulas", "Células com dados"], ["formulas", "Fórmulas"], ["tabelas", "Tabelas"], ["dinamicas", "Tabelas dinâmicas"], ["graficos", "Gráficos"], ["imagens", "Imagens"], ["formas", "Formas"], ["comentarios", "Notas e comentários"]];
    const n = (x: number): string => x.toLocaleString(idiomaAtual());
    caixa("Estatísticas da pasta de trabalho", [tabela(["", "Esta aba", "Pasta inteira"], [
      [tr("Abas"), "", n(p.abas.length)],
      [tr("Última célula usada"), desta.fim, ""],
      ...campos.map(([k, rotulo]) => [tr(rotulo), n(desta[k] as number), n(todas.reduce((s, x) => s + (x[k] as number), 0))]),
    ])], () => {});
  };

  const PORQUE: Record<string, string> = {
    "Falta o texto alternativo": "Quem usa leitor de tela não sabe o que a imagem, o gráfico ou a forma mostra.",
    "Tabela sem linha de cabeçalho": "O cabeçalho diz o que é cada coluna.",
    "Aba com nome padrão": "Um nome que diga o que tem na aba ajuda a se achar.",
    "Células mescladas": "Atrapalham a leitura em ordem e a seleção por coluna.",
    "Texto difícil de ler (pouco contraste)": "Use uma cor de texto mais escura ou um fundo mais claro.",
  };
  const acessibilidade = (): void => {
    alternarPainel("Acessibilidade", [], (corpo) => {
      const p = h.planilha;
      const todos = p ? verificarAcessibilidade(p) : [];
      if (!todos.length) return corpo.replaceChildren(nota("Nenhum problema encontrado."));
      const grupos = new Map<string, ProblemaDeAcesso[]>();
      for (const x of todos) grupos.set(x.tipo, [...(grupos.get(x.tipo) ?? []), x]);
      corpo.replaceChildren(...[...grupos].map(([tipo, itens]) => {
        const el = document.createElement("div");
        el.style.padding = "4px 0 8px";
        const t = document.createElement("strong");
        t.textContent = `${tr(itens[0]!.nivel === "erro" ? "Erro" : "Aviso")}: ${tr(tipo)} (${itens.length})`;
        el.append(t, nota(PORQUE[tipo] ?? ""), linha(...itens.slice(0, 100).map((x) => comoLink(`${x.aba.nome}: ${x.onde}`, () => {
          h.irPara(x.aba, x.l, x.c);
          if (!x.objeto) return;
          const o = h.objetos.lista().find((y) => y.tipo === x.objeto!.tipo && y.indice === x.objeto!.indice);
          if (!o) return;
          h.objetos.marcar([o.ref]);
          textoAlternativo(o, () => alternarPainel.refazer());
        }))));
        return el;
      }));
    });
  };

  // ---------------------------------------------------------------- ortografia e sinônimos

  const ignoradas = new Set<string>();
  const ortografia = (): void => {
    const { planilha: p, aba } = h;
    if (!p || !aba) return;
    let idioma: IdiomaCompleto = idiomaCompleto();
    let externo: Map<string, string[]> | undefined;
    const corpo = document.createElement("div");
    const lingua = listaDe("Idioma do texto", IDIOMAS_COMPLETOS.map(([i, n]) => [i, n]), idioma);
    const tudo = marca("Mostrar todos os textos, para o corretor do navegador sublinhar", false);
    /** Textos já mudados na janela; só vão para a planilha no OK. */
    const novos = new Map<string, string>();
    const textos = celulasDeTexto(aba);
    const doTexto = (x: { l: number; c: number; texto: string }): string => novos.get(chave(x.l, x.c)) ?? x.texto;
    const MAX = 200;
    const ver = (): void => {
      const comAchados = textos.map((x) => ({ ...x, atual: doTexto(x) })).map((x) => ({ ...x, achados: verificarTexto(x.atual, idioma, externo, ignoradas) }));
      const mostrar = tudo.campo.checked ? [...comAchados].sort((a, b) => Number(b.achados.length > 0) - Number(a.achados.length > 0)) : comAchados.filter((x) => x.achados.length);
      const filhos: HTMLElement[] = mostrar.slice(0, MAX).map((x) => {
        const el = document.createElement("div");
        Object.assign(el.style, { padding: "6px 0", borderBottom: `1px solid ${v("borda")}` });
        const campo = document.createElement("input");
        campo.value = x.atual;
        campo.spellcheck = true;
        campo.lang = idioma;
        campo.setAttribute("aria-label", `${tr("Texto de")} ${indiceParaColuna(x.c)}${x.l + 1}`);
        Object.assign(campo.style, ESTILO_CAMPO, { flex: "1 1 200px" });
        campo.addEventListener("change", () => {
          novos.set(chave(x.l, x.c), campo.value);
          ver();
        });
        el.append(linha(`${indiceParaColuna(x.c)}${x.l + 1}`, campo));
        for (const a of x.achados) el.append(linha(`${tr(a.motivo)}: ${a.palavra}`, ...acoesDo(x, a)));
        return el;
      });
      if (!filhos.length) filhos.push(nota(textos.length ? "Nada para corrigir. Marque a opção acima para ler todos os textos com o corretor do navegador." : "Esta aba não tem textos."));
      if (mostrar.length > MAX) filhos.push(nota("Há mais textos: corrija estes e abra de novo."));
      corpo.replaceChildren(...filhos);
    };
    const acoesDo = (x: { l: number; c: number; atual: string }, a: Achado): HTMLElement[] => {
      const trocar = (novo: string): void => {
        novos.set(chave(x.l, x.c), corrigirTexto(x.atual, a, novo));
        ver();
      };
      const ignorar = botaoSimples("Ignorar", () => {
        ignoradas.add(a.palavra.toLowerCase().split(" ")[0]!);
        ver();
      });
      if (a.motivo === "Palavra repetida") return [botaoSimples("Tirar a repetida", () => trocar("")), ignorar];
      const usar = a.sugestoes.slice(0, 5).map((s) => {
        const b = botaoSimples("", () => trocar(s));
        b.textContent = s;
        b.title = tr("Trocar por esta");
        return b;
      });
      const todas = a.sugestoes[0] === undefined ? [] : [botaoSimples("Trocar em todas", () => {
        for (const y of textos) {
          let t = doTexto(y);
          for (let n = 0; n < 50; n++) {
            const b = verificarTexto(t, idioma, externo, ignoradas).find((z) => z.motivo === a.motivo && z.palavra.toLowerCase() === a.palavra.toLowerCase());
            if (!b?.sugestoes[0]) break;
            t = corrigirTexto(t, b, b.sugestoes[0]);
          }
          if (t !== doTexto(y)) novos.set(chave(y.l, y.c), t);
        }
        ver();
      })];
      return [...usar, ...todas, ignorar];
    };
    const consultar = (): void => {
      externo = undefined;
      const perguntado = idioma;
      void h.dicionario?.verificar?.(palavrasDe(textos.map((x) => x.texto)), idioma).then((r) => {
        if (perguntado !== idioma) return;
        externo = new Map(Object.entries(r));
        ver();
      }).catch(() => {}); // sem o dicionário do sistema, valem as regras daqui
    };
    lingua.campo.addEventListener("change", () => {
      idioma = lingua.campo.value as IdiomaCompleto;
      consultar();
      ver();
    });
    tudo.campo.addEventListener("change", ver);
    Object.assign(corpo.style, { overflow: "auto", maxHeight: "45vh" });
    consultar();
    ver();
    caixa("Ortografia", [nota("Acha erros comuns e palavras repetidas nos textos desta aba. Não é um dicionário completo: para o resto, use o sublinhado do corretor do navegador."), linha(lingua.el), tudo.el, corpo], () => () => {
      const mudancas = textos.flatMap((x): Mudanca[] => {
        const novo = novos.get(chave(x.l, x.c));
        return novo === undefined || novo === x.texto ? [] : [mudancaTexto(p, aba, x.l, x.c, novo, h.regiao)];
      });
      if (mudancas.length) h.executar(comandoCelulas("Ortografia", mudancas));
    }, "620px");
  };

  const sinonimos = (): void => {
    const { planilha: p, aba, ativa } = h;
    if (!p || !aba || !ativa) return;
    const cel = aba.celulas.get(chave(ativa.l, ativa.c));
    const texto = cel && cel.formula === undefined && typeof cel.valor === "string" ? cel.valor : "";
    const palavras = [...new Set(texto.match(/[\p{L}\p{M}]+(?:-[\p{L}\p{M}]+)*/gu) ?? [])];
    let idioma: IdiomaCompleto = idiomaCompleto();
    const doTexto = palavras.find((x) => sinonimosDe(x, idioma).length) ?? palavras[0] ?? "";
    const campo = campoDe("Palavra", doTexto);
    const lingua = listaDe("Idioma do texto", IDIOMAS_COMPLETOS.map(([i, n]) => [i, n]), idioma);
    const corpo = document.createElement("div");
    let el: HTMLElement | null = null;
    const usar = (s: string): void => {
      const palavra = campo.campo.value.trim();
      const i = texto.toLowerCase().indexOf(palavra.toLowerCase());
      if (i < 0 || !palavra) return;
      if (el) h.fechar(el);
      h.executar(comandoCelulas("Sinônimo", [mudancaTexto(p, aba, ativa.l, ativa.c, texto.slice(0, i) + s + texto.slice(i + palavra.length), h.regiao)]));
    };
    const mostrar = (grupos: string[][]): void => {
      const palavra = campo.campo.value.trim();
      const daCelula = !!palavra && texto.toLowerCase().includes(palavra.toLowerCase());
      corpo.replaceChildren(...(grupos.length ? grupos.map((g) => linha(...g.map((s) => {
        const b = botaoSimples("", () => (daCelula ? usar(s) : ((campo.campo.value = s), ver())));
        b.textContent = s;
        b.title = tr(daCelula ? "Trocar na célula" : "Procurar esta palavra");
        return b;
      }))) : [nota(palavra ? "Não conheço sinônimos desta palavra." : "Escreva uma palavra.")]));
      for (const x of Array.from(corpo.children)) (x as HTMLElement).style.padding = "4px 0";
    };
    const ver = (): void => {
      const palavra = campo.campo.value;
      const daqui = sinonimosDe(palavra, idioma);
      mostrar(daqui);
      if (!palavra.trim()) return;
      void h.dicionario?.sinonimos?.(palavra.trim().toLowerCase(), idioma).then((r) => {
        if (campo.campo.value === palavra && r.length) mostrar([...daqui, r.filter((x) => !daqui.flat().includes(x))].filter((g) => g.length));
      }).catch(() => {});
    };
    campo.campo.addEventListener("input", ver);
    lingua.campo.addEventListener("change", () => {
      idioma = lingua.campo.value as IdiomaCompleto;
      ver();
    });
    ver();
    el = caixa("Sinônimos", [nota("Lista pequena, com palavras comuns em planilhas. Clique numa palavra para trocar na célula."), linha(campo.el, lingua.el), corpo], () => {});
  };

  return { painelDeSelecao, comentarios, intervalosEditaveis: intervalos, estatisticas, acessibilidade, ortografia, sinonimos };
}

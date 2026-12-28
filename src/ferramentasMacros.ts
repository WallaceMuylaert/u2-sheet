import { mapaDeTeclas } from "./atalhos";
import { botaoSimples, campoDe, ESTILO_CAMPO, linha, listaDe, marca, nota } from "./caixa";
import { celulaLigada, controleNovo, MAX_CONTROLE } from "./controles";
import type { Anfitriao } from "./ferramentas";
import type { Pecas } from "./ferramentasDados";
import { t as tr } from "./idioma";
import { BLOCOS, COMANDOS, ErroDeMacro, erroDoNomeDeMacro, lerMacro } from "./macros";
import type { Controle, MacroPropria } from "./model";
import { v } from "./tema";
import { indiceParaColuna } from "./xlsx";

/** Guia Desenvolvedor: macros (gravar, escrever, rodar) e controles de formulário. */

export type FerramentaDeMacros = "gravarMacro" | "macros" | "controleBotao" | "controleGiro" | "controleRolagem" | "formatarControle";

/** Ctrl+Shift+letra que o navegador usa; as dos outros comandos vêm dos atalhos em uso. */
const DO_NAVEGADOR = "CIJNPRTW";

export const textoDoErro = (e: unknown): string => (e instanceof ErroDeMacro ? `${tr("Linha")} ${e.linha}: ${tr(e.motivo)}${e.detalhe}` : e instanceof Error ? tr(e.message) : String(e));

export function criarMacros(h: Anfitriao, { caixa, erro, alternarPainel, lerNumero }: Pecas): Record<FerramentaDeMacros, () => void> {
  const lista = (): MacroPropria[] => h.planilha?.macrosProprias ?? [];
  const nomeLivre = (): string => {
    for (let i = 1; ; i++) if (!erroDoNomeDeMacro(`Macro${i}`, lista())) return `Macro${i}`;
  };
  /** Nome e atalho, já conferidos. `de`: a macro que está sendo editada. */
  const identidade = (m: Partial<MacroPropria>, de?: MacroPropria): { els: HTMLElement[]; ler: () => { nome: string; atalho?: string } } => {
    const nome = campoDe("Nome", m.nome ?? nomeLivre());
    const teclas = mapaDeTeclas(h.atalhos.atuais());
    const letras = [..."ABCDEFGHIJKLMNOPQRSTUVWXYZ"].filter((l) => l === m.atalho || (!DO_NAVEGADOR.includes(l) && !teclas.has(`Ctrl+Shift+${l}`)));
    const atalho = listaDe("Atalho Ctrl+Shift+", [["", "nenhum"], ...letras.map((l): [string, string] => [l, l])], m.atalho ?? "");
    return {
      els: [nome.el, atalho.el],
      ler: () => {
        const outras = lista().filter((x) => x !== de);
        const n = nome.campo.value.trim();
        const ruim = erroDoNomeDeMacro(n, outras);
        if (ruim) erro(ruim);
        const a = atalho.campo.value;
        if (a && outras.some((x) => x.atalho === a)) erro("Outra macro já usa este atalho.");
        return { nome: n, ...(a ? { atalho: a } : {}) };
      },
    };
  };

  const gravarMacro = (): void => {
    if (h.macros.gravando()) return h.macros.pararDeGravar();
    const id = identidade({});
    const rel = marca("Usar referências relativas (a macro anda a partir da célula em que você estiver)", false);
    caixa("Gravar macro", [...id.els, rel.el, nota("Depois do OK, o que você fizer na planilha vira comandos. Para terminar, use Parar gravação.")], () => {
      const x = id.ler();
      return () => h.macros.gravar(x, rel.campo.checked);
    }, "460px");
  };

  const editar = (m?: MacroPropria): void => {
    const id = identidade(m ?? {}, m);
    const texto = document.createElement("textarea");
    texto.setAttribute("aria-label", tr("Comandos da macro"));
    texto.spellcheck = false;
    texto.value = m?.texto ?? "";
    texto.placeholder = "selecionar A1\nescrever Total\nnegrito sim";
    Object.assign(texto.style, ESTILO_CAMPO, { width: "100%", height: "220px", resize: "vertical", font: "13px ui-monospace, Consolas, monospace", whiteSpace: "pre" });
    texto.addEventListener("keydown", (e) => e.key === "Enter" && e.stopPropagation());
    const ajuda = document.createElement("details");
    const resumo = document.createElement("summary");
    resumo.textContent = tr("Comandos que existem (clique para pôr na macro)");
    resumo.style.cursor = "pointer";
    const itens = document.createElement("div");
    Object.assign(itens.style, { maxHeight: "190px", overflow: "auto", marginTop: "6px" });
    for (const c of [...COMANDOS, ...BLOCOS]) {
      const b = document.createElement("button");
      b.type = "button";
      Object.assign(b.style, { display: "flex", gap: "10px", width: "100%", textAlign: "start", border: "none", background: "transparent", color: "inherit", font: "inherit", padding: "3px 4px", cursor: "pointer" });
      const ex = Object.assign(document.createElement("code"), { textContent: c.exemplo });
      Object.assign(ex.style, { flex: "0 0 210px" });
      b.append(ex, Object.assign(document.createElement("span"), { textContent: tr(c.para) }));
      b.addEventListener("click", () => {
        const novo = c.exemplo.replace(/ … /g, "\n\n").replace(/^(.*)$/s, "$1\n");
        const i = texto.selectionStart;
        const inicio = i && texto.value[i - 1] !== "\n" ? "\n" : "";
        texto.setRangeText(inicio + novo, i, texto.selectionEnd, "end");
        texto.focus();
      });
      itens.append(b);
    }
    ajuda.append(resumo, itens);
    const conferir = (): void => {
      try {
        lerMacro(texto.value);
      } catch (e) {
        if (e instanceof ErroDeMacro) {
          // leva o cursor à linha com erro
          const ls = texto.value.split("\n");
          const de = ls.slice(0, e.linha - 1).reduce((s, l) => s + l.length + 1, 0);
          texto.focus();
          texto.setSelectionRange(de, de + (ls[e.linha - 1]?.length ?? 0));
        }
        throw new Error(textoDoErro(e));
      }
    };
    caixa(m ? "Editar macro" : "Nova macro", [linha(...id.els), texto, ajuda, nota("Um comando por linha. Uma macro só mexe nesta planilha: não acessa a internet nem os arquivos do computador.")], () => {
      const x = id.ler();
      conferir();
      const nova: MacroPropria = { ...x, texto: texto.value.replace(/\s+$/, "") };
      return () => h.macros.trocar(m ? "Editar macro" : "Nova macro", m ? lista().map((o) => (o === m ? nova : o)) : [...lista(), nova], m && m.nome !== nova.nome ? [m.nome, nova.nome] : undefined);
    }, "640px");
  };

  const macros = (): void => {
    alternarPainel("Macros", [botaoSimples("Nova macro", () => editar())], (corpo) => {
      const ms = lista();
      corpo.replaceChildren(...ms.map((m) => {
        const nome = document.createElement("span");
        nome.textContent = m.nome + (m.atalho ? `  (Ctrl+Shift+${m.atalho})` : "");
        Object.assign(nome.style, { flex: "1 1 120px", overflow: "hidden", textOverflow: "ellipsis" });
        const b = (r: string, f: () => void): HTMLButtonElement => {
          const x = botaoSimples(r, f);
          x.setAttribute("aria-label", `${tr(r)}: ${m.nome}`);
          return x;
        };
        const l = linha(nome, b("Rodar", () => void h.macros.rodar(m.nome)), b("Editar", () => editar(m)), b("Excluir", () => {
          void h.escolher("Excluir macro", m.nome, ["Excluir", "Cancelar"]).then((r) => {
            if (r === "Excluir") h.macros.trocar("Excluir macro", lista().filter((x) => x.nome !== m.nome));
          });
        }));
        Object.assign(l.style, { padding: "4px 0", borderBottom: `1px solid ${v("borda")}` });
        return l;
      }));
      if (!ms.length) corpo.append(nota("Nenhuma macro ainda. Grave uma ou escreva em Nova macro."));
      if (h.planilha?.macros) corpo.append(nota("Este arquivo também tem macros VBA: elas ficam guardadas para o Excel, mas não rodam aqui."));
    });
  };

  const dialogo = (c: Controle, titulo: string, ok: (novo: Controle) => void): void => {
    const nomes = lista().map((m): [string, string] => [m.nome, m.nome]);
    if (c.macro && !nomes.some(([n]) => n.toLowerCase() === c.macro!.toLowerCase())) nomes.push([c.macro, c.macro]);
    const macro = listaDe("Macro ao clicar", [["", "nenhuma"], ...nomes], nomes.find(([n]) => n.toLowerCase() === c.macro?.toLowerCase())?.[0] ?? "");
    const comMacro = (): Partial<Controle> => ({ macro: macro.campo.value || undefined });
    if (c.especie === "botao") {
      const texto = campoDe("Texto", c.texto ?? "");
      caixa(titulo, [texto.el, macro.el, ...(lista().length ? [] : [nota("Ainda não há macros nesta pasta: grave uma e volte aqui pelo botão direito.")])], () => {
        const novo = { ...c, texto: texto.campo.value, ...comMacro() };
        return () => ok(novo);
      });
      return;
    }
    const celula = campoDe("Célula ligada", (c.celula ?? "").replace(/\$/g, ""), "B2");
    const campos = ([["min", "Valor mínimo"], ["max", "Valor máximo"], ["passo", "Mudança a cada clique"], ...(c.especie === "rolagem" ? [["pagina", "Mudança de página"]] : [])] as Array<["min" | "max" | "passo" | "pagina", string]>).map(([k, r]) => ({ k, r, ...campoDe(r, String(c[k])) }));
    caixa(titulo, [celula.el, ...campos.map((x) => x.el), macro.el, nota("O número aparece na célula ligada. Só inteiros de 0 a 30000, como no Excel.")], () => {
      const novo: Controle = { ...c, ...comMacro() };
      for (const { k, r, campo } of campos) {
        const n = lerNumero(campo.value, r);
        if (!Number.isInteger(n) || n < (k === "passo" || k === "pagina" ? 1 : 0) || n > MAX_CONTROLE) erro("Use números inteiros de 0 a 30000 (a mudança é de 1 para cima).");
        novo[k] = n;
      }
      if (novo.max < novo.min) erro("O valor máximo é menor que o mínimo.");
      const ref = celula.campo.value.trim();
      const onde = celulaLigada(ref);
      if (ref && (!onde || (onde.aba !== null && !h.planilha?.abas.some((a) => a.nome.toLowerCase() === onde.aba!.toLowerCase())))) erro("Célula ligada: escreva uma célula só, como B2 ou Dados!B2.");
      const aba = onde?.aba ? `${/^[\p{L}_][\p{L}\p{N}_]*$/u.test(onde.aba) ? onde.aba : `'${onde.aba.replace(/'/g, "''")}'`}!` : "";
      novo.celula = onde ? `${aba}$${indiceParaColuna(onde.c)}$${onde.l + 1}` : undefined;
      return () => ok(novo);
    });
  };

  const inserir = (especie: Controle["especie"], titulo: string) => (): void => {
    const s = h.ativa;
    if (!s) return h.avisar(titulo, "Selecione uma célula primeiro.");
    // giratório e barra ficam ao lado da célula que comandam
    const c = controleNovo(especie, s.l, especie === "botao" ? s.c : s.c + 1);
    if (especie === "botao") c.texto = tr("Botão");
    else c.celula = `$${indiceParaColuna(s.c)}$${s.l + 1}`;
    dialogo(c, titulo, (novo) => h.controles.inserir(novo));
  };

  return {
    gravarMacro, macros,
    controleBotao: inserir("botao", "Inserir botão"), controleGiro: inserir("giro", "Inserir controle giratório"), controleRolagem: inserir("rolagem", "Inserir barra de rolagem"),
    formatarControle: () => {
      const c = h.controles.selecionado();
      if (!c) return h.avisar("Formatar controle", "Clique no controle com o botão direito (ou com Ctrl) para selecioná-lo e tente de novo.");
      dialogo(c, "Formatar controle", (novo) => h.controles.trocar(c, novo));
    },
  };
}

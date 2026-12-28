import { atalhosDaTecla, atalhosDe, COMANDOS_DE_TECLADO, definirAtalho, mapaDeTeclas, motivoDaRecusa, voltarAoPadrao, type AtalhosDoUsuario, type ComandoDeTeclado } from "./atalhos";
import { botaoSimples, ESTILO_CAMPO, linha, nota, texto } from "./caixa";
import type { Anfitriao } from "./ferramentas";
import type { Pecas } from "./ferramentasDados";
import { t as tr } from "./idioma";
import { v } from "./tema";

/** Exibir → Atalhos: cada pessoa escolhe as teclas dos comandos. */

const semAcento = (s: string): string => s.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();

export function janelaDeAtalhos(h: Anfitriao, { caixa }: Pecas): void {
  let atual: AtalhosDoUsuario = { ...h.atalhos.atuais() };
  /** Comando que espera a tecla nova. */
  let esperando: string | null = null;
  const busca = texto("");
  busca.type = "search";
  busca.placeholder = tr("Buscar comando ou tecla");
  busca.setAttribute("aria-label", tr("Buscar comando ou tecla"));
  const quadro = document.createElement("div");
  quadro.dataset.u2Atalhos = "";
  Object.assign(quadro.style, { height: "min(340px, 45vh)", overflow: "auto", border: `1px solid ${v("borda")}`, borderRadius: "6px" });
  const recado = document.createElement("div");
  recado.setAttribute("role", "status");
  Object.assign(recado.style, { minHeight: "30px", display: "flex", gap: "10px", alignItems: "center" });
  const dizer = (t: string, ...resto: HTMLElement[]): void => recado.replaceChildren(Object.assign(document.createElement("span"), { textContent: t }), ...resto);

  const nomeDe = (c: ComandoDeTeclado): string => `${tr(c.nome)} (${tr(c.guia)})`;
  const usar = (c: ComandoDeTeclado, atalho: string | null): void => {
    atual = definirAtalho(atual, c.id, atalho);
    dizer(atalho ? `${atalho}: ${nomeDe(c)}` : "");
    pintar(c.id);
  };
  const parar = (): void => {
    const id = esperando;
    esperando = null;
    if (id) pintar(id);
  };
  const receber = (c: ComandoDeTeclado, e: KeyboardEvent): void => {
    if (e.key === "Tab" && !e.ctrlKey && !e.altKey) return parar();
    e.preventDefault();
    e.stopPropagation();
    if (e.key === "Escape") {
      dizer("");
      return parar();
    }
    if (["Control", "Shift", "Alt", "Meta", "AltGraph", "CapsLock"].includes(e.key)) return;
    const mapa = mapaDeTeclas(atual);
    const possiveis = atalhosDaTecla(e);
    const atalho = possiveis.find((t) => mapa.has(t)) ?? possiveis[0];
    if (!atalho) return dizer(tr("Use Ctrl ou Alt com outra tecla, ou uma tecla de F1 a F12."));
    // a própria tecla padrão é sempre aceita de volta
    const motivo = c.padrao.includes(atalho) ? null : motivoDaRecusa(atalho);
    if (motivo) return dizer(`${atalho}: ${tr(motivo)}`);
    const letra = /^Ctrl\+Shift\+([A-Z])$/.exec(atalho)?.[1];
    const macro = letra && h.planilha?.macrosProprias?.find((m) => m.atalho === letra);
    if (macro) return dizer(`${atalho}: ${tr("já é da macro")} ${macro.nome}. ${tr("Mude o atalho dela em Desenvolvedor → Macros.")}`);
    esperando = null;
    const dono = mapa.get(atalho);
    if (dono && dono.id !== c.id) {
      pintar(c.id);
      const trocar = botaoSimples("Usar aqui", () => usar(c, atalho));
      dizer(`${atalho}: ${tr("já é de")} ${nomeDe(dono)}.`, trocar);
      trocar.focus();
      return;
    }
    usar(c, atalho);
  };

  let pintando = false;
  const pintar = (foco?: string): void => {
    const topo = quadro.scrollTop;
    const procura = semAcento(busca.value.trim());
    const filhos: HTMLElement[] = [];
    let guia = "";
    for (const c of COMANDOS_DE_TECLADO) {
      const teclas = atalhosDe(c, atual);
      if (procura && !semAcento([tr(c.nome), tr(c.guia), ...teclas].join(" ")).includes(procura)) continue;
      if (c.guia !== guia) {
        guia = c.guia;
        const s = Object.assign(document.createElement("div"), { textContent: tr(guia) });
        Object.assign(s.style, { padding: "6px 10px 3px", fontWeight: "700", position: "sticky", top: "0", background: v("faixaBg") });
        filhos.push(s);
      }
      const nome = Object.assign(document.createElement("span"), { textContent: tr(c.nome) });
      Object.assign(nome.style, { flex: "1 1 140px" });
      const aguarda = esperando === c.id;
      const b = Object.assign(document.createElement("button"), { type: "button", textContent: aguarda ? tr("Aperte as teclas…") : teclas.join("  /  ") || tr("nenhum") });
      Object.assign(b.style, ESTILO_CAMPO, { cursor: "pointer", width: "170px", flex: "none", padding: "3px 8px", opacity: aguarda || teclas.length ? "1" : "0.6", ...(aguarda ? { outline: `2px solid ${v("selecao")}` } : {}) });
      b.title = tr("Clique e aperte as teclas novas");
      b.setAttribute("aria-label", `${tr(c.nome)}: ${b.textContent}`);
      b.dataset.atalho = c.id;
      b.addEventListener("click", () => {
        if (esperando === c.id) return;
        esperando = c.id;
        dizer(tr("Aperte as teclas novas. Esc desiste."));
        pintar(c.id);
      });
      b.addEventListener("keydown", (e) => esperando === c.id && receber(c, e));
      b.addEventListener("blur", () => {
        // sair do botão desiste; repintar também tira o foco, mas aí não é a pessoa saindo
        if (!pintando && esperando === c.id) parar();
      });
      const pequeno = (sinal: string, dica: string, ligado: boolean, f: () => void): HTMLButtonElement => {
        const x = Object.assign(document.createElement("button"), { type: "button", textContent: sinal, title: tr(dica), disabled: !ligado });
        x.setAttribute("aria-label", `${tr(dica)}: ${tr(c.nome)}`);
        Object.assign(x.style, ESTILO_CAMPO, { cursor: ligado ? "pointer" : "default", padding: "3px 8px", visibility: ligado ? "visible" : "hidden" });
        x.addEventListener("click", f);
        return x;
      };
      const l = linha(nome, b, pequeno("✕", "Tirar o atalho", teclas.length > 0, () => usar(c, null)), pequeno("↺", "Voltar ao padrão", !!atual[c.id], () => {
        atual = voltarAoPadrao(atual, c.id);
        dizer("");
        pintar(c.id);
      }));
      Object.assign(l.style, { padding: "3px 10px", flexWrap: "nowrap", gap: "6px" });
      filhos.push(l);
    }
    if (!filhos.length) {
      const n = nota("Nenhum comando encontrado.");
      n.style.padding = "10px";
      filhos.push(n);
    }
    pintando = true;
    quadro.replaceChildren(...filhos);
    pintando = false;
    quadro.scrollTop = topo;
    if (foco) quadro.querySelector<HTMLElement>(`[data-atalho="${foco}"]`)?.focus({ preventScroll: true });
  };
  busca.addEventListener("input", () => pintar());
  busca.addEventListener("keydown", (e) => e.key === "Enter" && e.preventDefault());
  pintar();
  const tudo = botaoSimples("Voltar tudo ao padrão", () => {
    atual = {};
    dizer("");
    pintar();
  });
  caixa("Atalhos do teclado", [
    nota("Clique no atalho de um comando e aperte as teclas novas. No Mac, Ctrl é a tecla Cmd."),
    busca, quadro, recado, linha(tudo),
  ], () => () => h.atalhos.trocar(atual), "560px");
}

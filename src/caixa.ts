import { t as tr } from "./idioma";
import { v } from "./tema";

/** Peças das caixas de diálogo: a moldura (com OK e Cancelar), campos com rótulo, listas, marcadores e cores. */

export const ESTILO_CAMPO = { padding: "4px 6px", borderRadius: "6px", border: `1px solid ${v("borda")}`, background: "transparent", color: "inherit", font: "inherit", minWidth: "0", boxSizing: "border-box" };

/** Monta a caixa. `confirmar` roda no OK; se lançar um erro, a mensagem aparece e a caixa continua aberta. */
export function criarCaixa(titulo: string, conteudo: HTMLElement[], confirmar: () => void, cancelar: () => void): HTMLElement {
  const fundo = document.createElement("div");
  Object.assign(fundo.style, { position: "fixed", inset: "0", zIndex: "1000", display: "flex", alignItems: "center", justifyContent: "center", background: "rgba(0,0,0,.35)" });
  const form = document.createElement("form");
  form.setAttribute("role", "dialog");
  form.setAttribute("aria-label", titulo);
  Object.assign(form.style, { display: "flex", flexDirection: "column", gap: "10px", width: "400px", maxWidth: "92%", maxHeight: "90%", overflow: "auto", boxSizing: "border-box", padding: "16px", borderRadius: "10px", background: v("faixaBg"), color: v("botaoTexto"), border: `1px solid ${v("borda")}`, font: "13px system-ui, sans-serif" });
  const aviso = document.createElement("div");
  aviso.setAttribute("role", "alert");
  aviso.style.color = "#c0392b";
  const botao = (texto: string, tipo: "button" | "submit"): HTMLButtonElement => {
    const b = Object.assign(document.createElement("button"), { type: tipo, textContent: texto });
    Object.assign(b.style, ESTILO_CAMPO, { cursor: "pointer", padding: "5px 14px" });
    return b;
  };
  const nao = botao(tr("Cancelar"), "button");
  nao.addEventListener("click", cancelar);
  const botoes = document.createElement("div");
  Object.assign(botoes.style, { display: "flex", justifyContent: "flex-end", gap: "8px" });
  botoes.append(nao, botao("OK", "submit"));
  form.noValidate = true;
  form.append(Object.assign(document.createElement("strong"), { textContent: titulo }), ...conteudo, aviso, botoes);
  form.addEventListener("submit", (e) => {
    e.preventDefault();
    try {
      confirmar();
    } catch (erro) {
      aviso.textContent = erro instanceof Error ? erro.message : String(erro);
    }
  });
  fundo.append(form);
  fundo.addEventListener("keydown", (e) => {
    e.stopPropagation();
    if (e.key === "Escape") cancelar();
  });
  return fundo;
}

export function linha(...itens: Array<HTMLElement | string>): HTMLElement {
  const d = document.createElement("div");
  Object.assign(d.style, { display: "flex", flexWrap: "wrap", gap: "6px 14px", alignItems: "center" });
  d.append(...itens);
  return d;
}

export function comRotulo(rotulo: string, campo: HTMLElement): HTMLLabelElement {
  const l = document.createElement("label");
  Object.assign(l.style, { display: "flex", gap: "8px", alignItems: "center", flex: "1 1 auto" });
  campo.style.flex = "1 1 60px";
  l.append(rotulo, campo);
  return l;
}

export function lista(opcoes: Array<[string, string]>, valor: string): HTMLSelectElement {
  const s = document.createElement("select");
  Object.assign(s.style, ESTILO_CAMPO);
  for (const [val, t] of opcoes) {
    const o = new Option(t, val);
    Object.assign(o.style, { background: v("faixaBg"), color: v("botaoTexto") });
    s.append(o);
  }
  s.value = valor;
  return s;
}

export function texto(valor: string): HTMLInputElement {
  const i = document.createElement("input");
  i.value = valor;
  Object.assign(i.style, ESTILO_CAMPO);
  return i;
}

export function numero(valor: number, min: number, max: number, passo: number): HTMLInputElement {
  const i = texto(String(valor));
  i.type = "number";
  Object.assign(i, { min: String(min), max: String(max), step: String(passo) });
  i.value = String(valor);
  i.style.maxWidth = "80px";
  return i;
}

export function cor(valor: string, rotulo: string): HTMLInputElement {
  const i = document.createElement("input");
  i.type = "color";
  i.value = valor.toLowerCase();
  i.setAttribute("aria-label", rotulo);
  i.style.cssText = "width:38px;height:26px;padding:0;border:none;background:transparent;cursor:pointer";
  return i;
}

export function marcador(rotulo: string, ligado: boolean): { el: HTMLLabelElement; campo: HTMLInputElement } {
  const el = document.createElement("label");
  Object.assign(el.style, { display: "flex", gap: "6px", alignItems: "center" });
  const campo = document.createElement("input");
  campo.type = "checkbox";
  campo.checked = ligado;
  el.append(campo, rotulo);
  return { el, campo };
}

export const nota = (t: string): HTMLElement => {
  const d = document.createElement("div");
  d.textContent = tr(t);
  d.style.opacity = "0.8";
  return d;
};
export const campoDe = (rotulo: string, valor: string, dica = ""): { el: HTMLElement; campo: HTMLInputElement } => {
  const campo = texto(valor);
  campo.placeholder = dica;
  return { el: comRotulo(tr(rotulo), campo), campo };
};
export const listaDe = (rotulo: string, opcoes: Array<[string, string]>, valor: string): { el: HTMLElement; campo: HTMLSelectElement } => {
  const campo = lista(opcoes.map(([v, t]) => [v, tr(t)]), valor);
  return { el: comRotulo(tr(rotulo), campo), campo };
};
export const botaoSimples = (rotulo: string, f: () => void): HTMLButtonElement => {
  const b = document.createElement("button");
  b.type = "button";
  b.textContent = tr(rotulo);
  Object.assign(b.style, ESTILO_CAMPO, { cursor: "pointer", padding: "4px 12px" });
  b.addEventListener("click", f);
  return b;
};
export const marca = (rotulo: string, ligado: boolean): ReturnType<typeof marcador> => marcador(tr(rotulo), ligado);

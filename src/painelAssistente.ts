import { t as tr } from "./idioma";
import { MAX_PEDIDO, perguntarAoAssistente, type Mensagem } from "./assistente";
import type { SessaoPlanilha } from "./automacao";
import { ServidorMcp } from "./mcp";
import { v } from "./tema";

/** Servidor de IA do assistente (compatível com a API da OpenAI: vLLM, Ollama, OpenAI…). */
export interface ConfigAssistente {
  url: string;
  modelo?: string;
  chave?: string;
  /** Título do painel. Padrão: "Assistente". */
  nome?: string;
}


const SUGESTOES = ["Resuma esta planilha", "Some a coluna selecionada e ponha o total embaixo", "Crie uma coluna com a média de cada linha"];

/**
 * Painel do assistente à direita da grade, como o Copilot do Excel 365: conversa, sugestões, e cada
 * mudança pede "Fazer" ou "Não fazer" antes (como no Levi Chat). Só existe quando há servidor configurado.
 */
export function criarPainelAssistente(cfg: ConfigAssistente, sessao: () => SessaoPlanilha | null, fechar: () => void): HTMLElement {
  const raiz = document.createElement("aside");
  raiz.dataset.u2Assistente = "";
  raiz.setAttribute("aria-label", cfg.nome ?? "Assistente");
  Object.assign(raiz.style, {
    width: "340px", maxWidth: "45%", flex: "none", display: "flex", flexDirection: "column", boxSizing: "border-box",
    borderLeft: `1px solid ${v("faixaBorda")}`, background: v("faixaBg"), color: v("botaoTexto"), font: "13px system-ui, sans-serif", minHeight: "0",
  });

  const topo = document.createElement("div");
  Object.assign(topo.style, { display: "flex", alignItems: "center", gap: "8px", padding: "10px 12px", borderBottom: `1px solid ${v("faixaBorda")}` });
  const titulo = document.createElement("strong");
  titulo.textContent = cfg.nome ?? tr("Assistente");
  titulo.style.flex = "1";
  titulo.style.fontSize = "15px";
  const bNova = botaoTexto(tr("Nova conversa"), tr("Começa de novo (o que já mudou na planilha fica)"));
  const bFechar = botaoTexto("✕", tr("Fechar o painel"));
  bFechar.setAttribute("aria-label", tr("Fechar o painel"));
  bFechar.addEventListener("click", fechar);
  topo.append(titulo, bNova, bFechar);

  const registro = document.createElement("div");
  registro.setAttribute("aria-live", "polite");
  Object.assign(registro.style, { flex: "1", minHeight: "0", overflowY: "auto", padding: "12px", display: "flex", flexDirection: "column", gap: "8px" });

  const form = document.createElement("form");
  Object.assign(form.style, { padding: "10px 12px", borderTop: `1px solid ${v("faixaBorda")}`, display: "flex", flexDirection: "column", gap: "6px" });
  const campo = document.createElement("textarea");
  campo.rows = 3;
  campo.placeholder = tr("Pergunte ou peça uma mudança na planilha");
  campo.setAttribute("aria-label", tr("Pedido ao assistente"));
  campo.maxLength = MAX_PEDIDO;
  Object.assign(campo.style, { resize: "vertical", font: "inherit", padding: "8px", borderRadius: "8px", border: `1px solid ${v("faixaBorda")}`, background: v("fundo"), color: v("barraTexto") });
  const enviar = document.createElement("button");
  enviar.type = "submit";
  enviar.textContent = tr("Enviar");
  Object.assign(enviar.style, { alignSelf: "flex-end", padding: "6px 16px", borderRadius: "6px", border: "none", background: v("selecao"), color: "#fff", font: "inherit", cursor: "pointer" });
  const contador = document.createElement("span");
  contador.setAttribute("aria-live", "polite");
  Object.assign(contador.style, { flex: "1", fontSize: "11px", color: v("rotulo") });
  const contar = (): void => {
    const n = campo.value.length;
    contador.textContent = `${n}/${MAX_PEDIDO}`;
    contador.style.color = n >= MAX_PEDIDO ? "#c42b1c" : v("rotulo");
  };
  campo.addEventListener("input", contar);
  contar();
  const rodape = document.createElement("div");
  Object.assign(rodape.style, { display: "flex", alignItems: "center", gap: "8px" });
  const parar = botaoTexto(tr("Parar"), tr("Interrompe o assistente"));
  Object.assign(parar.style, { display: "none", border: `1px solid ${v("faixaBorda")}`, borderRadius: "6px", padding: "6px 12px" });
  // parar também responde "não" ao que estiver esperando confirmação
  parar.addEventListener("click", () => {
    controle?.abort();
    for (const decidir of [...pendentes]) decidir(false);
  });
  rodape.append(contador, parar, enviar);
  const aviso = document.createElement("div");
  aviso.textContent = tr("O conteúdo gerado por IA pode estar errado. Confira antes de usar.");
  Object.assign(aviso.style, { fontSize: "11px", color: v("rotulo") });
  form.append(campo, rodape, aviso);
  // Enter envia; Shift+Enter quebra a linha (como no Copilot)
  campo.addEventListener("keydown", (e) => {
    e.stopPropagation(); // as teclas não vão para a grade
    if (e.key === "Escape") {
      e.preventDefault();
      fechar();
      return;
    }
    if (e.key === "Enter" && !e.shiftKey) {
      e.preventDefault();
      form.requestSubmit();
    }
  });

  raiz.append(topo, registro, form);

  let historico: Mensagem[] = [];
  let controle: AbortController | null = null;
  const pendentes = new Set<(ok: boolean) => void>();

  const bolha = (quem: "eu" | "ia" | "passo" | "erro", texto: string): HTMLElement => {
    const d = document.createElement("div");
    d.dataset.quem = quem;
    d.textContent = texto;
    Object.assign(d.style, { whiteSpace: "pre-wrap", wordBreak: "break-word", padding: quem === "passo" ? "0" : "8px 10px", borderRadius: "10px", maxWidth: "92%" });
    if (quem === "eu") Object.assign(d.style, { alignSelf: "flex-end", background: v("marcado") });
    if (quem === "ia") {
      Object.assign(d.style, { background: v("fundo"), border: `1px solid ${v("faixaBorda")}`, whiteSpace: "normal" });
      d.replaceChildren(...formatado(texto));
    }
    if (quem === "passo") Object.assign(d.style, { color: v("rotulo"), fontSize: "12px" });
    if (quem === "erro") Object.assign(d.style, { color: "#c42b1c", background: v("fundo"), border: "1px solid #c42b1c" });
    const p = registro.querySelector("[data-pensando]");
    if (p && quem !== "passo") registro.insertBefore(d, p);
    else if (p) registro.insertBefore(d, p);
    else registro.append(d);
    registro.scrollTop = registro.scrollHeight;
    return d;
  };

  const boasVindas = (): void => {
    registro.replaceChildren();
    const oi = bolha("ia", tr("Posso ler a planilha, explicar, calcular e fazer mudanças. Antes de mudar qualquer coisa, eu mostro o que vou fazer e você decide."));
    oi.style.border = "none";
    for (const s of SUGESTOES) {
      const b = botaoTexto(tr(s), "");
      Object.assign(b.style, { alignSelf: "flex-start", border: `1px solid ${v("faixaBorda")}`, borderRadius: "14px", padding: "4px 10px", background: v("fundo") });
      b.addEventListener("click", () => {
        campo.value = tr(s);
        form.requestSubmit();
      });
      registro.append(b);
    }
  };
  boasVindas();
  bNova.addEventListener("click", () => {
    controle?.abort();
    historico = [];
    boasVindas();
    campo.focus();
  });

  const confirmar = (descricao: string): Promise<boolean> =>
    new Promise((resolve) => {
      const cartao = document.createElement("div");
      cartao.dataset.confirmar = "";
      Object.assign(cartao.style, { border: `1px solid ${v("marcadoBorda")}`, background: v("fundo"), borderRadius: "10px", padding: "10px", display: "flex", flexDirection: "column", gap: "8px" });
      const t = document.createElement("div");
      t.textContent = descricao;
      t.style.whiteSpace = "pre-wrap";
      const linha = document.createElement("div");
      Object.assign(linha.style, { display: "flex", gap: "8px" });
      const sim = document.createElement("button");
      sim.type = "button";
      sim.textContent = tr("Fazer");
      Object.assign(sim.style, { padding: "5px 14px", borderRadius: "6px", border: "none", background: v("selecao"), color: "#fff", font: "inherit", cursor: "pointer" });
      const nao = botaoTexto(tr("Não fazer"), "");
      Object.assign(nao.style, { border: `1px solid ${v("faixaBorda")}`, borderRadius: "6px", padding: "5px 14px" });
      const decidir = (ok: boolean): void => {
        pendentes.delete(decidir);
        sim.remove();
        nao.remove();
        const r = document.createElement("span");
        r.textContent = ok ? tr("✓ Feito") : tr("Não feito");
        r.style.color = v("rotulo");
        linha.append(r);
        resolve(ok);
      };
      pendentes.add(decidir);
      sim.addEventListener("click", () => decidir(true));
      nao.addEventListener("click", () => decidir(false));
      linha.append(sim, nao);
      cartao.append(t, linha);
      const pensando = registro.querySelector("[data-pensando]");
      if (pensando) registro.insertBefore(cartao, pensando);
      else registro.append(cartao);
      registro.scrollTop = registro.scrollHeight;
      sim.focus();
    });

  form.addEventListener("submit", async (e) => {
    e.preventDefault();
    const pedido = campo.value.trim();
    if (!pedido || enviar.disabled) return;
    const s = sessao();
    if (!s) {
      bolha("erro", tr("Abra uma planilha que possa ser editada."));
      return;
    }
    if (historico.length === 0) registro.replaceChildren();
    campo.value = "";
    contar();
    bolha("eu", pedido);
    enviar.disabled = true;
    enviar.style.display = "none";
    parar.style.display = "";
    const pensando = bolha("passo", tr("Pensando…"));
    pensando.dataset.pensando = "";
    controle = new AbortController();
    const disco = { ler: () => Promise.reject(new Error("Indisponível na tela.")), gravar: () => Promise.reject(new Error("Indisponível na tela.")) };
    try {
      const resposta = await perguntarAoAssistente(new ServidorMcp(disco, s), pedido, historico, {
        url: cfg.url,
        ...(cfg.modelo ? { modelo: cfg.modelo } : {}),
        ...(cfg.chave ? { chave: cfg.chave } : {}),
        sinal: controle.signal,
        confirmar: ({ descricao }) => confirmar(descricao),
        aoPasso: (p) => {
          if (p.ferramenta === "ler" || p.ferramenta === "abas" || p.ferramenta === "localizar") bolha("passo", p.erro ? `Não consegui ler: ${p.resultado}` : `Lendo ${leitura(p.argumentos)}…`);
          else if (p.erro && !/NÃO autorizou/.test(p.resultado)) bolha("passo", `Erro: ${p.resultado}`);
        },
      });
      pensando.remove();
      bolha("ia", resposta || tr("(sem resposta)"));
    } catch (erro) {
      pensando.remove();
      if (controle.signal.aborted) bolha("passo", tr("Interrompido."));
      else bolha("erro", `Não consegui falar com o servidor de IA: ${erro instanceof Error ? erro.message : String(erro)}`);
    } finally {
      enviar.disabled = false;
      enviar.style.display = "";
      parar.style.display = "none";
      campo.focus();
    }
  });

  return raiz;
}

/**
 * Um pouco de Markdown da resposta, sem HTML (o texto do modelo nunca vira innerHTML):
 * **negrito**, `código` e listas com "- " ou "1.".
 */
export function formatado(texto: string): Node[] {
  const linha = (t: string): Node[] =>
    t.split(/(\*\*[^*]+\*\*|`[^`]+`)/g).filter(Boolean).map((parte) => {
      if (/^\*\*[^*]+\*\*$/.test(parte)) {
        const b = document.createElement("strong");
        b.textContent = parte.slice(2, -2);
        return b;
      }
      if (/^`[^`]+`$/.test(parte)) {
        const c = document.createElement("code");
        c.textContent = parte.slice(1, -1);
        return c;
      }
      return document.createTextNode(parte);
    });
  const nos: Node[] = [];
  let lista: HTMLElement | null = null;
  for (const l of texto.replace(/\r/g, "").split("\n")) {
    const item = /^\s*(?:[-*•]|\d+[.)])\s+(.*)$/.exec(l);
    if (item) {
      if (!lista) {
        lista = document.createElement(/^\s*\d/.test(l) ? "ol" : "ul");
        lista.style.margin = "4px 0";
        lista.style.paddingLeft = "20px";
        nos.push(lista);
      }
      const li = document.createElement("li");
      li.append(...linha(item[1]!));
      lista.append(li);
      continue;
    }
    lista = null;
    if (!l.trim()) continue;
    const p = document.createElement("p");
    p.style.margin = "4px 0";
    p.append(...linha(l.replace(/^#+\s*/, "")));
    nos.push(p);
  }
  return nos;
}

const leitura = (a: unknown): string => {
  const o = (a ?? {}) as Record<string, unknown>;
  return [typeof o["intervalo"] === "string" ? o["intervalo"] : typeof o["termo"] === "string" ? `"${o["termo"]}"` : "a planilha", typeof o["aba"] === "string" ? `(${o["aba"]})` : ""].join(" ").trim();
};

function botaoTexto(texto: string, dica: string): HTMLButtonElement {
  const b = document.createElement("button");
  b.type = "button";
  b.textContent = texto;
  if (dica) b.title = dica;
  Object.assign(b.style, { border: "none", background: "transparent", color: "inherit", font: "inherit", cursor: "pointer", padding: "4px 6px", borderRadius: "4px" });
  return b;
}

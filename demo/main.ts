/// <reference types="vite/client" />
import { ArmazemNaMemoria, CanalNavegador, EN_US, ES_ES, VisualizadorPlanilha, type Idioma, lerArquivo, lerXlsx, type OpcaoTema } from "../src/index";

const grade = document.getElementById("grade")!;
const params = new URLSearchParams(location.search);
const v = new VisualizadorPlanilha(grade, {
  faixa: params.get("faixa") !== "0",
  editavel: params.get("editar") !== "0",
  tema: (params.get("tema") as OpcaoTema | null) ?? "auto",
  // idioma da tela (?idioma=en|es) e região dos números e funções (?regiao=en|es)
  ...(params.get("idioma") ? { idioma: params.get("idioma") as Idioma } : {}),
  ...(params.get("regiao") === "es" ? { regiao: ES_ES } : params.get("regiao") === "en" ? { regiao: EN_US } : {}),
  // assistente de IA só quando configurado: ?ia=http://servidor:8000 (compatível com a API da OpenAI)
  ...(params.get("ia") ? { assistente: { url: params.get("ia")! } } : {}),
  // histórico de versões no navegador (no teste automático, na memória, para começar sempre vazio)
  versoes: params.get("teste") === "1" ? { armazem: new ArmazemNaMemoria(), minutos: 1 } : true,
  // edição em tempo real entre guias deste navegador: ?sala=orcamento&nome=Ana
  ...(params.get("sala") ? { colaboracao: { canal: new CanalNavegador(params.get("sala")!), nome: params.get("nome") ?? "Anônimo" } } : {}),
});

async function abrirArquivo(f: File): Promise<void> {
  try {
    await v.abrir(await f.arrayBuffer(), f.name);
  } catch (e) {
    alert(`Não foi possível abrir "${f.name}": ${e instanceof Error ? e.message : String(e)}`);
  }
}

grade.addEventListener("dragover", (e) => {
  e.preventDefault();
  grade.classList.add("arrastando");
});
grade.addEventListener("dragleave", () => grade.classList.remove("arrastando"));
grade.addEventListener("drop", (e) => {
  e.preventDefault();
  grade.classList.remove("arrastando");
  const f = e.dataTransfer?.files[0];
  if (f) void abrirArquivo(f);
});

// Já abre com o exemplo para a página não nascer vazia.
v.mostrarCarregando("Baixando o exemplo…");
// A vitrine é para as visitas; os testes usam a planilha simples, ou a vitrine com ?exemplo=vitrine.
const exemplo = params.get("teste") === "1" && params.get("exemplo") !== "vitrine" ? "vendas.xlsx" : "vitrine.xlsx";
fetch(`${import.meta.env.BASE_URL}${exemplo}`)
  .then((r) => r.arrayBuffer())
  .then((b) => v.abrir(b, exemplo === "vitrine.xlsx" ? exemplo : undefined))
  .catch(() => v.ocultarCarregando());

// Gancho para o teste automático no navegador (tests/e2e/navegador.mjs). Só com ?teste=1.
if (params.get("teste") === "1") Object.assign(window, { __v: v, __lib: { lerXlsx, lerArquivo } });

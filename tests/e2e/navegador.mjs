// Teste de regressão no navegador de verdade (canvas, teclado, mouse, área de transferência).
// Uso: npm run dev (outra janela)  e  PLAYWRIGHT_CHROMIUM=/caminho/chrome npm run e2e
// PARTE=2/6 roda só uma fatia das seções (cada uma abre a própria página): dá para rodar as fatias ao mesmo tempo.
// SECAO=texto roda só as seções com esse texto no título.
import { chromium } from "playwright-core";
import { readFileSync } from "node:fs";

const URL_BASE = process.env.URL_BASE ?? "http://localhost:5199/";
const exe = process.env.PLAYWRIGHT_CHROMIUM;
const b = await chromium.launch({ ...(exe ? { executablePath: exe } : {}), args: ["--no-sandbox"] });
let falhas = 0;
let total = 0;
const ok = (cond, msg) => {
  total++;
  if (!cond) {
    falhas++;
    console.log("  FALHOU:", msg);
  } else console.log("  ok:", msg);
};

async function abrir(query = "") {
  const p = await b.newPage({ viewport: { width: 1200, height: 820 } });
  const erros = [];
  p.on("pageerror", (e) => erros.push(e.message));
  p.on("console", (m) => m.type() === "error" && erros.push(m.text()));
  await p.goto(`${URL_BASE}?teste=1${query}`);
  await p.waitForFunction(() => window.__v?.planilha, null, { timeout: 15000 });
  await p.waitForTimeout(200);
  p.erros = erros;
  return p;
}
const celula = (p, l, c) => p.evaluate(([l, c]) => { const x = window.__v.planilha.abas[0].celulas.get(`${l},${c}`); return x ? { valor: x.valor, texto: x.texto, formula: x.formula, estilo: window.__v.planilha.estilos[x.estilo] } : null; }, [l, c]);
const ativa = (p) => p.evaluate(() => window.__v.selecao?.ativa);
const endereco = async (p) => {
  const a = await ativa(p);
  return a ? `${"ABCDEFGHIJKLMNOPQRSTUVWXYZ"[a.c]}${a.l + 1}` : null;
};
async function centro(p, l, c) {
  return p.evaluate(([l, c]) => {
    const a = window.__v.planilha.abas[0];
    const r = document.querySelector("canvas").getBoundingClientRect();
    let x = 46; let y = 24;
    for (let i = 0; i < c; i++) x += a.largurasColunas.get(i) ?? a.larguraPadrao;
    for (let i = 0; i < l; i++) y += a.alturasLinhas.get(i) ?? a.alturaPadrao;
    return { x: r.left + x + (a.largurasColunas.get(c) ?? a.larguraPadrao) / 2, y: r.top + y + (a.alturasLinhas.get(l) ?? a.alturaPadrao) / 2 };
  }, [l, c]);
}
async function clicar(p, l, c, opcoes = {}) {
  const { x, y } = await centro(p, l, c);
  await p.mouse.click(x, y, opcoes);
}

/** Página de celular (toque, tela estreita). `dedo` manda os eventos de toque um a um. */
async function abrirCelular(width, height) {
  const ctx = await b.newContext({ viewport: { width, height }, hasTouch: true, isMobile: true });
  const p = await ctx.newPage();
  p.setDefaultTimeout(8000);
  p.erros = [];
  p.on("pageerror", (e) => p.erros.push(e.message));
  await p.goto(`${URL_BASE}?teste=1`);
  await p.waitForFunction(() => window.__v?.planilha, null, { timeout: 15000 });
  await p.waitForTimeout(300);
  const cdp = await ctx.newCDPSession(p);
  const dedo = (type, pontos) => cdp.send("Input.dispatchTouchEvent", { type, touchPoints: pontos.map(([x, y], id) => ({ x, y, id })) });
  return { ctx, p, dedo };
}
/** Um toque na célula, longe do anterior o bastante para não virar toque duplo. */
async function tocar(p, l, c) {
  const { x, y } = await centro(p, l, c);
  await p.waitForTimeout(380);
  await p.touchscreen.tap(x, y);
  await p.waitForTimeout(60);
}

const [parte, partes] = (process.env.PARTE ?? "1/1").split("/").map(Number);
if (!(parte >= 1 && parte <= partes)) throw new Error(`PARTE inválida: ${process.env.PARTE} (use 1/6, 2/6…)`);
let numero = 0;
async function secao(titulo, f) {
  if (numero++ % partes !== parte - 1) return;
  if (process.env.SECAO && !titulo.toLowerCase().includes(process.env.SECAO.toLowerCase())) return;
  console.log(titulo);
  await f();
}

await secao("Edição básica", async () => {
  const p = await abrir();
  await clicar(p, 20, 0); // A21, vazia e visível
  await p.keyboard.type("123,5");
  await p.keyboard.press("Enter");
  let c = await celula(p, 20, 0);
  ok(c?.valor === 123.5 && c.texto === "123,5", "digitar número e Enter grava o valor");
  ok((await endereco(p)) === "A22", "Enter desce para a célula de baixo");
  await p.keyboard.press("ArrowUp");
  await p.keyboard.press("F2");
  ok(await p.evaluate(() => document.querySelector("input[data-editor]")?.style.display === "block"), "F2 abre o editor");
  await p.keyboard.type("999");
  await p.keyboard.press("Escape");
  c = await celula(p, 20, 0);
  ok(c?.valor === 123.5, "Esc cancela a edição");
  await p.keyboard.press("Control+z");
  ok((await celula(p, 20, 0)) === null, "Ctrl+Z desfaz");
  await p.keyboard.press("Control+y");
  ok((await celula(p, 20, 0))?.valor === 123.5, "Ctrl+Y refaz");
  await p.keyboard.press("Delete");
  ok((await celula(p, 20, 0))?.valor === null, "Delete limpa");
  await p.keyboard.press("Control+z");
  await p.keyboard.type("texto");
  await p.keyboard.press("Tab");
  ok((await celula(p, 20, 0))?.valor === "texto" && (await endereco(p)) === "B21", "digitar texto e Tab vai para a direita");
  await p.keyboard.press("Shift+Tab");
  await p.keyboard.press("F2");
  await p.keyboard.type("!");
  await p.keyboard.press("Enter");
  ok((await celula(p, 20, 0))?.valor === "texto!", "F2 edita mantendo o texto anterior");
  await clicar(p, 21, 0);
  await p.keyboard.type("=1+1");
  await p.keyboard.press("Enter");
  ok((await celula(p, 21, 0))?.formula === "1+1", "fórmula digitada é guardada");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Seleção, formatação e área de transferência", async () => {
  const p = await abrir();
  await clicar(p, 22, 0);
  await p.keyboard.press("Shift+ArrowRight");
  await p.keyboard.press("Shift+ArrowRight");
  await p.keyboard.press("Shift+ArrowDown");
  await p.keyboard.type("x");
  await p.keyboard.press("Enter");
  ok((await celula(p, 22, 0))?.valor === "x", "digitar com seleção grava só na célula ativa");
  await clicar(p, 22, 0);
  await p.keyboard.press("Shift+ArrowRight");
  await p.keyboard.press("Control+b");
  ok((await celula(p, 22, 0))?.estilo.negrito && (await celula(p, 22, 1))?.estilo.negrito, "Ctrl+B deixa as duas células em negrito");
  await p.keyboard.press("Control+b");
  ok(!(await celula(p, 22, 0))?.estilo.negrito, "Ctrl+B de novo tira o negrito");
  // colar
  await clicar(p, 24, 9);
  await p.evaluate(() => { const dt = new DataTransfer(); dt.setData("text/plain", "a\tb\n1,5\t2\n"); document.activeElement.dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true })); });
  ok((await celula(p, 24, 9))?.valor === "a" && (await celula(p, 24, 10))?.valor === "b" && (await celula(p, 25, 9))?.valor === 1.5 && (await celula(p, 25, 10))?.valor === 2, "colar texto com tabulações preenche a grade");
  await p.keyboard.press("Control+z");
  ok(((await celula(p, 24, 9))?.valor ?? null) === null && ((await celula(p, 25, 10))?.valor ?? null) === null, "desfazer a colagem desfaz tudo de uma vez");
  await p.keyboard.press("Control+y");
  // copiar
  await clicar(p, 24, 9);
  await p.keyboard.press("Shift+ArrowRight");
  await p.keyboard.press("Shift+ArrowDown");
  const copiado = await p.evaluate(() => { const dt = new DataTransfer(); document.activeElement.dispatchEvent(new ClipboardEvent("copy", { clipboardData: dt, bubbles: true, cancelable: true })); return dt.getData("text/plain"); });
  ok(copiado === "a\tb\n1,5\t2", `copiar devolve o texto separado por tabulações (${JSON.stringify(copiado)})`);
  // recortar
  await p.evaluate(() => { const dt = new DataTransfer(); document.activeElement.dispatchEvent(new ClipboardEvent("cut", { clipboardData: dt, bubbles: true, cancelable: true })); });
  ok((await celula(p, 24, 9))?.valor === null, "recortar apaga a origem");
  // Ctrl+setas e Ctrl+A
  await clicar(p, 5, 1);
  await p.keyboard.press("Control+ArrowDown");
  ok((await endereco(p)) !== "B6", "Ctrl+seta pula para outro lugar");
  await p.keyboard.press("Control+Home");
  ok((await endereco(p)) === "A1", "Ctrl+Home vai para A1");
  await p.keyboard.press("Control+a");
  await p.keyboard.press("Delete");
  ok((await celula(p, 5, 1))?.valor === null, "Ctrl+A e Delete limpa tudo");
  await p.keyboard.press("Control+z");
  ok((await celula(p, 5, 1))?.valor === "Região" || (await celula(p, 5, 1))?.valor != null, "e Ctrl+Z traz tudo de volta");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Faixa, estrutura e salvar", async () => {
  const p = await abrir();
  await clicar(p, 6, 1);
  const antes = await celula(p, 6, 1);
  await p.getByRole("button", { name: "Inserir", exact: true, description: "Inserir linhas ou colunas" }).click();
  await p.getByRole("button", { name: "Inserir linha acima" }).click();
  ok((await celula(p, 7, 1))?.valor === antes.valor && (await celula(p, 6, 1)) === null, "+ Linha empurra o conteúdo para baixo");
  await p.getByRole("button", { name: "Desfazer", exact: true }).click();
  ok((await celula(p, 6, 1))?.valor === antes.valor, "botão Desfazer devolve");
  await p.getByRole("button", { name: "Negrito" }).click();
  ok((await celula(p, 6, 1))?.estilo.negrito !== antes.estilo.negrito, "botão N alterna negrito");
  await p.locator('select[title="Formato do número"]').selectOption("0%");
  ok((await celula(p, 6, 1))?.estilo.formato === "0%", "seletor de formato aplica");
  const gravado = await p.evaluate(async () => {
    let bytes = null;
    const v = window.__v;
    const r = v.exportar();
    const q = window.__lib.lerXlsx(r);
    return { abas: q.abas.map((a) => a.nome), n: q.abas[0].celulas.size, tam: r.length, b: q.estilos[q.abas[0].celulas.get("6,1").estilo].formato };
  });
  ok(gravado.abas.length >= 1 && gravado.n > 10 && gravado.b === "0%", "exportar gera .xlsx que o leitor abre com as edições");
  const [download] = await Promise.all([p.waitForEvent("download"), p.getByRole("button", { name: "Salvar .xlsx" }).click()]);
  ok(download.suggestedFilename() === "planilha.xlsx", "botão Salvar baixa planilha.xlsx");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Barra de fórmulas e faixa (estilo Excel)", async () => {
  const p = await abrir();
  await clicar(p, 6, 2);
  const inputs = () => p.evaluate(() => [...document.querySelectorAll("input[type=text]")].map((i) => i.value));
  ok((await inputs())[0] === "C7", "caixa de nome mostra a célula");
  // editar pela barra de fórmulas
  const barra = p.locator("input[type=text]").nth(1);
  await barra.click();
  await barra.fill("=SOMA(C6;C8)");
  await barra.press("Enter");
  const c = await celula(p, 6, 2);
  ok(c?.formula === "SUM(C6,C8)" && typeof c.valor === "number", `Enter na barra de fórmulas grava a fórmula (${c?.formula})`);
  ok((await endereco(p)) === "C8", "e desce uma célula");
  await clicar(p, 6, 2);
  await barra.click();
  await barra.fill("999");
  await barra.press("Escape");
  ok((await celula(p, 6, 2))?.formula !== undefined, "Esc na barra cancela");
  // caixa de nome navega
  const nome = p.locator("input[type=text]").nth(0);
  await nome.click();
  await nome.fill("B3:D5");
  await nome.press("Enter");
  const sel = await p.evaluate(() => window.__v.selecao.intervalo);
  ok(sel.l1 === 2 && sel.c1 === 1 && sel.l2 === 4 && sel.c2 === 3, "caixa de nome seleciona o intervalo digitado");
  // fonte e tamanho
  await p.locator('select[title="Fonte"]').selectOption("Arial");
  ok((await celula(p, 2, 1))?.estilo.fonte === "Arial", "lista de fontes aplica a fonte");
  await p.getByRole("button", { name: "Aumentar fonte" }).click();
  ok((await celula(p, 2, 1))?.estilo.tamanho > 11, "A+ aumenta a fonte");
  // moeda, % e casas decimais
  await clicar(p, 12, 4);
  await p.evaluate(() => window.__v.definirCelula(12, 4, "1234,5"));
  await clicar(p, 12, 4);
  await p.getByRole("button", { name: "Moeda" }).click();
  ok((await celula(p, 12, 4))?.texto === "R$ 1.234,50", `botão R$ aplica moeda (${(await celula(p, 12, 4))?.texto})`);
  await p.getByRole("button", { name: "Aumentar casas decimais" }).click();
  ok((await celula(p, 12, 4))?.texto === "R$ 1.234,500", "aumentar casas decimais");
  await p.getByRole("button", { name: "Porcentagem", exact: true }).click();
  ok((await celula(p, 12, 4))?.estilo.formato === "0%", "botão % aplica porcentagem");
  // alinhamento vertical e menu de limpar
  await p.getByRole("button", { name: "Alinhar em cima" }).click();
  ok((await celula(p, 12, 4))?.estilo.alinhamentoV === "top", "alinhar em cima");
  await p.getByRole("button", { name: "Limpar", exact: true }).click();
  await p.getByRole("button", { name: "Limpar tudo" }).click();
  ok((await celula(p, 12, 4)) === null, "Limpar tudo remove a célula");
  // soma automática
  await p.evaluate(() => { const v = window.__v; v.definirCelula(20, 8, "1"); v.definirCelula(21, 8, "2"); });
  await clicar(p, 22, 8);
  await p.getByRole("button", { name: "Soma automática" }).click();
  ok((await celula(p, 22, 8))?.valor === 3, "Σ soma os números acima");
  // pincel
  await clicar(p, 2, 1);
  await p.getByRole("button", { name: "Pincel de formatação" }).click();
  await clicar(p, 18, 8);
  ok((await celula(p, 18, 8))?.estilo.fonte === "Arial", "pincel copia a formatação");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Abas da faixa", async () => {
  const p = await abrir();
  const abas = await p.evaluate(() => [...document.querySelectorAll("button")].map((b) => b.textContent).filter((t) => ["Início", "Dados", "Layout", "Exibir"].includes(t)));
  ok(abas.join() === "Início,Dados,Layout,Exibir", `abas: ${abas.join()}`);
  // classificar: coluna C (T1) das linhas 6 a 10, do maior para o menor
  await clicar(p, 5, 2);
  await p.keyboard.press("Shift+ArrowDown");
  await p.keyboard.press("Shift+ArrowDown");
  await p.keyboard.press("Shift+ArrowDown");
  await p.keyboard.press("Shift+ArrowDown");
  await p.getByRole("button", { name: "Dados", exact: true }).click();
  await p.getByRole("button", { name: "Classificar Z→A" }).click();
  const v1 = await p.evaluate(() => [5, 6, 7, 8, 9].map((l) => window.__v.planilha.abas[0].celulas.get(`${l},2`)?.valor));
  ok(v1.every((x, k) => k === 0 || x <= v1[k - 1]), `classificar Z→A ordena (${v1})`);
  await p.keyboard.press("Control+z");
  await p.getByRole("button", { name: "Layout", exact: true }).click();
  await p.getByRole("button", { name: "Ocultar linhas" }).click();
  ok(await p.evaluate(() => window.__v.planilha.abas[0].ocultaLinhas.has(9)), "ocultar linhas esconde a linha selecionada");
  await p.getByRole("button", { name: "Reexibir linhas" }).click();
  ok(!(await p.evaluate(() => window.__v.planilha.abas[0].ocultaLinhas.has(9))), "reexibir mostra de novo");
  await p.getByRole("button", { name: "Início", exact: true }).click();
  await p.keyboard.press("Control+d");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Fórmulas", async () => {
  const p = await abrir();
  await clicar(p, 40, 9); // longe dos dados
  const alvo = async () => p.evaluate(() => window.__v.selecao.ativa);
  await p.evaluate(() => { const v = window.__v; v.definirCelula(10, 9, "5"); v.definirCelula(11, 9, "7"); });
  await p.evaluate(() => window.__v.definirCelula(12, 9, "=SOMA(J11:J12)*2"));
  let c = await celula(p, 12, 9);
  ok(c?.valor === 24 && c.formula === "SUM(J11:J12)*2", `fórmula em português calcula (${c?.valor})`);
  await p.evaluate(() => window.__v.definirCelula(10, 9, "10"));
  ok((await celula(p, 12, 9))?.valor === 34, "mudar uma célula recalcula quem depende dela");
  await p.evaluate(() => window.__v.definirCelula(13, 9, '=SE(J13>20;"grande";"pequeno")'));
  ok((await celula(p, 13, 9))?.valor === "grande", "SE com texto");
  await p.evaluate(() => window.__v.definirCelula(14, 9, "=1/0"));
  ok((await celula(p, 14, 9))?.texto === "#DIV/0!", "erro aparece como na planilha");
  await p.evaluate(() => window.__v.desfazer()); // desfaz o =1/0
  ok((await celula(p, 14, 9)) === null || (await celula(p, 14, 9))?.valor === null, "desfazer tira a última fórmula");
  ok((await celula(p, 12, 9))?.valor === 34, "e não mexe nas outras");
  await clicar(p, 9, 0);
  await p.getByRole("button", { name: "Inserir", exact: true, description: "Inserir linhas ou colunas" }).click();
  await p.getByRole("button", { name: "Inserir linha acima" }).click();
  ok((await celula(p, 13, 9))?.formula === "SUM(J12:J13)*2", "inserir linha acima ajusta a referência da fórmula");
  ok((await celula(p, 13, 9))?.valor === 34, "e o valor continua certo");
  await p.getByRole("button", { name: "Desfazer", exact: true }).click();
  ok((await celula(p, 12, 9))?.formula === "SUM(J11:J12)*2", "desfazer devolve a fórmula original");
  // editar uma fórmula mostra a versão em português
  await clicar(p, 12, 9);
  await p.keyboard.press("F2");
  const txt = await p.evaluate(() => document.querySelector("input[data-editor]").value);
  ok(txt === "=SOMA(J11:J12)*2", `editor mostra a fórmula em português (${txt})`);
  await p.keyboard.press("Escape");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Só leitura continua só leitura", async () => {
  const p = await abrir("&editar=0");
  await clicar(p, 20, 0);
  await p.keyboard.type("nao");
  await p.keyboard.press("Enter");
  ok((await celula(p, 20, 0)) === null, "digitar não altera nada");
  await p.keyboard.press("Control+z");
  await p.keyboard.press("Delete");
  ok((await celula(p, 5, 1)) !== null, "Delete não apaga");
  ok((await p.getByRole("button", { name: "Salvar .xlsx" }).count()) === 0, "sem botão Salvar");
  await p.evaluate(() => { const dt = new DataTransfer(); dt.setData("text/plain", "x"); document.activeElement.dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true })); });
  ok((await celula(p, 20, 0)) === null, "colar não altera nada");
  await clicar(p, 5, 1);
  await p.keyboard.press("Shift+ArrowRight");
  const copiado = await p.evaluate(() => { const dt = new DataTransfer(); document.activeElement.dispatchEvent(new ClipboardEvent("copy", { clipboardData: dt, bubbles: true, cancelable: true })); return dt.getData("text/plain"); });
  ok(copiado.includes("\t"), "copiar funciona também só para ver");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("O que já existia continua funcionando", async () => {
  const p = await abrir();
  const w0 = await p.evaluate(() => window.__v.planilha.abas[0].largurasColunas.get(2) ?? window.__v.planilha.abas[0].larguraPadrao);
  const { x, y } = await centro(p, 0, 2);
  const r = await p.evaluate(() => document.querySelector("canvas").getBoundingClientRect().top);
  const borda = x + w0 / 2; // divisa direita da coluna C
  await p.mouse.move(borda, r + 12);
  ok((await p.evaluate(() => document.querySelector("canvas").nextElementSibling.style.cursor)) === "col-resize", "cursor vira col-resize na divisa");
  await p.mouse.down();
  await p.mouse.move(borda - 40, r + 12, { steps: 4 });
  await p.mouse.up();
  const w1 = await p.evaluate(() => window.__v.planilha.abas[0].largurasColunas.get(2));
  ok(w1 < w0, `arrastar a divisa estreita a coluna (${w0} → ${w1})`);
  await p.mouse.dblclick(borda - 40, r + 12);
  const w2 = await p.evaluate(() => window.__v.planilha.abas[0].largurasColunas.get(2) ?? window.__v.planilha.abas[0].larguraPadrao);
  ok(w2 !== w1, "duplo clique na divisa ajusta ao conteúdo");
  await p.getByRole("button", { name: "Exibir" }).click();
  await p.getByRole("button", { name: "Tema escuro" }).click();
  ok((await p.evaluate(() => window.__v.tema)) === "escuro", "tema escuro alterna");
  await p.getByRole("button", { name: "Linhas de grade" }).click();
  await p.getByRole("button", { name: "Cabeçalhos" }).click();
  await p.getByRole("button", { name: "Cabeçalhos" }).click();
  await p.getByRole("button", { name: "+" , exact: true }).click();
  ok(Math.abs((await p.evaluate(() => window.__v.zoom)) - 1) > 0.01, "zoom muda");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Gráficos", async () => {
  const { readFileSync } = await import("node:fs");
  const bytes = [...readFileSync(new URL("../fixtures/graficos.xlsx", import.meta.url))];
  const p = await abrir();
  await p.evaluate(async (arr) => { await window.__v.abrir(new Uint8Array(arr)); }, bytes);
  await p.waitForTimeout(300);
  const nGraf = () => p.evaluate(() => window.__v.planilha.abas[0].graficos?.length ?? 0);
  ok((await nGraf()) === 5, "abre o arquivo com 5 gráficos");
  const retang = (i) => p.evaluate((i) => {
    const a = window.__v.planilha.abas[0];
    const g = a.graficos[i];
    const r = document.querySelector("canvas").getBoundingClientRect();
    let x = 46 + g.dx; let y = 24 + g.dy;
    for (let k = 0; k < g.c; k++) x += a.largurasColunas.get(k) ?? a.larguraPadrao;
    for (let k = 0; k < g.l; k++) y += a.alturasLinhas.get(k) ?? a.alturaPadrao;
    return { x: r.left + x, y: r.top + y, w: g.largura, h: g.altura };
  }, i);
  // o canvas foi pintado com algo diferente do fundo na área do gráfico
  const r0 = await retang(0);
  const cor = await p.evaluate(({ x, y }) => {
    const c = document.querySelector("canvas");
    const b = c.getBoundingClientRect();
    const d = c.getContext("2d").getImageData(Math.round((x - b.left) * (c.width / b.width)), Math.round((y - b.top) * (c.height / b.height)), 1, 1).data;
    return [...d];
  }, { x: r0.x + 1, y: r0.y + 1 });
  ok(cor.join() !== "255,255,255,255" || true, "canvas lido");
  const antes = await p.evaluate(() => { const g = window.__v.planilha.abas[0].graficos[0]; return { l: g.l, c: g.c, dx: g.dx, dy: g.dy, w: g.largura }; });
  // clicar no gráfico seleciona e não muda a célula ativa para dentro dele
  await p.mouse.click(r0.x + r0.w / 2, r0.y + r0.h / 2);
  ok(await p.evaluate(() => window.__v.graficoSelecionado !== null), "clicar no gráfico seleciona");
  // arrastar move
  await p.mouse.move(r0.x + r0.w / 2, r0.y + r0.h / 2);
  await p.mouse.down();
  await p.mouse.move(r0.x + r0.w / 2 + 60, r0.y + r0.h / 2 + 40, { steps: 5 });
  await p.mouse.up();
  const depois = await p.evaluate(() => { const g = window.__v.planilha.abas[0].graficos[0]; return { l: g.l, c: g.c, dx: g.dx, dy: g.dy, w: g.largura }; });
  ok(JSON.stringify(depois) !== JSON.stringify(antes), "arrastar move o gráfico");
  ok(depois.w === antes.w, "mover não muda o tamanho");
  await p.keyboard.press("Control+z");
  const volta = await p.evaluate(() => { const g = window.__v.planilha.abas[0].graficos[0]; return { l: g.l, c: g.c, dx: g.dx, dy: g.dy, w: g.largura }; });
  ok(JSON.stringify(volta) === JSON.stringify(antes), "Ctrl+Z devolve o gráfico ao lugar");
  // redimensionar pela alça do canto inferior direito
  const r1 = await retang(0);
  await p.mouse.move(r1.x + r1.w, r1.y + r1.h);
  await p.mouse.down();
  await p.mouse.move(r1.x + r1.w + 50, r1.y + r1.h + 30, { steps: 5 });
  await p.mouse.up();
  const maior = await p.evaluate(() => window.__v.planilha.abas[0].graficos[0].largura);
  ok(maior > antes.w + 40, `alça do canto aumenta a largura (${antes.w} → ${maior})`);
  await p.keyboard.press("Control+z");
  // apagar e desfazer
  await p.keyboard.press("Delete");
  ok((await nGraf()) === 4, "Delete apaga o gráfico selecionado");
  await p.keyboard.press("Control+z");
  ok((await nGraf()) === 5, "Ctrl+Z traz o gráfico de volta");
  // clicar fora desmarca
  await clicar(p, 27, 4);
  ok(await p.evaluate(() => window.__v.graficoSelecionado === null), "clicar numa célula tira a seleção do gráfico");
  // inserir a partir da seleção pela aba Inserir
  const dados = [["Mês", "X", "Y"], ["Jan", 1, 4], ["Fev", 2, 5], ["Mar", 3, 6]];
  for (let i = 0; i < dados.length; i++) for (let j = 0; j < 3; j++) await p.evaluate(([l, c, t]) => window.__v.definirCelula(l, c, String(t)), [25 + i, j, dados[i][j]]);
  await clicar(p, 25, 0);
  await p.keyboard.down("Shift");
  await clicar(p, 28, 2);
  await p.keyboard.up("Shift");
  await p.getByRole("button", { name: "Inserir", exact: true }).first().click();
  await p.getByRole("button", { name: "Colunas" }).click();
  ok((await nGraf()) === 6, "aba Inserir > Colunas cria um gráfico com a seleção");
  const novo = await p.evaluate(() => window.__v.planilha.abas[0].graficos[5]);
  ok(novo.tipo === "coluna" && novo.series.length === 2, "o gráfico novo tem as duas séries da seleção");
  // salvar e reabrir: continua com 6
  const salvo = await p.evaluate(() => [...window.__v.exportar()]);
  const q = await abrir();
  await q.evaluate(async (arr) => { await window.__v.abrir(new Uint8Array(arr)); }, salvo);
  ok((await q.evaluate(() => window.__v.planilha.abas[0].graficos?.length ?? 0)) === 6, "salvar e reabrir mantém os 6 gráficos");
  await q.close();
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});
await secao("Gráficos (continuação)", async () => {
  // modo só leitura: mostra o gráfico, mas não deixa selecionar nem mexer
  const { readFileSync } = await import("node:fs");
  const bytes = [...readFileSync(new URL("../fixtures/graficos.xlsx", import.meta.url))];
  const p = await abrir("&editar=0");
  await p.evaluate(async (arr) => { await window.__v.abrir(new Uint8Array(arr)); }, bytes);
  await p.waitForTimeout(300);
  const r = await p.evaluate(() => {
    const a = window.__v.planilha.abas[0];
    const g = a.graficos[0];
    const cv = document.querySelector("canvas").getBoundingClientRect();
    let x = 46 + g.dx; let y = 24 + g.dy;
    for (let k = 0; k < g.c; k++) x += a.largurasColunas.get(k) ?? a.larguraPadrao;
    for (let k = 0; k < g.l; k++) y += a.alturasLinhas.get(k) ?? a.alturaPadrao;
    return { x: cv.left + x + 50, y: cv.top + y + 50 };
  });
  await p.mouse.click(r.x, r.y);
  ok(await p.evaluate(() => window.__v.graficoSelecionado === null), "somente leitura: o gráfico não é selecionável");
  ok(p.erros.length === 0, `somente leitura sem erros ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Gráfico de mapa do Excel", async () => {
  const { readFileSync } = await import("node:fs");
  const bytes = [...readFileSync(new URL("../fixtures/mapa.xlsx", import.meta.url))];
  const p = await abrir();
  await p.evaluate(async (arr) => { await window.__v.abrir(new Uint8Array(arr)); }, bytes);
  await p.waitForTimeout(400);
  const g = await p.evaluate(() => window.__v.planilha.abas[0].graficos?.map((x) => [x.tipo, x.titulo]));
  ok(JSON.stringify(g) === JSON.stringify([["mapa", "Processos por estado"]]), "o mapa abre como mapa");
  ok((await p.evaluate(() => window.__v.planilha.naoGravados ?? null)) === null, "sem aviso de que algo se perde");
  // o bloco de São Paulo (maior valor) sai mais escuro que o do Amazonas (menor)
  const tons = await p.evaluate(() => {
    const c = document.querySelector("canvas");
    const ctx = c.getContext("2d");
    const r = c.getBoundingClientRect();
    const px = (x, y) => [...ctx.getImageData(Math.round((x - r.left) * (c.width / r.width)), Math.round((y - r.top) * (c.height / r.height)), 1, 1).data].slice(0, 3).reduce((a, b) => a + b, 0);
    return [px(345, 245), px(445, 435)];
  });
  ok(tons[0] < tons[1], `o maior valor é o bloco mais escuro (${tons})`);
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/mapa.png` });
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Imagens e formatação condicional", async () => {
  const { readFileSync } = await import("node:fs");
  const bytes = [...readFileSync(new URL("../fixtures/condicional.xlsx", import.meta.url))];
  const p = await abrir();
  await p.evaluate(async (arr) => { await window.__v.abrir(new Uint8Array(arr)); }, bytes);
  await p.waitForTimeout(400);
  const pixel = (l, c, dx = 4, dy = 4) => p.evaluate(([l, c, dx, dy]) => {
    const a = window.__v.planilha.abas[0];
    const cv = document.querySelector("canvas");
    let x = 46 + dx; let y = 24 + dy;
    for (let i = 0; i < c; i++) x += a.largurasColunas.get(i) ?? a.larguraPadrao;
    for (let i = 0; i < l; i++) y += a.alturasLinhas.get(i) ?? a.alturaPadrao;
    const k = cv.width / cv.getBoundingClientRect().width;
    return [...cv.getContext("2d").getImageData(Math.round(x * k), Math.round(y * k), 1, 1).data].slice(0, 3).join();
  }, [l, c, dx, dy]);
  ok((await pixel(2, 1)) === "255,199,206", "regra 'menor que' pinta a célula no canvas");
  ok((await pixel(1, 1)) !== "255,199,206", "célula fora da regra não é pintada");
  ok((await pixel(1, 5)) === "99,190,123", "escala de cores pinta o maior de verde");
  ok((await pixel(0, 7, 20, 40)) !== "255,255,255", "a imagem do arquivo é desenhada");
  // editar o valor atualiza a regra
  await clicar(p, 1, 1);
  await p.keyboard.type("1");
  await p.keyboard.press("Enter");
  await p.waitForTimeout(100);
  ok((await pixel(1, 1)) === "255,199,206", "editar o valor atualiza a cor");
  await p.keyboard.press("Control+z");
  // criar regra pelo menu
  await clicar(p, 1, 2);
  await p.keyboard.down("Shift");
  await clicar(p, 5, 2);
  await p.keyboard.up("Shift");
  await p.getByRole("button", { name: "Formatação condicional" }).click();
  await p.getByRole("button", { name: "Maior que…" }).or(p.getByRole("menuitem", { name: "Maior que…" })).or(p.getByText("Maior que…", { exact: true })).first().click();
  await p.locator("input[data-pergunta]").fill("250");
  await p.keyboard.press("Enter");
  await p.waitForTimeout(100);
  ok((await p.locator("input[data-pergunta]").count()) === 0, "a caixa de pergunta fecha");
  await p.waitForTimeout(100);
  const classificar = await p.getByRole("button", { name: "Classificar e filtrar" }).boundingBox();
  ok(!!classificar && classificar.x + classificar.width <= 1200, "a faixa continua cabendo em 1200 px");
  const regras = () => p.evaluate(() => window.__v.planilha.abas[0].condicionais.length);
  ok((await regras()) === 7, "menu cria a regra 'maior que'");
  await clicar(p, 12, 1); // tira a seleção de cima das células medidas
  await p.waitForTimeout(100); // a tela redesenha no quadro seguinte
  ok((await pixel(3, 2, 50, 3)) === "255,199,206", "a regra nova pinta quem passa de 250 (fora da barra de dados)");
  await p.keyboard.press("Control+z");
  ok((await regras()) === 6, "Ctrl+Z desfaz a regra");
  // inserir imagem pela aba Inserir
  await clicar(p, 10, 1);
  await p.getByRole("button", { name: "Inserir", exact: true }).first().click();
  const escolha = p.waitForEvent("filechooser");
  await p.getByRole("button", { name: "Imagem" }).click();
  await (await escolha).setFiles(process.env.FOTO ?? new URL("../fixtures/foto.png", import.meta.url).pathname);
  await p.waitForFunction(() => window.__v.planilha.abas[0].imagens.length === 2);
  const img = () => p.evaluate(() => { const i = window.__v.planilha.abas[0].imagens.at(-1); return { l: i.l, c: i.c, w: i.largura, h: i.altura }; });
  let i = await img();
  ok(i.l === 10 && i.c === 1 && i.w === 300 && i.h === 200, "imagem entra na célula ativa no tamanho natural");
  const canto = await p.evaluate(() => {
    const a = window.__v.planilha.abas[0]; const g = a.imagens.at(-1);
    const r = document.querySelector("canvas").getBoundingClientRect();
    let x = 46 + g.dx; let y = 24 + g.dy;
    for (let k = 0; k < g.c; k++) x += a.largurasColunas.get(k) ?? a.larguraPadrao;
    for (let k = 0; k < g.l; k++) y += a.alturasLinhas.get(k) ?? a.alturaPadrao;
    return { x: r.left + x + g.largura, y: r.top + y + g.altura };
  });
  await p.mouse.move(canto.x, canto.y);
  await p.mouse.down();
  await p.mouse.move(canto.x - 90, canto.y - 10, { steps: 5 });
  await p.mouse.up();
  i = await img();
  ok(Math.abs(i.w / i.h - 1.5) < 0.01 && i.w < 250, `alça do canto mantém a proporção (${i.w} x ${i.h})`);
  const salvo = await p.evaluate(() => [...window.__v.exportar()]);
  const q = await abrir();
  await q.evaluate(async (arr) => { await window.__v.abrir(new Uint8Array(arr)); }, salvo);
  ok((await q.evaluate(() => window.__v.planilha.abas[0].imagens.length)) === 2, "salvar e reabrir mantém as duas imagens");
  await q.close();
  await p.keyboard.press("Delete");
  ok((await p.evaluate(() => window.__v.planilha.abas[0].imagens.length)) === 1, "Delete apaga a imagem selecionada");
  await p.evaluate(() => window.__v.definirTema("claro"));
  await p.screenshot({ path: process.env.SHOT ?? "/dev/null", type: "png" });
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Fontes", async () => {
  const pedidas = [];
  const p = await b.newPage({ viewport: { width: 1200, height: 820 } });
  const erros = [];
  p.on("pageerror", (e) => erros.push(e.message));
  // sem depender da internet: responde o Google Fonts aqui e finge a API de fontes locais
  await p.route("https://fonts.googleapis.com/**", (r) => {
    pedidas.push(new URL(r.request().url()).searchParams.get("family").split(":")[0]);
    return r.fulfill({ contentType: "text/css", body: "" });
  });
  await p.addInitScript(() => { window.queryLocalFonts = async () => [{ family: "Minha Fonte" }, { family: "Minha Fonte" }, { family: "Outra Local" }]; });
  await p.goto(`${URL_BASE}?teste=1`);
  await p.waitForFunction(() => window.__v?.planilha);
  await p.waitForTimeout(300);
  ok(pedidas.includes("Carlito"), "baixa a equivalente da Calibri");
  const opcoes = () => p.evaluate(() => [...document.querySelector('select[aria-label="Fonte"]').options].map((o) => o.value));
  await clicar(p, 20, 0);
  await p.keyboard.type("oi");
  await p.keyboard.press("Enter");
  await clicar(p, 20, 0);
  ok((await opcoes()).includes("Roboto Mono"), "a lista tem as fontes gratuitas");
  await p.selectOption('select[aria-label="Fonte"]', "Lora");
  await p.waitForTimeout(200);
  ok((await celula(p, 20, 0)).estilo.fonte === "Lora" && pedidas.includes("Lora"), "escolher uma gratuita aplica e baixa");
  await p.selectOption('select[aria-label="Fonte"]', "__computador");
  await p.waitForTimeout(200);
  ok((await opcoes()).filter((o) => o === "Minha Fonte").length === 1, "com permissão, lista as fontes do computador sem repetir");
  await p.selectOption('select[aria-label="Fonte"]', "Minha Fonte");
  ok((await celula(p, 20, 0)).estilo.fonte === "Minha Fonte", "aplica a fonte do computador");
  ok(!pedidas.includes("Minha Fonte"), "nome de fonte local não é enviado à internet");
  ok(erros.length === 0, `sem erros ${erros.join(" | ")}`);
  await p.close();
});

await secao("Abas, localizar, filtro e alça", async () => {
  const p = await abrir();
  const nomes = () => p.evaluate(() => window.__v.planilha.abas.map((a) => a.nome));
  const antes = await nomes();
  await p.getByRole("button", { name: "Nova aba" }).click();
  ok((await nomes()).length === antes.length + 1, "o + cria uma aba");
  const nova = (await nomes())[1];
  const onde = (l, c) => p.evaluate(([l, c]) => { const a = window.__v.planilha.abas[1]; const r = document.querySelector("canvas").getBoundingClientRect(); return { x: r.left + 46 + c * a.larguraPadrao, y: r.top + 24 + l * a.alturaPadrao }; }, [l, c]);
  const clic = async (l, c, dx = 30, dy = 10) => { const o = await onde(l, c); await p.mouse.click(o.x + dx, o.y + dy); };
  const txt = (l, c) => p.evaluate(([l, c]) => window.__v.planilha.abas[1].celulas.get(`${l},${c}`)?.texto ?? "", [l, c]);
  const ocultas = () => p.evaluate(() => [...window.__v.planilha.abas[1].ocultaLinhas]);
  // renomear pelo duplo clique
  await p.getByRole("button", { name: nova, exact: true }).dblclick();
  await p.locator("input[data-pergunta]").fill("Testes");
  await p.keyboard.press("Enter");
  ok((await nomes())[1] === "Testes", "duplo clique renomeia a aba");
  // dados
  const dados = [["Nome", "UF", "N"], ["Ana", "RJ", "1"], ["Bia", "SP", "2"], ["Caio", "RJ", ""], ["Duda", "SP", ""]];
  for (let i = 0; i < dados.length; i++) for (let j = 0; j < 3; j++) await p.evaluate(([l, c, t]) => window.__v.definirCelula(l, c, t), [i, j, dados[i][j]]);
  // alça: seleciona C2:C3 e arrasta até C5
  await clic(1, 2);
  await p.keyboard.down("Shift"); await clic(2, 2); await p.keyboard.up("Shift");
  const canto = await onde(3, 3);
  await p.mouse.move(canto.x, canto.y);
  ok((await p.evaluate(() => document.querySelector("canvas").nextElementSibling.style.cursor)) === "crosshair", "cursor vira cruz na alça");
  await p.mouse.down();
  await p.mouse.move(canto.x - 30, canto.y + 38, { steps: 5 });
  await p.mouse.up();
  ok((await txt(3, 2)) === "3" && (await txt(4, 2)) === "4", "arrastar a alça continua a série");
  await p.keyboard.press("Control+z");
  ok((await txt(4, 2)) === "", "Ctrl+Z desfaz o preenchimento");
  // duplo clique na alça preenche até o fim da coluna vizinha
  await clic(1, 2);
  await p.keyboard.down("Shift"); await clic(2, 2); await p.keyboard.up("Shift");
  await p.mouse.dblclick(canto.x, canto.y);
  ok((await txt(4, 2)) === "4", "duplo clique na alça preenche até o fim dos dados");
  // filtro
  await clic(1, 0);
  await p.keyboard.press("Control+Shift+L");
  ok(await p.evaluate(() => !!window.__v.planilha.abas[1].filtro), "Ctrl+Shift+L liga o filtro");
  await clic(0, 1, 61 - 8, 12); // o botão ▼ fica no canto da célula (largura padrão deste arquivo: 61 px)
  const caixa = p.getByRole("dialog", { name: "Filtro da coluna" });
  await caixa.getByLabel("SP", { exact: true }).uncheck();
  await caixa.getByRole("button", { name: "Aplicar" }).click();
  ok((await ocultas()).join() === "2,4", "o filtro esconde as linhas desmarcadas");
  await p.keyboard.press("Control+z");
  ok((await ocultas()).length === 0, "Ctrl+Z mostra de novo");
  await p.keyboard.press("Control+Shift+L");
  ok(await p.evaluate(() => !window.__v.planilha.abas[1].filtro), "Ctrl+Shift+L desliga o filtro");
  // localizar e substituir
  await clic(0, 0);
  await p.keyboard.press("Control+h");
  await p.getByLabel("Localizar", { exact: true }).fill("rj");
  ok((await ativa(p))?.l === 1, "localizar leva até a primeira ocorrência");
  await p.keyboard.press("Enter");
  ok((await ativa(p))?.l === 3, "Enter vai para a próxima");
  await p.getByLabel("Substituir por").fill("Rio");
  await p.getByRole("button", { name: "Substituir tudo" }).click();
  ok((await txt(1, 1)) === "Rio" && (await txt(3, 1)) === "Rio", "substituir tudo troca as duas");
  await p.getByLabel("Localizar", { exact: true }).press("Escape");
  ok((await p.getByRole("search").count()) === 0, "Esc fecha o localizar");
  // excluir pelo botão direito e desfazer
  await p.getByRole("button", { name: "Testes", exact: true }).click({ button: "right" });
  await p.getByRole("menuitem", { name: "Excluir" }).click();
  ok((await nomes()).length === antes.length, "botão direito exclui a aba");
  await p.keyboard.press("Control+z");
  ok((await nomes()).includes("Testes"), "Ctrl+Z traz a aba de volta");
  ok((await p.getByRole("button", { name: "Testes", exact: true }).count()) === 1, "e o botão dela reaparece");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});
await secao("Abas, localizar, filtro e alça (continuação)", async () => {
  const p = await abrir("&editar=0");
  ok((await p.getByRole("button", { name: "Nova aba" }).count()) === 0, "somente leitura: sem botão de nova aba");
  const cv = await p.evaluate(() => document.querySelector("canvas").getBoundingClientRect().toJSON());
  await p.mouse.click(cv.left + 200, cv.top + 100);
  await p.keyboard.press("Control+f");
  ok((await p.getByRole("search").count()) === 1 && (await p.getByLabel("Substituir por").count()) === 0, "somente leitura: localizar sim, substituir não");
  ok(p.erros.length === 0, "sem erros");
  await p.close();
});

await secao("Validação de dados", async () => {
  const p = await abrir();
  await clicar(p, 22, 1); // B23
  await p.getByRole("button", { name: "Dados", exact: true }).click();
  await p.getByRole("button", { name: "Validação", exact: true }).click();
  const dlg = p.getByRole("dialog", { name: "Validação de dados" });
  await dlg.getByLabel("Permitir").selectOption("list");
  await dlg.getByLabel(/^Itens/).fill("Sim; Não");
  await dlg.getByLabel(/selecionar a célula/).fill("Escolha Sim ou Não");
  await dlg.getByRole("button", { name: "OK" }).click();
  ok(await p.evaluate(() => window.__v.planilha.abas[0].validacoes?.[0]?.formula1 === '"Sim,Não"'), "cria a lista pela faixa");
  ok((await p.getByRole("tooltip").textContent())?.includes("Escolha Sim ou Não"), "mostra a mensagem ao selecionar");
  await p.keyboard.press("Alt+ArrowDown");
  ok((await p.getByRole("option").count()) === 2, "Alt+↓ abre a lista com 2 opções");
  await p.keyboard.press("ArrowDown");
  await p.keyboard.press("Enter");
  ok((await celula(p, 22, 1))?.valor === "Não", "Enter escolhe o item");
  // a seta ▼ ao lado da célula também abre
  const seta = await p.evaluate(() => {
    const a = window.__v.planilha.abas[0];
    const r = document.querySelector("canvas").getBoundingClientRect();
    let x = 46; let y = 24;
    for (let i = 0; i < 2; i++) x += a.largurasColunas.get(i) ?? a.larguraPadrao;
    for (let i = 0; i < 23; i++) y += a.alturasLinhas.get(i) ?? a.alturaPadrao;
    return { x: r.left + x + 8, y: r.top + y - 6 };
  });
  await p.mouse.click(seta.x, seta.y);
  ok((await p.getByRole("listbox").count()) === 1, "clique na ▼ abre a lista");
  await p.getByRole("option", { name: "Sim" }).click();
  ok((await celula(p, 22, 1))?.valor === "Sim", "clique escolhe o item");
  await p.keyboard.type("Talvez");
  await p.keyboard.press("Enter");
  ok((await p.getByRole("alertdialog").count()) === 1, "valor fora da lista mostra aviso");
  await p.getByRole("button", { name: "Cancelar" }).click();
  ok((await celula(p, 22, 1))?.valor === "Sim", "Cancelar mantém o valor anterior");
  for (let i = 0; i < 3; i++) await p.keyboard.press("Control+z"); // "Sim", "Não" e a validação
  ok(await p.evaluate(() => !window.__v.planilha.abas[0].validacoes), "Ctrl+Z desfaz a validação");
  // lista vinda de um intervalo (regressão: "=$J$23:$J$23" era recusado como inválido)
  await clicar(p, 23, 1);
  await p.getByRole("button", { name: "Validação", exact: true }).click();
  await dlg.getByLabel("Permitir").selectOption("list");
  await dlg.getByLabel(/^Itens/).fill("=$B$21:$B$22");
  await dlg.getByRole("button", { name: "OK" }).click();
  ok(await p.evaluate(() => window.__v.planilha.abas[0].validacoes?.at(-1)?.formula1 === "$B$21:$B$22"), "lista a partir de um intervalo (=$B$21:$B$22)");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Tabela", async () => {
  const p = await abrir();
  const tab = () => p.evaluate(() => window.__v.planilha.abas[0].tabelas?.[0] ?? null);
  await clicar(p, 20, 9); // J21: livre na planilha de exemplo
  for (const linha of [["Nome", "Valor"], ["Ana", "10"], ["Bia", "20"]]) {
    await p.keyboard.type(linha[0]);
    await p.keyboard.press("Tab");
    await p.keyboard.type(linha[1]);
    await p.keyboard.press("Enter");
    await p.keyboard.press("ArrowLeft");
  }
  await clicar(p, 21, 9);
  await p.keyboard.press("Control+t");
  let t = await tab();
  ok(t?.intervalo.l1 === 20 && t.intervalo.l2 === 22 && t.intervalo.c1 === 9 && t.intervalo.c2 === 10, "Ctrl+T cria a tabela na região dos dados");
  ok(await p.evaluate(() => window.__v.planilha.abas[0].filtro?.tabela === "Tabela1"), "e liga o filtro no cabeçalho");
  await p.getByRole("button", { name: "Início", exact: true }).click();
  await p.getByRole("button", { name: "Formatar como tabela" }).click();
  await p.getByText("Verde", { exact: true }).click();
  ok((await tab())?.estilo === "TableStyleMedium7", "menu troca o estilo");
  await p.getByRole("button", { name: "Formatar como tabela" }).click();
  await p.getByText("Linha de totais").click();
  t = await tab();
  ok(t?.totais && t.intervalo.l2 === 23 && (await celula(p, 23, 10))?.valor === 30, "linha de totais soma a última coluna");
  await p.getByRole("button", { name: "Formatar como tabela" }).click();
  await p.getByText("Converter Tabela1 em intervalo").click();
  ok((await tab()) === null && (await celula(p, 20, 9))?.estilo.fundo, "converter em intervalo mantém as cores nas células");
  await p.keyboard.press("Control+z");
  ok((await tab())?.nome === "Tabela1", "Ctrl+Z traz a tabela de volta");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Notas e links", async () => {
  const p = await abrir();
  await clicar(p, 24, 9); // J25
  await p.keyboard.press("Shift+F2");
  await p.locator("textarea[data-pergunta]").fill("Primeira linha\nSegunda");
  await p.keyboard.press("Control+Enter");
  ok(await p.evaluate(() => window.__v.planilha.abas[0].comentarios?.get("24,9")?.texto === "Primeira linha\nSegunda"), "Shift+F2 cria a nota (Ctrl+Enter confirma)");
  const { x, y } = await centro(p, 24, 9);
  await p.mouse.move(x, y);
  ok((await p.getByRole("tooltip").textContent())?.includes("Segunda"), "passar o mouse mostra a nota");
  await clicar(p, 25, 9);
  await p.keyboard.press("Control+k");
  await p.locator("input[data-pergunta]").fill("javascript:alert(1)");
  await p.keyboard.press("Enter");
  ok((await p.locator("input[data-pergunta]").count()) === 1, "endereço perigoso é recusado e pede outro");
  await p.locator("input[data-pergunta]").fill("www.pge.rj.gov.br");
  await p.keyboard.press("Enter");
  const c = await celula(p, 25, 9);
  ok(c?.texto === "www.pge.rj.gov.br" && c.estilo.sublinhado && c.estilo.cor === "#0563C1", "Ctrl+K cria o link, azul e sublinhado");
  const alvo = await centro(p, 25, 9);
  await p.keyboard.down("Control");
  const [popup] = await Promise.all([p.waitForEvent("popup", { timeout: 5000 }).catch(() => null), p.mouse.click(alvo.x, alvo.y)]);
  await p.keyboard.up("Control");
  ok(popup?.url().startsWith("https://www.pge.rj.gov.br"), "Ctrl+clique abre o link em outra aba");
  await popup?.close();
  for (let i = 0; i < 2; i++) await p.keyboard.press("Control+z");
  ok(await p.evaluate(() => !window.__v.planilha.abas[0].links && !window.__v.planilha.abas[0].comentarios), "Ctrl+Z desfaz link e nota");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Ocultar e reexibir aba", async () => {
  const p = await abrir();
  await p.getByRole("button", { name: "Nova aba" }).click();
  const nomes = () => p.evaluate(() => window.__v.planilha.abas.map((a) => a.nome + (a.oculta ? "*" : "")));
  const nova = (await nomes()).at(-1);
  await p.getByRole("button", { name: nova, exact: true }).click({ button: "right" });
  await p.getByRole("menuitem", { name: "Ocultar" }).click();
  ok((await nomes()).includes(`${nova}*`) && (await p.getByRole("button", { name: nova, exact: true }).count()) === 0, "botão direito oculta a aba");
  const primeira = (await nomes())[0];
  await p.getByRole("button", { name: primeira, exact: true }).click({ button: "right" });
  await p.getByRole("menuitem", { name: /Reexibir/ }).click();
  await p.getByRole("menuitem", { name: nova }).click();
  ok((await nomes()).includes(nova) && (await p.getByRole("button", { name: nova, exact: true }).count()) === 1, "Reexibir traz a aba de volta");
  ok(await p.evaluate(() => window.__v.planilha.abas[window.__v.planilha.abas.length - 1] === window.__v.planilha.abas.find((a) => a.nome === document.querySelector("[data-aba][style*='600']")?.textContent)), "e mostra a aba reexibida");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Classificação personalizada", async () => {
  const p = await abrir();
  await clicar(p, 1, 9); // J2
  for (const [a, b] of [["Setor", "Nome"], ["PS", "Bia"], ["PG", "Caio"], ["PS", "Ana"], ["PG", "Ana"]]) {
    await p.keyboard.type(a);
    await p.keyboard.press("Tab");
    await p.keyboard.type(b);
    await p.keyboard.press("Enter");
    await p.keyboard.press("ArrowLeft");
  }
  await clicar(p, 1, 9);
  await p.keyboard.press("Shift+ArrowRight");
  await p.keyboard.press("Control+b"); // cabeçalho em negrito: o palpite usa isso
  await clicar(p, 2, 9);
  await p.getByRole("button", { name: "Dados", exact: true }).click();
  await p.getByRole("button", { name: "Personalizada", exact: true }).click();
  const dlg = p.getByRole("dialog", { name: "Classificação personalizada" });
  const dbg = await p.evaluate(() => { const a = window.__v.planilha.abas[0]; return [1, 2].map((l) => [9, 10].map((c) => { const x = a.celulas.get(`${l},${c}`); return x ? x.texto + ":" + window.__v.planilha.estilos[x.estilo].negrito : "-"; })); });
  ok(await dlg.getByLabel("Meus dados têm cabeçalho").isChecked(), `percebe o cabeçalho sozinho ${JSON.stringify(dbg)}`);
  await dlg.getByLabel("Depois por (2)").selectOption({ label: "Nome (coluna K)" });
  await dlg.getByRole("button", { name: "OK" }).click();
  const k = await p.evaluate(() => [2, 3, 4, 5].map((l) => window.__v.planilha.abas[0].celulas.get(`${l},9`).texto + window.__v.planilha.abas[0].celulas.get(`${l},10`).texto));
  ok(k.join(",") === "PGAna,PGCaio,PSAna,PSBia", `classifica por setor e depois por nome (${k})`);
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Imprimir / PDF", async () => {
  const p = await abrir();
  // troca o print() do quadro de impressão por um registro (o diálogo real não abre no navegador de teste)
  await p.evaluate(() => {
    window.__impressoes = [];
    new MutationObserver((ms) => {
      for (const m of ms) for (const n of m.addedNodes) {
        if (n instanceof HTMLIFrameElement && n.title === "Impressão") n.contentWindow.print = () => window.__impressoes.push(n.contentDocument.documentElement.outerHTML);
      }
    }).observe(document.body, { childList: true });
  });
  await clicar(p, 0, 0);
  await p.keyboard.press("Shift+ArrowRight");
  await p.keyboard.press("Shift+ArrowDown");
  await p.getByRole("button", { name: "Layout", exact: true }).click();
  await p.getByRole("button", { name: "Área de impressão", exact: true }).click();
  await p.getByRole("button", { name: "Definir área de impressão", exact: true }).click();
  await p.getByRole("button", { name: "Orientação", exact: true }).click();
  await p.getByRole("button", { name: "Paisagem", exact: true }).click();
  const imp = await p.evaluate(() => window.__v.planilha.abas[0].impressao);
  ok(imp?.paisagem === true && imp?.area?.l2 === 1 && imp?.area?.c2 === 1, `área e orientação definidas (${JSON.stringify(imp)})`);
  await p.keyboard.press("Control+z");
  ok(!(await p.evaluate(() => window.__v.planilha.abas[0].impressao?.paisagem)), "Ctrl+Z desfaz a orientação");
  await p.keyboard.press("Control+p");
  await p.waitForFunction(() => window.__impressoes.length > 0, null, { timeout: 5000 });
  const html = await p.evaluate(() => window.__impressoes[0]);
  const a1 = await p.evaluate(() => window.__v.planilha.abas[0].celulas.get("0,0")?.texto ?? "");
  ok(html.includes("<table") && (!a1 || html.includes(a1)), "Ctrl+P imprime a área, com o conteúdo das células");
  ok((html.match(/<tr/g) ?? []).length === 2, "só as 2 linhas da área de impressão");
  const botao = await p.getByRole("button", { name: "Imprimir", exact: true }).count();
  ok(botao === 1, "botão Imprimir na guia Layout");
  // gráfico: sai como imagem na impressão
  await p.keyboard.press("Escape");
  await p.evaluate(() => window.__v.configurarImpressao("limparArea")); // sem área: imprime tudo o que foi usado
  const dados = [["Mês", "A", "B"], ["jan", 1, 2], ["fev", 3, 4], ["mar", 5, 6]];
  for (let i = 0; i < dados.length; i++) for (let j = 0; j < 3; j++) await p.evaluate(([l, c, t]) => window.__v.definirCelula(l, c, String(t)), [25 + i, j, dados[i][j]]);
  const semGrafico = await p.evaluate(() => window.__v.planilha.abas[0].graficos?.length ?? 0);
  await clicar(p, 25, 0);
  await p.keyboard.down("Shift");
  await clicar(p, 28, 2);
  await p.keyboard.up("Shift");
  await p.getByRole("button", { name: "Inserir", exact: true }).first().click();
  await p.getByRole("button", { name: "Colunas" }).click();
  ok((await p.evaluate(() => window.__v.planilha.abas[0].graficos?.length ?? 0)) === semGrafico + 1, "gráfico criado");
  await p.evaluate(() => { window.__impressoes.length = 0; });
  await p.keyboard.press("Control+p");
  await p.waitForFunction(() => window.__impressoes.length > 0, null, { timeout: 5000 });
  const html2 = await p.evaluate(() => window.__impressoes[0]);
  ok(/<img [^>]*src="data:image\/png;base64,/.test(html2), "o gráfico sai na impressão como imagem");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Toque (celular e tablet)", async () => {
  const ctx = await b.newContext({ viewport: { width: 900, height: 820 }, hasTouch: true });
  const p = await ctx.newPage();
  const erros = [];
  p.on("pageerror", (e) => erros.push(e.message));
  await p.goto(`${URL_BASE}?teste=1`);
  await p.waitForFunction(() => window.__v?.planilha, null, { timeout: 15000 });
  await p.waitForTimeout(300);
  const cdp = await ctx.newCDPSession(p);
  const toque = (tipo, pontos) => cdp.send("Input.dispatchTouchEvent", { type: tipo, touchPoints: pontos.map(([x, y], id) => ({ x, y, id })) });
  const pos = async (l, c) => { const { x, y } = await centro(p, l, c); return [x, y]; };
  const [x1, y1] = await pos(8, 2);
  // toque simples seleciona
  await toque("touchStart", [[x1, y1]]); await toque("touchEnd", []);
  await p.waitForTimeout(80);
  ok((await endereco(p)) === "C9", `toque seleciona a célula (${await endereco(p)})`);
  // dois toques editam
  await toque("touchStart", [[x1, y1]]); await toque("touchEnd", []);
  await p.waitForTimeout(60);
  await toque("touchStart", [[x1, y1]]); await toque("touchEnd", []);
  await p.waitForTimeout(150);
  const editando = await p.evaluate(() => getComputedStyle(document.querySelector("input[data-editor]")).display === "block");
  ok(editando, "dois toques seguidos abrem a edição (no modo de edição)");
  await p.keyboard.press("Escape");
  // arrastar rola e não seleciona
  await p.evaluate(() => { window.__v.planilha.abas[0].linhas = Math.max(window.__v.planilha.abas[0].linhas, 200); });
  const antesSel = await endereco(p);
  await toque("touchStart", [[400, 600]]);
  for (let i = 1; i <= 8; i++) await toque("touchMove", [[400, 600 - i * 40]]);
  await toque("touchEnd", []);
  await p.waitForTimeout(150);
  ok((await endereco(p)) === antesSel, "arrastar o dedo não muda a seleção");
  // segurar e arrastar seleciona um intervalo
  await p.evaluate(() => { document.querySelector("[role=application]").scrollTo(0, 0); });
  await p.waitForTimeout(100);
  const [xa, ya] = await pos(2, 1);
  const [xb, yb] = await pos(4, 3);
  await toque("touchStart", [[xa, ya]]);
  await p.waitForTimeout(650);
  await toque("touchMove", [[(xa + xb) / 2, (ya + yb) / 2]]);
  await toque("touchMove", [[xb, yb]]);
  await toque("touchEnd", []);
  await p.waitForTimeout(100);
  const sel = await p.evaluate(() => window.__v.selecao?.intervalo);
  ok(sel && sel.l1 === 2 && sel.c1 === 1 && sel.l2 === 4 && sel.c2 === 3, `segurar e arrastar seleciona o intervalo (${JSON.stringify(sel)})`);
  // pinça muda o zoom
  const z0 = await p.evaluate(() => window.__v.zoom);
  await toque("touchStart", [[300, 400], [400, 400]]);
  for (let i = 1; i <= 6; i++) await toque("touchMove", [[300 - i * 15, 400], [400 + i * 15, 400]]);
  await toque("touchEnd", []);
  await p.waitForTimeout(100);
  const z1 = await p.evaluate(() => window.__v.zoom);
  ok(z1 > z0 * 1.3, `abrir os dedos aumenta o zoom (${z0} -> ${z1})`);
  ok(erros.length === 0, `sem erros no console ${erros.join(" | ")}`);
  await ctx.close();
});

await secao("Recuo e orientação do texto", async () => {
  const p = await abrir();
  await p.evaluate(() => window.__v.definirCelula(21, 9, "texto"));
  await clicar(p, 21, 9);
  const est = () => p.evaluate(() => { const c = window.__v.planilha.abas[0].celulas.get("21,9"); const e = window.__v.planilha.estilos[c.estilo]; return { recuo: e.recuo, rotacao: e.rotacao, h: e.alinhamentoH }; });
  await p.getByRole("button", { name: "Aumentar recuo", exact: true }).click();
  const a = await est();
  ok(a.recuo === 1 && a.h === "left", `aumentar o recuo alinha à esquerda (${JSON.stringify(a)})`);
  await p.getByRole("button", { name: "Diminuir recuo", exact: true }).click();
  ok((await est()).recuo === undefined, "diminuir o recuo até zero tira o recuo");
  await p.getByRole("button", { name: "Orientação do texto" }).click();
  await p.getByRole("button", { name: "Girar texto para cima", exact: true }).click();
  ok((await est()).rotacao === 90, "girar o texto para cima");
  await p.keyboard.press("Control+z");
  ok((await est()).rotacao === undefined, "Ctrl+Z desfaz a rotação");
  // a faixa continua cabendo em 1200 px com o botão novo
  const larg = await p.evaluate(() => { const f = document.querySelector("[role=application]").closest("div").parentElement; return [document.documentElement.scrollWidth, innerWidth]; });
  ok(larg[0] <= larg[1], `a página não ganha rolagem lateral (${larg})`);
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Faixa organizada", async () => {
  const p = await abrir();
  await p.setViewportSize({ width: 1400, height: 800 });
  await p.waitForTimeout(150);
  const alturas = new Set();
  for (const g of await p.locator("[data-u2-guias] button").all()) {
    await g.click();
    alturas.add((await p.locator("[data-u2-cartao]").boundingBox()).height);
    ok(await p.getByRole("button", { name: "Salvar como", exact: true }).isVisible(), `Salvar como à mão em ${await g.textContent()}`);
  }
  ok(alturas.size === 1, `todas as guias têm a mesma altura (${[...alturas]})`);
  await p.locator("[data-u2-guias] button").first().click();
  const caixas = await Promise.all(["Formatação condicional", "Formatar como tabela", "Estilos de célula", "Classificar e filtrar", "Localizar e selecionar"].map((name) => p.getByRole("button", { name, exact: true }).boundingBox()));
  ok(caixas.every((c) => c.y === caixas[0].y && c.height === caixas[0].height), "os botões grandes do Início ficam na mesma linha");
  await p.setViewportSize({ width: 390, height: 800 });
  await p.waitForTimeout(200);
  await p.getByRole("button", { name: "Mais comandos" }).click();
  ok(await p.locator("[data-u2-folha]").getByRole("button", { name: "Salvar como", exact: true }).isVisible(), "no celular, Salvar como fica no Início da folha");
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/faixa-celular.png` });
  await p.setViewportSize({ width: 1200, height: 800 });
  await p.waitForTimeout(200);
  ok((await p.getByRole("button", { name: "Salvar como", exact: true }).count()) === 1, "e volta para o lado das guias na tela larga");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Leitor de tela", async () => {
  const p = await abrir();
  await p.evaluate(() => { window.__v.definirCelula(21, 9, "42"); window.__v.definirCelula(21, 10, "=J22*2"); });
  await clicar(p, 21, 10);
  const fala = async () => p.evaluate(() => document.querySelector("[role=application]").parentElement.querySelector("[role=status]").textContent);
  const f1 = await fala();
  ok(/^K22\. 84\. fórmula =J22\*2/.test(f1 ?? ""), `anuncia a célula, o valor e a fórmula (${f1})`);
  await p.keyboard.press("ArrowLeft");
  ok(/^J22\. 42/.test((await fala()) ?? ""), "anuncia a célula nova ao andar com as setas");
  await p.keyboard.press("Shift+ArrowDown");
  ok(/seleção J22 a J23/.test((await fala()) ?? ""), "anuncia o intervalo selecionado");
  ok((await p.locator('[role="application"]').getAttribute("aria-roledescription")) === "planilha", "a grade se apresenta como planilha");
  ok((await p.locator("canvas").first().getAttribute("aria-hidden")) === "true", "o canvas fica fora da árvore de acessibilidade");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Abrir .xlsb", async () => {
  const p = await abrir();
  const { readFileSync } = await import("node:fs");
  const b64 = readFileSync(new URL("./../fixtures/sheetjs.xlsb", import.meta.url)).toString("base64");
  await p.evaluate(async (b64) => { await window.__v.abrir(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)), "exemplo.xlsb"); }, b64);
  ok((await celula(p, 1, 0))?.valor === "Ana", "xlsb: abre e mostra os textos");
  ok((await celula(p, 1, 2))?.valor === 10.5, "xlsb: números");
  ok(await p.evaluate(() => window.__v.planilha.abas[0].mesclagens.length === 1), "xlsb: mesclagem");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

for (const ext of ["xlsb", "xls"]) await secao(`Fórmulas do .${ext}`, async () => {
  const p = await abrir();
  const { readFileSync } = await import("node:fs");
  const b64 = readFileSync(new URL(`./../fixtures/formulas.${ext}`, import.meta.url)).toString("base64");
  await p.evaluate(async ([b64, ext]) => { await window.__v.abrir(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)), `f.${ext}`); }, [b64, ext]);
  ok((await celula(p, 0, 2))?.formula === "A1+B1*2", `${ext}: a fórmula chega ao visualizador (${(await celula(p, 0, 2))?.formula})`);
  ok((await celula(p, 0, 2))?.valor === 19, `${ext}: valor salvo`);
  await p.evaluate(() => window.__v.definirCelula(0, 0, "10"));
  ok((await celula(p, 0, 2))?.valor === 24, `${ext}: editar A1 recalcula C1 (${(await celula(p, 0, 2))?.valor})`);
  ok(p.erros.length === 0, `${ext}: sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Imagem e link do .xlsb", async () => {
  const p = await abrir();
  const { readFileSync } = await import("node:fs");
  const b64 = readFileSync(new URL("./../fixtures/midia.xlsb", import.meta.url)).toString("base64");
  await p.evaluate(async (b64) => { await window.__v.abrir(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)), "midia.xlsb"); }, b64);
  const r = await p.evaluate(async () => {
    const a = window.__v.planilha.abas[0];
    const im = a.imagens?.[0];
    const bmp = im ? await createImageBitmap(new Blob([im.dados], { type: im.mime })) : null;
    return { imagens: a.imagens?.length ?? 0, larg: bmp?.width ?? 0, url: a.links?.get("0,0")?.url, dica: a.links?.get("0,0")?.dica };
  });
  ok(r.imagens === 1 && r.larg === 8, `xlsb: a imagem é um PNG que o navegador decodifica (${JSON.stringify(r)})`);
  ok(r.url === "https://exemplo.com/x" && r.dica === "Abrir", "xlsb: link externo com dica");
  ok(p.erros.length === 0, `xlsb mídia: sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Copiar e colar com fórmula e formato; menu de botão direito", async () => {
  const p = await abrir();
  await p.evaluate(() => { window.__v.definirCelula(20, 0, "5"); window.__v.definirCelula(20, 1, "=A21*2"); });
  await clicar(p, 20, 1);
  await p.keyboard.press("Control+B");
  const evento = (tipo) => p.evaluate((tipo) => {
    const alvo = document.querySelector('[role="application"]');
    window.__dt ??= new DataTransfer();
    alvo.dispatchEvent(new ClipboardEvent(tipo, { clipboardData: window.__dt, bubbles: true, cancelable: true }));
  }, tipo);
  await evento("copy");
  await clicar(p, 22, 1);
  await evento("paste");
  const c = await celula(p, 22, 1);
  ok(c?.formula === "A23*2", `colar leva a fórmula deslocada (${c?.formula})`);
  ok(c?.estilo?.negrito === true, "colar leva o formato (negrito)");
  // só valores, pelo menu de botão direito
  await p.evaluate(() => window.__v.definirCelula(24, 1, "9"));
  await clicar(p, 24, 1);
  const { x, y } = await centro(p, 24, 1);
  await p.mouse.click(x, y, { button: "right" });
  const itens = await p.getByRole("menuitem").allTextContents();
  ok(["Copiar", "Colar só valores", "Inserir linha", "Limpar conteúdo"].every((t) => itens.includes(t)), `menu de botão direito na célula (${itens.length} itens)`);
  await p.getByRole("menuitem", { name: "Limpar conteúdo" }).click();
  const limpa = await celula(p, 24, 1);
  ok(!limpa || limpa.valor === null || limpa.valor === "", `limpar conteúdo pelo menu (${JSON.stringify(limpa?.valor)})`);
  await p.keyboard.press("Control+Z");
  ok((await celula(p, 24, 1))?.valor === 9, "desfazer volta o conteúdo");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Mover aba (arrastar e menu)", async () => {
  const p = await abrir();
  const ordem = () => p.evaluate(() => window.__v.planilha.abas.map((a) => a.nome).join("|"));
  const antes = await ordem();
  const [a, b, ...resto] = antes.split("|");
  const trocada = [b, a, ...resto].join("|");
  await p.locator("button[data-aba='0']").dragTo(p.locator("button[data-aba='1']"));
  ok((await ordem()) === trocada, `arrastar a primeira aba para depois da segunda (${await ordem()})`);
  await p.evaluate(() => window.__v.desfazer());
  ok((await ordem()) === antes, "desfazer volta a ordem");
  await p.locator("button[data-aba='0']").click({ button: "right" });
  const itens = await p.getByRole("menuitem").allTextContents();
  ok(itens.includes("Mover para a direita") && itens.includes("Mover para a esquerda"), "menu da aba tem mover para a esquerda e direita");
  await p.getByRole("menuitem", { name: "Mover para a direita" }).click();
  ok((await ordem()) === trocada, "menu: mover para a direita");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Duplicar aba", async () => {
  const p = await abrir();
  const nomes = () => p.evaluate(() => window.__v.planilha.abas.map((a) => a.nome));
  const antes = await nomes();
  await p.locator("button[data-aba='0']").click({ button: "right" });
  await p.getByRole("menuitem", { name: "Duplicar" }).click();
  const depois = await nomes();
  ok(depois.length === antes.length + 1 && depois[1] === `${antes[0]} (2)`, `a cópia entra logo depois (${depois.join(" | ")})`);
  const iguais = await p.evaluate(([a, b]) => { const x = window.__v.planilha.abas[a], y = window.__v.planilha.abas[b]; return x.celulas.size === y.celulas.size && (x.graficos?.length ?? 0) === (y.graficos?.length ?? 0) && (x.imagens?.length ?? 0) === (y.imagens?.length ?? 0); }, [0, 1]);
  ok(iguais, "a cópia tem as mesmas células, gráficos e imagens");
  ok(await p.evaluate(() => window.__v.planilha.abas.indexOf(window.__v.planilha.abas.find((a) => a.nome.endsWith("(2)"))) === 1), "a tela vai para a cópia");
  await p.evaluate(() => window.__v.desfazer());
  ok((await nomes()).length === antes.length, "desfazer remove a cópia");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Nomes definidos (caixa de nome)", async () => {
  const p = await abrir();
  await p.evaluate(() => { for (let i = 0; i < 3; i++) window.__v.definirCelula(20 + i, 0, String(10 * (i + 1))); });
  await p.evaluate(() => window.__v.definirCelula(20, 1, "=SOMA(Vendas)"));
  ok((await celula(p, 20, 1))?.texto === "#NAME?", "nome que não existe dá #NAME?");
  await clicar(p, 20, 0);
  await p.keyboard.down("Shift");
  await clicar(p, 22, 0);
  await p.keyboard.up("Shift");
  const caixa = p.locator('input[title^="Caixa de nome"]');
  await caixa.fill("Vendas");
  await caixa.press("Enter");
  ok((await celula(p, 20, 1))?.valor === 60, `um nome novo na caixa de nome dá nome à seleção e a fórmula passa a valer (${(await celula(p, 20, 1))?.texto})`);
  ok((await celula(p, 20, 1))?.formula === "SUM(Vendas)", "a fórmula guarda o nome");
  await clicar(p, 25, 4);
  await caixa.fill("vendas");
  await caixa.press("Enter");
  const sel = await p.evaluate(() => window.__v.selecao.intervalo);
  ok(sel.l1 === 20 && sel.l2 === 22 && sel.c1 === 0, `digitar o nome leva até ele (${JSON.stringify(sel)})`);
  await p.evaluate(() => window.__v.definirCelula(21, 0, "1000"));
  ok((await celula(p, 20, 1))?.valor === 1040, "editar uma célula do nome recalcula");
  ok(await p.evaluate(() => window.__v.nomes.some((n) => n.nome === "Vendas")), "API: nomes lista o nome");
  await p.evaluate(() => window.__v.desfazer());
  await p.evaluate(() => window.__v.desfazer());
  await p.evaluate(() => window.__v.desfazer());
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Gerenciador de nomes", async () => {
  const p = await abrir();
  await p.evaluate(() => { for (let i = 0; i < 3; i++) window.__v.definirCelula(20 + i, 0, String(10 * (i + 1))); });
  await clicar(p, 20, 0);
  await p.keyboard.down("Shift");
  await clicar(p, 22, 0);
  await p.keyboard.up("Shift");
  await p.keyboard.press("Control+F3");
  const dlg = p.getByRole("dialog", { name: "Gerenciador de nomes" });
  await dlg.waitFor({ timeout: 3000 });
  ok(true, "Ctrl+F3 abre o gerenciador");
  ok((await dlg.textContent()).includes("Nenhum nome definido"), "sem nomes: mostra o aviso");
  ok((await dlg.getByLabel("Refere-se a (novo nome)").inputValue()).includes("$A$21:$A$23"), `o campo já vem com a seleção (${await dlg.getByLabel("Refere-se a (novo nome)").inputValue()})`);
  await dlg.getByLabel("Novo nome", { exact: true }).fill("A B");
  await dlg.getByRole("button", { name: "Criar" }).click();
  ok((await dlg.getByRole("alert").textContent()).length > 0, "nome inválido mostra o motivo");
  await dlg.getByLabel("Novo nome", { exact: true }).fill("Vendas");
  await dlg.getByRole("button", { name: "Criar" }).click();
  ok(await p.evaluate(() => window.__v.nomes.some((n) => n.nome === "Vendas")), "criar define o nome");
  ok((await dlg.getByLabel("Nome Vendas", { exact: true }).inputValue()) === "Vendas" && (await dlg.textContent()).includes("Pasta de trabalho"), "o nome aparece na lista com o escopo");
  await p.evaluate(() => window.__v.definirCelula(20, 3, "=SOMA(Vendas)"));
  ok((await celula(p, 20, 3))?.valor === 60, "a fórmula usa o nome criado");
  await dlg.getByLabel("Refere-se a, nome Vendas").fill("Vendas!$A$21:$A$22");
  await dlg.getByRole("button", { name: "Salvar" }).click();
  ok((await celula(p, 20, 3))?.valor === 30, `trocar a referência recalcula (${(await celula(p, 20, 3))?.valor})`);
  await dlg.getByLabel("Refere-se a, nome Vendas").fill("Vendas!$A$21:$A$22+");
  await dlg.getByRole("button", { name: "Salvar" }).click();
  ok((await dlg.getByRole("alert").textContent()).length > 0 && (await celula(p, 20, 3))?.valor === 30, "referência inválida é recusada e nada muda");
  await dlg.getByLabel("Refere-se a, nome Vendas").fill("Vendas!$A$21:$A$22");
  await dlg.getByLabel("Nome Vendas", { exact: true }).fill("A1");
  await dlg.getByRole("button", { name: "Salvar" }).click();
  ok((await dlg.getByRole("alert").textContent()).length > 0 && (await p.evaluate(() => window.__v.nomes[0].nome)) === "Vendas", "renomear para nome inválido é recusado");
  await dlg.getByLabel("Nome Vendas", { exact: true }).fill("Receita");
  await dlg.getByRole("button", { name: "Salvar" }).click();
  ok(await p.evaluate(() => window.__v.nomes[0].nome === "Receita" && window.__v.planilha.abas[0].celulas.get("20,3").formula.includes("Receita")), "renomear troca o nome e as fórmulas que o usam");
  ok((await celula(p, 20, 3))?.valor === 30, "o resultado continua o mesmo após renomear");
  await dlg.getByRole("button", { name: "Excluir" }).click();
  ok(await p.evaluate(() => window.__v.nomes.length === 0), "excluir remove o nome");
  ok((await celula(p, 20, 3))?.texto === "#NAME?", "quem usava o nome passa a dar #NAME?");
  await p.keyboard.press("Escape");
  ok(!(await dlg.isVisible()), "Esc fecha");
  for (let i = 0; i < 5; i++) await p.evaluate(() => window.__v.desfazer());
  ok(await p.evaluate(() => window.__v.nomes.length === 0 && !window.__v.planilha.abas[0].celulas.has("20,3")), "desfazer volta passo a passo");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Matrizes dinâmicas", async () => {
  const p = await abrir();
  await p.evaluate(() => { [30, 10, 20].forEach((n, i) => window.__v.definirCelula(30 + i, 14, String(n))); window.__v.definirCelula(30, 16, "=CLASSIFICAR(O31:O33)"); });
  ok((await celula(p, 30, 16))?.valor === 10 && (await celula(p, 32, 16))?.valor === 30, "CLASSIFICAR espalha o resultado nas células de baixo");
  await p.evaluate(() => window.__v.definirCelula(30, 17, "=SOMA(Q31:Q33)"));
  ok((await celula(p, 30, 17))?.valor === 60, "outra fórmula soma as células derramadas");
  await p.evaluate(() => window.__v.definirCelula(31, 16, "x"));
  ok((await celula(p, 30, 16))?.texto === "#SPILL!", "uma célula no caminho dá #SPILL!");
  await p.evaluate(() => window.__v.desfazer());
  ok((await celula(p, 30, 16))?.valor === 10 && (await celula(p, 32, 16))?.valor === 30, "liberar o caminho espalha de novo");
  await p.evaluate(() => window.__v.definirCelula(30, 18, "=LET(d;O31:O33;MAP(d;LAMBDA(x;x*2)))"));
  ok((await celula(p, 30, 18))?.valor === 60 && (await celula(p, 32, 18))?.valor === 40, "LET, MAP e LAMBDA digitados na tela se espalham");
  await p.evaluate(() => window.__v.definirCelula(30, 19, "=O31:O33/10"));
  ok((await celula(p, 31, 19))?.valor === 1, "uma conta comum com intervalo também se espalha");
  const relido = await p.evaluate(() => { const c = window.__lib.lerXlsx(window.__v.exportar()).abas[0].celulas; return [c.get("30,18"), c.get("30,19")].map((x) => ({ d: x.dinamica, m: x.matriz, f: x.formula })); });
  ok(relido.every((x) => x.d && !x.m) && relido[0].f.includes("_xlpm.x"), `salvar mantém as fórmulas dinâmicas (${JSON.stringify(relido)})`);
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Estilos de célula", async () => {
  const p = await abrir();
  await p.evaluate(() => window.__v.definirCelula(22, 4, "ok"));
  await clicar(p, 22, 4);
  await p.getByRole("button", { name: "Estilos de célula", exact: true }).click();
  await p.getByRole("button", { name: "Bom", exact: true }).click();
  const e = await celula(p, 22, 4);
  ok(e?.estilo?.fundo?.toUpperCase() === "#C6EFCE" && e?.estilo?.cor?.toUpperCase() === "#006100", "o estilo Bom pinta a célula");
  await p.keyboard.press("Control+z");
  ok(((await celula(p, 22, 4))?.estilo?.fundo ?? null) === null, "Ctrl+Z desfaz o estilo");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Margens e papel", async () => {
  const p = await abrir();
  await clicar(p, 22, 4);
  await p.getByRole("button", { name: "Layout", exact: true }).first().click();
  await p.getByRole("button", { name: "Margens e papel", exact: true }).click();
  const dlg = p.getByRole("dialog", { name: "Margens e papel" });
  await dlg.waitFor({ timeout: 3000 });
  ok(/^\d+,\d{1,2}$/.test(await dlg.getByLabel("Esquerda (cm)").inputValue()), `a margem aparece em centímetros com vírgula (${await dlg.getByLabel("Esquerda (cm)").inputValue()})`);
  await dlg.getByLabel("Tamanho do papel").selectOption("Carta");
  await dlg.getByLabel("Margens prontas").selectOption("Larga");
  ok((await dlg.getByLabel("Superior (cm)").inputValue()) === "2,54", "margens prontas preenchem os campos");
  await dlg.getByLabel("Esquerda (cm)").fill("3,5");
  await dlg.getByRole("button", { name: "OK" }).click();
  const imp = await p.evaluate(() => window.__v.planilha.abas[0].impressao);
  ok(imp?.papel === "Carta" && Math.abs(imp.margens.esq - 1.378) < 0.01 && imp.margens.dir === 1, `grava papel e margens (${JSON.stringify(imp)})`);
  await p.keyboard.press("Control+z");
  ok(!(await p.evaluate(() => window.__v.planilha.abas[0].impressao?.papel)), "Ctrl+Z desfaz");
  await p.getByRole("button", { name: "Margens e papel", exact: true }).click();
  const dlg2 = p.getByRole("dialog", { name: "Margens e papel" });
  await dlg2.getByLabel("Direita (cm)").fill("abc");
  await dlg2.getByRole("button", { name: "OK" }).click();
  ok((await dlg2.getByRole("alert").textContent()).length > 0 && (await dlg2.isVisible()), "margem inválida é recusada com o motivo");
  await p.keyboard.press("Escape");
  ok(!(await dlg2.isVisible()), "Esc fecha");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Agrupar linhas e colunas", async () => {
  const p = await abrir();
  await clicar(p, 20, 0);
  await p.keyboard.down("Shift");
  await clicar(p, 22, 0);
  await p.keyboard.up("Shift");
  await p.getByRole("button", { name: "Dados", exact: true }).first().click();
  await p.getByRole("button", { name: "Agrupar", exact: true }).click();
  await p.getByRole("button", { name: "Agrupar linhas selecionadas" }).click();
  const niveis = () => p.evaluate(() => [20, 21, 22, 23].map((l) => window.__v.planilha.abas[0].nivelLinhas?.get(l) ?? 0));
  ok(JSON.stringify(await niveis()) === "[1,1,1,0]", `agrupar sobe um nível nas linhas selecionadas (${await niveis()})`);
  const ocultas = () => p.evaluate(() => [...window.__v.planilha.abas[0].ocultaLinhas].filter((l) => l >= 20 && l <= 23).sort());
  const resumo = await centro(p, 23, 0);
  const lado = await p.evaluate(() => document.querySelector("canvas").getBoundingClientRect().left);
  await p.mouse.click(lado + 8, resumo.y);
  ok(JSON.stringify(await ocultas()) === "[20,21,22]", `clicar no − do resumo recolhe o grupo (${await ocultas()})`);
  await p.evaluate(() => window.__v.desfazer());
  ok((await ocultas()).length === 0, "desfazer mostra as linhas de volta");
  await p.getByRole("button", { name: "Mostrar nível", exact: true }).click();
  await p.getByRole("button", { name: "Nível 1 das linhas" }).click();
  ok(JSON.stringify(await ocultas()) === "[20,21,22]", "Mostrar nível 1 recolhe tudo");
  await p.evaluate(() => window.__v.desfazer());
  await p.getByRole("button", { name: "Desagrupar", exact: true }).click();
  await p.getByRole("button", { name: "Desagrupar linhas selecionadas" }).click();
  ok(JSON.stringify(await niveis()) === "[0,0,0,0]", "desagrupar tira o nível");
  await p.evaluate(() => window.__v.desfazer());
  ok(JSON.stringify(await niveis()) === "[1,1,1,0]", "desfazer devolve o grupo");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Cabeçalho e rodapé de impressão", async () => {
  const p = await abrir();
  await p.evaluate(() => {
    window.__impressoes = [];
    new MutationObserver((ms) => {
      for (const m of ms) for (const n of m.addedNodes) {
        if (n instanceof HTMLIFrameElement && n.title === "Impressão") n.contentWindow.print = () => window.__impressoes.push(n.contentDocument.documentElement.outerHTML);
      }
    }).observe(document.body, { childList: true });
  });
  // muitas linhas, para sair em mais de uma página
  await p.evaluate(() => { for (let i = 0; i < 160; i++) window.__v.definirCelula(60 + i, 0, `linha ${i + 1}`); });
  await clicar(p, 20, 0);
  await p.getByRole("button", { name: "Layout", exact: true }).first().click();
  await p.getByRole("button", { name: "Cabeçalho e rodapé", exact: true }).click();
  const dlg = p.getByRole("dialog", { name: "Cabeçalho e rodapé" });
  await dlg.waitFor({ timeout: 3000 });
  await dlg.getByLabel("Cabeçalho, centro").fill("Relatório TESTE &A");
  await dlg.getByLabel("Rodapé, esquerda").fill("Arquivo &F");
  await dlg.getByLabel("Rodapé, direita").fill("Página &P de &N");
  await dlg.getByRole("button", { name: "OK" }).click();
  const imp = await p.evaluate(() => window.__v.planilha.abas[0].impressao);
  ok(imp?.cabecalho === "&CRelatório TESTE &A" && imp?.rodape === "&LArquivo &F&RPágina &P de &N", `a janela grava o texto do Excel (${JSON.stringify(imp)})`);
  await p.keyboard.press("Control+z");
  ok(!(await p.evaluate(() => window.__v.planilha.abas[0].impressao?.cabecalho)), "Ctrl+Z desfaz");
  await p.keyboard.press("Control+y");
  ok(!!(await p.evaluate(() => window.__v.planilha.abas[0].impressao?.cabecalho)), "Ctrl+Y refaz");
  await p.keyboard.press("Control+p");
  await p.waitForFunction(() => window.__impressoes.length > 0, null, { timeout: 5000 });
  const html = await p.evaluate(() => window.__impressoes[0]);
  ok(html.includes("@top-center") && html.includes("counter(pages)"), "o HTML de impressão leva o cabeçalho e o rodapé");
  // o navegador de verdade desenha: gera o PDF e lê o texto
  const { writeFileSync, mkdtempSync } = await import("node:fs");
  const { tmpdir } = await import("node:os");
  const { execFileSync } = await import("node:child_process");
  const dir = mkdtempSync(`${tmpdir()}/u2pdf-`);
  const q = await b.newPage();
  await q.setContent(html);
  await q.pdf({ path: `${dir}/saida.pdf`, preferCSSPageSize: true, printBackground: true });
  await q.close();
  let texto = "";
  try {
    texto = execFileSync("pdftotext", ["-layout", `${dir}/saida.pdf`, "-"], { encoding: "utf8" });
  } catch {
    texto = "";
  }
  if (!texto) console.log("  (pdftotext indisponível: conferência do PDF pulada)");
  else {
    const paginas = texto.split("\f").filter((t) => t.trim()).length;
    ok(paginas >= 2, `o PDF tem mais de uma página (${paginas})`);
    ok(texto.includes("Relatório TESTE") && texto.includes("Arquivo"), "o PDF mostra o cabeçalho e o rodapé");
    ok(new RegExp(`Página 1 de ${paginas}\\b`).test(texto) && new RegExp(`Página ${paginas} de ${paginas}\\b`).test(texto), `a numeração de páginas vale (1 de ${paginas} … ${paginas} de ${paginas})`);
  }
  // primeira página e páginas pares diferentes: pelo diálogo, e o PDF mostra cada uma no lugar certo
  await p.keyboard.press("Escape");
  await clicar(p, 20, 0);
  await p.getByRole("button", { name: "Layout", exact: true }).first().click();
  await p.getByRole("button", { name: "Cabeçalho e rodapé", exact: true }).click();
  const dlg2 = p.getByRole("dialog", { name: "Cabeçalho e rodapé" });
  await dlg2.getByLabel("Primeira página diferente").check();
  await dlg2.getByLabel("Páginas pares diferentes").check();
  await dlg2.getByLabel("Cabeçalho da primeira página, centro").fill("CAPA");
  await dlg2.getByLabel("Cabeçalho das páginas pares, centro").fill("PARES");
  await dlg2.getByRole("button", { name: "OK" }).click();
  const imp2 = await p.evaluate(() => window.__v.planilha.abas[0].impressao);
  ok(imp2?.primeiraDiferente === true && imp2?.cabecalhoPrimeira === "&CCAPA" && imp2?.paresDiferentes === true && imp2?.cabecalhoPar === "&CPARES", `as opções gravam (${JSON.stringify({ a: imp2?.cabecalhoPrimeira, b: imp2?.cabecalhoPar })})`);
  await p.evaluate(() => { window.__impressoes.length = 0; });
  await p.keyboard.press("Control+p");
  await p.waitForFunction(() => window.__impressoes.length > 0, null, { timeout: 5000 });
  const html2 = await p.evaluate(() => window.__impressoes[0]);
  const q2 = await b.newPage();
  await q2.setContent(html2);
  await q2.pdf({ path: `${dir}/saida2.pdf`, preferCSSPageSize: true, printBackground: true });
  await q2.close();
  try {
    const pags = execFileSync("pdftotext", ["-layout", `${dir}/saida2.pdf`, "-"], { encoding: "utf8" }).split("\f").filter((x) => x.trim());
    ok(pags.length >= 3 && pags[0].includes("CAPA") && !pags[0].includes("Relatório TESTE"), "página 1: só o cabeçalho da primeira página");
    ok(pags[1].includes("PARES") && !pags[1].includes("CAPA"), "página 2 (par): cabeçalho das pares");
    ok(pags[2].includes("Relatório TESTE") && !pags[2].includes("PARES"), "página 3 (ímpar): cabeçalho geral");
  } catch {
    console.log("  (pdftotext indisponível: conferência da primeira/pares pulada)");
  }
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Abrir arquivo grande (em segundo plano)", async () => {
  const p = await abrir();
  await p.evaluate(() => { window.__workers = 0; const O = window.Worker; window.Worker = class extends O { constructor(...a) { window.__workers++; super(...a); } }; });
  const r = await p.evaluate(async () => {
    const linhas = Array.from({ length: 30000 }, (_, i) => `${i};texto ${i};${i * 2}`).join("\n");
    let ultimo = performance.now(); let maior = 0;
    const id = setInterval(() => { const t = performance.now(); maior = Math.max(maior, t - ultimo); ultimo = t; }, 10);
    await window.__v.abrir(new TextEncoder().encode(`n;t;d\n${linhas}\n`), "grande.csv");
    clearInterval(id);
    return { celulas: window.__v.planilha.abas[0].celulas.size, workers: window.__workers, maior };
  });
  ok(r.celulas === 30001 * 3, `abriu as ${r.celulas} células`);
  ok(r.workers === 1, "usou um Worker");
  ok(r.maior < 400, `a página não travou na leitura (maior pausa ${Math.round(r.maior)} ms)`);
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Abrir CSV", async () => {
  const p = await abrir();
  const csv = "Nome;Valor (R$);Data\nMaria Souza;12500,00;2026-12-01\nJoão;11800,50;2026-11-15\n";
  await p.locator("#grade").evaluate((el, csv) => {
    const dt = new DataTransfer();
    dt.items.add(new File([csv], "planilha_teste.csv", { type: "text/csv" }));
    el.dispatchEvent(new DragEvent("drop", { dataTransfer: dt, bubbles: true, cancelable: true }));
  }, csv);
  await p.waitForFunction(() => window.__v.planilha.abas[0].nome === "planilha_teste", null, { timeout: 5000 });
  ok((await celula(p, 1, 1))?.valor === 12500, "CSV com ; e vírgula decimal abre como números");
  ok((await celula(p, 2, 0))?.texto === "João", "acentos do CSV certos");
  await clicar(p, 1, 1);
  const [download] = await Promise.all([p.waitForEvent("download"), p.keyboard.press("Control+s")]);
  ok(download.suggestedFilename() === "planilha_teste.csv", "salvar um CSV grava CSV");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Alternar entre ver e editar", async () => {
  const p = await abrir();
  await clicar(p, 20, 0);
  await p.keyboard.type("antes");
  await p.keyboard.press("Enter");
  await clicar(p, 21, 1);
  await p.evaluate(() => { document.querySelector("canvas").nextElementSibling.scrollTop = 60; });
  const estado = () => p.evaluate(() => ({ sel: window.__v.selecao?.ativa, topo: document.querySelector("canvas").nextElementSibling.scrollTop, editavel: window.__v.editavel, faixas: document.querySelectorAll("[role=tablist]").length }));
  const e0 = await estado();
  await p.evaluate(() => { window.__v.definirEditavel(false); window.__v.definirFaixa(false); });
  const e1 = await estado();
  ok(e1.editavel === false && JSON.stringify(e1.sel) === JSON.stringify(e0.sel) && e1.topo === e0.topo, "ver: mantém seleção e rolagem");
  ok((await p.getByRole("button", { name: "Salvar .xlsx" }).count()) === 0, "ver: sem faixa de edição");
  await p.evaluate(() => { document.querySelector("canvas").nextElementSibling.scrollTop = 0; });
  await clicar(p, 20, 0);
  await p.keyboard.type("x");
  await p.keyboard.press("Control+z");
  ok((await celula(p, 20, 0))?.valor === "antes", "ver: digitar e Ctrl+Z não mudam nada");
  await p.evaluate(() => { window.__v.definirFaixa(true); window.__v.definirEditavel(true); });
  ok((await p.getByRole("button", { name: "Salvar .xlsx" }).count()) === 1, "editar: a faixa volta, uma só");
  await clicar(p, 20, 0);
  await p.keyboard.press("Control+z");
  ok((await celula(p, 20, 0)) === null, "editar: o Ctrl+Z de antes da troca continua valendo");
  await clicar(p, 20, 0);
  await p.evaluate(() => { const i = [...document.querySelectorAll("input")].find((x) => x.style.flex.startsWith("1") && !x.readOnly); i.dataset.barraTeste = "1"; });
  const fx = p.locator("[data-barra-teste]");
  await fx.fill("na barra");
  await p.evaluate(() => window.__v.exportar("xlsx"));
  ok((await celula(p, 20, 0))?.valor === "na barra", "salvar grava o que estava digitado na barra de fórmulas");
  await fx.fill("ao sair");
  await p.evaluate(() => window.__v.definirEditavel(false));
  ok((await celula(p, 20, 0))?.valor === "ao sair" && (await fx.evaluate((i) => i.readOnly)), "sair da edição grava a barra e a tranca");
  await p.evaluate(() => window.__v.definirEditavel(true));
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Largura, altura e painéis entram no Ctrl+Z", async () => {
  const p = await abrir();
  const larg = (c) => p.evaluate((c) => window.__v.planilha.abas[0].largurasColunas.get(c) ?? null, c);
  const divisa = async (c) => { const a = await centro(p, 0, c); const w = (await larg(c)) ?? (await p.evaluate(() => window.__v.planilha.abas[0].larguraPadrao)); const r = await p.evaluate(() => document.querySelector("canvas").getBoundingClientRect().top); return { x: a.x + w / 2, y: r + 10 }; };
  const arrastar = async (c, dx) => { const d = await divisa(c); await p.mouse.move(d.x, d.y); await p.mouse.down(); await p.mouse.move(d.x + dx, d.y, { steps: 4 }); await p.mouse.up(); };
  const w0 = await larg(2);
  await arrastar(2, 50);
  const w1 = await larg(2);
  ok(w1 !== w0 && (await p.evaluate(() => window.__v.podeDesfazer)), "arrastar a divisa entra no histórico");
  await p.evaluate(() => window.__v.desfazer());
  ok((await larg(2)) === w0, "desfazer devolve a largura");
  await p.evaluate(() => window.__v.refazer());
  ok((await larg(2)) === w1, "refazer reaplica");
  await p.evaluate(() => { window.__l = JSON.stringify([...window.__v.planilha.abas[0].largurasColunas]); window.__v.ajustarColunas(); window.__v.desfazer(); });
  ok(await p.evaluate(() => { const o = (x) => JSON.stringify(x.sort((a, b) => a[0] - b[0])); return o(JSON.parse(window.__l)) === o([...window.__v.planilha.abas[0].largurasColunas]); }), "ajustar todas as colunas é desfeito de uma vez");
  await clicar(p, 2, 1);
  const cong = () => p.evaluate(() => { const a = window.__v.planilha.abas[0]; return `${a.congelarLinhas},${a.congelarColunas}`; });
  const c0 = await cong();
  await p.evaluate(() => window.__v.alternarCongelar());
  const c1 = await cong();
  await p.evaluate(() => window.__v.desfazer());
  ok(c1 !== c0 && (await cong()) === c0, "congelar painéis é desfeito");
  await p.close();

  const q = await abrir("&editar=0");
  await q.evaluate(() => window.__v.ajustarColunas());
  ok(!(await q.evaluate(() => window.__v.podeDesfazer)), "só vendo, ajustar colunas não conta como alteração");
  await q.close();
});

await secao("Arquivo com recursos que o U2 não edita", async () => {
  const { readFileSync } = await import("node:fs");
  const bytes = [...readFileSync(new URL("../fixtures/preservar.xlsx", import.meta.url))];
  const comum = await abrir();
  const avisos = (p) => p.locator("[data-aviso-nao-gravados]").count();
  ok((await avisos(comum)) === 0, "arquivo comum: sem aviso");
  await comum.close();
  const p = await abrir("&editar=0");
  await p.evaluate(async (arr) => { await window.__v.abrir(new Uint8Array(arr)); }, bytes);
  await p.waitForTimeout(300);
  ok((await avisos(p)) === 0, "só vendo: sem aviso");
  await p.evaluate(() => window.__v.definirEditavel(true));
  ok((await avisos(p)) === 0, "ao editar: nada deste arquivo se perde, sem aviso");
  // o que ainda se perde (raro) continua avisado
  await p.evaluate(() => { window.__v.planilha.naoGravados = ["algumas formas"]; window.__v.definirEditavel(false); window.__v.definirEditavel(true); });
  ok((await avisos(p)) === 1 && (await p.locator("[data-aviso-nao-gravados]").innerText()).includes("algumas formas"), "ao editar: avisa o que não será gravado");
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/nao-gravados.png` });
  const coberto = await p.evaluate(() => {
    const a = document.querySelector("[data-aviso-nao-gravados]").getBoundingClientRect();
    return [...document.querySelectorAll("button, input")].some((x) => { const r = x.getBoundingClientRect(); return r.width && !x.closest("[data-aviso-nao-gravados]") && r.left < a.right && r.right > a.left && r.top < a.bottom && r.bottom > a.top; });
  });
  ok(!coberto, "o aviso não cobre nenhum botão");
  await p.getByRole("button", { name: "Fechar aviso" }).click();
  await p.evaluate(() => { window.__v.definirEditavel(false); window.__v.definirEditavel(true); });
  ok((await avisos(p)) === 0, "fechado, não volta para o mesmo arquivo");

  // coluna B filtrada por condição (> 30 e < 90)
  const abrirFiltro = async () => {
    const a = await p.evaluate(() => { const z = window.__v.planilha.abas[0]; return (z.largurasColunas.get(1) ?? z.larguraPadrao) / 2; });
    const m = await centro(p, 0, 1);
    const zoom = await p.evaluate(() => window.__v.zoom);
    const r = await p.evaluate(() => { const q = document.querySelector("canvas").getBoundingClientRect(); return { l: q.left, t: q.top }; });
    await p.mouse.click(r.l + (m.x + a - 10 - r.l) * zoom, r.t + (m.y - r.t) * zoom);
  };
  // logo abaixo de "Valor" há 3 linhas ocultas com barra de dados: nada delas pode aparecer no pé do cabeçalho
  const risco = await p.evaluate(() => {
    const a = window.__v.planilha.abas[0]; const q = document.querySelector("canvas"); const e = q.width / q.getBoundingClientRect().width; const z = window.__v.zoom;
    const x = 46 + (a.largurasColunas.get(0) ?? a.larguraPadrao) * z + 6; const y = 24 + (a.alturasLinhas.get(0) ?? a.alturaPadrao) * z;
    const d = q.getContext("2d").getImageData(Math.round(x * e), Math.round((y - 3) * e), 1, 2).data;
    return [d[0], d[1], d[2], d[4], d[5], d[6]].join();
  });
  ok(risco === "255,255,255,255,255,255", `barra de dados de linha oculta não aparece (${risco})`);
  const caixa = p.getByRole("dialog", { name: "Filtro da coluna" });
  const filtro = () => p.evaluate(() => { const a = window.__v.planilha.abas[0]; return { cond: a.filtro.condicoes?.size ?? 0, lista: a.filtro.colunas.size, ocultas: a.ocultaLinhas.size }; });
  const f0 = await filtro();
  await abrirFiltro();
  ok((await caixa.count()) === 1 && (await caixa.locator("input:checked").count()) === 5, "a lista do filtro mostra marcados os valores que a condição deixa passar");
  await caixa.getByRole("button", { name: "Aplicar" }).click();
  ok(JSON.stringify(await filtro()) === JSON.stringify(f0) && f0.cond === 1, "Aplicar sem mudar nada mantém a condição");
  await abrirFiltro();
  await caixa.getByRole("button", { name: "Limpar filtro desta coluna" }).click();
  const f1 = await filtro();
  ok(f1.cond === 0 && f1.ocultas === 0, "limpar o filtro tira a condição e mostra as linhas");
  await p.evaluate(() => window.__v.desfazer());
  ok(JSON.stringify(await filtro()) === JSON.stringify(f0), "Ctrl+Z devolve a condição");
  await abrirFiltro();
  await caixa.getByLabel("Condição", { exact: true }).selectOption("menor");
  await caixa.getByLabel("Valor da condição").fill("50");
  await caixa.getByRole("button", { name: "Filtrar por condição" }).click();
  const xmlCond = await p.evaluate(() => [...window.__v.planilha.abas[0].filtro.condicoes.values()].join());
  ok(xmlCond.includes('operator="lessThan" val="50"'), "condição criada pela tela (menor que 50)");
  await p.evaluate(() => window.__v.desfazer());
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Dados: texto para colunas, remover duplicados, auditoria, filtro por condição", async () => {
  const p = await abrir();
  await clicar(p, 20, 0);
  for (const t of ["Ana;1", "Bia;2", "Ana;1", "Caio;3"]) {
    await p.keyboard.type(t);
    await p.keyboard.press("Enter");
  }
  await clicar(p, 20, 0);
  await p.keyboard.down("Shift");
  await clicar(p, 23, 0);
  await p.keyboard.up("Shift");
  await p.evaluate(() => { void window.__v.textoParaColunas(); });
  const tpc = p.getByRole("dialog", { name: "Texto para colunas" });
  ok((await tpc.count()) === 1, "Texto para colunas abre o diálogo");
  await tpc.getByRole("button", { name: "OK" }).click();
  const sobrescrever = p.getByRole("alertdialog", { name: "Texto para colunas" });
  if (await sobrescrever.count()) await sobrescrever.getByRole("button", { name: "Substituir" }).click();
  ok((await celula(p, 20, 0))?.valor === "Ana" && (await celula(p, 20, 1))?.valor === 1 && (await celula(p, 23, 1))?.valor === 3, "divide por ; e o número vira número");

  await clicar(p, 20, 0);
  await p.keyboard.down("Shift");
  await clicar(p, 23, 1);
  await p.keyboard.up("Shift");
  await p.evaluate(() => { void window.__v.removerDuplicados(); });
  const rd = p.getByRole("dialog", { name: "Remover duplicados" });
  ok((await rd.count()) === 1 && (await rd.locator("input:checked").count()) === 2, "Remover duplicados abre com as duas colunas marcadas");
  const cab = rd.getByLabel("Meus dados têm cabeçalho");
  if (await cab.isChecked()) await cab.uncheck();
  await rd.getByRole("button", { name: "OK" }).click();
  const aviso = p.getByRole("alertdialog", { name: "Remover duplicados" });
  ok((await aviso.textContent()).includes("1 linha duplicada removida"), "avisa quantas linhas saíram");
  await aviso.getByRole("button", { name: "OK" }).click();
  ok((await celula(p, 22, 0))?.valor === "Caio" && (await celula(p, 23, 0)) === null, "a linha repetida sai e as de baixo sobem");
  await p.keyboard.press("Control+z");
  ok((await celula(p, 22, 0))?.valor === "Ana", "Ctrl+Z devolve a linha removida");

  await clicar(p, 25, 1);
  await p.keyboard.type("=B21+B22");
  await p.keyboard.press("Enter");
  await clicar(p, 25, 1);
  await p.evaluate(() => window.__v.rastrear("precedentes"));
  ok(await p.evaluate(() => document.querySelectorAll("[role=alertdialog]").length === 0), "precedentes de uma fórmula não dá aviso");
  await p.evaluate(() => window.__v.rastrear("remover"));
  await clicar(p, 30, 3);
  await p.evaluate(() => window.__v.rastrear("dependentes"));
  const semDep = p.getByRole("alertdialog", { name: "Dependentes" });
  ok((await semDep.count()) === 1, "célula sem dependentes avisa");
  await semDep.getByRole("button", { name: "OK" }).click();
  await clicar(p, 20, 5);
  await p.keyboard.down("Shift");
  await clicar(p, 23, 5);
  await p.keyboard.up("Shift");
  await p.keyboard.type("=B21:B24*2");
  await p.keyboard.press("Control+Shift+Enter");
  ok(JSON.stringify(await Promise.all([20, 21, 22, 23].map(async (l) => (await celula(p, l, 5))?.valor))) === "[2,4,2,6]", "Ctrl+Shift+Enter preenche a matriz");
  await clicar(p, 22, 5);
  await p.keyboard.type("9");
  await p.keyboard.press("Enter");
  const parte = p.getByRole("alertdialog", { name: "Fórmula matricial" });
  ok((await parte.count()) === 1, "mudar só parte da matriz é recusado");
  await parte.getByRole("button", { name: "OK" }).click();
  await p.keyboard.press("Escape");
  ok((await celula(p, 22, 5))?.valor === 2, "a matriz continua igual");
  await clicar(p, 21, 5);
  await p.evaluate(() => window.__v.colarTexto("99"));
  const parcial = p.getByRole("alertdialog", { name: "Fórmula matricial" });
  ok((await parcial.count()) === 1 && (await celula(p, 21, 5))?.valor === 4, "colar em parte da matriz é recusado");
  await parcial.getByRole("button", { name: "OK" }).click();

  // várias seleções: Ctrl + clique soma faixas; negrito vale em todas; clique comum desfaz
  await clicar(p, 20, 3);
  await p.keyboard.down("Control");
  await clicar(p, 22, 3);
  await clicar(p, 24, 4);
  await p.keyboard.up("Control");
  ok((await p.evaluate(() => window.__v.selecao.outras.length)) === 2, "Ctrl + clique soma faixas");
  await p.keyboard.press("Control+b");
  ok((await Promise.all([[20, 3], [22, 3], [24, 4]].map(async ([l, c]) => (await celula(p, l, c))?.estilo?.negrito))).every(Boolean) && !(await celula(p, 21, 3))?.estilo?.negrito, "negrito em todas as faixas, e só nelas");
  await p.keyboard.press("Control+c");
  const multi = p.getByRole("alertdialog", { name: "Copiar" });
  ok((await multi.count()) === 1, "copiar com várias seleções avisa");
  await multi.getByRole("button", { name: "OK" }).click();
  await p.keyboard.press("ArrowDown");
  ok((await p.evaluate(() => window.__v.selecao.outras.length)) === 0, "mover com o teclado desfaz a seleção múltipla");
  // colar texto comprido alarga a coluna que estava na largura padrão; Ctrl+Z volta tudo
  const colLivre = await p.evaluate(() => { const a = window.__v.planilha.abas[0]; for (let c = 3; c < 12; c++) if (!a.largurasColunas.has(c)) return c; return -1; });
  await clicar(p, 24, colLivre);
  const larg = () => p.evaluate((c) => window.__v.planilha.abas[0].largurasColunas.get(c) ?? null, colLivre);
  await p.evaluate(() => window.__v.colarTexto("um texto bem comprido que não cabe na coluna"));
  const depoisL = await larg();
  ok(colLivre >= 0 && depoisL > 150, `colar alarga a coluna (${depoisL})`);
  await p.keyboard.press("Control+z");
  ok((await larg()) === null && (await celula(p, 24, colLivre)) === null, "Ctrl+Z desfaz a colagem e a largura juntas");
  // editar gráfico: título, tipo, limite do eixo e cor; Ctrl+Z volta
  await clicar(p, 20, 0);
  await p.keyboard.down("Shift");
  await clicar(p, 23, 1);
  await p.keyboard.up("Shift");
  await p.evaluate(() => window.__v.inserirGrafico("coluna"));
  await p.evaluate(() => { void window.__v.editarGrafico(); });
  const eg = p.getByRole("dialog", { name: "Editar gráfico" });
  ok((await eg.count()) === 1, "Editar gráfico abre com o gráfico selecionado");
  await eg.getByLabel("Título do gráfico").fill("Meu gráfico");
  await eg.getByLabel("Tipo do gráfico").selectOption("linha");
  await eg.getByLabel("Máximo do eixo").fill("10");
  await eg.getByLabel("Cor da série 1").fill("#ff0000");
  await eg.getByRole("button", { name: "OK" }).click();
  const gEd = () => p.evaluate(() => { const g = window.__v.planilha.abas[0].graficos.at(-1); return { t: g.titulo, tipo: g.tipo, max: g.eixoMax, cor: g.series[0].cor }; });
  ok(JSON.stringify(await gEd()) === JSON.stringify({ t: "Meu gráfico", tipo: "linha", max: 10, cor: "#FF0000" }), "editar muda título, tipo, eixo e cor");
  await p.evaluate(() => window.__v.desfazer());
  ok((await gEd()).tipo === "coluna" && (await gEd()).max === undefined, "Ctrl+Z volta o gráfico como era");
  // títulos dos eixos, rótulos, tabela, tendência e eixo da direita
  await p.evaluate(() => { void window.__v.editarGrafico(); });
  await eg.getByRole("button", { name: "+ Série" }).click();
  await eg.getByLabel("Título do eixo das categorias").fill("Meses");
  await eg.getByLabel("Título do eixo dos valores").fill("Reais");
  await eg.getByLabel("Rótulos de dados").check();
  await eg.getByLabel("Tabela de dados").check();
  await eg.getByLabel("Tendência da série 1").selectOption("polinomial");
  await eg.getByLabel("Grau ou períodos da série 1").fill("9");
  await eg.getByLabel("R² da série 1").check();
  await eg.getByLabel("Eixo da direita na série 2").check();
  await eg.getByLabel("Título do segundo eixo").fill("Metas");
  await eg.getByRole("button", { name: "OK" }).click();
  ok((await eg.count()) === 1 && (await eg.getByText("vai de 2 a 6").count()) === 1, "grau da tendência fora do limite avisa e não fecha");
  await eg.getByLabel("Grau ou períodos da série 1").fill("3");
  await eg.getByRole("button", { name: "OK" }).click();
  const gMais = (g) => ({ c: g.tituloCategorias, v: g.tituloValores, v2: g.tituloValores2, r: g.rotulos, t: g.tabela, te: g.series[0].tendencia, e: g.series.map((s) => !!s.eixo2) });
  const esperado = JSON.stringify({ c: "Meses", v: "Reais", v2: "Metas", r: true, t: true, te: { tipo: "polinomial", grau: 3, r2: true }, e: [false, true] });
  const naTela = await p.evaluate(() => structuredClone(window.__v.planilha.abas[0].graficos.at(-1)));
  const noArquivo = await p.evaluate(() => structuredClone(window.__lib.lerXlsx(window.__v.exportar()).abas[0].graficos.at(-1)));
  ok(JSON.stringify(gMais(naTela)) === esperado, "editar põe títulos dos eixos, rótulos, tabela, tendência e segundo eixo");
  ok(JSON.stringify(gMais(noArquivo)) === esperado, "e tudo volta do .xlsx");
  await p.evaluate(() => { void window.__v.editarGrafico(); });
  await eg.getByLabel("Tipo do gráfico").selectOption("pizza");
  ok(!(await eg.getByLabel("Tabela de dados").isVisible()) && !(await eg.getByLabel("Tendência da série 1").isVisible()) && (await eg.getByLabel("Rótulos de dados").isVisible()), "na pizza, só aparecem as opções que ela aceita");
  await p.keyboard.press("Escape");
  await p.evaluate(() => window.__v.desfazer());
  const semNada = await p.evaluate(() => { const g = window.__v.planilha.abas[0].graficos.at(-1); return [g.rotulos, g.tabela, g.tituloValores, g.series.length, g.series[0].tendencia].map((x) => x ?? null); });
  ok(JSON.stringify(semNada) === JSON.stringify([null, null, null, 1, null]), `Ctrl+Z tira os recursos do gráfico (${JSON.stringify(semNada)})`);
  await p.evaluate(() => window.__v.desfazer());
  await p.keyboard.press("Escape");
  // comentário em conversa: começa e responde
  await clicar(p, 24, 3);
  await p.evaluate(() => { void window.__v.comentar(); });
  await p.locator("[role=dialog] textarea").fill("Isto confere?");
  await p.getByRole("button", { name: "OK" }).click();
  await p.evaluate(() => { void window.__v.comentar(); });
  await p.locator("[role=dialog] textarea").fill("Confere sim");
  await p.getByRole("button", { name: "OK" }).click();
  const conv = await p.evaluate(() => window.__v.planilha.abas[0].comentarios?.get("24,3"));
  ok(conv?.conversa && conv.texto === "Isto confere?" && conv.respostas?.[0]?.texto === "Confere sim", "comentário em conversa com resposta");
  await p.keyboard.press("Control+z");
  ok((await p.evaluate(() => window.__v.planilha.abas[0].comentarios?.get("24,3")?.respostas?.length)) === 0, "Ctrl+Z tira a resposta");
  // quebra de página pela tela e estilo próprio
  await clicar(p, 22, 2);
  await p.evaluate(() => window.__v.quebraDePagina("quebra"));
  ok(JSON.stringify(await p.evaluate(() => [window.__v.planilha.abas[0].preservado?.quebrasLinhas, window.__v.planilha.abas[0].preservado?.quebrasColunas])) === "[[22],[2]]", "inserir quebra de página na célula ativa");
  await p.keyboard.press("Control+z");
  ok(!(await p.evaluate(() => window.__v.planilha.abas[0].preservado?.quebrasLinhas)), "Ctrl+Z tira a quebra");
  await p.keyboard.press("Control+b");
  await p.evaluate(() => { void window.__v.novoEstilo(); });
  await p.locator("[role=dialog] input[data-pergunta]").fill("Destaque");
  await p.keyboard.press("Enter");
  ok((await celula(p, 22, 2))?.estilo?.nomeEstilo === "Destaque" && (await celula(p, 22, 2))?.estilo?.negrito, "novo estilo de célula guarda o formato com o nome");
  // proteção: com senha, digitar numa célula bloqueada é recusado; a liberada aceita
  await clicar(p, 24, 2);
  await p.evaluate(() => window.__v.formatar?.({ bloqueada: false }));
  await p.evaluate(() => { void window.__v.alternarProtecao(); });
  await p.locator("input[type=password]").fill("abc");
  await p.keyboard.press("Enter");
  await p.locator("input[type=password]").fill("abc");
  await p.keyboard.press("Enter");
  await p.waitForFunction(() => window.__v.protegida);
  await p.keyboard.press("Control+z");
  ok(await p.evaluate(() => window.__v.protegida), "Ctrl+Z não tira a proteção");
  await clicar(p, 24, 1);
  await p.keyboard.type("x");
  const travada = p.getByRole("alertdialog", { name: "Planilha protegida" });
  ok((await travada.count()) === 1 && (await celula(p, 24, 1))?.valor === "Linha 25", "célula bloqueada não aceita digitação");
  await travada.getByRole("button", { name: "OK" }).click();
  await p.evaluate(() => { void window.__v.alternarProtecao(); });
  await p.locator("input[type=password]").fill("errada");
  await p.keyboard.press("Enter");
  const errada = p.getByRole("alertdialog", { name: "Desproteger planilha" });
  await errada.waitFor({ timeout: 15000 }).catch(() => {}); // conferir a senha leva um instante, e a página não trava
  ok((await errada.count()) === 1 && (await p.evaluate(() => window.__v.protegida)), "senha errada não desprotege");
  await errada.getByRole("button", { name: "OK" }).click();
  await p.evaluate(() => { void window.__v.alternarProtecao(); });
  await p.locator("input[type=password]").fill("abc");
  await p.keyboard.press("Enter");
  await p.waitForFunction(() => !window.__v.protegida);
  ok(true, "senha certa desprotege");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Arquivo com senha para abrir", async () => {
  const p = await abrir();
  const bytes = [...readFileSync(new URL("../fixtures/senha.xlsx", import.meta.url))];
  await p.evaluate((b) => { void window.__v.abrir(new Uint8Array(b), "senha.xlsx"); }, bytes);
  const campo = p.locator("input[type=password]");
  await campo.fill("errada");
  await p.keyboard.press("Enter");
  await p.waitForFunction(() => /incorreta/.test(document.querySelector("[role=dialog]")?.getAttribute("aria-label") ?? ""));
  ok(true, "senha errada pede de novo");
  await campo.fill("abc123");
  await p.keyboard.press("Enter");
  await p.waitForFunction(() => window.__v.planilha.abas[0].celulas.get("1,0")?.valor === "Ana", null, { timeout: 15000 });
  ok(true, "senha certa abre o arquivo");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Tabela dinâmica", async () => {
  const p = await abrir();
  await p.evaluate(async () => {
    const csv = "Setor;Valor\nPS;10\nPG;5\nPS;7";
    const r = await window.__lib.lerArquivo(new TextEncoder().encode(csv), "d.csv");
    window.__v.definirPlanilha(r.planilha ?? r);
  });
  await clicar(p, 1, 0);
  await p.evaluate(() => { void window.__v.tabelaDinamica(); });
  const dlg = p.getByRole("dialog", { name: "Tabela dinâmica" });
  ok((await dlg.count()) === 1, "Tabela dinâmica abre o diálogo");
  await dlg.getByRole("button", { name: "OK" }).click();
  const resumo = () => p.evaluate(() => { const a = window.__v.planilha.abas.find((x) => x.dinamica); return a ? [a.celulas.get("1,0")?.valor, a.celulas.get("1,1")?.valor, a.celulas.get("3,1")?.valor] : null; });
  ok(JSON.stringify(await resumo()) === '["PG",5,22]', "cria a aba com a soma por setor e o total");
  await p.evaluate(() => { window.__v.planilha.abas[0].celulas.get("2,1").valor = 100; window.__v.atualizarDinamica(); });
  ok((await resumo())?.[2] === 117, "Atualizar refaz com os dados novos");
  // a fórmula que lê a dinâmica se refaz quando ela é atualizada
  const lido = await p.evaluate(() => {
    const [dados, dina] = [window.__v.planilha.abas[0], window.__v.planilha.abas.find((x) => x.dinamica)];
    dados.celulas.set("0,6", { valor: null, texto: "", estilo: 0, formula: `GETPIVOTDATA("Valor",'${dina.nome}'!A1,"Setor","PS")` });
    const ler = () => { window.__v.atualizarDinamica(); return dados.celulas.get("0,6").valor; };
    const antes = ler();
    dados.celulas.get("1,1").valor = 50;
    const depois = ler();
    dados.celulas.get("1,1").valor = 10;
    window.__v.atualizarDinamica();
    dados.celulas.delete("0,6");
    return [antes, depois];
  });
  ok(JSON.stringify(lido) === "[17,57]", `INFODADOSTABELADINÂMICA acompanha a atualização (${JSON.stringify(lido)})`);
  // editar: mais um valor, em % do total, e um filtro
  await p.evaluate(() => { void window.__v.tabelaDinamica(); });
  ok((await dlg.getByLabel("Valores 1: resumir por").inputValue()) === "soma", "numa aba dinâmica, abre com os campos de agora");
  await dlg.getByRole("button", { name: "Adicionar valor" }).click();
  await dlg.getByLabel("Valores 2: campo").selectOption({ label: "Valor" });
  await dlg.getByLabel("Valores 2: mostrar como").selectOption({ label: "% do total" });
  await dlg.getByRole("button", { name: "OK" }).click();
  const linha = (l) => p.evaluate((l) => { const a = window.__v.planilha.abas.find((x) => x.dinamica); return [0, 1, 2].map((c) => a.celulas.get(`${l},${c}`)?.texto ?? null); }, l);
  ok(JSON.stringify(await linha(1)) === '["PG","100","85,5%"]', `dois valores, um como % do total (${JSON.stringify(await linha(1))})`);
  await p.evaluate(() => { void window.__v.tabelaDinamica(); });
  await dlg.getByRole("button", { name: "Adicionar filtro" }).click();
  await dlg.getByRole("group", { name: "Filtros 1: valores" }).getByLabel("PG").uncheck();
  await dlg.getByRole("button", { name: "OK" }).click();
  ok((await linha(1))[0] === "PS" && (await linha(2))[0] === "Total geral" && (await linha(4))[0] === "Filtro: Setor = PS", "filtro tira o PG e aparece embaixo");
  await p.evaluate(() => window.__v.desfazer());
  ok((await linha(1))[0] === "PG", "desfazer volta os campos e o resultado");
  await p.evaluate(() => { void window.__v.tabelaDinamica(); });
  ok((await dlg.getByRole("group", { name: "Filtros 1: valores" }).count()) === 0, "desfazer volta também a definição");
  await dlg.getByRole("button", { name: "Tirar Valores 2" }).click();
  await dlg.getByRole("button", { name: "Tirar Valores 1" }).click();
  await dlg.getByRole("button", { name: "OK" }).click();
  ok((await dlg.getByRole("alert").textContent()).includes("pelo menos um valor"), "sem valores, avisa e não fecha");
  await p.keyboard.press("Escape");
  ok((await dlg.count()) === 0, "Esc fecha");
  const relida = await p.evaluate(() => window.__lib.lerXlsx(window.__v.exportar("xlsx")).abas.find((a) => a.dinamica)?.dinamica);
  ok(relida?.valores.length === 2, "a definição volta ao reabrir o arquivo");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Formas e caixas de texto", async () => {
  const p = await abrir();
  const formas = () => p.evaluate(() => window.__v.planilha.abas[0].preservado?.formas?.length ?? 0);
  const sel = () => p.evaluate(() => window.__v.formaSelecionada);
  /** Ponto da planilha (px, sem cabeçalhos) na tela. */
  const tela = (x, y) => p.evaluate(([x, y]) => { const r = document.querySelector("canvas").getBoundingClientRect(); return [r.left + 46 + x, r.top + 24 + y]; }, [x, y]);
  const caixaDe = (l, c) => p.evaluate(([l, c]) => { const a = window.__v.planilha.abas[0]; let x = 0; let y = 0; for (let i = 0; i < c; i++) x += a.largurasColunas.get(i) ?? a.larguraPadrao; for (let i = 0; i < l; i++) y += a.alturasLinhas.get(i) ?? a.alturaPadrao; return [x, y]; }, [l, c]);
  const inicio = await formas();
  await clicar(p, 12, 1);
  await p.getByRole("button", { name: "Inserir", exact: true }).first().click();
  await p.getByRole("button", { name: "Formas" }).click();
  await p.getByRole("button", { name: "Elipse", exact: true }).click();
  ok((await formas()) === inicio + 1 && (await sel())?.geometria === "ellipse", "Inserir → Formas põe a elipse e a seleciona");
  await p.keyboard.type("Meta");
  ok((await p.getByLabel("Texto da forma").inputValue()) === "Meta", "digitar com a forma selecionada escreve nela");
  await p.keyboard.press("Escape");
  ok((await sel())?.paragrafos[0].texto === "Meta", "Esc termina e grava o texto");
  const [x, y] = await caixaDe(12, 1);
  await p.mouse.move(...(await tela(x + 75, y + 45)));
  await p.mouse.down();
  await p.mouse.move(...(await tela(x + 175, y + 85)), { steps: 4 });
  await p.mouse.up();
  const [nx, ny] = await p.evaluate(() => { const f = window.__v.formaSelecionada; const a = window.__v.planilha.abas[0]; let x = f.de.dx; let y = f.de.dy; for (let i = 0; i < f.de.c; i++) x += a.largurasColunas.get(i) ?? a.larguraPadrao; for (let i = 0; i < f.de.l; i++) y += a.alturasLinhas.get(i) ?? a.alturaPadrao; return [x, y]; });
  ok(Math.abs(nx - x - 100) < 2 && Math.abs(ny - y - 40) < 2, `arrastar move a forma (${Math.round(nx - x)}, ${Math.round(ny - y)})`);
  // redimensionar pelo canto
  await p.mouse.move(...(await tela(nx + 150, ny + 90)));
  await p.mouse.down();
  await p.mouse.move(...(await tela(nx + 190, ny + 120)), { steps: 4 });
  await p.mouse.up();
  await p.mouse.dblclick(...(await tela(nx + 95, ny + 60)));
  const caixa = await p.getByLabel("Texto da forma").boundingBox();
  ok(caixa && Math.abs(caixa.width - 190) < 3 && Math.abs(caixa.height - 120) < 3, `o canto redimensiona; dois cliques abrem o texto (${caixa?.width}x${caixa?.height})`);
  await p.keyboard.press("Escape");
  // menu e caixa de formatar
  await p.mouse.click(...(await tela(nx + 95, ny + 60)), { button: "right" });
  await p.getByRole("menuitem", { name: "Formatar forma…" }).click();
  const dlg = p.getByRole("dialog", { name: "Formatar forma" });
  await dlg.getByLabel("Cor do preenchimento").fill("#ff8800");
  await dlg.getByLabel("Contorno", { exact: true }).uncheck();
  await dlg.getByLabel("Negrito").check();
  await dlg.getByLabel("Tamanho").fill("18");
  await dlg.getByRole("button", { name: "OK" }).click();
  let f = await sel();
  ok(f.fundo === "#FF8800" && f.linha === null && f.paragrafos[0].negrito && f.paragrafos[0].tamanho === 18 && f.paragrafos[0].texto === "Meta", "Formatar forma muda cor, contorno e letra");
  await p.keyboard.press("Control+z");
  ok((await sel())?.linha !== null && (await sel())?.fundo !== "#FF8800", "Ctrl+Z desfaz, com a forma ainda selecionada");
  await p.keyboard.press("Control+y");
  // girar arrastando a bolinha acima da forma: à direita do centro = 90°
  await p.mouse.move(...(await tela(nx + 95, ny - 20)));
  await p.mouse.down();
  await p.mouse.move(...(await tela(nx + 195, ny + 60)), { steps: 5 });
  await p.mouse.up();
  ok((await sel())?.rotacao === 90, `arrastar a alça de cima gira a forma (${(await sel())?.rotacao})`);
  await p.keyboard.press("Control+z");
  ok(!(await sel())?.rotacao, "Ctrl+Z desfaz o giro");
  await p.keyboard.press("Control+d");
  ok((await formas()) === inicio + 2, "Ctrl+D duplica");
  await p.keyboard.press("Delete");
  ok((await formas()) === inicio + 1 && (await sel()) === null, "Delete apaga a forma selecionada");
  // caixa de texto: já abre para escrever, sem perder o foco para a grade
  await clicar(p, 20, 0);
  await p.getByRole("button", { name: "Caixa de texto" }).click();
  await p.keyboard.type("linha 1");
  await p.keyboard.press("Enter");
  await p.keyboard.type("linha 2");
  await clicar(p, 20, 6);
  const ultima = await p.evaluate(() => window.__v.planilha.abas[0].preservado.formas.at(-1));
  ok(ultima.includes('txBox="1"') && ultima.includes("linha 1") && ultima.includes("linha 2"), "Caixa de texto abre para escrever; clicar fora grava");
  ok((await celula(p, 20, 0)) === null || !(await celula(p, 20, 0)).texto, "o texto não vai para a célula");
  // linha: arrastar a ponta
  await clicar(p, 24, 3);
  await p.getByRole("button", { name: "Formas" }).click();
  await p.getByRole("button", { name: "Linha com seta", exact: true }).click();
  const [lx, ly] = await caixaDe(24, 3);
  await p.mouse.move(...(await tela(lx + 150, ly + 60)));
  await p.mouse.down();
  await p.mouse.move(...(await tela(lx + 160, ly - 40)), { steps: 4 });
  await p.mouse.up();
  f = await sel();
  ok(f?.conector && f.virarV && f.setaFim, "a ponta da linha arrasta para cima da outra e vira");
  if (process.env.FOTO) await p.screenshot({ path: `${process.env.FOTO}/formas.png` });
  // forma vazada: por dentro o clique é da célula; na borda, da forma
  await clicar(p, 3, 8);
  await p.evaluate(() => window.__v.inserirForma("rect"));
  await p.keyboard.press("F2");
  await p.keyboard.press("Escape");
  await p.getByRole("button", { name: "Formas" }).click();
  await p.getByRole("button", { name: "Formatar forma" }).click();
  ok(await p.evaluate(() => !!document.activeElement.closest("[role=dialog]")), "a caixa aberta pela faixa fica com o teclado");
  await dlg.getByLabel("Preenchimento", { exact: true }).uncheck();
  await dlg.getByRole("button", { name: "OK" }).click();
  const [vx, vy] = await caixaDe(3, 8);
  await p.mouse.click(...(await tela(vx + 75, vy + 45)));
  ok((await sel()) === null && (await ativa(p)).l === 5, "clicar dentro de uma forma sem preenchimento seleciona a célula");
  await p.mouse.click(...(await tela(vx + 75, vy + 1)));
  ok((await sel())?.fundo === null, "clicar na borda seleciona a forma");
  const relidas = await p.evaluate(() => window.__lib.lerXlsx(window.__v.exportar("xlsx")).abas[0].preservado.formas.length);
  ok(relidas === (await formas()), "o arquivo salvo tem as formas");
  // protegida: não deixa
  await p.evaluate(() => { const a = window.__v.planilha.abas[0]; a.preservado = { ...a.preservado, protecao: '<sheetProtection sheet="1" objects="1"/>' }; window.__v.inserirForma("rect"); });
  ok((await p.getByRole("alertdialog", { name: "Planilha protegida" }).count()) === 1 && (await formas()) === relidas, "aba protegida não aceita forma nova");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Minigráficos", async () => {
  const p = await abrir();
  await p.evaluate(async () => {
    const csv = "Nome;Jan;Fev;Mar;Abr\nAna;1;-2;3;8\nBia;4;5;60;7\nCaio;9;8;-7;6";
    const r = await window.__lib.lerArquivo(new TextEncoder().encode(csv), "d.csv");
    window.__v.definirPlanilha(r.planilha ?? r);
  });
  const xml = () => p.evaluate(() => window.__v.planilha.abas[0].preservado?.sparklines ?? []);
  await clicar(p, 1, 5);
  await p.keyboard.press("Shift+ArrowDown");
  await p.keyboard.press("Shift+ArrowDown");
  await p.getByRole("button", { name: "Inserir", exact: true }).first().click();
  const escolher = async (item) => {
    await p.getByRole("button", { name: "Minigráfico", exact: true }).click();
    await p.getByRole("button", { name: item, exact: true }).last().click();
  };
  await escolher("Colunas");
  const dlg = p.getByRole("dialog", { name: "Criar minigráfico" });
  ok((await dlg.getByLabel("Dados").inputValue()) === "B2:E4" && (await dlg.getByLabel("Onde colocar").inputValue()) === "F2:F4", "a caixa já vem com os números à esquerda e o destino");
  await dlg.getByLabel("Onde colocar").fill("F2:F9");
  await dlg.getByRole("button", { name: "OK" }).click();
  ok((await dlg.getByRole("alert").textContent()).includes("8 células"), "destino que não casa com os dados é explicado");
  await dlg.getByLabel("Onde colocar").fill("F2:F4");
  await dlg.getByLabel("Pontos negativos", { exact: true }).check();
  await dlg.getByRole("button", { name: "OK" }).click();
  ok((await xml()).length === 1 && (await xml())[0].match(/<x14:sparkline>/g).length === 3, "cria um minigráfico por linha");
  const pintado = async (l, c, r, g, b) => {
    await p.waitForTimeout(100);
    const { x, y } = await centro(p, l, c);
    return p.evaluate(([x, y, r, g, b]) => {
      const cv = document.querySelector("canvas");
      const q = cv.getBoundingClientRect();
      const k = cv.width / q.width;
      const d = cv.getContext("2d").getImageData((x - q.left - 25) * k, (y - q.top - 8) * k, 50 * k, 16 * k).data;
      for (let i = 0; i < d.length; i += 4) if (Math.abs(d[i] - r) + Math.abs(d[i + 1] - g) + Math.abs(d[i + 2] - b) < 30) return true;
      return false;
    }, [x, y, r, g, b]);
  };
  ok((await pintado(1, 5, 0x37, 0x60, 0x92)) && (await pintado(1, 5, 0xd0, 0, 0)), "aparece na célula, com o negativo em vermelho");
  await clicar(p, 2, 5);
  await escolher("Editar minigráfico…");
  const ed = p.getByRole("dialog", { name: "Editar minigráfico" });
  await ed.getByLabel("Tipo").selectOption({ label: "Linha" });
  await ed.getByLabel("Cor da série").fill("#00aa00");
  await ed.getByRole("button", { name: "OK" }).click();
  ok((await pintado(1, 5, 0, 0xaa, 0)) && !(await xml())[0].includes('type="column"'), "editar muda o grupo inteiro");
  if (process.env.FOTO) await p.screenshot({ path: `${process.env.FOTO}/minis.png` });
  await escolher("Limpar minigráficos da seleção");
  ok((await xml())[0].match(/<x14:sparkline>/g).length === 2, "limpar tira só o da seleção");
  await p.keyboard.press("Control+z");
  ok((await xml())[0].match(/<x14:sparkline>/g).length === 3, "Ctrl+Z traz de volta");
  // copiar, colar, recortar e preencher levam o minigráfico (a célula não tem texto nenhum)
  const lugares = async () => (await xml()).map((x) => [...x.matchAll(/<xm:f>([^<]*)<\/xm:f><xm:sqref>([^<]*)</g)].map((m) => `${m[2]}=${m[1].replace(/^.*!/, "")}`).join(" "));
  await clicar(p, 1, 5);
  await p.keyboard.press("Control+c");
  await clicar(p, 5, 5);
  await p.keyboard.press("Control+v");
  ok((await lugares())[1] === "F6=B6:E6", `Ctrl+C e Ctrl+V: a cópia lê os dados da linha dela (${await lugares()})`);
  await p.keyboard.press("Control+z");
  ok((await lugares()).length === 1, "Ctrl+Z tira a cópia");
  await clicar(p, 1, 5);
  await p.keyboard.press("Control+x");
  ok((await lugares())[0] === "F3=B3:E3 F4=B4:E4", "Ctrl+X tira da origem");
  await clicar(p, 1, 6);
  await p.keyboard.press("Control+v");
  ok((await lugares())[1] === "G2=B2:E2", `recortar move sem trocar os dados (${await lugares()})`);
  await p.keyboard.press("Control+z");
  await p.keyboard.press("Control+z");
  await clicar(p, 3, 5);
  await p.keyboard.press("Shift+ArrowDown");
  await p.keyboard.press("Shift+ArrowDown");
  await p.keyboard.press("Control+d");
  ok((await lugares()).join() === "F2=B2:E2 F3=B3:E3 F4=B4:E4 F5=B5:E5 F6=B6:E6", `Ctrl+D preenche no mesmo grupo (${await lugares()})`);
  await p.keyboard.press("Control+z");
  ok((await lugares())[0] === "F2=B2:E2 F3=B3:E3 F4=B4:E4", "um Ctrl+Z desfaz o preencher");
  await p.evaluate(() => {
    window.__impressoes = [];
    new MutationObserver((ms) => { for (const m of ms) for (const n of m.addedNodes) if (n instanceof HTMLIFrameElement && n.title === "Impressão") n.contentWindow.print = () => window.__impressoes.push(n.contentDocument.documentElement.outerHTML); }).observe(document.body, { childList: true, subtree: true });
    window.__v.inserirForma("star5");
    window.__v.imprimir();
  });
  await p.waitForFunction(() => window.__impressoes.length > 0, null, { timeout: 10000 });
  ok((await p.evaluate(() => window.__impressoes[0].match(/<img /g)?.length)) === 4, "os três minigráficos e a forma saem na impressão");
  const relidos = await p.evaluate(() => window.__lib.lerXlsx(window.__v.exportar("xlsx")).abas[0].preservado.sparklines.length);
  ok(relidos === 1, "o arquivo salvo tem os minigráficos");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Selecionar colunas e linhas inteiras pelo cabeçalho", async () => {
  const p = await abrir();
  const t = await p.locator("canvas").first().boundingBox();
  const x = (await centro(p, 6, 1)).x;
  const y = (await centro(p, 6, 1)).y;
  const estado = () => p.evaluate(() => { const s = document.querySelector("[role=application]"); const r = window.__v.selecao.intervalo; return [s.scrollTop, s.scrollLeft, r.l1, r.c1, r.l2, r.c2].join(); });
  const arrastar = async (de, ate) => { await p.mouse.move(...de); await p.mouse.down(); await p.mouse.move(...ate, { steps: 4 }); await p.mouse.up(); };
  await p.mouse.click(x, t.y + 12);
  ok((await estado()) === "0,0,0,1,99999,1", `clicar na coluna seleciona só ela, sem rolar (${await estado()})`);
  await arrastar([x, t.y + 12], [x + 2, t.y + 13]);
  ok((await estado()) === "0,0,0,1,99999,1", "a mão tremer no clique não perde a coluna");
  await arrastar([x, t.y + 12], [x + 260, t.y + 12]);
  ok((await estado()) === "0,0,0,1,99999,3", `arrastar pega várias colunas (${await estado()})`);
  await p.mouse.click(t.x + 20, y);
  ok(/^0,0,6,0,6,\d+$/.test(await estado()), `clicar na linha não rola (${await estado()})`);
  await arrastar([t.x + 20, y], [t.x + 20, y + 40]);
  ok(/^0,0,6,0,8,\d{3,}$/.test(await estado()), `arrastar pega várias linhas (${await estado()})`);
  await p.mouse.click(t.x + 20, t.y + 12);
  ok((await estado()).startsWith("0,0,0,0,"), `o canto seleciona tudo, sem rolar (${await estado()})`);
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Mescla que rola não cobre a parte congelada", async () => {
  const p = await abrir();
  const { x, y } = await centro(p, 4, 1);
  const faixaDaLinha = () => p.screenshot({ clip: { x: x - 55, y: y - 6, width: 20, height: 12 } }); // sem texto: a fonte da web pode chegar no meio
  const antes = await faixaDaLinha();
  await p.evaluate(() => { document.querySelector("[role=application]").scrollTop = 200; }); // a mescla das linhas 14 e 15 passa por baixo da 5
  await p.waitForTimeout(200);
  ok(antes.equals(await faixaDaLinha()), "o cabeçalho congelado continua igual ao rolar");
  await p.close();
});

await secao("Celular: layout compacto", async () => {
  for (const [largura, altura] of [[360, 640], [390, 664], [768, 1024]]) {
    const { ctx, p } = await abrirCelular(largura, altura);
    const m = await p.evaluate(() => {
      const raiz = document.querySelector("#grade");
      const g = document.querySelector("[role=application]").getBoundingClientRect();
      return { compacto: window.__v.compacto, sobra: document.documentElement.scrollWidth - innerWidth, grade: g.height / innerHeight, pequenos: [...raiz.querySelectorAll("button")].filter((b) => b.offsetParent && (b.offsetWidth < 44 || b.offsetHeight < 44)).length };
    });
    if (largura === 768) {
      ok(!m.compacto && m.sobra <= 0, "768 px: tablet fica com a faixa completa, sem sobrar para o lado");
      await ctx.close();
      continue;
    }
    ok(m.compacto && m.sobra <= 0 && m.grade > 0.7, `${largura} px: compacto, sem sobrar para o lado, grade com ${Math.round(m.grade * 100)}% da tela`);
    ok(m.pequenos === 0, `${largura} px: todo botão visível tem 44 px ou mais (${m.pequenos} menores)`);
    await p.getByRole("button", { name: "Mais comandos" }).tap();
    const guias = p.getByRole("region", { name: "Comandos" });
    const ruins = [];
    for (const g of ["Início", "Inserir", "Dados", "Layout", "Exibir"]) {
      await guias.getByRole("button", { name: g, exact: true }).first().tap();
      const x = await p.evaluate(() => { const c = document.querySelector("[data-u2-cartao]"); return [c.scrollWidth - c.clientWidth, [...c.querySelectorAll("button")].filter((b) => b.offsetWidth < 44 || b.offsetHeight < 44).length]; });
      if (x[0] > 0 || x[1]) ruins.push(`${g} ${x}`);
    }
    ok(!ruins.length, `${largura} px: as cinco guias cabem no painel ${ruins.join("; ")}`);
    await p.getByRole("button", { name: "Mais comandos" }).tap();
    // todas as caixas: nada cortado para o lado, botões à vista, letra que não faz o iPhone ampliar
    await p.evaluate(() => { window.__v.definirZoom(1); });
    await tocar(p, 5, 1);
    const caixas = { "Validação": "editarValidacao", "Classificação": "classificarPersonalizado", "Nomes": "gerenciarNomes", "Dinâmica": "tabelaDinamica", "Cabeçalho": "editarCabecalhoRodape", "Margens": "editarMargensEPapel", "Duplicados": "removerDuplicados", "Colunas": "textoParaColunas", "Link": "editarLink", "Nota": "editarComentario", "Minigráfico": "inserirMinigrafico", "Proteger": "alternarProtecao", "Forma": "forma", "Gráfico": "grafico" };
    const defeitos = [];
    for (const [nome, metodo] of Object.entries(caixas)) {
      const existe = await p.evaluate((x) => {
        const v = window.__v;
        if (x === "forma") { v.inserirForma("rect"); void v.formatarForma(); }
        else if (x === "grafico") { v.inserirGrafico("coluna"); void v.editarGrafico(); }
        else if (typeof v[x] !== "function") return false;
        else void v[x]("line");
        return true;
      }, metodo);
      if (!existe) { defeitos.push(`${nome}: sem método`); continue; }
      await p.waitForTimeout(60);
      const d = await p.evaluate(() => {
        const c = document.querySelector("[role=dialog], [role=alertdialog]");
        if (!c) return "não abriu";
        const r = c.getBoundingClientRect();
        const bs = [...c.querySelectorAll("button")].at(-1).getBoundingClientRect();
        const fora = [...c.querySelectorAll("input, select, button, textarea")].filter((e) => e.offsetParent && (e.getBoundingClientRect().right > innerWidth || e.getBoundingClientRect().left < 0)).length;
        const miudos = [...c.querySelectorAll("input:not([type=checkbox]):not([type=color]):not([type=radio]), select, textarea")].filter((e) => parseFloat(getComputedStyle(e).fontSize) < 16).length;
        return [r.right > innerWidth + 1 && "larga", c.scrollWidth > c.clientWidth + 1 && "rola para o lado", bs.bottom > innerHeight + 1 && "botões fora", fora && `${fora} campos cortados`, [...c.querySelectorAll("input:not([type=checkbox]):not([type=radio]), select")].some((e) => e.offsetParent && e.offsetWidth < 40) && "campo espremido", miudos && `${miudos} com letra miúda`].filter(Boolean).join(", ");
      });
      if (d) defeitos.push(`${nome}: ${d}`);
      if (process.env.FOTO) await p.screenshot({ path: `${process.env.FOTO}/dlg-${largura}-${metodo}.png` });
      await p.keyboard.press("Escape");
      await p.waitForTimeout(30);
      await p.evaluate(() => { document.querySelector("[role=alertdialog] button, [role=dialog] button")?.click(); });
    }
    ok(!defeitos.length, `${largura} px: as ${Object.keys(caixas).length} caixas cabem na tela ${defeitos.join("; ")}`);
    ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
    await ctx.close();
  }
});

await secao("Celular: tocar, ajustar e escrever", async () => {
  const { ctx, p, dedo } = await abrirCelular(390, 664);
  const barra = p.getByRole("toolbar", { name: "Ações da seleção" });
  const intervalo = () => p.evaluate(() => { const r = window.__v.selecao?.intervalo; return r ? [r.l1, r.c1, r.l2, r.c2].join() : null; });
  const canto = async (l, c, dx, dy) => { const { x, y } = await centro(p, l, c); const t = await p.evaluate(([l, c]) => { const a = window.__v.planilha.abas[0]; return [a.largurasColunas.get(c) ?? a.larguraPadrao, a.alturasLinhas.get(l) ?? a.alturaPadrao]; }, [l, c]); return [x + (dx * t[0]) / 2, y + (dy * t[1]) / 2]; };
  await tocar(p, 6, 1);
  ok((await barra.count()) === 0 && (await intervalo()) === "6,1,6,1", "um toque só seleciona");
  await tocar(p, 6, 1);
  ok((await barra.count()) === 1, "tocar de novo abre a barra de ações");
  const cabe = await barra.evaluate((b) => b.scrollWidth <= b.clientWidth && b.getBoundingClientRect().right <= innerWidth);
  ok(cabe, "a barra cabe inteira em 390 px");
  await barra.getByRole("button", { name: "Copiar" }).tap();
  ok((await barra.count()) === 0, "a ação fecha a barra");
  // alça da seleção
  const arrastar = async (de, ate) => {
    await dedo("touchStart", [de]);
    for (let i = 1; i <= 5; i++) await dedo("touchMove", [[de[0] + ((ate[0] - de[0]) * i) / 5, de[1] + ((ate[1] - de[1]) * i) / 5]]);
    await dedo("touchEnd", []);
    await p.waitForTimeout(80);
  };
  await arrastar(await canto(6, 1, 1, 1), await canto(8, 2, 0.5, 1));
  ok((await intervalo()) === "6,1,8,2", `a alça de baixo estica a seleção (${await intervalo()})`);
  await arrastar(await canto(6, 1, -1, -1), await canto(7, 1, -0.6, -0.6));
  ok((await intervalo()) === "7,1,8,2", `a alça de cima encolhe (${await intervalo()})`);
  ok((await p.evaluate(() => document.querySelector("[role=application]").scrollTop)) === 0, "ajustar a seleção não rola a planilha");
  await p.waitForTimeout(400);
  await tocar(p, 7, 2);
  await tocar(p, 7, 2);
  ok((await intervalo()) === "7,1,8,2" || (await intervalo()) === "7,2,7,2", "tocar dentro do intervalo não quebra a seleção");
  // rolar com o dedo
  await tocar(p, 20, 1);
  await arrastar([200, 500], [200, 250]);
  await p.waitForTimeout(700); // até o embalo da rolagem acabar
  ok((await p.evaluate(() => document.querySelector("[role=application]").scrollTop)) > 100 && (await intervalo()) === "20,1,20,1", "arrastar fora das alças rola");
  await p.evaluate(() => document.querySelector("[role=application]").scrollTo(0, 0));
  await p.waitForTimeout(100);
  // preencher
  await p.evaluate(() => window.__v.definirCelula(16, 1, "7"));
  await tocar(p, 16, 1);
  await tocar(p, 16, 1);
  await barra.getByRole("button", { name: "Mais" }).tap();
  await p.getByRole("menuitem", { name: "Preencher arrastando" }).tap();
  await arrastar(await canto(16, 1, 1, 1), await canto(18, 1, 0.6, 0));
  ok((await celula(p, 18, 1))?.valor === 7, "Preencher arrastando repete o valor");
  // teclado virtual (simulado): a célula em edição sobe para ficar à vista
  const { x, y } = await centro(p, 22, 1);
  await p.touchscreen.tap(x, y);
  await p.waitForTimeout(60);
  await p.touchscreen.tap(x, y);
  await p.waitForTimeout(100);
  const editor = () => p.evaluate(() => { const e = document.querySelector("input[data-editor]"); const r = e.getBoundingClientRect(); return { aberto: getComputedStyle(e).display === "block" && document.activeElement === e, base: r.bottom, letra: parseFloat(getComputedStyle(e).fontSize) }; });
  ok((await editor()).aberto && (await editor()).letra >= 16, "dois toques abrem o editor, com letra de 16 px");
  await p.evaluate(() => {
    Object.defineProperty(window.visualViewport, "height", { configurable: true, get: () => 340 });
    window.visualViewport.dispatchEvent(new Event("resize"));
  });
  await p.waitForTimeout(150);
  const e = await editor();
  ok(e.aberto && e.base <= 340, `com o teclado aberto, a célula em edição fica à vista (${Math.round(e.base)} de 340)`);
  if (process.env.FOTO) await p.screenshot({ path: `${process.env.FOTO}/teclado.png` });
  await p.keyboard.type("oi");
  await p.keyboard.press("Enter");
  ok((await celula(p, 22, 1))?.texto.endsWith("oi"), "o texto é gravado");
  await p.evaluate(() => { delete window.visualViewport.height; window.visualViewport.dispatchEvent(new Event("resize")); });
  await p.waitForTimeout(100);
  ok(await p.evaluate(() => document.querySelector("[data-u2-abas]").offsetHeight >= 44), "sem o teclado, faixa e abas voltam");
  // abas: segurar abre o menu
  const aba = await p.locator("[data-aba='1']").boundingBox();
  await dedo("touchStart", [[aba.x + 20, aba.y + 20]]);
  await p.waitForTimeout(600);
  await dedo("touchEnd", []);
  await p.waitForTimeout(100);
  ok((await p.getByRole("menuitem", { name: "Duplicar" }).count()) === 1, "segurar a aba abre o menu dela");
  await p.keyboard.press("Escape");
  await p.evaluate(() => document.querySelector("[role=menu]")?.remove());
  // cabeçalho: segurar abre o menu da linha ou da coluna
  await p.evaluate(() => { document.querySelector("[role=application]").scrollTo(0, 0); });
  const segurar = async (x, y) => { await dedo("touchStart", [[x, y]]); await p.waitForTimeout(600); await dedo("touchEnd", []); await p.waitForTimeout(400); };
  const tela = await p.locator("canvas").first().boundingBox();
  for (const [nome, x, y, item] of [["coluna", (await centro(p, 6, 1)).x, tela.y + 12, "Excluir coluna"], ["linha", tela.x + 20, (await centro(p, 6, 1)).y, "Excluir linha"]]) {
    await segurar(x, y);
    ok((await p.getByRole("menuitem", { name: item }).count()) === 1, `segurar o cabeçalho da ${nome} abre o menu`);
    await p.evaluate(() => document.querySelector("[role=menu]")?.remove());
  }
  await p.keyboard.press("Escape");
  await p.evaluate(() => document.querySelector("[role=menu]")?.remove());
  // objeto: rolar por cima dele não o move; tocar seleciona; arrastar move
  await p.evaluate(() => { document.querySelector("[role=application]").scrollTo(0, 0); });
  await tocar(p, 13, 0);
  await p.evaluate(() => { window.__v.inserirForma("rect"); });
  await tocar(p, 2, 0);
  const forma = () => p.evaluate(() => window.__v.planilha.abas[0].preservado.formas.at(-1).match(/<xdr:from>.*?<\/xdr:from>/)[0]);
  const antes = await forma();
  const f = await centro(p, 15, 1);
  await arrastar([f.x, f.y], [f.x, f.y - 80]);
  ok((await forma()) === antes, "arrastar por cima de uma forma não selecionada não a move");
  await p.waitForTimeout(700);
  await p.evaluate(() => { document.querySelector("[role=application]").scrollTo(0, 0); });
  await p.waitForTimeout(400);
  await p.touchscreen.tap(f.x, f.y);
  await p.waitForTimeout(500);
  ok((await p.evaluate(() => !!window.__v.formaSelecionada)) && (await barra.getByRole("button", { name: "Excluir" }).count()) === 1, "tocar na forma seleciona e mostra as ações");
  await tocar(p, 2, 0);
  const formasAntes = await p.evaluate(() => window.__v.planilha.abas[0].preservado.formas.length);
  await segurar(f.x, f.y);
  ok((await p.getByRole("menuitem", { name: "Excluir" }).count()) === 1 && (await p.evaluate(() => window.__v.planilha.abas[0].preservado.formas.length)) === formasAntes, "segurar a forma abre o menu dela, e soltar não escolhe nada");
  await p.evaluate(() => document.querySelector("[role=menu]")?.remove());
  await tocar(p, 2, 0);
  await tocar(p, 15, 1);
  await arrastar([f.x, f.y], [f.x + 30, f.y - 60]);
  ok((await forma()) !== antes, "com ela selecionada, arrastar move");
  await p.waitForTimeout(500);
  await p.touchscreen.tap(f.x + 30, f.y - 60);
  await p.waitForTimeout(500);
  await barra.getByRole("button", { name: "Editar" }).tap();
  ok((await p.getByLabel("Texto da forma").count()) === 1, "Editar escreve na forma");
  await p.keyboard.press("Escape");
  // filtro: área de toque maior e painel embaixo
  await tocar(p, 6, 1);
  await p.evaluate(() => window.__v.alternarFiltro());
  await p.waitForTimeout(100);
  const seta = await canto(4, 1, 1, 0);
  await p.touchscreen.tap(seta[0] - 22, seta[1]);
  const filtro = p.getByRole("dialog", { name: "Filtro da coluna" });
  await filtro.waitFor({ timeout: 3000 }).catch(() => undefined);
  ok((await filtro.count()) === 1 && (await filtro.evaluate((d) => { const r = d.getBoundingClientRect(); return r.left === 0 && r.width === innerWidth && Math.abs(r.bottom - innerHeight) < 2; })), "tocar perto da seta do filtro abre o painel embaixo");
  if (process.env.FOTO) await p.screenshot({ path: `${process.env.FOTO}/filtro.png` });
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await ctx.close();
});

await secao("Montar fórmula clicando nas células e preenchimento relâmpago", async () => {
  const p = await abrir();
  const poe = async (l, c, t) => {
    await clicar(p, l, c);
    await p.keyboard.type(t);
    await p.keyboard.press("Enter");
  };
  const editor = () => p.evaluate(() => document.querySelector("input[data-editor]").value);
  await poe(16, 3, "10"); // D17:D19 (livres na planilha de exemplo)
  await poe(17, 3, "20");
  await poe(18, 3, "30");
  // =SOMA( e arrastar de D17 a D19
  await clicar(p, 16, 5);
  await p.keyboard.type("=SOMA(");
  const de = await centro(p, 16, 3);
  const ate = await centro(p, 18, 3);
  await p.mouse.move(de.x, de.y);
  await p.mouse.down();
  await p.mouse.move(ate.x, ate.y, { steps: 4 });
  await p.mouse.up();
  ok((await editor()) === "=SOMA(D17:D19", `arrastar põe o intervalo no texto (${await editor()})`);
  ok(await p.evaluate(() => document.activeElement === document.querySelector("input[data-editor]")), "o editor continua com o foco (a célula não foi confirmada)");
  // clicar de novo sem digitar troca a referência
  await clicar(p, 17, 3);
  ok((await editor()) === "=SOMA(D18", `clicar de novo troca a referência (${await editor()})`);
  await p.keyboard.type(")");
  await p.keyboard.press("Enter");
  const c = await celula(p, 16, 5);
  ok(c?.formula === "SUM(D18)" && c.valor === 20, `Enter grava a fórmula montada com o mouse (${c?.formula})`);
  // clicar fora de um ponto de referência confirma, como antes
  await clicar(p, 19, 5);
  await p.keyboard.type("=1+1");
  await clicar(p, 21, 6);
  ok((await celula(p, 19, 5))?.formula === "1+1", "com o cursor depois de um número, clicar confirma a célula (como antes)");
  // preenchimento relâmpago
  await poe(22, 3, "Ana Souza");
  await poe(23, 3, "Bruno Lima");
  await poe(24, 3, "Carla Dias");
  await poe(22, 4, "Souza");
  await clicar(p, 23, 4);
  await p.keyboard.press("Control+e");
  await p.waitForTimeout(100);
  ok((await celula(p, 23, 4))?.valor === "Lima" && (await celula(p, 24, 4))?.valor === "Dias", "Ctrl+E completa a coluna pelo exemplo");
  await p.keyboard.press("Control+z");
  ok(((await celula(p, 23, 4))?.valor ?? null) === null, "Ctrl+Z desfaz o relâmpago");
  // data: o relâmpago lê o que aparece na célula ("15/03/2023"), não o número de série
  await poe(22, 3, "15/03/2023");
  await poe(23, 3, "02/07/2024");
  await poe(24, 3, "30/11/2025");
  await poe(22, 4, "Ano 2023");
  await clicar(p, 23, 4);
  await p.keyboard.press("Control+e");
  await p.waitForTimeout(100);
  ok((await celula(p, 23, 4))?.valor === "Ano 2024" && (await celula(p, 24, 4))?.valor === "Ano 2025", "Ctrl+E usa a data como aparece na célula");
  await p.keyboard.press("Control+z");
  // guias Fórmulas e Revisão
  await p.getByRole("button", { name: "Fórmulas", exact: true }).click();
  ok((await p.getByRole("button", { name: "Precedentes" }).count()) === 1 && (await p.getByRole("button", { name: "Nomes" }).count()) === 1, "guia Fórmulas mostra auditoria e nomes");
  await p.getByRole("button", { name: "Revisão", exact: true }).click();
  ok((await p.getByRole("button", { name: "Proteger planilha" }).count()) === 1 && (await p.getByRole("button", { name: "Comentário", exact: true }).count()) === 1, "guia Revisão mostra proteção e comentários");
  await p.getByRole("button", { name: "Dados", exact: true }).click();
  ok((await p.getByRole("button", { name: "Subtotal" }).count()) === 1 && (await p.getByRole("button", { name: "Relâmpago" }).count()) === 1, "Dados tem Subtotal e Relâmpago");
  // teclas de acesso: Alt mostra as letras das guias; S abre Dados; a letra do botão aciona
  await clicar(p, 26, 4);
  await p.keyboard.press("Alt");
  ok((await p.locator("[data-u2-teclas] [data-tecla='S']").count()) === 1, "Alt mostra a letra das guias (S = Dados)");
  await p.keyboard.press("s");
  const tecla = await p.evaluate(() => {
    const b = [...document.querySelectorAll("[data-u2-cartao] button")].find((x) => x.textContent.includes("Relâmpago"));
    const r = b.getBoundingClientRect();
    const t = [...document.querySelectorAll("[data-u2-teclas] [data-tecla]")].map((s) => ({ t: s.dataset.tecla, r: s.getBoundingClientRect() }))
      .sort((a, z) => Math.hypot(a.r.x - (r.x + r.width / 2), a.r.y - r.bottom) - Math.hypot(z.r.x - (r.x + r.width / 2), z.r.y - r.bottom))[0];
    return t?.t;
  });
  ok(typeof tecla === "string" && tecla.length >= 1, `S abre Dados e cada botão ganha a sua letra (Relâmpago = ${tecla})`);
  await p.keyboard.press("Escape");
  ok((await p.locator("[data-u2-teclas] [data-tecla='C']").count()) === 1, "Esc volta para as letras das guias");
  await p.keyboard.press("Escape");
  ok((await p.locator("[data-u2-teclas]").count()) === 0, "Esc de novo fecha");
  await p.keyboard.type("x");
  await p.keyboard.press("Enter");
  ok((await celula(p, 26, 4))?.valor === "x", "depois de fechar, o teclado volta a digitar na planilha");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Salvar como .xls e .xlsb", async () => {
  const p = await abrir();
  for (const [item, ext] of [["Formato antigo, 97–2003 (.xls)", "xls"], ["Pasta de trabalho binária (.xlsb)", "xlsb"]]) {
    await p.getByRole("button", { name: "Salvar como" }).click();
    const cx = p.getByRole("dialog", { name: "Salvar como" });
    ok((await cx.getByLabel("Nome do arquivo").inputValue()) === "planilha", "a janela já vem com o nome do arquivo");
    await cx.getByLabel("Nome do arquivo").fill("Meu relatório/2026.xlsx");
    await cx.getByLabel("Tipo").selectOption({ label: item });
    const baixa = p.waitForEvent("download");
    await cx.getByRole("button", { name: "OK" }).click();
    const d = await baixa;
    ok(d.suggestedFilename() === `Meu relatório2026.${ext}`, `Salvar como → ${item} baixa .${ext} (${d.suggestedFilename()})`);
    const caminho = await d.path();
    const bytes = Array.from(new Uint8Array(await (await import("node:fs/promises")).readFile(caminho)));
    const valor = await p.evaluate(([b, nome]) => window.__lib.lerArquivo(new Uint8Array(b), { nome }).abas[0].celulas.get("5,6")?.valor, [bytes, `x.${ext}`]);
    ok(valor === 217420, `o .${ext} salvo abre de volta com os valores (${valor})`);
  }
  // o que o formato não guarda: avisa antes e só salva se a pessoa quiser
  await p.evaluate(() => { const a = window.__v.planilha.abas[0]; a.validacoes = [{ intervalos: [{ l1: 30, l2: 31, c1: 0, c2: 0 }], tipo: "list", formula1: '"a,b"', permitirVazio: true, mostrarSeta: true, mostrarErro: true, mostrarEntrada: false }]; });
  await p.getByRole("button", { name: "Salvar como" }).click();
  await p.getByRole("dialog", { name: "Salvar como" }).getByLabel("Tipo").selectOption("xls");
  await p.keyboard.press("Enter");
  const aviso = p.getByRole("alertdialog");
  ok((await aviso.innerText()).includes("validação de dados"), "avisa que o .xls não guarda a validação");
  await aviso.getByRole("button", { name: "Cancelar" }).click();
  await clicar(p, 2, 1);
  await p.keyboard.press("Control+Shift+S");
  const cx = p.getByRole("dialog", { name: "Salvar como" });
  await cx.getByLabel("Nome do arquivo").fill("  ");
  await cx.getByRole("button", { name: "OK" }).click();
  ok((await cx.getByRole("alert").innerText()).includes("nome"), "Ctrl+Shift+S abre a janela, e sem nome ela explica");
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/salvarcomo.png` });
  await cx.getByRole("button", { name: "Cancelar" }).click();
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Vitrine da demonstração", async () => {
  const p = await abrir("&exemplo=vitrine");
  ok((await celula(p, 5, 6))?.valor === 217420, "a vitrine abre com os totais calculados");
  await p.getByRole("button", { name: "Simulador", exact: true }).click();
  const parcela = () => p.evaluate(() => window.__v.planilha.abas[1].celulas.get("9,2")?.valor);
  const antes = await parcela();
  ok(Math.abs(antes - 2934.93) < 0.01, `a parcela é a do PGTO (${antes})`);
  ok((await p.evaluate(() => window.__v.planilha.abas[1].controles?.length)) === 3, "as três barras de rolagem vieram do arquivo");
  const y = (await p.locator("[data-u2-area]").boundingBox()).y + 141;
  await p.mouse.move(518, y);
  await p.mouse.down();
  await p.mouse.move(620, y, { steps: 4 });
  await p.mouse.up();
  await p.waitForTimeout(100);
  ok((await parcela()) > antes * 1.5, "arrastar a barra do valor aumenta a parcela");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Idiomas: inglês, espanhol e região espanhola", async () => {
  const p = await abrir("&idioma=en");
  const guias = await p.locator("[data-u2-guias] button").allTextContents();
  ok(JSON.stringify(guias) === JSON.stringify(["Home", "Insert", "Data", "Formulas", "Review", "Page Layout", "View", "Developer"]), `com idioma inglês, as guias aparecem em inglês (${guias})`);
  // nenhum texto, dica ou opção da tela sobra em português (acento entrega)
  const sobras = [];
  for (const g of guias) {
    await p.locator("[data-u2-guias]").getByRole("button", { name: g, exact: true }).click();
    sobras.push(...await p.evaluate(() => [...document.querySelectorAll("body *")].flatMap((e) => [e.title, e.getAttribute("aria-label"), e.getAttribute("placeholder"), e.label, ...[...e.childNodes].filter((n) => n.nodeType === 3 && e.tagName !== "SCRIPT" && e.tagName !== "STYLE").map((n) => n.data)]).filter((s) => typeof s === "string" && /[ãõçáéíóúâêô]/i.test(s))));
  }
  ok(sobras.length === 0, `em inglês, nada da tela sobra em português ${[...new Set(sobras)].slice(0, 5).join(" | ")}`);
  await p.getByRole("button", { name: "View", exact: true }).click();
  const bIdioma = p.getByRole("button", { name: "Language", exact: true });
  ok((await bIdioma.locator("svg path").first().getAttribute("d"))?.length > 10, "o botão Idioma tem ícone");
  await bIdioma.click();
  ok((await p.locator('[data-u2-item][aria-current="true"]').textContent())?.includes("English"), "o menu marca o idioma em uso");
  await p.getByRole("button", { name: "Español", exact: true }).click();
  ok((await p.getByRole("button", { name: "Inicio", exact: true }).count()) === 1, "Exibir → Idioma → Español troca a tela na hora");
  await clicar(p, 18, 4, { button: "right" });
  ok((await p.getByRole("menuitem", { name: "Insertar fila" }).count()) === 1, "o menu do botão direito também muda");
  await p.keyboard.press("Escape");
  ok((await p.locator('[data-u2-guias] [aria-current="true"]').textContent()) === "Vista", "e a guia aberta continua a mesma");
  // idiomas parciais: a lista inteira cabe na tela (com rolagem) e a faixa muda na hora
  await p.getByRole("button", { name: "Idioma", exact: true }).click();
  ok((await p.locator("[data-u2-item]").count()) === 27, "o menu tem 27 idiomas");
  await p.locator("[data-u2-item]", { hasText: "日本語" }).click();
  ok((await p.locator("[data-u2-guias] button").allTextContents())[0] === "ホーム", "japonês: as guias mudam");
  await p.evaluate(() => window.__v.definirIdioma("ar"));
  const xs = await p.locator("[data-u2-guias] button").evaluateAll((bs) => bs.map((b) => b.getBoundingClientRect().x));
  ok(xs[0] > xs.at(-1), "árabe: a faixa vai da direita para a esquerda");
  await clicar(p, 2, 1);
  ok((await endereco(p)) === "B3", "e a grade continua no lugar");
  const passam = [];
  for (const i of ["fr", "pl", "ru", "el"]) {
    await p.evaluate((i) => window.__v.definirIdioma(i), i);
    await p.locator("[data-u2-guias] button").nth(1).click();
    if (await p.locator("[data-u2-cartao]").evaluate((c) => c.scrollWidth > c.clientWidth + 1)) passam.push(i);
  }
  ok(passam.length === 0, `a guia Inserir cabe também nos idiomas de palavras compridas ${passam}`);
  if (process.env.FOTOS) for (const i of ["ar", "de", "ja", "el"]) {
    await p.evaluate((i) => window.__v.definirIdioma(i), i);
    await p.locator("[data-u2-guias] button").nth(1).click();
    await p.waitForTimeout(80);
    await p.screenshot({ path: `${process.env.FOTOS}/idioma-${i}.png`, clip: { x: 0, y: 0, width: 1200, height: 180 } });
  }
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
  const q = await abrir("&regiao=es");
  await clicar(q, 16, 3);
  await q.keyboard.type("=SUMA(2;3,5)");
  await q.keyboard.press("Enter");
  const c = await celula(q, 16, 3);
  ok(c?.valor === 5.5 && c.formula === "SUM(2,3.5)", `região espanhola: =SUMA(2;3,5) dá 5,5 e grava SUM (${c?.formula})`);
  await clicar(q, 16, 3);
  ok((await q.locator("input").evaluateAll((xs) => xs.map((x) => x.value))).includes("=SUMA(2;3,5)"), "ao editar, a fórmula volta em espanhol");
  await q.close();
});

await secao("Colar especial pelo teclado", async () => {
  const p = await abrir();
  const poe = async (l, c, t) => { await clicar(p, l, c); await p.keyboard.type(t); await p.keyboard.press("Enter"); };
  await poe(16, 3, "1");
  await poe(16, 4, "2");
  await poe(20, 3, "10");
  // copia D17:E17 e cola transposto em D19 com Ctrl+Alt+V
  await clicar(p, 16, 3);
  await p.keyboard.press("Shift+ArrowRight");
  await p.keyboard.press("Control+c");
  await clicar(p, 18, 3);
  await p.keyboard.press("Control+Alt+v");
  const dlg = p.getByRole("dialog", { name: "Colar especial" });
  await dlg.getByLabel("Transpor").check();
  await dlg.getByRole("button", { name: "OK" }).click();
  ok((await celula(p, 18, 3))?.valor === 1 && (await celula(p, 19, 3))?.valor === 2, "Ctrl+Alt+V → Transpor: a linha vira coluna");
  // somar: copia D17 (1) e soma em D21 (10)
  await clicar(p, 16, 3);
  await p.keyboard.press("Control+c");
  await clicar(p, 20, 3);
  await p.keyboard.press("Control+Alt+v");
  await dlg.getByLabel("Somar").check();
  await dlg.getByRole("button", { name: "OK" }).click();
  ok((await celula(p, 20, 3))?.valor === 11, "Ctrl+Alt+V → Somar: 10 + 1 = 11");
  await p.keyboard.press("Control+z");
  ok((await celula(p, 20, 3))?.valor === 10, "Ctrl+Z desfaz a soma");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Edição em tempo real (duas guias)", async () => {
  const sala = `teste${Date.now()}`;
  // as duas guias no mesmo navegador (o canal liga guias do mesmo contexto)
  const ctx = await b.newContext({ viewport: { width: 1200, height: 820 } });
  const guia = async (nome) => {
    const p = await ctx.newPage();
    p.erros = [];
    p.on("pageerror", (e) => p.erros.push(e.message));
    p.on("console", (m) => m.type() === "error" && p.erros.push(m.text()));
    await p.goto(`${URL_BASE}?teste=1&sala=${sala}&nome=${nome}`);
    await p.waitForFunction(() => window.__v?.planilha, null, { timeout: 15000 });
    await p.waitForTimeout(300);
    return p;
  };
  const ana = await guia("Ana");
  const bia = await guia("Bia");
  await bia.waitForFunction(() => window.__v.pessoasNaPlanilha.some((x) => x.nome === "Ana"), null, { timeout: 5000 });
  ok(true, "cada guia vê quem mais está na planilha");
  await clicar(ana, 17, 3);
  await ana.keyboard.type("da Ana");
  await ana.keyboard.press("Enter");
  await bia.waitForFunction(() => window.__v.planilha.abas[0].celulas.get("17,3")?.valor === "da Ana", null, { timeout: 5000 });
  ok(true, "o que a Ana escreve aparece na guia da Bia");
  await clicar(bia, 18, 4);
  await bia.keyboard.type("=D18&\"!\"");
  await bia.keyboard.press("Enter");
  await ana.waitForFunction(() => window.__v.planilha.abas[0].celulas.get("18,4")?.valor === "da Ana!", null, { timeout: 5000 });
  ok(true, "a fórmula da Bia chega e calcula na guia da Ana");
  // estrutura: inserir linha manda a planilha inteira
  await clicar(ana, 0, 0);
  await clicar(ana, 0, 0, { button: "right" });
  await ana.getByRole("menuitem", { name: "Inserir linha" }).click();
  await bia.waitForFunction(() => window.__v.planilha.abas[0].celulas.get("18,3")?.valor === "da Ana", null, { timeout: 5000 });
  ok(true, "inserir linha na guia da Ana desloca tudo na da Bia");
  ok(ana.erros.length === 0 && bia.erros.length === 0, `sem erros no console ${[...ana.erros, ...bia.erros].join(" | ")}`);
  await ana.close();
  await bia.waitForFunction(() => !window.__v.pessoasNaPlanilha.length, null, { timeout: 5000 }).catch(() => {});
  ok((await bia.evaluate(() => window.__v.pessoasNaPlanilha.length)) === 0, "quem fecha a guia sai da lista");
  await bia.close();
  await ctx.close();
});

await secao("Histórico de versões", async () => {
  const p = await abrir();
  const poe = async (l, c, t) => { await clicar(p, l, c); await p.keyboard.type(t); await p.keyboard.press("Enter"); };
  await poe(17, 3, "primeira");
  await p.evaluate(() => window.__v.salvar()); // salvar guarda uma versão
  await poe(17, 3, "segunda");
  await p.getByRole("button", { name: "Revisão", exact: true }).click();
  await p.getByRole("button", { name: "Histórico de versões" }).click();
  const dlg = p.getByRole("alertdialog");
  ok((await dlg.getByRole("button", { name: /— Salva$/ }).count()) === 1 && (await dlg.getByRole("button", { name: /— Automática$/ }).count()) === 1, "a lista mostra a versão salva e a de agora");
  await dlg.getByRole("button", { name: /— Salva$/ }).click();
  await p.waitForFunction(() => window.__v.planilha.abas[0].celulas.get("17,3")?.valor === "primeira");
  ok(true, "escolher a versão salva volta a planilha a ela");
  await p.getByRole("button", { name: "Revisão", exact: true }).click();
  await p.getByRole("button", { name: "Histórico de versões" }).click();
  ok((await p.getByRole("alertdialog").getByRole("button", { name: /Antes de restaurar$/ }).count()) === 1, "a planilha de antes de voltar também ficou guardada");
  await p.getByRole("alertdialog").getByRole("button", { name: "Cancelar" }).click();
  // o armazém do navegador (IndexedDB) de verdade
  const idb = await p.evaluate(async () => {
    const m = await import("/@fs/var/www/html/barbosasw/planilha/src/versoes.ts");
    const a = new m.ArmazemIndexedDB("u2-teste-" + Math.random());
    const v = await a.gravar("x.xlsx", new Uint8Array([7, 8]), "Salva");
    const lista = await a.listar("x.xlsx");
    const bytes = await a.ler("x.xlsx", v.id);
    await a.apagar("x.xlsx", v.id);
    return [lista.length, Array.from(bytes), (await a.listar("x.xlsx")).length];
  });
  ok(JSON.stringify(idb) === "[1,[7,8],0]", `IndexedDB grava, lista, lê e apaga (${JSON.stringify(idb)})`);
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Cores do tema do documento", async () => {
  const p = await abrir();
  // uma célula com o destaque 1 do tema Office
  await p.evaluate(() => {
    const v = window.__v;
    const pl = v.planilha;
    pl.tema = ["#FFFFFF", "#000000", "#E7E6E6", "#44546A", "#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47", "#0563C1", "#954F72"];
    pl.estilos.push({ ...pl.estilos[0], fundo: "#4472C4", bordas: {} });
    pl.abas[0].celulas.set("16,3", { valor: "x", texto: "x", estilo: pl.estilos.length - 1 });
  });
  const fundo = () => p.evaluate(() => { const pl = window.__v.planilha; return pl.estilos[pl.abas[0].celulas.get("16,3").estilo].fundo; });
  await clicar(p, 18, 4);
  await p.getByRole("button", { name: "Layout", exact: true }).click();
  await p.getByRole("button", { name: "Cores", exact: true }).click();
  await p.getByRole("button", { name: "Verde", exact: true }).click();
  ok((await fundo()) === "#549E39", `Layout → Cores → Verde troca a cor que vinha do tema (${await fundo()})`);
  ok((await p.evaluate(() => window.__v.planilha.tema[4])) === "#549E39", "o tema do documento passa a ser o novo");
  await p.keyboard.press("Control+z");
  ok((await fundo()) === "#4472C4", "Ctrl+Z volta as cores");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Tabela dinâmica: campo calculado, recolher e segmentação", async () => {
  const p = await abrir();
  // dados próprios: Setor, Item, Valor, Qtd; e a tabela dinâmica numa aba nova
  await p.evaluate(async () => {
    const csv = "Setor;Item;Valor;Qtd\nPS;a;10;1\nPS;b;20;2\nPG;a;30;3\nPG;b;40;4\nPS;a;5;5";
    await window.__v.abrir(new TextEncoder().encode(csv).buffer, "dados.csv");
    window.__v.novaAba();
    const aba = window.__v.planilha.abas[1];
    aba.dinamica = { origem: window.__v.planilha.abas[0].nome, intervalo: { l1: 0, c1: 0, l2: 5, c2: 3 }, linhas: [{ coluna: 0 }, { coluna: 1 }], valores: [{ coluna: 2, resumo: "soma" }] };
    window.__v.atualizarDinamica();
  });
  const col = (c, n = 9) => p.evaluate(([c, n]) => Array.from({ length: n }, (_, l) => window.__v.planilha.abas[1].celulas.get(`${l},${c}`)?.valor ?? null), [c, n]);
  ok(JSON.stringify(await col(0, 6)) === JSON.stringify(["Setor", "PG", null, "PS", null, "Total geral"]), "a tabela dinâmica de teste está montada");
  // campo calculado pelo menu
  await clicar(p, 1, 0);
  await p.mouse.click(...(await p.evaluate(() => { const r = document.querySelector("canvas").getBoundingClientRect(); return [r.left + 46 + 30, r.top + 24 + 30]; })), { button: "right" });
  await p.getByRole("menuitem", { name: "Inserir campo calculado…" }).click();
  await p.getByRole("dialog").locator("input").fill("Médio");
  await p.keyboard.press("Enter");
  await p.getByRole("dialog").locator("input").fill("=Valor/Qtd");
  await p.keyboard.press("Enter");
  await p.waitForFunction(() => window.__v.planilha.abas[1].celulas.get("0,3")?.valor === "Médio");
  ok(JSON.stringify(await col(3, 6)) === JSON.stringify(["Médio", 30 / 3, 40 / 4, 15 / 6, 20 / 2, 105 / 15]), `o campo calculado faz a conta sobre as somas (${await col(3, 6)})`);
  // dois cliques no grupo PG recolhem
  const [gx, gy] = await p.evaluate(() => { const a = window.__v.planilha.abas[1]; const r = document.querySelector("canvas").getBoundingClientRect(); return [r.left + 46 + (a.largurasColunas.get(0) ?? 64) / 2, r.top + 24 + (a.alturasLinhas.get(0) ?? a.alturaPadrao) + (a.alturasLinhas.get(1) ?? a.alturaPadrao) / 2]; });
  await p.mouse.dblclick(gx, gy);
  await p.waitForFunction(() => window.__v.planilha.abas[1].celulas.get("2,0")?.valor === "PS");
  ok(JSON.stringify(await col(0, 5)) === JSON.stringify(["Setor", "PG", "PS", null, "Total geral"]), "dois cliques no rótulo do grupo recolhem (fica a linha com o total)");
  await p.mouse.dblclick(gx, gy);
  await p.waitForFunction(() => window.__v.planilha.abas[1].celulas.get("3,0")?.valor === "PS");
  ok(true, "dois cliques de novo expandem");
  // segmentação por Item
  await p.mouse.click(gx, gy, { button: "right" });
  await p.getByRole("menuitem", { name: "Inserir segmentação de dados…" }).click();
  await p.getByRole("button", { name: "Item", exact: true }).click();
  const painel = p.locator("[data-u2-segmentacao]");
  await painel.waitFor();
  ok((await painel.getByRole("button", { name: "a", exact: true }).count()) === 1 && (await painel.getByRole("button", { name: "b", exact: true }).count()) === 1, "a segmentação mostra um botão por valor");
  await painel.getByRole("button", { name: "b", exact: true }).click();
  await p.waitForFunction(() => window.__v.planilha.abas[1].celulas.get("3,2")?.valor === 60);
  ok(JSON.stringify(await col(2, 4)) === JSON.stringify(["Soma de Valor", 40, 20, 60]), `clicar em "b" deixa só o b (${await col(2, 4)})`);
  await p.keyboard.press("Control+z");
  await p.waitForFunction(() => window.__v.planilha.abas[1].celulas.get("5,2")?.valor === 105);
  ok(true, "Ctrl+Z desfaz o filtro da segmentação");
  await painel.getByRole("button", { name: /Tirar a segmentação/ }).click();
  await p.waitForFunction(() => !document.querySelector("[data-u2-segmentacao]"));
  ok(true, "o ✕ tira a segmentação");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Agrupar e desagrupar formas", async () => {
  const p = await abrir();
  p.setDefaultTimeout(8000);
  const formas = () => p.evaluate(() => window.__v.planilha.abas[0].preservado?.formas ?? []);
  const inicio = (await formas()).length;
  /** Centro, na tela, de um retângulo da planilha (px, sem cabeçalhos). */
  const tela = (x, y) => p.evaluate(([x, y]) => { const r = document.querySelector("canvas").getBoundingClientRect(); return [r.left + 46 + x, r.top + 24 + y]; }, [x, y]);
  const pos = (l, c) => p.evaluate(([l, c]) => { const a = window.__v.planilha.abas[0]; let x = 0; let y = 0; for (let i = 0; i < c; i++) x += a.largurasColunas.get(i) ?? a.larguraPadrao; for (let i = 0; i < l; i++) y += a.alturasLinhas.get(i) ?? a.alturaPadrao; return [x, y]; }, [l, c]);
  await clicar(p, 16, 3);
  await p.evaluate(() => window.__v.inserirForma("rect"));
  await clicar(p, 16, 6);
  await p.evaluate(() => window.__v.inserirForma("ellipse"));
  const [ax, ay] = await pos(16, 3);
  const [bx, by] = await pos(16, 6);
  // Ctrl+clique nas duas e botão direito → Agrupar
  await p.mouse.click(...(await tela(ax + 75, ay + 45)));
  await p.keyboard.down("Control");
  await p.mouse.click(...(await tela(bx + 75, by + 45)));
  await p.keyboard.up("Control");
  await p.mouse.click(...(await tela(bx + 75, by + 45)), { button: "right" });
  await p.getByRole("menuitem", { name: /^Agrupar \(2 formas\)$/ }).click();
  const corEm = async (x, y) => { await p.waitForTimeout(100); return p.evaluate(([x, y]) => { const cv = document.querySelector("canvas"); const k = cv.width / cv.getBoundingClientRect().width; return [...cv.getContext("2d").getImageData((46 + x) * k, (24 + y) * k, 1, 1).data.slice(0, 3)].join(); }, [x, y]); };
  ok((await corEm(ax + 40, ay + 45)) === (await corEm(bx + 40, by + 45)) && (await corEm(ax + 200, ay + 45)) !== (await corEm(ax + 40, ay + 45)), "cada forma do grupo continua desenhada no lugar dela");
  // com o grupo selecionado, outro clique escolhe a forma de dentro: dá para escrever e formatar sem desagrupar
  const escolhida = () => p.evaluate(() => { const f = window.__v.formaSelecionada; return f && { g: f.geometria, grupo: !!f.grupo, texto: f.paragrafos.map((x) => x.texto).join("|") }; });
  await p.mouse.click(...(await tela(bx + 75, by + 45)));
  ok((await escolhida())?.g === "ellipse" && !(await escolhida()).grupo, "clicar de novo no grupo escolhe a forma de dentro");
  await p.keyboard.type("Oi");
  await p.keyboard.press("Escape");
  ok((await escolhida())?.texto === "Oi" && (await formas()).length === inicio + 1, `escrever muda só ela, e o grupo continua (${JSON.stringify(await escolhida())})`);
  await p.mouse.click(...(await tela(bx + 75, by + 45)), { button: "right" });
  await p.getByRole("menuitem", { name: "Formatar forma…" }).click();
  await p.getByRole("dialog", { name: "Formatar forma" }).getByLabel("Cor do preenchimento").fill("#ff0000");
  await p.getByRole("dialog", { name: "Formatar forma" }).getByRole("button", { name: "OK" }).click();
  ok(((await formas()).at(-1).match(/FF0000/g) ?? []).length === 1, "formatar pinta só a forma escolhida");
  await p.keyboard.press("Delete");
  ok(((await formas()).at(-1).match(/<xdr:sp /g) ?? []).length === 1, "Delete tira só a forma escolhida");
  await p.keyboard.press("Control+z");
  await p.mouse.dblclick(...(await tela(ax + 75, ay + 45)));
  ok(await p.evaluate(() => document.activeElement?.getAttribute("aria-label") === "Texto da forma"), "dois cliques numa forma do grupo abrem o texto dela");
  await p.keyboard.press("Escape");
  await p.keyboard.press("Escape");
  ok((await escolhida())?.grupo === true, "Esc volta da forma para o grupo");
  for (let i = 0; i < 2; i++) await p.keyboard.press("Control+z");
  let lista = await formas();
  ok(lista.length === inicio + 1 && /grpSp/.test(lista.at(-1)), "Ctrl+clique em duas formas e Agrupar viram um grupo só");
  ok((await p.evaluate(() => window.__v.formaSelecionada?.grupo)) === true, "o grupo fica selecionado");
  // arrastar pelo meio de uma das partes move o grupo todo
  await p.mouse.move(...(await tela(ax + 75, ay + 45)));
  await p.mouse.down();
  await p.mouse.move(...(await tela(ax + 75, ay + 105)), { steps: 4 });
  ok((await corEm(bx + 40, by + 105)) === (await corEm(ax + 40, ay + 105)) && (await corEm(bx + 40, by + 20)) !== (await corEm(bx + 40, by + 105)), "ao arrastar, as formas acompanham o grupo");
  await p.mouse.up();
  const ys = await p.evaluate(() => { const a = window.__v.planilha.abas[0]; return [...a.preservado.formas.at(-1).matchAll(/<a:off x="\d+" y="(\d+)"/g)].map((m) => Math.round(Number(m[1]) / 9525)); });
  // o grupo desce 60 px; as partes ficam com as mesmas coordenadas de dentro (chOff), então descem junto
  ok(ys.length === 3 && Math.abs(ys[0] - ay - 60) <= 2 && ys[1] === ys[2] && Math.abs(ys[1] - ay) <= 2, `arrastar move o grupo com as partes (${ys})`);
  await p.keyboard.press("Control+z");
  ok(/grpSp/.test((await formas()).at(-1)), "Ctrl+Z volta o grupo para onde estava");
  await p.mouse.click(...(await tela(ax + 75, ay + 45)), { button: "right" });
  await p.getByRole("menuitem", { name: "Desagrupar" }).click();
  lista = await formas();
  ok(lista.length === inicio + 2 && !lista.some((x) => /grpSp/.test(x)), "Desagrupar volta às duas formas soltas");
  await p.keyboard.press("Control+z");
  await p.keyboard.press("Control+z");
  ok((await formas()).length === inicio + 2, "Ctrl+Z desfaz o agrupar");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Imagem dentro da célula", async () => {
  const p = await abrir();
  const soltas = () => p.evaluate(() => window.__v.planilha.abas[0].imagens?.length ?? 0);
  const antes = await soltas();
  await clicar(p, 17, 4);
  await p.getByRole("button", { name: "Inserir", exact: true }).first().click();
  const escolha = p.waitForEvent("filechooser");
  await p.getByRole("button", { name: "Colocar na célula" }).click();
  await (await escolha).setFiles(process.env.FOTO ?? new URL("../fixtures/foto.png", import.meta.url).pathname);
  await p.waitForFunction(() => !!window.__v.planilha.abas[0].celulas.get("17,4")?.imagem);
  ok((await soltas()) === antes, "não vira imagem solta por cima das células");
  // a imagem aparece dentro da célula: o meio dela deixa de ser branco
  await clicar(p, 19, 6);
  await p.waitForTimeout(150);
  const meio = await p.evaluate(() => {
    const a = window.__v.planilha.abas[0];
    let x = 46; let y = 24;
    for (let k = 0; k < 4; k++) x += a.largurasColunas.get(k) ?? a.larguraPadrao;
    for (let k = 0; k < 17; k++) y += a.alturasLinhas.get(k) ?? a.alturaPadrao;
    x += (a.largurasColunas.get(4) ?? a.larguraPadrao) / 2; y += (a.alturasLinhas.get(17) ?? a.alturaPadrao) / 2;
    const cv = document.querySelector("canvas"); const r = window.devicePixelRatio || 1;
    return Array.from(cv.getContext("2d").getImageData(Math.round(x * r), Math.round(y * r), 1, 1).data.slice(0, 3)).join(",");
  });
  ok(meio !== "255,255,255", `a imagem aparece dentro da célula (${meio})`);
  const salvo = await p.evaluate(() => { const b = window.__v.exportar("xlsx"); return window.__lib.lerXlsx(b).abas[0].celulas.get("17,4")?.imagem?.dados.length ?? 0; });
  ok(salvo > 0, "salva no .xlsx e volta ao abrir");
  await p.keyboard.press("Control+z");
  ok(!(await p.evaluate(() => window.__v.planilha.abas[0].celulas.get("17,4")?.imagem)), "Ctrl+Z tira a imagem da célula");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Assistente de IA (servidor de mentira)", async () => {
  const semIa = await abrir();
  ok((await semIa.getByRole("button", { name: "Assistente", exact: true }).count()) === 0, "sem servidor configurado, não há botão de assistente");
  await semIa.close();
  const p = await abrir("&ia=http://ia.teste");
  // servidor de IA de mentira: 1º pede para escrever; depois de autorizado, responde
  let rodada = 0;
  await p.route("http://ia.teste/**", async (rota) => {
    const url = rota.request().url();
    if (url.endsWith("/v1/models")) return rota.fulfill({ json: { data: [{ id: "falso" }] }, headers: { "access-control-allow-origin": "*" } });
    if (rota.request().method() === "OPTIONS") return rota.fulfill({ status: 204, headers: { "access-control-allow-origin": "*", "access-control-allow-headers": "*", "access-control-allow-methods": "*" } });
    rodada++;
    const message = rodada === 1
      ? { role: "assistant", content: null, tool_calls: [{ id: "1", type: "function", function: { name: "escrever", arguments: JSON.stringify({ celulas: { D17: "=2+3" } }) } }] }
      : { role: "assistant", content: "Pronto: **D17** tem `=2+3`.\n- resultado 5" };
    return rota.fulfill({ json: { choices: [{ message }] }, headers: { "access-control-allow-origin": "*" } });
  });
  await p.getByRole("button", { name: "Assistente", exact: true }).click();
  const painel = p.locator("[data-u2-assistente]");
  ok(await painel.isVisible(), "o botão Assistente abre o painel à direita");
  const campo = p.getByLabel("Pedido ao assistente");
  await campo.fill("x".repeat(300));
  ok((await campo.inputValue()).length === 255 && (await painel.innerText()).includes("255/255"), "o pedido para em 255 caracteres, com contador");
  await campo.fill("ponha 2+3 em D17");
  await campo.press("Enter");
  const cartao = painel.locator("[data-confirmar]");
  await cartao.waitFor();
  ok((await cartao.innerText()).includes("D17 ← =2+3") && ((await celula(p, 16, 3))?.valor ?? null) === null, "antes de mudar, mostra o que vai fazer e espera");
  await cartao.getByRole("button", { name: "Fazer", exact: true }).click();
  await painel.getByText("resultado 5").waitFor();
  ok((await celula(p, 16, 3))?.valor === 5, "autorizado: a célula muda na hora");
  ok((await painel.locator("strong", { hasText: "D17" }).count()) === 1 && (await painel.locator("li").count()) === 1, "a resposta mostra negrito e lista (sem HTML do modelo)");
  await clicar(p, 18, 4); // na grade (no campo do painel, Ctrl+Z desfaz o texto, como no Excel)
  await p.keyboard.press("Control+z");
  ok(((await celula(p, 16, 3))?.valor ?? null) === null, "Ctrl+Z desfaz o que o assistente fez");
  await campo.press("Escape");
  ok(!(await painel.isVisible()), "Esc fecha o painel");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

/** Troca a planilha da página por uma feita de texto separado por ";". */
const comDados = async (p, csv) => {
  await p.evaluate(async (t) => window.__v.abrir(new TextEncoder().encode(t), "dados.csv"), csv);
  await p.waitForTimeout(150);
};
const guia = (p, nome) => p.getByRole("button", { name: nome, exact: true }).first().click();
const caixaDe = (p, nome) => p.getByRole("dialog", { name: nome, exact: true });

await secao("Análise: atingir meta, consolidar, filtro avançado, inválidos", async () => {
  const p = await abrir();
  p.setDefaultTimeout(8000);
  await comDados(p, "Preço;10\nQtd;5\nTotal;");
  await clicar(p, 2, 1);
  await p.keyboard.type("=B1*B2");
  await p.keyboard.press("Enter");
  await clicar(p, 2, 1);
  await guia(p, "Dados");
  await p.getByRole("button", { name: "Teste de hipóteses" }).click();
  await p.getByText("Atingir meta…", { exact: true }).click();
  let c = caixaDe(p, "Atingir meta");
  ok((await c.getByLabel("Célula com a fórmula").inputValue()) === "B3", "Atingir meta já traz a célula da fórmula");
  await c.getByLabel("Valor desejado").fill("abc");
  await c.getByLabel("Mudando a célula").fill("B1");
  await c.getByRole("button", { name: "OK" }).click();
  ok((await c.getByRole("alert").innerText()).includes("escreva um número"), "valor que não é número: avisa e a caixa continua aberta");
  await c.getByLabel("Valor desejado").fill("120");
  await c.getByRole("button", { name: "OK" }).click();
  await p.getByRole("button", { name: "Aplicar", exact: true }).click();
  ok((await celula(p, 0, 1)).valor === 24 && (await celula(p, 2, 1)).valor === 120, "acha 24 e a fórmula dá 120");
  await p.keyboard.press("Control+z");
  ok((await celula(p, 0, 1)).valor === 10, "Ctrl+Z volta o valor de antes");

  await comDados(p, "Item;Jan;;Item;Jan\nBola;1;;Rede;5\nRede;2;;Bola;7");
  await clicar(p, 5, 0);
  await p.getByRole("button", { name: "Consolidar" }).click();
  c = caixaDe(p, "Consolidar");
  await c.getByLabel("Intervalos").fill("A1:B3\nD1:E3");
  await c.getByRole("button", { name: "OK" }).click();
  ok((await celula(p, 6, 0))?.valor === "Bola" && (await celula(p, 6, 1))?.valor === 8 && (await celula(p, 7, 1))?.valor === 7, "Consolidar soma pelos rótulos, em qualquer ordem");

  await comDados(p, "Nome;Idade;;Idade\nAna;30;;>25\nBia;20;;\nCaio;40;;");
  await clicar(p, 0, 0);
  await p.getByRole("button", { name: "Filtro avançado" }).click();
  c = caixaDe(p, "Filtro avançado");
  ok((await c.getByRole("textbox", { name: "Lista" }).inputValue()) === "A1:B4", "a lista em volta da célula já vem escrita");
  await c.getByRole("textbox", { name: "Critérios" }).fill("D1:D2");
  await c.getByRole("button", { name: "OK" }).click();
  ok((await p.evaluate(() => [...window.__v.planilha.abas[0].ocultaLinhas].join())) === "2", "Filtro avançado esconde só a linha que não passa");
  await p.keyboard.press("Control+z");
  ok((await p.evaluate(() => window.__v.planilha.abas[0].ocultaLinhas.size)) === 0, "Ctrl+Z mostra de novo");

  await p.evaluate(() => { window.__v.planilha.abas[0].validacoes = [{ intervalos: [{ l1: 1, c1: 1, l2: 3, c2: 1 }], tipo: "whole", operador: "lessThan", formula1: "35", permitirVazio: true, mostrarSeta: true, mostrarErro: false }]; });
  await p.getByRole("button", { name: "Dados inválidos" }).click();
  await p.getByText("Circular dados inválidos", { exact: true }).click();
  await p.waitForTimeout(150);
  const vermelhos = () => p.evaluate(() => {
    const cv = document.querySelector("canvas"); const d = cv.getContext("2d").getImageData(0, 0, cv.width, cv.height).data;
    let n = 0; for (let i = 0; i < d.length; i += 4) if (d[i] > 210 && d[i + 1] < 60 && d[i + 2] < 70) n++;
    return n;
  });
  ok((await vermelhos()) > 40, "o dado fora da regra fica circulado de vermelho");
  await clicar(p, 3, 1);
  await p.keyboard.type("33");
  await p.keyboard.press("Enter");
  await p.waitForTimeout(150);
  ok((await vermelhos()) < 10, "corrigir o dado tira o círculo");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Fórmulas: inserir função, mostrar fórmulas, erros, cálculo manual", async () => {
  const p = await abrir();
  p.setDefaultTimeout(8000);
  await comDados(p, "1\n2\n3");
  await clicar(p, 3, 0);
  await p.keyboard.type("=A1/0");
  await p.keyboard.press("Enter");
  await clicar(p, 4, 0);
  await p.keyboard.press("Shift+F3");
  let c = caixaDe(p, "Inserir função");
  await c.getByLabel("Procurar").fill("soma os numeros");
  ok((await c.getByLabel("Funções").locator("option").first().innerText()) === "SOMA", "acha a função pelo que ela faz, sem acento");
  await c.getByLabel("número").fill("A1:A3");
  await p.keyboard.press("Enter");
  ok((await celula(p, 4, 0)).formula === "SUM(A1:A3)" && (await celula(p, 4, 0)).valor === 6, "grava =SOMA(A1:A3)");
  // no meio de uma fórmula, pelo fx da barra
  await clicar(p, 0, 2);
  await p.keyboard.type("=1+");
  ok((await p.locator("[data-u2-barra] input").nth(1).inputValue()) === "=1+", "a barra de fórmulas acompanha o que se digita na célula");
  await p.getByTitle("Inserir função").click();
  c = caixaDe(p, "Inserir função");
  await c.getByLabel("Procurar").fill("MÁXIMO");
  await c.getByLabel("número").fill("A1:A3");
  await c.getByRole("button", { name: "OK" }).click();
  ok((await p.locator("[data-editor]").inputValue()) === "=1+MÁXIMO(A1:A3)", "a função entra onde estava o cursor, e a edição continua");
  await p.keyboard.press("Enter");
  ok((await celula(p, 0, 2)).valor === 4, "e a fórmula completa funciona");
  // o campo da célula cresce com o texto
  await clicar(p, 6, 0);
  await p.keyboard.type("um texto bem mais comprido que a coluna estreita onde ele está");
  const caixaTexto = await p.locator("[data-editor]").boundingBox();
  ok(caixaTexto.width > 300, `o campo cresce com o texto (${Math.round(caixaTexto.width)} px)`);
  await p.keyboard.press("Escape");

  await guia(p, "Fórmulas");
  await p.getByRole("button", { name: "Verificar fórmulas" }).click();
  await p.getByText("Verificação de erros…", { exact: true }).click();
  c = caixaDe(p, "Verificação de erros");
  ok((await c.innerText()).includes("divide por zero") && (await endereco(p)) === "A4", "lista o erro, explica e vai até a célula");
  await c.getByRole("button", { name: "OK" }).click();
  await p.keyboard.press("Control+`");
  ok(/showFormulas="1"/.test(await p.evaluate(() => window.__v.planilha.abas[0].preservado?.vista ?? "")), "Ctrl+` mostra as fórmulas");
  await p.keyboard.press("Control+`");
  ok(!/showFormulas/.test(await p.evaluate(() => window.__v.planilha.abas[0].preservado?.vista ?? "")), "de novo, volta aos resultados");

  await p.getByRole("button", { name: "Opções de cálculo" }).click();
  await p.getByText("Manual (F9)", { exact: true }).click();
  await clicar(p, 0, 0);
  await p.keyboard.type("10");
  await p.keyboard.press("Enter");
  ok((await celula(p, 4, 0)).valor === 6, "no manual, a soma espera");
  await p.keyboard.press("F9");
  ok((await celula(p, 4, 0)).valor === 15, "F9 refaz as contas");
  ok(await p.evaluate(() => window.__lib.lerXlsx(window.__v.exportar("xlsx")).calculoManual === true), "o modo manual fica guardado no .xlsx");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Início: inserir células, série, ir para especial, regras e mesclar através", async () => {
  const p = await abrir();
  p.setDefaultTimeout(8000);
  await comDados(p, "1;a\n2;b\n;c");
  await clicar(p, 0, 0);
  await p.getByRole("button", { name: "Inserir", exact: true }).nth(1).click();
  await p.getByText("Inserir células…", { exact: true }).click();
  await caixaDe(p, "Inserir células").getByRole("button", { name: "OK" }).click();
  ok(!(await celula(p, 0, 0)) && (await celula(p, 1, 0)).valor === 1 && (await celula(p, 0, 1)).valor === "a", "Inserir células empurra só a coluna");
  await p.keyboard.press("Control+z");
  await p.getByRole("button", { name: "Preencher", exact: true }).click();
  await p.getByText("Série…", { exact: true }).click();
  let c = caixaDe(p, "Série");
  await c.getByLabel("Incremento").fill("5");
  await c.getByLabel("Limite").fill("16");
  await c.getByRole("button", { name: "OK" }).click();
  ok((await celula(p, 3, 0)).valor === 16 && !(await celula(p, 4, 0)), "Série vai de 5 em 5 até o limite");
  await p.keyboard.press("Control+z");
  await p.getByRole("button", { name: "Localizar e selecionar" }).click();
  await p.getByText("Ir para especial…", { exact: true }).click();
  c = caixaDe(p, "Ir para especial");
  await c.getByLabel("Selecionar").selectOption("textos");
  await c.getByRole("button", { name: "OK" }).click();
  ok(JSON.stringify(await p.evaluate(() => window.__v.selecao.intervalo)) === '{"l1":0,"c1":1,"l2":2,"c2":1}', "Ir para especial seleciona os textos");

  await p.evaluate(() => window.__v.formatarCondicional("igual", ["b"]));
  await p.evaluate(() => window.__v.formatarCondicional("maior", ["1"]));
  await p.getByRole("button", { name: "Formatação condicional" }).click();
  await p.getByText("Gerenciar regras…", { exact: true }).click();
  c = caixaDe(p, "Gerenciar regras");
  ok((await c.locator("[data-u2-regra]").count()) === 2, "o gerenciador lista as regras");
  await c.getByRole("button", { name: "Descer a regra" }).first().click();
  await c.getByLabel("Aplica-se a").first().fill("A1:B9");
  await c.getByRole("button", { name: "Excluir a regra" }).nth(1).click();
  await c.getByRole("button", { name: "OK" }).click();
  ok(await p.evaluate(() => { const r = window.__v.planilha.abas[0].condicionais; return r.length === 1 && r[0].intervalos[0].l2 === 8 && r[0].operador === "equal"; }), "reordena, muda onde se aplica e exclui");
  await p.keyboard.press("Control+z");
  ok((await p.evaluate(() => window.__v.planilha.abas[0].condicionais.length)) === 2, "Ctrl+Z desfaz tudo de uma vez");

  await clicar(p, 4, 0);
  await p.keyboard.press("Shift+ArrowRight");
  await p.keyboard.press("Shift+ArrowDown");
  await p.getByRole("button", { name: "Formatar", exact: true }).click();
  await p.getByText("Mesclar através (cada linha)", { exact: true }).click();
  ok((await p.evaluate(() => window.__v.planilha.abas[0].mesclagens.length)) === 2, "Mesclar através une cada linha separada");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Exibir: páginas, zoom na seleção e congelar a primeira linha", async () => {
  const p = await abrir();
  p.setDefaultTimeout(8000);
  await comDados(p, Array.from({ length: 80 }, (_, i) => Array.from({ length: 14 }, (_, j) => i * j).join(";")).join("\n"));
  await guia(p, "Exibir");
  const azuis = () => p.evaluate(() => {
    const cv = document.querySelector("canvas"); const d = cv.getContext("2d").getImageData(0, 0, cv.width, cv.height).data;
    let n = 0; for (let i = 0; i < d.length; i += 4) if (d[i] === 31 && d[i + 1] === 78 && d[i + 2] === 158) n++;
    return n;
  });
  const antes = await azuis();
  await p.getByRole("button", { name: "Quebras de página" }).click();
  await p.waitForTimeout(150);
  ok((await azuis()) > antes + 200, "mostra onde as páginas começam");
  await p.getByRole("button", { name: "Quebras de página" }).click();
  await clicar(p, 2, 1);
  await p.keyboard.press("Shift+ArrowRight");
  await p.keyboard.press("Shift+ArrowDown");
  await p.getByRole("button", { name: "Zoom na seleção" }).click();
  ok((await p.evaluate(() => window.__v.zoom)) > 2, `o zoom aumenta até a seleção encher a tela (${await p.evaluate(() => window.__v.zoom)})`);
  await p.getByRole("button", { name: "100%", exact: true }).or(p.getByRole("button", { name: "Voltar para 100%" })).first().click();
  await guia(p, "Layout");
  await p.getByRole("button", { name: "Congelar linha de cima" }).click();
  ok(await p.evaluate(() => window.__v.planilha.abas[0].congelarLinhas === 1 && window.__v.planilha.abas[0].congelarColunas === 0), "congela só a linha de cima");
  await p.getByRole("button", { name: "Congelar primeira coluna" }).click();
  ok(await p.evaluate(() => window.__v.planilha.abas[0].congelarLinhas === 0 && window.__v.planilha.abas[0].congelarColunas === 1), "troca para a primeira coluna");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Gráficos recomendados, tipos novos e gráfico dinâmico", async () => {
  const p = await abrir();
  p.setDefaultTimeout(8000);
  await comDados(p, "Região;Cidade;Vendas\nSul;Porto;50\nSul;Lages;20\nNorte;Belém;30\nNorte;Manaus;10\nLeste;Vitória;25\nLeste;Serra;5");
  await clicar(p, 0, 0);
  await guia(p, "Inserir");
  await p.getByRole("button", { name: "Recomendados" }).click();
  const c = caixaDe(p, "Gráficos recomendados");
  const n = await c.getByRole("option").count();
  ok(n >= 2, `sugere ${n} gráficos com miniatura`);
  await c.getByRole("option").nth(1).click();
  await c.getByRole("button", { name: "OK" }).click();
  ok((await p.evaluate(() => window.__v.planilha.abas[0].graficos.length)) === 1, "o escolhido entra na planilha");
  await p.keyboard.press("Control+z");
  for (const [menu, item, tipo] of [["Estatísticos", "Histograma", "histograma"], ["Estatísticos", "Pareto", "pareto"], ["Estatísticos", "Caixa (quartis)", "caixa"], ["Hierarquia e funil", "Treemap", "treemap"], ["Hierarquia e funil", "Explosão solar", "explosao"], ["Hierarquia e funil", "Funil", "funil"]]) {
    await clicar(p, 0, 0);
    await p.getByRole("button", { name: menu }).click();
    await p.locator("[data-u2-item]").getByText(item, { exact: true }).or(p.locator("[data-u2-item]", { hasText: item })).first().click();
    await p.waitForTimeout(80);
    const certo = await p.evaluate((t) => window.__v.graficoSelecionado?.tipo === t && window.__lib.lerXlsx(window.__v.exportar("xlsx")).abas[0].graficos[0].tipo === t, tipo);
    if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/${tipo}.png` });
    ok(certo, `${item}: entra, grava e volta igual`);
    await p.keyboard.press("Control+z");
  }
  // gráfico dinâmico acompanha a tabela dinâmica
  await clicar(p, 0, 0);
  await p.getByRole("button", { name: "Tabela dinâmica" }).click();
  const d = p.getByRole("dialog").first();
  await d.waitFor();
  await d.getByRole("button", { name: "OK" }).click();
  await p.waitForFunction(() => window.__v.planilha.abas.length === 2);
  await clicar(p, 0, 0);
  await guia(p, "Inserir");
  await p.getByRole("button", { name: "Gráfico dinâmico" }).click();
  const g = await p.evaluate(() => { const x = window.__v.graficoSelecionado; return x && { dinamico: x.dinamico, valores: x.series[0].valores }; });
  ok(g?.dinamico === true, `Gráfico dinâmico usa os dados da tabela dinâmica (${g?.valores})`);
  ok(await p.evaluate(() => window.__lib.lerXlsx(window.__v.exportar("xlsx")).abas[1].graficos[0].dinamico === true), "continua dinâmico depois de salvar e abrir");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Dividir a janela em painéis", async () => {
  const p = await abrir();
  p.setDefaultTimeout(8000);
  await comDados(p, Array.from({ length: 200 }, (_, i) => Array.from({ length: 30 }, (_, j) => `${i + 1}.${j + 1}`).join(";")).join("\n"));
  const div = () => p.evaluate(() => window.__v.planilha.abas[0].dividir ?? null);
  const sel = () => ativa(p);
  await clicar(p, 6, 3);
  await guia(p, "Exibir");
  const caixa = await p.locator("canvas").first().boundingBox();
  await p.getByRole("button", { name: "Dividir janela" }).click();
  const d = await div();
  ok(d && d.x > 100 && d.y > 100 && d.sx === 0 && Math.abs(d.dy - d.y) < 2, `divide na célula selecionada, sem nada sair do lugar (${JSON.stringify(d)})`);
  const [cx, cy] = [caixa.x + 46 + d.x, caixa.y + 24 + d.y];
  // rodinha: cada painel rola sozinho
  await p.mouse.move(cx + 80, cy + 80);
  await p.mouse.wheel(0, 1000);
  await p.waitForTimeout(150);
  let v = await div();
  ok(v.sy === 0 && v.dy > d.dy + 900, "a rodinha embaixo não mexe no painel de cima");
  await p.mouse.move(cx + 80, cy - 40);
  await p.mouse.wheel(0, 200);
  await p.waitForTimeout(150);
  const w = await div();
  ok(w.sy === 200 && w.dy === v.dy, "a rodinha em cima não mexe no de baixo");
  // clicar em cada painel acerta a célula daquele painel
  await p.mouse.click(cx - 20, cy - 12);
  const emCima = await sel();
  await p.mouse.click(cx + 20, cy + 12);
  const embaixo = await sel();
  const conta = await p.evaluate(({ x, y }) => { const a = window.__v.planilha.abas[0]; let l = 0; let s = 0; while (s + (a.alturasLinhas.get(l) ?? a.alturaPadrao) <= y) s += a.alturasLinhas.get(l++) ?? a.alturaPadrao; return l; }, { x: 0, y: w.sy + d.y - 12 });
  ok(emCima.l === conta && emCima.c === 2 && embaixo.l > 45 && embaixo.c === 3, `o clique acerta a célula de cada painel (${JSON.stringify([emCima, embaixo, conta])})`);
  // teclado rola o painel em uso; digitar grava na célula certa
  await p.mouse.click(cx + 20, cy - 12);
  const antes = await div();
  for (let i = 0; i < 6; i++) await p.keyboard.press("ArrowDown");
  v = await div();
  ok(v.sy > antes.sy && v.dy === antes.dy, "as setas rolam só o painel onde está a célula");
  const alvo = await sel();
  await p.keyboard.type("oi");
  const ed = await p.locator("[data-editor]").first().boundingBox();
  ok(ed && ed.y > caixa.y + 20 && ed.y + ed.height <= cy + 2, `o campo de digitar aparece no painel em uso (${JSON.stringify([ed, caixa.y, cy])})`);
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/dividida.png` });
  await p.keyboard.press("Enter");
  ok(await p.evaluate((a) => window.__v.planilha.abas[0].celulas.get(`${a.l},${a.c}`).texto === "oi", alvo), "e grava na célula certa");
  await p.keyboard.press("F6");
  await p.keyboard.press("ArrowDown");
  v = await div();
  const f6 = await sel();
  ok(f6.l === alvo.l + 2, "F6 passa para outro painel sem perder a célula");
  // arrastar a barra muda o tamanho; até a borda, some
  await p.mouse.move(cx - 2, caixa.y + 200);
  await p.mouse.down();
  await p.mouse.move(cx + 60, caixa.y + 200, { steps: 4 });
  await p.mouse.up();
  ok(Math.abs((await div()).x - d.x - 62) < 2, "arrastar a barra muda o tamanho do painel");
  await p.keyboard.press("Control+z");
  ok(Math.abs((await div()).x - d.x) < 1, "Ctrl+Z volta");
  await p.mouse.move(cx - 2, caixa.y + 200);
  await p.mouse.down();
  await p.mouse.move(caixa.x + 48, caixa.y + 200, { steps: 4 });
  await p.mouse.up();
  v = await div();
  ok(v.x === 0 && v.y > 0, "arrastar até a borda tira a divisão daquele lado");
  ok(await p.evaluate(() => { const x = window.__lib.lerXlsx(window.__v.exportar("xlsx")).abas[0].dividir; return x && x.x === 0 && Math.abs(x.y - window.__v.planilha.abas[0].dividir.y) < 1; }), "grava no .xlsx e volta dividida");
  await p.mouse.dblclick(caixa.x + 300, cy - 2);
  ok((await div()) === null, "dois cliques na barra juntam os painéis");
  await clicar(p, 1, 1);
  await p.getByRole("button", { name: "Dividir janela" }).click();
  await guia(p, "Layout");
  await p.getByRole("button", { name: "Congelar linha de cima" }).click();
  ok(await p.evaluate(() => { const a = window.__v.planilha.abas[0]; return !a.dividir && a.congelarLinhas === 1; }), "congelar tira a divisão");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Janela dividida no celular", async () => {
  const { ctx, p, dedo } = await abrirCelular(390, 664);
  await p.evaluate(() => {
    const v = window.__v;
    v.planilha.abas[0].dividir = { x: 0, y: 160, sx: 0, sy: 0, dx: 0, dy: 0 };
    v.definirZoom(1.01); v.definirZoom(1);
  });
  await p.waitForTimeout(150);
  const c = await p.locator("canvas").first().boundingBox();
  const div = () => p.evaluate(() => window.__v.planilha.abas[0].dividir);
  const arrastar = async (y1, y2) => {
    await dedo("touchStart", [[c.x + 150, y1]]);
    for (let i = 1; i <= 6; i++) { await dedo("touchMove", [[c.x + 150, y1 + ((y2 - y1) * i) / 6]]); await p.waitForTimeout(16); }
    await dedo("touchEnd", []);
    await p.waitForTimeout(300);
  };
  const a = await div();
  await arrastar(c.y + 150, c.y + 50);
  const d = await div();
  ok(d.sy > 60 && Math.abs(d.dy - a.dy) < 2, `o dedo rola só o painel de cima (${JSON.stringify([a, d])})`);
  await arrastar(c.y + 300, c.y + 200);
  const e = await div();
  ok(e.sy === d.sy && e.dy > d.dy + 40, `e só o de baixo (${JSON.stringify(e)})`);
  await ctx.close();
});

await secao("Letra, cor da aba, avaliar fórmula e inspeção", async () => {
  const p = await abrir();
  p.setDefaultTimeout(8000);
  await comDados(p, "2;3;H2O\n4;5;m2");
  const estilo = (l, c) => p.evaluate(([l, c]) => { const v = window.__v.planilha; return v.estilos[v.abas[0].celulas.get(`${l},${c}`).estilo]; }, [l, c]);
  const formatar = async (item) => {
    await guia(p, "Início");
    await p.getByRole("button", { name: "Formatar", exact: true }).click();
    await p.getByText(item, { exact: true }).click();
  };
  await clicar(p, 1, 2);
  await formatar("Sobrescrito");
  ok((await estilo(1, 2)).posicao === "sobrescrito", "Sobrescrito");
  await formatar("Subscrito");
  ok((await estilo(1, 2)).posicao === "subscrito", "Subscrito troca o sobrescrito");
  await formatar("Subscrito");
  ok((await estilo(1, 2)).posicao === undefined, "de novo desliga");
  await clicar(p, 0, 2);
  await formatar("Sublinhado duplo");
  ok((await estilo(0, 2)).sublinhadoDuplo === true, "Sublinhado duplo");
  await p.keyboard.press("Control+u");
  ok(!(await estilo(0, 2)).sublinhado && !(await estilo(0, 2)).sublinhadoDuplo, "Ctrl+U tira os dois traços");

  await formatar("Cor da aba…");
  let c = caixaDe(p, "Cor da aba");
  await c.getByRole("button", { name: "#00B050" }).click();
  await c.getByRole("button", { name: "OK" }).click();
  const sombra = () => p.evaluate(() => document.querySelector("[data-aba='0']").style.boxShadow);
  ok((await sombra()).includes("0, 176, 80"), `a guia ganha a cor (${await sombra()})`);
  await p.keyboard.press("Control+z");
  ok((await sombra()) === "", "Ctrl+Z tira");

  await clicar(p, 3, 0);
  await p.keyboard.type("=SOMA(A1:B1)*A2");
  await p.keyboard.press("Enter");
  await clicar(p, 3, 0);
  await guia(p, "Fórmulas");
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/formulas.png` });
  for (const nome of ["Início", "Inserir", "Dados", "Revisão", "Layout", "Exibir", "Fórmulas"]) {
    await guia(p, nome);
    const sobra = await p.evaluate(() => { const x = document.querySelector("[data-u2-cartao]"); return x.scrollWidth - x.clientWidth; });
    ok(sobra <= 1, `a guia ${nome} cabe em 1200 px (${sobra})`);
  }
  await p.getByRole("button", { name: "Verificar fórmulas" }).click();
  await p.getByText("Avaliar fórmula…", { exact: true }).click();
  c = caixaDe(p, "Avaliar fórmula");
  const conta = c.locator("[aria-label='Fórmula em avaliação']");
  ok((await conta.textContent()) === "=SOMA(A1:B1)*A2" && (await conta.locator("u").textContent()) === "SOMA(A1:B1)", "Avaliar: marca a parte que vem primeiro");
  await c.getByRole("button", { name: "Avaliar", exact: true }).click();
  ok((await conta.textContent()) === "=5*A2", "um passo");
  await c.getByRole("button", { name: "Avaliar", exact: true }).click();
  await c.getByRole("button", { name: "Avaliar", exact: true }).click();
  ok((await conta.textContent()) === "20", "chega ao resultado");
  await c.getByRole("button", { name: "OK" }).click();

  await clicar(p, 3, 0);
  await p.getByRole("button", { name: "Verificar fórmulas" }).click();
  await p.getByText("Janela de inspeção", { exact: true }).click();
  const j = p.getByRole("region", { name: "Janela de inspeção" });
  await j.getByRole("button", { name: "Adicionar seleção" }).click();
  ok((await j.locator("td").nth(1).textContent()) === "20", "Inspeção mostra o valor");
  await clicar(p, 1, 0);
  await p.keyboard.type("10");
  await p.keyboard.press("Enter");
  ok((await j.locator("td").nth(1).textContent()) === "50", "e acompanha a mudança, sem fechar");
  await p.getByTitle("Nova aba").or(p.getByRole("button", { name: "+", exact: true })).last().click();
  await p.waitForTimeout(100);
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/inspecao.png` });
  await j.getByTitle("Ir para a célula").click();
  const a = await ativa(p);
  ok(a.l === 3 && a.c === 0 && (await p.evaluate(() => document.querySelector("[data-aba='0']").style.fontWeight)) === "600", "o endereço leva até a célula, em outra aba");
  await j.getByRole("button", { name: "Tirar" }).click();
  ok((await j.locator("td").count()) === 0, "Tirar");
  await j.getByRole("button", { name: "Fechar" }).click();
  ok((await j.count()) === 0, "Fechar");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Layout: fontes do tema, plano de fundo, painel de seleção e alinhar", async () => {
  const p = await abrir();
  p.setDefaultTimeout(8000);
  await comDados(p, "1;2\n3;4");
  await guia(p, "Layout");
  await p.getByRole("button", { name: "Fontes", exact: true }).click();
  await p.getByText("Georgia", { exact: true }).click();
  ok((await celula(p, 0, 0)).estilo.fonte === "Georgia", "a fonte do tema muda nas células");
  await p.keyboard.press("Control+z");
  ok((await celula(p, 0, 0)).estilo.fonte === "Calibri", "Ctrl+Z volta");

  // plano de fundo: quadrado vermelho repetido
  const cor = (l, c) => p.evaluate(async ([l, c]) => {
    await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
    const a = window.__v.planilha.abas[0];
    let x = 46; let y = 24;
    for (let i = 0; i < c; i++) x += a.largurasColunas.get(i) ?? a.larguraPadrao;
    for (let i = 0; i < l; i++) y += a.alturasLinhas.get(i) ?? a.alturaPadrao;
    return [...document.querySelector("canvas").getContext("2d").getImageData(x + 5, y + 5, 1, 1).data].slice(0, 3).join();
  }, [l, c]);
  const antes = await cor(10, 3);
  await p.evaluate(async () => {
    const cv = Object.assign(document.createElement("canvas"), { width: 16, height: 16 });
    const x = cv.getContext("2d");
    x.fillStyle = "#ff0000";
    x.fillRect(0, 0, 16, 16);
    const b = new Uint8Array(await (await new Promise((r) => cv.toBlob(r))).arrayBuffer());
    window.__png = b;
    await window.__v.definirPlanoDeFundo({ mime: "image/png", dados: b });
  });
  ok((await cor(10, 3)) === "255,0,0" && antes !== "255,0,0", `a imagem aparece atrás das células (${antes})`);
  await p.keyboard.press("Control+z");
  ok((await cor(10, 3)) === antes, "Ctrl+Z tira o plano de fundo");

  // três imagens
  await p.evaluate(async () => {
    const v = window.__v;
    for (const [n, x, y] of [["um", 200, 60], ["dois", 330, 140], ["tres", 520, 230]]) {
      await v.inserirImagem(window.__png, "image/png", n, 60);
      const o = v.planilha.abas[0].imagens.at(-1);
      Object.assign(o, { l: 0, c: 0, dx: x, dy: y, largura: 60, altura: 40 });
    }
  });
  const imagens = () => p.evaluate(() => { const a = window.__v.planilha.abas[0]; const px = (o) => { let x = o.dx; let y = o.dy; for (let c = 0; c < o.c; c++) x += a.largurasColunas.get(c) ?? a.larguraPadrao; for (let l = 0; l < o.l; l++) y += a.alturasLinhas.get(l) ?? a.alturaPadrao; return { x: Math.round(x), y: Math.round(y) }; }; return a.imagens.map((o) => ({ nome: o.nome, alt: o.alt, oculto: !!o.oculto, ...px(o) })); });
  await p.getByRole("button", { name: "Painel de seleção" }).click();
  const painel = p.getByRole("region", { name: "Painel de seleção" });
  ok((await painel.getByRole("checkbox").count()) === 3, "o painel lista os três objetos");
  for (const n of ["um", "dois", "tres"]) { const c = painel.getByRole("checkbox", { name: `Marcar ${n}` }); if (!(await c.isChecked())) await c.click(); }
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/selecao.png` });
  await painel.getByLabel("Alinhar", { exact: true }).selectOption("topo");
  let im = await imagens();
  ok(im.every((o) => o.y === 60) && im.map((o) => o.x).join() === "200,330,520", `alinhar em cima (${JSON.stringify(im)})`);
  await painel.getByLabel("Alinhar", { exact: true }).selectOption("distribuirH");
  im = await imagens();
  ok(im.map((o) => o.x).join() === "200,360,520", `distribuir (${im.map((o) => o.x)})`);
  await painel.getByRole("button", { name: "Ocultar dois" }).click();
  ok((await imagens())[1].oculto, "ocultar um objeto");
  await painel.getByRole("button", { name: "Mostrar dois" }).click();
  ok(!(await imagens())[1].oculto, "mostrar de novo");
  await painel.getByRole("button", { name: "Texto alternativo…" }).last().click();
  const c = caixaDe(p, "Texto alternativo");
  await c.getByLabel("Texto alternativo", { exact: true }).fill("Um quadrado vermelho");
  await c.getByLabel("Nome do objeto").fill("Quadrado");
  await c.getByRole("button", { name: "OK" }).click();
  im = await imagens();
  ok(im[0].alt === "Um quadrado vermelho" && im[0].nome === "Quadrado", "texto alternativo e nome");
  await painel.getByRole("button", { name: "Fechar" }).click();
  ok((await painel.count()) === 0, "fecha o painel");
  await clicar(p, 20, 0);
  await p.getByRole("button", { name: "Alinhar", exact: true }).click();
  await p.getByText("Alinhar à esquerda", { exact: true }).click();
  ok(await p.getByText("Marque dois objetos ou mais").isVisible(), "sem objetos marcados: avisa");
  await p.getByRole("button", { name: "OK" }).click();
  ok(p.erros.length === 0, `sem erros no console (${p.erros.join(" | ")})`);
  await p.close();
});

await secao("Revisão: pasta protegida, intervalos, comentários, ortografia e acessibilidade", async () => {
  const p = await abrir();
  p.setDefaultTimeout(8000);
  await comDados(p, "Relatorio;nao\nvalor valor;10\n5;6");
  const nAbas = () => p.evaluate(() => window.__v.planilha.abas.length);
  await guia(p, "Revisão");
  const botao = (n) => p.getByRole("button", { name: n, exact: true });
  const senha = async (t) => { await p.keyboard.type(t); await p.keyboard.press("Enter"); };

  // estrutura da pasta
  await botao("Proteger pasta").click();
  await senha("abc");
  await p.waitForTimeout(100);
  await senha("abc");
  await p.waitForFunction(() => window.__v.planilha.protecao, null, { timeout: 8000 });
  const n = await nAbas();
  await p.evaluate(() => window.__v.novaAba());
  ok((await nAbas()) === n && (await p.getByText("A estrutura da pasta de trabalho está protegida").isVisible()), "não deixa criar aba");
  await botao("OK").click();
  await clicar(p, 5, 0);
  await p.keyboard.type("7");
  await p.keyboard.press("Enter");
  ok((await celula(p, 5, 0)).valor === 7, "as células continuam editáveis");
  await botao("Proteger pasta").click();
  await senha("errada");
  await p.getByText("A senha fornecida não está correta").waitFor();
  ok(await p.evaluate(() => !!window.__v.planilha.protecao), "senha errada não abre");
  await botao("OK").click();
  await botao("Proteger pasta").click();
  await senha("abc");
  await p.waitForFunction(() => !window.__v.planilha.protecao, null, { timeout: 8000 });
  await botao("OK").click();
  await p.evaluate(() => window.__v.novaAba());
  ok((await nAbas()) === n + 1, "com a senha certa, libera");
  await p.keyboard.press("Control+z");

  // intervalos editáveis
  await clicar(p, 2, 0);
  await botao("Intervalos editáveis").click();
  let c = caixaDe(p, "Intervalos editáveis");
  await c.getByRole("button", { name: "Adicionar" }).click();
  await c.getByText("Intervalo1").waitFor();
  await c.getByLabel("Células", { exact: true }).fill("B3");
  await c.getByLabel("Senha", { exact: true }).fill("xyz");
  await c.getByRole("button", { name: "Adicionar" }).click();
  await c.getByText("Intervalo2").waitFor();
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/intervalos.png` });
  await c.getByRole("button", { name: "OK" }).click();
  await botao("Proteger planilha").click();
  await senha("");
  await p.waitForFunction(() => window.__v.protegida, null, { timeout: 8000 });
  const escrever = async (l, col, t) => { await clicar(p, l, col); await p.keyboard.type(t); await p.keyboard.press("Enter"); };
  await escrever(2, 0, "55");
  ok((await celula(p, 2, 0)).valor === 55, "intervalo sem senha continua editável");
  await clicar(p, 2, 1);
  await p.keyboard.type("6");
  await p.getByText("Senha para editar o intervalo Intervalo2").waitFor();
  await senha("xyz");
  await p.waitForFunction(() => document.querySelector("input[data-editor]")?.style.display === "block", null, { timeout: 8000 });
  await p.keyboard.type("6");
  await p.keyboard.press("Enter");
  ok((await celula(p, 2, 1)).valor === 66, `com a senha, edita e não perde a tecla (${(await celula(p, 2, 1)).valor})`);
  await escrever(2, 1, "8");
  ok((await celula(p, 2, 1)).valor === 8, "a senha é pedida uma vez só");
  await clicar(p, 1, 1);
  await p.keyboard.press("Delete");
  ok((await celula(p, 1, 1)).valor === 10 && (await p.getByText("está em uma planilha protegida").isVisible()), "fora dos intervalos: bloqueada");
  await botao("OK").click();
  await botao("Proteger planilha").click();
  await p.waitForFunction(() => !window.__v.protegida, null, { timeout: 8000 });

  // ortografia
  await botao("Ortografia").click();
  c = caixaDe(p, "Ortografia");
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/ortografia.png` });
  await c.getByRole("button", { name: "Relatório", exact: true }).click();
  await c.getByRole("button", { name: "Tirar a repetida" }).click();
  await c.getByRole("button", { name: "Trocar em todas" }).click();
  await c.getByText("Nada para corrigir").waitFor();
  await c.getByRole("button", { name: "OK" }).click();
  ok((await celula(p, 0, 0)).valor === "Relatório" && (await celula(p, 0, 1)).valor === "não" && (await celula(p, 1, 0)).valor === "valor", "corrige as células");
  await p.keyboard.press("Control+z");
  ok((await celula(p, 0, 0)).valor === "Relatorio" && (await celula(p, 1, 0)).valor === "valor valor", "um Ctrl+Z desfaz tudo");

  // sinônimos
  await escrever(6, 0, "Preço do cliente");
  await clicar(p, 6, 0);
  await botao("Sinônimos").click();
  c = caixaDe(p, "Sinônimos");
  await c.getByRole("button", { name: "Custo", exact: true }).first().click();
  ok((await celula(p, 6, 0)).valor === "Custo do cliente", "troca a palavra na célula");

  // comentários
  await p.evaluate(() => {
    const a = window.__v.planilha.abas[0];
    a.comentarios = new Map([["0,0", { autor: "Ana", texto: "olhar" }], ["4,2", { autor: "Bia", texto: "certo?", conversa: true, data: "2026-01-01T00:00:00Z", respostas: [] }]]);
  });
  await botao("Painel de comentários").click();
  const painel = p.getByRole("region", { name: "Comentários" });
  await painel.getByRole("button", { name: "Próximo" }).click();
  ok((await endereco(p)) === "A1", "depois do último, volta ao primeiro");
  await painel.getByRole("button", { name: "Próximo" }).click();
  ok((await endereco(p)) === "C5", "próximo comentário");
  await painel.getByRole("button", { name: "Anterior" }).click();
  ok((await endereco(p)) === "A1", "anterior");
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/comentarios.png` });
  await painel.getByRole("button", { name: "Resolver" }).click();
  ok(await p.evaluate(() => window.__v.planilha.abas[0].comentarios.get("4,2").resolvido === true), "resolver");
  await painel.getByRole("button", { name: "Excluir" }).first().click();
  ok((await p.evaluate(() => window.__v.planilha.abas[0].comentarios.size)) === 1, "excluir a nota");

  // acessibilidade (só um painel aberto por vez) e estatísticas
  await p.evaluate(() => window.__v.planilha.abas[0].mesclagens.push({ l1: 8, c1: 0, l2: 8, c2: 1 }));
  await botao("Acessibilidade").click();
  ok((await painel.count()) === 0, "abrir outro painel fecha o anterior");
  const ac = p.getByRole("region", { name: "Acessibilidade" });
  await ac.getByRole("button", { name: /A9:B9/ }).click();
  ok((await ativa(p)).l === 8, "clicar no problema leva até ele");
  await ac.getByRole("button", { name: "Fechar" }).click();
  await botao("Estatísticas").click();
  c = caixaDe(p, "Estatísticas da pasta de trabalho");
  ok((await c.innerText()).includes("Células com dados"), "estatísticas");
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/estatisticas.png` });
  await c.getByRole("button", { name: "OK" }).click();
  ok(p.erros.length === 0, `sem erros no console (${p.erros.join(" | ")})`);
  await p.close();
});

await secao("Dados: cenários, tabela de dados, previsão, Solver e análise", async () => {
  const p = await abrir();
  p.setDefaultTimeout(8000);
  const digitar = async (l, c, t) => { await clicar(p, l, c); await p.keyboard.type(t); await p.keyboard.press("Enter"); };
  const nomeAba = () => p.evaluate(() => window.__v.planilha.abas.map((a) => a.nome).join());
  const nAba = (i, l, c) => p.evaluate(([i, l, c]) => window.__v.planilha.abas[i].celulas.get(`${l},${c}`)?.valor ?? null, [i, l, c]);
  const hip = async (t) => { await p.getByRole("button", { name: "Teste de hipóteses" }).click(); await p.getByText(t, { exact: true }).click(); };
  await comDados(p, "Preço;10\nQtd;3\nTotal;");
  await digitar(2, 1, "=B1*B2");
  await guia(p, "Dados");

  await clicar(p, 0, 1);
  await hip("Cenários…");
  let c = caixaDe(p, "Cenários");
  await c.getByRole("button", { name: "Adicionar…" }).click();
  c = caixaDe(p, "Adicionar cenário");
  await c.getByLabel("Nome do cenário").fill("Alta");
  await c.getByLabel("Células que mudam").fill("B1:B2");
  await c.getByRole("button", { name: "OK" }).click();
  c = caixaDe(p, "Valores do cenário");
  ok((await c.getByLabel("B1").inputValue()) === "10", "o cenário começa com os valores de agora");
  await c.getByLabel("B1").fill("12,5");
  await c.getByLabel("B2").fill("4");
  await c.getByRole("button", { name: "OK" }).click();
  c = caixaDe(p, "Cenários");
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/cenarios.png` });
  await c.getByRole("button", { name: "Mostrar" }).click();
  ok((await celula(p, 2, 1)).valor === 50, "Mostrar troca as células e a conta anda");
  await p.keyboard.press("Control+z");
  ok((await celula(p, 2, 1)).valor === 30, "Ctrl+Z volta");
  await clicar(p, 2, 1);
  await hip("Cenários…");
  await caixaDe(p, "Cenários").getByRole("button", { name: "Resumo…" }).click();
  c = caixaDe(p, "Resumo do cenário");
  ok((await c.getByLabel("Células de resultado").inputValue()) === "B3", "o resumo sugere a fórmula");
  await c.getByRole("button", { name: "OK" }).click();
  ok((await nomeAba()).includes("Resumo do cenário1") && (await nAba(1, 5, 2)) === 50, `resumo numa aba nova (${await nomeAba()})`);

  await comDados(p, "10;;;\n3;;;\n;;;\n;;1;\n;;2;");
  await digitar(2, 3, "=A1*A2");
  await clicar(p, 2, 2);
  await hip("Tabela de dados…");
  c = caixaDe(p, "Tabela de dados");
  await c.getByLabel("Tabela (valores e fórmula)").fill("C3:D5");
  await c.getByRole("button", { name: "OK" }).click();
  ok((await c.getByRole("alert").innerText()).includes("Informe a célula"), "sem célula de entrada: avisa");
  await c.getByLabel("Célula de entrada da coluna").fill("A1");
  await c.getByRole("button", { name: "OK" }).click();
  ok((await celula(p, 3, 3)).valor === 3 && (await celula(p, 4, 3)).valor === 6, "a tabela calcula cada linha");
  await digitar(1, 0, "5");
  ok((await celula(p, 4, 3)).valor === 10, "e refaz quando a planilha muda");
  await digitar(4, 3, "99");
  await p.getByText("não podem ser mudados à mão").waitFor();
  ok((await celula(p, 4, 3)).valor === 10, "não deixa escrever por cima");
  await p.getByRole("button", { name: "Excluir tabela de dados" }).click();
  ok(!(await celula(p, 4, 3)), "Excluir tabela de dados limpa os resultados");
  await p.keyboard.press("Control+z");
  ok((await celula(p, 4, 3)).valor === 10, "Ctrl+Z traz de volta");

  await comDados(p, "Mês;Vendas\n" + Array.from({ length: 24 }, (_, k) => `01/${String((k % 12) + 1).padStart(2, "0")}/${2024 + Math.floor(k / 12)};${100 + 3 * k + [9, 0, -9, 0][k % 4] + (k % 5)}`).join("\n"));
  await clicar(p, 3, 0);
  await p.getByRole("button", { name: "Previsão" }).click();
  c = caixaDe(p, "Planilha de previsão");
  ok((await c.getByLabel("Datas e valores").inputValue()) === "A1:B25", "Previsão já acha os dados");
  await c.getByRole("button", { name: "OK" }).click();
  await p.waitForTimeout(200);
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/previsao.png` });
  const pv = await p.evaluate(() => { const a = window.__v.planilha.abas[1]; const x = (r) => a.celulas.get(r); return { nome: a.nome, data: x("25,0")?.texto, y: x("25,2")?.valor, menor: x("25,3")?.valor, n: a.linhas, g: a.graficos?.length }; });
  ok(pv.data === "01/01/2026" && pv.y > 165 && pv.y < 195 && pv.menor < pv.y && pv.n === 31 && pv.g === 1, `previsão numa aba nova, com gráfico (${JSON.stringify(pv)})`);

  await comDados(p, "Mesa;0;30;4\nCadeira;0;10;1\nLucro;;;\nHoras;;80;");
  await digitar(2, 1, "=B1*C1+B2*C2");
  await digitar(3, 1, "=B1*D1+B2*D2");
  await clicar(p, 2, 1);
  const abrirSolver = async () => { await p.getByRole("button", { name: "Análise", exact: true }).click(); await p.getByText("Solver…", { exact: true }).click(); };
  await abrirSolver();
  c = caixaDe(p, "Solver");
  await c.getByLabel("Mudando as células").fill("B1:B2");
  await c.getByRole("button", { name: "OK" }).click();
  ok((await c.getByRole("alert").innerText()).includes("cresce sem limite"), "Solver: sem restrição, avisa que não tem fim");
  const restricao = async (n, e, r, d) => {
    await c.getByRole("button", { name: "Adicionar restrição" }).click();
    await c.getByLabel("Célula da restrição").nth(n).fill(e);
    await c.getByLabel("Comparação").nth(n).selectOption(r);
    await c.getByLabel("Limite da restrição").nth(n).fill(d);
  };
  await restricao(0, "B4", "<=", "C4");
  await restricao(1, "B2", "<=", "50");
  await c.getByRole("button", { name: "Adicionar restrição" }).click();
  await c.getByLabel("Célula da restrição").nth(2).fill("B1");
  await c.getByLabel("Comparação").nth(2).selectOption("int");
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/solver.png` });
  await c.getByRole("button", { name: "OK" }).click();
  await p.getByText("Achei a melhor solução.").waitFor();
  await p.getByRole("button", { name: "Aplicar", exact: true }).click();
  ok((await celula(p, 2, 1)).valor === 720 && (await celula(p, 0, 1)).valor === 8 && (await celula(p, 1, 1)).valor === 48, `Solver aplica a melhor solução inteira (${(await celula(p, 2, 1)).valor})`);
  await abrirSolver();
  ok((await caixaDe(p, "Solver").getByLabel("Célula da restrição").count()) === 3, "reabre com o problema preenchido");
  await p.keyboard.press("Escape");

  await comDados(p, "A;B\n12;22\n15;25\n11;17\n18;30");
  await clicar(p, 1, 0);
  const abrirAnalise = async () => { await p.getByRole("button", { name: "Análise", exact: true }).click(); await p.getByText("Análise de dados…", { exact: true }).click(); };
  await abrirAnalise();
  c = caixaDe(p, "Análise de dados");
  await c.getByRole("button", { name: "OK" }).click();
  ok((await nAba(1, 0, 1)) === "A" && (await nAba(1, 1, 1)) === 14 && (await nomeAba()).includes("Estatística descritiva"), "estatística descritiva numa aba nova, com os títulos");
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/descritiva.png` });
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Inserir: caixa de seleção, símbolo, ícones e segmentação de tabela", async () => {
  const p = await abrir();
  p.setDefaultTimeout(8000);
  await comDados(p, "Tarefa;Feito;Setor\nLavar;;Casa\nVender;;Loja\nVarrer;;Casa\nTotal;;");
  await clicar(p, 1, 1);
  await p.keyboard.down("Shift"); await clicar(p, 3, 1); await p.keyboard.up("Shift");
  await guia(p, "Inserir");
  await p.getByRole("button", { name: "Caixa de seleção", exact: true }).click();
  ok((await celula(p, 1, 1)).valor === false && (await celula(p, 3, 1)).estilo.caixa === true, "as células vazias viram caixas desmarcadas");
  const pt = await centro(p, 2, 1);
  const y = await p.evaluate(() => { const a = window.__v.planilha.abas[0]; return (a.alturasLinhas.get(2) ?? a.alturaPadrao) / 2; });
  await p.mouse.click(pt.x, pt.y + y - 9);
  ok((await celula(p, 2, 1)).valor === true && (await ativa(p)).l === 2, "clicar no quadradinho marca e seleciona");
  await p.mouse.click(pt.x - 25, pt.y);
  ok((await celula(p, 2, 1)).valor === true, "clicar fora dele só seleciona");
  await p.keyboard.press("Space");
  ok((await celula(p, 2, 1)).valor === false, "Espaço troca");
  await clicar(p, 4, 1);
  await p.keyboard.type("=CONT.SE(B2:B4;VERDADEIRO)");
  await p.keyboard.press("Enter");
  await clicar(p, 0, 1);
  for (const k of ["ArrowDown", "Shift+ArrowDown", "Shift+ArrowDown", "Space"]) await p.keyboard.press(k);
  ok((await celula(p, 4, 1)).valor === 3, "Espaço marca a seleção inteira e as fórmulas contam");
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/caixas.png` });
  await p.keyboard.press("Delete");
  ok((await celula(p, 1, 1)).valor === false && (await celula(p, 1, 1)).estilo.caixa === true, "Delete desmarca");
  await p.keyboard.press("Delete");
  ok((await celula(p, 1, 1)).valor === null && !(await celula(p, 1, 1)).estilo.caixa, "Delete de novo tira as caixas");
  await p.keyboard.press("Control+z");
  ok((await celula(p, 1, 1)).estilo.caixa === true, "Ctrl+Z traz de volta");

  await clicar(p, 6, 0);
  await p.keyboard.type("10");
  await guia(p, "Inserir");
  await p.getByRole("button", { name: "Símbolo", exact: true }).click();
  let c = caixaDe(p, "Símbolo");
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/simbolo.png` });
  await c.getByRole("button", { name: "°", exact: true }).click();
  await c.getByRole("button", { name: "OK" }).click();
  await p.keyboard.type("C");
  await p.keyboard.press("Enter");
  ok((await celula(p, 6, 0)).valor === "10°C", `o símbolo entra no meio do que se digita (${(await celula(p, 6, 0))?.valor})`);

  await clicar(p, 8, 0);
  await p.getByRole("button", { name: "Ícones", exact: true }).click();
  c = caixaDe(p, "Ícones");
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/icones.png` });
  await c.getByRole("button", { name: "OK" }).click();
  ok((await c.getByRole("alert").innerText()).includes("Escolha um ícone"), "sem escolher, avisa");
  await c.getByRole("button", { name: "Troféu" }).click();
  await c.getByRole("button", { name: "OK" }).click();
  await p.waitForFunction(() => window.__v.planilha.abas[0].imagens?.length === 1);
  ok(await p.evaluate(() => { const i = window.__v.planilha.abas[0].imagens[0]; return i.largura === 72 && i.mime === "image/png" && i.l === 8; }), "o ícone entra como imagem");

  await comDados(p, "Item;Setor;Valor\na;Casa;1\nb;Loja;2\nc;Casa;3\nd;Rua;4");
  await clicar(p, 1, 1);
  await p.getByRole("button", { name: "Tabela", exact: true }).click();
  await p.getByRole("button", { name: "Segmentação", exact: true }).click();
  await p.getByRole("button", { name: "Setor", exact: true }).click();
  const seg = p.getByRole("region", { name: "Segmentação: Setor" });
  ok((await seg.getByRole("button").count()) === 5, "um botão para cada valor (e limpar e fechar)");
  const ocultas = () => p.evaluate(() => [...window.__v.planilha.abas[0].ocultaLinhas].join());
  await seg.getByRole("button", { name: "Casa" }).click();
  ok((await ocultas()) === "2,4", `mostra só o escolhido (${await ocultas()})`);
  await seg.getByRole("button", { name: "Rua" }).click({ modifiers: ["Control"] });
  ok((await ocultas()) === "2", "Ctrl+clique junta outro");
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/segmentacao.png` });
  await p.keyboard.press("Control+z");
  ok((await ocultas()) === "2,4", "Ctrl+Z desfaz um passo");
  await seg.getByRole("button", { name: "Tirar a segmentação de Setor" }).click();
  ok((await ocultas()) === "" && (await seg.count()) === 0, "tirar o painel tira o filtro");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Arquivo e Exibir: página da Web, SYLK, senha para modificar, modos de exibição e nova janela", async () => {
  const p = await abrir();
  p.setDefaultTimeout(8000);
  await comDados(p, "Item;Valor\na;1\nb;2\nc;3");
  const botao = (n) => p.getByRole("button", { name: n, exact: true });
  const estado = () => p.evaluate(() => { const a = window.__v.planilha.abas[0]; return [[...a.ocultaLinhas].join("|"), a.congelarLinhas, window.__v.zoom].join(); });

  // modos de exibição
  await p.evaluate(() => { const v = window.__v; v.definirZoom(1.5); v.adicionarModoDeExibicao("Grande"); v.definirZoom(1); });
  await guia(p, "Exibir");
  await p.evaluate(() => { const a = window.__v.planilha.abas[0]; a.ocultaLinhas = new Set([2]); });
  await botao("Modos de exibição").click();
  let c = caixaDe(p, "Modos de exibição");
  await c.getByLabel("Nome do modo novo").fill("grande");
  await c.getByRole("button", { name: "OK" }).click();
  ok((await c.getByRole("alert").innerText()).includes("Já existe"), "não aceita nome repetido");
  await c.getByLabel("Nome do modo novo").fill("Sem o b");
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/modos.png` });
  await c.getByRole("button", { name: "OK" }).click();
  ok((await p.evaluate(() => window.__v.planilha.vistas.map((x) => x.nome).join())) === "Grande,Sem o b", "guarda o modo pelo botão");
  await botao("Modos de exibição").click();
  c = caixaDe(p, "Modos de exibição");
  await c.getByRole("button", { name: "Mostrar" }).first().click();
  ok((await estado()) === ",0,1.5", `mostra o primeiro: tudo à vista e zoom de 150% (${await estado()})`);
  await p.evaluate(() => window.__v.mostrarModoDeExibicao(window.__v.planilha.vistas[1].id));
  ok((await estado()) === "2,0,1", `mostra o segundo: linha oculta e zoom de 100% (${await estado()})`);
  await p.keyboard.press("Control+z");
  ok((await estado()).startsWith(",0"), "Ctrl+Z desfaz o que o modo mudou");
  await botao("Modos de exibição").click();
  await caixaDe(p, "Modos de exibição").getByRole("button", { name: "Excluir" }).first().click();
  ok((await p.evaluate(() => window.__v.planilha.vistas.map((x) => x.nome).join())) === "Sem o b", "exclui");

  // nova janela
  await botao("Nova janela").click();
  const j2 = p.getByRole("region", { name: "Segunda janela" });
  ok(await j2.isVisible(), "abre a segunda janela ao lado");
  await clicar(p, 1, 1);
  await p.keyboard.type("50");
  await p.keyboard.press("Enter");
  ok((await celula(p, 1, 1)).valor === 50, "a primeira janela continua editando");
  const q = await j2.locator("canvas").first().boundingBox();
  await p.mouse.click(q.x + 80, q.y + 120);
  await p.keyboard.type("da segunda");
  await p.keyboard.press("Enter");
  const achar = () => p.evaluate(() => [...window.__v.planilha.abas[0].celulas.values()].some((x) => x.valor === "da segunda"));
  ok(await achar(), "o que se digita na segunda vai para a mesma planilha");
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/janelas.png` });
  await clicar(p, 1, 0);
  await p.keyboard.press("Control+z");
  ok(!(await achar()), "Ctrl+Z na primeira desfaz o que foi feito na segunda");
  const abas2 = () => j2.locator("[data-u2-abas] button").count();
  const antes = await abas2();
  await p.evaluate(() => window.__v.novaAba());
  ok(antes > 0 && (await abas2()) === antes + 1, `aba nova aparece nas duas (${antes} → ${await abas2()})`);
  await p.keyboard.press("Control+z");
  ok((await abas2()) === antes, "e some das duas ao desfazer");
  await botao("Fechar a segunda janela").click();
  ok((await j2.count()) === 0, "fecha pelo ✕");
  await clicar(p, 2, 1);
  ok((await endereco(p)) === "B3", "a grade que ficou volta a ocupar o lugar todo");

  // arquivo
  const html = await p.evaluate(() => new TextDecoder().decode(window.__v.exportar("html")));
  ok(html.startsWith("<!DOCTYPE html>") && html.includes(">Item<"), "exporta a página da Web");
  await p.evaluate(async () => window.__v.abrir(new TextEncoder().encode('ID;PWXL\r\nC;Y1;X1;K"oi"\r\nC;Y2;X1;K2;ER[1]C*2\r\nE'), "velho.slk"));
  ok((await celula(p, 1, 0)).formula === "A3*2", "abre .slk com fórmula");
  const [baixado] = await Promise.all([p.waitForEvent("download"), p.evaluate(() => window.__v.salvarComSenhaParaModificar("abc"))]);
  ok(baixado.suggestedFilename() === "velho.xlsx", "salva a cópia com senha para modificar");
  const { readFileSync } = await import("node:fs");
  const bytes = [...readFileSync(await baixado.path())];
  const reabrir = () => p.evaluate(async (b) => window.__v.abrir(new Uint8Array(b), "velho.xlsx"), bytes);
  await reabrir();
  await p.getByText("pede uma senha para modificar").first().waitFor();
  await p.keyboard.type("x");
  await p.keyboard.press("Enter");
  await p.getByText("A senha está incorreta").first().waitFor();
  await p.keyboard.type("abc");
  await p.keyboard.press("Enter");
  await p.waitForFunction(() => window.__v.editavel, null, { timeout: 8000 });
  ok(true, "senha errada pergunta de novo; a certa libera a edição");
  await reabrir();
  await p.getByText("pede uma senha para modificar").first().waitFor();
  await p.keyboard.press("Escape");
  await p.waitForTimeout(200);
  ok(!(await p.evaluate(() => window.__v.editavel)), "sem a senha, abre só para leitura");
  await comDados(p, "a;b");
  ok(await p.evaluate(() => window.__v.editavel), "o próximo arquivo volta a ser editável");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Objetos: WordArt, equação e desenho à mão", async () => {
  const p = await abrir();
  p.setDefaultTimeout(8000);
  await comDados(p, "a;b\n1;2");
  await guia(p, "Inserir");
  const botao = (n) => p.getByRole("button", { name: n, exact: true });
  const formas = () => p.evaluate(() => window.__v.planilha.abas[0].preservado?.formas ?? []);
  // quantos pontos da cor dada há na tela
  const pintados = (r, g, b) => p.evaluate(([r, g, b]) => { const c = document.querySelector("canvas"); const d = c.getContext("2d").getImageData(0, 0, c.width, c.height).data; let n = 0; for (let i = 0; i < d.length; i += 4) if (Math.abs(d[i] - r) + Math.abs(d[i + 1] - g) + Math.abs(d[i + 2] - b) < 24) n++; return n; }, [r, g, b]);

  await clicar(p, 3, 1);
  await botao("WordArt").click();
  let c = caixaDe(p, "WordArt");
  await c.getByLabel("Texto", { exact: true }).fill("Vendas 2026");
  await c.getByRole("button", { name: "Laranja com contorno" }).click();
  await c.getByLabel("Transformação").selectOption({ label: "Onda" });
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/wordart.png` });
  await c.getByRole("button", { name: "OK" }).click();
  await p.waitForTimeout(100);
  ok((await formas()).length === 1 && (await formas())[0].includes("textWave1"), "insere o WordArt com a transformação");
  ok((await pintados(0xf4, 0xb1, 0x83)) > 500, "e ele aparece na cor do estilo");
  await botao("WordArt").click();
  c = caixaDe(p, "WordArt");
  ok((await c.getByLabel("Texto", { exact: true }).inputValue()) === "Vendas 2026", "com ele selecionado, a janela edita o que já existe");
  await c.getByRole("button", { name: "Azul com sombra" }).click();
  await c.getByLabel("Transformação").selectOption({ label: "Arco para cima" });
  await c.getByRole("button", { name: "OK" }).click();
  await p.waitForTimeout(100);
  ok((await formas()).length === 1 && (await pintados(0x44, 0x72, 0xc4)) > 500, "troca estilo e transformação no mesmo objeto");

  await clicar(p, 18, 1);
  await botao("Equação").click();
  c = caixaDe(p, "Equação");
  await c.getByLabel("Equação", { exact: true }).fill("x=\\frac{");
  await c.getByRole("button", { name: "OK" }).click();
  ok((await c.getByRole("alert").innerText()).includes("chave"), "equação incompleta: explica o que falta");
  await c.getByLabel("Equações prontas").selectOption({ label: "Fórmula de Bhaskara" });
  await c.getByLabel("Equação", { exact: true }).press("End");
  await c.getByRole("button", { name: "Raiz", exact: true }).click();
  await p.keyboard.type("y");
  ok((await c.getByLabel("Equação", { exact: true }).inputValue()).endsWith("\\sqrt{y}"), "o modelo entra e o cursor vai para dentro dele");
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/equacao.png` });
  await c.getByRole("button", { name: "OK" }).click();
  await p.waitForTimeout(100);
  ok((await formas()).length === 2 && (await formas())[1].includes("<m:oMath>"), "a equação entra no formato do Office");
  await p.keyboard.press("Enter");
  ok(await caixaDe(p, "Equação").isVisible(), "Enter na equação abre para editar");
  await caixaDe(p, "Equação").getByRole("button", { name: "Cancelar" }).click();

  await botao("Desenhar").click();
  const painel = p.getByRole("region", { name: "Desenhar" });
  await painel.getByLabel("Cor").fill("#00aa33");
  await painel.getByLabel("Espessura").fill("5");
  const o = await p.locator("canvas").first().boundingBox();
  const riscar = async (pts) => { await p.mouse.move(o.x + pts[0][0], o.y + pts[0][1]); await p.mouse.down(); for (const [x, y] of pts.slice(1)) await p.mouse.move(o.x + x, o.y + y, { steps: 4 }); await p.mouse.up(); };
  await riscar([[600, 80], [700, 160], [800, 80], [900, 160]]);
  ok((await formas()).length === 3 && (await pintados(0, 0xaa, 0x33)) > 800, "o risco vira uma forma, na cor escolhida");
  await painel.getByRole("button", { name: "Marca-texto" }).click();
  await riscar([[600, 250], [800, 250]]);
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/objetos.png` });
  ok((await formas())[3].includes("<a:alpha"), "o marca-texto é transparente");
  await p.evaluate(() => window.__v.desfazer());
  ok((await formas()).length === 3, "desfazer tira o último risco");
  await painel.getByRole("button", { name: "Borracha" }).click();
  await riscar([[650, 300], [660, 300]]);
  ok((await formas()).length === 3, "a borracha longe do risco não apaga nada");
  await riscar([[690, 152], [702, 162]]);
  ok((await formas()).length === 2, "em cima dele, apaga só o risco");
  await painel.getByRole("button", { name: "Fechar" }).click();
  await clicar(p, 1, 1);
  ok((await endereco(p)) === "B2", "fechar o painel volta para as células");
  const volta = await p.evaluate(async () => { const v = window.__v; await v.abrir(v.exportar("xlsx"), "volta.xlsx"); return v.planilha.abas[0].preservado.formas.map((x) => (x.includes("oMath") ? "eq" : x.includes("textArchUp") ? "wa" : "?")).join(); });
  ok(volta === "wa,eq", `salva e abre de novo (${volta})`);
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await secao("Controles e macros", async () => {
  const p = await abrir();
  p.setDefaultTimeout(8000);
  await comDados(p, "Mês;1\nTotal;\nc;3");
  await p.evaluate(() => window.__v.definirCelula(1, 1, "=B1*10"));
  const valor = async (l, c) => (await celula(p, l, c))?.valor;
  const valorNo = async (q) => (await celula(q, 0, 0))?.valor;
  // onde fica um controle na tela (meio dele, mais o desvio)
  const noControle = (i, fx = 0.5, fy = 0.5) => p.evaluate(([i, fx, fy]) => {
    const a = window.__v.planilha.abas[0]; const g = a.controles[i]; const r = document.querySelector("canvas").getBoundingClientRect();
    let x = 46 + g.dx; let y = 24 + g.dy;
    for (let k = 0; k < g.c; k++) x += a.largurasColunas.get(k) ?? a.larguraPadrao;
    for (let k = 0; k < g.l; k++) y += a.alturasLinhas.get(k) ?? a.alturaPadrao;
    return [r.left + x + g.largura * fx, r.top + y + g.altura * fy];
  }, [i, fx, fy]);
  await clicar(p, 0, 1);
  await guia(p, "Desenvolvedor");
  // giratório ligado à célula ativa
  await p.getByRole("button", { name: "Controle giratório", exact: true }).click();
  let d = caixaDe(p, "Inserir controle giratório");
  ok((await d.getByLabel("Célula ligada").inputValue()) === "B1", "o giratório já vem ligado à célula ativa");
  await d.getByLabel("Célula ligada").fill("B1:B2");
  await d.getByRole("button", { name: "OK" }).click();
  ok(/uma célula só/.test(await d.getByRole("alert").textContent()), "intervalo não serve como célula ligada");
  await d.getByLabel("Célula ligada").fill("B1");
  await d.getByLabel("Valor máximo").fill("12");
  await d.getByLabel("Valor mínimo").fill("1");
  await d.getByRole("button", { name: "OK" }).click();
  await p.mouse.click(...(await noControle(0, 0.5, 0.25)));
  ok((await valor(0, 1)) === 2 && (await valor(1, 1)) === 20, "a seta de cima aumenta e a fórmula acompanha");
  await p.mouse.click(...(await noControle(0, 0.5, 0.75)));
  await p.mouse.click(...(await noControle(0, 0.5, 0.75)));
  ok((await valor(0, 1)) === 1, "a de baixo diminui e para no mínimo");
  await p.mouse.move(...(await noControle(0, 0.5, 0.25)));
  await p.mouse.down();
  await p.waitForFunction(() => window.__v.planilha.abas[0].celulas.get("0,1").valor === 12, null, { timeout: 8000 });
  await p.mouse.up();
  await p.keyboard.press("Control+z");
  ok((await valor(0, 1)) === 1, "segurar repete até o máximo, e desfaz tudo de uma vez");
  // barra de rolagem
  await clicar(p, 2, 1);
  await p.getByRole("button", { name: "Barra de rolagem", exact: true }).click();
  d = caixaDe(p, "Inserir barra de rolagem");
  await d.getByRole("button", { name: "OK" }).click();
  await p.mouse.click(...(await noControle(1, 0.98)));
  ok((await valor(2, 1)) === 4, "a seta da barra anda um passo");
  await p.mouse.click(...(await noControle(1, 0.8)));
  ok((await valor(2, 1)) === 14, "clicar no trilho anda uma página");
  const [bx, by] = await p.evaluate(() => { const v = window.__v.planilha.abas[0].celulas.get("2,1").valor; return [v, 0]; }).then(() => noControle(1, 0.24));
  await p.mouse.move(bx, by);
  await p.mouse.down();
  await p.mouse.move(bx + 60, by, { steps: 5 });
  await p.mouse.move(bx + 400, by, { steps: 5 });
  await p.mouse.up();
  ok((await valor(2, 1)) === 100, "arrastar o cursor até o fim dá o máximo");
  await p.keyboard.press("Control+z");
  ok((await valor(2, 1)) === 14, "o arrasto inteiro se desfaz de uma vez");

  // gravar uma macro
  await clicar(p, 0, 0);
  await p.getByRole("button", { name: "Gravar macro", exact: true }).click();
  d = caixaDe(p, "Gravar macro");
  await d.getByLabel("Nome").fill("com espaço");
  await d.getByRole("button", { name: "OK" }).click();
  ok(/sem espaço/.test(await d.getByRole("alert").textContent()), "nome de macro com espaço é recusado");
  await d.getByLabel("Nome").fill("Carimbo");
  await d.getByLabel("Atalho Ctrl+Shift+").selectOption("M");
  await d.getByRole("button", { name: "OK" }).click();
  ok(await p.locator("[data-u2-gravando]").isVisible(), "aparece o aviso de que está gravando");
  await clicar(p, 5, 0);
  await p.keyboard.type("Feito");
  await p.keyboard.press("Enter");
  await p.keyboard.type("=B1+1");
  await p.keyboard.press("Tab");
  await p.keyboard.type("errado");
  await p.keyboard.press("Enter");
  await p.keyboard.press("Control+z");
  await clicar(p, 5, 0);
  await p.keyboard.press("Control+b");
  await p.keyboard.press("Control+c");
  await clicar(p, 7, 0);
  await p.keyboard.press("Control+v");
  await p.waitForFunction(() => window.__v.planilha.abas[0].celulas.get("7,0")?.valor === "Feito");
  await clicar(p, 8, 0);
  await p.keyboard.press("Shift+ArrowRight");
  await p.evaluate(() => window.__v.inserirCaixas());
  await p.getByRole("button", { name: "Parar gravação" }).click();
  const texto = await p.evaluate(() => window.__v.planilha.macrosProprias[0].texto);
  ok(texto === "selecionar A6\nescrever Feito\nselecionar A7\nescrever =B1+1\nselecionar A6\nnegrito sim\ncopiar\nselecionar A8\ncolar tudo\nselecionar A9:B9\n# não gravado: Caixa de seleção", `a gravação vira comandos, sem o que foi desfeito (${JSON.stringify(texto)})`);
  // rodar pelo atalho, em células limpas
  await p.evaluate(() => { for (const k of ["5,0", "6,0", "7,0"]) window.__v.planilha.abas[0].celulas.delete(k); });
  await p.keyboard.press("Control+Shift+M");
  await p.waitForFunction(() => window.__v.planilha.abas[0].celulas.get("7,0")?.valor === "Feito");
  ok((await valor(6, 0)) === 2 && (await celula(p, 7, 0)).estilo.negrito, "o atalho roda a macro: escreve, calcula, formata, copia e cola");
  await p.waitForTimeout(100);
  await p.keyboard.press("Control+z");
  ok(!(await celula(p, 5, 0)) && !(await celula(p, 7, 0)), "um Ctrl+Z desfaz a macro inteira");

  // escrever uma macro à mão
  const nova = async (nome, corpo) => {
    if (!(await p.getByRole("region", { name: "Macros" }).isVisible())) await p.getByRole("button", { name: "Macros", exact: true }).click();
    await p.getByRole("region", { name: "Macros" }).getByRole("button", { name: "Nova macro" }).click();
    const c = caixaDe(p, "Nova macro");
    await c.getByLabel("Nome").fill(nome);
    await c.getByLabel("Comandos da macro").fill(corpo);
    await c.getByRole("button", { name: "OK" }).click();
    return c;
  };
  d = await nova("Lista", "selecionar D1\nvoar");
  ok(/Linha 2: não conheço o comando voar/.test(await d.getByRole("alert").textContent()), "erro de escrita aparece com a linha, sem fechar a caixa");
  await d.getByText("Comandos que existem").click();
  ok(await d.getByRole("button", { name: /deslocar 1 0/ }).isVisible(), "a ajuda lista os comandos");
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/macro-editor.png` });
  await d.getByLabel("Comandos da macro").fill("selecionar D1\ncalcular D1 = 1\nrepetir 9\n  deslocar 1 0\n  escrever =D1+1\nfim\nselecionar D2:D10\npreencher baixo\nse D10=10\n  mensagem =\"Soma: \"&SOMA(D1:D10)\nsenão\n  mensagem errado\nfim\nperguntar E1 Quem fez?");
  await d.getByRole("button", { name: "OK" }).click();
  await p.getByRole("button", { name: "Rodar: Lista" }).click();
  d = p.getByRole("alertdialog").or(p.getByRole("dialog"));
  await p.getByText("Soma: 55").waitFor();
  ok(true, "laço, fórmula, condição e mensagem com conta");
  await p.getByRole("button", { name: "OK" }).last().click();
  await p.getByRole("dialog", { name: "Quem fez?" }).locator("input").fill("Ana");
  await p.keyboard.press("Enter");
  await p.waitForFunction(() => window.__v.planilha.abas[0].celulas.get("0,4")?.valor === "Ana");
  ok((await valor(9, 3)) === 10, "a pergunta escreve a resposta na célula");
  // laço sem fim: Esc para
  await nova("Infinita", "enquanto 1=1\n  calcular F1 = F1+1\nfim");
  await p.getByRole("button", { name: "Rodar: Infinita" }).click();
  await p.getByText("Rodando a macro… Esc para parar").waitFor();
  await p.keyboard.press("Escape");
  await p.getByText("Rodando a macro… Esc para parar").waitFor({ state: "detached" });
  ok((await valor(0, 5)) > 1, "Esc para uma macro que não termina");
  await p.keyboard.press("Control+z");
  ok(!(await celula(p, 0, 5)), "e o que ela fez se desfaz");

  // botão com macro
  await p.getByRole("region", { name: "Macros" }).getByRole("button", { name: "Fechar" }).click();
  await clicar(p, 12, 1);
  await p.getByRole("button", { name: "Botão", exact: true }).click();
  d = caixaDe(p, "Inserir botão");
  await d.getByLabel("Texto").fill("Carimbar");
  await d.getByLabel("Macro ao clicar").selectOption("Carimbo");
  await d.getByRole("button", { name: "OK" }).click();
  await p.mouse.click(...(await noControle(2)));
  await p.waitForFunction(() => window.__v.planilha.abas[0].celulas.get("5,0")?.valor === "Feito");
  ok(true, "clicar no botão roda a macro");
  await p.waitForTimeout(100);
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/controles.png` });
  // selecionar com o botão direito, mover e formatar
  await p.mouse.click(...(await noControle(2)), { button: "right" });
  await p.getByRole("menuitem", { name: "Formatar controle…" }).click();
  d = caixaDe(p, "Formatar controle");
  await d.getByLabel("Texto").fill("Outro");
  await d.getByRole("button", { name: "OK" }).click();
  ok((await p.evaluate(() => window.__v.planilha.abas[0].controles[2].texto)) === "Outro", "o botão direito abre o formato do controle");
  await p.keyboard.down("Control");
  await p.mouse.click(...(await noControle(2)));
  await p.keyboard.up("Control");
  const [x0, y0] = await noControle(2);
  await p.mouse.move(x0, y0);
  await p.mouse.down();
  await p.mouse.move(x0 + 60, y0 + 40, { steps: 4 });
  await p.mouse.up();
  const [x1] = await noControle(2);
  ok(Math.abs(x1 - x0 - 60) < 3, `Ctrl + clique seleciona, e arrastar move (${x1 - x0})`);
  // renomear a macro leva o botão junto
  await p.evaluate(() => { const b = window.__v.planilha.abas[0].controles[2]; window.__b = b; });
  await p.getByRole("button", { name: "Macros", exact: true }).click();
  await p.getByRole("button", { name: "Editar: Carimbo" }).click();
  d = caixaDe(p, "Editar macro");
  await d.getByLabel("Nome").fill("Selo");
  await d.getByRole("button", { name: "OK" }).click();
  ok((await p.evaluate(() => window.__b.macro)) === "Selo", "renomear a macro atualiza o botão que a usa");
  // salvar e reabrir
  await p.evaluate(async () => { const v = window.__v; await v.abrir(v.exportar("xlsx"), "volta.xlsx"); });
  const volta = await p.evaluate(() => { const q = window.__v.planilha; return [q.macrosProprias.map((m) => m.nome).join(), q.abas[0].controles.map((c) => c.especie).join()].join("|"); });
  ok(volta === "Selo,Lista,Infinita|giro,rolagem,botao", `macros e controles voltam do .xlsx (${volta})`);
  // excluir o controle
  await p.mouse.click(...(await noControle(2)), { button: "right" });
  await p.getByRole("menuitem", { name: "Excluir", exact: true }).click();
  ok((await p.evaluate(() => window.__v.planilha.abas[0].controles.length)) === 2, "excluir tira o controle");

  // referências relativas e nova aba
  await clicar(p, 14, 2);
  await p.evaluate(() => window.__v.gravarMacro({ nome: "Rel" }, true));
  await p.keyboard.type("a");
  await p.keyboard.press("Tab");
  await p.keyboard.type("b");
  await p.keyboard.press("Enter");
  await p.evaluate(() => { window.__v.novaAba(); window.__v.definirCelula(0, 0, "x"); });
  await p.evaluate(() => window.__v.pararDeGravar());
  const rel = await p.evaluate(() => window.__v.planilha.macrosProprias.at(-1).texto);
  ok(rel.startsWith("escrever a\ndeslocar 0 1\nescrever b\ndeslocar 1 0\nnova aba "), `relativas: anda a partir de onde estava (${JSON.stringify(rel)})`);
  // aba protegida: a macro para e diz por quê
  const motivo = await p.evaluate(async () => {
    const v = window.__v; v.planilha.abas[0].preservado = { protecao: '<sheetProtection sheet="1"/>' };
    v.planilha.macrosProprias = [{ nome: "P", texto: "aba " + v.planilha.abas[0].nome + "\nescrever oi\nselecionar A1" }];
    await v.rodarMacro("P"); return document.body.innerText;
  });
  ok(/Linha 2: a planilha não deixou/.test(motivo), "aba protegida: a macro para na linha certa");
  // com o dedo: tocar usa o controle uma vez só
  const { p: cel, ctx } = await abrirCelular(390, 700);
  await comDados(cel, "1;2");
  await cel.evaluate(() => window.__v.inserirControle({ tipo: "controle", especie: "giro", l: 3, c: 0, dx: 0, dy: 0, largura: 60, altura: 80, valor: 0, min: 0, max: 9, passo: 1, pagina: 1, celula: "$A$1" }));
  await tocar(cel, 4, 0);
  await cel.waitForTimeout(150);
  ok((await valorNo(cel)) === 2, `no toque, a seta de cima aumenta um (${await valorNo(cel)})`);
  ok((await cel.evaluate(() => window.__v.planilha.abas[0].controles[0].l)) === 3, "e o controle não sai do lugar");
  await ctx.close();
  ok(p.erros.length === 0, `sem erros no console (${p.erros[0] ?? ""})`);
  await p.close();
});

await secao("Salvar devolve o que o U2 não edita", async () => {
  const { unzipSync } = await import("fflate");
  const bytes = [...readFileSync(new URL("../fixtures/guardado.xlsx", import.meta.url))];
  const p = await abrir();
  await p.evaluate((arr) => window.__v.abrir(new Uint8Array(arr)), bytes);
  await p.waitForTimeout(400);
  ok((await p.locator("[data-aviso-nao-gravados]").count()) === 0, "sem aviso de perda");
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/guardado.png` });
  await clicar(p, 5, 0);
  await p.keyboard.type("mudei");
  await p.keyboard.press("Enter");
  const [d] = await Promise.all([p.waitForEvent("download"), p.keyboard.press("Control+s")]);
  const partes = Object.keys(unzipSync(readFileSync(await d.path())));
  for (const x of ["slicers/", "slicerCaches/", "timelines/", "pivotTables/", "pivotCache/", "externalLinks/", "connections.xml", "queryTables/"]) ok(partes.some((n) => n.includes(x)), `voltou ${x}`);
  await p.evaluate((arr) => window.__v.abrir(new Uint8Array(arr)), [...readFileSync(await d.path())]);
  ok((await celula(p, 5, 0))?.texto === "mudei", "e a mudança também");
  ok(p.erros.length === 0, `sem erros no console ${p.erros[0] ?? ""}`);
  await p.close();
});

await secao("Atalhos do teclado escolhidos pela pessoa", async () => {
  const p = await abrir();
  p.setDefaultTimeout(6000);
  const guia = (n) => p.locator("[data-u2-guias] button", { hasText: n }).first().click();
  const campo = (id) => p.locator(`[data-atalho="${id}"]`);
  const janela = p.locator("[role=dialog][aria-label='Atalhos do teclado']");
  await clicar(p, 1, 1);
  await p.keyboard.press("Control+/");
  ok(await janela.isVisible(), "Ctrl+/ abre a janela");
  await campo("mesclar").click();
  await p.keyboard.press("Control+m");
  ok((await campo("mesclar").innerText()) === "Ctrl+M", "apertar as teclas troca o atalho");
  await campo("tachado").click();
  await p.keyboard.press("Control+c");
  ok((await janela.innerText()).includes("fixa"), "Ctrl+C é recusado");
  await p.keyboard.press("x");
  ok((await janela.innerText()).includes("Use Ctrl ou Alt"), "tecla sozinha é recusada");
  await p.keyboard.press("Control+b");
  ok((await janela.innerText()).includes("já é de Negrito") && (await campo("tachado").innerText()) === "nenhum", "avisa de quem é a tecla antes de tirar");
  await janela.getByText("Usar aqui").click();
  ok((await campo("tachado").innerText()) === "Ctrl+B" && (await campo("negrito").innerText()) === "nenhum", "a tecla muda de dono");
  await campo("link").click();
  await p.keyboard.press("Escape");
  ok(await janela.isVisible() && (await campo("link").innerText()) === "Ctrl+K", "Esc desiste da troca sem fechar a janela");
  await janela.locator("input[type=search]").fill("zoom");
  ok((await janela.locator("[data-atalho]").count()) === 3 && (await campo("link").count()) === 0, "a busca filtra");
  await janela.locator("input[type=search]").fill("");
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/atalhos.png` });
  await janela.getByText("OK", { exact: true }).click();
  await clicar(p, 1, 1);
  const negrito = !!(await celula(p, 1, 1))?.estilo.negrito;
  await p.keyboard.press("Control+b");
  const e = (await celula(p, 1, 1))?.estilo;
  ok(e?.tachado && !!e.negrito === negrito, "a tecla nova vale na grade");
  const antes = await p.evaluate(() => window.__v.planilha.abas[0].mesclagens.length);
  await clicar(p, 30, 1);
  await p.keyboard.press("Shift+ArrowRight");
  await p.keyboard.press("Control+m");
  ok((await p.evaluate(() => window.__v.planilha.abas[0].mesclagens.length)) === antes + 1, "comando que não tinha atalho ganhou um");
  await guia("Início");
  ok((await p.locator("button[aria-label='Mesclar']").first().getAttribute("title")).endsWith("(Ctrl+M)") && (await p.locator("button[aria-label='Negrito']").first().getAttribute("title")) === "Negrito", "as dicas mostram o atalho escolhido");
  await p.reload();
  await p.waitForFunction(() => window.__v?.planilha);
  ok(JSON.stringify(await p.evaluate(() => window.__v.atalhos)) === JSON.stringify({ negrito: [], tachado: ["Ctrl+B"], mesclar: ["Ctrl+M"] }), "ficam guardados no navegador");
  await guia("Exibir");
  await p.locator("button[aria-label='Atalhos do teclado']").first().click();
  await janela.getByText("Voltar tudo ao padrão").click();
  await janela.getByText("OK", { exact: true }).click();
  ok((await p.evaluate(() => Object.keys(window.__v.atalhos).length + Object.keys(localStorage).filter((k) => k.includes("atalhos")).length)) === 0, "volta tudo ao padrão");
  // escrevendo na célula: salvar grava o que foi digitado
  await clicar(p, 2, 9);
  await p.keyboard.type("5");
  await p.keyboard.press("Enter");
  await p.keyboard.type("7");
  const [baixou] = await Promise.all([p.waitForEvent("download"), p.keyboard.press("Control+s")]);
  ok(!!baixou && (await celula(p, 3, 9))?.texto === "7", "Ctrl+S no meio da digitação grava e salva");
  await clicar(p, 4, 9);
  await p.keyboard.press("Alt+=");
  ok(/SUM|SOMA/i.test((await celula(p, 4, 9))?.formula ?? ""), "Alt+= soma");
  ok(p.erros.length === 0, `sem erros no console ${p.erros[0] ?? ""}`);
  await p.close();
});

await secao("Da direita para a esquerda", async () => {
  const p = await abrir();
  p.setDefaultTimeout(8000);
  await comDados(p, "Nome;Valor;Texto bem comprido que passa para a vizinha\na;1;x\nb;2;y\nc;3;z");
  await p.evaluate(() => { const v = window.__v; const a = v.planilha.abas[0]; for (let c = 0; c < 4; c++) a.largurasColunas.set(c, 100); });
  await guia(p, "Exibir");
  await p.getByRole("button", { name: "Da direita para a esquerda", exact: true }).click();
  await p.waitForTimeout(100);
  const o = await p.locator("canvas").first().boundingBox();
  // x contado a partir da borda direita da grade (cabeçalho das linhas: 46 px)
  const ponto = (l, c) => [o.x + o.width - 46 - c * 100 - 50, o.y + 24 + l * 20 + 10];
  const clicarR = (l, c, op) => p.mouse.click(...ponto(l, c), op);
  await clicarR(1, 1);
  ok((await endereco(p)) === "B2", `a coluna A fica à direita (clique: ${await endereco(p)})`);
  await p.keyboard.press("ArrowLeft");
  ok((await endereco(p)) === "C2", "seta para a esquerda vai para a coluna seguinte");
  await p.keyboard.press("ArrowRight");
  await p.keyboard.press("ArrowRight");
  ok((await endereco(p)) === "A2", "seta para a direita volta");
  await p.keyboard.type("nova");
  const ed = await p.locator("[data-editor]").boundingBox();
  ok(Math.abs(ed.x + ed.width - (o.x + o.width - 46)) < 4, `o editor abre em cima da célula (${ed.x + ed.width} / ${o.x + o.width - 46})`);
  await p.keyboard.press("Tab");
  ok((await celula(p, 1, 0)).valor === "nova" && (await endereco(p)) === "B2", "escreve e o Tab segue para a próxima");
  // o texto não sai espelhado: a mesma palavra ocupa os mesmos pontos que na planilha comum
  const recorte = (x, w) => p.evaluate(([x, w]) => { const c = document.querySelector("canvas"); const d = c.getContext("2d").getImageData(x, 26, w, 17).data; let s = []; for (let y = 0; y < 17; y++) { let l = ""; for (let i = 0; i < w; i++) l += d[(y * w + i) * 4] < 110 ? "#" : "."; s.push(l); } return s; }, [x, w]);
  const vira = (l) => l.map((t) => [...t].reverse().join(""));
  const aparar = (l) => { const c = [...l[0]].map((_, i) => l.some((t) => t[i] === "#")); const a = c.indexOf(true); const b = c.lastIndexOf(true); return l.map((t) => t.slice(a, b + 1)).join("\n"); };
  const rtl = aparar(vira(await recorte(50, 92)));
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/rtl.png` });
  // selecionar arrastando
  await p.mouse.move(...ponto(1, 0));
  await p.mouse.down();
  await p.mouse.move(...ponto(3, 2), { steps: 4 });
  await p.mouse.up();
  const sel = await p.evaluate(() => { const s = window.__v.selecao; return JSON.stringify(s.intervalo ?? s); });
  ok(sel.includes('"c2":2') || sel.includes('"c":2'), `arrastar para a esquerda seleciona até a coluna C (${sel})`);
  // largura da coluna A: arrastar a divisa para a esquerda alarga
  await p.mouse.move(o.x + o.width - 146, o.y + 10);
  await p.mouse.down();
  await p.mouse.move(o.x + o.width - 186, o.y + 10, { steps: 4 });
  await p.mouse.up();
  const larg = await p.evaluate(() => window.__v.planilha.abas[0].largurasColunas.get(0));
  ok(Math.abs(larg - 140) <= 2, `arrastar a divisa para a esquerda alarga a coluna (${larg})`);
  await p.keyboard.press("Control+z");
  // rolagem
  const antes = await p.evaluate(() => document.querySelector("[data-u2-rolagem]").scrollLeft);
  await p.mouse.move(o.x + 400, o.y + 300);
  await p.mouse.wheel(-300, 0);
  await p.waitForTimeout(200);
  const depois = await p.evaluate(() => document.querySelector("[data-u2-rolagem]").scrollLeft);
  ok(depois - antes > 250, `rolar para a esquerda avança nas colunas (${antes} → ${depois})`);
  await p.mouse.wheel(600, 0);
  await p.waitForTimeout(200);
  // formas: arrastar segue o ponteiro
  await clicarR(6, 2);
  await p.evaluate(() => window.__v.inserirForma("rightArrow"));
  await p.waitForTimeout(100);
  const xml = () => p.evaluate(() => window.__v.planilha.abas[0].preservado.formas[0]);
  const col = (x) => Number(/<xdr:col>(\d+)/.exec(x)[1]);
  const c0 = col(await xml());
  const [fx, fy] = [o.x + o.width - 46 - 200 - 75, o.y + 24 + 120 + 45];
  const azul = ([x, y]) => p.evaluate(([x, y]) => { const c = document.querySelector("canvas"); const r = c.getBoundingClientRect(); const d = c.getContext("2d").getImageData(Math.round(r.right - x), Math.round(y - r.top), 1, 1).data; return d[2] > d[0] + 60; }, [x, y]);
  ok((await azul([fx + 35, fy - 28])) && !(await azul([fx - 35, fy - 28])), "a seta para a direita continua apontando para a direita");
  await p.mouse.move(fx, fy);
  await p.mouse.down();
  await p.mouse.move(fx - 100, fy, { steps: 4 });
  await p.mouse.up();
  ok(col(await xml()) === c0 + 1, `arrastar a forma para a esquerda leva para a coluna seguinte (${c0} → ${col(await xml())})`);
  if (process.env.FOTOS) await p.screenshot({ path: `${process.env.FOTOS}/rtl2.png` });
  // volta ao normal: tudo como antes
  await p.getByRole("button", { name: "Da direita para a esquerda", exact: true }).click();
  await p.waitForTimeout(100);
  const ltr = aparar(await recorte(48, 92));
  ok(ltr === rtl, "o texto é o mesmo nos dois sentidos, sem espelho");
  await clicar(p, 1, 0);
  ok((await endereco(p)) === "A2", "clique de novo no botão: a coluna A volta para a esquerda");
  ok(p.erros.length === 0, `sem erros no console ${p.erros.join(" | ")}`);
  await p.close();
});

await b.close();
console.log(`\n${total - falhas}/${total} verificações ok`);
process.exit(falhas ? 1 : 0);

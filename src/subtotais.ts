import { comandoCelulas, inserirLinhas, mudancaTexto, type Comando } from "./edicao";
import { chave, type Aba, type Intervalo, type Planilha } from "./model";
import { PT_BR, type Regiao } from "./numfmt";
import { indiceParaColuna } from "./xlsx";

/** Dados → Subtotal: agrupa pelas linhas iguais de uma coluna e põe um total em cada grupo e um geral. */
export interface OpcoesSubtotal {
  /** Coluna (índice da planilha) que define os grupos: muda o valor, fecha o grupo. */
  porColuna: number;
  /** Código do SUBTOTAL: 1 média, 2 contar números, 3 contar valores, 4 máximo, 5 mínimo, 9 soma… */
  funcao: number;
  /** Colunas (índices da planilha) que recebem o total. */
  colunas: number[];
}

// o texto como aparece na célula: data vira "15/03/2023", não o número de série
const textoDe = (aba: Aba, l: number, c: number): string => {
  const cel = aba.celulas.get(chave(l, c));
  if (!cel || cel.valor === null) return "";
  return cel.texto || String(cel.valor);
};

/**
 * `area`: a 1ª linha é o cabeçalho. Os grupos são as linhas seguidas com o mesmo valor em
 * `porColuna` (como no Excel, classifique antes). Um comando só: desfazer volta tudo.
 * null se não há linha de dados ou coluna para totalizar.
 */
export function comandoSubtotais(planilha: Planilha, aba: Aba, area: Intervalo, op: OpcoesSubtotal, regiao: Regiao = PT_BR): Comando | null {
  const inicio = area.l1 + 1;
  if (area.l2 < inicio || !op.colunas.length) return null;
  const grupos: Array<{ de: number; ate: number; rotulo: string }> = [];
  for (let l = inicio; l <= area.l2; l++) {
    const t = textoDe(aba, l, op.porColuna);
    const ultimo = grupos[grupos.length - 1];
    if (ultimo && ultimo.rotulo.toLocaleLowerCase("pt-BR") === t.toLocaleLowerCase("pt-BR")) ultimo.ate = l;
    else grupos.push({ de: l, ate: l, rotulo: t });
  }
  const sep = regiao.decimal === "," ? ";" : ",";
  const formula = (de: number, ate: number, c: number): string =>
    `=SUBTOTAL(${op.funcao}${sep}${indiceParaColuna(c)}${de + 1}:${indiceParaColuna(c)}${ate + 1})`;
  const linha = (l: number, rotulo: string, de: number, ate: number): Comando =>
    comandoCelulas("Subtotal", [
      mudancaTexto(planilha, aba, l, op.porColuna, rotulo, regiao),
      ...op.colunas.map((c) => mudancaTexto(planilha, aba, l, c, formula(de, ate, c), regiao)),
    ]);
  // De baixo para cima: inserir uma linha não muda a posição dos grupos de cima. O total geral vem
  // por último, já com o intervalo final (dados e totais dos grupos), como o Excel grava.
  const planos: Array<() => Comando> = [];
  for (const g of [...grupos].reverse()) {
    planos.push(() => inserirLinhas(aba, g.ate + 1, 1, planilha));
    planos.push(() => linha(g.ate + 1, `Total ${g.rotulo}`, g.de, g.ate));
  }
  const fim = area.l2 + grupos.length;
  planos.push(() => inserirLinhas(aba, fim + 1, 1, planilha));
  planos.push(() => linha(fim + 1, "Total Geral", inicio, fim));
  // Cada passo depende do anterior (posições e células): monta na 1ª vez e depois só repete.
  const feitos: Comando[] = [];
  return {
    rotulo: "Subtotal",
    fazer() {
      if (feitos.length) for (const c of feitos) c.fazer();
      else
        for (const plano of planos) {
          const c = plano();
          c.fazer();
          feitos.push(c);
        }
    },
    desfazer() {
      for (const c of [...feitos].reverse()) c.desfazer();
    },
  };
}

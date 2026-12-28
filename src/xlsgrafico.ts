import type { Grafico, SerieGrafico, TipoGrafico } from "./model";

/**
 * Gráfico de um .xls (BIFF8): a sub-sequência BOF (tipo 0x0020) … EOF que vem logo depois do OBJ do gráfico, dentro
 * da aba. Lê o tipo de cada grupo (colunas, barras, linhas, área, pizza, dispersão, bolhas, radar), as séries com as
 * referências (AI), o título, a legenda e os limites do eixo de valores. A posição vem do desenho (MSODRAWING).
 */
export interface RegistroBiff {
  tipo: number;
  dados: Uint8Array;
}

type Formula = (rgce: Uint8Array) => string | null;

interface Grupo {
  tipo: TipoGrafico;
  empilhado: boolean;
  bolhas?: boolean;
}

const textoCurto = (d: Uint8Array, o: number, n: number): string => {
  const largo = (d[o]! & 1) !== 0;
  let s = "";
  for (let i = 0; i < n; i++) s += String.fromCharCode(largo ? d[o + 1 + 2 * i]! | (d[o + 2 + 2 * i]! << 8) : d[o + 1 + i]!);
  return s;
};

/** Lê o gráfico a partir do BOF em `regs[inicio]`; devolve o gráfico (sem posição) e o índice do EOF dele. */
export function lerGraficoXls(regs: RegistroBiff[], inicio: number, formula: Formula): { grafico: Omit<Grafico, "l" | "c" | "dx" | "dy" | "largura" | "altura"> | null; fim: number } {
  const grupos: Grupo[] = [];
  const series: Array<SerieGrafico & { grupo: number }> = [];
  let serie: (SerieGrafico & { grupo: number }) | null = null;
  let titulo: string | null = null;
  let legenda: Grafico["legenda"] = null;
  let eixoMin: number | undefined;
  let eixoMax: number | undefined;
  /** O que abriu cada BEGIN (o registro de antes), para saber de quem é o texto, a AI etc. */
  const pilha: number[] = [];
  let anterior = 0;
  let textoEhTitulo = false;
  let textoDoBloco: string | null = null;
  let aninhados = 0;
  let k = inicio + 1;
  for (; k < regs.length; k++) {
    const { tipo, dados } = regs[k]!;
    const d = new DataView(dados.buffer, dados.byteOffset, dados.byteLength);
    if (tipo === 0x0809) aninhados++;
    if (tipo === 0x000a) {
      if (aninhados === 0) break;
      aninhados--;
      continue;
    }
    if (aninhados) continue;
    switch (tipo) {
      case 0x1033: pilha.push(anterior); break; // BEGIN
      case 0x1034: { // END
        const dono = pilha.pop();
        if (dono === 0x1003) serie = null;
        if (dono === 0x1025) {
          if (textoEhTitulo && textoDoBloco !== null) titulo = textoDoBloco;
          textoEhTitulo = false;
          textoDoBloco = null;
        }
        break;
      }
      case 0x1003: serie = { valores: "", grupo: 0 }; series.push(serie); break; // SERIES
      case 0x1045: if (serie && dados.length >= 2) serie.grupo = d.getUint16(0, true); break; // SERTOCRT
      case 0x1051: if (serie && dados.length >= 8) { // AI: 0 nome, 1 valores, 2 categorias (ou X), 3 tamanhos
        const id = dados[0]!;
        const cce = d.getUint16(6, true);
        if (dados[1] !== 2 || !cce || 8 + cce > dados.length) break;
        const ref = formula(dados.subarray(8, 8 + cce));
        if (!ref) break;
        if (id === 0) serie.nomeRef = ref;
        else if (id === 1) serie.valores = ref;
        else if (id === 2) serie.categorias = ref;
        else if (id === 3) serie.tamanhos = ref;
        break;
      }
      case 0x100d: if (dados.length >= 3) { // SERIESTEXT
        const t = textoCurto(dados, 3, dados[2]!);
        if (pilha.at(-1) === 0x1025) textoDoBloco = t;
        else if (serie && !serie.nomeRef) serie.nome = t;
        break;
      }
      case 0x1027: if (dados.length >= 2 && d.getUint16(0, true) === 1) textoEhTitulo = true; break; // OBJECTLINK do título
      case 0x1017: if (dados.length >= 6) { // BAR
        const f = d.getUint16(4, true);
        grupos.push({ tipo: f & 1 ? "barra" : "coluna", empilhado: (f & 6) !== 0 });
        break;
      }
      case 0x1018: grupos.push({ tipo: "linha", empilhado: dados.length >= 2 && (d.getUint16(0, true) & 3) !== 0 }); break;
      case 0x101a: grupos.push({ tipo: "area", empilhado: dados.length >= 2 && (d.getUint16(0, true) & 3) !== 0 }); break;
      case 0x1019: grupos.push({ tipo: dados.length >= 4 && d.getUint16(2, true) > 0 ? "rosca" : "pizza", empilhado: false }); break; // PIE (com furo = rosca)
      case 0x101b: grupos.push({ tipo: "dispersao", empilhado: false, bolhas: dados.length >= 6 && (d.getUint16(4, true) & 1) !== 0 }); break;
      case 0x103e: case 0x1040: grupos.push({ tipo: "radar", empilhado: false }); break; // RADAR, RADARAREA
      case 0x1015: if (dados.length >= 17) { // LEGEND
        const w = dados[16]!;
        legenda = w === 0 ? "b" : w === 2 ? "t" : w === 4 ? "l" : "r";
        break;
      }
      case 0x101f: if (dados.length >= 42) { // VALUERANGE: mín e máx com as bandeiras de automático
        const f = d.getUint16(40, true);
        if (!(f & 1)) eixoMin = d.getFloat64(0, true);
        if (!(f & 2)) eixoMax = d.getFloat64(8, true);
        break;
      }
      default: break;
    }
    anterior = tipo;
  }
  const validas = series.filter((s) => s.valores);
  if (!grupos.length || !validas.length) return { grafico: null, fim: k };
  const principal = grupos[0]!;
  let tipo: TipoGrafico = principal.bolhas ? "bolhas" : principal.tipo;
  const combinacao = grupos.length > 1 && grupos.every((g) => g.tipo === "coluna" || g.tipo === "linha") && new Set(grupos.map((g) => g.tipo)).size > 1;
  if (combinacao) tipo = "combinacao";
  const saida: SerieGrafico[] = validas.map(({ grupo, ...s }) => {
    const out: SerieGrafico = { ...s };
    if (tipo === "dispersao" || tipo === "bolhas") {
      out.x = s.categorias;
      delete out.categorias;
    }
    if (tipo !== "bolhas") delete out.tamanhos;
    if (combinacao) out.tipoSerie = grupos[grupo]?.tipo === "linha" ? "linha" : "coluna";
    return out;
  });
  return {
    grafico: { tipo, titulo, series: saida, legenda, empilhado: principal.empilhado, ...(eixoMin !== undefined ? { eixoMin } : {}), ...(eixoMax !== undefined ? { eixoMax } : {}) },
    fim: k,
  };
}

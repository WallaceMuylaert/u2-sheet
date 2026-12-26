import type { Celula, Estilo, Planilha } from "./model";

/**
 * Edição em tempo real: quem está com a mesma planilha aberta vê as mudanças dos outros e onde cada um está.
 * O transporte é um "canal": entre guias do mesmo navegador (`CanalNavegador`) ou o do sistema que usa o U2
 * (um WebSocket no servidor, por exemplo), com a mesma interface. A mesma célula mudada por dois: vale a última.
 */
export type MensagemColaboracao =
  | { tipo: "ola"; de: string; nome: string; cor: string }
  | { tipo: "celulas"; de: string; aba: string; celulas: Array<{ l: number; c: number; cel: CelulaNaRede | null }> }
  | { tipo: "pasta"; de: string; para?: string | undefined; bytes: Uint8Array }
  | { tipo: "cursor"; de: string; nome: string; cor: string; aba: string; l: number; c: number }
  | { tipo: "tchau"; de: string };

/** A célula com o estilo junto (o número do estilo não é o mesmo em cada computador). */
export interface CelulaNaRede {
  valor: Celula["valor"];
  formula?: string | undefined;
  erro?: boolean | undefined;
  estilo: Estilo;
}

export interface CanalColaboracao {
  enviar(m: MensagemColaboracao): void;
  /** Chamado a cada mensagem dos outros (nunca com as próprias). */
  aoReceber(f: (m: MensagemColaboracao) => void): void;
  fechar(): void;
}

/** Entre guias e janelas do mesmo navegador (BroadcastChannel). `sala` separa os arquivos. */
export class CanalNavegador implements CanalColaboracao {
  readonly #bc: BroadcastChannel;
  constructor(sala: string) {
    this.#bc = new BroadcastChannel(`u2-sheet:${sala}`);
  }
  enviar(m: MensagemColaboracao): void {
    this.#bc.postMessage(m);
  }
  aoReceber(f: (m: MensagemColaboracao) => void): void {
    this.#bc.addEventListener("message", (e: MessageEvent) => f(e.data as MensagemColaboracao));
  }
  fechar(): void {
    this.#bc.close();
  }
}

/** Dois canais ligados um ao outro na memória (para testes e demonstração). */
export function parDeCanais(): [CanalColaboracao, CanalColaboracao] {
  const ouvintes: Array<Array<(m: MensagemColaboracao) => void>> = [[], []];
  const canal = (i: 0 | 1): CanalColaboracao => ({
    enviar: (m) => queueMicrotask(() => ouvintes[1 - i]!.forEach((f) => f(structuredClone(m)))),
    aoReceber: (f) => void ouvintes[i]!.push(f),
    fechar: () => void (ouvintes[i] = []),
  });
  return [canal(0), canal(1)];
}

export const paraRede = (p: Planilha, cel: Celula | undefined): CelulaNaRede | null =>
  cel ? { valor: cel.valor, ...(cel.formula !== undefined ? { formula: cel.formula } : {}), ...(cel.erro ? { erro: true } : {}), estilo: p.estilos[cel.estilo] ?? p.estilos[0]! } : null;

/** O número do estilo nesta pasta (acha um igual ou acrescenta). */
export function estiloLocal(p: Planilha, e: Estilo): number {
  const alvo = JSON.stringify(e);
  const i = p.estilos.findIndex((x) => JSON.stringify(x) === alvo);
  if (i >= 0) return i;
  p.estilos.push(structuredClone(e));
  return p.estilos.length - 1;
}

/** Cor de cada pessoa a partir do nome (a mesma pessoa tem sempre a mesma cor). */
export function corDaPessoa(nome: string): string {
  const cores = ["#D83B01", "#0078D4", "#107C10", "#8764B8", "#C239B3", "#00838F", "#CA5010", "#4F6BED"];
  let h = 0;
  for (const ch of nome) h = (h * 31 + ch.charCodeAt(0)) >>> 0;
  return cores[h % cores.length]!;
}

export const novoIdDeSessao = (): string => `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`;

/**
 * Histórico de versões: cópias da pasta guardadas de tempos em tempos e ao salvar, para voltar a uma delas.
 * Onde ficam é um "armazém": no navegador (IndexedDB, o padrão) ou o que o sistema que usa o U2 der (um servidor).
 */
export interface InfoVersao {
  id: string;
  /** Quando foi guardada (ms desde 1970). */
  quando: number;
  /** "Automática", "Salva", "Antes de restaurar"… */
  rotulo: string;
  tamanho: number;
}

export interface ArmazemVersoes {
  listar(chave: string): Promise<InfoVersao[]>;
  gravar(chave: string, bytes: Uint8Array, rotulo: string): Promise<InfoVersao>;
  ler(chave: string, id: string): Promise<Uint8Array | null>;
  apagar(chave: string, id: string): Promise<void>;
}

/** Mantém só as `maximo` mais novas (as outras são apagadas). */
export async function podar(armazem: ArmazemVersoes, chave: string, maximo: number): Promise<void> {
  const lista = await armazem.listar(chave);
  for (const v of lista.sort((a, b) => b.quando - a.quando).slice(Math.max(1, maximo))) await armazem.apagar(chave, v.id);
}

let contador = 0;
const novoId = (quando: number): string => `${quando.toString(36)}-${(contador++).toString(36)}-${Math.random().toString(36).slice(2, 8)}`;

/** Na memória (para testes, ou para quem não quer guardar nada no navegador). */
export class ArmazemNaMemoria implements ArmazemVersoes {
  readonly #dados = new Map<string, Array<InfoVersao & { bytes: Uint8Array }>>();
  constructor(readonly agora: () => number = Date.now) {}
  async listar(chave: string): Promise<InfoVersao[]> {
    return (this.#dados.get(chave) ?? []).map(({ bytes: _, ...info }) => info).sort((a, b) => b.quando - a.quando);
  }
  async gravar(chave: string, bytes: Uint8Array, rotulo: string): Promise<InfoVersao> {
    const quando = this.agora();
    const info = { id: novoId(quando), quando, rotulo, tamanho: bytes.length };
    (this.#dados.get(chave) ?? this.#dados.set(chave, []).get(chave)!).push({ ...info, bytes: bytes.slice() });
    return info;
  }
  async ler(chave: string, id: string): Promise<Uint8Array | null> {
    return this.#dados.get(chave)?.find((v) => v.id === id)?.bytes.slice() ?? null;
  }
  async apagar(chave: string, id: string): Promise<void> {
    const lista = this.#dados.get(chave);
    if (lista) this.#dados.set(chave, lista.filter((v) => v.id !== id));
  }
}

/** No navegador, em IndexedDB (fica no computador da pessoa; outro navegador não vê). */
export class ArmazemIndexedDB implements ArmazemVersoes {
  readonly #banco: Promise<IDBDatabase>;
  constructor(nome = "u2-sheet-versoes") {
    this.#banco = new Promise((ok, falha) => {
      const r = indexedDB.open(nome, 1);
      r.onupgradeneeded = () => {
        const os = r.result.createObjectStore("versoes", { keyPath: "id" });
        os.createIndex("chave", "chave");
      };
      r.onsuccess = () => ok(r.result);
      r.onerror = () => falha(r.error);
    });
  }
  async #loja(modo: IDBTransactionMode): Promise<IDBObjectStore> {
    return (await this.#banco).transaction("versoes", modo).objectStore("versoes");
  }
  #pedido<T>(r: IDBRequest<T>): Promise<T> {
    return new Promise((ok, falha) => {
      r.onsuccess = () => ok(r.result);
      r.onerror = () => falha(r.error);
    });
  }
  async listar(chave: string): Promise<InfoVersao[]> {
    const todas = (await this.#pedido((await this.#loja("readonly")).index("chave").getAll(chave))) as Array<InfoVersao & { bytes?: Uint8Array }>;
    return todas.map(({ bytes: _, ...info }) => ({ id: info.id, quando: info.quando, rotulo: info.rotulo, tamanho: info.tamanho })).sort((a, b) => b.quando - a.quando);
  }
  async gravar(chave: string, bytes: Uint8Array, rotulo: string): Promise<InfoVersao> {
    const quando = Date.now();
    const info = { id: novoId(quando), quando, rotulo, tamanho: bytes.length };
    await this.#pedido((await this.#loja("readwrite")).put({ ...info, chave, bytes: bytes.slice() }));
    return info;
  }
  async ler(_chave: string, id: string): Promise<Uint8Array | null> {
    const v = (await this.#pedido((await this.#loja("readonly")).get(id))) as { bytes?: Uint8Array } | undefined;
    return v?.bytes ?? null;
  }
  async apagar(_chave: string, id: string): Promise<void> {
    await this.#pedido((await this.#loja("readwrite")).delete(id));
  }
}

/** "25/12/2026 21:40" na região do navegador. */
export const quandoEmTexto = (ms: number, local = "pt-BR"): string =>
  new Date(ms).toLocaleString(local, { day: "2-digit", month: "2-digit", year: "numeric", hour: "2-digit", minute: "2-digit" });

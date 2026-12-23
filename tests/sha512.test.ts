import { describe, expect, it } from "vitest";
import { girarSha512 } from "../src/sha512";

/** O mesmo cálculo pela WebCrypto, um giro por vez. */
async function referencia(h: Uint8Array, giros: number, antes: boolean): Promise<Uint8Array> {
  for (let i = 0; i < giros; i++) {
    const m = new Uint8Array(68);
    m.set(h, antes ? 4 : 0);
    new DataView(m.buffer).setUint32(antes ? 0 : 64, i, true);
    h = new Uint8Array(await crypto.subtle.digest("SHA-512", m));
  }
  return h;
}

describe("giros de SHA-512 das senhas", () => {
  it("dá o mesmo que a WebCrypto, com o contador antes ou depois, para vários começos", async () => {
    for (let n = 0; n < 40; n++) {
      const h = crypto.getRandomValues(new Uint8Array(64));
      for (const antes of [false, true]) expect(await girarSha512(h, 25, antes)).toEqual(await referencia(h, 25, antes));
    }
  });

  it("contador acima de 255 e pausa no meio; zero giros devolve o começo", async () => {
    const h = new Uint8Array(64).fill(255);
    expect(await girarSha512(h, 5300, true)).toEqual(await referencia(h, 5300, true));
    expect(await girarSha512(h, 0, true)).toEqual(h);
  });

  it("dois cálculos ao mesmo tempo não se misturam", async () => {
    const a = new Uint8Array(64).fill(1);
    const b = new Uint8Array(64).fill(2);
    const juntos = await Promise.all([girarSha512(a, 11_000, false), girarSha512(b, 11_000, true)]);
    expect(juntos).toEqual([await girarSha512(a, 11_000, false), await girarSha512(b, 11_000, true)]);
  });
});

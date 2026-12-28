import { strFromU8, unzipSync } from "fflate";
import { lerRelacoes } from "../src/pacote";
import { attr, els } from "../src/xml";

/** Confere um .xlsx por dentro: toda ligação tem destino, todo `rId` citado existe, toda parte tem tipo e dono. */
export function problemasDoPacote(b: Uint8Array): string[] {
  const zip = unzipSync(b);
  const nomes = Object.keys(zip);
  const erros: string[] = [];
  const tipos = strFromU8(zip["[Content_Types].xml"]!);
  const padrao = new Set(els(tipos, "Default").map((d) => attr(d, "Extension")));
  const proprios = els(tipos, "Override").map((d) => (attr(d, "PartName") ?? "").slice(1));
  if (new Set(proprios).size !== proprios.length) erros.push("tipo de conteúdo repetido");
  for (const p of proprios) if (!zip[p]) erros.push(`tipo de uma parte que não existe: ${p}`);
  const citadas = new Set<string>();
  for (const n of nomes.filter((x) => x.endsWith(".rels"))) {
    const dona = n.replace(/_rels\/([^/]+)\.rels$/, "$1");
    if (n !== "_rels/.rels" && !zip[dona]) erros.push(`relações sem dona: ${n}`);
    const rels = lerRelacoes(strFromU8(zip[n]!), n === "_rels/.rels" ? "" : dona);
    if (new Set(rels.map((r) => r.id)).size !== rels.length) erros.push(`rId repetido em ${n}`);
    for (const r of rels) {
      if (r.externa || r.crua) continue;
      citadas.add(r.alvo);
      if (!zip[r.alvo]) erros.push(`${n}: falta ${r.alvo}`);
    }
  }
  for (const n of nomes) {
    if (n.endsWith(".rels") || n === "[Content_Types].xml") continue;
    if (!citadas.has(n)) erros.push(`parte sem dono: ${n}`);
    if (!proprios.includes(n) && !padrao.has(n.split(".").pop()!)) erros.push(`sem tipo: ${n}`);
    if (!/\.(xml|vml)$/.test(n)) continue;
    const x = strFromU8(zip[n]!);
    if (/"u2r\d+"/.test(x)) erros.push(`ficha solta em ${n}`);
    const r = n.replace(/([^/]+)$/, "_rels/$1.rels");
    const ids = new Set(zip[r] ? lerRelacoes(strFromU8(zip[r]!), n).map((y) => y.id) : []);
    for (const m of x.matchAll(/\s(?:r:(?:id|embed|link|dm|lo|qs|cs|pict)|o:relid)="([^"]+)"/g)) if (!ids.has(m[1]!)) erros.push(`${n}: ${m[0].trim()} sem relação`);
    // XML bem formado: abre e fecha na mesma ordem
    const pilha: string[] = [];
    for (const m of x.matchAll(/<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<(\/?)([\w.:-]+)(?:[^>"]|"[^"]*")*?(\/?)>/g)) {
      if (!m[2] || m[3]) continue;
      if (!m[1]) pilha.push(m[2]);
      else if (pilha.pop() !== m[2]) {
        erros.push(`${n}: XML mal formado perto de ${m[2]}`);
        break;
      }
    }
    if (pilha.length && !erros.some((e) => e.startsWith(`${n}: XML`))) erros.push(`${n}: faltou fechar ${pilha.pop()}`);
  }
  return erros;
}

// @ts-ignore sem tipos do node
import { readFileSync } from "node:fs";
import { expect, it } from "vitest";

const ler = (f: string): string => readFileSync(new URL(`../${f}`, import.meta.url), "utf8") as string;

it("a versão é a mesma em todo lugar (pacote, servidor MCP e o que mudou)", () => {
  const { version } = JSON.parse(ler("package.json")) as { version: string };
  expect(/name: "u2-sheet", version: "([^"]+)"/.exec(ler("src/mcp.ts"))?.[1]).toBe(version);
  expect(ler("CHANGELOG.md")).toContain(`## [${version}]`);
});

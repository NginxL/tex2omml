import { readFileSync } from "node:fs";
import { describe, it, expect } from "vitest";

const read = (f: string) => JSON.parse(readFileSync(new URL(`../${f}`, import.meta.url), "utf8"));

describe("server.json (MCP Registry)", () => {
  const pkg = read("package.json");
  const server = read("server.json");
  it("matches package.json", () => {
    expect(server.name).toBe(pkg.mcpName);
    expect(server.version).toBe(pkg.version);
    expect(server.packages[0].identifier).toBe(pkg.name);
    expect(server.packages[0].version).toBe(pkg.version);
  });
  it("has a short enough description", () => expect(server.description.length).toBeLessThanOrEqual(100));
});

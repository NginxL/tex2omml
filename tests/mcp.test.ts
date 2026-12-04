import { describe, it, expect, beforeAll } from "vitest";
import { mkdtempSync, writeFileSync, readFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import JSZip from "jszip";
import PptxGenJS from "pptxgenjs";
import { DOMParser } from "@xmldom/xmldom";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import { createServer } from "../src/mcp.js";
import { insertEquation, inspectPptx } from "../src/index.js";

async function makeDeck(): Promise<Uint8Array> {
  const pptx = new PptxGenJS();
  pptx.layout = "LAYOUT_16x9";
  pptx.addSlide().addText("Title slide", { x: 0.5, y: 0.5, w: 9, h: 1 });
  pptx.addSlide().addText("Energy: $E=mc^2$", { x: 0.5, y: 0.5, w: 9, h: 1, fontSize: 24 });
  return (await pptx.write({ outputType: "uint8array" })) as Uint8Array;
}

const wellFormed = (xml: string) => {
  const errors: string[] = [];
  new DOMParser({ onError: (l, m) => { if (l !== "warning") errors.push(m); } }).parseFromString(xml, "text/xml");
  expect(errors).toEqual([]);
};

describe("insertEquation", () => {
  it("adds a native equation shape with a unique id to the chosen slide", async () => {
    const data = await insertEquation(await makeDeck(), { slide: 2, latex: String.raw`\pdv{u}{t} = \alpha \nabla^2 u`, y: 2 });
    const zip = await JSZip.loadAsync(data);
    const xml = await zip.file("ppt/slides/slide2.xml")!.async("string");
    wellFormed(xml);
    expect(xml).toContain("<a14:m>");
    expect(xml).toContain("<m:oMathPara>");
    expect(xml).toContain('Requires="a14"');
    expect(xml).toContain("<mc:Fallback>");
    expect(xml).toContain('sz="2800"');
    const ids = [...xml.matchAll(/<p:cNvPr id="(\d+)"/g)].map((m) => m[1]);
    // The new id appears twice (Choice + Fallback); others are unique.
    expect(new Set(ids).size).toBe(ids.length - 1);
    expect(await zip.file("ppt/slides/slide1.xml")!.async("string")).not.toContain("a14:m");
  });

  it("rejects a missing slide and bad LaTeX", async () => {
    const deck = await makeDeck();
    await expect(insertEquation(deck, { slide: 5, latex: "x" })).rejects.toThrow(/2 slide/);
    await expect(insertEquation(deck, { slide: 1, latex: "\\frac{a" })).rejects.toThrow();
  });

  it("inspectPptx reports size, shapes and inserted equations", async () => {
    const data = await insertEquation(await makeDeck(), { slide: 1, latex: "a^2+b^2=c^2", x: 1, y: 3, width: 4, height: 1 });
    const info = await inspectPptx(data);
    expect(info.width).toBe(10);
    expect(info.height).toBe(5.63);
    expect(info.slides).toHaveLength(2);
    const eq = info.slides[0]!.shapes.find((s) => s.text === "[equation]");
    expect(eq).toMatchObject({ x: 1, y: 3, width: 4, height: 1 });
  });
});

describe("MCP server", () => {
  let client: Client;
  let dir: string;
  beforeAll(async () => {
    const [a, b] = InMemoryTransport.createLinkedPair();
    await createServer().connect(a);
    client = new Client({ name: "test", version: "0" });
    await client.connect(b);
    dir = mkdtempSync(join(tmpdir(), "tex2omml-mcp-"));
  });
  const call = async (name: string, args: Record<string, unknown>) => {
    const r = await client.callTool({ name, arguments: args });
    return { text: (r.content as { text: string }[])[0]!.text, isError: !!r.isError };
  };

  it("lists its tools", async () => {
    const { tools } = await client.listTools();
    expect(tools.map((t) => t.name).sort()).toEqual(["add_equation_to_slide", "convert_office_file", "inspect_pptx", "latex_to_omml"]);
  });

  it("converts a file, adds an equation and inspects the result", async () => {
    const path = join(dir, "deck.pptx");
    writeFileSync(path, await makeDeck());
    const out = join(dir, "deck.math.pptx");
    const c = await call("convert_office_file", { input_path: path, output_path: out });
    expect(c).toEqual({ text: expect.stringContaining("Converted 1 equation"), isError: false });
    const add = await call("add_equation_to_slide", { path: out, slide: 1, latex: String.raw`\ket{\psi} = \alpha\ket{0} + \beta\ket{1}`, color: "1F4E79" });
    expect(add.isError).toBe(false);
    const info = JSON.parse((await call("inspect_pptx", { path: out })).text);
    expect(info.slides[0].shapes.some((s: { text: string }) => s.text === "[equation]")).toBe(true);
    expect(info.slides[1].shapes[0].text).toContain("[equation]");
    expect(readFileSync(path).length).toBeGreaterThan(0);
  });

  it("returns tool errors instead of throwing", async () => {
    expect((await call("add_equation_to_slide", { path: join(dir, "missing.pptx"), slide: 1, latex: "x" })).isError).toBe(true);
    const bad = await call("latex_to_omml", { latex: "\\frac{a" });
    expect(bad.isError).toBe(true);
    expect(bad.text).toMatch(/^LaTeX error/);
  });

  it("latex_to_omml wraps for each target", async () => {
    expect((await call("latex_to_omml", { latex: "x^2" })).text).toMatch(/^<m:oMath>/);
    expect((await call("latex_to_omml", { latex: "x^2", target: "pptx", font_size: 20 })).text).toMatch(/^<a14:m .*sz="2000"/);
    expect((await call("latex_to_omml", { latex: "x^2", target: "docx", inline: true })).text).toMatch(/^<m:oMath xmlns:m/);
  });
});

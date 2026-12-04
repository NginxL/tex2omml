import { readFile, writeFile } from "node:fs/promises";
import { resolve } from "node:path";
import { createRequire } from "node:module";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { z } from "zod";
import { convertLatex, toDocxMath, toPptxMath } from "./core.js";
import { convertOfficeFile } from "./office.js";
import { insertEquation, inspectPptx } from "./insert.js";

const { version: VERSION } = createRequire(import.meta.url)("../package.json") as { version: string };

const text = (t: string) => ({ content: [{ type: "text" as const, text: t }] });
const fail = (t: string) => ({ content: [{ type: "text" as const, text: t }], isError: true });
const errMsg = (e: unknown) => (e instanceof Error ? e.message.split("\n")[0]! : String(e));

const LATEX_HINT =
  "LaTeX math without $ delimiters. Supports amsmath, the physics package (\\dv, \\pdv, \\ket, \\braket, \\qty, ...), " +
  "siunitx basics (\\SI, \\si, \\num) and mhchem (\\ce).";

/** Build the tex2omml MCP server. Connect it to a transport (stdio in `tex2omml mcp`). */
export function createServer(): McpServer {
  const server = new McpServer({ name: "tex2omml", version: VERSION });

  server.registerTool("convert_office_file", {
    title: "Convert LaTeX in a .pptx/.docx to native equations",
    description:
      "Replace every $...$ (inline) and $$...$$ (display) LaTeX snippet in an existing PowerPoint or Word file with native, " +
      "editable Office equations. Typical use: build a deck with python-pptx or PptxGenJS, write math as $...$ text, then call this. " +
      "Layout and other text are kept. Returns how many equations were converted and any that failed.",
    inputSchema: {
      input_path: z.string().describe("Path to the .pptx or .docx file"),
      output_path: z.string().optional().describe("Where to write the result. Default: overwrite input_path"),
      font_size: z.number().positive().optional().describe("Equation font size in points. Default: the size of the text it replaces"),
    },
    annotations: { destructiveHint: true, idempotentHint: true },
  }, async ({ input_path, output_path, font_size }) => {
    try {
      const src = resolve(input_path);
      const out = resolve(output_path ?? input_path);
      const { data, report } = await convertOfficeFile(await readFile(src), { fontSize: font_size });
      await writeFile(out, data);
      const lines = [`Converted ${report.converted} equation(s); wrote ${out}.`];
      for (const f of report.failed) lines.push(`Failed in ${f.part}: ${f.latex} (${f.error.split("\n")[0]})`);
      return report.failed.length && !report.converted ? fail(lines.join("\n")) : text(lines.join("\n"));
    } catch (e) {
      return fail(errMsg(e));
    }
  });

  server.registerTool("inspect_pptx", {
    title: "List slides and shapes of a .pptx",
    description:
      "Return the slide size and, for each slide, its shapes with position, size (inches) and text. " +
      "Use it before add_equation_to_slide to pick a slide and a free area.",
    inputSchema: { path: z.string().describe("Path to the .pptx file") },
    annotations: { readOnlyHint: true },
  }, async ({ path }) => {
    try {
      return text(JSON.stringify(await inspectPptx(await readFile(resolve(path))), null, 1));
    } catch (e) {
      return fail(errMsg(e));
    }
  });

  server.registerTool("add_equation_to_slide", {
    title: "Add a native equation to a slide",
    description:
      "Add a text box with one native, editable PowerPoint equation to an existing slide. " +
      "Positions are in inches from the top-left corner; omit them to centre the equation. Writes the file in place unless output_path is given.",
    inputSchema: {
      path: z.string().describe("Path to the .pptx file"),
      slide: z.number().int().positive().describe("1-based slide number"),
      latex: z.string().describe(LATEX_HINT),
      x: z.number().optional().describe("Left edge, inches"),
      y: z.number().optional().describe("Top edge, inches"),
      width: z.number().positive().optional().describe("Box width, inches. Default 80% of the slide width"),
      height: z.number().positive().optional().describe("Box height, inches. Default 1.5"),
      font_size: z.number().positive().optional().describe("Points. Default 28"),
      color: z.string().regex(/^[0-9A-Fa-f]{6}$/).optional().describe("RRGGBB, e.g. 1F4E79"),
      align: z.enum(["left", "center", "right"]).optional().describe("Default center"),
      inline: z.boolean().optional().describe("Typeset in inline (text) style instead of display style"),
      output_path: z.string().optional().describe("Where to write the result. Default: overwrite path"),
    },
    annotations: { destructiveHint: false },
  }, async (a) => {
    try {
      const data = await insertEquation(await readFile(resolve(a.path)), {
        slide: a.slide, latex: a.latex, x: a.x, y: a.y, width: a.width, height: a.height,
        fontSize: a.font_size, color: a.color, align: a.align, displayMode: !a.inline,
      });
      const out = resolve(a.output_path ?? a.path);
      await writeFile(out, data);
      return text(`Added the equation to slide ${a.slide}; wrote ${out}.`);
    } catch (e) {
      return fail(errMsg(e));
    }
  });

  server.registerTool("latex_to_omml", {
    title: "LaTeX to Office Math XML",
    description:
      "Convert one LaTeX equation to OMML. target 'omml' gives a bare <m:oMath>; 'pptx' an <a14:m> element for a DrawingML " +
      "paragraph (<a:p>); 'docx' an <m:oMath>/<m:oMathPara> for a Word paragraph (<w:p>). Also use it to check that LaTeX parses.",
    inputSchema: {
      latex: z.string().describe(LATEX_HINT),
      target: z.enum(["omml", "pptx", "docx"]).optional().describe("Default omml"),
      inline: z.boolean().optional(),
      font_size: z.number().positive().optional().describe("Points (pptx/docx targets)"),
    },
    annotations: { readOnlyHint: true },
  }, async ({ latex, target, inline, font_size }) => {
    try {
      const { omml, warnings } = convertLatex(latex, { displayMode: !inline });
      const xml = target === "pptx" ? toPptxMath(omml, { fontSize: font_size, display: !inline })
        : target === "docx" ? toDocxMath(omml, { fontSize: font_size, display: !inline })
        : omml;
      const notes = warnings.map((w) => `warning: <${w.element}> ${w.message}`);
      return text([xml, ...notes].join("\n"));
    } catch (e) {
      return fail(`LaTeX error: ${errMsg(e)}`);
    }
  });

  return server;
}

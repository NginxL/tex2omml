#!/usr/bin/env node
import { readFileSync, writeFileSync } from "node:fs";
import { convertLatex, convertOfficeFile } from "./index.js";

const HELP = `tex2omml: LaTeX to native, editable Office equations

Usage:
  tex2omml <in.pptx|in.docx> [-o out]   Turn $...$ and $$...$$ in a file into equations
  tex2omml --latex "<tex>" [--inline]   Print the OMML for one equation
  tex2omml mcp                          Run the MCP server (stdio) for AI assistants
  tex2omml --help

Options:
  -o, --output <file>   Output file (default: <name>.math.<ext>)
  --font-size <pt>      Equation font size (default: the size of the replaced text)
  --no-fallback         Do not keep the LaTeX text for apps without Office math
`;

function main(argv: string[]): number {
  const args = [...argv];
  const take = (flag: string[]) => {
    const i = args.findIndex((a) => flag.includes(a));
    if (i < 0) return undefined;
    const v = args[i + 1];
    args.splice(i, 2);
    return v;
  };
  const flag = (f: string) => {
    const i = args.indexOf(f);
    if (i >= 0) args.splice(i, 1);
    return i >= 0;
  };
  if (!args.length || flag("--help") || flag("-h")) {
    process.stdout.write(HELP);
    return 0;
  }
  const latex = take(["--latex", "-l"]);
  if (latex !== undefined) {
    const res = convertLatex(latex, { displayMode: !flag("--inline") });
    process.stdout.write(res.omml + "\n");
    for (const w of res.warnings) process.stderr.write(`warning: <${w.element}> ${w.message}\n`);
    return 0;
  }
  const out = take(["-o", "--output"]);
  const size = take(["--font-size"]);
  const fallback = !flag("--no-fallback");
  const input = args[0];
  if (!input) { process.stderr.write(HELP); return 2; }
  const target = out ?? input.replace(/\.(pptx|docx)$/i, ".math.$1");
  convertOfficeFile(readFileSync(input), { fontSize: size ? Number(size) : undefined, fallback })
    .then(({ data, report }) => {
      writeFileSync(target, data);
      process.stdout.write(`${report.converted} equation(s) converted -> ${target}\n`);
      for (const f of report.failed) process.stderr.write(`could not convert in ${f.part}: ${f.latex}\n  ${f.error}\n`);
      process.exitCode = report.failed.length ? 1 : 0;
    })
    .catch((e: Error) => { process.stderr.write(`error: ${e.message}\n`); process.exitCode = 2; });
  return 0;
}

async function runMcp() {
  const { StdioServerTransport } = await import("@modelcontextprotocol/sdk/server/stdio.js");
  const { createServer } = await import("./mcp.js");
  await createServer().connect(new StdioServerTransport());
}

if (process.argv[2] === "mcp") {
  runMcp().catch((e: Error) => { process.stderr.write(`error: ${e.message}\n`); process.exit(1); });
} else {
  process.exitCode = main(process.argv.slice(2));
}

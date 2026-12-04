import { readFileSync } from "node:fs";

export interface CorpusEntry { section: string; latex: string; line: number }

export function loadCorpus(path = new URL("../corpus/physics.tex", import.meta.url)): CorpusEntry[] {
  const out: CorpusEntry[] = [];
  let section = "";
  readFileSync(path, "utf8").split("\n").forEach((raw, i) => {
    const line = raw.trim();
    if (!line) return;
    if (line.startsWith("% ==")) { section = line.slice(4).trim(); return; }
    if (line.startsWith("%")) return;
    out.push({ section, latex: line, line: i + 1 });
  });
  return out;
}

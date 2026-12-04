import { readdirSync, readFileSync } from "node:fs";

export interface CorpusEntry { file: string; section: string; latex: string; line: number }

const DIR = new URL("../corpus/", import.meta.url);

/** Every equation in corpus/*.tex. One equation per line; "% ==" starts a section. */
export function loadCorpus(): CorpusEntry[] {
  const out: CorpusEntry[] = [];
  for (const file of readdirSync(DIR).filter((f) => f.endsWith(".tex")).sort()) {
    let section = "";
    readFileSync(new URL(file, DIR), "utf8").split("\n").forEach((raw, i) => {
      const line = raw.trim();
      if (!line) return;
      if (line.startsWith("% ==")) { section = line.slice(4).trim(); return; }
      if (line.startsWith("%")) return;
      out.push({ file, section, latex: line, line: i + 1 });
    });
  }
  return out;
}

import { describe, it, expect } from "vitest";
import { convertLatex } from "../src/index.js";
import { loadCorpus } from "./corpus.js";
import { assertWellFormed } from "./xml.js";

const corpus = loadCorpus();

describe("corpus", () => {
  it("has entries", () => expect(corpus.length).toBeGreaterThan(150));
  for (const { file, section, latex, line } of corpus) {
    it(`${file} ${section} L${line}: ${latex.slice(0, 60)}`, () => {
      const res = convertLatex(latex);
      assertWellFormed(res.omml);
      expect(res.warnings.filter((w) => w.element === "merror")).toEqual([]);
      expect(res.omml).not.toContain("<m:oMath></m:oMath>");
    });
  }
});

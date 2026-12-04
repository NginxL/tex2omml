import { describe, it, expect } from "vitest";
import { preprocess, formatNumber } from "../src/preprocess.js";
import { latexToOmml } from "../src/index.js";

describe("physics / siunitx preprocessing", () => {
  const cases: [string, string][] = [
    ["\\dv{f}{x}", "\\frac{\\mathrm{d} f}{\\mathrm{d} x}"],
    ["\\dv[2]{f}{x}", "\\frac{\\mathrm{d}^{2} f}{\\mathrm{d} x^{2}}"],
    ["\\dv{x}", "\\frac{\\mathrm{d}}{\\mathrm{d} x}"],
    ["\\pdv{f}{x}{y}", "\\frac{\\partial^{2} f}{\\partial x\\,\\partial y}"],
    ["\\pdv[2]{u}{x}", "\\frac{\\partial^{2} u}{\\partial x^{2}}"],
    ["\\braket{a}{b}", "\\left\\langle a\\middle| b\\right\\rangle"],
    ["\\bra{a}\\ket{b}", "\\left\\langle a\\middle| b\\right\\rangle"],
    ["\\qty(\\frac{a}{b})", "\\left( \\frac{a}{b} \\right)"],
    ["\\qty{3}{m}", "3\\,\\mathrm{m}"],
    ["\\SI{6.626e-34}{\\joule\\second}", "6.626\\times 10^{-34}\\,\\mathrm{\\joule\\second}"],
    ["\\div{\\vb{E}}", "\\nabla\\cdot {\\vb{E}}"],
    ["a \\div b", "a \\div b"],
    ["\\\\ \\dv x", "\\\\ \\dv x"],
  ];
  for (const [input, out] of cases) it(input, () => expect(preprocess(input)).toBe(out));
  it("nested", () => expect(preprocess("\\dv{\\dv{f}{x}}{t}")).toBe("\\frac{\\mathrm{d} \\frac{\\mathrm{d} f}{\\mathrm{d} x}}{\\mathrm{d} t}"));
  it("formatNumber", () => expect(formatNumber("2.998e8")).toBe("2.998\\times 10^{8}"));
  it("converts", () => expect(latexToOmml("\\pdv[2]{u}{x}")).toContain("<m:f>"));
});

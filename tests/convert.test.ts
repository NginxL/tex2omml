import { describe, it, expect } from "vitest";
import { latexToOmml, splitMath, toPptxMath, toDocxMath } from "../src/index.js";
import { assertWellFormed } from "./xml.js";

describe("structures", () => {
  it("fraction", () => expect(latexToOmml("\\frac{a}{b}")).toContain("<m:f><m:num>"));
  it("square root hides the degree", () => expect(latexToOmml("\\sqrt{x}")).toContain('<m:degHide m:val="1"/>'));
  it("nth root", () => expect(latexToOmml("\\sqrt[3]{x}")).toMatch(/<m:rad><m:deg>.*3/));
  it("sum takes its body up to the next relation", () => {
    const o = latexToOmml("Z=\\sum_n e^{-\\beta E_n}");
    expect(o).toMatch(/<m:nary>.*<m:chr m:val="∑"\/>.*<m:e><m:sSup>.*<\/m:e><\/m:nary>/);
  });
  it("integral stops at =", () => {
    const o = latexToOmml("\\int_0^1 f(x)\\,dx = F");
    const body = o.match(/<m:nary>.*?<\/m:nary>/)![0];
    expect(body).toContain("dx".slice(0, 1));
    expect(body).not.toContain(">=<");
  });
  it("closed integral uses ∮", () => expect(latexToOmml("\\oint_C f")).toContain('m:val="∮"'));
  it("left/right delimiters become m:d", () => expect(latexToOmml("\\left( x \\right)")).toMatch(/<m:d><m:dPr><m:begChr m:val="\("\/><m:endChr m:val="\)"\/>/));
  it("\\left. keeps an empty fence", () => expect(latexToOmml("\\left. x \\right|")).toContain('<m:begChr m:val=""/>'));
  it("hat is an accent", () => expect(latexToOmml("\\hat{H}")).toContain("<m:acc>"));
  it("vector arrow is an accent", () => expect(latexToOmml("\\vec{p}")).toContain('<m:chr m:val="\u20D7"/>'));
  it("matrix", () => {
    const o = latexToOmml("\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}");
    expect(o).toContain("<m:m>");
    expect(o.match(/<m:mr>/g)).toHaveLength(2);
  });
  it("align becomes an equation array with alignment points", () => {
    const o = latexToOmml("\\begin{align} a &= b \\\\ c &= d \\end{align}");
    expect(o).toContain("<m:eqArr>");
    expect(o.match(/<m:aln\/>/g)).toHaveLength(2);
  });
  it("lim puts its limit below", () => expect(latexToOmml("\\lim_{x\\to 0} f")).toMatch(/^<m:oMath><m:limLow>/));
  it("function names are upright", () => expect(latexToOmml("\\sin x")).toContain('<m:sty m:val="p"/></m:rPr><m:t xml:space="preserve">sin'));
  it("physics \\dv", () => expect(latexToOmml("\\dv{f}{x}")).toContain("<m:f>"));
  it("siunitx \\SI", () => expect(latexToOmml("\\SI{3}{\\meter\\per\\second}")).toContain("m/s".slice(0, 1)));
  it("overbrace", () => expect(latexToOmml("\\overbrace{a+b}^n")).toContain("<m:groupChr>"));
  it("boxed", () => expect(latexToOmml("\\boxed{x}")).toContain("<m:borderBox>"));
  it("tag is kept as text", () => expect(latexToOmml("E=mc^2 \\tag{1}")).toContain("(1)"));
  it("escapes XML characters", () => {
    const o = latexToOmml("a < b \\text{ \\& } c");
    expect(o).toContain("&lt;");
    expect(o).toContain("&amp;");
    assertWellFormed(o);
  });
  it("throws on invalid LaTeX", () => expect(() => latexToOmml("\\frac{a")).toThrow());
});

describe("wrappers", () => {
  it("pptx: a14:m with font size on every run", () => {
    const x = toPptxMath(latexToOmml("x^2"), { fontSize: 32, display: true });
    assertWellFormed(x);
    expect(x).toMatch(/^<a14:m/);
    expect(x).toContain("<m:oMathPara");
    expect(x.match(/sz="3200"/g)).toHaveLength(2);
  });
  it("pptx: italic variables, upright numbers", () => {
    const x = toPptxMath(latexToOmml("x2"), {});
    expect(x).toMatch(/i="1"[^>]*><a:latin[^>]*\/><\/a:rPr><m:t xml:space="preserve">x/);
    expect(x).toMatch(/i="0"[^>]*><a:latin[^>]*\/><\/a:rPr><m:t xml:space="preserve">2/);
  });
  it("docx: w:rPr with size", () => {
    const x = toDocxMath(latexToOmml("x"), { fontSize: 12 });
    assertWellFormed(x);
    expect(x).toContain('<w:sz w:val="24"/>');
  });
});

describe("splitMath", () => {
  const kinds = (s: string) => splitMath(s).map((x) => (x.type === "text" ? `T:${x.value}` : `${x.display ? "D" : "I"}:${x.value}`));
  it("inline and display", () => expect(kinds("a $x$ b $$y$$")).toEqual(["T:a ", "I:x", "T: b ", "D:y"]));
  it("\\( \\) and \\[ \\]", () => expect(kinds("\\(x\\) \\[y\\]")).toEqual(["I:x", "T: ", "D:y"]));
  it("prices are not math", () => expect(kinds("costs $5 and $10")).toEqual(["T:costs $5 and $10"]));
  it("escaped dollar", () => expect(kinds("\\$x$")).toEqual(["T:$x$"]));
  it("unclosed $ is text", () => expect(kinds("a $x")).toEqual(["T:a $x"]));
});

describe("regressions found in PowerPoint", () => {
  it("empty bases get a zero-width space, not a placeholder box", () => {
    for (const tex of ["\\Lambda^\\mu{}_\\nu", "{}^{14}_{6}C", "\\ce{H2O}"]) {
      expect(latexToOmml(tex)).not.toMatch(/<m:e><\/m:e>/);
    }
  });
  it("\\overline is a bar, not a box", () => expect(latexToOmml("\\overline{z}")).toContain('<m:bar><m:barPr><m:pos m:val="top"/>'));
  it("\\cancel strikes through", () => expect(latexToOmml("\\cancel{x}")).toContain("strikeBLTR"));
  it("thin space after function names", () => expect(latexToOmml("\\ln Z")).toContain(" "));
});

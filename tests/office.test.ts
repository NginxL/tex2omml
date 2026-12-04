import { describe, it, expect } from "vitest";
import JSZip from "jszip";
import PptxGenJS from "pptxgenjs";
import { DOMParser } from "@xmldom/xmldom";
import { convertPptx, convertDocx, convertOfficeFile } from "../src/index.js";

async function makePptx(): Promise<Uint8Array> {
  const pptx = new PptxGenJS();
  const s = pptx.addSlide();
  s.addText("Energy: $E=mc^2$ costs $5", { x: 0.5, y: 0.5, w: 9, h: 1, fontSize: 32, color: "C00000" });
  s.addText("$$\\int_0^1 x\\,dx = \\frac{1}{2}$$", { x: 0.5, y: 2, w: 9, h: 1, fontSize: 28 });
  s.addText("No math here", { x: 0.5, y: 3.5, w: 9, h: 1 });
  s.addText("$\\frac{a$", { x: 0.5, y: 4.5, w: 9, h: 1 });
  return (await pptx.write({ outputType: "uint8array" })) as Uint8Array;
}

function makeDocx(paragraphs: string[]): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`);
  zip.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
  const body = paragraphs.map((p) => `<w:p><w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">${p}</w:t></w:r></w:p>`).join("");
  zip.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}</w:body></w:document>`);
  return zip.generateAsync({ type: "uint8array" });
}

const wellFormed = (xml: string) => {
  const errors: string[] = [];
  new DOMParser({ onError: (l, m) => { if (l !== "warning") errors.push(m); } }).parseFromString(xml, "text/xml");
  expect(errors).toEqual([]);
};

describe("convertPptx", () => {
  it("replaces $...$ with native equations and keeps a fallback", async () => {
    const { data, report } = await convertPptx(await makePptx());
    expect(report.converted).toBe(2);
    expect(report.failed).toHaveLength(1);
    const xml = await (await JSZip.loadAsync(data)).file("ppt/slides/slide1.xml")!.async("string");
    wellFormed(xml);
    expect(xml.match(/<mc:AlternateContent/g)).toHaveLength(2);
    expect(xml.match(/<mc:Fallback>/g)).toHaveLength(2);
    expect(xml).toContain("<a14:m>");
    expect(xml).toContain("<m:oMathPara>");
    // the equation takes the size and colour of the text it replaces
    expect(xml).toMatch(/<m:r>(<m:rPr>.*?<\/m:rPr>)?<a:rPr lang="en-US" sz="3200"[^>]*><a:solidFill><a:srgbClr val="C00000"\/>/);
    expect(xml).toContain('sz="2800"');
    // prices and plain text are untouched
    expect(xml).toContain("costs $5");
    expect(xml).toContain("No math here");
  });
  it("can drop the fallback", async () => {
    const { data } = await convertPptx(await makePptx(), { fallback: false });
    const xml = await (await JSZip.loadAsync(data)).file("ppt/slides/slide1.xml")!.async("string");
    expect(xml).not.toContain("<mc:Fallback>");
  });
  it("is idempotent", async () => {
    const once = await convertPptx(await makePptx());
    const twice = await convertPptx(once.data);
    expect(twice.report.converted).toBe(0);
  });
});

describe("convertDocx", () => {
  it("inline and display math", async () => {
    const { data, report } = await convertDocx(await makeDocx(["The energy $E=mc^2$ is large.", "$$\\sum_{n=1}^\\infty \\frac{1}{n^2} = \\frac{\\pi^2}{6}$$"]));
    expect(report.converted).toBe(2);
    const xml = await (await JSZip.loadAsync(data)).file("word/document.xml")!.async("string");
    wellFormed(xml);
    expect(xml).toContain('xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"');
    expect(xml).toContain("<m:oMathPara>");
    expect(xml).toContain("The energy ");
    expect(xml).toContain('<w:sz w:val="24"/>');
  });
  it("detects the file type", async () => {
    const { report } = await convertOfficeFile(await makeDocx(["$x$"]));
    expect(report.converted).toBe(1);
  });
});

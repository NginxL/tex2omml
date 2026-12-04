// Builds examples/physics-gallery.pptx from the corpus: the same workflow a user
// (or an AI agent) would use: write $$...$$ as text, then convert the file.
import { writeFileSync } from "node:fs";
import PptxGenJS from "pptxgenjs";
import { convertPptx } from "../src/index.js";
import { loadCorpus } from "../tests/corpus.js";

const corpus = loadCorpus();
const pptx = new PptxGenJS();
pptx.layout = "LAYOUT_16x9";
const PER_SLIDE = 3;
for (let i = 0; i < corpus.length; i += PER_SLIDE) {
  const items = corpus.slice(i, i + PER_SLIDE);
  const s = pptx.addSlide();
  s.addText(`${items[0].section}  (${i + 1}-${i + items.length} / ${corpus.length})`, {
    x: 0.3, y: 0.15, w: 9.4, h: 0.45, fontSize: 14, bold: true, color: "404040",
  });
  items.forEach((e, j) => {
    const y = 0.7 + j * 1.6;
    s.addText(`$$${e.latex}$$`, { x: 0.3, y, w: 9.4, h: 1.15, fontSize: 20, align: "center" });
    s.addText(e.latex, { x: 0.3, y: y + 1.1, w: 9.4, h: 0.4, fontSize: 8, fontFace: "Courier New", color: "808080" });
  });
}
const raw = (await pptx.write({ outputType: "uint8array" })) as Uint8Array;
const { data, report } = await convertPptx(raw);
writeFileSync(new URL("../examples/physics-gallery.pptx", import.meta.url), data);
console.log(`gallery: ${report.converted} converted, ${report.failed.length} failed`);
for (const f of report.failed) console.log("  FAILED", f.latex, f.error);

import JSZip from "jszip";
import { DOMParser, type Element } from "@xmldom/xmldom";
import { convertLatex, toPptxMath, A_NS, A14_NS, OMML_NS, type MathRunStyle } from "./core.js";
import type { LatexOptions } from "./latex.js";
import { escapeXml } from "./mathml.js";
import { elems, fragment, serialize, MC_NS, P_NS } from "./office.js";

type Bytes = Uint8Array | ArrayBuffer;
const EMU = 914400; // per inch
const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/** Slide parts in presentation order, e.g. ["ppt/slides/slide1.xml", ...]. */
async function slideParts(zip: JSZip): Promise<string[]> {
  const pres = await zip.file("ppt/presentation.xml")?.async("string");
  const rels = await zip.file("ppt/_rels/presentation.xml.rels")?.async("string");
  if (!pres || !rels) throw new Error("Not a .pptx file");
  const targets = new Map<string, string>();
  for (const m of rels.matchAll(/<Relationship\b[^>]*>/g)) {
    const id = m[0].match(/\bId="([^"]+)"/)?.[1];
    const target = m[0].match(/\bTarget="([^"]+)"/)?.[1];
    if (id && target) targets.set(id, target.startsWith("/") ? target.slice(1) : `ppt/${target}`);
  }
  return [...pres.matchAll(/<p:sldId\b[^>]*\br:id="([^"]+)"/g)]
    .map((m) => targets.get(m[1]!))
    .filter((t): t is string => !!t);
}

export interface SlideShape {
  name: string;
  /** Position and size in inches (undefined when inherited from the layout). */
  x?: number; y?: number; width?: number; height?: number;
  text: string;
}

export interface PptxInfo {
  /** Slide size in inches. */
  width: number;
  height: number;
  slides: { index: number; shapes: SlideShape[] }[];
}

const inches = (v: string | null | undefined) => (v ? Math.round((Number(v) / EMU) * 100) / 100 : undefined);

/** Slide size and the text shapes on each slide, so a caller can choose where to put an equation. */
export async function inspectPptx(input: Bytes): Promise<PptxInfo> {
  const zip = await JSZip.loadAsync(input);
  const pres = (await zip.file("ppt/presentation.xml")?.async("string")) ?? "";
  const sz = pres.match(/<p:sldSz\b[^>]*>/)?.[0] ?? "";
  const info: PptxInfo = {
    width: inches(sz.match(/\bcx="(\d+)"/)?.[1]) ?? 10,
    height: inches(sz.match(/\bcy="(\d+)"/)?.[1]) ?? 7.5,
    slides: [],
  };
  const parts = await slideParts(zip);
  for (const [i, part] of parts.entries()) {
    const doc = new DOMParser().parseFromString(await zip.file(part)!.async("string"), "text/xml");
    const shapes: SlideShape[] = [];
    for (const sp of elems(doc, P_NS, "sp")) {
      // A shape inside mc:Fallback is a copy of the one in mc:Choice.
      if (isInFallback(sp)) continue;
      const off = elems(sp, A_NS, "off")[0];
      const ext = elems(sp, A_NS, "ext")[0];
      const text = elems(sp, A_NS, "p")
        .map((p) => elems(p, A_NS, "t").map((t) => t.textContent ?? "").join("") + (elems(p, A14_NS, "m").length ? "[equation]" : ""))
        .filter(Boolean)
        .join("\n");
      shapes.push({
        name: elems(sp, P_NS, "cNvPr")[0]?.getAttribute("name") ?? "",
        x: inches(off?.getAttribute("x")), y: inches(off?.getAttribute("y")),
        width: inches(ext?.getAttribute("cx")), height: inches(ext?.getAttribute("cy")),
        text,
      });
    }
    info.slides.push({ index: i + 1, shapes });
  }
  return info;
}

function isInFallback(n: Element): boolean {
  for (let p = n.parentNode as Element | null; p; p = p.parentNode as Element | null) {
    if (p.namespaceURI === MC_NS && p.localName === "Fallback") return true;
  }
  return false;
}

export interface InsertEquationOptions extends LatexOptions, MathRunStyle {
  /** 1-based slide number. */
  slide: number;
  latex: string;
  /** Box position and size in inches. Defaults: centred, 80% of the slide width, 1.5 in high. */
  x?: number;
  y?: number;
  width?: number;
  height?: number;
  /** Horizontal alignment of the equation in its box. Default "center". */
  align?: "left" | "center" | "right";
  /** Keep the LaTeX text as a fallback for apps without Office math. Default true. */
  fallback?: boolean;
}

/**
 * Add a text box holding one native, editable equation to a slide.
 * Throws on a LaTeX parse error or a slide number out of range.
 */
export async function insertEquation(input: Bytes, opts: InsertEquationOptions): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(input);
  const parts = await slideParts(zip);
  const part = parts[opts.slide - 1];
  if (!part) throw new Error(`Slide ${opts.slide} does not exist; the deck has ${parts.length} slide(s)`);
  const info = await inspectPptx(input);

  const display = opts.displayMode ?? true;
  const { omml } = convertLatex(opts.latex, { displayMode: display, macros: opts.macros });
  const fontSize = opts.fontSize ?? 28;
  // Always an m:oMathPara: PowerPoint treats a lone equation as a display equation and aligns it by m:jc.
  const math = toPptxMath(omml, { fontSize, color: opts.color, display: true, justify: opts.align });

  const width = opts.width ?? info.width * 0.8;
  const height = opts.height ?? 1.5;
  const x = opts.x ?? (info.width - width) / 2;
  const y = opts.y ?? (info.height - height) / 2;

  const doc = new DOMParser().parseFromString(await zip.file(part)!.async("string"), "text/xml");
  const tree = elems(doc, P_NS, "spTree")[0];
  if (!tree) throw new Error(`${part} has no shape tree`);
  const ids = elems(doc, P_NS, "cNvPr").map((e) => Number(e.getAttribute("id")) || 0);
  const id = Math.max(0, ...ids) + 1;

  const algn = { left: "l", center: "ctr", right: "r" }[opts.align ?? "center"];
  const emu = (v: number) => Math.round(v * EMU);
  const shape = (paragraphBody: string) =>
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Equation ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(width)}" cy="${emu(height)}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
    `<p:txBody><a:bodyPr wrap="square" anchor="ctr"><a:noAutofit/></a:bodyPr><a:lstStyle/>` +
    `<a:p><a:pPr algn="${algn}"/>${paragraphBody}</a:p></p:txBody></p:sp>`;
  const color = opts.color ? `<a:solidFill><a:srgbClr val="${escapeXml(opts.color)}"/></a:solidFill>` : "";
  const delim = display ? "$$" : "$";
  const fallbackRun = `<a:r><a:rPr lang="en-US" sz="${Math.round(fontSize * 100)}">${color}</a:rPr><a:t>${escapeXml(delim + opts.latex + delim)}</a:t></a:r>`;
  const xml = `<mc:AlternateContent><mc:Choice Requires="a14">${shape(math)}</mc:Choice>` +
    (opts.fallback === false ? "" : `<mc:Fallback>${shape(fallbackRun)}</mc:Fallback>`) +
    `</mc:AlternateContent>`;

  // Insert before p:extLst if present (it must stay last), else at the end.
  const ext = Array.from(tree.childNodes as unknown as ArrayLike<Element>).find((c) => c.localName === "extLst");
  for (const n of fragment(doc, xml)) tree.insertBefore(n, ext ?? null);

  const root = doc.documentElement!;
  for (const [prefix, ns] of [["mc", MC_NS], ["a14", A14_NS], ["m", OMML_NS], ["r", R_NS]] as const) {
    if (!root.getAttribute(`xmlns:${prefix}`)) root.setAttribute(`xmlns:${prefix}`, ns);
  }
  zip.file(part, serialize(doc));
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

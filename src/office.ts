import JSZip from "jszip";
import { DOMParser, XMLSerializer, type Element, type Document, type Node } from "@xmldom/xmldom";
import { splitMath, type MathSegment } from "./split.js";
import { convertLatex, pptxRunProps, docxRunProps, styleRuns, OMML_NS, A14_NS, A_NS, W_NS, type MathRunStyle } from "./core.js";
import type { LatexOptions } from "./latex.js";
import { escapeXml } from "./mathml.js";

export const MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006";
export const P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main";

export interface OfficeConvertOptions extends LatexOptions, MathRunStyle {
  /** Keep the LaTeX text as a fallback for apps without Office math (LibreOffice, Google Slides). Default true. */
  fallback?: boolean;
}

export interface OfficeConvertReport {
  converted: number;
  failed: { part: string; latex: string; error: string }[];
}

type El = Element;
type Doc = Document;

export const elems = (n: Node, ns: string, name: string): El[] =>
  Array.from((n as El).getElementsByTagNameNS(ns, name) as unknown as ArrayLike<El>);
const children = (n: Node): El[] => {
  const out: El[] = [];
  for (let c = n.firstChild; c; c = c.nextSibling) if (c.nodeType === 1) out.push(c as El);
  return out;
};

/** Parse an XML fragment whose prefixes are declared on a wrapper, and import its nodes into `doc`. */
export function fragment(doc: Doc, xml: string): Node[] {
  const wrapper = `<x xmlns:a="${A_NS}" xmlns:a14="${A14_NS}" xmlns:m="${OMML_NS}" xmlns:w="${W_NS}" xmlns:mc="${MC_NS}" xmlns:p="${P_NS}">${xml}</x>`;
  const frag = new DOMParser().parseFromString(wrapper, "text/xml");
  return children(frag.documentElement!).map((c) => doc.importNode(c, true));
}

interface MathOut {
  ok: true;
  omml: string;
}
function tryConvert(seg: Extract<MathSegment, { type: "math" }>, opts: OfficeConvertOptions, part: string, report: OfficeConvertReport): MathOut | null {
  try {
    const { omml } = convertLatex(seg.value, { displayMode: seg.display, macros: opts.macros });
    report.converted++;
    return { ok: true, omml };
  } catch (e) {
    report.failed.push({ part, latex: seg.value, error: (e as Error).message.split("\n")[0] });
    return null;
  }
}

/** Paragraph-level rewrite shared by PowerPoint and Word. */
interface ParagraphModel {
  runTag: string; // "a:r" or "w:r"
  textTag: string; // "a:t" or "w:t"
  propsTag: string; // "a:rPr" or "w:rPr"
  ns: string;
}
const PPTX: ParagraphModel = { runTag: "r", textTag: "t", propsTag: "rPr", ns: A_NS };
const DOCX: ParagraphModel = { runTag: "r", textTag: "t", propsTag: "rPr", ns: W_NS };

/**
 * Rewrite one paragraph. Returns true if any math was inserted.
 * Only paragraphs whose content is plain runs are merged; math must not span a line break or field.
 */
function rewriteParagraph(
  doc: Doc, p: El, model: ParagraphModel, kind: "pptx" | "docx",
  opts: OfficeConvertOptions, part: string, report: OfficeConvertReport,
): boolean {
  const kids = children(p);
  const runs = kids.filter((k) => k.namespaceURI === model.ns && k.localName === model.runTag);
  if (!runs.length) return false;
  const runText = (r: El) => elems(r, model.ns, model.textTag).map((t) => t.textContent ?? "").join("");
  const full = runs.map(runText).join("");
  if (!full.includes("$") && !full.includes("\\(") && !full.includes("\\[")) return false;
  const segments = splitMath(full);
  if (!segments.some((s) => s.type === "math")) return false;

  // Only merge when the runs are contiguous (nothing but properties between them).
  const allowed = kind === "pptx" ? new Set(["pPr", "r", "endParaRPr"]) : new Set(["pPr", "r", "proofErr", "bookmarkStart", "bookmarkEnd"]);
  const simple = kids.every((k) => allowed.has(k.localName ?? ""));
  if (!simple) return false;

  // Base formatting = the first run that holds the math.
  const base = runs.find((r) => /\$|\\\(|\\\[/.test(runText(r))) ?? runs[0];
  const baseProps = elems(base, model.ns, model.propsTag)[0];
  const propsXml = baseProps ? new XMLSerializer().serializeToString(baseProps) : "";

  let style: (sty?: string) => string;
  if (kind === "pptx") {
    // Copy size and colour from the replaced text so the equation matches it.
    const sz = baseProps?.getAttribute("sz");
    const fill = baseProps ? children(baseProps).filter((c) => c.localName === "solidFill").map((c) => new XMLSerializer().serializeToString(c)).join("") : "";
    style = pptxRunProps({ fontSize: opts.fontSize ?? (sz ? Number(sz) / 100 : undefined), color: opts.color }, "", fill);
  } else {
    const sz = baseProps ? elems(baseProps, W_NS, "sz")[0]?.getAttribute("w:val") : undefined;
    const color = baseProps ? elems(baseProps, W_NS, "color")[0]?.getAttribute("w:val") ?? undefined : undefined;
    style = docxRunProps({ fontSize: opts.fontSize ?? (sz ? Number(sz) / 2 : undefined), color: opts.color ?? color });
  }

  const onlyDisplay = segments.length === 1 && segments[0].type === "math" && segments[0].display;
  let xml = "";
  let any = false;
  for (const seg of segments) {
    const asText = (t: string) =>
      kind === "pptx"
        ? `<a:r>${propsXml}<a:t>${escapeXml(t)}</a:t></a:r>`
        : `<w:r>${propsXml}<w:t xml:space="preserve">${escapeXml(t)}</w:t></w:r>`;
    if (seg.type === "text") { xml += asText(seg.value); continue; }
    const res = tryConvert(seg, opts, part, report);
    if (!res) { xml += asText(seg.raw); continue; }
    any = true;
    const styled = styleRuns(res.omml, style);
    if (kind === "pptx") {
      xml += onlyDisplay
        ? `<a14:m><m:oMathPara><m:oMathParaPr><m:jc m:val="centerGroup"/></m:oMathParaPr>${styled}</m:oMathPara></a14:m>`
        : `<a14:m>${styled}</a14:m>`;
    } else {
      xml += onlyDisplay ? `<m:oMathPara>${styled}</m:oMathPara>` : styled;
    }
  }
  if (!any) return false;

  // Replace the runs, keeping pPr first and endParaRPr last.
  const anchor = kids.find((k) => k.localName === "endParaRPr") ?? null;
  for (const k of kids) if (k.localName !== "pPr" && k.localName !== "endParaRPr") p.removeChild(k);
  for (const node of fragment(doc, xml)) p.insertBefore(node, anchor);
  return true;
}

async function processPptx(zip: JSZip, opts: OfficeConvertOptions, report: OfficeConvertReport) {
  const parts = Object.keys(zip.files).filter((f) => /^ppt\/(slides|notesSlides)\/[^/]+\.xml$/.test(f));
  for (const part of parts) {
    const xml = await zip.file(part)!.async("string");
    if (!/\$|\\\(|\\\[/.test(xml)) continue;
    const doc = new DOMParser().parseFromString(xml, "text/xml");
    let changed = false;
    // Shapes and tables, outermost first; skip ones already inside mc:AlternateContent.
    const shapes = [...elems(doc, P_NS, "sp"), ...elems(doc, P_NS, "graphicFrame")];
    for (const sp of shapes) {
      if (hasAncestor(sp, MC_NS, "AlternateContent")) continue;
      const original = sp.cloneNode(true) as El;
      let shapeChanged = false;
      for (const p of elems(sp, A_NS, "p")) {
        if (rewriteParagraph(doc, p, PPTX, "pptx", opts, part, report)) shapeChanged = true;
      }
      if (!shapeChanged) continue;
      changed = true;
      const ac = doc.createElementNS(MC_NS, "mc:AlternateContent");
      const choice = doc.createElementNS(MC_NS, "mc:Choice");
      choice.setAttribute("Requires", "a14");
      sp.parentNode!.insertBefore(ac, sp);
      ac.appendChild(choice);
      choice.appendChild(sp);
      if (opts.fallback !== false) {
        const fb = doc.createElementNS(MC_NS, "mc:Fallback");
        fb.appendChild(original);
        ac.appendChild(fb);
      }
    }
    if (changed) {
      const root = doc.documentElement!;
      for (const [prefix, ns] of [["mc", MC_NS], ["a14", A14_NS], ["m", OMML_NS]] as const) {
        if (!root.getAttribute(`xmlns:${prefix}`)) root.setAttribute(`xmlns:${prefix}`, ns);
      }
      zip.file(part, serialize(doc));
    }
  }
}

/** Serialize, dropping namespace declarations that repeat the root's (left by importNode). */
export function serialize(doc: Doc): string {
  const xml = new XMLSerializer().serializeToString(doc);
  const root = doc.documentElement!;
  const declared = new Map<string, string>();
  for (let i = 0; i < root.attributes.length; i++) {
    const a = root.attributes.item(i)!;
    if (a.name.startsWith("xmlns:")) declared.set(a.name, a.value);
  }
  const rootEnd = xml.indexOf(">", xml.indexOf("<" + root.tagName)) + 1;
  const rest = xml.slice(rootEnd).replace(/ (xmlns:[\w]+)="([^"]*)"/g, (all, name: string, value: string) =>
    declared.get(name) === value ? "" : all);
  return xml.slice(0, rootEnd) + rest;
}

function hasAncestor(n: Node, ns: string, name: string): boolean {
  for (let p = n.parentNode; p; p = p.parentNode) {
    if ((p as El).namespaceURI === ns && (p as El).localName === name) return true;
  }
  return false;
}

async function processDocx(zip: JSZip, opts: OfficeConvertOptions, report: OfficeConvertReport) {
  const parts = Object.keys(zip.files).filter((f) => /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(f));
  for (const part of parts) {
    const xml = await zip.file(part)!.async("string");
    if (!/\$|\\\(|\\\[/.test(xml)) continue;
    const doc = new DOMParser().parseFromString(xml, "text/xml");
    let changed = false;
    for (const p of elems(doc, W_NS, "p")) {
      if (rewriteParagraph(doc, p, DOCX, "docx", opts, part, report)) changed = true;
    }
    if (changed) {
      const root = doc.documentElement!;
      if (!root.getAttribute("xmlns:m")) root.setAttribute("xmlns:m", OMML_NS);
      zip.file(part, serialize(doc));
    }
  }
}

type Bytes = Uint8Array | ArrayBuffer;

/** Replace $...$ / $$...$$ LaTeX in a .pptx with native, editable PowerPoint equations. */
export async function convertPptx(input: Bytes, opts: OfficeConvertOptions = {}): Promise<{ data: Uint8Array; report: OfficeConvertReport }> {
  const zip = await JSZip.loadAsync(input);
  const report: OfficeConvertReport = { converted: 0, failed: [] };
  await processPptx(zip, opts, report);
  return { data: await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" }), report };
}

/** Replace $...$ / $$...$$ LaTeX in a .docx with native, editable Word equations. */
export async function convertDocx(input: Bytes, opts: OfficeConvertOptions = {}): Promise<{ data: Uint8Array; report: OfficeConvertReport }> {
  const zip = await JSZip.loadAsync(input);
  const report: OfficeConvertReport = { converted: 0, failed: [] };
  await processDocx(zip, opts, report);
  return { data: await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" }), report };
}

/** Detect the file type from its contents and convert it. */
export async function convertOfficeFile(input: Bytes, opts: OfficeConvertOptions = {}) {
  const zip = await JSZip.loadAsync(input);
  if (zip.file("ppt/presentation.xml")) return convertPptx(input, opts);
  if (zip.file("word/document.xml")) return convertDocx(input, opts);
  throw new Error("Not a .pptx or .docx file");
}

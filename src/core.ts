import { latexToMathml, type LatexOptions } from "./latex.js";
import { mathmlToOmml, escapeXml, type ConvertWarning } from "./mathml.js";


export const OMML_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math";
export const A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main";
export const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
export const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

export interface ConvertResult {
  /** An <m:oMath> element, without namespace declarations. */
  omml: string;
  mathml: string;
  warnings: ConvertWarning[];
}

/** Convert LaTeX math (without $ delimiters) to OMML. Throws on a LaTeX parse error. */
export function convertLatex(tex: string, opts: LatexOptions = {}): ConvertResult {
  const mathml = latexToMathml(tex, opts);
  const { omml, warnings } = mathmlToOmml(mathml);
  return { omml, mathml, warnings };
}

/** Convert LaTeX math to an <m:oMath> string. */
export function latexToOmml(tex: string, opts: LatexOptions = {}): string {
  return convertLatex(tex, opts).omml;
}

/** Text formatting applied to every run of an equation. */
export interface MathRunStyle {
  /** Font size in points, e.g. 32. */
  fontSize?: number;
  /** Colour as RRGGBB hex, e.g. "1F4E79". */
  color?: string;
}

/** Add per-run properties to every <m:r> of an OMML fragment. */
function styleRuns(omml: string, rPr: (sty: string | undefined) => string): string {
  return omml.replace(/<m:r>(<m:rPr>(.*?)<\/m:rPr>)?/g, (_all, mrPr: string | undefined, inner: string | undefined) => {
    const sty = inner?.match(/<m:sty m:val="(\w+)"\/>/)?.[1];
    return `<m:r>${mrPr ?? ""}${rPr(sty)}`;
  });
}

/**
 * DrawingML run properties for math in PowerPoint. `extra` is raw inner XML
 * (e.g. <a:solidFill>) copied from the text the equation replaces.
 */
export function pptxRunProps(style: MathRunStyle = {}, extraAttrs = "", extraInner = ""): (sty?: string) => string {
  return (sty) => {
    const italic = sty === undefined || sty === "i" || sty === "bi";
    const bold = sty === "b" || sty === "bi";
    const sz = style.fontSize ? ` sz="${Math.round(style.fontSize * 100)}"` : "";
    const fill = style.color ? `<a:solidFill><a:srgbClr val="${escapeXml(style.color)}"/></a:solidFill>` : extraInner;
    return `<a:rPr lang="en-US"${sz}${extraAttrs} i="${italic ? 1 : 0}" b="${bold ? 1 : 0}">${fill}` +
      `<a:latin typeface="Cambria Math" panose="02040503050406030204" pitchFamily="18" charset="0"/></a:rPr>`;
  };
}

const JC = { left: "left", center: "centerGroup", right: "right" } as const;

export interface PptxMathOptions extends MathRunStyle {
  /** Wrap in <m:oMathPara> as a display equation. Default false. */
  display?: boolean;
  /** Alignment of a display equation in its paragraph. Default "center". */
  justify?: "left" | "center" | "right";
}

/**
 * Wrap OMML as PowerPoint math: an <a14:m> element to put inside an <a:p>.
 * The shape that holds it must sit in mc:AlternateContent/mc:Choice Requires="a14";
 * see `wrapShapeForMath`.
 */
export function toPptxMath(omml: string, opts: PptxMathOptions = {}): string {
  const styled = styleRuns(omml, pptxRunProps(opts));
  const body = opts.display
    ? `<m:oMathPara xmlns:m="${OMML_NS}"><m:oMathParaPr><m:jc m:val="${JC[opts.justify ?? "center"]}"/></m:oMathParaPr>${styled}</m:oMathPara>`
    : styled.replace("<m:oMath>", `<m:oMath xmlns:m="${OMML_NS}">`);
  return `<a14:m xmlns:a14="${A14_NS}">${body}</a14:m>`;
}

/**
 * Wrap a <p:sp> or <p:graphicFrame> that contains <a14:m> so PowerPoint reads the math,
 * and other apps (LibreOffice, Google Slides) show `fallback` (e.g. the original LaTeX text).
 */
export function wrapShapeForMath(shapeWithMath: string, fallback = ""): string {
  return `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">` +
    `<mc:Choice xmlns:a14="${A14_NS}" Requires="a14">${shapeWithMath}</mc:Choice>` +
    (fallback ? `<mc:Fallback>${fallback}</mc:Fallback>` : "") +
    `</mc:AlternateContent>`;
}

/** WordprocessingML run properties for math in Word. */
export function docxRunProps(style: MathRunStyle = {}, extraInner = ""): (sty?: string) => string {
  return () => {
    const sz = style.fontSize ? `<w:sz w:val="${Math.round(style.fontSize * 2)}"/><w:szCs w:val="${Math.round(style.fontSize * 2)}"/>` : "";
    const color = style.color ? `<w:color w:val="${escapeXml(style.color)}"/>` : "";
    return `<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/>${color || extraInner}${sz}</w:rPr>`;
  };
}

export interface DocxMathOptions extends MathRunStyle {
  display?: boolean;
}

/** Wrap OMML for a Word paragraph: <m:oMath> (inline) or <m:oMathPara> (display). */
export function toDocxMath(omml: string, opts: DocxMathOptions = {}): string {
  const styled = styleRuns(omml, docxRunProps(opts));
  return opts.display
    ? `<m:oMathPara xmlns:m="${OMML_NS}">${styled}</m:oMathPara>`
    : styled.replace("<m:oMath>", `<m:oMath xmlns:m="${OMML_NS}">`);
}

export { styleRuns };

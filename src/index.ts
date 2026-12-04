export {
  convertLatex, latexToOmml, toPptxMath, toDocxMath, wrapShapeForMath,
  OMML_NS, A14_NS, type ConvertResult, type MathRunStyle, type PptxMathOptions, type DocxMathOptions,
} from "./core.js";
export { latexToMathml, SIUNITX_MACROS, type LatexOptions } from "./latex.js";
export { mathmlToOmml, type ConvertWarning, type MathmlToOmmlResult } from "./mathml.js";
export { splitMath, type MathSegment } from "./split.js";
export { convertPptx, convertDocx, convertOfficeFile, type OfficeConvertOptions, type OfficeConvertReport } from "./office.js";
export { insertEquation, inspectPptx, type InsertEquationOptions, type PptxInfo, type SlideShape } from "./insert.js";

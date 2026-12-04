import temml from "temml";
import { preprocess } from "./preprocess.js";

/**
 * A small siunitx subset. Temml already covers the `physics` package
 * (\dv, \pdv, \ket, \braket, \qty, ...); siunitx is not covered, so we add
 * the common commands as macros.
 */
const UNITS: Record<string, string> = {
  meter: "m", metre: "m", second: "s", kilogram: "kg", gram: "g", ampere: "A",
  kelvin: "K", mole: "mol", candela: "cd", hertz: "Hz", newton: "N", pascal: "Pa",
  joule: "J", watt: "W", coulomb: "C", volt: "V", ohm: "\\Omega", farad: "F",
  tesla: "T", henry: "H", weber: "Wb", siemens: "S", becquerel: "Bq", gray: "Gy",
  electronvolt: "eV", liter: "L", litre: "L", angstrom: "\\mathring{A}",
  atm: "atm", minute: "min", hour: "h", radian: "rad", steradian: "sr",
  degree: "^{\\circ}", celsius: "^{\\circ}\\mathrm{C}", degreeCelsius: "^{\\circ}\\mathrm{C}",
  percent: "\\%", barn: "b", dalton: "Da", lightyear: "ly", parsec: "pc", au: "au",
  // prefixes
  yocto: "y", zepto: "z", atto: "a", femto: "f", pico: "p", nano: "n", micro: "\\mu ",
  milli: "m", centi: "c", deci: "d", deca: "da", hecto: "h", kilo: "k", mega: "M",
  giga: "G", tera: "T", peta: "P", exa: "E",
};

export const SIUNITX_MACROS: Record<string, string> = {
  "\\si": "\\mathrm{#1}",
  "\\unit": "\\mathrm{#1}",
  "\\per": "/",
  "\\squared": "^{2}",
  "\\cubed": "^{3}",
  "\\tothe": "^{#1}",
  ...Object.fromEntries(Object.entries(UNITS).map(([k, v]) => [`\\${k}`, v])),
};

export interface LatexOptions {
  /** Render as a display equation (true) or inline (false). Default true. */
  displayMode?: boolean;
  /** Extra macros, e.g. { "\\R": "\\mathbb{R}" }. */
  macros?: Record<string, string>;
}

/** LaTeX math (no $ delimiters) to MathML, using Temml. Throws on a parse error. */
export function latexToMathml(tex: string, opts: LatexOptions = {}): string {
  return temml.renderToString(preprocess(tex), {
    xml: true,
    displayMode: opts.displayMode ?? true,
    throwOnError: true,
    // Temml mutates the macros object for \def / \newcommand; give it a fresh copy.
    macros: { ...SIUNITX_MACROS, ...opts.macros },
  });
}

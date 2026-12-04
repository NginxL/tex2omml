import { DOMParser, type Element } from "@xmldom/xmldom";

/** Large operators that become OMML n-ary objects (∑, ∫, ...). */
const NARY = new Set([
  "∑", "∏", "∐", "∫", "∬", "∭", "⨌", "∮", "∯", "∰", "∱", "∲", "∳",
  "⋃", "⋂", "⋁", "⋀", "⨀", "⨁", "⨂", "⨄", "⨆",
]);
const INTEGRALS = new Set(["∫", "∬", "∭", "⨌", "∮", "∯", "∰", "∱", "∲", "∳"]);
/** Operators that end the body of a large operator: ∫ f dx = ... */
const NARY_STOP = new Set(["=", "≠", "<", ">", "≤", "≥", "≈", "≃", "≅", "≡", "∼", "∝", "+", "−", "-", "±", "∓", ",", ";", "→", "⇒", "⟹", "⇔"]);
/** Function-like names with limits under them (\lim_{x\to0}). */
const LIM_FUNCS = new Set(["lim", "liminf", "limsup", "max", "min", "sup", "inf", "arg max", "arg min", "argmax", "argmin", "det", "Pr", "gcd"]);
/** Accents that MathML puts in <mover>, mapped to the combining characters OMML expects. */
const ACCENTS: Record<string, string> = {
  "ˆ": "̂", "^": "̂", "̂": "̂",
  "ˇ": "̌", "̌": "̌",
  "˜": "̃", "~": "̃", "̃": "̃",
  "´": "́", "ˊ": "́", "`": "̀", "ˋ": "̀",
  "˘": "̆", "˙": "̇", ".": "̇", "¨": "̈", "˚": "̊",
  "→": "⃗", "⃗": "⃗", "←": "⃖",
  "‾": "̅", "¯": "̅",
};
const OVER_BAR = new Set(["‾", "¯", "_", "―", "─"]);
const GROUP_CHARS = new Set(["⏞", "⏟", "︷", "︸", "⏜", "⏝", "⎴", "⎵"]);

const MATH_NS = "http://www.w3.org/1998/Math/MathML";

export interface ConvertWarning {
  element: string;
  message: string;
}

type El = Element;

function kids(n: El): El[] {
  const out: El[] = [];
  for (let c = n.firstChild; c; c = c.nextSibling) if (c.nodeType === 1) out.push(c as El);
  return out;
}

export function escapeXml(s: string): string {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

const text = (n: El) => (n.textContent ?? "").replace(/\s+/g, " ").trim();
const isLetterLike = (s: string) => /^\p{L}$/u.test(s);

/** Strip single-child <mrow> wrappers. */
const isBoxed = (n: El) => n.localName === "mrow" && /border\s*:/.test(n.getAttribute("style") ?? "");

function unwrap(n: El): El {
  while (!isBoxed(n) && (n.localName === "mrow" || n.localName === "mstyle" || n.localName === "mpadded") && kids(n).length === 1) {
    n = kids(n)[0];
  }
  return n;
}

function isNaryOp(n: El | undefined): boolean {
  if (!n) return false;
  n = unwrap(n);
  return n.localName === "mo" && NARY.has(text(n));
}

class Converter {
  warnings: ConvertWarning[] = [];

  run(t: string, sty?: "p" | "b" | "bi" | "i", extra = ""): string {
    if (t === "") return "";
    const rPr = sty || extra ? `<m:rPr>${extra}${sty ? `<m:sty m:val="${sty}"/>` : ""}</m:rPr>` : "";
    return `<m:r>${rPr}<m:t xml:space="preserve">${escapeXml(t)}</m:t></m:r>`;
  }

  /** Style for a token element, honouring mathvariant. */
  style(n: El, t: string, fallback?: "p"): "p" | "b" | "bi" | undefined {
    const v = n.getAttribute("mathvariant");
    if (v === "normal") return "p";
    if (v === "bold") return "b";
    if (v === "bold-italic") return "bi";
    return fallback;
  }

  seq(nodesIn: El[]): string {
    const nodes = nodesIn.map(unwrap).filter((n) => !(n.localName === "mo" && text(n) === "⁡"));
    let out = "";
    for (let i = 0; i < nodes.length; i++) {
      const n = nodes[i];
      const ln = n.localName;
      const isScript = ["msub", "msup", "msubsup", "munder", "mover", "munderover"].includes(ln ?? "");
      if (isNaryOp(n) || (isScript && isNaryOp(kids(n)[0]))) {
        let j = i + 1;
        const body: El[] = [];
        while (j < nodes.length) {
          const m = nodes[j];
          if (m.localName === "mo" && NARY_STOP.has(text(m))) break;
          body.push(m);
          j++;
        }
        out += this.nary(n, this.seq(body));
        i = j - 1;
        continue;
      }
      out += this.conv(n);
    }
    return out;
  }

  nary(n: El, body: string): string {
    const k = kids(n);
    const opEl = unwrap(n.localName === "mo" ? n : k[0]);
    const op = text(opEl);
    let sub = "";
    let sup = "";
    switch (n.localName) {
      case "msub": case "munder": sub = this.conv(k[1]); break;
      case "msup": case "mover": sup = this.conv(k[1]); break;
      case "msubsup": case "munderover": sub = this.conv(k[1]); sup = this.conv(k[2]); break;
    }
    const underOver = (n.localName ?? "").startsWith("mu") || (n.localName === "mo" && !INTEGRALS.has(op));
    const loc = INTEGRALS.has(op) && !(n.localName ?? "").startsWith("mu") ? "subSup" : underOver ? "undOvr" : "subSup";
    return (
      `<m:nary><m:naryPr><m:chr m:val="${escapeXml(op)}"/><m:limLoc m:val="${loc}"/>` +
      `<m:subHide m:val="${sub ? "0" : "1"}"/><m:supHide m:val="${sup ? "0" : "1"}"/></m:naryPr>` +
      `<m:sub>${sub}</m:sub><m:sup>${sup}</m:sup><m:e>${body}</m:e></m:nary>`
    );
  }

  table(n: El): string {
    // Drop Temml's full-width padding cells (left/right gutters) and collect equation tags.
    const rows = kids(n).filter((r) => r.localName === "mtr" || r.localName === "mlabeledtr");
    let tag = "";
    const cells = rows.map((r) =>
      kids(r).filter((c) => {
        const style = c.getAttribute("style") ?? "";
        if (/width:\s*50%/.test(style)) {
          const t = text(c);
          if (t) tag = tag || t;
          return false;
        }
        return true;
      }),
    );
    const isAlign = /tml-jot|tml-align/.test(n.getAttribute("class") ?? "") ||
      kids(rows[0] ?? n).some((c) => /tml-right/.test(c.getAttribute("class") ?? "")) &&
      kids(rows[0] ?? n).some((c) => /tml-left/.test(c.getAttribute("class") ?? ""));
    let out: string;
    if (cells.every((c) => c.length === 1)) {
      // A single column: one equation per row (gather, or a tagged single equation).
      out = cells.length === 1
        ? this.seq(kids(cells[0][0]))
        : `<m:eqArr>${cells.map((c) => `<m:e>${this.seq(kids(c[0]))}</m:e>`).join("")}</m:eqArr>`;
    } else if (isAlign) {
      // align / aligned: rows of an equation array, with an alignment point at each & pair.
      out = `<m:eqArr>${cells
        .map((c) => `<m:e>${c.map((cell, i) => (i % 2 === 1 ? this.alignPoint(this.seq(kids(cell))) : this.seq(kids(cell)))).join("")}</m:e>`)
        .join("")}</m:eqArr>`;
    } else {
      const cols = Math.max(...cells.map((c) => c.length));
      const left = kids(rows[0] ?? n).every((c) => /tml-left/.test(c.getAttribute("class") ?? ""));
      const mPr = `<m:mPr><m:mcs><m:mc><m:mcPr><m:count m:val="${cols}"/><m:mcJc m:val="${left ? "left" : "center"}"/></m:mcPr></m:mc></m:mcs></m:mPr>`;
      out = `<m:m>${mPr}${cells
        .map((c) => `<m:mr>${Array.from({ length: cols }, (_, i) => `<m:e>${c[i] ? this.seq(kids(c[i])) : ""}</m:e>`).join("")}</m:mr>`)
        .join("")}</m:m>`;
    }
    if (tag) out += this.run("\u2003\u2003" + tag, "p");
    return out;
  }

  /** Mark the start of a cell as an alignment point in an equation array. */
  alignPoint(cell: string): string {
    // Schema order inside m:rPr puts m:aln after m:sty, so append it.
    if (cell.startsWith("<m:r><m:rPr>")) return cell.replace(/^<m:r><m:rPr>(.*?)<\/m:rPr>/, "<m:r><m:rPr>$1<m:aln/></m:rPr>");
    if (cell.startsWith("<m:r>")) return cell.replace("<m:r>", "<m:r><m:rPr><m:aln/></m:rPr>");
    return `<m:r><m:rPr><m:aln/></m:rPr><m:t>\u200B</m:t></m:r>${cell}`;
  }

  /** A script base; an empty one ({}^{14}C, \\ce{H2}) gets a zero-width space so no placeholder box shows. */
  base(n: El): string {
    return this.conv(n) || this.run("\u200B", "p");
  }

  conv(nIn: El): string {
    const n = unwrap(nIn);
    const k = kids(n);
    const t = text(n);
    switch (n.localName) {
      case "math": case "mstyle": case "mpadded": case "semantics": case "mrow": {
        const first = k[0];
        const last = k[k.length - 1];
        const fenced = n.localName === "mrow" && k.length >= 2 &&
          first.localName === "mo" && first.getAttribute("fence") === "true" &&
          last.localName === "mo" && last.getAttribute("fence") === "true";
        if (isBoxed(n)) return `<m:borderBox><m:e>${this.seq(k)}</m:e></m:borderBox>`;
        if (fenced) {
          const beg = text(first);
          const end = text(last);
          // \left. and \right. produce empty fences.
          return `<m:d><m:dPr><m:begChr m:val="${escapeXml(beg)}"/><m:endChr m:val="${escapeXml(end)}"/></m:dPr>` +
            `<m:e>${this.seq(k.slice(1, -1))}</m:e></m:d>`;
        }
        return this.seq(k);
      }
      case "annotation": case "annotation-xml": return "";
      case "mi": return this.run(t, this.style(n, t, [...t].length > 1 || !isLetterLike(t) ? "p" : undefined));
      case "mn": return this.run(t, this.style(n, t, "p"));
      case "mo": return this.run(t, "p");
      case "mtext": case "ms": return this.run((n.textContent ?? "").replace(/\s+/g, " "), "p");
      case "mspace": {
        const w = parseFloat(n.getAttribute("width") ?? "0");
        // \quad and wider: em space; \; and \: : four-per-em; \, and the gap after \sin: six-per-em.
        if (w >= 0.9) return this.run("\u2003", "p");
        if (w >= 0.25) return this.run("\u2005", "p");
        if (w > 0) return this.run("\u2006", "p");
        return "";
      }
      case "mphantom": return `<m:phant><m:phantPr><m:show m:val="0"/></m:phantPr><m:e>${this.seq(k)}</m:e></m:phant>`;
      case "menclose": {
        const notation = (n.getAttribute("notation") ?? "box").split(/\s+/);
        const body = this.seq(k);
        if (notation.length === 1 && notation[0] === "top") return `<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>${body}</m:e></m:bar>`;
        if (notation.length === 1 && notation[0] === "bottom") return `<m:bar><m:barPr><m:pos m:val="bot"/></m:barPr><m:e>${body}</m:e></m:bar>`;
        const strikes = { updiagonalstrike: "strikeBLTR", downdiagonalstrike: "strikeTLBR", horizontalstrike: "strikeH", verticalstrike: "strikeV" } as Record<string, string>;
        const st = notation.filter((x) => strikes[x]).map((x) => `<m:${strikes[x]} m:val="1"/>`).join("");
        if (st && !notation.includes("box")) {
          return `<m:borderBox><m:borderBoxPr><m:hideTop m:val="1"/><m:hideBot m:val="1"/><m:hideLeft m:val="1"/><m:hideRight m:val="1"/>${st}</m:borderBoxPr><m:e>${body}</m:e></m:borderBox>`;
        }
        return `<m:borderBox>${st ? `<m:borderBoxPr>${st}</m:borderBoxPr>` : ""}<m:e>${body}</m:e></m:borderBox>`;
      }
      case "mfrac": {
        const lt = n.getAttribute("linethickness");
        const type = lt === "0" || lt === "0px" || lt === "0em" ? `<m:fPr><m:type m:val="noBar"/></m:fPr>` : "";
        return `<m:f>${type}<m:num>${this.conv(k[0])}</m:num><m:den>${this.conv(k[1])}</m:den></m:f>`;
      }
      case "msqrt": return `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${this.seq(k)}</m:e></m:rad>`;
      case "mroot": return `<m:rad><m:deg>${this.conv(k[1])}</m:deg><m:e>${this.conv(k[0])}</m:e></m:rad>`;
      case "msup": return `<m:sSup><m:e>${this.base(k[0])}</m:e><m:sup>${this.conv(k[1])}</m:sup></m:sSup>`;
      case "msub": {
        const base = unwrap(k[0]);
        if (base.localName === "mi" && LIM_FUNCS.has(text(base))) {
          return `<m:limLow><m:e>${this.conv(base)}</m:e><m:lim>${this.conv(k[1])}</m:lim></m:limLow>`;
        }
        return `<m:sSub><m:e>${this.base(k[0])}</m:e><m:sub>${this.conv(k[1])}</m:sub></m:sSub>`;
      }
      case "msubsup":
        return `<m:sSubSup><m:e>${this.base(k[0])}</m:e><m:sub>${this.conv(k[1])}</m:sub><m:sup>${this.conv(k[2])}</m:sup></m:sSubSup>`;
      case "mover": {
        const over = unwrap(k[1]);
        const ch = text(over);
        if (over.localName === "mo" && GROUP_CHARS.has(ch)) {
          return `<m:groupChr><m:groupChrPr><m:chr m:val="${ch}"/><m:pos m:val="top"/><m:vertJc m:val="bot"/></m:groupChrPr><m:e>${this.conv(k[0])}</m:e></m:groupChr>`;
        }
        if (over.localName === "mo" && OVER_BAR.has(ch) && over.getAttribute("stretchy") !== "false") {
          return `<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>${this.conv(k[0])}</m:e></m:bar>`;
        }
        if (over.localName === "mo" && ACCENTS[ch]) {
          return `<m:acc><m:accPr><m:chr m:val="${ACCENTS[ch]}"/></m:accPr><m:e>${this.conv(k[0])}</m:e></m:acc>`;
        }
        const base = unwrap(k[0]);
        if (base.localName === "mover" && GROUP_CHARS.has(text(unwrap(kids(base)[1])))) {
          // \overbrace{...}^{label}
          return `<m:limUpp><m:e>${this.conv(base)}</m:e><m:lim>${this.conv(k[1])}</m:lim></m:limUpp>`;
        }
        return `<m:limUpp><m:e>${this.conv(k[0])}</m:e><m:lim>${this.conv(k[1])}</m:lim></m:limUpp>`;
      }
      case "munder": {
        const under = unwrap(k[1]);
        const ch = text(under);
        if (under.localName === "mo" && GROUP_CHARS.has(ch)) {
          return `<m:groupChr><m:groupChrPr><m:chr m:val="${ch}"/><m:pos m:val="bot"/><m:vertJc m:val="top"/></m:groupChrPr><m:e>${this.conv(k[0])}</m:e></m:groupChr>`;
        }
        if (under.localName === "mo" && OVER_BAR.has(ch)) {
          return `<m:bar><m:barPr><m:pos m:val="bot"/></m:barPr><m:e>${this.conv(k[0])}</m:e></m:bar>`;
        }
        const base = unwrap(k[0]);
        if (base.localName === "mi" && LIM_FUNCS.has(text(base))) {
          return `<m:limLow><m:e>${this.conv(base)}</m:e><m:lim>${this.conv(k[1])}</m:lim></m:limLow>`;
        }
        return `<m:limLow><m:e>${this.conv(k[0])}</m:e><m:lim>${this.conv(k[1])}</m:lim></m:limLow>`;
      }
      case "munderover":
        return `<m:limUpp><m:e><m:limLow><m:e>${this.conv(k[0])}</m:e><m:lim>${this.conv(k[1])}</m:lim></m:limLow></m:e><m:lim>${this.conv(k[2])}</m:lim></m:limUpp>`;
      case "mmultiscripts": {
        // Only the common pre-script form: {}_{a}^{b}X
        const pre = k.findIndex((c) => c.localName === "mprescripts");
        if (pre > 0 && k.length >= pre + 3) {
          return `<m:sPre><m:sub>${this.conv(k[pre + 1])}</m:sub><m:sup>${this.conv(k[pre + 2])}</m:sup><m:e>${this.conv(k[0])}</m:e></m:sPre>`;
        }
        this.warnings.push({ element: "mmultiscripts", message: "only prescripts are supported" });
        return this.seq(k);
      }
      case "mtable": return this.table(n);
      case "merror":
        this.warnings.push({ element: "merror", message: t });
        return this.run(t, "p");
      default:
        this.warnings.push({ element: n.localName ?? "?", message: "unknown element, converted children only" });
        return this.seq(k);
    }
  }
}

export interface MathmlToOmmlResult {
  /** An <m:oMath> element (no namespace declaration). */
  omml: string;
  warnings: ConvertWarning[];
}

/** Convert a MathML <math> string to an OMML <m:oMath> string. */
export function mathmlToOmml(mathml: string): MathmlToOmmlResult {
  const errors: string[] = [];
  const doc = new DOMParser({ onError: (level, msg) => { if (level !== "warning") errors.push(msg); } })
    .parseFromString(mathml, "text/xml");
  if (errors.length) throw new Error(`Invalid MathML: ${errors[0]}`);
  const root = doc.documentElement as unknown as El;
  if (!root || root.localName !== "math" || (root.namespaceURI && root.namespaceURI !== MATH_NS)) {
    throw new Error("Expected a MathML <math> element");
  }
  const c = new Converter();
  return { omml: `<m:oMath>${c.conv(root)}</m:oMath>`, warnings: c.warnings };
}

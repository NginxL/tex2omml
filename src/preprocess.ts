/**
 * Rewrites a few `physics` and `siunitx` commands that Temml does not handle the way
 * those packages do, into plain LaTeX before parsing.
 */

/** Read a balanced {...} group starting at s[i] (after optional spaces). */
function group(s: string, i: number): { body: string; end: number } | null {
  let j = i;
  while (s[j] === " ") j++;
  if (s[j] !== "{") return null;
  let depth = 0;
  for (let k = j; k < s.length; k++) {
    if (s[k] === "\\") { k++; continue; }
    if (s[k] === "{") depth++;
    else if (s[k] === "}" && --depth === 0) return { body: s.slice(j + 1, k), end: k + 1 };
  }
  return null;
}

/** Read an optional [...] argument. */
function optional(s: string, i: number): { body: string; end: number } | null {
  if (s[i] !== "[") return null;
  const k = s.indexOf("]", i);
  return k < 0 ? null : { body: s.slice(i + 1, k), end: k + 1 };
}

/** Read text up to the bracket that closes `open` at s[i], allowing nesting. */
function delimited(s: string, i: number, open: string, close: string): { body: string; end: number } | null {
  let depth = 0;
  for (let k = i; k < s.length; k++) {
    if (s[k] === "\\" && s[k + 1] !== open && s[k + 1] !== close) { k++; continue; }
    if (s.startsWith(open, k) && open !== close) depth++;
    else if (s.startsWith(close, k)) {
      if (open === close && k === i) { depth++; continue; }
      if (--depth === 0) return { body: s.slice(i + open.length, k), end: k + close.length };
    }
  }
  return null;
}

/** 6.626e-34 -> 6.626\times 10^{-34} */
export function formatNumber(n: string): string {
  return n.trim().replace(/^([+-]?[0-9.]+)\s*[eE]\s*([+-]?[0-9]+)$/, (_m, a: string, b: string) => `${a}\\times 10^{${b.replace(/^\+/, "")}}`);
}

const isLetter = (c: string | undefined) => !!c && /[A-Za-z]/.test(c);

type Rule = (s: string, at: number) => { out: string; end: number } | null;

const D = "\\mathrm{d}";
const P = "\\partial";

function derivative(op: string): Rule {
  return (s, at) => {
    let i = at;
    if (s[i] === "*") i++;
    const order = optional(s, i);
    if (order) i = order.end;
    const a = group(s, i);
    if (!a) return null;
    const b = group(s, a.end);
    const n = order ? `^{${order.body}}` : "";
    if (!b) return { out: `\\frac{${op}${n}}{${op} ${a.body}${n}}`, end: a.end };
    const c = op === P && !order ? group(s, b.end) : null;
    if (c) return { out: `\\frac{${op}^{2} ${a.body}}{${op} ${b.body}\\,${op} ${c.body}}`, end: c.end };
    return { out: `\\frac{${op}${n} ${a.body}}{${op} ${b.body}${n}}`, end: b.end };
  };
}

const RULES: Record<string, Rule> = {
  dv: derivative(D),
  pdv: derivative(P),
  braket: (s, at) => {
    const a = group(s, at);
    if (!a) return null;
    const b = group(s, a.end);
    if (b) return { out: `\\left\\langle ${a.body}\\middle| ${b.body}\\right\\rangle`, end: b.end };
    if (a.body.includes("|")) return { out: `\\left\\langle ${a.body.replace(/\|/g, "\\middle|")}\\right\\rangle`, end: a.end };
    return { out: `\\left\\langle ${a.body}\\middle| ${a.body}\\right\\rangle`, end: a.end };
  },
  bra: (s, at) => {
    const a = group(s, at);
    if (!a) return null;
    const m = /^\s*\\ket/.exec(s.slice(a.end));
    const b = m ? group(s, a.end + m[0].length) : null;
    if (b) return { out: `\\left\\langle ${a.body}\\middle| ${b.body}\\right\\rangle`, end: b.end };
    return { out: `\\left\\langle ${a.body}\\right|`, end: a.end };
  },
  qty: (s, at) => {
    let i = at;
    while (s[i] === " ") i++;
    const pairs: [string, string, string, string][] = [["(", ")", "(", ")"], ["[", "]", "[", "]"], ["\\{", "\\}", "\\{", "\\}"], ["|", "|", "|", "|"]];
    for (const [o, c, lo, rc] of pairs) {
      if (s.startsWith(o, i)) {
        const d = delimited(s, i, o, c);
        if (d) return { out: `\\left${lo} ${d.body} \\right${rc}`, end: d.end };
      }
    }
    const a = group(s, i);
    if (!a) return null;
    const b = group(s, a.end);
    if (b) return { out: `${formatNumber(a.body)}\\,\\mathrm{${b.body}}`, end: b.end };
    return { out: `\\left\\{ ${a.body} \\right\\}`, end: a.end };
  },
  SI: (s, at) => {
    const a = group(s, at);
    const b = a && group(s, a.end);
    return a && b ? { out: `${formatNumber(a.body)}\\,\\mathrm{${b.body}}`, end: b.end } : null;
  },
  num: (s, at) => {
    const a = group(s, at);
    return a ? { out: formatNumber(a.body), end: a.end } : null;
  },
  div: (s, at) => {
    // physics: \div{\vb{E}} is the divergence; plain \div (a \div b) stays ÷.
    let i = at;
    while (s[i] === " ") i++;
    return s[i] === "{" ? { out: "\\nabla\\cdot ", end: at } : null;
  },
};

export function preprocess(tex: string): string {
  let out = "";
  let i = 0;
  // Several passes are not needed: rules emit plain LaTeX, and nested arguments are handled
  // by running preprocess on the result once more when anything changed.
  let changed = false;
  while (i < tex.length) {
    if (tex[i] === "\\") {
      let j = i + 1;
      while (isLetter(tex[j])) j++;
      const name = tex.slice(i + 1, j);
      const rule = RULES[name];
      if (rule) {
        const r = rule(tex, j);
        if (r) { out += r.out; i = r.end; changed = true; continue; }
      }
      out += tex.slice(i, Math.max(j, i + 2));
      i = Math.max(j, i + 2);
      continue;
    }
    out += tex[i++];
  }
  return changed ? preprocess(out) : out;
}

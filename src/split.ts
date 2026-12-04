export type MathSegment =
  | { type: "text"; value: string }
  | { type: "math"; value: string; display: boolean; raw: string };

/**
 * Split text into plain text and LaTeX math segments.
 * Recognises $$...$$, \[...\] (display) and $...$, \(...\) (inline).
 * Like Pandoc, an inline $ must not be followed by a space when opening, nor be
 * preceded by a space or followed by a digit when closing, so "$5 and $10" stays text.
 * \$ is a literal dollar sign.
 */
export function splitMath(input: string): MathSegment[] {
  const out: MathSegment[] = [];
  let buf = "";
  let i = 0;
  const pushText = () => {
    if (buf) out.push({ type: "text", value: buf });
    buf = "";
  };
  const tryClose = (open: string, close: string, display: boolean, check?: (body: string, end: number) => boolean) => {
    const start = i + open.length;
    let j = start;
    while (true) {
      const end = input.indexOf(close, j);
      if (end < 0) return false;
      if (input[end - 1] === "\\" && close === "$") { j = end + 1; continue; }
      const body = input.slice(start, end);
      if (!body.trim() || (check && !check(body, end))) {
        if (check) { j = end + 1; continue; }
        return false;
      }
      pushText();
      out.push({ type: "math", value: body.trim(), display, raw: input.slice(i, end + close.length) });
      i = end + close.length;
      return true;
    }
  };
  while (i < input.length) {
    const c = input[i];
    if (c === "\\" && input[i + 1] === "$") { buf += "$"; i += 2; continue; }
    if (input.startsWith("$$", i) && tryClose("$$", "$$", true)) continue;
    if (input.startsWith("\\[", i) && tryClose("\\[", "\\]", true)) continue;
    if (input.startsWith("\\(", i) && tryClose("\\(", "\\)", false)) continue;
    if (c === "$" && input[i + 1] !== "$" && input[i + 1] !== undefined && !/\s/.test(input[i + 1])) {
      const ok = tryClose("$", "$", false, (body, end) => !/\s$/.test(body) && !/[0-9]/.test(input[end + 1] ?? ""));
      if (ok) continue;
    }
    buf += c;
    i++;
  }
  pushText();
  return out;
}

export const hasMath = (s: string) => splitMath(s).some((x) => x.type === "math");

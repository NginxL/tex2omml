import { DOMParser } from "@xmldom/xmldom";

/** Throws if `fragment` (with m:, a:, a14:, w: prefixes) is not well-formed XML. */
export function assertWellFormed(fragment: string) {
  const errors: string[] = [];
  new DOMParser({ onError: (level, msg) => { if (level !== "warning") errors.push(msg); } }).parseFromString(
    `<x xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${fragment}</x>`,
    "text/xml",
  );
  if (errors.length) throw new Error(errors.join("; "));
}

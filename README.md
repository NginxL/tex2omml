# tex2omml

**LaTeX → native, editable equations in PowerPoint and Word.**

Write `$E = mc^2$` in a slide or a document, run `tex2omml`, and get real Office equations (OMML) that you can click and edit in PowerPoint and Word, not pictures.

![A PptxGenJS slide with raw LaTeX becomes a slide with native PowerPoint equations after running npx tex2omml](docs/demo.gif)

```bash
npx tex2omml lecture.pptx        # writes lecture.math.pptx
npx tex2omml notes.docx -o out.docx
```

## Why

Tools that generate Office files, including AI agents, usually build them with libraries such as [PptxGenJS](https://github.com/gitbrent/PptxGenJS) or [python-pptx](https://github.com/scanny/python-pptx). None of these can write equations, so math ends up as images or as raw `$...$` text. Pandoc can, but only when it builds the whole file from Markdown.

tex2omml fills that gap:

- **Works on any existing .pptx or .docx.** Make the file however you like, write LaTeX between `$...$` or `$$...$$`, then convert it. Layout, themes and other text stay as they were.
- **PowerPoint first.** Equations are wrapped the way PowerPoint expects (`a14:m`), and they take the size and colour of the text they replace.
- **Fallback for other apps.** LibreOffice and Google Slides do not show Office math in slides, so the original LaTeX text is kept as a fallback for them.
- **Physics-friendly.** Supports the `physics` package (`\dv`, `\pdv`, `\ket`, `\braket`, `\qty`, ...), a subset of `siunitx` (`\SI`, `\si`, `\num`, units and prefixes) and `mhchem` (`\ce`).
- **Pure JavaScript.** No Office, LaTeX or Pandoc install needed. Runs in Node and the browser.

## Use it with AI assistants (MCP)

tex2omml includes an [MCP](https://modelcontextprotocol.io) server, so Claude and other assistants can put native equations into the decks and documents they make.

Claude Code:

```bash
claude mcp add tex2omml -- npx -y tex2omml mcp
```

Claude Desktop, Cursor and other clients (`mcpServers` in the client's config file):

```json
{
  "mcpServers": {
    "tex2omml": { "command": "npx", "args": ["-y", "tex2omml", "mcp"] }
  }
}
```

| Tool | What it does |
| --- | --- |
| `convert_office_file` | Turn every `$...$` / `$$...$$` in a .pptx or .docx into native equations |
| `add_equation_to_slide` | Add a text box with one equation to a slide (position, size, font size, colour, alignment) |
| `inspect_pptx` | Slide size and each slide's shapes, positions and text, to find free space |
| `latex_to_omml` | One equation as OMML, or wrapped for a slide or a Word paragraph; also checks that LaTeX parses |

A typical session: the assistant builds a deck with python-pptx or PptxGenJS, writing math as `$...$`, then calls `convert_office_file`. Or it calls `inspect_pptx` and `add_equation_to_slide` to add equations to an existing deck.

tex2omml is listed in the [official MCP Registry](https://registry.modelcontextprotocol.io/v0.1/servers?search=io.github.mark-yuken/tex2omml) as `io.github.mark-yuken/tex2omml`, and on [Glama](https://glama.ai/mcp/servers/mark-yuken/tex2omml), where you can browse its tools and quality score and try it in the [MCP Inspector](https://glama.ai/mcp/inspector) before installing.

[![tex2omml MCP server](https://glama.ai/mcp/servers/mark-yuken/tex2omml/badges/score.svg)](https://glama.ai/mcp/servers/mark-yuken/tex2omml)

## Install

```bash
npm install tex2omml
```

## Use it from code

```ts
import { readFileSync, writeFileSync } from "node:fs";
import { convertPptx, latexToOmml, toPptxMath } from "tex2omml";

// 1. Convert every $...$ and $$...$$ in an existing deck.
const { data, report } = await convertPptx(readFileSync("deck.pptx"));
writeFileSync("deck.math.pptx", data);
console.log(`${report.converted} equations, ${report.failed.length} failed`);

// 2. Or get the OMML for one equation and place it yourself.
const omml = latexToOmml(String.raw`i\hbar \pdv{t}\Psi = \hat{H}\Psi`);
const forSlide = toPptxMath(omml, { fontSize: 28, display: true }); // an <a14:m> element
```

With PptxGenJS, write the LaTeX as text and convert the output:

```ts
import PptxGenJS from "pptxgenjs";
import { convertPptx } from "tex2omml";

const pptx = new PptxGenJS();
pptx.addSlide().addText("$$\\oint \\mathbf{E}\\cdot d\\mathbf{l} = -\\frac{d\\Phi_B}{dt}$$", { x: 1, y: 1, w: 8, h: 1.5, fontSize: 32 });
const { data } = await convertPptx(await pptx.write({ outputType: "uint8array" }));
```

Python users (python-pptx, python-docx) can save the file and run the CLI on it.

## Delimiters

| Write | Becomes |
| --- | --- |
| `$...$`, `\(...\)` | inline equation |
| `$$...$$`, `\[...\]` alone in a paragraph | display equation, centred |
| `\$` | a literal dollar sign |

Like Pandoc, `$5 and $10` is left alone: an opening `$` must not be followed by a space, and a closing `$` must not be followed by a digit.

## API

| Function | What it does |
| --- | --- |
| `convertPptx(bytes, opts?)` | Replace LaTeX in a .pptx; returns `{ data, report }` |
| `convertDocx(bytes, opts?)` | Same for .docx |
| `convertOfficeFile(bytes, opts?)` | Detects the type |
| `latexToOmml(tex, opts?)` | LaTeX to an `<m:oMath>` string |
| `convertLatex(tex, opts?)` | Same, plus the MathML and warnings |
| `toPptxMath(omml, opts?)` / `toDocxMath(omml, opts?)` | Wrap OMML for a slide or a Word paragraph |
| `mathmlToOmml(mathml)` | MathML to OMML |
| `splitMath(text)` | Split text into text and math segments |
| `insertEquation(bytes, { slide, latex, x?, y?, width?, height?, align? })` | Add an equation text box to a slide |
| `inspectPptx(bytes)` | Slide size, and shapes with positions and text |

Options: `fontSize` (points), `color` (`"RRGGBB"`), `fallback` (default `true`), `macros` (e.g. `{ "\\R": "\\mathbb{R}" }`), `displayMode`.

## How it works

LaTeX is parsed by [Temml](https://temml.org) into MathML, then tex2omml maps the MathML tree to OMML (fractions, scripts, n-ary operators with their bodies, delimiters, accents, matrices, equation arrays, ...). A small pre-processor rewrites `physics` and `siunitx` commands that Temml handles differently from those packages.

Every equation in [corpus/](corpus/) (164 so far, from mechanics to general relativity) is converted in the tests, and [COVERAGE.md](COVERAGE.md) reports the result. `npm run gallery` builds [examples/physics-gallery.pptx](examples/physics-gallery.pptx) for checking by eye in PowerPoint.

## Known limitations

- `align` rows are shown as an equation array, but PowerPoint centres them instead of lining up the `&` points.
- `\tag{1}` is shown as text after the equation, not as Office equation numbering.
- `\cancel` shows no strike line in PowerPoint.
- When a paragraph contains math, its text runs are merged and take the formatting of the run where the math starts.
- Only `\newcommand`-style macros passed through `macros` are supported, not `\def` in the text.

Found an equation that converts badly? Please [open an issue](https://github.com/mark-yuken/tex2omml/issues) with the LaTeX. Each one becomes a test in the corpus.

## Roadmap

- Python package
- OMML → LaTeX

## Contributing

Contributions are welcome, and most are small: report an equation that converts badly, add equations from your field to the corpus, or pick a [good first issue](https://github.com/mark-yuken/tex2omml/labels/good%20first%20issue). See [CONTRIBUTING.md](CONTRIBUTING.md).

## Development

```bash
npm install
npm test           # unit tests and the corpus
npm run coverage   # writes COVERAGE.md
npm run gallery    # writes examples/physics-gallery.pptx
npm run build
```

## License

MIT

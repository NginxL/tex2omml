# Contributing to tex2omml

Thanks for helping! Most contributions are small, and you don't need to know OMML to make one.

## Easy ways to help

- **Report an equation that converts badly.** Open a [bad equation issue](https://github.com/mark-yuken/tex2omml/issues/new?template=bad-equation.yml) with the LaTeX and, if you can, a screenshot from PowerPoint or Word. Each report becomes a test.
- **Add equations from your field.** The corpus in [`corpus/`](corpus/) is tested on every commit. Add a file such as `corpus/chemistry.tex` (one equation per line, `% == Section` starts a section) and run `npm test`. Equations that fail are useful too: mark them in the PR and we'll fix them.
- **Pick a [good first issue](https://github.com/mark-yuken/tex2omml/labels/good%20first%20issue).** Comment on it so others know you're working on it.

## Set up

Node 20 or newer.

```bash
git clone https://github.com/mark-yuken/tex2omml
cd tex2omml
npm install
npm test
```

| Command | What it does |
| --- | --- |
| `npm test` | Unit tests, the MCP server tests and every corpus equation |
| `npm run coverage` | Rewrites `COVERAGE.md` |
| `npm run gallery` | Writes `examples/physics-gallery.pptx` to check equations by eye |
| `npm run build` | Compiles to `dist/` |
| `npx tsx src/cli.ts --latex "\frac{a}{b}"` | Prints the OMML for one equation |

## Where things are

| File | Role |
| --- | --- |
| `src/preprocess.ts` | Rewrites `physics` and `siunitx` commands before parsing |
| `src/latex.ts` | LaTeX to MathML with [Temml](https://temml.org) |
| `src/mathml.ts` | MathML to OMML, the core mapping |
| `src/office.ts` | Finds `$...$` in .pptx/.docx and swaps in equations |
| `src/insert.ts` | Adds an equation text box to a slide; reads slide layout |
| `src/split.ts` | Splits text into text and math segments |
| `src/mcp.ts` | The MCP server |
| `src/cli.ts` | The command line |

To see what Temml makes of an equation, use [temml.org](https://temml.org) and inspect the MathML. The OMML reference is [ECMA-376 Part 1, §22.1](https://ecma-international.org/publications-and-standards/standards/ecma-376/).

## Checking in Office

Unit tests check that the XML is valid, but only PowerPoint and Word show whether an equation looks right. If you change `mathml.ts` or `office.ts`, open the output in PowerPoint or Word if you have it, and say in the PR what you checked. If you don't have Office, say so; a maintainer will check.

LibreOffice and Google Slides don't render equations in slides, so they can't be used to check .pptx output.

## Pull requests

- One change per PR, with a test. For a conversion fix, add the equation to the corpus or to `tests/convert.test.ts`.
- `npm test` and `npm run build` must pass. CI runs them on Node 20, 22 and 24.
- Run `npm run coverage` if the corpus changed, and commit `COVERAGE.md`.

By contributing you agree that your work is released under the [MIT License](LICENSE).

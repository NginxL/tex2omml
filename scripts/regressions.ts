// Builds examples/regressions.pptx: equations that once rendered wrong in PowerPoint.
// Open it in PowerPoint after changing the converter and check each one by eye.
import { writeFileSync } from "node:fs";
import PptxGenJS from "pptxgenjs";
import { convertPptx } from "../src/index.js";

const eqs = [
  String.raw`\Lambda^\mu{}_\nu = \begin{pmatrix} \gamma & -\gamma\beta \\ -\gamma\beta & \gamma \end{pmatrix}`,
  String.raw`\lim_{N\to\infty}\left(1 + \frac{x}{N}\right)^N = e^x`,
  String.raw`F = -k_B T \ln Z, \quad n_1 \sin\theta_1, \quad \frac{F_0}{m}\cos\omega t`,
  String.raw`\dv[2]{f}{x} + \pdv{f}{x}{y} + \pdv[2]{u}{x}`,
  String.raw`\bra{\phi}\ket{\psi} = \braket{\phi}{\psi}`,
  String.raw`\qty(\frac{a}{b}) \quad \div{\mathbf{E}} \quad a \div b`,
  String.raw`\overline{z} = x - iy, \quad \cancel{x}`,
  String.raw`c = \SI{2.998e8}{m/s}, \quad h = \SI{6.626e-34}{\joule\second}`,
  String.raw`\ce{2H2 + O2 -> 2H2O}`,
  String.raw`{}^{14}_{6}\mathrm{C} \to {}^{14}_{7}\mathrm{N} + e^- + \bar{\nu}_e`,
  String.raw`\begin{align} \nabla\cdot\mathbf{E} &= \rho/\varepsilon_0 \\ \nabla\times\mathbf{B} - \partial_t \mathbf{E} &= \mu_0\mathbf{J} \end{align}`,
  String.raw`\sum_{n=1}^{\infty}\frac{1}{n^2} = \frac{\pi^2}{6}`,
];

const pptx = new PptxGenJS();
pptx.layout = "LAYOUT_16x9";
for (let i = 0; i < eqs.length; i += 3) {
  const s = pptx.addSlide();
  eqs.slice(i, i + 3).forEach((e, j) =>
    s.addText(`$$${e}$$`, { x: 0.3, y: 0.4 + j * 1.7, w: 9.4, h: 1.4, fontSize: 24, align: "center" }));
}
const raw = (await pptx.write({ outputType: "uint8array" })) as Uint8Array;
const { data, report } = await convertPptx(raw);
writeFileSync(new URL("../examples/regressions.pptx", import.meta.url), data);
console.log(`regressions: ${report.converted} converted, ${report.failed.length} failed`);
for (const f of report.failed) console.log("  FAILED", f.latex, f.error);

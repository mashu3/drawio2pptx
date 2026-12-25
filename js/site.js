/** Puts the files of the live demo into dist/site: the page, the converter and the samples it shows. */
import { cpSync, mkdirSync, readFileSync, rmSync } from "node:fs";

const ROOT = new URL("../", import.meta.url);
const SITE = new URL("dist/site/", import.meta.url);

rmSync(SITE, { recursive: true, force: true });
mkdirSync(new URL("sample/", SITE), { recursive: true });
cpSync(new URL("docs/index.html", ROOT), new URL("index.html", SITE));
cpSync(new URL("dist/drawio2pptx.min.js", import.meta.url), new URL("drawio2pptx.min.js", SITE));

const page = readFileSync(new URL("docs/index.html", ROOT), "utf8");
for (const [, name] of page.matchAll(/\{ id: '(\w+)'/g)) {
  for (const type of ["drawio", "drawio.svg", "pptx"]) {
    cpSync(new URL(`sample/${name}.${type}`, ROOT), new URL(`sample/${name}.${type}`, SITE));
  }
}

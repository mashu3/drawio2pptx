/** Tests of the whole conversion, from the content of a draw.io file to a .pptx file. */
import assert from "node:assert/strict";
import { after, before, test } from "node:test";
import { inflateRawSync } from "node:zlib";
import { openPage, readText } from "./browser.js";

let page;
let close;
before(async () => ({ page, close } = await openPage()));
after(() => close());

/** Convert a file. Returns the files in the .pptx file by their path, and the warnings. */
async function convert(source, options = {}) {
  const [base64, warnings] = await page.evaluate(async ([content, more]) => {
    const { pptx, warnings } = await drawio2pptx.convert(content, { ...options, ...more });
    return [btoa(Array.from(new Uint8Array(await pptx.arrayBuffer()), (byte) => String.fromCharCode(byte)).join("")), warnings];
  }, [source, options]);
  return { files: readZip(Buffer.from(base64, "base64")), warnings };
}

function readZip(data) {
  const files = new Map();
  let position = data.readUInt32LE(data.length - 6);
  for (let count = data.readUInt16LE(data.length - 12); count > 0; count--) {
    const [size, nameLength, start] = [data.readUInt32LE(position + 20), data.readUInt16LE(position + 28), data.readUInt32LE(position + 42)];
    const name = data.toString("utf8", position + 46, position + 46 + nameLength);
    const content = start + 30 + nameLength;
    files.set(name, inflateRawSync(data.subarray(content, content + size)));
    position += 46 + nameLength;
  }
  return files;
}

const diagram = (cells, name = "Page") =>
  `<diagram name="${name}"><mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>${cells}</root></mxGraphModel></diagram>`;
const box = (value, style = "", attributes = "") =>
  `<mxCell id="a" value="${value}" style="${style}" vertex="1" parent="1" ${attributes}><mxGeometry x="10" y="10" width="100" height="50" as="geometry"/></mxCell>`;
const file = (...diagrams) => `<mxfile>${diagrams.join("")}</mxfile>`;

const SVG = "data:image/svg+xml,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHdpZHRoPSI0MCIgaGVpZ2h0PSIyMCI+PHJlY3Qgd2lkdGg9IjQwIiBoZWlnaHQ9IjIwIiBmaWxsPSJyZWQiLz48L3N2Zz4=";

test("every relation leads to a file, and every file is valid XML", async () => {
  const { files } = await convert(await readText("sample/sample.drawio"));
  const second = await convert(file(diagram(box("x", `shape=image;image=${SVG}`)), diagram(box("y"))));
  for (const parts of [files, second.files]) {
    assert.equal([...parts.keys()][0], "[Content_Types].xml");
    for (const [path, content] of parts) {
      if (!/\.(xml|rels)$/.test(path)) continue;
      const targets = await page.evaluate((text) => {
        const xml = new DOMParser().parseFromString(text, "text/xml");
        if (xml.getElementsByTagName("parsererror").length) return null;
        return Array.from(xml.getElementsByTagName("Relationship"))
          .filter((item) => item.getAttribute("TargetMode") !== "External").map((item) => item.getAttribute("Target"));
      }, content.toString());
      assert.notEqual(targets, null, path);
      const folder = path.replace(/_rels\/[^/]*$/, "");
      for (const target of targets) {
        const name = new URL(target, `file:///${folder}`).pathname.slice(1);
        assert.ok(parts.has(name), `${path}: ${name}`);
      }
    }
  }
  assert.ok(second.files.has("ppt/slides/slide2.xml"));
});

test("SVG images are drawn as PNG", async () => {
  const { files, warnings } = await convert(file(diagram(box("", `shape=image;image=${SVG}`))));
  assert.deepEqual(warnings, []);
  const png = files.get("ppt/media/image1.png");
  const color = await page.evaluate(async (base64) => {
    const image = new Image();
    image.src = `data:image/png;base64,${base64}`;
    await image.decode();
    const context = Object.assign(document.createElement("canvas"), { width: image.width, height: image.height }).getContext("2d");
    context.drawImage(image, 0, 0);
    return [image.width, image.height, ...context.getImageData(image.width / 2, image.height / 2, 1, 1).data];
  }, png.toString("base64"));
  assert.deepEqual(color, [200, 100, 255, 0, 0, 255]);
});

test("fonts can be replaced", async () => {
  const { files } = await convert(file(diagram(box("x"))), { fontReplacements: { Helvetica: "Arial" } });
  assert.match(files.get("ppt/slides/slide1.xml").toString(), /<a:latin typeface="Arial"\/>/);
});

test("control characters and markup in labels are kept as text", async () => {
  const { files } = await convert(file(diagram(box("&lt;b&gt; &amp;amp; \u{1f600}", "", ""))));
  assert.match(files.get("ppt/slides/slide1.xml").toString(), /<a:t>.*\u{1f600}<\/a:t>/u);
});

test("the source can be a string, a Blob or an ArrayBuffer in any encoding", async () => {
  const texts = await page.evaluate(async (content) => {
    const utf16 = new Uint8Array(new Uint16Array(Array.from(`\ufeff${content}`, (char) => char.charCodeAt(0))).buffer);
    const latin = Uint8Array.from(`<?xml version="1.0" encoding="ISO-8859-1"?>${content}`, (char) => char.charCodeAt(0));
    const results = [];
    for (const source of [content, new Blob([content]), new TextEncoder().encode(content).buffer, utf16.buffer, latin.buffer]) {
      const { pptx } = await drawio2pptx.convert(source, options);
      results.push(pptx.size);
    }
    return results;
  }, file(diagram(box("é"))));
  assert.equal(new Set(texts).size, 1);
});

test("files without a diagram are refused", async () => {
  const errors = await page.evaluate(async (sources) => {
    const names = [];
    for (const source of sources) names.push(await drawio2pptx.convert(source, options).then(() => null, (error) => error.name));
    return names;
  }, ["<mxfile/>", "no XML"]);
  assert.deepEqual(errors, ["NoDiagramError", "Error"]);
});

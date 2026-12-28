/** Tests of the whole conversion, from the content of a draw.io file to a .pptx file. */
import assert from "node:assert/strict";
import { after, before, test } from "node:test";
import { deflateRawSync, deflateSync, inflateRawSync } from "node:zlib";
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
const WEBP = "data:image/webp,UklGRkoAAABXRUJQVlA4ID4AAAAwAwCdASoeABQAPm00lkekIyIhKAgAgA2JZQDMSoAAQFBQAP7vKUf43m81"
  + "s4//7B3/6Dv/0Hf7Jtvb2AAAAA==";
const AVIF = "data:image/avif,AAAAIGZ0eXBhdmlmAAAAAGF2aWZtaWYxbWlhZk1BMUIAAADrbWV0YQAAAAAAAAAhaGRscgAAAAAAAAAAcGlj"
  + "dAAAAAAAAAAAAAAAAAAAAAAOcGl0bQAAAAAAAQAAAB5pbG9jAAAAAEQAAAEAAQAAAAEAAAETAAAAHgAAAChpaW5mAAAAAAABAAAA"
  + "GmluZmUCAAAAAAEAAGF2MDFDb2xvcgAAAABqaXBycAAAAEtpcGNvAAAAFGlzcGUAAAAAAAAAHgAAABQAAAAQcGl4aQAAAAADCAgI"
  + "AAAADGF2MUOBAAwAAAAAE2NvbHJuY2x4AAEADQAGgAAAABdpcG1hAAAAAAAAAAEAAQQBAoMEAAAAJm1kYXQSAAoGGBE7NgQgMhIU"
  + "AAMMMMQAAS2SMsIb4JDjQ6w=";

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

/** The size of an image and the color in its middle. */
function look(png) {
  return page.evaluate(async (base64) => {
    const image = new Image();
    image.src = `data:image/png;base64,${base64}`;
    await image.decode();
    const context = Object.assign(document.createElement("canvas"), { width: image.width, height: image.height }).getContext("2d");
    context.drawImage(image, 0, 0);
    return [image.width, image.height, ...context.getImageData(image.width / 2, image.height / 2, 1, 1).data];
  }, png.toString("base64"));
}

test("SVG images are drawn as PNG", async () => {
  const { files, warnings } = await convert(file(diagram(box("", `shape=image;image=${SVG}`))));
  assert.deepEqual(warnings, []);
  assert.deepEqual(await look(files.get("ppt/media/image1.png")), [200, 100, 255, 0, 0, 255]);
});

test("WebP and AVIF images become PNG", async () => {
  for (const source of [WEBP, AVIF]) {
    const { files, warnings } = await convert(file(diagram(box("", `shape=image;image=${source}`))));
    assert.deepEqual(warnings, []);
    const [width, height, red, green, blue, alpha] = await look(files.get("ppt/media/image1.png"));
    assert.deepEqual([width, height, alpha], [30, 20, 255]);
    assert.ok(Math.abs(red - 200) < 5 && Math.abs(green - 40) < 5 && Math.abs(blue - 40) < 5);
  }
});

test("photos are upright", async () => {
  const { files, warnings } = await convert(await readText("spec/cases/images-photos/input.drawio"));
  assert.deepEqual(warnings, []);
  const photos = [...files].filter(([path]) => path.startsWith("ppt/media/")).map(([, content]) => content);
  const sizes = await Promise.all(photos.map(async (photo) => (await look(photo)).slice(0, 2).join("x")));
  assert.deepEqual(new Set(sizes), new Set(["48x32", "32x48"]));
});

test("images in all formats and encodings can be read", async () => {
  for (const name of ["images", "images-svg-encodings"]) {
    const { warnings } = await convert(await readText(`spec/cases/${name}/input.drawio`));
    assert.deepEqual(warnings.filter((warning) => /could not be loaded/.test(JSON.stringify(warning))), [], name);
  }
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

test("diagrams are found inside of images, pages and documents", async () => {
  const source = file(diagram(box("Größe + 1%")));
  const encoded = encodeURIComponent(source);
  const chunk = (kind, content) => {
    const size = Buffer.alloc(4);
    size.writeUInt32BE(content.length);
    return Buffer.concat([size, Buffer.from(kind), content, Buffer.alloc(4)]); // without a checksum
  };
  const png = (kind, ...content) => Buffer.concat([
    Buffer.from("\x89PNG\r\n\x1a\n", "latin1"), chunk("IHDR", Buffer.alloc(13)),
    chunk(kind, Buffer.concat(content.map((part) => Buffer.from(part)))), chunk("IEND", Buffer.alloc(0)),
  ]);
  const pdf = (content) => Buffer.concat([
    Buffer.from("%PDF-1.7\nstream\nnot zlib\nendstream\nstream\r\n"), deflateSync(content), Buffer.from("\r\nendstream"),
  ]);
  const escape = (text) => text.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll('"', "&quot;");
  const svg = (content) => Buffer.from(`<svg xmlns="http://www.w3.org/2000/svg" content="${content}"/>`);
  const digits = Buffer.from(encoded, "utf16le").swap16().toString("hex");
  const files = {
    "png-text": png("tEXt", "mxfile\0", encoded),
    "png-compressed": png("zTXt", "mxfile\0\0", deflateSync(encoded.replaceAll("%20", "+"))),
    "png-raw-deflate": png("zTXt", "mxGraphModel\0\0", deflateRawSync(encoded)),
    svg: svg(escape(source)),
    "svg-encoded": svg(encoded),
    "svg-base64": svg(Buffer.from(encoded).toString("base64")),
    html: Buffer.from(`<!DOCTYPE html><br><div class="mxgraph" data-mxgraph="${escape(JSON.stringify({ xml: source }))}"></div>`),
    "pdf-attachment": pdf(source),
    "pdf-subject": pdf(`<</Subject <FEFF${digits}>>>`),
    "pdf-plain-subject": Buffer.from(`%PDF-1.4\n<</Subject (${encoded.replace("Gr", "\\\nGr")})>>`),
  };
  for (const [name, data] of Object.entries(files)) {
    const text = await page.evaluate(async (content) => {
      const { pptx } = await drawio2pptx.convert(Uint8Array.from(content).buffer);
      return Array.from(new Uint8Array(await pptx.arrayBuffer()), (byte) => String.fromCharCode(byte)).join("");
    }, [...data]);
    assert.match(readZip(Buffer.from(text, "latin1")).get("ppt/slides/slide1.xml").toString(), /Größe \+ 1%/, name);
  }
  const error = await page.evaluate(
    (content) => drawio2pptx.convert(Uint8Array.from(content).buffer).catch(({ name }) => name), [...png("tEXt", "Comment\0a")],
  );
  assert.equal(error, "NoDiagramError");
});

test("images from the web can be left out", async () => {
  const source = file(diagram(box("", "shape=image;image=https://example.com/a.png;")));
  const warnings = await page.evaluate(async (content) => {
    const download = async () => { throw new Error("It was loaded"); };
    const asked = [];
    for (const webImages of [true, false]) {
      await drawio2pptx.convert(content, { webImages, download: (url) => { asked.push(webImages); return download(url); } });
    }
    return asked;
  }, source);
  assert.deepEqual(warnings, [true]);
});

test("compressed data has a limit", async () => {
  const large = Buffer.alloc(101 * 2 ** 20, " ");
  const { warnings } = await convert(file(`<diagram>${deflateRawSync(large).toString("base64")}</diagram>`));
  assert.match(warnings.join(), /could not be read/);
});

test("scripts of shapes cannot run forever or reach the page", async () => {
  const bodies = {
    "while (true) {}": "too many steps",
    "var s = 'aaaaaaaaaa'; while (true) s += s;": "text too long",
    "var a = [1]; while (true) a = a.concat(a);": "array too long",
    "var a = ['']; for (var i = 0; i < 60; i++) a = [a, a]; a.join('');": "text too long",
    "var f = function() { f(); }; f();": "",
    "document.title = 'changed';": "unknown name 'document'",
    "globalThis.x = 1;": "unknown name 'globalThis'",
    "c.moveTo.constructor('return 1')();": "",
    "[].constructor.constructor('return 1')();": "",
    "eval('1');": "unknown name 'eval'",
  };
  for (const [body, message] of Object.entries(bodies)) {
    const warnings = await page.evaluate(async ([content, script]) => {
      const download = async () => new TextEncoder().encode(script);
      return (await drawio2pptx.convert(content, { download })).warnings.map((warning) => warning.message ?? warning);
    }, [file(diagram(box("", "shape=mxgraph.floorplan.test"))), `
      function Test() {}
      mxUtils.extend(Test, mxShape);
      Test.prototype.paintVertexShape = function(c, x, y, w, h) { ${body} };
      mxCellRenderer.registerShape('mxgraph.floorplan.test', Test);`]);
    const start = `The shape 'mxgraph.floorplan.test' could not be drawn: ${message}`;
    assert.ok(warnings.some((warning) => warning.startsWith(start)), `${body}: ${warnings}`);
  }
});

test("long texts that nobody writes do not take forever", { timeout: 30000 }, async () => {
  const digits = `${"1".repeat(200000)}x`;
  const label = `&lt;p style=&quot;font-size:${digits};margin:${digits};line-height:${digits}&quot;&gt;x&lt;/p&gt;`;
  const style = `html=1;strokeWidth=${digits};rotation=${digits};fillColor=rgb(1${" ".repeat(100000)}x;`;
  assert.deepEqual((await convert(file(diagram(box(label, style))))).warnings, []);
});

test("PDF files with very many marks of streams do not take forever", { timeout: 30000 }, async () => {
  const message = await page.evaluate(async (count) => {
    try {
      await drawio2pptx.convert(new TextEncoder().encode(`%PDF-1.4\n${"stream\n".repeat(count)}endstream`));
    } catch (error) {
      return error.message;
    }
  }, 200000);
  assert.match(message, /No diagrams/);
});

test("formulas that nobody writes stay text", { timeout: 30000 }, async () => {
  for (const label of ["\\(".repeat(20000), `$$${"x^{".repeat(900)}${"}".repeat(900)}$$`, `$$${"x".repeat(20000)}$$`]) {
    const source = file(diagram(box(label)).replace("<mxGraphModel>", '<mxGraphModel math="1">'));
    const { files } = await convert(source);
    assert.ok(files.get("ppt/slides/slide1.xml").toString().includes(label.slice(0, 1000)));
  }
});

test("warnings have no control characters", async () => {
  const { warnings } = await convert(file(diagram(box("&lt;img src=&quot;&amp;#27;[31mred&quot;&gt;", "html=1;"))));
  assert.deepEqual(warnings, ["Image could not be loaded and was left out:  [31mred"]);
});

test("layers in each other do not take forever", { timeout: 30000 }, async () => {
  const { files } = await convert(file(diagram(box("a"))).replace('<mxCell id="0"/>', '<mxCell id="0" parent="1"/>'));
  assert.ok(files.get("ppt/slides/slide1.xml").toString().includes("<a:t>a</a:t>"));
});

test("small pages get the smallest slide", async () => {
  const small = file(diagram(box(""))).replace("<mxGraphModel>", '<mxGraphModel pageWidth="50" pageHeight="200">');
  const { files } = await convert(small.replace('width="100"', 'width="20"'));
  assert.match(files.get("ppt/presentation.xml").toString(), /<p:sldSz cx="914400" cy="1905000"/);
});

test("numbers stay in the ranges of PowerPoint", async () => {
  const nines = "9".repeat(5000);
  for (const label of [
    `<ol start="${nines}"><li>a</li></ol>`, '<ol start="99999999"><li>a</li></ol>',
    `<p style="margin:${nines}px;line-height:${nines}">a</p>`,
    `<table border="${nines}" cellpadding="${nines}"><tr><td>a</td></tr></table>`,
  ]) {
    const { files } = await convert(file(diagram(box(label.replaceAll("<", "&lt;").replaceAll('"', "&quot;"), "html=1;"))));
    const slide = files.get("ppt/slides/slide1.xml").toString();
    assert.match(slide, /<a:t>a<\/a:t>/);
    assert.doesNotMatch(slide, /NaN|Infinity|startAt="\d{6,}"/);
    assert.ok([...slide.matchAll(/ c[xy]="(\d+)"/g)].every(([, size]) => Number(size) < 2 ** 31));
  }
});

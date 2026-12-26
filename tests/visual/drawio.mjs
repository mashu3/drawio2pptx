// Draws diagrams with draw.io itself, in Chrome: node drawio.mjs <version of draw.io> <list.json>
// The list has "diagrams" with {source, target}, "stencils" with their XML by path, and "scripts" with code that draws
// shapes. The results are <target>-<page>.png in twice the size, and
// <target>.json with the place of each page and its cells in the coordinates of the diagram.
import { readFileSync, writeFileSync } from "node:fs";
import { createRequire } from "node:module";

const { chromium } = createRequire(new URL("../../js/package.json", import.meta.url))("playwright-core");
const MARGIN = 40;
const [version, list] = process.argv.slice(2);
const { diagrams: queue, stencils, scripts } = JSON.parse(readFileSync(list, "utf8"));
const program = `https://raw.githubusercontent.com/jgraph/drawio/${version}/src/main/webapp/js/viewer-static.min.js`;
const response = await fetch(program);
if (!response.ok) throw new Error(`draw.io ${version}: ${response.status}`);
const viewer = await response.text();
const browser = await chromium.launch({ channel: "chrome" });

/** Runs in the browser. */
async function draw({ xml, page, margin }) {
  document.body.innerHTML = "";
  const container = document.createElement("div");
  document.body.append(container);
  const settings = { xml, page, nav: false, resize: false, toolbar: null, border: 0, "auto-fit": false };
  container.className = "mxgraph";
  container.setAttribute("data-mxgraph", JSON.stringify(settings));
  const result = await new Promise((resolve) => GraphViewer.createViewerForElement(container, resolve));
  await new Promise((resolve) => setTimeout(resolve, 700)); // stencils and images
  const { graph } = result;
  const { view, model } = graph;
  view.scaleAndTranslate(1, 0, 0);
  const bounds = graph.getGraphBounds();
  const x = Math.floor(bounds.x) - margin;
  const y = Math.floor(bounds.y) - margin;
  const width = Math.ceil(bounds.width) + 2 * margin;
  const height = Math.ceil(bounds.height) + 2 * margin;
  view.scaleAndTranslate(1, -x, -y);
  container.style.cssText = `position:absolute; left:0; top:0; width:${width}px; height:${height}px; overflow:hidden`;
  document.body.style.background = graph.background && graph.background !== "none" ? graph.background : "#ffffff";
  await Promise.all([...document.images].map((image) => image.decode().catch(() => {})));
  await new Promise((resolve) => setTimeout(resolve, 300));
  const cells = [];
  for (const id in model.cells) {
    const state = view.getState(model.cells[id]);
    for (const [kind, shape] of [["shape", state?.shape], ["text", state?.text]]) {
      const box = shape?.boundingBox;
      if (box) cells.push({ id, kind, box: [box.x + x, box.y + y, box.width, box.height].map(Math.round) });
    }
  }
  return { x, y, width, height, cells };
}

async function openTab() {
  const tab = await browser.newPage({ deviceScaleFactor: 2 });
  await tab.route("https://viewer.diagrams.net/stencils/**", (route) => {
    const body = stencils[new URL(route.request().url()).pathname.replace("/stencils/", "")];
    return body ? route.fulfill({ body, contentType: "text/xml" }) : route.continue();
  });
  await tab.setContent('<!DOCTYPE html><body style="margin:0"></body>');
  for (const content of [viewer, ...scripts]) await tab.addScriptTag({ content });
  return tab;
}

async function work() {
  let tab = await openTab();
  while (queue.length) {
    const { source, target } = queue.shift();
    const xml = readFileSync(source, "utf8");
    const pages = [];
    for (let page = 0; page < Math.max(xml.split("<diagram").length - 1, 1); page += 1) {
      const slow = new Promise((resolve) => setTimeout(resolve, 20000, null));
      const result = await Promise.race([tab.evaluate(draw, { xml, page, margin: MARGIN }).catch(() => null), slow]);
      if (result) {
        await tab.setViewportSize({ width: result.width, height: result.height });
        await tab.waitForTimeout(300); // Chrome repeats parts of large pictures without this
        await tab.screenshot({ path: `${target}-${page + 1}.png` });
      } else {
        tab = await openTab(); // The old one may still be busy
      }
      pages.push(result); // null if draw.io cannot draw it
    }
    writeFileSync(`${target}.json`, JSON.stringify(pages));
  }
}

try {
  await Promise.all([work(), work(), work(), work()]);
} finally {
  await Promise.race([browser.close(), new Promise((resolve) => setTimeout(resolve, 5000))]);
}
process.exit(); // even if a download goes on

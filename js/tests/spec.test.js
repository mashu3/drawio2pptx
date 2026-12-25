/** The test cases in spec/, which both versions of the converter have to pass. */
import assert from "node:assert/strict";
import { existsSync, readdirSync } from "node:fs";
import { after, before, test } from "node:test";
import { openPage, readText } from "./browser.js";
import { findDifferences, xmlToData } from "./compare.js";

const CASES = new URL("../../spec/cases/", import.meta.url);

let page;
let close;
before(async () => {
  ({ page, close } = await openPage());
  await page.addScriptTag({ content: `${xmlToData}\n${slidesToXml}` });
});
after(() => close());

/** Return the shapes of all slides in the form of slides.xml. Runs in the browser. */
function slidesToXml(presentation) {
  const result = new DOMParser().parseFromString("<slides/>", "text/xml");
  result.documentElement.setAttribute("width", presentation.width);
  result.documentElement.setAttribute("height", presentation.height);
  for (const slide of presentation.slides) {
    const xml = new DOMParser().parseFromString(drawio2pptx.slideXml(slide), "text/xml");
    const parent = result.documentElement.appendChild(result.createElement("slide"));
    const [data] = xml.getElementsByTagName("p:cSld");
    if (data.hasAttribute("name")) parent.setAttribute("name", data.getAttribute("name"));
    parent.append(...xml.getElementsByTagName("p:bg"));
    const [, , ...shapes] = xml.getElementsByTagName("p:spTree")[0].children;
    parent.append(...shapes);
    for (const element of parent.getElementsByTagName("*")) {
      for (const name of ["r:id", "r:embed"]) {
        // The number of a relation says nothing, unlike its target. rId1 is the layout
        const relation = slide.relations[Number(element.getAttribute(name)?.slice(3)) - 2];
        if (relation) element.setAttribute(name, relation.link ?? (relation.slide ? "slide" : "image"));
      }
    }
  }
  return new XMLSerializer().serializeToString(result);
}

async function readWarnings(name) {
  if (!existsSync(new URL(`${name}/warnings.json`, CASES))) return { model: [], slides: [] };
  return JSON.parse(await readText(`spec/cases/${name}/warnings.json`));
}

for (const name of readdirSync(CASES).sort()) {
  test(`${name}: draw.io to model`, async () => {
    const input = await readText(`spec/cases/${name}/input.drawio`);
    const [model, warnings] = await page.evaluate(async (content) => {
      const logger = new drawio2pptx.ConversionLogger();
      const pages = await drawio2pptx.loadPages(content, { ...drawio2pptx.defaultConfig, ...options }, logger);
      return [JSON.parse(drawio2pptx.pagesToJson(pages)), logger.warnings];
    }, input);
    assert.deepEqual(findDifferences(JSON.parse(await readText(`spec/cases/${name}/model.json`)), model), []);
    assert.deepEqual(warnings, (await readWarnings(name)).model);
  });

  test(`${name}: model to slides`, async () => {
    const model = await readText(`spec/cases/${name}/model.json`);
    const [slides, warnings] = await page.evaluate(async (content) => {
      const logger = new drawio2pptx.ConversionLogger();
      const config = { ...drawio2pptx.defaultConfig, ...options };
      const presentation = await drawio2pptx.writePages(drawio2pptx.pagesFromJson(content), config, logger);
      return [slidesToXml(presentation), logger.warnings];
    }, model);
    const [expected, actual] = await page.evaluate(
      (texts) => texts.map(xmlToData), [await readText(`spec/cases/${name}/slides.xml`), slides],
    );
    assert.deepEqual(findDifferences(expected, actual, 1), []);
    assert.deepEqual(warnings, (await readWarnings(name)).slides);
  });
}

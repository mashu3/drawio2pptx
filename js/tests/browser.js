/** Runs the built file in Chrome, without a network. */
import { readdir, readFile } from "node:fs/promises";
import { chromium } from "playwright-core";

const ROOT = new URL("../../", import.meta.url);

export const readText = (path) => readFile(new URL(path, ROOT), "utf8");

/** Open a page that has loaded drawio2pptx.min.js. `options` in it takes stencils and scripts from spec/. */
export async function openPage() {
  const browser = await chromium.launch({ channel: "chrome" });
  const context = await browser.newContext({ offline: true });
  const page = await context.newPage();
  await page.setContent("<!DOCTYPE html><title>Test</title>");
  await page.addScriptTag({ content: await readText("js/dist/drawio2pptx.min.js") });
  const names = (await readdir(new URL("spec/shapes/", ROOT))).map((name) => `shapes/${name}`);
  const files = { "js/stencils.min.js": await readText("spec/stencils.min.js") };
  for (const name of names) files[name] = await readText(`spec/${name}`);
  await page.evaluate((contents) => {
    window.options = {
      download: async (url) => {
        const content = contents[url.split("/webapp/")[1]];
        if (content === undefined) throw new Error("no network in tests");
        return new TextEncoder().encode(content);
      },
    };
  }, files);
  return { page, close: () => browser.close() };
}

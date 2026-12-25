/** Runs the built file in Chrome, without a network. */
import { readFile } from "node:fs/promises";
import { chromium } from "playwright-core";

const ROOT = new URL("../../", import.meta.url);

export const readText = (path) => readFile(new URL(path, ROOT), "utf8");

/** Open a page that has loaded drawio2pptx.min.js. `options` in it takes stencils from spec/. */
export async function openPage() {
  const browser = await chromium.launch({ channel: "chrome" });
  const context = await browser.newContext({ offline: true });
  const page = await context.newPage();
  await page.setContent("<!DOCTYPE html><title>Test</title>");
  await page.addScriptTag({ content: await readText("js/dist/drawio2pptx.min.js") });
  await page.evaluate((stencils) => {
    window.options = {
      download: async (url) => {
        if (url.endsWith("/stencils.min.js")) return new TextEncoder().encode(stencils);
        throw new Error("no network in tests");
      },
    };
  }, await readText("spec/stencils.min.js"));
  return { page, close: () => browser.close() };
}

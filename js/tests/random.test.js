/**
 * Converts the diagrams of spec/ with values that are replaced at random, which must neither fail nor lead to files
 * that PowerPoint cannot open. The Python version has the same test.
 */
import assert from "node:assert/strict";
import { readdirSync } from "node:fs";
import { after, before, test } from "node:test";
import { openPage, readText } from "./browser.js";

const CASES = readdirSync(new URL("../../spec/cases/", import.meta.url)).sort();
const LIMITS = JSON.parse(await readText("spec/limits.json"));
const SEEDS = 8;
const DIAGRAMS_PER_SEED = 100;
const TEXTS = ["name", "descr", "title", "tooltip", "typeface", "char"];

let page;
let close;
before(async () => ({ page, close } = await openPage()));
after(() => close());

/** Random numbers that are the same in every run (mulberry32). Returns a function for whole numbers below a limit. */
function createRandom(seed) {
  return (limit) => {
    seed = (seed + 0x6d2b79f5) | 0;
    let value = Math.imul(seed ^ (seed >>> 15), 1 | seed);
    value = (value + Math.imul(value ^ (value >>> 7), 61 | value)) ^ value;
    return ((value ^ (value >>> 14)) >>> 0) % limit;
  };
}

/** Replace one of the places where a pattern is found. */
function replaceOne(text, pattern, value, random) {
  const matches = [...text.matchAll(pattern)];
  if (!matches.length) return text;
  const { index, 0: found } = matches[random(matches.length)];
  return text.slice(0, index) + value + text.slice(index + found.length);
}

const NUMBER = /(?<![#\w.])\d+(?:\.\d+)?/g; // Not those of characters such as &#10;

/** Replace some attributes, entries of styles and numbers in labels. */
function breakValues(diagram, random) {
  for (let count = random(40); count >= 0; count--) {
    const matches = [...diagram.matchAll(/(?<= )([\w-]+)="([^"]*)"/g)];
    // First a name, so that those that are only there once, such as pageWidth, are as likely as others
    const names = [...new Set(matches.map((match) => match[1]))].sort();
    const name = names[random(names.length)];
    const found = matches.filter((match) => match[1] === name);
    const { index, 0: all, 2: content } = found[random(found.length)];
    let value = LIMITS.values[random(LIMITS.values.length)].replaceAll("\t", "&#9;");
    if (name === "style") value = replaceOne(content, /(?<==)[^;]*/g, value, random);
    else if (name === "value" || name === "label") value = replaceOne(content, NUMBER, value, random);
    diagram = `${diagram.slice(0, index)}${name}="${value}"${diagram.slice(index + all.length)}`;
  }
  return diagram;
}

/** The attributes with numbers that PowerPoint does not accept. */
function findWrongNumbers(slide) {
  const wrong = [];
  for (const [, tag, attributes] of slide.matchAll(/<(?:\w+:)?(\w+)([^<>]*)>/g)) {
    for (const [text, name, value] of attributes.matchAll(/(?<= )([\w:]+)="([^"]*)"/g)) {
      const limits = LIMITS.ranges[`${tag} ${name}`];
      const isWrong = limits
        ? !/^-?\d+$/.test(value) || Number(value) < limits[0] || Number(value) > limits[1]
        : !TEXTS.includes(name) && /\b(NaN|Infinity|undefined|null)\b/.test(value);
      if (isWrong) wrong.push(`${tag} ${text}`);
    }
  }
  return wrong;
}

for (let seed = 0; seed < SEEDS; seed++) {
  test(`diagrams with random values: ${seed}`, { timeout: 60000 }, async () => {
    const random = createRandom(seed);
    for (let number = 0; number < DIAGRAMS_PER_SEED; number++) {
      const name = CASES[random(CASES.length)];
      const diagram = breakValues(await readText(`spec/cases/${name}/input.drawio`), random);
      const [slides, error] = await page.evaluate(async (content) => {
        const logger = new drawio2pptx.ConversionLogger();
        const config = { ...drawio2pptx.defaultConfig, ...options };
        try {
          const pages = await drawio2pptx.loadPages(content, config, logger);
          return [(await drawio2pptx.writePages(pages, config, logger)).slides.map(drawio2pptx.slideXml), null];
        } catch (e) {
          return [[], String(e.stack)];
        }
      }, diagram);
      assert.equal(error, null, `${name}\n${diagram}`);
      assert.deepEqual(slides.flatMap(findWrongNumbers), [], `${name}\n${diagram}`);
    }
  });
}

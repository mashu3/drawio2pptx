/** Finds the language of East Asian text, without which PowerPoint shows it in a font that does not fit. */
import type { Element as ModelElement, Label, Page } from "../model/model";

/** Kana, and common characters that only Japanese writes in this way. */
const JAPANESE = new RegExp(
  "[\\u3041-\\u30fa\\u31f0-\\u31ff\\uff66-\\uff9f" +
  "図対応処発変検験総続読売権様帰気広駅択圧価単営実関転経済録鉄両囲拡継縦収証剰戻込働枠辺毎]",
);
const HANGUL = /[\u1100-\u11ff\u3131-\u318e\uac00-\ud7a3]/;
const EAST_ASIAN = /[\u1100-\u11ff\u2e80-\u9fff\uac00-\ud7a3\uf900-\ufaff\uff01-\uffef\u{20000}-\u{3ffff}]/u;

function getLabels(element: ModelElement): (Label | null)[] {
  switch (element.type) {
    case "group": return element.elements.flatMap(getLabels);
    case "shape": return [element.label, ...element.texts];
    case "table": return element.cells.map(({ label }) => label);
    case "text": return [element.label];
    default: return [];
  }
}

function findLanguage(text: string): string | null {
  return JAPANESE.test(text) ? "ja-JP" : HANGUL.test(text) ? "ko-KR" : null;
}

/** Set the language of all East Asian text. Other Chinese characters are in the language of the other text. */
export function setLanguages(pages: Page[]): void {
  const runs = pages.flatMap(({ elements }) => elements.flatMap(getLabels))
    .flatMap((label) => label?.paragraphs ?? []).flatMap((paragraph) => paragraph.runs)
    .filter(({ text }) => EAST_ASIAN.test(text));
  const main = findLanguage(runs.map(({ text }) => text).join("")) ?? "zh-CN";
  for (const run of runs) run.language = findLanguage(run.text) ?? main;
}

/** The font of draw.io if the style has none. */
export const DEFAULT_FONT_FAMILY = "Helvetica";

/** Widths of the characters from " " to "~" in Helvetica and Arial, in thousandths of the font size. */
const WIDTHS = [
  278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556,
  556, 556, 556, 278, 278, 584, 584, 584, 556, 1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833,
  722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556, 333, 556, 556, 500, 556,
  556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334,
  260, 334, 584,
];
/** Names of fonts with East Asian characters. Many of them are written in these characters. */
const EAST_ASIAN_FONTS = new RegExp(
  "[\\u2e80-\\ud7a3\\uff01-\\uffef]|meiryo|gothic|mincho|hiragino|biz ud|kosugi|sawarabi|zen (kaku|maru|old)|m ?plus|" +
  "noto (sans|serif)( mono)? (cjk|jp|kr|sc|tc|hk)|source han|simsun|simhei|yahei|jhenghei|mingliu|pingfang|heiti|" +
  "songti|kaiti|fangsong|malgun|batang|gulim|dotum|nanum", "i",
);
const WESTERN_GOTHICS = /(century|franklin|letter|news|trade|copperplate) gothic/i;
const BOLD = 1.06; // How much wider bold text is
const MONOSPACED = 0.6;

/** The font for East Asian text, or null for the one of the theme. PowerPoint does not choose well for other fonts. */
export function eastAsianFont(fontFamily: string, language: string): string | null {
  if (EAST_ASIAN_FONTS.test(fontFamily) && !WESTERN_GOTHICS.test(fontFamily)) return fontFamily;
  return language === "zh-CN" ? "Microsoft YaHei" : null; // The theme has one with serifs
}

/** Estimate the width of a character, relative to the font size. */
export function charWidth(char: string, fontFamily: string | null = null, bold = false): number {
  if (char > "\u2e7f") return 1;
  if ((fontFamily ?? "").toLowerCase().includes("courier")) return MONOSPACED;
  const width = WIDTHS[char.charCodeAt(0) - 32] ?? (char === "\u00a0" ? WIDTHS[0] : 556);
  return (width / 1000) * (bold ? BOLD : 1);
}

/** Estimate the width of a line in the default font. */
export function textWidth(text: string, fontSize: number, bold = false): number {
  let width = 0;
  for (const char of text) width += charWidth(char, null, bold);
  return fontSize * width;
}

/**
 * Images in labels.
 *
 * The text of PowerPoint cannot have images in it. The text gets an empty space of the same size, and the
 * image goes on top of it. Its position is estimated from the size of the text around it.
 */
import { charWidth } from "../fonts";
import { measure } from "../formula/size";
import { getDataUriSize } from "../media/image_utils";
import { create, InlineImage, TextParagraph, TextRun, type Label } from "../model/model";

/** The character that is as wide and high as an image, in a font that every computer has a counterpart for. */
export const SPACE = "\u00a0";
const SPACE_FONT = "Arial";
const SPACE_WIDTH = 0.278;

/** Height of a line relative to the font size, and how much of it is above the baseline. */
const LINE_HEIGHT = 1.2;
const ASCENT = 1;
/** Half of the height of small letters. Images in the middle of a line are centered on it. */
const MIDDLE = 0.26;

const DEFAULT_FONT_SIZE = 12;
/** Size of images that do not tell their size (px). */
const UNKNOWN_SIZE = 100;
/** Browsers show a small icon for images that are broken. Whether those of these types are is not known. */
const BROKEN_SIZE = 16;
const BROKEN = /^data:(?![^,]*(?:svg|webp|avif))/i;
/** Indent (px) of each level of a list. */
const LIST_INDENT = 40;

/** Create an image of the given size. What is null comes from the image itself. */
export function readImage(
  source: string, width: number | null, height: number | null, verticalAlign: string, fontSize: number,
): InlineImage {
  let isKnown = width !== null && height !== null;
  if (!isKnown) {
    const size = getDataUriSize(source);
    isKnown = size !== null;
    if (!size && BROKEN.test(source)) [width, height] = [width || BROKEN_SIZE, height || BROKEN_SIZE];
    const [naturalWidth, naturalHeight] = size ?? [UNKNOWN_SIZE, UNKNOWN_SIZE];
    width ??= height === null ? naturalWidth : (height * naturalWidth) / naturalHeight;
    height ??= (width * naturalHeight) / naturalWidth;
  }
  const rise = verticalAlign === "middle" ? height! / 2 + MIDDLE * fontSize : height!;
  return create(InlineImage, { source, w: width!, h: height!, stretch: isKnown, rise });
}

function fontSizeOf(run: TextRun): number {
  return run.font_size || DEFAULT_FONT_SIZE;
}

/** How far a line that only has images reaches below the baseline. */
function getDepth({ runs }: TextParagraph): number {
  return Math.max((LINE_HEIGHT - ASCENT) * fontSizeOf(runs[0]), ...runs.map((run) =>
    run.image ? run.image.h - run.image.rise : (LINE_HEIGHT - ASCENT) * fontSizeOf(run)));
}

/** Make the spaces that stand for images as large as these. */
export function reserveSpace(paragraphs: TextParagraph[]): TextParagraph[] {
  for (const paragraph of paragraphs) {
    const images = paragraph.runs.flatMap(({ image }) => image ?? []);
    if (!images.length) continue;
    const onlyImages = paragraph.runs.every((run) => run.image || (!run.formula && !run.text.trim()));
    if (onlyImages) {
      // The baseline has the space of the font around it, as in browsers
      const size = Math.max(...paragraph.runs.map(fontSizeOf));
      paragraph.line_height = Math.max(ASCENT * size, ...images.map(({ rise }) => rise)) + getDepth(paragraph);
    }
    paragraph.runs = paragraph.runs.map((run) => {
      if (!run.image) return run;
      const { image, link } = run;
      const size = onlyImages ? fontSizeOf(run) : Math.max(fontSizeOf(run), image.h / LINE_HEIGHT, image.rise / ASCENT);
      return create(TextRun, {
        text: SPACE, font_family: SPACE_FONT, font_size: size, link, letter_spacing: image.w - SPACE_WIDTH * size, image,
      });
    });
  }
  return paragraphs;
}

/** Hebrew and Arabic. Other text runs from left to right even if the direction of the label is "rtl". */
const RTL_LETTER = /[\u0590-\u08ff]/;

/** A line after wrapping, or a word. */
class Line {
  constructor(
    public width = 0, public height = 0,
    readonly images: [x: number, image: InlineImage][] = [], // With their position in the line
  ) {}

  add(other: Line): void {
    for (const [x, image] of other.images) this.images.push([this.width + x, image]);
    this.width += other.width;
    this.height = Math.max(this.height, other.height);
  }
}

interface Word {
  isSpace: boolean;
  parts: Line[]; // Its characters
}

function splitWords(paragraph: TextParagraph): Word[] {
  const words: Word[] = [{ isSpace: false, parts: [] }];
  const addWord = (part: Line, isSpace: boolean) => words.push({ isSpace, parts: [part] }, { isSpace: false, parts: [] });
  const addPart = (part: Line) => words[words.length - 1].parts.push(part);
  for (const run of paragraph.runs) {
    const size = fontSizeOf(run);
    const height = paragraph.line_height || size * LINE_HEIGHT * paragraph.line_spacing;
    if (run.image) {
      // PowerPoint keeps the space for an image on the same line as the word before it
      let parts = [new Line(run.image.w, height, [[0, run.image]])];
      while (words.length && (words[words.length - 1].isSpace || !words[words.length - 1].parts.length)) {
        parts = [...words.pop()!.parts, ...parts];
      }
      if (words.length) words[words.length - 1].parts.push(...parts);
      else words.push({ isSpace: false, parts });
    } else if (run.formula) {
      const [width, formulaHeight] = measure(run.formula);
      addPart(new Line(width * size, Math.max(formulaHeight * size, height)));
    } else {
      for (const char of run.text) {
        const part = new Line(charWidth(char, run.font_family, run.bold) * size + run.letter_spacing, height);
        if (char === " " || char > "\u2e7f") addWord(part, char === " ");
        else addPart(part);
      }
    }
  }
  return words.filter(({ parts }) => parts.length);
}

/** The lines of a paragraph in an area of the given width. */
function wrap(paragraph: TextParagraph, space: number): Line[] {
  const lines = [new Line()];
  let gap = new Line();
  for (const { isSpace, parts } of splitWords(paragraph)) {
    if (isSpace) {
      gap.add(parts[0]);
      continue;
    }
    const whole = new Line();
    for (const part of parts) whole.add(part);
    // PowerPoint breaks words that are longer than a line
    for (const part of whole.width > space ? parts : [whole]) {
      const line = lines[lines.length - 1];
      if (line.width && line.width + gap.width + part.width > space + 0.01) lines.push(new Line());
      else line.add(gap);
      gap = new Line();
      lines[lines.length - 1].add(part);
    }
  }
  const last = lines[lines.length - 1];
  if (!last.height) {
    const size = paragraph.runs.length ? Math.max(...paragraph.runs.map(fontSizeOf)) : DEFAULT_FONT_SIZE;
    last.height = size * LINE_HEIGHT * paragraph.line_spacing;
  }
  return lines;
}

/** The width that a text needs at least (px). */
export function longestWord(paragraphs: TextParagraph[]): number {
  return Math.max(0, ...paragraphs.flatMap((paragraph) => {
    const indent = paragraph.indent + LIST_INDENT * paragraph.list_level;
    return splitWords(paragraph).filter(({ isSpace }) => !isSpace).map(({ parts }) =>
      parts.reduce((width, part) => width + part.width, indent));
  }));
}

/** The size (px) of a text that wraps at the given width. */
export function measureText(paragraphs: TextParagraph[], width = Infinity): [width: number, height: number] {
  let [longest, height] = [0, 0];
  for (const [index, paragraph] of paragraphs.entries()) {
    const indent = paragraph.indent + LIST_INDENT * paragraph.list_level;
    for (const line of wrap(paragraph, Math.max(width - indent, 1))) {
      longest = Math.max(longest, indent + line.width);
      height += line.height;
    }
    if (index) height += paragraph.space_before_pt / 0.75;
    if (index < paragraphs.length - 1) height += (paragraph.space_after_pt ?? 0) / 0.75;
  }
  return [longest, height];
}

/** Put the images of a label on the spaces for them. Call it whenever the box of the label has changed. */
export function placeImages(label: Label): Label {
  if (!label.paragraphs.some(({ runs }) => runs.some(({ image }) => image))) return label;
  const [top, left, bottom, right] = label.insets;
  let [width, height] = [label.w - left - right, label.h - top - bottom];
  if (label.vertical) [width, height] = [height, width];
  // The position of each image, relative to the area for the text
  const positions = new Map<InlineImage, [x: number, y: number]>();
  const isRtl = label.direction === "rtl";
  let y = 0;
  for (const [index, paragraph] of label.paragraphs.entries()) {
    if (index) y += paragraph.space_before_pt / 0.75;
    const isMirrored = isRtl && paragraph.runs.some(({ text }) => RTL_LETTER.test(text));
    const indent = paragraph.indent + LIST_INDENT * paragraph.list_level;
    const space = Math.max(width - indent, 1);
    const depth = paragraph.line_height ? getDepth(paragraph) : null;
    const share = paragraph.align === "center" ? 0.5 : paragraph.align === "right" ? 1 : 0;
    for (const line of wrap(paragraph, label.word_wrap ? space : Infinity)) {
      const x = (isRtl ? 0 : indent) + (space - line.width) * share;
      const baseline = depth === null ? (line.height * ASCENT) / LINE_HEIGHT : line.height - depth;
      for (const [offset, image] of line.images) {
        positions.set(image, [x + (isMirrored ? line.width - offset - image.w : offset), y + baseline - image.rise]);
      }
      y += line.height;
    }
    if (index < label.paragraphs.length - 1) y += (paragraph.space_after_pt ?? 0) / 0.75;
  }
  const start = (height - y) * (label.vertical_align === "middle" ? 0.5 : label.vertical_align === "bottom" ? 1 : 0);

  const place = (run: TextRun): TextRun => {
    if (!run.image) return run;
    const { w, h } = run.image;
    let [imageX, imageY] = positions.get(run.image)!;
    imageY += start;
    // The text runs upwards. Images are turned around their center when they are drawn
    if (label.vertical) [imageX, imageY] = [imageY + (h - w) / 2, width - imageX - (w + h) / 2];
    const image = create(InlineImage, { ...run.image, x: left + imageX, y: top + imageY, opacity: label.opacity });
    return create(TextRun, { ...run, image });
  };
  label.paragraphs = label.paragraphs.map((paragraph) =>
    create(TextParagraph, { ...paragraph, runs: paragraph.runs.map(place) }));
  return label;
}

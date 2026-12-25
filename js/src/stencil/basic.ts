/**
 * Shapes that draw.io draws in code, for which PowerPoint has no shape that looks the same.
 *
 * They are described like a stencil, so direction, colors and line width work as for stencils.
 */
import { lookup } from "../data/lookup";
import { shapeSize, type StyleValues } from "../data/shapes";
import { parseXml } from "../dom";
import { drawBpmnShape } from "./bpmn";

type Draw = (w: number, h: number, style: StyleValues) => string;

const TRIANGLE = `<shape w="100" h="100" strokewidth="inherit"><background><path>
    <move x="0" y="0"/><line x="100" y="50"/><line x="0" y="100"/><close/>
</path></background><foreground><fillstroke/></foreground></shape>`;

const ACTOR = `<shape w="30" h="50" strokewidth="inherit"><background><path>
    <move x="0" y="50"/>
    <curve x1="0" y1="30" x2="0" y2="20" x3="15" y3="20"/><curve x1="5" y1="20" x2="5" y2="0" x3="15" y3="0"/>
    <curve x1="25" y1="0" x2="25" y2="20" x3="15" y3="20"/><curve x1="30" y1="20" x2="30" y2="30" x3="30" y3="50"/>
    <close/>
</path></background><foreground><fillstroke/></foreground></shape>`;

function sizeOf(shapeType: string, style: StyleValues, key: string, most: number): number {
  return Math.max(0, Math.min(most, shapeSize(shapeType, style, key)));
}

/** A sheet whose folded corner keeps its size (px) when the shape is resized. */
const drawNote: Draw = (w, h, style) => {
  const size = sizeOf("note", style, "size", Math.min(w, h));
  const x = w - size;
  return `<path>
    <move x="0" y="0"/><line x="${x}" y="0"/><line x="${w}" y="${size}"/><line x="${w}" y="${h}"/><line x="0" y="${h}"/>
    <close/>
  </path><fillstroke/><path>
    <move x="${x}" y="0"/><line x="${x}" y="${size}"/><line x="${w}" y="${size}"/>
  </path><stroke/>`;
};

/** Only the tag with the title is filled; the frame shows what is behind it. */
const drawUmlFrame: Draw = (w, h, style) => {
  const tagW = sizeOf("umlframe", style, "width", w);
  const tagH = sizeOf("umlframe", style, "height", h);
  const color = style.swimlaneFillColor ?? "";
  const body = /^#[0-9A-F]{6}$/i.test(color)
    ? `<save/><fillcolor color="${color}"/><rect x="0" y="0" w="${w}" h="${h}"/><fill/><restore/>`
    : "";
  return `${body}<path>
    <move x="0" y="0"/><line x="${tagW}" y="0"/><line x="${tagW}" y="${Math.max(tagH - 15, 0)}"/>
    <line x="${Math.max(tagW - 10, 0)}" y="${tagH}"/><line x="0" y="${tagH}"/><close/>
  </path><fillstroke/><path>
    <move x="${tagW}" y="0"/><line x="${w}" y="0"/><line x="${w}" y="${h}"/><line x="0" y="${h}"/><line x="0" y="${tagH}"/>
  </path><stroke/>`;
};

/** A tab on top of a box. */
const drawFolder: Draw = (w, h, style) => {
  const tabW = sizeOf("folder", style, "tabWidth", w);
  const tabH = sizeOf("folder", style, "tabHeight", h);
  const left = style.tabPosition === "left" ? 0 : w - tabW;
  const right = left + tabW;
  return `<path>
    <move x="${left}" y="${tabH}"/><line x="${left}" y="0"/><line x="${right}" y="0"/><line x="${right}" y="${tabH}"/>
    <move x="0" y="${tabH}"/><line x="${w}" y="${tabH}"/><line x="${w}" y="${h}"/><line x="0" y="${h}"/><close/>
  </path><fillstroke/>`;
};

function ellipse(x: number, y: number, w: number, h: number): string {
  return `<ellipse x="${x}" y="${y}" w="${w}" h="${h}"/>`;
}

/** Separate lines, each given as x1, y1, x2, y2. */
function lines(...items: [number, number, number, number][]): string {
  const path = items.map(([x1, y1, x2, y2]) => `<move x="${x1}" y="${y1}"/><line x="${x2}" y="${y2}"/>`).join("");
  return `<path>${path}</path><stroke/>`;
}

/** The dot of a start or end state, 4 px smaller than the shape on every side. */
const drawState: Draw = (w, h) => {
  const inset = Math.min(4, w / 2, h / 2);
  return `${ellipse(inset, inset, w - 2 * inset, h - 2 * inset)}<fillstroke/>`;
};

/** Symbols that may also stand at the top of a lifeline. */
const SYMBOLS: Record<string, Draw> = {
  umlactor: (w, h) =>
    `${ellipse(w / 4, 0, w / 2, h / 4)}<fillstroke/>` +
    lines(
      [w / 2, h / 4, w / 2, (h * 2) / 3], [0, h / 3, w, h / 3],
      [0, h, w / 2, (h * 2) / 3], [w / 2, (h * 2) / 3, w, h],
    ),
  umlboundary: (w, h) =>
    `${lines([0, h / 4, 0, (h * 3) / 4], [0, h / 2, w / 6, h / 2])}${ellipse(w / 6, 0, (w * 5) / 6, h)}<fillstroke/>`,
  umlentity: (w, h) => `${ellipse(0, 0, w, h)}<fillstroke/>${lines([w / 8, h, (w * 7) / 8, h])}`,
  umlcontrol: (w, h) =>
    `${lines([(w * 3) / 8, h * 0.1375, (w * 5) / 8, 0])}${ellipse(0, h / 8, w, (h * 7) / 8)}<fillstroke/>` +
    lines([(w * 3) / 8, h * 0.1375, (w * 5) / 8, h / 4]),
};

/** Whether a lifeline can start with this symbol. */
export function hasSymbol(name: string): boolean {
  return Object.hasOwn(SYMBOLS, name.toLowerCase());
}

/** A box or symbol with a line from its bottom to the end of the shape. */
const drawUmlLifeline: Draw = (w, h, style) => {
  const size = sizeOf("umllifeline", style, "size", h);
  const symbol = lookup(SYMBOLS, (style.participant ?? "").toLowerCase());
  const box = style.rounded === "1" ? "roundrect" : "rect";
  const head = symbol ? symbol(w, size, style) : `<${box} x="0" y="0" w="${w}" h="${size}"/><fillstroke/>`;
  if (size >= h) return head;
  return `${head}<dashed dashed="${style.lifelineDashed === "0" ? 0 : 1}"/>${lines([w / 2, size, w / 2, h])}`;
};

const DRAWN: Record<string, Draw> = {
  ...SYMBOLS,
  startstate: drawState,
  endstate: (w, h, style) => `${drawState(w, h, style)}${ellipse(0, 0, w, h)}<stroke/>`,
  umlframe: drawUmlFrame,
  folder: drawFolder,
  note: drawNote,
  umllifeline: drawUmlLifeline,
  "mxgraph.bpmn.shape": (w, h, style) => drawBpmnShape(style, w, h),
};

/** Return the drawing of a shape in stencil format, or null if the name is unknown. */
export function basicShape(name: string, style: StyleValues, w: number, h: number): Element | null {
  if (name === "triangle") return parseXml(TRIANGLE);
  if (name === "actor") return parseXml(ACTOR);
  const draw = lookup(DRAWN, name);
  if (!draw) return null;
  if (style.direction === "north" || style.direction === "south") [w, h] = [h, w];
  return parseXml(`<shape w="${w}" h="${h}" strokewidth="inherit"><background>${draw(w, h, style)}</background></shape>`);
}

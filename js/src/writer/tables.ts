/** Writes tables. */
import type { ConversionConfig } from "../config";
import { lookup } from "../data/lookup";
import { pxToEmu } from "../geom/units";
import { create, Style, type TableCell, type TableElement } from "../model/model";
import type { Drawn, Slide } from "./slide";
import { ANCHOR, VERTICAL, writeParagraphs } from "./text";
import { el, lineNode, shadowNode, shapeFillNode, type XmlNode } from "./xml";

/** The text of a slot. Empty text is small, because it also makes rows higher. */
function writeText(data: TableCell | null, slide: Slide, config: ConversionConfig): XmlNode {
  const paragraphs = data?.label ? writeParagraphs(data.label, slide, config) : [];
  if (!paragraphs.length) paragraphs.push(el("a:p", {}, el("a:endParaRPr", { sz: 100 })));
  return el("a:txBody", {}, el("a:bodyPr"), el("a:lstStyle"), ...paragraphs);
}

/** The space around the text, the lines and the fill of a cell. */
function writeFormat({ label, left, right, top, bottom, style: fill }: TableCell): XmlNode {
  const [marT, marL, marB, marR] = (label?.insets ?? [0, 0, 0, 0]).map(pxToEmu);
  // Without a line of its own, a side gets a black one
  const line = (name: string, style: Style | null): XmlNode => ({ ...lineNode(style ?? create(Style, {})), name });
  return el(
    "a:tcPr",
    {
      marL, marR, marT, marB, anchor: label && ANCHOR[label.vertical_align],
      vert: label?.vertical ? "vert270" : lookup(VERTICAL, label?.direction ?? "") ?? null,
    },
    line("a:lnL", left), line("a:lnR", right), line("a:lnT", top), line("a:lnB", bottom), shapeFillNode(fill),
  );
}

/** Add a table to a slide. Connectors can be attached to it as to a rectangle. */
export function addTable(slide: Slide, table: TableElement, config: ConversionConfig): Drawn {
  const slots = table.rows.map(() => Array<XmlNode | null>(table.columns.length).fill(null));
  for (const data of table.cells) {
    for (let row = 0; row < data.row_span; row++) {
      for (let column = 0; column < data.column_span; column++) {
        const [isTop, isLeft] = [row === 0, column === 0];
        slots[data.row + row][data.column + column] = el(
          "a:tc",
          {
            rowSpan: isTop && data.row_span > 1 ? data.row_span : null,
            gridSpan: isLeft && data.column_span > 1 ? data.column_span : null,
            hMerge: isLeft ? null : 1, vMerge: isTop ? null : 1,
          },
          writeText(isTop && isLeft ? data : null, slide, config), writeFormat(data),
        );
      }
    }
  }
  const total = (sizes: number[]) => sizes.reduce((sum, size) => sum + size, 0);
  const frame = {
    x: pxToEmu(table.x), y: pxToEmu(table.y), w: pxToEmu(total(table.columns)), h: pxToEmu(total(table.rows)),
  };
  // Without a style, only the lines and fills of the cells are drawn
  return slide.addTable(table.id ? `drawio2pptx:table:${table.id}` : null, frame, el(
    "a:tbl", {}, el("a:tblPr", {}, table.shadow && shadowNode(table.shadow)),
    el("a:tblGrid", {}, ...table.columns.map((width) => el("a:gridCol", { w: pxToEmu(width) }))),
    ...slots.map((row, index) => el(
      "a:tr", { h: pxToEmu(table.rows[index]) },
      ...row.map((slot) => slot ?? el("a:tc", {}, writeText(null, slide, config), el("a:tcPr"))),
    )),
  ));
}

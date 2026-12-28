/** Collects the shapes of a slide, and what they refer to. */
import { MAX_EMU } from "../geom/units";
import { modulo, round } from "../numbers";
import type { ImageFile } from "../media/image_utils";
import type { Shadow } from "../model/model";
import { descendants, el, shadowNode, type XmlNode } from "./xml";

/** Position and size in EMU, and the rotation in degrees. */
export interface Frame {
  x: number;
  y: number;
  w: number;
  h: number;
  rotation?: number;
  flipH?: boolean;
  flipV?: boolean;
}

/** Something on a slide that connectors can be attached to. */
export interface Drawn {
  id: number;
  frame: Frame;
  preset: string | null;
}

/** What a slide refers to: links, other slides by their number, and images. */
export type Relation = { link: string } | { slide: number } | { image: ImageFile };

export function frameNode({ x, y, w, h, rotation, flipH, flipV }: Frame): XmlNode {
  const angle = modulo(round((rotation ?? 0) * 60000), 360 * 60000);
  return el(
    "a:xfrm", { rot: angle || null, flipH: flipH ? 1 : null, flipV: flipV ? 1 : null },
    el("a:off", { x, y }), el("a:ext", { cx: w, cy: h }),
  );
}

export function presetNode(preset: string, guides: Record<string, number> = {}): XmlNode {
  const nodes = Object.entries(guides).map(([name, value]) => el("a:gd", { name, fmla: `val ${value}` }));
  return el("a:prstGeom", { prst: preset }, el("a:avLst", {}, ...nodes));
}

/** References to the theme. What is drawn overrides them, except for the shadow. */
function styleNode(line: number, fill: number, effect: number, fontColor: string): XmlNode {
  const reference = (name: string, idx: number | string, color: string) =>
    el(`a:${name}`, { idx }, el("a:schemeClr", { val: color }));
  return el(
    "p:style", {}, reference("lnRef", line, "accent1"), reference("fillRef", fill, "accent1"),
    reference("effectRef", effect, "accent1"), reference("fontRef", "minor", fontColor),
  );
}

/** The area that shapes take up. PowerPoint cannot open files with larger ones. */
function frameOf(nodes: XmlNode[]): Frame {
  const boxes = nodes.map((node) => {
    const [offset, size] = descendants(node).find(({ name }) => name === "a:xfrm")!.children as XmlNode[];
    return [offset.attributes.x, offset.attributes.y, size.attributes.cx, size.attributes.cy].map(Number);
  });
  const x = Math.min(...boxes.map((box) => box[0]));
  const y = Math.min(...boxes.map((box) => box[1]));
  return {
    x, y, w: Math.min(Math.max(...boxes.map((box) => box[0] + box[2])) - x, MAX_EMU),
    h: Math.min(Math.max(...boxes.map((box) => box[1] + box[3])) - y, MAX_EMU),
  };
}

function groupNode(description: XmlNode, { x, y, w, h }: Frame, nodes: XmlNode[]): XmlNode {
  return el(
    "p:grpSp", {}, el("p:nvGrpSpPr", {}, description, el("p:cNvGrpSpPr"), el("p:nvPr")),
    el("p:grpSpPr", {}, el(
      "a:xfrm", {}, el("a:off", { x, y }), el("a:ext", { cx: w, cy: h }),
      el("a:chOff", { x, y }), el("a:chExt", { cx: w, cy: h }),
    )),
    ...nodes,
  );
}

export class Slide {
  name: string | null = null;
  /** Color of the background. Without one, it is the one of the theme. */
  background: string | null = null;
  /** The shapes. Later ones are in front of earlier ones. */
  readonly nodes: XmlNode[] = [];
  /** The first relation, rId1, is the one to the layout. */
  readonly relations: Relation[] = [];
  private lastId = 1;
  private target = this.nodes;

  /** Return the id of a relation, which is added if it is new. */
  relate(relation: Relation): string {
    const isSame = (other: Relation) =>
      "link" in relation ? "link" in other && other.link === relation.link
        : "slide" in relation ? "slide" in other && other.slide === relation.slide
          : "image" in other && other.image === relation.image;
    let index = this.relations.findIndex(isSame);
    if (index < 0) index = this.relations.push(relation) - 1;
    return `rId${index + 2}`;
  }

  private describe(kind: string, name: string | null, attributes: XmlNode["attributes"] = {}): [number, XmlNode] {
    const id = ++this.lastId;
    return [id, el("p:cNvPr", { id, name: name ?? `${kind} ${id - 1}`, ...attributes })];
  }

  /** Add a shape. Its properties are what follows the position: the geometry, the fill and the line. */
  addShape(
    name: string | null, frame: Frame, preset: string | null, properties: (XmlNode | null)[], text: XmlNode,
  ): Drawn {
    const [id, description] = this.describe(preset ? "Shape" : "Freeform", name);
    this.target.push(el(
      "p:sp", {}, el("p:nvSpPr", {}, description, el("p:cNvSpPr"), el("p:nvPr")),
      el("p:spPr", {}, frameNode(frame), ...properties), styleNode(1, 3, 2, "lt1"), text,
    ));
    return { id, frame, preset };
  }

  addTextBox(name: string | null, frame: Frame, fill: XmlNode, line: XmlNode, text: XmlNode): void {
    const [, description] = this.describe("TextBox", name);
    this.target.push(el(
      "p:sp", {}, el("p:nvSpPr", {}, description, el("p:cNvSpPr", { txBox: 1 }), el("p:nvPr")),
      el("p:spPr", {}, frameNode(frame), presetNode("rect"), fill, line), text,
    ));
  }

  /** Add a connector. Returns the element for the shapes that it is attached to. */
  addConnector(name: string | null, frame: Frame, properties: (XmlNode | null)[]): XmlNode {
    const [, description] = this.describe("Connector", name);
    const ends = el("p:cNvCxnSpPr");
    this.target.push(el(
      "p:cxnSp", {}, el("p:nvCxnSpPr", {}, description, ends, el("p:nvPr")),
      el("p:spPr", {}, frameNode(frame), ...properties), styleNode(2, 0, 1, "tx1"),
    ));
    return ends;
  }

  /** Add an image. The cuts are what is hidden at the left, top, right and bottom, in 1/1000 percent. */
  addPicture(
    name: string | null, frame: Frame, image: ImageFile, opacity: number, link: string | null = null,
    cuts: number[] = [], outline: XmlNode | null = null, shadow: Shadow | null = null,
  ): Drawn {
    const [id, description] = this.describe("Picture", name, { descr: `image.${image.type}` });
    if (link) description.children.push(el("a:hlinkClick", { "r:id": this.relate({ link }) }));
    const alpha = opacity < 1 ? el("a:alphaModFix", { amt: round(opacity * 100000) }) : null;
    const sides = cuts.map((cut, index): [string, number] => ["ltrb"[index], cut]).filter(([, cut]) => cut);
    this.target.push(el(
      "p:pic", {},
      el("p:nvPicPr", {}, description, el("p:cNvPicPr", {}, el("a:picLocks", { noChangeAspect: 1 })), el("p:nvPr")),
      el(
        "p:blipFill", {}, el("a:blip", { "r:embed": this.relate({ image }) }, alpha),
        cuts.some(Boolean) ? el("a:srcRect", Object.fromEntries(sides)) : null,
        el("a:stretch", {}, el("a:fillRect")),
      ),
      el(
        "p:spPr", {}, frameNode(frame), outline ?? presetNode("rect"), el("a:ln", {}, el("a:noFill")),
        shadow && shadowNode(shadow),
      ),
    ));
    return { id, frame, preset: "rect" };
  }

  addTable(name: string | null, frame: Frame, table: XmlNode): Drawn {
    const [id, description] = this.describe("Table", name);
    this.target.push(el(
      "p:graphicFrame", {},
      el(
        "p:nvGraphicFramePr", {}, description,
        el("p:cNvGraphicFramePr", {}, el("a:graphicFrameLocks", { noGrp: 1 })), el("p:nvPr"),
      ),
      { ...frameNode(frame), name: "p:xfrm" },
      el("a:graphic", {}, el(
        "a:graphicData", { uri: "http://schemas.openxmlformats.org/drawingml/2006/table" }, table,
      )),
    ));
    return { id, frame, preset: null };
  }

  /** Put everything that is added by a function into one group, whose content fills the given frame. */
  addGroup<T>(name: string | null, frame: Frame, add: () => T): T {
    const [, description] = this.describe("Group", name);
    const outer = this.target;
    this.target = [];
    const result = add();
    outer.push(groupNode(description, frame, this.target));
    this.target = outer;
    return result;
  }

  /** Put the shapes from this position on into one group. */
  groupFrom(start: number, name: string | null): void {
    const [, description] = this.describe("Group", name);
    const nodes = this.nodes.splice(start);
    this.nodes.push(groupNode(description, frameOf(nodes), nodes));
  }
}

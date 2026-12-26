/** Turns the edges of draw.io into connectors of the intermediate model, and their labels into texts. */
import type { StyleValues } from "../data/shapes";
import { attribute, findAll, findChildren, findFirst } from "../dom";
import { anchorPoint, perimeterPoint, type Outline } from "../geom/perimeter";
import { distance, labelNormal, pointAlong, type Point } from "../geom/polyline";
import type { Rect } from "../geom/rect";
import {
  elbowBends, End, isometricBends, loopBends, messageBends, orthogonalBends, relationBends, segmentBends, tidy,
  waypointBends,
} from "../geom/routing";
import {
  Arrow, ConnectorElement, create, GroupElement, Label, TextElement, type Element as ModelElement, type Insets,
} from "../model/model";
import { parseNumber } from "../numbers";
import { parseColor } from "./color";
import { getParentPosition, readPosition } from "./geometry";
import { getMargins } from "./labels";
import { CellStyle } from "./style";
import { estimateTextSize, formatLabel, placeHtml, readText } from "./text";
import { widen } from "./wide_connectors";

/** How far (px) a loose end may be from a shape and still be attached to it. */
const ATTACH_DISTANCE = 30;

/** Space (px) between a shape and a label that would overlap it. */
const LABEL_GAP = 5;

type Outlines = Map<string | null, Outline>;
/** Cells of tables are a group. */
type LabelElement = TextElement | GroupElement;
type LabelEnd = "start" | "end" | null;

/** Return the waypoints of an edge and the points where its loose ends are, in page coordinates. */
function readPoints(cell: Element, page: Element): { waypoints: Point[]; source: Point | null; target: Point | null } {
  const geometry = findFirst(cell, "mxGeometry");
  if (!geometry) return { waypoints: [], source: null, target: null };
  const [parentX, parentY] = getParentPosition(cell.getAttribute("parent"), page);
  const position = (point: Element): Point => [readPosition(point, "x") + parentX, readPosition(point, "y") + parentY];
  const points = findChildren(geometry, "mxPoint");
  const findEnd = (role: string) => {
    const point = points.findLast((item) => attribute(item, "as").trim() === role);
    return point ? position(point) : null;
  };
  const array = findChildren(geometry, "Array", "points")[0];
  const roles = ["sourcePoint", "targetPoint", "offset"];
  const waypoints = array
    ? findChildren(array, "mxPoint")
    : points.filter((point) => !roles.includes(attribute(point, "as").trim()));
  return { waypoints: waypoints.map(position), source: findEnd("sourcePoint"), target: findEnd("targetPoint") };
}

/** Return the id of the shape that a loose end touches, or null. The one with the nearest center wins. */
function findShapeAt(point: Point, outlines: Outlines): string | null {
  let nearest: [string | null, number] = [null, Infinity];
  for (const [id, { area, line }] of outlines) {
    if (line.length || !area.grow(ATTACH_DISTANCE).contains(...point)) continue;
    const away = distance(point, area.center);
    if (away < nearest[1]) nearest = [id, away];
  }
  return nearest[0];
}

/** The lifeline of a sequence diagram that a bar belongs to, or the shape itself. */
function getLifeline(id: string | null, page: Element): string | null {
  const cells = new Map(findAll(page, "mxCell").map((cell) => [cell.getAttribute("id"), cell]));
  const isLifeline = (key: string | null) => (cells.get(key)?.getAttribute("style") ?? "").includes("shape=umlLifeline");
  const parent = cells.get(id)?.getAttribute("parent") ?? null;
  return !isLifeline(id) && isLifeline(parent) ? parent : id;
}

/** How far an orthogonal connector runs straight before its first bend. */
function getJettySize(style: StyleValues, end: "source" | "target", marker: "start" | "end"): number {
  const size = style[`${end}JettySize`] ?? style.jettySize ?? "10";
  if (size !== "auto") return parseNumber(size) ?? 10;
  const arrow = style[`${marker}Arrow`] ?? (marker === "start" ? "none" : "classic");
  if (arrow === "none") return 20;
  const arrowSize = parseNumber(style[`${marker}Size`] ?? "6");
  return arrowSize === null ? 10 : Math.max(2, Math.ceil((arrowSize + 10) / 10)) * 10;
}

/** Move a label that overlaps a shape beside or below it. */
function moveLabelOffShape(x: number, y: number, w: number, h: number, shape: Rect, pushToRight: boolean): Point {
  const [right, bottom] = [x + w, y + h];
  if (shape.contains(x, y) || shape.contains(right, bottom)) {
    return [pushToRight ? shape.right + LABEL_GAP : shape.x - w - LABEL_GAP, y];
  }
  const coversCorner = x <= shape.x && shape.x <= right && y <= shape.y && shape.y <= bottom;
  return coversCorner ? [x, shape.bottom + LABEL_GAP] : [x, y];
}

/** Whether a label belongs to the start or the end of its connector, or null for the middle. */
function getLabelEnd(cell: Element, align: string | undefined): LabelEnd {
  const geometry = findFirst(cell, "mxGeometry");
  if (!geometry || attribute(geometry, "relative") !== "1") return null;
  const position = readPosition(geometry, "x");
  if (align === "left" && position <= -0.5) return "start";
  return align === "right" && position >= 0.5 ? "end" : null;
}

/** The point of a connector that a label is placed at, including the offset of the label. */
function getLabelAnchor(cell: Element, points: Point[], orthogonal: boolean, end: LabelEnd): Point {
  const geometry = findFirst(cell, "mxGeometry");
  const [x, y] = [readPosition(geometry, "x"), readPosition(geometry, "y")];
  const offset = geometry && findChildren(geometry, "mxPoint", "offset")[0];
  const isRelative = geometry !== null && attribute(geometry, "relative") === "1";
  let fraction = end === "start" ? 0 : end === "end" ? 1 : 0.5;
  // -1 is the source, 0 the middle and 1 the target
  if (isRelative && end === null) fraction += x >= -1 && x <= 1 ? x / 2 : x;
  const [base, vector] = pointAlong(points, fraction);
  const normal = labelNormal(vector, orthogonal);
  const anchor: Point = [
    base[0] + normal[0] * y + readPosition(offset, "x"), base[1] + normal[1] * y + readPosition(offset, "y"),
  ];
  return isRelative ? anchor : [anchor[0] + x, anchor[1] + y];
}

/** Put connectors that end at another connector after it, because they depend on its path. */
export function sortConnectors(cells: Element[]): Element[] {
  const byId = new Map(cells.map((cell) => [cell.getAttribute("id"), cell]));
  byId.delete(null);
  const result: Element[] = [];
  const seen = new Set<Element>();
  for (const first of cells) {
    const stack = seen.has(first) ? [] : [first];
    while (stack.length) {
      const cell = stack[stack.length - 1];
      seen.add(cell);
      const ends = ["source", "target"].map((end) => byId.get(cell.getAttribute(end)));
      const needed = ends.find((other) => other && !seen.has(other));
      if (needed) stack.push(needed);
      else result.push(stack.pop()!);
    }
  }
  return result;
}

function readArrow(
  style: StyleValues, end: "start" | "end", lineColor: string | null, fallback: string,
): Arrow | null {
  const type = style[`${end}Arrow`] ?? fallback;
  if (!type || type.toLowerCase() === "none") return null;
  const readColor = (part: string) => {
    const color = parseColor(style[`${end}${part}Color`]);
    return color === lineColor ? null : color;
  };
  return create(Arrow, {
    type, filled: style[`${end}Fill`] !== "0", size: parseNumber(style[`${end}Size`]),
    fill: readColor("Fill"), stroke: readColor("Stroke"),
  });
}

/**
 * The path of a connector as draw.io draws it. An end without a shape stays at its point.
 *
 * First come the ends that are fixed, then the bends, and last the ends that are free to
 * move along the outline of their shape, because these depend on the bends.
 */
function resolvePoints(
  source: Outline | undefined, target: Outline | undefined, waypoints: Point[],
  sourcePoint: Point | null, targetPoint: Point | null, style: StyleValues, isSelfCall: boolean,
): Point[] {
  const number = (key: string, fallback: number) => parseNumber(style[key]) ?? fallback;
  const fixPoint = (shape: Outline | undefined, point: Point | null, name: "exit" | "entry"): Point | null => {
    if (!shape) return point;
    const [relX, relY] = [parseNumber(style[`${name}X`]), parseNumber(style[`${name}Y`])];
    if (relX === null || relY === null) return null;
    const [dx, dy] = [number(`${name}Dx`, 0), number(`${name}Dy`, 0)];
    return anchorPoint(shape, relX, relY, dx, dy, style[`${name}Perimeter`] !== "0");
  };
  const makeEnd = (shape: Outline | undefined, point: Point | null, name: "source" | "target"): End =>
    shape
      ? new End(shape.area, point, style[`${name}PortConstraint`] || shape.style.portConstraint)
      : new End(null, point);
  const [start, stop] = [fixPoint(source, sourcePoint, "exit"), fixPoint(target, targetPoint, "entry")];
  const [from, to] = [makeEnd(source, start, "source"), makeEnd(target, stop, "target")];

  const edgeStyle = (style.edgeStyle ?? "").toLowerCase();
  let orthogonal = ["elbow", "orthogonal", "segment", "entityrelation", "sidetoside", "toptobottom"]
    .some((name) => edgeStyle.includes(name));
  // Connectors with orthogonalLoop=1 and a fixed end take the usual way
  const isLoop =
    source !== undefined && source === target && waypoints.length < 2 &&
    ((!start && !stop) || style.orthogonalLoop !== "1");
  const waypoint = waypoints[0] ?? null;
  let bends = waypoints;
  if (isLoop && start && stop) {
    bends = waypoints;
  } else if (source && (isLoop || edgeStyle.includes("loop"))) {
    bends = loopBends(source.area, waypoint, style.direction ?? "west", number("segment", 10));
  } else if (edgeStyle.includes("elbow")) {
    bends = elbowBends(from, to, waypoint, style.elbow === "vertical");
  } else if (edgeStyle.includes("sequence")) {
    const right = isSelfCall && source && target
      ? perimeterPoint(source, [source.area.right + 1, (start ?? source.area.center)[1]])[0]
      : null;
    bends = messageBends(from, to, waypoints, right);
    orthogonal = bends.length > 0;
  } else if (edgeStyle.includes("sidetoside") || edgeStyle.includes("toptobottom")) {
    bends = elbowBends(from, to, waypoint, edgeStyle.includes("toptobottom"), true);
  } else if (edgeStyle.includes("isometric")) {
    bends = isometricBends(from, to, waypoint, style.elbow === "vertical");
  } else if (orthogonal && waypoint) {
    bends = waypointBends(from, to, waypoints);
  } else if (edgeStyle.includes("entityrelation")) {
    bends = relationBends(from, to, number("segment", 30));
  } else if (edgeStyle.includes("segment")) {
    bends = segmentBends(from, to);
  } else if (orthogonal) {
    bends = orthogonalBends(from, to, [getJettySize(style, "source", "start"), getJettySize(style, "target", "end")]);
  }

  const spacing = (name: string) => number("perimeterSpacing", 0) + number(`${name}PerimeterSpacing`, 0);
  const last = stop ?? perimeterPoint(
    target!, bends[bends.length - 1] ?? start ?? from.area.center, orthogonal, spacing("target"),
  );
  const first = start ?? perimeterPoint(source!, bends[0] ?? last, orthogonal, spacing("source"));
  return tidy([first, ...bends, last]);
}

/** Return the path of a connector and what is drawn for it and its labels, or null if its ends are unknown. */
export function readConnector(
  cell: Element, page: Element, outlines: Outlines,
): { points: Point[]; elements: ModelElement[] } | null {
  const style = new CellStyle(cell);
  const { values } = style;
  let [sourceId, targetId] = [cell.getAttribute("source"), cell.getAttribute("target")];
  const { waypoints, source: sourcePoint, target: targetPoint } = readPoints(cell, page);
  const [source, target] = [outlines.get(sourceId), outlines.get(targetId)];
  let points = waypoints;
  if ((source || sourcePoint) && (target || targetPoint)) {
    const isSelfCall = (values.edgeStyle ?? "").toLowerCase().includes("sequence") &&
      getLifeline(sourceId, page) === getLifeline(targetId, page);
    points = resolvePoints(source, target, waypoints, sourcePoint, targetPoint, values, isSelfCall);
  } else if (waypoints.length < 2) {
    return null;
  }

  // An end that only touches a shape is attached to it, but the line stays where it was drawn.
  // A line with two loose ends stays loose.
  if (sourceId || targetId || !sourcePoint || !targetPoint) {
    if (!target && targetPoint && !targetId) targetId = findShapeAt(targetPoint, outlines);
    if (!source && sourcePoint && !sourceId) sourceId = findShapeAt(sourcePoint, outlines);
  }

  const edgeStyle = (values.edgeStyle ?? "").toLowerCase();
  const orthogonal = edgeStyle.includes("orthogonal") || edgeStyle.includes("elbow");
  const connector = create(ConnectorElement, {
    id: cell.getAttribute("id"), link: cell.getAttribute("link"), points,
    curved: values.curved === "1" || (!orthogonal && edgeStyle.includes("curved")),
    bezier: values.bezier === "1" && values.curved === "1",
    corner_radius: (values.rounded ?? "1") === "1" ? style.number("arcSize", 20) / 2 : 0,
    source_id: sourceId, target_id: targetId,
    start_arrow: readArrow(values, "start", style.stroke, "none"),
    end_arrow: readArrow(values, "end", style.stroke, "classic"),
    style: style.build(page, style.fill),
  });
  const labels = readLabels(cell, style, page, connector, orthogonal, outlines);
  return { points, elements: [...widen(connector, values.shape ?? "", values), ...labels] };
}

/** The label of the connector itself, and the ones that are cells of their own. */
function readLabels(
  cell: Element, style: CellStyle, page: Element, connector: ConnectorElement, orthogonal: boolean, outlines: Outlines,
): LabelElement[] {
  const { fontColor } = style;
  const place = (item: Element, itemStyle: CellStyle, end: LabelEnd) => buildLabelText(
    item, itemStyle, itemStyle.fontColor ?? fontColor, itemStyle.labelBackground,
    getLabelAnchor(item, connector.points, orthogonal, end),
  );
  const labels = [place(cell, style, getLabelEnd(cell, style.values.align))];
  for (const child of connector.id ? findAll(page, "mxCell") : []) {
    if (child.getAttribute("parent") !== connector.id || attribute(child, "vertex") !== "1") continue;
    if (!attribute(child, "style").includes("edgeLabel") && attribute(child, "connectable") !== "0") continue;
    const childStyle = new CellStyle(child);
    const { values } = childStyle;
    const end = getLabelEnd(child, values.align);
    const text = place(child, childStyle, end);
    if (!text) continue;
    if (text.type === "group") {
      labels.push(text);
      continue;
    }
    const { w, h } = text.label;
    if (end === "start") text.x += w / 2;
    if (end === "end") text.x -= w / 2;
    if (values.verticalAlign === "top" || values.verticalAlign === "bottom") text.y -= h / 2; // above the line
    const shape = end && outlines.get(end === "start" ? connector.source_id : connector.target_id);
    if (shape && !shape.line.length) {
      [text.x, text.y] = moveLabelOffShape(text.x, text.y, w, h, shape.area, end === "start");
    }
    labels.push(text);
  }
  return labels.filter((label) => label !== null);
}

/** The text of a cell, centered on a point. */
function buildLabelText(
  cell: Element, style: CellStyle, color: string | null, background: string | null, [x, y]: Point,
): LabelElement | null {
  const value = attribute(cell, "value");
  const paragraphs = value.trim() ? readText(value, color, style.text) : [];
  if (!paragraphs.length) return null;
  const [w, h] = estimateTextSize(paragraphs);
  const verticalAlign = (style.values.verticalAlign ?? "").toLowerCase();
  const label = formatLabel(create(Label, {
    paragraphs, w, h, word_wrap: false, background, inside: false,
    insets: ["Top", "Left", "Bottom", "Right"].map((side) => style.number(`spacing${side}`, 0)) as Insets,
    vertical_align: verticalAlign === "top" || verticalAlign === "bottom" ? verticalAlign : "middle",
  }), value, style);
  const insets = getMargins(style.values, (style.values.align ?? "").toLowerCase(), label.vertical_align);
  const area = create(Label, { ...label, w: 0, h: 0, insets, vertical: style.values.horizontal === "0" });
  const elements = placeHtml(area, value, style, color).map((text) => create(TextElement, { x, y, label: text }));
  if (elements.length) return elements.length === 1 ? elements[0] : create(GroupElement, { elements });
  return create(TextElement, { x: x - w / 2, y: y - h / 2, label });
}

/** Turns the edges of draw.io into connectors of the intermediate model, and their labels into texts. */
import { DEFAULT_ARROW_SIZE, FILL_PATTERNS, findNativeArrow } from "../data/lines";
import { lookup } from "../data/lookup";
import { styleNumber, type StyleValues } from "../data/shapes";
import { attribute, findChildren, findFirst } from "../dom";
import { anchorPoint, perimeterPoint, turnedBounds, type Outline } from "../geom/perimeter";
import { distance, flattenPath, labelPoint, slopeAt, type Point } from "../geom/polyline";
import { Rect } from "../geom/rect";
import {
  elbowBends, End, isometricBends, loopBends, messageBends, orthogonalBends, relationBends, segmentBends, tidy,
  waypointBends,
} from "../geom/routing";
import {
  Arrow, ConnectorElement, create, GroupElement, Label, TextElement, type Element as ModelElement,
} from "../model/model";
import { parseNumber } from "../numbers";
import { parseColor } from "./color";
import { findCell, findCellsIn, getParentPosition, readPosition } from "./geometry";
import { estimateSize, getLabelSide, getMargins, padLabel, shrinkToText } from "./labels";
import { CellStyle, isRough } from "./style";
import { formatLabel, placeHtml, readText } from "./text";
import { widen } from "./wide_connectors";

/** How far (px) a loose end may be from a shape and still be attached to it. */
const ATTACH_DISTANCE = 30;

/** Size of the smallest arrowheads that show their hatching, in line widths, and those with other fills or none. */
const HATCHED_SIZE = 12;
const NEVER_HATCHED = /^(er|many|open|sysml)/i;

type Outlines = Map<string | null, Outline>;
/** Cells of tables are a group. */
type LabelElement = TextElement | GroupElement;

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

/** Whether the end of a connector is a layer, or another connector that has no end itself. */
function isNotDrawn(id: string | null, page: Element): boolean {
  const cell = findCell(id, page);
  return cell !== null && cell.getAttribute("vertex") !== "1";
}

/** The lifeline of a sequence diagram that a bar belongs to, or the shape itself. */
function getLifeline(id: string | null, page: Element): string | null {
  const isLifeline = (key: string | null) =>
    (findCell(key, page)?.getAttribute("style") ?? "").includes("shape=umlLifeline");
  const parent = findCell(id, page)?.getAttribute("parent") ?? null;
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

/** Whether a cell in a connector is a label. Other cells with a size are shapes. */
export function isLabel(cell: Element): boolean {
  const geometry = findFirst(cell, "mxGeometry");
  const hasSize = readPosition(geometry, "width") > 0 && readPosition(geometry, "height") > 0;
  return !hasSize || attribute(cell, "style").includes("edgeLabel") || attribute(cell, "connectable") === "0";
}

/**
 * Where the label of a connector goes, which is just a point unless it is a cell with a size of its own.
 *
 * The origin is the position of the parent of the connector.
 */
function getLabelArea(cell: Element, points: Point[], origin: Point): Rect {
  const geometry = findFirst(cell, "mxGeometry");
  const offset = geometry && findChildren(geometry, "mxPoint", "offset")[0];
  let [x, y] = [readPosition(geometry, "x"), readPosition(geometry, "y")];
  const isLabelCell = attribute(cell, "vertex") === "1";
  if (!geometry || attribute(geometry, "relative") === "1") {
    [x, y] = labelPoint(points, x, y);
  } else if (isLabelCell) {
    [x, y] = [x + origin[0], y + origin[1]];
  } else {
    // draw.io ignores the position then
    [x, y] = [0, 1].map((axis) => {
      const values = points.map((point) => point[axis]);
      return (Math.min(...values) + Math.max(...values)) / 2;
    });
  }
  const [w, h] = isLabelCell ? [readPosition(geometry, "width"), readPosition(geometry, "height")] : [0, 0];
  return new Rect(x + readPosition(offset, "x"), y + readPosition(offset, "y"), Math.max(w, 0), Math.max(h, 0));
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
    if (shape.style.perimeter === "centerPerimeter") return shape.area.center;
    const [relX, relY] = [parseNumber(style[`${name}X`]), parseNumber(style[`${name}Y`])];
    if (relX === null || relY === null) return null;
    const [dx, dy] = [number(`${name}Dx`, 0), number(`${name}Dy`, 0)];
    return anchorPoint(shape, relX, relY, dx, dy, style[`${name}Perimeter`] !== "0");
  };
  const makeEnd = (shape: Outline | undefined, point: Point | null, name: "source" | "target"): End =>
    shape
      ? new End(shape.area, point, shape.style.portConstraint || style[`${name}PortConstraint`])
      : new End(null, point);
  const [start, stop] = [fixPoint(source, sourcePoint, "exit"), fixPoint(target, targetPoint, "entry")];
  const [from, to] = [makeEnd(source, start, "source"), makeEnd(target, stop, "target")];

  const edgeStyle = (style.noEdgeStyle ?? "0") === "0" ? (style.edgeStyle ?? "").toLowerCase() : "";
  let orthogonal = ["elbow", "orthogonal", "segment", "entityrelation", "sidetoside", "toptobottom"]
    .some((name) => edgeStyle.includes(name));
  // Connectors with orthogonalLoop=1 and a fixed end take the usual way
  const isLoop =
    source !== undefined && source === target && waypoints.length < 2 &&
    ((!start && !stop) || style.orthogonalLoop !== "1");
  const waypoint = waypoints[0] ?? null;
  let bends = waypoints;
  if (isLoop || edgeStyle.includes("loop")) {
    if (!start || !stop) {
      bends = source ? loopBends(source.area, waypoint, style.direction ?? "west", number("segment", 10)) : [];
    }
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
  } else if (edgeStyle.includes("entityrelation")) {
    bends = relationBends(from, to, number("segment", 30));
  } else if (orthogonal && waypoint) {
    bends = waypointBends(from, to, waypoints);
  } else if (edgeStyle.includes("segment")) {
    bends = segmentBends(from, to);
  } else if (orthogonal) {
    let buffers: [number, number] = [getJettySize(style, "source", "start"), getJettySize(style, "target", "end")];
    if (source === target) buffers = [Math.max(...buffers), Math.max(...buffers)];
    const turn = (end: End, shape: Outline | undefined) =>
      shape ? new End(turnedBounds(shape), end.point, end.allowed) : end;
    bends = orthogonalBends(turn(from, source), turn(to, target), buffers);
  }
  if (style.orthogonal !== undefined && !edgeStyle.includes("isometric")) orthogonal = style.orthogonal !== "0";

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
  // draw.io does not draw a line without an end, even if it has bends
  if (!source && (!sourcePoint || isNotDrawn(sourceId, page))) return null;
  if (!target && (!targetPoint || isNotDrawn(targetId, page))) return null;
  const isSelfCall = (values.edgeStyle ?? "").toLowerCase().includes("sequence") &&
    getLifeline(sourceId, page) === getLifeline(targetId, page);
  const points = resolvePoints(source, target, waypoints, sourcePoint, targetPoint, values, isSelfCall);

  // An end that only touches a shape is attached to it, but the line stays where it was drawn.
  // A line with two loose ends stays loose.
  if (sourceId || targetId || !sourcePoint || !targetPoint) {
    if (!target && targetPoint && !targetId) targetId = findShapeAt(targetPoint, outlines);
    if (!source && sourcePoint && !sourceId) sourceId = findShapeAt(sourcePoint, outlines);
  }

  const edgeStyle = (values.edgeStyle ?? "").toLowerCase();
  const orthogonal = edgeStyle.includes("orthogonal") || edgeStyle.includes("elbow");
  // draw.io ignores it for these two
  const bezier = values.bezier === "1" && !["flexarrow", "link"].includes((values.shape ?? "").toLowerCase());
  const connector = create(ConnectorElement, {
    id: cell.getAttribute("id"), link: cell.getAttribute("link"), points,
    curved: bezier || values.curved === "1" || (!orthogonal && edgeStyle.includes("curved")),
    bezier,
    corner_radius: (values.rounded ?? "1") === "1" ? style.number("arcSize", 20) / 2 : 0,
    source_id: sourceId, target_id: targetId,
    start_arrow: readArrow(values, "start", style.stroke, "none"),
    end_arrow: readArrow(values, "end", style.stroke, "classic"),
    style: style.build(page),
  });
  const { fill, stroke } = style.opacity;
  if (fill !== stroke) {
    const colorAlpha = stroke ? connector.style.stroke_opacity / stroke : 1;
    for (const arrow of [connector.start_arrow, connector.end_arrow]) if (arrow) arrow.fill_opacity = fill * colorAlpha;
  }
  hatchArrows(connector, values);
  const labels = readLabels(cell, style, page, connector);
  return { points, elements: [...widen(connector, values.shape ?? "", values), ...labels] };
}

/**
 * Give arrowheads the hatching of draw.io, or make them hollow if they are too small for it.
 *
 * Those that follow a shape together with their line stay as they are, because PowerPoint has no hatched ones.
 */
function hatchArrows(connector: ConnectorElement, values: StyleValues): void {
  const { start_arrow, end_arrow, source_id, target_id, style } = connector;
  const name = values.fillStyle || "auto";
  const isKnown = name !== "hachure" && lookup(FILL_PATTERNS, name) !== undefined;
  if (name === "solid" || (!isRough(values) && !isKnown)) return;
  const width = style.stroke_width;
  for (const arrow of [start_arrow, end_arrow]) {
    if (!arrow?.filled || NEVER_HATCHED.test(arrow.type)) continue;
    if ((source_id || target_id) && findNativeArrow(arrow, width)) continue;
    if ((arrow.size ?? DEFAULT_ARROW_SIZE) < HATCHED_SIZE * Math.max(width, 1)) arrow.filled = false;
    else arrow.pattern = name === "cross-hatch" ? "cross-hatch" : "hachure";
  }
}

/** The label of the connector itself, and the ones that are cells of their own. */
function readLabels(cell: Element, style: CellStyle, page: Element, connector: ConnectorElement): LabelElement[] {
  const origin = getParentPosition(cell.getAttribute("parent"), page);
  const cells = connector.id === null || connector.id === "" ? [] : findCellsIn(connector.id, page)
    .filter((child) => attribute(child, "vertex") === "1" && isLabel(child));
  return [cell, ...cells]
    .map((item) => buildLabelText(item, style.fontColor, connector, origin))
    .filter((label) => label !== null);
}

/** The text of a cell. Without a size, the area is a point that the text is next to or around. */
function buildLabelText(
  cell: Element, defaultColor: string | null, connector: ConnectorElement, origin: Point,
): LabelElement | null {
  const style = new CellStyle(cell);
  const { values } = style;
  const value = attribute(cell, "value");
  const color = style.fontColor ?? defaultColor;
  const paragraphs = value.trim() ? readText(value, color, style.text) : [];
  if (!paragraphs.length) return null;
  const [align, verticalAlign] = [values.align, values.verticalAlign].map((name) => (name ?? "").toLowerCase());
  const [sideX, sideY] = getLabelSide(values, false);
  const { x, y, w, h } = getLabelArea(cell, connector.points, origin);
  const label = create(Label, {
    paragraphs, x: sideX * w, y: sideY * h, w, h, inside: false, word_wrap: w > 0 && style.wordWrap,
    background: style.labelBackground, vertical: values.horizontal === "0",
    vertical_align: verticalAlign === "top" || verticalAlign === "bottom" ? verticalAlign : "middle",
  });
  label.insets = getMargins(values, align, label.vertical_align);
  const formatted = formatLabel(label, value, style);
  let texts = placeHtml(formatted, value, style, color);
  if (!texts.length) {
    formatted.vertical = false;
    texts = [padLabel(shrinkToText(formatted, align, estimateSize(formatted.paragraphs)), values)];
  }
  // Labels turn around the center of their area. Only those that are cells of their own can be turned.
  let rotation = attribute(cell, "vertex") === "1" ? styleNumber(values, "rotation", 0) : 0;
  if (values.labelAutoRotate === "1") {
    rotation = slopeAt(flattenPath(connector.points, connector.curved, connector.bezier, 0), [x + w / 2, y + h / 2]);
  }
  const [centerX, centerY] = rotation ? [w / 2, h / 2] : [0, 0];
  const elements = texts.map((text) => create(TextElement, {
    x: x + centerX, y: y + centerY, rotation, label: create(Label, { ...text, x: text.x - centerX, y: text.y - centerY }),
  }));
  return elements.length === 1 ? elements[0] : create(GroupElement, { elements });
}

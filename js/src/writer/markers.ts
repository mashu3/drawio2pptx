/** Adds arrowheads that PowerPoint does not have for lines. They are drawn as shapes. */
import { mapPoints, placeMarker, type Marker } from "../geom/arrowheads";
import type { Point } from "../geom/polyline";
import { pxToEmu } from "../geom/units";
import { create, SHAPE_STROKE, Style, VectorPart, type Arrow } from "../model/model";
import type { Slide } from "./slide";
import { emptyText } from "./text";
import { writeVectorPart } from "./vector_shape";
import { shadowNode } from "./xml";

/** Draw an arrowhead at the end of a line with the given direction (a vector of length 1). */
export function addMarker(
  slide: Slide, name: string, arrow: Arrow, marker: Marker, tip: Point, direction: Point, style: Style,
): void {
  const paths = placeMarker(marker, tip, direction);
  const [xs, ys]: [number[], number[]] = [[], []];
  for (const [commands] of paths) {
    mapPoints(commands, (point) => {
      xs.push(point[0]);
      ys.push(point[1]);
      return point;
    });
  }
  const [left, top] = [Math.min(...xs), Math.min(...ys)];
  const [w, h] = [Math.max(...xs) - left, Math.max(...ys) - top];
  const frame = { x: pxToEmu(left), y: pxToEmu(top), w: pxToEmu(w), h: pxToEmu(h) };

  const { stroke, stroke_width, stroke_opacity } = style;
  const painted = create(Style, {
    fill: arrow.fill ?? stroke, fill_pattern: arrow.pattern, stroke: arrow.stroke ?? stroke,
    fill_opacity: arrow.fill_opacity ?? stroke_opacity, stroke_opacity,
  });
  const add = () => paths.forEach(([commands, fill], index) => {
    const moved = mapPoints(commands, (point) => [point[0] - left, point[1] - top]);
    const part = create(VectorPart, { commands: moved, fill, stroke: SHAPE_STROKE, stroke_width });
    const properties = [...writeVectorPart(part, painted, frame.w, frame.h), shadowNode(null)];
    slide.addShape(paths.length > 1 ? `${name}:${index}` : name, frame, null, properties, emptyText());
  });
  if (paths.length > 1) slide.addGroup(name, frame, add);
  else add();
}

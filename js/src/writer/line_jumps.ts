/** Draws the places where a connector jumps over others. */
import { distance, distanceToSegment, pathSegments, type Point } from "../geom/polyline";
import type { LineJumps } from "../model/model";

/** How much higher than wide the control points of an arc are. */
const ARC_HEIGHT = 1.3;

/** The points of a path together with its jumps, and which ones are jumps. */
function addJumps(points: Point[], jumps: Point[]): [point: Point, isJump: boolean][] {
  const result: [Point, boolean][] = [[points[0], false]];
  const bySegment = points.slice(1).map((): Point[] => []);
  let current = 0;
  for (const jump of jumps) {
    // They are in the order of the path
    const away = (index: number) => distanceToSegment(jump, points[index], points[index + 1], true);
    for (let index = current + 1; index < bySegment.length; index++) if (away(index) < away(current)) current = index;
    bySegment[current].push(jump);
  }
  for (const [index, found] of bySegment.entries()) {
    result.push(...found.map((jump): [Point, boolean] => [jump, true]), [points[index + 1], false]);
  }
  return result;
}

/** Jumps are above lines and on the right of vertical ones, whatever the direction of the line is. */
function isUpsideDown(x: number, y: number): boolean {
  [x, y] = [Math.floor(x + 0.5), Math.floor(y + 0.5)];
  return x < 0 || (x === 0 && y <= 0);
}

/**
 * The paths of a line with jumps. A gap starts a new one.
 *
 * Each has its start, and then the lines, quadratic and cubic curves that follow, with their control points and end.
 */
export function jumpPaths(points: Point[], jumps: LineJumps, cornerRadius: number): Point[][][] {
  const { size, kind } = jumps;
  const routed = addJumps(points, jumps.points);
  let corner = points[0];
  const paths: Point[][][] = [[[corner]]];
  let part = [corner]; // Of the line since the last jump
  for (const [index, [point, isJump]] of routed.entries()) {
    if (!index) continue;
    const length = distance(corner, point);
    if (!isJump || length <= size || distance(point, routed[index + 1][0]) <= size) {
      part.push(point); // There is no room for a jump
      corner = point;
      continue;
    }
    const [dx, dy] = [0, 1].map((axis) => ((point[axis] - corner[axis]) * size) / length);
    const [start, end]: Point[] = [[point[0] - dx, point[1] - dy], [point[0] + dx, point[1] + dy]];
    paths[paths.length - 1].push(...pathSegments([...part, start], false, false, cornerRadius));
    part = [end];
    const side = (isUpsideDown(dx, dy) ? -1 : 1) * (kind === "arc" ? ARC_HEIGHT : 1);
    const up: Point = [dy * side, -dx * side];
    const tops = [start, end].map(([x, y]): Point => [x + up[0], y + up[1]]);
    if (kind === "arc") paths[paths.length - 1].push([...tops, end]);
    else if (kind === "sharp") paths[paths.length - 1].push([tops[0]], [tops[1]], [end]);
    else {
      if (kind === "line") {
        paths.push(...[start, end].map(([x, y], number): Point[][] => [[[x - up[0], y - up[1]]], [tops[number]]]));
      }
      paths.push([[end]]);
    }
  }
  paths[paths.length - 1].push(...pathSegments(part, false, false, cornerRadius));
  return paths;
}

/**
 * Fill rule conversion.
 *
 * draw.io fills every area an outline winds around ("nonzero"), PowerPoint leaves areas empty
 * that are covered twice ("even-odd"). Paths where this matters are split into several paths,
 * which together cover the same area in PowerPoint.
 */
import { sum, type Point } from "../geom/polyline";
import type { Command } from "../model/model";

const CURVE_STEPS = 8;
const SCAN_LINES = 64;

/** Convert path commands to polygons, one for each outline with at least the given number of points. */
export function flatten(commands: Command[], shortest = 3): Point[][] {
  const outlines: Point[][] = [];
  for (const [op, ...values] of commands) {
    const outline = outlines[outlines.length - 1];
    if (op === "M") {
      outlines.push([[values[0]!, values[1]!]]);
    } else if (op === "L" && outline) {
      outline.push([values[0]!, values[1]!]);
    } else if (op === "C" && outline) {
      const [x0, y0] = outline[outline.length - 1];
      const [x1, y1, x2, y2, x3, y3] = values as number[];
      for (let step = 1; step <= CURVE_STEPS; step++) {
        const t = step / CURVE_STEPS;
        const [a, b, c, d] = [(1 - t) ** 3, 3 * t * (1 - t) ** 2, 3 * t * t * (1 - t), t ** 3];
        outline.push([a * x0 + b * x1 + c * x2 + d * x3, a * y0 + b * y1 + c * y2 + d * y3]);
      }
    }
  }
  return outlines.filter((outline) => outline.length >= shortest);
}

export function edgesOf(outline: Point[]): [Point, Point][] {
  return outline.map((point, index) => [point, outline[(index + 1) % outline.length]]);
}

/** Return true if a visible area has an even, nonzero winding number. */
function isWoundTwice(outlines: Point[][]): boolean {
  let [left, right, top, bottom] = [Infinity, -Infinity, Infinity, -Infinity];
  for (const [x, y] of outlines.flat()) {
    [left, right, top, bottom] = [Math.min(left, x), Math.max(right, x), Math.min(top, y), Math.max(bottom, y)];
  }
  const height = bottom - top;
  if (!height) return false;
  const tolerance = Math.max(right - left, height) / 100;
  const crossings = Array.from({ length: SCAN_LINES }, (): [x: number, sign: number][] => []);
  for (const [[x1, y1], [x2, y2]] of outlines.flatMap(edgesOf)) {
    if (y1 === y2) continue;
    const [start, end] = [((y1 - top) / height) * SCAN_LINES - 0.5, ((y2 - top) / height) * SCAN_LINES - 0.5];
    const [low, high] = [Math.min(start, end), Math.max(start, end)];
    for (let row = Math.max(0, Math.ceil(low)); row < Math.min(SCAN_LINES, high); row++) {
      const y = top + ((row + 0.5) * height) / SCAN_LINES;
      crossings[row].push([x1 + ((y - y1) * (x2 - x1)) / (y2 - y1), y2 > y1 ? 1 : -1]);
    }
  }
  for (const row of crossings) {
    row.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
    let winding = 0;
    for (let index = 0; index < row.length - 1; index++) {
      winding += row[index][1];
      if (winding && winding % 2 === 0 && row[index + 1][0] - row[index][0] > tolerance) return true;
    }
  }
  return false;
}

/** Return the positions on a-b and c-d where the two segments cross. */
function findIntersection(a: Point, b: Point, c: Point, d: Point): [number, number] | null {
  const [rx, ry, sx, sy] = [b[0] - a[0], b[1] - a[1], d[0] - c[0], d[1] - c[1]];
  const denominator = rx * sy - ry * sx;
  if (!denominator) return null;
  const t = ((c[0] - a[0]) * sy - (c[1] - a[1]) * sx) / denominator;
  const u = ((c[0] - a[0]) * ry - (c[1] - a[1]) * rx) / denominator;
  return t >= 0 && t <= 1 && u >= 0 && u <= 1 ? [t, u] : null;
}

/** Cut a polygon at the points where it crosses itself. */
function simpleLoops(outline: Point[]): Point[][] {
  const edges = edgesOf(outline);
  const cuts = edges.map((): [position: number, point: Point][] => []);
  for (const [i, [a, b]] of edges.entries()) {
    const [left, right] = [Math.min(a[0], b[0]), Math.max(a[0], b[0])];
    for (let j = i + 2; j < edges.length; j++) {
      const [c, d] = edges[j];
      if (Math.max(c[0], d[0]) < left || Math.min(c[0], d[0]) > right || (i === 0 && j === edges.length - 1)) continue;
      const hit = findIntersection(a, b, c, d);
      if (hit) {
        const point: Point = [a[0] + hit[0] * (b[0] - a[0]), a[1] + hit[0] * (b[1] - a[1])];
        cuts[i].push([hit[0], point]);
        cuts[j].push([hit[1], point]);
      }
    }
  }
  const keyOf = ([x, y]: Point) => `${Math.round(x * 1e6)} ${Math.round(y * 1e6)}`;
  const loops: Point[][] = [];
  const trail: Point[] = [];
  const seen = new Map<string, number>();
  for (const [i, [a]] of edges.entries()) {
    cuts[i].sort((p, q) => p[0] - q[0] || p[1][0] - q[1][0] || p[1][1] - q[1][1]);
    for (const point of [a, ...cuts[i].map(([, cut]) => cut)]) {
      const start = seen.get(keyOf(point));
      if (start === undefined) {
        seen.set(keyOf(point), trail.length);
        trail.push(point);
      } else {
        loops.push(trail.slice(start));
        for (const passed of trail.splice(start + 1)) seen.delete(keyOf(passed));
      }
    }
  }
  loops.push(trail);
  return loops.filter((loop) => loop.length > 2 && areaOf(loop));
}

function areaOf(loop: Point[]): number {
  return sum(edgesOf(loop).map(([[x1, y1], [x2, y2]]) => x1 * y2 - x2 * y1)) / 2;
}

/** Where the edges of a loop are at a height. */
function crossingsAt(loop: Point[], y: number): number[] {
  return edgesOf(loop)
    .filter(([[, y1], [, y2]]) => y1 > y !== y2 > y)
    .map(([[x1, y1], [x2, y2]]) => x1 + ((y - y1) * (x2 - x1)) / (y2 - y1));
}

function isInside(loop: Point[], [x, y]: Point): boolean {
  return crossingsAt(loop, y).filter((crossing) => x < crossing).length % 2 === 1;
}

/** The middle of the widest gap between numbers. The last one counts if several are as wide. */
function middleOfWidest(gaps: [number, number][]): number {
  const [a, b] = gaps.reduce((widest, gap) => {
    const difference = gap[1] - gap[0] - (widest[1] - widest[0]);
    return difference > 0 || (difference === 0 && gap[0] + gap[1] > widest[0] + widest[1]) ? gap : widest;
  });
  return (a + b) / 2;
}

/** Return a point inside the loop, in the middle of its widest part at half height. */
function innerPoint(loop: Point[]): Point {
  const ys = [...new Set(loop.map(([, y]) => y))].sort((a, b) => a - b);
  const y = middleOfWidest(ys.slice(1).map((next, index) => [ys[index], next]));
  const xs = crossingsAt(loop, y).sort((a, b) => a - b);
  const spans = Array.from({ length: Math.floor(xs.length / 2) }, (_, i): [number, number] => [xs[2 * i], xs[2 * i + 1]]);
  return [middleOfWidest(spans), y];
}

/** Return paths that, filled with the even-odd rule, cover the nonzero area of the commands. */
export function splitForEvenOdd(commands: Command[]): Command[][] {
  const outlines = flatten(commands);
  if (!outlines.length || !isWoundTwice(outlines)) return [commands];
  // Loops of the same size keep their order
  const sizeOf = (loop: Point[]) => Math.round(Math.abs(areaOf(loop)) * 1e6);
  const loops = outlines.flatMap(simpleLoops).sort((a, b) => sizeOf(b) - sizeOf(a));
  // A loop in the opposite direction cuts a hole into the loop that surrounds it best.
  const groups: Point[][][] = [];
  for (const loop of loops) {
    const point = innerPoint(loop);
    const candidates = [...groups].reverse().filter(
      (group) =>
        areaOf(group[0]) * areaOf(loop) < 0 && group.filter((member) => isInside(member, point)).length === 1,
    );
    if (candidates.length) {
      const scores = candidates.map((group) => loop.filter((p) => isInside(group[0], p)).length);
      candidates[scores.indexOf(Math.max(...scores))].push(loop);
    } else {
      groups.push([loop]);
    }
  }
  return groups.map((group) =>
    group.flatMap((loop): Command[] => [
      ["M", ...loop[0]], ...loop.slice(1).map((p): Command => ["L", ...p]), ["Z"],
    ]),
  );
}

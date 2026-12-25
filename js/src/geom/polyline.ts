/** Positions along the path of a connector. */

export type Point = [x: number, y: number];

export function distance(a: Point, b: Point): number {
  return Math.hypot(a[0] - b[0], a[1] - b[1]);
}

export function sum(values: number[]): number {
  return values.reduce((total, value) => total + value, 0);
}

function segmentLengths(points: Point[]): number[] {
  return points.slice(1).map((end, index) => distance(points[index], end));
}

/** Return the point at a fraction (0 to 1) of the length of a path, and the vector of the segment it is on. */
export function pointAlong(points: Point[], fraction: number): [point: Point, vector: Point] {
  const lengths = segmentLengths(points);
  let remaining = sum(lengths) * Math.min(Math.max(fraction, 0), 1);
  for (const [index, length] of lengths.entries()) {
    const [start, end] = [points[index], points[index + 1]];
    if (length >= remaining) {
      const t = remaining / Math.max(length, 1e-6);
      const vector: Point = [end[0] - start[0], end[1] - start[1]];
      return [[start[0] + vector[0] * t, start[1] + vector[1] * t], vector];
    }
    remaining -= length;
  }
  const [start, end] = points.slice(-2);
  return [end, [end[0] - start[0], end[1] - start[1]]];
}

/** The direction in which draw.io moves a label away from a segment. */
export function labelNormal([dx, dy]: Point, orthogonal: boolean): Point {
  const length = Math.hypot(dx, dy);
  if (length <= 1e-6) return [0, 1];
  if (!orthogonal) return [-dy / length, dx / length];
  if (Math.abs(dx) >= Math.abs(dy)) return dx >= 0 ? [0, -1] : [0, 1];
  return dy >= 0 ? [1, 0] : [-1, 0];
}

/** The point halfway along a path. draw.io rounds its distance from the start to whole pixels. */
export function middleOf(points: Point[]): Point {
  const length = sum(segmentLengths(points));
  return length ? pointAlong(points, Math.floor(length / 2 + 0.5) / length)[0] : points[0];
}

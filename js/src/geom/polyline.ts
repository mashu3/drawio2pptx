/** Positions along the path of a connector. */

export type Point = [x: number, y: number];

export function distance(a: Point, b: Point): number {
  return Math.hypot(a[0] - b[0], a[1] - b[1]);
}

/** The distance of a point from a segment or, if it is not clamped, from the whole line. */
export function distanceToSegment(point: Point, start: Point, end: Point, clamp: boolean): number {
  const [dx, dy] = [end[0] - start[0], end[1] - start[1]];
  const lengthSquared = dx * dx + dy * dy;
  if (lengthSquared <= 1e-9) return clamp ? distance(point, start) : 0;
  let t = ((point[0] - start[0]) * dx + (point[1] - start[1]) * dy) / lengthSquared;
  if (clamp) t = Math.min(Math.max(t, 0), 1);
  return distance(point, [start[0] + t * dx, start[1] + t * dy]);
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

/**
 * Where the label of a connector is, as draw.io calculates it.
 *
 * The position is the one along the path: -1 is its start, 0 the middle and 1 its end. The offset is the distance
 * from the path. It is above lines that run to the right.
 */
export function labelPoint(points: Point[], position: number, offset: number): Point {
  const lengths = segmentLengths(points);
  const along = Math.floor((position / 2 + 0.5) * sum(lengths) + 0.5);
  let [index, before] = [0, 0];
  while (index < lengths.length - 1 && along >= Math.floor(before + lengths[index] + 0.5)) before += lengths[index++];
  const [start, end, length] = [points[index], points[index + 1], lengths[index]];
  if (!length) return start;
  const [dx, dy] = [(end[0] - start[0]) / length, (end[1] - start[1]) / length];
  return [start[0] + dx * (along - before) + dy * offset, start[1] + dy * (along - before) - dx * offset];
}

/** The point halfway along a path. draw.io rounds its distance from the start to whole pixels. */
export function middleOf(points: Point[]): Point {
  const length = sum(segmentLengths(points));
  return length ? pointAlong(points, Math.floor(length / 2 + 0.5) / length)[0] : points[0];
}

/** Steps that a curve is divided into where only straight lines can be used. */
const CURVE_STEPS = 16;

function between(a: Point, b: Point, part: number): Point {
  return [a[0] + (b[0] - a[0]) * part, a[1] + (b[1] - a[1]) * part];
}

/**
 * The lines, quadratic and cubic curves that follow each other from the first point on.
 *
 * Each one has its control points and its end. A curve passes the middle of each segment, as in draw.io.
 */
export function pathSegments(points: Point[], curved: boolean, bezier: boolean, cornerRadius: number): Point[][] {
  const last = points[points.length - 1];
  const result: Point[][] = [];
  if (bezier && points.length > 2 && points.length % 3 === 1) {
    for (let index = 1; index < points.length; index += 3) result.push(points.slice(index, index + 3));
    return result;
  }
  if (curved || bezier) {
    for (let index = 1; index < points.length - 2; index++) {
      result.push([points[index], between(points[index], points[index + 1], 0.5)]);
    }
    return [...result, points.length > 2 ? points.slice(-2) : [last]];
  }
  let previous = points[0];
  for (let index = 1; index < points.length - 1; index++) {
    const [corner, following] = [points[index], points[index + 1]];
    const [before, after] = [distance(previous, corner), distance(corner, following)];
    if (cornerRadius <= 0 || !before || !after) {
      result.push([corner]);
      previous = corner;
      continue;
    }
    const end = between(corner, following, Math.min(cornerRadius / after, 0.5));
    result.push([between(corner, previous, Math.min(cornerRadius / before, 0.5))], [corner, end]);
    previous = end;
  }
  return [...result, [last]];
}

/** The path of a connector as straight lines. */
export function flattenPath(points: Point[], curved: boolean, bezier: boolean, cornerRadius: number): Point[] {
  const result = [points[0]];
  for (const segment of pathSegments(points, curved, bezier, cornerRadius)) {
    if (segment.length === 1) {
      result.push(segment[0]);
      continue;
    }
    const hull = [result[result.length - 1], ...segment];
    for (let step = 1; step <= CURVE_STEPS; step++) {
      let level = hull;
      while (level.length > 1) level = level.slice(1).map((end, index) => between(level[index], end, step / CURVE_STEPS));
      result.push(level[0]);
    }
  }
  return result;
}

/** The direction of a path where it is closest to a position, in degrees, so that text along it stands upright. */
export function slopeAt(points: Point[], position: Point): number {
  const distances = points.slice(1).map((end, index) => distanceToSegment(position, points[index], end, true));
  const index = distances.indexOf(Math.min(...distances));
  const [[x1, y1], [x2, y2]] = points.slice(index, index + 2);
  const angle = ((Math.atan2(y2 - y1, x2 - x1) * 180) / Math.PI + 360) % 360;
  return angle > 90 && angle < 270 ? angle - 180 : angle;
}

/** Shorten a path at its start. Something of its last segment always remains. */
export function cutStart(points: Point[], by: number): Point[] {
  const result = [...points];
  while (by > 1e-6) {
    const length = distance(result[0], result[1]);
    if (result.length > 2 && length <= by) {
      by -= length;
      result.shift();
      continue;
    }
    if (length > 1e-6) result[0] = between(result[0], result[1], Math.min(by / length, 0.9));
    break;
  }
  return result;
}

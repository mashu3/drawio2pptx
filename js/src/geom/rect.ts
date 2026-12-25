import type { Point } from "./polyline";

/** Bounds of a shape (px). */
export class Rect {
  constructor(readonly x: number, readonly y: number, readonly w: number, readonly h: number) {}

  get right(): number {
    return this.x + this.w;
  }

  get bottom(): number {
    return this.y + this.h;
  }

  get center(): Point {
    return [this.x + this.w / 2, this.y + this.h / 2];
  }

  grow(by: number): Rect {
    return new Rect(this.x - by, this.y - by, this.w + 2 * by, this.h + 2 * by);
  }

  contains(x: number, y: number): boolean {
    return this.x <= x && x <= this.right && this.y <= y && y <= this.bottom;
  }
}

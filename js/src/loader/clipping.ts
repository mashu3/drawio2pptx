/** Cuts images as the clipPath of draw.io says. It has the form of a CSS clip-path, with all lengths in percent. */
import { cornerRadius, type StyleValues } from "../data/shapes";
import type { Point } from "../geom/polyline";
import type { Command, Insets, Picture } from "../model/model";
import { arc } from "./frames";

const NUMBER = /^\s*([-+]?(?:\d+\.?\d*|\.\d+))/;

function drawEllipse(x: number, y: number, rx: number, ry: number): Command[] {
  return [["M", x - rx, y], ...[180, 270, 0, 90].map((angle) => arc(x, y, rx, ry, angle, angle + 90)), ["Z"]];
}

function drawRoundBox(w: number, h: number, rx: number, ry: number): Command[] {
  return [
    ["M", 0, ry], arc(rx, ry, rx, ry, 180, 270), ["L", w - rx, 0], arc(w - rx, ry, rx, ry, 270, 360),
    ["L", w, h - ry], arc(w - rx, h - ry, rx, ry, 0, 90), ["L", rx, h], arc(rx, h - ry, rx, ry, 90, 180), ["Z"],
  ];
}

/**
 * Set which part of an image is visible, and its outline. draw.io makes this part as large as the shape.
 *
 * With isRound, rounded=1 makes the corners round.
 */
export function clipPicture(picture: Picture, style: StyleValues, isRound: boolean): void {
  const { w, h } = picture;
  let text = style.clipPath ?? "none";
  if (text === "none") text = "";
  const radius = isRound && style.rounded === "1" ? cornerRadius(style, w, h) : 0;
  if (radius > 0) {
    const share = ` round ${(100 * radius) / Math.min(w, h)}%`;
    if (!text) text = `inset(0% 0% 0% 0%${share})`;
    else if (text.startsWith("inset") && !text.includes("round")) text = text.replace(")", `${share})`);
  }
  const match = /\(([^)]+)\)/.exec(text);
  if (!match || w <= 0 || h <= 0) return;
  const words = match[1].split(/[ ,]+/);
  const valueAt = (index: number): number => {
    const word = words[Math.min(index, words.length - 1)];
    const number = NUMBER.exec(word);
    if (number) return Math.max(0, Math.min(1, Number(number[1]) / 100));
    return word === "center" ? 0.5 : word === "top" || word === "left" ? 0 : 1;
  };

  // The visible part, as shares of the image
  const kind = ["polygon", "circle", "ellipse", "inset"].find((name) => text.startsWith(name));
  const points: Point[] = [];
  let [x, y, width, height] = [0, 0, 0, 0];
  if (kind === "polygon") {
    for (let index = 0; index + 1 < words.length; index += 2) points.push([valueAt(index), valueAt(index + 1)]);
    if (!points.length) return;
    const [xs, ys] = [points.map((point) => point[0]), points.map((point) => point[1])];
    [x, y] = [Math.min(...xs), Math.min(...ys)];
    [width, height] = [Math.max(...xs) - x, Math.max(...ys) - y];
  } else if (kind === "circle" || kind === "ellipse") {
    const next = kind === "circle" ? 0 : 1; // An ellipse has two radii
    const [rx, ry] = [valueAt(0), valueAt(next)];
    [x, y, width, height] = [valueAt(2 + next) - rx, valueAt(3 + next) - ry, 2 * rx, 2 * ry];
  } else if (kind === "inset") {
    [x, y] = [valueAt(3), valueAt(0)];
    [width, height] = [1 - valueAt(1) - x, 1 - y - valueAt(2)];
  }
  if (width < 0.001 || height < 0.001) return;
  picture.crop = [x, y, 1 - x - width, 1 - y - height].map((share) => (Math.abs(share) < 1e-9 ? 0 : share)) as Insets;
  if (kind === "polygon") {
    const path = points.map(([px, py], index): Command =>
      [index ? "L" : "M", ((px - x) / width) * w, ((py - y) / height) * h]);
    picture.clip = [...path, ["Z"]];
  } else if (kind === "inset") {
    const share = words.length > 5 && words[4] === "round" ? valueAt(5) : 0;
    const [rx, ry] = [Math.min(share / width, 0.5) * w, Math.min(share / height, 0.5) * h];
    if (share > 0) picture.clip = drawRoundBox(w, h, rx, ry);
  } else {
    picture.clip = drawEllipse(w / 2, h / 2, w / 2, h / 2);
  }
}

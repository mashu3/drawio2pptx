/** Puts shapes that contain others into groups, so that they move together in PowerPoint as in draw.io. */
import { create, GroupElement, type Element as ModelElement } from "../model/model";

type Item = [cell: Element, elements: ModelElement[]];

/**
 * Return the elements of a page, with a group for every shape that has contents.
 *
 * PowerPoint has no tables in groups, so tables and what is in them are in front of the group of their container.
 * The items are the cells that are drawn, from back to front, and what is drawn for them.
 */
export function groupElements(items: Item[], cells: Element[]): ModelElement[] {
  const parents = new Map(cells.map((cell) => [cell.getAttribute("id"), cell.getAttribute("parent")]));
  const shapes = new Set(
    items.filter(([, elements]) => elements[0].type === "shape").map(([cell]) => cell.getAttribute("id")),
  );
  shapes.delete(null);
  const tables = new Set(
    items.filter(([, elements]) => elements[0].type === "table").map(([cell]) => cell.getAttribute("id")),
  );
  const contents = new Map<string | null, Item[]>();
  for (const item of items) {
    let container = item[1][0].type === "table" ? null : item[0].getAttribute("parent");
    const seen = new Set<string>();
    while (container !== null && !shapes.has(container)) {
      if (seen.has(container)) { // Layers in each other
        container = null;
        break;
      }
      seen.add(container);
      container = tables.has(container) ? null : parents.get(container) ?? null;
    }
    if (!contents.has(container)) contents.set(container, []);
    contents.get(container)!.push(item);
  }

  const build = (container: string | null): ModelElement[] => {
    const content = contents.get(container) ?? [];
    contents.delete(container);
    return content.flatMap(([cell, elements]) => {
      const id = cell.getAttribute("id");
      const inner = shapes.has(id) ? build(id) : [];
      return inner.length ? [create(GroupElement, { id, elements: [...elements, ...inner] })] : elements;
    });
  };
  return build(null);
}

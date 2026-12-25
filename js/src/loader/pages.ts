/** Reads .drawio and .xml files and returns their pages as XML. */
import { attribute, findAll, findChildren, findFirst, parseXml, unescapeHtml } from "../dom";
import type { ConversionLogger } from "../logger";
import { decodeBase64, inflate } from "../stencil/library";
import { fillInPlaceholders } from "./placeholders";

/**
 * Copy id, label, link and tooltip to the cell of shapes with a link, tooltip or custom data.
 * draw.io stores these as <UserObject id="…" label="…"><mxCell …/></UserObject>.
 */
function unwrapObjects(page: Element): void {
  for (const wrapper of [...findAll(page, "UserObject"), ...findAll(page, "object")]) {
    const cell = findChildren(wrapper, "mxCell")[0];
    if (!cell) continue;
    cell.setAttribute("id", attribute(wrapper, "id"));
    cell.setAttribute("value", attribute(wrapper, "label"));
    for (const key of ["link", "tooltip"]) {
      if (attribute(wrapper, key)) cell.setAttribute(key, attribute(wrapper, key));
    }
  }
}

/** Remove hidden layers and shapes, their contents, and the connectors attached to them. */
function removeHiddenCells(page: Element): void {
  const cells = findAll(page, "mxCell");
  const hidden = new Set(cells.filter((cell) => attribute(cell, "visible") === "0").map((cell) => cell.getAttribute("id")));
  hidden.delete(null);
  let before = -1;
  while (hidden.size > before) {
    before = hidden.size;
    for (const cell of cells) {
      const id = cell.getAttribute("id");
      const needed = ["parent", "source", "target"].map((name) => cell.getAttribute(name));
      if (id !== null && needed.some((other) => other !== null && hidden.has(other))) hidden.add(id);
    }
  }
  for (const cell of cells) if (hidden.has(cell.getAttribute("id"))) cell.remove();
}

/** Remove what is inside collapsed containers. Connectors to it end at the container instead, as in draw.io. */
function hideCollapsedContents(page: Element): void {
  const cells = findAll(page, "mxCell");
  const parents = new Map(cells.map((cell) => [cell.getAttribute("id"), cell.getAttribute("parent")]));
  const isCollapsed = (cell: Element) =>
    attribute(cell, "collapsed") === "1" && ![null, "0"].includes(cell.getAttribute("parent"));
  const collapsed = new Set(cells.filter(isCollapsed).map((cell) => cell.getAttribute("id")));
  if (!collapsed.size) return;

  /** The outermost collapsed container that a cell is in. */
  const findContainer = (id: string | null): string | null => {
    let container: string | null = null;
    const seen = new Set([id]);
    for (let parent = parents.get(id); parent && !seen.has(parent); parent = parents.get(parent)) {
      seen.add(parent);
      if (collapsed.has(parent)) container = parent;
    }
    return container;
  };
  for (const cell of cells) {
    if (findContainer(cell.getAttribute("id"))) {
      cell.remove();
      continue;
    }
    for (const end of ["source", "target"]) {
      const container = findContainer(cell.getAttribute(end));
      if (container) cell.setAttribute(end, container);
    }
  }
}

/**
 * Read a page stored as text: plain XML, or compressed XML (raw deflate of URL-encoded
 * XML in Base64), which draw.io writes when "Compressed" is on. Returns null if unreadable.
 */
async function parsePageText(text: string): Promise<Element | null> {
  let page: Element | null = null;
  try {
    if (text.startsWith("&lt;")) text = unescapeHtml(text);
    if (!text.startsWith("<")) text = decodeURIComponent(new TextDecoder().decode(await inflate(decodeBase64(text))));
    page = parseXml(text);
  } catch {
    return null; // neither XML nor compressed
  }
  return page && (page.tagName === "mxGraphModel" ? page : findFirst(page, "mxGraphModel") ?? page);
}

/** The variables of a file, which its labels can show. */
function readVariables(root: Element): [string, string][] {
  try {
    return Object.entries(JSON.parse(attribute(root, "vars") || "{}") as object).map(([name, value]) => [name, String(value)]);
  } catch {
    return [];
  }
}

/**
 * Return the pages of a file as <mxGraphModel> elements. The list is empty if the file has none.
 * They get the id and name of their diagram as "diagramId" and "diagramName".
 */
export async function readPages(content: string, logger: ConversionLogger): Promise<Element[]> {
  const root = parseXml(content);
  if (!root) throw new Error("The file is not a draw.io diagram: it is no valid XML");
  const pages: Element[] = [];
  for (const diagram of findAll(root, "diagram")) {
    let page = findFirst(diagram, "mxGraphModel");
    const text = (diagram.firstChild?.nodeValue ?? "").trim();
    if (!page && text) {
      page = await parsePageText(text);
      if (!page) {
        logger.warn(`Page '${attribute(diagram, "name") || pages.length + 1}' could not be read`);
        page = parseXml("<mxGraphModel/>"); // so that the other pages keep their numbers
      }
    }
    if (!page) continue;
    page.setAttribute("diagramId", attribute(diagram, "id"));
    page.setAttribute("diagramName", attribute(diagram, "name"));
    pages.push(page);
  }
  if (!pages.length) {
    const page = findFirst(root, "mxGraphModel");
    if (page) pages.push(page);
    else if (root.tagName === "mxGraphModel" || findFirst(root, "mxCell")) pages.push(root);
  }
  for (const [index, page] of pages.entries()) {
    unwrapObjects(page);
    fillInPlaceholders(page, new Map([
      ...readVariables(root), ["pagenumber", String(index + 1)], ["pagecount", String(pages.length)],
      ["page", attribute(page, "diagramName") || `Page-${index + 1}`],
    ]));
    removeHiddenCells(page);
    hideCollapsedContents(page);
  }
  return pages;
}

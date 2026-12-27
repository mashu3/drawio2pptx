/** Helpers for reading XML. */

/** All elements with a name inside of another one, in document order. */
export function findAll(root: Element, name: string): Element[] {
  return Array.from(root.getElementsByTagName(name));
}

export function findFirst(root: Element, name: string): Element | null {
  return root.getElementsByTagName(name)[0] ?? null;
}

/** The children with a name, and with a value of the attribute "as" if there is one. */
export function findChildren(root: Element, name: string, as?: string): Element[] {
  return Array.from(root.children).filter(
    (child) => child.tagName === name && (as === undefined || child.getAttribute("as") === as),
  );
}

export function attribute(element: Element, name: string): string {
  return element.getAttribute(name) ?? "";
}

/** Parse XML. Returns null if it is broken. */
export function parseXml(text: string): Element | null {
  const root = new DOMParser().parseFromString(text, "text/xml").documentElement;
  return root === null || root.getElementsByTagName("parsererror").length || root.tagName === "parsererror" ? null : root;
}

/** Parse HTML into an element that is not part of the page: nothing in it is loaded or run. */
export function parseHtml(text: string): Element {
  const container = new DOMParser().parseFromString("", "text/html").createElement("div");
  container.innerHTML = text;
  const comments = container.ownerDocument.createNodeIterator(container, NodeFilter.SHOW_COMMENT);
  for (let node = comments.nextNode(); node; node = comments.nextNode()) (node as Comment).remove();
  container.normalize(); // Joins the texts around comments and broken tags
  return container;
}

/** Replace entities such as &lt; by their characters. */
export function unescapeHtml(text: string): string {
  return parseHtml(text.replaceAll("<", "&lt;")).textContent ?? "";
}

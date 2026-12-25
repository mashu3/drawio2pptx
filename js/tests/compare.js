/** Finds differences between data. It follows tests/spec_tools.py. */

const isNumber = (value) => typeof value === "number";
const isObject = (value) => value !== null && typeof value === "object" && !Array.isArray(value);

function isClose(a, b, tolerance) {
  return Math.abs(a - b) <= Math.max(tolerance, 1e-6 * Math.max(Math.abs(a), Math.abs(b)));
}

/** Compare JSON data. Numbers may differ by the tolerance. */
export function findDifferences(expected, actual, tolerance = 1e-4, path = "") {
  if (isNumber(expected) && isNumber(actual)) {
    return isClose(expected, actual, tolerance) ? [] : [`${path}: ${actual} instead of ${expected}`];
  }
  const areLists = Array.isArray(expected) && Array.isArray(actual) && expected.length === actual.length;
  if (areLists || (isObject(expected) && isObject(actual))) {
    const keys = new Set([...Object.keys(expected), ...Object.keys(actual)]);
    return [...keys].flatMap((key) => findDifferences(expected[key], actual[key], tolerance, `${path}/${key}`));
  }
  if (JSON.stringify(expected) === JSON.stringify(actual)) return [];
  return [`${path}: ${JSON.stringify(actual)} instead of ${JSON.stringify(expected)}`];
}

/** Turn XML into data. The order of attributes and the space between tags do not matter. Runs in the browser. */
export function xmlToData(text) {
  const convert = (element) => {
    const attributes = Array.from(element.attributes).filter(({ prefix, name }) => prefix !== "xmlns" && name !== "xmlns");
    const values = attributes.map(({ localName, value }) => [
      localName, /^-?\d+(\.\d+)?$/.test(value) ? Number(value) : value,
    ]);
    const children = Array.from(element.children, convert);
    const name = `{${element.namespaceURI}}${element.localName}`;
    return [name, Object.fromEntries(values), children.length ? "" : element.textContent, children];
  };
  return convert(new DOMParser().parseFromString(text, "text/xml").documentElement);
}

/** Writes a presentation as a .pptx file: a ZIP file with an XML file for each slide, and the theme they use. */
import type { ImageFile } from "../media/image_utils";
import type { Presentation } from "./pptx_writer";
import type { Slide } from "./slide";
import { colorNode, el, serialize, type XmlNode } from "./xml";
import { createZip } from "./zip";

const PPTX_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.presentation";
const PART_TYPE = "application/vnd.openxmlformats-officedocument";
const RELATION_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_NAMESPACE = "http://schemas.openxmlformats.org/package/2006";

/** Colors and fonts of the theme "Office". Everything that is drawn has colors of its own. */
const THEME_COLORS = {
  dk2: "1F497D", lt2: "EEECE1", accent1: "4F81BD", accent2: "C0504D", accent3: "9BBB59", accent4: "8064A2",
  accent5: "4BACC6", accent6: "F79646", hlink: "0000FF", folHlink: "800080",
};
const ASIAN_FONTS = { Jpan: "ＭＳ Ｐゴシック", Hang: "맑은 고딕", Hans: "宋体", Hant: "新細明體" };

/** Distance (EMU) and opacity of the shadows of the theme. The first one is for lines, the second for shapes. */
const SHADOWS = [[20000, 38000], [23000, 35000], [23000, 35000]];

function themeXml(): string {
  const color = (name: string, value: string) => el(`a:${name}`, {}, el("a:srgbClr", { val: value }));
  const systemColor = (name: string, val: string, lastClr: string) =>
    el(`a:${name}`, {}, el("a:sysClr", { val, lastClr }));
  const font = (name: string) => el(
    `a:${name}`, {}, el("a:latin", { typeface: "Calibri" }), el("a:ea", { typeface: "" }), el("a:cs", { typeface: "" }),
    ...Object.entries(ASIAN_FONTS).map(([script, typeface]) => el("a:font", { script, typeface })),
  );
  const fill = () => el("a:solidFill", {}, el("a:schemeClr", { val: "phClr" }));
  const effects = SHADOWS.map(([dist, alpha]) => el("a:effectStyle", {}, el("a:effectLst", {}, el(
    "a:outerShdw", { blurRad: 40000, dist, dir: 5400000, rotWithShape: 0 },
    el("a:srgbClr", { val: "000000" }, el("a:alpha", { val: alpha })),
  ))));
  return serialize(el(
    "a:theme", { name: "Office Theme" },
    el(
      "a:themeElements", {},
      el(
        "a:clrScheme", { name: "Office" }, systemColor("dk1", "windowText", "000000"), systemColor("lt1", "window", "FFFFFF"),
        ...Object.entries(THEME_COLORS).map(([name, value]) => color(name, value)),
      ),
      el("a:fontScheme", { name: "Office" }, font("majorFont"), font("minorFont")),
      el(
        "a:fmtScheme", { name: "Office" }, el("a:fillStyleLst", {}, fill(), fill(), fill()),
        el("a:lnStyleLst", {}, ...[9525, 25400, 38100].map((w) => el("a:ln", { w }, fill()))),
        el("a:effectStyleLst", {}, ...effects), el("a:bgFillStyleLst", {}, fill(), fill(), fill()),
      ),
    ),
  ));
}

/** The content of a slide, a layout or a master. */
function slideData(attributes: XmlNode["attributes"], background: XmlNode | null, shapes: XmlNode[]): XmlNode {
  const zero = { x: 0, y: 0 };
  return el("p:cSld", attributes, background, el(
    "p:spTree", {},
    el("p:nvGrpSpPr", {}, el("p:cNvPr", { id: 1, name: "" }), el("p:cNvGrpSpPr"), el("p:nvPr")),
    el("p:grpSpPr", {}, el(
      "a:xfrm", {}, el("a:off", zero), el("a:ext", { cx: 0, cy: 0 }), el("a:chOff", zero), el("a:chExt", { cx: 0, cy: 0 }),
    )),
    ...shapes,
  ));
}

const masterColors = () => el("p:clrMapOvr", {}, el("a:masterClrMapping"));

function masterXml(): string {
  const background = el("p:bg", {}, el("p:bgRef", { idx: 1001 }, el("a:schemeClr", { val: "bg1" })));
  const accents = Array.from({ length: 6 }, (_, index) => [`accent${index + 1}`, `accent${index + 1}`]);
  const colors = Object.fromEntries([
    ["bg1", "lt1"], ["tx1", "dk1"], ["bg2", "lt2"], ["tx2", "dk2"], ...accents, ["hlink", "hlink"], ["folHlink", "folHlink"],
  ]);
  return serialize(el(
    "p:sldMaster", {}, slideData({}, background, []), el("p:clrMap", colors),
    el("p:sldLayoutIdLst", {}, el("p:sldLayoutId", { id: 2147483649, "r:id": "rId1" })),
    el("p:txStyles", {}, el("p:titleStyle"), el("p:bodyStyle"), el("p:otherStyle")),
  ));
}

function layoutXml(): string {
  return serialize(el(
    "p:sldLayout", { type: "blank", preserve: 1 }, slideData({ name: "Blank" }, null, []), masterColors(),
  ));
}

export function slideXml(slide: Slide): string {
  const background = slide.background && el(
    "p:bg", {}, el("p:bgPr", {}, el("a:solidFill", {}, colorNode(slide.background)), el("a:effectLst")),
  );
  return serialize(el("p:sld", {}, slideData({ name: slide.name }, background || null, slide.nodes), masterColors()));
}

function presentationXml({ width, height, slides }: Presentation): string {
  return serialize(el(
    "p:presentation", { saveSubsetFonts: 1 },
    el("p:sldMasterIdLst", {}, el("p:sldMasterId", { id: 2147483648, "r:id": "rId1" })),
    el("p:sldIdLst", {}, ...slides.map((_, index) => el("p:sldId", { id: 256 + index, "r:id": `rId${index + 3}` }))),
    el("p:sldSz", { cx: width, cy: height }), el("p:notesSz", { cx: 6858000, cy: 9144000 }),
  ));
}

/** The files that a file refers to. The first one has the id rId1. */
function relationsXml(targets: [type: string, target: string][]): string {
  return serialize(el(
    "Relationships", { xmlns: `${PACKAGE_NAMESPACE}/relationships` },
    ...targets.map(([type, target], index) => el("Relationship", {
      Id: `rId${index + 1}`, Type: `${RELATION_TYPE}/${type}`, Target: target,
      TargetMode: type === "hyperlink" ? "External" : null,
    })),
  ));
}

function contentTypesXml(paths: string[]): string {
  const images = { png: "png", jpg: "jpeg", gif: "gif", bmp: "bmp", tiff: "tiff" };
  const typeOf = (path: string): string => {
    if (path.includes("theme")) return "theme";
    const kind = /slideMaster|slideLayout|slide/.exec(path)?.[0];
    return `presentationml.${kind ?? "presentation.main"}`;
  };
  const parts = paths.filter((path) => path.endsWith(".xml"));
  return serialize(el(
    "Types", { xmlns: `${PACKAGE_NAMESPACE}/content-types` },
    el("Default", { Extension: "rels", ContentType: "application/vnd.openxmlformats-package.relationships+xml" }),
    el("Default", { Extension: "xml", ContentType: "application/xml" }),
    ...Object.entries(images).map(([Extension, type]) => el("Default", { Extension, ContentType: `image/${type}` })),
    ...parts.map((path) => el("Override", { PartName: `/${path}`, ContentType: `${PART_TYPE}.${typeOf(path)}+xml` })),
  ));
}

/** Return the .pptx file of a presentation. */
export async function createPackage(presentation: Presentation): Promise<Blob> {
  const { slides } = presentation;
  const images = new Map<ImageFile, string>();
  for (const relation of slides.flatMap((slide) => slide.relations)) {
    if ("image" in relation && !images.has(relation.image)) {
      images.set(relation.image, `media/image${images.size + 1}.${relation.image.type}`);
    }
  }

  const files = new Map<string, string | Uint8Array>([
    ["_rels/.rels", relationsXml([["officeDocument", "ppt/presentation.xml"]])],
    ["ppt/presentation.xml", presentationXml(presentation)],
    ["ppt/_rels/presentation.xml.rels", relationsXml([
      ["slideMaster", "slideMasters/slideMaster1.xml"], ["theme", "theme/theme1.xml"],
      ...slides.map((_, index): [string, string] => ["slide", `slides/slide${index + 1}.xml`]),
    ])],
    ["ppt/theme/theme1.xml", themeXml()],
    ["ppt/slideMasters/slideMaster1.xml", masterXml()],
    ["ppt/slideMasters/_rels/slideMaster1.xml.rels", relationsXml([
      ["slideLayout", "../slideLayouts/slideLayout1.xml"], ["theme", "../theme/theme1.xml"],
    ])],
    ["ppt/slideLayouts/slideLayout1.xml", layoutXml()],
    ["ppt/slideLayouts/_rels/slideLayout1.xml.rels", relationsXml([["slideMaster", "../slideMasters/slideMaster1.xml"]])],
  ]);
  for (const [index, slide] of slides.entries()) {
    files.set(`ppt/slides/slide${index + 1}.xml`, slideXml(slide));
    files.set(`ppt/slides/_rels/slide${index + 1}.xml.rels`, relationsXml([
      ["slideLayout", "../slideLayouts/slideLayout1.xml"],
      ...slide.relations.map((relation): [string, string] => {
        if ("link" in relation) return ["hyperlink", relation.link];
        return "slide" in relation ? ["slide", `slide${relation.slide}.xml`] : ["image", `../${images.get(relation.image)}`];
      }),
    ]));
  }
  for (const [{ content }, path] of images) files.set(`ppt/${path}`, content);
  // Programs expect this file to be the first one
  const contentTypes = contentTypesXml([...files.keys()]);
  return createZip(new Map([["[Content_Types].xml", contentTypes], ...files]), PPTX_TYPE);
}

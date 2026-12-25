# Supported features

What the converter keeps of a draw.io diagram.

- ✅ supported
- 🔶 partly supported, or with a difference that the notes describe
- ❌ not supported
- – not available yet: the JavaScript version is planned for v0.1.0

The tests link to diagrams that both versions have to convert in the same way. You can open their `input.drawio` in draw.io. [spec/README.md](spec/README.md) describes them.

Settings that only matter for editing in draw.io, such as `movable` or `resizable`, have no effect on a slide and are not listed.

## Files and pages

| Feature | Python | JavaScript | Notes | Tests |
| --- | :-: | :-: | --- | --- |
| `.drawio` and `.xml` files, compressed or not | ✅ | – |  | [file-pages](spec/cases/file-pages) |
| Several pages | ✅ | – | One slide per page. All slides have the size of the largest page, because PowerPoint has one size per file | [file-pages](spec/cases/file-pages) |
| Page size and `pageScale` | ✅ | – | At most 56 inches, the limit of PowerPoint | [file-pages](spec/cases/file-pages) |
| Diagrams outside the page | ✅ | – | Moved onto the slide | [page-off-the-page](spec/cases/page-off-the-page) |
| Diagrams larger than the page | ✅ | – | The slide grows | [page-larger-than-the-page](spec/cases/page-larger-than-the-page) |
| Stacking order | ✅ | – |  | [order-groups-and-layers](spec/cases/order-groups-and-layers) |
| Layers | 🔶 | – | Hidden layers are left out. The others are drawn in order, but PowerPoint has no layers | [order-groups-and-layers](spec/cases/order-groups-and-layers) |
| Groups and containers | 🔶 | – | Drawn at the right place, but not grouped in PowerPoint | [order-groups-and-layers](spec/cases/order-groups-and-layers) |
| Page background | ❌ | – |  |  |

## Colors, fills and lines

| Feature | Python | JavaScript | Notes | Tests |
| --- | :-: | :-: | --- | --- |
| Colors: `#RRGGBB`, `#RGB`, `rgb()`, names, `light-dark()` | ✅ | – | `light-dark()` uses the light color | [colors](spec/cases/colors) |
| Colors: `rgba()`, `hsl()`, `hsla()` | ❌ | – | The default color is used | [colors](spec/cases/colors) |
| `fillColor`, `strokeColor` | ✅ | – | Including `none` and `default` | [colors](spec/cases/colors), [fill-stroke-opacity](spec/cases/fill-stroke-opacity) |
| `strokeWidth` | ✅ | – |  | [fill-stroke-opacity](spec/cases/fill-stroke-opacity) |
| `dashed` | 🔶 | – | Always the same dashes: `dashPattern` is ignored | [fill-stroke-opacity](spec/cases/fill-stroke-opacity), [connector-styles](spec/cases/connector-styles) |
| `opacity`, `fillOpacity`, `strokeOpacity` | ✅ | – |  | [fill-stroke-opacity](spec/cases/fill-stroke-opacity), [connector-styles](spec/cases/connector-styles) |
| `textOpacity` | ❌ | – |  | [text-format](spec/cases/text-format) |
| `gradientColor`, `gradientDirection` | 🔶 | – | Only for shapes drawn as freeforms, such as triangles and stencils. Others, such as rectangles and ellipses, get the plain fill color. Radial gradients become linear | [gradients](spec/cases/gradients) |
| `shadow` | 🔶 | – | On cells and on the page. It looks like the theme's shadow, not like the one of draw.io | [shadow](spec/cases/shadow), [connector-styles](spec/cases/connector-styles) |
| `glass`, `sketch`, `comic`, `fillStyle` | ❌ | – |  |  |

## Position

| Feature | Python | JavaScript | Notes | Tests |
| --- | :-: | :-: | --- | --- |
| `rotation`, `flipH`, `flipV` | ✅ | – |  | [rotation-and-flip](spec/cases/rotation-and-flip) |
| `direction` | 🔶 | – | For shapes drawn as freeforms and for arrows. Other PowerPoint shapes keep pointing the same way | [rotation-and-flip](spec/cases/rotation-and-flip), [shapes-arrows](spec/cases/shapes-arrows) |

## Shapes

| Feature | Python | JavaScript | Notes | Tests |
| --- | :-: | :-: | --- | --- |
| Rectangle, ellipse, rhombus, triangle, hexagon, parallelogram, trapezoid, cloud, line | 🔶 | – | The slant of hexagons, parallelograms and trapezoids is fixed (`size` is ignored) | [shapes-basic](spec/cases/shapes-basic) |
| `rounded` | 🔶 | – | The radius is always the default of PowerPoint (`arcSize` is ignored) | [shapes-basic](spec/cases/shapes-basic) |
| Step, cylinder, cube, note, folder, actor | ✅ | – |  | [shapes-basic](spec/cases/shapes-basic) |
| Pentagon, octagon, stars, smiley and other `mxgraph.basic` shapes | 🔶 | – | The nine shapes in the test and the shaded cube are PowerPoint shapes. The others are drawn from the stencils of draw.io, if it has one | [shapes-mxgraph-basic](spec/cases/shapes-mxgraph-basic) |
| Flowchart: process, predefined process, decision, data, document, tape, stored data, internal storage, manual input, extract, merge, off-page connector | ✅ | – |  | [shapes-flowchart](spec/cases/shapes-flowchart) |
| BPMN gateways | 🔶 | – | Only the sign of parallel gateways is drawn | [shapes-flowchart](spec/cases/shapes-flowchart) |
| Arrows (`mxgraph.arrows2`) | 🔶 | – | Arrow and stylised arrow. The size of the tip is fixed | [shapes-arrows](spec/cases/shapes-arrows) |
| UML: actor, boundary, entity, control, lifeline, frame, package, start and end state | ✅ | – |  | [shapes-uml](spec/cases/shapes-uml) |
| Swimlanes and UML classes | 🔶 | – | If the header has no fill, the color of the body is left out | [swimlanes](spec/cases/swimlanes) |
| Tables | 🔶 | – | Drawn as rectangles, not as a PowerPoint table. Every cell gets a border, also where draw.io draws none | [tables](spec/cases/tables) |
| Stencils (AWS, Azure, Cisco, and many more) | 🔶 | – | Drawn as freeforms that keep their colors. They are downloaded from draw.io once. Text inside a stencil is left out | [stencils](spec/cases/stencils) |
| AWS icons in a box, product icons and groups | ✅ | – |  | [stencils](spec/cases/stencils) |
| Other shapes that draw.io draws in code, such as cross, card, delay, callout and double ellipse | ❌ | – | Drawn as a rectangle, with a warning | [unsupported-shapes](spec/cases/unsupported-shapes), [shapes-arrows](spec/cases/shapes-arrows) |

## Text

| Feature | Python | JavaScript | Notes | Tests |
| --- | :-: | :-: | --- | --- |
| `fontFamily`, `fontSize`, `fontColor`, `fontStyle` | ✅ | – |  | [text-format](spec/cases/text-format) |
| Bold, italic, underline, strikethrough, superscript, subscript, fonts and colors in HTML | ✅ | – |  | [text-format](spec/cases/text-format) |
| Letter spacing, case and background color in HTML | ❌ | – |  | [text-format](spec/cases/text-format) |
| `labelBackgroundColor` | ✅ | – | As highlighted text | [text-format](spec/cases/text-format), [connector-labels](spec/cases/connector-labels) |
| Line breaks, paragraphs and HTML entities | ✅ | – |  | [text-lines-and-lists](spec/cases/text-lines-and-lists) |
| Bulleted and numbered lists | ✅ | – |  | [text-lines-and-lists](spec/cases/text-lines-and-lists) |
| Headings | 🔶 | – | Bold, and larger only if the style has a `fontSize` | [text-lines-and-lists](spec/cases/text-lines-and-lists) |
| Tables and rules in HTML | 🔶 | – | Rows become lines of text, and rules are left out | [text-lines-and-lists](spec/cases/text-lines-and-lists) |
| Images and formulas in labels | ❌ | – |  |  |
| `align`, `verticalAlign`, `spacing…` | ✅ | – |  | [text-position](spec/cases/text-position) |
| `whiteSpace=wrap` | ✅ | – |  | [text-position](spec/cases/text-position) |
| `overflow` | 🔶 | – | `hidden` makes the text smaller instead of cutting it off | [text-position](spec/cases/text-position) |
| Vertical text (`horizontal=0`) | ✅ | – |  | [text-position](spec/cases/text-position) |
| `textDirection` | ❌ | – |  | [text-position](spec/cases/text-position) |
| Labels beside a shape (`labelPosition`, `verticalLabelPosition`) | ✅ | – |  | [text-beside-shape](spec/cases/text-beside-shape) |
| Labels of flipped shapes | ✅ | – | In a text box of their own, so that they stay readable | [text-position](spec/cases/text-position), [text-beside-shape](spec/cases/text-beside-shape) |

## Images and links

| Feature | Python | JavaScript | Notes | Tests |
| --- | :-: | :-: | --- | --- |
| PNG, JPEG and GIF images, embedded or from the web | ✅ | – |  | [images](spec/cases/images), [images-that-cannot-be-loaded](spec/cases/images-that-cannot-be-loaded) |
| SVG images | ✅ | – | Converted to PNG | [images](spec/cases/images) |
| `imageAspect`, `opacity` and `rotation` of images | ✅ | – |  | [images](spec/cases/images) |
| `flipH`, `flipV`, `imageBorder` and `imageBackground` of images | ❌ | – |  | [images](spec/cases/images) |
| Icons in boxes (`imageAlign`, `imageWidth`, …) | ✅ | – |  | [images](spec/cases/images) |
| Local image files | ❌ | – | Left out with a warning. Their path is never sent to a server | [images-that-cannot-be-loaded](spec/cases/images-that-cannot-be-loaded) |
| Links to web pages and mail addresses | ✅ | – | On shapes and in labels | [objects-and-links](spec/cases/objects-and-links) |
| Links to pages and actions of draw.io | ❌ | – | Left out. A warning appears for links of shapes | [objects-and-links](spec/cases/objects-and-links) |
| Shapes with custom data (`object`, `UserObject`) | 🔶 | – | Drawn like other shapes. The data and tooltips are left out | [objects-and-links](spec/cases/objects-and-links) |

## Connectors

| Feature | Python | JavaScript | Notes | Tests |
| --- | :-: | :-: | --- | --- |
| Straight, orthogonal, elbow and entity relation connectors | ✅ | – | Native PowerPoint connectors if there is one with the same path, otherwise freeforms | [connector-routes](spec/cases/connector-routes) |
| Segment and isometric connectors | 🔶 | – | Segment connectors take the way of orthogonal ones, and isometric connectors are straight | [connector-routes](spec/cases/connector-routes) |
| Rounded corners and line jumps | ❌ | – | Corners are sharp | [connector-routes](spec/cases/connector-routes) |
| Curved connectors | ✅ | – |  | [connector-curves](spec/cases/connector-curves) |
| Attached to shapes | ✅ | – | Connectors follow when a shape is moved in PowerPoint | [connector-routes](spec/cases/connector-routes), [connector-ends](spec/cases/connector-ends) |
| Fixed connection points (`exitX`, `entryX`, …) | ✅ | – |  | [connector-ends](spec/cases/connector-ends), [connector-routes](spec/cases/connector-routes) |
| Ends on the outline of a shape (`perimeter…`) | ✅ | – |  | [connector-ends](spec/cases/connector-ends) |
| Loose ends | ✅ | – |  | [connector-ends](spec/cases/connector-ends) |
| Color, width and dashes | 🔶 | – | As for shapes | [connector-styles](spec/cases/connector-styles) |
| Double lines and block arrows (`shape=link`, `flexArrow`) | ❌ | – | Drawn as simple lines | [connector-styles](spec/cases/connector-styles) |
| Arrowheads: classic, block, open, oval, diamond | 🔶 | – | With the nearest arrowhead of PowerPoint. Of the hollow ones, only ovals stay hollow | [connector-arrows](spec/cases/connector-arrows) |
| Arrowheads: cross, dash | 🔶 | – | Replaced by another arrowhead | [connector-arrows](spec/cases/connector-arrows) |
| Arrowheads: entity relation (`ERone`, …), async and others | ❌ | – | Left out | [connector-arrows](spec/cases/connector-arrows) |
| Size of arrowheads (`startSize`, `endSize`) | 🔶 | – | PowerPoint has three sizes | [connector-arrows](spec/cases/connector-arrows) |
| Default arrow of the page (`arrows`) | ✅ | – |  | [connector-default-arrow](spec/cases/connector-default-arrow) |
| Labels | ✅ | – | At the start, middle and end, with offsets | [connector-labels](spec/cases/connector-labels) |

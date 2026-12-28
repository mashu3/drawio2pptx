# Supported features

What the converter keeps of a draw.io diagram.

- ✅ supported
- 🔶 partly supported, or with a difference that the notes describe
- ❌ not supported yet, although it would be possible
- 🚫 not possible

The notes give the reason for a difference:

- **Limit of PowerPoint** or **Limit of browsers**: they cause it, and drawio2pptx cannot avoid it
- **On purpose**: it is better for a slide than doing the same as draw.io

The tests link to diagrams that both versions have to convert in the same way. You can open their `input.drawio` in draw.io. [spec/README.md](spec/README.md) describes them.

The list follows the code of draw.io 32.8.2: its style settings, shapes, shape libraries, edge styles, perimeters and arrowheads. Settings that only one shape has, such as `tabWidth` of folders, belong to the row of that shape.

## What is different

The most important differences. The tables below have the details.

**Not possible**

- In PowerPoint: animated lines, named layers, text that is cut off at the edge of its shape, images within text, tables in groups, connectors that are attached to other connectors, slides of different sizes in one file, and where dashes start
- In PowerPoint, for connectors that follow a shape when you move it: round corners, line jumps, block arrows, and most arrowheads. They look right, but as shapes that stay where they are
- In browsers: local image files, and images from sites that do not allow it

**On purpose**

- Connectors that are attached to a shape keep sharp corners and the curves of PowerPoint, so that they follow the shape
- Labels of images are below them, and vertical text stays inside its shape, so that you can read them
- Images that cannot be loaded and formulas with errors do not leave a picture or message of an error on the slide

**Not supported yet**

- Text: along a curve, and lines that follow the outline of their shape
- Rarely used settings, which are in the tables below

## Files and pages

| Feature | Python | JavaScript | Notes | Tests |
| --- | :-: | :-: | --- | --- |
| `.drawio` and `.xml` files, compressed or not | ✅ | ✅ |  | [file-pages](spec/cases/file-pages) |
| Broken diagrams | ✅ | ✅ | Values that are no numbers or far too large, and shapes that contain themselves, do not stop the conversion | [broken-values](spec/cases/broken-values) |
| Several pages | ✅ | ✅ | One slide per page. All slides have the size of the largest page. **Limit of PowerPoint**: a file has one size | [file-pages](spec/cases/file-pages) |
| Page size and `pageScale` | ✅ | ✅ | **Limit of PowerPoint**: at most 56 inches | [file-pages](spec/cases/file-pages), [long-text-at-the-edge](spec/cases/long-text-at-the-edge) |
| Diagrams outside the page | ✅ | ✅ | Moved onto the slide | [page-off-the-page](spec/cases/page-off-the-page), [shapes-at-the-edge](spec/cases/shapes-at-the-edge) |
| Diagrams larger than the page | ✅ | ✅ | The slide grows | [page-larger-than-the-page](spec/cases/page-larger-than-the-page), [connector-label-off-page](spec/cases/connector-label-off-page) |
| Stacking order | ✅ | ✅ |  | [order-groups-and-layers](spec/cases/order-groups-and-layers) |
| Layers | 🔶 | 🔶 | The stacking order is kept and hidden layers are left out. **Limit of PowerPoint**: slides have no named layers to show, hide or lock together | [order-groups-and-layers](spec/cases/order-groups-and-layers) |
| Groups and containers | ✅ | ✅ | Groups of PowerPoint, so that the contents move together with their container. Shapes in more than 100 others are left out | [order-groups-and-layers](spec/cases/order-groups-and-layers), [groups-nested-deeply](spec/cases/groups-nested-deeply), [swimlanes](spec/cases/swimlanes), [tables](spec/cases/tables) |
| Hidden shapes | ✅ | ✅ | Left out, together with their connectors | [order-groups-and-layers](spec/cases/order-groups-and-layers) |
| Collapsed containers | ✅ | ✅ | Connectors to their contents end at the container | [collapsed-containers](spec/cases/collapsed-containers) |
| Page background | ✅ | ✅ | Colors, images and other pages. The contents of a page in the background are in a group | [page-background](spec/cases/page-background) |
| Names of pages | 🔶 | 🔶 | As the name of the slide, which macros can use. Slides have no title | [page-names-and-links](spec/cases/page-names-and-links) |
| Diagrams inside PNG, SVG, HTML and PDF files | ✅ | ✅ | Of exports that include a copy of the diagram | [test_files.py](tests/unit/test_files.py), [converter.test.js](js/tests/converter.test.js) |

## Colors, fills and lines

| Feature | Python | JavaScript | Notes | Tests |
| --- | :-: | :-: | --- | --- |
| Colors: `#RRGGBB`, `#RGB`, `rgb()`, `hsl()`, names, `light-dark()` | ✅ | ✅ | `light-dark()` uses the light color | [colors](spec/cases/colors) |
| Colors with opacity: `#RRGGBBAA`, `rgba()`, `hsla()` | ✅ | ✅ | The opacity counts for fills and lines, but not for text | [colors](spec/cases/colors), [line-and-fill-styles](spec/cases/line-and-fill-styles) |
| `fillColor`, `strokeColor` | ✅ | ✅ | Including `none`, `default`, `inherit` and names of other colors, such as `fillColor=strokeColor` | [colors](spec/cases/colors), [fill-stroke-opacity](spec/cases/fill-stroke-opacity) |
| `strokeWidth` | ✅ | ✅ |  | [fill-stroke-opacity](spec/cases/fill-stroke-opacity) |
| `dashed`, `dashPattern`, `fixDash` | ✅ | ✅ | **Limit of PowerPoint**: where on the outline the first dash starts cannot be chosen, so dashes can be at other places than in draw.io | [fill-stroke-opacity](spec/cases/fill-stroke-opacity), [line-and-fill-styles](spec/cases/line-and-fill-styles), [connector-styles](spec/cases/connector-styles) |
| `opacity`, `fillOpacity`, `strokeOpacity` | ✅ | ✅ |  | [fill-stroke-opacity](spec/cases/fill-stroke-opacity), [connector-styles](spec/cases/connector-styles), [connector-arrow-opacity](spec/cases/connector-arrow-opacity) |
| `textOpacity` | ✅ | ✅ |  | [text-effects](spec/cases/text-effects), [text-opacity-of-backgrounds](spec/cases/text-opacity-of-backgrounds), [text-format](spec/cases/text-format) |
| `gradientColor`, `gradientDirection` | 🔶 | 🔶 | **Limit of PowerPoint**: radial gradients are circles in shapes other than ellipses, also if the shape is not a square | [gradients](spec/cases/gradients) |
| `shadow` | ✅ | ✅ | On cells and on the page. If a shape has several parts, only the first one has a shadow. The text of a shape whose fill is missing or transparent becomes a text box of its own, because PowerPoint would give it a shadow too | [shadow](spec/cases/shadow), [shadow-behind-texts](spec/cases/shadow-behind-texts), [connector-styles](spec/cases/connector-styles) |
| `shadowColor`, `shadowOffsetX`, `shadowOffsetY`, `shadowBlur`, `shadowOpacity` | ✅ | ✅ |  | [shadow](spec/cases/shadow) |
| `glass` | ✅ | ✅ | Of rectangles, ellipses and swimlanes. Other shapes stay matte | [glass-and-patterns](spec/cases/glass-and-patterns), [dashed-sketched-and-turned-boxes](spec/cases/dashed-sketched-and-turned-boxes) |
| Hand-drawn look and hatchings (`sketch`, `comic`, `fillStyle`) | 🔶 | 🔶 | **Limit of PowerPoint**: it has a fixed set of hatchings, so the closest one on white is used. Lines are sketched outlines of PowerPoint, which older versions show as straight lines. Curved connectors and less common shapes keep their exact lines. Arrowheads are hollow or hatched as in draw.io. **On purpose**: those of connectors that are attached to a shape stay filled, because PowerPoint has no others that follow a shape that is moved | [sketched-lines](spec/cases/sketched-lines), [line-and-fill-styles](spec/cases/line-and-fill-styles) |
| Double borders (`double`) | ✅ | ✅ |  | [unusual-settings](spec/cases/unusual-settings), [shapes-sizes-and-directions](spec/cases/shapes-sizes-and-directions) |
| Copies behind a shape (`multiple`) | ✅ | ✅ | Connectors end at the shape itself, not at its copies | [unusual-settings](spec/cases/unusual-settings) |
| Numbers beside shapes and connectors (`enumerate`) | ✅ | ✅ | As text boxes | [unusual-settings](spec/cases/unusual-settings) |
| Footers of boxes and swimlanes (`footerSize`, `footerColor`), dots in ellipses (`centerRadius`, `centerColor`) | ✅ | ✅ |  | [unusual-settings](spec/cases/unusual-settings), [dashed-sketched-and-turned-boxes](spec/cases/dashed-sketched-and-turned-boxes) |
| `linecap`, `linejoin` | ✅ | ✅ |  | [line-and-fill-styles](spec/cases/line-and-fill-styles) |
| `miterlimit` | ❌ | ❌ | Pointed corners are never cut off |  |
| Distance, angle and width of the lines of hatchings (`hachureGap`, `hachureAngle`, `fillWeight`, …) | 🚫 | 🚫 | **Limit of PowerPoint**: it has a fixed set of hatchings |  |
| `opacityGroup` | ❌ | ❌ | Where the line of a half transparent shape covers its fill, both are visible |  |

## Position and names of styles

| Feature | Python | JavaScript | Notes | Tests |
| --- | :-: | :-: | --- | --- |
| `rotation`, `flipH`, `flipV` | ✅ | ✅ |  | [rotation-and-flip](spec/cases/rotation-and-flip) |
| Names of styles (`text`, `icon`, `arrow`, `fancy`, `blue`, `plain-blue`, …) | ✅ | ✅ | Those that draw.io has by default, at any place in the style | [style-names](spec/cases/style-names) |
| `direction`, `anchorPointDirection` | ✅ | ✅ | Shapes that point elsewhere are freeforms | [rotation-and-flip](spec/cases/rotation-and-flip), [shapes-sizes-and-directions](spec/cases/shapes-sizes-and-directions), [shapes-arrows](spec/cases/shapes-arrows) |

## Shapes

| Feature | Python | JavaScript | Notes | Tests |
| --- | :-: | :-: | --- | --- |
| Rectangle, ellipse, rhombus, triangle, hexagon, parallelogram, trapezoid, cloud | ✅ | ✅ |  | [shapes-basic](spec/cases/shapes-basic), [shapes-sizes-and-directions](spec/cases/shapes-sizes-and-directions) |
| Lines (`line`) | ✅ | ✅ | With their direction and rotation. Their text is in a box of its own | [shapes-lines](spec/cases/shapes-lines) |
| `rounded`, `arcSize`, `absoluteArcSize` | ✅ | ✅ | Rounded rectangles are shapes of PowerPoint. Other shapes become freeforms | [shapes-basic](spec/cases/shapes-basic), [shapes-sizes-and-directions](spec/cases/shapes-sizes-and-directions) |
| Step, cylinder, cube, note, folder, actor | ✅ | ✅ | With their sizes (`size`, `fixedSize`, `tabWidth`, …) | [shapes-basic](spec/cases/shapes-basic), [shapes-sizes-and-directions](spec/cases/shapes-sizes-and-directions) |
| Flowchart: process, predefined process, decision, data, document, tape, stored data, internal storage, manual input, merge, off-page connector | ✅ | ✅ |  | [shapes-flowchart](spec/cases/shapes-flowchart) |
| UML: actor, boundary, entity, control, lifeline, frame, package, start and end state | ✅ | ✅ |  | [shapes-uml](spec/cases/shapes-uml) |
| Swimlanes, UML classes and lists | ✅ | ✅ | Including `swimlaneHead`, `swimlaneBody`, `swimlaneLine`, `swimlaneFillColor`, `separatorColor` and those without a header (`startSize=0`, `fixedHeader`) | [swimlanes](spec/cases/swimlanes), [swimlane-styles](spec/cases/swimlane-styles), [swimlanes-rotated-and-mirrored](spec/cases/swimlanes-rotated-and-mirrored) |
| Round corners of swimlanes (`rounded`, `arcSize`, `absoluteArcSize`, `swimlaneCorners`), and turned ones (`direction`) | ✅ | ✅ |  | [swimlanes-rounded-and-turned](spec/cases/swimlanes-rounded-and-turned) |
| Tables | 🔶 | 🔶 | Tables of PowerPoint, with merged cells, lines and fills. What does not fit into a cell, such as icons or too much text, is a shape in front of it. Tables stay groups of shapes if they have connectors to single rows or round corners, or are lanes for other shapes. **Limit of PowerPoint**: tables cannot be in groups, so they do not move with their container or with the shapes in front. Each border between two cells is one line, so only the front one is left where draw.io draws lines on top of each other | [tables-of-powerpoint](spec/cases/tables-of-powerpoint), [tables-with-shapes](spec/cases/tables-with-shapes), [tables-with-own-lines](spec/cases/tables-with-own-lines), [tables](spec/cases/tables) |
| Alternating colors of tables (`evenRowColor`, `oddRowColor`, `evenColumnColor`, `oddColumnColor`) | ✅ | ✅ |  | [tables-with-stripes](spec/cases/tables-with-stripes), [tables-of-powerpoint](spec/cases/tables-of-powerpoint) |
| Callout, card, cross, corner, tee, arrows, double ellipse, or, xor, delay, display, collate, sort, curly bracket, component, module, message, dimension, UML state, provided and required interface, … | ✅ | ✅ |  | [shapes-general](spec/cases/shapes-general), [shapes-sizes-and-directions](spec/cases/shapes-sizes-and-directions), [unsupported-shapes](spec/cases/unsupported-shapes) |
| Mermaid person, use case actor and block arrow, zigzag, tie, control and entity of sequence diagrams | ✅ | ✅ | Shapes that are only for lines, such as `link`, draw nothing but their text, as in draw.io | [shapes-mermaid-and-lines](spec/cases/shapes-mermaid-and-lines) |
| Indicators (`indicatorShape`, `indicatorImage`, `indicatorColor`, …) | ❌ | ❌ | The small shape inside the label is left out |  |
| Freehand drawings, polygons and shapes with edited geometry (`shape=stencil(…)`) | ✅ | ✅ |  | [shapes-free-forms](spec/cases/shapes-free-forms), [glass-and-patterns](spec/cases/glass-and-patterns) |

## Shape libraries

| Feature | Python | JavaScript | Notes | Tests |
| --- | :-: | :-: | --- | --- |
| Shapes stored as stencils | ✅ | ✅ | Drawn as freeforms that keep their colors, with their texts and `aspect`. The stencils are downloaded from draw.io once | [stencils](spec/cases/stencils) |
| AWS, Azure, Office, Cisco (old), Citrix, Dynamics 365, Active Directory, Alibaba Cloud, Allied Telesis, Cumulus, IBM Cloud, OpenStack, Veeam, VMware, Cloud & Enterprise, Signs, Sitemap, Fluid Power | ✅ | ✅ | Including AWS icons in a box and AWS groups | [stencils](spec/cases/stencils), [stencils-turned](spec/cases/stencils-turned) |
| Shapes that draw.io draws in code | ✅ | ✅ | Drawn as freeforms with their gradients and texts. The code is downloaded from draw.io once, like the stencils | [shapes-from-scripts](spec/cases/shapes-from-scripts) |
| AWS 3D | ✅ | ✅ |  | [shapes-from-scripts](spec/cases/shapes-from-scripts), [stencils](spec/cases/stencils) |
| Google Cloud, IBM, Network, Networks 2025, Cisco 19, SAP, Cloudflare, Atlassian, Salesforce, Web Icons, Cabinets, Flowchart | ✅ | ✅ | Including icons in a box | [stencils](spec/cases/stencils), [shapes-icons-in-boxes](spec/cases/shapes-icons-in-boxes), [shapes-flowchart](spec/cases/shapes-flowchart) |
| Rack, Cisco Safe, Electrical, Floorplan, Material Design, iOS 6, iOS 7 | ✅ | ✅ |  | [shapes-from-scripts](spec/cases/shapes-from-scripts), [stencils](spec/cases/stencils) |
| P&ID | ✅ | ✅ | Including the labels of instruments, which are tables in HTML | [shapes-from-scripts](spec/cases/shapes-from-scripts), [stencils](spec/cases/stencils), [text-tables-in-html](spec/cases/text-tables-in-html) |
| Basic | ✅ | ✅ | Including `fillColor2`, without its gradient | [shapes-mxgraph-basic](spec/cases/shapes-mxgraph-basic), [shapes-basic-library](spec/cases/shapes-basic-library), [shapes-basic-rectangle](spec/cases/shapes-basic-rectangle), [shapes-free-forms](spec/cases/shapes-free-forms) |
| Arrows | ✅ | ✅ |  | [shapes-arrows](spec/cases/shapes-arrows), [shapes-arrows-library](spec/cases/shapes-arrows-library) |
| Infographic | ✅ | ✅ |  | [shapes-infographic](spec/cases/shapes-infographic), [shapes-mxgraph-basic](spec/cases/shapes-mxgraph-basic) |
| Entity Relation | ✅ | ✅ | Including older shapes that draw.io no longer offers | [shapes-from-scripts](spec/cases/shapes-from-scripts), [tables](spec/cases/tables), [swimlanes](spec/cases/swimlanes), [shapes-general](spec/cases/shapes-general), [shapes-other-libraries](spec/cases/shapes-other-libraries) |
| UML, UML 2.5 | ✅ | ✅ |  | [shapes-uml](spec/cases/shapes-uml), [shapes-general](spec/cases/shapes-general), [shapes-other-libraries](spec/cases/shapes-other-libraries) |
| SysML | ✅ | ✅ |  | [shapes-from-scripts](spec/cases/shapes-from-scripts), [shapes-sysml](spec/cases/shapes-sysml) |
| BPMN | ✅ | ✅ | Tasks, events, gateways, conversations, data objects and choreographies | [shapes-bpmn](spec/cases/shapes-bpmn), [shapes-bpmn-library](spec/cases/shapes-bpmn-library), [swimlane-styles](spec/cases/swimlane-styles) |
| Data Flow, Threat Modeling, Enterprise Integration | ✅ | ✅ |  | [shapes-other-libraries](spec/cases/shapes-other-libraries), [shapes-icons-in-boxes](spec/cases/shapes-icons-in-boxes) |
| Lean Mapping, Bootstrap, Android, Mockups | ✅ | ✅ |  | [shapes-from-scripts](spec/cases/shapes-from-scripts) |
| Kubernetes | ✅ | ✅ |  | [stencils-kubernetes](spec/cases/stencils-kubernetes) |
| C4 | ✅ | ✅ |  | [shapes-c4](spec/cases/shapes-c4) |
| ArchiMate | ✅ | ✅ |  | [shapes-archimate](spec/cases/shapes-archimate) |

## Text

| Feature | Python | JavaScript | Notes | Tests |
| --- | :-: | :-: | --- | --- |
| `fontFamily`, `fontSize`, `fontColor`, `fontStyle` | ✅ | ✅ | Japanese, Chinese and Korean text gets its language, so that PowerPoint shows it in a sans-serif font. **Limit of PowerPoint**: the Japanese version for Mac shows a backslash as `¥` in any font. The text itself still has the backslash | [text-format](spec/cases/text-format) |
| Bold, italic, underline, strikethrough, superscript, subscript, fonts, sizes and colors in HTML | ✅ | ✅ |  | [text-format](spec/cases/text-format), [text-styles-in-html](spec/cases/text-styles-in-html) |
| Hidden parts and whitespace in HTML | ✅ | ✅ | As in browsers | [text-styles-in-html](spec/cases/text-styles-in-html) |
| Letter spacing, case and background color in HTML | ✅ | ✅ |  | [text-effects](spec/cases/text-effects), [text-format](spec/cases/text-format) |
| `labelBackgroundColor` | ✅ | ✅ | As highlighted text | [text-format](spec/cases/text-format), [connector-labels](spec/cases/connector-labels) |
| Line breaks, paragraphs and HTML entities | ✅ | ✅ |  | [text-lines-and-lists](spec/cases/text-lines-and-lists), [text-with-tags](spec/cases/text-with-tags) |
| Bulleted and numbered lists | ✅ | ✅ |  | [text-lines-and-lists](spec/cases/text-lines-and-lists) |
| Other elements in HTML (`th`, `small`, `big`, `mark`, `ins`, `cite`, `code`, `pre`, `q`, `blockquote`, `dl`, …) | ✅ | ✅ |  | [text-html-elements](spec/cases/text-html-elements) |
| Borders in HTML | 🔶 | 🔶 | Also dashed and dotted ones around tables, cells and blocks. Those that are only on some sides are solid, and those of text within a line are left out | [text-html-elements](spec/cases/text-html-elements), [text-tables-in-html](spec/cases/text-tables-in-html) |
| Headings | ✅ | ✅ |  | [text-paragraphs](spec/cases/text-paragraphs), [text-lines-and-lists](spec/cases/text-lines-and-lists) |
| Tables and rules in HTML | ✅ | ✅ | Cells become text boxes at the same place, in a group. The tables cannot be edited as tables. Rules are struck out tabs | [text-tables-in-html](spec/cases/text-tables-in-html), [text-tables-in-html-turned](spec/cases/text-tables-in-html-turned), [text-paragraphs](spec/cases/text-paragraphs), [text-lines-and-lists](spec/cases/text-lines-and-lists) |
| Alignment, indentation, margins and line height of single paragraphs in HTML | ✅ | ✅ | Margins only if they are set | [text-paragraphs](spec/cases/text-paragraphs) |
| First number and style of HTML lists | ✅ | ✅ |  | [text-paragraphs](spec/cases/text-paragraphs) |
| Images in labels | 🔶 | 🔶 | **Limit of PowerPoint**: text cannot contain images, so they are placed on top of a space in the text. They are in a group with the shape, except in tables. If you edit the text, move them yourself. In lines with text, the position is estimated and can be off by a few pixels. Images from the web without a size are shown at 100 px. Images in vertical text (`textDirection`) are left out, with a warning | [images-in-labels](spec/cases/images-in-labels), [text-images-and-formulas](spec/cases/text-images-and-formulas) |
| Formulas (LaTeX, AsciiMath) | 🔶 | 🔶 | As equations of PowerPoint. **Limit of PowerPoint**: they are in Cambria Math, as the font that draw.io uses is not installed on most computers, so that characters and widths differ a little. Those with other commands, such as `\cline`, are shown as their source, with a warning. **On purpose**: the error messages that draw.io shows for formulas it cannot read are left out. You get their source, or the equation if drawio2pptx can read it, as with `rcases`. `\raise` and `\lower` only move characters, not fractions or roots, and negative spaces have no effect right after fractions, integrals and the like | [formulas-latex](spec/cases/formulas-latex), [formulas-chemistry](spec/cases/formulas-chemistry), [formulas-more-commands](spec/cases/formulas-more-commands), [formulas-asciimath](spec/cases/formulas-asciimath), [formulas-in-labels](spec/cases/formulas-in-labels), [text-images-and-formulas](spec/cases/text-images-and-formulas) |
| Placeholders (`%name%`, `%date%`, `%page%`) | ✅ | ✅ | Data of the shape and its containers, variables of the file, size, date and page number | [placeholders](spec/cases/placeholders), [shapes-c4](spec/cases/shapes-c4) |
| `labelBorderColor`, `labelBorderWidth`, `textShadow` | ✅ | ✅ | The box with the border has an estimated size | [text-effects](spec/cases/text-effects), [text-borders-of-long-labels](spec/cases/text-borders-of-long-labels) |
| Hidden labels (`noLabel`) | ✅ | ✅ |  | [text-format](spec/cases/text-format) |
| `align`, `verticalAlign`, `spacing`, `spacingTop`, `spacingLeft`, `spacingBottom`, `spacingRight` | ✅ | ✅ |  | [text-position](spec/cases/text-position) |
| `whiteSpace=wrap` | ✅ | ✅ | Lines are as long as in draw.io in all shapes. **Limit of PowerPoint**: it draws fonts a little wider or narrower than browsers, so a word or character can move to the next line | [text-position](spec/cases/text-position), [text-area-of-shapes](spec/cases/text-area-of-shapes) |
| `overflow` | 🔶 | 🔶 | **Limit of PowerPoint**: text cannot be cut off at the edge of its shape, so `hidden` makes text that does not fit smaller, down to 25 %, and wraps it if necessary. Tables in HTML keep their size | [text-position](spec/cases/text-position) |
| Turned text (`horizontal=0`) | ✅ | ✅ |  | [text-position](spec/cases/text-position) |
| `textDirection` | ✅ | ✅ | **On purpose**: vertical text stays inside its shape where draw.io lets it stick out at the top, because it is easier to read and does not cover other shapes. **Limit of PowerPoint**: it sets the space around punctuation and brackets itself | [text-effects](spec/cases/text-effects), [text-position](spec/cases/text-position) |
| Labels beside a shape (`labelPosition`, `verticalLabelPosition`) | ✅ | ✅ | They turn with the shape | [text-beside-shape](spec/cases/text-beside-shape), [text-beside-turned-shapes](spec/cases/text-beside-turned-shapes) |
| Space around the background of labels (`labelPadding`), labels along a connector (`labelAutoRotate`) | ✅ | ✅ |  | [unusual-settings](spec/cases/unusual-settings) |
| Labels of flipped shapes | ✅ | ✅ | In a text box of their own, so that they stay readable | [text-position](spec/cases/text-position), [text-beside-shape](spec/cases/text-beside-shape) |
| Text along a curve (`shape=curvedText`) | ❌ | ❌ | The text is straight |  |
| Lines that follow the outline of their shape (`shapeInside`) | ❌ | ❌ | They are as long as the shape is wide, so a word can be on another line |  |
| `labelWidth`, `blockSpacing`, `blockOverflow` | ❌ | ❌ | Lines of text wrap at the width of the shape |  |

## Images and links

| Feature | Python | JavaScript | Notes | Tests |
| --- | :-: | :-: | --- | --- |
| PNG, JPEG and GIF images, embedded or from the web | ✅ | 🔶 | Photos are turned as the camera was held. **Limit of browsers**: they only load images from sites that allow it (CORS), such as the ones of draw.io. **On purpose**: images that cannot be loaded are left out with a warning, without the picture of a broken image that draw.io shows. The label stays | [images](spec/cases/images), [images-that-cannot-be-loaded](spec/cases/images-that-cannot-be-loaded), [images-photos](spec/cases/images-photos) |
| Labels of images | ✅ | ✅ | **On purpose**: they are below the image even where draw.io puts them on top of it, because they would be hard to read there | [images](spec/cases/images) |
| WebP, AVIF and ICO images | ✅ | ✅ | PowerPoint cannot show them, so they become PNG images | [images](spec/cases/images) |
| SVG images | ✅ | ✅ | Converted to PNG. **On purpose**: those in a text that only have a `viewBox` get its size, where draw.io can show nothing | [images](spec/cases/images), [images-svg-encodings](spec/cases/images-svg-encodings), [images-svg-without-size](spec/cases/images-svg-without-size), [images-svg-aspect-ratios](spec/cases/images-svg-aspect-ratios), [images-svg-sizes-in-text](spec/cases/images-svg-sizes-in-text) |
| `imageAspect`, `opacity` and `rotation` of images | ✅ | ✅ |  | [images](spec/cases/images) |
| `flipH`, `flipV`, `imageFlipH`, `imageFlipV`, `imageBorder` and `imageBackground` of images | ✅ | ✅ |  | [images](spec/cases/images), [unusual-settings](spec/cases/unusual-settings) |
| `direction`, `shadow` and `fillOpacity` of images | ✅ | ✅ |  | [images-turned-and-shadows](spec/cases/images-turned-and-shadows) |
| Cropped images (`clipPath`), and round corners of images (`rounded`) | ✅ | ✅ | Cropped in PowerPoint too, so that you can change what is visible | [images-cropped](spec/cases/images-cropped) |
| Icons in boxes (`imageAlign`, `imageVerticalAlign`, `imageWidth`, `imageHeight`) and in the titles of swimlanes | ✅ | ✅ | Other shapes do not show their `image`, as in draw.io | [images-in-shapes](spec/cases/images-in-shapes), [icons-behind-text](spec/cases/icons-behind-text), [images](spec/cases/images), [icons-in-rotated-boxes](spec/cases/icons-in-rotated-boxes) |
| Local image files | 🔶 | 🚫 | **Limit of browsers**: pages cannot read files by their path. Python only reads those in the folder given with `--image-dir`. All others are left out with a warning. Their path is never sent to a server | [images-that-cannot-be-loaded](spec/cases/images-that-cannot-be-loaded) |
| Links to web pages and mail addresses | ✅ | ✅ | On shapes and connectors, and in labels | [objects-and-links](spec/cases/objects-and-links) |
| Links to pages | ✅ | ✅ | On shapes and connectors. Links in labels and actions of draw.io are left out | [page-names-and-links](spec/cases/page-names-and-links), [objects-and-links](spec/cases/objects-and-links) |
| Shapes with custom data (`object`, `UserObject`) | 🔶 | 🔶 | Drawn like other shapes. The tooltip becomes the alternative text, and the data is left out | [objects-and-links](spec/cases/objects-and-links), [page-names-and-links](spec/cases/page-names-and-links) |

## Connectors

| Feature | Python | JavaScript | Notes | Tests |
| --- | :-: | :-: | --- | --- |
| Straight, orthogonal, elbow and entity relation connectors (`edgeStyle`, `elbow`) | ✅ | ✅ | Native PowerPoint connectors if there is one with the same path, otherwise freeforms | [connector-routes](spec/cases/connector-routes) |
| Segment, isometric, `sideToSide…`, `topToBottom…`, `loop…` and `sequenceEdgeStyle` connectors | ✅ | ✅ |  | [connector-more-routes](spec/cases/connector-more-routes), [connector-routes](spec/cases/connector-routes) |
| Rounded corners (`rounded`, `arcSize`) | 🔶 | 🔶 | **Limit of PowerPoint**: its elbow connectors, which follow a shape that is moved, have sharp corners. **On purpose**: lines that are attached to a shape keep these sharp corners, because rounded ones would be freeforms, which stay behind when you move the shape. Lines that are not attached, and other freeforms, are rounded | [connector-shapes](spec/cases/connector-shapes), [connector-routes](spec/cases/connector-routes) |
| Line jumps (`jumpStyle`, `jumpSize`, `noJump`, `jumpLayers`) | 🔶 | 🔶 | **Limit of PowerPoint**: connectors cannot have a path of their own, so lines with jumps are freeforms, which do not follow a shape that is moved. Curves have no jumps, also with `curveGeometry` | [connector-jumps](spec/cases/connector-jumps) |
| Curved connectors, also with `bezier` | ✅ | ✅ | **Limit of PowerPoint**: its curved connectors, which follow a shape that is moved, bend a little differently. **On purpose**: they are used anyway, because freeforms with the exact curve would stay behind when you move the shape | [connector-curves](spec/cases/connector-curves), [connector-shapes](spec/cases/connector-shapes) |
| Connectors from a shape to itself | ✅ | ✅ |  | [connector-loops](spec/cases/connector-loops) |
| Connectors that end at another connector | ✅ | ✅ | They end at its middle. **Limit of PowerPoint**: connectors cannot be attached to other connectors, so they do not follow it | [connector-to-connector](spec/cases/connector-to-connector) |
| Attached to shapes | ✅ | ✅ | Connectors follow when a shape is moved in PowerPoint | [connector-routes](spec/cases/connector-routes), [connector-ends](spec/cases/connector-ends) |
| Fixed connection points (`exitX`, `exitY`, `exitDx`, `exitDy`, `exitPerimeter`, `entryX`, `entryY`, `entryDx`, `entryDy`, `entryPerimeter`) | ✅ | ✅ |  | [connector-ends](spec/cases/connector-ends), [connector-routes](spec/cases/connector-routes) |
| Ends on the outline of a shape (`perimeter`, `perimeterSpacing`, `sourcePerimeterSpacing`, `targetPerimeterSpacing`) | ✅ | ✅ |  | [connector-ends](spec/cases/connector-ends), [connector-outlines](spec/cases/connector-outlines) |
| Rules for the route: `noEdgeStyle`, `orthogonal`, `orthogonalLoop`, `segment`, `jettySize`, `sourceJettySize`, `targetJettySize`, `portConstraint`, `sourcePortConstraint`, `targetPortConstraint` | ✅ | ✅ | Where shapes nearly touch each other, orthogonal connectors can take another way than in draw.io | [connector-outlines](spec/cases/connector-outlines), [connector-routes](spec/cases/connector-routes) |
| `loopStyle`, `routingCenterX`, `routingCenterY`, `portConstraintRotation`, `sourcePort`, `targetPort`, `fixedPointSpacing`, `labelPerimeter`, `trimCurve` | ❌ | ❌ | Connectors take the way that they have without these settings |  |
| Loose ends | ✅ | ✅ | Lines are left out if draw.io does not know where they end | [connector-ends](spec/cases/connector-ends) |
| Color, width and dashes | ✅ | ✅ |  | [connector-styles](spec/cases/connector-styles), [line-and-fill-styles](spec/cases/line-and-fill-styles) |
| Double lines, block arrows, wires, pipes, tapered lines, wedges and lightning flashes (`shape=link`, `flexArrow`, `arrow`, `wire`, `pipe`, `filledEdge`, `taperedArrow`, `wedgeArrow…`, `comm_link_edge`) | ✅ | ✅ | **Limit of PowerPoint**: all of them but `wire`, `pipe` and `filledEdge` are freeforms, which do not follow a shape that is moved. The arrowheads of these three are drawn as shapes, which do not follow it either | [connector-shapes](spec/cases/connector-shapes), [connector-filled-edges](spec/cases/connector-filled-edges), [connector-styles](spec/cases/connector-styles), [connector-bezier-shapes](spec/cases/connector-bezier-shapes), [connector-tapered-arrows](spec/cases/connector-tapered-arrows), [connector-pipe-arrows](spec/cases/connector-pipe-arrows) |
| Animated lines (`flowAnimation`, …) | 🚫 | 🚫 | **Limit of PowerPoint**: lines cannot move along their path |  |
| Arrowheads (`startArrow`, `endArrow`, `startFill`, `endFill`): classic, block, open, oval, diamond | ✅ | ✅ | **Limit of PowerPoint**: it has no hollow ones, and its diamonds are at another place. Those are drawn as shapes, which stay where they are when you move the line | [connector-arrows](spec/cases/connector-arrows), [connector-markers](spec/cases/connector-markers) |
| Arrowheads: entity relation (`ERone`, `ERmany`, …), cross, dash, async, circle, box, half circle, double block, Mermaid and SysML | ✅ | ✅ | **Limit of PowerPoint**: it has none of them, so they are drawn as shapes. They stay where they are when you move the line | [connector-markers](spec/cases/connector-markers) |
| Colors of arrowheads (`startFillColor`, `startStrokeColor`, `endFillColor`, `endStrokeColor`) | ✅ | ✅ | **Limit of PowerPoint**: arrowheads have the color of the line. Those with a color of their own are drawn as shapes | [connector-marker-colors](spec/cases/connector-marker-colors) |
| Size of arrowheads (`startSize`, `endSize`) | ✅ | ✅ | **Limit of PowerPoint**: it has three sizes, which grow with the line. The closest one is used, or a shape of the exact size if none is close | [connector-arrow-sizes](spec/cases/connector-arrow-sizes), [connector-arrows](spec/cases/connector-arrows), [connector-markers](spec/cases/connector-markers) |
| Default arrow | ✅ | ✅ | Connectors end with a classic arrowhead if their style names none | [connector-default-arrow](spec/cases/connector-default-arrow) |
| Labels | ✅ | ✅ | At the start, middle and end, with offsets and `rotation` | [connector-labels](spec/cases/connector-labels) |

## Settings without an effect on slides

These settings of draw.io only matter for editing, or draw.io has already applied them to the diagram: `allowArrows`, `autosize`, `autosizeGrid`, `backgroundOutline`, `bendable`, `childLayout`, `cloneable`, `collapsedPoints`, `collapsible`, `connectable`, `container`, `deletable`, `dropTarget`, `editable`, `fixedWidth`, `foldable`, `groupPadding`, `movable`, `outlineConnect`, `pointerEvents`, `recursiveResize`, `resizable`, `resizeHeight`, `resizeWidth`, `rotatable`, `snapToPoint`.

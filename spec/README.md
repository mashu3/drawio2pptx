# Shared test cases

Every version of the converter has to pass these tests. They check the two steps of a conversion separately:

```
input.drawio  ──(loader)──▶  model.json  ──(writer)──▶  slides.xml
```

| File | Content |
| --- | --- |
| `cases/<name>/input.drawio` | A diagram, which can be opened in draw.io |
| `cases/<name>/model.json` | The intermediate model: what to draw on each slide |
| `cases/<name>/slides.xml` | The size of the slides in EMU and the shapes on each of them (the content of `p:spTree`) |
| `cases/<name>/warnings.json` | The warnings of both steps, if there are any |
| `model.schema.json` | JSON schema of the model |
| `stencils.min.js` | Stencils in the file format of draw.io. They are made for these tests and contain nothing of draw.io |
| `shapes/*.js` | Shapes that are drawn in code, in the form of the scripts of draw.io. They are made for these tests, too |
| `limits.json` | For tests that replace values in the diagrams at random: these values, and the ranges of numbers that PowerPoint accepts |

The expected files show what the converter does now, which is not always what draw.io does. [FEATURES.md](../FEATURES.md) lists the differences.

## Rules

- The second step starts from `model.json`, not from the result of the first step.
- There is no network. Stencils come from `stencils.min.js`, scripts from `shapes`, and images from the web cannot be loaded.
- In `model.json`, properties with their default value are left out. Numbers may differ by a rounding error (1e-4, or 1e-6 of the value).
- In `slides.xml`, the order of attributes and the space between tags do not matter. Numbers may differ by 1.
- In `slides.xml`, `r:id` contains the address of the link and `r:embed` is always `image`, because the numbers of relations do not matter. The pixels of images are not compared.

## Changing the cases

Add a folder with an `input.drawio`, or edit an existing one, and write the expected files with the Python version:

```bash
python -m tests.spec_tools
```

Then make the [JavaScript version](../js/README.md) pass them. Look at the changes before you commit them, and link new cases in [FEATURES.md](../FEATURES.md).

## Comparing with draw.io

The tests above do not know what draw.io draws. This command compares pictures of the cases by draw.io and by PowerPoint. It needs a Mac with PowerPoint, Chrome, Node.js and `pdftoppm`, and `pip install -e ".[visual]"`:

```bash
python -m tests.visual
```

It writes a page with the pictures side by side, on which the differences are marked. The number of a case is the count of pixels that differ by more than 3 px or in their color. Cases that got worse since [scores.json](../tests/visual/scores.json) come first, and `--accept` remembers new results. Some differences are intended, such as pictures that cannot be loaded.

`python -m tests.visual.settings v33.0.0` lists the style settings of a new version of draw.io that FEATURES.md does not mention.

## Shapes that draw.io draws in code

[shapes.json](../drawio2pptx/stencil/shapes.json) (general shapes, Arrows and Basic) and [libraries.json](../drawio2pptx/stencil/libraries.json) (other libraries) describe them for all versions. Their keys are the names of the shapes in lower case. An entry that is only a text is another name for the shape of that name.

| Property | Content |
| --- | --- |
| `style` | Numbers from the style of the cell, with their default. `"left": "tabPosition=left"` is 1 if the style has that value (or one of several, separated by `\|`), and otherwise 0. `"right": "dirs~right\|x"` is 1 if it has one of them in a list. `"framed": "tileColor=?"` is 1 if it has any value but `none`. `"y": "tabHeight\|15"` gives a value another name |
| `let` | Values that are calculated in this order |
| `draw` | The drawing. Its parts are separated by spaces |
| `label` | What the label keeps free at the top, left, bottom and right |
| `bounded` | The same, but only with `boundedLbl=1` |

Expressions know `+ - * / ( ) < > <= >= ==`, `min`, `max`, `abs`, `sin`, `cos`, `tan`, `sqrt`, `floor`, `round`, `if(condition, yes, no)`, `clamp(value, most)`, and `corner(size)` for `arcSize`. They can use `w` and `h` (the size of the shape), `strokeWidth`, `rounded` (0 or 1), `radius` (of a rounded box, or 0), `arc` (of other round corners), `corner10`, `pi` and `tan30`.

| Command | Meaning |
| --- | --- |
| `M x y`, `L x y`, `Q x1 y1 x y`, `C x1 y1 x2 y2 x y`, `Z` | Path, as in SVG |
| `A rx ry large sweep x y` | Arc, as in SVG but without the rotation |
| `ARC x y rx ry from to`, `ARCBACK …` | Part of an ellipse, with angles from 0 to 1, and the way back |
| `P x y x y …`, `PL …` | Polygon or line whose corners are round if the style says so. A point that starts with `!` stays sharp |
| `R x y w h`, `RR x y w h radius`, `E x y w h` | Rectangle, rounded rectangle, ellipse |
| `F`, `S`, `FS` | Fill, draw the line, or both |
| `fillcolor c`, `strokecolor c` | `fill`, `stroke`, a color or the name of a style, which may have a default after a colon |
| `gradient c direction n` | Let the fill color change into this one towards `north`, `south`, `east` or `west`, with this opacity |
| `width n`, `dash n`, `save`, `restore` | Line width, dashes on (1) or off (0), and the state of all of these |
| `if n … else … end` | Draw only if the value is not 0 |
| `SHADE n … end` | Fill with black (n > 0) or white (n < 0) of this opacity, if n is not 0 |
| `USE name x y w h` | Another shape. The name can be one of a style that contains the name |
| `alpha n` | Opacity of what follows |
| `ICON name x y w h` | A shape of these files or a stencil of draw.io. `{prIcon\|default}` in the name is a value of the style. Nothing is drawn without a value. `ICON1` draws lines of 1 px |

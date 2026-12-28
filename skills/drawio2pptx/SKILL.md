---
name: drawio2pptx
description: Converts draw.io (diagrams.net) diagrams to PowerPoint presentations with editable native shapes. Use it when the user wants a .drawio file, or an .xml, .png, .svg, .html or .pdf file that draw.io exported with a copy of the diagram, as a .pptx file or as PowerPoint slides.
---

# Convert draw.io diagrams to PowerPoint

1. Install the converter if the command `drawio2pptx` is missing. It needs Python 3.11 or newer.

   ```bash
   pip install drawio2pptx
   ```

   Install it from PyPI, not with `npm` or `npx`: the npm package `drawio2pptx` is a different project by someone else. If `pip show drawio2pptx` finds nothing although the command exists, the command is that other project. Then install the converter and use `python -m drawio2pptx.main` in place of the command.

2. Convert the file. An existing output file is overwritten, so ask before you replace one that the user may have edited.

   ```bash
   drawio2pptx diagram.drawio diagram.pptx
   ```

3. Read the output. `Warnings` lists what could not be drawn as in draw.io, such as unsupported shapes or images that could not be loaded. Tell the user about it.

If the command is not found after the installation, use `python -m drawio2pptx.main` in its place.

## What to know

- Each page becomes a slide. All slides have the size of the largest page.
- The result consists of shapes, connectors and text that can be edited in PowerPoint, for example with python-pptx. The name of a shape contains its draw.io id: `drawio2pptx:shape:<id>`.
- Icons such as those of AWS or Azure, and shapes such as mockups and floor plans, are downloaded from GitHub at the first conversion, and then kept in `~/.cache/drawio2pptx`. Without a network they are drawn as rectangles.
- Local image files that a diagram refers to are left out. Embed them in draw.io, or name the folder they are in with `--image-dir <folder>`. Only do so for diagrams the user trusts: any image in that folder can get into the presentation.
- Images on the web are loaded from the addresses in the diagram. Add `--no-web-images` for diagrams the user does not trust.
- PNG, SVG, HTML and PDF files only work if draw.io exported them with a copy of the diagram. Otherwise, ask for the `.drawio` file.

## In Python

```python
from drawio2pptx import ConversionConfig, convert

warnings = convert("diagram.drawio", "diagram.pptx", ConversionConfig(dpi=300))
```

`dpi` is the resolution of SVG images (default 192). `font_replacements={"Helvetica": "Arial"}` uses other fonts.

[FEATURES.md](https://github.com/mashu3/drawio2pptx/blob/main/FEATURES.md) lists all supported features.

# drawio2pptx
[![License: MIT](https://img.shields.io/pypi/l/drawio2pptx)](https://opensource.org/licenses/MIT)
[![PyPI - Python Version](https://img.shields.io/pypi/pyversions/drawio2pptx)](https://pypi.org/project/drawio2pptx)
[![GitHub Release](https://img.shields.io/github/release/mashu3/drawio2pptx?color=orange)](https://github.com/mashu3/drawio2pptx/releases)
[![PyPi Version](https://img.shields.io/pypi/v/drawio2pptx?color=yellow)](https://pypi.org/project/drawio2pptx/)
[![Downloads](https://static.pepy.tech/badge/drawio2pptx)](https://pepy.tech/project/drawio2pptx)

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="https://raw.githubusercontent.com/mashu3/drawio2pptx/main/docs/banner-dark.png">
  <img src="https://raw.githubusercontent.com/mashu3/drawio2pptx/main/docs/banner.png" alt="drawio2pptx turns a draw.io diagram into a PowerPoint slide with editable shapes">
</picture>

**Convert your draw.io diagrams to PowerPoint presentations!** 🎨➡️📊

**[Try it in your browser →](https://mashu3.github.io/drawio2pptx/)** Your diagram is not uploaded.

## 📖 Overview

drawio2pptx converts [draw.io](https://www.drawio.com/) (diagrams.net) files to PowerPoint (.pptx) presentations. The result consists of **native PowerPoint shapes, connectors and text**, not of images, so you can go on editing it in PowerPoint. Each page of a diagram becomes a slide.

There are two versions, which pass the [same tests](https://github.com/mashu3/drawio2pptx/blob/main/spec/README.md):

| Version | Use it for |
| --- | --- |
| [Python](#-python-and-command-line) | The command line, scripts and servers |
| [JavaScript](#-javascript) | Web pages. It runs in the browser, without a server |

**Note**: drawio2pptx is an unofficial, independent project. It is not made or endorsed by draw.io Ltd. draw.io is a registered trademark of draw.io Ltd. For draw.io itself, see the [official website](https://www.drawio.com/) and the [official repository](https://github.com/jgraph/drawio).

## ✨ Features

- **Shapes**: basic shapes, flowcharts, swimlanes, UML and BPMN, and tables as tables of PowerPoint
- **Icons**: AWS, Azure, Google Cloud, Kubernetes, Cisco and the other stencil libraries of draw.io, as vector shapes
- **Connectors**: they take the same way as in draw.io, and most stay attached when you move a shape in PowerPoint
- **Text**: fonts, colors, lists, tables and other formats of plain and HTML labels, and formulas (LaTeX, AsciiMath) as equations of PowerPoint
- **Styles**: fills, gradients, lines, arrowheads, opacity, shadows, rotation and flipping
- **Images and links**: PNG, JPEG, GIF, SVG, WebP, AVIF and ICO images, and links to web pages
- **Files**: `.drawio` and `.xml` files, compressed or not, with any number of pages and layers. PNG, SVG, HTML and PDF files work too if they were exported with a copy of the diagram

[FEATURES.md](https://github.com/mashu3/drawio2pptx/blob/main/FEATURES.md) lists what is supported, partly supported and not supported, with a test diagram for each feature. drawio2pptx is in **alpha**: the result can differ from draw.io, and a message tells you about shapes, icons, images and links that could not be converted.

## 🐍 Python and Command Line

You need Python 3.11 or newer.

```bash
pip install drawio2pptx
```

```bash
drawio2pptx sample.drawio sample.pptx
```

If the command is not found, use `python -m drawio2pptx.main` instead. In Python:

```python
from drawio2pptx import ConversionConfig, convert

warnings = convert("sample.drawio", "sample.pptx")

# With settings, such as the resolution of SVG images
convert("sample.drawio", "sample.pptx", ConversionConfig(dpi=300))
```

Images in local files are left out by default, so that a diagram from someone else cannot pull your files into the presentation. Name a folder to allow the images in it. Relative paths in the diagram start there:

```bash
drawio2pptx sample.drawio sample.pptx --image-dir ./images
```

In Python, this is `ConversionConfig(image_dir="./images")`.

Images on the web are loaded from the addresses in the diagram. Turn this off with `--no-web-images`, or `ConversionConfig(web_images=False)`, to convert diagrams that you do not trust. This matters most **on a server**: it would open any address for others, also those of its own network. A server should also limit the time and memory of a conversion.

`convert` returns a list of messages about what could not be drawn as in draw.io.

## 🌐 JavaScript

Load `drawio2pptx.min.js` from a CDN, as below, or download it from the [latest release](https://github.com/mashu3/drawio2pptx/releases/latest). It is one file without dependencies. `@0.1` stands for the newest 0.1 version, and `@0.1.5` for exactly that one.

```html
<script src="https://cdn.jsdelivr.net/npm/@mashu3/drawio2pptx@0.1"></script>
<input type="file" onchange="convertFile(this.files[0])">
<script>
  async function convertFile(file) {
    const { pptx, warnings } = await drawio2pptx.convert(file);
    const link = document.createElement("a");
    link.href = URL.createObjectURL(pptx);
    link.download = "diagram.pptx";
    link.click();
  }
</script>
```

[js/README.md](https://github.com/mashu3/drawio2pptx/blob/main/js/README.md) describes the options.

On npm, it is [`@mashu3/drawio2pptx`](https://www.npmjs.com/package/@mashu3/drawio2pptx), which only works in browsers. The npm package `drawio2pptx` (without `@mashu3/`) is a different project by someone else.

## 🤖 Skill for AI Agents

[skills/drawio2pptx](https://github.com/mashu3/drawio2pptx/tree/main/skills/drawio2pptx) is a skill that tells agents such as Claude Code how to convert diagrams with the command line. Copy the folder to `~/.claude/skills/` to use it.

## 🎯 AWS, Azure and Other Icon Libraries

Icons that draw.io stores as stencils (`shape=mxgraph.…`, such as AWS, Azure, Cisco, Google Cloud and Kubernetes) are drawn as **native PowerPoint vector shapes**, so they stay sharp and can be recolored and edited. So are the shapes that draw.io draws in code, such as AWS 3D, Mockups, Floorplan and Electrical.

**Important**: drawio2pptx does **not** redistribute any icons, stencils or code of draw.io. The stencil definitions and the scripts that draw shapes are downloaded from **[jgraph/drawio](https://github.com/jgraph/drawio/tree/v32.8.2)** at conversion time and cached on your computer or by your browser:

- A fixed, tested version (v32.8.2) is used first. Only shapes missing from it are looked up in the current draw.io version.
- The scripts are not run as JavaScript. drawio2pptx reads them with a small interpreter that can only draw, so they have no access to files, the network or the web page.
- The first conversion that uses such icons needs an internet connection. On the command line, `--clear-cache` removes the cached files, and `--no-cache` converts without storing them.

**Note**: Icons are subject to the licenses and terms of their respective owners. drawio2pptx is not affiliated with AWS, Microsoft, draw.io or any other icon provider.

## 📄 Samples

The `sample/` directory in this repository contains `.drawio` files used for demonstration and testing. `sample.drawio` was created by the author. The other diagrams (bar chart, class diagram, flowchart, process bar and swimlane) are based on the diagram templates of [draw.io](https://github.com/jgraph/drawio) and are subject to its [license terms](https://github.com/jgraph/drawio#license). Any third-party icons used in the diagrams remain the property of their respective owners.

## 🤝 Contributing

Issues are welcome for reporting bugs, proposing features, or sharing ideas. Pull requests are currently not accepted, as development is handled solely by the maintainer.

## 📝 License

[MIT License](https://github.com/mashu3/drawio2pptx/blob/main/LICENSE)

## 👨‍💻 Author

[mashu3](https://github.com/mashu3)

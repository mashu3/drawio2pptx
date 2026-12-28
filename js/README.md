# drawio2pptx for browsers

A port of the converter to TypeScript. It runs in the browser: diagrams are not uploaded, and only stencils, scripts for shapes and images that a diagram refers to are downloaded. `npm run build` bundles it into one file without dependencies, `dist/drawio2pptx.min.js`. Each [release](https://github.com/mashu3/drawio2pptx/releases) has this file, too.

The npm package `@mashu3/drawio2pptx` contains this file as well, so web pages can load it from a CDN. It only works in browsers, not in Node.js. For the command line, use the [Python version](https://pypi.org/project/drawio2pptx/). The npm package `drawio2pptx` (without `@mashu3/`) is a different project by someone else.

**Note**: drawio2pptx is an unofficial, independent project. It is not made or endorsed by draw.io Ltd. draw.io is a registered trademark of draw.io Ltd.

```html
<script src="https://cdn.jsdelivr.net/npm/@mashu3/drawio2pptx@0.1"></script>
<script>
  async function convertFile(file) {
    const { pptx, warnings } = await drawio2pptx.convert(file);
    console.log(URL.createObjectURL(pptx), warnings);
  }
</script>
```

`convert(source, options)` takes the content of a `.drawio` or `.xml` file, or of a PNG, SVG, HTML or PDF file that contains a copy of its diagram, as a string, `Blob` or `ArrayBuffer`. `pptx` is a `Blob`, and `warnings` has a message for everything that could not be drawn as in draw.io. If the file has no diagram, it throws an error with the name `NoDiagramError`.

| Option | Default | Meaning |
| --- | --- | --- |
| `dpi` | `192` | Resolution of SVG images |
| `fontReplacements` | `{}` | Fonts to use instead of others, for example `{ Helvetica: "Arial" }` |
| `webImages` | `true` | Whether images are loaded from the addresses in a diagram |
| `download` | uses `fetch` | Function that returns the content of a URL as a `Promise<Uint8Array>` |

## Development

You need Node.js 22 or newer, and Google Chrome for the tests.

```bash
npm ci
npm run check   # types
npm test        # builds the file and runs the tests in Chrome
npm run site    # puts the files of the live demo into dist/site
```

The folders and files have the same names as those of the [Python version](../drawio2pptx). Both have to pass the test cases in [spec/](../spec/README.md), so change them together.

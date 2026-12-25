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

The expected files show what the converter does now, which is not always what draw.io does. [FEATURES.md](../FEATURES.md) lists the differences.

## Rules

- The second step starts from `model.json`, not from the result of the first step.
- There is no network. Stencils come from `stencils.min.js`, and images from the web cannot be loaded.
- In `model.json`, properties with their default value are left out. Numbers may differ by a rounding error (1e-4, or 1e-6 of the value).
- In `slides.xml`, the order of attributes and the space between tags do not matter. Numbers may differ by 1.
- In `slides.xml`, `r:id` contains the address of the link and `r:embed` is always `image`, because the numbers of relations do not matter. The pixels of images are not compared.

## Changing the cases

Add a folder with an `input.drawio`, or edit an existing one, and write the expected files with the Python version:

```bash
python -m tests.spec_tools
```

Then make the [JavaScript version](../js/README.md) pass them. Look at the changes before you commit them, and link new cases in [FEATURES.md](../FEATURES.md).

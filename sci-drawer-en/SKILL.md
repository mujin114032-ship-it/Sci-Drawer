---
name: sci-drawer-en
description: Create or edit scientific figures as individually editable PowerPoint objects on Windows. Use for research diagrams, neural network architectures, flowcharts, data plots, multi-panel figures, redrawing references, MathType equations, sizing text for Word, and organizing figures by project in Sci-Drawer.pptx. Use this English edition for English requests or when explicitly selected.
---

# Sci-Drawer (English)

Use the user's requested destination, project name, language, layout, fonts, and file format. By default, create one editable figure per slide in `Sci-Drawer.pptx` on the user's Windows desktop. Keep temporary scripts, previews, and backups in the task's `work` folder. For questions and skill maintenance, leave the figure deck unchanged.

## Plan the figure

- Identify the project from the request, manuscript, project files, or existing section names. If it remains unclear, ask for the project name and continue with a standalone draft. Avoid inferring it from a generated folder name, timestamp, or figure title.
- Treat the full slide as the export boundary. Leave narrow, even margins. Use a white background, a few consistent colors, aligned elements, and clear arrow directions. For complex diagrams, pair an overview with selected details. Keep panel labels and titles short. Keep project names and figure titles in section names and slide tags. Omit presentation headers, page numbers, decorative elements, and footer notes.
- Build shapes, labels, feature maps, operators, callouts, and connectors with desktop PowerPoint COM or native DrawingML. Assign meaningful names in the Selection Pane (**Alt + F10**). Group related objects while preserving individual edits. Attach connectors with `ConnectorFormat.BeginConnect` and `EndConnect` where possible. Move a component in a test copy to check the anchors. Keep equations independently editable.
- Prefer native PowerPoint charts with embedded Excel data. Preserve calculations, units, statistical definitions, and the actual architecture. Verify **Edit Data**. Keep photos and measured raster data replaceable, with separate editable scale bars, labels, and arrows. Report any components that must remain raster images. Use simulated data only for examples and identify it clearly.

## Size text for the manuscript

Use Python 3.9 or later with `pywin32` and `lxml`, and desktop PowerPoint. Resolve `<scripts>` below to the absolute path of the `scripts` directory beside this file. Inspect the target deck and MathType registration before drawing.

```powershell
python -B -X utf8 "<scripts>/figures.py"
```

The helper reads the slide dimensions and section names. New decks default to 960 × 540 points. Preserve the dimensions of existing decks.

1. Aim for **12 pt** body text when the entire slide is inserted at the intended width in Word. Use the manuscript's actual single-column or full-width figure size when available. Pass millimeters via `--word-mm` for inspection and `word_mm` in `draft()`. The helper calculates `12 × slide width in points / final figure width in points`.
2. Otherwise, the helper starts a separate Word instance, measures the first text column in a new blank document, and closes it without saving. If measurement fails, use the manuscript template or ask for the intended figure width.
3. Use the returned `pt` value for labels, legends, ticks, and the main equation size. Make titles slightly larger if useful. Disable automatic text shrinking. Shorten labels, wrap text, rearrange panels, or split dense figures before reducing type size. Inspect the whole slide at its final size.
4. Use Times New Roman for English and numerals, and SimSun for Chinese, including mixed text and charts. Set `NameAscii` and `NameFarEast` separately, or use `a:latin` and `a:ea`. Keep math fonts suitable for equations.
5. If `width_source` is `word_default_column` and the figure uses the measured size, you may say “Font sizes have been calibrated using the Word settings on your computer.” Include the assumed figure width. For `specified_width`, report the supplied width instead. Resizing the figure in Word scales the text proportionally.

## Create a one-slide draft

Add the absolute scripts directory to the working Python script's import path. Use a fresh output name. Coordinates are in points. Adapt this example to the actual layout.

```python
from pathlib import Path
import json
import sys

sys.path.insert(0, r"<scripts>")
from figures import draft, label

Path("work").mkdir(exist_ok=True)
with draft("work/figure.pptx") as (slide, cfg):
    w, h = cfg["width"], cfg["height"]
    box = slide.Shapes.AddShape(1, .2*w, .1*h, .6*w, .14*h)
    box.Fill.ForeColor.RGB = 0xF7EBDC
    label(box, "Feature fusion", cfg["pt"], "Fusion block")
```

For a custom deck, pass the same path to `target` in `draft()` and `--target` when appending. When editing an existing slide, work from a backup of the latest version and preserve the user's manual changes. Update the requested slide in place if asked. Use the append workflow for new figures.

## Add equations

Prefer editable MathType OLE objects. Check registration of `Equation.DSMT4` and find a trusted `MathPage.wll` matching the PowerShell process architecture. For a custom installation, pass its full path with `-Library`.

Use a UTF-8 JSON array with an object name, TeX, center coordinates, and target point size. Continue the example above with:

```python
eq = {"name": "Mean", "x": w/2, "y": h/2, "pt": cfg["pt"]}
items = [dict(eq, tex=r"y=\frac{a+b}{2}")]
Path("work/eq.json").write_text(json.dumps(items), encoding="utf-8")
```

Run the helper in a fresh PowerShell process. Use a new output path. Set `-FullPt` to the actual **Full** size in MathType if it differs from the 12 pt default.

```powershell
pwsh -NoProfile -File "<scripts>/mathtype.ps1" -Source work/figure.pptx -Output work/formula.pptx -Equations work/eq.json
```

If MathType is unavailable, ask whether it is installed and whether the user wants to install it or use PowerPoint's built-in equations. Locate and retry an existing installation. Obtain explicit permission before installing software. If the user skips installation, use native Office Math (OMML). While waiting for a reply, continue with a native-equation draft.

For the native helper, replace `tex` with a `mathml` string containing one `math` element in the MathML namespace. Retain `name`, `x`, `y`, and `pt`. Add box width `w` and height `h` in points. If necessary, supply the local Office `MML2OMML.XSL` path as the last argument.

```powershell
python -B "<scripts>/native_math.py" work/figure.pptx work/native.pptx work/eq-native.json
```

Reopen the result in PowerPoint. Check content, size, alignment, and editability before and after import. Images, outlined text, and literal TeX do not provide editable equations.

## Append and verify

Use the finished one-slide file as `--source`. Skip merging when the user requests only a standalone file. This example creates a preview copy:

```powershell
python -B -X utf8 "<scripts>/figures.py" --source work/formula.pptx --project "Cell Segmentation" --title "Feature fusion"
```

- Review `preview.png` in the returned `review-*` directory. If the user requested a review, wait for approval. To complete an authorized append, run the command with `--commit`. For multiple figures, process them in order and read the latest deck each time.
- The helper creates a missing deck, appends to the end of the matching section, or creates a section named after the project. It preserves slide order and places previously unsectioned slides under **Existing slides**. It sets the slide name and the `PROJECT` and `FIGURE` tags.
- The helper imports into a working copy, saves, reopens, and verifies it before updating the destination. Keep backups and private drafts in the review directory. If the deck is open, has changed, or contains duplicate section names, protect the latest version and the draft. Resolve the conflict before retrying and check for duplicate slides.
- Inspect the final preview for clipping, overlap, and legibility. Check the project section, slide number, editable components, charts, and equations. Report the section, slide number, equation format, and any limitations. For a separate preview, export the full slide as PNG or PDF and retain the editable PPTX.

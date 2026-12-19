---
name: sci-drawer-en
description: Create or edit scientific figures as individually editable PowerPoint objects on Windows. Use for research diagrams, neural network architectures, flowcharts, data plots, multi-panel figures, selecting a style from published figures, redrawing references, MathType equations, sizing text for Word, and organizing figures by project in Sci-Drawer.pptx. Use this English edition for English requests or when explicitly selected.
---

# Sci-Drawer (English)

Use the user's requested destination, project name, language, layout, fonts, and file format. By default, create one editable figure per slide in `Sci-Drawer.pptx` on the user's Windows desktop. Keep temporary scripts, previews, and backups in the task's `work` folder. For questions and skill maintenance, leave the figure deck unchanged.

## Choose a visual style before drawing

For a new figure or a full redesign, show figures from published papers and wait for the user's choice before creating a PowerPoint draft. Skip selection for local edits, an existing style choice, a supplied style reference, or an explicit request to draw immediately. A sketch that describes content alone does not establish the style. Skip the drawing workflow for questions and skill maintenance.

### 1. Identify the figure from context

Read the current request and attachments first, then consider the conversation and any relevant available memories. Summarize the subject, key relationship, and figure type in one sentence. Prioritize the current request. Search immediately when the intent is clear. Ask one focused question only when an ambiguity would change the composition. For example, satellite intercalibration may call for a viewing geometry diagram to show two satellites observing the same area, or a flowchart to show how matched samples are selected.

### 2. Find and verify papers

- Combine public subject terms, method names, and figure types in search queries such as `satellite intercalibration collocation workflow`. Keep unpublished text, data, and project details out of queries. If the user rules out browsing, use only available materials.
- Prefer papers in top-tier journals or leading conferences in the same field with the same figure type and comparable information density. If options are scarce, expand to adjacent topics while preserving the figure type and key relationships. Do not substitute a results plot for a methods diagram.
- Apply the user's requested ranking system or venue list. Otherwise, for journals, use Zone 1 in the Chinese Academy of Sciences (CAS) broad subject categories and cite the edition, subject, and evidence. Report JCR Q1 separately. For conferences, verify standing in the field, official proceedings, year, and track. Distinguish main conference papers from workshop papers. Include only verified matches.

### 3. Show original figures and wait for a choice

Open an accessible paper PDF or publisher figure page. Check the figure number and caption. Capture the complete figure or a clearly identified panel, retaining essential legends and labels. Check cropping and legibility. Save each image with its identifier and source in the task's `work/references/` folder without overwriting earlier batches. Show the actual crops inline. Avoid link-only lists, full-page thumbnails, and generated substitutes.

By default, present three visually distinct layouts labeled A, B, and C. Adjust the count on request. For each option, show the letter, defining visual feature, and image, followed by the paper title, venue, year, figure number, original link, and verification evidence. Explain the main benefit and tradeoff in one sentence. Recommend one option for this figure.

- Let the user pick a letter, mix features, request another batch, or delegate the choice. Exclude previously shown figures from new batches. When explicitly asked to choose, explain the selection and proceed.
- If fewer options qualify, show only those available. If none can be shown, explain why and offer to use a supplied reference, broaden the criteria, or apply the default style.
- **Stop here until the choice is settled. Do not create a draft or change the deck while waiting.** Keep style selection separate from approval of the finished figure.

### 4. Apply the choice in PowerPoint

Record the choice, sources, reading order, grouping, detail panels, color meanings, line styles, and label hierarchy for this task. For “A's layout with C's colors,” follow A's panel arrangement and reading order, then assign C's colors according to the roles of the user's modules. Carry these decisions into revisions unless the user requests a change.

Organize the figure around the user's actual methods, data, and causal relationships. Use the native PowerPoint objects described below, preserving the required figure width, fonts, and editability. Never paste the reference screenshot into the finished figure or import modules, connections, parameters, or conclusions specific to the reference paper.

## Plan the figure

- Identify the project from the request, manuscript, project files, or existing section names. If it remains unclear, ask for the project name. Continue with a standalone draft once style selection is complete or skipped. Avoid inferring it from a generated folder name, timestamp, or figure title.
- Treat the full slide as the export boundary. Leave narrow, even margins. Follow the selected style. Default to a white background and a limited palette. Align elements and make arrow directions clear. For complex diagrams, pair an overview with selected details. Keep panel labels and titles short. Keep project names and figure titles in section names and slide tags. Omit presentation headers, page numbers, decorative elements, and footer notes.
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

If MathType is unavailable, ask whether it is installed and whether the user wants to install it or use PowerPoint's built-in equations. Locate and retry an existing installation. Obtain explicit permission before installing software. If the user skips installation, use native Office Math (OMML). Once drawing has begun, continue with a native-equation draft while waiting for the MathType decision.

For the native helper, replace `tex` with a `mathml` string containing one `math` element in the MathML namespace. Retain `name`, `x`, `y`, and `pt`. Add box width `w` and height `h` in points. If necessary, supply the local Office `MML2OMML.XSL` path as the last argument.

```powershell
python -B "<scripts>/native_math.py" work/figure.pptx work/native.pptx work/eq-native.json
```

Reopen the result in PowerPoint. Check content, size, alignment, and editability before and after import. Images, outlined text, and literal TeX do not provide editable equations.

## Review the figure

Preview the draft at the final manuscript width. Compare its layout, colors, connections, and labels with the chosen style. Check the actual modules, connections, data, and units against the user's materials. If the reference is too dense, prioritize legibility and editability and explain any necessary adjustments. Review standalone figures as well.

## Append and verify

Use the finished one-slide file as `--source`. Skip merging when the user requests only a standalone file. This example creates a preview copy:

```powershell
python -B -X utf8 "<scripts>/figures.py" --source work/formula.pptx --project "Cell Segmentation" --title "Feature fusion"
```

- Review `preview.png` in the returned `review-*` directory. If the user requested a review, show the draft preview and wait for approval. Selecting a style does not approve the finished figure. To complete an authorized append, run the command with `--commit`. For multiple figures, process them in order and read the latest deck each time.
- The helper creates a missing deck, appends to the end of the matching section, or creates a section named after the project. It preserves slide order and places previously unsectioned slides under **Existing slides**. It sets the slide name and the `PROJECT` and `FIGURE` tags.
- The helper imports into a working copy, saves, reopens, and verifies it before updating the destination. Keep backups and private drafts in the review directory. If the deck is open, has changed, or contains duplicate section names, protect the latest version and the draft. Resolve the conflict before retrying and check for duplicate slides.
- Inspect the final preview for clipping, overlap, and legibility. Check the project section, slide number, editable components, charts, and equations. Report the section, slide number, equation format, and any limitations. For a separate preview, export the full slide as PNG or PDF and retain the editable PPTX.

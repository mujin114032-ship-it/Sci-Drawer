# Sci-Drawer

[简体中文](README.md) · **English**

Sci-Drawer is a Codex skill for creating scientific figures with native PowerPoint objects. You can edit individual shapes, connectors, labels, and equations. Charts can keep their data in embedded Excel workbooks.

By default, Sci-Drawer saves one figure per slide in `Sci-Drawer.pptx` on your Windows desktop and groups slides into sections by project.

## Example: Multi-scale attention network for cell segmentation

[![A four-stage encoder and decoder with gated skip connections. Two detail panels show the multi-scale residual block and the squeeze-and-excitation gate.](examples/segmentation-network.png)](examples/segmentation-network.png)

**[Download the editable PowerPoint file (.pptx)](https://github.com/mujin114032-ship-it/Sci-Drawer/raw/refs/heads/main/examples/segmentation-network.pptx)** · [View the full-size image](examples/segmentation-network.png)

Open the file in PowerPoint for Windows and press **Alt + F10** to open the Selection Pane. Try moving a feature map, adjusting a connector, or selecting a single cell outline within a group to change its color. With MathType installed, double-click any of the seven embedded equations and symbols to edit it.

- **a** shows a U-Net–style encoder and decoder with gated skip connections.
- **b** shows three parallel convolutions with different dilation rates. The block concatenates their outputs, applies a 1 × 1 convolution, and adds the input through a residual connection.
- **c** shows how a squeeze-and-excitation (SE) gate weights each feature channel.

The cells and segmentation mask are vector illustrations. The architecture and parameter values illustrate how to draw the network. They do not reproduce a specific paper’s full model or experimental results. See the [references](#references) for the methods and visual conventions.

## Example prompt

> Use `$sci-drawer-en` to draw an encoder–decoder diagram for my “Cell Segmentation” project. The figure will be 150 mm wide in the manuscript. Show me a preview before adding it to the project.

For new figures and full redesigns, Sci-Drawer uses the current materials, conversation, and relevant memories to identify the figure type. It searches for similar figures in CAS Zone 1 journals (broad subject categories) or leading conferences. By default, it shows three original figures with distinct layouts and sources, or fewer if fewer can be verified. Online search requires web access and a way to view the original figures.

You can say “Use A’s layout with C’s colors,” “Show me another set,” or “Choose for me.” Once the style is settled, Sci-Drawer draws editable PowerPoint objects using your methods and data. If you requested a preview, it still waits for your approval before adding the figure to the deck. Local edits, an established style, or an explicit request to draw immediately skip selection.

Sci-Drawer uses SimSun for Chinese text and Times New Roman for English text and numerals. It embeds MathType equations by default. If it cannot find MathType, it asks whether you want to install it. If you skip installation, it uses PowerPoint’s built-in equation editor.

## Font sizing for Word

Sci-Drawer aims for **12 pt text** when you insert the entire slide as a figure in Word. For the closest match, specify the final figure width in your manuscript.

If you omit the width, Sci-Drawer opens a blank Word document on your computer, measures the first text column, and closes the document without saving it. It uses that measurement and the slide width to calculate the PowerPoint font size. After successful calibration and layout, it can report:

> **Font sizes have been calibrated using the Word settings on your computer.**

If automatic measurement fails, supply the intended figure width in millimeters. Resizing the figure in Word also scales the text.

## Requirements and installation

You’ll need Windows, the desktop version of PowerPoint, and Python 3.9 or later with `pywin32` and `lxml`.

| Feature | Requirement |
| --- | --- |
| Automatic font calibration | Word desktop |
| Editing embedded chart data | Excel |
| Creating and editing MathType equations | MathType and a `MathPage.wll` matching the PowerShell process architecture (32-bit or 64-bit) |
| Running the MathType helper | PowerShell (`pwsh`) |
| Converting MathML to native PowerPoint equations | Office’s `MML2OMML.XSL` stylesheet |

1. Copy the [sci-drawer-en](sci-drawer-en/) folder into your Codex skills directory. The default destination is `~/.codex/skills/sci-drawer-en`.
2. Start a new Codex conversation and invoke `$sci-drawer-en`.

See the [English skill instructions](sci-drawer-en/SKILL.md) for the full workflow. For Chinese instructions and prompts, choose the [Chinese edition](sci-drawer/) and invoke `$sci-drawer`. Each folder includes its own scripts, so you only need one edition.

## Inspect the deck and preview changes

From the repository root, run the following command to inspect the deck and calculate the font size using Word. If the deck does not exist yet, the command uses the default slide dimensions without creating a file.

```powershell
python -B -X utf8 sci-drawer-en/scripts/figures.py
```

To set a 150 mm figure width or work without Word, run:

```powershell
python -B -X utf8 sci-drawer-en/scripts/figures.py --word-mm 150
```

When adding a slide, the script creates a preview copy by default. It updates the destination deck only when you pass `--commit`. Keep `review-*` folders out of public repositories. They may contain previous versions of your deck, drafts, and previews.

## References

1. **Encoder, decoder, and skip connections (a)**  Ronneberger, O., Fischer, P. & Brox, T. [U-Net: Convolutional Networks for Biomedical Image Segmentation](https://arxiv.org/abs/1505.04597). *MICCAI*, 2015.
2. **Multi-scale atrous convolution (b)**  Chen, L.-C., Papandreou, G., Schroff, F. & Adam, H. [Rethinking Atrous Convolution for Semantic Image Segmentation](https://arxiv.org/abs/1706.05587). *arXiv:1706.05587*, 2017.
3. **Residual connection (b)**  He, K., Zhang, X., Ren, S. & Sun, J. [Deep Residual Learning for Image Recognition](https://openaccess.thecvf.com/content_cvpr_2016/papers/He_Deep_Residual_Learning_CVPR_2016_paper.pdf). *CVPR*, 2016.
4. **Channel attention (a, c)**  Hu, J., Shen, L. & Sun, G. [Squeeze-and-Excitation Networks](https://openaccess.thecvf.com/content_cvpr_2018/papers/Hu_Squeeze-and-Excitation_Networks_CVPR_2018_paper.pdf). *CVPR*, 2018.
5. **Feature map dimensions (a)**  Andersson, T. R. et al. [Seasonal Arctic sea ice forecasting with probabilistic deep learning](https://doi.org/10.1038/s41467-021-25257-4). *Nature Communications* **12**, 5124 (2021). Figure 1 inspired the way this example labels feature map counts and spatial resolution.

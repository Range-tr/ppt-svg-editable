<p align="center"><img src="docs/images/banner-en.png" alt="PPT SVG Editable: turn SVG figures into text, lines and shapes you can edit right on the slide" width="100%"></p>

<p align="center">
<a href="LICENSE"><img alt="License: Apache 2.0" src="https://img.shields.io/badge/license-Apache_2.0-12A594?style=flat-square"></a>
<img alt="PowerPoint: 2019 or later" src="https://img.shields.io/badge/PowerPoint-2019_or_later-F4603E?style=flat-square">
<img alt="Platform: Windows" src="https://img.shields.io/badge/platform-Windows-2B4690?style=flat-square">
</p>

<p align="center"><a href="README.md">简体中文</a> · <b>English</b><br><br><a href="#install">Install</a> · <a href="#use">Use</a> · <a href="https://range-tr.github.io/ppt-svg-editable/?lang=en">Watch the video</a> · <a href="#reporting-a-problem">Report a problem</a> · <a href="CONTRIBUTING.md">Contribute</a></p>

PPT SVG Editable is a PowerPoint add-in that lets you edit **existing SVG figures** right on the slide. Paste an SVG, click one button, and it becomes separate text, lines and shapes that still look like the original. It works with figures exported from programs such as OriginLab Origin, draw.io, Matplotlib, Illustrator and Inkscape, and with SVG files downloaded from the web.

> **It does not turn images into SVG.** Vectorizer tools trace a PNG or JPG into an SVG. This add-in starts from an SVG and turns it into objects you can edit in PowerPoint. If you only have a PNG or JPG, trace it with one of those tools first and paste the SVG. Traced lettering usually ends up as shapes, so it cannot be retyped as text.

[![Demo: editing an Origin plot, a draw.io diagram and several illustrations, then figures from 15 programs](docs/demo.webp)](https://range-tr.github.io/ppt-svg-editable/?lang=en)

<p align="center"><a href="https://range-tr.github.io/ppt-svg-editable/?lang=en"><b>Watch with sound (85 s, plays in your browser)</b></a></p>

## How it works

![1. Make Editable. 2. Select Similar. 3. Edit as usual. 4. Combine to SVG.](docs/images/workflow-en.png)

One picture becomes many separate parts. This cell turns into more than 430 objects, and you can select, move and edit each one on its own. Labels stay text, so you can retype them.

![The same cell before converting, selected as one picture, and after converting, with all 431 objects selected](docs/images/parts-en.png)

Everything is converted on your computer. Your SVG files are not uploaded or changed. The add-in goes online only when you click **Check for Updates**.

## Edit draw.io diagrams in place

Export an SVG from draw.io, paste it on a slide and choose **Make Editable**. You can then change every box, arrow and label without going back to draw.io to export again. Bold text, font sizes, colors and centering are kept, and the "Text is not SVG" notice does not appear.

![The same draw.io diagram: one picture after pasting, and 72 objects after converting, with one label renamed and three boxes recolored](docs/images/drawio-en.png)

## Figures from many sources

Charts, flowcharts, illustrations, formulas, molecules and even sheet music can be converted. These 15 figures come from 15 different programs. The number shows how many objects you can edit in each one.

![Figures from 15 programs with their object counts: Origin, Matplotlib, Plotly, ECharts, Vega-Lite, draw.io, Mermaid, Graphviz, Excalidraw, D3.js, Adobe Illustrator, Inkscape, MathJax, RDKit and abcjs](docs/images/sources-en.png)

Figures from PlantUML, ggplot2, gnuplot, LibreOffice, Tableau, QGIS, ChemDraw, TikZ and others have been checked too. Compressed `.svgz` files can also be imported.

**Figures taken from a paper in PDF form** often keep only the outlines of their letters, so the text cannot be retyped in other programs either. This add-in recognizes those outlines and turns each word or line into one text box. Characters it cannot recognize keep their shape and look the same.

**An SVG traced from a PNG or JPG** is often one single path, so you can only move or recolor the whole picture. This add-in splits it where the parts do not touch, so you can select each word, box and line on its own. Traced lettering stays a shape and cannot be retyped as text.

## Why not the built-in conversion?

PowerPoint can already convert an SVG with *Convert to Shape*, but the result often needs a lot of repair. This add-in runs that same conversion and then corrects what goes wrong. Figures exported from Origin show the biggest difference: the built-in conversion enlarges the text several times and piles it up.

![Three figures, each shown as the original, after the built-in conversion and with this add-in](docs/images/comparison-en.png)

| After the built-in conversion | With this add-in |
|---|---|
| Text can be clearly too small, or several times too large | Font sizes match the original |
| Some superscripts and subscripts are swapped | They point the right way |
| Text in draw.io and Mermaid figures loses its bold type, color and centering, turns into bitmaps or black boxes, or disappears | All of the text is there with its style, ready to edit |
| One label may be split into several boxes | Adjoining pieces become one text box |
| Text saved as outlines leaves every letter as a separate shape | It is recognized, and each word or line becomes one text box |
| `±`, `°`, `×` and similar characters may switch to another font | They keep the font of the surrounding text |
| Round gradients turn into one flat color, and other gradients are stretched to the wrong place | Colors, direction and position match, and they stay editable PowerPoint gradients |
| Pattern fills and arrowheads disappear, and the transparency of a group is lost | They are kept |
| Shadows, blurs, masks and blend modes disappear or turn into black boxes | They look like the original. These effects become pictures, and the rest of the figure stays editable |
| Clipped content shows again, such as curves outside the axes or a photo outside its round window | It stays clipped as in the original |
| A line that is thick in one direction and thin in the other becomes the same width everywhere | It keeps its shape |
| The figure shifts when the canvas does not start at 0,0, is slightly enlarged when its size is not a whole number, and lines drift by up to about 0.5 pt | Everything stays in place, also when the picture is rotated or flipped |
| Everything sits inside nested groups | Every object is separate, named and selected |
| A confirmation box appears each time, and a second one for complex figures | They are answered for you (you are still asked above 6,000 shapes) |

## Install

You need Windows and desktop PowerPoint 2019 or later, 64-bit or 32-bit. Administrator rights are not required.

1. Open the [release page](../../releases/latest), download `ppt-svg-editable-<version>.zip` and unzip the whole folder.
2. Save your work and close PowerPoint.
3. Double-click **`Install.cmd`** in the unzipped folder.
4. Open PowerPoint. A new **SVG Editable** tab appears on the ribbon.

The script copies one DLL to `%LOCALAPPDATA%\PptSvgEditable` and registers it for your Windows account only. Changed shortcut keys and the interface language are saved in the registry under `HKEY_CURRENT_USER\Software\PptSvgEditable`. To remove everything, close PowerPoint and double-click **`Uninstall.cmd`**.

**To update**, click **Check for Updates** on the **SVG Editable** tab. If there is a new version, click **Update now** and reopen PowerPoint. Version 1.1.0 and earlier do not have this button: close PowerPoint, download the new version and double-click `Install.cmd` again. Your settings are kept either way.

Windows may warn that the publisher is unknown, because the files are not signed. Both are short text files that you can open in Notepad to check. To go on, choose **Run**, or **More info → Run anyway**.

If you prefer PowerShell, or double-clicking is blocked on your computer, run this in the unzipped folder:

```powershell
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

If every program on your computer runs as administrator (UAC is off, or you use the built-in Administrator account), Windows ignores add-ins installed for one user. The script notices this and installs for all users in `Program Files` instead. To choose that yourself, add `-AllUsers` to the command above and run it as administrator.

## Use

1. **Put the SVG on a slide.** Copy the SVG file in its folder and press `Ctrl+V` on the slide. You can also drag it in, or pick it with **Import SVG**. It arrives as one complete picture that you can move and resize.
2. **When you want to edit it**, select the picture and choose **Make Editable**. Click an empty area, then click the object you want to change.
3. **To turn it back into one picture**, click any object in the figure and choose **Combine to SVG**.

| Button | What it does |
|---|---|
| **Import SVG** | Picks one or more SVG files and places them on the slide as complete pictures |
| **Make Editable** | Converts the selected SVG. It can also fix oversized text in a figure you converted earlier with *Convert to Shape* |
| **Combine to SVG** | Turns the pieces back into one SVG picture. Select any one object of the figure, or several objects to combine only those |
| **Select Similar** | Selects everything on the slide that matches the selected object: text by size and color, lines and shapes by color and weight |
| **Object List** | Opens PowerPoint's selection pane, where each object is listed by name |
| **Shortcuts** | Shows and changes the shortcut keys |
| **Language** | Sets the language of the add-in: same as PowerPoint, Chinese or English. It changes at once |
| **Check for Updates** | Looks for a newer version on GitHub and can install it for you |

| Default shortcut | Command |
|---|---|
| `Ctrl+Alt+U` | Make Editable |
| `Ctrl+Alt+G` | Combine to SVG |

Pressing `Ctrl+Z` once after converting brings back the original SVG picture.

**To move or resize the whole figure**, click any object in it and choose **Combine to SVG**. Text and line widths then scale with the figure, which a `Ctrl+G` group does not do. Choose **Make Editable** to split it again at the new size.

**Pasting and dragging go through the add-in too.** SVG files from draw.io, Mermaid and other programs contain things PowerPoint cannot read, so inserting them directly may lose text or shapes or turn parts black. With the add-in installed, `Ctrl+V`, the Paste button, **Paste SVG** in the right-click menu and dragging a file in all rewrite those parts first, with the same result as **Import SVG**.

PowerPoint's own *Insert → Pictures* does not go through the add-in; use **Import SVG** instead. If a picture placed before you installed the add-in has already lost text, put the original file on the slide again.

**Figures with many data points**, such as a scatter plot with thousands of dots: when a figure would become more than 1,000 objects, you are asked first. You can merge matching points into one object, which keeps PowerPoint responsive, leaves the look unchanged and lets you recolor a whole series at once. Or you can still split every point.

Try it with the files in [`examples`](examples). They include figures made with Origin, draw.io, ECharts and Matplotlib, and public domain artwork. See [sources and licenses](examples/README.md).

## Build

`build.ps1` compiles `src` into `dist\PptSvgEditable.dll`. It uses the C# compiler included with Windows and the Office interop assemblies installed with desktop Office, so there is nothing else to download.

| File | Role |
|---|---|
| `src/Connect.cs` | Ribbon buttons and the conversion sequence |
| `src/Incoming.cs` | Takes over pasting and dragging in SVG files |
| `src/Paint.cs` | Gradients, patterns, arrowheads, transparency and canvas size |
| `src/Stroke.cs` | Outlines of lines whose width is not even |
| `src/Outline.cs` | Reads SVG paths and transforms |
| `src/Fuse.cs` | Joins overlapping parts of one shape so they stay filled |
| `src/Plain.cs`, `src/Html.cs` | Rewrite style sheets, CSS variables, HTML text, text in several languages and other things PowerPoint cannot read |
| `src/Letters.cs`, `src/Read.cs`, `src/Slice.cs`, `src/FontFile.cs` | Recognize letters that are only outlines, and split traced pictures into parts |
| `src/Unite.cs`, `src/Names.cs` | Join letters placed one by one into lines, and pick installed fonts |
| `src/Soft.cs`, `src/Filter.cs` | Shadows, blurs, masks and blend modes |
| `src/Inline.cs` | SVGs inside the figure, text along a path, CSS transforms |
| `src/Clip.cs`, `src/Crop.cs` | Clipping regions, and the visible part of images |
| `src/Loose.cs` | Removes nested groups before converting, which makes it faster and keeps lines in place when a combined figure is split again |
| `src/Dots.cs`, `src/Merge.cs` | Merge matching data points |
| `src/Lost.cs`, `src/Ask.cs` | Handle draw.io files too large for PowerPoint, and the question window |
| `src/Pose.cs` | Rotated, flipped and cropped pictures |
| `src/Fixer.cs` | Font size, baseline, scripts, spacing, symbol fonts, canvas cropping |
| `src/Mixed.cs` | Bold, italic or underlined words inside a line of text |
| `src/Arrange.cs` | Ungrouping, merging text, trimming pictures, naming, matching |
| `src/Combine.cs` | Combines the pieces back into one SVG picture |
| `src/OneUndo.cs` | Makes one Undo go straight back to the original |
| `src/Shortcuts.cs` | Shortcut keys and their settings window |
| `src/Package.cs` | Reads the original SVG and pictures from the presentation and builds the temporary file used to apply fills |
| `src/Confirm.cs` | Answers PowerPoint's confirmation box |
| `src/Lang.cs` | Chinese and English interface text, and the language setting |
| `src/Update.cs` | Checks for updates and installs them |
| `src/Icons.cs`, `src/icons/` | Ribbon icons, drawn by `docs/brand/make_brand.py` |

## Reporting a problem

Not every SVG can be guaranteed to look 100% like the original after converting. If you see a large difference, please [open an issue](../../issues/new/choose) on the project page and attach the SVG, a screenshot of the result and your PowerPoint version. Remove unpublished or private data first; a small file that shows the same problem is ideal.

## Community

- [LINUX DO](https://linux.do): this project recognizes and thanks the LINUX DO community. Trying it out and sending feedback is welcome.

## Credits

The voice in the video was generated with the open source [Kokoro](https://huggingface.co/hexgrad/Kokoro-82M) model, and the music was synthesized for this project. Example artwork is credited in [`examples`](examples/README.md).

The code was written with the help of Claude (Anthropic). This project is not affiliated with Microsoft, OriginLab, Adobe, draw.io or the makers of the other programs mentioned above. Origin is graphing software from OriginLab; its name and icon belong to OriginLab and appear in the video only to show where the figure came from. The names of the other programs belong to their owners.

## License

Copyright 2026 ppt-svg-editable contributors

This project is open source under the [Apache License 2.0](LICENSE).

- You may use, change and share it for free, including in commercial and closed source products.
- When you pass on this add-in or a changed version of it, include the license and the existing copyright notices, and mark the files you changed.
- Figures you edit with the add-in stay yours. The license does not apply to them.
- It comes without any warranty.

Artwork by other people in [`examples`](examples/README.md) keeps its own license. This summary is only a guide; the license text decides.

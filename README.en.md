<p align="center"><img src="docs/images/banner-en.png" alt="PPT SVG Editable: turn SVG figures into text, lines and shapes you can edit right on the slide" width="100%"></p>

<p align="center">
<a href="LICENSE"><img alt="License: Apache 2.0" src="https://img.shields.io/badge/license-Apache_2.0-12A594?style=flat-square"></a>
<img alt="PowerPoint: 2019 or later" src="https://img.shields.io/badge/PowerPoint-2019_or_later-F4603E?style=flat-square">
<img alt="Platform: Windows" src="https://img.shields.io/badge/platform-Windows-2B4690?style=flat-square">
</p>

<p align="center"><a href="README.md">简体中文</a> · <b>English</b><br><br><a href="#install">Install</a> · <a href="#use">Use</a> · <a href="https://range-tr.github.io/ppt-svg-editable/?lang=en">Watch the video</a> · <a href="#reporting-a-problem">Report a problem</a> · <a href="CONTRIBUTING.md">Contribute</a></p>

PPT SVG Editable is a PowerPoint add-in that lets you edit SVG figures right on the slide. It works with figures exported from programs such as OriginLab Origin, Matplotlib, Illustrator, Inkscape and draw.io, and with SVG files downloaded from the web. It turns an SVG picture into separate text, lines and shapes, and keeps it looking like the original.

[![Demo: five figures being converted and edited, and one combined, scaled and split again](docs/demo.webp)](https://range-tr.github.io/ppt-svg-editable/?lang=en)

<p align="center"><a href="https://range-tr.github.io/ppt-svg-editable/?lang=en"><b>Watch with sound (69 s, plays in your browser)</b></a></p>

## How it works

![1. Make Editable. 2. Select Similar. 3. Edit as usual. 4. Combine to SVG.](docs/images/workflow-en.png)

One picture becomes many separate parts. This cell turns into 430 objects, and you can select, move and edit each one on its own. Labels stay text, so you can retype them.

![The same cell before converting, selected as one picture, and after converting, with all 430 objects selected](docs/images/parts-en.png)

Everything happens on your computer. The add-in makes no network connections, and the original SVG file is never changed.

## Why not the built-in conversion?

PowerPoint can already convert an SVG with *Convert to Shape*, but the result often needs a lot of repair. This add-in runs that same conversion and then corrects what goes wrong. Figures exported from Origin show the biggest difference: the built-in conversion enlarges the text several times and piles it up.

![Three figures, each shown as the original, after the built-in conversion and with this add-in](docs/images/comparison-en.png)

| After the built-in conversion | With this add-in |
|---|---|
| Text can be clearly too small, or several times too large | Font sizes match the original |
| Some superscripts and subscripts are swapped | They point the right way |
| Round gradients turn into one flat color, and other gradients are stretched to the wrong place | Colors, direction and position match, and they stay editable PowerPoint gradients |
| Pattern fills and arrowheads disappear, and the transparency of a group is lost | They are kept |
| A line that is thick in one direction and thin in the other becomes the same width everywhere | It keeps its shape |
| The figure shifts when the canvas does not start at 0,0, is slightly enlarged when its size is not a whole number, and lines drift by up to about 0.5 pt | Everything stays in place, also when the picture is rotated or flipped |
| `±`, `°`, `×` and similar characters may switch to another font | They keep the font of the surrounding text |
| One label may be split into several boxes | Adjoining pieces become one text box |
| Text in draw.io and Mermaid figures turns into bitmaps or black boxes, or disappears | All of the text is there, ready to edit |
| Clipped content shows again, such as curves outside the axes or a photo outside its round window | It stays clipped as in the original |
| Everything sits inside nested groups | Every object is separate, named and selected |
| A confirmation box appears each time, and a second one for complex figures | They are answered for you (you are still asked above 6,000 shapes) |

## Install

You need Windows and desktop PowerPoint 2019 or later, 64-bit or 32-bit. Administrator rights are not required.

1. Download this repository (**Code → Download ZIP**) and unzip the whole folder.
2. Save your work and close PowerPoint.
3. Double-click **`Install.cmd`** in the unzipped folder.
4. Open PowerPoint. A new **SVG Editable** tab appears on the ribbon.

The script copies one DLL to `%LOCALAPPDATA%\PptSvgEditable` and registers it for your Windows account only. If you change the shortcut keys, they are saved in the registry under `HKEY_CURRENT_USER\Software\PptSvgEditable`. To remove everything, close PowerPoint and double-click **`Uninstall.cmd`**.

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

**Figures with many data points**, such as a scatter plot with thousands of dots: when a figure would become more than 1,000 objects, you are asked first. You can merge matching points into one object, which keeps PowerPoint responsive, leaves the look unchanged and lets you recolor a whole series at once. Or you can still split every point.

**Pasting and dragging go through the add-in too.** SVG files from draw.io, Mermaid and other programs contain things PowerPoint cannot read, so inserting them directly may lose text or shapes or turn parts black. With the add-in installed, `Ctrl+V`, the Paste button, **Paste SVG** in the right-click menu and dragging a file in all rewrite those parts first, with the same result as **Import SVG**.

PowerPoint's own *Insert → Pictures* does not go through the add-in; use **Import SVG** instead. If a picture placed before you installed the add-in has already lost text, put the original file on the slide again.

**To move or resize the whole figure**, click any object in it and choose **Combine to SVG**. Text and line widths then scale with the figure, which a `Ctrl+G` group does not do. Choose **Make Editable** to split it again at the new size.

| Default shortcut | Command |
|---|---|
| `Ctrl+Alt+U` | Make Editable |
| `Ctrl+Alt+G` | Combine to SVG |

Pressing `Ctrl+Z` once after converting brings back the original SVG picture.

The buttons are in Chinese when Office is in Chinese, and in English otherwise.

Try it with the files in [`examples`](examples). They include a figure exported from Origin, public domain artwork, and a research figure and a flowchart with invented data. See [sources and licenses](examples/README.md).

## Build

`build.ps1` compiles `src` into `dist\PptSvgEditable.dll`. It uses the C# compiler included with Windows and the Office interop assemblies installed with desktop Office, so there is nothing else to download.

| File | Role |
|---|---|
| `src/Connect.cs` | Ribbon buttons and the conversion sequence |
| `src/Incoming.cs` | Takes over pasting and dragging in SVG files |
| `src/Paint.cs` | Gradients, patterns, arrowheads, transparency and canvas size |
| `src/Stroke.cs` | Outlines of lines whose width is not even |
| `src/Outline.cs` | Reads SVG paths and transforms |
| `src/Plain.cs`, `src/Html.cs` | Rewrite style sheets, CSS variables, HTML text and other things only browsers understand |
| `src/Clip.cs`, `src/Crop.cs` | Clipping regions, and the visible part of images |
| `src/Loose.cs` | Removes nested groups before converting, which makes it faster |
| `src/Dots.cs`, `src/Merge.cs` | Merge matching data points |
| `src/Lost.cs`, `src/Ask.cs` | Handle draw.io files too large for PowerPoint, and the question window |
| `src/Pose.cs` | Rotated, flipped and cropped pictures |
| `src/Fixer.cs` | Font size, baseline, scripts, spacing, symbol fonts, canvas cropping |
| `src/Mixed.cs` | Bold, italic or underlined words inside a line of text |
| `src/Arrange.cs` | Ungrouping, merging text, trimming pictures, naming, matching |
| `src/Combine.cs` | Combines the pieces back into one SVG picture |
| `src/OneUndo.cs` | Makes one Undo go straight back to the original |
| `src/Shortcuts.cs` | Shortcut keys and their settings window |
| `src/Package.cs` | Reads the original SVG from the presentation and builds the temporary file used to apply fills |
| `src/Confirm.cs` | Answers PowerPoint's confirmation box |
| `src/Lang.cs` | Chinese and English interface text |
| `src/Icons.cs`, `src/icons/` | Ribbon icons, drawn by `docs/brand/make_brand.py` |

## Reporting a problem

Not every SVG can be guaranteed to look 100% like the original after converting. If you see a large difference, please [open an issue](../../issues/new/choose) on the project page and attach the SVG, a screenshot of the result and your PowerPoint version. Remove unpublished or private data first; a small file that shows the same problem is ideal.

## Community

- [LINUX DO](https://linux.do): this project recognizes and thanks the LINUX DO community. Trying it out and sending feedback is welcome.

## Credits

The voice in the video was generated with the open source [Kokoro](https://huggingface.co/hexgrad/Kokoro-82M) model, and the music was synthesized for this project. Example artwork is credited in [`examples`](examples/README.md).

The code was written with the help of Claude (Anthropic). This project is not affiliated with Microsoft, OriginLab or Adobe. Origin is graphing software from OriginLab; its name and icon belong to OriginLab and appear in the video only to show where the figure came from.

## License

Copyright 2026 ppt-svg-editable contributors

This project is open source under the [Apache License 2.0](LICENSE).

- You may use, change and share it for free, including in commercial and closed source products.
- When you pass on this add-in or a changed version of it, include the license and the existing copyright notices, and mark the files you changed.
- Figures you edit with the add-in stay yours. The license does not apply to them.
- It comes without any warranty.

Artwork by other people in [`examples`](examples/README.md) keeps its own license. This summary is only a guide; the license text decides.

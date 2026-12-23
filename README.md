<p align="center"><img src="docs/images/banner-en.png" alt="PPT SVG Editable: turn SVG figures into text, lines and shapes you can edit right on the slide" width="100%"></p>

<p align="center">
<a href="LICENSE.md"><img alt="License: PolyForm Noncommercial" src="https://img.shields.io/badge/license-Noncommercial-12A594?style=flat-square"></a>
<img alt="PowerPoint: 2019 or later" src="https://img.shields.io/badge/PowerPoint-2019_or_later-F4603E?style=flat-square">
<img alt="Platform: Windows" src="https://img.shields.io/badge/platform-Windows-2B4690?style=flat-square">
</p>

<p align="center"><b>English</b> · <a href="README.zh-CN.md">简体中文</a><br><br><a href="#install">Install</a> · <a href="#use">Use</a> · <a href="docs/demo.mp4">Watch the video</a> · <a href="#limits">Limits</a> · <a href="CONTRIBUTING.md">Contribute</a></p>

PPT SVG Editable is a PowerPoint add-in for people who draw figures in OriginLab Origin, Matplotlib, Illustrator or Inkscape and finish them in slides. It turns an SVG picture into separate text, lines and shapes, and keeps it looking like the original.

[![Demo: five figures being converted and edited, and one combined, scaled and split again](docs/demo.webp)](docs/demo.mp4)

<p align="center"><a href="docs/demo.mp4"><b>Watch with sound (69 s, 1440p)</b></a></p>

## How it works

![1. Make Editable. 2. Select Similar. 3. Edit as usual. 4. Combine to SVG.](docs/images/workflow-en.png)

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
| Everything sits inside nested groups | Every object is separate, named and selected |
| A confirmation box appears each time, and a second one for complex figures | They are answered for you (you are still asked above 2,000 shapes) |

## Install

You need Windows and desktop PowerPoint 2019 or later, 64-bit or 32-bit. Administrator rights are not required. See [which versions have been tested](#versions).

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

| Button | What it does |
|---|---|
| **Import SVG** | Picks SVG files, places them on the slide and converts them |
| **Make Editable** | Converts the selected SVG. It can also fix oversized text in a figure you converted earlier with *Convert to Shape* |
| **Combine to SVG** | Turns the pieces back into one SVG picture. Select any one object of the figure, or several objects to combine only those |
| **Select Similar** | Selects everything on the slide that matches the selected object: text by size and color, lines and shapes by color and weight |
| **Object List** | Opens PowerPoint's selection pane, where each object is listed by name |
| **Shortcuts** | Shows and changes the shortcut keys |

After converting, click an empty area and then click the object you want to edit.

**To move or resize the whole figure**, click any object in it and choose **Combine to SVG**. Text and line widths then scale with the figure, which a `Ctrl+G` group does not do. Choose **Make Editable** to split it again at the new size.

| Default shortcut | Command |
|---|---|
| `Ctrl+Alt+U` | Make Editable |
| `Ctrl+Alt+G` | Combine to SVG |

Pressing `Ctrl+Z` once after converting brings back the original SVG.

The buttons are in Chinese when Office is in Chinese, and in English otherwise.

Try it with the files in [`examples`](examples). They include a figure exported from Origin, public domain artwork, and a research figure and a flowchart with invented data. See [sources and licenses](examples/README.md).

## Versions

| PowerPoint | Status |
|---|---|
| Microsoft 365, 64-bit, Chinese interface | Tested with every example |
| Microsoft 365, 64-bit, English buttons | Tested, but not with an English copy of Office |
| 32-bit | Installer support added. The add-in converted the examples correctly in a 32-bit process, except `animal-cell.svg`, which is too large for that test to finish. It has not run inside a real 32-bit PowerPoint. Installing and loading, 64-bit and 32-bit, are also checked on a clean English Windows Server 2025 by the [load test](.github/workflows/load-test.yml), which does not use Office |
| 2021, 2024 retail, 64-bit | Very likely to work: in December 2026 Microsoft's installer gave them the same main build (16.0.20625) as the Microsoft 365 version tested above. Conversion itself has not been tested, because it needs a licensed copy |
| 2019 retail, 64-bit | Should work, not tested. Microsoft's last listed update for it is Version 2508, from October 2025 |
| 2019, LTSC 2021, LTSC 2024 volume licenses | Should work, not tested. These stay on older builds: Versions 1808, 2108 and 2408 |
| 2016 and earlier | Not supported: no *Convert to Shape* for SVG |
| Mac, web, WPS | Not supported: this type of add-in does not run on Mac or the web, and WPS has not been tested |

You can help fill this table: install the add-in, close PowerPoint, run `powershell -ExecutionPolicy Bypass -File .\tests\selftest.ps1`, and post `tests\report.txt` in an [issue](../../issues/new/choose). The report has no names or file paths.

## Limits

- Bitmaps embedded in an SVG stay pictures. You can move and crop them, but not edit what is inside.
- Text that was converted to outlines before export stays a shape.
- Filters (such as blur and shadow), masks and complex clipping depend on PowerPoint's own converter and may look different.
- Gradients become PowerPoint gradients with up to 10 colors, so very complex ones are simplified. An oval gradient is drawn as a round one. A pattern becomes a picture fill, and a gradient on text becomes PowerPoint's own version of it.
- PowerPoint lines have one width. A line stretched more in one direction than the other, such as the swirl in `coffee-cup.svg`, therefore becomes a filled shape: change its color with Shape Fill, not Shape Outline.
- If the picture was cropped, the hidden parts appear again after converting. If it was mirrored, the text stays readable instead of mirrored. If it was stretched in one direction, rotated shapes inside it may look different.
- Lines can look slightly thicker or thinner on screen after converting. PowerPoint rounds the width of a line to whole screen pixels when it draws shapes, but not when it draws an SVG picture. The stored width is the same, and the difference shrinks as you zoom in or export at a higher resolution.
- Combining redraws the figure through PowerPoint's own SVG export. In the example figures, positions stay within about 0.2 pt of the original. Arrowheads on thin lines may come out slightly smaller. Charts, tables, placeholders and media cannot be combined. If a figure has been copied on the same slide, drag around the copy you want to combine.
- After converting, PowerPoint's undo list still shows two steps. The add-in takes the second one for you, so the oversized text may flash by for a moment. This works until the presentation is closed.
- Text with custom letter spacing, or with visible gaps between its pieces, is not merged.

## Build

`build.ps1` compiles `src` into `dist\PptSvgEditable.dll`. It uses the C# compiler included with Windows and the Office interop assemblies installed with desktop Office, so there is nothing else to download.

| File | Role |
|---|---|
| `src/Connect.cs` | Ribbon buttons and the conversion sequence |
| `src/Paint.cs` | Gradients, patterns, arrowheads, transparency and canvas size |
| `src/Stroke.cs` | Outlines of lines whose width is not even |
| `src/Outline.cs` | Reads SVG paths and transforms |
| `src/Pose.cs` | Rotated, flipped and cropped pictures |
| `src/Fixer.cs` | Font size, baseline, scripts, spacing, symbol fonts, canvas cropping |
| `src/Arrange.cs` | Ungrouping, merging text, trimming pictures, naming, matching |
| `src/Combine.cs` | Combines the pieces back into one SVG picture |
| `src/OneUndo.cs` | Makes one Undo go straight back to the original |
| `src/Shortcuts.cs` | Shortcut keys and their settings window |
| `src/Package.cs` | Reads the original SVG from the presentation and builds the temporary file used to apply fills |
| `src/Confirm.cs` | Answers PowerPoint's confirmation box |
| `src/Lang.cs` | Chinese and English interface text |
| `src/Icons.cs`, `src/icons/` | Ribbon icons, drawn by `docs/brand/make_brand.py` |

## Reporting a problem

[Open an issue](../../issues/new/choose) and attach the SVG, a screenshot of the result and your PowerPoint version. Remove unpublished or private data first; a small file that shows the same problem is ideal.

## Credits

In the video, waiting during conversion was cut, and the pointer and camera zoom were added afterwards. The voice was generated with the open source [Kokoro](https://huggingface.co/hexgrad/Kokoro-82M) model, and the music was synthesized for this project. Example artwork is credited in [`examples`](examples/README.md).

The code was written with the help of Claude (Anthropic). This project is not affiliated with Microsoft, OriginLab or Adobe. Origin is graphing software from OriginLab; its name and icon belong to OriginLab and appear in the video only to show where the figure came from.

## License

[PolyForm Noncommercial 1.0.0](LICENSE.md). You may use, change and share this add-in for free for any noncommercial purpose, as long as you pass on the license and its copyright notice.

- **Allowed:** personal study and hobby projects, and use by schools, universities, public research organizations, charities and government institutions.
- **Not allowed:** selling it, building it into a paid product or service, or using it for commercial work.

The source code is public, but because commercial use is not allowed this is not an "open source" license in the usual sense. Artwork by other people in [`examples`](examples/README.md) keeps its own license. This summary is only a guide; the license text decides.

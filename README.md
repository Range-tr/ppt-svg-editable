<p align="center"><img src="docs/images/banner-zh.png" alt="PPT SVG Editable：把 SVG 图片变成可以直接在幻灯片里修改的文字、线条和形状" width="100%"></p>

<p align="center">
<a href="LICENSE"><img alt="许可证：Apache 2.0" src="https://img.shields.io/badge/许可证-Apache_2.0-12A594?style=flat-square"></a>
<img alt="PowerPoint：2019 及以上" src="https://img.shields.io/badge/PowerPoint-2019_及以上-F4603E?style=flat-square">
<img alt="平台：Windows" src="https://img.shields.io/badge/平台-Windows-2B4690?style=flat-square">
</p>

<p align="center"><b>简体中文</b> · <a href="README.en.md">English</a><br><br><a href="#安装">安装</a> · <a href="#使用">使用</a> · <a href="https://range-tr.github.io/ppt-svg-editable/">观看视频</a> · <a href="#反馈问题">反馈问题</a> · <a href="CONTRIBUTING.md">参与改进</a></p>

PPT SVG Editable 是一个 PowerPoint 插件，让你直接在幻灯片里修改**已有的 SVG 图**。粘贴一张 SVG，点一下按钮，它就变成一个个独立的文字、线条和形状，外观和原图保持一致。Origin 绘图软件、draw.io、Matplotlib、Illustrator、Inkscape 等软件导出的图，以及从网上下载的 SVG 素材，都可以使用。

> **它不是把图片转成 SVG 的工具。** Vectorizer 这类工具把 PNG、JPG 描成 SVG；本插件从 SVG 开始，把它变成 PowerPoint 里可以直接修改的对象。手里只有 PNG 或 JPG 时，可以先用那类工具转成 SVG，再粘贴进来，不过描出来的文字通常只是图形，不能当作文字改写。

[![演示：修改 Origin 曲线图、draw.io 流程图和几张插图，再展示 15 种软件导出的图](docs/demo.webp)](https://range-tr.github.io/ppt-svg-editable/)

<p align="center"><a href="https://range-tr.github.io/ppt-svg-editable/"><b>观看有声版（85 秒，英文配音，中英字幕，点开就能播放）</b></a></p>

## 用法一览

![1. 转为可编辑；2. 选择同类；3. 照常编辑；4. 组合为 SVG](docs/images/workflow-zh.png)

一张图片会拆成很多独立的部件。例如这张细胞图，转换后有 430 多个对象，每一个都可以单独选中、移动和修改，标签仍是文字，可以直接改写。

![同一张细胞图：转换前是选中的一张图片，转换后是全部选中的 431 个对象](docs/images/parts-zh.png)

转换全部在你的电脑上完成，SVG 不会上传，原来的文件也不会改动。只有你点击“**检查更新**”时，插件才会联网。

## draw.io 图也能直接编辑

在 draw.io 里导出 SVG，粘贴到幻灯片，点“**转为可编辑**”，方框、箭头和文字就都能改了，不用回到 draw.io 重新导出。加粗、字号、颜色和居中都会保留，也不会出现 “Text is not SVG” 的提示。

![同一张 draw.io 流程图：粘贴进来是一张图片，转换后有 72 个对象，其中一个改了名字，三个换了颜色](docs/images/drawio-zh.png)

## 支持多种来源的图

图表、流程图、示意图、公式、分子结构，甚至乐谱，都可以转换。下面 15 张图来自 15 种不同的软件，右下角是转换后可以单独编辑的对象数量。

![15 种软件导出的图和各自的对象数量：Origin、Matplotlib、Plotly、ECharts、Vega-Lite、draw.io、Mermaid、Graphviz、Excalidraw、D3.js、Adobe Illustrator、Inkscape、MathJax、RDKit、abcjs](docs/images/sources-zh.png)

PlantUML、ggplot2、gnuplot、LibreOffice、Tableau、QGIS、ChemDraw、TikZ 等软件导出的图也检查过。压缩过的 `.svgz` 文件也能导入。

**从论文 PDF 里取出来的图**，文字常常只剩字母的轮廓，在别的软件里也不能直接改写。本插件会把这些轮廓认成文字，每个词或每一行合成一个文本框。认不出来的字保持原来的形状，外观不变。

**由 PNG、JPG 描成的 SVG**，整张图常常只有一条路径，只能整张移动或换颜色。本插件会按互不相连的部分拆开，每个词、方框和线条都能单独选中。描出来的文字仍是图形，不能当作文字改写。

## 和自带转换有什么不同

PowerPoint 自带“转换为形状”，但转换后常常要花很多时间修补。本插件调用的是同一个转换功能，再把其中的错误改正过来。Origin 导出的图差别最大：自带转换会把文字放大好几倍，堆在一起。

![三张图的对比：原图、自带转换、本插件](docs/images/comparison-zh.png)

| PPT 自带转换之后 | 使用本插件 |
|---|---|
| 文字可能明显变小，或放大好几倍 | 字号和原图一致 |
| 部分上标和下标颠倒 | 方向正确 |
| draw.io、Mermaid 图里的文字丢掉加粗、颜色和居中，有的变成图片或黑块，有的直接消失 | 文字完整，样式不变，可以直接修改 |
| 一个标签可能被拆成好几个文本框 | 首尾相接的碎片合并成一个文本框 |
| 只剩轮廓的文字，每个字母都是一个单独的形状 | 认成文字，每个词或每一行是一个可以改写的文本框 |
| `±`、`°`、`×` 等符号可能换成别的字体 | 和旁边的文字字体一致 |
| 圆形渐变变成单一颜色，其他渐变被拉伸到错误的位置 | 颜色、方向和位置都和原图一致，仍是可以修改的 PowerPoint 渐变 |
| 图案填充和箭头消失，整组的透明度丢失 | 都会保留 |
| 阴影、模糊、蒙版和混合模式消失，或者变成黑块 | 外观和原图一致。这几种效果会变成图片，图里其他部分仍可编辑 |
| 裁剪掉的内容重新露出来，例如坐标轴以外的曲线、圆形窗口以外的照片 | 仍然按原图裁剪 |
| 横竖粗细不同的线条变成一样粗 | 粗细变化和原图一致 |
| 画布不从 0,0 开始的图会整体偏移，画布大小不是整数的图会略微放大，线条还会偏离最多约 0.5 磅 | 位置不变，图片旋转或翻转过也一样 |
| 所有内容套在多层组合里 | 每个对象都是独立的，已命名并选中 |
| 每次都弹出确认窗口，图复杂时还会弹两次 | 自动确认（超过 6000 个形状时仍会询问） |

## 安装

需要 Windows 和桌面版 PowerPoint 2019 或更新的版本，64 位、32 位均可，不需要管理员权限。

1. 打开[发布页](../../releases/latest)，下载 `ppt-svg-editable-版本号.zip`，解压整个文件夹。
2. 保存并关闭 PowerPoint。
3. 在解压后的文件夹里双击 **`Install.cmd`**。
4. 打开 PowerPoint，功能区会多出“**SVG 可编辑**”选项卡。

安装脚本只会把一个 DLL 复制到 `%LOCALAPPDATA%\PptSvgEditable`，并为当前 Windows 用户注册。改过的快捷键和界面语言保存在注册表 `HKEY_CURRENT_USER\Software\PptSvgEditable`。要全部卸载时，关闭 PowerPoint，双击 **`Uninstall.cmd`**。

**更新到新版本**：在“**SVG 可编辑**”选项卡里点“**检查更新**”，有新版本时点“**立即更新**”，再重新打开 PowerPoint 就好了。1.1.0 和更早的版本没有这个按钮，请关闭 PowerPoint，下载新版后再双击一次 `Install.cmd`。两种方式都会保留你的设置。

因为文件没有数字签名，Windows 可能提示发布者未知。这两个都是很短的文本文件，可以先用记事本打开查看。确认后选“**运行**”，或“**更多信息 → 仍要运行**”。

如果习惯用 PowerShell，或者电脑禁止双击运行，可以在解压后的文件夹里执行：

```powershell
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

如果电脑上所有程序都以管理员身份运行（关闭了 UAC，或使用内置的 Administrator 账号），Windows 会忽略只为单个用户安装的插件。脚本会自动识别这种情况，改为安装到 `Program Files`，供所有用户使用。也可以在上面的命令后加上 `-AllUsers`，并以管理员身份运行。

## 使用

1. **放入 SVG**：在文件夹里复制 SVG 文件，到幻灯片里按 `Ctrl+V`；也可以直接拖进来，或者点“**导入 SVG**”选择文件。放进来的是一张完整的图片，可以整体移动和缩放。
2. **需要修改时**，选中图片，点“**转为可编辑**”，再点一下空白处，然后点要修改的对象。
3. **改完想变回一张图**，点图里任意一个对象，再点“**组合为 SVG**”。

| 按钮 | 作用 |
|---|---|
| **导入 SVG** | 选择一个或多个 SVG 文件，作为完整的图片放到当前页 |
| **转为可编辑** | 转换选中的 SVG。也能修复以前用“转换为形状”转换后文字过大的图 |
| **组合为 SVG** | 把拆开的图重新组合成一张 SVG 图片。选中图里任意一个对象即可；选中多个对象时，只组合选中的部分 |
| **选择同类** | 选中本页所有和当前对象同类的内容：文字按字号和颜色匹配，线条和形状按颜色和粗细匹配 |
| **对象列表** | 打开 PowerPoint 的选择窗格，按名称列出每个对象 |
| **设置快捷键** | 查看和修改快捷键 |
| **语言** | 选择插件的界面语言：跟随 PowerPoint、中文或 English，选完立即生效 |
| **检查更新** | 看看 GitHub 上有没有新版本，有的话可以直接安装 |

| 默认快捷键 | 功能 |
|---|---|
| `Ctrl+Alt+U` | 转为可编辑 |
| `Ctrl+Alt+G` | 组合为 SVG |

转换后按一次 `Ctrl+Z`，就能回到原来的 SVG 图片。

**要移动或缩放整张图**，点一下图里任意一个对象，再点“**组合为 SVG**”。这样缩放时文字和线条粗细会一起变，用 `Ctrl+G` 组合则不会。需要修改时再点“**转为可编辑**”，会按新的大小重新拆开。

**粘贴和拖入也会经过插件**。draw.io、Mermaid 等软件的 SVG 里有 PowerPoint 读不懂的内容，直接插入会缺字、变黑或丢掉图形。装好插件后，用 `Ctrl+V`、“粘贴”按钮、右键菜单里的“粘贴 SVG”放入，或者拖进来，插件都会先把这些内容换成 PowerPoint 认识的写法，效果和“**导入 SVG**”一样。

PowerPoint 自己的“插入 → 图片”不经过插件，请改用“**导入 SVG**”。装插件之前就放进幻灯片的图，如果已经缺了文字，请重新放入一次原文件。

**数据点很多的图**，例如几千个点的散点图，拆开后超过 1000 个对象时会先询问你：可以把同一种点合并成一个对象，这样不会卡顿，外观不变，还能一次改掉整组点的颜色；也可以仍然逐个拆分。

可以用 [`examples`](examples) 里的文件试一试。有 Origin、draw.io、ECharts 和 Matplotlib 生成的图，也有公有领域的插图，[来源和许可见这里](examples/README.md)。

## 编译

运行 `build.ps1`，会把 `src` 编译成 `dist\PptSvgEditable.dll`。它使用 Windows 自带的 C# 编译器和桌面版 Office 自带的互操作库，不需要另外下载。

| 文件 | 作用 |
|---|---|
| `src/Connect.cs` | 功能区按钮和转换流程 |
| `src/Incoming.cs` | 接管 SVG 文件的粘贴和拖入 |
| `src/Paint.cs` | 渐变、图案、箭头、透明度和画布大小 |
| `src/Stroke.cs` | 粗细不匀的线条的轮廓 |
| `src/Outline.cs` | 读取 SVG 的路径和坐标变换 |
| `src/Fuse.cs` | 同一个图形里互相重叠的部分，合并后再填充 |
| `src/Plain.cs`、`src/Html.cs` | 把样式表、CSS 变量、网页文字、多语言文字等 PowerPoint 读不懂的写法换成普通的写法 |
| `src/Letters.cs`、`src/Read.cs`、`src/Slice.cs`、`src/FontFile.cs` | 把只剩轮廓的字母认成文字，拆开由位图描成的图 |
| `src/Unite.cs`、`src/Names.cs` | 把逐字定位的文字连成一行，换成电脑上有的字体 |
| `src/Soft.cs`、`src/Filter.cs` | 阴影、模糊、蒙版和混合模式 |
| `src/Inline.cs` | 嵌在图里的 SVG、沿路径排列的文字、CSS 变换 |
| `src/Clip.cs`、`src/Crop.cs` | 裁剪区域，以及图片的显示范围 |
| `src/Loose.cs` | 转换前去掉嵌套的组，加快转换，并让组合后再次拆开的线条不偏移 |
| `src/Dots.cs`、`src/Merge.cs` | 合并同一种数据点 |
| `src/Lost.cs`、`src/Ask.cs` | 处理 PowerPoint 打不开的大型 draw.io 文件，以及询问窗口 |
| `src/Pose.cs` | 旋转、翻转和裁剪过的图片 |
| `src/Fixer.cs` | 字号、基线、上下标、字符间距、符号字体、画布裁剪 |
| `src/Mixed.cs` | 一段文字里部分加粗、倾斜或加下划线 |
| `src/Arrange.cs` | 取消组合、合并文字、收紧图片、命名、同类匹配 |
| `src/Combine.cs` | 把拆开的部件重新组合成一张 SVG 图片 |
| `src/OneUndo.cs` | 让一次撤销直接回到原图 |
| `src/Shortcuts.cs` | 快捷键及其设置窗口 |
| `src/Package.cs` | 从演示文稿里读取原始 SVG 和图片，并生成用来套用填充的临时文件 |
| `src/Confirm.cs` | 代答 PowerPoint 的确认窗口 |
| `src/Lang.cs` | 中英文界面文字和语言设置 |
| `src/Update.cs` | 检查更新和安装新版本 |
| `src/Icons.cs`、`src/icons/` | 功能区图标，由 `docs/brand/make_brand.py` 绘制 |

## 反馈问题

无法保证所有 SVG 图在转换后都和原图 100% 一致。如果出现较大差异，请在项目主页[提交 Issue](../../issues/new/choose)，附上 SVG 文件、转换结果的截图和 PowerPoint 版本号。提交前请去掉未发表或私密的数据，最好用一个能重现问题的小文件。

## 社区

- [LINUX DO](https://linux.do)：本项目认可并感谢 LINUX DO 社区，欢迎佬友们试用和反馈。

## 致谢

视频配音由开源语音模型 [Kokoro](https://huggingface.co/hexgrad/Kokoro-82M) 生成，配乐为本项目合成。示例插图的作者见 [`examples`](examples/README.md)。

代码在 Claude（Anthropic）协助下编写。本项目与微软、OriginLab、Adobe、draw.io 以及上面提到的其他软件都没有关联。Origin 是 OriginLab 公司的绘图软件，名称和图标归该公司所有，视频里出现只是为了说明图的来源。其他软件的名称也归各自的所有者。

## 许可证

Copyright 2026 ppt-svg-editable contributors

本项目以 [Apache License 2.0](LICENSE) 开源。

- 可以免费使用、修改和分享，也可以用于商业和闭源产品。
- 分发本插件或修改版时，要附上许可证，保留原有的版权声明，并注明改动过的文件。
- 用插件编辑的图仍归你自己，不受这个许可证约束。
- 本插件不附带任何担保。

[`examples`](examples/README.md) 里他人创作的插图仍按各自的许可使用。以上只是概括，以许可证英文原文为准。

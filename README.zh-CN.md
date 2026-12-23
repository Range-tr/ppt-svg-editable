<p align="center"><img src="docs/images/banner-zh.png" alt="PPT SVG Editable：把 SVG 图片变成可以直接在幻灯片里修改的文字、线条和形状" width="100%"></p>

<p align="center">
<a href="LICENSE.md"><img alt="许可证：PolyForm Noncommercial" src="https://img.shields.io/badge/许可证-禁止商用-12A594?style=flat-square"></a>
<img alt="PowerPoint：2019 及以上" src="https://img.shields.io/badge/PowerPoint-2019_及以上-F4603E?style=flat-square">
<img alt="平台：Windows" src="https://img.shields.io/badge/平台-Windows-2B4690?style=flat-square">
</p>

<p align="center"><a href="README.md">English</a> · <b>简体中文</b><br><br><a href="#安装">安装</a> · <a href="#使用">使用</a> · <a href="docs/demo.mp4">观看视频</a> · <a href="#反馈问题">反馈问题</a> · <a href="CONTRIBUTING.md">参与改进</a></p>

PPT SVG Editable 是一个 PowerPoint 插件，让你直接在幻灯片里修改 SVG 图。无论是 Origin 绘图软件、Matplotlib、Illustrator、Inkscape 等软件导出的图，还是从网上下载的 SVG 素材，都可以使用。它把 SVG 图片变成一个个独立的文字、线条和形状，并保持和原图一致的外观。

[![演示：转换并修改五张图，再把其中一张组合、缩放、重新拆开](docs/demo.webp)](docs/demo.mp4)

<p align="center"><a href="docs/demo.mp4"><b>观看有声版（69 秒，1440p，英文配音，中英字幕）</b></a></p>

## 用法一览

![1. 转为可编辑；2. 选择同类；3. 照常编辑；4. 组合为 SVG](docs/images/workflow-zh.png)

一张图片会拆成很多独立的部件。例如这张细胞图，转换后有 430 个对象，每一个都可以单独选中、移动和修改，标签仍是文字，可以直接改写。

![同一张细胞图：转换前是选中的一张图片，转换后是全部选中的 430 个对象](docs/images/parts-zh.png)

全部操作都在你的电脑上完成。插件不联网，也不会改动原来的 SVG 文件。

## 和自带转换有什么不同

PowerPoint 自带“转换为形状”，但转换后常常要花很多时间修补。本插件调用的是同一个转换功能，再把其中的错误改正过来。Origin 导出的图差别最大：自带转换会把文字放大好几倍，堆在一起。

![三张图的对比：原图、自带转换、本插件](docs/images/comparison-zh.png)

| PPT 自带转换之后 | 使用本插件 |
|---|---|
| 文字可能明显变小，或放大好几倍 | 字号和原图一致 |
| 部分上标和下标颠倒 | 方向正确 |
| 圆形渐变变成单一颜色，其他渐变被拉伸到错误的位置 | 颜色、方向和位置都和原图一致，仍是可以修改的 PowerPoint 渐变 |
| 图案填充和箭头消失，整组的透明度丢失 | 都会保留 |
| 横竖粗细不同的线条变成一样粗 | 粗细变化和原图一致 |
| 画布不从 0,0 开始的图会整体偏移，画布大小不是整数的图会略微放大，线条还会偏离最多约 0.5 磅 | 位置不变，图片旋转或翻转过也一样 |
| `±`、`°`、`×` 等符号可能换成别的字体 | 和旁边的文字字体一致 |
| 一个标签可能被拆成好几个文本框 | 首尾相接的碎片合并成一个文本框 |
| 所有内容套在多层组合里 | 每个对象都是独立的，已命名并选中 |
| 每次都弹出确认窗口，图复杂时还会弹两次 | 自动确认（超过 2000 个形状时仍会询问） |

## 安装

需要 Windows 和桌面版 PowerPoint 2019 或更新的版本，64 位、32 位均可，不需要管理员权限。

1. 下载本仓库（**Code → Download ZIP**），解压整个文件夹。
2. 保存并关闭 PowerPoint。
3. 在解压后的文件夹里双击 **`Install.cmd`**。
4. 打开 PowerPoint，功能区会多出“**SVG 可编辑**”选项卡。

安装脚本只会把一个 DLL 复制到 `%LOCALAPPDATA%\PptSvgEditable`，并为当前 Windows 用户注册。改过的快捷键保存在注册表 `HKEY_CURRENT_USER\Software\PptSvgEditable`。要全部卸载时，关闭 PowerPoint，双击 **`Uninstall.cmd`**。

因为文件没有数字签名，Windows 可能提示发布者未知。这两个都是很短的文本文件，可以先用记事本打开查看。确认后选“**运行**”，或“**更多信息 → 仍要运行**”。

如果习惯用 PowerShell，或者电脑禁止双击运行，可以在解压后的文件夹里执行：

```powershell
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

如果电脑上所有程序都以管理员身份运行（关闭了 UAC，或使用内置的 Administrator 账号），Windows 会忽略只为单个用户安装的插件。脚本会自动识别这种情况，改为安装到 `Program Files`，供所有用户使用。也可以在上面的命令后加上 `-AllUsers`，并以管理员身份运行。

## 使用

| 按钮 | 作用 |
|---|---|
| **导入 SVG** | 选择 SVG 文件，插入当前页并转换 |
| **转为可编辑** | 转换选中的 SVG。也能修复以前用“转换为形状”转换后文字过大的图 |
| **组合为 SVG** | 把拆开的图重新组合成一张 SVG 图片。选中图里任意一个对象即可；选中多个对象时，只组合选中的部分 |
| **选择同类** | 选中本页所有和当前对象同类的内容：文字按字号和颜色匹配，线条和形状按颜色和粗细匹配 |
| **对象列表** | 打开 PowerPoint 的选择窗格，按名称列出每个对象 |
| **快捷键** | 查看和修改快捷键 |

转换后先点一下空白处，再点要修改的对象。

**要移动或缩放整张图**，点一下图里任意一个对象，再点“**组合为 SVG**”。这样缩放时文字和线条粗细会一起变，用 `Ctrl+G` 组合则不会。需要修改时再点“**转为可编辑**”，会按新的大小重新拆开。

| 默认快捷键 | 功能 |
|---|---|
| `Ctrl+Alt+U` | 转为可编辑 |
| `Ctrl+Alt+G` | 组合为 SVG |

转换后按一次 `Ctrl+Z`，就能回到原来的 SVG。

Office 是中文界面时按钮显示中文，否则显示英文。

可以用 [`examples`](examples) 里的文件试一试。有 Origin 导出的图、公有领域的插图，也有数据虚构的科研图和流程图，[来源和许可见这里](examples/README.md)。

## 编译

运行 `build.ps1`，会把 `src` 编译成 `dist\PptSvgEditable.dll`。它使用 Windows 自带的 C# 编译器和桌面版 Office 自带的互操作库，不需要另外下载。

| 文件 | 作用 |
|---|---|
| `src/Connect.cs` | 功能区按钮和转换流程 |
| `src/Paint.cs` | 渐变、图案、箭头、透明度和画布大小 |
| `src/Stroke.cs` | 粗细不匀的线条的轮廓 |
| `src/Outline.cs` | 读取 SVG 的路径和坐标变换 |
| `src/Pose.cs` | 旋转、翻转和裁剪过的图片 |
| `src/Fixer.cs` | 字号、基线、上下标、字符间距、符号字体、画布裁剪 |
| `src/Arrange.cs` | 取消组合、合并文字、收紧图片、命名、同类匹配 |
| `src/Combine.cs` | 把拆开的部件重新组合成一张 SVG 图片 |
| `src/OneUndo.cs` | 让一次撤销直接回到原图 |
| `src/Shortcuts.cs` | 快捷键及其设置窗口 |
| `src/Package.cs` | 从演示文稿里读取原始 SVG，并生成用来套用填充的临时文件 |
| `src/Confirm.cs` | 代答 PowerPoint 的确认窗口 |
| `src/Lang.cs` | 中英文界面文字 |
| `src/Icons.cs`、`src/icons/` | 功能区图标，由 `docs/brand/make_brand.py` 绘制 |

## 反馈问题

无法保证所有 SVG 图在转换后都和原图 100% 一致。如果出现较大差异，请在项目主页[提交 Issue](../../issues/new/choose)，附上 SVG 文件、转换结果的截图和 PowerPoint 版本号。提交前请去掉未发表或私密的数据，最好用一个能重现问题的小文件。

## 社区

- [LINUX DO](https://linux.do)：本项目认可并感谢 LINUX DO 社区，欢迎佬友们试用和反馈。

## 致谢

视频配音由开源语音模型 [Kokoro](https://huggingface.co/hexgrad/Kokoro-82M) 生成，配乐为本项目合成。示例插图的作者见 [`examples`](examples/README.md)。

代码在 Claude（Anthropic）协助下编写。本项目与微软、OriginLab、Adobe 没有关联。Origin 是 OriginLab 公司的绘图软件，名称和图标归该公司所有，视频里出现只是为了说明图的来源。

## 许可证

[PolyForm Noncommercial 1.0.0](LICENSE.md)。任何非商业用途都可以免费使用、修改和分享本插件，转发时要附上许可证和其中的版权声明。

- **允许**：个人学习和业余项目，以及学校、公立科研机构、慈善组织和政府机构使用。
- **不允许**：出售、放进收费的产品或服务，或用于商业工作。

源代码是公开的，但因为禁止商用，它不属于通常意义上的“开源”许可。[`examples`](examples/README.md) 里他人创作的插图仍按各自的许可使用。以上只是概括，以许可证英文原文为准。

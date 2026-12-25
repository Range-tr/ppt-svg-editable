# Changelog / 更新记录

## 1.2.0

- Letters that a figure keeps only as outlines, common in figures from papers and PDF files, are recognized: each word or line becomes one text box you can retype, also when a whole word is a single shape. If the font is not on your computer, the closest one is used / 只剩轮廓的字母（论文和 PDF 里的图很常见）会被认成文字，每个词或每一行是一个可以改写的文本框；整个词连成一个图形时也可以。电脑上没有原来的字体时，用最接近的字体
- Text that a program placed letter by letter becomes one text box per line / 软件逐个字母摆放的文字，每一行合成一个文本框
- Check for Updates on the ribbon looks for a new version and installs it / 功能区新增“检查更新”，有新版本时可以直接安装
- Shadows, blurs, glows, masks and blend modes, also when written as CSS filter effects, look like the original; only these effects become pictures, the rest stays editable / 阴影、模糊、发光、蒙版和混合模式（包括用 CSS 写的滤镜效果）与原图一致；只有这些效果会变成图片，其他部分仍可编辑
- Figures with thousands of objects convert several times faster / 有几千个对象的图，转换速度快了几倍
- Font sizes are taken from the file instead of being measured, so they are exact, and figures with a lot of text convert faster / 字号直接取自文件，不再靠测量，结果准确，文字多的图也转换得更快
- SVG files made from a PDF, and other files written with very large numbers, can be converted; they used to fail / 由 PDF 转成的 SVG，以及其他数字写得很大的文件，现在可以转换，以前会失败
- SVG icons embedded in a figure, common in cloud architecture diagrams, are shown and can be edited / 嵌在图里的 SVG 图标（云架构图里很常见）能正常显示，也可以编辑
- A PNG or JPG traced into a single path is split into its parts, with each word, box and line as one object / 由 PNG、JPG 描成、整张图只有一条路径的 SVG，会拆成一个个词、方框和线条，可以单独选中
- Vertical text stays vertical text with the right size and place / 竖排文字转换后仍是竖排文字，大小和位置正确
- Ring charts and progress rings drawn with dashed lines look right / 用虚线画成的环形图和进度环能正确显示
- Parts that lie outside the page of the figure, or outside a clipped area, no longer appear after converting / 伸到画布或裁剪区域外面的部分，转换后不再露出来
- Pictures a figure only links to are included when they are in the same folder / 图里只写了文件名的图片，放在同一个文件夹时会一起导入
- Text along a curve, slanted text, and shapes moved or rotated by CSS end up in the right place / 沿曲线排列的文字、斜切出来的斜体字，以及用 CSS 移动或旋转的图形，位置都正确
- Figures no longer stop halfway or lose shapes because of unusual but valid paths and sizes / 图里有不常见的路径或尺寸写法时，不再只显示一半或缺少图形
- Fonts that are not on your computer are replaced by the closest installed one, with the spacing adjusted to fit / 电脑上没有的字体，换成最接近的已安装字体，并调整间距
- Overlapping parts of one shape stay filled instead of becoming holes / 同一个图形里互相重叠的部分保持填充，不再变成空洞
- Dashed lines with round or square ends keep their dash length and gaps, also after Combine to SVG / 圆头、方头虚线的长度和间隔与原图一致，组合为 SVG 之后也一样
- Pictures inside a figure keep their exact colors and sharpness, however often you combine and split it / 图里的图片反复组合、拆开后，颜色和清晰度都不变
- Splitting a combined figure again keeps thin lines and flipped or rotated shapes exactly in place / 组合后再次拆开，细线以及翻转、旋转过的图形位置不变
- Stroke outlines drawn only inside a shape, as in Figma, keep their width / 只画在形状内侧的描边（Figma 常见）粗细不变
- Emoji keep their color, size and place, also when the figure sets the position of every letter / 表情符号的颜色、大小和位置与原图一致，逐字定位的文字里也一样
- Layers completely hidden under a full-page background, for example the frames of an animated figure, are left out, so these figures convert quickly / 被整页底色完全盖住的内容（例如动画图里叠在一起的每一帧）不再转换，这类图转换得很快
- Compressed .svgz files can be imported / 可以导入压缩过的 .svgz 文件
- Files that are not quite valid, for example copied from a web page, cut off, or saved in GBK, are repaired when importing / 写法不规范的文件（例如从网页复制的、没有下载完整的、用 GBK 编码保存的），导入时会自动修好

## 1.1.0

- Language setting on the ribbon: same as PowerPoint, Chinese or English / 功能区可以设置界面语言：跟随 PowerPoint、中文或 English
- Importing an SVG onto a slide that already has groups no longer shows an "Integer out of range" error / 页面上已有组合时导入 SVG，不再弹出 “Integer out of range” 错误
- Combine to SVG works when the figure touches the edge of the slide; it used to say that this PowerPoint cannot export SVG / 图正好贴着页面边缘时也能组合为 SVG，以前会提示这个版本的 PowerPoint 不能导出 SVG
- Labels written in several languages are kept when importing, common in Illustrator figures; the one that matches your language is shown / 导入时保留多语言标签（常见于 Illustrator 的图），并显示和界面语言相同的那一种
- Figures that would become more than 1,000 objects: choose to merge matching data points into one object each, or split them all / 拆开后超过 1000 个对象的图：可以选择把同一种数据点合并成一个对象，也可以逐个拆分
- Works with files from many more programs, checked with figures from draw.io, Mermaid, PlantUML, Graphviz, Matplotlib, Plotly, ECharts, Vega, ggplot2, gnuplot, LibreOffice, Tableau, QGIS, ChemDraw, TikZ, Excalidraw, D3.js, MathJax, RDKit, abcjs and others / 支持更多软件导出的文件，用 draw.io、Mermaid、PlantUML、Graphviz、Matplotlib、Plotly、ECharts、Vega、ggplot2、gnuplot、LibreOffice、Tableau、QGIS、ChemDraw、TikZ、Excalidraw、D3.js、MathJax、RDKit、abcjs 等软件的图检查过
- SVG files that are pasted or dragged in go through the add-in, with the same result as Import SVG / 粘贴和拖入的 SVG 文件也会经过插件，效果和“导入 SVG”一样
- Import SVG places one complete picture; choose Make Editable when you want to split it / “导入 SVG”放入的是一张完整的图片，需要时再点“转为可编辑”
- Text in draw.io and Mermaid figures stays text / draw.io、Mermaid 图里的文字仍是文字
- Spaces at the start of a piece of text are kept, for example before the unit in an Origin axis title / 保留一段文字开头的空格，例如 Origin 坐标轴标题里单位前面的空格
- See-through colors and shadows written in newer ways are shown correctly / 用较新写法表示的半透明颜色和阴影能正确显示
- One Undo always goes back to the picture; it could stop halfway in small figures / 撤销一次总能回到原图，以前遇到对象很少的图可能停在半途
- The "Text is not SVG" notice in draw.io files is removed / 去掉 draw.io 文件里 “Text is not SVG” 的提示语
- draw.io files too large for PowerPoint to open can be converted / PowerPoint 打不开的大型 draw.io 文件也能转换
- Splitting a combined figure again keeps labels in one piece, and lines, pictures and arrows in the right place and width / 组合后再次拆分，标签不会散开，线条、图片和箭头的位置和粗细保持准确
- Clipped shapes and pictures stay clipped / 裁剪过的图形和图片仍然保持裁剪
- Bold, italic or underlined words inside a line, letter spacing, and lines mixing Chinese and English match the original / 一行里部分加粗、倾斜、加下划线的文字，字符间距，以及中英文混排，都和原图一致
- Labels centered on a line, common in ECharts and D3 charts, keep their height / ECharts、D3 图表里常见的垂直居中文字，高度和原图一致
- Gradients stay when a shape is reused several times in one figure / 一个图形在图里重复使用多次时，渐变不再丢失
- Figures with many nested groups or thousands of objects convert much faster / 嵌套组很多或有几千个对象的图，转换快得多
- New examples made with draw.io, ECharts and Matplotlib / 新增用 draw.io、ECharts 和 Matplotlib 生成的示例图
- New video, with a draw.io diagram and figures from 15 programs, which plays on a web page / 新视频，加入 draw.io 流程图和 15 种软件导出的图，可以在网页上直接播放

## 1.0.0

First public version. / 首个公开版本。

- Convert SVG pictures into separate, named objects / 把 SVG 转成独立、已命名的对象
- Correct font size, superscripts, position and symbol fonts / 修正字号、上下标、位置和符号字体
- Keep gradients, pattern fills, arrowheads and transparency, which PowerPoint's own conversion changes or drops / 保留渐变、图案填充、箭头和透明度，PowerPoint 自带转换会改变或丢掉它们
- Lines that are thicker in one direction than the other keep their shape / 横竖粗细不同的线条，转换后粗细变化不变
- Rotated, flipped and cropped pictures convert in the right place / 旋转、翻转或裁剪过的图片，转换后位置正确
- Combine to SVG: turn the pieces back into one SVG picture that scales as a whole, and split it again later / 组合为 SVG：把拆开的图重新变成一张可以整体缩放的 SVG，之后还能再拆开
- Converted and combined figures match the original more closely: line positions, character spacing and font sizes are corrected / 转换和组合后的图更接近原图：修正了线条位置、字符间距和字号
- Shortcut keys for converting and combining, which can be changed / 转换和组合都有快捷键，可以自己修改
- One Undo goes back to the original SVG / 撤销一次就回到原来的 SVG
- Select Similar and Object List / 选择同类和对象列表
- Chinese and English interface / 中英文界面
- Installer support for 64-bit and 32-bit PowerPoint / 安装脚本支持 64 位和 32 位 PowerPoint
- Installs correctly when the Windows user name has spaces or Chinese characters, and when UAC is off / Windows 用户名带空格或中文，以及关闭 UAC 时，都能正常安装
- Install and uninstall by double-clicking; the script waits until PowerPoint has fully closed / 双击即可安装和卸载，会自动等待 PowerPoint 完全退出
- Figures whose canvas does not start at 0,0 or is not a whole number in size keep their exact position / 画布不从 0,0 开始或大小不是整数的图，位置也保持准确
- Automatic install and load test / 自动安装和加载测试
- Self-test for checking other PowerPoint versions / 用于检查其他 PowerPoint 版本的自测脚本

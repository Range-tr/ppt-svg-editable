# Changelog / 更新记录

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

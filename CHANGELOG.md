# Changelog / 更新记录

## 1.0.0

First public version. / 首个公开版本。

- Convert SVG pictures into separate, named objects / 把 SVG 转成独立、已命名的对象
- Correct font size, superscripts, position and symbol fonts / 修正字号、上下标、位置和符号字体
- Combine to SVG: turn the pieces back into one SVG picture that scales as a whole, and split it again later / 组合为 SVG：把拆开的图重新变成一张可以整体缩放的 SVG，之后还能再拆开
- Converted and combined figures match the original more closely: line positions, character spacing and font sizes are corrected / 转换和组合后的图更接近原图：修正了线条位置、字符间距和字号
- Shortcut keys for converting and combining, which can be changed / 转换和组合都有快捷键，可以自己修改
- One Undo goes back to the original SVG / 撤销一次就回到原来的 SVG
- Select Similar and Object List / 选择同类和对象列表
- Chinese and English interface / 中英文界面
- Installer support for 64-bit and 32-bit PowerPoint / 安装脚本支持 64 位和 32 位 PowerPoint
- Installs correctly when the Windows user name has spaces or Chinese characters, and when UAC is off / Windows 用户名带空格或中文，以及关闭 UAC 时，都能正常安装
- Install and uninstall by double-clicking; the script waits until PowerPoint has fully closed / 双击即可安装和卸载，会自动等待 PowerPoint 完全退出
- The position is compared with the original picture and corrected only when it is really off, so other PowerPoint versions are handled too / 转换后先和原图对比位置，确实偏了才修正，适应不同版本的 PowerPoint
- Automatic install and load test / 自动安装和加载测试
- Self-test for checking other PowerPoint versions / 用于检查其他 PowerPoint 版本的自测脚本

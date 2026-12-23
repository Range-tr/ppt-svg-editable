# Contributing / 参与改进

The most useful contribution is an SVG that converts badly, with a screenshot of how it should look.
最有帮助的是一个转换效果不好的 SVG，加上一张正确效果的截图。

## Changing the code / 修改代码

1. Close PowerPoint, then run `build.ps1` and `install.ps1`. / 关闭 PowerPoint，运行 `build.ps1` 和 `install.ps1`。
2. Close PowerPoint and run `tests/selftest.ps1`, which converts every example, compares it with its original, and checks Undo, Combine to SVG and splitting again. / 关闭 PowerPoint，运行 `tests/selftest.ps1`，它会转换全部示例图并和原图对比，还会检查撤销、组合为 SVG 和再次拆分。
3. Say in the pull request which figures you tested, and in which PowerPoint version. / 在 Pull Request 里写明测试过的图和 PowerPoint 版本。

Contributions are shared under the same [license](LICENSE.md) as the project, which does not allow commercial use.
提交的内容采用和本项目相同的[许可证](LICENSE.md)，禁止商用。

The code uses C# 5, so it builds with the compiler included in Windows.
代码使用 C# 5，用 Windows 自带的编译器就能编译。

Only add artwork you may share, and list its source in `examples/README.md`.
只添加允许公开分享的图，并在 `examples/README.md` 里注明来源。

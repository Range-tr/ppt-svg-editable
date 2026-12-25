# Contributing / 参与改进

The most useful contribution is an SVG that converts badly, with a screenshot of how it should look.
最有帮助的是一个转换效果不好的 SVG，加上一张正确效果的截图。

## Changing the code / 修改代码

1. Close PowerPoint, then run `build.ps1` and `install.ps1`. / 关闭 PowerPoint，运行 `build.ps1` 和 `install.ps1`。
2. Close PowerPoint and run `tests/selftest.ps1`, which converts every example, compares it with its original, and checks Undo, Combine to SVG and splitting again. / 关闭 PowerPoint，运行 `tests/selftest.ps1`，它会转换全部示例图并和原图对比，还会检查撤销、组合为 SVG 和再次拆分。
3. Say in the pull request which figures you tested, and in which PowerPoint version. / 在 Pull Request 里写明测试过的图和 PowerPoint 版本。

Contributions are shared under the same [license](LICENSE) as the project, Apache 2.0.
提交的内容采用和本项目相同的[许可证](LICENSE)，即 Apache 2.0。

The code uses C# 5, so it builds with the compiler included in Windows.
代码使用 C# 5，用 Windows 自带的编译器就能编译。

Only add artwork you may share, and list its source in `examples/README.md`.
只添加允许公开分享的图，并在 `examples/README.md` 里注明来源。

## Publishing a version / 发布新版本

1. Raise `AssemblyFileVersion` in `src/Connect.cs`, run `build.ps1`, and add a section with the same number to `CHANGELOG.md`. / 修改 `src/Connect.cs` 里的 `AssemblyFileVersion`，运行 `build.ps1`，并在 `CHANGELOG.md` 里写好同一个版本号的更新内容。
2. Commit, then push a tag such as `v1.2.0`. The release is created automatically, and *Check for Updates* offers it from then on. / 提交后推送标签，例如 `v1.2.0`。发布页会自动生成，之后用户点“检查更新”就能看到。

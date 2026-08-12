# 尺寸标注工具

一款面向 Windows 10/11 的工程尺寸与公差快速录入工具，可将常用尺寸标注写入正在运行的 Microsoft Excel 或 WPS 表格。

![程序界面](docs/images/preview.png)

## 功能

- 上下偏差实时预览，并按上标/下标格式写入单元格
- 对称公差 `±` 快速录入
- IT14 公差查询
- 角度公差录入
- 形位公差与常用前缀
- 自定义前缀管理
- 窗口置顶、自由缩放及 Windows 风格标题栏
- 支持 Microsoft Excel 与 WPS 表格

## 下载

普通用户请从仓库的 **Releases** 页面下载 `tolerance-annotation-tool-v1.0.0-win-x64.zip`，解压后双击 `尺寸标注工具.exe`。

程序为 64 位版本，适用于 Windows 10、Windows 11。由于当前版本没有商业代码签名证书，首次运行时 Windows 可能显示“未知发布者”或 SmartScreen 提示。

## 使用方法

1. 打开 Excel 或 WPS 表格并选中目标单元格。
2. 在工具中选择模式、前缀并输入尺寸和公差。
3. 检查实时预览。
4. 点击“写入 Excel”，或按 `Ctrl + Enter`。

`Esc` 可清空输入并恢复默认上下差模式。

## 从源码运行

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File .\尺寸标注工具.ps1
```

也可以直接双击 `start.bat`。

## 构建 EXE

需要 Windows PowerShell 5.1 和 PS2EXE 1.0.18：

```powershell
Install-Module ps2exe -RequiredVersion 1.0.18 -Scope CurrentUser
.\build\Build-Exe.ps1
```

构建结果输出到 `dist/`。

## 测试

```powershell
.\tests\Test-UiContract.ps1 -Check All
```

## 数据与隐私

程序仅连接本机当前正在运行的 Excel/WPS 实例，不包含网络上传功能。自定义前缀与日志保存在程序所在目录。

## 许可证

当前仓库未声明开源许可证。源代码公开可见不代表自动授予复制、修改或再分发权利。

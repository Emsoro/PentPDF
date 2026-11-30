# PentPdf

基于 [Werfs](D:\Cplusplus\Werfs)（WAML + C++20 + MVVM 自绘框架）和 **PDFium 静态库**的单文件 PDF 阅读器，界面与交互参考 SumatraPDF。

## 功能

- 上方菜单（File / View / Annotate）+ 工具栏；左侧目录树可隐藏/显示（`F9` 或 TOC 按钮）、展开/收缩、点击跳页。
- 三种浏览模式：**单页 / 双页 / 上下连续滚动**；支持缩放、滚轮、翻页、pan。
- PDF 文本选择与复制；**高亮**、**笔记**、注释列表（跳转/删除），注释保存在文档旁的 `<name>.pentpdf.json`。
- 有未保存注释时，`File ▸ Close` / `Ctrl+W` 会弹出「保存 / 不保存 / 取消」确认。
- Light / Dark 主题切换。

EPUB / MOBI 尚未实现（按计划 P1/P2；PDF 主链路已完整可用）。

## 构建

```powershell
pwsh -File build.ps1 release -Run     # /MT 全静态编译 + --selftest
pwsh -File build.ps1 debug            # WAML 从磁盘读，改界面免重编
pwsh -File build.ps1 clean
```

产物：`build\PentPdf.exe`。只依赖 Windows 系统 DLL，无 `pdfium.dll`。

可选环境变量：

- `WERFS_DIR`：Werfs 仓库路径（默认 `D:\Cplusplus\Werfs`）
- `VCPKG_ROOT`：vcpkg 根目录（默认使用 `c:\vcpkg` 的 `x64-windows-static`）
- `PENT_OUT`：输出目录

## 运行

```powershell
.\build\PentPdf.exe                              # 空窗口，File ▸ Open
.\build\PentPdf.exe --doc=D:\path\to\book.pdf    # 直接打开（必须用 --doc= 形式）
.\build\PentPdf.exe --selftest                   # 无窗口自检，结果写入 selftest.log
```

> `--doc=` 必须带等号且作为一个参数。Werfs 的 `SampleHost` 会把任何裸参数当作 WAML 文件路径。

## 依赖与授权

- Werfs 0.14.2.0（MIT）：本仓库复用了它的框架源码与共享宿主；并按需要暴露了通用的 `AddCommonWidgetProps()`。
- PDFium（BSD-3-Clause）：静态库来自 `kernoeb/pdfium-static` `chromium/8136`，头文件来自 `bblanchon/pdfium-binaries` `chromium/8138`（API 兼容，selftest 已验证）。授权文本见 `third_party/pdfium/LICENSE`。
- nlohmann-json（MIT）：仅头文件，来自 vcpkg `x64-windows-static`。

详细实施计划、风险登记和验证记录见 `CODE_PLAN.md`。

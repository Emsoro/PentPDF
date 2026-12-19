# PentPDF

**版本：1.4.0.0**

基于 [Werfs](D:\Cplusplus\Werfs)（WAML + C++20 + MVVM 自绘框架）和 **PDFium 静态库**的单文件 PDF 阅读器，界面与交互参考 SumatraPDF。

## 功能

- 顶部紧凑工具栏：打开、保存、选择 / 平移 / 高亮 / 笔记 / 笔绘、单页 / 双页 / 连续、缩放、翻页、页码、搜索、主题、关于。工具栏 SVG 图标全部内嵌进 exe，单独拷贝可执行文件即可完整显示。
- 「关于」卡片：显示版本、官网链接与后台更新检查——打开时用 WinHTTP 拉取官网 `apps.json`，显示「正在检查更新… / 已是最新版本 / 发现新版本 x.y.z / 检查更新失败」，有新版本时出现「下载更新」按钮，点击用默认浏览器打开下载地址。
- 使用 Werfs 新版无边框窗口与页面自绘标题栏；工具栏下方是合并页签行：左侧目录 / 注释改用 `TabView` 分段皮肤和 `OutlineView` 导航面板，右侧为文档标签，可同时打开多个文档；目录折叠开关固定在文档标签栏左侧，折叠后左栏不占宽度；标签标题保持单行，点击后不残留焦点框。
- 目录 / 注释列表支持滚动条，可滚动到底部并选择末尾条目；滚轮在侧栏空白处也能透传到列表。搜索框的上一个 / 下一个使用更大的箭头，侧栏工具行更紧凑。
- 默认启动恢复上次会话：退出时仍打开的文档、每个文件各自的页码 / 缩放 / 浏览模式、侧栏选择与目录展开状态，以及窗口位置 / 尺寸 / 最大化状态；连续模式会直接滚动到记住的页，不只是把页码框改回去。已关闭文档只留在最近历史里，不会重新打开。首次启动按显示器工作区限制窗口，不遮挡系统任务栏。多显示器混合 DPI（如主屏 100% + 副屏 200%）下，最大化、跨屏拖动和重启恢复均按所在显示器正确换算。
- 三种浏览模式：**单页 / 双页 / 上下连续滚动**；新打开的文档默认进入连续模式（之前打开过的文件恢复各自记住的浏览模式）；单页 / 双页按整页适配视口，滚轮每格翻一页（双页一次翻一个跨页）；连续模式按宽度适配并自由滚动。支持缩放、键盘翻页与 pan。
- PDF 文本选择与复制；**高亮**、**笔记**、**笔绘**、注释列表（跳转/删除），注释保存在文档旁的 `<name>.pentpdf.json`。笔记弹框可直接输入/编辑文本，支持回车换行。
- 高亮为等高圆角荧光笔色带。新建注释时写入 sidecar，重启后仍按各注释自身样式显示。
- **EPUB 格式支持**：ZIP 解包、OPF spine / 导航、XHTML 重排分页（一页一屏，整页缩放不重排文字）、图片、简化 CSS 子集（颜色、字号、粗斜体、背景/边框盒子、浮动图片、`display:none` 隐藏元素、表格）、章节目录、全文搜索、选区、高亮 / 笔记 / 笔绘与 PDF 共用同一套模型。仍不支持 JS 与复杂 CSS 布局。
- **DOCX 格式支持（重排阅读）**：OOXML 包解析、样式继承与主题字体/颜色、标题目录、中英文编号列表、表格（跨页拆行/表头重复/合并单元格/边框/底纹/垂直对齐）、内联图片、超链接、分页与节断点；页眉页脚与 `PAGE/NUMPAGES` 域、脚注/尾注、自定义制表位与前导符、中文避头尾、首行缩进、段首全角空格与空行占位均已支持。全文搜索、选区、高亮 / 笔记 / 笔绘、多标签与阅读位置恢复与 EPUB 共用同一套模型。定位为按窗口重排的阅读视图，**不追求 Word 精确分页/打印版式**；仅支持 `.docx`，不支持旧版 `.doc` 或加密文件。
- **XLSX 格式支持（只读浏览）**：OOXML 包解析、sheet 左侧目录（点击切换）、虚拟表格（只渲染可见行/列，按视口切分成虚拟页）、行号与列标、共享字符串与内联字符串、公式缓存结果、数字格式与 1900/1904 日期、字体/字号/粗斜体/颜色/填充/边框/对齐/自动换行、列宽行高、合并单元格、隐藏行列；水平滚动（底部滚动条 / `Shift`+滚轮 / pan）与垂直滚动复用现有浏览框架。字号、行高、列宽按 Excel 的 72 DPI 点值换算到 96 DPI 显示单位；无缓存值的可见公式支持 SUM / AVERAGE / MIN / MAX / IF / IFERROR / ROUND / CONCAT / COUNT / ABS / INT / MOD / AND / OR / NOT 等安全兜底计算（不构成完整 Excel 计算引擎）。已解析冻结窗格、筛选 Saved State、条件格式与错误值并渲染其只读展示；定位为**只读浏览**，不提供编辑/保存回写、宏或 `.xls` 支持。百万行 / XFD 满列按“首屏秒开 + 虚拟页”处理：工作表只建立行号到 XML 偏移的索引，单元格按 256 行块按需解析并受 LRU 限制，渲染页也有独立 LRU；超过 2 MB 的工作表在后台流式写入临时文件并渐进索引，首屏先立即可见，索引完成后再刷新筛选/合并/条件格式元数据。
- **健壮性**：ZIP 解压大小/条目数上限、XML 单部件大小/节点数/深度上限；对非 ZIP、损坏、加密 OLE2/OOXML、`.doc`、`.xls` 与空文档给出明确提示；已用 200 页 DOCX 与 1,048,576 行 XLSX 验证打开与跳转性能。
- 有未保存注释时，`Ctrl+W` / 标签页关闭会弹出「保存 / 不保存 / 取消」确认；右键标签可选择「关闭 / 关闭其他 / 关闭全部」，批量关闭也会逐条处理未保存注释。
- Light / Dark 主题切换。

MOBI 尚未实现（按计划 P2）；PDF / EPUB / DOCX / XLSX 主链路已可用，DOCX 为 Reflowable 重排阅读视图（不复制 Word 的精确分页结果），XLSX 为只读虚拟表格视图（不追求与 Excel 的打印分页一致）。XLSX 冻结行列在跨页滚动与水平滚动时保持可见；条件格式支持常见 cellIs / containsText / expression / colorScale / dataBar；筛选尊重保存状态中的隐藏行。百万行按“首屏 + 后台索引”加载，行块与虚拟页缓存有上限；搜索覆盖所有 sheet 的单元格，命中结果可在 sheet 间跳转（单次最多 2000 条）。

## 构建

```powershell
pwsh -File build.ps1 release -Run     # /MT 全静态编译 + --selftest
pwsh -File build.ps1 debug            # WAML 从磁盘读，改界面免重编
pwsh -File build.ps1 clean
```

产物：`build\PentPDF.exe`。只依赖 Windows 系统 DLL，无 `pdfium.dll`。

编译缓存：检测到 [ccache](https://ccache.dev)（`winget install Ccache.Ccache`）时自动启用，缓存目录默认 `.\.ccache`（可用 `-CcacheDir` 或 `CCACHE_DIR` 指定，容量上限默认 5G 可用 `CCACHE_MAXSIZE` 覆盖），`-Clean` 不会清空缓存；启用时调试信息改用 `/Z7`（写入 obj）以便缓存，构建结束打印命中统计。`-NoCcache` 可临时禁用。

可选环境变量：

- `WERFS_DIR`：Werfs 仓库路径（默认 `D:\Cplusplus\Werfs`）
- `VCPKG_ROOT`：vcpkg 根目录（默认使用 `c:\vcpkg` 的 `x64-windows-static`）
- `PENT_OUT`：输出目录

## 运行

```powershell
.\build\PentPDF.exe                              # 恢复上次会话；无历史时为空窗口
.\build\PentPDF.exe --doc=D:\path\to\book.pdf    # 直接打开（必须用 --doc= 形式）
.\build\PentPDF.exe --selftest                   # 无窗口自检，结果写入 selftest.log
```

> `--doc=` 必须带等号且作为一个参数。Werfs 的 `SampleHost` 会把任何裸参数当作 WAML 文件路径。

### 快捷键与翻页

- `Ctrl+1` / `Ctrl+2` / `Ctrl+3`：单页 / 双页 / 连续模式。
- 单页、双页模式：`↑`/`↓`、`←`/`→`、`PageUp`/`PageDown` 翻页（双页每次翻一个跨页）；鼠标滚轮每格直接翻一页，不再做页内小幅滚动。
- 连续模式：`↑`/`↓`、`PageUp`/`PageDown` 与滚轮自由滚动，`←`/`→` 跳到上/下一页；右侧滚动条可拖动或点击跳转。
- `Home` / `End`：第一页 / 最后一页（连续模式下滚到顶 / 底）。

翻页和模式切换已做缓存优化：页面尺寸在打开时测一次，渲染位图按页缓存并以 `shared_ptr` 复用，连续模式不再每次重绘都遍历 PDFium 加载页面。

## 依赖与授权

- Werfs 0.23.1.0（MIT）：本仓库复用了它的框架源码与共享宿主；并按需要暴露了通用的 `AddCommonWidgetProps()`。
- PDFium（BSD-3-Clause）：静态库来自 `kernoeb/pdfium-static` `chromium/8136`，头文件来自 `bblanchon/pdfium-binaries` `chromium/8138`（API 兼容，selftest 已验证）。授权文本见 `third_party/pdfium/LICENSE`。
- nlohmann-json（MIT）：仅头文件，来自 vcpkg `x64-windows-static`。
- zlib（zlib License）：EPUB 的 DEFLATE 解压，静态链接 vcpkg `x64-windows-static`。

详细实施计划、风险登记和验证记录见 `CODE_PLAN.md`。

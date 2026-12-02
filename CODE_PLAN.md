# PentPdf 实施计划（Code Plan）

> 日期：2026-11-30
> 工作目录：`D:\Cplusplus\PentPdf`（当前为空）
> 框架基线：`D:\Cplusplus\Werfs` 0.14.2.0（**不修改 Werfs 仓库**，单向依赖）
> 目标产物：`PentPDF.exe` —— 单文件、无第三方 DLL，类 SumatraPDF 的阅读器
> 技术栈：WAML + C++20 + MVVM（Werfs）+ PDFium（静态）+ MSVC /MT

---

## 0. 一句话目标与取舍

用 Werfs 的 WAML/MVVM 与自绘引擎做界面，用 PDFium 做 PDF 解析/渲染/文本层，实现：

- 上方菜单栏 + 工具栏；左侧目录树（书签/章节），**可显示/隐藏、逐级展开收缩、点击跳转对应页**
- 中间文档视图：**单页 / 双页 / 上下连续滚动三种浏览模式**，缩放、滚轮、选区
- 文本选择后：复制、高亮、写笔记、添加注释；注释可列表、跳转、删除、落盘
- **新增注释或笔记后文档标记为"已修改"；关闭时弹确认（保存 / 不保存 / 取消）**，取消则文档保持原样
- 支持 PDF；EPUB、MOBI 按优先级分阶段接入
- **全静态链接成单个 exe**（系统 DLL 除外）

取舍（尊重用户给的降级条件）：**PDF + 高亮 + 笔记 + 注释是 P0，必须先可用**；EPUB 是 P1，MOBI 是 P2。任何阶段都不因为 EPUB/MOBI 的复杂度阻塞 PDF 交付。

---

## 1. 调研结论（已核对，不是臆测）

### 1.1 Werfs 可直接复用的能力

| 需要 | Werfs 现有能力 | 证据 |
|---|---|---|
| 上方菜单（含二级） | `MenuBar` / `MenuFlyout` / `MenuFlyoutSubItem` | `samples/editor/Editor.waml` 86–143 行 |
| 左侧目录 | `TreeView` + `TreeNode`/`ITreeItem`，`ItemsSource`/`SelectedItem`(TwoWay)/`ScrollOffset` | `framework/src/core/Controls.h` 1084–1170；`Types.cpp` 370–386 |
| 工具栏 | `CommandBar` / `AppBarButton`（窄窗自动溢出） | `Editor.waml` 148–160 |
| 笔记编辑 / 模态 | `TextBox`(多行、选区、`Ctrl+A/C/V/X`) + `ContentDialog`（IsOpen/Result 双向） | README §文本编辑、`Editor.waml` 207–214 |
| 画 PDF 页 | `PaintCtx::DrawBitmap(const Bitmap*, Rect, Rect* clip)`，`Bitmap` 为 0xAARRGGBB 行主序 | `framework/src/core/Core.h` 228–283 |
| 输入 | `SampleHost` 完成 Win32→DIP 换算、鼠标/键盘/滚轮分发、快捷键表、`--selftest` | `SampleHost.cpp` 108/315/489/809–964 |
| 单 exe 资源 | `.rc` 内嵌 WAML(RCDATA) + 图标 + VERSIONINFO；manifest 走 `/MANIFESTINPUT` | `samples/editor/resources/app.rc` |
| 命令 | `wui::ICommand::{CanExecute,Execute}`、`RelayCommand`，控件从 Ref 槽取命令调用 | `framework/src/mvvm/Mvvm.h` 249–276 |

`SampleHost` 已经把菜单浮层、模态、DPI 感知、`--selftest`（加载 WAML→编译→绑定→建窗口→画一帧→检查 `BindingErrorCount()==0`）串好了，本项目只需复用，不重写窗口循环。

**实现差异（已落地）**：
- WAML 解析器只允许 `wui`/`x` 前缀（`nsAliases` 恒为空），因此自定义控件注册名是 **`wui/DocumentView`**，标记里直接写 `<DocumentView .../>`，不能用 `reader:DocumentView`。
- 按用户授权，在 Werfs `Types.h/.cpp` 新增了一个通用公开函数 `AddCommonWidgetProps(TypeInfo&)`，内部调用已有的 `AddLayoutProps`；内置控件行为不变，应用自定义控件可复用同一套常见属性（Margin/Width/Height/Grid.*/DataContext/Opacity…）。今后若发现内置控件缺 WPF 常见属性，直接在该类型注册处补属性并在控件里实现，再跑 Werfs tests + PentPdf selftest 验证。

### 1.2 PDFium 静态库来源（已验证）

- **静态库**：`kernoeb/pdfium-static`，release `chromium/8136`，资源 `pdfium-windows-x64.lib`（约 33 MB，SHA-256 `4645107b7368422853f78995e43d2f49e639d9df0369ea12a9e4ebe439c54dec`）。README 明确：`pdf_is_complete_lib=true`、无 V8、无 XFA、release 无符号；静态库按 `/MT` 构建（与本项目 /MT 匹配）。
- **头文件**：该仓库不带头文件。bblanchon 的 release 没有 8136，最近的是 `chromium/8138`（差 2 个分支），取其 `pdfium-win-x64.tgz` 中的 `include/`。所用 C API 长期稳定；**ABI smoke test 已通过**（selftest 打开 fixture、提取文本、渲染位图）。
- **静态链接修正**：SDK 头文件在 `WIN32` 下默认给 C API 加 `__declspec(dllimport)`，会生成 `__imp_FPDF_*` 未解析符号。在 vendored `fpdfview.h` 中增加 `FPDF_STATIC` 分支（定义为空导出），构建脚本统一加 `/DFPDF_STATIC`。
- vcpkg 在 `c:\vcpkg`，已有 `x64-windows-static`；`zlib`、`nlohmann-json`、`minizip`、`pugixml` 的 port 都存在；**没有 libmobi port**（MOBI 阶段需 vendor 源码）。
- Werfs 自带 `build.ps1` 用 `/MD`（动态 CRT）。本项目写自己的 `build.ps1`，引用 Werfs 源码但统一 `/MT`，**不改 Werfs 一行代码**。

### 1.3 必须继承的 Werfs 血泪教训（来自其 `CODE_PLAN.md`）

1. **事件型属性必须 `TwoWay` + 边沿信号**（§7.16）：`OneWay` 会忽略控件侧写入；且值相等不通知，所以"同一个索引/选区第二次触发"必须写值后立刻复位（如 `-1`/`0`），否则第二次无效。选区、注释请求都按此设计。
2. **DIP 与像素分开**（§7.6）：布局/命中在 DIP；输入先 `ToDip`；`WM_DPICHANGED` 后刷新缩放。200% 必须实测。
3. **滚动内容必须真的平移像素**（§7.15）：本项目的文档视图**自己管理滚动**，不套 `ScrollViewer`，避免双重滚动和"滚动条动、内容不动"。`PaintTreeAt`/`PaintChildrenAt` 的偏移对称规则照旧。
4. **浮层/模态不要在回调里删除自己**（§7.18）：`ContentDialog` 复用 Werfs 的实现，不自建浮层。
5. **资源类型用数字常量、manifest 走 linker、资源打包要有门禁**（§7.8）；`--selftest` 必须包含真实绘制。
6. **绑定路径拼错是静默失败**（§7.2）：启动时检查 `BindingErrorCount()==0`，属性名以 ReaderVm 为准，WAML 里逐个核对。
7. **SmartScreen ACL**：自动化会话产出的 exe 可能带 `S-1-4-*` SID 被误拦截；输出目录避开自动化创建目录，验收时跑 `icacls ... | findstr /i "S-1-4"`。

---

## 2. 总体架构

```
┌─────────────────────────────────────────────────────────────┐
│ Win32 窗口 / SampleHost                                     │
│  D2D1 + DWrite + DPI + 输入分发 + 快捷键 + --selftest        │
└──────────────────────────┬──────────────────────────────────┘
                           │ WAML 实例化 + Binding
┌──────────────────────────▼──────────────────────────────────┐
│ Reader.waml                                                 │
│  MenuBar / CommandBar / TreeView(目录+注释) / ContentDialog  │
│  <reader/DocumentView>  ← 自定义控件                        │
└──────────────────────────┬──────────────────────────────────┘
                           │ OneWay/TwoWay
┌──────────────────────────▼──────────────────────────────────┐
│ ReaderVm（页面/浏览模式/目录/缩放/工具/选区/注释/脏标记/命令） │
└──────────────────────────┬──────────────────────────────────┘
                           │ IDocument 抽象
        ┌──────────────────┼──────────────────┐
        ▼                  ▼                  ▼
  PdfDocument        EpubDocument        MobiDocument
  (PDFium 静态)      (zip+XML, P1)       (libmobi, P2)
        └──────────────────┼──────────────────┘
                           │ Page{ Bitmap, TextSpans, Outline }
                           ▼
              DocumentView::OnPaint → PaintCtx::DrawBitmap
```

关键设计：**一个自定义视图控件吃所有格式**。后端只负责产出「页位图 + 可检索文本片段 + 大纲」，UI、选区、注释、缩放、滚动逻辑只有一份。

---

## 3. 目录结构

```
D:\Cplusplus\PentPdf\
├─ CODE_PLAN.md                    ← 本文件
├─ build.ps1                       ← 主构建：直接调 cl/link/rc，统一 /MT
├─ CMakeLists.txt                  ← 可选（后期同步，非主路径）
├─ app\
│  ├─ App.cpp                      ← wWinMain：注册自定义类型、PDFium 初始化、服务注入、HostOptions
│  ├─ Reader.waml                  ← 全部界面声明
│  ├─ ReaderVm.h / ReaderVm.cpp    ← 页面/目录/工具/选区/注释/命令
│  └─ resources\
│     ├─ PentResource.h            ← 唯一资源 id 段（如 IDR_WAML_PENT=301, IDI_APP=303）
│     ├─ app.rc                    ← ICON + WAML_DOC RCDATA + VERSIONINFO
│     ├─ app.manifest              ← PerMonitorV2，必须由 /MANIFESTINPUT 注入
│     └─ app.ico
├─ widgets\
│  ├─ DocumentView.h / .cpp        ← 自定义 Widget：渲染、命中、选区、滚动、注释绘制
│  └─ ReaderTypes.cpp              ← TypeRegistry 注册 reader/DocumentView（含通用属性表）
├─ core\
│  ├─ Document.h                   ← IDocument / IPage / TextSpan / Selection / OutlineNode
│  ├─ Annotation.h / .cpp          ← 注释模型
│  ├─ AnnotationStore.h / .cpp     ← <doc>.pentpdf.json 读写（原子替换）
│  └─ Geometry.h                   ← DIP↔页坐标、quad 合并工具
├─ backends\
│  ├─ pdf\PdfDocument.h / .cpp     ← PDFium 封装（P0）
│  ├─ epub\EpubDocument.h / .cpp   ← EPUB（P1）
│  └─ mobi\MobiDocument.h / .cpp   ← MOBI（P2）
├─ third_party\
│  ├─ pdfium\include\              ← 固定版本头文件（见 §1.2）
│  ├─ pdfium\lib\pdfium-windows-x64.lib
│  ├─ pdfium\LICENSE.txt
│  └─ libmobi\                    ← P2 才引入（BSD-2）
├─ tests\
│  ├─ fixtures\sample.pdf / sample.epub / sample.mobi
│  └─ ReaderTests.cpp              ← 无窗口断言 + 选区/注释回环
└─ output\                         ← build\release\PentPDF.exe（建议输出到工程外，见 §1.3）
```

Werfs 源码通过环境变量 `WERFS_DIR`（默认 `D:\Cplusplus\Werfs`）引用；框架文件清单与 Werfs `build.ps1` 的 `$CoreSources` 一致，只是把 `/MD` 换成 `/MT`。

---

## 4. 核心接口与数据模型

### 4.1 文档抽象（`core/Document.h`）

```cpp
struct TextSpan { int index; wui::Rect rect; std::wstring text; }; // rect 为页坐标(点)
struct Page {
    wui::Bitmap bitmap;                 // 已按 zoom*dpi 渲染
    std::vector<TextSpan> spans;        // 文本层，选区用
    float pageW = 0, pageH = 0;         // PDF 点/EPUB 逻辑宽高
};
struct OutlineNode { std::wstring title; int target = -1; std::vector<OutlineNode> children; };

class IDocument {
public:
    virtual ~IDocument() = default;
    virtual bool Open(const std::wstring& path) = 0;
    virtual int  PageCount() const = 0;
    virtual std::vector<OutlineNode> Outline() const = 0;
    virtual Page GetPage(int page, float scale) = 0;              // 带缓存
    virtual int  HitTestChar(int page, const wui::Point& p) = 0;   // 页坐标，容差 3 DIP
    virtual std::vector<wui::Rect> QuadsForRange(int page, int a, int b) = 0;
    virtual std::wstring TextForRange(int page, int a, int b) = 0;
};
```

`PdfDocument` 用 `FPDF_LoadMemDocument64`（先把文件读进 `std::vector<uint8_t>` 保证生命周期）、`FPDFText_LoadPage`、`FPDFText_GetCharIndexAtPos`、`FPDFText_GetCharBox`、`FPDFText_GetText`、`FPDFBookmark_*`。
`EpubDocument`/`MobiDocument` 把「章」映射成「页」，文本层来自自己的 flow layout，接口不变。

### 4.2 注释模型（`core/Annotation.h`）

```cpp
enum class AnnotKind { Highlight, Underline, Note };
struct Annotation {
    std::wstring id;            // GUID 字符串
    AnnotKind kind;
    std::wstring format;        // "pdf" | "epub" | "mobi"
    std::wstring fileKey;       // 文件绝对路径（小写规范化）
    int page = 0;               // 从 1 开始；EPUB 为章节序号
    std::vector<wui::Rect> quads;  // 页坐标，归一化(y 向下)
    std::wstring quote;         // 选中原文
    std::wstring note;          // 笔记正文
    uint32_t color = 0xFFFFD54F;   // 0xAARRGGBB
    std::wstring createdAt;
};
```

`AnnotationStore` 用 `nlohmann-json`（vcpkg `x64-windows-static`，header-only）序列化到 `<文档全路径>.pentpdf.json`。写入用临时文件 + `MoveFileExW(MOVEFILE_REPLACE_EXISTING)` 原子替换；读失败当空集合并记日志，绝不因为 sidecar 损坏而打不开文档。

> 注释**自己画**（在 `DocumentView::OnPaint` 里叠半透明矩形/下划线/便签图标），不依赖 PDF 注释外观。这样 PDF/EPUB/MOBI 行为一致。可选后期加「导出注释到 PDF」（`FPDFAnnot_*`），不列入 P0。

### 4.3 ViewModel（`app/ReaderVm.h`）

- 文档：`Documents`（`ObservableList`）/ `ActiveIndex` / `ActivePath` / `StatusText` / `IsDirty`（派生）
- 目录：`Outline`（`ObservableList<OutlineNode>`）/ `TocSelected`（TwoWay，观察后跳页）/ `TocVisible`（bool）/ `ColumnSpecs`（Text，`"248,1*"` ↔ `"0,1*"`，驱动 Grid 列宽）/ `ToggleTocCommand` / `ExpandAllCommand` / `CollapseAllCommand`
  - 节点自己实现 `ITreeItem::SetTreeExpanded`，点箭头逐级展开/收缩；Werfs 的 `TreeView` 每次布局重算展开行，**展开全部/收缩全部只需翻模型的 `IsExpanded`**（`samples/list/ListVm.h` 的做法），无需改框架。
- 视图：`ViewMode`（Single / TwoPage / Continuous）/ `SinglePageCommand` / `TwoPageCommand` / `ContinuousCommand` / `PageIndex` / `PageCount` / `Zoom` / `ZoomText` / `ScrollOffset`（TwoWay）
- 工具：`Tool`（Select / Pan / Highlight / Note）
- 选区：`SelectionText`（TwoWay，**边沿发布**）、`SelectionSeq`（Number，TwoWay，每次新选区 +1；文本相同时也能触发）；quads/原文存放在 `Book::selection`，命令直接从同一个 `Book` 读取
- 注释：`Annotations`（列表）/ `SelectedAnnotation` / `NoteText` / `EditAnnotationCommand` / `DeleteAnnotationCommand`
- 笔记对话框：`NoteDialogOpen` / `NoteDialogText` / `NoteDialogResult`（TwoWay，`ContentDialog`）
- **关闭确认**：`CloseRequested`（TwoWay 边沿信号：写索引后复位 -1）/ `ClosePromptOpen` / `ClosePromptMessage` / `ClosePromptResult`（TwoWay）/ `SaveOnCloseCommand` / `DiscardOnCloseCommand` / `CancelCloseCommand`
  - `IsDirty` 由 `AnnotationStore::IsDirty()` 派生：新增/修改/删除注释后置真，成功保存 sidecar 后归零；**不是手写的布尔标志**，避免"改了又改回去"留下假脏。
  - 所有关闭入口（`File ▸ Close`、`Ctrl+W`）统一进 `RequestClose()`；无脏直接关，有脏弹提示；选"取消"时文档与注释一字不改。
- 命令（全部 `RelayCommand`）：`OpenCommand`、`CloseCommand`、`ZoomIn/Out/FitCommand`、`Prev/NextPageCommand`、`ToggleTocCommand`、`ExpandAllCommand`、`CollapseAllCommand`、`SinglePageCommand`、`TwoPageCommand`、`ContinuousCommand`、`CopyCommand`、`HighlightCommand`、`AddNoteCommand`、`SaveAnnotationsCommand`、`ThemeCommand`

目录节点直接实现 `wui::ITreeItem`（`Controls.h` 公开接口），带 `Target` 属性指向页/章索引；`TreeView.SelectedItem` TwoWay 绑定 `TocSelected`，VM 订阅后改 `PageIndex`。

---

## 5. 界面（`app/Reader.waml`）布局草案

```xml
<Page Background="AppBackground" Padding="0">
  <Grid ColumnDefinitions="{Binding ColumnSpecs}" RowDefinitions="Auto,Auto,*,Auto">
    <MenuBar Grid.Row="0" Grid.ColumnSpan="2" Height="34" Background="CardBackground">
      <MenuBarItem Title="File">
        <MenuFlyout>
          <MenuFlyoutItem Text="Open…" Hint="Ctrl+O" Command="{Binding OpenCommand}"/>
          <MenuFlyoutItem Text="Save annotations" Hint="Ctrl+S" Command="{Binding SaveAnnotationsCommand}"/>
          <MenuFlyoutItem Text="Close" Hint="Ctrl+W" Command="{Binding CloseCommand}"/>
        </MenuFlyout>
      </MenuBarItem>
      <MenuBarItem Title="View">
        <MenuFlyout>
          <MenuFlyoutSubItem Text="Zoom">
            <MenuFlyout>
              <MenuFlyoutItem Text="Zoom in"  Hint="Ctrl++" Command="{Binding ZoomInCommand}"/>
              <MenuFlyoutItem Text="Zoom out" Hint="Ctrl+-" Command="{Binding ZoomOutCommand}"/>
              <MenuFlyoutItem Text="Fit width" Command="{Binding FitCommand}"/>
            </MenuFlyout>
          </MenuFlyoutSubItem>
          <MenuFlyoutSubItem Text="View mode">
            <MenuFlyout>
              <MenuFlyoutItem Text="Single page" Command="{Binding SinglePageCommand}"/>
              <MenuFlyoutItem Text="Two pages" Command="{Binding TwoPageCommand}"/>
              <MenuFlyoutItem Text="Continuous scroll" Command="{Binding ContinuousCommand}"/>
            </MenuFlyout>
          </MenuFlyoutSubItem>
          <MenuFlyoutItem Text="Toggle TOC (F9)" Command="{Binding ToggleTocCommand}"/>
          <MenuFlyoutItem Text="Expand TOC" Command="{Binding ExpandAllCommand}"/>
          <MenuFlyoutItem Text="Collapse TOC" Command="{Binding CollapseAllCommand}"/>
          <MenuFlyoutItem Text="Dark theme" Command="{Binding ThemeCommand}"/>
        </MenuFlyout>
      </MenuBarItem>
      <MenuBarItem Title="Annotate">
        <MenuFlyout>
          <MenuFlyoutItem Text="Copy selection" Hint="Ctrl+C" Command="{Binding CopyCommand}"/>
          <MenuFlyoutItem Text="Highlight"      Hint="Ctrl+H" Command="{Binding HighlightCommand}"/>
          <MenuFlyoutItem Text="Add note…"      Hint="Ctrl+M" Command="{Binding AddNoteCommand}"/>
        </MenuFlyout>
      </MenuBarItem>
    </MenuBar>

    <CommandBar Grid.Row="1" Grid.ColumnSpan="2" Height="44">
      <AppBarButton Icon="▤" Label="Open"    Command="{Binding OpenCommand}"/>
      <AppBarButton Icon="−" Label="Zoom −"  Command="{Binding ZoomOutCommand}"/>
      <AppBarButton Icon="＋" Label="Zoom +"  Command="{Binding ZoomInCommand}"/>
      <AppBarButton Icon="◀" Label="Prev"    Command="{Binding PrevPageCommand}"/>
      <AppBarButton Icon="▶" Label="Next"    Command="{Binding NextPageCommand}"/>
      <AppBarToggleButton Icon="✎" Label="Highlight" IsChecked="{Binding HighlightActive, Mode=TwoWay}"/>
      <AppBarToggleButton Icon="✐" Label="Note"      IsChecked="{Binding NoteActive, Mode=TwoWay}"/>
    </CommandBar>

    <!-- 左栏：目录 + 注释列表（上下两块共用一列） -->
    <!-- 列宽绑定 ColumnSpecs："248,1*" ↔ "0,1*"，隐藏时把整列收掉，不留空白沟槽 -->
    <Grid Grid.Row="2" Grid.Column="0" RowDefinitions="1*,190"
          Visibility="{Binding TocVisible, Converter=BoolToVisibility}">
      <Border Background="CardBackground" BorderBrush="CardBorder" BorderThickness="0,0,1,0">
        <Grid RowDefinitions="Auto,1*">
          <StackPanel Orientation="Horizontal" Spacing="6" Padding="6">
            <Button Content="Expand all" Command="{Binding ExpandAllCommand}"/>
            <Button Content="Collapse all" Command="{Binding CollapseAllCommand}"/>
          </StackPanel>
          <TreeView Grid.Row="1" ItemsSource="{Binding Outline}"
                    SelectedItem="{Binding TocSelected, Mode=TwoWay}"/>
        </Grid>
      </Border>
      <Border Grid.Row="1" Background="CardBackground">
        <ListBox ItemsSource="{Binding Annotations}" SelectedIndex="{Binding AnnotationIndex, Mode=TwoWay}"/>
      </Border>
    </Grid>

    <!-- 文档视图：自定义控件，自己管滚动/缩放/选区 -->
    <DocumentView Grid.Row="2" Grid.Column="1"
        Book="{Binding Book}" PageIndex="{Binding PageIndex, Mode=TwoWay}"
        Zoom="{Binding Zoom, Mode=TwoWay}" ScrollOffset="{Binding ScrollOffset, Mode=TwoWay}"
        ViewMode="{Binding ViewMode, Mode=TwoWay}"
        Tool="{Binding Tool}" SelectionText="{Binding SelectionText, Mode=TwoWay}"
        SelectionSeq="{Binding SelectionSeq, Mode=TwoWay}"/>

    <Border Grid.Row="3" Grid.ColumnSpan="2" BorderThickness="0,1,0,0" BorderBrush="CardBorder">
      <TextBlock Text="{Binding StatusText}" FontSize="11" Foreground="TextSecondary" Padding="12,6"/>
    </Border>

    <ContentDialog Title="Note" Message="{Binding NotePrompt}"
                   IsOpen="{Binding NoteDialogOpen, Mode=TwoWay}"
                   Result="{Binding NoteDialogResult, Mode=TwoWay}"
                   PrimaryButtonText="Save" CloseButtonText="Cancel"/>

    <!-- 有未保存注释时关闭：Enter=保存，Esc=取消；"不保存"是次按钮，永不成为默认 -->
    <ContentDialog Title="Save annotations?"
                   Message="{Binding ClosePromptMessage}"
                   IsOpen="{Binding ClosePromptOpen, Mode=TwoWay}"
                   Result="{Binding ClosePromptResult, Mode=TwoWay}"
                   PrimaryButtonText="Save"
                   SecondaryButtonText="Don't save"
                   CloseButtonText="Cancel"/>
  </Grid>
</Page>
```

> 解析器只允许 `wui`/`x` 前缀，因此控件注册为 `wui/DocumentView`，标记写 `<DocumentView .../>`（无前缀即 `wui/`）。这份 WAML 已落地并通过编译（58 节点 / 50 绑定 / 0 绑定错误）。
>
> 两个 `ContentDialog` 只声明一次、按需显示，且不进布局流。Werfs 的浮层**只有一层**，所以 VM 必须保证 `NoteDialogOpen` 与 `ClosePromptOpen` 不会同时为真：进入关闭流程时先关笔记对话框，再弹关闭确认。

菜单里 `Hint` 字符串与 `HostOptions::accelerators` 共用同一份文本（Werfs `ParseAccelerator/FormatAccelerator`），避免"显示一套、生效一套"。

---

## 6. 自定义控件注册（`widgets/ReaderTypes.cpp`）

Werfs 原本的 `AddLayoutProps()` 是 `static`，外部够不到；现已按用户授权在 `Types.h/.cpp` 暴露通用的 `AddCommonWidgetProps(TypeInfo&)`（内部仍调用原函数）。PentPdf 在 `App.cpp` 调用 `RegisterReaderTypes()`——**必须在 `RunSample()` 之前**，因为 WAML 在 `RunSample` 内部才编译。

```cpp
auto t = std::make_shared<wui::TypeInfo>(
    "wui/DocumentView", wui::ContentModel::None,
    []() -> wui::WidgetPtr { return std::make_shared< pent::DocumentView>(); });
wui::AddCommonWidgetProps(*t);
t->Prop("Background", VType::Color, Value::MakeColor(Color{0,0,0,0,Token::None}),
        AffectsRender, BindingMode::OneWay, true, true);
t->Prop("Book", VType::Ref, wui::Value::Null(),
        wui::AffectsMeasure | wui::AffectsRender, BindingMode::OneWay); // 文档+注释+选区
t->Prop("PageIndex", VType::Number, wui::Value::Number(1), wui::AffectsRender, BindingMode::TwoWay);
t->Prop("Zoom", VType::Number, wui::Value::Number(1), wui::AffectsRender, BindingMode::TwoWay);
t->Prop("ScrollOffset", VType::Number, wui::Value::Number(0), wui::AffectsRender, BindingMode::TwoWay);
t->EnumProp("Tool", {"Select", "Pan", "Highlight", "Note"}, 0, wui::AffectsRender);
t->EnumProp("ViewMode", {"Single", "TwoPage", "Continuous"}, 0, wui::AffectsMeasure | wui::AffectsRender);
t->Prop("SelectionText", VType::Text, wui::Value::Text(L""), 0, BindingMode::TwoWay);
t->Prop("SelectionSeq", VType::Number, wui::Value::Number(0), 0, BindingMode::TwoWay);
wui::TypeRegistry::Instance().Register(t);
```

要点：
- 选区/滚动这类"控件发布、VM 消费"的属性一律 `TwoWay`（§1.3-1）；`SelectionSeq` 是边沿信号，**每次新选区 +1**，解决"两次选同一段文字第二次没反应"。
- 选区的 quads/原文不单独开绑定属性，直接写在 `Book::selection` 上；VM 观察 `SelectionSeq` 后从同一个 `Book` 读取，视图与命令不会读到两份不同的选区。
- Note 工具不需要 `AddNoteCommand` 槽位：VM 观察 `SelectionSeq`，当 `Tool==Note` 时自己打开 `ContentDialog`。
- 自定义控件不参与 WAML 解析器修改；验证器查的是 `TypeRegistry`，注册后即可用。

---

## 7. P0：PDF 阅读实现细节

1. **初始化**：`App.cpp` 调 `FPDF_InitLibrary()` 一次，进程退出 `FPDF_DestroyLibrary()`；PDFium 非线程安全，宿主单线程恰好满足。
2. **打开**：`IFileDialogService`（Werfs 已有 Win32 实现）选路径 → 读全文件到 `std::vector<uint8_t>` → `FPDF_LoadMemDocument64`。加密/损坏文件弹 `MessageBoxW`，不尝试破解。
3. **渲染**：按 `scale = zoom * (dpi/96)` 计算像素尺寸（上限 4096px 长边，避免爆内存）→ `FPDFBitmap_CreateEx` + `FPDFBitmap_FillRect(白)` + `FPDF_RenderPageBitmap` → BGRA 转 `wui::Bitmap` 的 0xAARRGGBB → `ctx.DrawBitmap(&bitmap, dest)`。缓存 `(page, zoomStep, dpi)`，翻页/缩放时释放旧缓存。
4. **文本层**：`FPDFText_LoadPage` 后按字符收集 `FPDFText_GetCharBox` 的四个角，转成页坐标（y 向下）；选区用 `FPDFText_GetCharIndexAtPos(..., x, y, tol=3)`；跨行选区按行合并成 quads。
5. **交互**：
   - 左键拖：Select 工具出蓝底选区；Highlight 工具拖完，VM 观察 `SelectionSeq` 直接生成高亮注释；Note 工具拖完 VM 打开 `ContentDialog` 输入笔记，结果经 `NoteDialogResult` 回写。
   - 中键/空格+左键拖：Pan。
   - 滚轮：本页内滚动；`Ctrl+滚轮`：缩放；`PageUp/PageDown`：翻页；`Ctrl+Home/End`：首/末页。
   - `Ctrl+C`：把 `TextForRange` 放进 `ClipboardSystem::Get()->SetText()`。
6. **目录**：`FPDFBookmark_GetFirstChild/GetNextSibling/GetTitle/GetDest` → `OutlineNode`；点节点 → `PageIndex`。无书签时生成"第 1..N 页"列表作为兜底。
7. **注释**：高亮/下划线/便签绘制在位图之上；点击注释列表项跳转到对应页并滚动到 quad；删除即时重绘并保存 sidecar。
8. **状态栏**：`文件名 · 第 x/y 页 · 缩放 % · 注释数 · 选区字符数`。

### 7.9 三种浏览模式（`ViewMode`）

| 模式 | 布局 | 页码语义 |
|---|---|---|
| `Single`（默认） | 视口居中显示一页，按缩放绘制；页内滚动 | `PageIndex` = 当前页 |
| `TwoPage` | 并排显示 `PageIndex` 与 `PageIndex+1`，中间留 12 DIP 间隙；末页无右页时右侧留白 | `PageIndex` = **左页**；右页索引 = +1；点哪页哪页成为注释/选区目标 |
| `Continuous` | 所有页自上而下堆叠（页间 16 DIP 间隙），纵向滚动穿过整条"纸带" | 由全局滚动 Y 映射到 `(page, 页内 Y)` |

实现要点：
- 维护唯一坐标映射函数 `PageAtLocal(y) -> {pageIndex, localY}` **供绘制与命中共用**，否则会出现"看得到点不到"（Werfs §7.14/§7.15 同类缺陷）。
- `ScrollOffset` 表示当前视口顶部的 DIP 偏移；`MaxScroll = 内容总高 - 视口高`。Single 模式只允许页内滚动；TwoPage 每次翻页 ±2；Continuous 按视口高度翻页。
- 缩放只重绘可见页（外加 1 页 overscan），缓存最多 3 页的位图；双页模式下左右页各自缓存。
- `Ctrl+滚轮` 缩放、普通滚轮滚动、PageUp/PageDown 翻页、Ctrl+Home/End 首尾页，三种模式共用同一套命令，只是步长/映射不同。

### 7.10 目录栏的显示、展开与跳转

- **显示/隐藏**：`ToggleTocCommand`（菜单 + `F9` 加速键）翻转 `TocVisible`，同时把 `ColumnSpecs` 在 `"248,1*"` 与 `"0,1*"` 之间切换；左栏 `Visibility` 绑定 `TocVisible, Converter=BoolToVisibility`。隐藏时整列收掉，不留空白沟槽。
- **展开/收缩**：单节点点击箭头走 `ITreeItem::SetTreeExpanded`；`ExpandAllCommand` / `CollapseAllCommand` 只翻模型里每个 `OutlineNode::IsExpanded`（`TreeView` 每次布局重算展平行，见 `samples/list/ListVm.h`），无需改 Werfs。
- **点击跳转**：`TreeView.SelectedItem`（TwoWay）→ VM 订阅 → 设置 `PageIndex`：Single 直接跳目标页；TwoPage 把目标页作为左页（保证读到那一页）；Continuous 滚动到该页顶部。节点可带 `Target` 字段，来自 `FPDFBookmark_GetDest`，EPUB 来自 spine/nav。
- 无书签文档：生成"第 1…N 页"节点作为兜底，保证目录永远可点。

### 7.11 注释的脏标记与关闭确认

- `IsDirty` 是**派生值**，来自 `AnnotationStore::IsDirty()`：新增/编辑/删除注释置真，`SaveAnnotationsCommand` 成功写盘后归零；不能用手写布尔（否则"改了又改回去"会留下假脏）。
- 所有关闭入口（`File ▸ Close`、`Ctrl+W`）统一调用 `RequestClose()`；`CloseRequested` 是 **TwoWay 边沿信号**（写索引后立刻复位 -1），连点两次也有效。
- 流程：无脏 → 直接关；有脏 → `ClosePromptOpen=true`，消息含文件名和注释数；
  - **Save**：先 `SaveAnnotations()`，成功才关；写盘失败则留在文档并报错；
  - **Don't save**：丢弃内存中的注释改动（从 sidecar 重新载入），关闭；
  - **Cancel**：什么都不做，文档与注释保持原样。
- `ContentDialog` 的 `Enter` 落在 Save、`Esc` 只落到 Cancel（Werfs 既有约定），符合"丢弃数据的按钮不做默认按钮"。进入此流程前先确保笔记对话框已关闭（浮层只有一层）。
- **已知边界**：Werfs 的 `SampleHost` 不拦截窗口右上角 `X`（README「关窗口不拦截」）。首版以菜单/快捷键为统一关闭入口；若必须拦截 `WM_CLOSE`，在 M5 把 `SampleHost.cpp` 复制到 PentPdf 并让 `WM_CLOSE` 调 `RequestClose()`，不影响 M1/M2 主链路。

---

## 8. P1/P2：EPUB 与 MOBI（不阻塞 PDF）

### 8.1 EPUB（P1）

- ZIP：用 vcpkg `minizip:x64-windows-static`（或 vendored miniz 单文件）解包；解析 `META-INF/container.xml` → OPF → manifest/spine → `nav.xhtml` 或 `toc.ncx` 得到章节与顺序。
- XML：`pugixml:x64-windows-static`。
- 排版：自建简单 flow layout（标题/段落/粗体/斜体），用 `ITextService::Measure` 折行、`PaintCtx::DrawText` 绘制；生成与 PDF 同构的 `TextSpan` 与 `OutlineNode`。
- 选区/注释：锚点用 `(章节, 段落序号, 字符偏移)` + `quote` 文本，sidecar 复用同一 `Annotation` 结构。
- **首版明确不做**：完整 CSS、JS、图片混排、复杂表格。可在 UI 上标注"简化排版"。

### 8.2 MOBI（P2）

- 首选 vendor `libmobi`（BSD-2）+ 静态 zlib，解出 HTML 文本与章节，走与 EPUB 相同的 flow layout。
- 若 libmobi 在 MSVC /MT 下集成成本过高：退而实现 PalmDOC（MOBI type 2）子集；仍不达标则按用户许可放弃 MOBI，保留 PDF/EPUB。
- 无论哪种，UI 和注释代码不变。

---

## 9. 单 exe 静态构建（`build.ps1`）

- 编译参数（所有源码：Werfs framework + PentPdf app/widgets/core/backends + lunasvg/plutovg）：
  `/MT /O2 /std:c++20 /EHsc /utf-8 /W4 /permissive- /MP /FS /DNOMINMAX /DWIN32_LEAN_AND_MEAN /DUNICODE /D_UNICODE` + lunasvg 的静态宏。
- 调试配置：`/MTd /Od /Zi /DWUI_WAML_LOOSE_FILES=1`（WAML 从磁盘读，改界面免重编）；发布配置：WAML 走 RCDATA 内嵌。
- 链接：`/SUBSYSTEM:WINDOWS /MANIFESTINPUT:<app.manifest>` + `pdfium-windows-x64.lib`、`zlib.lib`、`nlohmann-json`(仅头文件)、`d2d1.lib dwrite.lib windowscodecs.lib ole32.lib shell32.lib comctl32.lib user32.lib gdi32.lib version.lib advapi32.lib uuid.lib`。**不出现 pdfium.dll**。
- vcpkg（仅取依赖，不接管构建）：`vcpkg install zlib:x64-windows-static nlohmann-json:x64-windows-static pugixml:x64-windows-static minizip:x64-windows-static`，用 `VCPKG_ROOT\installed\x64-windows-static\{include,lib}` 作为包含/库路径。
- 资源：`resources/app.rc` 内嵌 `IDR_WAML_PENT WAML_DOC "../Reader.waml"`、图标、带**数字 id**的 `VERSIONINFO`；manifest 不进 `.rc`（Werfs §7.8.1）。
- 目标：`build.ps1`（release）、`build.ps1 debug`、`build.ps1 tests`、`build.ps1 clean`、`build.ps1 probe`。
- 验收门禁：
  1. `dumpbin /dependents PentPDF.exe` 只有 Windows 系统 DLL，无 pdfium.dll / zlib.dll；
  2. `icacls PentPDF.exe | findstr /i "S-1-4"` 无输出；
  3. release exe 单拷到空目录能打开文档、渲染、保存注释。
- 为什么不用 Werfs 自带 `build.ps1` 加 sample：那是 `/MD` 且产物叫 `waml_*`；单 exe /MT + PDFium 静态库需要独立控制，且能保持 Werfs 仓库零改动。

---

## 10. 验证策略

| 层级 | 做法 | 通过标准 |
|---|---|---|
| ABI smoke test（M0 前置） | 最小程序：`FPDF_InitLibrary` → 打开 `tests/fixtures/sample.pdf` → `FPDF_GetPageCount` → 渲染一页并比对非空像素 | 头文件与 `pdfium-windows-x64.lib` 匹配；无 LNK2019/运行时崩溃 |
| `--selftest`（每次构建后） | 复用 `SampleHost`：注册类型→加载 WAML→编译→绑定→建窗口→画一帧 | `binding errors: 0`、`SELFTEST OK`、退出码 0；selftest 模式自动打开 fixture PDF，确保 PDFium 渲染路径被走到 |
| 单元/集成测试 `PentPdfTests.exe` | PDF 页数/目录/文本提取；选区 char→quad；AnnotationStore 写→读回一致；EPUB spine 解析 | 全绿；含"重复选同一段文字两次都触发"的回归断言（§1.3-1） |
| 确定性快照 | 固定 fixture + 固定缩放/主题，渲染两次取像素哈希 | 两次哈希相同（PDFium 光栅化是确定性的；无动画参与） |
| 200% DPI 手测 | 系统缩放 200% 打开 PDF，点击目录、拖选、点菜单 | 命中准确、文字清晰、选区位置正确 |
| 三种模式专项 | 同一 PDF 分别以 Single / TwoPage / Continuous 打开：翻页、滚轮、缩放后点选文字 | 双页左右页索引正确；连续模式滚动映射到正确页；选区与注释落点无误（绘制/命中同一映射） |
| 目录栏专项 | `F9`/菜单隐藏与显示；Expand all / Collapse all；点二级节点 | 隐藏时列宽归零、无空白；展开状态正确；点击落到目标页 |
| 关闭确认专项 | 加注释后 `Ctrl+W` / `File ▸ Close` 各一次，分别选 Save / Don't save / Cancel；再连点两次关闭 | 三条路径结果正确；Cancel 后注释仍在；重复触发不失效 |
| 人工清单 | 打开 PDF→目录跳转→滚轮/缩放→选区→Ctrl+C→高亮→写笔记→注释列表跳转/删除→重启后注释仍在 | 全部符合预期；EPUB/MOBI 按阶段加入 |

---

## 11. 里程碑（每个都可独立验收）

| 里程碑 | 内容 | 完成标志 |
|---|---|---|
| **M0 骨架** | 目录结构、`build.ps1`、PDFium ABI smoke test、App.cpp+Reader.waml+自定义类型注册 `--selftest` 绿 | 空壳窗口有菜单/工具栏/左栏，`SELFTEST OK`，`/MT` 单 exe 门禁通过 |
| **M1 PDF 阅读** | `PdfDocument`、渲染缓存、缩放/滚动/翻页、**单页/双页/连续三种浏览模式**、目录树（显示/隐藏、展开收缩、点击跳页）、状态栏 | 能打开任意 PDF，三种模式切换正确，目录可展开/隐藏/跳转，200% DPI 下交互正常 |
| **M2 注释与笔记（可交付降级点）** | 选区、复制、高亮、笔记对话框、注释列表、sidecar 持久化、**脏标记与关闭确认** | 用户要求的"PDF 能作笔记"完整可用；新增注释后关闭会提示，保存/不保存/取消三条路径都正确；重启后注释仍在 |
| **M3 EPUB** | zip/XML 解析、简化 flow layout、章节目录、选区/注释锚点 | fixture EPUB 可读、可跳转、可做笔记 |
| **M4 MOBI** | libmobi/PalmDOC 子集 | fixture MOBI 可读；不达标则记录为明确降级 |
| **M5 收尾** | Dark 主题、快捷键补全、`dumpbin`/ACL 门禁、README、许可证声明 | release exe 单文件可分发 |

---

## 12. 风险登记与对策

| # | 风险 | 对策 |
|---|---|---|
| R1 | PDFium 静态库与头文件版本差 2 个分支，ABI 不匹配 | M0 先跑 smoke test；失败则改用匹配分支的 `public/` 头或自行 /MT 编译 PDFium |
| R2 | `/MD` 与 `/MT` 混用导致链接/运行错位 | 所有源码统一 `/MT`；vcpkg 只用 `x64-windows-static`；`dumpbin` 核查 |
| R3 | 选区/注释事件属性静默失效 | 一律 `TwoWay` + `SelectionSeq` 边沿信号；启动检查 `BindingErrorCount()==0`；重复选同一段的回归测试 |
| R4 | DPI/滚动坐标错位（Werfs §7.6/§7.15） | 输入统一 `ToDip`；`PaintChildrenAt` 偏移与命中对称；文档视图自管滚动；200% 实测 |
| R5 | 大页位图吃内存 | 长边上限 4096px；缓存仅保留当前及相邻页；缩放改变时释放旧缓存 |
| R6 | EPUB CSS/图片复杂导致范围失控 | 首版只做文本 flow layout，界面明示"简化排版"；不为此推迟 M2 |
| R7 | libmobi 在 MSVC /MT 集成困难 | 退到 PalmDOC 子集；再不行按用户许可放弃 MOBI |
| R8 | `ContentDialog` 浮层回调生命周期 | 复用 Werfs 实现，不自造浮层；不改写 `Result` 时删自己 |
| R9 | SmartScreen 拦截自动化产出的 exe | 输出到工程外或修 ACL；`icacls` 检查 `S-1-4-*` |
| R10 | PDF 加密/表单/签名 | 明确报错或只读忽略；不做破解、不做表单填写 |
| R11 | 快照跨机器字体差异 | 测试固定 DPI 与字体，只做同机两次哈希对比 |
| R12 | 双页/连续模式的坐标映射错位，出现"看得到点不到" | 绘制与命中共用 `PageAtLocal(y)`；单测断言同一坐标在两种模式下解析到同一 `(page, char)` |
| R13 | 窗口右上角 `X` 不触发关闭确认（Werfs 已知边界） | 首版统一走 `File ▸ Close` / `Ctrl+W`；若必须拦截，M5 复制 `SampleHost.cpp` 并对 `WM_CLOSE` 调 `RequestClose()` |
| R14 | 隐藏目录后 Grid 列仍占位或绑定失败 | `ColumnDefinitions` 作为 VType::Text 双向绑定 `ColumnSpecs`，启动检查 `BindingErrorCount()==0`；隐藏时验证列宽为 0 |

---

## 13. 明确不做（首版范围外）

- PDF 表单填写、数字签名、JavaScript/XFA、加密破解、把批注写回原 PDF（导出为可选后续）
- EPUB 的完整 CSS/JS/图片混排、翻页动画
- 多窗口、云同步、账号、网络下载
- 触摸手柄、语音、自动化测试框架之外的 IME 实机验证（Werfs 已知边界）

---

## 14. 下一步

~~确认本计划后，按顺序执行：M0 → M1 → M2~~（已完成，见下）。

---

## 15. 实施状态（2026-11-30）

### 已完成 M0 / M1 / M2

- `build.ps1`：直接驱动 `cl/link/rc`，**全部 `/MT`**，PDFium 静态库直接链入；产物 `build\PentPDF.exe`。已验证 `icacls` 无 `S-1-4-*` 标记。
- PDFium ABI smoke test 通过：fixture 打开 1 页、提取出 `PentPdf` 文本、渲染出 484704 像素位图。
- WAML 编译：58 节点 / 50 绑定 / **0 绑定错误**；`--selftest` 建真实窗口并画一帧，`SELFTEST OK`。
- PDF 阅读：渲染缓存、缩放、滚轮、翻页、单页/双页/连续三种模式、目录树（隐藏/显示、展开/收缩、点击跳页）、状态栏。
- 注释：文本选择（PDFium 文本层）、复制、高亮、笔记对话框、注释列表、sidecar JSON 持久化；脏标记派生且关闭确认的 Save / Don't save / Cancel 三条路径均已在 selftest 中走通。
- 截图验证：真实窗口显示菜单、工具栏、目录按钮、PDF 页面与文字。

`selftest.log` 关键行：

```text
compiled: 58 nodes, 50 bindings, 149 props
binding errors: 0
SELFTEST OK
pdf fixture: …sample.pdf, pages=1, spans=14, pixels=484704, text='PentPdf',
annotate=1/1, closePrompt=1/1, notes=3
```

### 构建 / 运行

```powershell
pwsh -File build.ps1 release -Run      # 构建并跑 --selftest
.\build\PentPDF.exe                    # 正常启动，点击“打开”选择 PDF
.\build\PentPDF.exe --doc=<path.pdf>   # 直接打开指定 PDF（--doc= 是单个开关参数，
                                       # 因为 SampleHost 把裸参数当 WAML 路径）
```

### 补充实施（2026-12-01）

**工具栏第二行：高亮 / 笔记 / 笔绘的笔形与颜色**
- `Reader.waml` 顶部区由 60 DIP 扩为 96 DIP，第二行放置 3 组 `RadioButton`：
  - 高亮：荧光块 / 下划线 / 删除线 × 6 色；
  - 笔记：便签方块 / 圆形标记 × 6 色；
  - 笔绘：圆头 / 方头、细 / 中 / 粗 × 6 色。
- `Book` 新增当前样式字段；`ReaderVm` 用 `BindStyleFlag` 把单选组推送到活动 Book，
  新注释从 Book 取颜色 / 形状；`DocumentView` 用 Book 样式绘制实时笔迹与注释。
- `Annotation` 新增 `StrikeThrough`、`markerShape`、`inkTip`，全部随 sidecar JSON 持久化；
  注释列表色块改用注释自身颜色。

**M3 EPUB（已实现，简化排版）**
- `backends/epub/EpubDocument.*`：自包含 ZIP 读取（zlib raw inflate）+ 轻量 XML 扫描，
  解析 `container.xml` → OPF manifest/spine → nav.xhtml / toc.ncx；XHTML 提取标题 / 段落 /
  列表文本与粗体，按固定页宽折行分页。
- `IDocument::Format()`、`Page::flow`、`TextSpan` 的 paint 字段让 DocumentView 用
  `PaintCtx::DrawText` 绘制 EPUB 文本；选区 / 搜索 / 注释 / 目录与 PDF 完全共用。
- `ReaderVm::LoadPath` 按扩展名分派，`App.cpp` 的打开过滤器 / 拖放 / `--doc=` 与 selftest
  均支持 `.epub`；新增 `tests/fixtures/sample.epub`。
- `build.ps1` 纳入 `backends\epub` 与静态 `zlib.lib`。`dumpbin /dependents` 仍只有系统 DLL。

当前 selftest：`150 nodes / 130 bindings / 0 errors`、`SELFTEST OK`，
`epub pages=2, toc=2, styles=1`。

### 待办 M4

- MOBI（vendor libmobi；不达标则按用户许可降级）

### 已知边界

- 窗口右上角 `X` 不触发关闭确认（Werfs `SampleHost` 既有边界）；统一用 `File ▸ Close` / `Ctrl+W`。需要拦截时按 §7.11 在 M5 复制宿主补 `WM_CLOSE`。
- 当前 `Fit width` 只是把缩放设为 100%，尚未按视口宽度自动计算。

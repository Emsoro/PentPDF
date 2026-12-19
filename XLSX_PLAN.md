# PentPdf XLSX 只读浏览功能开发计划

> 日期：2026-12-19
> 目标工程：`D:\Cplusplus\PentPdf`（**功能做进 PentPdf**）
> 参考工程：`D:\Cplusplus\IOffice`（只作 XLSX/样式/公式映射参考，不把 IOffice 引入产品）
> 目标版本：XLSX 功能完成后再递增 PentPdf 版本，并同步 Web 页面、JSON 与 exe。
> 产品定位：在现有 PDF / EPUB / DOCX 阅读器上新增 `.xlsx` **只读浏览后端**，复用多标签、目录、滚动、选区、搜索、注释与阅读位置恢复机制；不提供单元格编辑、保存回写或完整 Excel 计算引擎。

---

## 0. 一句话目标

用户拖入一个 XLSX 后，PentPdf 能**秒开**到第一个 sheet 的可见区域：左侧目录显示 sheet 名并可点击切换，中间以虚拟表格渲染可见单元格，保留单元格样式、公式缓存结果、数字格式、列宽行高、冻结窗格、已有筛选状态和规则高亮；百万行 / 满列 sheet 不要求一次性加载全部单元格，而是**首屏秒开 + 后台渐进索引 + 按需渲染**。

---

## 1. 现状与接入点

### 1.1 PentPdf 可复用能力

| 现有模块 | 可复用点 | XLSX 阶段要做的事 |
| --- | --- | --- |
| `core/Document.h` | `IDocument`、`Page{spans, images, rules, boxes}`、`OutlineNode`、选区/搜索/Anchor 接口 | `Format()` 增加 `"xlsx"`；`Page` 增加少量表格覆盖信息；新增 `XlsxDocument` |
| `app/ReaderVm.cpp` | `LoadPath()` 扩展名分派、`OpenDocument()` 过滤器 | 接受 `.xlsx`（P1 可加 `.xlsm`）；把 sheet 名填入现有 Outline |
| `app/App.cpp` | `IsDocumentPath()`、拖放、`--doc=`、selftest | 接受 `.xlsx`；新增 XLSX selftest 块 |
| `widgets/DocumentView.cpp` | flow span 绘制、滚动、命中、选区、注释 | 复用；新增表格网格线/单元格底色/冻结线/筛选箭头覆盖层 |
| `core/ZipArchive` | EPUB/DOCX 共用 ZIP 读取、加密和 zip bomb 防护 | 扩展一个**流式 entry reader**，原 `ReadZip()` 保持不变 |
| `third_party/pugixml` | 已 vendored，/MT 静态编译 | 小部件用 DOM；`sheetData` 用 SAX / fast tokenizer 流式读 |
| `core/ImageDecode` | WIC 解码 | 可选：渲染 XLSX 内嵌图片/图标（P2） |
| `build.ps1` | 静态 /MT 构建、ccache | 增加 `backends\xlsx` 源目录；不引入 DLL |

### 1.2 关键结论

- **不要复用 IOffice 的数据路径**。IOffice 的 `xlsx_to_fortunesheet()` 走 `xlnt::workbook` 整体加载，再转成 `nlohmann::json` 二维数组，适合小文件和编辑，无法满足百万行首屏秒开。
- **不要引入 React / FortuneSheet**。PentPdf 是原生自绘阅读器，XLSX 必须走 `IDocument → Page → DocumentView` 的现有路径。
- **xlnt / IOffice 只作规则参考**：公式缓存值读取、样式字段映射、列宽/行高/合并单元格语义可参考 `IOffice/src/xlsx_conv.cpp` 与 `frontend/src/ExcelEditor.tsx`；不把 xlnt 作为 PentPdf 的运行时数据平面，避免把整个 workbook 物化进内存。

---

## 2. 范围与优先级

### P0（必须交付）

1. 打开 `.xlsx`，首屏秒开；sheet 名出现在左侧目录，可点击切换。
2. 虚拟表格：只渲染可见行/列；支持滚轮、水平滚动、缩放、跳到指定行/列（P0 可先支持 Ctrl+G 或 selftest API）。
3. 单元格内容：文本、数字、布尔、错误值、共享字符串、公式缓存结果。
4. 基础样式：字体、字号、粗体/斜体、颜色、填充、边框、水平/垂直对齐、自动换行、数字格式（General / 数字 / 日期 / 百分比 / 货币）。
5. 列宽 / 行高 / 合并单元格 / 隐藏行列。
6. 只读错误处理：非 ZIP、加密、损坏、`.xls`（OLE2）给出明确提示。

### P1（核心只读体验）

1. 冻结窗格：解析 `pane`，冻结行列在滚动时保持固定。
2. 筛选：读取 `autoFilter`  Saved State，按 `filterColumn` / `hiddenRow` 跳过被筛掉的行，表头显示筛选箭头。
3. 规则高亮：解析 `conditionalFormatting` + `dxf`，渲染常见规则（cellIs、containsText、expression、colorScale、dataBar）。
4. 中文与复杂文本：共享字符串、富文本 run、Unicode、CJK 字体回退。
5. 大文件后台索引与滚动缓存，支持百万行 / XFD 满列尺寸。

### P2（可选增强）

1. 交互式筛选与排序（点击表头箭头修改筛选条件，仅内存态，不保存）。
2. 公式结果兜底计算：仅对可见单元格计算常见函数（SUM/AVERAGE/MIN/MAX/IF/ROUND/CONCAT 等）。
3. 图片 / 图表 / 批注 / 数据验证的只读展示。
4. 搜索：跨 sheet 全文搜索（后台索引）。

### 明确不做

- 编辑单元格、保存回写 `.xlsx`。
- 完整 Excel 计算引擎、宏/VBA、外部链接刷新。
- `.xls` 二进制格式、加密文件解密。
- 与 Excel 的打印分页 / 页面布局一致性。
- 把 FortuneSheet / React / Electron 技术栈带入 PentPdf。

---

## 3. 总体架构

```text
.xlsx (ZIP / OPC)
  └─ core/ZipArchive
       ├─ ReadZip()                      原 EPUB/DOCX 路径不变
       └─ XlsxZipEntryStream             新增：按 entry 流式 inflate，不整包物化
            └─ backends/xlsx/XlsxPackage
                 ├─ workbook.xml / _rels     sheet 名、顺序、状态、关系
                 ├─ styles.xml              fonts/fills/borders/cellXfs/numFmts/theme
                 ├─ sharedStrings.xml       字符串池（内存或临时文件）
                 ├─ worksheet.xml           SAX/fast tokenizer 流式读 row/c
                 └─ metadata parts          autoFilter/pane/condFmt/mergeCells/cols
            └─ XlsxSheetIndex
                 ├─ 首屏块（同步解析，≤2s）
                 ├─ 后台块索引（每 256/1024 行一个 checkpoint）
                 └─ 可见区缓存（LRU）
            └─ XlsxDocument : IDocument
                 ├─ SetActiveSheet(name/index)
                 ├─ RenderPage(page) → Page{spans, boxes, rules, overlays}
                 ├─ Outline() → sheet 目录
                 └─ HitTest/Search/Quads（按 cell ref 映射）
            └─ DocumentView / ReaderVm（复用现有 UI）
```

### 3.1 新建文件

```text
backends/xlsx/
  XlsxPackage.h/.cpp         OPC 部件定位、workbook/rels/styles/sharedStrings 读取
  XlsxStyles.h/.cpp          styles.xml → 渲染样式表（含 numFmt/theme/dxf）
  XlsxSheet.h/.cpp           sheet 元数据、维度、列宽、冻结、筛选、条件格式
  XlsxRowCache.h/.cpp        行块索引、可见区缓存、LRU、后台构建
  XlsxCell.h                 单元格值/公式/样式索引/类型的紧凑结构
  XlsxFormula.h/.cpp         公式缓存值读取 + 可见区安全兜底计算（P2）
  XlsxDocument.h/.cpp        IDocument 实现，虚拟页/渲染/命中/搜索/目录
  XlsxXml.h/.cpp             SAX 回调与 fast tokenizer 工具
```

### 3.2 修改文件

```text
core/ZipArchive.h/.cpp       新增流式 entry reader 与 entry 定位表
core/Document.h              Format() 注释加 "xlsx"，Page 增加表格覆盖层（可选字段）
app/ReaderVm.cpp/.h          LoadPath/OpenDocument 分派、sheet 切换命令
app/App.cpp                  IsDocumentPath/拖放/selftest
widgets/DocumentView.cpp     绘制单元格底色、网格线、冻结分隔线、筛选箭头
build.ps1                    增加 backends\xlsx 源目录
README.md                    支持格式与只读限制说明
```

---

## 4. 数据模型与关键设计

### 4.1 紧凑单元格模型

```cpp
struct XlsxCell {
    int row = 0;              // 0-based
    int col = 0;              // 0-based
    uint32_t style = 0;       // cellXfs index
    int valueIndex = -1;      // 共享字符串池索引，或内联字符串索引
    double number = 0;        // 数值/日期序列值
    std::wstring text;        // 仅文本/错误/公式缓存结果按需填充
    std::wstring formula;     // 去掉前导 '=' 的公式，P0 只用于提示/dump
    uint8_t type = 0;         // n/s/b/e/str/inlineStr
    bool hasCachedValue = false;
};
```

原则：绝不生成 `map<pair<int,int>, Cell>` 这种重型结构；可见区用 `vector<XlsxCell>`，行块索引用紧凑数组。

### 4.2 共享字符串池

- 流式解析 `sharedStrings.xml`，保存到 `std::vector<uint32_t> offsets` + 一块连续 UTF-8 buffer。
- 超过阈值（如 256MB）时落临时二进制文件并 `mmap`/分块读取，退出时删除。
- 字符串索引优先于复制 `std::wstring`；富文本 `<r>` 在 P1 只取拼接文本，P2 再保留 run 样式。

### 4.3 行块索引与首屏

- 首屏：打开 ZIP 后只读 `workbook.xml`、`styles.xml`、`sharedStrings.xml` 头部与第一个 worksheet 的前 `N` 行（N ≈ 视口高度 × 2），直接渲染。
- 后台：顺序扫描 `sheetData`，每 256 行记录一个 checkpoint（行号、XML 偏移、已解析样式摘要），并把已解析块写入 LRU 缓存。
- 跳转远行：若 checkpoint 已就绪则直接定位；否则显示进度并从最近 checkpoint 继续流式扫描，不阻塞 UI。
- 满列（XFD）：列宽元数据用稀疏数组，未显式设置的列用默认宽度；不枚举 16384 列。

### 4.4 虚拟页

`XlsxDocument` 把当前 sheet 映射成“虚拟页”：

- 一页 = 当前视口大小的一块网格（例如 60 行 × 24 列）。
- `PageCount()` = `ceil(totalRows / rowsPerPage)`，百万行时页号很大但只是整数计算。
- `RenderPage(page)` 只解析该页行范围的可见单元格，产出 `TextSpan`（文本）、`PageBox`（底色）、`Page.rules`（网格线/边框）。
- 冻结行列作为覆盖层记录在该页的 `XlsxOverlay` 中，绘制时最后画。

### 4.5 公式结果

- 优先读取 `<c><f>...</f><v>cached</v></c>` 的 `<v>`，按 `t` 和 `numFmt` 格式化后显示。
- IOffice 参考点：`xlsx_conv.cpp` 在 `has_formula()` 时同时保留 `f` 和 `v/m`，这正是只读浏览应采用的策略。
- 无缓存值时：
  - P0 显示空白或 `—`，并把公式放进 span 的 tooltip/选择文本（可选）。
  - P2 对可见区的简单公式做安全求值；不实现全量 calcChain。
- 数组公式、动态数组、外部链接一律按缓存值显示，不尝试重算。

### 4.6 数字格式与日期

- 内置 numFmt id 表先覆盖 General、0、0.00、#,##0、#,##0.00、百分比、科学计数、日期/时间。
- 自定义 `formatCode` 解析常用占位符：`0`、`#`、`.`、`,`、`%`、`yyyy`、`mm`、`dd`、`hh`、`mm`、`ss`。
- Excel 1900 / 1904 日期系统从 `workbookPr date1904` 判断。

### 4.7 样式与规则高亮

- `styles.xml` 解析：`numFmts/fonts/fills/borders/cellStyleXfs/cellXfs/cellStyles/dxfs`。
- 主题色：`theme1.xml` 的 `dk1/lt1/dk2/lt2/accent1..6` 映射为 ARGB。
- 单元格样式 index → `XlsxCellStyle`，渲染时转成 `TextSpan` 字段与 `PageBox/Page.rules`。
- 条件格式：规则按 `priority` 排序，`stopIfTrue` 生效；只对可见单元格求值，避免百万行全量计算。

---

## 5. OOXML → PentPdf 映射

| XLSX 元素 | 解析结果 | 渲染/交互 |
| --- | --- | --- |
| `workbook.xml/sheets/sheet` | sheet 名、sheetId、r:id、state | 左侧目录节点；点击切换 active sheet |
| `worksheets/sheetN.xml` | row/c 流式记录 | 虚拟页可见单元格 |
| `sharedStrings.xml` | 字符串池索引 | `TextSpan.text` |
| `styles.xml/cellXfs` | 样式索引 | 字体/颜色/填充/边框/对齐/数字格式 |
| `styles.xml/numFmts` | 数字格式字符串 | 显示文本格式化 |
| `worksheet/cols/col` | 列宽、隐藏、outlineLevel | 虚拟列宽与水平滚动 |
| `worksheet/sheetFormatPr` | 默认行高/列宽 | 缺省几何 |
| `worksheet/row` | 行高、隐藏、s/customFormat | 虚拟行高、空行占位 |
| `worksheet/mergeCells` | 合并区域 | 跨格文本与边框 |
| `worksheet/pane` | xSplit/ySplit/topLeftCell/state | 冻结行列覆盖层 |
| `worksheet/autoFilter` | ref、filterColumn 条件 | 表头箭头 + 隐藏行过滤 |
| `worksheet/conditionalFormatting` | sqref、rule、dxfId | 可见区规则高亮 |
| `c/f` + `c/v` | 公式与缓存值 | 显示缓存结果 |
| `c/t="e"` | 错误值 | 原样显示 `#DIV/0!` 等 |
| `c/s` | 样式索引 | `XlsxCellStyle` |

---

## 6. 分阶段任务

### M0 基础设施：流式 ZIP 与元数据（约 1 天）

1. `ZipArchive` 增加 `XlsxZipEntryStream`：按 entry 名称定位本地头，流式 inflate；保留大小/条目数/加密上限。
2. 新增 `XlsxPackage`：解析 `[Content_Types].xml`、`_rels/.rels`、`xl/workbook.xml`、`xl/_rels/workbook.xml.rels`。
3. 新增 `XlsxStyles`：解析 `styles.xml` 与 `theme1.xml` 的最小可用子集。
4. 新增 `XlsxXml` SAX/fast tokenizer，先能稳定读取 `<row>/<c>/<v>/<f>/<is>`。
5. 生成 fixtures：
   - `small.xlsx`：3 个 sheet、中文 sheet 名、样式、公式缓存、合并单元格、列宽行高。
   - `features.xlsx`：冻结窗格、autoFilter、条件格式、隐藏行列、错误值、日期/百分比。
   - `big.xlsx`：1,048,576 行，维度到 XFD，实际数据稀疏但含首尾可见数据，用于秒开和跳底测试。
   - `broken.xlsx` / `encrypted.xlsx`：异常路径。
6. `build.ps1` 接入 `backends\xlsx`。
- **验收**：`build.ps1 release -Run` 通过，原 PDF/EPUB/DOCX selftest 全绿；`xlsxPackage=1`。

### M1 P0：只读表格与 sheet 目录（约 2–3 天）

1. `XlsxDocument::Open()`：建 sheet 列表、共享字符串池、首屏行缓存。
2. `IDocument`：
   - `Format()="xlsx"`；`Reflowable()=true` 语义可复用，但 XLSX 用虚拟页，不按文本宽度重排。
   - `Outline()` 返回 sheet 名，点击调用 `SetActiveSheet()`。
   - `PageSize/RenderPage/HitTestChar/QuadsForRange/TextForRange/SearchAll` 基于可见单元格实现。
3. `DocumentView`：绘制文本、单元格底色、网格线、边框、对齐、换行。
4. 数字格式与公式缓存值显示。
5. `ReaderVm/App`：`.xlsx` 过滤器、拖放、`--doc=`、Open 命令。
6. selftest：`xlsx=1`、`xlsxSheets=3`、`xlsxStyles=1`、`xlsxFormula=1`、`xlsxBigOpenMs=<n>`。
- **验收**：`small.xlsx` 可打开；sheet 目录切换；样式/公式缓存正确；百万行 fixture 首屏 ≤2s；原回归不失败。

### M2 P1：冻结、筛选、规则高亮（约 2–3 天）

1. 冻结窗格：解析 `pane`，渲染冻结行列与分隔线，滚动时保持。
2. 筛选：读取 `autoFilter` 与 `hiddenRow`，表头箭头；被筛掉的行不参与虚拟页。
3. 条件格式：cellIs / containsText / expression / colorScale / dataBar；dxf 样式叠加到单元格。
4. 合并单元格、隐藏行列、行高列宽精修。
5. 后台索引线程与 LRU 缓存；跳到末行不卡 UI。
6. selftest：`xlsxFreeze=1`、`xlsxFilter=1`、`xlsxConditional=1`、`xlsxMerge=1`。
- **验收**：`features.xlsx` 四项均可见；跳到 1,048,576 行可用；内存占用不随行数线性暴涨。

### M3 性能与健壮性（约 1–2 天）

1. benchmark：首屏、sheet 切换、滚动 1000 行、跳末行、搜索可见区。
2. 临时文件/内存阈值调优；关闭文档或标签时取消后台索引并清理临时文件。
3. 错误处理：非 ZIP、OLE2、加密、损坏 XML、缺失 sharedStrings、超大 XML 节点。
4. 搜索：先做当前加载块搜索；P2 再考虑全表后台索引。
5. 文档与发布：README 增加“XLSX 只读浏览”说明；版本与 Web 同步时再处理。
- **验收**：`xlsxBig=1/1048576/<openMs>/<jumpMs>`；`xlsxBroken=1`；`dumpbin /dependents` 仍只有系统 DLL。

### M4 可选增强（按需求排期）

1. 交互式筛选 / 排序下拉（只改内存视图）。
2. 简单公式求值器。
3. 富文本 run、批注、图片、图表占位。
4. 跨 sheet 搜索与结果列表。

---

## 7. 性能目标与测量

| 指标 | 目标 | 测量方式 |
| --- | --- | --- |
| 百万行 / XFD 满列 fixture 首屏 | ≤ 2.0s（本地 SSD，冷启动） | selftest `xlsxBigOpenMs` |
| sheet 切换 | ≤ 200ms | selftest `xlsxSheetSwitchMs` |
| 可见区渲染 | ≤ 16ms / 帧（≤ 2000 可见单元格） | selftest 渲染计时 + 手工滚轮 |
| 跳到最后一行 | 首次 ≤ 3s，后续 ≤ 200ms | selftest `xlsxJumpMs` |
| 内存 | 首屏 < 150MB；后台索引稳定后 < 500MB（视文件而定） | benchmark 输出 |
| 多标签打开 5 个大文件 | 不崩、后台任务可取消 | 手工 + selftest |

**关键策略**：首屏只解析可见区，不解析整张 sheet；后台索引可中断；任何全表扫描都不阻塞 UI 线程。

---

## 8. selftest 与回归门禁

新增 fixture 与断言：

```text
tests/fixtures/xlsx/small.xlsx
tests/fixtures/xlsx/features.xlsx
tests/fixtures/xlsx/big.xlsx
tests/fixtures/xlsx/broken.xlsx
tests/fixtures/xlsx/encrypted.xlsx
tools/make_xlsx_fixtures.py
```

`--selftest` 输出新增：

```text
xlsx='xlsx' sheets=3 pages=N spans=N
xlsxStyles=1
xlsxFormula=1
xlsxFreeze=1
xlsxFilter=1
xlsxConditional=1
xlsxMerge=1
xlsxBig=1/1048576/<openMs>/<jumpMs>
xlsxBroken=1
```

回归门禁：

- 原 PDF / EPUB / DOCX selftest 全部保持通过。
- `BindingErrorCount()==0`。
- `dumpbin /dependents` 仅系统 DLL。
- `icacls build\PentPDF.exe` 无 `S-1-4-*`。
- 200% DPI 下表格线、冻结线、字体不虚化。

---

## 9. 风险与对策

| # | 风险 | 对策 |
| --- | --- | --- |
| R1 | 百万行 sheet XML 巨大，整体解析不可行 | SAX/fast tokenizer + 虚拟页 + 后台块索引；禁止整包 DOM |
| R2 | sharedStrings 巨大 | 紧凑字符串池 + 阈值落临时文件；不复制每个单元格字符串 |
| R3 | 公式无缓存值 | P0 显示占位，P2 只对可见区做安全求值，不承诺全量计算 |
| R4 | 条件格式规则复杂 | 只做常见规则，按 priority/stopIfTrue；未知规则忽略不阻塞 |
| R5 | 冻结/筛选与虚拟页坐标冲突 | 把冻结区作为覆盖层单独计算；筛选先生成可见行序列再分页 |
| R6 | 与 Excel 观感不一致 | 明确定位“只读浏览”，样式/数字格式做高覆盖子集，不追求打印分页 |
| R7 | 参考 IOffice 时误引入 xlnt/React | 只参考字段映射和缓存值策略；PentPdf 数据平面自研 |
| R8 | 后台线程与标签关闭竞态 | 每文档一个取消令牌；关闭/切标签时停线程并清理临时文件 |
| R9 | 恶意 XLSX（zip bomb / 深 XML / 巨字符串） | 复用 ZIP 上限；XML 节点深度/长度上限；共享字符串总量上限 |

---

## 10. 参考边界

### IOffice 可参考

| IOffice 文件 | 可参考内容 | 不可直接采用 |
| --- | --- | --- |
| `src/xlsx_conv.cpp` | 公式 `f` + 缓存 `v/m` 保留、字体/颜色/对齐/边框/列宽/行高/合并映射 | 整体 `xlnt::workbook` 加载、转 `nlohmann::json` 二维数组 |
| `frontend/src/ExcelEditor.tsx` | `config.columnlen/rowlen/merge`、样式字段与表格状态映射 | FortuneSheet 组件、React 状态、编辑/保存路径 |
| `TauriCPP/third_party/xlnt` | OOXML 字段语义、conditional_format / sheet_view / pane 定义 | 作为运行时数据平面；除非后续许可确认后再 vendor |

### 许可

- IOffice 项目 README 标注“仅供学习与交流使用”，因此其自有代码只做设计参考，不复制实现。
- xlnt 是 MIT；若后续确需 vendor，保留 LICENSE 并把用途限制为小文件校验/规则参考，不进入读取百万行大文件的关键路径。

---

## 11. 工作量估算

| 阶段 | 估算 | 主要产出 |
| --- | --- | --- |
| M0 基础设施 | 1 天 | 流式 ZIP、XlsxPackage/Styles、XML tokenizer、fixtures |
| M1 P0 只读表格 | 2–3 天 | sheet 目录、虚拟页、样式、公式缓存、首屏秒开 |
| M2 P1 功能 | 2–3 天 | 冻结、筛选、规则高亮、合并、后台索引 |
| M3 性能健壮性 | 1–2 天 | 百万行 benchmark、错误处理、发布说明 |
| M4 可选 | 1–3 天 | 交互筛选、简单公式、富文本/批注/图片 |
| **P0–P3 合计** | **约 6–9 人日** | 新增约 3–5k 行 C++，复用现有 UI 与 IDocument |

---

## 12. 就绪检查清单

开工前确认：

- [x] 目标工程是 PentPdf，IOffice 仅参考。
- [x] 不引入 React / FortuneSheet / Electron。
- [x] 不做编辑和保存回写。
- [x] 百万行目标按“首屏秒开 + 渐进索引”实现，不承诺一次性全表加载。
- [x] 公式以缓存结果为主，兜底计算只覆盖可见区。
- [x] 冻结、筛选、规则高亮均按只读展示优先。

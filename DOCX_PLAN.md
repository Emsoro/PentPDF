# PentPdf DOCX 支持开发计划

> 日期：2026-12-18
> 目标版本：1.4.0.0（功能完成后再递增版本号与同步 Web）
> 定位：在 PentPdf 现有 PDF / EPUB 阅读器上新增 `.docx` 后端，走**重排阅读（Reflowable）**路线，复用现有选区 / 搜索 / 注释 / 目录 / 多标签 / 阅读位置恢复，不追求 Word 级分页保真。
> 参考：`D:\Python\python-mammoth`（解析层与语义模型蓝本，BSD-2）；`D:\JavaScript\docx-editor--docx-editor.dev-telemetry-2.46.0`（Word 版式规则字典与验收清单，只参考 `packages/core`，Apache-2.0；`pro`/`editor-api`/`docx-to-pdf`/`telemetry` 为商业许可，不参考）。

---

## 0. 目标与范围

### P0（必须可用）
- 打开 `.docx`，按窗口宽度重排、按视口高度分页；默认连续模式，支持单页 / 双页 / 缩放 / 翻页 / 滚轮 / 目录 / 搜索 / 选区 / 复制 / 高亮 / 笔记 / 笔绘 / 阅读位置恢复 / 多标签 / 关闭确认，行为与 EPUB 一致。
- 目录由标题样式（Heading 1–6 / `w:outlineLvl`）生成，可点击跳转。
- 仍为单 exe、无新增第三方 DLL；损坏 / 加密 / `.doc` 文件给出明确提示。

### P1（增强，M2 交付）
- 表格细节：合并单元格、边框、底纹、表头重复、行跨页拆分。
- 页眉页脚（静态文本 + `PAGE`/`NUMPAGES` 域）、脚注 / 尾注。
- 中文编号格式、自定义制表位与前导符、段落边框底纹、`keepNext`/`keepLines`。

### P2 / 明确不做
- `.doc`（OLE2 二进制）、加密 DOCX 解密。
- Word 精确分页 / 打印版式（页尺寸、分栏、孤行控制等只做近似）。
- OMML 公式、图表 / SmartArt、文本框 / 形状 / VML 图形、嵌入字体 `.odttf`、修订 UI、批注侧栏、域自动计算（TOC 页码、交叉引用）。
- 紧密型文字环绕浮动图片（先按内联或左右浮动简化）。

---

## 1. 现状与接入点

现有 `IDocument` 已为可重排文档准备好：`Reflowable()`、`SetViewport()`、`TextAnchor`、`AnchorAtPage()`、`PageAtAnchor()`，以及 `Page{spans, images, rules, boxes, flow=true}`。DOCX 后端只要产出同样的页切片，选区 / 搜索 / 注释 / 目录 / 标签页全部自动可用。

| 文件 | 位置 | 要做的事 |
|---|---|---|
| `core/Document.h` | `TextSpan`（18–29 行）、`IDocument::Format()` 注释（132 行） | `TextSpan` 增加 `family` / `italic` / `underline` / `strike` / `background`；`Format()` 返回 `L"docx"` |
| `backends/epub/EpubDocument.cpp` | `ReadZip`（59 行）、`DecodeImage`（906 行） | 抽到公共 `core/ZipArchive`、`core/ImageDecode`，EPUB 与 DOCX 共用 |
| `app/ReaderVm.cpp` | `LoadPath` 扩展名分派（548 行）、`OpenDocument` 过滤器（758 行） | 增加 `.docx` 分派；过滤器增加 `Word documents (*.docx)` |
| `app/App.cpp` | `IsDocumentPath`（97–103 行）、EPUB selftest 块（395–424 行） | 接受 `.docx`（拖放 / `--doc=`）；selftest 增加 DOCX 检查块 |
| `widgets/DocumentView.cpp` | flow span 绘制（515–525 行） | 支持新样式字段（背景块、下划线、删除线、family、italic） |
| `build.ps1` | include 列表（220–221 行）、源码目录（270 行）、库（319 行） | 加入 `backends\docx`、`third_party\pugixml`；无需新增系统库 |
| `core/AnnotationStore.cpp`、`SettingsStore` | — | 无需改：`format` 取自 `doc->Format()`，recent 不存格式 |
| `README.md`、`Web` | — | 发布时更新支持格式说明、版本与下载页 |

> 注：`ReaderVm::LoadPath` 对 `Reflowable()` 文档会把恢复的缩放重置为 1.0（580 行），DOCX 自动沿用；无目录时的“Page N”兜底（594 行）也自动生效。

---

## 2. 架构

```
.docx (ZIP / OPC)
  └─ core/ZipArchive          解压条目（zlib raw inflate；加大小上限与 zip64 兜底）
      └─ backends/docx/DocxPackage
           [Content_Types].xml、_rels/.rels、word/_rels/document.xml.rels、
           document.xml、styles.xml、numbering.xml、theme/theme1.xml、
           settings.xml、fontTable.xml、header*/footer*/footnotes/endnotes、media/*
      └─ pugixml (third_party/pugixml)   DOM 解析，禁用外部实体与递归深度保护
      └─ DocxStyle         docDefaults → 段落/字符样式 basedOn 链 → 直接格式；主题字体/主题色
      └─ DocxNumbering     numId → abstractNum → lvl；计数器；numFmt/lvlText/缩进
      └─ DocxBody          段落 / run / 超链接 / 书签 / 表格 / 图片 / 分页符 → DocxBlock 列表
      └─ DocxDocument::Repaginate(viewport, typeScale)
           → FlowPage{spans, images, rules, boxes}（与 EPUB 同一套 Page 结构）
      └─ IDocument 接口（RenderPage / TextForRange / SearchAll / HitTestChar / QuadsForRange）
      └─ DocumentView / ReaderVm（不改交互逻辑）
```

### 新建文件（建议）
- `third_party/pugixml/{pugixml.hpp, pugixml.cpp, pugiconfig.hpp, LICENSE.md}`（1.15，MIT；直接编进 exe，/MT 无压力）
- `core/ZipArchive.{h,cpp}`：从 `EpubDocument.cpp` 抽出 `ReadZip`，补解压大小上限与条目数上限（防 zip bomb）
- `core/ImageDecode.{h,cpp}`：从 `EpubDocument.cpp` 抽出 `DecodeImage`（WIC，PNG/JPEG/GIF/BMP/WebP）
- `backends/docx/DocxPackage.{h,cpp}`：OPC 部件读取与 rels 解析（相对路径规范化、缺失部件容错）
- `backends/docx/DocxStyle.{h,cpp}`：样式继承与主题映射
- `backends/docx/DocxNumbering.{h,cpp}`：编号与计数器
- `backends/docx/DocxDocument.{h,cpp}`：body 解析 + 排版分页 + `IDocument` 实现（过大时把 body 解析拆为 `DocxBody.{h,cpp}`）
- `tests/fixtures/sample.docx`、`tests/fixtures/sample2.docx`（用本机 python-docx 1.1.2 生成，生成脚本可放 `tools/make_docx_fixtures.py`）

### 可选：Werfs 小改（向后兼容）
当前 `PaintCtx::DrawText` / `MeasureText` 没有斜体参数，D2D 固定 `DWRITE_FONT_STYLE_NORMAL`。方案：
- 给 `DrawText` / `MeasureText` 增加 `bool italic = false`（默认值保持 ABI/源码兼容），`D2DRender` 传 `DWRITE_FONT_STYLE_ITALIC`，`SoftwareRender` 用合成斜体或回退正常字形；
- 同时让 EPUB 的 `<em>/<i>` 真正显示斜体。
- 若暂不动 Werfs：M1 斜体先降级为正常字形，M2 再补。

---

## 3. 分阶段任务

### M0 基础设施（约 0.5 天）
1. vendor pugixml 1.15 到 `third_party/pugixml`；`build.ps1` 增加 include 与编译 `pugixml.cpp`。
2. 抽 `core/ZipArchive` 与 `core/ImageDecode`，EPUB 改为调用；构建并确认原有 41 项 selftest 全绿。
3. 扩展 `TextSpan` 样式字段 + `DocumentView` 绘制：背景块 → 文本（family/italic）→ 下划线/删除线；EPUB 使用默认值不回归。
4. 生成 fixtures：
   - `sample.docx`：标题 1/2、中英文段落、粗体/斜体/下划线/删除线/颜色/字号/高亮、左中右对齐、首行缩进、有序/无序/多级列表、2×3 表格（含合并单元格与底纹）、内联 PNG、分页符、超链接。
   - `sample2.docx`：页眉页脚 + PAGE/NUMPAGES、脚注、自定义制表位与前导符、中文编号列表、段落边框底纹、表头重复、长表格跨页。
5. 接入点改造：`ReaderVm::LoadPath`、`OpenDocument` 过滤器、`App::IsDocumentPath`、`build.ps1` 源目录。
- **验收**：`build.ps1 release -Run` 通过，原 41 项不变；PDF/EPUB 无回归。

### M1 P0 解析 + 阅读（约 2.5–3 天）
- **DocxPackage**：读 ZIP 条目；解析 `[Content_Types].xml`、`_rels/.rels`、`word/_rels/document.xml.rels`；定位主文档、样式、编号、主题、设置、字体表、媒体；最小 docx（只有 document.xml）可打开。
- **DocxStyle**：`docDefaults`（`rPrDefault`/`pPrDefault`）→ 段落/字符样式 `basedOn` 链（防环）→ 直接格式；toggle 属性（`b`/`i`）；`w:rFonts`（ascii/hAnsi/eastAsia）+ 主题字体（minorHAnsi/minorEastAsia 等）；`w:color`（含 themeColor/themeShade）；`w:sz` 半磅→DIP；`w:highlight`/`w:shd`。
- **DocxNumbering**：`numId` → `abstractNum` → `lvl`；计数器按 numId 维护、层级变化重置下级、`start`/`startOverride`；`numFmt` 至少支持 decimal/bullet/lowerLetter/upperLetter/lowerRoman/upperRoman/chineseCounting/chineseCountingThousand/chineseLegalSimplified；`lvlText` `%1..%9` 替换；`lvl` 缩进与 `pPr ind` 叠加；marker 作为普通 `TextSpan` 输出。
- **Body 解析**：
  - `w:pPr`：`jc`（left/center/right/both/distribute→justify）、`ind`（left/right/firstLine/hanging）、`spacing`（before/after/line/lineRule）、`pageBreakBefore`、`keepNext`/`keepLines`（先记录）、`pBdr`（bottom→rule）、`shd`（→box）、`numPr`、`pStyle`。
  - `w:rPr`：`b`/`i`/`u`/`strike`/`dstrike`/`color`/`sz`/`rFonts`/`highlight`/`vertAlign`（缩小字号 + 基线上移/下移，烘焙进 span rect）、`caps`/`smallCaps`（可选）、`hidden`（跳过）。
  - 结构：`w:br`/`w:cr`、`w:tab`、`w:hyperlink`（`r:id`→rels 目标，着色+下划线）、`w:bookmarkStart/End`、`w:sdt` 解包、`w:ins` 显示 / `w:del` 隐藏、`w:fldSimple`/`instrText`（显示结果文本，跳过域代码）、`w:footnoteReference`（M1 先输出上标序号占位）。
  - 图片：`w:drawing` → `wp:inline` → `a:blip r:embed` → media 字节 → `DecodeImage`；`wp:extent` EMU÷9525→DIP，超出版心按比例缩小；`w:pict`/VML 先忽略。
  - 表格：`tblGrid`/`tcW` 列宽、`gridSpan`、`vMerge`、`tcMar` 内边距、`tblBorders`/`tcBorders`→`rules`、`shd`→`boxes`；M1 行高不拆页（整行下移），超高行按整页截断。
- **分页**：沿用 EPUB 贪心折行思路（`MeasureText` 字宽缓存，缓存键含字符/字号/粗细/family/italic）；每块应用左/右/首行缩进、对齐、段前段后、行距；页边距沿用 EPUB 的 `clamp(layoutW*0.06, 16, 80)` / `clamp(layoutH*0.035, 14, 48)`；显式分页符与 `sectPr type=nextPage` 强制换页。
- **IDocument**：`Format()="docx"`、`Reflowable()=true`、`SetViewport→Repaginate`、`Outline`（标题样式/outlineLvl → `OutlineNode`，`RefreshOutlineTargets` 刷新页码）、`AnchorAtPage/PageAtAnchor`（offset 用全文索引，参考 EPUB 实现）、`SearchAll/HitTestChar/QuadsForRange/TextForRange`（沿用 span 索引规则）。
- **selftest 新增**：`docx='docx' pages=N spans=N flow=1 text='…'`、`docxToc=1`、`docxSearch=1`、`docxAnnot=1`（选区→高亮→笔记→保存→重读 sidecar）。
- **验收**：`sample.docx` 可打开；目录可跳转；搜索命中；选区/高亮/笔记/笔绘正常；关闭重开恢复页/模式/注释；`BindingErrorCount()==0`、`SELFTEST OK`；`dumpbin /dependents` 仍只有系统 DLL。

### M2 P1 版式增强（约 2–3 天）
1. **表格**：行内跨页拆分、`tblHeader` 表头重复、`cantSplit`、单元格垂直对齐、嵌套表格（深度 1 或拍平）、缺 `tcW` 时自动列宽兜底。
2. **页眉页脚**：按节读取 header/footer 引用；在流式页上下边距区绘制静态文本，`PAGE`/`NUMPAGES` 按页序回填；`titlePg`/奇偶页先按默认页处理；页眉图片留 P2。
3. **脚注 / 尾注**：收集引用；脚注文本排在引用所在页底部（预留高度，放不下顺延下一页并重排）；尾注放文末。
4. **列表 / 制表位**：`lvlOverride`/`startOverride`；中文编号补全；自定义制表位（left/center/right/decimal + dot leader）。
5. **段落细节**：`keepNext`/`keepLines`/`widowControl` 基础、`pageBreakBefore`、段落上下边框与底纹、`lineRule=exact/atLeast` 近似。
6. **字符细节**：高亮/字符底纹、`allCaps`/`smallCaps`、双删除线、上下标；超链接点击（P2 视情况）。
- **验收**：`sample2.docx` 验证页眉页脚文本与页码、脚注位置、表格合并/边框/底纹、中文编号；selftest 增加 `docxTable=1`、`docxHeader=1`、`docxFootnote=1`、`docxNumbering=1`。

### M3 收尾与体验（约 1–2 天）
- **性能**：解析一次；分页按 viewport 触发；图片解码缓存；生成 200 页 docx 测打开与翻页耗时；ZIP 解压上限、条目数上限、XML 节点/深度上限。
- **CJK 与排版**：中文避头尾（行首/行尾禁则）、英文单词整体换行、两端对齐分配空格、字体回退（宋体/等线/微软雅黑/Calibri 缺失时回退）。
- **错误处理**：非 ZIP / 损坏 / 加密（OLE2 或 OOXML encryption）→ 明确提示；`.doc` 提示不支持；0 页空文档不崩溃。
- **发布**：版本 1.4.0.0、README 支持格式与限制说明、Web `apps.json`/`index*.html`/`PentPDF.exe` 同步、fixture 与 selftest 门禁。
- **验收**：大文档与异常文件通过；README 明确“重排阅读，不复刻 Word 精确分页”。

---

## 4. 关键映射（OOXML → 渲染）

| OOXML | 解析结果 | 渲染方式 |
|---|---|---|
| `w:pStyle` + `styles.xml` | 解析后的段落/run 属性集合 | 段落块属性 |
| `w:jc` | 0/1/2/3 对齐 | 行内起始 x 与 justify 间距 |
| `w:ind` | left/right/firstLine/hanging（twips→DIP ÷15） | 行宽与首行偏移 |
| `w:spacing` | before/after/line（twips / 240 倍数 / exact） | 段间距与行高 |
| `w:b`/`w:i`/`w:u`/`w:strike` | run 样式位 | `TextSpan` 样式字段 |
| `w:color`/`w:sz`/`w:rFonts` | 颜色 / 半磅→DIP / 字体名 | `TextSpan.color/fontSize/family` |
| `w:highlight`/`w:shd` | 背景色 | `TextSpan.background` |
| `w:vertAlign` | 上标/下标 | 缩小字号 + 基线偏移 |
| `w:numPr` | 编号 id/层级 | 前缀 marker `TextSpan` + 悬挂缩进 |
| `w:tbl` | 行/列/单元格/合并/边框 | `Page.rules` + `PageBox` + 文本 span |
| `w:drawing` | 图片 + 显示尺寸 | `PageImage`（WIC 解码） |
| `w:br type=page` / `w:sectPr` | 强制分页 | 新 FlowPage |
| `w:fldSimple` / `w:instrText` | 域结果文本 | 普通文本（PAGE/NUMPAGES 在 M2 回填） |
| `w:footnoteReference` | 上标序号 + 脚注正文 | M2：页底文本块 |

---

## 5. 测试与验收

- **fixtures**：`sample.docx`（M1）、`sample2.docx`（M2）、`broken.docx`（非 ZIP，验证报错）、`big.docx`（脚本生成 200 页，性能用，不入库或按需生成）。
- **selftest 断言**：`docx=1`、`docxToc=1`、`docxSearch=1`、`docxAnnot=1`（M1）；`docxTable/docxHeader/docxFootnote/docxNumbering`（M2）。
- **回归门禁**：原有 41 项必须全绿；PDF / EPUB 行为不变；`BindingErrorCount()==0`；`SELFTEST OK`；`dumpbin /dependents` 仅系统 DLL；`icacls` 无 `S-1-4-*`。
- **手工清单**：200% DPI；单页/双页/连续三种模式；连续模式滚轮与翻页；目录跳转；搜索上/下一个；跨行/跨页选区；注释列表跳转；关闭确认三路径；拖放打开与 `--doc=`；重启后恢复文档与注释。

---

## 6. 风险与对策

| # | 风险 | 对策 |
|---|---|---|
| R1 | 样式继承与主题复杂，属性覆盖不全 | 先做 docDefaults + 样式链 + 直接格式；主题色/字体做基础映射；未知属性忽略并记录 |
| R2 | 表格跨页/合并/自动列宽 | M1 整行不拆 + 固定列宽兜底；M2 再做拆行与表头重复；用 `sample2.docx` 固定断言 |
| R3 | 与 Word 观感不一致 | 明确定位为“重排阅读”；README 声明限制；按 `docx-fidelity.mdx` 抽查关键规则 |
| R4 | 斜体需要 Werfs 文本 API 支持 | 增加默认参数向后兼容；不改则 M1 降级、M2 补 |
| R5 | 大文件 / 恶意文件（zip bomb、XML 实体） | 解压大小/条目数上限；pugixml 默认不解析外部实体；节点/深度上限 |
| R6 | 抽取 `ZipArchive`/`ImageDecode` 回归 EPUB | 每轮构建跑 EPUB selftest 块 + 原 41 项护航 |
| R7 | 字体缺失导致宽度与绘制不一致 | 测量与绘制使用同一 `family` 与 DWrite 回退；缓存键含 family/italic |
| R8 | 页眉页脚/脚注在重排模式下语义模糊 | 固定策略（页眉页脚逐页重复、脚注页底顺延）并写入 README |

---

## 7. 参考对照

### python-mammoth（BSD-2，保留版权声明）
| mammoth 文件 | 对应 PentPdf 模块 |
|---|---|
| `mammoth/zips.py`、`docx/office_xml.py`、`docx/relationships_xml.py`、`docx/content_types_xml.py` | `core/ZipArchive` + `DocxPackage` |
| `docx/xmlparser.py` | 换成 `pugixml`，元素遍历方式参考 |
| `docx/body_xml.py` | `DocxDocument` 的 Body 解析 |
| `docx/styles_xml.py`、`docx/style_map.py` | `DocxStyle` |
| `docx/numbering_xml.py` | `DocxNumbering` |
| `documents.py` | `DocxBlock` / `DocxRun` 中间模型 |
| `tests/` 17 个 docx fixture | 回归素材参考 |

### docx-editor（只读 `packages/core`，Apache-2.0，保留 NOTICE）
| 主题 | 参考文件 |
|---|---|
| 验收规则清单 | `docs/site/content/docx-fidelity.mdx` |
| 样式级联 | `packages/core/src/layout/style-cascade.ts`、`font-resolver.ts` |
| 列表编号 | `packages/core/src/layout/list-resolve.ts` |
| 断行/对齐 | `paragraph-flow.ts`、`paragraph-alignment.ts`、`cjk-optical-fit.ts`、`hyphenation/` |
| 表格 | `semantic-table-layout.ts`、`table-flow-pagination.ts`、`table-autofit-widths.ts`、`table-borders.ts`、`table-float-exclusion.ts` |
| 页眉页脚/脚注/多节 | `hf-layout.ts`、`note-pagination.ts`、`multi-section-layout.ts` |
| 域 | `field-projection-walk.ts`、`field-page-furniture.ts` |
| OOXML 读取/修复 | `packages/core/src/store/package/ooxml-package.ts`、`ooxml-tree.ts` |
| OOXML 规范 | `reference/ecma-376/part1/schemas` |

---

## 8. 工作量估算

| 阶段 | 估算 | 主要产出 |
|---|---|---|
| M0 基础设施 | 0.5 天 | pugixml、Zip/Image 抽取、TextSpan 样式扩展、fixtures、接入点 |
| M1 P0 解析 + 阅读 | 2.5–3 天 | `DocxPackage/Style/Numbering/Document`、分页、selftest |
| M2 P1 版式增强 | 2–3 天 | 表格拆页、页眉页脚、脚注、中文编号、制表位 |
| M3 收尾 | 1–2 天 | 性能、CJK 细节、错误处理、文档与发布 |
| **合计** | **约 6–8.5 人日** | 新增/改动约 3–4k 行（后端 2.5–3.2k，公共抽取与样式扩展 ~0.5k，selftest ~0.2k） |

---

## 9. 开工前待确认（默认按建议执行）

1. 斜体是否接受小幅修改 Werfs 文本 API（`DrawText`/`MeasureText` 加默认 `italic=false`，同时让 EPUB 的 `<em>/<i>` 受益）？默认：接受，M0 一起做；若不想动 Werfs 则 M1 降级、M2 补。
2. 页眉页脚 / 脚注放在 M2 是否可接受？默认：可以，M1 先把正文、目录、列表、图片、简单表格跑通。
3. 是否把 `TextSpan` 新样式字段同时用于 EPUB？默认：是，保持两后端共用同一绘制路径。

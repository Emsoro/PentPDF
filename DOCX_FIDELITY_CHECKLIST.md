# PentPdf DOCX 版式验收清单

## 1. 范围与结论

PentPdf 的 DOCX 后端定位是 **Reflowable 重排阅读器**，不是 Word 版式克隆，也不是 DOCX 编辑器。因此本清单只把“渲染/阅读期保真”列为产品目标；`docx-editor` 文档中的编辑能力、保存往返、PDF 导出和协作能力统一标为 `N/A`。

参考依据：

- `docx-editor`：`docs/site/content/docx-fidelity.mdx`（逐条行为规则）
- `docx-editor/packages/core/src/layout/*.ts`（只做规则参考，未复制代码）
- 许可边界：仅参考 Apache-2.0 的 `packages/core`；未使用 `pro`、`editor-api`、`docx-to-pdf`、`telemetry` 等商业许可模块。

状态定义：

| 状态 | 含义 |
| --- | --- |
| `pass` | PentPdf 已经实现，并有 selftest 或代码路径可直接验证。 |
| `partial` | 已实现主路径，但 Word 的边界规则/精度/布局约束未完全覆盖。 |
| `fail` | Word/docx-editor 要求的行为尚未实现，且属于阅读效果缺口。 |
| `N/A` | 不属于 PentPdf 当前产品范围（编辑、保存、PDF 导出、协作等）。 |

当前基线：

```text
mammoth=17/17
mammothSemantic=17/17
docxPageRatio=1
docxFields=1
docxFirstLine=1
docxLeadingSpaces=1
docxEmptyLine=1
docxKinsoku=1
docxFallback=1
docxBig=1
docxBroken=1
```

---

## 2. docx-editor 模块 → PentPdf 实现映射

| docx-editor 参考模块 | PentPdf 对应实现 | 状态 |
| --- | --- | --- |
| `layout/style-cascade.ts` | `DocxStyle.cpp`：`docDefaults` → `basedOn` → 直接 `pPr/rPr` | partial |
| `layout/list-resolve.ts` | `DocxNumbering.cpp`：`abstractNum/lvl/numId/startOverride` | partial |
| `layout/paragraph-flow.ts` | `DocxDocument.cpp`：`BlocksToPages()` 断行、分页、keep 组 | partial |
| `layout/paragraph-alignment.ts` | `DocxDocument.cpp`：左/居中/右/两端对齐、制表位 | partial |
| `layout/semantic-table-layout.ts` | `DocxBody.cpp` + `DocxDocument.cpp`：表格网格、单元格、边框 | partial |
| `layout/table-flow-pagination.ts` | `DocxDocument.cpp`：行拆分、表头重复、`cantSplit` | partial |
| `layout/table-autofit-widths.ts` | `DocxBody.cpp`：固定/百分比列宽；无完整 AutoFit 最小宽度算法 | fail |
| `layout/table-borders.ts` | `DocxBody.cpp`：表级/单元格边框与底纹 | partial |
| `layout/cjk-optical-fit.ts` | `DocxDocument.cpp`：`IsNoLineStart/IsNoLineEnd` 与字体回退 | partial |
| `layout/hf-layout.ts` | `DocxBody.cpp`：页眉页脚 part 解析 | partial |
| `layout/note-pagination.ts` | `DocxBody.cpp` + `DocxDocument.cpp`：脚注/尾注正文引用与页底家具 | partial |
| `layout/multi-section-layout.ts` | `DocxDocument.cpp`：仅读取 `sectPr/pgSz/pgMar` | fail |
| `layout/field-projection-walk.ts` | `DocxBody.cpp`：`instrText/fldChar`，仅 `PAGE/NUMPAGES` | partial |

---

## 3. 文本与字符

| # | 验收项 | PentPdf 状态 | 证据 / 缺口 |
| --- | --- | --- | --- |
| 3.1 | 字体族、字号、粗体、斜体 | partial | `TextSpan.family/fontSize/weight/italic` 已贯通；无字体字节级测量。 |
| 3.2 | 颜色、下划线、删除线、双删除线、高亮、底纹 | pass | `ApplyRPr()` → `CharProps` → `TextSpan`；selftest `docxStyled=20`。 |
| 3.3 | `caps` / `smallCaps` | pass | 解析期烘焙到 glyph，`smallCaps` 按 0.78 字号。 |
| 3.4 | 上标 / 下标 | pass | `vertAlign` 已映射为缩放 + 基线偏移。 |
| 3.5 | `w:hidden` | pass | `AppendText()` 直接跳过隐藏 run。 |
| 3.6 | `w:position` 基线偏移 | fail | 未实现 Word 的逐 run baseline offset。 |
| 3.7 | `w:sym` 符号 | pass | 从 `w:char` 十六进制映射到 Unicode。 |
| 3.8 | 字体替换 / CJK 回退链 | partial | `FallbackFamily()` 按 CJK/Latin 链回退；依赖本机已安装字体。selftest `docxFallback=1`。 |
| 3.9 | 嵌入字体、主题字体、字体字节测量 | fail | 不读取字体文件，行宽/断行按系统 DWrite 测量。 |
| 3.10 | 深色底纹上的自动文字反色 | fail | 自动色固定为正文色，未按背景亮度反转。 |
| 3.11 | 不同行高混排时取最高 ascent/descent | partial | 以 run 最大字号近似；不做字体真实 line gap。 |
| 3.12 | 图片 run 的 baseline 位置 | fail | 图片作为独立 flow segment，未按 run baseline 对齐。 |

---

## 4. 段落、样式与制表位

| # | 验收项 | PentPdf 状态 | 证据 / 缺口 |
| --- | --- | --- | --- |
| 4.1 | `docDefaults` → `basedOn` 样式链 | pass | `DocxStyle::ResolveParagraph/ResolveCharacter()`，有环检测。 |
| 4.2 | 直接 `pPr/rPr` 覆盖样式 | pass | `ApplyPPr()/ApplyRPr()` 最后应用。 |
| 4.3 | 段落对齐：左 / 居中 / 右 / 两端 | partial | 基础对齐可用；复杂两端对齐规则（标点、连字符、跨 run）未完全对齐 Word。 |
| 4.4 | `before/after` 段前段后距 | pass | `ParaProps.spaceBefore/spaceAfter` 参与分页。 |
| 4.5 | `line`、`lineRule=exact/atLeast` | partial | 已解析 exact/multiple；atLeast 按近似处理。 |
| 4.6 | 首行缩进 / 悬挂缩进 | pass | `w:ind/@firstLine` 只作用于第一个视觉行；`docxFirstLine=1`。 |
| 4.7 | 段首全角空格 / NBSP 宽度 | pass | `IsDocxSpace()/IsFullWidthSpace()` + 真实字符探针；`docxLeadingSpaces=1`。 |
| 4.8 | 空段落占一整行 | pass | 解析层保留空段落，排版层保留 `lineH`；`docxEmptyLine=1`。 |
| 4.9 | `keepNext` / `keepLines` | partial | `DocxDocument.cpp` 有整段/连段检查；无 Word 的 256 行组上限等细节。 |
| 4.10 | `widowControl` | fail | 样式解析已读取，分页算法未真正约束孤行。 |
| 4.11 | 段落边框 / 底纹 | partial | 已支持底边/顶边颜色与底纹；四边、间距、共享边框未全实现。 |
| 4.12 | 制表位 left / center / right / decimal | partial | `DocxStyle::ApplyPPr()` 解析；`emitRuns()` 处理。 |
| 4.13 | 制表位 leader：dot / hyphen / underscore | partial | 基础 leader 可绘制；与 Word 精确网格有差异。 |
| 4.14 | 默认 tab interval / 负 tab / 表格内 tab 边界规则 | fail | 未实现 docx-fidelity 中列出的复杂边界规则。 |
| 4.15 | `contextualSpacing` / `snapToGrid` / `textAlignment` | fail | 未读取或未应用。 |
| 4.16 | 隐藏段落标记、样式分隔符 | fail | 隐藏 run skip 已做，段落 mark/样式 separator 语义未实现。 |
| 4.17 | distributed 段落最后一行拉伸 | fail | `w:jc=distribute` 未单独处理。 |

---

## 5. 列表与编号

| # | 验收项 | PentPdf 状态 | 证据 / 缺口 |
| --- | --- | --- | --- |
| 5.1 | `abstractNum` / `numId` / `lvl` / `lvlText` | pass | `DocxNumbering::Load/Marker()`，`%1..%9` 替换。 |
| 5.2 | decimal / letter / Roman / bullet | pass | `FormatNumber()` 覆盖常用格式。 |
| 5.3 | 中文编号：`chineseCounting` 等 | pass | selftest `docxNumbering=1`。 |
| 5.4 | `startOverride` | partial | 已读取覆盖值；`lvlOverride` 的完整替换语义未覆盖。 |
| 5.5 | 共享 `abstractNum` 的计数 | partial | 按 `numId` 计数；Word 的跨 numId 共享规则未完全复刻。 |
| 5.6 | 多级编号计数器重置 | partial | 基础层级计数可用；复杂重启规则未覆盖。 |
| 5.7 | 语言化序号后缀（如 `1er`、`2e`） | fail | 不按 marker language 生成后缀。 |
| 5.8 | 页眉页脚列表与正文共享/隔离计数 | fail | 未实现域级计数隔离规则。 |
| 5.9 | `w:bidi` 列表 marker 的 Cs 属性 | N/A | PentPdf 当前不是 RTL 阅读器。 |

---

## 6. 表格

| # | 验收项 | PentPdf 状态 | 证据 / 缺口 |
| --- | --- | --- | --- |
| 6.1 | `tblGrid` + `gridCol` + `tcW` | pass | `DocxBody.cpp` 读取列宽，百分比按网格折算。 |
| 6.2 | 表级 / 单元格边框与底纹 | partial | 颜色、线宽可读；折叠边框、半 twip、点线/双线精度未复刻。 |
| 6.3 | `gridSpan` 横向合并 | pass | 按列跨度累加宽度。 |
| 6.4 | `vMerge` 纵向合并 | partial | 起始单元格绘制、continuation 跳过；跨页/重叠合并未完整支持。 |
| 6.5 | `vAlign` 垂直对齐 | partial | top/center/bottom 已解析；与行高/分页交互简化。 |
| 6.6 | `tblHeader` 表头重复 | pass | 跨页时重复 header 行。 |
| 6.7 | `cantSplit` 行不拆分 | pass | 整行移到下一页。 |
| 6.8 | 普通行跨页拆分 | pass | 行内按文本行继续。 |
| 6.9 | AutoFit 最小宽度 / 宽最小按比例收缩 | fail | 未实现 `semantic-table-layout.ts` / `table-autofit-widths.ts` 规则。 |
| 6.10 | 固定高度行、最小高度行、溢出裁剪 | fail | 行高约束未完整进入分页。 |
| 6.11 | 嵌套表格 | fail | 主路径未递归布局嵌套 table block。 |
| 6.12 | 浮动表格 / 环绕 | fail | 非重排阅读目标。 |
| 6.13 | 单元格间距 / 单元格边距 | fail | 未读取 `tblCellMar/tblCellSpacing` 的完整语义。 |
| 6.14 | 垂直文字方向 | fail | 不支持 `textDirection` 竖排。 |
| 6.15 | 表格末尾隐式空段落 | N/A | 重排阅读下不需要编辑器 caret 语义。 |
| 6.16 | mammoth `tables.docx` 回归 | pass | `tables.docx=1/1/6/s/y`。 |

---

## 7. 图片、图形与文本框

| # | 验收项 | PentPdf 状态 | 证据 / 缺口 |
| --- | --- | --- | --- |
| 7.1 | 嵌入 PNG / JPEG 内联图片 | pass | `core/ImageDecode` 解码，`PageImage` 绘制。 |
| 7.2 | 外部图片 / 缺失关系 | pass | `image.image = -1`，布局生成灰色占位框；`external-picture.docx=.../y`。 |
| 7.3 | 图片尺寸 / 比例 | pass | `wp:extent` EMU → DIP，随纸张缩放。 |
| 7.4 | 图片裁剪 / 旋转 / 颜色效果 / shadow | fail | 未应用 DrawingML effects。 |
| 7.5 | `wp:anchor` 环绕、定位、文字避让 | fail | 仅处理 inline flow；锚定对象不参与布局。 |
| 7.6 | `mc:AlternateContent` 的 `wps` 文本框 | partial | 从 `mc:Choice → drawing → wsp → txbxContent` 提取文字并进入 span；无几何/边框/环绕。`text-box.docx=.../t1`。 |
| 7.7 | VML fallback 文本框 | fail | 为避免重复只走 Choice；Fallback 未渲染。 |
| 7.8 | WMF / EMF / OLE / chart | fail | 不解码，最多占位。 |
| 7.9 | DrawingML group / shape fill / outline | fail | 不渲染形状几何。 |
| 7.10 | `tiny-picture*.docx` 回归 | pass | 两个 fixture 均 `.../y`（bitmap/placeholder 存在）。 |

---

## 8. 页面、节、页眉页脚与脚注

| # | 验收项 | PentPdf 状态 | 证据 / 缺口 |
| --- | --- | --- | --- |
| 8.1 | 纸张尺寸与宽高比 | pass | `sectPr/pgSz` + `FitToViewport()`；`docxPageRatio=1`。 |
| 8.2 | 页边距 | pass | `pgMar` 解析后用于 flow area。 |
| 8.3 | 字号/行距/表格随页面缩放 | pass | `ScaleParsedContent()` + `contentScale_`。 |
| 8.4 | 分页 / 显式 page break | partial | 分页可用；Word 的 saved page position / break 例外未复刻。 |
| 8.5 | 连续节 / 奇偶页节 / 多栏 | fail | 只取第一节几何，不处理 section story 切换。 |
| 8.6 | 页眉/页脚 part 解析 | partial | `headerReference/footerReference` → `Ch` 流；不同奇偶/首页 variant 不完整。 |
| 8.7 | `PAGE` / `NUMPAGES` 字段 | partial | `fldChar/instrText` 状态机，字段 marker 在页脚投影；`docxFields=1`。 |
| 8.8 | `SECTIONPAGES` / 复杂字段 | fail | 未实现。 |
| 8.9 | 脚注/尾注正文引用 | pass | `Ch.noteRef`，正文 marker `[id]`。 |
| 8.10 | 脚注/尾注页底排版 | partial | 页底 furniture spans 已做；精确 note area 高度、separator 规则未完整实现。 |
| 8.11 | 注释编号格式 / 每节重启规则 | fail | 使用文档 id marker，不按 `footnotePr/endnotePr` 完整计数。 |
| 8.12 | 行网格 (`docGrid`) | fail | 未实现 snap-to-grid。 |
| 8.13 | mammoth notes fixtures | pass | `footnotes.docx`、`endnotes.docx`、`footnote-hyperlink.docx` 均 `y`。 |

---

## 9. 字段、链接与审阅结构

| # | 验收项 | PentPdf 状态 | 证据 / 缺口 |
| --- | --- | --- | --- |
| 9.1 | `fldSimple` / `instrText` | partial | 仅识别 `PAGE/NUMPAGES`。 |
| 9.2 | `REF` / `LISTNUM` / `FORMTEXT` / 嵌套字段 | fail | 未实现字段投影。 |
| 9.3 | 超链接显示 | partial | hyperlink run 有蓝色下划线样式；点击/目标校验不属于阅读核心。 |
| 9.4 | `w:ins` 插入内容 | partial | 作为透明容器收集文本；拒绝/接受视图不支持。 |
| 9.5 | `w:del` 删除内容 | partial | 当前跳过，不提供“显示修订”。 |
| 9.6 | 批注范围 / 批注正文 | fail | `comments.docx` 只验证正文 `Ouch`；`comments.xml` 不进入阅读层。 |
| 9.7 | `sdt` 内容控件 | partial | `sdtContent` 递归取文本，控件提示/交互不支持。 |
| 9.8 | `customXml` | partial | 递归容器，不解析语义。 |
| 9.9 | 编辑 / 保存往返 / 协作 | N/A | PentPdf 是只读阅读器。 |

---

## 10. CJK 与东亚排版

| # | 验收项 | PentPdf 状态 | 证据 / 缺口 |
| --- | --- | --- | --- |
| 10.1 | 禁则处理：行首/行尾标点 | partial | `IsNoLineStart/IsNoLineEnd`，selftest `docxKinsoku=1`。 |
| 10.2 | `w:kinsoku` / `noLineBreaksBefore` 精细规则 | fail | 未读取这些开关，只做通用禁则。 |
| 10.3 | `w:autoSpaceDE/DN` 中西文自动间距 | fail | 未实现。 |
| 10.4 | 标点压缩 / 悬挂标点 | fail | 未实现 `cjk-optical-fit.ts` 中的 pair class/压缩规则。 |
| 10.5 | `w:hint=eastAsia` 字体提示 | fail | 未读取 hint；只按字符范围选 CJK 回退链。 |
| 10.6 | 本地化字体名解析 | partial | 回退链包含 `微软雅黑/等线/宋体` 等中英文名；无 64 字符完整匹配规则。 |
| 10.7 | 日文竖排 | N/A | 不支持竖排阅读。 |
| 10.8 | 复杂脚本 shaping（阿拉伯/泰文/印地） | fail | 依赖 DWrite 基础 shaping；无 HarfBuzz 级规则。 |

---

## 11. 兼容性模式与安全

| # | 验收项 | PentPdf 状态 | 证据 / 缺口 |
| --- | --- | --- | --- |
| 11.1 | `w:compat` mode 15 vs legacy | fail | 未实现 docx-fidelity 表中的兼容模式差异。 |
| 11.2 | 未知 XML 元素跳过 | pass | namespace-agnostic `XmlLocal()` 只识别已知节点。 |
| 11.3 | 非 ZIP / 老 `.doc` 拒绝 | pass | selftest `docxLegacy=1`。 |
| 11.4 | 加密 DOCX 拒绝 | pass | `ZipArchive.cpp` 检查加密标志；`docxEncrypted=1`。 |
| 11.5 | ZIP 解压大小 / 条目数上限 | pass | 64MB / 8192 条目。 |
| 11.6 | XML 大小 / 节点数 / 深度上限 | pass | `DocxPackage::XmlWithinLimits()`。 |
| 11.7 | 200 页文档打开与末页渲染 | pass | selftest `docxBig=1/200/.../...`。 |
| 11.8 | 空文档 | pass | 保留一页 marker；`empty.docx=1/1/0/y`。 |
| 11.9 | 宏 / OLE payload | pass | 不执行、不加载，作为未知包内容忽略。 |

---

## 12. 当前优先级建议

1. **P0：阅读可用性**
   - 保留 `mammoth=17/17`、`mammothSemantic=17/17` 不回归。
   - 继续守护页面比例、字号缩放、首行缩进、段首空格、空行占位。

2. **P1：高频 Word 文档**
   - 表格 AutoFit 最小宽度。
   - 段落边框四边与间距。
   - `widowControl` 真正进入分页。
   - 页眉/页脚奇偶页与首页 variant。

3. **P2：CJK 精排**
   - `autoSpaceDE/DN`。
   - 标点压缩与 hanging punctuation。
   - `w:hint=eastAsia` 与本地化字体名。

4. **明确不做**
   - DOCX 编辑、保存往返、协作、PDF 导出。
   - 浮动表格、复杂文本框几何、VML/WMF/EMF/图表/OLE 精确渲染。
   - 商业许可模块相关的实现照搬。

---

## 13. 开发期 oracle

工具位置：`tools/docx_oracle/`。

- `oracle.mjs`：用 `@docx-editor.dev/core@2.46.0`（Apache-2.0）以 headless 方式打开 DOCX，并用 fixed measurer 输出分页与 span 几何 JSON。
- `compare.mjs`：读取 PentPdf `--selftest` 生成的 `build/docx-spans.json`，和 oracle JSON 比较页数、文本覆盖率、按页归一化后的 x/y/w/h 差值。
- `PentPdf --selftest` 会同时生成：
  - `build/selftest.log`
  - `build/docx-spans.json`
- 依赖只安装 Apache-2.0 的 `@docx-editor.dev/core`，不安装、不引用 `pro`、`editor-api`、`docx-to-pdf`、`telemetry`。
- 运行方式：

```powershell
Set-Location D:\Cplusplus\PentPdf\tools\docx_oracle
npm install
node oracle.mjs
node compare.mjs
```

限制：oracle 使用固定字符宽度和默认 A4 页面；PentPdf 使用本机 DWrite 字体和重排页面。当前对比用于观察**文本顺序、分页趋势与相对几何差异**，不是像素级 Word 一致性门禁。

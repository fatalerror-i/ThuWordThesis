# 当前交接状态

维护入口见[任务索引](00-index.md)，构建命令见[工作流程](10-workflow.md)，回归用例见[验证清单](60-validation.md)。

## 交付与验证基线

截至 2026-12-30，研究生与本科两版规则校验、VBA 全工程编译校验、DOTM 冒烟测试和 **202 项全量回归测试**全部通过。两版 DOCX、DOTM 和预览 PDF 已同步写入正式 `output/`。

- **研究生版**：32 页、21 节、17 个内容控件（正文 16 + 首节页眉密级 1）、12 张表格、12 组功能区（含独立“检查”组）。
- **本科版**：28 页、17 节、7 个正文内容控件（含封面首行密级）、8 张表格、12 组功能区（含独立“检查”组）。
- **样式覆盖**：两版各 207 个包内显式样式，正文、页眉页脚、脚注和尾注中显式引用的样式均有规则映射，详见[覆盖统计](95-rule-coverage.md)。

## 近期核心改动

### 1. 规则与单一真源收敛
- 修正两版规则 YAML 中陈旧的 `captions.appendixFigure/appendixTable/appendixEquation` 字段与研究生 `committeeList.layout: borderlessTable`，移除明确不做的 `englishFigure`/`englishTable`。
- 对齐 `configs/implementation-map.yaml` 的 `fallback`；`src/build/docx/builder.py` 的 `STYLE_NAMES` 与 `src/build/docx/postprocess.py` 的 `BASE_MAP` 及格式数值全部从规则与映射动态派生，消除手工双份维护。

### 2. 核心 VBA 缺陷修复
- **学位分类**：修复 `src/build/degree_catalog.py` 生成 `CoverIsProfessionalCategory` 时因 VBA `Select Case` 不贯通导致 24/25 个专业学位返回 `False` 的缺陷。
- **章级分节与更新域**：`ApplyHeadingStyleByName` 对章级标题自动前置下一页分节符（幂等、保留段内书签，并配置新节页码续接与研究生页眉 `STYLEREF`）；`UpdateAllFieldsNow` 更新全部 `TablesOfContents` 和全部 `TablesOfFigures`（含插图清单与附表清单），并调用 `NormalizeTablesOfFigures` 清除 Word 运行时重加的缩进与段距。
- **公式 / 题注 / 文献 / 封面 / 检查 / 导出**：
  - `modFormula.bas` 修复非文末段插入行间公式定位错位、交叉引用右括号 `)` 落入域内、中文“式”误套 XITS Math，并接通 `StartUndo`/`FinishUndo`（修正 `Application.Undo` → `ActiveDocument.Undo 1`）。
  - `modCaption.bas` 题注重跑保留原书签名，引用按段内书签绑定防重号错绑，表前插段改为 O(1)。
  - `modCitation.bas` 排除个人成果列表条目避免与 `[1]` 撞号，修复 `GetReferenceNumber` 误读 `[J]`/`[M]` 及脚注直接缩进覆盖。
  - `modCover.bas` 与 `ThisDocument-graduate.txt` 构建期预写 `THU_DEGREE_APPLIED` 消除首次点击标脏，锁定控件改写状态栏，可选导师行开关合并为原子撤销，`FindCC` 改用 `SelectContentControlsByTag`，`OwnsDocument` 忽略路径大小写。
  - `modCheck.bas` 兼容英文 Word、纳入脚注 `REF`、跳过无框线图片容器表、未引用提示附带题注预览。
  - `modExport.bas` 用纯 VBA `HasEmbeddedRibbon()` 使正常稿零子进程，误嵌功能区改用临时 `.ps1` 文件，临时文件放 `%TEMP%` 并拦截 OneDrive 等云端 URL 路径。
  - **恢复独立“检查”组与半成品论文一键修复**（`modCheck.bas` + 新增 `modRepair.bas`）：在“引用”与“导出”间新增“检查”组（共 12 组），含“检查”大按钮（`FileDocumentInspect`，升级为 5 选项卡：图注/表注/引用/格式规范/未引用提示，支持“复制报告(C)”一键复制）与“一键修复”大菜单（`AutoFormat`，含“批量修复向导…”及 6 项专题修复）；页面检测通过 `DetectStandardPageSectionIndex` 跳过封面并覆盖摘要至后置全部规范节，表格检测与 `FormatThreeLineTableCore` 覆盖直接非三线框线及全部单元格样式；向导通过 `ScanRepairItems()` **仅列出不一致项并明确标明当前样式/设置与规范差异**（已合规项不显示，含可选的“正文直接格式[含字体/字号/字色覆盖]”与“标题手写编号”项，默认不勾选），单次 `UndoRecord` 支持 `Ctrl+Z` 撤销。
  - 交互与原子撤销加固：`InsertFootnote` 自动将光标送入脚注区半宽空格之后，`UpdateAllFieldsNow` 补充刷新脚注域；`CaptionTitleFromContext` 剥离已有题注前缀使重击图/表/子图注幂等；`InsertInlineFormula` 用 `FindOMathNear` 定位新建公式并消除 `WordOpenXML` 序列化；`InsertFigureCaption`/`InsertTableCaption`/`InsertSubfigureCaption`/`ApplyHeadingStyleByName`/`InsertSectionHeading`/`InsertDisplayFormulaPlain`/`InsertBlockCode`/`InsertSymbolEntry`/`InsertFootnote` 全部纳入单次 `UndoRecord`；`frmPicker` 增加多选全选/全不选、水平滚动条及底部折行完整预览区；`IsAchievementEntry` 统一改为正向查找。

### 3. 长文档性能优化
- **五类交叉引用扫描**：章节、图注、表注、公式、文献统一改为 `modMain.CollectStyleParagraphs()` 正向按样式 `Range.Find` + 内存排序，跳过非目标正文段；`IsAppendixAt` 与 `RefreshAppendixSequences` 改为正向按样式 `Find` 及附录区间 `doc.Range(aStart, aEnd).Fields`，规避 Word 反向样式 Find 的性能退化；`BuiltInStylePrimaryName` 按文档缓存。
- **热路径减负**：`IsFormulaParagraph` 改判 `OMaths(1).Type = wdOMathDisplay` 消除 `WordOpenXML` 序列化；`RunInsertFormulaReference` 与 `ShowCitationDialog` 合并为单次遍历；`IsAchievementEntry` 与 `CitationTargetExists` 增加列表/ID 缓存；`InsertCitationGroup` 仅格式化新域；`ThisDocument-graduate.txt` 在正文区对 `WindowSelectionChange` 短路；`UpdateAllFieldsNow` 跳过 `LinkToPrevious` 页眉页脚；`RestartSubfigureAtSelection` 局部刷新子图注域；`modPicker.bas` 改为倍增扩容。
- **实测回归**：`test_cross_ref_scan_long_document` 在 2,000+ 段长文档上一次性执行五类扫描与附录判定，总耗时 0.844 秒。

### 4. 构建防呆与代码精简
- 新增 `src/build/vbe_guard.py`，在构建期触发 VBE 全工程编译并在构建/测试期间自动捕获并关闭任何 VBE/Word 弹窗；所有 `word.Quit()` 改为 `word.Quit(0)`。
- 模块与目录重组：`src/` 顶层仅保留 `build_dotm.py` 与 `validate_rules.py` 两个 CLI 入口；DOCX 管线归入 `src/build/docx/`（将 `build_docx.py` 拆分为 `xml_helpers.py` + `builder.py`，移入 `postprocess.py` / `finalize.py` / `hyphenation.py` / `style_presentation.py`）；`office_metadata.py` 移入 `src/build/`；功能区 XML 与图标映射归入 `src/dotm/ribbon/`；`modMain.bas` 拆分为 `modMain.bas`、`modStructure.bas`、`modFormat.bas`；测试拆分为 `test_rules_and_project`、`test_docx_contract`、`test_macros`、`test_export`、`test_word_layout` 五个模块。
- `tests/support.py::ensure_dotm` 改为向 `output/checks/` 构建临时测试模板，绝不覆写正式 `output/` 交付物，并纳入 `forms.json` 与 `assets/` 时间戳。

## 关键架构约定

- **断字与词内换行**：两版默认开启自动断字（连续上限 2、全大写词不拆），所有样式与段落均写入 `w:wordWrap=1`（对应规则 `wordWrap: false`，禁止西文词内换行）；行间代码、公式和两种参考文献关闭自动断字，长 URL 保持原文。Word 另存 DOTM 省略的重复属性由包后处理写回。
- **编号间隔**：章、节及附录自动编号末尾自带一个全角空格，标题文字不放前导空格，页眉直接沿用。
- **学位目录与封面**：按指南附录 C（11 门类）、D（59 学科）、F（33 专业学位名称/层次组合）共 55 个学位选项，`discipline_awards` 补充跨门类授予关系，专业领域留空手填（不沿用附录 G 旧领域）。中文作者区固定 6 行高，切换学位类型保留已填内容；英文 `in` 为独立段落普通文字，下一段 `英文学科` 仅含学科名。授权说明保留“包括但不限于”，研究生密级切换同步公开/涉密声明短语。
- **保留的封面尺寸**：本科封面宽 14.8 cm（与版心同宽），密级在版心顶部独立行（14 pt 黑体、行高 18.2 pt），页眉留空并使用“页眉”样式，日期约距页顶 680.5 pt；研究生中文标题距页顶 6 cm 起排，密级在首节独立页眉左侧。两版密级默认空白，示例均为 `秘密★5年`。
- **续表策略**：续表按钮、生成入口及测试入口已移除，跨页表格仅重复表头并保持表题/表头/首行同页；只读检查仍通过 `IsContinuedTableCaption` 识别旧稿续表。
- **字体与依赖**：公式按项目指定采用 XITS Math 12 pt、最小值行距 20 pt（README 已提供字体下载链接）。Python 依赖以 `requirements.txt` 为准：PDF 清理依赖 `pypdf>=7.1` 的 `keep_initial_header`，VBA 清理兼容 `pyOpenVBA` 6.6 系列。临时产物放 `output/checks/`。

## 维护入口

| 改动 | 入口 |
| --- | --- |
| 示例文字 | `src/build/content/examples.py`、`appendix.py` 及变体前后置章节 |
| 自动编号与断字 | 两版规则的 `numbering`、`pageSetup.hyphenation` 和段落格式；`src/build/docx/hyphenation.py` 共用 |
| 学位与封面 | `configs/degree-options.yaml`、`src/build/degree_catalog.py`、`modCover.bas`、研究生 `ThisDocument` |
| 停用续表 | `modCaption.bas` 仅保留 `IsContinuedTableCaption` 只读识别；不恢复生成入口 |
| 回归 | `tests/test_rules_and_project.py`、`tests/test_docx_contract.py`、`tests/test_macros.py`、`tests/test_export.py`、`tests/test_word_layout.py` |

## 不做与暂缓

详见 [`80-dotm.md#不做的事情`](80-dotm.md#不做的事情) 与 [打印与装订](../../docs/01-快速入门.md#打印与装订)。

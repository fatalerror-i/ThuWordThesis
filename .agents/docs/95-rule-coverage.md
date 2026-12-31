# 规则覆盖情况

统计范围为两版 DOTM 中的正文、页眉、页脚、脚注和尾注；按 `w:pStyle`、`w:rStyle`、`w:tblStyle` 的引用查找 `styles.xml` 内的 `w:name`，再与 `implementation-map.yaml` 比对。不按 `styleId` 固定值匹配。

| 变体 | 包内显式样式 | 内容显式引用的样式 | 引用但无规则映射 | 规则样式未被显式引用 |
| --- | --- | --- | --- | --- |
| 研究生 | 207 | 58 | 0 | 2 |
| 本科 | 207 | 53 | 0 | 7 |

规则共60个样式键。未显式引用的样式包括默认段落、备用题注、封面变体及用户按需使用的样式；不代表样式缺失。默认段落不一定写 `w:pStyle`，因此本统计不计其隐式使用。

标题替换名由 `w:aliases` 保存，与内置样式仍为同一对象，不增加样式数量。Word 对象模型的 `Styles.Count` 还包括潜在内置样式，与包内显式样式数不是同一指标。

复验先运行 `python src/validate_rules.py --all`，构建两版后运行 `python -m unittest tests.test_rules_and_project tests.test_docx_contract -v`。内容、样式或后处理改变后重新统计本表；自动化静态检查负责确认规则样式存在、继承和推荐显示正确。

"""Word COM 排版呈现测试：样式别名与推荐排序、自动断字、长 URL 与表格跨页同页。"""

from __future__ import annotations

import hashlib
import unittest
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn
from lxml import etree

from tests.support import BASE_COUNTS, WordDotmTest, product_paths


class _StylePresentationChecks:
    def test_hyphenation_defaults_and_style_exceptions_survive_reopening(self) -> None:
        self.doc.Close(0)
        self.doc = self.app.Documents.Add(Template=str(self.doc_path), Visible=False)
        path = self.tmpdir / "hyphenation.docx"
        self.doc.SaveAs2(FileName=str(path), FileFormat=12, AddToRecentFiles=False)
        self.doc.Close(0)
        self.doc = self.app.Documents.Open(str(path), AddToRecentFiles=False)
        self.assertTrue(self.doc.AutoHyphenation)
        self.assertTrue(self.app.CommandBars.GetPressedMso("HyphenationAutomatic"))
        self.assertFalse(self.app.CommandBars.GetPressedMso("HyphenationNone"))
        self.assertFalse(self.doc.HyphenateCaps)
        self.assertEqual(self.doc.ConsecutiveHyphensLimit, 2)
        # Word 的实际排版中，COM 的 -1 对应按词换行，0 会在字符间拆词。
        for first in self.doc.StoryRanges:
            story = first
            while story is not None:
                self.assertEqual(story.ParagraphFormat.WordWrap, -1, story.StoryType)
                story = story.NextStoryRange
        # 检查 Word 实际提供的全部样式，包括未使用和隐式内置样式。
        for style in self.doc.Styles:
            if style.Type in (2, 4):  # 字符/编号定义不提供 ParagraphFormat；包内定义由静态测试覆盖。
                continue
            self.assertEqual(style.ParagraphFormat.WordWrap, -1, style.NameLocal)
        exceptions = {"行间代码", "公式", "参考文献条目", "参考文献条目（著者出版年）"}
        for name in ("正文", "章标题（有编号）", "一级节标题", "表格文字", "脚注文本", *exceptions):
            with self.subTest(style=name):
                paragraph = self.doc.Paragraphs.Add()
                paragraph.Range.Text = "Automatically formatted English text."
                paragraph.Style = self.doc.Styles(name)
                self.assertEqual(bool(paragraph.Format.Hyphenation), name not in exceptions)
                self.assertEqual(paragraph.Format.WordWrap, -1, name)
        # 正文即使含URL，也仅沿用正文样式，不因内容改变断字设置。
        paragraph = self.doc.Paragraphs.Add()
        paragraph.Range.Text = "https://example.org/resource"
        paragraph.Style = self.doc.Styles("正文")
        self.assertTrue(paragraph.Format.Hyphenation)
        self.assertEqual(paragraph.Format.WordWrap, -1)

    def test_western_words_move_to_next_line_without_midword_wrapping(self) -> None:
        workspace = self.doc.Sections.Last.PageSetup
        text = "例文 approximation communication"
        paragraph = self.doc.Paragraphs.Add()
        paragraph.Range.Text = text
        paragraph.Style = self.doc.Styles("正文")
        paragraph.Range.Font.Name = "Calibri"
        paragraph.Range.Font.Size = 10
        paragraph.Range.LanguageID = 1033
        paragraph.Format.FirstLineIndent = 0
        paragraph.Format.LeftIndent = 0
        paragraph.Format.RightIndent = (
            workspace.PageWidth - workspace.LeftMargin - workspace.RightMargin - workspace.Gutter - 92
        )
        # 暂停此测试段的自动断字，以区分正常断字和无连字符的拆词。
        paragraph.Format.Hyphenation = False
        self.doc.Repaginate()
        start = paragraph.Range.Start
        line_numbers = [self.doc.Range(start + i, start + i).Information(10) for i in range(len(text))]
        first = text.index("approximation")
        last = first + len("approximation") - 1
        self.assertGreater(line_numbers[first], line_numbers[0], line_numbers)
        self.assertEqual(line_numbers[first], line_numbers[last], line_numbers)

    def test_native_heading_styles_supply_separator_and_appendix_references(self) -> None:
        styles = ("章标题（有编号）", "一级节标题", "二级节标题", "三级节标题",
                  "附录标题", "附录一级节标题", "附录二级节标题", "附录三级节标题")
        for style in styles:
            paragraph = self.doc.Paragraphs.Add()
            paragraph.Range.Text = "手动新增标题"
            paragraph.Style = self.doc.Styles(style)
            level = paragraph.Range.ListFormat.ListLevelNumber
            definition = paragraph.Range.ListFormat.ListTemplate.ListLevels(level)
            self.assertTrue(definition.NumberFormat.endswith("　"), (style, definition.NumberFormat))
            self.assertEqual(paragraph.Range.Text.strip(), "手动新增标题")
            self.assertFalse(paragraph.Range.Text.startswith("　"))
        for style in styles[4:]:
            self.assertTrue(self.run_macro("IsChapterReferenceStyle", style))

    def test_long_url_preserves_text_without_midword_wrapping(self) -> None:
        url = "https://example.org/" + "a" * 240 + "/resource"
        for style in ("参考文献条目", "参考文献条目（著者出版年）"):
            paragraph = self.doc.Paragraphs.Add()
            paragraph.Range.Text = url
            paragraph.Style = self.doc.Styles(style)
            self.doc.Repaginate()
            self.assertEqual(paragraph.Format.WordWrap, -1, style)
            self.assertFalse(paragraph.Format.Hyphenation, style)
            self.assertEqual(paragraph.Range.Text.rstrip("\r"), url)

    def test_check_table_header_stays_with_first_data_row(self) -> None:
        self.doc.Repaginate()
        for table in self.doc.Tables:
            if not table.Range.Text.startswith("检查项\r"):
                continue
            first = table.Rows(1).Range.Duplicate
            first.Collapse(1)
            data = table.Rows(2).Range.Duplicate
            data.Collapse(1)
            self.assertEqual(first.Information(3), data.Information(3))

    def test_style_presentation_after_reopening_new_document(self) -> None:
        self.doc.Close(0)
        self.doc = self.app.Documents.Add(Template=str(self.doc_path), Visible=False)
        draft = self.tmpdir / "draft.docx"
        self.doc.SaveAs2(FileName=str(draft), FileFormat=12, AddToRecentFiles=False)
        self.doc.Close(0)
        self.doc = self.app.Documents.Open(str(draft), AddToRecentFiles=False)
        self.doc.FormattingShowFilter = 5  # wdShowFilterFormattingRecommended
        self.doc.StyleSortMethod = 1  # wdStyleSortRecommended

        styles = self.doc.Styles
        for alias in ("章标题（有编号）", "一级节标题", "二级节标题", "三级节标题",
                      "目录一级条目", "目录二级条目", "目录三级条目", "清单条目", "明显强调",
                      "列表编号1", "列表编号2", "列表编号3",
                      "列表项目符号1", "列表项目符号2", "列表项目符号3"):
            style = styles(alias)
            self.assertTrue(style.BuiltIn, alias)
            self.assertIn(alias, style.NameLocal.split(","))
        cover = styles("封面作者信息")
        table = styles("三线表")
        hidden_heading = styles(-6)  # wdStyleHeading5
        self.assertEqual(sum(bool(style.QuickStyle) for style in styles), 22)
        self.assertLess(styles(-1).Priority, styles(-2).Priority)
        self.assertLess(styles("图注").Priority, cover.Priority)
        self.assertLess(cover.Priority, hidden_heading.Priority)
        # Word 的 COM Visibility 在写回文件后对应 w:semiHidden 的布尔值。
        self.assertFalse(cover.Visibility)
        self.assertFalse(cover.QuickStyle)
        self.assertFalse(table.Visibility)
        self.assertEqual(table.Type, 3)  # wdStyleTypeTable
        for name in ("列表编号", "列表项目符号"):
            for suffix in ("", " 2", " 3"):
                style = styles(name + suffix)
                self.assertTrue(style.QuickStyle, style.NameLocal)
                self.assertEqual(style.Priority, 25)

        self.doc.Paragraphs.Last.Style = hidden_heading
        self.assertTrue(hidden_heading.Visibility)
        self.assertFalse(hidden_heading.UnhideWhenUsed)
        self.assertFalse(hidden_heading.QuickStyle)


class GraduateStylePresentationTest(_StylePresentationChecks, WordDotmTest):
    variant = "graduate"


class UndergraduateStylePresentationTest(_StylePresentationChecks, WordDotmTest):
    variant = "undergraduate"


if __name__ == "__main__":
    unittest.main(verbosity=2)

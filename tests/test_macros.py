"""Word COM 宏交互单元测试：封面联动、公式、题注、引用、检查与一键修复。"""

from __future__ import annotations

import hashlib
import unittest
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn
from lxml import etree

from tests.support import BASE_COUNTS, WordDotmTest, product_paths


class _AppendixSequenceChecks:
    def test_second_appendix_restarts_formula_figure_and_table_numbers(self) -> None:
        from pythoncom import VT_DISPATCH
        from win32com.client import VARIANT

        doc = self.doc
        end = doc.Content.End - 1
        labels = (("图一", "附录图"), ("表一", "附录表"), ("图二", "附录图"), ("表二", "附录表"))
        doc.Range(end, end).InsertAfter("\r第二份附录\r\r" + "\r".join(text for text, _ in labels))
        heading = next(p for p in doc.Paragraphs if p.Range.Text.strip() == "第二份附录")
        heading.Range.Select()
        self.assertTrue(self.run_macro("ApplyHeadingStyleByName", "附录标题"))
        self.assertIn("B", heading.Range.ListFormat.ListString)

        heading.Next().Range.Select()
        self.run_macro("RunNormalizeFormula", VARIANT(VT_DISPATCH, None), True)
        for text, label in labels:
            paragraph = next(p for p in doc.Paragraphs if p.Range.Text.strip() == text)
            end = paragraph.Range.End - 1
            doc.Fields.Add(doc.Range(end, end), -1, f"SEQ {label} \\* ARABIC \\s 1", False)
        self.run_macro("UpdateAllFieldsNow")

        formula = next(p for p in doc.Paragraphs
                       if p.Range.Start >= heading.Range.End and p.Range.OMaths.Count)
        self.assertEqual([f.Result.Text.strip() for f in formula.Range.Fields], ["B", "1"])
        for label in ("附录图", "附录表"):
            results = [f.Result.Text.strip() for f in doc.Fields
                       if f.Code.Start > heading.Range.End and f.Code.Text.strip().startswith(f"SEQ {label} ")]
            self.assertEqual(results, ["1", "2"], label)


class _CoverSecurityChecks:
    """密级切换与标题行数变化不移动后续信息。"""

    def test_security_header_does_not_move_cover(self) -> None:
        header = self.doc.Sections(1).Headers(1)
        self.assertEqual(header.Range.Text.strip(), "")
        if self.variant == "undergraduate":
            security = self.doc.Tables(1).Range.Cells(1).Range
            self.assertEqual(header.Range.ContentControls.Count, 0)
        else:
            security = header.Range
        self.assertEqual(security.ParagraphFormat.Alignment, 0)
        self.assertEqual(security.ContentControls.Count, 1)
        body = self.doc.Content.Text
        self.doc.Repaginate()
        pages = self.doc.ComputeStatistics(2)

        def positions():
            return [cell.Range.Information(6) for cell in self.doc.Tables(1).Range.Cells]

        before = positions()
        if self.variant == "undergraduate":
            # logo 顶部留白参考 ThuThesis，作者与日期位置参考官方本科示例。
            logo_top = self.doc.InlineShapes(1).Range.Information(6)
            self.assertAlmostEqual(logo_top - self.doc.Sections(1).PageSetup.TopMargin, 39.2, delta=0.75)
            for tag, expected in (("系别", 473.2), ("成文日期", 680.5)):
                cc = self.doc.SelectContentControlsByTag(tag)(1)
                self.assertAlmostEqual(cc.Range.Information(6), expected, delta=1)
            self.assertEqual(self.doc.Sections(1).Range.Characters.Last.Information(3), 1)
        for expected in ("秘密★5年", "", "秘密★5年"):
            self.assertEqual(self.run_macro("TestCoverSecurityClick"), expected)
            self.doc.Repaginate()
            self.assertEqual(security.Text.strip("\r\x07"), expected)
            self.assertEqual(security.ContentControls.Count, 1 if expected else 0)
            content = self.doc.Content.Text
            if self.variant == "undergraduate" and expected:
                content = content.replace(expected, "", 1)
            # Word 首次编辑表格控件时会补齐空单元格的段落结束标记。
            normalize = lambda text: text.replace("\r", "").replace("\x07", "").replace("，不包含涉及国家秘密的内容", "")
            self.assertEqual(normalize(content), normalize(body))
            if self.variant == "graduate":
                self.assertEqual("不包含涉及国家秘密的内容" in content, not bool(expected))
            self.assertEqual(self.doc.ComputeStatistics(2), pages)
            self.assertEqual(positions(), before)
            for section in list(self.doc.Sections)[1:]:
                self.assertNotIn("秘密★5年", section.Headers(1).Range.Text)

        title = self.doc.SelectContentControlsByTag("论文题目")(1)
        for text in ("模板标题", "模板标题\v第二行标题"):
            title.Range.Text = text
            self.doc.Repaginate()
            self.assertEqual(positions(), before)
            if self.variant == "graduate":
                first = title.Range.Duplicate
                first.End = first.Start + 1
                self.assertAlmostEqual(first.Information(6), self.doc.Sections(1).PageSetup.TopMargin, delta=0.3)


class GraduateMacroTest(_CoverSecurityChecks, _AppendixSequenceChecks, WordDotmTest):
    """研究生模板宏单元：公式、引用、封面级联、交互、题注与样式。"""

    def test_degree_switch_then_repeated_refresh_keeps_author_information(self) -> None:
        from pythoncom import VT_DISPATCH
        from win32com.client import VARIANT
        controls = self.doc.SelectContentControlsByTag
        null = VARIANT(VT_DISPATCH, None)
        self.run_macro("ToggleAssociateSupervisor", null)
        self.run_macro("ToggleCoSupervisor", null)
        tags = ("培养单位", "研究生（专业学位改为申请人）", "指导教师",
                "副指导教师（可选）", "联合指导教师（可选）")
        values = {tag: "示例信息" + str(i) for i, tag in enumerate(tags)}
        for tag, value in values.items():
            controls(tag)(1).Range.Text = value
        for degree in ("工学博士学位", "金融硕士专业学位", "资源与环境博士专业学位", "工学硕士学位"):
            with self.subTest(degree=degree):
                cc = controls("学位类别")(1)
                cc.Range.Select()
                next(entry for entry in cc.DropdownListEntries if entry.Text == degree).Select()
                # 不先离开下拉框；直接调用功能区实际入口，再连续刷新。
                for _ in range(3):
                    self.run_macro("RefreshCover", null)
                    cell = controls("培养单位")(1).Range.Cells(1)
                    for tag, value in values.items():
                        self.assertEqual(controls(tag).Count, 1, tag)
                        self.assertEqual(controls(tag)(1).Range.Text, value)
                        self.assertTrue(controls(tag)(1).Range.InRange(cell.Range))
                    self.assertEqual(cell.Range.Paragraphs.Count, 6)

    def test_author_rebuild_failure_restores_original_information(self) -> None:
        import sys
        sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
        try:
            from build_dotm import Vbom
        finally:
            sys.path.pop(0)
        controls = self.doc.SelectContentControlsByTag
        before = controls("培养单位")(1).Range.Cells(1).Range.Text
        # 只向当前临时副本注入故障：第一行已重建、第二行开始前失败。
        with Vbom():
            module = self.doc.VBProject.VBComponents("modCover").CodeModule
            source = module.Lines(1, module.CountOfLines)
            marker = 'FillSupervisorRow cell.Range.Paragraphs(row), LABEL_AUTHOR, TAG_AUTHOR_CN, values(2)'
            self.assertIn(marker, source)
            source = source.replace(marker, 'Err.Raise vbObjectError + 999, "test", "模拟控件创建失败"', 1)
            module.DeleteLines(1, module.CountOfLines)
            module.AddFromString(source)
        controls("学位类别")(1).Range.Select()
        self.run_macro("TestCoverSelectDegree", "金融硕士专业学位")
        self.assertEqual(controls("培养单位")(1).Range.Cells(1).Range.Text, before)
        for tag in ("培养单位", "学科（专业学位改为专业领域）", "研究生（专业学位改为申请人）", "指导教师"):
            self.assertEqual(controls(tag).Count, 1, tag)

    def test_english_discipline_prefix_is_separate_and_survives_switching(self) -> None:
        controls = self.doc.SelectContentControlsByTag
        cc = controls("英文学科")(1)
        self.assertEqual(cc.Range.Text, "Computer Science and Technology")
        self.assertEqual(cc.Range.Paragraphs.Count, 1)
        prefix = cc.Range.Paragraphs(1).Previous()
        self.assertEqual(prefix.Range.Text.strip("\r\x07"), "in")
        self.assertEqual(prefix.Range.ContentControls.Count, 0)
        self.assertTrue(self.run_macro("TestCoverSelectDegree", "金融硕士专业学位"))
        self.assertEqual(prefix.Range.Text.strip("\r\x07"), "")
        self.assertTrue(self.run_macro("TestCoverSelectDegree", "工学硕士学位"))
        cc = controls("英文学科")(1)
        self.assertEqual(cc.Range.Text, "Computer Science and Technology")
        self.assertNotIn("\x0b", cc.Range.Text)
        self.assertEqual(cc.Range.Paragraphs(1).Previous().Range.Text.strip("\r\x07"), "in")

    def test_degree_change_preserves_author_controls_while_dropdown_selected(self) -> None:
        controls = self.doc.SelectContentControlsByTag
        tags = ("培养单位", "学科（专业学位改为专业领域）", "研究生（专业学位改为申请人）", "指导教师")
        before = {tag: (controls(tag)(1).ID, controls(tag)(1).Range.Text) for tag in tags}
        for degree in ("工学博士学位", "工学硕士学位", "文学硕士学位"):
            with self.subTest(degree=degree):
                controls("学位类别")(1).Range.Select()
                self.assertTrue(self.run_macro("TestCoverSelectDegree", degree))
                for tag in tags:
                    self.assertEqual(controls(tag).Count, 1, tag)
                    self.assertEqual((controls(tag)(1).ID, controls(tag)(1).Range.Text), before[tag])

    def test_degree_event_updates_english_without_leaving_dropdown(self) -> None:
        controls = self.doc.SelectContentControlsByTag
        for degree, english in (("工学博士学位", "Doctor of Philosophy"),
                                ("文学硕士学位", "Master of Arts"),
                                ("金融硕士专业学位", "Master of Finance"),
                                ("工学硕士学位", "Master of Science")):
            with self.subTest(degree=degree):
                cc = controls("学位类别")(1)
                cc.Range.Select()
                next(entry for entry in cc.DropdownListEntries if entry.Text == degree).Select()
                # 确认选择后选区收拢，仍在学位控件内；不调用级联测试入口。
                caret = cc.Range.Duplicate
                caret.Collapse(1)
                caret.Move(1, 1)
                caret.Select()
                self.assertEqual(controls("英文学位名称")(1).Range.Text, english)
                self.assertTrue(self.app.Selection.InRange(cc.Range))
                self.assertEqual(controls("研究生（专业学位改为申请人）")(1).Range.Text, "薛瑞尼")

    def test_optional_supervisors_are_anchored_when_cover_control_selected(self) -> None:
        from pythoncom import VT_DISPATCH
        from win32com.client import VARIANT
        controls = self.doc.SelectContentControlsByTag
        null = VARIANT(VT_DISPATCH, None)
        tags = ("培养单位", "学科（专业学位改为专业领域）", "研究生（专业学位改为申请人）", "指导教师")
        before = {tag: controls(tag)(1).Range.Text for tag in tags}
        for selection in ("学位类别", *tags, "body"):
            with self.subTest(selection=selection):
                if selection == "body":
                    self.doc.Range(self.doc.Content.End - 1, self.doc.Content.End - 1).Select()
                else:
                    controls(selection)(1).Range.Select()
                self.run_macro("ToggleCoSupervisor", null)
                self.run_macro("ToggleAssociateSupervisor", null)
                cell = controls("培养单位")(1).Range.Cells(1)
                assoc = controls("副指导教师（可选）")
                co = controls("联合指导教师（可选）")
                self.assertEqual(assoc.Count, 1)
                self.assertEqual(co.Count, 1)
                self.assertTrue(assoc(1).Range.InRange(cell.Range))
                self.assertTrue(co(1).Range.InRange(cell.Range))
                self.assertLess(controls("指导教师")(1).Range.End, assoc(1).Range.Start)
                self.assertLess(assoc(1).Range.End, co(1).Range.Start)
                self.assertEqual(cell.Range.Paragraphs.Count, 6)
                for tag in tags:
                    self.assertEqual(controls(tag)(1).Range.Text, before[tag])
                self.run_macro("ToggleAssociateSupervisor", null)
                self.run_macro("ToggleCoSupervisor", null)

    def test_cover_rebuild_checks_locked_controls_before_deleting_data(self) -> None:
        controls = self.doc.SelectContentControlsByTag
        author = controls("研究生（专业学位改为申请人）")(1)
        author.LockContentControl = True
        before = self.doc.SelectContentControlsByTag("培养单位")(1).Range.Cells(1).Range.Text
        controls("学位类别")(1).Range.Select()
        self.run_macro("TestCoverSelectDegree", "金融硕士专业学位")
        self.assertEqual(controls("研究生（专业学位改为申请人）")(1).Range.Text, "薛瑞尼")
        self.assertEqual(controls("培养单位")(1).Range.Cells(1).Range.Text, before)

    def test_degree_events_in_new_document_and_reopened_writing_copy(self) -> None:
        template = str(self.doc_path)
        self.doc.Close(False)
        self.doc = self.app.Documents.Add(Template=template, Visible=False)
        for reopen, degree, english in ((False, "工学博士学位", "Doctor of Philosophy"),
                                        (True, "文学硕士学位", "Master of Arts")):
            with self.subTest(reopen=reopen):
                if reopen:
                    path = self.tmpdir / "cover-writing-copy.docx"
                    self.doc.SaveAs2(FileName=str(path), FileFormat=12, AddToRecentFiles=False)
                    self.doc.Close(False)
                    self.doc = self.app.Documents.Open(str(path), AddToRecentFiles=False)
                controls = self.doc.SelectContentControlsByTag
                cc = controls("学位类别")(1)
                cc.Range.Select()
                next(entry for entry in cc.DropdownListEntries if entry.Text == degree).Select()
                caret = cc.Range.Duplicate
                caret.Collapse(1)
                caret.Move(1, 1)
                caret.Select()
                self.assertEqual(controls("英文学位名称")(1).Range.Text, english)
                self.assertEqual(controls("研究生（专业学位改为申请人）")(1).Range.Text, "薛瑞尼")

    def test_cover_events_ignore_unrelated_documents(self) -> None:
        # 先启动模板事件接收器，再在不关联此模板的文档中使用同名控件。
        self.doc.SelectContentControlsByTag("学位类别")(1).Range.Select()
        unrelated = self.app.Documents.Add(Visible=False)
        try:
            unrelated.Activate()
            unrelated.Range(0, 0).Select()
            degree = unrelated.ContentControls.Add(4, unrelated.Range(0, 0))
            degree.Tag = "学位类别"
            degree.DropdownListEntries.Add("工学博士学位").Select()
            unrelated.Content.InsertAfter("\r保留的文字")
            before = unrelated.Content.Text
            degree.Range.Select()
            unrelated.Range(unrelated.Content.End - 1, unrelated.Content.End - 1).Select()
            self.assertEqual(unrelated.Content.Text, before)
            self.assertEqual(unrelated.ContentControls.Count, 1)
        finally:
            unrelated.Close(False)

    def test_cover_type_transitions_preserve_names_and_english_fields(self) -> None:
        controls = self.doc.SelectContentControlsByTag
        academic = controls("英文学科")(1).Range.Text
        author = controls("研究生（专业学位改为申请人）")(1).Range.Text
        self.assertTrue(self.run_macro("TestCoverSelectDegree", "金融硕士专业学位"))
        self.assertEqual(controls("学科（专业学位改为专业领域）").Count, 0)
        self.assertEqual(controls("英文学科")(1).Range.Text.strip(), "")
        self.assertTrue(self.run_macro("TestCoverSelectDegree", "资源与环境硕士专业学位"))
        self.assertEqual(controls("学科（专业学位改为专业领域）").Count, 1)
        controls("英文专业领域")(1).Range.Text = "(Environmental Engineering)"
        self.assertTrue(self.run_macro("TestCoverSelectDegree", "金融硕士专业学位"))
        self.assertEqual(controls("英文专业领域")(1).Range.Text.strip(), "")
        self.assertTrue(self.run_macro("TestCoverSelectDegree", "资源与环境硕士专业学位"))
        self.assertEqual(controls("英文专业领域")(1).Range.Text, "(Environmental Engineering)")
        self.assertTrue(self.run_macro("TestCoverSelectDegree", "工学硕士学位"))
        self.assertEqual(controls("英文学科")(1).Range.Text, academic)
        self.assertEqual(controls("研究生（专业学位改为申请人）")(1).Range.Text, author)

    def test_associate_supervisor_english_row(self) -> None:
        from pythoncom import VT_DISPATCH
        from win32com.client import VARIANT
        null = VARIANT(VT_DISPATCH, None)
        self.run_macro("ToggleAssociateSupervisor", null)
        cc = self.doc.SelectContentControlsByTag("指导教师（英文）")(1)
        self.assertIn("Associate Supervisor:", cc.Range.Text)
        cc.Range.Text = cc.Range.Text.replace("Professor ×××", "Professor Example")
        self.run_macro("ToggleCoSupervisor", null)
        self.assertIn("Professor Example", cc.Range.Text)
        self.run_macro("ToggleCoSupervisor", null)
        self.assertIn("Professor Example", cc.Range.Text)
        self.run_macro("ToggleAssociateSupervisor", null)
        self.assertNotIn("Associate Supervisor:", cc.Range.Text)

    def test_template_check(self) -> None:
        """检查宏应核对题注、引用与格式规范，且不因长文档卡死。"""
        result = self.run_macro("TestTemplateCheck")
        self.assertEqual(result, "图注=0|表注=0|引用=0|格式=0|提示=1")  # 表4.3由范围引用涵盖
        long_result = self.run_macro("TestCheckLong", 2000)
        elapsed = float(long_result.split("elapsed=")[1].split("|")[0])
        self.assertLess(elapsed, 3.0, long_result)

    def test_cross_ref_scan_long_document(self) -> None:
        """2000+ 段长文档下，五类交叉引用扫描与附录区间判定应在 2 秒内完成且命中完整。"""
        result = self.run_macro("TestCrossRefScanLong", 2000)
        self.assertTrue(result.startswith("elapsed="), result)
        kv = dict(part.split("=", 1) for part in result.split("|"))
        self.assertLess(float(kv["elapsed"]), 2.0, result)
        self.assertGreaterEqual(int(kv["ch"]), 15, result)
        self.assertGreaterEqual(int(kv["fig"]), 2, result)
        self.assertGreaterEqual(int(kv["tab"]), 4, result)
        self.assertGreaterEqual(int(kv["eq"]), 2, result)
        self.assertGreaterEqual(int(kv["ref"]), 3, result)
        self.assertEqual(kv["appEnd"], "False", result)

    def test_reference_check_report_groups_issues_without_editing(self) -> None:
        self.doc.Content.InsertAfter("\r(a)　手写子图注")
        self.doc.Paragraphs.Last.Range.Style = "子图注"
        self.doc.Content.InsertAfter("\r表9.9　手写表注")
        self.doc.Paragraphs.Last.Range.Style = "表注"
        end = self.doc.Content.End - 1
        self.doc.Fields.Add(self.doc.Range(end, end), -1, "REF THU_MISSING", False)
        self.doc.Saved = True
        before = self.doc.Content.Text

        report = self.run_macro("TestReferenceCheckReport")

        self.assertIn("图注（含子图注） · 1 项", report)
        self.assertIn("子图注缺少编号域", report)
        self.assertIn("表注编号缺少域", report)
        self.assertIn("引用 · 1 项", report)
        self.assertIn("未引用提示（不计为错误） · 1 项", report)
        self.assertIn("图表题注未被引用：THU_TAB_0004", report)
        self.assertIn("表4.3", report)
        self.assertEqual(self.doc.Content.Text, before)
        self.assertTrue(self.doc.Saved)

    def test_display_formula_modes(self) -> None:
        """无编号=显示 OMath（有 oMathPara、无编号域/书签）；有编号=显示 OMath 且带编号。"""
        result = self.run_macro("TestDisplayFormulaModes")
        self.assertEqual(result, "ok|True|0|0|True|True|True|0|0")

    def test_appendix_formula_numbering(self) -> None:
        """附录内公式按附录字母编号（式(C.1)），引用域回指同一编号。"""
        result = self.run_macro("TestAppendixFormulaNumbering")
        self.assertNotEqual(result, "NO_APPENDIX", result)
        self.assertTrue(result.startswith("ok|"), result)
        num, has_style, bm_text, ref_text = result.split("|")[1:5]

        # 章号是附录字母，不是正文章号。
        self.assertRegex(num, r"^[A-Z]\.\d+$")
        self.assertEqual(bm_text, num)
        self.assertEqual(ref_text, num)
        self.assertEqual(has_style, "True")

    def test_formula_edit_preserves_math_and_existing_ref_target(self) -> None:
        from pythoncom import VT_DISPATCH
        from win32com.client import VARIANT

        control = VARIANT(VT_DISPATCH, None)
        doc = self.doc
        old_name = "THU_EQ_0001"
        original = doc.Bookmarks(old_name).Range.Paragraphs(1)
        original.Range.InsertParagraphBefore()
        expression = "z=f(1)+2"
        start = original.Range.Start - 1
        doc.Range(start, start).InsertAfter(expression)
        formula = doc.OMaths.Add(doc.Range(start, start + len(expression))).OMaths(1)
        formula.BuildUp()
        formula.Range.Select()
        self.run_macro("RunNormalizeFormula", control, True)
        self.run_macro("UpdateAllFieldsNow")

        old_bookmark = doc.Bookmarks(old_name)
        self.assertEqual(old_bookmark.Range.Text.strip(), "4.2")
        self.assertIn("𝑚", old_bookmark.Range.Paragraphs(1).Range.Text)
        self.assertIn("(1)", doc.Content.Text)
        reference = next(f for f in doc.Fields if f.Code.Text.strip().startswith(f"REF {old_name} "))
        self.assertEqual(reference.Result.Text.strip(), "4.2")

        old_bookmark.Range.Paragraphs(1).Range.Select()
        self.run_macro("RunNormalizeFormula", control, True)
        self.run_macro("UpdateAllFieldsNow")
        self.assertEqual(doc.Bookmarks(old_name).Range.Text.strip(), "4.2")

    def test_numbered_heading_preserves_bookmark(self) -> None:
        start = self.doc.Content.End - 1
        self.doc.Range(start, start).InsertAfter("\r示例章标题")
        paragraph = self.doc.Paragraphs.Last
        target = self.doc.Range(paragraph.Range.Start, paragraph.Range.End - 1)
        self.doc.Bookmarks.Add("THU_CH_TEST", target)
        target.Select()
        self.assertTrue(self.run_macro("ApplyHeadingStyleByName", "章标题（有编号）"))
        self.assertTrue(self.doc.Bookmarks.Exists("THU_CH_TEST"))
        self.assertEqual(paragraph.Range.Text.strip(), "示例章标题")
        self.assertFalse(paragraph.Range.Text.startswith("　"))

    def test_citation_compression(self) -> None:
        """纯函数：连续区间、逗号加空格、单值、乱序去重、空串。"""
        result = self.run_macro("TestCitationCompress")
        self.assertEqual(result, "ok|2-3|7, 9, 11-13|1|1-3|[]")

    def test_citation_merge(self) -> None:
        """多选插入一个域：连续、两条连续、非连续、重复 id 都合并成上标序号。"""
        result = self.run_macro("TestCitationMerge")
        self.assertEqual(
            result,
            "ok|连续引用：[1-3]|两条连续：[2-3]|非连续引用：[1, 3]|重复引用：[2]|再整理一次：[1-3]",
        )

    def test_citation_update_round_trip(self) -> None:
        """普通 F9 与模板更新均保留正确显示的文献编号。"""
        result = self.run_macro("TestCitationUpdateRoundTrip")
        parts = result.split("|")
        self.assertEqual(parts[0], "ok", result)
        self.assertEqual(parts[1], "更新域测试：[1]", result)
        self.assertEqual(parts[2], "更新域测试：[1]", result)
        self.assertEqual(parts[3], "更新域测试：[1]", result)

    def test_citation_freeze(self) -> None:
        """导出前冻结：引用域数量归零，显示文字保持 [1]。"""
        result = self.run_macro("TestCitationFreeze")
        self.assertEqual(result, "ok|6|0|冻结测试：[1]", result)

    def test_degree_cascade_academic(self) -> None:
        """检查学术学位级联的封面显示值。"""
        result = self.run_macro("TestCoverDegreeCascade")
        # spec §11 的期望串末尾“|”之后还有第 8 段（学科候选数），故逐字断言前 7 段。
        self.assertTrue(
            result.startswith(
                "ok|工学硕士学位|Thesis submitted to|for the degree of|Master of Science|False|True|"
            ),
            result,
        )
        # 末项=学科候选数（工学 disciplines 数量），仅断言 >0
        parts = result.split("|")
        self.assertGreater(len(parts), 7, result)
        self.assertGreater(int(parts[7]), 0, result)
        disciplines = self.doc.SelectContentControlsByTag("学科（专业学位改为专业领域）")(1)
        names = [entry.Text for entry in disciplines.DropdownListEntries]
        self.assertIn("集成电路科学与工程", names)
        self.assertIn("管理科学与工程", names)
        text = self.doc.Content.Text
        self.assertIn("学科：", text)
        self.assertNotIn("专业领域：", text)

    def test_degree_cascade_professional(self) -> None:
        """检查专业学位级联的封面显示值。"""
        result = self.run_macro("TestCoverDegreeCascadeProfessional")
        self.assertEqual(
            result,
            "ok|金融硕士专业学位|Thesis submitted to|for the professional degree of|Master of Finance|True|True|0",
        )
        text = self.doc.Content.Text
        self.assertNotIn("专业领域：", text)
        self.assertIn("申请人：", text)

    def test_degree_cascade_doctor(self) -> None:
        """检查博士学位级联的封面显示值。"""
        result = self.run_macro("TestCoverDegreeCascadeDoctor")
        self.assertEqual(
            result,
            "ok|工学博士学位|Dissertation submitted to|for the degree of|Doctor of Philosophy|True",
        )

    def test_date_cascade(self) -> None:
        """检查封面中英文日期联动。"""
        result = self.run_macro("TestCoverDateCascade")
        self.assertEqual(result, "ok|二〇二六年十月|October, 2026|True")

    def test_refresh_cover(self) -> None:
        """检查刷新封面后学位与日期取值。"""
        result = self.run_macro("TestCoverRefresh")
        self.assertEqual(
            result,
            "ok|金融硕士专业学位|for the professional degree of|Master of Finance|二〇二七年三月|March, 2027",
        )

    def test_toggle_supervisor_rows(self) -> None:
        """检查导师行增删后的封面结构。"""
        result = self.run_macro("TestCoverToggleRows")
        self.assertEqual(result, "ok|6|4|1280|5|1600|6|1920|5|1920|4|1280")

    def test_english_cover_format(self) -> None:
        """检查英文封面字体与制表位格式。"""
        result = self.run_macro("TestEnglishCoverFormat")
        self.assertEqual(result, "ok|-1|-1|True|True")  # 学位名/日期加粗；导师 195.5 制表位；密级空

    def test_security_toggle(self) -> None:
        """检查密级控件的增删切换。"""
        result = self.run_macro("TestCoverSecurityToggle")
        # 存在性开关：空白→添加；已有内容→删除控件与文字；再点→重新添加。
        # Document.ContentControls 只计正文；密级开关不增删正文控件。
        self.assertEqual(result, "ok|秘密★5年|False|True|秘密★5年|16|16|16")

    def test_supervisor_toggle(self) -> None:
        """检查导师控件存在性切换。"""
        result = self.run_macro("TestCoverSupervisorToggle")
        # 控件存在时再点即删除（含已填内容）；不存在时插入空行。
        self.assertEqual(result, "ok|True|6|4|True|True||True|6|5")

    def test_formula_buttons(self) -> None:
        """行内公式按钮负责插入/调字体；空白行回退行间；行间按钮在文字后新建段。"""
        self.assertEqual(self.run_macro("TestFormulaButtons"), "ok|True|True|True|True")

    def test_table_caption_outside_table(self) -> None:
        """检查表格外插入表注的位置与编号格式。"""
        result = self.run_macro("TestTableCaptionClick")
        self.assertRegex(result, r"^ok\|False\|表(?:\d+|[A-Z])\.\d+　点击路径表题$")

    def test_figure_caption_click(self) -> None:
        """检查图注按钮插入结果与编号格式。"""
        result = self.run_macro("TestFigureCaptionClick")
        self.assertRegex(result, r"^ok\|图\d+\.\d+　点击路径图题$")

    def test_caption_blank_line(self) -> None:
        """空白行与纯文字段（无图/无表）时，图注/表注/子图注均能直接插入。"""
        result = self.run_macro("TestCaptionBlankLine")
        self.assertTrue(result.startswith("ok|"), result)
        self.assertIn("图注=图", result)
        self.assertIn("图题", result)
        self.assertIn("表注=表", result)
        self.assertIn("表题", result)
        self.assertRegex(result, r"子图注=\([a-z]\)")
        self.assertIn("子图题", result)
        fig_only = self.run_macro("TestFigureCaptionTextOnly").split("|")
        self.assertEqual(fig_only[0], "ok", fig_only)
        self.assertIn(fig_only[1], ("图注", "附录图注"), fig_only)
        self.assertTrue(fig_only[2].startswith("图"), fig_only)
        tab_only = self.run_macro("TestTableCaptionTextOnly").split("|")
        self.assertEqual(tab_only[0], "ok", tab_only)
        self.assertIn(tab_only[1], ("表注", "附录表注"), tab_only)
        self.assertTrue(tab_only[2].startswith("表"), tab_only)

    def test_appendix_table_caption_numbering(self) -> None:
        """附录表注走附录 SEQ 分支，编号带附录字母（表A.1 而非 表2.1）。"""
        result = self.run_macro("TestAppendixTableCaption")
        self.assertRegex(result, r"^ok\|表[A-Z]\.\d+　测试附录表题$")

    def test_subfigure_caption(self) -> None:
        """检查子图注按序编号。"""
        result = self.run_macro("TestSubfigureCaption")
        self.assertEqual(
            result,
            "ok|(c)　甲|(d)　乙|(e)　丙|(f)　丁|(g)　戊|(h)　己|(a)　丙|(b)　丁",
        )

    def test_picker_layout(self) -> None:
        """选择器窗体可加载并填充条目，布局随窗口尺寸收敛。"""
        form = self.run_macro("TestPickerForm")
        self.assertEqual(form, "ok|2|1|False|True|已选择 1 项|1")
        result = self.run_macro("TestPickerLayout")
        self.assertEqual(result, "ok|True|True|True|True")

    def test_reference_check_dialog_tabs(self) -> None:
        self.assertEqual(self.run_macro("TestReferenceDialog"), "5|表注 (1)|1. 检查示例|True|True")

    def test_table_reference(self) -> None:
        """检查表引用候选条目数量与插入 REF 域。"""
        items = self.run_macro("TestTableReferenceItems")
        self.assertTrue(items.startswith("ok|"), items)
        self.assertGreaterEqual(int(items.split("|")[1]), 1, items)
        ref = self.run_macro("TestTableRefText")
        self.assertTrue(ref.startswith("ok|引用：表"), ref)

    def test_chapter_reference_field_code(self) -> None:
        """章引用候选覆盖各级标题与附录，域代码用 REF 书签而非 STYLEREF。"""
        items = self.run_macro("TestChapterReferenceItems")
        self.assertTrue(items.startswith("ok|"), items)
        item_parts = items.split("|")
        self.assertGreaterEqual(int(item_parts[1]), 2, items)
        self.assertGreaterEqual(int(item_parts[2]), 1, items)
        self.assertGreaterEqual(int(item_parts[3]), 1, items)
        self.assertGreaterEqual(int(item_parts[4]), 1, items)
        self.assertGreaterEqual(int(item_parts[5]), 1, items)

        result = self.run_macro("TestChapterReferenceCode")
        self.assertTrue(result.startswith("ok|"), result)
        self.assertIn("REF THU_CH_0001", result)
        self.assertIn(chr(92) + "n", result)
        self.assertNotIn("STYLEREF", result)

    def test_chapter_reference_targets_selected_chapter(self) -> None:
        """检查章引用指向所选章。"""
        result = self.run_macro("TestChapterReferenceSelection")
        self.assertTrue(result.startswith("ok|"), result)
        parts = result.split("|")
        self.assertEqual(len(parts), 5, result)
        self.assertEqual(parts[1], parts[2], result)
        self.assertNotEqual(parts[2], parts[3], result)
        self.assertEqual(parts[4], "True", result)

    def test_repair_legacy_appendix_reset_fields(self) -> None:
        """检查修复旧版附录编号域。"""
        result = self.run_macro("TestRepairAppendixResetFields")
        self.assertTrue(result.startswith("ok|"), result)
        parts = result.split("|")
        self.assertGreaterEqual(int(parts[1]), 1, result)
        self.assertEqual(parts[2], "True", result)
        self.assertIn("\\r 0 \\h", result)

    def test_heading_styles(self) -> None:
        """检查标题样式数量。"""
        self.assertEqual(self.run_macro("TestHeadingStyles"), "ok|8")

    def test_formula_reference_existing_numbered(self) -> None:
        """检查引用已有编号公式。"""
        result = self.run_macro("TestFormulaReferenceExisting")
        self.assertTrue(result.startswith("ok|"), result)
        self.assertIn("THU_EQ_", result)
        self.assertIn("4.1", result)

    def test_formula_reference_is_field(self) -> None:
        """检查公式重复规范化幂等性及公式引用以域实现。"""
        first = self.run_macro("TestFormulaNormalize")
        self.assertIn("ok=True", first)
        second = self.run_macro("TestFormulaNormalize")
        self.assertIn("ok=True", second)
        self.assertEqual(second.count("#"), 1, second)
        result = self.run_macro("TestFormulaRefText")
        self.assertRegex(result, r"式\(\d+\.\d+\)\|fields=1\|font=XITS Math")

    def test_body_style_selection(self) -> None:
        """检查正文样式选择候选数量。"""
        result = self.run_macro("TestBodyStyleSelection")
        parts = result.split("|")
        self.assertEqual(parts[0], "ok", result)
        self.assertGreaterEqual(int(parts[1]), 3, result)
        self.assertEqual(parts[2], "True", result)

    def test_footnote_insert(self) -> None:
        """检查脚注插入结果。"""
        result = self.run_macro("TestFootnoteInsert")
        parts = result.split("|")
        self.assertEqual(parts[0], "ok", result)
        self.assertEqual(parts[1], "True", result)
        self.assertEqual(parts[2], "True", result)

    def test_apply_emphasis(self) -> None:
        """选中文字后，三种强调入口应分别套用对应的字符样式。"""
        self.assertEqual(self.run_macro("TestApplyEmphasis"), "ok|3")

    def test_code_and_lists(self) -> None:
        """检查代码与列表宏结果。"""
        result = self.run_macro("TestCodeAndList")
        self.assertEqual(result, "ok|True|True|True|True|True")

    def test_list_numbering_adjust(self) -> None:
        """重新开始于1 后，继续编号应恢复到原来的编号。"""
        result = self.run_macro("TestListNumberingAdjust")
        parts = result.split("|")
        self.assertEqual(parts[0], "ok", result)
        self.assertEqual(parts[2], "1,2,3", result)
        self.assertEqual(parts[1], parts[3], result)
        self.assertEqual(parts[4], "True", result)
        self.assertEqual(parts[5], "True", result)
        self.assertEqual(parts[6], "True", result)

    def test_symbol_entry(self) -> None:
        """缩略语：空行写入、有文字补制表符、已有制表符只套样式。"""
        result = self.run_macro("TestSymbolEntry")
        parts = result.split("|")
        self.assertEqual(parts[0], "ok", result)
        self.assertEqual(parts[1], "缩略语\t说明", result)
        self.assertEqual(parts[2], "CPU\t说明", result)
        self.assertEqual(parts[3], "GPU\t图形处理器", result)
        self.assertEqual(parts[4], "True", result)

    def test_appendix_numbering(self) -> None:
        """检查附录各级标题编号。"""
        result = self.run_macro("TestAppendixNumbering")
        self.assertTrue(result.startswith("ok|"), result)
        self.assertIn("附录一级节标题=B.1", result)
        self.assertIn("附录二级节标题=B.1.1", result)

    def test_cover_is_professional_category_all_groups(self) -> None:
        """VBA CoverIsProfessionalCategory 对全部专业学位类别返回 True，学术门类返回 False。"""
        for cat in ("金融", "电子信息", "材料与化工", "工程管理", "艺术"):
            self.assertTrue(self.run_macro("CoverIsProfessionalCategory", cat), cat)
        for cat in ("工学", "理学", "文学"):
            self.assertFalse(self.run_macro("CoverIsProfessionalCategory", cat), cat)

    def test_chapter_heading_auto_inserts_section_break_idempotently(self) -> None:
        """对非节首段落应用章标题或附录标题时自动前置分节符，重复应用不重复分节。"""
        doc = self.doc
        before_sections = doc.Sections.Count
        # 在正文章节末尾追加普通段落
        ch1 = next(p for p in doc.Paragraphs if p.Range.Text.strip() == "引言")
        body_p = ch1.Next()
        body_p.Range.InsertParagraphAfter()
        new_p = body_p.Next()
        new_p.Range.Text = "自动分节测试章"
        new_p.Range.Select()
        self.assertTrue(self.run_macro("ApplyHeadingStyleByName", "章标题（有编号）"))
        self.assertEqual(doc.Sections.Count, before_sections + 1)
        # 再次对同一章标题点击不重复插分节符
        self.assertTrue(self.run_macro("ApplyHeadingStyleByName", "章标题（有编号）"))
        self.assertEqual(doc.Sections.Count, before_sections + 1)

    def test_update_all_fields_normalizes_both_tables_of_figures(self) -> None:
        """运行时更新域同时更新插图/附表清单，且清除 Word 重加的左缩进与段后距。"""
        self.run_macro("UpdateAllFieldsNow")
        self.assertGreaterEqual(self.doc.TablesOfFigures.Count, 2)
        tof_style = self.doc.Styles(-36).NameLocal.split(",")[0].strip()  # wdStyleTableOfFigures
        for idx in (1, 2):
            tof = self.doc.TablesOfFigures(idx)
            entries = [p for p in tof.Range.Paragraphs
                       if p.Style.NameLocal.split(",")[0].strip() == tof_style]
            self.assertGreaterEqual(len(entries), 1, f"TOF {idx} 缺少条目")
            for p in entries:
                self.assertAlmostEqual(p.Format.LeftIndent, 0.0, delta=0.5)
                self.assertAlmostEqual(p.Format.FirstLineIndent, 0.0, delta=0.5)
                self.assertAlmostEqual(p.Format.SpaceAfter, 0.0, delta=0.5)
                self.assertAlmostEqual(p.Format.LineSpacing, 20.0, delta=0.5)

    def test_achievements_excluded_from_reference_entries(self) -> None:
        """个人成果列表不混入参考文献书签与引用候选。"""
        self.run_macro("RefreshCitationProperties")
        ref_bms = [bm.Name for bm in self.doc.Bookmarks if bm.Name.startswith("THU_REF_ENTRY_")]
        self.assertEqual(sorted(ref_bms), ["THU_REF_ENTRY_0001", "THU_REF_ENTRY_0002", "THU_REF_ENTRY_0003"])

    def test_display_formula_between_paragraphs_preserves_following_paragraph(self) -> None:
        """在非文末正文段点击行间公式，应在段后新起空段插入，不破坏下一段文字。"""
        from pythoncom import VT_DISPATCH
        from win32com.client import VARIANT
        null = VARIANT(VT_DISPATCH, None)
        doc = self.doc
        end = doc.Content.End - 1
        doc.Range(end, end).InsertAfter("\r前一段文字\r后一段文字")
        p1 = next(p for p in doc.Paragraphs if p.Range.Text.strip() == "前一段文字")
        p1.Range.Select()
        self.run_macro("InsertDisplayFormula", null)
        mid = p1.Next()
        after = mid.Next()
        self.assertEqual(mid.Range.OMaths.Count, 1)
        self.assertIn("#", mid.Range.Text)
        self.assertEqual(after.Range.Text.strip(), "后一段文字")
        self.assertEqual(after.Range.OMaths.Count, 0)

    def test_formula_ref_keeps_closing_paren_after_field_update(self) -> None:
        """公式引用的右括号在 REF 域外部，按 F9 更新域后不丢失。"""
        self.doc.Range(self.doc.Content.End - 1, self.doc.Content.End - 1).InsertAfter("\r")
        p = self.doc.Paragraphs.Last
        p.Range.Select()
        self.app.Selection.Collapse(1)
        self.run_macro("InsertFormulaRefField", "THU_EQ_0001")
        self.doc.Fields.Update()
        text = p.Range.Text.strip()
        self.assertRegex(text, r"^式\(\d+\.\d+\)$")
        self.assertNotIn(")", p.Range.Fields(1).Result.Text)

    def test_caption_rerun_preserves_existing_bookmark(self) -> None:
        """对已有图注重新执行图注宏，保留原书签名以免正文引用断链。"""
        from pythoncom import VT_DISPATCH
        from win32com.client import VARIANT
        null = VARIANT(VT_DISPATCH, None)
        cap = self.doc.Bookmarks("THU_FIG_0001").Range.Paragraphs(1)
        cap.Range.Select()
        self.run_macro("InsertFigureCaption", null, True, "重命名图题")
        self.assertTrue(self.doc.Bookmarks.Exists("THU_FIG_0001"))
        self.assertIn("重命名图题", self.doc.Bookmarks("THU_FIG_0001").Range.Paragraphs(1).Range.Text)

    def test_is_appendix_at_resets_after_appendix(self) -> None:
        """附录之后的后置章节（致谢/声明）不应被判定为处于附录内。"""
        apx_p = next(p for p in self.doc.Paragraphs if p.Range.Text.strip() == "附录文档部件示例")
        ack_p = next(p for p in self.doc.Paragraphs if "致谢对象包括" in p.Range.Text)
        self.assertTrue(self.run_macro("IsAppendixAt", apx_p.Range))
        self.assertFalse(self.run_macro("IsAppendixAt", ack_p.Range))

    def test_inline_code_preserves_paragraph_spacing(self) -> None:
        """行内代码字符样式不改动所在段落的段前/段后距。"""
        from pythoncom import VT_DISPATCH
        from win32com.client import VARIANT
        null = VARIANT(VT_DISPATCH, None)
        p = self.doc.Paragraphs.Add()
        p.Range.Text = "code_token"
        p.Format.SpaceBefore = 12
        p.Format.SpaceAfter = 6
        r = p.Range.Duplicate
        r.End = r.End - 1
        r.Select()
        self.run_macro("InsertInlineCode", null)
        self.assertAlmostEqual(p.Format.SpaceBefore, 12.0, delta=0.1)
        self.assertAlmostEqual(p.Format.SpaceAfter, 6.0, delta=0.1)

    def test_batch_block_code_symbol_and_format_existing_table(self) -> None:
        """行间代码与缩略语支持多段批量格式化；FormatThreeLineTable 可规范已有表格。"""
        from pythoncom import VT_DISPATCH
        from win32com.client import VARIANT
        null = VARIANT(VT_DISPATCH, None)
        doc = self.doc

        # 1) 多段行间代码
        end = doc.Content.End - 1
        doc.Range(end, end).InsertAfter("\rline_one()\rline_two()\rline_three()")
        start_pos = next(p.Range.Start for p in doc.Paragraphs if p.Range.Text.strip() == "line_one()")
        end_pos = doc.Paragraphs.Last.Range.End
        doc.Range(start_pos, end_pos).Select()
        self.run_macro("InsertBlockCode", null)
        for text in ("line_one()", "line_two()", "line_three()"):
            para = next(p for p in doc.Paragraphs if p.Range.Text.strip() == text)
            self.assertEqual(para.Style.NameLocal, "行间代码")

        # 2) 多段缩略语
        end = doc.Content.End - 1
        doc.Range(end, end).InsertAfter("\rRAM\rROM\t只读存储器")
        start_pos = next(p.Range.Start for p in doc.Paragraphs if p.Range.Text.strip() == "RAM")
        end_pos = doc.Paragraphs.Last.Range.End
        doc.Range(start_pos, end_pos).Select()
        self.run_macro("InsertSymbolEntry", null)
        ram_p = next(p for p in doc.Paragraphs if "RAM" in p.Range.Text and "说明" in p.Range.Text)
        rom_p = next(p for p in doc.Paragraphs if "只读存储器" in p.Range.Text)
        self.assertEqual(ram_p.Style.NameLocal, "符号说明条目")
        self.assertIn("\t", ram_p.Range.Text)
        self.assertEqual(rom_p.Style.NameLocal, "符号说明条目")

        # 3) 已有普通表格一键规范化为三线表
        end = doc.Content.End - 1
        doc.Range(end, end).InsertAfter("\r")
        tbl = doc.Tables.Add(doc.Paragraphs.Last.Range, 2, 2)
        tbl.Cell(1, 1).Range.Text = "列1"
        tbl.Cell(2, 1).Range.Text = "值1"
        self.run_macro("FormatThreeLineTable", tbl)
        self.assertEqual(tbl.Style.NameLocal, "三线表")
        self.assertEqual(tbl.Rows(1).HeadingFormat, -1)
        self.assertEqual(tbl.Rows.AllowBreakAcrossPages, 0)
        self.assertEqual(tbl.Cell(1, 1).Range.Paragraphs(1).Style.NameLocal, "表格文字")
        self.assertEqual(tbl.Cell(1, 1).Range.Paragraphs(1).KeepWithNext, -1)

    def test_repair_scan_and_one_click_fix(self) -> None:
        """半成品论文差异扫描仅列出不一致项并标明当前与规范；一键修复后全部清零。"""
        doc = self.doc
        # 1) 标准模板基线：所有项目已合规，不应出现任何待修复项。
        clean = self.run_macro("TestRepairScanSummary")
        self.assertEqual(clean, "count=0", clean)

        # 2) 注入典型半成品论文缺陷：关断字、改摘要节页边距、改正文页眉距、非节首章标题+前导空格、手写节号、
        #    带直接网格框线且第2行样式偏离的普通表、正文直接段落/字体/字号/颜色格式、删书签。
        doc.AutoHyphenation = False
        doc.Sections(5).PageSetup.TopMargin = 113.39  # 中文摘要节上边距改为 4.0 cm
        last_sec = doc.Sections(doc.Sections.Count)
        last_sec.PageSetup.LeftMargin = 70.87  # 2.5 cm
        last_sec.PageSetup.HeaderDistance = 99.21  # 3.5 cm
        end = doc.Content.End - 1
        doc.Range(end, end).InsertAfter("\r  未分节的新章")
        h_para = doc.Paragraphs.Last
        h_para.Style = doc.Styles(-2)  # wdStyleHeading1
        end = doc.Content.End - 1
        doc.Range(end, end).InsertAfter("\r4.9 手写编号节标题")
        h2_para = doc.Paragraphs.Last
        h2_para.Style = doc.Styles(-3)  # wdStyleHeading2
        end = doc.Content.End - 1
        doc.Range(end, end).InsertAfter("\r直接格式污染段落")
        dirty_p = doc.Paragraphs.Last
        dirty_p.Style = doc.Styles(-1)  # wdStyleNormal
        dirty_p.Format.SpaceBefore = 18
        dirty_p.Format.FirstLineIndent = 0
        dirty_p.Range.Font.NameFarEast = "微软雅黑"
        dirty_p.Range.Font.Size = 9
        dirty_p.Range.Font.Color = 255
        dirty_p.Range.Characters(1).Font.Bold = True
        end = doc.Content.End - 1
        doc.Range(end, end).InsertAfter("\r")
        tbl = doc.Tables.Add(doc.Paragraphs.Last.Range, 2, 2)
        tbl.Borders.Enable = True
        tbl.Style = doc.Styles("三线表")
        tbl.Rows(1).HeadingFormat = -1
        tbl.Rows.AllowBreakAcrossPages = 0
        tbl.Cell(1, 1).Range.Text = "A"
        tbl.Cell(2, 1).Range.Text = "B"
        tbl.Cell(1, 1).Range.Paragraphs(1).Style = doc.Styles("表格文字")
        tbl.Cell(2, 1).Range.Paragraphs(1).Style = doc.Styles(-1)  # 第 2 行样式偏离
        doc.Bookmarks("THU_TAB_0001").Delete()

        # 3) 差异扫描应精准列出每一项的当前状态与目标规范，且可选向导项默认不勾选（False）。
        scan = self.run_macro("TestRepairScanSummary")
        self.assertIn("page_hyphen:True:", scan)
        self.assertIn("headings:True:", scan)
        self.assertIn("tables:True:", scan)
        self.assertIn("crossrefs:True:", scan)
        self.assertIn("heading_manual_num:False:", scan)
        self.assertIn("body_direct_fmt:False:", scan)
        self.assertIn("→", scan)
        self.assertIn("三线表", scan)
        # 检查宏同样能检出摘要节页边距、页眉距、直接网格框线、手写编号
        chk_dirty = self.run_macro("TestTemplateCheck")
        self.assertNotIn("格式=0|", chk_dirty)

        # 4) 执行一键修复，验证全部缺陷已规范、行内加粗保留、重新扫描归零。
        res = self.run_macro(
            "ExecuteRepairKeys",
            "page_hyphen,headings,heading_manual_num,tables,crossrefs,body_direct_fmt",
            True,
        )
        self.assertTrue(res.startswith("ok|"), res)
        self.assertTrue(doc.AutoHyphenation)
        self.assertAlmostEqual(doc.Sections(5).PageSetup.TopMargin, 85.04, delta=1.5)
        self.assertAlmostEqual(doc.Sections(doc.Sections.Count).PageSetup.LeftMargin, 85.04, delta=1.5)
        self.assertAlmostEqual(doc.Sections(doc.Sections.Count).PageSetup.HeaderDistance, 62.36, delta=1.5)
        self.assertEqual(tbl.Style.NameLocal, "三线表")
        self.assertEqual(tbl.Rows(1).HeadingFormat, -1)
        self.assertEqual(tbl.Cell(2, 1).Range.Paragraphs(1).Style.NameLocal, "表格文字")
        self.assertNotEqual(tbl.Borders(-6).LineStyle, 1)  # 无竖线直接框线残留
        fixed_h2 = next(
            p for p in doc.Paragraphs
            if p.Style.NameLocal.startswith("标题 2") and "手写编号节标题" in p.Range.Text
        )
        self.assertEqual(fixed_h2.Range.Text.strip(), "手写编号节标题")
        fixed_p = next(p for p in doc.Paragraphs if "直接格式污染段落" in p.Range.Text)
        self.assertAlmostEqual(fixed_p.Format.SpaceBefore, 0.0, delta=0.2)
        self.assertAlmostEqual(fixed_p.Range.Font.Size, 12.0, delta=0.5)
        self.assertEqual(fixed_p.Range.Characters(1).Font.Bold, -1)
        after_scan = self.run_macro("TestRepairScanSummary")
        self.assertEqual(after_scan, "count=0", after_scan)
        check_after = self.run_macro("TestTemplateCheck")
        self.assertIn("格式=0", check_after)

    def test_footnote_cursor_inline_formula_recaption_and_undo(self) -> None:
        """回归验证：脚注跳转与域更新、行内公式前插、题注重击幂等及单步撤销。"""
        from pythoncom import VT_DISPATCH
        from win32com.client import VARIANT
        null = VARIANT(VT_DISPATCH, None)
        doc = self.doc

        # 1) 已有图注重击图注按钮不叠加编号前缀
        fig_cap = next(p for p in doc.Paragraphs if p.Style.NameLocal == "图注")
        before_cap = fig_cap.Range.Text.strip()
        fig_cap.Range.Select()
        self.app.Selection.Collapse(1)
        self.run_macro("InsertFigureCaption", null)
        self.assertEqual(fig_cap.Range.Text.strip(), before_cap)

        # 2) 图片段插图注后单次 Undo 不残留空白段
        img_p = next(p for p in doc.Paragraphs if p.Style.NameLocal == "图片")
        before_paras = doc.Paragraphs.Count
        img_p.Range.Select()
        self.app.Selection.Collapse(1)
        self.run_macro("InsertFigureCaption", null, True, "单步撤销图")
        self.assertEqual(doc.Paragraphs.Count, before_paras + 1)
        doc.Undo(1)
        self.assertEqual(doc.Paragraphs.Count, before_paras)

        # 3) 段落已有后续行内公式时，选中前段文字转行内公式应作用于新建公式
        p_math = doc.Paragraphs.Add()
        p_math = doc.Paragraphs(doc.Paragraphs.Count)
        p_math.Style = doc.Styles(-1)
        p_math.Range.Text = "令 x=1 且 y=2"
        doc.Range(p_math.Range.Start + 8, p_math.Range.Start + 11).Select()
        self.run_macro("InsertInlineFormula", null)
        doc.Range(p_math.Range.Start + 2, p_math.Range.Start + 5).Select()
        self.run_macro("InsertInlineFormula", null)
        self.assertEqual(p_math.Range.OMaths.Count, 2)
        self.assertEqual(p_math.Range.OMaths(1).Range.Style.NameLocal, "行内公式")
        self.assertEqual(p_math.Range.OMaths(2).Range.Style.NameLocal, "行内公式")

        # 4) 插入脚注后光标进入脚注区（位于 U+2002 之后），且 UpdateAllFieldsNow 更新脚注 REF 域
        p_fn = doc.Paragraphs.Add()
        p_fn = doc.Paragraphs(doc.Paragraphs.Count)
        p_fn.Style = doc.Styles(-1)
        p_fn.Range.Text = "测试脚注跳转。"
        doc.Range(p_fn.Range.Start + 4, p_fn.Range.Start + 4).Select()
        self.run_macro("InsertFootnote", null)
        self.assertEqual(self.app.Selection.StoryType, 2)  # wdFootnotesStory
        self.app.Selection.TypeText("脚注新内容")
        fn = doc.Footnotes(doc.Footnotes.Count)
        self.assertIn("\u2002脚注新内容", fn.Range.Paragraphs(1).Range.Text)

        bm_name = next(bm.Name for bm in doc.Bookmarks if bm.Name.startswith("THU_TAB_"))
        r_ref = fn.Range.Duplicate
        r_ref.Collapse(0)
        fld = doc.Fields.Add(r_ref, -1, f"REF {bm_name} \\h", False)
        fld.Result.Text = "STALE_99"
        self.run_macro("UpdateAllFieldsNow")
        self.assertNotEqual(fld.Result.Text, "STALE_99")


class UndergraduateWordTest(_CoverSecurityChecks, _AppendixSequenceChecks, WordDotmTest):
    """本科 dotm 的宏级检查：Word 中确认页眉为空、页码编排正确。"""

    variant = "undergraduate"

    def test_header_empty_and_footer_numbered(self) -> None:
        """Word 中确认页眉为空、前两节无页码、正文页脚有页码。"""
        for index in (1, 2):
            self.assertEqual(self.doc.Sections(index).Headers(1).Range.Text.strip(), "")
            self.assertEqual(self.doc.Sections(index).Footers(1).Range.Text.strip(), "")
        front = self.doc.Sections(3).Footers(1)
        self.assertRegex(front.Range.Text.strip(), r"[IVXLCDM]+")
        self.assertEqual(front.Range.ParagraphFormat.Alignment, 1)  # 居中对齐（wdAlignParagraphCenter）
        body = self.doc.Sections(self.doc.Sections.Count).Footers(1)
        self.assertRegex(body.Range.Text.strip(), r"\d+")
        self.assertEqual(body.Range.ParagraphFormat.Alignment, 1)

    def test_template_check(self) -> None:
        """本科变体的检查宏同样不应出现题注、引用或格式规范错误。"""
        result = self.run_macro("TestTemplateCheck")
        self.assertEqual(result, "图注=0|表注=0|引用=0|格式=0|提示=1")  # 表4.3由范围引用涵盖


if __name__ == "__main__":
    unittest.main(verbosity=2)

"""Word COM 导出测试：提交版 DOCX / PDF、文献引用冻结、密级保留与去内嵌功能区。"""

from __future__ import annotations

import hashlib
import unittest
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn
from lxml import etree

from tests.support import BASE_COUNTS, WordDotmTest, product_paths



# 一条预置的合并引用域 QUOTE "THU_CITE:0001"：导出前由 UpdateAllFieldsNow
# 更新域并 NormalizeCitations 改写，再由 FreezeCitationFields 冻结成静态文字。
_CITE_PARAGRAPH = (
    '<w:p><w:r><w:t xml:space="preserve">注入引用：</w:t></w:r>'
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
    '<w:r><w:instrText xml:space="preserve"> QUOTE "THU_CITE:0001" </w:instrText></w:r>'
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
    '<w:r><w:t>THU_CITE:0001</w:t></w:r>'
    '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
)


def write_dotm_with_citation(src: Path, dst: Path) -> None:
    """在副本末尾加一条指向模板已有条目的未锁定引用。"""
    with ZipFile(src) as zin:
        items = [(info, zin.read(info.filename)) for info in zin.infolist()]
    with ZipFile(dst, "w") as zout:
        for info, data in items:
            if info.filename == "word/document.xml":
                root = etree.fromstring(data)
                body = root.find(qn("w:body"))
                cite = _CITE_PARAGRAPH.replace("<w:p>", f'<w:p xmlns:w="{root.nsmap["w"]}">', 1)
                body.find(qn("w:sectPr")).addprevious(etree.fromstring(cite.encode("utf-8")))
                data = etree.tostring(root, encoding="utf-8")
            zout.writestr(info, data)


class _CitationExportChecks:
    """导出冻结引用：在 dotm 副本里预置真实域，再走 ExportDocxFile。"""

    def setUp(self) -> None:
        # 不用 doc.Save()：同一 Word 实例在导出过别的文档后保存 dotm 副本会卡在
        # 隐藏的模态保存（见 .agents/docs/70-pitfalls.md 第 10 条）。
        """预置冻结引用域后打开 dotm 副本。"""
        self.doc_path = self.tmpdir / f"{self._testMethodName}.dotm"
        write_dotm_with_citation(self.source_dotm, self.doc_path)
        self.doc = self.app.Documents.Open(
            str(self.doc_path), ReadOnly=False, AddToRecentFiles=False
        )
        # Word 打开模板会刷新域并标成未保存。磁盘副本已预置本用例的全部改动。
        self.doc.Saved = True

    def test_export_docx_freezes_citation(self) -> None:
        """提交版 docx 无宏：引用域转成静态文字，打开后按 F9 不会回退成域代码。"""
        exported_path = self.run_macro("ExportDocxFile", True)
        self.assertTrue(exported_path, self.run_macro("GetLastExportError"))
        docx = Path(exported_path)
        with ZipFile(docx) as zf:
            xml = zf.read("word/document.xml").decode("utf-8")
        self.assertNotIn("THU_CITE:", xml)
        exported = Document(docx)
        self.assertTrue(any("注入引用：[1]" in p.text for p in exported.paragraphs))
        reopened = self.app.Documents.Open(str(docx), ReadOnly=True, AddToRecentFiles=False)
        try:
            reopened.Fields.Update()
            self.assertIn("注入引用：[1]", reopened.Content.Text)
            self.assertNotIn("THU_CITE:", reopened.Content.Text)
        finally:
            reopened.Close(0)

    def test_deleted_reference_is_reported_and_its_id_is_not_reused(self) -> None:
        """旧稿中的引用标识在删除或换条目后仍不能重新分配。"""
        target = "THU_REF_ENTRY_0001"
        self.run_macro("UpdateAllFieldsNow")
        self.assertIn("注入引用：[1]", self.doc.Content.Text)
        self.doc.Bookmarks.Item(target).Range.Paragraphs(1).Range.Delete()
        self.run_macro("UpdateAllFieldsNow")
        self.assertIn("注入引用：[引用失效]", self.doc.Content.Text)
        self.assertIn("引用=4|", self.run_macro("TestTemplateCheck"))

        self.doc.Content.InsertAfter("\r示例新增文献")
        self.doc.Paragraphs.Last.Range.Style = "参考文献条目"
        self.run_macro("UpdateAllFieldsNow")
        self.assertFalse(self.doc.Bookmarks.Exists(target))
        self.assertIn("注入引用：[引用失效]", self.doc.Content.Text)

    def test_direct_save_as_preserves_refreshed_citation_after_field_update(self) -> None:
        """先用模板更新，直接另存为无宏稿后的 F9 也不会改写文献引用。"""
        self.run_macro("UpdateAllFieldsNow")
        path = self.tmpdir / "manual.docx"
        self.app.DisplayAlerts = 0
        self.doc.SaveAs2(FileName=str(path), FileFormat=12, AddToRecentFiles=False)
        self.doc.Close(0)
        self.doc = self.app.Documents.Open(str(path), ReadOnly=True, AddToRecentFiles=False)
        self.doc.Fields.Update()
        self.assertIn("注入引用：[1]", self.doc.Content.Text)
        self.assertNotIn("THU_CITE:", self.doc.Content.Text)


class _ExportChecks:
    """两变体的导出产物与写作稿完整性。"""

    def test_export_preserves_hyphenation(self) -> None:
        # 夹具未修改磁盘副本；Word打开模板后更新域可能将其标记为未保存。
        self.doc.Saved = True
        exported = self.run_macro("ExportDocxFile", True)
        self.assertTrue(exported, self.run_macro("GetLastExportError"))
        reopened = self.app.Documents.Open(str(exported), ReadOnly=True, AddToRecentFiles=False)
        try:
            self.assertTrue(reopened.AutoHyphenation)
            self.assertFalse(reopened.HyphenateCaps)
            self.assertEqual(reopened.ConsecutiveHyphensLimit, 2)
            self.assertFalse(reopened.Styles("参考文献条目").ParagraphFormat.Hyphenation)
            self.assertEqual(reopened.Styles("参考文献条目").ParagraphFormat.WordWrap, -1)
        finally:
            reopened.Close(0)

    def test_security_survives_export(self) -> None:
        """密级随 DOCX/PDF 导出保留，且仅出现在封面。"""
        from pypdf import PdfReader

        self.doc.Close(0)
        self.doc = self.app.Documents.Add(Template=str(self.doc_path), Visible=False)
        self.doc.SaveAs2(FileName=str(self.tmpdir / "security.docx"), FileFormat=12, AddToRecentFiles=False)
        result = self.run_macro("TestCoverSecurityToggle")
        self.assertTrue(result.startswith("ok|秘密★5年|False|True|秘密★5年|"), result)
        self.doc.Save()
        exported = self.run_macro("ExportDocxFile", True)
        self.assertTrue(exported, self.run_macro("GetLastExportError"))
        document = Document(exported)
        texts = lambda h: "".join(h._element.itertext())
        if self.variant == "undergraduate":
            # Word 在空单元格重建控件后可能将 sdt 包在 tc 外；按 tag 查找。
            controls = document.tables[0]._tbl.xpath('.//w:sdt[w:sdtPr/w:tag[@w:val="密级"]]')
            self.assertEqual(len(controls), 1)
            self.assertIn("秘密★5年", "".join(t.text or "" for t in controls[0].iter(qn("w:t"))))
            self.assertNotIn("秘密★5年", texts(document.sections[0].header))
        else:
            self.assertIn("秘密★5年", texts(document.sections[0].header))
        for section in list(document.sections)[1:]:
            self.assertNotIn("秘密★5年", texts(section.header))
        pdf = self.run_macro("ExportPdfFile", True)
        self.assertTrue(pdf, self.run_macro("GetLastExportError"))
        pages = PdfReader(pdf).pages
        security_line = r"(?m)^[ \t]*秘[ \t]*密[ \t]*★[ \t]*5[ \t]*年[ \t]*$"
        self.assertRegex(pages[0].extract_text(), security_line)
        # 正文使用说明包含带引号的示例文字，不能按全文子串判断页眉泄漏。
        for page in pages[1:]:
            self.assertNotRegex(page.extract_text(), security_line)

    def test_export_docx_and_pdf(self) -> None:
        """从模板新建写作稿，导出后提交版解除关联，写作稿保留模板链接。"""
        self.doc.Close(0)
        self.doc = self.app.Documents.Add(Template=str(self.doc_path), Visible=False)
        manuscript = self.tmpdir / "manuscript.docx"
        self.doc.UpdateStylesOnOpen = True
        self.doc.SaveAs2(FileName=str(manuscript), FileFormat=12, AddToRecentFiles=False)
        before = hashlib.sha256(manuscript.read_bytes()).hexdigest()
        pdf_path = self.run_macro("ExportPdfFile", True)
        self.assertTrue(pdf_path, self.run_macro("GetLastExportError"))
        docx_path = self.run_macro("ExportDocxFile", True)
        self.assertTrue(docx_path, self.run_macro("GetLastExportError"))
        pdf, docx = Path(pdf_path), Path(docx_path)
        after = hashlib.sha256(manuscript.read_bytes()).hexdigest()

        self.assertEqual(before, after, "导出不应修改写作稿")
        self.assertEqual(self.doc.AttachedTemplate.Name, self.doc_path.name)
        self.assertTrue(self.doc.UpdateStylesOnOpen)
        self.assertTrue(pdf.is_file(), pdf)
        self.assertTrue(docx.is_file(), docx)
        self.assertEqual(pdf.read_bytes()[:4], b"%PDF")
        with ZipFile(docx) as zf:
            names = zf.namelist()
            self.assertFalse(any("vbaProject" in n for n in names), names)
            self.assertFalse(any(n.startswith("customUI/") for n in names), names)
            self.assertNotIn("word/_rels/settings.xml.rels", names)
            settings = etree.fromstring(zf.read("word/settings.xml"))
            self.assertIsNone(settings.find(qn("w:attachedTemplate")))
            update_styles = settings.find(qn("w:linkStyles"))
            if update_styles is not None:
                self.assertIn(update_styles.get(qn("w:val")), ("0", "false", "off"))

        exported = Document(docx)
        self.assertEqual(len(exported.sections), BASE_COUNTS[self.variant]["sections"])
        self.assertTrue(any(s.name == "文献引用" for s in exported.styles))

    def test_export_removes_embedded_thesis_ribbon(self) -> None:
        """写作稿同时带内嵌功能区和模板关联时，提交版移除二者。"""
        manuscript = self.tmpdir / "duplicated-ribbon.docx"
        self.doc.SaveAs2(FileName=str(manuscript), FileFormat=12, AddToRecentFiles=False)
        self.doc.AttachedTemplate = str(self.doc_path)
        self.doc.Save()
        with ZipFile(manuscript) as zf:
            self.assertIn("customUI/customUI14.xml", zf.namelist())
            self.assertIn("word/_rels/settings.xml.rels", zf.namelist())
        before = manuscript.read_bytes()

        result = self.run_macro("ExportDocxFile", True)
        self.assertTrue(result, self.run_macro("GetLastExportError"))
        self.assertEqual(manuscript.read_bytes(), before)
        with ZipFile(result) as zf:
            names = zf.namelist()
            self.assertFalse(any(n.startswith("customUI/") for n in names), names)
            self.assertNotIn(b"/ui/extensibility", zf.read("_rels/.rels"))
            self.assertNotIn("word/_rels/settings.xml.rels", names)
            self.assertNotIn("word/vbaProject.bin", names)

    def test_export_overwrites_existing_target(self) -> None:
        """检查重复导出覆盖同一目标文件。"""
        self.doc.Saved = True
        first_path = self.run_macro("ExportDocxFile", True)
        self.assertTrue(first_path, self.run_macro("GetLastExportError"))
        first = Path(first_path)
        first_mtime = first.stat().st_mtime_ns
        second_path = self.run_macro("ExportDocxFile", True)
        self.assertTrue(second_path, self.run_macro("GetLastExportError"))
        second = Path(second_path)
        self.assertEqual(first, second)
        self.assertGreaterEqual(second.stat().st_mtime_ns, first_mtime)


class GraduateCitationExportTest(_CitationExportChecks, WordDotmTest):
    """研究生变体的导出冻结引用检查。"""
    variant = "graduate"


class UndergraduateCitationExportTest(_CitationExportChecks, WordDotmTest):
    """本科变体的导出冻结引用检查。"""
    variant = "undergraduate"


class GraduateExportTest(_ExportChecks, WordDotmTest):
    """研究生变体的导出产物与母版完整性检查。"""
    variant = "graduate"


class UndergraduateExportTest(_ExportChecks, WordDotmTest):
    """本科变体的导出产物与母版完整性检查。"""
    variant = "undergraduate"


if __name__ == "__main__":
    unittest.main(verbosity=2)

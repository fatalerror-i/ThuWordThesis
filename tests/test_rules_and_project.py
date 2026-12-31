"""不启动 Word 的项目级静态检查：规则校验、学位目录、Ribbon、图标与交付物元数据。"""

from __future__ import annotations

import json
import re
import subprocess
import sys
import unittest
import xml.etree.ElementTree as ET
from zipfile import ZipFile

import yaml
from lxml import etree
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph
from pypdf import PdfReader
from pyopenvba.cfb import CFB
from pyopenvba.vba import parse_vba_project
from src.build.docx.style_presentation import apply_style_presentation
from src.build.office_metadata import LIBID, PACKAGE_DATE

from tests.support import (
    VARIANTS,
    ProductCase,
    ROOT,
    product_paths,
    read_part,
    spacing_attr,
    style_block,
    style_names,
)


def style_para(style, attr):
    """沿 basedOn 链取实际的段落格式值。"""
    seen = set()
    while style is not None and style.style_id not in seen:
        seen.add(style.style_id)
        value = getattr(style.paragraph_format, attr)
        if value is not None:
            return value
        style = style.base_style
    return None


def load_degree_config():
    """读取 configs/degree-options.yaml（学位选项的唯一数据源）。"""
    path = ROOT / "configs" / "degree-options.yaml"
    return yaml.safe_load(path.read_text(encoding="utf-8"))


def find_sdt(container, tag):
    """在段落/单元格等 XML 容器中按标签查找内容控件。"""
    for sdt in container.iter(qn("w:sdt")):
        tag_el = sdt.find(".//" + qn("w:tag"))
        if tag_el is not None and tag_el.get(qn("w:val")) == tag:
            return sdt
    return None


from src.build.degree_catalog import load_degree_config as _load_deg_cfg, degree_display_options, degree_english, discipline_options

class ProjectStaticTest(unittest.TestCase):
    """不随变体变化的项目级检查：VBA 源码、规则校验、交付物结构、清单统一性。"""

    def test_paragraph_word_wrap_overrides_direct_format_everywhere(self):
        from docx.oxml import parse_xml
        from src.build.docx.hyphenation import apply_all_paragraph_word_wrap
        root = parse_xml('''<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:body><w:p><w:pPr><w:suppressAutoHyphens/><w:wordWrap w:val="0"/></w:pPr><w:r><w:t>保留文字</w:t></w:r></w:p>
          <w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>
          <w:p><w:r><w:txbxContent><w:p/></w:txbxContent></w:r></w:p></w:body></w:document>''')
        self.assertEqual(apply_all_paragraph_word_wrap(root, False), 4)
        for paragraph in root.iter(qn("w:p")):
            self.assertEqual(paragraph.find("w:pPr/w:wordWrap", {"w": root.nsmap["w"]}).get(qn("w:val")), "1")
        self.assertEqual(len(list(root.iter(qn("w:suppressAutoHyphens")))), 1)
        self.assertEqual(next(root.iter(qn("w:t"))).text, "保留文字")

    def test_all_style_word_wrap_overrides_unused_and_conditional_styles(self):
        from docx.oxml import parse_xml
        from src.build.docx.hyphenation import apply_all_style_word_wrap
        root = parse_xml('''<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:style w:type="paragraph" w:styleId="Unused"><w:name w:val="Unused"/></w:style>
            <w:style w:type="table" w:styleId="Table"><w:name w:val="Table"/>
              <w:pPr><w:keepNext/><w:wordWrap w:val="0"/></w:pPr>
              <w:tblStylePr w:type="firstRow"><w:pPr><w:wordWrap w:val="0"/></w:pPr></w:tblStylePr>
            </w:style></w:styles>''')
        for _ in range(2):
            apply_all_style_word_wrap(root, False)
        wraps = list(root.iter(qn("w:wordWrap")))
        self.assertEqual(len(wraps), 3)
        self.assertTrue(all(node.get(qn("w:val")) == "1" for node in wraps))
        self.assertEqual(len(list(root.iter(qn("w:keepNext")))), 1)

    def test_style_priority_keeps_original_relationships(self) -> None:
        ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        styles = etree.fromstring(f"""
            <w:styles xmlns:w="{ns}">
              <w:latentStyles w:defUIPriority="99">
                <w:lsdException w:name="First latent" w:uiPriority="4" w:unhideWhenUsed="1"/>
                <w:lsdException w:name="Second latent" w:uiPriority="25"/>
              </w:latentStyles>
              <w:style><w:name w:val="Normal"/></w:style>
              <w:style><w:name w:val="Cover"/></w:style>
              <w:style><w:name w:val="First"/><w:uiPriority w:val="4"/><w:qFormat/></w:style>
              <w:style><w:name w:val="Second"/><w:uiPriority w:val="25"/></w:style>
              <w:style><w:name w:val="Last"/></w:style>
            </w:styles>
        """)
        implementation = {
            "styleMap": {"body": {"name": "Normal"}, "cover": {"name": "Cover"}},
            "stylePresentation": [
                {"priority": 1, "quickStyle": True, "styles": ["body"]},
                {"priority": 100, "styles": ["cover"]},
            ],
        }
        apply_style_presentation(styles, implementation["styleMap"], implementation)
        explicit = styles.findall(qn("w:style"))
        self.assertEqual([int(s.find(qn("w:uiPriority")).get(qn("w:val"))) for s in explicit],
                         [0, 96, 97, 98, 99])
        latent = styles.find(qn("w:latentStyles"))
        self.assertEqual([e.get(qn("w:uiPriority")) for e in latent], ["97", "98"])
        self.assertEqual([e.get(qn("w:unhideWhenUsed")) for e in latent], ["0", "0"])
        once = etree.tostring(styles)
        apply_style_presentation(styles, implementation["styleMap"], implementation)
        self.assertEqual(etree.tostring(styles), once)

    def test_vba_has_no_uncommented_chinese(self) -> None:
        """VBA 模块级/语句级的中文必须以单引号注释，否则整模块编译失败。"""
        for path in sorted((ROOT / "src" / "dotm" / "vba").glob("*.bas")):
            for lineno, line in enumerate(path.read_text(encoding="utf-8").splitlines(), 1):
                stripped = line.lstrip()
                if stripped and re.match(r"[一-鿿]", stripped):
                    self.fail(f"{path.name}:{lineno} 中文未注释：{line!r}")
    def test_chapter_reference_uses_chapter_bookmark(self) -> None:
        """检查章引用改用 REF 书签而非 STYLEREF。"""
        source = ((ROOT / "src" / "dotm" / "vba" / "modMain.bas").read_text(encoding="utf-8") + "\n" + (ROOT / "src" / "dotm" / "vba" / "modStructure.bas").read_text(encoding="utf-8"))
        self.assertIn('BM_CH_PREFIX As String = "THU_CH_"', source)
        self.assertIn('ChapterReferenceFieldCode = "REF " & bmName & " ' + chr(92) + 'n ' + chr(92) + 'h"', source)
        self.assertIn("EnsureChapterBookmark", source)
        self.assertNotIn('ChapterReferenceCode = "STYLEREF', source)
    def test_rules_validate(self) -> None:
        """以子进程运行两变体规则校验并要求通过。"""
        result = subprocess.run(
            [sys.executable, "src/validate_rules.py", "--all"],
            cwd=ROOT,
            capture_output=True,
            text=True,
            timeout=120,
        )
        self.assertEqual(
            result.returncode,
            0,
            f"validate_rules.py 失败：\n{result.stdout}\n{result.stderr}",
        )
        self.assertIn("OK: rules structure valid [graduate]", result.stdout)
        self.assertIn("OK: rules structure valid [undergraduate]", result.stdout)

    def test_single_source_of_truth_for_styles_and_inheritance(self) -> None:
        """样式名与继承关系均唯一来源于 implementation-map.yaml，不重复硬编码。"""
        build_src = (ROOT / "src" / "build" / "docx" / "builder.py").read_text(encoding="utf-8")
        post_src = (ROOT / "src" / "build" / "docx" / "postprocess.py").read_text(encoding="utf-8")
        self.assertNotIn("BASE_OVERRIDE", build_src)
        self.assertIn('IMAP.get("styleMap")', build_src)
        self.assertIn('IMAP.get("fallback")', post_src)
        self.assertNotIn('"Heading 2": "Heading 1"', post_src)

    def test_cover_is_professional_category_vba_covers_all_chunks(self) -> None:
        """VBA Select Case 不贯通：每组 Case 后都必须显式返回 True。"""
        from src.build.degree_catalog import load_degree_config, vba_module
        config = load_degree_config()
        module = vba_module(config)
        start = module.index("Public Function CoverIsProfessionalCategory")
        end = module.index("End Function", start)
        body = module[start:end]
        case_lines = [l.strip() for l in body.splitlines() if l.strip().startswith("Case ") and "Case Else" not in l]
        self.assertGreaterEqual(len(case_lines), 2)
        self.assertEqual(body.count("CoverIsProfessionalCategory = True"), len(case_lines))

    def test_ribbon_shared_groups_identical_across_variants(self) -> None:
        """两版功能区除封面组外必须保持完全一致，防止修改遗漏一侧。"""
        ns = {"m": "http://schemas.microsoft.com/office/2009/07/customui"}
        grad = etree.parse(str(product_paths("graduate")["ribbon"])).getroot()
        ug = etree.parse(str(product_paths("undergraduate")["ribbon"])).getroot()
        grad_groups = [g for g in grad.findall(".//m:group", ns) if g.get("id") != "grpCover"]
        ug_groups = [g for g in ug.findall(".//m:group", ns) if g.get("id") != "grpCover"]
        self.assertEqual(len(grad_groups), len(ug_groups))
        for g1, g2 in zip(grad_groups, ug_groups):
            self.assertEqual(
                etree.tostring(g1, method="c14n"),
                etree.tostring(g2, method="c14n"),
                f"功能区组 {g1.get('id')} 在两变体间不一致",
            )

    def test_rules_align_appendix_captions_and_omit_bilingual_captions(self) -> None:
        """附录题注规则与实现一致，且不再保留明确不做的英文对照题注键。"""
        for variant in VARIANTS:
            rules = yaml.safe_load(product_paths(variant)["rules"].read_text(encoding="utf-8"))
            caps = rules["captions"]
            self.assertNotIn("englishFigure", caps)
            self.assertNotIn("englishTable", caps)
            self.assertEqual(caps["appendixFigure"]["field"], r"SEQ 附录图 \* ARABIC \s 1")
            self.assertEqual(caps["appendixTable"]["field"], r"SEQ 附录表 \* ARABIC \s 1")
            for key in ("appendixFigure", "appendixTable", "appendixEquation"):
                self.assertEqual(caps[key]["letterSource"], r'STYLEREF "附录标题" \s')
        grad_rules = yaml.safe_load(product_paths("graduate")["rules"].read_text(encoding="utf-8"))
        self.assertEqual(grad_rules["documentParts"]["committeeList"]["layout"], "borderlessTable")
    def test_delivery_artifacts(self) -> None:
        """交付物本身可自证：宏与功能区在包内，级联入口在源码里。"""
        # ThisDocument 级联入口
        this_document = ROOT / "src" / "dotm" / "vba" / "ThisDocument-graduate.txt"
        self.assertTrue(this_document.exists(), this_document)
        self.assertIn(
            "Document_ContentControlOnExit",
            this_document.read_text(encoding="utf-8"),
        )
        # 两份 dotm 都带 VBA 与功能区 XML
        for variant in VARIANTS:
            paths = product_paths(variant)
            with ZipFile(paths["dotm"]) as z:
                names = set(z.namelist())
            self.assertIn("word/vbaProject.bin", names, variant)
            self.assertIn("customUI/customUI14.xml", names, variant)
        # 帮助入口已回退：功能区无“功能说明”，构建不生成帮助窗体/模块。
        ribbon = (ROOT / "src" / "dotm" / "ribbon" / "customUI14-graduate.xml").read_text(encoding="utf-8")
        self.assertNotIn('id="btnHelp"', ribbon)
        self.assertNotIn('onAction="OpenHelp"', ribbon)
        forms_spec = json.loads(
            (ROOT / "src" / "dotm" / "forms" / "forms.json").read_text(encoding="utf-8")
        )
        self.assertNotIn("frmHelp", forms_spec)
        mod_main = (ROOT / "src" / "dotm" / "vba" / "modMain.bas").read_text(encoding="utf-8")
        self.assertNotIn("Public Sub OpenHelp", mod_main)
        self.assertNotIn("HelpHtml", mod_main)

    def test_built_artifacts_omit_private_metadata(self) -> None:
        for variant in VARIANTS:
            paths = product_paths(variant)
            for kind in ("docx", "dotm"):
                with self.subTest(variant=variant, kind=kind), ZipFile(paths[kind]) as z:
                    self.assertFalse(z.comment)
                    self.assertTrue(all(info.date_time == PACKAGE_DATE and
                                        not (info.extra or info.comment)
                                        for info in z.infolist()))
                    self.assertNotIn("docProps/custom.xml", z.namelist())
                    core = etree.fromstring(z.read("docProps/core.xml"))
                    self.assertEqual({etree.QName(x).localname for x in core}, {"title", "subject"})
                    app = etree.fromstring(z.read("docProps/app.xml"))
                    self.assertTrue({etree.QName(x).localname for x in app} <= {
                        "Pages", "Words", "Characters", "CharactersWithSpaces", "Lines", "Paragraphs",
                    })
                    if kind == "dotm":
                        cfb = CFB.from_bytes(z.read("word/vbaProject.bin"))
                        project = parse_vba_project(cfb)
                        self.assertTrue(project.references)
                        self.assertTrue(all(not m[1] for m in LIBID.finditer(project.dir_raw)))
                        self.assertTrue(all(m.text_offset == 0 for m in project.modules))
                        self.assertEqual(cfb.get_stream_in_storage("VBA", "_VBA_PROJECT"),
                                         b"\xcc\x61\xff\xff\x00\x01\x00")
                        self.assertFalse(any(n.startswith("__SRP_")
                                             for n in cfb.list_streams_in_storage("VBA")))
                        self.assertTrue(all(not any(e.raw[100:116]) for e in cfb._directory))
            with self.subTest(variant=variant, kind="pdf"):
                pdf = PdfReader(paths["pdf"])
                self.assertNotIn("/Info", pdf.trailer)
                self.assertNotIn("/ID", pdf.trailer)
                self.assertNotIn("/Metadata", pdf.root_object)
                self.assertIn("/StructTreeRoot", pdf.root_object)

    def test_preview_achievement_list_starts_at_one(self) -> None:
        for variant in VARIANTS:
            with self.subTest(variant=variant):
                pdf = PdfReader(product_paths(variant)["pdf"])
                lines = [line.strip() for page in pdf.pages for line in page.extract_text().splitlines()
                         if "作者. 论文题目[J]." in line]
                self.assertEqual(len(lines), 1)
                self.assertTrue(lines[0].startswith("[1] "), lines)

    def test_example_fields_and_placeholder_styles(self) -> None:
        for variant in VARIANTS:
            for kind in ("docx", "dotm"):
                with self.subTest(variant=variant, kind=kind), ZipFile(product_paths(variant)[kind]) as z:
                    root = etree.fromstring(z.read("word/document.xml"))
                    styles = etree.fromstring(z.read("word/styles.xml"))
                    ns = {"w": root.nsmap["w"],
                          "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"}
                    fields = [text.strip() for text in root.xpath("//w:instrText/text()", namespaces=ns)]
                    citations = [code for code in fields if code.startswith('QUOTE "THU_CITE:')]
                    self.assertEqual(citations, [
                        'QUOTE "THU_CITE:0001"', 'QUOTE "THU_CITE:0002"',
                        'QUOTE "THU_CITE:0001"', 'QUOTE "THU_CITE:0003"',
                        'QUOTE "THU_CITE:0001;0003"',
                    ])
                    targets = root.xpath(
                        '//w:bookmarkStart[starts-with(@w:name,"THU_REF_ENTRY_")]/@w:name',
                        namespaces=ns,
                    )
                    self.assertEqual(targets, [f"THU_REF_ENTRY_{i:04}" for i in (1, 2, 3)])
                    paragraph_codes = [
                        "".join(p.xpath("w:r/w:instrText/text()", namespaces=ns)).strip()
                        for p in root.xpath("//w:body/w:p", namespaces=ns)
                    ]
                    self.assertEqual([code for code in paragraph_codes if code.startswith("SEQ 子图")], [
                        r"SEQ 子图 \* alphabetic", r"SEQ 子图 \* alphabetic",
                    ])
                    caption = styles.xpath(
                        '//w:style[w:name/@w:val="caption" or w:name/@w:val="Caption"]',
                        namespaces=ns,
                    )
                    self.assertEqual(len(caption), 1)
                    self.assertEqual(caption[0].xpath("w:pPr/w:jc/@w:val", namespaces=ns), ["center"])
                    placeholders = root.xpath("//wps:txbx/w:txbxContent/w:p", namespaces=ns)
                    self.assertEqual(len(placeholders), 4)
                    for p in placeholders:
                        self.assertEqual(p.xpath("w:pPr/w:pStyle/@w:val", namespaces=ns),
                                         [caption[0].get(qn("w:styleId"))])
                        self.assertTrue(all(v == "0" for v in p.xpath(
                            "w:pPr/w:ind/@w:firstLine | w:pPr/w:ind/@w:firstLineChars", namespaces=ns,
                        )))
                    self.assertEqual(root.xpath("//wps:txbx/../wps:bodyPr/@anchor", namespaces=ns),
                                     ["ctr"] * len(placeholders))

    def test_numbered_examples_have_body_references(self) -> None:
        for variant in VARIANTS:
            for kind in ("docx", "dotm"):
                with self.subTest(variant=variant, kind=kind), ZipFile(product_paths(variant)[kind]) as z:
                    root = etree.fromstring(z.read("word/document.xml"))
                    ns = {"w": root.nsmap["w"]}
                    bookmark_name = re.compile(r"THU_(?:FIG|TAB|EQ|SUBFIG)_[A-Z0-9]+")
                    targets = {
                        name for name in root.xpath("//w:bookmarkStart/@w:name", namespaces=ns)
                        if bookmark_name.fullmatch(name)
                    }
                    self.assertEqual(len(targets), 14)  # 3 图、2 子图、7 表、2 公式
                    paragraphs = root.xpath("w:body/w:p", namespaces=ns)
                    refs_by_paragraph = [
                        set(re.findall(r"\bREF\s+(" + bookmark_name.pattern + r")\b",
                                       " ".join(p.xpath(".//w:instrText/text()", namespaces=ns))))
                        for p in paragraphs
                    ]
                    self.assertIn({"THU_TAB_0003", "THU_TAB_0005"}, refs_by_paragraph)
                    self.assertIn({"THU_FIG_0002", "THU_SUBFIG_A", "THU_SUBFIG_B"}, refs_by_paragraph)
                    self.assertEqual(set().union(*refs_by_paragraph), targets - {"THU_TAB_0004"})

    def test_both_variants_tof_unified(self) -> None:
        r"""两变体图表清单统一为 \c "图"/\c "表"，条目顶格且不含附录图表。

        回归 1：Word 更新 Table of Figures 域时会实例化内置 "table of figures"
        样式（leftChars/left=200）并给每条结果段落盖直接 left=960 hanging=480，
        表现为用户报告的"图表目录出现不该出现的左边距"；postprocess_docx.py
        每次字段更新后清掉样式层与段落层的 w:ind。
        回归 2：两变体清单都按题注标签收集，附录题注改用独立 SEQ 标识符
        （附录图/附录表），因此清单条目里不能出现 表A.x / 图A.x。
        回归 3：指南 2.3.7 要求条目宋体小四、固定 20 磅、段前段后 0 磅；
        Word 内置样式默认段后 10 磅 + 1.15 倍行距，postprocess_docx.py
        须在样式层显式写 after=0 / line=400(exact) 并清掉条目的直接 spacing。
        """
        variants = {
            "graduate": ROOT / "output" / "清华大学研究生学位论文模板.dotm",
            "undergraduate": ROOT / "output" / "清华大学综合论文训练论文模板.dotm",
        }
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        for variant, dotm in variants.items():
            with self.subTest(variant=variant):
                if not dotm.exists():
                    self.skipTest(f"缺少 {variant} dotm：{dotm}")
                with ZipFile(dotm) as zf:
                    styles = ET.fromstring(zf.read("word/styles.xml"))
                    document = ET.fromstring(zf.read("word/document.xml"))

                # 统一样式：两变体都必须有且仅有一个 table of figures 样式
                tof_ids = []
                for st in styles.findall("w:style", ns):
                    nm = st.find("w:name", ns)
                    if nm is not None and (nm.get(qn("w:val")) or "").lower() == "table of figures":
                        sid = st.get(qn("w:styleId"))
                        tof_ids.append(sid)
                        pPr = st.find("w:pPr", ns)
                        ind = pPr.find("w:ind", ns) if pPr is not None else None
                        self.assertIsNone(ind, f"{variant} table of figures 样式仍含 w:ind（左缩进）")
                        if ind is not None:
                            self.assertIsNone(ind.get(qn("w:leftChars")))
                            self.assertIsNone(ind.get(qn("w:left")))
                        # 指南 2.3.7：段前段后 0 磅、固定 20 磅（line=400 twips, exact）
                        self.assertIsNotNone(pPr, f"{variant} table of figures 样式缺 w:pPr")
                        sp = pPr.find("w:spacing", ns) if pPr is not None else None
                        self.assertIsNotNone(sp, f"{variant} table of figures 样式缺 w:spacing")
                        if sp is not None:
                            # Word 在 SaveAs2 时会去掉值为 0 的 w:before/w:after
                            # （从 docDefaults 继承 0），TOC 1 也是如此。
                            self.assertIn(sp.get(qn("w:before")), (None, "0"),
                                          f"{variant} 清单条目样式段前不为 0")
                            self.assertIn(sp.get(qn("w:after")), (None, "0"),
                                          f"{variant} 清单条目样式段后不为 0")
                            self.assertEqual(sp.get(qn("w:line")), "400",
                                             f"{variant} 清单条目样式行距不是固定 20 磅")
                            self.assertEqual(sp.get(qn("w:lineRule")), "exact",
                                             f"{variant} 清单条目样式行距规则不是 fixed")
                self.assertEqual(len(tof_ids), 1, f"{variant} 应有且仅有一个 table of figures 样式：{tof_ids}")

                # 统一域机制：\c "图" / \c "表" 存在，旧的 \t "图注,4" 不存在
                instr = "".join(
                    (t.text or "") for t in document.iter(qn("w:instrText"))
                )
                self.assertIn('\\c "图"', instr, f"{variant} 缺少 \\c \"图\" 清单域")
                self.assertIn('\\c "表"', instr, f"{variant} 缺少 \\c \"表\" 清单域")
                self.assertNotIn('图注,4', instr, f"{variant} 仍在用 \\t \"图注,4\" 旧机制")
                self.assertNotIn('表注,4', instr, f"{variant} 仍在用 \\t \"表注,4\" 旧机制")

                # 条目顶格，且不含附录图表
                entries = 0
                for p in document.iter(qn("w:p")):
                    pPr = p.find(qn("w:pPr"))
                    if pPr is None:
                        continue
                    ps = pPr.find(qn("w:pStyle"))
                    if ps is None or ps.get(qn("w:val")) not in tof_ids:
                        continue
                    entries += 1
                    self.assertIsNone(
                        pPr.find(qn("w:ind")),
                        f"{variant} 图表清单条目段落仍含直接 w:ind（左缩进）",
                    )
                    self.assertIsNone(
                        pPr.find(qn("w:spacing")),
                        f"{variant} 图表清单条目段落仍含直接 w:spacing（盖掉样式层段间距）",
                    )
                    text = "".join((t.text or "") for t in p.iter(qn("w:t")))
                    self.assertNotIn("表A.", text, f"{variant} 附表清单含附录表条目：{text}")
                    self.assertNotIn("图A.", text, f"{variant} 插图清单含附录图条目：{text}")
                self.assertGreaterEqual(entries, 1, f"{variant} dotm 未找到图表清单条目段落")


class OfficialContentTest(unittest.TestCase):
    def test_disciplines_follow_guide_appendix_categories(self):
        config = _load_deg_cfg()
        academic = {item["name_cn"]: item["disciplines"] for item in config["academic"]}
        self.assertEqual(len(academic), 11)
        self.assertEqual(academic["经济学"], ["理论经济学", "应用经济学"])
        self.assertEqual(academic["历史学"], ["中国史", "世界史"])
        self.assertIn("统计学", academic["理学"])
        self.assertNotIn("统计学", academic["经济学"])
        self.assertIn("心理学", academic["教育学"])
        self.assertIn("力学", academic["工学"])
        self.assertIn("生物医学工程", academic["工学"])
        self.assertNotIn("交叉学科", academic)
        names = [name for group in academic.values() for name in group] + config["cross_disciplinary"]
        self.assertEqual(len(names), 59)
        self.assertEqual(len(set(names)), 59)
        self.assertIn("统计学", discipline_options(config, "经济学"))
        for category in ("理学", "工学"):
            self.assertIn("集成电路科学与工程", discipline_options(config, category))
            self.assertIn("计算机科学与技术", discipline_options(config, category))
        for category in ("工学", "艺术学"):
            self.assertIn("设计学", discipline_options(config, category))
        self.assertNotIn("交叉学科硕士学位", degree_display_options(config))
        for item in config["professional"]:
            self.assertEqual(discipline_options(config, item["name_cn"]), [])

    def test_english_discipline_uses_two_paragraphs_without_soft_break(self):
        with ZipFile(product_paths()["docx"]) as archive:
            doc = etree.fromstring(archive.read("word/document.xml"))
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        cc = doc.xpath('//w:sdt[w:sdtPr/w:tag[@w:val="英文学科"]]', namespaces=ns)[0]
        self.assertEqual("".join(cc.xpath('.//w:t/text()', namespaces=ns)), "Computer Science and Technology")
        self.assertEqual(cc.xpath('.//w:br', namespaces=ns), [])
        prefix = cc.getparent().getprevious()
        self.assertEqual("".join(prefix.xpath('.//w:t/text()', namespaces=ns)), "in")
        self.assertEqual(prefix.xpath('.//w:sdt', namespaces=ns), [])

    def test_academic_degrees(self):
        config = _load_deg_cfg()
        self.assertEqual(degree_english(config, "工学"), "Master of Science")
        for item in config["academic"]:
            self.assertIn(item["master_en"], ("Master of Arts", "Master of Science"))
            self.assertEqual(item["doctor_en"], "Doctor of Philosophy")

    def test_professional_degrees_follow_guide(self):
        config = _load_deg_cfg()
        for category, expected in (("法律", "Juris Master"), ("体育", "Master of Science in Physical Education"),
                                   ("电子信息", "Master of Electronic and Information Engineering"),
                                   ("资源与环境", "Master of Resources and Environmental Engineering")):
            self.assertEqual(degree_english(config, category), expected)
        options = degree_display_options(config)
        self.assertNotIn("金融博士专业学位", options)
        self.assertIn("教育博士专业学位", options)
        self.assertNotIn("教育硕士专业学位", options)
        with self.assertRaises(ValueError):
            degree_english(config, "金融", "博士")

    def test_official_graduate_text(self):
        with ZipFile(product_paths()["docx"]) as archive:
            doc = etree.fromstring(archive.read("word/document.xml"))
        text = "".join(doc.xpath('//*[local-name()="t"]/text()'))
        self.assertIn("其中包括但不限于：（1）", text)
        self.assertIn("所取得的成果，不包含涉及国家秘密的内容。", text)

    def test_continuation_entry_is_disabled(self):
        for variant in ("graduate", "undergraduate"):
            ribbon = etree.parse(str(product_paths(variant)["ribbon"]))
            self.assertEqual(ribbon.xpath('//*[@id="btnContinuedTable"]'), [])
        source = (ROOT / "src/dotm/vba/modCaption.bas").read_text(encoding="utf-8")
        self.assertNotRegex(source, r"(?m)^Public Sub InsertContinuedTableCaption\b")


if __name__ == "__main__":
    unittest.main()

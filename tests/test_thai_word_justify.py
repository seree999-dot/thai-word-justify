import builtins
import re
import sys
import tempfile
import unittest
from pathlib import Path
from docx.oxml.ns import qn

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "scripts"))

import thai_word_justify as twj  # noqa: E402


class TestThaiWordJustify(unittest.TestCase):
    def test_insert_thai_zwsp_clean_idempotent_and_punctuation(self):
        sample = "ระบบติดตามการฝึกงานของนักศึกษา (Student) ดีมากๆ"
        first = twj.insert_thai_zwsp_clean(sample)
        second = twj.insert_thai_zwsp_clean(first)
        self.assertIn("\u200b", first)
        self.assertEqual(first, second)
        self.assertNotIn("\u200b\u200b", first)
        self.assertNotIn("\u200bๆ", first)
        self.assertIn("(Student)", first)

    def test_to_thai_numerals(self):
        self.assertEqual(twj.to_thai_numerals("หน้า 12 / 34"), "หน้า ๑๒ / ๓๔")

    def test_normalize_thai_heading_number(self):
        self.assertEqual(twj.normalize_thai_heading_number("1. หัวข้อใหญ่"), "1.  หัวข้อใหญ่")
        self.assertEqual(twj.normalize_thai_heading_number("1.1. หัวข้อย่อยระดับที่ 1"), "1.1  หัวข้อย่อยระดับที่ 1")
        self.assertEqual(twj.normalize_thai_heading_number("1.1.1. หัวข้อย่อยระดับที่ 2"), "1.1.1  หัวข้อย่อยระดับที่ 2")
        self.assertEqual(twj.normalize_thai_heading_number("1.1.2.1. หัวข้อย่อยระดับที่ 3"), "1.1.2.1  หัวข้อย่อยระดับที่ 3")
        self.assertEqual(twj.normalize_thai_heading_number("1) หัวข้อย่อยระดับที่ 4"), "1)  หัวข้อย่อยระดับที่ 4")

    def test_presets_geometry(self):
        doc = Document()
        self.assertEqual(
            twj.configure_thai_a4_margins(
                doc,
                top=twj.PRESETS["proposal"]["top"],
                bottom=twj.PRESETS["proposal"]["bottom"],
                left=twj.PRESETS["proposal"]["left"],
                right=twj.PRESETS["proposal"]["right"],
            ),
            16.0,
        )
        self.assertEqual(
            twj.configure_thai_a4_margins(
                doc,
                top=twj.PRESETS["academic"]["top"],
                bottom=twj.PRESETS["academic"]["bottom"],
                left=twj.PRESETS["academic"]["left"],
                right=twj.PRESETS["academic"]["right"],
            ),
            14.65,
        )

    def test_heading_hierarchy_levels(self):
        doc = Document()
        twj.configure_thai_a4_margins(doc)
        p_t = twj.add_thai_heading(doc, "แบบที่ 1", level="title")
        p_1 = twj.add_thai_heading(doc, "1. หัวข้อใหญ่", level="h1")
        p_b1 = twj.add_thai_body(doc, "ย่อหน้าแรกใต้หัวข้อใหญ่ที่มีความยาวเพียงพอ", under_level="h1")
        p_2 = twj.add_thai_heading(doc, "1.1. หัวข้อย่อยระดับที่ 1", level="h2")
        p_b2 = twj.add_thai_body(doc, "ย่อหน้าใต้หัวข้อย่อยระดับที่ 1 ที่เยื้องสิบเคาะ", under_level="h2")
        p_3 = twj.add_thai_heading(doc, "1.1.1. หัวข้อย่อยระดับที่ 2", level="h3")
        p_4 = twj.add_thai_heading(doc, "1.1.2.1. หัวข้อย่อยระดับที่ 3", level="h4")
        p_5 = twj.add_thai_heading(doc, "1) หัวข้อย่อยระดับที่ 4", level="h5")

        self.assertEqual(p_t.alignment, WD_ALIGN_PARAGRAPH.CENTER)
        self.assertEqual(p_t.runs[0].font.size.pt, 20.0)
        self.assertTrue(p_t.runs[0].bold)

        # Visual start = left_indent + first_line_indent
        for para, exp_start, exp_hang in [
            (p_1, 0.0, 0.65),
            (p_2, 1.0, 0.80),
            (p_3, 1.8, 1.00),
            (p_4, 2.8, 1.20),
            (p_5, 4.0, 0.65),
        ]:
            li = para.paragraph_format.left_indent.cm
            fli = para.paragraph_format.first_line_indent.cm
            self.assertAlmostEqual(li + fli, exp_start, places=2)
            self.assertAlmostEqual(fli, -exp_hang, places=2)

        self.assertAlmostEqual(p_b1.paragraph_format.first_line_indent.cm, 1.0, places=2)
        self.assertAlmostEqual(p_b2.paragraph_format.first_line_indent.cm, 2.0, places=2)

        with tempfile.TemporaryDirectory() as tmp:
            raw_path = Path(tmp) / "raw_h.docx"
            fixed_path = Path(tmp) / "fixed_h.docx"
            d2 = Document()
            d2.add_paragraph("แบบที่ 1")
            d2.add_paragraph("1. หัวข้อใหญ่")
            d2.add_paragraph("เนื้อหาใต้หัวข้อใหญ่ที่มีความยาวเพียงพอสำหรับการจัดแนวแบบกั้นหน้าและกั้นหลังให้สวยงาม")
            d2.add_paragraph("1.1. หัวข้อย่อยระดับที่ 1")
            d2.add_paragraph("เนื้อหาใต้หัวข้อย่อยระดับที่ 1 ที่เยื้องสิบเคาะและมีรายละเอียดต่อเนื่องหลายบรรทัด")
            d2.add_paragraph("1.1.1. หัวข้อย่อยระดับที่ 2")
            d2.add_paragraph("1.1.2.1. หัวข้อย่อยระดับที่ 3")
            d2.add_paragraph("1) หัวข้อย่อยระดับที่ 4")
            d2.save(str(raw_path))

            twj.fix_existing_docx(raw_path, fixed_path)
            df = Document(str(fixed_path))
            self.assertEqual(df.paragraphs[0].alignment, WD_ALIGN_PARAGRAPH.CENTER)
            self.assertEqual(df.paragraphs[0].runs[0].font.size.pt, 20.0)
            self.assertTrue(df.paragraphs[1].text.startswith("1.  "))
            self.assertAlmostEqual(df.paragraphs[2].paragraph_format.first_line_indent.cm, 1.0, places=2)
            self.assertTrue(df.paragraphs[3].text.startswith("1.1  "))
            self.assertAlmostEqual(
                df.paragraphs[3].paragraph_format.left_indent.cm + df.paragraphs[3].paragraph_format.first_line_indent.cm,
                1.0,
                places=2,
            )
            self.assertAlmostEqual(df.paragraphs[4].paragraph_format.first_line_indent.cm, 2.0, places=2)
            self.assertTrue(df.paragraphs[5].text.startswith("1.1.1  "))
            self.assertTrue(df.paragraphs[6].text.startswith("1.1.2.1  "))
            self.assertTrue(df.paragraphs[7].text.startswith("1)  "))
            ok, lines = twj.check_docx(fixed_path)
            self.assertTrue(ok, "\n".join(lines))

    def test_multiline_heading_hanging_indent(self):
        doc = Document()
        twj.configure_thai_a4_margins(doc)
        p_long_h2 = twj.add_thai_heading(
            doc,
            "1.1  วัตถุประสงค์เชิงยุทธศาสตร์ของการพัฒนาระบบสารสนเทศเพื่อติดตามการฝึกงานนักศึกษา",
            level="h2",
        )
        p_long_h4 = twj.add_thai_heading(
            doc,
            "1.1.2.1  แนวทางการควบคุมสิทธิ์และการตรวจสอบข้อมูลย้อนหลังสำหรับผู้ประสานงาน",
            level="h4",
        )
        self.assertAlmostEqual(p_long_h2.paragraph_format.left_indent.cm, 1.80, places=2)
        self.assertAlmostEqual(p_long_h2.paragraph_format.first_line_indent.cm, -0.80, places=2)
        self.assertAlmostEqual(p_long_h4.paragraph_format.left_indent.cm, 4.00, places=2)
        self.assertAlmostEqual(p_long_h4.paragraph_format.first_line_indent.cm, -1.20, places=2)

    def test_fix_and_check_pass(self):
        with tempfile.TemporaryDirectory() as tmp:
            raw_path = Path(tmp) / "raw.docx"
            fixed_path = Path(tmp) / "fixed.docx"
            doc = Document()
            doc.add_paragraph(
                "การบริหารจัดการการฝึกงานของนักศึกษาในปัจจุบันยังพึ่งพาเอกสารกระดาษ "
                "ทำให้ตรวจสอบสถานะได้ยากและล่าช้ากว่ากำหนดการที่วางไว้"
            )
            doc.save(str(raw_path))

            twj.fix_existing_docx(raw_path, fixed_path, preset="official", thai_numerals=True)
            ok, lines = twj.check_docx(fixed_path)
            self.assertTrue(ok, "\n".join(lines))

    def test_check_detects_trailing_dot_subheading(self):
        with tempfile.TemporaryDirectory() as tmp:
            bad_path = Path(tmp) / "trailing_dot.docx"
            doc = Document()
            twj.configure_thai_a4_margins(doc)
            p_h = doc.add_paragraph()
            twj.apply_thai_run_style(p_h.add_run(twj.insert_thai_zwsp_clean("1.1. วัตถุประสงค์ที่มีจุดเกินท้ายเลขข้อ")), size_pt=16, bold=True)
            twj.add_thai_body(doc, "เนื้อหาปกติสำหรับทดสอบการตรวจสอบจุดเกินท้ายเลขหัวข้อแบบที่ 1", under_level="h2")
            doc.save(str(bad_path))

            ok, lines = twj.check_docx(bad_path)
            self.assertFalse(ok)
            self.assertTrue(any("trailing dot" in line for line in lines), "\n".join(lines))

    def test_check_detects_table_overflow(self):
        with tempfile.TemporaryDirectory() as tmp:
            bad_path = Path(tmp) / "overflow.docx"
            doc = Document()
            twj.configure_thai_a4_margins(doc)
            p = doc.add_paragraph()
            twj.set_thai_justify(p)
            twj.apply_thai_run_style(p.add_run(twj.insert_thai_zwsp_clean("ข้อความภาษาไทยตัวอย่างสำหรับทดสอบตารางล้นขอบ")))

            table = doc.add_table(rows=1, cols=2)
            tblPr = table._tbl.tblPr
            tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{int(19.0 * 567)}" w:type="dxa"/>'))
            for cell in table.rows[0].cells:
                cell.width = Cm(9.5)
            doc.save(str(bad_path))

            ok, lines = twj.check_docx(bad_path)
            self.assertFalse(ok)
            self.assertTrue(any("overflows printable width" in line for line in lines), "\n".join(lines))

    def test_check_detects_missing_thai_justify(self):
        with tempfile.TemporaryDirectory() as tmp:
            bad_path = Path(tmp) / "no_justify.docx"
            doc = Document()
            twj.configure_thai_a4_margins(doc)
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            twj.apply_thai_run_style(p.add_run(twj.insert_thai_zwsp_clean("ข้อความที่จัดชิดซ้ายธรรมดา")))
            doc.save(str(bad_path))

            ok, lines = twj.check_docx(bad_path)
            self.assertFalse(ok)
            self.assertTrue(any("THAI_JUSTIFY" in line for line in lines), "\n".join(lines))

    def test_fallback_thai_splitter_on_screenshot_paragraphs(self):
        samples = [
            "เป็นเทคนิคการสอนที่เริ่มต้นด้วยการให้ผู้เรียนแต่ละคนคิดหาคำตอบด้วยตนเอง (Think) จากนั้นจับคู่กับเพื่อนเพื่อแลกเปลี่ยนความคิดเห็นและปรับปรุงคำตอบให้สมบูรณ์ยิ่งขึ้น (Pair) และสุดท้ายนำเสนอแนวคิดของคู่ตนเองต่อชั้นเรียน (Share) เทคนิคนี้ช่วยให้ผู้เรียนทุกคนมีส่วนร่วมและลดความตระหนกในการตอบคำถามหน้าชั้นเรียน",
            "กระบวนการต่อภาพ หรือ Jigsaw แบ่งผู้เรียนออกเป็นกลุ่มบ้าน (Home Group) แต่ละคนรับผิดชอบหัวข้อย่อยที่แตกต่างกัน จากนั้นแยกย้ายไปรวมกับสมาชิกกลุ่มอื่นที่ได้รับหัวข้อเดียวกันเพื่อศึกษาและหารือจนเชี่ยวชาญ (Expert Group) แล้วจึงกลับมาถ่ายทอดความรู้ให้เพื่อนในกลุ่มบ้านของตนเองฟังจนครบทุกหัวข้อ",
        ]
        for s in samples:
            first = twj.insert_thai_zwsp_clean(s, engine="fallback")
            second = twj.insert_thai_zwsp_clean(first, engine="fallback")
            self.assertEqual(first, second)
            self.assertIn("\u200b", first)
            self.assertNotIn("\u200b\u200b", first)
            self.assertIsNone(re.search(r"\u200b[ๆฯ\u0E31\u0E34-\u0E3A\u0E47-\u0E4E]", first))
            thai_chunks = [c for run in re.findall(r"[\u0E00-\u0E7F\u200b]+", first) for c in run.split("\u200b") if c]
            self.assertTrue(all(len(c) < 20 for c in thai_chunks), f"Long chunk in {thai_chunks}")
        split1 = twj.insert_thai_zwsp_clean(samples[0], engine="fallback")
        for token in ("(Think)", "(Pair)", "(Share)"):
            self.assertIn(token, split1)
        split2 = twj.insert_thai_zwsp_clean(samples[1], engine="fallback")
        for token in ("Jigsaw", "(Home Group)", "(Expert Group)"):
            self.assertIn(token, split2)

    def test_add_thai_body_strips_soft_line_breaks(self):
        with tempfile.TemporaryDirectory() as tmp:
            out_path = Path(tmp) / "no_soft_br.docx"
            doc = Document()
            twj.configure_thai_a4_margins(doc)
            twj.add_thai_heading(doc, "2.1  เทคนิค Think-Pair-Share", level="h2")
            p = twj.add_thai_body(
                doc,
                "เป็นเทคนิคการสอนที่เริ่มต้นด้วยการให้ผู้เรียนแต่ละคนคิดหาคำตอบด้วยตนเอง (Think)\nจากนั้นจับคู่กับเพื่อนเพื่อแลกเปลี่ยนความคิดเห็นและปรับปรุงคำตอบให้สมบูรณ์ยิ่งขึ้น (Pair)",
                under_level="h2",
            )
            self.assertEqual(len(p._p.findall(".//" + qn("w:br"))), 0)
            self.assertNotIn("\n", p.text)
            doc.save(str(out_path))
            ok, lines = twj.check_docx(out_path)
            self.assertTrue(ok, "\n".join(lines))

    def test_check_detects_long_unbroken_thai_run_and_soft_break(self):
        raw_p1 = "เป็นเทคนิคการสอนที่เริ่มต้นด้วยการให้ผู้เรียนแต่ละคนคิดหาคำตอบด้วยตนเอง"
        with tempfile.TemporaryDirectory() as tmp:
            unbroken_path = Path(tmp) / "unbroken.docx"
            doc1 = Document()
            twj.configure_thai_a4_margins(doc1)
            p1 = doc1.add_paragraph()
            twj.set_thai_justify(p1)
            twj.apply_thai_run_style(p1.add_run(raw_p1))
            doc1.save(str(unbroken_path))
            ok1, lines1 = twj.check_docx(unbroken_path)
            self.assertFalse(ok1)
            self.assertTrue(any("unbroken Thai run" in line for line in lines1), "\n".join(lines1))

            soft_br_path = Path(tmp) / "soft_br.docx"
            doc2 = Document()
            twj.configure_thai_a4_margins(doc2)
            p2 = doc2.add_paragraph()
            twj.set_thai_justify(p2)
            r = p2.add_run(twj.insert_thai_zwsp_clean("เป็นเทคนิคการสอนที่เริ่มต้นด้วยการให้ผู้เรียน"))
            twj.apply_thai_run_style(r)
            r.add_break()
            r2 = p2.add_run(twj.insert_thai_zwsp_clean("แต่ละคนคิดหาคำตอบด้วยตนเอง"))
            twj.apply_thai_run_style(r2)
            doc2.save(str(soft_br_path))
            ok2, lines2 = twj.check_docx(soft_br_path)
            self.assertFalse(ok2)
            self.assertTrue(any("soft line breaks" in line for line in lines2), "\n".join(lines2))

    def test_inline_gemini_recipe_passes_check_without_pythainlp(self):
        guide_md = (REPO_ROOT / "references" / "ooxml-thai-guide.md").read_text(encoding="utf-8")
        m = re.search(r"## 6\. Inline `python-docx` Recipe.*?```python\n(.*?)```", guide_md, flags=re.DOTALL)
        self.assertIsNotNone(m, "Inline python-docx recipe block not found in ooxml-thai-guide.md")
        code = m.group(1)

        orig_import = builtins.__import__

        def blocked_import(name, globals=None, locals=None, fromlist=(), level=0):
            if name in ("pythainlp", "icu") or name.startswith(("pythainlp.", "icu.")):
                raise ImportError(f"Simulated Gemini sandbox without {name}")
            return orig_import(name, globals, locals, fromlist, level)

        ns = {}
        try:
            builtins.__import__ = blocked_import
            exec(compile(code, "ooxml_inline_recipe", "exec"), ns)
            with tempfile.TemporaryDirectory() as tmp:
                out_path = Path(tmp) / "gemini_inline.docx"
                doc = ns["setup_thai_docx"]()
                ns["add_thai_heading"](doc, "2.  เทคนิคการจัดการเรียนรู้แบบร่วมมือ", level="h1")
                ns["add_thai_heading"](doc, "2.1  เทคนิค Think-Pair-Share", level="h2")
                ns["add_thai_body"](
                    doc,
                    "เป็นเทคนิคการสอนที่เริ่มต้นด้วยการให้ผู้เรียนแต่ละคนคิดหาคำตอบด้วยตนเอง (Think) "
                    "จากนั้นจับคู่กับเพื่อนเพื่อแลกเปลี่ยนความคิดเห็นและปรับปรุงคำตอบให้สมบูรณ์ยิ่งขึ้น (Pair) "
                    "และสุดท้ายนำเสนอแนวคิดของคู่ตนเองต่อชั้นเรียน (Share) "
                    "เทคนิคนี้ช่วยให้ผู้เรียนทุกคนมีส่วนร่วมและลดความตระหนกในการตอบคำถามหน้าชั้นเรียน",
                    under_level="h2",
                )
                ns["add_thai_heading"](doc, "2.2  เทคนิค Jigsaw Cooperative Learning", level="h2")
                ns["add_thai_body"](
                    doc,
                    "กระบวนการต่อภาพ หรือ Jigsaw แบ่งผู้เรียนออกเป็นกลุ่มบ้าน (Home Group) "
                    "แต่ละคนรับผิดชอบหัวข้อย่อยที่แตกต่างกัน จากนั้นแยกย้ายไปรวมกับสมาชิกกลุ่มอื่นที่ได้รับหัวข้อเดียวกันเพื่อศึกษาและหารือจนเชี่ยวชาญ (Expert Group) "
                    "แล้วจึงกลับมาถ่ายทอดความรู้ให้เพื่อนในกลุ่มบ้านของตนเองฟังจนครบทุกหัวข้อ",
                    under_level="h2",
                )
                for p in doc.paragraphs:
                    for run in p.runs:
                        rPr = run._r.rPr
                        self.assertIsNotNone(rPr)
                        self.assertLessEqual(len(rPr.findall(qn("w:sz"))), 1)
                        self.assertLessEqual(len(rPr.findall(qn("w:szCs"))), 1)
                doc.save(str(out_path))
                ok, lines = twj.check_docx(out_path)
                self.assertTrue(ok, "\n".join(lines))
        finally:
            builtins.__import__ = orig_import

    def test_gemini_skill_md_self_contained_recipe_without_pythainlp(self):
        skill_md = (REPO_ROOT / "gemini-edition" / "thai-word-justify" / "SKILL.md").read_text(encoding="utf-8")
        self.assertNotRegex(skill_md, r"scripts/|pip install")
        m = re.search(
            r"## Mandatory Inline Python Builder.*?```python\n(.*?)```",
            skill_md,
            flags=re.DOTALL,
        )
        self.assertIsNotNone(m, "Mandatory Inline Python Builder block not found in Gemini SKILL.md")
        code = m.group(1)

        orig_import = builtins.__import__

        def blocked_import(name, globals=None, locals=None, fromlist=(), level=0):
            if name in ("pythainlp", "icu") or name.startswith(("pythainlp.", "icu.")):
                raise ImportError(f"Simulated Free Gemini sandbox without {name}")
            return orig_import(name, globals, locals, fromlist, level)

        ns = {}
        try:
            builtins.__import__ = blocked_import
            exec(compile(code, "gemini_skill_md_inline", "exec"), ns)
            with tempfile.TemporaryDirectory() as tmp:
                out_path = Path(tmp) / "gemini_self_contained.docx"
                doc = ns["setup_thai_docx"]()
                ns["add_thai_heading"](doc, "2.  เทคนิคการจัดการเรียนรู้แบบร่วมมือ", level="h1")
                ns["add_thai_heading"](doc, "2.1  เทคนิค Think-Pair-Share", level="h2")
                ns["add_thai_body"](
                    doc,
                    "เป็นเทคนิคการสอนที่เริ่มต้นด้วยการให้ผู้เรียนแต่ละคนคิดหาคำตอบด้วยตนเอง (Think) "
                    "จากนั้นจับคู่กับเพื่อนเพื่อแลกเปลี่ยนความคิดเห็นและปรับปรุงคำตอบให้สมบูรณ์ยิ่งขึ้น (Pair) "
                    "และสุดท้ายนำเสนอแนวคิดของคู่ตนเองต่อชั้นเรียน (Share) "
                    "เทคนิคนี้ช่วยให้ผู้เรียนทุกคนมีส่วนร่วมและลดความตระหนกในการตอบคำถามหน้าชั้นเรียน",
                    under_level="h2",
                )
                ns["add_thai_heading"](doc, "2.2  เทคนิค Jigsaw Cooperative Learning", level="h2")
                ns["add_thai_body"](
                    doc,
                    "กระบวนการต่อภาพ หรือ Jigsaw แบ่งผู้เรียนออกเป็นกลุ่มบ้าน (Home Group) "
                    "แต่ละคนรับผิดชอบหัวข้อย่อยที่แตกต่างกัน จากนั้นแยกย้ายไปรวมกับสมาชิกกลุ่มอื่นที่ได้รับหัวข้อเดียวกันเพื่อศึกษาและหารือจนเชี่ยวชาญ (Expert Group) "
                    "แล้วจึงกลับมาถ่ายทอดความรู้ให้เพื่อนในกลุ่มบ้านของตนเองฟังจนครบทุกหัวข้อ",
                    under_level="h2",
                )
                ns["verify_thai_docx"](doc)
                doc.save(str(out_path))
                ok, lines = twj.check_docx(out_path)
                self.assertTrue(ok, "\n".join(lines))

                # Ensure verify_thai_docx fails loudly if a raw unbroken THAI_JUSTIFY paragraph is added
                bad_doc = ns["setup_thai_docx"]()
                bad_p = bad_doc.add_paragraph("เป็นเทคนิคการสอนที่เริ่มต้นด้วยการให้ผู้เรียนแต่ละคนคิดหาคำตอบด้วยตนเอง")
                bad_p.alignment = twj.WD_ALIGN_PARAGRAPH.THAI_JUSTIFY
                with self.assertRaises(AssertionError):
                    ns["verify_thai_docx"](bad_doc)
        finally:
            builtins.__import__ = orig_import


if __name__ == "__main__":
    unittest.main()

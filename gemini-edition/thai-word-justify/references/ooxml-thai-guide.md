# OOXML Reference for Thai Microsoft Word Formatting

Reference details for OpenXML tags required for publication-grade Thai margins, **แบบที่ 1** heading numbering & cascading indentation, and justification in `.docx` documents.

## 1. Alignment (`w:jc`)

| Word Behavior | OOXML Tag | Use Case |
| :--- | :--- | :--- |
| Thai Distributed (`THAI_JUSTIFY`) | `<w:jc w:val="thaiDistribute"/>` | Multi-line Thai prose, callout boxes, multi-line bullets |
| Center (`CENTER`) | `<w:jc w:val="center"/>` | Title / Chapter headings (ชื่อเรื่อง / ชื่อบท `18–20pt`) |
| Left (`LEFT`) | `<w:jc w:val="left"/>` | Numbered headings (`1.`, `1.1`, `1.1.1`, `1.1.2.1`, `1)`), metadata, narrow table cells |
| Standard Justify (`JUSTIFY`) | `<w:jc w:val="both"/>` | Avoid for Thai — stretches visible spaces awkwardly |
| Distribute (`DISTRIBUTE`) | `<w:jc w:val="distribute"/>` | Avoid — stretches the final short line of a paragraph |

## 2. Complex Script Fonts & Language (`w:rPr`)

Microsoft Word relies on Complex Script (`cs`) font properties and `w:bidi="th-TH"` to engage its Thai shaping and justification engine:

```xml
<w:rPr>
  <w:rFonts w:ascii="TH Sarabun New" w:hAnsi="TH Sarabun New" w:cs="TH Sarabun New" w:eastAsia="TH Sarabun New"/>
  <w:bCs/>
  <w:sz w:val="32"/>
  <w:szCs w:val="32"/>
  <w:lang w:val="en-US" w:bidi="th-TH"/>
</w:rPr>
```

- Font sizes are in **half-points** (`16pt` = `32`, `18pt` = `36`, `20pt` = `40`, `14pt` = `28`).
- Omitting `w:szCs` causes Thai text to render at Word's default 10–11pt while Latin text renders at 16pt.

## 3. A4 Thai Page Geometry (`1 cm = 567 dxa`)

- A4 width: `21.0 cm`, height: `29.7 cm`.
- Official/Proposal Thai margins: Left (กั้นหน้า) `3.0 cm`, Right (กั้นหลัง) `2.0 cm`, Top `2.5 cm`, Bottom `2.0 cm` → printable width `16.0 cm` (`9072 dxa`).
- Academic/Thesis margins: Left `3.81 cm`, Right `2.54 cm`, Top `2.54 cm`, Bottom `2.54 cm` → printable width `14.65 cm` (`8307 dxa`).

## 4. Tables Matching Printable Width

Set `<w:tblW w:w="9072" w:type="dxa"/>` (or `8307` for academic) and `<w:tblLayout w:type="fixed"/>` so tables align flush with both margins. Add `<w:tblHeader/>` on row 0 to repeat column headers across page breaks, and `<w:cantSplit/>` on every row to avoid mid-row page splits.

## 5. Common Failure Modes

- **Stretched Thai letter spacing (`แ ต่ ล ะ ค น ...` / ฟันหลอ) under `thaiDistribute`**: Caused by missing Zero-Width Space (`\u200b` / ZWSP) word-break cues in long Thai sentences (`>= 28` characters without spaces) — Word pushes the whole unbroken Thai run to the next line and stretches every character on the short previous line — OR by soft line breaks (`\n` / `<w:br/>`) inside a `THAI_JUSTIFY` paragraph. Always pass every Thai paragraph through `insert_thai_zwsp()` and strip soft line breaks.
- **Trailing dot on multi-level numbers (`1.1.`, `1.1.1.`)**: Only level 1 (`1.`) has a trailing dot; remove trailing dots on `1.1`, `1.1.1`, `1.1.2.1`, use `1)` for level 4, and keep **2 spaces** after the number.
- **Ragged right margin despite `thaiDistribute`**: Missing `w:bidi="th-TH"` or long Thai runs without `U+200B` word-break cues.
- **Double `U+200B` after re-processing**: Always strip existing `\u200b` before inserting word breaks.
- **Orphaned closing parentheses, combining marks, or `ๆ`**: Never insert `\u200b` before `ๆ`, `ฯ`, or Thai combining vowels/tone marks (`\u0E31`, `\u0E34–\u0E3A`, `\u0E47–\u0E4E`).

## 6. Inline `python-docx` Recipe (Zero External Dependencies)

Copy-ready helper supporting all **แบบที่ 1** heading levels (`title`, `h1`–`h5`), 3-tier Thai word breaking (`pythainlp` → `PyICU` → pure-Python fallback), soft-break stripping, and context-aware `body` indents (`1.0 cm` under `1.`, `2.0 cm` under `1.1`+):

```python
import re
from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ZWS = "\u200b"
_THAI_RE = re.compile(r"([\u0E00-\u0E7F]+)")
_LEAD_V_RE = re.compile(r"(?<!^)([เแโใไ])")
_AM_V_RE = re.compile(r"(ำ)(?=[\u0E01-\u0E2E\u0E40-\u0E44])")
_A_V_RE = re.compile(r"(?<=[\u0E00-\u0E7F]{3})(ะ)(?=(?!บบ|บวน|หนก|สิทธิ)[\u0E01-\u0E2E\u0E40-\u0E44])")
_MK_RE = re.compile(
    r"(?<![\u200bเแโใไ])(อย่างไรก็ตาม|กระบวนการ|รับผิดชอบ|ปรับปรุง|เกี่ยวกับ|เนื่องจาก|นอกจากนี้|สำหรับ|ระหว่าง|"
    r"สามารถ|ประเมิน|ตรวจสอบ|นักศึกษา|อาจารย์|ผู้เรียน|ผู้บริหาร|ผู้สอน|บุคลากร|สถาบัน|สมาชิก|โครงการ|เอกสาร|รายงาน|"
    r"พัฒนา|ศึกษา|เทคนิค|หัวข้อ|ข้อมูล|ระบบ|กลุ่ม|เพื่อน|ทุกคน|แต่ละ|ดังนั้น|จากนั้น|แล้วจึง|ทั้งนี้|ถ่ายทอด|หารือ|สนับสนุน|ประสิทธิภาพ|"
    r"การ|ความ|และ|หรือ|ซึ่ง|เพื่อ|โดย|จาก|กับ|ของ|ใน|เป็น|ไม่|ได้|ให้|จะ|ต้อง|ช่วย|ตาม|ต่อ|จน|ครบ|แล้ว|จึง|อย่าง|"
    r"ขึ้น|ลง|ออก|เข้า|ไป|มา|นี้|นั้น|ว่า|คือ|ผู้|ต่าง|กัน|ร่วม|ส่วน)"
)
_LONG_FB_RE = re.compile(r"(?<=[\u0E30-\u0E3A\u0E47-\u0E4E][\u0E01-\u0E2E])(?=[\u0E01-\u0E2E][\u0E30-\u0E3A\u0E47])")
_UNSAFE_ZWS_RE = re.compile(r"\u200b+([ๆฯ\u0E31\u0E34-\u0E3A\u0E47-\u0E4E])")

def _split_thai_fb(run_text):
    s = _LEAD_V_RE.sub(lambda m: ZWS + m.group(1), run_text)
    s = _AM_V_RE.sub(lambda m: m.group(1) + ZWS, s)
    s = _A_V_RE.sub(lambda m: m.group(1) + ZWS, s)
    s = _MK_RE.sub(lambda m: ZWS + m.group(1), s)
    s = ZWS.join(_LONG_FB_RE.sub(ZWS, c) if len(c) >= 20 else c for c in s.split(ZWS))
    return re.sub(r"\u200b{2,}", ZWS, _UNSAFE_ZWS_RE.sub(lambda m: m.group(1), s)).strip(ZWS)

def insert_thai_zwsp(text):
    if not text:
        return text
    tok_fn = None
    try:
        from pythainlp import word_tokenize as _wt
        tok_fn = lambda s: _wt(s, engine="newmm")
    except ImportError:
        try:
            import icu
            def tok_fn(s):
                bi = icu.BreakIterator.createWordInstance(icu.Locale("th"))
                bi.setText(s)
                res, pos = [], bi.first()
                for end in bi:
                    res.append(s[pos:end])
                    pos = end
                return res
        except ImportError:
            pass
    out = []
    for part in _THAI_RE.split(text.replace(ZWS, "")):
        if _THAI_RE.fullmatch(part):
            if tok_fn is not None:
                joined = ZWS.join(_split_thai_fb(t) if len(t) >= 18 else t for t in tok_fn(part) if t)
            else:
                joined = _split_thai_fb(part)
            out.append(re.sub(r"\u200b{2,}", ZWS, _UNSAFE_ZWS_RE.sub(lambda m: m.group(1), joined)).strip(ZWS))
        else:
            out.append(part)
    return "".join(out)

def _get_or_add(parent, tag, prepend=False):
    el = parent.find(qn(tag))
    if el is None:
        el = OxmlElement(tag)
        parent.insert(0, el) if prepend else parent.append(el)
    return el

def _set_rpr_thai(rPr, font="TH Sarabun New", size=16, bold=False, italic=False, include_sz=True):
    rf = _get_or_add(rPr, "w:rFonts", prepend=True)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(a), font)
    hp = str(int(round(size * 2)))
    for t in (("w:sz", "w:szCs") if include_sz else ("w:szCs",)):
        _get_or_add(rPr, t).set(qn("w:val"), hp)
    if bold:
        _get_or_add(rPr, "w:bCs")
    if italic:
        _get_or_add(rPr, "w:iCs")
    lg = _get_or_add(rPr, "w:lang")
    lg.set(qn("w:val"), "en-US")
    lg.set(qn("w:bidi"), "th-TH")

def setup_thai_docx(left=3.0, right=2.0, top=2.5, bottom=2.0, font="TH Sarabun New", size=16):
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21.0), Cm(29.7)
    s.left_margin, s.right_margin = Cm(left), Cm(right)
    s.top_margin, s.bottom_margin = Cm(top), Cm(bottom)
    n = doc.styles["Normal"]
    n.font.name, n.font.size = font, Pt(size)
    n.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.THAI_JUSTIFY
    n.paragraph_format.line_spacing = 1.15
    _set_rpr_thai(n.element.get_or_add_rPr(), font=font, size=size, include_sz=False)
    dd = _get_or_add(doc.styles.element, "w:docDefaults", prepend=True)
    rpd = _get_or_add(dd, "w:rPrDefault", prepend=True)
    _set_rpr_thai(_get_or_add(rpd, "w:rPr"), font=font, size=size, include_sz=True)
    return doc

def _style_run(r, size=16, bold=False, italic=False, font="TH Sarabun New"):
    r.font.name, r.font.size, r.bold, r.italic = font, Pt(size), bold, italic
    _set_rpr_thai(r._r.get_or_add_rPr(), font=font, size=size, bold=bold, italic=italic, include_sz=True)

def norm_num(text):
    t = text.lstrip()
    t = re.sub(r"^(\d+(?:\.\d+){1,3})\.?\s+", r"\1  ", t)
    t = re.sub(r"^(\d+\))\s+", r"\1  ", t)
    return re.sub(r"^(\d+)\.?\s+", r"\1.  ", t)

def add_thai_heading(doc, text, level="h1", bold=None, italic=False, font="TH Sarabun New"):
    specs = {"title": (20, True, "CENTER", 0.0, 0.0), "h1": (18, True, "LEFT", 0.0, 0.65), "h2": (16, True, "LEFT", 1.0, 0.80), "h3": (16, False, "LEFT", 1.8, 1.00), "h4": (16, False, "LEFT", 2.8, 1.20), "h5": (16, False, "LEFT", 4.0, 0.65)}
    sz, b, align, ind, hang = specs[level]
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if align == "CENTER" else WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.left_indent = Cm(round(ind + hang, 2))
    if hang > 0:
        p.paragraph_format.first_line_indent = Cm(-hang)
    txt = text if level == "title" else norm_num(text)
    _style_run(p.add_run(insert_thai_zwsp(txt)), size=sz, bold=(b if bold is None else bold), italic=italic, font=font)
    return p

def add_thai_body(doc, text, under_level="h1", size=16, font="TH Sarabun New"):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.THAI_JUSTIFY
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.first_line_indent = Cm(1.0 if under_level == "h1" else 2.0)
    clean_text = re.sub(r"\s*[\r\n]+\s*", " ", text).strip()
    _style_run(p.add_run(insert_thai_zwsp(clean_text)), size=size, font=font)
    return p

def verify_thai_docx(doc):
    for p in doc.paragraphs:
        if p.alignment == WD_ALIGN_PARAGRAPH.THAI_JUSTIFY:
            assert not re.search(r"[\u0E00-\u0E7F]{28,}", p.text), "Missing ZWSP in THAI_JUSTIFY paragraph — use add_thai_body()"
            has_soft_br = any(br.get(qn("w:type")) in (None, "textWrapping") for br in p._p.findall(".//" + qn("w:br")))
            assert "\n" not in p.text and not has_soft_br, "Soft line break found in THAI_JUSTIFY paragraph"
```

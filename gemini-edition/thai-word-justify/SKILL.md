---
name: thai-word-justify
description: >-
  Format and audit Microsoft Word (.docx) documents for publication-grade Thai
  margins, แบบที่ 1 hierarchical numbering, and justification (กั้นหน้า–กั้นหลัง,
  thaiDistribute / THAI_JUSTIFY, A4 3.0/2.0 cm margins, TH Sarabun New 16pt,
  1. / 1.1 / 1.1.1 / 1.1.2.1 / 1) cascading indents, w:bidi="th-TH", Thai
  word-break ZWSP), then upload to Google Drive and deliver a downloadable
  .docx file. Use when creating, fixing, or polishing Thai Word documents.
---

# Thai Word Justify

Format Thai Microsoft Word (`.docx`) documents so left and right margins (กั้นหน้า–กั้นหลัง) and Thai **แบบที่ 1** heading numbering & cascading indentation align cleanly without stretched spaces or broken syllables. This skill contains pure instructions and OOXML specifications with no external scripts required.

## ระบบเลขหัวข้อและการเยื้องมาตรฐานไทย (แบบที่ 1)

| ระดับ (Level) | รูปแบบตัวเลข (Numbering) | ขนาด / น้ำหนัก | จุดเริ่ม / Hanging Wrap | กฎสำคัญ |
| :--- | :--- | :--- | :--- | :--- |
| `title` (ชื่อเรื่อง / ชื่อบท) | เช่น `แบบที่ 1` / `บทที่ 1` | `18–20 pt` *(ค่าเริ่มต้น 20 pt)* **Bold** | กึ่งกลาง (`CENTER`) | ไม่มีเลขข้อปิดท้าย |
| `h1` (หัวข้อใหญ่) | `1.  หัวข้อใหญ่`, `2.  หัวข้อใหญ่` | `16–18 pt` *(ค่าเริ่มต้น 18 pt)* **Bold** | `0.0 cm` / wrap `0.65 cm` | **มีจุดหลังตัวเลข** + เว้น **2 เคาะ** + Hanging Indent |
| ย่อหน้าใต้ `1.` | ย่อหน้าแรก `1.0 cm` (5 เคาะ) | `16 pt` Regular | `left=0 cm`, `first_line=1.0 cm` | บรรทัดแรกตรงแนว `1.1`, บรรทัดถัดไปชิดซ้าย (`THAI_JUSTIFY`) |
| `h2` (หัวข้อย่อยระดับที่ 1) | `1.1  หัวข้อย่อยระดับที่ 1`, `1.2` | `16 pt` **Bold** | `1.0 cm` / wrap `1.80 cm` | **ไม่มีจุดปิดท้าย** + เว้น **2 เคาะ** + Hanging Indent |
| ย่อหน้าใต้ `1.1`+ | ย่อหน้าแรก `2.0 cm` (10 เคาะ) | `16 pt` Regular | `left=0 cm`, `first_line=2.0 cm` | บรรทัดแรกเยื้องลึกจาก `1.1`, บรรทัดถัดไปชิดซ้าย (`THAI_JUSTIFY`) |
| `h3` (หัวข้อย่อยระดับที่ 2) | `1.1.1  หัวข้อย่อยระดับที่ 2` | `16 pt` Regular *(หรือ Bold/Italic)* | `1.8 cm` / wrap `2.80 cm` | **ไม่มีจุดปิดท้าย** + เว้น **2 เคาะ** + Hanging Indent |
| `h4` (หัวข้อย่อยระดับที่ 3) | `1.1.2.1  หัวข้อย่อยระดับที่ 3` | `16 pt` Regular | `2.8 cm` / wrap `4.00 cm` | **ไม่มีจุดปิดท้าย** + เว้น **2 เคาะ** + Hanging Indent |
| `h5` (หัวข้อย่อยระดับที่ 4) | `1)  หัวข้อย่อยระดับที่ 4`, `2)` | `16 pt` Regular | `4.0 cm` / wrap `4.65 cm` | **ใช้วงเล็บปิด `)` ไม่มีจุด** + เว้น **2 เคาะ** + Hanging Indent |

```text
                       แบบที่ 1 (CENTER, Bold)
1.  หัวข้อใหญ่ (LEFT 0.0 cm, Bold)
     ย่อหน้า 5 เคาะ (first_line 1.0 cm) ....................................
     1.1  หัวข้อย่อยระดับที่ 1 (1.0 cm, Bold)
          ย่อหน้า 10 เคาะ (first_line 2.0 cm) ..............................
          1.1.1  หัวข้อย่อยระดับที่ 2 (1.8 cm)
          1.1.2  หัวข้อย่อยระดับที่ 2 (1.8 cm)
               1.1.2.1  หัวข้อย่อยระดับที่ 3 (2.8 cm)
                    1)  หัวข้อย่อยระดับที่ 4 (4.0 cm)
                    2)  หัวข้อย่อยระดับที่ 4 (4.0 cm)
               1.1.2.2  หัวข้อย่อยระดับที่ 3 (2.8 cm)
          1.1.3  หัวข้อย่อยระดับที่ 2 (1.8 cm)
     1.2  หัวข้อย่อยระดับที่ 1 (1.0 cm, Bold)
2.  หัวข้อใหญ่ (LEFT 0.0 cm, Bold)
```

## Thai Layout Presets

| Preset | Margins (L / R / T / B cm) | Printable Width | Body Font & Context Indent | Page Numbers |
| :--- | :--- | :--- | :--- | :--- |
| `proposal` *(default)* | `3.0 / 2.0 / 2.5 / 2.0` | `16.0 cm` | `TH Sarabun New 16pt`, `1.0 / 2.0 cm` | Footer center (`หน้า X / Y`) |
| `official` (หนังสือราชการ) | `3.0 / 2.0 / 2.5 / 2.0` | `16.0 cm` | `TH Sarabun New 16pt`, `1.0 / 2.0 cm` | Header right (Thai numerals `๐–๙` optional) |
| `academic` (รายงาน/วิทยานิพนธ์) | `3.81 / 2.54 / 2.54 / 2.54` | `14.65 cm` | `TH Sarabun New 16pt`, `1.0 / 2.0 cm` | Header right |

## Mandatory Inline Python Builder (Run Verbatim — No Extra Setup)

Whenever Python / `python-docx` is available in your session:
- **ALWAYS copy and execute the Python builder below verbatim** — NEVER shorten it or omit `insert_thai_zwsp()` or `verify_thai_docx(doc)`.
- **NEVER call `doc.add_paragraph(text)` directly** for Thai headings or body prose — ALWAYS use `add_thai_heading(...)` and `add_thai_body(...)`.
- **ALWAYS call `verify_thai_docx(doc)` right before `doc.save(output_path)`** so any missing `\u200b` or soft `<w:br/>` fails loudly and gets fixed automatically before delivering the file.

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

## Core Specification

1. **Page Geometry (A4 Thai Standards)**:
   - Paper size: `21.0 × 29.7 cm` (A4).
   - Default `proposal` / `official` margins: Top `2.5 cm`, Bottom `2.0 cm`, Left / กั้นหน้า `3.0 cm`, Right / กั้นหลัง `2.0 cm` → printable width **`16.0 cm`** (`9072 dxa`).
   - `academic` margins: Left `3.81 cm`, Right/Top/Bottom `2.54 cm` → printable width **`14.65 cm`** (`8307 dxa`).
   - Header / Footer distance: `1.25 cm`.

2. **Typography & Complex Script Language Tagging**:
   - Font family: `TH Sarabun New` (or `TH SarabunPSK`).
   - Follow the **แบบที่ 1** table above (`Title 18–20pt`, `H1 16–18pt`, `H2–H5 & Body 16pt`).
   - Set all four font slots (`w:ascii`, `w:hAnsi`, `w:cs`, `w:eastAsia`) plus Complex Script sizing (`w:szCs` in half-points, e.g., `32` for `16pt`, `36` for `18pt`, `40` for `20pt`), Complex Script bold/italic (`w:bCs`, `w:iCs`), and **`<w:lang w:val="en-US" w:bidi="th-TH"/>`** on every run, on `Normal`, and on `docDefaults`.

3. **Numbering, Alignment & Indentation Strategy**:
   - **Title / Chapter headings**: `WD_ALIGN_PARAGRAPH.CENTER`, Bold, `18–20 pt`, `keep_with_next = True`.
   - **Numbering punctuation & spacing**: Level 1 uses a dot (`1.  `), multi-level headings (`1.1  `, `1.1.1  `, `1.1.2.1  `) omit any trailing dot, and level-4 sub-items use a closing parenthesis (`1)  `). Place exactly **2 spaces** between the number and heading title.
   - **Cascading indents with Hanging Wrap**: `h1` starts at `0.0 cm` (wraps at `0.65 cm`), `h2` starts at `1.0 cm` (wraps at `1.80 cm`), `h3` starts at `1.8 cm` (wraps at `2.80 cm`), `h4` starts at `2.8 cm` (wraps at `4.00 cm`), `h5` starts at `4.0 cm` (wraps at `4.65 cm`) using `left_indent = start + hang` and `first_line_indent = -hang`.
   - **Body prose**: Thai Distributed (`WD_ALIGN_PARAGRAPH.THAI_JUSTIFY` / `<w:jc w:val="thaiDistribute"/>`), `line_spacing = 1.15`, `left_indent = 0`, `first_line_indent = 1.0 cm` under `1.` (5 spaces) or `2.0 cm` under `1.1`+ (10 spaces).
   - **Narrow table cells**: Use `WD_ALIGN_PARAGRAPH.LEFT` (`<w:jc w:val="left"/>`).

4. **Thai Word-Break Cues (`U+200B` / ZWSP) & Anti-Stretch Rule**:
   - **Mandatory on every Thai body paragraph**: ALWAYS call `insert_thai_zwsp()` from [ooxml-thai-guide.md](./references/ooxml-thai-guide.md) (uses `pythainlp` if available, `PyICU` if available, or the built-in pure-Python fallback) so NO Thai run `>= 28` characters lacks `\u200b` — omitting `\u200b` causes MS Word / LibreOffice under `thaiDistribute` to push long Thai strings to the next line and stretch letters awkwardly (`แ ต่ ล ะ ค น ...`). Strip existing `\u200b` first, never break before `ๆ`, `ฯ`, or Thai combining marks, and keep English words, numbers, and URLs intact.
   - **No soft line breaks inside `THAI_JUSTIFY` paragraphs**: Always collapse `\r` / `\n` to single spaces so `<w:br/>` is never emitted inside justified Thai prose (a forced break leaves a short line stretched across the margin).

5. **Tables & Dynamic Page Numbers**:
   - Set `<w:tblLayout w:type="fixed"/>` and total `<w:tblW>` equal to the preset printable width (`16.0 cm` / `9072 dxa`, or `14.65 cm` / `8307 dxa`), with `<w:tblHeader/>` and `<w:cantSplit/>`.

For complete OpenXML tag snippets and the copy-ready inline `python-docx` helper, read [ooxml-thai-guide.md](./references/ooxml-thai-guide.md).

## Execution Modes

- **Mode A — Python / `python-docx` available in session**: Always run the inline `python-docx` builder above verbatim (including `insert_thai_zwsp()` and `verify_thai_docx(doc)` before `doc.save(...)`) to generate the actual `.docx` file on disk (never shorten the code or stop at pasting raw code). For OOXML tag details, see [ooxml-thai-guide.md](./references/ooxml-thai-guide.md).
- **Mode B — Pure text/chat mode without any file or code execution**: Clearly state that code/file generation is unavailable in this chat session, provide the Thai content structured cleanly with **แบบที่ 1** numbering (`1.  `, `1.1  `, `1.1.1  `, `1.1.2.1  `, `1)  `), and give exact Word setup values: A4, Left `3.0 cm` / Right `2.0 cm`, `TH Sarabun New`, Thai Distributed, and Proofing Language Thai.

## Final Step: Upload to Google Drive & Deliver Downloadable `.docx` (ขั้นตอนสุดท้าย — ส่งไฟล์ไปยัง Google Drive และให้ดาวน์โหลดได้ทันที)

Whenever code execution or file output tools are available:

1. **Generate & verify**: Save the `.docx` file to the session output/workspace directory and confirm the file exists with a non-zero byte size (`> 0` bytes).
2. **Upload to Google Drive**: Upload the `.docx` file directly to the user's **Google Drive** (into the requested folder or My Drive root), preserving the native `.docx` file format so `thaiDistribute`, `w:bidi="th-TH"`, and `TH Sarabun New` remain intact. Keep default private access unless the user explicitly asks to share.
3. **Present immediately at the end of your reply**: Display BOTH the clickable **Google Drive link** and the **immediately downloadable `.docx` file** right in your final message, including filename, file size in bytes/KB, and a 1-line summary confirming `แบบที่ 1` numbering, `TH Sarabun New`, `3.0 / 2.0 cm` margins, and `thaiDistribute`.
4. **Fallback if Google Drive is unavailable**: If Google Drive integration is not connected or authorized in the current chat session, still deliver the downloadable `.docx` file immediately and clearly note that Google Drive can be connected for automatic upload.

## Self-Audit Checklist

1. Paper is A4 (`21.0 × 29.7 cm`) with Left `3.0 cm` (or `3.81 cm` academic) and Right `2.0 cm` (or `2.54 cm`).
2. `TH Sarabun New` is set on `w:cs` with matching `w:szCs` and `<w:lang w:val="en-US" w:bidi="th-TH"/>`.
3. Heading numbering follows **แบบที่ 1** (`1.  ` with dot; `1.1  `, `1.1.1  `, `1.1.2.1  ` without trailing dot; `1)  ` with parenthesis; 2 spaces after number; cascading indents `0.0 → 1.0 → 1.8 → 2.8 → 4.0 cm`).
4. Body prose uses `THAI_JUSTIFY` (`1.0 cm` indent under `1.`, `2.0 cm` indent under `1.1`+).
5. Every Thai `THAI_JUSTIFY` paragraph has `\u200b` break cues (no unbroken Thai run `>= 28` chars), no soft `<w:br/>` or internal `\n`, no duplicate `\u200b\u200b`, no `\u200b` before `ๆ` / `ฯ` / combining marks, and every table fits within printable width (`<= 16.0 cm`).
6. Page numbers match the selected preset.
7. The final Microsoft Word (`.docx`) file is generated, non-empty, uploaded to Google Drive (when connected), and presented with both the Google Drive link and downloadable `.docx` file/link.

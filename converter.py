import fitz
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
import os
import unicodedata
from fpdf import FPDF
import arabic_reshaper
from bidi.algorithm import get_display
from lxml import etree


def detect_direction(text):
    arabic_chars = 0
    latin_chars = 0
    for ch in text[:500]:
        if ('\u0600' <= ch <= '\u06FF' or '\u0750' <= ch <= '\u077F' or
            '\u08A0' <= ch <= '\u08FF' or '\uFB50' <= ch <= '\uFDFF' or
            '\uFE70' <= ch <= '\uFEFF'):
            arabic_chars += 1
        elif ch.isalpha():
            latin_chars += 1
    return "rtl" if arabic_chars > latin_chars else "ltr"


def pdf_to_text(pdf_path):
    pdf = fitz.open(pdf_path)
    text = ""
    for page in pdf:
        text += unicodedata.normalize("NFKC", page.get_text())
    pdf.close()
    return text


def text_to_docx(text):
    doc = Document()
    doc.add_paragraph(text)
    return doc


FONT_DIR = "C:\\Windows\\Fonts\\"

class ArabicPDF(FPDF):
    def __init__(self, header_text="", footer_text="", footnotes=None):
        super().__init__()
        self.header_text = header_text
        self.footer_text = footer_text
        self.footnotes = footnotes or {}
        self._page_footnotes = {}
        self._in_table = False
        self.add_font("Arial", "", FONT_DIR + "arial.ttf", uni=True)
        self.add_font("Arial", "B", FONT_DIR + "arialbd.ttf", uni=True)
        self.add_font("Arial", "I", FONT_DIR + "ariali.ttf", uni=True)
        self.add_font("Arial", "BI", FONT_DIR + "arialbi.ttf", uni=True)

    def header(self):
        if self.header_text:
            self.set_font("Arial", size=8)
            reshaped = arabic_reshaper.reshape(self.header_text)
            bidi_text = get_display(reshaped)
            self.cell(0, 10, bidi_text, align="R", new_x="LMARGIN", new_y="NEXT")

    def register_footnote(self, fn_id):
        page = self.page_no()
        if page not in self._page_footnotes:
            self._page_footnotes[page] = []
        if fn_id not in self._page_footnotes[page]:
            self._page_footnotes[page].append(fn_id)

    def footer(self):
        self.set_y(-15)
        page = self.page_no()
        page_fns = self._page_footnotes.get(page, [])
        if page_fns:
            self.set_y(-15 - len(page_fns) * 8 - 5)
            self.set_font("Arial", size=7)
            self.set_draw_color(0, 0, 0)
            self.line(self.l_margin, self.get_y(), self.w - self.r_margin, self.get_y())
            self.ln(2)
            for fn_id in page_fns:
                fn_text = self.footnotes.get(fn_id, "")
                if fn_text:
                    if _has_arabic(fn_text):
                        reshaped = arabic_reshaper.reshape(fn_text)
                        bidi_text = get_display(reshaped)
                    else:
                        bidi_text = fn_text
                    marker = f"[{list(self.footnotes.keys()).index(fn_id) + 1}] {bidi_text}"
                    self.x = self.l_margin
                    self.multi_cell(0, 4, marker, align="L")
        self.x = self.l_margin
        if self.footer_text:
            self.set_font("Arial", size=8)
            reshaped = arabic_reshaper.reshape(self.footer_text)
            bidi_text = get_display(reshaped)
            self.cell(0, 10, bidi_text, align="R", new_x="LMARGIN", new_y="NEXT")
        self.set_font("Arial", size=8)
        self.cell(0, 10, f"Page {self.page_no()}/{{nb}}", align="C", new_x="LMARGIN", new_y="NEXT")

    def write_arabic(self, text, font_size=12, bold=False, italic=False, align="R"):
        reshaped = arabic_reshaper.reshape(text)
        bidi_text = get_display(reshaped)
        style = "B" if bold else ""
        self.set_font("Arial", style=style, size=font_size)
        self.multi_cell(0, font_size * 0.5, bidi_text, align=align)

    def write_latin(self, text, font_size=12, bold=False, italic=False, align="L"):
        style = ("B" if bold else "") + ("I" if italic else "")
        self.set_font("Arial", style=style or "", size=font_size)
        self.multi_cell(0, font_size * 0.5, text, align=align)


def _rect_overlap(rect_a, rect_b):
    if not rect_a or not rect_b:
        return False
    ax0, ay0, ax1, ay1 = rect_a
    bx0, by0, bx1, by1 = rect_b
    return ax0 < bx1 and ax1 > bx0 and ay0 < by1 and ay1 > by0


def _is_arabic_char(ch):
    return '\u0600' <= ch <= '\u06FF' or '\u0750' <= ch <= '\u077F' or '\u08A0' <= ch <= '\u08FF' or '\uFB50' <= ch <= '\uFDFF' or '\uFE70' <= ch <= '\uFEFF'


def _has_arabic(text):
    return any(_is_arabic_char(c) for c in text)


def _read_footnotes(doc):
    footnotes = {}
    for rel in doc.part.rels.values():
        if rel.reltype == RT.FOOTNOTES:
            xml = rel.target_part.blob
            root = etree.fromstring(xml)
            ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
            for fn_elem in root.findall('.//w:footnote', ns):
                fn_type = fn_elem.get(qn('w:type'))
                if fn_type in ('separator', 'continuationSeparator'):
                    continue
                fn_id = fn_elem.get(qn('w:id'))
                texts = fn_elem.findall('.//w:t', ns)
                text = ''.join(t.text or '' for t in texts)
                if text.strip():
                    footnotes[fn_id] = text.strip()
    return footnotes


def _has_page_break(para):
    if para.paragraph_format.page_break_before:
        return True
    for run in para.runs:
        for br in run._r.findall(qn('w:br')):
            if br.get(qn('w:type')) == 'page':
                return True
    return False


def docx_to_pdf(docx_path, pdf_path):
    doc = Document(docx_path)

    header_text = ""
    footer_text = ""
    if doc.sections:
        section = doc.sections[0]
        if section.header and section.header.paragraphs:
            header_text = "\n".join(p.text for p in section.header.paragraphs)
        if section.footer and section.footer.paragraphs:
            footer_text = "\n".join(p.text for p in section.footer.paragraphs)

    all_footnotes = _read_footnotes(doc)
    fn_index = {fn_id: i + 1 for i, fn_id in enumerate(all_footnotes)}

    pdf = ArabicPDF(header_text=header_text, footer_text=footer_text, footnotes=all_footnotes)
    pdf.alias_nb_pages()
    pdf.set_auto_page_break(auto=True, margin=20)
    pdf.add_page()

    for para in doc.paragraphs:
        if _has_page_break(para):
            pdf.add_page()

        if para.style.name.startswith("Heading"):
            level = int(para.style.name.split()[-1]) if para.style.name.split()[-1].isdigit() else 1
            pdf.set_font("Arial", style="B", size=16 - level * 2)
            text = para.text
            head_align = "R" if detect_direction(text) == "rtl" else "L"
            if _has_arabic(text):
                pdf.write_arabic(text, font_size=16 - level * 2, bold=True, align=head_align)
            else:
                pdf.multi_cell(0, 10, text, align=head_align)
            pdf.ln(2)
        else:
            font_size = 12
            bold = False
            italic = False
            align = "L"
            text_parts = []

            for run in para.runs:
                fn_ref = run._r.find(qn('w:footnoteReference'))
                if fn_ref is not None:
                    fn_id = fn_ref.get(qn('w:id'))
                    pdf.register_footnote(fn_id)
                    idx = fn_index.get(fn_id, "?")
                    text_parts.append(f"\u200B[{idx}]\u200B")
                else:
                    if run.font.size:
                        font_size = run.font.size.pt
                    if run.bold:
                        bold = True
                    if run.italic:
                        italic = True
                    text_parts.append(run.text)

            if para.alignment is not None:
                align_map = {
                    WD_ALIGN_PARAGRAPH.LEFT: "L",
                    WD_ALIGN_PARAGRAPH.CENTER: "C",
                    WD_ALIGN_PARAGRAPH.RIGHT: "R",
                    WD_ALIGN_PARAGRAPH.JUSTIFY: "L",
                }
                align = align_map.get(para.alignment, "L")

            text = "".join(text_parts)
            if text.strip():
                dir_align = "R" if detect_direction(text) == "rtl" else "L"
                if para.alignment is None:
                    align = dir_align
                if _has_arabic(text):
                    pdf.write_arabic(text, font_size=font_size, bold=bold, italic=italic, align=align)
                else:
                    pdf.write_latin(text, font_size=font_size, bold=bold, italic=italic, align=align)
                pdf.ln(2)

    for table in doc.tables:
        pdf.ln(4)
        col_widths = [pdf.w / len(table.columns)] * len(table.columns)
        for row_idx, row in enumerate(table.rows):
            for col_idx, cell in enumerate(row.cells):
                cell_text = cell.text.strip()
                if _has_arabic(cell_text):
                    reshaped = arabic_reshaper.reshape(cell_text)
                    bidi_text = get_display(reshaped)
                else:
                    bidi_text = cell_text
                cell_align = "R" if detect_direction(cell_text) == "rtl" else "L"
                pdf.set_font("Arial", style="B" if row_idx == 0 else "", size=9)
                pdf.cell(col_widths[col_idx], 8, bidi_text, border=1, align=cell_align,
                         new_x="RIGHT" if col_idx < len(row.cells) - 1 else "LMARGIN",
                         new_y="NEXT" if col_idx == len(row.cells) - 1 else "LAST")
            pdf.ln(8)

    pdf.output(pdf_path)


def pdf_to_docx(pdf_path, docx_path):
    pdf = fitz.open(pdf_path)
    doc = Document()

    for page_num, page in enumerate(pdf):
        if page_num > 0:
            doc.add_page_break()

        tabs = page.find_tables()
        table_bboxes = []
        if tabs.tables:
            for tab in tabs.tables:
                table_bboxes.append(tab.bbox)

        blocks = page.get_text("dict")
        for block in blocks.get("blocks", []):
            if block.get("type") == 0:
                for line in block.get("lines", []):
                    if any(_rect_overlap(line.get("bbox"), tb) for tb in table_bboxes):
                        continue

                    line_text = ""
                    line_font_size = 12
                    line_bold = False
                    line_italic = False
                    line_font = ""

                    for span in line.get("spans", []):
                        line_text += unicodedata.normalize("NFKC", span.get("text", ""))
                        if span.get("size"):
                            line_font_size = span["size"]
                        flags = span.get("flags", 0)
                        line_bold = line_bold or (flags & 2 != 0)
                        line_italic = line_italic or (flags & 4 != 0)
                        if span.get("font"):
                            line_font = span["font"]

                    if not line_text.strip():
                        continue

                    para = doc.add_paragraph()
                    run = para.add_run(line_text)
                    run.font.size = Pt(line_font_size)
                    if line_bold:
                        run.bold = True
                    if line_italic:
                        run.italic = True

        if tabs.tables:
            for tab in tabs.tables:
                data = tab.extract()
                if not data:
                    continue
                table = doc.add_table(rows=len(data), cols=len(data[0]))
                table.style = "Table Grid"
                for row_idx, row_data in enumerate(data):
                    for col_idx, cell_text in enumerate(row_data):
                        table.cell(row_idx, col_idx).text = unicodedata.normalize("NFKC", cell_text or "")

    pdf.close()
    doc.save(docx_path)

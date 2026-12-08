# -*- coding: utf-8 -*-
"""md_to_docx.py — Markdown -> DOCX. Run: py -3.13 md_to_docx.py file.md"""

# Version 1.0.0.3

import urllib.parse
import os
import re
import sys
import io

import mistune
from docx import Document
from docx.oxml.ns import qn, nsdecls
from docx.oxml.shared import OxmlElement
from docx.oxml import parse_xml
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE

# ADDED: imports for LaTeX formula support
try:
    import latex2mathml.converter
    from lxml import etree
    HAS_FORMULAS = True
except ImportError:
    HAS_FORMULAS = False
    print("  [!] latex2mathml or lxml not installed. Formulas will be skipped.")


# ADDED: search for MML2OMML.XSL in typical Office install locations
def find_mml2omml():
    """Find Microsoft's MathML-to-OMML XSLT transformer."""
    candidates = [
        r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL",
        r"C:\Program Files (x86)\Microsoft Office\root\Office16\MML2OMML.XSL",
        r"C:\Program Files\Microsoft Office\Office16\MML2OMML.XSL",
        r"C:\Program Files\Microsoft Office\Office15\MML2OMML.XSL",
    ]
    for path in candidates:
        if os.path.exists(path):
            return path
    return None


MML2OMML_PATH = find_mml2omml() if HAS_FORMULAS else None
if HAS_FORMULAS and MML2OMML_PATH is None:
    HAS_FORMULAS = False
    print("  [!] MML2OMML.XSL not found. Formulas will be skipped.")


# ADDED: convert LaTeX string to Word OMML XML element
def latex_to_omml(latex_str):
    """Convert LaTeX to native Word OMML element using Microsoft's XSLT."""
    if not HAS_FORMULAS:
        return None
    try:
        mathml_str = latex2mathml.converter.convert(latex_str)
        tree = etree.fromstring(mathml_str.encode("utf-8"))
        xslt = etree.parse(MML2OMML_PATH)
        transform = etree.XSLT(xslt)
        omml_tree = transform(tree)
        return parse_xml(etree.tostring(omml_tree.getroot()))
    except Exception as e:
        print(f"  [!] Formula conversion error '{latex_str}': {e}")
        return None


# Импорты для работы с Python-блоками (если используете)
try:
    from py_block import extract as py_extract, make_sandbox, run_blocks
except ImportError:
    # Заглушки, если py_block нет
    def py_extract(text): return text, []
    def make_sandbox(doc, gen): return {}
    def run_blocks(blocks, sandbox): pass

# ============================================================
# ПАРАМЕТРЫ
# ============================================================
STYLE_IMAGE          = "Картинка"
STYLE_FIGURE_CAPTION = "Подпись картинки"
STYLE_TABLE_CAPTION  = "Название таблицы"
STYLE_TABLE          = "Table Grid"
STYLE_NORMAL         = "Normal"

SEQ_FIGURE     = "Рисунок"
SEQ_TABLE      = "Таблица"
SEQ_FORMULA    = "Formula"   # ADDED: counter name for formulas
IMAGE_WIDTH_CM = 14

# ============================================================
# СОЗДАНИЕ ШАБЛОНА В ПАМЯТИ
# ============================================================
def create_template_in_memory():
    doc = Document()

    # 1. Настройка поля страницы
    section = doc.sections[0]
    section.top_margin = Cm(2)
    section.bottom_margin = Cm(2)
    section.left_margin = Cm(3)
    section.right_margin = Cm(1)

    # ДОБАВЛЕНО: Нумерация страниц внизу по центру
    footer = section.footer
    footer.is_linked_to_previous = False  # Отключаем связь с предыдущим (на всякий случай)

    # Берем первый (и обычно единственный) абзац колонтитула
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Вставляем поле PAGE (номер страницы)
    run = p.add_run()
    fldChar_begin = OxmlElement('w:fldChar')
    fldChar_begin.set(qn('w:fldCharType'), 'begin')
    run._r.append(fldChar_begin)

    instrText = OxmlElement('w:instrText')
    instrText.set(qn('xml:space'), 'preserve')
    instrText.text = ' PAGE '
    run._r.append(instrText)

    fldChar_separate = OxmlElement('w:fldChar')
    fldChar_separate.set(qn('w:fldCharType'), 'separate')
    run._r.append(fldChar_separate)

    # Текст-заглушка (Word сам обновит)
    run2 = p.add_run('1')

    fldChar_end = OxmlElement('w:fldChar')
    fldChar_end.set(qn('w:fldCharType'), 'end')
    run2._r.append(fldChar_end)

    # Настройка шрифта для номера страницы (опционально, но желательно)
    for run in p.runs:
        run.font.name = "Times New Roman"
        run.font.size = Pt(14)


    # --- ФУНКЦИЯ ДЛЯ ЖЕСТКОЙ УСТАНОВКИ ШРИФТА ---
    def force_font(style_obj, font_name="Times New Roman", size_pt=14, bold=False, color_hex="000000"):
        rPr = style_obj.element.get_or_add_rPr()
        # Удаляем старые настройки (включая тему)
        for tag in ['w:rFonts', 'w:b', 'w:bCs', 'w:sz', 'w:szCs', 'w:color', 'w:caps']:
            for old in rPr.findall(qn(tag)):
                rPr.remove(old)

        # Шрифт
        rFonts = OxmlElement('w:rFonts')
        rFonts.set(qn('w:ascii'), font_name)
        rFonts.set(qn('w:hAnsi'), font_name)
        rFonts.set(qn('w:eastAsia'), font_name)
        rFonts.set(qn('w:cs'), font_name)
        rPr.append(rFonts)

        # Размер
        sz = OxmlElement('w:sz')
        sz.set(qn('w:val'), str(int(size_pt * 2)))
        rPr.append(sz)
        szCs = OxmlElement('w:szCs')
        szCs.set(qn('w:val'), str(int(size_pt * 2)))
        rPr.append(szCs)

        # Жирность
        if bold:
            b = OxmlElement('w:b')
            rPr.append(b)
            bCs = OxmlElement('w:bCs')
            rPr.append(bCs)

        # Цвет (черный)
        color = OxmlElement('w:color')
        color.set(qn('w:val'), color_hex)
        rPr.append(color)

    # 2. Настройка стиля Normal
    normal = doc.styles['Normal']
    force_font(normal, "Times New Roman", 14, False, "000000")
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.first_line_indent = Cm(1.25)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)

    # 3. Настройка Заголовков (Принудительно черные!)
    for i in range(1, 4):
        try:
            h = doc.styles[f'Heading {i}']
            force_font(h, "Times New Roman", 14, True, "000000")
            h.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
            h.paragraph_format.space_before = Pt(0)
            h.paragraph_format.space_after = Pt(28)
            h.paragraph_format.first_line_indent = None
            if i == 1:
                h.paragraph_format.page_break_before = True
        except KeyError:
            pass

    # 4. Настройка ДопЗаголовка 1
    try:
        dop_h1 = doc.styles.add_style("ДопЗаголовок 1", WD_STYLE_TYPE.PARAGRAPH)
        dop_h1.base_style = doc.styles['Normal']
        force_font(dop_h1, "Times New Roman", 14, True, "000000")
        dop_h1.font.all_caps = True
        dop_h1.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        dop_h1.paragraph_format.page_break_before = True
    except Exception:
        pass

    # 5. Настройка списков
    try:
        bullet = doc.styles['List Bullet']
        force_font(bullet, "Times New Roman", 14, False, "000000")
        bullet.paragraph_format.line_spacing = 1.5
        # УДАЛЕНО: bullet.paragraph_format.first_line_indent = Cm(1.25)
        # (отступ списка теперь задаёт нумерация, а не абзацный отступ)

        num = doc.styles['List Number']
        force_font(num, "Times New Roman", 14, False, "000000")
        num.paragraph_format.line_spacing = 1.5
        # УДАЛЕНО: num.paragraph_format.first_line_indent = Cm(1.25)
    except KeyError:
        pass

    # 6. Кастомные маркеры списков
    # ИЗМЕНЕНО: abstractNum вставляются ДО первого w:num (требование OOXML),
    # иначе Word может «починить» файл и перетасовать нумерацию
    try:
        numbering = doc.part.numbering_part.element

        bullet_xml = (
            f'<w:abstractNum {nsdecls("w")} w:abstractNumId="200">'
            f'  <w:multiLevelType w:val="hybridMultilevel"/>'
            f'  <w:lvl w:ilvl="0">'
            f'    <w:start w:val="1"/>'
            f'    <w:numFmt w:val="bullet"/>'
            f'    <w:lvlText w:val="—"/>'
            f'    <w:lvlJc w:val="left"/>'
            f'    <w:pPr><w:ind w:left="1069" w:hanging="360"/></w:pPr>'
            f'    <w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/></w:rPr>'
            f'  </w:lvl>'
            f'</w:abstractNum>'
        )
        num_xml = (
            f'<w:abstractNum {nsdecls("w")} w:abstractNumId="201">'
            f'  <w:multiLevelType w:val="hybridMultilevel"/>'
            f'  <w:lvl w:ilvl="0">'
            f'    <w:start w:val="1"/>'
            f'    <w:numFmt w:val="decimal"/>'
            f'    <w:lvlText w:val="%1."/>'
            f'    <w:lvlJc w:val="left"/>'
            f'    <w:pPr><w:ind w:left="1069" w:hanging="360"/></w:pPr>'
            f'    <w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/></w:rPr>'
            f'  </w:lvl>'
            f'</w:abstractNum>'
        )

        # abstractNum — строго перед первым w:num
        first_num = numbering.find(qn('w:num'))
        for xml in (bullet_xml, num_xml):
            el = parse_xml(xml)
            if first_num is not None:
                first_num.addprevious(el)
            else:
                numbering.append(el)

        # ссылки w:num — в конец
        numbering.append(parse_xml(f'<w:num {nsdecls("w")} w:numId="200"><w:abstractNumId w:val="200"/></w:num>'))
        numbering.append(parse_xml(f'<w:num {nsdecls("w")} w:numId="201"><w:abstractNumId w:val="201"/></w:num>'))

        # привязка стилей (теперь это дублирующая страховка, основное — в render_list)
        for st, nid in ((bullet, 200), (num, 201)):
            ppr = st.element.get_or_add_pPr()
            for old in ppr.findall(qn("w:numPr")):
                ppr.remove(old)
            ppr.append(parse_xml(f'<w:numPr {nsdecls("w")}><w:ilvl w:val="0"/><w:numId w:val="{nid}"/></w:numPr>'))
    except Exception:
        pass
    # 7. Обновление полей
    settings = doc.settings.element
    upd = settings.find(qn("w:updateFields"))
    if upd is None:
        upd = OxmlElement("w:updateFields")
        settings.append(upd)
    upd.set(qn("w:val"), "true")

    stream = io.BytesIO()
    doc.save(stream)
    stream.seek(0)
    return stream

# ВАЖНО: Вызываем создание шаблона при старте
TEMPLATE_STREAM = create_template_in_memory()

# ============================================================
# ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
# ============================================================
def add_word_field(paragraph, instr):
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    run._r.append(begin)
    code = OxmlElement("w:instrText")
    code.set(qn("xml:space"), "preserve")
    code.text = f" {instr} "
    run._r.append(code)
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    run._r.append(separate)
    cached = OxmlElement("w:t")
    cached.text = "1"
    run._r.append(cached)
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(end)

# ============================================================
# КЛАСС ГЕНЕРАТОРА
# ============================================================
class DocxGenerator:
    def __init__(self, md_path):
        self.md_path = md_path
        self.base_dir = os.path.dirname(os.path.abspath(md_path))

        # Загружаем документ из нашего шаблона в памяти
        TEMPLATE_STREAM.seek(0)
        self.doc = Document(TEMPLATE_STREAM)

        self.bookmark_id = 1
        self.table_caption_pending = None
        self.table_counter = 0
        self.formula_counter = 1   # ADDED: counter for formula numbers

    def apply_style(self, paragraph, name):
        if name in self.doc.styles:
            paragraph.style = self.doc.styles[name]

    def get_text(self, children):
        out = ""
        for c in children:
            if c["type"] == "text":
                out += c.get("raw", "")
            elif "children" in c:
                out += self.get_text(c["children"])
        return out

    def render_inline(self, children, paragraph, bold=False, italic=False, underline=False):
        for c in children:
            t = c["type"]
            if t == "text":
                self._render_text(c.get("raw", ""), paragraph, bold, italic, underline)
            elif t == "strong":
                self.render_inline(c["children"], paragraph, True, italic, underline)
            elif t == "emphasis":
                self.render_inline(c["children"], paragraph, bold, True, underline)
            elif t == "codespan":
                paragraph.add_run(c.get("raw", "")).font.name = "Courier New"
            elif t == "link":
                self.render_inline(c.get("children", []), paragraph, bold, italic, underline)
            elif t == "image":
                self.render_image(c)

    def _render_text(self, text, paragraph, bold, italic, underline):
        for part in re.split(r'(\+\+[^+]+\+\+)', text):
            if part.startswith('++') and part.endswith('++') and len(part) > 4:
                self._render_text_with_links(part[2:-2], paragraph, bold, italic, True)
            else:
                self._render_text_with_links(part, paragraph, bold, italic, underline)

    def _render_text_with_links(self, text, paragraph, bold, italic, underline):
        # ADDED: split by inline formulas $...$
        parts = re.split(r'(?<!\$)\$([^\$]+)\$(?!\$)', text)
        for i, part in enumerate(parts):
            if i % 2 == 1:  # Odd indices are formulas
                omml = latex_to_omml(part)
                if omml is not None:
                    run = paragraph.add_run()
                    run._r.append(omml)
                else:
                    paragraph.add_run(f"[{part}]")
            else:
                # Even indices are regular text with links
                for link_part in re.split(r'(@(?:fig|tbl|eq)-[\w-]+)', part):
                    if re.fullmatch(r'@(?:fig|tbl|eq)-[\w-]+', link_part):
                        add_word_field(paragraph, f"REF {link_part[1:]} \\h")
                    elif link_part:
                        r = paragraph.add_run(link_part)
                        if bold:      r.bold = True
                        if italic:    r.italic = True
                        if underline: r.underline = True


    # ============================================================
    # ИЗОБРАЖЕНИЯ И ПОДПИСИ
    # ============================================================

    def render_image(self, child):
        attrs = child.get("attrs", {})
        src = attrs.get("url", "")

        # ИСПРАВЛЕНО: декодируем URL-encoded кириллицу
        src = urllib.parse.unquote(src)

        if not os.path.isabs(src):
            src = os.path.join(self.base_dir, src)
        caption = self.get_text(child.get("children", []))

        m = re.search(r"\{#([\w-]+)[^}]*\}", caption)
        mw = re.search(r"\bwidth=(\d+(?:[.,]\d+)?)", caption)
        width_cm = float(mw.group(1).replace(",", ".")) if mw else IMAGE_WIDTH_CM

        p = self.doc.add_paragraph()
        self.apply_style(p, STYLE_IMAGE)
        p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(0)
        try:
            p.add_run().add_picture(src, width=Cm(width_cm))
        except Exception as e:
            # CHANGED: English message
            print(f"!!! Image not inserted ({src}): {e}")

        if m:
            text = caption.replace(m.group(0), "").strip()
            self.render_figure_caption(text, m.group(1))

    def _caption(self, style_name, label, seq_name, text, center=False,
                 space_before=14, space_after=14):
        p = self.doc.add_paragraph()
        self.apply_style(p, style_name)
        p.paragraph_format.space_before = Pt(space_before)
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_after = Pt(space_after)

        if center:
            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER

        p.add_run(f"{label} ")

        bm_id = str(self.bookmark_id)
        start = OxmlElement("w:bookmarkStart")
        start.set(qn("w:id"), bm_id)
        start.set(qn("w:name"), self.pending_label)
        p._p.append(start)

        add_word_field(p, f"SEQ {seq_name} \\* ARABIC")

        end = OxmlElement("w:bookmarkEnd")
        end.set(qn("w:id"), bm_id)
        p._p.append(end)

        self.bookmark_id += 1
        p.add_run(f". {text}")

    def render_figure_caption(self, text, label_id):
        self.pending_label = label_id
        self._caption(STYLE_FIGURE_CAPTION, SEQ_FIGURE, SEQ_FIGURE, text,
                      center=True, space_before=0, space_after=14)

    def render_table_caption(self, text, label_id):
        self.pending_label = label_id
        self._caption(STYLE_TABLE_CAPTION, SEQ_TABLE, SEQ_TABLE, text,
                      center=False, space_before=14, space_after=0)

    # ADDED: render block formula $$...$$ with number on the right
    def render_formula_block(self, latex_str, label_id):
        """Insert LaTeX formula as native Word OMML with (N) number on the right."""
        table = self.doc.add_table(rows=1, cols=3)
        table.alignment = WD_ALIGN_PARAGRAPH.CENTER
        table.autofit = False
        
        # Remove borders
        table.style = None
        for row in table.rows:
            for cell in row.cells:
                tc = cell._tc
                tcPr = tc.get_or_add_tcPr()
                tcBorders = OxmlElement('w:tcBorders')
                for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
                    border = OxmlElement(f'w:{border_name}')
                    border.set(qn('w:val'), 'none')
                    border.set(qn('w:sz'), '0')
                    border.set(qn('w:space'), '0')
                    border.set(qn('w:color'), 'auto')
                    tcBorders.append(border)
                tcPr.append(tcBorders)

        # CHANGED: increased right cell width from 2.0 to 2.5 cm
        widths = [Cm(1.5), Cm(12.0), Cm(2.5)]
        row = table.rows[0]
        for i, w in enumerate(widths):
            row.cells[i].width = w

        # Center cell — formula
        p_formula = row.cells[1].paragraphs[0]
        p_formula.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_formula.paragraph_format.space_before = Pt(6)
        p_formula.paragraph_format.space_after = Pt(6)
        p_formula.paragraph_format.first_line_indent = Cm(0)

        omml = latex_to_omml(latex_str)
        if omml is not None:
            p_formula._p.append(omml)
        else:
            p_formula.add_run(f"[{latex_str}]")

        # Right cell — number (N) with bookmark on the digit only
        p_num = row.cells[2].paragraphs[0]
        p_num.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p_num.paragraph_format.space_before = Pt(6)
        p_num.paragraph_format.space_after = Pt(6)
        
        # ADDED: prevent line break in number cell
        pPr = p_num._p.get_or_add_pPr()
        keepLines = OxmlElement('w:keepLines')
        keepLines.set(qn('w:val'), 'true')
        pPr.append(keepLines)

        p_num.add_run("(")

        bm_start = OxmlElement('w:bookmarkStart')
        bm_start.set(qn('w:id'), str(self.bookmark_id))
        bm_start.set(qn('w:name'), label_id)
        p_num._p.append(bm_start)

        add_word_field(p_num, f"SEQ {SEQ_FORMULA} \\* ARABIC")

        bm_end = OxmlElement('w:bookmarkEnd')
        bm_end.set(qn('w:id'), str(self.bookmark_id))
        p_num._p.append(bm_end)
        self.bookmark_id += 1

        p_num.add_run(")")

        self.doc.add_paragraph()
    # ============================================================
    # ТАБЛИЦЫ
    # ============================================================

    def render_table(self, token):
        rows = []
        for section in token.get("children", []):
            children = section.get("children", [])
            if not children:
                continue
            if children[0]["type"] == "table_row":
                for row in children:
                    rows.append(list(row.get("children", [])))
            else:
                rows.append(list(children))
        if not rows:
            return

        if self.table_caption_pending:
            # Если перед таблицей был абзац "Таблица: ..."
            text, label = self.table_caption_pending
            self.render_table_caption(text, label)
            self.table_caption_pending = None
        else:
            # Если подписи не было, вставляем дефолтную
            self.table_counter += 1
            # Пустой текст, чтобы Word вывел просто "Таблица 1." (число подставит поле SEQ)
            self.render_table_caption("", f"tbl-def-{self.table_counter}")

        cols = max(len(r) for r in rows)
        for r in rows:
            r += [None] * (cols - len(r))

        table = self.doc.add_table(rows=len(rows), cols=cols)
        if STYLE_TABLE in self.doc.styles:
            table.style = self.doc.styles[STYLE_TABLE]

        for i, row_cells in enumerate(rows):
            for j, cell_ast in enumerate(row_cells):
                try:
                    cell = table.cell(i, j)
                    is_empty = self._cell_is_empty(cell_ast)

                    if is_empty and j > 0 and not self._cell_is_empty(row_cells[j - 1]):
                        cell.merge(table.cell(i, j - 1))
                        continue

                    for p in list(cell.paragraphs):
                        p._element.getparent().remove(p._element)

                    p = cell.add_paragraph()
                    # ИЗМЕНЕНО: Жестко задаем 0 см вместо None
                    p.paragraph_format.first_line_indent = Cm(0)
                    p.paragraph_format.line_spacing = 1.0
                    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER if i == 0 else WD_ALIGN_PARAGRAPH.LEFT

                    if cell_ast is not None and "children" in cell_ast:
                        self.render_inline(cell_ast["children"], p)

                        # Форматирование таблицы
                        for run in p.runs:
                            run.font.name = "Times New Roman"
                            run.font.size = Pt(12)
                            run.bold = (i == 0)
                except Exception as e:
                    # CHANGED: English message
                    print(f"!!! Cell {i},{j}: {e}")

    def _cell_is_empty(self, cell_ast):
        if cell_ast is None:
            return True
        children = cell_ast.get("children", [])
        if not children:
            return not (cell_ast.get("text") or cell_ast.get("raw") or "").strip()
        return not self.get_text(children).strip()

    # ============================================================
    # СПИСКИ (простые, через встроенные стили)
    # ============================================================

    def _make_num_instance(self, abstract_id):
        # ДОБАВЛЕНО: отдельный экземпляр нумерации на каждый список,
        # чтобы каждый нумерованный список начинался с 1, а не продолжал предыдущий
        numbering = self.doc.part.numbering_part.element
        ids = [int(n.get(qn('w:numId'))) for n in numbering.findall(qn('w:num'))]
        new_id = max(ids) + 1 if ids else 1
        xml = (f'<w:num {nsdecls("w")} w:numId="{new_id}">'
               f'<w:abstractNumId w:val="{abstract_id}"/>'
               f'<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>'
               f'</w:num>')
        numbering.append(parse_xml(xml))
        return new_id

    def render_list(self, token, num_id=None):
        is_ordered = token["attrs"].get("ordered", False)
        style_name = "List Number" if is_ordered else "List Bullet"
        abstract_id = 201 if is_ordered else 200   # 200 — тире, 201 — цифры

        # ИЗМЕНЕНО: один экземпляр нумерации на список (рестарт с 1)
        if num_id is None:
            num_id = self._make_num_instance(abstract_id)

        for item in token.get("children", []):
            for block in item.get("children", []):
                if block["type"] == "paragraph":
                    p = self.doc.add_paragraph(style=style_name)

                    # ИЗМЕНЕНО: нумерация ставится ЯВНО каждому абзацу.
                    # Маркированный список больше физически не может получить цифры:
                    # у него свой numId (200), у нумерованного — свой (201+).
                    pPr = p._p.get_or_add_pPr()
                    for old in pPr.findall(qn("w:numPr")):
                        pPr.remove(old)
                    pPr.append(parse_xml(
                        f'<w:numPr {nsdecls("w")}><w:ilvl w:val="0"/><w:numId w:val="{num_id}"/></w:numPr>'))

                    self.render_inline(block.get("children", []), p)
                elif block["type"] == "list":
                    # вложенный список — тот же экземпляр нумерации
                    self.render_list(block, num_id=num_id)

    # ============================================================
    # БЛОЧНЫЙ РЕНДЕРИНГ
    # ============================================================

    def render_block(self, token):
        t = token["type"]

        if t == "paragraph":
            content = self.get_text(token.get("children", []))

            # ADDED: check for block formula $$...$$ {#label}
            fm = re.match(r'^\$\$(.+?)\$\$\s*(?:\{#([\w-]+)\})?\s*$', content.strip())
            if fm:
                latex = fm.group(1).strip()
                label = fm.group(2) or f"eq-{self.bookmark_id}"
                self.render_formula_block(latex, label)
                return

            if content.startswith(("Таблица: ", "Table: ")):
                text = re.sub(r"^(Таблица: |Table: )", "", content)
                m = re.search(r"\{#([\w-]+)\}", text)
                label = m.group(1) if m else f"tbl-{self.bookmark_id}"
                text = text.replace(m.group(0), "").strip() if m else text

                self.table_caption_pending = (text, label)
                return
            p = self.doc.add_paragraph()
            self.render_inline(token.get("children", []), p)
            if not p.runs:
                p._element.getparent().remove(p._element)

        # в render_block, ветка heading:
        elif t == "heading":
            level = token["attrs"]["level"]
            p = self.doc.add_paragraph()
            p.style = self.doc.styles[f"Heading {level}"]
            self.render_inline(token.get("children", []), p, bold=True)
            text = p.text.strip().lower()
            if text in ("введение", "заключение", "список использованных источников"):
                p.style = self.doc.styles["ДопЗаголовок 1"]

        elif t == "list":
            self.render_list(token)

        elif t == "table":
            self.render_table(token)
            # Пустая строка после таблицы
            self.doc.add_paragraph()

    def render(self, md_text):
        md_text, py_blocks = py_extract(md_text)
        if py_blocks:
            sandbox = make_sandbox(self.doc, self)
            run_blocks(py_blocks, sandbox)

        md_text = md_text.replace("—»", "→").replace("-->", "→").replace("->", "→")
        md_text = re.sub(r'^([ \t]*)(?:[-–—•·*])([ \t]+)', r'\1- \2', md_text, flags=re.MULTILINE)
        md_text = re.sub(r'([^\n])\n([ \t]*(?:-\s|\d+\.\s))', r'\1\n\n\2', md_text)

        # Парсим ОДИН раз
        md = mistune.create_markdown(renderer=None, plugins=["table", "strikethrough"])
        tokens = list(md(md_text))

        # Подпись таблицы ставим ПЕРЕД таблицей
        reordered = []
        i = 0
        while i < len(tokens):
            tok = tokens[i]
            nxt = tokens[i + 1] if i + 1 < len(tokens) else None
            if (tok["type"] == "table"
                    and nxt is not None
                    and nxt["type"] == "paragraph"
                    and self.get_text(nxt.get("children", [])).startswith(("Таблица: ", "Table: "))):
                reordered.append(nxt)   # сначала подпись
                reordered.append(tok)   # потом таблица
                i += 2
            else:
                reordered.append(tok)
                i += 1
        tokens = reordered

        # Рендерим ОДИН раз
        for token in tokens:
            self.render_block(token)

        out = os.path.splitext(self.md_path)[0] + ".docx"

        # Закрываем файл, если открыт в Word
        if not close_word_file(out):
            # CHANGED: English message
            print("  [!] Cannot save. Close the file.")
            sys.exit(1)

        self.doc.save(out)
        # CHANGED: English message
        print(f"Saved: {out}")


        try:
            os.startfile(out)
        except Exception as e:
            # CHANGED: English message
            print(f"  [!] Failed to open file: {e}")

def close_word_file(filepath):
    if not os.path.exists(filepath):
        return True
    try:
        with open(filepath, "r+b"):
            return True
    except PermissionError:
        pass

    try:
        import win32com.client as win32
        word = win32.GetActiveObject("Word.Application")
        abs_path = os.path.abspath(filepath).lower()
        for doc in word.Documents:
            if doc.FullName.lower() == abs_path:
                doc.Close(SaveChanges=0)
                return True
        return False
    except ImportError:
        # CHANGED: English message
        print(f"  [!] File '{os.path.basename(filepath)}' is open in Word. Close it.")
        return False
    except Exception as e:
        # CHANGED: English message
        print(f"  [!] Failed to close file via Word: {e}")
        return False

if __name__ == "__main__":
    if len(sys.argv) < 2:
        # CHANGED: English message
        print("Usage: py -3.13 md_to_docx.py input.md")
        sys.exit(1)

    input_file = sys.argv[1]
    if not os.path.splitext(input_file)[1]:
        input_file += ".md"

    with open(input_file, "r", encoding="utf-8") as f:
        text = f.read()

    DocxGenerator(input_file).render(text)
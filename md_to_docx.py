# -*- coding: utf-8 -*-

import os
import re
import sys
import io
import urllib.parse
import traceback
from docx.enum.table import WD_ROW_HEIGHT_RULE
import yaml
import mistune
from docx import Document
from docx.oxml.ns import qn, nsdecls
from docx.oxml.shared import OxmlElement
from docx.oxml import parse_xml
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE

# ============================================================
# LATEX FORMULAS
# ============================================================
try:
    import latex2mathml.converter
    from lxml import etree
    HAS_FORMULAS = True
except ImportError:
    HAS_FORMULAS = False
    print("  [!] latex2mathml or lxml not installed. Formulas will be skipped.")

from config_manager import load_config, init_config

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
CFG = load_config(SCRIPT_DIR)




# ============================================================
# РЕГУЛЯРНЫЕ ВЫРАЖЕНИЯ
# ============================================================
# Секции и переменные
RE_HEADING_TAG      = re.compile(r'<h([1-6])(?:\s+[^>]*)?>(.*?)</h\1>', re.IGNORECASE | re.DOTALL)
RE_BIB_BLOCK        = re.compile(r'<BIB>(.*?)</BIB>', re.DOTALL | re.IGNORECASE)
RE_APX_TAG          = re.compile(r'<APX\s+([^/]+?)\s*/?>', re.IGNORECASE)

RE_YAML_BLOCK       = re.compile(r'^---\s*\n(.*?)^---\s*$', re.DOTALL | re.MULTILINE)
RE_VAR_BLOCK        = re.compile(r'<var\s+name="([^"]+)">(.*?)</var>', re.DOTALL)
RE_VAR_SUB          = re.compile(r'\{\$([A-Za-z_][A-Za-z0-9_]*)\$\}')
RE_FOR_BLOCK        = re.compile(r'<for\s+list="([^"]+)"\s+var="([^"]+)">(.*?)</for>', re.DOTALL)
RE_IF_BLOCK         = re.compile(r'<if\s+var="([^"]+)">(.*?)</if>', re.DOTALL)
RE_CURLY_BLOCK      = re.compile(r'\{[^}]*\}')
RE_INCLUDE_TAG      = re.compile(r'<include\s+file="([^"]+)"\s*/?>')


# DSL-теги и атрибуты
RE_ATTRS            = re.compile(r'([\w-]+)="([^"]+)"')
RE_STYLE_TAG        = re.compile(r'<style\s+id="([^"]+)"\s+(.*?)/?>')
RE_STYLE_STRIP      = re.compile(r'<style\s+.*?/?>')
RE_SPACER_TAG       = re.compile(r'<spacer\s+height="([^"]+)"/>')
RE_PARA_TAG         = re.compile(r'<para(?:\s+([^>]*))?\s*>(.*?)</para>', re.DOTALL)
RE_IMAGE_TAG        = re.compile(r'<image\s+(.*?)/?>')
RE_TOC_TAG          = re.compile(r'<toc\s+levels="([^"]+)"/>')
RE_LENGTH           = re.compile(r'(\d+(?:[.,]\d+)?)(cm|pt|in|%)')
RE_INLINE_HTML      = re.compile(r'(<b>.*?</b>|<i>.*?</i>|<u>.*?</u>)', re.DOTALL)
RE_TABLE_OPEN       = re.compile(r'<table\s+([^>]+)>')
RE_TABLE_ROW        = re.compile(r'<row(?:\s+([^>]*))?>(.*?)</row>', re.DOTALL)
RE_TABLE_CELL       = re.compile(r'<cell\s+([^>]*?)>(.*?)</cell>', re.DOTALL)
RE_CELL_BR          = re.compile(r'<br\s*/?>')
RE_CELL_SMALL       = re.compile(r'^\s*<small>(.*?)</small>\s*$', re.DOTALL)
RE_HTML_COMMENT     = re.compile(r'<!--.*?-->', re.DOTALL)

# Markdown, формулы, ссылки и подписи
RE_TABLE_WIDTHS     = re.compile(r'\bwidths="([^"]+)"')
RE_UNDERLINE        = re.compile(r'(\+\+[^+]+\+\+)')
RE_INLINE_MATH      = re.compile(r'(?<!\$)\$([^\$]+)\$(?!\$)')
RE_BLOCK_MATH       = re.compile(r'^\$\$(.+?)\$\$\s*(?:\{#([\w-]+)\})?\s*$')
RE_CROSS_REF_SPLIT  = re.compile(r'(@(?:fig|tbl|eq)-[\w-]+)')
RE_CROSS_REF_FULL   = re.compile(r'@(?:fig|tbl|eq)-[\w-]+')
RE_CAPTION_ID       = re.compile(r'\{#([\w-]+)[^}]*\}')
RE_IMAGE_WIDTH      = re.compile(r'\bwidth=(\d+(?:[.,]\d+)?)(cm|%)?')
RE_TABLE_PREFIX     = re.compile(r'^(Таблица: |Table: )')
RE_MD_BULLET        = re.compile(r'^([ \t]*)(?:[-–—•·*])([ \t]+)', re.MULTILINE)
RE_MD_LIST_SPACING  = re.compile(r'([^\n])\n([ \t]*(?:-\s|\d+\.\s))')

# ADDED: search for MML2OMML.XSL in typical Office install locations
def find_mml2omml():
    for path in CFG["paths"]["mml2omml_candidates"]:
        if os.path.exists(path):
            return path
    return None


MML2OMML_PATH = find_mml2omml() if HAS_FORMULAS else None
if HAS_FORMULAS and MML2OMML_PATH is None:
    HAS_FORMULAS = False
    print("  [!] MML2OMML.XSL not found. Formulas will be skipped.")

# convert LaTeX string to Word OMML XML element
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

""" # ============================================================
# КОНСТАНТЫ
# ============================================================
STYLE_IMAGE          = "Картинка"
STYLE_FIGURE_CAPTION = "Подпись картинки"
STYLE_TABLE_CAPTION  = "Название таблицы"
STYLE_TABLE          = "Table Grid"
STYLE_NORMAL         = "Normal"

SEQ_FIGURE     = "Рисунок"
SEQ_TABLE      = "Таблица"
SEQ_FORMULA    = "Formula"   # ADDED: counter name for formulas
IMAGE_WIDTH_CM = 14 """

# ============================================================
# СОЗДАНИЕ ШАБЛОНА В ПАМЯТИ
# ============================================================
def create_template_in_memory():
    doc = Document()

    p_cfg   = CFG["page"]
    f_cfg   = CFG["font"]
    par_cfg = CFG["paragraph"]
    h_cfg   = CFG["headings"]
    st_cfg  = CFG["styles"]

    font_name = f_cfg["main_name"]
    font_size = f_cfg["main_size"]
    color_hex = f_cfg["color_hex"]

    # 1. Настройка поля страницы
    section = doc.sections[0]
    section.top_margin = Cm(p_cfg["margin_top_cm"])
    section.bottom_margin = Cm(p_cfg["margin_bottom_cm"])
    section.left_margin = Cm(p_cfg["margin_left_cm"])
    section.right_margin = Cm(p_cfg["margin_right_cm"])

    # Колонтитул по умолчанию (страницы 2+)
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
        run.font.name = font_name
        run.font.size = Pt(p_cfg["footer_font_size"])

    # --- ФУНКЦИЯ ДЛЯ ЖЕСТКОЙ УСТАНОВКИ ШРИФТА --- 
    def force_font(style_obj, f_name=font_name, size_pt=font_size,
                   bold=False, c_hex=color_hex):
        rPr = style_obj.element.get_or_add_rPr()

        # Удаляем старые настройки (включая тему)
        for tag in ['w:rFonts', 'w:b', 'w:bCs', 'w:sz', 'w:szCs',
                    'w:color', 'w:caps']:
            for old in rPr.findall(qn(tag)):
                rPr.remove(old)

        # Шрифт
        rFonts = OxmlElement('w:rFonts')
        rFonts.set(qn('w:ascii'), f_name)
        rFonts.set(qn('w:hAnsi'), f_name)
        rFonts.set(qn('w:eastAsia'), f_name)
        rFonts.set(qn('w:cs'), f_name)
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
        color.set(qn('w:val'), c_hex)
        rPr.append(color)

    # 2. Настройка стиля Normal
    normal = doc.styles[st_cfg["normal"]]
    force_font(normal, font_name, font_size, False, color_hex)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    normal.paragraph_format.line_spacing = par_cfg["line_spacing"]
    normal.paragraph_format.first_line_indent = Cm(par_cfg["first_line_indent_cm"])
    normal.paragraph_format.space_before = Pt(par_cfg["space_before_pt"])
    normal.paragraph_format.space_after = Pt(par_cfg["space_after_pt"])

    # 3. Настройка Заголовков (Принудительно черные!)
    for i in range(1, 4):
        try:
            h = doc.styles[f'Heading {i}']
            force_font(h, font_name, font_size, True, color_hex)
            h.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
            h.paragraph_format.space_before = Pt(0)
            h.paragraph_format.space_after = Pt(h_cfg["h1_after"])
            h.paragraph_format.first_line_indent = None
            if i == 1:
                h.paragraph_format.page_break_before = True
        except KeyError:
            pass

        # 4. Настройка ДопЗаголовка 1 (входит в оглавление) и Заголовка без оглавления
    for st_name, base_name in ((st_cfg["dop_heading"], "Heading 1"),
                               (st_cfg["no_toc_heading"], st_cfg["normal"])):
        try:
            st = doc.styles.add_style(st_name, WD_STYLE_TYPE.PARAGRAPH)
            st.base_style = doc.styles[base_name]
            force_font(st, font_name, font_size, True, color_hex)
            st.font.all_caps = True
            st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
            st.paragraph_format.first_line_indent = Cm(0)
            st.paragraph_format.page_break_before = True
        except Exception:
            pass

    # 5. Настройка списков
    try:
        bullet = doc.styles['List Bullet']
        force_font(bullet, font_name, font_size, False, color_hex)
        bullet.paragraph_format.line_spacing = par_cfg["line_spacing"]

        # (отступ списка теперь задаёт нумерация, а не абзацный отступ)
        num = doc.styles['List Number']
        force_font(num, font_name, font_size, False, color_hex)
        num.paragraph_format.line_spacing = par_cfg["line_spacing"]
    except KeyError:
        pass

    # 6. Кастомные маркеры списков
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
            f'    <w:pPr><w:ind w:left="0" w:firstLine="709"/></w:pPr>'
            f'    <w:rPr><w:rFonts w:ascii="{font_name}" '
            f'w:hAnsi="{font_name}"/></w:rPr>'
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
            f'    <w:pPr><w:ind w:left="0" w:firstLine="709"/></w:pPr>'
            f'    <w:rPr><w:rFonts w:ascii="{font_name}" '
            f'w:hAnsi="{font_name}"/></w:rPr>'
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
        numbering.append(parse_xml(
            f'<w:num {nsdecls("w")} w:numId="200">'
            f'<w:abstractNumId w:val="200"/></w:num>'))
        numbering.append(parse_xml(
            f'<w:num {nsdecls("w")} w:numId="201">'
            f'<w:abstractNumId w:val="201"/></w:num>'))
        
        # привязка стилей
        for st, nid in ((bullet, 200), (num, 201)):
            ppr = st.element.get_or_add_pPr()
            for old in ppr.findall(qn("w:numPr")):
                ppr.remove(old)
            ppr.append(parse_xml(
                f'<w:numPr {nsdecls("w")}><w:ilvl w:val="0"/>'
                f'<w:numId w:val="{nid}"/></w:numPr>'))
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

def add_toc_field(paragraph, levels="1-3"):
    """Вставляет автособираемое оглавление (поле TOC)."""
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    run._r.append(begin)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f' TOC \\o "{levels}" \\h \\z \\u '
    run._r.append(instr)
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    run._r.append(separate)
    placeholder = paragraph.add_run(
        "")
    placeholder.font.name = "Times New Roman"
    placeholder.font.size = Pt(14)
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(end)

# ============================================================
# ПАРСЕР ФАЙЛА НА СЕКЦИИ
# ============================================================
def parse_file_sections(text):
    # Делит файл на секции по YAML-блокам
    matches = list(RE_YAML_BLOCK.finditer(text))
    
    if not matches:
        return [('mixed', {}, text)]
    
    sections = []

    if matches:
        pre_content = text[:matches[0].start()].strip()
        if pre_content:
            sections.append(('mixed', {}, pre_content))
    
    if not matches and not sections:
        return [('mixed', {}, text)]
    
    for i, m in enumerate(matches):
        yaml_text = m.group(1)
        try:
            yaml_vars = yaml.safe_load(yaml_text) or {}
            if not isinstance(yaml_vars, dict):
                yaml_vars = {}
        except yaml.YAMLError:
            yaml_vars = {}
        
        # Определяем границы контента
        start = m.end()
        if i + 1 < len(matches):
            end = matches[i + 1].start()
        else:
            end = len(text)
        
        content = text[start:end].strip()
        
        # Добавляем секцию даже если контент пустой (для разрыва страницы)
        sections.append(('mixed', yaml_vars, content))
    
    return sections

class TagRenderer:
    # Обработчик DSL-тегов. Используется и в TitlePageGenerator, и в DocxGenerator
    
    def __init__(self, doc, base_dir):
        self.doc = doc
        self.base_dir = base_dir
        self.styles = {}
        self.variables = {}
    
    def set_variables(self, variables):
        """Устанавливает переменные для подстановки."""
        self.variables = variables
    
    def _replace_variables(self, text):
        """Подставляет {$var$} из словаря variables."""
        for key, value in self.variables.items():
            if isinstance(value, (dict, list)):
                continue
            text = text.replace('{$' + key + '$}', str(value))
        return text 
    
    def process_style_tag(self, line):
        # Обрабатывает тег <style>
        m = RE_STYLE_TAG.match(line)
        if m:
            style_id = m.group(1)
            attrs = dict(RE_ATTRS.findall(m.group(2)))
            self.styles[style_id] = attrs
    
    def resolve_style(self, style_id):
        """Разрешает стиль с учётом наследования."""
        if style_id not in self.styles:
            return {}
        style = dict(self.styles[style_id])
        if 'extends' in style:
            parent = self.resolve_style(style['extends'])
            return {**parent, **style}
        return style
    
    def get_content_width(self):
        # Возвращает полезную ширину страницы (между полями) в EMU
            sec = self.doc.sections[-1]
            return sec.page_width - sec.left_margin - sec.right_margin

    def parse_length(self, length_str):
        # Парсит длину: 3cm, 12pt, 1in или 50% (от ширины текста на странице)
        m = RE_LENGTH.match(str(length_str).strip())
        if not m:
            return Cm(1)
        value = float(m.group(1).replace(',', '.'))
        unit = m.group(2)
        if unit == 'cm': return Cm(value)
        if unit == 'pt': return Pt(value)
        if unit == 'in': return Cm(value * 2.54)
        if unit == '%':  return int(self.get_content_width() * (value / 100.0))
        return Cm(1)
    
    def render_paragraph(self, content, attrs):
        """Рендерит параграф из тега <para> с поддержкой <b>, <i>, <u>.."""
        content = self._replace_variables(content)
        style_id = attrs.get('style', '')
        style = self.resolve_style(style_id)
        for key, value in attrs.items():
            if key != 'style':
                style[key] = value
        
        p = self.doc.add_paragraph()
        align_map = {
            'center': WD_ALIGN_PARAGRAPH.CENTER,
            'left': WD_ALIGN_PARAGRAPH.LEFT,
            'right': WD_ALIGN_PARAGRAPH.RIGHT,
            'justify': WD_ALIGN_PARAGRAPH.JUSTIFY
        }
        p.alignment = align_map.get(style.get('align', 'left'))
        spacing = int(style.get('spacing', '0'))
        p.paragraph_format.space_before = Pt(spacing)
        p.paragraph_format.space_after = Pt(spacing)
        if 'line' in style:
            p.paragraph_format.line_spacing = float(style['line'].replace(',', '.'))
        p.paragraph_format.first_line_indent = self.parse_length(style['indent']) if 'indent' in style else Cm(0)

        # Парсинг inline-тегов <b>, <i>, <u>
        parts = RE_INLINE_HTML.split(content)
        for part in parts:
            is_bold = part.startswith('<b>') and part.endswith('</b>')
            is_italic = part.startswith('<i>') and part.endswith('</i>')
            is_underline = part.startswith('<u>') and part.endswith('</u>')
            
            if is_bold or is_italic or is_underline:
                text = part[3:-4]  # убираем теги
            else:
                text = part
            
            if not text:
                continue
            
            run = p.add_run(text)
            if 'font' in style:
                run.font.name = style['font']
            if 'size' in style:
                run.font.size = Pt(int(style['size']))
            if style.get('bold') == 'true' or is_bold:
                run.bold = True
            if style.get('italic') == 'true' or is_italic:
                run.italic = True
            if style.get('underline') == 'true' or is_underline:
                run.underline = True
    
    def add_spacer(self, height_str):
        """Добавляет отступ."""
        height = self.parse_length(height_str)
        p = self.doc.add_paragraph()
        p.paragraph_format.space_before = height
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = Pt(0)
    
    def render_image_tag(self, attrs):
        """Рендерит картинку из тега <image src="..." width="..."/>."""
        src = attrs.get('src', '')
        src = self._replace_variables(src)
        if not os.path.isabs(src):
            src = os.path.join(self.base_dir, src)
        width = self.parse_length(attrs.get('width', '10cm'))
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        try:
            p.add_run().add_picture(src, width=width)
        except Exception as e:
            print(f"  [!] Image not inserted ({src}): {e}")
    
    def render_toc(self, levels):
        # Вставляет оглавление с новой страницы без попадания в сам TOC
        p = self.doc.add_paragraph()
        no_toc_st = CFG["styles"]["no_toc_heading"]
        if no_toc_st in self.doc.styles:
            p.style = self.doc.styles[no_toc_st]
        title = self.variables.get("toc_title", CFG["headings"]["toc_title"])
        p.add_run(str(title))

        # p2 = self.doc.add_paragraph()
        # p2.paragraph_format.space_before = Pt(0)
        # p2.paragraph_format.first_line_indent = Cm(0)
        # add_toc_field(p2, levels)

    
    def render_table(self, table_xml):
        # Рендерит таблицу
               
        table_xml = self._replace_variables(table_xml)
        table_match = RE_TABLE_OPEN.match(table_xml.split('\n')[0])
        table_attrs = {}
        if table_match:
            table_attrs = dict(RE_ATTRS.findall(table_match.group(1)))
        cols = int(table_attrs.get('cols', '2'))
        table = self.doc.add_table(rows=0, cols=cols)
        table.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Разбор ширин колонок: widths="30%, 40%, 30%" или "5cm, 6cm, 6cm"
        col_widths = []
        if 'widths' in table_attrs:
            table.autofit = False
            raw_widths = [w.strip() for w in table_attrs['widths'].split(',')]
            col_widths = [self.parse_length(w) for w in raw_widths]
        
        rows_data = []
        for m in RE_TABLE_ROW.finditer(table_xml):
            row_attrs = dict(RE_ATTRS.findall(m.group(1) or ''))
            rows_data.append((row_attrs, m.group(2)))

        for row_attrs, _ in rows_data:
            row = table.add_row()
            if 'height' in row_attrs:
                row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
                row.height = self.parse_length(row_attrs['height'])
        
        occupied = [[0] * cols for _ in range(len(rows_data))]
        
        for row_idx, (row_attrs, row_content) in enumerate(rows_data):
            col_idx = 0
            for cell_match in RE_TABLE_CELL.finditer(row_content):
                while col_idx < cols and occupied[row_idx][col_idx] > 0:
                    occupied[row_idx][col_idx] -= 1
                    col_idx += 1
                if col_idx >= cols:
                    break
                
                cell_attrs = dict(RE_ATTRS.findall(cell_match.group(1)))
                cell_content = cell_match.group(2)
                rowspan = int(cell_attrs.get('rowspan', '1'))
                colspan = int(cell_attrs.get('colspan', '1'))
                
                cell = table.cell(row_idx, col_idx)
                
                if rowspan > 1 and row_idx + rowspan - 1 < len(rows_data):
                    bottom = table.cell(row_idx + rowspan - 1, col_idx)
                    cell = cell.merge(bottom)
                    for r in range(row_idx, row_idx + rowspan):
                        if r < len(occupied):
                            occupied[r][col_idx] = rowspan - (r - row_idx)
                
                if colspan > 1 and col_idx + colspan - 1 < cols:
                    right = table.cell(row_idx, col_idx + colspan - 1)
                    cell = cell.merge(right)
                
                for p in list(cell.paragraphs):
                    p._element.getparent().remove(p._element)
                
                if 'size' in table_attrs and 'size' not in cell_attrs:
                    cell_attrs['size'] = table_attrs['size']

                self._render_cell_content(cell, cell_content, cell_attrs)
                self._apply_cell_borders(cell, cell_attrs)
                col_idx += colspan

            if col_widths:
                for c_idx in range(min(cols, len(col_widths))):
                    table.cell(row_idx, c_idx).width = col_widths[c_idx]    
        
        tbl = table._tbl
        tblPr = tbl.tblPr if tbl.tblPr is not None else OxmlElement('w:tblPr')
        borders = parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '  <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '  <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '  <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '  <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '  <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '  <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
            '</w:tblBorders>')
        tblPr.append(borders)
    
    def _render_cell_content(self, cell, content, attrs):
        # Рендерит содержимое ячейки
        content = self._replace_variables(content)
        parts = RE_CELL_BR.split(content)
        align_map = {
            'center': WD_ALIGN_PARAGRAPH.CENTER,
            'left': WD_ALIGN_PARAGRAPH.LEFT,
            'right': WD_ALIGN_PARAGRAPH.RIGHT
        }
        for part_idx, part in enumerate(parts):
            small_match = RE_CELL_SMALL.match(part)
            is_small = small_match is not None
            text = small_match.group(1) if small_match else part
            text = text.strip()
            if not text and part_idx > 0:
                continue
            
            p = cell.add_paragraph()
            p.alignment = align_map.get(attrs.get('align', 'left'))
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = Pt(0)
            p.paragraph_format.first_line_indent = (
                self.parse_length(attrs['indent']) if 'indent' in attrs else Cm(0))

            small_pt = CFG["font"]["small_size"]
            default_pt = CFG["font"]["main_size"]
            target_size = Pt(small_pt) if is_small else Pt(int(attrs.get('size', default_pt)))
            target_font = attrs.get('font', CFG["font"]["main_name"])


            # Задаём размер символу конца абзаца (¤), чтобы пустые ячейки не распирало до 14 pt
            pPr = p._p.get_or_add_pPr()
            p_rPr = pPr.find(qn('w:rPr'))
            if p_rPr is None:
                p_rPr = OxmlElement('w:rPr')
                pPr.append(p_rPr)
            sz = OxmlElement('w:sz')
            sz.set(qn('w:val'), str(int(target_size.pt * 2)))
            p_rPr.append(sz)
            szCs = OxmlElement('w:szCs')
            szCs.set(qn('w:val'), str(int(target_size.pt * 2)))
            p_rPr.append(szCs)

            run = p.add_run(text)
            run.font.name = target_font
            run.font.size = target_size

            if not is_small:
                if attrs.get('bold') == 'true':
                    run.bold = True
                if attrs.get('underline') == 'true':
                    run.underline = True
                if attrs.get('sup') == 'true':
                    run.font.superscript = True
                if attrs.get('dotted') == 'true':
                    rPr = run._r.get_or_add_rPr()
                    u = OxmlElement('w:u')
                    u.set(qn('w:val'), 'dotted')
                    rPr.append(u)

    
    def _apply_cell_borders(self, cell, attrs):
        """Применяет границы к ячейке."""
        border_type = attrs.get('border', '')
        if not border_type:
            return
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcBorders = OxmlElement('w:tcBorders')
        line_val = 'dotted' if 'dotted' in border_type else 'single'
        borders_to_set = []
        if 'bottom' in border_type:
            borders_to_set = ['bottom']
        elif 'top' in border_type:
            borders_to_set = ['top']
        elif 'all' in border_type:
            borders_to_set = ['top', 'left', 'bottom', 'right']
        for b in borders_to_set:
            border = OxmlElement(f'w:{b}')
            border.set(qn('w:val'), line_val)
            border.set(qn('w:sz'), '4')
            border.set(qn('w:space'), '0')
            border.set(qn('w:color'), '000000')
            tcBorders.append(border)
        tcPr.append(tcBorders)
    
    def process_line(self, line):
        """Обрабатывает одну строку с тегом. Возвращает True, если это был тег."""
        if line.startswith('<style'):
            self.process_style_tag(line)
            return True
        elif line.startswith('<spacer'):
            m = RE_SPACER_TAG.match(line)
            if m:
                self.add_spacer(m.group(1))
            return True
        elif line.startswith('<para'):
            m = RE_PARA_TAG.match(line)
            if m:
                attrs = dict(RE_ATTRS.findall(m.group(1) or ''))
                self.render_paragraph(m.group(2), attrs)
                return True
            return False
        elif line.startswith('<image'):
            m = RE_IMAGE_TAG.match(line)
            if m:
                attrs = dict(RE_ATTRS.findall(m.group(1)))
                self.render_image_tag(attrs)
            return True
        elif line.startswith('<toc'):
            m = RE_TOC_TAG.match(line)
            levels = m.group(1) if m else "1-3"
            self.render_toc(levels)
            return True
        elif line.startswith('<table'):
            # TODO: Многострочная таблица обрабатывается отдельно
            return False
        return False

# ============================================================
# MARKDOWN GENERATOR
# ============================================================
class DocxGenerator:
    def __init__(self, doc, md_path):
        self.doc = doc
        self.md_path = md_path
        self.base_dir = os.path.dirname(os.path.abspath(md_path))
        self.tag_renderer = TagRenderer(doc, self.base_dir)

        # Загружаем документ из нашего шаблона в памяти
        
        self.bookmark_id = 1
        self.table_caption_pending = None
        self.table_counter = 0
        self.formula_counter = 1  
        self.figure_counter = 0
        self.sources_counter = 0
        self.apps_counter = 0

    
    def _preprocess_dsl(self, text, variables):
        # Раскрывает блоки <for> и <if> на основе словаря variables
        for _ in range(50):
            if not RE_FOR_BLOCK.search(text):
                break
            def replace_for(m):
                list_name, var_name, body = m.group(1), m.group(2), m.group(3)
                items = variables.get(list_name, [])
                if not isinstance(items, list):
                    items = [items]
                result = []
                for item in items:
                    block = body
                    if isinstance(item, dict):
                        for key, value in item.items():
                            block = block.replace(
                                f'{{${var_name}.{key}$}}', str(value))
                    else:
                        block = block.replace(f'{{${var_name}$}}', str(item))
                    result.append(block)
                return '\n'.join(result)
            text = RE_FOR_BLOCK.sub(replace_for, text)

        for _ in range(50):
            if not RE_IF_BLOCK.search(text):
                break
            def replace_if(m):
                var_name, body = m.group(1), m.group(2)
                value = variables.get(var_name)
                if value is not None and value != '' and value != False:
                    return body
                return ''
            text = RE_IF_BLOCK.sub(replace_if, text)
        return text
    
    def _substitute_variables(self, text, variables):
        """
        Заменяет {$variable$} на значения из YAML.
        Синтаксис {$...$} не конфликтует с формулами $...$.
        """
        def replacer(match):
            var_name = match.group(1)
            if var_name in variables:
                return str(variables[var_name])
            return match.group(0)
      
        return RE_VAR_SUB.sub(replacer, text)
    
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

    def render_inline(self, children, paragraph,
                      bold=False, italic=False, underline=False):
        for c in children:
            t = c["type"]
            if t == "text":
                self._render_text(c.get("raw", ""), paragraph,
                                  bold, italic, underline)
            elif t == "strong":
                self.render_inline(c["children"], paragraph,
                                   True, italic, underline)
            elif t == "emphasis":
                self.render_inline(c["children"], paragraph,
                                   bold, True, underline)
            elif t == "codespan":
                paragraph.add_run(c.get("raw", "")).font.name = \
                    CFG["font"]["code_name"]
            elif t == "link":
                self.render_inline(c.get("children", []), paragraph,
                                   bold, italic, underline)
            elif t == "image":
                self.render_image(c)

    def _render_text(self, text, paragraph, bold, italic, underline):
        for part in RE_UNDERLINE.split(text):
            if part.startswith('++') and part.endswith('++') \
               and len(part) > 4:
                self._render_text_with_links(
                    part[2:-2], paragraph, bold, italic, True)
            else:
                self._render_text_with_links(
                    part, paragraph, bold, italic, underline)

    def _render_text_with_links(self, text, paragraph,
                                 bold, italic, underline):
        parts = RE_INLINE_MATH.split(text)
        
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
                for link_part in RE_CROSS_REF_SPLIT.split(part):
                    if RE_CROSS_REF_FULL.fullmatch(link_part):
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
        """Рендерит картинку из Markdown с подписью и закладкой."""
        attrs = child.get("attrs", {})
        src = attrs.get("url", "")
        src = urllib.parse.unquote(src)

        if not os.path.isabs(src):
            src = os.path.join(self.base_dir, src)
        caption = self.get_text(child.get("children", []))

        m = RE_CAPTION_ID.search(caption)
        mw = RE_IMAGE_WIDTH.search(caption)

        if mw:
            val_str = mw.group(1) + (mw.group(2) or "cm")
            img_width = self.tag_renderer.parse_length(val_str)
        else:
            img_width = Cm(CFG["objects"]["image_width_cm"])

        p = self.doc.add_paragraph()
        self.apply_style(p, CFG["styles"]["image"])
        p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_before = Pt(CFG["objects"]["image_space_before_pt"])
        p.paragraph_format.space_after = Pt(0)
        try:
            p.add_run().add_picture(src, width=img_width)
        except Exception as e:
            print(f"!!! Image not inserted ({src}): {e}")

        if m:
            text = caption.replace(m.group(0), "").strip()
            self.render_figure_caption(text, m.group(1))

    def _caption(self, style_name, label, seq_name, text,
                 center=False, space_before=14, space_after=14):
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
        self.figure_counter += 1
        self.pending_label = label_id
        seq_fig = CFG["objects"]["seq_figure"]
        self._caption(CFG["styles"]["figure_caption"], seq_fig, seq_fig,
                      text, center=True, space_before=0,
                      space_after=CFG["objects"]["caption_space_pt"])

    def render_table_caption(self, text, label_id):
        self.pending_label = label_id
        seq_tbl = CFG["objects"]["seq_table"]
        self._caption(CFG["styles"]["table_caption"], seq_tbl, seq_tbl,
                      text, center=False,
                      space_before=CFG["objects"]["caption_space_pt"],
                      space_after=0)

    # render block formula $$...$$ with number on the right
    def render_formula_block(self, latex_str, label_id):
        # Insert LaTeX formula as native Word OMML with (N) number on the right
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
        widths = [Cm(w) for w in CFG["objects"]["formula_widths_cm"]]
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
        
        # prevent line break in number cell
        pPr = p_num._p.get_or_add_pPr()
        keepLines = OxmlElement('w:keepLines')
        keepLines.set(qn('w:val'), 'true')
        pPr.append(keepLines)

        p_num.add_run("(")

        bm_start = OxmlElement('w:bookmarkStart')
        bm_start.set(qn('w:id'), str(self.bookmark_id))
        bm_start.set(qn('w:name'), label_id)
        p_num._p.append(bm_start)

        add_word_field(p_num, f"SEQ {CFG['objects']['seq_formula']} \\* ARABIC")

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
        
        widths_str = None

        if self.table_caption_pending:
            text, label, widths_str = self.table_caption_pending
            # Если перед таблицей был абзац "Таблица: ..."
            self.render_table_caption(text, label)
            self.table_caption_pending = None
        else:
            # Если подписи не было, вставляем дефолтную
            self.table_counter += 1
            self.render_table_caption("", f"tbl-def-{self.table_counter}")
            
        cols = max(len(r) for r in rows)
        for r in rows:
            r += [None] * (cols - len(r))

        table = self.doc.add_table(rows=len(rows), cols=cols)
        tbl_style = CFG["styles"]["table"]
        if tbl_style in self.doc.styles:
            table.style = self.doc.styles[tbl_style]

        col_widths = []
        if widths_str:
            table.autofit = False
            col_widths = [self.tag_renderer.parse_length(w.strip()) for w in widths_str.split(',')]

        for i, row_cells in enumerate(rows):
            for j, cell_ast in enumerate(row_cells):
                try:
                    cell = table.cell(i, j)
                    is_empty = self._cell_is_empty(cell_ast)
                    if is_empty and j > 0 and \
                       not self._cell_is_empty(row_cells[j - 1]):
                        cell.merge(table.cell(i, j - 1))
                        continue

                    for p in list(cell.paragraphs):
                        p._element.getparent().remove(p._element)

                    p = cell.add_paragraph()
                    # Жестко задаем 0 см вместо None
                    p.paragraph_format.first_line_indent = Cm(0)
                    p.paragraph_format.line_spacing = 1.0
                    p.paragraph_format.alignment = \
                        WD_ALIGN_PARAGRAPH.CENTER if i == 0 \
                        else WD_ALIGN_PARAGRAPH.LEFT
                    if cell_ast is not None and "children" in cell_ast:
                        self.render_inline(cell_ast["children"], p)

                        # Форматирование таблицы
                        for run in p.runs:
                            run.font.name = CFG["font"]["main_name"]
                            run.font.size = Pt(CFG["font"]["table_size"])
                            run.bold = (i == 0)
                except Exception as e:
                    print(f"!!! Cell {i},{j}: {e}")

        if col_widths:
            for row in table.rows:
                for c_idx in range(min(cols, len(col_widths))):
                    row.cells[c_idx].width = col_widths[c_idx]            

    def _cell_is_empty(self, cell_ast):
        if cell_ast is None:
            return True
        children = cell_ast.get("children", [])
        if not children:
            return not (cell_ast.get("text") or
                        cell_ast.get("raw") or "").strip()
        return not self.get_text(children).strip()

    # ============================================================
    # СПИСКИ (простые, через встроенные стили)
    # ============================================================

    def _make_num_instance(self, abstract_id):
        # ДОБАВЛЕНО: отдельный экземпляр нумерации на каждый список,
        # чтобы каждый нумерованный список начинался с 1, а не продолжал предыдущий
        numbering = self.doc.part.numbering_part.element
        ids = [int(n.get(qn('w:numId')))
               for n in numbering.findall(qn('w:num'))]
        new_id = max(ids) + 1 if ids else 1
        xml = (f'<w:num {nsdecls("w")} w:numId="{new_id}">'
               f'<w:abstractNumId w:val="{abstract_id}"/>'
               f'<w:lvlOverride w:ilvl="0">'
               f'<w:startOverride w:val="1"/></w:lvlOverride>'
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
                        f'<w:numPr {nsdecls("w")}>'
                        f'<w:ilvl w:val="0"/>'
                        f'<w:numId w:val="{num_id}"/>'
                        f'</w:numPr>'))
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

            # check for block formula $$...$$ {#label}
            fm = RE_BLOCK_MATH.match(content.strip())
            if fm:
                latex = fm.group(1).strip()
                label = fm.group(2) or f"eq-{self.bookmark_id}"
                self.render_formula_block(latex, label)
                return

            if content.startswith(("Таблица: ", "Table: ")):
                text = RE_TABLE_PREFIX.sub("", content)
                m = RE_CAPTION_ID.search(text)
                mw = RE_TABLE_WIDTHS.search(text)
                label = m.group(1) if m else f"tbl-{self.bookmark_id}"
                widths_str = mw.group(1) if mw else None
                text = RE_CURLY_BLOCK.sub('', text).strip()
                self.table_caption_pending = (text, label, widths_str)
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
            no_toc_list = [s.lower() for s in CFG["headings"]["no_toc_special"]]
            toc_list = [s.lower() for s in CFG["headings"]["toc_special"]]
            if text in no_toc_list:
                p.style = self.doc.styles[CFG["styles"]["no_toc_heading"]]
            elif text in toc_list:
                p.style = self.doc.styles[CFG["styles"]["dop_heading"]]


        elif t == "list":
            self.render_list(token)
        elif t == "table":
            self.render_table(token)
            # Пустая строка после таблицы
            self.doc.add_paragraph()

    def render(self, md_text):
        # Нормализует кусок Markdown, ставит подписи перед таблицами и рендерит блоки."""
        md_text = md_text.replace("—»", "→").replace("-->", "→").replace("->", "→")
        md_text = RE_MD_BULLET.sub(r'\1- \2', md_text)
        md_text = RE_MD_LIST_SPACING.sub(r'\1\n\n\2', md_text)
        md = mistune.create_markdown(renderer=None,
                                     plugins=["table",
                                              "strikethrough"])
        tokens = list(md(md_text))

        # Подпись таблицы ставим ПЕРЕД таблицей
        reordered = []
        idx = 0
        while idx < len(tokens):
            tok = tokens[idx]
            nxt = tokens[idx + 1] if idx + 1 < len(tokens) else None
            if (tok["type"] == "table"
                    and nxt is not None
                    and nxt["type"] == "paragraph"
                    and self.get_text(nxt.get("children", []))
                       .startswith(("Таблица: ", "Table: "))):
                reordered.append(nxt)   # сначала подпись
                reordered.append(tok)   # потом таблица
                idx += 2
            else:
                reordered.append(tok)
                idx += 1

        # Рендерим ОДИН раз
        for token in reordered:
            self.render_block(token)
            

    def render_mixed(self, text, variables=None):
        # 1. Берём переменные из YAML (если есть) и дополняем тегами <var name="...">...</var>
        # 1. Берём переменные из YAML (если это словарь) и дополняем тегами <var name="...">...</var>
        merged_vars = dict(variables) if isinstance(variables, dict) else {}

        def collect_var(m):
            merged_vars[m.group(1)] = m.group(2).strip('\r\n')
            return ''
        text = RE_VAR_BLOCK.sub(collect_var, text)

        # 2. Если есть хоть какие-то переменные (из YAML или <var>) — раскрываем DSL и подставляем
        if merged_vars:
            text = self._preprocess_dsl(text, merged_vars)
            text = self._substitute_variables(text, merged_vars)
            self.tag_renderer.set_variables(merged_vars)
        
        # парсим стили из текста
        for m in RE_STYLE_TAG.finditer(text):
            style_id = m.group(1)
            attrs = dict(RE_ATTRS.findall(m.group(2)))
            self.tag_renderer.styles[style_id] = attrs
    
        # удаляем теги стилей из текста
        text = RE_STYLE_STRIP.sub('', text)    
        
        lines = text.split('\n')
        md_buffer = []
        i = 0
        
        def flush_markdown():
            if md_buffer:
                self.render('\n'.join(md_buffer))
                md_buffer.clear()   
        
        while i < len(lines):
            line = lines[i].strip()
            
            # обработка <script="p">...</script>
            if line.startswith('<script'):
                flush_markdown()

                script_end = i + 1
                while script_end < len(lines) and not lines[script_end].strip().startswith('</script>'):
                    script_end += 1
                
                script_code = '\n'.join(lines[i + 1:script_end]) 
                
                if script_code.strip():
                    try:
                        sandbox = {'doc': self.doc, 'gen': self, 'help': show_help}
                        exec(script_code, sandbox)
                    except Exception as e:
                        print(f"  [!] Script error: {e}")
                        traceback.print_exc()
                i = script_end + 1
                continue
            
            elif line.lower().startswith(('<h1', '<h2', '<h3', '<h4', '<h5', '<h6')):
                flush_markdown()
                m = RE_HEADING_TAG.match(line)
                if m:
                    lvl = int(m.group(1))
                    h_text = m.group(2).strip()
                    self.render('#' * lvl + ' ' + h_text)
                i += 1
                continue
            
            # Обработка многострочных <para>...</para>
            elif line.startswith('<para'):
                flush_markdown()
                para_end = i
                # Ищем закрывающий тег
                while para_end < len(lines) and '</para>' not in lines[para_end]:
                    para_end += 1
                
                para_xml = '\n'.join(lines[i:para_end + 1])
                
                m = RE_PARA_TAG.match(para_xml)
                if m:
                    attrs_str = m.group(1) or ''
                    content = m.group(2)
                    attrs = dict(RE_ATTRS.findall(attrs_str))
                    self.tag_renderer.render_paragraph(content, attrs)
                i = para_end + 1
                continue    

            elif line.startswith('<table'):
                flush_markdown()
                table_end = i
                while table_end < len(lines) and not lines[table_end].strip().startswith('</table>'):
                    table_end += 1
                table_xml = '\n'.join(lines[i:table_end + 1])
                self.tag_renderer.render_table(table_xml)
                i = table_end + 1
                continue

            elif line.upper().startswith('<BIB>'):
                flush_markdown()
                bib_end = i + 1
                while bib_end < len(lines) and '</BIB>' not in lines[bib_end].upper():
                    bib_end += 1
                bib_lines = [l.strip() for l in lines[i + 1:bib_end] if l.strip()]
                self.sources_counter += len(bib_lines)
                # Рендерим источники как нумерованный список
                self.render('\n'.join(bib_lines))
                i = bib_end + 1
                continue

            elif line.upper().startswith('<APX'):
                flush_markdown()
                m = RE_APX_TAG.match(line)
                if m:
                    attrs = dict(RE_ATTRS.findall(m.group(1)))
                    idx_str = attrs.get('index', '')
                    title_str = attrs.get('title', '')
                    self.apps_counter += 1

                    p = self.doc.add_paragraph()
                    p.style = self.doc.styles["Heading 1"]
                    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                    p.paragraph_format.first_line_indent = Cm(0)
                    p.paragraph_format.space_after = Pt(6) if title_str else Pt(first_vars.get('h1_after', 28) if 'first_vars' in locals() else 14)

                    full_heading = f"ПРИЛОЖЕНИЕ {idx_str}" + (f" — {title_str}" if title_str else "")
                    run = p.add_run(full_heading)
                    run.font.name = "Times New Roman"
                    run.font.size = Pt(14)
                    run.bold = True
                i += 1
                continue

            
            elif line.startswith(('<style', '<spacer', '<image', '<toc')):
                flush_markdown()
                self.tag_renderer.process_line(line)
                i += 1
                continue
            
            md_buffer.append(lines[i])
            i += 1
        
        flush_markdown()

    def replace_placeholder(self, placeholder, text, bold=False):
        # Заменяет все вхождения плейсхолдера во всём документе
        replaced = False
        for paragraph in self.doc.paragraphs:
            if placeholder in paragraph.text:
                done_in_runs = False
                for run in paragraph.runs:
                    if placeholder in run.text:
                        run.text = run.text.replace(placeholder, text)
                        if bold:
                            run.bold = True
                        done_in_runs = True
                if not done_in_runs:
                    original_text = paragraph.text
                    paragraph.clear()
                    run = paragraph.add_run(original_text.replace(placeholder, text))
                    run.bold = bold
                replaced = True
        return replaced

# ============================================================
# УНИФИЦИРОВАННЫЙ ГЕНЕРАТОР
# ============================================================
class UnifiedGenerator:
    def __init__(self, input_file):
        self.input_file = input_file
        self.base_dir = os.path.dirname(os.path.abspath(input_file))
        raw_text = self._resolve_includes(os.path.abspath(input_file))
        self.text = RE_HTML_COMMENT.sub('', raw_text)
        self.doc = None

    def _resolve_includes(self, file_path, depth=0):
        """Рекурсивно подставляет содержимое тегов <include file="..."/>."""
        if depth > 10:
            print(f"  [!] Include depth limit exceeded: {file_path}")
            return ""
        if not os.path.exists(file_path):
            print(f"  [!] Included file not found: {file_path}")
            return ""
        with open(file_path, 'r', encoding='utf-8') as f:
            content = f.read()
        curr_dir = os.path.dirname(file_path)

        def replacer(m):
            inc_rel = m.group(1)
            inc_path = inc_rel if os.path.isabs(inc_rel) else os.path.join(curr_dir, inc_rel)
            return self._resolve_includes(os.path.abspath(inc_path), depth + 1)

        return RE_INCLUDE_TAG.sub(replacer, content)

    def _setup_first_page_footer(self):
        # Убирает номер страницы из колонтитула первой (титульной) страницы
        section = self.doc.sections[0]
        section.different_first_page_header_footer = True
        first_footer = section.first_page_footer
        first_footer.is_linked_to_previous = False
        for p in first_footer.paragraphs:
            for run in p.runs:
                run.text = ""
    
    def process(self):
        out = os.path.splitext(self.input_file)[0] + ".docx"
        sections = parse_file_sections(self.text)
        
        TEMPLATE_STREAM.seek(0)
        self.doc = Document(TEMPLATE_STREAM)

        first_vars = sections[0][1] if sections else {}
        
        h_default = CFG["headings"]
        h_cfg = {
            'Heading 1': (0, first_vars.get('h1_after', h_default['h1_after'])),
            CFG["styles"]["dop_heading"]: (0, first_vars.get('h1_after', h_default['h1_after'])),
            CFG["styles"]["no_toc_heading"]: (0, first_vars.get('h1_after', h_default['h1_after'])),
            'Heading 2': (first_vars.get('h2_before', h_default['h2_before']), first_vars.get('h2_after', h_default['h2_after'])),
            'Heading 3': (first_vars.get('h3_before', h_default['h3_before']), first_vars.get('h3_after', h_default['h3_after'])),
}

        for st_name, (sp_before, sp_after) in h_cfg.items():
            if st_name in self.doc.styles:
                pf = self.doc.styles[st_name].paragraph_format
                pf.space_before = Pt(float(sp_before))
                pf.space_after = Pt(float(sp_after))


        if sections and sections[0][1].get('first_page_no_number'):
            self._setup_first_page_footer()

        md_gen = DocxGenerator(self.doc, self.input_file)

        global_vars = {}
        for i, (sec_type, yaml_vars, content) in enumerate(sections):
          global_vars.update(yaml_vars)
          if i > 0:
              self.doc.add_page_break()
          if content:
              md_gen.render_mixed(content, variables=global_vars)
        
        # Подставляем известные счётчики до сохранения
        md_gen.replace_placeholder("{$STAT_FIGURES$}", str(md_gen.figure_counter))
        md_gen.replace_placeholder("{$STAT_TABLES$}", str(md_gen.table_counter))
        md_gen.replace_placeholder("{$STAT_SOURCES$}", str(md_gen.sources_counter))
        md_gen.replace_placeholder("{$STAT_APPS$}", str(md_gen.apps_counter))
        
        if not close_word_file(out):
            print("  [!] Cannot save. Close the file.")
            sys.exit(1)
        
        self.doc.save(out)

        self.doc.save(out)

        # Обновляем поля, считаем страницы и подставляем {$STAT_PAGES$} через Word COM
        try:
            import win32com.client as win32
            word = win32.Dispatch("Word.Application")
            word.Visible = False
            wdoc = word.Documents.Open(os.path.abspath(out))
            wdoc.Fields.Update()
            for toc in wdoc.TablesOfContents:
                toc.Update()
            total_pages = wdoc.ComputeStatistics(2)  # 2 = wdStatisticPages
            find = wdoc.Content.Find
            find.Execute("{$STAT_PAGES$}", False, False, False, False, False, True, 1, False, str(total_pages), 2)
            wdoc.Save()
            wdoc.Close()
        except Exception as e:
            print(f"  [!] Auto page count skipped: {e}")

        print(f"Saved: {out}")
        try:
            os.startfile(out)
        except Exception as e:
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
        print(f"  [!] File '{os.path.basename(filepath)}' is open in Word. Close it.")
        return False
    except Exception as e:
        print(f"  [!] Failed to close file via Word: {e}")
        return False

HELP_TEXT = """
====================================================================
  MD_TO_DOCX — Генератор документов Word (.docx) по ГОСТ из Markdown
====================================================================

ИСПОЛЬЗОВАНИЕ:
  py md_to_docx.py <файл.md>      Скомпилировать .md в .docx и открыть в Word
  py md_to_docx.py --help (-h)    Показать эту справку

1. СТРУКТУРА ФАЙЛА И ПЕРЕМЕННЫЕ (YAML)
  Блоки '---' делят документ на секции с разрывом страницы:
  ---
  author: Иванов И.И.
  first_page_no_number: true   # скрыть номер на первой странице
  ---
  Вставка переменной в текст или тег: {$author$}

2. ЛОГИКА И ЦИКЛЫ В ШАБЛОНАХ (DSL)
  Цикл по списку из YAML:
    <for list="items" var="x">
      <para>{$x.name$} — {$x.value$}</para>
    </for>
  Условие (если переменная задана и не пустая):
    <if var="consultant">
      <para>Консультант: {$consultant$}</para>
    </if>

3. ТЕГИ ВЁРСТКИ (ДЛЯ ТИТУЛЬНИКОВ И РАМОК)
  <style id="h" font="Times New Roman" size="14" align="center" bold="true"/>
  <para style="h" spacing="6">Текст с <b>жирным</b>, <i>курсивом</i>, <u>подчёркиванием</u></para>
  <spacer height="3cm"/>
  <image src="images/logo.png" width="5cm"/>
  <toc levels="1-3"/>
  <table cols="2">
    <row>
      <cell align="left">Слева</cell>
      <cell align="right" border="bottom dotted" rowspan="1" colspan="1">Подпись<br/><small>(подстрочник)</small></cell>
    </row>
  </table>

4. MARKDOWN, ФОРМУЛЫ, ССЫЛКИ И ОБЪЕКТЫ
  * Формулы LaTeX:
      Внутри строки: $E = mc^2$
      Блочная с номером справа: $$a^2 + b^2 = c^2$$ {#eq-pythagoras}
  * Рисунки с автонумерацией:
      ![Подпись рисунка {#fig-arch width=14}](images/arch.png)
  * Таблицы с подписью (ставится до или после таблицы):
      Таблица: Название таблицы {#tbl-data}
  * Перекрёстные ссылки в тексте (обновляются по F9 в Word):
      см. рис. @fig-arch, табл. @tbl-data, формулу @eq-pythagoras
  * Спецзаголовки:
      '# Введение', '# Заключение', '# Список использованных источников'
      автоматически оформляются по центру заглавными с новой страницы.
  * Форматирование:
      ++подчёркнутый текст++, замена '->', '-->', '—»' на стрелку '→'.
      sup="true", widths="20%, 80%"


5. ВСТРОЕННЫЕ PYTHON-СКРИПТЫ
  <script>
    # Доступны объекты: doc (python-docx Document) и gen (DocxGenerator)
    gen.replace_placeholder("{$DATE$}", "11.12.2026", bold=True)
  </script>
====================================================================
"""

def show_help(as_text=False):
    """Выводит справку по возможностям и синтаксису md_to_docx."""
    if as_text:
        return HELP_TEXT
    print(HELP_TEXT)
    

if __name__ == "__main__":
    if len(sys.argv) < 2 or sys.argv[1] in ("-h", "--help", "/?"):
        show_help()
        sys.exit(0 if len(sys.argv) >= 2 else 1)
    if sys.argv[1] == "--init-config":
        init_config(SCRIPT_DIR, overwrite=True)
        sys.exit(0)
    input_file = sys.argv[1]
    UnifiedGenerator(input_file).process()


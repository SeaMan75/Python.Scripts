# -*- coding: utf-8 -*-
"""py_block.py — выполнение Python-блоков ```py ... ``` из Markdown."""

import re
import sys
import traceback
from dataclasses import dataclass
from typing import Callable

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import (WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX,
                            WD_LINE_SPACING, WD_UNDERLINE)
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.oxml.shared import OxmlElement
from docx.shared import Cm, Emu, Inches, Mm, Pt, RGBColor


@dataclass
class PyBlock:
    code: str
    line: int


# Регэксп: ```py / ```python ... ``` (не жадный, многострочный)
_RE = re.compile(r"^```(?:py|python)\s*\n(.*?)^```\s*$", re.M | re.S)


def norm(name: str) -> str:
    return " ".join(str(name).split()).casefold()

def extract(md_text: str) -> tuple[str, list[PyBlock]]:
    """Вырезает py-блоки, возвращает очищенный текст и список блоков."""
    blocks = []
    for m in _RE.finditer(md_text):
        line_no = md_text.count("\n", 0, m.start()) + 1
        blocks.append(PyBlock(code=m.group(1), line=line_no))
    cleaned = _RE.sub("", md_text)
    return cleaned, blocks


def make_sandbox(doc: Document, generator) -> dict:
    # Импорт алиасов из md_to_docx
    import sys
    md_to_docx = sys.modules.get("__main__")
    ALIASES = getattr(md_to_docx, "ALIASES", {})

    def black():
        """Возвращает RGBColor для черного."""
        return RGBColor(0, 0, 0)

    def style(name):
        """Ищет стиль по любому имени (рус/англ/ID)."""
        # Прямой поиск
        try:
            return doc.styles[name]
        except KeyError:
            pass
        # Через алиасы
        from py_block import norm
        key = norm(name)
        if key in ALIASES:
            try:
                return doc.styles[ALIASES[key]]
            except KeyError:
                pass
        # Перебор всех стилей
        for s in doc.styles:
            if norm(s.name) == key or norm(s.style_id) == key:
                return s
        raise KeyError(f"Стиль '{name}' не найден")

    """Переменные, доступные внутри ```py блоков."""
    return {
        # Документ и генератор (чтобы можно было вызывать render_inline и т.п.)
        "doc": doc,
        "gen": generator,
        "style": style,

        # Типы стилей
        "PARAGRAPH": WD_STYLE_TYPE.PARAGRAPH,
        "CHARACTER": WD_STYLE_TYPE.CHARACTER,
        "TABLE":     WD_STYLE_TYPE.TABLE,
        "LIST":      WD_STYLE_TYPE.LIST,

        # OOXML
        "OxmlElement": OxmlElement,
        "parse_xml":   parse_xml,
        "qn":          qn,

        # Единицы и цвета
        "Pt": Pt, "Cm": Cm, "Mm": Mm, "Inches": Inches, "Emu": Emu,
        "RGBColor": RGBColor,

        # Константы
        "ALIGN": {
            "left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
            "right": WD_ALIGN_PARAGRAPH.RIGHT, "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
        },
        "UNDERLINE": {k: getattr(WD_UNDERLINE, k) for k in
                      ("SINGLE", "DOUBLE", "DOTTED", "DASH", "WAVY", "WORDS")},
        "LINE_SPACING": {k: getattr(WD_LINE_SPACING, k) for k in
                         ("SINGLE", "ONE_POINT_FIVE", "DOUBLE", "AT_LEAST",
                          "EXACTLY", "MULTIPLE")},

        # Хелперы
        "add_style": lambda name, stype=WD_STYLE_TYPE.PARAGRAPH, base=None: _add_style(doc, name, stype, base),
        "set_font":  _set_font,
        "set_para":  _set_para,
        "set_border": _set_border,
        "set_shading": _set_shading,
        "set_outline_level": _set_outline_level,

        # Стандартные библиотеки
        "re": re, "os": __import__("os"), "sys": sys,
        "Path": __import__("pathlib").Path,
    }


def _add_style(doc, name, stype, base=None):
    s = doc.styles.add_style(name, stype)
    if base:
        s.base_style = doc.styles[base] if isinstance(base, str) else base
    return s


def _set_font(style, *, name=None, size=None, bold=None, italic=None,
              color=None, underline=None):
    f = style.font
    if name is not None:
        rpr = style.element.get_or_add_rPr()
        fonts = rpr.find(qn("w:rFonts"))
        if fonts is None:
            fonts = OxmlElement("w:rFonts")
            rpr.append(fonts)
        for a in ("ascii", "hAnsi", "eastAsia", "cs"):
            fonts.set(qn("w:" + a), name)
        for a in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
            fonts.attrib.pop(qn("w:" + a), None)
    if size is not None:      f.size = size
    if bold is not None:      f.bold = bold
    if italic is not None:    f.italic = italic
    
    # Обработка цвета
    if color is not None:
        if color == "auto":
            # Сбросить цвет — наследуется от стиля
            rpr = style.element.find(qn("w:rPr"))
            if rpr is not None:
                for el in rpr.findall(qn("w:color")):
                    rpr.remove(el)
        else:
            f.color.rgb = color
    
    if underline is not None: f.underline = underline


def _set_para(style, *, align=None, left_indent=None, right_indent=None,
              first_line_indent=None, space_before=None, space_after=None,
              line_spacing=None, line_spacing_rule=None,
              keep_with_next=None, keep_together=None, page_break_before=None,
              widow_control=None, outline_level=None):
    pf = style.paragraph_format
    if align is not None:              pf.alignment = align
    if left_indent is not None:        pf.left_indent = left_indent
    if right_indent is not None:       pf.right_indent = right_indent
    if first_line_indent is not None:  pf.first_line_indent = first_line_indent
    if space_before is not None:       pf.space_before = space_before
    if space_after is not None:        pf.space_after = space_after
    if line_spacing is not None:       pf.line_spacing = line_spacing
    if line_spacing_rule is not None:  pf.line_spacing_rule = line_spacing_rule
    if keep_with_next is not None:     pf.keep_with_next = keep_with_next
    if keep_together is not None:      pf.keep_together = keep_together
    if page_break_before is not None:  pf.page_break_before = page_break_before
    if widow_control is not None:      pf.widow_control = widow_control
    if outline_level is not None:
        ppr = style.element.get_or_add_pPr()
        ol = ppr.find(qn("w:outlineLvl"))
        if ol is None:
            ol = OxmlElement("w:outlineLvl")
            ppr.append(ol)
        ol.set(qn("w:val"), str(int(outline_level)))


def _set_border(style, side="all", *, style_name="single", size_pt=0.5,
                color="000000", space_pt=1):
    """side: 'all' | 'top' | 'bottom' | 'left' | 'right' | 'between'."""
    sz = int(round(size_pt * 8))
    sp = int(round(space_pt))
    attrs = {"val": style_name, "sz": sz, "color": color, "space": sp}
    ppr = style.element.get_or_add_pPr()
    bdr = ppr.find(qn("w:pBdr"))
    if bdr is None:
        bdr = OxmlElement("w:pBdr")
        ppr.append(bdr)
    sides = ("top", "left", "bottom", "right") if side == "all" else (side,)
    for s in sides:
        el = bdr.find(qn("w:" + s))
        if el is None:
            el = OxmlElement("w:" + s)
            bdr.append(el)
        for k, v in attrs.items():
            el.set(qn("w:" + k), str(v))


def _set_shading(style, fill, color="auto", val="clear"):
    ppr = style.element.get_or_add_pPr()
    shd = ppr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        ppr.append(shd)
    shd.set(qn("w:fill"), fill.lstrip("#"))
    shd.set(qn("w:color"), color)
    shd.set(qn("w:val"), val)


def _set_outline_level(style, level):
    ppr = style.element.get_or_add_pPr()
    ol = ppr.find(qn("w:outlineLvl"))
    if ol is None:
        ol = OxmlElement("w:outlineLvl")
        ppr.append(ol)
    ol.set(qn("w:val"), str(int(level)))


def run_blocks(blocks: list[PyBlock], sandbox: dict, verbose: bool = True) -> int:
    """Выполняет все блоки. Возвращает количество ошибок."""
    errors = 0
    for i, b in enumerate(blocks, 1):
        if verbose:
            print(f"\n[py #{i}] строка {b.line} ({len(b.code)} симв.)")
        try:
            exec(b.code, sandbox)        # noqa: S102 — локальный инструмент
        except Exception:
            errors += 1
            print(f"!!! Ошибка в блоке #{i} (строка MD {b.line}):")
            traceback.print_exc()
    return errors
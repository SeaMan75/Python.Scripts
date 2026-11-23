# -*- coding: utf-8 -*-
"""md_to_docx.py — Markdown -> DOCX. Запуск: py -3.13 md_to_docx.py file.md"""

import os
import re
import sys

import mistune
from docx import Document
from docx.oxml.ns import qn
from docx.oxml.shared import OxmlElement
from docx.shared import Cm

# ============================================================
# СТИЛИ И ПАРАМЕТРЫ — править здесь
# ============================================================
STYLE_HEADING_PREFIX = "Заголовок "          # в XML: Heading 1, Heading 2 ...
STYLE_IMAGE          = "Картинка"
STYLE_FIGURE_CAPTION = "Подпись картинки"
STYLE_TABLE_CAPTION  = "Название таблицы"
STYLE_TABLE          = "Table Grid"
STYLE_NORMAL         = "Normal"
STYLE_BULLET         = "List Bullet"
STYLE_NUMBER         = "List Number"

SEQ_FIGURE     = "Рисунок"
SEQ_TABLE      = "Таблица"
IMAGE_WIDTH_CM = 14

# Русские имена встроенных стилей -> имена в XML
ALIASES = {}
for _i in range(1, 10):
    ALIASES[f"заголовок {_i}"] = f"Heading {_i}"
    ALIASES[f"heading{_i}"] = f"Heading {_i}"
ALIASES.update({
    "обычный": "Normal",
    "маркированный список": "List Bullet",
    "нумерованный список": "List Number",
    "сетка таблицы": "Table Grid",
})


def norm(name):
    """Нормализуем пробелы и регистр: 'Заголовок  1' -> 'заголовок 1'."""
    return " ".join(name.split()).casefold()


def add_word_field(paragraph, instr):
    """Нативное поле Word: SEQ / REF."""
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

    # Кэш-значение, чтобы было читаемо до первого обновления
    cached = OxmlElement("w:t")
    cached.text = "1"
    run._r.append(cached)

    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(end)


class DocxGenerator:
    def __init__(self, md_path, template_path=None):
        self.md_path = md_path
        self.base_dir = os.path.dirname(os.path.abspath(md_path))

        if template_path and os.path.exists(template_path):
            self.doc = Document(template_path)
            self.clear_document()
        else:
            self.doc = Document()

        # Индекс реально существующих стилей (по имени и по styleId)
        self._style_index = {}
        for s in self.doc.styles:
            self._style_index.setdefault(norm(s.name), s)
            self._style_index.setdefault(norm(s.style_id), s)
        self._warned = set()

        self.bookmark_id = 1

        # Обновлять поля при открытии (без дублирования элемента)
        settings = self.doc.settings.element
        upd = settings.find(qn("w:updateFields"))
        if upd is None:
            upd = OxmlElement("w:updateFields")
            settings.append(upd)
        upd.set(qn("w:val"), "true")

    def clear_document(self):
        """Убираем текст шаблона, НО сохраняем w:sectPr (иначе таблицы не создать)."""
        body = self.doc.element.body
        for child in list(body):
            if child.tag in (qn("w:p"), qn("w:tbl")):
                body.remove(child)

    # ---------- стили ----------

    def _find_style(self, name):
        s = self._style_index.get(norm(name))
        if s is not None:
            return s
        alias = ALIASES.get(norm(name))
        return self._style_index.get(norm(alias)) if alias else None

    def _warn(self, name):
        if name not in self._warned:
            self._warned.add(name)
            print(f"!!! Стиль '{name}' не найден. Доступные: "
                  + ", ".join(s.name for s in self.doc.styles
                              if str(s.type).startswith("PARAGRAPH")))

    def apply_style(self, paragraph, name):
        s = self._find_style(name)
        if s is None:
            self._warn(name)
            s = self._find_style(STYLE_NORMAL)
        if s is not None:
            paragraph.style = s

    # ---------- подписи ----------

    def _caption(self, style_name, label, seq_name, text):
        """Подпись: «Рисунок 1. Текст». В закладку попадает только номер."""
        p = self.doc.add_paragraph()
        self.apply_style(p, style_name)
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
        self._caption(STYLE_FIGURE_CAPTION, SEQ_FIGURE, SEQ_FIGURE, text)

    def render_table_caption(self, text, label_id):
        self.pending_label = label_id
        self._caption(STYLE_TABLE_CAPTION, SEQ_TABLE, SEQ_TABLE, text)

    # ---------- inline ----------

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
        # подчёркивание: ++текст++
        for part in re.split(r'(\+\+[^+]+\+\+)', text):
            if part.startswith('++') and part.endswith('++') and len(part) > 4:
                self._render_text_with_links(part[2:-2], paragraph, bold, italic, True)
            else:
                self._render_text_with_links(part, paragraph, bold, italic, underline)

    def _render_text_with_links(self, text, paragraph, bold, italic, underline):
        # ссылки только вида @fig-xxx и @tbl-xxx (имейлы не трогаем)
        for part in re.split(r'(@(?:fig|tbl)-[\w-]+)', text):
            if re.fullmatch(r'@(?:fig|tbl)-[\w-]+', part):
                add_word_field(paragraph, f"REF {part[1:]} \\h")
            elif part:
                r = paragraph.add_run(part)
                r.bold = bold
                r.italic = italic
                r.underline = underline

    def render_image(self, child):
        attrs = child.get("attrs", {})
        src = attrs.get("url", "")
        if not os.path.isabs(src):
            src = os.path.join(self.base_dir, src)

        caption = self.get_text(child.get("children", []))
        m = re.search(r"\{#([\w-]+)\}", caption)

        p = self.doc.add_paragraph()
        self.apply_style(p, STYLE_IMAGE)
        try:
            p.add_run().add_picture(src, width=Cm(IMAGE_WIDTH_CM))
        except Exception as e:
            print(f"!!! Картинка не вставлена ({src}): {e}")

        if m:
            text = caption.replace(m.group(0), "").strip()
            self.render_figure_caption(text, m.group(1))

    # ---------- таблицы ----------

    def render_table(self, token):
        rows = []
        for section in token.get("children", []):
            children = section.get("children", [])
            if not children:
                continue
            if children[0]["type"] == "table_row":
                # тело: каждая строка обёрнута в table_row
                for row in children:
                    rows.append([self._cell_text(c) for c in row.get("children", [])])
            else:
                # шапка: ячейки лежат прямо, все вместе = одна строка
                rows.append([self._cell_text(c) for c in children])

        if not rows:
            return

        cols = max(len(r) for r in rows)
        for r in rows:
            r += [""] * (cols - len(r))

        table = self.doc.add_table(rows=len(rows), cols=cols)
        s = self._find_style(STYLE_TABLE)
        if s is not None:
            table.style = s

        for i, data in enumerate(rows):
            for j, text in enumerate(data):
                try:
                    cell = table.cell(i, j)
                    if not text.strip() and j > 0:
                        cell.merge(table.cell(i, j - 1))
                    else:
                        cell.text = text
                except Exception as e:
                    print(f"!!! Ячейка {i},{j}: {e}")

    def _cell_text(self, cell):
        if "children" in cell:
            return self.get_text(cell["children"])
        return cell.get("text", cell.get("raw", ""))

    # ---------- блоки ----------

    def render_block(self, token):
        t = token["type"]

        if t == "paragraph":
            content = self.get_text(token.get("children", []))

            if content.startswith(("Таблица: ", "Table: ")):
                text = re.sub(r"^(Таблица: |Table: )", "", content)
                m = re.search(r"\{#([\w-]+)\}", text)
                if m:
                    label = m.group(1)
                    text = text.replace(m.group(0), "").strip()
                else:
                    label = f"tbl-{self.bookmark_id}"
                self.render_table_caption(text, label)
                return

            p = self.doc.add_paragraph()
            self.render_inline(token.get("children", []), p)

        elif t == "heading":
            level = token["attrs"]["level"]
            p = self.doc.add_paragraph()
            self.apply_style(p, f"{STYLE_HEADING_PREFIX} {level}")
            self.render_inline(token.get("children", []), p)

        elif t == "list":
            style = STYLE_NUMBER if token["attrs"]["ordered"] else STYLE_BULLET
            for item in token.get("children", []):
                for block in item.get("children", []):
                    if block["type"] == "paragraph":
                        p = self.doc.add_paragraph()
                        self.apply_style(p, style)
                        self.render_inline(block.get("children", []), p)

        elif t == "table":
            self.render_table(token)

    # ---------- запуск ----------

    def render(self, md_text):
        md = mistune.create_markdown(renderer=None, plugins=["table", "strikethrough"])
        for token in md(md_text):
            self.render_block(token)

        out = os.path.splitext(self.md_path)[0] + ".docx"
        self.doc.save(out)
        print(f"Успешно сохранено: {out}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Использование: py -3.13 md_to_docx.py input.md")
        sys.exit(1)

    input_file = sys.argv[1]
    template = os.path.join(os.path.dirname(os.path.abspath(input_file)), "template.docx")
    if not os.path.exists(template):
        template = None

    with open(input_file, "r", encoding="utf-8") as f:
        text = f.read()

    DocxGenerator(input_file, template).render(text)
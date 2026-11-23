# -*- coding: utf-8 -*-
"""md_to_docx.py — Markdown -> DOCX. Запуск: py -3.13 md_to_docx.py file.md"""

import os
import re
import sys

import mistune
from docx import Document
from docx.oxml.ns import qn
from docx.oxml.shared import OxmlElement
from docx.shared import Cm, Pt
from docx.enum.style import WD_STYLE_TYPE
from py_block import extract as py_extract, make_sandbox, run_blocks

# ============================================================
# СТИЛИ И ПАРАМЕТРЫ
# ============================================================
# style_id встроенных стилей Word (БЕЗ ПРОБЕЛОВ!)
STYLE_HEADING_MAP = {1: "Heading1", 2: "Heading2", 3: "Heading3"}
STYLE_LIST_BULLET = "ListBullet"
STYLE_LIST_NUMBER = "ListNumber"

STYLE_IMAGE          = "Картинка"
STYLE_FIGURE_CAPTION = "Подпись картинки"
STYLE_TABLE_CAPTION  = "Название таблицы"
STYLE_TABLE          = "Table Grid"
STYLE_NORMAL         = "Normal"

CUSTOM_BULLET_STYLE = "Custom Bullet List"
CUSTOM_NUMBER_STYLE = "Custom Number List"

SEQ_FIGURE     = "Рисунок"
SEQ_TABLE      = "Таблица"
IMAGE_WIDTH_CM = 14

ALIASES = {}
for _i in range(1, 10):
    ALIASES[f"заголовок {_i}"] = f"Heading {_i}"
    ALIASES[f"heading{_i}"] = f"Heading {_i}"
ALIASES.update({
    "обычный": "Normal",
    "сетка таблицы": "Table Grid",
})

def norm(name):
    return " ".join(name.split()).casefold()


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
                print(f"  [ОК] Файл закрыт в Word: {os.path.basename(filepath)}")
                return True
        print(f"  [!] Файл занят другим процессом. Закройте его вручную.")
        return False
    except ImportError:
        print(f"  [!] Файл '{os.path.basename(filepath)}' открыт в Word.")
        print(f"      Установите pywin32 (py -3.13 -m pip install pywin32),")
        print(f"      чтобы скрипт закрывал его автоматически.")
        return False
    except Exception as e:
        print(f"  [!] Не удалось закрыть файл через Word: {e}")
        return False


class DocxGenerator:
    def __init__(self, md_path, template_path=None):
        self.md_path = md_path
        self.base_dir = os.path.dirname(os.path.abspath(md_path))

        if template_path and os.path.exists(template_path):
            self.doc = Document(template_path)
            self.clear_document()
        else:
            self.doc = Document()

        self._style_index = {}
        # После создания self._style_index добавьте:
        if "ДопЗаголовок 1" not in self._style_index:
            # Стиль будет создан при настройке стилей, добавляем его в индекс
            pass  # Он добавится автоматически после выполнения блока стилей
        for s in self.doc.styles:
            self._style_index.setdefault(norm(s.name), s)
            self._style_index.setdefault(norm(s.style_id), s)
        self._warned = set()
        self.bookmark_id = 1

        # ДИАГНОСТИКА: выводим все стили
        print("\n=== ДОСТУПНЫЕ СТИЛИ В ДОКУМЕНТЕ ===")
        for s in self.doc.styles:
            if s.type == WD_STYLE_TYPE.PARAGRAPH:
                print(f"  name='{s.name}' | style_id='{s.style_id}'")
        print("===================================\n")

        settings = self.doc.settings.element
        upd = settings.find(qn("w:updateFields"))
        if upd is None:
            upd = OxmlElement("w:updateFields")
            settings.append(upd)
        upd.set(qn("w:val"), "true")

    def clear_document(self):
        body = self.doc.element.body
        for child in list(body):
            if child.tag in (qn("w:p"), qn("w:tbl")):
                body.remove(child)

    def _find_style(self, name):
        s = self._style_index.get(norm(name))
        if s is not None: return s
        alias = ALIASES.get(norm(name))
        return self._style_index.get(norm(alias)) if alias else None

    def _warn(self, name):
        if name not in self._warned:
            self._warned.add(name)
            print(f"!!! Стиль '{name}' не найден. Применяется 'Normal'.")

    def apply_style(self, paragraph, name):
        s = self._find_style(name)
        if s is None:
            self._warn(name)
            s = self._find_style(STYLE_NORMAL)
        if s is not None:
            paragraph.style = s

    def _create_bullet_style(self):
        """Создаёт стиль маркированного списка с маркером — (длинное тире)."""
        # Проверяем через norm, что стиль уже есть
        existing = self._find_style(CUSTOM_BULLET_STYLE)
        if existing:
            return existing
        
        # Создаём новый стиль
        style = self.doc.styles.add_style(CUSTOM_BULLET_STYLE, WD_STYLE_TYPE.PARAGRAPH)
        style.base_style = self.doc.styles[STYLE_NORMAL]
        
        # Настраиваем отступы
        style.paragraph_format.left_indent = Cm(1.25)
        style.paragraph_format.first_line_indent = Cm(-0.63)
        
        # Добавляем в индекс
        self._style_index[norm(CUSTOM_BULLET_STYLE)] = style
        
        return style

    def _create_number_style(self):
        """Создаёт стиль нумерованного списка."""
        existing = self._find_style(CUSTOM_NUMBER_STYLE)
        if existing:
            return existing
        
        style = self.doc.styles.add_style(CUSTOM_NUMBER_STYLE, WD_STYLE_TYPE.PARAGRAPH)
        style.base_style = self.doc.styles[STYLE_NORMAL]
        
        style.paragraph_format.left_indent = Cm(1.25)
        style.paragraph_format.first_line_indent = Cm(-0.63)
        
        self._style_index[norm(CUSTOM_NUMBER_STYLE)] = style
        
        return style

    def _get_list_style(self, is_ordered):
        """Обращение к встроенным стилям по name (с пробелом)."""
        style_name = "List Number" if is_ordered else "List Bullet"
        return self.doc.styles[style_name], False
        
        # Потом русское name
        ru_name = "Нумерованный список" if is_ordered else "Список маркеров"
        s = self._style_index.get(norm(ru_name))
        if s is not None:
            return s, False
        
        # Потом английское с пробелом
        en_name = "List Number" if is_ordered else "List Bullet"
        s = self._style_index.get(norm(en_name))
        if s is not None:
            return s, False
        
        # Фолбэк
        if is_ordered:
            return self._create_number_style(), True
        else:
            return self._create_bullet_style(), True

    def _caption(self, style_name, label, seq_name, text):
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

    def render_table(self, token):
        # Собираем строки как списки AST-ячеек (с детьми), а не как строки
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

        cols = max(len(r) for r in rows)
        for r in rows:
            r += [None] * (cols - len(r))

        table = self.doc.add_table(rows=len(rows), cols=cols)
        s = self._find_style(STYLE_TABLE)
        if s is not None:
            table.style = s

        for i, row_cells in enumerate(rows):
            for j, cell_ast in enumerate(row_cells):
                try:
                    cell = table.cell(i, j)
                    is_empty = self._cell_is_empty(cell_ast)

                    # Merge пустых ячеек с предыдущей (как было)
                    if is_empty and j > 0 and not self._cell_is_empty(row_cells[j - 1]):
                        cell.merge(table.cell(i, j - 1))
                        continue

                    # Очищаем дефолтный параграф ячейки
                    for p in list(cell.paragraphs):
                        p_element = p._element
                        p_element.getparent().remove(p_element)

                    # Создаём новый параграф и рендерим инлайн-разметку
                    p = cell.add_paragraph()
                    if cell_ast is not None and "children" in cell_ast:
                        self.render_inline(cell_ast["children"], p)
                except Exception as e:
                    print(f"!!! Ячейка {i},{j}: {e}")

    def _cell_is_empty(self, cell_ast):
        """Проверяет, пуста ли ячейка (для логики merge)."""
        if cell_ast is None:
            return True
        children = cell_ast.get("children", [])
        if not children:
            return not (cell_ast.get("text") or cell_ast.get("raw") or "").strip()
        return not self.get_text(children).strip()
        def _cell_text(self, cell):
            if "children" in cell:
                return self.get_text(cell["children"])
            return cell.get("text", cell.get("raw", ""))

    def render_block(self, token):
        t = token["type"]
        print(f"BLOCK: {token['type']}")
        if t == "paragraph":
            content = self.get_text(token.get("children", []))
            # ДИАГНОСТИКА: показываем текст абзаца, чтобы найти спрятанные списки
            if "-" in content[:10] or any(c.isdigit() for c in content[:5]):
                print(f"!!! ПОДОЗРИТЕЛЬНЫЙ АБЗАЦ: {content[:80]}")
            if content.startswith(("Таблица: ", "Table: ")):
                text = re.sub(r"^(Таблица: |Table: )", "", content)
                m = re.search(r"\{#([\w-]+)\}", text)
                label = m.group(1) if m else f"tbl-{self.bookmark_id}"
                text = text.replace(m.group(0), "").strip() if m else text
                self.render_table_caption(text, label)
                return
            p = self.doc.add_paragraph()
            self.render_inline(token.get("children", []), p)
        


        elif t == "heading":
            level = token["attrs"]["level"]
            p = self.doc.add_paragraph()
            # Обращение по name (с пробелом)
            p.style = self.doc.styles[f"Heading {level}"]
            self.render_inline(token.get("children", []), p)

        elif t == "list":
            self.render_list(token, counter=[1])
        elif t == "table":
            self.render_table(token)

        print(f"END RENDER: paragraphs count = {len(self.doc.paragraphs)}")    

    def render_list(self, token, counter=None):
        """Рендер списков через чистый XML (без COM, не ломает заголовки)."""
        from docx.oxml.ns import qn, nsdecls
        from docx.oxml import parse_xml
        
        if counter is None:
            counter = [1]

        is_ordered = token["attrs"].get("ordered", False)
        # Используем наши новые ID: 200 для тире, 201 для цифр
        num_id = "201" if is_ordered else "200"
        style = self.doc.styles["Normal"]
        
        items_count = 0
        for item in token.get("children", []):
            for block in item.get("children", []):
                if block["type"] == "paragraph":
                    p = self.doc.add_paragraph()
                    p.style = style
                    
                    # Явно задаем нумерацию на уровне абзаца
                    pPr = p._p.get_or_add_pPr()
                    # Удаляем старую привязку, если она вдруг есть
                    for old in pPr.findall(qn('w:numPr')):
                        pPr.remove(old)
                    
                    # Вставляем корректный numPr
                    numPr = parse_xml(
                        f'<w:numPr {nsdecls("w")}>'
                        f'  <w:ilvl w:val="0"/>'
                        f'  <w:numId w:val="{num_id}"/>'
                        f'</w:numPr>'
                    )
                    pPr.append(numPr)
                    
                    # Сброс прямого форматирования (чтобы сработала жирность заголовков и шрифт)
                    for run in p.runs:
                        run.bold = None
                        run.italic = None
                        run.font.name = None
                        run.font.size = None
                    
                    self.render_inline(block.get("children", []), p)
                    items_count += 1
                    
                elif block["type"] == "list":
                    self.render_list(block, counter=counter)

        print(f"  [ОК] Список ({'нумерованный' if is_ordered else 'маркированный'}), элементов: {items_count}")

    def _postprocess(self):
        """Применяет стили, сбрасывает форматирование и убирает нумерацию у ДопЗаголовка."""
        from docx.oxml.ns import qn
        
        print(f"\n=== ПОСТОБРАБОТКА: абзацев {len(self.doc.paragraphs)} ===")
        
        SPECIAL = {"введение", "заключение", "список использованных источников"}
        applied = {}
        
        for p in self.doc.paragraphs:
            current_style = p.style.name if p.style else None
            if current_style not in ["Heading 1", "Heading 2", "Heading 3"]:
                continue
            
            text = p.text.strip().lower()
            new_style_name = "ДопЗаголовок 1" if text in SPECIAL else current_style
            
            # 1. Применяем стиль
            p.style = self.doc.styles[new_style_name]
            applied[new_style_name] = applied.get(new_style_name, 0) + 1
            
            # 2. Сбрасываем прямое форматирование (чтобы текст стал жирным по стилю)
            for run in p.runs:
                run.bold = None
                run.italic = None
                run.underline = None
                run.font.name = None
                run.font.size = None

            # 3. ЖЕСТКО ОТРУБАЕМ НУМЕРАЦИЮ ДЛЯ ДОПЗАГОЛОВКА
            if new_style_name == "ДопЗаголовок 1":
                from docx.oxml import OxmlElement
                
                pPr = p._p.get_or_add_pPr()
                
                # Удаляем старый numPr, если есть
                old_numPr = pPr.find(qn('w:numPr'))
                if old_numPr is not None:
                    pPr.remove(old_numPr)
                
                # Создаем явный "без нумерации" (numId="0")
                new_numPr = OxmlElement('w:numPr')
                new_numId = OxmlElement('w:numId')
                new_numId.set(qn('w:val'), '0')
                new_numPr.append(new_numId)
                
                pPr.append(new_numPr)

        print(f"Применено стилей: {applied}")
        print(f"=== КОНЕЦ ПОСТОБРАБОТКИ ===\n")

    def render(self, md_text):
        # 1. Вытаскиваем и выполняем Python-блоки
        md_text, py_blocks = py_extract(md_text)
        if py_blocks:
            print(f"\nНайдено Python-блоков: {len(py_blocks)}")
            sandbox = make_sandbox(self.doc, self)
            errors = run_blocks(py_blocks, sandbox)
            if errors:
                print(f"!!! Ошибок в Python-блоках: {errors}")

        md_text = md_text.replace("—»", "→").replace("-->", "→").replace("->", "→")
        
        # 1. Сначала меняем все виды тире и буллетов на стандартный дефис
        md_text = re.sub(r'^([ \t]*)(?:[-–—•·*])([ \t]+)', r'\1- \2', md_text, flags=re.MULTILINE)
        
        # 2. Потом гарантируем пустую строку ПЕРЕД списком (иначе mistune его склеит с текстом)
        md_text = re.sub(r'([^\n])\n([ \t]*(?:-\s|\d+\.\s))', r'\1\n\n\2', md_text)

        md = mistune.create_markdown(renderer=None, plugins=["table", "strikethrough"])
        tokens = list(md(md_text))
        
        # === ДИАГНОСТИКА: ЧТО ВИДИТ MISTUNE ===
        list_tokens = [t for t in tokens if t['type'] == 'list']
        print(f"\n=== ДИАГНОСТИКА СПИСКОВ ===")
        print(f"Mistune нашел списков: {len(list_tokens)}")
        for i, t in enumerate(list_tokens):
            print(f"  Список {i+1}: ordered={t['attrs'].get('ordered')}")
        print(f"===========================\n")
        # ====================================




        list_count = sum(1 for t in tokens if t["type"] == "list")
        print(f"\nНайдено списков в тексте: {list_count}")

        for token in tokens:
            self.render_block(token)

        # === ПОСТОБРАБОТКА ЗАГОЛОВКОВ ===
        self._postprocess()
        # =================================

        out = os.path.splitext(self.md_path)[0] + ".docx"

        if not close_word_file(out):
            print("  [!] Сохранение невозможно. Повторите после закрытия файла.")
            sys.exit(1)

        self.doc.save(out)
        print(f"Успешно сохранено: {out}")
        
        try:
            os.startfile(out)
            print(f"  [ОК] Файл открыт: {os.path.basename(out)}")
        except Exception as e:
            print(f"  [!] Не удалось открыть файл: {e}")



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




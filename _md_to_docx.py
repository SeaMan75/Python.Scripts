import sys
import os
import re
import mistune
from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.shared import OxmlElement
from docx.oxml.ns import qn

def add_word_field(paragraph, instr_text):
    """Вставляет нативное поле Word (SEQ, REF и т.д.)"""
    run = paragraph.add_run()
    
    # Начало поля
    fld_begin = OxmlElement('w:fldChar')
    fld_begin.set(qn('w:fldCharType'), 'begin')
    run._r.append(fld_begin)
    
    # Команда поля
    instr = OxmlElement('w:instrText')
    instr.set(qn('xml:space'), 'preserve')
    instr.text = instr_text
    run._r.append(instr)
    
    # Конец поля
    fld_end = OxmlElement('w:fldChar')
    fld_end.set(qn('w:fldCharType'), 'end')
    run._r.append(fld_end)

class DocxGenerator:
    def __init__(self, md_path, template_path=None):
        self.md_path = md_path
        self.base_dir = os.path.dirname(os.path.abspath(md_path))
        
        # Загружаем шаблон, если есть, иначе пустой документ
        if template_path and os.path.exists(template_path):
            self.doc = Document(template_path)
        else:
            self.doc = Document()
            
        self.bookmark_id = 1
        
        # Заставляем Word обновлять поля при открытии
        settings = self.doc.settings.element
        update_fields = OxmlElement('w:updateFields')
        update_fields.set(qn('w:val'), 'true')
        settings.append(update_fields)

    def resolve_path(self, src):
        if os.path.isabs(src):
            return src
        return os.path.join(self.base_dir, src)

    def render_inline(self, children, paragraph, bold=False, italic=False):
        for child in children:
            if child['type'] == 'text':
                text = child['raw']
                # Ищем ссылки вида @fig-id
                parts = re.split(r'(@[a-zA-Z0-9_-]+)', text)
                for part in parts:
                    if part.startswith('@'):
                        label_id = part[1:]
                        # Вставляем поле REF (ссылка на закладку)
                        add_word_field(paragraph, f'REF {label_id} \\h')
                    else:
                        run = paragraph.add_run(part)
                        run.bold = bold
                        run.italic = italic
                        
            elif child['type'] == 'strong':
                self.render_inline(child['children'], paragraph, bold=True, italic=italic)
                
            elif child['type'] == 'emphasis':
                self.render_inline(child['children'], paragraph, bold=bold, italic=True)
                
            elif child['type'] == 'codespan':
                run = paragraph.add_run(child['raw'])
                run.font.name = 'Courier New'
                
            elif child['type'] == 'image':
                self.render_image(child, paragraph)

    def render_image(self, child, paragraph):
        src = self.resolve_path(child['attrs']['url'])
        
        # Получаем текст подписи (может содержать {#fig-id})
        caption_text = ''
        if child['children'] and child['children'][0]['type'] == 'text':
            caption_text = child['children'][0]['raw']
            
        # Ищем метку {#fig-id}
        match = re.search(r'\{#([a-zA-Z0-9_-]+)\}', caption_text)
        
        # Вставляем картинку
        run = paragraph.add_run()
        run.add_picture(src, width=Inches(4))
        
        if match:
            label_id = match.group(1)
            clean_caption = caption_text.replace(match.group(0), '').strip()
            
            # Создаем абзац для подписи
            cap_p = self.doc.add_paragraph()
            cap_p.style = 'Caption'
            cap_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            cap_p.add_run('Рисунок ')
            
            # Начинаем закладку (чтобы на нее можно было сослаться)
            bm_start = OxmlElement('w:bookmarkStart')
            bm_start.set(qn('w:id'), str(self.bookmark_id))
            bm_start.set(qn('w:name'), label_id)
            cap_p._p.append(bm_start)
            
            # Вставляем поле нумерации SEQ
            add_word_field(cap_p, 'SEQ Рисунок \\* ARABIC')
            
            # Закрываем закладку
            bm_end = OxmlElement('w:bookmarkEnd')
            bm_end.set(qn('w:id'), str(self.bookmark_id))
            cap_p._p.append(bm_end)
            
            self.bookmark_id += 1
            
            cap_p.add_run(f'. {clean_caption}')

    def render_block(self, token):
        if token['type'] == 'paragraph':
            # Если абзац состоит только из картинки, центрируем его
            if len(token['children']) == 1 and token['children'][0]['type'] == 'image':
                p = self.doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                self.render_inline(token['children'], p)
            else:
                p = self.doc.add_paragraph()
                self.render_inline(token['children'], p)
                
        elif token['type'] == 'heading':
            level = token['attrs']['level']
            p = self.doc.add_heading('', level=level)
            self.render_inline(token['children'], p)
            
        elif token['type'] == 'list':
            style = 'List Number' if token['attrs']['ordered'] else 'List Bullet'
            for item in token['children']:
                p = self.doc.add_paragraph(style=style)
                self.render_inline(item['children'], p)
                
        elif token['type'] == 'table':
            rows_data = []
            for child in token['children']:
                for row in child['children']:
                    row_data = []
                    for cell in row['children']:
                        cell_text = ''
                        for c_child in cell['children']:
                            if c_child['type'] == 'text':
                                cell_text += c_child['raw']
                        row_data.append(cell_text)
                    rows_data.append(row_data)
            
            if rows_data:
                table = self.doc.add_table(rows=len(rows_data), cols=len(rows_data[0]))
                table.style = 'Table Grid'
                for i, row_data in enumerate(rows_data):
                    for j, cell_text in enumerate(row_data):
                        table.cell(i, j).text = cell_text

    def render(self, md_text):
        # Парсим Markdown в AST (Abstract Syntax Tree)
        md = mistune.create_markdown(renderer=None)
        ast = md(md_text)
        
        for token in ast:
            self.render_block(token)
            
        out_path = os.path.splitext(self.md_path)[0] + '.docx'
        self.doc.save(out_path)
        print(f"Успешно сохранено: {out_path}")

if __name__ == '__main__':
    if len(sys.argv) > 1:
        input_file = sys.argv[1]
        
        # Ищем шаблон рядом с файлом
        template = os.path.join(os.path.dirname(input_file), 'template.docx')
        if not os.path.exists(template):
            template = None
            
        with open(input_file, 'r', encoding='utf-8') as f:
            text = f.read()
            
        gen = DocxGenerator(input_file, template)
        gen.render(text)
    else:
        print("Использование: py -3.13 md_to_docx.py input.md")
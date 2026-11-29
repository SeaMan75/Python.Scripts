### 📄 **Script Description: `insert_images.py`**

This Python script automatically inserts images into an **active Microsoft Word document** by replacing specially formatted placeholders (e.g., `#0001`, `#0002`, etc.) with:

- The corresponding image file (from a specified folder),
- A **centered, auto-numbered caption** below the image (e.g., *Figure 1 — Main Window*),
- Proper paragraph formatting: **centered alignment**, **no first-line indent**, and **single line spacing**.

The caption text is extracted from the **filename** using the pattern:  
`#0001_Description.png` → caption becomes **"Figure 1 — Description"**.

The script uses **Word’s built-in `SEQ` (Sequence) fields** for numbering, enabling **cross-references** via Word’s *References → Cross-reference* feature.

> ✅ Ideal for technical documentation, reports, or any document requiring consistent, automated image insertion with professional captions.

---

### 📦 **Required Package**

- **`pywin32`** — provides Python access to Windows COM APIs, allowing automation of Microsoft Office applications.

---

### ⚙️ **Installation Instructions**

1. **Ensure Python is installed** (3.6 or newer; check with `python --version`).

2. **Install the required package** via pip:
   ```bash
   pip install pywin32
   ```

3. **(Optional but recommended)** After installing `pywin32`, run this command in an **elevated CMD/PowerShell** to register COM objects:
   ```cmd
   python Scripts/pywin32_postinstall.py -install
   ```
   *(This step is usually unnecessary on modern systems but may help if Word automation fails.)*

---

### ▶️ **How to Use**

1. Open a Word document containing placeholders like `#0001`, `#0002`, etc.
2. Place your images in the folder specified by `IMG_FOLDER` (e.g., `F:\`), named like:  
   `#0001_Main Window.png`, `#0002_Settings Dialog.jpg`, etc.
3. Run the script:
   ```bash
   python insert_images.py
   ```
4. The script will:
   - Replace each `#0001` with the matching image,
   - Add a formatted, auto-numbered caption below,
   - Preserve Word’s native caption system for cross-referencing.

> 💡 After running, press **Ctrl+A → F9** in Word to update all fields if numbers don’t appear immediately.

md-to-docx class diagram
```mermaid
classDiagram
    class DocxGenerator {
        -md_path : str
        -base_dir : str
        -doc : Document
        -bookmark_id : int
        -pending_label : str
        -table_caption_pending : tuple
        -table_counter : int
        +render(md_text)
        +render_block(token)
        +render_inline(children, p, bold, italic, underline)
        +render_image(child)
        +render_table(token)
        +render_list(token, num_id)
        +render_figure_caption(text, label_id)
        +render_table_caption(text, label_id)
        +apply_style(p, name)
        +get_text(children) str
        -_render_text(text, p, b, i, u)
        -_render_text_with_links(text, p, b, i, u)
        -_caption(style, label, seq, text, center, sb, sa)
        -_cell_is_empty(ast) bool
        -_make_num_instance(abstract_id) int
    }

    class TemplateBuilder {
        <<модульная функция>>
        +create_template_in_memory() BytesIO
        -force_font(style, font, size, bold, color)
    }

    class OoxmlUtils {
        <<модульные функции>>
        +add_word_field(p, instr)
        +close_word_file(path) bool
    }

    class Config {
        <<константы модуля>>
        +STYLE_IMAGE : str
        +STYLE_FIGURE_CAPTION : str
        +STYLE_TABLE_CAPTION : str
        +STYLE_TABLE : str
        +SEQ_FIGURE : str
        +SEQ_TABLE : str
        +IMAGE_WIDTH_CM : int
    }

    class PyBlock {
        <<внешний модуль, опционально>>
        +extract(md) tuple
        +make_sandbox(doc, gen) dict
        +run_blocks(blocks, sandbox)
    }

    class Mistune {
        <<библиотека>>
        +create_markdown(renderer, plugins) Markdown
    }

    class PythonDocx {
        <<библиотека>>
        +Document
        +Paragraph
        +Styles
        +OxmlElement
    }

    DocxGenerator --> Config : имена стилей
    DocxGenerator --> TemplateBuilder : TEMPLATE_STREAM
    DocxGenerator --> OoxmlUtils : поля REF/SEQ, закрытие файла
    DocxGenerator ..> PyBlock : extract / make_sandbox / run_blocks
    DocxGenerator --> Mistune : AST-токены
    DocxGenerator --> PythonDocx : построение документа
```


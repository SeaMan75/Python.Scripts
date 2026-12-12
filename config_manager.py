# -*- coding: utf-8 -*-
import os
import copy
import yaml

DEFAULT_CONFIG_YAML = """# ============================================================
# КОНФИГУРАЦИЯ ГЕНЕРАТОРА MD_TO_DOCX (ГОСТ 7.32-2017)
# ============================================================

page:
  margin_top_cm: 2.0
  margin_bottom_cm: 2.0
  margin_left_cm: 3.0
  margin_right_cm: 1.0
  footer_font_size: 14

font:
  main_name: "Times New Roman"
  code_name: "Courier New"
  color_hex: "000000"
  main_size: 14
  table_size: 12
  small_size: 10

paragraph:
  line_spacing: 1.5
  first_line_indent_cm: 1.25
  space_before_pt: 0
  space_after_pt: 0

headings:
  h1_after: 28
  h2_before: 14
  h2_after: 14
  h3_before: 14
  h3_after: 14
  toc_title: "ОГЛАВЛЕНИЕ"   # можно поменять на "СОДЕРЖАНИЕ"
  h1_after: 28

  # Спецзаголовки 1-го уровня, входящие в оглавление (ДопЗаголовок 1)
  toc_special:
    - "введение"
    - "заключение"
    - "список использованных источников"
    - "список литературы"
  # Спецзаголовки 1-го уровня БЕЗ попадания в оглавление
  no_toc_special:
    - "реферат"
    - "essay"

objects:
  image_width_cm: 14.0
  image_space_before_pt: 14
  caption_space_pt: 14
  seq_figure: "Рисунок"
  seq_table: "Таблица"
  seq_formula: "Formula"
  formula_widths_cm: [1.5, 12.0, 2.5]

styles:
  normal: "Normal"
  table: "Table Grid"
  image: "Картинка"
  figure_caption: "Подпись картинки"
  table_caption: "Название таблицы"
  dop_heading: "ДопЗаголовок 1"
  no_toc_heading: "Заголовок без оглавления"

paths:
  mml2omml_candidates:
    - 'C:\\Program Files\\Microsoft Office\\root\\Office16\\MML2OMML.XSL'
    - 'C:\\Program Files (x86)\\Microsoft Office\\root\\Office16\\MML2OMML.XSL'
    - 'C:\\Program Files\\Microsoft Office\\Office16\\MML2OMML.XSL'
    - 'C:\\Program Files\\Microsoft Office\\Office15\\MML2OMML.XSL'
"""

DEFAULT_CONFIG = yaml.safe_load(DEFAULT_CONFIG_YAML)


def _deep_merge(base, override):
    """Рекурсивно объединяет пользовательский конфиг с дефолтным."""
    result = copy.deepcopy(base)
    if not isinstance(override, dict):
        return result
    for k, v in override.items():
        if k in result and isinstance(result[k], dict) and isinstance(v, dict):
            result[k] = _deep_merge(result[k], v)
        else:
            result[k] = v
    return result


def get_config_path(script_dir=None):
    base_dir = script_dir or os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_dir, "config.yaml")


def init_config(script_dir=None, overwrite=False):
    """Создаёт файл config.yaml с комментариями."""
    cfg_path = get_config_path(script_dir)
    if os.path.exists(cfg_path) and not overwrite:
        print(f"Config already exists: {cfg_path}")
        return cfg_path
    with open(cfg_path, "w", encoding="utf-8") as f:
        f.write(DEFAULT_CONFIG_YAML.strip() + "\n")
    print(f"Created config: {cfg_path}")
    return cfg_path


def load_config(script_dir=None):
    """Загружает config.yaml (при отсутствии создаёт его автоматически)."""
    cfg_path = get_config_path(script_dir)
    if not os.path.exists(cfg_path):
        init_config(script_dir)
        return copy.deepcopy(DEFAULT_CONFIG)
    try:
        with open(cfg_path, "r", encoding="utf-8-sig") as f:
            user_cfg = yaml.safe_load(f) or {}
        return _deep_merge(DEFAULT_CONFIG, user_cfg)
    except Exception as e:
        print(f"  [!] Config read error ({e}), using defaults.")
        return copy.deepcopy(DEFAULT_CONFIG)

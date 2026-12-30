"""Built-in document presets for md2docx generic mode.

Presets bundle sensible defaults for common non-thesis documents so users can
convert any Markdown file or folder with a single flag (``--preset``), while
still allowing per-document overrides in ``doc.toml`` or CLI flags.
"""

PRESETS: dict[str, dict] = {
    'article': {
        'mode': 'generic',
        'font_east_asia': '微软雅黑',
        'font_ascii': 'Calibri',
        'font_code': 'Consolas',
        'heading_font_east_asia': '微软雅黑',
        'heading_font_ascii': 'Calibri',
        'heading_color': '1F2937',
        'accent_color': '2563EB',
        'font_size': 21,               # 五号 (10.5pt)
        'line_spacing': 312,           # 1.3x
        'first_line_indent': 0,        # 现代文章/笔记不缩进,用段间距区分
        'para_spacing_after': 120,     # 段后 6pt
        'heading_numbering': False,
        'caption_numbering': 'none',   # none | global | chapter
        'table_style': 'three_line',   # three_line | grid
        'table_font_size': 19,         # 9.5pt
        'cover': False,
        'title_block': True,
        'toc': False,
        'chapter_page_break': False,
        'page_numbers': True,
        'header_text': '',
        'punct_normalize': True,
        'cite_superscript': False,
        'code_highlight': True,
        'do_not_compress_pictures': True,
        'margin_top_twips': 1440,      # 2.54cm
        'margin_bottom_twips': 1440,
        'margin_left_twips': 1440,
        'margin_right_twips': 1440,
        'max_figure_width_inch': 6.0,
        'max_figure_height_inch': 8.0,
    },
    'tech-doc': {
        'mode': 'generic',
        'font_east_asia': '微软雅黑',
        'font_ascii': 'Calibri',
        'font_code': 'Consolas',
        'heading_font_east_asia': '微软雅黑',
        'heading_font_ascii': 'Calibri',
        'heading_color': '1E3A5F',
        'accent_color': '2563EB',
        'font_size': 21,               # 10.5pt
        'line_spacing': 300,           # 1.25x
        'first_line_indent': 0,
        'para_spacing_after': 100,     # 段后 5pt
        'heading_numbering': True,     # 1 / 1.1 / 1.1.1
        'caption_numbering': 'global', # 图 1 / 表 1
        'table_style': 'grid',         # 浅色网格 + 表头底纹,适合接口/字段表
        'table_font_size': 18,         # 9pt
        'cover': False,
        'title_block': True,
        'toc': False,
        'chapter_page_break': False,
        'page_numbers': True,
        'header_text': '',
        'punct_normalize': False,      # 技术/接口文档默认保留原始英文标点
        'cite_superscript': False,
        'code_highlight': True,
        'do_not_compress_pictures': True,
        'margin_top_twips': 1360,      # 2.4cm
        'margin_bottom_twips': 1360,
        'margin_left_twips': 1360,
        'margin_right_twips': 1360,
        'max_figure_width_inch': 6.2,
        'max_figure_height_inch': 8.0,
    },
    'report': {
        'mode': 'generic',
        'font_east_asia': '宋体',
        'font_ascii': 'Times New Roman',
        'font_code': 'Consolas',
        'heading_font_east_asia': '黑体',
        'heading_font_ascii': 'Arial',
        'heading_color': '111827',
        'accent_color': '1D4ED8',
        'font_size': 24,               # 小四 (12pt)
        'line_spacing': 300,           # 1.25x
        'first_line_indent': 480,      # 首行缩进 2 字符
        'para_spacing_after': 0,
        'heading_numbering': True,
        'caption_numbering': 'global', # 图 1 / 表 1
        'table_style': 'three_line',
        'table_font_size': 21,         # 五号 (10.5pt)
        'cover': True,
        'title_block': False,
        'toc': True,
        'chapter_page_break': False,
        'page_numbers': True,
        'header_text': '',
        'punct_normalize': True,
        'cite_superscript': True,
        'code_highlight': True,
        'do_not_compress_pictures': True,
        'margin_top_twips': 1440,
        'margin_bottom_twips': 1440,
        'margin_left_twips': 1474,     # 2.6cm
        'margin_right_twips': 1474,
        'max_figure_width_inch': 6.2,
        'max_figure_height_inch': 7.87,
    },
    'thesis': {
        'mode': 'sectioned',
    },
}


def get_preset(name: str) -> dict:
    if name not in PRESETS:
        avail = ', '.join(sorted(PRESETS))
        raise ValueError(f'未知预设 {name!r}，可选值：{avail}')
    return dict(PRESETS[name])

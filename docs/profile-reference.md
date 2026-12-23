# 模板档案（profile）参考

档案是一个 TOML 文件，描述“一份目标模板”的全部结构性常量。md2docx 的代码
不含任何具体模板的常量——换模板 = 换一份档案。

## 字段速查

```toml
[meta]
name = "模板标识"

[styles]
heading = { h1 = "2", h2 = "3", h3 = "4", h4 = "5" }  # 各级标题段落样式 ID
refs = "42"            # 引用条目段落样式
caption = "43"         # 题注段落样式
toc_title = "49"       # 目录标题段落样式
toc_entries = ["22", "25", "16"]   # 目录条目段落样式(1-3 级)
table = "28"           # 表格样式
formula = "44"         # 公式段落样式

[landmarks]
# 各节的准确标题文本(用于定位;含空格的按原样写)
abstract = "摘  要"
toc_title = "目录"
ch1 = "绪论"           # 第一个正文一级标题
thanks = "致  谢"
refs = "参考文献"
appendix = "附  录"
achievement = "成果清单"
annex_prefix = "附件"  # 末尾附件说明段的前缀

[rels]
chapter_header = "rId23"   # 正文节页眉(显示当前一级标题)
body_header = "rId17"      # 通用正文页眉
annex_header = "rId29"     # 附件节页眉

[layout]
content_width_twips = 8959   # 版心宽
table_width_twips = 8738     # 全宽表格总宽
table_font_half_points = 21  # 表格字体(半磅)
row_min_height_twips = 358   # 表格最小行高
max_figure_width_inch = 5.8  # 图片最大宽度(英寸)
assumed_dpi = 96             # 图片像素→尺寸的假定 DPI

[cover]
subtitle_markers = ["标记一", "标记二"]  # 封面副标题行的识别标记(段落须同时包含)
title_size = 36             # 封面标题字号(半磅)
date_size = 32              # 封面日期字号(半磅)
font = "宋体"               # 封面字体

[sections]
template_total_sects = 14   # 模板的 sectPr 总数
template_para_sects = 13    # 模板的段落级 sectPr 数
base_doc_sects = 8          # 成稿 sectPr 总数 = base + 内容分篇数
optional_delete = ["appendix", "achv"]  # 空节即删的地标键

[[back_sections]]
key = "thanks"              # 地标键(须在 [landmarks] 中存在)
file = "thanks.md"          # 对应的可选 Markdown 文件
```

## 如何测量这些值

1. 用 Word 打开模板，另存为“Word XML 文档”或直接解压 docx；
2. 在 `word/document.xml` 里搜索各节标题文字，读出所在段的 `<w:pStyle w:val="…">`；
3. 数一下 `<w:sectPr` 的个数（`template_total_sects`），其中位于 `<w:p><w:pPr>` 内的
   是段落级（`template_para_sects`）；
4. 在 `word/_rels/document.xml.rels` 里按页眉文字找到对应的 `rIdN`；
5. 版心宽 = 页宽 − 左右边距（twips = 厘米 × 567）；
6. 目录条目样式：在模板自带的目录里查看每个级别条目的段落样式。

## 注意

- 档案里只放“模板结构常量”，不要把与内容相关的文字写进来；
  与内容相关的设置（输出名、封面字段、标签行）放在文档目录的 `doc.toml`。
- 改动档案后重跑一遍流水线即可，无需改任何代码。

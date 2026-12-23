# 文档目录的 Markdown 书写约定

md2docx 的构建器（build）按下面的约定读取文档目录里的 Markdown。
所有约定都只描述“结构”，样式一律来自模板与档案（profile）。

## 文件布局

```
mydoc/
├── doc.toml      # 可选:文档级配置(输出名/封面字段/标签行…)
├── meta.md       # 元数据行 + 前置节正文(如概述、要点)
├── ch01.md ...   # 分篇内容文件,按文件名自然顺序合并;# 为一级标题
├── refs.md       # 引用条目,一行一条,条目内不要换行
├── figures/      # Markdown 引用的图片
└── thanks.md     # 可选:后置节正文(是否启用由档案 back_sections 决定)
```

## 标题

```markdown
# 一级标题(章节)
## 二级标题
### 三级标题
#### 四级标题
```

编号由模板的 numbering 自动渲染，Markdown 里**不要**手写编号。

## 表格

GFM 管道表；表题注写在表格紧邻的上一行，以 `表: ` 开头：

```markdown
表: 配置项一览

| 名称 | 说明 |
| --- | --- |
| alpha | 示例 |
```

列宽由 polish 阶段按内容自动分配（三线表样式由模板/档案决定）。

## 图

```markdown
![图题注文字](figures/sample.png)
```

题注编号自动生成；图片超过版心宽时按比例缩小。缺图时会插入明显的
“图待补”占位框并输出警告，补图后重跑即可。

## 公式

独立成段的 `$$ LaTeX $$`。支持的子集：关系符（=、<、>、\leq、\geq、\neq、
\approx）、四则运算（+、-、\times、\cdot、\pm）、\frac、上下标、希腊字母、
\sqrt、\sum、\text、\left/\right。超出子集会以文本占位并输出警告。

## 其它

- `**加粗**`；`[1]`、`[2-3]`、`[1,2]` 自动转为上标引用（polish 按首次引用顺序重排编号）
- `- ` 列表项；围栏代码块（等宽字体、无首行缩进）
- `<!-- HTML 注释 -->` 在构建时被忽略，可用来给图/表留源文件备注

## meta.md

元数据行（`key: value`）供封面与前置节使用，常用键：`title`、`title_lines`
（竖线分行的封面标题）、`major`、`student`、`student_id`、`advisor`、`date`、
`keywords`、`paper_type`。第一个 `#` 标题之后的段落作为前置节正文。

## doc.toml 常用键

| 键 | 说明 | 默认 |
| --- | --- | --- |
| files | 分篇内容文件 glob | `ch*.md` |
| meta / refs / figures | 元数据、引用、图片的文件/目录名 | `meta.md` / `refs.md` / `figures` |
| template | 目标模板路径 | 必填（或用 `--template`） |
| profile | 模板档案（名称或路径） | `profile.toml` → 包内示例 |
| out_name / out_dir | 输出文件名 / 输出目录 | `document.docx` / `out` |
| subtitle | 封面副标题（替换档案标记行） | 空 |
| front_matter | 前置节标签行数组：label + key（+ preserve） | 关键词一行 |
| abstract_skip_prefixes | 摘要中需要丢弃的手写标签行前缀 | 空 |
| cover_title_marker | 封面标题占位文字 | 空 |
| cover_fields | 封面字段替换数组：find + from（meta 键） | 空 |
| cover_date_pattern | 封面日期段的定位正则 | 空 |

# md2docx

把一个目录的 Markdown 转换成符合模板规范的 Word 文档。

`md2docx` 将结构化的 Markdown 文件（分篇章节、表格、图、引用、公式）注入你提供的
`.docx` 模板，随后执行排版修正，使结果与模板一致：标题与题注样式、三线表及按内容
分配的列宽、页眉页脚与页码、引用条目重排、中文标点规范、目录域结构——最后通过
Microsoft Word 更新全部域与目录并导出 PDF。

## 流水线

```
md2docx convert   # 单文件或目录一步转成稿 DOCX(通用文章推荐,可选 --preset / --pdf)
md2docx build     # Markdown (+ 可选模板/预设) -> 草稿 DOCX
md2docx polish    # 草稿                      -> 排版合规 DOCX
md2docx finalize  # 成稿                      -> 更新域/目录 + 可选导出 PDF（Windows + Word）
md2docx check     # 最终 PDF                  -> 自动化抽查
md2docx all       # 按顺序执行流水线(默认仅产出 DOCX,加 --pdf 或设 export_pdf = true 同步导出 PDF)
```

## 快速开始

### 1. 通用模式（无需模板，或直接复用任意参考 `.docx`）

内置 `article`（个人笔记/博客，默认）、`tech-doc`（技术设计方案/接口文档）与 `report`（汇报报告，带封面与目录）三套预设，支持 YAML front-matter、行内代码（标点转换自动跳过）、代码块轻量语法着色、行内 `$LaTeX$` 与块级 `$$LaTeX$$` 公式、引用块、有序/嵌套列表、超链接与三线表/网格表：

```bash
md2docx convert examples/tech-spec.md --preset tech-doc          # 免模板生成技术方案
md2docx convert notes.md                                         # 默认 article 预设
md2docx convert report.md --preset report --pdf                  # 汇报报告(封面 + 目录 + PDF)
md2docx convert notes.md --reference-doc ./company-style.docx    # 继承任意参考模板样式/页眉页脚
```

### 2. 分节模板模式（毕业论文/国标报告等强模板文档）

准备一个文档目录：

```
mydoc/
├── doc.toml        # 可选:文档级设置(文件名、输出、封面字段)
├── meta.md         # 元数据(标题/作者/…)+ 前置节内容
├── ch01.md ...     # 内容文件,按自然顺序合并
├── refs.md         # 引用条目,一行一条
├── figures/        # Markdown 引用的图片
└── template.docx   # 也可以放在别处,用 --template 指向它
```

运行：

```bash
md2docx all --doc-dir ./mydoc --template ./template.docx --out-dir ./dist
```

最小示例见 `examples/sample-doc/`，Markdown 方言见 `docs/markdown-conventions.md`。

## 工作区

`workspace/` 下的文档目录**只在本地存在**，不会被 git 提交（见 `.gitignore`）。
每篇文档建一个子目录，放入 Markdown 源文件后运行流水线，生成的文件会落在
该子目录的 `out/` 下。

```bash
md2docx all --doc-dir workspace/my-doc --template /path/to/template.docx
```

## 模板档案

所有与模板相关的常量都在**档案（profile）**文件里（样式、节地标、页眉关系 ID、
页面几何…）。仓库自带结构示例 `profiles/example-numbered.toml`；为你自己的模板
编写档案即可，无需改代码（见 `docs/profile-reference.md`）。档案是纯 TOML。

## 平台说明

- `build`、`polish`、`check` 为纯 Python（仅标准库）。
- `finalize` 通过 COM 自动化 Microsoft Word，因此需要 **Windows + Word**。
  成品 DOCX 本来就要在 Word/WPS 中打开，域与目录的权威更新放在这一步。

## 开发

```bash
python -m unittest discover tests
```

排版规则经过两份真实长文档实战验证；回归测试对生成结果做逐字节对比。

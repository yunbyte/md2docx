# md2docx

Turn a folder of Markdown into a polished, template-compliant Word document.

`md2docx` injects structured Markdown files (chapters, tables, figures,
citations, formulas) into a `.docx` template you provide, then runs a
formatting-polish pass that aligns the result with the template: heading and
caption styles, three-line tables with content-fitted column widths,
section headers/footers with correct page numbers, reference renumbering,
Chinese punctuation normalization, TOC field structure — and finally updates
all fields/TOC and exports a PDF through Microsoft Word.

中文说明见 [README.zh-CN.md](README.zh-CN.md)。

## Pipeline

```
md2docx convert   # single file or folder -> polished DOCX (generic docs, optional --preset / --pdf)
md2docx build     # Markdown (+ template/preset) -> draft DOCX
md2docx polish    # draft                        -> formatting-compliant DOCX
md2docx finalize  # polished                     -> fields/TOC updated + PDF (Windows + Word)
md2docx check     # final PDF                    -> automated sanity checks
md2docx all       # run the pipeline in order
```

## Quick start

### 1. Generic mode (no template required)

Built-in presets cover `article` (notes/blogs, default), `tech-doc` (specs/API
docs with numbered headings & grid tables), and `report` (cover page + TOC):

```bash
md2docx convert notes.md                            # default article preset
md2docx convert api-spec.md --preset tech-doc       # technical / API doc
md2docx convert report.md --preset report --pdf     # formal report + PDF
```

### 2. Sectioned template mode (theses / strict multi-section templates)

Prepare a document directory:

```
mydoc/
├── doc.toml        # optional per-document settings (file names, output, cover fields)
├── meta.md         # metadata (title/author/...) + front-section content
├── ch01.md ...     # content files, merged in natural order
├── refs.md         # reference entries, one per line
├── figures/        # images referenced by the Markdown
└── template.docx   # or keep the template elsewhere and point --template at it
```

Run:

```bash
md2docx all --doc-dir ./mydoc --template ./template.docx --out-dir ./dist
```

See `examples/sample-doc/` for a minimal working example and
`docs/markdown-conventions.md` for the Markdown dialect.

## Workspace

Document directories under `workspace/` are **local only** — git never
commits them (see `.gitignore`). Create one folder per document, drop in
the Markdown sources, and run the pipeline; generated files land in that
folder's `out/` subdirectory.

```bash
md2docx all --doc-dir workspace/my-doc --template /path/to/template.docx
```

## Template profiles

Everything template-specific lives in a **profile** file (styles, section
landmarks, header relationship IDs, page geometry…). The repository ships a
schema example at `profiles/example-numbered.toml`; write your own profile for
your template (see `docs/profile-reference.md`). Profiles are plain TOML and
never need code changes.

## Platform notes

- `build`, `polish`, `check` are pure Python (standard library only).
- `finalize` automates Microsoft Word via COM and therefore requires
  **Windows with Word installed**. The final DOCX is meant to be opened in
  Word/WPS, so the authoritative field/TOC update happens there.

## Development

```bash
python -m unittest discover tests
```

The formatting rules were battle-tested on two real long documents; regression
tests compare generated output byte-for-byte against recorded baselines.

## License

MIT — see [LICENSE](LICENSE).

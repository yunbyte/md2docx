"""Configuration loading for md2docx.

Three layers of settings:

* **Preset** — built-in scenario defaults (``article``, ``tech-doc``, ``report``,
  ``thesis``) in :mod:`md2docx.presets`.
* **Profile** — template-specific constants for ``sectioned`` template mode
  (styles, landmarks, header relationship IDs, page geometry).
* **Doc config** — per-document settings living inside the document directory
  (``doc.toml``), overridden by CLI flags.

CLI arguments take precedence over doc config, which takes precedence over
preset defaults and built-in fallbacks.
"""

import re
import tomllib
from pathlib import Path

from .presets import PRESETS, get_preset


class AttrDict(dict):
    """dict with attribute access, recursive, so profiles read nicely."""

    def __getattr__(self, k):
        try:
            v = self[k]
        except KeyError as e:
            raise AttributeError(k) from e
        return AttrDict(v) if isinstance(v, dict) else v


def load_toml(path: Path) -> dict:
    with open(path, 'rb') as f:
        return tomllib.load(f)


def _natural_key(s: str):
    return [int(t) if t.isdigit() else t for t in re.split(r'(\d+)', s)]


class Profile:
    """Template profile loaded from TOML (see profiles/example-numbered.toml)."""

    def __init__(self, data: dict):
        self.data = AttrDict(data)
        self.meta = self.data.get('meta', {})
        self.styles = self.data.get('styles', {})
        self.landmarks = self.data.get('landmarks', {})
        self.rels = self.data.get('rels', {})
        self.layout = self.data.get('layout', {})
        self.cover = self.data.get('cover', {})
        self.sections = self.data.get('sections', {})
        self.back_sections = self.data.get('back_sections', [])

    @classmethod
    def load(cls, path: Path) -> 'Profile':
        return cls(load_toml(path))


DEFAULT_DOC = {
    'mode': '',                     # '' (auto) | 'generic' | 'sectioned'
    'preset': '',                   # '' (auto) | 'article' | 'tech-doc' | 'report' | 'thesis'
    'files': 'ch*.md',
    'meta': 'meta.md',
    'figures': 'figures',
    'refs': 'refs.md',
    'template': '',
    'reference_doc': '',
    'profile': '',
    'out_name': 'document.docx',
    'out_dir': 'out',
    'subtitle': '',
    'abstract_skip_prefixes': [],
    'front_matter': [{'label': 'Keywords: ', 'key': 'keywords'}],
    'cover_title_marker': '',
    'cover_keep_title_marker': False,
    'cover_center_table': False,
    'cover_fields': [],
    'cover_date_pattern': '',
    'front_matter_first_line': 0,
    'refs_match_template': False,
    'pagebreak_report': False,
    'export_pdf': False,
    'do_not_compress_pictures': False,
    'enhance_figures': [],
    'enhance_figures_dpi': 300,
    'enhance_figures_gamma': 1.18,
    # Generic mode defaults (also overridden by presets)
    'font_east_asia': '微软雅黑',
    'font_ascii': 'Calibri',
    'font_code': 'Consolas',
    'heading_font_east_asia': '微软雅黑',
    'heading_font_ascii': 'Calibri',
    'heading_color': '1F2937',
    'accent_color': '2563EB',
    'font_size': 21,
    'line_spacing': 312,
    'first_line_indent': 0,
    'para_spacing_after': 120,
    'heading_numbering': False,
    'caption_numbering': 'none',
    'table_style': 'three_line',
    'table_font_size': 19,
    'cover': False,
    'title_block': True,
    'toc': False,
    'chapter_page_break': False,
    'page_numbers': True,
    'header_text': '',
    'punct_normalize': True,
    'cite_superscript': False,
    'code_highlight': True,
    'margin_top_twips': 1440,
    'margin_bottom_twips': 1440,
    'margin_left_twips': 1440,
    'margin_right_twips': 1440,
    'page_width_twips': 11906,      # A4 210mm
    'page_height_twips': 16838,     # A4 297mm
    'max_figure_width_inch': 6.0,
    'max_figure_height_inch': 8.0,
    'assumed_dpi': 96,
    'row_min_height_twips': 340,
}


class DocConfig:
    """Per-document settings resolved from defaults + preset + doc.toml + CLI."""

    def __init__(self, doc_dir: Path, data: dict, *, source_file: Path | None = None):
        self.doc_dir = doc_dir
        self.source_file = source_file
        self._explicit = {k: v for k, v in data.items() if v not in (None, '', [])}
        self._apply()

    def _apply(self):
        merged = dict(DEFAULT_DOC)
        preset_name = self._explicit.get('preset', '')
        if preset_name:
            merged.update(get_preset(preset_name))
        merged.update(self._explicit)

        # Auto-detect mode if not explicitly set
        mode = merged.get('mode') or ''
        if not mode:
            if merged.get('reference_doc'):
                mode = 'generic'
            elif self.source_file is not None:
                mode = 'generic'
            elif merged.get('template'):
                mode = 'sectioned'
            else:
                mode = 'generic'
        merged['mode'] = mode

        # When entering generic mode without a preset, layer 'article' defaults
        # beneath explicit doc.toml / CLI overrides
        if mode == 'generic' and not preset_name:
            base = dict(DEFAULT_DOC)
            base.update(get_preset('article'))
            base.update(self._explicit)
            base['mode'] = 'generic'
            merged = base

        # In generic mode, --template / template acts as reference_doc if reference_doc isn't set
        if merged['mode'] == 'generic' and not merged.get('reference_doc') and merged.get('template'):
            merged['reference_doc'] = merged['template']

        self.data = merged
        for k, v in merged.items():
            setattr(self, k, v)

        # Resolve content files
        if self.source_file is not None:
            self.content_files = [self.source_file.name]
        else:
            pattern = str(self.files)
            files = [p.name for p in self.doc_dir.glob(pattern) if p.is_file()]
            if not files and mode == 'generic':
                # Fallback in generic directory mode: all *.md except meta/refs/thanks/outline/README
                skip = {str(self.meta), str(self.refs), 'thanks.md', 'outline.md', 'README.md'}
                files = [p.name for p in self.doc_dir.glob('*.md')
                         if p.is_file() and p.name not in skip]
            self.content_files = sorted(files, key=_natural_key)

    def apply_overrides(self, overrides: dict):
        changed = False
        for k, v in overrides.items():
            if v is not None and v != '':
                self._explicit[k] = v
                changed = True
        if changed:
            self._apply()

    @property
    def content_width_twips(self) -> int:
        return int(self.page_width_twips) - int(self.margin_left_twips) - int(self.margin_right_twips)

    @classmethod
    def load(cls, doc_dir: Path, *, source_file: Path | None = None) -> 'DocConfig':
        p = doc_dir / 'doc.toml'
        data = load_toml(p) if p.exists() else {}
        if source_file is not None and 'out_name' not in data:
            data = dict(data)
            data['out_name'] = source_file.stem + '.docx'
            data.setdefault('out_dir', '.')
        return cls(doc_dir, data, source_file=source_file)


def resolve_profile(reference: str | None, doc_dir: Path) -> Profile:
    """Resolve --profile / doc.toml `profile` to a Profile.

    Accepts an absolute/relative path, a bare name resolved against the
    document directory, or a name shipped inside the package.
    """
    candidates = []
    if reference:
        p = Path(reference)
        candidates += [p, doc_dir / p, doc_dir / f'{reference}.toml',
                       doc_dir / f'{p.stem}.local.toml']
    else:
        candidates.append(doc_dir / 'profile.toml')
    import md2docx as pkg
    pkg_profiles = Path(pkg.__file__).parent / 'profiles'
    if reference:
        candidates += [pkg_profiles / f'{reference}.toml', pkg_profiles / reference]
    candidates.append(pkg_profiles / 'example-numbered.toml')
    for c in candidates:
        if c.exists():
            return Profile.load(c)
    tried = ', '.join(str(c) for c in candidates[:6])
    raise FileNotFoundError(f'模板档案未找到: tried {tried}')


class Env:
    """运行环境:模板档案 + 文档配置,供 build/polish 共用。"""

    def __init__(self, prof: Profile | None, cfg: DocConfig):
        self.prof = prof
        self.cfg = cfg
        self.mode = getattr(cfg, 'mode', 'sectioned')
        if prof is not None:
            self.layout = prof.layout
            self.styles = prof.styles
            self.rels = prof.rels
            self.landmarks = prof.landmarks
            self.cover = prof.cover
            self.sections = prof.sections
            self.back_sections = prof.back_sections
            self.optional_sections = list(prof.sections.get('optional_delete', []))
            self.cover_markers = list(prof.cover.get('subtitle_markers', []))
        else:
            cw = cfg.content_width_twips
            self.layout = {
                'content_width_twips': cw,
                'table_width_twips': cw,
                'table_font_half_points': int(getattr(cfg, 'table_font_size', 19)),
                'row_min_height_twips': int(getattr(cfg, 'row_min_height_twips', 340)),
                'max_figure_width_inch': float(getattr(cfg, 'max_figure_width_inch', 6.0)),
                'max_figure_height_inch': float(getattr(cfg, 'max_figure_height_inch', 8.0)),
                'assumed_dpi': int(getattr(cfg, 'assumed_dpi', 96)),
            }
            self.styles = {
                'heading': {'h1': 'Heading1', 'h2': 'Heading2', 'h3': 'Heading3', 'h4': 'Heading4'},
                'refs': 'ReferenceItem',
                'caption': 'Caption',
                'toc_title': 'TOCTitle',
                'toc_entries': ['TOC1', 'TOC2', 'TOC3'],
                'table': 'TableGrid',
                'formula': 'Formula',
            }
            self.rels = {}
            self.landmarks = {}
            self.cover = {}
            self.sections = {}
            self.back_sections = []
            self.optional_sections = []
            self.cover_markers = []
        self.front_labels = [re.sub(r'\s+', '', it.get('label', ''))
                             for it in getattr(cfg, 'front_matter', [])]

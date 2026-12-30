"""Configuration loading for md2docx.

Two sources of settings, both plain TOML:

* **Profile** — template-specific constants (styles, landmarks, header
  relationship IDs, page geometry). Ships with the package as an example and
  is typically replaced by a per-template file.
* **Doc config** — per-document settings living inside the document directory
  (``doc.toml``): content file pattern, metadata file, output name, cover
  fields, front-matter labels…

CLI arguments take precedence over doc config, which takes precedence over
built-in defaults.
"""

import re
import tomllib
from pathlib import Path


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
    'files': 'ch*.md',
    'meta': 'meta.md',
    'figures': 'figures',
    'refs': 'refs.md',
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
    'do_not_compress_pictures': False,
    'enhance_figures': [],
    'enhance_figures_dpi': 300,
    'enhance_figures_gamma': 1.18,
}


class DocConfig:
    """Per-document settings resolved from doc.toml + CLI overrides."""

    def __init__(self, doc_dir: Path, data: dict):
        merged = dict(DEFAULT_DOC)
        merged.update({k: v for k, v in data.items() if v not in (None, '', [])})
        self.doc_dir = doc_dir
        self.data = merged
        for k, v in merged.items():
            setattr(self, k, v)
        # expand the content-file glob into a naturally sorted list of relative names
        pattern = str(self.files)
        files = [p.name for p in doc_dir.glob(pattern) if p.is_file()]
        self.content_files = sorted(files, key=_natural_key)

    @classmethod
    def load(cls, doc_dir: Path) -> 'DocConfig':
        p = doc_dir / 'doc.toml'
        return cls(doc_dir, load_toml(p) if p.exists() else {})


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

    def __init__(self, prof: Profile, cfg: DocConfig):
        self.prof = prof
        self.cfg = cfg
        self.layout = prof.layout
        self.styles = prof.styles
        self.rels = prof.rels
        self.landmarks = prof.landmarks
        self.cover = prof.cover
        self.sections = prof.sections
        self.back_sections = prof.back_sections
        self.optional_sections = list(prof.sections.get('optional_delete', []))
        self.front_labels = [re.sub(r'\s+', '', it.get('label', ''))
                             for it in cfg.front_matter]
        self.cover_markers = list(prof.cover.get('subtitle_markers', []))

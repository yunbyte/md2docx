import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from md2docx.config import DocConfig, Env
from md2docx.generic import build_generic
from md2docx.polish import polish


SAMPLE_MD = r"""---
title: 接口设计与技术方案
subtitle: v1.0 评审稿
author: 研发组
date: 2026-12-30
---

# 总体架构

调用 `POST /api/v1/solve?mode="fast",retry=1` 接口,返回 JSON 数据,详见 [接口文档](https://example.com/api)。

> 注意: 所有请求必须携带 **Authorization** 头,禁止使用 *明文密码* 或 ~~旧版令牌~~。

---

## 参数说明

表: 请求参数表

| 字段名 | 类型 | 说明 |
| --- | --- | --- |
| `question` | string | 题目文本,支持中文 |
| `model` | string | 指定模型名称 |

1. 校验请求体格式
2. 执行异步任务
   - 记录任务状态
   - 推送 SSE 事件

```python
def hello(name: str) -> str:
    return f"hi, {name}"
```

$$
E = m \cdot c^2
$$
"""


class TestGenericMode(unittest.TestCase):
    def _build_and_polish(self, preset: str):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            src_md = root / 'spec.md'
            src_md.write_text(SAMPLE_MD, encoding='utf-8')
            cfg = DocConfig.load(root, source_file=src_md)
            cfg.apply_overrides({'preset': preset})
            self.assertEqual(cfg.mode, 'generic')
            draft = root / 'draft.docx'
            out = root / 'out.docx'
            build_generic(root, draft, cfg)
            polish(draft, out, Env(None, cfg))
            with zipfile.ZipFile(out) as z:
                names = set(z.namelist())
                doc_xml = z.read('word/document.xml').decode('utf-8')
                rels_xml = z.read('word/_rels/document.xml.rels').decode('utf-8')
                styles_xml = z.read('word/styles.xml').decode('utf-8')
                settings_xml = z.read('word/settings.xml').decode('utf-8')
            # Verify all XML parts are well-formed
            ET.fromstring(doc_xml)
            ET.fromstring(rels_xml)
            ET.fromstring(styles_xml)
            ET.fromstring(settings_xml)
            return names, doc_xml, rels_xml, styles_xml, settings_xml

    def test_article_preset_protects_inline_code_from_punct(self):
        names, doc_xml, rels_xml, _, settings_xml = self._build_and_polish('article')
        self.assertIn('word/footer1.xml', names)
        self.assertIn('doNotAutoCompressPictures', settings_xml)
        # External hyperlink registered
        self.assertIn('https://example.com/api', rels_xml)
        # Inline code punctuation must stay ASCII despite punct_normalize=True
        self.assertIn('POST /api/v1/solve?mode=&quot;fast&quot;,retry=1', doc_xml)
        # Surrounding Chinese prose comma should be normalized to fullwidth
        self.assertIn('接口，返回 JSON 数据', doc_xml)
        # Inline styles and OMML present
        self.assertIn('<w:i/>', doc_xml)
        self.assertIn('<w:strike/>', doc_xml)
        self.assertIn('<m:oMath', doc_xml)

    def test_tech_doc_preset_uses_grid_table_and_numbering(self):
        _, doc_xml, _, styles_xml, _ = self._build_and_polish('tech-doc')
        # Grid table header shading & numbered headings
        self.assertIn('w:fill="EFF4FA"', doc_xml)
        self.assertIn('<w:numId w:val="1"/>', styles_xml)
        # Caption numbered globally
        self.assertIn('表 1  请求参数表', doc_xml)
        # tech-doc keeps ASCII punctuation in prose by default
        self.assertIn('接口,返回 JSON 数据', doc_xml)

    def test_report_preset_has_cover_and_toc(self):
        _, doc_xml, _, _, settings_xml = self._build_and_polish('report')
        self.assertIn('TOC \\o &quot;1-3&quot;', doc_xml)
        self.assertIn('目  录', doc_xml)
        self.assertIn('作者：研发组', doc_xml)
        self.assertIn('updateFields', settings_xml)


if __name__ == '__main__':
    unittest.main()

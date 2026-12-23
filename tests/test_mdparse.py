import unittest

from md2docx.mdparse import parse_blocks, parse_meta


class TestParseBlocks(unittest.TestCase):
    def test_heading_levels(self):
        blocks = parse_blocks('# 一级\n## 二级\n### 三级\n#### 四级')
        self.assertEqual([b for b in blocks if b[0] == 'h'],
                         [('h', 1, '一级'), ('h', 2, '二级'), ('h', 3, '三级'), ('h', 4, '四级')])

    def test_table_with_caption(self):
        md = '表: 配置一览\n\n| 名 | 值 |\n| --- | --- |\n| a | 1 |\n'
        blocks = parse_blocks(md)
        kinds = [b[0] for b in blocks]
        self.assertEqual(kinds, ['p', 'table'])
        self.assertTrue(blocks[0][1].startswith('表: '))
        self.assertEqual(blocks[1][1], [['名', '值'], ['a', '1']])

    def test_image(self):
        blocks = parse_blocks('![示例图](figures/x.png)')
        self.assertEqual(blocks, [('img', '示例图', 'figures/x.png')])

    def test_formula_multiline(self):
        blocks = parse_blocks('$$\na = b + c\n$$')
        self.assertEqual(blocks, [('formula', 'a = b + c')])

    def test_html_comment_skipped(self):
        blocks = parse_blocks('<!-- 备注 -->\n正文')
        self.assertEqual(blocks, [('p', '正文')])

    def test_code_block(self):
        blocks = parse_blocks('```\nprint(1)\nprint(2)\n```')
        self.assertEqual(blocks, [('code', ['print(1)', 'print(2)'])])


class TestParseMeta(unittest.TestCase):
    def test_meta_and_abstract(self):
        md = 'title: 示例\nauthor: 张三\n\n## 摘要\n\n第一段。\n\n第二段。\n'
        meta, abstract = parse_meta(md)
        self.assertEqual(meta['title'], '示例')
        self.assertEqual(abstract, ['第一段。', '第二段。'])

    def test_comment_line_ignored(self):
        md = '<!-- 注释: value: 不算元数据 -->\ntitle: 示例\n\n## 摘要\n\n正文\n'
        meta, _ = parse_meta(md)
        self.assertEqual(meta.get('title'), '示例')


if __name__ == '__main__':
    unittest.main()

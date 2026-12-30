import unittest

from md2docx.omml import LatexError, latex_to_omml


class TestOmml(unittest.TestCase):
    def test_simple_expression(self):
        xml = latex_to_omml('a = b + 1')
        self.assertIn('<m:oMath', xml)
        self.assertIn('<m:t>=</m:t>', xml)

    def test_fraction_and_power(self):
        xml = latex_to_omml(r'\frac{a}{b} + x^2')
        self.assertIn('<m:f>', xml)
        self.assertIn('<m:sSup>', xml)

    def test_greek_and_rel(self):
        xml = latex_to_omml(r'\alpha \leq \beta')
        self.assertIn('α', xml)
        self.assertIn('≤', xml)

    def test_unsupported_command_raises(self):
        with self.assertRaises(LatexError):
            latex_to_omml(r'\unknowncmd{x}')

    def test_build_p_formula_uses_omml_module(self):
        from md2docx.build import p_formula

        xml = p_formula(
            r'S_{\text{vec}} = \frac{\sum_{i=1}^{d} u_i \cdot v_i}{\sqrt{\sum_{i=1}^{d} u_i^2} \cdot \sqrt{\sum_{i=1}^{d} v_i^2}}',
            '2-1',
        )
        self.assertIn('<m:f>', xml)
        self.assertIn('<m:nary>', xml)
        self.assertIn('<m:rad>', xml)
        self.assertIn('（2-1）', xml)

    def test_implicit_multiplication_and_symbols(self):
        xml = latex_to_omml(r'E = mc^2 + 2x')
        self.assertIn('<m:sSup>', xml)
        self.assertIn('<m:t>m</m:t>', xml)
        self.assertIn('<m:t>2</m:t>', xml)
        xml2 = latex_to_omml(r'\Delta x \in \mathbb_none') if False else latex_to_omml(r'\Delta x \to \infty')
        self.assertIn('Δ', xml2)
        self.assertIn('→', xml2)
        self.assertIn('∞', xml2)


if __name__ == '__main__':
    unittest.main()

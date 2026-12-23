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


if __name__ == '__main__':
    unittest.main()

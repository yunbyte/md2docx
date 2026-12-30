"""LaTeX (subset) to OMML conversion for display formulas in md2docx.

递归下降解析，支持的子集：

* 关系符：= < > \\leq \\geq \\neq \\approx \\sim \\propto
* 加减与乘除：+ - \\times \\cdot \\pm \\frac
* 上下标：_ ^（参数为 {…} 或单字符/命令）
* 希腊字母、\\sqrt、\\sum、\\text、\\left/\\right、圆括号、数字与字母

超出子集抛出 LatexError，由调用方以文本占位。
"""

import re

from .mdparse import esc

GREEK = {"alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ε", "theta": "θ",
         "lambda": "λ", "mu": "μ", "rho": "ρ", "sigma": "σ", "tau": "τ", "phi": "φ",
         "omega": "ω", "pi": "π", "eta": "η", "xi": "ξ",
         "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ", "Pi": "Π",
         "Sigma": "Σ", "Phi": "Φ", "Omega": "Ω",
         "infty": "∞", "partial": "∂", "nabla": "∇", "forall": "∀", "exists": "∃"}
REL_OPS = {"leq": "≤", "le": "≤", "geq": "≥", "ge": "≥", "neq": "≠", "ne": "≠",
           "approx": "≈", "sim": "~", "propto": "∝", "in": "∈", "notin": "∉",
           "subset": "⊂", "subseteq": "⊆", "to": "→", "rightarrow": "→",
           "leftarrow": "←", "Rightarrow": "⇒", "Leftrightarrow": "⇔"}
ADD_OPS = {"times": "×", "cdot": "·", "pm": "±", "mp": "∓", "cup": "∪", "cap": "∩"}


class LatexError(Exception):
    pass


class OMML:
    def __init__(self, src: str):
        self.s = src.strip()
        self.i = 0

    # ---- 基础游标 ----

    def eof(self):
        return self.i >= len(self.s)

    def peek(self):
        return "" if self.eof() else self.s[self.i]

    def take(self):
        c = self.peek()
        self.i += 1
        return c

    def take_cmd(self):
        """当前字符为 \\ 时解析命令名并消费；否则返回 None（不消费）。"""
        if self.peek() != "\\":
            return None
        m = re.match(r"\\([A-Za-z]+)", self.s[self.i:])
        if not m:
            raise LatexError(f"无法识别的转义: {self.s[self.i:self.i + 2]!r}")
        self.i += m.end()
        return m.group(1)

    def take_braced(self):
        """消费一个成对 {{…}} 并返回其内容（不含花括号）。"""
        if self.peek() != "{":
            raise LatexError("缺少 {")
        depth = 0
        start = self.i
        while not self.eof():
            c = self.take()
            if c == "{":
                depth += 1
            elif c == "}":
                depth -= 1
                if depth == 0:
                    return self.s[start + 1:self.i - 1]
        raise LatexError("花括号未闭合")

    def skip_ws(self):
        while not self.eof() and self.s[self.i] == " ":
            self.i += 1

    def mr(self, text: str) -> str:
        return ('<m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>'
                f"<m:t>{esc(text)}</m:t></m:r>")

    def _frac(self):
        num = self.parse_group()
        den = self.parse_group()
        return f"<m:f><m:num>{num}</m:num><m:den>{den}</m:den></m:f>"

    # ---- 语法层 ----

    def parse(self) -> str:
        out = self.parse_rel()
        self.skip_ws()
        if not self.eof():
            raise LatexError(f"剩余未解析输入: {self.s[self.i:]!r}")
        return out

    def parse_rel(self) -> str:
        out = self.parse_term()
        while not self.eof():
            save = self.i
            self.skip_ws()
            if self.eof():
                break
            c = self.peek()
            if c == "\\":
                cmd = self.take_cmd()
                if cmd in REL_OPS:
                    out += self.mr(REL_OPS[cmd]) + self.parse_term()
                    continue
                self.i = save          # 非关系符命令交还上层处理
                return out
            if c and c in "<>=":
                self.take()
                out += self.mr(c) + self.parse_term()
                continue
            break
        return out

    def parse_term(self) -> str:
        out = self.parse_unary()
        while not self.eof():
            save = self.i
            self.skip_ws()
            if self.eof():
                break
            c = self.peek()
            if c and c in "+-":
                self.take()
                out += self.mr(c) + self.parse_unary()
                continue
            if c == "\\":
                cmd = self.take_cmd()
                if cmd in ADD_OPS:
                    out += self.mr(ADD_OPS[cmd]) + self.parse_unary()
                    continue
                if cmd == "frac":
                    out += self._frac()
                    continue
                if cmd in REL_OPS:
                    self.i = save          # 回退,关系符由 parse_rel 处理
                    break
                # 其它命令(希腊字母/sqrt/sum/text 等)作为普通因子解析(支持上下标)
                self.i = save
                out += self.parse_unary()
                continue
            if c and (c.isalnum() or c in "([|"):
                # 隐式乘法,如 2x、mc^2、a(b+c)
                out += self.parse_unary()
                continue
            break
        return out

    def parse_unary(self) -> str:
        base = self.parse_atom()
        while self.peek() and self.peek() in "_^":
            kind = self.take()
            arg = self.parse_script_arg()
            if self.peek() and self.peek() in "_^":
                kind2 = self.take()
                arg2 = self.parse_script_arg()
                a, b = (arg, arg2) if (kind, kind2) == ("_", "^") else (arg2, arg)
                base = f"<m:sSubSup><m:e>{base}</m:e><m:sub>{a}</m:sub><m:sup>{b}</m:sup></m:sSubSup>"
            elif kind == "_":
                base = f"<m:sSub><m:e>{base}</m:e><m:sub>{arg}</m:sub></m:sSub>"
            else:
                base = f"<m:sSup><m:e>{base}</m:e><m:sup>{arg}</m:sup></m:sSup>"
        return base

    def parse_script_arg(self) -> str:
        """上下标的参数：花括号组，或单字符/命令。"""
        self.skip_ws()
        c = self.peek()
        if c == "{":
            g = self.take_braced()
            return OMML(g).parse_rel()
        if c == "\\":
            return self.parse_atom()
        if c == "":
            raise LatexError("上下标缺少参数")
        self.take()
        return self.mr(c)

    def parse_group(self) -> str:
        """{{…}} 形式的参数。"""
        self.skip_ws()
        g = self.take_braced()
        return OMML(g).parse_rel()

    def parse_atom(self) -> str:
        self.skip_ws()
        c = self.peek()
        if c == "":
            raise LatexError("输入意外结束")
        if c == "\\":
            cmd = self.take_cmd()
            if cmd in GREEK:
                return self.mr(GREEK[cmd])
            if cmd == "frac":
                return self._frac()
            if cmd == "sqrt":
                inner = self.parse_group()
                return ('<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/>'
                        f"<m:e>{inner}</m:e></m:rad>")
            if cmd == "sum":
                sub = sup = ""
                while self.peek() in "_^":
                    kind = self.take()
                    g = self.parse_group()
                    if kind == "_":
                        sub = g
                    else:
                        sup = g
                save = self.i
                self.skip_ws()
                try:
                    body = self.parse_term()
                except LatexError:
                    self.i = save
                    body = ""
                return ('<m:nary><m:naryPr><m:chr m:val="∑"/><m:limLoc m:val="undOvr"/></m:naryPr>'
                        f"<m:sub>{sub}</m:sub><m:sup>{sup}</m:sup><m:e>{body}</m:e></m:nary>")
            if cmd == "text":
                return self.mr(self.take_braced())
            if cmd in ("left", "right"):
                return self.mr(self.take())
            raise LatexError(f"不支持的命令 \\{cmd}")
        if c == "(":
            self.take()
            inner = self.parse_rel()
            self.skip_ws()
            if self.peek() == ")":
                self.take()
            return self.mr("(") + inner + self.mr(")")
        if c.isdigit() or c == ".":
            num = re.match(r"[\d.]+", self.s[self.i:]).group(0)
            self.i += len(num)
            return self.mr(num)
        if c.isalpha():
            self.take()
            return self.mr(c)
        self.take()
        return self.mr(c)


def latex_to_omml(src: str) -> str:
    """Convert LaTeX to an ``<m:oMath>`` fragment."""
    body = OMML(src).parse()
    return ('<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
            f"{body}</m:oMath>")

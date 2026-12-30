"""Lightweight stdlib-only syntax highlighter for fenced code blocks in DOCX.

Uses a restrained GitHub-Light inspired palette so highlighted code remains
clean and legible both on screen and when printed.
"""

import re

# (color_hex, italic)
TOKEN_STYLES = {
    'kw': ('CF222E', False),       # keywords
    'str': ('0A3069', False),      # strings
    'com': ('6E7781', True),       # comments
    'num': ('0550AE', False),      # numbers / booleans / constants
    'key': ('116329', False),      # JSON/YAML/TOML keys
    'plain': ('1F2937', False),    # default code text
}

_KW_COMMON = {
    'python': (
        'False', 'None', 'True', 'and', 'as', 'assert', 'async', 'await', 'break',
        'class', 'continue', 'def', 'del', 'elif', 'else', 'except', 'finally',
        'for', 'from', 'global', 'if', 'import', 'in', 'is', 'lambda', 'nonlocal',
        'not', 'or', 'pass', 'raise', 'return', 'try', 'while', 'with', 'yield',
    ),
    'js': (
        'async', 'await', 'break', 'case', 'catch', 'class', 'const', 'continue',
        'default', 'delete', 'do', 'else', 'export', 'extends', 'false', 'finally',
        'for', 'from', 'function', 'if', 'import', 'in', 'instanceof', 'interface',
        'let', 'new', 'null', 'of', 'private', 'public', 'readonly', 'return',
        'static', 'super', 'switch', 'this', 'throw', 'true', 'try', 'type',
        'typeof', 'undefined', 'var', 'void', 'while',
    ),
    'sql': (
        'SELECT', 'FROM', 'WHERE', 'INSERT', 'INTO', 'VALUES', 'UPDATE', 'SET',
        'DELETE', 'CREATE', 'TABLE', 'INDEX', 'DROP', 'ALTER', 'JOIN', 'LEFT',
        'RIGHT', 'INNER', 'ON', 'AS', 'AND', 'OR', 'NOT', 'NULL', 'PRIMARY',
        'KEY', 'FOREIGN', 'REFERENCES', 'ORDER', 'BY', 'GROUP', 'HAVING',
        'LIMIT', 'OFFSET', 'DISTINCT', 'ASC', 'DESC', 'INTEGER', 'TEXT', 'REAL',
        'VARCHAR', 'BOOLEAN', 'DEFAULT', 'UNIQUE',
    ),
    'bash': (
        'if', 'then', 'else', 'elif', 'fi', 'for', 'in', 'do', 'done', 'while',
        'case', 'esac', 'function', 'return', 'export', 'local', 'readonly',
        'sudo', 'cd', 'ls', 'cat', 'grep', 'awk', 'sed', 'curl', 'git', 'python',
    ),
    'c': (
        'auto', 'break', 'case', 'char', 'const', 'continue', 'default', 'do',
        'double', 'else', 'enum', 'extern', 'float', 'for', 'goto', 'if', 'int',
        'long', 'return', 'short', 'signed', 'sizeof', 'static', 'struct',
        'switch', 'typedef', 'union', 'unsigned', 'void', 'volatile', 'while',
        'class', 'namespace', 'public', 'private', 'protected', 'template',
        'typename', 'true', 'false', 'nullptr', 'bool', 'string', 'package',
        'func', 'defer', 'go', 'chan', 'map', 'range', 'var', 'type', 'nil',
    ),
}

_LANG_ALIAS = {
    'py': 'python', 'python3': 'python', 'python': 'python',
    'js': 'js', 'javascript': 'js', 'ts': 'js', 'typescript': 'js', 'tsx': 'js', 'jsx': 'js', 'vue': 'js',
    'sql': 'sql', 'sqlite': 'sql', 'mysql': 'sql', 'postgres': 'sql',
    'sh': 'bash', 'bash': 'bash', 'zsh': 'bash', 'shell': 'bash', 'powershell': 'bash', 'ps1': 'bash',
    'json': 'json', 'jsonc': 'json',
    'yaml': 'yaml', 'yml': 'yaml', 'toml': 'yaml',
    'c': 'c', 'cpp': 'c', 'c++': 'c', 'h': 'c', 'go': 'c', 'java': 'c', 'rust': 'c',
}

_TOK_RE = re.compile(
    r'(?P<s_dq>"(?:\\.|[^"\\])*")'
    r"|(?P<s_sq>'(?:\\.|[^'\\])*')"
    r'|(?P<num>\b\d+(?:\.\d+)?\b)'
    r'|(?P<id>[A-Za-z_][A-Za-z0-9_]*)'
)


def tokenize_line(line: str, lang: str) -> list[tuple[str, str]]:
    """Return a list of ``(token_kind, text)`` covering ``line`` verbatim."""
    fam = _LANG_ALIAS.get((lang or '').lower(), '')
    if not fam or not line:
        return [('plain', line)]

    # Split trailing comment outside strings
    com_markers = ('#',) if fam in ('python', 'bash', 'yaml') else (('--',) if fam == 'sql' else ('//',))
    code_part, com_part = line, ''
    if fam != 'json':
        in_q = None
        i = 0
        while i < len(line):
            ch = line[i]
            if in_q:
                if ch == '\\' and i + 1 < len(line):
                    i += 2
                    continue
                if ch == in_q:
                    in_q = None
                i += 1
                continue
            if ch in ('"', "'"):
                in_q = ch
                i += 1
                continue
            hit = next((cm for cm in com_markers if line.startswith(cm, i)), None)
            if hit:
                code_part, com_part = line[:i], line[i:]
                break
            i += 1

    # JSON / YAML key handling
    if fam == 'yaml':
        m = re.match(r'^(\s*)([\w.-]+)(\s*[:=])(.*)$', code_part)
        if m:
            out = []
            if m.group(1):
                out.append(('plain', m.group(1)))
            out.append(('key', m.group(2)))
            out.append(('plain', m.group(3)))
            out.extend(_scan_tokens(m.group(4), fam))
            if com_part:
                out.append(('com', com_part))
            return out

    out = _scan_tokens(code_part, fam)
    if com_part:
        out.append(('com', com_part))
    return out


def _scan_tokens(text: str, fam: str) -> list[tuple[str, str]]:
    kws = _KW_COMMON.get(fam, ())
    kw_set = set(kws)
    sql_mode = (fam == 'sql')
    out = []
    pos = 0
    for m in _TOK_RE.finditer(text):
        if m.start() > pos:
            out.append(('plain', text[pos:m.start()]))
        g = m.lastgroup
        tok = m.group(0)
        if g in ('s_dq', 's_sq'):
            if fam == 'json' and re.match(r'^\s*:', text[m.end():]):
                out.append(('key', tok))
            else:
                out.append(('str', tok))
        elif g == 'num':
            out.append(('num', tok))
        elif g == 'id':
            if fam == 'json' and tok in ('true', 'false', 'null'):
                out.append(('num', tok))
            elif fam == 'yaml' and tok.lower() in ('true', 'false', 'null'):
                out.append(('num', tok))
            elif (tok.upper() in kw_set if sql_mode else tok in kw_set):
                out.append(('kw', tok))
            else:
                out.append(('plain', tok))
        pos = m.end()
    if pos < len(text):
        out.append(('plain', text[pos:]))
    return out

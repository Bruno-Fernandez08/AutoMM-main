r"""LaTeX 数学式 → OMML（Office Math Markup Language）。

为什么需要它：论文正文里到处都是 ``$K=2$``、``$V_{max}$`` 这类写法。只用字符串替换把 ``$`` 去掉，
交给读者的就是一串带下划线的裸文本；而 OMML 是 Word 原生公式对象，可以直接在 Word 里编辑。

支持范围（覆盖本项目论文里实际出现的写法）：
    * 变量斜体、数字与运算符、希腊字母（``\alpha``、``\Omega``、``\varphi``…）
    * 上下标：``x_t``、``p_t``、``\hat p_t``、``\bar V``、``V_{max}``、``10^{10}``
    * 分式 ``\frac{a}{b}``、根式 ``\sqrt{x}``
    * 累加/求和 ``\sum_j W_j``、``\times``、``\cdot``、``\le``、``\approx``、``\to`` 等符号
    * ``\left( ... \right)``、``\text{...}``、``\mathrm{...}``、``\operatorname{...}``
    * 字体样式命令 ``\mathcal``、``\mathbb``、``\mathbf``、``\boldsymbol``：只取内容，不把命令名漏进公式

未识别的命令会原样落到文本里（不丢内容、不报错）。
"""

from __future__ import annotations

import re
from xml.sax.saxutils import escape

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
MATH_FONT = "Cambria Math"

# LaTeX 命令 → Unicode（Word 用 Cambria Math 渲染时这些字符都是标准字形）
SYMBOLS = {
    "alpha": "α", "beta": "β", "gamma": "γ", "Gamma": "Γ", "delta": "δ", "Delta": "Δ",
    "epsilon": "ε", "varepsilon": "ε", "zeta": "ζ", "eta": "η", "theta": "θ", "Theta": "Θ",
    "iota": "ι", "kappa": "κ", "lambda": "λ", "Lambda": "Λ", "mu": "μ", "nu": "ν",
    "xi": "ξ", "Xi": "Ξ", "pi": "π", "Pi": "Π", "rho": "ρ", "sigma": "σ", "Sigma": "Σ",
    "tau": "τ", "upsilon": "υ", "phi": "φ", "varphi": "φ", "Phi": "Φ", "chi": "χ",
    "psi": "ψ", "Psi": "Ψ", "omega": "ω", "Omega": "Ω",
    "varsigma": "ς", "vartheta": "ϑ", "varrho": "ϱ", "ell": "ℓ",
    "times": "×", "cdot": "·", "div": "÷", "pm": "±", "mp": "∓",
    "le": "≤", "leq": "≤", "ge": "≥", "geq": "≥", "ne": "≠", "neq": "≠",
    "approx": "≈", "equiv": "≡", "sim": "∼", "propto": "∝", "prec": "≺", "succ": "≻",
    "to": "→", "rightarrow": "→", "leftarrow": "←", "Rightarrow": "⇒", "leftrightarrow": "↔",
    "mapsto": "↦", "iff": "⇔",
    "in": "∈", "notin": "∉", "subset": "⊂", "subseteq": "⊆", "cup": "∪", "cap": "∩",
    "setminus": "∖", "varnothing": "∅", "emptyset": "∅",
    "infty": "∞", "partial": "∂", "nabla": "∇", "sum": "∑", "prod": "∏", "int": "∫",
    "forall": "∀", "exists": "∃", "angle": "∠", "circ": "∘", "degree": "°", "deg": "°",
    "lvert": "|", "rvert": "|", "vert": "|", "Vert": "‖", "mid": "|",
    "langle": "⟨", "rangle": "⟩",
    "lfloor": "⌊", "rfloor": "⌋", "lceil": "⌈", "rceil": "⌉",
    "top": "⊤", "bot": "⊥", "wedge": "∧", "vee": "∨", "square": "□", "star": "⋆",
    "prime": "′", "ldots": "…", "cdots": "⋯", "dots": "…",
}

# 这些命令后面跟空白的处理方式：直接输出符号
SPACE_KEEP = {"quad": "  ", "qquad": "    ", ",": " ", ";": " ", " ": " "}

FUNC_NAMES = {"sin", "cos", "tan", "log", "ln", "exp", "max", "min", "arg", "det", "gcd",
              "Pr", "lim", "sup", "inf", "rank", "softmax"}

TOKEN_RE = re.compile(
    r"\\(?P<cmd>[A-Za-z]+)"
    r"|(?P<brace>[{}])"
    r"|(?P<caret>\^)"
    r"|(?P<underscore>_)"
    r"|(?P<text>[^\\{}^_]+)"
)

MATH_RUN = r'<m:r><w:rPr><w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:cs="{font}"/></w:rPr><m:t xml:space="preserve">{text}</m:t></m:r>'


def _m_run(text: str, *, italic: bool = False) -> str:
    if text == "":
        return ""
    font = MATH_FONT
    style = "<w:i/>" if italic else ""
    return (
        f'<m:r><w:rPr><w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:cs="{font}"/>{style}</w:rPr>'
        f'<m:t xml:space="preserve">{escape(text)}</m:t></m:r>'
    )


def _is_var(text: str) -> bool:
    """单个拉丁/希腊字母视为变量（OMML 默认按数学斜体渲染，无需显式设置）。"""
    return bool(re.fullmatch(r"[A-Za-z]", text)) or text in {"α", "β", "γ", "δ", "θ", "λ", "μ", "σ", "φ", "ω", "Ω", "Δ", "Σ", "Π"}


class _Parser:
    def __init__(self, source: str) -> None:
        self.tokens = [(match.lastgroup, match.group(0) if match.lastgroup != "cmd" else match.group("cmd"))
                       for match in TOKEN_RE.finditer(source)]
        self.pos = 0

    def peek(self) -> tuple[str, str] | None:
        return self.tokens[self.pos] if self.pos < len(self.tokens) else None

    def next(self) -> tuple[str, str] | None:
        token = self.peek()
        if token is not None:
            self.pos += 1
        return token

    # ------------------------------------------------------------------ 解析
    def parse_group(self) -> str:
        """解析一个「原子」：{...}、\命令、单字符。"""
        token = self.next()
        if token is None:
            return ""
        kind, value = token
        if kind == "brace":
            if value == "{":
                parts = []
                while True:
                    nxt = self.peek()
                    if nxt is None:
                        break
                    if nxt == ("brace", "}"):
                        self.next()
                        break
                    parts.append(self.parse_group())
                return "".join(parts)
            return ""
        if kind == "cmd":
            return self.parse_command(value)
        return _m_run(value)

    def parse_command(self, name: str) -> str:
        if name in SYMBOLS:
            return _m_run(SYMBOLS[name])
        if name in SPACE_KEEP:
            return _m_run(SPACE_KEEP[name])
        if name in FUNC_NAMES:
            return _m_run(name)
        if name in {"hat", "bar", "vec", "dot", "tilde", "widehat", "widetilde"}:
            base = self.parse_group()
            accent_map = {
                "hat": "̂", "widehat": "̂", "bar": "̄", "vec": "⃗",
                "dot": "̇", "tilde": "̃", "widetilde": "̃",
            }
            return (
                "<m:acc><m:accPr><m:chr m:val=\"" + accent_map[name] + "\"/></m:accPr>"
                f"<m:e>{base}</m:e></m:acc>"
            )
        if name == "overline":
            base = self.parse_group()
            return f'<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>{base}</m:e></m:bar>'
        if name in {"text", "mathrm", "operatorname", "mathbf", "mathit", "texttt"}:
            return _m_run(self.raw_group())
        if name in {"mathcal", "mathbb", "mathscr", "mathsf", "boldsymbol", "bm"}:
            # 字体样式命令只影响字形，取花括号里的内容原样排（不把 \mathcal 当正文漏出去）
            return _m_run(self.raw_group())
        if name in {"begin", "end"}:
            # 环境名（aligned / cases / matrix…）不进公式文本；换行由 `\\\\` 拆分处理
            self.raw_group()
            return ""
        if name in {"tag", "label", "nonumber", "notag"}:
            # 公式编号在本排版里不自动生成，`\tag{5.2}` 只丢失编号本身
            self.raw_group()
            return ""
        if name in {"left", "right", "big", "Big", "bigg", "Bigg", "bigl", "bigr"}:
            nxt = self.next()
            if nxt is not None and nxt[0] in {"text", "cmd"}:
                value = nxt[1]
                if value in {"(", ")", "[", "]", "|"}:
                    return _m_run(value)
                if value in {"{", "}"}:
                    return _m_run("{" if value == "{" else "}")
                if value in SYMBOLS:
                    return _m_run(SYMBOLS[value])
            return ""
        if name in {"frac", "dfrac", "tfrac"}:
            numerator = self.parse_group()
            denominator = self.parse_group()
            return f"<m:f><m:num>{numerator}</m:num><m:den>{denominator}</m:den></m:f>"
        if name == "sqrt":
            base = self.parse_group()
            return f"<m:rad><m:radPr><m:degHide m:val=\"1\"/></m:radPr><m:deg/><m:e>{base}</m:e></m:rad>"
        if name in {"sum", "prod", "int"}:
            return _m_run(SYMBOLS[name])
        # 未知命令：原样输出（保留内容，不静默丢弃）
        return _m_run("\\" + name)

    def raw_group(self) -> str:
        r"""把 {...} 里的原始文本取出来（\text、\mathrm 用）。"""
        token = self.next()
        if token is None:
            return ""
        if token != ("brace", "{"):
            return token[1]
        parts: list[str] = []
        while True:
            nxt = self.peek()
            if nxt is None:
                break
            if nxt == ("brace", "}"):
                self.next()
                break
            kind, value = self.next()
            if kind == "caret":
                parts.append("^")
            elif kind == "underscore":
                parts.append("_")
            else:
                parts.append(value)
        return "".join(parts)

    def parse_sequence(self, stop_at_brace_end: bool = False) -> str:
        parts: list[str] = []
        while True:
            token = self.peek()
            if token is None:
                break
            if stop_at_brace_end and token == ("brace", "}"):
                break
            kind, value = token
            if kind in {"caret", "underscore"}:
                # 连续的上/下标合并成一个 m:sSubSup，而不是把 sSub 套进 sSup 的 m:e 里
                # （后者结构含义有歧义，Word 打开时表现异常）。
                sub = sup = ""
                while True:
                    nxt = self.peek()
                    if nxt is None:
                        break
                    if nxt[0] == "underscore" and not sub:
                        self.next()
                        sub = self.parse_group()
                        continue
                    if nxt[0] == "caret" and not sup:
                        self.next()
                        sup = self.parse_group()
                        continue
                    break
                base = parts.pop() if parts else ""
                if sub and sup:
                    parts.append(
                        f"<m:sSubSup><m:e>{base}</m:e><m:sub>{sub}</m:sub><m:sup>{sup}</m:sup></m:sSubSup>"
                    )
                elif sub:
                    parts.append(f"<m:sSub><m:e>{base}</m:e><m:sub>{sub}</m:sub></m:sSub>")
                else:
                    parts.append(f"<m:sSup><m:e>{base}</m:e><m:sup>{sup}</m:sup></m:sSup>")
                continue
            parts.append(self.parse_group())
        return "".join(parts)


def latex_to_omml(latex: str) -> str:
    """把一段 LaTeX 数学式转成 OMML 片段（不含 m:oMath 外壳）。

    兜底：若表达式里仍残留 `$`（说明上游定界符不配对、截断把公式切断了），
    直接返回空串让调用方退化为纯文本——**绝不能生成带 $ 的公式对象**，
    那会让 Word 把整个文档判为可疑并卡死打开（实测）。
    """
    source = latex.strip().strip("$").strip()
    if not source or "$" in source:
        return ""
    parser = _Parser(source)
    return parser.parse_sequence()


def subscript_merge(latex: str) -> str:
    """处理 ``x_t`` 这类「花括号外的单字符下标」写法：转成 ``x_{t}`` 便于统一解析。"""
    return re.sub(r"(?<=[A-Za-z0-9\)\]}])(?<!\\)_([A-Za-z0-9])", r"_{\1}", latex)


def inline_math_xml(latex: str) -> str:
    """行内公式 → m:oMath（可嵌在 w:p 里）。"""
    body = latex_to_omml(subscript_merge(latex))
    return f'<m:oMath>{body}</m:oMath>' if body else ""


def display_math_xml(latex: str) -> str:
    """行间公式 → 居中段落 + m:oMathPara。"""
    body = latex_to_omml(subscript_merge(latex))
    if not body:
        return ""
    # pPr 子元素按 OOXML schema 顺序：tabs → spacing → jc（顺序错了 Word 会报文档损坏）
    ppr = (
        "<w:pPr>"
        '<w:tabs><w:tab w:val="right" w:pos="9360"/></w:tabs>'
        '<w:spacing w:before="120" w:after="120"/>'
        '<w:jc w:val="center"/>'
        "</w:pPr>"
    )
    return f"<w:p>{ppr}<m:oMathPara><m:oMath>{body}</m:oMath></m:oMathPara></w:p>"

r"""把 Markdown 渲染成真正的 Word（.docx）文档。

为什么不用 python-docx：交付发生在比赛日、离线环境，多一个第三方依赖就多一次装包失败的机会。
本模块只用 ``zipfile`` + 手写 WordprocessingML（OOXML），产出 Word 2010+ 原生可编辑文档：
标题层级、目录域、有序/无序列表、表格、代码块、引用块、粗体/斜体/行内代码、下标（``_q`` 这类符号）。

支持范围（刻意保持小而可验证）：
    - ATX 标题 ``#`` … ``######``
    - ``#!`` 封面标题（16 pt 加粗居中）、``#!!`` 摘要标题（14 pt 加粗居中）：两者都不进目录
    - 段落、**粗体**、*斜体*、``行内代码``、[链接](url)、$公式$（按等宽原文呈现）
    - ``-`` / ``*`` / ``+`` 无序列表，``1.`` 有序列表，嵌套缩进 2 空格一级（最多 7 级）
    - GFM 表格（首行为表头）；表格前一行写 ``<!-- noheader -->`` 可生成无表头的两列表
    - ``` 围栏代码块
    - ``>`` 引用块、``---`` 分隔线

不支持的写法会原样落成正文，不静默丢内容。
"""

from __future__ import annotations

import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from .latex_omml import display_math_xml, inline_math_xml

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
ZIP_TIMESTAMP = (2024, 1, 1, 0, 0, 0)
OFFICE_DOC_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
CP_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"

CONTENT_TYPE_DOCUMENT = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
CONTENT_TYPE_NUMBERING = "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"
CONTENT_TYPE_STYLES = "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"
CONTENT_TYPE_RELS = "application/vnd.openxmlformats-package.relationships+xml"
CONTENT_TYPE_FOOTER = "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"

# 正文中文字体（宋体）/ 拉丁字体（Times New Roman），与论文正文习惯一致
BODY_EA_FONT = "宋体"
BODY_LATIN_FONT = "Times New Roman"
HEAD_EA_FONT = "黑体"
HEAD_LATIN_FONT = "Times New Roman"
CODE_FONT = "Consolas"

BODY_RFONTS = (
    f'<w:rFonts w:ascii="{BODY_LATIN_FONT}" w:hAnsi="{BODY_LATIN_FONT}" w:eastAsia="{BODY_EA_FONT}"/>'
)
BODY_DEFAULTS_RFONTS = (
    f'<w:rFonts w:ascii="{BODY_LATIN_FONT}" w:hAnsi="{BODY_LATIN_FONT}"'
    f' w:eastAsia="{BODY_EA_FONT}" w:cs="{BODY_LATIN_FONT}"/>'
)
CODE_RFONTS = (
    f'<w:rFonts w:ascii="{CODE_FONT}" w:hAnsi="{CODE_FONT}" w:cs="{CODE_FONT}" w:eastAsia="{CODE_FONT}"/>'
)
SZ21 = '<w:sz w:val="21"/>'

LIST_LEVELS = 7
# 有序列表按「连续列表段」重新计数：每段用一个独立的 numId（基数 + 段号）
ORDERED_LIST_BASE = 100
ORDERED_LIST_SLOTS = 60

PROFILES: dict[str, dict] = {
    "academic": {
        "body_size": 21,          # 五号 10.5pt
        "body_line": 256,         # 多倍行距 ≈1.15
        "body_after": 40,
        "body_indent": 420,       # 2 字符
        "h1_size": 32, "h2_size": 28, "h3_size": 24, "h4_size": 21,
        "h1_ea": "黑体", "h2_ea": "黑体", "h3_ea": "黑体",
        "h1_align": "left", "h2_align": "left", "h3_align": "left",
        "cell_size": 19,
        "caption_size": 21,
        "margins": {"top": 1440, "right": 1418, "bottom": 1440, "left": 1418,
                    "header": 851, "footer": 992},
    },
}

PROFILE = "academic"


def set_profile(name: str) -> None:
    """切换当前版式档（渲染函数按 PROFILES[PROFILE] 取字号与页边距）。"""
    global PROFILE
    if name not in PROFILES:
        raise ValueError(f"未知版式档: {name}")
    PROFILE = name


def active_profile() -> dict:
    return PROFILES[PROFILE]


# --------------------------------------------------------------------------- 行内解析


@dataclass
class Run:
    text: str
    bold: bool = False
    italic: bool = False
    code: bool = False
    subscript: bool = False
    link: str = ""
    math: str = ""  # 行内公式的 LaTeX 原文，渲染成 m:oMath


@dataclass
class Block:
    kind: str  # heading / display / paragraph / list / table / code / quote / rule / image / math
    text: str = ""
    level: int = 0
    ordered: bool = False
    rows: list[list[str]] = field(default_factory=list)
    header: list[str] = field(default_factory=list)
    no_header: bool = False  # 无表头两列表（参考论文的「局限 / 说明」表）
    lines: list[str] = field(default_factory=list)
    src: str = ""
    center: bool = False  # 居中段落（模板首页的队伍编号/题号与论文标题）
    alt: str = ""


INLINE_RE = re.compile(
    r"(\*\*[^*`]+\*\*)"
    r"|(__[^_`]+__)"
    r"|(\[[^\]]+\]\([^)]+\))"
    r"|(?<![A-Za-z0-9])([A-Za-z]{1,3}(?:_[A-Za-z0-9]{1,8}){1,2})(?![A-Za-z0-9])"
    r"|(\*[^*\s`][^*`]*\*)"
)
CODE_SPAN_RE = re.compile(r"(`[^`]+`)")
LIST_RE = re.compile(r"^(\s*)([-*+]|\d+[.)])\s+(.*)$")
HEADING_RE = re.compile(r"^(#{1,6})\s+(.*)$")
# `#!` 封面标题、`#!!` 摘要标题：加粗居中但不套 Heading 样式，因此不会出现在目录里
DISPLAY_RE = re.compile(r"^(#{1,6}!{1,2})\s+(.*)$")
NOHEADER_MARK = "<!-- noheader -->"
RULE_RE = re.compile(r"^\s*(-{3,}|\*{3,}|_{3,})\s*$")
FENCE_RE = re.compile(r"^\s*(```|~~~)\s*([\w+-]*)\s*$")
IMAGE_RE = re.compile(r"^!\[(?P<alt>[^\]]*)\]\((?P<src>[^)]+)\)\s*$")
TABLE_SEP_RE = re.compile(r"^\s*\|?[\s:|-]+\|[\s:|-]*$")

# 页面可用宽度约 6.5 英寸；图片按此缩放，避免超出页边距。
MAX_IMAGE_WIDTH_EMU = 2_900_000  # 约 3.6 英寸：论文插图常规尺寸，兼顾清晰与页数
MAX_IMAGE_HEIGHT_EMU = 2_400_000
EMU_PER_PIXEL = 9525


@dataclass
class Image:
    """待插入的图片：源文件 + 显示尺寸（EMU）。"""

    source: Path
    rid: str
    width_emu: int
    height_emu: int
    filename: str
    doc_pr_id: int = 1


def _parse_plain(text: str) -> list[Run]:
    """解析不含行内代码的片段（反引号已在 parse_inline 里先剥掉）。"""
    runs: list[Run] = []
    pos = 0
    for match in INLINE_RE.finditer(text):
        if match.start() > pos:
            runs.append(Run(text[pos : match.start()]))
        token = match.group(0)
        if token.startswith("**") or token.startswith("__"):
            runs.append(Run(token[2:-2], bold=True))
        elif token.startswith("["):
            label, _, url = token[1:-1].partition("](")
            runs.append(Run(label, link=url.rstrip(")")))
        elif "_" in token:
            # 下标写法：t_land、P_c、V_max → 基名正文 + 下标 run（符合数学符号习惯）
            base, _, subscript = token.rpartition("_")
            if base:
                runs.append(Run(base))
            runs.append(Run(subscript, subscript=True))
        else:
            runs.append(Run(token[1:-1], italic=True))
        pos = match.end()
    if pos < len(text):
        runs.append(Run(text[pos:]))
    return runs


def parse_inline(text: str) -> list[Run]:
    """把一行文本切成带样式的 run 序列。识别不了的标记按原文保留。

    行内代码与行内公式 ``$...$`` 都优先切分：否则 ``**粗**`` 这类标记会在 ``[^*]`` 上
    跨过反引号误匹配（实测会把整段吞成一个粗体 run）；``$`` 里的公式交给 ``latex_omml``
    渲染成 Word 原生公式对象，而不是留下美元符号或裸文本。
    """
    runs: list[Run] = []
    for kind, value in _split_math(text):
        if kind == "math":
            runs.append(Run("", math=value))
            continue
        pos = 0
        for match in CODE_SPAN_RE.finditer(value):
            if match.start() > pos:
                runs.extend(_parse_plain(value[pos : match.start()]))
            runs.append(Run(match.group(0)[1:-1], code=True))
            pos = match.end()
        if pos < len(value):
            runs.extend(_parse_plain(value[pos:]))
    return [run for run in runs if run.text or run.math] or [Run("")]


MATH_SPAN_RE = re.compile(r"(?<!\\)\$(?!\$)(?P<body>[^$\n]*?)(?<!\\)\$")
# body 用 *? 以识别 $t$、$I$ 这类单字符公式（符号说明表里大量是单字符）；
# 公式体进一步要求不含中文与全角标点，避免把「100$ 与 $200」这类文字里的美元符号误判成公式。
MATH_CJK_RE = re.compile(r"[\u3000-\u303f\u4e00-\u9fff\uff00-\uffef]")


def _split_math(text: str) -> list[tuple[str, str]]:
    """按行内公式切分：返回 [("text"|"math", 片段)]。未闭合的 $ 原样当文本处理。

    空公式（``$$``）与单字符公式（``$t$``）都按公式处理，保证符号说明表里的
    单字符符号不会丢掉。
    """
    out: list[tuple[str, str]] = []
    pos = 0
    for match in MATH_SPAN_RE.finditer(text):
        body = match.group("body")
        # 公式体里出现中文或全角标点，说明这里的 $ 是正文里的普通符号，不是公式定界符
        if body == "" or MATH_CJK_RE.search(body):
            continue
        if match.start() > pos:
            out.append(("text", text[pos : match.start()]))
        out.append(("math", body))
        pos = match.end()
    if pos < len(text):
        out.append(("text", text[pos:]))
    return out or [("text", text)]


def split_cells(line: str) -> list[str]:
    stripped = line.strip()
    if stripped.startswith("|"):
        stripped = stripped[1:]
    if stripped.endswith("|"):
        stripped = stripped[:-1]
    cells = [cell.strip().replace("<br>", " ").replace("<br/>", " ") for cell in stripped.split("|")]
    while len(cells) > 1 and not cells[-1]:
        cells.pop()
    return cells


def split_display_math(body: str, limit: int = 90) -> list[str]:
    """把一行写得很长的展示公式拆成多行。

    阶段文档习惯用 ``\\qquad`` 把两条式子并排写在一行（如「预测映射 \\qquad 参数估计」），
    直接排进 Word 会超出右边距；参考论文的做法是每条式子单独一行居中，因此这里
    先按 ``\\\\``（LaTeX 换行）拆，再对仍过长的片段按 ``\\qquad`` 拆。
    """
    pieces = [piece.strip() for piece in re.split(r"\\\\", body) if piece.strip()]
    out: list[str] = []
    for piece in pieces:
        if len(piece) <= limit or r"\qquad" not in piece:
            out.append(piece)
            continue
        out.extend(part.strip() for part in piece.split(r"\qquad") if part.strip())
    return out or [body]


def parse_markdown(text: str) -> list[Block]:
    """Markdown → 块序列。表格/列表/代码块按行扫描，其余按段落。"""
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    blocks: list[Block] = []
    pending_no_header = False
    index = 0
    while index < len(lines):
        line = lines[index]
        stripped = line.strip()

        if not stripped:
            index += 1
            continue

        if stripped.startswith("$$") and stripped.endswith("$$") and len(stripped) > 4:
            for piece in split_display_math(stripped[2:-2].strip()):
                blocks.append(Block(kind="math", text=piece))
            index += 1
            continue
        if stripped == "$$":
            body = []
            index += 1
            while index < len(lines) and lines[index].strip() != "$$":
                body.append(lines[index])
                index += 1
            index += 1
            joined = " ".join(part.strip() for part in body)
            for piece in split_display_math(joined):
                blocks.append(Block(kind="math", text=piece))
            continue

        fence = FENCE_RE.match(line)
        if fence:
            marker = fence.group(1)
            body: list[str] = []
            index += 1
            while index < len(lines) and not lines[index].strip().startswith(marker):
                body.append(lines[index])
                index += 1
            index += 1
            blocks.append(Block(kind="code", lines=body))
            continue

        heading = HEADING_RE.match(line)
        if heading:
            blocks.append(Block(kind="heading", level=len(heading.group(1)), text=heading.group(2).strip()))
            index += 1
            continue

        display = DISPLAY_RE.match(line)
        if display:
            # `#!` → 封面标题；`#!!` → 摘要标题（号数只用来区分配置档里的字号）
            blocks.append(Block(kind="display", level=len(display.group(1)) - 1, text=display.group(2).strip()))
            index += 1
            continue

        if stripped == NOHEADER_MARK:
            # 下一张表不排表头（参考论文「局限 / 说明」两列表的首行即正文）
            pending_no_header = True
            index += 1
            continue

        image = IMAGE_RE.match(stripped)
        if image:
            blocks.append(Block(kind="image", src=image.group("src").strip(), alt=image.group("alt").strip()))
            index += 1
            continue

        if RULE_RE.match(line):
            blocks.append(Block(kind="rule"))
            index += 1
            continue

        # 表格：本行含 | 且下一行是分隔行
        if "|" in line and index + 1 < len(lines) and TABLE_SEP_RE.match(lines[index + 1]):
            header = split_cells(line)
            rows: list[list[str]] = []
            index += 2
            while index < len(lines) and "|" in lines[index] and lines[index].strip():
                rows.append(split_cells(lines[index]))
                index += 1
            width = len(header)
            rows = [(row + [""] * width)[:width] for row in rows]
            if pending_no_header:
                # 无表头：首行并入数据行，渲染时不加粗、不画表头下线
                blocks.append(Block(kind="table", header=[], rows=[header] + rows, no_header=True))
                pending_no_header = False
            else:
                blocks.append(Block(kind="table", header=header, rows=rows))
            continue

        list_match = LIST_RE.match(line)
        if list_match:
            indent, bullet, content = list_match.groups()
            level = min(len(indent.expandtabs(4)) // 2, LIST_LEVELS - 1)
            blocks.append(Block(kind="list", text=content, level=level, ordered=bullet[0].isdigit()))
            index += 1
            continue

        if stripped.startswith(">"):
            body = []
            while index < len(lines) and lines[index].strip().startswith(">"):
                body.append(lines[index].strip().lstrip(">").strip())
                index += 1
            blocks.append(Block(kind="quote", lines=body))
            continue

        paragraph = [stripped]
        index += 1
        while index < len(lines):
            nxt = lines[index]
            nxt_stripped = nxt.strip()
            if not nxt_stripped or HEADING_RE.match(nxt) or FENCE_RE.match(nxt) or RULE_RE.match(nxt):
                break
            if DISPLAY_RE.match(nxt) or nxt_stripped == NOHEADER_MARK:
                break
            if IMAGE_RE.match(nxt_stripped):
                break
            if nxt_stripped.startswith(""):
                break
            if LIST_RE.match(nxt) or nxt_stripped.startswith(">"):
                break
            if "|" in nxt and index + 1 < len(lines) and TABLE_SEP_RE.match(lines[index + 1]):
                break
            if "|" in paragraph[0] and TABLE_SEP_RE.match(nxt):
                break
            paragraph.append(nxt_stripped)
            index += 1
        blocks.append(Block(kind="paragraph", text="".join(paragraph)))
    return blocks


# --------------------------------------------------------------------------- XML 片段

# Word 对 pPr / rPr 子元素的顺序是较真的（顺序错了会报「内容有问题」），
# 所以这里按 OOXML schema 的次序拼装，调用方只给「元素名 → XML」的字典。
PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
    "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
    "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN",
    "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing",
    "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange",
]
RPR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike",
    "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden",
    "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
    "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout",
    "specVanish", "oMath",
]


def _ordered(tag: str, order: list[str], parts: dict[str, str]) -> str:
    unknown = [name for name in parts if name not in order]
    if unknown:  # 写错元素名是编码错误，直接暴露，不要静默塞进 XML
        raise ValueError(f"{tag} 里出现未知元素：{unknown}")
    return f"<w:{tag}>" + "".join(parts.get(name, "") for name in order) + f"</w:{tag}>"


def ppr_xml(**parts: str) -> str:
    """按要求排好序的 ``<w:pPr>``。键名用 schema 里的元素名（pStyle、jc、spacing…）。"""
    return _ordered("pPr", PPR_ORDER, {name: value for name, value in parts.items() if value})


def rpr_xml(**parts: str) -> str:
    """按要求排好序的 ``<w:rPr>``。"""
    return _ordered("rPr", RPR_ORDER, {name: value for name, value in parts.items() if value})


# 三线表收尾的那条底线（表格下方紧跟一段只有下框线的空段落）
TABLE_CLOSE_PPR = ppr_xml(
    pBdr='<w:pBdr><w:bottom w:val="single" w:sz="12" w:space="1" w:color="000000"/></w:pBdr>',
    spacing='<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>',
)


def esc(text: str) -> str:
    return (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def _rpr(run: Run, size: int = 21) -> str:
    if run.code:
        fonts = (
            f'<w:rFonts w:ascii="{CODE_FONT}" w:hAnsi="{CODE_FONT}" w:cs="{CODE_FONT}"'
            f' w:eastAsia="{BODY_EA_FONT}"/>'
        )
    else:
        fonts = (
            f'<w:rFonts w:ascii="{BODY_LATIN_FONT}" w:hAnsi="{BODY_LATIN_FONT}"'
            f' w:eastAsia="{BODY_EA_FONT}"/>'
        )
    return rpr_xml(
        rFonts=fonts,
        b="<w:b/>" if run.bold else "",
        i="<w:i/>" if run.italic else "",
        color='<w:color w:val="0563C1"/>' if run.link else "",
        sz=f'<w:sz w:val="{size}"/><w:szCs w:val="{size}"/>',
        u='<w:u w:val="single"/>' if run.link else "",
        vertAlign='<w:vertAlign w:val="subscript"/>' if run.subscript else "",
    )


def run_xml(run: Run, size: int = 21) -> str:
    if run.math:
        return inline_math_xml(run.math)
    if run.text == "":
        return ""
    space = ' xml:space="preserve"' if run.text != run.text.strip() else ""
    return f"<w:r>{_rpr(run, size)}<w:t{space}>{esc(run.text)}</w:t></w:r>"


def runs_xml(runs: list[Run], size: int = 21) -> str:
    return "".join(run_xml(run, size) for run in runs)


def heading_xml(level: int, text: str) -> str:
    profile = active_profile()
    style = f"Heading{min(level, 4)}"
    sizes = {1: profile["h1_size"], 2: profile["h2_size"], 3: profile["h3_size"]}
    size = sizes.get(level, profile["h4_size"])
    ea = profile["h1_ea"] if level == 1 else profile["h2_ea"] if level == 2 else profile["h3_ea"]
    latin = profile.get("head_latin", HEAD_LATIN_FONT)
    align = profile["h1_align"] if level == 1 else "left"
    gap = profile.get("head_space", 156)

    def heading_run(item: Run) -> str:
        rpr = rpr_xml(
            rFonts=f'<w:rFonts w:ascii="{latin}" w:hAnsi="{latin}" w:eastAsia="{ea}"/>',
            b="<w:b/>",
            sz=f'<w:sz w:val="{size}"/><w:szCs w:val="{size}"/>',
        )
        return f'<w:r>{rpr}<w:t xml:space="preserve">{esc(item.text)}</w:t></w:r>'

    runs = "".join(heading_run(run) for run in parse_inline(text) if run.text)
    ppr = ppr_xml(
        pStyle=f'<w:pStyle w:val="{style}"/>',
        spacing=f'<w:spacing w:before="{gap}" w:after="{gap}"/>',
        ind='<w:ind w:firstLine="0"/>',
        jc=f'<w:jc w:val="{align}"/>',
    )
    return f"<w:p>{ppr}{runs}</w:p>"


def display_xml(level: int, text: str) -> str:
    """封面标题 / 摘要标题：加粗居中，但不带 Heading 样式（不进目录）。

    ``level 1`` = 论文题目 16 pt；``level 2`` = 摘　要 14 pt。字号取版式档，
    缺省时退回一级标题字号。
    """
    profile = active_profile()
    size = profile.get("title_size", profile["h1_size"]) if level <= 1 else profile.get(
        "subtitle_size", profile["h2_size"]
    )
    ea = profile["h1_ea"]
    latin = profile.get("head_latin", HEAD_LATIN_FONT)

    def display_run(item: Run) -> str:
        rpr = rpr_xml(
            rFonts=f'<w:rFonts w:ascii="{latin}" w:hAnsi="{latin}" w:eastAsia="{ea}"/>',
            b="<w:b/>",
            sz=f'<w:sz w:val="{size}"/><w:szCs w:val="{size}"/>',
        )
        return f'<w:r>{rpr}<w:t xml:space="preserve">{esc(item.text)}</w:t></w:r>'

    runs = "".join(display_run(run) for run in parse_inline(text) if run.text)
    ppr = ppr_xml(
        spacing='<w:spacing w:before="120" w:after="120"/>',
        ind='<w:ind w:firstLine="0"/>',
        jc='<w:jc w:val="center"/>',
    )
    return f"<w:p>{ppr}{runs}</w:p>"


def paragraph_xml(text: str, *, style: str = "", indent: int = 0, center: bool = False,
                  keep_next: bool = False) -> str:
    profile = active_profile()
    keep = "<w:keepNext/>" if keep_next else ""
    if center:
        ppr = ppr_xml(
            keepNext=keep,
            spacing=f'<w:spacing w:after="{profile["body_after"]}"'
                    f' w:line="{profile["body_line"]}" w:lineRule="auto"/>',
            ind='<w:ind w:firstLine="0"/>',
            jc='<w:jc w:val="center"/>',
        )
        return f"<w:p>{ppr}{runs_xml(parse_inline(text), profile['body_size'])}</w:p>"
    if style:
        ppr = ppr_xml(
            pStyle=f'<w:pStyle w:val="{style}"/>',
            keepNext=keep,
            spacing=f'<w:spacing w:after="{profile["body_after"]}"'
                    f' w:line="{profile["body_line"]}" w:lineRule="auto"/>',
            ind=f'<w:ind w:left="{indent}" w:firstLine="0"/>' if indent else '<w:ind w:firstLine="0"/>',
        )
        return f"<w:p>{ppr}{runs_xml(parse_inline(text), profile['body_size'])}</w:p>"
    ppr = ppr_xml(
        keepNext=keep,
        spacing=f'<w:spacing w:after="{profile["body_after"]}"'
                f' w:line="{profile["body_line"]}" w:lineRule="auto"/>',
        ind=f'<w:ind w:firstLine="{profile["body_indent"]}"/>',
    )
    return f"<w:p>{ppr}{runs_xml(parse_inline(text), profile['body_size'])}</w:p>"


def list_xml(block: Block, number: int = 0) -> str:
    """列表段落。

    有序列表把序号写进正文（`1. xxx`）并用悬挂缩进对齐，而不是交给 Word 的多级列表：
    多级列表的计数器在整篇文档里是连续的，第二段列表会从上一段的末尾继续编号
    （实测出现「1、2 … 6、7」这种跳号）；写死序号在 Word 与 WPS 里都稳定。
    """
    if block.ordered and number:
        ppr = ppr_xml(
            pStyle='<w:pStyle w:val="ListParagraph"/>',
            spacing='<w:spacing w:after="20" w:line="276" w:lineRule="auto"/>',
            ind='<w:ind w:left="420" w:hanging="420"/>',
        )
        return f"<w:p>{ppr}{runs_xml([Run(f'{number}. ')] + parse_inline(block.text))}</w:p>"
    num_id = 1 + block.level * 2
    ppr = ppr_xml(
        pStyle='<w:pStyle w:val="ListParagraph"/>',
        numPr=f'<w:numPr><w:ilvl w:val="0"/><w:numId w:val="{num_id}"/></w:numPr>',
        spacing='<w:spacing w:after="20" w:line="276" w:lineRule="auto"/>',
    )
    return f"<w:p>{ppr}{runs_xml(parse_inline(block.text))}</w:p>"


def code_xml(lines: list[str]) -> str:
    profile = active_profile()
    size = profile.get("code_size", 18)
    line = profile.get("code_line", 240)
    out: list[str] = []
    for text_line in lines or [""]:
        rpr = rpr_xml(
            rFonts=f'<w:rFonts w:ascii="{CODE_FONT}" w:hAnsi="{CODE_FONT}" w:cs="{CODE_FONT}"'
                   f' w:eastAsia="{CODE_FONT}"/>',
            sz=f'<w:sz w:val="{size}"/><w:szCs w:val="{size}"/>',
        )
        text = f'<w:t xml:space="preserve">{esc(text_line)}</w:t>'
        ppr = ppr_xml(
            pStyle='<w:pStyle w:val="CodeBlock"/>',
            spacing=f'<w:spacing w:line="{line}" w:lineRule="auto"/>',
        )
        out.append(f"<w:p>{ppr}<w:r>{rpr}{text}</w:r></w:p>")
    return "".join(out)


def quote_xml(lines: list[str]) -> str:
    body = " ".join(part for part in lines if part)

    def quote_run(item: Run) -> str:
        rpr = rpr_xml(
            rFonts=f'<w:rFonts w:ascii="{BODY_LATIN_FONT}" w:hAnsi="{BODY_LATIN_FONT}"'
                   f' w:eastAsia="{BODY_EA_FONT}"/>',
            i="<w:i/>",
            color='<w:color w:val="595959"/>',
            sz='<w:sz w:val="20"/><w:szCs w:val="20"/>',
        )
        return f'<w:r>{rpr}<w:t xml:space="preserve">{esc(item.text)}</w:t></w:r>'

    runs = "".join(quote_run(run) for run in parse_inline(body) if run.text or run.math)
    return f'<w:p>{ppr_xml(pStyle="<w:pStyle w:val=\"QuoteBlock\"/>")}{runs}</w:p>'


def _cell_xml(text: str, *, bold: bool, width: int, header: bool = False) -> str:
    """单元格内容。三线表不加底纹，表头靠加粗与下方横线区分。"""
    profile = active_profile()
    runs = parse_inline(text)
    if bold or header:
        for run in runs:
            run.bold = True

    def cell_run(item: Run) -> str:
        if item.math:
            # 单元格里的公式（符号说明表的「符号」列等）渲染成 Word 原生公式
            return inline_math_xml(item.math) or f'<w:r><w:t xml:space="preserve">{esc(item.math)}</w:t></w:r>'
        size = profile["cell_size"]
        rpr = rpr_xml(
            rFonts=f'<w:rFonts w:ascii="{BODY_LATIN_FONT}" w:hAnsi="{BODY_LATIN_FONT}"'
                   f' w:eastAsia="{BODY_EA_FONT}"/>',
            b="<w:b/>" if item.bold else "",
            sz=f'<w:sz w:val="{size}"/><w:szCs w:val="{size}"/>',
            vertAlign='<w:vertAlign w:val="subscript"/>' if item.subscript else "",
        )
        return f'<w:r>{rpr}<w:t xml:space="preserve">{esc(item.text)}</w:t></w:r>'

    body = "".join(cell_run(run) for run in runs if run.text or run.math)
    border = (
        '<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="000000"/></w:pBdr>'
        if header else ""
    )
    align = '<w:jc w:val="center"/>' if profile.get("cell_align") == "center" else ""
    ppr = ppr_xml(
        pBdr=border,
        spacing='<w:spacing w:before="6" w:after="6" w:line="240" w:lineRule="auto"/>',
        jc=align,
    )
    return (
        f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>'
        f'<w:vAlign w:val="center"/></w:tcPr><w:p>{ppr}{body}</w:p></w:tc>'
    )


def table_xml(block: Block) -> str:
    ncol = max(1, len(block.header) or (len(block.rows[0]) if block.rows else 1))
    total = 9600
    base = total // ncol
    widths = [base] * ncol
    widths[-1] = total - base * (ncol - 1)
    head = ""
    if block.header and not block.no_header:
        head = "<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>" + "".join(
            _cell_xml(cell, bold=True, width=widths[i], header=True)
            for i, cell in enumerate(block.header)
        ) + "</w:tr>"
    body = "".join(
        "<w:tr><w:trPr><w:cantSplit/></w:trPr>"
        + "".join(_cell_xml(cell, bold=False, width=widths[i]) for i, cell in enumerate(row))
        + "</w:tr>"
        for row in block.rows
    )
    grid = "<w:tblGrid>" + "".join(f'<w:gridCol w:w="{width}"/>' for width in widths) + "</w:tblGrid>"
    jc = '<w:jc w:val="center"/>' if block.center else ""
    return (
        '<w:tbl><w:tblPr>'
        f'<w:tblW w:w="{total}" w:type="dxa"/>{jc}<w:tblLayout w:type="fixed"/>'
        "<w:tblBorders>"
        # 三线表：顶线、表头下线、底线；不画竖线与其余横线
        '<w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        '<w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        "</w:tblBorders></w:tblPr>"
        f"{grid}{head}{body}</w:tbl>"
        + f"<w:p>{TABLE_CLOSE_PPR}</w:p>"
    )


def toc_xml() -> str:
    field = (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve">TOC \\o "1-3" \\h \\z \\u</w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        '<w:r><w:t>在 Word 中按 Ctrl+A 再按 F9 可刷新目录。</w:t></w:r>'
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )
    heading_ppr = ppr_xml(pStyle='<w:pStyle w:val="Heading1"/>')
    heading_rpr = rpr_xml(
        rFonts=f'<w:rFonts w:eastAsia="{HEAD_EA_FONT}"/>',
        b="<w:b/>",
        sz='<w:sz w:val="32"/>',
    )
    return (
        f"<w:p>{heading_ppr}<w:r>{heading_rpr}<w:t>目录</w:t></w:r></w:p>"
        f"<w:p>{field}</w:p>"
        '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'
    )


def image_caption_xml(text: str) -> str:
    """图题：居中，字号随版式档（MathorCup 模板为小四 12pt，参考论文加粗）。"""
    profile = active_profile()
    size = profile["caption_size"]
    bold = "<w:b/>" if profile.get("caption_bold") else ""
    runs = "".join(
        f"<w:r>{rpr_xml(rFonts=BODY_RFONTS, b=bold, sz=f'<w:sz w:val=\"{size}\"/><w:szCs w:val=\"{size}\"/>')}"
        f'<w:t xml:space="preserve">{esc(run.text)}</w:t></w:r>'
        for run in parse_inline(text)
        if run.text
    )
    ppr = ppr_xml(
        spacing='<w:spacing w:before="60" w:after="180"/>',
        ind='<w:ind w:firstLine="0"/>',
        jc='<w:jc w:val="center"/>',
    )
    return f"<w:p>{ppr}{runs}</w:p>"


def image_xml(image: Image, caption: str = "", doc_pr_id: int = 1) -> str:
    """插入一张图片（居中），可选图题。"""
    drawing = (
        "<w:r><w:drawing>"
        f'<wp:inline distT="0" distB="0" distL="0" distR="0">'
        f'<wp:extent cx="{image.width_emu}" cy="{image.height_emu}"/>'
        f'<wp:docPr id="{doc_pr_id}" name="Picture{doc_pr_id}"/>'
        "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">"
        "<pic:pic>"
        f'<pic:nvPicPr><pic:cNvPr id="{doc_pr_id}" name="Picture{doc_pr_id}"/><pic:cNvPicPr/></pic:nvPicPr>'
        f'<pic:blipFill><a:blip r:embed="{image.rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{image.width_emu}" cy="{image.height_emu}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
        "</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
    )
    ppr = ppr_xml(
        keepNext="<w:keepNext/>" if caption else "",
        spacing='<w:spacing w:before="90" w:after="30"/>',
        ind='<w:ind w:firstLine="0"/>',
        jc='<w:jc w:val="center"/>',
    )
    out = f"<w:p>{ppr}{drawing}</w:p>"
    if caption:
        out += image_caption_xml(caption)
    return out


def image_pixels(path: Path) -> tuple[int, int]:
    """读 PNG/JPEG 的像素尺寸：优先 Pillow，缺失时回退到文件头解析。"""
    try:
        from PIL import Image as PILImage  # noqa: PLC0415

        with PILImage.open(path) as handle:
            return int(handle.width), int(handle.height)
    except Exception:  # noqa: BLE001 - 回退到标准库解析
        try:
            with path.open("rb") as handle:
                header = handle.read(24)
                if header[:8] == b"\x89PNG\r\n\x1a\n":
                    return int.from_bytes(header[16:20], "big"), int.from_bytes(header[20:24], "big")
                if header[:2] == b"\xff\xd8":
                    import struct  # noqa: PLC0415

                    handle.seek(2)
                    while True:
                        marker = handle.read(2)
                        if len(marker) < 2:
                            break
                        if marker[0] != 0xFF:
                            continue
                        if marker[1] in {0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB}:
                            struct.unpack(">H", handle.read(2))  # 段长度，读掉即可
                            data = handle.read(5)
                            return int.from_bytes(data[3:5], "big"), int.from_bytes(data[1:3], "big")
                        size = struct.unpack(">H", handle.read(2))[0]
                        handle.seek(size - 2, 1)
        except Exception:  # noqa: BLE001
            pass
    return 1200, 800


def fit_image(pixels: tuple[int, int]) -> tuple[int, int]:
    """按页面宽度/高度上限等比缩放，返回 (cx, cy) EMU。"""
    width_px, height_px = max(1, pixels[0]), max(1, pixels[1])
    width = width_px * EMU_PER_PIXEL
    height = height_px * EMU_PER_PIXEL
    scale = min(1.0, MAX_IMAGE_WIDTH_EMU / width, MAX_IMAGE_HEIGHT_EMU / height)
    return int(width * scale), int(height * scale)


def collect_images(blocks: list[Block], base_dir: Path | None) -> dict[str, Image]:
    """把图片块解析成 Image（含缩放尺寸与 rId），按源路径去重。"""
    images: dict[str, Image] = {}
    if base_dir is None:
        return images
    for block in blocks:
        if block.kind != "image":
            continue
        path = (base_dir / block.src).resolve()
        key = str(path)
        if key in images or not path.is_file():
            continue
        pixels = image_pixels(path)
        width, height = fit_image(pixels)
        images[key] = Image(
            source=path,
            rid=f"rIdImg{len(images) + 1}",
            width_emu=width,
            height_emu=height,
            filename=path.name,
            doc_pr_id=len(images) + 1,
        )
    return images


def grid_table_xml(rows: list[list[str]], widths: list[int], *, cell_size: int = 24) -> str:
    """带完整框线的居中表格（封面「队伍编号 / 赛道」用）。

    与三线表不同：四边与内部所有框线都画，单元格垂直居中、水平居中，
    行高与参考论文一致（约 22 pt），列宽按 twips 给定。
    """
    total = sum(widths)
    cells_xml = "".join(f'<w:gridCol w:w="{width}"/>' for width in widths)
    body: list[str] = []
    for row in rows:
        cells: list[str] = []
        for index, text in enumerate(row):
            width = widths[index] if index < len(widths) else widths[-1]
            run_rpr = rpr_xml(
                rFonts=BODY_RFONTS,
                sz=f'<w:sz w:val="{cell_size}"/><w:szCs w:val="{cell_size}"/>',
            )
            runs = "".join(
                f'<w:r>{run_rpr}<w:t xml:space="preserve">{esc(part.text)}</w:t></w:r>'
                for part in parse_inline(str(text))
                if part.text
            )
            cell_ppr = ppr_xml(
                spacing='<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>',
                jc='<w:jc w:val="center"/>',
            )
            cells.append(
                f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>'
                f'<w:p>{cell_ppr}{runs}</w:p></w:tc>'
            )
        body.append(f'<w:tr><w:trPr><w:trHeight w:val="450"/></w:trPr>{"".join(cells)}</w:tr>')
    borders = "".join(
        f'<w:{side} w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
        for side in ("top", "left", "bottom", "right", "insideH", "insideV")
    )
    return (
        f'<w:tbl><w:tblPr><w:tblW w:w="{total}" w:type="dxa"/><w:jc w:val="center"/>'
        f"<w:tblBorders>{borders}</w:tblBorders></w:tblPr>"
        f"<w:tblGrid>{cells_xml}</w:tblGrid>{''.join(body)}</w:tbl>"
    )


def block_image_xml(block: Block, base_dir: Path | None, images: dict[str, Image]) -> str:
    """渲染图片块；源文件不存在时退化为一行说明（不静默丢图，也不报错）。"""
    if base_dir is not None:
        path = (base_dir / block.src).resolve()
        image = images.get(str(path))
        if image is not None:
            return image_xml(image, block.alt, image.doc_pr_id)
    missing = f"[缺图] {block.alt or block.src}（源文件：{block.src}）"
    return paragraph_xml(missing)


def footer_xml() -> str:
    """页脚：居中页码域。"""
    page_rpr = rpr_xml(rFonts=BODY_RFONTS, sz=SZ21)
    field = (
        f'<w:r>{page_rpr}<w:fldChar w:fldCharType="begin"/></w:r>'
        f'<w:r>{rpr_xml(sz=SZ21)}<w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
        f'<w:r>{rpr_xml(sz=SZ21)}<w:fldChar w:fldCharType="end"/></w:r>'
    )
    ppr = ppr_xml(spacing='<w:spacing w:after="0"/>', jc='<w:jc w:val="center"/>')
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:ftr xmlns:w="{W_NS}" xmlns:r="{R_NS}">'
        f"<w:p>{ppr}{field}</w:p></w:ftr>"
    )


def document_xml(blocks: list[Block], *, with_toc: bool = True, base_dir: Path | None = None) -> str:
    images = collect_images(blocks, base_dir)
    return document_xml_with_images(blocks, images, with_toc=with_toc, base_dir=base_dir)


def toc_field_only_xml() -> str:
    """只有 TOC 域的段落（不含「目录」标题与分页），供附录等处就地插入。"""
    return (
        "<w:p>"
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve">TOC \\o "1-3" \\h \\z \\u</w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        f"<w:r>{rpr_xml(rFonts=BODY_RFONTS, sz=SZ21)}"
        "<w:t>（在 Word 中按 Ctrl+A 再按 F9 可刷新目录页码）</w:t></w:r>"
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        "</w:p>"
    )


def toc_field_xml() -> str:
    """``add_toc=True`` 时插在文首的目录标题 + TOC 域。"""
    heading_rpr = rpr_xml(
        rFonts=f'<w:rFonts w:ascii="{HEAD_LATIN_FONT}" w:hAnsi="{HEAD_LATIN_FONT}" w:eastAsia="{HEAD_EA_FONT}"/>',
        b="<w:b/>",
        sz='<w:sz w:val="32"/><w:szCs w:val="32"/>',
    )
    heading_ppr = ppr_xml(spacing='<w:spacing w:before="120" w:after="180"/>', jc='<w:jc w:val="center"/>')
    return (
        f"<w:p>{heading_ppr}<w:r>{heading_rpr}<w:t>目录</w:t></w:r></w:p>"
        + toc_field_only_xml()
        + '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'
    )


def apply_center_markers(blocks: list[Block]) -> list[Block]:
    """把 `<!-- center -->` … `<!-- /center -->` 之间的段落改为居中。

    模板首页的「队伍编号 / 题号」与论文标题要求居中，这里用块级标记实现，
    不依赖 Word 的样式名。
    """
    inside = False
    kept: list[Block] = []
    for block in blocks:
        text = (block.text or "").strip()
        if text == "<!-- center -->":
            inside = True
            continue
        if text == "<!-- /center -->":
            inside = False
            continue
        if inside and block.kind == "heading":
            block.kind = "paragraph"
        if inside:
            block.center = True
        kept.append(block)
    return kept


def document_xml_with_images(
    blocks: list[Block],
    images: dict[str, Image],
    *,
    with_toc: bool = True,
    base_dir: Path | None = None,
    add_toc: bool = False,
) -> str:
    body: list[str] = []
    ordered_number = 0
    previous_ordered = False
    if add_toc:
        body.append(toc_field_xml())
    if with_toc:
        body.append(toc_xml())
    for index, block in enumerate(blocks):
        if block.kind == "list":
            if block.ordered:
                ordered_number = ordered_number + 1 if previous_ordered else 1
                body.append(list_xml(block, ordered_number))
            else:
                body.append(list_xml(block))
            previous_ordered = block.ordered
            continue
        previous_ordered = False
        if block.kind == "heading":
            body.append(heading_xml(block.level, block.text))
        elif block.kind == "display":
            body.append(display_xml(block.level, block.text))
        elif block.kind == "list":
            body.append(list_xml(block))
        elif block.kind == "table":
            body.append(table_xml(block))
        elif block.kind == "code":
            body.append(code_xml(block.lines))
        elif block.kind == "quote":
            body.append(quote_xml(block.lines))
        elif block.kind == "image":
            body.append(block_image_xml(block, base_dir, images))
        elif block.kind == "math":
            body.append(display_math_xml(block.text) or paragraph_xml(block.text))
        elif block.kind == "rule":
            border = '<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="A6A6A6"/></w:pBdr>'
            body.append(f"<w:p>{ppr_xml(pBdr=border)}</w:p>")
        else:
            # 表题（居中的加粗行）要紧跟表格，否则表格被挤到下一页时表题会单独留在页尾
            next_is_table = index + 1 < len(blocks) and blocks[index + 1].kind == "table"
            body.append(paragraph_xml(block.text, center=block.center, keep_next=next_is_table))
    sect = (
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
        f'<w:pgMar w:top="{active_profile()["margins"]["top"]}"'
        f' w:right="{active_profile()["margins"]["right"]}"'
        f' w:bottom="{active_profile()["margins"]["bottom"]}"'
        f' w:left="{active_profile()["margins"]["left"]}"'
        f' w:header="{active_profile()["margins"]["header"]}"'
        f' w:footer="{active_profile()["margins"]["footer"]}" w:gutter="0"/>'
        '<w:footerReference w:type="default" r:id="rIdFooter"/></w:sectPr>'
    )
    body.append(sect)
    head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    namespaces = f'xmlns:wp="{WP_NS}" xmlns:a="{A_NS}" xmlns:pic="{PIC_NS}" xmlns:m="{M_NS}"'
    return (
        f'{head}<w:document xmlns:w="{W_NS}" xmlns:r="{R_NS}" {namespaces}>'
        f'<w:body>{"".join(body)}</w:body></w:document>'
    )


def styles_xml() -> str:
    profile = active_profile()

    def style(
        sid: str,
        name: str,
        *,
        ea: str = BODY_EA_FONT,
        latin: str = BODY_LATIN_FONT,
        size: int = 0,
        bold: bool = False,
        ppr: str = "",
    ) -> str:
        head = f'<w:style w:type="paragraph" w:styleId="{sid}"><w:name w:val="{name}"/>'
        head += '<w:basedOn w:val="Normal"/><w:qFormat/>'
        size = size or profile["body_size"]
        rpr = rpr_xml(
            rFonts=f'<w:rFonts w:ascii="{latin}" w:hAnsi="{latin}" w:eastAsia="{ea}"/>',
            b="<w:b/>" if bold else "",
            sz=f'<w:sz w:val="{size}"/><w:szCs w:val="{size}"/>',
        )
        return f"{head}{ppr}{rpr}</w:style>"

    body_size = profile["body_size"]
    body_after = profile["body_after"]
    body_line = profile["body_line"]
    defaults = (
        "<w:docDefaults>"
        f"<w:rPrDefault>{rpr_xml(rFonts=BODY_DEFAULTS_RFONTS, sz=f'<w:sz w:val=\"{body_size}\"/><w:szCs w:val=\"{body_size}\"/>')}</w:rPrDefault>"
        f"<w:pPrDefault>{ppr_xml(spacing=f'<w:spacing w:after=\"{body_after}\" w:line=\"{body_line}\" w:lineRule=\"auto\"/>')}</w:pPrDefault>"
        "</w:docDefaults>"
    )
    code_ind = profile.get("code_ind", 240)
    code_shd = (
        f'<w:shd w:val="clear" w:color="auto" w:fill="{profile["code_shade"]}"/>'
        if profile.get("code_shade")
        else ""
    )
    normal = (
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
        '<w:name w:val="Normal"/><w:qFormat/></w:style>'
    )

    def heading_style(level: int) -> str:
        ea = profile["h1_ea"] if level == 1 else profile["h2_ea"] if level == 2 else profile["h3_ea"]
        align = profile["h1_align"] if level == 1 else "left"
        size = {1: profile["h1_size"], 2: profile["h2_size"],
                3: profile["h3_size"]}.get(level, profile["h4_size"])
        gap = profile.get("head_space", 156)
        return style(
            f"Heading{level}",
            f"heading {level}",
            ea=ea,
            latin=profile.get("head_latin", HEAD_LATIN_FONT),
            size=size,
            bold=True,
            ppr=ppr_xml(
                spacing=f'<w:spacing w:before="{gap}" w:after="{gap}"/>',
                jc=f'<w:jc w:val="{align}"/>',
            ),
        )

    parts = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        f'<w:styles xmlns:w="{W_NS}">',
        defaults,
        normal,
        heading_style(1),
        heading_style(2),
        heading_style(3),
        heading_style(4),
        style("ListParagraph", "List Paragraph", ppr=ppr_xml(spacing='<w:spacing w:after="40"/>')),
        style("CodeBlock", "Code Block", ea=CODE_FONT, latin=CODE_FONT,
              size=profile.get("code_size", 18),
              ppr=ppr_xml(shd=code_shd, ind=f'<w:ind w:left="{code_ind}"/>')),
        style("QuoteBlock", "Quote Block", size=20, ppr=ppr_xml(
            pBdr='<w:pBdr><w:left w:val="single" w:sz="18" w:space="6" w:color="BFBFBF"/></w:pBdr>',
            ind='<w:ind w:left="360"/>',
        )),
        # 目录域更新后的条目样式（Word 按 TOC1/TOC2/TOC3 套用；缩进与参考论文一致）
        style("TOC1", "toc 1", bold=True, ppr=ppr_xml(spacing='<w:spacing w:line="360" w:lineRule="auto"/>')),
        style("TOC2", "toc 2", ppr=ppr_xml(spacing='<w:spacing w:line="360" w:lineRule="auto"/>',
                                          ind='<w:ind w:left="420"/>')),
        style("TOC3", "toc 3", ppr=ppr_xml(spacing='<w:spacing w:line="360" w:lineRule="auto"/>',
                                          ind='<w:ind w:left="840"/>')),
        "</w:styles>",
    ]
    return "".join(parts)


def numbering_xml() -> str:
    parts = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', f'<w:numbering xmlns:w="{W_NS}">']
    num_id = 1
    for level in range(LIST_LEVELS):
        indent = 420 + level * 420
        for ordered in (False, True):
            aid = num_id
            fmt = "decimal" if ordered else "bullet"
            text = f'<w:lvlText w:val="%{level + 1}."/>' if ordered else '<w:lvlText w:val="•"/>'
            parts.append(
                f'<w:abstractNum w:abstractNumId="{aid}"><w:multiLevelType w:val="multilevel"/>'
                f'<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/>{text}'
                f'<w:pPr><w:ind w:left="{indent}" w:hanging="420"/></w:pPr></w:lvl></w:abstractNum>'
            )
            num_id += 1
    num_id = 1
    for _level in range(LIST_LEVELS):
        for _ordered in (False, True):
            parts.append(f'<w:num w:numId="{num_id}"><w:abstractNumId w:val="{num_id}"/></w:num>')
            num_id += 1
    # 有序列表按「每段连续列表」单独编号：新增一批 num 实例，各自从 1 重新计数，
    # 否则整篇文档共用一个计数器，第二段列表会接着上一段继续编号（1、2 之后直接 6、7）。
    parts.append(
        '<w:abstractNum w:abstractNumId="900"><w:multiLevelType w:val="singleLevel"/>'
        '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
        '<w:lvlText w:val="%1."/><w:pPr><w:ind w:left="420" w:hanging="420"/></w:pPr></w:lvl></w:abstractNum>'
    )
    for extra in range(ORDERED_LIST_SLOTS):
        parts.append(f'<w:num w:numId="{ORDERED_LIST_BASE + extra}"><w:abstractNumId w:val="900"/></w:num>')
    parts.append("</w:numbering>")
    return "".join(parts)


def content_types_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="png" ContentType="image/png"/>'
        '<Default Extension="jpg" ContentType="image/jpeg"/>'
        '<Default Extension="jpeg" ContentType="image/jpeg"/>'
        f'<Override PartName="/word/document.xml" ContentType="{CONTENT_TYPE_DOCUMENT}"/>'
        f'<Override PartName="/word/styles.xml" ContentType="{CONTENT_TYPE_STYLES}"/>'
        f'<Override PartName="/word/numbering.xml" ContentType="{CONTENT_TYPE_NUMBERING}"/>'
        f'<Override PartName="/word/footer1.xml" ContentType="{CONTENT_TYPE_FOOTER}"/>'
        "</Types>"
    )


def package_rels_xml() -> str:
    head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    root = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    item = f'<Relationship Id="rId1" Type="{OFFICE_DOC_REL}officeDocument" Target="word/document.xml"/>'
    return f"{head}{root}{item}</Relationships>"


def document_rels_xml(images: dict[str, Image] | None = None) -> str:
    head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    root = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    styles = f'<Relationship Id="rId1" Type="{OFFICE_DOC_REL}styles" Target="styles.xml"/>'
    numbering = f'<Relationship Id="rId2" Type="{OFFICE_DOC_REL}numbering" Target="numbering.xml"/>'
    footer = f'<Relationship Id="rIdFooter" Type="{OFFICE_DOC_REL}footer" Target="footer1.xml"/>'
    media = "".join(
        f'<Relationship Id="{image.rid}" Type="{OFFICE_DOC_REL}image" Target="media/{image.filename}"/>'
        for image in (images or {}).values()
    )
    return f"{head}{root}{styles}{numbering}{footer}{media}</Relationships>"


def core_xml(title: str, *, creator: str = "AutoMM") -> str:
    from datetime import datetime

    stamp = datetime.now().strftime("%Y-%m-%dT%H:%M:%SZ")
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="{CP_NS}" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f"<dc:title>{esc(title)}</dc:title><dc:creator>{esc(creator)}</dc:creator>"
        f"<cp:lastModifiedBy>{esc(creator)}</cp:lastModifiedBy>"
        f'<dcterms:created xsi:type="dcterms:W3CDTF">{stamp}</dcterms:created>'
        f'<dcterms:modified xsi:type="dcterms:W3CDTF">{stamp}</dcterms:modified>'
        "</cp:coreProperties>"
    )


# --------------------------------------------------------------------------- 对外接口


def write_docx(
    markdown: str,
    target: Path,
    *,
    title: str = "",
    with_toc: bool = True,
    base_dir: Path | None = None,
    with_page_number: bool = True,
    add_toc: bool = False,
    profile: str = "",
) -> Path:
    """把 Markdown 文本渲染成 .docx 并写入 target。

    ``base_dir`` 用于解析 ``![图题](相对路径.png)``：给出该目录后，图片会真正嵌入文档
    （按页面宽高上限等比缩放）；不给或文件缺失时退化为一行「[缺图]」说明。
    ``with_page_number`` 决定是否加页脚居中页码域。
    ``profile`` 选择版式档（``academic``），决定字号、标题字体、
    行距与页边距；不传则沿用上一次设置的档位。
    """
    if profile:
        set_profile(profile)
    blocks = apply_center_markers(parse_markdown(markdown))
    images = collect_images(blocks, base_dir)
    target.parent.mkdir(parents=True, exist_ok=True)
    document = document_xml_with_images(blocks, images, with_toc=with_toc, base_dir=base_dir, add_toc=add_toc)
    if not with_page_number:
        document = document.replace('<w:footerReference w:type="default" r:id="rIdFooter"/>', "")
    parts = {
        "[Content_Types].xml": content_types_xml(),
        "_rels/.rels": package_rels_xml(),
        "docProps/core.xml": core_xml(title or target.stem),
        "word/document.xml": document,
        "word/styles.xml": styles_xml(),
        "word/numbering.xml": numbering_xml(),
        "word/_rels/document.xml.rels": document_rels_xml(images),
    }
    if with_page_number:
        parts["word/footer1.xml"] = footer_xml()
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as package:
        for name, payload in parts.items():
            info = zipfile.ZipInfo(name, date_time=ZIP_TIMESTAMP)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            package.writestr(info, payload.encode("utf-8"))
        for image in images.values():
            info = zipfile.ZipInfo(f"word/media/{image.filename}", date_time=ZIP_TIMESTAMP)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            package.writestr(info, image.source.read_bytes())
    return target


def docx_block_stats(markdown: str) -> dict[str, int]:
    """给自检用：统计各类型块数量，便于断言解析没有整体退化成段落。"""
    stats: dict[str, int] = {}
    for block in parse_markdown(markdown):
        stats[block.kind] = stats.get(block.kind, 0) + 1
    return stats

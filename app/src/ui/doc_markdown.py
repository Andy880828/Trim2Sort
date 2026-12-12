"""Markdown 轉 Qt 富文字 HTML (說明視窗專用)

Markdown to Qt rich-text HTML for the document viewer.

為什麼自己轉: QTextDocument.setMarkdown 匯入後表格沒有框線與儲存格內距、引言區塊沒有底色與框,
全部沒有辦法從樣式表控制; 轉成 HTML 才能用儲存格的邊框、底色與內距畫出想要的版面。
只支援 README、CHANGELOG、ARCHITECTURE 用到的語法: 標題、段落、有序與無序清單 (可巢狀、
項目內可有段落與程式碼)、表格、引言、圍欄程式碼、水平線, 行內的程式碼、粗體、斜體、連結與網址。
顏色、字級與間距全部取自 tokens。
"""

from dataclasses import dataclass
import html
import re
import unicodedata

from src.ui import tokens
from src.ui.tokens import SIZE, SPACE, TYPE

# 引言區塊左側的圖示在 QTextDocument 內的資源名稱 (說明視窗登錄實際的圖片)
QUOTE_ICON_RESOURCE = "doc-icon:warn"
# 行內程式碼前後多出一點底色: 用小字級的不間斷空白 (一般空白在區塊開頭會被排版吃掉, 底色就只剩一邊)
CODE_PAD = '<span style="font-size: 5px;">&nbsp;</span>'


@dataclass(frozen=True)
class Heading:
    """文件的一個標題: 層級 (1-6)、純文字 (去掉行內標記)、錨點代號"""

    level: int
    text: str
    slug: str


@dataclass(frozen=True)
class RenderedDocument:
    """轉換結果: HTML 與依出現順序排列的所有標題"""

    html: str
    headings: tuple[Heading, ...]


def mono_family_css() -> str:
    """等寬字型的 CSS font-family 值 (tokens.MONO_FAMILIES)"""
    return ", ".join(f'"{name}"' for name in tokens.MONO_FAMILIES)


def default_stylesheet() -> str:
    """文件層級的預設樣式表 (QTextDocument.setDefaultStyleSheet): 標題、段落、清單與行內元素

    表格、程式碼區塊與引言的外框要逐格指定, 寫在轉出的 HTML 裡 (見 _table、_code_block、_quote)。
    """
    body = TYPE["doc_body"]
    h1, h2, h3, h4 = TYPE["doc_h1"], TYPE["doc_h2"], TYPE["doc_h3"], TYPE["doc_h4"]
    mono = TYPE["mono"]
    return (
        f"body {{ color: {tokens.INK}; font-size: {body.px}px; }}"
        f"h1 {{ font-size: {h1.px}px; font-weight: 700; margin-top: 0px;"
        f" margin-bottom: {SPACE['md']}px; }}"
        f"h2 {{ font-size: {h2.px}px; font-weight: 700; margin-top: {SIZE['doc_h2_gap']}px;"
        f" margin-bottom: {SPACE['md']}px; }}"
        f"h3 {{ font-size: {h3.px}px; font-weight: 700; margin-top: {SPACE['xxl']}px;"
        f" margin-bottom: {SPACE['sm']}px; }}"
        f"h4, h5, h6 {{ font-size: {h4.px}px; font-weight: 700; margin-top: {SPACE['lg']}px;"
        f" margin-bottom: {SPACE['xs']}px; }}"
        f"p {{ margin-top: {SPACE['xs']}px; margin-bottom: {SPACE['sm']}px;"
        f" line-height: {SIZE['doc_line_pct']}%; }}"
        f"ul, ol {{ margin-top: {SPACE['xs']}px; margin-bottom: {SPACE['sm']}px; }}"
        f"li {{ margin-top: {SPACE['xs']}px; margin-bottom: {SPACE['xs']}px;"
        f" line-height: {SIZE['doc_line_pct']}%; }}"
        f"b {{ font-weight: 700; }}"
        f"a {{ color: {tokens.INK}; text-decoration: underline; }}"
        f"code {{ font-family: {mono_family_css()}; font-size: {mono.px}px;"
        f" color: {tokens.INK}; background-color: {tokens.RAISED}; }}"
    )


# --- 行內 ---

_CODE_SPAN = re.compile(r"(?<!`)(`+)(?!`)(.+?)(?<!`)\1(?!`)")
_LINK = re.compile(r"\[([^\]]+)\]\(([^)\s]+)\)")
_BARE_URL = re.compile(r"(?<![\"'>=\w/])(https?://[^\s<>\x00]+)")
_BOLD = re.compile(r"\*\*(?=\S)(.+?)(?<=\S)\*\*")
_ITALIC = re.compile(r"(?<![*\w])\*(?=[^\s*])(.+?)(?<=[^\s*])\*(?![*\w])")
_URL_TRAILING = (
    ".,;:!?)]}"
    + "".join(  # 網址後面緊接的標點不算網址的一部分 (含全形的句號、逗號、分號、冒號、驚嘆號、問號、右括號)
        chr(code) for code in (0x3002, 0xFF0C, 0xFF1B, 0xFF1A, 0xFF01, 0xFF1F, 0xFF09)
    )
)


def _bare_url(match: re.Match[str]) -> str:
    url = match.group(1)
    trailing = ""
    while url and url[-1] in _URL_TRAILING:
        trailing = url[-1] + trailing
        url = url[:-1]
    return f'<a href="{url}">{url}</a>{trailing}'


def inline_html(text: str) -> str:
    """一段文字的行內標記轉 HTML; 程式碼片段先抽出來, 避免裡面的符號被當成標記"""
    spans: list[str] = []

    def stash(match: re.Match[str]) -> str:
        code = html.escape(match.group(2).strip(), quote=False)
        spans.append(f"<code>{CODE_PAD}{code}{CODE_PAD}</code>")
        return f"\x00{len(spans) - 1}\x00"

    text = _CODE_SPAN.sub(stash, text)
    text = html.escape(text, quote=False)
    text = _LINK.sub(lambda m: f'<a href="{html.escape(m.group(2))}">{m.group(1)}</a>', text)
    text = _BARE_URL.sub(_bare_url, text)
    text = _BOLD.sub(r"<b>\1</b>", text)
    text = _ITALIC.sub(r"<i>\1</i>", text)
    return re.sub(r"\x00(\d+)\x00", lambda m: spans[int(m.group(1))], text)


def plain_text(text: str) -> str:
    """去掉行內標記後的純文字 (標題用於目錄與搜尋)"""
    text = _CODE_SPAN.sub(lambda m: m.group(2).strip(), text)
    text = _LINK.sub(r"\1", text)
    text = _BOLD.sub(r"\1", text)
    return _ITALIC.sub(r"\1", text)


def make_slug(text: str) -> str:
    """標題的錨點代號 (GitHub 的規則: 小寫、去掉標點、空白換成連字號; 中文字保留)"""
    kept = "".join(
        ch for ch in text.lower() if ch.isalnum() or ch in " -_" or unicodedata.category(ch) == "Lo"
    )
    return kept.strip().replace(" ", "-")


def _is_wide(ch: str) -> bool:
    return unicodedata.east_asian_width(ch) in "WF"


def _join_lines(lines: list[str]) -> str:
    """同一段落的多行接成一行: 兩側是全形字時不補空白 (中文換行不該變成空格)"""
    result = lines[0].strip()
    for line in lines[1:]:
        line = line.strip()
        if result and line and not (_is_wide(result[-1]) or _is_wide(line[0])):
            result += " "
        result += line
    return result


# --- 區塊 ---

_FENCE = re.compile(r"^(\s{0,3})(`{3,}|~{3,})\s*([^`\s]*)\s*$")
_HEADING = re.compile(r"^\s{0,3}(#{1,6})\s+(.+?)\s*#*\s*$")
_HR = re.compile(r"^\s{0,3}([-*_])(?:\s*\1){2,}\s*$")
_QUOTE = re.compile(r"^\s{0,3}>\s?(.*)$")
_LIST = re.compile(r"^(\s*)([-*+]|\d{1,9}[.)])(\s+)(\S.*)?$")
_TABLE_SEP = re.compile(r"^\s*\|?\s*:?-{1,}:?\s*(\|\s*:?-{1,}:?\s*)*\|?\s*$")


@dataclass
class _Block:
    kind: str  # "p" 段落 (html 是行內內容)、"other" 完整的區塊 HTML
    html: str


def _split_row(line: str) -> list[str]:
    """表格列切成儲存格: 反引號內與 \\| 的直線不算分隔"""
    cells: list[str] = []
    current: list[str] = []
    in_code = False
    i = 0
    stripped = line.strip()
    if stripped.startswith("|"):
        stripped = stripped[1:]
    if stripped.endswith("|") and not stripped.endswith("\\|"):
        stripped = stripped[:-1]
    while i < len(stripped):
        ch = stripped[i]
        if ch == "\\" and i + 1 < len(stripped) and stripped[i + 1] == "|":
            current.append("|")
            i += 2
            continue
        if ch == "`":
            in_code = not in_code
        if ch == "|" and not in_code:
            cells.append("".join(current).strip())
            current = []
        else:
            current.append(ch)
        i += 1
    cells.append("".join(current).strip())
    return cells


def _starts_block(line: str, next_line: str | None) -> bool:
    """這一行是不是另一種區塊的開頭 (段落到此為止)"""
    return bool(
        _FENCE.match(line)
        or _HEADING.match(line)
        or _HR.match(line)
        or _QUOTE.match(line)
        or _LIST.match(line)
        or (next_line is not None and "|" in line and _TABLE_SEP.match(next_line))
    )


def _heading_html(level: int, text: str, slug: str) -> str:
    return f'<h{level} id="{slug}">{inline_html(text)}</h{level}>'


def _cell_box(
    inner: str,
    *,
    background: str,
    border: str,
    padding: str,
    extra: str = "",
) -> str:
    """一格的框: 底色、外框與內距 (單格表格用來做引言與程式碼區塊)"""
    one = f"{SIZE['border']}px solid {border}"
    return (
        f'<td style="background-color: {background}; border-top: {one}; border-bottom: {one};'
        f' border-left: {one}; border-right: {one}; padding: {padding};{extra}">{inner}</td>'
    )


def _boxed(td: str) -> str:
    return (
        f'<table width="100%" cellspacing="0" cellpadding="0" style="margin-top: {SPACE["xs"]}px;'
        f' margin-bottom: {SPACE["md"]}px;"><tr>{td}</tr></table>'
    )


def _code_block(code: str) -> str:
    mono = TYPE["mono"]
    pad = f"{SPACE['md']}px"
    inner = (
        f'<pre style="margin: 0px; font-family: {mono_family_css()}; font-size: {mono.px}px;'
        f' color: {tokens.TEXT_MUTED}; white-space: pre-wrap;">{html.escape(code, quote=False)}</pre>'
    )
    return _boxed(_cell_box(inner, background=tokens.LOG_BG, border=tokens.EDGE, padding=pad))


def _quote(inner: str) -> str:
    """引言: 警告色的淡底加細框, 左側放圖示 (不只是一條側邊線)"""
    one = f"{SIZE['border']}px solid {tokens.WARNING_EDGE}"
    icon = SIZE["icon"]
    common = (
        f"background-color: {tokens.WARNING_BG}; border-top: {one}; border-bottom: {one};"
        f" vertical-align: top;"
    )
    icon_cell = (
        f'<td width="{icon + SPACE["md"] + SPACE["sm"]}" style="{common} border-left: {one};'
        f' padding: {SPACE["md"]}px 0px {SPACE["md"]}px {SPACE["md"]}px;">'
        f'<img src="{QUOTE_ICON_RESOURCE}" width="{icon}" height="{icon}" /></td>'
    )
    text_cell = (
        f'<td style="{common} border-right: {one}; padding: {SPACE["xs"]}px {SPACE["lg"]}px'
        f' {SPACE["xs"]}px {SPACE["xs"]}px;">{inner}</td>'
    )
    return _boxed(icon_cell + text_cell)


def _table(header: list[str], rows: list[list[str]]) -> str:
    """表格: 表頭 faint 小字、列與列之間細線、外框一圈, 不用斑馬紋"""
    columns = len(header)
    edge = f"{SIZE['border']}px solid {tokens.EDGE}"
    sep = f"{SIZE['border']}px solid {tokens.SEP}"
    pad = f"{SPACE['sm'] - 2}px {SPACE['md'] - 2}px"
    out = [
        f'<table width="100%" cellspacing="0" cellpadding="0" style="margin-top: {SPACE["xs"]}px;'
        f' margin-bottom: {SPACE["md"]}px;">'
    ]
    all_rows = [header, *rows]
    for r, row in enumerate(all_rows):
        out.append("<tr>")
        cells = [*row, *[""] * (columns - len(row))][:columns]
        for c, cell in enumerate(cells):
            is_head = r == 0
            style = [f"padding: {pad};", "vertical-align: top;"]
            if is_head:
                style.append(f"background-color: {tokens.PANEL};")
                style.append(f"border-top: {edge};")
            style.append(f"border-bottom: {edge if r == len(all_rows) - 1 else sep};")
            if c == 0:
                style.append(f"border-left: {edge};")
            if c == columns - 1:
                style.append(f"border-right: {edge};")
            text = inline_html(cell)
            if is_head:
                head = TYPE["meta"]
                text = f'<span style="font-size: {head.px}px; color: {tokens.TEXT_FAINT};">{text}</span>'
            else:
                body = TYPE["feedback"]
                text = f'<span style="font-size: {body.px}px;">{text}</span>'
            out.append(f'<td style="{" ".join(style)}">{text}</td>')
        out.append("</tr>")
    out.append("</table>")
    return "".join(out)


class _Parser:
    def __init__(self) -> None:
        self.headings: list[Heading] = []
        self._seen: dict[str, int] = {}

    def _slug(self, text: str) -> str:
        base = make_slug(text) or "section"
        count = self._seen.get(base, 0)
        self._seen[base] = count + 1
        return base if count == 0 else f"{base}-{count}"

    def blocks(self, lines: list[str]) -> list[_Block]:
        out: list[_Block] = []
        i = 0
        while i < len(lines):
            line = lines[i]
            next_line = lines[i + 1] if i + 1 < len(lines) else None
            if not line.strip():
                i += 1
                continue
            fence = _FENCE.match(line)
            if fence:
                i = self._take_fence(lines, i, fence, out)
                continue
            heading = _HEADING.match(line)
            if heading:
                level, raw = len(heading.group(1)), heading.group(2)
                slug = self._slug(plain_text(raw))
                self.headings.append(Heading(level, plain_text(raw), slug))
                out.append(_Block("other", _heading_html(level, raw, slug)))
                i += 1
                continue
            if _HR.match(line):
                out.append(_Block("other", self._rule()))
                i += 1
                continue
            if next_line is not None and "|" in line and _TABLE_SEP.match(next_line):
                i = self._take_table(lines, i, out)
                continue
            if _QUOTE.match(line):
                i = self._take_quote(lines, i, out)
                continue
            if _LIST.match(line):
                i = self._take_list(lines, i, out)
                continue
            i = self._take_paragraph(lines, i, out)
        return out

    @staticmethod
    def _rule() -> str:
        return (
            f'<table width="100%" cellspacing="0" cellpadding="0" style="margin-top: {SPACE["lg"]}px;'
            f' margin-bottom: {SPACE["lg"]}px;"><tr><td style="border-top: {SIZE["border"]}px solid'
            f' {tokens.EDGE}; font-size: 1px;"></td></tr></table>'
        )

    @staticmethod
    def _take_fence(lines: list[str], start: int, fence: re.Match[str], out: list[_Block]) -> int:
        indent = len(fence.group(1))
        marker = fence.group(2)
        body: list[str] = []
        i = start + 1
        while i < len(lines):
            closing = lines[i].strip()
            if closing.startswith(marker[0] * len(marker)) and set(closing) == {marker[0]}:
                i += 1
                break
            body.append(lines[i][indent:] if lines[i][:indent].strip() == "" else lines[i].lstrip())
            i += 1
        out.append(_Block("other", _code_block("\n".join(body))))
        return i

    @staticmethod
    def _take_table(lines: list[str], start: int, out: list[_Block]) -> int:
        header = _split_row(lines[start])
        i = start + 2
        rows: list[list[str]] = []
        while i < len(lines) and lines[i].strip() and "|" in lines[i]:
            rows.append(_split_row(lines[i]))
            i += 1
        out.append(_Block("other", _table(header, rows)))
        return i

    def _take_quote(self, lines: list[str], start: int, out: list[_Block]) -> int:
        inner: list[str] = []
        i = start
        while i < len(lines):
            match = _QUOTE.match(lines[i])
            if match:
                inner.append(match.group(1))
            elif lines[i].strip() and inner and inner[-1].strip():
                inner.append(lines[i])  # 沒有 > 的接續行
            else:
                break
            i += 1
        out.append(_Block("other", _quote(self._render(self.blocks(inner), tight=False))))
        return i

    def _take_list(self, lines: list[str], start: int, out: list[_Block]) -> int:
        first = _LIST.match(lines[start])
        assert first is not None
        base_indent = len(first.group(1).expandtabs(4))
        ordered = first.group(2)[0].isdigit()
        number = int(first.group(2)[:-1]) if ordered else 1
        items: list[list[str]] = []
        i = start
        while i < len(lines):
            match = _LIST.match(lines[i])
            if not match or len(match.group(1).expandtabs(4)) != base_indent:
                break
            if match.group(2)[0].isdigit() != ordered:
                break
            content_indent = base_indent + len(match.group(2)) + len(match.group(3))
            item = [match.group(4) or ""]
            i += 1
            while i < len(lines):
                line = lines[i]
                if not line.strip():
                    # 空行之後仍縮排到內容位置才屬於這個項目
                    j = i
                    while j < len(lines) and not lines[j].strip():
                        j += 1
                    if j < len(lines) and len(lines[j]) - len(lines[j].lstrip()) >= content_indent:
                        item.extend([""] * (j - i))
                        i = j
                        continue
                    break
                indent = len(line) - len(line.lstrip())
                if indent >= content_indent:
                    item.append(line[content_indent:])
                elif not _starts_block(line, None) and item[-1].strip():
                    item.append(line.strip())  # 沒有縮排的接續行
                else:
                    break
                i += 1
            items.append(item)
            while i < len(lines) and not lines[i].strip():
                if i + 1 < len(lines) and _LIST.match(lines[i + 1]):
                    i += 1  # 項目之間的空行
                else:
                    break
        tag = "ol" if ordered else "ul"
        attr = f' start="{number}"' if ordered and number != 1 else ""
        body = "".join(f"<li>{self._render(self.blocks(item), tight=True)}</li>" for item in items)
        out.append(_Block("other", f"<{tag}{attr}>{body}</{tag}>"))
        return i

    @staticmethod
    def _take_paragraph(lines: list[str], start: int, out: list[_Block]) -> int:
        collected = [lines[start]]
        i = start + 1
        while i < len(lines) and lines[i].strip():
            next_line = lines[i + 1] if i + 1 < len(lines) else None
            if _starts_block(lines[i], next_line):
                break
            collected.append(lines[i])
            i += 1
        out.append(_Block("p", inline_html(_join_lines(collected))))
        return i

    @staticmethod
    def _render(blocks: list[_Block], *, tight: bool) -> str:
        """區塊串成 HTML; 緊湊清單項目的第一個段落直接放在 <li> 裡 (不加段落間距)"""
        parts: list[str] = []
        for index, block in enumerate(blocks):
            if block.kind == "p":
                parts.append(block.html if tight and index == 0 else f"<p>{block.html}</p>")
            else:
                parts.append(block.html)
        return "".join(parts)


def render(markdown: str) -> RenderedDocument:
    """Markdown 全文轉成 HTML 並列出所有標題"""
    parser = _Parser()
    blocks = parser.blocks(markdown.replace("\r\n", "\n").replace("\r", "\n").split("\n"))
    body = parser._render(blocks, tight=False)
    return RenderedDocument(f"<html><body>{body}</body></html>", tuple(parser.headings))

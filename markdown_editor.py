#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
MarkdownPad —— 桌面版 Markdown 编辑器（单文件，Python + PySide6）

运行方式：
    pip install PySide6          # 必需
    pip install pygments         # 可选，代码块在预览中语法高亮
    python markdown_editor.py [文件.md]

模块结构（均在本文件内）：
    1. Deserializer / Parser   MarkdownParser、InlineParser、MarkdownIO.read
       Markdown 文本 -> AST（支持 CommonMark 主体 + GFM 表格/任务列表/删除线/自动链接、
       Front Matter、引用式链接、内嵌 HTML）
    2. Serializer / Generator  MarkdownSerializer（AST -> 规范化 Markdown）、
       HtmlRenderer（AST -> HTML，Qt 预览版 / 网页导出版）、MarkdownIO.write
    3. 编辑体验   MarkdownEditor（行号、当前行高亮、自动补全 /命令、括号配对、
       列表续写、Tab 缩进、快捷格式化、粘贴/拖入图片）、MarkdownHighlighter（语法高亮）
    4. 预览体验   PreviewBrowser（图片本地/网络/data URI、表格完整渲染）、
       基于源码行锚点的双栏精确同步滚动
"""
from __future__ import annotations

import base64
import html as _html
import mimetypes
import os
import re
import string
import sys
import unicodedata
import urllib.parse
from dataclasses import dataclass, field
from datetime import datetime
from typing import Dict, List, Optional, Tuple

APP_NAME = "MarkdownPad"
APP_VERSION = "1.0"

# ======================================================================
#  第一部分：AST 节点定义
# ======================================================================


@dataclass
class Node:
    line: int = 0        # 起始行（0 基）
    end_line: int = 0    # 结束行（含）


@dataclass
class Document(Node):
    children: List[Node] = field(default_factory=list)
    refs: Dict[str, Tuple[str, str]] = field(default_factory=dict)


@dataclass
class FrontMatter(Node):
    raw: str = ""


@dataclass
class Heading(Node):
    level: int = 1
    inlines: List["Inline"] = field(default_factory=list)


@dataclass
class Paragraph(Node):
    inlines: List["Inline"] = field(default_factory=list)


@dataclass
class CodeBlock(Node):
    code: str = ""
    info: str = ""
    fenced: bool = True

    @property
    def lang(self) -> str:
        return self.info.split()[0] if self.info.strip() else ""


@dataclass
class BlockQuote(Node):
    children: List[Node] = field(default_factory=list)


@dataclass
class ListItem(Node):
    children: List[Node] = field(default_factory=list)
    checked: Optional[bool] = None


@dataclass
class ListBlock(Node):
    ordered: bool = False
    start: int = 1
    delim: str = "."
    loose: bool = False
    items: List[ListItem] = field(default_factory=list)


@dataclass
class ThematicBreak(Node):
    pass


@dataclass
class Table(Node):
    header: List[List["Inline"]] = field(default_factory=list)
    aligns: List[Optional[str]] = field(default_factory=list)  # left/right/center/None
    rows: List[List[List["Inline"]]] = field(default_factory=list)


@dataclass
class HtmlBlock(Node):
    raw: str = ""


@dataclass
class LinkDef(Node):
    label: str = ""
    url: str = ""
    title: str = ""


# ---- 行内节点 ----
@dataclass
class Inline:
    pass


@dataclass
class Text(Inline):
    text: str = ""
    raw: str = ""


@dataclass
class Code(Inline):
    text: str = ""


@dataclass
class Emph(Inline):
    children: List[Inline] = field(default_factory=list)
    marker: str = "*"


@dataclass
class Strong(Inline):
    children: List[Inline] = field(default_factory=list)
    marker: str = "**"


@dataclass
class Strike(Inline):
    children: List[Inline] = field(default_factory=list)


@dataclass
class Link(Inline):
    children: List[Inline] = field(default_factory=list)
    url: str = ""
    title: str = ""
    auto: str = ""   # "" | "angle" | "bare"
    src: str = ""    # 引用式链接的原始写法（序列化时原样输出）


@dataclass
class Image(Inline):
    alt: str = ""
    url: str = ""
    title: str = ""
    src: str = ""


@dataclass
class LineBreak(Inline):
    style: str = "spaces"   # spaces | backslash


@dataclass
class SoftBreak(Inline):
    pass


@dataclass
class HtmlInline(Inline):
    raw: str = ""


# ======================================================================
#  第二部分：Deserializer —— Markdown 解析器
# ======================================================================

PUNCT = set(string.punctuation)

FENCE_RE = re.compile(r"^( {0,3})(`{3,}|~{3,})(.*)$")
ATX_RE = re.compile(r"^ {0,3}(#{1,6})(?:[ \t]+(.*?))?(?:[ \t]+#+)?[ \t]*$")
HR_RE = re.compile(r"^ {0,3}([-*_])(?:[ \t]*\1){2,}[ \t]*$")
BQ_RE = re.compile(r"^ {0,3}> ?")
LIST_RE = re.compile(r"^( {0,3})([-+*]|\d{1,9}[.)])( +|$)")
SETEXT_RE = re.compile(r"^ {0,3}(=+|-+)[ \t]*$")
TABLE_DELIM_RE = re.compile(
    r"^ {0,3}\|?[ \t]*:?-+:?[ \t]*(?:\|[ \t]*:?-+:?[ \t]*)*\|?[ \t]*$")
HTML_BLOCK_RE = re.compile(
    r"^ {0,3}<(?:!--|/?(?:address|article|aside|blockquote|details|dialog|div|dl|dt|dd|"
    r"figure|figcaption|footer|header|hr|h[1-6]|iframe|li|main|nav|ol|p|section|summary|"
    r"table|tbody|thead|tr|td|th|ul|center|pre|video|audio|picture|img)(?=[\s/>]|$))",
    re.I)
LINKDEF_RE = re.compile(
    r"""^ {0,3}\[([^\]]+)\]:[ \t]*(<[^>]*>|\S+)(?:[ \t]+("[^"]*"|'[^']*'|\([^)]*\)))?[ \t]*$""")
TASK_RE = re.compile(r"^\[([ xX])\][ \t]+")
ENTITY_RE = re.compile(r"&(?:#\d{1,7}|#[xX][0-9a-fA-F]{1,6}|[A-Za-z][A-Za-z0-9]{1,31});")
AUTOLINK_RE = re.compile(r"<([A-Za-z][A-Za-z0-9+.\-]{1,31}:[^\s<>]*)>")
EMAIL_RE = re.compile(r"<([^@\s<>]+@[^@\s<>]+\.[A-Za-z]{2,})>")
INLINE_HTML_RE = re.compile(
    r"<!--.*?-->|</?(?:br|kbd|sub|sup|u|mark|b|i|em|strong|small|del|ins|span|a|img|code|abbr)"
    r"(?:\s[^<>]*)?/?>", re.I | re.S)
BARE_URL_RE = re.compile(r"https?://[^\s<]+", re.I)


def _expand_leading_tabs(line: str) -> str:
    if "\t" not in line:
        return line
    m = re.match(r"^[ \t]+", line)
    if not m:
        return line
    lead = m.group(0).replace("\t", "    ")
    return lead + line[m.end():]


class InlineParser:
    """行内语法解析：强调、代码、链接、图片、自动链接、转义、实体、换行……"""

    def __init__(self, refs: Optional[Dict[str, Tuple[str, str]]] = None):
        self.refs = refs or {}

    # -------- 公共入口 --------
    def parse(self, s: str, allow_links: bool = True) -> List[Inline]:
        nodes: List[Inline] = []
        tb: List[str] = []   # 文本缓冲（显示用）
        tr: List[str] = []   # 原文缓冲（序列化用）
        i, n = 0, len(s)

        def flush():
            if tb or tr:
                nodes.append(Text("".join(tb), "".join(tr)))
                tb.clear()
                tr.clear()

        def lit(ch: str):
            tb.append(ch)
            tr.append(ch)

        while i < n:
            c = s[i]
            # 转义
            if c == "\\":
                if i + 1 < n and s[i + 1] == "\n":
                    flush()
                    nodes.append(LineBreak("backslash"))
                    i += 2
                    continue
                if i + 1 < n and s[i + 1] in PUNCT:
                    tb.append(s[i + 1])
                    tr.append(s[i:i + 2])
                    i += 2
                    continue
                lit(c)
                i += 1
                continue
            # 行内代码
            if c == "`":
                k = 1
                while i + k < n and s[i + k] == "`":
                    k += 1
                m = re.compile(r"(?<!`)`{%d}(?!`)" % k).search(s, i + k)
                if m:
                    flush()
                    content = s[i + k:m.start()].replace("\n", " ")
                    if len(content) > 2 and content[0] == " " and content[-1] == " " and content.strip():
                        content = content[1:-1]
                    nodes.append(Code(content))
                    i = m.end()
                else:
                    for _ in range(k):
                        lit("`")
                    i += k
                continue
            # 图片 / 链接
            if c == "!" and s.startswith("![", i):
                res = self._bracket(s, i + 1, True)
                if res:
                    flush()
                    nodes.append(res[0])
                    i = res[1]
                    continue
            if c == "[" and allow_links:
                res = self._bracket(s, i, False)
                if res:
                    flush()
                    nodes.append(res[0])
                    i = res[1]
                    continue
            # <autolink> / 行内 HTML
            if c == "<":
                m = AUTOLINK_RE.match(s, i)
                if m and allow_links:
                    flush()
                    url = m.group(1)
                    nodes.append(Link([Text(url, url)], url, "", "angle"))
                    i = m.end()
                    continue
                m = EMAIL_RE.match(s, i)
                if m and allow_links:
                    flush()
                    mail = m.group(1)
                    nodes.append(Link([Text(mail, mail)], "mailto:" + mail, "", "angle"))
                    i = m.end()
                    continue
                m = INLINE_HTML_RE.match(s, i)
                if m:
                    flush()
                    nodes.append(HtmlInline(m.group(0)))
                    i = m.end()
                    continue
                lit(c)
                i += 1
                continue
            # 强调 / 删除线
            if c in "*_~":
                res = self._emphasis(s, i, allow_links)
                if res:
                    flush()
                    nodes.append(res[0])
                    i = res[1]
                    continue
                run = 1
                while i + run < n and s[i + run] == c:
                    run += 1
                for _ in range(run):
                    lit(c)
                i += run
                continue
            # 换行
            if c == "\n":
                raw = "".join(tr)
                if raw.endswith("  "):
                    stripped = raw.rstrip(" ")
                    tb[:] = ["".join(tb).rstrip(" ")]
                    tr[:] = [stripped]
                    flush()
                    nodes.append(LineBreak("spaces"))
                else:
                    tb[:] = ["".join(tb).rstrip(" ")]
                    tr[:] = [raw.rstrip(" ")]
                    flush()
                    nodes.append(SoftBreak())
                i += 1
                continue
            # 实体
            if c == "&":
                m = ENTITY_RE.match(s, i)
                if m:
                    tb.append(_html.unescape(m.group(0)))
                    tr.append(m.group(0))
                    i = m.end()
                    continue
            # 裸链接（GFM）
            if c in "hH" and allow_links and (i == 0 or not (s[i - 1].isalnum() or s[i - 1] in "/_")):
                m = BARE_URL_RE.match(s, i)
                if m:
                    url = m.group(0).rstrip(".,:;!?'\"*_~")
                    while url.endswith(")") and url.count("(") < url.count(")"):
                        url = url[:-1]
                    if len(url) > 8:
                        flush()
                        nodes.append(Link([Text(url, url)], url, "", "bare"))
                        i += len(url)
                        continue
            lit(c)
            i += 1
        flush()
        return nodes

    # -------- 强调 --------
    def _emphasis(self, s: str, i: int, allow_links: bool):
        c = s[i]
        n = len(s)
        run = 1
        while i + run < n and s[i + run] == c:
            run += 1
        if c == "~":
            if run < 2:
                return None
            delim = "~~"
        elif run >= 3:
            delim = c * 3
        elif run == 2:
            delim = c * 2
        else:
            delim = c
        L = len(delim)
        after = s[i + L] if i + L < n else ""
        before = s[i - 1] if i > 0 else ""
        if not after or after.isspace():
            return None
        if c == "_" and before and (before.isalnum() or before == "_"):
            return None
        j = self._find_close(s, i + L, delim, c)
        if j < 0:
            return None
        inner = self.parse(s[i + L:j], allow_links)
        end = j + L
        if delim == "~~":
            return Strike(inner), end
        if delim == c * 3:
            return Strong([Emph(inner, c)], c * 2), end
        if delim == c * 2:
            return Strong(inner, c * 2), end
        return Emph(inner, c), end

    @staticmethod
    def _find_close(s: str, start: int, delim: str, c: str) -> int:
        n, L = len(s), len(delim)
        j = start
        while j < n:
            ch = s[j]
            if ch == "\\":
                j += 2
                continue
            if ch == "`":
                k = 1
                while j + k < n and s[j + k] == "`":
                    k += 1
                m = re.compile(r"(?<!`)`{%d}(?!`)" % k).search(s, j + k)
                j = m.end() if m else j + k
                continue
            if ch == c:
                run = 1
                while j + run < n and s[j + run] == c:
                    run += 1
                prev = s[j - 1] if j > start else ""
                if run >= L and prev and not prev.isspace() and j > start:
                    ok = True
                    if L == 1 and run != 1:
                        ok = False
                    if c == "_" and j + L < n and (s[j + L].isalnum()):
                        ok = False
                    if ok:
                        return j
                j += run
                continue
            j += 1
        return -1

    # -------- 链接 / 图片 --------
    def _bracket(self, s: str, i: int, image: bool):
        """s[i] == '['，返回 (节点, 结束位置) 或 None"""
        n = len(s)
        depth, j = 0, i
        while j < n:
            ch = s[j]
            if ch == "\\":
                j += 2
                continue
            if ch == "`":
                k = 1
                while j + k < n and s[j + k] == "`":
                    k += 1
                m = re.compile(r"(?<!`)`{%d}(?!`)" % k).search(s, j + k)
                j = m.end() if m else j + k
                continue
            if ch == "[":
                depth += 1
            elif ch == "]":
                depth -= 1
                if depth == 0:
                    break
            j += 1
        if j >= n or depth != 0:
            return None
        label = s[i + 1:j]
        k = j + 1
        start = i - 1 if image else i
        if k < n and s[k] == "(":
            tail = self._link_tail(s, k + 1)
            if tail:
                url, title, end = tail
                return self._make(label, url, title, image, ""), end
            return None
        if k < n and s[k] == "[":
            e = s.find("]", k + 1)
            if e > 0:
                ref = s[k + 1:e] or label
                d = self.refs.get(ref.strip().lower())
                if d:
                    return self._make(label, d[0], d[1], image, s[start:e + 1]), e + 1
            return None
        d = self.refs.get(label.strip().lower())
        if d and not label.startswith("^"):
            return self._make(label, d[0], d[1], image, s[start:j + 1]), j + 1
        return None

    def _make(self, label, url, title, image, src):
        url = self._unescape(url)
        if image:
            return Image(label, url, title, src)
        return Link(self.parse(label, allow_links=False), url, title, "", src)

    @staticmethod
    def _unescape(u: str) -> str:
        return re.sub(r"\\([!-/:-@\[-`{-~])", r"\1", u)

    @staticmethod
    def _link_tail(s: str, p: int):
        n = len(s)
        while p < n and s[p] in " \t\n":
            p += 1
        if p >= n:
            return None
        if s[p] == "<":
            e = s.find(">", p)
            if e < 0:
                return None
            url = s[p + 1:e]
            p = e + 1
        else:
            depth, e = 0, p
            while e < n:
                ch = s[e]
                if ch == "\\":
                    e += 2
                    continue
                if ch in " \t\n":
                    break
                if ch == "(":
                    depth += 1
                elif ch == ")":
                    if depth == 0:
                        break
                    depth -= 1
                e += 1
            url = s[p:e]
            p = e
        while p < n and s[p] in " \t\n":
            p += 1
        title = ""
        if p < n and s[p] in "\"'(":
            close = {"\"": "\"", "'": "'", "(": ")"}[s[p]]
            e = p + 1
            while e < n and s[e] != close:
                if s[e] == "\\":
                    e += 1
                e += 1
            if e >= n:
                return None
            title = s[p + 1:e]
            p = e + 1
            while p < n and s[p] in " \t\n":
                p += 1
        if p < n and s[p] == ")":
            return url, title, p + 1
        return None


class MarkdownParser:
    """块级解析器：文本 -> AST（Document）。"""

    def parse(self, text: str) -> Document:
        text = text.replace("\r\n", "\n").replace("\r", "\n")
        lines = [_expand_leading_tabs(l) for l in text.split("\n")]
        doc = Document(0, max(0, len(lines) - 1))
        self._refs: Dict[str, Tuple[str, str]] = {}
        start = 0
        # Front Matter
        if lines and lines[0].strip() == "---":
            for k in range(1, len(lines)):
                if lines[k].strip() in ("---", "..."):
                    doc.children.append(FrontMatter(0, k, "\n".join(lines[1:k])))
                    start = k + 1
                    break
        self._collect_refs(lines[start:])
        doc.refs = self._refs
        self._inl = InlineParser(self._refs)
        doc.children.extend(self._blocks(lines[start:], start))
        return doc

    # -------- 预扫描引用定义 --------
    def _collect_refs(self, lines: List[str]):
        in_fence = None
        for l in lines:
            m = FENCE_RE.match(l)
            if m:
                ch = m.group(2)[0]
                in_fence = None if in_fence == ch else (in_fence or ch)
                continue
            if in_fence:
                continue
            m = LINKDEF_RE.match(l)
            if m and not m.group(1).startswith("^"):
                url = m.group(2)
                if url.startswith("<") and url.endswith(">"):
                    url = url[1:-1]
                title = (m.group(3) or "")[1:-1]
                self._refs.setdefault(m.group(1).strip().lower(), (url, title))

    # -------- 判定辅助 --------
    @staticmethod
    def _is_table_start(lines: List[str], i: int) -> bool:
        if i + 1 >= len(lines):
            return False
        h, d = lines[i], lines[i + 1]
        if "|" not in h or "|" not in d or not TABLE_DELIM_RE.match(d):
            return False
        return len(MarkdownParser._split_row(h)) == len(MarkdownParser._split_row(d))

    @staticmethod
    def _split_row(line: str) -> List[str]:
        s = line.strip()
        if s.startswith("|"):
            s = s[1:]
        if s.endswith("|") and not s.endswith("\\|"):
            s = s[:-1]
        return [c.strip() for c in re.split(r"(?<!\\)\|", s)]

    def _is_block_start(self, l: str, for_paragraph: bool = False) -> bool:
        if FENCE_RE.match(l):
            m = FENCE_RE.match(l)
            if not (m.group(2)[0] == "`" and "`" in m.group(3)):
                return True
        if ATX_RE.match(l) or HR_RE.match(l) or BQ_RE.match(l):
            return True
        m = LIST_RE.match(l)
        if m:
            rest = l[m.end():]
            if for_paragraph:
                if not rest.strip():
                    return False
                if m.group(2)[0].isdigit() and not m.group(2).startswith("1"):
                    return False
            return True
        if HTML_BLOCK_RE.match(l) and l.lstrip().startswith("<"):
            if not for_paragraph or not re.match(r"^ {0,3}<img\b", l, re.I):
                return True
        return False

    # -------- 块解析主循环 --------
    def _blocks(self, lines: List[str], base: int) -> List[Node]:
        out: List[Node] = []
        i, n = 0, len(lines)
        while i < n:
            line = lines[i]
            if not line.strip():
                i += 1
                continue
            ln = base + i
            # 围栏代码块
            m = FENCE_RE.match(line)
            if m and not (m.group(2)[0] == "`" and "`" in m.group(3)):
                indent, fence, info = len(m.group(1)), m.group(2), m.group(3).strip()
                ch, flen = fence[0], len(fence)
                close_re = re.compile(r"^ {0,3}%s{%d,}[ \t]*$" % (re.escape(ch), flen))
                j, code = i + 1, []
                while j < n and not close_re.match(lines[j]):
                    l = lines[j]
                    k = 0
                    while k < indent and k < len(l) and l[k] == " ":
                        k += 1
                    code.append(l[k:])
                    j += 1
                end = min(j, n - 1)
                out.append(CodeBlock(ln, base + end, "\n".join(code), info, True))
                i = j + 1
                continue
            # ATX 标题
            m = ATX_RE.match(line)
            if m:
                out.append(Heading(ln, ln, len(m.group(1)), self._inl.parse((m.group(2) or "").strip())))
                i += 1
                continue
            # 分隔线
            if HR_RE.match(line):
                out.append(ThematicBreak(ln, ln))
                i += 1
                continue
            # 引用
            if BQ_RE.match(line):
                j, inner = i, []
                prev_text = False
                while j < n:
                    l = lines[j]
                    if BQ_RE.match(l):
                        s = BQ_RE.sub("", l, count=1)
                        inner.append(s)
                        prev_text = bool(s.strip()) and not self._is_block_start(s)
                    elif l.strip() and prev_text and not self._is_block_start(l, True) \
                            and not self._is_table_start(lines, j):
                        inner.append(l)
                    else:
                        break
                    j += 1
                out.append(BlockQuote(ln, base + j - 1, self._blocks(inner, base + i)))
                i = j
                continue
            # 列表
            if LIST_RE.match(line):
                node, i = self._list(lines, i, base)
                out.append(node)
                continue
            # HTML 块
            if HTML_BLOCK_RE.match(line):
                j = i
                if line.lstrip().startswith("<!--"):
                    while j < n and "-->" not in lines[j]:
                        j += 1
                    j = min(j + 1, n)
                else:
                    while j < n and lines[j].strip():
                        j += 1
                out.append(HtmlBlock(ln, base + j - 1, "\n".join(lines[i:j])))
                i = j
                continue
            # 链接引用定义
            m = LINKDEF_RE.match(line)
            if m and not m.group(1).startswith("^"):
                url = m.group(2)
                if url.startswith("<") and url.endswith(">"):
                    url = url[1:-1]
                out.append(LinkDef(ln, ln, m.group(1), url, (m.group(3) or "")[1:-1]))
                i += 1
                continue
            # 表格
            if self._is_table_start(lines, i):
                node, i = self._table(lines, i, base)
                out.append(node)
                continue
            # 缩进代码块
            if line.startswith("    "):
                j, code = i, []
                while j < n and (not lines[j].strip() or lines[j].startswith("    ")):
                    code.append(lines[j][4:])
                    j += 1
                while code and not code[-1].strip():
                    code.pop()
                    j -= 1
                out.append(CodeBlock(ln, base + j - 1, "\n".join(code), "", False))
                i = j
                continue
            # 段落 / Setext 标题
            j, buf = i, []
            setext = 0
            while j < n:
                l = lines[j]
                if not l.strip():
                    break
                if j > i:
                    if SETEXT_RE.match(l):
                        setext = 1 if l.strip()[0] == "=" else 2
                        break
                    if self._is_block_start(l, True) or self._is_table_start(lines, j):
                        break
                buf.append(l.lstrip())
                j += 1
            text = "\n".join(buf).rstrip()
            if setext:
                out.append(Heading(ln, base + j, setext, self._inl.parse(text.replace("\n", " "))))
                i = j + 1
            else:
                out.append(Paragraph(ln, base + j - 1, self._inl.parse(text)))
                i = j
        return out

    # -------- 表格 --------
    def _table(self, lines, i, base):
        header = self._split_row(lines[i])
        delim = self._split_row(lines[i + 1])
        aligns: List[Optional[str]] = []
        for d in delim:
            l, r = d.startswith(":"), d.endswith(":")
            aligns.append("center" if l and r else "left" if l else "right" if r else None)
        ncol = len(header)
        j, rows = i + 2, []
        while j < len(lines) and lines[j].strip() and not self._is_block_start(lines[j], True):
            cells = self._split_row(lines[j])
            cells = (cells + [""] * ncol)[:ncol]
            rows.append([self._inl.parse(c) for c in cells])
            j += 1
        node = Table(base + i, base + j - 1, [self._inl.parse(c) for c in header], aligns, rows)
        return node, j

    # -------- 列表 --------
    def _list(self, lines, i, base):
        n = len(lines)
        first = LIST_RE.match(lines[i])
        ordered = first.group(2)[0].isdigit()
        lst = ListBlock(base + i, base + i, ordered)
        if ordered:
            lst.start = int(first.group(2)[:-1])
            lst.delim = first.group(2)[-1]
        start_i = i
        while i < n:
            if HR_RE.match(lines[i]):
                break
            m = LIST_RE.match(lines[i])
            if not m or m.group(2)[0].isdigit() != ordered:
                break
            indent, marker, spaces = len(m.group(1)), m.group(2), m.group(3)
            rest = lines[i][m.end():]
            if not rest.strip():
                cindent = indent + len(marker) + 1
                firstline = ""
            else:
                sp = len(spaces)
                if sp > 4:
                    sp = 1
                cindent = indent + len(marker) + sp
                firstline = lines[i][cindent:]
            item_start = i
            item_lines = [firstline]
            i += 1
            while i < n:
                l = lines[i]
                if not l.strip():
                    item_lines.append("")
                    i += 1
                    continue
                ind = len(l) - len(l.lstrip(" "))
                if ind >= cindent:
                    item_lines.append(l[cindent:])
                    i += 1
                    continue
                if item_lines[-1] == "" or LIST_RE.match(l):
                    break
                if not self._is_block_start(l, True) and not self._is_table_start(lines, i):
                    item_lines.append(l.lstrip())
                    i += 1
                    continue
                break
            trailing = 0
            while item_lines and item_lines[-1] == "":
                item_lines.pop()
                trailing += 1
            if trailing and i < n and LIST_RE.match(lines[i]) \
                    and LIST_RE.match(lines[i]).group(2)[0].isdigit() == ordered:
                lst.loose = True
            for k in range(1, len(item_lines) - 1):
                if item_lines[k] == "" and k + 1 < len(item_lines):
                    nxt = item_lines[k + 1]
                    if nxt and not nxt.startswith(" ") and not LIST_RE.match(nxt):
                        lst.loose = True
            checked = None
            if item_lines:
                tm = TASK_RE.match(item_lines[0])
                if tm:
                    checked = tm.group(1) in "xX"
                    item_lines[0] = item_lines[0][tm.end():]
                elif re.match(r"^\[([ xX])\]$", item_lines[0]):
                    checked = item_lines[0][1] in "xX"
                    item_lines[0] = ""
            children = self._blocks(item_lines, base + item_start)
            lst.items.append(ListItem(base + item_start, base + i - trailing - 1, children, checked))
            # 继续判断下一项
            if i < n and LIST_RE.match(lines[i]) and not HR_RE.match(lines[i]):
                continue
            break
        lst.end_line = base + i - 1
        while lst.end_line > lst.line and not lines[lst.end_line - base].strip():
            lst.end_line -= 1
        return lst, i


# ======================================================================
#  第三部分：Serializer —— Markdown 生成器 / HTML 渲染器
# ======================================================================

def display_width(s: str) -> int:
    w = 0
    for ch in s:
        if unicodedata.combining(ch):
            continue
        w += 2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1
    return w


class MarkdownSerializer:
    """AST -> 规范化 Markdown（表格自动对齐、列表统一标记、标题统一 ATX）。"""

    def __init__(self, bullet: str = "-"):
        self.bullet = bullet

    def serialize(self, doc: Document) -> str:
        lines = self._blocks(doc.children, False)
        return "\n".join(lines).rstrip("\n") + "\n"

    # ---- 行内 ----
    def inline(self, nodes: List[Inline]) -> str:
        out = []
        for nd in nodes:
            if isinstance(nd, Text):
                out.append(nd.raw)
            elif isinstance(nd, Code):
                longest = max([len(m) for m in re.findall(r"`+", nd.text)] or [0])
                t = "`" * (longest + 1)
                pad = " " if nd.text.startswith("`") or nd.text.endswith("`") else ""
                out.append(f"{t}{pad}{nd.text}{pad}{t}")
            elif isinstance(nd, Emph):
                out.append(nd.marker + self.inline(nd.children) + nd.marker)
            elif isinstance(nd, Strong):
                out.append(nd.marker + self.inline(nd.children) + nd.marker)
            elif isinstance(nd, Strike):
                out.append("~~" + self.inline(nd.children) + "~~")
            elif isinstance(nd, Link):
                if nd.src:
                    out.append(nd.src)
                elif nd.auto == "angle":
                    out.append("<" + (nd.url[7:] if nd.url.startswith("mailto:") else nd.url) + ">")
                elif nd.auto == "bare":
                    out.append(nd.url)
                else:
                    out.append(f"[{self.inline(nd.children)}]({self._dest(nd.url, nd.title)})")
            elif isinstance(nd, Image):
                out.append(nd.src or f"![{nd.alt}]({self._dest(nd.url, nd.title)})")
            elif isinstance(nd, LineBreak):
                out.append("  \n" if nd.style == "spaces" else "\\\n")
            elif isinstance(nd, SoftBreak):
                out.append("\n")
            elif isinstance(nd, HtmlInline):
                out.append(nd.raw)
        return "".join(out)

    @staticmethod
    def _dest(url: str, title: str) -> str:
        if " " in url or not url:
            url = f"<{url}>"
        if title:
            t = title.replace('"', '\\"')
            return f'{url} "{t}"'
        return url

    # ---- 块 ----
    def _blocks(self, blocks: List[Node], tight: bool) -> List[str]:
        out: List[str] = []
        prev = None
        for b in blocks:
            ls = self._block(b)
            if out and not tight and not (isinstance(b, LinkDef) and isinstance(prev, LinkDef)):
                out.append("")
            out.extend(ls)
            prev = b
        return out

    def _block(self, b: Node) -> List[str]:
        if isinstance(b, FrontMatter):
            return ["---"] + b.raw.split("\n") + ["---"] if b.raw else ["---", "---"]
        if isinstance(b, Heading):
            t = self.inline(b.inlines).replace("\n", " ")
            return [("#" * b.level + " " + t).rstrip()]
        if isinstance(b, Paragraph):
            return self.inline(b.inlines).split("\n")
        if isinstance(b, CodeBlock):
            if not b.fenced:
                return [("    " + l) if l else "" for l in b.code.split("\n")]
            longest = max([len(m) for m in re.findall(r"`{3,}", b.code)] or [2])
            fence = "`" * max(3, longest + 1)
            return [fence + b.info] + b.code.split("\n") + [fence]
        if isinstance(b, BlockQuote):
            inner = self._blocks(b.children, False) or [""]
            return [("> " + l) if l else ">" for l in inner]
        if isinstance(b, ThematicBreak):
            return ["---"]
        if isinstance(b, HtmlBlock):
            return b.raw.split("\n")
        if isinstance(b, LinkDef):
            t = f' "{b.title}"' if b.title else ""
            return [f"[{b.label}]: {b.url}{t}"]
        if isinstance(b, Table):
            return self._table(b)
        if isinstance(b, ListBlock):
            return self._list(b)
        return []

    def _list(self, lst: ListBlock) -> List[str]:
        out: List[str] = []
        for idx, item in enumerate(lst.items):
            marker = f"{lst.start + idx}{lst.delim} " if lst.ordered else self.bullet + " "
            task = "" if item.checked is None else ("[x] " if item.checked else "[ ] ")
            inner = self._blocks(item.children, not lst.loose)
            if not inner:
                inner = [""]
            if out and lst.loose:
                out.append("")
            pad = " " * len(marker)
            out.append((marker + task + inner[0]).rstrip())
            for l in inner[1:]:
                out.append(pad + l if l else "")
        return out

    def _table(self, t: Table) -> List[str]:
        ncol = len(t.header)
        head = [self.inline(c).replace("\n", " ") for c in t.header]
        rows = [[self.inline(c).replace("\n", " ") for c in r] for r in t.rows]
        aligns = (t.aligns + [None] * ncol)[:ncol]
        widths = [max(3, display_width(head[k]), *(display_width(r[k]) for r in rows)) for k in range(ncol)]

        def pad(s, w, a):
            gap = w - display_width(s)
            if a == "right":
                return " " * gap + s
            if a == "center":
                l = gap // 2
                return " " * l + s + " " * (gap - l)
            return s + " " * gap

        def row(cells):
            return "| " + " | ".join(pad(cells[k], widths[k], aligns[k]) for k in range(ncol)) + " |"

        def dl(k):
            w, a = widths[k], aligns[k]
            return (":" + "-" * (w - 2) + ":") if a == "center" else \
                   (":" + "-" * (w - 1)) if a == "left" else \
                   ("-" * (w - 1) + ":") if a == "right" else "-" * w

        return [row(head), "| " + " | ".join(dl(k) for k in range(ncol)) + " |"] + [row(r) for r in rows]


# ---------------------------------------------------------------------
#  HTML 渲染器
# ---------------------------------------------------------------------

THEMES = {
    "light": dict(
        name="light", bg="#ffffff", fg="#24292f", muted="#57606a", link="#0969da",
        code_bg="#f3f4f6", border="#d0d7de", th_bg="#eef1f5", zebra="#f8f9fb",
        quote_bar="#c8ced6", mark="#fff3a3",
        ed_bg="#ffffff", ed_fg="#24292f", ed_gutter="#f3f4f6", ed_gutter_fg="#9aa4af",
        ed_line="#f2f6fc", ed_sel="#cfe3ff",
        h_head="#0b5cad", h_marker="#d73a49", h_code="#b4410d", h_code_bg="#f3f4f6",
        h_link="#0969da", h_url="#6f42c1", h_quote="#57606a", h_fence="#8250df",
        h_meta="#8b949e", h_html="#22863a", h_table="#e36209", h_strike="#8b949e",
        h_bold="#24292f", h_italic="#24292f",
    ),
    "dark": dict(
        name="dark", bg="#1e2227", fg="#d7dae0", muted="#9aa5b1", link="#58a6ff",
        code_bg="#2a2f36", border="#3b424b", th_bg="#2b3138", zebra="#23282e",
        quote_bar="#4b5560", mark="#5c4c00",
        ed_bg="#1e2227", ed_fg="#d7dae0", ed_gutter="#252a30", ed_gutter_fg="#6b7480",
        ed_line="#262c33", ed_sel="#2f4b73",
        h_head="#61afef", h_marker="#e06c75", h_code="#e5c07b", h_code_bg="#2a2f36",
        h_link="#61afef", h_url="#c678dd", h_quote="#98a2ad", h_fence="#c678dd",
        h_meta="#7f8791", h_html="#98c379", h_table="#d19a66", h_strike="#7f8791",
        h_bold="#ffffff", h_italic="#e6e9ee",
    ),
}

CJK_RE = re.compile(r"[\u2e80-\u9fff\uf900-\ufaff\uff00-\uffef\u3000-\u303f]")
BLOCK_HTML_MONO = "Consolas, 'Cascadia Mono', Menlo, 'DejaVu Sans Mono', monospace"


def slugify(text: str) -> str:
    s = re.sub(r"[^\w\- \u4e00-\u9fff]", "", text.strip().lower())
    return re.sub(r"\s+", "-", s) or "section"


def plain_text(nodes: List[Inline]) -> str:
    out = []
    for n in nodes:
        if isinstance(n, Text):
            out.append(n.text)
        elif isinstance(n, Code):
            out.append(n.text)
        elif isinstance(n, (Emph, Strong, Strike, Link)):
            out.append(plain_text(n.children))
        elif isinstance(n, Image):
            out.append(n.alt)
        elif isinstance(n, (SoftBreak, LineBreak)):
            out.append(" ")
    return "".join(out)


class HtmlRenderer:
    """AST -> HTML。mode='qt' 面向 QTextBrowser（表格/引用用 table 实现，带源码行锚点）；
    mode='web' 输出标准 HTML5（用于导出）。"""

    def __init__(self, mode: str = "qt", theme: Optional[dict] = None,
                 base_dir: str = "", embed_images: bool = False, base_px: int = 15):
        self.mode = mode
        self.t = theme or THEMES["light"]
        self.base_dir = base_dir
        self.embed = embed_images
        self.px = base_px
        self.slugs: Dict[str, int] = {}
        self.has_images = False
        self.headings: List[Tuple[int, str, int]] = []   # (level, text, line)
        try:
            import pygments  # noqa
            self._pyg = True
        except Exception:
            self._pyg = False

    # ---- 入口 ----
    def render(self, doc: Document) -> str:
        self.slugs.clear()
        self.headings.clear()
        parts = []
        for b in doc.children:
            h = self.block(b)
            if self.mode == "qt":
                parts.append(f'<p style="margin:0px;font-size:1px;"><a name="L{b.line}">&#8203;</a></p>')
            parts.append(h)
        return "\n".join(parts)

    # ---- 行内 ----
    def inline(self, nodes: List[Inline]) -> str:
        out = []
        for idx, nd in enumerate(nodes):
            if isinstance(nd, Text):
                out.append(_html.escape(nd.text, quote=False))
            elif isinstance(nd, Code):
                t = _html.escape(nd.text, quote=False)
                if self.mode == "qt":
                    out.append(f'<code style="background-color:{self.t["code_bg"]};'
                               f'font-family:{BLOCK_HTML_MONO};">&nbsp;{t}&nbsp;</code>')
                else:
                    out.append(f"<code>{t}</code>")
            elif isinstance(nd, Emph):
                out.append(f"<em>{self.inline(nd.children)}</em>")
            elif isinstance(nd, Strong):
                out.append(f"<strong>{self.inline(nd.children)}</strong>")
            elif isinstance(nd, Strike):
                tag = "s" if self.mode == "qt" else "del"
                out.append(f"<{tag}>{self.inline(nd.children)}</{tag}>")
            elif isinstance(nd, Link):
                href = _html.escape(nd.url, quote=True)
                title = f' title="{_html.escape(nd.title, quote=True)}"' if nd.title else ""
                out.append(f'<a href="{href}"{title}>{self.inline(nd.children)}</a>')
            elif isinstance(nd, Image):
                self.has_images = True
                src = self._img_src(nd.url)
                title = f' title="{_html.escape(nd.title, quote=True)}"' if nd.title else ""
                out.append(f'<img src="{src}" alt="{_html.escape(nd.alt, quote=True)}"{title}/>')
            elif isinstance(nd, LineBreak):
                out.append("<br/>")
            elif isinstance(nd, SoftBreak):
                prev = nodes[idx - 1] if idx > 0 else None
                nxt = nodes[idx + 1] if idx + 1 < len(nodes) else None
                pc = prev.text[-1:] if isinstance(prev, Text) else ""
                nc = nxt.text[:1] if isinstance(nxt, Text) else ""
                out.append("" if (pc and nc and CJK_RE.match(pc) and CJK_RE.match(nc)) else "\n")
            elif isinstance(nd, HtmlInline):
                out.append(nd.raw)
        return "".join(out)

    def _img_src(self, url: str) -> str:
        if self.mode == "web" and self.embed and not re.match(r"^(https?:|data:)", url, re.I):
            p = urllib.parse.unquote(url)
            if not os.path.isabs(p):
                p = os.path.join(self.base_dir or ".", p)
            try:
                with open(p, "rb") as f:
                    data = f.read()
                mime = mimetypes.guess_type(p)[0] or "image/png"
                return f"data:{mime};base64," + base64.b64encode(data).decode()
            except OSError:
                pass
        return _html.escape(url, quote=True)

    # ---- 块 ----
    def block(self, b: Node, tight: bool = False) -> str:
        t = self.t
        qt = self.mode == "qt"
        if isinstance(b, FrontMatter):
            if not b.raw.strip():
                return ""
            body = _html.escape(b.raw)
            if qt:
                return (f'<table width="100%" cellspacing="0" cellpadding="8" bgcolor="{t["code_bg"]}">'
                        f'<tr><td><pre style="margin:0;color:{t["muted"]};font-family:{BLOCK_HTML_MONO};">'
                        f'{body}</pre></td></tr></table>')
            return f'<pre class="frontmatter"><code>{body}</code></pre>'
        if isinstance(b, Heading):
            text = plain_text(b.inlines)
            slug = slugify(text)
            c = self.slugs.get(slug, 0)
            self.slugs[slug] = c + 1
            if c:
                slug = f"{slug}-{c}"
            self.headings.append((b.level, text, b.line))
            inner = self.inline(b.inlines)
            if qt:
                return f'<h{b.level}><a name="{slug}">{inner}</a></h{b.level}>'
            return f'<h{b.level} id="{slug}">{inner}</h{b.level}>'
        if isinstance(b, Paragraph):
            inner = self.inline(b.inlines)
            return inner if tight else f"<p>{inner}</p>"
        if isinstance(b, CodeBlock):
            return self._code(b)
        if isinstance(b, BlockQuote):
            inner = "".join(self.block(c) for c in b.children)
            if qt:
                return (f'<table width="100%" cellspacing="0" cellpadding="0"><tr>'
                        f'<td width="4" bgcolor="{t["quote_bar"]}"></td>'
                        f'<td style="padding-left:12px;color:{t["muted"]};">{inner}</td></tr></table>')
            return f"<blockquote>{inner}</blockquote>"
        if isinstance(b, ThematicBreak):
            return "<hr/>"
        if isinstance(b, HtmlBlock):
            if qt and b.raw.lstrip().startswith("<!--"):
                return ""
            return b.raw
        if isinstance(b, LinkDef):
            return ""
        if isinstance(b, Table):
            return self._table(b)
        if isinstance(b, ListBlock):
            return self._list(b)
        return ""

    def _code(self, b: CodeBlock) -> str:
        code = b.code
        body = None
        if self._pyg and b.lang:
            try:
                from pygments import highlight
                from pygments.formatters import HtmlFormatter
                from pygments.lexers import get_lexer_by_name
                style = "monokai" if self.t["name"] == "dark" else "default"
                lexer = get_lexer_by_name(b.lang, stripall=False)
                body = highlight(code, lexer, HtmlFormatter(noclasses=True, nowrap=True, style=style))
                body = re.sub(r"(background-color|border):[^;\"]*;?", "", body)
            except Exception:
                body = None
        if body is None:
            body = _html.escape(code, quote=False)
        if self.mode == "qt":
            return (f'<table width="100%" cellspacing="0" cellpadding="10" bgcolor="{self.t["code_bg"]}">'
                    f'<tr><td><pre style="margin:0;font-family:{BLOCK_HTML_MONO};">{body}</pre></td></tr></table>')
        cls = f' class="language-{_html.escape(b.lang)}"' if b.lang else ""
        return f"<pre><code{cls}>{body}</code></pre>"

    def _table(self, tb: Table) -> str:
        t = self.t
        qt = self.mode == "qt"
        ncol = len(tb.header)
        al = (tb.aligns + [None] * ncol)[:ncol]

        def attr(k):
            return f' align="{al[k]}"' if al[k] else ""

        if qt:
            s = [f'<table width="100%" border="1" cellspacing="0" cellpadding="7" '
                 f'style="border-color:{t["border"]};border-style:solid;border-collapse:collapse;">']
            s.append(f'<tr bgcolor="{t["th_bg"]}">')
            for k, c in enumerate(tb.header):
                s.append(f'<th{attr(k)}>{self.inline(c)}</th>')
            s.append("</tr>")
            for ri, r in enumerate(tb.rows):
                bg = f' bgcolor="{t["zebra"]}"' if ri % 2 else ""
                s.append(f"<tr{bg}>")
                for k, c in enumerate(r):
                    s.append(f'<td{attr(k)}>{self.inline(c)}</td>')
                s.append("</tr>")
            s.append("</table>")
            return "".join(s)
        s = ["<table><thead><tr>"]
        for k, c in enumerate(tb.header):
            s.append(f'<th{attr(k)}>{self.inline(c)}</th>')
        s.append("</tr></thead><tbody>")
        for r in tb.rows:
            s.append("<tr>")
            for k, c in enumerate(r):
                s.append(f'<td{attr(k)}>{self.inline(c)}</td>')
            s.append("</tr>")
        s.append("</tbody></table>")
        return "".join(s)

    def _list(self, lst: ListBlock) -> str:
        tag = "ol" if lst.ordered else "ul"
        start = f' start="{lst.start}"' if lst.ordered and lst.start != 1 else ""
        all_task = all(i.checked is not None for i in lst.items) and lst.items
        style = ' style="list-style-type:none;-qt-list-indent:0;margin-left:0px;"' if (self.mode == "qt" and all_task) else ""
        s = [f"<{tag}{start}{style}>"]
        for it in lst.items:
            tight = not lst.loose
            only_inline = tight and all(isinstance(c, Paragraph) for c in it.children) and len(it.children) <= 1
            inner = []
            for k, c in enumerate(it.children):
                inner.append(self.block(c, tight=tight and isinstance(c, Paragraph)))
            body = "".join(inner)
            if it.checked is not None:
                if self.mode == "qt":
                    box = "&#9745; " if it.checked else "&#9744; "
                else:
                    box = f'<input type="checkbox" disabled{" checked" if it.checked else ""}/> '
                body = box + body
            s.append(f"<li>{body}</li>")
        s.append(f"</{tag}>")
        return "".join(s)


def qt_stylesheet(theme: dict, px: int = 15) -> str:
    t = theme
    return f"""
    body {{ color:{t['fg']}; font-size:{px}px; }}
    p {{ margin-top:4px; margin-bottom:10px; }}
    h1 {{ font-size:{int(px*2.0)}px; font-weight:bold; margin-top:18px; margin-bottom:10px; color:{t['fg']}; }}
    h2 {{ font-size:{int(px*1.6)}px; font-weight:bold; margin-top:16px; margin-bottom:9px; color:{t['fg']}; }}
    h3 {{ font-size:{int(px*1.3)}px; font-weight:bold; margin-top:14px; margin-bottom:8px; }}
    h4 {{ font-size:{int(px*1.15)}px; font-weight:bold; margin-top:12px; margin-bottom:6px; }}
    h5 {{ font-size:{px}px; font-weight:bold; margin-top:10px; margin-bottom:6px; }}
    h6 {{ font-size:{px}px; font-weight:bold; color:{t['muted']}; margin-top:10px; margin-bottom:6px; }}
    a {{ color:{t['link']}; }}
    ul, ol {{ margin-top:2px; margin-bottom:10px; }}
    li {{ margin-top:2px; margin-bottom:2px; }}
    th {{ font-weight:bold; }}
    hr {{ background-color:{t['border']}; color:{t['border']}; }}
    pre {{ font-size:{px-1}px; }}
    """


WEB_CSS = """
:root{--bg:#fff;--fg:#24292f;--muted:#57606a;--link:#0969da;--code:#f3f4f6;--border:#d0d7de;--th:#eef1f5;--zebra:#f8f9fb}
@media (prefers-color-scheme:dark){:root{--bg:#1e2227;--fg:#d7dae0;--muted:#9aa5b1;--link:#58a6ff;--code:#2a2f36;--border:#3b424b;--th:#2b3138;--zebra:#23282e}}
html{background:var(--bg)}
body{max-width:860px;margin:0 auto;padding:32px 24px 80px;color:var(--fg);background:var(--bg);
 font:16px/1.7 -apple-system,"Segoe UI","PingFang SC","Microsoft YaHei","Noto Sans CJK SC",sans-serif}
h1,h2{border-bottom:1px solid var(--border);padding-bottom:.3em}
h1,h2,h3,h4,h5,h6{margin:1.6em 0 .6em;line-height:1.3}
a{color:var(--link)} img{max-width:100%;height:auto}
code{background:var(--code);padding:.15em .4em;border-radius:5px;font:90% Consolas,Menlo,monospace}
pre{background:var(--code);padding:14px 16px;border-radius:8px;overflow:auto}
pre code{background:none;padding:0}
blockquote{margin:1em 0;padding:.2em 1em;border-left:4px solid var(--border);color:var(--muted)}
table{border-collapse:collapse;display:block;overflow:auto;margin:1em 0}
th,td{border:1px solid var(--border);padding:7px 13px}
th{background:var(--th)} tr:nth-child(even) td{background:var(--zebra)}
hr{border:0;border-top:1px solid var(--border);margin:2em 0}
li>input{margin-right:.4em} ul:has(>li>input[type=checkbox]){list-style:none;padding-left:1.2em}
"""


def wrap_web_html(body: str, title: str) -> str:
    return (f'<!DOCTYPE html>\n<html lang="zh-CN">\n<head>\n<meta charset="utf-8">\n'
            f'<meta name="viewport" content="width=device-width, initial-scale=1">\n'
            f'<title>{_html.escape(title)}</title>\n<style>{WEB_CSS}</style>\n</head>\n'
            f'<body>\n{body}\n</body>\n</html>\n')


# ---------------------------------------------------------------------
#  文件读写（Deserializer 的 IO 部分 / Serializer 的 IO 部分）
# ---------------------------------------------------------------------

class MarkdownIO:
    """读取：自动识别编码与换行符；写入：按原编码/换行符写回。"""

    @staticmethod
    def read(path: str) -> Tuple[str, str, str]:
        with open(path, "rb") as f:
            raw = f.read()
        encoding = "utf-8"
        if raw.startswith(b"\xef\xbb\xbf"):
            encoding, text = "utf-8-sig", raw[3:].decode("utf-8", "replace")
        else:
            for enc in ("utf-8", "gb18030", "big5", "cp1252"):
                try:
                    text = raw.decode(enc)
                    encoding = enc
                    break
                except UnicodeDecodeError:
                    continue
            else:
                text = raw.decode("utf-8", "replace")
        newline = "\r\n" if "\r\n" in text else "\n"
        return text.replace("\r\n", "\n").replace("\r", "\n"), encoding, newline

    @staticmethod
    def write(path: str, text: str, encoding: str = "utf-8", newline: str = "\n"):
        data = text.replace("\r\n", "\n").replace("\n", newline)
        enc = "utf-8" if encoding == "utf-8-sig" else encoding
        with open(path, "wb") as f:
            if encoding == "utf-8-sig":
                f.write(b"\xef\xbb\xbf")
            f.write(data.encode(enc, "replace"))

    @staticmethod
    def parse(text: str) -> Document:
        return MarkdownParser().parse(text)

    @staticmethod
    def normalize(text: str) -> str:
        return MarkdownSerializer().serialize(MarkdownParser().parse(text))


# ======================================================================
#  第四部分：GUI（PySide6）
# ======================================================================
try:
    from PySide6.QtCore import (QMarginsF, QRegularExpression, QSettings, QSize, QStringListModel,
                                Qt, QTimer, QUrl, Signal, QRect, QByteArray)
    from PySide6.QtGui import (QAction, QActionGroup, QColor, QDesktopServices, QFont, QFontDatabase,
                               QImage, QKeySequence, QPageLayout, QPageSize, QPainter, QPalette,
                               QSyntaxHighlighter, QTextCharFormat, QTextCursor, QTextDocument,
                               QTextFormat)
    from PySide6.QtNetwork import QNetworkAccessManager, QNetworkReply, QNetworkRequest
    from PySide6.QtPrintSupport import QPrinter
    from PySide6.QtWidgets import (QApplication, QCheckBox, QCompleter, QDialog, QDockWidget,
                                   QFileDialog, QFormLayout, QHBoxLayout, QLabel, QLineEdit,
                                   QMainWindow, QMessageBox, QPlainTextEdit, QPushButton, QSpinBox,
                                   QSplitter, QTextBrowser, QTextEdit, QToolBar, QTreeWidget,
                                   QTreeWidgetItem, QVBoxLayout, QWidget, QInputDialog, QDialogButtonBox)
except ImportError:  # pragma: no cover
    msg = "缺少依赖 PySide6，请先执行：\n\n    pip install PySide6\n"
    try:
        import tkinter
        from tkinter import messagebox
        _r = tkinter.Tk()
        _r.withdraw()
        messagebox.showerror(APP_NAME, msg)
    except Exception:
        print(msg)
    sys.exit(1)

import bisect


# ---------------------------------------------------------------------
#  语法高亮
# ---------------------------------------------------------------------
class MarkdownHighlighter(QSyntaxHighlighter):
    S_NORMAL, S_FENCE_BT, S_FENCE_TD, S_META = 0, 1, 2, 3

    def __init__(self, document, theme: dict):
        super().__init__(document)
        self.re_atx = re.compile(r"^\s{0,3}(#{1,6})(\s.*)?$")
        self.re_fence = re.compile(r"^\s{0,3}(`{3,}|~{3,})(.*)$")
        self.re_hr = re.compile(r"^\s{0,3}([-*_])(\s*\1){2,}\s*$")
        self.re_quote = re.compile(r"^\s{0,3}(>\s?)+")
        self.re_list = re.compile(r"^\s*([-+*]|\d{1,9}[.)])\s")
        self.re_task = re.compile(r"^\s*(?:[-+*]|\d+[.)])\s(\[[ xX]\])\s")
        self.re_bold = re.compile(r"(\*\*|__)(?=\S)(.+?)(?<=\S)\1")
        self.re_italic = re.compile(r"(?<![*\w\\])(\*|_)(?![\s*_])(.+?)(?<![\s\\*_])\1(?![*\w])")
        self.re_strike = re.compile(r"~~(?=\S).+?(?<=\S)~~")
        self.re_code = re.compile(r"(?<!`)(`+)(?!`).+?(?<!`)\1(?!`)")
        self.re_image = re.compile(r"!\[([^\]]*)\]\(([^)]*)\)")
        self.re_link = re.compile(r"(?<!!)\[([^\]]+)\]\(([^)]*)\)|(?<!!)\[([^\]]+)\]\[[^\]]*\]")
        self.re_linkdef = re.compile(r"^\s{0,3}\[[^\]]+\]:\s.*$")
        self.re_url = re.compile(r"<https?://[^>\s]+>|(?<![(\"'<])https?://[^\s)>\]]+")
        self.re_html = re.compile(r"</?[A-Za-z][^<>]*>|<!--.*?-->")
        self.re_pipe = re.compile(r"(?<!\\)\|")
        self.re_tdelim = re.compile(r"^\s*\|?\s*:?-{1,}:?\s*(\|\s*:?-+:?\s*)+\|?\s*$")
        self.re_esc = re.compile(r"\\[!-/:-@\[-`{-~]")
        self.set_theme(theme, rehighlight=False)

    @staticmethod
    def _f(color, bold=False, italic=False, bg=None, strike=False) -> QTextCharFormat:
        f = QTextCharFormat()
        f.setForeground(QColor(color))
        if bold:
            f.setFontWeight(QFont.Weight.Bold)
        if italic:
            f.setFontItalic(True)
        if bg:
            f.setBackground(QColor(bg))
        if strike:
            f.setFontStrikeOut(True)
        return f

    def set_theme(self, t: dict, rehighlight: bool = True):
        F = self._f
        self.f_head = F(t["h_head"], bold=True)
        self.f_marker = F(t["h_marker"], bold=True)
        self.f_code = F(t["h_code"], bg=t["h_code_bg"])
        self.f_block = F(t["h_code"])
        self.f_fence = F(t["h_fence"], bold=True)
        self.f_bold = F(t["h_bold"], bold=True)
        self.f_italic = F(t["h_italic"], italic=True)
        self.f_strike = F(t["h_strike"], strike=True)
        self.f_link = F(t["h_link"])
        self.f_url = F(t["h_url"])
        self.f_quote = F(t["h_quote"], italic=True)
        self.f_meta = F(t["h_meta"])
        self.f_html = F(t["h_html"])
        self.f_table = F(t["h_table"], bold=True)
        self.f_hr = F(t["h_marker"], bold=True)
        self.f_esc = F(t["h_marker"])
        if rehighlight:
            self.rehighlight()

    def _apply(self, rx, fmt, text, group=0):
        for m in rx.finditer(text):
            s, e = m.start(group), m.end(group)
            if e > s:
                self.setFormat(s, e - s, fmt)

    def _has_closing_meta(self) -> bool:
        b = self.document().firstBlock().next()
        while b.isValid():
            if b.text().strip() in ("---", "..."):
                return True
            b = b.next()
        return False

    def highlightBlock(self, text: str):
        prev = self.previousBlockState()
        if prev < 0:
            prev = 0
        # Front Matter
        if self.currentBlock().blockNumber() == 0 and text.strip() == "---" and self._has_closing_meta():
            self.setCurrentBlockState(self.S_META)
            self.setFormat(0, len(text), self.f_meta)
            return
        if prev == self.S_META:
            self.setFormat(0, len(text), self.f_meta)
            self.setCurrentBlockState(self.S_NORMAL if text.strip() in ("---", "...") else self.S_META)
            return
        # 围栏代码块
        m = self.re_fence.match(text)
        if prev in (self.S_FENCE_BT, self.S_FENCE_TD):
            ch = "`" if prev == self.S_FENCE_BT else "~"
            if m and m.group(1)[0] == ch and not m.group(2).strip():
                self.setFormat(0, len(text), self.f_fence)
                self.setCurrentBlockState(self.S_NORMAL)
            else:
                self.setFormat(0, len(text), self.f_block)
                self.setCurrentBlockState(prev)
            return
        if m and not (m.group(1)[0] == "`" and "`" in m.group(2)):
            self.setFormat(0, len(text), self.f_fence)
            self.setCurrentBlockState(self.S_FENCE_BT if m.group(1)[0] == "`" else self.S_FENCE_TD)
            return
        self.setCurrentBlockState(self.S_NORMAL)
        if not text:
            return
        # 标题
        m = self.re_atx.match(text)
        if m:
            self.setFormat(0, len(text), self.f_head)
            self.setFormat(m.start(1), len(m.group(1)), self.f_marker)
        elif self.re_hr.match(text):
            self.setFormat(0, len(text), self.f_hr)
            return
        elif self.re_tdelim.match(text) and "|" in text:
            self.setFormat(0, len(text), self.f_table)
            return
        else:
            q = self.re_quote.match(text)
            if q:
                self.setFormat(0, len(text), self.f_quote)
                self.setFormat(0, q.end(), self.f_marker)
            lm = self.re_list.match(text)
            if lm:
                self.setFormat(lm.start(1), len(lm.group(1)), self.f_marker)
                tm = self.re_task.match(text)
                if tm:
                    self.setFormat(tm.start(1), len(tm.group(1)), self.f_table)
        # 行内
        self._apply(self.re_bold, self.f_bold, text)
        self._apply(self.re_italic, self.f_italic, text)
        self._apply(self.re_strike, self.f_strike, text)
        for m in self.re_image.finditer(text):
            self.setFormat(m.start(), m.end() - m.start(), self.f_link)
            self.setFormat(m.start(2), m.end(2) - m.start(2), self.f_url)
        for m in self.re_link.finditer(text):
            self.setFormat(m.start(), m.end() - m.start(), self.f_link)
            if m.group(2) is not None:
                self.setFormat(m.start(2), m.end(2) - m.start(2), self.f_url)
        if self.re_linkdef.match(text):
            self.setFormat(0, len(text), self.f_url)
        self._apply(self.re_url, self.f_url, text)
        self._apply(self.re_esc, self.f_esc, text)
        self._apply(self.re_html, self.f_html, text)
        self._apply(self.re_code, self.f_code, text)
        if "|" in text:
            self._apply(self.re_pipe, self.f_table, text)


# ---------------------------------------------------------------------
#  编辑器
# ---------------------------------------------------------------------
class LineNumberArea(QWidget):
    def __init__(self, editor: "MarkdownEditor"):
        super().__init__(editor)
        self.editor = editor

    def sizeHint(self):
        return QSize(self.editor.line_number_width(), 0)

    def paintEvent(self, event):
        self.editor.paint_line_numbers(event)


SNIPPETS = [
    ("/h1", "一级标题", "# $0"), ("/h2", "二级标题", "## $0"), ("/h3", "三级标题", "### $0"),
    ("/h4", "四级标题", "#### $0"), ("/table", "表格 (3列)",
                               "| 列1 | 列2 | 列3 |\n| --- | --- | --- |\n| $0 |  |  |\n|  |  |  |"),
    ("/code", "代码块", "```\n$0\n```"), ("/py", "Python 代码块", "```python\n$0\n```"),
    ("/js", "JavaScript 代码块", "```javascript\n$0\n```"), ("/bash", "Shell 代码块", "```bash\n$0\n```"),
    ("/json", "JSON 代码块", "```json\n$0\n```"),
    ("/image", "图片", "![$0](https://)"), ("/link", "链接", "[$0](https://)"),
    ("/todo", "任务列表", "- [ ] $0"), ("/list", "无序列表", "- $0"), ("/num", "有序列表", "1. $0"),
    ("/quote", "引用", "> $0"), ("/hr", "分隔线", "---\n$0"), ("/bold", "粗体", "**$0**"),
    ("/italic", "斜体", "*$0*"), ("/strike", "删除线", "~~$0~~"), ("/inline", "行内代码", "`$0`"),
    ("/details", "折叠块", "<details>\n<summary>$0</summary>\n\n内容\n\n</details>"),
    ("/meta", "Front Matter", "---\ntitle: $0\ndate: {date}\ntags: []\n---\n"),
    ("/date", "今天日期", "{date}$0"), ("/time", "当前时间", "{datetime}$0"),
    ("/note", "提示块", "> **提示**\n> $0"),
]

OPEN_PAIRS = {"(": ")", "[": "]", "{": "}", '"': '"', "`": "`"}
WRAP_CHARS = {"(": ")", "[": "]", "{": "}", '"': '"', "`": "`", "*": "*", "_": "_", "~": "~", "<": ">"}


class MarkdownEditor(QPlainTextEdit):
    imagePasted = Signal(QImage)
    openFileRequested = Signal(str)
    IMG_EXT = (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp", ".svg")

    def __init__(self, theme: dict, parent=None):
        super().__init__(parent)
        self.theme = theme
        self.line_area = LineNumberArea(self)
        self.setLineWrapMode(QPlainTextEdit.LineWrapMode.WidgetWidth)
        self.setAcceptDrops(True)
        self.setTabChangesFocus(False)
        self.show_line_numbers = True
        self.blockCountChanged.connect(self._update_margin)
        self.updateRequest.connect(self._update_line_area)
        self.cursorPositionChanged.connect(self._highlight_current_line)
        self._update_margin()
        self._highlight_current_line()
        # 补全器
        self.completer = QCompleter(self)
        self.completer.setWidget(self)
        self.completer.setCompletionMode(QCompleter.CompletionMode.PopupCompletion)
        self.completer.setCaseSensitivity(Qt.CaseSensitivity.CaseInsensitive)
        self.completer.setFilterMode(Qt.MatchFlag.MatchStartsWith)
        self.completer.setModel(QStringListModel([f"{k}   {d}" for k, d, _ in SNIPPETS], self.completer))
        self.completer.activated[str].connect(self._insert_completion)
        self._slash_start = -1

    # ---------- 主题 / 字体 ----------
    def apply_theme(self, theme: dict):
        self.theme = theme
        self.setStyleSheet(
            f"QPlainTextEdit{{background:{theme['ed_bg']};color:{theme['ed_fg']};border:none;"
            f"selection-background-color:{theme['ed_sel']};selection-color:{theme['ed_fg']};}}")
        self.line_area.update()
        self._highlight_current_line()

    def set_editor_font(self, size: int):
        fams = set(QFontDatabase.families())
        for name in ("Cascadia Mono", "Consolas", "SF Mono", "Menlo", "JetBrains Mono",
                     "Source Code Pro", "DejaVu Sans Mono", "Noto Sans Mono CJK SC", "Monospace"):
            if name in fams:
                f = QFont(name)
                break
        else:
            f = QFontDatabase.systemFont(QFontDatabase.SystemFont.FixedFont)
        f.setPointSize(size)
        f.setStyleHint(QFont.StyleHint.Monospace)
        self.setFont(f)
        self.setTabStopDistance(4 * self.fontMetrics().horizontalAdvance(" "))
        self._update_margin()

    # ---------- 行号 ----------
    def line_number_width(self) -> int:
        if not self.show_line_numbers:
            return 0
        digits = max(2, len(str(max(1, self.blockCount()))))
        return 18 + self.fontMetrics().horizontalAdvance("9") * digits

    def _update_margin(self, *_):
        self.setViewportMargins(self.line_number_width(), 0, 0, 0)

    def _update_line_area(self, rect, dy):
        if dy:
            self.line_area.scroll(0, dy)
        else:
            self.line_area.update(0, rect.y(), self.line_area.width(), rect.height())
        if rect.contains(self.viewport().rect()):
            self._update_margin()

    def resizeEvent(self, e):
        super().resizeEvent(e)
        cr = self.contentsRect()
        self.line_area.setGeometry(QRect(cr.left(), cr.top(), self.line_number_width(), cr.height()))

    def set_line_numbers(self, on: bool):
        self.show_line_numbers = on
        self.line_area.setVisible(on)
        self._update_margin()
        cr = self.contentsRect()
        self.line_area.setGeometry(QRect(cr.left(), cr.top(), self.line_number_width(), cr.height()))

    def paint_line_numbers(self, event):
        t = self.theme
        p = QPainter(self.line_area)
        p.fillRect(event.rect(), QColor(t["ed_gutter"]))
        block = self.firstVisibleBlock()
        num = block.blockNumber()
        top = round(self.blockBoundingGeometry(block).translated(self.contentOffset()).top())
        bottom = top + round(self.blockBoundingRect(block).height())
        cur = self.textCursor().blockNumber()
        fm = self.fontMetrics()
        w = self.line_area.width() - 8
        while block.isValid() and top <= event.rect().bottom():
            if block.isVisible() and bottom >= event.rect().top():
                p.setPen(QColor(t["h_head"] if num == cur else t["ed_gutter_fg"]))
                p.drawText(0, top, w, fm.height(), Qt.AlignmentFlag.AlignRight, str(num + 1))
            block = block.next()
            top = bottom
            bottom = top + round(self.blockBoundingRect(block).height())
            num += 1

    def _highlight_current_line(self):
        sel = QTextEdit.ExtraSelection()
        fmt = QTextCharFormat()
        fmt.setBackground(QColor(self.theme["ed_line"]))
        fmt.setProperty(QTextFormat.Property.FullWidthSelection, True)
        sel.format = fmt
        sel.cursor = self.textCursor()
        sel.cursor.clearSelection()
        self.setExtraSelections([sel])
        self.line_area.update()

    # ---------- 滚动同步所需的“可视行”换算 ----------
    def visual_to_line(self, v: float) -> float:
        """滚动条数值（可视行）-> 逻辑行（浮点）"""
        blk = self.document().firstBlock()
        acc = 0
        while blk.isValid():
            lc = max(1, blk.lineCount())
            if v < acc + lc:
                return blk.blockNumber() + (v - acc) / lc
            acc += lc
            blk = blk.next()
        return float(self.document().blockCount())

    def line_to_visual(self, f: float) -> float:
        n = int(f)
        blk = self.document().firstBlock()
        acc = 0
        while blk.isValid():
            lc = max(1, blk.lineCount())
            if blk.blockNumber() == n:
                return acc + (f - n) * lc
            acc += lc
            blk = blk.next()
        return float(acc)

    # ---------- 文件拖入 / 粘贴 ----------
    def canInsertFromMimeData(self, source):
        return source.hasImage() or source.hasUrls() or source.hasText()

    def insertFromMimeData(self, source):
        if source.hasUrls():
            local = [u.toLocalFile() for u in source.urls() if u.isLocalFile()]
            if local:
                if len(local) == 1 and local[0].lower().endswith((".md", ".markdown", ".txt")):
                    self.openFileRequested.emit(local[0])
                    return
                imgs = [p for p in local if p.lower().endswith(self.IMG_EXT)]
                if imgs:
                    self.insertPlainText("\n".join(self.image_md(p) for p in imgs))
                    return
        if source.hasImage() and not source.hasText():
            img = source.imageData()
            if isinstance(img, QImage) and not img.isNull():
                self.imagePasted.emit(img)
                return
        if source.hasText():
            self.insertPlainText(source.text())
            return
        super().insertFromMimeData(source)

    base_dir_provider = None   # 由主窗口注入：返回当前文档目录

    def image_md(self, path: str) -> str:
        base = self.base_dir_provider() if self.base_dir_provider else ""
        p = path
        if base:
            try:
                p = os.path.relpath(path, base)
            except ValueError:
                p = path
        p = p.replace("\\", "/").replace(" ", "%20")
        return f"![{os.path.splitext(os.path.basename(path))[0]}]({p})"

    # ---------- 键盘 ----------
    def keyPressEvent(self, e):
        popup = self.completer.popup()
        if popup.isVisible() and e.key() in (Qt.Key.Key_Enter, Qt.Key.Key_Return, Qt.Key.Key_Tab,
                                             Qt.Key.Key_Escape, Qt.Key.Key_Backtab):
            e.ignore()
            return
        key, mods = e.key(), e.modifiers()
        ctrl = bool(mods & (Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.MetaModifier))
        if not ctrl:
            if key in (Qt.Key.Key_Return, Qt.Key.Key_Enter) and not (mods & Qt.KeyboardModifier.ShiftModifier):
                if self._handle_enter():
                    return
            elif key == Qt.Key.Key_Tab and not mods & Qt.KeyboardModifier.ShiftModifier:
                if self._handle_tab():
                    return
            elif key == Qt.Key.Key_Backtab:
                self._outdent()
                return
            elif key == Qt.Key.Key_Backspace and self._handle_backspace():
                return
            elif e.text() and len(e.text()) == 1 and e.text().isprintable():
                if self._handle_char(e.text()):
                    self._update_completion()
                    return
        super().keyPressEvent(e)
        if not ctrl and (e.text() or key == Qt.Key.Key_Backspace):
            self._update_completion()
        elif popup.isVisible():
            popup.hide()

    def _in_fence(self) -> bool:
        return self.textCursor().block().userState() in (1, 2)

    def _char_at(self, pos: int) -> str:
        if pos < 0 or pos >= self.document().characterCount() - 1:
            return ""
        return self.document().characterAt(pos)

    def _handle_char(self, ch: str) -> bool:
        cur = self.textCursor()
        in_code = self._in_fence()
        if cur.hasSelection():
            if ch in WRAP_CHARS and not in_code:
                s, e = cur.selectionStart(), cur.selectionEnd()
                txt = cur.selectedText()
                cur.beginEditBlock()
                cur.insertText(ch + txt + WRAP_CHARS[ch])
                cur.setPosition(s + 1)
                cur.setPosition(e + 1, QTextCursor.MoveMode.KeepAnchor)
                cur.endEditBlock()
                self.setTextCursor(cur)
                return True
            return False
        if in_code:
            return False
        pos = cur.position()
        nxt, prv = self._char_at(pos), self._char_at(pos - 1)
        if ch in ")]}\"`" and nxt == ch:
            # 跳过已自动补全的闭合符
            before = cur.block().text()[:cur.positionInBlock()]
            if ch == "`" and before.endswith("``") and before.strip("`") == "":
                return False
            cur.movePosition(QTextCursor.MoveOperation.Right)
            self.setTextCursor(cur)
            return True
        if ch in OPEN_PAIRS:
            if ch in "\"`" and prv and (prv.isalnum() or prv == ch):
                return False
            if nxt and not (nxt.isspace() or nxt in ")]},.;:!?，。；：！？、"):
                return False
            cur.beginEditBlock()
            cur.insertText(ch + OPEN_PAIRS[ch])
            cur.movePosition(QTextCursor.MoveOperation.Left)
            cur.endEditBlock()
            self.setTextCursor(cur)
            return True
        return False

    def _handle_backspace(self) -> bool:
        cur = self.textCursor()
        if cur.hasSelection():
            return False
        pos = cur.position()
        a, b = self._char_at(pos - 1), self._char_at(pos)
        if a in OPEN_PAIRS and OPEN_PAIRS[a] == b and not self._in_fence():
            cur.beginEditBlock()
            cur.deletePreviousChar()
            cur.deleteChar()
            cur.endEditBlock()
            self.setTextCursor(cur)
            return True
        return False

    LIST_PREFIX = re.compile(r"^(\s*)([-+*]|\d+[.)])(\s+)(\[[ xX]\]\s+)?(.*)$")
    QUOTE_PREFIX = re.compile(r"^(\s*(?:>\s?)+)(.*)$")

    def _handle_enter(self) -> bool:
        cur = self.textCursor()
        if cur.hasSelection():
            return False
        block = cur.block()
        text, pos = block.text(), cur.positionInBlock()
        if self._in_fence() and block.userState() in (1, 2):
            indent = re.match(r"\s*", text).group(0)
            cur.insertText("\n" + indent[:pos])
            self.setTextCursor(cur)
            self.ensureCursorVisible()
            return True
        # 列表
        m = self.LIST_PREFIX.match(text)
        if m and pos >= m.start(5):
            indent, marker, space, task, content = m.groups()
            if not content.strip() and pos >= m.start(5):
                cur.beginEditBlock()
                cur.select(QTextCursor.SelectionType.LineUnderCursor)
                cur.insertText("")
                cur.endEditBlock()
                self.setTextCursor(cur)
                return True
            if marker[0].isdigit():
                num = int(marker[:-1]) + 1
                marker = f"{num}{marker[-1]}"
            new = "\n" + indent + marker + space + ("[ ] " if task else "")
            cur.insertText(new)
            self.setTextCursor(cur)
            self.ensureCursorVisible()
            return True
        # 引用
        m = self.QUOTE_PREFIX.match(text)
        if m and pos >= len(m.group(1)):
            if not m.group(2).strip():
                cur.select(QTextCursor.SelectionType.LineUnderCursor)
                cur.insertText("")
                self.setTextCursor(cur)
                return True
            cur.insertText("\n" + m.group(1))
            self.setTextCursor(cur)
            self.ensureCursorVisible()
            return True
        # 表格行
        st = text.strip()
        if st.startswith("|") and st.endswith("|") and len(st) > 1 and pos >= len(text.rstrip()):
            ncols = len(re.split(r"(?<!\\)\|", st.strip("|")))
            if not st.replace("|", "").strip():
                cur.select(QTextCursor.SelectionType.LineUnderCursor)
                cur.insertText("")
                self.setTextCursor(cur)
                return True
            if not re.match(r"^\|?\s*:?-+:?\s*(\|\s*:?-+:?\s*)*\|?$", st):
                indent = re.match(r"\s*", text).group(0)
                row = "\n" + indent + "| " + " | ".join([""] * ncols) + " |"
                cur.insertText(row)
                cur.movePosition(QTextCursor.MoveOperation.StartOfBlock)
                cur.movePosition(QTextCursor.MoveOperation.Right, QTextCursor.MoveMode.MoveAnchor,
                                 len(indent) + 2)
                self.setTextCursor(cur)
                self.ensureCursorVisible()
                return True
        return False

    def _handle_tab(self) -> bool:
        cur = self.textCursor()
        if cur.hasSelection() and cur.document().findBlock(cur.selectionStart()) != \
                cur.document().findBlock(cur.selectionEnd()):
            self._indent_lines(1)
            return True
        text = cur.block().text()
        if self._in_fence():
            return False
        if self.LIST_PREFIX.match(text):
            self._indent_lines(1)
            return True
        st = text.strip()
        if st.startswith("|"):
            pos = cur.positionInBlock()
            nxt = text.find("|", pos)
            if nxt >= 0 and nxt + 1 < len(text.rstrip()):
                cur.setPosition(cur.block().position() + nxt + 1)
                cur.movePosition(QTextCursor.MoveOperation.Right, QTextCursor.MoveMode.MoveAnchor,
                                 1 if text[nxt + 1:nxt + 2] == " " else 0)
                self.setTextCursor(cur)
                return True
            nb = cur.block().next()
            if nb.isValid() and nb.text().strip().startswith("|"):
                if re.match(r"^\s*\|?\s*:?-+", nb.text()):
                    nb = nb.next()
                if nb.isValid():
                    off = nb.text().find("|") + 1
                    cur.setPosition(nb.position() + off + (1 if nb.text()[off:off + 1] == " " else 0))
                    self.setTextCursor(cur)
                    return True
        cur.insertText("    ")
        return True

    def _selected_blocks(self):
        cur = self.textCursor()
        doc = self.document()
        a = doc.findBlock(cur.selectionStart())
        b = doc.findBlock(cur.selectionEnd())
        if cur.hasSelection() and cur.selectionEnd() == b.position() and b != a:
            b = b.previous()
        out = []
        blk = a
        while blk.isValid():
            out.append(blk)
            if blk == b:
                break
            blk = blk.next()
        return out

    def _indent_lines(self, direction: int):
        cur = self.textCursor()
        blocks = self._selected_blocks()
        cur.beginEditBlock()
        for blk in blocks:
            c = QTextCursor(blk)
            if direction > 0:
                c.insertText("    ")
            else:
                n = len(blk.text()) - len(blk.text().lstrip(" "))
                k = min(4, n)
                if k == 0 and blk.text().startswith("\t"):
                    k = 1
                if k:
                    c.movePosition(QTextCursor.MoveOperation.Right, QTextCursor.MoveMode.KeepAnchor, k)
                    c.removeSelectedText()
        cur.endEditBlock()

    def _outdent(self):
        self._indent_lines(-1)

    # ---------- 自动补全 ----------
    def _update_completion(self):
        cur = self.textCursor()
        before = cur.block().text()[:cur.positionInBlock()]
        m = re.search(r"(?:^|\s)(/\w*)$", before)
        popup = self.completer.popup()
        if not m or self._in_fence():
            popup.hide()
            return
        prefix = m.group(1)
        self._slash_start = cur.position() - len(prefix)
        self.completer.setCompletionPrefix(prefix)
        if self.completer.completionCount() == 0:
            popup.hide()
            return
        popup.setCurrentIndex(self.completer.completionModel().index(0, 0))
        r = self.cursorRect()
        r.setWidth(popup.sizeHintForColumn(0) + popup.verticalScrollBar().sizeHint().width() + 16)
        self.completer.complete(r)

    def _insert_completion(self, text: str):
        key = text.split()[0]
        for k, _d, body in SNIPPETS:
            if k == key:
                break
        else:
            return
        now = datetime.now()
        body = body.replace("{date}", now.strftime("%Y-%m-%d")).replace("{datetime}", now.strftime("%Y-%m-%d %H:%M"))
        idx = body.find("$0")
        body = body.replace("$0", "")
        cur = self.textCursor()
        start = self._slash_start if self._slash_start >= 0 else cur.position() - len(key)
        cur.beginEditBlock()
        cur.setPosition(start)
        cur.setPosition(self.textCursor().position(), QTextCursor.MoveMode.KeepAnchor)
        cur.insertText(body)
        cur.setPosition(start + (idx if idx >= 0 else len(body)))
        cur.endEditBlock()
        self.setTextCursor(cur)

    # ---------- 快捷格式化 ----------
    def _range_text(self, a: int, b: int) -> str:
        if a < 0 or b > self.document().characterCount() - 1 or a > b:
            return ""
        c = QTextCursor(self.document())
        c.setPosition(a)
        c.setPosition(b, QTextCursor.MoveMode.KeepAnchor)
        return c.selectedText()

    def toggle_inline(self, mark: str, mark_end: Optional[str] = None, placeholder: str = "文本"):
        end_mark = mark_end if mark_end is not None else mark
        cur = self.textCursor()
        if not cur.hasSelection():
            c2 = QTextCursor(cur)
            c2.select(QTextCursor.SelectionType.WordUnderCursor)
            if c2.hasSelection() and re.fullmatch(r"[\w\u4e00-\u9fff]+", c2.selectedText()):
                cur = c2
        cur.beginEditBlock()
        if cur.hasSelection():
            s, e = cur.selectionStart(), cur.selectionEnd()
            sel = cur.selectedText()
            lm, rm = len(mark), len(end_mark)
            if len(sel) >= lm + rm and sel.startswith(mark) and sel.endswith(end_mark):
                inner = sel[lm:len(sel) - rm]
                cur.insertText(inner)
                cur.setPosition(s)
                cur.setPosition(s + len(inner), QTextCursor.MoveMode.KeepAnchor)
            elif self._range_text(s - lm, s) == mark and self._range_text(e, e + rm) == end_mark and \
                    not (lm == 1 and (self._range_text(s - 2, s - 1) == mark or self._range_text(e + 1, e + 2) == end_mark)):
                c3 = QTextCursor(self.document())
                c3.setPosition(s - lm)
                c3.setPosition(e + rm, QTextCursor.MoveMode.KeepAnchor)
                c3.insertText(sel)
                cur = QTextCursor(self.document())
                cur.setPosition(s - lm)
                cur.setPosition(s - lm + len(sel), QTextCursor.MoveMode.KeepAnchor)
            else:
                cur.insertText(mark + sel + end_mark)
                cur.setPosition(s + lm)
                cur.setPosition(s + lm + len(sel), QTextCursor.MoveMode.KeepAnchor)
        else:
            s = cur.position()
            cur.insertText(mark + placeholder + end_mark)
            cur.setPosition(s + len(mark))
            cur.setPosition(s + len(mark) + len(placeholder), QTextCursor.MoveMode.KeepAnchor)
        cur.endEditBlock()
        self.setTextCursor(cur)

    def set_heading(self, level: int):
        blocks = self._selected_blocks()
        cur = self.textCursor()
        cur.beginEditBlock()
        cur_levels = []
        for blk in blocks:
            m = re.match(r"^(#{1,6})\s+", blk.text())
            cur_levels.append(len(m.group(1)) if m else 0)
        remove = level > 0 and all(l == level for l in cur_levels)
        for blk in blocks:
            c = QTextCursor(blk)
            c.select(QTextCursor.SelectionType.LineUnderCursor)
            body = re.sub(r"^#{1,6}\s+", "", blk.text())
            c.insertText(body if (remove or level == 0) else "#" * level + " " + body)
        cur.endEditBlock()

    def toggle_line_prefix(self, kind: str):
        pats = {"bullet": r"^(\s*)[-+*]\s+(?!\[[ xX]\])", "ordered": r"^(\s*)\d+[.)]\s+",
                "task": r"^(\s*)[-+*]\s+\[[ xX]\]\s+", "quote": r"^(\s*)>\s?"}
        any_prefix = r"^(\s*)(?:[-+*]\s+\[[ xX]\]\s+|[-+*]\s+|\d+[.)]\s+|>\s?)"
        blocks = [b for b in self._selected_blocks()]
        non_empty = [b for b in blocks if b.text().strip()] or blocks
        remove = all(re.match(pats[kind], b.text()) for b in non_empty)
        cur = self.textCursor()
        cur.beginEditBlock()
        n = 1
        for blk in blocks:
            text = blk.text()
            if not text.strip() and len(blocks) > 1:
                continue
            body = re.sub(any_prefix if kind != "quote" or not remove else pats["quote"], r"\1", text, count=1) \
                if (remove or kind != "quote") else text
            indent = re.match(r"\s*", body).group(0)
            body = body[len(indent):]
            if remove:
                new = indent + body
            elif kind == "bullet":
                new = f"{indent}- {body}"
            elif kind == "ordered":
                new = f"{indent}{n}. {body}"
                n += 1
            elif kind == "task":
                new = f"{indent}- [ ] {body}"
            else:
                new = f"{indent}> {body}"
            c = QTextCursor(blk)
            c.select(QTextCursor.SelectionType.LineUnderCursor)
            c.insertText(new)
        cur.endEditBlock()

    def insert_code_block(self):
        cur = self.textCursor()
        cur.beginEditBlock()
        if cur.hasSelection():
            s = cur.selectionStart()
            txt = cur.selectedText().replace("\u2029", "\n")
            cur.insertText("```\n" + txt + "\n```")
            cur.setPosition(s + 3)
        else:
            s = cur.position()
            prefix = "" if cur.positionInBlock() == 0 else "\n"
            cur.insertText(prefix + "```\n\n```")
            cur.setPosition(s + len(prefix) + 4)
        cur.endEditBlock()
        self.setTextCursor(cur)

    def insert_link(self):
        cur = self.textCursor()
        cur.beginEditBlock()
        s = cur.selectionStart()
        if cur.hasSelection():
            txt = cur.selectedText().replace("\u2029", " ")
            if re.match(r"^(https?://|www\.)\S+$", txt):
                cur.insertText(f"[链接]({txt})")
                cur.setPosition(s + 1)
                cur.setPosition(s + 3, QTextCursor.MoveMode.KeepAnchor)
            else:
                cur.insertText(f"[{txt}](https://)")
                a = s + len(txt) + 3
                cur.setPosition(a)
                cur.setPosition(a + 8, QTextCursor.MoveMode.KeepAnchor)
        else:
            cur.insertText("[链接文字](https://)")
            cur.setPosition(s + 1)
            cur.setPosition(s + 5, QTextCursor.MoveMode.KeepAnchor)
        cur.endEditBlock()
        self.setTextCursor(cur)

    def insert_table(self, rows: int, cols: int):
        head = "| " + " | ".join(f"列{i + 1}" for i in range(cols)) + " |"
        sep = "| " + " | ".join("---" for _ in range(cols)) + " |"
        body = ["| " + " | ".join("" for _ in range(cols)) + " |" for _ in range(rows)]
        cur = self.textCursor()
        prefix = "" if cur.positionInBlock() == 0 else "\n"
        cur.insertText(prefix + "\n".join([head, sep] + body) + "\n")
        self.setTextCursor(cur)

    def insert_hr(self):
        cur = self.textCursor()
        prefix = "" if cur.positionInBlock() == 0 else "\n"
        cur.insertText(prefix + "\n---\n\n")
        self.setTextCursor(cur)

    def goto_line(self, line: int, center: bool = True):
        blk = self.document().findBlockByNumber(max(0, line))
        if not blk.isValid():
            return
        cur = QTextCursor(blk)
        self.setTextCursor(cur)
        if center:
            self.centerCursor()
        self.setFocus()


# ---------------------------------------------------------------------
#  预览浏览器
# ---------------------------------------------------------------------
class PreviewBrowser(QTextBrowser):
    resized = Signal()
    imagesChanged = Signal()
    jumpToY = Signal(float)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.base_dir = ""
        self._cache: Dict[str, QImage] = {}
        self._pending = set()
        self.nam = QNetworkAccessManager(self)
        self.setOpenLinks(False)
        self.setOpenExternalLinks(False)
        self.setReadOnly(True)

    def _placeholder(self, text: str) -> QImage:
        img = QImage(260, 48, QImage.Format.Format_ARGB32)
        img.fill(QColor(128, 128, 128, 40))
        p = QPainter(img)
        p.setPen(QColor(128, 128, 128))
        p.drawText(img.rect(), Qt.AlignmentFlag.AlignCenter, text)
        p.end()
        return img

    def _fit(self, img: QImage) -> QImage:
        avail = max(120, self.viewport().width() - 70)
        if img.width() > avail:
            return img.scaledToWidth(avail, Qt.TransformationMode.SmoothTransformation)
        return img

    def loadResource(self, rtype, url):
        t = getattr(rtype, "value", rtype)
        if int(t) == 2:   # ImageResource
            img = self._load_image(url)
            if img is not None:
                return self._fit(img)
        return super().loadResource(rtype, url)

    def _load_image(self, url: QUrl) -> Optional[QImage]:
        scheme = url.scheme().lower()
        key = url.toString()
        if scheme == "data":
            if key in self._cache:
                return self._cache[key]
            try:
                head, data = key.split(",", 1)
                raw = base64.b64decode(data) if ";base64" in head else urllib.parse.unquote_to_bytes(data)
                img = QImage()
                img.loadFromData(raw)
                if not img.isNull():
                    self._cache[key] = img
                    return img
            except Exception:
                pass
            return self._placeholder("[无效的 data 图片]")
        if scheme in ("http", "https"):
            if key in self._cache:
                return self._cache[key]
            if key not in self._pending:
                self._pending.add(key)
                req = QNetworkRequest(url)
                req.setAttribute(QNetworkRequest.Attribute.RedirectPolicyAttribute,
                                 QNetworkRequest.RedirectPolicy.NoLessSafeRedirectPolicy)
                req.setRawHeader(QByteArray(b"User-Agent"), QByteArray(b"Mozilla/5.0 MarkdownPad"))
                req.setTransferTimeout(15000)
                reply = self.nam.get(req)
                reply.finished.connect(lambda r=reply, k=key: self._net_done(r, k))
            return self._placeholder("图片加载中…")
        # 本地文件
        if key in self._cache:
            return self._cache[key]
        if scheme == "file":
            path = url.toLocalFile()
        else:
            path = urllib.parse.unquote(url.path() or key)
        if not os.path.isabs(path):
            path = os.path.join(self.base_dir or os.getcwd(), path)
        if os.path.isfile(path):
            img = QImage(path)
            if not img.isNull():
                self._cache[key] = img
                return img
        return self._placeholder("[图片不存在] " + os.path.basename(path)[:30])

    def _net_done(self, reply: QNetworkReply, key: str):
        img = QImage()
        ok = reply.error() == QNetworkReply.NetworkError.NoError and img.loadFromData(reply.readAll())
        self._cache[key] = img if ok and not img.isNull() else self._placeholder("[图片加载失败]")
        self._pending.discard(key)
        reply.deleteLater()
        self.imagesChanged.emit()

    def resizeEvent(self, e):
        super().resizeEvent(e)
        self.resized.emit()

    def mouseDoubleClickEvent(self, e):
        y = e.position().y() + self.verticalScrollBar().value()
        self.jumpToY.emit(float(y))
        super().mouseDoubleClickEvent(e)


# ---------------------------------------------------------------------
#  查找 / 替换、插入表格 对话框
# ---------------------------------------------------------------------
class FindReplaceDialog(QDialog):
    def __init__(self, editor: MarkdownEditor, parent=None):
        super().__init__(parent)
        self.editor = editor
        self.setWindowTitle("查找与替换")
        self.setWindowFlag(Qt.WindowType.WindowStaysOnTopHint, True)
        lay = QVBoxLayout(self)
        form = QFormLayout()
        self.find_edit, self.rep_edit = QLineEdit(), QLineEdit()
        form.addRow("查找：", self.find_edit)
        form.addRow("替换为：", self.rep_edit)
        lay.addLayout(form)
        opts = QHBoxLayout()
        self.case_cb, self.word_cb, self.re_cb = QCheckBox("区分大小写"), QCheckBox("全词"), QCheckBox("正则")
        for c in (self.case_cb, self.word_cb, self.re_cb):
            opts.addWidget(c)
        lay.addLayout(opts)
        btns = QHBoxLayout()
        for text, fn in (("上一个", lambda: self.find(True)), ("下一个", lambda: self.find(False)),
                         ("替换", self.replace_one), ("全部替换", self.replace_all)):
            b = QPushButton(text)
            b.clicked.connect(fn)
            btns.addWidget(b)
        lay.addLayout(btns)
        self.status = QLabel("")
        lay.addWidget(self.status)
        self.find_edit.returnPressed.connect(lambda: self.find(False))

    def open_with_selection(self):
        sel = self.editor.textCursor().selectedText()
        if sel and "\u2029" not in sel:
            self.find_edit.setText(sel)
        self.show()
        self.raise_()
        self.activateWindow()
        self.find_edit.setFocus()
        self.find_edit.selectAll()

    def _pattern(self) -> Optional["re.Pattern"]:
        t = self.find_edit.text()
        if not t:
            return None
        p = t if self.re_cb.isChecked() else re.escape(t)
        if self.word_cb.isChecked():
            p = r"\b" + p + r"\b"
        try:
            return re.compile(p, 0 if self.case_cb.isChecked() else re.I | re.M)
        except re.error as ex:
            self.status.setText(f"正则错误：{ex}")
            return None

    def find(self, backward: bool = False) -> bool:
        pat = self._pattern()
        if not pat:
            return False
        text = self.editor.toPlainText()
        cur = self.editor.textCursor()
        if backward:
            ms = [m for m in pat.finditer(text) if m.end() <= cur.selectionStart()]
            m = ms[-1] if ms else None
            if not m:
                ms = list(pat.finditer(text))
                m = ms[-1] if ms else None
        else:
            m = pat.search(text, cur.selectionEnd())
            if not m:
                m = pat.search(text, 0)
        if not m:
            self.status.setText("未找到")
            return False
        c = self.editor.textCursor()
        c.setPosition(m.start())
        c.setPosition(m.end(), QTextCursor.MoveMode.KeepAnchor)
        self.editor.setTextCursor(c)
        self.editor.centerCursor()
        self.status.setText("")
        return True

    def replace_one(self):
        pat = self._pattern()
        if not pat:
            return
        cur = self.editor.textCursor()
        sel = cur.selectedText()
        if cur.hasSelection() and pat.fullmatch(sel):
            rep = pat.sub(self.rep_edit.text(), sel, count=1) if self.re_cb.isChecked() else self.rep_edit.text()
            cur.insertText(rep)
        self.find(False)

    def replace_all(self):
        pat = self._pattern()
        if not pat:
            return
        text = self.editor.toPlainText()
        rep = self.rep_edit.text()
        try:
            new, n = pat.subn((lambda m: rep) if not self.re_cb.isChecked() else rep, text)
        except re.error as ex:
            self.status.setText(f"替换错误：{ex}")
            return
        if n:
            c = self.editor.textCursor()
            c.beginEditBlock()
            c.select(QTextCursor.SelectionType.Document)
            c.insertText(new)
            c.endEditBlock()
        self.status.setText(f"已替换 {n} 处")


class TableDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("插入表格")
        form = QFormLayout(self)
        self.rows, self.cols = QSpinBox(), QSpinBox()
        self.rows.setRange(1, 50)
        self.rows.setValue(3)
        self.cols.setRange(1, 20)
        self.cols.setValue(3)
        form.addRow("数据行数：", self.rows)
        form.addRow("列数：", self.cols)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        form.addRow(bb)


# ---------------------------------------------------------------------
#  主窗口
# ---------------------------------------------------------------------
def apply_app_theme(app: QApplication, name: str):
    t = THEMES[name]
    app.setStyle("Fusion")
    p = QPalette()
    if name == "dark":
        p.setColor(QPalette.ColorRole.Window, QColor("#2b2f36"))
        p.setColor(QPalette.ColorRole.WindowText, QColor("#d7dae0"))
        p.setColor(QPalette.ColorRole.Base, QColor(t["ed_bg"]))
        p.setColor(QPalette.ColorRole.AlternateBase, QColor("#2b2f36"))
        p.setColor(QPalette.ColorRole.Text, QColor(t["fg"]))
        p.setColor(QPalette.ColorRole.Button, QColor("#323842"))
        p.setColor(QPalette.ColorRole.ButtonText, QColor("#d7dae0"))
        p.setColor(QPalette.ColorRole.ToolTipBase, QColor("#323842"))
        p.setColor(QPalette.ColorRole.ToolTipText, QColor("#d7dae0"))
        p.setColor(QPalette.ColorRole.Highlight, QColor("#3d6fb6"))
        p.setColor(QPalette.ColorRole.HighlightedText, QColor("#ffffff"))
        p.setColor(QPalette.ColorRole.PlaceholderText, QColor("#7f8791"))
        p.setColor(QPalette.ColorRole.Link, QColor(t["link"]))
        for role in (QPalette.ColorRole.Text, QPalette.ColorRole.WindowText, QPalette.ColorRole.ButtonText):
            p.setColor(QPalette.ColorGroup.Disabled, role, QColor("#7f8791"))
        app.setPalette(p)
    else:
        app.setPalette(app.style().standardPalette())


class MainWindow(QMainWindow):
    def __init__(self, path: Optional[str] = None):
        super().__init__()
        self.settings = QSettings("MarkdownPad", "MarkdownPad")
        self.theme_name = self.settings.value("theme", "light")
        if self.theme_name not in THEMES:
            self.theme_name = "light"
        self.font_size = int(self.settings.value("font_size", 12))
        self.sync_enabled = str(self.settings.value("sync", "true")) == "true"
        self.file_path: Optional[str] = None
        self.encoding, self.newline = "utf-8", "\n"
        self.parser = MarkdownParser()
        self.ast: Optional[Document] = None
        self._sync_lock = False
        self._map_lines: List[float] = []
        self._map_ys: List[float] = []
        self._map_cache = None
        self._has_images = False
        self._last_render_width = 0

        self.editor = MarkdownEditor(THEMES[self.theme_name])
        self.editor.base_dir_provider = self.base_dir
        self.editor.set_editor_font(self.font_size)
        self.highlighter = MarkdownHighlighter(self.editor.document(), THEMES[self.theme_name])
        self.preview = PreviewBrowser()
        self.preview.document().setDocumentMargin(28)
        self.splitter = QSplitter(Qt.Orientation.Horizontal)
        self.splitter.addWidget(self.editor)
        self.splitter.addWidget(self.preview)
        self.splitter.setStretchFactor(0, 1)
        self.splitter.setStretchFactor(1, 1)
        self.splitter.setChildrenCollapsible(False)
        self.setCentralWidget(self.splitter)

        self._build_outline()
        self._build_actions()
        self._build_menus()
        self._build_toolbar()
        self._build_statusbar()

        self.find_dialog = FindReplaceDialog(self.editor, self)

        self.render_timer = QTimer(self)
        self.render_timer.setSingleShot(True)
        self.render_timer.setInterval(180)
        self.render_timer.timeout.connect(self.render_preview)
        self.resize_timer = QTimer(self)
        self.resize_timer.setSingleShot(True)
        self.resize_timer.setInterval(350)
        self.resize_timer.timeout.connect(self._on_preview_resized)

        self.editor.textChanged.connect(self.render_timer.start)
        self.editor.document().modificationChanged.connect(self._update_title)
        self.editor.cursorPositionChanged.connect(self._update_status)
        self.editor.textChanged.connect(self._update_status)
        self.editor.verticalScrollBar().valueChanged.connect(self._on_editor_scroll)
        self.preview.verticalScrollBar().valueChanged.connect(self._on_preview_scroll)
        self.preview.anchorClicked.connect(self._on_anchor_clicked)
        self.preview.resized.connect(self.resize_timer.start)
        self.preview.imagesChanged.connect(self.render_timer.start)
        self.preview.jumpToY.connect(self._on_preview_double_click)
        self.editor.imagePasted.connect(self.paste_image)
        self.editor.openFileRequested.connect(self.open_file)

        self.apply_theme(self.theme_name, first=True)
        geo = self.settings.value("geometry")
        if geo:
            self.restoreGeometry(geo)
        else:
            self.resize(1280, 780)
        self.setAcceptDrops(True)
        self.editor.set_line_numbers(str(self.settings.value("line_numbers", "true")) == "true")
        self.act_linenum.setChecked(self.editor.show_line_numbers)
        self.act_wrap.setChecked(True)
        self.act_sync.setChecked(self.sync_enabled)

        if path and os.path.isfile(path):
            self.open_file(path)
        else:
            self.editor.setPlainText(WELCOME_TEXT)
            self.editor.document().setModified(False)
            self.render_preview()
        self._update_title()
        self._update_status()

    # ---------- 基础 ----------
    def base_dir(self) -> str:
        return os.path.dirname(os.path.abspath(self.file_path)) if self.file_path else ""

    def _build_outline(self):
        self.outline = QTreeWidget()
        self.outline.setHeaderHidden(True)
        self.outline.itemClicked.connect(lambda it, _c: self.editor.goto_line(it.data(0, Qt.ItemDataRole.UserRole), False)
                                         if it.data(0, Qt.ItemDataRole.UserRole) is not None else None)
        self.outline_dock = QDockWidget("大纲", self)
        self.outline_dock.setObjectName("outline")
        self.outline_dock.setWidget(self.outline)
        self.addDockWidget(Qt.DockWidgetArea.LeftDockWidgetArea, self.outline_dock)
        self.outline_dock.hide()

    def _update_outline(self, headings: List[Tuple[int, str, int]]):
        if not self.outline_dock.isVisible():
            self._pending_outline = headings
            return
        self.outline.setUpdatesEnabled(False)
        self.outline.clear()
        stack: List[Tuple[int, QTreeWidgetItem]] = []
        for level, text, line in headings:
            item = QTreeWidgetItem([text or "(空标题)"])
            item.setData(0, Qt.ItemDataRole.UserRole, line)
            while stack and stack[-1][0] >= level:
                stack.pop()
            if stack:
                stack[-1][1].addChild(item)
            else:
                self.outline.addTopLevelItem(item)
            stack.append((level, item))
        self.outline.expandAll()
        self.outline.setUpdatesEnabled(True)

    # ---------- 动作 / 菜单 ----------
    def _act(self, text, slot, shortcut=None, checkable=False, tip=None) -> QAction:
        a = QAction(text, self)
        if shortcut:
            a.setShortcut(QKeySequence(shortcut))
        a.setCheckable(checkable)
        if tip:
            a.setStatusTip(tip)
            a.setToolTip(f"{tip}  ({shortcut})" if shortcut else tip)
        if checkable:
            a.toggled.connect(slot)
        else:
            a.triggered.connect(lambda _=False, s=slot: s())
        return a

    def _build_actions(self):
        ed = self.editor
        A = self._act
        self.act_new = A("新建", self.new_file, "Ctrl+N")
        self.act_open = A("打开…", self.open_dialog, "Ctrl+O")
        self.act_save = A("保存", self.save_file, "Ctrl+S")
        self.act_saveas = A("另存为…", self.save_file_as, "Ctrl+Shift+S")
        self.act_exp_html = A("导出 HTML…", self.export_html, "Ctrl+Shift+E")
        self.act_exp_pdf = A("导出 PDF…", self.export_pdf, "Ctrl+Shift+P")
        self.act_exp_md = A("导出规范化 Markdown…", self.export_normalized_md)
        self.act_quit = A("退出", self.close, "Ctrl+Q")
        self.act_undo = A("撤销", ed.undo)
        self.act_redo = A("重做", ed.redo)
        self.act_cut = A("剪切", ed.cut)
        self.act_copy = A("复制", ed.copy)
        self.act_paste = A("粘贴", ed.paste)
        self.act_selall = A("全选", ed.selectAll)
        self.act_find = A("查找 / 替换…", lambda: self.find_dialog.open_with_selection(), "Ctrl+F")
        self.act_goto = A("跳转到行…", self.goto_line_dialog, "Ctrl+G")
        self.act_bold = A("B", lambda: ed.toggle_inline("**", placeholder="粗体"), "Ctrl+B", tip="粗体")
        self.act_italic = A("I", lambda: ed.toggle_inline("*", placeholder="斜体"), "Ctrl+I", tip="斜体")
        self.act_strike = A("S", lambda: ed.toggle_inline("~~", placeholder="删除线"), "Ctrl+Shift+X", tip="删除线")
        self.act_icode = A("`code`", lambda: ed.toggle_inline("`", placeholder="代码"), "Ctrl+`", tip="行内代码")
        self.act_h = [A(f"H{i}", (lambda n=i: ed.set_heading(n)), f"Ctrl+{i}", tip=f"{i} 级标题") for i in range(1, 7)]
        self.act_h0 = A("正文", lambda: ed.set_heading(0), "Ctrl+0", tip="转为正文")
        self.act_ul = A("• 列表", lambda: ed.toggle_line_prefix("bullet"), "Ctrl+Shift+U", tip="无序列表")
        self.act_ol = A("1. 列表", lambda: ed.toggle_line_prefix("ordered"), "Ctrl+Shift+O", tip="有序列表")
        self.act_task = A("☑ 任务", lambda: ed.toggle_line_prefix("task"), "Ctrl+Shift+K", tip="任务列表")
        self.act_quote = A("❝ 引用", lambda: ed.toggle_line_prefix("quote"), "Ctrl+Shift+Q", tip="引用")
        self.act_codeblock = A("代码块", ed.insert_code_block, "Ctrl+Shift+C", tip="代码块")
        self.act_link = A("链接", ed.insert_link, "Ctrl+K", tip="插入链接")
        self.act_image = A("图片", self.insert_image_dialog, "Ctrl+Shift+I", tip="插入图片")
        self.act_table = A("表格", self.insert_table_dialog, "Ctrl+T", tip="插入表格")
        self.act_hr = A("分隔线", ed.insert_hr, "Ctrl+Shift+H", tip="插入分隔线")
        self.act_format = A("格式化整个文档（规范化）", self.format_document, "Ctrl+Shift+F")
        self.act_view_both = A("编辑 + 预览", lambda: self.set_view("both"), "F6", checkable=False)
        self.act_view_edit = A("仅编辑", lambda: self.set_view("edit"), "F7")
        self.act_view_prev = A("仅预览", lambda: self.set_view("preview"), "F8")
        self.act_outline = A("大纲面板", lambda c: self._toggle_outline(c), "F4", checkable=True)
        self.act_sync = A("同步滚动", self._set_sync, "F5", checkable=True)
        self.act_linenum = A("显示行号", lambda c: (self.editor.set_line_numbers(c),
                                                    self.settings.setValue("line_numbers", "true" if c else "false")),
                             checkable=True)
        self.act_wrap = A("自动换行", lambda c: self.editor.setLineWrapMode(
            QPlainTextEdit.LineWrapMode.WidgetWidth if c else QPlainTextEdit.LineWrapMode.NoWrap), checkable=True)
        self.act_theme = A("切换深色 / 浅色主题", self.toggle_theme, "Ctrl+Shift+D")
        self.act_zoom_in = A("放大字体", lambda: self.zoom(1), "Ctrl+=")
        self.act_zoom_out = A("缩小字体", lambda: self.zoom(-1), "Ctrl+-")
        self.act_about = A("关于", self.about)
        self.act_help = A("Markdown 快捷键与语法速查", self.show_help, "F1")

    def _build_menus(self):
        mb = self.menuBar()
        m = mb.addMenu("文件(&F)")
        for a in (self.act_new, self.act_open):
            m.addAction(a)
        self.recent_menu = m.addMenu("最近打开")
        self._refresh_recent()
        m.addSeparator()
        for a in (self.act_save, self.act_saveas):
            m.addAction(a)
        m.addSeparator()
        for a in (self.act_exp_html, self.act_exp_pdf, self.act_exp_md):
            m.addAction(a)
        m.addSeparator()
        m.addAction(self.act_quit)

        m = mb.addMenu("编辑(&E)")
        for a in (self.act_undo, self.act_redo):
            m.addAction(a)
        m.addSeparator()
        for a in (self.act_cut, self.act_copy, self.act_paste, self.act_selall):
            m.addAction(a)
        m.addSeparator()
        m.addAction(self.act_find)
        m.addAction(self.act_goto)

        m = mb.addMenu("格式(&M)")
        for a in (self.act_bold, self.act_italic, self.act_strike, self.act_icode):
            m.addAction(a)
        hm = m.addMenu("标题")
        for a in self.act_h + [self.act_h0]:
            hm.addAction(a)
        m.addSeparator()
        for a in (self.act_ul, self.act_ol, self.act_task, self.act_quote):
            m.addAction(a)
        m.addSeparator()
        for a in (self.act_codeblock, self.act_link, self.act_image, self.act_table, self.act_hr):
            m.addAction(a)
        m.addSeparator()
        m.addAction(self.act_format)

        m = mb.addMenu("视图(&V)")
        for a in (self.act_view_both, self.act_view_edit, self.act_view_prev):
            m.addAction(a)
        m.addSeparator()
        for a in (self.act_outline, self.act_sync, self.act_linenum, self.act_wrap):
            m.addAction(a)
        m.addSeparator()
        for a in (self.act_theme, self.act_zoom_in, self.act_zoom_out):
            m.addAction(a)

        m = mb.addMenu("帮助(&H)")
        m.addAction(self.act_help)
        m.addAction(self.act_about)

    def _build_toolbar(self):
        tb = QToolBar("工具栏")
        tb.setObjectName("toolbar")
        tb.setMovable(False)
        self.addToolBar(tb)
        f = QFont()
        for a in (self.act_new, self.act_open, self.act_save):
            tb.addAction(a)
        tb.addSeparator()
        for a, style in ((self.act_bold, "bold"), (self.act_italic, "italic"), (self.act_strike, "strike"),
                         (self.act_icode, "")):
            tb.addAction(a)
        tb.addSeparator()
        for a in self.act_h[:3]:
            tb.addAction(a)
        tb.addSeparator()
        for a in (self.act_ul, self.act_ol, self.act_task, self.act_quote):
            tb.addAction(a)
        tb.addSeparator()
        for a in (self.act_link, self.act_image, self.act_table, self.act_codeblock, self.act_hr):
            tb.addAction(a)
        tb.addSeparator()
        tb.addAction(self.act_view_both)
        tb.addAction(self.act_view_edit)
        tb.addAction(self.act_view_prev)
        tb.addAction(self.act_theme)
        w = tb.widgetForAction(self.act_bold)
        if w:
            ff = w.font()
            ff.setBold(True)
            w.setFont(ff)
        w = tb.widgetForAction(self.act_italic)
        if w:
            ff = w.font()
            ff.setItalic(True)
            w.setFont(ff)
        w = tb.widgetForAction(self.act_strike)
        if w:
            ff = w.font()
            ff.setStrikeOut(True)
            w.setFont(ff)

    def _build_statusbar(self):
        sb = self.statusBar()
        self.lbl_pos, self.lbl_count, self.lbl_enc = QLabel(), QLabel(), QLabel()
        for l in (self.lbl_pos, self.lbl_count, self.lbl_enc):
            l.setContentsMargins(10, 0, 10, 0)
            sb.addPermanentWidget(l)

    # ---------- 状态 ----------
    def _update_title(self, *_):
        name = os.path.basename(self.file_path) if self.file_path else "未命名.md"
        mod = "● " if self.editor.document().isModified() else ""
        self.setWindowTitle(f"{mod}{name} — {APP_NAME}")

    def _update_status(self, *_):
        cur = self.editor.textCursor()
        self.lbl_pos.setText(f"行 {cur.blockNumber() + 1}，列 {cur.positionInBlock() + 1}")
        text = self.editor.toPlainText()
        words = len(re.findall(r"[\u4e00-\u9fff]", text)) + len(re.findall(r"[A-Za-z0-9_]+", text))
        self.lbl_count.setText(f"字数 {words}　字符 {len(text)}")
        self.lbl_enc.setText(f"{self.encoding.upper()} · {'CRLF' if self.newline == chr(13) + chr(10) else 'LF'}")

    # ---------- 渲染 ----------
    def render_preview(self):
        text = self.editor.toPlainText()
        doc = self.parser.parse(text)
        self.ast = doc
        bd = self.base_dir()
        r = HtmlRenderer("qt", THEMES[self.theme_name], bd, base_px=self.preview_px())
        body = r.render(doc)
        self.preview.base_dir = bd
        self.preview.document().setBaseUrl(QUrl.fromLocalFile(bd + os.sep) if bd else QUrl())
        self.preview.document().setDefaultStyleSheet(qt_stylesheet(THEMES[self.theme_name], self.preview_px()))
        self.preview.setUpdatesEnabled(False)
        old = self.preview.verticalScrollBar().value()
        pf = self.preview.document().defaultFont()
        pf.setPixelSize(self.preview_px())
        self.preview.document().setDefaultFont(pf)
        self.preview.setHtml(body)
        self._has_images = r.has_images
        self._last_render_width = self.preview.viewport().width()
        self._update_outline(r.headings)
        self._rebuild_anchor_map()
        if self.sync_enabled and self._map_lines:
            self._sync_preview_from_editor()
        else:
            self.preview.verticalScrollBar().setValue(old)
        self.preview.setUpdatesEnabled(True)

    def preview_px(self) -> int:
        return max(12, int(self.font_size * 1.35))

    def _on_preview_resized(self):
        if self._has_images and abs(self.preview.viewport().width() - self._last_render_width) > 30:
            self.render_preview()
        else:
            self._rebuild_anchor_map()

    # ---------- 同步滚动 ----------
    def _rebuild_anchor_map(self):
        self._map_cache = None
        doc = self.preview.document()
        _ = doc.size()   # 触发完整布局
        lay = doc.documentLayout()
        pts: List[Tuple[int, float]] = []
        blk = doc.begin()
        while blk.isValid():
            it = blk.begin()
            while not it.atEnd():
                fmt = it.fragment().charFormat()
                if fmt.isAnchor():
                    for nm in fmt.anchorNames():
                        if re.fullmatch(r"L\d+", nm):
                            pts.append((int(nm[1:]), lay.blockBoundingRect(blk).top()))
                it += 1
            blk = blk.next()
        pts.sort()
        lines, ys = [0.0], [0.0]
        for ln, y in pts:
            if ln > lines[-1] and y >= ys[-1]:
                lines.append(float(ln))
                ys.append(float(y))
        self._map_lines, self._map_ys = lines, ys

    def _points(self):
        emax = self.editor.verticalScrollBar().maximum()
        pmax = self.preview.verticalScrollBar().maximum()
        key = (emax, pmax, len(self._map_lines), self.editor.blockCount())
        if self._map_cache and self._map_cache[0] == key:
            return self._map_cache[1], self._map_cache[2]
        xs, ys = list(self._map_lines), list(self._map_ys)
        if emax > 0 and pmax > 0:
            f_end = self.editor.visual_to_line(emax)
            while len(xs) > 1 and (xs[-1] >= f_end or ys[-1] >= pmax):
                xs.pop()
                ys.pop()
            if f_end > xs[-1] and pmax >= ys[-1]:
                xs.append(f_end)
                ys.append(float(pmax))
        self._map_cache = (key, xs, ys)
        return xs, ys

    @staticmethod
    def _interp(x, xs, ys):
        if len(xs) < 2:
            return ys[0] if ys else 0.0
        if x <= xs[0]:
            return ys[0]
        if x >= xs[-1]:
            return ys[-1]
        k = bisect.bisect_right(xs, x) - 1
        dx = xs[k + 1] - xs[k]
        if dx <= 0:
            return ys[k]
        return ys[k] + (x - xs[k]) / dx * (ys[k + 1] - ys[k])

    def _sync_preview_from_editor(self):
        if not self.sync_enabled or self._sync_lock:
            return
        evsb, pvsb = self.editor.verticalScrollBar(), self.preview.verticalScrollBar()
        self._sync_lock = True
        try:
            if evsb.value() <= 0:
                pvsb.setValue(0)
            elif evsb.maximum() > 0 and evsb.value() >= evsb.maximum():
                pvsb.setValue(pvsb.maximum())
            else:
                xs, ys = self._points()
                f = self.editor.visual_to_line(evsb.value())
                pvsb.setValue(int(self._interp(f, xs, ys)))
        finally:
            self._sync_lock = False

    def _sync_editor_from_preview(self):
        if not self.sync_enabled or self._sync_lock:
            return
        evsb, pvsb = self.editor.verticalScrollBar(), self.preview.verticalScrollBar()
        self._sync_lock = True
        try:
            if pvsb.value() <= 0:
                evsb.setValue(0)
            elif pvsb.maximum() > 0 and pvsb.value() >= pvsb.maximum():
                evsb.setValue(evsb.maximum())
            else:
                xs, ys = self._points()
                if len(xs) >= 2:
                    f = self._interp(pvsb.value(), ys, xs)
                    evsb.setValue(int(round(self.editor.line_to_visual(f))))
        finally:
            self._sync_lock = False

    def _on_editor_scroll(self, _v):
        self._sync_preview_from_editor()

    def _on_preview_scroll(self, _v):
        self._sync_editor_from_preview()

    def _on_preview_double_click(self, y: float):
        xs, ys = self._map_lines, self._map_ys
        if len(xs) < 2:
            return
        line = int(self._interp(y, ys, xs))
        self.editor.goto_line(line, True)

    def _set_sync(self, on: bool):
        self.sync_enabled = on
        self.settings.setValue("sync", "true" if on else "false")
        if on:
            self._sync_preview_from_editor()

    def _on_anchor_clicked(self, url: QUrl):
        s = url.toString()
        if s.startswith("#"):
            name = urllib.parse.unquote(s[1:])
            self.preview.scrollToAnchor(name)
            return
        if url.scheme() in ("http", "https", "mailto", "ftp"):
            QDesktopServices.openUrl(url)
        else:
            p = urllib.parse.unquote(url.toLocalFile() if url.isLocalFile() else s)
            if not os.path.isabs(p):
                p = os.path.join(self.base_dir() or os.getcwd(), p)
            if p.lower().endswith((".md", ".markdown")) and os.path.isfile(p):
                self.open_file(p)
            elif os.path.exists(p):
                QDesktopServices.openUrl(QUrl.fromLocalFile(p))

    # ---------- 文件操作 ----------
    def maybe_save(self) -> bool:
        if not self.editor.document().isModified():
            return True
        r = QMessageBox.question(self, APP_NAME, "文档已修改，是否保存？",
                                 QMessageBox.StandardButton.Save | QMessageBox.StandardButton.Discard |
                                 QMessageBox.StandardButton.Cancel)
        if r == QMessageBox.StandardButton.Save:
            return self.save_file()
        return r == QMessageBox.StandardButton.Discard

    def new_file(self):
        if not self.maybe_save():
            return
        self.file_path = None
        self.encoding, self.newline = "utf-8", "\n"
        self.editor.setPlainText("")
        self.editor.document().setModified(False)
        self.preview._cache.clear()
        self._update_title()
        self.render_preview()

    def open_dialog(self):
        if not self.maybe_save():
            return
        p, _ = QFileDialog.getOpenFileName(self, "打开 Markdown", self.base_dir(),
                                           "Markdown (*.md *.markdown *.mdown *.txt);;所有文件 (*)")
        if p:
            self.open_file(p, check=False)

    def open_file(self, path: str, check: bool = True):
        if check and not self.maybe_save():
            return
        try:
            text, enc, nl = MarkdownIO.read(path)
        except OSError as ex:
            QMessageBox.warning(self, APP_NAME, f"无法打开文件：\n{ex}")
            return
        self.file_path = os.path.abspath(path)
        self.encoding, self.newline = enc, nl
        self.preview._cache = {k: v for k, v in self.preview._cache.items() if k.startswith(("http", "data"))}
        self.editor.setPlainText(text)
        self.editor.document().setModified(False)
        self.editor.moveCursor(QTextCursor.MoveOperation.Start)
        self._add_recent(self.file_path)
        self._update_title()
        self.render_preview()

    def save_file(self) -> bool:
        if not self.file_path:
            return self.save_file_as()
        return self._write(self.file_path)

    def save_file_as(self) -> bool:
        start = self.file_path or os.path.join(os.path.expanduser("~"), "未命名.md")
        p, _ = QFileDialog.getSaveFileName(self, "另存为", start, "Markdown (*.md);;所有文件 (*)")
        if not p:
            return False
        if not os.path.splitext(p)[1]:
            p += ".md"
        return self._write(p)

    def _write(self, path: str) -> bool:
        try:
            MarkdownIO.write(path, self.editor.toPlainText(), self.encoding, self.newline)
        except OSError as ex:
            QMessageBox.warning(self, APP_NAME, f"保存失败：\n{ex}")
            return False
        changed_dir = self.file_path is None or os.path.dirname(os.path.abspath(path)) != self.base_dir()
        self.file_path = os.path.abspath(path)
        self.editor.document().setModified(False)
        self._add_recent(self.file_path)
        self._update_title()
        self.statusBar().showMessage("已保存：" + self.file_path, 3000)
        if changed_dir:
            self.render_preview()
        return True

    def _add_recent(self, p: str):
        r = [x for x in (self.settings.value("recent", []) or []) if x != p]
        r.insert(0, p)
        self.settings.setValue("recent", r[:8])
        self._refresh_recent()

    def _refresh_recent(self):
        self.recent_menu.clear()
        rec = self.settings.value("recent", []) or []
        if isinstance(rec, str):
            rec = [rec]
        for p in rec:
            if os.path.isfile(p):
                a = self.recent_menu.addAction(p)
                a.triggered.connect(lambda _=False, pp=p: self.open_file(pp))
        self.recent_menu.setEnabled(not self.recent_menu.isEmpty())

    # ---------- 导出 ----------
    def export_html(self):
        stem = os.path.splitext(self.file_path)[0] if self.file_path else os.path.expanduser("~/未命名")
        p, _ = QFileDialog.getSaveFileName(self, "导出 HTML", stem + ".html", "HTML (*.html)")
        if not p:
            return
        embed = QMessageBox.question(self, APP_NAME, "是否把本地图片以 Base64 内嵌到 HTML 中？\n（生成单文件，方便分享）") \
            == QMessageBox.StandardButton.Yes
        doc = self.parser.parse(self.editor.toPlainText())
        r = HtmlRenderer("web", base_dir=self.base_dir(), embed_images=embed)
        title = next((plain_text(b.inlines) for b in doc.children if isinstance(b, Heading)),
                     os.path.splitext(os.path.basename(self.file_path or "未命名"))[0])
        with open(p, "w", encoding="utf-8") as f:
            f.write(wrap_web_html(r.render(doc), title))
        self.statusBar().showMessage("已导出：" + p, 4000)

    def export_pdf(self):
        stem = os.path.splitext(self.file_path)[0] if self.file_path else os.path.expanduser("~/未命名")
        p, _ = QFileDialog.getSaveFileName(self, "导出 PDF", stem + ".pdf", "PDF (*.pdf)")
        if not p:
            return
        doc = self.parser.parse(self.editor.toPlainText())
        theme = THEMES["light"]
        r = HtmlRenderer("qt", theme, self.base_dir(), base_px=13)
        tmp = PreviewBrowser()
        tmp.base_dir = self.base_dir()
        tmp._cache = self.preview._cache
        tmp.resize(820, 900)
        tmp.document().setDocumentMargin(0)
        tmp.document().setDefaultStyleSheet(qt_stylesheet(theme, 13))
        tmp.document().setBaseUrl(QUrl.fromLocalFile(self.base_dir() + os.sep) if self.base_dir() else QUrl())
        tmp.show()
        tmp.setHtml(r.render(doc))
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
        printer.setOutputFileName(p)
        printer.setPageSize(QPageSize(QPageSize.PageSizeId.A4))
        printer.setPageMargins(QMarginsF(16, 16, 16, 16), QPageLayout.Unit.Millimeter)
        tmp.document().print_(printer)
        tmp.close()
        self.statusBar().showMessage("已导出：" + p, 4000)

    def export_normalized_md(self):
        stem = os.path.splitext(self.file_path)[0] if self.file_path else os.path.expanduser("~/未命名")
        p, _ = QFileDialog.getSaveFileName(self, "导出规范化 Markdown", stem + ".normalized.md", "Markdown (*.md)")
        if p:
            MarkdownIO.write(p, MarkdownIO.normalize(self.editor.toPlainText()), self.encoding, self.newline)
            self.statusBar().showMessage("已导出：" + p, 4000)

    def format_document(self):
        old = self.editor.toPlainText()
        new = MarkdownIO.normalize(old)
        if new.strip() == old.strip():
            self.statusBar().showMessage("文档已经是规范格式", 2500)
            return
        line = self.editor.textCursor().blockNumber()
        c = self.editor.textCursor()
        c.beginEditBlock()
        c.select(QTextCursor.SelectionType.Document)
        c.insertText(new.rstrip("\n") + "\n")
        c.endEditBlock()
        self.editor.goto_line(line, False)
        self.statusBar().showMessage("已格式化（可 Ctrl+Z 撤销）", 3000)

    # ---------- 插入 ----------
    def insert_image_dialog(self):
        box = QMessageBox(self)
        box.setWindowTitle("插入图片")
        box.setText("选择图片来源：")
        b_local = box.addButton("本地图片…", QMessageBox.ButtonRole.AcceptRole)
        b_url = box.addButton("网络图片 URL…", QMessageBox.ButtonRole.ActionRole)
        box.addButton(QMessageBox.StandardButton.Cancel)
        box.exec()
        if box.clickedButton() == b_local:
            ps, _ = QFileDialog.getOpenFileNames(self, "选择图片", self.base_dir(),
                                                 "图片 (*.png *.jpg *.jpeg *.gif *.bmp *.webp *.svg)")
            if ps:
                self.editor.insertPlainText("\n".join(self.editor.image_md(p) for p in ps))
        elif box.clickedButton() == b_url:
            url, ok = QInputDialog.getText(self, "插入网络图片", "图片 URL：")
            if ok and url.strip():
                self.editor.insertPlainText(f"![图片]({url.strip()})")

    def paste_image(self, img: QImage):
        if not self.file_path:
            r = QMessageBox.question(self, APP_NAME, "粘贴图片需要先保存文档（图片会存到文档旁的 images 目录）。\n现在保存吗？")
            if r != QMessageBox.StandardButton.Yes or not self.save_file_as():
                return
        d = os.path.join(self.base_dir(), "images")
        os.makedirs(d, exist_ok=True)
        name = datetime.now().strftime("image-%Y%m%d-%H%M%S.png")
        path = os.path.join(d, name)
        img.save(path, "PNG")
        self.editor.insertPlainText(f"![{name[:-4]}](images/{name})")
        self.render_preview()

    def insert_table_dialog(self):
        dlg = TableDialog(self)
        if dlg.exec():
            self.editor.insert_table(dlg.rows.value(), dlg.cols.value())

    def goto_line_dialog(self):
        n, ok = QInputDialog.getInt(self, "跳转到行", "行号：", self.editor.textCursor().blockNumber() + 1,
                                    1, max(1, self.editor.blockCount()))
        if ok:
            self.editor.goto_line(n - 1)

    # ---------- 视图 / 主题 ----------
    def set_view(self, mode: str):
        self.editor.setVisible(mode in ("both", "edit"))
        self.preview.setVisible(mode in ("both", "preview"))
        if mode == "both":
            w = self.splitter.width()
            self.splitter.setSizes([w // 2, w // 2])
        if mode != "edit":
            self.render_timer.start()

    def _toggle_outline(self, on: bool):
        self.outline_dock.setVisible(on)
        if on and self.ast:
            self.render_preview()

    def apply_theme(self, name: str, first: bool = False):
        keep = self.editor.verticalScrollBar().value()
        self.theme_name = name
        self.settings.setValue("theme", name)
        t = THEMES[name]
        apply_app_theme(QApplication.instance(), name)
        self.editor.apply_theme(t)
        self.highlighter.set_theme(t)
        self.preview.setStyleSheet(
            f"QTextBrowser{{background:{t['bg']};color:{t['fg']};border:none;"
            f"selection-background-color:{t['ed_sel']};selection-color:{t['fg']};}}")
        pal = self.preview.palette()
        pal.setColor(QPalette.ColorRole.Base, QColor(t["bg"]))
        pal.setColor(QPalette.ColorRole.Text, QColor(t["fg"]))
        self.preview.setPalette(pal)
        self.splitter.setStyleSheet(f"QSplitter::handle{{background:{t['border']};}}")
        if not first:
            self.editor.verticalScrollBar().setValue(keep)
            self.render_preview()

    def toggle_theme(self):
        self.apply_theme("dark" if self.theme_name == "light" else "light")

    def zoom(self, d: int):
        self.font_size = max(8, min(32, self.font_size + d))
        self.settings.setValue("font_size", self.font_size)
        self.editor.set_editor_font(self.font_size)
        self.render_preview()

    # ---------- 其他 ----------
    def about(self):
        QMessageBox.about(self, APP_NAME,
                          f"<b>{APP_NAME} {APP_VERSION}</b><br>基于 Python + PySide6 的 Markdown 桌面编辑器。<br><br>"
                          "解析器 / 序列化器 / HTML 渲染器均为自研（见源码）。")

    def show_help(self):
        QMessageBox.information(self, "快捷键与语法速查", HELP_TEXT)

    def closeEvent(self, e):
        if self.maybe_save():
            self.settings.setValue("geometry", self.saveGeometry())
            e.accept()
        else:
            e.ignore()

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        for u in e.mimeData().urls():
            if u.isLocalFile() and u.toLocalFile().lower().endswith((".md", ".markdown", ".txt")):
                self.open_file(u.toLocalFile())
                break


HELP_TEXT = """【快捷键】
Ctrl+B 粗体      Ctrl+I 斜体      Ctrl+Shift+X 删除线      Ctrl+` 行内代码
Ctrl+1…6 标题    Ctrl+0 转为正文
Ctrl+Shift+U 无序列表   Ctrl+Shift+O 有序列表   Ctrl+Shift+K 任务列表   Ctrl+Shift+Q 引用
Ctrl+K 链接      Ctrl+Shift+I 图片   Ctrl+T 表格   Ctrl+Shift+C 代码块   Ctrl+Shift+H 分隔线
Ctrl+F 查找替换  Ctrl+G 跳转行      Ctrl+Shift+F 格式化文档（规范化，表格自动对齐）
F4 大纲  F5 同步滚动开关  F6/F7/F8 双栏/仅编辑/仅预览  Ctrl+Shift+D 深浅主题  Ctrl+= / Ctrl+- 缩放

【编辑增强】
· 输入 “/” 弹出补全菜单：/table /code /py /todo /image /date /details …
· ( [ { " ` 自动配对；选中文字后输入 * _ ~ ` ( [ " 可直接包裹
· 列表 / 引用 / 表格行 回车自动续写；空项再次回车结束
· Tab / Shift+Tab 缩进列表与多行；表格中 Tab 跳到下一单元格
· 粘贴截图自动保存到文档旁 images/ 目录；拖入图片 / .md 文件自动处理
· 预览区双击任意位置，编辑器跳转到对应源码行
"""

WELCOME_TEXT = """---
title: 欢迎使用 MarkdownPad
---

# 欢迎使用 MarkdownPad

这是一个 **双栏实时预览** 的 Markdown 编辑器，左侧编辑、右侧所见即所得，*滚动同步*，支持 ~~删除线~~、`行内代码`、[链接](https://www.python.org)。

> 小提示：输入 `/` 可以呼出补全菜单；按 `F1` 查看全部快捷键。

## 表格

| 功能 | 状态 | 快捷键 |
|:-----|:----:|-------:|
| 语法高亮 | ✅ | — |
| 行号 | ✅ | — |
| 粗体 | ✅ | Ctrl+B |
| 插入表格 | ✅ | Ctrl+T |

## 任务列表

- [x] Markdown 解析器
- [x] Markdown 序列化器
- [ ] 写下你的第一篇文章
    - 嵌套列表也没问题
    - 回车自动续写，试试看

## 代码

```python
def hello(name: str) -> str:
    return f"你好，{name}！"
```

## 图片

![Python Logo](https://www.python.org/static/img/python-logo.png)

---

继续往下写，预览区会同步滚动到相同位置。

""" + "\n".join(f"第 {i} 行：用于演示同步滚动的占位文字。" for i in range(1, 40)) + "\n"


# ======================================================================
#  入口
# ======================================================================
def main():
    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    path = next((a for a in sys.argv[1:] if not a.startswith("-")), None)
    win = MainWindow(path)
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()

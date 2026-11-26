"""docx 段落级文字编辑核心（纯标准库，无需 lxml / python-docx）。

设计要点
--------
.docx 是一个 zip 包，正文在 word/document.xml 里。Word 会把一段文字拆成多个
run（<w:r><w:t>），例如「海绵城市」可能被拆成「海绵」+「城市」两个 run，中间还
夹着格式标记。所以不能对 XML 做整串替换，必须先按段落把 run 拼回完整句子，改完
再按原结构写回去。

本模块的做法：

1. 用 expat 扫描出每个 <w:p> 的**字节**区间（不用 ElementTree，避免命名空间前缀
   被重写成 ns0:，也避免整份 XML 重新序列化带来的兼容风险）。
2. 读取段落时，把该段所有 <w:t> 的内容反转义拼接成完整文字。
3. 写回时做「前缀/后缀最小差异」比对，只改动真正变化的那一段文字，尽量保留段内
   局部格式（加粗、斜体等）。变化的文字统一落到第一个受影响的 run 上。
4. 只把改动段落的字节区间替换回原 XML，其余部分一个字节都不动。

已知限制
--------
* 只处理 word/document.xml（正文），页眉页脚、批注不在此版本范围内。
* 段内格式只能近似保留：跨 run 的局部加粗在修改该段文字后可能合并为一种格式。
* 文本框里的嵌套段落会被当作外层段落的一部分参与替换，一般文档不会遇到。
"""

from __future__ import annotations

import html
import os
import re
import zipfile
from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple
from xml.parsers import expat
from xml.sax.saxutils import escape as _xml_escape

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_DOCUMENT_PART = "word/document.xml"

# <w:t>内容</w:t> 或 <w:t/>（自闭合）。group(1)=属性，group(2)=正文（自闭合时为 None）
_T_RE = re.compile(r"<w:t([^>]*?)(?:/>|>(.*?)</w:t>)", re.DOTALL)
_PPR_RE = re.compile(r"<w:pPr[^>]*?>(.*?)</w:pPr>", re.DOTALL)
_PSTYLE_RE = re.compile(r"""<w:pStyle[^>]*?w:val\s*=\s*["']([^"']+)["']""")
_NUMPR_RE = re.compile(r"<w:numPr[^>]*?>")

# 段尾插入 run 的位置
_END_P_RE = re.compile(r"</w:p\s*>\s*$")
_SELF_CLOSING_P_RE = re.compile(r"^<w:p([^>]*?)/>\s*$", re.DOTALL)

_WHITESPACE = (" ", "\t", "\n", "\r", "\u00a0")

# Word 里的样式 ID 是英文技术名，转成中文更直观（认不出的保留原样）
_STYLE_NAMES = {
    "Title": "标题",
    "Subtitle": "副标题",
    "Normal": "正文",
    "BodyText": "正文",
    "ListParagraph": "列表",
    "Caption": "题注",
    "Quote": "引用",
    "IntenseQuote": "强调引用",
    "TOCHeading": "目录标题",
    "FootnoteText": "脚注",
    "Header": "页眉",
    "Footer": "页脚",
    "DefaultParagraphFont": "正文",
}
for _i in range(1, 10):
    _STYLE_NAMES[f"Heading{_i}"] = f"标题{_i}"


# --------------------------------------------------------------------------- #
# 段落扫描
# --------------------------------------------------------------------------- #
def scan_paragraphs(xml_bytes: bytes) -> List[Tuple[int, int]]:
    """返回 document.xml 中每个最外层 <w:p> 的字节区间 [(start, end), ...]。

    嵌套段落（文本框内）会被并入外层段落，不单独返回。
    """
    spans: List[Tuple[int, int]] = []
    stack: List[int] = []
    state = {"depth": 0, "self_closing": 0}

    parser = expat.ParserCreate(namespace_separator="}")
    p_tag = W_NS + "}p"

    def on_start(name: str, attrs) -> None:
        if name != p_tag:
            return
        idx = parser.CurrentByteIndex
        gt = xml_bytes.index(b">", idx)
        if xml_bytes[gt - 1:gt] == b"/":
            # 自闭合的 <w:p/>：expat 给的结束位置在标签之后，必须在这里直接算区间
            if state["depth"] == 0:
                spans.append((idx, gt + 1))
            state["self_closing"] += 1
            return
        if state["depth"] == 0:
            stack.append(idx)
        state["depth"] += 1

    def on_end(name: str) -> None:
        if name != p_tag:
            return
        if state["self_closing"]:
            state["self_closing"] -= 1
            return
        state["depth"] -= 1
        if state["depth"] <= 0:
            state["depth"] = 0
            if stack:
                start = stack.pop()
                gt = xml_bytes.index(b">", parser.CurrentByteIndex)
                spans.append((start, gt + 1))

    parser.StartElementHandler = on_start
    parser.EndElementHandler = on_end
    parser.Parse(xml_bytes, True)
    return spans


def _unescape(raw: str) -> str:
    # OOXML 文本只用到最基本的实体，html.unescape 同时能处理数字引用
    return html.unescape(raw)


def _text_nodes(fragment: str) -> List[Tuple[int, int, str, str]]:
    """解析段落片段里的 <w:t>，返回 [(match_start, match_end, attrs, text), ...]。"""
    nodes = []
    for m in _T_RE.finditer(fragment):
        attrs = m.group(1) or ""
        body = m.group(2)
        nodes.append((m.start(), m.end(), attrs, _unescape(body or "")))
    return nodes


def _paragraph_style(fragment: str) -> str:
    ppr = _PPR_RE.search(fragment)
    if not ppr:
        return "正文"
    block = ppr.group(1)
    style = _PSTYLE_RE.search(block)
    raw = style.group(1) if style else ""
    name = _STYLE_NAMES.get(raw, raw)
    if _NUMPR_RE.search(block):
        name = (name + "·列表").strip("·") if name else "列表"
    return name or "正文"


@dataclass
class Paragraph:
    index: int
    start: int
    end: int
    text: str
    style: str


# --------------------------------------------------------------------------- #
# 段落文字重写
# --------------------------------------------------------------------------- #
def rewrite_fragment(fragment: str, new_text: str) -> str:
    """把段落片段里的文字改成 new_text，尽量保留原有的 run 结构。"""
    if "\r" in new_text:
        new_text = new_text.replace("\r\n", "\n").replace("\r", "\n")

    nodes = _text_nodes(fragment)
    if not nodes:
        if not new_text:
            return fragment
        return _append_run(fragment, new_text)

    old = "".join(n[3] for n in nodes)
    if old == new_text:
        return fragment

    # ---- 前缀 / 后缀最大公共部分：只改中间真正变化的文字 ----
    limit = min(len(old), len(new_text))
    prefix = 0
    while prefix < limit and old[prefix] == new_text[prefix]:
        prefix += 1
    suffix = 0
    while (
        suffix < limit - prefix
        and old[len(old) - 1 - suffix] == new_text[len(new_text) - 1 - suffix]
    ):
        suffix += 1

    mid_old_from = prefix
    mid_old_to = len(old) - suffix
    mid_new = new_text[prefix:len(new_text) - suffix] if suffix else new_text[prefix:]

    # ---- 每个 run 的字符区间 ----
    spans: List[Tuple[int, int]] = []
    offset = 0
    for node in nodes:
        spans.append((offset, offset + len(node[3])))
        offset += len(node[3])

    # 决定中段新文字落在哪个 run 上：第一个与中段相交的 run
    assignee: Optional[int] = None
    for i, (a, b) in enumerate(spans):
        if min(b, mid_old_to) > max(a, mid_old_from) or (
            mid_old_from == mid_old_to and a <= mid_old_from <= b
        ):
            assignee = i
            break
    if assignee is None and mid_new:
        assignee = max(range(len(spans)), key=lambda i: spans[i][1])

    pieces: List[str] = []
    last = 0
    for i, (m_start, m_end, attrs, text) in enumerate(nodes):
        a, b = spans[i]
        keep_head = old[a:min(b, mid_old_from)] if a < mid_old_from else ""
        keep_tail = old[max(a, mid_old_to):b] if b > mid_old_to else ""
        body = keep_head + (mid_new if i == assignee else "") + keep_tail
        pieces.append(fragment[last:m_start])
        pieces.append(_render_t_element(attrs, body))
        last = m_end
    pieces.append(fragment[last:])
    return "".join(pieces)


def _render_t_element(attrs: str, body: str) -> str:
    attrs = attrs.rstrip()
    needs_space = bool(body) and (body[0] in _WHITESPACE or body[-1] in _WHITESPACE)
    if needs_space and "xml:space" not in attrs:
        attrs += ' xml:space="preserve"'
    return f"<w:t{attrs}>{_xml_escape(body)}</w:t>"


def _append_run(fragment: str, text: str) -> str:
    run = f"<w:r>{_render_t_element('', text)}</w:r>"
    # 空段落写成 <w:p/> 时，必须先展开成成对标签，否则 run 会跑到段落外面
    self_closing = _SELF_CLOSING_P_RE.match(fragment)
    if self_closing:
        attrs = self_closing.group(1)
        if attrs and not attrs.endswith(" "):
            attrs += " "
        return f"<w:p{attrs}>{run}</w:p>"
    m = _END_P_RE.search(fragment)
    if not m:
        return fragment + run
    return fragment[:m.start()] + run + fragment[m.start():]


# --------------------------------------------------------------------------- #
# 文档对象
# --------------------------------------------------------------------------- #
class DocxTextEditor:
    """一个 .docx 的段落编辑会话。"""

    def __init__(self, path: str) -> None:
        self.path = os.path.abspath(os.fspath(path))
        if not os.path.isfile(self.path):
            raise FileNotFoundError(self.path)
        if not zipfile.is_zipfile(self.path):
            raise ValueError("这不是一个有效的 .docx 文件（.doc 旧格式不支持）。")

        with zipfile.ZipFile(self.path) as zf:
            names = set(zf.namelist())
            if _DOCUMENT_PART not in names:
                raise ValueError("文件里找不到正文 word/document.xml。")
            self._source_xml = zf.read(_DOCUMENT_PART)

        self._edits: Dict[int, str] = {}
        try:
            self.paragraphs: List[Paragraph] = self._collect_paragraphs()
        except expat.ExpatError as exc:
            raise ValueError(
                f"正文 XML 结构异常（{exc}），文档可能已损坏或被加密，无法安全编辑。"
            ) from exc

    # -- 只读信息 ---------------------------------------------------------- #
    def _collect_paragraphs(self) -> List[Paragraph]:
        items: List[Paragraph] = []
        for index, (start, end) in enumerate(scan_paragraphs(self._source_xml)):
            fragment = self._source_xml[start:end].decode("utf-8")
            text = "".join(n[3] for n in _text_nodes(fragment))
            items.append(
                Paragraph(
                    index=index,
                    start=start,
                    end=end,
                    text=text,
                    style=_paragraph_style(fragment),
                )
            )
        return items

    @property
    def paragraph_count(self) -> int:
        return len(self.paragraphs)

    @property
    def changed_indices(self) -> List[int]:
        return sorted(self._edits)

    @property
    def changed_count(self) -> int:
        return len(self._edits)

    def text_of(self, index: int) -> str:
        if index in self._edits:
            return self._edits[index]
        return self.paragraphs[index].text

    def original_text_of(self, index: int) -> str:
        return self.paragraphs[index].text

    def is_changed(self, index: int) -> bool:
        return index in self._edits

    # -- 修改 -------------------------------------------------------------- #
    def set_text(self, index: int, new_text: str) -> None:
        if not 0 <= index < len(self.paragraphs):
            raise IndexError(index)
        if new_text == self.paragraphs[index].text:
            self._edits.pop(index, None)
        else:
            self._edits[index] = new_text

    def revert(self, index: int) -> None:
        self._edits.pop(index, None)

    def revert_all(self) -> None:
        self._edits.clear()

    # -- 输出 -------------------------------------------------------------- #
    def render_xml(self) -> bytes:
        """生成改动后的 document.xml，返回字节串（并校验 XML 合法）。"""
        data = self._source_xml
        for index in sorted(self._edits, reverse=True):
            para = self.paragraphs[index]
            fragment = data[para.start:para.end].decode("utf-8")
            new_fragment = rewrite_fragment(fragment, self._edits[index])
            data = (
                data[:para.start]
                + new_fragment.encode("utf-8")
                + data[para.end:]
            )
        _assert_well_formed(data)
        return data

    def save(self, dest: Optional[str] = None) -> str:
        """写回文件（默认覆盖原文件）。返回实际写入的路径。"""
        dest = os.path.abspath(os.fspath(dest or self.path))
        xml = self.render_xml()

        tmp_fd, tmp_path = None, dest + ".tmp"
        try:
            with zipfile.ZipFile(self.path) as zin, zipfile.ZipFile(
                tmp_path, "w", zipfile.ZIP_DEFLATED
            ) as zout:
                for item in zin.infolist():
                    payload = zin.read(item.filename)
                    if item.filename == _DOCUMENT_PART:
                        payload = xml
                    zout.writestr(item, payload)
            os.replace(tmp_path, dest)
        except PermissionError as exc:
            raise ValueError(
                "文件正被占用（可能还开在 Word 里）。请先在 Word 中关闭它，再保存。"
            ) from exc
        finally:
            if os.path.exists(tmp_path):
                try:
                    os.remove(tmp_path)
                except OSError:
                    pass
        return dest

    def backup(self, tag: str) -> Optional[str]:
        """在源文件旁生成一份副本，返回副本路径。"""
        import shutil

        stem, ext = os.path.splitext(self.path)
        target = f"{stem}.{tag}{ext}"
        shutil.copy2(self.path, target)
        return target


def _assert_well_formed(xml_bytes: bytes) -> None:
    parser = expat.ParserCreate()
    try:
        parser.Parse(xml_bytes, True)
    except expat.ExpatError as exc:  # pragma: no cover - 防御性校验
        raise ValueError(f"生成的 XML 不合法：{exc}") from exc


def summarize(doc: DocxTextEditor, limit: int = 40) -> List[Tuple[int, str, str, bool]]:
    """给界面用的摘要：[{序号, 样式, 预览, 是否已修改}]。"""
    rows = []
    for p in doc.paragraphs:
        text = doc.text_of(p.index).replace("\n", " ").replace("\t", " ")
        preview = text[:limit] + ("…" if len(text) > limit else "")
        rows.append((p.index, p.style, preview, doc.is_changed(p.index)))
    return rows

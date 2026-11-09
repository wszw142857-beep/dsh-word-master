#!/usr/bin/env python3
"""Word Master — 从 Markdown 稿构建 DOCX。

输入是模型写的 Markdown（`draft.md`），输出是排版规范的 `.docx`。为什么要经过
Markdown 这一层：模型写正文的能力强于直接吐 OOXML，而排版是确定性工作，应该
交给代码。分工清楚，两边都稳。

支持的 Markdown 子集
--------------------
- `#` / `##` / `###` 三级标题（映射到 Word 内置标题样式，保证导航与目录可用）
- 普通段落（首行缩进、两端对齐、按偏好的行距）
- `-` / `*` 无序列表，`1.` 有序列表（每个列表块重新从 1 编号）
- `> ` 引用块
- `| a | b |` 表格（第一行为表头，自动套三线表）
- `**粗体**`、`*斜体*`、`` `行内代码` ``
- `![图注](路径)` 图片（按版心宽度等比缩放，自动加"图 N"题注）
- `$$...$$` 块级公式、`$...$` 行内公式（转 Word 原生 OMML，可双击编辑）
- `[^1]` 脚注
- `---` 分隔线（转为分页，因为 Word 没有"水平线段落"这个概念）
- 空行分段

版式全部来自规格快照里的 `formattingSnapshot`（冻结时从偏好库取的），脚本里
不写死任何字体字号。

用法
----
    python build_docx.py --project DIR [--input draft.md] [--output out.docx]
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import unicodedata
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from wm_common import (  # noqa: E402
    emit,
    force_utf8_stdio,
    formatting_of,
    load_preferences,
    read_json,
)
from wm_styles import (  # noqa: E402
    declared_families,
    hex_to_rgb,
    legacy_view,
    resolve_styles,
    role_font,
    role_size,
)
from omml import INLINE_MATH, extract_display, latex_to_omml, omml_element  # noqa: E402

try:
    from docx import Document
    from docx.enum.section import WD_SECTION
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING, WD_TAB_ALIGNMENT, WD_TAB_LEADER
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
except ImportError:  # pragma: no cover - 环境缺失时给明确指令
    print("[ERR] 缺少 python-docx，先执行：pip install python-docx", file=sys.stderr)
    raise SystemExit(127)


INLINE_BOLD = re.compile(r"(\*\*.+?\*\*)")
INLINE_CODE = re.compile(r"(`[^`]+`)")
INLINE_ITALIC = re.compile(r"(?<!\*)\*(?!\*)(.+?)(?<!\*)\*(?!\*)")
LIST_UNORDERED = re.compile(r"^\s*[-*]\s+(.*)$")
LIST_ORDERED = re.compile(r"^\s*(\d+)[.)]\s+(.*)$")
TABLE_ROW = re.compile(r"^\s*\|(.+)\|\s*$")
TABLE_DIVIDER = re.compile(r"^\s*\|?[\s:|-]+\|?\s*$")
IMAGE_LINE = re.compile(r"^\s*!\[(?P<alt>[^\]]*)\]\((?P<src>[^)]+)\)\s*$")
FOOTNOTE_DEF = re.compile(r"^\s*\[\^(?P<id>[^\]]+)\]:\s*(?P<text>.+)$")
FOOTNOTE_REF = re.compile(r"\[\^(?P<id>[^\]]+)\]")

# 段落级样式指令：`<!-- style: {"alignment":"center"} -->`
# 放在某个段落（或标题、列表项）的**上一行**，只对这一块生效，不污染同类段落。
STYLE_DIRECTIVE = re.compile(r"^\s*<!--\s*style:\s*(\{.*?\})\s*-->\s*$")


def set_run_font(run, latin: str, cjk: str, size_pt: float | None = None, bold: bool | None = None) -> None:
    """显式设置中西文字体。

    python-docx 的 `font.name` 只写 w:rFonts/@ascii，中文要另设 `w:eastAsia`，
    否则 Word 会用主题字体回退，看起来"设置没生效"。
    """
    run.font.name = latin
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    if bold is not None:
        run.font.bold = bold
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:ascii"), latin)
    rfonts.set(qn("w:hAnsi"), latin)
    rfonts.set(qn("w:eastAsia"), cjk)


def apply_body_style(document, cfg: dict) -> None:
    """把正文样式绑到偏好版式上，让后加的段落自动继承。"""
    style = document.styles["Normal"]
    style.font.name = cfg["latinFont"]
    style.font.size = Pt(cfg["bodySizePt"])
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:ascii"), cfg["latinFont"])
    rfonts.set(qn("w:hAnsi"), cfg["latinFont"])
    rfonts.set(qn("w:eastAsia"), cfg["bodyFont"])

    paragraph_format = style.paragraph_format
    paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    paragraph_format.line_spacing = cfg["lineSpacing"]
    paragraph_format.space_before = Pt(0)
    paragraph_format.space_after = Pt(0)


def apply_page_setup(document, cfg: dict, styles: dict | None = None) -> None:
    """页面尺寸、页边距、分栏与页眉页脚距。"""
    doc_cfg = (styles or {}).get("document") or {}
    width = doc_cfg.get("pageWidthCm") or 21.0
    height = doc_cfg.get("pageHeightCm") or 29.7
    margins = cfg["marginCm"]
    for section in document.sections:
        section.page_width = Cm(float(width))
        section.page_height = Cm(float(height))
        section.top_margin = Cm(margins["top"])
        section.bottom_margin = Cm(margins["bottom"])
        section.left_margin = Cm(margins["left"])
        section.right_margin = Cm(margins["right"])

        header_distance = doc_cfg.get("headerDistanceCm")
        if isinstance(header_distance, (int, float)):
            section.header_distance = Cm(float(header_distance))
        footer_distance = doc_cfg.get("footerDistanceCm")
        if isinstance(footer_distance, (int, float)):
            section.footer_distance = Cm(float(footer_distance))
        gutter = doc_cfg.get("gutterCm")
        if isinstance(gutter, (int, float)) and gutter > 0:
            section.gutter = Cm(float(gutter))


def set_paragraph_format(paragraph, cfg: dict, *, indent: bool) -> None:
    """正文段落格式：两端对齐、首行缩进、行距、段前段后 0。"""
    fmt = paragraph.paragraph_format
    fmt.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    fmt.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    fmt.line_spacing = cfg["lineSpacing"]
    if indent:
        fmt.first_line_indent = Pt(cfg["bodySizePt"] * cfg["firstLineIndentChars"])


def add_inline(
    paragraph,
    text: str,
    cfg: dict,
    *,
    size_pt: float | None = None,
    footnotes: dict[str, str] | None = None,
) -> None:
    """把一行里的行内标记拆成多个 run 写进去。

    处理顺序（顺序错了就会互相吃掉，这里踩过）：
        行内公式 → 脚注 → 行内代码 → 粗体 → 斜体

    公式必须**最先**切：`$E=mc^2$` 里的 `E` 会被斜体正则的 `*(.+?)*` 之外的分支
    干扰 —— 早期把公式放在最后，`$E` 被当成普通文本、`$` 落单，渲染出来是
    "=mc^2$"。先切公式、把每段公式替换成占位符，剩下的文本再走其余标记。
    """
    notes = footnotes or {}
    if text == "":
        return

    # 1) 先把行内公式抠出来存成占位符，避免被后续正则破坏
    math_parts: list[str] = []

    def _stash_math(match: re.Match) -> str:
        latex = match.group(1).strip()
        if latex == "":
            return match.group(0)
        math_parts.append(latex)
        return f"\u0001MATH{len(math_parts) - 1}\u0001"

    text = INLINE_MATH.sub(_stash_math, text)

    # 2) 脚注引用换成占位符
    token_map: dict[str, str] = {}
    if notes:
        for index, (note_id, body) in enumerate(notes.items()):
            pattern = r"\[\^" + re.escape(note_id) + r"\]"
            if re.search(pattern, text):
                token = f"\u0000FN{index}\u0000"
                token_map[token] = body
                text = re.sub(pattern, token, text)

    for bold_chunk in INLINE_BOLD.split(text):
        if bold_chunk == "":
            continue
        is_bold = bold_chunk.startswith("**") and bold_chunk.endswith("**") and len(bold_chunk) > 4
        content = bold_chunk[2:-2] if is_bold else bold_chunk
        for italic_chunk in INLINE_ITALIC.split(content):
            if italic_chunk == "":
                continue
            is_italic = (
                italic_chunk.startswith("*")
                and italic_chunk.endswith("*")
                and len(italic_chunk) > 2
                and not italic_chunk.startswith("**")
            )
            inner = italic_chunk[1:-1] if is_italic else italic_chunk
            _write_mixed_runs(paragraph, inner, cfg, size_pt, is_bold, is_italic, token_map, math_parts)


def _write_mixed_runs(
    paragraph,
    text: str,
    cfg: dict,
    size_pt: float | None,
    bold: bool,
    italic: bool,
    token_map: dict[str, str],
    math_parts: list[str] | None = None,
) -> None:
    """写一段已去掉外层标记的文本：里面可能还混着行内代码、脚注、行内公式占位符。"""
    if text == "":
        return

    # 先按脚注 token 与公式占位符切，保证它们不会被后续正则吃掉
    markers = list(token_map.keys()) + [f"\u0001MATH{i}\u0001" for i in range(len(math_parts or []))]
    pieces: list[tuple[str, str]] = []  # (kind, payload)，kind: text|footnote|math
    if markers:
        pattern = "(" + "|".join(re.escape(m) for m in markers) + ")"
        for chunk in re.split(pattern, text):
            if chunk == "":
                continue
            if chunk in token_map:
                pieces.append(("footnote", token_map[chunk]))
                continue
            if chunk.startswith("\u0001MATH") and chunk.endswith("\u0001") and math_parts is not None:
                try:
                    index = int(chunk[5:-1])
                except ValueError:
                    pieces.append(("text", chunk))
                    continue
                if 0 <= index < len(math_parts):
                    pieces.append(("math", math_parts[index]))
                    continue
            pieces.append(("text", chunk))
    else:
        pieces.append(("text", text))

    for kind, payload in pieces:
        if kind == "footnote":
            _add_footnote(paragraph, payload, cfg, size_pt)
            continue
        if kind == "math":
            try:
                paragraph._p.append(omml_element(payload))
            except Exception:  # noqa: BLE001 - 转不出来就保留原文，别丢内容
                _add_text_run(paragraph, f"${payload}$", cfg, size_pt, bold, italic, False)
            continue
        for chunk in INLINE_CODE.split(payload):
            if chunk == "":
                continue
            is_code = chunk.startswith("`") and chunk.endswith("`") and len(chunk) > 2
            body = chunk[1:-1] if is_code else chunk
            _add_text_run(paragraph, body, cfg, size_pt, bold, italic, is_code)


def _add_text_run(
    paragraph,
    text: str,
    cfg: dict,
    size_pt: float | None,
    bold: bool,
    italic: bool,
    code: bool,
) -> None:
    """写一个普通文本 run（可选等宽字体表示行内代码）。"""
    run = paragraph.add_run(text)
    latin = cfg["latinFont"]
    if code:
        latin = "Consolas"
    set_run_font(run, latin, cfg["bodyFont"], size_pt, bold or None)
    if italic:
        run.font.italic = True


def _add_footnote(paragraph, body: str, cfg: dict, size_pt: float | None) -> None:
    """插入脚注：写一个真正的 `w:footnoteReference`，正文进 `footnotes.xml`。

    为什么必须动 OOXML
    ------------------
    脚注不是"上标数字 + 文末一段文字"——Word 判定脚注的依据是
    `w:footnoteReference/@w:id` 指向 `footnotes.xml` 里的一条 `w:footnote`。
    只写上标数字（早期做法）在 Word 里是**普通文字**：点不开、删不掉、也不会
    自动重排编号，等于给用户埋了一个假的脚注。

    实现要点：
    1. 段落里放 `w:footnoteReference`（run 级，带 `rStyle=FootnoteReference`）；
    2. 内容写进 `/word/footnotes.xml`，id 从 1 起（0 与 -1 被 Word 保留给分隔符）；
    3. 部件的 content-type 与关系必须一起注册，否则文件打不开。
    """
    state = _FOOTNOTE_STATE.get("doc")
    if state is None:  # 没有初始化过部件（例如单元测试直接调），降级为行内括注
        run = paragraph.add_run(f"（{body}）")
        set_run_font(run, cfg["latinFont"], cfg["bodyFont"], size_pt)
        return
    footnote_id = state["next_id"]
    state["next_id"] += 1
    state["entries"].append((footnote_id, body))

    run = paragraph.add_run()
    set_run_font(run, cfg["latinFont"], cfg["bodyFont"], size_pt)
    ref = OxmlElement("w:footnoteReference")
    ref.set(qn("w:id"), str(footnote_id))
    run._element.append(ref)


# 脚注部件状态（每次 build 前重置）。用模块级字典而不是全局变量，
# 是为了让 build() 能显式 reset，避免同一进程内多次构建互相串味。
_FOOTNOTE_STATE: dict[str, dict | None] = {"doc": None}


def init_footnote_part(document) -> dict:
    """为当前文档准备 `footnotes.xml` 部件，并注册关系与内容类型。

    返回状态字典；`entries` 累积 (id, 文本)，保存前统一落到部件里。
    """
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.opc.packuri import PackURI
    from docx.opc.part import Part

    footnotes_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:footnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" '
        'w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:footnote>'
        '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" '
        'w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
        "</w:footnotes>"
    )
    part = Part(
        PackURI("/word/footnotes.xml"),
        "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
        footnotes_xml.encode("utf-8"),
        document.part.package,
    )
    document.part.relate_to(part, RT.FOOTNOTES)
    state = {"doc": None, "part": part, "next_id": 1, "entries": []}
    state["doc"] = state
    _FOOTNOTE_STATE["doc"] = state
    return state


def commit_footnotes(document, cfg: dict) -> int:
    """把累积的脚注写进 `footnotes.xml`。

    必须在 `document.save()` **之前**调用 —— 部件是独立的 part，保存时一并写出。
    """
    state = _FOOTNOTE_STATE.get("doc")
    if state is None or not state["entries"]:
        return 0

    from lxml import etree

    root = etree.fromstring(state["part"].blob)
    ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    for footnote_id, body in state["entries"]:
        note = etree.SubElement(root, "{" + ns + "}footnote")
        note.set("{" + ns + "}id", str(footnote_id))
        paragraph = etree.SubElement(note, "{" + ns + "}p")
        # 脚注正文用"小一号字 + 单倍行距"，这是 Word 的常规观感
        rpr = etree.SubElement(paragraph, "{" + ns + "}rPr")
        size = etree.SubElement(rpr, "{" + ns + "}sz")
        size.set("{" + ns + "}val", str(int(max(cfg["bodySizePt"] - 3, 6) * 2)))
        size_cs = etree.SubElement(rpr, "{" + ns + "}szCs")
        size_cs.set("{" + ns + "}val", str(int(max(cfg["bodySizePt"] - 3, 6) * 2)))
        run = etree.SubElement(paragraph, "{" + ns + "}r")
        ref = etree.SubElement(run, "{" + ns + "}footnoteRef")
        text_run = etree.SubElement(paragraph, "{" + ns + "}r")
        chunk = etree.SubElement(text_run, "{" + ns + "}t")
        chunk.text = " " + body

    state["part"]._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    written = len(state["entries"])
    _FOOTNOTE_STATE["doc"] = None
    return written


def strip_heading_borders(document) -> None:
    """删掉标题样式自带的边框。

    python-docx 默认模板的 `Title` 样式带一条 `w:pBdr/w:bottom`，颜色是主题蓝
    `4F81BD`。`apply_heading_color` 只把**字**改成黑色，边框不动 —— 于是渲染
    出来的文档标题下面永远横着一条蓝线。论文、报告、公文里这条线是硬伤，而且
    它来自模板残留，不是任何人有意加的。

    判据：所有标题类样式（Title / Heading 1..9）的 `w:pBdr` 一律移除。
    """
    for level in range(0, 6):
        style_name = "Title" if level == 0 else f"Heading {level}"
        try:
            style = document.styles[style_name]
        except KeyError:
            continue
        ppr = style.element.find(qn("w:pPr"))
        if ppr is None:
            continue
        for borders in ppr.findall(qn("w:pBdr")):
            ppr.remove(borders)


def add_page_number_footer(section, cfg: dict, doc_cfg: dict | None = None) -> None:
    """页脚放页码，用 PAGE / NUMPAGES 域而不是写死数字。

    写死数字在增删段落后就错了；域由 Word/WPS 每次排版时求值。LibreOffice 渲染
    时也会求值，所以视觉闸门看到的页码是真的。

    格式由 `document.pageNumberFormat` 决定，模板里用 `{page}` / `{pages}` 占位：
    - 默认 `第 {page} 页 / 共 {pages} 页`
    - 只要页码：`{page}`
    - 英文：`Page {page} of {pages}`
    """
    doc_cfg = doc_cfg if isinstance(doc_cfg, dict) else {}
    template = doc_cfg.get("pageNumberFormat")
    if not isinstance(template, str) or template.strip() == "":
        template = "第 {page} 页 / 共 {pages} 页"

    footer = section.footer
    paragraph = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in list(paragraph.runs):
        run._element.getparent().remove(run._element)

    size = max(cfg["bodySizePt"] - 2, 8)

    def _text(chunk: str) -> None:
        if chunk == "":
            return
        run = paragraph.add_run(chunk)
        set_run_font(run, cfg["latinFont"], cfg["bodyFont"], size)

    # 按占位符切分模板，占位处插入真实域
    for piece in re.split(r"(\{page\}|\{pages\})", template):
        if piece == "{page}":
            _add_field(paragraph, "PAGE", "1", cfg)
        elif piece == "{pages}":
            _add_field(paragraph, "NUMPAGES", "1", cfg)
        else:
            _text(piece)


def _add_field(paragraph, instruction: str, placeholder: str, cfg: dict) -> None:
    """插入一个 Word 域（PAGE / NUMPAGES / TOC 等）。

    域由三个 run 组成：begin（带 `w:fldChar`）、instr（带 `w:instrText`）、
    end。中间那个 run 里的文本是**缓存值**，Word 打开时按需重算。少了任何一个
    run，域都不会被识别。
    """
    size = max(cfg["bodySizePt"] - 2, 8)
    run = paragraph.add_run()
    set_run_font(run, cfg["latinFont"], cfg["bodyFont"], size)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    run._element.append(begin)

    run = paragraph.add_run()
    set_run_font(run, cfg["latinFont"], cfg["bodyFont"], size)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {instruction} "
    run._element.append(instr)

    run = paragraph.add_run()
    set_run_font(run, cfg["latinFont"], cfg["bodyFont"], size)
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    run._element.append(separate)

    run = paragraph.add_run(placeholder)
    set_run_font(run, cfg["latinFont"], cfg["bodyFont"], size)

    run = paragraph.add_run()
    set_run_font(run, cfg["latinFont"], cfg["bodyFont"], size)
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._element.append(end)


def add_toc(
    document,
    cfg: dict,
    entries: list[tuple[int, str]] | None = None,
    blocks=None,
    document_cfg: dict | None = None,
) -> bool:
    """插入目录。

    两种形态并存：
    1. 一个 `TOC \\o "1-3" \\h \\z \\u` 域 —— Word/WPS 打开后可 F9 更新出真页码；
    2. 域里预填**静态条目**（标题文字 + 层级缩进）—— LibreOffice 转 PDF 时
       不求值域，若不预填，渲染预览里目录是空的，视觉闸门等于没覆盖到。

    预填静态条目而不是只放域，是因为"渲染出来是空的"这件事在 PDF 里看起来像
    bug，也骗过了 `word_visual`。填了条目后，渲染预览能看出目录结构对不对；
    Word 里 F9 会把页码补上。
    """
    heading = document.add_paragraph()
    heading.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    heading.paragraph_format.space_before = Pt(0)
    heading.paragraph_format.space_after = Pt(6)
    heading.paragraph_format.line_spacing = 1.5
    heading.paragraph_format.first_line_indent = Pt(0)
    heading.paragraph_format.keep_with_next = True
    latin, east = cfg["latinFont"], cfg["bodyFont"]
    run = heading.add_run("目录")
    set_run_font(run, latin, east, cfg["bodySizePt"] + 2, bold=True)

    paragraph = document.add_paragraph()
    run = paragraph.add_run()
    set_run_font(run, latin, east, cfg["bodySizePt"])
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    begin.set(qn("w:dirty"), "true")  # 让 Word 打开时主动提示更新域
    run._element.append(begin)

    run = paragraph.add_run()
    set_run_font(run, latin, east, cfg["bodySizePt"])
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = r' TOC \o "1-3" \h \z \u '
    run._element.append(instr)

    run = paragraph.add_run()
    set_run_font(run, latin, east, cfg["bodySizePt"])
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    run._element.append(separate)

    # 域结果区：先放静态条目，Word 更新时会整体替换
    if entries:
        page_cfg = dict(cfg)
        if isinstance(document_cfg, dict):
            page_cfg["_document"] = document_cfg
        pages = toc_pages(blocks or [], entries, page_cfg)
        first = True
        for index, (level, text) in enumerate(entries):
            target = paragraph if first else document.add_paragraph()
            first = False
            fmt = target.paragraph_format
            fmt.left_indent = Pt(styles_indent(level))
            fmt.space_before = Pt(0)
            fmt.space_after = Pt(2)
            fmt.line_spacing = 1.25
            fmt.first_line_indent = Pt(0)
            # 右对齐制表位放页码：Word 更新域后会被真实的右对齐 leader 取代，
            # 但静态预览里也能看到页码列，不至于只有标题没有页码。
            fmt.tab_stops.add_tab_stop(Cm(14.5), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
            item = target.add_run(text)
            set_run_font(item, latin, east, cfg["bodySizePt"] - 1)
            page_run = target.add_run("\t" + str(pages.get(index, index + 1)))
            set_run_font(page_run, latin, east, cfg["bodySizePt"] - 1)
    else:
        hint = paragraph.add_run("（打开文档后按 F9 更新目录）")
        set_run_font(hint, latin, east, cfg["bodySizePt"])

    run = paragraph.add_run()
    set_run_font(run, latin, east, cfg["bodySizePt"])
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._element.append(end)

    document.add_page_break()
    return True


def styles_indent(level: int) -> float:
    """目录条目的缩进量（按标题级别阶梯递增）。"""
    return max(0.0, (level - 1) * 18.0)


def toc_pages(blocks, entries: list[tuple[int, str]], cfg: dict) -> dict[int, int]:
    """估算每个目录条目所在的页码。

    为什么是估算
    ------------
    精确页码只能由排版引擎算出来，而本脚本在排版之前运行。Word 打开文档时会用
    自己的结果替换整个域（`w:fldChar begin/separate/end` 之间的内容就是"缓存
    值"），所以这里填的是**占位用的合理值**。

    但"合理"不等于"全部填 2"。早期版本按固定行数递增，结果 20 个条目全显示
    第 2 页 —— 目录页上满屏都是"....2"，一眼就是假的，比留空更难看。

    现在的做法：按每节的**正文体量**推算它落在第几页。
    - 正文从第 2 页开始（第 1 页是标题 + 目录）；
    - 按每页可容纳的字符数（从版心尺寸与字号估算）累计；
    - 标题本身占约 2 行。
    """
    doc_cfg = cfg.get("_document") or {}
    margin = doc_cfg.get("marginCm") or {}
    page_w = doc_cfg.get("pageWidthCm") or 21.0
    page_h = doc_cfg.get("pageHeightCm") or 29.7
    left = margin.get("left") or 3.17
    right = margin.get("right") or 3.17
    top = margin.get("top") or 2.54
    bottom = margin.get("bottom") or 2.54

    base_size = float(cfg.get("bodySizePt") or 12)
    line_spacing = float(cfg.get("lineSpacing") or 1.5)

    usable_h = max(float(page_h) - float(top) - float(bottom), 5.0)
    line_h = base_size * 1.2 * line_spacing / 72 * 2.54  # 行高（cm）
    lines_per_page = max(int(usable_h / line_h), 8)

    usable_w = max(float(page_w) - float(left) - float(right), 5.0)
    # 中文按字宽≈字号估算每行字数
    chars_per_line = max(int(usable_w / (base_size / 72 * 2.54)), 10)
    chars_per_page = lines_per_page * chars_per_line

    # 统计每个标题之后到下一个标题之前的字符数
    heading_texts = {text for _level, text in entries}
    section_chars: dict[str, int] = {}
    current = None
    for kind, payload in blocks:
        if kind == "heading":
            level, text = payload
            if level <= 3:
                current = text if text in heading_texts else None
                if current is not None:
                    section_chars.setdefault(current, 0)
                    section_chars[current] += chars_per_line * 2  # 标题占两行
                continue
        if current is not None:
            text = payload if isinstance(payload, str) else ""
            section_chars[current] += len(text)

    pages: dict[int, int] = {}
    page = 2
    consumed = 0
    for index, (_level, text) in enumerate(entries):
        pages[index] = page
        consumed += section_chars.get(text, chars_per_page // 4)
        while consumed > chars_per_page:
            consumed -= chars_per_page
            page += 1
    return pages


def set_three_line_borders(table, table_cfg: dict | None = None) -> None:
    """表格边框：按 `tables.style` 决定线型。

    三种样式：
    - `threeLine`（默认）：上下粗线 + 表头下细线，其余无线 —— 学术三线表；
    - `grid`：全部细线 —— 普通表格；
    - `plain`：完全无线 —— 排版留白用。

    线宽单位是 1/8 pt（Word 的 `w:sz`），所以外层 12 = 1.5pt。
    """
    cfg = table_cfg if isinstance(table_cfg, dict) else {}
    style = str(cfg.get("style") or "threeLine")
    outer = int(cfg.get("outerBorderSz") or 12)
    header = int(cfg.get("headerBorderSz") or 8)
    inner = int(cfg.get("innerBorderSz") or 0)

    if style == "plain":
        edges = {"top": 0, "bottom": 0, "left": 0, "right": 0, "insideH": 0, "insideV": 0}
    elif style == "grid":
        edges = {"top": outer, "bottom": outer, "left": outer, "right": outer,
                 "insideH": inner or 4, "insideV": inner or 4}
    else:
        edges = {"top": outer, "bottom": outer, "left": 0, "right": 0, "insideH": 0, "insideV": 0}

    tbl_pr = table._tbl.tblPr
    for existing in tbl_pr.findall(qn("w:tblBorders")):
        tbl_pr.remove(existing)
    borders = OxmlElement("w:tblBorders")
    for edge, size in edges.items():
        element = OxmlElement(f"w:{edge}")
        element.set(qn("w:val"), "single" if size > 0 else "none")
        element.set(qn("w:sz"), str(size))
        element.set(qn("w:space"), "0")
        borders.append(element)
    tbl_pr.append(borders)

    # 表头行：下边框（三线表）或全部边框（grid 已由 tblBorders 覆盖）
    if style == "threeLine" and len(table.rows) > 0:
        for cell in table.rows[0].cells:
            tc_pr = cell._tc.get_or_add_tcPr()
            for existing in tc_pr.findall(qn("w:tcBorders")):
                tc_pr.remove(existing)
            tc_borders = OxmlElement("w:tcBorders")
            bottom = OxmlElement("w:bottom")
            bottom.set(qn("w:val"), "single")
            bottom.set(qn("w:sz"), str(header))
            bottom.set(qn("w:space"), "0")
            tc_borders.append(bottom)
            tc_pr.append(tc_borders)


def body_width_cm(styles: dict) -> float:
    """版心宽度（厘米）：页宽减去左右页边距。

    表格按这个宽度分配列宽。写死 14.6 会在用户改页边距或换成 A4 横排后
    算错，列宽分配自然也就错了。
    """
    doc_cfg = styles.get("document") or {}
    width = doc_cfg.get("pageWidthCm")
    width = float(width) if isinstance(width, (int, float)) else 21.0
    margins = doc_cfg.get("marginCm") or {}
    left = margins.get("left")
    right = margins.get("right")
    left = float(left) if isinstance(left, (int, float)) else 3.17
    right = float(right) if isinstance(right, (int, float)) else 3.17
    usable = width - left - right
    # 减去单元格左右内边距的余量，避免刚好卡住导致折行
    return max(usable - 0.4, 4.0)


def _column_widths(rows: list[list[str]], columns: int, available_cm: float) -> list[float]:
    """按各列内容的显示宽度分配列宽（厘米）。

    为什么要自己算
    --------------
    python-docx 生成的表默认**等分列宽**。于是 5 列表格里的长表头（如
    「潜在生态风险指数」）被硬塞进 1/5 页宽，只能折行 —— 表头因此变成两行，
    行高塌缩，视觉判据会把它报成"行距过紧 0.3pt"。看渲染图才知道真因是折行。

    算法：用**显示宽度**（中文按 2、西文按 1）估算各列期望占比，按版心宽度分配，
    并给每列设下限，避免窄列被压成竖排。上限 34 个半角宽，防止某列一句话吃光宽度。
    """
    if columns <= 0 or available_cm <= 0:
        return []

    def display_width(value: str) -> int:
        total = 0
        for ch in value:
            total += 2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1
        return total

    desired: list[float] = []
    for index in range(columns):
        widest = 0
        for row in rows:
            cell = row[index] if index < len(row) else ""
            widest = max(widest, min(display_width(cell.strip()), 34))
        desired.append(max(widest, 6))

    total = sum(desired) or 1
    min_cm = 1.6
    widths = [max(available_cm * d / total, min_cm) for d in desired]

    overflow = sum(widths) - available_cm
    if overflow > 0:
        shrinkable = [max(w - min_cm, 0.0) for w in widths]
        capacity = sum(shrinkable)
        if capacity > 0:
            widths = [w - overflow * s / capacity for w, s in zip(widths, shrinkable)]
    return widths


def _apply_column_widths(table, widths: list[float]) -> None:
    """把列宽同时写进三处，缺一处都会被 Word/LO 忽略。

    python-docx 的 `cell.width` 只写 `w:tcW`，而表格布局真正的依据是
    `w:tblGrid/w:gridCol` 与 `w:tblW`：

    - `w:tblW`     整表宽度（固定布局下必须给 dxa 值）
    - `w:tblGrid`  每列的基准宽度数组
    - `w:tcW`      每个单元格的宽度（视觉上的最终依据）

    只设 `cell.width` 时，LibreOffice 会退回按内容自动布局，于是长表头仍然
    折行 —— 表现就是"设了没用"。三处一起写才生效。
    """
    from docx.shared import Cm as _Cm

    total_twips = 0
    for width in widths:
        total_twips += int(width * 566.93)  # 1 cm ≈ 566.93 twips

    tbl_pr = table._tbl.tblPr
    # 1) 整表宽度 + 固定布局
    for existing in tbl_pr.findall(qn("w:tblW")):
        tbl_pr.remove(existing)
    tbl_w = OxmlElement("w:tblW")
    tbl_w.set(qn("w:w"), str(total_twips))
    tbl_w.set(qn("w:type"), "dxa")
    tbl_pr.append(tbl_w)

    for existing in tbl_pr.findall(qn("w:tblLayout")):
        tbl_pr.remove(existing)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tbl_pr.append(layout)

    # 2) 列宽数组
    grid = table._tbl.find(qn("w:tblGrid"))
    if grid is not None:
        for existing in list(grid):
            grid.remove(existing)
        for width in widths:
            col = OxmlElement("w:gridCol")
            col.set(qn("w:w"), str(int(width * 566.93)))
            grid.append(col)

    # 3) 每个单元格
    for c_index, width in enumerate(widths):
        if c_index >= len(table.columns):
            break
        for row_obj in table.rows:
            row_obj.cells[c_index].width = _Cm(width)


def add_table(
    document,
    rows: list[list[str]],
    cfg: dict,
    caption: str | None = None,
    table_cfg: dict | None = None,
    available_cm: float = 14.6,
) -> None:
    """按 Markdown 表格数据建表。

    题注放在**表格上方**（国内公文与多数期刊惯例都是表题在上、图题在下）。
    边框、底色、单元格边距、数字对齐全部来自 `tables` 配置。
    """
    if not rows:
        return
    tcfg = table_cfg if isinstance(table_cfg, dict) else {}
    if caption:
        _add_caption(document, caption, cfg, above=True)

    columns = max(len(r) for r in rows)
    table = document.add_table(rows=len(rows), cols=columns)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # 按内容分配列宽，避免长表头折行（见 _column_widths 的说明）
    widths = _column_widths(rows, columns, available_cm)
    if widths and tcfg.get("autoFit", True) is not False:
        table.autofit = False
        _apply_column_widths(table, widths)
    else:
        table.autofit = True

    header_fill = hex_to_rgb(tcfg.get("headerFill"))
    header_bold = tcfg.get("headerBold", True)
    numeric_align = str(tcfg.get("numericAlign") or "center").lower()
    padding = tcfg.get("cellPaddingPt")

    for r_index, row in enumerate(rows):
        for c_index in range(columns):
            cell = table.cell(r_index, c_index)
            cell.text = ""
            paragraph = cell.paragraphs[0]
            text = (row[c_index] if c_index < len(row) else "").strip()
            add_inline(paragraph, text, cfg, size_pt=cfg["bodySizePt"] - 1)

            # 纯数字单元格按配置对齐，其余居中
            is_number = bool(re.fullmatch(r"[-+]?\d+(?:[.,]\d+)?%?", text))
            align_key = numeric_align if is_number else "center"
            paragraph.paragraph_format.alignment = {
                "left": WD_ALIGN_PARAGRAPH.LEFT,
                "right": WD_ALIGN_PARAGRAPH.RIGHT,
                "center": WD_ALIGN_PARAGRAPH.CENTER,
            }.get(align_key, WD_ALIGN_PARAGRAPH.CENTER)
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)

            if r_index == 0 and header_bold:
                for run in paragraph.runs:
                    run.font.bold = True

            if r_index == 0 and header_fill is not None:
                _shade_cell(cell, header_fill)

            if isinstance(padding, (int, float)) and padding > 0:
                _set_cell_margins(cell, float(padding))

    set_three_line_borders(table, tcfg)

    # 跨页时重复表头
    if tcfg.get("repeatHeaderRow", True) and len(table.rows) > 0:
        tr_pr = table.rows[0]._tr.get_or_add_trPr()
        header_flag = OxmlElement("w:tblHeader")
        header_flag.set(qn("w:val"), "true")
        tr_pr.append(header_flag)


def _shade_cell(cell, rgb: tuple[int, int, int]) -> None:
    """给单元格加底纹（十六进制颜色）。"""
    tc_pr = cell._tc.get_or_add_tcPr()
    for existing in tc_pr.findall(qn("w:shd")):
        tc_pr.remove(existing)
    shading = OxmlElement("w:shd")
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), "%02X%02X%02X" % rgb)
    tc_pr.append(shading)


def _set_cell_margins(cell, pt: float) -> None:
    """设置单元格内边距（磅）。"""
    tc_pr = cell._tc.get_or_add_tcPr()
    for existing in tc_pr.findall(qn("w:tcMar")):
        tc_pr.remove(existing)
    margins = OxmlElement("w:tcMar")
    twips = str(int(pt * 20))  # 1pt = 20 twips
    for edge in ("top", "bottom", "left", "right"):
        node = OxmlElement(f"w:{edge}")
        node.set(qn("w:w"), twips)
        node.set(qn("w:type"), "dxa")
        margins.append(node)
    tc_pr.append(margins)


def _add_caption(document, text: str, cfg: dict, *, above: bool) -> None:
    """加一行居中题注（图题在下、表题在上，小一号字）。"""
    paragraph = document.add_paragraph()
    fmt = paragraph.paragraph_format
    fmt.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fmt.space_before = Pt(cfg["bodySizePt"] * 0.3)
    fmt.space_after = Pt(cfg["bodySizePt"] * 0.3)
    fmt.keep_with_next = above  # 表题必须跟表在一起
    run = paragraph.add_run(text)
    set_run_font(run, cfg["latinFont"], cfg["bodyFont"], max(cfg["bodySizePt"] - 1, 8))


def add_image(document, path: Path, alt: str, cfg: dict, max_width_cm: float = 14.0) -> bool:
    """插入一张图片，按版心宽度等比缩放，并自动加"图 N"题注。

    Markdown 里的 `![说明](路径)` 此前会被当成普通段落原样打印出方括号和路径 ——
    这是"丢一份成品文档进来改"这条主链路最难受的地方：`word_convert` 把图片抽到
    `*_files/` 并写好了相对链接，重建时却全部变成文字。

    约束：
    - 路径相对 `draft.md` 所在目录解析（转换产物的链接就是这么写的）；
    - 超过版心宽度时按宽度等比缩放，不放大（放大只会糊）；
    - 找不到文件时**不静默跳过**：留一行可见的说明，否则用户永远不知道图丢了。
    """
    if not path.is_file():
        paragraph = document.add_paragraph()
        set_paragraph_format(paragraph, cfg, indent=False)
        # 只写文件名，不写绝对路径 —— 成品文档不该泄漏本机目录结构
        run = paragraph.add_run(f"[缺图] {alt or path.name}（找不到文件 {path.name}）")
        set_run_font(run, cfg["latinFont"], cfg["bodyFont"], cfg["bodySizePt"])
        run.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)
        return False

    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(cfg["bodySizePt"] * 0.4)
    paragraph.paragraph_format.space_after = Pt(0)
    run = paragraph.add_run()
    try:
        run.add_picture(str(path), width=Cm(max_width_cm))
    except Exception as exc:  # noqa: BLE001 - 图片损坏时降级为说明，别让构建失败
        print(f"[WARN] 插图失败 {path}：{exc}", file=sys.stderr)
        fallback = document.add_paragraph()
        set_paragraph_format(fallback, cfg, indent=False)
        r = fallback.add_run(f"[插图失败] {alt or path.name}")
        set_run_font(r, cfg["latinFont"], cfg["bodyFont"], cfg["bodySizePt"])
        return False

    if alt.strip() != "":
        _add_caption(document, alt.strip(), cfg, above=False)
    return True


def parse_markdown(text: str) -> tuple[list[tuple[str, object]], dict[str, str]]:
    """把 Markdown 切成块：(类型, 载荷) 序列 + 脚注表。

    返回二元组而不是单个列表：脚注定义（`[^1]: ...`）不出现在正文流里，它的正文
    要挂到引用位置去。把两者分开返回最省事，也免得调用方再从块序列里捞。
    """
    blocks: list[tuple[str, object]] = []
    footnotes: dict[str, str] = {}
    lines = text.replace("\r\n", "\n").split("\n")
    i = 0
    # 段落级样式覆盖：`<!-- style: {...} -->` 作用于紧随其后的那**一个**块。
    # 用 pending 变量而非给每个块加字段，是为了让 block 结构保持 (kind, payload)
    # 的二元组 —— 下游二十几处解包都依赖这个形状。
    pending_style: dict | None = None
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()

        if stripped == "":
            i += 1
            continue

        # 样式指令独占一行，不产块，只记下待应用
        style_match = STYLE_DIRECTIVE.match(stripped)
        if style_match is not None:
            try:
                parsed = json.loads(style_match.group(1))
            except json.JSONDecodeError:
                print(f"[WARN] 样式指令不是合法 JSON，已忽略：{stripped[:60]}", file=sys.stderr)
                parsed = None
            if isinstance(parsed, dict) and parsed:
                pending_style = parsed
            i += 1
            continue

        def _emit(kind: str, payload, *, keep_style: bool = False) -> None:
            """吐出块；把待应用的样式附加到载荷尾部。

            `keep_style=True` 时不清空 pending（目前未用，留给"一组块共用样式"
            的扩展）。默认消费掉，保证指令只作用于紧邻的一段。
            """
            nonlocal pending_style
            if pending_style is not None:
                blocks.append((kind, {"payload": payload, "override": pending_style}))
                if not keep_style:
                    pending_style = None
            else:
                blocks.append((kind, payload))

        if stripped.startswith("#"):
            match = re.match(r"^(#{1,6})\s+(.*)$", stripped)
            if match:
                _emit("heading", (len(match.group(1)), match.group(2).strip()))
                i += 1
                continue

        if stripped.startswith("|") and TABLE_ROW.match(stripped):
            table_rows: list[list[str]] = []
            while i < len(lines):
                candidate = lines[i].strip()
                if not candidate.startswith("|"):
                    break
                if TABLE_DIVIDER.match(candidate):
                    i += 1
                    continue
                match = TABLE_ROW.match(candidate)
                if match:
                    table_rows.append([c.strip() for c in match.group(1).split("|")])
                i += 1
            if table_rows:
                _emit("table", table_rows)
            continue

        # 块级公式：整行 $$...$$，也可能跨多行
        display = extract_display(stripped)
        if display is not None:
            _emit("math", display)
            i += 1
            continue
        if stripped.startswith("$$"):
            # 跨行累加到闭合的 $$
            buffer = stripped[2:]
            i += 1
            while i < len(lines) and "$$" not in lines[i]:
                buffer += "\n" + lines[i]
                i += 1
            if i < len(lines):
                buffer += "\n" + lines[i].split("$$")[0]
                i += 1
            content = buffer.replace("$$", "").strip()
            if content != "":
                _emit("math", content)
            continue

        # 图片：![说明](路径)
        image_match = IMAGE_LINE.match(stripped)
        if image_match is not None:
            _emit("image", (image_match.group("src").strip(), image_match.group("alt").strip()))
            i += 1
            continue

        # 脚注定义：[^1]: 内容 —— 收集到单独的注册表，不占正文位置
        footnote = FOOTNOTE_DEF.match(stripped)
        if footnote is not None:
            footnotes[footnote.group("id")] = footnote.group("text").strip()
            i += 1
            continue

        # 分隔线 --- / *** / ___（独占一行且至少三个字符）
        if re.fullmatch(r"(?:-{3,}|\*{3,}|_{3,})", stripped):
            _emit("pagebreak", None)
            i += 1
            continue

        unordered = LIST_UNORDERED.match(stripped)
        if unordered:
            _emit("bullet", unordered.group(1).strip())
            i += 1
            continue

        ordered = LIST_ORDERED.match(stripped)
        if ordered:
            _emit("ordered", (ordered.group(1), ordered.group(2).strip()))
            i += 1
            continue

        if stripped.startswith(">"):
            _emit("quote", stripped.lstrip(">").strip())
            i += 1
            continue

        _emit("paragraph", stripped)
        i += 1
    return blocks, footnotes


def apply_heading_color(document, cfg: dict, styles: dict | None = None) -> None:
    """把标题样式改成黑色，并按标题角色设置字号层次。

    python-docx 默认模板的 Heading 样式带 Word 主题蓝（#2F5496）。技术文档、
    论文、公文都用黑色标题；主题蓝在打印稿里像链接，在正式文档里是硬伤。
    这里直接改样式定义，让所有标题继承，不必逐段覆盖。

    字号/间距来自 `paragraphs.title / heading1 / heading2 / heading3`，
    所以"标题想要更大的层次差"改偏好即可，不用动脚本。
    """
    for level in range(0, 6):
        style_name = "Title" if level == 0 else f"Heading {level}"
        try:
            style = document.styles[style_name]
        except KeyError:
            continue
        style.font.color.rgb = RGBColor(0x00, 0x00, 0x00)

        role = "title" if level == 0 else f"heading{min(level, 3)}"
        if styles is not None:
            latin, east = role_font(styles, "title" if level == 0 else "heading")
            style.font.size = Pt(role_size(styles, role))
            section = styles["paragraphs"].get(role) or {}
            if section.get("bold") is True:
                style.font.bold = True
            elif section.get("bold") is False:
                style.font.bold = False
            for key, attr in (("spaceBeforePt", "space_before"), ("spaceAfterPt", "space_after")):
                value = section.get(key)
                if isinstance(value, (int, float)):
                    setattr(style.paragraph_format, attr, Pt(float(value)))
            if section.get("keepWithNext") is True:
                style.paragraph_format.keep_with_next = True
        else:
            latin, east = cfg["latinFont"], cfg["bodyFont"]
            style.paragraph_format.space_before = Pt(cfg["bodySizePt"] * 0.75)
            style.paragraph_format.space_after = Pt(cfg["bodySizePt"] * 0.35)
            style.paragraph_format.keep_with_next = True

        style.font.name = latin
        rpr = style.element.get_or_add_rPr()
        rfonts = rpr.find(qn("w:rFonts"))
        if rfonts is None:
            rfonts = OxmlElement("w:rFonts")
            rpr.append(rfonts)
        rfonts.set(qn("w:ascii"), latin)
        rfonts.set(qn("w:hAnsi"), latin)
        rfonts.set(qn("w:eastAsia"), east)


def add_display_math(document, latex: str, cfg: dict) -> None:
    """插入一个居中的块级公式（Word 原生 OMML，可双击编辑）。

    两个坑都在这里踩过：
    1. 段落里不能留空 run —— 会在公式后多出一个行高。
    2. **必须把行距改成单倍**。正文是 1.5 倍行距，公式段若继承它，一个带分式的
       高行盒会被乘以 1.5，视觉上就是公式上下各多一大块空白。公式自己决定高度，
       行距必须放开。
    """
    paragraph = document.add_paragraph()
    fmt = paragraph.paragraph_format
    fmt.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fmt.line_spacing_rule = WD_LINE_SPACING.SINGLE
    fmt.space_before = Pt(cfg["bodySizePt"] * 0.35)
    fmt.space_after = Pt(cfg["bodySizePt"] * 0.35)
    # 清掉可能存在的空 run
    for run_element in list(paragraph._p.findall(qn("w:r"))):
        paragraph._p.remove(run_element)
    try:
        paragraph._p.append(latex_to_omml_element(latex))
    except Exception as exc:  # noqa: BLE001 - 转不出来时降级为文本，别让构建失败
        print(f"[WARN] 公式转换失败，按文本插入：{exc}", file=sys.stderr)
        run = paragraph.add_run(latex)
        set_run_font(run, cfg["latinFont"], cfg["bodyFont"])


def latex_to_omml_element(latex: str):
    """把 LaTeX 转成 lxml 元素。"""
    from docx.oxml import parse_xml

    return parse_xml(latex_to_omml(latex))


def check_declared_fonts(styles: dict) -> dict:
    """构建前检查样式里声明的字体本机有没有。

    为什么要查：Word 只是**引用**字体名，缺字体时渲染器静默回退，用户看到的是
    "字体设置没生效"。构建阶段明确报出来，比等 `word_render` 看图时才发现要好。

    查不到不算构建失败 —— 用户可能就是在给别人的机器准备文档。返回报告由调用方
    决定怎么提示。
    """
    families = declared_families(styles)
    if not families:
        return {"ok": True, "checked": [], "missing": []}
    try:
        from fonts import check_fonts

        result = check_fonts(families)
    except Exception as exc:  # noqa: BLE001 - 字体检测是辅助信息，不该让构建失败
        return {"ok": True, "checked": families, "missing": [], "error": str(exc)[:160]}
    return {
        "ok": result.get("ok", True),
        "checked": families,
        "missing": result.get("missing") or [],
    }


def _apply_paragraph_style(
    paragraph,
    styles: dict,
    role: str,
    *,
    indent: bool | None = None,
    override: dict | None = None,
) -> None:
    """按段落角色应用格式（对齐、行距、间距、缩进），并叠加**段落级覆盖**。

    `indent` 显式传 False 时强制不首行缩进（题注、列表、公式这些不该缩进的场景）；
    None 表示按角色配置走。

    `override` 来自 Markdown 里的 `<!-- style: {...} -->` 指令，只作用于紧邻的
    那一个块。用途：某一段需要特殊处理（居中、加大行距、段前分页），而同类
    其它段落不该跟着变。覆盖是**浅层合并**到该角色配置上的 —— 只改指定的键，
    其余继承角色默认，所以不会出现"只设了居中却把行距也重置了"。

    支持的字号键：
    - `fontSizePt`：该段绝对字号（磅），优先级高于角色的 `sizeDelta`；
      实际渲染时由调用方把字号传给 `add_inline`，因为字号是 run 级属性。
    """
    section = dict(styles["paragraphs"].get(role) or styles["paragraphs"]["body"])
    if isinstance(override, dict) and override:
        # 只接受段落格式认识的键，防止把 fontSizePt 之类混进 paragraph_format
        for key, value in override.items():
            if key in _PARAGRAPH_OVERRIDE_KEYS:
                section[key] = value
    fmt = paragraph.paragraph_format

    align = str(section.get("alignment") or "justify").lower()
    fmt.alignment = {
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    }.get(align, WD_ALIGN_PARAGRAPH.JUSTIFY)

    rule = section.get("lineSpacingRule") or "multiple"
    spacing = section.get("lineSpacing")
    if rule == "single":
        fmt.line_spacing_rule = WD_LINE_SPACING.SINGLE
    elif rule == "exactly" and isinstance(spacing, (int, float)):
        fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        fmt.line_spacing = Pt(float(spacing))
    elif rule == "atLeast" and isinstance(spacing, (int, float)):
        fmt.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
        fmt.line_spacing = Pt(float(spacing))
    elif isinstance(spacing, (int, float)):
        fmt.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        fmt.line_spacing = float(spacing)

    for key, attr in (("spaceBeforePt", "space_before"), ("spaceAfterPt", "space_after")):
        value = section.get(key)
        if isinstance(value, (int, float)):
            setattr(fmt, attr, Pt(float(value)))

    if indent is None:
        chars = section.get("firstLineIndentChars")
        indent = isinstance(chars, (int, float)) and chars != 0
        if indent:
            fmt.first_line_indent = Pt(styles["baseSizePt"] * float(chars))

    if indent is False:
        fmt.first_line_indent = Pt(0)

    left = section.get("leftIndentPt")
    if isinstance(left, (int, float)) and left != 0:
        fmt.left_indent = Pt(float(left))
    right = section.get("rightIndentPt")
    if isinstance(right, (int, float)) and right != 0:
        fmt.right_indent = Pt(float(right))
    hanging = section.get("hangingIndentPt")
    if isinstance(hanging, (int, float)) and hanging != 0:
        fmt.first_line_indent = Pt(-float(hanging))

    if section.get("keepWithNext") is True:
        fmt.keep_with_next = True
    if section.get("pageBreakBefore") is True:
        fmt.page_break_before = True


# 段落级覆盖允许的键（与 DEFAULT_PARAGRAPHS 的字段对齐 + fontSizePt）。
# 白名单而非黑名单：override 来自 Markdown，属外部输入，不该能把任意键
# 塞进 python-docx 的 paragraph_format。
_PARAGRAPH_OVERRIDE_KEYS = frozenset({
    "sizeDelta",
    "fontSizePt",
    "lineSpacing",
    "lineSpacingRule",
    "spaceBeforePt",
    "spaceAfterPt",
    "firstLineIndentChars",
    "leftIndentPt",
    "rightIndentPt",
    "hangingIndentPt",
    "alignment",
    "bold",
    "keepWithNext",
    "pageBreakBefore",
})


def _override_font_size(styles: dict, role: str, override: dict | None) -> float | None:
    """段落级字号覆盖：返回该段实际字号（磅），没有覆盖返回 None。

    `fontSizePt` 是绝对值，`sizeDelta` 是相对正文字号的偏移。两者都在
    override 里时以 `fontSizePt` 为准（用户的绝对意图更强）。
    """
    if not isinstance(override, dict) or not override:
        return None
    if isinstance(override.get("fontSizePt"), (int, float)):
        return float(override["fontSizePt"])
    if isinstance(override.get("sizeDelta"), (int, float)):
        return max(styles["baseSizePt"] + float(override["sizeDelta"]), 5.0)
    return None


def build(project: Path, input_name: str, output_name: str) -> dict:
    """主构建流程。"""
    spec = read_json(project / "spec.json", default=None)
    source = project / input_name
    if not source.is_file():
        return {"ok": False, "reason": "missing-draft", "message": f"找不到草稿 {source}，先写出 draft.md。"}

    preferences = load_preferences()
    styles = resolve_styles(preferences, spec if isinstance(spec, dict) else {})
    cfg = legacy_view(styles)
    font_report = check_declared_fonts(styles)

    text = source.read_text(encoding="utf-8-sig")
    document = Document()
    apply_body_style(document, cfg)
    apply_page_setup(document, cfg, styles)
    apply_heading_color(document, cfg, styles)
    strip_heading_borders(document)
    init_footnote_part(document)

    title = ""
    if isinstance(spec, dict) and isinstance(spec.get("title"), str):
        title = spec["title"]

    blocks, footnotes = parse_markdown(text)
    heading_count = 0
    paragraph_count = 0
    table_count = 0
    math_count = 0
    image_count = 0
    image_missing: list[str] = []
    caption_figure = 0
    caption_table = 0

    # 文档主标题：正文第一块本身就是 `#` 级标题时不再重复添加
    has_own_title = bool(blocks) and blocks[0][0] == "heading" and blocks[0][1][0] == 1
    if title != "" and not has_own_title:
        heading = document.add_heading(title, level=0)
        for run in heading.runs:
            set_run_font(run, cfg["latinFont"], cfg["bodyFont"])
        heading.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
        # 标题后留一页空白？不 —— 目录若开启会在它后面插入分页
        title_para = heading
    else:
        title_para = None

    toc_wanted = (
        styles["document"].get("tocEnabled", True) is not False
        and bool(title != "" or has_own_title)
        and _count_headings(blocks) >= 3
    )
    # 目录预填条目：取 1~3 级标题，但**排除文档主标题**。
    # `# 标题` 是文档名，不是章节；把它列进目录会让目录第一行变成文档名重复。
    toc_entries = []
    skip_first_h1 = True
    for k, p in blocks:
        if k != "heading" or not (1 <= p[0] <= 3):
            continue
        if p[0] == 1 and skip_first_h1:
            skip_first_h1 = False
            continue  # 跳过第一个 1 级标题（= 文档主标题）
        toc_entries.append((p[0], p[1]))
    # 目录位置分两种情况：
    #   a) 文档没有自己的 `#` 标题（标题由这里加）→ 标题后立刻插目录；
    #   b) 草稿自带 `#` 标题 → 目录在**第一个标题渲染之后**插入（见循环里那段）。
    # 早期版本无条件在循环外插目录，结果目录跑到了文档标题前面。
    toc_inserted = False
    if toc_wanted and title != "" and not has_own_title:
        add_toc(document, cfg, toc_entries, blocks, styles["document"])
        toc_inserted = True

    # 有序列表编号状态：遇到非列表块就把计数清零，让每个列表块从 1 开始。
    # Word 的 List Number 样式共享同一套编号定义，不重置的话第二组会接着 3、4 编。
    numbering_state = {"index": 0}
    base_dir = source.parent
    toc_inserted = False
    # 文档主标题是否已渲染（草稿自带 `#` 标题时用它判断"这是标题还是章节"）
    title_done = False

    for kind, payload in blocks:
        # 段落级样式覆盖：`<!-- style: {...} -->` 让某一块脱离角色样式。
        # parse_markdown 会把载荷包成 {"payload":…, "override":{…}}，
        # 这里拆开并把 override 传给该块自己的渲染调用。
        override: dict = {}
        if isinstance(payload, dict) and "payload" in payload and "override" in payload:
            override = payload.get("override") or {}
            payload = payload.get("payload")

        if kind != "ordered":
            numbering_state["index"] = 0
        if kind == "heading":
            level, heading_text = payload
            # 层级映射必须与 convert.py 的 style_map 对称，否则往返会丢一级：
            #   convert 把 Word 的 Title → `#`，Heading 1 → `##`
            #   这里就必须把 `#` → Title，`##` → Heading 1
            # 早期直接把 `#` 写成 Heading 1，于是 build→convert 往返把文档
            # 主标题降成了章节级（CI 断言"缺一级标题"抓到的就是这个）。
            word_level = 0 if level == 1 else min(level - 1, 9)
            heading = document.add_heading(heading_text, level=word_level)
            for run in heading.runs:
                set_run_font(run, cfg["latinFont"], cfg["bodyFont"])
            # 文档主标题居中，章节标题靠左 —— 两者共用 level==1 的分支，
            # 所以这里要显式区分：只有"第一个 1 级标题"是文档主标题。
            is_main_title = level == 1 and not title_done
            if is_main_title:
                heading.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
                heading.paragraph_format.first_line_indent = Pt(0)
                title_done = True
            elif level == 1:
                heading.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT

            # 段落级样式覆盖：标题也能单独调（比如让某一节的标题居中）
            if override:
                role_for_override = "title" if is_main_title else f"heading{min(level, 3)}"
                _apply_paragraph_style(heading, styles, role_for_override, indent=False, override=override)
                extra_size = _override_font_size(styles, role_for_override, override)
                if extra_size is not None:
                    for run in heading.runs:
                        run.font.size = Pt(extra_size)
            heading_count += 1
            # 目录插在**主标题之后**。草稿自带 `#` 标题时，标题由这里渲染，
            # 所以目录不能提前在循环外插入 —— 否则目录会跑到文档标题前面。
            if toc_wanted and not toc_inserted and level == 1:
                add_toc(document, cfg, toc_entries, blocks, styles["document"])
                toc_inserted = True
        elif kind == "paragraph":
            paragraph = document.add_paragraph()
            _apply_paragraph_style(paragraph, styles, "body", indent=True, override=override)
            size_override = _override_font_size(styles, "body", override)
            add_inline(paragraph, payload, cfg, footnotes=footnotes, size_pt=size_override)
            paragraph_count += 1
        elif kind == "bullet":
            paragraph = document.add_paragraph(style="List Bullet")
            _apply_paragraph_style(paragraph, styles, "list", indent=False, override=override)
            add_inline(paragraph, payload, cfg, footnotes=footnotes,
                       size_pt=_override_font_size(styles, "list", override))
            segment = paragraph.paragraph_format
            if not (isinstance(override, dict) and "leftIndentPt" in override):
                segment.left_indent = Pt(cfg["bodySizePt"] * 2)
        elif kind == "ordered":
            _, ordered_text = payload
            numbering_state["index"] += 1
            numbering_state["active"] = True
            # 用字面量序号 + 悬挂缩进，保证每组列表都从 1 开始（见 _restart_numbering 注释）
            paragraph = document.add_paragraph()
            _apply_paragraph_style(paragraph, styles, "list", indent=False, override=override)
            _restart_numbering(paragraph, numbering_state["index"])
            _ordered_prefix(paragraph, numbering_state["index"], cfg)
            add_inline(paragraph, ordered_text, cfg, footnotes=footnotes,
                       size_pt=_override_font_size(styles, "list", override))
        elif kind == "quote":
            paragraph = document.add_paragraph()
            _apply_paragraph_style(paragraph, styles, "quote", indent=False, override=override)
            if not (isinstance(override, dict) and "leftIndentPt" in override):
                paragraph.paragraph_format.left_indent = Pt(cfg["bodySizePt"] * 2)
            add_inline(paragraph, payload, cfg, footnotes=footnotes,
                       size_pt=_override_font_size(styles, "quote", override))
        elif kind == "table":
            caption_table += 1
            add_table(
                document,
                payload,
                cfg,
                table_cfg=styles["tables"],
                available_cm=body_width_cm(styles),
            )
            table_count += 1
        elif kind == "math":
            add_display_math(document, payload, cfg)
            math_count += 1
        elif kind == "image":
            src, alt = payload
            image_path = (base_dir / src).resolve()
            inserted = add_image(document, image_path, alt, cfg)
            if inserted:
                image_count += 1
                # 题注里若用户已经自己写了"图 1"就不再重复编号
                if alt.strip() != "" and not re.match(r"^(?:图|Figure)\s*\d+", alt.strip()):
                    caption_figure += 1
            else:
                image_missing.append(src)
        elif kind == "pagebreak":
            document.add_page_break()

    # 页脚页码（放在最后加：此时 section 已确定）
    if styles["document"].get("pageNumbers", True) is not False:
        for section in document.sections:
            add_page_number_footer(section, cfg, styles["document"])

    # 脚注正文必须在 save 之前写进 footnotes.xml
    footnote_written = commit_footnotes(document, cfg)

    target = project / output_name
    target.parent.mkdir(parents=True, exist_ok=True)
    document.save(str(target))

    warnings = []
    if font_report.get("missing"):
        warnings.append(
            "本机缺字体：" + "、".join(font_report["missing"]) +
            "。渲染时会回退，视觉验收看到的不是最终效果；用 word_font action=plan 看怎么补。"
        )
    if image_missing:
        warnings.append(
            f"{len(image_missing)} 张图片找不到文件：" + "、".join(image_missing[:5]) +
            "。路径按 draft.md 所在目录解析；文档里已留可见的 [缺图] 标记。"
        )

    return {
        "ok": True,
        "path": str(target),
        "headings": heading_count,
        "paragraphs": paragraph_count,
        "tables": table_count,
        "formulas": math_count,
        "images": image_count,
        "imagesMissing": image_missing,
        "figures": caption_figure,
        "toc": toc_wanted,
        "footnotes": footnote_written,
        "fonts": {"checked": font_report.get("checked"), "missing": font_report.get("missing")},
        "formatting": cfg,
        "stylesApplied": {
            "paragraphRoles": sorted(styles["paragraphs"].keys()),
            "fontRoles": sorted(styles["fonts"].keys()),
            "tableStyle": styles["tables"].get("style"),
            "textStyles": sorted(styles["textStyles"].keys()),
        },
        "warnings": warnings,
        "title": title,
    }


def _count_headings(blocks) -> int:
    """数 1~3 级标题（决定要不要放目录）。"""
    return sum(1 for kind, payload in blocks if kind == "heading" and 1 <= payload[0] <= 3)


def _restart_numbering(paragraph, index: int) -> None:
    """有序列表项：把序号写成字面量并设悬挂缩进。

    为什么不用 Word 的自动编号
    --------------------------
    `List Number` 样式共享同一个 `w:numId`，同一文档里多组列表会**连续编号**
    —— 第一节 1、2，第二节接着 3、4。要让它按组重启，得给每组列表建一个独立的
    `w:num` 定义并挂 `w:startOverride`，那是几十行底层 XML，还容易和用户自己的
    模板冲突。

    写成字面量序号反而更稳：每组列表从 1 开始是显然的，`convert.py` 往返也能
    原样读回来（它按 `^\\d+[.)]` 认列表）。视觉上与自动编号没有区别 —— 悬挂缩进
    保证折行时文字对齐全，而不是顶到序号下面。
    """
    paragraph.paragraph_format.left_indent = Pt(24)
    paragraph.paragraph_format.first_line_indent = Pt(-16)


def _ordered_prefix(paragraph, index: int, cfg: dict) -> None:
    """在段落开头写"1. "这类序号（与正文同字号）。"""
    run = paragraph.add_run(f"{index}. ")
    set_run_font(run, cfg["latinFont"], cfg["bodyFont"])


def main(argv: list[str] | None = None) -> int:
    """入口。"""
    force_utf8_stdio()
    parser = argparse.ArgumentParser(description="Word Master 构建 DOCX")
    parser.add_argument("--project", required=True)
    parser.add_argument("--input", default="draft.md")
    parser.add_argument("--output", default="output.docx")
    args = parser.parse_args(argv)

    result = build(Path(args.project).expanduser(), args.input, args.output)
    emit(result)
    return 0 if result.get("ok") else 2


if __name__ == "__main__":
    raise SystemExit(main())

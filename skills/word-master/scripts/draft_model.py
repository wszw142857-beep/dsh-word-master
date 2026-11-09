#!/usr/bin/env python3
"""Word Master — 把 draft.md / docx 统一成块序列，供检查引擎使用。

两个提取器输出同一种形状（见 wm_checks 模块文档），规则层只认那个形状。这样
"审阅界面查 draft.md" 与 "质检门查 docx" 用的是同一套判据，不会漂移。

关键约定：`line` 字段
--------------------
- draft.md：**1-based 行号**，审阅界面据此定位并支持回写。
- docx：段落序号 + 1（同样 1-based，语义是"第几段"）。

审阅界面的回写只对 draft.md 生效 —— 回写 docx 会破坏样式。所以界面拿到的源
永远是 draft.md；docx 只用来做最终质检。
"""

from __future__ import annotations

import re
from pathlib import Path

LIST_UNORDERED = re.compile(r"^\s*[-*]\s+(.*)$")
LIST_ORDERED = re.compile(r"^\s*(\d+)[.)]\s+(.*)$")
TABLE_ROW = re.compile(r"^\s*\|(.+)\|\s*$")
TABLE_DIVIDER = re.compile(r"^\s*\|?[\s:|-]+\|?\s*$")

# 段落级样式指令：`<!-- style: {...} -->`。
# 它不影响正文内容，解析块序列时**必须跳过** —— 否则它会变成一个"段落"出现
# 在审阅界面里，而且后续所有行号的语义都会和构建侧错开一位。
STYLE_DIRECTIVE = re.compile(r"^\s*<!--\s*style:\s*(\{.*?\})\s*-->\s*$")


def _clean_inline(text: str) -> str:
    """去掉行内标记，供检查使用（判据针对"读者看到的字"）。"""
    text = re.sub(r"\*\*(.+?)\*\*", r"\1", text)
    text = re.sub(r"(?<!\*)\*(?!\*)(.+?)(?<!\*)\*(?!\*)", r"\1", text)
    text = re.sub(r"`(.+?)`", r"\1", text)
    return text


def blocks_from_markdown(path: str | Path) -> list[dict]:
    """解析 draft.md 成块序列。"""
    source = Path(path)
    raw = source.read_text(encoding="utf-8-sig")
    lines = raw.replace("\r\n", "\n").split("\n")

    blocks: list[dict] = []
    i = 0
    pending_override: dict | None = None
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()
        line_no = i + 1  # 1-based

        if stripped == "":
            i += 1
            continue

        # 段落级样式指令：不产块，只记下给下一个块
        style_match = STYLE_DIRECTIVE.match(stripped)
        if style_match is not None:
            import json as _json
            try:
                parsed = _json.loads(style_match.group(1))
                if isinstance(parsed, dict):
                    pending_override = parsed
            except Exception:  # noqa: BLE001 - 坏指令按不存在处理
                pass
            i += 1
            continue

        def _append(block: dict) -> None:
            """附上待应用的样式覆盖后入列。"""
            nonlocal pending_override
            if pending_override is not None:
                block["styleOverride"] = pending_override
                pending_override = None
            blocks.append(block)

        # 标题
        if stripped.startswith("#"):
            match = re.match(r"^(#{1,6})\s+(.*)$", stripped)
            if match:
                _append(
                    {
                        "kind": "heading",
                        "level": len(match.group(1)),
                        "text": _clean_inline(match.group(2).strip()),
                        "raw": stripped,
                        "line": line_no,
                    }
                )
                i += 1
                continue

        # 表格：整块收成一个块，文本是各单元格拼接
        if stripped.startswith("|") and TABLE_ROW.match(stripped):
            start = line_no
            cells: list[str] = []
            while i < len(lines):
                candidate = lines[i].strip()
                if not candidate.startswith("|"):
                    break
                if TABLE_DIVIDER.match(candidate):
                    i += 1
                    continue
                match = TABLE_ROW.match(candidate)
                if match:
                    cells.extend(c.strip() for c in match.group(1).split("|"))
                i += 1
            _append(
                {
                    "kind": "table",
                    "level": None,
                    "text": " | ".join(c for c in cells if c != ""),
                    "raw": "\n".join(lines[start - 1:i]),
                    "line": start,
                }
            )
            continue

        # 块级公式
        if stripped.startswith("$$"):
            start = line_no
            if stripped.endswith("$$") and len(stripped) > 4:
                i += 1
            else:
                i += 1
                while i < len(lines) and "$$" not in lines[i]:
                    i += 1
                if i < len(lines):
                    i += 1
            _append(
                {
                    "kind": "math",
                    "level": None,
                    "text": "",
                    "raw": "\n".join(lines[start - 1:i]),
                    "line": start,
                }
            )
            continue

        unordered = LIST_UNORDERED.match(stripped)
        if unordered:
            _append(
                {
                    "kind": "list",
                    "level": None,
                    "text": _clean_inline(unordered.group(1).strip()),
                    "raw": line,
                    "line": line_no,
                }
            )
            i += 1
            continue

        ordered = LIST_ORDERED.match(stripped)
        if ordered:
            _append(
                {
                    "kind": "list",
                    "level": None,
                    "text": _clean_inline(ordered.group(2).strip()),
                    "raw": line,
                    "line": line_no,
                }
            )
            i += 1
            continue

        if stripped.startswith(">"):
            _append(
                {
                    "kind": "quote",
                    "level": None,
                    "text": _clean_inline(stripped.lstrip(">").strip()),
                    "raw": line,
                    "line": line_no,
                }
            )
            i += 1
            continue

        _append(
            {
                "kind": "paragraph",
                "level": None,
                "text": _clean_inline(stripped),
                "raw": line,
                "line": line_no,
            }
        )
        i += 1

    return blocks


def docx_heading_level(style_name: str) -> int | None:
    """把 Word 的样式名换算成**与 Markdown 同构**的标题级别。

    为什么必须换算
    --------------
    `build_docx.py` 写出的层级是刻意平移过的：`#` → Title(0)、`##` → Heading 1 …
    这样 Word 的导航窗格与目录域才正常。若这里直接拿 Heading 的序号当级别，
    同一份稿子在 `draft.md` 上量出 `[1,2,3]`、在 `output.docx` 上量出 `[0,1,2]`，
    于是 `sections_of()` 按 1/2 级切节时，两边切出来的"节"完全不同 —— 直接后果
    是同一篇稿子"写作途中 PASS、构建后 WARN"（h3 在 docx 里变成了一节）。

    所以这里反平移回来：Title → 1，Heading N → N+1。判据语义在两侧必须一致，
    否则质检门的结论没有意义。
    """
    name = (style_name or "").strip()
    if name.lower() in ("title", "标题"):
        return 1
    match = re.match(r"^(?:Heading|标题)\s*(\d+)$", name, re.IGNORECASE)
    if match:
        return int(match.group(1)) + 1
    return None


def _table_block(table, line: int) -> dict | None:
    """把一张表压成一个块（单元格文本按行列顺序拼接）。"""
    cells: list[str] = []
    for row in table.rows:
        for cell in row.cells:
            value = cell.text.strip()
            if value != "":
                cells.append(value)
    if not cells:
        return None
    return {
        "kind": "table",
        "level": None,
        "text": " | ".join(cells),
        "raw": "",
        "line": line,
    }


def blocks_from_docx(path: str | Path) -> list[dict]:
    """解析 docx 成块序列（供最终质检用）。

    必须**按正文出现顺序**遍历段落与表格
    ------------------------------------
    早期版本先收集全部段落、再把全部表格追加到末尾，于是两张分别位于第二节
    前后的表，在块序列里都排到最后。审阅界面按 `line` 定位质检发现时会指错
    位置，`sections_of()` 也会把表塞进错误的章节（方法章的表格数字会被当成
    结果章的内容）。所以这里用底层的 `document.element.body` 顺序遍历。
    """
    from docx import Document
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    document = Document(str(path))
    blocks: list[dict] = []
    position = 0

    for child in document.element.body.iterchildren():
        tag = child.tag.split("}")[-1]
        if tag == "p":
            position += 1
            paragraph = Paragraph(child, document)
            text = paragraph.text.strip()
            if text == "":
                continue
            level = docx_heading_level(paragraph.style.name if paragraph.style is not None else "")
            blocks.append(
                {
                    "kind": "heading" if level is not None else "paragraph",
                    "level": level,
                    "text": text,
                    "raw": text,
                    "line": position,
                }
            )
        elif tag == "tbl":
            position += 1
            block = _table_block(Table(child, document), position)
            if block is not None:
                blocks.append(block)

    return blocks


def source_text(path: str | Path) -> str:
    """读源文件原文。"""
    return Path(path).read_text(encoding="utf-8-sig")


def write_back(path: str | Path, original: str, replacements: list[dict]) -> dict:
    """把若干块级替换写回 draft.md。

    `replacements` 每项 `{line, kind, before, after}`：
    - 只替换**该行**（多行块用 `before` 全文匹配）；
    - 替换前校验 `before` 仍在文件里，否则拒绝（并发编辑保护）。

    刻意只做「整块替换」而不做行内定位：行内定位需要精确的字节偏移，一旦用户
    在浏览器里同时改了别的段落就会错位。整块匹配最稳。
    """
    target = Path(path)
    applied = []
    rejected = []

    for item in replacements:
        before = item.get("before")
        after = item.get("after")
        if not isinstance(before, str) or not isinstance(after, str):
            rejected.append({"line": item.get("line"), "reason": "invalid-payload"})
            continue
        if before.strip() == "":
            rejected.append({"line": item.get("line"), "reason": "empty-before"})
            continue
        if before not in original:
            rejected.append({"line": item.get("line"), "reason": "not-found"})
            continue
        count = original.count(before)
        if count > 1:
            rejected.append({"line": item.get("line"), "reason": f"ambiguous({count})"})
            continue
        original = original.replace(before, after, 1)
        applied.append({"line": item.get("line")})

    if applied:
        tmp = target.with_suffix(target.suffix + ".tmp")
        tmp.write_text(original, encoding="utf-8")
        import os

        os.replace(tmp, target)

    return {"ok": len(applied) > 0 or len(replacements) == 0, "applied": applied, "rejected": rejected}

#!/usr/bin/env python3
"""Word Master — 样式系统：把 Word 的全套样式能力做成数据驱动的配置层。

为什么要有这一层
----------------
`build_docx.py` 原来只认 `bodyFont / latinFont / bodySizePt / lineSpacing /
firstIndent / margin` 六项，其余一切写死在代码里。于是用户"想换个表头底色"
"标题想要字号层次""正文想要固定行距 20 磅"这类需求，改偏好没用、改脚本才行。

这里把 Word 的样式能力拆成**四类可配置对象**，全部走偏好库：

    字体      fonts        —— 每个角色（正文/标题/西文/代码/公式）指定中西文字体
    段落格式  paragraphs   —— 每个角色（正文/标题各级/列表/引用/题注）的缩进、行距、间距、对齐
    表格      tables       —— 三线表线宽、表头底色、单元格边距、数字对齐
    文字样式组 textStyles  —— 粗体/斜体/行内代码/强调/脚注引用等 run 级样式

设计约束
--------
1. **只输出 CSS 式的扁平字段**，不透传 OOXML。用户填 `"tableHeaderFill": "F2F2F2"`，
   而不是拼 `w:shd` 元素。
2. **缺省即内置默认**，且默认值等于改造前的观感 —— 老项目重构建不会突然变样。
3. **每个字段都要真的被用到**。声明了却不读的配置项比没有更糟（本项目的
   `maxBannedHits` 就是这么坏掉的），所以 `verify.mjs` 会比对字段与使用点。

用法
----
    from wm_styles import resolve_styles, apply_styles_to_document
    styles = resolve_styles(preferences, spec)
"""

from __future__ import annotations

import re
from typing import Any

# ── 字体 ──────────────────────────────────────────────────────────────────

#: 字体角色。每个角色可以分别指定中文（eastAsia）与西文（ascii/hAnsi）字体。
FONT_ROLES: dict[str, str] = {
    "body": "正文",
    "heading": "标题",
    "title": "文档主标题",
    "caption": "图表题注",
    "code": "行内代码 / 等宽",
    "tableHeader": "表头",
    "tableBody": "表格正文",
    "footer": "页脚",
}

DEFAULT_FONTS: dict[str, Any] = {
    "body": {"eastAsia": "宋体", "latin": "Times New Roman"},
    "heading": {"eastAsia": "黑体", "latin": "Times New Roman"},
    "title": {"eastAsia": "黑体", "latin": "Times New Roman"},
    "caption": {"eastAsia": "宋体", "latin": "Times New Roman"},
    "code": {"eastAsia": "宋体", "latin": "Consolas"},
    "tableHeader": {"eastAsia": "宋体", "latin": "Times New Roman"},
    "tableBody": {"eastAsia": "宋体", "latin": "Times New Roman"},
    "footer": {"eastAsia": "宋体", "latin": "Times New Roman"},
}

# ── 段落格式 ──────────────────────────────────────────────────────────────

#: 段落角色。`sizeDelta` 相对正文基准字号，方便"整体放大一号"这种需求。
DEFAULT_PARAGRAPHS: dict[str, Any] = {
    "body": {
        "sizeDelta": 0,
        "lineSpacing": 1.5,
        "lineSpacingRule": "multiple",  # multiple | exactly | atLeast | single
        "spaceBeforePt": 0,
        "spaceAfterPt": 0,
        "firstLineIndentChars": 2,
        "leftIndentPt": 0,
        "rightIndentPt": 0,
        "alignment": "justify",  # left | center | right | justify
        "keepWithNext": False,
        "pageBreakBefore": False,
    },
    "title": {
        "sizeDelta": 8,
        "lineSpacing": 1.5,
        "lineSpacingRule": "multiple",
        "spaceBeforePt": 0,
        "spaceAfterPt": 12,
        "firstLineIndentChars": 0,
        "alignment": "center",
        "keepWithNext": True,
    },
    "heading1": {
        "sizeDelta": 4,
        "lineSpacing": 1.5,
        "spaceBeforePt": 12,
        "spaceAfterPt": 6,
        "firstLineIndentChars": 0,
        "alignment": "left",
        "keepWithNext": True,
        "bold": True,
    },
    "heading2": {
        "sizeDelta": 2,
        "lineSpacing": 1.5,
        "spaceBeforePt": 10,
        "spaceAfterPt": 4,
        "firstLineIndentChars": 0,
        "alignment": "left",
        "keepWithNext": True,
        "bold": True,
    },
    "heading3": {
        "sizeDelta": 0,
        "lineSpacing": 1.5,
        "spaceBeforePt": 8,
        "spaceAfterPt": 3,
        "firstLineIndentChars": 0,
        "alignment": "left",
        "keepWithNext": True,
        "bold": True,
    },
    "list": {
        "sizeDelta": 0,
        "lineSpacing": 1.5,
        "spaceBeforePt": 0,
        "spaceAfterPt": 0,
        "firstLineIndentChars": 0,
        "leftIndentPt": 24,
        "hangingIndentPt": 16,
        "alignment": "justify",
    },
    "quote": {
        "sizeDelta": 0,
        "lineSpacing": 1.5,
        "spaceBeforePt": 4,
        "spaceAfterPt": 4,
        "leftIndentPt": 24,
        "alignment": "justify",
    },
    "caption": {
        "sizeDelta": -1,
        "lineSpacing": 1.25,
        "spaceBeforePt": 3,
        "spaceAfterPt": 3,
        "alignment": "center",
    },
    "math": {
        "sizeDelta": 0,
        "lineSpacing": 1.0,
        "lineSpacingRule": "single",
        "spaceBeforePt": 4,
        "spaceAfterPt": 4,
        "alignment": "center",
    },
    "tableCell": {
        "sizeDelta": -1,
        "lineSpacing": 1.15,
        "spaceBeforePt": 0,
        "spaceAfterPt": 0,
        "alignment": "center",
    },
    "footer": {
        "sizeDelta": -2,
        "lineSpacing": 1.0,
        "lineSpacingRule": "single",
        "alignment": "center",
    },
}

# ── 表格 ──────────────────────────────────────────────────────────────────

DEFAULT_TABLES: dict[str, Any] = {
    "style": "threeLine",  # threeLine | grid | plain
    "outerBorderSz": 12,  # 1/8 pt 单位（12 = 1.5pt）
    "headerBorderSz": 8,
    "innerBorderSz": 0,
    "headerFill": "",  # 空 = 无底色；填 "F2F2F2" 这类十六进制
    "headerBold": True,
    "cellPaddingPt": 2.0,
    "numericAlign": "center",  # 纯数字单元格的对齐：center | left | right
    "autoFit": True,
    "repeatHeaderRow": True,
}

# ── 文字样式组（run 级） ──────────────────────────────────────────────────

DEFAULT_TEXT_STYLES: dict[str, Any] = {
    "bold": {"bold": True},
    "italic": {"italic": True},
    "inlineCode": {
        "font": "code",
        "sizeDelta": -1,
        "fill": "F2F2F2",
        "preserveSpace": True,
    },
    "emphasis": {"italic": True, "bold": False},
    "footnoteRef": {"superscript": True},
    "hyperlink": {"color": "0563C1", "underline": True},
    "highlight": {"fill": "FFFF00"},
}

# ── 文档整体 ──────────────────────────────────────────────────────────────

DEFAULT_DOCUMENT: dict[str, Any] = {
    "pageWidthCm": 21.0,
    "pageHeightCm": 29.7,
    "marginCm": {"top": 2.54, "bottom": 2.54, "left": 3.17, "right": 3.17},
    "headerDistanceCm": 1.5,
    "footerDistanceCm": 1.75,
    "gutterCm": 0,
    "columns": 1,
    "evenOddHeaders": False,
    "pageNumbers": True,
    "pageNumberFormat": "第 {page} 页 / 共 {pages} 页",
    "tocEnabled": True,
    "tocDepth": 3,
}


# ── 解析 ──────────────────────────────────────────────────────────────────


def _merge(base: dict, patch: Any) -> dict:
    """深合并；`None` 表示显式关闭（保留 None，由使用方判断）。"""
    if not isinstance(patch, dict):
        return base
    out = dict(base)
    for key, value in patch.items():
        if isinstance(value, dict) and isinstance(out.get(key), dict):
            out[key] = _merge(out[key], value)
        else:
            out[key] = value
    return out


def _linespacing_rule(value: Any) -> str:
    """归一化行距规则名。"""
    text = str(value or "multiple").strip().lower()
    if text in ("single", "1", "exact-single"):
        return "single"
    if text in ("exactly", "fixed", "exact"):
        return "exactly"
    if text in ("atleast", "at-least", "minimum"):
        return "atLeast"
    return "multiple"


def resolve_styles(preferences: dict, spec: dict | None = None) -> dict:
    """把偏好与规格快照合并成一份完整的样式配置。

    优先级：**规格快照 > 偏好 > 内置默认**。
    规格里 `formattingSnapshot` 是冻结时的版式，用于让老项目不受后续偏好变更影响；
    新建项目时它由 `spec.freeze` 从偏好生成。

    兼容旧键：偏好里原有的 `bodyFont / latinFont / bodySizePt / lineSpacing /
    firstLineIndentChars / marginCm` 会被映射进新结构，所以老用户的
    `preferences.json` 不用改也能继续工作。
    """
    prefs = preferences if isinstance(preferences, dict) else {}
    spec = spec if isinstance(spec, dict) else {}

    base_size = 12.0
    legacy = prefs.get("formatting") if isinstance(prefs.get("formatting"), dict) else {}
    if isinstance(legacy.get("bodySizePt"), (int, float)):
        base_size = float(legacy["bodySizePt"])

    fonts = _merge(DEFAULT_FONTS, prefs.get("fonts"))
    # 旧键兼容：bodyFont/latinFont 是单字体时代的写法
    if isinstance(legacy.get("bodyFont"), str) and legacy["bodyFont"] != "":
        fonts["body"] = {**fonts["body"], "eastAsia": legacy["bodyFont"]}
    if isinstance(legacy.get("latinFont"), str) and legacy["latinFont"] != "":
        fonts["body"] = {**fonts["body"], "latin": legacy["latinFont"]}

    # 段落层的偏好键名同时接受 `paragraphs`（与样式对象同名，推荐）和
    # `paragraphFormat`（早期草稿用的名字）。两者都给时合并，后者优先。
    paragraph_patch = {}
    for key in ("paragraphFormat", "paragraphs"):
        value = prefs.get(key)
        if isinstance(value, dict):
            paragraph_patch = _merge(paragraph_patch, value)
    paragraphs = _merge(DEFAULT_PARAGRAPHS, paragraph_patch)
    if isinstance(legacy.get("lineSpacing"), (int, float)):
        paragraphs["body"] = {**paragraphs["body"], "lineSpacing": float(legacy["lineSpacing"])}
    if isinstance(legacy.get("firstLineIndentChars"), (int, float)):
        paragraphs["body"] = {**paragraphs["body"], "firstLineIndentChars": legacy["firstLineIndentChars"]}
    # `paragraphs.body` 是新的完整写法，优先于旧键。
    # 旧键（formatting.lineSpacing）只是单值快捷方式，用户改用 paragraphs.body
    # 之后旧的单值不该再抢话 —— 否则"我明明设了固定行距 20 磅"会看起来没生效。
    explicit_body = paragraph_patch.get("body")
    if isinstance(explicit_body, dict):
        paragraphs["body"] = {**paragraphs["body"], **explicit_body}

    tables = _merge(DEFAULT_TABLES, prefs.get("tables"))
    text_styles = _merge(DEFAULT_TEXT_STYLES, prefs.get("textStyles"))
    document = _merge(DEFAULT_DOCUMENT, prefs.get("document"))
    if isinstance(legacy.get("marginCm"), dict):
        document["marginCm"] = {**document["marginCm"], **legacy["marginCm"]}

    # 规格快照优先（模板 > 偏好 > 默认 的实现点）
    #
    # 但 `formattingSnapshot` 是**旧的扁平六键视图**，里面只有 bodyFont /
    # bodySizePt / lineSpacing 等总括值。若用户已经用新的 `paragraphs.body`
    # 显式指定了行距，旧视图里的单值就不该再抢话 —— 否则冻结后改样式会
    # "看起来完全没生效"（踩过：设了固定行距 20 磅，出来还是 1.5 倍）。
    snapshot = spec.get("formattingSnapshot")
    snapshot = snapshot if isinstance(snapshot, dict) else {}
    explicit_body = paragraph_patch.get("body") if isinstance(paragraph_patch.get("body"), dict) else {}
    if isinstance(snapshot.get("bodySizePt"), (int, float)):
        base_size = float(snapshot["bodySizePt"])
    if isinstance(snapshot.get("bodyFont"), str) and snapshot["bodyFont"] != "":
        fonts["body"] = {**fonts["body"], "eastAsia": snapshot["bodyFont"]}
    if isinstance(snapshot.get("latinFont"), str) and snapshot["latinFont"] != "":
        fonts["body"] = {**fonts["body"], "latin": snapshot["latinFont"]}
    if "lineSpacing" not in explicit_body and isinstance(snapshot.get("lineSpacing"), (int, float)):
        paragraphs["body"] = {**paragraphs["body"], "lineSpacing": float(snapshot["lineSpacing"])}
    if "firstLineIndentChars" not in explicit_body and isinstance(snapshot.get("firstLineIndentChars"), (int, float)):
        paragraphs["body"] = {**paragraphs["body"], "firstLineIndentChars": snapshot["firstLineIndentChars"]}
    if isinstance(snapshot.get("marginCm"), dict):
        document["marginCm"] = {**document["marginCm"], **snapshot["marginCm"]}

    for key, section in paragraphs.items():
        if isinstance(section, dict):
            section["lineSpacingRule"] = _linespacing_rule(section.get("lineSpacingRule"))

    # 完整样式快照优先于上面算出来的值。
    # `spec.freeze` 会写 `styleSnapshot`（fonts/paragraphs/tables/textStyles/document），
    # 它代表"冻结那一刻的版式决定"。没有这一层，冻结后再调 word_style 会看起来
    # 完全没反应 —— 用户会以为是 bug。
    style_snapshot = spec.get("styleSnapshot")
    if isinstance(style_snapshot, dict):
        for layer_key, target in (
            ("fonts", fonts),
            ("paragraphs", paragraphs),
            ("tables", tables),
            ("textStyles", text_styles),
            ("document", document),
        ):
            snapshot_layer = style_snapshot.get(layer_key)
            if isinstance(snapshot_layer, dict):
                merged = _merge(target, snapshot_layer)
                if layer_key == "fonts":
                    fonts = merged
                elif layer_key == "paragraphs":
                    paragraphs = merged
                elif layer_key == "tables":
                    tables = merged
                elif layer_key == "textStyles":
                    text_styles = merged
                else:
                    document = merged
        snapshot_base = style_snapshot.get("baseSizePt")
        if isinstance(snapshot_base, (int, float)):
            base_size = float(snapshot_base)

    return {
        "baseSizePt": base_size,
        "fonts": fonts,
        "paragraphs": paragraphs,
        "tables": tables,
        "textStyles": text_styles,
        "document": document,
    }


def role_size(styles: dict, role: str) -> float:
    """某个段落角色的字号（正文基准 + sizeDelta）。"""
    section = styles["paragraphs"].get(role) or {}
    delta = section.get("sizeDelta")
    delta = float(delta) if isinstance(delta, (int, float)) else 0.0
    return max(styles["baseSizePt"] + delta, 5.0)


def role_font(styles: dict, role: str) -> tuple[str, str]:
    """某个角色的 (西文字体, 中文字体)。

    配置里写中文名（「宋体」）也可以 —— Word 认中文名，`fonts.py` 的中英映射只
    用于**检测**是否安装，不用于写入 OOXML。所以这里原样返回，不做翻译。
    """
    font = styles["fonts"].get(role) or styles["fonts"].get("body") or DEFAULT_FONTS["body"]
    latin = font.get("latin") or "Times New Roman"
    east = font.get("eastAsia") or "宋体"
    return str(latin), str(east)


def declared_families(styles: dict) -> list[str]:
    """样式里声明的全部字体族（用于构建前检查本机是否装齐）。

    去重且保持出现顺序，方便报告"缺哪几个"。
    """
    seen: list[str] = []
    for role in styles["fonts"].values():
        if not isinstance(role, dict):
            continue
        for value in (role.get("eastAsia"), role.get("latin")):
            if isinstance(value, str) and value.strip() != "" and value not in seen:
                seen.append(value.strip())
    for spec in styles["textStyles"].values():
        if isinstance(spec, dict):
            # 文字样式组只引用字体角色名，不直接写族名
            continue
    return seen


def hex_to_rgb(value: Any) -> tuple[int, int, int] | None:
    """把 "F2F2F2" / "#F2F2F2" 解析成 RGB 三元组；空值返回 None。"""
    if not isinstance(value, str):
        return None
    text = value.strip().lstrip("#")
    if not re.fullmatch(r"[0-9a-fA-F]{6}", text):
        return None
    return int(text[0:2], 16), int(text[2:4], 16), int(text[4:6], 16)


def legacy_view(styles: dict) -> dict:
    """生成与旧版 `formatting_of()` 同构的扁平视图。

    为什么要这层兼容
    ----------------
    `build_docx.py` 里有几十处 `cfg["latinFont"]` 这类旧式取值。一次性全改风险
    高、收益低；保留一个从新样式映射出来的扁平视图，可以让老代码继续跑，同时
    新代码按需读 `styles` 里更细的字段。等旧取值点陆续迁完，这个函数可以删。
    """
    body_latin, body_east = role_font(styles, "body")
    body_para = styles["paragraphs"].get("body") or {}
    margins = styles["document"].get("marginCm") or {}
    return {
        "bodyFont": body_east,
        "latinFont": body_latin,
        "bodySizePt": styles["baseSizePt"],
        "lineSpacing": float(body_para.get("lineSpacing") or 1.5),
        "firstLineIndentChars": body_para.get("firstLineIndentChars", 2),
        "marginCm": dict(margins),
    }

#!/usr/bin/env python3
"""Word Master — 标注式 HTML 审阅界面（后端）。

与 ppt-master `confirm_ui` 的关系
--------------------------------
结构完全对齐：Flask 本地服务 + `static/` 静态资源 + `result.json` 交接文件 +
文件锁防重复启动 + 空闲看护 + `/api/shutdown`。视觉语言也沿用同一套色板与布局。

差别在**业务形态**：ppt-master 是「选参数」，一次提交就结束；Word 的审阅需要
逐条处理问题并反复改稿，所以多了三个东西：

1. **双向定位**：发现带行号 → 点它跳到正文对应块并高亮。
2. **回写**：正文块可编辑，保存时整块替换写回 `draft.md`。
3. **意见通道**：段落级 💬 与整篇级文本框，全部写进 `review-notes.json`。
   这是给 AI 的指令，不是给自己看的便签 —— 所以带原文引用，防止改稿后错位。

三个硬约束
----------
1. **只改 draft.md，不改 docx**。docx 由构建脚本生成，手改会破坏三线表与样式继承。
2. **整块替换而非行内定位**。行内字节偏移一旦用户在别处同时编辑就错位；整块
   匹配最稳，不匹配时拒绝写入而不是写坏。
3. **服务器必须能自己退出**。占着端口的僵尸进程比没有界面更糟。

用法
----
    python review_server.py <project> --port 5070 --timeout 1800
    python review_server.py <project> --daemon      # 后台起并打印 URL
"""

from __future__ import annotations

import argparse
import json
import os
import re
import socket
import subprocess
import sys
import threading
import time
import webbrowser
from datetime import datetime, timezone
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from wm_common import (  # noqa: E402
    deep_merge,
    force_utf8_stdio,
    load_preferences,
    preferences_path,
    read_json,
    write_json,
)
import wm_checks  # noqa: E402
import draft_model  # noqa: E402

# 段落级样式指令的识别规则与构建侧共用同一个定义 —— 两边各写一份必然会漂移，
# 界面认得出、构建认不出，用户就会遇到"改了没生效"。
from build_docx import STYLE_DIRECTIVE  # noqa: E402

DEFAULT_PORT = 5070
LOCK_NAME = ".review-lock.json"
RESULT_NAME = "review-result.json"
NOTES_NAME = "review-notes.json"
UI_DIR = Path(__file__).resolve().parent / "review_ui"
CATALOGS_NAME = "catalogs.json"


def normalize_for_match(text: str) -> str:
    """把 Markdown / PDF 文本归一化成"读者看到的字"，用于跨源文本匹配。

    PDF 里没有 `**`、`$`、反引号、`![...]()` 这些标记，直接用草稿原文去 PDF
    里找必然失败。两侧都走同一个归一化，才能比得起来。

    做的变换（按顺序）：
    1. 图片语法 `![alt](src)` → 只留 alt（PDF 里图的位置没有文字）
    2. 行内公式 `$...$` → 去掉（PDF 里渲染成符号，文字提取常丢字）
    3. 块级公式 `$$...$$` → 去掉
    4. 粗体/斜体/行内代码标记 → 去符号留内容
    5. 标题的 `#` → 去掉
    6. 列表标记 `- ` / `1. ` → 去掉
    7. 脚注引用 `[^x]` → 去掉
    8. 全部空白 → 去掉
    """
    text = re.sub(r"!\[([^\]]*)\]\([^)]*\)", r"\1", text)
    text = re.sub(r"\$\$.*?\$\$", "", text, flags=re.DOTALL)
    text = re.sub(r"\$[^$]*\$", "", text)
    text = re.sub(r"\*\*(.+?)\*\*", r"\1", text)
    text = re.sub(r"(?<!\*)\*(?!\*)(.+?)(?<!\*)\*(?!\*)", r"\1", text)
    text = re.sub(r"`(.+?)`", r"\1", text)
    text = re.sub(r"^\s{0,3}#{1,6}\s*", "", text)
    text = re.sub(r"^\s*[-*]\s+", "", text)
    text = re.sub(r"^\s*\d+[.)]\s+", "", text)
    text = re.sub(r"\[\^[^\]]+\]", "", text)
    return re.sub(r"\s+", "", text)


def paragraph_role_of(block: dict, is_doc_title: bool = False) -> str:
    """把块映射到它使用的段落样式角色。

    这个映射必须与 `build_docx.py` 渲染时的选择**完全一致**，否则界面显示的
    "这一段会用某样式"就是假的。构建侧的规则是：
    - **第一个** 1 级标题 → `title`（文档主标题，居中、字号更大）
    - 其余 1/2/3 级标题 → `heading1/2/3`
    - 列表项 → `list`，引用 → `quote`，表格 → `tableCell`，公式 → `math`
    - 普通段落 → `body`

    注意"第一个 1 级标题"这条：块序列里的 heading 没有"是不是文档主标题"的
    信息，必须由调用方按出现顺序判定。早期只看 level，结果文档大标题被显示成
    heading1（黑体 16pt），与实际渲染的 title（黑体 20pt、居中）差了一整档。
    """
    kind = block.get("kind")
    if kind == "heading":
        level = block.get("level") or 1
        if level == 0 or (is_doc_title and level == 1):
            return "title"
        return f"heading{min(level, 3)}"
    if kind == "list":
        return "list"
    if kind == "quote":
        return "quote"
    if kind == "table":
        return "tableCell"
    if kind == "math":
        return "math"
    return "body"


def describe_role(styles: dict, role: str, override: dict | None = None) -> dict:
    """把某个段落角色的最终样式压成一句可读描述 + 结构化字段。

    界面要同时做两件事：给人看（"黑体 16pt / 1.5 倍行距 / 居中"），以及
    选中后填充编辑控件（需要结构化的值）。所以两样都给。

    `override` 是该段自己的段落级覆盖（来自 `<!-- style: ... -->`）。有覆盖时
    描述里要能看出来 —— 否则用户改了某一段、界面仍显示角色默认值，会以为
    没生效。
    """
    from wm_styles import role_font, role_size

    section = dict(styles["paragraphs"].get(role) or styles["paragraphs"]["body"])
    over = override if isinstance(override, dict) else {}
    for key in ("alignment", "lineSpacing", "lineSpacingRule", "firstLineIndentChars",
                "leftIndentPt", "rightIndentPt", "hangingIndentPt",
                "spaceBeforePt", "spaceAfterPt", "bold", "keepWithNext", "pageBreakBefore"):
        if key in over:
            section[key] = over[key]

    latin, east = role_font(styles, "heading" if role.startswith("heading") else
                            ("title" if role == "title" else ("caption" if role == "caption" else
                             ("code" if role == "code" else "body"))))
    # 字号：override 的绝对值优先，其次 sizeDelta 偏移
    if isinstance(over.get("fontSizePt"), (int, float)):
        size = float(over["fontSizePt"])
    elif isinstance(over.get("sizeDelta"), (int, float)):
        size = max(styles["baseSizePt"] + float(over["sizeDelta"]), 5.0)
    else:
        size = role_size(styles, role)

    rule = section.get("lineSpacingRule") or "multiple"
    spacing = section.get("lineSpacing")
    if rule == "single":
        spacing_text = "单倍行距"
    elif rule in ("exactly", "atLeast") and isinstance(spacing, (int, float)):
        spacing_text = f"{'固定' if rule == 'exactly' else '最小'} {spacing} 磅"
    elif isinstance(spacing, (int, float)):
        spacing_text = f"{spacing} 倍行距"
    else:
        spacing_text = "—"

    align_map = {"left": "左对齐", "center": "居中", "right": "右对齐", "justify": "两端对齐"}
    indent = section.get("firstLineIndentChars")
    bits = [f"{east} {size:g}pt"]
    if east != latin:
        bits.append(f"西文 {latin}")
    bits.append(spacing_text)
    bits.append(align_map.get(str(section.get("alignment") or "justify"), "两端对齐"))
    if isinstance(indent, (int, float)) and indent:
        bits.append(f"首行缩进 {indent:g} 字")
    left_indent = section.get("leftIndentPt")
    if isinstance(left_indent, (int, float)) and left_indent:
        bits.append(f"左缩进 {left_indent:g}磅")
    if section.get("bold") is True:
        bits.append("加粗")
    if section.get("pageBreakBefore") is True:
        bits.append("段前分页")

    return {
        "summary": " · ".join(bits),
        "font": {"eastAsia": east, "latin": latin},
        "sizePt": size,
        "lineSpacing": spacing,
        "lineSpacingRule": rule,
        "alignment": section.get("alignment") or "justify",
        "firstLineIndentChars": indent,
        "leftIndentPt": left_indent,
        "rightIndentPt": section.get("rightIndentPt"),
        "hangingIndentPt": section.get("hangingIndentPt"),
        "spaceBeforePt": section.get("spaceBeforePt"),
        "spaceAfterPt": section.get("spaceAfterPt"),
        "bold": section.get("bold") is True,
        "keepWithNext": section.get("keepWithNext") is True,
        "pageBreakBefore": section.get("pageBreakBefore") is True,
        "hasOverride": bool(over),
    }


def load_catalogs(profiles: list[str] | None = None) -> dict:
    """读结构化选项清单，并按需合并学科 profile。

    为什么把学科专属项挪进 profile
    ------------------------------
    早期把"移到方法章""补文献引用"这类**论文专用**操作直接放进主清单，于是
    写公文、说明书、合同的用户也会看到这些按钮 —— 点了没意义，还让人以为
    这个工具只服务学术写作。通用清单必须对任何文类都成立。

    学科/文类专属的快捷项放在 `profiles` 里，默认不加载；用户或预设启用时
    （`word_review` 传 profiles，或项目 spec 里写 `catalogsProfiles`）才追加。
    """
    payload = read_json(UI_DIR / CATALOGS_NAME, default=None)
    if not isinstance(payload, dict):
        return {}

    catalog = {
        "verdicts": list(payload.get("verdicts") or []),
        "global_intents": list(payload.get("global_intents") or []),
        "severities": list(payload.get("severities") or []),
    }

    wanted = [p for p in (profiles or []) if isinstance(p, str) and p.strip()]
    available = payload.get("profiles") if isinstance(payload.get("profiles"), dict) else {}
    applied: list[str] = []
    for name in wanted:
        profile = available.get(name)
        if not isinstance(profile, dict):
            continue
        applied.append(name)
        existing = {item.get("id") for item in catalog["verdicts"]}
        for item in profile.get("verdicts") or []:
            if isinstance(item, dict) and item.get("id") not in existing:
                catalog["verdicts"].append(item)
                existing.add(item.get("id"))
        existing_g = {item.get("id") for item in catalog["global_intents"]}
        for item in profile.get("global_intents") or []:
            if isinstance(item, dict) and item.get("id") not in existing_g:
                catalog["global_intents"].append(item)
                existing_g.add(item.get("id"))

    catalog["appliedProfiles"] = applied
    catalog["availableProfiles"] = {
        key: value.get("label_zh") or key
        for key, value in available.items()
        if isinstance(value, dict) and not key.startswith("_")
    }
    return catalog


def derive_recommendations(issues: list[dict], catalogs: dict) -> dict:
    """按当前质检发现标出推荐的处理方式。

    这是把 ppt-master「AI 标注 recommended」的机制移植到审阅场景：不由模型现场
    生成推荐（那样每次要多一轮调用、且同一问题可能给不同答案），而是按发现类型
    做确定性映射 —— 同样的问题总是推荐同样的处理方式，用户能预期。
    """
    verdict_by_issue = {
        "fullwidth-brackets": "fix_language",
        "banned-defensive": "rewrite",
        "banned-delivery": "rewrite",
        "banned-meta": "rewrite",
        "banned-process": "rewrite",
        "section-opener": "fix_logic",
        "method-numbers": "move_to_method",
        "heading-jump": "fix_structure",
        "missing-title": "fix_language",
        "missing-sections": "fix_structure",
    }
    global_by_issue = {
        "section-opener": "strengthen_opener",
        "method-numbers": "fix_structure",
        "banned-meta": "unify_tone",
        "banned-delivery": "tighten",
        "missing-sections": "fix_structure",
    }

    verdict_counts: dict[str, int] = {}
    global_counts: dict[str, int] = {}
    for issue in issues:
        verdict = verdict_by_issue.get(issue.get("id"))
        if verdict:
            verdict_counts[verdict] = verdict_counts.get(verdict, 0) + 1
        intent = global_by_issue.get(issue.get("id"))
        if intent:
            global_counts[intent] = global_counts.get(intent, 0) + 1

    top_verdict = max(verdict_counts, key=verdict_counts.get) if verdict_counts else None
    top_global = max(global_counts, key=global_counts.get) if global_counts else None

    valid_verdicts = {v["id"] for v in catalogs.get("verdicts", []) if isinstance(v, dict) and "id" in v}
    valid_globals = {v["id"] for v in catalogs.get("global_intents", []) if isinstance(v, dict) and "id" in v}

    return {
        "verdict": top_verdict if top_verdict in valid_verdicts else None,
        "global": top_global if top_global in valid_globals else None,
    }


DONE_HTML = """<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<title>Word Master — 已提交</title>
<style>
  html,body{height:100%;margin:0;background:#1a1a2e;color:#e0e0e0;
    font-family:-apple-system,"Segoe UI","Microsoft YaHei",sans-serif;
    display:grid;place-items:center;}
  .card{background:#1e1e36;border:1px solid #2a2a4a;border-radius:14px;
    padding:40px 48px;text-align:center;max-width:480px;
    box-shadow:0 16px 50px rgba(0,0,0,.6);}
  .t{font-size:24px;font-weight:700;color:#3fb950;margin-bottom:14px;}
  .h{font-size:14px;line-height:1.7;color:#a8a8c0;}
  code{background:#12121f;padding:2px 7px;border-radius:4px;font-size:13px;color:#8fb0ff;}
</style>
</head>
<body>
  <div class="card">
    <div class="t">✓ 已提交</div>
    <div class="h">
      标注已写入 <code>review-notes.json</code>，正文改动已写回 <code>draft.md</code>。<br><br>
      现在回到对话里说「继续」，AI 会读这两份文件按你的决定改稿。
    </div>
  </div>
</body>
</html>
"""


def find_free_port(preferred: int, host: str = "127.0.0.1", span: int = 50) -> int:
    """从 preferred 起找一个能绑的端口。"""
    for port in range(preferred, preferred + span):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as probe:
            probe.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            try:
                probe.bind((host, port))
                return port
            except OSError:
                continue
    return preferred


def process_alive(pid: int) -> bool:
    """进程是否还活着。"""
    if pid <= 0:
        return False
    try:
        os.kill(pid, 0)
    except OSError:
        return False
    return True


def read_lock(path: Path) -> dict | None:
    """读锁文件。"""
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return None


def claim_lock(path: Path, port: int) -> bool:
    """占锁；已有活进程持锁则失败。"""
    existing = read_lock(path)
    if existing and process_alive(int(existing.get("pid", 0))):
        return False
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        json.dumps({"pid": os.getpid(), "port": port, "startedAt": time.time()}),
        encoding="utf-8",
    )
    return True


def release_lock(path: Path) -> None:
    """释放锁。"""
    try:
        path.unlink()
    except OSError:
        pass


def load_notes(project: Path) -> dict:
    """读决定文件；不存在时返回空结构。

    结构（与 ppt-master result.json 的精神一致：结构化字段，不是自由文本）：
        {
          "schemaVersion": 2,
          "decisions": [{"line", "quote", "verdicts": [id], "note"}],
          "globalIntents": [id],
          "globalNote": "..."
        }
    """
    payload = read_json(project / NOTES_NAME, default=None)
    if isinstance(payload, dict):
        return {
            "schemaVersion": 2,
            "decisions": payload.get("decisions") if isinstance(payload.get("decisions"), list) else [],
            "globalIntents": payload.get("globalIntents") if isinstance(payload.get("globalIntents"), list) else [],
            "globalNote": payload.get("globalNote") if isinstance(payload.get("globalNote"), str) else "",
        }
    return {"schemaVersion": 2, "decisions": [], "globalIntents": [], "globalNote": ""}


def save_notes(project: Path, payload: dict) -> None:
    """写意见文件。"""
    payload["updatedAt"] = time.strftime("%Y-%m-%dT%H:%M:%S")
    write_json(project / NOTES_NAME, payload)


def build_app(project: Path, state: dict):
    """构造 Flask 应用。"""
    from flask import Flask, jsonify, request, send_from_directory

    app = Flask(__name__, static_folder=None)

    def current_blocks():
        draft = project / "draft.md"
        if not draft.is_file():
            return []
        return draft_model.blocks_from_markdown(draft)

    def draft_mtime() -> float | None:
        """draft.md 的修改时间；文件不存在返回 None。

        这是前端检测"磁盘被改过"的唯一依据 —— 用 mtime 而不是内容哈希，因为
        轮询每 2 秒一次，哈希整个文件太贵；mtime 变化的粒度足够（用户/AI 的写
        操作都在秒级）。
        """
        draft = project / "draft.md"
        try:
            return draft.stat().st_mtime
        except OSError:
            return None

    def current_spec() -> dict:
        spec = read_json(project / "spec.json", default={})
        return spec if isinstance(spec, dict) else {}

    def current_styles() -> dict:
        """解析当前生效的完整样式（内置默认 ← 偏好 ← 规格快照）。"""
        from wm_styles import resolve_styles

        return resolve_styles(load_preferences(), current_spec())

    def load_capability() -> dict:
        """样式层可配项的能力说明（供前端做控件与提示）。"""
        return {
            "fontRoles": {
                "body": "正文",
                "heading": "章节标题",
                "title": "文档主标题",
                "caption": "图表题注",
                "code": "行内代码",
                "tableHeader": "表头",
                "tableBody": "表格正文",
                "footer": "页脚",
            },
            "paragraphRoles": {
                "body": "正文段落",
                "title": "文档主标题",
                "heading1": "一级标题",
                "heading2": "二级标题",
                "heading3": "三级标题",
                "list": "列表项",
                "quote": "引用块",
                "caption": "图表题注",
                "math": "块级公式",
                "tableCell": "表格单元格",
                "footer": "页脚",
            },
            "tableStyles": {"threeLine": "三线表", "grid": "全框线", "plain": "无线"},
            "lineSpacingRules": {
                "multiple": "倍数行距",
                "exactly": "固定值（磅）",
                "atLeast": "最小值（磅）",
                "single": "单倍",
            },
            "alignments": {"left": "左对齐", "center": "居中", "right": "右对齐", "justify": "两端对齐"},
        }

    def current_issues(blocks):
        preferences = load_preferences()
        spec = current_spec()
        gate_cfg = spec.get("gate") if isinstance(spec.get("gate"), dict) else {}
        return wm_checks.run_all(blocks, preferences=preferences, spec=spec, gate_cfg=gate_cfg)

    # ── 静态资源 ──────────────────────────────────────────────────────

    @app.route("/")
    def index():
        response = send_from_directory(str(UI_DIR), "index.html")
        response.headers["Cache-Control"] = "no-store"
        return response

    @app.route("/static/<path:name>")
    def static_file(name):
        response = send_from_directory(str(UI_DIR), name)
        response.headers["Cache-Control"] = "no-store"
        return response

    @app.route("/done")
    def done():
        """提交后的落地页（等价于 svg_editor 提交后关页面）。"""
        from flask import Response

        return Response(DONE_HTML, mimetype="text/html; charset=utf-8")

    # ── 查询 ──────────────────────────────────────────────────────────

    @app.route("/api/meta")
    def meta():
        spec = current_spec()
        return jsonify(
            {
                "title": spec.get("title"),
                "project": str(project),
                "genre": spec.get("genre"),
                "frozen": spec.get("frozen"),
            }
        )

    @app.route("/api/check")
    def check():
        blocks = current_blocks()
        result = current_issues(blocks)
        state["lastCheck"] = time.time()

        resolved = current_styles()
        payload_blocks = []
        seen_h1 = False
        for block in blocks:
            # 第一个 1 级标题是文档主标题，用 title 角色而不是 heading1
            is_doc_title = False
            if block["kind"] == "heading" and (block.get("level") or 1) == 1 and not seen_h1:
                is_doc_title = True
                seen_h1 = True
            elif block["kind"] == "heading" and (block.get("level") or 1) == 1:
                seen_h1 = True

            row = {
                "line": block["line"],
                "kind": block["kind"],
                "level": block.get("level"),
                "text": block["text"],
                "raw": block["raw"],
                "isDocTitle": is_doc_title,
            }
            # 段落级样式覆盖由 draft_model 直接挂在块上（它认识 `<!-- style: -->`
            # 指令并会跳过那行），这里不用再算行号偏移。
            own_override = block.get("styleOverride") if isinstance(block.get("styleOverride"), dict) else {}
            if own_override:
                row["styleOverride"] = own_override

            role = paragraph_role_of(block, is_doc_title)
            row["styleRole"] = role
            row["style"] = describe_role(resolved, role, own_override)
            payload_blocks.append(row)

        issues = result["p0"] + result["p1"]
        title = current_spec().get("title")
        # 缺标题可以一键补：把标题行插到文件最前面。
        for issue in issues:
            if issue["id"] == "missing-title" and isinstance(title, str) and title.strip() != "":
                issue["insertTitle"] = f"# {title.strip()}"

        return jsonify(
            {
                "ok": True,
                "blocks": payload_blocks,
                "issues": issues,
                "verdict": result["verdict"],
                "counts": result["counts"],
                "mtime": draft_mtime(),
            }
        )

    # ── 样式（查看与调整） ────────────────────────────────────────────────

    @app.route("/api/styles")
    def styles():
        """当前生效的完整样式（解析后的最终值，不是原始偏好）。

        审阅界面的「样式」面板据此渲染控件。返回的是**已合并**的结果
        （内置默认 ← 偏好 ← 规格快照），所以看到的就是构建时会用的值。

        同时带上**本机字体清单**：字体字段必须是可搜索的下拉选择，让用户从
        装了的字体里挑。纯文本框要人凭空记住族名，拼错一个字母就静默回退。
        """
        resolved = current_styles()
        try:
            from fonts import family_candidates

            font_catalog = family_candidates()
        except Exception as exc:  # noqa: BLE001 - 字体枚举失败不该让样式面板打不开
            font_catalog = {"ok": False, "fonts": [], "error": str(exc)[:160]}

        return jsonify(
            {
                "ok": True,
                "baseSizePt": resolved["baseSizePt"],
                "fonts": resolved["fonts"],
                "paragraphs": resolved["paragraphs"],
                "tables": resolved["tables"],
                "textStyles": resolved["textStyles"],
                "document": resolved["document"],
                "capability": load_capability(),
                "fontCatalog": font_catalog,
            }
        )

    @app.route("/api/styles/defaults")
    def style_defaults():
        """内置默认值，供前端显示"改过哪些项"。"""
        from wm_styles import (
            DEFAULT_DOCUMENT,
            DEFAULT_FONTS,
            DEFAULT_PARAGRAPHS,
            DEFAULT_TABLES,
            DEFAULT_TEXT_STYLES,
        )

        return jsonify(
            {
                "ok": True,
                "fonts": DEFAULT_FONTS,
                "paragraphs": DEFAULT_PARAGRAPHS,
                "tables": DEFAULT_TABLES,
                "textStyles": DEFAULT_TEXT_STYLES,
                "document": DEFAULT_DOCUMENT,
            }
        )

    @app.route("/api/styles/set", methods=["POST"])
    def styles_set():
        """改样式：写进偏好库，并同步当前项目的样式快照。

        为什么要同时改 spec
        -------------------
        `spec.styleSnapshot` 是 `freeze` 那一刻的版式快照，优先级高于偏好
        （设计意图：老项目不受后续偏好变更影响）。但用户在审阅台里改样式，
        期望是"这份文档就要变成这样" —— 只写偏好会发现**改了没生效**，
        因为快照还在压着。

        所以两条路一起走：
        - 写偏好：影响以后的新项目；
        - 写当前项目的 styleSnapshot：让正在改的这份文档立刻跟上。

        `scope=preferences`（默认）只写偏好 + 本项目；`scope=spec` 只写本项目。
        """
        payload = request.get_json(silent=True) or {}
        patch = payload.get("patch")
        scope = str(payload.get("scope") or "preferences")

        if not isinstance(patch, dict) or not patch:
            return jsonify({"ok": False, "error": "patch 必须是非空对象"}), 400

        # 只接受样式层白名单，避免任意键写进偏好库
        allowed = {"fonts", "paragraphs", "tables", "textStyles", "document", "formatting"}
        unknown = [k for k in patch if k not in allowed]
        if unknown:
            return jsonify({"ok": False, "error": f"不认识的样式层：{', '.join(unknown)}"}), 400

        from wm_styles import resolve_styles

        merged = load_preferences()
        if scope != "spec":
            merged = deep_merge(merged, patch)
            write_json(
                preferences_path(),
                {
                    "schemaVersion": 1,
                    "updatedAt": datetime.now(timezone.utc).isoformat(),
                    "values": merged,
                },
            )

        # 当前项目的样式快照同步
        spec = current_spec()
        spec_updated = False
        if isinstance(spec, dict) and spec:
            resolved = resolve_styles(merged, spec)
            # 把补丁直接叠到快照上：快照是"这份文档的最终值"，补丁就是最新决定
            snapshot = spec.get("styleSnapshot")
            snapshot = snapshot if isinstance(snapshot, dict) else {}
            for layer, value in patch.items():
                if layer == "formatting":
                    continue
                if isinstance(value, dict) and isinstance(snapshot.get(layer), dict):
                    snapshot[layer] = deep_merge(snapshot[layer], value)
                else:
                    snapshot[layer] = value
            # baseSizePt 若随 formatting.bodySizePt 变化，一并更新
            base = snapshot.get("baseSizePt")
            if not isinstance(base, (int, float)):
                snapshot["baseSizePt"] = resolved["baseSizePt"]
            spec["styleSnapshot"] = snapshot
            write_json(project / "spec.json", spec)
            spec_updated = True

        state["lastCheck"] = time.time()
        return jsonify(
            {
                "ok": True,
                "scope": scope,
                "specUpdated": spec_updated,
                "path": str(preferences_path()),
                "note": "已保存。重新构建（word_build）后生效。",
            }
        )

    @app.route("/api/styles/reset", methods=["POST"])
    def styles_reset():
        """把某一层恢复成内置默认（从偏好与本项目快照里都删掉）。"""
        payload = request.get_json(silent=True) or {}
        layer = str(payload.get("layer") or "")
        allowed = {"fonts", "paragraphs", "tables", "textStyles", "document", "formatting"}
        if layer not in allowed:
            return jsonify({"ok": False, "error": f"layer 必须是：{', '.join(sorted(allowed))}"}), 400

        current = load_preferences()
        current.pop(layer, None)
        write_json(
            preferences_path(),
            {
                "schemaVersion": 1,
                "updatedAt": datetime.now(timezone.utc).isoformat(),
                "values": current,
            },
        )

        # 快照里也要去掉，否则恢复默认在当前项目上不生效
        spec = current_spec()
        if isinstance(spec, dict) and isinstance(spec.get("styleSnapshot"), dict):
            spec["styleSnapshot"].pop(layer, None)
            write_json(project / "spec.json", spec)

        return jsonify({"ok": True, "layer": layer, "note": "已恢复该层的内置默认。"})

    @app.route("/api/pages")
    def pages():
        """渲染页清单 + **过期判定**。

        为什么必须报过期
        ----------------
        左下的排版预览来自**上一次构建产物**（output.pdf），中间是 draft.md 的
        实时文本。用户在界面里改字、或 AI 在外部改了稿，预览都不会自动跟着变 ——
        两边于是不一致，而界面此前完全不提示。

        这比"没有预览"更危险：用户以为看到的就是当前排版，据此判断"没问题"，
        而实际稿子已经变了。所以这里对比两个 mtime：
        - `draft.md` 修改时间
        - `output.pdf` 生成时间
        draft 更新 → `stale: true`，前端必须显式提示"预览是旧的"。
        """
        render_dir = project / "render"
        pages_dir = render_dir / "pages"
        shots = sorted(pages_dir.glob("*.png")) if pages_dir.is_dir() else []
        pdf = render_dir / "output.pdf"
        docx = project / "output.docx"
        draft = project / "draft.md"

        def mtime_of(path: Path) -> float | None:
            try:
                return path.stat().st_mtime
            except OSError:
                return None

        draft_mtime = mtime_of(draft)
        pdf_mtime = mtime_of(pdf)
        docx_mtime = mtime_of(docx)

        # 过期判据：草稿比渲染产物新（留 1 秒容差，避免同秒写入误判）
        stale = False
        stale_reason = ""
        if draft_mtime is not None and pdf_mtime is not None and draft_mtime > pdf_mtime + 1:
            stale = True
            stale_reason = "draft.md 在渲染之后被修改过"
        elif docx_mtime is not None and pdf_mtime is not None and docx_mtime > pdf_mtime + 1:
            stale = True
            stale_reason = "output.docx 在渲染之后被重新构建过"

        payload = {
            "ok": True,
            "availability": "ok" if shots else "no-render",
            "count": len(shots),
            "pdf": str(pdf) if pdf.is_file() else None,
            "draftMtime": draft_mtime,
            "pdfMtime": pdf_mtime,
            "docxMtime": docx_mtime,
            "stale": stale,
            "staleReason": stale_reason,
            "pages": [
                {
                    "index": index + 1,
                    "name": shot.name,
                    "url": f"/render/pages/{shot.name}",
                    "size": shot.stat().st_size,
                    "mtime": shot.stat().st_mtime,
                }
                for index, shot in enumerate(shots)
            ],
        }
        if stale:
            payload["hint"] = "预览是旧版。点「重建」把最新稿子重新构建并渲染。"
        elif not shots:
            payload["hint"] = "跑一次 word_render 就能在这里看到逐页排版预览。"
        return jsonify(payload)

    @app.route("/api/rebuild", methods=["POST"])
    def rebuild():
        """重建 + 渲染：把 draft.md 的最新内容反映到预览里。

        为什么要由界面触发
        ------------------
        预览过期时，用户唯一的办法是回到对话里让 AI 跑 `word_build` +
        `word_render`。这让"边改边看"变成一次跨进程往返。这里直接调那两个
        脚本，界面里一键完成。

        构建失败不抛异常，而是把错误原样带回给前端 —— 稿子写坏了（比如
        表格语法断裂）时，用户需要看到具体报错，而不是一个静默的 500。
        """
        import subprocess

        scripts = Path(__file__).resolve().parent
        python = sys.executable
        steps = []

        for script, args in (
            ("build_docx.py", ["--project", str(project)]),
            ("render.py", ["--project", str(project), "--dpi", "110"]),
        ):
            script_path = scripts / script
            if not script_path.is_file():
                return jsonify({"ok": False, "error": f"找不到 {script}", "steps": steps}), 500
            try:
                completed = subprocess.run(
                    [python, str(script_path), *args],
                    capture_output=True,
                    timeout=300,
                    env={
                        **os.environ,
                        "PYTHONIOENCODING": "utf-8",
                        "PYTHONDONTWRITEBYTECODE": "1",
                    },
                    check=False,
                )
            except (OSError, subprocess.TimeoutExpired) as exc:
                steps.append({"script": script, "ok": False, "error": str(exc)[:200]})
                return jsonify({"ok": False, "error": f"{script} 执行失败", "steps": steps}), 500

            stdout = (completed.stdout or b"").decode("utf-8", errors="replace")
            stderr = (completed.stderr or b"").decode("utf-8", errors="replace")
            steps.append(
                {
                    "script": script,
                    "ok": completed.returncode == 0,
                    "exitCode": completed.returncode,
                    "stdout": stdout[-2000:],
                    "stderr": stderr[-2000:],
                }
            )
            # build 失败时不必再跑 render
            if completed.returncode != 0:
                return jsonify(
                    {
                        "ok": False,
                        "error": f"{script} 失败（退出码 {completed.returncode}）",
                        "steps": steps,
                    }
                )

        state["lastCheck"] = time.time()
        return jsonify({"ok": True, "steps": steps, "note": "已重建并重新渲染。"})

    @app.route("/render/pages/<path:name>")
    def render_page(name: str):
        """服务渲染出的 PNG。

        只允许 `render/pages/` 下的 `.png`：路径穿越（`../`）会被
        `send_from_directory` 拒绝，扩展名再收一次口，避免把项目里其他文件
        意外暴露到本地 HTTP 上。
        """
        if not name.lower().endswith(".png"):
            return jsonify({"ok": False, "error": "只提供 PNG"}), 404
        pages_dir = project / "render" / "pages"
        if not pages_dir.is_dir():
            return jsonify({"ok": False, "error": "还没有渲染产物"}), 404
        return send_from_directory(str(pages_dir), name, max_age=0)

    @app.route("/api/toc")
    def toc():
        """目录内容与来源说明。

        为什么单独一个端点
        ------------------
        目录**不在 draft.md 里** —— 它是构建时按 1~3 级标题生成的域。所以：
        - 用户在正文里加了一节，目录要等重建才更新；
        - 目录条目的**顺序与措辞由标题决定**，想改目录就得改标题；
        - 想让某一节不进目录，只能把它的级别降到 4 级以上。

        界面要把这件事说明白，否则用户会去找"改目录"的按钮而找不到。这里
        返回实际会出现在目录里的条目（与构建时同一套过滤规则：跳过第一个
        1 级标题 = 文档主标题），以及每条对应的源码行号，方便点击跳转。
        """
        blocks = current_blocks()
        entries = []
        skip_first_h1 = True
        for block in blocks:
            if block["kind"] != "heading":
                continue
            level = block.get("level") or 1
            if level > 3:
                continue
            if level == 1 and skip_first_h1:
                skip_first_h1 = False
                continue
            entries.append(
                {
                    "level": level,
                    "text": block["text"],
                    "line": block["line"],
                    "inToc": True,
                }
            )

        spec = current_spec()
        doc_cfg = (spec.get("styleSnapshot") or {}).get("document") or {}
        toc_enabled = doc_cfg.get("tocEnabled", True) is not False
        toc_depth = doc_cfg.get("tocDepth", 3)

        return jsonify(
            {
                "ok": True,
                "enabled": toc_enabled,
                "depth": toc_depth,
                "count": len(entries),
                "entries": entries,
                "note": (
                    "目录由正文里的 1~3 级标题生成，不单独存储。"
                    "改标题即改目录；某节不想进目录，把它降为 4 级标题。"
                ),
                "hint": "目录在重新构建时才会更新到预览里。" if toc_enabled else "当前设置里目录已关闭。",
            }
        )

    @app.route("/api/page-map")
    def page_map():
        """把段落映射到页码，供"点段落跳到对应页"用。

        判据是**文本匹配**，但要先剥掉 Markdown 标记 —— PDF 里没有 `**`、`$`、
        反引号这些符号，直接用 draft.md 原文去 PDF 里找必然找不到（踩过：正文
        段落全部映射失败）。所以两侧都按"读者看到的字"归一化后再比。

        匹配用前 20 字做子串。PDF 的换行会切碎长段落，取太短会误命中（短句在
        多页重复），取太长又容易跨行失配。20 字是实测较稳的值。匹配不到就返回
        None —— 宁可没有页码，也不要指错页。
        """
        blocks = current_blocks()
        mapping: dict[int, int | None] = {}
        pdf = project / "render" / "output.pdf"
        if not pdf.is_file():
            return jsonify({"ok": False, "error": "没有 PDF，先跑 word_render"})

        try:
            import fitz  # PyMuPDF
        except ImportError:
            try:
                import pymupdf as fitz  # 新版包名
            except ImportError:
                return jsonify({"ok": False, "error": "缺 PyMuPDF，无法定位页码"})

        try:
            document = fitz.open(str(pdf))
            page_texts = [normalize_for_match(page.get_text()) for page in document]
        except Exception as exc:  # noqa: BLE001 - PDF 损坏时给明确说明
            return jsonify({"ok": False, "error": f"读取 PDF 失败：{str(exc)[:120]}"})

        for block in blocks:
            text = normalize_for_match(block.get("text") or "")
            if len(text) < 8:
                mapping[block["line"]] = None
                continue
            # 逐段尝试更短的窗口，直到命中：长段落可能被分页切在中间
            page_hit = None
            for width in (20, 16, 12):
                if len(text) < width:
                    continue
                needle = text[:width]
                page_hit = next(
                    (index + 1 for index, page_text in enumerate(page_texts) if needle in page_text),
                    None,
                )
                if page_hit is not None:
                    break
            mapping[block["line"]] = page_hit

        return jsonify(
            {
                "ok": True,
                "pages": len(page_texts),
                "mapping": {str(line): page for line, page in mapping.items()},
            }
        )

    @app.route("/api/paragraph-style", methods=["POST"])
    def paragraph_style():
        """给**某一段**单独设格式（写进 draft.md 的样式指令，不碰同类段落）。

        为什么要有这个
        --------------
        样式面板改的是**角色**（所有正文段落一起变）。但真实需求经常是"就这一段
        要居中""这一段要缩小一号"，属于一次性调整，不该污染同类段落。

        实现方式是在 draft.md 里该段上方插一行：

            <!-- style: {"alignment": "center", "fontSizePt": 14} -->

        这行是 HTML 注释，渲染成 HTML 时不可见，Markdown 本身也会忽略它；构建时
        由 `build_docx.py` 识别并只作用于紧邻的那一个块。这样样式信息就**和文本
        存在一起**，而不是散落在另一个 JSON 里 —— 用户拿 draft.md 到别处也不会
        丢掉格式。
        """
        payload = request.get_json(silent=True) or {}
        line = payload.get("line")
        spec_patch = payload.get("style")

        if not isinstance(line, int):
            return jsonify({"ok": False, "error": "line 必须是整数"}), 400
        if spec_patch is not None and not isinstance(spec_patch, dict):
            return jsonify({"ok": False, "error": "style 必须是对象或 null"}), 400

        draft = project / "draft.md"
        if not draft.is_file():
            return jsonify({"ok": False, "error": "draft.md 不存在"}), 400

        original = draft_model.source_text(draft)
        lines = original.split("\n")
        if line < 1 or line > len(lines):
            return jsonify({"ok": False, "error": f"第 {line} 行不存在"}), 404

        # 目标行必须是非空内容行（指令要插在它**上一行**）
        target_index = line - 1
        if lines[target_index].strip() == "":
            return jsonify({"ok": False, "error": "目标行是空行，请选中正文段落"}), 400

        # 上一行若已是样式指令，先删掉（覆盖式更新）
        existing_index = None
        if target_index > 0 and STYLE_DIRECTIVE.match(lines[target_index - 1].strip()):
            existing_index = target_index - 1

        new_lines = list(lines)
        if existing_index is not None:
            new_lines.pop(existing_index)
            target_index -= 1

        if spec_patch:
            directive = "<!-- style: " + json.dumps(spec_patch, ensure_ascii=False, sort_keys=True) + " -->"
            new_lines.insert(target_index, directive)
            # ⚠ 插入指令后，被它修饰的段落**行号会 +1**。前端如果还按旧行号
            # 重新拉取，会选中另一段（踩过：指令落到上一段、效果却显示在下一段）。
            # 这里把新行号带回去，让前端能正确重新定位。
            new_line_number = target_index + 1
        else:
            new_line_number = target_index + 1

        updated = "\n".join(new_lines)
        tmp = draft.with_suffix(draft.suffix + ".tmp")
        tmp.write_text(updated, encoding="utf-8")
        os.replace(tmp, draft)

        state["lastCheck"] = time.time()
        return jsonify(
            {
                "ok": True,
                "line": line,
                "newLine": new_line_number,
                "applied": bool(spec_patch),
                "removed": spec_patch is None or spec_patch == {},
                "mtime": draft_mtime(),
                "note": "已写入 draft.md 的段落样式指令。重新构建后生效。",
            }
        )

    @app.route("/api/mtime")
    def mtime_only():
        """轻量轮询端点：只回 draft.md 的 mtime，不重跑检查。

        前端每 2 秒打一次（对齐 ppt-master svg_editor 的轮询节奏），发现 mtime
        与上次渲染时记录的不一致，就弹「文件已在磁盘更新」的横幅 —— 让用户知道
        AI 那边改过稿了，而不是看着旧内容继续做决定。
        """
        return jsonify({"ok": True, "mtime": draft_mtime()})

    @app.route("/api/catalogs")
    def catalogs():
        """完整选项清单 + 推荐标记（前端渲染 chips 用）。"""
        # 项目可以在 spec 里声明 `catalogsProfiles: ["academic"]` 来追加
        # 学科专属选项；没写就是纯通用清单。
        spec = current_spec()
        profiles = spec.get("catalogsProfiles")
        profiles = [p for p in profiles if isinstance(p, str)] if isinstance(profiles, list) else []
        catalog = load_catalogs(profiles)
        blocks = current_blocks()
        result = current_issues(blocks)
        recommendations = derive_recommendations(result["p0"] + result["p1"], catalog)
        return jsonify({**catalog, "recommendations": recommendations})

    @app.route("/api/catalogs/profiles", methods=["POST"])
    def set_catalog_profiles():
        """启用/停用学科专属选项（写进本项目 spec）。

        单独一个端点而不是塞进样式接口：这是**审阅辅助选项**的开关，
        与版式无关，混在一起会让"样式设置"名不副实。
        """
        payload = request.get_json(silent=True) or {}
        profiles = payload.get("profiles")
        if not isinstance(profiles, list):
            return jsonify({"ok": False, "error": "profiles 必须是数组"}), 400

        available = load_catalogs([]).get("availableProfiles") or {}
        unknown = [p for p in profiles if isinstance(p, str) and p not in available]
        if unknown:
            return jsonify({"ok": False, "error": f"未定义的 profile：{', '.join(unknown)}"}), 400

        spec = current_spec()
        if not isinstance(spec, dict) or not spec:
            return jsonify({"ok": False, "error": "项目还没有 spec，先跑 word_spec init"}), 400
        spec["catalogsProfiles"] = [p for p in profiles if isinstance(p, str)]
        write_json(project / "spec.json", spec)
        return jsonify({"ok": True, "profiles": spec["catalogsProfiles"], "available": available})

    @app.route("/api/decisions")
    def decisions():
        return jsonify({"ok": True, **load_notes(project)})

    @app.route("/api/opinions")
    def opinions_legacy():
        """兼容旧字段名；新前端用 /api/decisions。"""
        return jsonify({"ok": True, **load_notes(project)})

    # ── 写操作 ────────────────────────────────────────────────────────

    @app.route("/api/stage", methods=["POST"])
    def stage_edit():
        """暂存一次正文改动（不落盘）。

        与 ppt-master svg_editor 的 `/api/slide/<name>/edit` 同义：编辑立即在预览里
        可见，但磁盘写入延后到「提交标注」时一次性完成。

        为什么要暂存而不是直接写：
        1. 用户可能改到一半反悔 —— 暂存 + 撤销可以完全回退，直接写就要靠备份。
        2. 提交前应该是一个**原子动作**：要么全写、要么全不写，避免"改了一半
           服务器崩了"留下半成品。
        3. 配合 mtime 漂移检测：暂存改动不碰磁盘，所以不会触发自己引起的漂移。

        暂存队列只在内存（`state["staged"]`），服务器一关就没了 —— 这是刻意的，
        没提交的东西本来就该丢。
        """
        payload = request.get_json(silent=True) or {}
        line = payload.get("line")
        after = payload.get("after")
        if not isinstance(line, int):
            return jsonify({"ok": False, "error": "line 必须是整数"}), 400
        if not isinstance(after, str):
            return jsonify({"ok": False, "error": "after 必须是字符串"}), 400

        blocks = current_blocks()
        block = next((b for b in blocks if b["line"] == line), None)
        if block is None:
            return jsonify({"ok": False, "error": f"没有第 {line} 行对应的块"}), 404

        staged: list = state.setdefault("staged", [])
        # 同一行只保留最后一次编辑（栈里存原始值，用于撤销）
        original = block["raw"]
        staged[:] = [s for s in staged if s.get("line") != line]
        staged.append({"line": line, "kind": block["kind"], "before": original, "after": after})

        return jsonify({"ok": True, "staged": len(staged), "line": line})

    @app.route("/api/stage/undo", methods=["POST"])
    def undo_stage():
        """撤销上一次暂存（不是撤销已落盘的）。"""
        staged: list = state.setdefault("staged", [])
        if not staged:
            return jsonify({"ok": True, "removed": None, "staged": 0, "note": "没有可撤销的暂存"})
        removed = staged.pop()
        return jsonify({"ok": True, "removed": removed, "staged": len(staged)})

    @app.route("/api/staged")
    def list_staged():
        """列出当前暂存队列（供页面刷新后恢复）。"""
        staged: list = state.setdefault("staged", [])
        return jsonify({"ok": True, "staged": staged})

    @app.route("/api/save", methods=["POST"])
    def save():
        """把暂存队列一次性落盘（原子动作）。"""
        draft = project / "draft.md"
        if not draft.is_file():
            return jsonify({"ok": False, "error": "draft.md 不存在"}), 400

        staged: list = state.setdefault("staged", [])
        payload = request.get_json(silent=True) or {}
        # 也允许直接传 edits（兼容旧调用与 curl 调试）
        edits = payload.get("edits") if isinstance(payload.get("edits"), list) else staged
        if not edits:
            return jsonify({"ok": True, "applied": [], "rejected": [], "mtime": draft_mtime()})

        original = draft_model.source_text(draft)
        result = draft_model.write_back(draft, original, edits)
        if result.get("applied"):
            state["staged"] = []
        state["lastCheck"] = time.time()
        result["mtime"] = draft_mtime()
        return jsonify(result)

    @app.route("/api/insert-title", methods=["POST"])
    def insert_title():
        """在文件最前面插入标题行。"""
        title = current_spec().get("title")
        if not isinstance(title, str) or title.strip() == "":
            return jsonify({"ok": False, "error": "spec 里没有标题"}), 400
        draft = project / "draft.md"
        if not draft.is_file():
            return jsonify({"ok": False, "error": "draft.md 不存在"}), 400
        original = draft_model.source_text(draft)
        if original.lstrip().startswith(f"# {title.strip()}"):
            return jsonify({"ok": True, "applied": [], "note": "已有标题"})
        draft.write_text(f"# {title.strip()}\n\n{original.lstrip()}", encoding="utf-8")
        state["lastCheck"] = time.time()
        return jsonify({"ok": True, "applied": [{"line": 1}]})

    @app.route("/api/decision", methods=["POST"])
    def add_decision():
        """记一段的处理决定。

        两个通道都成立，且可以同时用：
        - `verdicts`：结构化选择（来自 catalogs.json 的枚举）
        - `note`：自由文本补充

        **只要有一个非空就接受**。早期版本强制要求 verdicts 非空，等于把自由
        文本降级成"补充说明"——但用户常常只有一句话要说、并不想归类，那种时候
        逼他选 chips 是多余摩擦。
        """
        payload = request.get_json(silent=True) or {}
        line = payload.get("line")
        if not isinstance(line, int):
            return jsonify({"ok": False, "error": "line 必须是整数"}), 400

        verdicts = payload.get("verdicts")
        if verdicts is None:
            verdicts = []
        if not isinstance(verdicts, list):
            return jsonify({"ok": False, "error": "verdicts 必须是数组"}), 400

        note = payload.get("note") if isinstance(payload.get("note"), str) else ""
        note = note.strip()

        if not verdicts and note == "":
            return jsonify({"ok": False, "error": "至少选一个处理方式，或写一句具体要求"}), 400

        catalog = load_catalogs()
        valid = {v["id"] for v in catalog.get("verdicts", []) if isinstance(v, dict) and "id" in v}
        unknown = [v for v in verdicts if v not in valid]
        if unknown:
            return jsonify({"ok": False, "error": f"未知的处理方式：{unknown}"}), 400

        quote = payload.get("quote") if isinstance(payload.get("quote"), str) else ""

        notes = load_notes(project)
        entry = {
            "line": line,
            "quote": quote,
            "verdicts": verdicts,
            "note": note,
            "updatedAt": time.strftime("%Y-%m-%dT%H:%M:%S"),
        }
        notes["decisions"] = [d for d in notes["decisions"] if d.get("line") != line]
        notes["decisions"].append(entry)
        notes["decisions"].sort(key=lambda d: d.get("line") or 0)
        save_notes(project, notes)
        state["lastCheck"] = time.time()
        return jsonify({"ok": True, "decision": entry})

    @app.route("/api/decision/delete", methods=["POST"])
    def delete_decision():
        payload = request.get_json(silent=True) or {}
        line = payload.get("line")
        notes = load_notes(project)
        before = len(notes["decisions"])
        notes["decisions"] = [d for d in notes["decisions"] if d.get("line") != line]
        save_notes(project, notes)
        state["lastCheck"] = time.time()
        return jsonify({"ok": True, "removed": before - len(notes["decisions"])})

    @app.route("/api/global", methods=["POST"])
    def set_global():
        """整篇要求：结构化 intents + 自由补充说明。"""
        payload = request.get_json(silent=True) or {}
        notes = load_notes(project)

        if "intents" in payload:
            intents = payload["intents"]
            if not isinstance(intents, list):
                return jsonify({"ok": False, "error": "intents 必须是数组"}), 400
            catalog = load_catalogs()
            valid = {v["id"] for v in catalog.get("global_intents", []) if isinstance(v, dict) and "id" in v}
            unknown = [i for i in intents if i not in valid]
            if unknown:
                return jsonify({"ok": False, "error": f"未知的整篇要求：{unknown}"}), 400
            notes["globalIntents"] = intents

        if isinstance(payload.get("note"), str):
            notes["globalNote"] = payload["note"].strip()

        save_notes(project, notes)
        state["lastCheck"] = time.time()
        return jsonify({"ok": True, "globalIntents": notes["globalIntents"], "globalNote": notes["globalNote"]})


    @app.route("/api/confirm", methods=["POST"])
    def confirm():
        """交接：写 review-result.json，供 AI 读取。"""
        blocks = current_blocks()
        issues = current_issues(blocks)
        notes = load_notes(project)
        record = {
            "status": "confirmed" if issues["counts"]["p0"] == 0 else "blocked",
            "confirmedAt": time.strftime("%Y-%m-%dT%H:%M:%S"),
            "p0": issues["counts"]["p0"],
            "p1": issues["counts"]["p1"],
            "decisions": len(notes["decisions"]),
            "globalIntents": len(notes["globalIntents"]),
            "notesFile": NOTES_NAME,
            "draftFile": "draft.md",
        }
        write_json(project / RESULT_NAME, record)
        return jsonify({"ok": True, "record": record})

    @app.route("/api/shutdown", methods=["POST"])
    def shutdown():
        def stop():
            time.sleep(0.3)
            os._exit(0)

        threading.Thread(target=stop, daemon=True).start()
        return jsonify({"ok": True})

    @app.route("/api/health")
    def health():
        return jsonify({"ok": True, "pid": os.getpid(), "lastCheck": state.get("lastCheck")})

    return app


def main(argv: list[str] | None = None) -> int:
    """入口。"""
    force_utf8_stdio()
    parser = argparse.ArgumentParser(description="Word Master 审阅界面")
    parser.add_argument("project")
    parser.add_argument("--port", type=int, default=DEFAULT_PORT)
    parser.add_argument("--timeout", type=int, default=1800, help="空闲超时秒数，0 表示不超时")
    parser.add_argument("--no-browser", action="store_true")
    parser.add_argument("--daemon", action="store_true", help="后台启动并打印 URL")
    args = parser.parse_args(argv)

    project = Path(args.project).expanduser().resolve()
    if not (project / "draft.md").is_file():
        print(f"[ERR] {project} 下没有 draft.md，先写源稿再开审阅界面。", file=sys.stderr)
        return 2
    if not (UI_DIR / "index.html").is_file():
        print(f"[ERR] 界面资源缺失：{UI_DIR / 'index.html'}", file=sys.stderr)
        return 2

    lock_path = project / LOCK_NAME

    if args.daemon:
        existing = read_lock(lock_path)
        if existing and process_alive(int(existing.get("pid", 0))):
            print(
                json.dumps(
                    {
                        "ok": True,
                        "already": True,
                        "url": f"http://127.0.0.1:{existing.get('port')}/",
                        "pid": existing.get("pid"),
                    },
                    ensure_ascii=False,
                )
            )
            return 0
        port = find_free_port(args.port)
        cmd = [
            sys.executable,
            str(Path(__file__).resolve()),
            str(project),
            "--port",
            str(port),
            "--timeout",
            str(args.timeout),
        ]
        creationflags = 0
        if os.name == "nt":
            creationflags = subprocess.CREATE_NEW_PROCESS_GROUP | subprocess.DETACHED_PROCESS
        log_dir = project / ".review"
        log_dir.mkdir(parents=True, exist_ok=True)
        log = open(log_dir / "server.log", "ab")
        child = subprocess.Popen(cmd, stdout=log, stderr=log, creationflags=creationflags, close_fds=True)

        for _ in range(120):
            try:
                with socket.create_connection(("127.0.0.1", port), timeout=0.4):
                    print(
                        json.dumps(
                            {
                                "ok": True,
                                "url": f"http://127.0.0.1:{port}/",
                                "pid": child.pid,
                                "project": str(project),
                            },
                            ensure_ascii=False,
                        )
                    )
                    return 0
            except OSError:
                time.sleep(0.1)
        print(json.dumps({"ok": False, "error": "server did not start", "pid": child.pid}, ensure_ascii=False))
        return 3

    port = find_free_port(args.port)
    if not claim_lock(lock_path, port):
        existing = read_lock(lock_path) or {}
        print(
            f"[ERR] 该项目已有审阅界面在运行（pid={existing.get('pid')}, "
            f"port={existing.get('port')}）。打开 http://127.0.0.1:{existing.get('port')}/",
            file=sys.stderr,
        )
        return 1

    state: dict = {"lastCheck": time.time()}
    app = build_app(project, state)

    if args.timeout > 0:

        def watchdog():
            while True:
                time.sleep(5)
                if time.time() - state.get("lastCheck", time.time()) > args.timeout:
                    release_lock(lock_path)
                    os._exit(0)

        threading.Thread(target=watchdog, daemon=True).start()

    url = f"http://127.0.0.1:{port}/"
    print(f"Word Master 审阅界面：{url}", file=sys.stderr)
    print(json.dumps({"ok": True, "url": url, "pid": os.getpid()}, ensure_ascii=False))
    sys.stderr.flush()

    if not args.no_browser:
        threading.Thread(target=lambda: (time.sleep(0.8), webbrowser.open(url)), daemon=True).start()

    try:
        app.run(host="127.0.0.1", port=port, debug=False, use_reloader=False)
    finally:
        release_lock(lock_path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

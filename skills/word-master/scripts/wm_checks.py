#!/usr/bin/env python3
"""Word Master — 检查规则引擎（纯函数，不碰文件）。

为什么单独成模块
----------------
同一个判据要在两个地方生效：质检门查最终 docx，审阅界面查 draft.md。如果各写
一套，迟早漂移——改了一边忘了另一边，用户看到"界面说没问题、交付却被打回"。

所以规则只写一次，作用在统一的**块序列**上：

    [{"line": 12, "text": "...", "kind": "paragraph", "level": None}, ...]

- `line`：该块在源文件里的起始行（draft.md 是 1-based 行号；docx 是段落序号）。
- `kind`：`heading` / `paragraph` / `table` / `list` / `math` / `quote`
- `level`：标题级别（1 起），非标题为 None

两个提取器（`draft_model.py`）负责把 markdown 与 docx 都转成这个形状，规则层只
认这个形状。

每条发现（finding）
-------------------
    {
      "id": "fullwidth-brackets",
      "severity": "P0" | "P1",
      "line": 23,              # 定位到源文件行
      "message": "…",
      "snippet": "…",          # 出问题的原文片段
      "suggestion": "…",       # 怎么改（可空）
      "autofix": "…" | None,   # 能自动改的新文本（作用于该块）
    }
"""

from __future__ import annotations

import re

# 全角括号
FULLWIDTH_OPEN = "（"
FULLWIDTH_CLOSE = "）"

# 节首句句式："为了……，需要……"
# 逗号后允许 0 个字符直接接"需要"——"为了判断风险，需要先…"是最常见的合法写法。
OPENER_PATTERN = re.compile(r"^为了.{2,}?[，,]\s*(?:需要|需|应当|应|要|须)")

NUMBER_PATTERN = re.compile(r"\d+(?:\.\d+)?")

# 方法章标题识别词
METHOD_HEADINGS = ("方法", "材料与方法", "研究方法", "method", "materials and methods")
RESULTS_HEADINGS = ("结果", "结果与分析", "results")

# 不适用"每节首句"句式的章节：参考文献、后置附录这类章节正文是条目清单，不是论述段
OPENER_EXEMPT_HEADINGS = (
    "参考文献",
    "引用文献",
    "references",
    "bibliography",
    "附录",
    "附录表",
    "appendix",
    "致谢",
    "acknowledg",
)

# 方法章允许出现的数字
#
# ⚠ 规则**按列表顺序**依次替换，所以更具体的规则必须排在前面。
# 踩过的坑：「2023 年 4 月至 2024 年 3 月」若先被"年份"规则消掉，就会残留
# 孤立的「4 月」「3 月」，再被当成违规数字报出来。日期规则必须最先跑。
ALLOWED_NUMBER_PATTERNS = (
    # ── 1) 日期与时段：采样/观测窗口属方法设定，必须整段匹配 ──────────
    re.compile(r"(?:19|20)\d{2}\s*年\s*\d{1,2}\s*月\s*(?:至|到|—|-|~)\s*(?:19|20)\d{2}\s*年\s*\d{1,2}\s*月"),
    re.compile(r"(?:19|20)\d{2}\s*年\s*\d{1,2}\s*月\s*(?:至|到|—|-|~)\s*\d{1,2}\s*月"),
    re.compile(r"\d{1,2}\s*月\s*(?:至|到|—|-|~)\s*\d{1,2}\s*月"),
    re.compile(r"(?:19|20)\d{2}\s*年\s*\d{1,2}\s*月"),
    re.compile(r"(?:19|20)\d{2}\s*年\s*(?:至|到|—|-|~)\s*(?:19|20)\d{2}\s*年"),
    # ── 2) 统计方法设定 ──────────────────────────────────────────────
    re.compile(r"显著性水平取\s*0?\.\d+"),
    re.compile(r"\b(?:α|alpha)\s*[=<>]\s*0?\.\d+"),
    # ── 3) 公式常数与术语内数字 ──────────────────────────────────────
    re.compile(r"\b(?:HC|EC|LC|IC|NOEC|LOEC)\d*\b", re.IGNORECASE),
    re.compile(r"\b(?:表|图|Table|Figure)\s*[A-Z]?\d+\b", re.IGNORECASE),
    re.compile(r"\br\s*/\s*\(\s*Kd\s*\+\s*r\s*\)"),
    re.compile(r"\b(?:AICc|AIC|BIC|R2|R²|p)\s*[=<>]\s*0?\.\d+"),
    re.compile(r"\b10\s*年\b|\b\d+\s*次抽样\b|\b5000\s*次\b"),
    # ── 4) 带单位的量（方法章的仪器参数等） ──────────────────────────
    re.compile(r"\b\d+(?:\.\d+)?\s*(?:%|‰|mg\/L|μg\/L|ng\/L|m|km|cm|mm|kg|g|h|min|s|℃)\b"),
    # ── 5) 引用年份（放最后：前面更具体的日期规则已处理完） ──────────
    re.compile(r"\b(?:19|20)\d{2}\b"),
)

BANNED_LABELS = {
    "defensive": "防御性表述",
    "delivery": "交付性用语",
    "meta": "元表述",
    "process": "过程性叙述",
}

# 结果章"前向引用"要抓的表图号
_TABLE_FIGURE_LABELS = re.compile(r"(?:表|图|Table|Figure)\s*[A-Z]?\d+", re.IGNORECASE)

# 题注行：以表/图号开头，后面允许跟冒号或说明
_CAPTION = re.compile(r"^(?:表|图|Table|Figure)\s*[A-Z]?\d+", re.IGNORECASE)

# "显著"必须有检验支撑
_STAT_TEST_HINT = re.compile(
    r"(?:p\s*[=<>≤≥]|P\s*[=<>≤≥]|检验|置信|区间|标准差|方差|t\s*值|F\s*值|秩和|Bonferroni|"
    r"显著性水平|标准误|系数|回归|相关分析|ANOVA)",
    re.IGNORECASE,
)

# 需要"首次出现给解释"的缩写：2~6 个大写字母/数字
_ABBREVIATION = re.compile(r"\b[A-Z][A-Z0-9]{1,5}\b")

# 已知不需要解释的（单位、常见缩写、统计量）
_ABBREVIATION_WHITELIST = {
    "PDF", "DOCX", "DOC", "PPT", "XLSX", "HTML", "URL", "CSV", "JSON", "API", "CI",
    "GB", "ISO", "MIT", "WORD", "MARKDOWN", "OXXML", "OOXML", "XML", "YAML", "PNG",
    "AIC", "BIC", "SSD", "HC", "EC", "LC", "NOEC", "LOEC", "AQUATOX", "USEPA",
    "OK", "ID", "AI", "UI", "DSH", "PID", "CPU", "GPU", "RAM", "FAQ", "TBD",
}

_CJK = re.compile(r"[\u4e00-\u9fff]")
_PUNCT_ONLY = re.compile(r"^[\s，。；：、,.;:!?（）()\[\]「」『』\-—…]*$")



def _snippet(text: str, index: int, width: int = 18) -> str:
    """截取命中位置附近的片段。"""
    start = max(0, index - width)
    end = min(len(text), index + width)
    prefix = "…" if start > 0 else ""
    suffix = "…" if end < len(text) else ""
    return f"{prefix}{text[start:end]}{suffix}"


def _is_method_heading(title: str) -> bool:
    """标题是否属于方法章节。"""
    lowered = title.lower()
    return any(word in lowered for word in METHOD_HEADINGS)


def _is_results_heading(title: str) -> bool:
    """标题是否属于结果章节。"""
    lowered = title.lower()
    return any(word in lowered for word in RESULTS_HEADINGS)


def strip_allowed_numbers(text: str) -> str:
    """抹掉白名单数字，剩下的才是违规数字。"""
    cleaned = text
    for pattern in ALLOWED_NUMBER_PATTERNS:
        cleaned = pattern.sub("", cleaned)
    return cleaned


# ── 各项检查 ──────────────────────────────────────────────────────────────


def check_fullwidth_brackets(blocks, limit: int = 0, scope: str = "body", enabled: bool = True) -> list[dict]:
    """全角括号。可自动修复。

    `enabled` 来自偏好 `punctuation.halfWidthBracketsOnly`：设为 `null`/`false`
    时整项跳过。早期版本无条件跑，导致用户"显式关闭"后门禁仍然拦 —— 偏好里
    写着已关、质检还在报，两边说法不一致。

    `limit` 来自 spec.gate.maxFullwidthBrackets：0 表示"一处都不允许"。候选
    文档的总命中数不超过 limit 时视为通过（一条都不报）；超过时按 limit 截断
    报出的块数，但总命中数会写进 verdict 说明。
    """
    if not enabled:
        return []
    candidates = []
    total_hits = 0
    for block in blocks:
        if block["kind"] in ("math",):
            continue
        # scope=body 时表格也查：用户明确说过"表头也不例外"
        text = block["text"]
        total = text.count(FULLWIDTH_OPEN) + text.count(FULLWIDTH_CLOSE)
        if total == 0:
            continue
        total_hits += total
        candidates.append(
            {
                "id": "fullwidth-brackets",
                "severity": "P0",
                "line": block["line"],
                "message": f"全角括号 {total} 处，应为半角 ()",
                "snippet": _snippet(text, text.find(FULLWIDTH_OPEN if FULLWIDTH_OPEN in text else FULLWIDTH_CLOSE)),
                "suggestion": "把 （） 换成 ()",
                "autofix": text.replace(FULLWIDTH_OPEN, "(").replace(FULLWIDTH_CLOSE, ")"),
            }
        )
    if total_hits <= limit:
        return []
    if limit > 0:
        return candidates[:limit]
    return candidates


def check_banned_phrases(blocks, tables: dict[str, list[str]], limit: int = 0) -> list[dict]:
    """禁用词。不自动改——替换词依赖语义，让模型/用户判断。

    `limit` 是**每条规则的命中上限**（来自 spec.gate.maxBannedHits），
    而不是报告条数上限：超限本身就是阻断理由，见 `run_all`。
    """
    findings = []
    for block in blocks:
        if block["kind"] in ("math",):
            continue
        text = block["text"]
        for key, words in tables.items():
            for word in words:
                index = text.find(word)
                if index < 0:
                    continue
                findings.append(
                    {
                        "id": f"banned-{key}",
                        "severity": "P0",
                        "line": block["line"],
                        "message": f"命中{BANNED_LABELS.get(key, key)}「{word}」",
                        "snippet": _snippet(text, index),
                        "suggestion": "删除该表述，或改为正面陈述具体结论",
                        "autofix": None,
                    }
                )
                break  # 同一段落同一类只报一次，避免刷屏
    return findings


def check_heading_jumps(blocks, max_jumps: int = 0) -> list[dict]:
    """标题跳级。

    `max_jumps` 来自 spec.gate.maxHeadingJumps（默认 0，即不允许跳级）。
    超过阈值才算问题：报告的条目数超过 max_jumps 时全部保留（让用户一次看全），
    但 severity 仍为 P0 —— 阈值只控制"允不允许"。
    """
    findings = []
    previous = None
    for block in blocks:
        if block["kind"] != "heading" or block.get("level") is None:
            continue
        level = block["level"]
        if level > 0 and previous is not None and level - previous > 1:
            findings.append(
                {
                    "id": "heading-jump",
                    "severity": "P0",
                    "line": block["line"],
                    "message": f"标题从 {previous} 级跳到 {level} 级",
                    "snippet": block["text"][:40],
                    "suggestion": f"补一个 {previous + 1} 级标题，或把该标题降为 {previous + 1} 级",
                    "autofix": None,
                }
            )
        previous = level
    if len(findings) <= max_jumps:
        return []
    return findings


def sections_of(blocks, max_level: int = 2, skip_first_h1: bool = True) -> list[dict]:
    """按 1..max_level 级标题切节，返回 [{level, title, line, body: [block]}]。

    `max_level` 默认 2（只按 1、2 级切）。3 级及以下标题**不进 body**：它们是
    结构，不是句子。早期把 h3 收进 body，导致"结果与分析"的首句被取成子标题、
    进而误报节首句。

    `skip_first_h1` 默认 True：**第一个 1 级标题是文档主标题，不是一节**。
    文档通常是 `# 标题` + `## 章节` 的结构，"标题"本身没有正文、也不该被要求
    「为了……总起"。早期不跳过它，于是"节首句"检查会对着文档大标题报 P1，
    而那条建议对标题毫无意义。

    ⚠ 两个提取器给出的 `level` 必须同构（Markdown 的 `#`=1 / `##`=2，
    docx 的 Title=1 / Heading N=N+1）。见 `draft_model.docx_heading_level`：
    若一边按 1/2 切、另一边按 0/1 切，同一篇稿子会得出不同结论。
    """
    sections = []
    current = None
    seen_h1 = False
    for block in blocks:
        if block["kind"] == "heading" and block.get("level") is not None and block["level"] <= max_level:
            level = block["level"]
            is_doc_title = skip_first_h1 and level == 1 and not seen_h1
            if level == 1:
                seen_h1 = True
            if is_doc_title:
                # 文档主标题：结束上一节，但它自己不是一节
                if current is not None:
                    sections.append(current)
                    current = None
                continue
            if current is not None:
                sections.append(current)
            current = {
                "level": level,
                "title": block["text"],
                "line": block["line"],
                "body": [],
            }
            continue
        if block["kind"] == "heading":
            continue  # h3+
        if current is not None and block["kind"] in ("paragraph", "list", "quote", "table"):
            current["body"].append(block)
    if current is not None:
        sections.append(current)
    return sections


def _is_opener_exempt_heading(title: str) -> bool:
    """该章节是否不适用"每节首句"句式。

    参考文献、附录、致谢的正文是条目清单或简短说明，套"为了……，需要……"只会
    造出别扭的句子。这类章节整体豁免，而不是逐条解释为什么首句不合格。
    """
    lowered = title.lower()
    return any(word in lowered for word in OPENER_EXEMPT_HEADINGS)


def check_section_openers(blocks, enabled: bool, method_exempt: bool) -> list[dict]:
    """每节首句是否符合"为了……"句式。"""
    if not enabled:
        return []
    findings = []
    for section in sections_of(blocks):
        if not section["body"]:
            continue
        if _is_opener_exempt_heading(section["title"]):
            continue
        if method_exempt and _is_method_heading(section["title"]):
            continue
        first = section["body"][0]
        if first["kind"] != "paragraph":
            continue
        text = first["text"]
        if not OPENER_PATTERN.match(text):
            findings.append(
                {
                    "id": "section-opener",
                    "severity": "P1",
                    "line": first["line"],
                    "message": f"「{section['title']}」首句没有用「为了……」总起",
                    "snippet": text[:40],
                    "suggestion": "改为：为了 ……，需要 ……。说明这一节为何存在，不复述方法",
                    "autofix": None,
                }
            )
    return findings


def check_method_numbers(blocks) -> list[dict]:
    """方法章节不出现具体数值。"""
    findings = []
    for section in sections_of(blocks):
        if not _is_method_heading(section["title"]):
            continue
        for block in section["body"]:
            if block["kind"] in ("math", "table"):
                continue
            cleaned = strip_allowed_numbers(block["text"])
            numbers = NUMBER_PATTERN.findall(cleaned)
            if numbers:
                findings.append(
                    {
                        "id": "method-numbers",
                        "severity": "P1",
                        "line": block["line"],
                        "message": f"方法章节出现具体数值：{', '.join(numbers[:4])}",
                        "snippet": block["text"][:40],
                        "suggestion": "数值移到结果章节；方法章只保留公式常数、术语内数字、引用年份、表图号",
                        "autofix": None,
                    }
                )
                break
    return findings


def check_sections_present(blocks, wanted: list) -> list[dict]:
    """规格列出的章节是否都出现。"""
    if not wanted:
        return []
    titles = {re.sub(r"\s+", "", s["title"]) for s in sections_of(blocks)}
    findings = []
    for item in wanted:
        name = item if isinstance(item, str) else (item.get("title") if isinstance(item, dict) else None)
        if not isinstance(name, str) or name.strip() == "":
            continue
        if re.sub(r"\s+", "", name) not in titles:
            findings.append(
                {
                    "id": "missing-sections",
                    "severity": "P0",
                    "line": None,
                    "message": f"规格要求的章节缺失：「{name}」",
                    "snippet": "",
                    "suggestion": f"补一节 `## {name}`",
                    "autofix": None,
                }
            )
    return findings


def check_title(blocks, expected: str | None) -> list[dict]:
    """文档是否有标题。

    判据只看**第一个非空块**：标题必须是最开头的那一行。早期版本拼了前 3 块去
    匹配，导致"正文里恰好提到标题"也算通过，而且 snippet 显示混乱。
    """
    if not isinstance(expected, str) or expected.strip() == "":
        if not blocks:
            return [
                {
                    "id": "empty-document",
                    "severity": "P0",
                    "line": None,
                    "message": "文档没有内容",
                    "snippet": "",
                    "suggestion": "",
                    "autofix": None,
                }
            ]
        return []
    if not blocks:
        return [
            {
                "id": "empty-document",
                "severity": "P0",
                "line": None,
                "message": "文档没有内容",
                "snippet": "",
                "suggestion": "",
                "autofix": None,
            }
        ]
    first = blocks[0]
    if expected.strip() in first["text"]:
        return []
    return [
        {
            "id": "missing-title",
            "severity": "P0",
            "line": first["line"],
            "message": f"开头没有出现规格标题「{expected}」",
            "snippet": first["text"][:40],
            "suggestion": f"在正文最前面加一行 `# {expected}`",
            "autofix": None,
        }
    ]


def check_min_sections(blocks, minimum: int) -> list[dict]:
    """章节数量下限（spec.gate.minSections）。

    0 表示不设下限。此前 `minSections` 只存在于默认配置里，没有任何读取点，
    所以"至少要有几节"这个约束形同虚设。
    """
    if minimum <= 0:
        return []
    count = len(sections_of(blocks))
    if count >= minimum:
        return []
    return [
        {
            "id": "too-few-sections",
            "severity": "P0",
            "line": None,
            "message": f"章数不足：规格要求至少 {minimum} 节，实际 {count} 节",
            "snippet": "",
            "suggestion": "补足章节，或在 spec.gate.minSections 里把下限调低",
            "autofix": None,
        }
    ]


def _section_index(sections: list[dict], words: tuple[str, ...]) -> int | None:
    """找出标题含给定词的第一节下标。"""
    for index, section in enumerate(sections):
        lowered = section["title"].lower()
        if any(word in lowered for word in words):
            return index
    return None


def check_results_chapter(blocks, spec: dict, cfg: dict) -> list[dict]:
    """结果章的写法约束（偏好 `resultsChapter`）。

    三项设置此前全都没实现，而它们恰好是最容易翻车的地方：

    - `noRepeatFromMethod`：方法章已讲过的定义/参数，结果章再讲一遍。判据用
      **长句重合**（同一段 18 字以上的子串两边都出现）来近似，宁可少报。
    - `noForwardReference`：结果章提前引用后文的表图号（"如表 5 所示"而表 5 在
      讨论章）。判据：结果章里提到的表图号，若首次出现位置在结果章之后，即告警。
    - `oneNumberPerExperiment`：不做（需要识别"实验"边界，机器判据会大量误报，
      留给审阅界面的自由文本通道）。
    """
    sections = sections_of(blocks)
    results_at = _section_index(sections, RESULTS_HEADINGS)
    if results_at is None:
        return []

    findings: list[dict] = []
    results = sections[results_at]

    if cfg.get("noRepeatFromMethod") is True:
        method_at = _section_index(sections, METHOD_HEADINGS)
        if method_at is not None and method_at != results_at:
            method_text = "".join(b["text"] for b in sections[method_at]["body"])
            for block in results["body"]:
                if block["kind"] in ("math", "table"):
                    continue
                shared = _longest_shared_run(block["text"], method_text, minimum=18)
                if shared is None:
                    continue
                findings.append(
                    {
                        "id": "results-repeat-method",
                        "severity": "P1",
                        "line": block["line"],
                        "message": f"结果章重复了方法章已述内容：{shared}",
                        "snippet": block["text"][:40],
                        "suggestion": "删掉重复表述，改为指向方法章（如「按 3.1 节的设定」）",
                        "autofix": None,
                    }
                )

    if cfg.get("noForwardReference") is True:
        # 先确定每个表图号的"定义位置"——题注（以「表 3」开头的段落）。
        # 只按"首次提及"判断会把正常的前向提及也算进来：正文先提"见表 3"、表 3
        # 的题注紧跟其后，这是合法写法。
        defined_at: dict[str, int] = {}
        for order, block in enumerate(blocks):
            if block["kind"] != "paragraph":
                continue
            caption = _CAPTION.match(block["text"].strip())
            if caption is not None:
                defined_at.setdefault(caption.group(0).replace(" ", ""), order)

        # 结果章所占的块序号区间：判据是"题注落在结果章之后"，而不是
        # "题注在引用之后"。后者会把"见下文表 3 + 紧跟题注"这种正常写法误报。
        results_order = {id(b) for b in results["body"]}
        orders = [order for order, block in enumerate(blocks) if id(block) in results_order]
        range_end = max(orders) if orders else None

        for order, block in enumerate(blocks):
            if id(block) not in results_order:
                continue
            if block["kind"] in ("math", "table"):
                continue
            for match in _TABLE_FIGURE_LABELS.finditer(block["text"]):
                label = match.group(0).replace(" ", "")
                defined = defined_at.get(label)
                if defined is None or range_end is None:
                    continue
                if defined > range_end:
                    findings.append(
                        {
                            "id": "results-forward-reference",
                            "severity": "P1",
                            "line": block["line"],
                            "message": f"结果章提前引用了后文才出现的 {label}",
                            "snippet": block["text"][:40],
                            "suggestion": "结果章只描述本节的量与关系，表图号留到讨论或在后文首次给出",
                            "autofix": None,
                        }
                    )
    return findings


def check_terminology(blocks, cfg: dict) -> list[dict]:
    """术语与用词约束（偏好 `terminology`）。

    - `avoidLiteraryWords`：文学化/模糊词（时机、历程、特征、相对…）在正文出现
      即告警。这类词的问题是把可测量的量说成了感受。
    - `significanceNeedsTest`：出现"显著"但同一段没有统计检验证据（p / P /
      检验 / 置信 / 区间）时告警 —— "显著"必须有检验支撑。
    - `plainLanguage` / `explainFirstOccurrence`：需要理解语义，机器判据会误报，
      只做提示性检查（首次出现的缩写未解释），见下。
    """
    findings: list[dict] = []
    words = cfg.get("avoidLiteraryWords")
    words = [w for w in words if isinstance(w, str) and w.strip() != ""] if isinstance(words, list) else []

    for block in blocks:
        if block["kind"] in ("math", "table", "heading"):
            continue
        text = block["text"]
        for word in words:
            index = text.find(word)
            if index < 0:
                continue
            findings.append(
                {
                    "id": "literary-word",
                    "severity": "P1",
                    "line": block["line"],
                    "message": f"文学化/模糊用词「{word}」",
                    "snippet": _snippet(text, index),
                    "suggestion": "换成可测量的说法：时机→时间、历程→过程、特征→组成、相对→（删或给参照）",
                    "autofix": None,
                }
            )
            break
        if cfg.get("significanceNeedsTest") is True and "显著" in text:
            if not _STAT_TEST_HINT.search(text):
                findings.append(
                    {
                        "id": "significance-without-test",
                        "severity": "P1",
                        "line": block["line"],
                        "message": "用了「显著」但同段没有统计检验证据",
                        "snippet": _snippet(text, text.find("显著")),
                        "suggestion": "补检验统计量与 p 值，或去掉「显著」改为直接陈述差值",
                        "autofix": None,
                    }
                )

    if cfg.get("explainFirstOccurrence") is True:
        findings.extend(_check_abbreviation_first_use(blocks))
    return findings


def _check_abbreviation_first_use(blocks) -> list[dict]:
    """全大写缩写首次出现时是否给了中文解释。

    判据刻意保守：只查 2~6 个字母、全大写、在正文里出现 2 次以上的缩写，且首次
    出现的段落里既没有中文括号解释、也没有紧跟的中文词。宁可漏报，不误报。
    """
    findings: list[dict] = []
    seen: dict[str, dict] = {}
    for block in blocks:
        if block["kind"] in ("math", "table", "heading"):
            continue
        for match in _ABBREVIATION.finditer(block["text"]):
            token = match.group(0)
            if token in _ABBREVIATION_WHITELIST:
                continue
            record = seen.get(token)
            if record is None:
                seen[token] = {"block": block, "index": match.start(), "count": 1}
            else:
                record["count"] += 1
    for token, record in seen.items():
        if record["count"] < 2:
            continue
        text = record["block"]["text"]
        if _has_chinese_gloss(text, record["index"], len(token)):
            continue
        findings.append(
            {
                "id": "abbreviation-unexplained",
                "severity": "P1",
                "line": record["block"]["line"],
                "message": f"缩写「{token}」首次出现未给中文解释",
                "snippet": _snippet(text, record["index"]),
                "suggestion": "首次出现补一句白话解释，如「物种敏感性分布(SSD)」",
                "autofix": None,
            }
        )
    return findings


def _has_chinese_gloss(text: str, index: int, length: int) -> bool:
    """缩写前后是否紧邻中文解释。"""
    before = text[max(0, index - 14):index]
    after = text[index + length:index + length + 14]
    return bool(_CJK.search(before) or _CJK.search(after))


def _longest_shared_run(left: str, right: str, minimum: int) -> str | None:
    """两段文本是否共享长度 ≥ minimum 的子串（用于查跨章重复）。

    用滚动窗口而不是最长公共子序列：句子级的重复就是连续重复，窗口足够说明
    问题，而且不会因为标点差异漏掉。
    """
    if len(left) < minimum or len(right) < minimum:
        return None
    for start in range(0, len(left) - minimum + 1):
        window = left[start:start + minimum]
        if window.strip() != window or _PUNCT_ONLY.search(window):
            continue
        if window in right:
            return window
    return None


# ── 统一入口 ──────────────────────────────────────────────────────────────


def run_all(
    blocks,
    *,
    preferences: dict,
    spec: dict,
    gate_cfg: dict,
) -> dict:
    """跑全部检查，返回 {p0, p1, verdict, counts}。

    `gate_cfg` 是 `spec.gate`，此前只有 `requireSectionOpeners` 一项被读到，
    其余五个旋钮（`maxFullwidthBrackets` / `maxBannedHits` / `maxHeadingJumps` /
    `requireTitle` / `minSections`）定义了却没人读 —— 用户改了不生效。这里全部
    接上：**配置项存在就必须有用，否则就是假开关**。
    """
    from wm_common import banned_words, formatting_of  # 延迟导入，避免循环

    banned = banned_words(preferences)
    opener = preferences.get("sectionOpener") if isinstance(preferences.get("sectionOpener"), dict) else {}
    method_cfg = preferences.get("methodChapter") if isinstance(preferences.get("methodChapter"), dict) else {}
    punctuation = preferences.get("punctuation") if isinstance(preferences.get("punctuation"), dict) else {}

    def knob(name: str, default):
        value = gate_cfg.get(name)
        return default if value is None else value

    findings: list[dict] = []

    if knob("requireTitle", True) is not False:
        findings.extend(check_title(blocks, spec.get("title") if isinstance(spec, dict) else None))

    findings.extend(
        check_fullwidth_brackets(
            blocks,
            limit=int(knob("maxFullwidthBrackets", 0) or 0),
            enabled=punctuation.get("halfWidthBracketsOnly") is not None
            and punctuation.get("halfWidthBracketsOnly") is not False,
        )
    )

    banned_findings = check_banned_phrases(blocks, banned)
    max_banned = int(knob("maxBannedHits", 0) or 0)
    if len(banned_findings) > max_banned:
        findings.extend(banned_findings)

    findings.extend(check_heading_jumps(blocks, max_jumps=int(knob("maxHeadingJumps", 0) or 0)))

    findings.extend(check_sections_present(blocks, spec.get("sections") if isinstance(spec, dict) else []))
    findings.extend(check_min_sections(blocks, int(knob("minSections", 0) or 0)))

    findings.extend(
        check_section_openers(
            blocks,
            enabled=opener.get("enabled") is True and gate_cfg.get("requireSectionOpeners") is not False,
            method_exempt=opener.get("methodChapterExempt") is True,
        )
    )
    if method_cfg.get("noConcreteNumbers") is True:
        findings.extend(check_method_numbers(blocks))

    # 结果章与术语两类偏好此前一条都没执行，见 preferences 的 capability 表
    results_cfg = preferences.get("resultsChapter") if isinstance(preferences.get("resultsChapter"), dict) else {}
    findings.extend(check_results_chapter(blocks, spec, results_cfg))
    terminology_cfg = preferences.get("terminology") if isinstance(preferences.get("terminology"), dict) else {}
    findings.extend(check_terminology(blocks, terminology_cfg))

    # 引文与参考文献对齐（GB/T 7714）。单独一层但同一入口，保持"一个 verdict"。
    # 偏好里 style 设成 false 或 "none" 表示这份文档不查引文（比如公文、说明书）。
    citation_cfg = preferences.get("citation") if isinstance(preferences.get("citation"), dict) else {}
    style = citation_cfg.get("style")
    if isinstance(style, str) and style.strip().lower() not in ("", "none", "off", "false"):
        from citations import run_checks as check_citations  # 延迟导入，避免循环

        findings.extend(check_citations(blocks, citation_cfg))

    p0 = [f for f in findings if f["severity"] == "P0"]
    p1 = [f for f in findings if f["severity"] == "P1"]
    return {
        "p0": p0,
        "p1": p1,
        "verdict": "PASS" if not p0 and not p1 else ("BLOCK" if p0 else "WARN"),
        "counts": {"p0": len(p0), "p1": len(p1), "total": len(findings)},
        "formatting": formatting_of(preferences),
    }

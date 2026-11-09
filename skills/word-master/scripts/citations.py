#!/usr/bin/env python3
"""Word Master — 引文与参考文献检查（GB/T 7714 顺序编码制）。

为什么单独成模块
----------------
引文检查需要**跨整篇**核对：正文里的 `[1]` 与文末参考文献表必须一一对应，
不多不少、顺序不乱。这和 `wm_checks` 里那些"逐块看"的规则形状不同，所以单独
放一层，但入口仍然由 `wm_checks.run_all` 统一调用 —— 保持"一套判据、一个 verdict"。

判据（全部 P1，不阻断交付，因为引文风格常由期刊追加要求决定）
--------------------------------------------------------------
| id | 抓什么 | 为什么值得查 |
|---|---|---|
| `citation-not-in-references` | 正文引了 `[5]` 但文末没有第 5 条 | 最典型的漏条，审稿人一眼看到 |
| `reference-not-cited` | 文末有条目但正文从没引用 | 顺序编码制里这是硬伤 |
| `citation-numbering-gap` | 参考文献编号不连续（1,2,4） | 删条目后忘记重排 |
| `citation-out-of-order` | 正文按 [3] → [1] 的倒序首次出现 | 顺序编码制要求按引用先后编号 |
| `reference-shape` | 条目缺少文献类型标识（[J]/[M]/[D]/[C]/[EB/OL] 等） | GB/T 7714 的必备标记 |

刻意不做的
----------
作者名格式（英文姓前名后、缩写点）、卷期页的标点细节、DOI 规范 —— 这些需要完整
解析每条文献的字段，机器判据会大面积误报。留给审阅界面的自由文本通道。

用法
----
    python citations.py --project DIR [--source draft.md]     # 只看结果，不写报告
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

# 正文引用编号：[1] / [1,2] / [1-3] / [1，2] / （1） 不算（圆括号里的数字多是年份）
_CITATION = re.compile(r"\[(\d+(?:\s*[,，\-–—~]\s*\d+)*)\]")

# 参考文献条目的编号：`[1] 张三...` 或 `1. 张三...`
_REFERENCE_HEAD = re.compile(r"^\s*(?:\[(\d+)\]|(\d+)[.、)])\s*(.+)$")

# 文献类型标识（GB/T 7714）
_DOC_TYPE = re.compile(r"\[(?:J|M|D|C|N|R|S|P|G|Z|A|EB|DB|CP|EB/OL|DB/OL|M/OL|J/OL|C/OL)\]")

# 参考文献章节的标题识别词
_REFERENCE_HEADINGS = ("参考文献", "引用文献", "文献", "references", "bibliography")

# 展开 "1-3" 这类区间
_RANGE = re.compile(r"(\d+)\s*[-–—~]\s*(\d+)")


def expand_citation(inner: str) -> list[int]:
    """把 `1,3` / `2-4` 这类串展开成编号列表。"""
    numbers: list[int] = []
    for part in re.split(r"[,，]", inner):
        chunk = part.strip()
        if chunk == "":
            continue
        match = _RANGE.fullmatch(chunk)
        if match is not None:
            start, end = int(match.group(1)), int(match.group(2))
            if start <= end and end - start <= 50:
                numbers.extend(range(start, end + 1))
                continue
            numbers.append(start)
            continue
        if chunk.isdigit():
            numbers.append(int(chunk))
    return numbers


def _is_reference_heading(text: str) -> bool:
    """是否参考文献章节标题。"""
    lowered = text.lower()
    return any(word in lowered for word in _REFERENCE_HEADINGS)


def split_document(blocks) -> tuple[list[dict], list[dict]]:
    """把块序列切成 (正文块, 参考文献块)。

    参考文献章节一旦开始，后面全部算参考文献区 —— 参考文献之后不该再出现正文，
    若出现了（附录之类），按约定仍归入参考文献区但编号解析会自然跳过不合格式的行。
    """
    body: list[dict] = []
    refs: list[dict] = []
    in_refs = False
    for block in blocks:
        if block["kind"] == "heading" and _is_reference_heading(block["text"]):
            in_refs = True
            continue
        if in_refs:
            refs.append(block)
        else:
            body.append(block)
    return body, refs


def collect_citations(body: list[dict]) -> list[dict]:
    """正文里的全部引用，按出现顺序返回 [{number, line, order}]。"""
    hits: list[dict] = []
    order = 0
    for block in body:
        if block["kind"] in ("math", "heading"):
            continue
        for match in _CITATION.finditer(block["text"]):
            for number in expand_citation(match.group(1)):
                hits.append({"number": number, "line": block["line"], "order": order})
                order += 1
    return hits


def collect_references(refs: list[dict]) -> list[dict]:
    """参考文献表里的条目，返回 [{number, line, text}]。"""
    entries: list[dict] = []
    for block in refs:
        for raw_line in block["text"].split("\n"):
            match = _REFERENCE_HEAD.match(raw_line.strip())
            if match is None:
                continue
            number = match.group(1) or match.group(2)
            entries.append({"number": int(number), "line": block["line"], "text": match.group(3).strip()})
    return entries


def run_checks(blocks, cfg: dict | None = None) -> list[dict]:
    """跑全部引文检查，返回 findings。"""
    cfg = cfg if isinstance(cfg, dict) else {}
    style = cfg.get("style") if isinstance(cfg.get("style"), str) else "GB/T 7714"
    body, refs = split_document(blocks)

    # 没有参考文献章节时整项跳过：不是每份文档都有引文
    if not refs:
        return []

    cited = collect_citations(body)
    entries = collect_references(refs)
    findings: list[dict] = []

    entry_numbers = {e["number"] for e in entries}
    cited_numbers = {c["number"] for c in cited}

    for hit in cited:
        if hit["number"] not in entry_numbers:
            findings.append(
                {
                    "id": "citation-not-in-references",
                    "severity": "P1",
                    "line": hit["line"],
                    "message": f"正文引用 [{hit['number']}]，但参考文献表里没有第 {hit['number']} 条",
                    "snippet": f"[{hit['number']}]",
                    "suggestion": "补上该条目，或把正文里的引用编号改成实际存在的条目",
                    "autofix": None,
                }
            )

    for entry in entries:
        if entry["number"] not in cited_numbers:
            findings.append(
                {
                    "id": "reference-not-cited",
                    "severity": "P1",
                    "line": entry["line"],
                    "message": f"参考文献第 {entry['number']} 条在正文中从未被引用",
                    "snippet": entry["text"][:40],
                    "suggestion": "顺序编码制要求每条都在正文出现；不需要的条目删掉并重排编号",
                    "autofix": None,
                }
            )

    # 编号连续性
    numbers = sorted(entry_numbers)
    if numbers:
        expected = list(range(1, numbers[-1] + 1))
        missing = [n for n in expected if n not in entry_numbers]
        if missing:
            findings.append(
                {
                    "id": "citation-numbering-gap",
                    "severity": "P1",
                    "line": entries[0]["line"] if entries else None,
                    "message": "参考文献编号不连续，缺第 " + "、".join(str(n) for n in missing) + " 条",
                    "snippet": f"现有编号：{numbers[0]}–{numbers[-1]}",
                    "suggestion": "删条目后要把后续编号与正文引用一起重排",
                    "autofix": None,
                }
            )

    # 首次引用顺序应递增（顺序编码制）
    seen: list[int] = []
    for hit in cited:
        if hit["number"] not in seen:
            seen.append(hit["number"])
            if len(seen) >= 2 and seen[-1] < seen[-2]:
                findings.append(
                    {
                        "id": "citation-out-of-order",
                        "severity": "P1",
                        "line": hit["line"],
                        "message": f"引用顺序不合{style}：先出现 [{seen[-2]}]，随后是 [{seen[-1]}]",
                        "snippet": f"[{hit['number']}]",
                        "suggestion": "顺序编码制要求按正文首次引用的先后编号，需重排编号与条目顺序",
                        "autofix": None,
                    }
                )
                break  # 只报第一处，避免刷屏

    # 文献类型标识
    for entry in entries:
        if _DOC_TYPE.search(entry["text"]) is not None:
            continue
        findings.append(
            {
                "id": "reference-shape",
                "severity": "P1",
                "line": entry["line"],
                "message": f"参考文献第 {entry['number']} 条缺文献类型标识",
                "snippet": entry["text"][:40],
                "suggestion": "按 GB/T 7714 补 [J] 期刊 / [M] 专著 / [D] 学位论文 / [C] 会议 / [EB/OL] 电子资源",
                "autofix": None,
            }
        )

    return findings


def main(argv: list[str] | None = None) -> int:
    """入口：独立跑一次引文检查（排查用，正常流程由 word_gate 触发）。"""
    import json

    sys.path.insert(0, str(Path(__file__).resolve().parent))
    import draft_model  # noqa: E402

    parser = argparse.ArgumentParser(description="Word Master 引文检查")
    parser.add_argument("--project", required=True)
    parser.add_argument("--source", default="draft.md")
    parser.add_argument("--input", default="")
    args = parser.parse_args(argv)

    project = Path(args.project).expanduser()
    target = project / args.input if args.input else project / args.source
    if not target.is_file():
        print(json.dumps({"ok": False, "message": f"找不到 {target}"}, ensure_ascii=False))
        return 2

    if target.suffix.lower() == ".docx":
        blocks = draft_model.blocks_from_docx(target)
    else:
        blocks = draft_model.blocks_from_markdown(target)

    findings = run_checks(blocks, {"style": "GB/T 7714"})
    print(json.dumps({"ok": True, "checked": str(target), "count": len(findings), "findings": findings},
                     ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

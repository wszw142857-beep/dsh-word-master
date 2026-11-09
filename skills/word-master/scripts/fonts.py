#!/usr/bin/env python3
"""Word Master — 字体清单、检测、安装与获取。

为什么需要这一层
----------------
Word 文档只是**引用**字体名，真正的字形在打开它的机器上。于是出现两类事故：

1. **本机缺字体**：写文档时指定了「仿宋_GB2312」，作者机器上没有，`word_render`
   转 PDF 时静默回退成宋体，用户看到的是"设置没生效"。
2. **交付机缺字体**：作者机器有、收件人机器没有，同一份 docx 在对方那里换脸。

这两个都不是"排版代码写错了"，而是**字体资产没管起来**。本模块把字体当成项目
资产来管：

    list      本机装了哪些字体族（读注册表 + fontTools 解析真实族名）
    check     某几个字体族在不在本机
    install   把 .ttf/.otf/.ttc 装进用户字体目录（免管理员）
    plan      对缺失字体给"怎么拿到"的建议（含可直接执行的搜索/下载指令）

关于"让 agent 自己搜索下载"
---------------------------
本模块**不联网**。它负责识别"缺什么"，并按项目约束给出一份可执行的获取计划；
真正的搜索与下载由调用方（agent）用它的检索与下载能力完成，再回本模块 `install`。

这样分工的理由：字体授权差异很大（思源/Noto 是 OFL 可自由分发，方正/汉仪等商业
字体需要授权），脚本擅自下载会把授权风险静默转嫁给用户。所以 plan 里会带上
**授权提示**，由 agent 转述给用户确认。

用法
----
    python fonts.py list [--cjk] [--json]
    python fonts.py check "宋体" "Times New Roman"
    python fonts.py install <字体文件> [--name 覆盖族名]
    python fonts.py plan --styles spec.json
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

# ── 已知字体族的中英文别名 ────────────────────────────────────────────────
# 用户与文档里说的是中文名（宋体/仿宋），注册表和 OOXML 里是英文族名（SimSun/FangSong）。
# 不做这层映射，"检查宋体装没装"永远查不到。
FAMILY_ALIASES: dict[str, list[str]] = {
    "宋体": ["SimSun", "NSimSun", "Songti SC", "STSong", "Source Han Serif SC"],
    "新宋体": ["NSimSun"],
    "黑体": ["SimHei", "Heiti SC", "STHeiti", "Source Han Sans SC"],
    "微软雅黑": ["Microsoft YaHei", "Microsoft YaHei UI", "PingFang SC"],
    "楷体": ["KaiTi", "Kaiti SC", "STKaiti"],
    "楷体_GB2312": ["KaiTi_GB2312", "KaiTi"],
    "仿宋": ["FangSong", "FangSong_GB2312", "STFangsong"],
    "仿宋_GB2312": ["FangSong_GB2312", "FangSong"],
    "等线": ["DengXian", "DengXian Light"],
    "方正书宋": ["FZShuSong", "方正书宋简体"],
    "方正小标宋": ["FZXiaoBiaoSong", "方正小标宋简体"],
    "华文中宋": ["STZhongsong"],
    "华文楷体": ["STKaiti"],
    "华文宋体": ["STSong"],
    "思源宋体": ["Source Han Serif SC", "Noto Serif CJK SC"],
    "思源黑体": ["Source Han Sans SC", "Noto Sans CJK SC"],
    "Times New Roman": ["Times New Roman"],
    "Arial": ["Arial"],
    "Calibri": ["Calibri"],
    "Cambria": ["Cambria"],
    "Consolas": ["Consolas"],
    "Georgia": ["Georgia"],
    "Garamond": ["Garamond"],
}

# ── 授权分类（只用于提示，不做自动下载判断） ──────────────────────────────
LICENSE_FREE = {
    "思源宋体": "SIL OFL 1.1（可自由使用与再分发）",
    "思源黑体": "SIL OFL 1.1（可自由使用与再分发）",
    "Noto Serif CJK": "SIL OFL 1.1（可自由使用与再分发）",
    "Noto Sans CJK": "SIL OFL 1.1（可自由使用与再分发）",
    "Latin Modern": "GUST Font License（可自由使用）",
}
LICENSE_SYSTEM = {
    "宋体": "随 Windows / Office 授权，随文档分发字体文件需另行确认",
    "黑体": "随 Windows / Office 授权，随文档分发字体文件需另行确认",
    "楷体": "随 Windows / Office 授权，随文档分发字体文件需另行确认",
    "仿宋": "随 Windows / Office 授权，随文档分发字体文件需另行确认",
    "微软雅黑": "随 Windows 授权，仅限本机渲染",
    "等线": "随 Office 授权，仅限本机渲染",
    "Times New Roman": "随 Windows / Office 授权",
    "Arial": "随 Windows / Office 授权",
}
LICENSE_COMMERCIAL = {
    "方正书宋": "商业字体，需向方正字库购买授权",
    "方正小标宋": "商业字体，需向方正字库购买授权",
    "华文中宋": "随 Office 授权，分发给第三方需确认",
    "华文楷体": "随 Office 授权，分发给第三方需确认",
}

FONT_SUFFIXES = (".ttf", ".otf", ".ttc", ".otc", ".woff", ".woff2")

# 注册表里的**样式变体**后缀。这些不是字体族名，而是要合并回族的：
# 注册表按"族 + 变体"逐条登记（`Arial Bold`、`Arial Bold Italic`…），
# 而 OOXML 里要写的是族名 `Arial`。所以做字体选择列表时必须剥掉这些后缀
# 并去重，否则下拉框里会塞满 189 个变体名（实测 325 条里 189 条是变体）。
# 明确属于 CJK 的族名（精确集合 + 前缀）。不能用 "noto s" 这种宽前缀 ——
# 会把 `Noto Sans Arabic` / `Noto Sans Hebrew` 也当成中文字体。
_CJK_FAMILY_EXACT = {
    "SimSun", "NSimSun", "SimHei", "KaiTi", "FangSong", "FangSong_GB2312",
    "KaiTi_GB2312", "Microsoft YaHei", "Microsoft YaHei UI", "DengXian",
    "DengXian Light", "Microsoft JhengHei", "Microsoft JhengHei UI",
    "STSong", "STKaiti", "STZhongsong", "STFangsong", "STHeiti", "STXihei",
    "Source Han Serif SC", "Source Han Sans SC", "Source Han Serif CN",
    "Source Han Sans CN", "Source Han Serif TC", "Source Han Sans TC",
    "Noto Serif CJK SC", "Noto Sans CJK SC", "Noto Serif CJK TC", "Noto Sans CJK TC",
    "Noto Serif CJK JP", "Noto Sans CJK JP", "Songti SC", "Heiti SC", "PingFang SC",
    "Hiragino Sans GB", "Sarasa Mono SC", "Sarasa Gothic SC", "LXGW WenKai",
    "HarmonyOS Sans SC", "Alibaba PuHuiTi", "FZShuSong", "FZXiaoBiaoSong",
}

_CJK_FAMILY_PREFIX = (
    "方正", "华文", "思源", "文泉驿",
    "FZ", "ST", "Source Han", "Noto Serif CJK", "Noto Sans CJK",
)

# 注册表里的**样式变体**后缀。这些不是字体族名，而要合并回族：
# 注册表按"族 + 变体"逐条登记（`Arial Bold`、`Arial Bold Italic`…），
# 而 OOXML 里要写的是族名 `Arial`。所以做字体选择列表时必须剥掉这些后缀
# 并去重，否则下拉框里会塞满 189 个变体名（实测 325 条里 189 条是变体）。
_VARIANT_SUFFIX = re.compile(
    r"\s+(?:"
    r"Bold|Italic|Bold Italic|Italic Bold|"
    r"Light|Light Italic|SemiLight|"
    r"Medium|Medium Italic|SemiBold|Semi Bold|DemiBold|Demi Bold|"
    r"Black|Heavy|Thin|ExtraLight|Extra Light|UltraLight|"
    r"Regular|Normal|Book|Roman|"
    r"Condensed|Narrow|Expanded|Wide|"
    r"Oblique|BoldOblique"
    r")$",
    re.IGNORECASE,
)

# 常见中文字体的中文名映射（供下拉框显示双语标签）。
_CJK_DISPLAY = {
    "SimSun": "宋体",
    "NSimSun": "新宋体",
    "SimHei": "黑体",
    "KaiTi": "楷体",
    "FangSong": "仿宋",
    "Microsoft YaHei": "微软雅黑",
    "Microsoft YaHei UI": "微软雅黑 UI",
    "DengXian": "等线",
    "DengXian Light": "等线 Light",
    "Microsoft JhengHei": "微软正黑体",
    "STSong": "华文宋体",
    "STKaiti": "华文楷体",
    "STZhongsong": "华文中宋",
    "STFangsong": "华文仿宋",
    "STHeiti": "华文黑体",
    "Source Han Serif SC": "思源宋体",
    "Source Han Sans SC": "思源黑体",
    "Noto Serif CJK SC": "Noto 宋体",
    "Noto Sans CJK SC": "Noto 黑体",
}


def family_candidates(*, include_variants: bool = False) -> dict:
    """生成字体选择器的候选清单。

    为什么要单独做一层
    ------------------
    `list_fonts()` 返回的是**注册表登记名**，里面混着大量样式变体
    （`Arial Bold`、`Cambria Bold Italic`…）。直接拿去当下拉选项，用户会看到
    几百个几乎同名的条目，而且选中 `Arial Bold` 写进 docx 后没有任何加粗效果
    —— 因为 OOXML 认的是族名 + `w:b` 属性。

    这里做三件事：
    1. 剥掉样式变体后缀；
    2. 去重并排序；
    3. 给中文字体补上中文显示名（`SimSun → 宋体`），让人能按中文找。

    返回结构按用途分组，前端据此渲染带分组的下拉框。
    """
    info = list_fonts(resolve_files=False)
    raw = info["registeredFamilies"]

    families: set[str] = set()
    for name in raw:
        if include_variants:
            families.add(name)
            continue
        cleaned = name.strip()
        # 反复剥离，处理 "Arial Bold Italic" 这类多段后缀
        for _ in range(3):
            stripped = _VARIANT_SUFFIX.sub("", cleaned).strip()
            if stripped == cleaned:
                break
            cleaned = stripped
        if cleaned:
            families.add(cleaned)

    # 已知的中文字体族优先列出（即使注册表里没有，也让用户看得到缺口）
    known_cjk = list(_CJK_DISPLAY.keys())
    installed_lower = {f.lower() for f in families}

    rows = []
    for family in sorted(families, key=lambda s: (s.lower()[0], s.lower())):
        zh = _CJK_DISPLAY.get(family)
        is_cjk = (
            family in _CJK_FAMILY_EXACT
            or bool(zh)
            or any(family.startswith(p) for p in _CJK_FAMILY_PREFIX)
        )
        rows.append({
            "family": family,
            "label": f"{zh}（{family}）" if zh else family,
            "cjk": is_cjk,
            "installed": True,
        })

    # 补上"常用但本机没装"的中文字体，明确标出来，避免用户在别处拼名字
    for family in known_cjk:
        if family.lower() not in installed_lower:
            rows.append({
                "family": family,
                "label": f"{_CJK_DISPLAY[family]}（{family}）",
                "cjk": True,
                "installed": False,
            })

    rows.sort(key=lambda r: (not r["cjk"], r["family"].lower()))

    return {
        "ok": True,
        "platform": info["platform"],
        "count": len(rows),
        "installedCount": sum(1 for r in rows if r["installed"]),
        "fonts": rows,
        "cjkFonts": [r for r in rows if r["cjk"] and r["installed"]],
        "latinFonts": [r for r in rows if not r["cjk"] and r["installed"]],
        "missingKnown": [r for r in rows if not r["installed"]],
        "note": "label 给界面显示，family 是写进 docx 的精确族名（必须用后者）。",
    }


# ── 检查 ──────────────────────────────────────────────────────────────────


def _registry_fonts() -> list[dict]:
    """读 Windows 注册表里的字体登记项（不做重字体解析）。"""
    rows: list[dict] = []
    if sys.platform != "win32":
        return rows
    try:
        import winreg
    except ImportError:  # pragma: no cover
        return rows

    def _read(root, subkey: str) -> None:
        try:
            key = winreg.OpenKey(root, subkey)
        except OSError:
            return
        count = winreg.QueryInfoKey(key)[1]
        for index in range(count):
            try:
                name, value, _ = winreg.EnumValue(key, index)
            except OSError:
                break
            rows.append({"registered": name, "file": value})

    _read(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts")
    _read(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows NT\CurrentVersion\Fonts")
    return rows


def _font_dirs() -> list[Path]:
    """可能的字体文件目录。"""
    dirs = []
    if sys.platform == "win32":
        dirs.append(Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts")
        local = os.environ.get("LOCALAPPDATA", "")
        if local:
            dirs.append(Path(local) / "Microsoft" / "Windows" / "Fonts")
    else:
        dirs.extend([Path("/usr/share/fonts"), Path("/usr/local/share/fonts"), Path.home() / ".fonts"])
    return [d for d in dirs if d.is_dir()]


def _family_of(path: Path) -> list[str]:
    """用一个字体文件里的真实族名（含 TTC 内的多个字体）。

    为什么不靠文件名猜：注册表里是 `SimSun & NSimSun (TrueType)` 这种拼接名，
    而 OOXML 里要写的是**精确族名** `SimSun`。只有解析 `name` 表才靠得住。
    """
    families: list[str] = []
    try:
        from fontTools.ttLib import TTCollection, TTFont
    except ImportError:  # pragma: no cover - fontTools 是可选依赖
        return families

    try:
        if path.suffix.lower() in (".ttc", ".otc"):
            collection = TTCollection(str(path), lazy=True)
            fonts = list(collection.fonts)
        else:
            fonts = [TTFont(str(path), lazy=True, fontNumber=0)]
    except Exception:  # noqa: BLE001 - 字体损坏/加密时跳过，不让列表整体失败
        return families

    for font in fonts:
        try:
            name_table = font["name"]
        except (KeyError, AttributeError):
            continue
        found = None
        # nameID 16/1 优先，其次 4/6（完整名/PostScript 名）
        for wanted in (16, 1, 4, 6):
            for record in name_table.names:
                if record.nameID != wanted:
                    continue
                try:
                    value = record.toUnicode().strip()
                except Exception:  # noqa: BLE001
                    continue
                if value:
                    found = value
                    break
            if found:
                break
        if found and found not in families:
            families.append(found)
    return families


def list_fonts(*, resolve_files: bool = False) -> dict:
    """列出本机字体。

    `resolve_files=False` 时只给注册表登记名（快）；`True` 时逐个解析真实族名
    （慢，480 个字体约 3~6 秒，但结果是能直接写进 OOXML 的精确族名）。
    """
    registered = _registry_fonts()
    families: dict[str, dict] = {}

    if resolve_files:
        seen: set[str] = set()
        for directory in _font_dirs():
            for path in sorted(directory.iterdir()):
                if path.suffix.lower() not in FONT_SUFFIXES:
                    continue
                if path.name.lower() in seen:
                    continue
                seen.add(path.name.lower())
                for family in _family_of(path):
                    families.setdefault(family, {"family": family, "files": []})["files"].append(str(path))

    cleaned = set()
    for row in registered:
        base = row["registered"]
        for suffix in (" (TrueType)", " (OpenType)", " (TrueType Collection)"):
            base = base.replace(suffix, "")
        # "A & B" 这类拼接名拆开分别登记
        for part in base.split(" & "):
            part = part.strip()
            if part:
                cleaned.add(part)

    return {
        "ok": True,
        "platform": sys.platform,
        "fontDirs": [str(d) for d in _font_dirs()],
        "registeredCount": len(registered),
        "registeredFamilies": sorted(cleaned),
        "resolvedFamilies": sorted(families.keys()),
        "files": families,
        "note": "registeredFamilies 来自注册表登记名；resolvedFamilies 是解析字体文件得到的精确族名。",
    }


# ── 检查 ──────────────────────────────────────────────────────────────────


def candidates_for(name: str) -> list[str]:
    """某个字体名的所有可能族名（含别名）。"""
    stripped = (name or "").strip()
    if stripped == "":
        return []
    out = [stripped]
    for alias in FAMILY_ALIASES.get(stripped, []):
        if alias not in out:
            out.append(alias)
    # 反向查：用户给的是英文族名时，也把中文别名算进来
    for zh, aliases in FAMILY_ALIASES.items():
        if stripped in aliases and zh not in out:
            out.append(zh)
    return out


def check_fonts(names: list[str]) -> dict:
    """检查若干字体族是否可用。

    「可用」的判据是：注册表里有同名族，或别名表里任一别名命中。
    对 Windows 上 `SimSun & NSimSun` 这类拼接登记名做了拆分匹配。
    """
    font_info = list_fonts(resolve_files=False)
    available = {name.lower() for name in font_info["registeredFamilies"]}

    results = []
    for name in names:
        if not isinstance(name, str) or name.strip() == "":
            continue
        wanted = candidates_for(name)
        hit = next((c for c in wanted if c.lower() in available), None)
        results.append(
            {
                "requested": name.strip(),
                "available": hit is not None,
                "matched": hit,
                "tried": wanted,
                "license": license_of(name),
            }
        )

    missing = [r["requested"] for r in results if not r["available"]]
    return {
        "ok": len(missing) == 0,
        "checked": len(results),
        "missing": missing,
        "results": results,
    }


def license_of(name: str) -> str:
    """给一个字体名做授权分类提示（只提示，不判定可用性）。

    匹配要小心：`"宋体"` 是 `"思源宋体"` 的子串，用 `in` 双向包含会把宋体误判成
    OFL 授权。所以先求**精确匹配**，再退到"最长公共族名"的包含匹配，并且要求
    命中名与被查名的长度差不超过 3 个字符（容许「_GB2312」这类后缀）。
    """
    wanted = (name or "").strip()
    if wanted == "":
        return "未知，随文档分发前请确认授权"

    tables = (
        (LICENSE_FREE, "OFL"),
        (LICENSE_SYSTEM, "系统"),
        (LICENSE_COMMERCIAL, "商业"),
    )
    for table, _kind in tables:
        if wanted in table:
            return table[wanted]

    best = None
    for table, _kind in tables:
        for key, value in table.items():
            if key in wanted or wanted in key:
                gap = abs(len(key) - len(wanted))
                if gap <= 3 and (best is None or gap < best[0]):
                    best = (gap, value)
    if best is not None:
        return best[1]
    return "未知，随文档分发前请确认授权"


# ── 安装 ──────────────────────────────────────────────────────────────────


def user_font_dir() -> Path:
    """当前用户的字体目录（免管理员即可写入）。"""
    if sys.platform == "win32":
        local = os.environ.get("LOCALAPPDATA", "")
        if local:
            return Path(local) / "Microsoft" / "Windows" / "Fonts"
    return Path.home() / ".fonts"


def install_font(source: Path, *, name: str | None = None) -> dict:
    """把一个字体文件装进**用户**字体目录并注册。

    为什么装用户目录而不是系统目录
    ------------------------------
    写 `C:\\Windows\\Fonts` 与 `HKLM` 注册表都要管理员权限。装到
    `%LOCALAPPDATA%\\Microsoft\\Windows\\Fonts` + `HKCU` 注册表不需要提权，效果
    一样（当前用户的所有应用都能看到），也更容易撤销。
    """
    if not source.is_file():
        return {"ok": False, "reason": "missing-file", "message": f"找不到 {source}"}
    if source.suffix.lower() not in FONT_SUFFIXES:
        return {"ok": False, "reason": "unsupported", "message": f"不支持的字体格式：{source.suffix}"}

    target_dir = user_font_dir()
    target_dir.mkdir(parents=True, exist_ok=True)
    target = target_dir / source.name
    if target.resolve() != source.resolve():
        shutil.copy2(source, target)

    families = _family_of(target)
    if not families:
        return {
            "ok": False,
            "reason": "unreadable",
            "message": "解析不出字体族名（文件可能损坏或加密）",
            "path": str(target),
        }

    registered = False
    if sys.platform == "win32":
        try:
            import winreg

            key = winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                r"Software\Microsoft\Windows NT\CurrentVersion\Fonts",
                0,
                winreg.KEY_SET_VALUE,
            )
            for family in families:
                winreg.SetValueEx(key, f"{family} (TrueType)", 0, winreg.REG_SZ, str(target))
            winreg.CloseKey(key)
            registered = True
        except OSError as exc:
            return {
                "ok": False,
                "reason": "registry-failed",
                "message": f"文件已复制但注册失败：{exc}",
                "path": str(target),
                "families": families,
            }

    return {
        "ok": True,
        "path": str(target),
        "families": families,
        "registered": registered,
        "note": "已装进用户字体目录。新开的进程立即可见；已开着的 Word/LibreOffice 需重启。",
    }


# ── 获取计划 ──────────────────────────────────────────────────────────────


def plan_for(names: list[str]) -> dict:
    """对缺失字体给出"怎么拿到"的计划（不联网，只产出可执行指令）。

    输出分三类：
    - `systemBundled`：Windows/Office 自带，通常是"这台机器没装 Office"，
      建议装 Office 或在别的机器上渲染；
    - `freeDownload`：OFL 授权可自由下载，给出官方项目的获取方式；
    - `commercial`：商业字体，必须由用户提供或购买，脚本不代取。
    """
    checked = check_fonts(names)
    plan = {"ok": checked["ok"], "missing": [], "available": []}

    for row in checked["results"]:
        if row["available"]:
            plan["available"].append({"requested": row["requested"], "matched": row["matched"]})
            continue

        wanted = row["requested"]
        item = {
            "requested": wanted,
            "license": row["license"],
            "candidates": row["tried"],
        }
        if any(key in wanted for key in ("思源", "Noto")):
            item["how"] = "freeDownload"
            item["advice"] = (
                "思源/Noto 系采用 SIL OFL，可自由下载安装。"
                "官方项目：https://github.com/adobe-fonts/source-han-serif 与 "
                "https://github.com/adobe-fonts/source-han-sans ；"
                "下载后把 .otf/.ttc 交给 word_font action=install。"
            )
        elif wanted in LICENSE_COMMERCIAL:
            item["how"] = "commercial"
            item["advice"] = (
                "商业字体不能由脚本代取。请用户提供字体文件路径，或考虑换成系统自带字族"
                "（如宋体/黑体/仿宋/楷体）。"
            )
        elif wanted in LICENSE_SYSTEM:
            item["how"] = "systemBundled"
            item["advice"] = (
                "这是 Windows/Office 自带字族。本机缺失通常是未安装 Office 或精简版系统，"
                "可装 Office 补齐；也可在偏好里换成已装的替代字族。"
            )
        else:
            item["how"] = "unknown"
            item["advice"] = "未识别来源。请用户提供字体文件，或换用已装字族。"
        plan["missing"].append(item)

    return plan


# ── 入口 ──────────────────────────────────────────────────────────────────


def main(argv: list[str] | None = None) -> int:
    """命令行入口。"""
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        pass

    parser = argparse.ArgumentParser(description="Word Master 字体管理")
    sub = parser.add_subparsers(dest="action", required=True)

    list_p = sub.add_parser("list")
    list_p.add_argument("--cjk", action="store_true", help="只列含中文字形的常见族")
    list_p.add_argument("--resolve", action="store_true", help="解析字体文件取精确族名（慢）")
    list_p.add_argument("--json", action="store_true")

    check_p = sub.add_parser("check")
    check_p.add_argument("names", nargs="+")

    install_p = sub.add_parser("install")
    install_p.add_argument("source")
    install_p.add_argument("--name", default=None)

    plan_p = sub.add_parser("plan")
    plan_p.add_argument("names", nargs="+")

    args = parser.parse_args(argv)

    if args.action == "list":
        info = list_fonts(resolve_files=args.resolve)
        families = info["resolvedFamilies"] if args.resolve else info["registeredFamilies"]
        if args.cjk:
            keywords = ("song", "hei", "kai", "fang", "yahei", "deng", "noto", "source han",
                        "思源", "方正", "华文", "宋", "黑", "楷", "仿")
            families = [f for f in families if any(k in f.lower() for k in keywords)]
        if args.json:
            print(json.dumps({**info, "families": families}, ensure_ascii=False, indent=2))
        else:
            print(f"字体目录：{', '.join(info['fontDirs'])}")
            print(f"共 {len(families)} 个族：")
            for name in families:
                print(f"  {name}")
        return 0

    if args.action == "check":
        result = check_fonts(args.names)
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return 0 if result["ok"] else 4

    if args.action == "install":
        result = install_font(Path(args.source).expanduser(), name=args.name)
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return 0 if result["ok"] else 2

    if args.action == "plan":
        result = plan_for(args.names)
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return 0 if result["ok"] else 4

    return 2


if __name__ == "__main__":
    raise SystemExit(main())

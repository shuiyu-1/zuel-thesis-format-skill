#!/usr/bin/env python3
"""
中南财经政法大学本科生毕业论文（设计）格式合规快速体检脚本
依据：《中南财经政法大学本科生毕业论文（设计）撰写基本规范（2022年6月修订）》
纯 Python 标准库实现，无第三方依赖，支持 .docx / .md / .txt 文件。
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, asdict
from pathlib import Path
from typing import List, Tuple

W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
TWIPS_PER_CM = 566.929133858


@dataclass
class Issue:
    severity: str  # "ERROR" | "WARN" | "INFO"
    category: str
    location: str
    message: str
    snippet: str = ""


def twips_to_cm(twips: int) -> float:
    return round(twips / TWIPS_PER_CM, 2)


def extract_docx_data(path: Path) -> Tuple[List[Tuple[str, str]], List[Issue]]:
    """Extract paragraphs (location, text) and structural checks from a .docx file."""
    paragraphs: List[Tuple[str, str]] = []
    issues: List[Issue] = []

    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        if "word/document.xml" not in names:
            issues.append(Issue("ERROR", "文档结构", str(path.name), "无效的 .docx 文件：缺少 word/document.xml"))
            return paragraphs, issues

        doc_root = ET.fromstring(zf.read("word/document.xml"))

        # 1. Check page size and margins on every sectPr
        sect_prs = doc_root.findall(f".//{W_NS}sectPr")
        if not sect_prs:
            issues.append(Issue("WARN", "页面设置", "document.xml", "未检测到节属性（sectPr），请手动核对 A4 与页边距。"))
        for idx, sect in enumerate(sect_prs, start=1):
            pg_sz = sect.find(f"{W_NS}pgSz")
            if pg_sz is not None:
                w = int(pg_sz.attrib.get(f"{W_NS}w", "0"))
                h = int(pg_sz.attrib.get(f"{W_NS}h", "0"))
                orient = pg_sz.attrib.get(f"{W_NS}orient", "portrait")
                if orient == "landscape" or abs(w - 11906) > 120 or abs(h - 16838) > 120:
                    issues.append(
                        Issue(
                            "ERROR",
                            "页面设置",
                            f"第{idx}节",
                            f"纸张规格非标准 A4 纵向（当前 {twips_to_cm(w)}cm × {twips_to_cm(h)}cm，方向：{orient}；规范要求 A4 纵向 21.0cm × 29.7cm）。",
                        )
                    )
            pg_mar = sect.find(f"{W_NS}pgMar")
            if pg_mar is not None:
                top = int(pg_mar.attrib.get(f"{W_NS}top", "0"))
                bottom = int(pg_mar.attrib.get(f"{W_NS}bottom", "0"))
                left = int(pg_mar.attrib.get(f"{W_NS}left", "0"))
                right = int(pg_mar.attrib.get(f"{W_NS}right", "0"))
                # Target: top 3.0cm (1701), bottom 2.5cm (1417), left 2.5cm (1417), right 2.0cm (1134)
                bad_margins = []
                if abs(top - 1701) > 65:
                    bad_margins.append(f"上={twips_to_cm(top)}cm(应为3.0cm)")
                if abs(bottom - 1417) > 65:
                    bad_margins.append(f"下={twips_to_cm(bottom)}cm(应为2.5cm)")
                if abs(left - 1417) > 65:
                    bad_margins.append(f"左={twips_to_cm(left)}cm(应为2.5cm)")
                if abs(right - 1134) > 65:
                    bad_margins.append(f"右={twips_to_cm(right)}cm(应为2.0cm)")
                if bad_margins:
                    issues.append(
                        Issue(
                            "ERROR",
                            "页边距",
                            f"第{idx}节",
                            "页边距不符合规范（上3cm、下2.5cm、左2.5cm、右2cm）：" + "，".join(bad_margins),
                        )
                    )

        # 2. Check headers
        header_files = sorted(n for n in names if n.startswith("word/header") and n.endswith(".xml"))
        header_texts = []
        for hf in header_files:
            h_root = ET.fromstring(zf.read(hf))
            htext = "".join(t.text or "" for t in h_root.findall(f".//{W_NS}t")).strip()
            if htext:
                header_texts.append(htext)
        if not header_texts:
            issues.append(
                Issue("WARN", "页眉设置", "页眉", "未检测到页眉文字，规范要求非封面页统一标示“中南财经政法大学 XXXX 届本科生毕业论文（设计）”。")
            )
        else:
            matched_header = any(
                re.search(r"中南财经政法大学\s*\d{4}\s*届本科生毕业论文（设计）", ht) for ht in header_texts
            )
            if not matched_header:
                issues.append(
                    Issue(
                        "WARN",
                        "页眉设置",
                        "页眉",
                        f"页眉文字与规范标准格式不完全一致（当前：{header_texts[0]}；应为：中南财经政法大学 XXXX 届本科生毕业论文（设计），届次用阿拉伯数字）。",
                    )
                )

        # 3. Extract body paragraphs & table cells
        body = doc_root.find(f"{W_NS}body")
        if body is not None:
            p_idx = 0
            for elem in body.iter():
                if elem.tag == f"{W_NS}p":
                    text = "".join(t.text or "" for t in elem.findall(f".//{W_NS}t"))
                    if text.strip():
                        p_idx += 1
                        paragraphs.append((f"段落 {p_idx}", text))
                elif elem.tag == f"{W_NS}tc":
                    cell_text = "".join(t.text or "" for t in elem.findall(f".//{W_NS}t")).strip()
                    if cell_text in {"同上", "同左", "同右", "同前"}:
                        issues.append(
                            Issue(
                                "ERROR",
                                "表格规范",
                                "表格单元格",
                                f"表内禁止使用“{cell_text}”代替重复数值，须一一重新填注。",
                                snippet=cell_text,
                            )
                        )

    return paragraphs, issues


def extract_plain_lines(path: Path) -> List[Tuple[str, str]]:
    content = path.read_text(encoding="utf-8-sig")
    return [(f"第 {i} 行", line) for i, line in enumerate(content.splitlines(), start=1) if line.strip()]


def run_text_checks(lines: List[Tuple[str, str]]) -> Tuple[List[Issue], dict]:
    issues: List[Issue] = []

    full_text = "\n".join(text for _, text in lines)
    cjk_count = len(re.findall(r"[\u4e00-\u9fff]", full_text))
    ref_count = 0

    # Regex patterns based strictly on ZUEL 2022 standard
    rules = [
        (
            "ERROR",
            "规范用词（红线）",
            re.compile(r"唯一"),
            "规范明确要求统一使用“惟一”，不得使用“唯一”。",
        ),
        (
            "ERROR",
            "规范用词（红线）",
            re.compile(r"其它"),
            "规范明确要求统一使用“其他”，不得使用“其它”。",
        ),
        (
            "ERROR",
            "规范用词（红线）",
            re.compile(r"人材"),
            "规范明确要求统一使用“人才”，不得使用“人材”。",
        ),
        (
            "ERROR",
            "数字千分位",
            re.compile(r"(?<![A-Za-z0-9.,])\d{1,3}(?:,\d{3})+(?![A-Za-z0-9])"),
            "数码千分位须使用空格（国际标准，如“123 456”），不得使用美式逗号（如“123,456”）。",
        ),
        (
            "ERROR",
            "有效数字与百分比",
            re.compile(r"(?<!%)\b\d+(?:\.\d+)?\s*[～~—\-]\s*\d+(?:\.\d+)?%"),
            "百分比区间有效数字须全部写出（如“5%～8%”），不得省略前项百分号（如“5～8%”）。",
        ),
        (
            "ERROR",
            "字符规范",
            re.compile(r"[０-９]+"),
            "阿拉伯数字一律使用半角字符（如 12345），不得使用全角字符。",
        ),
        (
            "ERROR",
            "图表公式指代",
            re.compile(r"见[上下][表图式]|上式中|[（(]式\s*\d+[）)]中|式[（(]\s*\d+[）)]中"),
            "禁用“见上/下表(图/式)”“上式中”“(式X)中”“式(X)中”；请统一改用“见表X所示”“见图X所示”“见式X所示”“式X中”。",
        ),
        (
            "ERROR",
            "顺序词标点",
            re.compile(r"(?:首先|其次|第一|第二|第三|第四|第五)、"),
            "“首先”“其次”“第一”“第二”等顺序词后不得使用顿号“、”，必须使用逗号“，”。",
        ),
        (
            "WARN",
            "年代规范",
            re.compile(r"本世纪|上世纪"),
            "规范要求避免使用“本世纪”“上世纪”，请改为具体世纪（如“21世纪”“20世纪”）。",
        ),
        (
            "WARN",
            "数区标示",
            re.compile(r"(?<![A-Za-z0-9/])\d+(?:\.\d+)?[—–]\d+(?:\.\d+)?(?!\d)"),
            "数值与时间区间不得使用一字线“—”，应使用波浪线“～”（仅年份区间与参考文献页码可用半角“-”）。",
        ),
    ]

    heading_import_re = re.compile(
        r"^\s*(?:[一二三四五六七八九十]+、|（[一二三四五六七八九十]+）|\d+\.\s*|（\d+）).*(?:详见|见)[表图式]\s*\d+"
    )
    ref_item_re = re.compile(r"^\s*\[\d+\]\s+\S+")

    for loc, text in lines:
        if ref_item_re.match(text):
            ref_count += 1

        if heading_import_re.match(text):
            issues.append(
                Issue(
                    "ERROR",
                    "标题规范",
                    loc,
                    "图表或公式导入语不宜直接用于各级标题中（如“1. XXXX（详见表1）”）。",
                    snippet=text.strip()[:80],
                )
            )

        for severity, category, pattern, msg in rules:
            for match in pattern.finditer(text):
                # Skip reference entries for certain checks like year/page ranges
                if category == "数区标示" and (ref_item_re.match(text) or "GB/T" in text):
                    continue
                start = max(0, match.start() - 12)
                end = min(len(text), match.end() + 12)
                snippet = text[start:end].strip()
                issues.append(Issue(severity, category, loc, msg, snippet=snippet))

    stats = {
        "cjk_char_count": cjk_count,
        "detected_reference_entries": ref_count,
        "total_paragraphs_or_lines": len(lines),
    }

    if cjk_count < 10000:
        issues.append(
            Issue(
                "INFO",
                "字数参考",
                "全文统计",
                f"当前文档汉字总数约 {cjk_count} 字（若为完整毕业论文，正文部分须不少于 10 000 字；若为节选/草稿可忽略）。",
            )
        )
    if 0 < ref_count < 15:
        issues.append(
            Issue(
                "WARN",
                "参考文献数量",
                "参考文献统计",
                f"当前检测到 {ref_count} 条形如 [X] 的参考文献条目，规范要求主要参考文献不少于 15 项（含 ≥5 篇权威期刊、≥2 项外文文献）。",
            )
        )

    return issues, stats


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")

    parser = argparse.ArgumentParser(description="中南财经政法大学本科毕业论文格式合规快速体检")
    parser.add_argument("file", help="待检查的 .docx / .md / .txt 文件路径")
    parser.add_argument("--json", action="store_true", help="以 JSON 格式输出结果")
    parser.add_argument("--max-issues", type=int, default=80, help="默认最多显示的问题条数（默认 80）")
    args = parser.parse_args()

    target = Path(args.file)
    if not target.exists():
        print(f"错误：文件不存在 -> {target}", file=sys.stderr)
        return 2

    ext = target.suffix.lower()
    struct_issues: List[Issue] = []
    if ext == ".docx":
        lines, struct_issues = extract_docx_data(target)
    elif ext in {".md", ".txt", ".markdown"}:
        lines = extract_plain_lines(target)
    else:
        print(f"错误：暂不支持的文件类型 {ext}（仅支持 .docx / .md / .txt）", file=sys.stderr)
        return 2

    text_issues, stats = run_text_checks(lines)
    all_issues = struct_issues + text_issues

    error_count = sum(1 for i in all_issues if i.severity == "ERROR")
    warn_count = sum(1 for i in all_issues if i.severity == "WARN")
    info_count = sum(1 for i in all_issues if i.severity == "INFO")

    if args.json:
        payload = {
            "file": str(target),
            "stats": stats,
            "summary": {"errors": error_count, "warnings": warn_count, "info": info_count},
            "issues": [asdict(i) for i in all_issues[: args.max_issues]],
        }
        print(json.dumps(payload, ensure_ascii=False, indent=2))
        return 0

    print(f"# 中南财经政法大学论文格式体检报告：{target.name}\n")
    print("## 统计概览")
    print(f"- 汉字总数（估算）：{stats['cjk_char_count']} 字")
    print(f"- 检测到参考文献条目（`[X]` 开头）：{stats['detected_reference_entries']} 条")
    print(f"- 检出问题：严重违规（ERROR）{error_count} 处 ｜ 警告（WARN）{warn_count} 处 ｜ 提示（INFO）{info_count} 处\n")

    if not all_issues:
        print("未发现自动规则覆盖范围内的格式违规项。请继续结合 `references/audit-checklist.md` 完成人工终审。")
        return 0

    print("## 问题明细")
    for idx, item in enumerate(all_issues[: args.max_issues], start=1):
        snip = f" ｜ 片段：`{item.snippet}`" if item.snippet else ""
        print(f"{idx}. **[{item.severity}] {item.category}**（{item.location}）：{item.message}{snip}")

    if len(all_issues) > args.max_issues:
        print(f"\n> 仅显示前 {args.max_issues} 条，共 {len(all_issues)} 条；可追加 `--max-issues 200` 查看更多。")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())

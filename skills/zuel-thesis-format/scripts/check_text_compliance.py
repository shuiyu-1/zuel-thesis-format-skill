#!/usr/bin/env python3
"""
中南财经政法大学本科生毕业论文（设计）格式合规快速体检脚本
依据：《中南财经政法大学本科生毕业论文（设计）撰写基本规范（2022年6月修订）》
纯 Python 标准库实现，无第三方依赖，支持 .docx / .md / .txt 文件。
功能：
  1. 页面设置与页边距检查（.docx）
  2. 页眉文案与表内“同上/同左”检查（.docx）
  3. 假标题（无 Word 大纲级别/同字号正文样式）与非规范编号体例（1. / 1.1 / 1.1.1 / 第X章等）自动识别，并输出标题树预览
  4. 高频红线规则检查（异形词、千分位逗号、百分比简写、全角数字、图表公式指代、顺序词顿号等）
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, asdict
from pathlib import Path
from typing import Dict, List, Optional, Tuple

W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
TWIPS_PER_CM = 566.929133858


@dataclass
class Issue:
    severity: str  # "ERROR" | "WARN" | "INFO"
    category: str
    location: str
    message: str
    snippet: str = ""


@dataclass
class ParaMeta:
    location: str
    text: str
    style_id: str = ""
    style_name: str = ""
    outline_lvl: Optional[int] = None  # 0-based (0 = Heading 1)
    font_sz: Optional[int] = None  # half-points (24 = 12pt)
    is_bold: Optional[bool] = None
    keep_next: bool = False
    in_table: bool = False


@dataclass
class HeadingCandidate:
    location: str
    text: str
    detected_kind: str  # e.g. "多级数字(1.1)" / "条次(一、)" / "款次(（一）)" / "章节(第X章)"
    suggested_level: str  # e.g. "一级（条次 / 无题序）" / "二级（款次）" / "三级（项次）"
    word_style: str = ""
    outline_lvl: Optional[int] = None
    is_fake_heading: bool = False
    note: str = ""


def twips_to_cm(twips: int) -> float:
    return round(twips / TWIPS_PER_CM, 2)


def parse_styles_map(zf: zipfile.ZipFile) -> Dict[str, dict]:
    """Parse word/styles.xml to resolve style names, outline levels, keepNext, bold, font size."""
    styles: Dict[str, dict] = {}
    if "word/styles.xml" not in zf.namelist():
        return styles

    root = ET.fromstring(zf.read("word/styles.xml"))
    for st in root.findall(f"{W_NS}style"):
        if st.attrib.get(f"{W_NS}type") != "paragraph":
            continue
        sid = st.attrib.get(f"{W_NS}styleId", "")
        if not sid:
            continue
        name_el = st.find(f"{W_NS}name")
        sname = name_el.attrib.get(f"{W_NS}val", "") if name_el is not None else ""
        based_el = st.find(f"{W_NS}basedOn")
        based_on = based_el.attrib.get(f"{W_NS}val", "") if based_el is not None else ""

        ppr = st.find(f"{W_NS}pPr")
        outline_lvl = None
        keep_next = False
        if ppr is not None:
            ol = ppr.find(f"{W_NS}outlineLvl")
            if ol is not None and f"{W_NS}val" in ol.attrib:
                try:
                    val = int(ol.attrib[f"{W_NS}val"])
                    if 0 <= val <= 8:
                        outline_lvl = val
                except ValueError:
                    pass
            if ppr.find(f"{W_NS}keepNext") is not None:
                keep_next = True

        # Fallback: standard built-in heading names even if outlineLvl omitted
        if outline_lvl is None:
            m = re.match(r"^(?:heading|标题)\s*([1-9])$", sname.strip(), re.IGNORECASE)
            if m:
                outline_lvl = int(m.group(1)) - 1

        rpr = st.find(f"{W_NS}rPr")
        sz = None
        bold = None
        if rpr is not None:
            sz_el = rpr.find(f"{W_NS}sz")
            if sz_el is not None and f"{W_NS}val" in sz_el.attrib:
                try:
                    sz = int(sz_el.attrib[f"{W_NS}val"])
                except ValueError:
                    pass
            b_el = rpr.find(f"{W_NS}b")
            if b_el is not None:
                bval = b_el.attrib.get(f"{W_NS}val", "1")
                bold = bval not in {"0", "false", "False"}

        styles[sid] = {
            "name": sname,
            "basedOn": based_on,
            "outline_lvl": outline_lvl,
            "keep_next": keep_next,
            "sz": sz,
            "bold": bold,
        }

    # Resolve inheritance (up to 5 hops)
    for sid, info in styles.items():
        cur = info.get("basedOn", "")
        hops = 0
        while cur and cur in styles and hops < 5:
            parent = styles[cur]
            if info["outline_lvl"] is None and parent["outline_lvl"] is not None:
                info["outline_lvl"] = parent["outline_lvl"]
            if not info["keep_next"] and parent["keep_next"]:
                info["keep_next"] = True
            if info["sz"] is None and parent["sz"] is not None:
                info["sz"] = parent["sz"]
            if info["bold"] is None and parent["bold"] is not None:
                info["bold"] = parent["bold"]
            cur = parent.get("basedOn", "")
            hops += 1

    return styles


def extract_docx_data(path: Path) -> Tuple[List[ParaMeta], List[Issue]]:
    """Extract paragraph metadata and structural checks from a .docx file."""
    paragraphs: List[ParaMeta] = []
    issues: List[Issue] = []

    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        if "word/document.xml" not in names:
            issues.append(Issue("ERROR", "文档结构", str(path.name), "无效的 .docx 文件：缺少 word/document.xml"))
            return paragraphs, issues

        styles_map = parse_styles_map(zf)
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

        # 3. Extract body paragraphs & table cells with style/outline metadata
        body = doc_root.find(f"{W_NS}body")
        if body is not None:
            p_idx = 0

            def walk(elem: ET.Element, in_table: bool) -> None:
                nonlocal p_idx
                if elem.tag == f"{W_NS}tbl":
                    for child in elem:
                        walk(child, True)
                    return
                if elem.tag == f"{W_NS}tc":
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
                    for child in elem:
                        walk(child, True)
                    return
                if elem.tag == f"{W_NS}p":
                    text = "".join(t.text or "" for t in elem.findall(f".//{W_NS}t"))
                    if text.strip():
                        p_idx += 1
                        ppr = elem.find(f"{W_NS}pPr")
                        sid = ""
                        sname = ""
                        outline_lvl = None
                        keep_next = False
                        sz = None
                        bold = None

                        if ppr is not None:
                            ps = ppr.find(f"{W_NS}pStyle")
                            if ps is not None:
                                sid = ps.attrib.get(f"{W_NS}val", "")
                                if sid in styles_map:
                                    st_info = styles_map[sid]
                                    sname = st_info["name"] or sid
                                    outline_lvl = st_info["outline_lvl"]
                                    keep_next = st_info["keep_next"]
                                    sz = st_info["sz"]
                                    bold = st_info["bold"]
                                else:
                                    sname = sid
                            ol = ppr.find(f"{W_NS}outlineLvl")
                            if ol is not None and f"{W_NS}val" in ol.attrib:
                                try:
                                    val = int(ol.attrib[f"{W_NS}val"])
                                    outline_lvl = val if 0 <= val <= 8 else None
                                except ValueError:
                                    pass
                            if ppr.find(f"{W_NS}keepNext") is not None:
                                keep_next = True

                        # Inspect first non-empty run for direct formatting overrides
                        for r in elem.findall(f"{W_NS}r"):
                            rtext = "".join(t.text or "" for t in r.findall(f"{W_NS}t"))
                            if not rtext.strip():
                                continue
                            rpr = r.find(f"{W_NS}rPr")
                            if rpr is not None:
                                sz_el = rpr.find(f"{W_NS}sz")
                                if sz_el is not None and f"{W_NS}val" in sz_el.attrib:
                                    try:
                                        sz = int(sz_el.attrib[f"{W_NS}val"])
                                    except ValueError:
                                        pass
                                b_el = rpr.find(f"{W_NS}b")
                                if b_el is not None:
                                    bval = b_el.attrib.get(f"{W_NS}val", "1")
                                    bold = bval not in {"0", "false", "False"}
                            break

                        paragraphs.append(
                            ParaMeta(
                                location=f"段落 {p_idx}",
                                text=text,
                                style_id=sid or "Normal",
                                style_name=sname or "Normal",
                                outline_lvl=outline_lvl,
                                font_sz=sz,
                                is_bold=bold,
                                keep_next=keep_next,
                                in_table=in_table,
                            )
                        )
                    return
                for child in elem:
                    walk(child, in_table)

            for child in body:
                walk(child, False)

    return paragraphs, issues


def extract_plain_lines(path: Path) -> List[ParaMeta]:
    content = path.read_text(encoding="utf-8-sig")
    result: List[ParaMeta] = []
    for i, line in enumerate(content.splitlines(), start=1):
        if line.strip():
            # Strip markdown leading # for heading text inspection while recording level
            m = re.match(r"^(#{1,6})\s+(.+)$", line.strip())
            if m:
                lvl = len(m.group(1)) - 1
                result.append(
                    ParaMeta(
                        location=f"第 {i} 行",
                        text=m.group(2),
                        style_id=f"Markdown H{lvl + 1}",
                        style_name=f"Markdown H{lvl + 1}",
                        outline_lvl=lvl,
                    )
                )
            else:
                result.append(ParaMeta(location=f"第 {i} 行", text=line))
    return result


def analyze_headings(paras: List[ParaMeta], is_docx: bool) -> Tuple[List[HeadingCandidate], List[Issue]]:
    """Detect headings, non-standard numbering (1. / 1.1 / 1.1.1 / 第X章), and Word fake headings."""
    candidates: List[HeadingCandidate] = []
    issues: List[Issue] = []

    non_table_paras = [p for p in paras if not p.in_table]

    # Pre-scan: does the document use multi-level Arabic numbering like 1.1 / 2.1?
    has_multilevel_arabic = any(
        re.match(r"^\s*\d+\.\d+(?:\.\d+)*\s*\S+", p.text) and len(p.text.strip()) <= 50
        for p in non_table_paras
    )
    has_cn_level1 = any(
        re.match(r"^\s*[一二三四五六七八九十]+、+\s*\S+", p.text) and len(p.text.strip()) <= 50
        for p in non_table_paras
    )

    re_multi_arabic = re.compile(r"^\s*(\d+(?:\.\d+){1,3})\s*([、.．]?)\s*(\S.*)$")
    re_chapter = re.compile(r"^\s*(第[一二三四五六七八九十百\d]+[章节篇部分])\s*[、.．:：]?\s*(\S.*)$")
    re_cn_l1 = re.compile(r"^\s*([一二三四五六七八九十]+)(、+)\s*(\S.*)$")
    re_cn_l2_full = re.compile(r"^\s*(（[一二三四五六七八九十]+）)\s*([、.．]?)\s*(\S.*)$")
    re_cn_l2_half = re.compile(r"^\s*(\([一二三四五六七八九十]+\))\s*([、.．]?)\s*(\S.*)$")
    re_arabic_dot = re.compile(r"^\s*(\d+)\s*([.．、])\s*(\S.*)$")
    re_cn_l4_full = re.compile(r"^\s*(（\d+）)\s*([、.．]?)\s*(\S.*)$")
    re_cn_l4_half = re.compile(r"^\s*(\(\d+\))\s*([、.．]?)\s*(\S.*)$")
    re_special_l1 = re.compile(
        r"^\s*(?:引\s*论|引\s*言|导\s*论|绪\s*论|结\s*语|结\s*论|总\s*结|主要参考文献|参考文献|附\s*录|致\s*谢|后\s*记|摘\s*要|目\s*录|Abstract)\s*$"
    )
    re_intro_or_concl = re.compile(r"(?:引言|引论|绪论|导论|结语|结论|总结)$")

    sentence_end = ("。", "！", "？", "；", "：", ".", "!", "?", ";")

    for p in non_table_paras:
        stripped = p.text.strip()
        if not stripped or len(stripped) > 48:
            continue
        if stripped.startswith("[") and re.match(r"^\[\d+\]", stripped):
            continue
        # Ignore full sentences unless already marked with Word outlineLvl
        if stripped.endswith(sentence_end) and p.outline_lvl is None:
            continue

        cand: Optional[HeadingCandidate] = None

        # 1. Special standalone Level-1 headings (引言/结语/参考文献等)
        if re_special_l1.match(stripped):
            cand = HeadingCandidate(
                location=p.location,
                text=stripped,
                detected_kind="特殊一级标题",
                suggested_level="一级（无题序，居中）",
                word_style=p.style_name,
                outline_lvl=p.outline_lvl,
            )

        # 2. Multi-level Arabic numbering: 1.1 / 1.1.1 / 1.1.1.1
        elif m := re_multi_arabic.match(stripped):
            num_str, trail_punc, title_body = m.group(1), m.group(2), m.group(3).strip()
            depth = len(num_str.split("."))  # 2 => 1.1, 3 => 1.1.1, 4 => 1.1.1.1
            if depth == 2:
                sug = "二级（款次：（一））"
            elif depth == 3:
                sug = "三级（项次：1. ）"
            else:
                sug = "四级（目次：（1））"
            cand = HeadingCandidate(
                location=p.location,
                text=stripped,
                detected_kind=f"非规范多级编号({num_str})",
                suggested_level=sug,
                word_style=p.style_name,
                outline_lvl=p.outline_lvl,
                note="需转为中南大四级体例",
            )
            issues.append(
                Issue(
                    "ERROR",
                    "非规范标题编号",
                    p.location,
                    f"检测到理工/通用多级编号“{num_str}”，中南大规范要求使用“一、→（一）→1.→（1）”四级编号体系；建议先向用户确认整棵标题树映射后再批量转换。",
                    snippet=stripped,
                )
            )

        # 3. Chapter / Section headings: 第一章 / 第一节
        elif m := re_chapter.match(stripped):
            chap = m.group(1)
            sug = "一级（条次：一、）" if chap.endswith(("章", "篇", "部分")) else "二级（款次：（一））"
            cand = HeadingCandidate(
                location=p.location,
                text=stripped,
                detected_kind=f"非规范章节编号({chap})",
                suggested_level=sug,
                word_style=p.style_name,
                outline_lvl=p.outline_lvl,
                note="需确认是否转为条次/款次",
            )
            issues.append(
                Issue(
                    "WARN",
                    "非规范标题编号",
                    p.location,
                    f"检测到章节式编号“{chap}”，中南大本科规范正文采用“一、→（一）→1.→（1）”四级体系，请向用户确认是否转换。",
                    snippet=stripped,
                )
            )

        # 4. Standard Level 1: 一、xxx (also catches 二、、 typo & 一、引言)
        elif m := re_cn_l1.match(stripped):
            num_cn, duns, title_body = m.group(1), m.group(2), m.group(3).strip()
            note_parts = []
            if len(duns) > 1:
                note_parts.append("多余顿号")
                issues.append(
                    Issue(
                        "ERROR",
                        "标题标点错误",
                        p.location,
                        f"一级标题序号后存在多余顿号（“{num_cn}{duns}”），应仅保留单个顿号“、”。",
                        snippet=stripped,
                    )
                )
            if re_intro_or_concl.search(title_body):
                note_parts.append("规范要求引言/结语不加题序")
                issues.append(
                    Issue(
                        "WARN",
                        "引言/结语题序",
                        p.location,
                        f"“{stripped}”带有题序；中南大规范要求“引　　论”“结　　语”两字间空两格且不加题序，请向用户确认是否去号并顺延主体序号。",
                        snippet=stripped,
                    )
                )
            cand = HeadingCandidate(
                location=p.location,
                text=stripped,
                detected_kind="条次(一、)",
                suggested_level="一级（条次：三号黑体加粗居中）",
                word_style=p.style_name,
                outline_lvl=p.outline_lvl,
                note="；".join(note_parts),
            )

        # 5. Level 2: （一）xxx or half-width (一)xxx
        elif (m := re_cn_l2_full.match(stripped)) or (m := re_cn_l2_half.match(stripped)):
            prefix, trail_punc, title_body = m.group(1), m.group(2), m.group(3).strip()
            note_parts = []
            if prefix.startswith("("):
                note_parts.append("半角括号需改全角")
                issues.append(
                    Issue(
                        "ERROR",
                        "标题标点错误",
                        p.location,
                        f"二级标题（款次）须使用中文全角括号“（一）”，当前为半角括号“{prefix}”。",
                        snippet=stripped,
                    )
                )
            if trail_punc:
                note_parts.append("款次后不应加标点")
                issues.append(
                    Issue(
                        "ERROR",
                        "标题标点错误",
                        p.location,
                        f"二级标题（款次）题序与标题之间不加标点，当前多余“{trail_punc}”。",
                        snippet=stripped,
                    )
                )
            cand = HeadingCandidate(
                location=p.location,
                text=stripped,
                detected_kind="款次(（一）)",
                suggested_level="二级（款次：四号宋体加粗缩进2格）",
                word_style=p.style_name,
                outline_lvl=p.outline_lvl,
                note="；".join(note_parts),
            )

        # 6. Arabic single level: 1. xxx or 1、xxx (could be Level 1 in 1./1.1/1.1.1 doc OR standard Level 3!)
        elif m := re_arabic_dot.match(stripped):
            num_str, sep, title_body = m.group(1), m.group(2), m.group(3).strip()
            # Filter out obvious date or numeric expressions
            if re.match(r"^\d{4}$", num_str):
                continue
            note_parts = []
            if has_multilevel_arabic and not has_cn_level1:
                kind = f"疑似顶层数字编号({num_str}{sep})"
                sug = "一级（条次：一、，待与用户确认）"
                note_parts.append("全文含1.1式编号，疑为一级标题")
                issues.append(
                    Issue(
                        "WARN",
                        "非规范标题编号",
                        p.location,
                        f"全文使用“1. / 1.1 / 1.1.1”编号体系，此处“{num_str}{sep}”疑似一级标题（条次）而非三级（项次），请停下来向用户确认映射关系。",
                        snippet=stripped,
                    )
                )
            else:
                kind = f"项次({num_str}{sep})"
                sug = "三级（项次：小四号宋体加粗缩进2格）"
                if sep == "、":
                    note_parts.append("项次误用顿号")
                    issues.append(
                        Issue(
                            "ERROR",
                            "标题标点错误",
                            p.location,
                            f"三级标题（项次）题序与标题间须用下圆点“.”而非顿号“、”（当前：“{num_str}、”）。",
                            snippet=stripped,
                        )
                    )
            if re_intro_or_concl.search(title_body):
                note_parts.append("规范要求引言/结语不加题序")
            cand = HeadingCandidate(
                location=p.location,
                text=stripped,
                detected_kind=kind,
                suggested_level=sug,
                word_style=p.style_name,
                outline_lvl=p.outline_lvl,
                note="；".join(note_parts),
            )

        # 7. Level 4: （1）xxx or (1)xxx
        elif (m := re_cn_l4_full.match(stripped)) or (m := re_cn_l4_half.match(stripped)):
            prefix, trail_punc, title_body = m.group(1), m.group(2), m.group(3).strip()
            note_parts = []
            if prefix.startswith("("):
                note_parts.append("半角括号需改全角")
            if trail_punc:
                note_parts.append("目次后不应加标点")
                issues.append(
                    Issue(
                        "ERROR",
                        "标题标点错误",
                        p.location,
                        f"四级标题（目次）题序与标题之间不加标点，当前多余“{trail_punc}”。",
                        snippet=stripped,
                    )
                )
            cand = HeadingCandidate(
                location=p.location,
                text=stripped,
                detected_kind="目次(（1）)",
                suggested_level="四级（目次：小四号宋体不加粗缩进2格）",
                word_style=p.style_name,
                outline_lvl=p.outline_lvl,
                note="；".join(note_parts),
            )

        if cand is not None:
            # Check fake heading & keepNext in .docx
            if is_docx:
                if p.outline_lvl is None:
                    cand.is_fake_heading = True
                    sz_str = f"{p.font_sz / 2:.1f}pt" if p.font_sz else "默认字号"
                    cand.note = (cand.note + "；" if cand.note else "") + f"假标题(样式:{p.style_name}, {sz_str}, 无大纲级别)"
                    issues.append(
                        Issue(
                            "ERROR",
                            "假标题（无分级样式）",
                            p.location,
                            f"疑似标题仅使用了普通样式“{p.style_name}”（{sz_str}）且未设置 Word 大纲级别（outlineLvl），无法在导航窗格分层或自动生成目录。",
                            snippet=stripped,
                        )
                    )
                if not p.keep_next:
                    issues.append(
                        Issue(
                            "WARN",
                            "背题风险",
                            p.location,
                            "标题段落未开启“与下段同页（keepNext）”，存在页尾背题风险。",
                            snippet=stripped,
                        )
                    )
            candidates.append(cand)

    return candidates, issues


def run_text_checks(paras: List[ParaMeta]) -> Tuple[List[Issue], dict]:
    issues: List[Issue] = []

    full_text = "\n".join(p.text for p in paras)
    cjk_count = len(re.findall(r"[\u4e00-\u9fff]", full_text))
    ref_count = 0

    rules = [
        ("ERROR", "规范用词（红线）", re.compile(r"唯一"), "规范明确要求统一使用“惟一”，不得使用“唯一”。"),
        ("ERROR", "规范用词（红线）", re.compile(r"其它"), "规范明确要求统一使用“其他”，不得使用“其它”。"),
        ("ERROR", "规范用词（红线）", re.compile(r"人材"), "规范明确要求统一使用“人才”，不得使用“人材”。"),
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
        ("ERROR", "字符规范", re.compile(r"[０-９]+"), "阿拉伯数字一律使用半角字符（如 12345），不得使用全角字符。"),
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
        r"^\s*(?:[一二三四五六七八九十]+、|（[一二三四五六七八九十]+）|\d+(?:\.\d+)*\.?\s*|（\d+）).*(?:详见|见)[表图式]\s*\d+"
    )
    ref_item_re = re.compile(r"^\s*\[\d+\]\s+\S+")

    for p in paras:
        loc, text = p.location, p.text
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
                if category == "数区标示" and (ref_item_re.match(text) or "GB/T" in text):
                    continue
                start = max(0, match.start() - 12)
                end = min(len(text), match.end() + 12)
                snippet = text[start:end].strip()
                issues.append(Issue(severity, category, loc, msg, snippet=snippet))

    stats = {
        "cjk_char_count": cjk_count,
        "detected_reference_entries": ref_count,
        "total_paragraphs_or_lines": len(paras),
    }

    if cjk_count < 10000:
        issues.append(
            Issue(
                "INFO",
                "字数参考",
                "全文统计",
                f"当前文档汉字总数约 {cjk_count} 字（若为完整毕业论文，正文部分须不少于 10 000 字；若为课程论文或草稿可忽略）。",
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
    parser.add_argument("--max-issues", type=int, default=100, help="默认最多显示的问题条数（默认 100）")
    args = parser.parse_args()

    target = Path(args.file)
    if not target.exists():
        print(f"错误：文件不存在 -> {target}", file=sys.stderr)
        return 2

    ext = target.suffix.lower()
    is_docx = ext == ".docx"
    struct_issues: List[Issue] = []
    if is_docx:
        paras, struct_issues = extract_docx_data(target)
    elif ext in {".md", ".txt", ".markdown"}:
        paras = extract_plain_lines(target)
    else:
        print(f"错误：暂不支持的文件类型 {ext}（仅支持 .docx / .md / .txt）", file=sys.stderr)
        return 2

    headings, heading_issues = analyze_headings(paras, is_docx=is_docx)
    text_issues, stats = run_text_checks(paras)
    all_issues = struct_issues + heading_issues + text_issues

    fake_heading_count = sum(1 for h in headings if h.is_fake_heading)
    stats["detected_headings"] = len(headings)
    stats["fake_headings"] = fake_heading_count

    error_count = sum(1 for i in all_issues if i.severity == "ERROR")
    warn_count = sum(1 for i in all_issues if i.severity == "WARN")
    info_count = sum(1 for i in all_issues if i.severity == "INFO")

    if args.json:
        payload = {
            "file": str(target),
            "stats": stats,
            "summary": {"errors": error_count, "warnings": warn_count, "info": info_count},
            "headings": [asdict(h) for h in headings],
            "issues": [asdict(i) for i in all_issues[: args.max_issues]],
        }
        print(json.dumps(payload, ensure_ascii=False, indent=2))
        return 0

    print(f"# 中南财经政法大学论文格式体检报告：{target.name}\n")
    print("## 统计概览")
    print(f"- 汉字总数（估算）：{stats['cjk_char_count']} 字")
    print(f"- 识别到疑似标题：{len(headings)} 处（其中无 Word 大纲级别的“假标题”：{fake_heading_count} 处）")
    print(f"- 检测到参考文献条目（`[X]` 开头）：{stats['detected_reference_entries']} 条")
    print(f"- 检出问题：严重违规（ERROR）{error_count} 处 ｜ 警告（WARN）{warn_count} 处 ｜ 提示（INFO）{info_count} 处\n")

    if headings:
        print("## 识别到的标题树预览（重排前请先与用户核对映射）")
        for idx, h in enumerate(headings, start=1):
            ol_info = f"大纲{h.outline_lvl + 1}级" if h.outline_lvl is not None else "无大纲级别"
            style_tag = f" ｜ Word样式：`{h.word_style}`（{ol_info}）" if is_docx else ""
            note_tag = f" ｜ 备注：{h.note}" if h.note else ""
            print(f"{idx}. `{h.text}`（{h.location}，识别为：{h.detected_kind} → 建议：{h.suggested_level}{style_tag}{note_tag}）")
        print()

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

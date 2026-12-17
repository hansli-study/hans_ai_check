#!/usr/bin/env python3
"""
hans_ai_check: Academic Writing Pre-Submission Self-Audit Tool
Pure Python 3 standard-library script (zero external dependencies).

Inspects .docx, .md, or .txt essays across 4 dimensions aligned with
real university academic integrity review workflows:
  1. Typography, punctuation & invisible Unicode characters
  2. Writing style uniformity, LLM cliché signals & optional baseline drift
  3. Word internal XML style / web-paste residue (e.g. claude-response, Normal (Web))
  4. Mandatory final Word metadata summary (Author, Last Modified By, Created, Modified)
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import math
import os
import re
import statistics
import sys
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

# XML namespaces used in OOXML (.docx)
NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "dc": "http://purl.org/dc/elements/1.1/",
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "dcterms": "http://purl.org/dc/terms/",
    "ep": "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}

# Invisible / non-standard Unicode characters frequently introduced by copy-paste or web UIs
INVISIBLE_CHARS = {
    "\u200b": ("U+200B", "Zero-Width Space (零宽空格)"),
    "\u200c": ("U+200C", "Zero-Width Non-Joiner (零宽非连字符)"),
    "\u200d": ("U+200D", "Zero-Width Joiner (零宽连字符)"),
    "\ufeff": ("U+FEFF", "Byte Order Mark / ZWNBSP (零宽无断空格)"),
    "\u00ad": ("U+00AD", "Soft Hyphen (软连字符)"),
    "\u202f": ("U+202F", "Narrow No-Break Space (窄不间断空格，常见于部分聊天网页输出)"),
    "\u00a0": ("U+00A0", "Non-Breaking Space (不间断空格)"),
    "\u2009": ("U+2009", "Thin Space (窄空格)"),
    "\u200a": ("U+200A", "Hair Space (极细空格)"),
    "\u2060": ("U+2060", "Word Joiner (词连接符)"),
}

# High-risk style IDs, style names, or font names leaked from AI / web UIs into Word styles.xml
SUSPICIOUS_STYLE_PATTERNS = [
    (r"claude[-_\s]?response", "HIGH", "Claude 网页端正文样式类名残留 (font-claude-response / claude-response)"),
    (r"anthropic", "HIGH", "Anthropic / Claude 字体或样式标识残留"),
    (r"chatgpt|openai", "HIGH", "ChatGPT / OpenAI 样式或标识残留"),
    (r"gemini|bard", "HIGH", "Gemini 网页样式或标识残留"),
    (r"perplexity", "HIGH", "Perplexity 网页样式或标识残留"),
    (r"deepseek", "HIGH", "DeepSeek 网页样式或标识残留"),
    (r"normal\s*\(web\)|normalweb", "MEDIUM", "Word 网页粘贴默认样式 Normal (Web)（可能从浏览器富文本直接粘贴）"),
    (r"html\s*preformatted|htmlpreformatted|markdown|prose|katex", "MEDIUM", "网页/Markdown 富文本粘贴样式残留"),
    (r"s[oö]hne|ui-sans-serif|system-ui|-apple-system|inter\b", "LOW", "常见 Web / AI 聊天界面前端字体残留"),
]

# Standard Word built-in style IDs (lowercase) to distinguish custom/imported styles
BUILTIN_STYLE_PREFIXES = (
    "normal",
    "heading",
    "title",
    "subtitle",
    "defaultparagraphfont",
    "tablenormal",
    "nolist",
    "listparagraph",
    "header",
    "footer",
    "footnote",
    "endnote",
    "comment",
    "toc",
    "caption",
    "quote",
    "intensequote",
    "emphasis",
    "strong",
    "hyperlink",
    "followedhyperlink",
    "bodytext",
    "bibliography",
    "no spacing",
    "nospacing",
    "balloon",
    "annotation",
    "pagenumber",
    "linenumber",
)

# Suspicious AI referral / chat URL patterns in document relationships
SUSPICIOUS_URL_PATTERNS = [
    (r"utm_source=chatgpt\.com", "HIGH", "包含 ChatGPT 搜索引流追踪参数 utm_source=chatgpt.com"),
    (r"utm_source=perplexity", "HIGH", "包含 Perplexity 引流追踪参数"),
    (r"https?://(chat\.openai\.com|chatgpt\.com)", "HIGH", "包含 ChatGPT 网页链接"),
    (r"https?://claude\.ai", "HIGH", "包含 Claude 网页链接"),
    (r"https?://gemini\.google\.com", "HIGH", "包含 Gemini 网页链接"),
    (r"https?://www\.perplexity\.ai", "HIGH", "包含 Perplexity 网页链接"),
]

# Common LLM-overused English academic phrases (signals only, never proof)
LLM_CLICHES = [
    "delve into",
    "delves into",
    "delving into",
    "rich tapestry",
    "tapestry of",
    "multifaceted",
    "underscores the importance",
    "serves as a testament",
    "a testament to",
    "pivotal role",
    "it is crucial to note",
    "it is important to note",
    "it is worth noting",
    "in today's rapidly evolving",
    "in an era of",
    "in conclusion, it is evident",
    "foster a deeper understanding",
    "shed light on",
    "nuanced understanding",
    "navigating the complexities",
    "landscape of",
    "paramount importance",
    "holistic approach",
    "seamless integration",
    "not only .* but also",
    "furthermore,",
    "moreover,",
]


def format_iso_time(raw: Optional[str]) -> Tuple[str, Optional[dt.datetime]]:
    """Parse OOXML ISO-8601 timestamp and return display string (UTC + local) and datetime."""
    if not raw or not raw.strip():
        return "(未记录 / Empty)", None
    text = raw.strip()
    try:
        parsed = dt.datetime.fromisoformat(text.replace("Z", "+00:00"))
        if parsed.tzinfo is None:
            parsed = parsed.replace(tzinfo=dt.timezone.utc)
        local_dt = parsed.astimezone()
        tz_name = local_dt.strftime("%z")
        tz_fmt = f"UTC{tz_name[:3]}:{tz_name[3:]}" if len(tz_name) == 5 else tz_name
        display = f"{parsed.strftime('%Y-%m-%d %H:%M:%S UTC')}（本地 {local_dt.strftime('%Y-%m-%d %H:%M:%S')} {tz_fmt}）"
        return display, parsed
    except ValueError:
        return text, None


def read_docx_data(file_path: Path) -> Dict[str, Any]:
    """Extract paragraphs, metadata, styles, fonts, shading, and links from a .docx ZIP archive."""
    if not zipfile.is_zipfile(file_path):
        raise ValueError(f"Not a valid .docx ZIP archive: {file_path}")

    result: Dict[str, Any] = {
        "paragraphs": [],
        "metadata": {},
        "styles_all": [],
        "styles_custom": [],
        "style_usage": Counter(),
        "suspicious_styles": [],
        "fonts_used": Counter(),
        "shading_hits": [],
        "suspicious_links": [],
        "raw_xml_hits": [],
    }

    with zipfile.ZipFile(file_path, "r") as zf:
        names = set(zf.namelist())

        # 1. Core metadata (docProps/core.xml)
        core_meta: Dict[str, Any] = {
            "author": "",
            "last_modified_by": "",
            "created_raw": "",
            "modified_raw": "",
            "revision": "",
            "title": "",
            "last_printed": "",
        }
        if "docProps/core.xml" in names:
            root = ET.fromstring(zf.read("docProps/core.xml"))
            def _get(tag: str) -> str:
                el = root.find(tag, NS)
                return (el.text or "").strip() if el is not None else ""

            core_meta["author"] = _get("dc:creator")
            core_meta["last_modified_by"] = _get("cp:lastModifiedBy")
            core_meta["created_raw"] = _get("dcterms:created")
            core_meta["modified_raw"] = _get("dcterms:modified")
            core_meta["revision"] = _get("cp:revision")
            core_meta["title"] = _get("dc:title")
            core_meta["last_printed"] = _get("cp:lastPrinted")

        # 2. App metadata (docProps/app.xml)
        app_meta: Dict[str, Any] = {
            "application": "",
            "app_version": "",
            "total_time_min": None,
            "words": None,
            "characters": None,
            "pages": None,
            "template": "",
        }
        if "docProps/app.xml" in names:
            root = ET.fromstring(zf.read("docProps/app.xml"))
            # Handle default namespace in app.xml cleanly
            for el in root:
                local = el.tag.split("}")[-1]
                val = (el.text or "").strip()
                if local == "Application":
                    app_meta["application"] = val
                elif local == "AppVersion":
                    app_meta["app_version"] = val
                elif local == "Template":
                    app_meta["template"] = val
                elif local == "TotalTime" and val.isdigit():
                    app_meta["total_time_min"] = int(val)
                elif local == "Words" and val.isdigit():
                    app_meta["words"] = int(val)
                elif local == "Characters" and val.isdigit():
                    app_meta["characters"] = int(val)
                elif local == "Pages" and val.isdigit():
                    app_meta["pages"] = int(val)

        result["metadata"] = {**core_meta, **app_meta}

        # 3. Document body (word/document.xml)
        style_usage: Counter[str] = Counter()
        fonts_used: Counter[str] = Counter()
        shading_hits: List[Dict[str, Any]] = []
        paragraphs: List[str] = []

        if "word/document.xml" in names:
            doc_bytes = zf.read("word/document.xml")
            doc_root = ET.fromstring(doc_bytes)
            w_ns = f"{{{NS['w']}}}"

            for p_idx, p in enumerate(doc_root.iter(f"{w_ns}p"), start=1):
                # Paragraph style
                p_style_el = p.find(f"{w_ns}pPr/{w_ns}pStyle")
                if p_style_el is not None:
                    sid = p_style_el.attrib.get(f"{w_ns}val", "")
                    if sid:
                        style_usage[sid] += 1

                # Paragraph shading
                p_shd = p.find(f"{w_ns}pPr/{w_ns}shd")
                if p_shd is not None:
                    fill = p_shd.attrib.get(f"{w_ns}fill", "").upper()
                    if fill and fill not in ("AUTO", "FFFFFF", "NONE"):
                        shading_hits.append({"paragraph": p_idx, "scope": "paragraph", "fill": f"#{fill}"})

                # Runs: text, run style, font, run shading
                chunks: List[str] = []
                run_shd_recorded = False
                for r in p.iter(f"{w_ns}r"):
                    r_style_el = r.find(f"{w_ns}rPr/{w_ns}rStyle")
                    if r_style_el is not None:
                        rsid = r_style_el.attrib.get(f"{w_ns}val", "")
                        if rsid:
                            style_usage[rsid] += 1

                    r_fonts = r.find(f"{w_ns}rPr/{w_ns}rFonts")
                    if r_fonts is not None:
                        for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
                            fname = r_fonts.attrib.get(f"{w_ns}{attr}", "")
                            if fname:
                                fonts_used[fname] += 1

                    r_shd = r.find(f"{w_ns}rPr/{w_ns}shd")
                    if r_shd is not None and not run_shd_recorded:
                        fill = r_shd.attrib.get(f"{w_ns}fill", "").upper()
                        if fill and fill not in ("AUTO", "FFFFFF", "NONE"):
                            shading_hits.append({"paragraph": p_idx, "scope": "run", "fill": f"#{fill}"})
                            run_shd_recorded = True

                    for child in r:
                        ctag = child.tag.split("}")[-1]
                        if ctag == "t" and child.text:
                            chunks.append(child.text)
                        elif ctag == "tab":
                            chunks.append("\t")
                        elif ctag == "br":
                            chunks.append("\n")

                p_text = "".join(chunks)
                if p_text.strip():
                    paragraphs.append(p_text)

        result["paragraphs"] = paragraphs
        result["style_usage"] = style_usage
        result["fonts_used"] = fonts_used
        result["shading_hits"] = shading_hits

        # 4. Styles inspection (word/styles.xml)
        seen_suspicious = set()
        if "word/styles.xml" in names:
            styles_root = ET.fromstring(zf.read("word/styles.xml"))
            w_ns = f"{{{NS['w']}}}"
            for st in styles_root.findall(f"{w_ns}style"):
                style_id = st.attrib.get(f"{w_ns}styleId", "")
                style_type = st.attrib.get(f"{w_ns}type", "")
                is_custom = st.attrib.get(f"{w_ns}customStyle", "0") == "1"
                name_el = st.find(f"{w_ns}name")
                style_name = name_el.attrib.get(f"{w_ns}val", "") if name_el is not None else ""
                usage = style_usage.get(style_id, 0)

                entry = {
                    "style_id": style_id,
                    "name": style_name,
                    "type": style_type,
                    "custom_flag": is_custom,
                    "usage_count": usage,
                }
                result["styles_all"].append(entry)

                lower_combined = f"{style_id} {style_name}".lower()
                is_builtin = any(lower_combined.strip().startswith(p) for p in BUILTIN_STYLE_PREFIXES)
                if is_custom or not is_builtin:
                    result["styles_custom"].append(entry)

                for pattern, severity, reason in SUSPICIOUS_STYLE_PATTERNS:
                    if re.search(pattern, lower_combined, re.IGNORECASE):
                        key = (style_id, style_name, reason)
                        if key not in seen_suspicious:
                            seen_suspicious.add(key)
                            result["suspicious_styles"].append({
                                "source": "word/styles.xml",
                                "style_id": style_id,
                                "name": style_name,
                                "usage_count": usage,
                                "severity": severity,
                                "reason": reason,
                            })

        # Also check suspicious font names used in document.xml
        for fname, cnt in fonts_used.items():
            for pattern, severity, reason in SUSPICIOUS_STYLE_PATTERNS:
                if re.search(pattern, fname, re.IGNORECASE):
                    key = ("font", fname, reason)
                    if key not in seen_suspicious:
                        seen_suspicious.add(key)
                        result["suspicious_styles"].append({
                            "source": "word/document.xml (font)",
                            "style_id": fname,
                            "name": fname,
                            "usage_count": cnt,
                            "severity": severity,
                            "reason": reason,
                        })

        # Also scan raw XML parts for leaked class tokens (e.g. claude-response in customXml or styles)
        xml_targets = [n for n in names if n.endswith(".xml") and (n.startswith("word/") or n.startswith("customXml/") or n.startswith("docProps/"))]
        raw_token_patterns = [
            (r"(?:font-)?claude-response[-a-z0-9_]*", "HIGH", "发现 Claude 网页端 claude-response 样式/类名残留"),
            (r"data-message-author-role", "HIGH", "发现 ChatGPT DOM 属性残留"),
            (r"python-docx", "MEDIUM", "检测到 python-docx 自动化生成标记"),
        ]
        seen_raw = set()
        for part in xml_targets:
            try:
                content = zf.read(part).decode("utf-8", errors="ignore")
            except Exception:
                continue
            for pat, sev, desc in raw_token_patterns:
                for m in re.finditer(pat, content, re.IGNORECASE):
                    token = m.group(0)
                    key = (part, token.lower())
                    if key not in seen_raw:
                        seen_raw.add(key)
                        result["raw_xml_hits"].append({
                            "xml_part": part,
                            "token": token,
                            "severity": sev,
                            "reason": desc,
                        })

        # 5. Hyperlinks in word/_rels/*.rels
        for rel_part in [n for n in names if n.endswith(".rels")]:
            try:
                rel_root = ET.fromstring(zf.read(rel_part))
            except Exception:
                continue
            for rel_el in rel_root:
                target = rel_el.attrib.get("Target", "")
                if not target:
                    continue
                for pat, sev, reason in SUSPICIOUS_URL_PATTERNS:
                    if re.search(pat, target, re.IGNORECASE):
                        result["suspicious_links"].append({
                            "part": rel_part,
                            "url": target,
                            "severity": sev,
                            "reason": reason,
                        })

    return result


def read_text_file(file_path: Path) -> List[str]:
    text = file_path.read_text(encoding="utf-8", errors="replace")
    return [p.strip() for p in re.split(r"\n\s*\n", text) if p.strip()]


def snippet_around(text: str, pos: int, width: int = 28) -> str:
    start = max(0, pos - width)
    end = min(len(text), pos + width)
    s = text[start:end].replace("\n", " ").strip()
    if start > 0:
        s = "…" + s
    if end < len(text):
        s = s + "…"
    return s


def analyze_typography(paragraphs: List[str]) -> Dict[str, Any]:
    full_text = "\n".join(paragraphs)
    words = re.findall(r"[A-Za-z0-9]+(?:['’][A-Za-z0-9]+)*", full_text)
    word_count = len(words)
    cjk_count = len(re.findall(r"[\u4e00-\u9fff]", full_text))
    denom_k = max(word_count / 1000.0, 0.1)

    em_dashes: List[Dict[str, Any]] = []
    en_dashes: List[Dict[str, Any]] = []
    curly_apostrophes = 0
    straight_apostrophes = 0
    curly_quotes = 0
    straight_quotes = 0
    invisible_counts: Counter[str] = Counter()
    invisible_samples: List[Dict[str, Any]] = []

    for idx, p in enumerate(paragraphs, start=1):
        for m in re.finditer("\u2014", p):
            em_dashes.append({"paragraph": idx, "snippet": snippet_around(p, m.start())})
        for m in re.finditer("\u2013", p):
            en_dashes.append({"paragraph": idx, "snippet": snippet_around(p, m.start())})

        curly_apostrophes += p.count("\u2019")
        straight_apostrophes += p.count("'")
        curly_quotes += p.count("\u201c") + p.count("\u201d")
        straight_quotes += p.count('"')

        for ch, (code, label) in INVISIBLE_CHARS.items():
            cnt = p.count(ch)
            if cnt > 0:
                invisible_counts[f"{code} {label}"] += cnt
                if len(invisible_samples) < 15:
                    pos = p.find(ch)
                    invisible_samples.append({
                        "paragraph": idx,
                        "char": f"{code} {label}",
                        "count_in_para": cnt,
                        "snippet": snippet_around(p, pos),
                    })

    apostrophe_mixed = curly_apostrophes > 0 and straight_apostrophes > 0
    quote_mixed = curly_quotes > 0 and straight_quotes > 0
    em_per_1k = round(len(em_dashes) / denom_k, 2) if word_count >= 50 else len(em_dashes)

    return {
        "word_count_en": word_count,
        "char_count_cjk": cjk_count,
        "em_dash_count": len(em_dashes),
        "em_dash_per_1k_words": em_per_1k,
        "em_dash_samples": em_dashes[:10],
        "en_dash_count": len(en_dashes),
        "en_dash_samples": en_dashes[:8],
        "curly_apostrophe_count": curly_apostrophes,
        "straight_apostrophe_count": straight_apostrophes,
        "apostrophe_mixed": apostrophe_mixed,
        "curly_quote_count": curly_quotes,
        "straight_quote_count": straight_quotes,
        "quote_mixed": quote_mixed,
        "invisible_counts": dict(invisible_counts),
        "invisible_samples": invisible_samples,
    }


def analyze_style(paragraphs: List[str]) -> Dict[str, Any]:
    full_text = "\n".join(paragraphs)
    # Split sentences conservatively
    raw_sents = re.split(r"(?<=[.!?。！？])\s+", full_text)
    sent_lengths = []
    for s in raw_sents:
        w = re.findall(r"[A-Za-z0-9]+(?:['’][A-Za-z0-9]+)*", s)
        if len(w) >= 3:
            sent_lengths.append(len(w))

    mean_len = round(statistics.mean(sent_lengths), 2) if sent_lengths else 0.0
    std_len = round(statistics.stdev(sent_lengths), 2) if len(sent_lengths) >= 2 else 0.0
    cv_len = round(std_len / mean_len, 2) if mean_len > 0 else 0.0

    # Lexical diversity (MTLD proxy: unique/total on normalized tokens)
    tokens = [t.lower() for t in re.findall(r"[A-Za-z]{2,}", full_text)]
    long_word_ratio = round(sum(1 for t in tokens if len(t) >= 8) / max(len(tokens), 1), 3)
    ttr = round(len(set(tokens)) / max(len(tokens), 1), 3)

    cliche_hits: List[Dict[str, Any]] = []
    cliche_counter: Counter[str] = Counter()
    for idx, p in enumerate(paragraphs, start=1):
        for phrase in LLM_CLICHES:
            for m in re.finditer(phrase, p, re.IGNORECASE):
                matched = m.group(0)
                cliche_counter[phrase] += 1
                if len(cliche_hits) < 20:
                    cliche_hits.append({
                        "paragraph": idx,
                        "phrase": matched,
                        "snippet": snippet_around(p, m.start()),
                    })

    return {
        "paragraph_count": len(paragraphs),
        "sentence_count": len(sent_lengths),
        "avg_sentence_words": mean_len,
        "std_sentence_words": std_len,
        "sentence_cv": cv_len,
        "long_word_ratio_8plus": long_word_ratio,
        "type_token_ratio": ttr,
        "cliche_total_hits": sum(cliche_counter.values()),
        "cliche_breakdown": dict(cliche_counter.most_common(12)),
        "cliche_samples": cliche_hits,
    }


def evaluate_metadata_risks(meta: Dict[str, Any], actual_word_count: int) -> Tuple[Dict[str, str], List[Dict[str, str]]]:
    author = meta.get("author") or ""
    last_mod = meta.get("last_modified_by") or ""
    created_disp, created_dt = format_iso_time(meta.get("created_raw"))
    modified_disp, modified_dt = format_iso_time(meta.get("modified_raw"))
    revision = meta.get("revision") or ""
    total_time = meta.get("total_time_min")
    app = meta.get("application") or ""
    app_ver = meta.get("app_version") or ""
    doc_words = meta.get("words")

    formatted = {
        "author": author if author else "(未记录 / Empty)",
        "last_modified_by": last_mod if last_mod else "(未记录 / Empty)",
        "created": created_disp,
        "modified": modified_disp,
        "revision": revision if revision else "(未记录 / Empty)",
        "total_time_min": f"{total_time} 分钟" if total_time is not None else "(未记录 / Empty)",
        "application": f"{app} {app_ver}".strip() if app else "(未记录 / Empty)",
        "doc_words": str(doc_words) if doc_words is not None else "(未记录 / Empty)",
    }

    flags: List[Dict[str, str]] = []

    if not author:
        flags.append({"severity": "MEDIUM", "message": "文档「作者」为空（可能经网页导出、脚本生成或人为清空元数据）。"})
    if author and last_mod and author.strip().lower() != last_mod.strip().lower():
        flags.append({
            "severity": "HIGH",
            "message": f"「作者」({author}) 与「最后修改者」({last_mod}) 不一致——常见于他人代改、套用他人空白模板或跨设备/跨账号传输，提交前请核实原因并留好写作过程证明。",
        })

    if created_dt and modified_dt:
        span_min = (modified_dt - created_dt).total_seconds() / 60.0
        if span_min < 0:
            flags.append({"severity": "MEDIUM", "message": "「修改时间」早于「创建时间」，存在系统时钟偏差或元数据异常。"})
        elif span_min <= 10 and actual_word_count >= 500:
            flags.append({
                "severity": "HIGH",
                "message": f"「创建时间」与「修改时间」仅间隔 {span_min:.1f} 分钟，但正文已有约 {actual_word_count} 词——典型「在别处写完一把复制进空白 Word」特征，易在调查中被质疑缺少写作过程！",
            })

    if total_time is not None and actual_word_count >= 500 and total_time <= 10:
        flags.append({
            "severity": "HIGH",
            "message": f"文档记录的总编辑时长仅 {total_time} 分钟，与约 {actual_word_count} 词的篇幅严重不匹配。",
        })

    if revision.isdigit() and int(revision) <= 1 and actual_word_count >= 500:
        flags.append({
            "severity": "MEDIUM",
            "message": f"修订次数仅为 {revision} 次（单次保存成稿），建议保留带完整版本历史的 Google Docs / Word 云文档记录。",
        })

    if app and any(k in app.lower() for k in ("python", "pandoc", "libreoffice", "wps")):
        sev = "MEDIUM" if "python" in app.lower() or "pandoc" in app.lower() else "INFO"
        flags.append({
            "severity": sev,
            "message": f"生成软件记录为 `{app}`（非标准桌面版 Microsoft Word）。若确为工具转换/导出，请留存原始写作草稿。",
        })

    return formatted, flags


def compare_baseline(main_typo: Dict[str, Any], main_style: Dict[str, Any], base_typo: Dict[str, Any], base_style: Dict[str, Any]) -> List[str]:
    notes: List[str] = []
    delta_sent = main_style["avg_sentence_words"] - base_style["avg_sentence_words"]
    if abs(delta_sent) >= 5.0:
        notes.append(f"平均句长变化明显：本次 {main_style['avg_sentence_words']} 词 vs 历史基线 {base_style['avg_sentence_words']} 词（差值 {delta_sent:+.1f} 词）。")

    delta_long = main_style["long_word_ratio_8plus"] - base_style["long_word_ratio_8plus"]
    if delta_long >= 0.05:
        notes.append(f"8 字母以上长词占比跃升：本次 {main_style['long_word_ratio_8plus']*100:.1f}% vs 历史基线 {base_style['long_word_ratio_8plus']*100:.1f}%。")

    delta_em = main_typo["em_dash_per_1k_words"] - base_typo["em_dash_per_1k_words"]
    if delta_em >= 3.0:
        notes.append(f"em dash (—) 密度显著上升：本次 {main_typo['em_dash_per_1k_words']}/千词 vs 历史基线 {base_typo['em_dash_per_1k_words']}/千词。")

    if not notes:
        notes.append("与你提供的历史作业基线相比，平均句长、词汇复杂度与破折号密度均未出现明显断层跳变。")
    return notes


def render_markdown_report(report: Dict[str, Any]) -> str:
    lines: List[str] = []
    finfo = report["file"]
    typo = report["step1_typography"]
    style = report["step2_style"]
    xml_audit = report.get("step3_docx_xml")
    meta_out = report.get("step4_word_metadata")

    lines.append(f"# 作业提交前 AI 痕迹与底层记录自查报告")
    lines.append("")
    lines.append(f"- **待检文件**：`{finfo['name']}`（类型：`{finfo['ext']}`，英文词数约 `{typo['word_count_en']}`，中文字符数 `{typo['char_count_cjk']}`）")
    lines.append(f"- **合规声明**：本报告用于交作业前自查容易被误判的格式/底层风险并完善写作过程留证；标点、文风或单一指标**均不等于学术不端定罪证据**。")
    lines.append("")

    # Step 1
    lines.append("## 一、标点符号与隐藏字符体检（大白话解读 · 需核实来源）")
    lines.append("")
    lines.append(f"- **长破折号（`—`）**：`{typo['em_dash_count']}` 处（约 `{typo['em_dash_per_1k_words']}` 处 / 千词）" + (" → **⚠️ 高频出现！普通英文键盘直接打不出长破折号，很多时候是 AI 生成，请核实是否为 Word 自动转换**" if typo["em_dash_count"] >= 3 else ""))
    lines.append(f"- **短破折号 / 连接号（`–`）**：`{typo['en_dash_count']}` 处（对比键盘手打普通短横杠 `-`）")
    lines.append(
        f"- **弯撇号与直撇号**：印刷体弯撇号 `’` `{typo['curly_apostrophe_count']}` 处 ｜ 键盘直撇号 `'` `{typo['straight_apostrophe_count']}` 处"
        + (" → **⚠️ 检测到弯/直撇号混用**（常见于不同软件或网页之间复制拼接，建议核实并统一）" if typo["apostrophe_mixed"] else " → 格式统一")
    )
    lines.append(
        f"- **弯引号与直引号**：弯引号 `“”` `{typo['curly_quote_count']}` 处 ｜ 直引号 `\"\"` `{typo['straight_quote_count']}` 处"
        + (" → **⚠️ 检测到弯/直引号混用**" if typo["quote_mixed"] else " → 格式统一")
    )
    if typo["invisible_counts"]:
        lines.append("- **⚠️ 检测到隐藏 / 非常规空白字符**：")
        for k, v in typo["invisible_counts"].items():
            lines.append(f"  - `{k}`：`{v}` 处")
    else:
        lines.append("- **隐藏 / 非常规空白字符**：未检出（正常）")

    lines.append("")
    lines.append("> **为什么要核实这些标点？** 普通英文键盘和常规输入法上没有「长破折号（`—`）」按键，手打一般只有普通短横杠（`-`），而主流 AI 写英文论文时特别爱大量使用长破折号。不过 Microsoft Word 和 Google Docs 的自动排版功能也会把连敲两个短横杠自动转成长破折号、把直撇号自动转成弯撇号。因此单凭标点不能直接定罪，但交作业前务必核实每一处长破折号和弯/直混用的来源，避免无谓怀疑。")
    lines.append("")

    if typo["em_dash_samples"]:
        lines.append("**长破折号（`—`）位置抽样（前 5 处）**：")
        for s in typo["em_dash_samples"][:5]:
            lines.append(f"- 第 {s['paragraph']} 段：`{s['snippet']}`")
        lines.append("")

    # Step 2
    lines.append("## 二、语言风格与结构均匀度扫描（非直接证据，须结合既往水平判断）")
    lines.append("")
    lines.append(f"- **段落数**：`{style['paragraph_count']}` ｜ **句子数**：`{style['sentence_count']}`")
    lines.append(f"- **平均句长**：`{style['avg_sentence_words']}` 词 ｜ **句长标准差**：`{style['std_sentence_words']}` ｜ **变异系数（CV）**：`{style['sentence_cv']}`" + ("（偏低，句式长度较均匀）" if 0 < style["sentence_cv"] < 0.35 and style["sentence_count"] >= 10 else ""))
    lines.append(f"- **长词占比（≥8字母）**：`{style['long_word_ratio_8plus']*100:.1f}%` ｜ **高频套话命中**：`{style['cliche_total_hits']}` 次")
    if style["cliche_breakdown"]:
        lines.append("- **常见 AI 高频学术表达命中分布**：" + "、".join(f"`{k}` ({v})" for k, v in style["cliche_breakdown"].items()))
    if report.get("baseline_comparison"):
        lines.append("- **与本人历史作业基线对比**：")
        for note in report["baseline_comparison"]:
            lines.append(f"  - {note}")
    lines.append("")
    lines.append("> **审查边界提示**：语言风格显得成熟或工整同样**不是直接证据**，必须结合本人以往写作水平、草稿、修改记录及实际写作过程综合判断。")
    lines.append("")

    # Step 3
    lines.append("## 三、Word 底层样式表与网页复制残留体检（高危穿帮点）")
    lines.append("")
    if xml_audit is None:
        lines.append("- 当前输入为纯文本/Markdown 文件，无法检查 Word `.docx` 底层样式与元数据。强烈建议上传最终准备提交的 **`.docx` 原文件** 复检。")
    else:
        if xml_audit["suspicious_styles"] or xml_audit["raw_xml_hits"]:
            lines.append("- **🚨 发现疑似 AI / 网页粘贴样式或 XML 残留**：")
            for hit in xml_audit["suspicious_styles"]:
                lines.append(f"  - `[{hit['severity']}]` `{hit['source']}` → 样式/字体 `{hit['style_id']}`（名称：`{hit['name']}`，正文引用 `{hit['usage_count']}` 次）：{hit['reason']}")
            for hit in xml_audit["raw_xml_hits"]:
                lines.append(f"  - `[{hit['severity']}]` `{hit['xml_part']}` → 命中 `{hit['token']}`：{hit['reason']}")
        else:
            lines.append("- **高危 AI / 网页样式黑名单扫描（含 `claude-response`、`Normal (Web)` 等）**：未检出异常（通过）")

        if xml_audit["suspicious_links"]:
            lines.append("- **🚨 发现疑似 AI 来源或追踪超链接**：")
            for lk in xml_audit["suspicious_links"]:
                lines.append(f"  - `[{lk['severity']}]` `{lk['url']}`（{lk['reason']}）")
        else:
            lines.append("- **超链接 AI 追踪参数扫描（如 `utm_source=chatgpt.com`）**：未检出异常（通过）")

        if xml_audit["shading_hits"]:
            lines.append(f"- **⚠️ 检测到非白底色块/底纹残留（`<w:shd>`）**：共 `{len(xml_audit['shading_hits'])}` 处（示例：第 {xml_audit['shading_hits'][0]['paragraph']} 段 `{xml_audit['shading_hits'][0]['fill']}`），若非刻意做表格/高亮，可能是网页聊天气泡底色带入。")
        else:
            lines.append("- **异常底纹/背景色块残留**：未检出（通过）")

        if xml_audit["styles_custom"]:
            shown = xml_audit["styles_custom"][:15]
            lines.append(f"- **文档内全部非标准/自定义样式清单（共 {len(xml_audit['styles_custom'])} 项，展示前 {len(shown)} 项）**：")
            for st in shown:
                lines.append(f"  - `styleId={st['style_id']}` ｜ `name={st['name']}` ｜ `type={st['type']}` ｜ 正文使用 `{st['usage_count']}` 次")
        else:
            lines.append("- **非标准/自定义样式**：无")
    lines.append("")

    # Step 4: Mandatory final Word metadata output
    lines.append("## 四、Word 文件元数据体检结果（核心必查四项）")
    lines.append("")
    if meta_out is None:
        lines.append("- 当前非 `.docx` 文件，无 Word 元数据。请传入 `.docx` 原文件以提取作者、最后修改者、创建时间与修改时间。")
    else:
        fields = meta_out["fields"]
        lines.append("| 元数据项目 | 提取结果 | 来源 XML 字段 |")
        lines.append("|---|---|---|")
        lines.append(f"| **作者（Author）** | `{fields['author']}` | `docProps/core.xml → dc:creator` |")
        lines.append(f"| **最后修改者（Last Modified By）** | `{fields['last_modified_by']}` | `docProps/core.xml → cp:lastModifiedBy` |")
        lines.append(f"| **文件创建时间（Created）** | `{fields['created']}` | `docProps/core.xml → dcterms:created` |")
        lines.append(f"| **文件修改时间（Modified）** | `{fields['modified']}` | `docProps/core.xml → dcterms:modified` |")
        lines.append(f"| 修订次数（Revision） | `{fields['revision']}` | `docProps/core.xml → cp:revision` |")
        lines.append(f"| 总编辑时长（TotalTime） | `{fields['total_time_min']}` | `docProps/app.xml → TotalTime` |")
        lines.append(f"| 生成软件（Application） | `{fields['application']}` | `docProps/app.xml → Application` |")
        lines.append(f"| 文档统计字数（Words） | `{fields['doc_words']}` | `docProps/app.xml → Words` |")
        lines.append("")
        if meta_out["flags"]:
            lines.append("**元数据风险提示**：")
            for fl in meta_out["flags"]:
                lines.append(f"- `[{fl['severity']}]` {fl['message']}")
        else:
            lines.append("- **元数据逻辑体检**：未发现明显时间/作者冲突（仍建议同步留存云文档完整版本历史）。")

    lines.append("")
    lines.append("---")
    lines.append("## 五、提交前写作过程留证清单（应对潜在约谈 / Turnitin 复核）")
    lines.append("")
    lines.append("1. **保留云端版本历史**：尽量在 Google Docs / OneDrive Word Online 中持续写作与修改，避免在外部写完后整篇粘贴进空白 `.docx`。")
    lines.append("2. **保存阶段性过程材料**：大纲、读书笔记、文献 PDF 批注、早期草稿（v1/v2）和修改截图。")
    lines.append("3. **逐条核验参考文献**：确认每一条文内引用与文末 Reference List 的作者、年份、篇名和 DOI 真实存在且与正文观点一致。")
    lines.append("4. **理解 Turnitin 官方口径**：Turnitin AI 报告只是提示指标（indicator）而非定罪证据，1%–19% 区间官方仅显示 `*` 且不高亮；若收到调查邮件，先逐条核实指控依据，切勿慌乱认罪。")
    return "\n".join(lines)


def run_audit(file_path: Path, baseline_path: Optional[Path] = None) -> Dict[str, Any]:
    ext = file_path.suffix.lower()
    docx_data = None
    if ext == ".docx":
        docx_data = read_docx_data(file_path)
        paragraphs = docx_data["paragraphs"]
    elif ext in (".txt", ".md", ".markdown"):
        paragraphs = read_text_file(file_path)
    else:
        raise ValueError(f"Unsupported file type: {ext}. Use .docx, .md, or .txt.")

    typo = analyze_typography(paragraphs)
    style = analyze_style(paragraphs)

    report: Dict[str, Any] = {
        "file": {"name": file_path.name, "path": str(file_path), "ext": ext},
        "step1_typography": typo,
        "step2_style": style,
        "step3_docx_xml": None,
        "step4_word_metadata": None,
        "baseline_comparison": None,
    }

    if docx_data is not None:
        report["step3_docx_xml"] = {
            "suspicious_styles": docx_data["suspicious_styles"],
            "raw_xml_hits": docx_data["raw_xml_hits"],
            "suspicious_links": docx_data["suspicious_links"],
            "shading_hits": docx_data["shading_hits"],
            "styles_custom": docx_data["styles_custom"],
            "fonts_top10": docx_data["fonts_used"].most_common(10),
        }
        fields, flags = evaluate_metadata_risks(docx_data["metadata"], typo["word_count_en"])
        report["step4_word_metadata"] = {
            "raw": docx_data["metadata"],
            "fields": fields,
            "flags": flags,
        }

    if baseline_path is not None:
        bext = baseline_path.suffix.lower()
        b_paras = read_docx_data(baseline_path)["paragraphs"] if bext == ".docx" else read_text_file(baseline_path)
        report["baseline_comparison"] = compare_baseline(typo, style, analyze_typography(b_paras), analyze_style(b_paras))

    return report


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Pre-submission academic writing self-audit (typography, style, Word XML styles & metadata)."
    )
    parser.add_argument("file", help="Path to essay file (.docx, .md, or .txt)")
    parser.add_argument("--baseline", help="Optional path to a previous essay written by the same student for style comparison")
    parser.add_argument("--json", action="store_true", dest="as_json", help="Output raw JSON instead of Markdown")
    parser.add_argument("--output", "-o", help="Optional path to save the report")
    args = parser.parse_args()

    target = Path(args.file).expanduser().resolve()
    if not target.exists():
        print(f"Error: File not found: {target}", file=sys.stderr)
        return 1

    baseline = Path(args.baseline).expanduser().resolve() if args.baseline else None
    if baseline and not baseline.exists():
        print(f"Error: Baseline file not found: {baseline}", file=sys.stderr)
        return 1

    try:
        report = run_audit(target, baseline)
    except Exception as exc:
        print(f"Error analyzing file: {exc}", file=sys.stderr)
        return 1

    output_text = json.dumps(report, ensure_ascii=False, indent=2) if args.as_json else render_markdown_report(report)

    if args.output:
        Path(args.output).write_text(output_text, encoding="utf-8")
        print(f"Report written to {args.output}")
    else:
        print(output_text)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

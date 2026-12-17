#!/usr/bin/env python3
"""
verify_references.py — Extract DOIs and URLs from an essay (.docx/.md/.txt)
and optionally verify DOIs against the public Crossref REST API.
Pure Python 3 standard-library script (zero external dependencies).
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any, Dict, List

DOI_RE = re.compile(r"\b(10\.\d{4,9}/[-._;()/:A-Za-z0-9]+)\b")
URL_RE = re.compile(r"https?://[^\s<>)\"']+")
W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def extract_text(path: Path) -> str:
    ext = path.suffix.lower()
    if ext == ".docx":
        with zipfile.ZipFile(path, "r") as zf:
            parts: List[str] = []
            if "word/document.xml" in zf.namelist():
                root = ET.fromstring(zf.read("word/document.xml"))
                for p in root.iter(f"{W_NS}p"):
                    chunks = [t.text for t in p.iter(f"{W_NS}t") if t.text]
                    if chunks:
                        parts.append("".join(chunks))
            for rel_name in [n for n in zf.namelist() if n.endswith(".rels")]:
                try:
                    rel_root = ET.fromstring(zf.read(rel_name))
                    for rel_el in rel_root:
                        target = rel_el.attrib.get("Target", "")
                        if target.startswith("http"):
                            parts.append(target)
                except Exception:
                    continue
            return "\n".join(parts)
    return path.read_text(encoding="utf-8", errors="replace")


def clean_doi(doi: str) -> str:
    return doi.rstrip(".,;)]}")


def verify_doi_crossref(doi: str, timeout: int = 8) -> Dict[str, Any]:
    url = f"https://api.crossref.org/works/{urllib.parse.quote(doi, safe='')}"
    req = urllib.request.Request(
        url,
        headers={"User-Agent": "hans_ai_check/1.0 (https://github.com/hansli-study/hans_ai_check; academic self-audit)"},
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            msg = data.get("message", {})
            titles = msg.get("title") or []
            authors = msg.get("author") or []
            first_author = authors[0].get("family", "") if authors else ""
            year = None
            for key in ("published-print", "published-online", "issued", "created"):
                parts = msg.get(key, {}).get("date-parts")
                if parts and parts[0]:
                    year = parts[0][0]
                    break
            return {
                "doi": doi,
                "status": "VERIFIED",
                "title": titles[0] if titles else "(No title)",
                "first_author": first_author,
                "year": year,
                "journal": (msg.get("container-title") or [""])[0],
            }
    except urllib.error.HTTPError as e:
        return {"doi": doi, "status": "NOT_FOUND" if e.code == 404 else f"HTTP_{e.code}"}
    except Exception as e:
        return {"doi": doi, "status": f"ERROR: {e}"}


def main() -> int:
    parser = argparse.ArgumentParser(description="Extract and verify DOIs/URLs in an essay.")
    parser.add_argument("file", help="Path to .docx, .md, or .txt")
    parser.add_argument("--online", action="store_true", help="Query Crossref API to verify each DOI")
    parser.add_argument("--json", action="store_true", dest="as_json", help="Output JSON")
    args = parser.parse_args()

    path = Path(args.file).expanduser().resolve()
    if not path.exists():
        print(f"Error: File not found: {path}", file=sys.stderr)
        return 1

    text = extract_text(path)
    dois = sorted({clean_doi(m.group(1)) for m in DOI_RE.finditer(text)})
    urls = sorted({m.group(0).rstrip(".,;)]}") for m in URL_RE.finditer(text)})
    ai_tracking_urls = [u for u in urls if re.search(r"utm_source=(chatgpt|perplexity)|chatgpt\.com|claude\.ai", u, re.I)]

    verified: List[Dict[str, Any]] = []
    if args.online:
        for d in dois:
            verified.append(verify_doi_crossref(d))

    result = {
        "file": path.name,
        "doi_count": len(dois),
        "dois": dois,
        "url_count": len(urls),
        "ai_tracking_urls": ai_tracking_urls,
        "crossref_verification": verified if args.online else "skipped (pass --online to query Crossref)",
    }

    if args.as_json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return 0

    print(f"# 参考文献 DOI 与链接核查报告 — `{path.name}`\n")
    print(f"- 提取到 DOI：`{len(dois)}` 条")
    print(f"- 提取到 URL：`{len(urls)}` 条")
    if ai_tracking_urls:
        print("- **🚨 发现疑似 AI 来源/追踪参数链接**：")
        for u in ai_tracking_urls:
            print(f"  - `{u}`")
    if args.online and verified:
        print("\n## Crossref DOI 真实性核验结果\n")
        print("| DOI | 状态 | 第一作者 | 年份 | 题名 |")
        print("|---|---|---|---|---|")
        for v in verified:
            print(f"| `{v['doi']}` | **{v['status']}** | {v.get('first_author', '-')} | {v.get('year', '-')} | {v.get('title', '-')} |")
    elif dois:
        print("\n提取到的 DOI（加 `--online` 可自动联网调用 Crossref API 逐条核验）：")
        for d in dois:
            print(f"- `{d}`")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

#!/usr/bin/env python3
"""Inventory academic/clinical PDFs before building a presentation.

Features:
- MD5 deduplication across PDF files
- Metadata, first-page DOI / year / title / citation hint extraction
- High-resolution embedded image inventory (page, xref, width, height, aspect)
- Optional high-res image export
- Outlier / potentially unrelated PDF warning based on token overlap
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sys
from collections import Counter
from pathlib import Path
from typing import Any

import fitz  # PyMuPDF


DOI_RE = re.compile(r"\b10\.\d{4,9}/[-._;()/:A-Za-z0-9]+\b")
YEAR_RE = re.compile(r"\b(19[5-9]\d|20[0-3]\d)\b")
TOKEN_RE = re.compile(r"[A-Za-z]{4,}|[\u4e00-\u9fff]{2,}")
STOP_TOKENS = {
    "this", "that", "with", "from", "were", "have", "been", "study", "patients",
    "results", "methods", "conclusion", "conclusions", "background", "purpose",
    "clinical", "journal", "article", "copyright", "rights", "reserved", "elsevier",
    "springer", "wiley", "sage", "author", "authors", "department", "university",
    "hospital", "medical", "center", "centre", "table", "figure", "using", "after",
    "between", "during", "group", "groups", "mean", "follow", "months", "years",
}


def md5_file(path: Path) -> str:
    h = hashlib.md5()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def extract_keywords(text: str, top_n: int = 25) -> list[str]:
    tokens = [t.lower() for t in TOKEN_RE.findall(text)]
    tokens = [t for t in tokens if t not in STOP_TOKENS]
    counts = Counter(tokens)
    return [w for w, _ in counts.most_common(top_n)]


def analyze_pdf(
    path: Path,
    min_px: int = 200,
    extract_dir: Path | None = None,
) -> dict[str, Any]:
    file_md5 = md5_file(path)
    doc = fitz.open(str(path))
    try:
        meta = doc.metadata or {}
        first_text = doc[0].get_text("text") if len(doc) > 0 else ""
        first_two_text = "\n".join(doc[i].get_text("text") for i in range(min(2, len(doc))))

        dois = sorted(set(DOI_RE.findall(first_two_text)))
        years = Counter(YEAR_RE.findall(first_text))
        likely_year = years.most_common(1)[0][0] if years else ""

        lines = [ln.strip() for ln in first_text.splitlines() if ln.strip()]
        header_preview = " | ".join(lines[:6])[:320]

        seen_xrefs: set[int] = set()
        images: list[dict[str, Any]] = []
        for page_idx in range(len(doc)):
            page = doc[page_idx]
            for img_info in page.get_images(full=True):
                xref = int(img_info[0])
                if xref in seen_xrefs:
                    continue
                seen_xrefs.add(xref)
                try:
                    base = doc.extract_image(xref)
                except Exception:
                    continue
                w = int(base.get("width", 0))
                h = int(base.get("height", 0))
                ext = str(base.get("ext", "png"))
                if w < min_px and h < min_px:
                    continue
                item: dict[str, Any] = {
                    "page": page_idx + 1,
                    "xref": xref,
                    "width": w,
                    "height": h,
                    "aspect": round(w / h, 3) if h else 0.0,
                    "ext": ext,
                }
                if extract_dir is not None:
                    extract_dir.mkdir(parents=True, exist_ok=True)
                    safe_stem = re.sub(r"[^\w\u4e00-\u9fff-]+", "_", path.stem)[:48]
                    out_name = f"{safe_stem}_p{page_idx + 1:02d}_xref{xref}_{w}x{h}.{ext}"
                    out_path = extract_dir / out_name
                    out_path.write_bytes(base["image"])
                    item["exported_path"] = str(out_path)
                images.append(item)

        keywords = extract_keywords(first_two_text)
        return {
            "file": str(path),
            "name": path.name,
            "size_kb": round(path.stat().st_size / 1024.0, 1),
            "md5": file_md5,
            "pages": len(doc),
            "title": (meta.get("title") or "").strip(),
            "author": (meta.get("author") or "").strip(),
            "likely_year": likely_year,
            "dois": dois[:3],
            "header_preview": header_preview,
            "keywords": keywords[:12],
            "high_res_image_count": len(images),
            "images": images,
        }
    finally:
        doc.close()


def _is_cjk_doc(keywords: list[str]) -> bool:
    if not keywords:
        return False
    cjk = sum(1 for k in keywords if any("\u4e00" <= ch <= "\u9fff" for ch in k))
    return cjk >= len(keywords) * 0.4


def flag_outliers(records: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Flag PDFs with very low domain-keyword overlap among same-language peers."""
    unique_records = []
    seen_md5 = set()
    for r in records:
        if r["md5"] not in seen_md5:
            seen_md5.add(r["md5"])
            unique_records.append(r)

    outliers = []
    for lang_is_cjk in (False, True):
        group = [r for r in unique_records if _is_cjk_doc(r["keywords"]) == lang_is_cjk]
        if len(group) < 3:
            continue
        doc_freq: Counter[str] = Counter()
        for r in group:
            for kw in set(r["keywords"]):
                doc_freq[kw] += 1
        # Core domain terms appearing in at least 40% of same-language PDFs (min 2)
        min_df = max(2, int(len(group) * 0.4))
        core_terms = {kw for kw, c in doc_freq.items() if c >= min_df}
        if len(core_terms) < 2:
            continue
        for r in group:
            overlap = sorted(set(r["keywords"]) & core_terms)
            if len(overlap) <= 1 and len(r["keywords"]) >= 4:
                outliers.append({
                    "name": r["name"],
                    "reason": (
                        f"Low domain overlap ({len(overlap)}/{len(core_terms)} core terms: "
                        f"{', '.join(overlap) if overlap else 'none'}); verify relevance"
                    ),
                    "keywords": r["keywords"][:8],
                })
    return outliers


def main() -> int:
    parser = argparse.ArgumentParser(description="Inventory PDFs, detect duplicates, and map high-res figures.")
    parser.add_argument("target", help="Folder containing PDFs or a single PDF file")
    parser.add_argument("--recursive", action="store_true", help="Scan subdirectories recursively")
    parser.add_argument("--min-px", type=int, default=200, help="Min width or height in px for image inventory (default: 200)")
    parser.add_argument("--extract-images", type=str, default=None, help="Optional directory to export high-res images")
    parser.add_argument("--json", dest="json_out", type=str, default=None, help="Optional path to save JSON report")
    args = parser.parse_args()

    target = Path(args.target)
    if not target.exists():
        print(f"ERROR: target does not exist: {target}", file=sys.stderr)
        return 1

    if target.is_file():
        pdfs = [target]
    else:
        pattern = "**/*.pdf" if args.recursive else "*.pdf"
        pdfs = sorted(target.glob(pattern))

    if not pdfs:
        print(f"No PDF files found under: {target}")
        return 0

    extract_dir = Path(args.extract_images) if args.extract_images else None
    records = [analyze_pdf(p, min_px=args.min_px, extract_dir=extract_dir) for p in pdfs]

    by_md5: dict[str, list[str]] = {}
    for r in records:
        by_md5.setdefault(r["md5"], []).append(r["name"])
    duplicates = {k: v for k, v in by_md5.items() if len(v) > 1}
    outliers = flag_outliers(records)

    report = {
        "target": str(target),
        "total_pdfs": len(records),
        "unique_pdfs": len(by_md5),
        "duplicates": duplicates,
        "potential_outliers": outliers,
        "files": records,
    }

    print(f"=== PDF Inventory ({len(records)} files, {len(by_md5)} unique) ===")
    for idx, r in enumerate(records, 1):
        doi_str = r["dois"][0] if r["dois"] else "-"
        print(
            f"[{idx:02d}] {r['name']} | {r['pages']}p | {r['size_kb']} KB | "
            f"year={r['likely_year'] or '-'} | imgs>={args.min_px}px: {r['high_res_image_count']} | DOI={doi_str}"
        )
        if r["title"]:
            print(f"     title: {r['title'][:120]}")
        else:
            print(f"     head : {r['header_preview'][:120]}")

    if duplicates:
        print("\n[!] EXACT DUPLICATES (same MD5):")
        for h, names in duplicates.items():
            print(f"    {h[:10]}: {', '.join(names)}")

    if outliers:
        print("\n[!] POTENTIAL OFF-TOPIC / UNRELATED PDFS:")
        for o in outliers:
            print(f"    - {o['name']}: {o['reason']} (top tokens: {', '.join(o['keywords'])})")

    if args.json_out:
        out_p = Path(args.json_out)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"\nSaved JSON report to: {out_p}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())

#!/usr/bin/env python3
"""Independent XML-level de-AI, citation consistency, emphasis, and typography auditor.

Checks (zero PowerPoint COM dependency):
1. Sensitive AI buzzwords, template placeholders, and engineering log leaks across
   all slide text, native tables, grouped shapes, speaker notes, and optional extra scripts.
2. Second-generation AI layout/outline anti-patterns: outline page-range leaks like
   "(P3-P6)" / "第3-6页" and circled badge numerals (①②③...).
3. Dual font XML coverage (a:latin + a:ea) on every non-empty run.
4. CJK line-break attributes (eaLnBrk="1") coverage across paragraphs.
5. Image aspect-ratio distortion (>3%) and inner cropping (a:srcRect non-zero l/t/r/b).
6. Slide background implementation (<p:bg> vs floating full-canvas background picture).
7. Top header/navigation readability floor (< 12 pt in top 1.15 in zone).
8. Slide-level citation consistency (verifying in-slide "Author 等 / Author et al." mentions
   appear in that slide's bottom reference footer).
9. Advisory body-text emphasis check (flagging long body textboxes >= 60 chars with zero bold runs).
10. Visual coverage & anti-text-wall audit ([LOW-VISUAL]): flags decks with >= 8 content slides
    when picture coverage is below 35% or >= 4 consecutive content slides lack both pictures and tables.
11. Advisory scan for obscure English medical abbreviations that may warrant Chinese expansion.
"""

from __future__ import annotations

import argparse
import io
import json
import re
import sys
import unicodedata
from pathlib import Path
from typing import Any

from PIL import Image
from pptx import Presentation
from pptx.oxml.ns import qn


DEFAULT_SENSITIVE_WORDS = [
    # AI consulting / marketing clichés
    "破局", "赋能", "抓手", "闭环", "圣杯", "黄金赛道", "底层逻辑", "范式跃迁",
    "增量临床获益", "精准边界", "全景洞察", "降维打击", "核心壁垒", "强强联合",
    "痛点直击", "一站式",
    # Placeholders
    "待填写", "待补充", "占位符", "TODO", "TBD", "Lorem ipsum",
    # Engineering / build / AI meta leaks
    "build_ppt", "python-pptx", "matplotlib", "300 dpi", "300dpi", "RGBA",
    "xref", "PDF第", "PDF 第", "原图提取", "1920x1080", "1920×1080",
    "去AI", "去 AI", "Codex", "Antigravity", "AI生成", "AI 生成",
    "字体XML", "TEXT_HEIGHT_FLAGS",
    # Cliché thank-you endings
    "谢谢聆听", "感谢各位专家批评指正", "敬请批评指正",
]

# Second-gen AI outline/badge leaks
PAGE_RANGE_LEAK_RE = re.compile(
    r"(?:[（(]\s*P\d+\s*[-–—~]\s*P?\d+\s*[)）]|\bP\d+\s*[-–—~]\s*P?\d+\b|第\s*\d+\s*[-–—~]\s*\d+\s*页)"
)
CIRCLED_DIGIT_RE = re.compile(r"[①②③④⑤⑥⑦⑧⑨⑩]")

# In-slide author citation mention (e.g., "Esparó 等，图 2", "Michels 等 2021", "Yoo et al.")
IN_SLIDE_AUTHOR_RE = re.compile(
    r"\b([A-Z][A-Za-zÀ-ÿ'\-]{2,})\s*(?:等(?:\s*[，,（(]?\s*(?:图|Fig\.?|\d{4}))?|et\s+al\.?)"
)
NON_AUTHOR_WORDS = {
    "MRI", "CT", "VAS", "AOFAS", "FAAM", "CAIT", "ATFL", "CFL", "PTFL",
    "AITFL", "PITFL", "Fig", "Table", "Grade", "Type", "Stage", "Class",
    "Group", "Score", "Index", "Test", "Sign", "View", "Mode", "Part",
    "Step", "Phase", "Level", "Scale", "System", "Ankle", "Foot", "Bone",
    "Pain", "Time", "Mean", "Risk", "Rate", "Case", "Data", "Note",
}

OBSCURE_ABBREVS = [
    "TSL", "SSN", "DLLL", "TOE", "AHI", "AHD", "SCR", "RSA",
    "GFDI", "MCID", "IMRCT", "MRCT", "LDT", "LTT", "SSP", "ISP", "SSC",
    "AMA", "ASMA", "SMA",
]
ABBREV_RE = re.compile(r"\b(" + "|".join(OBSCURE_ABBREVS) + r")\b")


def _norm_ascii(text: str) -> str:
    """Fold accents (e.g., Esparó -> esparo) for robust surname matching."""
    decomposed = unicodedata.normalize("NFKD", text)
    stripped = "".join(ch for ch in decomposed if not unicodedata.combining(ch))
    return stripped.lower()


def iter_all_shapes(shapes):
    for shp in shapes:
        yield shp
        if shp.shape_type == 6:  # GROUP
            yield from iter_all_shapes(shp.shapes)


def _shape_top_in(shp) -> float:
    try:
        return float(shp.top) / 914400.0
    except Exception:
        return 0.0


def check_pptx(
    pptx_path: Path,
    extra_files: list[Path] | None = None,
    allow_words: set[str] | None = None,
    strict_cjk_brk: bool = False,
    allow_ai_patterns: bool = False,
    strict_all: bool = False,
    min_picture_pct: float = 35.0,
) -> dict[str, Any]:
    prs = Presentation(str(pptx_path))
    slide_w_emu = int(prs.slide_width)
    slide_h_emu = int(prs.slide_height)
    allow = allow_words or set()
    sensitive_words = [w for w in DEFAULT_SENSITIVE_WORDS if w not in allow]

    sensitive_hits: list[dict[str, Any]] = []
    ai_pattern_hits: list[dict[str, Any]] = []
    abbrev_warnings: list[dict[str, Any]] = []
    missing_dual_font: list[dict[str, Any]] = []
    tiny_header_warnings: list[dict[str, Any]] = []
    citation_mismatch_warnings: list[dict[str, Any]] = []
    emphasis_warnings: list[dict[str, Any]] = []
    low_visual_warnings: list[str] = []
    content_slide_count = 0
    slides_with_picture = 0
    slides_with_table = 0
    cur_text_only_streak = 0
    max_text_only_streak = 0
    missing_cjk_brk_paras = 0
    total_non_empty_paras = 0
    total_non_empty_runs = 0
    image_issues: list[dict[str, Any]] = []
    floating_bg_warnings: list[dict[str, Any]] = []
    slides_with_notes = 0
    slides_with_bg = 0

    def scan_text(
        location: str,
        text: str,
        check_abbrev: bool = True,
        check_ai_patterns: bool = False,
    ) -> None:
        if not text:
            return
        lower = text.lower()
        for word in sensitive_words:
            if word.lower() in lower:
                sensitive_hits.append({
                    "location": location,
                    "word": word,
                    "snippet": text.replace("\n", " ")[:100],
                })
        if check_ai_patterns and not allow_ai_patterns:
            m_pr = PAGE_RANGE_LEAK_RE.search(text)
            if m_pr:
                ai_pattern_hits.append({
                    "location": location,
                    "pattern": "outline_page_range",
                    "match": m_pr.group(0),
                    "snippet": text.replace("\n", " ")[:100],
                })
            m_cd = CIRCLED_DIGIT_RE.search(text)
            if m_cd and not re.search(r"(?:图\s*\d|Fig\.?\s*\d)", text):
                ai_pattern_hits.append({
                    "location": location,
                    "pattern": "circled_digit_badge",
                    "match": m_cd.group(0),
                    "snippet": text.replace("\n", " ")[:100],
                })
        if check_abbrev:
            for m in ABBREV_RE.finditer(text):
                abbrev_warnings.append({
                    "location": location,
                    "abbrev": m.group(1),
                    "snippet": text.replace("\n", " ")[:100],
                })

    def inspect_text_frame(
        location: str,
        tf,
        top_in: float = 2.0,
        is_table_cell: bool = False,
    ) -> None:
        nonlocal total_non_empty_runs, total_non_empty_paras, missing_cjk_brk_paras
        is_footer = (not is_table_cell) and (top_in >= 6.55)
        is_header_zone = (not is_table_cell) and (top_in < 1.15)
        is_body_zone = (not is_table_cell) and (1.15 <= top_in < 6.55)

        run_sizes_pt: list[float] = []
        has_bold_run = False
        non_empty_para_count = 0

        for p_idx, p in enumerate(tf.paragraphs):
            p_text = p.text.strip()
            if p_text:
                total_non_empty_paras += 1
                non_empty_para_count += 1
                p_pr = p._p.find(qn("a:pPr"))
                if p_pr is None or p_pr.get("eaLnBrk") != "1":
                    missing_cjk_brk_paras += 1
            for r_idx, run in enumerate(p.runs):
                r_txt = run.text
                if not r_txt or not r_txt.strip():
                    continue
                total_non_empty_runs += 1
                r_pr = run._r.find(qn("a:rPr"))
                has_latin = r_pr is not None and r_pr.find(qn("a:latin")) is not None
                has_ea = r_pr is not None and r_pr.find(qn("a:ea")) is not None
                if not (has_latin and has_ea):
                    missing_dual_font.append({
                        "location": f"{location}:P{p_idx + 1}R{r_idx + 1}",
                        "has_latin": has_latin,
                        "has_ea": has_ea,
                        "text": r_txt[:50],
                    })
                if run.font.bold:
                    has_bold_run = True
                if run.font.size is not None:
                    sz = round(run.font.size.pt, 2)
                    run_sizes_pt.append(sz)
                    if is_header_zone and sz < 12.0:
                        tiny_header_warnings.append({
                            "location": f"{location}:P{p_idx + 1}R{r_idx + 1}",
                            "size_pt": sz,
                            "top_in": round(top_in, 2),
                            "text": r_txt[:60],
                        })

        full_text = tf.text.strip()
        scan_text(location, full_text, check_abbrev=True, check_ai_patterns=not is_footer)

        # Advisory emphasis check for long body textboxes (>= 60 visible chars, body font >= 12 pt)
        if is_body_zone and full_text:
            clean_len = len(re.sub(r"\s+", "", full_text))
            max_sz = max(run_sizes_pt) if run_sizes_pt else 14.0
            if clean_len >= 60 and max_sz >= 12.0 and not has_bold_run:
                emphasis_warnings.append({
                    "location": location,
                    "chars": clean_len,
                    "paragraphs": non_empty_para_count,
                    "snippet": full_text.replace("\n", " ")[:90],
                })

    for s_idx, slide in enumerate(prs.slides, 1):
        c_sld = slide._element.cSld
        if c_sld.find(qn("p:bg")) is not None:
            slides_with_bg += 1

        footer_texts: list[str] = []
        non_footer_texts: list[str] = []
        slide_has_content_picture = False
        slide_has_table = False

        for shp in iter_all_shapes(slide.shapes):
            loc = f"Slide {s_idx} ({shp.name})"
            top_in = _shape_top_in(shp)
            if shp.has_text_frame:
                inspect_text_frame(loc, shp.text_frame, top_in=top_in, is_table_cell=False)
                raw = shp.text_frame.text.strip()
                if raw:
                    if top_in >= 6.55:
                        footer_texts.append(raw)
                    else:
                        non_footer_texts.append(raw)
            if shp.has_table:
                slide_has_table = True
                tbl = shp.table
                for r_i, row in enumerate(tbl.rows, 1):
                    for c_i, cell in enumerate(row.cells, 1):
                        inspect_text_frame(
                            f"Slide {s_idx} Table R{r_i}C{c_i}",
                            cell.text_frame,
                            top_in=top_in,
                            is_table_cell=True,
                        )
                        ct = cell.text_frame.text.strip()
                        if ct:
                            non_footer_texts.append(ct)
            if shp.shape_type == 13:  # PICTURE
                if shp.width >= slide_w_emu * 0.96 and shp.height >= slide_h_emu * 0.96:
                    floating_bg_warnings.append({
                        "slide": s_idx,
                        "shape": shp.name,
                        "note": "Full-canvas picture shape detected; prefer true locked <p:bg><p:bgPr><a:blipFill>",
                    })
                else:
                    slide_has_content_picture = True
                blip_fill = shp._element.find(qn("p:blipFill"))
                src_rect = blip_fill.find(qn("a:srcRect")) if blip_fill is not None else None
                crop_vals = {}
                if src_rect is not None:
                    for side in ("l", "t", "r", "b"):
                        v = src_rect.get(side)
                        if v and int(v) != 0:
                            crop_vals[side] = int(v)
                try:
                    blob = shp.image.blob
                    with Image.open(io.BytesIO(blob)) as im:
                        iw, ih = im.size
                    nat_ratio = iw / ih
                    crop_w = 1.0 - (crop_vals.get("l", 0) + crop_vals.get("r", 0)) / 100000.0
                    crop_h = 1.0 - (crop_vals.get("t", 0) + crop_vals.get("b", 0)) / 100000.0
                    eff_nat_ratio = nat_ratio * (crop_w / crop_h) if crop_h > 0 else nat_ratio
                    disp_ratio = shp.width / shp.height if shp.height else 0.0
                    distortion = abs(disp_ratio - eff_nat_ratio) / eff_nat_ratio if eff_nat_ratio else 0.0
                    if distortion > 0.03:
                        image_issues.append({
                            "slide": s_idx,
                            "shape": shp.name,
                            "issue": "aspect_distortion",
                            "distortion_pct": round(distortion * 100, 1),
                            "natural_px": [iw, ih],
                        })
                    if crop_vals:
                        image_issues.append({
                            "slide": s_idx,
                            "shape": shp.name,
                            "issue": "cropped_srcRect",
                            "crop": crop_vals,
                        })
                except Exception:
                    pass

        # Classify content slides (skip cover, outline, section dividers, closing takeaways)
        joined_non_footer = " ".join(non_footer_texts).strip()
        is_structural = (
            s_idx == 1
            or s_idx == len(prs.slides)
            or any(k in joined_non_footer[:24] for k in ("汇报提纲", "目录", "核心要点"))
            or (not slide_has_content_picture and not slide_has_table and len(re.sub(r"\s+", "", joined_non_footer)) <= 45)
        )
        if not is_structural:
            content_slide_count += 1
            if slide_has_content_picture:
                slides_with_picture += 1
            if slide_has_table:
                slides_with_table += 1
            if not slide_has_content_picture and not slide_has_table:
                cur_text_only_streak += 1
                max_text_only_streak = max(max_text_only_streak, cur_text_only_streak)
            else:
                cur_text_only_streak = 0

        # Slide-level citation consistency check
        footer_norm = _norm_ascii(" ".join(footer_texts))
        seen_missing: set[str] = set()
        for blk in non_footer_texts:
            for m in IN_SLIDE_AUTHOR_RE.finditer(blk):
                author = m.group(1).strip()
                if author in NON_AUTHOR_WORDS or author.upper() in NON_AUTHOR_WORDS:
                    continue
                key = _norm_ascii(author)
                if key not in footer_norm and key not in seen_missing:
                    seen_missing.add(key)
                    citation_mismatch_warnings.append({
                        "slide": s_idx,
                        "cited_author": author,
                        "mention": m.group(0),
                        "footer_preview": (" ".join(footer_texts))[:100] or "<NO FOOTER>",
                    })

        # Notes slide scan
        if slide.has_notes_slide:
            n_txt = slide.notes_slide.notes_text_frame.text.strip()
            if n_txt:
                slides_with_notes += 1
                scan_text(f"Slide {s_idx} Notes", n_txt, check_abbrev=False, check_ai_patterns=False)

    # Optional extra files (e.g., build_ppt.py chart labels)
    for ef in extra_files or []:
        if ef.exists():
            txt = ef.read_text(encoding="utf-8", errors="ignore")
            scan_text(f"ExtraFile:{ef.name}", txt, check_abbrev=False, check_ai_patterns=False)

    picture_coverage_pct = (
        round(100.0 * slides_with_picture / content_slide_count, 1) if content_slide_count else 0.0
    )
    if content_slide_count >= 8 and picture_coverage_pct < min_picture_pct:
        low_visual_warnings.append(
            f"Picture coverage is {slides_with_picture}/{content_slide_count} ({picture_coverage_pct}%), "
            f"below recommended {min_picture_pct:.0f}%. Run scripts/fetch_oa_figures.py to source real clinical/journal figures."
        )
    if max_text_only_streak >= 4:
        low_visual_warnings.append(
            f"Found {max_text_only_streak} consecutive text-only content slides without pictures or tables."
        )

    hard_fail = (
        len(sensitive_hits) > 0
        or len(ai_pattern_hits) > 0
        or len(missing_dual_font) > 0
        or any(x["issue"] == "aspect_distortion" for x in image_issues)
        or (strict_cjk_brk and missing_cjk_brk_paras > 0)
        or (strict_all and (len(tiny_header_warnings) > 0 or len(citation_mismatch_warnings) > 0))
    )

    return {
        "pptx": str(pptx_path.resolve()),
        "status": "FAIL" if hard_fail else "PASS",
        "slide_count": len(prs.slides),
        "slide_size_in": [round(prs.slide_width.inches, 3), round(prs.slide_height.inches, 3)],
        "slides_with_explicit_bg": slides_with_bg,
        "slides_with_notes": slides_with_notes,
        "total_non_empty_runs": total_non_empty_runs,
        "missing_dual_font_count": len(missing_dual_font),
        "missing_dual_font_samples": missing_dual_font[:15],
        "total_non_empty_paras": total_non_empty_paras,
        "missing_cjk_brk_paras": missing_cjk_brk_paras,
        "sensitive_hits_count": len(sensitive_hits),
        "sensitive_hits": sensitive_hits,
        "ai_pattern_hits_count": len(ai_pattern_hits),
        "ai_pattern_hits": ai_pattern_hits,
        "tiny_header_warnings_count": len(tiny_header_warnings),
        "tiny_header_warnings": tiny_header_warnings[:15],
        "citation_mismatch_warnings_count": len(citation_mismatch_warnings),
        "citation_mismatch_warnings": citation_mismatch_warnings[:25],
        "emphasis_warnings_count": len(emphasis_warnings),
        "emphasis_warnings": emphasis_warnings[:25],
        "visual_coverage": {
            "content_slides": content_slide_count,
            "slides_with_picture": slides_with_picture,
            "slides_with_table": slides_with_table,
            "picture_coverage_pct": picture_coverage_pct,
            "max_consecutive_text_only": max_text_only_streak,
        },
        "low_visual_warnings": low_visual_warnings,
        "image_issues": image_issues,
        "floating_bg_warnings": floating_bg_warnings,
        "obscure_abbrev_warnings_count": len(abbrev_warnings),
        "obscure_abbrev_warnings": abbrev_warnings[:25],
    }


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Independent de-AI, citation consistency, emphasis, dual-font, and image auditor."
    )
    parser.add_argument("pptx", help="Path to target .pptx")
    parser.add_argument("--extra-file", action="append", default=[], help="Optional extra text/script file to scan")
    parser.add_argument("--allow-words", default="", help="Comma-separated words to exempt from sensitive blocklist")
    parser.add_argument("--strict-cjk-brk", action="store_true", help="Fail if any paragraph lacks eaLnBrk='1'")
    parser.add_argument(
        "--allow-ai-patterns",
        action="store_true",
        help="Exempt outline page-range / circled-digit pattern checks",
    )
    parser.add_argument(
        "--strict-all",
        action="store_true",
        help="Also fail on tiny header text (<12 pt) and slide-to-footer citation mismatches",
    )
    parser.add_argument("--json", dest="json_out", default=None, help="Optional JSON report path")
    args = parser.parse_args()

    pptx_path = Path(args.pptx)
    if not pptx_path.exists():
        print(f"ERROR: file not found: {pptx_path}", file=sys.stderr)
        return 1

    allow = {w.strip() for w in args.allow_words.split(",") if w.strip()}
    extras = [Path(p) for p in args.extra_file]
    res = check_pptx(
        pptx_path,
        extra_files=extras,
        allow_words=allow,
        strict_cjk_brk=args.strict_cjk_brk,
        allow_ai_patterns=args.allow_ai_patterns,
        strict_all=args.strict_all,
    )

    print(f"=== De-AI Audit: {res['status']} ===")
    print(
        f"Slides: {res['slide_count']} ({res['slide_size_in'][0]} x {res['slide_size_in'][1]} in) | "
        f"Explicit <p:bg>: {res['slides_with_explicit_bg']}/{res['slide_count']} | "
        f"Notes: {res['slides_with_notes']}/{res['slide_count']}"
    )
    print(
        f"Dual-font XML (a:latin + a:ea): "
        f"{res['total_non_empty_runs'] - res['missing_dual_font_count']}/{res['total_non_empty_runs']} runs OK"
    )
    print(
        f"CJK line-break (eaLnBrk=1): "
        f"{res['total_non_empty_paras'] - res['missing_cjk_brk_paras']}/{res['total_non_empty_paras']} paragraphs"
    )
    print(f"Sensitive AI/engineering hits: {res['sensitive_hits_count']}")
    for h in res["sensitive_hits"]:
        print(f"  [SENSITIVE] {h['location']} -> '{h['word']}' | {h['snippet']}")

    print(f"Second-gen AI pattern hits (page-range / circled badges): {res['ai_pattern_hits_count']}")
    for ap in res["ai_pattern_hits"]:
        print(f"  [AI-PATTERN] {ap['location']} -> {ap['pattern']} '{ap['match']}' | {ap['snippet']}")

    if res["missing_dual_font_samples"]:
        print("Missing dual-font samples:")
        for m in res["missing_dual_font_samples"][:10]:
            print(f"  [FONT] {m}")

    if res["tiny_header_warnings"]:
        print(f"Top header/nav readability warnings (<12 pt) ({res['tiny_header_warnings_count']}):")
        for th in res["tiny_header_warnings"][:10]:
            print(f"  [TINY-HEADER] {th['location']} ({th['size_pt']} pt @ y={th['top_in']} in) | {th['text']}")

    if res["citation_mismatch_warnings"]:
        print(f"In-slide vs footer citation mismatches ({res['citation_mismatch_warnings_count']}):")
        for cm in res["citation_mismatch_warnings"][:15]:
            print(
                f"  [CITATION] Slide {cm['slide']}: '{cm['mention']}' not found in footer | "
                f"Footer: {cm['footer_preview']}"
            )

    if res["emphasis_warnings"]:
        print(f"Advisory body-emphasis hints (>=60 chars, 0 bold runs) ({res['emphasis_warnings_count']}):")
        for ew in res["emphasis_warnings"][:15]:
            print(f"  [EMPHASIS] {ew['location']} ({ew['chars']} chars) | {ew['snippet']}")

    vc = res["visual_coverage"]
    print(
        f"Visual coverage: {vc['slides_with_picture']}/{vc['content_slides']} content slides with figures "
        f"({vc['picture_coverage_pct']}%) | tables: {vc['slides_with_table']} | "
        f"max text-only streak: {vc['max_consecutive_text_only']}"
    )
    for lv in res["low_visual_warnings"]:
        print(f"  [LOW-VISUAL] {lv}")

    if res["image_issues"]:
        print(f"Image issues ({len(res['image_issues'])}):")
        for im in res["image_issues"]:
            print(f"  [IMAGE] {im}")

    if res["floating_bg_warnings"]:
        print(f"Floating background warnings ({len(res['floating_bg_warnings'])}):")
        for fw in res["floating_bg_warnings"][:5]:
            print(f"  [BG] Slide {fw['slide']}: {fw['note']}")

    if res["obscure_abbrev_warnings"]:
        print(f"Advisory obscure abbreviations ({res['obscure_abbrev_warnings_count']}):")
        for aw in res["obscure_abbrev_warnings"][:15]:
            print(f"  [ABBREV] {aw['location']} -> {aw['abbrev']} | {aw['snippet']}")

    if args.json_out:
        Path(args.json_out).write_text(json.dumps(res, ensure_ascii=False, indent=2), encoding="utf-8")

    return 0 if res["status"] == "PASS" else 1


if __name__ == "__main__":
    raise SystemExit(main())

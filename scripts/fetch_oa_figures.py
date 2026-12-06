#!/usr/bin/env python3
"""Search Open-Access biomedical literature via Europe PMC and download verified full-text PDFs
+ original publisher high-resolution figures + exact JATS XML figure captions from NLM/NCBI's
official AWS Open Data bucket (`pmc-oa-opendata.s3.amazonaws.com`).

Zero extra third-party dependencies beyond `pymupdf` and `Pillow`.

Examples:
  # 1. Preview OA hits before downloading
  python scripts/fetch_oa_figures.py "arthroscopic anterior talofibular ligament repair" --search-only --limit 8

  # 2. Search + download top 3 OA PDFs + original publisher figures + contact sheet
  python scripts/fetch_oa_figures.py "arthroscopic anterior talofibular ligament repair" --journal "Arthroscopy Techniques" --out-dir _ppt_build/oa_sources --limit 3

  # 3. Download specific PMCIDs directly
  python scripts/fetch_oa_figures.py --pmcid PMC7745493 PMC6928379 --out-dir _ppt_build/oa_sources
"""

from __future__ import annotations

import argparse
import hashlib
import io
import json
import math
import re
import sys
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any

import pymupdf
from PIL import Image, ImageDraw, ImageFont


EPMC_SEARCH_URL = "https://www.ebi.ac.uk/europepmc/webservices/rest/search"
PMC_S3_BASE = "https://pmc-oa-opendata.s3.amazonaws.com"
S3_NS = {"s3": "http://s3.amazonaws.com/doc/2006-03-01/"}

USER_AGENT = "laoban-ppt-skill/2.1 (academic-ppt-oa-fetcher)"


def _http_get(url: str, timeout: int = 30) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read()


def _safe_slug(text: str, max_len: int = 40) -> str:
    slug = re.sub(r"[^A-Za-z0-9]+", "_", text or "").strip("_")
    return (slug[:max_len] or "paper").strip("_")


def _format_gbt_author(author_obj: dict[str, Any]) -> str:
    last = (author_obj.get("lastName") or "").strip().upper()
    initials = (author_obj.get("initials") or "").strip().upper()
    if last and initials:
        spaced = " ".join(list(re.sub(r"[^A-Z]", "", initials)))
        return f"{last} {spaced}".strip()
    full = (author_obj.get("fullName") or "").strip()
    return full.upper() if full else ""


def build_citations(rec: dict[str, Any]) -> tuple[str, str]:
    """Return (gbt_citation, short_conference_citation) from a Europe PMC core record."""
    authors = (rec.get("authorList") or {}).get("author") or []
    gbt_names = [_format_gbt_author(a) for a in authors[:3]]
    gbt_names = [n for n in gbt_names if n]
    if not gbt_names:
        first_str = (rec.get("authorString") or "UNKNOWN").split(",")[0].strip().upper()
        gbt_author_part = first_str
    elif len(authors) > 3:
        gbt_author_part = ", ".join(gbt_names) + ", et al"
    else:
        gbt_author_part = ", ".join(gbt_names)

    first_last = (authors[0].get("lastName") if authors else "") or (
        (rec.get("authorString") or "Unknown").split(",")[0].split(" ")[0]
    )
    short_author = f"{first_last} et al." if len(authors) > 1 else first_last

    j_info = (rec.get("journalInfo") or {}).get("journal") or {}
    journal = (
        j_info.get("medlineAbbreviation")
        or j_info.get("isoabbreviation")
        or j_info.get("title")
        or rec.get("journalTitle")
        or ""
    ).strip()
    year = str(rec.get("pubYear") or (rec.get("journalInfo") or {}).get("yearOfPublication") or "").strip()
    vol = str((rec.get("journalInfo") or {}).get("volume") or rec.get("journalVolume") or "").strip()
    issue = str((rec.get("journalInfo") or {}).get("issue") or rec.get("issue") or "").strip()
    pages = str(rec.get("pageInfo") or "").strip()

    vol_issue = f"{vol}({issue})" if (vol and issue) else vol
    tail_parts = [p for p in (journal, year, vol_issue) if p]
    gbt = f"{gbt_author_part}[J]. " + ", ".join(tail_parts)
    if pages:
        gbt += f": {pages}"
    gbt += "."

    short = f"{short_author}, {journal} {year}".strip()
    return gbt, short


def search_epmc(
    query: str,
    limit: int = 8,
    sort: str = "relevance",
    prefer_journals: list[str] | None = None,
    timeout: int = 25,
) -> list[dict[str, Any]]:
    q_parts = [f"({query})", "OPEN_ACCESS:y", "IN_PMC:y"]
    if prefer_journals:
        j_clause = " OR ".join(f'JOURNAL:"{j}"' for j in prefer_journals)
        q_parts.append(f"({j_clause})")
    full_q = " AND ".join(q_parts)

    params = {
        "query": full_q,
        "resultType": "core",
        "format": "json",
        "pageSize": str(max(1, min(limit, 50))),
    }
    if sort == "cited":
        params["sort"] = "CITED desc"
    elif sort == "date":
        params["sort"] = "P_PDATE_D desc"

    url = f"{EPMC_SEARCH_URL}?{urllib.parse.urlencode(params)}"
    raw = _http_get(url, timeout=timeout)
    data = json.loads(raw.decode("utf-8", errors="replace"))
    return (data.get("resultList") or {}).get("result") or []


def fetch_epmc_by_pmcids(pmcids: list[str], timeout: int = 25) -> list[dict[str, Any]]:
    cleaned = [p.strip().upper() for p in pmcids if p.strip()]
    cleaned = [p if p.startswith("PMC") else f"PMC{p}" for p in cleaned]
    if not cleaned:
        return []
    q = " OR ".join(f"PMCID:{p}" for p in cleaned)
    params = {
        "query": q,
        "resultType": "core",
        "format": "json",
        "pageSize": str(len(cleaned) + 5),
    }
    url = f"{EPMC_SEARCH_URL}?{urllib.parse.urlencode(params)}"
    raw = _http_get(url, timeout=timeout)
    data = json.loads(raw.decode("utf-8", errors="replace"))
    return (data.get("resultList") or {}).get("result") or []


def list_pmc_s3_assets(pmcid: str, timeout: int = 20) -> tuple[str | None, list[str]]:
    """List keys for the latest article version in NLM's public `pmc-oa-opendata` S3 bucket."""
    url = f"{PMC_S3_BASE}/?list-type=2&prefix={urllib.parse.quote(pmcid)}."
    raw = _http_get(url, timeout=timeout).decode("utf-8", errors="replace")
    root = ET.fromstring(raw)
    all_keys = [el.text for el in root.findall(".//s3:Key", S3_NS) if el.text]
    if not all_keys:
        return None, []

    # Group by version prefix e.g. PMC13399834.1 / PMC13399834.2 and pick highest numeric version
    by_ver: dict[int, tuple[str, list[str]]] = {}
    for k in all_keys:
        prefix = k.split("/", 1)[0]
        m = re.match(rf"^{re.escape(pmcid)}\.(\d+)$", prefix)
        ver = int(m.group(1)) if m else 0
        if ver not in by_ver:
            by_ver[ver] = (prefix, [])
        by_ver[ver][1].append(k)

    best_ver = max(by_ver.keys())
    return by_ver[best_ver]


def parse_jats_figure_captions(xml_bytes: bytes) -> dict[str, dict[str, str]]:
    """Map graphic base filename -> {'label': 'Fig. 1', 'caption': '...'} from JATS XML."""
    captions: dict[str, dict[str, str]] = {}
    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError:
        return captions

    for fig in root.iter():
        if not fig.tag.endswith("fig"):
            continue
        label_el = next((c for c in fig if c.tag.endswith("label")), None)
        cap_el = next((c for c in fig if c.tag.endswith("caption")), None)
        label_txt = re.sub(r"\s+", " ", "".join(label_el.itertext())).strip() if label_el is not None else ""
        cap_txt = re.sub(r"\s+", " ", "".join(cap_el.itertext())).strip() if cap_el is not None else ""
        for g in fig.iter():
            if not g.tag.endswith("graphic"):
                continue
            href = ""
            for ak, av in g.attrib.items():
                if ak.endswith("href"):
                    href = av.strip()
                    break
            if href:
                stem = Path(href).stem.lower()
                captions[stem] = {
                    "label": label_txt,
                    "caption": cap_txt[:360],
                }
    return captions


def extract_pdf_figures_fallback(
    pdf_path: Path,
    fig_dir: Path,
    min_px: int = 320,
    max_figures: int = 16,
) -> list[dict[str, Any]]:
    """Fallback: extract embedded images from PDF via PyMuPDF when S3 has no standalone figure files."""
    fig_dir.mkdir(parents=True, exist_ok=True)
    extracted: list[dict[str, Any]] = []
    seen_hashes: set[str] = set()

    doc = pymupdf.open(str(pdf_path))
    try:
        for p_idx, page in enumerate(doc, 1):
            for img_info in page.get_images(full=True):
                if len(extracted) >= max_figures:
                    return extracted
                xref = img_info[0]
                try:
                    pix = pymupdf.Pixmap(doc, xref)
                    if pix.n - pix.alpha >= 4:
                        pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
                    if pix.alpha:
                        pix = pymupdf.Pixmap(pix, 0)
                    w, h = pix.width, pix.height
                    if max(w, h) < min_px or min(w, h) < 120:
                        continue
                    aspect = w / h if h else 99.0
                    if aspect > 6.5 or aspect < 0.15:
                        continue
                    png_bytes = pix.tobytes("png")
                    digest = hashlib.md5(png_bytes).hexdigest()
                    if digest in seen_hashes:
                        continue
                    seen_hashes.add(digest)
                    with Image.open(io.BytesIO(png_bytes)) as im:
                        extrema = im.convert("L").getextrema()
                        if extrema[1] - extrema[0] < 12:
                            continue
                    out_name = f"{pdf_path.stem}_p{p_idx:02d}_xref{xref}.png"
                    out_file = fig_dir / out_name
                    out_file.write_bytes(png_bytes)
                    extracted.append({
                        "file": str(out_file.resolve()),
                        "filename": out_name,
                        "source": "pdf_embedded",
                        "label": f"PDF p.{p_idx}",
                        "caption": "",
                        "width": w,
                        "height": h,
                    })
                except Exception:
                    continue
    finally:
        doc.close()
    return extracted


def fetch_pmc_s3_paper(
    rec: dict[str, Any],
    pdf_dir: Path,
    fig_root: Path,
    min_px: int = 320,
    max_figures: int = 16,
    timeout: int = 40,
) -> tuple[Path | None, list[dict[str, Any]], str]:
    """Download verified PDF + original publisher figures + JATS captions from NCBI PMC S3."""
    pmcid = (rec.get("pmcid") or "").strip().upper()
    if not pmcid:
        return None, [], "missing_pmcid"

    ver_prefix, keys = list_pmc_s3_assets(pmcid, timeout=timeout)
    if not keys:
        return None, [], f"not_in_pmc_s3 ({pmcid})"

    authors = (rec.get("authorList") or {}).get("author") or []
    first_last = (authors[0].get("lastName") if authors else "Paper") or "Paper"
    year = str(rec.get("pubYear") or "")
    title_slug = _safe_slug(rec.get("title") or "", max_len=34)
    pdf_name = f"{pmcid}_{_safe_slug(first_last, 16)}_{year}_{title_slug}.pdf"

    # 1. Download verified PDF
    pdf_path: Path | None = None
    pdf_keys = [k for k in keys if k.lower().endswith(".pdf")]
    if pdf_keys:
        pdf_url = f"{PMC_S3_BASE}/{urllib.parse.quote(pdf_keys[0])}"
        blob = _http_get(pdf_url, timeout=timeout)
        if blob[:5] == b"%PDF-" and len(blob) >= 10000:
            pdf_dir.mkdir(parents=True, exist_ok=True)
            pdf_path = pdf_dir / pdf_name
            pdf_path.write_bytes(blob)

    # 2. Parse JATS XML for exact figure labels & captions
    caption_map: dict[str, dict[str, str]] = {}
    xml_keys = [k for k in keys if k.lower().endswith(".xml")]
    if xml_keys:
        try:
            xml_blob = _http_get(f"{PMC_S3_BASE}/{urllib.parse.quote(xml_keys[0])}", timeout=timeout)
            caption_map = parse_jats_figure_captions(xml_blob)
        except Exception:
            pass

    # 3. Download original publisher standalone figures (.jpg/.jpeg/.png/.webp)
    fig_dir = fig_root / pmcid
    img_keys = [
        k for k in keys
        if Path(k).suffix.lower() in (".jpg", ".jpeg", ".png", ".webp")
    ]
    figures: list[dict[str, Any]] = []
    for k in img_keys[:max_figures]:
        try:
            img_blob = _http_get(f"{PMC_S3_BASE}/{urllib.parse.quote(k)}", timeout=timeout)
            with Image.open(io.BytesIO(img_blob)) as im:
                w, h = im.size
                if max(w, h) < min_px or min(w, h) < 120:
                    continue
                fig_dir.mkdir(parents=True, exist_ok=True)
                orig_name = Path(k).name
                stem = Path(orig_name).stem
                ext = Path(orig_name).suffix.lower()
                # Convert webp -> png so python-pptx embeds natively everywhere
                if ext == ".webp":
                    out_name = f"{pmcid}_{stem}.png"
                    out_file = fig_dir / out_name
                    im.convert("RGB").save(str(out_file), format="PNG")
                else:
                    out_name = f"{pmcid}_{orig_name}"
                    out_file = fig_dir / out_name
                    out_file.write_bytes(img_blob)

                cap_info = caption_map.get(stem.lower(), {})
                figures.append({
                    "file": str(out_file.resolve()),
                    "filename": out_name,
                    "source": "pmc_s3_original",
                    "s3_key": k,
                    "label": cap_info.get("label") or stem,
                    "caption": cap_info.get("caption") or "",
                    "width": w,
                    "height": h,
                })
        except Exception:
            continue

    # 4. Fallback to PyMuPDF if standalone images weren't present in S3
    if not figures and pdf_path is not None:
        figures = extract_pdf_figures_fallback(pdf_path, fig_dir, min_px=min_px, max_figures=max_figures)

    return pdf_path, figures, f"pmc-oa-opendata/{ver_prefix}"


def _load_font(size: int = 14) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    for candidate in (
        r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\arial.ttf",
        "/System/Library/Fonts/PingFang.ttc",
        "/Library/Fonts/Arial.ttf",
    ):
        if Path(candidate).exists():
            try:
                return ImageFont.truetype(candidate, size)
            except Exception:
                continue
    return ImageFont.load_default()


def build_contact_sheet(
    figures: list[dict[str, Any]],
    out_path: Path,
    cols: int = 3,
    cell_w: int = 440,
    cell_h: int = 300,
    gap: int = 14,
    label_h: int = 34,
) -> Path | None:
    if not figures:
        return None
    rows = math.ceil(len(figures) / cols)
    canvas_w = gap + cols * (cell_w + gap)
    canvas_h = gap + rows * (cell_h + label_h + gap)
    canvas = Image.new("RGB", (canvas_w, canvas_h), (245, 247, 250))
    draw = ImageDraw.Draw(canvas)
    font = _load_font(13)

    for idx, fig in enumerate(figures):
        r = idx // cols
        c = idx % cols
        x0 = gap + c * (cell_w + gap)
        y0 = gap + r * (cell_h + label_h + gap)
        lbl = fig.get("label") or ""
        head = f"#{idx + 1} {lbl} ({fig['width']}x{fig['height']}) {fig['filename'][:28]}"
        draw.text((x0 + 2, y0 + 7), head, fill=(22, 45, 76), font=font)

        box_y = y0 + label_h
        draw.rectangle([x0, box_y, x0 + cell_w - 1, box_y + cell_h - 1], fill=(255, 255, 255), outline=(203, 213, 225))
        try:
            with Image.open(fig["file"]) as im:
                im_rgb = im.convert("RGB")
                im_rgb.thumbnail((cell_w - 8, cell_h - 8), Image.Resampling.LANCZOS)
                px = x0 + (cell_w - im_rgb.width) // 2
                py = box_y + (cell_h - im_rgb.height) // 2
                canvas.paste(im_rgb, (px, py))
        except Exception:
            pass

    out_path.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(str(out_path), format="JPEG", quality=90)
    return out_path


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Search Europe PMC OA literature and fetch verified PDFs + original figures from NCBI PMC AWS Open Data."
    )
    parser.add_argument("query", nargs="?", default="", help="Search query (English biomedical keywords work best)")
    parser.add_argument("--pmcid", nargs="+", default=None, help="Download specific PMCID(s) directly")
    parser.add_argument("--out-dir", default="_ppt_build/oa_sources", help="Output folder for PDFs, figures, manifest")
    parser.add_argument("--limit", type=int, default=4, help="Max OA papers to retrieve (default: 4)")
    parser.add_argument("--sort", choices=("relevance", "cited", "date"), default="relevance", help="Sort order")
    parser.add_argument("--journal", action="append", default=None, help="Optional journal name filter (repeatable)")
    parser.add_argument("--min-px", type=int, default=320, help="Minimum image longest-side pixels (default: 320)")
    parser.add_argument("--max-figs-per-pdf", type=int, default=16, help="Max figures per paper (default: 16)")
    parser.add_argument("--search-only", action="store_true", help="List OA hits without downloading")
    args = parser.parse_args()

    if not args.query and not args.pmcid:
        parser.error("Provide either a search query or --pmcid.")

    try:
        if args.pmcid:
            records = fetch_epmc_by_pmcids(args.pmcid)
        else:
            records = search_epmc(
                args.query,
                limit=args.limit,
                sort=args.sort,
                prefer_journals=args.journal,
            )
    except (urllib.error.URLError, TimeoutError, OSError) as exc:
        print(
            f"[NETWORK-BLOCKED] Unable to reach Europe PMC API ({type(exc).__name__}: {exc}).\n"
            "Do NOT silently produce a figure-free PPT — inform the user that this environment "
            "cannot download OA PDFs and list the exact clinical figures needed.",
            file=sys.stderr,
        )
        return 2

    if not records:
        print("[INFO] No Open-Access PMC records matched. Broaden keywords or drop --journal filters.")
        return 0

    out_dir = Path(args.out_dir)
    pdf_dir = out_dir / "pdfs"
    fig_dir = out_dir / "figures"
    all_figs: list[dict[str, Any]] = []
    manifest_papers: list[dict[str, Any]] = []

    print(f"Found {len(records)} Open-Access PMC papers:")
    for idx, rec in enumerate(records, 1):
        pmcid = (rec.get("pmcid") or "").strip().upper()
        pmid = rec.get("pmid") or ""
        doi = rec.get("doi") or ""
        title = (rec.get("title") or "").strip()
        year = rec.get("pubYear") or ""
        cited = rec.get("citedByCount") or 0
        gbt, short_cit = build_citations(rec)

        print(f"  [{idx}] {pmcid} | {year} | Cited:{cited} | {short_cit}")
        print(f"      Title: {title}")
        print(f"      GB/T:  {gbt}")

        entry: dict[str, Any] = {
            "pmcid": pmcid,
            "pmid": pmid,
            "doi": doi,
            "title": title,
            "year": year,
            "cited_by": cited,
            "gbt_citation": gbt,
            "short_citation": short_cit,
            "pdf_path": None,
            "source": None,
            "figures": [],
        }

        if not args.search_only:
            try:
                pdf_path, figs, src = fetch_pmc_s3_paper(
                    rec,
                    pdf_dir=pdf_dir,
                    fig_root=fig_dir,
                    min_px=args.min_px,
                    max_figures=args.max_figs_per_pdf,
                )
                entry["pdf_path"] = str(pdf_path.resolve()) if pdf_path else None
                entry["source"] = src
                entry["figures"] = figs
                all_figs.extend(figs)
                pdf_msg = pdf_path.name if pdf_path else "no-pdf"
                print(f"      -> S3 OK ({src}): {pdf_msg} | {len(figs)} original figures")
                for fg in figs[:4]:
                    cap_preview = (fg["caption"][:72] + "...") if len(fg["caption"]) > 72 else fg["caption"]
                    print(f"         • {fg['label']} ({fg['width']}x{fg['height']}): {cap_preview or fg['filename']}")
            except (urllib.error.URLError, TimeoutError, OSError) as exc:
                entry["source"] = f"NETWORK_ERROR: {exc}"
                print(f"      -> [NETWORK-BLOCKED] {exc}", file=sys.stderr)

        manifest_papers.append(entry)

    if not args.search_only:
        out_dir.mkdir(parents=True, exist_ok=True)
        sheet_path = build_contact_sheet(all_figs[:24], out_dir / "figures_contact_sheet.jpg")
        manifest = {
            "query": args.query or " ".join(args.pmcid or []),
            "papers_found": len(records),
            "pdfs_downloaded": sum(1 for p in manifest_papers if p["pdf_path"]),
            "total_figures_extracted": len(all_figs),
            "contact_sheet": str(sheet_path.resolve()) if sheet_path else None,
            "papers": manifest_papers,
        }
        manifest_path = out_dir / "oa_manifest.json"
        manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
        print(
            f"\nSummary: {manifest['pdfs_downloaded']}/{manifest['papers_found']} PDFs downloaded | "
            f"{manifest['total_figures_extracted']} figures saved"
        )
        print(f"Manifest: {manifest_path.resolve()}")
        if sheet_path:
            print(f"Contact sheet: {sheet_path.resolve()}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())

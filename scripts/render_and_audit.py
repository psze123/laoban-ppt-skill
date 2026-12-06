#!/usr/bin/env python3
"""Safely export a .pptx via local PowerPoint COM, build 6-up preview grids, and audit text bounds.

Safety guarantees:
- NEVER runs taskkill or force-kills PowerPoint.
- Opens a temporary copy of the target .pptx in read-only mode so it never conflicts with
  a user's open PowerPoint window.
- Only closes the temporary deck it opened, and only quits PowerPoint if this script
  launched a fresh COM instance and no presentations remain open.
- Detects newer ``<stem>_updated_*.pptx`` lock-fallback files so stale locked decks are
  not audited by mistake.
"""

from __future__ import annotations

import argparse
import json
import math
import shutil
import sys
from pathlib import Path
from typing import Any

from PIL import Image, ImageDraw, ImageFont


def _load_font(size: int = 24) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    for candidate in (
        r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\arialbd.ttf",
        r"C:\Windows\Fonts\arial.ttf",
        "/System/Library/Fonts/PingFang.ttc",
        "/System/Library/Fonts/Helvetica.ttc",
        "/Library/Fonts/Arial.ttf",
    ):
        if Path(candidate).exists():
            try:
                return ImageFont.truetype(candidate, size)
            except Exception:
                continue
    return ImageFont.load_default()


def _find_newer_fallback(pptx_path: Path) -> Path | None:
    """Return newest sibling ``<stem>_updated_*.pptx`` if newer than ``pptx_path``."""
    try:
        target_mtime = pptx_path.stat().st_mtime
    except OSError:
        return None
    candidates = sorted(
        pptx_path.parent.glob(f"{pptx_path.stem}_updated_*{pptx_path.suffix}"),
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    if candidates and candidates[0].stat().st_mtime > target_mtime:
        return candidates[0]
    return None


def build_preview_grids(
    slide_pngs: list[Path],
    out_dir: Path,
    cols: int = 3,
    rows: int = 2,
    cell_w: int = 640,
    cell_h: int = 360,
    gap: int = 16,
    header_h: int = 30,
) -> list[Path]:
    per_grid = cols * rows
    grid_paths: list[Path] = []
    font = _load_font(20)
    total_grids = math.ceil(len(slide_pngs) / per_grid)

    for g_idx in range(total_grids):
        batch = slide_pngs[g_idx * per_grid : (g_idx + 1) * per_grid]
        canvas_w = gap + cols * (cell_w + gap)
        canvas_h = gap + rows * (cell_h + header_h + gap)
        canvas = Image.new("RGB", (canvas_w, canvas_h), (24, 28, 36))
        draw = ImageDraw.Draw(canvas)

        for slot, png_path in enumerate(batch):
            r = slot // cols
            c = slot % cols
            x0 = gap + c * (cell_w + gap)
            y0 = gap + r * (cell_h + header_h + gap)
            slide_no = g_idx * per_grid + slot + 1
            draw.text((x0 + 4, y0 + 4), f"P{slide_no}", fill=(226, 232, 240), font=font)

            with Image.open(png_path) as im:
                thumb = im.convert("RGB").resize((cell_w, cell_h), Image.Resampling.LANCZOS)
            canvas.paste(thumb, (x0, y0 + header_h))
            draw.rectangle(
                [x0, y0 + header_h, x0 + cell_w - 1, y0 + header_h + cell_h - 1],
                outline=(71, 85, 105),
                width=1,
            )

        out_path = out_dir / f"preview_grid_{g_idx + 1}.jpg"
        canvas.save(str(out_path), format="JPEG", quality=92)
        grid_paths.append(out_path)
    return grid_paths


def _iter_shapes(shapes):
    for i in range(1, shapes.Count + 1):
        shp = shapes.Item(i)
        yield shp
        # Type 6 = msoGroup
        if getattr(shp, "Type", None) == 6:
            try:
                for sub in _iter_shapes(shp.GroupItems):
                    yield sub
            except Exception:
                pass


def _render_via_libreoffice(
    pptx_path: Path,
    out_dir: Path,
    export_w: int = 1920,
    export_h: int = 1080,
) -> dict[str, Any]:
    """Cross-platform fallback (macOS/Linux) using LibreOffice + PyMuPDF."""
    import subprocess
    import fitz
    from pptx import Presentation

    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice and Path("/Applications/LibreOffice.app/Contents/MacOS/soffice").exists():
        soffice = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
    if not soffice:
        raise RuntimeError(
            "Non-Windows rendering requires LibreOffice (`soffice`). "
            "Install via `brew install --cask libreoffice` on macOS."
        )

    slides_dir = out_dir / "preview_slides"
    slides_dir.mkdir(parents=True, exist_ok=True)
    subprocess.run(
        [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(pptx_path)],
        check=True,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
    )
    pdf_path = out_dir / f"{pptx_path.stem}.pdf"
    prs = Presentation(str(pptx_path))
    slide_w_in = round(prs.slide_width.inches, 3)
    slide_h_in = round(prs.slide_height.inches, 3)

    slide_pngs: list[Path] = []
    doc = fitz.open(str(pdf_path))
    try:
        for idx, page in enumerate(doc, 1):
            zoom_x = export_w / page.rect.width
            zoom_y = export_h / page.rect.height
            pix = page.get_pixmap(matrix=fitz.Matrix(zoom_x, zoom_y), alpha=False)
            png_path = slides_dir / f"slide_{idx:02d}.png"
            pix.save(str(png_path))
            slide_pngs.append(png_path)
    finally:
        doc.close()

    grid_paths = build_preview_grids(slide_pngs, out_dir)
    return {
        "pptx": str(pptx_path.resolve()),
        "renderer": "libreoffice+pymupdf",
        "slide_count": len(slide_pngs),
        "slide_size_in": [slide_w_in, slide_h_in],
        "slides_dir": str(slides_dir.resolve()),
        "grids": [str(p.resolve()) for p in grid_paths],
        "TEXT_HEIGHT_FLAGS": [],
        "footer_metrics": [],
        "note": "COM BoundHeight audit is Windows-only; inspect preview_grid_*.jpg visually on macOS/Linux.",
    }


def render_and_audit(
    pptx_path: Path,
    out_dir: Path,
    export_w: int = 1920,
    export_h: int = 1080,
    footer_y_min_pt: float = 485.0,
    overflow_tol_pt: float = 3.0,
) -> dict[str, Any]:
    if sys.platform != "win32":
        return _render_via_libreoffice(pptx_path, out_dir, export_w=export_w, export_h=export_h)

    import pythoncom
    import win32com.client

    slides_dir = out_dir / "preview_slides"
    slides_dir.mkdir(parents=True, exist_ok=True)
    tmp_copy = out_dir / "_com_render_tmp.pptx"
    shutil.copy2(str(pptx_path), str(tmp_copy))

    pythoncom.CoInitialize()
    app = None
    launched_fresh = False
    deck = None
    slide_pngs: list[Path] = []
    text_height_flags: list[dict[str, Any]] = []
    footer_metrics: list[dict[str, Any]] = []

    try:
        try:
            app = win32com.client.GetActiveObject("PowerPoint.Application")
        except Exception:
            app = win32com.client.DispatchEx("PowerPoint.Application")
            launched_fresh = True

        deck = app.Presentations.Open(
            str(tmp_copy.resolve()),
            ReadOnly=True,
            Untitled=False,
            WithWindow=False,
        )

        slide_w_pt = float(deck.PageSetup.SlideWidth)
        slide_h_pt = float(deck.PageSetup.SlideHeight)
        slide_count = int(deck.Slides.Count)

        for idx in range(1, slide_count + 1):
            sld = deck.Slides.Item(idx)
            png_path = slides_dir / f"slide_{idx:02d}.png"
            sld.Export(str(png_path.resolve()), "PNG", export_w, export_h)
            slide_pngs.append(png_path)

            for shp in _iter_shapes(sld.Shapes):
                # 1. Text box / AutoShape text overflow & footer check
                try:
                    if shp.HasTextFrame and shp.TextFrame.HasText:
                        txt = shp.TextFrame.TextRange.Text.strip()
                        if txt:
                            bound_h = float(shp.TextFrame.TextRange.BoundHeight)
                            bound_w = float(shp.TextFrame.TextRange.BoundWidth)
                            avail_h = float(shp.Height) - float(shp.TextFrame.MarginTop) - float(shp.TextFrame.MarginBottom)
                            top_pt = float(shp.Top)
                            left_pt = float(shp.Left)
                            if bound_h > avail_h + overflow_tol_pt:
                                text_height_flags.append({
                                    "slide": idx,
                                    "kind": "shape",
                                    "name": str(shp.Name),
                                    "bound_h_pt": round(bound_h, 1),
                                    "avail_h_pt": round(avail_h, 1),
                                    "preview": txt.replace("\r", " ")[:70],
                                })
                            if top_pt >= footer_y_min_pt:
                                footer_metrics.append({
                                    "slide": idx,
                                    "top_pt": round(top_pt, 1),
                                    "bound_h_pt": round(bound_h, 1),
                                    "right_pt": round(left_pt + bound_w, 1),
                                    "slide_w_pt": round(slide_w_pt, 1),
                                    "single_line_ok": bound_h <= 18.0 and (left_pt + bound_w) <= (slide_w_pt - 18.0),
                                    "preview": txt.replace("\r", " ")[:90],
                                })
                except Exception:
                    pass

                # 2. Native table cell overflow check
                try:
                    if shp.HasTable:
                        tbl = shp.Table
                        for r in range(1, tbl.Rows.Count + 1):
                            for c in range(1, tbl.Columns.Count + 1):
                                cell = tbl.Cell(r, c)
                                c_shp = cell.Shape
                                if c_shp.HasTextFrame and c_shp.TextFrame.HasText:
                                    ctxt = c_shp.TextFrame.TextRange.Text.strip()
                                    if not ctxt:
                                        continue
                                    bh = float(c_shp.TextFrame.TextRange.BoundHeight)
                                    ah = float(c_shp.Height) - float(c_shp.TextFrame.MarginTop) - float(c_shp.TextFrame.MarginBottom)
                                    if bh > ah + overflow_tol_pt:
                                        text_height_flags.append({
                                            "slide": idx,
                                            "kind": "table_cell",
                                            "cell": f"R{r}C{c}",
                                            "bound_h_pt": round(bh, 1),
                                            "avail_h_pt": round(ah, 1),
                                            "preview": ctxt.replace("\r", " ")[:70],
                                        })
                except Exception:
                    pass

        grid_paths = build_preview_grids(slide_pngs, out_dir)
        return {
            "pptx": str(pptx_path.resolve()),
            "slide_count": slide_count,
            "slide_size_in": [round(slide_w_pt / 72.0, 3), round(slide_h_pt / 72.0, 3)],
            "slides_dir": str(slides_dir.resolve()),
            "grids": [str(p.resolve()) for p in grid_paths],
            "TEXT_HEIGHT_FLAGS": text_height_flags,
            "footer_metrics": footer_metrics,
        }
    finally:
        if deck is not None:
            try:
                deck.Close()
            except Exception:
                pass
        if app is not None and launched_fresh:
            try:
                if app.Presentations.Count == 0:
                    app.Quit()
            except Exception:
                pass
        try:
            if tmp_copy.exists():
                tmp_copy.unlink()
        except Exception:
            pass
        pythoncom.CoUninitialize()


def main() -> int:
    parser = argparse.ArgumentParser(description="Safe PowerPoint COM renderer + text bound auditor.")
    parser.add_argument("pptx", help="Path to target .pptx file")
    parser.add_argument("--out-dir", default=None, help="Output folder for PNGs and preview grids")
    parser.add_argument("--width", type=int, default=1920, help="Export PNG width (default: 1920)")
    parser.add_argument("--height", type=int, default=1080, help="Export PNG height (default: 1080)")
    parser.add_argument("--footer-y-min", type=float, default=485.0, help="Footer Top threshold in pt (default: 485)")
    parser.add_argument("--overflow-tol", type=float, default=3.0, help="Height overflow tolerance in pt (default: 3.0)")
    parser.add_argument(
        "--use-latest-fallback",
        action="store_true",
        help="If a newer <stem>_updated_*.pptx lock-fallback exists, audit that file instead",
    )
    parser.add_argument("--json", dest="json_out", default=None, help="Optional JSON report path")
    args = parser.parse_args()

    pptx_path = Path(args.pptx)
    if not pptx_path.exists():
        print(f"ERROR: file not found: {pptx_path}", file=sys.stderr)
        return 1

    newer_fb = _find_newer_fallback(pptx_path)
    if newer_fb is not None:
        if args.use_latest_fallback:
            print(f"[INFO] Using newer lock-fallback PPTX: {newer_fb}")
            pptx_path = newer_fb
        else:
            print(
                f"[WARN] Newer lock-fallback file detected: {newer_fb.name}. "
                "Verify you are auditing the latest build (or pass --use-latest-fallback)."
            )

    out_dir = Path(args.out_dir) if args.out_dir else pptx_path.parent / "_ppt_build" / "preview_out"
    result = render_and_audit(
        pptx_path,
        out_dir,
        export_w=args.width,
        export_h=args.height,
        footer_y_min_pt=args.footer_y_min,
        overflow_tol_pt=args.overflow_tol,
    )

    print(f"Rendered {result['slide_count']} slides ({result['pptx']}) -> {result['slides_dir']}")
    print("Preview grids:")
    for g in result["grids"]:
        print(f"  - {g}")
    print(f"TEXT_HEIGHT_FLAGS: {len(result['TEXT_HEIGHT_FLAGS'])}")
    for flag in result["TEXT_HEIGHT_FLAGS"]:
        print(f"  [OVERFLOW] {flag}")

    bad_footers = [f for f in result["footer_metrics"] if not f["single_line_ok"]]
    print(f"Footers checked: {len(result['footer_metrics'])} | issues: {len(bad_footers)}")
    for bf in bad_footers:
        print(f"  [FOOTER] {bf}")

    if args.json_out:
        Path(args.json_out).write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")

    return 0 if (not result["TEXT_HEIGHT_FLAGS"] and not bad_footers) else 1


if __name__ == "__main__":
    raise SystemExit(main())

#!/usr/bin/env python3
"""Inspect a user-supplied .pptx template and prepare a softened velvet background.

Features:
- Reports slide width/height (in), aspect ratio, layouts, and embedded ppt/media images
- Extracts all media files to --out-dir
- Identifies the primary background image and generates a 1920x1080 velvet-softened
  version (bg_velvet.png) that keeps edge texture/sparkle while reducing center noise
  for crisp text legibility.
"""

from __future__ import annotations

import argparse
import io
import json
import sys
import zipfile
from pathlib import Path
from typing import Any

import numpy as np
from PIL import Image, ImageFilter
from pptx import Presentation


def fit_cover(img: Image.Image, target_w: int, target_h: int) -> Image.Image:
    """Scale and center-crop image to fill target_w x target_h without distortion."""
    src_w, src_h = img.size
    scale = max(target_w / src_w, target_h / src_h)
    new_w = max(target_w, int(round(src_w * scale)))
    new_h = max(target_h, int(round(src_h * scale)))
    resized = img.resize((new_w, new_h), Image.Resampling.LANCZOS)
    left = (new_w - target_w) // 2
    top = (new_h - target_h) // 2
    return resized.crop((left, top, left + target_w, top + target_h))


def build_velvet_bg(
    src_img: Image.Image,
    out_path: Path,
    width: int = 1920,
    height: int = 1080,
    blur_radius: float = 1.1,
    veil_hex: str = "#071022",
    center_alpha: float = 0.54,
    edge_alpha: float = 0.22,
) -> None:
    """Apply subtle Gaussian blur + radial midnight-navy veil over center reading zone."""
    base = fit_cover(src_img.convert("RGB"), width, height)
    if blur_radius > 0:
        base = base.filter(ImageFilter.GaussianBlur(radius=blur_radius))

    arr = np.asarray(base, dtype=np.float32)

    # Normalized elliptical distance from center (0 at center, ~1 at corners)
    y = np.linspace(-1.0, 1.0, height, dtype=np.float32)[:, None]
    x = np.linspace(-1.0, 1.0, width, dtype=np.float32)[None, :]
    r = np.sqrt((x / 1.05) ** 2 + (y / 0.95) ** 2)
    t = np.clip(r, 0.0, 1.0)
    # Smoothstep falloff: calm velvet veil across center, brighter edge texture
    smooth = t * t * (3.0 - 2.0 * t)
    alpha = (center_alpha * (1.0 - smooth) + edge_alpha * smooth)[..., None]

    hx = veil_hex.lstrip("#")
    veil = np.array([int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)], dtype=np.float32)

    blended = arr * (1.0 - alpha) + veil * alpha
    out_img = Image.fromarray(np.clip(blended, 0, 255).astype(np.uint8), mode="RGB")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_img.save(str(out_path), format="PNG", optimize=True)


def inspect_template(
    pptx_path: Path,
    out_dir: Path,
    blur_radius: float = 1.1,
    veil_hex: str = "#071022",
    center_alpha: float = 0.54,
    edge_alpha: float = 0.22,
) -> dict[str, Any]:
    prs = Presentation(str(pptx_path))
    slide_w_in = round(prs.slide_width.inches, 3)
    slide_h_in = round(prs.slide_height.inches, 3)
    layouts = [ly.name for ly in prs.slide_layouts]

    out_dir.mkdir(parents=True, exist_ok=True)
    media_entries: list[dict[str, Any]] = []
    best_candidate: tuple[int, Path, Image.Image, float] | None = None

    with zipfile.ZipFile(str(pptx_path), "r") as zf:
        for info in zf.infolist():
            if not info.filename.startswith("ppt/media/"):
                continue
            data = zf.read(info.filename)
            name = Path(info.filename).name
            dest = out_dir / name
            dest.write_bytes(data)

            entry: dict[str, Any] = {
                "zip_path": info.filename,
                "saved_path": str(dest),
                "size_kb": round(len(data) / 1024.0, 1),
            }
            try:
                img = Image.open(io.BytesIO(data))
                w, h = img.size
                rgb = img.convert("RGB")
                mean_luma = float(np.asarray(rgb.resize((96, 54))).mean())
                entry.update({
                    "width": w,
                    "height": h,
                    "aspect": round(w / h, 3) if h else 0.0,
                    "mean_luma_0_255": round(mean_luma, 1),
                    "is_dark": mean_luma < 110.0,
                })
                area = w * h
                if w >= 800 and h >= 450:
                    if best_candidate is None or area > best_candidate[0]:
                        best_candidate = (area, dest, rgb, mean_luma)
            except Exception:
                entry["note"] = "non-raster or unsupported image format"
            media_entries.append(entry)

    velvet_path: str | None = None
    recommended_theme = "THEME_WHITE"
    if best_candidate is not None:
        _, raw_path, raw_rgb, mean_luma = best_candidate
        if mean_luma < 125.0:
            recommended_theme = "THEME_STARFIELD_A"
            vp = out_dir / "bg_velvet.png"
            build_velvet_bg(
                raw_rgb,
                vp,
                blur_radius=blur_radius,
                veil_hex=veil_hex,
                center_alpha=center_alpha,
                edge_alpha=edge_alpha,
            )
            velvet_path = str(vp)
        else:
            recommended_theme = "THEME_WHITE"

    return {
        "template": str(pptx_path),
        "slide_width_in": slide_w_in,
        "slide_height_in": slide_h_in,
        "slide_count": len(prs.slides),
        "layouts": layouts,
        "media": media_entries,
        "recommended_theme": recommended_theme,
        "primary_bg_raw": str(best_candidate[1]) if best_candidate else None,
        "velvet_bg_path": velvet_path,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Inspect a .pptx template and build a velvet-softened background.")
    parser.add_argument("template", help="Path to template .pptx")
    parser.add_argument("--out-dir", default="_ppt_build/template_assets", help="Directory for extracted media")
    parser.add_argument("--blur", type=float, default=1.1, help="Gaussian blur radius (default: 1.1)")
    parser.add_argument("--veil-hex", default="#071022", help="Radial veil color hex (default: #071022)")
    parser.add_argument("--center-alpha", type=float, default=0.54, help="Center veil alpha 0..1 (default: 0.54)")
    parser.add_argument("--edge-alpha", type=float, default=0.22, help="Edge veil alpha 0..1 (default: 0.22)")
    args = parser.parse_args()

    tpl = Path(args.template)
    if not tpl.exists():
        print(f"ERROR: template not found: {tpl}", file=sys.stderr)
        return 1

    info = inspect_template(
        tpl,
        Path(args.out_dir),
        blur_radius=args.blur,
        veil_hex=args.veil_hex,
        center_alpha=args.center_alpha,
        edge_alpha=args.edge_alpha,
    )
    print(json.dumps(info, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

"""Signature image validation, conversion (any format -> clean PNG), and storage helpers.

Supports PNG, JPEG, JPG, WEBP, BMP, GIF, TIFF via Pillow.
Normalizes to crisp RGBA PNG with bounded dimensions for reliable Excel COM embedding.
"""
from __future__ import annotations

import io
from pathlib import Path
from typing import Optional

from PIL import Image, ImageOps  # type: ignore

from .config import SIGNATURES_DIR

MAX_SIG_WIDTH = 900
MAX_SIG_HEIGHT = 360
MAX_UPLOAD_BYTES = 10 * 1024 * 1024  # 10 MB


def save_signature_image(raw_bytes: bytes, dest_filename: str) -> Path:
    """Validate any image format and save as a clean PNG inside SIGNATURES_DIR."""
    if not raw_bytes:
        raise ValueError("Uploaded file is empty.")
    if len(raw_bytes) > MAX_UPLOAD_BYTES:
        raise ValueError("Signature image is too large (max 10 MB).")

    try:
        with Image.open(io.BytesIO(raw_bytes)) as img:
            img = ImageOps.exif_transpose(img)
            # Convert any mode (P, CMYK, L, RGB, RGBA) cleanly to RGBA PNG
            if img.mode != "RGBA":
                img = img.convert("RGBA")
            img.thumbnail((MAX_SIG_WIDTH, MAX_SIG_HEIGHT), Image.Resampling.LANCZOS)

            SIGNATURES_DIR.mkdir(parents=True, exist_ok=True)
            safe_name = Path(dest_filename).name
            if not safe_name.lower().endswith(".png"):
                safe_name = f"{Path(safe_name).stem}.png"
            out_path = SIGNATURES_DIR / safe_name
            img.save(str(out_path), format="PNG", optimize=True)
            return out_path
    except ValueError:
        raise
    except Exception as exc:
        raise ValueError(
            f"Unsupported or invalid image file. Upload PNG, JPG, JPEG, WEBP, BMP, or GIF. ({exc})"
        )


def resolve_signature_path(filename: Optional[str]) -> Optional[Path]:
    """Safely resolve a filename strictly inside SIGNATURES_DIR (prevents path traversal)."""
    if not filename:
        return None
    p = (SIGNATURES_DIR / Path(filename).name).resolve()
    if p.parent != SIGNATURES_DIR.resolve():
        return None
    return p if p.exists() else None


def delete_signature_file(filename: Optional[str]) -> bool:
    p = resolve_signature_path(filename)
    if p and p.exists():
        p.unlink(missing_ok=True)
        return True
    return False

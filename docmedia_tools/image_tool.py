"""image_resize_batch: batch resize / format conversion with Pillow."""
from __future__ import annotations

from pathlib import Path

from PIL import Image, ImageOps

from .common import file_result

FORMAT_EXT = {"JPEG": ".jpg", "PNG": ".png", "WEBP": ".webp", "BMP": ".bmp"}


def image_resize_batch(input_paths: list, output_dir: str,
                       width: int | None = None, height: int | None = None,
                       output_format: str | None = None,
                       quality: int = 90, keep_aspect: bool = True) -> dict:
    if not input_paths or not isinstance(input_paths, list):
        raise ValueError("input_paths must be a non-empty array")
    if width is None and height is None and not output_format:
        raise ValueError("provide width and/or height, or output_format")
    if (width is not None and int(width) <= 0) or (height is not None and int(height) <= 0):
        raise ValueError("width/height must be positive")
    fmt = output_format.upper() if output_format else None
    if fmt == "JPG":
        fmt = "JPEG"
    if fmt and fmt not in FORMAT_EXT:
        raise ValueError(f"unsupported output_format {output_format!r}; use JPEG/PNG/WEBP/BMP")
    quality = max(1, min(100, int(quality)))

    out_dir = Path(output_dir).expanduser()
    out_dir.mkdir(parents=True, exist_ok=True)

    results, errors = [], []
    for raw in input_paths:
        src = Path(str(raw)).expanduser()
        try:
            if not src.is_file():
                raise ValueError(f"file not found: {raw}")
            with Image.open(src) as im:
                im = ImageOps.exif_transpose(im)
                orig_w, orig_h = im.size
                target_w, target_h = orig_w, orig_h
                if width and height:
                    if keep_aspect:
                        scale = min(int(width) / orig_w, int(height) / orig_h)
                        target_w = max(1, round(orig_w * scale))
                        target_h = max(1, round(orig_h * scale))
                    else:
                        target_w, target_h = int(width), int(height)
                elif width:
                    target_w = int(width)
                    target_h = max(1, round(orig_h * target_w / orig_w)) if keep_aspect else orig_h
                elif height:
                    target_h = int(height)
                    target_w = max(1, round(orig_w * target_h / orig_h)) if keep_aspect else orig_w
                if (target_w, target_h) != (orig_w, orig_h):
                    im = im.resize((target_w, target_h), Image.LANCZOS)
                save_fmt = fmt or (im.format if im.format in FORMAT_EXT else "PNG")
                if save_fmt == "JPEG" and im.mode in ("RGBA", "LA", "P"):
                    background = Image.new("RGB", im.size, (255, 255, 255))
                    rgba = im.convert("RGBA")
                    background.paste(rgba, mask=rgba.split()[-1])
                    im = background
                elif save_fmt == "JPEG" and im.mode != "RGB":
                    im = im.convert("RGB")
                out = out_dir / (src.stem + FORMAT_EXT[save_fmt])
                save_kwargs = {"quality": quality} if save_fmt in ("JPEG", "WEBP") else {}
                im.save(out, save_fmt, **save_kwargs)
            entry = file_result(out)
            entry.update({"input_path": str(src.resolve()),
                          "original_size": [orig_w, orig_h],
                          "output_size": [target_w, target_h],
                          "format": save_fmt})
            results.append(entry)
        except Exception as exc:  # per-file errors don't fail the batch
            errors.append({"input_path": str(raw), "error": str(exc)})

    return {"output_dir": str(out_dir.resolve()), "converted": len(results),
            "failed": len(errors), "files": results, "errors": errors}

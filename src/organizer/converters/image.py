"""图片转换：把图片转为 A4 竖向 PDF。"""

from __future__ import annotations

import os
import tempfile
from pathlib import Path

from ..config import A4_W, A4_H
from ..fs import _org_remove_file, _org_replace_file, _relax_permissions
from .pdf import PdfConfig, _import_pymupdf


def _import_pil():
    try:
        from PIL import Image, ImageOps
    except ImportError:
        raise RuntimeError("缺少依赖 Pillow，请先执行：pip install pillow") from None
    return Image, ImageOps


def prepare_image(src: Path, dst_jpg: Path, max_px: int, rotate_landscape: bool) -> Path:
    """把图片转成适合嵌入 PDF 的 JPEG：纠正 EXIF 方向、横向顺时针旋转 90°、限制像素。"""
    Image, ImageOps = _import_pil()
    resample = getattr(Image, "Resampling", Image).LANCZOS
    # PIL 的 ROTATE_270 是顺时针旋转 90°：把横向图片转成竖向
    rotate_cw_90 = getattr(getattr(Image, "Transpose", Image), "ROTATE_270", 270)
    with Image.open(src) as im:
        im = ImageOps.exif_transpose(im)
        if im.mode in ("RGBA", "LA", "P"):
            rgba = im.convert("RGBA")
            bg = Image.new("RGB", rgba.size, "white")
            bg.paste(rgba, mask=rgba.split()[-1])
            im = bg
        elif im.mode != "RGB":
            im = im.convert("RGB")
        w, h = im.size
        if rotate_landscape and w > h:
            im = im.transpose(rotate_cw_90)
            w, h = im.size
        if max_px and max(w, h) > max_px:
            scale = max_px / max(w, h)
            im = im.resize(
                (max(1, round(w * scale)), max(1, round(h * scale))), resample
            )
        im.save(dst_jpg, "JPEG", quality=92, optimize=True)
    return dst_jpg


def convert_image_file(src: Path, dst: Path, cfg: PdfConfig, rotate_landscape: bool) -> int:
    """把一张图片放入一张 A4 竖向页面，输出 PDF，返回 1。"""
    pymupdf = _import_pymupdf()
    dst.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(dir=dst.parent, prefix=".img-", suffix=".tmp.pdf")
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        _org_remove_file(tmp_path)
    except OSError:
        pass
    doc = None
    try:
        with tempfile.TemporaryDirectory() as td:
            jpg = Path(td) / "image.jpg"
            prepare_image(src, jpg, cfg.max_image_px, rotate_landscape)
            doc = pymupdf.open()
            page = doc.new_page(width=A4_W, height=A4_H)
            page.insert_image(cfg.content_rect(), filename=str(jpg), keep_proportion=True)
            doc.save(str(tmp_path))
            doc.close()
            doc = None
        _org_replace_file(tmp_path, dst)
        _relax_permissions(dst)
        return 1
    finally:
        if doc is not None:
            doc.close()
        if tmp_path.exists():
            try:
                _org_remove_file(tmp_path)
            except OSError:
                pass

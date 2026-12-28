"""PDF 转换：把源 PDF 每页放入 A4 竖向页面。"""

from __future__ import annotations

import os
import tempfile
from dataclasses import dataclass
from pathlib import Path

from ..config import A4_W, A4_H, MM
from ..fs import _org_remove_file, _org_replace_file, _relax_permissions


def _import_pymupdf():
    try:
        import pymupdf
    except ImportError:
        try:
            import fitz as pymupdf  # type: ignore
        except ImportError:
            raise RuntimeError("缺少依赖 PyMuPDF，请先执行：pip install pymupdf") from None
    return pymupdf


@dataclass
class PdfConfig:
    margin: float = 12.0 * MM
    bottom_margin: float = 12.0 * MM
    max_image_px: int = 3000

    def content_rect(self):
        pymupdf = _import_pymupdf()
        return pymupdf.Rect(
            self.margin,
            self.margin,
            A4_W - self.margin,
            A4_H - self.bottom_margin,
        )


def convert_pdf_file(src: Path, dst: Path, cfg: PdfConfig, rotate_landscape: bool) -> int:
    """把源 PDF 的每一页放入一张 A4 竖向页面，输出新 PDF，返回页数。"""
    pymupdf = _import_pymupdf()
    dst.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(dir=dst.parent, prefix=".pdf-", suffix=".tmp.pdf")
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        _org_remove_file(tmp_path)
    except OSError:
        pass
    doc = None
    try:
        src_doc = pymupdf.open(str(src))
        try:
            doc = pymupdf.open()
            rect = cfg.content_rect()
            for pno in range(src_doc.page_count):
                sp = src_doc[pno]
                rot = 270 if (rotate_landscape and sp.rect.width > sp.rect.height + 1) else 0
                page = doc.new_page(width=A4_W, height=A4_H)
                page.show_pdf_page(rect, src_doc, pno, rotate=rot)
            page_count = doc.page_count
            doc.save(str(tmp_path))
            doc.close()
            doc = None
        finally:
            src_doc.close()
        _org_replace_file(tmp_path, dst)
        _relax_permissions(dst)
        return page_count
    finally:
        if doc is not None:
            doc.close()
        if tmp_path.exists():
            try:
                _org_remove_file(tmp_path)
            except OSError:
                pass

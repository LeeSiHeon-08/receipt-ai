"""파일(PPTX·PDF·XLSX·DOCX·이미지·ZIP)에서 영수증이 들어 있을 수 있는 이미지를 모두 꺼낸다.

- PPTX: 슬라이드의 그림(그룹 안 그림 포함)을 읽고, 슬라이드에서 잘라 쓴 부분(crop)은 잘린 대로 반영한다.
- PDF : 페이지를 통째로 렌더링한다(스캔본·디지털 영수증 모두 처리).
- XLSX: 시트에 붙은 그림과 그 위치(셀)를 읽는다. 못 찾으면 xl/media 안의 그림을 모두 쓴다.
- ZIP : 안의 파일을 같은 방식으로 다시 처리한다(한글 파일명 cp949 처리).
"""
from __future__ import annotations

import hashlib
import io
import re
import tempfile
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from PIL import Image, ImageOps

try:  # 아이폰 HEIC 사진
    import pillow_heif  # type: ignore

    pillow_heif.register_heif_opener()
except Exception:  # pragma: no cover
    pass

IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff", ".gif", ".heic", ".heif"}
MIN_SIDE = 150      # 로고·아이콘 같은 작은 그림은 건너뜀
MAX_SIDE = 3000     # 너무 큰 그림은 줄여서 보냄
PDF_DPI = 200

VOUCHER_RE = re.compile(r"\[(\d{8}-\d{3,5})\]")
VOUCHER_RE2 = re.compile(r"(?<!\d)(\d{8}-\d{4})(?!\d)")


def voucher_from_name(name: str) -> str | None:
    """파일명 대괄호 안의 전표번호. 예: '[20261127-0015] 영수증.pptx' -> '20261127-0015'"""
    m = VOUCHER_RE.search(name) or VOUCHER_RE2.search(name)
    return m.group(1) if m else None


@dataclass
class SourceImage:
    jpeg: bytes
    width: int
    height: int
    sha1: str
    file_name: str
    file_type: str
    voucher_no: str | None
    location: dict = field(default_factory=dict)

    @property
    def location_label(self) -> str:
        loc = self.location
        t = self.file_type
        if t == "pptx":
            return f"{loc.get('slide')}쪽 · 그림 {loc.get('index')}"
        if t == "pdf":
            return f"{loc.get('page')}쪽"
        if t == "xlsx":
            where = loc.get("cell") or f"그림 {loc.get('index')}"
            return f"{loc.get('sheet')} 시트 · {where}" if loc.get("sheet") else where
        if t == "image":
            return "이미지"
        return f"그림 {loc.get('index', 1)}"


# ---------------------------------------------------------------- 이미지 정리
def _normalize(raw: bytes) -> tuple[bytes, int, int] | None:
    try:
        im = Image.open(io.BytesIO(raw))
        im.load()
    except Exception:
        return None  # EMF/WMF 등 열 수 없는 형식
    try:
        im = ImageOps.exif_transpose(im)
    except Exception:
        pass
    if im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGBA")
        bg = Image.new("RGB", im.size, (255, 255, 255))
        bg.paste(im, mask=im.split()[-1])
        im = bg
    else:
        im = im.convert("RGB")
    w, h = im.size
    if min(w, h) < MIN_SIDE:
        return None
    s = MAX_SIDE / max(w, h)
    if s < 1:
        im = im.resize((round(w * s), round(h * s)), Image.LANCZOS)
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=92)
    return buf.getvalue(), im.size[0], im.size[1]


def _apply_crop(raw: bytes, l: float, t: float, r: float, b: float) -> bytes:
    """PPT에서 그림을 잘라 쓴 경우, 슬라이드에 보이는 부분만 남긴다."""
    if max(l, t, r, b) < 0.001:
        return raw
    try:
        im = Image.open(io.BytesIO(raw))
        im.load()
        w, h = im.size
        box = (int(w * max(l, 0)), int(h * max(t, 0)), int(w * (1 - max(r, 0))), int(h * (1 - max(b, 0))))
        if box[2] - box[0] < 10 or box[3] - box[1] < 10:
            return raw
        buf = io.BytesIO()
        im.crop(box).save(buf, "PNG")
        return buf.getvalue()
    except Exception:
        return raw


def _make(raw: bytes, file_name: str, file_type: str, location: dict) -> SourceImage | None:
    n = _normalize(raw)
    if not n:
        return None
    data, w, h = n
    return SourceImage(
        jpeg=data, width=w, height=h, sha1=hashlib.sha1(data).hexdigest(),
        file_name=file_name, file_type=file_type,
        voucher_no=voucher_from_name(file_name), location=location,
    )


def _media_from_zip(path: Path, prefix: str, file_name: str, file_type: str) -> list[SourceImage]:
    out: list[SourceImage] = []
    with zipfile.ZipFile(path) as z:
        names = sorted(n for n in z.namelist() if n.startswith(prefix) and Path(n).suffix.lower() in IMAGE_EXTS)
        for i, n in enumerate(names, 1):
            img = _make(z.read(n), file_name, file_type, {"index": i, "media": Path(n).name})
            if img:
                out.append(img)
    return out


# ---------------------------------------------------------------- 형식별
def from_pptx(path: Path, file_name: str) -> list[SourceImage]:
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    def walk(shapes):
        for sh in shapes:
            try:
                if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                    yield from walk(sh.shapes)
                    continue
            except Exception:
                pass
            yield sh

    out: list[SourceImage] = []
    prs = Presentation(str(path))
    for si, slide in enumerate(prs.slides, 1):
        shapes = list(walk(slide.shapes))
        try:  # 위→아래, 왼쪽→오른쪽 순서
            shapes.sort(key=lambda s: ((s.top or 0) // 200000, s.left or 0))
        except Exception:
            pass
        idx = 0
        for sh in shapes:
            try:
                blob = sh.image.blob
            except Exception:
                continue
            crop = [float(getattr(sh, k, 0) or 0) for k in ("crop_left", "crop_top", "crop_right", "crop_bottom")]
            img = _make(_apply_crop(blob, *crop), file_name, "pptx", {"slide": si, "index": idx + 1})
            if img:
                idx += 1
                out.append(img)
    if not out:
        out = _media_from_zip(path, "ppt/media/", file_name, "pptx")
    return out


def from_pdf(path: Path, file_name: str) -> list[SourceImage]:
    import pymupdf as fitz

    out: list[SourceImage] = []
    with fitz.open(str(path)) as doc:
        for pi, page in enumerate(doc, 1):
            zoom = PDF_DPI / 72
            longest = max(page.rect.width, page.rect.height) * zoom
            if longest > 4000:
                zoom *= 4000 / longest
            pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
            img = _make(pix.tobytes("png"), file_name, "pdf", {"page": pi})
            if img:
                out.append(img)
    return out


def from_xlsx(path: Path, file_name: str) -> list[SourceImage]:
    out: list[SourceImage] = []
    try:
        from openpyxl import load_workbook
        from openpyxl.utils import get_column_letter

        wb = load_workbook(str(path), data_only=True)
        for ws in wb.worksheets:
            imgs = list(getattr(ws, "_images", []))

            def pos(im):
                f = getattr(im.anchor, "_from", None)
                return (f.row, f.col) if f is not None else (0, 0)

            imgs.sort(key=pos)
            for i, im in enumerate(imgs, 1):
                try:
                    raw = im._data()
                except Exception:
                    continue
                f = getattr(im.anchor, "_from", None)
                cell = f"{get_column_letter(f.col + 1)}{f.row + 1}" if f is not None else None
                img = _make(raw, file_name, "xlsx", {"sheet": ws.title, "cell": cell, "index": i})
                if img:
                    out.append(img)
    except Exception:
        out = []
    if not out:  # 셀 안에 넣은 그림 등 openpyxl이 못 읽는 경우
        out = _media_from_zip(path, "xl/media/", file_name, "xlsx")
    return out


def _zip_member_name(info: zipfile.ZipInfo) -> str:
    if info.flag_bits & 0x800:
        return info.filename
    try:
        return info.filename.encode("cp437").decode("cp949")
    except Exception:
        return info.filename


def from_zip(path: Path, file_name: str) -> list[SourceImage]:
    out: list[SourceImage] = []
    with zipfile.ZipFile(path) as z, tempfile.TemporaryDirectory() as td:
        for k, info in enumerate(z.infolist()):
            if info.is_dir():
                continue
            name = _zip_member_name(info)
            base = Path(name).name
            if not base or base.startswith(".") or "__MACOSX" in name:
                continue
            dest = Path(td) / f"{k:04d}{Path(base).suffix}"
            dest.write_bytes(z.read(info))
            # 폴더 경로를 이름에 남겨 '연습' 폴더 등을 구분할 수 있게 한다
            out.extend(extract_images(dest, f"{file_name}/{name}"))
    return out


def extract_images(path: str | Path, display_name: str | None = None) -> list[SourceImage]:
    path = Path(path)
    name = display_name or path.name
    ext = Path(name).suffix.lower() or path.suffix.lower()
    if ext == ".pptx":
        return from_pptx(path, name)
    if ext == ".pdf":
        return from_pdf(path, name)
    if ext in (".xlsx", ".xlsm"):
        return from_xlsx(path, name)
    if ext == ".docx":
        return _media_from_zip(path, "word/media/", name, "docx")
    if ext == ".zip":
        return from_zip(path, name)
    if ext in IMAGE_EXTS or not ext:
        img = _make(path.read_bytes(), name, "image", {"index": 1})
        return [img] if img else []
    raise ValueError(f"지원하지 않는 형식입니다: {ext}")

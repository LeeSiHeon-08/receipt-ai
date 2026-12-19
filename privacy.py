"""카드번호·카드 소유자 확실하게 가리기

AI가 주는 좌표(bbox)는 몇 % 어긋나기 쉬워서, 다음 방식으로 줄 단위로 가린다.
1) OpenCV로 영수증 이미지를 글자 줄 단위로 나눈다.
2) 줄마다 번호를 붙인 이미지를 AI에 보여 주고 '카드번호·카드 소유자·회원번호가 있는 줄 번호'만 고르게 한다.
   (숫자 읽기는 정확하므로 좌표보다 훨씬 안정적)
3) 고른 줄은 영수증 가로 폭 전체를 위아래 여유를 두고 칠한다.
AI가 주는 영역(mask_regions)도 함께 칠한다. 줄을 못 나누면 '확인 필요'를 표시한다.
"""
from __future__ import annotations

import io

import numpy as np
from PIL import Image, ImageDraw, ImageFont

try:
    import cv2
except Exception:  # pragma: no cover
    cv2 = None

PRIVACY_PROMPT = """이미지 왼쪽의 빨간 숫자는 영수증 글자 줄의 번호다.
다음 정보가 적힌 줄 번호를 모두 골라라. 일부가 * 로 가려진 경우도 포함한다.
- 카드번호 (예: 9410-12**-****-3456, 5311********1234)
- 카드 소유자 이름, 회원 이름, 고객명, 서명
- 회원번호, 고객 휴대폰 번호, 포인트카드 번호
승인번호, 가맹점명, 가맹점 주소·전화번호, 사업자번호, 금액, 날짜는 고르지 않는다.
없으면 빈 배열을 준다."""

PRIVACY_SCHEMA = {
    "type": "object", "additionalProperties": False,
    "properties": {"lines": {"type": "array", "items": {"type": "integer"}}},
    "required": ["lines"],
}


def text_lines(im: Image.Image) -> list[tuple[int, int, int, int]]:
    """영수증 이미지에서 글자 줄 영역 [(y0, y1, x0, x1), ...] (위→아래)."""
    if cv2 is None:
        return []
    g = np.array(im.convert("L"))
    h, w = g.shape
    s = 900 / w if w > 900 else 1.0
    if s != 1.0:
        g = cv2.resize(g, (int(w * s), int(h * s)), interpolation=cv2.INTER_AREA)
    gh, gw = g.shape
    th = cv2.adaptiveThreshold(g, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY_INV, 31, 15)
    # 점선·실선 구분선 제거
    horiz = cv2.morphologyEx(th, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (max(40, gw // 6), 1)))
    th = cv2.subtract(th, horiz)
    d = cv2.dilate(th, cv2.getStructuringElement(cv2.MORPH_RECT, (max(15, gw // 40), 3)))
    n, _, stats, _ = cv2.connectedComponentsWithStats(d, 8)
    boxes = []
    for i in range(1, n):
        x, y, bw, bh, area = stats[i]
        if bh < 6 or bh > gh * 0.12 or bw < 8 or area < 30:
            continue
        boxes.append([y, y + bh, x, x + bw])
    boxes.sort()
    lines: list[list[int]] = []
    for b in boxes:  # 세로로 겹치는 상자를 한 줄로
        if lines:
            L = lines[-1]
            ov = min(L[1], b[1]) - max(L[0], b[0])
            if ov > 0.4 * min(L[1] - L[0], b[1] - b[0]):
                L[0], L[1], L[2], L[3] = min(L[0], b[0]), max(L[1], b[1]), min(L[2], b[2]), max(L[3], b[3])
                continue
        lines.append(list(b))
    inv = 1 / s
    return [(int(a * inv), int(b * inv), int(c * inv), int(e * inv)) for a, b, c, e in lines]


def numbered_image(im: Image.Image, lines) -> bytes:
    """왼쪽 여백에 줄 번호를 단 이미지 (AI에 보여 주는 용도)."""
    w, h = im.size
    margin = max(60, w // 12)
    canvas = Image.new("RGB", (w + margin, h), (255, 255, 255))
    canvas.paste(im.convert("RGB"), (margin, 0))
    dr = ImageDraw.Draw(canvas)
    for i, (y0, y1, x0, x1) in enumerate(lines, 1):
        size = int(min(max((y1 - y0) * 0.9, 14), 40))
        try:
            font = ImageFont.load_default(size=size)
        except TypeError:  # 오래된 Pillow
            font = ImageFont.load_default()
        dr.text((4, (y0 + y1) / 2 - size / 2), str(i), fill=(220, 0, 0), font=font)
        dr.line([(margin, y0 - 1), (w + margin, y0 - 1)], fill=(255, 180, 180), width=1)
    s = 1600 / max(canvas.size)
    if s < 1:
        canvas = canvas.resize((int(canvas.width * s), int(canvas.height * s)), Image.LANCZOS)
    buf = io.BytesIO()
    canvas.save(buf, "JPEG", quality=88)
    return buf.getvalue()


def private_bands(recognizer, crop: Image.Image) -> tuple[list[tuple[int, int, int, int]], bool]:
    """가릴 영역(잘라낸 영수증 기준 픽셀 상자) 목록과 성공 여부."""
    lines = text_lines(crop)
    if not lines or len(lines) > 150:
        return [], False
    picked = recognizer.private_lines(numbered_image(crop, lines))
    if picked is None:
        return [], False
    w, _ = crop.size
    out = []
    for k in picked:
        if 1 <= k <= len(lines):
            y0, y1, _, _ = lines[k - 1]
            pad = max(4, int((y1 - y0) * 0.35))
            out.append((0, max(0, y0 - pad), w, y1 + pad))  # 가로 폭 전체
    return out, True

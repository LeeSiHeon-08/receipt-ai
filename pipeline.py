"""파일들 → 이미지 추출 → (병렬) AI 인식 → 정밀 재판독 → 같은 결제 묶기 → 규칙 점검 → 중복 의심 → 결과 저장."""
from __future__ import annotations

import io
import json
import re
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

import os

from PIL import Image, ImageDraw, ImageFilter

from extractor import SourceImage, extract_images
from validate import bizno_valid, check_receipt, expense_amount, format_bizno, reconcile_tax, to_num

FIELD_KEYS = ["date", "time", "vendor", "vendor_ko", "biz_no", "approval_no", "address_city", "payment_method",
              "currency", "total", "supply", "vat", "tax_free", "items_summary", "vat_printed"]


# ---------------------------------------------------------------- 좌표 도우미
def _box(b, w, h, pad=0.0):
    """0~1000 정규화 [x0,y0,x1,y1] → 픽셀 박스 (pad: 이미지 대비 비율)"""
    if not b or len(b) != 4:
        return (0, 0, w, h)
    x0, y0, x1, y1 = (max(0.0, min(1000.0, float(v))) for v in b)
    x0, x1 = sorted((x0, x1))
    y0, y1 = sorted((y0, y1))
    px, py = pad * w, pad * h
    box = (int(x0 / 1000 * w - px), int(y0 / 1000 * h - py), int(x1 / 1000 * w + px), int(y1 / 1000 * h + py))
    box = (max(0, box[0]), max(0, box[1]), min(w, box[2]), min(h, box[3]))
    if box[2] - box[0] < 20 or box[3] - box[1] < 20:
        return (0, 0, w, h)
    return box


def _area(b):
    if not b or len(b) != 4:
        return 1.0
    return max(0.0, abs(b[2] - b[0]) * abs(b[3] - b[1]) / 1e6)


def _crop_to_full(b, crop_box, w, h):
    """잘라낸 이미지 기준 좌표를 원본 이미지 기준 0~1000 좌표로 바꾼다."""
    cx0, cy0, cx1, cy1 = crop_box
    cw, ch = cx1 - cx0, cy1 - cy0
    return [(cx0 + b[0] / 1000 * cw) / w * 1000, (cy0 + b[1] / 1000 * ch) / h * 1000,
            (cx0 + b[2] / 1000 * cw) / w * 1000, (cy0 + b[3] / 1000 * ch) / h * 1000]


def _jpeg(im: Image.Image, q=90) -> bytes:
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=q)
    return buf.getvalue()


def _mask(im: Image.Image, regions) -> Image.Image:
    """카드번호 등 개인정보 영역을 칠해서 가린다."""
    if not regions:
        return im
    im = im.copy()
    d = ImageDraw.Draw(im)
    w, h = im.size
    for b in regions:
        if not b or len(b) != 4:
            continue
        x0, y0, x1, y1 = (max(0.0, min(1000.0, float(v))) for v in b)
        x0, x1 = sorted((x0, x1))
        y0, y1 = sorted((y0, y1))
        if (y1 - y0) > 250:  # 세로로 이미지 1/4 넘게 덮는 이상한 값은 무시 (영수증 내용이 사라지지 않게)
            continue
        px, py = 0.012 * w, 0.006 * h
        d.rectangle((x0 / 1000 * w - px, y0 / 1000 * h - py, x1 / 1000 * w + px, y1 / 1000 * h + py), fill=(225, 234, 251))
    return im


# ---------------------------------------------------------------- 인식
def _strict_on() -> bool:
    return os.getenv("RECEIPT_STRICT_MASK", "1") != "0"


def _strict_mask(img: SourceImage, receipts: list, recognizer):
    """영수증마다 줄 번호 방식으로 카드번호·소유자 줄을 찾아 가릴 영역에 더한다."""
    from privacy import private_bands
    full = Image.open(io.BytesIO(img.jpeg))
    w, h = full.size
    for r in receipts:
        box = _box(r.get("bbox"), w, h, pad=0.015)
        try:
            bands, ok = private_bands(recognizer, full.crop(box))
        except Exception:
            bands, ok = [], False
        extra = [[(box[0] + x0) / w * 1000, (box[1] + y0) / h * 1000, (box[0] + x1) / w * 1000, (box[1] + y1) / h * 1000]
                 for x0, y0, x1, y1 in bands]
        # AI가 준 개인정보 영역은 좌표가 어긋나기 쉬우므로 영수증 가로 폭 전체로 넓힌다 (세로는 그대로 + 여유)
        bx0, bx1 = box[0] / w * 1000, box[2] / w * 1000
        widened = []
        for m in r.get("mask_regions") or []:
            if m and len(m) == 4:
                y0, y1 = sorted((float(m[1]), float(m[3])))
                pad = max(4.0, (y1 - y0) * 0.4)
                widened.append([bx0, y0 - pad, bx1, y1 + pad])
        r["mask_regions"] = widened + extra
        r["privacy_ok"] = ok


def _recognize_image(img: SourceImage, recognizer, refine: bool) -> dict:
    out = _recognize_image_inner(img, recognizer, refine)
    if _strict_on() and out["receipts"]:
        _strict_mask(img, out["receipts"], recognizer)
    return out


def _recognize_image_inner(img: SourceImage, recognizer, refine: bool) -> dict:
    res = recognizer.recognize(img.jpeg)
    receipts = res.get("receipts") or []
    need = refine and (len(receipts) >= 2 or (len(receipts) == 1 and _area(receipts[0].get("bbox")) < 0.25))
    if not need:
        return {"receipts": receipts, "refined": False}

    # 영수증이 여러 장이거나 작게 찍혔으면, 한 장씩 잘라서 다시 읽는다 (작은 글씨 정확도↑)
    full = Image.open(io.BytesIO(img.jpeg))
    w, h = full.size
    out = []
    for r in receipts:
        box = _box(r.get("bbox"), w, h, pad=0.04)
        if box == (0, 0, w, h):
            out.append(r)
            continue
        try:
            sub = recognizer.recognize(_jpeg(full.crop(box), 92),
                                       "이 이미지는 영수증 한 장을 잘라낸 것이다. 가운데에 있는 영수증 하나만 규칙대로 읽어 줘.")
            cands = sub.get("receipts") or []
        except Exception:
            cands = []
        if not cands:
            out.append(r)
            continue
        best = max(cands, key=lambda c: _area(c.get("bbox")))
        merged = dict(r)
        for k in FIELD_KEYS + ["other_amounts", "legibility", "unreadable_fields", "is_cancel", "doc_type", "notes"]:
            v = best.get(k)
            if v not in (None, "", []):
                merged[k] = v
        merged["mask_regions"] = list(r.get("mask_regions") or []) + [
            _crop_to_full(m, box, w, h) for m in best.get("mask_regions") or [] if m and len(m) == 4]
        out.append(merged)
    return {"receipts": out, "refined": True}


def _merge_group(docs: list[dict]) -> dict:
    """같은 결제(가게 영수증 + 카드전표)를 하나로 합친다. 금액 구성은 가게 영수증, 승인번호는 카드전표 우선."""
    if len(docs) == 1:
        return docs[0]
    pri = {"영수증": 0, "현금영수증": 1, "세금계산서": 1, "해외영수증": 1, "카드매출전표": 2, "기타증빙": 3}
    docs = sorted(docs, key=lambda d: pri.get(d.get("doc_type"), 3))
    m = dict(docs[0])
    for d in docs[1:]:
        for k in FIELD_KEYS:
            if m.get(k) in (None, "") and d.get(k) not in (None, ""):
                m[k] = d[k]
    card = next((d for d in docs if d.get("doc_type") == "카드매출전표" and d.get("approval_no")), None)
    if card:
        m["approval_no"] = card["approval_no"]
    boxes = [d.get("bbox") for d in docs if d.get("bbox") and len(d.get("bbox")) == 4]
    if boxes:
        m["bbox"] = [min(b[0] for b in boxes), min(b[1] for b in boxes), max(b[2] for b in boxes), max(b[3] for b in boxes)]
    m["mask_regions"] = [x for d in docs for x in (d.get("mask_regions") or [])]
    m["privacy_ok"] = all(d.get("privacy_ok", True) for d in docs)
    m["unreadable_fields"] = sorted({f for d in docs for f in (d.get("unreadable_fields") or []) if m.get(f) in (None, "")})
    totals = {to_num(d.get("total")) for d in docs if to_num(d.get("total")) is not None}
    m["_group_conflict"] = len(totals) > 1
    m["_merged_docs"] = [d.get("doc_type") for d in docs]
    return m


def _norm_vendor(v):
    v = re.sub(r"\(주\)|㈜|주식회사", "", v or "")
    return re.sub(r"[\s()\[\]·.,-]", "", v).lower()


# ---------------------------------------------------------------- 실행
def run(files: list[tuple[str | Path, str]], recognizer, out_dir: str | Path, workers: int = 6,
        refine: bool = True, progress=None) -> dict:
    t0 = time.time()
    if getattr(recognizer, "sequential", False):
        workers = 1  # 사내 LLM: 한 번에 1건씩
    out_dir = Path(out_dir)
    (out_dir / "crops").mkdir(parents=True, exist_ok=True)
    (out_dir / "sources").mkdir(parents=True, exist_ok=True)

    def report(stage, done=0, total=0, msg=""):
        if progress:
            progress({"stage": stage, "done": done, "total": total, "message": msg})

    # 1) 이미지 추출
    images: list[SourceImage] = []
    file_info = []
    for i, (path, name) in enumerate(files, 1):
        report("extract", i - 1, len(files), name)
        try:
            imgs = extract_images(path, name)
            images.extend(imgs)
            file_info.append({"file": name, "images": len(imgs), "error": None})
        except Exception as e:
            file_info.append({"file": name, "images": 0, "error": str(e)})

    # 2) 같은 그림은 한 번만 인식
    first_of: dict[str, SourceImage] = {}
    for img in images:
        first_of.setdefault(img.sha1, img)
    uniques = list(first_of.values())

    results: dict[str, dict] = {}
    errors: dict[str, str] = {}
    report("recognize", 0, len(uniques))
    with ThreadPoolExecutor(max_workers=max(1, workers)) as ex:
        futs = {ex.submit(_recognize_image, img, recognizer, refine): img for img in uniques}
        for k, f in enumerate(as_completed(futs), 1):
            img = futs[f]
            try:
                results[img.sha1] = f.result()
            except Exception as e:
                errors[img.sha1] = str(e)
                results[img.sha1] = {"receipts": [], "refined": False}
            report("recognize", k, len(uniques), img.location_label)

    # 3) 결과 정리
    report("assemble", 0, 0)
    records = []
    counters: dict[str, int] = {}
    saved_sources: set[str] = set()
    for img in images:
        res = results.get(img.sha1, {"receipts": []})
        is_dup_image = first_of[img.sha1] is not img
        groups: dict[str, list] = {}
        for r in res["receipts"]:
            g = (r.get("transaction_group") or "").strip() or f"_{id(r)}"
            groups.setdefault(g, []).append(r)

        full = Image.open(io.BytesIO(img.jpeg))
        all_masks = [m for r in res["receipts"] for m in (r.get("mask_regions") or [])]
        if img.sha1 not in saved_sources:
            _mask(full, all_masks).save(out_dir / "sources" / f"{img.sha1}.jpg", "JPEG", quality=85)
            saved_sources.add(img.sha1)

        if not res["receipts"]:
            records.append({
                "id": None, "kind": "no_receipt", "file": img.file_name, "file_type": img.file_type,
                "voucher_no": img.voucher_no, "location": img.location, "location_label": img.location_label,
                "source_url": f"sources/{img.sha1}.jpg", "error": errors.get(img.sha1),
            })
            continue

        for docs in groups.values():
            r = _merge_group(docs)
            key = img.voucher_no or Path(img.file_name).stem
            counters[key] = counters.get(key, 0) + 1
            rid = f"{key}-R{counters[key]:02d}"
            fields = {k: r.get(k) for k in FIELD_KEYS}
            for k in ("total", "supply", "vat", "tax_free"):
                fields[k] = to_num(fields[k])
            fields["biz_no"] = format_bizno(fields.get("biz_no"))
            fields["other_amounts"] = r.get("other_amounts") or []
            swap_note = reconcile_tax(fields)

            issues = check_receipt({**fields, "legibility": r.get("legibility"), "is_cancel": r.get("is_cancel"),
                                    "unreadable_fields": r.get("unreadable_fields")})
            if swap_note:
                issues.append({"level": "info", "code": "TAX_SWAP", "message": swap_note})
            if r.get("_group_conflict"):
                issues.append({"level": "warn", "code": "GROUP_CONFLICT", "message": "함께 찍힌 영수증과 카드전표의 금액이 다릅니다"})
            if is_dup_image:
                issues.append({"level": "warn", "code": "DUP_IMAGE",
                               "message": f"같은 사진이 {first_of[img.sha1].file_name} {first_of[img.sha1].location_label}에도 있습니다 (중복 집계 주의)"})

            box = _box(r.get("bbox"), full.width, full.height, pad=0.015)
            crop_name = f"{re.sub(r'[^0-9A-Za-z가-힣_-]', '_', rid)}_{img.sha1[:6]}.jpg"
            masked_crop = _mask(full, all_masks).crop(box)
            masked_crop.save(out_dir / "crops" / crop_name, "JPEG", quality=88)
            privacy_ok = r.get("privacy_ok", not _strict_on())
            blur_name = None
            if not privacy_ok:
                issues.append({"level": "info", "code": "PRIVACY", "message": "줄 단위 가리기를 하지 못해 AI가 찾은 개인정보 위치만 가렸습니다. 시연 전에 한 번 확인하세요"})

            records.append({
                "id": rid, "kind": "receipt", "file": img.file_name, "file_type": img.file_type,
                "voucher_no": img.voucher_no, "location": img.location, "location_label": img.location_label,
                "bbox": r.get("bbox"), "doc_type": r.get("doc_type"), "merged_docs": r.get("_merged_docs"),
                "fields": fields, "expense_amount": expense_amount(fields),
                "biz_no_valid": bizno_valid(fields.get("biz_no")),
                "is_cancel": bool(r.get("is_cancel")), "legibility": r.get("legibility"),
                "unreadable_fields": r.get("unreadable_fields") or [], "notes": r.get("notes"),
                "refined": res.get("refined", False), "image_sha1": img.sha1, "is_duplicate_image": is_dup_image,
                "crop_url": f"crops/{crop_name}", "source_url": f"sources/{img.sha1}.jpg",
                "privacy_ok": privacy_ok, "blur_url": f"crops/{blur_name}" if blur_name else None,
                "issues": issues,
            })

    # 4) 다른 사진인데 같은 거래로 보이는 건 → 중복 의심 (다른 거래일 수도 있어 '의심'으로만 표시)
    recs = [r for r in records if r["kind"] == "receipt" and not r["is_duplicate_image"]]
    for i, a in enumerate(recs):
        fa = a["fields"]
        if fa["total"] is None or not fa["date"]:
            continue
        for b in recs[i + 1:]:
            fb = b["fields"]
            if fb["total"] != fa["total"] or fb["date"] != fa["date"]:
                continue
            same_vendor = _norm_vendor(fa["vendor"]) and _norm_vendor(fa["vendor"]) == _norm_vendor(fb["vendor"])
            if fa.get("approval_no") and fb.get("approval_no"):
                same = fa["approval_no"] == fb["approval_no"]
            else:
                same = same_vendor and (fa.get("time") == fb.get("time") or not fa.get("time") or not fb.get("time"))
            if same:
                for x, y in ((a, b), (b, a)):
                    x["issues"].append({"level": "warn", "code": "DUP_SUSPECT",
                                        "message": f"{y['id']}({y['location_label']})와 날짜·거래처·금액이 같습니다 (중복 의심, 다른 거래일 수 있음)"})

    for r in records:
        if r["kind"] == "receipt":
            r["status"] = "확인 필요" if any(i["level"] == "warn" for i in r["issues"]) else "인식 완료"
            r["duplicate"] = any(i["code"] in ("DUP_IMAGE", "DUP_SUSPECT") for i in r["issues"])

    rec_only = [r for r in records if r["kind"] == "receipt"]
    summary = {
        "files": len(files), "images": len(images), "unique_images": len(uniques),
        "receipts": len(rec_only),
        "ok": sum(r["status"] == "인식 완료" for r in rec_only),
        "check": sum(r["status"] == "확인 필요" for r in rec_only),
        "duplicate": sum(r["duplicate"] for r in rec_only),
        "no_receipt_images": sum(r["kind"] == "no_receipt" for r in records),
        "errors": len(errors),
        "first_error": next(iter(errors.values()), None),
        "model": getattr(recognizer, "model", None),
        "seconds": round(time.time() - t0, 1),
    }
    result = {"summary": summary, "files": file_info, "records": records}
    (out_dir / "results.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    report("done", 1, 1)
    return result

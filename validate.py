"""영수증 한 장의 값을 코드 규칙으로 점검한다. (AI는 읽기만, 판단은 코드)"""
from __future__ import annotations

import re


def to_num(v):
    if v is None:
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        f = float(v)
    else:
        s = re.sub(r"[^\d.\-]", "", str(v))
        try:
            f = float(s) if s not in ("", "-", ".") else None
        except ValueError:
            return None
        if f is None:
            return None
    return int(f) if f.is_integer() else round(f, 2)


def bizno_valid(s: str | None) -> bool | None:
    """사업자등록번호 체크섬. 값이 없으면 None."""
    if not s:
        return None
    d = [int(c) for c in re.sub(r"\D", "", s)]
    if len(d) != 10:
        return False
    w = [1, 3, 7, 1, 3, 7, 1, 3, 5]
    t = sum(a * b for a, b in zip(d[:9], w)) + (d[8] * 5) // 10
    return (10 - t % 10) % 10 == d[9]


def format_bizno(s: str | None) -> str | None:
    if not s:
        return s
    d = re.sub(r"\D", "", s)
    return f"{d[:3]}-{d[3:5]}-{d[5:]}" if len(d) == 10 else s


def _won(x: float) -> str:
    return f"{x:,.0f}원"


def check_receipt(r: dict) -> list[dict]:
    """issues: [{level: warn|info, code, message}]"""
    issues: list[dict] = []

    def add(level, code, msg):
        issues.append({"level": level, "code": code, "message": msg})

    total, supply, vat, tf = (to_num(r.get(k)) for k in ("total", "supply", "vat", "tax_free"))
    others = sum(to_num(o.get("amount")) or 0 for o in r.get("other_amounts") or [])
    krw = (r.get("currency") or "KRW").upper() == "KRW"

    if r.get("legibility") == "판독어려움":
        add("warn", "BLURRY", "사진이 흐려 값이 정확하지 않을 수 있습니다")
    if total is None:
        add("warn", "NO_TOTAL", "결제금액을 읽지 못했습니다")
    if r.get("vat_printed") is False and vat in (None, 0):
        add("info", "NO_VAT", "부가세가 표시되지 않은 영수증입니다 (간이과세·면세 등)")
    if not r.get("date"):
        add("warn", "NO_DATE", "결제일을 읽지 못했습니다")
    if not r.get("vendor"):
        add("warn", "NO_VENDOR", "거래처를 읽지 못했습니다")

    if krw and total is not None and supply is not None and vat is not None:
        parts = supply + vat + (tf or 0) + others
        diff = total - parts
        if abs(diff) <= 2:
            pass
        elif diff > 0 and tf is None and others == 0:
            add("info", "PARTS_LESS", f"과세 공급가액+부가세가 결제금액보다 {_won(diff)} 적습니다 (면세·봉투 등 별도 금액일 수 있음)")
        else:
            add("warn", "SUM_MISMATCH", f"금액 구성의 합({_won(parts)})이 결제금액({_won(total)})과 {_won(abs(diff))} 다릅니다")

    if krw and supply and vat:
        expected = supply * 0.1
        if abs(vat - expected) > max(2, supply * 0.0002):
            add("warn", "VAT_RATIO", f"부가세({_won(vat)})가 과세 공급가액({_won(supply)})의 10%({_won(round(expected))})와 맞지 않습니다 (판독 오류 가능)")

    if r.get("biz_no") and bizno_valid(r.get("biz_no")) is False:
        add("warn", "BIZNO_INVALID", "사업자등록번호 검증식이 맞지 않습니다 (오독 가능)")

    if r.get("is_cancel"):
        add("info", "CANCEL", "취소 영수증입니다")
    for f in r.get("unreadable_fields") or []:
        if f in ("total", "date", "vendor"):
            continue
        label = {"supply": "과세 공급가액", "vat": "부가세", "biz_no": "사업자번호", "approval_no": "승인번호"}.get(f)
        if label:
            add("info", "UNREADABLE", f"{label}을(를) 읽지 못했습니다")
    return issues


def expense_amount(r: dict):
    """비용처리 금액 = 총 결제금액 − 부가세 (국내 영수증)"""
    total, vat = to_num(r.get("total")), to_num(r.get("vat"))
    if total is None:
        return None
    if (r.get("currency") or "KRW").upper() != "KRW":
        return total
    return total - (vat or 0)


def vat_consistent(supply, vat) -> bool:
    """부가세가 과세 공급가액의 10%와 맞는지 (반올림·1/11 계산 차이 2원까지 허용)."""
    if supply is None or vat is None:
        return False
    return abs(vat - supply * 0.1) <= max(2, supply * 0.0002)


def reconcile_tax(f: dict) -> str | None:
    """AI가 과세물품가액과 면세물품가액을 바꿔 읽은 경우 부가세 10% 규칙으로 바로잡는다. 바로잡았으면 설명을 돌려준다."""
    s, v, tf = to_num(f.get("supply")), to_num(f.get("vat")), to_num(f.get("tax_free"))
    if s is None or v is None or not v or vat_consistent(s, v):
        return None
    if tf is not None and vat_consistent(tf, v):
        f["supply"], f["tax_free"] = tf, s
        f["tax_swapped"] = True  # 코드가 바로잡은 값 → 전표와 다르면 전표를 믿는다
        return f"과세물품가액({tf:,.0f}원)과 면세물품가액({s:,.0f}원)을 바꿔 읽은 것으로 보여 부가세 10% 기준으로 바로잡았습니다"
    return None

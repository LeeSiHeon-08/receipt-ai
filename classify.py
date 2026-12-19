"""계정과목·계정세목 자동 분류

- 계정 목록: 전표 엑셀의 '계정과목·세목 및 매핑' 시트(또는 따로 올린 매핑표)에서 읽는다.
- 접두어 (제)/(판)/(경): 부서마다 쓰는 접두어를 과거 전표에서 배운다. (예: 생산기술팀 → (제), P&C팀 → (판))
- 1순위: 같은 사업자번호·거래처의 과거 전표 분류를 따른다.
- 2순위: AI가 매핑표 안의 계정·세목 중에서만 고른다. (거래처, 품목, 결제 시각, 메모를 근거로)
- 매핑표에 없는 조합은 고르지 않는다. 모르면 '기타'.
"""
from __future__ import annotations

import re
from collections import Counter

from openpyxl import load_workbook

PREFIX_RE = re.compile(r"^\((제|판|경)\)")

DEFAULT_ACCOUNTS = {  # 매핑표를 아직 올리지 않았을 때 쓰는 일반적인 목록
    "(판)여비교통비": ["국내숙박비", "국내식비", "국내회식비", "시외/고속버스비", "SRT/KTX비", "택시비", "유류비", "항공비", "주차비", "기타"],
    "(판)복리후생비": ["조식대", "중식대", "석식대", "회식대", "기타"],
    "(판)도서인쇄비": ["명함"],
    "(판)소모품비": ["청소용품", "사무용품", "기타"],
    "(판)지급수수료": ["서비스"],
    "(판)통신비": ["우편요금"],
}
SKIP = ("부가세대급금", "미지급금")


def base_of(acc: str) -> str:
    return PREFIX_RE.sub("", acc or "").strip()


def prefix_of(acc: str) -> str:
    m = PREFIX_RE.match(acc or "")
    return m.group(0) if m else ""


def _norm_vendor(v):
    s = re.sub(r"\(주\)|㈜|주식회사", "", str(v or ""))
    return re.sub(r"[\s()\[\]·.,\-_/&]", "", s).lower()


def parse_mapping(path) -> dict[str, list[str]]:
    """'계정과목'·'계정세목' 머리글이 있는 시트에서 {계정과목: [세목, ...]}."""
    wb = load_workbook(str(path), read_only=True, data_only=True)
    out: dict[str, list[str]] = {}
    try:
        for ws in wb.worksheets:
            if "수정" in ws.title and "후" in ws.title:
                continue
            rows = list(ws.iter_rows(min_row=1, max_row=min(ws.max_row or 500, 2000), values_only=True))
            hdr_i = next((i for i, r in enumerate(rows[:10]) if r and any(str(c or "").replace(" ", "") == "계정세목" for c in r)), None)
            if hdr_i is None:
                continue
            hdr = [str(c or "").replace(" ", "") for c in rows[hdr_i]]
            ca, cs = hdr.index("계정과목") if "계정과목" in hdr else 0, hdr.index("계정세목")
            cur = None
            for r in rows[hdr_i + 1:]:
                if not r:
                    continue
                a = str(r[ca] or "").strip() if ca < len(r) else ""
                sub = str(r[cs] or "").strip() if cs < len(r) else ""
                if a:
                    cur = a
                if not cur or any(k in cur for k in SKIP):
                    continue
                out.setdefault(cur, [])
                if sub and sub not in out[cur]:
                    out[cur].append(sub)
            if out:
                break
    finally:
        wb.close()
    return out


def build_book(erp: dict | None = None, mapping: dict | None = None, old: dict | None = None) -> dict:
    """계정 분류에 쓸 자료 (JSON으로 저장 가능)."""
    book = dict(old or {"accounts": {}, "by_biz": {}, "by_vendor": {}, "dept_prefix": {}, "examples": []})
    if mapping:
        book["accounts"] = mapping
    if erp:
        by_biz = {k: Counter({tuple(x.split("|")): c for x, c in v.items()}) for k, v in book.get("by_biz", {}).items()}
        by_vendor = {k: Counter({tuple(x.split("|")): c for x, c in v.items()}) for k, v in book.get("by_vendor", {}).items()}
        dept_prefix = {k: Counter(v) for k, v in book.get("dept_prefix", {}).items()}
        examples = list(book.get("examples", []))
        seen = {(e["vendor"], e["account"], e["sub"]) for e in examples}
        for v in erp["vouchers"].values():
            for r in v["rows"]:
                if r["role"] != "expense" or not r["account"]:
                    continue
                base, sub = base_of(r["account"]), str(r["mgmt2_raw"] or "").strip()
                pre = prefix_of(r["account"])
                if pre and r["dept"]:
                    dept_prefix.setdefault(r["dept"], Counter())[pre] += 1
                key = (base, sub)
                if r.get("biz"):
                    by_biz.setdefault(r["biz"], Counter())[key] += 1
                if r["vendor"]:
                    by_vendor.setdefault(_norm_vendor(r["vendor"]), Counter())[key] += 1
                    ek = (r["vendor"], r["account"], sub)
                    if ek not in seen and len(examples) < 40:
                        seen.add(ek)
                        examples.append({"vendor": r["vendor"], "memo": r["memo"][:40], "account": r["account"], "sub": sub})
        book["by_biz"] = {k: {"|".join(x): c for x, c in v.items()} for k, v in by_biz.items()}
        book["by_vendor"] = {k: {"|".join(x): c for x, c in v.items()} for k, v in by_vendor.items()}
        book["dept_prefix"] = {k: dict(v) for k, v in dept_prefix.items()}
        book["examples"] = examples
    return book


def all_accounts(book: dict | None) -> dict[str, list[str]]:
    acc = dict((book or {}).get("accounts") or {}) or dict(DEFAULT_ACCOUNTS)
    # 과거 전표에만 있는 조합(예: 복리후생비/식음료)도 고를 수 있게 더한다
    for src in ("by_biz", "by_vendor"):
        for v in ((book or {}).get(src) or {}).values():
            for k in v:
                base, sub = k.split("|", 1)
                for a in list(acc):
                    if base_of(a) == base and sub and sub not in acc[a]:
                        acc[a].append(sub)
                if not any(base_of(a) == base for a in acc):
                    for pre in sorted({prefix_of(a) for a in acc} or {"(판)"}):
                        acc.setdefault(f"{pre}{base}", [])
                        if sub and sub not in acc[f"{pre}{base}"]:
                            acc[f"{pre}{base}"].append(sub)
    return acc


def dept_prefix(book: dict | None, dept: str | None) -> str:
    dp = (book or {}).get("dept_prefix") or {}
    if dept and dept in dp:
        return Counter(dp[dept]).most_common(1)[0][0]
    total = Counter()
    for v in dp.values():
        total.update(v)
    if total:
        return total.most_common(1)[0][0]
    accs = all_accounts(book)
    return prefix_of(next(iter(accs), "(판)")) or "(판)"


def valid_pair(book: dict | None, account: str, sub: str) -> bool:
    accs = all_accounts(book)
    return account in accs and (not accs[account] or sub in accs[account])


CLASSIFY_PROMPT = """너는 회사 재무회계팀의 비용 계정 분류 담당자다. 법인카드 영수증 한 건을 보고 계정과 세목을 고른다.
반드시 아래 '고를 수 있는 목록' 안에서만 고른다. 애매하면 그 계정의 '기타'를 고른다.
판단 기준
- 출장 중 숙박 → 여비교통비/국내숙박비, 출장 중 식사·편의점 → 여비교통비/국내식비, 택시·모빌리티 → 여비교통비/택시비, 주유소 → 여비교통비/유류비
- 출장이 아닌 사내 식대는 복리후생비 (결제 시각: 06~10시 조식대, 11~14시 중식대, 17~22시 석식대), 단체 회식은 회식대
- 사무용품·건전지·바인더 → 소모품비/사무용품, 청소·냅킨 → 소모품비/청소용품, 명함 → 도서인쇄비/명함, 우체국 → 통신비/우편요금
- 과거 분류 예시가 있으면 비슷한 거래처는 같은 분류를 따른다."""

CLASSIFY_SCHEMA = {
    "type": "object", "additionalProperties": False,
    "properties": {"account": {"type": "string"}, "sub": {"type": "string"}, "reason": {"type": "string"}},
    "required": ["account", "sub", "reason"],
}


def suggest(book: dict | None, fields: dict, dept: str | None = None, memo: str = "", recognizer=None) -> dict:
    """{'account': '(제)여비교통비', 'sub': '국내식비', 'source': ..., 'reason': ...}"""
    pre = dept_prefix(book, dept)
    accs = all_accounts(book)

    def with_prefix(base):
        cand = f"{pre}{base}"
        if cand in accs:
            return cand
        return next((a for a in accs if base_of(a) == base), cand)

    biz = re.sub(r"\D", "", str(fields.get("biz_no") or ""))
    for src, key, label in (("by_biz", biz, "같은 사업자번호의 과거 전표"),
                            ("by_vendor", _norm_vendor(fields.get("vendor")), "같은 거래처의 과거 전표")):
        hist = ((book or {}).get(src) or {}).get(key) if key else None
        if hist:
            (base, sub), _ = Counter({tuple(k.split("|", 1)): c for k, c in hist.items()}).most_common(1)[0]
            return {"account": with_prefix(base), "sub": sub, "source": "history", "reason": label}

    if recognizer is not None and hasattr(recognizer, "json_text"):
        bases: dict[str, list[str]] = {}
        for a, subs in accs.items():
            bases.setdefault(base_of(a), [])
            for s in subs:
                if s not in bases[base_of(a)]:
                    bases[base_of(a)].append(s)
        lst = "\n".join(f"- {b}: {', '.join(s) or '(세목 없음)'}" for b, s in bases.items())
        ex = "\n".join(f"- {e['vendor']} ({e['memo']}) → {base_of(e['account'])}/{e['sub']}" for e in ((book or {}).get("examples") or [])[:25])
        user = (f"고를 수 있는 목록 (계정: 세목들)\n{lst}\n\n과거 분류 예시\n{ex or '(없음)'}\n\n"
                f"영수증\n- 거래처: {fields.get('vendor')}\n- 품목: {fields.get('items_summary') or '-'}\n"
                f"- 결제일시: {fields.get('date') or '-'} {fields.get('time') or ''}\n- 금액: {fields.get('total')}\n- 사용자 메모: {memo or '-'}\n\n"
                "account에는 접두어 없이 계정 이름(예: 여비교통비), sub에는 세목을 쓴다.")
        try:
            r = recognizer.json_text(CLASSIFY_PROMPT, user, CLASSIFY_SCHEMA, "account")
            base = base_of(str(r.get("account") or "")).strip()
            sub = str(r.get("sub") or "").strip()
            if base in bases:
                if bases[base] and sub not in bases[base]:
                    sub = "기타" if "기타" in bases[base] else bases[base][0]
                return {"account": with_prefix(base), "sub": sub, "source": "ai", "reason": str(r.get("reason") or "")[:80]}
        except Exception:
            pass
    return {"account": None, "sub": None, "source": None, "reason": "자동 분류하지 못했습니다"}

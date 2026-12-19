"""ERP 전표 엑셀을 읽고, 인식한 영수증과 짝지어 일치 / 불일치 / 확인 필요를 판정한다.

과제 안내 반영
- '수정 전(원본)' 시트만 입력으로 쓴다. '수정 후' 시트는 절대 읽지 않는다.
- O열(계정과목)로 행 역할을 나눈다: 부가세대급금 행 / 미지급금 합계행 / 비용행
- 결제 한 건 = 비용행 Q + 부가세행 Q. 부가세행 P = 과세 공급가액, AA = 결제일
- 미지급금 합계행은 결제 건으로 세지 않는다.
- 같은 전표번호 안에서만 영수증과 짝짓는다.
- 카드번호·카드 소유자는 읽지도 보여 주지도 않는다.
- 날짜 형식·숫자 형식만 다른 것은 오류가 아니다.
"""
from __future__ import annotations

import itertools
import re
from datetime import date, datetime, timedelta
from difflib import SequenceMatcher

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string

# key: (머리글 후보, 머리글을 못 찾을 때 쓸 열)
COLS = {
    "voucher": (["전표번호"], "B"),
    "line": (["전표행번호"], "D"),
    "writer": (["기표자", "기표자명"], "E"),
    "writer_id": (["기표자사번", "사번"], "F"),
    "dept": (["기표부서", "부서", "기표부서명"], "G"),
    "account": (["계정과목", "계정과목명"], "O"),
    "mgmt2": (["관리항목값2"], "P"),
    "debit": (["차변금액", "차변", "차변금액원화"], "Q"),
    "credit": (["대변금액", "대변", "대변금액원화"], "R"),
    "memo": (["적요"], "V"),
    "vendor": (["거래처", "거래처명"], "W"),
    "biz": (["거래처사업자번호"], "X"),
    "mgmt3": (["관리항목값3"], "AA"),
}


def _n(s) -> str:
    return re.sub(r"\s", "", str(s or ""))


def money(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        f = float(v)
    else:
        s = re.sub(r"[^\d.\-]", "", str(v))
        if s in ("", "-", "."):
            return None
        try:
            f = float(s)
        except ValueError:
            return None
    return int(round(f)) if abs(f - round(f)) < 0.005 else round(f, 2)


def norm_date(v, year_hint: int | None = None) -> str | None:
    if v is None or v == "":
        return None
    if isinstance(v, datetime):
        return v.date().isoformat()
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        if 30000 < v < 80000:  # 엑셀 날짜 일련번호 (예: 46328 = 2026-11-02)
            return (date(1899, 12, 30) + timedelta(days=int(v))).isoformat()
        v = str(int(v))
    s = str(v).strip()
    m = re.search(r"(20\d{2})\D?(\d{1,2})\D?(\d{1,2})", s)
    if m:
        y, mo, d = map(int, m.groups())
    else:
        m = re.search(r"(\d{2})[./-](\d{1,2})[./-](\d{1,2})", s)
        if m:
            y, mo, d = 2000 + int(m.group(1)), int(m.group(2)), int(m.group(3))
        else:
            m = re.search(r"(\d{1,2})[./월-]\s*(\d{1,2})", s)
            if not m or not year_hint:
                return None
            y, mo, d = year_hint, int(m.group(1)), int(m.group(2))
    try:
        return date(y, mo, d).isoformat()
    except ValueError:
        return None


def norm_emp(v) -> str:
    """사번은 숫자/문자로 섞여 저장되어 있으므로 같은 형식으로 맞춘다."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).strip()
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    return s.lstrip("0") or s


ALIASES = {"세븐일레븐": "7eleven", "코리아세븐": "7eleven", "스타벅스": "starbucks", "지에스25": "gs25", "씨유": "cu",
           "비지에프리테일": "cu", "지에스리테일": "gs25", "이마트": "emart", "맥도날드": "mcdonalds"}


def norm_vendor(v) -> str:
    s = re.sub(r"\(주\)|㈜|주식회사|\(유\)|유한회사", "", str(v or ""))
    s = re.sub(r"[\s()\[\]·.,\-_/&]", "", s).lower().replace("seven", "7").replace("-", "")
    for k, a in ALIASES.items():
        s = s.replace(k, a)
    return s


def vendor_sim(a, b) -> float | None:
    na, nb = norm_vendor(a), norm_vendor(b)
    if not na or not nb:
        return None
    if na in nb or nb in na:
        return 1.0
    return SequenceMatcher(None, na, nb).ratio()


# ---------------------------------------------------------------- 엑셀 읽기
def _pick_sheet(wb):
    names = wb.sheetnames
    bad = lambda n: "수정후" in _n(n)
    for key in ("수정전", "원본"):
        for n in names:
            if key in _n(n) and not bad(n):
                return wb[n]
    for n in names:
        if not bad(n) and "매핑" not in n and "계정" not in n:
            return wb[n]
    raise ValueError("전표 시트를 찾지 못했습니다")


def _header_map(ws):
    hdr_row, hdr = None, {}
    for r in range(1, 21):
        vals = {c: _n(ws.cell(r, c).value) for c in range(1, min(ws.max_column, 80) + 1)}
        if "전표번호" in vals.values():
            hdr_row, hdr = r, vals
            break
    cols = {}
    for key, (cands, letter) in COLS.items():
        col = None
        for cand in cands:  # 완전히 같은 머리글 우선
            col = next((c for c, v in hdr.items() if v == cand), None)
            if col:
                break
        cols[key] = col or column_index_from_string(letter)
    return (hdr_row or 1), cols


def role_of(account) -> str:
    a = _n(account)
    if "부가세대급금" in a or "부가가치세대급금" in a:
        return "vat"
    if "미지급금" in a:
        return "payable"
    return "expense"


def parse_erp(path) -> dict:
    wb = load_workbook(str(path), data_only=True, read_only=True)
    ws = _pick_sheet(wb)
    hdr_row, cols = _header_map(ws)
    rows = []
    for i, row in enumerate(ws.iter_rows(min_row=hdr_row + 1, values_only=True), start=hdr_row + 1):
        get = lambda k: row[cols[k] - 1] if cols[k] - 1 < len(row) else None
        v = get("voucher")
        if v in (None, ""):
            continue
        acc = get("account")
        rows.append({
            "excel_row": i, "voucher": str(v).strip(), "line": str(get("line") or "").strip(),
            "writer": str(get("writer") or "").strip(), "writer_id": norm_emp(get("writer_id")),
            "dept": str(get("dept") or "").strip(), "account": str(acc or "").strip(), "role": role_of(acc),
            "mgmt2_raw": get("mgmt2"), "debit": money(get("debit")), "credit": money(get("credit")),
            "memo": str(get("memo") or "").strip(), "vendor": str(get("vendor") or "").strip(),
            "biz": re.sub(r"\D", "", str(get("biz") or "")),
            "mgmt3_raw": get("mgmt3"),
        })
    wb.close()

    vouchers: dict[str, dict] = {}
    for r in rows:
        vouchers.setdefault(r["voucher"], {"voucher": r["voucher"], "rows": []})["rows"].append(r)
    for v in vouchers.values():
        v["transactions"] = _build_transactions(v)
        pay = [r["credit"] for r in v["rows"] if r["role"] == "payable" and r["credit"]]
        v["payable_total"] = sum(pay) if pay else None
        prow = next((r for r in v["rows"] if r["role"] == "payable"), None)
        v["payable_row"] = prow["excel_row"] if prow else None
        for t in v["transactions"]:
            t["payable_row"] = v["payable_row"]
        v["tx_total"] = sum(t["total"] or 0 for t in v["transactions"])
        first = v["rows"][0]
        v["writer"], v["writer_id"], v["dept"] = first["writer"], first["writer_id"], first["dept"]
    return {"sheet": ws.title, "header_row": hdr_row, "columns": cols, "vouchers": vouchers, "row_count": len(rows)}


def _build_transactions(v: dict) -> list[dict]:
    """비용행 뒤에 오는 부가세행을 묶어 결제 한 건으로 만든다. 부가세행 P(공급가액)와 가장 잘 맞는 비용행 묶음을 고른다."""
    txs, pending = [], []
    year = None
    for r in v["rows"]:
        d = norm_date(r["mgmt3_raw"]) if r["role"] == "vat" else None
        if d:
            year = int(d[:4])
    for r in v["rows"]:
        if r["role"] == "expense":
            if r["debit"]:
                pending.append(r)
        elif r["role"] == "vat":
            if pending:
                supply = money(r["mgmt2_raw"])
                target = supply if supply is not None else (r["debit"] or 0) * 10
                best_k = min(range(1, len(pending) + 1),
                             key=lambda k: (abs(sum(x["debit"] for x in pending[-k:]) - target), k))
                for x in pending[:-best_k]:
                    txs.append(_tx([x], None, year))
                txs.append(_tx(pending[-best_k:], r, year))
                pending = []
            else:
                txs.append(_tx([], r, year))
    for x in pending:
        txs.append(_tx([x], None, year))
    for i, t in enumerate(txs, 1):
        t["id"] = f"{v['voucher']}-T{i:02d}"
    return txs


def _tx(exp_rows: list[dict], vat_row: dict | None, year) -> dict:
    rows = exp_rows + ([vat_row] if vat_row else [])
    expense = sum(r["debit"] or 0 for r in exp_rows) if exp_rows else None
    vat = vat_row["debit"] if vat_row else None
    supply = money(vat_row["mgmt2_raw"]) if vat_row else None
    d = norm_date(vat_row["mgmt3_raw"], year) if vat_row else None
    vendor = next((r["vendor"] for r in rows if r["vendor"]), "")
    biz = next((r["biz"] for r in rows if r.get("biz")), "")
    memo = next((r["memo"] for r in rows if r["memo"]), "")
    date_src = "관리항목값3" if d else None
    if not d:  # 부가세행이 없는 거래는 적요 앞의 날짜(예: '2026-11-02 씨유...')를 결제일로 쓴다
        m = re.match(r"\s*(20\d{2}[-./]\d{1,2}[-./]\d{1,2})", memo or "")
        if m:
            d = norm_date(m.group(1))
            date_src = "적요" if d else None
    first = rows[0]
    return {
        "lines": [r["line"] for r in rows], "expense_lines": [r["line"] for r in exp_rows],
        "vat_line": vat_row["line"] if vat_row else None,
        "date": d, "date_src": date_src, "vendor": vendor, "memo": memo, "biz_no": biz,
        "expense": expense, "vat": vat, "supply": supply,
        "total": (expense or 0) + (vat or 0) if (expense is not None or vat is not None) else None,
        "writer": first["writer"], "writer_id": first["writer_id"], "dept": first["dept"],
        "rows": [{"line": r["line"], "account": r["account"], "role": r["role"], "mgmt2": money(r["mgmt2_raw"]) if r["role"] == "vat" else r["mgmt2_raw"],
                  "debit": r["debit"], "mgmt3": norm_date(r["mgmt3_raw"], year) if r["role"] == "vat" else None,
                  "excel_row": r["excel_row"]} for r in rows],
    }


# ---------------------------------------------------------------- 짝짓기
def _eq(a, b, tol=0):
    """금액은 1원도 정확히 비교한다 (수정 후 시트에서 1원 차이도 고쳤음)."""
    return a is not None and b is not None and abs(a - b) <= tol


def _bizd(s) -> str:
    return re.sub(r"\D", "", str(s or ""))


def _score(rec: dict, tx: dict) -> float:
    f = rec["fields"]
    s = 0.0
    if _eq(f.get("total"), tx["total"]):
        s += 50
    else:
        if _eq(f.get("vat"), tx["vat"]) and tx["vat"]:
            s += 10
        if _eq(f.get("supply"), tx["supply"]):
            s += 5
    if f.get("date") and tx["date"] and f["date"] == tx["date"]:
        s += 25
    rb, tb = _bizd(f.get("biz_no")), _bizd(tx.get("biz_no"))
    if len(rb) == 10 and rb == tb:
        s += 20
    else:
        sim = vendor_sim(f.get("vendor"), tx["vendor"])
        if sim is not None and sim >= 0.5:
            s += 20 * sim
    return s


LINK_MIN = 45   # 금액만 맞음(50) 또는 날짜+거래처(45 이상)


def _evidence(rec: dict, tx: dict) -> tuple[bool, bool, bool]:
    """(날짜 같음, 거래처 같음, 결제금액 같음)"""
    f = rec["fields"]
    date_eq = bool(f.get("date") and tx["date"] and f["date"] == tx["date"])
    rb, tb = _bizd(f.get("biz_no")), _bizd(tx.get("biz_no"))
    vendor_ok = (len(rb) == 10 and rb == tb) or ((vendor_sim(f.get("vendor"), tx["vendor"]) or 0) >= 0.6)
    return date_eq, vendor_ok, _eq(f.get("total"), tx["total"])


def _won(x):
    return f"{x:,.0f}원"


def _vat_ok(supply, vat) -> bool:
    if supply is None or vat is None:
        return False
    return abs(vat - supply * 0.1) <= max(2, supply * 0.0002)


def vat_check_item(es, ev, rs=None, rv=None, has_receipt=True) -> dict:
    """부가세 10% 검산: 전표(부가세행 P·Q)와 영수증(과세물품가액·부가세) 각각."""
    def side(sup, vat):
        if sup is None or vat is None or not vat:
            return None, None
        exp = round(sup * 0.1)
        return _vat_ok(sup, vat), f"{vat:,.0f}원 (10%면 {exp:,.0f}원)"
    eok, etxt = side(es, ev)
    rok, rtxt = side(rs, rv) if has_receipt else (None, None)
    if eok is False:
        res = "전표 검산 오류"
    elif rok is False:
        res = "영수증 검산 오류"
    elif eok or rok:
        res = "정상"
    else:
        res = "해당 없음"
    return {"label": "부가세 10% 검산", "erp": etxt, "receipt": rtxt, "result": res, "kind": "check",
            "erp_ok": eok, "receipt_ok": rok}


def receipt_tax(f: dict):
    """영수증의 (과세 공급가액, 부가세). 부가세가 인쇄되지 않은 영수증(간이과세·면세)은 (0, 0)."""
    rs, rv = f.get("supply"), f.get("vat")
    if f.get("vat_printed") is False and rv in (None, 0):
        return 0, 0
    return rs, rv


def compare(rec: dict | None, txs: list[dict]) -> dict:
    """영수증 1장과 전표 거래(보통 1건, 분할결제면 여러 건)를 항목별로 비교하고 수정값을 만든다.

    '수정 후' 시트에서 확인한 수정 방식
    - 결제금액이 같으면: 부가세행 P(과세 공급가액) = 영수증 과세물품가액, 부가세행 Q = 영수증 부가세,
      비용행 Q = 결제금액 − 영수증 부가세  (면세·봉투 금액은 비용에 남고 과세 공급가액에서는 빠짐)
    - 영수증에 부가세가 없으면(간이과세 등): 부가세행 P·Q = 0, 비용행 Q = 결제금액
    - 결제금액이 다르면: 비용행 Q를 영수증 기준으로 고치고, 미지급금 합계행 R도 같은 만큼 조정 (검토 후 수정)
    """
    f = rec["fields"] if rec else {}
    t = txs[0] if txs else None
    multi = len(txs) > 1
    erp_total = sum(x["total"] or 0 for x in txs) if txs else None
    erp_vat = sum(x["vat"] or 0 for x in txs) if txs and any(x["vat"] is not None for x in txs) else None
    erp_supply = sum(x["supply"] or 0 for x in txs) if txs and any(x["supply"] is not None for x in txs) else None
    items, fixes = [], []

    if rec is None and t:  # 영수증이 없는 전표 거래
        for label, ev in (("결제일", t["date"]), ("거래처", t["vendor"]), ("결제금액", erp_total),
                          ("과세 공급가액", erp_supply), ("부가세", erp_vat)):
            items.append({"label": label, "erp": ev, "receipt": None, "result": "영수증 없음",
                          "kind": "date" if label == "결제일" else "text" if label == "거래처" else "money"})
        chk = vat_check_item(erp_supply, erp_vat, has_receipt=False)
        if chk["result"] != "해당 없음":
            items.append(chk)
        return {"items": items, "fixes": fixes, "level": None}
    if not t:
        return {"items": items, "fixes": fixes, "level": None}

    rt = f.get("total")
    rs, rv = receipt_tax(f)

    def money_item(label, ev, rvv):
        if rvv is None:
            res = "판독 불가"
        elif ev is None and rvv == 0:
            res = "일치"
        elif ev is None:
            res = "전표 값 없음"
        elif _eq(ev, rvv):
            res = "일치"
        else:
            res = "불일치"
        items.append({"label": label, "erp": ev, "receipt": rvv, "result": res,
                      "diff": (ev - rvv) if res == "불일치" else None, "kind": "money"})
        return res

    # 결제일
    rd, ed = f.get("date"), t["date"]
    dres = "판독 불가" if not rd else "전표 값 없음" if not ed else "일치" if rd == ed else "불일치"
    items.append({"label": "결제일", "erp": ed, "receipt": rd, "result": dres, "kind": "date"})
    # 거래처: 사업자번호가 같으면 일치, 아니면 이름 유사도. 법인명·지점명 차이는 '표기 다름'(참고)
    rb, tb = _bizd(f.get("biz_no")), _bizd(t.get("biz_no"))
    sim = vendor_sim(f.get("vendor"), t["vendor"])
    if len(rb) == 10 and rb == tb:
        vres = "일치"
    else:
        vres = "판독 불가" if not f.get("vendor") else "전표 값 없음" if not t["vendor"] else "일치" if (sim or 0) >= 0.5 else "표기 다름"
    items.append({"label": "거래처", "erp": t["vendor"], "receipt": f.get("vendor"), "result": vres, "kind": "text"})

    tres = money_item("결제금액", erp_total, rt)
    sres = money_item("과세 공급가액", erp_supply, rs)
    vres2 = money_item("부가세", erp_vat, rv)
    chk = vat_check_item(erp_supply, erp_vat, rs, rv)
    if chk["result"] != "해당 없음":
        items.append(chk)
    ocr_note = None
    if sres == "불일치" and rv and _vat_ok(erp_supply, rv) and (not _vat_ok(rs, rv) or f.get("tax_swapped")):
        # 영수증에서 읽은 과세액이 부가세 10%와 안 맞는데 전표 값은 맞음 → AI 판독 오류로 보고 고치지 않는다
        it = next(i for i in items if i["label"] == "과세 공급가액")
        it["result"], it["diff"] = "판독 의심", None
        sres = "판독 의심"
        ocr_note = (f"영수증에서 읽은 과세 공급가액({_won(rs)})을 믿기 어렵습니다 (면세·과세 줄 혼동 또는 부가세 10% 불일치). "
                    f"전표 값({_won(erp_supply)})이 부가세({_won(rv)})와 맞아 AI 판독 오류로 보고 수정을 권장하지 않습니다")

    level = None
    if not multi:
        one_exp = len(t["expense_lines"]) == 1
        exp_line = t["expense_lines"][0] if t["expense_lines"] else None
        new_total = rt if tres == "불일치" and rt is not None else erp_total
        new_vat = rv if vres2 == "불일치" else erp_vat
        if dres == "불일치" and t["vat_line"]:
            fixes.append({"line": t["vat_line"], "cell": "관리항목값3(AA)", "from": ed, "to": rd, "label": "결제일"})
        if sres == "불일치" and t["vat_line"]:
            fixes.append({"line": t["vat_line"], "cell": "관리항목값2(P)", "from": erp_supply, "to": rs, "label": "과세 공급가액"})
        if vres2 == "불일치" and t["vat_line"]:
            fixes.append({"line": t["vat_line"], "cell": "차변금액(Q)", "from": erp_vat, "to": rv, "label": "부가세"})
        if (tres == "불일치" or vres2 == "불일치") and one_exp and new_total is not None and t["expense"] is not None:
            new_exp = new_total - (new_vat or 0)
            if new_exp != t["expense"]:
                fixes.append({"line": exp_line, "cell": "차변금액(Q)", "from": t["expense"], "to": new_exp, "label": "비용액"})
        if fixes:
            level = "auto" if (tres == "일치" and dres != "불일치" and (vres2 != "불일치" or one_exp)) else "review"
    for fx in fixes:
        fx["auto"] = level == "auto"

    # 판단 근거 메모
    notes = [ocr_note] if ocr_note else []
    if chk.get("erp_ok") is False:
        notes.append(f"전표의 부가세({_won(erp_vat)})가 과세 공급가액({_won(erp_supply)})의 10%({_won(round(erp_supply * 0.1))})와 맞지 않습니다")
    if rt is not None and rs is not None and rv is not None and f.get("vat_printed") is not False:
        extra = rt - rs - rv
        if extra > 0 and sres == "불일치":
            notes.append(f"영수증에 면세·봉투 등 과세 외 금액 {_won(extra)}이 있어 과세 공급가액은 {_won(rs)}입니다 (비용액에는 포함)")
    if f.get("vat_printed") is False and (erp_vat or 0) > 0:
        notes.append("영수증에 부가세가 표시되지 않아(간이과세·면세 등) 매입세액을 공제할 수 없습니다 → 부가세 0, 결제금액 전액을 비용으로")

    rowmap = {r["line"]: r["excel_row"] for x in txs for r in x["rows"]}
    colkey = {"관리항목값2(P)": "mgmt2", "차변금액(Q)": "debit", "관리항목값3(AA)": "mgmt3"}
    for fx in fixes:
        fx["excel_row"] = rowmap.get(fx["line"])
        fx["col"] = colkey.get(fx["cell"])
    return {"items": items, "fixes": fixes, "level": level, "notes": notes, "payable_row": t.get("payable_row")}


def _verdict(rec, txs, cmp, notes) -> tuple[str, list[str]]:
    reasons = list(notes)
    res = {i["label"]: i["result"] for i in cmp["items"]}
    if rec and rec.get("legibility") == "판독어려움":
        reasons.append("영수증 사진이 흐려 값을 확신하기 어렵습니다")
        return "확인 필요", reasons
    if any(v == "불일치" for v in res.values()):
        for i in cmp["items"]:
            if i["result"] == "불일치":
                if i["kind"] == "money":
                    big = "큽니다" if i["diff"] > 0 else "작습니다"
                    reasons.append(f"전표 {i['label']}이(가) 영수증보다 {_won(abs(i['diff']))} {big}")
                else:
                    reasons.append(f"전표 {i['label']}({i['erp']})이(가) 영수증({i['receipt']})과 다릅니다")
        reasons.extend(cmp.get("notes") or [])
        if cmp.get("level") == "auto":
            reasons.append("결제금액은 같고 세부 금액만 달라 영수증 기준으로 자동 수정할 수 있습니다")
        elif cmp.get("level") == "review":
            reasons.append("결제금액 또는 결제일이 달라 영수증 원본을 확인한 뒤 수정하세요")
        return "불일치", reasons
    if res.get("결제금액") == "판독 불가":
        reasons.append("영수증 결제금액을 읽지 못했습니다")
        return "확인 필요", reasons
    if res.get("부가세 10% 검산") == "전표 검산 오류":
        reasons.extend(cmp.get("notes") or [])
        reasons.append("영수증과 값은 같지만 전표 자체의 부가세 계산이 맞지 않아 확인이 필요합니다")
        return "확인 필요", reasons
    if "판독 의심" in res.values():
        reasons.extend(cmp.get("notes") or [])
        return "일치", reasons
    if res.get("거래처") == "표기 다름":
        basis = "날짜·금액" if res.get("결제일") == "일치" else "금액"
        reasons.append(f"거래처 표기가 다르지만 {basis}이 같아 같은 거래로 판단했습니다")
    if any(v == "판독 불가" for k, v in res.items() if k in ("과세 공급가액", "부가세")):
        reasons.append("일부 세부 금액을 영수증에서 읽지 못했습니다")
    return "일치", reasons


def assign_vouchers(erp: dict, records: list[dict]):
    """파일명에 전표번호가 없는 영수증(사원이 찍은 사진)은 그 사원(기표자사번)의 전표들 중 가장 잘 맞는 거래의 전표로 보낸다.
    사원 전표가 없으면 전체 전표에서 찾는다. 맞는 거래가 없으면 전표번호 없이 둔다(→ 확인 필요)."""
    vouchers = erp["vouchers"]
    for r in records:
        if r.get("kind") != "receipt" or (r.get("voucher_no") in vouchers):
            continue
        owner = norm_emp(r.get("owner")) if r.get("owner") else ""
        mine = [v for v in vouchers.values() if owner and v.get("writer_id") == owner]
        best, best_v = 0, None
        for cand in (mine, list(vouchers.values())):  # 내 전표 먼저, 없으면 전체
            for v in cand:
                for t in v["transactions"]:
                    d, vend, tot = _evidence(r, t)
                    if not (d and (tot or vend)):  # 날짜가 같고 금액이나 거래처가 같아야 함
                        continue
                    sc = _score(r, t)
                    if sc > best:
                        best, best_v = sc, v["voucher"]
            if best_v:
                break
        if best_v:
            r["voucher_from_filename"] = r.get("voucher_no")
            r["voucher_no"] = best_v
            r["voucher_assigned"] = True


def verify(erp: dict, records: list[dict]) -> dict:
    """records: pipeline 결과의 receipt 레코드들"""
    items = []
    assign_vouchers(erp, records)
    recs = [r for r in records if r.get("kind") == "receipt"]
    by_voucher: dict[str, list] = {}
    for r in recs:
        by_voucher.setdefault(r.get("voucher_no") or "", []).append(r)

    used_tx: set[str] = set()
    for vno, vrecs in by_voucher.items():
        v = erp["vouchers"].get(vno)
        dup_recs = [r for r in vrecs if r.get("is_duplicate_image")]
        live = [r for r in vrecs if not r.get("is_duplicate_image")]
        for r in dup_recs:
            items.append(_item("확인 필요", r, [], {"items": [], "fixes": []}, v,
                               ["같은 사진이 이미 처리되어 중복 집계하지 않았습니다"], dup=True))
        if not v:
            for r in live:
                items.append(_item("확인 필요", r, [], {"items": [], "fixes": []}, None,
                                   [f"전표 엑셀에 전표번호 {vno or '(파일명에 없음)'}가 없습니다"]))
            continue
        txs = v["transactions"]
        total_cnt: dict = {}
        for t in txs:
            total_cnt[t["total"]] = total_cnt.get(t["total"], 0) + 1

        def allowed(r, t):
            d, vend, tot = _evidence(r, t)
            return d or vend or (tot and total_cnt.get(t["total"]) == 1)
        pairs = sorted(((_score(r, t), ri, ti) for ri, r in enumerate(live) for ti, t in enumerate(txs) if allowed(r, t)),
                       key=lambda x: (-x[0], x[1], x[2]))
        rec_done, tx_done, links = set(), set(), {}
        for s, ri, ti in pairs:
            if s < LINK_MIN or ri in rec_done or ti in tx_done:
                continue
            # 같은 점수의 다른 후보가 있는지 (연결 근거 확인용)
            rivals = [txs[tj]["id"] for s2, rj, tj in pairs if rj == ri and tj != ti and tj not in tx_done and abs(s2 - s) < 3]
            rec_done.add(ri)
            tx_done.add(ti)
            links[ri] = ([ti], rivals)
        # 분할 결제: 남은 영수증 1장 = 남은 거래 2~3건 합
        for ri, r in enumerate(live):
            if ri in rec_done or r["fields"].get("total") is None:
                continue
            free = [ti for ti in range(len(txs)) if ti not in tx_done]
            found = None
            for k in (2, 3):
                for combo in itertools.combinations(free, k):
                    if _eq(sum(txs[t]["total"] or 0 for t in combo), r["fields"]["total"]) and (
                            not r["fields"].get("date") or all(txs[t]["date"] in (None, r["fields"]["date"]) for t in combo)):
                        found = list(combo)
                        break
                if found:
                    break
            if found:
                rec_done.add(ri)
                tx_done.update(found)
                links[ri] = (found, [])
        for ri, r in enumerate(live):
            if ri not in links:
                dup_msgs = [i["message"] for i in (r.get("issues") or []) if i.get("code") == "DUP_SUSPECT"]
                if dup_msgs:  # 같은 영수증이 다른 위치에 또 있음 (연습 파일 재배치 등) → 중복으로 보고 집계 안 함
                    items.append(_item("확인 필요", r, [], {"items": [], "fixes": []}, v,
                                       ["이미 다른 영수증이 이 거래에 연결되어 중복 집계하지 않았습니다"] + dup_msgs, dup=True))
                else:
                    items.append(_item("확인 필요", r, [], {"items": [], "fixes": []}, v,
                                       ["같은 전표번호 안에서 맞는 전표 행을 찾지 못했습니다 (전표 누락 또는 다른 전표일 수 있음)"]))
                continue
            tis, rivals = links[ri]
            tlist = [txs[t] for t in tis]
            cmp = compare(r, tlist)
            notes = []
            if len(tis) > 1:
                notes.append(f"전표 거래 {len(tis)}건의 합이 영수증 금액과 같아 분할 결제로 연결했습니다")
            verdict, reasons = _verdict(r, tlist, cmp, notes)
            if rivals:
                other_diff = any(_score(r, t) != _score(r, tlist[0]) for t in txs if t["id"] in rivals)
                reasons.append(f"조건이 같은 다른 거래 후보: {', '.join(rivals)}")
                if other_diff and verdict == "일치":
                    verdict = "확인 필요"
            for t in tlist:
                used_tx.add(t["id"])
            items.append(_item(verdict, r, tlist, cmp, v, reasons))

    _group_duplicates(items)

    # 영수증이 없는 전표 거래 → 누락 의심
    for vno, v in erp["vouchers"].items():
        if vno not in by_voucher:
            continue  # 이번에 영수증 파일을 올리지 않은 전표는 판정하지 않음
        for t in v["transactions"]:
            if t["id"] not in used_tx:
                c0 = compare(None, [t])
                why = ["이 전표 거래에 맞는 영수증이 없습니다 (영수증 누락 의심)"]
                if any(c.get("result") == "전표 검산 오류" for c in c0["items"]):
                    why.append(f"전표 자체 검산 오류: 부가세({_won(t['vat'])})가 과세 공급가액({_won(t['supply'])})의 10%와 맞지 않습니다")
                items.append(_item("확인 필요", None, [t], c0, v, why, missing=True))
        if v["payable_total"] is not None and abs(v["payable_total"] - v["tx_total"]) > 1:
            for it in items:
                if it["voucher_no"] == vno:
                    it["voucher_note"] = f"전표 합계행({_won(v['payable_total'])})과 거래 합({_won(v['tx_total'])})이 다릅니다"

    items.sort(key=lambda x: (x["voucher_no"] or "", (x["tx_lines"] or ["~"])[0]))
    return {"summary": summarize(items), "items": items}


def _same_receipt(a: dict, b: dict) -> bool:
    """같은 영수증으로 보이는지 (같은 전표, 같은 날짜·금액, 같은 거래처, 승인번호·시각이 다르지 않음)."""
    fa, fb = (a.get("receipt") or {}).get("fields") or {}, (b.get("receipt") or {}).get("fields") or {}
    if a.get("voucher_no") != b.get("voucher_no") or fa.get("total") is None or fa.get("total") != fb.get("total"):
        return False
    if not fa.get("date") or fa.get("date") != fb.get("date"):
        return False
    for k in ("approval_no", "time"):
        if fa.get(k) and fb.get(k) and fa[k] != fb[k]:
            return False
    ba, bb = _bizd(fa.get("biz_no")), _bizd(fb.get("biz_no"))
    if len(ba) == 10 and len(bb) == 10:
        return ba == bb
    return (vendor_sim(fa.get("vendor"), fb.get("vendor")) or 0) >= 0.6


def _group_duplicates(items: list[dict]):
    """같은 영수증이 여러 위치에 있으면 모두 한 그룹으로 묶는다. 전표에 연결된 1장은 '기준', 나머지는 '중복 의심'.
    (둘 다 서로 다른 전표 거래에 연결됐다면 별도 거래로 보고 묶지 않는다)"""
    recs = [i for i in items if i.get("receipt")]
    parent = list(range(len(recs)))

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    for i in range(len(recs)):
        for j in range(i + 1, len(recs)):
            if (recs[i].get("tx_ids") and recs[j].get("tx_ids")):
                continue
            if _same_receipt(recs[i], recs[j]):
                parent[find(i)] = find(j)
    groups: dict[int, list[dict]] = {}
    for i, it in enumerate(recs):
        groups.setdefault(find(i), []).append(it)
    n = 0
    for g in groups.values():
        if len(g) < 2:
            continue
        n += 1
        gid = f"D{n}"
        primary = next((x for x in g if x.get("tx_ids")), g[0])
        for x in g:
            x["dup_group"] = gid
            x["dup_members"] = [str(y["id"]) for y in g]
            x["dup_primary"] = x is primary
            if x is not primary:
                x["duplicate"] = True
                x["verdict"] = "확인 필요"
                msg = f"같은 영수증이 {primary['id']}({(primary.get('receipt') or {}).get('location_label', '')})에도 있어 중복으로 의심됩니다"
                x["reasons"] = [msg] + [r for r in x["reasons"] if "중복" not in r and "맞는 전표 행을 찾지 못했습니다" not in r]


def keep_erp(items: list[dict], ids: list, undo: bool = False) -> int:
    """관리자가 '영수증 인식 오류'로 보고 전표 값을 그대로 유지한 채 확인 완료로 처리한다 (되돌리기 가능)."""
    import copy
    n = 0
    for it in items:
        if str(it["id"]) not in ids:
            continue
        if undo:
            if it.get("kept") and it.get("_before"):
                it.update(it.pop("_before"))
                it["kept"] = False
                n += 1
            continue
        if it.get("kept") or it.get("fixed") or it["verdict"] == "일치":
            continue
        it["_before"] = copy.deepcopy({k: it.get(k) for k in ("verdict", "compare", "reasons", "fix_level", "auto_fixable")})
        it["kept"] = True
        for c in it["compare"]:
            if c["result"] in ("불일치", "판독 불가", "전표 검산 오류"):
                c["result"] = "전표 유지"
        it["verdict"] = "일치"
        it["auto_fixable"] = False
        drop = ("수정할 수 있습니다", "확인한 뒤 수정하세요")
        diffs = [r for r in it["reasons"] if r.startswith("전표 ")]
        it["reasons"] = ["관리자 확인: 영수증 인식 오류로 판단해 전표 값을 그대로 유지했습니다"] + \
                        [f"(참고) AI가 읽은 영수증 값과 차이: {r[3:]}" for r in diffs] + \
                        [r for r in it["reasons"] if r not in diffs and not any(d in r for d in drop)]
        n += 1
    return n


def dup_action(items: list[dict], item_id: str, action: str) -> bool:
    """중복 그룹 처리: delete(중복으로 삭제) / restore(삭제 취소) / not_dup(별도 거래)."""
    it = next((x for x in items if str(x["id"]) == str(item_id)), None)
    if not it:
        return False
    if action == "delete":
        if it.get("tx_ids") and not it.get("duplicate"):
            return False  # 전표에 연결된 기준 영수증은 삭제하지 않는다
        it["deleted"] = True
    elif action == "restore":
        it["deleted"] = False
    elif action == "not_dup":
        it["duplicate"] = False
        it["dup_dismissed"] = True
        it["reasons"] = ["관리자 확인: 중복이 아닌 별도 거래입니다 (맞는 전표 행이 없어 확인 필요)"] + [r for r in it["reasons"] if "중복" not in r]
    else:
        return False
    return True


def summarize(items: list[dict]) -> dict:
    items = [i for i in items if not i.get("deleted")]
    return {
        "total": len(items),
        "일치": sum(i["verdict"] == "일치" for i in items),
        "불일치": sum(i["verdict"] == "불일치" for i in items),
        "확인 필요": sum(i["verdict"] == "확인 필요" for i in items),
        "누락 의심": sum(i.get("missing", False) for i in items),
        "중복 의심": sum(i.get("duplicate", False) for i in items),
        "전표 유지": sum(bool(i.get("kept")) for i in items),
        "부가세 검산 오류": sum(any(c.get("result") == "전표 검산 오류" for c in i["compare"]) for i in items),
        "자동 수정 가능": sum(bool(i.get("auto_fixable")) and not i.get("fixed") and not i.get("kept") for i in items),
        "검토 후 수정": sum(i.get("fix_level") == "review" and not i.get("fixed") and not i.get("kept") for i in items),
        "자동 수정": sum(bool(i.get("fixed")) for i in items),
    }


def apply_autofix(items: list[dict], ids: list | None = None, review: bool = False) -> int:
    """수정값을 적용한다. 기본은 자동 수정 대상(결제금액 같음)만, review=True면 검토 대상도(ids로 지정한 건)."""
    n = 0
    for it in items:
        lvl = it.get("fix_level")
        if it.get("fixed") or it.get("kept") or it.get("deleted") or not lvl or not it.get("fixes"):
            continue
        if ids and str(it["id"]) not in ids:
            continue
        if lvl == "review" and not (review and ids):
            continue
        applied = list(it["fixes"])
        it["fixed"] = True
        it["verdict_before"] = it["verdict"]
        it["fixes_applied"] = applied
        for c in it["compare"]:
            if c["result"] == "불일치":
                c["erp_before"], c["erp"], c["result"], c["diff"] = c["erp"], c["receipt"], "수정됨", None
            elif c.get("kind") == "check" and c["result"] == "전표 검산 오류":
                c["erp_before"], c["erp"], c["result"] = c["erp"], c["receipt"], "수정됨"
        it["verdict"] = "일치"
        desc = ", ".join(f"{fx['label']} {fx['from'] if not isinstance(fx['from'], (int, float)) else _won(fx['from'])}"
                         f"→{fx['to'] if not isinstance(fx['to'], (int, float)) else _won(fx['to'])}" for fx in applied)
        it["reasons"] = [f"수정 완료: {desc}"] + [r for r in it["reasons"] if not r.startswith("전표 ") and "수정할 수 있습니다" not in r and "확인한 뒤 수정하세요" not in r]
        for fx in applied:
            for row in it.get("erp_rows") or []:
                if row["line"] == fx["line"] and fx.get("col") in ("mgmt2", "debit", "mgmt3"):
                    row[fx["col"]] = fx["to"]
        n += 1
    return n


def write_corrected(src, dst, sheet: str, cols: dict, items: list[dict]) -> int:
    """원본 전표 엑셀을 복사해 수정한 칸만 바꾸고 노란색+메모로 표시한다. 원본 파일은 건드리지 않는다.
    비용·부가세 합이 바뀐 만큼 미지급금 합계행(R)도 함께 고친다."""
    from openpyxl.comments import Comment
    from openpyxl.styles import PatternFill

    wb = load_workbook(str(src))
    ws = wb[sheet]
    fill = PatternFill("solid", fgColor="FEF3C7")
    n = 0
    delta_by_payable: dict[int, float] = {}
    for it in items:
        for fx in it.get("fixes_applied") or []:
            if not fx.get("excel_row") or fx.get("col") not in cols:
                continue
            c = ws.cell(fx["excel_row"], cols[fx["col"]])
            to = fx["to"]
            if fx["col"] == "mgmt3" and isinstance(to, str):
                try:
                    to = datetime.strptime(to, "%Y-%m-%d")
                except ValueError:
                    pass
            c.value = to
            c.fill = fill
            c.comment = Comment(f"수정: {fx['from']} → {fx['to']} (영수증 기준)", "영수증 AI")
            n += 1
            if fx["col"] == "debit" and isinstance(fx["from"], (int, float)) and isinstance(fx["to"], (int, float)) and it.get("payable_row"):
                delta_by_payable[it["payable_row"]] = delta_by_payable.get(it["payable_row"], 0) + fx["to"] - fx["from"]
    for prow, delta in delta_by_payable.items():
        if abs(delta) < 0.5:
            continue
        c = ws.cell(prow, cols["credit"])
        old = money(c.value) or 0
        c.value = old + delta
        c.fill = fill
        c.comment = Comment(f"합계 조정: {old} → {old + delta}", "영수증 AI")
        n += 1
    wb.save(str(dst))
    return n


def _item(verdict, rec, txs, cmp, v, reasons, dup=False, missing=False) -> dict:
    t = txs[0] if txs else None
    f = rec["fields"] if rec else {}
    writer = (t or {}).get("writer") or (v or {}).get("writer") or (rec or {}).get("owner_name") or ""
    writer_id = (t or {}).get("writer_id") or (v or {}).get("writer_id") or (rec or {}).get("owner") or ""
    dept = (t or {}).get("dept") or (v or {}).get("dept") or (rec or {}).get("owner_dept") or ""
    return {
        "id": (rec or {}).get("id") or (t["id"] if t else None),
        "verdict": verdict, "reasons": reasons, "duplicate": dup, "missing": missing,
        "voucher_no": (rec or {}).get("voucher_no") or (v or {}).get("voucher"),
        "tx_ids": [x["id"] for x in txs], "tx_lines": [ln for x in txs for ln in x["lines"]],
        "writer": writer, "writer_id": writer_id, "dept": dept,
        "date": f.get("date") or (t or {}).get("date"),
        "vendor": f.get("vendor") or (t or {}).get("vendor"),
        "receipt_total": f.get("total"), "erp_total": sum(x["total"] or 0 for x in txs) if txs else None,
        "compare": cmp["items"], "fixes": cmp["fixes"],
        "fix_level": cmp.get("level"), "auto_fixable": cmp.get("level") == "auto", "fixed": False, "verdict_before": None,
        "payable_row": cmp.get("payable_row"),
        "erp_rows": [row for x in txs for row in x["rows"]],
        "account": next((row["account"] for x in txs for row in x["rows"] if row["role"] == "expense"), None),
        "sub": next((str(row["mgmt2"] or "") for x in txs for row in x["rows"] if row["role"] == "expense"), None),
        "receipt": rec and {k: rec.get(k) for k in ("id", "file", "location_label", "crop_url", "source_url", "fields",
                                                       "legibility", "issues", "expense_amount", "privacy_ok", "blur_url",
                                                       "owner", "owner_name", "source", "created")},
    }

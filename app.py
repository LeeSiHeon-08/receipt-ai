"""영수증 관리 AI 서버 (FastAPI)

실행:  uvicorn app:app --host 0.0.0.0 --port 8000   →  http://localhost:8000

데모 계정 (가상 비밀번호)
  관리자  admin / admin1234
  사원    1001 / 1234      (전표 엑셀을 올리면 기표자 사번도 비밀번호 1234로 로그인 가능)
"""
from __future__ import annotations

import csv
import hashlib
import io
import json
import os
import re
import secrets
import threading
import time
import uuid
from pathlib import Path

from dotenv import load_dotenv
from fastapi import Depends, FastAPI, File, HTTPException, Request, Response, UploadFile
from fastapi.responses import FileResponse, StreamingResponse

load_dotenv()

from classify import all_accounts, build_book, parse_mapping, suggest, valid_pair  # noqa: E402
from erp import apply_autofix, dup_action, keep_erp, parse_erp, summarize, verify, write_corrected  # noqa: E402
from orgchart import lookup as org_lookup  # noqa: E402
from pipeline import run  # noqa: E402
from recognizer import make_recognizer  # noqa: E402
from validate import expense_amount, to_num  # noqa: E402

BASE = Path(__file__).parent
RUNS = Path(os.getenv("RECEIPT_RUNS", BASE / "runs"))
DB_PATH = Path(os.getenv("RECEIPT_DB", BASE / "data" / "db.json"))
SETTINGS_PATH = DB_PATH.parent / "settings.json"
# 화면에서 바꿀 수 있는 설정 → 환경 변수로 적용 (키는 data/settings.json 에만 저장, .gitignore 대상)
SETTING_KEYS = {"provider": None, "openai_key": "OPENAI_API_KEY", "openai_model": "OPENAI_MODEL",
                "llm_base_url": "LLM_BASE_URL", "llm_key": "LLM_KEY", "llm_model": "LLM_MODEL",
                "box_mode": "LLM_BOX_MODE", "strict_mask": "RECEIPT_STRICT_MASK", "refine": "RECEIPT_REFINE",
                "workers": "RECEIPT_WORKERS"}


def _workers() -> int:
    try:
        return max(1, int(os.getenv("RECEIPT_WORKERS", "6")))
    except ValueError:
        return 6


def load_settings() -> dict:
    try:
        return json.loads(SETTINGS_PATH.read_text(encoding="utf-8"))
    except Exception:
        return {}


def apply_settings(st: dict):
    """저장된 설정을 환경 변수에 반영하고 AI 연결을 새로 만든다."""
    global _rec
    for k, env in SETTING_KEYS.items():
        if env and st.get(k) not in (None, ""):
            os.environ[env] = str(st[k])
    if st.get("provider") == "openai":
        os.environ["AI_PROVIDER"] = "openai"
        os.environ.pop("LLM_BASE_URL", None)  # OpenAI 사용
    else:
        os.environ["AI_PROVIDER"] = "company"   # 기본: 사내 LLM
        if st.get("llm_base_url"):
            os.environ["LLM_BASE_URL"] = st["llm_base_url"]
    _rec = None
# ERP 입력용 내보내기 열 (화면에서 고르고 순서를 바꿀 수 있음)
EXPORT_COLS = [("date", "사용일자"), ("owner", "사번"), ("name", "이름"), ("dept", "부서"), ("account", "계정과목"),
               ("sub", "계정세목"), ("vendor", "사용처(거래처)"), ("biz_no", "거래처사업자번호"), ("total", "결제금액"),
               ("supply", "과세 공급가액"), ("vat", "부가세"), ("expense", "비용처리금액"), ("memo", "적요(메모)"),
               ("evidence", "증빙"), ("approval_no", "승인번호"), ("status", "상태")]
DEFAULT_EXPORT = ["date", "owner", "name", "dept", "account", "sub", "vendor", "biz_no", "total", "supply", "vat", "expense", "memo"]

app = FastAPI(title="영수증 관리 AI")
try:
    import cv2  # noqa: F401
except Exception:
    print("\n[경고] OpenCV가 설치되지 않아 카드번호 줄 단위 가리기를 못 합니다. 'py -m pip install -r requirements.txt'를 실행하세요.\n")
JOBS: dict[str, dict] = {}
SESSIONS: dict[str, str] = {}
_db_lock = threading.RLock()
_rec = None
_rec_lock = threading.Lock()


# ---------------------------------------------------------------- 저장소 (JSON 파일)
def _hash(pw: str) -> str:
    return hashlib.sha256(("receipt-ai:" + pw).encode()).hexdigest()


def _seed() -> dict:
    return {
        "users": {
            "admin": {"name": "재무회계팀 관리자", "dept": "재무회계팀", "role": "admin", "pw": _hash("admin1234")},
            "1001": {"name": "홍길동", "dept": "영업팀", "role": "employee", "pw": _hash("1234")},
        },
        "receipts": [],
        "erp": None,
        "current": None,
        "decisions": {},
    }


def load_db() -> dict:
    with _db_lock:
        if not DB_PATH.exists():
            DB_PATH.parent.mkdir(parents=True, exist_ok=True)
            save_db(_seed())
        return json.loads(DB_PATH.read_text(encoding="utf-8"))


def save_db(db: dict):
    with _db_lock:
        DB_PATH.parent.mkdir(parents=True, exist_ok=True)
        tmp = DB_PATH.with_suffix(".tmp")
        tmp.write_text(json.dumps(db, ensure_ascii=False, indent=1), encoding="utf-8")
        tmp.replace(DB_PATH)


apply_settings(load_settings())


def recognizer():
    global _rec
    with _rec_lock:
        if _rec is None:
            _rec = make_recognizer()
        return _rec


# ---------------------------------------------------------------- 로그인
def current_user(request: Request) -> dict:
    uid = SESSIONS.get(request.cookies.get("sid", ""))
    if not uid:
        raise HTTPException(401, "로그인이 필요합니다")
    u = load_db()["users"].get(uid)
    if not u:
        raise HTTPException(401, "로그인이 필요합니다")
    return {"id": uid, "name": u["name"], "dept": u["dept"], "role": u["role"]}


def admin_user(u: dict = Depends(current_user)) -> dict:
    if u["role"] != "admin":
        raise HTTPException(403, "관리자만 사용할 수 있습니다")
    return u


@app.post("/api/login")
async def login(request: Request, response: Response):
    body = await request.json()
    uid, pw = str(body.get("id", "")).strip(), str(body.get("pw", ""))
    u = load_db()["users"].get(uid)
    if not u or u["pw"] != _hash(pw):
        raise HTTPException(401, "아이디 또는 비밀번호가 맞지 않습니다")
    token = secrets.token_urlsafe(24)
    SESSIONS[token] = uid
    response.set_cookie("sid", token, httponly=True, samesite="lax", max_age=60 * 60 * 12)
    return {"id": uid, "name": u["name"], "dept": u["dept"], "role": u["role"]}


@app.post("/api/logout")
def logout(request: Request, response: Response):
    SESSIONS.pop(request.cookies.get("sid", ""), None)
    response.delete_cookie("sid")
    return {"ok": True}


@app.get("/api/me")
def me(u: dict = Depends(current_user)):
    db = load_db()
    org = org_lookup(u["id"], db["users"]) if u["role"] != "admin" else {"source": "-"}
    return {**u, "org": org, "accounts": all_accounts(db.get("account_book")),
            "export_cols": EXPORT_COLS, "default_export": DEFAULT_EXPORT}


# ---------------------------------------------------------------- 공통
@app.get("/")
def index():
    return FileResponse(BASE / "static" / "index.html", headers={"Cache-Control": "no-cache"})


@app.get("/sw.js")
def service_worker():  # 범위가 '/' 전체가 되도록 루트에서 제공
    return FileResponse(BASE / "static" / "sw.js", media_type="application/javascript", headers={"Cache-Control": "no-cache"})


@app.get("/healthz")
def healthz():
    return {"ok": True}


from fastapi.staticfiles import StaticFiles  # noqa: E402
app.mount("/static", StaticFiles(directory=BASE / "static"), name="static")


def _job_dir(job_id: str) -> Path:
    if not re.fullmatch(r"[0-9a-f]{12}", job_id):
        raise HTTPException(404)
    return RUNS / job_id


async def _save_uploads(job_id: str, files: list[UploadFile], sub="uploads"):
    up = _job_dir(job_id) / sub
    up.mkdir(parents=True, exist_ok=True)
    saved = []
    for i, f in enumerate(files):
        name = Path(f.filename or f"file{i}").name
        dest = up / f"{i:03d}{Path(name).suffix.lower()}"
        dest.write_bytes(await f.read())
        saved.append((dest, name))
    return saved


def _progress(job_id):
    return lambda p: JOBS[job_id].update(progress=p)


@app.get("/api/jobs/{job_id}")
def job_status(job_id: str, u: dict = Depends(current_user)):
    j = JOBS.get(job_id)
    if not j or (j["owner"] != u["id"] and u["role"] != "admin"):
        raise HTTPException(404, "작업을 찾을 수 없습니다")
    return {k: v for k, v in j.items() if k != "owner"}


@app.get("/runs/{job_id}/{kind}/{name}")
def run_file(job_id: str, kind: str, name: str, u: dict = Depends(current_user)):
    if kind not in ("crops", "sources") or "/" in name or ".." in name:
        raise HTTPException(404)
    p = _job_dir(job_id) / kind / name
    if not p.exists():
        raise HTTPException(404)
    return FileResponse(p)


def _img(job_id, url):
    return f"/runs/{job_id}/{url}" if url else None


def _csv_response(header, rows, filename):
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(header)
    w.writerows(rows)
    return StreamingResponse(iter(["\ufeff" + buf.getvalue()]), media_type="text/csv; charset=utf-8",
                             headers={"Content-Disposition": f"attachment; filename={filename}"})


# ---------------------------------------------------------------- 사원: 영수증 등록·조회·수정·삭제
_verify_lock = threading.Lock()
_erp_cache: dict = {}


def _parse_erp_cached(path: str):
    mt = os.path.getmtime(path)
    hit = _erp_cache.get(path)
    if hit and hit[0] == mt:
        return hit[1]
    erp = parse_erp(path)
    _erp_cache[path] = (mt, erp)
    return erp


def _to_record(r: dict, users: dict) -> dict:
    """저장된 영수증 → 검증 엔진 입력 형식"""
    u = users.get(r.get("owner") or "", {})
    return {
        "kind": "receipt", "id": r["rid"], "voucher_no": r.get("voucher_no"), "owner": r.get("owner") or "",
        "owner_name": u.get("name", ""), "owner_dept": u.get("dept", ""), "fields": r["fields"],
        "legibility": r.get("legibility"), "issues": r.get("issues", []), "is_duplicate_image": r.get("is_duplicate_image", False),
        "file": r.get("file"), "location_label": r.get("location_label"), "crop_url": r.get("crop"), "source_url": r.get("source_img"),
        "privacy_ok": r.get("privacy_ok", True), "expense_amount": r.get("expense_amount"),
        "source": r.get("source", "사원 등록"), "created": r.get("created"),
    }


def reverify(db: dict) -> dict | None:
    """현재 전표 + 지금까지 올라온 모든 영수증으로 다시 검증하고, 관리자 결정(전표 유지·수정·중복 삭제)을 다시 적용한다.
    AI 호출 없이 계산만 하므로 빠르다. 사원이 영수증을 올리거나 고칠 때마다 자동으로 돈다."""
    with _verify_lock:
        meta = db.get("erp")
        if not meta or not os.path.exists(meta["path"]):
            db["current"] = None
            return None
        erp = _parse_erp_cached(meta["path"])
        records = [_to_record(r, db["users"]) for r in db["receipts"]]
        out = verify(erp, records)
        items = out["items"]
        dec = db.setdefault("decisions", {})
        for iid, d in dec.items():
            if d.get("deleted"):
                dup_action(items, iid, "delete")
            if d.get("not_dup"):
                dup_action(items, iid, "not_dup")
        for iid, d in dec.items():
            if d.get("fixed"):
                apply_autofix(items, [iid], review=True)
            elif d.get("kept"):
                keep_erp(items, [iid])
        corrected = _job_dir(meta["job"]) / "erp_corrected.xlsx"
        cells = 0
        if any(it.get("fixed") for it in items):
            cells = write_corrected(meta["path"], corrected, erp["sheet"], erp["columns"], items)
        elif corrected.exists():
            corrected.unlink()
        db["current"] = {"erp_file": meta["file"], "erp_uploaded": meta["uploaded"], "sheet": erp["sheet"], "job": meta["job"],
                         "updated": time.strftime("%Y-%m-%d %H:%M:%S"), "receipts": len(db["receipts"]),
                         "summary": summarize(items), "items": items, "corrected_cells": cells}
        return db["current"]


def _save_records(db, res, job_id, owner: str, source: str):
    """인식 결과를 저장소에 넣는다. 이미 올라온 같은 사진이면 중복 표시."""
    known = {r.get("image_sha1"): r for r in db["receipts"] if r.get("image_sha1")}
    book = db.get("account_book")
    dept = db["users"].get(owner, {}).get("dept") if owner else None
    added = []
    for r in res["records"]:
        if r["kind"] != "receipt":
            continue
        issues = list(r["issues"])
        dup = r.get("is_duplicate_image", False)
        prev = known.get(r.get("image_sha1"))
        if prev and not dup:
            dup = True
            issues.append({"level": "warn", "code": "DUP_IMAGE", "message": f"같은 사진이 이미 등록되어 있습니다 ({prev.get('file', '')} {prev.get('location_label', '')})"})
        sug = {"account": None, "sub": None, "source": None, "reason": ""}  # 계정은 사원이 직접 선택 (자동 분류 사용 안 함)
        rid = uuid.uuid4().hex[:10]
        db["receipts"].append({
            "rid": rid, "owner": owner, "source": source, "created": time.strftime("%Y-%m-%d %H:%M"), "job": job_id,
            "voucher_no": r.get("voucher_no"), "image_sha1": r.get("image_sha1"), "is_duplicate_image": dup,
            "fields": r["fields"], "expense_amount": r["expense_amount"], "status": r["status"],
            "issues": issues, "legibility": r["legibility"], "file": r["file"], "location_label": r["location_label"],
            "crop": _img(job_id, r["crop_url"]), "source_img": _img(job_id, r["source_url"]), "privacy_ok": r.get("privacy_ok", True),
            "account": sug["account"], "sub": sug["sub"], "account_source": sug["source"], "account_reason": sug["reason"], "memo": "",
        })
        added.append(rid)
    return added


def _upload_worker(job_id, files, owner, source):
    job = JOBS[job_id]
    try:
        res = run(files, recognizer(), _job_dir(job_id), workers=_workers(), progress=_progress(job_id),
                  refine=os.getenv("RECEIPT_REFINE", "1") != "0")
        db = load_db()
        added = _save_records(db, res, job_id, owner, source)
        job["progress"] = {"stage": "verify", "done": 0, "total": 0}
        reverify(db)  # 전표가 올라와 있으면 바로 자동 검증
        save_db(db)
        job.update(status="done", added=added, summary=res["summary"])
    except Exception as e:
        job.update(status="error", error=str(e))


def _start_upload(files_saved, owner, source, user_id):
    job_id = files_saved[0]
    JOBS[job_id] = {"status": "running", "owner": user_id, "progress": {"stage": "extract", "done": 0, "total": len(files_saved[1])}}
    threading.Thread(target=_upload_worker, args=(job_id, files_saved[1], owner, source), daemon=True).start()
    return {"job_id": job_id}


@app.post("/api/my/receipts")
async def my_upload(files: list[UploadFile] = File(...), u: dict = Depends(current_user)):
    job_id = uuid.uuid4().hex[:12]
    saved = await _save_uploads(job_id, files)
    return _start_upload((job_id, saved), u["id"] if u["role"] != "admin" else "", "사원 등록" if u["role"] != "admin" else "관리자 업로드", u["id"])


def _item_map(db):
    return {str(it["id"]): it for it in ((db.get("current") or {}).get("items") or [])}


def _rows_for(db, owner: str | None):
    """사원 화면·관리자 전체 목록에 쓰는 영수증 행. 상태는 자동 검증 결과를 따른다."""
    users = db["users"]
    imap = _item_map(db)
    rows = []
    for r in db["receipts"]:
        it = imap.get(r["rid"])
        if it and it.get("deleted"):
            continue
        own = r.get("owner") or (it or {}).get("writer_id") or ""
        if owner and own != owner:
            continue
        uinfo = users.get(own, {})
        status = it["verdict"] if it else r["status"]
        issues = r.get("issues", [])
        if it:
            issues = [{"level": "warn" if it["verdict"] != "일치" else "info", "message": m} for m in it["reasons"]] + \
                     [i for i in issues if i.get("code") in ("PRIVACY", "NO_VAT")]
        rows.append({
            "key": "R:" + r["rid"], "rid": r["rid"], "editable": True, "source": r.get("source", "사원 등록"),
            "owner": own, "name": uinfo.get("name") or (it or {}).get("writer") or own or "미지정",
            "dept": uinfo.get("dept") or (it or {}).get("dept") or "",
            "date": r["fields"].get("date"), "vendor": r["fields"].get("vendor"),
            "total": r["fields"].get("total"), "supply": r["fields"].get("supply"), "vat": r["fields"].get("vat"),
            "expense": r.get("expense_amount"), "status": status, "verified": bool(it),
            "duplicate": bool(it and it.get("duplicate")), "missing": False,
            "account": r.get("account") or (it or {}).get("account"), "sub": r.get("sub") or (it or {}).get("sub"),
            "account_source": r.get("account_source"), "account_reason": r.get("account_reason"), "memo": r.get("memo", ""),
            "biz_no": r["fields"].get("biz_no"), "approval_no": r["fields"].get("approval_no"), "evidence": "신용카드",
            "voucher_no": (it or {}).get("voucher_no") or r.get("voucher_no"), "tx_lines": (it or {}).get("tx_lines", []),
            "privacy_ok": r.get("privacy_ok", True), "crop": r.get("crop"), "source_img": r.get("source_img"),
            "fields": r["fields"], "issues": issues,
            "location": f"{r.get('file', '')} {r.get('location_label', '')}".strip(), "created": r.get("created"),
        })
    return rows


@app.get("/api/my/receipts")
def my_list(u: dict = Depends(current_user)):
    return {"rows": _rows_for(load_db(), u["id"])}


@app.put("/api/my/receipts/{rid}")
async def my_edit(rid: str, request: Request, u: dict = Depends(current_user)):
    body = await request.json()
    db = load_db()
    r = next((x for x in db["receipts"] if x["rid"] == rid), None)
    if not r or (r.get("owner") != u["id"] and u["role"] != "admin"):
        raise HTTPException(404)
    f = r["fields"]
    for k in ("date", "vendor", "biz_no", "approval_no"):
        if k in body:
            f[k] = (str(body[k]).strip() or None) if body[k] is not None else None
    for k in ("total", "supply", "vat", "tax_free"):
        if k in body:
            f[k] = to_num(body[k])
            if k == "vat":
                f["vat_printed"] = f[k] not in (None, 0)
    if "account" in body:
        r["account"] = body["account"] or None
        r["account_source"] = "user"
    if "sub" in body:
        r["sub"] = body["sub"] or None
    if "memo" in body:
        r["memo"] = str(body["memo"] or "")[:200]
    r["expense_amount"] = expense_amount(f)
    r["status"] = "확인 필요" if not (f.get("date") and f.get("vendor") and f.get("total") is not None) else "인식 완료"
    r["edited"] = time.strftime("%Y-%m-%d %H:%M")
    r["legibility"] = "선명"  # 사람이 확인·수정한 값
    reverify(db)
    save_db(db)
    return {"ok": True}


@app.delete("/api/my/receipts/{rid}")
def my_delete(rid: str, u: dict = Depends(current_user)):
    db = load_db()
    r = next((x for x in db["receipts"] if x["rid"] == rid), None)
    if not r or (r.get("owner") != u["id"] and u["role"] != "admin"):
        raise HTTPException(404)
    db["receipts"].remove(r)
    db.get("decisions", {}).pop(rid, None)
    reverify(db)
    save_db(db)
    return {"ok": True}


ROW_HEADER = ["사번", "이름", "부서", "결제일", "거래처", "계정과목", "계정세목", "결제금액", "과세공급가액", "부가세", "비용처리금액", "적요", "출처", "검증 결과"]


def _row_csv(r):
    return [r["owner"], r["name"], r["dept"], r["date"] or "", r["vendor"] or "", r.get("account") or "", r.get("sub") or "",
            r["total"], r["supply"], r["vat"], r["expense"], r.get("memo") or "", r["source"], r["status"]]


# ---------------------------------------------------------------- 관리자: 전표 올리기 + 자동 검증
def _erp_worker(job_id, erp_file, by):
    job = JOBS[job_id]
    try:
        erp = parse_erp(erp_file[0])
        db = load_db()
        mapping = parse_mapping(erp_file[0])
        db["account_book"] = build_book(erp, mapping or None, db.get("account_book"))
        for v in erp["vouchers"].values():  # 기표자를 데모 사원 계정으로 등록 (비밀번호 1234)
            for t in v["transactions"]:
                wid = t.get("writer_id")
                if wid and wid not in db["users"]:
                    db["users"][wid] = {"name": t.get("writer") or wid, "dept": t.get("dept") or "", "role": "employee", "pw": _hash("1234")}
        db["erp"] = {"path": str(erp_file[0]), "file": erp_file[1], "job": job_id, "uploaded": time.strftime("%Y-%m-%d %H:%M"), "by": by,
                     "vouchers": len(erp["vouchers"]), "rows": erp["row_count"]}
        db["decisions"] = {}  # 새 전표가 오면 이전 결정은 초기화
        job["progress"] = {"stage": "verify", "done": 0, "total": 0}
        reverify(db)
        save_db(db)
        job.update(status="done")
    except Exception as e:
        job.update(status="error", error=f"전표 엑셀을 읽지 못했습니다: {e}")


@app.post("/api/admin/erp")
async def admin_erp(erp: UploadFile = File(...), u: dict = Depends(admin_user)):
    job_id = uuid.uuid4().hex[:12]
    erp_saved = (await _save_uploads(job_id, [erp], "erp"))[0]
    JOBS[job_id] = {"status": "running", "owner": u["id"], "progress": {"stage": "verify", "done": 0, "total": 0}}
    threading.Thread(target=_erp_worker, args=(job_id, erp_saved, u["id"]), daemon=True).start()
    return {"job_id": job_id}


@app.post("/api/admin/receipt-files")
async def admin_receipt_files(files: list[UploadFile] = File(...), u: dict = Depends(admin_user)):
    """관리자가 영수증 원본 파일(PPTX·PDF·XLSX)을 직접 올리는 경우. 파일명 전표번호로 연결되고 자동 검증된다."""
    job_id = uuid.uuid4().hex[:12]
    saved = await _save_uploads(job_id, files)
    return _start_upload((job_id, saved), "", "관리자 업로드", u["id"])


def _current_view(cur):
    if not cur:
        return None
    items = []
    for it in cur["items"]:
        x = dict(it)
        if x.get("receipt"):
            rc = dict(x["receipt"])
            rc["crop"], rc["source_img"] = rc.get("crop_url"), rc.get("source_url")
            x["receipt"] = rc
        items.append(x)
    return {**{k: v for k, v in cur.items() if k != "items"}, "items": items}


@app.get("/api/admin/current")
def admin_current(since: str = "", u: dict = Depends(admin_user)):
    db = load_db()
    cur = db.get("current")
    info = {"erp": {k: v for k, v in (db.get("erp") or {}).items() if k != "path"} or None, "receipts": len(db["receipts"])}
    if since and cur and cur.get("updated") == since:
        return {**info, "unchanged": True, "updated": since}
    return {**info, "current": _current_view(cur)}


@app.post("/api/admin/current/reverify")
def admin_reverify(u: dict = Depends(admin_user)):
    db = load_db()
    reverify(db)
    save_db(db)
    return {"ok": True}


def _decide(ids, key, value=True, remove_keys=()):
    db = load_db()
    dec = db.setdefault("decisions", {})
    for i in ids:
        d = dec.setdefault(str(i), {})
        for k in remove_keys:
            d.pop(k, None)
        if value is None:
            d.pop(key, None)
        else:
            d[key] = value
        if not d:
            dec.pop(str(i), None)
    cur = reverify(db)
    save_db(db)
    return cur


@app.post("/api/admin/current/autofix")
async def admin_autofix(request: Request, u: dict = Depends(admin_user)):
    """자동 수정: ids가 없으면 '결제금액이 같고 세부 금액만 다른' 건 전체. review=true면 지정한 검토 건도."""
    try:
        body = await request.json()
    except Exception:
        body = {}
    db = load_db()
    cur = db.get("current") or {}
    ids = [str(x) for x in body.get("ids") or []]
    if not ids:
        ids = [str(i["id"]) for i in cur.get("items", []) if i.get("fix_level") == "auto" and not i.get("fixed") and not i.get("kept") and not i.get("deleted")]
    elif not body.get("review"):
        ids = [i for i in ids if any(str(x["id"]) == i and x.get("fix_level") == "auto" for x in cur.get("items", []))]
    cur = _decide(ids, "fixed", True, remove_keys=("kept",))
    return {"fixed": len(ids), "cells": (cur or {}).get("corrected_cells", 0), "summary": (cur or {}).get("summary")}


@app.post("/api/admin/current/keep")
async def admin_keep(request: Request, u: dict = Depends(admin_user)):
    """불일치 건을 '전표 값 유지'로 확인 완료 처리 (AI가 영수증을 잘못 읽은 경우). undo=true면 되돌리기."""
    body = await request.json()
    ids = [str(x) for x in body.get("ids") or []]
    cur = _decide(ids, "kept", None if body.get("undo") else True, remove_keys=() if body.get("undo") else ("fixed",))
    return {"summary": (cur or {}).get("summary")}


@app.post("/api/admin/current/duplicate")
async def admin_dup(request: Request, u: dict = Depends(admin_user)):
    """중복 의심 영수증 처리: action = delete | restore | not_dup"""
    body = await request.json()
    iid, action = str(body.get("id")), str(body.get("action"))
    db = load_db()
    it = _item_map(db).get(iid)
    if not it:
        raise HTTPException(404)
    if action == "delete" and it.get("tx_ids") and not it.get("duplicate"):
        raise HTTPException(400, "전표에 연결된 기준 영수증은 삭제할 수 없어요")
    if action == "delete":
        cur = _decide([iid], "deleted", True)
    elif action == "restore":
        cur = _decide([iid], "deleted", None)
    elif action == "not_dup":
        cur = _decide([iid], "not_dup", True)
    else:
        raise HTTPException(400)
    return {"summary": (cur or {}).get("summary")}


@app.get("/api/admin/current/corrected.xlsx")
def admin_corrected(u: dict = Depends(admin_user)):
    db = load_db()
    meta = db.get("erp")
    p = _job_dir(meta["job"]) / "erp_corrected.xlsx" if meta else None
    if not p or not p.exists():
        raise HTTPException(404, "아직 수정한 건이 없습니다")
    from urllib.parse import quote
    name = f"{Path(meta['file']).stem}_수정.xlsx"
    return FileResponse(p, headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(name)}"})


@app.get("/api/admin/current/export.csv")
def admin_current_csv(u: dict = Depends(admin_user)):
    cur = load_db().get("current")
    if not cur:
        raise HTTPException(404)
    rows = []
    for it in cur["items"]:
        if it.get("deleted"):
            continue
        res = {c["label"]: c for c in it["compare"]}

        def cell(label, side):
            c = res.get(label)
            return "" if not c or c.get(side) is None else c[side]
        rows.append([it["verdict"] + (" (전표 유지)" if it.get("kept") else " (수정됨)" if it.get("fixed") else ""),
                     it["voucher_no"] or "", " ".join(it["tx_lines"]), it["writer"], it["writer_id"], it["dept"],
                     cell("결제일", "erp"), cell("결제일", "receipt"), cell("거래처", "erp"), cell("거래처", "receipt"),
                     cell("결제금액", "erp"), cell("결제금액", "receipt"), cell("과세 공급가액", "erp"), cell("과세 공급가액", "receipt"),
                     cell("부가세", "erp"), cell("부가세", "receipt"), " / ".join(it["reasons"]),
                     " / ".join(f"{fx['line']} {fx['cell']} {fx['from']}→{fx['to']}" for fx in it["fixes"]),
                     (it.get("receipt") or {}).get("location_label", "")])
    header = ["판정", "전표번호", "전표행번호", "기표자", "사번", "부서", "전표 결제일", "영수증 결제일", "전표 거래처", "영수증 거래처",
              "전표 결제금액", "영수증 결제금액", "전표 공급가액", "영수증 공급가액", "전표 부가세", "영수증 부가세", "판단 이유", "수정 권장", "영수증 위치"]
    return _csv_response(header, rows, "verify_result.csv")


@app.get("/api/admin/receipts")
def admin_receipts(u: dict = Depends(admin_user)):
    return {"rows": _rows_for(load_db(), None)}


@app.get("/api/admin/receipts.csv")
def admin_receipts_csv(u: dict = Depends(admin_user)):
    rows = sorted(_rows_for(load_db(), None), key=lambda r: (r["dept"], r["name"], r["date"] or ""))
    return _csv_response(ROW_HEADER, [_row_csv(r) for r in rows], "all_receipts.csv")


# ---------------------------------------------------------------- 계정 매핑표 따로 올리기
@app.post("/api/admin/accounts")
async def admin_accounts(file: UploadFile = File(...), u: dict = Depends(admin_user)):
    job_id = uuid.uuid4().hex[:12]
    path, _ = (await _save_uploads(job_id, [file], "accounts"))[0]
    mapping = parse_mapping(path)
    if not mapping:
        raise HTTPException(400, "'계정과목'·'계정세목' 머리글이 있는 시트를 찾지 못했습니다")
    db = load_db()
    erp = None
    try:
        erp = parse_erp(path)  # 전표 엑셀이면 과거 분류도 함께 배운다
    except Exception:
        pass
    db["account_book"] = build_book(erp, mapping, db.get("account_book"))
    save_db(db)
    return {"accounts": len(mapping), "subs": sum(len(v) for v in mapping.values())}


# ---------------------------------------------------------------- 월말 취합 · 내보내기
def _scope_rows(db, u, month: str, scope: str, dept: str = ""):
    if u["role"] == "admin":
        rows = _rows_for(db, None)
        if dept:
            rows = [r for r in rows if r["dept"] == dept]
    else:
        my = db["users"].get(u["id"], {})
        if scope == "dept":
            members = {uid for uid, x in db["users"].items() if x.get("dept") == my.get("dept")}
            rows = [r for r in _rows_for(db, None) if r["owner"] in members]
        else:
            rows = _rows_for(db, u["id"])
    if month:
        rows = [r for r in rows if (r["date"] or "").startswith(month)]
    return sorted(rows, key=lambda r: (r["dept"] or "", r["name"] or "", r["date"] or ""))


def _aggregate(rows):
    persons, depts = {}, {}
    for r in rows:
        p = persons.setdefault(r["owner"] or "-", {"owner": r["owner"], "name": r["name"], "dept": r["dept"], "count": 0, "total": 0, "vat": 0, "expense": 0})
        d = depts.setdefault(r["dept"] or "-", {"dept": r["dept"] or "-", "people": set(), "count": 0, "total": 0, "vat": 0, "expense": 0})
        for x in (p, d):
            x["count"] += 1
            x["total"] += r["total"] or 0
            x["vat"] += r["vat"] or 0
            x["expense"] += r["expense"] or 0
        d["people"].add(r["owner"])
    for d in depts.values():
        d["people"] = len(d["people"])
    return list(persons.values()), list(depts.values())


@app.get("/api/summary")
def summary(month: str = "", scope: str = "me", dept: str = "", u: dict = Depends(current_user)):
    db = load_db()
    rows = _scope_rows(db, u, month, scope, dept)
    persons, depts = _aggregate(rows)
    months = sorted({(r["date"] or "")[:7] for r in _scope_rows(db, u, "", scope, dept) if r["date"]}, reverse=True)
    return {"persons": persons, "depts": depts, "count": len(rows), "months": months,
            "total": sum(r["total"] or 0 for r in rows), "expense": sum(r["expense"] or 0 for r in rows)}


@app.get("/api/export.xlsx")
def export_xlsx(month: str = "", scope: str = "me", dept: str = "", cols: str = "", u: dict = Depends(current_user)):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    db = load_db()
    rows = _scope_rows(db, u, month, scope, dept)
    if u["role"] != "admin" and scope == "dept":  # 사원은 부서 합계만, 다른 사람 상세 내역은 내보내지 않음
        detail = [r for r in rows if r["owner"] == u["id"]]
    else:
        detail = rows
    labels = dict(EXPORT_COLS)
    keys = [c for c in cols.split(",") if c in labels] or DEFAULT_EXPORT
    wb = Workbook()
    head_fill, bold = PatternFill("solid", fgColor="E1EAFB"), Font(bold=True)

    def sheet(ws, header, data, money_cols=()):
        ws.append(header)
        for c in ws[1]:
            c.fill, c.font = head_fill, bold
        for row in data:
            ws.append(row)
        for col in money_cols:
            for (c,) in ws.iter_rows(min_row=2, min_col=col, max_col=col):
                c.number_format = "#,##0"
        for i, h in enumerate(header, 1):
            ws.column_dimensions[ws.cell(1, i).column_letter].width = max(10, len(str(h)) * 2 + 2)

    ws = wb.active
    ws.title = "ERP 입력용"
    money_idx = [i + 1 for i, k in enumerate(keys) if k in ("total", "supply", "vat", "expense")]
    sheet(ws, [labels[k] for k in keys], [[(r.get(k) if r.get(k) is not None else "") for k in keys] for r in detail], money_idx)
    persons, depts = _aggregate(rows)
    sheet(wb.create_sheet("개인별 합계"), ["사번", "이름", "부서", "건수", "결제금액", "부가세", "비용처리금액"],
          [[p["owner"], p["name"], p["dept"], p["count"], p["total"], p["vat"], p["expense"]] for p in persons], (5, 6, 7))
    sheet(wb.create_sheet("부서별 합계"), ["부서", "인원", "건수", "결제금액", "부가세", "비용처리금액"],
          [[d["dept"], d["people"], d["count"], d["total"], d["vat"], d["expense"]] for d in depts], (4, 5, 6))
    buf = io.BytesIO()
    wb.save(buf)
    name = f"영수증_{month or '전체'}_{ {'me': '개인', 'dept': '부서'}.get(scope, '전체') }.xlsx".replace(" ", "")
    from urllib.parse import quote
    return Response(buf.getvalue(), media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(name)}"})


# ---------------------------------------------------------------- AI 설정 (관리자 화면)
def _mask_key(k: str | None) -> str:
    if not k:
        return ""
    return f"{k[:6]}…{k[-4:]}" if len(k) > 12 else "저장됨"


@app.get("/api/admin/settings")
def get_settings(u: dict = Depends(admin_user)):
    st = load_settings()
    provider = st.get("provider") or os.getenv("AI_PROVIDER") or "company"
    try:
        active = recognizer()
        active_model = getattr(active, "model", None)
    except Exception as e:
        active_model = f"연결 안 됨: {e}"
    return {
        "provider": provider,
        "openai_key": _mask_key(st.get("openai_key") or os.getenv("OPENAI_API_KEY")),
        "openai_model": st.get("openai_model") or os.getenv("OPENAI_MODEL", ""),
        "llm_base_url": st.get("llm_base_url") or os.getenv("LLM_BASE_URL") or "http://192.168.51.238/llm/v1",
        "llm_key": _mask_key(st.get("llm_key") or os.getenv("LLM_KEY")),
        "llm_model": st.get("llm_model") or os.getenv("LLM_MODEL") or "qwen3.5:27b",
        "box_mode": os.getenv("LLM_BOX_MODE", "auto"), "strict_mask": os.getenv("RECEIPT_STRICT_MASK", "1"),
        "refine": os.getenv("RECEIPT_REFINE", "1"), "workers": str(_workers()), "active_model": active_model,
    }


@app.post("/api/admin/settings")
async def save_settings(request: Request, u: dict = Depends(admin_user)):
    body = await request.json()
    st = load_settings()
    for k in SETTING_KEYS:
        if k not in body:
            continue
        v = body[k]
        if k in ("openai_key", "llm_key") and not v:
            continue  # 빈칸이면 기존 키 유지
        st[k] = str(v).strip()
    if st.get("provider") not in ("openai", "company"):
        raise HTTPException(400, "AI 종류를 골라 주세요")
    if st["provider"] == "company" and not (st.get("llm_key") or os.getenv("LLM_KEY")):
        raise HTTPException(400, "사내 LLM 키를 입력해 주세요")
    SETTINGS_PATH.parent.mkdir(parents=True, exist_ok=True)
    SETTINGS_PATH.write_text(json.dumps(st, ensure_ascii=False, indent=1), encoding="utf-8")
    apply_settings(st)
    return get_settings(u)


@app.post("/api/admin/settings/test")
def test_settings(u: dict = Depends(admin_user)):
    """지금 설정으로 AI에 짧은 질문을 보내 연결을 확인한다."""
    t0 = time.time()
    try:
        rec = recognizer()
        if not hasattr(rec, "ping"):
            return {"ok": True, "model": getattr(rec, "model", "mock"), "reply": "가짜 인식기(시험 모드)", "seconds": 0}
        reply = rec.ping()
        return {"ok": True, "model": rec.model, "reply": (reply or "").strip()[:40], "seconds": round(time.time() - t0, 1)}
    except Exception as e:
        global _rec
        _rec = None
        return {"ok": False, "error": str(e)[:300], "seconds": round(time.time() - t0, 1)}

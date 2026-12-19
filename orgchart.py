"""조직도 API 연결 (사번 → 이름·부서)

과제 안내: 조직도 API 상세 명세는 별도 안내 예정. 그래서 설정만 바꾸면 붙도록 만들어 둔다.
  .env
    ORG_API_URL=http://.../employees/{emp_no}     ← {emp_no} 자리에 사번이 들어감 (없으면 ?empNo=사번)
    ORG_API_KEY=...                                ← 필요할 때만 (Authorization: Bearer)
API가 없거나 실패하면 사내 명단(로그인 계정 + 전표 기표자)으로 확인하고, 화면에 어디서 확인했는지 표시한다.
사번은 숫자·문자로 섞여 있으므로 앞의 0과 '.0'을 정리해서 비교한다. 이름·부서만으로 사람을 판단하지 않는다.
"""
from __future__ import annotations

import os
import time

from erp import norm_emp

_cache: dict[str, tuple[float, dict | None]] = {}


def _pick(d: dict, keys) -> str:
    for k, v in d.items():
        if any(x in str(k).lower() for x in keys) and isinstance(v, (str, int)):
            return str(v)
    return ""


def lookup(emp_no: str, local_users: dict | None = None) -> dict:
    """{'emp_no', 'name', 'dept', 'source': '조직도 API' | '사내 명단' | '확인 안 됨'}"""
    key = norm_emp(emp_no)
    url = os.getenv("ORG_API_URL", "").strip()
    if url:
        hit = _cache.get(key)
        if hit and time.time() - hit[0] < 600:
            if hit[1]:
                return hit[1]
        else:
            try:
                import httpx

                full = url.replace("{emp_no}", key) if "{emp_no}" in url else url
                params = None if "{emp_no}" in url else {"empNo": key}
                headers = {"Authorization": f"Bearer {os.getenv('ORG_API_KEY')}"} if os.getenv("ORG_API_KEY") else {}
                r = httpx.get(full, params=params, headers=headers, timeout=5)
                r.raise_for_status()
                data = r.json()
                if isinstance(data, dict) and isinstance(data.get("data"), (dict, list)):
                    data = data["data"]
                if isinstance(data, list):
                    data = next((x for x in data if norm_emp(_pick(x, ("emp", "사번", "id"))) == key), data[0] if data else {})
                info = {"emp_no": key, "name": _pick(data, ("name", "이름", "성명")),
                        "dept": _pick(data, ("dept", "부서", "org", "team")), "source": "조직도 API"}
                _cache[key] = (time.time(), info if info["name"] else None)
                if info["name"]:
                    return info
            except Exception:
                _cache[key] = (time.time(), None)
    for uid, u in (local_users or {}).items():
        if norm_emp(uid) == key:
            return {"emp_no": uid, "name": u.get("name", ""), "dept": u.get("dept", ""), "source": "사내 명단"}
    return {"emp_no": key, "name": "", "dept": "", "source": "확인 안 됨"}

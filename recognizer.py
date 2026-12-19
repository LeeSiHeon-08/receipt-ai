"""OpenAI 비전 모델로 이미지 한 장 속 영수증을 모두 찾고 값을 읽는다.

- Structured Outputs(json_schema, strict)로 항상 같은 모양의 JSON을 받는다.
- 값은 인쇄된 그대로만 읽고, 못 읽으면 null (0으로 채우지 않음).
- 카드번호·카드 소유자는 출력하지 않고, 가릴 영역(mask_regions)만 받는다.
"""
from __future__ import annotations

import base64
import io
import json
import os
import re
import threading
import time

SYSTEM_PROMPT = """너는 한국 기업 재무회계팀의 영수증 판독 전문가다. 이미지 한 장에서 영수증(카드 매출전표, 간이영수증, 현금영수증, 세금계산서, 해외 영수증 포함)을 모두 찾아 각각의 값을 읽는다.

규칙
1. 이미지에 영수증이 여러 장이면 각각 receipts 배열에 따로 넣는다. 영수증이 없으면 빈 배열을 준다. 영수증이 아닌 그림(표, 로고, 사람 사진 등)은 넣지 않는다.
2. 값은 인쇄된 그대로 읽는다. 다른 값으로 계산해서 채우지 않는다. 보이지 않거나 읽을 수 없으면 null로 두고(0으로 채우지 않는다) 그 필드 이름을 unreadable_fields에 넣는다.
3. total: 실제로 결제한 최종 금액(합계, 결제금액, 승인금액, 받을금액, 신용카드 금액). 할인이 있으면 할인 후 금액.
4. supply: '과세물품가액', '과세 공급가액', '공급가액', '과세금액'으로 인쇄된 값. 봉투값·보증금처럼 따로 인쇄된 금액을 더하지 않는다.
5. vat: 부가세, 부가가치세, VAT. tax_free: 면세물품가액, 면세금액.
   vat_printed: 영수증에 부가세 금액이 따로 인쇄되어 있으면 true. 간이과세자 영수증, 면세 영수증, 통행료·주차 영수증처럼 부가세 표시가 없으면 false (이때 vat와 supply는 null).
   supply는 반드시 '과세물품가액(과세 공급가액)' 칸의 숫자다. '공급가액' 합계에 면세·봉투가 섞여 있으면 과세 부분만 따로 인쇄된 값을 쓴다.
   마트 영수증은 '면세 물품가액'과 '과세 물품가액'이 위아래로 붙어 있다. 줄 이름을 한 글자씩 확인해서 바꿔 읽지 않는다.
   검산: 부가세는 과세물품가액의 약 10%다 (예: 과세 2,168 → 부가세 217). 10%가 안 맞으면 면세·과세 줄을 다시 확인한다.
   total은 '합계'가 아니라 할인 뒤 실제로 낸 '결제금액(받을금액)'이다.
6. other_amounts: 결제 합계에 들어가지만 과세·면세·부가세와 따로 인쇄된 금액(봉투, 보증금, 봉사료, 팁 등). 없으면 빈 배열.
7. date: 거래일시 또는 승인일시를 YYYY-MM-DD로. 연도가 두 자리면 20을 붙인다. time: HH:MM (없으면 null).
8. vendor: 가맹점 상호. 카드사, VAN사, 결제대행사 이름이 아니다. biz_no: 가맹점 사업자등록번호(000-00-00000 형식). address_city: 가맹점 주소의 시 단위(예: 성남시, 서울특별시).
9. approval_no: 카드 승인번호.
10. 카드번호, 카드 소유자 이름, 회원번호는 어떤 필드에도 절대 쓰지 않는다. 대신 그 글자가 인쇄된 영역을 mask_regions에 넣는다.
11. 같은 결제에 대한 문서가 함께 찍혀 있으면(예: 가게 영수증과 카드 매출전표) 각각 넣되 transaction_group에 같은 글자(A, B, ...)를 준다. 서로 다른 결제는 다른 글자를 준다.
12. bbox와 mask_regions는 이미지 전체를 기준으로 0~1000 사이로 정규화한 [x0, y0, x1, y1] 좌표다. bbox는 영수증 종이 전체를 넉넉히 감싼다.
13. 취소 영수증이면 is_cancel=true.
14. legibility: 선명 / 일부흐림 / 판독어려움.
15. currency: 국내는 KRW, 해외는 통화코드(USD, JPY, EUR, CNY 등). 해외 영수증은 vendor에 원문을, vendor_ko에 한국어 번역을, items_summary에 주요 구매 품목을 한국어로 짧게 쓴다. 국내 영수증은 vendor_ko=null, items_summary는 품목이 보이면 짧게, 아니면 null.
16. 금액은 쉼표 없이 숫자로 쓴다.
17. notes: 판독할 때 주의할 점만 한 문장으로(없으면 null)."""

_NUM = {"type": ["number", "null"]}
_STR = {"type": ["string", "null"]}
_BOX = {"type": "array", "items": {"type": "number"}}

RECEIPT_SCHEMA = {
    "type": "object",
    "additionalProperties": False,
    "properties": {
        "bbox": _BOX,
        "doc_type": {"type": "string", "enum": ["영수증", "카드매출전표", "현금영수증", "세금계산서", "해외영수증", "기타증빙"]},
        "transaction_group": {"type": "string"},
        "date": _STR,
        "time": _STR,
        "vendor": _STR,
        "vendor_ko": _STR,
        "biz_no": _STR,
        "approval_no": _STR,
        "address_city": _STR,
        "payment_method": _STR,
        "currency": {"type": "string"},
        "total": _NUM,
        "supply": _NUM,
        "vat": _NUM,
        "tax_free": _NUM,
        "vat_printed": {"type": "boolean"},
        "other_amounts": {
            "type": "array",
            "items": {
                "type": "object",
                "additionalProperties": False,
                "properties": {"label": {"type": "string"}, "amount": {"type": "number"}},
                "required": ["label", "amount"],
            },
        },
        "items_summary": _STR,
        "is_cancel": {"type": "boolean"},
        "legibility": {"type": "string", "enum": ["선명", "일부흐림", "판독어려움"]},
        "unreadable_fields": {"type": "array", "items": {"type": "string"}},
        "mask_regions": {"type": "array", "items": _BOX},
        "notes": _STR,
    },
}
RECEIPT_SCHEMA["required"] = list(RECEIPT_SCHEMA["properties"].keys())

RESPONSE_SCHEMA = {
    "type": "object",
    "additionalProperties": False,
    "properties": {"receipts": {"type": "array", "items": RECEIPT_SCHEMA}},
    "required": ["receipts"],
}

DEFAULT_MODELS = ["gpt-5-mini", "gpt-4.1", "gpt-4o"]
COMPANY_MODEL = "qwen3.5:27b"
COMPANY_URL = "http://192.168.51.238/llm/v1"

# 서버가 json_schema를 못 받을 때 프롬프트로 형식을 알려 준다
JSON_FALLBACK_HINT = """
출력 형식: 아래 모양의 JSON 하나만 출력한다. 설명, 마크다운, 코드블록 없이 JSON만.
{"receipts": [{"bbox": [x0,y0,x1,y1], "doc_type": "영수증|카드매출전표|현금영수증|세금계산서|해외영수증|기타증빙",
"transaction_group": "A", "date": "YYYY-MM-DD 또는 null", "time": "HH:MM 또는 null", "vendor": "...", "vendor_ko": null,
"biz_no": "000-00-00000 또는 null", "approval_no": null, "address_city": null, "payment_method": null, "currency": "KRW",
"total": 숫자|null, "supply": 숫자|null, "vat": 숫자|null, "tax_free": 숫자|null, "vat_printed": true,
"other_amounts": [{"label": "봉투", "amount": 100}], "items_summary": null, "is_cancel": false,
"legibility": "선명|일부흐림|판독어려움", "unreadable_fields": [], "mask_regions": [[x0,y0,x1,y1]], "notes": null}]}"""


def _parse_json(text: str) -> dict:
    text = re.sub(r"<think>.*?</think>", "", text or "", flags=re.S).strip()
    text = re.sub(r"^```(?:json)?\s*|\s*```$", "", text.strip(), flags=re.M).strip()
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        m = re.search(r"\{.*\}", text, re.S)
        if not m:
            raise
        return json.loads(m.group(0))


def _num(v):
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return v
    s = re.sub(r"[^\d.\-]", "", str(v))
    try:
        return float(s) if s not in ("", "-", ".") else None
    except ValueError:
        return None


def _box4(b):
    if isinstance(b, (list, tuple)) and len(b) == 4:
        vals = [_num(x) for x in b]
        if all(v is not None for v in vals):
            return [float(v) for v in vals]
    return []


def sanitize(data) -> dict:
    """형식이 느슨한 모델 출력도 파이프라인이 쓸 수 있게 다듬는다."""
    if isinstance(data, list):
        data = {"receipts": data}
    recs = data.get("receipts") if isinstance(data, dict) else None
    if not isinstance(recs, list):
        recs = [data] if isinstance(data, dict) and any(k in data for k in ("total", "vendor")) else []
    out = []
    for r in recs:
        if not isinstance(r, dict):
            continue
        c = {k: r.get(k) for k in RECEIPT_SCHEMA["properties"]}
        c["bbox"] = _box4(r.get("bbox"))
        c["mask_regions"] = [b for b in (_box4(x) for x in (r.get("mask_regions") or [])) if b]
        for k in ("total", "supply", "vat", "tax_free"):
            c[k] = _num(r.get(k))
        c["other_amounts"] = [{"label": str(o.get("label") or "기타"), "amount": _num(o.get("amount"))}
                              for o in (r.get("other_amounts") or []) if isinstance(o, dict) and _num(o.get("amount")) is not None]
        c["unreadable_fields"] = [str(x) for x in (r.get("unreadable_fields") or []) if isinstance(x, str)]
        c["transaction_group"] = str(r.get("transaction_group") or "")
        c["currency"] = str(r.get("currency") or "KRW")
        c["is_cancel"] = bool(r.get("is_cancel"))
        vp = r.get("vat_printed")
        c["vat_printed"] = bool(vp) if isinstance(vp, bool) else (c["vat"] not in (None, 0))
        for k in ("date", "time", "vendor", "vendor_ko", "biz_no", "approval_no", "address_city", "payment_method",
                  "items_summary", "notes", "doc_type", "legibility"):
            v = c.get(k)
            c[k] = None if v in (None, "", "null", "None") else str(v)
        out.append(c)
    return {"receipts": out}


def _normalize_boxes(data: dict, jpeg: bytes, max_side: int | None):
    """좌표를 0~1000 비율로 맞춘다. 일부 모델(Qwen 등)은 보낸 이미지의 실제 픽셀 좌표를 주므로,
    1000을 넘는 값이 있으면 픽셀 좌표로 보고 보낸 이미지 크기로 나눈다."""
    from PIL import Image

    boxes = [r.get("bbox") for r in data.get("receipts", []) if r.get("bbox")] + \
            [m for r in data.get("receipts", []) for m in (r.get("mask_regions") or [])]
    mode = os.getenv("LLM_BOX_MODE", "auto")  # auto | pixel(모델이 픽셀 좌표를 줌) | ratio(0~1000)
    if not boxes or mode == "ratio":
        return
    if mode != "pixel" and max(max(b) for b in boxes if b) <= 1000:
        return
    im = Image.open(io.BytesIO(jpeg))
    w, h = im.size
    if max_side and max(w, h) > max_side:
        s = max_side / max(w, h)
        w, h = round(w * s), round(h * s)

    def conv(b):
        return [b[0] / w * 1000, b[1] / h * 1000, b[2] / w * 1000, b[3] / h * 1000] if b and len(b) == 4 else b
    for r in data.get("receipts", []):
        r["bbox"] = conv(r.get("bbox"))
        r["mask_regions"] = [conv(m) for m in (r.get("mask_regions") or [])]


def _shrink(jpeg: bytes, max_side: int) -> bytes:
    from PIL import Image

    im = Image.open(io.BytesIO(jpeg))
    if max(im.size) <= max_side:
        return jpeg
    s = max_side / max(im.size)
    im = im.convert("RGB").resize((round(im.width * s), round(im.height * s)), Image.LANCZOS)
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=90)
    return buf.getvalue()

# 카드번호처럼 보이는 숫자열(14자리 이상) 제거
_CARDLIKE = re.compile(r"[\d*xX][\d*xX\-\s]{12,}[\d*xX]")


def scrub_card_numbers(obj):
    if isinstance(obj, str):
        def repl(m):
            s = m.group(0)
            return "" if sum(c.isdigit() or c in "*xX" for c in s) >= 14 else s
        return _CARDLIKE.sub(repl, obj).strip()
    if isinstance(obj, list):
        return [scrub_card_numbers(x) for x in obj]
    if isinstance(obj, dict):
        return {k: (v if k in ("bbox", "mask_regions") else scrub_card_numbers(v)) for k, v in obj.items()}
    return obj


class OpenAIRecognizer:
    """OpenAI 또는 OpenAI 형식 서버(사내 LLM)를 쓴다.

    company=True(사내 서버)이면: 모델 고정, 요청은 한 번에 1건씩, 생각 과정 끔, 이미지 1,600px로 축소,
    실패 시 몇 초 기다린 뒤 재시도, json_schema가 안 되면 프롬프트 형식으로 자동 전환.
    """

    def __init__(self, api_key: str | None = None, model: str | None = None, timeout: float = 120,
                 base_url: str | None = None, company: bool = False):
        from openai import OpenAI

        kw = {"base_url": base_url} if base_url else {}
        self.client = OpenAI(api_key=api_key or os.getenv("OPENAI_API_KEY"), timeout=timeout, max_retries=0, **kw)
        self.company = company
        self.sequential = company
        self._lock = threading.Lock()
        self.max_side = 1600 if company else None
        self.format_mode = "strict"  # strict → loose → prompt
        self.use_reasoning = True
        if company:
            self.models = [model or COMPANY_MODEL]
        else:
            env_model = model or os.getenv("OPENAI_MODEL")
            self.models = [env_model] + [m for m in DEFAULT_MODELS if m != env_model] if env_model else list(DEFAULT_MODELS)
        self.model = self.models[0]

    def _request(self, model, system, content, schema, name, fallback_hint, max_tokens=6000):
        if self.format_mode == "prompt":
            system = system + fallback_hint
        kwargs = dict(model=model, messages=[{"role": "system", "content": system}, {"role": "user", "content": content}],
                      max_completion_tokens=max_tokens)
        if self.format_mode == "strict":
            kwargs["response_format"] = {"type": "json_schema", "json_schema": {"name": name, "strict": True, "schema": schema}}
        elif self.format_mode == "loose":
            kwargs["response_format"] = {"type": "json_schema", "json_schema": {"name": name, "schema": schema}}
        if self.company:
            kwargs["reasoning_effort"] = "none"   # 안내문 3항: 생각 끄기 (10초 → 1초)
            kwargs["max_tokens"] = kwargs.pop("max_completion_tokens")
        elif self.use_reasoning and model.startswith(("gpt-5", "gpt-6", "o3", "o4")):
            kwargs["reasoning_effort"] = "low"   # 영수증 읽기는 깊은 추론이 필요 없음 → 빠르게
        if self.sequential:
            with self._lock:   # 안내문 4항: 동시에 여러 개 보내지 않기
                return self.client.chat.completions.create(**kwargs)
        return self.client.chat.completions.create(**kwargs)

    def _downgrade_format(self) -> bool:
        nxt = {"strict": "loose", "loose": "prompt"}.get(self.format_mode)
        if nxt:
            self.format_mode = nxt
            return True
        return False

    def _call_json(self, system, content, schema, name, fallback_hint, max_tokens=6000) -> dict:
        from openai import (APIConnectionError, APITimeoutError, AuthenticationError, BadRequestError,
                            InternalServerError, NotFoundError, PermissionDeniedError, RateLimitError)

        wait0 = 3 if self.company else 1
        last_err = None
        while True:
            model = self.model
            for attempt in range(5):
                try:
                    resp = self._request(model, system, content, schema, name, fallback_hint, max_tokens)
                    msg = resp.choices[0].message
                    if getattr(msg, "refusal", None):
                        raise RuntimeError(f"모델이 응답을 거절했습니다: {msg.refusal}")
                    return _parse_json(msg.content or "")
                except AuthenticationError as e:
                    raise RuntimeError(f"API 키가 틀렸습니다(401). 키와 환경 변수를 확인하세요: {e}")
                except (RateLimitError, APITimeoutError, APIConnectionError, InternalServerError) as e:
                    last_err = e
                    time.sleep(min(wait0 * 2 ** attempt, 30))
                except (NotFoundError, PermissionDeniedError, BadRequestError) as e:
                    text = str(e).lower()
                    last_err = e
                    if any(k in text for k in ("response_format", "json_schema", "schema", "strict", "format")) and self._downgrade_format():
                        continue  # 같은 모델로 형식만 바꿔 재시도
                    if "reasoning_effort" in text and self.use_reasoning and not self.company:
                        self.use_reasoning = False   # 이 옵션을 안 받는 모델이면 빼고 다시
                        continue
                    if self.company:
                        raise RuntimeError(f"사내 LLM 오류: {e}")
                    if isinstance(e, (NotFoundError, PermissionDeniedError)) or any(
                            k in text for k in ("model", "reasoning_effort", "max_completion_tokens")):
                        break
                    raise
                except (json.JSONDecodeError, ValueError) as e:  # JSON이 깨져서 온 경우
                    last_err = e
                    if self.format_mode != "prompt" and attempt >= 1:
                        self._downgrade_format()
                    time.sleep(wait0)
            idx = self.models.index(model)
            if self.company or idx + 1 >= len(self.models):
                raise RuntimeError(f"LLM 호출 실패: {last_err}")
            self.model = self.models[idx + 1]

    def _image(self, jpeg: bytes) -> dict:
        if self.max_side:
            jpeg = _shrink(jpeg, self.max_side)
        return {"type": "image_url", "image_url": {"url": "data:image/jpeg;base64," + base64.b64encode(jpeg).decode(), "detail": "high"}}

    def recognize(self, jpeg: bytes, hint: str = "이 이미지 속 영수증을 모두 찾아 규칙대로 읽어 줘.") -> dict:
        data = self._call_json(SYSTEM_PROMPT, [{"type": "text", "text": hint}, self._image(jpeg)],
                               RESPONSE_SCHEMA, "receipts", JSON_FALLBACK_HINT)
        data = scrub_card_numbers(sanitize(data))
        _normalize_boxes(data, jpeg, self.max_side)
        return data

    def private_lines(self, numbered_jpeg: bytes):
        """줄 번호를 단 영수증 이미지에서 개인정보가 있는 줄 번호들. 실패하면 None."""
        from privacy import PRIVACY_PROMPT, PRIVACY_SCHEMA
        try:
            data = self._call_json(PRIVACY_PROMPT, [{"type": "text", "text": "개인정보가 있는 줄 번호를 골라 줘."}, self._image(numbered_jpeg)],
                                   PRIVACY_SCHEMA, "private_lines", '\n출력: {"lines": [줄번호, ...]} 형태의 JSON만.', 4000)
            return [int(x) for x in (data.get("lines") or []) if str(x).lstrip("-").isdigit()]
        except Exception:
            return None

    def json_text(self, system: str, user: str, schema: dict, name: str) -> dict:
        """글자만 주고 JSON을 받는 짧은 호출 (계정 분류 등)."""
        return self._call_json(system, user, schema, name, "\n출력: 지정한 키를 가진 JSON 하나만.", 4000)

    def ping(self) -> str:
        """접속 확인용 짧은 텍스트 요청"""
        kwargs = dict(model=self.model, messages=[{"role": "user", "content": "OK라고만 답해."}])
        if self.company:
            kwargs["reasoning_effort"] = "none"
        r = self.client.chat.completions.create(**kwargs)
        return r.choices[0].message.content


class MockRecognizer:
    """API 없이 화면·파이프라인을 시험할 때 쓰는 가짜 인식기 (RECEIPT_MOCK=1)."""

    model = "mock"

    def recognize(self, jpeg: bytes, hint: str = "") -> dict:
        import hashlib

        h = int(hashlib.sha1(jpeg).hexdigest()[:8], 16)
        total = 8200 + (h % 20) * 1000
        vat = round(total / 11)
        r = {
            "bbox": [80, 40, 920, 960], "doc_type": "영수증", "transaction_group": "A",
            "date": f"2026-11-{10 + h % 18:02d}", "time": "12:30",
            "vendor": ["세븐일레븐 판교점", "스타벅스 정자점", "김밥천국", "GS25 기흥점"][h % 4], "vendor_ko": None,
            "biz_no": "220-81-62517", "approval_no": f"{h % 100000000:08d}", "address_city": "성남시",
            "payment_method": "신용카드", "currency": "KRW",
            "total": total, "supply": total - vat - (100 if h % 3 == 0 else 0), "vat": vat, "tax_free": None, "vat_printed": True,
            "other_amounts": [{"label": "봉투", "amount": 100}] if h % 3 == 0 else [],
            "items_summary": None, "is_cancel": False,
            "legibility": "일부흐림" if h % 5 == 0 else "선명",
            "unreadable_fields": [], "mask_regions": [[100, 700, 900, 760]], "notes": None,
        }
        return {"receipts": [r]}

    def private_lines(self, numbered_jpeg: bytes):
        return []

    def json_text(self, system, user, schema, name):
        return {}


def make_recognizer():
    """.env 설정에 따라 인식기를 고른다.
    - RECEIPT_MOCK=1        → 가짜 인식기
    - LLM_BASE_URL 이 있으면 → 사내 LLM (최종 평가용)
    - 그 밖에는             → OpenAI
    """
    if os.getenv("RECEIPT_MOCK") == "1":
        return MockRecognizer()
    base = os.getenv("LLM_BASE_URL", "").strip()
    if not base and os.getenv("AI_PROVIDER", "company") != "openai":
        base = COMPANY_URL  # 기본: 사내 LLM
    if base:
        key = os.getenv("LLM_KEY")
        if not key:
            raise RuntimeError("사내 LLM 키가 없습니다. 관리자 화면 'AI 설정'에서 키를 넣어 주세요")
        return OpenAIRecognizer(api_key=key, model=os.getenv("LLM_MODEL") or COMPANY_MODEL,
                                base_url=base, company=True, timeout=float(os.getenv("LLM_TIMEOUT", "180")))
    return OpenAIRecognizer()

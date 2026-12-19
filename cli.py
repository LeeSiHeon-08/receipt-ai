"""터미널에서 바로 돌려 보기

  python cli.py "[20261127-0015] 영수증.pptx" 영수증_AI_개발용_v4.zip --out out
  RECEIPT_MOCK=1 python cli.py sample.pdf      # API 없이 흐름만 시험
"""
import argparse
from pathlib import Path

from dotenv import load_dotenv

load_dotenv()

from pipeline import run  # noqa: E402
from recognizer import make_recognizer  # noqa: E402


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("files", nargs="*")
    ap.add_argument("--ping", action="store_true", help="LLM 서버 접속만 확인")
    ap.add_argument("--erp", help="전표 엑셀. 주면 영수증과 비교까지 한다 (파일 없이 주면 전표 해석 결과만 출력)")
    ap.add_argument("--out", default="out")
    ap.add_argument("--workers", type=int, default=6)
    ap.add_argument("--no-refine", action="store_true", help="여러 장일 때 한 장씩 다시 읽기를 끈다(빠름)")
    a = ap.parse_args()
    if a.ping:
        rec = make_recognizer()
        print("모델:", rec.model, "· 응답:", rec.ping())
        return
    if a.erp:
        from erp import parse_erp
        erp = parse_erp(a.erp)
        print(f"[전표] 시트 '{erp['sheet']}' · 머리글 {erp['header_row']}행 · 데이터 {erp['row_count']}행")
        for vno, v in erp["vouchers"].items():
            print(f"  {vno} {v['writer']}({v['writer_id']}) 합계행 {v['payable_total']} / 거래합 {v['tx_total']}")
            for t in v["transactions"]:
                print(f"    {t['id']} 행 {','.join(x.split('-')[-1] for x in t['lines'])} {t['date']} {t['vendor'][:12]:12s} "
                      f"비용 {t['expense']} 공급 {t['supply']} 부가세 {t['vat']} = {t['total']}")
        if not a.files:
            return
    if not a.files:
        ap.error("파일을 하나 이상 넣어 주세요")

    files = [(Path(f), Path(f).name) for f in a.files]
    res = run(files, make_recognizer(), a.out, workers=a.workers, refine=not a.no_refine,
              progress=lambda p: print(f"\r{p['stage']:9s} {p['done']}/{p['total']} {p.get('message', '')[:40]:40s}", end="", flush=True))
    print()
    s = res["summary"]
    print(f"영수증 {s['receipts']}건 · 인식 완료 {s['ok']} · 확인 필요 {s['check']} · 중복 의심 {s['duplicate']} · {s['seconds']}초 · {s['model']}")
    for f in res["files"]:
        if f["error"]:
            print(f"  [오류] {f['file']}: {f['error']}")
    for r in res["records"]:
        if r["kind"] != "receipt":
            continue
        f = r["fields"]
        print(f"- {r['id']:22s} {r['location_label']:16s} {f['date'] or '-':10s} {str(f['vendor'] or '-')[:14]:14s} "
              f"합계 {f['total']} 공급 {f['supply']} 부가세 {f['vat']}  [{r['status']}]")
        for i in r["issues"]:
            print(f"      · {i['message']}")
    print(f"결과: {Path(a.out) / 'results.json'}")
    if a.erp:
        from erp import verify
        out = verify(erp, res["records"])
        print("[검증]", out["summary"])
        for it in out["items"]:
            print(f"  [{it['verdict']}] {it['id']} {' / '.join(it['reasons'])}")
            for fx in it["fixes"]:
                print(f"      수정 권장: {fx['line']} {fx['cell']} {fx['from']} → {fx['to']}")


if __name__ == "__main__":
    main()

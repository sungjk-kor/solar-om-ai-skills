#!/usr/bin/env python3
"""정비 이력표 점검기. 고치지 않고 알리기만 한다. 파이썬 기본 기능만 쓴다.

  python check_events.py 결과.csv [--site-map 구성표.json]
"""
import argparse, csv, json, re, sys
from collections import Counter
from datetime import date

COLS = "event_id record_date work_date date_basis block inverter combiner string event_type cause quantity status description raw_text source_page confidence".split()
TYPES = {"모듈 교체", "세척", "커넥터 조치", "퓨즈 교체", "차단기 조치", "인버터 수리", "통신 조치", "경보", "점검", "기타"}
CAUSES = {"핫스팟", "파손", "오염", "접촉 불량", "부품 고장", "계통", "미상"}


def day(s):
    try:
        return date.fromisoformat(s)
    except ValueError:
        return None


def check(rows, site=None):
    err, look = [], []
    ids = Counter(r["event_id"] for r in rows)
    err += [f"{k}: event_id가 {n}번 나옴" for k, n in ids.items() if n > 1]
    for r in rows:
        k = r["event_id"] or "(번호 없음)"
        rec, work = day(r["record_date"]), day(r["work_date"]) if r["work_date"] else None
        if not rec:
            err.append(f"{k}: record_date '{r['record_date']}'를 날짜로 읽을 수 없음 (예: 2024-03-05)")
        if r["work_date"] and not work:
            err.append(f"{k}: work_date '{r['work_date']}'를 날짜로 읽을 수 없음")
        if (r["date_basis"] == "실제") != bool(r["work_date"]):
            err.append(f"{k}: date_basis와 work_date가 맞지 않음 (실제이면 work_date가 있고, 기록일이면 비움)")
        if r["status"] == "예정" and r["work_date"]:
            err.append(f"{k}: '예정'인데 고친 날이 있음")
        if rec and work and work > rec:
            err.append(f"{k}: 고친 날이 점검일자보다 늦음")
        if rec and rec > date.today():
            look.append(f"{k}: 점검일자가 오늘보다 뒤임")
        for col, ok in (("event_type", TYPES), ("cause", CAUSES), ("status", {"완료", "예정", "확인 필요"}),
                        ("date_basis", {"실제", "기록일"}), ("confidence", {"high", "medium", "low"})):
            if r[col] not in ok:
                err.append(f"{k}: {col} '{r[col]}'는 정해진 말이 아님")
        for col in ("raw_text", "source_page"):
            if not r[col].strip():
                err.append(f"{k}: {col}가 비어 있음 (원문을 다시 찾을 수 없음)")
        if r["quantity"]:
            if not re.fullmatch(r"\d+(\.\d+)?", r["quantity"]):
                err.append(f"{k}: quantity '{r['quantity']}'는 숫자가 아님")
            elif r["raw_text"] and not re.search(rf"(?<!\d){re.escape(r['quantity'])}(?!\d)", r["raw_text"]):
                look.append(f"{k}: 수량 {r['quantity']}가 원문에 없음")
        if not any(r[c] for c in ("block", "inverter", "combiner", "string")):
            look.append(f"{k}: 어느 설비인지 적혀 있지 않음")
        if site and r["combiner"]:
            want = site.get(r["combiner"])
            if want is None:
                look.append(f"{k}: 구성표에 접속반 {r['combiner']}가 없음")
            elif r["inverter"] and r["inverter"] != want:
                err.append(f"{k}: {r['combiner']}는 구성표에서 {want}인데 {r['inverter']}로 적힘")
        if r["confidence"] == "low" or r["status"] == "확인 필요":
            look.append(f"{k}: 사람이 확인 ({r['source_page']}쪽) {r['raw_text'][:40]}")
    for i, a in enumerate(rows):
        for b in rows[i + 1:]:
            same = all(a[c] == b[c] for c in ("block", "inverter", "combiner", "string", "event_type"))
            x, y = day(a["work_date"]) or day(a["record_date"]), day(b["work_date"]) or day(b["record_date"])
            if same and a["status"] == b["status"] and x and y and abs((x - y).days) <= 31 and a["event_type"] != "경보":
                look.append(f"{a['event_id']}와 {b['event_id']}: 같은 설비, 같은 정비가 31일 안에 두 번. 겹친 기록인지 확인")
    return err, look


def main():
    ap = argparse.ArgumentParser(description="정비 이력표 점검")
    ap.add_argument("csv"); ap.add_argument("--site-map")
    a = ap.parse_args()
    with open(a.csv, encoding="utf-8-sig", newline="") as f:
        rd = csv.DictReader(f)
        miss = [c for c in COLS if c not in (rd.fieldnames or [])]
        if miss:
            sys.exit("빠진 열: " + ", ".join(miss))
        rows = [{k: (r.get(k) or "").strip() for k in COLS} for r in rd]
    site = json.load(open(a.site_map, encoding="utf-8"))["combiner_to_inverter"] if a.site_map else None
    err, look = check(rows, site)
    print(f"정비 기록 {len(rows)}건")
    print("  종류:", ", ".join(f"{k} {v}" for k, v in Counter(r["event_type"] for r in rows).most_common()))
    print("  상태:", ", ".join(f"{k} {v}" for k, v in Counter(r["status"] for r in rows).most_common()))
    print("  날짜가 점검일자뿐인 기록:", sum(r["date_basis"] == "기록일" for r in rows), "건")
    for t, xs in (("고칠 것", err), ("확인할 것", look)):
        print(f"\n{t} {len(xs)}건")
        for x in xs:
            print("  -", x)
    sys.exit(1 if err else 0)


if __name__ == "__main__":
    main()

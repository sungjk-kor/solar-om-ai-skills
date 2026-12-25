#!/usr/bin/env python3
"""도면에서 뽑은 JSON의 숫자가 서로 맞는지 검산한다. 파이썬 기본 기능만 쓴다.

  python check_drawing.py 결과.json
읽기 실수를 찾는 용도이며 설계나 안전 검토가 아니다. 전압은 표준시험조건 값으로만 계산한다.
"""
import json, sys


def panels_in(c):
    n, p = c.get("string_count"), c.get("panels_per_string")
    if isinstance(p, list):
        return sum(p)
    return n * p if n is not None and p is not None else None


def longest(c):
    p = c.get("panels_per_string")
    return max(p) if isinstance(p, list) and p else p


def check(d):
    bad, skip, ok = [], [], []
    P, inv, cb = d.get("panels") or {}, d.get("inverters") or [], d.get("combiners") or []
    cap, sysv = d.get("capacity") or {}, (d.get("system") or {}).get("system_voltage_v")

    def compare(name, a, b, tol, unit):
        if a is None or b is None:
            skip.append(name + ": 값이 없어 건너뜀")
        elif abs(a - b) > tol * max(abs(a), abs(b)) + 1e-9:
            bad.append(f"{name}: {a:g}{unit} ≠ {b:g}{unit}")
        else:
            ok.append(f"{name}: {a:g}{unit}")

    tot, w = P.get("total_count"), P.get("power_w")
    compare("전체 용량 = 모듈 수 × 모듈 출력", cap.get("dc_kwp"), tot * w / 1000 if tot and w else None, 0.01, " kWp")
    parts = [panels_in(c) for c in cb]
    compare("전체 모듈 수 = 접속반별 합", tot, sum(parts) if parts and None not in parts else None, 0, "장")
    kw = [i.get("rated_kw") for i in inv]
    compare("인버터 용량 합", cap.get("ac_kw"), sum(kw) if kw and None not in kw else None, 0.01, " kW")

    for kind, xs in (("인버터", inv), ("접속반", cb)):
        ids = [x.get("id") for x in xs]
        for i in sorted({str(i) for i in ids if ids.count(i) > 1}):
            bad.append(f"{kind} 이름 {i}가 두 번 나옴")

    side_i = {(c, i["id"]) for i in inv for c in (i.get("combiners") or [])}
    side_c = {(c["id"], c["inverter"]) for c in cb if c.get("inverter")}
    if side_i and side_c:
        for c, i in sorted(side_i - side_c):
            bad.append(f"연결: 인버터 {i} 쪽에는 {c}가 있는데 접속반 {c} 쪽에는 그렇게 적혀 있지 않음")
        for c, i in sorted(side_c - side_i):
            bad.append(f"연결: 접속반 {c} 쪽에는 {i}인데 인버터 {i} 쪽 목록에는 {c}가 없음")
        if side_i == side_c:
            ok.append(f"접속반과 인버터 연결 {len(side_c)}건")
    else:
        skip.append("연결: 한쪽 자료만 있어 건너뜀")

    voc, vmp, isc = P.get("voc_v"), P.get("vmp_v"), P.get("isc_a")
    by_inv, cur = {i["id"]: i for i in inv}, {}
    for c in cb:
        n, i = longest(c), by_inv.get(c.get("inverter")) or {}
        if c.get("input_count") and c.get("string_count") and c["string_count"] > c["input_count"]:
            bad.append(f"{c['id']}: 스트링 {c['string_count']}개가 입력 회로 {c['input_count']}개보다 많음")
        if isinstance(c.get("panels_per_string"), list) and c.get("string_count") not in (None, len(c["panels_per_string"])):
            bad.append(f"{c['id']}: 스트링 수와 스트링별 모듈 수 목록의 길이가 다름")
        limit = min([v for v in (sysv, i.get("max_input_v")) if v] or [0])
        if n and voc and limit:
            v = n * voc
            if v > limit:
                bad.append(f"{c['id']}: 스트링 개방전압 {n} × {voc:g} = {v:g} V가 한계 {limit:g} V를 넘음")
            elif v > limit * 0.9:
                skip.append(f"{c['id']}: 개방전압 {v:g} V가 한계 {limit:g} V의 90%를 넘음. 저온에서 더 오르므로 원자료 확인")
        if n and vmp and i.get("mppt_min_v") and i.get("mppt_max_v") and not i["mppt_min_v"] <= n * vmp <= i["mppt_max_v"]:
            bad.append(f"{c['id']}: 동작전압 {n * vmp:g} V가 인버터 범위 {i['mppt_min_v']:g} ~ {i['mppt_max_v']:g} V 밖임")
        if isc and c.get("string_count") and c.get("inverter"):
            cur[c["inverter"]] = cur.get(c["inverter"], 0) + isc * c["string_count"]
    for k, a in cur.items():
        m = (by_inv.get(k) or {}).get("max_input_a")
        if m and a > m:
            bad.append(f"{k}: 모이는 단락전류 {a:.1f} A가 최대 입력전류 {m:g} A보다 큼. 연결이나 사양을 다시 확인")
    dc, ac = cap.get("dc_kwp"), cap.get("ac_kw")
    if dc and ac and not 0.8 <= dc / ac <= 1.6:
        bad.append(f"모듈 용량 ÷ 인버터 용량 = {dc / ac:.2f}. 보통 범위를 벗어나므로 단위(kW, MW)를 확인")
    return bad, skip, ok


def main():
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    d = json.load(open(sys.argv[1], encoding="utf-8"))
    bad, skip, ok = check(d)
    for t, xs in (("맞음", ok), ("어긋남", bad), ("건너뜀 · 참고", skip)):
        print(f"{t} {len(xs)}건")
        for x in xs:
            print("  -", x)
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()

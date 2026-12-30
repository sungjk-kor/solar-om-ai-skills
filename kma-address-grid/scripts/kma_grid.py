#!/usr/bin/env python3
"""주소나 위경도를 기상청 자료에 쓰는 좌표(위도·경도, 격자 nx·ny)로 바꾼다. 파이썬 기본 기능만 쓴다.

  python kma_grid.py --latlon 37.5665 126.9780
  python kma_grid.py --address "도로명 또는 지번 주소"     (환경변수 KAKAO_REST_API_KEY 필요)
  python kma_grid.py --grid 60 127                         (격자 → 격자 중심의 위경도)
  python kma_grid.py --csv 목록.csv --out 결과.csv         (열: name, address, lat, lon)
"""
import argparse, csv, json, math, os, re, sys
import urllib.error, urllib.parse, urllib.request

# 기상청 단기예보 격자: 람베르트 정각원추도법, 5 km 간격, X 149칸 × Y 253칸
RE, GRID = 6371.00877, 5.0            # 지구 반지름(km), 격자 간격(km)
SLAT1, SLAT2 = 30.0, 60.0             # 표준위도(도)
OLON, OLAT, XO, YO = 126.0, 38.0, 43, 136   # 기준점 경도, 위도(도)와 그 격자 번호
NX, NY = 149, 253
LAT_RANGE, LON_RANGE = (32.5, 39.0), (124.0, 132.5)   # 국내 주소로 볼 범위
EDGE_KM = 0.3                         # 칸 경계에서 이보다 가까우면 옆 칸도 알린다

_R = math.pi / 180
_t = lambda lat: math.tan(math.pi / 4 + lat * _R / 2)
_SN = math.log(math.cos(SLAT1 * _R) / math.cos(SLAT2 * _R)) / math.log(_t(SLAT2) / _t(SLAT1))
_SF = _t(SLAT1) ** _SN * math.cos(SLAT1 * _R) / _SN
_RO = RE / GRID * _SF / _t(OLAT) ** _SN

OUT = "name address lat lon nx ny grid_lat grid_lon grid_dist_km matched_address coord_source status note".split()


class Problem(Exception):
    """사용자에게 그대로 보여 줄 문제."""


def to_xy(lat, lon):
    """위경도 → 반올림하기 전의 격자 좌표."""
    ra = RE / GRID * _SF / _t(lat) ** _SN
    th = (lon - OLON) * _R * _SN
    return ra * math.sin(th) + XO, _RO - ra * math.cos(th) + YO


def to_grid(lat, lon):
    x, y = to_xy(lat, lon)
    return math.floor(x + 0.5), math.floor(y + 0.5)


def to_latlon(nx, ny):
    """격자 번호 → 격자 중심의 위경도."""
    xn, yn = nx - XO, _RO - (ny - YO)
    ra = math.hypot(xn, yn)
    lat = 2 * math.atan((RE / GRID * _SF / ra) ** (1 / _SN)) - math.pi / 2
    return lat / _R, math.atan2(xn, yn) / _SN / _R + OLON


def distance_km(a, b):
    (p1, l1), (p2, l2) = [(x * _R, y * _R) for x, y in (a, b)]
    h = math.sin((p2 - p1) / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin((l2 - l1) / 2) ** 2
    return 2 * RE * math.asin(math.sqrt(h))


def inside(v, r):
    return r[0] <= v <= r[1]


def convert(lat, lon):
    if not (math.isfinite(lat) and math.isfinite(lon)):
        raise Problem("위도와 경도가 숫자가 아님")
    if inside(lon, LAT_RANGE) and inside(lat, LON_RANGE):
        raise Problem(f"위도와 경도가 뒤바뀐 것으로 보임 (위도 {lat}, 경도 {lon})")
    if not (inside(lat, LAT_RANGE) and inside(lon, LON_RANGE)):
        raise Problem(f"국내 범위를 벗어난 좌표임 (위도 {lat}, 경도 {lon})")
    x, y = to_xy(lat, lon)
    nx, ny = to_grid(lat, lon)
    c = to_latlon(nx, ny)
    near = []
    for v, n, dx, dy in ((x, nx, 1, 0), (y, ny, 0, 1)):
        off = v - n
        if (0.5 - abs(off)) * GRID < EDGE_KM:
            s = 1 if off > 0 else -1
            near.append((nx + s * dx, ny + s * dy))
    return {"lat": round(lat, 6), "lon": round(lon, 6), "nx": nx, "ny": ny,
            "grid_lat": round(c[0], 6), "grid_lon": round(c[1], 6),
            "grid_dist_km": round(distance_km((lat, lon), c), 2),
            "note": "칸 경계에서 가까움, 옆 칸: " + ", ".join(f"({a}, {b})" for a, b in near) if near else ""}


def kakao(address):
    """카카오 '주소로 좌표 변환'. 결과 목록을 그대로 돌려준다."""
    key = os.environ.get("KAKAO_REST_API_KEY", "").strip()
    if not key:
        raise Problem("KAKAO_REST_API_KEY가 없음. 키를 넣거나 위도·경도를 직접 넣을 것")
    url = "https://dapi.kakao.com/v2/local/search/address.json?" + urllib.parse.urlencode({"query": address, "size": 10})
    req = urllib.request.Request(url, headers={"Authorization": "KakaoAK " + key})
    try:
        with urllib.request.urlopen(req, timeout=15) as r:
            return json.load(r)["documents"]
    except urllib.error.HTTPError as e:
        raise Problem(f"카카오가 요청을 거절함 (HTTP {e.code}). 키와 앱 설정, 사용 한도를 확인할 것")
    except (OSError, ValueError, KeyError) as e:
        raise Problem(f"카카오에 연결하지 못함 ({type(e).__name__}). 이 환경에서 dapi.kakao.com 접속이 막혔을 수 있음")


def numbers(s):
    """주소의 건물번호·지번만 뽑는다. '100-1번지' → '100-1'. '2길', '3리', '1동'의 숫자는 뺀다."""
    return re.findall(r"(?<![\d-])(\d+(?:-\d+)?)(?:번지)?(?=[\s,(]|$)", s)


def from_address(address):
    """(위도, 경도, 찾은 주소, 확인할 점)을 돌려준다. 하나로 정할 수 없으면 고르지 않고 멈춘다."""
    docs = kakao(address)
    if not docs:
        raise Problem("주소를 찾지 못함. 건물 이름과 동·호수를 빼고 다시 해 볼 것")
    if len(docs) > 1:
        raise Problem("후보가 여러 개임. 시·군·구까지 적을 것: " + " / ".join(d["address_name"] for d in docs[:5]))
    d = docs[0]
    warn = []
    if d["address_type"] in ("REGION", "ROAD"):
        warn.append("번지까지 찾지 못해 동네나 도로의 대표 지점임")
    else:
        known = " ".join(filter(None, [d["address_name"], (d.get("address") or {}).get("address_name"),
                                       (d.get("road_address") or {}).get("address_name")]))
        want = numbers(address)
        if want and want[0] not in numbers(known):
            warn.append("입력한 번지와 찾은 번지가 다름")
    return float(d["y"]), float(d["x"]), d["address_name"], "; ".join(warn)


def run(name="", address="", lat="", lon=""):
    """한 건을 처리한다. 실패하면 좌표를 비우고 까닭을 적는다."""
    row = dict.fromkeys(OUT, "")
    row.update(name=name, address=address, status="확인 필요")
    try:
        if str(lat).strip() and str(lon).strip():
            try:
                la, lo = float(lat), float(lon)
            except ValueError:
                raise Problem(f"위도·경도를 숫자로 읽을 수 없음 ({lat}, {lon})")
            matched, warn, src = "", "", "입력값"
        elif str(lat).strip() or str(lon).strip():
            raise Problem("위도와 경도 중 하나가 비어 있음")
        elif address.strip():
            la, lo, matched, warn = from_address(address.strip())
            src = "카카오 주소 검색"
        else:
            raise Problem("주소와 위경도가 모두 비어 있음")
        row.update(convert(la, lo), matched_address=matched, coord_source=src)
        if not warn:
            row["status"] = "완료"
        row["note"] = "; ".join(filter(None, [warn, row["note"]]))
    except Problem as e:
        row["note"] = str(e)
    return row


def show(r):
    for label, v in (("이름", r["name"]), ("입력한 주소", r["address"]), ("찾은 주소", r["matched_address"])):
        if v:
            print(f"{label}: {v}")
    if r["nx"] != "":
        print(f"위도, 경도: {r['lat']}, {r['lon']}  (도, 출처: {r['coord_source']})")
        print(f"격자 nx, ny: {r['nx']}, {r['ny']}")
        print(f"격자 중심: {r['grid_lat']}, {r['grid_lon']}  (이 지점에서 {r['grid_dist_km']} km)")
    print("상태: " + r["status"] + (f" - {r['note']}" if r["note"] else ""))


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    g = p.add_mutually_exclusive_group(required=True)
    g.add_argument("--address")
    g.add_argument("--latlon", nargs=2, metavar=("위도", "경도"))
    g.add_argument("--grid", nargs=2, type=int, metavar=("NX", "NY"))
    g.add_argument("--csv")
    p.add_argument("--out", help="--csv의 결과 파일")
    p.add_argument("--json", action="store_true", help="결과를 JSON으로 출력")
    a = p.parse_args()

    if a.grid:
        nx, ny = a.grid
        if not (1 <= nx <= NX and 1 <= ny <= NY):
            sys.exit(f"격자 범위를 벗어남 (nx 1~{NX}, ny 1~{NY})")
        lat, lon = to_latlon(nx, ny)
        print(json.dumps({"nx": nx, "ny": ny, "grid_lat": round(lat, 6), "grid_lon": round(lon, 6)}) if a.json
              else f"격자 ({nx}, {ny}) 중심: 위도 {lat:.6f}, 경도 {lon:.6f}")
        return
    if a.csv:
        if not a.out:
            sys.exit("--out 결과.csv가 필요함")
        if os.path.abspath(a.out) == os.path.abspath(a.csv):
            sys.exit("원본에 덮어쓸 수 없음. --out에 다른 이름을 쓸 것")
        try:
            with open(a.csv, encoding="utf-8-sig", newline="") as f:
                rd = csv.DictReader(f)
                if not {"address", "lat"} & set(rd.fieldnames or []):
                    sys.exit("address 열이나 lat, lon 열이 필요함")
                rows = [run(*((r.get(k) or "") for k in ("name", "address", "lat", "lon"))) for r in rd]
        except UnicodeDecodeError:
            sys.exit("UTF-8이 아님. 엑셀에서 'CSV UTF-8'로 다시 저장할 것")
        with open(a.out, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.DictWriter(f, OUT)
            w.writeheader()
            w.writerows(rows)
        bad = [r for r in rows if r["status"] != "완료"]
        print(f"{len(rows)}건 중 완료 {len(rows) - len(bad)}건, 확인 필요 {len(bad)}건 → {a.out}")
        for r in bad:
            print(f"  - {r['name'] or r['address'] or '(이름 없음)'}: {r['note']}")
        sys.exit(1 if bad else 0)
    r = run(address=a.address) if a.address is not None else run(lat=a.latlon[0], lon=a.latlon[1])
    print(json.dumps(r, ensure_ascii=False)) if a.json else show(r)
    sys.exit(0 if r["status"] == "완료" else 1)


if __name__ == "__main__":
    main()

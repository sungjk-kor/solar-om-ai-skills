#!/usr/bin/env python3
"""물품 검수조서(hwpx)를 목록(CSV)과 사진으로 한꺼번에 만든다.

  python fill_inspection.py 목록.csv --photos 사진폴더 -o 결과폴더
  python fill_inspection.py 목록.csv --form 내양식.hwpx --photos 사진폴더 -o 결과폴더

양식에서 '구매 목적', '구매 일자' 같은 칸 이름을 찾아 바로 오른쪽 칸을 채운다.
양식 원본은 바꾸지 않는다. 서명 그림은 넣지 않으며, 양식에 있던 서명도 기본으로 뺀다.
필요: lxml, Pillow (아이폰 HEIC 사진은 pillow-heif)
"""
import argparse, copy, csv, datetime as dt, io, pathlib, re, sys, zipfile
from lxml import etree
from PIL import Image, ImageOps

HP = "http://www.hancom.co.kr/hwpml/2011/paragraph"
HC = "http://www.hancom.co.kr/hwpml/2011/core"
OPF = "http://www.idpf.org/2007/opf/"
P, C = "{%s}" % HP, "{%s}" % HC
DEFAULT_FORM = pathlib.Path(__file__).resolve().parent.parent / "assets" / "blank_form.hwpx"
FIELDS = {"구매목적": "구매 목적", "구매물품": "구매 물품", "구매일자": "구매 일자", "검수일자": "검수 일자", "구매금액": "구매 금액"}
XML_HEAD = b'<?xml version="1.0" encoding="UTF-8" standalone="yes" ?>'

norm = lambda s: re.sub(r"\s+", "", s or "")
text_of = lambda e: "".join("".join(t.itertext()) for t in e.iter(P + "t"))


def addr(tc):
    a, s = tc.find(P + "cellAddr"), tc.find(P + "cellSpan")
    return int(a.get("rowAddr")), int(a.get("colAddr")), int(s.get("rowSpan")), int(s.get("colSpan"))


def cells(tbl):
    return [tc for tr in tbl.findall(P + "tr") for tc in tr.findall(P + "tc")]


def find_label(root, label):
    for tbl in root.iter(P + "tbl"):
        for tc in cells(tbl):
            if norm(text_of(tc)) == norm(label):
                return tbl, tc
    return None, None


def right_of(tbl, tc):
    r, c, _, cs = addr(tc)
    for x in cells(tbl):
        r2, c2, rs2, _ = addr(x)
        if c2 == c + cs and r2 <= r < r2 + rs2:
            return x


def drop_layout(e):
    """한글이 열 때 줄 배치를 다시 계산하도록 저장된 배치값을 지운다."""
    for l in list(e.iter(P + "linesegarray")):
        l.getparent().remove(l)


def set_text(p, value):
    runs = p.findall(P + "run")
    for r in runs[1:]:
        p.remove(r)
    r = runs[0]
    for ch in list(r):
        r.remove(ch)
    etree.SubElement(r, P + "t").text = value
    drop_layout(p)


def set_cell(tc, value):
    sub = tc.find(P + "subList")
    ps = sub.findall(P + "p")
    for p in ps[1:]:
        sub.remove(p)
    set_text(ps[0], value)


def parse_date(s):
    m = re.fullmatch(r"\s*(\d{4})\D+(\d{1,2})\D+(\d{1,2})\D*", s or "")
    return dt.date(*map(int, m.groups())) if m else None


def money(row):
    raw = re.sub(r"[,\s원]", "", row.get("구매금액", ""))
    if not raw:
        return None, ""
    if not raw.isdigit():
        raise SystemExit(f"구매금액을 읽을 수 없습니다: {row['구매금액']}")
    vat = row.get("부가세", "").strip()
    return int(raw), f"{int(raw):,}" + (f"(부가세{vat})" if vat else "")


PIC = """<hp:pic xmlns:hp="%s" xmlns:hc="%s" id="{id}" zOrder="{z}" numberingType="PICTURE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" href="" groupLevel="0" instid="{inst}" reverse="0"><hp:offset x="0" y="0"/><hp:orgSz width="{w}" height="{h}"/><hp:curSz width="{w}" height="{h}"/><hp:flip horizontal="0" vertical="0"/><hp:rotationInfo angle="0" centerX="{cx}" centerY="{cy}" rotateimage="1"/><hp:renderingInfo><hc:transMatrix e1="1" e2="0" e3="0" e4="0" e5="1" e6="0"/><hc:scaMatrix e1="1" e2="0" e3="0" e4="0" e5="1" e6="0"/><hc:rotMatrix e1="1" e2="0" e3="0" e4="0" e5="1" e6="0"/></hp:renderingInfo><hc:img binaryItemIDRef="{ref}" bright="0" contrast="0" effect="REAL_PIC" alpha="0"/><hp:imgRect><hc:pt0 x="0" y="0"/><hc:pt1 x="{w}" y="0"/><hc:pt2 x="{w}" y="{h}"/><hc:pt3 x="0" y="{h}"/></hp:imgRect><hp:imgClip left="0" right="{dw}" top="0" bottom="{dh}"/><hp:inMargin left="0" right="0" top="0" bottom="0"/><hp:imgDim dimwidth="{dw}" dimheight="{dh}"/><hp:effects/><hp:sz width="{w}" widthRelTo="ABSOLUTE" height="{h}" heightRelTo="ABSOLUTE" protect="0"/><hp:pos treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="1" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="PARA" vertAlign="TOP" horzAlign="LEFT" vertOffset="0" horzOffset="0"/><hp:outMargin left="0" right="0" top="0" bottom="0"/></hp:pic>""" % (HP, HC)


def load_photo(path):
    if path.suffix.lower() in (".heic", ".heif"):
        try:
            import pillow_heif
        except ImportError:
            raise SystemExit("HEIC 사진을 읽으려면 pillow-heif가 필요합니다: pip install pillow-heif")
        pillow_heif.register_heif_opener()
    im = ImageOps.exif_transpose(Image.open(path)).convert("RGB")
    im.thumbnail((1600, 1600))
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=88)      # 촬영 위치 같은 사진 속 정보는 저장하지 않는다
    return buf.getvalue(), im.size


def photo_slots(root):
    tbl, tc = find_label(root, "구매 사진")
    if tc is None:
        return []
    r = addr(tc)[0] + addr(tc)[2]
    return sorted((x for x in cells(tbl) if addr(x)[0] == r), key=lambda x: addr(x)[1])


def share_slots(names, slots):
    """사진 칸보다 사진이 많으면 앞 칸부터 고르게 나눠 한 칸에 여러 장을 나란히 넣는다."""
    q, r = divmod(len(names), len(slots))
    if q == 0:
        return [names[i:i + 1] for i in range(len(slots))]
    out, i = [], 0
    for k in range(len(slots)):
        m = q + (k < r)
        out.append(names[i:i + m])
        i += m
    return out


def put_photos(tc, photos, n):
    """한 칸에 사진을 높이를 맞춰 나란히 넣는다. photos = [(그림 id, (가로, 세로)), ...]"""
    set_cell(tc, "")
    sz, mg = tc.find(P + "cellSz"), tc.find(P + "cellMargin")
    gap = 600
    W = int(sz.get("width")) - int(mg.get("left")) - int(mg.get("right")) - 200 - gap * (len(photos) - 1)
    H = int(sz.get("height")) - int(mg.get("top")) - int(mg.get("bottom")) - 800
    h = min(H, W / sum(a / b for _, (a, b) in photos))     # 가로세로 비율을 지킨다
    run = tc.find(P + "subList").find(P + "p").find(P + "run")
    for ch in list(run):
        run.remove(ch)
    for k, (ref, size) in enumerate(photos):
        w, hh = int(h * size[0] / size[1]), int(h)
        if k:
            etree.SubElement(run, P + "t").text = " "
        run.append(etree.fromstring(PIC.format(id=1500000000 + n + k, inst=430000000 + n + k, z=20 + n + k, w=w, h=hh,
                                               cx=w // 2, cy=hh // 2, ref=ref, dw=size[0] * 75, dh=size[1] * 75)))
    etree.SubElement(run, P + "t")


def set_checks(root, row, warn):
    for key, word in (("내역일치", "내역이"), ("수량일치", "수량이")):
        v = row.get(key, "").strip()
        if v not in ("", "일치", "불일치"):
            raise SystemExit(f"{key}에는 일치, 불일치, 빈칸만 쓸 수 있습니다: {v}")
        done = False
        for tbl in root.iter(P + "tbl"):
            for tc in cells(tbl):
                if word in norm(text_of(tc)) and "일치여부" in norm(text_of(tc)):
                    a = right_of(tbl, tc)
                    b = right_of(tbl, a)
                    set_cell(a, ("■" if v == "일치" else "□") + " 일치")
                    set_cell(b, ("■" if v == "불일치" else "□") + " 불일치")
                    done = True
        if not done:
            warn.append(f"양식에서 {key} 칸을 찾지 못함")
        elif not v:
            warn.append(f"{key} 확인 안 됨(빈칸으로 둠)")


def build(form, row, photos_dir, out, opt):
    warn = []
    zin = zipfile.ZipFile(form)
    data = {i.filename: zin.read(i) for i in zin.infolist()}
    root = etree.fromstring(data["Contents/section0.xml"])
    hpf = etree.fromstring(data["Contents/content.hpf"])
    man = hpf.find("{%s}manifest" % OPF)
    slots = photo_slots(root)

    # 양식에 있던 그림을 뺀다: 사진 칸의 그림과 서명. 제목 쪽에 글자처럼 놓인 그림(로고)은 남긴다
    slot_pics = [p for s in slots for p in s.iter(P + "pic")]
    every = list(root.iter())
    first = find_label(root, FIELDS["구매목적"])[1]
    top = every.index(first) if first is not None else -1
    keep, dropped, signs = set(), 0, 0
    for pic in list(root.iter(P + "pic")):
        pos = pic.find(P + "pos")
        logo = every.index(pic) < top and pos is not None and pos.get("treatAsChar") == "1"
        if pic not in slot_pics and (logo or opt.keep_sign):
            keep.add(pic.find(C + "img").get("binaryItemIDRef"))
            signs += not logo
        else:
            dropped += pic not in slot_pics
            pic.getparent().remove(pic)
    if signs:
        warn.append("양식의 서명 그림을 그대로 둠")
    if dropped:
        warn.append(f"양식의 그림 {dropped}개를 뺌(서명으로 봄. 로고였다면 한글에서 다시 넣기)")
    for it in list(man):
        if it.get("href", "").startswith("BinData/") and it.get("id") not in keep:
            data.pop(it.get("href"), None)
            man.remove(it)

    amount, shown = money(row)
    vals = {k: row.get(k, "").strip() for k in FIELDS}
    vals["구매금액"] = shown
    for k in ("구매일자", "검수일자"):
        if vals[k]:
            d = parse_date(vals[k])
            if not d:
                raise SystemExit(f"{k}를 읽을 수 없습니다: {vals[k]}")
            vals[k] = f"{d.year}년 {d.month}월 {d.day}일"
            tbl, tc = find_label(root, FIELDS[k])
            old = right_of(tbl, tc) if tc is not None else None
            if old is not None and re.search(r"일\s*\(.{0,2}\)\s*$", text_of(old)):   # 요일 칸이 있는 양식
                vals[k] += f"({'월화수목금토일'[d.weekday()]})"
    b, i = parse_date(vals["구매일자"]), parse_date(vals["검수일자"])
    if b and i and i < b:
        warn.append("검수일자가 구매일자보다 빠름")
    if i and i > dt.date.today():
        warn.append("검수일자가 오늘보다 뒤임")
    if row.get("비고", "").strip():
        vals["구매물품"] += f" ({row['비고'].strip()})"
    for k, label in FIELDS.items():
        tbl, tc = find_label(root, label)
        cell = right_of(tbl, tc) if tc is not None else None
        if cell is None:
            warn.append(f"양식에서 '{label}' 칸을 찾지 못함")
            continue
        if not vals[k] and re.fullmatch(r"(\d{4})?년월일(\(\))?", norm(text_of(cell))):
            vals[k] = text_of(cell)             # 손으로 적을 수 있게 양식의 '년 월 일'을 남긴다
            warn.append(f"{k} 빈칸")
            continue
        set_cell(cell, vals[k])
        if not vals[k]:
            warn.append(f"{k} 빈칸")
    set_checks(root, row, warn)

    if opt.program:                         # 제목 표의 「사업명」
        for t in root.iter(P + "t"):
            if t.text and re.fullmatch(r"\s*「.*」\s*", t.text):
                t.text = f"「{opt.program}」"
                break
        else:
            warn.append("양식에서 「사업명」 자리를 찾지 못함")
    if opt.inspector:
        tbl, tc = find_label(root, "검수자")
        if tc is None:
            warn.append("양식에서 '검수자' 칸을 찾지 못함")
        else:
            set_cell(right_of(tbl, tc), f"{opt.inspector}          (인)")

    names = [row.get(f"사진{n}", "").strip() for n in range(1, 10)]
    names = [n for n in names if n]
    if names and not slots:
        raise SystemExit("양식에서 '구매 사진' 칸을 찾지 못했습니다.")
    n = 0
    for tc, group in zip(slots, share_slots(names, slots) if slots else []):
        if not group:
            set_cell(tc, "")
            continue
        photos, first = [], n + 1
        for name in group:
            n += 1
            path = photos_dir / name
            if not path.is_file():
                raise SystemExit(f"사진이 없습니다: {path}")
            jpg, size = load_photo(path)
            ref = f"photo{n}"
            data[f"BinData/{ref}.jpg"] = jpg
            etree.SubElement(man, "{%s}item" % OPF, {"id": ref, "href": f"BinData/{ref}.jpg", "media-type": "image/jpg", "isEmbeded": "1"})
            photos.append((ref, size))
        put_photos(tc, photos, first)
    if not names:
        warn.append("사진 없음")

    drop_layout(root)
    data["Contents/section0.xml"] = XML_HEAD + etree.tostring(root, encoding="UTF-8")
    data["Contents/content.hpf"] = XML_HEAD + etree.tostring(hpf, encoding="UTF-8")
    data.pop("Preview/PrvImage.png", None)   # 양식의 옛 미리보기 그림
    if "Preview/PrvText.txt" in data:
        data["Preview/PrvText.txt"] = "\r\n".join(filter(None, (text_of(c).strip() for t in root.iter(P + "tbl") for c in cells(t)))).encode("utf-8")
    with zipfile.ZipFile(out, "w") as z:     # mimetype은 맨 앞에, 압축하지 않고 넣는다
        z.writestr(zipfile.ZipInfo("mimetype"), data.pop("mimetype"))
        for k, v in data.items():
            stored = k == "version.xml" or k.startswith("BinData/")
            z.writestr(k, v, zipfile.ZIP_STORED if stored else zipfile.ZIP_DEFLATED)

    # 다시 열어 넣은 값과 비교한다
    z = zipfile.ZipFile(out)
    r2 = etree.fromstring(z.read("Contents/section0.xml"))
    for k, label in FIELDS.items():
        tbl, tc = find_label(r2, label)
        if tc is not None and text_of(right_of(tbl, tc)) != vals[k]:
            raise SystemExit(f"저장한 값이 다릅니다: {out.name} {k}")
    if sum(len(list(s.iter(P + "pic"))) for s in photo_slots(r2)) != len(names) or z.testzip():
        raise SystemExit(f"저장한 사진 수가 다르거나 파일이 손상됨: {out.name}")
    return amount or 0, warn


def main():
    ap = argparse.ArgumentParser(description="물품 검수조서(hwpx) 만들기")
    ap.add_argument("csv")
    ap.add_argument("--form", default=str(DEFAULT_FORM), help="빈 양식이나 전에 쓴 검수조서(hwpx)")
    ap.add_argument("--photos", default=".", help="사진 폴더")
    ap.add_argument("-o", "--out", required=True, help="결과 폴더")
    ap.add_argument("--program", help="제목의 사업명")
    ap.add_argument("--inspector", help="검수자 이름")
    ap.add_argument("--keep-sign", action="store_true", help="양식에 있던 서명 그림을 남긴다. 검수자가 확인을 마친 뒤에만 쓴다")
    ap.add_argument("--overwrite", action="store_true", help="같은 이름의 결과가 있으면 바꾼다")
    o = ap.parse_args()
    rows = list(csv.DictReader(open(o.csv, encoding="utf-8-sig", newline="")))
    rows = [{(k or "").strip(): (v or "") for k, v in r.items() if k} for r in rows]
    out = pathlib.Path(o.out)
    out.mkdir(parents=True, exist_ok=True)
    total, todo = 0, 0
    for n, r in enumerate(rows, 1):
        no = r.get("번호", "").strip() or f"{n:02d}"
        name = re.sub(r'[\\/:*?"<>|]', "", r.get("구매물품", "")).strip() or "이름없음"
        f = out / f"검수조서_{no}_{name}.hwpx"
        if f.resolve() == pathlib.Path(o.form).resolve():
            raise SystemExit("결과가 양식 파일을 덮어쓰게 됩니다. 다른 폴더를 고르십시오.")
        if f.exists() and not o.overwrite:
            raise SystemExit(f"이미 있습니다: {f}  (바꾸려면 --overwrite)")
        a, w = build(o.form, r, pathlib.Path(o.photos), f, o)
        total += a
        todo += bool(w)
        print(f"{f.name}: " + ("; ".join(w) if w else "모두 채움"))
    print(f"\n{len(rows)}건, 구매금액 합계 {total:,}원. 확인할 것이 있는 문서 {todo}건.")
    print("서명은 넣지 않았습니다." if not o.keep_sign else "서명 그림을 남겼습니다. 검수자가 확인한 문서인지 다시 보십시오.")


if __name__ == "__main__":
    main()

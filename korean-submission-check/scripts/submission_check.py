#!/usr/bin/env python3
"""제출 전 워드 문서 점검기. 고치지 않고 찾아서 알리기만 한다.

  python submission_check.py 문서1.docx 문서2.docx --name 회사이름 --same "중앙 인버터,센트럴 인버터"
  --name : 정확한 표기. 대소문자만 다른 표기를 찾는다 (여러 번 쓸 수 있음)
  --same : 같은 뜻으로 섞어 쓰면 안 되는 말을 쉼표로 묶음 (여러 번 쓸 수 있음)
필요한 것: python-docx (그림 비율 점검은 Pillow)
"""
import argparse, io, re, sys
from collections import Counter
import docx
import hang_indent
from docx.oxml.ns import qn
from docx.table import Table

MARKS = [r"【[^】]*】", r"\[확인[^\]]*\]", r"초안", r"가칭", r"TODO|TBD|XXX", r"작성\s?중", r"[○◯]{2,}", r"내부용"]
SPACING = [r"[할될갈볼올줄] ?수(?=[있없])", r"[가-힣]할수", r"[가-힣]{2}시(?= [가-힣]+(?:까지|에는))",
           r"(?:적용|진행|대기|운영|개발)중(?=[이인에입임])", r"\s[,.)]", r"\(\s|\s:(?=\s)"]
NUM = re.compile(r"^[+\-−]?[\d,]+(?:\.\d+)?$")
RANGE = re.compile(r"^([\d.]+)\s*[~∼-]\s*([\d.]+)\s*%?$")
HEADNO = re.compile(r"^(\d+(?:\.\d+)*)[.\s]")


def ptext(p):
    return "".join(t.text or "" for t in p.iter(qn("w:t")))


def num(s):
    s = s.strip().rstrip("%").replace("−", "-").strip()
    return float(s.replace(",", "")) if NUM.match(s) else None


def style_level(d, p):
    s = p.pPr.pStyle.val if p.pPr is not None and p.pPr.pStyle is not None else None
    for st in d.styles:
        if st.style_id == s:
            m = re.match(r"(?i)heading (\d)", st.name or "")
            return int(m.group(1)) if m else None


def check_text(paras, names, sames, add):
    whole = "\n".join(paras)
    for t in paras:
        for r in MARKS:
            for m in re.finditer(r, t):
                add("작성 중 표시", m.group(0), t)
        if re.search(r"[☐☑☒□■]", t):          # 체크박스 줄은 띄어쓰기를 보지 않는다
            continue
        if re.search(r"\S {2,}\S", t):
            add("이중 공백", "", t)
        for r in SPACING:
            for m in re.finditer(r, t):
                add("띄어쓰기 의심", m.group(0).strip(), t)
    for n in names:
        for w, c in Counter(re.findall(r"(?<![\w.@/])" + re.escape(n) + r"(?![\w-]*\.\w)", whole, re.I)).items():
            if w != n:
                add("이름 표기", f"{w} {c}곳 → {n}", "")
    for g in sames:
        ws = [w.strip() for w in g.split(",")]
        c = {w: whole.count(w) for w in ws if whole.count(w)}
        if len(c) > 1:
            add("용어 섞임", " / ".join(f"{k} {v}곳" for k, v in c.items()), "")
    long = Counter(t for t in paras if len(t) >= 40)
    for t, c in long.items():
        if c > 1:
            add("같은 문단 반복", f"{c}번", t)


def check_numbers(d, add):
    prev, heads = None, []
    for p in d.element.body.iterchildren(qn("w:p")):
        lv = style_level(d, p)
        if lv and ptext(p).strip():
            heads.append((lv, ptext(p).strip()))
    numbered = {lv for lv, t in heads if HEADNO.match(t)}
    for lv, t in heads:
        m = HEADNO.match(t)
        if not m:
            if lv in numbered:
                add("번호 없는 제목", "", t)
            continue
        cur = [int(x) for x in m.group(1).split(".")]
        if prev:
            k = len(cur)
            ok = (k > len(prev) and cur[:-1] == prev and cur[-1] == 1) or \
                 (k <= len(prev) and cur[:-1] == prev[:k - 1] and cur[-1] == prev[k - 1] + 1)
            if not ok:
                add("제목 번호 순서", f"{'.'.join(map(str, prev))} 다음 {m.group(1)}", t)
        prev = cur


def check_sum(cells, where, add):
    """마지막 칸이 계·합계인 줄에서 앞 칸의 합을 비교한다. cells: [(머리글, 값)]"""
    if len(cells) < 3 or not re.fullmatch(r"(?:합\s?계|총\s?계|계)", cells[-1][0].strip()):
        return
    vals = [v for _, v in cells]
    rs = [RANGE.match(v.strip()) for v in vals]
    if all(rs):
        lo, hi = (round(sum(float(r.group(i)) for r in rs[:-1]), 3) for i in (1, 2))
        if (lo, hi) != (float(rs[-1].group(1)), float(rs[-1].group(2))):
            add("합계", f"항목 합 {lo:g}~{hi:g}, 적힌 값 {vals[-1]}", where)
        return True
    ns = [num(v) for v in vals]
    if None not in ns:
        s, dec = sum(ns[:-1]), max(len(v.partition(".")[2].rstrip("% ")) for v in vals)
        if abs(s - ns[-1]) > 0.5 * 10 ** -dec:
            add("합계", f"항목 합 {s:g}, 적힌 값 {ns[-1]:g}", where)
        return True


def check_tables(d, add):
    inds, allhead = Counter(), []
    for i, t in enumerate(d.element.body.iterchildren(qn("w:tbl")), 1):
        ind = t.tblPr.find(qn("w:tblInd"))
        inds[ind.get(qn("w:w")) if ind is not None else "없음"] += 1
        rows = t.findall(qn("w:tr"))
        if len(rows) > 1 and len(list(t.iter(qn("w:tblHeader")))) == len(rows):
            allhead.append(str(i))
        try:
            g = [[c.text for c in r.cells] for r in Table(t, d).rows]
        except Exception:
            continue
        first = [r.find(qn("w:tc")) for r in rows[1:]]
        labs = ["".join(x.text or "" for x in c.iter(qn("w:t"))).strip() for c in first if c is not None]
        jcs = {(j.get(qn("w:val")) if j is not None else "left") for c in first if c is not None
               for j in [c.find(f"{qn('w:p')}/{qn('w:pPr')}/{qn('w:jc')}")]}
        if len(jcs) > 1:
            add("표 첫 열 정렬", f"표 {i}: 정렬이 섞임", "")
        elif len(labs) > 1 and jcs == {"left"} and max(map(len, labs)) - min(map(len, labs)) <= 6 \
                and not any(hang_indent.MARK.match(x + " .") or re.match(r"[①-⑳]", x) for x in labs):
            add("표 첫 열 정렬", f"표 {i}: 글자 수가 비슷하면 가운데가 보기 좋음", " / ".join(labs[:3]))
        if g and all(len(r) == len(g[0]) for r in g):
            for r in g[1:]:
                row = list(zip(g[0], r))
                check_sum(row, f"표 {i}", add) or check_sum(row[1:], f"표 {i} · {r[0]}", add)
            for c in range(1, len(g[0])):
                check_sum([(r[0], r[c]) for r in g[1:]], f"표 {i} · {g[0][c]}", add)
    if allhead:
        add("표 머리글", f"표 {', '.join(allhead)}: 모든 행이 머리글로 지정됨. 쪽 나눔이 어긋날 수 있음", "")
    if len(inds) > 1:
        add("표 왼쪽 위치", ", ".join(f"{k}: {v}개" for k, v in inds.items()), "")


def check_format(d, add):
    fonts = Counter()
    for r in d.element.body.iter(qn("w:rFonts")):
        f = r.get(qn("w:eastAsia")) or r.get(qn("w:ascii"))
        if f:
            fonts[f] += 1
    base = d.styles.element.find(f"{qn('w:docDefaults')}//{qn('w:rFonts')}")
    b = (base.get(qn("w:eastAsia")) or base.get(qn("w:ascii"))) if base is not None else None
    odd = {f: c for f, c in fonts.items() if f != b}
    if odd:
        add("글꼴 섞임", f"기본 {b or '지정 없음'} · " + ", ".join(f"{k} {v}곳" for k, v in odd.items()), "")
    for r in d.element.body.iter(qn("w:r")):
        c, z = r.find(f".//{qn('w:color')}"), r.find(f".//{qn('w:sz')}")
        v = c.get(qn("w:val")) if c is not None else None
        if v and z is not None and re.fullmatch(r"[0-9A-Fa-f]{6}", v) and float(z.get(qn("w:val"))) < 18:
            rgb = [int(v[i:i + 2], 16) for i in (0, 2, 4)]
            if max(rgb) - min(rgb) < 40 and 80 <= sum(rgb) / 3 < 230:
                t = "".join(x.text or "" for x in r.iter(qn("w:t")))
                if t.strip():
                    add("작은 회색 글씨", "", t)
    body = list(d.element.body)
    n = sum(1 for e in body if e.tag == qn("w:p") and not ptext(e).strip()
            and e.find(f".//{qn('w:drawing')}") is None and e.find(f".//{qn('w:sectPr')}") is None
            and not any(x.get(qn("w:type")) == "page" for x in e.iter(qn("w:br"))))
    if n:
        add("빈 문단", f"{n}개. 간격은 문단 설정으로 주는 편이 안전함", "")
    for s in d.inline_shapes:
        try:
            from PIL import Image
            rid = s._inline.graphic.graphicData.pic.blipFill.blip.embed
            w, h = Image.open(io.BytesIO(d.part.related_parts[rid].blob)).size
        except Exception:
            continue
        crop = s._inline.graphic.graphicData.pic.blipFill.find(qn("a:srcRect"))
        if crop is not None and crop.attrib:
            continue
        k = (s.width / s.height) / (w / h)
        if abs(k - 1) > 0.03:
            add("그림 비율", f"원본보다 가로가 {k:.2f}배", s._inline.docPr.get("descr") or "")
    k = hang_indent.work(d, apply=False)
    if k:
        add("둘째 행 맞춤", f"원문자나 기호로 시작하는 {k}줄. hang_indent.py 로 맞출 수 있음", "")
    codes = set()
    for s in d.sections:
        for f in (s.footer, s.header):
            x = f._element
            codes |= set(re.findall(r"\b(PAGE|NUMPAGES|SECTIONPAGES)\b", " ".join(
                [t.text or "" for t in x.iter(qn("w:instrText"))] +
                [t.get(qn("w:instr")) or "" for t in x.iter(qn("w:fldSimple"))])))
    if "PAGE" not in codes:
        add("쪽 번호", "현재 쪽 번호가 없음", "")
    if not codes & {"NUMPAGES", "SECTIONPAGES"}:
        add("쪽 번호", "전체 쪽 수가 없음", "")
    for tag, w in (("w:ins", "변경 내용 추적"), ("w:del", "변경 내용 추적"), ("w:commentReference", "메모")):
        if next(d.element.body.iter(qn(tag)), None) is not None:
            add("작성 중 표시", f"{w}이(가) 남아 있음", "")


def main():
    a = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    a.add_argument("files", nargs="+")
    a.add_argument("--name", action="append", default=[])
    a.add_argument("--same", action="append", default=[])
    o = a.parse_args()
    total, everything = 0, []
    for f in o.files:
        d = docx.Document(f)
        paras = [t for t in (ptext(p).strip() for p in d.element.body.iter(qn("w:p"))) if t]
        everything += paras
        out = []
        def add(k, what, ctx):
            row = (k, what, ctx if len(ctx) <= 60 else ctx[:57] + "...")
            if row not in out:
                out.append(row)
        check_text(paras, o.name, o.same, add)
        check_numbers(d, add)
        check_tables(d, add)
        check_format(d, add)
        print(f"\n{f}: 확인할 것 {len(out)}건")
        for k, w, c in out:
            print(f"  - {k}" + (f": {w}" if w else "") + (f" | {c}" if c else ""))
        total += len(out)
    if len(o.files) > 1 and o.same:
        print("\n문서 전체")
        rows = []
        check_text(["\n".join(everything)], [], o.same, lambda k, w, c: k == "용어 섞임" and rows.append(w))
        print("\n".join(f"  - 용어 섞임: {w}" for w in rows) or "  - 용어 섞임 없음")
    print("\n앞뒤가 다른 내용은 이 도구로 다 찾을 수 없습니다. 문서를 끝까지 읽고 확인하십시오.")
    return 1 if total else 0


if __name__ == "__main__":
    sys.exit(main())

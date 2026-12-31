#!/usr/bin/env python3
"""한글 슬라이드(.pptx) 줄바꿈 · 괄호 · 표 정렬 · 둘째 행 맞춤 점검기.

  python slide_check.py 덱.pptx                      점검만
  python slide_check.py 덱.pptx --fix -o 수정본.pptx  규칙대로 고칠 수 있는 것만 고침
  옵션: --font 글꼴.ttf(.ttc)  --json 결과.json

필요: python-pptx, Pillow. 글자 폭을 글꼴로 재서 어절 단위 줄바꿈을 계산한 '추정'이다.
PowerPoint 화면과 다를 수 있으므로 마지막에는 반드시 눈으로 확인한다.
"""
import argparse, copy, json, re, subprocess, sys
from functools import lru_cache
from pptx import Presentation
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt
from PIL import ImageFont

PAREN = re.compile(r"\([^()\n]*\)")
UNIT = r"(?:MWh|kWh|GWh|MW|kW|kWp|%p|%|원|만|억|건|개|명|대|일|년|개월|시간|분|회|배|쪽|m|km|kg|℃)"
PAREN_RATIO, PAREN_MAX, SLACK = 0.8, 0.9, 1.0
FIRST_COL_GAP = 6      # 첫 열 항목의 글자 수 차이가 이보다 크면 왼쪽 정렬
EMU = 12700


# ---------- 글꼴 ----------
class Fonts:
    def __init__(self, path=None):
        self.path, self.index, self.sub = path, 0, set()
        self.cache = {}

    def _find(self, name):
        if self.path:
            return self.path, 0
        if name in self.cache:
            return self.cache[name]
        try:
            q = (name + ":lang=ko") if name else ":lang=ko"
            out = subprocess.run(["fc-match", "-f", "%{file}|%{index}|%{family}", q],
                                 capture_output=True, text=True).stdout.split("|")
            if name and name.lower() not in out[2].lower():
                self.sub.add(name)
            r = (out[0], int(out[1]) & 0xFFFF)
        except Exception:
            sys.exit("한글 글꼴을 찾지 못했습니다. --font 로 글꼴 파일을 지정하십시오.")
        self.cache[name] = r
        return r

    @lru_cache(None)
    def _font(self, name):
        p, i = self._find(name)
        return ImageFont.truetype(p, 200, index=i)

    @lru_cache(None)
    def width(self, ch, size, bold, name):
        return self._font(name).getlength(ch) * size / 200 * (1.03 if bold else 1)


# ---------- 문단 → 글자 목록 ----------
class Para:
    """글자마다 (문자, 크기pt, 굵게, 글꼴, rPr)을 가진다. 줄바꿈(a:br)은 '\\n'."""

    def __init__(self, p, default_size):
        self.p, self.chars, self.editable = p, [], True
        base = p.font.size.pt if p.font.size else default_size
        for el in p._p:
            if el.tag == qn("a:r"):
                rpr = el.find(qn("a:rPr"))
                sz = int(rpr.get("sz")) / 100 if rpr is not None and rpr.get("sz") else base
                b = rpr is not None and rpr.get("b") == "1"
                f = None
                if rpr is not None:
                    for t in ("a:ea", "a:latin"):
                        e = rpr.find(qn(t))
                        if e is not None and not e.get("typeface", "+").startswith("+"):
                            f = e.get("typeface"); break
                for c in (el.find(qn("a:t")).text or ""):
                    self.chars.append(["\n" if c in "\v\n" else c, sz, b, f, rpr])
            elif el.tag == qn("a:br"):
                self.chars.append(["\n", base, False, None, el.find(qn("a:rPr"))])
            elif el.tag == qn("a:fld"):
                self.editable = False

    @property
    def text(self):
        return "".join(c[0] for c in self.chars)

    def write(self):
        p = self.p._p
        end = p.find(qn("a:endParaRPr"))
        for el in list(p):
            if el.tag in (qn("a:r"), qn("a:br")):
                p.remove(el)
        out, i = [], 0
        while i < len(self.chars):
            ch, sz, b, f, rpr = self.chars[i]
            if ch == "\n":
                el = p.makeelement(qn("a:br"), {})
                if rpr is not None:
                    el.append(copy.deepcopy(rpr))
                i += 1
            else:
                j = i
                while (j < len(self.chars) and self.chars[j][0] != "\n"
                       and self.chars[j][1] == sz and self.chars[j][4] is rpr):
                    j += 1
                el = p.makeelement(qn("a:r"), {})
                r2 = copy.deepcopy(rpr) if rpr is not None else p.makeelement(qn("a:rPr"), {"lang": "ko-KR"})
                r2.set("sz", str(int(round(sz * 100))))
                t = p.makeelement(qn("a:t"), {})
                t.text = "".join(c[0] for c in self.chars[i:j])
                el.append(r2); el.append(t)
                i = j
            out.append(el)
        for el in out:
            end.addprevious(el) if end is not None else p.append(el)


def wrap(chars, width, fonts):
    """어절 단위로 줄을 나눈다. 돌려주는 값: [(시작, 끝, 자동으로 넘어온 줄인가)]"""
    w = lambda c: fonts.width(c[0], c[1], c[2], c[3])
    lines, start, auto = [], 0, False
    x, last_sp = 0.0, None
    i = 0
    while i < len(chars):
        c = chars[i]
        if c[0] == "\n":
            lines.append((start, i, auto)); start, auto, x, last_sp = i + 1, False, 0.0, None
            i += 1; continue
        cw = w(c)
        if c[0] == " ":
            last_sp = i
        elif x + cw > width + SLACK and i > start:
            cut = last_sp + 1 if last_sp is not None else i
            lines.append((start, cut, auto)); start, auto = cut, True
            x, last_sp = 0.0, None
            i = cut; continue
        x += cw
        i += 1
    lines.append((start, len(chars), auto))
    return lines


def linew(chars, fonts):
    s = [c for c in chars]
    while s and s[-1][0] == " ":
        s.pop()
    return sum(fonts.width(c[0], c[1], c[2], c[3]) for c in s)


# ---------- 문단 점검 ----------
def is_note(txt):
    """설명 괄호만 대상으로 한다. (1), (주), (A) 같은 짧은 표식은 뺀다."""
    inner = txt[1:-1].strip()
    return inner == "%" or (len(inner) >= 2 and not re.fullmatch(r"[\d.\-]+", inner))


def groups(P):
    return [m for m in PAREN.finditer(P.text) if is_note(m.group())]


def check_para(P, width, fonts, fix):
    found = []
    add = lambda rule, msg, fixed=False: found.append((rule, msg, fixed))
    if not P.text.strip():
        return found
    changed = False
    note = re.match(r"\s*(?:주\s*\d*\s*\)|출처\s*[:：]|※)", P.text)     # 표 아래 작은 글은 이미 작다

    # 1) 괄호 글자 크기: 문단 전체가 괄호이면 대상이 아니다
    for m in ([] if note else groups(P)):
        a, b = m.span()
        body = [c for k, c in enumerate(P.chars) if not a <= k < b and c[0].strip()]
        if not body:
            continue
        ref = P.chars[a - 1] if a and P.chars[a - 1][0].strip() else body[0]
        near = max((c[1] for c in P.chars[max(0, a - 3):a] if c[0].strip()), default=ref[1])
        if P.chars[a][1] > near * PAREN_MAX:
            ok = fix and P.editable
            if ok:
                for k in range(a, b):
                    P.chars[k][1] = round(near * PAREN_RATIO * 2) / 2
                changed = True
            add("괄호크기", f"{m.group()} 이(가) 본문과 같은 크기 → 약 80%로", ok)

    # 2) 불필요하게 다음 행으로 내린 괄호
    for _ in range(8):
        hit = None
        for m in groups(P):
            a, b = m.span()
            if a and P.chars[a - 1][0] == "\n":
                s = P.text.rfind("\n", 0, a - 1) + 1
                e = P.text.find("\n", b); e = len(P.chars) if e < 0 else e
                sp = [[" "] + P.chars[a][1:]]
                if linew(P.chars[s:a - 1] + sp + P.chars[a:e], fonts) <= width:
                    hit = (a, m.group(), sp[0]); break
        if not hit:
            break
        ok = fix and P.editable
        add("괄호내림", f"{hit[1]} 은(는) 윗행에 들어가는데 다음 행으로 내려감 → 같은 행으로", ok)
        if not ok:
            break
        P.chars[hit[0] - 1] = hit[2]; changed = True

    # 3) 줄 중간에서 갈라진 괄호, 저절로 넘어간 괄호
    for _ in range(8):
        lines, hit = wrap(P.chars, width, fonts), None
        for m in groups(P):
            a, b = m.span()
            la = next(k for k, l in enumerate(lines) if l[0] <= a < l[1])
            lb = next(k for k, l in enumerate(lines) if l[0] <= b - 1 < l[1])
            if la != lb:
                hit = (m, "갈라짐"); break
            if lines[la][2] and lines[la][0] == a:
                hit = (m, "저절로"); break
        if not hit:
            break
        m, kind = hit
        a, b = m.span()
        fits = linew(P.chars[a:b], fonts) <= width and a > 0
        ok = fix and P.editable and fits and P.chars[a - 1][0] != "\n"
        if kind == "갈라짐":
            add("괄호갈라짐", f"{m.group()} 이(가) 두 행에 걸침 → " +
                ("통째로 다음 행에" if fits else "한 행에 안 들어가므로 글을 줄여야 함"), ok)
        elif ok:
            pass            # 위치는 맞다. 직접 줄바꿈으로 고정만 한다
        if not ok:
            break
        br = ["\n"] + P.chars[a][1:]
        if P.chars[a - 1][0] == " ":
            P.chars[a - 1] = br
        else:
            P.chars.insert(a, br)
        changed = True

    # 4) 저절로 꺾인 줄 · 외톨이 · 숫자와 단위
    lines = wrap(P.chars, width, fonts)
    auto = [l for l in lines if l[2]]
    for s, e, au in lines:
        t = P.text[s:e].strip()
        if au:
            prev = P.text[:s].rstrip()
            if len(t.replace(" ", "")) <= 2 and e == len(P.chars):
                add("외톨이", f"마지막 행에 '{t}'만 남음 → 글을 줄여 한 행으로")
            if re.search(r"\d$", prev) and re.match(UNIT, t):
                add("숫자단위", f"'{prev[-6:]}' 와 '{t[:4]}' 가 갈라짐 → 붙이거나 앞에서 행을 나눔")
    if auto and len(lines) <= 3:
        shown = " / ".join(P.text[s:e].strip() for s, e, _ in lines)
        add("저절로꺾임", f"{len(lines)}행으로 저절로 꺾임: {shown} → 글을 줄이거나 말이 되는 곳에서 직접 나눔")
    if changed:
        P.write()
    return found


# ---------- 둘째 행 맞춤 ----------
MARK = re.compile(r"\s*(?:[①-⑳㉠-㉻㈀-㈜]|[※*\-–•·]|\(\d{1,2}\)|\d{1,2}[.)]|[가나다라마바사아자차카타파하][.)]|"
                  r"\d순위|주\s*\d*\s*\)|(?:출처|자료|근거)\s?:)\s+(?=\S)")


def check_hang(P, width, fonts, fix):
    """원문자나 기호로 시작해 다음 행으로 이어지는 문단은 둘째 행을 글자 시작 위치에 맞춘다(내어쓰기)."""
    m = MARK.match(P.text)
    if not m or P.p.alignment in (PP_ALIGN.CENTER, PP_ALIGN.RIGHT):
        return []
    ppr = P.p._p.find(qn("a:pPr"))
    if ppr is not None and (int(ppr.get("indent", 0)) < 0 or any(
            ppr.find(qn(t)) is not None for t in ("a:buChar", "a:buAutoNum", "a:buBlip"))):
        return []                        # 이미 내어쓰기했거나 자동 글머리표
    lines = wrap(P.chars, width, fonts)
    if len(lines) < 2:
        return []
    head = P.text[:m.end()].strip()
    if any(MARK.match(P.text[a:b]) for a, b, _ in lines[1:]):
        return [("둘째행맞춤", f"'{head}' 문단에 항목이 여럿 → 줄바꿈이 아니라 문단으로 나눠야 맞출 수 있음", False)]
    if fix:
        ppr = P.p._p.get_or_add_pPr()
        w = int(sum(fonts.width(c[0], c[1], c[2], c[3]) for c in P.chars[:m.end()]) * EMU)
        ppr.set("marL", str(int(ppr.get("marL", 0)) + w)); ppr.set("indent", str(-w))
    return [("둘째행맞춤", f"'{head}'로 시작한 줄의 둘째 행 → 글자 시작 위치에 맞춤", fix)]


# ---------- 표 ----------
NUM = re.compile(r"[+\-−△▲▽▼]?[\d,]+(?:\.\d+)?(?:\s*" + UNIT + r")?")


def kind(t):
    t = t.strip()
    if t in ("", "-", "–", "—"):
        return "dash"
    if re.fullmatch(r"\d{4}[-.]\d{1,2}([-.]\d{1,2})?\.?|\d{4}년( \d{1,2}월)?( \d{1,2}일)?", t):
        return "date"
    if NUM.fullmatch(t):
        return "num"
    if re.fullmatch(r"[+\-−]?[\d,.]+\s*\S{0,4}\s*\([+\-−]?[\d,.]+\s*%p?\)", t):
        return "mixed"
    return "text"


def check_table(tbl, fix):
    found, rows = [], list(tbl.rows)
    head = 1 if tbl.first_row else 0
    want = {"num": PP_ALIGN.RIGHT, "date": PP_ALIGN.CENTER, "dash": PP_ALIGN.CENTER}
    name = {PP_ALIGN.RIGHT: "오른쪽", PP_ALIGN.CENTER: "가운데", PP_ALIGN.LEFT: "왼쪽"}

    def align(cell, a, label):
        ps = [p for p in cell.text_frame.paragraphs if p.text.strip()]
        if any((p.alignment or PP_ALIGN.LEFT) != a for p in ps):
            if fix:
                for p in ps:
                    p.alignment = a
            found.append(("표정렬", f"{label} '{cell.text.strip()[:18]}' → {name[a]} 정렬", fix))

    # 칸 높이의 가운데에 글을 둔다(머리글 포함, 빈칸도 나중에 채울 수 있어 함께 맞춘다)
    off = [x for r in range(len(rows)) for x in (tbl.cell(r, c) for c in range(len(tbl.columns)))
           if not x.is_spanned and x.vertical_anchor != MSO_ANCHOR.MIDDLE]
    if off:
        if fix:
            for x in off:
                x.vertical_anchor = MSO_ANCHOR.MIDDLE
        found.append(("표높이", f"칸 {len(off)}개의 글이 높이 가운데에 있지 않음 → 세로 가운데 정렬", fix))

    for c in range(len(tbl.columns)):
        col = [(r, tbl.cell(r, c)) for r in range(len(rows)) if not tbl.cell(r, c).is_spanned]
        for r, cell in col[:]:
            if r < head and cell.text.strip():
                align(cell, PP_ALIGN.CENTER, "머리글")
        body = [(r, x) for r, x in col if r >= head]
        kinds = {r: kind(x.text) for r, x in body}
        title = tbl.cell(0, c).text.strip() if head else f"{c + 1}열"
        rank = title in ("순위", "번호", "#", "No", "No.", "연도")
        if c == 0 and not rank and not all(k in ("date", "dash") for k in kinds.values()):
            # 첫 열은 가운데. 글자 수가 많이 다르거나 원문자로 시작하면 열 전체를 왼쪽으로
            labs = [max(x.text.replace("\v", "\n").split("\n"), key=len).strip() for _, x in body if x.text.strip()]
            left = labs and (max(map(len, labs)) - min(map(len, labs)) > FIRST_COL_GAP
                             or any(re.match(r"[①-⑳]", t) or MARK.match(t + " .") for t in labs))
            for r, x in body:
                align(x, PP_ALIGN.LEFT if left else PP_ALIGN.CENTER, "첫 열")
            continue
        for r, x in body:
            k = kinds[r]
            if k == "text" or (c == 0 and not rank and k != "date"):
                continue
            if k == "mixed":
                found.append(("표섞임", f"'{title}' 열의 '{x.text.strip()}' → 값과 비율을 열로 나눔", False))
                continue
            align(x, PP_ALIGN.CENTER if rank else want[k], f"'{title}' 열")
        if not rank and c > 0:
            dec = {len(m.group(1)) if (m := re.search(r"\.(\d+)", x.text)) else 0
                   for r, x in body if kinds[r] == "num"}
            if len(dec) > 1:
                found.append(("소수자리", f"'{title}' 열의 소수 자리가 {sorted(dec)}로 섞임 → 하나로 통일", False))
    return found


def check_note(shape, slide):
    """표 바로 아래(2cm 안)에 설명과 출처가 있는지 본다."""
    bottom = shape.top + sum(r.height for r in shape.table.rows)
    near = [s for s in slide.shapes if s.has_text_frame and s.text_frame.text.strip()
            and bottom - 360000 <= s.top <= bottom + 720000
            and s.left < shape.left + shape.width and s.left + s.width > shape.left]
    txt = "\n".join(s.text_frame.text for s in near)
    out = []
    if not re.search(r"(?:출처|자료)\s*[:：]", txt):
        out.append(("표출처", "표 아래에 출처가 없음 → 작은 글씨로 '출처: 기관, 자료명(시기)'", False))
    if not re.search(r"(?:^|\n)\s*(?:주\s*\d*\s*\)|주\s*\d*\s*[:：.]|\*|※)", txt):
        out.append(("표설명", "표 아래에 설명이 없음 → 산식, 기준, 약어 풀이가 필요하면 '주)'로 적음", False))
    cell = [r.font.size.pt for row in shape.table.rows for c in row.cells for p in c.text_frame.paragraphs for r in p.runs if r.font.size]
    note = [r.font.size.pt for s in near for p in s.text_frame.paragraphs for r in p.runs if r.font.size and re.match(r"\s*(?:주\s*\d*\s*[):：.]|출처|자료|※)", p.text)]
    if cell and note and max(note) >= max(set(cell), key=cell.count):
        out.append(("주석크기", "표 아래 설명이 표 글자보다 작지 않음 → 표 글자의 약 70%", False))
    return out


# ---------- 문서 순회 ----------
def inherited(shape):
    try:
        if shape.is_placeholder:
            idx = shape.placeholder_format.idx
            for ph in shape.part.slide_layout.placeholders:
                if ph.placeholder_format.idx == idx:
                    for e in ph._element.iter(qn("a:defRPr")):
                        if e.get("sz"):
                            return int(e.get("sz")) / 100
            kind_ = "p:titleStyle" if "TITLE" in str(shape.placeholder_format.type) and "SUB" not in str(shape.placeholder_format.type) else "p:bodyStyle"
            st = shape.part.slide_layout.slide_master._element.find(".//" + qn(kind_))
            for e in st.iter(qn("a:defRPr")):
                if e.get("sz"):
                    return int(e.get("sz")) / 100
    except Exception:
        pass
    return None


def frames(shapes, scale=1.0):
    for s in shapes:
        if s.shape_type == 6:
            x = s._element.grpSpPr.find(qn("a:xfrm"))
            k = scale
            if x is not None and x.find(qn("a:chExt")) is not None and int(x.find(qn("a:chExt")).get("cx")):
                k *= int(x.find(qn("a:ext")).get("cx")) / int(x.find(qn("a:chExt")).get("cx"))
            yield from frames(s.shapes, k)
        elif getattr(s, "has_table", False) and s.has_table:
            yield "table", s, None
        elif s.has_text_frame and s.width:
            tf = s.text_frame
            yield "text", s, (s.width * scale - tf.margin_left - tf.margin_right) / EMU


def run(path, fix=False, out=None, font=None):
    prs, fonts, res = Presentation(path), Fonts(font), []
    guess = 0
    for n, slide in enumerate(prs.slides, 1):
        for typ, s, width in frames(slide.shapes):
            if typ == "table":
                t = s.table
                for rule, msg, ok in check_table(t, fix) + check_note(s, slide):
                    res.append(dict(slide=n, shape=s.name, rule=rule, msg=msg, fixed=ok))
                for r in range(len(t.rows)):
                    for c in range(len(t.columns)):
                        cell = t.cell(r, c)
                        if cell.is_spanned:
                            continue
                        span = cell.span_width if cell.is_merge_origin else 1
                        w = (sum(t.columns[c + k].width for k in range(span))
                             - cell.margin_left - cell.margin_right) / EMU
                        for p in cell.text_frame.paragraphs:
                            for rule, msg, ok in check_para(Para(p, 18), w, fonts, fix) + check_hang(Para(p, 18), w, fonts, fix):
                                res.append(dict(slide=n, shape=f"{s.name} {r + 1}행 {c + 1}열", rule=rule, msg=msg, fixed=ok))
            else:
                base = inherited(s)
                if s.text_frame.word_wrap is False:
                    width = 1e9
                for p in s.text_frame.paragraphs:
                    if p.text.strip() and base is None and not p.font.size and any(not r.font.size for r in p.runs):
                        guess += 1
                    for rule, msg, ok in check_para(Para(p, base or 18), width, fonts, fix) + check_hang(Para(p, base or 18), width, fonts, fix):
                        res.append(dict(slide=n, shape=s.name, rule=rule, msg=msg, fixed=ok))
    if fix:
        prs.save(out)
    return res, fonts, guess


def main():
    ap = argparse.ArgumentParser(description="한글 슬라이드 줄바꿈 · 괄호 · 표 정렬 점검")
    ap.add_argument("pptx"); ap.add_argument("--fix", action="store_true")
    ap.add_argument("-o", "--out"); ap.add_argument("--font"); ap.add_argument("--json")
    a = ap.parse_args()
    if a.fix and (not a.out or a.out == a.pptx):
        ap.error("--fix 에는 원본과 다른 -o 파일 이름이 필요합니다. 원본은 덮어쓰지 않습니다.")
    res, fonts, guess = run(a.pptx, a.fix, a.out, a.font)
    left = [r for r in res if not r["fixed"]]
    for r in res:
        print(f"[{'고침' if r['fixed'] else '확인'}] {r['slide']}쪽 · {r['shape']} · {r['rule']}: {r['msg']}")
    print(f"\n찾은 것 {len(res)}건, 고친 것 {len(res) - len(left)}건, 남은 것 {len(left)}건")
    if fonts.sub:
        print("주의: 이 컴퓨터에 없는 글꼴을 다른 글꼴로 대신 쟀습니다:", ", ".join(sorted(fonts.sub)),
              "→ --font 로 실제 글꼴 파일을 지정하면 더 정확합니다.")
    if guess:
        print(f"주의: 글자 크기를 알 수 없어 18pt로 가정한 문단 {guess}개")
    if a.json:
        json.dump(res, open(a.json, "w"), ensure_ascii=False, indent=1)
    sys.exit(1 if left else 0)


if __name__ == "__main__":
    main()

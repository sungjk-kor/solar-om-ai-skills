#!/usr/bin/env python3
"""원문자나 기호로 시작하는 줄의 둘째 행을 글자 시작 위치에 맞춘다 (내어쓰기).

  python hang_indent.py 문서.docx -o 고친문서.docx
  python hang_indent.py 문서.docx --check      고치지 않고 몇 곳인지만 알린다

① ② · ※ * - • (1) 1) 1. 가. 1순위 출처: 로 시작하는 줄이 대상이다. 표 칸 안도 고친다.
한 문단 안에서 줄바꿈(Shift+Enter)으로 나눈 항목은 문단으로 나눈 뒤 맞춘다. 글자는 바꾸지 않는다.
제목, 자동 번호 문단, 가운데·오른쪽 정렬 문단은 그대로 둔다. 필요한 것: python-docx
"""
import argparse, copy, re, sys
import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

MARK = re.compile(r"\s*([①-⑳㉠-㉻㈀-㈜]|[※*\-–•·]|\(\d{1,2}\)|\d{1,2}[.)]|[가나다라마바사아자차카타파하][.)]|\d순위|(?:출처|자료|근거)\s?:)(\s+)(?=\S)")


def txt(nodes):
    out = []
    for n in nodes:
        for t in n.iter(qn("w:t"), qn("w:tab")):
            out.append((t.text or "") if t.tag == qn("w:t") else "\t")
    return "".join(out)


def styles_of(d):
    return {s.get(qn("w:styleId")): s for s in d.styles.element.iter(qn("w:style"))}


def chain(st, sid):
    while sid in st:
        yield st[sid]
        b = st[sid].find(qn("w:basedOn"))
        sid = b.get(qn("w:val")) if b is not None else None


def prop(p, st, name):
    """문단에 적용되는 pPr 속성. 스타일까지 따라간다."""
    pp = p.find(qn("w:pPr"))
    if pp is not None and pp.find(qn(name)) is not None:
        return pp.find(qn(name))
    ps = pp.find(qn("w:pStyle")) if pp is not None else None
    for s in chain(st, ps.get(qn("w:val")) if ps is not None else None):
        e = s.find(f"{qn('w:pPr')}/{qn(name)}")
        if e is not None:
            return e


def size(p, st, d):
    z = [r.find(f"{qn('w:rPr')}/{qn('w:sz')}") for r in p.iter(qn("w:r"))]
    z = [x for x in z if x is not None]
    if not z:
        ps = p.find(f"{qn('w:pPr')}/{qn('w:pStyle')}")
        z = [e for s in chain(st, ps.get(qn("w:val")) if ps is not None else None)
             for e in [s.find(f"{qn('w:rPr')}/{qn('w:sz')}")] if e is not None]
    if not z:
        e = d.styles.element.find(f"{qn('w:docDefaults')}//{qn('w:sz')}")
        z = [e] if e is not None else []
    return float(z[0].get(qn("w:val"))) / 2 if z else 10.0


def width(mark):
    if len(mark) == 1:
        return 0.5 if mark in "*-–•·" else 1.0
    return sum(0.35 if c in "().:" else (1.0 if c > "\u2e80" else 0.6) for c in mark)


def split_lines(p):
    """줄바꿈으로 나뉜 문단의 자식들을 줄마다 묶는다."""
    lines = [[]]
    for ch in p:
        if ch.tag == qn("w:pPr"):
            continue
        if ch.tag != qn("w:r"):
            lines[-1].append(ch)
            continue
        rp = ch.find(qn("w:rPr"))
        def new():
            r = OxmlElement("w:r")
            if rp is not None:
                r.append(copy.deepcopy(rp))
            return r
        cur = new()
        for x in ch:
            if x.tag == qn("w:rPr"):
                continue
            if x.tag == qn("w:br") and x.get(qn("w:type")) in (None, "textWrapping"):
                if len(cur) > (rp is not None):
                    lines[-1].append(cur)
                lines.append([])
                cur = new()
            else:
                cur.append(copy.deepcopy(x))
        if len(cur) > (rp is not None):
            lines[-1].append(cur)
    return lines


def mark_to_tab(line, m):
    """표시 뒤의 빈칸을 탭으로 바꾼다. 앞의 빈칸은 지운다."""
    drop = set(range(m.start(), m.start(1))) | set(range(m.start(2), m.end(2)))
    at, k, done = m.end(1), 0, False
    for n in line:
        for t in list(n.iter(qn("w:t"), qn("w:tab"))):
            if t.tag == qn("w:tab"):
                if k in drop:
                    t.getparent().remove(t)
                k += 1
                continue
            s = t.text or ""
            a = "".join(c for i, c in enumerate(s) if k + i not in drop and k + i < at)
            b = "".join(c for i, c in enumerate(s) if k + i not in drop and k + i >= at)
            if not done and k < at <= k + len(s):
                t.text = a
                tab = OxmlElement("w:tab")
                t.addnext(tab)
                if b:
                    u = OxmlElement("w:t")
                    u.text = b
                    u.set(qn("xml:space"), "preserve")
                    tab.addnext(u)
                done = True
            else:
                t.text = a + b
            t.set(qn("xml:space"), "preserve")
            k += len(s)


ORDER = ("pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs "
         "suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd "
         "snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc").split()


def ppr_child(pp, name):
    e = pp.find(qn("w:" + name))
    if e is None:
        e = OxmlElement("w:" + name)
        before = ORDER[:ORDER.index(name)]
        i = 0
        for j, c in enumerate(pp):
            if c.tag.split("}")[1] in before:
                i = j + 1
        pp.insert(i, e)
    return e


def work(d, apply=True):
    st, n = styles_of(d), 0
    for p in list(d.element.body.iter(qn("w:p"))):
        if next(p.iter(qn("w:drawing"), qn("w:fldChar"), qn("w:ins"), qn("w:del")), None) is not None:
            continue
        num, jc, ol = (prop(p, st, x) for x in ("w:numPr", "w:jc", "w:outlineLvl"))
        if num is not None or ol is not None or (jc is not None and jc.get(qn("w:val")) in ("center", "right", "end")):
            continue
        lines = split_lines(p)
        ms = [MARK.match(txt(x)) for x in lines]
        if not any(ms) or all(m and "\t" in m.group(2) for m in ms):
            continue
        n += sum(1 for m in ms if m)
        if not apply:
            continue
        pt, pp0 = size(p, st, d), p.find(qn("w:pPr"))
        old = prop(p, st, "w:ind")
        base = int((old.get(qn("w:left")) or old.get(qn("w:start")) or 0)) if old is not None else 0
        after = p
        for i, (line, m) in enumerate(zip(lines, ms)):
            q = OxmlElement("w:p")
            pp = copy.deepcopy(pp0) if pp0 is not None else OxmlElement("w:pPr")
            q.append(pp)
            if m:
                mark_to_tab(line, m)
                h = round(pt * 20 * (width(m.group(1)) + 0.4))
                ind = ppr_child(pp, "ind")
                for k in list(ind.attrib):
                    if k.split("}")[1] in ("left", "start", "hanging", "firstLine", "firstLineChars", "leftChars", "hangingChars"):
                        del ind.attrib[k]
                ind.set(qn("w:left"), str(base + h))
                ind.set(qn("w:hanging"), str(h))
            if len(lines) > 1:
                sp = ppr_child(pp, "spacing")
                if i > 0:
                    sp.set(qn("w:before"), "0")
                if i < len(lines) - 1:
                    sp.set(qn("w:after"), "0")
            for x in line:
                q.append(x)
            after.addnext(q)
            after = q
        p.getparent().remove(p)
    return n


def main():
    a = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    a.add_argument("file")
    a.add_argument("-o", "--out")
    a.add_argument("--check", action="store_true")
    o = a.parse_args()
    if not o.check and not o.out:
        a.error("-o 로 저장할 이름을 적으십시오. 원본은 덮어쓰지 않습니다")
    d = docx.Document(o.file)
    n = work(d, not o.check)
    print(f"둘째 행 맞춤이 필요한 항목 {n}개" + ("" if o.check else f" → {o.out}"))
    if not o.check:
        d.save(o.out)


if __name__ == "__main__":
    sys.exit(main())

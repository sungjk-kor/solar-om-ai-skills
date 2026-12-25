#!/usr/bin/env python3
"""표 바로 아래에 작은 글씨로 설명과 출처를 단다. 이미 있으면 바꾼다.

  python table_note.py 덱.pptx -o 새파일.pptx --slide 2 --note "손실률 = 손실량 ÷ 발전량" --source "가상 자료(2030년 상반기)"
  --note 는 여러 번 쓸 수 있다(주1, 주2 …). 표가 여러 개면 --table 2 처럼 위에서부터 센 번호를 준다.
"""
import argparse, sys
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Cm, Pt

NAME = "표주석"


def body_size(tbl):
    s = [r.font.size.pt for row in tbl.rows for c in row.cells for p in c.text_frame.paragraphs for r in p.runs if r.font.size]
    return max(set(s), key=s.count) if s else 14


def note_size(size):
    return max(9, min(12, round(size * 0.7)))          # 표 글자의 약 70%, 9 ~ 12pt


def main():
    ap = argparse.ArgumentParser(description="표 아래 설명 · 출처 달기")
    ap.add_argument("pptx"); ap.add_argument("-o", "--out", required=True)
    ap.add_argument("--slide", type=int, required=True); ap.add_argument("--table", type=int, default=1)
    ap.add_argument("--note", action="append", default=[]); ap.add_argument("--source")
    a = ap.parse_args()
    if a.out == a.pptx:
        ap.error("원본은 덮어쓰지 않습니다. 다른 파일 이름을 주십시오.")
    if not a.note and not a.source:
        ap.error("--note 나 --source 가 필요합니다.")
    prs = Presentation(a.pptx); sl = prs.slides[a.slide - 1]
    tabs = sorted((s for s in sl.shapes if getattr(s, "has_table", False) and s.has_table), key=lambda s: (s.top, s.left))
    if len(tabs) < a.table:
        sys.exit(f"{a.slide}쪽에 표가 {len(tabs)}개뿐입니다.")
    t = tabs[a.table - 1]
    name = f"{NAME} {a.table}"
    for s in list(sl.shapes):
        if s.name == name:
            s._element.getparent().remove(s._element)
    many = len(a.note) > 1
    lines = [(f"주{i}) " if many else "주) ") + n for i, n in enumerate(a.note, 1)] + ([f"출처: {a.source}"] if a.source else [])
    size = note_size(body_size(t.table))
    bottom = t.top + sum(r.height for r in t.table.rows)
    h = int(Pt(size * 1.35) * len(lines) + Cm(0.1))
    b = sl.shapes.add_textbox(t.left, bottom + Cm(0.15), t.width, h)
    b.name, tf = name, b.text_frame
    tf.word_wrap, tf.vertical_anchor = True, MSO_ANCHOR.TOP
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        r = p.add_run(); r.text = line
        r.font.size, r.font.color.rgb = Pt(size), RGBColor(0x59, 0x63, 0x6E)
    if b.top + h > prs.slide_height:
        print("주의: 주석이 슬라이드 아래로 넘칩니다. 표 높이를 줄이십시오.")
    hit = [s.name for s in sl.shapes if s.name != name and s is not t and s.has_text_frame and s.text_frame.text.strip()
           and s.top < b.top + h and s.top + s.height > b.top and s.left < b.left + b.width and s.left + s.width > b.left]
    if hit:
        print("주의: 주석 자리에 다른 글이 있습니다:", ", ".join(hit))
    prs.save(a.out)
    print(f"{a.slide}쪽 표 {a.table} 아래에 {len(lines)}줄을 {size}pt로 달았습니다.")


if __name__ == "__main__":
    main()

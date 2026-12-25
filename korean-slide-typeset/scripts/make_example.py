#!/usr/bin/env python3
"""규칙을 일부러 어긴 예제 덱을 만든다. 모든 이름과 숫자는 가상이다.  python make_example.py 예제.pptx"""
import sys
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Cm, Pt

NAVY, GRAY, SOFT = RGBColor(31, 58, 82), RGBColor(90, 100, 110), RGBColor(238, 242, 246)
prs = Presentation(); prs.slide_width, prs.slide_height = Cm(33.87), Cm(19.05)


def text(sl, x, y, w, h, t, size, bold=False, color=NAVY, fill=None):
    b = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(x), Cm(y), Cm(w), Cm(h)) if fill else sl.shapes.add_textbox(Cm(x), Cm(y), Cm(w), Cm(h))
    if fill:
        b.fill.solid(); b.fill.fore_color.rgb = fill; b.line.fill.background(); b.shadow.inherit = False
    b.text_frame.word_wrap = True
    p = b.text_frame.paragraphs[0]; p.text = t
    for r in p.runs:
        r.font.size, r.font.bold, r.font.color.rgb = Pt(size), bold, color
    if fill:
        p.alignment = 1
    return b


s = prs.slides.add_slide(prs.slide_layouts[6])
text(s, 1.8, 1.2, 30, 1.8, "점검 서비스 도입 효과\v(추정)", 30, True)
text(s, 1.8, 4.2, 9.3, 4.6, "연간 점검 비용 절감액 (인건비와 이동 비용 포함)", 20, True, fill=SOFT)
text(s, 12.2, 4.2, 9.3, 4.6, "고장 발견까지 걸리는 시간이 줄어듦", 20, True, fill=SOFT)
text(s, 22.6, 4.2, 9.3, 4.6, "월간 보고서 자동 작성 (가상 자료)", 20, True, fill=SOFT)
text(s, 1.8, 17.2, 30, 1.2, "모든 이름과 숫자는 설명을 위한 가상 자료임", 12, color=GRAY)

s = prs.slides.add_slide(prs.slide_layouts[6])
text(s, 1.8, 1.2, 30, 1.8, "설비별 점검 결과 (2030년 상반기)", 30, True)
data = [["설비", "점검일", "발전량 (MWh)", "손실률 (%)", "손실량"],
        ["가상 1호", "2030-03-04", "1,204.5", "1.2", "14.5 (1.2%)"],
        ["가상 2호", "2030-03-11", "980", "0.85", "8.3 (0.9%)"],
        ["가상 3호", "2030-04-02", "15,310.25", "2", "306.2 (2.0%)"],
        ["가상 4호", "—", "—", "—", "—"]]
t = s.shapes.add_table(5, 5, Cm(1.8), Cm(4.2), Cm(30), Cm(9)).table
for r, row in enumerate(data):
    for c, v in enumerate(row):
        t.cell(r, c).text = v
        for q in t.cell(r, c).text_frame.paragraphs[0].runs:
            q.font.size = Pt(16)
prs.save(sys.argv[1] if len(sys.argv) > 1 else "example.pptx")

#!/usr/bin/env python3
"""대외 문서 어투 점검기. 고치지 않고 찾아서 알리기만 한다.

  python tone_check.py 문서.md --mode vendor|customer
  .md .txt 는 그대로, .docx .pptx 는 python-docx · python-pptx 가 있으면 읽는다.
"""
import argparse, re, sys

PAST = "[" + "".join(chr(c) for c in range(0xAC00, 0xD7A4) if (c - 0xAC00) % 28 == 20) + "]"   # 받침 ㅆ (했 · 졌 · 췄 …)
_S = range(0xAC00, 0xD7A4)
OPEN = "[" + "".join(chr(c) for c in _S if (c - 0xAC00) % 28 in (0, 4)) + "]"      # 받침이 없거나 ㄴ
CLOSED = "[" + "".join(chr(c) for c in _S if (c - 0xAC00) % 28 not in (0, 4)) + "]"
ALL, V, C, P = "vcp", "v", "c", "p"
# (모드, 이름, 패턴, 안내)
RULES = [
    ("vc", "해주세요", r"(?:해|하여|[가-힣])\s?주세요|주시면 돼요", "→ '~해 주십시오', '~를 부탁드립니다'"),
    ("vc", "명령형", r"(?!안녕하세요)[가-힣]+(?<!주)세요(?=[.!?\s]|$)", "→ '~해 주십시오'"),
    (ALL, "해요체", r"[가-힣](?:어요|아요|해요|예요|이에요|네요|군요|죠|거든요|나요)(?=[.!?\s]|$)", "→ 경어체 또는 개조식"),
    (V, "지시", r"(?:작업|업무)?\s?지시(?!선|약|계|자|등|문)(?:서|사항)?", "→ '요청' (계약서에 정한 이름이면 그대로)"),
    (V, "탓하는말", r"왜 아직|아직도|도대체|그쪽|당연히", "→ 사실과 필요한 것만"),
    (V, "모호한기한", r"빨리|조속히|최대한 빨리|가능한 한 빨리|ASAP", "→ 날짜를 적음"),
    (C + V, "평서형", r"[가-힣]*(?:" + PAST + r"|이|있|없|된|한|는|않|크|많|같)다\.(?=\s|$|\*|\))", "→ '~입니다 · ~습니다' (표 · 목록은 '~함 · ~임')"),
    (C, "약한말투", r"(?:라고|다고) (?:봅니다|생각합니다)|것 같습니다|듯합니다", "→ 근거가 있으면 단정, 없으면 '추정'이라고 밝힘"),
    (C + P, "확인중", r"확인 중(?:입니다|임)?", "→ 모르는 이유, 확인 방법, 알릴 시점"),
    (P, "경어체", r"[가-힣]+(?:습니다|입니다|합니다|됩니다)\.", "→ '~함 · ~임 · ~확인됨 · ~권고함'"),
    (C + P, "화살표", r"→|⇒|->", "→ 완결된 문장으로"),
    (ALL, "율과률", CLOSED + r"율(?=[이은을의과로에 ,.()%:]|$)|(?:[가-힣]" + OPEN + "|비)률", "→ 받침이 없거나 ㄴ이면 '율'(비율, 환율), 그 밖에는 '률'(손실률, 확률)"),
    (ALL, "민감정보", r"/Users/\S+|[A-Z]:\\\S+|(?i:password|비밀번호)\s*[:=]\s*\S+|(?:AKIA|sk-|ghp_)[A-Za-z0-9_\-]{8,}", "→ 보내기 전에 지움"),
]
HEAD = re.compile(r"^#{1,6}\s+(.*)")


def read(path):
    low = path.lower()
    if low.endswith(".docx"):
        import docx
        d = docx.Document(path)
        L = [p.text for p in d.paragraphs]
        return L + [c.text for t in d.tables for r in t.rows for c in r.cells]
    if low.endswith(".pptx"):
        from pptx import Presentation
        L = []
        for s in Presentation(path).slides:
            for h in s.shapes:
                if h.has_text_frame:
                    L += [p.text for p in h.text_frame.paragraphs]
                elif getattr(h, "has_table", False) and h.has_table:
                    L += [c.text for r in h.table.rows for c in r.cells]
        return L
    return open(path, encoding="utf-8").read().splitlines()


def check(lines, mode):
    m, out, code = mode[0], [], False
    for n, raw in enumerate(lines, 1):
        if raw.strip().startswith("```"):
            code = not code
            continue
        if code or raw.lstrip().startswith(">"):       # 코드와 인용문은 뺀다
            continue
        line = re.sub(r"`[^`]*`|「[^」]*」|\"[^\"]*\"|“[^”]*”", lambda x: " " * len(x.group()), raw)
        for modes, name, pat, tip in RULES:
            src = raw if name == "민감정보" else line
            if m in modes:
                for x in re.finditer(pat, src):
                    hit = "(값 숨김)" if name == "민감정보" else x.group().strip()
                    out.append((n, name, hit, tip))
        h = HEAD.match(line)
        if h and m == "p" and re.search(r"\?$|[가-힣](?:나|까|가)$", h.group(1).strip()) and re.search(r"어떻게|왜|무엇|얼마|\?", h.group(1)):
            out.append((n, "질문형제목", h.group(1).strip(), "→ 명사형 제목"))
    return out


def main():
    ap = argparse.ArgumentParser(description="대외 문서 어투 점검")
    ap.add_argument("file"); ap.add_argument("--mode", required=True, choices=["vendor", "customer"])
    a = ap.parse_args()
    res = check(read(a.file), a.mode)
    for n, name, hit, tip in res:
        print(f"{n}번째 줄 · {name}: '{hit}' {tip}")
    print(f"\n{len(res)}건. 문맥을 보고 고칠지 정하십시오. 찾지 못했다고 어투가 맞다는 뜻은 아닙니다.")
    sys.exit(1 if res else 0)


if __name__ == "__main__":
    main()

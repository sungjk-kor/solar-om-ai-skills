# CAD 파일 다루기

## DXF

`ezdxf`로 글자를 뽑는다. 태양광 도면은 인버터와 접속반을 블록으로 그리고 번호를 블록 속성에 넣는 일이 많으므로, **블록 속성까지** 읽어야 한다.

```python
import ezdxf
doc = ezdxf.readfile("drawing.dxf")
rows = []
for layout in doc.layouts:                       # 모형 공간과 배치 공간을 모두 본다
    for e in layout:
        kind = e.dxftype()
        if kind == "TEXT":
            rows.append((e.dxf.layer, e.dxf.text, e.dxf.insert))
        elif kind == "MTEXT":
            rows.append((e.dxf.layer, e.plain_text(), e.dxf.insert))
        elif kind == "INSERT":
            for a in e.attribs:                  # 블록에 적힌 번호와 사양
                rows.append((e.dxf.layer, f"{e.dxf.name}.{a.dxf.tag}={a.dxf.text}", e.dxf.insert))
for r in rows:
    print(r)
```

- 블록 이름별 개수를 세면 인버터와 접속반 수를 확인할 수 있다. 범례에 그려진 것이 섞이므로 그만큼 뺀다.
- 글자만 보고 연결을 정하지 않는다. 그림으로도 확인한다.
- 한글이 깨지면 글꼴이나 문자 코드 문제다. PDF를 함께 요청한다.

## DWG

`ezdxf`로 바로 읽을 수 없다. 아래 가운데 하나를 고른다.

1. 사용자에게 DXF나 PDF로 저장해 달라고 부탁한다. CAD 프로그램의 '다른 이름으로 저장'에서 된다.
2. 사용자의 컴퓨터에 ODA File Converter가 있으면 그것으로 DXF로 바꾼다.

## 읽기 어려울 때

| 상황 | 할 일 |
|---|---|
| 글자가 뽑히지 않음 | 글자가 선으로 바뀐 도면이다. 그림으로 바꿔서 읽는다 |
| 한 장이 너무 큼 | 구역을 나눠 확대해서 본다. 어느 구역을 봤는지 적는다 |
| 암호가 걸림 | 풀려고 하지 않는다. 사용자에게 요청한다 |

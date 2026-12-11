# 한비즈 사전 질문지 만들기 — 문항 json → Word(docx)
#   틀 = 틀_대표최종본.docx (11/23 대표가 직접 고친 호경 그로스 질문지 · 표 모양·글꼴·체크박스 그대로 씀)
#   실행: python -I 질문지_만들기.py <문항.json> <출력.docx>
#   PDF 가 필요하면 Word 로 열어 PDF 저장 (또는 같은 폴더 pdf로.ps1)
#
# 문항 json 모양 (examples/ 폴더 참고)
# {
#   "제목": "법무법인 호경 유튜브 사전 질문지",
#   "안내": ["대표님 안녕하세요!", "", ...],          ← 빈 글자 = 빈 줄. 없으면 안내 생략
#   "구역들": [
#     {"구역": "A. ...", "질문": [
#        {"번호": "Q1",
#         "묻기": ["굵은 글 한 줄", ...],               ← 질문 본문(굵게)
#         "설명": ["보통 글", ...],                     ← 왜 묻는지·어떻게 적는지(사람 말투)
#         "예시": ["예시: ..."],                         ← 필요한 곳만. 답 모양만 보여 주고 내용은 쓰지 않는다
#         "고르기": {"이름": "고르기", "줄": ["☐ 보기", "그냥 글"]},   ← ☐ 로 시작하면 체크박스
#         "가능불가": {"이름": "다른 곳", "줄": ["다른 곳 무기 (출처)"]},  ← 줄마다 가능/불가 체크박스 두 개
#         "조사결과": ["..."],
#         "답칸": "답변"}                                ← 답 칸 이름(기본 답변)
#     ]}
#   ],
#   "맺음": true                                         ← 끝에 자료 메일 안내(cs@hanbizmk.com) 붙이기
# }
import sys, copy, json, os
import docx
from docx.oxml.ns import qn

sys.stdout.reconfigure(encoding='utf-8')
여기 = os.path.dirname(os.path.abspath(__file__))
틀 = os.path.join(여기, '틀_대표최종본.docx')
문항파일, 출력 = sys.argv[1], sys.argv[2]
if os.path.abspath(출력) == os.path.abspath(틀):
    raise SystemExit('틀 파일에 덮어쓰지 않습니다')
문항 = json.load(open(문항파일, encoding='utf-8'))

d = docx.Document(틀)
몸 = d.element.body
조각 = [c for c in 몸.iterchildren() if c.tag in (qn('w:p'), qn('w:tbl'))]
글 = lambda e: ''.join(t.text or '' for t in e.iter(qn('w:t')))
줄 = lambda t: t.findall(qn('w:tr'))
칸 = lambda r: r.findall(qn('w:tc'))
# 틀 위치 확인 (틀이 바뀌면 여기서 멈춤)
assert 글(조각[1]) == '작성 안내', 글(조각[1])
assert 글(조각[26]).startswith('Q1') and 글(조각[28]).startswith('Q2') and 글(조각[40]).startswith('Q8')
assert 글(조각[46]) == 'cs@hanbizmk.com'

표1, 표2, 표8 = 조각[26], 조각[28], 조각[40]
본 = dict(
    제목=조각[0], 안내제목=조각[1], 안내줄=조각[2], 구역=조각[25], 빈줄=조각[27],
    표=표1, 질문줄=줄(표1)[0], 예시줄=줄(표1)[1], 조사줄=줄(표1)[2], 답줄=줄(표1)[3],
    가능불가줄=줄(표2)[1])
본 = {k: copy.deepcopy(v) for k, v in 본.items()}
맺음 = [copy.deepcopy(x) for x in 조각[44:48]]
가능불가p = next(p for p in 줄(표2)[1].iter(qn('w:p')) if p.find(qn('w:sdt')) is not None)
문단본 = dict(
    굵게=copy.deepcopy(칸(줄(표1)[0])[1].findall(qn('w:p'))[0]),
    설명=copy.deepcopy(칸(줄(표8)[0])[1].findall(qn('w:p'))[0]),
    예시=copy.deepcopy(칸(줄(표1)[1])[1].findall(qn('w:p'))[0]),
    가능불가=copy.deepcopy(가능불가p))
# 체크박스 하나짜리 = 가능/불가 문단에서 앞의 [체크박스+가능] 을 뺀 것
하나 = copy.deepcopy(가능불가p)
아이들 = [c for c in 하나.iterchildren() if c.tag in (qn('w:sdt'), qn('w:r'))]
하나.remove(아이들[0]); 하나.remove(아이들[1])
문단본['체크'] = 하나

for c in 조각: 몸.remove(c)
끝 = 몸.find(qn('w:sectPr'))


def 검정(p):  # 회색 글씨 금지
    for c in p.iter(qn('w:color')):
        c.set(qn('w:val'), '000000')


def 글넣기(p, 내용):
    rs = p.findall(qn('w:r'))  # 체크박스(sdt) 안 글자는 건드리지 않고, 마지막 글자 런에 넣는다
    if not rs:
        raise SystemExit('글자 런 없음')
    if p.find(qn('w:sdt')) is not None:
        keep = rs[-1]
    else:
        keep = next((r for r in rs if r.find(qn('w:t')) is not None), rs[0])
        for r in rs:
            if r is not keep:
                p.remove(r)
    for x in list(keep):  # 줄바꿈·탭 같은 것 빼고 글자만
        if x.tag in (qn('w:br'), qn('w:tab')):
            keep.remove(x)
    ts = keep.findall(qn('w:t'))
    for t in ts[1:]: keep.remove(t)
    if not ts:
        from docx.oxml import OxmlElement
        ts = [OxmlElement('w:t')]; keep.append(ts[0])
    ts[0].text = 내용
    ts[0].set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    검정(p)
    return p


def 칸채우기(tc, 문단들):
    for p in tc.findall(qn('w:p')): tc.remove(p)
    if not 문단들:
        문단들 = [('설명', '')]
    for 종류, 내용 in 문단들:
        if 종류 == '체크':
            내용 = ' ' + 내용
        elif 종류 == '가능불가':
            내용 = ' 불가   ' + 내용
        tc.append(글넣기(copy.deepcopy(문단본[종류]), 내용))


def 넣기(e):
    끝.addprevious(e); return e


def 문단(종류, 내용):
    p = copy.deepcopy(본[종류]); 글넣기(p, 내용); return 넣기(p)


def 고르기문단(줄들):
    out = []
    for x in 줄들:
        if x.startswith('☐'):
            out.append(('체크', x[1:].strip()))
        else:
            out.append(('예시', x))
    return out


def 질문(q):
    t = copy.deepcopy(본['표'])
    for r in 줄(t): t.remove(r)
    def 덧줄(본줄, 이름, 문단들):
        r = copy.deepcopy(본[본줄])
        글넣기(칸(r)[0].findall(qn('w:p'))[0], 이름)
        칸채우기(칸(r)[1], 문단들)
        t.append(r)
    덧줄('질문줄', q['번호'], [('굵게', x) for x in q.get('묻기', [])] + [('설명', x) for x in q.get('설명', [])])
    if q.get('예시'): 덧줄('예시줄', '예시', [('예시', x) for x in q['예시']])
    if q.get('고르기'): 덧줄('예시줄', q['고르기'].get('이름', '고르기'), 고르기문단(q['고르기']['줄']))
    if q.get('고르기2'): 덧줄('예시줄', q['고르기2'].get('이름', '고르기'), 고르기문단(q['고르기2']['줄']))
    if q.get('가능불가'): 덧줄('가능불가줄', q['가능불가'].get('이름', '다른 곳'), [('가능불가', x) for x in q['가능불가']['줄']])
    if q.get('조사결과'): 덧줄('조사줄', '조사결과', [('예시', x) for x in q['조사결과']])
    덧줄('답줄', q.get('답칸', '답변'), [('설명', '')])
    넣기(t); 넣기(copy.deepcopy(본['빈줄']))


문단('제목', 문항['제목'])
if 문항.get('안내'):
    문단('안내제목', '작성 안내')
    for x in 문항['안내']:
        문단('안내줄', x)
for 구역 in 문항['구역들']:
    문단('구역', 구역['구역'])
    for q in 구역['질문']:
        질문(q)
if 문항.get('맺음', True):
    for x in 맺음: 넣기(x)

# ── 디자인 (12/11 대표 "모서리랑 디자인 신경") ──────────────────────────
#   Word 표는 둥근 모서리가 안 됨(둥근 도형에 넣으면 답 칸이 안 늘어나고 한글에서 깨짐)
#   → 카드처럼: 머리 줄 남색 · 선 연하게 · 여백 넉넉 · 이름 칸 옅은 바탕 · 작성 안내는 상자
from docx.oxml import OxmlElement
남색, 연남색, 이름칸, 선, 바깥선 = '1F3864', 'EAF0F8', 'F6F7F9', 'DCE1E8', 'C9D1DC'


def 새(tag, **a):
    e = OxmlElement(tag)
    for k, v in a.items(): e.set(qn('w:' + k), v)
    return e


# Word 는 속성 순서가 틀리면 "읽을 수 없는 내용" 경고를 낸다 → 표준 순서대로 넣는다
순서 = {
    'tcPr': 'tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark'.split(),
    'tblPr': 'tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook'.split(),
    'pPr': 'pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange'.split(),
    'rPr': 'rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath'.split(),
}


def 바꿔넣기(부모, tag, 새것, 앞에=None):
    옛 = 부모.find(qn(tag))
    if 옛 is not None: 부모.remove(옛)
    목록 = 순서[부모.tag.split('}')[1]]
    내자리 = 목록.index(tag.split(':')[1])
    for c in 부모.iterchildren():
        이름 = c.tag.split('}')[1]
        if 이름 in 목록 and 목록.index(이름) > 내자리:
            c.addprevious(새것); return
    부모.append(새것)


def 칸꾸미기(tc, 바탕, 위=None, 아래=None, 왼=None, 오른=None):
    pr = tc.find(qn('w:tcPr'))
    b = 새('w:tcBorders')
    for 쪽, 색 in (('top', 위), ('left', 왼), ('bottom', 아래), ('right', 오른)):
        b.append(새('w:' + 쪽, val='single', sz='4', space='0', color=색 or 선))
    바꿔넣기(pr, 'w:tcBorders', b, 앞에='w:tcMar')
    바꿔넣기(pr, 'w:shd', 새('w:shd', val='clear', color='auto', fill=바탕), 앞에='w:tcMar')
    m = 새('w:tcMar')
    for 쪽, w in (('top', '110'), ('left', '170'), ('bottom', '110'), ('right', '170')):
        m.append(새('w:' + 쪽, w=w, type='dxa'))
    바꿔넣기(pr, 'w:tcMar', m)


def 글색(tc, 색):
    for c in tc.iter(qn('w:color')): c.set(qn('w:val'), 색)
    for r in tc.iter(qn('w:r')):
        rp = r.find(qn('w:rPr'))
        if rp is None:
            rp = OxmlElement('w:rPr'); r.insert(0, rp)
        바꿔넣기(rp, 'w:color', 새('w:color', val=색))


답칸이름 = ('답변', '더 하고 싶은 말씀')
for t in 몸.iter(qn('w:tbl')):
    tp = t.find(qn('w:tblPr'))
    tb = 새('w:tblBorders')
    for 쪽 in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        tb.append(새('w:' + 쪽, val='single', sz='4', space='0', color=바깥선 if 쪽 in ('top', 'left', 'bottom', 'right') else 선))
    바꿔넣기(tp, 'w:tblBorders', tb, 앞에='w:tblCellMar')
    줄들 = 줄(t)
    for i, tr in enumerate(줄들):
        a, b2 = 칸(tr)[0], 칸(tr)[1]
        위 = 바깥선 if i == 0 else None
        아래 = 바깥선 if i == len(줄들) - 1 else None
        if i == 0:
            칸꾸미기(a, 남색, 위=남색, 아래=남색, 왼=남색, 오른=남색); 글색(a, 'FFFFFF')
            칸꾸미기(b2, 연남색, 위=바깥선, 아래=선, 오른=바깥선)
        else:
            칸꾸미기(a, 이름칸, 아래=아래, 왼=바깥선)
            칸꾸미기(b2, 'FFFFFF', 아래=아래, 오른=바깥선)
            for r in a.iter(qn('w:r')):  # 이름 칸 글자 굵게
                rp = r.find(qn('w:rPr'))
                if rp is None:
                    rp = OxmlElement('w:rPr'); r.insert(0, rp)
                if rp.find(qn('w:b')) is None: 바꿔넣기(rp, 'w:b', OxmlElement('w:b'))
            글색(a, 남색)

# 작성 안내 = 옅은 상자 하나(줄마다 같은 테두리 → Word 가 한 상자로 합침)
안에 = False
for p in list(몸.iterchildren()):
    if p.tag != qn('w:p'):
        안에 = False; continue
    t = 글(p)
    if t == '작성 안내':
        안에 = True
        for c in p.iter(qn('w:color')): c.set(qn('w:val'), 남색)
        continue
    if 안에:
        if p.find(qn('w:pPr')) is not None and p.find(qn('w:pPr')).find(qn('w:pBdr')) is not None and t.startswith(('A.', 'B.', 'C.')):
            안에 = False; continue
        pr = p.find(qn('w:pPr'))
        if pr is None:
            pr = OxmlElement('w:pPr'); p.insert(0, pr)
        if pr.find(qn('w:pBdr')) is not None:  # 구역 제목에 닿으면 끝
            안에 = False; continue
        bd = 새('w:pBdr')
        for 쪽 in ('top', 'left', 'bottom', 'right'):
            bd.append(새('w:' + 쪽, val='single', sz='4', space='8', color=바깥선))
        바꿔넣기(pr, 'w:pBdr', bd)
        바꿔넣기(pr, 'w:shd', 새('w:shd', val='clear', color='auto', fill='F7F9FC'))
        바꿔넣기(pr, 'w:ind', 새('w:ind', left='170', right='170'))

# 제목 남색·크게
for c in list(몸.iterchildren())[:1]:
    for r in c.iter(qn('w:r')):
        rp = r.find(qn('w:rPr'))
        if rp is None:
            rp = OxmlElement('w:rPr'); r.insert(0, rp)
        바꿔넣기(rp, 'w:color', 새('w:color', val=남색))

for i, e in enumerate(몸.iter(qn('w:sdtPr'))):  # 체크박스 번호 겹치지 않게
    idel = e.find(qn('w:id'))
    if idel is not None: idel.set(qn('w:val'), str(91000 + i))

# 꺾쇠(« ») 금지 검사
전체 = 글(몸)
if '«' in 전체 or '»' in 전체:
    raise SystemExit('꺾쇠 « » 가 들어 있습니다 — 문항 json 에서 빼 주세요')
d.save(출력)
print('저장', 출력, '| 질문', sum(len(g['질문']) for g in 문항['구역들']), '개 | 체크박스', 전체.count('☐') if False else len(list(몸.iter(qn('w:sdt')))), '개')

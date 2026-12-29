# 시험 기록(restore_usb_run_*.csv 와 .json)을 모아 엑셀 파일 하나로 만든다. 기존 엑셀은 덮어쓰지 않는다.
#   .venv\Scripts\python make_excel.py            실제 시험 기록으로 만들기
#   옵션: --mode simulate (가짜 모터 기록), --dir 폴더, --out 파일
import argparse, csv, glob, json, math, os, re, time
from openpyxl import Workbook
from openpyxl.chart import ScatterChart, Reference, Series
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

here = os.path.dirname(os.path.abspath(__file__))
ap = argparse.ArgumentParser()
ap.add_argument('--mode', default='run'); ap.add_argument('--dir', default=here); ap.add_argument('--out')
a = ap.parse_args()

FONT = 'Malgun Gothic'
HEAD = PatternFill('solid', fgColor='1F3864'); INPUT = PatternFill('solid', fgColor='FFF2CC'); STAT = PatternFill('solid', fgColor='E7ECF4')
thin = Side(style='thin', color='BFBFBF'); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
def put(ws, ref, v, bold=False, color='000000', fill=None, fmt=None, box=False, wrap=False, align=None, size=10):
    c = ws[ref]; c.value = v; c.font = Font(name=FONT, bold=bold, color=color, size=size)
    if fill: c.fill = fill
    if fmt: c.number_format = fmt
    if box: c.border = BOX
    c.alignment = Alignment(wrap_text=wrap, vertical='center', horizontal=align)
    return c
def num(x): return x if isinstance(x, (int, float)) and math.isfinite(x) else None

runs = []
for p in sorted(glob.glob(os.path.join(a.dir, f'restore_usb_{a.mode}_*.csv'))):
    with open(p, encoding='ascii') as f:
        rows = [[float(x) for x in r] for r in list(csv.reader(f))[1:]]
    j = p[:-4] + '.json'
    with open(j, encoding='utf-8-sig') as f: info = json.load(f)
    runs.append((os.path.basename(p), rows, info))

wb = Workbook(); s = wb.active; s.title = '결과 요약'
sim = a.mode != 'run'
put(s, 'A1', '액추에이터 90도 외란 복원 시험 결과' + (' (가짜 모터, 실제 측정 아님)' if sim else ''), bold=True, size=14, color='C00000' if sim else '000000')
put(s, 'A2', '노란 칸만 직접 적으세요. 나머지는 시험 기록에서 자동으로 채워집니다.' if runs else
    '아직 시험 전이라 비어 있습니다. 시험이 끝나면 측정값이 채워진 새 엑셀 파일이 만들어집니다.', color='595959')
heads = ['번호', '시험 시각', '시험 시트', '목표 각도 (도)', '최대 이탈 각도 (도)', '복원 시간 (초)', '정착 시간 (초)', '오버슈트 (도)', '정상상태 오차 (도)', '최대 전류 (A)', '판정', '메모']
for i, h in enumerate(heads): put(s, f'{chr(65+i)}4', h, True, 'FFFFFF', HEAD, box=True, wrap=True, align='center')
s.row_dimensions[4].height = 34
events = []
for n, (name, rows, info) in enumerate(runs, 1):
    d = re.search(r'_(\d{8})_(\d{6})', name); when = f'{d[1][:4]}-{d[1][4:6]}-{d[1][6:]} {d[2][:2]}:{d[2][2:4]}:{d[2][4:]}'
    ev = info.get('Events') or []
    for e in ev if ev else [None]: events.append((when, f'시험{n}', info, e))
first = 5; last = first + max(len(events), 5) - 1
for k in range(last - first + 1):
    r = first + k
    vals = [k + 1] + [None] * 11
    if k < len(events):
        when, sh, info, e = events[k]
        vals[1:4] = [when, sh, info['TargetDeg']]
        cut = '' if info['Reason'] in ('시간 완료', '사용자 정지') else f"중단: {info['Reason']}"
        if e is None: vals[10] = cut or '5도 이상 밀린 적 없음'
        elif not e['Settled']: vals[4] = num(e['MaxDevDeg']); vals[10] = cut or '안정되지 않음'
        else:
            vals[4:10] = [num(e[q]) for q in ('MaxDevDeg', 'RecoverySec', 'SettlingSec', 'OvershootDeg', 'SteadyErrorDeg', 'MaxCurrentA')]
            vals[10] = '복원됨' if num(e['RecoverySec']) is not None else '목표까지 못 돌아옴'
    fm = ['0', '@', '@', '0.0', '0.0', '0.000', '0.000', '0.00', '0.00', '0.00', '@', '@']
    for i, v in enumerate(vals): put(s, f'{chr(65+i)}{r}', v, fmt=fm[i], box=True, wrap=i >= 10, align='center' if i < 10 else None, fill=INPUT if i == 11 else None)
for off, (label, fn) in enumerate((('평균 (크기)', 'AVERAGE'), ('최댓값 (크기)', 'MAX'))):
    r = last + 1 + off
    for i in range(12): put(s, f'{chr(65+i)}{r}', None, fill=STAT, box=True)
    put(s, f'A{r}', label, True, fill=STAT, box=True)
    for col, f in zip('EFGHIJ', ('0.0', '0.000', '0.000', '0.00', '0.00', '0.00')):
        rg = f'{col}{first}:{col}{last}'
        # 이탈 각도와 정상상태 오차는 방향(+/-)이 있어서 크기로 계산
        body = f'SUMPRODUCT(ABS({rg}))/COUNT({rg})' if fn == 'AVERAGE' else f'MAX(MAX({rg}),-MIN({rg}))'
        put(s, f'{col}{r}', f'=IF(COUNT({rg})=0,"",{body})', True, fill=STAT, fmt=f, box=True, align='center')
notes = ['각도의 + / - 는 밀린 방향입니다. 평균과 최댓값은 방향을 뺀 크기로 계산합니다.',
         '복원 시간: 놓은 순간부터 목표 각도 1도 안에 처음 들어올 때까지.',
         '정착 시간: 놓은 순간부터 최종 각도 1도 안에 들어와 더 벗어나지 않을 때까지.',
         '오버슈트: 되돌아오며 목표를 지나쳐 반대쪽으로 넘어간 최대 각도.',
         '정상상태 오차: 안정된 뒤의 평균 각도와 목표 각도의 차이.',
         '놓은 순간은 힘을 직접 재지 않고 막대의 움직임으로 추정합니다.',
         '최대 전류는 놓은 뒤부터 안정될 때까지의 모터 전류입니다. 전원 장치의 전류가 아닙니다.',
         '각도는 감속비 8:1로 계산합니다. 기어 유격 0.25도(제조사 사양)는 결과에 보이지 않을 수 있습니다.']
for i, t in enumerate(notes): put(s, f'A{last+4+i}', t, color='595959', size=9)
for c, w in zip('ABCDEFGHIJKL', (15, 20, 11, 11, 13, 11, 11, 11, 13, 11, 22, 28)): s.column_dimensions[c].width = w
s.freeze_panes = 'A5'

c = wb.create_sheet('시험 조건')
put(c, 'A1', '시험 조건', True, size=14)
cond = [('모터', 'SteadyWin GIM6010-8, 24V형(추론)', '제조사 사양, 측정한 인덕턴스', 0), ('감속비', 8, '제조사 사양', 0), ('토크 상수 (Nm/A, 출력축)', 0.47, '제조사 사양', 0),
        ('전원 전압 (V)', 20, '사용자', 0), ('축에서 막대 끝까지 (cm)', 26, '사용자', 0), ('막대 무게 (g)', 271.3, '저울 사진. 길이를 바꾸기 전 값', 1), ('브래킷 무게 (g)', 46.7, '저울 사진', 0),
        ('전원 장치 전류 제한 (A)', None, '직접 확인해서 적기', 1), ('시험한 사람', None, '직접 적기', 1)]
for i, h in enumerate(('항목', '값', '출처')): put(c, f'{"ABC"[i]}3', h, True, 'FFFFFF', HEAD, box=True, align='center')
for i, (k, v, src, inp) in enumerate(cond, 4):
    put(c, f'A{i}', k, box=True); put(c, f'B{i}', v, box=True, align='center', wrap=True, fill=INPUT if inp else None); put(c, f'C{i}', src, box=True, color='595959')
r = 4 + len(cond) + 2
for i, h in enumerate(('시험 시트', '전류 제한 (A)', '속도 제한 (도/초)', '이탈 한계 (도)', '계획 시간 (초)', '종료 이유', '기록 파일')): put(c, f'{chr(65+i)}{r}', h, True, 'FFFFFF', HEAD, box=True, align='center')
for n, (name, rows, info) in enumerate(runs, 1):
    for i, v in enumerate((f'시험{n}', info['CurrentLimit'], info['VelLimitDeg'], info['MaxDevDeg'], info['Seconds'], info['Reason'], name)): put(c, f'{chr(65+i)}{r+n}', v, box=True, align='center' if i < 5 else None)
if not runs: put(c, f'A{r+1}', '시험 뒤에 채워집니다.', color='595959')
for col, w in zip('ABCDEFG', (30, 34, 34, 15, 15, 30, 46)): c.column_dimensions[col].width = w

for n, (name, rows, info) in enumerate(runs, 1):
    w = wb.create_sheet(f'시험{n}'); m = len(rows) + 1
    for i, h in enumerate(('시간 (초)', '각도 (도)', '이탈 각도 (도)', '전류 (A)')): put(w, f'{"ABCD"[i]}1', h, True, 'FFFFFF', HEAD, align='center')
    for row in rows: w.append(row)
    for i, f in enumerate(('0.000', '0.00', '0.00', '0.00')):
        w.column_dimensions['ABCD'[i]].width = 14
        for q in range(2, m + 1): w.cell(q, i + 1).number_format = f; w.cell(q, i + 1).font = Font(name=FONT, size=10)
    w.freeze_panes = 'A2'
    for col, title, unit, at in ((2, '각도', '각도 (도)', 'F2'), (4, '모터 전류', '전류 (A)', 'F22')):
        ch = ScatterChart(); ch.style = 2; ch.scatterStyle = 'lineMarker'; ch.title = title; ch.width = 24; ch.height = 9; ch.legend = None
        se = Series(Reference(w, min_col=col, min_row=2, max_row=m), Reference(w, min_col=1, min_row=2, max_row=m), title=title)
        se.marker.symbol = 'none'; se.smooth = False; se.graphicalProperties.line.solidFill = '2F5597'; se.graphicalProperties.line.width = 15000; ch.series.append(se)
        ch.x_axis.title = '시간 (초)'; ch.y_axis.title = unit; ch.x_axis.scaling.min = 0; ch.x_axis.scaling.max = math.ceil(rows[-1][0])
        ch.x_axis.number_format = '0'; ch.y_axis.number_format = '0' if col == 2 else '0.0'; ch.x_axis.majorGridlines = None
        ch.y_axis.majorGridlines = ChartLines(spPr=GraphicalProperties(ln=LineProperties(solidFill='D9D9D9', w=6350)))
        ch.x_axis.delete = False; ch.y_axis.delete = False; ch.roundedCorners = False
        ch.x_axis.tickLblPos = 'low'; ch.y_axis.tickLblPos = 'low'
        for t in (ch.title, ch.x_axis.title, ch.y_axis.title): t.overlay = False
        w.add_chart(ch, at)
for ws in wb:
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = 'landscape'; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
out = a.out or os.path.join(a.dir, ('복원시험_측정결과_' + time.strftime('%Y%m%d_%H%M%S') if runs else '복원시험_측정결과_빈양식') + ('_가짜모터' if sim else '') + '.xlsx')
wb.save(out); print(f'엑셀: {out} (시험 {len(runs)}회)')

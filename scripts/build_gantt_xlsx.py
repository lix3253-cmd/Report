"""'27년 핵심 허들 해소 활동 세부 일정 간트(월 단위) 엑셀 생성."""
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

OUT = "assets/27년_핵심허들_해소_간트.xlsx"
FONT = "맑은 고딕"

# 월 축: '26.12 ~ '27.12
MONTHS = [(2026, 12)] + [(2027, m) for m in range(1, 13)]
QUARTERS = [("'26 Q4", 1), ("'27 Q1", 3), ("'27 Q2", 3), ("'27 Q3", 3), ("'27 Q4", 3)]
BASE = (2026, 12)  # 기준월

# (단계, 활동, 들여쓰기 수준, 시작, 종료)
ROWS = [
    ("", "양산기술개발", 0, (2026, 12), (2027, 12)),
    ("", "핵심 허들 해소 활동", 1, (2026, 12), (2027, 12)),
    ("1", "상업화 저해 인자 발굴 및 발의 1차", 2, (2026, 12), (2026, 12)),
    ("1", "상업화 저해 인자 발굴 및 발의 2차", 2, (2026, 12), (2027, 1)),
    ("1", "저해 인자별 성능, 신뢰성 영향도 산정", 2, (2026, 12), (2027, 1)),
    ("1", "상업화 핵심 허들 선정", 2, (2027, 1), (2027, 1)),
    ("2", "원인 불명확 허들 원인 규명", 2, (2027, 1), (2027, 2)),
    ("2", "허들별 개선안 수립", 2, (2027, 1), (2027, 2)),
    ("3", "1차 개선 실행 및 유효성 검증", 2, (2027, 3), (2027, 5)),
    ("3", "잔여 허들 재평가", 2, (2027, 6), (2027, 6)),
    ("4", "2차 개선 및 공정 사양 확정", 2, (2027, 7), (2027, 8)),
    ("4", "반복생산 재현성 검증", 2, (2027, 9), (2027, 11)),
    ("4", "상업화 준비 수준 평가 및 이월 과제 확정", 2, (2027, 12), (2027, 12)),
]

thin = Side(style="thin", color="BFBFBF")
base_side = Side(style="medium", color="C00000")
HEAD_FILL = PatternFill("solid", fgColor="1F3864")
SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
BAR = {0: "5B7DB1", 1: "8EA9DB", 2: "F4B183"}

wb = Workbook()
ws = wb.active
ws.title = "간트"
ws.sheet_view.showGridLines = False

ws.column_dimensions["A"].width = 6
ws.column_dimensions["B"].width = 40
for i in range(len(MONTHS)):
    ws.column_dimensions[chr(ord("C") + i)].width = 6.5

def cell(r, c, v=None, bold=False, color="000000", fill=None, align="center", indent=0):
    x = ws.cell(row=r, column=c, value=v)
    x.font = Font(name=FONT, size=10, bold=bold, color=color)
    x.alignment = Alignment(horizontal=align, vertical="center", indent=indent, wrap_text=False)
    x.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    if fill:
        x.fill = fill
    return x

# 헤더 1행: 분기, 2행: 월
ws.merge_cells("A1:A2"); cell(1, 1, "단계", True, "FFFFFF", HEAD_FILL); cell(2, 1, None, fill=HEAD_FILL)
ws.merge_cells("B1:B2"); cell(1, 2, "활동", True, "FFFFFF", HEAD_FILL); cell(2, 2, None, fill=HEAD_FILL)
col = 3
for label, span in QUARTERS:
    if span > 1:
        ws.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col + span - 1)
    for k in range(span):
        cell(1, col + k, label if k == 0 else None, True, "FFFFFF", HEAD_FILL)
    col += span
for i, (y, m) in enumerate(MONTHS):
    cell(2, 3 + i, f"{m}월", True, "1F3864", SUB_FILL)

base_col = 3 + MONTHS.index(BASE)
idx = {ym: i for i, ym in enumerate(MONTHS)}

r = 3
for stage, name, lvl, s, e in ROWS:
    cell(r, 1, stage or None)
    cell(r, 2, name, bold=(lvl < 2), align="left", indent=lvl * 2)
    for i in range(len(MONTHS)):
        x = cell(r, 3 + i)
        if idx[s] <= i <= idx[e]:
            x.fill = PatternFill("solid", fgColor=BAR[lvl])
    ws.row_dimensions[r].height = 20
    r += 1
last = r - 1

# 기준월 표시: 굵은 붉은 세로선(좌, 우) + 하단 라벨
for rr in range(1, last + 1):
    c = ws.cell(row=rr, column=base_col)
    b = c.border
    c.border = Border(left=base_side, right=base_side, top=b.top, bottom=b.bottom)
c = ws.cell(row=last, column=base_col)
c.border = Border(left=base_side, right=base_side, top=c.border.top, bottom=base_side)
note = ws.cell(row=last + 1, column=base_col, value="▲ 기준월('26.12)")
note.font = Font(name=FONT, size=9, bold=True, color="C00000")

ws.row_dimensions[1].height = 20
ws.row_dimensions[2].height = 20
ws.freeze_panes = "C3"
ws.print_area = f"A1:{chr(ord('C') + len(MONTHS) - 1)}{last + 1}"
ws.page_setup.orientation = "landscape"
ws.page_setup.fitToWidth = 1
ws.sheet_properties.pageSetUpPr.fitToPage = True

wb.save(OUT)
print(OUT)

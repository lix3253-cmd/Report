# -*- coding: utf-8 -*-
"""Track 1, 2 검증 부서별 역할 및 임무 취합 양식(xlsx) 생성.

시트 구성
  - 작성 안내: 취합 목적, 컬럼별 작성 기준
  - 작성 양식: 부서별 입력 표 (예시 1행 + 입력 행, 드롭다운)
컬럼은 월간보고 Ⅱ-3 표로 바로 옮길 수 있도록 고정 순서로 둔다.
"""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

OUT = Path(__file__).resolve().parent.parent / "탠덤_Track검증_부서별역할임무_취합양식.xlsx"

FONT = "맑은 고딕"
HDR_FILL = PatternFill("solid", fgColor="DDEBF7")
EX_FILL = PatternFill("solid", fgColor="F2F2F2")
NOTE_FILL = PatternFill("solid", fgColor="FFF2CC")
THIN = Side(style="thin", color="808080")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(wrap_text=True, vertical="center", horizontal="center")

DEPTS = ["상업화TF 1팀", "상업화TF 2팀", "장비기술센터", "파일럿 TF"]
TRACKS = ["Track 1 (JC Pilot)", "Track 2 (THA)", "Track 1/2 공통"]
PREREQS = [
    "제품 성능 (560W)",
    "IEC/UL 인증 (G12R)",
    "출력보증 (25년 기술 근거)",
    "Bankability (TBL Lv.7)",
    "양산성 (수율 및 원가 가정)",
    "복수 해당",
]

# (컬럼명, 폭, 작성 기준, Ⅱ-3 반영 위치)
COLUMNS = [
    ("작성 부서", 13, "목록에서 선택", "부서"),
    ("Track 구분", 16, "Track 1 (JC Pilot) / Track 2 (THA) / 공통 중 선택", "Track"),
    ("검증 항목", 24,
     "부서가 수행하거나 지원하는 검증 단위 1건을 1행으로 작성", "역할 및 임무"),
    ("연계 선결조건", 22,
     "검증 결과가 근거로 쓰일 투자심의 선결조건을 목록에서 선택. 2개 이상이면 '복수 해당' 선택 후 '선행조건 및 이슈'에 기재",
     "연계 선결조건"),
    ("담당 부서 역할", 22,
     "해당 검증에서 부서가 맡는 책임 범위. '주관' 또는 '지원'을 앞에 표시하고 한 줄로 작성", "역할 및 임무"),
    ("필요 업무 정의", 34,
     "누가 수행하는지와 관계없이, 검증을 끝내기 위해 반드시 수행되어야 하는 업무", "별첨(상세)"),
    ("투입 가정 시 수행 업무", 34,
     "담당자가 현장(JC Pilot 또는 THA)에 투입된다고 가정할 때 현장에서 직접 수행할 업무. 현장 업무가 없으면 '해당 없음'",
     "별첨(상세)"),
    ("필요 인력 및 자원", 24,
     "인원(명, 기간), 설비, 시료, 외부 시험 등 필요한 자원. 확보 여부를 함께 표시 (확보 / 미확보)", "별첨(상세)"),
    ("일정 (’27.6 기준)", 18,
     "착수 월과 완료 월 (예: ’27.1 → ’27.5). ’27.6 비교평가 입력 전 완료가 어려우면 사유를 이슈 칸에 기재",
     "완료 시점"),
    ("선행조건 및 이슈", 30,
     "검증 착수 또는 완료를 위해 먼저 풀려야 하는 조건, 타 부서 의존, 예상 이슈", "이슈"),
]

EXAMPLE = [
    "(예시) ○○팀",
    "Track 1/2 공통",
    "(예시) 25년 출력보증 근거 확보를 위한 장기 신뢰성 시험",
    "출력보증 (25년 기술 근거)",
    "주관: 시험 조건 설계 및 결과 판정",
    "(예시) 시험 조건 확정, 시료 확보, 시험 수행, 열화 모델 검토",
    "(예시) 현장 시료 채취 조건 확인, 공정 이력 기록",
    "(예시) 2명 × 6개월, 챔버 1대(확보), 외부 시험(미확보)",
    "(예시) ’27.1 → ’27.5",
    "(예시) 시료 공급 일정이 Track 2 운영 방식 확정에 연동",
]

INPUT_ROWS = 15


def _font(bold=False, italic=False, color="000000", size=10):
    return Font(name=FONT, bold=bold, italic=italic, color=color, size=size)


def build_guide(ws):
    ws.title = "작성 안내"
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 70
    ws.column_dimensions["C"].width = 16

    lines = [
        ("탠덤 상업화 Track 1, 2 검증 부서별 역할 및 임무 취합 양식", None),
        ("", None),
        ("취합 목적",
         "’28.2Q 투자심의 기술 선결조건 달성 근거 확보를 위한 ’27.6 비교평가 입력 검증 업무와 부서별 역할 정리"),
        ("활용처", "대표이사 월간보고 Ⅱ장 'Track 1, 2 검증 계획'의 부서별 역할 및 임무 표"),
        ("검증 범위", "Track 1 = JC Pilot / Track 2 = THA"),
        ("작성 단위", "검증 항목 1건 = 1행. 한 부서가 여러 행 작성 가능"),
        ("미확정 내용", "'[미정]'으로 표시하고, 확정 시점을 알면 함께 기재 (예: [미정, 1월 중 확정])"),
        ("회신 기한", "[MM/DD(요일)]"),
    ]
    r = 1
    for k, v in lines:
        if v is None:
            c = ws.cell(r, 1, k)
            c.font = _font(bold=True, size=13 if k else 10)
        else:
            a = ws.cell(r, 1, k)
            b = ws.cell(r, 2, v)
            a.font = _font(bold=True)
            b.font = _font()
            a.fill = HDR_FILL
            for c in (a, b):
                c.border = BOX
                c.alignment = WRAP
        r += 1

    r += 1
    ws.cell(r, 1, "컬럼별 작성 기준").font = _font(bold=True, size=11)
    r += 1
    for i, h in enumerate(("컬럼", "작성 기준", "보고서 반영")):
        c = ws.cell(r, i + 1, h)
        c.font = _font(bold=True)
        c.fill = HDR_FILL
        c.border = BOX
        c.alignment = CENTER
    r += 1
    for name, _w, rule, where in COLUMNS:
        for i, v in enumerate((name, rule, where)):
            c = ws.cell(r, i + 1, v)
            c.font = _font(bold=(i == 0))
            c.border = BOX
            c.alignment = WRAP
        r += 1

    r += 1
    note = ws.cell(r, 1, "구분 유의")
    note.font = _font(bold=True)
    note.fill = NOTE_FILL
    msg = ws.cell(
        r, 2,
        "'필요 업무 정의'는 검증에 필요한 업무 전체, '투입 가정 시 수행 업무'는 그중 현장에서 직접 해야 하는 업무만 작성. "
        "Track 2(THA)는 운영 방식이 확정되지 않았으므로, 투입 여부와 관계없이 '투입한다고 가정할 때' 기준으로 작성",
    )
    msg.font = _font()
    msg.fill = NOTE_FILL
    msg.alignment = WRAP
    for c in (note, msg):
        c.border = BOX
    ws.row_dimensions[r].height = 48


def build_form(ws):
    ws.title = "작성 양식"
    ncol = len(COLUMNS)
    ws.cell(1, 1, "Track 1, 2 검증 부서별 역할 및 임무").font = _font(bold=True, size=13)
    ws.cell(2, 1, "회색 행은 작성 예시이며 회신 시 삭제하지 않아도 됨 (취합 시 제외)").font = _font(
        italic=True, color="7F7F7F", size=9)

    hdr = 4
    for i, (name, width, _rule, _w) in enumerate(COLUMNS, start=1):
        c = ws.cell(hdr, i, name)
        c.font = _font(bold=True)
        c.fill = HDR_FILL
        c.border = BOX
        c.alignment = CENTER
        ws.column_dimensions[c.column_letter].width = width
    ws.row_dimensions[hdr].height = 30

    ex = hdr + 1
    for i, v in enumerate(EXAMPLE, start=1):
        c = ws.cell(ex, i, v)
        c.font = _font(italic=True, color="7F7F7F", size=9)
        c.fill = EX_FILL
        c.border = BOX
        c.alignment = WRAP
    ws.row_dimensions[ex].height = 54

    first, last = ex + 1, ex + INPUT_ROWS
    for r in range(first, last + 1):
        ws.row_dimensions[r].height = 42
        for col in range(1, ncol + 1):
            c = ws.cell(r, col)
            c.border = BOX
            c.alignment = WRAP
            c.font = _font()

    def dv(options, col):
        v = DataValidation(type="list", formula1='"' + ",".join(options) + '"',
                           allow_blank=True, showErrorMessage=False)
        ws.add_data_validation(v)
        letter = ws.cell(first, col).column_letter
        v.add(f"{letter}{first}:{letter}{last}")

    dv(DEPTS, 1)
    dv(TRACKS, 2)
    dv(PREREQS, 4)

    ws.freeze_panes = ws.cell(hdr + 1, 4)
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToHeight = 0


def main():
    wb = Workbook()
    build_guide(wb.active)
    build_form(wb.create_sheet())
    wb.active = 1
    wb.save(OUT)
    print(OUT)


if __name__ == "__main__":
    main()

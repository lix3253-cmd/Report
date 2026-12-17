# -*- coding: utf-8 -*-
"""12월 대표이사 월간보고 「2. 양산기술추진팀」 생성기 (report_style 엔진 사용).

본문 원고: workflow/12월_월간보고_양산기술/2_개요.md
"""
import os, sys
sys.path.insert(0, os.path.dirname(__file__))
import report_style as S
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
A = lambda f: os.path.join(ROOT, "assets", f)
OUT = os.path.join(ROOT, "12월_월간보고_2_양산기술추진팀.docx")


def caption(doc, text, below=False):
    """표 제목(표 위) / 그림 제목(그림 아래)."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT if not below else WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6 if not below else 2)
    p.paragraph_format.space_after = Pt(2 if not below else 8)
    S._set_run_font(p.add_run(text), bold=True)
    return p


doc = S.new_document()
S.h1(doc, "양산기술추진팀", num=2)

# 1)
S.h2(doc, "'28 투자심의 선결 기준 충족을 위한 탠덤 상업화 양산기술 마스터플랜")
S.h3(doc, "투자 안정성 확보를 위해 기술 및 사업 선결조건을 모두 충족한 경우에만 투자심의를 추진하는 원칙에 맞춰 양산기술 일정 재수립")
S.h4(doc, "'30.2Q 양산 개시에서 역산하여 '28.2Q 기술 선결조건 확보를 관문으로 설정, 미충족 시 심의 유보 및 일정 재조정")
S.h3(doc, "'27년은 상업화 핵심 허들 발굴 및 해소, '28년은 G12R 제품의 인증 및 25년 출력보증 근거 확보에 집중")
S.h4(doc, "진천 파일럿은 셀 효율 및 신뢰성 개선, 탈하임 R&D는 G12R 제품 개발, 인증, 신뢰성 평가 중심으로 역할 분담")
S.h3(doc, "단계마다 동일 제품 사양 기준으로 달성 수준을 재진단하여, 해결 가능성이 확인된 기술만 양산 적용 기술로 확정")
caption(doc, "[표. 1] 탠덤 상업화 양산기술 마스터플랜('26~'30)")
S.image(doc, A("12월_표1_마스터플랜.png"), width_cm=16.0)

# 2)
S.h2(doc, "'28 투자심의 선결조건 확보를 위한 핵심 과제 선정 및 개선 추진")
S.h3(doc, "(제품 성능) 최적 양산 적용기술 구성 및 통합 성능 확보")
S.h4(doc, "셀 효율 및 신뢰성 개선을 위한 보완기술 개발 추진, 진천 파일럿 개선과 탈하임 보완기술 검증을 병행하여 '27.6월 성능, 신뢰성, 양산성, 공정 호환성, 원가 및 투자비 종합 비교평가로 최적 양산 적용기술 구성")
S.h4(doc, "공정 및 설비 안정화와 페로브스카이트 흡수층 균일도 개선으로 셀 효율 양품률 확보")
S.h4(doc, "선정 기술의 셀, 모듈 통합 적용과 반복생산 검증으로 545Wp(G12R) 출력 및 신뢰성, 양산 재현성 동시 확보 추진 ('28.2Q)")
S.h3(doc, "(IEC/UL 인증) G12R 제품 검증 및 인증 확보")
S.h4(doc, "신뢰성 개선 셀을 적용한 JC Pilot 모듈 인증 재개")
S.h4(doc, "탈하임 G12R Retrofit 진행 중이며, G12R IEC/UL 인증 확보 추진 (THA, '28.2Q)")
S.h3(doc, "(발전량 이득) 온도계수 및 저조도 특성 개선을 통한 TOPCon 대비 발전량 우위 확보")
S.h4(doc, "온도계수, 저조도 특성 개선 기술을 동일 제품 사양에 통합 적용")
S.h4(doc, "동일 설치조건에서 TOPCon 대비 단위용량당 발전량 비교 검증 추진 ('27.2Q)")
S.h3(doc, "(출력보증) 25년 출력보증의 기술적 근거 확보")
S.h4(doc, "모듈 출력과 연계성이 높은 신규 셀 분류 기준 적용으로 CTM 편차 개선 및 신뢰성 평가 재현성 확보")
S.h4(doc, "셀, 모듈 신뢰성 개선과 장기 열화 예측을 연계하여 25년 출력보증 근거 확보 및 공인 제3자 기관 검증 추진 ('28.2Q)")
caption(doc, "[표. 2] 투자심의 선결조건별 핵심 과제 및 개선, 검증 방안")
S.image(doc, A("12월_표2_선결조건.png"), width_cm=16.0)

# 3)
S.h2(doc, "'27년 상업화 준비 목표 달성을 위한 핵심 허들 해소 활동")
S.h3(doc, "상업화 저해 인자 전수 점검으로 착수, 1차 점검 결과 54개 항목 중 상업화 영향이 큰 핵심 허들 14개 확인")
S.h4(doc, "2차 발굴 및 성능, 신뢰성 영향도 산정 진행 중, '27.1월 핵심 허들 확정 예정")
S.h3(doc, "허들별 원인 규명 후 해결 가능성을 판단하고, 해결 가능한 허들은 2단계 개선 및 검증으로 해소")
S.h4(doc, "1차 개선 결과와 보완기술 종합 비교평가(성능, 신뢰성, 양산성, 공정 호환성)를 바탕으로 '27.6월 최적 양산 적용 기술 구성")
S.h4(doc, "잔여 허들은 2차 개선과 공정 사양 확정 후 반복생산 재현성 검증으로 양산 적용 가능성 확인")
S.h4(doc, "해소가 어려운 허들은 '27.12월 상업화 준비 수준 평가에서 이월 과제로 분리하고, '28.2Q 선결조건 일정에 미치는 영향 진단")
caption(doc, "[표. 3] '27년 상업화 핵심 허들 해소 단계별 일정 및 현황")
t = S.shaded_table(doc, ["순번", "단계", "기간", "단계 결과물", "상태"], [
    ["1", "핵심 허들 발굴 및 선정", "'26.11~'27.01", "핵심 허들 목록", "진행 중"],
    ["2", "원인 규명 및 개선안 수립", "'27.01~'27.02", "허들별 개선안", "예정"],
    ["3", "1차 개선 및 검증", "'27.03~'27.06", "개선 효과 실측 결과, 잔여 허들 목록", "예정"],
    ["4", "2차 개선 및 양산성 검증", "'27.07~'27.12", "재현성 검증 결과, 이월 과제 목록", "예정"],
])
from docx.shared import Cm
for row in t.rows:
    for c, w in zip(row.cells, (1.3, 4.6, 3.0, 5.6, 1.8)):
        c.width = Cm(w)
S.image(doc, A("12월_그림1_간트.png"), width_cm=16.0)
caption(doc, "[그림. 1] '27년 핵심 허들 해소 활동 세부 일정", below=True)

doc.save(OUT)
print(OUT)

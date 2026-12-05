# 1. JC 파일럿 현황

> 최종본은 Claude Docs "대표이사 주간보고"(https://claude.ai/artifact/W3F71Ewtvst47LUhsbdvqQ). 이 파일은 작업 기록용.
> 2026-12-05: 사용자 제공 원문을 1차로 그대로 붙여 넣음(상위 "I. 탠덤상업화추진담당", "1. 파일럿 라인" 단계는 절 제목으로 대체). 보고서 형식 정리는 다음 단계.

## 1) Cell 진행 사항

① (NCell 효율) CW48 BKM run 기준 28.0%(NaF co-dep), fpG 97.6%(Color 불량 미포함), 표준편차 0.7%(CW47 1.4% 대비 개선)

② (공정 안정성 평가) T05 NaF:C60 co-dep 노즐 clogging 개선을 위한 Exposed 노즐 + Inner plate 조건 테스트 지속
- 11/30\~12/01 : Single inner plate(15%) 재현성 3·4차 테스트 → 3차 clogging(분말형 source 과다), 4차 clogging(원인 분석 중)
- 12/02\~04 : Dual inner plate(15%+40%) 1차 테스트 진행, Single inner plate(40%) 테스트 재시작(12/04)
- 향후 계획 : CW50 Buried 노즐 + 신규 Reflector + Inner plate 조합 평가, CW51\~ 신규 노즐 설계(Graphite·TZM) 테스트 예정

③ (4.5MW BKM 생산) CW48(금) 기준 목표 / 실적

\* OC Good → OC All 기준으로 생산 수량 변경
- 주차 기준 : 0.23 MW(23.6 kpcs) / 0.31 MW(32.2 kpcs), 136%, +0.08 MW(8.6 kpcs)
- 누적 기준 : 3.48 MW(356.9 kpcs) / 3.23 MW(331.5 kpcs), 92.9%, ▼0.25 MW(25.4 kpcs)
- 투입 : 33.4 kpcs 투입(초기 계획 대비 129%, Catch-up 계획 대비 70%)으로 투입량 확대하여 주차 OC All 목표 달성
- 가동 손실 : Co-dep clogging으로 총 23hr 손실(매주 월요일 사전 clogging 제거를 위한 생산 시작 지연 7hr, 생산 중 clogging 16hr)
- 수율 : CW48 fpG 56.69%(CW47 65.87%), NULL 불량 41.81%로 높아 OC Good 18.23 kpcs(목표 대비 80.4%), 누적 OC Good 190.5 kpcs(55.8%)

## 2) Module 진행 사항

① (생산) CW48(금) 기준 하반기 재인증/실증 모듈 누적 목표/실적 = 3,245매 / 2,332매(71.9%), ▼913매

\* 출력·Sorting 생산 기준, 하반기 누적 달성률 57.5%

② (공손/수율) : 기포(Butyl-Glass 들뜸) 원인 확인 : Stack curing(140℃) 장시간 진행으로 Butyl 연화 + Post conditioning(60℃) Top-plate 가압·해제 시 Edge 응력 발생
- Post conditioning 가압 Skip 및 20℃ 적용으로 Glass Bowing·Edge 잔류응력 저감
- 조건별 불량률(11/2\~17) : Stack curing 시간 단축 3.1%(Ref. 30.7%), P/C 20℃·가압 Skip 3.8%(Ref. 60℃·가압 28.9%)

③ (공손/수율) : FQC T52 불량 유형별 원인 기반 개선안 수립 중
- Butyl-Glass 들뜸(추정 비중 90%) : P/C heater 60℃ 가압 시 Butyl 연화 → 20℃ 및 Skip 적용으로 개선
- Butyl 계면 기포(5%) : POE 틀어짐에 의한 주름
- Butyl 내 기포(3%) : 무작위 간헐 발생, 원인 분석 필요
- C.C 벤딩부 기포(2%) : C.C 벤딩 수준 및 Masking sheet 주름

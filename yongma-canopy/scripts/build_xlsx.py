# -*- coding: utf-8 -*-
"""용마폭포공원 비가림막 설치공사 - 설계내역서(원가계산) 생성"""
import sys, os, json
OV = json.loads(os.environ.get("OV", "{}"))
SCN = json.loads(open(os.environ["SCN"]).read()) if os.environ.get("SCN") else None
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter as CL

OUT = sys.argv[1]
FN = "맑은 고딕"
thin = Side(style="thin", color="808080")
BD = Border(left=thin, right=thin, top=thin, bottom=thin)
HDR_FILL = PatternFill("solid", fgColor="DDE6F0")
SUB_FILL = PatternFill("solid", fgColor="F2F2F2")
TOT_FILL = PatternFill("solid", fgColor="FFF2CC")
KEY_FILL = PatternFill("solid", fgColor="FFFF00")
BLUE, GREEN, BLACK = "0000FF", "008000", "000000"
NUM = '#,##0;(#,##0);"-"'
NUM2 = '#,##0.00;(#,##0.00);"-"'
NUM3 = '#,##0.000;(#,##0.000);"-"'
PCT = '0.000%'

wb = Workbook()


def f(bold=False, color=BLACK, size=10):
    return Font(name=FN, bold=bold, color=color, size=size)


def put(ws, ref, val, bold=False, color=None, fmt=None, fill=None, align=None,
        border=True, size=10, wrap=False):
    c = ws[ref]
    c.value = val
    if color is None:
        if isinstance(val, str) and val.startswith("="):
            color = GREEN if "!" in val else BLACK
        elif isinstance(val, (int, float)):
            color = BLUE
        else:
            color = BLACK
    c.font = f(bold, color, size)
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if border:
        c.border = BD
    h = align or ("right" if isinstance(val, (int, float)) or (isinstance(val, str) and val.startswith("=")) else "left")
    c.alignment = Alignment(horizontal=h, vertical="center", wrap_text=wrap)
    return c


def header(ws, row, labels, widths=None):
    for i, lab in enumerate(labels, 1):
        put(ws, f"{CL(i)}{row}", lab, bold=True, fill=HDR_FILL, align="center", wrap=True)
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[CL(i)].width = w


def title(ws, text, ncol, sub=None):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    c = ws["A1"]
    c.value = text
    c.font = f(True, BLACK, 16)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30
    if sub:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)
        c = ws["A2"]
        c.value = sub
        c.font = f(False, "595959", 9)
        c.alignment = Alignment(horizontal="right", vertical="center")


# =====================================================================
# 시트 생성 순서(표시 순서)
# =====================================================================
ws_cover = wb.active
ws_cover.title = "표지"
ws_rev = wb.create_sheet("설계검토서")
ws_sum = wb.create_sheet("사업비총괄")
ws_cost = wb.create_sheet("원가계산서")
ws_bq = wb.create_sheet("공사내역서")
ws_gov = wb.create_sheet("관급자재")
ws_ilwi = wb.create_sheet("일위대가")
ws_up = wb.create_sheet("단가산출")
ws_qty = wb.create_sheet("수량산출서")
ws_rate = wb.create_sheet("적용요율")

# =====================================================================
# 적용요율
# =====================================================================
ws = ws_rate
title(ws, "적용요율 (2026년 예정가격 작성기준)", 4, "파란 글씨 = 입력값 / 노란 바탕 = 발주 전 반드시 재확인할 값")
header(ws, 3, ["항목", "요율", "적용 기준(대상액)", "근거 및 확인사항"], [26, 11, 34, 70])
RATE = {}
rates = [
    ("간접노무비", 0.138, "직접노무비", "예정가격 작성요령 간접노무비율: 공사종류(건축)·규모(5억 미만)·기간(6개월 이하) 3개 비율 평균 - 발주 시점 기준표로 재산정", True),
    ("산재보험료", 0.0356, "노무비(직접+간접)", "고용노동부 고시 건설업 산재보험료율 - 2027년 고시율 확인", True),
    ("고용보험료", 0.0101, "노무비(직접+간접)", "고용보험료율(실업급여+고용안정·직업능력개발) 원가계산 적용율", True),
    ("국민건강보험료", 0.03595, "직접노무비", "2026년 건강보험료율 7.19%의 사용자 부담분(1/2)", True),
    ("노인장기요양보험료", 0.1314, "건강보험료", "2026년 장기요양보험료율 0.9448% ÷ 건강보험료율 7.19%", True),
    ("국민연금보험료", 0.0475, "직접노무비", "2026년 연금보험료율 9.5%의 사용자 부담분(1/2)", True),
    ("퇴직공제부금비", 0.023, "직접노무비", "건설근로자 퇴직공제 - 공사예정금액 1억원 이상 공공공사 당연가입", True),
    ("산업안전보건관리비", 0.0311, "재료비+직접노무비+관급자재비 (관급 제외 금액×1.2배 한도)", "건설업 산업안전보건관리비 계상기준(고용노동부 고시) - 건축공사, 대상액 5억원 미만", True),
    ("환경보전비", 0.003, "재료비+직접노무비+직접경비", "건설기술진흥법 시행규칙 별표 8 - 건축공사", False),
    ("기타경비", 0.060, "재료비+노무비", "예정가격 작성요령 기타경비율(공사규모별) - 확인 후 적용", True),
    ("하도급대금지급보증서 발급수수료", 0.00081, "직접공사비", "건설산업기본법 - 보증기관 수수료율", False),
    ("건설기계대여대금 지급보증서 발급수수료", 0.0007, "직접공사비", "건설기계 사용 공사에 계상", False),
    ("일반관리비", 0.06, "순공사원가(재료비+노무비+경비)", "지방자치단체 입찰 및 계약 집행기준 - 공사 일반관리비율 상한 6%", False),
    ("이윤", 0.15, "노무비+경비+일반관리비", "지방자치단체 입찰 및 계약 집행기준 - 공사 이윤율 상한 15%", False),
    ("부가가치세", 0.10, "공급가액", "부가가치세법", False),
    ("시설부대비", 0.01, "총공사비", "감독·준공검사·공사안내 등 행정경비 - 지자체 예산편성 기준 범위 내 조정", True),
    ("예상 낙찰률(적격심사)", 0.87745, "도급액", "지방자치단체 적격심사 낙찰하한율(추정가격 규모별) - 집행잔액 예측용 참고값", True),
]
r = 4
for name, v, base, note, key in rates:
    put(ws, f"A{r}", name)
    put(ws, f"B{r}", v, fmt=PCT, fill=KEY_FILL if key else None)
    put(ws, f"C{r}", base, wrap=True)
    put(ws, f"D{r}", note, wrap=True)
    ws.row_dimensions[r].height = 30
    RATE[name] = f"적용요율!$B${r}"
    r += 1
put(ws, f"A{r+1}", "※ 요율은 2026년 12월 작성 시점 기준 추정치이며, 공고일 기준 고시율·기준표로 반드시 갱신한 후 계약심사(일상감사)에 상정한다.", border=False, color="C00000")

# =====================================================================
# 단가산출 (노임 / 자재 / 장비)
# =====================================================================
ws = ws_up
title(ws, "단가 산출 근거 (노임·자재·장비)", 6, "노란 바탕 = 발주 전 최신 공표가·견적으로 교체")
header(ws, 3, ["구분", "품명", "규격", "단위", "단가(원)", "출처 / 확인사항"], [8, 26, 30, 7, 13, 62])
UP = {}
items_up = [
    ("노임", "보통인부", "", "인", 175000, "2026년 하반기 건설업 시중노임단가(대한건설협회) 추정 - 2027년 상반기 공표노임으로 교체"),
    ("노임", "특별인부", "", "인", 228000, "상동"),
    ("노임", "형틀목공", "", "인", 290000, "상동"),
    ("노임", "철근공", "", "인", 285000, "상동"),
    ("노임", "콘크리트공", "", "인", 265000, "상동"),
    ("노임", "철골공", "", "인", 262000, "상동"),
    ("노임", "조경공", "", "인", 225000, "상동"),
    ("자재", "합판거푸집(손료)", "12mm, 3회 전용", "m2", 7500, "물가정보지(거래가격·물가자료) 확인"),
    ("자재", "결속선", "#21, 철근 1톤당", "ton", 9000, "물가정보지 확인"),
    ("자재", "무수축 그라우트", "20kg/포", "포", 15000, "물가정보지 확인"),
    ("자재", "앵커 템플릿", "강판 t6, 4-hole", "조", 8000, "현장 제작"),
    ("자재", "쇄석", "40mm", "m3", 28000, "물가정보지 확인"),
    ("자재", "부직포", "PET 300g/m2", "m2", 1500, "물가정보지 확인"),
    ("자재", "황토포장재", "황토+친환경고화재, t=100", "m2", 22000, "기존 황토길 동일 배합 - 3개사 견적 비교"),
    ("자재", "보온덮개(손료)", "동절기 양생용", "m2", 2500, "물가정보지 확인"),
    ("자재", "설치 소모품", "볼트·실런트·와셔 등", "m", 3000, "관급자재 제품 시방서 확인"),
    ("자재", "이동식 안전휀스(손료)", "H1.8m, 공사기간", "m", 4000, "물가정보지 확인"),
    ("자재", "공사안내판", "1.2×0.9m, 우회안내 포함", "개", 250000, "견적"),
    ("장비", "카고크레인(운전원 포함)", "5ton, 붐 장착", "일", 700000, "임대 견적 - 공원 진입로 폭·하중 확인"),
    ("장비", "고소작업차(운전원 포함)", "1ton 스카이", "일", 450000, "임대 견적"),
    ("장비", "미니굴삭기+오거(운전원 포함)", "0.1m3급, 오거 Φ600", "일", 650000, "임대 견적 - 황토길 폭 내 진입 가능 장비"),
    ("자재", "원형 종이거푸집", "Φ600 × L0.5m", "개", 25000, "물가정보지 확인"),
    ("장비", "열풍기·연료(손료)", "동절기 기초 1개소 3일", "개소", 12000, "견적"),
    ("장비", "진동기·래머 손료", "콘크리트·다짐", "m3", 1800, "표준품셈 기계경비 준용"),
    ("경비", "잔토 운반·처리", "1톤 덤프, 공원 외 반출", "m3", 18000, "견적 - 공원 내 성토 활용 시 삭감"),
    ("경비", "건설폐기물 처리", "혼합, 운반+처리", "ton", 150000, "올바로시스템 등록 업체 견적"),
    ("경비", "전정 잔재 처리", "파쇄·반출", "주", 5000, "견적"),
]
r = 4
for g, n, s, u, p, src in items_up:
    put(ws, f"A{r}", g, align="center")
    put(ws, f"B{r}", n)
    put(ws, f"C{r}", s)
    put(ws, f"D{r}", u, align="center")
    put(ws, f"E{r}", p, fmt=NUM, fill=KEY_FILL)
    put(ws, f"F{r}", src, wrap=True)
    UP[n] = f"단가산출!$E${r}"
    r += 1
put(ws, f"A{r+1}", "※ 노임·자재·장비 단가는 작성 시점의 추정치입니다. 설계 확정 시 대한건설협회 공표노임, 조달청 가격정보, 물가정보지 2종 이상 중 낮은 가격을 적용하십시오.", border=False, color="C00000")

# =====================================================================
# 수량산출서
# =====================================================================
ws = ws_qty
title(ws, "수량산출서", 5, "파란 글씨 = 설계 입력값(현장 측량 후 확정)")
header(ws, 3, ["구분", "항목", "산식 / 설명", "수량", "단위"], [14, 34, 56, 14, 8])
Q = {}
r = 4


def qrow(key, grp, name, expr, val, unit, fmt=NUM2, inp=False):
    global r
    put(ws, f"A{r}", grp, align="center")
    put(ws, f"B{r}", name)
    put(ws, f"C{r}", expr, wrap=True)
    put(ws, f"D{r}", val, fmt=fmt, fill=KEY_FILL if inp else None)
    put(ws, f"E{r}", unit, align="center")
    Q[key] = f"$D${r}"
    r += 1


qrow("L", "설계조건", "설치 연장(L)", "황토길 설치구간 (사업계획)", OV.get("L", 250), "m", NUM, True)
qrow("S", "설계조건", "기둥 표준간격", "수목 위치에 따라 2.4~3.6m 범위 조정", OV.get("S", 3.0), "m", NUM2, True)
qrow("W", "설계조건", "지붕 폭(투영)", "황토길 유효폭 1.8m + 양측 여유", 2.4, "m", NUM2, True)
qrow("D", "설계조건", "천공기초 지름(D)", "원형 천공(오거) 기초 - 구조계산으로 확정", 0.6, "m", NUM2, True)
qrow("H", "설계조건", "기초 깊이(H)", "동결심도·캔틸레버 전도 고려 - 구조계산으로 확정", 1.5, "m", NUM2, True)
qrow("rb", "설계조건", "기초 1개소 철근량", "주근 6-D13×1.4m(8.4kg) + 띠철근 D10 @150 10단×1.6m(9.0kg)", 17.4, "kg", NUM2, True)
qrow("tree", "설계조건", "간섭 수목 전정 대상", "현장조사 후 확정 (버즘나무 등 대교목)", 40, "주", NUM, True)
qrow("rail", "설계조건", "기존 난간 간섭구간", "기둥 설치 위치와 겹치는 구간 (현장조사 후 확정)", 30, "m", NUM, True)
r += 1
qrow("span", "기본수량", "경간 수", "L ÷ S (소수점 올림)", f"=ROUNDUP({Q['L']}/{Q['S']},0)", "경간", NUM)
qrow("N", "기본수량", "기둥·기초 개소", "경간 수 + 1", f"={Q['span']}+1", "개소", NUM)
qrow("A_roof", "기본수량", "지붕 투영면적", "L × W", f"={Q['L']}*{Q['W']}", "m2", NUM2)
r += 1
qrow("pre", "토공", "근계·지장물 확인 인력 선굴착", "N (0.7×0.7×0.6m, 뿌리·케이블 확인 후 오거 천공)", f"={Q['N']}", "개소", NUM)
qrow("auger", "토공", "오거 천공", "N (Φ D, 깊이 H)", f"={Q['N']}", "개소", NUM)
qrow("con", "철근콘크리트", "기초 콘크리트", "π × D² / 4 × H × N", f"=PI()*{Q['D']}^2/4*{Q['H']}*{Q['N']}", "m3")
qrow("soil", "토공", "잔토처리", "천공 토량 × 토량변화율 L=1.25", f"={Q['con']}*1.25", "m3")
qrow("form", "철근콘크리트", "원형 종이거푸집(상부)", "N (지표부 0.5m 구간)", f"={Q['N']}", "개소", NUM)
qrow("rebar", "철근콘크리트", "철근 가공조립", "1개소 철근량 × N ÷ 1000", f"={Q['rb']}*{Q['N']}/1000", "ton", NUM3)
qrow("anchor", "철근콘크리트", "앵커볼트 설치", "N (4-M20 × 600)", f"={Q['N']}", "조", NUM)
qrow("grout", "철근콘크리트", "무수축 그라우팅", "N", f"={Q['N']}", "개소", NUM)
qrow("winter", "철근콘크리트", "동절기 기초 보양", "N (기초 타설 1~2월 시 적용, 11~12월 선시공 시 삭감)", f"={Q['N']}", "개소", NUM)
qrow("canopy", "비가림시설", "비가림시설 설치(관급)", "L", f"={Q['L']}", "m", NUM2)
qrow("drain", "배수", "낙수 배수구(쇄석+부직포)", "L (지붕 처마 하부 낙수선)", f"={Q['L']}", "m", NUM2)
qrow("hwang", "황토길 복구", "황토포장 복구", "기초 주변 1.0m² × N + 공사동선 L × 0.3", f"=1.0*{Q['N']}+{Q['L']}*0.3", "m2")
qrow("fence", "가설", "이동식 안전휀스", "L (50m 단위 구간 순차 이동)", f"={Q['L']}", "m", NUM)
qrow("survey", "가설", "기둥 위치 측량·규준틀", "N", f"={Q['N']}", "개소", NUM)
qrow("sign", "가설", "공사안내·우회안내판", "구간 양단 + 주 출입부", 4, "개", NUM, True)
qrow("clean", "가설", "현장 정리", "L", f"={Q['L']}", "m", NUM)
qrow("waste", "폐기물", "건설폐기물(혼합)", "포장 파쇄·포장재 등 (추정)", 3, "ton", NUM2, True)
qrow("g_con", "관급자재", "레미콘 25-24-15", "기초 콘크리트 × 1.01 (할증)", f"=ROUND({Q['con']}*1.01,1)", "m3", NUM2)
qrow("g_bar", "관급자재", "이형철근 SD400 D10·D13", "철근량 × 1.03 (할증)", f"=ROUND({Q['rebar']}*1.03,3)", "ton", NUM3)


def QQ(k):
    return "수량산출서!" + Q[k]


# =====================================================================
# 일위대가
# =====================================================================
ws = ws_ilwi
title(ws, "일 위 대 가 표", 11, "단가는 단가산출 시트와 연동, 품은 건설공사 표준품셈 준용(소규모·인력시공 조건)")
header(ws, 3, ["품명", "규격", "단위", "수량", "재료비 단가", "재료비 금액", "노무비 단가", "노무비 금액",
               "경비 단가", "경비 금액", "비고"], [30, 24, 7, 9, 11, 12, 11, 12, 11, 12, 30])
IL = {}  # key -> (row of total)
r = 4

# 구성요소: (품명, 규격, 단위, 수량, 유형[M/L/E], 단가키)
hopyo = [
    ("h1", "근계·지장물 확인 인력 선굴착", "0.7×0.7×0.6m", "개소", [("보통인부", "", "인", 0.10, "L", "보통인부"), ("조경공", "뿌리 처리", "인", 0.03, "L", "조경공")], "뿌리 Φ50mm 이상 절단 금지, 필요시 위치 조정"),
    ("h2", "오거 천공", "Φ600 × 1.5m, 토사", "개소", [("미니굴삭기+오거", "", "일", 0.083, "E", "미니굴삭기+오거(운전원 포함)"), ("특별인부", "수직도 관리", "인", 0.05, "L", "특별인부"), ("보통인부", "", "인", 0.10, "L", "보통인부")], "1일 12개소 기준"),
    ("h3", "잔토처리", "상차·운반·처리", "m3", [("보통인부", "상차", "인", 0.05, "L", "보통인부"), ("운반·처리", "", "m3", 1, "E", "잔토 운반·처리")], ""),
    ("h4", "원형 종이거푸집 설치", "Φ600, 지표부", "개소", [("원형 종이거푸집", "", "개", 1, "M", "원형 종이거푸집"), ("형틀목공", "", "인", 0.05, "L", "형틀목공"), ("보통인부", "", "인", 0.03, "L", "보통인부")], ""),
    ("h5", "철근 가공조립", "원형 철근망", "ton", [("결속선", "", "ton", 1, "M", "결속선"), ("철근공", "", "인", 3.0, "L", "철근공"), ("보통인부", "", "인", 1.5, "L", "보통인부")], "현장가공, 스페이서 포함"),
    ("h6", "콘크리트 인력타설", "철근, 소규모", "m3", [("콘크리트공", "", "인", 0.15, "L", "콘크리트공"), ("보통인부", "", "인", 0.30, "L", "보통인부"), ("진동기 손료", "", "m3", 1, "E", "진동기·래머 손료")], "레미콘 직타"),
    ("h8", "앵커볼트 설치", "4-M20×600, 템플릿 고정", "조", [("앵커 템플릿", "", "조", 1, "M", "앵커 템플릿"), ("철골공", "", "인", 0.15, "L", "철골공"), ("보통인부", "", "인", 0.10, "L", "보통인부")], "볼트는 관급자재 포함"),
    ("h9", "무수축 그라우팅", "베이스플레이트 하부", "개소", [("무수축 그라우트", "", "포", 1, "M", "무수축 그라우트"), ("특별인부", "", "인", 0.08, "L", "특별인부"), ("보통인부", "", "인", 0.05, "L", "보통인부")], ""),
    ("h10", "동절기 기초 보양", "보온덮개+열풍기 3일", "개소", [("보온덮개", "손료", "m2", 2, "M", "보온덮개(손료)"), ("보통인부", "", "인", 0.05, "L", "보통인부"), ("열풍기·연료", "", "개소", 1, "E", "열풍기·연료(손료)")], "한중콘크리트 시방"),
    ("h11", "비가림시설 설치(관급자재)", "캔틸레버형 W2.4×H2.8", "m", [("설치 소모품", "", "m", 1, "M", "설치 소모품"), ("철골공", "", "인", 0.10, "L", "철골공"), ("특별인부", "", "인", 0.06, "L", "특별인부"), ("보통인부", "", "인", 0.10, "L", "보통인부"), ("카고크레인", "5ton", "일", 0.04, "E", "카고크레인(운전원 포함)"), ("고소작업차", "1ton", "일", 0.04, "E", "고소작업차(운전원 포함)")], "1일 25m 시공 기준"),
    ("h12", "낙수 배수구", "W300×D200 쇄석+부직포", "m", [("쇄석", "40mm", "m3", 0.06, "M", "쇄석"), ("부직포", "", "m2", 1.0, "M", "부직포"), ("보통인부", "", "인", 0.06, "L", "보통인부")], "황토 유실 방지"),
    ("h13", "황토포장 복구", "t=100, 고화재 혼합", "m2", [("황토포장재", "", "m2", 1, "M", "황토포장재"), ("특별인부", "", "인", 0.04, "L", "특별인부"), ("보통인부", "", "인", 0.08, "L", "보통인부"), ("다짐 손료", "", "m3", 0.1, "E", "진동기·래머 손료")], "기존 황토길과 동일 배합"),
    ("h14", "수목 전정(간섭가지)", "대교목, 고소작업", "주", [("조경공", "", "인", 0.30, "L", "조경공"), ("보통인부", "", "인", 0.30, "L", "보통인부"), ("고소작업차", "1ton", "일", 0.10, "E", "고소작업차(운전원 포함)"), ("잔재 처리", "", "주", 1, "E", "전정 잔재 처리")], "수형 유지, 과도전정 금지"),
    ("h15", "이동식 안전휀스", "H1.8, 설치·이동·해체", "m", [("안전휀스", "손료", "m", 1, "M", "이동식 안전휀스(손료)"), ("보통인부", "", "인", 0.02, "L", "보통인부")], ""),
    ("h16", "기존 난간 해체·재설치", "간섭구간", "m", [("설치 소모품", "", "m", 0.7, "M", "설치 소모품"), ("특별인부", "", "인", 0.05, "L", "특별인부"), ("보통인부", "", "인", 0.08, "L", "보통인부")], ""),
    ("h17", "기둥 위치 측량·규준틀", "", "개소", [("특별인부", "", "인", 0.02, "L", "특별인부"), ("보통인부", "", "인", 0.02, "L", "보통인부")], ""),
    ("h19", "공사안내판 설치", "우회안내 포함", "개", [("공사안내판", "", "개", 1, "M", "공사안내판"), ("보통인부", "", "인", 0.20, "L", "보통인부")], ""),
    ("h20", "현장 정리", "", "m", [("보통인부", "", "인", 0.01, "L", "보통인부")], ""),
    ("h21", "건설폐기물 처리", "혼합, 운반·처리", "ton", [("폐기물 처리", "", "ton", 1, "E", "건설폐기물 처리")], "올바로 등록업체"),
]
for i, (key, name, spec, unit, comps, note) in enumerate(hopyo, 1):
    put(ws, f"A{r}", f"제{i}호표  {name}", bold=True, fill=SUB_FILL)
    put(ws, f"B{r}", spec, fill=SUB_FILL)
    put(ws, f"C{r}", unit, align="center", fill=SUB_FILL)
    for col in "DEFGHIJ":
        put(ws, f"{col}{r}", None, fill=SUB_FILL)
    put(ws, f"K{r}", note, fill=SUB_FILL)
    r += 1
    first = r
    for (cn, cs, cu, qn, typ, ukey) in comps:
        put(ws, f"A{r}", "   " + cn)
        put(ws, f"B{r}", cs)
        put(ws, f"C{r}", cu, align="center")
        put(ws, f"D{r}", qn, fmt="0.000")
        uref = "=" + UP[ukey]
        for col in "EFGHIJ":
            put(ws, f"{col}{r}", None, fmt=NUM)
        if typ == "M":
            put(ws, f"E{r}", uref, fmt=NUM)
            put(ws, f"F{r}", f"=INT(D{r}*E{r})", fmt=NUM)
        elif typ == "L":
            put(ws, f"G{r}", uref, fmt=NUM)
            put(ws, f"H{r}", f"=INT(D{r}*G{r})", fmt=NUM)
        else:
            put(ws, f"I{r}", uref, fmt=NUM)
            put(ws, f"J{r}", f"=INT(D{r}*I{r})", fmt=NUM)
        put(ws, f"K{r}", "")
        r += 1
    last = r - 1
    put(ws, f"A{r}", "   계", bold=True, fill=TOT_FILL)
    for col in "BCDEGI":
        put(ws, f"{col}{r}", None, fill=TOT_FILL)
    put(ws, f"F{r}", f"=SUM(F{first}:F{last})", bold=True, fmt=NUM, fill=TOT_FILL)
    put(ws, f"H{r}", f"=SUM(H{first}:H{last})", bold=True, fmt=NUM, fill=TOT_FILL)
    put(ws, f"J{r}", f"=SUM(J{first}:J{last})", bold=True, fmt=NUM, fill=TOT_FILL)
    put(ws, f"K{r}", f"=F{r}+H{r}+J{r}", bold=True, fmt=NUM, fill=TOT_FILL)
    IL[key] = (i, r)
    r += 2

# =====================================================================
# 관급자재
# =====================================================================
ws = ws_gov
title(ws, "관급자재 산출표", 9, "발주기관이 조달청을 통해 직접 구매하여 시공사에 지급(부가세 포함 구매가)")
header(ws, 3, ["No", "품명", "규격", "단위", "수량", "단가(원)", "금액(원)", "구매 방법", "비고 / 확인사항"],
       [5, 26, 46, 7, 11, 13, 15, 22, 48])
gov = [
    ("비가림시설(캔틸레버형 곡면 캐노피)",
     "W2,400×H2,800(유효고 2,500), 기둥 Φ139.8×4.5t 용융아연도금+우드무늬 전사, 곡면 암 □100×50×3.2t, 지붕 PC복층 8T(UV코팅), 처마홈통·앵커볼트(4-M20×600) 포함",
     "m", "canopy", OV.get("CAN", 600000), "조달청 다수공급자계약(MAS) 또는 우수조달제품 - 2단계 경쟁 / 3개사 이상 가격 비교",
     "예정 단가: 동종 캔틸레버 캐노피 유사사례 추정치. 제품 확정 전 나라장터 종합쇼핑몰 규격·단가 확인 및 구조계산서(풍속 26m/s, 적설 0.5kN/m²) 제출 조건"),
    ("레미콘", "25-24-15 (동절기 타설 시 AE·내한촉진제)", "m3", "g_con", 95000, "조달청 단가계약(레미콘 연간단가)", "서울권 조달단가 확인, 소량(1차 6m³ 미만) 할증 여부 확인"),
    ("이형철근", "SD400 D10·D13", "ton", "g_bar", 860000, "조달청 단가계약(철근)", "소량 구매 시 사급 전환 검토 가능"),
]
r = 4
for i, (n, s, u, qk, p, how, note) in enumerate(gov, 1):
    put(ws, f"A{r}", i, align="center", color=BLACK)
    put(ws, f"B{r}", n, wrap=True)
    put(ws, f"C{r}", s, wrap=True)
    put(ws, f"D{r}", u, align="center")
    put(ws, f"E{r}", "=" + QQ(qk), fmt=NUM3 if u == "ton" else NUM2)
    put(ws, f"F{r}", p, fmt=NUM, fill=KEY_FILL)
    put(ws, f"G{r}", f"=INT(E{r}*F{r})", fmt=NUM)
    put(ws, f"H{r}", how, wrap=True)
    put(ws, f"I{r}", note, wrap=True)
    ws.row_dimensions[r].height = 62 if i == 1 else 32
    r += 1
put(ws, f"B{r}", "관급자재 합계", bold=True, fill=TOT_FILL)
for col in "ACDEFHI":
    put(ws, f"{col}{r}", None, fill=TOT_FILL)
put(ws, f"G{r}", f"=SUM(G4:G{r-1})", bold=True, fmt=NUM, fill=TOT_FILL)
GOV_TOTAL = f"관급자재!$G${r}"
ws.cell(row=4, column=6).comment = Comment("비가림시설 단가는 실견적이 아닌 추정치입니다. 나라장터 종합쇼핑몰 동등규격 제품 3개 이상 단가를 비교해 확정하십시오.", "설계")
put(ws, f"A{r+2}", "※ 관급자재는 공사 도급액과 분리하여 발주기관이 직접 구매합니다(중소기업제품 공사용자재 직접구매 제도 취지 반영).", border=False, color="404040")
put(ws, f"A{r+3}", "※ 관급자재 납품 지연 = 공기 지연 → 계약 즉시 구매요청, 납품기한은 기초 양생 완료일(+7일)로 설정 권장.", border=False, color="404040")

# =====================================================================
# 공사내역서
# =====================================================================
ws = ws_bq
title(ws, "공 사 내 역 서", 14, "단가 = 일위대가 연동, 수량 = 수량산출서 연동 (금액은 원 미만 절사)")
header(ws, 3, ["공종", "품명", "규격", "단위", "수량", "재료비 단가", "재료비 금액", "노무비 단가", "노무비 금액",
               "경비 단가", "경비 금액", "합계 단가", "합계 금액", "비고"],
       [6, 28, 26, 6, 10, 11, 13, 11, 13, 11, 13, 11, 14, 18])
bq = [
    ("1", "공통 가설공사", [
        ("기둥 위치 측량·규준틀", "", "개소", "survey", "h17"),
        ("이동식 안전휀스", "H1.8, 구간 순차", "m", "fence", "h15"),
        ("공사안내판 설치", "우회안내 포함", "개", "sign", "h19"),
        ("현장 정리", "", "m", "clean", "h20"),
    ]),
    ("2", "토공사", [
        ("근계·지장물 확인 인력 선굴착", "0.7×0.7×0.6m", "개소", "pre", "h1"),
        ("오거 천공", "Φ600×1.5m", "개소", "auger", "h2"),
        ("잔토처리", "상차·운반·처리", "m3", "soil", "h3"),
    ]),
    ("3", "기초 철근콘크리트공사", [
        ("원형 종이거푸집 설치", "Φ600, 지표부", "개소", "form", "h4"),
        ("철근 가공조립", "관급 철근", "ton", "rebar", "h5"),
        ("콘크리트 인력타설", "관급 레미콘", "m3", "con", "h6"),
        ("앵커볼트 설치", "4-M20×600", "조", "anchor", "h8"),
        ("무수축 그라우팅", "", "개소", "grout", "h9"),
        ("동절기 기초 보양", "보온덮개+열풍기", "개소", "winter", "h10"),
    ]),
    ("4", "비가림시설 설치공사", [
        ("비가림시설 설치", "관급자재, W2.4×H2.8", "m", "canopy", "h11"),
    ]),
    ("5", "배수 및 황토길 복구공사", [
        ("낙수 배수구", "쇄석+부직포", "m", "drain", "h12"),
        ("황토포장 복구", "t=100", "m2", "hwang", "h13"),
    ]),
    ("6", "수목보호 및 기존시설 정비", [
        ("수목 전정(간섭가지)", "대교목", "주", "tree", "h14"),
        ("기존 난간 해체·재설치", "간섭구간", "m", "rail", "h16"),
    ]),
    ("7", "폐기물 처리", [
        ("건설폐기물 처리", "혼합", "ton", "waste", "h21"),
    ]),
]
r = 4
subrows = []
for code, gname, items in bq:
    put(ws, f"A{r}", code, bold=True, align="center", fill=SUB_FILL)
    put(ws, f"B{r}", gname, bold=True, fill=SUB_FILL)
    for col in "CDEFGHIJKLMN":
        put(ws, f"{col}{r}", None, fill=SUB_FILL)
    r += 1
    first = r
    for (n, s, u, qk, hk) in items:
        hno, hrow = IL[hk]
        put(ws, f"A{r}", "", align="center")
        put(ws, f"B{r}", n)
        put(ws, f"C{r}", s)
        put(ws, f"D{r}", u, align="center")
        put(ws, f"E{r}", f"=ROUND({QQ(qk)},{3 if u == 'ton' else 2})", fmt=NUM3 if u == "ton" else NUM2)
        put(ws, f"F{r}", f"=일위대가!$F${hrow}", fmt=NUM)
        put(ws, f"G{r}", f"=INT(E{r}*F{r})", fmt=NUM)
        put(ws, f"H{r}", f"=일위대가!$H${hrow}", fmt=NUM)
        put(ws, f"I{r}", f"=INT(E{r}*H{r})", fmt=NUM)
        put(ws, f"J{r}", f"=일위대가!$J${hrow}", fmt=NUM)
        put(ws, f"K{r}", f"=INT(E{r}*J{r})", fmt=NUM)
        put(ws, f"L{r}", f"=F{r}+H{r}+J{r}", fmt=NUM)
        put(ws, f"M{r}", f"=G{r}+I{r}+K{r}", fmt=NUM)
        put(ws, f"N{r}", f"제{hno}호표")
        r += 1
    last = r - 1
    put(ws, f"B{r}", f"[소계] {gname}", bold=True, fill=TOT_FILL)
    for col in "ACDEFHJLN":
        put(ws, f"{col}{r}", None, fill=TOT_FILL)
    for col in "GIKM":
        put(ws, f"{col}{r}", f"=SUM({col}{first}:{col}{last})", bold=True, fmt=NUM, fill=TOT_FILL)
    subrows.append(r)
    r += 1
put(ws, f"B{r}", "직 접 공 사 비  합 계", bold=True, fill=HDR_FILL)
for col in "ACDEFHJLN":
    put(ws, f"{col}{r}", None, fill=HDR_FILL)
for col in "GIKM":
    put(ws, f"{col}{r}", "=" + "+".join(f"{col}{x}" for x in subrows), bold=True, fmt=NUM, fill=HDR_FILL)
BQ_TOT = r
ws.freeze_panes = "C4"

# =====================================================================
# 원가계산서
# =====================================================================
ws = ws_cost
title(ws, "공 사 원 가 계 산 서", 5, "용마폭포공원 비가림막 설치공사 / 2026.12. 작성")
header(ws, 3, ["비목", "구분", "금액(원)", "산출 근거", "요율"], [12, 30, 18, 46, 11])
C = {}
r = 4


def crow(key, g, name, formula, basis, rate=None, bold=False, fill=None):
    global r
    put(ws, f"A{r}", g, bold=bold, align="center", fill=fill)
    put(ws, f"B{r}", name, bold=bold, fill=fill)
    put(ws, f"C{r}", formula, bold=bold, fmt=NUM, fill=fill)
    put(ws, f"D{r}", basis, fill=fill)
    put(ws, f"E{r}", ("=" + RATE[rate]) if rate else None, fmt=PCT, fill=fill)
    C[key] = f"C{r}"
    r += 1


crow("mat_d", "재료비", "직접재료비", f"=공사내역서!G{BQ_TOT}", "공사내역서 재료비 합계")
crow("mat_i", "재료비", "간접재료비", 0, "해당 없음")
crow("mat", "재료비", "[소계]", f"=C4+C5", "", bold=True, fill=SUB_FILL)
crow("lab_d", "노무비", "직접노무비", f"=공사내역서!I{BQ_TOT}", "공사내역서 노무비 합계")
crow("lab_i", "노무비", "간접노무비", "=INT(C7*E8)", "직접노무비 × 요율", "간접노무비")
crow("lab", "노무비", "[소계]", "=C7+C8", "", bold=True, fill=SUB_FILL)
crow("exp_d", "경비", "직접경비(기계경비 등)", f"=공사내역서!K{BQ_TOT}", "공사내역서 경비 합계")
crow("sanjae", "경비", "산재보험료", "=INT(C9*E11)", "노무비 × 요율", "산재보험료")
crow("goyong", "경비", "고용보험료", "=INT(C9*E12)", "노무비 × 요율", "고용보험료")
crow("health", "경비", "국민건강보험료", "=INT(C7*E13)", "직접노무비 × 요율", "국민건강보험료")
crow("ltc", "경비", "노인장기요양보험료", "=INT(C13*E14)", "건강보험료 × 요율", "노인장기요양보험료")
crow("pension", "경비", "국민연금보험료", "=INT(C7*E15)", "직접노무비 × 요율", "국민연금보험료")
crow("retire", "경비", "퇴직공제부금비", "=INT(C7*E16)", "직접노무비 × 요율", "퇴직공제부금비")
crow("safety", "경비", "산업안전보건관리비",
     f"=INT(MIN((C6+C7+{GOV_TOTAL})*E17,(C6+C7)*E17*1.2))",
     "(재료비+직노+관급) × 요율, (재료비+직노)×요율×1.2 한도", "산업안전보건관리비")
crow("env", "경비", "환경보전비", "=INT((C6+C7+C10)*E18)", "직접공사비 × 요율", "환경보전비")
crow("etc", "경비", "기타경비", "=INT((C6+C9)*E19)", "(재료비+노무비) × 요율", "기타경비")
crow("subg", "경비", "하도급대금지급보증서 발급수수료", "=INT((C6+C7+C10)*E20)", "직접공사비 × 요율", "하도급대금지급보증서 발급수수료")
crow("machg", "경비", "건설기계대여대금 지급보증서 발급수수료", "=INT((C6+C7+C10)*E21)", "직접공사비 × 요율", "건설기계대여대금 지급보증서 발급수수료")
crow("exp", "경비", "[소계]", "=SUM(C10:C21)", "", bold=True, fill=SUB_FILL)
crow("net", "순공사원가", "재료비+노무비+경비", "=C6+C9+C22", "", bold=True, fill=SUB_FILL)
crow("gm", "일반관리비", "일반관리비", "=INT(C23*E24)", "순공사원가 × 요율", "일반관리비")
crow("profit", "이윤", "이윤", "=INT((C9+C22+C24)*E25)", "(노무비+경비+일반관리비) × 요율", "이윤")
crow("total", "총원가", "총원가", "=C23+C24+C25", "", bold=True, fill=SUB_FILL)
crow("supply", "공급가액", "공급가액", "=ROUNDDOWN(C26,-3)", "천원 미만 절사", bold=True)
crow("vat", "부가세", "부가가치세", "=INT(C27*E28)", "공급가액 × 요율", "부가가치세")
crow("contract", "도급액", "도급공사비", "=C27+C28", "", bold=True, fill=TOT_FILL)
crow("gov", "관급자재", "관급자재비", f"={GOV_TOTAL}", "관급자재 산출표", bold=False)
crow("all", "총공사비", "도급공사비 + 관급자재비", "=C29+C30", "", bold=True, fill=TOT_FILL)
assert C["contract"] == "C29" and C["all"] == "C31" and C["safety"] == "C17"

# =====================================================================
# 사업비총괄
# =====================================================================
ws = ws_sum
title(ws, "사 업 비  총 괄 표", 4, "용마폭포공원 비가림막 설치사업 (특별교부세)")
header(ws, 3, ["구분", "금액(원)", "구성비", "비고"], [34, 18, 10, 62])
S = {}
r = 4


def srow(key, name, formula, note, bold=False, fill=None, pct=True):
    global r
    put(ws, f"A{r}", name, bold=bold, fill=fill)
    put(ws, f"B{r}", formula, bold=bold, fmt=NUM, fill=fill)
    put(ws, f"C{r}", f"=IF($B$10=0,0,B{r}/$B$10)" if pct else None, fmt="0.0%", fill=fill)
    put(ws, f"D{r}", note, wrap=True, fill=fill)
    S[key] = f"B{r}"
    r += 1


srow("c", "1. 도급공사비(사급, 부가세 포함)", "=원가계산서!C29", "원가계산서 - 기초·설치·복구 등 시공")
srow("g", "2. 관급자재비", "=원가계산서!C30", "비가림시설 본체·레미콘·철근 (조달청 구매)")
srow("w", "   총공사비 (1+2)", "=B4+B5", "", bold=True, fill=SUB_FILL)
srow("d", "3. 구조계산·실시설계 검토비", 3000000, "구조기술사 구조계산서(KDS 41) 및 도면 검토 - 견적 확인")
srow("a", "4. 시설부대비", f"=INT(B6*{RATE['시설부대비']})", "감독·준공검사·공사안내 홍보 등")
srow("x", "   (예비) 설계변경·물가변동 대비", f"=ROUNDDOWN(B6*{OV.get('RES', 0.03)},-3)", "총공사비의 3% 내외 - 수목·지장물 등 현장 불확실성 대응")
srow("T", "총 사 업 비", "=B6+B7+B8+B9", "", bold=True, fill=TOT_FILL)
assert S["T"] == "B10"
r += 1
put(ws, f"A{r}", "예산 대비 검토", bold=True, fill=HDR_FILL, align="center")
put(ws, f"B{r}", "금액(원)", bold=True, fill=HDR_FILL, align="center")
put(ws, f"C{r}", "", fill=HDR_FILL)
put(ws, f"D{r}", "비고", bold=True, fill=HDR_FILL, align="center")
r += 1
b0 = r
put(ws, f"A{r}", "특별교부세 확보액"); put(ws, f"B{r}", 500000000, fmt=NUM, fill=KEY_FILL); put(ws, f"C{r}", None); put(ws, f"D{r}", "사업계획 보고서('26.11.25.) 사업비"); r += 1
put(ws, f"A{r}", "본 사업 배정 목표액"); put(ws, f"B{r}", 250000000, fmt=NUM, fill=KEY_FILL); put(ws, f"C{r}", None); put(ws, f"D{r}", "보고서상 집행잔액 250백만원 용도변경 예정 → 본 사업 250백만원 이내"); r += 1
put(ws, f"A{r}", "목표액 대비 여유(+)/초과(-)"); put(ws, f"B{r}", f"=B{b0+1}-B10", fmt=NUM, bold=True); put(ws, f"C{r}", f"=IF(B{b0+1}=0,0,B10/B{b0+1})", fmt="0.0%"); put(ws, f"D{r}", "C열 = 목표액 대비 총사업비 비율"); r += 1
put(ws, f"A{r}", "교부액 대비 집행잔액(설계 기준)"); put(ws, f"B{r}", f"=B{b0}-B10", fmt=NUM, bold=True); put(ws, f"C{r}", None); put(ws, f"D{r}", "2027년 용도변경 대상 금액(설계가 기준)"); r += 1
put(ws, f"A{r}", "예상 실집행액(낙찰률 반영)"); put(ws, f"B{r}", f"=INT(B4*{RATE['예상 낙찰률(적격심사)']})+B5+B7+B8", fmt=NUM); put(ws, f"C{r}", None); put(ws, f"D{r}", "도급액 × 예상 낙찰률 + 관급 + 설계검토 + 부대비 (예비비 미사용 가정)", wrap=True); r += 1
put(ws, f"A{r}", "예상 집행잔액(낙찰 후)"); put(ws, f"B{r}", f"=B{b0}-B{r-1}", fmt=NUM, bold=True); put(ws, f"C{r}", None); put(ws, f"D{r}", "용도변경 신청 시 참고"); r += 1
ws.column_dimensions["A"].width = 34

# =====================================================================
# 설계검토서 (최고 수준 설계·적산 원칙 적용 검토)
# =====================================================================
ws = ws_rev
title(ws, "설계 검토서 - 최고 수준 설계·적산 원칙 적용", 4)
ws.column_dimensions["A"].width = 5
ws.column_dimensions["B"].width = 30
ws.column_dimensions["C"].width = 70
ws.column_dimensions["D"].width = 40
r = 3


def sec(t):
    global r
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    put(ws, f"A{r}", t, bold=True, fill=HDR_FILL, size=11)
    r += 1


def line(no, a, b, c=""):
    global r
    put(ws, f"A{r}", no, align="center", color=BLACK)
    put(ws, f"B{r}", a, bold=True, wrap=True)
    put(ws, f"C{r}", b, wrap=True)
    put(ws, f"D{r}", c, wrap=True)
    ws.row_dimensions[r].height = max(30, 15 * (len(b) // 46 + 1))
    r += 1


sec("Ⅰ. 사업 개요")
line("1", "위치 / 규모", "서울 중랑구 면목동 산1-4 용마폭포공원 황토길, 설치연장 L=250m", "사업계획 보고('26.11.25.)")
line("2", "사업기간", "발주 '26.12. → 기초 '27.1.~2. → 설치 '27.2.~3. → 준공 '27.3.", "동절기 시공(이용 비수기)")
line("3", "재원", "특별교부세 500백만원 중 본 사업 250백만원 이내, 잔액 '27년 용도변경", "")
line("4", "설치 형식(안)", "편측 기둥 캔틸레버형 곡면 캐노피, 지붕 폭 2.4m, 높이 2.8m(유효 2.5m), 기둥 @3.0m 85개소, 원형 천공기초 Φ600×1.5m", "조성 이미지와 동일 형식")

sec("Ⅱ. 우수 설계·적산 실무 원칙과 본 설계 반영")
line("1", "현장 우선(수목·지장물)", "버즘나무 등 대교목 근계 보호를 위해 기둥 위치를 수목 근원부에서 1.5m 이상 이격, 기초는 인력굴착, Φ50mm 이상 뿌리 절단 금지. 기초는 굴착면적이 작은 원형 천공기초(Φ600)로 하고, 천공 전 85개소 전부 인력 선굴착으로 뿌리·가로등 케이블을 확인.", "수량산출서 '설계조건' / 제1·18호표")
line("2", "경관 조화(지연 사유 해소)", "편측 캔틸레버로 반대편 수관(樹冠)을 열어 폐쇄감 최소화, 우드톤 전사도장 기둥 + 브론즈/투명 PC로 기존 목재 난간·숲 경관과 일치. 디자인 재협의 시 비교안(Ⅲ) 제시.", "민원·경관 협의용")
line("3", "이용자 안전·편의", "맨발 황토길 특성상 베이스플레이트·앵커를 지반고 이하 150mm 매립 후 황토 복토(걸림·찔림 방지), 기둥 모서리 라운드, 유효높이 2.5m 확보.", "도면 S-03, S-04")
line("4", "빗물 처리", "지붕 경사를 바깥쪽으로 두고 처마 낙수선에 쇄석 배수구(W300) 설치 → 황토 유실·질척임 방지. 낙엽 퇴적 대비 지붕 경사 5% 이상, 홈통 청소구 설치.", "제12호표")
line("5", "구조 안전", "KDS 41 12 00 하중기준: 서울 기본풍속 26m/s, 지상적설하중 0.5kN/m² 적용 구조계산서를 관급자재 납품 조건으로 요구. 캔틸레버 전도·수평저항 검토로 천공기초 규격(Φ600×1.5m) 최종 확정.", "구조계산 검토비 별도 계상")
line("6", "관급자재 분리(예산 절감)", "제품(비가림시설)·레미콘·철근을 관급으로 분리 → 도급액에 대한 일반관리비·이윤 중복 계상 방지, 조달청 계약단가 적용으로 가격 투명성 확보.", "관급자재 시트")
line("7", "동절기 시공 리스크", "1~2월 기초 타설 시 한중콘크리트(AE·내한촉진제, 보온양생 3일) 적용, 일평균기온 4℃ 이하 시 타설 계획 승인. 가능하면 계약 직후 12월 중 기초 선시공 → 보양비(제10호표) 감액.", "동절기 보양 85개소 계상")
line("8", "이용 불편 최소화(민원)", "50m 단위 5개 구간 순차 시공, 이동식 안전휀스로 공사구간만 통제하고 우회안내판 4개소 설치.", "도면 S-02")
line("9", "단가 적정성", "노임은 공표 시중노임, 자재는 조달청 가격 → 물가정보지 2종 중 낮은 가격, 장비는 임대 견적 3개사 비교. 품은 표준품셈 준용, 근거를 일위대가에 명시.", "단가산출 시트")
line("10", "유지관리(LCC)", "강재 용융아연도금(부식 방지) + PC판 UV코팅(황변 방지, 10년 이상), 볼트 체결식으로 PC판 부분 교체 가능하게 설계. 하자담보 기간 내 연 2회 점검 조건 부여.", "")
line("12", "기초 형식 VE", "독립기초(0.8×0.8×0.9m, 굴착 1.4m²/개소) 대신 원형 천공기초(Φ600, 굴착 0.28m²/개소) 채택 → 뿌리 훼손 면적 80% 감소, 거푸집·되메우기 생략, 동절기 노출 콘크리트 최소화, 공기 단축.", "도면 S-05")
line("11", "투명성·추적성", "모든 수량은 산식으로, 모든 단가는 출처로 연결(셀 연동). 요율·단가 변경 시 전체 자동 재계산.", "엑셀 수식 연동")

sec("Ⅲ. 형식 비교(VE) - 디자인 재협의 자료")
put(ws, f"A{r}", "", fill=SUB_FILL); put(ws, f"B{r}", "대안", bold=True, fill=SUB_FILL); put(ws, f"C{r}", "특징 / 장단점", bold=True, fill=SUB_FILL); put(ws, f"D{r}", "개략 공사비 지수 / 평가", bold=True, fill=SUB_FILL); r += 1
line("A", "편측 캔틸레버 곡면 캐노피(PC) ★채택", "기둥 85개, 수목 근계 간섭 최소, 개방감 우수, 조성 이미지와 일치. 캔틸레버로 기초가 다소 커짐.", "100 / 경관·수목·민원 모두 우수")
line("B", "양측 기둥 아치형 터널(PC)", "구조적으로 유리하나 기둥 170개로 수목 근계 간섭·폐쇄감 큼, 공사기간 증가.", "약 125 / 비권장")
line("C", "막구조(PVDF 텐트)", "경관 우수하나 단가 높고 오염·장력 재조정 등 유지관리 부담.", "약 140 / 예산 초과 우려")
line("D", "목재 퍼골라 + PC", "친환경 외관, 목재 부식·뒤틀림으로 유지관리비 증가(LCC 불리).", "약 110 / LCC 불리")

sec("Ⅳ. 발주 전 확인 체크리스트")
checks = [
    ("공원조성계획", "도시공원법상 공원시설(휴양·편익시설) 설치에 따른 조성계획 변경·경미한 변경 해당 여부 확인"),
    ("계약심사·일상감사", "자치구 계약심사 대상 금액 해당 여부 확인 후 내역서 상정"),
    ("관급자재 확정", "나라장터 종합쇼핑몰 동등규격 제품 3개 이상 비교 → 단가·제작기간(통상 4~6주) 확인"),
    ("현장 측량", "기둥 85개소 위치 측량 → 수목 간섭 시 경간 2.4~3.0m 범위 조정, 수량 재산출"),
    ("노임·요율 갱신", "공고일 기준 공표노임, 고시 요율(노란 셀)로 갱신"),
    ("구조계산서", "제품사 구조계산서(풍·적설) 검토 후 기초 규격 확정"),
    ("디자인 협의", "Ⅲ. 형식 비교표와 도면을 협의자료로 활용('26.11. 재협의 사항)"),
]
for i, (a, b) in enumerate(checks, 1):
    line(str(i), a, b, "□ 확인")

if SCN:
    sec("Ⅴ. 사업비 시나리오(VE) 비교 - 목표 250백만원 대비")
    hdrs = ["", "시나리오", "조건", "총사업비(원) / 목표 대비"]
    for i, h in enumerate(hdrs, 1):
        put(ws, f"{CL(i)}{r}", h, bold=True, fill=SUB_FILL)
    r += 1
    for i, sc in enumerate(SCN, 1):
        line(str(i), sc["name"], sc["cond"], f"{sc['total']:,.0f}원 / {sc['diff']:+,.0f}원")
    put(ws, f"B{r}", "※ 위 금액은 본 엑셀 모델에 각 조건을 넣어 산출한 값(고정값)입니다. 입력값을 바꾸면 사업비총괄 시트가 갱신됩니다.", border=False, color="595959")
    r += 2
sec("Ⅵ. 유의사항")
line("※", "단가의 성격", "본 내역의 노임·자재·장비·관급자재 단가는 2026년 12월 작성 시점의 추정치이며 공식 견적·공표가가 아닙니다. 노란 셀을 최신 공표가·견적으로 교체하면 전체 금액이 자동 재계산됩니다.", "")

# =====================================================================
# 표지
# =====================================================================
ws = ws_cover
ws.column_dimensions["A"].width = 6
ws.column_dimensions["B"].width = 26
ws.column_dimensions["C"].width = 48
ws.merge_cells("B4:C4")
c = ws["B4"]; c.value = "용마폭포공원 비가림막 설치공사"; c.font = f(True, BLACK, 22); c.alignment = Alignment(horizontal="center")
ws.merge_cells("B6:C6")
c = ws["B6"]; c.value = "설계내역서 (원가계산서 · 관급자재 · 일위대가 · 수량산출)"; c.font = f(False, "404040", 13); c.alignment = Alignment(horizontal="center")
rows = [
    ("위치", "서울 중랑구 면목동 산1-4 (용마폭포공원 황토길)"),
    ("규모", "비가림시설 L=250m (캔틸레버형, W2.4m×H2.8m), 기초 85개소"),
    ("공사기간", "2027. 1. ~ 2027. 3. (동절기, 이용 비수기)"),
    ("재원", "특별교부세"),
    ("총공사비", "=원가계산서!C31"),
    ("  - 도급공사비", "=원가계산서!C29"),
    ("  - 관급자재비", "=원가계산서!C30"),
    ("총사업비", "=사업비총괄!B10"),
    ("작성일", "2026. 12."),
]
rr = 9
for a, b in rows:
    put(ws, f"B{rr}", a, bold=True, fill=HDR_FILL)
    if isinstance(b, str) and b.startswith("="):
        put(ws, f"C{rr}", b, fmt='#,##0"원"', bold=True)
    else:
        put(ws, f"C{rr}", b)
    ws.row_dimensions[rr].height = 22
    rr += 1
ws[f"B{rr+1}"].value = "범례: 파란 글씨=입력값 / 검정=계산식 / 초록=타 시트 연동 / 노란 바탕=발주 전 재확인할 단가·요율"
ws[f"B{rr+1}"].font = f(False, "595959", 9)
ws[f"B{rr+2}"].value = "※ 단가·요율은 작성 시점 추정치이며 공식 견적이 아닙니다. 확정 전 공표가·조달청 단가로 교체하십시오."
ws[f"B{rr+2}"].font = f(False, "C00000", 9)

# 인쇄 설정
for w in wb.worksheets:
    w.sheet_view.showGridLines = False
    w.page_setup.orientation = "landscape"
    w.page_setup.paperSize = w.PAPERSIZE_A4
    w.page_setup.fitToWidth = 1
    w.page_setup.fitToHeight = 0
    w.sheet_properties.pageSetUpPr.fitToPage = True
    w.print_options.horizontalCentered = True

wb.save(OUT)
print("saved", OUT)

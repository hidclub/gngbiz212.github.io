# -*- coding: utf-8 -*-
"""용마폭포공원 비가림막 설치공사 - 설계도면 (A3, PDF)"""
import sys, math
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager as fm
from matplotlib.backends.backend_pdf import PdfPages
from matplotlib.patches import Rectangle, Circle, Polygon, FancyBboxPatch
import numpy as np

fm.fontManager.addfont("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc")
plt.rcParams["font.family"] = "WenQuanYi Zen Hei"
plt.rcParams["pdf.fonttype"] = 42
OUT = sys.argv[1]
PNG = sys.argv[2] if len(sys.argv) > 2 else None
W, H = 420, 297  # A3 mm
PROJECT = "용마폭포공원 비가림막 설치공사"
LW = 0.6


def sheet(no, name, scale):
    fig = plt.figure(figsize=(W / 25.4, H / 25.4))
    bg = fig.add_axes([0, 0, 1, 1])
    bg.set_xlim(0, W); bg.set_ylim(0, H); bg.axis("off")
    bg.add_patch(Rectangle((10, 10), W - 20, H - 20, fill=False, lw=1.2))
    # title block
    x0, y0, tw, th = W - 10 - 150, 10, 150, 34
    bg.add_patch(Rectangle((x0, y0), tw, th, fill=False, lw=1.0))
    for yy in (y0 + 24, y0 + 14):
        bg.plot([x0, x0 + tw], [yy, yy], color="k", lw=0.5)
    bg.plot([x0 + 105, x0 + 105], [y0, y0 + 24], color="k", lw=0.5)
    bg.text(x0 + 3, y0 + 29, "사업명", fontsize=6, va="center")
    bg.text(x0 + 22, y0 + 29, PROJECT, fontsize=9.5, va="center", weight="bold")
    bg.text(x0 + 3, y0 + 19, "도면명", fontsize=6, va="center")
    bg.text(x0 + 22, y0 + 19, name, fontsize=10, va="center", weight="bold")
    bg.text(x0 + 3, y0 + 7, "축척", fontsize=6, va="center")
    bg.text(x0 + 22, y0 + 7, scale, fontsize=8, va="center")
    bg.text(x0 + 60, y0 + 7, "일자  2026. 12.", fontsize=8, va="center")
    bg.text(x0 + 108, y0 + 19, "도면번호", fontsize=6, va="center")
    bg.text(x0 + 127, y0 + 7, no, fontsize=14, va="center", ha="center", weight="bold")
    # 결재란
    bx = x0 - 60
    bg.add_patch(Rectangle((bx, y0), 60, th, fill=False, lw=1.0))
    for i, t in enumerate(["작성", "검토", "승인"]):
        bg.plot([bx + 20 * i, bx + 20 * i], [y0, y0 + th], color="k", lw=0.5)
        bg.text(bx + 10 + 20 * i, y0 + th - 4, t, fontsize=6.5, ha="center", va="center")
    bg.plot([bx, bx + 60], [y0 + th - 8, y0 + th - 8], color="k", lw=0.5)
    bg.text(20, 16, "※ 본 도면은 기본·실시설계 검토용이며, 기초 규격 및 부재 규격은 구조계산서(KDS 41) 확인 후 확정한다. 치수 단위: mm", fontsize=6.5, color="#444")
    return fig, bg


def view(fig, xp, yp, wp, hp, scale, x0, y0):
    """paper(mm) 위치에 실척 scale 뷰 생성: 실제 mm 좌표 사용"""
    ax = fig.add_axes([xp / W, yp / H, wp / W, hp / H])
    ax.set_xlim(x0, x0 + wp * scale)
    ax.set_ylim(y0, y0 + hp * scale)
    ax.set_aspect("equal")
    ax.axis("off")
    return ax


def dim(ax, p1, p2, off, text, fs=7, vertical=False):
    (x1, y1), (x2, y2) = p1, p2
    if not vertical:
        y = y1 + off
        ax.plot([x1, x1], [y1, y], color="#555", lw=0.4)
        ax.plot([x2, x2], [y2, y], color="#555", lw=0.4)
        ax.annotate("", (x1, y), (x2, y), arrowprops=dict(arrowstyle="<|-|>", lw=0.5, color="#333", mutation_scale=6))
        ax.text((x1 + x2) / 2, y, text, fontsize=fs, ha="center", va="bottom", color="#111")
    else:
        x = x1 + off
        ax.plot([x1, x], [y1, y1], color="#555", lw=0.4)
        ax.plot([x2, x], [y2, y2], color="#555", lw=0.4)
        ax.annotate("", (x, y1), (x, y2), arrowprops=dict(arrowstyle="<|-|>", lw=0.5, color="#333", mutation_scale=6))
        ax.text(x, (y1 + y2) / 2, text, fontsize=fs, ha="right", va="center", rotation=90, color="#111")


def note(ax, xy, txt, xytext, fs=7):
    ax.annotate(txt, xy, xytext, fontsize=fs, arrowprops=dict(arrowstyle="-", lw=0.4, color="#333"),
                va="center", bbox=dict(boxstyle="square,pad=0.15", fc="white", ec="none"))


def vtitle(bg, x, y, t, s):
    bg.text(x, y, t, fontsize=12, weight="bold")
    bg.plot([x, x + 8 * len(t) * 0.55 + 20], [y - 2, y - 2], color="k", lw=0.8)
    bg.text(x + 8 * len(t) * 0.55 + 24, y, s, fontsize=8, color="#333")


def roof_y(x):
    t = (x + 400) / 2400.0
    return 2800 + 300 * np.sin(np.pi * t) - 250 * t


pages = []

# ---------------------------------------------------------------- S-01
fig, bg = sheet("S-01", "도면목록 및 설계개요", "NONE")
bg.text(25, 270, "설 계 개 요", fontsize=16, weight="bold")
rows = [
    ("사 업 명", PROJECT),
    ("위    치", "서울 중랑구 면목동 산1-4 (용마폭포공원 황토길)"),
    ("규    모", "비가림시설 L=250m, 지붕 폭 2.4m, 높이 2.8m(유효 2.5m 이상)"),
    ("형    식", "편측 기둥 캔틸레버형 곡면 캐노피 (경간 @3.0m, 기둥 85개소)"),
    ("주요 자재", "기둥 Φ139.8×4.5t 용융아연도금+우드무늬 전사 / 지붕 PC 복층 8T UV코팅"),
    ("기    초", "원형 천공기초 Φ600×1,500 (fck 24MPa), 앵커 4-M20×600, 지반고 이하 매립"),
    ("부대공사", "낙수 배수구 W300(쇄석+부직포), 황토포장 복구, 간섭가지 전정, 난간 정비"),
    ("공사기간", "2027. 1. ~ 2027. 3. (동절기, 50m 단위 5개 구간 순차 시공)"),
    ("발주방식", "관급자재(비가림시설·레미콘·철근) 분리 구매 + 시공 도급"),
]
y = 255
for a, b in rows:
    bg.add_patch(Rectangle((25, y - 4), 32, 9, fc="#DDE6F0", ec="k", lw=0.5))
    bg.add_patch(Rectangle((57, y - 4), 150, 9, fc="white", ec="k", lw=0.5))
    bg.text(41, y + 0.5, a, fontsize=8, ha="center", va="center", weight="bold")
    bg.text(60, y + 0.5, b, fontsize=8, va="center")
    y -= 9
bg.text(25, 160, "설 계 기 준", fontsize=13, weight="bold")
crit = [
    "· 하중: KDS 41 12 00 건축구조기준 - 기본풍속 26m/s(서울), 지상적설하중 0.5kN/m², 고정하중(PC판·부재 자중)",
    "· 강재: KS D 3566 일반구조용 탄소강관(STK400), 용융아연도금 HDG 550g/m² 이상 후 전사도장",
    "· 콘크리트: 레미콘 25-24-15, 동절기(일평균 4℃ 이하) 한중콘크리트 시방 - AE제·내한촉진제, 보온양생 3일 이상",
    "· 수목보호: 기둥 위치는 수목 근원부에서 1.5m 이상 이격, 천공 전 인력 선굴착, Φ50mm 이상 뿌리 절단 금지",
    "· 이용자 안전: 베이스플레이트 지반고 -150 매립 후 황토 복토, 기둥 하부 돌출물 없음, 유효높이 2.5m 이상",
    "· 배수: 지붕 바깥쪽 경사(5% 이상), 처마 낙수선 하부 쇄석 배수구로 황토 유실 방지",
]
y = 150
for c in crit:
    bg.text(27, y, c, fontsize=7.8); y -= 8
bg.text(235, 270, "도 면 목 록", fontsize=16, weight="bold")
dl = [("S-01", "도면목록 및 설계개요", "NONE"), ("S-02", "개략 배치도 및 시공구간 계획", "1:1,000"),
      ("S-03", "표준 단면도", "1:30"), ("S-04", "정면도(표준 3경간)", "1:50"),
      ("S-05", "기초 상세도", "1:15"), ("S-06", "시공 공정계획표", "NONE")]
y = 255
for hdr in [("도면번호", 235, 25), ("도  면  명", 260, 100), ("축척", 360, 35)]:
    bg.add_patch(Rectangle((hdr[1], y - 4), hdr[2], 9, fc="#DDE6F0", ec="k", lw=0.5))
    bg.text(hdr[1] + hdr[2] / 2, y + 0.5, hdr[0], fontsize=8, ha="center", va="center", weight="bold")
for a, b, c in dl:
    y -= 9
    for (txt, x, w) in [(a, 235, 25), (b, 260, 100), (c, 360, 35)]:
        bg.add_patch(Rectangle((x, y - 4), w, 9, fc="white", ec="k", lw=0.5))
        bg.text(x + w / 2, y + 0.5, txt, fontsize=8, ha="center", va="center")
bg.text(235, 175, "범 례", fontsize=12, weight="bold")
bg.add_patch(Circle((240, 165), 1.6, fc="#6B4F3A", ec="k", lw=0.4)); bg.text(246, 165, "기둥(천공기초)", fontsize=7.5, va="center")
bg.add_patch(Circle((240, 157), 3.0, fc="#CFE3C4", ec="#4E7A3A", lw=0.5)); bg.text(246, 157, "기존 수목(보존)", fontsize=7.5, va="center")
bg.add_patch(Rectangle((236, 147), 8, 3, fc="#D9A066", ec="none")); bg.text(246, 148.5, "황토길", fontsize=7.5, va="center")
bg.add_patch(Rectangle((236, 139), 8, 3, fc="#C9D8E8", ec="#7a8fa6", lw=0.4)); bg.text(246, 140.5, "비가림 지붕(PC)", fontsize=7.5, va="center")
pages.append(fig)

# ---------------------------------------------------------------- S-02 배치도
fig, bg = sheet("S-02", "개략 배치도 및 시공구간 계획", "1:1,000 (A3)")
vtitle(bg, 25, 270, "개략 배치도", "S = 1:1,000")
ax = view(fig, 25, 105, 370, 155, 1000, -30000, -60000)
s = np.linspace(0, 250000, 2001)
# 완만한 곡선 노선
px = s
py = 18000 * np.sin(s / 250000 * 2 * np.pi * 0.75) * 0.9
dx = np.gradient(px); dy = np.gradient(py); nrm = np.hypot(dx, dy); nx, ny = -dy / nrm, dx / nrm
ax.fill(np.r_[px + nx * 900, (px - nx * 900)[::-1]], np.r_[py + ny * 900, (py - ny * 900)[::-1]], color="#D9A066", lw=0)
ax.fill(np.r_[px + nx * 1250, (px - nx * 1150)[::-1]], np.r_[py + ny * 1250, (py - ny * 1150)[::-1]], color="#C9D8E8", alpha=0.55, lw=0)
rng = np.random.default_rng(7)
for k in range(0, 250000, 9000):
    i = int(k / 250000 * 2000)
    for side in (-1, 1):
        off = side * rng.uniform(4500, 9000)
        ax.add_patch(Circle((px[i] + nx[i] * off, py[i] + ny[i] * off), rng.uniform(2500, 3600), fc="#CFE3C4", ec="#4E7A3A", lw=0.4, alpha=0.9))
for k in range(0, 85):
    sk = min(k * 3000, 250000)
    i = int(sk / 250000 * 2000)
    ax.add_patch(Circle((px[i] + nx[i] * 1350, py[i] + ny[i] * 1350), 450, fc="#6B4F3A", ec="none"))
zones = "ABCDE"
for z in range(6):
    sk = z * 50000
    i = min(int(sk / 250000 * 2000), 2000)
    ax.plot([px[i] - nx[i] * 4000, px[i] + nx[i] * 5000], [py[i] - ny[i] * 4000, py[i] + ny[i] * 5000], color="#C00000", lw=0.8, ls="--")
    ax.text(px[i] + nx[i] * 6500, py[i] + ny[i] * 6500, f"STA.{sk//1000}m", fontsize=6.5, ha="center", color="#C00000")
    if z < 5:
        j = int((sk + 25000) / 250000 * 2000)
        ax.text(px[j] - nx[j] * 7000, py[j] - ny[j] * 7000, f"{zones[z]}구간\n50m", fontsize=8, ha="center", va="center",
                weight="bold", bbox=dict(boxstyle="round,pad=0.3", fc="white", ec="#C00000", lw=0.6))
ax.annotate("시점", (px[0], py[0]), (px[0] - 14000, py[0] + 12000), fontsize=8, arrowprops=dict(arrowstyle="->", lw=0.5))
ax.annotate("종점", (px[-1], py[-1]), (px[-1] + 2000, py[-1] - 16000), fontsize=8, arrowprops=dict(arrowstyle="->", lw=0.5))
ax.annotate("N", (330000, 60000), (330000, 46000), fontsize=11, ha="center", weight="bold",
            arrowprops=dict(arrowstyle="-|>", lw=1, color="k"))
bg.text(25, 95, "시공구간 계획 및 유의사항", fontsize=11, weight="bold")
nt = [
    "1. 설치연장 L=250m, 기둥 표준간격 @3.0m(84경간, 기둥 85개소). 본 배치는 개략도이며 현장 측량 후 노선·기둥 위치를 확정한다.",
    "2. 수목 간섭 시 기둥 간격을 2.4~3.6m 범위에서 조정하고(구조계산 범위 내), 근원부 1.5m 이내에는 기둥을 두지 않는다.",
    "3. A~E 구간(각 50m)을 순차 시공하며, 시공 구간만 이동식 안전휀스(H1.8m)로 통제하고 나머지 구간은 이용을 유지한다.",
    "4. 구간 양단 및 주 출입부에 공사·우회 안내판 4개소를 설치한다.",
    "5. 장비(미니굴삭기+오거, 카고크레인 5ton) 진입 동선은 기존 포장 원로를 이용하고, 황토길·수목 근계 위 장비 주행을 금지한다.",
]
y = 86
for t in nt:
    bg.text(27, y, t, fontsize=7.6); y -= 8
pages.append(fig)

# ---------------------------------------------------------------- S-03 표준단면도
fig, bg = sheet("S-03", "표준 단면도", "1:30 (A3)")
vtitle(bg, 25, 270, "표준 단면도", "S = 1:30")
ax = view(fig, 30, 50, 250, 215, 30, -2300, -2200)
# 지반
ax.fill_between([-2300, 5000], -2200, 0, color="#EFE6D8", lw=0)
ax.plot([-2300, 5000], [0, 0], color="k", lw=0.8)
ax.add_patch(Rectangle((0, -100), 1800, 100, fc="#D9A066", ec="k", lw=0.4))  # 황토층
ax.text(900, -55, "황토포장 t=100", fontsize=6.5, ha="center", va="center")
# 기존 난간
ax.plot([-80, -80], [0, 1100], color="#555", lw=1.2); ax.plot([-80, -80], [1100, 1100])
ax.plot([-160, 20], [1100, 1100], color="#555", lw=2)
# 기초
ax.add_patch(Rectangle((-600, -1680), 600, 1500, fc="#BDBDBD", ec="k", lw=0.6, hatch="..."))
ax.add_patch(Rectangle((-450, -180), 300, 30, fc="#888", ec="k", lw=0.4))
ax.add_patch(Rectangle((-470, -150), 340, 20, fc="#333", ec="k", lw=0.4))
for bx in (-420, -180):
    ax.plot([bx, bx], [-750, -100], color="#222", lw=0.9)
# 기둥
ax.add_patch(Rectangle((-370, -130), 140, 2930, fc="#8B6A4E", ec="k", lw=0.6))
# 지붕·암
xs = np.linspace(-400, 2000, 200)
ax.plot(xs, roof_y(xs) + 40, color="#2F5D8A", lw=2.2)
ax.fill_between(xs, roof_y(xs) + 40, roof_y(xs) + 20, color="#C9D8E8")
ax.plot(xs, roof_y(xs) - 60, color="#5A4030", lw=3.2)
# 브레이스
ax.plot([-230, 900], [2150, roof_y(900) - 60], color="#5A4030", lw=2.0)
# 처마홈통
ax.add_patch(Rectangle((1960, roof_y(2000) - 90), 120, 110, fc="#888", ec="k", lw=0.4))
# 낙수 배수구
ax.add_patch(Rectangle((1900, -200), 300, 200, fc="#A7A7A7", ec="k", lw=0.5, hatch="oo"))
ax.plot([1900, 1900, 2200, 2200], [0, -210, -210, 0], color="#2E7D32", lw=0.8, ls="--")
# 이용자
ax.add_patch(Circle((900, 1560), 110, fc="none", ec="#777", lw=0.6))
ax.plot([900, 900], [1450, 800], color="#777", lw=0.6); ax.plot([900, 750], [800, 0], color="#777", lw=0.6); ax.plot([900, 1050], [800, 0], color="#777", lw=0.6)
ax.plot([750, 1050], [1250, 1250], color="#777", lw=0.6)
# 낙수 표시
for k in range(4):
    ax.plot([2050, 2050], [roof_y(2000) - 200 - k * 400, roof_y(2000) - 330 - k * 400], color="#3A7BD5", lw=0.6)
# 치수
dim(ax, (-400, 3200), (2000, 3200), 250, "2,400 (지붕 폭)")
dim(ax, (0, -100), (1800, -100), -650, "1,800 (황토길 유효폭)")
dim(ax, (-300, 0), (-300, 2800), -1300, "2,800", vertical=True)
dim(ax, (1800, 0), (1800, roof_y(1800) - 60), 900, "≥2,500 (유효높이)", vertical=True)
dim(ax, (-600, -1680), (0, -1680), -300, "Φ600")
dim(ax, (-600, -180), (-600, -1680), -500, "1,500", vertical=True)
# 주기
note(ax, (-300, 1700), "기둥 Φ139.8×4.5t (STK400)\n용융아연도금 + 우드무늬 전사", (-2250, 1900))
note(ax, (300, roof_y(300) + 35), "PC 복층판 8T (UV코팅, 브론즈)", (-1900, 3500))
note(ax, (500, roof_y(500) - 60), "곡면 캔틸레버 암 □100×50×3.2t", (2400, 3700))
note(ax, (400, 2569), "브레이스 □75×45×2.3t", (2400, 2300))
note(ax, (2020, roof_y(2000) - 40), "처마홈통 (청소구 포함)", (2400, 2900))
note(ax, (2050, -100), "낙수 배수구 W300×D200\n쇄석 40mm + 부직포 감싸기", (2500, -700))
note(ax, (-300, -140), "베이스플레이트 지반고 -150 매립\n무수축 그라우트 t30, 황토 복토", (-2250, -500))
note(ax, (-300, -1000), "원형 천공기초 Φ600×1,500\nfck 24MPa (상세 S-05)", (-2250, -1300))
note(ax, (-80, 900), "기존 난간 (간섭부 해체·재설치)", (-2250, 1100))
note(ax, (1300, -50), "기존 황토길", (2500, -1300))
ax.text(1000, roof_y(1000) + 280, "경사 ≥5% →", fontsize=7, color="#2F5D8A", ha="center", rotation=-6)
# 설명 패널
bg.text(295, 255, "단면 설계 요점", fontsize=11, weight="bold")
pts = ["① 편측 기둥 캔틸레버: 반대편 수관을 열어 개방감·경관 확보,",
       "    기둥 수를 양측식 대비 1/2로 줄여 근계 간섭 최소화",
       "② 지붕은 바깥쪽(황토길 반대편)으로 경사 → 낙수가 배수구로",
       "    떨어져 황토 유실·질척임 방지",
       "③ 유효높이 2.5m 이상, 기둥은 황토길 밖(난간 바깥)에 설치",
       "④ 베이스플레이트·앵커를 지반 아래 매립 → 맨발 이용자",
       "    걸림·찔림 방지",
       "⑤ 캔틸레버 전도모멘트는 천공기초 수평저항으로 지지",
       "    (구조계산서로 Φ·깊이 최종 확정)",
       "⑥ 낙엽(버즘나무) 퇴적 대비 지붕 경사 5% 이상, 홈통 청소구"]
y = 245
for p in pts:
    bg.text(297, y, p, fontsize=7.4); y -= 7.5
pages.append(fig)

# ---------------------------------------------------------------- S-04 정면도
fig, bg = sheet("S-04", "정면도(표준 3경간)", "1:50 (A3)")
vtitle(bg, 25, 270, "정면도 (황토길에서 기둥 방향으로 본 입면)", "S = 1:50")
ax = view(fig, 30, 60, 370, 200, 50, -1500, -2300)
ax.fill_between([-1500, 17000], -2300, 0, color="#EFE6D8", lw=0)
ax.plot([-1500, 17000], [0, 0], color="k", lw=0.8)
cols = [0, 3000, 6000, 9000]
ax.add_patch(Rectangle((-800, 2560), 10600, 380, fc="#C9D8E8", ec="#2F5D8A", lw=0.8))
for xx in np.arange(-800, 9800, 1000):
    ax.plot([xx, xx], [2560, 2940], color="#7a8fa6", lw=0.4)
ax.plot([-800, 9800], [2560, 2560], color="#5A4030", lw=2.4)
ax.plot([-800, 9800], [2940, 2940], color="#5A4030", lw=1.6)
for c in cols:
    ax.add_patch(Rectangle((c - 70, -130), 140, 2700, fc="#8B6A4E", ec="k", lw=0.5))
    ax.add_patch(Rectangle((c - 300, -1680), 600, 1500, fc="none", ec="#555", lw=0.5, ls="--"))
    ax.plot([c - 70, c - 450], [2150, 2560], color="#5A4030", lw=1.3)
    ax.plot([c + 70, c + 450], [2150, 2560], color="#5A4030", lw=1.3)
ax.plot([-800, 9800], [1100, 1100], color="#555", lw=1.8)
for xx in np.arange(-600, 9800, 1500):
    ax.plot([xx, xx], [0, 1100], color="#555", lw=0.8)
for i in range(3):
    dim(ax, (cols[i], 2940), (cols[i + 1], 2940), 400, "3,000 (표준 경간)")
dim(ax, (-800, 0), (-800, 2940), -500, "2,800~2,940", vertical=True)
dim(ax, (-800, -1680), (-800, 0), -300, "1,680", vertical=True)
note(ax, (4500, 2750), "PC 복층판 8T, 폭 1,000 분할 (부분 교체 가능)", (10500, 3800))
note(ax, (6000, 1500), "기둥 Φ139.8 @3,000 (수목 간섭 시 2,400~3,600 조정)", (10500, 1700))
note(ax, (3000, -900), "원형 천공기초 Φ600×1,500 (점선)", (10500, -900))
note(ax, (7500, 1100), "기존 난간 (유지)", (10500, 700))
note(ax, (3450, 2380), "가새 브레이스 (종방향 안정)", (10500, 2700))
note(ax, (9800, 2560), "처마 측 종보 □100×50×3.2t", (10500, 3300))
bg.text(30, 50, "※ 종방향 수평력(풍하중)은 가새 브레이스와 종보 연속으로 지지하며, 구간 단부(STA.0, 250m)에는 단부 보강 가새를 추가한다.", fontsize=7.6)
pages.append(fig)

# ---------------------------------------------------------------- S-05 기초 상세
fig, bg = sheet("S-05", "기초 상세도", "1:15 (A3)")
vtitle(bg, 25, 270, "기초 단면 상세", "S = 1:15")
ax = view(fig, 30, 55, 180, 205, 15, -1200, -1900)
ax.fill_between([-1200, 1500], -1900, 0, color="#EFE6D8", lw=0)
ax.plot([-1200, 1500], [0, 0], color="k", lw=0.8)
ax.add_patch(Rectangle((-300, -1680), 600, 1500, fc="#D0D0D0", ec="k", lw=0.7))
ax.add_patch(Rectangle((-300, -680), 600, 500, fc="none", ec="#8a6d3b", lw=0.8, ls="-."))
for xx in (-225, 0, 225):
    ax.plot([xx, xx], [-1605, -255], color="#B71C1C", lw=1.0)
for yy in np.arange(-1600, -250, 150):
    ax.plot([-225, 225], [yy, yy], color="#B71C1C", lw=0.5)
for xx in (-110, 110):
    ax.plot([xx, xx], [-780, -110], color="#111", lw=1.4)
    ax.plot([xx, xx + 60], [-780, -780], color="#111", lw=1.4)
ax.add_patch(Rectangle((-150, -180), 300, 30, fc="#999", ec="k", lw=0.4))
ax.add_patch(Rectangle((-160, -150), 320, 20, fc="#333", ec="k", lw=0.4))
ax.add_patch(Rectangle((-70, -130), 140, 900, fc="#8B6A4E", ec="k", lw=0.6))
ax.add_patch(Rectangle((-300, -150), 600, 150, fc="#D9A066", ec="none", alpha=0.7))
ax.add_patch(Rectangle((-70, -130), 140, 130, fc="#8B6A4E", ec="k", lw=0.6))
dim(ax, (-300, -1680), (300, -1680), -150, "Φ600")
dim(ax, (-300, -180), (-300, -1680), -250, "1,500", vertical=True)
dim(ax, (300, 0), (300, -150), 350, "150", vertical=True)
dim(ax, (-110, -780), (-110, -150), -120, "600", vertical=True)
note(ax, (0, 400), "기둥 Φ139.8×4.5t", (500, 600))
note(ax, (100, -140), "베이스플레이트 300×300×20t", (500, -60))
note(ax, (100, -165), "무수축 그라우트 t30", (500, -260))
note(ax, (110, -500), "앵커볼트 4-M20×600 (용융아연도금)", (500, -520))
note(ax, (-225, -1000), "주근 6-D13 (SD400)", (500, -900))
note(ax, (225, -1205), "띠철근 D10 @150", (500, -1150))
note(ax, (0, -1450), "레미콘 25-24-15, 피복 75", (500, -1400))
note(ax, (-150, -75), "황토 복토 (지반고 맞춤)", (500, 200))
note(ax, (-300, -430), "원형 종이거푸집 (지표부 0.5m)", (-1150, -300))
vtitle(bg, 225, 270, "기초 평면", "S = 1:15")
ax2 = view(fig, 225, 150, 90, 105, 15, -675, -790)
ax2.add_patch(Circle((0, 0), 300, fc="#D0D0D0", ec="k", lw=0.7))
ax2.add_patch(Rectangle((-150, -150), 300, 300, fc="#555", ec="k", lw=0.5, alpha=0.6))
ax2.add_patch(Circle((0, 0), 70, fc="#8B6A4E", ec="k", lw=0.5))
for a in range(6):
    t = a * np.pi / 3
    ax2.add_patch(Circle((225 * np.cos(t), 225 * np.sin(t)), 13, fc="#B71C1C", ec="none"))
for sx in (-110, 110):
    for sy in (-110, 110):
        ax2.add_patch(Circle((sx, sy), 14, fc="white", ec="k", lw=0.6))
ax2.add_patch(Circle((0, 0), 225, fc="none", ec="#B71C1C", lw=0.5, ls="--"))
dim(ax2, (-300, -300), (300, -300), -150, "Φ600")
dim(ax2, (-150, 150), (150, 150), 200, "300 (B.P)")
bg.text(225, 140, "기초 시공 순서 및 기준", fontsize=11, weight="bold")
seq = ["1. 위치 측량 → 0.7×0.7×0.6m 인력 선굴착으로 뿌리·케이블 확인",
       "    (Φ50mm 이상 뿌리·지장물 발견 시 ±0.6m 위치 조정)",
       "2. 미니굴삭기 오거로 Φ600×1,500 천공, 공벽 붕괴 시 종이관 연장",
       "3. 철근망(6-D13, D10@150) 거치, 스페이서로 피복 75 확보",
       "4. 앵커 템플릿으로 4-M20 위치·레벨 고정 (허용오차 ±3mm)",
       "5. 레미콘 타설·다짐 → 동절기 보온덮개+열풍기 3일 양생",
       "    (일평균 4℃ 이하 시 AE·내한촉진제, 압축강도 5MPa 확인 후 탈형)",
       "6. 기둥 세우기 → 레벨 조정 후 무수축 그라우트 t30",
       "7. 베이스플레이트 상부 황토 복토(150) 및 다짐"]
y = 130
for t in seq:
    bg.text(227, y, t, fontsize=7.3); y -= 7.2
pages.append(fig)

# ---------------------------------------------------------------- S-06 공정표
fig, bg = sheet("S-06", "시공 공정계획표", "NONE")
vtitle(bg, 25, 270, "시공 공정계획표", "('26.12. ~ '27.3.)")
ax = fig.add_axes([0.30, 0.30, 0.64, 0.58])
import datetime as dt
D = lambda m, d, y=2027: dt.date(y, m, d).toordinal()
tasks = [
    ("발주·계약 / 관급자재 구매요청", D(12, 1, 2026), D(12, 31, 2026), "#7F7F7F"),
    ("비가림시설 제작 (관급, 4~6주)", D(1, 4), D(2, 12), "#2F5D8A"),
    ("현장측량·인력 선굴착 (85개소)", D(1, 4), D(1, 15), "#8B6A4E"),
    ("오거 천공·기초 타설 (동절기 보양)", D(1, 11), D(2, 5), "#8B6A4E"),
    ("기초 양생 (압축강도 확인)", D(1, 18), D(2, 12), "#BDBDBD"),
    ("비가림시설 설치 A·B구간", D(2, 15), D(2, 26), "#C00000"),
    ("비가림시설 설치 C·D·E구간", D(2, 24), D(3, 12), "#C00000"),
    ("간섭가지 전정 (휴면기)", D(1, 18), D(2, 12), "#4E7A3A"),
    ("낙수 배수구·황토포장 복구", D(2, 25), D(3, 19), "#D9A066"),
    ("시설 점검·준공검사", D(3, 22), D(3, 31), "#7F7F7F"),
]
for i, (n, a, b, c) in enumerate(tasks):
    yy = len(tasks) - i
    ax.barh(yy, b - a, left=a, color=c, height=0.55)
ticks = [D(12, 1, 2026), D(1, 1), D(2, 1), D(3, 1), D(4, 1)]
ax.set_xticks(ticks); ax.set_xticklabels(["'26.12.", "'27.1.", "'27.2.", "'27.3.", "'27.4."], fontsize=9)
for t in ticks:
    ax.axvline(t, color="#ccc", lw=0.6, zorder=0)
ax.set_xlim(D(12, 1, 2026), D(4, 1)); ax.set_yticks([len(tasks) - i for i in range(len(tasks))]); ax.set_yticklabels([t[0] for t in tasks], fontsize=8.5); ax.tick_params(axis="y", length=0); ax.set_ylim(0.3, len(tasks) + 0.7)
for sp in ("top", "right", "left"):
    ax.spines[sp].set_visible(False)
ax.axvspan(D(1, 11), D(2, 5), color="#E3F2FD", zorder=0)
ax.text(D(1, 23), len(tasks) + 0.45, "한중콘크리트 관리 기간", ha="center", fontsize=8, color="#1565C0")
bg.text(25, 62, "공정 관리 요점", fontsize=11, weight="bold")
pp = ["· 관급자재 제작기간(4~6주)이 주공정(Critical Path): 계약 즉시 구매요청, 납품기한은 기초 양생 완료 후 1주 이내로 지정",
      "· 기초는 제품 제작 기간 중 병행 시공 → 공기 단축. 12월 중 계약 시 기초 선시공으로 동절기 보양비 절감 가능",
      "· 50m 단위 구간 순차 시공으로 황토길 전 구간 동시 폐쇄 방지 (이용객 민원 최소화)",
      "· 전정은 수목 휴면기(1~2월)에 시행하여 수세 피해 최소화, 준공 전 하자 점검 후 3월 말 준공"]
y = 54
for p in pp:
    bg.text(27, y, p, fontsize=7.8); y -= 8
pages.append(fig)

with PdfPages(OUT) as pdf:
    for p in pages:
        pdf.savefig(p)
if PNG:
    for i, p in enumerate(pages, 1):
        p.savefig(f"{PNG}_{i}.png", dpi=70)
print("ok", len(pages))

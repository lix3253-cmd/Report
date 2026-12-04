# -*- coding: utf-8 -*-
"""4. 1) Risk 관리 체계 운영 모식도 생성.

산출물: assets/risk_flow.png
구조: 발굴 > 대안 수립 > 실행 > 검증 > 해제 (상단 5단계)
      발굴 단계를 3개 세부 단계로 펼침(하단), 협의체 연계 띠(최하단)
"""
import os

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager as fm
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch, Polygon

_FONT_PATH = "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"
if os.path.exists(_FONT_PATH):
    fm.fontManager.addfont(_FONT_PATH)
    plt.rcParams["font.family"] = fm.FontProperties(fname=_FONT_PATH).get_name()

NAVY = "#1F3864"
BLUE = "#2E75B6"
LIGHT = "#DDEBF7"
ORANGE = "#C55A11"
PALE_OR = "#FCE4D6"
GRAY = "#595959"

OUT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "assets", "risk_flow.png"))


def box(ax, x, y, w, h, fc, ec, text, color="black", size=12, bold=False, r=0.12):
    ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle=f"round,pad=0,rounding_size={r}",
                                fc=fc, ec=ec, lw=1.4))
    ax.text(x + w / 2, y + h / 2, text, ha="center", va="center", fontsize=size,
            color=color, fontweight="bold" if bold else "normal", linespacing=1.4)


def arrow(ax, x1, y1, x2, y2, color=GRAY, style="-|>", ls="-", rad=0.0, lw=1.8):
    ax.add_patch(FancyArrowPatch((x1, y1), (x2, y2), arrowstyle=style, mutation_scale=16,
                                 color=color, lw=lw, linestyle=ls,
                                 connectionstyle=f"arc3,rad={rad}"))


def build(path=OUT):
    fig, ax = plt.subplots(figsize=(13, 7.2))
    ax.set_xlim(0, 13)
    ax.set_ylim(0, 7.2)
    ax.axis("off")

    # ── 상단: 5단계 흐름 ─────────────────────────────────────────
    stages = ["발굴", "대안 수립", "실행", "검증", "해제"]
    w, h, gap, y0 = 2.0, 0.9, 0.62, 5.2
    xs = [0.4 + i * (w + gap) for i in range(len(stages))]
    for i, (x, s) in enumerate(zip(xs, stages)):
        if i == 0:
            box(ax, x, y0, w, h, NAVY, NAVY, s, "white", 15, True)
        elif i == len(stages) - 1:
            box(ax, x, y0, w, h, ORANGE, ORANGE, s, "white", 15, True)
        else:
            box(ax, x, y0, w, h, BLUE, BLUE, s, "white", 15, True)
        if i < len(stages) - 1:
            arrow(ax, x + w + 0.05, y0 + h / 2, x + w + gap - 0.05, y0 + h / 2, lw=2.2)

    # 검증 → 대안 수립 재순환
    arrow(ax, xs[3] + w / 2, y0 + h + 0.02, xs[1] + w / 2, y0 + h + 0.02,
          color=ORANGE, ls="--", rad=0.35, lw=1.6)
    ax.text((xs[1] + xs[3]) / 2 + w / 2, y0 + h + 0.32, "미검증 시 대안 수정 후 재실행",
            ha="center", va="center", fontsize=11, color=ORANGE,
            bbox=dict(fc="white", ec="none", pad=2))

    # ── 중단: 발굴 세부 3단계 ────────────────────────────────────
    ax.add_patch(Polygon([[xs[0], y0 - 0.05], [xs[0] + w, y0 - 0.05],
                          [12.41, 4.3], [0.4, 4.3]], closed=True,
                         fc=LIGHT, ec="none", alpha=0.6))
    ax.text(0.4, 4.45, "발굴 단계 세부 흐름", fontsize=11, color=NAVY, fontweight="bold",
            va="bottom")

    subs = [
        ("① 문제 현상 발굴", "전 영역 대상\n사실 기반 현상 정리"),
        ("② 우선순위 및 실행 소그룹 지정", "8대 관리 영역 영향도 기준\nRisk 수준 평가"),
        ("③ 원인 분류 및 검증 과제화", "원인 다각도 분류\n소그룹별 검증 착수"),
    ]
    sw, sh, sgap, sy = 3.75, 1.75, 0.38, 2.35
    sxs = [0.4 + i * (sw + sgap) for i in range(3)]
    for i, (x, (t, d)) in enumerate(zip(sxs, subs)):
        ax.add_patch(FancyBboxPatch((x, sy), sw, sh, boxstyle="round,pad=0,rounding_size=0.1",
                                    fc="white", ec=NAVY, lw=1.4))
        ax.add_patch(FancyBboxPatch((x, sy + sh - 0.6), sw, 0.6,
                                    boxstyle="round,pad=0,rounding_size=0.1",
                                    fc=NAVY, ec=NAVY, lw=1.4))
        ax.text(x + sw / 2, sy + sh - 0.3, t, ha="center", va="center", fontsize=12.5,
                color="white", fontweight="bold")
        ax.text(x + sw / 2, sy + (sh - 0.6) / 2, d, ha="center", va="center", fontsize=11.5,
                color="black", linespacing=1.5)
        if i < 2:
            arrow(ax, x + sw + 0.04, sy + sh / 2, x + sw + sgap - 0.04, sy + sh / 2, lw=2.2)

    # ── 하단: 협의체 연계 띠 ─────────────────────────────────────
    by, bh = 0.35, 1.6
    ax.add_patch(FancyBboxPatch((0.4, by), 12.01, bh, boxstyle="round,pad=0,rounding_size=0.1",
                                fc=PALE_OR, ec=ORANGE, lw=1.4))
    ax.text(0.65, by + bh - 0.32, "협의체 연계 운영", fontsize=12.5, color=ORANGE,
            fontweight="bold", va="center")
    cols = [
        ("총괄", "탠덤상업화추진TF"),
        ("실행", "8대 영역 소그룹\n(MP pilot, R&D pilot)"),
        ("조정", "기술 Risk: R&D Coordinator\n제조 Risk: MP Coordinator"),
        ("보고", "주간 점검\nHigh 이상 Risk 즉시 보고"),
    ]
    cw = 12.01 / 4
    for i, (k, v) in enumerate(cols):
        cx = 0.4 + i * cw + cw / 2
        ax.text(cx, by + 0.78, k, ha="center", va="center", fontsize=11, color=ORANGE,
                fontweight="bold")
        ax.text(cx, by + 0.36, v, ha="center", va="center", fontsize=10.5, color="black",
                linespacing=1.35)
        if i:
            ax.plot([0.4 + i * cw] * 2, [by + 0.12, by + 1.0], color=ORANGE, lw=0.8, alpha=0.6)

    os.makedirs(os.path.dirname(path), exist_ok=True)
    fig.savefig(path, dpi=200, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return path


if __name__ == "__main__":
    print(build())

# -*- coding: utf-8 -*-
"""Mosca 부등식(X + Y > Z) 민감도 분석.

《IT와 법 연구》 PQC 입법 논문 v2 — Ⅵ.4 Mosca 부등식에 기반한 차등 전환 기준의
정량 분석 재료.

정의
----
- X: 정보의 보호기간(년). 3~50년 격자(정수, 48개) + 보험·금융권 대표 시나리오.
- Y: 전환 소요기간(년). 3~8년 격자(정수, 6개).
- Z: 양자컴퓨터 도래(위협) 시점. 2031·2033·2035년.
  기준연도 2026년으로부터의 잔여연수 z = Z - 2026 (각 5·7·9년)로 환산한다.
- Mosca 부등식: X + Y > z 이면 "이미 오늘 문제가 있다"(지금 전환을 시작해도
  양자컴퓨터 도래 전에 전환을 마치지 못한다).

산출물
------
- data/mosca_sensitivity.csv : 전 조합 864행(48 X × 6 Y × 3 Z)의 계산 결과
- figures/mosca_heatmap.png  : Z별 히트맵(전체 X 3~50년 + 임계 구간 X 3~12년 확대)

실행: python3 scripts/mosca_sensitivity.py
"""
from __future__ import annotations

import sys
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from matplotlib.colors import TwoSlopeNorm

BASE_YEAR = 2026
X_MIN, X_MAX = 3, 50
Y_MIN, Y_MAX = 3, 8
Z_YEARS = [2031, 2033, 2035]

HERE = Path(__file__).resolve().parents[1]
DATA_DIR = HERE / "data"
FIG_DIR = HERE / "figures"
CSV_PATH = DATA_DIR / "mosca_sensitivity.csv"
FIG_PATH = FIG_DIR / "mosca_heatmap.png"

# 보험·금융권 대표 시나리오 (X 범위, 년). 논문 <표 1>·<표 5>의 예시와 같은 구분.
SCENARIOS = [
    ("보험계약·청약·건강·수익자 정보", 30, 50),
    ("주민등록번호·고유식별정보", 50, 50),
    ("장기 대출·채권·연금", 10, 30),
    ("신용정보·거래기록", 5, 10),
    ("장기 효력 전자서명·인증서", 3, 10),
    ("내부 단기 세션·일반 로그", 3, 3),
]


def build_frame() -> pd.DataFrame:
    rows = []
    for Z in Z_YEARS:
        z_rem = Z - BASE_YEAR
        for X in range(X_MIN, X_MAX + 1):
            for Y in range(Y_MIN, Y_MAX + 1):
                s = X + Y
                margin = z_rem - s  # >0: 안전 여유, <=0: 이미 X+Y>Z
                rows.append(
                    {
                        "기준연도": BASE_YEAR,
                        "X_보호기간_년": X,
                        "Y_전환소요_년": Y,
                        "Z_위협시점_년": Z,
                        "Z_잔여연수_년": z_rem,
                        "X_plus_Y_년": s,
                        "여유연수_Zminus2026_minus_XplusY": margin,
                        "이미_위험_XplusY_gt_Z": bool(s > z_rem),
                    }
                )
    return pd.DataFrame(rows)


def summarize(df: pd.DataFrame) -> dict:
    out = {"by_z": {}, "scenarios": {}}
    for Z in Z_YEARS:
        sub = df[df["Z_위협시점_년"] == Z]
        z_rem = Z - BASE_YEAR
        violated = sub["이미_위험_XplusY_gt_Z"].sum()
        total = len(sub)
        # Y별 안전 임계: X + Y <= z_rem  ⇔  X <= z_rem - Y
        boundary = {Y: z_rem - Y for Y in range(Y_MIN, Y_MAX + 1)}
        # 대표 시나리오별 위험 비중
        scen = {}
        for name, xlo, xhi in SCENARIOS:
            s2 = sub[(sub["X_보호기간_년"] >= xlo) & (sub["X_보호기간_년"] <= xhi)]
            scen[name] = {
                "x_range": (xlo, xhi),
                "total": int(len(s2)),
                "violated": int(s2["이미_위험_XplusY_gt_Z"].sum()),
                "share_pct": round(100 * s2["이미_위험_XplusY_gt_Z"].mean(), 1),
            }
        out["by_z"][Z] = {
            "z_remaining": z_rem,
            "total": total,
            "violated": int(violated),
            "share_pct": round(100 * violated / total, 2),
            "boundary_x_max": boundary,
            "scenarios": scen,
        }
    return out


def plot_heatmap(df: pd.DataFrame, fig_path: Path) -> None:
    plt.rcParams["font.family"] = ["Noto Sans CJK KR", "DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False

    xs = np.arange(X_MIN, X_MAX + 1)
    ys = np.arange(Y_MIN, Y_MAX + 1)

    # 3행 × 2열: 왼쪽 전체(X 3~50), 오른쪽 임계 구간 확대(X 3~12)
    fig, axes = plt.subplots(
        3, 2,
        figsize=(4.9, 5.9),
        gridspec_kw={"width_ratios": [2.35, 1.0], "hspace": 0.42, "wspace": 0.12},
        sharey=True,
    )
    norm = TwoSlopeNorm(vmin=-20, vcenter=0, vmax=9)
    cmap = plt.get_cmap("RdYlGn").copy()
    cmap.set_bad("white")

    Xg, Yg = np.meshgrid(xs, ys)
    im = None
    for r, Z in enumerate(Z_YEARS):
        z_rem = Z - BASE_YEAR
        margin = z_rem - (Xg + Yg)
        margin = np.maximum(margin, -20)  # 색상 포화(하한)
        sub = df[df["Z_위협시점_년"] == Z]
        share = 100 * sub["이미_위험_XplusY_gt_Z"].mean()

        for c, (xlo, xhi) in enumerate([(X_MIN, X_MAX), (X_MIN, 12)]):
            ax = axes[r, c]
            m = margin[:, xs <= xhi]
            xv = xs[xs <= xhi]
            # pcolormesh 경계 좌표
            xe = np.append(xv - 0.5, xv[-1] + 0.5)
            ye = np.arange(Y_MIN - 0.5, Y_MAX + 1.0, 1.0)
            im = ax.pcolormesh(xe, ye, m, cmap=cmap, norm=norm, shading="flat")
            # 임계 경계선 X + Y = z_rem (0선)
            # 전체 패널
            x_line = np.linspace(xlo, xhi, 100)
            y_line = z_rem - x_line
            ax.plot(x_line, y_line, color="black", lw=1.1, ls="--")

            ax.set_xlim(xlo - 0.5, xhi + 0.5)
            ax.set_ylim(Y_MIN - 0.5, Y_MAX + 0.5)
            ax.set_yticks(ys)
            ax.tick_params(labelsize=6.2, length=2.5, pad=1.5)

            if c == 0:
                ax.set_yticks(ys)
                ax.set_ylabel("Y (전환 소요, 년)", fontsize=6.8, labelpad=2)
                ax.set_xticks([3, 10, 20, 30, 40, 50])
                ax.set_title(
                    f"Z = {Z}년 (잔여 {z_rem}년) · 위험 조합 {share:.1f}%",
                    fontsize=7.4, pad=10,
                )
            else:
                ax.set_xticks(list(range(3, 13, 3)) + [12])
                ax.set_title("확대: X 3~12년", fontsize=6.8, pad=3)

            # 확대 패널: 경계 부근 셀에 여유/초과 연수 표기
            if c == 1:
                for yi, Y in enumerate(ys):
                    for xi, X in enumerate(xv):
                        mg = z_rem - (X + Y)
                        if mg > 0:
                            txt, col = f"+{mg}", "#0b3d0b"
                        elif mg == 0:
                            txt, col = "0", "#0b3d0b"
                        else:
                            continue  # 초과 셀은 색으로 충분
                        ax.text(X, Y, txt, ha="center", va="center",
                                fontsize=5.0, color=col)

            if c == 0 and r == 0:
                # 대표 X 구간 라벨(첫 패널 상단)
                for (label, xa, xb) in [
                    ("신용정보 5~10", 5, 10),
                    ("장기대출·연금 10~30", 10, 30),
                    ("보험 30~50", 30, 50),
                ]:
                    xc = (xa + xb) / 2
                    ax.annotate(
                        "", xy=(xa, Y_MAX + 0.42), xytext=(xb, Y_MAX + 0.42),
                        xycoords="data", textcoords="data",
                        arrowprops=dict(arrowstyle="<->", lw=0.6, color="#444444"),
                        annotation_clip=False,
                    )
                    ax.text(xc, Y_MAX + 0.62, label, ha="center", va="bottom",
                            fontsize=5.4, color="#333333", clip_on=False)

            if c == 0:
                ax.text(0.985, 0.06, "이미 X+Y > Z (위험)", transform=ax.transAxes,
                        ha="right", va="bottom", fontsize=6.0, color="#5a0000")
                # 안전 구간 표시(경계선 아래 영역) — 안전 조합이 있을 때만
                if np.any((Xg + Yg) <= z_rem):
                    ax.text(0.015, 0.06, "안전", transform=ax.transAxes,
                            ha="left", va="bottom", fontsize=6.0, color="#0b3d0b")

    # x축 라벨
    for c in range(2):
        axes[-1, c].set_xlabel("X (정보 보호기간, 년)", fontsize=6.8, labelpad=2)

    cbar = fig.colorbar(im, ax=axes, fraction=0.035, pad=0.015, aspect=28)
    cbar.set_label("여유 연수 = (Z − 2026) − (X + Y)\n음수(빨강): 이미 X+Y>Z", fontsize=6.2)
    cbar.ax.tick_params(labelsize=5.8, length=2)

    fig.suptitle(
        "Mosca 부등식 민감도: X 3~50년 × Y 3~8년 (기준연도 2026년, 점선 X+Y=Z−2026)",
        fontsize=7.8, y=0.995,
    )
    fig.subplots_adjust(left=0.075, right=0.855, top=0.925, bottom=0.075)
    fig.savefig(fig_path, dpi=300)
    plt.close(fig)


def print_summary(summary: dict) -> None:
    print("=== Z별 전체 위험 비중 (X 3~50년 × Y 3~8년, 288조합) ===")
    for Z in Z_YEARS:
        s = summary["by_z"][Z]
        print(f"Z={Z}: 잔여 {s['z_remaining']}년, 위험 {s['violated']}/{s['total']} "
              f"({s['share_pct']:.2f}%), 안전 임계 X_max(Y)={s['boundary_x_max']}")
    print("\n=== 대표 시나리오별 위험 비중 (%) ===")
    header = ["시나리오", "X 범위"] + [f"Z={Z}" for Z in Z_YEARS]
    print(" | ".join(header))
    for name, xlo, xhi in SCENARIOS:
        vals = [f"{summary['by_z'][Z]['scenarios'][name]['share_pct']:.1f}" for Z in Z_YEARS]
        print(" | ".join([name, f"{xlo}~{xhi}", *vals]))
    print("\n=== 전체 격자 위험 조합 비중 수치 ===")
    for Z in Z_YEARS:
        s = summary["by_z"][Z]
        print(f"{Z}: {s['violated']}/{s['total']} = {s['share_pct']:.2f}%")


def main() -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    df = build_frame()
    df.to_csv(CSV_PATH, index=False, encoding="utf-8-sig")
    summary = summarize(df)
    plot_heatmap(df, FIG_PATH)
    print_summary(summary)
    print(f"\nsaved: {CSV_PATH} ({len(df)} rows)")
    print(f"saved: {FIG_PATH}")


if __name__ == "__main__":
    sys.exit(main())

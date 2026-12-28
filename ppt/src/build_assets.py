# -*- coding: utf-8 -*-
import os
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, Circle
import matplotlib.font_manager as fm

FONT_PATH = "/usr/share/fonts/truetype/droid/DroidSansFallbackFull.ttf"
fm.fontManager.addfont(FONT_PATH)
FONT_NAME = fm.FontProperties(fname=FONT_PATH).get_name()
plt.rcParams["font.family"] = [FONT_NAME, "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

BG = "#F6F8FB"
NAVY = "#0F2740"
TEXT = "#1F2A37"
MUTED = "#5B6B7C"
TEAL = "#0E9F8A"
BLUE = "#2F6FBA"
RED = "#C64B4B"
AMBER = "#D08A2E"
LINE = "#CBD6E2"


def make_timeline():
    fig, ax = plt.subplots(figsize=(12.2, 2.65), dpi=220)
    fig.patch.set_facecolor(BG)
    ax.set_facecolor(BG)
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")

    ax.plot([0.025, 0.975], [0.5, 0.5], color=LINE, lw=3.2, solid_capstyle="round", zorder=1)

    events = [
        ("2022.11", "GitHub Copilot\n集体诉讼提起", RED, "up"),
        ("2023.03", "三星员工向 ChatGPT\n上传机密代码", RED, "down"),
        ("2023.06", "律师提交 AI 伪造判例\n被法院制裁", AMBER, "up"),
        ("2023.08", "中国《生成式 AI\n服务管理暂行办法》施行", TEAL, "down"),
        ("2024", "法院驳回 Copilot 案\n大部分指控", BLUE, "up"),
        ("2025.09", "《AI 生成合成内容\n标识办法》施行", TEAL, "down"),
    ]
    n = len(events)
    for i, (date, label, color, side) in enumerate(events):
        x = 0.085 + i * (0.83 / (n - 1))
        ax.add_patch(Circle((x, 0.5), 0.013, color=color, zorder=4,
                            transform=ax.transData))
        if side == "up":
            ax.plot([x, x], [0.5 + 0.03, 0.70], color=color, lw=1.4, alpha=0.55, zorder=2)
            ax.text(x, 0.94, date, ha="center", va="top", fontsize=10.5,
                    fontweight="bold", color=color)
            ax.text(x, 0.80, label, ha="center", va="top", fontsize=9.6,
                    color=TEXT, linespacing=1.35)
        else:
            ax.plot([x, x], [0.5 - 0.03, 0.30], color=color, lw=1.4, alpha=0.55, zorder=2)
            ax.text(x, 0.06, date, ha="center", va="bottom", fontsize=10.5,
                    fontweight="bold", color=color)
            ax.text(x, 0.20, label, ha="center", va="bottom", fontsize=9.6,
                    color=TEXT, linespacing=1.35)

    fig.subplots_adjust(left=0, right=1, top=1, bottom=0)
    fig.savefig("build/assets/timeline.png", facecolor=BG, dpi=220)
    plt.close(fig)


def make_adoption():
    fig, ax = plt.subplots(figsize=(4.4, 2.25), dpi=220)
    fig.patch.set_facecolor(BG)
    ax.set_facecolor(BG)
    years = ["2023", "2024"]
    vals = [44, 62]
    colors = ["#9DB8D6", TEAL]
    bars = ax.bar(years, vals, width=0.42, color=colors, zorder=3)
    for b, v in zip(bars, vals):
        ax.text(b.get_x() + b.get_width() / 2, v + 3, f"{v}%", ha="center",
                va="bottom", fontsize=13, fontweight="bold", color=NAVY)
    ax.set_ylim(0, 82)
    ax.set_yticks([])
    ax.tick_params(axis="x", labelsize=11, colors=MUTED, length=0)
    for s in ["top", "right", "left"]:
        ax.spines[s].set_visible(False)
    ax.spines["bottom"].set_color(LINE)
    ax.grid(axis="y", color=LINE, lw=0.7, alpha=0.6, zorder=0)
    ax.set_title("开发流程中“正在使用”AI 工具的开发者占比", fontsize=11,
                 color=NAVY, pad=14, loc="left", fontweight="bold")
    ax.text(0.0, -0.24, "数据来源：Stack Overflow Developer Survey 2024",
            transform=ax.transAxes, fontsize=7.6, color=MUTED)
    fig.tight_layout(pad=0.6)
    fig.savefig("build/assets/adoption.png", facecolor=BG, dpi=220)
    plt.close(fig)


if __name__ == "__main__":
    os.makedirs("build/assets", exist_ok=True)
    make_timeline()
    make_adoption()
    print("assets done")

"""Biểu đồ dòng tiền lũy kế 36 tháng theo 3 kịch bản (tiếng Việt và tiếng Anh).

Dữ liệu: deck/cf_series.json, xuất từ trang Dòng tiền của mô hình Excel (tỷ đồng).
"""
import json
from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

ROOT = Path(__file__).resolve().parent.parent
CF = json.loads((ROOT / "deck" / "cf_series.json").read_text(encoding="utf-8"))
plt.rcParams["font.family"] = ["Inter", "DejaVu Sans"]

TXT = {
    "vi": dict(title="Kịch bản cơ sở chưa hoàn vốn sau 36 tháng: lũy kế −9,6 tỷ đồng", y="Dòng tiền lũy kế (tỷ đồng)", x="Tháng",
               names={"bat_loi": "Bất lợi", "co_so": "Cơ sở", "thuan_loi": "Thuận lợi"}, cap5="Trần 5 tỷ\n(12 tháng đầu)", cap15="Trần 15 tỷ", dec=","),
    "en": dict(title="Base case has not paid back after 36 months: cumulative −9.6B VND", y="Cumulative cash flow (billion VND)", x="Month",
               names={"bat_loi": "Adverse", "co_so": "Base", "thuan_loi": "Favourable"}, cap5="5B cap\n(first 12 months)", cap15="15B cap", dec="."),
}
STYLE = {"bat_loi": ("#9A9A9A", 2.0), "co_so": ("#2160C4", 3.4), "thuan_loi": ("#C4C4C4", 2.4)}


def fmt(v, dec):
    s = f"{v:+.1f}" if v > 0 else f"{v:.1f}".replace("-", "−")
    return s.replace(".", dec)


for lang, t in TXT.items():
    fig, ax = plt.subplots(figsize=(8, 4.1), dpi=200)
    months = list(range(1, 37))
    for key in ("bat_loi", "thuan_loi", "co_so"):
        col, lw = STYLE[key]
        ys = CF[key][:36]
        ax.plot(months, ys, color=col, lw=lw)
        ax.annotate(f"{t['names'][key]}: {fmt(ys[-1], t['dec'])}", (36, ys[-1]), xytext=(8, 0), textcoords="offset points",
                    va="center", fontsize=10, color={"co_so": "#2160C4", "thuan_loi": "#8A8A8A", "bat_loi": "#6F6F6F"}[key])
    ax.axhline(0, color="#8A8A8A", lw=0.9)
    for y, lab in ((-5, t["cap5"]), (-15, t["cap15"])):
        ax.axhline(y, color="#BDBDBD", lw=0.9, ls="--")
        ax.annotate(lab, (36, y), xytext=(8, 0), textcoords="offset points", va="center", fontsize=8.5, color="#6F6F6F")
    ax.set_xlim(1, 36); ax.set_xticks([1, 6, 12, 18, 24, 30, 36])
    ax.set_xlabel(t["x"], fontsize=9.5); ax.set_ylabel(t["y"], fontsize=9.5)
    ax.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: f"{v:.0f}".replace("-", "−")))
    ax.set_title(t["title"], loc="left", fontsize=12)
    for s in ("top", "right"):
        ax.spines[s].set_visible(False)
    fig.subplots_adjust(left=0.1, right=0.8, top=0.88, bottom=0.14)
    fig.savefig(ROOT / "charts" / f"cash_flow_{lang}.png")
    plt.close(fig)
print("ok")

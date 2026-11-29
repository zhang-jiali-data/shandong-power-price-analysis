"""山东电力现货市场电价分析：负电价占比、触限占比、分时/分月分布。

用法：
    python analysis.py [数据目录]     # 默认 data/

输入：目录下的 .xlsx/.xls 宽表，一行一天，24 个整点列，首列为日期。
文件名需含「日前」或「实时」，并含四位年份（缺省按 0 处理）。
输出：figures/hourly-price-curve.png、results/summary.xlsx，终端打印关键指标。
"""

import os
import re
import sys
import glob

import numpy as np
import pandas as pd
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager

FLOOR = -80.0  # 元/MWh，样本中反复出现的报价下限水平

# 中文字体（找不到就退回默认，图上中文会显示为方块，不影响计算）
_CANDS = ["Noto Sans CJK SC", "WenQuanYi Zen Hei", "SimHei", "Source Han Sans SC"]
_avail = {f.name for f in font_manager.fontManager.ttflist}
for _c in _CANDS:
    if _c in _avail:
        plt.rcParams["font.sans-serif"] = [_c]
        break
plt.rcParams["axes.unicode_minus"] = False


def parse_name(path):
    """从文件名解析市场与年份。"""
    base = os.path.basename(path)
    market = "日前" if "日前" in base else ("实时" if "实时" in base else None)
    m = re.search(r"(20\d{2})", base)
    year = int(m.group(1)) if m else None
    return market, year


def load_wide(path):
    """宽表 → 长表(date, hour, price)。"""
    df = pd.read_excel(path, sheet_name=0)
    df.columns = [str(c).strip() for c in df.columns]
    date_col, hour_cols = df.columns[0], df.columns[1:]
    recs = []
    for _, row in df.iterrows():
        d = pd.to_datetime(row[date_col], errors="coerce")
        for h, c in enumerate(hour_cols, start=1):
            recs.append((d, h, pd.to_numeric(row[c], errors="coerce")))
    t = pd.DataFrame(recs, columns=["date", "hour", "price"])
    return t.dropna(subset=["date"])


def load_all(data_dir):
    files = [f for f in sorted(glob.glob(os.path.join(data_dir, "*.xls*")))
             if not os.path.basename(f).startswith("~$")]
    if not files:
        return None
    frames = []
    for f in files:
        market, year = parse_name(f)
        if market is None:
            print(f"[跳过] 文件名缺少「日前」或「实时」: {os.path.basename(f)}")
            continue
        t = load_wide(f)
        if year is None and len(t):
            year = int(t["date"].dt.year.iloc[0])  # 文件名无年份时按首行日期推断
        t["market"], t["year"] = market, year
        frames.append(t)
        print(f"[读取] {os.path.basename(f)} → {len(t)} 个时段，市场={market}，年份={year}")
    if not frames:
        return None
    df = pd.concat(frames, ignore_index=True)
    df["ym"] = df["date"].dt.strftime("%Y-%m")
    return df


def make_tables(df):
    def stat(g):
        p = g["price"].dropna()
        return {
            "days": int(g["date"].nunique()),
            "n": int(p.size),
            "start": str(g["date"].min().date()),
            "end": str(g["date"].max().date()),
            "mean": round(float(p.mean()), 1),
            "median": round(float(p.median()), 1),
            "min": round(float(p.min()), 2),
            "max": round(float(p.max()), 1),
            "neg_n": int((p < 0).sum()),
            "neg_pct": round(100 * float((p < 0).mean()), 2),
            "floor_n": int((p <= FLOOR + 1e-9).sum()),
            "floor_pct": round(100 * float((p <= FLOOR + 1e-9).mean()), 2),
        }

    rows = []
    for (m, y), g in df.groupby(["market", "year"]):
        s = stat(g)
        s.update(market=m, year=y)
        rows.append(s)
    by_file = pd.DataFrame(rows)

    p = df["price"].dropna()
    overview = pd.DataFrame([{
        "days": int(df["date"].nunique()), "n": int(p.size),
        "start": str(df["date"].min().date()), "end": str(df["date"].max().date()),
        "neg_n": int((p < 0).sum()), "neg_pct": round(100 * float((p < 0).mean()), 2),
        "floor_n": int((p <= FLOOR + 1e-9).sum()),
        "floor_pct": round(100 * float((p <= FLOOR + 1e-9).mean()), 2),
        "mean": round(float(p.mean()), 1),
    }])

    hourly = (df.groupby(["market", "hour"])
                .agg(mean_price=("price", "mean"),
                     neg_pct=("price", lambda s: 100 * float((s < 0).mean())),
                     floor_pct=("price", lambda s: 100 * float((s <= FLOOR + 1e-9).mean())),
                     n=("price", "size"))
                .reset_index().round(2))

    monthly = (df.groupby(["market", "ym"])
                 .agg(mean_price=("price", "mean"),
                      neg_pct=("price", lambda s: 100 * float((s < 0).mean())),
                      floor_pct=("price", lambda s: 100 * float((s <= FLOOR + 1e-9).mean())),
                      min_price=("price", "min"), n=("price", "size"))
                 .reset_index().round(2))

    yoy = []
    for m in sorted(df["market"].unique()):
        for metric in ["neg_pct", "floor_pct", "mean"]:
            sub = by_file[by_file["market"] == m].set_index("year")[metric]
            if len(sub) >= 2:
                a, b = sub.iloc[0], sub.iloc[1]
                yoy.append({"market": m, "metric": metric,
                            "first_year": int(sub.index[0]), "first": a,
                            "second_year": int(sub.index[1]), "second": b,
                            "delta": round(float(b - a), 2)})
    yoy = pd.DataFrame(yoy)
    return overview, by_file, hourly, monthly, yoy


def plot(hourly, out_png):
    fig, ax = plt.subplots(figsize=(8, 3.8), dpi=200)
    for m, ls, mk in [("日前", "-", "o"), ("实时", "--", "s")]:
        h = hourly[hourly["market"] == m]
        if h.empty:
            continue
        ax.plot(h["hour"], h["mean_price"], ls, marker=mk, ms=3, label=f"{m}市场分时均价")
    ax.axhline(FLOOR, color="#c0392b", lw=1, ls=":", label=f"价格下限 {FLOOR:.0f} 元/MWh")
    ax.set_xlabel("时段（1 = 00:00–01:00 … 24 = 23:00–24:00）")
    ax.set_ylabel("价格（元/MWh）")
    ax.set_title("山东现货市场分时平均电价", fontsize=10)
    ax.set_xticks(range(1, 25, 2))
    ax.grid(alpha=0.25)
    ax.legend(fontsize=8)
    fig.tight_layout()
    fig.savefig(out_png)
    plt.close(fig)


def main():
    data_dir = sys.argv[1] if len(sys.argv) > 1 else "data"
    df = load_all(data_dir)
    if df is None:
        print(f"在 {data_dir} 未找到可用数据。原始数据因授权限制不随仓库发布，"
              f"请按 README 的「数据结构」准备文件后重试。")
        return

    overview, by_file, hourly, monthly, yoy = make_tables(df)
    os.makedirs("results", exist_ok=True)
    os.makedirs("figures", exist_ok=True)

    with pd.ExcelWriter("results/summary.xlsx", engine="openpyxl") as w:
        overview.to_excel(w, sheet_name="总览", index=False)
        by_file.to_excel(w, sheet_name="分文件", index=False)
        hourly.to_excel(w, sheet_name="分时分布", index=False)
        monthly.to_excel(w, sheet_name="分月分布", index=False)
        if not yoy.empty:
            yoy.to_excel(w, sheet_name="同期对比", index=False)

    plot(hourly, "figures/hourly-price-curve.png")

    o = overview.iloc[0]
    print("\n===== 总览 =====")
    print(f"样本：{o['days']} 天、{o['n']} 个小时时段（{o['start']} 至 {o['end']}）")
    print(f"负电价：{o['neg_n']} 个，占 {o['neg_pct']}%")
    print(f"≤ {FLOOR:.0f} 元/MWh：{o['floor_n']} 个，占 {o['floor_pct']}%")
    print("\n===== 分市场/分年份 =====")
    print(by_file.to_string(index=False))
    if not yoy.empty:
        print("\n===== 同期对比 =====")
        print(yoy.to_string(index=False))
    print("\n已生成 results/summary.xlsx 与 figures/hourly-price-curve.png")


if __name__ == "__main__":
    main()
# -*- coding: utf-8 -*-
"""微信公众号后台「数据趋势」导出文件（tendency_*.xls）一键分析脚本。

用法:
    python analyze_tendency.py <tendency.xls 路径> [--phase] [--top 15]

数据结构（2026-09 实测，微信公众号后台「内容分析-数据趋势」导出）:
  单个 sheet，无表头行，三块数据并排：
  - A 块 列1-3:  日期 | 渠道 | 阅读人数        （每日期×每渠道一行，渠道含"全部"汇总行）
  - B 块 列5-9:  日期 | 分享人数 | 跳转阅读原文人数 | 微信收藏人数 | 发表篇数
  - C 块 列11-15: 传播渠道 | 发表日期(yyyymmdd) | 内容标题 | 阅读人数 | 阅读人数占比
  第0行是"数据趋势概况(起-止)"标题行，第1行是各块列名行。
  注意: B 块列名行("日期"字符串)会混进数据区，须用 numeric dropna 过滤。
  注意: C 块「全部」行是文章全渠道汇总，与渠道明细行分母不同，
        文章榜只能取「全部」行，否则同一篇会被重复计算（2026-12-02 修正）。
"""
import sys
import argparse
import pandas as pd


def load(xls_path):
    df = pd.read_excel(xls_path, header=None)

    # A 块: 每日 × 渠道阅读
    A = df.iloc[2:, 1:4].dropna(subset=[df.columns[1], df.columns[3]])
    A.columns = ["date", "channel", "readers"]
    A["readers"] = pd.to_numeric(A["readers"], errors="coerce")
    A = A.dropna(subset=["readers"])
    A["date"] = pd.to_datetime(A["date"], errors="coerce")
    A = A.dropna(subset=["date"])

    # B 块: 每日分享/原文/收藏/发文
    B = df.iloc[2:, 5:10].dropna(subset=[df.columns[5]])
    B.columns = ["date", "share", "orig", "collect", "posts"]
    for c in ["share", "orig", "collect", "posts"]:
        B[c] = pd.to_numeric(B[c], errors="coerce")
    B = B.dropna(subset=["share", "posts"])
    B["date"] = pd.to_datetime(B["date"], errors="coerce")
    B = B.dropna(subset=["date"])

    # C 块: 文章 × 渠道阅读
    C = df.iloc[2:, 11:16].dropna(subset=[df.columns[13]])
    C.columns = ["channel", "pubdate", "title", "readers", "pct"]
    C["readers"] = pd.to_numeric(C["readers"], errors="coerce")
    C = C.dropna(subset=["readers"])
    return A, B, C


def analyze(xls_path, top_n=15):
    A, B, C = load(xls_path)
    out = []

    # ---- 1. 每日阅读趋势 ----
    daily = A[A["channel"] == "全部"].set_index("date")["readers"].sort_index()
    out.append("== 1. 每日阅读人数（全部渠道） ==")
    out.append(daily.to_string())
    out.append(
        f"区间: {daily.index.min().date()} ~ {daily.index.max().date()} | "
        f"总计 {int(daily.sum())} | 日均 {daily.mean():.1f} | "
        f"峰值 {daily.idxmax().date()}({int(daily.max())}) | "
        f"最低 {daily.idxmin().date()}({int(daily.min())})"
    )

    # ---- 2. 周对比 ----
    out.append("\n== 2. 周阅读量（按周日截断） ==")
    out.append(daily.resample("W").sum().to_string())

    # ---- 3. 渠道结构 ----
    ch = A[A["channel"] != "全部"].groupby("channel")["readers"].sum().sort_values(ascending=False)
    tot = ch.sum()
    out.append("\n== 3. 渠道结构（区间合计） ==")
    for k, v in ch.items():
        out.append(f"  {k}: {int(v)} ({v / tot * 100:.1f}%)")

    # ---- 4. 前后半期渠道变化（直接求和，避免 pivot 布尔列序陷阱） ----
    mid = daily.index.min() + (daily.index.max() - daily.index.min()) / 2
    out.append(f"\n== 4. 前后半期对比（分界 {mid.date()}） ==")
    h1 = A[(A["channel"] != "全部") & (A["date"] < mid)]["readers"].sum()
    h2 = A[(A["channel"] != "全部") & (A["date"] >= mid)]["readers"].sum()
    if h1:
        out.append(f"  前半期 {int(h1)} -> 后半期 {int(h2)} ({(h2 / h1 - 1) * 100:+.1f}%)")
    for k in ch.index:
        c1 = A[(A["channel"] == k) & (A["date"] < mid)]["readers"].sum()
        c2 = A[(A["channel"] == k) & (A["date"] >= mid)]["readers"].sum()
        if c1:
            out.append(f"  {k}: {int(c1)} -> {int(c2)} ({(c2 / c1 - 1) * 100:+.0f}%)")
        else:
            out.append(f"  {k}: 0 -> {int(c2)} (新增)")

    # ---- 5. 分享/收藏/发文 ----
    out.append("\n== 5. 互动与发文 ==")
    out.append(
        f"  总分享 {int(B['share'].sum())} | 总收藏 {int(B['collect'].sum())} | "
        f"总发文 {int(B['posts'].sum())} 篇 | 跳转原文 {int(B['orig'].sum())}"
    )
    out.append("  分享 TOP5 日:")
    for _, r in B.nlargest(5, "share").iterrows():
        out.append(f"    {r['date'].date()} 分享{int(r['share'])} 收藏{int(r['collect'])} 发文{int(r['posts'])}")
    out.append("  发文最多 5 日:")
    for _, r in B.nlargest(5, "posts").iterrows():
        out.append(f"    {r['date'].date()} 发文{int(r['posts'])} 分享{int(r['share'])} 阅读{int(daily.get(r['date'].normalize(), 0))}")

    # ---- 6. 文章维度 TOP ----
    # ⚠️ 口径坑（2026-12-02 修正）：C 块同时含「全部」汇总行与各渠道明细行，
    # 直接 groupby 求和会把同一篇文章算两遍（阅读量约翻倍、占比失真）。
    # 正确做法：优先只用 channel == "全部" 的行；缺失时再用渠道明细行兜底。
    out.append(f"\n== 6. 文章阅读 TOP{top_n}（口径：仅「全部」汇总行，同标题合并） ==")
    allrows = C[C["channel"] == "全部"]
    if len(allrows):
        top = allrows.groupby(["pubdate", "title"])["readers"].sum().sort_values(ascending=False).head(top_n)
    else:
        top = C[C["channel"] != "全部"].groupby(["pubdate", "title"])["readers"].sum().sort_values(ascending=False).head(top_n)
    for (pd_, t), v in top.items():
        out.append(f"  {int(v):>5}  [{pd_}] {str(t)[:40]}")

    # ---- 7. TOP 文章渠道构成 + 各渠道 TOP 文章 ----
    out.append("\n== 7. 流量主渠道的内容线索 ==")
    for k in ch.index:
        sub = C[C["channel"] == k].nlargest(3, "readers")
        out.append(f"  [{k}]")
        for _, r in sub.iterrows():
            out.append(f"    {int(r['readers']):>4}  {str(r['title'])[:35]}")

    return "\n".join(out)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xls", help="tendency .xls 文件路径")
    ap.add_argument("--top", type=int, default=15, help="文章 TOP N，默认 15")
    args = ap.parse_args()
    print(analyze(args.xls, args.top))


if __name__ == "__main__":
    main()

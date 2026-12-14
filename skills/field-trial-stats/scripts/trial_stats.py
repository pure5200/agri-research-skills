#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
田间试验方差分析与多重比较（平衡设计）

支持三种设计：
    crd        完全随机设计
    rcbd       随机区组设计
    splitplot  裂区设计（主区 × 副区）

用法：
    python trial_stats.py --input 数据.xlsx --value 籽粒产量 --treat 处理 --rep 重复 --design rcbd
    python trial_stats.py --input 数据.xlsx --value 籽粒产量 --design splitplot \
        --whole 密度 --sub 除草剂 --rep 重复

输出：结果.xlsx（每个指标一张表 + 说明）、stats.md（三线表 + 方法段文字）。

只处理平衡数据（各处理重复数一致）；不平衡请改用混合模型（REML），本脚本会直接报错而不是给出错误结果。
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

def _force_utf8() -> None:
    for stream in (sys.stdout, sys.stderr):
        try:
            enc = (stream.encoding or "").lower().replace("-", "")
            if enc != "utf8":
                stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


_force_utf8()

import numpy as np
import pandas as pd
from scipy import stats

def _star(p) -> str:
    if p is None or not np.isfinite(p):
        return "—"
    return "**" if p < 0.01 else ("*" if p < 0.05 else "ns")


# ---------------------------------------------------------------- 通用

def to_number(series: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(series):
        return series.astype(float)
    s = series.astype(str).str.replace("\u3000", "", regex=False)
    s = s.str.replace(",", "", regex=False).str.replace("%", "", regex=False).str.strip()
    return pd.to_numeric(s, errors="coerce")


def load_table(path: Path, sheet=None) -> pd.DataFrame:
    suffix = path.suffix.lower()
    if suffix in {".csv", ".txt"}:
        for enc in ("utf-8-sig", "gbk", "utf-8"):
            try:
                return pd.read_csv(path, encoding=enc)
            except UnicodeDecodeError:
                continue
        raise SystemExit(f"无法识别文件编码：{path}")
    return pd.read_excel(path, sheet_name=sheet if sheet is not None else 0)


def check_balanced(df: pd.DataFrame, cells: list[str]) -> None:
    sizes = df.groupby(cells, dropna=False).size()
    if sizes.nunique() != 1:
        detail = "，".join(f"{k}:{v}" for k, v in sizes.items())
        raise SystemExit(
            "数据不平衡（各单元重复数不一致），本脚本只处理平衡设计，"
            "以免给出错误的平方和。\n单元计数：" + detail +
            "\n请补齐缺失小区，或改用混合模型（REML / lme4 / PROC MIXED）。")


# ---------------------------------------------------------------- 平方和分解

def anova_crd(df: pd.DataFrame, y: str, treat: str) -> tuple[pd.DataFrame, dict]:
    grand = df[y].mean()
    ss_t = sum(len(g) * (g[y].mean() - grand) ** 2 for _, g in df.groupby(treat))
    ss_e = sum(((g[y] - g[y].mean()) ** 2).sum() for _, g in df.groupby(treat))
    a, n = df[treat].nunique(), len(df)
    resid_df = n - a
    rows = [
        ("处理", ss_t, a - 1),
        ("误差", ss_e, n - a),
    ]
    tab = pd.DataFrame(rows, columns=["变异来源", "SS", "df"])
    tab["MS"] = tab["SS"] / tab["df"]
    mse = tab.loc[tab["变异来源"] == "误差", "MS"].iloc[0]
    tab["F"] = np.where(tab["变异来源"] == "误差", np.nan, tab["MS"] / mse)
    tab["p"] = [np.nan if not np.isfinite(f) else stats.f.sf(f, d, resid_df)
                for f, d in zip(tab["F"], tab["df"])]
    resid = df[y] - df.groupby(treat)[y].transform("mean")
    return tab, {"mse_error": mse, "df_error": resid_df, "resid": resid,
                 "grand": grand, "n_total": n}


def anova_rcbd(df: pd.DataFrame, y: str, treat: str, rep: str) -> tuple[pd.DataFrame, dict]:
    grand = df[y].mean()
    ss_t = sum(len(g) * (g[y].mean() - grand) ** 2 for _, g in df.groupby(treat))
    ss_b = sum(len(g) * (g[y].mean() - grand) ** 2 for _, g in df.groupby(rep))
    ss_tot = ((df[y] - grand) ** 2).sum()
    ss_e = ss_tot - ss_t - ss_b
    a, r = df[treat].nunique(), df[rep].nunique()
    df_e = (a - 1) * (r - 1)
    tab = pd.DataFrame([("处理", ss_t, a - 1), ("区组", ss_b, r - 1), ("误差", ss_e, df_e)],
                       columns=["变异来源", "SS", "df"])
    tab["MS"] = tab["SS"] / tab["df"]
    mse = tab.loc[tab["变异来源"] == "误差", "MS"].iloc[0]
    tab["F"] = np.where(tab["变异来源"] == "误差", np.nan, tab["MS"] / mse)
    tab["p"] = [np.nan if not np.isfinite(f) else stats.f.sf(f, d, df_e)
                for f, d in zip(tab["F"], tab["df"])]
    fitted = (df.groupby(treat)[y].transform("mean")
              + df.groupby(rep)[y].transform("mean") - grand)
    resid = df[y] - fitted
    return tab, {"mse_error": mse, "df_error": df_e, "resid": resid,
                 "grand": grand, "n_total": len(df)}


def anova_splitplot(df: pd.DataFrame, y: str, whole: str, sub: str,
                    rep: str) -> tuple[pd.DataFrame, dict]:
    grand = df[y].mean()
    a, b, r = df[whole].nunique(), df[sub].nunique(), df[rep].nunique()

    m_rep = df.groupby(rep)[y].mean()
    m_a = df.groupby(whole)[y].mean()
    m_b = df.groupby(sub)[y].mean()
    m_ab = df.groupby([whole, rep])[y].mean()      # 主区单元
    m_abx = df.groupby([whole, sub])[y].mean()     # 处理组合单元

    ss_tot = ((df[y] - grand) ** 2).sum()
    ss_rep = a * b * ((m_rep - grand) ** 2).sum()
    ss_a = r * b * ((m_a - grand) ** 2).sum()
    ss_ea = b * sum((m_ab.loc[k] - m_a.loc[k[0]] - m_rep.loc[k[1]] + grand) ** 2
                    for k in m_ab.index)
    ss_b = r * a * ((m_b - grand) ** 2).sum()
    ss_ab = r * sum((m_abx.loc[k] - m_a.loc[k[0]] - m_b.loc[k[1]] + grand) ** 2
                    for k in m_abx.index)
    ss_eb = ss_tot - ss_rep - ss_a - ss_ea - ss_b - ss_ab

    df_ea = (r - 1) * (a - 1)
    df_eb = a * (r - 1) * (b - 1)
    tab = pd.DataFrame([
        ("区组", ss_rep, r - 1),
        (f"主区因子 {whole}", ss_a, a - 1),
        ("主区误差", ss_ea, df_ea),
        (f"副区因子 {sub}", ss_b, b - 1),
        ("交互作用", ss_ab, (a - 1) * (b - 1)),
        ("副区误差", ss_eb, df_eb),
    ], columns=["变异来源", "SS", "df"])
    tab["MS"] = tab["SS"] / tab["df"]

    ms = dict(zip(tab["变异来源"], tab["MS"]))
    fs, ps = [], []
    for name in tab["变异来源"]:
        if name == "主区误差" or name == "副区误差":
            fs.append(np.nan); ps.append(np.nan)
        elif name in {"区组", f"主区因子 {whole}"}:
            f = ms[name] / ms["主区误差"]
            fs.append(f); ps.append(stats.f.sf(f, tab.loc[tab["变异来源"] == name, "df"].iloc[0], df_ea))
        else:
            f = ms[name] / ms["副区误差"]
            fs.append(f); ps.append(stats.f.sf(f, tab.loc[tab["变异来源"] == name, "df"].iloc[0], df_eb))
    tab["F"] = fs
    tab["p"] = ps

    # 副区误差 = 区组×副区 + 三因素交互（小区内无副区重复观测，故二者合并作误差项）。
    # 残差取 y - (ȳ_AB + ȳ_AS - ȳ_A)，其平方和恰等于副区误差平方和，df = a(r-1)(b-1)。
    ifit = (df.groupby([whole, rep])[y].transform("mean")
            + df.groupby([whole, sub])[y].transform("mean")
            - df.groupby(whole)[y].transform("mean"))
    resid = df[y] - ifit
    return tab, {"mse_error": ms["副区误差"], "df_error": df_eb,
                 "mse_whole": ms["主区误差"], "df_whole": df_ea,
                 "resid": resid, "grand": grand, "n_total": len(df),
                 "a": a, "b": b, "r": r}


# ---------------------------------------------------------------- 多重比较

def _letters(pairs: list[tuple[str, str, float]], means: pd.Series, alpha: float = 0.05) -> dict[str, str]:
    """由两两 p 值生成显著性字母（极大团法，保证同字母者差异不显著）。"""
    names = means.index.tolist()
    n = len(names)
    if n == 1:
        return {names[0]: "a"}
    idx = {k: i for i, k in enumerate(names)}
    neigh = {i: set() for i in range(n)}
    for a_, b_, p in pairs:
        if p > alpha and a_ in idx and b_ in idx:
            i, j = idx[a_], idx[b_]
            neigh[i].add(j)
            neigh[j].add(i)

    cliques: list[set[int]] = []

    def bk(r_: set, p_: set, x_: set):
        if not p_ and not x_:
            cliques.append(set(r_))
            return
        for v in list(p_):
            bk(r_ | {v}, p_ & neigh[v], x_ & neigh[v])
            p_ = p_ - {v}
            x_ = x_ | {v}

    bk(set(), set(range(n)), set())
    uniq: list[set[int]] = []
    for c in sorted(cliques, key=len, reverse=True):
        if not any(c <= u for u in uniq):
            uniq.append(c)
    # 字母顺序按组内最高均值降序，使 a 对应最高组（中文期刊惯例）
    uniq.sort(key=lambda c: (-max(means.iloc[i] for i in c), -len(c), min(c)))

    labels = {i: "" for i in range(n)}
    for k, c in enumerate(uniq):
        ch = chr(ord("a") + k) if k < 26 else f"({k + 1})"
        for i in c:
            labels[i] += ch
    return {names[i]: "".join(sorted(labels[i])) for i in range(n)}


def compare_tukey(means: pd.Series, sems: pd.Series, mse: float, df_err: int,
                  n_rep: int, alpha: float = 0.05):
    k = len(means)
    pairs = []
    for i in range(k):
        for j in range(i + 1, k):
            diff = abs(means.iloc[i] - means.iloc[j])
            q = diff / np.sqrt(mse / n_rep)
            p = stats.studentized_range.sf(q, k, df_err) if q > 0 else 1.0
            pairs.append((means.index[i], means.index[j], float(p)))
    return pairs


def compare_lsd(means: pd.Series, mse: float, df_err: int, n_rep: int,
                alpha: float = 0.05):
    pairs = []
    se = np.sqrt(2 * mse / n_rep)
    for i in range(len(means)):
        for j in range(i + 1, len(means)):
            t = abs(means.iloc[i] - means.iloc[j]) / se if se > 0 else 0.0
            p = 2 * stats.t.sf(t, df_err)
            pairs.append((means.index[i], means.index[j], float(p)))
    return pairs


def mean_table(df: pd.DataFrame, y: str, keys: list[str], mse: float, df_err: int,
               n_rep: int, method: str) -> pd.DataFrame:
    g = df.groupby(keys)[y]
    means = g.mean()
    out = pd.DataFrame({
        "均值": means.values,
        "标准误": g.sem().values,
        "n": g.size().values,
    }, index=means.index)
    if method == "tukey":
        pairs = compare_tukey(means, out["标准误"], mse, df_err, n_rep)
    else:
        pairs = compare_lsd(means, mse, df_err, n_rep)
    letters = _letters(pairs, means)
    out["字母"] = [letters[k] for k in means.index]
    return out.reset_index()


# ---------------------------------------------------------------- 输出

def fmt(v, nd=2):
    return "—" if v is None or (isinstance(v, float) and not np.isfinite(v)) else f"{v:.{nd}f}"


def method_text(design: str, whole: str | None, sub: str | None,
                rep: str | None, a: int, b: int, r: int, mc: str) -> str:
    mc_cn = {"tukey": "Tukey HSD 法", "lsd": "LSD 法"}[mc]
    if design == "crd":
        return (f"试验采用完全随机设计，共 {a} 个处理，重复 {r} 次。数据经 Excel 整理后，"
                f"使用 Python（pandas、SciPy）进行单因素方差分析，处理间差异采用 {mc_cn}进行多重比较（α=0.05）。")
    if design == "rcbd":
        return (f"试验采用随机区组设计，设 {a} 个处理，重复 {r} 次。"
                f"使用 Python（pandas、SciPy）进行方差分析，区组作为区组项处理，"
                f"处理间差异采用 {mc_cn}进行多重比较（α=0.05）。")
    return (f"试验采用裂区设计，主区为{whole}（{a} 个水平），副区为{sub}（{b} 个水平），重复 {r} 次。"
            f"使用 Python（pandas、SciPy）进行方差分析：主区效应以主区误差项检验，"
            f"副区效应及主区×副区交互作用以副区误差项检验；"
            f"{whole}与{sub}各水平间差异采用 {mc_cn}进行多重比较（α=0.05）。")


def analyze_one(df: pd.DataFrame, y: str, args, sheet_name: str) -> dict:
    ycol = y
    if args.design == "crd":
        tab, info = anova_crd(df, ycol, args.treat)
        cells = [args.treat]
        mt = mean_table(df, ycol, [args.treat], info["mse_error"], info["df_error"],
                        int(len(df) / df[args.treat].nunique()), args.mc)
        method = method_text("crd", None, None, None,
                             df[args.treat].nunique(), 1,
                             int(len(df) / df[args.treat].nunique()), args.mc)
    elif args.design == "rcbd":
        if not args.rep:
            raise SystemExit("rcbd 设计需要 --rep 指定区组列")
        tab, info = anova_rcbd(df, ycol, args.treat, args.rep)
        cells = [args.treat, args.rep]
        mt = mean_table(df, ycol, [args.treat], info["mse_error"], info["df_error"],
                        df[args.rep].nunique(), args.mc)
        method = method_text("rcbd", None, None, args.rep,
                             df[args.treat].nunique(), 1, df[args.rep].nunique(), args.mc)
    else:
        if not (args.whole and args.sub):
            raise SystemExit("splitplot 设计需要 --whole 与 --sub 指定主区、副区因子列")
        if not args.rep:
            raise SystemExit("splitplot 设计需要 --rep 指定区组列")
        tab, info = anova_splitplot(df, ycol, args.whole, args.sub, args.rep)
        cells = [args.whole, args.sub, args.rep]
        a, b, r = info["a"], info["b"], info["r"]
        mt_a = mean_table(df, ycol, [args.whole], info["mse_whole"], info["df_whole"],
                          r * b, args.mc)
        mt_b = mean_table(df, ycol, [args.sub], info["mse_error"], info["df_error"],
                          r * a, args.mc)
        mt_ab = mean_table(df, ycol, [args.whole, args.sub], info["mse_error"],
                           info["df_error"], r, args.mc)
        method = method_text("splitplot", args.whole, args.sub, args.rep, a, b, r, args.mc)

    resid = info["resid"]
    try:
        w_p = stats.shapiro(resid).pvalue if len(resid) >= 3 else np.nan
    except Exception:
        w_p = np.nan
    try:
        groups = [g[ycol].to_numpy(float) for _, g in df.groupby(cells[:2])]
        lev_p = stats.levene(*groups).pvalue if len(groups) > 1 else np.nan
    except Exception:
        lev_p = np.nan

    tab_out = tab.copy()
    tab_out["显著性"] = tab_out["p"].map(_star)

    res = {"indicator": sheet_name, "anova": tab_out, "method": method,
           "shapiro_p": w_p, "levene_p": lev_p, "n_total": len(df)}
    if args.design == "splitplot":
        res["means_main"] = mt_a
        res["means_sub"] = mt_b
        res["means_inter"] = mt_ab
    else:
        res["means"] = mt
    return res


def to_markdown(results: list[dict], path: Path, args) -> None:
    lines = ["# 方差分析结果", ""]
    for r in results:
        lines.append(f"## {r['indicator']}")
        lines.append("")
        lines.append("| 变异来源 | SS | df | MS | F | p | 显著性 |")
        lines.append("|---|---|---|---|---|---|---|")
        for _, row in r["anova"].iterrows():
            lines.append(f"| {row['变异来源']} | {fmt(row['SS'])} | {int(row['df'])} | "
                         f"{fmt(row['MS'])} | {fmt(row['F'])} | {fmt(row['p'], 4)} | {row['显著性']} |")
        lines.append("")
        tables = []
        if "means" in r:
            tables.append(("处理均值", r["means"]))
        else:
            tables += [("主区因子均值", r["means_main"]), ("副区因子均值", r["means_sub"]),
                       ("处理组合均值", r["means_inter"])]
        for title, mt in tables:
            cols = [c for c in mt.columns]
            lines.append(f"**{title}**")
            lines.append("")
            lines.append("| " + " | ".join(cols) + " |")
            lines.append("|" + "|".join(["---"] * len(cols)) + "|")
            for _, row in mt.iterrows():
                vals = []
                for c in cols:
                    v = row[c]
                    vals.append(fmt(v) if isinstance(v, (int, float, np.floating)) else str(v))
                lines.append("| " + " | ".join(vals) + " |")
            lines.append("")
        lines.append(f"残差正态性（Shapiro-Wilk）p = {fmt(r['shapiro_p'], 4)}；"
                     f"方差齐性（Levene）p = {fmt(r['levene_p'], 4)}。")
        lines.append("")
    lines.append("## 方法段（可直接用于论文）")
    lines.append("")
    lines.append(results[0]["method"] if results else "")
    lines.append("")
    lines.append("注：同行不同小写字母表示差异显著（p<0.05）；** p<0.01，* p<0.05，ns 不显著。")
    path.write_text("\n".join(lines), encoding="utf-8")


def main() -> None:
    ap = argparse.ArgumentParser(description="田间试验方差分析与多重比较")
    ap.add_argument("--input", required=True, help="输入表（.xlsx/.xls/.csv）")
    ap.add_argument("--sheet", default=None, help="工作表名")
    ap.add_argument("--value", action="append", required=True,
                    help="指标列名，可重复指定多个：--value 株高 --value 叶面积")
    ap.add_argument("--design", required=True, choices=["crd", "rcbd", "splitplot"])
    ap.add_argument("--treat", default=None, help="处理列（crd/rcbd）")
    ap.add_argument("--whole", default=None, help="主区因子列（splitplot）")
    ap.add_argument("--sub", default=None, help="副区因子列（splitplot）")
    ap.add_argument("--rep", default=None, help="区组/重复列")
    ap.add_argument("--mc", default=None, choices=["tukey", "lsd"],
                    help="多重比较方法，默认 crd/rcbd 用 tukey，splitplot 用 lsd")
    ap.add_argument("--outdir", default=None)
    args = ap.parse_args()

    if args.design in {"crd", "rcbd"} and not args.treat:
        raise SystemExit(f"{args.design} 设计需要 --treat 指定处理列")
    if args.mc is None:
        args.mc = "tukey" if args.design in {"crd", "rcbd"} else "lsd"

    src = Path(args.input)
    if not src.exists():
        raise SystemExit(f"输入文件不存在：{src}")
    raw = load_table(src, args.sheet)
    raw.columns = [str(c).strip() for c in raw.columns]

    cells = {"crd": [args.treat], "rcbd": [args.treat, args.rep],
             "splitplot": [args.whole, args.sub, args.rep]}[args.design]
    for c in cells:
        if c not in raw.columns:
            raise SystemExit(f"列 {c} 不存在。现有列：{' | '.join(raw.columns)}")

    results, kept = [], []
    for y in args.value:
        if y not in raw.columns:
            print(f"跳过：列 {y} 不存在")
            continue
        d = raw[cells + [y]].copy()
        d[y] = to_number(d[y])
        n_before = len(d)
        d = d.dropna(subset=[y])
        d = d[d[y].notna()]
        if len(d) < n_before:
            print(f"提示：{y} 有 {n_before - len(d)} 行缺失被剔除")
        check_balanced(d, cells)
        results.append(analyze_one(d, y, args, y))
        kept.append(d)

    if not results:
        raise SystemExit("没有可分析的指标")

    outdir = Path(args.outdir) if args.outdir else src.with_name("out_stats")
    outdir.mkdir(parents=True, exist_ok=True)
    xlsx = outdir / f"{src.stem}_方差分析.xlsx"
    with pd.ExcelWriter(xlsx, engine="openpyxl") as w:
        for r in results:
            name = r["indicator"][:28]
            row = 0
            r["anova"].to_excel(w, sheet_name=name, index=False, startrow=row)
            row += len(r["anova"]) + 2
            blocks = ([("处理均值", r["means"])] if "means" in r else
                      [("主区因子均值", r["means_main"]),
                       ("副区因子均值", r["means_sub"]),
                       ("处理组合均值", r["means_inter"])])
            for title, mt in blocks:
                pd.DataFrame([[title]]).to_excel(w, sheet_name=name, index=False,
                                                 header=False, startrow=row)
                row += 1
                mt.to_excel(w, sheet_name=name, index=False, startrow=row)
                row += len(mt) + 2
            pd.DataFrame([["残差正态性 Shapiro-Wilk p", r["shapiro_p"]],
                          ["方差齐性 Levene p", r["levene_p"]],
                          ["字母说明", "同列不同小写字母表示差异显著（p<0.05）"]],
                         columns=["检验", "值"]).to_excel(w, sheet_name=name,
                                                          index=False, startrow=row)
        pd.DataFrame([
            ("设计", args.design),
            ("区组列", args.rep or "无"),
            ("主区因子", args.whole or "无"),
            ("副区因子", args.sub or "无"),
            ("多重比较", args.mc),
            ("方法描述", results[0]["method"]),
            ("字母说明", "同行不同小写字母表示差异显著（p<0.05）"),
            ("显著性标记", "** p<0.01; * p<0.05; ns 不显著"),
        ], columns=["项目", "说明"]).to_excel(w, sheet_name="说明", index=False)

    md = outdir / "stats.md"
    to_markdown(results, md, args)

    print("【结果】")
    for r in results:
        print(f"\n== {r['indicator']} ==")
        print(r["anova"].to_string(index=False))
        mt = r.get("means") or r.get("means_inter")
        print(mt.to_string(index=False))
    print(f"\n【输出】\n  {xlsx}\n  {md}")
    print("\n【方法段】\n" + results[0]["method"])


if __name__ == "__main__":
    main()
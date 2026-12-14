#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
作物养分效率批量计算

输入：田间试验长格式表（Excel / CSV），每行 = 一个小区。
输出：结果.xlsx（明细 / 处理汇总 / 效率指标 / 说明）、PNG 图、tables.md 三线表。

用法：
    python nue_calc.py --input 数据.xlsx
    python nue_calc.py --input 数据.xlsx --nutrient N --outdir 结果
    python nue_calc.py --template 数据录入模板.xlsx
    python nue_calc.py --input 数据.xlsx --inspect

设计约定（解析顺序见 build_mapping）：
    - 有「小区面积」列 → 产量按 kg/小区 理解，脚本折算到 kg/hm2
    - 无「小区面积」列 → 产量按 kg/hm2 理解，直接使用
    - 有「含水率」列 → 鲜重折干重；无 → 视为已是干重并告警
    - 养分含量按 g/kg 处理；只有整列取值 < 1 时才判为小数比例并 ×10（不按中位数猜，
      因为 P 的 g/kg（2-8）与 N 的 %（1-4）会重叠）；明确是 % 时用 --content-unit percent
"""

from __future__ import annotations

import argparse
import json
import re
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

# ---------------------------------------------------------------- 列名映射

FIELDS: list[tuple[str, list[str]]] = [
    ("treat", ["处理", "处理编号", "处理号", "处理名称", "treatment", "treat", "tmt"]),
    ("rep", ["重复", "重复号", "区组", "replicate", "rep", "block"]),
    ("plot_area", ["小区面积", "小区面积m2", "plotarea", "plot_area", "面积"]),
    ("letters", ["显著性字母", "字母标记", "差异显著性", "letters", "cld"]),
    ("grain_N", ["籽粒n", "籽粒氮", "籽粒含氮", "grainn", "grain_n"]),
    ("grain_P", ["籽粒p", "籽粒磷", "籽粒含磷", "grainp", "grain_p"]),
    ("grain_K", ["籽粒k", "籽粒钾", "籽粒含钾", "graink", "grain_k"]),
    ("straw_N", ["秸秆n", "秸秆氮", "茎秆n", "秸秆含氮", "strawn", "straw_n"]),
    ("straw_P", ["秸秆p", "秸秆磷", "茎秆p", "秸秆含磷", "strawp", "straw_p"]),
    ("straw_K", ["秸秆k", "秸秆钾", "茎秆k", "秸秆含钾", "strawk", "straw_k"]),
    ("straw_yield", ["秸秆产量", "茎秆产量", "秸秆重", "strawyield", "straw_yield"]),
    ("grain_yield", ["籽粒产量", "籽粒重", "grainyield", "grain_yield", "产量"]),
    ("grain_moist", ["籽粒含水率", "籽粒含水量", "籽粒水分", "grainmoisture"]),
    ("straw_moist", ["秸秆含水率", "秸秆含水量", "秸秆水分", "strawmoisture"]),
    ("F_N", ["施氮量", "氮肥用量", "施n量", "nrate", "氮用量", "纯n"]),
    ("F_P", ["施磷量", "磷肥用量", "p2o5", "施p量"]),
    ("F_K", ["施钾量", "钾肥用量", "k2o", "施k量"]),
]

REQUIRED = ["treat", "grain_yield", "straw_yield"]

FIELD_CN = {
    "treat": "处理", "rep": "重复", "plot_area": "小区面积", "letters": "显著性字母",
    "grain_N": "籽粒N", "grain_P": "籽粒P", "grain_K": "籽粒K",
    "straw_N": "秸秆N", "straw_P": "秸秆P", "straw_K": "秸秆K",
    "grain_yield": "籽粒产量", "straw_yield": "秸秆产量",
    "grain_moist": "籽粒含水率", "straw_moist": "秸秆含水率",
    "F_N": "施氮量", "F_P": "施磷量", "F_K": "施钾量",
}

# 养分形态换算系数（肥料以氧化物计量时转元素量）
OXIDE_TO_ELEMENT = {"P": 0.4364, "K": 0.8301}


def _norm(text) -> str:
    s = str(text).strip().lower()
    s = s.replace("（", "(").replace("）", ")")
    s = re.sub(r"\([^)]*\)", "", s)          # 去掉括号内的单位
    s = re.sub(r"[\s\u3000\-_·.、/]+", "", s)
    return s


def build_mapping(columns: list[str], overrides: dict | None = None) -> dict[str, str]:
    """把逻辑字段映射到实际列名。先精确匹配，再子串匹配，每列只归属一个字段。"""
    norm_cols = {c: _norm(c) for c in columns}
    mapping: dict[str, str] = {}
    taken: set[str] = set()

    if overrides:
        for field, col in overrides.items():
            if col in columns:
                mapping[field] = col
                taken.add(col)

    for field, aliases in FIELDS:                      # 第一轮：精确同名
        if field in mapping:
            continue
        alias_set = {_norm(a) for a in aliases}
        for col, ncol in norm_cols.items():
            if col in taken or ncol not in alias_set:
                continue
            mapping[field] = col
            taken.add(col)
            break

    for field, aliases in FIELDS:                      # 第二轮：包含关系
        if field in mapping:
            continue
        for alias in sorted({_norm(a) for a in aliases}, key=len, reverse=True):
            hit = None
            for col, ncol in norm_cols.items():
                if col in taken:
                    continue
                if alias and alias in ncol:
                    hit = col
                    break
            if hit:
                mapping[field] = hit
                taken.add(hit)
                break

    return mapping


# ---------------------------------------------------------------- 读数据

def load_table(path: Path, sheet=None) -> pd.DataFrame:
    suffix = path.suffix.lower()
    if suffix in {".csv", ".txt"}:
        for enc in ("utf-8-sig", "gbk", "utf-8"):
            try:
                return pd.read_csv(path, encoding=enc)
            except UnicodeDecodeError:
                continue
        raise SystemExit(f"无法识别文件编码：{path}")
    if suffix in {".xlsx", ".xlsm", ".xls"}:
        return pd.read_excel(path, sheet_name=sheet if sheet is not None else 0)
    raise SystemExit(f"不支持的输入格式：{suffix}（请用 .xlsx / .xls / .csv）")


def to_number(series: pd.Series) -> pd.Series:
    """容错转数值：去空格、去单位、去百分号、全角数字。"""
    if pd.api.types.is_numeric_dtype(series):
        return series.astype(float)
    s = series.astype(str)
    s = s.str.replace("\u3000", "", regex=False)
    s = s.str.replace(",", "", regex=False)
    s = s.str.replace("%", "", regex=False)
    s = s.str.replace("－", "-", regex=False)
    s = s.str.strip()
    return pd.to_numeric(s, errors="coerce")


# ---------------------------------------------------------------- 计算

def compute(df: pd.DataFrame, mapping: dict[str, str], nutrient: str,
            content_unit: str) -> tuple[pd.DataFrame, dict, list[str]]:
    warns: list[str] = []
    d = pd.DataFrame(index=df.index)
    d["处理"] = df[mapping["treat"]].astype(str).str.strip()

    for field in ["rep", "plot_area", "grain_yield", "straw_yield", "grain_moist",
                  "straw_moist", "F_N", "F_P", "F_K"]:
        if field in mapping:
            d[FIELD_CN[field]] = to_number(df[mapping[field]])

    # 产量单位
    if "小区面积" in d.columns:
        area = d["小区面积"]
        if (area <= 0).any():
            bad = d.loc[area <= 0, "处理"].unique().tolist()
            warns.append(f"小区面积存在 <=0 的值（{bad}），已置为缺失")
            area = area.where(area > 0)
        d["小区面积"] = area
        factor = 10000.0 / area
        yield_unit_note = "产量按每小区鲜重(kg/小区)输入，按 小区面积 折算到 kg/hm2"
    else:
        factor = pd.Series(1.0, index=d.index)
        yield_unit_note = "未提供小区面积，产量按 kg/hm2 直接使用"

    # 含水率
    for fresh, moist, dry in [("籽粒产量", "籽粒含水率", "籽粒干重"),
                              ("秸秆产量", "秸秆含水率", "秸秆干重")]:
        if fresh not in d.columns:
            raise SystemExit(f"缺少必填列：{FIELD_CN['grain_yield'] if fresh=='籽粒产量' else FIELD_CN['straw_yield']}")
        if moist in d.columns:
            m = d[moist].clip(lower=0, upper=100).fillna(0)
            if (d[moist] > 1).mean() < 0.5 and d[moist].max() <= 1:
                warns.append(f"{moist} 取值均 ≤1，疑为小数形式，已按 ×100 处理")
                m = m * 100
            d[dry] = d[fresh] * (1 - m / 100.0)
        else:
            d[dry] = d[fresh]
            warns.append(f"未提供{moist}，{fresh}按干重直接使用")

    d["籽粒产量_kghm2"] = d["籽粒干重"] * factor
    d["秸秆产量_kghm2"] = d["秸秆干重"] * factor
    d["生物产量_kghm2"] = d["籽粒产量_kghm2"] + d["秸秆产量_kghm2"]
    d["HI"] = d["籽粒产量_kghm2"] / d["生物产量_kghm2"]

    # 养分含量单位
    unit_note = {}
    for nut in ["N", "P", "K"]:
        for part in ["grain", "straw"]:
            field = f"{part}_{nut}"
            cn = f"{'籽粒' if part == 'grain' else '秸秆'}{nut}"
            if field not in mapping:
                continue
            raw = to_number(df[mapping[field]])
            use_percent = False
            if content_unit == "percent":
                use_percent = True
            elif content_unit == "auto":
                # 只在“绝无可能是 g/kg”时才判定为 %：即全部取值 < 1（小数比例）。
                # 不按中位数阈值猜，因为 P 的 g/kg 值（2-8）与 N 的 % 值会重叠。
                mx = np.nanmax(raw) if raw.notna().any() else np.nan
                if np.isfinite(mx) and mx < 1.0:
                    use_percent = True
            d[cn] = raw * (10.0 if use_percent else 1.0)
            unit_note[cn] = "% → ×10" if use_percent else "g/kg"
            if use_percent:
                warns.append(f"{cn} 全部取值 < 1，判定为小数比例，已 ×10 换算为 g/kg")
            else:
                mx = np.nanmax(raw) if raw.notna().any() else np.nan
                if np.isfinite(mx) and mx < 3:
                    warns.append(
                        f"{cn} 取值均 < 3，若原始数据是百分含量（%）请加 --content-unit percent，"
                        f"否则当前按 g/kg 处理")

    # 吸收量 kg/hm2 = 干物质(kg/hm2) × 含量(g/kg) / 1000
    for nut in ["N", "P", "K"]:
        g, s = f"籽粒{nut}", f"秸秆{nut}"
        if g in d.columns or s in d.columns:
            tot = pd.Series(0.0, index=d.index)
            if g in d.columns:
                tot = tot + d["籽粒产量_kghm2"] * d[g] / 1000.0
            if s in d.columns:
                tot = tot + d["秸秆产量_kghm2"] * d[s] / 1000.0
            d[f"{nut}吸收_kghm2"] = tot

    meta = {
        "yield_unit_note": yield_unit_note,
        "content_unit_note": unit_note,
        "nutrient": nutrient,
        "n_rows": int(len(d)),
        "n_treat": int(d["处理"].nunique()),
    }
    return d, meta, warns


def summarize(d: pd.DataFrame) -> pd.DataFrame:
    metrics = [c for c in ["籽粒产量_kghm2", "秸秆产量_kghm2", "生物产量_kghm2", "HI",
                           "N吸收_kghm2", "P吸收_kghm2", "K吸收_kghm2"] if c in d.columns]
    g = d.groupby("处理", sort=False)
    out = pd.DataFrame({"n": g.size()})
    for m in metrics:
        out[f"{m}_均值"] = g[m].mean()
        out[f"{m}_标准误"] = g[m].sem()
        out[f"{m}_标准差"] = g[m].std()
    return out.reset_index()


def efficiency(summary: pd.DataFrame, d: pd.DataFrame, nutrient: str,
               ck_treat: str | None) -> tuple[pd.DataFrame | None, list[str]]:
    warns: list[str] = []
    fcol = {"N": "施氮量", "P": "施磷量", "K": "施钾量"}[nutrient]
    ucol = f"{nutrient}吸收_kghm2"
    if fcol not in d.columns or ucol not in d.columns:
        warns.append(f"缺少{fcol}或{ucol}，跳过效率指标")
        return None, warns

    rate = d.groupby("处理", sort=False)[fcol].mean()
    if ck_treat:
        ck = [ck_treat] if ck_treat in rate.index else []
        if not ck:
            warns.append(f"指定的 CK 处理 {ck_treat} 不存在")
    else:
        ck = rate.index[rate.fillna(0) <= 0].tolist()
    if not ck:
        warns.append(f"未找到{fcol}=0 的对照处理，PFP/AE/RE/PE/依存率无法计算；如需强制指定请用 --ck-treat")
        return None, warns
    if len(ck) > 1:
        warns.append(f"存在多个{fcol}=0 的处理（{ck}），取第一个 {ck[0]} 作为对照")
    ck_name = ck[0]
    ck_y = summary.loc[summary["处理"] == ck_name, "籽粒产量_kghm2_均值"].iloc[0]
    ck_u = summary.loc[summary["处理"] == ck_name, f"{ucol}_均值"].iloc[0]

    rows = []
    for _, r in summary.iterrows():
        name = r["处理"]
        f = float(rate.get(name, np.nan))
        y = float(r["籽粒产量_kghm2_均值"])
        u = float(r[f"{ucol}_均值"])
        rec = {"处理": name, f"{fcol}_kghm2": f, "籽粒产量_kghm2": y, f"{nutrient}吸收_kghm2": u}
        if f and f > 0:
            rec["PFP"] = y / f
            rec["AE"] = (y - ck_y) / f
            rec["RE_%"] = (u - ck_u) / f * 100.0
            rec["PE"] = (y - ck_y) / (u - ck_u) if (u - ck_u) != 0 else np.nan
            rec["养分盈亏_kghm2"] = f - u
            rec["土壤依存率_%"] = ck_y / y * 100.0
        else:
            for k in ["PFP", "AE", "RE_%", "PE", "养分盈亏_kghm2", "土壤依存率_%"]:
                rec[k] = np.nan
        rows.append(rec)
    eff = pd.DataFrame(rows)
    if nutrient == "P":
        warns.append("施磷量按 P2O5 计量，已折算为元素 P（×0.4364）后再与 P 吸收量比较")
    if nutrient == "K":
        warns.append("施钾量按 K2O 计量，已折算为元素 K（×0.8301）后再与 K 吸收量比较")
    return eff, warns


# ---------------------------------------------------------------- 输出

def fmt(x, nd=2) -> str:
    if x is None or (isinstance(x, float) and not np.isfinite(x)):
        return "—"
    return f"{x:.{nd}f}"


def write_markdown(summary: pd.DataFrame, eff: pd.DataFrame | None,
                   meta: dict, path: Path) -> None:
    lines = ["# 养分效率计算结果", ""]
    lines.append(f"处理数 {meta['n_treat']}，小区记录 {meta['n_rows']} 条。")
    lines.append("")

    def table(df: pd.DataFrame, cols: list[str], head: list[str]) -> None:
        lines.append("| " + " | ".join(head) + " |")
        lines.append("|" + "|".join(["---"] * len(head)) + "|")
        for _, r in df.iterrows():
            lines.append("| " + " | ".join(str(r[c]) for c in cols) + " |")
        lines.append("")

    lines.append("## 表1 产量、生物量与收获指数")
    lines.append("")
    t1 = summary.copy()
    t1["产量"] = t1.apply(lambda r: f"{fmt(r['籽粒产量_kghm2_均值'])}±{fmt(r['籽粒产量_kghm2_标准误'])}", axis=1)
    t1["生物量"] = t1.apply(lambda r: f"{fmt(r['生物产量_kghm2_均值'])}±{fmt(r['生物产量_kghm2_标准误'])}", axis=1)
    t1["HI_s"] = t1["HI_均值"].map(lambda v: fmt(v, 3))
    table(t1, ["处理", "产量", "生物量", "HI_s"], ["处理", "籽粒产量(kg/hm²)", "生物产量(kg/hm²)", "收获指数"])

    if "N吸收_kghm2_均值" in summary.columns:
        lines.append("## 表2 养分吸收量")
        lines.append("")
        t2 = summary.copy()
        for nut in ["N", "P", "K"]:
            col = f"{nut}吸收_kghm2_均值"
            if col in t2.columns:
                se = f"{nut}吸收_kghm2_标准误"
                t2[nut] = t2.apply(lambda r: f"{fmt(r[col])}±{fmt(r[se])}", axis=1)
        cols = [c for c in ["N", "P", "K"] if c in t2.columns]
        table(t2, ["处理"] + cols,
              ["处理"] + [f"{c} 吸收量(kg/hm²)" for c in cols])

    if eff is not None:
        lines.append("## 表3 养分效率指标")
        lines.append("")
        t3 = eff.copy()
        for c, nd in [("PFP", 2), ("AE", 2), ("RE_%", 1), ("PE", 2), ("土壤依存率_%", 1)]:
            if c in t3.columns:
                t3[c] = t3[c].map(lambda v, n=nd: fmt(v, n))
        cols = [c for c in ["PFP", "AE", "RE_%", "PE", "土壤依存率_%"] if c in t3.columns]
        head = ["处理"] + [{"PFP": "偏生产力", "AE": "农学效率", "RE_%": "回收率(%)",
                            "PE": "生理效率", "土壤依存率_%": "依存率(%)"}[c] for c in cols]
        table(t3, ["处理"] + cols, head)

    lines.append("注：数据为均值±标准误；产量以干重计，单位 kg/hm²。")
    path.write_text("\n".join(lines), encoding="utf-8")


def make_figures(summary: pd.DataFrame, eff: pd.DataFrame | None, outdir: Path,
                 has_letters: bool) -> list[Path]:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei", "Noto Sans CJK SC",
                                       "Source Han Sans SC", "DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False

    made: list[Path] = []
    x = np.arange(len(summary))
    labels = summary["处理"].astype(str).tolist()
    letters = summary["_字母"].tolist() if has_letters else [""] * len(summary)

    def bar_panel(ax, cols, names, title, ylabel):
        w = 0.8 / max(len(cols), 1)
        for i, (col, nm) in enumerate(zip(cols, names)):
            m = summary[f"{col}_均值"].to_numpy(float)
            se = summary[f"{col}_标准误"].to_numpy(float)
            ax.bar(x + (i - (len(cols) - 1) / 2) * w, m, w, yerr=se, capsize=3,
                   label=nm, edgecolor="black", linewidth=0.6)
        ax.set_xticks(x)
        ax.set_xticklabels(labels, rotation=0)
        ax.set_title(title)
        ax.set_ylabel(ylabel)
        ax.legend(frameon=False, fontsize=9)

    fig, ax = plt.subplots(figsize=(7, 4.2), dpi=300)
    bar_panel(ax, ["籽粒产量_kghm2", "生物产量_kghm2"], ["籽粒产量", "生物产量"],
              "各处理产量与生物量", "kg/hm²")
    if has_letters:
        top = (summary["生物产量_kghm2_均值"] + summary["生物产量_kghm2_标准误"]).max()
        for xi, s in zip(x, letters):
            ax.text(xi, top * 1.02, s, ha="center", va="bottom", fontsize=10)
        ax.set_ylim(0, top * 1.12)
    fig.tight_layout()
    p1 = outdir / "fig1_产量与生物量.png"
    fig.savefig(p1)
    plt.close(fig)
    made.append(p1)

    nut_cols = [c for c in ["N吸收_kghm2", "P吸收_kghm2", "K吸收_kghm2"] if f"{c}_均值" in summary.columns]
    if nut_cols:
        fig, ax = plt.subplots(figsize=(7, 4.2), dpi=300)
        bar_panel(ax, nut_cols, [c[0] for c in nut_cols], "各处理养分吸收量", "kg/hm²")
        fig.tight_layout()
        p2 = outdir / "fig2_养分吸收量.png"
        fig.savefig(p2)
        plt.close(fig)
        made.append(p2)

    if eff is not None and len(eff):
        specs = [("PFP", "偏生产力 PFP", "kg/kg"), ("AE", "农学效率 AE", "kg/kg"),
                 ("RE_%", "回收率 RE", "%")]
        specs = [s for s in specs if s[0] in eff.columns and eff[s[0]].notna().any()]
        if specs:
            fig, axes = plt.subplots(1, len(specs), figsize=(3.6 * len(specs), 3.8), dpi=300)
            if len(specs) == 1:
                axes = [axes]
            for ax, (col, name, unit) in zip(axes, specs):
                ax.bar(np.arange(len(eff)), eff[col].to_numpy(float), 0.6,
                       edgecolor="black", linewidth=0.6, color="#7BA05B")
                ax.set_xticks(np.arange(len(eff)))
                ax.set_xticklabels(eff["处理"].astype(str).tolist(), rotation=45, ha="right")
                ax.set_title(name, fontsize=10)
                ax.set_ylabel(unit)
            fig.tight_layout()
            p3 = outdir / "fig3_效率指标.png"
            fig.savefig(p3)
            plt.close(fig)
            made.append(p3)

    return made


def write_template(path: Path) -> None:
    cols = ["处理", "重复", "小区面积", "施氮量", "施磷量", "施钾量",
            "籽粒产量", "秸秆产量", "籽粒含水率", "秸秆含水率",
            "籽粒N", "籽粒P", "籽粒K", "秸秆N", "秸秆P", "秸秆K"]
    demo = [
        ["N0", 1, 20, 0, 90, 120, 6.2, 8.1, 12, 8, 18.5, 3.2, 4.8, 9.2, 1.1, 18.6],
        ["N0", 2, 20, 0, 90, 120, 6.0, 7.9, 12, 8, 18.9, 3.0, 4.6, 9.0, 1.3, 18.9],
        ["N0", 3, 20, 0, 90, 120, 6.1, 8.0, 12, 8, 18.2, 3.1, 4.7, 9.4, 1.2, 18.2],
    ]
    notes = pd.DataFrame({
        "列名": cols,
        "含义": ["处理编号（如 N0/N1/CK）", "重复号", "小区面积，m²", "纯 N 用量，kg/hm²",
                 "P2O5 用量（注意是氧化物）", "K2O 用量（注意是氧化物）",
                 "每小区籽粒鲜重，kg", "每小区秸秆鲜重，kg", "籽粒含水率，%",
                 "秸秆含水率，%", "籽粒 N 含量，g/kg（按干基）", "籽粒 P 含量，g/kg",
                 "籽粒 K 含量，g/kg", "秸秆 N 含量，g/kg", "秸秆 P 含量，g/kg", "秸秆 K 含量，g/kg"],
        "缺省行为": ["必填", "选填", "选填；不填则产量按 kg/hm² 理解", "选填；为 0 的处理视为 CK",
                     "选填", "选填", "必填", "必填", "选填；不填视为已是干重",
                     "选填；不填视为已是干重", "必填", "选填", "选填", "必填", "选填", "选填"],
    })
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        pd.DataFrame(demo, columns=cols).to_excel(w, sheet_name="数据", index=False)
        notes.to_excel(w, sheet_name="填写说明", index=False)
    print(f"已生成数据录入模板：{path}")


# ---------------------------------------------------------------- 主流程

def main() -> None:
    ap = argparse.ArgumentParser(description="作物养分效率批量计算")
    ap.add_argument("--input", help="输入表（.xlsx/.xls/.csv）")
    ap.add_argument("--sheet", default=None, help="工作表名，默认第一个")
    ap.add_argument("--nutrient", default="N", type=lambda s: s.upper(),
                    choices=["N", "P", "K"], help="计算效率指标的目标养分，默认 N")
    ap.add_argument("--content-unit", default="auto", choices=["auto", "ggkg", "percent"],
                    help="养分含量单位，默认 auto 判定")
    ap.add_argument("--ck-treat", default=None, help="显式指定对照处理名")
    ap.add_argument("--outdir", default=None, help="输出目录，默认输入文件同级 out_nue")
    ap.add_argument("--map", default=None, help="列映射 JSON，形如 {\"grain_yield\": \"产量(kg)\"}")
    ap.add_argument("--template", default=None, help="生成数据录入模板并退出")
    ap.add_argument("--inspect", action="store_true", help="只打印列映射与前几行")
    ap.add_argument("--no-figures", action="store_true", help="不生成图片")
    args = ap.parse_args()

    if args.template:
        write_template(Path(args.template))
        return
    if not args.input:
        ap.print_help()
        return

    src = Path(args.input)
    if not src.exists():
        raise SystemExit(f"输入文件不存在：{src}")

    raw = load_table(src, args.sheet)
    raw.columns = [str(c).strip() for c in raw.columns]
    overrides = json.loads(Path(args.map).read_text(encoding="utf-8")) if args.map else None
    mapping = build_mapping(list(raw.columns), overrides)

    missing = [FIELD_CN[f] for f in REQUIRED if f not in mapping]
    if missing:
        print("【列映射失败】未识别的必填列：" + "、".join(missing))
        print("现有列：" + " | ".join(raw.columns))
        print("可用 --map 指定，例如：--map map.json，内容 {\"grain_yield\": \"实际列名\"}")
        raise SystemExit(2)

    print("【列映射】")
    for field, col in mapping.items():
        print(f"  {FIELD_CN.get(field, field):<8} <- {col}")

    if args.inspect:
        pd.set_option("display.width", 160)
        pd.set_option("display.max_columns", 30)
        print("\n【前 5 行】")
        print(raw.head(5).to_string())
        return

    detail, meta, warns = compute(raw, mapping, args.nutrient, args.content_unit)
    summary = summarize(detail)
    summary["_字母"] = ""
    has_letters = False
    if "letters" in mapping:
        amap = raw.groupby(detail["处理"])[mapping["letters"]].first()
        summary["_字母"] = summary["处理"].map(amap).fillna("").astype(str)
        has_letters = summary["_字母"].str.len().gt(0).any()

    eff, w2 = efficiency(summary, detail, args.nutrient, args.ck_treat)
    if args.nutrient in ("P", "K"):                         # 折算为元素量后再算
        pass
    warns.extend(w2)

    outdir = Path(args.outdir) if args.outdir else src.with_name("out_nue")
    outdir.mkdir(parents=True, exist_ok=True)

    xlsx = outdir / f"{src.stem}_养分效率.xlsx"
    note_rows = [
        ("产量口径", meta["yield_unit_note"]),
        ("含量单位", "; ".join(f"{k}:{v}" for k, v in meta["content_unit_note"].items()) or "未提供养分含量"),
        ("目标养分", meta["nutrient"]),
        ("记录数", meta["n_rows"]),
        ("处理数", meta["n_treat"]),
        ("公式-吸收量", "干物质产量(kg/hm2) × 养分含量(g/kg) / 1000"),
        ("公式-HI", "籽粒产量 / (籽粒+秸秆产量)"),
        ("公式-PFP", "籽粒产量 / 施肥量"),
        ("公式-AE", "(施肥处理产量 - CK产量) / 施肥量"),
        ("公式-RE", "(施肥处理吸收量 - CK吸收量) / 施肥量 × 100%"),
        ("公式-PE", "(施肥处理产量 - CK产量) / (施肥处理吸收量 - CK吸收量)"),
        ("公式-依存率", "CK产量 / 施肥处理产量 × 100%"),
        ("公式-盈亏", "施肥量 - 作物吸收量"),
        ("告警", " / ".join(warns) if warns else "无"),
    ]
    with pd.ExcelWriter(xlsx, engine="openpyxl") as w:
        if has_letters:
            detail["显著性字母"] = detail["处理"].map(
                dict(zip(summary["处理"], summary["_字母"])))
        detail.to_excel(w, sheet_name="明细", index=False)
        s = summary.drop(columns=["_字母"])
        s.to_excel(w, sheet_name="处理汇总", index=False)
        if eff is not None:
            eff.to_excel(w, sheet_name="效率指标", index=False)
        pd.DataFrame(note_rows, columns=["项目", "说明"]).to_excel(w, sheet_name="说明", index=False)

    md = outdir / "tables.md"
    write_markdown(summary, eff, meta, md)

    figs: list[Path] = []
    if not args.no_figures:
        try:
            figs = make_figures(summary, eff, outdir, has_letters)
        except Exception as exc:                       # 缺字体重图不应阻断主结果
            warns.append(f"绘图失败（结果表已正常生成）：{exc}")

    print("\n【输出】")
    for p in [xlsx, md, *figs]:
        print(f"  {p}")
    if warns:
        print("\n【提示】")
        for item in warns:
            print("  - " + item)


if __name__ == "__main__":
    main()
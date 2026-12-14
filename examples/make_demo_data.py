#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成示例数据（真实结构 + 合理量级），用于验证脚本与演示用法。

运行：python make_demo_data.py
输出：养分效率_demo.xlsx、裂区试验_demo.xlsx
"""

from pathlib import Path

import numpy as np
import pandas as pd

HERE = Path(__file__).resolve().parent
rng = np.random.default_rng(20261214)


def cv(x, pct=0.06):
    return x * (1 + rng.normal(0, pct))


def make_nutrient_demo() -> Path:
    """油菜施氮量试验：4 个氮水平 × 3 次重复，小区面积 20 m²。"""
    rates = [0, 60, 120, 180]
    grain = [1245, 1672, 1926, 2008]          # 籽粒干重 kg/hm²
    grain_n = [31.5, 33.8, 35.2, 36.1]        # 籽粒 N g/kg
    straw_n = [6.4, 8.1, 9.3, 10.2]
    grain_p = [5.6, 5.9, 6.1, 6.2]
    straw_p = [1.5, 1.8, 2.0, 2.1]
    grain_k = [8.2, 8.7, 9.0, 9.1]
    straw_k = [19.8, 22.4, 24.1, 25.3]
    area = 20.0

    rows = []
    for k, f in enumerate(rates):
        for rep in (1, 2, 3):
            g = cv(grain[k], 0.055)
            s = g * cv(3.05, 0.05)
            gm, sm = cv(12.0, 0.04), cv(9.0, 0.05)
            rows.append([
                f"N{f}", rep, area, f, 90, 120,
                round(g / 10000 * area / (1 - gm / 100), 3),
                round(s / 10000 * area / (1 - sm / 100), 3),
                round(gm, 1), round(sm, 1),
                round(cv(grain_n[k], 0.03), 2), round(cv(grain_p[k], 0.04), 2),
                round(cv(grain_k[k], 0.04), 2),
                round(cv(straw_n[k], 0.05), 2), round(cv(straw_p[k], 0.05), 2),
                round(cv(straw_k[k], 0.05), 2),
            ])
    cols = ["处理", "重复", "小区面积", "施氮量", "施磷量", "施钾量",
            "籽粒产量", "秸秆产量", "籽粒含水率", "秸秆含水率",
            "籽粒N", "籽粒P", "籽粒K", "秸秆N", "秸秆P", "秸秆K"]
    path = HERE / "养分效率_demo.xlsx"
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        pd.DataFrame(rows, columns=cols).to_excel(w, sheet_name="数据", index=False)
        pd.DataFrame([
            ("说明", "模拟数据，仅用于演示与验证脚本，不代表真实试验结果"),
            ("设计", "施氮量 4 水平（0/60/120/180 kg·hm⁻²）× 3 次重复，小区面积 20 m²"),
            ("产量口径", "每小区鲜重 kg；含水率分别为 12%（籽粒）、9%（秸秆）"),
            ("养分含量", "g/kg，干基；磷钾肥料以 P2O5、K2O 计量"),
        ], columns=["项目", "说明"]).to_excel(w, sheet_name="说明", index=False)
    return path


def make_splitplot_demo() -> Path:
    """油菜裂区试验：主区密度 3 水平，副区除草剂 2 水平，3 次重复。"""
    dens = {"D1": 0.0, "D2": 260.0, "D3": 150.0}      # 对产量的效应
    herb = {"H0": 0.0, "H1": 240.0}
    inter = {"D1": 30.0, "D2": 0.0, "D3": -45.0}
    base = 1720.0

    rows = []
    for blk in (1, 2, 3):
        for d, d_eff in dens.items():
            for h, h_eff in herb.items():
                y = base + d_eff + h_eff + (inter[d] if h == "H1" else 0.0)
                rows.append([
                    blk, d, h,
                    round(cv(y, 0.045), 1),
                    round(cv(168 + d_eff * 0.02 + h_eff * 0.03, 0.03), 1),
                    round(cv(78 + d_eff * 0.05 + h_eff * 0.06, 0.05), 1),
                    round(cv(3.62 + h_eff * 0.0004, 0.02), 2),
                ])
    cols = ["区组", "密度", "除草剂", "籽粒产量", "株高", "有效角果数", "千粒重"]
    path = HERE / "裂区试验_demo.xlsx"
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        pd.DataFrame(rows, columns=cols).to_excel(w, sheet_name="数据", index=False)
        pd.DataFrame([
            ("说明", "模拟数据，仅用于演示与验证脚本"),
            ("设计", "裂区设计：主区为密度（D1/D2/D3），副区为除草剂（H0/H1），3 次重复，共 18 个小区"),
            ("指标", "籽粒产量 kg·hm⁻²、株高 cm、有效角果数 个/株、千粒重 g"),
        ], columns=["项目", "说明"]).to_excel(w, sheet_name="说明", index=False)
    return path


if __name__ == "__main__":
    print(make_nutrient_demo())
    print(make_splitplot_demo())
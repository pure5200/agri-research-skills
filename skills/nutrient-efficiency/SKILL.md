---
name: nutrient-efficiency
description: Compute crop nutrient uptake and nutrient-use-efficiency indicators from plot-level field trial data. Use when the user provides a long-format table (one row per plot) with treatment, replicate, plot yield and plant N/P/K content from a fertilizer, density, cultivar or water-fertilizer experiment (rapeseed, rice, wheat, maize, cotton, vegetables), and needs dry-matter yield, harvest index, nutrient uptake, partial factor productivity (PFP), agronomic efficiency (AE), fertilizer recovery efficiency (RE), physiological efficiency (PE), soil nutrient dependence, or nutrient balance. Triggers include 养分吸收量、养分利用效率、偏生产力、农学效率、肥料回收率、生理效率、土壤养分依存率、氮肥利用率 的计算，以及"把这个试验的养分效率算出来""出一张三线表""画养分吸收柱状图". Also use to standardise unit conventions of nutrient data before manuscript writing.
---

# 作物养分效率计算

把小区级原始数据换成论文可用的吸收量、效率指标、三线表和图。所有公式写死在脚本里，不要手算，也不要改脚本输出。

## 一、先看列映射，再算

```bash
python scripts/nue_calc.py --input 数据.xlsx --inspect
```

`--inspect` 只打印列映射和前 5 行，不产出结果。逐条核对每个逻辑字段落到了哪一列，尤其是同时存在「籽粒产量」「秸秆产量」「产量」三列时。

必填：处理、籽粒产量、秸秆产量。缺任何一个，脚本会报错并列出现有列名；这时用 `--map map.json` 显式指定：

```json
{"grain_yield": "产量(kg/20m2)", "straw_yield": "茎秆重"}
```

可用字段名：`treat` `rep` `plot_area` `grain_yield` `straw_yield` `grain_moist` `straw_moist` `grain_N` `grain_P` `grain_K` `straw_N` `straw_P` `straw_K` `F_N` `F_P` `F_K` `letters`。

## 二、三条口径必须先确认，不许猜

| 口径 | 判定规则 | 出错后果 |
|---|---|---|
| 产量单位 | 有「小区面积」列 → 按 kg/小区 鲜重输入，脚本折算 kg/hm²；无该列 → 按 kg/hm² 直接使用 | 差 25 倍 |
| 含水率 | 有「含水率」列 → 鲜重折干重；无 → 视为已是干重（脚本会告警） | 吸收量系统性偏低 |
| 养分含量 | 默认 g/kg；整列取值 < 1 才判为小数比例并 ×10；明确是百分数时加 `--content-unit percent` | 差 10 倍 |

脚本不会按中位数猜单位，因为 P 的 g/kg 值（2–8）与 N 的 %（1–4）区间重叠，猜必错。数据来源不明时，直接问用户「养分含量是 g/kg 还是 %」，不要用默认值硬跑。

## 三、运行

```bash
# 常规：目标养分 N
python scripts/nue_calc.py --input 数据.xlsx --outdir 结果

# 指定目标养分与对照
python scripts/nue_calc.py --input 数据.xlsx --nutrient P --ck-treat CK

# 只要表不要图
python scripts/nue_calc.py --input 数据.xlsx --no-figures

# 生成空白录入模板给用户填
python scripts/nue_calc.py --template 数据录入模板.xlsx
```

`--nutrient` 决定 PFP/AE/RE/PE/依存率按哪种养分算；三种养分的吸收量总是全部输出。

## 四、复核，不能跳过

1. 打开结果表的「说明」页，读「告警」行。任何一条告警都要向用户说明，不要默默交付。
2. 手算一个处理校验：PFP = 该处理籽粒产量 ÷ 施氮量，数值应与表内一致。
3. 合理性：收获指数一般在 0.2–0.5（油菜 0.25 上下）；氮吸收量旱作多在 50–250 kg/hm²。超出量级先怀疑单位，不要先怀疑数据。
4. 找不到施氮量为 0 的处理时，脚本不算 AE/RE/PE/依存率。**不要**用最低施肥量冒充 CK，那会系统性高估效率。

## 五、交付

- `*_养分效率.xlsx`：明细 / 处理汇总 / 效率指标 / 说明
- `tables.md`：三线表，可直接粘进论文
- `fig1_产量与生物量.png`、`fig2_养分吸收量.png`、`fig3_效率指标.png`：300 dpi

汇报时必须写清楚：产量是否折干、养分含量的单位、磷钾肥料以氧化物还是元素计量、CK 是哪个处理。这四项不写，结果无法被复现。

## 六、与方差分析 skill 衔接

本脚本出均值，`field-trial-stats` 出显著性字母。要让图上带字母：

1. 先用 `field-trial-stats` 算出各处理的字母；
2. 在原表加一列「显著性字母」，同一处理的各重复填同一个字母；
3. 重跑本脚本，`fig1` 会自动把字母标到柱子上方。

## 常见错误

- 把 P₂O₅、K₂O 的施肥量直接和元素 P、K 的吸收量相除。脚本已把氧化物折算成元素（P×0.4364、K×0.8301），手算时必须同样处理。
- 用鲜重产量算吸收量，导致吸收量虚高 10%以上。
- 小区面积填成 cm² 或亩，折算系数全错。
- 把不同年份、不同地点的数据混在一张表里算 PFP，处理间不具可比性。
- 复现时改了 Excel 里的中间结果，下次重跑又变回去。要改动就在原始数据里改。

详细公式、符号与算例见 `references/formulas.md`。
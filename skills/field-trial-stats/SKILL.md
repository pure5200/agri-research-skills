---
name: field-trial-stats
description: Analysis of variance and multiple comparison for balanced field experiments, with compact letter display. Use when the user has plot-level data from an agronomic field trial and needs ANOVA, multiple comparison, significance letters, or a ready-to-paste method paragraph. Covers completely randomised design (CRD), randomised complete block design (RCBD), and split-plot design (main plot × sub plot), with Tukey HSD or LSD, residual normality and homogeneity checks, and Chinese three-line tables. Triggers include 方差分析、单因素方差分析、随机区组、裂区设计、主区副区、多重比较、显著性字母、差异显著性、Tukey、LSD、Duncan、字母标记、方法段怎么写. Works for any crop and any measured indicator (产量、株高、生物量、SPAD、光合、抗氧化酶、MDA、养分含量).
---

# 田间试验方差分析

只做平衡设计（各处理重复数一致），遇到不平衡数据直接报错并提示改用混合模型——给错误平方和比不给结果更糟。

## 一、先判设计，这一步错了后面全错

| 设计 | 判断依据 | 典型场景 | `--design` |
|---|---|---|---|
| 完全随机 | 无区组，处理完全随机布置 | 盆栽、温室、室内培养 | `crd` |
| 随机区组 | 有区组/重复，每个区组内含全部处理一套 | 绝大多数田间试验 | `rcbd` |
| 裂区 | 一个因子受操作限制只能整片施（如机械播种密度、灌溉量），另一个因子可在小区内细分 | 密度×除草剂、灌溉×施氮、耕作×品种 | `splitplot` |

判断裂区的关键：**主区因子必须是"没法在小地块内随机细分"的因子**。密度要靠整台播种机调，灌溉要按渠系走，所以它们只能做主区。如果两个因子都能在小区内自由随机，那是两因素随机区组，不是裂区——用裂区分析会平白损失主区效应的检验精度。

条区设计（strip-plot）本脚本不支持，遇到请说明并使用专门工具。

## 二、运行

```bash
# 随机区组，单指标
python scripts/trial_stats.py --input 数据.xlsx --design rcbd \
    --treat 处理 --rep 区组 --value 籽粒产量

# 随机区组，多指标一次跑完
python scripts/trial_stats.py --input 数据.xlsx --design rcbd \
    --treat 处理 --rep 区组 --value 籽粒产量 --value 株高 --value 千粒重

# 裂区
python scripts/trial_stats.py --input 数据.xlsx --design splitplot \
    --whole 密度 --sub 除草剂 --rep 区组 --value 籽粒产量

# 完全随机 + Tukey
python scripts/trial_stats.py --input 数据.xlsx --design crd --treat 处理 --value 生物量
```

## 三、多重比较选哪个

默认 crd/rcbd 用 Tukey，splitplot 用 LSD。

- **Tukey HSD**：控制全部两两比较的族错误率，比较保守，适合处理数不多、需要严格结论的场合。
- **LSD**：不校正，检验效能高但假阳性风险大。仅在（a）处理数少且试验前已计划好特定比较，或（b）裂区设计下主区/副区效应必须用各自误差项时使用。
- 不要在同一张表里混用两种方法。
- Duncan 法本脚本不提供：它的族错误率没有理论保证，近年中文期刊审稿也常被质疑，需要时用 LSD 并在方法段写明。

## 四、读结果

输出的 Excel 每个指标一张表，依次是方差分析表、均值表（含字母）、残差诊断。

必须检查的：

1. **误差项对不对**。裂区的「主区误差」自由度应为 (r−1)(a−1)，「副区误差」应为 a(r−1)(b−1)。数值不符说明设计参数给错了。
2. **残差诊断**。Shapiro-Wilk p < 0.05 说明残差非正态，需考虑数据转换（对数、平方根）或改用非参数方法；Levene p < 0.05 说明方差不齐。这两条不是可选项，方法段里通常要交代。
3. **字母自洽性**。同行不同字母表示差异显著（p<0.05）。同一列里，两个处理若字母完全不同，必然显著；若有共同字母，必然不显著。看到"a 和 b 并列最高"这类反直觉组合，先核对是不是处理顺序造成的。
4. **均值方向**。a 组应是对应最高均值（脚本按均值降序赋字母）。

## 五、方法段

脚本会直接生成中文方法段，含设计、因素水平数、重复数、误差项用法、多重比较方法。复制前确认三处：

- 因素名称是否与你的实际处理一致（脚本用的是列名）；
- 重复数是否与实际田间布置一致；
- 若做了数据转换或剔除异常值，必须补写一句，脚本不会自动写。

## 常见错误

- **把裂区当随机区组分析**：主区效应会用副区误差检验，F 值虚高、p 值虚小，是投稿被拒的高频原因。
- **缺区未补却直接分析**：各单元重复数不一致时平方和不可加，脚本会报错拦住。补种或按缺区估算后再分析。
- **只用平均值不用重复值**：把 3 次重复的平均值当原始数据分析，误差自由度凭空减少，检验失效。
- **字母跨指标比较**：不同指标的字母不能互相比较，每个指标独立一套。
- **p=0.06 写成"有显著趋势"**：要么报不显著，要么用效应量和置信区间说明，不要用"趋势"掩盖。

设计与自由度表见 `references/designs.md`。
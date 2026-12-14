# agri-research-skills

面向作物养分高效利用与抗逆研究的 AI 技能包。把田间试验里最枯燥、最容易算错的两段工作——**养分效率计算**和**方差分析**——固化成脚本，让 AI 助手调用而不是手推。

两个技能都遵循同一个原则：**公式写死在代码里，单位歧义不猜，数据不平衡就报错**。宁可停下来问，也不给一个看起来漂亮但错的结果。

## 包含的技能

| 技能 | 解决什么 | 输出 |
|---|---|---|
| `nutrient-efficiency` | 小区产量 + 植株养分含量 → 养分吸收量、收获指数、偏生产力 PFP、农学效率 AE、肥料回收率 RE、生理效率 PE、土壤养分依存率、养分盈亏 | Excel 工作簿、三线表（Markdown）、300 dpi 图 |
| `field-trial-stats` | 小区级数据 → 完全随机 / 随机区组 / 裂区方差分析、Tukey 或 LSD 多重比较、显著性字母、残差诊断、方法段文字 | Excel 工作簿、三线表、可直接粘进论文的方法段 |

两套技能可以串联：先算养分效率得到处理均值，再算显著性字母，把字母列回填进原表重跑，图上就自动带字母了。

![产量与生物量示例](examples/expected_output/nutrient/fig1_产量与生物量.png)

## 安装

技能是纯文件夹，复制到 skills 目录即可：

```bash
git clone https://github.com/pure5200/agri-research-skills.git
cp -r agri-research-skills/skills/* ~/.doubao/agent_mode/workspace/.skills/
```

只需要用其中一个，就单独复制对应子目录。

依赖：

```bash
pip install -r requirements.txt
```

## 用法

养分效率：

```bash
python skills/nutrient-efficiency/scripts/nue_calc.py \
    --input 数据.xlsx --outdir 结果
```

先看清楚列是怎么映射的，再正式跑：

```bash
python skills/nutrient-efficiency/scripts/nue_calc.py --input 数据.xlsx --inspect
```

没有现成表格时，生成一份空白录入模板：

```bash
python skills/nutrient-efficiency/scripts/nue_calc.py --template 数据录入模板.xlsx
```

方差分析（裂区：主区密度、副区除草剂）：

```bash
python skills/field-trial-stats/scripts/trial_stats.py \
    --input 数据.xlsx --design splitplot \
    --whole 密度 --sub 除草剂 --rep 区组 \
    --value 籽粒产量 --value 株高
```

随机区组：

```bash
python skills/field-trial-stats/scripts/trial_stats.py \
    --input 数据.xlsx --design rcbd --treat 处理 --rep 区组 --value 籽粒产量
```

## 示例数据

`examples/` 里有两份模拟数据，可直接跑通全流程：

```bash
python examples/make_demo_data.py
```

- `养分效率_demo.xlsx`：施氮量 4 水平 × 3 重复，小区面积 20 m²，含籽粒/秸秆产量、含水率与 N/P/K 含量
- `裂区试验_demo.xlsx`：主区密度 3 水平 × 副区除草剂 2 水平 × 3 重复

`examples/expected_output/` 是对应的预期输出，跑完可以先跟自己机器上的结果对一遍。

## 目录结构

```
agri-research-skills/
├── skills/
│   ├── nutrient-efficiency/
│   │   ├── SKILL.md              技能说明与使用流程
│   │   ├── scripts/nue_calc.py   计算 + 出图 + 出表
│   │   └── references/formulas.md 公式、单位、算例、口径辨析
│   └── field-trial-stats/
│       ├── SKILL.md
│       ├── scripts/trial_stats.py
│       └── references/designs.md  三种设计的模型与自由度
├── examples/
│   ├── make_demo_data.py
│   ├── 养分效率_demo.xlsx
│   ├── 裂区试验_demo.xlsx
│   └── expected_output/
├── requirements.txt
└── README.md
```

## 统计口径已核对

平方和分解与 statsmodels、SciPy 的结果逐项比对过：

- 完全随机：处理项与误差项平方和、F 值、p 值与 `statsmodels` 序贯方差分析及 `scipy.stats.f_oneway` 完全一致
- 随机区组：处理、区组、误差三项平方和与 `statsmodels` 一致
- 裂区：主区因子、主区误差、副区因子、交互项四项平方和与 `statsmodels` 一致；副区误差的残差平方和与平方和分解结果差值为 0
- 显著性字母：全部两两组合检查，不存在"不显著却有共同字母"或"显著却无共同字母"的情况

裂区设计的副区误差按 `a(r−1)(b−1)` 自由度构造，包含区组×副区与三因素交互两部分——小区内没有副区重复观测时二者无法分离，必须合并，否则误差自由度会算错。

## 已知限制

- 只处理**平衡数据**（各单元重复数一致）。缺区数据会直接报错，需改用混合模型（REML）。
- 支持完全随机、随机区组、裂区三种设计，不支持条区设计（strip-plot）和正交/响应面设计。
- 方差分析假定固定效应模型；多年多点数据应改用混合模型。
- 绘图默认使用系统中文字体（Microsoft YaHei / SimHei），Linux 环境需自行安装 CJK 字体。

## 许可

MIT，见 [LICENSE](LICENSE)。示例数据为模拟数据，不代表任何真实试验结果。
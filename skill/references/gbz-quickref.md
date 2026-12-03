# GBZ 限值库与方法库速查

限值库 JSON 位于 `assets/data/`。**查询一律用 `scripts/oel_lookup.py`，不要凭记忆写限值。**

## 数据文件与字段

| 文件 | 条数 | 结构 | 关键字段 |
|---|---|---|---|
| `chemical_oels.json` | 354 | GBZ 2.1-2019 化学有害因素 | `name, en, cas, mac, twa, stel, effect, remark`（mac=最高容许浓度 mg/m³，twa=时间加权平均，stel=短时间接触，null 表示未制定） |
| `dust_oels.json` | 49 | GBZ 2.1-2019 粉尘 | `total`（总尘）、`resp`（呼尘），单位 mg/m³ |
| `physical_oels.json` | 13 | GBZ 2.2-2007 物理因素 | `name, unit, limit, method, records`（records=对应记录表编号）、`kind` |
| `bio_oels.json` | 3 | 生物因素 | `name, twa` |
| `methods.json` | 117 | 本机构作业指导书（已开检项目） | `name, cat`（方法类别）, `sub`, `path` |
| `regulations.json` | 27 | 现行法规标准清单 | `cat, name, no, org, date, local, key` |

## oel_lookup.py 用法

```bash
# 按名称查化学限值（支持模糊匹配）
python scripts/oel_lookup.py 苯
# 查粉尘（总尘/呼尘）
python scripts/oel_lookup.py 矽尘 --dust
# 查物理因素（含测量方法与对应记录表）
python scripts/oel_lookup.py 噪声 --physical
# 查所内是否已开检某项目（能力判定）
python scripts/oel_lookup.py 苯 --method
# 组合：一次查全（限值+方法+法规）
python scripts/oel_lookup.py 苯 --all
```

输出为表格化结果：因素名称、CAS、MAC/TWA/STEL、粉尘总尘/呼尘、物理因素限值与 GBZ/T 189 测量方法、对应 JSJL 记录表编号、所内方法类别与作业指导书路径。

## 常用限值速记（最终以库为准）

| 因素 | TWA | STEL | 备注 |
|---|---|---|---|
| 苯 | 6 mg/m³ | 10 mg/m³ | 致癌 G1、可经皮吸收、高毒物品目录 |
| 甲苯 | 50 mg/m³ | 100 mg/m³ | 可经皮吸收 |
| 二甲苯 | 50 mg/m³ | 100 mg/m³ | 可经皮吸收 |
| 锰及其无机化合物（按 MnO₂ 计） | 0.15 mg/m³ | — | 粉尘 |
| 铅（尘/烟） | 0.05 mg/m³（尘）/0.03 mg/m³（烟） | — | 高毒物品目录 |
| 矽尘（10%~50% 游离 SiO₂） | 总尘 1.0 / 呼尘 0.7 mg/m³ | — | 按游离 SiO₂ 含量分档，务必查库确认档位 |
| 噪声 | 8h 等效 85 dB(A) | — | 非每周 5 天工作制按 40h 折算 |

> 粉尘限值按游离 SiO₂ 含量分档（≤10%、10%~50%、50%~80%、>80%），查库时用具体粉尘名称（如"矽尘（游离SiO2含量10%-50%）"）。

## 判定规则

1. 化学因素：TWA 超限判"不符合"，单次超 STEL 判"不符合"（STEL 项目）；MAC 项目任何时点不得超。
2. 粉尘：总尘、呼尘分别比对。
3. 物理因素按 GBZ 2.2-2007 对应条目（噪声 85 dB(A) 等）。
4. 判定结果用四档术语：`符合 / 基本符合 / 需完善 / 不符合`（未检测项不判定，注明原因）。
5. 所内未开检项目（methods.json 查不到）不得出具数据，方案中说明外包或未测原因。

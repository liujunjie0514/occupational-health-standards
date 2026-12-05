# 职业卫生报告编制规范库

> 让 WorkBuddy 做职业卫生检测报告时**少返工、不跑偏**的单一可信源（Single Source of Truth）。

## 这是什么

在多轮报告编制中，有一批规则被反复踩坑、反复提醒——它们散落在技能文档、十几份日志和超限的本地记忆里，导致每次新会话都要重新交代，而且经常"提过的要求又犯"。

本仓库把这些规则收敛成一处，并配套**机器可跑的校验闸门**和**可安装的技能包**：

- 规则是唯一权威，改规则只改这里；
- 交付前有脚本把关，不靠"我以为照模板做了"；
- 每次新踩的坑用一次提交固化，不再靠记忆。

## 四块内容

| 目录 | 作用 | 给谁看 |
|---|---|---|
| [`rules/`](rules/) | 规则知识库：开工卡、铁律、踩坑清单、母版规格、版式/内容/计算规则、交付闸门 | 人 + WorkBuddy 每次开工前必读 |
| [`scripts/`](scripts/) | 校验闸门：交付前自动跑的报告单规格审计与格式自检脚本 | WorkBuddy 交付前必跑 |
| [`skill/`](skill/) | 可安装技能包：脱敏后的完整 `occupational-health` 技能，可直接替换本地技能目录 | WorkBuddy 安装/更新 |
| [`standards/`](standards/) | 标准与法规库：法规、GBZ 2.1/2.2 限值、GBZ/T 160/300/189/192 方法、监护、分级、防护，550 份按用途重组 + 全量索引 | 查依据、查方法、查限值 |
| [`skill/assets/data/`](skill/assets/data/) | 数据底座：GBZ 2.1/2.2 限值、所内方法清单、**162 项检测项目与采样参数**（JSON + 人读表，均由脚本生成） | 脚本查询，含项目清单库 |

## 怎么用（WorkBuddy 必读）

**每次开工前**：按顺序读 `rules/00-开工卡.md` → (`rules/` 下与本次任务相关的规则)。

**交付前必须过闸门**（两条都 0 不通过才能交付）：

```bash
python scripts/reportform_spec.py --audit <成品.docx>
python scripts/reportform_spec.py --check <成品.docx> --spec skill/assets/data/spec_master_reportform.json
```

有偏差只有两条路：修正，或在交付说明中**逐条列出并注明原因**。禁止静默偏离。

**发现新的坑**：先更新 `rules/` 对应文件，再提交，让规则库持续生长。

## 原则

1. **母版唯一**：内容和版式只认母版，其他成品只作"怎么写"的参照。
2. **事实驱动**：数据从本项目记录来，禁止套话与虚构。
3. **改前备份、改后验证**：可回滚、可逐页对比。
4. **只存规则与工具，不存真实数据**：企业名、项目号、检测数据均已脱敏。

## 不包含什么

空白模板原件（JSJL-001~038、ZLJL-201~234、报告母版 docx）、真实样例与采样计划模板**未入库**——属机构内部文件。安装技能后需从本机原技能目录复制回 `skill/assets/templates/`、`skill/assets/samples/`。详见 [`skill/README.md`](skill/README.md)。

## 常用命令

```bash
# 踩到坑：先修好，再用一条命令入库（自动提交+推送）
python scripts/pitfall.py --cat 版式 --title "行高塌陷" --wrong "只改 trHeight" --right "同时写 hRule=atLeast"

# 查职业接触限值（化学/粉尘/物理因素/所内能力）
python scripts/oel_lookup.py 锰及其无机化合物

# 查检测项目：能不能做、依据、收集器、流量、保存期限、限值（162 项，来自项目清单.xls）
python scripts/item_lookup.py 六价铬
python scripts/item_lookup.py --lab 色谱
python scripts/import_item_list.py              # 项目清单.xls 更新后重建项目库

# 查标准与法规：仓库里有没有、没有的话在共享盘哪
python standards/find.py 噪声
python standards/find.py GBZ188
python standards/find.py 苯 --in-repo

# 从母版重新提取版式指纹（母版更新后才需要跑）
python scripts/reportform_spec.py --extract <母版.docx> -o skill/assets/data/spec_master_reportform.json
```

## 标准库的收录口径

`standards/` 只放**现行有效、报告真正常用**的文件：作废/废止/征求意见稿一律不收；单文件过大、行业专用设计标准、教材电子书、公众号文章存档不入库，只在 `standards/index.json` 里登记原路径，需要时到内网共享盘取。索引共 5324 份，入库 550 份（约 468 MB）。详见 [`standards/README.md`](standards/README.md)。

> GB 标准原文有版权，本仓库为私有，仅供本人查阅，勿外传。

本仓库为私有仓库，仅供本人与 WorkBuddy 使用。

## 让规则库持续生长

**同一条提醒说到第二遍，就是 `rules/02-反复踩坑清单.md` 里缺了一条。**

所以你每指出一次"这个又错了"，同一轮内会走完三步：**改对 → 记一条（现象 / 错误做法 / 正确做法）→ 推送**。记一条只用一条命令，格式与位置由脚本保证：

```bash
python scripts/pitfall.py --cat 版式 --title "行高塌陷" --wrong "只改 trHeight" --right "同时写 hRule=atLeast"
```

清单从 59 条起步，每返工一次长一条，需要你重复提醒的次数就少一次。这一条已经写进用户级强制记忆与 `rules/00-开工卡.md` 的"收尾必做"，不靠临场自觉。

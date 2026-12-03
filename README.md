# 职业卫生报告编制规范库

> 让 WorkBuddy 做职业卫生检测报告时**少返工、不跑偏**的单一可信源（Single Source of Truth）。

## 这是什么

在多轮报告编制中，有一批规则被反复踩坑、反复提醒——它们散落在技能文档、十几份日志和超限的本地记忆里，导致每次新会话都要重新交代，而且经常"提过的要求又犯"。

本仓库把这些规则收敛成一处，并配套**机器可跑的校验闸门**和**可安装的技能包**：

- 规则是唯一权威，改规则只改这里；
- 交付前有脚本把关，不靠"我以为照模板做了"；
- 每次新踩的坑用一次提交固化，不再靠记忆。

## 三块内容

| 目录 | 作用 | 给谁看 |
|---|---|---|
| [`rules/`](rules/) | 规则知识库：开工卡、铁律、踩坑清单、母版规格、版式/内容/计算规则、交付闸门 | 人 + WorkBuddy 每次开工前必读 |
| [`scripts/`](scripts/) | 校验闸门：交付前自动跑的报告单规格审计与格式自检脚本 | WorkBuddy 交付前必跑 |
| [`skill/`](skill/) | 可安装技能包：脱敏后的完整 `occupational-health` 技能，可直接替换本地技能目录 | WorkBuddy 安装/更新 |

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
# 查职业接触限值（化学/粉尘/物理因素/所内能力）
python scripts/oel_lookup.py 锰及其无机化合物

# 从母版重新提取版式指纹（母版更新后才需要跑）
python scripts/reportform_spec.py --extract <母版.docx> -o skill/assets/data/spec_master_reportform.json
```

本仓库为私有仓库，仅供本人与 WorkBuddy 使用。

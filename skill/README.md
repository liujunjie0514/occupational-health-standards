# skill/ —— 可安装技能包

本目录是脱敏后的完整 `occupational-health` 技能，可直接覆盖到本地技能目录使用（见仓库根目录 `SYNC.md`）。

## 已包含

| 子路径 | 内容 |
|---|---|
| `SKILL.md` | 技能入口：14 条铁律、工作流速览、开工卡、目录结构说明 |
| `references/` | 8 份规范：内容母版规范、格式细则与踩坑、报告结构、模板目录、工作流、GBZ 速查、粉尘命名、所内约定 |
| `scripts/` | 4 个工具：报告单规格校验（闸门）、报告格式自检与修复、限值查询、docx 表格工具 |
| `assets/data/` | 8 个限值/方法/法规/规格指纹 JSON |
| `assets/standards/` | GBZ 2.1-2019 标准原文（公开国标） |

## 未包含（需自行放回）

以下为**空白模板原件与真实样例**，属机构内部文件，不入库：

- `assets/templates/技术记录/` —— JSJL-001~038 空白记录表
- `assets/templates/质量记录/` —— ZLJL-201~234 空白记录表
- `assets/templates/报告母版/` —— 报告母版 docx（版式与内容基准）
- `assets/samples/` —— 一份完整样例（18 个文件）
- `assets/采样计划模板.xlsx`

恢复方式：从本机原技能目录复制回对应路径即可——

```powershell
$src = "$env:USERPROFILE/.workbuddy/skills/occupational-health/assets/templates"
# 把备份中的 templates / samples 复制回本目录 assets/ 下同名位置
```

## 注意

- 本目录内所有企业名、项目编号、绝对路径均已脱敏为 `〔某企业X〕`、`BHLWS-XX-YYYY-NNN`、`~/.workbuddy/`。
- `assets/data/spec_master_reportform.json` 是从母版提取的**版式指纹**（列宽/行高/字号/线宽），体积小、不含内容，已入库；交付闸门 `--check` 依赖它。
- 若母版本身有更新，需重跑 `reportform_spec.py --extract` 重新生成指纹。

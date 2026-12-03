# 脚本

两类：**交付闸门**（前四个，交付前必跑）与**库维护**（`pitfall.py`，踩坑当天必跑）。均为通用工具（与具体项目无关），可直接 `import` 或命令行调用。原始脱敏副本在 `skill/scripts/`。

## pitfall.py — 踩坑入库（库维护，唯一入口）

用户每指出一次"这个又错了"，先修好，再用它记一条并推送：

```bash
python scripts/pitfall.py --list                       # 看各分组现有条数
python scripts/pitfall.py --cat 版式 --title "行高塌陷" \
    --wrong "只改 trHeight 不写 hRule" --right "同时写 hRule=atLeast"   # 写入+提交+推送
python scripts/pitfall.py ... --dry                    # 只看插入位置，不写
python scripts/pitfall.py ... --no-push                # 写入并提交，暂不推
```

分组：`流程 / 版式 / 结构 / 内容 / 技术`。脚本自动定位分组末尾、去重、统一句式，并显式禁用代理后推送（本机代理对 github 返回 502，见 `SYNC.md` 第五节）。

## reportform_spec.py — 报告单规格抽取/校验/对比（核心闸门）

```bash
# ① 结构规则自检（每页标题、表底 sz=12 粗线、无空白补行、编号连续、同类表规格一致）
python scripts/reportform_spec.py --audit <成品.docx>

# ② 对母版逐项比对（列宽/行高/字号/线宽/字段表行数与列宽）
python scripts/reportform_spec.py --check <成品.docx> --spec skill/assets/data/spec_master_reportform.json

# 抽取某 docx 的规格指纹
python scripts/reportform_spec.py --extract <母版.docx> -o spec.json

# 对比两个 docx 的规格差异
python scripts/reportform_spec.py --diff <模板.docx> <成品.docx>

# 修表底粗线（原位改，先备份）
python scripts/reportform_spec.py --fix-tail <成品.docx>
```

## report_format_fix.py — 报告格式定稿校正（自检模式）

```bash
python scripts/report_format_fix.py --check <报告.docx>   # 自检：空行/居中/边框/合并格
```
可 `import` 的函数：`fix_three_line_borders`、`merge_post_column`、`center_table`、`fix_merge_continuation_borders`、`strip_blank_rows`、`audit`。

## docx_table_utils.py — 通用表格工具

`set_table_borders` / `set_doc_borders` / `set_row_height` / `unify_row_heights` / `set_doc_portrait` / `clone_row` / `fill_row` / `set_cell_text` / `read_table_structure` / `col_header_names`。

## align_one_page.py — 一页式报告单规格校正（原位改）

只动「8 行 5 列且含空气收集器类型」的化学因素单；4 列的物理因素单自动跳过，不会误改。

```bash
python scripts/align_one_page.py <成品.docx> --dry        # 预演
python scripts/align_one_page.py <成品.docx>              # 字段表 1068/667/3658/1044/2750，内嵌表 1054/2115/3903/1129/986，行高 680/567/397
python scripts/align_one_page.py <成品.docx> 624,567,391  # 一页塞不下时整份统一降级
```

## merge_measure_date.py — 物理因素单合行

把被拆成两行的「测量地点 / 测量日期」合并回母版单行 6 行结构，返回合并张数。

## fix_footer_total.py / foot_check.py — 页脚与页码

```bash
python scripts/fix_footer_total.py <成品.docx> 108   # 页脚「共 N 页」的 N ＝ 最大印刷页码
python scripts/foot_check.py <成品.pdf>             # 核对每页印刷页码连续、总数一致
```

## oel_lookup.py — 限值/方法/法规查询

见 `rules/04-内容硬规则.md` 的查询命令。数据文件在 `skill/assets/data/`。

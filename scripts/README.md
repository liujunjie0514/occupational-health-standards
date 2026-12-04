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

## reflow_pages.py — 按页容量重排，保证每页都有表头（多页式）

规则见 `rules/05` 的「每页必须有表头」。四个脚本是一条流水线：

```bash
python scripts/reflow_pages.py <成品.docx> --dry          # 只看计划断页数（先备份！）
python scripts/reflow_pages.py <成品.docx> --cap=13800    # 重排：每页补「单号+标题(续)+列名」
python scripts/fix_inline_result.py <成品.docx> 23 25 32 38   # 内嵌结果表拆成两页式
python scripts/fix_refs2.py <成品.docx>                    # 按新 PDF 重算全部「见报告单第X页」
python scripts/fix_toc2.py <成品.docx>                     # 目录页码按单号回填
python scripts/check_page_header.py                        # 体检：页首三要素是否齐全
```

`--cap` 真实容量 14456 twips（页高 16838 − 上下边距各 1191），实际用 **13800** 留约 1.5 行余量；取满容量会因折行行高浮动而后段溢出、反而多出无表头页。`check_page_header.py` 要求页首同时出现单号、列名（字段表页放宽为「用人单位+检测类别」）。

## oel_lookup.py — 限值/方法/法规查询

见 `rules/04-内容硬规则.md` 的查询命令。数据文件在 `skill/assets/data/`。

## 行距压缩 + 补表头流水线（报告单多页式，2026-12-03）

顺序：`compact_rows` → `fix_inline_result` → `no_split_rows` → 转 PDF → `fix_head_pdf`（迭代到 0 缺表头）→ `fix_footer_total` → `fix_toc2` → `fix_refs2` → 转 PDF → `check_page_header` + `final_check` + 两条闸门。

- `compact_rows.py`：压多页大表行距（trHeight 391→290、列名 567→440、部门标题 620 保 14pt、单号 320 保 20pt）。
- `no_split_rows.py`：全表加 `w:cantSplit`，禁止单行跨页。
- `fix_head_pdf.py`：按 PDF 页首迭代补「单号 + 部门标题（续）+ 列名」，`--dry` 只看清单。
- `row_pages.ps1`：Word COM 精确取每段页码（备用路线，2m42s/轮）。
- `unbold_date.py`：部门标题的字重校正——主体加粗、`（M月D日）` 常规、`（续）` 随主体。按日期片段拆 run 并写 `w:b val=0`，幂等；改后转 PDF 页数应完全不变。

## 表头三处规格校正（2026-12-04）

回归母版 680/567 口径，**推翻** `compact_rows.py` 把列名压到 440、部门标题压到 620 的旧做法。规则见 `rules/05-报告单版式.md`「表头三处规格」节。

```bash
python scripts/fix_title_col_spec.py <成品.docx>   # 标题行 2号字+单倍行距；列名行 固定12磅+行高1cm
python scripts/fix_dept_spec.py <成品.docx>        # 部门标题行 固定16磅+行高1.2cm
```

只写字号/行距/行高，不动数据/分页/页脚；跑完必须再跑 `unbold_date.py`。行高加大后页数会增加（津南 111→134），属正常。

## 表头字重

标题日期跟主体同 run 会一起加粗。规则细节见 `rules/05-报告单版式.md`「表头字重」节。


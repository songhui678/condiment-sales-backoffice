---
name: weekly-dashboard
description: 销售内勤周看板生成。使用每日回款表、每日发货表、库存表自动汇总一周回款、发货、库存指标，生成自包含单页 HTML 周报看板。用户说「周报」「周看板」「周总结」「交周报」「每周汇总」「这周回款发货怎么样」时使用。
---

# 销售周看板（回款 × 发货 × 库存）

把三张日常表汇总成一份**可以直接交周报**的单页 HTML 看板。视觉沿用「竞品口碑调研看板」的红 / 米白体系，全部内联，无外部依赖。

所有指标由 `scripts/weekly_dashboard.py` 从表格计算。**不编造数据**：拿不到目标、上周数据、客户名称等，就显示「—」并在脚注写明缺口。脚本只读源表，不修改 Excel / 台账。

## 一、输入表

| 输入 | 推荐格式 | 关键列 |
|---|---|---|
| 每日回款表 | CSV / XLSX / 回款台账 Markdown | 日期、团队、负责人、回款金额、目标（可选） |
| 每日发货表 | CSV / XLSX | 日期、客户、负责人、产品、件数、金额（或单价）、吨位（可选） |
| 库存表 | CSV / XLSX | 产品、库存数量、库存金额（或单价）、安全库存（可选） |

列名的中英文别名、单位换算与台账宽表解析见 `references/data-sources.md`。复制现成的 Excel 前，先跑一次 `check` 看表头有没有被识别；识别不出来时，请用户改列名或另存为 CSV UTF-8，不要自己猜数据。

**Excel 依赖**：直接读 `.xlsx` 需要 `openpyxl`。没有时脚本会提示，请用户 `pip install openpyxl` 或把表另存为 CSV UTF-8。

## 二、路径配置

先确认路径，只问缺的：

```bash
python3 ../backoffice-calc/scripts/backoffice_calc.py config
```

`config.json` 中相关键：`payment_xlsx`（或 `ledger`）、`shipment_xlsx`、`inventory_xlsx`。设置一次即可：

```bash
python3 ../backoffice-calc/scripts/backoffice_calc.py config \
  --payment-xlsx /本机路径/每日回款表.xlsx \
  --shipment-xlsx /本机路径/每日发货表.xlsx \
  --inventory-xlsx /本机路径/库存表.xlsx
```

用户也可以直接在命令行用 `--payment` / `--shipment` / `--inventory` 指定，优先级高于配置。路径不存在时原样告诉用户核对，不要全盘搜索。

## 三、生成流程

```bash
# 1. 检查表头识别（强烈建议，尤其是第一次用某张表）
python3 scripts/weekly_dashboard.py check \
  --payment 回款表.xlsx --shipment 发货表.xlsx --inventory 库存表.xlsx

# 2. 生成看板（默认取数据中最新日期所在周，周一至周日）
python3 scripts/weekly_dashboard.py generate \
  --payment 回款表.xlsx --shipment 发货表.xlsx --inventory 库存表.xlsx \
  --company "XX食品有限公司" \
  --output /输出目录/XX食品有限公司2026年第48周销售周报.html

# 指定周次 / 自定义窗口
python3 scripts/weekly_dashboard.py generate ... --week 2026-W48
python3 scripts/weekly_dashboard.py generate ... --start 2026-11-23 --end 2026-11-29
```

`--json` 可输出结构化摘要（回款、发货、件数、吨位、完成率、SKU 数等），便于在对话里直接写周报正文。

脚本路径相对本 Skill 目录。周次按 ISO 周（周一为第一天）；上周数据存在时自动算环比。

## 四、看板包含什么

1. Hero：公司、周次、数据窗口、三表记录数
2. 经营快照：回款进度 / 发货结构 / 库存风险 三句话
3. KPI：回款、完成率、发货额、件数吨位、库存金额、回款发货比；团队数、动销 SKU、低库存 SKU、可售天数
4. 趋势：每日回款 vs 发货柱状图、团队回款环形图、发货 TOP 产品条形图
5. 本周亮点 / 本周预警：全部由规则生成，每条带计算口径
6. 重点客户发货墙：TOP 8 客户的金额、件数、占比
7. 深度分析：团队回款明细、产品结构、库存健康度、客户与 SKU 覆盖
8. 下周行动建议：6 条，基于本周真实数字
9. 数据脚注：三个源文件、统计口径、识别列、数据缺口、生成时间

## 五、试跑 / 演示

没有真实表时，用内置模拟数据（全部虚构，不含公司数据）验证功能：

```bash
python3 scripts/weekly_dashboard.py demo --out ./weekly-demo
python3 scripts/weekly_dashboard.py generate \
  --payment ./weekly-demo/每日回款表.md \
  --shipment ./weekly-demo/每日发货表.csv \
  --inventory ./weekly-demo/库存表.csv \
  --week 2026-W48 --company 示例食品有限公司 \
  --output ./weekly-demo/周看板_模拟演示.html
```

模拟数据只用于测试，不要当成真实数据交付；生成的文件名带「模拟演示」字样。

## 六、规则与边界

- 金额统一按「元」计算，看板按「万元」展示；表头写「万元」或数值带「万」时自动 ×10000。
- 吨位优先取发货表的吨位列；没有时用件数 × 单件毛重 ÷ 1000，毛重来自发货表或本机 `products.json`；两者都没有时为 0，并在脚注说明。
- 低库存：低于安全库存，或不足本周该 SKU 发货量的 50%；积压：库存超过本周发货量 4 倍。均为提示，不是结论。
- 库存表按快照处理，不区分日期；同一产品多行会累加。
- 回款目标优先取表内目标列，其次读本机回款台账 Markdown；都没有时完成率显示「—」。
- **所有计算必须走脚本**，不要心算；不要在报告里写脚本没有算出来的数字。
- 输出 HTML 后给用户预览；用户要发到企业微信 / 邮件等外部渠道前，先把内容给用户看一遍。

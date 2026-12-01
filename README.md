# 调味品销售内勤（Condiment Sales Back Office）

调味品 / 快消品经销商销售内勤专家：制作订单与发货单（自动算搭赠、金额、吨位）、登记每日回款、查询经销商与产品资料，并用每日回款表、发货表、库存表生成可直接交周报的单页看板。

**作者**：宋辉　**联系方式**：13718794630（使用问题、规则定制、企业内部版可联系作者）

**包内不含任何公司数据。** 公司抬头、产品表、资料路径、例外规则由使用者在首次使用时配置，保存在本机 `~/.workbuddy/condiment-sales-backoffice/`。

## 类型

Agent 型（单个 AI 专家）

## 功能

- **订单 / 发货单**：输入客户 + 编码:件数[:单价]，按规则算搭赠件数、合计件数、金额、吨位，输出公司订单样式；自动处理客户不搭赠、内部流转单等例外，对活动比例、超范围单价给出提示
- **回款台账**：按负责人 / 团队登记每日回款（万元），重算实际回款、完成率、合计行，写入本机配置的回款台账（Markdown）
- **资料查询与维护**：经销商联系人 / 电话 / 地址、产品编码 / 规格 / 单价 / 毛重、各团队回款进度；产品表增删改、CSV 导入
- **周报看板**：每日回款表 + 每日发货表 + 库存表 → 一周 KPI、趋势图、亮点预警、客户墙、深度分析、行动建议与数据脚注，输出自包含 HTML

## 首次使用

1. 装好专家后直接说「做单」，专家会先检查本机配置，只问缺的：
   - 订单抬头写哪家公司？
   - 商品明细表（编码、名称、规格、单位、单件毛重、搭赠比例、单价）——发 Excel / 截图 / 直接报都行，专家整理后导入并回显核对
   - 有没有不参与搭赠的客户 / 产品？有没有内部流转的单子？
2. 第一次要「登记回款」或「查经销商」时，再问回款台账和经销商表放在哪，填一次即可。
3. 也可以自己先配好：

```bash
python3 skills/backoffice-calc/scripts/backoffice_calc.py config --company XX食品有限公司
python3 skills/backoffice-calc/scripts/backoffice_calc.py product add --code A001 --name 红腐乳 --spec 10kg --unit 桶 --weight 10.4 --ratio 10 --price-min 85
python3 skills/backoffice-calc/scripts/backoffice_calc.py product import --csv 商品明细.csv
python3 skills/backoffice-calc/scripts/backoffice_calc.py config --ledger /你的路径/回款明细.md --distributors /你的路径/经销商.xlsx
# 周看板三张表路径（设置一次即可）
python3 skills/backoffice-calc/scripts/backoffice_calc.py config \
  --payment-xlsx /你的路径/每日回款表.xlsx \
  --shipment-xlsx /你的路径/每日发货表.xlsx \
  --inventory-xlsx /你的路径/库存表.xlsx
```

## 使用示例

- 帮XX商贸做单：红腐乳10kg 150件、黄豆酱油1.75L 100件
- 张三今天回款2万，记到回款台账
- 查一下李四的联系方式和他团队本月回款完成率
- 用每日回款表、发货表、库存表生成本周销售周报看板

## 周报看板

```bash
# 先看表头是否识别正确
python3 skills/weekly-dashboard/scripts/weekly_dashboard.py check \
  --payment 回款表.xlsx --shipment 发货表.xlsx --inventory 库存表.xlsx

# 生成看板（默认取最新日期所在周，周一至周日）
python3 skills/weekly-dashboard/scripts/weekly_dashboard.py generate \
  --payment 回款表.xlsx --shipment 发货表.xlsx --inventory 库存表.xlsx \
  --company "XX食品有限公司" \
  --output ./XX食品有限公司2026年第48周销售周报.html

# 指定周次：--week 2026-W48；指定区间：--start 2026-11-23 --end 2026-11-29
# 没有真实表时试跑：先 demo 生成模拟三表，再 generate（文件名会带「模拟演示」）
```

支持 CSV / XLSX / 回款台账 Markdown；读 Excel 需要 `openpyxl`，否则请先另存为 CSV UTF-8。字段别名、单位换算、统计口径见 `skills/weekly-dashboard/references/data-sources.md`。脚本只读源表，不改 Excel / 台账；没有目标或上周数据时显示「—」并在看板脚注说明。

### 模拟效果预览

以下截图由 `demo` 命令生成的虚构三表跑出，仅展示版式与指标结构，所有数据均为模拟值：

![周报看板总览：本周数据快照、回款与发货趋势、团队构成、产品 TOP](docs/weekly-dashboard-overview.png)

![重点客户发货墙](docs/weekly-dashboard-customers.png)

![团队、产品、库存深度分析与下周行动建议](docs/weekly-dashboard-insights.png)

## 计算脚本

`skills/backoffice-calc/scripts/backoffice_calc.py`，纯 Python 3 标准库，无需安装依赖。

```bash
python3 skills/backoffice-calc/scripts/backoffice_calc.py config
python3 skills/backoffice-calc/scripts/backoffice_calc.py product list
python3 skills/backoffice-calc/scripts/backoffice_calc.py order --customer XX商贸 --owner 张三 --items "A001:150:85,B002:100"
python3 skills/backoffice-calc/scripts/backoffice_calc.py payment --input pay.json
python3 skills/weekly-dashboard/scripts/weekly_dashboard.py generate --payment 回款表.csv --shipment 发货表.csv --inventory 库存表.csv --output 周看板.html
```

## 隐私说明

- 专家包内不含任何公司名称、产品、价格、客户信息。
- 使用者配置的数据只保存在其本机 `~/.workbuddy/condiment-sales-backoffice/`，不上传、不随包分发。
- 修改任何 Excel 源表前专家都会先征得使用者同意。

## 头像

`avatars/expert.png`，512×512 PNG。如需替换：PNG（推荐）或 JPG，512×512 px，单张不超过 500KB。

## 安装

将专家包目录放到专家目录下（`~/.workbuddy/plugins/marketplaces/my-experts/plugins/condiment-sales-backoffice/`），在 WorkBuddy 专家中心导入 / 注册即可看到「调味品销售内勤」。

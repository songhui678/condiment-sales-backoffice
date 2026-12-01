---
name: backoffice-calc
description: 调味品 / 快消品销售内勤计算脚本（通用版）：制作订单、发货单时按规则计算搭赠件数、合计件数、金额、吨位并输出公司订单样式；按团队汇总每日回款与完成率；产品表与公司信息由使用者在首次使用时配置。用户要求做单、做订单、做发货单、算搭赠、算吨位、记回款、查产品时使用。
---

# 销售内勤计算脚本（通用版）

所有搭赠、金额、吨位、回款完成率**必须用本脚本计算**，不要心算或手算。脚本用 Decimal 精确计算，搭赠向下取整，吨位四舍五入保留 2 位，并自动处理例外规则、对非标准比例 / 单价给出提示。

脚本路径：`scripts/backoffice_calc.py`（相对本 Skill 目录），纯 Python 3 标准库。

**包内不含任何公司数据。** 公司抬头、产品表、资料路径、例外规则都保存在使用者本机 `~/.workbuddy/condiment-sales-backoffice/`（`config.json`、`products.json`），首次使用时配置一次，之后不再询问。

## 一、首次使用配置：`config` 子命令

```bash
python3 scripts/backoffice_calc.py config                      # 查看，未配置项会列出
python3 scripts/backoffice_calc.py config --company XX食品有限公司 \
  --ledger /本机路径/回款明细.md --distributors /本机路径/经销商.xlsx
```

| 参数 | 说明 | 何时需要 |
|---|---|---|
| `--company` | 公司抬头，订单标题显示「XX公司订单」 | 做单前 |
| `--ledger` | 回款台账 Markdown 路径（按月一个段落） | 登记回款 / 查进度 |
| `--distributors` | 经销商表 Excel 路径（客户名称、联系人、电话、地址） | 查经销商 / 看客户地址 |
| `--payment-xlsx` | 回款源表 Excel 路径，修改前须经用户同意；也可作为周看板的回款输入 | 可选 |
| `--products-xlsx` | 商品明细表 Excel 路径 | 可选 |
| `--shipment-xlsx` | 每日发货表路径（周看板输入） | 生成周看板时 |
| `--inventory-xlsx` | 库存表路径（周看板输入） | 生成周看板时 |
| `--internal-customers` | 内部流转客户名，逗号分隔：这些客户的单据不搭赠、无单价、不算金额 | 有内部仓 / 内部流转时 |
| `--no-bonus` | 不搭赠规则：`"客户名=编码,编码;客户名2=*"`（`*` 表示该客户全部产品不搭赠） | 有客户不参与搭赠时 |

配置表显示「未配置」→ 向用户询问后写入；「路径不存在」（移动盘没插等）→ 原样转告用户核对，不要猜路径、不要全盘搜索。

## 二、产品表：`product` 子命令

```bash
python3 scripts/backoffice_calc.py product list                 # 查看已配置产品（含编码）
python3 scripts/backoffice_calc.py product add --code A001 --name 红腐乳 --spec 10kg --unit 桶 \
  --weight 10.4 --ratio 10 --price-min 85 --price-max 86        # 单价固定时只填 --price-min
python3 scripts/backoffice_calc.py product import --csv /路径/商品明细.csv
python3 scripts/backoffice_calc.py product remove --code A001
```

| 字段 | 说明 |
|---|---|
| `--code` | 产品编码，做单时用它指定产品 |
| `--name` / `--spec` / `--unit` | 单据上的「产品名称 / 规格 / 单位」三列，如 红腐乳 / 10kg / 桶 |
| `--weight` | 单件毛重（kg），算吨位用 |
| `--ratio` | 标准搭赠比例（%），向下取整；不搭赠填 0；无标准比例省略 |
| `--price-min` / `--price-max` | 常用单价范围；固定单价只填 `--price-min`；没填做单时必须行内给单价 |

CSV 导入表头（中英文均可，至少含「编码」「产品名称」）：编码、产品名称、规格、单位、单件毛重kg、搭赠比例%、单价下限、单价上限（或 常用单价 / 单价）、备注。Excel 里「另存为 CSV UTF-8」即可。用户给了商品表（图片 / Excel）时，逐行用 `product add` 或整理成 CSV 后 `import`，导完用 `list` 回显让用户核对。

## 三、订单 / 发货单：`order` 子命令

### 做单必填要素

| 要素 | 字段 | 说明 |
|---|---|---|
| **客户名称** | `customer` | **必填**，经销商全称。缺客户名称脚本直接报错 |
| 负责人 | `owner` | 销售 / 业务员，用于匹配不搭赠规则 |
| 下单日期 | `date` | 如 `2026-11-27`，自动转成「2026年11月27日」 |
| 产品行 | `items[]` | 编码 + 件数（+ 单价），至少一行；编码须已在产品表中 |

用户只说了负责人没说客户 → 先问客户名称（或到经销商表查），**不要用负责人名字充当客户**。

### 快捷模式

```bash
python3 scripts/backoffice_calc.py order --customer XX商贸有限公司 --owner 张三 --items "A001:150:85,B002:100" --date 2026-11-27
```

`编码:件数[:单价]`，逗号分隔。产品表里单价固定（上下限相同）的可省略单价；单价有范围或未配置的必须给，否则报错——此时问用户，不要猜。

### JSON 模式（带地址 / 收货人 / 补货行 / 活动单 / 内部单时用）

```bash
echo '{"customer":"XX商贸有限公司","owner":"张三","date":"2026-11-27",
  "handler":"小王","customer_addr":"XX市XX区XX路1号","receiver":"李四","receiver_phone":"13800000000",
  "items":[
    {"code":"A001","qty":150,"price":85},
    {"code":"A001","qty":4,"price":0,"note":"有退货产品补4桶"},
    {"code":"B002","qty":300,"ratio":20}
  ]}' | python3 scripts/backoffice_calc.py order --input -
```

| 字段 | 说明 |
|---|---|
| `customer` / `owner` / `date` | 同上 |
| `doc_type` | 订单 / 发货单，默认订单 |
| `company` | 临时覆盖公司抬头，一般不用（已由 config 配置） |
| `handler` / `customer_addr` / `receiver` / `receiver_phone` | 经办人 / 客户地址 / 收货人 / 联系电话，填了显示在表尾 |
| `internal` | `true` 时按内部流转单：不搭赠、无单价、不算金额 |
| `items[].price` | 含税单价；为 0 的行自动不搭赠（赠品 / 补货） |
| `items[].note` | 该行备注，不填写「订单」 |
| `items[].ratio` | 行内指定搭赠比例（%），用于活动单；与标准不同会提示 |
| `items[].no_bonus` | `true` 时该行强制不搭赠 |

### 输出

默认输出公司订单样式（详见 `references/order-form.md`）：抬头「XX公司订单」→ 客户 | 负责人 | 下单日期 → 明细 8 列（序号 | 产品名称 | 规格 | 单位 | 含税单价/元 | 数量/件 | 价税合计/元 | 备注）→ 合计 → 经办人 | 客户地址 | 收货人 | 联系电话 → 客户签字盖章 → 汇总句「订单 X 件 + 搭赠 Y 件 = 合计 Z 件；吨位 T 吨；价税合计 ¥M」。

搭赠单独一行（单价 0.00、价税合计 0、备注「搭赠：X搭Y」）；赠品 / 补货行单价 0.00、备注写用户说明；不搭赠的订单行备注附原因。

加 `--detail` 输出带编码 / 比例 / 吨位的核对表；加 `--json` 输出结构化数据（生成 Excel 时用）。

脚本的「提示」必须原样转达用户：比例与标准不同 → 确认是否活动单；单价不在常用范围 → 请核对；无标准比例 → 是否需要搭赠。

## 四、回款台账：`payment` 子命令

```bash
echo '{"month":"2026年11月","teams":[
  {"name":"一组","owner":"张三","target":35,"amounts":{"11/27":2.55,"11/30":10.2}},
  {"name":"二组","owner":"李四","target":40,"amounts":{"11/30":0.85}}
]}' | python3 scripts/backoffice_calc.py payment --input -
```

输出各团队实际回款（日期金额之和）、完成率（实际÷目标）、合计行。金额单位万元，小数原样保留。登记回款：先把新金额加进该团队 `amounts`，再用本命令算出新的实际 / 完成率，回填台账。台账结构与团队对照见 `references/payment-flow.md`。

## 五、规则速查

- 搭赠件数 = 订单件数 × 比例，向下取整；合计件数 = 订单件数 + 搭赠件数；吨位 = 合计件数 × 单件毛重 ÷ 1000
- 单价为 0 的行不搭赠；内部流转客户不搭赠、无单价；`--no-bonus` 规则命中的客户 / 产品不搭赠
- 不同地区、不同客户可能有专有的价格和搭赠（与标准不同），做单前先向用户确认，再用行内 `price` + `ratio`
- 订单样式：`references/order-form.md`；回款流程：`references/payment-flow.md`；首次使用引导：`references/setup.md`

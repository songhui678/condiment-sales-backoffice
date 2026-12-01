# 首次使用引导（设置向导）

专家包里**没有任何公司数据**。第一次使用时，按下表把使用者的信息写进本机配置（`~/.workbuddy/condiment-sales-backoffice/`），之后不再询问。

## 一、要收集什么

| 顺序 | 项目 | 怎么问 | 写入命令 |
|---|---|---|---|
| 1 | 公司抬头 | 「订单抬头写哪家公司全称？」 | `config --company XX食品有限公司` |
| 2 | 产品表 | 「把商品明细表发我（Excel / 截图 / 直接报），要有：编码、名称、规格、单位、单件毛重、搭赠比例、单价」 | 逐行 `product add …`，或整理成 CSV 后 `product import --csv …` |
| 3 | 例外规则 | 「有没有不参与搭赠的客户或产品？有没有内部仓 / 内部流转的单子？」 | `config --no-bonus "客户=编码,编码"` / `--internal-customers "内部仓"` |
| 4 | 回款台账 | 「回款台账（Markdown）放在哪？还没有的话要不要按模板新建一个？」 | `config --ledger /路径/回款明细.md` |
| 5 | 经销商表 | 「经销商表（Excel）放在哪？」 | `config --distributors /路径/经销商.xlsx` |
| 6 | 周看板三表（按需） | 用户要周报时才问：「每日回款表、每日发货表、库存表分别在哪？」 | `config --payment-xlsx … --shipment-xlsx … --inventory-xlsx …` |

## 二、怎么问

- **先跑 `config` 和 `product list`** 看现状，只问缺的；已配置的不要再问。
- **按需问，不要一次问完**：用户只做单 → 只需要 1、2、3；用户要记回款 / 查经销商时再问 4、5。
- 一次最多问 2–3 个问题；产品表这种量大的，请用户直接发表格，由你整理后导入，再用 `product list` 回显让用户核对。
- 用户暂时不想配置 → 说明「没配置公司抬头时标题只显示『订单』；产品表为空时做不了单」，不要瞎填。

## 三、配置文件在哪

```
~/.workbuddy/condiment-sales-backoffice/
├── config.json     # 公司抬头、资料路径、内部流转客户、不搭赠规则
└── products.json   # 产品表
```

换电脑、换人、重装系统时重新配置一次即可；专家包本身不用改，也不要把公司数据写回专家目录。

## 四、示例：一个新用户从零到出第一张单

```
用户：帮我做单，A001 150件、B002 100件
助手：（config 显示公司抬头未配置、产品表为空）
      → 问公司抬头 + 要商品表
用户：XX食品有限公司，产品表见图片 / Excel
助手：config --company XX食品有限公司
      product add --code A001 --name 红腐乳 --spec 10kg --unit 桶 --weight 10.4 --ratio 10 --price-min 85 --price-max 86
      product add --code B002 --name 黄豆酱油 --spec 1.75L*6桶 --unit 箱 --weight 14.6 --ratio 10 --price-min 57.6
      product list → 让用户核对
      → 问客户名称、负责人、A001 单价（85~86 有浮动）
用户：客户 XX商贸，负责人张三，A001 按 85
助手：order --customer XX商贸 --owner 张三 --items "A001:150:85,B002:100" --date 今天
      → 粘贴脚本输出的订单样式 + 汇总句
```

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
调味品销售内勤计算脚本（通用版，纯 Python 3 标准库，无需安装依赖）

子命令：
  config    查看 / 设置本机配置：公司抬头、资料路径、内部流转客户、不搭赠客户规则
  product   产品表：list 查看 / add 添加 / remove 删除 / import 从 CSV 导入
  order     制作订单 / 发货单：按规则计算搭赠件数、合计件数、金额、吨位，输出公司订单样式
  payment   回款台账：按团队汇总实际回款、完成率、合计

用法：
  python3 backoffice_calc.py config
  python3 backoffice_calc.py config --company XX食品有限公司 --ledger /路径/回款明细.md --distributors /路径/经销商.xlsx
  python3 backoffice_calc.py product add --code A001 --name 红腐乳 --spec 10kg --unit 桶 --weight 10.4 --ratio 10 --price-min 85 --price-max 86
  python3 backoffice_calc.py product import --csv /路径/商品明细.csv
  python3 backoffice_calc.py order --customer XX商贸 --owner 张三 --items "A001:150:85,B002:100"
  python3 backoffice_calc.py payment --input pay.json

配置与产品表保存在 ~/.workbuddy/condiment-sales-backoffice/（config.json、products.json），
换电脑或换人时重新 config / product 一次即可，包内不含任何公司数据。
加 --json 输出 JSON；默认输出 Markdown。所有金额/件数用 Decimal 计算，搭赠向下取整，吨位四舍五入保留 2 位。
"""
import argparse
import csv
import json
import os
import re
import sys
from decimal import Decimal, ROUND_DOWN, ROUND_HALF_UP, InvalidOperation

D = Decimal
ZERO = D("0")
HUNDRED = D("100")
DEFAULT_COMPANY = ""                # 未配置公司抬头时，标题只显示「订单」
CONFIG_DIR = os.path.expanduser("~/.workbuddy/condiment-sales-backoffice")
CONFIG_PATH = os.path.join(CONFIG_DIR, "config.json")
PRODUCTS_PATH = os.path.join(CONFIG_DIR, "products.json")

# 本机配置项：key -> (显示名, 说明, 是否必配)
CONFIG_KEYS = {
    "ledger": ("回款台账（Markdown）", "按月一个段落，日常登记回款写这里", False),
    "distributors": ("经销商表（Excel）", "字段：客户名称、联系人、电话、地址", False),
    "payment_xlsx": ("回款源表（Excel）", "按月份一个 sheet，修改前须经用户同意；也可作为周看板回款输入", False),
    "products_xlsx": ("商品明细表（Excel）", "产品表来源，可用 product import 导入", False),
    "shipment_xlsx": ("每日发货表（Excel/CSV）", "周看板输入：日期、客户、负责人、产品、件数、金额等", False),
    "inventory_xlsx": ("库存表（Excel/CSV）", "周看板输入：产品、库存数量、金额、安全库存等", False),
}
# CSV 导入列名映射（中英文表头均可）
CSV_COLUMNS = {
    "code": ("编码", "产品编码", "code"),
    "name": ("产品名称", "名称", "品名", "name"),
    "spec": ("规格", "spec"),
    "unit": ("单位", "unit"),
    "weight": ("单件毛重kg", "毛重kg", "毛重", "weight"),
    "ratio": ("搭赠比例%", "搭赠比例", "比例%", "ratio"),
    "price_min": ("单价下限", "常用单价下限", "price_min"),
    "price_max": ("单价上限", "常用单价上限", "price_max"),
    "price": ("常用单价", "单价", "price"),
    "note": ("备注", "note"),
}


class CalcError(Exception):
    pass


def die(msg):
    raise CalcError(msg)


# ---------------------------------------------------------------- 基础工具
def to_dec(value, field):
    try:
        return D(str(value).strip())
    except (InvalidOperation, ValueError):
        die(f"{field} 不是有效数字：{value!r}")


def as_qty(value, field):
    d = to_dec(value, field)
    if d != d.to_integral_value() or d <= 0:
        die(f"{field} 必须为正整数件数，收到 {value!r}")
    return int(d)


def q2(d):
    return d.quantize(D("0.01"), rounding=ROUND_HALF_UP)


def fmt(d):
    if d is None:
        return None
    return format(d.normalize(), "f")


def cn_date(value):
    """2026-11-27 -> 2026年11月27日；其他格式原样返回。"""
    s = str(value or "").strip()
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})$", s)
    return f"{m.group(1)}年{int(m.group(2))}月{int(m.group(3))}日" if m else s


def read_json(args):
    if args.json_text:
        text = args.json_text
    elif args.input:
        text = sys.stdin.read() if args.input == "-" else open(args.input, encoding="utf-8").read()
    else:
        return None
    try:
        return json.loads(text)
    except json.JSONDecodeError as e:
        die(f"JSON 解析失败：{e}")


def parse_quick_items(text):
    items = []
    for part in re.split(r"[,，、;；\s]+", text.strip()):
        if not part:
            continue
        seg = part.split(":")
        if len(seg) == 2:
            item = {"code": seg[0].strip(), "qty": seg[1].strip()}
        elif len(seg) == 3:
            item = {"code": seg[0].strip(), "qty": seg[1].strip(), "price": seg[2].strip()}
        else:
            die(f"无法解析 {part!r}，格式应为 编码:件数[:单价]")
        items.append(item)
    return items


def parse_names(value):
    """'甲,乙;丙' -> ['甲', '乙', '丙']"""
    return [s for s in re.split(r"[,，;；、\s]+", str(value or "").strip()) if s]


# ---------------------------------------------------------------- 配置与产品表
def load_config():
    if not os.path.exists(CONFIG_PATH):
        return {}
    try:
        with open(CONFIG_PATH, encoding="utf-8") as f:
            cfg = json.load(f)
        return cfg if isinstance(cfg, dict) else {}
    except Exception:
        return {}


def save_config(cfg):
    os.makedirs(CONFIG_DIR, exist_ok=True)
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


def load_products():
    if not os.path.exists(PRODUCTS_PATH):
        return {}
    try:
        with open(PRODUCTS_PATH, encoding="utf-8") as f:
            rows = json.load(f)
        return rows if isinstance(rows, dict) else {}
    except Exception:
        return {}


def save_products(products):
    os.makedirs(CONFIG_DIR, exist_ok=True)
    with open(PRODUCTS_PATH, "w", encoding="utf-8") as f:
        json.dump(products, f, ensure_ascii=False, indent=2)


def get_product(code):
    """返回产品 dict（Decimal 化），不存在则报错并提示如何配置。"""
    rows = load_products()
    raw = rows.get(code)
    if not raw:
        hint = "产品表为空" if not rows else f"未配置编码 {code!r}"
        die(f"{hint}，请先用 product add 添加或 product import 导入产品表（可用编码见 product list）")
    out = dict(raw)
    out["weight"] = to_dec(raw.get("weight"), f"产品 {code} 单件毛重")
    ratio = raw.get("ratio")
    out["ratio"] = None if ratio in (None, "", "—") else to_dec(ratio, f"产品 {code} 搭赠比例")
    lo, hi = raw.get("price_min"), raw.get("price_max")
    out["price"] = (None, None) if lo in (None, "") else (to_dec(lo, f"产品 {code} 单价下限"),
                                                     to_dec(hi if hi not in (None, "") else lo, f"产品 {code} 单价上限"))
    return out


def config_status(cfg, key):
    value = str(cfg.get(key) or "").strip()
    if not value:
        return value, "未配置"
    return value, ("可用" if os.path.exists(value) else "路径不存在")


def render_config_md(cfg):
    company = str(cfg.get("company") or "").strip()
    out = [f"本机配置：`{CONFIG_PATH}`", "", "## 基本信息", "",
           "| 项目 | 值 | 状态 | 说明 |", "| --- | --- | --- | --- |"]
    out.append(f"| 公司抬头 | {company or '—'} | {'已配置' if company else '未配置'} | "
               f"{'订单标题「' + company + '订单」' if company else '未配置时订单标题只显示「订单」'} |")
    for key, (label, desc, _) in CONFIG_KEYS.items():
        value, status = config_status(cfg, key)
        out.append(f"| {label} | {value or '—'} | {status} | {desc} |")
    internal = [s for s in (cfg.get("internal_customers") or []) if s]
    out.append(f"| 内部流转客户 | {'、'.join(internal) or '—'} | {'已配置' if internal else '未配置'} | 这些客户的单据不搭赠、无单价 |")
    nb = cfg.get("no_bonus") or {}
    nb_desc = "；".join(f"{k}：{'、'.join(v) if v else '全部'}" for k, v in nb.items()) or "—"
    out.append(f"| 不搭赠规则 | {nb_desc} | {'已配置' if nb else '未配置'} | 指定客户订购指定产品不搭赠 |")
    missing = [CONFIG_KEYS[k][0] for k in ("ledger", "distributors")
               if config_status(cfg, k)[1] == "未配置"]
    if not company:
        missing.insert(0, "公司抬头")
    if missing:
        out.append("")
        out.append("提示：以下项目尚未设置，请向用户询问后用 config 子命令写入：" + "、".join(missing))
    return "\n".join(out)


def render_products_md(products):
    out = [f"产品表：`{PRODUCTS_PATH}`", ""]
    if not products:
        out += ["（产品表为空）请先添加产品：",
                "  product add --code 编码 --name 名称 --spec 规格 --unit 单位 --weight 毛重kg --ratio 比例% --price-min 最低价 --price-max 最高价",
                "  product import --csv 商品明细.csv（表头见 SKILL.md）"]
        return "\n".join(out)
    out += ["| 编码 | 产品名称 | 规格 | 单位 | 常用单价(元/件) | 搭赠比例 | 单件毛重 | 备注 |",
            "| --- | --- | --- | --- | --- | --- | --- | --- |"]
    for code, p in products.items():
        lo, hi = p.get("price_min"), p.get("price_max")
        if lo in (None, ""):
            price = "—"
        else:
            price = fmt(D(str(lo))) if (hi in (None, "", str(lo)) or D(str(hi)) == D(str(lo))) else f"{fmt(D(str(lo)))}~{fmt(D(str(hi)))}"
        ratio = "—" if p.get("ratio") in (None, "", "—") else f"{p['ratio']}%"
        out.append(f"| {code} | {p.get('name', '')} | {p.get('spec', '')} | {p.get('unit', '')} | {price} | {ratio} | "
                   f"{p.get('weight', '')}kg | {p.get('note', '')} |")
    return "\n".join(out)


def do_product(args):
    products = load_products()
    if args.action == "list":
        if args.json:
            print(json.dumps(products, ensure_ascii=False, indent=2))
        else:
            print(render_products_md(products))
        return

    if args.action == "add":
        code = (args.code or "").strip()
        if not code:
            die("add 需要 --code")
        row = {
            "name": (args.name or "").strip() or die("--name 必填"),
            "spec": (args.spec or "").strip(),
            "unit": (args.unit or "").strip() or "件",
            "weight": fmt(to_dec(args.weight, "--weight 单件毛重(kg)")),
            "ratio": None if args.ratio in (None, "") else fmt(to_dec(args.ratio, "--ratio 搭赠比例(%)")),
            "price_min": None, "price_max": None, "note": (args.note or "").strip(),
        }
        if args.price_min not in (None, ""):
            row["price_min"] = fmt(to_dec(args.price_min, "--price-min"))
            row["price_max"] = fmt(to_dec(args.price_max if args.price_max not in (None, "") else args.price_min, "--price-max"))
        products[code] = row
        save_products(products)
        print(f"已保存产品 {code}：{row['name']} {row['spec']}（{row['unit']}，毛重 {row['weight']}kg，"
              f"搭赠 {row['ratio'] if row['ratio'] is not None else '—'}%，单价 {row['price_min'] if row['price_min'] else '—'}）")
        return

    if args.action == "remove":
        code = (args.code or "").strip()
        if code not in products:
            die(f"产品表里没有编码 {code!r}")
        del products[code]
        save_products(products)
        print(f"已删除产品 {code}")
        return

    if args.action == "import":
        path = os.path.expanduser(args.csv)
        if not os.path.exists(path):
            die(f"CSV 文件不存在：{path}")
        rows = None
        for enc in ("utf-8-sig", "gbk", "gb18030"):
            try:
                with open(path, encoding=enc, newline="") as f:
                    rows = list(csv.reader(f))
                break
            except UnicodeDecodeError:
                continue
        if not rows:
            die("CSV 读取失败或文件为空")
        header = [h.strip() for h in rows[0]]
        col = {}
        for key, names in CSV_COLUMNS.items():
            for i, h in enumerate(header):
                if h.lower() in [n.lower() for n in names] and key not in col:
                    col[key] = i
        if "code" not in col or "name" not in col:
            die(f"CSV 表头需至少包含「编码」「产品名称」两列，当前表头：{header}")
        added, skipped = 0, []
        for n, r in enumerate(rows[1:], 2):
            if not any(x.strip() for x in r):
                continue
            get = lambda k: (r[col[k]].strip() if k in col and col[k] < len(r) else "")
            code = get("code")
            if not code:
                skipped.append(f"第 {n} 行缺少编码")
                continue
            lo, hi = get("price_min") or get("price"), get("price_max") or get("price")
            try:
                weight = fmt(to_dec(get("weight"), f"第 {n} 行 毛重"))
            except CalcError as e:
                skipped.append(f"第 {n} 行：{e}")
                continue
            products[code] = {
                "name": get("name"), "spec": get("spec"), "unit": get("unit") or "件", "weight": weight,
                "ratio": get("ratio") or None,
                "price_min": lo or None, "price_max": hi or None, "note": get("note"),
            }
            added += 1
        save_products(products)
        print(f"已导入 {added} 个产品（共 {len(products)} 个），保存到 {PRODUCTS_PATH}")
        if skipped:
            print("跳过：")
            for s in skipped:
                print(f"- {s}")
        return
    die(f"未知 product 操作：{args.action}")


# ---------------------------------------------------------------- order
def calc_order(doc, cfg):
    customer = str(doc.get("customer", "")).strip()
    owner = str(doc.get("owner") or "").strip()
    internal_names = [s for s in (cfg.get("internal_customers") or []) if s]
    no_bonus_rules = {k: [c for c in (v or []) if c] for k, v in (cfg.get("no_bonus") or {}).items() if k}
    internal = bool(doc.get("internal")) or any(n in customer for n in internal_names) or any(n in owner for n in internal_names)
    doc_type = str(doc.get("doc_type") or "订单")
    date = doc.get("date")
    items = doc.get("items") or []
    if not customer:
        die("缺少 customer（客户名称）：做订单必须填写客户名称")
    if not items:
        die("缺少 items（至少一行产品）")
    parties = [n for n in (owner, customer) if n]

    lines, warnings = [], []
    if internal:
        warnings.append(f"{customer}：公司内部流转订单，不搭赠、无单价，只记品名、件数和吨位")

    tot_qty = tot_bonus = 0
    tot_amount = ZERO
    tot_tonnage = ZERO

    for idx, it in enumerate(items, 1):
        code = str(it.get("code", "")).strip()
        p = get_product(code)
        name = str(it.get("name") or p["name"]).strip()
        spec = str(it.get("spec") if it.get("spec") is not None else p["spec"]).strip()
        unit = str(it.get("unit") or p["unit"]).strip()
        tag = f"第 {idx} 行 {name}{spec}（{code}）"
        qty = as_qty(it.get("qty"), f"{tag} 件数")
        weight = to_dec(it["weight"], f"{tag} 毛重") if it.get("weight") is not None else p["weight"]

        std_ratio = p["ratio"]
        if it.get("ratio") is not None and str(it.get("ratio")).strip() != "":
            ratio = to_dec(it["ratio"], f"{tag} ratio")
            if std_ratio is None:
                warnings.append(f"{name}{spec}：该产品无标准搭赠比例，已按指定比例 {fmt(ratio)}% 搭赠")
            elif ratio != std_ratio:
                warnings.append(f"{name}{spec}：搭赠比例 {fmt(ratio)}% 与标准 {fmt(std_ratio)}% 不同，请确认是否为活动单")
        else:
            ratio = std_ratio

        lo, hi = p["price"]
        price = None
        if internal:
            price = None
        elif it.get("price") is not None and str(it.get("price")).strip() != "":
            price = to_dec(it["price"], f"{tag} 单价")
        elif lo is not None and lo == hi:
            price = lo
        is_free = price is not None and price == 0
        if not internal and price is None:
            if lo is None:
                die(f"{tag} 未配置常用单价，请在行内提供 price")
            die(f"{tag} 常用单价为 {fmt(lo)}~{fmt(hi)} 元，请在行内提供 price")
        if not internal and lo is not None and not is_free and not (lo <= price <= hi):
            warnings.append(f"{name}{spec}：单价 {fmt(price)} 元不在常用范围 {fmt(lo)}~{fmt(hi)} 元，请核对")

        bonus, reason = 0, ""
        if it.get("no_bonus"):
            reason = "行指定不搭赠"
        elif internal:
            reason = "内部流转单不搭赠"
        else:
            matched = next((k for k, codes in no_bonus_rules.items()
                            if any(n == k or k in n for n in parties)
                            and (not codes or "*" in codes or code in codes)), None)
            if matched:
                reason = f"{matched}订此品不搭赠"
            elif is_free:
                reason = "单价为 0（赠品/补货）不搭赠"
            elif ratio is None:
                reason = "无标准搭赠比例，未搭赠"
                warnings.append(f"{name}{spec}：无标准搭赠比例，本行未搭赠；如需搭赠请在行内提供 ratio")
            elif ratio == 0:
                reason = "不搭赠"
            else:
                bonus = int((D(qty) * ratio / HUNDRED).to_integral_value(rounding=ROUND_DOWN))

        user_note = str(it.get("note") or "").strip()
        if internal:
            note = user_note or "内部流转"
        elif is_free:
            note = user_note or "赠品/补货（单价 0）"
        else:
            note = user_note or "订单"
        if reason and not internal and not is_free:
            note = (note + "；" if note else "") + reason
        elif internal and user_note:
            note = user_note + "；内部流转单不搭赠"
        if p.get("note") and p["note"] not in note:
            note = (note + "；" if note else "") + p["note"]
        bonus_note = f"搭赠：{qty}搭{bonus}" if bonus > 0 else ""

        total_qty = qty + bonus
        amount = None if price is None else D(qty) * price
        tonnage = D(total_qty) * weight / D("1000")

        tot_qty += qty
        tot_bonus += bonus
        tot_amount += amount or ZERO
        tot_tonnage += tonnage

        lines.append({
            "code": code, "name": name, "spec": spec, "unit": unit,
            "price": fmt(price), "qty": qty, "ratio": None if ratio is None else fmt(ratio), "bonus": bonus,
            "total_qty": total_qty, "amount": None if amount is None else str(q2(amount)),
            "amount_plain": fmt(amount), "tonnage": str(q2(tonnage)),
            "note": note, "bonus_note": bonus_note,
        })

    return {
        "company": str(doc.get("company") if doc.get("company") is not None else (cfg.get("company") or DEFAULT_COMPANY)).strip(),
        "customer": customer, "owner": owner, "doc_type": doc_type, "date": date,
        "date_cn": cn_date(date) if date else "", "internal": internal,
        "lines": lines,
        "form": {k: str(doc.get(k) or "").strip() for k in ("handler", "customer_addr", "receiver", "receiver_phone")},
        "totals": {
            "qty": tot_qty, "bonus": tot_bonus, "total_qty": tot_qty + tot_bonus,
            "amount": None if internal else str(q2(tot_amount)), "tonnage": str(q2(tot_tonnage)),
        },
        "warnings": warnings,
    }


def _price2(s):
    return "—" if s is None else str(q2(D(s)))


def render_order_form(r):
    t = r["totals"]
    out = [f"{r['company']}{r['doc_type']}", ""]
    out.append(f"| 客户：{r['customer']} | 负责人：{r['owner']} | 下单日期：{r['date_cn']} |")
    out.append("| --- | --- | --- |")
    out.append("")
    out.append("| 序号 | 产品名称 | 规格 | 单位 | 含税单价/元 | 数量/件 | 价税合计/元 | 备注 |")
    out.append("| --- | --- | --- | --- | --- | --- | --- | --- |")
    seq = 0
    for l in r["lines"]:
        seq += 1
        out.append(f"| {seq} | {l['name']} | {l['spec']} | {l['unit']} | {_price2(l['price'])} | "
                   f"{l['qty']} | {'—' if l['amount_plain'] is None else l['amount_plain']} | {l['note']} |")
        if l["bonus"] > 0:
            seq += 1
            out.append(f"| {seq} | {l['name']} | {l['spec']} | {l['unit']} | 0.00 | {l['bonus']} | 0 | {l['bonus_note']} |")
    out.append(f"| 合计 |  |  |  |  | {t['total_qty']} | {'—' if t['amount'] is None else fmt(D(t['amount']))} |  |")
    out.append("")
    f = r["form"]
    out.append(f"| 经办人：{f['handler']} | 客户地址：{f['customer_addr']} | 收货人：{f['receiver']} | 联系电话：{f['receiver_phone']} |")
    out.append("| --- | --- | --- | --- |")
    out.append("")
    out.append("客户签字盖章：________________")
    out.append("")
    summary = f"订单 {t['qty']} 件 + 搭赠 {t['bonus']} 件 = 合计 {t['total_qty']} 件；吨位 {t['tonnage']} 吨"
    if t["amount"] is not None:
        summary += f"；价税合计 ¥{t['amount']}"
    out.append(summary)
    if r["warnings"]:
        out.append("")
        out.append("提示：")
        for w in r["warnings"]:
            out.append(f"- {w}")
    return "\n".join(out)


def render_order_detail(r):
    out = []
    head = f"客户：{r['customer']}"
    if r.get("owner"):
        head += f"　负责人：{r['owner']}"
    head += f"　单据：{r['doc_type']}"
    if r.get("date"):
        head += f"　日期：{r['date']}"
    out.append(head)
    out.append("")
    out.append("| 编码 | 品名 | 规格 | 单位 | 单价(元) | 订单件数 | 搭赠比例 | 搭赠件数 | 合计件数 | 金额(元) | 吨位 | 备注 |")
    out.append("| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |")
    for l in r["lines"]:
        ratio = "—" if l["ratio"] is None else f"{l['ratio']}%"
        out.append(f"| {l['code']} | {l['name']} | {l['spec']} | {l['unit']} | {_price2(l['price'])} | {l['qty']} | {ratio} | "
                   f"{l['bonus']} | {l['total_qty']} | {'—' if l['amount'] is None else l['amount']} | {l['tonnage']} | {l['note']} |")
    t = r["totals"]
    out.append(f"| 合计 | | | | | {t['qty']} | | {t['bonus']} | {t['total_qty']} | "
               f"{'—' if t['amount'] is None else t['amount']} | {t['tonnage']} | |")
    out.append("")
    summary = f"订单 {t['qty']} 件 + 搭赠 {t['bonus']} 件 = 合计 {t['total_qty']} 件；吨位 {t['tonnage']} 吨"
    if t["amount"] is not None:
        summary += f"；金额 ¥{t['amount']}"
    out.append(summary)
    if r["warnings"]:
        out.append("")
        out.append("提示：")
        for w in r["warnings"]:
            out.append(f"- {w}")
    return "\n".join(out)


# ---------------------------------------------------------------- payment
def calc_payment(doc):
    month = doc.get("month")
    teams = doc.get("teams") or []
    if not teams:
        die("缺少 teams（至少一个团队）")
    rows, warnings = [], []
    tot_target = tot_actual = ZERO
    for t in teams:
        name = str(t.get("name", "")).strip()
        if not name:
            die("teams 中存在未填写 name 的团队")
        owner = str(t.get("owner") or "—")
        target = to_dec(t.get("target", 0), f"{name} 目标")
        amounts = t.get("amounts") or {}
        if isinstance(amounts, list):
            amounts = {str(i + 1): v for i, v in enumerate(amounts)}
        actual, count = ZERO, 0
        for k, v in amounts.items():
            if v is None or str(v).strip() == "":
                continue
            actual += to_dec(v, f"{name} 在 {k} 的回款")
            count += 1
        if target == 0:
            warnings.append(f"{name}：目标为 0，无法计算完成率")
            rate = None
        else:
            rate = q2(actual / target * HUNDRED)
        tot_target += target
        tot_actual += actual
        rows.append({"name": name, "owner": owner, "target": fmt(target), "actual": fmt(actual),
                     "rate": None if rate is None else fmt(rate), "count": count})
    total_rate = None if tot_target == 0 else q2(tot_actual / tot_target * HUNDRED)
    return {
        "month": month, "rows": rows,
        "total": {"target": fmt(tot_target), "actual": fmt(tot_actual),
                  "rate": None if total_rate is None else fmt(total_rate), "count": sum(r["count"] for r in rows)},
        "warnings": warnings,
    }


def render_payment_md(r):
    out = []
    title = "回款汇总"
    if r.get("month"):
        title += f"（{r['month']}）"
    out.append(f"{title}　单位：万元")
    out.append("")
    out.append("| 团队 | 负责人 | 目标(万元) | 实际回款(万元) | 完成率 | 笔数 |")
    out.append("| --- | --- | --- | --- | --- | --- |")
    for row in r["rows"]:
        out.append(f"| {row['name']} | {row['owner']} | {row['target']} | {row['actual']} | "
                   f"{'—' if row['rate'] is None else row['rate'] + '%'} | {row['count']} |")
    t = r["total"]
    out.append(f"| 合计 | — | {t['target']} | {t['actual']} | {'—' if t['rate'] is None else t['rate'] + '%'} | {t['count']} |")
    if r["warnings"]:
        out.append("")
        out.append("提示：")
        for w in r["warnings"]:
            out.append(f"- {w}")
    return "\n".join(out)


# ---------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description="调味品销售内勤计算脚本")
    common = argparse.ArgumentParser(add_help=False)
    common.add_argument("--json", action="store_true", help="以 JSON 输出")
    sub = ap.add_subparsers(dest="cmd", required=True)

    a_cfg = sub.add_parser("config", parents=[common], help="查看 / 设置本机配置")
    a_cfg.add_argument("--company", help="公司抬头，如 XX食品有限公司")
    a_cfg.add_argument("--ledger", help="回款台账 Markdown 路径")
    a_cfg.add_argument("--distributors", help="经销商表 Excel 路径")
    a_cfg.add_argument("--payment-xlsx", help="回款源表 Excel 路径")
    a_cfg.add_argument("--products-xlsx", help="商品明细表 Excel 路径")
    a_cfg.add_argument("--shipment-xlsx", help="每日发货表路径（周看板输入）")
    a_cfg.add_argument("--inventory-xlsx", help="库存表路径（周看板输入）")
    a_cfg.add_argument("--internal-customers", help="内部流转客户名，逗号分隔（不搭赠、无单价）")
    a_cfg.add_argument("--no-bonus", help='不搭赠规则，格式 "客户名=编码,编码;客户名2=*"')

    a_prod = sub.add_parser("product", parents=[common], help="产品表：list / add / remove / import")
    a_prod.add_argument("action", choices=["list", "add", "remove", "import"])
    a_prod.add_argument("--code", help="产品编码")
    a_prod.add_argument("--name", help="产品名称")
    a_prod.add_argument("--spec", help="规格，如 10kg")
    a_prod.add_argument("--unit", help="单位，如 桶 / 箱")
    a_prod.add_argument("--weight", help="单件毛重（kg）")
    a_prod.add_argument("--ratio", help="标准搭赠比例（%），不搭赠填 0")
    a_prod.add_argument("--price-min", help="常用单价下限（元）")
    a_prod.add_argument("--price-max", help="常用单价上限（元），等于下限可省略")
    a_prod.add_argument("--note", help="备注")
    a_prod.add_argument("--csv", help="import：CSV 文件路径")

    a_order = sub.add_parser("order", parents=[common], help="计算订单/发货单的搭赠、金额、吨位")
    a_order.add_argument("--input", help="JSON 文件路径，- 表示 stdin")
    a_order.add_argument("--json-text", help="直接传 JSON 字符串")
    a_order.add_argument("--customer", help="客户名称（快捷模式，必填）")
    a_order.add_argument("--owner", help="负责人 / 销售（快捷模式）")
    a_order.add_argument("--doc-type", help="单据类型：订单 / 发货单（默认订单）")
    a_order.add_argument("--date", help="下单日期，如 2026-11-27")
    a_order.add_argument("--items", help='快捷模式：编码:件数[:单价]，逗号分隔，如 "A001:200,B002:100:57.6"')
    a_order.add_argument("--internal", action="store_true", help="标记为内部流转单")
    a_order.add_argument("--detail", action="store_true", help="输出带编码/比例/吨位的明细表，而不是公司订单样式")

    a_pay = sub.add_parser("payment", parents=[common], help="回款台账汇总与完成率")
    a_pay.add_argument("--input", help="JSON 文件路径，- 表示 stdin")
    a_pay.add_argument("--json-text", help="直接传 JSON 字符串")

    args = ap.parse_args()
    try:
        if args.cmd == "config":
            cfg = load_config()
            changed = False
            for key in list(CONFIG_KEYS) + ["company"]:
                value = getattr(args, key)
                if value is not None and value.strip():
                    cfg[key] = os.path.expanduser(value.strip()) if key in CONFIG_KEYS else value.strip()
                    changed = True
            if args.internal_customers is not None:
                cfg["internal_customers"] = parse_names(args.internal_customers)
                changed = True
            if args.no_bonus is not None:
                rules = {}
                for part in re.split(r"[;；\n]+", args.no_bonus.strip()):
                    if not part.strip():
                        continue
                    if "=" not in part and "＝" not in part:
                        die(f'--no-bonus 格式应为 "客户名=编码,编码;客户名2=*"，收到 {part!r}')
                    k, v = re.split(r"[=＝]", part, maxsplit=1)
                    rules[k.strip()] = parse_names(v) or ["*"]
                cfg["no_bonus"] = rules
                changed = True
            if changed:
                save_config(cfg)
            if args.json:
                print(json.dumps(cfg, ensure_ascii=False, indent=2))
            else:
                print(render_config_md(cfg))
            return

        if args.cmd == "product":
            do_product(args)
            return

        if args.cmd == "order":
            doc = read_json(args)
            if doc is None:
                if not args.items:
                    ap.error("请提供 --input/--json-text，或使用 --customer + --items 快捷模式")
                if not args.customer:
                    die("缺少 customer（客户名称）：做订单必须填写客户名称，请用 --customer 提供")
                doc = {"customer": args.customer, "items": parse_quick_items(args.items)}
                if args.owner:
                    doc["owner"] = args.owner
                if args.doc_type:
                    doc["doc_type"] = args.doc_type
                if args.date:
                    doc["date"] = args.date
                if args.internal:
                    doc["internal"] = True
            if not isinstance(doc, dict):
                die("JSON 顶层必须是对象")
            r = calc_order(doc, load_config())
            if args.json:
                print(json.dumps(r, ensure_ascii=False, indent=2))
            else:
                print(render_order_detail(r) if args.detail else render_order_form(r))
            return

        doc = read_json(args)
        if doc is None:
            ap.error("payment 请提供 --input 或 --json-text")
        if not isinstance(doc, dict):
            die("JSON 顶层必须是对象")
        r = calc_payment(doc)
        print(json.dumps(r, ensure_ascii=False, indent=2) if args.json else render_payment_md(r))
    except CalcError as e:
        print(f"错误：{e}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()

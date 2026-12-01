#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
调味品销售内勤 · 周看板生成脚本

输入：每日回款表（CSV / XLSX / 回款台账 Markdown）、每日发货表（CSV / XLSX）、库存表（CSV / XLSX）
输出：自包含单页 HTML 周报看板（回款 × 发货 × 库存 三表联动）

子命令：
  check     检查三张表的表头识别情况，不生成看板
  generate  生成周看板
  demo      生成一套明确标注「模拟数据」的示例表，用于试跑

金额内部统一按「元」计算，看板展示按「万元」。所有指标由本脚本从表格计算，不编造。
"""
import argparse
import csv
import html
import json
import os
import random
import re
import sys
from collections import defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

try:
    from openpyxl import load_workbook
except ImportError:
    load_workbook = None

D = Decimal
ZERO = D("0")
CONFIG_PATH = Path(os.path.expanduser("~/.workbuddy/condiment-sales-backoffice/config.json"))
STYLE_PATH = Path(__file__).resolve().parents[1] / "assets" / "dashboard_style.css"

COLORS = ["#A41E1E", "#C69A56", "#6B4FBB", "#3E8E8A", "#C1272D", "#C9A14B",
          "#7A1414", "#5C8A3F", "#8B7E6F", "#A4804E"]


class SheetError(Exception):
    pass


def die(msg):
    raise SheetError(msg)


def esc(value):
    return html.escape(str(value if value is not None else ""))


def to_d(value, field="数值"):
    if value is None or value == "":
        return ZERO
    if isinstance(value, D):
        return value
    s = str(value).strip().replace(",", "").replace("￥", "").replace("¥", "")
    s = s.replace("万", "").replace("元", "").replace("%", "").strip()
    if s.startswith("+"):
        s = s[1:]
    if s in ("", "-", "—", "/", "N/A"):
        return ZERO
    try:
        return D(s)
    except (InvalidOperation, ValueError):
        die(f"{field} 不是有效数字：{value!r}")


def q2(d):
    return (d or ZERO).quantize(D("0.01"), rounding=ROUND_HALF_UP)


def f(d):
    return float(d or ZERO)


def wan(d, digits=2):
    v = q2((d or ZERO) / D("10000"))
    return f"{v:,.{digits}f}"


def num(d, digits=0):
    v = q2(d or ZERO)
    if digits == 0:
        return f"{int(v):,}"
    return f"{v:,.{digits}f}"


def pct(part, total, digits=1):
    if not total:
        return "—"
    return f"{float(part) / float(total) * 100:.{digits}f}%"


def parse_date(value, default_year=None):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    s = str(value or "").strip()
    if not s:
        return None
    m = re.search(r"(\d{4})[-/年.](\d{1,2})[-/月.](\d{1,2})", s)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    m = re.match(r"^(\d{1,2})[/-](\d{1,2})$", s)
    if m and default_year:
        try:
            return date(default_year, int(m.group(1)), int(m.group(2)))
        except ValueError:
            return None
    return None


def money_yuan(value, header=""):
    """按表头/单元格的「万元」标记换算为元。"""
    if value is None or value == "":
        return ZERO
    s = str(value).strip()
    factor = D("10000") if ("万元" in str(header) or "万" in s or "(万)" in str(header)) else D("1")
    return to_d(value) * factor


def norm_header(value):
    return re.sub(r"[\s（）()【】\[\]/\\:：·_\-—']", "", str(value or "")).lower()


# ---------------------------------------------------------------- 表头识别
ALIASES = {
    "payment": {
        "date": ("日期", "回款日期", "收款日期", "到账日期", "单据日期", "统计日期", "date"),
        "team": ("团队", "小组", "组别", "部门", "team"),
        "owner": ("负责人", "业务员", "销售", "业务", "owner"),
        "customer": ("客户", "客户名称", "经销商", "打款单位", "customer"),
        "amount": ("回款金额", "收款金额", "到账金额", "金额", "本次回款", "价税合计", "amount"),
        "target": ("目标", "目标万元", "任务", "任务额", "回款目标", "target"),
        "note": ("备注", "说明", "note"),
    },
    "shipment": {
        "date": ("日期", "发货日期", "单据日期", "下单日期", "出库日期", "date"),
        "team": ("团队", "小组", "组别", "部门", "team"),
        "owner": ("负责人", "业务员", "销售", "业务", "owner"),
        "customer": ("客户", "客户名称", "经销商", "收货单位", "单位名称", "customer"),
        "code": ("产品编码", "商品编码", "编码", "货号", "code"),
        "product": ("产品名称", "商品名称", "品名", "产品", "商品", "product"),
        "spec": ("规格", "型号", "spec"),
        "qty": ("发货件数", "件数", "数量", "箱数", "发货数量", "qty"),
        "price": ("含税单价", "单价", "price"),
        "amount": ("发货金额", "价税合计", "金额", "含税金额", "amount"),
        "tonnage": ("吨位", "吨数", "重量吨", "tonnage"),
        "weight": ("单件毛重kg", "单件毛重", "毛重kg", "毛重", "weight"),
        "note": ("备注", "说明", "note"),
    },
    "inventory": {
        "date": ("盘点日期", "日期", "库存日期", "date"),
        "code": ("产品编码", "商品编码", "编码", "货号", "code"),
        "product": ("产品名称", "商品名称", "品名", "产品", "商品", "product"),
        "spec": ("规格", "型号", "spec"),
        "qty": ("库存数量", "库存件数", "结存数量", "结存", "现货", "库存", "qty"),
        "price": ("单价", "成本单价", "含税单价", "price"),
        "amount": ("库存金额", "金额", "结存金额", "amount"),
        "safety": ("安全库存", "最低库存", "库存下限", "安全件数", "safety"),
        "note": ("备注", "说明", "note"),
    },
}


def match_field(header, kind):
    n = norm_header(header)
    if not n:
        return None
    # 精确匹配优先
    for field, names in ALIASES[kind].items():
        for name in names:
            if n == norm_header(name):
                return field
    # 再按包含匹配（长名优先，避免「金额」抢走「库存金额」）
    candidates = []
    for field, names in ALIASES[kind].items():
        for name in names:
            nn = norm_header(name)
            if len(nn) >= 2 and nn in n:
                candidates.append((len(nn), field))
    if candidates:
        return sorted(candidates, reverse=True)[0][1]
    return None


# ---------------------------------------------------------------- 读表
def _rows_from_matrix(matrix):
    headers = None
    hidx = 0
    for i, row in enumerate(matrix[:15]):
        cells = [str(c).strip() if c is not None else "" for c in row]
        if sum(1 for c in cells if c) >= 2:
            headers, hidx = cells, i
            break
    if not headers:
        return [], []
    out = []
    for row in matrix[hidx + 1:]:
        if not any(c not in (None, "") for c in row):
            continue
        item = {}
        for j, h in enumerate(headers):
            if h and j < len(row):
                item[h] = row[j]
        out.append(item)
    return out, headers


def _read_md_ledger(path):
    """解析 payment-flow.md 风格的宽表台账：团队/负责人/目标/日期列。"""
    text = Path(path).read_text(encoding="utf-8", errors="replace")
    sections = re.split(r"(?m)^##\s+", text)
    ledger_rows, seen_headers = [], []
    for sec in sections[1:]:
        title = sec.splitlines()[0] if sec.splitlines() else ""
        m = re.match(r"(\d{4})年(\d{1,2})月", title)
        year = int(m.group(1)) if m else None
        lines = [l.strip() for l in sec.splitlines() if l.strip().startswith("|")]
        if len(lines) < 2:
            continue
        cells = lambda l: [c.strip() for c in l.strip("|").split("|")]
        headers = cells(lines[0])
        if not any("团队" in h for h in headers):
            continue
        date_cols = [(i, h, parse_date(h, year)) for i, h in enumerate(headers)
                     if parse_date(h, year)]
        if not date_cols:
            continue
        seen_headers.append(title.strip())
        team_i = next((i for i, h in enumerate(headers) if "团队" in h), None)
        owner_i = next((i for i, h in enumerate(headers) if "负责人" in h), None)
        target_i = next((i for i, h in enumerate(headers) if "目标" in h), None)
        for line in lines[2:]:
            row = cells(line)
            if len(row) < len(headers):
                row += [""] * (len(headers) - len(row))
            team = row[team_i] if team_i is not None else ""
            if not team or "合计" in team or set(team) <= set("-— "):
                continue
            owner = row[owner_i] if owner_i is not None else ""
            target = row[target_i] if target_i is not None else ""
            for i, h, d in date_cols:
                val = row[i]
                if val in (None, "", "0", "0.00", "-", "—"):
                    continue
                ledger_rows.append({
                    "日期": d.isoformat(), "团队": team, "负责人": owner,
                    "目标(万元)": target, "金额(万元)": val, "备注": "台账日期列 " + h,
                })
    return ledger_rows, seen_headers


def read_table(path):
    p = Path(os.path.expanduser(str(path)))
    if not p.exists():
        die(f"找不到文件：{p}")
    suffix = p.suffix.lower()
    if suffix in (".md", ".markdown", ".txt"):
        rows, sections = _read_md_ledger(p)
        if rows:
            return rows, list(rows[0].keys()), f"Markdown 回款台账（{len(sections)} 个月段落）"
        text = p.read_text(encoding="utf-8", errors="replace")
        matrix = [[c.strip() for c in l.strip().strip("|").split("|")]
                  for l in text.splitlines() if l.strip().startswith("|")]
        return _rows_from_matrix(matrix) + (f"Markdown 表格",)
    if suffix in (".csv", ".tsv"):
        delim = "\t" if suffix == ".tsv" else None
        sample = p.read_bytes()[:4096]
        text = None
        for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk"):
            try:
                text = sample.decode(enc)
                encoding = enc
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            die(f"无法识别文件编码：{p}")
        dialect = csv.Sniffer().sniff(p.read_text(encoding=encoding, errors="replace")[:4096],
                                      delimiters=",;\t|") if delim is None else None
        with p.open(encoding=encoding, newline="") as fh:
            reader = csv.reader(fh, dialect) if dialect else csv.reader(fh, delimiter=delim)
            rows, headers = _rows_from_matrix(list(reader))
        return rows, headers, f"CSV（{encoding}）"
    if suffix in (".xlsx", ".xlsm"):
        if load_workbook is None:
            die("读取 Excel 需要 openpyxl。请先 pip install openpyxl，或把表格另存为 CSV UTF-8 后重试。")
        wb = load_workbook(p, data_only=True, read_only=True)
        best = None
        for ws in wb.worksheets:
            matrix = [list(r) for r in ws.iter_rows(values_only=True)]
            rows, headers = _rows_from_matrix(matrix)
            if headers and (best is None or len(headers) > len(best[1])):
                best = (rows, headers, ws.title)
        if not best:
            die(f"Excel 中找不到可识别的表头：{p}")
        return best[0], best[1], f"Excel / {best[2]}"
    die(f"不支持的文件格式：{p.suffix}（支持 .csv .tsv .xlsx .xlsm .md）")


def canonical(path, kind):
    rows, headers, source = read_table(path)
    mapping = {h: match_field(h, kind) for h in headers}
    out = []
    for raw in rows:
        rec = {}
        for h, value in raw.items():
            field = mapping.get(h)
            if field:
                rec[field] = value
                rec["_" + field + "_header"] = h
        if not rec:
            continue
        norm = {}
        for key in ("team", "owner", "customer", "code", "product", "spec", "note"):
            norm[key] = str(rec.get(key, "") or "").strip()
        norm["date"] = parse_date(rec.get("date"))
        for key in ("amount", "target", "qty", "price", "tonnage", "weight", "safety"):
            if key not in rec:
                continue
            h = rec.get("_" + key + "_header", "")
            if key in ("amount", "target", "price"):
                norm[key] = money_yuan(rec[key], h)
            else:
                norm[key] = to_d(rec[key], key)
        norm["_raw"] = raw
        out.append(norm)
    known = {v for v in mapping.values() if v}
    meta = {
        "path": str(path), "source": source, "rows": len(out),
        "headers": headers, "recognized": sorted(known),
        "unrecognized": [h for h, v in mapping.items() if not v],
    }
    return out, meta


def load_local_config():
    if not CONFIG_PATH.exists():
        return {}
    try:
        cfg = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
        return cfg if isinstance(cfg, dict) else {}
    except Exception:
        return {}


# ---------------------------------------------------------------- 周次与汇总
def resolve_week(args, payments, shipments):
    all_dates = [r["date"] for r in payments + shipments if r.get("date")]
    if not all_dates:
        die("回款表与发货表中都没有可识别的日期，无法划分周次。请检查日期列。")
    if args.week:
        m = re.fullmatch(r"(\d{4})-?W(\d{1,2})", args.week.strip(), re.I)
        if not m:
            die("--week 格式为 2026-W48")
        start = date.fromisocalendar(int(m.group(1)), int(m.group(2)), 1)
        end = start + timedelta(days=6)
    elif args.start and args.end:
        start, end = parse_date(args.start), parse_date(args.end)
        if not start or not end or start > end:
            die("--start / --end 日期无效或顺序错误")
    else:
        latest = max(all_dates)
        start = latest - timedelta(days=latest.weekday())
        end = start + timedelta(days=6)
    return start, end, start - timedelta(days=7), start - timedelta(days=1)


def in_range(row, start, end):
    d = row.get("date")
    return bool(d and start <= d <= end)


def top_items(counter, limit=8):
    return sorted(counter.items(), key=lambda kv: kv[1], reverse=True)[:limit]


def compute(payments, shipments, inventory, start, end, prev_start, prev_end, cfg, metas):
    pay_w = [r for r in payments if in_range(r, start, end)]
    pay_p = [r for r in payments if in_range(r, prev_start, prev_end)]
    ship_w = [r for r in shipments if in_range(r, start, end)]
    ship_p = [r for r in shipments if in_range(r, prev_start, prev_end)]

    payment = sum((r["amount"] for r in pay_w), ZERO)
    payment_prev = sum((r["amount"] for r in pay_p), ZERO)
    shipment = sum((r["amount"] for r in ship_w), ZERO)
    shipment_prev = sum((r["amount"] for r in ship_p), ZERO)
    cases = sum((r["qty"] for r in ship_w), ZERO)
    tonnage = sum((r["tonnage"] for r in ship_w), ZERO)
    if not tonnage:
        weight_map = {}
        products_path = Path(os.path.expanduser("~/.workbuddy/condiment-sales-backoffice/products.json"))
        if products_path.exists():
            try:
                weight_map = {k: to_d(v.get("weight")) for k, v in
                              json.loads(products_path.read_text(encoding="utf-8")).items()}
            except Exception:
                weight_map = {}
        for r in ship_w:
            w = r.get("weight") or weight_map.get(r.get("code"), ZERO)
            tonnage += r.get("qty", ZERO) * w / D("1000")

    # 团队目标：优先表内目标列；否则从本机配置的回款台账 Markdown 取
    targets = {}
    for r in pay_w:
        if r.get("team") and r.get("target"):
            targets[r["team"]] = max(targets.get(r["team"], ZERO), r["target"])
    ledger_targets_source = None
    if not targets and cfg.get("ledger") and Path(os.path.expanduser(cfg["ledger"])).exists():
        try:
            lrows, _ = _read_md_ledger(os.path.expanduser(cfg["ledger"]))
            for raw in lrows:
                team = raw.get("团队")
                if team and "合计" not in team:
                    targets[team] = max(targets.get(team, ZERO), money_yuan(raw.get("目标(万元)", ""), "目标(万元)"))
            ledger_targets_source = cfg["ledger"]
        except Exception:
            pass
    target_total = sum(targets.values(), ZERO)

    pay_by_team = defaultdict(lambda: ZERO)
    pay_by_owner = defaultdict(lambda: ZERO)
    ship_by_team = defaultdict(lambda: ZERO)
    ship_by_owner = defaultdict(lambda: ZERO)
    ship_by_product = defaultdict(lambda: ZERO)
    qty_by_product = defaultdict(lambda: ZERO)
    ship_by_customer = defaultdict(lambda: ZERO)
    qty_by_customer = defaultdict(lambda: ZERO)
    pay_by_day = defaultdict(lambda: ZERO)
    ship_by_day = defaultdict(lambda: ZERO)
    owner_customer = defaultdict(set)

    for r in pay_w:
        team = r.get("team") or "未标团队"
        owner = r.get("owner") or "未标负责人"
        pay_by_team[team] += r["amount"]
        pay_by_owner[owner] += r["amount"]
        if r.get("date"):
            pay_by_day[r["date"]] += r["amount"]
    for r in ship_w:
        team = r.get("team") or "未标团队"
        owner = r.get("owner") or "未标负责人"
        product = r.get("product") or r.get("code") or "未标产品"
        customer = r.get("customer") or "未标客户"
        ship_by_team[team] += r["amount"]
        ship_by_owner[owner] += r["amount"]
        ship_by_product[product] += r["amount"]
        qty_by_product[product] += r["qty"]
        ship_by_customer[customer] += r["amount"]
        qty_by_customer[customer] += r["qty"]
        if r.get("date"):
            ship_by_day[r["date"]] += r["amount"]
        if customer != "未标客户":
            owner_customer[owner].add(customer)

    inv_qty = sum((r["qty"] for r in inventory), ZERO)
    inv_amount = sum(((r["amount"] if r.get("amount") else
                       r.get("qty", ZERO) * r.get("price", ZERO)) for r in inventory), ZERO)
    low_stock, over_stock = [], []
    for r in inventory:
        name = r.get("product") or r.get("code") or "未标产品"
        qty = r.get("qty", ZERO)
        safety = r.get("safety", ZERO)
        weekly_qty = qty_by_product.get(name, ZERO)
        if safety and qty < safety:
            low_stock.append({"name": name, "qty": qty, "line": safety, "reason": "低于安全库存"})
        elif weekly_qty and qty < weekly_qty * D("0.5"):
            low_stock.append({"name": name, "qty": qty, "line": weekly_qty * D("0.5"),
                              "reason": "不足本周发货量一半"})
        if weekly_qty and qty > weekly_qty * D("4"):
            over_stock.append({"name": name, "qty": qty, "sold": weekly_qty,
                               "reason": "库存超过本周发货量 4 倍"})
    avg_daily_qty = cases / D("7") if cases else ZERO
    coverage = inv_qty / avg_daily_qty if avg_daily_qty else None

    days = []
    d = start
    while d <= end:
        days.append({"date": d, "pay": pay_by_day.get(d, ZERO), "ship": ship_by_day.get(d, ZERO),
                     "label": f"{d.month}/{d.day}", "weekday": "一二三四五六日"[d.weekday()]})
        d += timedelta(days=1)

    return {
        "start": start, "end": end, "prev_start": prev_start, "prev_end": prev_end,
        "payment": payment, "payment_prev": payment_prev,
        "shipment": shipment, "shipment_prev": shipment_prev,
        "cases": cases, "tonnage": tonnage,
        "target_total": target_total, "targets": targets, "ledger_targets_source": ledger_targets_source,
        "pay_by_team": pay_by_team, "pay_by_owner": pay_by_owner,
        "ship_by_team": ship_by_team, "ship_by_owner": ship_by_owner,
        "top_products": top_items(ship_by_product, 8), "top_customers": top_items(ship_by_customer, 10),
        "qty_by_product": qty_by_product, "qty_by_customer": qty_by_customer,
        "days": days, "owner_customer": owner_customer,
        "inv_qty": inv_qty, "inv_amount": inv_amount, "sku_count": len(inventory),
        "low_stock": low_stock, "over_stock": over_stock, "coverage": coverage,
        "counts": {
            "pay_w": len(pay_w), "pay_p": len(pay_p), "ship_w": len(ship_w),
            "ship_p": len(ship_p), "inv": len(inventory),
        },
        "teams": sorted(set(list(pay_by_team) + list(ship_by_team))),
        "owners": sorted(set(list(pay_by_owner) + list(ship_by_owner))),
        "active_customers": len([c for c in ship_by_customer if c != "未标客户"]),
        "active_skus": len([p for p in ship_by_product if p != "未标产品"]),
        "metas": metas,
    }


# ---------------------------------------------------------------- SVG 组件
def dual_bar_svg(days):
    max_v = max([max(f(x["pay"]), f(x["ship"])) for x in days] + [1])
    scale = D("10000")
    top = (int(max_v / float(scale)) + 1) * float(scale)
    plot_top, plot_bottom = 40.0, 280.0
    height = plot_bottom - plot_top
    parts = [f'<svg viewBox="0 0 720 320" width="100%" style="display:block">',
             '<g stroke="#E8DDD0" stroke-width="1">']
    for i in range(5):
        y = plot_top + height * i / 4
        parts.append(f'<line x1="50" x2="700" y1="{y:.1f}" y2="{y:.1f}"/>')
    parts.append(f'<line stroke="#C8B89B" stroke-width="1.5" x1="50" x2="700" y1="{plot_bottom}" y2="{plot_bottom}"/></g>')
    parts.append('<g fill="#8B7E6F" font-size="10" text-anchor="end">')
    for i in range(5):
        y = plot_top + height * i / 4
        val = top * (4 - i) / 4
        parts.append(f'<text x="44" y="{y + 4:.1f}">{val / 10000:.0f}</text>')
    parts.append('</g>')
    slot = 650.0 / len(days)
    bw = min(18.0, slot * 0.32)
    for i, item in enumerate(days):
        cx = 50 + slot * (i + 0.5)
        for j, (key, color) in enumerate((("pay", "#A41E1E"), ("ship", "#C69A56"))):
            v = f(item[key])
            h = height * v / top if top else 0
            x = cx - bw - 2 + j * (bw + 4)
            y = plot_bottom - h
            parts.append(f'<rect fill="{color}" width="{bw:.1f}" height="{h:.1f}" x="{x:.1f}" y="{y:.1f}" opacity="{0.95 if key == "pay" else 0.85}"/>')
            if h > 0:
                parts.append(f'<text fill="{color}" font-size="9" font-weight="700" text-anchor="middle" '
                             f'x="{x + bw / 2:.1f}" y="{y - 4:.1f}">{v / 10000:.1f}</text>')
        parts.append(f'<text fill="#8B7E6F" font-size="10" text-anchor="middle" x="{cx:.1f}" y="298">{esc(item["label"])}</text>')
        parts.append(f'<text fill="#8B7E6F" font-size="9" text-anchor="middle" x="{cx:.1f}" y="311">周{esc(item["weekday"])}</text>')
    parts.append('</svg>')
    return "".join(parts)


def donut_svg(items, center_value, center_label, size=130):
    total = sum(f(v) for _, v in items)
    r = 50 if size >= 130 else 44
    c = size / 2
    sw = 22 if size >= 130 else 16
    circ = 2 * 3.141592653589793 * r
    parts = [f'<svg height="{size}" viewBox="0 0 {size} {size}" width="{size}">',
             f'<circle cx="{c}" cy="{c}" fill="none" r="{r}" stroke="#E8DDD0" stroke-width="{sw}"/>']
    offset = 0.0
    for i, (_, value) in enumerate(items):
        if not total:
            break
        seg = circ * f(value) / total
        parts.append(f'<circle cx="{c}" cy="{c}" fill="none" r="{r}" stroke="{COLORS[i % len(COLORS)]}" '
                     f'stroke-dasharray="{seg:.2f} {circ - seg:.2f}" stroke-dashoffset="{-offset:.2f}" '
                     f'stroke-width="{sw}" transform="rotate(-90 {c} {c})"/>')
        offset += seg
    fs = 22 if size >= 130 else 18
    parts.append(f'<text fill="#1A1A1A" font-size="{fs}" font-weight="900" text-anchor="middle" x="{c}" y="{c - 2}">{esc(center_value)}</text>')
    parts.append(f'<text fill="#8B7E6F" font-size="10" text-anchor="middle" x="{c}" y="{c + 14}">{esc(center_label)}</text></svg>')
    return "".join(parts)


def bar_rows(items, value_fmt, limit=8):
    if not items:
        return '<div style="color:var(--muted);font-size:13px;padding:10px 0">本期无数据</div>'
    top = max(f(v) for _, v in items) or 1
    out = []
    for i, (label, value) in enumerate(items[:limit]):
        width = max(2.0, f(value) / top * 100)
        color = COLORS[i % len(COLORS)]
        out.append(
            '<div style="display:flex;align-items:center;gap:10px;margin-bottom:6px">'
            f'<span style="width:24px;color:var(--muted);font-size:12px">{i + 1:02d}</span>'
            f'<div style="flex:1;background:var(--line-soft);height:22px;border-radius:3px;overflow:hidden">'
            f'<div style="width:{width:.1f}%;background:{color};height:100%;display:flex;align-items:center;'
            f'padding-left:8px;color:#fff;font-size:12px;font-weight:700;white-space:nowrap">{esc(label)}</div></div>'
            f'<b style="font-size:12px;color:var(--brand-red);min-width:62px;text-align:right">{esc(value_fmt(value))}</b></div>')
    return "".join(out)


# ---------------------------------------------------------------- 文案规则
def build_insights(m):
    good, bad = [], []
    payment, shipment = m["payment"], m["shipment"]
    if m["counts"]["pay_p"] and m["payment_prev"]:
        delta = (payment - m["payment_prev"]) / m["payment_prev"] * 100
        if delta >= 0:
            good.append(("回款环比增长", f"本周回款 {wan(payment)} 万元，上周 {wan(m['payment_prev'])} 万元，环比 +{delta:.1f}%。"))
        else:
            bad.append(("回款环比下滑", f"本周回款 {wan(payment)} 万元，上周 {wan(m['payment_prev'])} 万元，环比 {delta:.1f}%。"))
    elif m["counts"]["pay_p"] == 0:
        bad.append(("缺少上周可比数据", "回款表未识别到上周日期行，本周无法计算环比；已在脚本中如实留空。"))
    if m["target_total"]:
        rate = f(payment) / f(m["target_total"]) * 100
        done = [t for t, v in m["targets"].items() if v and m["pay_by_team"].get(t, ZERO) >= v]
        behind = [t for t, v in m["targets"].items() if v and m["pay_by_team"].get(t, ZERO) < v * D("0.6")]
        good.append(("目标进度", f"整体完成率 {rate:.1f}%（目标 {wan(m['target_total'])} 万元）；达标团队：{'、'.join(done) if done else '暂无'}。"))
        if behind:
            bad.append(("团队进度落后", f"{'、'.join(behind)} 回款完成率低于 60%，需按团队逐笔跟进。"))
    else:
        bad.append(("回款目标未配置", "回款表中未识别到目标列，本机台账也没有可读取的目标；完成率显示为「—」，不做估算。"))
    if m["top_customers"]:
        name, value = m["top_customers"][0]
        share = f(value) / f(shipment) * 100 if shipment else 0
        good.append(("头部客户贡献", f"{name} 本周发货 {wan(value)} 万元，占本周发货额 {share:.1f}%。"))
        if share > 50:
            bad.append(("客户集中度偏高", f"第一大客户贡献 {share:.1f}% 发货额，单点波动会直接影响周报。"))
    if shipment and payment:
        ratio = f(payment) / f(shipment) * 100
        if ratio < 80:
            bad.append(("回款/发货比偏低", f"本周回款 {wan(payment)} 万元 / 发货 {wan(shipment)} 万元 = {ratio:.1f}%，应收需重点跟进。"))
        else:
            good.append(("回款覆盖发货", f"本周回款/发货比 {ratio:.1f}%（{wan(payment)} / {wan(shipment)} 万元）。"))
    if m["low_stock"]:
        items = "、".join(f"{x['name']}（{num(x['qty'])} 件，{x['reason']}）" for x in m["low_stock"][:4])
        bad.append(("低库存预警", f"共 {len(m['low_stock'])} 个 SKU 触发低库存：{items}。"))
    else:
        good.append(("库存水位正常", f"库存表 {m['sku_count']} 个 SKU 均未触发低库存规则。"))
    if m["over_stock"]:
        items = "、".join(f"{x['name']}（{num(x['qty'])} 件）" for x in m["over_stock"][:4])
        bad.append(("库存周转变慢", f"{len(m['over_stock'])} 个 SKU 库存超过本周发货量 4 倍：{items}。"))
    if m["coverage"] is not None:
        good.append(("库存可售天数", f"按本周日均发货 {num(m['cases'] / D('7'), 1)} 件估算，当前库存约可支撑 {m['coverage']:.1f} 天。"))
    peak = max(m["days"], key=lambda x: x["ship"]) if m["days"] else None
    if peak and peak["ship"]:
        share = f(peak["ship"]) / f(shipment) * 100 if shipment else 0
        good.append(("发货节奏", f"{peak['label']}（周{peak['weekday']}）为发货峰值 {wan(peak['ship'])} 万元，占本周 {share:.1f}%。"))
    return good[:6], bad[:6]


def build_actions(m, good, bad):
    cards = []
    total_gap = m["target_total"] - m["payment"] if m["target_total"] else None
    if total_gap is not None:
        behind = [(t, m["pay_by_team"].get(t, ZERO), v) for t, v in m["targets"].items()
                  if m["pay_by_team"].get(t, ZERO) < v]
        behind.sort(key=lambda x: x[1] - x[2])
        focus = "、".join(t for t, _, _ in behind[:3]) or "各团队"
        desc = (f"本周目标 {wan(m['target_total'])} 万元，实际 {wan(m['payment'])} 万元，缺口 <strong>{wan(total_gap)} 万元</strong>。"
                f"优先跟进：{esc(focus)}；按未完成金额从大到小逐笔确认到账日。")
        cards.append(("回款缺口", desc, "回款跟进"))
    else:
        cards.append(("补齐回款目标", "当前没有可识别的团队目标，无法计算完成率。建议把月目标写进回款台账的「目标(万元)」列，或在每日回款表中增加目标列。", "数据治理"))
    ratio_txt = "—"
    if m["shipment"]:
        ratio_txt = f"{f(m['payment']) / f(m['shipment']) * 100:.1f}%"
    cards.append(("应收账款", f"本周回款/发货比 <strong>{esc(ratio_txt)}</strong>。结合头部客户 "
                  f"{esc(m['top_customers'][0][0] if m['top_customers'] else '—')} 的发货额，逐户核对账期与未回款金额，周报中单列下周回款承诺。", "账期管理"))
    if m["low_stock"]:
        items = "、".join(esc(x["name"]) for x in m["low_stock"][:5])
        cards.append(("补货优先级", f"<strong>{len(m['low_stock'])} 个 SKU</strong>触发低库存（{items}）。下周一前确认生产/调拨排期，避免影响下周发货。", "供应链"))
    else:
        cards.append(("补货优先级", "本周库存表未触发低库存规则。保持现有安全库存复核频率，重点看周六、周日发货峰值前的备货。", "供应链"))
    if m["over_stock"]:
        items = "、".join(esc(x["name"]) for x in m["over_stock"][:5])
        cards.append(("库存消化", f"<strong>{len(m['over_stock'])} 个 SKU</strong>库存超过本周发货量 4 倍（{items}）。建议组合搭赠或面向存量客户做定向清库。", "库存周转"))
    else:
        cards.append(("库存消化", "库存与本周发货节奏基本匹配；对连续两周无发货的 SKU 建立观察名单，避免被动积压。", "库存周转"))
    if m["top_customers"]:
        name, value = m["top_customers"][0]
        share = f(value) / f(m["shipment"]) * 100 if m["shipment"] else 0
        cards.append(("客户结构", f"{esc(name)} 占本周发货额 <strong>{share:.1f}%</strong>。维护头部客户同时，用 TOP 10 客户清单做二线客户增量，降低单点依赖。", "客户运营"))
    else:
        cards.append(("客户结构", "发货表未识别到客户名称，无法做客户集中度分析。建议在发货表中补充客户列。", "数据治理"))
    peak = max(m["days"], key=lambda x: x["ship"]) if m["days"] else None
    if peak:
        cards.append(("周内节奏", f"发货峰值在周{esc(peak['weekday'])}（{esc(peak['label'])}，{wan(peak['ship'])} 万元）。把对账、补货确认前移到峰值日前一天，减少周末突发。", "作业节奏"))
    else:
        cards.append(("周内节奏", "发货表没有可归集的日期数据，暂无法判断周内节奏。", "数据治理"))
    return cards[:6]


# ---------------------------------------------------------------- HTML
def kpi_html(label, value, unit, delta, cls="", down=False):
    return (f'<div class="kpi-card {cls}"><div class="kpi-label">{esc(label)}</div>'
            f'<div class="kpi-value">{esc(value)}<span class="unit">{esc(unit)}</span></div>'
            f'<div class="kpi-delta{" down" if down else ""}">{esc(delta)}</div></div>')


def render_html(m, company, good, bad, actions, gen_time):
    style = STYLE_PATH.read_text(encoding="utf-8")
    s, e = m["start"], m["end"]
    iso_year, iso_week, _ = s.isocalendar()
    title = f"{company or '销售'} · {iso_year}年第{iso_week}周销售周报"
    pay_rate = f(m["payment"]) / f(m["target_total"]) * 100 if m["target_total"] else None
    wow = ((m["payment"] - m["payment_prev"]) / m["payment_prev"] * 100
           if m["counts"]["pay_p"] and m["payment_prev"] else None)
    ratio = f(m["payment"]) / f(m["shipment"]) * 100 if m["shipment"] else None

    h = []
    h.append('<!DOCTYPE html><html lang="zh-CN"><head><meta charset="UTF-8">')
    h.append('<meta content="width=device-width, initial-scale=1.0" name="viewport">')
    h.append(f'<title>{esc(title)}</title><style>{style}</style></head><body><div class="wrap">')

    # Hero
    logo = "销售<br>周报<span class='en'>WEEKLY</span>"
    h.append(f'''<section class="hero"><div class="hero-grid">
      <div class="hero-logo">{logo}</div>
      <div class="hero-main">
        <span class="hero-eyebrow">WEEKLY SALES BACKOFFICE · {iso_year}-W{iso_week:02d}</span>
        <h1 class="hero-title">{esc(company or "销售内勤")}<span class="en">Weekly Review</span></h1>
        <p class="hero-sub">每日回款 × 每日发货 × 库存快照 · 三表联动 · 自动汇总为可直接交周报的单页看板</p>
        <div class="hero-quote">数据窗口 {s.isoformat()} — {e.isoformat()}（周一至周日） · 金额单位：万元</div>
        <div class="hero-meta">
          <span class="hero-chip">📅 生成时间 <strong>{esc(gen_time)}</strong></span>
          <span class="hero-chip">🧾 回款记录 <strong>{m['counts']['pay_w']}</strong> 条</span>
          <span class="hero-chip">🚚 发货记录 <strong>{m['counts']['ship_w']}</strong> 条</span>
          <span class="hero-chip">📦 库存 SKU <strong>{m['counts']['inv']}</strong></span>
        </div>
      </div></div></section>''')

    # DNA
    h.append(f'''<section class="section"><div class="dna-strip">
      <div class="dna-item"><div class="dna-num">01</div><div class="dna-text">回款看进度</div>
        <div class="dna-quote">本周回款 {wan(m['payment'])} 万元{f' · 完成率 {pay_rate:.1f}%' if pay_rate is not None else ' · 未配置目标'}</div></div>
      <div class="dna-item"><div class="dna-num">02</div><div class="dna-text">发货看结构</div>
        <div class="dna-quote">发货 {wan(m['shipment'])} 万元 · {num(m['cases'])} 件 · {num(m['tonnage'], 2)} 吨</div></div>
      <div class="dna-item"><div class="dna-num">03</div><div class="dna-text">库存看风险</div>
        <div class="dna-quote">库存 {wan(m['inv_amount'])} 万元 · 低库存 {len(m['low_stock'])} 个 SKU</div></div>
    </div></section>''')

    # KPI
    h.append(f'''<section class="section"><div class="section-head">
      <span class="section-tag">01 · OVERVIEW</span><h2 class="section-title">本周数据快照</h2>
      <div class="section-sub">{s.month}/{s.day} — {e.month}/{e.day} · 对比 {m['prev_start'].month}/{m['prev_start'].day} — {m['prev_end'].month}/{m['prev_end'].day}</div>
    </div><div class="kpi-row">
      {kpi_html('本周回款', wan(m['payment']), '万元', f"上周 {wan(m['payment_prev'])} 万元" if m['counts']['pay_p'] else '上周无可比数据')}
      {kpi_html('目标完成率', f'{pay_rate:.1f}' if pay_rate is not None else '—', '%' if pay_rate is not None else '', f"目标 {wan(m['target_total'])} 万元" if m['target_total'] else '未配置目标', 'purple', pay_rate is not None and pay_rate < 60)}
      {kpi_html('本周发货额', wan(m['shipment']), '万元', f"上周 {wan(m['shipment_prev'])} 万元" if m['counts']['ship_p'] else '上周无可比数据', 'teal')}
      {kpi_html('发货件数 / 吨位', num(m['cases']), '件', f"{num(m['tonnage'], 2)} 吨 · {m['active_customers']} 个客户", 'gold')}
      {kpi_html('库存金额', wan(m['inv_amount']), '万元', f"{m['sku_count']} 个 SKU · {num(m['inv_qty'])} 件", 'purple')}
      {kpi_html('回款 / 发货比', f'{ratio:.1f}' if ratio is not None else '—', '%' if ratio is not None else '', '本周口径 · 非应收余额', '', ratio is not None and ratio < 80)}
    </div>
    <div class="kpi-row mini">
      {kpi_html('回款团队数', str(len(m['pay_by_team'])), '个', f"负责人 {len(m['pay_by_owner'])} 位")}
      {kpi_html('动销 SKU', str(m['active_skus']), '个', f"库存 SKU {m['sku_count']} 个", 'purple')}
      {kpi_html('低库存 SKU', str(len(m['low_stock'])), '个', '安全库存 / 发货量规则', '', bool(m['low_stock']))}
      {kpi_html('库存可售天数', f"{m['coverage']:.1f}" if m['coverage'] is not None else '—', '天' if m['coverage'] is not None else '', '按本周日均发货估算', 'teal')}
    </div></section>''')

    # Trend
    team_items = top_items(m["pay_by_team"], 6)
    h.append(f'''<section class="section"><div class="section-head">
      <span class="section-tag">02 · TREND</span><h2 class="section-title">回款节奏与发货结构</h2>
      <div class="section-sub">按日汇总 · 团队与产品维度拆解</div></div>
      <div class="chart-row"><div class="chart-card">
        <div class="chart-title">每日回款 vs 每日发货 · {s.month}/{s.day}—{e.month}/{e.day}</div>
        <div class="chart-sub">单位：万元 · 深红=回款，金棕=发货</div>
        {dual_bar_svg(m['days'])}
        <div class="chart-foot"><strong>节奏：</strong>发货峰值 {esc(max(m['days'], key=lambda x: x['ship'])['label'] if m['days'] else '—')}，
          回款峰值 {esc(max(m['days'], key=lambda x: x['pay'])['label'] if m['days'] else '—')}。</div>
      </div><div style="display:flex;flex-direction:column;gap:20px">
        <div class="chart-card"><div class="chart-title">回款按团队构成</div>
          <div class="chart-sub">本周 {wan(m['payment'])} 万元</div>
          <div style="display:flex;align-items:center;gap:18px;margin-top:6px">
            {donut_svg(team_items, str(len(m['pay_by_team'])), '回款团队', 130)}
            <div style="flex:1;display:flex;flex-direction:column;gap:8px">
              {''.join(f'<div style="display:flex;align-items:center;gap:8px"><span style="width:12px;height:12px;background:{COLORS[i % len(COLORS)]};border-radius:3px"></span><span style="font-size:13px;flex:1">{esc(k)}</span><b style="font-size:14px;color:var(--brand-red)">{pct(v, m["payment"])}</b></div>' for i, (k, v) in enumerate(team_items)) or '<span style="color:var(--muted);font-size:13px">无团队数据</span>'}
            </div></div></div>
        <div class="chart-card"><div class="chart-title">发货金额 TOP 产品</div>
          <div class="chart-sub">按发货表产品列汇总</div>
          <div style="display:flex;flex-direction:column;gap:6px;margin-top:8px">
            {bar_rows(m['top_products'], lambda v: wan(v) + '万')}
          </div></div>
      </div></div></section>''')

    # 亮点 / 预警
    h.append(f'''<section class="section"><div class="section-head">
      <span class="section-tag">03 · HIGHLIGHTS & ALERTS</span><h2 class="section-title">本周亮点 · 本周预警</h2>
      <div class="section-sub">全部由三张表按规则自动生成 · 每条附计算口径</div></div>
      <div class="dual">
        <div class="dual-col good"><div class="dual-head"><h3>本周亮点 {len(good)} 项</h3><div class="pct">{len(good)}<span class="pct-label"> 项</span></div></div>
          {''.join(f'<div class="dual-item"><div class="dual-item-title"><span class="num">{i + 1}</span>{esc(t)}</div><div class="dual-item-voice">{esc(d)}</div></div>' for i, (t, d) in enumerate(good)) or '<div class="dual-item"><div class="dual-item-voice">暂无可判定亮点（数据不足）</div></div>'}
        </div>
        <div class="dual-col bad"><div class="dual-head"><h3>本周预警 {len(bad)} 项</h3><div class="pct">{len(bad)}<span class="pct-label"> 项</span></div></div>
          {''.join(f'<div class="dual-item"><div class="dual-item-title"><span class="num">{i + 1}</span>{esc(t)}</div><div class="dual-item-voice">{esc(d)}</div></div>' for i, (t, d) in enumerate(bad)) or '<div class="dual-item"><div class="dual-item-voice">未触发预警规则</div></div>'}
        </div></div></section>''')

    # 客户卡片墙
    cards = []
    for i, (name, value) in enumerate(m["top_customers"][:8], 1):
        qty = m["qty_by_customer"].get(name, ZERO)
        owner = next((o for o, cs in m["owner_customer"].items() if name in cs), "—")
        cls = "pos" if i <= 3 else ("neu" if i <= 6 else "neg")
        cards.append(f'''<article class="ugc-card">
          <div class="ugc-card-img" style="background:linear-gradient(135deg,{COLORS[(i - 1) % len(COLORS)]},#7A1414);display:flex;flex-direction:column;align-items:center;justify-content:center;color:#fff">
            <div style="font-size:34px;font-weight:900">{i:02d}</div>
            <div style="font-size:13px;opacity:.85">客户发货 TOP {i}</div>
            <div class="ugc-card-img-overlay"><span class="ugc-sentiment {cls}">{'重点' if i <= 3 else '观察'}</span><span class="ugc-rank">{pct(value, m['shipment'])}</span></div>
          </div>
          <div class="ugc-card-body">
            <div class="ugc-author"><span class="ugc-avatar">{esc(name[:2])}</span><span class="ugc-name">{esc(name)}</span><span class="ugc-location">👤 {esc(owner)}</span></div>
            <div class="ugc-title">{esc(name)} · 本周发货</div>
            <div class="ugc-engagement"><span><span class="ic">¥</span><b>{wan(value)}</b> 万元</span><span><span class="ic">📦</span><b>{num(qty)}</b> 件</span></div>
            <div class="ugc-insight">占本周发货额 {pct(value, m['shipment'])}；按发货表客户列汇总。</div>
          </div></article>''')
    h.append(f'''<section class="section"><div class="section-head">
      <span class="section-tag">04 · CUSTOMER WALL</span><h2 class="section-title">重点客户发货墙</h2>
      <div class="section-sub">TOP 8 客户 · 金额来自发货表，不做推测</div></div>
      <div class="ugc-intro"><div class="ugc-intro-num">{m['active_customers']}</div>
        <div class="ugc-intro-text"><h3>本周有发货记录的客户数</h3>
          <p>卡片按本周发货金额排序，展示客户、负责人、发货金额与件数。未填写客户或负责人的行计入「未标」并在脚注说明。</p>
          <div class="ugc-intro-stats">
            <span class="ugc-intro-stat">TOP 1 <strong>{wan(m['top_customers'][0][1]) if m['top_customers'] else '—'}</strong> 万元</span>
            <span class="ugc-intro-stat">TOP 3 占比 <strong>{pct(sum(v for _, v in m['top_customers'][:3]), m['shipment'])}</strong></span>
            <span class="ugc-intro-stat">总发货 <strong>{wan(m['shipment'])}</strong> 万元</span>
          </div></div></div>
      <div class="ugc-wall">{''.join(cards) or '<div style="color:var(--muted)">发货表没有可识别的客户数据</div>'}</div>
    </section>''')

    # 深度分析
    team_rows = "".join(
        f'<tr><td>{esc(t)}</td><td style="text-align:right">{wan(v)}</td>'
        f'<td style="text-align:right">{pct(v, m["payment"])}</td>'
        f'<td style="text-align:right">{pct(v, m["targets"][t]) if m["targets"].get(t) else "—"}</td></tr>'
        for t, v in sorted(m["pay_by_team"].items(), key=lambda kv: kv[1], reverse=True))
    low_tags = "".join(f'<span class="tag md">{esc(x["name"])} · 缺 {num(max(ZERO, x["line"] - x["qty"]))} 件</span>' for x in m["low_stock"][:10])
    h.append(f'''<section class="section"><div class="section-head">
      <span class="section-tag deep">05 · DEEP ANALYSIS</span><h2 class="section-title">团队 · 产品 · 库存深度分析</h2>
      <div class="section-sub">数据窗口 {s.isoformat()} — {e.isoformat()}</div></div>
      <div class="deep-intro"><div class="deep-intro-icon">数</div>
        <div class="deep-intro-text"><h3>三表联动后的经营快照</h3>
          <p>本周回款 <strong>{wan(m['payment'])} 万元</strong>、发货 <strong>{wan(m['shipment'])} 万元</strong>、
          <strong>{num(m['cases'])} 件 / {num(m['tonnage'], 2)} 吨</strong>；库存 <strong>{m['sku_count']} 个 SKU</strong>、
          {wan(m['inv_amount'])} 万元。回款覆盖 {len(m['pay_by_team'])} 个团队、{len(m['pay_by_owner'])} 位负责人，
          发货覆盖 {m['active_customers']} 个客户、{m['active_skus']} 个动销 SKU。</p>
          <div class="deep-intro-stats">
            <span class="deep-intro-stat">回款 <strong>{wan(m['payment'])}</strong> 万</span>
            <span class="deep-intro-stat">发货 <strong>{wan(m['shipment'])}</strong> 万</span>
            <span class="deep-intro-stat">件数 <strong>{num(m['cases'])}</strong></span>
            <span class="deep-intro-stat">吨位 <strong>{num(m['tonnage'], 2)}</strong></span>
            <span class="deep-intro-stat">低库存 <strong>{len(m['low_stock'])}</strong></span>
          </div></div></div>
      <div class="deep-row3">
        <div class="deep-card"><h4>团队回款贡献<span class="count">{len(m['pay_by_team'])} 个团队</span></h4>
          <div class="donut-wrap">{donut_svg(top_items(m['pay_by_team'], 6), str(len(m['pay_by_team'])), '团队', 100)}
            <div class="donut-legend">{''.join(f'<div class="donut-legend-item"><span class="dot" style="background:{COLORS[i % len(COLORS)]}"></span><span class="nm">{esc(k)}</span><span class="v">{pct(v, m["payment"])}</span></div>' for i, (k, v) in enumerate(top_items(m['pay_by_team'], 6)))}</div></div>
          <div class="chart-foot">按回款表团队列汇总，目标完成率见下表。</div></div>
        <div class="deep-card"><h4>发货产品 TOP 8<span class="count">按金额</span></h4>
          <div style="display:flex;flex-direction:column;gap:6px;margin-top:8px">{bar_rows(m['top_products'], lambda v: wan(v) + '万', 8)}</div>
          <div class="chart-foot">金额优先取发货表金额列，缺失时用件数 × 单价计算。</div></div>
        <div class="deep-card"><h4>库存健康度<span class="count">{m['sku_count']} SKU</span></h4>
          <div class="tag-cloud">{low_tags or '<span class="tag lg">未触发低库存</span>'}</div>
          <div class="chart-foot">低库存规则：低于安全库存，或不足本周发货量的 50%。可售天数按本周日均发货估算。</div></div>
      </div>
      <div class="profile-grid">
        <div class="profile-card"><div class="profile-bignum">{len(m['teams'])}</div><div class="profile-sub">涉及团队</div></div>
        <div class="profile-card"><div class="profile-bignum">{len(m['owners'])}</div><div class="profile-sub">涉及负责人</div></div>
        <div class="profile-card"><div class="profile-bignum">{m['active_customers']}</div><div class="profile-sub">发货客户</div></div>
        <div class="profile-card"><div class="profile-bignum">{m['sku_count']}</div><div class="profile-sub">库存 SKU</div></div>
      </div>
      <div class="deep-card"><h4>团队回款明细<span class="count">目标来自台账 / 回款表</span></h4>
        <table class="attr-table"><thead><tr><th>团队</th><th style="text-align:right">实际回款(万元)</th><th style="text-align:right">占比</th><th style="text-align:right">完成率</th></tr></thead>
        <tbody>{team_rows or '<tr><td colspan="4">无团队数据</td></tr>'}</tbody></table>
      </div>
    </section>''')

    # 行动建议
    h.append(f'''<section class="section"><div class="section-head">
      <span class="section-tag">06 · ACTIONS</span><h2 class="section-title">下周行动建议</h2>
      <div class="section-sub">由本周三表计算结果自动生成 · 可直接写进周报</div></div>
      <div class="imp-grid">
        {''.join(f'<div class="imp-card"><div class="imp-num">{i + 1:02d}</div><div class="imp-title">{esc(t)}</div><div class="imp-desc">{d}</div><div class="imp-tag">{esc(tag)}</div></div>' for i, (t, d, tag) in enumerate(actions))}
      </div></section>''')

    metas = m["metas"]
    foot = [
        f"<strong>数据源 A · 每日回款：</strong>{esc(metas['payment']['path'])}（{esc(metas['payment']['source'])}，本周 {m['counts']['pay_w']} 条 / 上周 {m['counts']['pay_p']} 条）",
        f"<strong>数据源 B · 每日发货：</strong>{esc(metas['shipment']['path'])}（{esc(metas['shipment']['source'])}，本周 {m['counts']['ship_w']} 条 / 上周 {m['counts']['ship_p']} 条）",
        f"<strong>数据源 C · 库存：</strong>{esc(metas['inventory']['path'])}（{esc(metas['inventory']['source'])}，{m['counts']['inv']} 个 SKU，按快照处理）",
        f"<strong>统计口径：</strong>周一至周日（{s.isoformat()} — {e.isoformat()}）；对比周 {m['prev_start'].isoformat()} — {m['prev_end'].isoformat()}；金额统一换算为元计算、看板按万元展示。",
        f"<strong>表头识别：</strong>回款识别 {len(metas['payment']['recognized'])} 列、发货识别 {len(metas['shipment']['recognized'])} 列、库存识别 {len(metas['inventory']['recognized'])} 列；未识别表头不参与计算。" +
        (f"（回款未识别：{esc('、'.join(metas['payment']['unrecognized'][:6]))}）" if metas["payment"]["unrecognized"] else ""),
    ]
    if not m["target_total"]:
        foot.append("<strong>数据缺口：</strong>回款目标未识别，完成率显示为「—」，未做估算。")
    if not m["counts"]["pay_p"] or not m["counts"]["ship_p"]:
        foot.append("<strong>数据缺口：</strong>上周数据不足，环比仅在实际存在时展示。")
    if m["ledger_targets_source"]:
        foot.append(f"<strong>目标来源：</strong>本机回款台账 {esc(m['ledger_targets_source'])}（只读，未修改源文件）。")
    if any(not r.get("customer") for r in []):
        pass
    foot.append("<strong>数据处理：</strong>脚本只读三张源表，不修改 Excel / 台账；金额、件数、吨位、完成率全部由脚本计算。")
    foot.append("<strong>视觉系统：</strong>沿用竞品口碑调研看板的红 / 米白视觉体系，单页自包含，无外部资源。")
    foot.append(f"<strong>生成时间：</strong>{esc(gen_time)} · 调味品销售内勤 / weekly-dashboard")
    h.append('<div class="footnote"><div class="footnote-title">DATA &amp; METHODOLOGY</div><ul>' +
             "".join(f"<li>{x}</li>" for x in foot) + "</ul></div>")
    h.append(f'<div class="footer-bar">{esc(company or "销售内勤")} · {iso_year}-W{iso_week:02d} 周报 · 数据窗口 {s.isoformat()} — {e.isoformat()} · <span class="pp">Made by WorkBuddy</span></div>')
    h.append("</div></body></html>")
    return "\n".join(h)


# ---------------------------------------------------------------- Demo 数据
def cmd_demo(args):
    out = Path(os.path.expanduser(args.out)).resolve()
    out.mkdir(parents=True, exist_ok=True)
    rnd = random.Random(20261130)
    teams = [("一组", "张三", 35.0), ("二组", "李四", 40.0), ("三组", "王五", 30.0)]
    customers = ["示例商贸A", "示例商贸B", "示例商贸C", "示例商贸D", "示例商贸E", "示例商贸F", "示例商贸G"]
    products = [
        ("A001", "红腐乳10kg", "10kg/桶", 85.0, 10.4), ("A002", "红腐乳800g", "800g×10瓶", 72.0, 8.6),
        ("A003", "黄豆酱油1.75L", "1.75L×6桶", 57.6, 11.2), ("A004", "老抽酱油", "2.5L×6桶", 63.0, 16.0),
        ("A005", "白腐乳", "10kg/桶", 82.0, 10.4), ("A006", "香辣腐乳", "340g×15瓶", 58.0, 5.8),
        ("A007", "料酒", "1.75L×6桶", 45.0, 11.5), ("A008", "豆瓣酱", "10kg/桶", 78.0, 10.6),
        ("A009", "蒜蓉辣酱", "340g×15瓶", 52.0, 5.9), ("A010", "米醋", "2.5L×6桶", 48.0, 16.2),
    ]
    # 回款台账（Markdown 宽表）
    days = [(date(2026, 11, 23) + timedelta(days=i)) for i in range(7)]
    head = "| 团队 | 负责人 | 目标(万元) | 实际回款 | 完成率 | " + " | ".join(f"{d.month:02d}/{d.day:02d}" for d in days) + " |"
    sep = "| --- | --- | --- | --- | --- | " + " | ".join(["---"] * 7) + " |"
    lines = ["## 2026年11月（数据窗口：11/23—11/29）", "", head, sep]
    for team, owner, target in teams:
        vals = []
        for d in days:
            v = round(rnd.uniform(0.4, 3.2), 2) if rnd.random() > 0.15 else 0
            vals.append(str(v) if v else "")
        total = sum(float(v) for v in vals if v)
        lines.append(f"| {team} | {owner} | {target} | {total:.2f} | {total / target * 100:.1f}% | " + " | ".join(vals) + " |")
    pay_path = out / "每日回款表.md"
    pay_path.write_text("\n".join(lines) + "\n", encoding="utf-8")

    # 发货表 CSV
    ship_path = out / "每日发货表.csv"
    with ship_path.open("w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["日期", "团队", "负责人", "客户名称", "产品编码", "产品名称", "规格", "件数", "含税单价", "金额", "吨位"])
        for d in days:
            for _ in range(3 + rnd.randint(0, 3)):
                team, owner, _ = teams[rnd.randrange(len(teams))]
                code, name, spec, price, weight = products[rnd.randrange(len(products))]
                qty = rnd.choice([20, 30, 50, 80, 100, 150])
                bonus = int(qty * 0.1)
                tons = round((qty + bonus) * weight / 1000, 2)
                w.writerow([d.isoformat(), team, owner, rnd.choice(customers), code, name, spec,
                            qty, price, round(qty * price, 2), tons])

    # 库存表 CSV（含一个低库存、一个积压）
    inv_path = out / "库存表.csv"
    with inv_path.open("w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["盘点日期", "产品编码", "产品名称", "规格", "库存数量", "成本单价", "库存金额", "安全库存"])
        for code, name, spec, price, weight in products:
            qty = rnd.choice([120, 260, 400, 650, 900, 1300])
            if code == "A005":
                qty = 60      # 低于安全库存
            if code == "A009":
                qty = 1800    # 积压示例
            w.writerow(["2026-11-29", code, name, spec, qty, round(price * 0.85, 2),
                        round(qty * price * 0.85, 2), 150])

    print(f"模拟数据已生成（全部为虚构示例，不含任何公司数据）：")
    for p in (pay_path, ship_path, inv_path):
        print(f"  {p}")
    print("\n试跑命令：")
    print(f'  python3 weekly_dashboard.py generate --payment "{pay_path}" --shipment "{ship_path}" '
          f'--inventory "{inv_path}" --week 2026-W48 --output "{out / "周看板_模拟演示.html"}"')


# ---------------------------------------------------------------- CLI
def cmd_check(args, cfg):
    paths = {
        "payment": args.payment or cfg.get("payment_xlsx") or cfg.get("ledger"),
        "shipment": args.shipment or cfg.get("shipment_xlsx"),
        "inventory": args.inventory or cfg.get("inventory_xlsx"),
    }
    for kind, path in paths.items():
        if not path:
            print(f"[{kind}] 未提供路径，也没有本机配置项")
            continue
        _, meta = canonical(path, kind)
        print(f"[{kind}] {meta['path']}")
        print(f"  来源：{meta['source']} · 数据行 {meta['rows']}")
        print(f"  已识别：{'、'.join(meta['recognized']) or '无'}")
        print(f"  未识别：{'、'.join(meta['unrecognized']) or '无'}")


def cmd_generate(args, cfg):
    paths = {
        "payment": args.payment or cfg.get("payment_xlsx") or cfg.get("ledger"),
        "shipment": args.shipment or cfg.get("shipment_xlsx"),
        "inventory": args.inventory or cfg.get("inventory_xlsx"),
    }
    missing = [k for k, v in paths.items() if not v]
    if missing:
        die("缺少输入表：" + "、".join(missing) + "。请用命令行参数指定，或先用 backoffice_calc.py config 配置路径。")
    payments, m_pay = canonical(paths["payment"], "payment")
    shipments, m_ship = canonical(paths["shipment"], "shipment")
    inventory, m_inv = canonical(paths["inventory"], "inventory")
    for name, rows, meta in (("回款", payments, m_pay), ("发货", shipments, m_ship), ("库存", inventory, m_inv)):
        if not rows:
            die(f"{name}表没有可计算的数据行。识别到的列：{meta['recognized']}")
    if not any(r.get("amount") for r in payments):
        die("回款表没有识别到金额列，无法计算回款。")
    if not any(r.get("amount") for r in shipments):
        die("发货表没有识别到金额或单价+件数，无法计算发货额。")
    start, end, ps, pe = resolve_week(args, payments, shipments)
    metas = {"payment": m_pay, "shipment": m_ship, "inventory": m_inv}
    m = compute(payments, shipments, inventory, start, end, ps, pe, cfg, metas)
    good, bad = build_insights(m)
    actions = build_actions(m, good, bad)
    company = args.company or cfg.get("company") or ""
    gen_time = datetime.now().strftime("%Y-%m-%d %H:%M")
    out_html = render_html(m, company, good, bad, actions, gen_time)
    out = Path(os.path.expanduser(args.output)).resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(out_html, encoding="utf-8")
    result = {
        "output": str(out), "week": f"{start.isoformat()} ~ {end.isoformat()}",
        "payment_wan": str(wan(m["payment"])), "shipment_wan": str(wan(m["shipment"])),
        "cases": str(num(m["cases"])), "tonnage": str(num(m["tonnage"], 2)),
        "completion": (f"{f(m['payment']) / f(m['target_total']) * 100:.1f}%" if m["target_total"] else None),
        "low_stock_skus": len(m["low_stock"]), "customers": m["active_customers"],
        "highlights": len(good), "alerts": len(bad),
    }
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print(f"周看板已生成：{out}")
        print(f"周次：{result['week']} · 回款 {result['payment_wan']} 万元 · 发货 {result['shipment_wan']} 万元")
        print(f"件数 {result['cases']} · 吨位 {result['tonnage']} · 完成率 {result['completion'] or '—'} · 低库存 SKU {result['low_stock_skus']}")
    return result


def main():
    parser = argparse.ArgumentParser(description="调味品销售内勤 · 周看板生成")
    sub = parser.add_subparsers(dest="cmd", required=True)
    p_demo = sub.add_parser("demo", help="生成模拟示例三表")
    p_demo.add_argument("--out", default="./weekly-dashboard-demo", help="示例输出目录")
    p_demo.set_defaults(func=lambda a, c: cmd_demo(a))

    p_check = sub.add_parser("check", help="检查表头识别")
    p_gen = sub.add_parser("generate", help="生成周看板")
    for p in (p_check, p_gen):
        p.add_argument("--payment", help="每日回款表（CSV/XLSX/回款台账 Markdown）")
        p.add_argument("--shipment", help="每日发货表（CSV/XLSX）")
        p.add_argument("--inventory", help="库存表（CSV/XLSX）")
        p.add_argument("--company", help="公司抬头，未填则从本机配置读取")
    p_gen.add_argument("--week", help="指定周次，如 2026-W48")
    p_gen.add_argument("--start", help="自定义周开始日 YYYY-MM-DD")
    p_gen.add_argument("--end", help="自定义周结束日 YYYY-MM-DD")
    p_gen.add_argument("--output", default="./销售周看板.html", help="输出 HTML 路径")
    p_gen.add_argument("--json", action="store_true", help="以 JSON 输出摘要")
    p_check.set_defaults(func=cmd_check)
    p_gen.set_defaults(func=cmd_generate)

    args = parser.parse_args()
    cfg = load_local_config()
    try:
        args.func(args, cfg)
    except SheetError as exc:
        print(f"错误：{exc}", file=sys.stderr)
        sys.exit(2)


if __name__ == "__main__":
    main()

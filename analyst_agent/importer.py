# -*- coding: utf-8 -*-
"""数据导入 / 校验（包内模块版，app.py 启动时扫描「我的表格」文件夹自动导入用）。

命令行用法见 tools/import_data.py。自动导入见文件末尾 import_inbox()。
"""
import argparse
import csv
import json
import os
import re
import shutil
import sys
import threading
import time

from .semantic import ROOT, DATA_DIR

INBOX_DIR = os.path.join(ROOT, "我的表格")

ORDERS_COLS = ["order_id", "order_date", "month", "quarter", "customer", "customer_type", "product_category",
               "salesperson", "region", "qty", "unit_price", "revenue", "material_cost", "outsourcing_cost",
               "labor_cost", "overhead_cost", "gross_profit", "on_time", "payment_status"]
EXP_COLS = ["month", "admin_expense", "selling_expense", "rd_expense", "finance_expense", "total_expense"]
BUD_COLS = ["month", "revenue_target"]
PAY_ENUM = {"已回款", "部分回款", "未回款"}
YES = {"1", "是", "true", "y", "yes", "t"}
NO = {"0", "否", "false", "n", "no", "f"}
MONTH_RE = re.compile(r"^\d{4}-(0[1-9]|1[0-2])$")

# 常见中文列名 → 标准英文列名（用户直接用中文表头也能导入）
_ALIAS_COMMON = {
    "月份": "month", "月": "month", "会计月份": "month",
}
_ALIASES = {
    "orders": {
        "订单号": "order_id", "订单编号": "order_id", "单号": "order_id", "订单id": "order_id",
        "订单日期": "order_date", "下单日期": "order_date", "日期": "order_date",
        "季度": "quarter",
        "客户": "customer", "客户名称": "customer", "客户名": "customer",
        "客户类型": "customer_type", "新老客户": "customer_type",
        "产品类别": "product_category", "产品分类": "product_category", "品类": "product_category",
        "产品线": "product_category", "产品": "product_category",
        "销售员": "salesperson", "业务员": "salesperson", "销售人员": "salesperson",
        "区域": "region", "地区": "region", "大区": "region",
        "数量": "qty", "出货数量": "qty", "销量": "qty",
        "单价": "unit_price", "不含税单价": "unit_price",
        "营收": "revenue", "销售额": "revenue", "收入": "revenue", "不含税收入": "revenue", "营业额": "revenue",
        "材料成本": "material_cost", "材料费": "material_cost",
        "外协成本": "outsourcing_cost", "外协费": "outsourcing_cost",
        "人工成本": "labor_cost", "人工费": "labor_cost",
        "制造费用": "overhead_cost",
        "毛利": "gross_profit", "毛利额": "gross_profit",
        "是否按期交付": "on_time", "是否按期": "on_time", "按期交付": "on_time", "按期": "on_time",
        "回款状态": "payment_status", "回款情况": "payment_status",
        **_ALIAS_COMMON,
    },
    "expenses": {
        "管理费用": "admin_expense", "销售费用": "selling_expense",
        "研发费用": "rd_expense", "财务费用": "finance_expense",
        "合计": "total_expense", "总费用": "total_expense", "期间费用": "total_expense", "费用合计": "total_expense",
        **_ALIAS_COMMON,
    },
    "budget": {
        "营收目标": "revenue_target", "目标": "revenue_target", "收入目标": "revenue_target",
        "目标营收": "revenue_target", "月目标": "revenue_target",
        **_ALIAS_COMMON,
    },
}


_TABLE_COLS = {
    "orders": set(ORDERS_COLS),
    "expenses": set(EXP_COLS),
    "budget": set(BUD_COLS),
}


def _fuzzy_canon(k, table):
    """表头模糊识别：别名表没命中时，按关键词猜标准列名（保守规则，猜不准就返回 None）。"""
    s = str(k).strip().lower().replace(" ", "").replace("_", "")
    if not s:
        return None
    if table == "orders":
        if "单号" in s or "订单号" in s or "订单编号" in s or s == "orderid" or s == "订单id" or s == "id":
            return "order_id"
        if "日期" in s or "date" in s:
            return "order_date"
        if s in ("月", "月份", "会计月份", "月分"):
            return "month"
        if "季" in s or "quarter" in s:
            return "quarter"
        if "客户" in s and "类型" in s:
            return "customer_type"
        if "客户" in s or "customer" in s or s == "往来单位":
            return "customer"
        if "产品" in s or "品类" in s or "category" in s or s == "品名":
            return "product_category"
        if "营收" in s or "收入" in s or "销售额" in s or "营业额" in s or "revenue" in s:
            return "revenue"
        if "毛利" in s or "gross" in s:
            return "gross_profit"
        if "材料" in s or "material" in s:
            return "material_cost"
        if "外协" in s or "外包" in s or "外发" in s:
            return "outsourcing_cost"
        if "人工" in s or "labor" in s or "工资" in s:
            return "labor_cost"
        if "制造费用" in s or "制造" in s or "间接" in s or "制费" in s or "overhead" in s:
            return "overhead_cost"
        if "单价" in s or "price" in s:
            return "unit_price"
        if "数量" in s or "qty" in s or s == "件数":
            return "qty"
        if "按期" in s or "准时" in s or "及时" in s or "交付" in s or "ontime" in s:
            return "on_time"
        if "回款" in s or "收款" in s or "payment" in s:
            return "payment_status"
        if "销售员" in s or "业务员" in s or "销售人" in s or s == "销售" or "salesperson" in s:
            return "salesperson"
        if "区域" in s or "地区" in s or "大区" in s or "region" in s:
            return "region"
    elif table == "expenses":
        if "管理" in s:
            return "admin_expense"
        if "销售" in s or "营销" in s:
            return "selling_expense"
        if "研发" in s:
            return "rd_expense"
        if "财务" in s:
            return "finance_expense"
        if "合计" in s or "总费用" in s or "总额" in s or s == "总":
            return "total_expense"
        if "月" in s:
            return "month"
    elif table == "budget":
        if "目标" in s or "预算" in s or "target" in s:
            return "revenue_target"
        if "月" in s:
            return "month"
    return None


def normalize_headers(rows, table):
    """把中文/别名/近似表头统一成标准列名；标准列名保持不变，认不出的列名原样保留。"""
    amap = _ALIASES.get(table, {})
    valid = _TABLE_COLS.get(table, set())
    out = []
    for r in rows:
        nr = {}
        for k, v in r.items():
            kk = str(k).strip()
            canon = amap.get(kk, amap.get(kk.lower(), kk.replace(" ", "").replace("_", "").lower()))
            if canon not in amap and canon not in valid:
                # 先按"去空格/下划线小写"直接对标准列名（如 Order_ID → order_id）
                low = kk.lower().replace(" ", "").replace("-", "")
                low = low.replace("_", "")
                hit = next((c for c in valid if c.replace("_", "") == low), None)
                if hit:
                    canon = hit
                else:
                    fz = _fuzzy_canon(kk, table)
                    if fz:
                        canon = fz
            if canon in nr and nr[canon] not in ("", None):
                continue  # 同名列冲突时保留第一个非空
            nr[canon] = v
        out.append(nr)
    return out


# ---------------- 读取 ----------------
def _clean_row(r):
    out = {}
    for k, v in r.items():
        if k is None:
            continue
        key = str(k).strip().lstrip("\ufeff")
        if isinstance(v, str):
            v = v.strip()
        out[key] = "" if v is None else v
    return out


def read_table(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        for enc in ("utf-8-sig", "gbk", "utf-8"):
            try:
                with open(path, encoding=enc, newline="") as f:
                    return [_clean_row(r) for r in csv.DictReader(f) if any(str(v).strip() for v in r.values() if v is not None)]
            except UnicodeDecodeError:
                continue
        raise ValueError(f"CSV 编码无法识别（请另存为 CSV UTF-8）：{path}")
    if ext == ".xls":
        try:
            import xlrd
        except ImportError:
            raise ValueError(f"读取 {os.path.basename(path)} 需要 xlrd：pip install xlrd（或把表另存为 .xlsx / CSV）")
        bk = xlrd.open_workbook(path)
        if bk.nsheets < 1:
            return []
        sh = bk.sheet_by_index(0)
        rows = []
        for r in range(sh.nrows):
            vals = []
            for c in range(sh.ncols):
                cell = sh.cell(r, c)
                v = cell.value
                if cell.ctype == xlrd.XL_CELL_DATE:
                    try:
                        dt = xlrd.xldate_as_datetime(v, bk.datemode)
                        v = dt.strftime("%Y-%m") if (dt.day == 1 and dt.hour == 0) else dt.strftime("%Y-%m-%d")
                    except Exception:
                        pass
                elif cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                    v = ""
                elif isinstance(v, float) and v == int(v) and abs(v) < 1e15:
                    v = int(v)
                vals.append(v)
            rows.append(vals)
        if not rows:
            return []
        header = [str(h).strip() if h is not None else "" for h in rows[0]]
        out = []
        for r in rows[1:]:
            if r is None or all(v is None or str(v).strip() == "" for v in r):
                continue
            out.append(_clean_row({header[i]: (r[i] if i < len(r) else "") for i in range(len(header)) if header[i]}))
        return out
    if ext in (".xlsx", ".xlsm"):
        try:
            from openpyxl import load_workbook
        except ImportError:
            raise ValueError(f"读取 {os.path.basename(path)} 需要 openpyxl：pip install openpyxl（或把表另存为 CSV）")
        wb = load_workbook(path, read_only=True, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        wb.close()
        if not rows:
            return []
        header = [str(h).strip() if h is not None else "" for h in rows[0]]
        out = []
        for r in rows[1:]:
            if r is None or all(v is None or str(v).strip() == "" for v in r):
                continue
            out.append(_clean_row({header[i]: (r[i] if i < len(r) else "") for i in range(len(header)) if header[i]}))
        return out
    raise ValueError(f"不支持的格式：{path}")


def find_file(src, keywords, exact_stem):
    exts = (".csv", ".xlsx", ".xlsm", ".xls")
    files = [f for f in os.listdir(src) if os.path.splitext(f)[1].lower() in exts]
    for ext in (".csv", ".xlsx", ".xlsm", ".xls"):
        for f in files:
            stem = os.path.splitext(f)[0].lower()
            if os.path.splitext(f)[1].lower() == ext and (stem == exact_stem or any(k in stem for k in keywords)):
                return os.path.join(src, f)
    return None


# ---------------- 解析小工具 ----------------
def norm_month(v, order_date=""):
    s = str(v or "").strip()
    if not s and order_date:
        s = str(order_date).strip()[:10]
    if not s:
        return ""
    s = s.replace("/", "-").replace(".", "-").replace("年", "-").replace("月", "")
    parts = [p for p in s.split("-") if p != ""]
    if len(parts) < 2:
        return ""
    try:
        y, m = int(parts[0]), int(parts[1])
    except ValueError:
        return ""
    if not (1990 <= y <= 2100 and 1 <= m <= 12):
        return ""
    return f"{y:04d}-{m:02d}"


def quarter_of(month):
    y, m = month.split("-")
    return f"{y}Q{(int(m) - 1) // 3 + 1}"


def num(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("¥", "").replace("￥", "").replace("元", "")
    if s == "":
        return None
    try:
        return float(s)
    except ValueError:
        return None


def parse_bool(v):
    s = str(v).strip().lower()
    if s in YES:
        return 1, None
    if s in NO:
        return 0, None
    return None, f"on_time 只能是 1/0/是/否，收到「{v}」"


def fmt_num(x):
    return f"{x:,.2f}"


# ---------------- 三张表的校验 ----------------
def check_orders(rows):
    errors, warnings, out = [], [], []
    seen = set()
    for i, r in enumerate(rows, start=2):  # 第 1 行是表头
        line = i
        oid = str(r.get("order_id", "")).strip()
        if not oid:
            errors.append(f"订单第 {line} 行：order_id 为空")
        elif oid in seen:
            errors.append(f"订单第 {line} 行：order_id 重复「{oid}」")
        seen.add(oid)

        month = norm_month(r.get("month", ""), r.get("order_date", ""))
        if not month:
            errors.append(f"订单第 {line} 行：month 缺失或格式不对（要 YYYY-MM，或给 order_date）")

        qty = num(r.get("qty"))
        price = num(r.get("unit_price"))
        if qty is None or qty <= 0:
            errors.append(f"订单第 {line} 行：qty 为空或 ≤0（{r.get('qty')!r}）")
        if price is None or price < 0:
            errors.append(f"订单第 {line} 行：unit_price 为空或 <0（{r.get('unit_price')!r}）")

        rev = num(r.get("revenue"))
        if rev is None and qty is not None and price is not None:
            rev = round(qty * price, 2)
            warnings.append(f"订单第 {line} 行：revenue 为空，已按 qty×unit_price 补算 = {rev}")
        if rev is None:
            errors.append(f"订单第 {line} 行：revenue 为空且无法补算")

        costs = {}
        for c in ("material_cost", "outsourcing_cost", "labor_cost", "overhead_cost"):
            val = num(r.get(c))
            if val is None:
                errors.append(f"订单第 {line} 行：{c} 为空或不是数字（{r.get(c)!r}）")
                val = 0.0
            if val < 0:
                errors.append(f"订单第 {line} 行：{c} 不能为负（{val}）")
            costs[c] = round(val, 2)

        gp = num(r.get("gross_profit"))
        if gp is None and rev is not None:
            gp = round(rev - sum(costs.values()), 2)
            warnings.append(f"订单第 {line} 行：gross_profit 为空，已按 revenue−四项成本 补算 = {gp}")

        ot, err = parse_bool(r.get("on_time"))
        if err:
            errors.append(f"订单第 {line} 行：{err}")

        pay = str(r.get("payment_status", "")).strip()
        if pay not in PAY_ENUM:
            errors.append(f"订单第 {line} 行：payment_status 只能是 已回款/部分回款/未回款，收到「{pay}」")

        for key in ("customer", "customer_type", "product_category", "salesperson", "region"):
            if not str(r.get(key, "")).strip():
                warnings.append(f"订单第 {line} 行：{key} 为空")

        if month and rev is not None and not any(ch in str(r.get("month", "")) for ch in ("-", "/", ".")) and str(r.get("month", "")).strip():
            pass
        out.append({
            "order_id": oid, "order_date": str(r.get("order_date", "")).strip(), "month": month,
            "quarter": quarter_of(month) if month else "",
            "customer": str(r.get("customer", "")).strip(), "customer_type": str(r.get("customer_type", "")).strip(),
            "product_category": str(r.get("product_category", "")).strip(),
            "salesperson": str(r.get("salesperson", "")).strip(), "region": str(r.get("region", "")).strip(),
            "qty": int(qty) if qty is not None else 0, "unit_price": price if price is not None else 0.0,
            "revenue": round(rev, 2) if rev is not None else 0.0,
            "material_cost": costs["material_cost"], "outsourcing_cost": costs["outsourcing_cost"],
            "labor_cost": costs["labor_cost"], "overhead_cost": costs["overhead_cost"],
            "gross_profit": round(gp, 2) if gp is not None else 0.0,
            "on_time": ot if ot is not None else 0, "payment_status": pay,
        })
    return out, errors, warnings


def check_expenses(rows):
    errors, warnings, out, seen = [], [], [], set()
    for i, r in enumerate(rows, start=2):
        line = i
        month = norm_month(r.get("month", ""))
        if not month:
            errors.append(f"费用第 {line} 行：month 缺失或格式不对")
            continue
        if month in seen:
            errors.append(f"费用第 {line} 行：月份重复「{month}」")
        seen.add(month)
        vals = {}
        for c in ("admin_expense", "selling_expense", "rd_expense", "finance_expense"):
            v = num(r.get(c))
            if v is None:
                errors.append(f"费用第 {line} 行：{c} 为空或不是数字（{r.get(c)!r}）")
                v = 0.0
            vals[c] = round(v, 2)
        total = num(r.get("total_expense"))
        calc = round(sum(vals.values()), 2)
        if total is None:
            total = calc
            warnings.append(f"费用第 {line} 行：total_expense 为空，已按四项之和补算 = {calc}")
        elif abs(total - calc) > 0.01:
            warnings.append(f"费用第 {line} 行：total_expense({total}) ≠ 四项之和({calc})，以四项之和为准")
        out.append({"month": month, **vals, "total_expense": calc})
    return out, errors, warnings


def check_budget(rows):
    errors, warnings, out, seen = [], [], [], set()
    for i, r in enumerate(rows, start=2):
        line = i
        month = norm_month(r.get("month", ""))
        if not month:
            errors.append(f"目标第 {line} 行：month 缺失或格式不对")
            continue
        if month in seen:
            errors.append(f"目标第 {line} 行：月份重复「{month}」")
        seen.add(month)
        tgt = num(r.get("revenue_target"))
        if tgt is None or tgt <= 0:
            errors.append(f"目标第 {line} 行：revenue_target 为空或 ≤0（{r.get('revenue_target')!r}）")
            tgt = 0.0
        out.append({"month": month, "revenue_target": round(tgt, 2)})
    return out, errors, warnings


# ---------------- 导入 ----------------
def backup_data():
    ts = time.strftime("%Y%m%d_%H%M%S")
    bdir = os.path.join(DATA_DIR, "backup_" + ts)
    os.makedirs(bdir, exist_ok=True)
    copied = []
    for name in ("orders.csv", "expenses.csv", "budget.csv", "meta.json"):
        p = os.path.join(DATA_DIR, name)
        if os.path.exists(p):
            shutil.copy2(p, os.path.join(bdir, name))
            copied.append(name)
    return bdir, copied


def write_csv(path, cols, rows):
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=cols)
        w.writeheader()
        for r in rows:
            w.writerow({c: r.get(c, "") for c in cols})


def write_report(path, src, mode, summary, errors, warnings, extra):
    lines = [
        "# 数据导入校验报告",
        "",
        f"- 时间：{time.strftime('%Y-%m-%d %H:%M:%S')}",
        f"- 数据来源：`{src}`",
        f"- 模式：{'仅校验（未改动数据）' if mode == 'check' else ('自动导入（我的表格）' if mode == 'auto' else '校验并导入')}",
        f"- 结论：{'❌ 有错误，未导入' if errors else '✅ 校验通过'}",
        "",
        "## 数据概览",
        "",
    ]
    for k, v in summary.items():
        lines.append(f"- {k}：{v}")
    if extra:
        lines += ["", "## 导入结果", ""] + [f"- {x}" for x in extra]
    lines += ["", f"## 错误（{len(errors)}）", ""]
    lines += [f"- {e}" for e in errors[:200]] + (["- …（其余略）"] if len(errors) > 200 else []) or ["- 无"]
    lines += ["", f"## 提醒（{len(warnings)}）", ""]
    lines += [f"- {w}" for w in warnings[:60]] + (["- …（其余略）"] if len(warnings) > 60 else []) or ["- 无"]
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def summarize(orders, expenses, budget):
    if not orders:
        return {}
    months = sorted({r["month"] for r in orders})
    rev = sum(r["revenue"] for r in orders)
    gp = sum(r["gross_profit"] for r in orders)
    exp_total = sum(v["total_expense"] for v in expenses)
    s = {
        "订单行数": f"{len(orders):,}",
        "覆盖月份": f"{months[0]} ~ {months[-1]}（{len(months)} 个月）",
        "客户数": f"{len({r['customer'] for r in orders})}",
        "产品类别数": f"{len({r['product_category'] for r in orders})}",
        "销售员数": f"{len({r['salesperson'] for r in orders})}",
        "区域数": f"{len({r['region'] for r in orders})}",
        "营收合计": fmt_num(rev),
        "毛利率": f"{(gp / rev * 100 if rev else 0):.2f}%",
    }
    if expenses:
        s["期间费用合计"] = fmt_num(exp_total)
        s["净利率"] = f"{((gp - exp_total) / rev * 100 if rev else 0):.2f}%（粗算：按全部月份费用）"
    if budget:
        tgt = sum(v["revenue_target"] for v in budget)
        s["营收目标合计"] = fmt_num(tgt)
        s["目标达成率（全局粗算）"] = f"{(rev / tgt * 100 if tgt else 0):.2f}%"
    return s


def main():
    ap = argparse.ArgumentParser(description="校验并导入经营数据（订单/费用/目标）")
    ap.add_argument("--src", required=True, help="数据所在文件夹")
    ap.add_argument("--check", action="store_true", help="只校验，不修改 data/ 下的数据")
    args = ap.parse_args()
    src = os.path.abspath(args.src)
    if not os.path.isdir(src):
        print(f"[错误] 找不到目录：{src}")
        sys.exit(2)

    f_orders = find_file(src, ["order", "订单", "销售明细"], "orders")
    f_exp = find_file(src, ["expense", "费用"], "expenses")
    f_bud = find_file(src, ["budget", "目标"], "budget")
    print(f"识别到：\n  订单 → {f_orders or '未找到'}\n  费用 → {f_exp or '未找到'}\n  目标 → {f_bud or '未找到'}")

    errors, warnings = [], []
    orders, expenses, budget = [], [], []
    if not f_orders:
        errors.append("没有找到订单明细（文件名需含 order/订单，.csv 或 .xlsx）")
    else:
        orders, e, w = check_orders(normalize_headers(read_table(f_orders), "orders"))
        errors += e
        warnings += w
    if not f_exp:
        errors.append("没有找到月度费用（文件名需含 expense/费用）")
    else:
        expenses, e, w = check_expenses(normalize_headers(read_table(f_exp), "expenses"))
        errors += e
        warnings += w
    if not f_bud:
        errors.append("没有找到月度目标（文件名需含 budget/目标）")
    else:
        budget, e, w = check_budget(normalize_headers(read_table(f_bud), "budget"))
        errors += e
        warnings += w

    # 交叉校验
    if orders:
        om = {r["month"] for r in orders}
        if expenses:
            em = {r["month"] for r in expenses}
            miss = sorted(om - em)
            if miss:
                warnings.append(f"这些月份有订单但没有月度费用（净利率会低估）：{', '.join(miss)}")
            extra_m = sorted(em - om)
            if extra_m:
                warnings.append(f"这些月份有费用但没有订单（营收为 0）：{', '.join(extra_m)}")
        if budget:
            bm = {r["month"] for r in budget}
            miss = sorted(om - bm)
            if miss:
                warnings.append(f"这些月份有订单但没有营收目标（达成率算不了）：{', '.join(miss)}")

    summary = summarize(orders, expenses, budget) if not errors else {}
    extra = []
    if not args.check and not errors:
        bdir, copied = backup_data()
        extra.append(f"旧数据已备份到 `{bdir}`（{', '.join(copied) or '原目录为空'}）")
        write_csv(os.path.join(DATA_DIR, "orders.csv"), ORDERS_COLS, orders)
        write_csv(os.path.join(DATA_DIR, "expenses.csv"), EXP_COLS, expenses)
        write_csv(os.path.join(DATA_DIR, "budget.csv"), BUD_COLS, budget)
        # meta.json 若不存在则写一份默认的，提示用户改公司名
        meta_path = os.path.join(DATA_DIR, "meta.json")
        if not os.path.exists(meta_path):
            with open(meta_path, "w", encoding="utf-8") as f:
                json.dump({"company": "我的公司", "data_note": "企业数据"}, f, ensure_ascii=False, indent=2)
            extra.append("已生成 data/meta.json（请把 company / data_note 改成你们公司名）")
        elif os.path.exists(os.path.join(bdir, "meta.json")):
            with open(meta_path, encoding="utf-8-sig") as f:
                meta = json.load(f)
            if meta.get("data_note") in ("模拟数据", "示例账套"):
                meta["data_note"] = "企业数据"
                with open(meta_path, "w", encoding="utf-8") as f:
                    json.dump(meta, f, ensure_ascii=False, indent=2)
                extra.append("data/meta.json 的 data_note 已从「模拟数据」改为「企业数据」（company 可自行修改）")
        extra.append("已写入 data/orders.csv、data/expenses.csv、data/budget.csv；请重启 app.py 生效")

    write_report(os.path.join(DATA_DIR, "import_report.md"), src, "check" if args.check else "import", summary, errors, warnings, extra)

    print("\n========== 校验结果 ==========")
    for k, v in summary.items():
        print(f"  {k}: {v}")
    print(f"\n错误 {len(errors)} 条，提醒 {len(warnings)} 条")
    for e in errors[:20]:
        print("  ✗", e)
    if len(errors) > 20:
        print(f"  … 其余 {len(errors) - 20} 条见 data/import_report.md")
    for w in warnings[:8]:
        print("  ! ", w)
    if len(warnings) > 8:
        print(f"  … 其余 {len(warnings) - 8} 条见 data/import_report.md")
    for x in extra:
        print("  ✓", x)
    print(f"\n报告已写入：{os.path.join(DATA_DIR, 'import_report.md')}")
    if errors:
        print("有错误：数据未导入。按上面提示改完再跑一次。")
        sys.exit(1)
    if args.check:
        print("校验通过（--check 模式，未改数据）。去掉 --check 再跑一次即可导入。")
    else:
        print("导入完成，重启 app.py 生效。")


# ---------------- 「我的表格」自动导入（app.py 启动时调用） ----------------
def detect_table(rows):
    """按表头猜这张表是 orders / expenses / budget；猜不出来返回 None。"""
    if not rows:
        return None
    first = rows[0]
    scores = {}
    for t in ("orders", "expenses", "budget"):
        mapped = set(normalize_headers([first], t)[0].keys())
        if t == "orders":
            s = 0
            if "order_id" in mapped or "customer" in mapped:
                s += 2
            if "qty" in mapped or "unit_price" in mapped:
                s += 1
            if "product_category" in mapped:
                s += 1
            if "region" in mapped or "salesperson" in mapped:
                s += 1
            if not ("customer" in mapped or "product_category" in mapped or "qty" in mapped):
                s = 0  # 只有月份/金额的不算订单表
            scores[t] = s
        elif t == "expenses":
            hits = sum(1 for c in ("admin_expense", "selling_expense", "rd_expense", "finance_expense") if c in mapped)
            scores[t] = hits if hits >= 2 else 0
        else:
            scores[t] = 2 if "revenue_target" in mapped else 0
    best = max(scores, key=scores.get)
    return best if scores[best] > 0 else None


def _inbox_files(inbox_dir):
    exts = (".csv", ".xlsx", ".xlsm", ".xls")
    out = []
    if not os.path.isdir(inbox_dir):
        return out
    for f in sorted(os.listdir(inbox_dir)):
        if f.startswith("~$") or f.startswith("."):
            continue
        if os.path.splitext(f)[1].lower() in exts:
            out.append(os.path.join(inbox_dir, f))
    return out


def import_inbox(inbox_dir=None, verbose=True):
    """扫描「我的表格」文件夹，有表就自动校验+导入+备份，并把原文件挪到 data\\imported_src_时间\\。

    返回 dict：{"state": "empty"|"incomplete"|"error"|"imported", ...}
    - empty：文件夹里没有表格 → 用现有数据
    - incomplete：缺订单/费用/目标之一 → 不导入，保持现有数据，报告写在 data\\import_report.md
    - error：校验有错 → 不导入，原文件留在文件夹里等用户改
    - imported：导入成功
    """
    inbox_dir = inbox_dir or INBOX_DIR
    files = _inbox_files(inbox_dir)
    if not files:
        return {"state": "empty"}

    cands = {}
    unknown = []
    for fp in files:
        name = os.path.basename(fp)
        try:
            rows = read_table(fp)
        except Exception as e:
            unknown.append(f"{name}（读取失败：{e}）")
            continue
        t = detect_table(rows)
        if not t:
            unknown.append(name)
            continue
        cands.setdefault(t, []).append((fp, rows))

    # 同一类型有多个候选文件时：文件名带类型关键词的优先（订单/order、费用/expense、目标/budget）；
    # 都没关键词就选校验错误最少的那张，其余的记为 dup_ignored（避免随便一张表被误当标准表）
    _KW = {"orders": ("order", "订单", "销售明细"), "expenses": ("expense", "费用"), "budget": ("budget", "目标")}
    _CHK = {"orders": check_orders, "expenses": check_expenses, "budget": check_budget}
    found = {}
    dup = []
    for t, lst in cands.items():
        if len(lst) == 1:
            found[t] = lst[0]
            continue
        def _rank(item):
            stem = os.path.splitext(os.path.basename(item[0]))[0].lower()
            has_kw = 0 if any(k in stem for k in _KW[t]) else 1
            try:
                _, errs, _w = _CHK[t](normalize_headers(item[1], t))
                nerr = len(errs)
            except Exception:
                nerr = 10 ** 9
            return (has_kw, nerr)
        ranked = sorted(lst, key=_rank)
        found[t] = ranked[0]
        dup += [os.path.basename(fp) for fp, _ in ranked[1:]]
    missing = [t for t in ("orders", "expenses", "budget") if t not in found]

    def _status(state, extra=None):
        st = {"state": state, "files": [os.path.basename(f) for f in files], "missing": missing,
              "unknown": unknown, "dup_ignored": dup, "ts": time.strftime("%Y-%m-%d %H:%M:%S")}
        if extra:
            st.update(extra)
        os.makedirs(os.path.join(DATA_DIR, "..", "logs"), exist_ok=True)
        try:
            with open(os.path.join(ROOT, "logs", "inbox_status.json"), "w", encoding="utf-8") as f:
                json.dump(st, f, ensure_ascii=False, indent=2)
        except Exception:
            pass
        return st

    if missing:
        msg = (f"「我的表格」里有 {len(files)} 个文件，但还缺：{'、'.join({'orders': '订单明细', 'expenses': '月度费用', 'budget': '月度目标'}[m] for m in missing)}。"
               f"三张表齐了才会导入，当前继续用原来的数据。")
        with open(os.path.join(DATA_DIR, "import_report.md"), "w", encoding="utf-8") as f:
            f.write("# 自动导入未执行\n\n" + msg + "\n\n已识别：\n" + "\n".join(f"- {k} ← {os.path.basename(v[0])}" for k, v in found.items())
                    + "\n\n未识别：" + ("、".join(unknown) if unknown else "无") + "\n\n放齐三张表后重启即可（字段说明见 data\\template\\字段说明.md）。\n")
        if verbose:
            print("[我的表格] " + msg)
        return _status("incomplete", {"message": msg})

    orders, e1, w1 = check_orders(normalize_headers(found["orders"][1], "orders"))
    expenses, e2, w2 = check_expenses(normalize_headers(found["expenses"][1], "expenses"))
    budget, e3, w3 = check_budget(normalize_headers(found["budget"][1], "budget"))
    errors, warnings = e1 + e2 + e3, w1 + w2 + w3

    summary = summarize(orders, expenses, budget) if not errors else {}
    extra = []
    if errors:
        write_report(os.path.join(DATA_DIR, "import_report.md"), inbox_dir, "auto", summary, errors, warnings, extra)
        if verbose:
            print(f"[我的表格] 校验发现 {len(errors)} 个错误，未导入；详见 data\\import_report.md，改完重启即可。")
        return _status("error", {
            "errors": len(errors), "warnings": len(warnings), "error_samples": errors[:8],
            "message": f"校验发现 {len(errors)} 个错误，未导入；改完后再拖一次即可（明细见 data\\import_report.md）",
        })

    bdir, copied = backup_data()
    extra.append(f"旧数据已备份到 `{bdir}`（{', '.join(copied) or '原目录为空'}）")
    write_csv(os.path.join(DATA_DIR, "orders.csv"), ORDERS_COLS, orders)
    write_csv(os.path.join(DATA_DIR, "expenses.csv"), EXP_COLS, expenses)
    write_csv(os.path.join(DATA_DIR, "budget.csv"), BUD_COLS, budget)
    meta_path = os.path.join(DATA_DIR, "meta.json")
    try:
        with open(meta_path, encoding="utf-8-sig") as f:
            meta = json.load(f)
    except Exception:
        meta = {"company": "我的公司"}
    if meta.get("data_note") in ("模拟数据", "示例账套"):
        meta["data_note"] = "企业数据"
    if str(meta.get("company", "")).strip() in ("", "知秋", "示例公司"):
        meta["company"] = "我的公司"
        extra.append("data/meta.json 的公司名已改为占位「我的公司」，请改成你们公司名")
    with open(meta_path, "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False, indent=2)
    # 原文件挪走，避免每次启动重复导入
    done_dir = os.path.join(DATA_DIR, "imported_src_" + time.strftime("%Y%m%d_%H%M%S"))
    os.makedirs(done_dir, exist_ok=True)
    for fp in files:
        try:
            shutil.move(fp, os.path.join(done_dir, os.path.basename(fp)))
        except Exception:
            pass
    extra.append(f"源文件已移到 `{done_dir}`")
    extra.append(f"识别对应：订单←{os.path.basename(found['orders'][0])}，费用←{os.path.basename(found['expenses'][0])}，目标←{os.path.basename(found['budget'][0])}")
    if unknown:
        extra.append("未识别（未导入）：" + "、".join(unknown))
    write_report(os.path.join(DATA_DIR, "import_report.md"), inbox_dir, "auto", summary, errors, warnings, extra)
    if verbose:
        print(f"[我的表格] 自动导入成功：订单 {len(orders)} 行、费用 {len(expenses)} 月、目标 {len(budget)} 月；原文件已移到 {done_dir}")
    return _status("imported", {"orders": len(orders), "expenses": len(expenses), "budget": len(budget),
                                "warnings": len(warnings), "message": "导入成功"})


# ---------------- 网页拖拽上传（POST /api/upload 调用） ----------------
_IMPORT_LOCK = threading.Lock()
UPLOAD_EXTS = (".csv", ".xlsx", ".xlsm", ".xls")
MAX_UPLOAD_BYTES = 20 * 1024 * 1024


def save_upload(filename, data, inbox_dir=None):
    """把网页拖上来的文件存进「我的表格」，立刻跑一次自动导入（三张表齐了才会真正导入）。"""
    name = os.path.basename(str(filename or "").replace("\\", "/")).strip()
    ext = os.path.splitext(name)[1].lower()
    if not name or ext not in UPLOAD_EXTS:
        return {"state": "rejected", "message": f"只支持 .csv / .xlsx / .xlsm / .xls 表格文件，收到：{name or '（空文件名）'}"}
    if not data:
        return {"state": "rejected", "message": "文件内容是空的"}
    if len(data) > MAX_UPLOAD_BYTES:
        return {"state": "rejected", "message": f"文件太大（{len(data) / 1024 / 1024:.1f} MB），超过 20 MB 上限"}
    inbox_dir = inbox_dir or INBOX_DIR
    os.makedirs(inbox_dir, exist_ok=True)
    dst = os.path.join(inbox_dir, name)
    tmp = dst + ".part"
    with open(tmp, "wb") as f:
        f.write(data)
    os.replace(tmp, dst)
    with _IMPORT_LOCK:
        st = import_inbox(inbox_dir)
    st["uploaded"] = name
    return st


if __name__ == "__main__":
    main()

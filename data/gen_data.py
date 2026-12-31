# -*- coding: utf-8 -*-
"""生成示例制造企业 2025-01 ~ 2026-12 经营数据（订单明细 + 月度费用 + 月度营收目标）。

⚠ 全部为模拟数据：按钣金加工厂常见口径（订单/客户/产品/成本拆分/交付/回款/期间费用）构造，
   用于演示与评测「经营分析 Agent」，不代表任何真实企业数据。
随机种子固定，重复运行结果一致。
"""
import csv
import datetime
import os
import random

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, "data")
rng = random.Random(20261230)

REGIONS = ["华中", "华东", "华南", "西南"]
SALESPERSONS = ["张伟", "李娜", "王强", "陈静"]
REGION_CITIES = {
    "华中": ["武汉", "宜昌", "襄阳", "长沙", "郑州"],
    "华东": ["苏州", "宁波", "无锡", "常州", "上海", "杭州"],
    "华南": ["深圳", "东莞", "佛山", "广州", "中山"],
    "西南": ["成都", "重庆", "绵阳", "昆明", "贵阳"],
}
NAME_A = ["华辰", "恒远", "鑫和", "瑞达", "众诚", "联创", "金鼎", "博远", "新科", "永盛",
          "宏泰", "嘉信", "立信", "正阳", "远大", "天成", "德昌", "兴发", "顺达", "明辉"]
NAME_B = ["机电", "自动化", "电气", "智能装备", "环保科技", "数控", "精密五金", "新能源"]

PRODUCTS = [
    # name, 基准不含税单价, 数量区间, 材料占比, 外协占比, 人工占比, 制造费用占比
    {"name": "机箱机柜", "price": 520.0, "qty": (5, 30), "mat": 0.46, "out": 0.03, "lab": 0.12, "oh": 0.08},
    {"name": "支架连接件", "price": 85.0, "qty": (50, 400), "mat": 0.48, "out": 0.02, "lab": 0.15, "oh": 0.10},
    {"name": "面板铭牌", "price": 160.0, "qty": (30, 200), "mat": 0.40, "out": 0.05, "lab": 0.11, "oh": 0.08},
    {"name": "焊接结构件", "price": 1350.0, "qty": (3, 20), "mat": 0.44, "out": 0.06, "lab": 0.18, "oh": 0.09},
    {"name": "精密钣金件", "price": 320.0, "qty": (20, 150), "mat": 0.50, "out": 0.03, "lab": 0.14, "oh": 0.09},
]

SEASON = {1: 0.85, 2: 0.65, 3: 1.00, 4: 1.05, 5: 1.00, 6: 1.08,
          7: 1.00, 8: 0.95, 9: 1.10, 10: 1.05, 11: 1.12, 12: 1.20}


def build_customers():
    used, out = set(), []
    for region in REGIONS:
        for _ in range(9):
            while True:
                nm = rng.choice(REGION_CITIES[region]) + rng.choice(NAME_A) + rng.choice(NAME_B)
                if nm not in used:
                    used.add(nm)
                    break
            out.append({
                "name": nm, "region": region,
                "type": "长期客户" if rng.random() < 0.6 else "新客户",
                "sales": rng.choice(SALESPERSONS),
            })
    return out


def months_between(start, end):
    y, m = start
    out = []
    while (y, m) <= end:
        out.append((y, m))
        m += 1
        if m == 13:
            y, m = y + 1, 1
    return out


def main():
    os.makedirs(DATA, exist_ok=True)
    customers = build_customers()
    long_customers = [c for c in customers if c["type"] == "长期客户"]

    # 材料涨价系数：2025 平稳；2026 逐月爬升（全年 +8.8%）；2026-12 焊接结构件额外 ×1.35（钢材+外协涨价）
    def mat_mult(year, month):
        if year == 2025:
            return 1.0
        return 1.0 + 0.008 * (month - 1)

    rows = []
    months = months_between((2025, 1), (2026, 12))
    for (year, month) in months:
        growth = 1.0 if year == 2025 else 1.10
        n_orders = int(round(46 * SEASON[month] * growth * rng.uniform(0.92, 1.08)))
        for k in range(n_orders):
            cust = rng.choice(customers)
            prod = rng.choice(PRODUCTS)
            day = rng.randint(1, 28)
            qty = rng.randint(*prod["qty"])
            price = prod["price"] * rng.uniform(0.94, 1.06)
            # 2026-12 大额焊接结构件低价急单（拖累当月毛利率的主因）
            if year == 2026 and month == 12 and k < 2:
                prod = PRODUCTS[3]
                cust = rng.choice([c for c in long_customers if c["region"] == "华南"])
                qty = 45 if k == 0 else 30
                price = 1150.0 if k == 0 else 1180.0
            price = round(price, 2)
            revenue = round(qty * price, 2)
            mm = mat_mult(year, month)
            out_mult = 1.0
            if year == 2026 and month == 12 and prod["name"] == "焊接结构件":
                mm *= 1.35
                out_mult = 1.2
            mat_cost = round(revenue * prod["mat"] * mm, 2)
            out_cost = round(revenue * prod["out"] * out_mult, 2)
            labor_cost = round(revenue * prod["lab"], 2)
            oh_cost = round(revenue * prod["oh"], 2)
            gross = round(revenue - mat_cost - out_cost - labor_cost - oh_cost, 2)

            # 交付：新客户/年末旺季更容易延期
            p_ontime = 0.90
            if cust["type"] == "新客户":
                p_ontime -= 0.05
            if year == 2026 and month == 12:
                p_ontime -= 0.06
            on_time = 1 if rng.random() < p_ontime else 0

            # 回款：新客户回款慢
            u = rng.random()
            if cust["type"] == "长期客户":
                pay = "已回款" if u < 0.80 else ("部分回款" if u < 0.90 else "未回款")
            else:
                pay = "已回款" if u < 0.62 else ("部分回款" if u < 0.76 else "未回款")

            rows.append({
                "order_id": f"SO{year}{month:02d}{k + 1:03d}",
                "order_date": f"{year}-{month:02d}-{day:02d}",
                "month": f"{year}-{month:02d}",
                "quarter": f"{year}Q{(month - 1) // 3 + 1}",
                "customer": cust["name"],
                "customer_type": cust["type"],
                "product_category": prod["name"],
                "salesperson": cust["sales"],
                "region": cust["region"],
                "qty": qty,
                "unit_price": price,
                "revenue": revenue,
                "material_cost": mat_cost,
                "outsourcing_cost": out_cost,
                "labor_cost": labor_cost,
                "overhead_cost": oh_cost,
                "gross_profit": gross,
                "on_time": on_time,
                "payment_status": pay,
            })

    fields = list(rows[0].keys())
    with open(os.path.join(DATA, "orders.csv"), "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=fields)
        w.writeheader()
        w.writerows(rows)

    # 月度期间费用（管理/销售/研发/财务）+ 月度营收目标
    by_month = {}
    for r in rows:
        by_month.setdefault(r["month"], 0.0)
        by_month[r["month"]] += r["revenue"]
    exp_rows, budget_rows = [], []
    for (year, month) in months:
        mk = f"{year}-{month:02d}"
        rev = by_month[mk]
        jitter = rng.uniform(0.97, 1.03)
        admin = round(rev * 0.075 * jitter, 2)
        selling = round(rev * 0.040 * jitter, 2)
        rd = round(rev * 0.035 * jitter, 2)
        fin = round(rev * 0.010 * jitter, 2)
        exp_rows.append({
            "month": mk, "admin_expense": admin, "selling_expense": selling,
            "rd_expense": rd, "finance_expense": fin,
            "total_expense": round(admin + selling + rd + fin, 2),
        })
        budget_rows.append({"month": mk, "revenue_target": round(rev * rng.uniform(0.94, 1.04) / 1000) * 1000.0})

    with open(os.path.join(DATA, "expenses.csv"), "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(exp_rows[0].keys()))
        w.writeheader()
        w.writerows(exp_rows)
    with open(os.path.join(DATA, "budget.csv"), "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(budget_rows[0].keys()))
        w.writeheader()
        w.writerows(budget_rows)

    print(f"orders: {len(rows)} 行, 月份 {len(by_month)}, 客户 {len(customers)}")


if __name__ == "__main__":
    main()

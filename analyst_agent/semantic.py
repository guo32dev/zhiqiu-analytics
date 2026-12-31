# -*- coding: utf-8 -*-
"""语义层：数据加载 + 指标 / 维度 / 口径定义。"""
import calendar
import csv
import json
import os
import sys

if getattr(sys, "frozen", False):
    # PyInstaller 打包后：可编辑的 data/ 放 exe 同级目录，没有则用内置（打包时带进去的）data/
    ROOT = os.path.dirname(sys.executable)
    _BUNDLE = getattr(sys, "_MEIPASS", ROOT)
    DATA_DIR = os.path.join(ROOT, "data") if os.path.isdir(os.path.join(ROOT, "data")) else os.path.join(_BUNDLE, "data")
else:
    ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    DATA_DIR = os.path.join(ROOT, "data")


def load_meta(data_dir=DATA_DIR):
    """data/meta.json：公司名与数据来源说明（换数据时一起改）。"""
    meta = {"company": "知秋", "data_note": "示例账套"}
    try:
        with open(os.path.join(data_dir, "meta.json"), encoding="utf-8-sig") as f:
            meta.update({k: v for k, v in json.load(f).items() if v})
    except Exception:
        pass
    return meta


def _detect_period(data_dir=DATA_DIR):
    """从 orders.csv 自动识别「当前月 / 当前年」（换数据不用改代码）。"""
    try:
        with open(os.path.join(data_dir, "orders.csv"), encoding="utf-8-sig") as f:
            months = sorted({r["month"].strip() for r in csv.DictReader(f) if r.get("month", "").strip()})
        if months:
            y, m = map(int, months[-1].split("-"))
            last_y, last_m = (y - 1, 12) if m == 1 else (y, m - 1)
            day = calendar.monthrange(y, m)[1]
            return f"{y}-{m:02d}-{day:02d}", y, f"{y}-{m:02d}", f"{last_y}-{last_m:02d}"
    except Exception:
        pass
    return "2026-12-30", 2026, "2026-12", "2026-11"


TODAY, CUR_YEAR, CUR_MONTH, LAST_MONTH = _detect_period()

# fmt: money=金额(元) / pct=比率 / int=计数
# time_only: 只能按 月/季/年 等时间口径算（不能按客户/产品拆分）
METRICS = {
    "revenue": {"label": "营收（不含税）", "short": "营收", "fmt": "money", "time_only": False,
                "aliases": ["营业收入", "营收", "销售额", "营业额", "收入"],
                "definition": "不含税收入 = Σ(数量 × 不含税单价)"},
    "gross_profit": {"label": "毛利", "short": "毛利", "fmt": "money", "time_only": False,
                     "aliases": ["毛利额", "毛利"],
                     "definition": "毛利 = 营收 − 材料成本 − 外协成本 − 人工成本 − 制造费用"},
    "gross_margin": {"label": "毛利率", "short": "毛利率", "fmt": "pct", "time_only": False,
                     "aliases": ["毛利率"],
                     "definition": "毛利率 = 毛利 ÷ 营收"},
    "net_profit": {"label": "净利润", "short": "净利润", "fmt": "money", "time_only": True,
                   "aliases": ["净利润", "净利"],
                   "definition": "净利润 = 毛利 − 期间费用（管理/销售/研发/财务费用，按月记账）"},
    "net_margin": {"label": "净利率", "short": "净利率", "fmt": "pct", "time_only": True,
                   "aliases": ["销售净利率", "净利率"],
                   "definition": "净利率 = 净利润 ÷ 营收（期间费用按月记账，仅支持时间口径）"},
    "budget_achievement": {"label": "营收目标达成率", "short": "目标达成率", "fmt": "pct", "time_only": True,
                           "aliases": ["营收目标达成率", "目标达成率", "目标完成率", "营收达成率", "达成率", "完成率"],
                           "definition": "目标达成率 = 实际营收 ÷ 当月营收目标之和（target 来自 budget.csv）"},
    "orders": {"label": "订单数", "short": "订单数", "fmt": "int", "time_only": False,
               "aliases": ["订单数量", "订单数", "订单量", "单量"], "definition": "订单数 = 订单明细行数"},
    "qty": {"label": "出货数量", "short": "出货量", "fmt": "int", "time_only": False,
            "aliases": ["出货数量", "出货量", "销量", "件数", "数量"], "definition": "出货数量 = Σ 订单数量"},
    "customers": {"label": "客户数", "short": "客户数", "fmt": "int", "time_only": False,
                  "aliases": ["客户数量", "客户数"], "definition": "客户数 = 去重客户数"},
    "avg_order": {"label": "单均金额", "short": "单均", "fmt": "money", "time_only": False,
                  "aliases": ["平均订单金额", "平均单笔订单金额", "单笔订单金额", "平均单笔金额", "每单金额", "客单价", "单均金额", "单均"],
                  "definition": "单均金额 = 营收 ÷ 订单数"},
    "on_time_rate": {"label": "按期交付率", "short": "按期交付率", "fmt": "pct", "time_only": False,
                     "aliases": ["按期交付率", "准时交付率", "交付及时率", "及时交付率", "按期交付"],
                     "definition": "按期交付率 = 按期交付订单数 ÷ 订单数"},
    "collected_rate": {"label": "回款率", "short": "回款率", "fmt": "pct", "time_only": False,
                       "aliases": ["回款率", "回款比例"],
                       "definition": "回款率 = 已回款订单金额 ÷ 营收（部分回款/未回款不算已回款）"},
    "material_cost": {"label": "材料成本", "short": "材料成本", "fmt": "money", "time_only": False,
                      "aliases": ["材料成本", "材料费"], "definition": "材料成本 = Σ 订单材料成本"},
    "outsourcing_cost": {"label": "外协成本", "short": "外协成本", "fmt": "money", "time_only": False,
                         "aliases": ["外协成本", "外协费"], "definition": "外协成本 = Σ 订单外协成本"},
    "labor_cost": {"label": "人工成本", "short": "人工成本", "fmt": "money", "time_only": False,
                   "aliases": ["人工成本", "人工费"], "definition": "人工成本 = Σ 订单人工成本"},
    "overhead_cost": {"label": "制造费用", "short": "制造费用", "fmt": "money", "time_only": False,
                      "aliases": ["制造费用"], "definition": "制造费用 = Σ 订单制造费用"},
    "expense": {"label": "期间费用", "short": "期间费用", "fmt": "money", "time_only": True,
                "aliases": ["期间费用", "费用总额", "总费用", "费用"],
                "definition": "期间费用 = 管理费用 + 销售费用 + 研发费用 + 财务费用（按月记账）"},
}

DIMS = {
    "month": {"label": "月份", "aliases": ["月份", "月度", "月"]},
    "quarter": {"label": "季度", "aliases": ["季度"]},
    "product_category": {"label": "产品类别", "aliases": ["产品类别", "产品分类", "品类", "产品线", "产品"]},
    "customer_type": {"label": "客户类型", "aliases": ["客户类型", "新老客户", "客户结构"]},
    "salesperson": {"label": "销售员", "aliases": ["销售员", "业务员", "销售人员", "销售"]},
    "customer": {"label": "客户", "aliases": ["客户名称", "客户名", "客户"]},
    "region": {"label": "区域", "aliases": ["区域", "地区", "大区"]},
}

FILTER_FIELDS = ["customer_type", "product_category", "region", "salesperson", "customer"]
TIME_DIMS = ("month", "quarter")


def load_data(data_dir=DATA_DIR):
    orders = []
    with open(os.path.join(data_dir, "orders.csv"), encoding="utf-8-sig") as f:
        for r in csv.DictReader(f):
            r["qty"] = int(r["qty"])
            r["on_time"] = int(r["on_time"])
            for k in ("unit_price", "revenue", "material_cost", "outsourcing_cost",
                      "labor_cost", "overhead_cost", "gross_profit"):
                r[k] = float(r[k])
            orders.append(r)
    expenses = {}
    with open(os.path.join(data_dir, "expenses.csv"), encoding="utf-8-sig") as f:
        for r in csv.DictReader(f):
            expenses[r["month"]] = {k: float(v) for k, v in r.items() if k != "month"}
    budget = {}
    with open(os.path.join(data_dir, "budget.csv"), encoding="utf-8-sig") as f:
        for r in csv.DictReader(f):
            budget[r["month"]] = float(r["revenue_target"])
    return {"orders": orders, "expenses": expenses, "budget": budget}


def distinct_values(data):
    orders = data["orders"]
    return {
        "customer_type": sorted({r["customer_type"] for r in orders}),
        "product_category": sorted({r["product_category"] for r in orders}),
        "region": sorted({r["region"] for r in orders}),
        "salesperson": sorted({r["salesperson"] for r in orders}),
        "customer": sorted({r["customer"] for r in orders}),
    }

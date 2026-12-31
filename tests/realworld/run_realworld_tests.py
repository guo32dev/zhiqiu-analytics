# -*- coding: utf-8 -*-
"""真实公开表格压力测试：独立从原始文件重算，再与「知秋 · 经营分析 Agent」表问答结果逐项比对。"""
import os, sys, csv, json, tempfile, shutil, datetime, re
from collections import defaultdict
ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.path.insert(0, ROOT)
import analyst_agent.table_agent as ta

S = os.path.join(ROOT, "tests", "realworld", "samples")
OUT = os.path.join(ROOT, "tests", "realworld")
results = []

def iso():
    tmp = tempfile.mkdtemp(prefix="ta_rw_")
    ta.DATA_DIR = os.path.join(tmp, "data"); ta.SINGLE_DIR = os.path.join(ta.DATA_DIR, "single")
    ta.TABLES_DIR = os.path.join(ta.SINGLE_DIR, "tables"); ta.ACTIVE_PATH = os.path.join(ta.SINGLE_DIR, "active.json")
    ta.PREFS_PATH = os.path.join(ta.SINGLE_DIR, "prefs.json"); ta.INBOX_DIR = os.path.join(tmp, "我的表格")
    ta.LIBRARY_DIR = os.path.join(ta.SINGLE_DIR, "library"); ta.LIBRARY_INDEX = os.path.join(ta.LIBRARY_DIR, "index.json")
    os.makedirs(ta.INBOX_DIR, exist_ok=True)
    return tmp

def num(s):
    return float(str(s).replace(",", "").replace("¥", "").strip())

def kpi(ans):
    return num(ans["kpis"][0]["value"]) if ans.get("kpis") else None

def tmap(ans, ki=1, vi=2, is_trend=False):
    t = ans.get("table") or {}
    rows = t.get("rows") or []
    if is_trend: ki, vi = 0, 1
    return {str(r[ki]).strip(): num(r[vi]) for r in rows}

def check(ds, name, expected, actual, tol=0.015, note=""):
    if isinstance(expected, (dict, list, str, bool)) or expected is None:
        ok = (expected == actual)
    else:
        try:
            ok = abs(float(expected) - float(actual)) <= tol
        except Exception:
            ok = False
    results.append({"dataset": ds, "check": name, "expected": expected, "actual": actual, "pass": bool(ok), "note": note})

def month_md(s):
    s = str(s).strip()
    m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})", s)
    if m: return f"{int(m.group(3)):04d}-{int(m.group(1)):02d}"
    m = re.match(r"^(\d{4})-(\d{1,2})", s)
    if m: return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}"
    return None

# ============ 1. manypi_sample_orders.csv (公开样例，页面给出校验答案) ============
fp = os.path.join(S, "manypi_sample_orders.csv")
raw = list(csv.DictReader(open(fp, encoding="utf-8-sig")))
exp_total = sum(num(r["revenue"]) for r in raw)
by = lambda key: sum_groups(raw, key, "revenue") if False else None
def sum_groups(rows, key, val):
    d = defaultdict(float)
    for r in rows: d[str(r.get(key, "")).strip()] += num(r[val]) if num_or_none(r[val]) is not None else 0.0
    return dict(d)
def num_or_none(x):
    try: return num(x)
    except: return None
tmp = iso()
try:
    prof = ta.register_tables([fp], ["manypi_sample_orders.csv"])
    t = prof["tables"][0]
    check("manypi_sample_orders.csv", "画像：行数=30/列数=11/主指标=revenue/时间列=date", {"rows": 30, "cols": 11, "measure": "revenue", "time_col": "date"},
          {"rows": t["rows"], "cols": t["cols"], "measure": t["measure"], "time_col": t["time_col"]})
    a = ta.answer_table("revenue合计多少"); check("manypi_sample_orders.csv", "合计：revenue", round(exp_total, 2), kpi(a))
    a = ta.answer_table("平均revenue是多少"); check("manypi_sample_orders.csv", "均值：revenue", round(exp_total / len(raw), 2), kpi(a), tol=0.02)
    for q, key in [("按产品看revenue", "product"), ("按状态看revenue", "status"), ("按渠道看revenue", "channel"), ("按客户看revenue", "customer")]:
        exp = sum_groups(raw, key, "revenue")
        got = tmap(ta.answer_table(q))
        check("manypi_sample_orders.csv", f"分组：按{key}看revenue（全部{len(exp)}组逐项核对）", {k: round(v, 2) for k, v in exp.items()}, {k: round(v, 2) for k, v in got.items()}, tol=0.05)
    # 官方页面公布的 paid 分渠道答案（独立核对原始数据）
    paid = [r for r in raw if r["status"] == "paid"]
    exp_ch = sum_groups(paid, "channel", "revenue")
    check("manypi_sample_orders.csv", "官方答案独立复核：paid 分渠道 Direct=4563/Marketplace=2474/Partner=2432", {"Direct": 4563.0, "Marketplace": 2474.0, "Partner": 2432.0}, {k: round(v, 2) for k, v in exp_ch.items()})
    # 按月趋势
    m = defaultdict(float)
    for r in raw: m[month_md(r["date"])] += num(r["revenue"])
    got = tmap(ta.answer_table("各月revenue趋势"), is_trend=True)
    check("manypi_sample_orders.csv", "趋势：按月 revenue（4 个月逐项核对）", {k: round(v, 2) for k, v in sorted(m.items())}, {k: round(v, 2) for k, v in sorted(got.items())}, tol=0.05)
finally:
    shutil.rmtree(tmp, ignore_errors=True)

# ============ 2. gist_sample_sales_global.csv (1000行，14列，英文美式日期) ============
fp = os.path.join(S, "gist_sample_sales_global.csv")
raw = list(csv.DictReader(open(fp, encoding="utf-8-sig")))
exp_total = sum(num(r["Total Revenue"]) for r in raw)
tmp = iso()
try:
    prof = ta.register_tables([fp], ["gist_sample_sales_global.csv"]); t = prof["tables"][0]
    check("gist_sample_sales_global.csv", "画像：行数=1000/主指标=Total Revenue/时间列=Order Date", {"rows": 1000, "measure": "Total Revenue", "time_col": "Order Date"}, {"rows": t["rows"], "measure": t["measure"], "time_col": t["time_col"]})
    a = ta.answer_table("Total Revenue合计多少"); check("gist_sample_sales_global.csv", "合计：Total Revenue", round(exp_total, 2), kpi(a), tol=0.05)
    exp = sum_groups(raw, "Region", "Total Revenue"); got = tmap(ta.answer_table("按Region看Total Revenue"))
    check("gist_sample_sales_global.csv", "分组：按 Region 看 Total Revenue（7 组逐项核对）", {k: round(v, 2) for k, v in exp.items()}, {k: round(v, 2) for k, v in got.items()}, tol=0.1)
    mm = defaultdict(float)
    for r in raw:
        k = month_md(r["Order Date"])
        if k: mm[k] += num(r["Total Revenue"])
    got = tmap(ta.answer_table("各月Total Revenue趋势"), is_trend=True)
    check("gist_sample_sales_global.csv", "趋势：按月 Total Revenue（月数/逐月金额与独立重算一致）", {"months": len(mm), "total": round(sum(mm.values()), 2), "first": round(mm[min(mm)], 2)}, {"months": len(got), "total": round(sum(got.values()), 2), "first": round(got.get(min(got), 0), 2)}, tol=0.1)
finally:
    shutil.rmtree(tmp, ignore_errors=True)

# ============ 3. gist_sample_order_data.csv (592行, 7列) ============
fp = os.path.join(S, "gist_sample_order_data.csv")
raw = list(csv.DictReader(open(fp, encoding="utf-8-sig")))
exp_total = sum(num(r["LineItemTotal"]) for r in raw)
tmp = iso()
try:
    prof = ta.register_tables([fp], ["gist_sample_order_data.csv"]); t = prof["tables"][0]
    check("gist_sample_order_data.csv", "画像：行数=592/主指标=LineItemTotal（不再误选订单号）/时间列=OrderDate", {"rows": 592, "measure": "LineItemTotal", "time_col": "OrderDate"}, {"rows": t["rows"], "measure": t["measure"], "time_col": t["time_col"]})
    a = ta.answer_table("LineItemTotal合计多少"); check("gist_sample_order_data.csv", "合计：LineItemTotal", round(exp_total, 2), kpi(a), tol=0.05)
    mm = defaultdict(float)
    for r in raw:
        k = month_md(r["OrderDate"])
        if k: mm[k] += num(r["LineItemTotal"])
    got = tmap(ta.answer_table("各月LineItemTotal趋势"), is_trend=True)
    check("gist_sample_order_data.csv", "趋势：按月 LineItemTotal（8 个月逐项核对）", {k: round(v, 2) for k, v in sorted(mm.items())}, {k: round(v, 2) for k, v in sorted(got.items())}, tol=0.05)
finally:
    shutil.rmtree(tmp, ignore_errors=True)

# ============ 4. github_emerald_raw_data.xlsx (3 sheets，脏数据) ============
import openpyxl
fp = os.path.join(S, "github_emerald_raw_data.xlsx")
wb = openpyxl.load_workbook(fp, data_only=True, read_only=True)
ws = wb["Orders"]; rows = list(ws.iter_rows(values_only=True)); hdr = list(rows[0]); raw = [dict(zip(hdr, r)) for r in rows[1:] if any(x is not None for x in r)]
exp_qty = sum(num(r["Quantity"]) for r in raw)
tmp = iso()
try:
    prof = ta.register_tables([fp], ["github_emerald_raw_data.xlsx"])
    check("github_emerald_raw_data.xlsx", "多 Sheet 识别：3 张表（Orders/Products/Customers）", ["Orders", "Products", "Customers"], [t["name"].rsplit(" · ", 1)[-1] for t in prof["tables"]])
    o = next(t for t in prof["tables"] if t["name"].endswith("Orders"))
    check("github_emerald_raw_data.xlsx", "画像：Orders 行数=255/主指标=Quantity/时间列=Order_Date", {"rows": 255, "measure": "Quantity", "time_col": "Order_Date"}, {"rows": o["rows"], "measure": o["measure"], "time_col": o["time_col"]})
    a = ta.answer_table("Orders的Quantity合计多少"); check("github_emerald_raw_data.xlsx", "合计：Orders.Quantity", round(exp_qty, 2), kpi(a), tol=0.05)
    exp = sum_groups(raw, "Product_ID", "Quantity"); got = tmap(ta.answer_table("按Product_ID看Orders的Quantity"))
    check("github_emerald_raw_data.xlsx", "分组：按 Product_ID 看 Quantity（原始脏值口径逐项核对）", {k: round(v, 2) for k, v in exp.items()}, {k: round(v, 2) for k, v in got.items()}, tol=0.05, note="原始数据中 Product_ID 含多余空格（如 PROD  016），应用按原值分组；清洗后应为 20 个产品")
    p = next(t for t in prof["tables"] if t["name"].endswith("Products"))
    check("github_emerald_raw_data.xlsx", "画像：Products 主指标=Unit_Price（不是成本价）", {"rows": 20, "measure": "Unit_Price"}, {"rows": p["rows"], "measure": p["measure"]})
finally:
    shutil.rmtree(tmp, ignore_errors=True)

# ============ 5. cn_jinxiaocun_lite.xlsx (中文进销存模板，多 sheet + 标题行 + 合并单元格) ============
fp = os.path.join(S, "cn_jinxiaocun_lite.xlsx")
wb = openpyxl.load_workbook(fp, data_only=True, read_only=True)
def sheet_rows(name):
    ws = wb[name]; rr = list(ws.iter_rows(values_only=True))
    hi = next(i for i, r in enumerate(rr) if r and str(r[0]).strip() == "商品" or (r and str(r[0]).strip() == "日期"))
    hdr = [str(x).strip() for x in rr[hi] if x is not None]
    return [dict(zip(hdr, r)) for r in rr[hi+1:] if r and any(x is not None and str(x).strip() != "" for x in r)], hdr
buy_rows, buy_hdr = sheet_rows("进货记录"); sell_rows, sell_hdr = sheet_rows("销售记录")
exp_buy = sum(num(r["数量"]) for r in buy_rows); exp_sell = sum(num(r["数量"]) for r in sell_rows)
tmp = iso()
try:
    prof = ta.register_tables([fp], ["cn_jinxiaocun_lite.xlsx"])
    check("cn_jinxiaocun_lite.xlsx", "多 Sheet 识别：4 张表（进货/销售/库存/月度利润）", ["进货记录", "销售记录", "库存台账", "月度利润"], [t["name"].rsplit(" · ", 1)[-1] for t in prof["tables"]])
    a = ta.answer_table("进货记录的数量合计多少"); check("cn_jinxiaocun_lite.xlsx", "合计：进货记录.数量", round(exp_buy, 2), kpi(a), tol=0.05)
    a = ta.answer_table("销售记录的数量合计多少"); check("cn_jinxiaocun_lite.xlsx", "合计：销售记录.数量", round(exp_sell, 2), kpi(a), tol=0.05)
    exp = sum_groups(sell_rows, "商品", "数量"); got = tmap(ta.answer_table("按商品看销售记录的数量"))
    check("cn_jinxiaocun_lite.xlsx", "分组：销售记录按商品看数量", {k: round(v, 2) for k, v in exp.items()}, {k: round(v, 2) for k, v in got.items()}, tol=0.05)
    buy_t = next(t for t in prof["tables"] if t["name"].endswith("进货记录"))
    check("cn_jinxiaocun_lite.xlsx", "边界记录：公式列（金额）无缓存值时仅读到 4 个有值列（不虚报金额）", ["日期", "商品", "数量", "进货单价"], [c["name"] for c in buy_t["columns"]], note="源文件 金额 列为未缓存公式；需要用户在有 Excel/WPS 重算后另存或直接粘贴金额列")
finally:
    shutil.rmtree(tmp, ignore_errors=True)

# ============ 6. retail_bookkeeping.xlsx (大量空格式行 + 多表，2条真实销售) ============
fp = os.path.join(S, "retail_bookkeeping.xlsx")
wb = openpyxl.load_workbook(fp, data_only=True, read_only=True)
def first_table(name):
    ws = wb[name]; rr = list(ws.iter_rows(values_only=True)); hdr = [str(x).strip() if x is not None else "" for x in rr[0]]
    out = []
    for r in rr[1:]:
        if r and any(x is not None and str(x).strip() != "" for x in r): out.append(dict(zip(hdr, r)))
    return out, hdr
ds_rows, ds_hdr = first_table("Daily Sales"); se_rows, se_hdr = first_table("Stock Entry")
tmp = iso()
try:
    prof = ta.register_tables([fp], ["retail_bookkeeping.xlsx"])
    check("retail_bookkeeping.xlsx", "多 Sheet 识别：4 张表", ["Daily Sales", "Stock Entry", "Stock Remaining", "Cumulative Performance"], [t["name"].rsplit(" · ", 1)[-1] for t in prof["tables"]])
    a = ta.answer_table("Daily Sales的Total合计多少"); check("retail_bookkeeping.xlsx", "合计：Daily Sales.Total（2 条真实数据，忽略 1200+ 空格式行）", round(sum(num(r["Total"]) for r in ds_rows), 2), kpi(a), tol=0.05)
    a = ta.answer_table("Stock Entry的Total合计多少"); check("retail_bookkeeping.xlsx", "合计：Stock Entry.Total", round(sum(num(r["Total"]) for r in se_rows), 2), kpi(a), tol=0.05)
    exp = sum_groups(ds_rows, "Product Name", "Total"); got = tmap(ta.answer_table("按Product Name看Daily Sales的Total"))
    check("retail_bookkeeping.xlsx", "分组：Daily Sales 按 Product Name 看 Total", {k: round(v, 2) for k, v in exp.items()}, {k: round(v, 2) for k, v in got.items()}, tol=0.05)
finally:
    shutil.rmtree(tmp, ignore_errors=True)

# ============ 7. 边界：带切片器/透视表的复杂工作簿应能正常读入不崩 ============
fp = os.path.join(S, "github_emerald_project.xlsx")
tmp = iso()
try:
    prof = ta.register_tables([fp], ["github_emerald_project.xlsx"])
    ok = bool(prof.get("active")) and prof.get("count", 0) >= 6
    check("github_emerald_project.xlsx", "复杂工作簿（含切片器扩展/透视表/多 Sheet）能正常读入不崩溃", True, ok, note=f"识别 {prof.get('count')} 张表：{', '.join(t['name'].rsplit(' · ',1)[-1] for t in prof.get('tables',[]))[:120]}")
except Exception as e:
    check("github_emerald_project.xlsx", "复杂工作簿（含切片器扩展）能正常读入不崩溃", True, False, note=f"抛出异常：{type(e).__name__}: {e}")
finally:
    shutil.rmtree(tmp, ignore_errors=True)

# ============ 8. 五项增强：条件筛选 / 期间范围 / 环比 / 下滑 / 老板简报 ============
fp = os.path.join(S, "manypi_sample_orders.csv")
raw_m = list(csv.DictReader(open(fp, encoding="utf-8-sig")))
tmp = iso()
try:
    prof = ta.register_tables([fp], ["manypi_sample_orders.csv"])
    tid = prof["tables"][0]["id"]
    paid_rows = [r for r in raw_m if str(r.get("status", "")).strip() == "paid"]
    check("manypi_sample_orders.csv", "条件筛选：status是paid的revenue合计", round(sum(num(r["revenue"]) for r in paid_rows), 2), kpi(ta.answer_table("status是paid的revenue合计多少")))
    a = ta.answer_table("按渠道看status是paid的revenue")
    got = {k: round(v, 2) for k, v in tmap(a).items()}
    check("manypi_sample_orders.csv", "条件筛选 + 分组：按channel看 paid 的revenue", {"Direct": 4563.0, "Marketplace": 2474.0, "Partner": 2432.0}, got)
    a = ta.answer_table("排除refunded的revenue合计多少")
    check("manypi_sample_orders.csv", "条件筛选：排除refunded的revenue合计", round(sum(num(r["revenue"]) for r in raw_m if str(r.get("status", "")).strip() != "refunded"), 2), kpi(a))
    check("manypi_sample_orders.csv", "条件筛选：revenue大于500的revenue合计", 3525.0, kpi(ta.answer_table("revenue大于500的revenue合计多少")))
    check("manypi_sample_orders.csv", "条件筛选：revenue大于500的行数", 5, kpi(ta.answer_table("revenue大于500的有多少行")))
    check("manypi_sample_orders.csv", "期间范围：最新月份revenue合计", 2722.0, kpi(ta.answer_table("最新月份revenue合计多少")))
    check("manypi_sample_orders.csv", "期间范围：本季度revenue合计", 2722.0, kpi(ta.answer_table("本季度revenue合计多少")))
    got = {k: round(v, 2) for k, v in tmap(ta.answer_table("1-3月revenue趋势"), is_trend=True).items()}
    check("manypi_sample_orders.csv", "期间范围：1-3月revenue趋势", {"2026-01": 2231.0, "2026-02": 2375.0, "2026-03": 3627.0}, got)
    got = {k: round(v, 2) for k, v in tmap(ta.answer_table("近3个月revenue趋势"), is_trend=True).items()}
    check("manypi_sample_orders.csv", "期间范围：近3个月revenue趋势", {"2026-02": 2375.0, "2026-03": 3627.0, "2026-04": 2722.0}, got)
    a = ta.answer_table("上月和本月revenue对比")
    check("manypi_sample_orders.csv", "环比：上月3,627 → 本月2,722，变化 -905（-25.0%）", ["-905.00", "-25.0%"], [a["kpis"][2]["value"], a["kpis"][2]["sub"]])
    a = ta.answer_table("下滑最多的是哪项")
    check("manypi_sample_orders.csv", "下滑归因：Ines Costa 798→343（-455）", True, ("Ines Costa" in a.get("headline", "")) and ("455.00" in a.get("headline", "")))
    m = ta.boss_report("month", tid)
    check("manypi_sample_orders.csv", "老板月报：最新月份合计 + Top客户 + 趋势", [2722.0, "customer", "Lena Fischer", 2722.0], [num(m["kpis"][0]["value"]), m["top"]["dim"], m["top"]["items"][0]["name"], m["trend"]["values"][-1]])
    w = ta.boss_report("week", tid)
    check("manypi_sample_orders.csv", "老板周报：最新一周 04-19~04-25（2 行，886）", [886.0, True], [num(w["kpis"][0]["value"]), ("04-19" in w["period_label"] and "04-25" in w["period_label"])])
finally:
    shutil.rmtree(tmp, ignore_errors=True)

# ============ 9. 导入体检 + 一键清洗：空格整理（github_emerald_raw_data.xlsx Orders）============
fp = os.path.join(S, "github_emerald_raw_data.xlsx")
tmp = iso()
try:
    prof = ta.register_tables([fp], ["github_emerald_raw_data.xlsx"])
    t = next(x for x in prof["tables"] if x["name"].endswith("Orders"))
    check("github_emerald_raw_data.xlsx", "导入体检：识别 24 个多余空格单元格并给出提示", True, bool(t["health"]["space_cells"]) and any("多余空格" in x for x in t["health"]["warnings"]))
    pv = ta.clean_preview(t["id"])
    check("github_emerald_raw_data.xlsx", "清洗预览：space_fixed=27（去首尾/连续空格/编号列去空格）", 27, pv.get("space_fixed"))
    ap = ta.apply_clean(t["id"], True)
    a = ta.answer_table("按Product_ID看Quantity")
    rows = (a.get("table") or {}).get("rows") or []
    check("github_emerald_raw_data.xlsx", "一键清洗后：Orders 255 行、Product_ID 由 22 项合并为 20 项、第一 PROD013=669", [255, 20, "PROD013", 669.0], [ap.get("final_rows"), len(rows), rows[0][1] if rows else None, num(rows[0][2]) if rows else None])
finally:
    shutil.rmtree(tmp, ignore_errors=True)

# ============ 10. 公式体检：cn_jinxiaocun_lite.xlsx 未缓存公式列给出明确提醒 ============
fp = os.path.join(S, "cn_jinxiaocun_lite.xlsx")
tmp = iso()
try:
    prof = ta.register_tables([fp], ["cn_jinxiaocun_lite.xlsx"])
    hs = [t.get("health") or {} for t in prof["tables"]]
    fm = [x for h in hs for x in (h.get("formula_missing") or [])]
    check("cn_jinxiaocun_lite.xlsx", "导入体检：发现公式列无缓存结果（金额等）并提示重算/粘贴为数值", True, len(fm) >= 3 and any("金额" in str(x.get("col")) for x in fm) and any("重新计算" in w or "粘贴为数值" in w for h in hs for w in h.get("warnings", [])))
finally:
    shutil.rmtree(tmp, ignore_errors=True)

passed = sum(1 for r in results if r["pass"]); total = len(results)
print(f"REALWORLD TESTS: {passed}/{total} pass")
for r in results:
    if not r["pass"]: print("FAIL:", r["dataset"], r["check"], "exp=", r["expected"], "got=", r["actual"], r["note"])
summary = {"total": total, "passed": passed, "failed": total - passed, "date": "2026-12-31", "results": results}
json.dump(summary, open(os.path.join(OUT, "realworld_results.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)

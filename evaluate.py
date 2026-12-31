# -*- coding: utf-8 -*-
"""经营分析 Agent 评测脚本（双算校验）。

做法：
  1) 读 data/golden.json（35 条：12 聚合 + 7 拆分 + 4 排名 + 3 对比 + 3 归因 + 3 追问 + 1 域外拒答 + 1 帮助 + 1 带筛选聚合）
  2) 对每条问题调用 Agent 拿结构化答案（含 spec / facts）
  3) 另起一条独立通路：把 data/*.csv 灌进 SQLite，用 SQL 重新过滤、重算指标、重做归因分解
  4) 逐项比对：① 解析字段是否与 golden 期望一致 ② Agent 数值与 SQL 独立重算是否一致 ③ 追问/拒答是否按护栏走 ④ 归因主拖累是否一致、分解是否闭合
输出：eval/report.json、eval/report.md、eval/report.html
"""
import csv
import json
import os
import sqlite3
import sys
import time
from html import escape

BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE)
from analyst_agent.agent import answer  # noqa: E402

DATA = os.path.join(BASE, "data")
EVAL = os.path.join(BASE, "eval")
os.makedirs(EVAL, exist_ok=True)
TODAY = time.strftime("%Y-%m-%d %H:%M")

PCT_METRICS = {"gross_margin", "net_margin", "on_time_rate", "collected_rate", "budget_achievement"}
INT_METRICS = {"orders", "qty", "customers"}
MONEY_METRICS = {"revenue", "gross_profit", "net_profit", "avg_order", "material_cost", "outsourcing_cost",
                 "labor_cost", "overhead_cost", "expense"}
METRIC_CN = {
    "revenue": "营收", "gross_profit": "毛利", "gross_margin": "毛利率", "net_profit": "净利润", "net_margin": "净利率",
    "budget_achievement": "目标达成率", "orders": "订单数", "qty": "数量", "customers": "客户数", "avg_order": "单均金额",
    "on_time_rate": "按期交付率", "collected_rate": "回款率", "material_cost": "材料成本", "outsourcing_cost": "外协成本",
    "labor_cost": "人工成本", "overhead_cost": "制造费用", "expense": "期间费用",
}


# ======================= 独立通路：CSV → SQLite =======================
def _num(v):
    v = (v or "").strip()
    if v == "":
        return None
    if "." in v:
        return float(v)
    try:
        return int(v)
    except ValueError:
        return float(v)


def build_db():
    conn = sqlite3.connect(":memory:")
    conn.row_factory = sqlite3.Row
    conn.execute("""CREATE TABLE orders(
        order_id TEXT, order_date TEXT, month TEXT, quarter TEXT, customer TEXT, customer_type TEXT,
        product_category TEXT, salesperson TEXT, region TEXT, qty INTEGER, unit_price REAL, revenue REAL,
        material_cost REAL, outsourcing_cost REAL, labor_cost REAL, overhead_cost REAL, gross_profit REAL,
        on_time INTEGER, payment_status TEXT)""")
    conn.execute("CREATE TABLE expenses(month TEXT, admin_expense REAL, selling_expense REAL, rd_expense REAL, finance_expense REAL, total_expense REAL)")
    conn.execute("CREATE TABLE budget(month TEXT, revenue_target REAL)")
    with open(os.path.join(DATA, "orders.csv"), encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            conn.execute("INSERT INTO orders VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)", (
                r["order_id"], r["order_date"], r["month"], r["quarter"], r["customer"], r["customer_type"],
                r["product_category"], r["salesperson"], r["region"], _num(r["qty"]), _num(r["unit_price"]),
                _num(r["revenue"]), _num(r["material_cost"]), _num(r["outsourcing_cost"]), _num(r["labor_cost"]),
                _num(r["overhead_cost"]), _num(r["gross_profit"]), _num(r["on_time"]), r["payment_status"]))
    with open(os.path.join(DATA, "expenses.csv"), encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            conn.execute("INSERT INTO expenses VALUES(?,?,?,?,?,?)", (
                r["month"], _num(r["admin_expense"]), _num(r["selling_expense"]), _num(r["rd_expense"]),
                _num(r["finance_expense"]), _num(r["total_expense"])))
    with open(os.path.join(DATA, "budget.csv"), encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            conn.execute("INSERT INTO budget VALUES(?,?)", (r["month"], _num(r["revenue_target"])))
    return conn


def expand_period(tok):
    kind = tok[0]
    if kind == "Y":
        y = int(tok[1:])
        return [f"{y}-{m:02d}" for m in range(1, 13)]
    if kind == "Q":
        y, q = int(tok[1:5]), int(tok[6])
        return [f"{y}-{m:02d}" for m in range((q - 1) * 3 + 1, q * 3 + 1)]
    if kind == "M":
        return [tok[1:]]
    raise ValueError(tok)


def _where(months, filters):
    w = "month IN (%s)" % ",".join("?" * len(months))
    p = list(months)
    for k, vs in (filters or {}).items():
        w += " AND %s IN (%s)" % (k, ",".join("?" * len(vs)))
        p += list(vs)
    return w, p


def sql_rows(conn, months, filters):
    w, p = _where(months, filters)
    return [dict(r) for r in conn.execute(f"SELECT * FROM orders WHERE {w}", p)]


def sql_exp(conn, months):
    w, p = _where(months, {})
    return float(conn.execute(f"SELECT COALESCE(SUM(total_expense),0) s FROM expenses WHERE {w}", p).fetchone()["s"])


def sql_budget(conn, months):
    w, p = _where(months, {})
    return float(conn.execute(f"SELECT COALESCE(SUM(revenue_target),0) s FROM budget WHERE {w}", p).fetchone()["s"])


def sql_scalar(conn, rows, months, metric):
    """在 SQL 取出的明细行上，按独立公式重算指标。"""
    n = len(rows)
    rev = sum(r["revenue"] for r in rows)
    gp = sum(r["gross_profit"] for r in rows)
    if metric == "revenue":
        return rev
    if metric == "gross_profit":
        return gp
    if metric == "gross_margin":
        return gp / rev if rev else None
    if metric == "orders":
        return n
    if metric == "qty":
        return sum(r["qty"] for r in rows)
    if metric == "customers":
        return len({r["customer"] for r in rows})
    if metric == "avg_order":
        return rev / n if n else None
    if metric == "on_time_rate":
        return sum(r["on_time"] for r in rows) / n if n else None
    if metric == "collected_rate":
        return sum(r["revenue"] for r in rows if r["payment_status"] == "已回款") / rev if rev else None
    if metric in ("material_cost", "outsourcing_cost", "labor_cost", "overhead_cost"):
        return sum(r[metric] for r in rows)
    exp = sql_exp(conn, months)
    if metric == "expense":
        return exp
    if metric == "net_profit":
        return gp - exp
    if metric == "net_margin":
        return (gp - exp) / rev if rev else None
    if metric == "budget_achievement":
        tgt = sql_budget(conn, months)
        return rev / tgt if tgt else None
    raise ValueError(metric)


def sql_groups_v(conn, rows, months, dim, metric):
    if dim == "month":
        keys, keyfn = list(months), (lambda r: r["month"])
    elif dim == "quarter":
        keys = []
        for m in months:
            q = f"{m[:4]}Q{(int(m[5:7]) - 1) // 3 + 1}"
            if q not in keys:
                keys.append(q)
        keyfn = lambda r: r["quarter"]
    else:
        keys, keyfn = sorted({r[dim] for r in rows}), (lambda r: r[dim])
    out = {}
    for k in keys:
        g = [r for r in rows if keyfn(r) == k]
        if dim == "month":
            ms = [k]
        elif dim == "quarter":
            y, q = int(k[:4]), int(k[-1])
            ms = [f"{y}-{mm:02d}" for mm in range((q - 1) * 3 + 1, q * 3 + 1)]
        else:
            ms = months
        out[k] = sql_scalar(conn, g, ms, metric)
    return out


def tol_for(metric):
    if metric in PCT_METRICS:
        return 1e-6
    return 0.02  # 金额/整数保留两位小数，允许 2 分


def close(a, b, tol):
    if a is None or b is None:
        return a is None and b is None
    return abs(a - b) <= tol


# ======================= 口语改写抽查（自拟，非盲测） =======================
HELDOUT = [
    {"id": "H01", "question": "今年销售额是多少", "type": "aggregate", "metric": "revenue", "period": "Y2026", "dim": None, "filters": {}},
    {"id": "H02", "question": "2026年前三季度营收", "type": "aggregate", "metric": "revenue", "period": "Q2026Q1-3", "dim": None, "filters": {}},
    {"id": "H03", "question": "最近6个月的营收", "type": "aggregate", "metric": "revenue", "period": "Q2026H2", "dim": None, "filters": {}},
    {"id": "H04", "question": "华南区域今年毛利率", "type": "aggregate", "metric": "gross_margin", "period": "Y2026", "dim": None, "filters": {"region": ["华南"]}},
    {"id": "H05", "question": "2026年下半年营收", "type": "aggregate", "metric": "revenue", "period": "Q2026H2", "dim": None, "filters": {}},
    {"id": "H06", "question": "去年的按期交付率是多少", "type": "aggregate", "metric": "on_time_rate", "period": "Y2025", "dim": None, "filters": {}},
    {"id": "H07", "question": "Top3销售员毛利率", "type": "rank", "metric": "gross_margin", "period": "Y2026", "dim": "salesperson", "top_n": 3, "asc": False, "filters": {}},
    {"id": "H08", "question": "为什么12月毛利率下降", "type": "diagnose", "metric": "gross_margin", "period": "M2026-12", "base_period": "M2026-11", "dim": None, "filters": {}},
    {"id": "H09", "question": "毛利率环比", "type": "clarify"},
    {"id": "H10", "question": "今年外协成本", "type": "aggregate", "metric": "outsourcing_cost", "period": "Y2026", "dim": None, "filters": {}},
    {"id": "H11", "question": "各产品类别毛利", "type": "breakdown", "metric": "gross_profit", "period": "Y2026", "dim": "product_category", "filters": {}},
    {"id": "H12", "question": "各客户的回款率", "type": "breakdown", "metric": "collected_rate", "period": "Y2026", "dim": "customer", "filters": {}},
]
_PERIOD_ALIAS = {"Q2026Q1-3": "前三季度", "Q2026H2": "下半年"}


def _expand_heldout(tok):
    if tok == "Q2026Q1-3":
        return [f"2026-{m:02d}" for m in range(1, 10)]
    if tok == "Q2026H2":
        return [f"2026-{m:02d}" for m in range(7, 13)]
    return expand_period(tok)


def run_heldout():
    out = []
    for h in HELDOUT:
        ans = answer(h["question"])
        checks = []
        if h["type"] in ("clarify", "unsupported", "help"):
            ok = ans.get("type") == h["type"] and ans.get("ready") is False
            checks.append({"name": "type/ready", "ok": ok, "got": f"{ans.get('type')}/{ans.get('ready')}"})
        else:
            spec = ans.get("spec") or {}
            exp = {"intent": h["type"], "metric": h["metric"], "months": _expand_heldout(h["period"]), "dim": h["dim"], "filters": h["filters"]}
            if "base_period" in h:
                exp["base_months"] = _expand_heldout(h["base_period"])
            if "top_n" in h:
                exp["top_n"] = h["top_n"]
                exp["sort_asc"] = bool(h.get("asc", False))
            for k, v in exp.items():
                checks.append({"name": k, "ok": spec.get(k) == v, "got": str(spec.get(k))[:60], "expect": str(v)[:60]})
            checks.append({"name": "ready", "ok": ans.get("ready") is True, "got": ans.get("ready")})
        passed = all(c["ok"] for c in checks)
        out.append({"id": h["id"], "question": h["question"], "passed": passed, "got_type": ans.get("type"),
                    "headline": ans.get("headline", ""), "checks": [c for c in checks if not c["ok"]]})
    ok_n = sum(1 for x in out if x["passed"])
    return {"total": len(out), "ok": ok_n, "rate": round(ok_n / len(out) * 100, 2), "cases": out}


# ======================= 评测主流程 =======================
def run():
    with open(os.path.join(DATA, "golden.json"), encoding="utf-8") as f:
        golden = json.load(f)
    conn = build_db()
    t0 = time.time()
    results = []
    parse_fields = {"total": 0, "ok": 0}
    numeric = {"total": 0, "ok": 0}
    guard = {"total": 0, "ok": 0}
    diag = {"total": 0, "ok": 0}

    for c in golden["cases"]:
        ans = answer(c["question"])
        r = {"id": c["id"], "question": c["question"], "expect_type": c["expect_type"],
             "got_type": ans.get("type"), "ready": ans.get("ready"),
             "headline": ans.get("headline", ""), "checks": [], "num_checks": [], "passed": False, "notes": []}

        if c["expect_type"] in ("clarify", "unsupported", "help"):
            guard["total"] += 1
            ok = (ans.get("type") == c["expect_type"]) and (ans.get("ready") is False)
            r["checks"].append({"name": "type", "expect": c["expect_type"], "got": ans.get("type"), "ok": ans.get("type") == c["expect_type"]})
            r["checks"].append({"name": "ready", "expect": False, "got": ans.get("ready"), "ok": ans.get("ready") is False})
            if ok:
                guard["ok"] += 1
                r["passed"] = True
            r["notes"].append(c.get("why", ""))
            results.append(r)
            continue

        # ---------- 1) 解析字段比对 ----------
        spec = ans.get("spec") or {}
        months = expand_period(c["period"])
        expect_fields = {
            "intent": c["intent"], "metric": c["metric"], "months": months,
            "dim": c.get("dim"), "filters": c.get("filters") or {},
        }
        if c["intent"] == "rank":
            expect_fields["top_n"] = c.get("top_n")
            expect_fields["sort_asc"] = bool(c.get("asc", False))
        if c.get("base_period"):
            expect_fields["base_months"] = expand_period(c["base_period"])
        all_parse_ok = True
        for k, ev in expect_fields.items():
            gv = spec.get(k)
            ok = (gv == ev)
            parse_fields["total"] += 1
            if ok:
                parse_fields["ok"] += 1
            else:
                all_parse_ok = False
            r["checks"].append({"name": k, "expect": ev, "got": gv, "ok": ok})

        # ---------- 2) 数值双算 ----------
        facts = ans.get("facts") or {}
        tol = tol_for(c["metric"])
        num_all_ok = True

        def add_num(name, exp, got, t):
            nonlocal num_all_ok
            ok = close(got, exp, t)
            numeric["total"] += 1
            if ok:
                numeric["ok"] += 1
            else:
                num_all_ok = False
            r["num_checks"].append({"name": name, "expect": exp, "got": got, "ok": ok})

        rows = sql_rows(conn, months, c.get("filters") or {})

        if c["intent"] == "aggregate":
            exp = sql_scalar(conn, rows, months, c["metric"])
            add_num(METRIC_CN[c["metric"]], exp, facts.get("value"), tol)

        elif c["intent"] == "breakdown":
            exp_g = sql_groups_v(conn, rows, months, c["dim"], c["metric"])
            got_g = {g["key"]: g["value"] for g in facts.get("groups", [])}
            if set(exp_g.keys()) != set(got_g.keys()):
                r["notes"].append(f"分组键不一致：SQL={sorted(exp_g)} vs Agent={sorted(got_g)}")
                num_all_ok = False
                numeric["total"] += 2
            for k, ev in exp_g.items():
                add_num(f"{k}", ev, got_g.get(k), tol)

        elif c["intent"] == "rank":
            exp_g = sql_groups_v(conn, rows, months, c["dim"], c["metric"])
            exp_sorted = sorted(exp_g.items(), key=lambda kv: kv[1], reverse=not c.get("asc", False))[:c["top_n"]]
            got_picked = [(g["key"], g["value"]) for g in facts.get("picked", [])]
            add_num("top_n 数量", float(len(exp_sorted)), float(len(got_picked)), 0)
            for i, (k, v) in enumerate(exp_sorted):
                if i < len(got_picked):
                    add_num(f"第{i + 1}名·{k}", v, got_picked[i][1] if got_picked[i][0] == k else -9e9, tol)
                else:
                    num_all_ok = False
                    numeric["total"] += 1

        elif c["intent"] == "compare":
            bmonths = expand_period(c["base_period"])
            brows = sql_rows(conn, bmonths, c.get("filters") or {})
            exp_cur = sql_scalar(conn, rows, months, c["metric"])
            exp_base = sql_scalar(conn, brows, bmonths, c["metric"])
            add_num(f"本期 {c['metric']}", exp_cur, facts.get("cur"), tol)
            add_num(f"基期 {c['metric']}", exp_base, facts.get("base"), tol)

        elif c["intent"] == "diagnose":
            bmonths = expand_period(c["base_period"])
            brows = sql_rows(conn, bmonths, c.get("filters") or {})
            metric = c["metric"]
            dim = c.get("primary_dim", "product_category")
            keys = sorted({x[dim] for x in rows} | {x[dim] for x in brows})
            if metric == "gross_margin":
                r1, g1 = sum(x["revenue"] for x in brows), sum(x["gross_profit"] for x in brows)
                r2, g2 = sum(x["revenue"] for x in rows), sum(x["gross_profit"] for x in rows)
                m1, m2 = g1 / r1, g2 / r2
                delta = (m2 - m1) * 100
                exp_members = {}
                for k in keys:
                    b = [x for x in brows if x[dim] == k]
                    u = [x for x in rows if x[dim] == k]
                    rb, ru = sum(x["revenue"] for x in b), sum(x["revenue"] for x in u)
                    w1, w2 = rb / r1, ru / r2
                    mm1 = sum(x["gross_profit"] for x in b) / rb if rb else 0
                    mm2 = sum(x["gross_profit"] for x in u) / ru if ru else 0
                    exp_members[k] = (w2 * mm2 - w1 * mm1) * 100
                t = 0.01
            else:  # revenue
                v1, v2 = sum(x["revenue"] for x in brows), sum(x["revenue"] for x in rows)
                m1, m2, delta = v1, v2, v2 - v1
                exp_members = {}
                for k in keys:
                    rb = sum(x["revenue"] for x in brows if x[dim] == k)
                    ru = sum(x["revenue"] for x in rows if x[dim] == k)
                    exp_members[k] = ru - rb
                t = 0.02
            exp_delta = delta
            got_delta = facts.get("delta")
            add_num("整体变动", exp_delta, got_delta, t)
            add_num("基期值", m1, facts.get("v1"), 0.02 if metric == "revenue" else 1e-6)
            add_num("当期值", m2, facts.get("v2"), 0.02 if metric == "revenue" else 1e-6)
            got_members = {x["key"]: x["contrib"] for x in facts.get("primary", [])}
            if set(got_members) != set(exp_members):
                r["notes"].append(f"归因成员不一致：SQL={sorted(exp_members)} vs Agent={sorted(got_members)}")
                num_all_ok = False
                numeric["total"] += 2
            for k, ev in exp_members.items():
                add_num(f"贡献·{k}", ev, got_members.get(k), t)
            # 闭合校验
            closure_ok = abs(sum(got_members.values()) - got_delta) <= 0.02
            add_num("分解闭合(Σ贡献=整体变动)", float(sum(got_members.values())), float(got_delta), 0.02)
            # 主拖累一致（最小贡献成员）
            exp_worst = min(exp_members.items(), key=lambda kv: kv[1])[0]
            got_worst = (sorted(facts.get("primary", []), key=lambda x: x["contrib"]) or [{"key": None}])[0]["key"]
            worst_ok = (exp_worst == got_worst)
            r["checks"].append({"name": "主拖累成员", "expect": exp_worst, "got": got_worst, "ok": worst_ok})
            parse_fields["total"] += 1
            if worst_ok:
                parse_fields["ok"] += 1
            diag["total"] += 1
            if all_parse_ok and num_all_ok and worst_ok and closure_ok:
                diag["ok"] += 1

        # ---------- 3) 汇总 ----------
        types_ok = (ans.get("type") == c["intent"]) and (ans.get("ready") is True)
        r["checks"].append({"name": "type", "expect": c["intent"], "got": ans.get("type"), "ok": ans.get("type") == c["intent"]})
        r["passed"] = bool(all_parse_ok and num_all_ok and types_ok)
        if not types_ok:
            r["notes"].append(f"type/ready 不符：got type={ans.get('type')} ready={ans.get('ready')}")
        results.append(r)

    elapsed = round(time.time() - t0, 2)
    total = len(results)
    passed = sum(1 for r in results if r["passed"])
    heldout = run_heldout()
    summary = {
        "total_cases": total,
        "passed_cases": passed,
        "overall_pass_rate": round(passed / total * 100, 2),
        "parse_field_accuracy": round(parse_fields["ok"] / parse_fields["total"] * 100, 2),
        "parse_fields": parse_fields,
        "numeric_consistency": round(numeric["ok"] / numeric["total"] * 100, 2),
        "numeric_checks": numeric,
        "guardrail_accuracy": round(guard["ok"] / guard["total"] * 100, 2),
        "guardrail": guard,
        "diagnose_accuracy": round(diag["ok"] / diag["total"] * 100, 2),
        "diagnose": diag,
        "heldout": {"total": heldout["total"], "ok": heldout["ok"], "rate": heldout["rate"]},
        "elapsed_sec": elapsed,
        "date": TODAY,
    }
    report = {"summary": summary, "results": results, "heldout": heldout}
    with open(os.path.join(EVAL, "report.json"), "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    write_md(report)
    write_html(report)
    return report


# ======================= 报告输出 =======================
def _fmtv(v):
    if isinstance(v, float):
        return f"{v:,.4f}".rstrip("0").rstrip(".") if abs(v) < 1 else f"{v:,.2f}"
    return str(v)


def _case_result_cn(r):
    return "通过" if r["passed"] else "未通过"


def write_md(report):
    s = report["summary"]
    lines = [
        "# 经营分析 Agent · 评测报告（双算校验）",
        "",
        f"- 评测时间：{s['date']}，耗时 {s['elapsed_sec']}s",
        f"- 用例总数：**{s['total_cases']}**，全部通过：**{s['passed_cases']}**（{s['overall_pass_rate']}%）",
        f"- 解析字段准确率：**{s['parse_field_accuracy']}%**（{s['parse_fields']['ok']}/{s['parse_fields']['total']}）",
        f"- 数值双算一致率：**{s['numeric_consistency']}%**（{s['numeric_checks']['ok']}/{s['numeric_checks']['total']}，Agent 数值 vs SQLite 独立重算）",
        f"- 追问/拒答护栏准确率：**{s['guardrail_accuracy']}%**（{s['guardrail']['ok']}/{s['guardrail']['total']}）",
        f"- 归因准确率：**{s['diagnose_accuracy']}%**（{s['diagnose']['ok']}/{s['diagnose']['total']}，含主拖累一致 + 分解闭合）",
        "",
        "## 逐条结果",
        "",
        "| 用例 | 问题 | 期望类型 | 实际类型 | 结果 | 说明 |",
        "|---|---|---|---|---|---|",
    ]
    for r in report["results"]:
        bad = [c["name"] for c in r["checks"] if not c["ok"]] + [c["name"] for c in r["num_checks"] if not c["ok"]]
        note = ("；".join(r["notes"]) if r["notes"] else "") + ((" 未过项：" + ", ".join(bad)) if bad else "")
        lines.append(f"| {r['id']} | {r['question']} | {r['expect_type']} | {r['got_type']} | {_case_result_cn(r)} | {note[:120]} |")
    lines += [
        "",
        "## 口语改写抽查（作者自拟，非盲测）",
        "",
        f"- 通过：**{report['summary']['heldout']['ok']}/{report['summary']['heldout']['total']}**（{report['summary']['heldout']['rate']}%），只核对解析字段与回答类型，不重复算数",
        "",
        "| 编号 | 问题 | 结果 | 实际类型 | 未过项 |",
        "|---|---|---|---|---|",
    ]
    for h in report.get("heldout", {}).get("cases", []):
        bad = ", ".join(f"{c['name']}(期望 {c.get('expect')} 实际 {c.get('got')})" for c in h["checks"] if not c["ok"])
        lines.append(f"| {h['id']} | {h['question']} | {'通过' if h['passed'] else '未通过'} | {h['got_type']} | {bad} |")
    lines += [
        "",
        "## 方法与边界",
        "",
        "- 双算校验：Agent 内部用 Python 过滤+聚合；评测脚本把同一批 CSV 灌进 SQLite 用 SQL 重新过滤，再按公式独立重算，两边一致才算对。",
        "- 解析字段比对：intent / metric / months / dim / filters / top_n / sort_asc / base_months 与 golden.json 期望逐项比对。",
        "- 归因三条：整体变动一致、各成员贡献一致、Σ成员贡献 = 整体变动（误差 ≤0.02），且主拖累成员一致。",
        "- 数据为示例经营数据（seed 固定可复现），用于演示 FDE 交付方法与评测方法，不代表真实企业。",
        "- 规则解析只覆盖 golden 与界面样例覆盖的问法；换说法（口语、省略、错别字）可能解析失败，这是规则版的边界，接 LLM 做函数调用可扩展。",
    ]
    with open(os.path.join(EVAL, "report.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def write_html(report):
    s = report["summary"]
    cards = [
        ("用例全部通过", f"{s['passed_cases']} / {s['total_cases']}", f"{s['overall_pass_rate']}%", "ok"),
        ("解析字段准确率", f"{s['parse_field_accuracy']}%", f"{s['parse_fields']['ok']}/{s['parse_fields']['total']} 字段", "ok"),
        ("数值双算一致率", f"{s['numeric_consistency']}%", f"{s['numeric_checks']['ok']}/{s['numeric_checks']['total']} 项（vs SQLite 独立重算）", "ok"),
        ("追问/拒答护栏", f"{s['guardrail_accuracy']}%", f"{s['guardrail']['ok']}/{s['guardrail']['total']} 条", "ok"),
        ("归因准确率", f"{s['diagnose_accuracy']}%", f"{s['diagnose']['ok']}/{s['diagnose']['total']} 条（含闭合校验）", "ok"),
    ]
    card_html = "".join(
        f'<div class="card"><div class="l">{escape(t)}</div><div class="v">{escape(v)}</div><div class="s">{escape(sub)}</div></div>'
        for t, v, sub, _ in cards
    )
    rows = []
    for r in report["results"]:
        bad = [c["name"] for c in r["checks"] if not c["ok"]] + [c["name"] for c in r["num_checks"] if not c["ok"]]
        note = "；".join(r["notes"]) if r["notes"] else ""
        if bad:
            note = (note + " 未过项：" + ", ".join(bad)).strip()
        pill = '<span class="pill ok">通过</span>' if r["passed"] else '<span class="pill bad">未通过</span>'
        rows.append(
            f'<tr><td class="mono">{r["id"]}</td><td>{escape(r["question"])}</td><td class="mono">{escape(str(r["expect_type"]))}</td>'
            f'<td class="mono">{escape(str(r["got_type"]))}</td><td>{pill}</td><td class="note">{escape(note)}</td></tr>'
        )
    ho = report.get("heldout", {})
    hrows = []
    for x in ho.get("cases", []):
        hp = '<span class="pill ok">通过</span>' if x["passed"] else '<span class="pill bad">未通过</span>'
        hrows.append(
            f'<tr><td class="mono">{escape(x["id"])}</td><td>{escape(x["question"])}</td><td class="mono">{escape(str(x["got_type"]))}</td>'
            f'<td>{hp}</td><td class="note">{escape("; ".join(c["name"] for c in x["checks"] if not c["ok"]))}</td></tr>'
        )
    heldout_html = (
        '<div class="box">'
        f'<h2>口语改写抽查（作者自拟，非盲测）：{ho.get("ok", 0)} / {ho.get("total", 0)} 通过（{ho.get("rate", 0)}%）</h2>'
        '<table><thead><tr><th>编号</th><th>问题</th><th>实际类型</th><th>结果</th><th>未过项</th></tr></thead>'
        f'<tbody>{"".join(hrows)}</tbody></table></div>'
    )
    html_doc = f"""<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>经营分析 Agent · 评测报告</title>
<style>
  body{{margin:0;background:#f4f6fb;color:#0f172a;font-family:"Microsoft YaHei","PingFang SC",system-ui,sans-serif;line-height:1.6}}
  .wrap{{max-width:1160px;margin:0 auto;padding:26px 22px 40px}}
  h1{{margin:0 0 4px;font-size:22px}} .sub{{color:#64748b;font-size:13px;margin-bottom:16px}}
  .cards{{display:grid;grid-template-columns:repeat(5,1fr);gap:10px;margin-bottom:16px}}
  .card{{background:#fff;border:1px solid #e6eaf2;border-radius:14px;padding:14px 16px;box-shadow:0 8px 24px rgba(15,23,42,.05)}}
  .card .l{{font-size:12.5px;color:#64748b}} .card .v{{font-size:24px;font-weight:700;color:#1d4ed8;margin:2px 0}}
  .card .s{{font-size:12px;color:#64748b}}
  .box{{background:#fff;border:1px solid #e6eaf2;border-radius:14px;padding:16px 18px;box-shadow:0 8px 24px rgba(15,23,42,.05);margin-bottom:16px}}
  table{{width:100%;border-collapse:collapse;font-size:13px}}
  th{{text-align:left;color:#475569;background:#f8fafc;padding:8px 10px;border-bottom:1px solid #e6eaf2;white-space:nowrap}}
  td{{padding:7px 10px;border-bottom:1px solid #f1f4f9;vertical-align:top}}
  tr:last-child td{{border-bottom:0}}
  .mono{{font-family:Consolas,ui-monospace,monospace;font-size:12.5px;white-space:nowrap}}
  .note{{color:#64748b;font-size:12.5px}}
  .pill{{display:inline-block;border-radius:999px;padding:1px 9px;font-size:12px;font-weight:600;white-space:nowrap}}
  .pill.ok{{background:#dcfce7;color:#15803d}} .pill.bad{{background:#fee2e2;color:#b91c1c}}
  h2{{font-size:15px;margin:0 0 10px}}
  ul{{margin:0;padding-left:18px}} li{{margin:4px 0}}
  @media(max-width:900px){{.cards{{grid-template-columns:repeat(2,1fr)}}}}
</style></head><body><div class="wrap">
  <h1>知秋 · 经营分析 Agent · 评测报告（双算校验）</h1>
  <div class="sub">知秋 · 示例经营数据 · 2026 年 1–12 月 · 评测时间 {escape(s['date'])} · 耗时 {s['elapsed_sec']}s</div>
  <div class="cards">{card_html}</div>
  <div class="box">
    <h2>逐条结果（{s['total_cases']} 条）</h2>
    <table><thead><tr><th>用例</th><th>问题</th><th>期望类型</th><th>实际类型</th><th>结果</th><th>说明</th></tr></thead>
    <tbody>{''.join(rows)}</tbody></table>
  </div>
  {heldout_html}
  <div class="box">
    <h2>方法</h2>
    <ul>
      <li><b>双算校验：</b>Agent 走「语义层 → 规则解析 → Python 计算引擎」；评测脚本把同一批 CSV 灌进 SQLite，用 SQL 重新过滤并按公式独立重算，两边一致才算对。</li>
      <li><b>解析字段：</b>intent / metric / months / dim / filters / top_n / sort_asc / base_months 与 golden.json 逐项比对。</li>
      <li><b>归因三条：</b>整体变动一致、各成员贡献一致、Σ成员贡献 = 整体变动（误差 ≤0.02）、主拖累成员一致。</li>
    </ul>
  </div>
  <div class="box">
    <h2>边界与局限（如实说明）</h2>
    <ul>
      <li>本案例用的是<b>模拟经营数据</b>（data/gen_data.py，seed 固定可复现），不是真实企业数据；它验证的是 FDE 交付链路和方法，不代表真实企业结论。</li>
      <li>规则解析只覆盖 golden 与页面样例覆盖的问法；换口语/省略/错别字可能解析失败——这是规则版的边界，把 parse() 换成 LLM 函数调用即可扩展，引擎不变。</li>
      <li>归因只做了「产品类别」为主 + 区域/客户类型/销售员的辅助提示；没有做交互效应模型、时间序列分解（趋势/季节性）和预测。</li>
      <li>「时间词无年份默认 2026 年」是写死的（语义层 TODAY=2026-12-30），跨年复用要改 semantic.py 的常量。</li>
    </ul>
  </div>
</div></body></html>"""
    with open(os.path.join(EVAL, "report.html"), "w", encoding="utf-8") as f:
        f.write(html_doc)


if __name__ == "__main__":
    rep = run()
    s = rep["summary"]
    print("========== 评测汇总 ==========")
    for k in ("total_cases", "passed_cases", "overall_pass_rate", "parse_field_accuracy", "numeric_consistency",
              "guardrail_accuracy", "diagnose_accuracy", "elapsed_sec"):
        print(f"{k}: {s[k]}")
    print("\n未通过用例：")
    bad = [r for r in rep["results"] if not r["passed"]]
    if not bad:
        print("  （无）")
    for r in bad:
        print(f"  {r['id']} {r['question']} | got_type={r['got_type']} ready={r['ready']}")
        for c in r["checks"] + r["num_checks"]:
            if not c["ok"]:
                print(f"      ✗ {c['name']}: expect={_fmtv(c['expect'])} got={_fmtv(c['got'])}")
        for n in r["notes"]:
            print(f"      note: {n}")

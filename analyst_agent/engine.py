# -*- coding: utf-8 -*-
"""查询执行引擎：过滤 → 聚合 / 分组 / 排名 / 对比 / 归因。"""
from .semantic import METRICS, DIMS


def _sum(rows, key):
    return round(sum(r[key] for r in rows), 2)


def rows_for(orders, months, filters=None):
    ms = set(months)
    filters = filters or {}
    out = []
    for r in orders:
        if r["month"] not in ms:
            continue
        ok = True
        for k, vals in filters.items():
            if r.get(k) not in vals:
                ok = False
                break
        if ok:
            out.append(r)
    return out


def metric_value(rows, months, metric, data):
    rev = _sum(rows, "revenue")
    gp = _sum(rows, "gross_profit")
    n = len(rows)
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
        paid = _sum([r for r in rows if r["payment_status"] == "已回款"], "revenue")
        return paid / rev if rev else None
    if metric in ("material_cost", "outsourcing_cost", "labor_cost", "overhead_cost"):
        return _sum(rows, metric)
    exp = round(sum(data["expenses"].get(m, {}).get("total_expense", 0.0) for m in months), 2)
    if metric == "expense":
        return exp
    if metric == "net_profit":
        return round(gp - exp, 2)
    if metric == "net_margin":
        return (gp - exp) / rev if rev else None
    if metric == "budget_achievement":
        target = round(sum(data["budget"].get(m, 0.0) for m in months), 2)
        return rev / target if target else None
    return None


def _quarter_of(m):
    y, mm = map(int, m.split("-"))
    return f"{y}Q{(mm - 1) // 3 + 1}"


def breakdown(rows, period, dim, metric, data):
    months = period["months"]
    if dim == "month":
        keys = months
        group_fn = lambda k: [r for r in rows if r["month"] == k]
        group_months = lambda k: [k]
    elif dim == "quarter":
        keys = []
        for m in months:
            q = _quarter_of(m)
            if q not in keys:
                keys.append(q)
        group_fn = lambda k: [r for r in rows if r["quarter"] == k]
        group_months = lambda k: [m for m in months if _quarter_of(m) == k]
    else:
        keys = sorted({r[dim] for r in rows})
        group_fn = lambda k: [r for r in rows if r[dim] == k]
        group_months = lambda k: months
    out = []
    for k in keys:
        g = group_fn(k)
        out.append({
            "key": k,
            "value": metric_value(g, group_months(k), metric, data),
            "revenue": _sum(g, "revenue"),
            "orders": len(g),
        })
    return out


def rank(rows, period, dim, metric, data, top_n, asc=False):
    groups = [g for g in breakdown(rows, period, dim, metric, data) if g["value"] is not None]
    groups.sort(key=lambda x: x["value"], reverse=not asc)
    return groups[:top_n], groups


def _gm_parts(rows):
    rev = _sum(rows, "revenue")
    gp = _sum(rows, "gross_profit")
    return rev, gp, (gp / rev if rev else 0.0)


def _rev(rows):
    return _sum(rows, "revenue")


def _member_decomp(base, cur, dim, metric):
    """按维度拆到成员，返回每个成员对整体指标变动的贡献。"""
    keys = sorted({r[dim] for r in base} | {r[dim] for r in cur})
    out = []
    if metric == "gross_margin":
        r1, _, _ = _gm_parts(base)
        r2, _, _ = _gm_parts(cur)
        for k in keys:
            rb = [r for r in base if r[dim] == k]
            rc = [r for r in cur if r[dim] == k]
            rb_rev, rb_gp = _sum(rb, "revenue"), _sum(rb, "gross_profit")
            rc_rev, rc_gp = _sum(rc, "revenue"), _sum(rc, "gross_profit")
            w1 = rb_rev / r1 if r1 else 0.0
            w2 = rc_rev / r2 if r2 else 0.0
            m1 = rb_gp / rb_rev if rb_rev else 0.0
            m2 = rc_gp / rc_rev if rc_rev else 0.0
            contrib_pp = (w2 * m2 - w1 * m1) * 100
            out.append({"key": k, "w1": w1, "w2": w2, "v1": m1, "v2": m2,
                        "contrib": contrib_pp, "contrib_fmt": "pp",
                        "rev1": rb_rev, "rev2": rc_rev})
    elif metric == "revenue":
        r1, r2 = _rev(base), _rev(cur)
        for k in keys:
            rb = [r for r in base if r[dim] == k]
            rc = [r for r in cur if r[dim] == k]
            a, b = _sum(rb, "revenue"), _sum(rc, "revenue")
            out.append({"key": k, "w1": a / r1 if r1 else 0.0, "w2": b / r2 if r2 else 0.0,
                        "v1": a, "v2": b, "contrib": round(b - a, 2), "contrib_fmt": "money",
                        "rev1": a, "rev2": b})
    else:
        raise ValueError("diagnose only supports gross_margin / revenue")
    out.sort(key=lambda x: x["contrib"])
    return out


def diagnose(base_rows, cur_rows, metric, dims=("product_category", "region", "customer_type", "salesperson")):
    """返回：整体变动、主拆分维度（优先产品类别）的成员贡献、其他维度最负成员。"""
    if metric == "gross_margin":
        r1, g1, m1 = _gm_parts(base_rows)
        r2, g2, m2 = _gm_parts(cur_rows)
        delta = (m2 - m1) * 100.0  # 百分点
    else:
        v1, v2 = _rev(base_rows), _rev(cur_rows)
        m1, m2, delta = v1, v2, round(v2 - v1, 2)
    decomps = {}
    for dim in dims:
        decomps[dim] = _member_decomp(base_rows, cur_rows, dim, metric)
    # 主拆分维度：优先产品类别
    primary = "product_category" if "product_category" in decomps else dims[0]
    others = []
    for dim in dims:
        if dim == primary:
            continue
        mem = decomps[dim]
        if mem:
            worst = mem[0]
            if (worst["contrib"] < 0 < delta) or (worst["contrib"] > 0 > delta):
                others.append({"dim": dim, "member": worst["key"], "contrib_pp": worst["contrib"]})
    return {
        "metric": metric,
        "v1": m1, "v2": m2, "delta": delta,
        "primary_dim": primary,
        "primary_rows": decomps[primary],
        "decomps": decomps,
        "others": others,
    }

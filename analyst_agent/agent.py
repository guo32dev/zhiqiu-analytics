# -*- coding: utf-8 -*-
"""经营分析 Agent 主流程：问题 → 规格 → 执行 → 结构化答案（文字+指标+图表+表格+口径+建议）。"""
from .semantic import METRICS, DIMS, load_data, load_meta, TODAY, CUR_YEAR
from .parser import parse, shift_period
from . import engine as eng

DATA_CACHE = {"data": None}


def get_data():
    if DATA_CACHE["data"] is None:
        DATA_CACHE["data"] = load_data()
    return DATA_CACHE["data"]


def fmt(metric, v):
    if v is None:
        return "—"
    kind = METRICS[metric]["fmt"] if metric in METRICS else "float"
    if kind == "pct":
        return f"{v * 100:.2f}%"
    if kind == "int":
        return f"{int(round(v)):,}"
    if kind == "money":
        return f"{v / 10000:,.2f} 万元" if abs(v) >= 10000 else f"{v:,.2f} 元"
    return f"{v:,.2f}"


def _safe_div(a, b):
    return a / b if b else None


def _delta_text(metric, cur, base):
    kind = METRICS[metric]["fmt"]
    if cur is None or base is None:
        return "—"
    if kind == "pct":
        pp = (cur - base) * 100
        return f"{'+' if pp >= 0 else ''}{pp:.2f} 个百分点"
    if kind == "money":
        d = cur - base
        p = _safe_div(d, base)
        s = f"{'+' if d >= 0 else '-'}{fmt(metric, abs(d))}"
        if p is not None:
            s += f"（{'+' if p >= 0 else ''}{p * 100:.2f}%）"
        return s
    d = cur - base
    p = _safe_div(d, base)
    s = f"{'+' if d >= 0 else ''}{d:,.2f}"
    if p is not None:
        s += f"（{'+' if p >= 0 else ''}{p * 100:.2f}%）"
    return s


def _delta_short(metric, cur, base):
    kind = METRICS[metric]["fmt"]
    if cur is None or base is None:
        return "—"
    d = cur - base
    if kind == "pct":
        pp = d * 100
        return f"{'+' if pp >= 0 else ''}{pp:.2f} pp"
    if kind == "money":
        return f"{'+' if d >= 0 else '-'}{fmt(metric, abs(d))}"
    return f"{'+' if d >= 0 else ''}{d:,.2f}"


def _chart(metric, labels, values, title, ctype="bar"):
    kind = METRICS[metric]["fmt"]
    if kind == "pct":
        vals = [round((v or 0) * 100, 2) for v in values]
        unit = "%"
    elif kind == "money":
        mx = max([abs(v) for v in values if v is not None] or [0])
        if mx >= 10000:
            vals = [round((v or 0) / 10000, 2) for v in values]
            unit = "万元"
        else:
            vals = [round((v or 0), 1) for v in values]
            unit = "元"
    else:
        vals = [round((v or 0), 1) for v in values]
        unit = "个"
    return {"type": ctype, "labels": labels, "values": vals, "unit": unit, "title": title}


def _basis(metric, period, filters, n_rows, extra=""):
    fl = "、".join(f"{DIMS.get(k, {}).get('label', k)}={'/'.join(v)}" for k, v in (filters or {}).items()) or "无"
    return (
        f"口径：{METRICS[metric]['definition']}；期间：{period['label']}（{period['start']} ~ {period['end']}）；"
        f"筛选：{fl}；样本：{n_rows} 条订单。{extra}"
        "数据说明：当前内置的是按制造企业常见结构生成的示例经营数据（data/orders.csv 等，seed 固定可复现），非真实企业数据。"
    )


def _understanding(spec):
    metric = spec["metric"]
    u = {
        "指标": METRICS[metric]["label"] if metric in METRICS else "—",
        "时间": spec["time"]["label"] if spec.get("time") else "—",
        "维度": DIMS[spec["dim"]]["label"] if spec.get("dim") else "不拆分",
        "筛选": "、".join(f"{DIMS.get(k, {}).get('label', k)}={'/'.join(v)}" for k, v in (spec.get("filters") or {}).items()) or "无",
    }
    if spec.get("base_time"):
        u["对比基期"] = spec["base_time"]["label"]
        if spec.get("compare_mode"):
            u["对比方式"] = spec["compare_mode"]
    return u


def _confidence(spec, ready=True):
    if not ready:
        return {"score": 98, "level": "高", "note": "属于追问/拒答，不涉及数值计算"}
    score = 96 - int(spec.get("confidence_deduct", 0))
    if spec["intent"] == "diagnose":
        score -= 4
    score = max(60, min(99, score))
    level = "高" if score >= 85 else ("中" if score >= 70 else "低")
    note = "规则解析+确定性计算，数值可复算"
    if spec.get("metric_defaulted"):
        note = "问题里没写指标，按默认「营收」回答；如有偏差请换个说法"
    elif spec.get("time_defaulted"):
        note = "问题里没写时间，按默认「2026年全年」回答"
    return {"score": score, "level": level, "note": note}


def _suggestions(spec):
    it, m, dim = spec["intent"], spec.get("metric"), spec.get("dim")
    if it == "clarify":
        return ["各产品类别的毛利率", "为什么12月毛利率比11月下降？", "今年营收多少？"]
    if it == "unsupported":
        return ["今年营收多少？", "各产品类别的毛利率", "Top5 客户营收"]
    if it == "help":
        return ["今年营收多少？", "各月营收趋势", "Top5 客户营收", "为什么12月毛利率比11月下降？"]
    s = []
    if it == "aggregate":
        if m != "gross_margin":
            s.append("各产品类别的毛利率")
        s.append("今年营收同比" if m != "net_profit" else "去年净利率")
        s.append("Top5 客户营收")
    elif it == "breakdown":
        s.append("为什么12月毛利率比11月下降？")
        s.append("今年营收同比" if dim != "month" else "Q4 毛利率同比")
        s.append("Top5 客户营收")
    elif it == "rank":
        s.append("各产品类别的毛利率")
        s.append("今年营收多少？")
    elif it == "compare":
        s.append("各产品类别的毛利率")
        s.append("为什么12月毛利率比11月下降？")
    elif it == "diagnose":
        s.append("各产品类别的毛利率")
        s.append("Top5 客户营收")
    out = []
    for x in s:
        if x not in out and x != spec.get("question"):
            out.append(x)
    return out[:3]


def _base(spec, itype, ready=True, **kw):
    ans = {
        "ok": True, "ready": ready, "type": itype,
        "question": spec["question"],
        "understanding": _understanding(spec) if spec.get("metric") in METRICS else {},
        "confidence": _confidence(spec, ready),
        "headline": "", "kpis": [], "table": None, "chart": None,
        "bullets": [], "basis": "", "suggestions": _suggestions(spec),
    }
    ans.update(kw)
    if spec.get("intent") in ("aggregate", "breakdown", "rank", "compare", "diagnose") and spec.get("metric") in METRICS:
        ans["spec"] = {
            "intent": spec["intent"], "metric": spec["metric"],
            "months": list(spec["time"]["months"]),
            "dim": spec.get("dim"),
            "filters": spec.get("filters") or {},
            "top_n": spec.get("top_n"),
            "sort_asc": bool(spec.get("sort_asc")),
            "base_months": list((spec.get("base_time") or {}).get("months") or []),
            "compare_mode": spec.get("compare_mode"),
        }
    return ans


def answer(question, data=None):
    data = data or get_data()
    spec = parse(question, data)
    it = spec["intent"]
    try:
        if it == "help":
            return _help(spec)
        if it in ("clarify", "unsupported"):
            return _clarify(spec)
        if it == "aggregate":
            return _answer_aggregate(spec, data)
        if it == "breakdown":
            return _answer_breakdown(spec, data)
        if it == "rank":
            return _answer_rank(spec, data)
        if it == "compare":
            return _answer_compare(spec, data)
        if it == "diagnose":
            return _answer_diagnose(spec, data)
    except Exception as e:  # pragma: no cover - 兜底，不让接口 500
        return _base(spec, "error", ready=False, headline="解析这条问题时出了点小状况，换个说法再试试。",
                     error=f"{type(e).__name__}: {e}")
    return _help(spec)


def _help(spec):
    ans = _base(spec, "help", ready=False)
    ans["headline"] = "我是知秋 · 经营分析 Agent，用大白话问数：说清楚「什么指标 + 什么时间 + 按什么拆 + 什么条件」就行。"
    ans["understanding"] = {}
    ms = "、".join(v["label"] for v in METRICS.values())
    ds = "、".join(v["label"] for v in DIMS.values())
    ans["bullets"] = [
        f"可算指标：{ms}",
        f"可拆维度：{ds}",
        "时间说法：今年/去年/2026年/Q4/第四季度/12月/最近3个月/上半年",
        "对比：同比 / 环比；排名：Top5、前3、最高/最低、哪个销售员最多",
        "归因：为什么12月毛利率比11月下降？",
        "口径护栏：净利率、净利润、期间费用、目标达成率只能按时间算，按客户/产品拆会先追问你；库存周转率、人效这类没数据的指标不会乱编。",
    ]
    ans["suggestions"] = ["今年营收多少？", "各产品类别的毛利率", "Top5 客户营收", "为什么12月毛利率比11月下降？"]
    return ans


def _clarify(spec):
    ans = _base(spec, spec["intent"], ready=False)
    ans["headline"] = spec.get("clarify_reason") or "这个问题我还答不了。"
    ans["understanding"] = {}
    return ans


def _answer_aggregate(spec, data):
    metric, period, filters = spec["metric"], spec["time"], spec["filters"]
    rows = eng.rows_for(data["orders"], period["months"], filters)
    v = eng.metric_value(rows, period["months"], metric, data)
    ml = METRICS[metric]["label"]
    if not rows:
        ans = _base(spec, "aggregate", ready=False, headline=f"{period['label']} 没有匹配的订单数据（{period['start']} ~ {period['end']}）。")
        ans["basis"] = _basis(metric, period, filters, 0)
        return ans
    base_p = shift_period(period, 12)
    rows_b = eng.rows_for(data["orders"], base_p["months"], filters)
    v_b = eng.metric_value(rows_b, base_p["months"], metric, data) if rows_b else None
    if v_b is None:
        ans = _base(spec, "aggregate", headline=f"{period['label']}{ml} {fmt(metric, v)}（{base_p['label']} 及更早无数据，不做同比）")
        ans["facts"] = {"value": v}
        ans["kpis"] = [{"label": ml, "value": fmt(metric, v), "sub": period["label"]}]
        bullets = [f"数据集从 {min(data['expenses'].keys())} 开始，{base_p['label']} 没有可比数据，所以这条只给当期值、不显示同比。"]
        if metric == "revenue" and period["months"]:
            target = sum(data["budget"].get(m, 0) for m in period["months"])
            if target:
                bullets.append(f"营收目标 {fmt('revenue', target)}，达成率 {v / target * 100:.2f}%。")
        ans["bullets"] = bullets
        ans["basis"] = _basis(metric, period, filters, len(rows), f"同比基期 {base_p['label']} 无订单（0 条）。")
        return ans
    ans = _base(spec, "aggregate", headline=f"{period['label']}{ml} {fmt(metric, v)}，同比 {_delta_short(metric, v, v_b)}")
    ans["facts"] = {"value": v}
    ans["kpis"] = [
        {"label": ml, "value": fmt(metric, v), "sub": period["label"]},
        {"label": f"{base_p['label']}（同比基期）", "value": fmt(metric, v_b), "sub": "同期"},
        {"label": "同比变动", "value": _delta_text(metric, v, v_b), "sub": f"{period['label']} vs {base_p['label']}"},
    ]
    bullets = [f"同比：{period['label']} {fmt(metric, v)}，{base_p['label']} {fmt(metric, v_b)}，变动 {_delta_text(metric, v, v_b)}。"]
    if metric == "revenue" and period["months"]:
        target = sum(data["budget"].get(m, 0) for m in period["months"])
        if target:
            ach = v / target
            bullets.append(f"营收目标 {fmt('revenue', target)}，达成率 {ach * 100:.2f}%。")
    if metric == "gross_margin" or metric == "gross_profit":
        rev = eng.metric_value(rows, period["months"], "revenue", data)
        bullets.append(f"毛利 {fmt('gross_profit', eng.metric_value(rows, period['months'], 'gross_profit', data))}，营收 {fmt('revenue', rev)}。")
    ans["bullets"] = bullets
    ans["basis"] = _basis(metric, period, filters, len(rows), f"同比基期 {base_p['label']}（{base_p['start']} ~ {base_p['end']}）{len(rows_b)} 条订单。")
    return ans


def _time_sorted(groups, dim):
    if dim in ("month", "quarter"):
        return sorted(groups, key=lambda x: x["key"])
    return groups


def _answer_breakdown(spec, data):
    metric, period, filters, dim = spec["metric"], spec["time"], spec["filters"], spec["dim"]
    rows = eng.rows_for(data["orders"], period["months"], filters)
    ml, dl = METRICS[metric]["label"], DIMS[dim]["label"]
    if not rows:
        ans = _base(spec, "breakdown", ready=False, headline=f"{period['label']} 没有匹配的订单数据。")
        ans["basis"] = _basis(metric, period, filters, 0)
        return ans
    groups = eng.breakdown(rows, period, dim, metric, data)
    groups = _time_sorted(groups, dim)
    total_rev = eng._sum(rows, "revenue")
    has_none = any(g["value"] is None for g in groups)

    table_rows = []
    for g in groups:
        share = g["revenue"] / total_rev if total_rev else 0.0
        table_rows.append({"key": g["key"], "val": fmt(metric, g["value"]), "rev": fmt("revenue", g["revenue"]),
                           "share": f"{share * 100:.2f}%", "orders": f"{g['orders']:,}"})
    if metric == "revenue":
        table = {"columns": [dl, ml, "收入占比", "订单数"], "rows": [[r["key"], r["val"], r["share"], r["orders"]] for r in table_rows]}
    elif metric == "orders":
        table = {"columns": [dl, ml, "营收", "收入占比"], "rows": [[r["key"], r["val"], r["rev"], r["share"]] for r in table_rows]}
    else:
        table = {"columns": [dl, ml, "营收", "收入占比", "订单数"], "rows": [[r["key"], r["val"], r["rev"], r["share"], r["orders"]] for r in table_rows]}

    valid = [g for g in groups if g["value"] is not None]
    bullets = []
    is_time = dim in ("month", "quarter")
    if is_time:
        srt = sorted(valid, key=lambda x: x["value"], reverse=True)
        hi, lo = srt[0], srt[-1]
        bullets.append(f"最高：{hi['key']}（{fmt(metric, hi['value'])}）；最低：{lo['key']}（{fmt(metric, lo['value'])}）。")
        if len(valid) >= 2:
            ym, lm = valid[-1], valid[-2]
            bullets.append(f"期末（{ym['key']}）较上期（{lm['key']}）：{_delta_text(metric, ym['value'], lm['value'])}。")
        if dim == "month" and metric == "revenue" and period["year"]:
            for m in period["months"]:
                tgt = data["budget"].get(m)
                if tgt:
                    g = next((x for x in groups if x["key"] == m), None)
                    if g:
                        bullets.append(f"{m} 目标 {fmt('revenue', tgt)}，达成率 {g['revenue'] / tgt * 100:.2f}%。")
    else:
        byval = sorted(valid, key=lambda x: x["value"], reverse=True)
        top = byval[0]
        top_share_rev = top["revenue"] / total_rev if total_rev else 0.0
        bullets.append(f"最高：{top['key']}（{fmt(metric, top['value'])}，营收占比 {top_share_rev * 100:.2f}%）。")
        if len(byval) >= 2:
            low = byval[-1]
            if METRICS[metric]["fmt"] == "pct":
                bullets.append(f"最低：{low['key']}（{fmt(metric, low['value'])}）；最高与最低相差 {(top['value'] - low['value']) * 100:.2f} 个百分点。")
            else:
                bullets.append(f"最低：{low['key']}（{fmt(metric, low['value'])}）；最高比最低多 {fmt(metric, top['value'] - low['value'])}（约 {_safe_div(top['value'], low['value']) and round(top['value'] / low['value'], 1)} 倍）。")
        # 若按营收等金额指标拆分：给集中度
        if metric in ("revenue", "gross_profit", "orders", "qty"):
            srt_rev = sorted(groups, key=lambda x: x["revenue"], reverse=True)
            cr1 = srt_rev[0]["revenue"] / total_rev if total_rev else 0
            cr3 = sum(g["revenue"] for g in srt_rev[:3]) / total_rev if total_rev else 0
            bullets.append(f"集中度：第一大类「{srt_rev[0]['key']}」占总营收 {cr1 * 100:.2f}%，前三大合计 {cr3 * 100:.2f}%。")

    labels = [g["key"] for g in groups]
    values = [g["value"] for g in groups]
    chart = _chart(metric, labels, values, f"{period['label']} 各{dl}{ml}", ctype="line" if is_time else "bar")
    if is_time:
        srt = sorted(valid, key=lambda x: x["value"], reverse=True)
        last = valid[-1]
        if srt[0]["key"] == last["key"]:
            headline = f"{period['label']} {ml}峰值就在末期 {last['key']}（{fmt(metric, last['value'])}）"
        else:
            headline = f"{period['label']} {ml}峰值在 {srt[0]['key']}（{fmt(metric, srt[0]['value'])}），末期为 {valid[-1]['key']}（{fmt(metric, valid[-1]['value'])}）"
        if len(valid) >= 2:
            headline += f"，较上期 {_delta_text(metric, valid[-1]['value'], valid[-2]['value'])}。"
        else:
            headline += "。"
    else:
        srt = sorted(valid, key=lambda x: x["value"], reverse=True)
        headline = f"{period['label']} {ml}最高的{dl}是「{srt[0]['key']}」（{fmt(metric, srt[0]['value'])}），最低是「{srt[-1]['key']}」（{fmt(metric, srt[-1]['value'])}）。"
    ans = _base(spec, "breakdown", headline=headline, kpis=[], table=table, chart=chart, bullets=bullets)
    ans["facts"] = {"groups": [{"key": g["key"], "value": g["value"]} for g in groups]}
    ans["basis"] = _basis(metric, period, filters, len(rows))
    return ans


def _answer_rank(spec, data):
    metric, period, filters, dim, top_n, asc = spec["metric"], spec["time"], spec["filters"], spec["dim"], spec["top_n"], spec["sort_asc"]
    rows = eng.rows_for(data["orders"], period["months"], filters)
    ml, dl = METRICS[metric]["label"], DIMS[dim]["label"]
    if not rows:
        ans = _base(spec, "rank", ready=False, headline=f"{period['label']} 没有匹配的订单数据。")
        ans["basis"] = _basis(metric, period, filters, 0)
        return ans
    picked, allg = eng.rank(rows, period, dim, metric, data, top_n, asc)
    total_rev = eng._sum(rows, "revenue")
    order_word = "最低" if asc else "最高"
    table_rows = []
    for i, g in enumerate(picked, 1):
        share = g["revenue"] / total_rev if total_rev else 0.0
        table_rows.append({"rank": str(i), "key": g["key"], "val": fmt(metric, g["value"]), "rev": fmt("revenue", g["revenue"]),
                           "share": f"{share * 100:.2f}%", "orders": f"{g['orders']:,}"})
    if metric == "revenue":
        table = {"columns": ["排名", dl, ml, "收入占比", "订单数"], "rows": [[r["rank"], r["key"], r["val"], r["share"], r["orders"]] for r in table_rows]}
    elif metric == "orders":
        table = {"columns": ["排名", dl, ml, "营收", "收入占比"], "rows": [[r["rank"], r["key"], r["val"], r["rev"], r["share"]] for r in table_rows]}
    else:
        table = {"columns": ["排名", dl, ml, "营收", "收入占比", "订单数"], "rows": [[r["rank"], r["key"], r["val"], r["rev"], r["share"], r["orders"]] for r in table_rows]}
    chart = _chart(metric, [g["key"] for g in picked], [g["value"] for g in picked],
                   f"{period['label']} {order_word}的 {top_n} 个{dl}（{ml}）", ctype="bar")
    bullets = []
    if picked:
        first = picked[0]
        bullets.append(f"{order_word}：{first['key']}，{ml} {fmt(metric, first['value'])}。")
        if len(allg) > len(picked):
            rest = allg[len(picked):]
            rest_rev = sum(x["revenue"] for x in rest)
            bullets.append(f"其余 {len(rest)} 个{dl}合计：营收 {fmt('revenue', rest_rev)}（占 {rest_rev / total_rev * 100:.2f}%）。")
            if metric in ("gross_margin",):
                tail = rest[0]
                bullets.append(f"其后的{dl}「{tail['key']}」{ml} {fmt(metric, tail['value'])}，排在第 {len(picked) + 1} 位。")
        share = sum(g["revenue"] for g in picked) / total_rev if total_rev else 0
        bullets.append(f"上榜 {len(picked)} 个{dl}合计营收占期间总营收 {share * 100:.2f}%。")
    headline = f"{period['label']} {ml}{order_word}的 {top_n} 个{dl}：" + "、".join(f"{g['key']}（{fmt(metric, g['value'])}）" for g in picked) + "。"
    ans = _base(spec, "rank", headline=headline, kpis=[], table=table, chart=chart, bullets=bullets)
    ans["facts"] = {"picked": [{"key": g["key"], "value": g["value"]} for g in picked],
                    "all": [{"key": g["key"], "value": g["value"]} for g in allg]}
    ans["basis"] = _basis(metric, period, filters, len(rows))
    return ans


def _answer_compare(spec, data):
    metric, cur, base, filters = spec["metric"], spec["time"], spec["base_time"], spec["filters"]
    ml = METRICS[metric]["label"]
    rc = eng.rows_for(data["orders"], cur["months"], filters)
    rb = eng.rows_for(data["orders"], base["months"], filters)
    vc = eng.metric_value(rc, cur["months"], metric, data) if rc else None
    vb = eng.metric_value(rb, base["months"], metric, data) if rb else None
    if vc is None or vb is None:
        ans = _base(spec, "compare", ready=False, headline=f"对比需要两期都有数据，目前{cur['label']}或{base['label']}匹配订单不足。")
        ans["basis"] = _basis(metric, cur, filters, len(rc), f"基期 {base['label']} {len(rb)} 条订单。")
        return ans
    dt = _delta_text(metric, vc, vb)
    updown = "增长" if (vc - vb) >= 0 else "下降"
    if METRICS[metric]["fmt"] == "pct":
        pp = (vc - vb) * 100
        headline = f"{cur['label']} {ml} {fmt(metric, vc)}，较{base['label']}（{fmt(metric, vb)}）{spec['compare_mode']}{updown} {abs(pp):.2f} 个百分点。"
        kpi_delta = f"{'+' if pp >= 0 else ''}{pp:.2f} pp"
    else:
        headline = f"{cur['label']} {ml} {fmt(metric, vc)}，较{base['label']}（{fmt(metric, vb)}）{spec['compare_mode']}{updown} {dt}。"
        kpi_delta = dt
    ans = _base(spec, "compare", headline=headline)
    ans["facts"] = {"cur": vc, "base": vb}
    ans["kpis"] = [
        {"label": cur["label"], "value": fmt(metric, vc), "sub": "本期"},
        {"label": base["label"], "value": fmt(metric, vb), "sub": f"{spec['compare_mode']}基期"},
        {"label": f"{spec['compare_mode']}变动", "value": kpi_delta, "sub": updown},
    ]
    ans["table"] = {
        "columns": ["项目", base["label"], cur["label"], f"{spec['compare_mode']}变动"],
        "rows": [[ml, fmt(metric, vb), fmt(metric, vc), dt]],
    }
    ans["chart"] = _chart(metric, [base["label"], cur["label"]], [vb, vc], f"{ml}：{base['label']} vs {cur['label']}", ctype="bar")
    bullets = [f"对比口径：{spec['compare_mode']}，基期 = 本期整体前推 {12 if spec['compare_mode'] == '同比' else len(cur['months'])} 个月 → {base['label']}（{base['start']} ~ {base['end']}）。"]
    if metric == "revenue":
        ach_b = vb and sum(data["budget"].get(m, 0) for m in base["months"])
        ach_c = sum(data["budget"].get(m, 0) for m in cur["months"])
        if ach_c:
            bullets.append(f"目标达成率：本期 {vc / ach_c * 100:.2f}%，基期 {vb / ach_b * 100:.2f}%。" if ach_b else f"目标达成率：本期 {vc / ach_c * 100:.2f}%。")
    ans["bullets"] = bullets
    ans["basis"] = _basis(metric, cur, filters, len(rc), f"基期 {base['label']}（{base['start']} ~ {base['end']}）{len(rb)} 条订单。")
    return ans


def _answer_diagnose(spec, data):
    metric, cur, base, filters = spec["metric"], spec["time"], spec["base_time"], spec["filters"]
    rc = eng.rows_for(data["orders"], cur["months"], filters)
    rb = eng.rows_for(data["orders"], base["months"], filters)
    if not rc or not rb:
        ans = _base(spec, "diagnose", ready=False, headline=f"归因需要两期都有订单数据：{cur['label']} {len(rc)} 条，{base['label']} {len(rb)} 条。")
        ans["basis"] = _basis(metric, cur, filters, len(rc), f"基期 {base['label']} {len(rb)} 条订单。")
        return ans
    dl = eng.diagnose(rb, rc, metric)
    ml = METRICS[metric]["label"]
    pdim = dl["primary_dim"]
    pdl = DIMS[pdim]["label"]
    if metric == "gross_margin":
        delta = dl["delta"]
        delta_txt = f"{'+' if delta >= 0 else ''}{delta:.2f} 个百分点"
        headline = f"{cur['label']} {ml} {fmt(metric, dl['v2'])}，较{base['label']}（{fmt(metric, dl['v1'])}）{'下降' if delta < 0 else '上升'} {abs(delta):.2f} 个百分点。主因是「{pdl}」中的 {dl['primary_rows'][0]['key']}。"
        main = dl["primary_rows"][0]
        bullets = [
            f"主拖累：按{pdl}拆，{main['key']}贡献 {main['contrib']:+.2f} 个百分点"
            f"（营收占比 {main['w1'] * 100:.2f}% → {main['w2'] * 100:.2f}%，毛利率 {main['v1'] * 100:.2f}% → {main['v2'] * 100:.2f}%）。"
        ]
        if len(dl["primary_rows"]) > 1:
            second = dl["primary_rows"][1]
            bullets.append(f"次拖累：{second['key']}贡献 {second['contrib']:+.2f} 个百分点（毛利率 {second['v1'] * 100:.2f}% → {second['v2'] * 100:.2f}%）。")
        pos = [r for r in dl["primary_rows"] if r["contrib"] > 0]
        if pos:
            p = pos[-1]
            bullets.append(f"正向抵消：{p['key']}贡献 {p['contrib']:+.2f} 个百分点。")
        for o in dl["others"]:
            ol = DIMS[o["dim"]]["label"]
            bullets.append(f"其他维度里 {ol}·{o['member']} 也是负贡献：{o['contrib_pp']:+.2f} 个百分点。")
        bullets.append(f"分解校验：{pdl}各成员贡献合计 {sum(r['contrib'] for r in dl['primary_rows']):+.2f} 个百分点 = 整体变动 {delta_txt}。")
        table = {
            "columns": [pdl, "收入占比（基期→当期）", "毛利率（基期→当期）", "对整体毛利率变动的贡献"],
            "rows": [[r["key"], f"{r['w1'] * 100:.2f}% → {r['w2'] * 100:.2f}%", f"{r['v1'] * 100:.2f}% → {r['v2'] * 100:.2f}%", f"{r['contrib']:+.2f} pp"] for r in dl["primary_rows"]],
        }
        chart = {"type": "bar", "title": f"各{pdl}对毛利率变动（pp）的贡献",
                 "labels": [r["key"] for r in dl["primary_rows"]],
                 "values": [round(r["contrib"], 2) for r in dl["primary_rows"]],
                 "unit": "pp"}
        kpis = [
            {"label": f"{cur['label']} 毛利率", "value": fmt(metric, dl["v2"]), "sub": f"基期 {fmt(metric, dl['v1'])}"},
            {"label": "整体变动", "value": f"{delta:+.2f} pp", "sub": "百分点"},
            {"label": f"第一拖累·{main['key']}", "value": f"{main['contrib']:+.2f} pp", "sub": f"贡献了 {abs(main['contrib']) / abs(delta) * 100:.0f}% 的降幅" if delta and delta < 0 else "贡献最大"},
        ]
        ans = _base(spec, "diagnose", headline=headline, kpis=kpis, table=table, chart=chart, bullets=bullets)
        ans["facts"] = {"v1": dl["v1"], "v2": dl["v2"], "delta": delta, "primary_dim": pdim,
                        "primary": [{"key": r["key"], "contrib": r["contrib"]} for r in dl["primary_rows"]],
                        "others": dl["others"]}
        ans["basis"] = _basis(metric, cur, filters, len(rc), f"基期 {base['label']}（{base['start']} ~ {base['end']}）{len(rb)} 条订单；归因方法：毛利率变动按维度精确分解 ΔGM = Σ(w2·m2 − w1·m1)，w 为营收占比、m 为该成员毛利率，各项之和恒等于整体变动。")
        return ans

    # 营收归因
    v1, v2, delta = dl["v1"], dl["v2"], dl["delta"]
    pct = delta / v1 * 100 if v1 else 0.0
    rows_sorted = sorted(dl["primary_rows"], key=lambda x: x["contrib"])
    low = rows_sorted[0]
    headline = f"{cur['label']} 营收 {fmt('revenue', v2)}，较{base['label']}（{fmt('revenue', v1)}）{'增加' if delta >= 0 else '减少'} {fmt('revenue', abs(delta))}（{pct:+.2f}%），变化最大的是「{pdl}」中的 {low['key']}（{low['contrib']:+,.2f} 元）。"
    bullets = [
        f"按{pdl}拆：{low['key']}贡献 {low['contrib']:+,.2f} 元（营收 {fmt('revenue', low['rev1'])} → {fmt('revenue', low['rev2'])}）。",
    ]
    hi = rows_sorted[-1]
    if hi is not low:
        bullets.append(f"最大正贡献：{hi['key']} {hi['contrib']:+,.2f} 元（营收 {fmt('revenue', hi['rev1'])} → {fmt('revenue', hi['rev2'])}）。")
    for o in dl["others"]:
        bullets.append(f"其他维度里 {DIMS[o['dim']]['label']}·{o['member']} 贡献 {o['contrib_pp']:+,.2f} 元。")
    bullets.append(f"分解校验：各成员贡献合计 {sum(r['contrib'] for r in dl['primary_rows']):+,.2f} 元 = 整体变动 {delta:+,.2f} 元。")
    table = {
        "columns": [pdl, "基期营收", "当期营收", "营收变动", "变动贡献占比"],
        "rows": [[r["key"], fmt("revenue", r["rev1"]), fmt("revenue", r["rev2"]), f"{r['contrib']:+,.2f} 元", f"{r['contrib'] / delta * 100:.1f}%" if delta else "—"] for r in rows_sorted],
    }
    chart = {"type": "bar", "labels": [r["key"] for r in rows_sorted], "values": [round(r["contrib"] / 10000, 2) for r in rows_sorted], "unit": "万元", "title": f"各{pdl}对营收变动（万元）的贡献"}
    kpis = [
        {"label": f"{cur['label']} 营收", "value": fmt("revenue", v2), "sub": f"基期 {fmt('revenue', v1)}"},
        {"label": "变动", "value": f"{delta:+,.2f} 元（{pct:+.2f}%）", "sub": "营收变动"},
        {"label": f"最大变动·{low['key']}", "value": f"{low['contrib']:+,.2f} 元", "sub": "贡献最大"},
    ]
    ans = _base(spec, "diagnose", headline=headline, kpis=kpis, table=table, chart=chart, bullets=bullets)
    ans["facts"] = {"v1": v1, "v2": v2, "delta": round(v2 - v1, 2), "primary_dim": pdim,
                    "primary": [{"key": r["key"], "contrib": r["contrib"]} for r in rows_sorted],
                    "others": dl["others"]}
    ans["basis"] = _basis(metric, cur, filters, len(rc), f"基期 {base['label']}（{base['start']} ~ {base['end']}）{len(rb)} 条订单；归因方法：营收变动按维度精确分解 ΔRev = Σ(v2 − v1)，各项之和恒等于整体变动。")
    return ans


def overview(data=None):
    """首页经营概览：当年 vs 上年核心 KPI + 当年各月营收/毛利率（年份与月份均随数据自动识别）。"""
    data = data or get_data()
    meta = load_meta()
    orders = data["orders"]
    all_months = sorted({r["month"] for r in orders})
    y_now = str(CUR_YEAR)
    y_prev = str(CUR_YEAR - 1)
    ms_now = [m for m in all_months if m.startswith(y_now + "-")]
    if not ms_now:
        ms_now = all_months[-12:]
        y_now = ms_now[-1][:4] if ms_now else y_now
        y_prev = str(int(y_now) - 1)
    ms_prev = [f"{y_prev}-{m:02d}" for m in range(1, 13)]
    r_now = eng.rows_for(orders, ms_now)
    r_prev = eng.rows_for(orders, ms_prev)
    kpis = []
    for m in ("revenue", "gross_margin", "net_margin", "on_time_rate", "budget_achievement"):
        v2 = eng.metric_value(r_now, ms_now, m, data)
        v1 = eng.metric_value(r_prev, ms_prev, m, data)
        kpis.append({"metric": m, "label": METRICS[m]["label"], "value": fmt(m, v2), "base": fmt(m, v1), "delta": _delta_text(m, v2, v1), "fmt": METRICS[m]["fmt"]})
    monthly = []
    for mm in ms_now:
        rr = eng.rows_for(orders, [mm])
        gm = eng.metric_value(rr, [mm], "gross_margin", data)
        nm = eng.metric_value(rr, [mm], "net_margin", data)
        monthly.append({
            "month": mm,
            "revenue": round(eng.metric_value(rr, [mm], "revenue", data), 2),
            "gross_margin": round((gm or 0) * 100, 2),
            "net_margin": round((nm or 0) * 100, 2),
            "target": data["budget"].get(mm, 0),
        })
    first, last = (all_months[0], all_months[-1]) if all_months else ("", "")
    n_cust = len({r["customer"] for r in orders})
    n_cat = len({r["product_category"] for r in orders})
    subtitle = f"{meta.get('data_note', '数据')}（{first} ~ {last}，{len(orders):,} 条订单 · {n_cust} 家客户 · {n_cat} 类产品）"
    return {
        "title": f"{meta.get('company', '我的公司')} · 经营分析 Agent",
        "company": meta.get("company", "我的公司"),
        "subtitle": subtitle,
        "today": TODAY,
        "period": {"first": first, "last": last, "year": y_now, "prev_year": y_prev},
        "kpis": kpis,
        "monthly": monthly,
    }


def samples():
    return [
        "今年营收多少？",
        "2026年毛利率",
        "各产品类别的毛利率",
        "各月营收趋势",
        "Top5 客户营收",
        "今年订单数最多的销售员",
        "Q4 毛利率同比",
        "12月营收环比",
        "为什么12月毛利率比11月下降？",
        "净利率最高的客户",  # 护栏：time_only 指标追问
        "各区域的库存周转率",  # 护栏：没有的指标追问
    ]


def stats():
    data = get_data()
    o = data["orders"]
    months = sorted({r["month"] for r in o})
    return {
        "orders": len(o),
        "months": len(months),
        "first_month": months[0] if months else "",
        "last_month": months[-1] if months else "",
        "customers": len({r["customer"] for r in o}),
        "revenue": round(sum(r["revenue"] for r in o), 2),
        "data_note": load_meta().get("data_note", "数据"),
    }

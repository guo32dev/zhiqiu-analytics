# -*- coding: utf-8 -*-
"""中文经营分析问题 → 查询规格 spec（指标 / 时间 / 维度 / 筛选 / 排名 / 对比 / 归因）。

纯规则解析，不依赖大模型；输出 spec 结构固定，后续可把 parse() 换成 LLM 函数调用。
"""
import re

from .semantic import CUR_YEAR, CUR_MONTH, LAST_MONTH, METRICS, DIMS, distinct_values

_CN_Q = {"一": 1, "二": 2, "三": 3, "四": 4, "1": 1, "2": 2, "3": 3, "4": 4}

TIME_RE = re.compile(
    r"(?P<hh_y>20\d{2})年?(?P<hh>上|下)半年"
    r"|(?P<hh2>上|下)半年"
    r"|(?P<rl_w>最近|近)\s*(?P<rl_n>\d+)\s*个月"
    r"|(?P<y_pre3>20\d{2})年?前三季度"
    r"|(?P<yq_y>20\d{2})年?\s*[Qq]\s*(?P<yq_n>[1-4])"
    r"|(?P<yqn_y>20\d{2})年?第?(?P<yqn_q>[一二三四1-4])季度"
    r"|(?P<pre3>前三季度)"
    r"|第(?P<qn_q>[一二三四1-4])季度"
    r"|(?<![A-Za-z])[Qq]\s*(?P<q_n>[1-4])(?![0-9])"
    r"|(?P<rel>本季度|上季度|本月|上个月|上月)"
    r"|(?P<ym_y>20\d{2})年\s*(?P<ym_m>\d{1,2})\s*月"
    r"|(?<![\d年])(?P<m>\d{1,2})\s*月(?!份)"
    r"|(?P<yonly>20\d{2})年"
    r"|(?P<year_rel>今年|本年|全年|去年|上年)"
)

OFF_DOMAIN = ["天气", "股票", "股价", "写诗", "讲个笑话", "翻译", "菜谱", "彩票", "导航"]
UNKNOWN_METRIC = ["库存", "周转", "转化率", "复购", "人效", "离职率", "ROI", "投产比", "坪效", "客流量", "退货率"]
HELP_WORDS = ["你能做什么", "能做什么", "怎么用", "帮助", "有哪些指标", "支持哪些", "口径说明", "help", "能分析什么"]


def _month_list(y1, m1, y2, m2):
    out, y, m = [], y1, m1
    while (y, m) <= (y2, m2):
        out.append(f"{y}-{m:02d}")
        m += 1
        if m == 13:
            y, m = y + 1, 1
    return out


def make_period(year, m1, m2, kind="custom"):
    ms = _month_list(year, m1, year, m2)
    label_map = {
        "year": f"{year}年",
        "half": f"{year}年{'上' if m1 == 1 else '下'}半年",
        "quarter": f"{year}Q{(m1 - 1) // 3 + 1}",
        "month": f"{year}年{m1}月",
    }
    return {
        "label": label_map.get(kind, f"{year}年{m1}-{m2}月"),
        "start": ms[0], "end": ms[-1], "months": ms, "year": year, "kind": kind,
    }


def shift_period(period, n):
    """整体向前平移 n 个月（n>0 = 更早）。"""
    y, m = map(int, period["start"].split("-"))
    total = y * 12 + (m - 1) - n
    y1, m1 = total // 12, total % 12 + 1
    L = len(period["months"])
    total2 = total + L - 1
    y2, m2 = total2 // 12, total2 % 12 + 1
    if L == 1:
        return make_period(y1, m1, m1, "month")
    if L == 3 and m1 in (1, 4, 7, 10):
        return make_period(y1, m1, m1 + 2, "quarter")
    if L == 6 and m1 in (1, 7):
        return make_period(y1, m1, m1 + 5, "half")
    if L == 12 and m1 == 1:
        return make_period(y1, 1, 12, "year")
    ms = _month_list(y1, m1, y2, m2)
    return {"label": f"{ms[0]}~{ms[-1]}", "start": ms[0], "end": ms[-1], "months": ms, "year": y1, "kind": "rolling"}


def _period_from_match(m):
    g = m.groupdict()
    if g.get("hh_y"):
        y = int(g["hh_y"])
        return make_period(y, 1, 6, "half") if g["hh"] == "上" else make_period(y, 7, 12, "half")
    if g.get("hh2"):
        return make_period(CUR_YEAR, 1, 6, "half") if g["hh2"] == "上" else make_period(CUR_YEAR, 7, 12, "half")
    if g.get("rl_w"):
        n = max(1, int(g["rl_n"]))
        total = CUR_YEAR * 12 + 11 - (n - 1)
        y1, m1 = total // 12, total % 12 + 1
        ms = _month_list(y1, m1, CUR_YEAR, 12)
        return {"label": f"最近{n}个月（{ms[0]}~{ms[-1]}）", "start": ms[0], "end": ms[-1], "months": ms, "year": y1, "kind": "rolling"}
    if g.get("yq_y"):
        q = int(g["yq_n"])
        return make_period(int(g["yq_y"]), (q - 1) * 3 + 1, q * 3, "quarter")
    if g.get("yqn_y"):
        q = _CN_Q[g["yqn_q"]]
        return make_period(int(g["yqn_y"]), (q - 1) * 3 + 1, q * 3, "quarter")
    if g.get("y_pre3"):
        y = int(g["y_pre3"])
        p = make_period(y, 1, 9, "rolling")
        p["label"] = f"{y}年前三季度"
        return p
    if g.get("pre3"):
        p = make_period(CUR_YEAR, 1, 9, "rolling")
        p["label"] = f"{CUR_YEAR}年前三季度"
        return p
    if g.get("qn_q"):
        q = _CN_Q[g["qn_q"]]
        return make_period(CUR_YEAR, (q - 1) * 3 + 1, q * 3, "quarter")
    if g.get("q_n"):
        q = int(g["q_n"])
        return make_period(CUR_YEAR, (q - 1) * 3 + 1, q * 3, "quarter")
    if g.get("rel"):
        rel = g["rel"]
        if rel == "本月":
            cm = int(CUR_MONTH[5:7])
            return make_period(CUR_YEAR, cm, cm, "month")
        if rel in ("上月", "上个月"):
            ly, lm = map(int, LAST_MONTH.split("-"))
            return make_period(ly, lm, lm, "month")
        q = (int(CUR_MONTH[5:7]) - 1) // 3 + 1
        if rel == "本季度":
            return make_period(CUR_YEAR, (q - 1) * 3 + 1, q * 3, "quarter")
        py, pq = (CUR_YEAR, q - 1) if q > 1 else (CUR_YEAR - 1, 4)
        return make_period(py, (pq - 1) * 3 + 1, pq * 3, "quarter")
    if g.get("ym_y"):
        y, mo = int(g["ym_y"]), int(g["ym_m"])
        return make_period(y, mo, mo, "month") if 1 <= mo <= 12 else None
    if g.get("m"):
        mo = int(g["m"])
        return make_period(CUR_YEAR, mo, mo, "month") if 1 <= mo <= 12 else None
    if g.get("yonly"):
        return make_period(int(g["yonly"]), 1, 12, "year")
    if g.get("year_rel"):
        y = CUR_YEAR if g["year_rel"] in ("今年", "本年", "全年") else CUR_YEAR - 1
        return make_period(y, 1, 12, "year")
    return None


def parse_times(text):
    out = []
    for m in TIME_RE.finditer(text):
        p = _period_from_match(m)
        if p:
            out.append({"span": (m.start(), m.end()), "period": p})
    return out


# ---------- 别名表 ----------
_METRIC_ALIASES = sorted(
    [(a, k) for k, v in METRICS.items() for a in v["aliases"]],
    key=lambda x: -len(x[0])
)
_METRIC_RE = re.compile("|".join(re.escape(a) for a, _ in _METRIC_ALIASES))
_METRIC_MAP = {a: k for a, k in _METRIC_ALIASES}

_DIM_ALIASES = sorted(
    [(a, k) for k, v in DIMS.items() for a in v["aliases"]],
    key=lambda x: -len(x[0])
)
_DIM_ALT = "|".join(re.escape(a) for a, _ in _DIM_ALIASES)
_DIM_MAP = {a: k for a, k in _DIM_ALIASES}

_GROUP_CUE_RE = re.compile(r"(?:各|按|分|每)\s*(?:个|类|位|名|家)?\s*(" + _DIM_ALT + r")")
_DIM_KW_RE = re.compile(r"(" + _DIM_ALT + r")\s*(?:排行|排名|分布|占比|构成|结构|对比|维度)")
_DIM_ANY_RE = re.compile(_DIM_ALT)

TOPN_RES = [
    re.compile(r"(?:top|Top|TOP)\s*(\d+)"),
    re.compile(r"排名前\s*(\d+)"),
    re.compile(r"前\s*(\d+)\s*(?:名|个|家|位|大)?"),
    re.compile(r"(?:最高|最低|最大|最小|最多|最少|最差|最好)的?\s*(\d+)\s*(?:个|名|家|位)"),
]
ASC_RE = re.compile(r"最低|最小|最少|最差|下降最多|倒数")
DIAG_RE = re.compile(r"为什么|为啥|原因|归因|怎么会|拖累|怎么下降|怎么涨|为啥下降")
RANK_WORDS = re.compile(r"排名|排行|哪个|哪家|哪位|哪类|哪种|最高|最低|最多|最少|最好|最差|top", re.I)
TARGET_FOLLOW = re.compile(r"^\s*(?:区域|地区|大区|片区|客户|产品)")


def _mask(text, spans):
    chars = list(text)
    for s, e in spans:
        for i in range(max(0, s), min(len(chars), e)):
            chars[i] = " "
    return "".join(chars)


def parse(text, data):
    raw = (text or "").strip()
    text = raw
    low = text.lower()
    spec = {
        "question": raw, "intent": "aggregate", "metric": None, "metric_defaulted": False,
        "time": None, "time_defaulted": False, "base_time": None, "compare_mode": None,
        "dim": None, "top_n": None, "sort_asc": False, "filters": {},
        "clarify_reason": None, "confidence_deduct": 0,
    }

    # 0) 帮助 / 域外 / 未知指标
    if any(w in low for w in HELP_WORDS):
        spec["intent"] = "help"
        return spec
    if any(w in text for w in OFF_DOMAIN):
        spec["intent"] = "unsupported"
        spec["clarify_reason"] = "这个问题不在经营数据范围内（本 Agent 只回答营收/成本/毛利/净利/交付/回款/目标这几类经营指标）。"
        return spec

    # 1) 时间
    times = parse_times(text)
    if times:
        spec["time"] = times[0]["period"]
    spans = [t["span"] for t in times]
    work = _mask(text, spans)

    # 2) 指标
    mm = _METRIC_RE.search(work)
    if mm:
        spec["metric"] = _METRIC_MAP[mm.group(0)]
        work = _mask(work, [(mm.start(), mm.end())])
    else:
        # 未知指标词（库存/周转/转化率…）→ 追问，不乱答成营收
        if any(w in text for w in UNKNOWN_METRIC):
            spec["intent"] = "clarify"
            spec["clarify_reason"] = "这个指标目前数据里没有（如库存、周转、转化率、人效等），算不出来。现有指标：营收、毛利、毛利率、净利润、净利率、订单数、出货数量、客户数、单均金额、按期交付率、回款率、材料/外协/人工/制造费用、期间费用、目标达成率。"
            return spec
        spec["metric"] = "revenue"
        spec["metric_defaulted"] = True
        spec["confidence_deduct"] += 6
        if not times:
            spec["time_defaulted"] = True
            spec["confidence_deduct"] += 4
    metric = spec["metric"]

    # 3) 筛选值（用数据里的真实取值做匹配；命中后连同「区域/客户」等后缀一起遮掉）
    vals = distinct_values(data)
    spans2 = []
    for field in ("customer_type", "product_category", "region", "salesperson", "customer"):
        for v in sorted(vals[field], key=len, reverse=True):
            if v and v in work and field not in spec["filters"]:
                idx = work.find(v)
                end = idx + len(v)
                fm = TARGET_FOLLOW.match(work[end:end + 4])
                # 「长期客户」本身已是值；后缀「客户/产品」只对区域、地区等生效
                if field in ("region",) and fm:
                    end += fm.end()
                spans2.append((idx, end))
                spec["filters"][field] = [v]
                work = _mask(work, [(idx, end)])
                break
        # 每次筛选后 work 已更新

    # 4) 维度（在遮掉指标/时间/筛选值后的文本上找）
    dim = None
    gm = _GROUP_CUE_RE.search(work)
    if gm:
        dim = _DIM_MAP[gm.group(1)]
    else:
        km = _DIM_KW_RE.search(work)
        if km:
            dim = _DIM_MAP[km.group(1)]
    if dim is None:
        am = _DIM_ANY_RE.search(work)
        if am:
            dim = _DIM_MAP[am.group(0)]

    # 5) 排名 / 排序
    top_n = None
    for r in TOPN_RES:
        tm = r.search(text)
        if tm:
            top_n = int(tm.group(1))
            break
    asc = bool(ASC_RE.search(text))

    # 6) 意图判定
    if DIAG_RE.search(text):
        spec["intent"] = "diagnose"
    elif "同比" in text or "环比" in text:
        spec["intent"] = "compare"
        spec["compare_mode"] = "同比" if "同比" in text else "环比"
    elif top_n is not None or (RANK_WORDS.search(text) and dim):
        spec["intent"] = "rank"
        if top_n is None:
            top_n = 1
    elif dim:
        spec["intent"] = "breakdown"
    else:
        spec["intent"] = "aggregate"

    spec["dim"] = dim
    spec["top_n"] = top_n
    spec["sort_asc"] = asc

    # 7) 时间兜底
    if spec["time"] is None:
        spec["time"] = make_period(CUR_YEAR, 1, 12, "year")
        spec["time_defaulted"] = True
        spec["confidence_deduct"] += 4

    # 8) 归因：当前期 / 基期
    if spec["intent"] == "diagnose":
        if len(times) >= 2:
            spec["time"], spec["base_time"] = times[0]["period"], times[1]["period"]
        elif len(times) == 1:
            cur = times[0]["period"]
            n = 12 if "同比" in text else len(cur["months"])
            spec["time"], spec["base_time"] = cur, shift_period(cur, n)
        else:
            spec["time"], spec["base_time"] = make_period(CUR_YEAR, 1, 12, "year"), make_period(CUR_YEAR - 1, 1, 12, "year")
        if spec["metric_defaulted"]:
            spec["metric"] = "gross_margin"
            metric = "gross_margin"
        if metric not in ("gross_margin", "revenue"):
            spec["intent"] = "clarify"
            spec["clarify_reason"] = f"目前「为什么/归因」只支持 毛利率 和 营收 两个指标，{METRICS[metric]['label']} 的归因还没做。"
            return spec

    # 9) 对比：基期
    if spec["intent"] == "compare":
        cur = spec["time"]
        if spec["compare_mode"] == "环比" and cur["kind"] in ("year", "half"):
            spec["intent"] = "clarify"
            spec["clarify_reason"] = (
                f"「环比」要指定到月或季度（例：『12月营收环比』『Q4 毛利率环比』）。"
                f"{cur['label']} 这种整段期间跟上一段比属于同比，可以问『{cur['label']}营收同比』。"
            )
            return spec
        n = 12 if spec["compare_mode"] == "同比" else len(cur["months"])
        spec["base_time"] = shift_period(cur, n)

    # 10) 口径护栏：time_only 指标不能按客户/产品/区域等拆分或筛选
    if metric in METRICS and METRICS[metric]["time_only"]:
        bad_dim = dim and dim not in ("month", "quarter")
        if bad_dim or spec["filters"]:
            dim_label = DIMS[dim]["label"] if bad_dim else "、".join(
                DIMS.get(k, {}).get("label", k) for k in spec["filters"]
            )
            if metric in ("net_margin", "net_profit"):
                spec["intent"] = "clarify"
                spec["clarify_reason"] = (
                    f"{METRICS[metric]['label']}依赖按月记账的期间费用，只能按月份/季度/年份算，没法按「{dim_label}」拆。"
                    f"按{dim_label}看盈利请改用「毛利率」或「毛利」。"
                )
            elif metric == "budget_achievement":
                spec["intent"] = "clarify"
                spec["clarify_reason"] = (
                    "营收目标（budget.csv）只到月度，达成率只能按月份/季度/年份看；"
                    f"按「{dim_label}」拆分请看「营收」。"
                )
            else:  # expense
                spec["intent"] = "clarify"
                spec["clarify_reason"] = "期间费用是按月记账的，只能按月份/季度/年份看总额，没法按客户/产品拆。"
            spec["dim"] = None
    return spec

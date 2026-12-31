# -*- coding: utf-8 -*-
"""任意表格分析模式（单表 / 多表通用）：拖 1 张、2 张或 N 张 Excel / CSV，自动逐表画像 + 互相找关联 + 通用问数。

设计边界（如实写清）：
- 每张拖进来的表都单独出画像（列类型、缺失、主指标、月度趋势、第一维度拆解）和常用问题。
- 多张表之间自动找可关联的公共列（同名列取值重叠度），只提示关联，不自动跨表硬算。
- 问答只做「表内」能确定算出来的事：总计/均值/最大最小/计数、按某个维度分组汇总、TopN 排名、按月份趋势、按某个值筛选。
- 不做同比、环比、归因、预测（语义不完整，硬编会错），会明确说答不了并给替代问法。
- 全部规则解析 + 确定性计算，不调大模型；同一张表同一问题结果恒定。
"""
import csv
import json
import os
import re
import shutil
import time

from .semantic import DATA_DIR

SINGLE_DIR = os.path.join(DATA_DIR, "single")
TABLES_DIR = os.path.join(SINGLE_DIR, "tables")
ACTIVE_PATH = os.path.join(SINGLE_DIR, "active.json")
INBOX_DIR = os.path.join(os.path.dirname(DATA_DIR), "我的表格")
LIBRARY_DIR = os.path.join(SINGLE_DIR, "library")
LIBRARY_INDEX = os.path.join(LIBRARY_DIR, "index.json")

MEASURE_KEYS = ("营收", "收入", "销售额", "营业额", "金额", "利润", "毛利", "费用", "成本",
                "总额", "合计", "数量", "单价", "amount", "revenue", "sales", "profit", "cost", "expense", "qty", "price")
DIM_KEYS = ("产品", "类别", "分类", "区域", "地区", "客户", "销售员", "业务员", "渠道", "部门", "类型", "行业", "城市", "等级", "status", "type")
TIME_KEYS = ("月", "日期", "时间", "年", "date", "month", "time", "day")
UNSUPPORTED_RE = re.compile(r"同比|环比|为什么|为何|归因|原因|下降|上升|预测|明年|下月|库存周转|净利率|回款率")
METRIC_WORDS = ("毛利率", "净利率", "利润率", "回款率", "达成率", "毛利", "利润", "成本", "费用",
                "营收", "收入", "销售额", "营业额", "金额", "数量", "单价")
_GENERIC_COLS = {"合计", "总额", "总金额", "金额", "总计", "小计", "total", "amount", "value", "数量", "qty"}


# ---------------- 值解析 ----------------
def _num(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if v is None:
        return None
    s = str(v).strip().replace(",", "").replace("，", "").replace("¥", "").replace("￥", "").replace("元", "").replace("%", "")
    s = re.sub(r"(件|个|只|台|套|箱|盒|袋|瓶|包|条|张|支|把|千克|公斤|吨|kg|KG|g|G)$", "", s).strip()
    if s in ("", "-", "—", "/", "NA", "N/A", "null", "None", "nan"):
        return None
    try:
        return float(s)
    except ValueError:
        return None


_MPATS = [
    re.compile(r"^(\d{4})[-/.](\d{1,2})(?:[-/.]\d{1,2})?(?:[ T].*)?$"),
    re.compile(r"^(\d{4})年(\d{1,2})月"),
    re.compile(r"^(\d{4})(\d{2})$"),
    re.compile(r"^(\d{1,2})/(\d{1,2})/(\d{4})(?:\s+.*)?$"),  # 美式 M/D/YYYY（Excel 英文版导出常见）
]


_TIME_NAME_HINTS = ("日期", "时间", "月份", "date", "time", "month", "day")
_EXCEL_EPOCH = None


def _is_time_name(name):
    cl = str(name or "").lower()
    return any(k in cl for k in _TIME_NAME_HINTS)


def _month(v, allow_serial=False):
    if v is None:
        return None
    if allow_serial and isinstance(v, (int, float)) or (allow_serial and str(v).strip().replace('.', '', 1).isdigit()):
        try:
            x = float(v)
            # Excel 日期序列号（1900 日期系统），常见区间 20000(1954) ~ 80000(2119)
            if 20000 <= x <= 80000:
                import datetime
                d0 = datetime.date(1899, 12, 30) + datetime.timedelta(days=int(x))
                return f"{d0.year:04d}-{d0.month:02d}"
        except Exception:
            pass
    if hasattr(v, "year") and hasattr(v, "month"):
        try:
            return f"{int(v.year):04d}-{int(v.month):02d}"
        except Exception:
            return None
    s = str(v).strip()
    if not s:
        return None
    for pi, p in enumerate(_MPATS):
        m = p.match(s)
        if m:
            if pi == 3:  # M/D/YYYY
                mo, y = int(m.group(1)), int(m.group(3))
            else:
                y, mo = int(m.group(1)), int(m.group(2))
            if 1990 <= y <= 2100 and 1 <= mo <= 12:
                return f"{y:04d}-{mo:02d}"
            return None
    return None


def _fmt(x, nd=2):
    if x is None:
        return "—"
    return f"{x:,.{nd}f}"


def _fmt_short(x):
    if x is None:
        return "—"
    ax = abs(x)
    if ax >= 100000000:
        return f"{x / 100000000:,.2f} 亿"
    if ax >= 10000:
        return f"{x / 10000:,.2f} 万"
    return f"{x:,.2f}"


def _stem(name):
    return os.path.splitext(os.path.basename(name or ""))[0]


def _short_base(name):
    """表的短标签：单文件表 = 去扩展名的文件名；多 sheet 表 = 文件名·sheet名（如 商品销售统计表·Sheet1）。"""
    name = name or ""
    if " · " in name:
        base, sheet = name.rsplit(" · ", 1)
        return f"{_stem(base)}·{sheet}"
    return _stem(name)


# ---------------- 读取 ----------------
_SUMMARY_RE = re.compile(r"^(合\s*计|总\s*计|小\s*计|总合计|total|sum|grand\s*total)", re.I)
_NOTE_RE = re.compile(r"^(注[:：]|说明[:：]?|备注[:：]?|数据来源[:：]?|资料来源[:：]?)")


def _cell_text(v):
    return "" if v is None else str(v).strip()


def _looks_data_row(r):
    """这一行像不像数据行：只要有 1 个能当数字/日期/普通短值就够。"""
    for v in r:
        if v is None:
            continue
        s = str(v).strip()
        if s == "":
            continue
        if _num(v) is not None or hasattr(v, "year"):
            return True
        if _month(s):
            return True
        return True
    return False


def _pick_header_index(all_rows, scan=15):
    """在前若干行里找真正的表头行：跳过合并大标题、空行、说明行；优先「文字多、下一行开始是数据」的行。"""
    limit = min(len(all_rows), scan)
    best = None
    for i in range(limit):
        r = all_rows[i] or []
        ne = [_cell_text(v) for v in r if _cell_text(v) != ""]
        if len(ne) < 2:
            continue
        nxt = [x for x in all_rows[i + 1:i + 6] if x and any(_cell_text(v) != "" for v in x)]
        if not nxt:
            continue
        # 表头通常文字为主：数字单元格扣分；下一行是数据行加分
        nums = 0
        for v in ne:
            if _num(v) is not None and not _month(v):
                nums += 1
        data_like = sum(1 for x in nxt if _looks_data_row(x))
        score = len(ne) * 2 + data_like * 1.5 - nums * 3
        # 下一行如果还是「几乎没有数字的文字行」，说明这一行更可能是分组表头，真正的表头在下一行
        nxt0 = nxt[0]
        nxt0_ne = [_cell_text(v) for v in nxt0 if _cell_text(v) != ""]
        nxt0_nums = sum(1 for v in nxt0_ne if _num(v) is not None and not _month(v))
        if nxt0_nums == 0 and len(nxt0_ne) >= 2:
            score -= 4
        elif nxt0_nums > 0:
            score += 3
        if _SUMMARY_RE.match(ne[0]) or _NOTE_RE.match(ne[0]):
            score -= 8
        # 候选行前面已经出现过「带数字的数据行」→ 这行多半是数据中间重复出现的表头，重罚
        before_data = 0
        for x in all_rows[:i]:
            if x and any(_num(v) is not None for v in x):
                before_data += 1
        score -= 6 * min(before_data, 2)
        if best is None or score > best[0]:
            best = (score, i)
    return best[1] if best else 0


def _rows_from_iter(it, report=None):
    """把整张表的行（含标题行 / 合并表头 / 合计行 / 注释行）清洗成 list[dict]。

    兼容真实工厂里常见的「脏表」：
    - 第一行是合并单元格的大标题 → 自动跳过，找到真正的表头行；
    - 两级表头（上一行是分组名、下一行是子列名）→ 合并成「分组_子列」；
    - 表头有空列/重名 → 自动补「列N」/「重名_2」；
    - 数据中间混着「合计 / 小计 / 总计」行、重复表头行、末尾「注：…」行 → 剔除。
    传入 report(dict) 时会记录清洗明细，供「清洗数据」面板展示。
    """
    rep = report if report is not None else {}
    rep.setdefault("skipped_before", [])
    rep.setdefault("merged_groups", [])
    rep.setdefault("renamed", [])
    rep.setdefault("summary_texts", [])
    rep.setdefault("note_texts", [])
    rep.setdefault("blank_removed", 0)
    rep.setdefault("summary_removed", 0)
    rep.setdefault("note_removed", 0)
    rep.setdefault("repeat_removed", 0)
    all_rows = [list(r) if r is not None else [] for r in it]
    rep["raw_rows"] = len(all_rows)
    nonempty = [r for r in all_rows if any(_cell_text(v) != "" for v in r)]
    if not nonempty:
        return []
    hi = _pick_header_index(all_rows)
    rep["header_row"] = hi + 1
    # 表头前面的行：大标题/说明/空行，记下来给面板看
    blank_before = 0
    for idx, r in enumerate(all_rows[:hi]):
        ne = [_cell_text(v) for v in r if _cell_text(v) != ""]
        if ne:
            rep["skipped_before"].append({"row": idx + 1, "text": " | ".join(ne)[:60]})
        else:
            blank_before += 1
    rep["blank_removed"] = blank_before
    header = [_cell_text(v) for v in all_rows[hi]]

    # 两级表头：本行有空列、上一行有分组名 → 向前填充分组名再拼成「分组_子列」
    if hi > 0 and any(h == "" for h in header):
        prev = [_cell_text(v) for v in all_rows[hi - 1]]
        prev_ne = [p for p in prev if p]
        hdr_ne = [h for h in header if h]
        if prev_ne and len(prev_ne) <= len(hdr_ne) and len(prev_ne) >= 1:
            filled, cur = [], ""
            for p in prev:
                cur = p or cur
                filled.append(cur)
            merged = []
            for g, sub in zip(filled, header):
                if sub == "":
                    sub = g or ""
                elif g and g != sub:
                    sub = f"{g}_{sub}"
                merged.append(sub)
            if any(merged):
                header = merged
                rep["merged_groups"] = [x for x in merged if x]
                # 上一行是分组表头，已参与合并，不算「被跳过的脏行」
                rep["skipped_before"] = [x for x in rep["skipped_before"] if x.get("row") != hi]

    # 去重 + 空列名补齐
    final, cnt = [], {}
    for i, x in enumerate(header):
        orig = x
        x = x or f"列{i + 1}"
        x = re.sub(r"\s+", "", x) if "\n" in x else x.replace("\n", "")
        if x in cnt:
            cnt[x] += 1
            x = f"{x}_{cnt[x]}"
        else:
            cnt[x] = 1
        if x != orig:
            rep["renamed"].append((orig or "（空）", x))
        final.append(x)

    rows = []
    for r in all_rows[hi + 1:]:
        vals = [r[j] if j < len(r) else "" for j in range(len(final))]
        texts = [_cell_text(v) for v in vals]
        if not any(texts):
            rep["blank_removed"] += 1
            continue
        ne = [t for t in texts if t != ""]
        first = ne[0] if ne else ""
        # 合计 / 小计 / 总计行
        if _SUMMARY_RE.match(first) and len(ne) <= max(2, len(final) - 1):
            rep["summary_removed"] += 1
            rep["summary_texts"].append(" | ".join(ne)[:50])
            continue
        # 注释行
        if _NOTE_RE.match(first) and len(ne) <= 2:
            rep["note_removed"] += 1
            rep["note_texts"].append(" | ".join(ne)[:50])
            continue
        # 数据中间重复出现的表头行（含两级表头重复：全是文字、没有数字/月份，且每个词都能对上最终列名或其一部分）
        same = sum(1 for a, b in zip(texts, final) if a != "" and a == b)
        if same >= max(2, len(ne) - 0) and all(_num(v) is None or _month(v) for v in ne):
            rep["repeat_removed"] += 1
            continue
        if len(ne) >= 2 and all(_num(v) is None for v in ne) and not any(_month(v) for v in texts if v):
            matched = sum(1 for t in ne if any(t == f or t in f for f in final))
            if matched >= max(2, len(ne) - 1):
                rep["repeat_removed"] += 1
                continue
        rows.append({final[i]: (vals[i] if vals[i] is not None else "") for i in range(len(final)) if final[i]})
    rep["final_rows"] = len(rows)
    rep["columns"] = final
    return rows


def _expand_single_col(rows):
    """整张表只有 1 列、但这列内容是「逗号 / 制表符 / 全角逗号」分隔的文本（CSV 被粘成一列）时，自动拆成多列。"""
    if not rows:
        return rows
    cols = list(rows[0].keys())
    if len(cols) != 1:
        return rows
    h = cols[0]
    sep = "\t" if "\t" in h else ("," if "," in h else ("，" if "，" in h else None))
    if not sep:
        return rows
    try:
        header = [x.strip() for x in next(csv.reader([h], delimiter=sep))]
    except Exception:
        return rows
    if len(header) < 2:
        return rows
    out = []
    for r in rows:
        v = str(r.get(cols[0], ""))
        try:
            parts = [p.strip() for p in next(csv.reader([v], delimiter=sep))]
        except Exception:
            parts = [p.strip() for p in v.split(sep)]
        if len(parts) == 1:
            continue  # 不像分隔行，跳过
        if len(parts) < len(header):
            parts += [""] * (len(header) - len(parts))
        out.append({header[i]: (parts[i] if i < len(parts) else "") for i in range(len(header))})
    return out if out else rows


def _xls_rows(path, sheet_index=None):
    """老版 .xls（BIFF）读取：用 xlrd 读出指定/第一个 sheet 的原始行；日期单元格转成 YYYY-MM 或 YYYY-MM-DD。"""
    try:
        import xlrd
    except ImportError:
        raise ValueError("读取 .xls 需要 xlrd：pip install xlrd（或把表另存为 .xlsx）")
    bk = xlrd.open_workbook(path)
    idx = 0 if sheet_index is None else sheet_index
    if idx < 0 or idx >= bk.nsheets:
        idx = 0
    sh = bk.sheet_by_index(idx)
    out = []
    for r in range(sh.nrows):
        vals = []
        for c in range(sh.ncols):
            cell = sh.cell(r, c)
            v = cell.value
            if cell.ctype == xlrd.XL_CELL_DATE:
                try:
                    dt = xlrd.xldate_as_datetime(v, bk.datemode)
                    v = dt.strftime("%Y-%m") if (dt.day == 1 and dt.hour == 0 and dt.minute == 0) else dt.strftime("%Y-%m-%d")
                except Exception:
                    pass
            elif cell.ctype == xlrd.XL_CELL_EMPTY or cell.ctype == xlrd.XL_CELL_BLANK:
                v = ""
            elif isinstance(v, float) and v == int(v) and abs(v) < 1e15:
                v = int(v)
            vals.append(v)
        out.append(vals)
    return out


def _xls_sheets(path):
    """返回 [(sheet名, 原始行列表)]，只保留有内容的 sheet。"""
    import xlrd
    bk = xlrd.open_workbook(path)
    out = []
    for i, sn in enumerate(bk.sheet_names()):
        rows = _xls_rows(path, i)
        if any(any(_cell_text(v) != "" for v in r) for r in rows):
            out.append((sn, rows))
    return out


def _read_rows(path):
    """读 csv / xlsx / xls 的第一个有数据的 sheet 成 list[dict]（值保持原样，自动拆单列 CSV）。"""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xls":
        for sn, rows in _xls_sheets(path):
            cleaned = _expand_single_col(_rows_from_iter(rows))
            if cleaned:
                return cleaned
        return []
    if ext == ".csv":
        for enc in ("utf-8-sig", "gbk", "utf-8"):
            try:
                with open(path, encoding=enc, newline="") as f:
                    raw = [r for r in csv.reader(f)]
                rows = []
                for r in raw:
                    if any(str(v).strip() for v in r):
                        rows.append(r)
                return _expand_single_col(_rows_from_iter(rows))
            except UnicodeDecodeError:
                continue
        raise ValueError("CSV 编码识别失败")
    if ext in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            for ws in wb.worksheets:
                rows = _expand_single_col(_rows_from_iter(ws.iter_rows(values_only=True)))
                if rows:
                    return rows
            return []
        finally:
            wb.close()
    raise ValueError(f"不支持的格式：{ext}")


def _read_all_tables(path):
    """一个文件里的所有表：csv = 1 张；xlsx = 每个有数据的 sheet 各算 1 张。返回 [(显示名, rows), ...]。"""
    base = os.path.basename(path)
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        return [(base, _read_rows(path))]
    if ext == ".xls":
        found = [(sn, _expand_single_col(_rows_from_iter(rows))) for sn, rows in _xls_sheets(path)]
        found = [(sn, rows) for sn, rows in found if rows]
        if len(found) <= 1:
            return [(base, found[0][1])] if found else []
        return [(f"{base} · {sn}", rows) for sn, rows in found]
    if ext in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True, data_only=True)
        found = []
        try:
            for ws in wb.worksheets:
                rows = _expand_single_col(_rows_from_iter(ws.iter_rows(values_only=True)))
                if rows:
                    found.append((ws.title, rows))
        finally:
            wb.close()
        if len(found) <= 1:
            return [(base, found[0][1])] if found else []
        return [(f"{base} · {sn}", rows) for sn, rows in found]
    raise ValueError(f"不支持的格式：{ext}")


# ---------------- active 清单 ----------------
def _load_active():
    try:
        with open(ACTIVE_PATH, encoding="utf-8") as f:
            a = json.load(f)
    except Exception:
        return None
    if not a.get("active"):
        return None
    # 兼容旧版单表结构：{active, name, csv}
    if not a.get("tables") and a.get("csv"):
        a["tables"] = [{"name": a.get("name") or os.path.basename(a["csv"]), "csv": a["csv"],
                        "created_at": a.get("created_at", "")}]
    tabs = []
    for t in a.get("tables") or []:
        p = os.path.join(DATA_DIR, t.get("csv", ""))
        if os.path.exists(p):
            tabs.append({"name": t.get("name") or os.path.basename(p), "csv": t["csv"], "path": p,
                         "created_at": t.get("created_at", ""), "src": t.get("src", ""),
                         "health": t.get("health") or {},
                         "derived": bool(t.get("derived")), "from_library": bool(t.get("from_library")),
                         "trim_applied": bool(t.get("trim_applied"))})
    if not tabs:
        return None
    return {"active": True, "tables": tabs, "updated_at": a.get("updated_at", "")}


def active_tables():
    a = _load_active()
    return a["tables"] if a else []


def is_active():
    return bool(active_tables())


# ---------------- 表库：导入过的表自动存一份，平时不显示，要用时可勾选载入 ----------------
def _library_load():
    try:
        with open(LIBRARY_INDEX, encoding="utf-8") as f:
            d = json.load(f)
        items = d.get("tables") if isinstance(d, dict) else d
        return items if isinstance(items, list) else []
    except Exception:
        return []


def _library_save(items):
    os.makedirs(LIBRARY_DIR, exist_ok=True)
    with open(LIBRARY_INDEX, "w", encoding="utf-8") as f:
        json.dump({"tables": items}, f, ensure_ascii=False, indent=2)


def _library_add_one(name, csv_path, rows=None, cols=None, created_at=None):
    """把一份表结构 CSV 存进表库（按文件内容去重）。返回 True 表示新增。"""
    try:
        if not name or not os.path.isfile(csv_path):
            return False
        import hashlib
        h = hashlib.sha1(open(csv_path, "rb").read()).hexdigest()
        items = _library_load()
        if any(it.get("hash") == h for it in items):
            return False
        os.makedirs(LIBRARY_DIR, exist_ok=True)
        lid = h[:12]
        n = 2
        while any(it.get("id") == lid for it in items):
            lid = h[:12] + f"_{n}"; n += 1
        fn = f"{lid}.csv"
        dst = os.path.join(LIBRARY_DIR, fn)
        shutil.copy2(csv_path, dst)
        if rows is None:
            try:
                rows = max(0, sum(1 for _ in open(csv_path, encoding="utf-8-sig", errors="ignore")) - 1)
            except Exception:
                rows = 0
        if cols is None:
            try:
                with open(csv_path, encoding="utf-8-sig") as f:
                    cols = len(next(csv.reader(f)))
            except Exception:
                cols = 0
        items.append({"id": lid, "name": str(name), "csv": os.path.join("single", "library", fn),
                      "hash": h, "rows": int(rows or 0), "cols": int(cols or 0),
                      "created_at": created_at or time.strftime("%Y-%m-%d %H:%M:%S")})
        _library_save(items)
        return True
    except Exception:
        return False


def _library_add_active():
    """把当前分析列表里还没有进表库的表补存一份。"""
    added = 0
    for t in active_tables():
        p0 = os.path.join(DATA_DIR, t.get("csv", "") or "")
        if _library_add_one(t.get("name") or os.path.basename(p0), p0, created_at=t.get("created_at")):
            added += 1
    return added


def library_list():
    try:
        _library_add_active()
    except Exception:
        pass
    items = _library_load()
    items = sorted(items, key=lambda x: x.get("created_at") or "", reverse=True)
    return {"count": len(items), "tables": items}


def library_load(ids):
    """把勾选的历史表载入为当前分析表（替换当前列表，不动表库）。"""
    ids = [str(x) for x in (ids or [])]
    items = _library_load()
    chosen = [it for it in items if it.get("id") in ids]
    if not chosen:
        raise ValueError("请先勾选要载入的历史表")
    try:
        _library_add_active()  # 替换前先把当前表补存进表库，避免丢
    except Exception:
        pass
    os.makedirs(TABLES_DIR, exist_ok=True)
    tabs = []
    for it in chosen:
        src = os.path.join(DATA_DIR, it.get("csv", "") or "")
        if not os.path.isfile(src):
            continue
        fn = f"t_lib_{it.get('id')}.csv"
        dst = os.path.join(TABLES_DIR, fn)
        try:
            shutil.copy2(src, dst)
        except Exception:
            continue
        tabs.append({"name": it.get("name") or fn, "csv": os.path.join("single", "tables", fn),
                     "src": "", "from_library": True, "created_at": it.get("created_at", "")})
    if not tabs:
        raise ValueError("所选历史表的文件已不存在，可能归档目录被清理过")
    _save_active_raw({"tables": tabs})
    prof = profile()
    prof["tables_meta"] = _tables_list_out()
    return prof


def clear_active():
    try:
        _library_add_active()  # 切回经营分析前，先把当前表存进表库，之后可随时勾选载回
    except Exception:
        pass
    if os.path.exists(ACTIVE_PATH):
        try:
            with open(ACTIVE_PATH, encoding="utf-8") as f:
                a = json.load(f)
            a["active"] = False
            a["cleared_at"] = time.strftime("%Y-%m-%d %H:%M:%S")
            with open(ACTIVE_PATH, "w", encoding="utf-8") as f:
                json.dump(a, f, ensure_ascii=False, indent=2)
        except Exception:
            pass
    return {"active": False}


def archive_inbox():
    """把「我的表格」里已拖入的表格挪到 data/single/archive_时间\\，避免下次拖表时混进旧表（不动 把表格放这里.txt）。"""
    if not os.path.isdir(INBOX_DIR):
        return 0
    exts = (".csv", ".xlsx", ".xlsm", ".xls")
    files = [f for f in os.listdir(INBOX_DIR) if not f.startswith(("~$", ".")) and os.path.splitext(f)[1].lower() in exts]
    if not files:
        return 0
    dst = os.path.join(SINGLE_DIR, "archive_" + time.strftime("%Y%m%d_%H%M%S"))
    os.makedirs(dst, exist_ok=True)
    for f in files:
        try:
            shutil.move(os.path.join(INBOX_DIR, f), os.path.join(dst, f))
        except Exception:
            pass
    return len(files)


def _is_id_like_name(name):
    cl = re.sub(r"[\s_\-]+", "", str(name or "").lower())
    return (cl in ("id", "序号", "编号", "no", "index", "rowid") or cl.endswith(("id", "编号", "序号", "单号", "号码"))
            or cl.startswith(("订单号", "单号", "编号", "序号")))


def _xlsx_formula_health(path):
    """检查 xlsx 里「公式单元格但没有缓存计算结果」的列（DataOnly 读取会变成空，被跳过）。返回 {sheet: [{col, cells}]}。"""
    out = {}
    if os.path.splitext(path)[1].lower() not in (".xlsx", ".xlsm"):
        return out
    try:
        from openpyxl import load_workbook
        wbf = load_workbook(path, read_only=True, data_only=False)
        wbv = load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return out
    try:
        for wsf, wsv in zip(wbf.worksheets, wbv.worksheets):
            counts, first_rows = {}, []
            try:
                for ri, (rf, rv) in enumerate(zip(wsf.iter_rows(values_only=True), wsv.iter_rows(values_only=True))):
                    if ri < 20:
                        first_rows.append(list(rv) if rv is not None else [])
                    if not rf:
                        continue
                    for ci, v in enumerate(rf):
                        if isinstance(v, str) and v.startswith("="):
                            cached = rv[ci] if (rv is not None and ci < len(rv)) else None
                            if cached is None or str(cached).strip() == "":
                                counts[ci] = counts.get(ci, 0) + 1
            except Exception:
                continue
            if counts:
                hi = _pick_header_index(first_rows) if first_rows else 0
                hdr = first_rows[hi] if hi < len(first_rows) else []
                cols = []
                for ci, cnt in sorted(counts.items()):
                    nm = _cell_text(hdr[ci]) if ci < len(hdr) and _cell_text(hdr[ci]) else f"第{ci + 1}列"
                    cols.append({"col": nm, "cells": cnt})
                out[wsf.title] = cols
    finally:
        try: wbf.close()
        except Exception: pass
        try: wbv.close()
        except Exception: pass
    return out


def _table_health(rows, formula_cols):
    """数据体检：公式未缓存列 + 多余空格。返回 health dict 与 warnings 文本列表。"""
    space_cells, examples = 0, []
    for r in rows:
        for k, v in r.items():
            if isinstance(v, str) and (v != v.strip() or "  " in v or "\t" in v):
                space_cells += 1
                if len(examples) < 4 and v.strip() not in examples:
                    examples.append(v.strip()[:24])
    formula_cols = formula_cols or []
    warnings = []
    if formula_cols:
        names = "、".join(f"「{x['col']}」({x['cells']}格)" for x in formula_cols[:5])
        if len(formula_cols) > 5: names += "等"
        warnings.append(f"发现 {len(formula_cols)} 列公式没有计算结果，导入时会跳过：{names}。请用 Excel/WPS 重新计算后另存，或把公式列粘贴为数值再拖入")
    if space_cells:
        warnings.append(f"发现 {space_cells} 个单元格有多余空格（如「{examples[0] if examples else ''}」），可点「🧹 清洗数据」一键整理")
    return {"formula_missing": formula_cols, "space_cells": space_cells,
            "space_examples": examples, "warnings": warnings}


def _trim_cell(v, id_col=False):
    if not isinstance(v, str):
        return v
    nv = re.sub(r"\s+", " ", v).strip()
    if id_col:
        nv = re.sub(r"\s+", "", nv)
    return nv


def register_tables(file_tuples, display_names=None):
    """把一批上传的文件存成当前分析表（CSV 副本），返回多表画像。

    file_tuples: [src_path, ...]；display_names 与之一一对应（默认取文件名）。
    """
    tabs = []
    errors = []
    used_fn = set()
    for i, src in enumerate(file_tuples):
        disp = (display_names[i] if display_names else None) or os.path.basename(src)
        try:
            parts = _read_all_tables(src)  # xlsx 多个 sheet 会拆成多张表
        except Exception as e:
            errors.append(f"{disp}：读不了（{e}）")
            continue
        fhealth = _xlsx_formula_health(src) if os.path.splitext(src)[1].lower() in (".xlsx", ".xlsm") else {}
        for sub_name, rows in parts:
            sheet_key = sub_name.rsplit(" · ", 1)[-1] if " · " in sub_name else sub_name
            if sheet_key in fhealth:
                fcols = fhealth[sheet_key]
            elif sub_name in fhealth:
                fcols = fhealth[sub_name]
            elif len(fhealth) == 1:
                fcols = next(iter(fhealth.values()))
            else:
                fcols = []
            health = _table_health(rows, fcols)
            # 单 sheet 文件用调用方给的显示名；多 sheet 用「文件名 · sheet名」
            name = disp if len(parts) == 1 else sub_name.replace(os.path.basename(src), disp, 1)
            if not rows:
                errors.append(f"{name}：没有读到数据行（第一行要当表头，下面至少一行数据）")
                continue
            cols = []
            for r in rows:
                for k in r.keys():
                    if k not in cols:
                        cols.append(k)
            cols = [c for c in cols if any(str(r.get(c, "")).strip() != "" for r in rows)] or cols
            os.makedirs(TABLES_DIR, exist_ok=True)
            stem = re.sub(r"[^\w\u4e00-\u9fff.-]+", "_", _stem(name))[:40] or "table"
            fn = f"t_{stem}.csv"
            n = 2
            while fn in used_fn:
                fn = f"t_{stem}_{n}.csv"
                n += 1
            used_fn.add(fn)
            dst = os.path.join(TABLES_DIR, fn)
            with open(dst, "w", encoding="utf-8-sig", newline="") as f:
                w = csv.DictWriter(f, fieldnames=cols, extrasaction="ignore")
                w.writeheader()
                for r in rows:
                    w.writerow({c: r.get(c, "") for c in cols})
            created_at = time.strftime("%Y-%m-%d %H:%M:%S")
            tabs.append({"name": name, "csv": os.path.join("single", "tables", fn),
                         "src": os.path.abspath(src), "health": health,
                         "created_at": created_at})
            _library_add_one(name, dst, len(rows), len(cols), created_at)
    if not tabs:
        return {"active": False, "error": "；".join(errors) or "没有可分析的表"}
    os.makedirs(SINGLE_DIR, exist_ok=True)
    with open(ACTIVE_PATH, "w", encoding="utf-8") as f:
        json.dump({"active": True, "tables": tabs, "updated_at": time.strftime("%Y-%m-%d %H:%M:%S")},
                  f, ensure_ascii=False, indent=2)
    p = profile()
    if errors:
        p["errors"] = errors
    return p


def register_table(src_path, display_name=None):
    """单表兼容入口。"""
    return register_tables([src_path], [display_name] if display_name else None)


# ---------------- 画像 ----------------
def _analyze_rows(rows, cfg=None):
    cfg = cfg or {}
    over_types = cfg.get("types") or {}
    cols = list(rows[0].keys()) if rows else []
    n = len(rows)
    cols_meta = []
    num_cols, time_cols, dim_cols = [], [], []
    for c in cols:
        vals = [r.get(c, "") for r in rows]
        nonempty = [v for v in vals if str(v).strip() != ""]
        missing = n - len(nonempty)
        nums = [_num(v) for v in nonempty]
        nums_ok = [x for x in nums if x is not None]
        _is_tn = _is_time_name(c)
        months = [_month(v, _is_tn) for v in nonempty]
        months_ok = [x for x in months if x]
        distinct = len({str(v).strip() for v in nonempty})
        # 自动判类型（日期列优先识别：兼容 Excel 数字序列号、M/D/YYYY）
        if len(nonempty) > 0 and _is_tn and len(months_ok) >= 0.6 * len(nonempty):
            auto = "month"
        elif len(nonempty) > 0 and len(nums_ok) >= 0.8 * len(nonempty) and nums_ok:
            auto = "number"
        elif len(nonempty) > 0 and (len(months_ok) >= 0.6 * len(nonempty) or
                                    (any(k in str(c).lower() for k in TIME_KEYS) and len(months_ok) > 0)):
            auto = "month"
        else:
            auto = "text"
        ov = str(over_types.get(c) or "")
        typ = ov if ov in ("number", "month", "text") else auto
        stats = None
        if typ == "number":
            st_nums = nums_ok if nums_ok else ([float(s) for s in (re.sub(r"[^0-9.\-]", "", str(v)) for v in nonempty) if re.match(r"^-?\d+(\.\d+)?$", s)] if ov else [])
            if st_nums:
                stats = {"sum": round(sum(st_nums), 2), "avg": round(sum(st_nums) / len(st_nums), 2),
                         "max": max(st_nums), "min": min(st_nums)}
            num_cols.append(c)
        elif typ == "month":
            time_cols.append(c)
        else:
            dim_cols.append(c)
        top_vals = []
        if typ == "text":
            cnt = {}
            for v in nonempty:
                s = str(v).strip()
                cnt[s] = cnt.get(s, 0) + 1
            top_vals = sorted(cnt.items(), key=lambda x: -x[1])[:5]
        cols_meta.append({"name": c, "type": typ, "missing": missing, "distinct": distinct,
                          "stats": stats, "top_values": top_vals})

    def _is_id_like(c):
        cl = re.sub(r"[\s_\-]+", "", str(c).lower())
        return (cl in ("id", "序号", "编号", "no", "index", "rowid") or cl.endswith(("id", "编号", "序号", "单号", "号码"))
                or cl.startswith(("订单号", "单号", "编号", "序号")))

    def mscore(c):
        cl = re.sub(r"[\s_\-]+", "", str(c).lower())
        if _is_id_like(c) or _is_time_name(c):
            return -99  # 编号 / 日期列不能当主指标（否则会出现「订单号合计」「日期合计」这种荒唐结果）
        if any(k in cl for k in ("销售额", "营业收入", "营收", "收入", "营业额", "销售金额", "金额", "总额", "合计", "revenue", "sales", "amount", "total", "gmv", "turnover")):
            return 6
        if any(k in cl for k in ("利润", "毛利", "profit", "gross")):
            return 5
        if any(k in cl for k in ("数量", "销量", "qty", "quantity", "units", "count")):
            return 3
        if any(k in cl for k in ("单价", "价格", "price")):
            return 2
        if any(k in cl for k in ("成本", "费用", "cost", "expense", "fee")):
            return 2
        return 0
    measure_cols = [c for c in num_cols if mscore(c) > -50]
    measure_cols = sorted(measure_cols, key=lambda c: (-mscore(c), -(next((x["stats"] or {}).get("sum", 0) for x in cols_meta if x["name"] == c))))
    ov_measure = cfg.get("measure")
    measure = ov_measure if (ov_measure and ov_measure in measure_cols) else (measure_cols[0] if measure_cols else None)
    time_col = None
    ov_tc = cfg.get("time_col")
    if ov_tc and ov_tc in cols:
        time_col = ov_tc
    else:
        for c in time_cols:
            vals = [r.get(c, "") for r in rows]
            if sum(1 for v in vals if _month(v, _is_time_name(c))) >= max(2, 0.6 * sum(1 for v in vals if str(v).strip() != "")):
                time_col = c
                break
    dims = []
    for c in dim_cols:
        cm = next(x for x in cols_meta if x["name"] == c)
        # 手动指定成维度（类型覆盖为文本）时放宽唯一值上限
        hi = 60 if str(over_types.get(c) or "") == "text" else 40
        if 2 <= cm["distinct"] <= hi:
            dims.append(c)
    def dscore(c):
        return sum(2 for k in DIM_KEYS if k in c.lower())
    dims_sorted = sorted(dims, key=lambda c: -dscore(c))
    return {"rows": n, "cols": len(cols), "columns": cols_meta, "num_cols": num_cols,
            "time_col": time_col, "measure": measure, "measure_cols": measure_cols,
            "dims": dims_sorted, "all_dims": dim_cols}


def _group_sum(rows, dim, measure):
    agg, cnt = {}, {}
    for r in rows:
        k = str(r.get(dim, "")).strip() or "（空）"
        x = _num(r.get(measure))
        agg[k] = agg.get(k, 0.0) + (x if x is not None else 0.0)
        cnt[k] = cnt.get(k, 0) + 1
    items = sorted(agg.items(), key=lambda kv: -kv[1])
    return items, cnt


def _month_sum(rows, time_col, measure):
    agg = {}
    for r in rows:
        m = _month(r.get(time_col), _is_time_name(time_col))
        if not m:
            continue
        x = _num(r.get(measure))
        agg[m] = agg.get(m, 0.0) + (x if x is not None else 0.0)
    return sorted(agg.items())


def _chart_scale(values):
    mx = max((abs(v) for v in values), default=0)
    if mx >= 100000:
        return 10000.0, "万"
    return 1.0, ""


def _auto_insights(meta, rows):
    ins = []
    cs = meta["columns"]
    miss_cols = [c for c in cs if c["missing"] > 0]
    ins.append(f"共 {meta['rows']:,} 行 × {meta['cols']} 列；数值列 {len(meta['num_cols'])} 个，可分组维度 {len(meta['dims'])} 个"
               + (f"，时间列「{meta['time_col']}」" if meta["time_col"] else "，未识别到时间列"))
    if miss_cols:
        tot = sum(c["missing"] for c in cs)
        ins.append("缺失值：" + "、".join(f"{c['name']} 缺 {c['missing']}" for c in miss_cols[:4]) + f"（合计 {tot} 格）")
    m = meta["measure"]
    if m:
        st = next(x for x in cs if x["name"] == m)["stats"]
        ins.append(f"主指标「{m}」合计 {_fmt_short(st['sum'])}，均值 {_fmt(st['avg'])}，最大 {_fmt(st['max'])}，最小 {_fmt(st['min'])}")
        tc = meta["time_col"]
        if tc:
            ms = _month_sum(rows, tc, m)
            if len(ms) >= 2:
                hi = max(ms, key=lambda x: x[1]); lo = min(ms, key=lambda x: x[1])
                ins.append(f"按「{tc}」汇总跨 {len(ms)} 个月（{ms[0][0]} ~ {ms[-1][0]}）：最高 {hi[0]}（{_fmt_short(hi[1])}），最低 {lo[0]}（{_fmt_short(lo[1])}）")
        if meta["dims"]:
            dm = meta["dims"][0]
            items, _ = _group_sum(rows, dm, m)
            total = sum(v for _, v in items)
            if items and abs(total) > 1e-9 and len(items) >= 2:
                top1 = items[0]
                top3 = sum(v for _, v in items[:3]) / total * 100
                ins.append(f"按「{dm}」看，「{top1[0]}」最高（{_fmt_short(top1[1])}，占 {top1[1] / total * 100:.1f}%）；前 3 项合计 {top3:.1f}%")
    high_card = [c["name"] for c in cs if c["type"] == "text" and c["distinct"] > 40]
    if high_card:
        ins.append("取值很多的列（不适合直接分组，已跳过）：" + "、".join(high_card[:4]))
    return ins


def _samples(meta):
    s = []
    m = meta["measure"]
    if m:
        s.append(f"{m}合计多少")
        s.append(f"平均{m}是多少")
        if meta["dims"]:
            s.append(f"按{meta['dims'][0]}看{m}")
            s.append(f"Top5 {meta['dims'][0]} {m}")
        if meta["time_col"]:
            s.append(f"各月{m}趋势")
    else:
        s.append("这张表有多少行")
    return s[:5]


def _table_profile(name, rows, meta, created_at="", health=None):
    cols_meta = meta["columns"]
    stats_rows = []
    for c in cols_meta:
        tcn = {"number": "数值", "month": "时间", "text": "文本"}[c["type"]]
        if c["type"] == "number" and c["stats"]:
            st = c["stats"]
            extra = f"合计 {_fmt(st['sum'])} · 均值 {_fmt(st['avg'])}"
        elif c["type"] == "text" and c["top_values"]:
            extra = "取值：" + "、".join(f"{k}({v})" for k, v in c["top_values"][:3])
        else:
            extra = ""
        stats_rows.append([c["name"], tcn, f"{c['distinct']:,}", str(c["missing"]), extra])
    trend = None
    m = meta["measure"]
    if m and meta["time_col"]:
        ms = _month_sum(rows, meta["time_col"], m)
        if len(ms) >= 2:
            scale, unit = _chart_scale([v for _, v in ms])
            trend = {"title": f"「{m}」各月趋势", "labels": [x[0] for x in ms],
                     "values": [round(v / scale, 2) for _, v in ms], "unit": unit}
    top = None
    if m and meta["dims"]:
        dm = meta["dims"][0]
        items, _ = _group_sum(rows, dm, m)
        items = items[:12]
        scale, unit = _chart_scale([v for _, v in items])
        top = {"title": f"按「{dm}」看「{m}」（Top{len(items)}）", "dim": dm, "labels": [k for k, _ in items],
               "values": [round(v / scale, 2) for _, v in items], "unit": unit}
    return {"name": name, "stem": _short_base(name), "created_at": created_at, "health": health or {},
            "rows": meta["rows"], "cols": meta["cols"], "columns": cols_meta,
            "time_col": meta["time_col"], "measure": m, "measure_cols": meta["measure_cols"],
            "dims": meta["dims"], "insights": _auto_insights(meta, rows),
            "stats_table": {"columns": ["字段", "类型", "去重值", "缺失", "合计 / 均值 / 取值样例"], "rows": stats_rows},
            "trend": trend, "top": top, "samples": _samples(meta)}


def _relations(tables):
    """表之间自动找关联：同名列的取值重叠度（>=30% 且至少 2 个共同取值）。"""
    out = []
    for i in range(len(tables)):
        for j in range(i + 1, len(tables)):
            a, b = tables[i], tables[j]
            cols_a = [c["name"] for c in a["meta"]["columns"]]
            cols_b = set(c["name"] for c in b["meta"]["columns"])
            best = None
            for c in cols_a:
                if c not in cols_b:
                    continue
                va = {str(r.get(c, "")).strip() for r in a["rows"] if str(r.get(c, "")).strip()}
                vb = {str(r.get(c, "")).strip() for r in b["rows"] if str(r.get(c, "")).strip()}
                if not va or not vb:
                    continue
                inter = va & vb
                ratio = len(inter) / min(len(va), len(vb))
                if len(inter) >= 2 and ratio >= 0.3:
                    if best is None or ratio > best["ratio_f"]:
                        best = {"key": c, "shared": len(inter), "ratio_f": ratio,
                                "left_distinct": len(va), "right_distinct": len(vb)}
            if best:
                out.append({"a": a["name"], "b": b["name"], "key": best["key"], "shared": best["shared"],
                            "ratio": round(best["ratio_f"] * 100),
                            "text": f"「{best['key']}」有 {best['shared']} 个相同取值（覆盖较小一方的 {round(best['ratio_f'] * 100)}%）"})
    return out


def _datasets():
    out = []
    for i, t in enumerate(active_tables()):
        rows = _read_rows(t["path"])
        cfg = _cfg_for(t["name"])
        calc_err = None
        if cfg.get("calc"):
            try:
                rows = _apply_calc(rows, cfg["calc"])
            except Exception as e:
                calc_err = str(e)
        meta = _analyze_rows(rows, cfg)
        out.append({"id": f"t{i + 1}", "name": t["name"], "stem": _stem(t["name"]),
                    "path": t["path"], "created_at": t.get("created_at", ""), "rows": rows, "meta": meta,
                    "cfg": cfg, "calc_err": calc_err})
    return out


def profile():
    ds = _datasets()
    if not ds:
        return {"active": False}
    health_by_name = {t["name"]: (t.get("health") or {}) for t in active_tables()}
    tabs = []
    for d in ds:
        p = _table_profile(d["name"], d["rows"], d["meta"], d["created_at"], health_by_name.get(d["name"]))
        p["id"] = d["id"]
        tabs.append(p)
    relations = _relations(ds) if len(ds) > 1 else []
    if len(tabs) == 1:
        samples = tabs[0]["samples"]
    else:
        samples = []
        for t in tabs:
            for s in t["samples"][:3]:
                samples.append(f"{t['stem']}：{s}")
        samples = samples[:5]
    return {"active": True, "count": len(tabs), "tables": tabs, "relations": relations, "samples": samples,
            "updated_at": (_load_active() or {}).get("updated_at", "")}


# ---------------- 通用问数 ----------------
# 中文问法 ↔ 英文列名：表的列是英文（qty / sales / customer…）时，中文提问也能对上
_EN_ALIAS = {
    "数量": ("qty", "quantity", "count", "num"),
    "销售额": ("sales", "revenue", "amount", "gmv", "turnover"),
    "营收": ("revenue", "sales", "income"), "收入": ("revenue", "income", "sales"),
    "金额": ("amount", "value", "total"), "利润": ("profit", "margin"),
    "毛利": ("gross_profit", "gross"), "成本": ("cost",),
    "费用": ("expense", "fee", "cost"), "单价": ("price", "unit_price"),
    "客户": ("customer", "client"), "产品": ("product", "item", "sku"),
    "类别": ("category", "type", "class"), "区域": ("region", "area", "zone"),
    "地区": ("region", "area"), "销售员": ("salesperson", "sales_rep", "seller"),
    "部门": ("department", "dept"), "渠道": ("channel", "source", "platform"), "来源": ("source", "channel"),
    "状态": ("status", "state"), "国家": ("country",), "公司": ("company",), "商品": ("product", "item", "sku", "goods"),
    "产品名称": ("product_name", "product", "item"), "订单状态": ("status", "order_status", "state"),
    "月份": ("month",), "日期": ("date", "day"), "时间": ("time", "date"),
}


def _alias_hit(q, cols):
    """问题里出现中文词（客户/数量/销售额…）时，按别名表找对应的英文列。"""
    ql = q.lower()
    for cn, ens in _EN_ALIAS.items():
        if cn in q:
            for c in cols:
                cl = c.lower()
                if cl in ens or any(e in cl for e in ens if len(e) >= 3):
                    return c
    return None


def _match_measure(q, meta):
    cols = meta["measure_cols"]
    # 长列名优先：避免问题里的「管理费用合计多少」被短列名「合计」先截胡
    for c in sorted(cols, key=len, reverse=True):
        if c.lower() in q.lower():
            return c
    for kw in ("营收", "收入", "销售额", "营业额", "金额", "毛利", "利润", "费用", "成本", "数量", "单价"):
        if kw in q:
            hit = next((c for c in cols if kw in c), None)
            if hit:
                return hit
    return _alias_hit(q, cols)


def _find_dim(q, meta, rows):
    m = re.search(r"(?:按|各|每|分)\s*([\w\u4e00-\u9fff]+)", q)
    cand_hint = m.group(1) if m else ""
    for d in meta["all_dims"] + ([meta["time_col"]] if meta["time_col"] else []):
        if d in q or (cand_hint and (cand_hint in d or d in cand_hint)) or d.lower() in q.lower():
            return d, None
    if re.search(r"各月|按月|每月|月度|趋势|月份", q) and meta["time_col"]:
        return meta["time_col"], None
    ali = _alias_hit(q, meta["all_dims"] + ([meta["time_col"]] if meta["time_col"] else []))
    if ali:
        return ali, None
    for d in meta["all_dims"]:
        vals = {str(r.get(d, "")).strip() for r in rows}
        for v in sorted(vals, key=len, reverse=True):
            if len(v) >= 2 and v in q:
                return None, (d, v)
    return None, None


def _base_ans(kind, headline, ready=True):
    return {"type": kind, "ready": ready, "headline": headline, "understanding": {},
            "kpis": [], "chart": None, "table": None, "bullets": [], "basis": "",
            "suggestions": [], "confidence": {"level": "高", "score": 90,
                                               "note": "规则解析 + 对表内数值的确定性计算"}}


def _attach(meta, name, ans, dim=None, measure=None, note=None):
    basis = f"只使用表「{name}」（{meta['rows']:,} 行）。"
    if measure:
        basis += f"口径：对「{measure}」按数值直接求和/平均/计数（空值不参与）；"
    if dim:
        basis += f"分组维度「{dim}」，组内按「{measure}」求和后降序排列；"
    if note:
        basis += note + "；"
    basis += "未套用经营分析三表口径，也不做同比/归因。"
    ans["basis"] = basis
    return ans


def _pick_table(q, ds):
    """多张表时判断问题在问哪张表：表名命中优先，其次按列名/维度值打分；有歧义返回 (None, 候选)。"""
    if len(ds) == 1:
        return ds[0], None
    ql = q.lower()

    def _name_hit(d):
        if d["name"].lower() in ql or d["stem"].lower() in ql:
            return True
        # 多 sheet 表：问题只提了 sheet 名（如「Sheet1」）也算点名
        if " · " in d["name"]:
            sheet = d["name"].rsplit(" · ", 1)[1].strip().lower()
            if len(sheet) >= 2 and sheet in ql:
                return True
        return False

    name_hits = [d for d in ds if _name_hit(d)]
    if len(name_hits) == 1:
        return name_hits[0], None
    scores = {}
    for d in ds:
        m = d["meta"]
        s = 0
        for c in m["measure_cols"]:
            if c.lower() in ql:
                # 「合计 / 金额 / 数量」这类通用列名区分度低，权重降到 1
                s += 3 if c not in _GENERIC_COLS else 1
        for c in m["all_dims"]:
            if c.lower() in ql:
                s += 2
        if m["time_col"] and m["time_col"].lower() in ql:
            s += 2
        if _alias_hit(q, m["measure_cols"]):
            s += 3
        if _alias_hit(q, m["all_dims"]):
            s += 2
        vals = set()
        for dim in m["all_dims"]:
            if next((x for x in m["columns"] if x["name"] == dim), {}).get("distinct", 0) <= 60:
                for r in d["rows"][:500]:
                    v = str(r.get(dim, "")).strip()
                    if len(v) >= 2:
                        vals.add(v)
        if any(v.lower() in ql for v in vals):
            s += 2
        scores[d["id"]] = s
    best = max(scores.values()) if scores else 0
    if best > 0:
        top = [d for d in ds if scores[d["id"]] == best]
        if len(top) == 1:
            return top[0], None
    return None, ds


def _suggest_for(d, ds):
    base = _samples(d["meta"])
    if len(ds) > 1:
        return [f"{d['stem']}：{s}" for s in base[:3]]
    return base[:3]


def answer_table(question):
    q = str(question or "").strip()
    ds = _datasets()
    if not ds:
        a = _base_ans("unsupported", "当前没有可分析的表，请先拖入一张 Excel / CSV。", ready=False)
        return a

    # 帮助 / 做不了
    if re.search(r"帮助|怎么问|能问什么|示例|help", q, re.I):
        if len(ds) == 1:
            d = ds[0]
            a = _base_ans("help", f"这张表（「{d['name']}」）能这样问：合计/平均/最大最小/多少行；按某个维度分组；TopN 排名；按月份趋势；按某个值筛选。")
            a["bullets"] = [f"数值列（可当指标）：{'、'.join(d['meta']['measure_cols']) or '无'}",
                            f"可分组维度：{'、'.join(d['meta']['dims']) or '无'}",
                            f"时间列：{d['meta']['time_col'] or '未识别'}"]
        else:
            a = _base_ans("help", f"当前有 {len(ds)} 张表，每张表都能问：合计/平均/最大最小/多少行、按某列拆、TopN、各月趋势、按值筛选。提问时带上表名或列名即可。")
            a["bullets"] = [f"「{d['name']}」：{d['meta']['rows']:,} 行，主指标 {d['meta']['measure'] or '无'}，维度 {'、'.join(d['meta']['dims']) or '无'}"
                            for d in ds]
        a["suggestions"] = (profile().get("samples") or [])
        a["basis"] = "规则解析 + 确定性计算；不做同比/归因（需补齐三张标准表用经营分析模式）。"
        return a

    if len(ds) > 1 and not q:
        pass
    chosen, amb = _pick_table(q, ds)
    if chosen is None:
        asked_metrics = [w for w in METRIC_WORDS if w in q]
        all_measures = {c for d in ds for c in d["meta"]["measure_cols"]}
        if asked_metrics and not any(w in c for w in asked_metrics for c in all_measures):
            a = _base_ans("unsupported", f"拖进来的 {len(ds)} 张表里都没有认出和「{asked_metrics[0]}」对应的数值列，答不了，不硬编数字。", ready=False)
            a["bullets"] = [f"「{d['name']}」可当指标的数值列：{'、'.join(d['meta']['measure_cols']) or '无'}" for d in ds]
            a["suggestions"] = (profile().get("samples") or [])
            a["basis"] = "护栏：问题里的指标在所有表里都不存在，明确拒答并给替代问法。"
            return a
        names = "、".join(f"「{d['name']}」" for d in ds)
        a = _base_ans("clarify", f"当前拖进来 {len(ds)} 张表（{names}），这个问题没指明是哪一张，先不瞎算。请在问题里带上表名或列名，例如「{ds[0]['stem']}：{ds[0]['meta']['measure'] or '这张表有多少行'}合计多少」。", ready=False)
        a["table"] = {"columns": ["表名", "行数", "列数", "主指标", "可分组维度", "时间列"],
                      "rows": [[d["name"], f"{d['meta']['rows']:,}", str(d["meta"]["cols"]), d["meta"]["measure"] or "—",
                                "、".join(d["meta"]["dims"]) or "—", d["meta"]["time_col"] or "—"] for d in ds]}
        a["bullets"] = [f"{d['name']}：主指标 {d['meta']['measure'] or '无'}，可分组维度 {'、'.join(d['meta']['dims']) or '无'}"
                        for d in ds]
        a["suggestions"] = (profile().get("samples") or [])
        a["basis"] = "多表模式：问题没指明表（或候选不唯一），先问清楚再算，不硬编数字。"
        return a
    return _answer_one(q, chosen, ds)



# ---------------- 筛选 / 期间范围 / 老板三看 / 简报 ----------------
_CMP_OPS = [("大于等于", "ge"), (">=", "ge"), ("不低于", "ge"), ("不少于", "ge"),
            ("小于等于", "le"), ("<=", "le"), ("不超过", "le"), ("不高于", "le"),
            ("大于", "gt"), (">", "gt"), ("超过", "gt"), ("高于", "gt"),
            ("小于", "lt"), ("<", "lt"), ("低于", "lt"), ("少于", "lt")]


def _find_col_value(rows, meta, val):
    """在维度列里找一个等于 val 的值，返回 (列名, 匹配到的原值) 或 (None, None)。"""
    vl = str(val).strip().lower()
    best = None
    for c in meta["dims"] + [d for d in meta["all_dims"] if d not in meta["dims"]]:
        vals = {str(r.get(c, "")).strip() for r in rows if str(r.get(c, "")).strip() != ""}
        hit = next((v for v in vals if v.lower() == vl), None)
        if hit is None:
            hit = next((v for v in vals if vl and vl in v.lower()), None)
        if hit is not None:
            best = (c, hit)
            break
    return best if best else (None, None)


def _parse_filters(q, meta, rows):
    """解析条件筛选：列=值 / 列不是值 / 大于小于 / 只看某值 / 排除某值。返回 (filters, 去掉条件后的问句, 描述列表)。"""
    work = q
    filters, descs = [], []
    cols = [c["name"] for c in meta["columns"]]
    num_cols = list(dict.fromkeys(meta.get("num_cols") or []))
    # 1) 列 =/是/不是/!= 值
    for _ in range(3):
        hit = False
        for c in sorted(cols, key=len, reverse=True):
            pat = re.compile(r"(?i)" + re.escape(c) + r"\s*(不等于|不是|!=|是|为|=|等于)\s*([^\s,，;；的]+)(?:\s*的)?")
            m = pat.search(work)
            if m:
                op = "ne" if m.group(1) in ("不等于", "不是", "!=") else "eq"
                val = m.group(2).strip()
                if val and not re.match(r"^(多少|什么|啥|几|哪|谁|如何|怎)", val):
                    filters.append({"col": c, "op": op, "value": val})
                    descs.append(f"{c} {'≠' if op == 'ne' else '='} {val}")
                    work = work[:m.start()] + work[m.end():]
                    hit = True
                    break
        if not hit:
            break
    # 2) 数值比较：revenue 大于 1000 / 数量 >= 10
    for _ in range(3):
        hit = False
        for c in sorted(num_cols, key=len, reverse=True):
            for opw, op in _CMP_OPS:
                pat = re.compile(r"(?i)" + re.escape(c) + r"\s*" + re.escape(opw) + r"\s*(-?[\d,]+(?:\.\d+)?)(?:\s*的)?")
                m = pat.search(work)
                if m:
                    filters.append({"col": c, "op": op, "value": _num(m.group(1))})
                    descs.append(f"{c} {opw} {m.group(1)}")
                    work = work[:m.start()] + work[m.end():]
                    hit = True
                    break
            if hit:
                break
        if not hit:
            break
    # 3) 只看 / 仅看 / 其中 / 限定 某个值
    for _ in range(2):
        m = re.search(r"(?:只看|仅看|其中|限定)\s*([^\s,，;；的]+)(?:\s*的)?", work)
        if not m:
            break
        c, hitv = _find_col_value(rows, meta, m.group(1))
        if not c:
            break
        filters.append({"col": c, "op": "eq", "value": hitv})
        descs.append(f"{c} = {hitv}")
        work = work[:m.start()] + work[m.end():]
    # 4) 排除 / 去掉 / 剔除 某个值
    for _ in range(2):
        m = re.search(r"(?:排除|去掉|剔除)\s*([^\s,，;；的]+)(?:\s*的)?", work)
        if not m:
            break
        c, hitv = _find_col_value(rows, meta, m.group(1))
        if not c:
            break
        filters.append({"col": c, "op": "ne", "value": hitv})
        descs.append(f"{c} ≠ {hitv}")
        work = work[:m.start()] + work[m.end():]
    return filters, work, descs


def _apply_filters(rows, filters):
    out = rows
    for f in filters:
        col, op, val = f["col"], f["op"], f["value"]
        def _ok(r):
            rv = r.get(col, "")
            if op in ("gt", "ge", "lt", "le"):
                x, y = _num(rv), _num(val)
                if x is None or y is None:
                    return False
                return {"gt": x > y, "ge": x >= y, "lt": x < y, "le": x <= y}[op]
            sv, tv = str(rv if rv is not None else "").strip(), str(val if val is not None else "").strip()
            xn, yn = _num(sv), _num(tv)
            eq = (xn is not None and yn is not None and abs(xn - yn) < 1e-9) or sv.lower() == tv.lower()
            return eq if op == "eq" else (not eq)
        out = [r for r in out if _ok(r)]
    return out


def _month_of_row(r, tc):
    if not tc:
        return None
    return _month(r.get(tc), _is_time_name(tc))


def _parse_scope(q, meta, rows):
    """解析期间范围：最新月份/本月、本季度、1-3月、近3个月。返回 (rows, 清理后问句, 描述)。"""
    work = q
    descs = []
    tc = meta.get("time_col")
    if not tc or not rows:
        return rows, work, descs
    # 最新月份 / 本月
    if re.search(r"最新月份|本月|这个月|最近一个月", work):
        months = [_month_of_row(r, tc) for r in rows]
        months = [m for m in months if m]
        if months:
            latest = max(months)
            rows = [r for r in rows if _month_of_row(r, tc) == latest]
            descs.append(f"最新月份 = {latest}")
            work = re.sub(r"最新月份|本月|这个月|最近一个月", "", work)
    # 本季度（按数据里最新的月份所在季度）
    if re.search(r"本季度|最新季度|季度合计", work):
        months = [_month_of_row(r, tc) for r in rows]
        months = [m for m in months if m]
        if months:
            latest = max(months)
            y, mo = int(latest[:4]), int(latest[5:7])
            qn = (mo - 1) // 3 + 1
            q0 = (qn - 1) * 3 + 1
            qset = {f"{y:04d}-{m:02d}" for m in range(q0, q0 + 3)}
            rows = [r for r in rows if _month_of_row(r, tc) in qset]
            descs.append(f"最新季度 = {y} Q{qn}（{q0}-{q0 + 2}月）")
            work = re.sub(r"本季度|最新季度|季度合计", "", work)
    # 1-3月
    m = re.search(r"(\d{1,2})\s*[-~到至]\s*(\d{1,2})\s*月", work)
    if m:
        a, b = int(m.group(1)), int(m.group(2))
        if 1 <= a <= b <= 12:
            rows = [r for r in rows if _month_of_row(r, tc) and a <= int(_month_of_row(r, tc)[5:7]) <= b]
            descs.append(f"月份范围 = {a}-{b}月")
            work = work[:m.start()] + work[m.end():]
    # 近N个月 / 最近N个月
    m = re.search(r"(?:近|最近)\s*(\d{1,2})\s*个月", work)
    if m:
        n = max(1, int(m.group(1)))
        months = sorted({_month_of_row(r, tc) for r in rows if _month_of_row(r, tc)})
        keep = set(months[-n:])
        rows = [r for r in rows if _month_of_row(r, tc) in keep]
        if keep:
            descs.append(f"最近{n}个月（{min(keep)} ~ {max(keep)}）")
        work = work[:m.start()] + work[m.end():]
    return rows, work, descs


def _best_business_dim(meta):
    """优先选老板最关心的业务维度（客户 > 产品 > 类别 > 区域 > 渠道 > 销售员），没有再用第一个维度。"""
    dims = meta.get("dims") or []
    pats = [r"客户|customer|client", r"产品|商品|product|item|sku|goods", r"类别|分类|category",
            r"区域|地区|region|area|城市|city", r"渠道|channel|source|platform",
            r"销售员|salesperson|sales_rep|业务员", r"部门|department"]
    for p in pats:
        for dm in dims:
            if re.search(p, str(dm), re.I):
                return dm
    return dims[0] if dims else None


def _answer_decline(q, d, ds):
    name, rows, meta = d["name"], d["rows"], d["meta"]
    mm = _match_measure(q, meta) or meta["measure"]
    tc, dims = meta["time_col"], meta["dims"]
    if not mm:
        return _base_ans("unsupported", "这张表没有识别到可计算的数值列，看不了下滑。", ready=False)
    if not tc:
        return _base_ans("unsupported", "这张表没有识别到时间列，没法比较“哪项在下滑”。", ready=False)
    months = sorted({_month_of_row(r, tc) for r in rows if _month_of_row(r, tc)})
    if len(months) < 2:
        return _base_ans("unsupported", f"「{tc}」里可比较的月份少于 2 个，看不了下滑。", ready=False)
    m_prev, m_cur = months[-2], months[-1]
    dim = _best_business_dim(meta)
    items = []
    if dim:
        vals = sorted({str(r.get(dim, "")).strip() for r in rows if str(r.get(dim, "")).strip()})
        for v in vals:
            prev = sum(x for r in rows if str(r.get(dim, "")).strip() == v and _month_of_row(r, tc) == m_prev
                       for x in [_num(r.get(mm))] if x is not None)
            cur = sum(x for r in rows if str(r.get(dim, "")).strip() == v and _month_of_row(r, tc) == m_cur
                      for x in [_num(r.get(mm))] if x is not None)
            if prev == 0 and cur == 0:
                continue
            items.append([v, prev, cur, cur - prev])
        total_prev = sum(x for r in rows if _month_of_row(r, tc) == m_prev for x in [_num(r.get(mm))] if x is not None)
        total_cur = sum(x for r in rows if _month_of_row(r, tc) == m_cur for x in [_num(r.get(mm))] if x is not None)
    else:
        total_prev = sum(x for r in rows if _month_of_row(r, tc) == m_prev for x in [_num(r.get(mm))] if x is not None)
        total_cur = sum(x for r in rows if _month_of_row(r, tc) == m_cur for x in [_num(r.get(mm))] if x is not None)
        items = [[name, total_prev, total_cur, total_cur - total_prev]]
        dim = name
    items.sort(key=lambda x: x[3])
    shown = items[:5]
    worst = shown[0] if shown else None
    if worst and worst[3] < 0:
        pct = (worst[3] / abs(worst[1]) * 100) if abs(worst[1]) > 1e-9 else None
        head = f"「{name}」{m_prev}→{m_cur} 下滑最多的是「{worst[0]}」：{_fmt(worst[1])} → {_fmt(worst[2])}（{_fmt(worst[3])}" + (f"，{pct:.1f}%" if pct is not None else "") + "）。"
    else:
        head = f"「{name}」{m_prev}→{m_cur} 没有发现下滑的维度项，各维度整体保持平稳或增长。"
    a = _base_ans("breakdown" if dim != name else "aggregate", head)
    a["understanding"] = {"表": name, "指标": mm, "对比月份": f"{m_prev} → {m_cur}", "维度": dim}
    a["kpis"] = [{"label": f"{m_prev} 合计", "value": _fmt(total_prev), "sub": "上月"},
                 {"label": f"{m_cur} 合计", "value": _fmt(total_cur), "sub": "本月"},
                 {"label": "整体变化", "value": _fmt(total_cur - total_prev),
                  "sub": (f"{(total_cur - total_prev) / abs(total_prev) * 100:.1f}%" if abs(total_prev) > 1e-9 else "—")}]
    a["chart"] = {"type": "bar", "labels": [x[0] for x in shown], "values": [round(x[3], 2) for x in shown],
                  "unit": "", "title": f"「{dim}」{m_prev}→{m_cur} 变化额（负数为下滑）"}
    a["table"] = {"columns": [dim, m_prev, m_cur, "变化额", "变化率"],
                  "rows": [[x[0], _fmt(x[1]), _fmt(x[2]), _fmt(x[3]),
                            (f"{x[3] / abs(x[1]) * 100:.1f}%" if abs(x[1]) > 1e-9 else "—")] for x in shown]}
    a["bullets"] = [f"{x[0]}：{_fmt(x[3])}（{m_prev} {_fmt(x[1])} → {m_cur} {_fmt(x[2])}）" for x in shown[:3]]
    a["suggestions"] = _suggest_for(d, ds)
    return _attach(meta, name, a, dim=dim if dim != name else None, measure=mm,
                   note=f"下滑对比：按「{dim}」比较 {m_prev} 与 {m_cur} 的「{mm}」合计，按变化额升序")


def _answer_mom(q, d, ds):
    name, rows, meta = d["name"], d["rows"], d["meta"]
    mm = _match_measure(q, meta) or meta["measure"]
    tc = meta["time_col"]
    if not mm:
        return _base_ans("unsupported", "这张表没有识别到可计算的数值列，算不了上月对比。", ready=False)
    if not tc:
        return _base_ans("unsupported", "这张表没有识别到时间列，算不了上月对比。", ready=False)
    months = sorted({_month_of_row(r, tc) for r in rows if _month_of_row(r, tc)})
    if len(months) < 2:
        return _base_ans("unsupported", f"「{tc}」里可比较的月份少于 2 个，算不了上月对比。", ready=False)
    m_prev, m_cur = months[-2], months[-1]
    prev = sum(x for r in rows if _month_of_row(r, tc) == m_prev for x in [_num(r.get(mm))] if x is not None)
    cur = sum(x for r in rows if _month_of_row(r, tc) == m_cur for x in [_num(r.get(mm))] if x is not None)
    diff = cur - prev
    pct = (diff / abs(prev) * 100) if abs(prev) > 1e-9 else None
    arrow = "增长" if diff > 0 else ("下滑" if diff < 0 else "持平")
    head = f"「{name}」{m_cur} 的「{mm}」为 {_fmt(cur)}，较上月（{m_prev}）{_fmt(prev)} {arrow} {_fmt(abs(diff))}" + (f"（{pct:+.1f}%）" if pct is not None else "") + "。"
    a = _base_ans("aggregate", head)
    a["understanding"] = {"表": name, "指标": mm, "对比": f"{m_prev} → {m_cur}"}
    a["kpis"] = [{"label": f"{m_prev} · {mm}", "value": _fmt(prev), "sub": "上月"},
                 {"label": f"{m_cur} · {mm}", "value": _fmt(cur), "sub": "本月"},
                 {"label": "环比变化", "value": _fmt(diff), "sub": (f"{pct:+.1f}%" if pct is not None else "上月为 0")}]
    a["table"] = {"columns": ["月份", mm, "环比变化额", "环比变化率"],
                  "rows": [[m_prev, _fmt(prev), "—", "—"],
                           [m_cur, _fmt(cur), _fmt(diff), (f"{pct:+.1f}%" if pct is not None else "—")]]}
    a["suggestions"] = _suggest_for(d, ds)
    return _attach(meta, name, a, measure=mm, note=f"环比：比较数据里最近两个月 {m_prev} 与 {m_cur} 的合计")


def _date_obj(v, allow_serial=False):
    import datetime as _dt
    if v is None:
        return None
    if hasattr(v, "year") and hasattr(v, "month") and hasattr(v, "day"):
        try:
            return _dt.date(int(v.year), int(v.month), int(v.day))
        except Exception:
            return None
    if allow_serial:
        x = _num(v)
        if x is not None and 20000 <= x <= 80000:
            try:
                return _dt.date(1899, 12, 30) + _dt.timedelta(days=int(x))
            except Exception:
                pass
    s = str(v).strip()
    m = re.match(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", s)
    if m:
        try: return _dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except Exception: return None
    m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})", s)
    if m:
        try: return _dt.date(int(m.group(3)), int(m.group(1)), int(m.group(2)))
        except Exception: return None
    return None


def boss_report(rtype="month", table_id=None):
    """老板周报/月报结构化数据（给前端画 1080px 可转发图片，也附文字版）。"""
    ds = _datasets()
    if not ds:
        return None
    d = None
    if table_id:
        d = next((x for x in ds if x["id"] == str(table_id)), None)
    d = d or ds[0]
    name, rows, meta = d["name"], d["rows"], d["meta"]
    mm, tc = meta["measure"], meta["time_col"]
    rtype = "week" if str(rtype).lower().startswith("w") else "month"
    label = "周报" if rtype == "week" else "月报"
    sel, period_label, note = list(rows), "全部数据", "表里没有可用时间列，按全部数据出简报"
    if tc and rows:
        if rtype == "week":
            allow = _is_time_name(tc)
            dates = [_date_obj(r.get(tc), allow) for r in rows]
            dates_ok = [x for x in dates if x]
            if dates_ok:
                end = max(dates_ok); start = end - __import__("datetime").timedelta(days=6)
                sel = [r for r, dt in zip(rows, dates) if dt and start <= dt <= end]
                period_label = f"最新一周（{start.strftime('%m-%d')} ~ {end.strftime('%m-%d')}）"
                note = ""
            else:
                months = [_month_of_row(r, tc) for r in rows if _month_of_row(r, tc)]
                if months:
                    latest = max(months)
                    sel = [r for r in rows if _month_of_row(r, tc) == latest]
                    period_label = f"最新月份 {latest}（无具体日，按周报展示）"
        else:
            months = [_month_of_row(r, tc) for r in rows if _month_of_row(r, tc)]
            if months:
                latest = max(months)
                sel = [r for r in rows if _month_of_row(r, tc) == latest]
                period_label = f"最新月份 {latest}"
    if not sel:
        sel = list(rows); period_label = "全部数据"
    nums = [x for x in (_num(r.get(mm)) for r in sel) if x is not None] if mm else []
    total = sum(nums); cnt = len(sel); avg = (total / len(nums)) if nums else 0.0
    kpis = []
    if mm:
        kpis.append({"label": f"{mm} 合计", "value": _fmt(total), "sub": f"{cnt} 行 · {len(nums)} 个非空值"})
        kpis.append({"label": "平均每行", "value": _fmt(avg), "sub": f"按 {mm} 非空值"})
    kpis.append({"label": "数据行数", "value": f"{cnt:,}", "sub": f"原始 {meta['rows']:,} 行"})
    dim = _best_business_dim(meta)
    top_items = []
    if mm and dim and sel:
        its, cnts = _group_sum(sel, dim, mm)
        tsum = sum(v for _, v in its)
        for k, v in its[:5]:
            top_items.append({"name": str(k), "value": _fmt(v), "raw": round(v, 2),
                              "pct": round(v / tsum * 100, 1) if abs(tsum) > 1e-9 else 0.0})
    trend_labels, trend_vals, trend_unit = [], [], ""
    if mm and tc:
        ms = _month_sum(rows, tc, mm)[-6:]
        if ms:
            scale, unit = _chart_scale([v for _, v in ms])
            trend_labels = [k for k, _ in ms]
            trend_vals = [round(v / scale, 2) for _, v in ms]
            trend_unit = unit
    bullets = []
    if top_items:
        bullets.append(f"「{dim}」第一是「{top_items[0]['name']}」：{top_items[0]['value']}，占 {top_items[0]['pct']}%。")
    if len(trend_vals) >= 2:
        pct = ((trend_vals[-1] - trend_vals[-2]) / abs(trend_vals[-2]) * 100) if abs(trend_vals[-2]) > 1e-9 else None
        bullets.append(f"{trend_labels[-1]} {mm} 为 {trend_vals[-1]}{trend_unit}，较上月" + (f"{'增长' if trend_vals[-1] >= trend_vals[-2] else '下滑'} {abs(pct):.1f}%。" if pct is not None else "（上月为 0）。"))
    # 下滑最多维度
    if mm and tc and dim and rows:
        months = sorted({_month_of_row(r, tc) for r in rows if _month_of_row(r, tc)})
        if len(months) >= 2:
            m_prev, m_cur = months[-2], months[-1]
            vals = sorted({str(r.get(dim, "")).strip() for r in rows if str(r.get(dim, "")).strip()})
            best = None
            for v in vals:
                prev = sum(x for r in rows if str(r.get(dim, "")).strip() == v and _month_of_row(r, tc) == m_prev for x in [_num(r.get(mm))] if x is not None)
                cur = sum(x for r in rows if str(r.get(dim, "")).strip() == v and _month_of_row(r, tc) == m_cur for x in [_num(r.get(mm))] if x is not None)
                if prev or cur:
                    delta = cur - prev
                    if best is None or delta < best[1]:
                        best = (v, delta, prev, cur)
            if best and best[1] < 0:
                bullets.append(f"下滑最多：「{best[0]}」{m_prev}→{m_cur} 变化 {_fmt(best[1])}（{_fmt(best[2])} → {_fmt(best[3])}）。")
    if not bullets:
        bullets = ["这张表当前没有可计算的指标或维度，建议先确认表头与数值列。"]
    text_summary = f"知秋 · 老板{label}（{period_label}）\n数据源：{name}\n" + "\n".join(
        [f"{k['label']}：{k['value']}（{k.get('sub', '')}）" for k in kpis] + bullets)
    units = [c for c in meta["columns"] if c["type"] == "number" and c["name"] == mm]
    return {"mode": "table", "title": "知秋 · 老板经营简报", "report_type": label, "period_label": period_label,
            "generated_at": time.strftime("%Y-%m-%d %H:%M"), "source": name, "measure": mm or "主指标",
            "kpis": kpis, "top": {"dim": dim or "", "items": top_items},
            "trend": {"labels": trend_labels, "values": trend_vals, "unit": trend_unit},
            "bullets": bullets, "text_summary": text_summary, "note": note}


def _answer_one(q, d, ds):
    name, rows, meta = d["name"], d["rows"], d["meta"]
    m0 = meta["measure"]
    if not q or q in ("?", "？"):
        return _base_ans("clarify", "请输入问题，例如“营收合计多少”“按产品类别看营收”“各月趋势”。", ready=False)

    if re.search(r"下滑最多|跌幅最大|下降最多|跌得最多", q):
        return _answer_decline(q, d, ds)
    if re.search(r"环比|上月.*本月|本月.*上月|上月对比|对比上月", q) and not re.search(r"为什么|为何|归因|预测", q):
        return _answer_mom(q, d, ds)
    if UNSUPPORTED_RE.search(q):
        a = _base_ans("unsupported", "单表/多表分析模式下算不了这个（同比 / 环比 / 归因 / 预测需要多期或费用、目标等其它表），不硬编数字。", ready=False)
        a["bullets"] = ["现在能做：合计、平均、最大最小、按维度拆分、TopN 排名、按月趋势、按值筛选。",
                        "需要「为什么毛利率降了 / 同比 / 目标达成」这类分析：把订单明细、月度费用、月度目标三张标准表一起拖进来，自动切到经营分析模式。"]
        a["suggestions"] = _suggest_for(d, ds)
        a["basis"] = "护栏：问题超出当前表可确定回答的范围，明确拒答并给替代问法。"
        return a

    explicit = _match_measure(q, meta)
    asked_metrics = [w for w in METRIC_WORDS if w in q]
    if asked_metrics and not explicit:
        a = _base_ans("unsupported", f"「{name}」里没有认出和「{asked_metrics[0]}」对应的数值列，答不了，不硬编数字。", ready=False)
        a["bullets"] = [f"这张表可当指标的数值列：{'、'.join(meta['measure_cols']) or '无'}",
                        f"可以换成表里有的列来问，例如「{meta['measure'] or '销售额'}合计多少」，或把「{asked_metrics[0]}」作为一列加进表里再拖一次。"]
        a["basis"] = "护栏：问题里的指标在表中不存在（不做跨列推算），明确拒答并给替代问法。"
        a["suggestions"] = _suggest_for(d, ds)
        return a
    mm = explicit or m0

    work_rows, q, scope_desc = _parse_scope(q, meta, rows)
    filters, q, fdesc = _parse_filters(q, meta, work_rows)
    work_rows = _apply_filters(work_rows, filters)
    cond_desc = scope_desc + fdesc
    cond_text = "；".join(cond_desc)

    if re.search(r"多少行|多少条|几行|几条|记录数|订单数", q) and not re.search(r"各|按|每", q):
        if cond_desc:
            a = _base_ans("aggregate", f"「{name}」在条件（{cond_text}）下共 {len(work_rows):,} 行（全表 {meta['rows']:,} 行、{meta['cols']} 列）。")
            a["understanding"] = {"表": name, "条件": cond_text, "问题": "行数"}
            a["kpis"] = [{"label": "筛选后行数", "value": f"{len(work_rows):,}", "sub": f"全表 {meta['rows']:,} 行"},
                         {"label": "列数", "value": str(meta["cols"]), "sub": f"数值列 {len(meta['num_cols'])} 个"}]
            a["suggestions"] = _suggest_for(d, ds)
            return _attach(meta, name, a, note=f"筛选条件：{cond_text}")
        a = _base_ans("aggregate", f"「{name}」共 {meta['rows']:,} 行、{meta['cols']} 列。")
        miss_total = sum(c["missing"] for c in meta["columns"])
        a["kpis"] = [{"label": "数据行数", "value": f"{meta['rows']:,}", "sub": "不含表头"},
                     {"label": "列数", "value": str(meta["cols"]), "sub": f"数值列 {len(meta['num_cols'])} 个"},
                     {"label": "缺失单元格", "value": f"{miss_total:,}", "sub": "空值格数"}]
        a["understanding"] = {"表": name, "问题": "行数 / 列数"}
        a["suggestions"] = _suggest_for(d, ds)
        return _attach(meta, name, a)

    if cond_desc and not work_rows:
        a = _base_ans("unsupported", f"按条件（{cond_text}）没有匹配到任何数据行，不硬编数字。", ready=False)
        a["bullets"] = [f"这张表可分组维度：{'、'.join(meta['dims']) or '无'}；时间列：{meta['time_col'] or '未识别'}",
                        "可以换成表里实际存在的取值，或去掉筛选条件再问。"]
        a["suggestions"] = _suggest_for(d, ds)
        a["basis"] = "护栏：筛选结果为 0 行，明确说明不硬编数字。"
        return a

    dim, filt = _find_dim(q, meta, work_rows)
    if filt:
        fd, fv = filt
        sub = [r for r in work_rows if str(r.get(fd, "")).strip() == fv]
        agg = "sum"
        if re.search(r"平均|均值", q):
            agg = "avg"
        elif re.search(r"最大|最高", q):
            agg = "max"
        elif re.search(r"最小|最低", q):
            agg = "min"
        nums = [x for x in (_num(r.get(mm)) for r in sub) if x is not None] if mm else []
        if not mm or not nums:
            a = _base_ans("unsupported", f"筛选出 {len(sub)} 行，但没找到可计算的数值列。", ready=False)
            a["basis"] = "护栏：没有数值列可算。"
            return a
        val = {"sum": sum(nums), "avg": sum(nums) / len(nums), "max": max(nums), "min": min(nums)}[agg]
        word = {"sum": "合计", "avg": "平均", "max": "最大", "min": "最小"}[agg]
        share = ""
        all_nums = [x for x in (_num(r.get(mm)) for r in work_rows) if x is not None]
        if agg == "sum" and all_nums and abs(sum(all_nums)) > 1e-9:
            share = f"，占当前范围「{mm}」的 {val / sum(all_nums) * 100:.1f}%"
        a = _base_ans("aggregate", f"「{name}」中「{fd}」=「{fv}」共 {len(sub)} 行，{mm}{word} {_fmt(val)}{share}。")
        a["understanding"] = {"表": name, "筛选": f"{fd} = {fv}", "指标": f"{word}({mm})"}
        a["kpis"] = [{"label": f"{fd}={fv} · 行数", "value": f"{len(sub):,}", "sub": f"全表 {meta['rows']:,} 行"},
                     {"label": f"{mm}{word}", "value": _fmt(val), "sub": f"共 {len(nums)} 个非空值"}]
        sug = ([f"{d['stem']}：按{meta['dims'][0]}看{mm}"] if (meta["dims"] and len(ds) > 1)
               else ([f"按{meta['dims'][0]}看{mm}"] if meta["dims"] else []))
        a["suggestions"] = (sug + _suggest_for(d, ds))[:4]
        extra_note = f"；另：{cond_text}" if cond_text else ""
        return _attach(meta, name, a, measure=mm, note=f"筛选条件：{fd} = {fv}（筛出 {len(sub)} 行）{extra_note}")

    # 趋势（按月）
    if meta["time_col"] and re.search(r"各月|按月|每月|月度|趋势|月份|各年", q):
        if not mm:
            a = _base_ans("unsupported", "这张表没有识别到数值列，画不了趋势。", ready=False)
            a["basis"] = "护栏：未找到数值列。"
            return a
        ms = _month_sum(work_rows, meta["time_col"], mm)
        if len(ms) < 2:
            a = _base_ans("unsupported", f"「{meta['time_col']}」里能解析的月份少于 2 个，画不了趋势。", ready=False)
            a["basis"] = "护栏：时间列可用月份不足。"
            return a
        total = sum(v for _, v in ms)
        scale, unit = _chart_scale([v for _, v in ms])
        hi, lo = max(ms, key=lambda x: x[1]), min(ms, key=lambda x: x[1])
        scope_txt = f"在条件（{cond_text}）下，" if cond_text else ""
        a = _base_ans("breakdown", f"「{name}」的「{mm}」{scope_txt}按「{meta['time_col']}」共 {len(ms)} 个月：合计 {_fmt(total)}，最高在 {hi[0]}，最低在 {lo[0]}。")
        a["understanding"] = {"表": name, "指标": mm, "时间": meta["time_col"], "粒度": "按月"}
        if cond_desc: a["understanding"]["条件"] = cond_text
        a["kpis"] = [{"label": "合计", "value": _fmt(total), "sub": f"{len(ms)} 个月"},
                     {"label": "最高月份", "value": hi[0], "sub": _fmt(hi[1])},
                     {"label": "最低月份", "value": lo[0], "sub": _fmt(lo[1])}]
        a["chart"] = {"type": "line", "labels": [k for k, _ in ms], "values": [round(v / scale, 2) for _, v in ms],
                      "unit": unit, "title": f"「{mm}」各月趋势（{unit or '元'}）"}
        a["table"] = {"columns": [meta["time_col"], mm, "占比"], "rows": [
            [k, _fmt(v), f"{(v / total * 100 if total else 0):.1f}%"] for k, v in ms]}
        sug = ([f"{d['stem']}：按{meta['dims'][0]}看{mm}"] if (meta["dims"] and len(ds) > 1)
               else ([f"按{meta['dims'][0]}看{mm}"] if meta["dims"] else []))
        a["suggestions"] = (sug + _suggest_for(d, ds))[:4]
        skipped = len(work_rows) - sum(1 for r in work_rows if _month(r.get(meta["time_col"]), _is_time_name(meta["time_col"])))
        extra_note = f"；筛选条件：{cond_text}" if cond_text else ""
        return _attach(meta, name, a, measure=mm,
                       note=f"按「{meta['time_col']}」的年月汇总（{len(ms)} 个月，解析不了月份的 {skipped} 行已跳过）{extra_note}")

    # 维度拆分 / TopN
    topn = None
    mt = re.search(r"(?:top|前)\s*(\d+)", q, re.I)
    if mt:
        topn = max(1, min(50, int(mt.group(1))))
    if dim and dim != meta["time_col"] and mm:
        items, cnt = _group_sum(work_rows, dim, mm)
        total = sum(v for _, v in items)
        shown = items[:topn] if topn else items
        scale, unit = _chart_scale([v for _, v in shown])
        kind = "rank" if topn else "breakdown"
        head = (f"「{name}」按「{dim}」看「{mm}」，排名第一的是「{items[0][0]}」：{_fmt(items[0][1])}"
                if items else f"按「{dim}」没有可汇总的数据。")
        if items and total:
            head = head.rstrip("。") + f"，占 {items[0][1] / total * 100:.1f}%；共 {len(items)} 个「{dim}」。"
        if cond_desc:
            head = f"在条件（{cond_text}）下，" + head
        a = _base_ans(kind, head)
        a["understanding"] = {"表": name, "指标": mm, "维度": dim, "取前": topn or f"全部 {len(items)} 项"}
        if cond_desc: a["understanding"]["条件"] = cond_text
        a["kpis"] = [{"label": f"{mm} 合计", "value": _fmt(total), "sub": f"{len(items)} 组"},
                     {"label": "第一", "value": items[0][0] if items else "—", "sub": _fmt(items[0][1]) if items else ""},
                     {"label": "第一占比", "value": f"{items[0][1] / total * 100:.1f}%" if items and total else "—", "sub": ""}]
        a["chart"] = {"type": "bar", "labels": [k for k, _ in shown], "values": [round(v / scale, 2) for _, v in shown],
                      "unit": unit, "title": f"按「{dim}」看「{mm}」" + (f" Top{topn}" if topn else f"（{len(shown)} 项）")}
        a["table"] = {"columns": ["排名", dim, mm, "占比", "行数"],
                      "rows": [[str(i), k, _fmt(v), f"{(v / total * 100 if total else 0):.1f}%", f"{cnt[k]:,}"]
                               for i, (k, v) in enumerate(shown, start=1)]}
        a["bullets"] = [f"{k}：{_fmt(v)}（{(v / total * 100 if total else 0):.1f}%）" for k, v in shown[:3]]
        base = _suggest_for(d, ds)
        a["suggestions"] = base[:3]
        return _attach(meta, name, a, dim=dim, measure=mm, note=(f"筛选条件：{cond_text}" if cond_text else None))

    # 整体聚合
    if mm:
        nums = [x for x in (_num(r.get(mm)) for r in work_rows) if x is not None]
        if not nums:
            a = _base_ans("unsupported", f"「{mm}」列里没有可用数字" + (f"（条件：{cond_text}）" if cond_text else "") + "。", ready=False)
            a["basis"] = "护栏：数值列全为空。"
            return a
        agg = "sum"
        if re.search(r"平均|均值", q):
            agg = "avg"
        elif re.search(r"最大|最高", q):
            agg = "max"
        elif re.search(r"最小|最低", q):
            agg = "min"
        val = {"sum": sum(nums), "avg": sum(nums) / len(nums), "max": max(nums), "min": min(nums)}[agg]
        word = {"sum": "合计", "avg": "平均", "max": "最大", "min": "最小"}[agg]
        head = {"sum": f"「{name}」的「{mm}」合计 {_fmt(val)}（共 {len(nums):,} 个非空值，均值 {_fmt(sum(nums) / len(nums))}）。",
                "avg": f"「{name}」的「{mm}」平均 {_fmt(val)}（共 {len(nums):,} 个非空值）。",
                "max": f"「{name}」的「{mm}」最大 {_fmt(val)}（共 {len(nums):,} 个非空值，均值 {_fmt(sum(nums) / len(nums))}）。",
                "min": f"「{name}」的「{mm}」最小 {_fmt(val)}（共 {len(nums):,} 个非空值，均值 {_fmt(sum(nums) / len(nums))}）。"}[agg]
        if cond_desc:
            head = f"在条件（{cond_text}）下，" + head
        a = _base_ans("aggregate", head)
        a["understanding"] = {"表": name, "指标": f"{word}({mm})", "范围": ("条件：" + cond_text) if cond_text else "全表"}
        sc = "筛选后" if cond_desc else "全表"
        a["kpis"] = [{"label": f"{mm}{word}", "value": _fmt(val), "sub": f"{len(nums):,} 个非空值"},
                     {"label": "合计", "value": _fmt(sum(nums)), "sub": sc},
                     {"label": "均值", "value": _fmt(sum(nums) / len(nums)), "sub": sc}]
        a["suggestions"] = _suggest_for(d, ds)
        return _attach(meta, name, a, measure=mm, note=(f"筛选条件：{cond_text}（筛出 {len(work_rows)} 行）" if cond_text else None))

    a = _base_ans("unsupported", "这张表没认出可计算的数值列，暂时只能告诉你它有多少行、哪些列。", ready=False)
    a["bullets"] = [f"列：{'、'.join(c['name'] for c in meta['columns'])}"]
    a["basis"] = "护栏：未找到数值列（或数值列空值过多）。"
    a["suggestions"] = _suggest_for(d, ds)
    return a


# ---------------- 驾驶舱：数据下发 + 字段级权限（隐藏 / 脱敏） ----------------
PREFS_PATH = os.path.join(SINGLE_DIR, "prefs.json")
MASK = "＊＊＊"
_PREF_AUTO_KEYS = ("手机", "电话", "联系人", "身份证", "邮箱", "email", "phone", "mobile")


def _load_prefs():
    try:
        with open(PREFS_PATH, encoding="utf-8") as f:
            p = json.load(f)
        if isinstance(p, dict) and isinstance(p.get("tables"), dict):
            return p
    except Exception:
        pass
    return {"tables": {}}


def _save_prefs(p):
    os.makedirs(SINGLE_DIR, exist_ok=True)
    with open(PREFS_PATH, "w", encoding="utf-8") as f:
        json.dump(p, f, ensure_ascii=False, indent=2)


def _find_ds(table_id):
    for d in _datasets():
        if d["id"] == table_id:
            return d
    return None


def get_prefs(table_id):
    """某张表的字段权限：hidden（不下发给前端）/ masked（值替换成 ＊＊＊）。columns 为全量可见列。"""
    d = _find_ds(table_id)
    if not d:
        return None
    all_cols = [c["name"] for c in d["meta"]["columns"]]
    st = _load_prefs()["tables"].get(d["name"], {})
    hidden = [c for c in st.get("hidden", []) if c in all_cols]
    masked = [c for c in st.get("masked", []) if c in all_cols and c not in hidden]
    return {"id": d["id"], "name": d["name"], "columns": all_cols, "hidden": hidden, "masked": masked}


def set_prefs(table_id, hidden=None, masked=None):
    d = _find_ds(table_id)
    if not d:
        return None
    all_cols = [c["name"] for c in d["meta"]["columns"]]
    hid = [c for c in (hidden or []) if c in all_cols]
    msk = [c for c in (masked or []) if c in all_cols and c not in hid]
    p = _load_prefs()
    ent = p["tables"].setdefault(d["name"], {})
    ent.update({"hidden": hid, "masked": msk, "updated_at": time.strftime("%Y-%m-%d %H:%M:%S")})
    _save_prefs(p)
    return get_prefs(table_id)


# ---------------- 数据设置：主指标 / 时间列 / 列类型覆盖 / 计算列（安全公式，不用 eval） ----------------
def _cfg_for(name):
    st = _load_prefs()["tables"].get(name, {})
    cfg = st.get("config") if isinstance(st, dict) else None
    cfg = cfg if isinstance(cfg, dict) else {}
    return {"measure": cfg.get("measure") or None, "time_col": cfg.get("time_col") or None,
            "types": cfg.get("types") or {}, "calc": cfg.get("calc") or []}


def _calc_tokens(expr, colnames):
    """把公式拆成 token：列名（按最长匹配）/ 数字 / + - * / ( )。"""
    s = str(expr or "").strip()
    if not s:
        raise ValueError("公式为空")
    cols = sorted([c for c in colnames if c], key=len, reverse=True)
    tokens, i = [], 0
    while i < len(s):
        ch = s[i]
        if ch.isspace():
            i += 1
            continue
        if ch in "+-*/()":
            tokens.append(("op", ch))
            i += 1
            continue
        m = re.match(r"\d+(?:\.\d+)?", s[i:])
        if m:
            tokens.append(("num", float(m.group(0))))
            i += len(m.group(0))
            continue
        hit = next((c for c in cols if s.startswith(c, i)), None)
        if hit:
            tokens.append(("col", hit))
            i += len(hit)
            continue
        m = re.match(r"[A-Za-z_][A-Za-z0-9_]*", s[i:])
        if m:
            raise ValueError(f"公式里有未识别的列名：{m.group(0)}")
        raise ValueError(f"公式里有不支持的字符：{ch}")
    if not tokens:
        raise ValueError("公式为空")
    return tokens


def _calc_eval(tokens, vals, depth=0):
    if depth > 40:
        raise ValueError("公式括号嵌套过深")
    pos = [0]

    def peek():
        return tokens[pos[0]] if pos[0] < len(tokens) else None

    def take():
        t = peek()
        pos[0] += 1
        return t

    def primary():
        t = peek()
        if t is None:
            raise ValueError("公式不完整")
        if t[0] == "op" and t[1] in "+-":
            take()
            v = primary()
            return None if v is None else (-v if t[1] == "-" else v)
        if t[0] == "op" and t[1] == "(":
            take()
            v = addsub()
            t2 = take()
            if not t2 or t2[1] != ")":
                raise ValueError("括号不匹配")
            return v
        take()
        if t[0] == "num":
            return t[1]
        if t[0] == "col":
            return vals.get(t[1])
        raise ValueError("公式写错了")

    def muldiv():
        v = primary()
        while peek() and peek()[0] == "op" and peek()[1] in "*/":
            op = take()[1]
            r = primary()
            if v is None or r is None:
                v = None
            elif op == "*":
                v = v * r
            else:
                v = None if abs(r) < 1e-12 else v / r
        return v

    def addsub():
        v = muldiv()
        while peek() and peek()[0] == "op" and peek()[1] in "+-":
            op = take()[1]
            r = muldiv()
            if v is None or r is None:
                v = None
            else:
                v = v + r if op == "+" else v - r
        return v

    out = addsub()
    if pos[0] != len(tokens):
        raise ValueError("公式有多余内容")
    return out


def _apply_calc(rows, calc_list):
    """按配置追加计算列（如 毛利 = 销售额 - 成本）。公式非法会抛 ValueError。"""
    if not rows or not calc_list:
        return rows
    base_cols = [c for c in rows[0].keys()]
    parsed = []
    seen = set(base_cols)
    for rule in calc_list:
        name = str(rule.get("name") or "").strip()
        expr = str(rule.get("expr") or "").strip()
        if not name:
            raise ValueError("计算列缺少名称")
        if name in seen:
            raise ValueError(f"计算列名「{name}」和已有列重名")
        tokens = _calc_tokens(expr, base_cols + [p[0] for p in parsed])
        parsed.append((name, tokens))
        seen.add(name)
    out = []
    for r in rows:
        nr = dict(r)
        vals = {c: _num(nr.get(c)) for c in base_cols}
        for name, tokens in parsed:
            try:
                v = _calc_eval(tokens, vals)
            except ValueError:
                raise
            nr[name] = round(v, 4) if isinstance(v, (int, float)) else ""
            vals[name] = nr[name] if isinstance(nr[name], (int, float)) else None
        out.append(nr)
    return out


def get_config(table_id):
    d = _find_ds(table_id)
    if not d:
        return None
    cfg = d.get("cfg") or _cfg_for(d["name"])
    return {"id": d["id"], "name": d["name"],
            "columns": [{"name": c["name"], "type": c["type"]} for c in d["meta"]["columns"]],
            "config": {"measure": cfg.get("measure"), "time_col": cfg.get("time_col"),
                       "types": cfg.get("types") or {}, "calc": cfg.get("calc") or []},
            "calc_error": d.get("calc_err")}


def set_config(table_id, body):
    d = _find_ds(table_id)
    if not d:
        return None
    base_rows = _read_rows(d["path"])
    base_cols = list(base_rows[0].keys()) if base_rows else []
    calc = []
    for rule in (body.get("calc") or [])[:8]:
        name = str(rule.get("name") or "").strip()
        expr = str(rule.get("expr") or "").strip()
        if not name and not expr:
            continue
        if not name:
            raise ValueError("计算列要填名称")
        if len(name) > 20:
            raise ValueError("计算列名称最多 20 个字")
        calc.append({"name": name, "expr": expr})
    if calc:
        _apply_calc(base_rows[:20], calc)  # 先试算，公式有错直接报给前端
    types = {}
    for k, v in (body.get("types") or {}).items():
        if k in base_cols and v in ("number", "text", "month"):
            types[k] = v
    all_cols = base_cols + [c["name"] for c in calc]
    measure = body.get("measure") or None
    time_col = body.get("time_col") or None
    if measure and measure not in all_cols:
        raise ValueError(f"主指标「{measure}」不存在")
    if time_col and time_col not in all_cols:
        raise ValueError(f"时间列「{time_col}」不存在")
    p = _load_prefs()
    ent = p["tables"].setdefault(d["name"], {})
    ent["config"] = {"measure": measure, "time_col": time_col, "types": types, "calc": calc,
                     "updated_at": time.strftime("%Y-%m-%d %H:%M:%S")}
    _save_prefs(p)
    return get_config(table_id)


def table_data(table_id, max_rows=50000):
    """下发给驾驶舱的数据（列权限在此生效：隐藏列不出现在 cols/rows 里，脱敏列的值替换成 ＊＊＊）。"""
    d = _find_ds(table_id)
    if not d:
        return None
    meta = d["meta"]
    pr = get_prefs(table_id)
    hid, msk = set(pr["hidden"]), set(pr["masked"])
    cols = [c for c in meta["columns"] if c["name"] not in hid]
    src_rows = d["rows"]
    truncated = len(src_rows) > max_rows
    rows_out = []
    for r in src_rows[:max_rows]:
        row = []
        for c in cols:
            v = r.get(c["name"], "")
            if c["name"] in msk:
                row.append(MASK if str(v).strip() != "" else "")
            elif c["type"] == "number":
                x = _num(v)
                row.append(round(x, 4) if x is not None else ("" if v is None else str(v)))
            else:
                row.append("" if v is None else str(v))
        rows_out.append(row)
    tc = meta.get("time_col")
    months = None
    if tc and tc not in hid:
        months = [_month(r.get(tc), _is_time_name(tc)) for r in src_rows[:len(rows_out)]]
    return {"id": d["id"], "name": d["name"], "stem": _short_base(d["name"]),
            "cols": [{"name": c["name"], "type": c["type"]} for c in cols],
            "rows": rows_out, "total": meta["rows"], "returned": len(rows_out), "truncated": truncated,
            "time_col": None if (not tc or tc in hid) else tc, "months": months,
            "measure": None if meta["measure"] in hid else meta["measure"],
            "measure_cols": [c for c in meta["measure_cols"] if c not in hid],
            "dims": [c for c in meta["dims"] if c not in hid],
            "hidden": pr["hidden"], "masked": pr["masked"]}


# ---------------- 清洗（显式按钮：先预览清洗结果，再确认应用） ----------------
CLEAN_DIR = os.path.join(SINGLE_DIR, "clean")


def _active_by_id(table_id):
    for i, t in enumerate(active_tables()):
        if f"t{i + 1}" == str(table_id):
            return t
    return None


def _raw_rows_for_table(t):
    """读原始未清洗的行（优先原始上传文件 src / 我的表格；已应用去空格清洗或派生表直接读当前分析副本）。"""
    name = t.get("name", "")
    if t.get("trim_applied"):
        try:
            with open(t["path"], encoding="utf-8-sig", newline="") as f:
                return [list(r) for r in csv.reader(f)]
        except Exception:
            pass
    # 原始文件位置：active.json 里记的 src；老版本没有 src 时用「我的表格」里同名文件兜底
    src = t.get("src")
    if not (src and os.path.exists(src)):
        base_name = name.split(" · ")[0]
        cand = os.path.join(INBOX_DIR, base_name)
        src = cand if os.path.exists(cand) else None
    path = src if src else t["path"]
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        for enc in ("utf-8-sig", "gbk", "utf-8"):
            try:
                with open(path, encoding=enc, newline="") as f:
                    return [list(r) for r in csv.reader(f)]
            except UnicodeDecodeError:
                continue
        raise ValueError("CSV 编码识别失败")
    if ext == ".xls":
        try:
            import xlrd
            bk = xlrd.open_workbook(path)
            sheet = None
            prefix = os.path.basename(path) + " · "
            if name.startswith(prefix):
                cand = name[len(prefix):]
                if cand in bk.sheet_names():
                    sheet = cand
            idx = bk.sheet_names().index(sheet) if sheet else 0
        except Exception:
            idx = 0
        return _xls_rows(path, idx)
    if ext in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        base = os.path.basename(path)
        sheet = None
        prefix = base + " · "
        if name.startswith(prefix):
            sheet = name[len(prefix):]
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            ws = wb[sheet] if (sheet and sheet in wb.sheetnames) else None
            if ws is None:
                for w in wb.worksheets:
                    if any(any(_cell_text(v) != "" for v in r) for r in w.iter_rows(values_only=True)):
                        ws = w
                        break
            if ws is None:
                return []
            return [list(r) for r in ws.iter_rows(values_only=True)]
        finally:
            wb.close()
    raise ValueError(f"不支持的格式：{ext}")


def _clean_build(t, trim_spaces=True):
    raw = _raw_rows_for_table(t)
    rep = {}
    rows = _rows_from_iter(raw, rep)
    cols = rep.get("columns") or []
    space_fixed, space_examples = 0, []
    if trim_spaces and rows:
        id_cols = {c for c in cols if _is_id_like_name(c)}
        for r in rows:
            for c in cols:
                v = r.get(c)
                nv = _trim_cell(v, c in id_cols)
                if isinstance(v, str) and nv != v:
                    space_fixed += 1
                    if len(space_examples) < 4 and v.strip() not in space_examples:
                        space_examples.append(v.strip()[:24])
                    r[c] = nv
    issues = []
    if rep.get("skipped_before"):
        issues.append({"icon": "⏭", "title": f"表头前面有 {len(rep['skipped_before'])} 行不是表头（大标题/说明等），已跳过",
                       "detail": "；".join(f"第{x['row']}行：{x['text']}" for x in rep["skipped_before"][:4])})
    if rep.get("blank_removed"):
        issues.append({"icon": "🧹", "title": f"剔除空行 {rep['blank_removed']} 行", "detail": ""})
    if rep.get("merged_groups"):
        issues.append({"icon": "🧩", "title": "识别到两级表头，已合并为「分组_子列」",
                       "detail": "合并后列名：" + "、".join(rep["merged_groups"])})
    if rep.get("renamed"):
        issues.append({"icon": "🏷", "title": f"补齐/去重列名 {len(rep['renamed'])} 个",
                       "detail": "、".join(f"{a} → {b}" for a, b in rep["renamed"])})
    if rep.get("summary_removed"):
        issues.append({"icon": "➖", "title": f"剔除合计/小计/总计行 {rep['summary_removed']} 行（否则会重复计算）",
                       "detail": "；".join(rep["summary_texts"][:3])})
    if rep.get("note_removed"):
        issues.append({"icon": "📝", "title": f"剔除注释/说明行 {rep['note_removed']} 行",
                       "detail": "；".join(rep["note_texts"][:3])})
    if rep.get("repeat_removed"):
        issues.append({"icon": "🔁", "title": f"剔除数据中间重复的表头行 {rep['repeat_removed']} 行", "detail": ""})
    if space_fixed:
        issues.append({"icon": "🧹", "title": f"整理多余空格 {space_fixed} 格（去首尾空格、连续空格合一）",
                       "detail": "示例：" + "、".join(f"「{x}」" for x in space_examples)})
    if not issues:
        issues.append({"icon": "✅", "title": f"第 {rep.get('header_row', 1)} 行识别为表头，没发现需要剔除的脏数据",
                       "detail": "列名：" + "、".join(cols)})
    warnings = []
    if not rows:
        warnings.append("清洗后没有数据行，请检查文件是否为空或表头是否异常")
    for c in cols:
        if rows and all(_cell_text(r.get(c)) == "" for r in rows):
            warnings.append(f"列「{c}」清洗后整列为空，可在驾驶舱「数据设置」里改类型或忽略")
    preview = [[("" if r.get(c) is None else str(r.get(c)))[:24] for c in cols] for r in rows[:6]]
    report = {
        "raw_rows": rep.get("raw_rows", len(raw)),
        "header_row": rep.get("header_row", 1),
        "raw_cols": max([len(r) for r in raw] or [0]),
        "final_rows": len(rows), "final_cols": len(cols),
        "columns": cols, "issues": issues, "warnings": warnings,
        "preview_headers": cols, "preview": preview,
        "removed_total": (rep.get("blank_removed", 0) + rep.get("summary_removed", 0)
                          + rep.get("note_removed", 0) + rep.get("repeat_removed", 0)
                          + len(rep.get("skipped_before", []))),
        "space_fixed": space_fixed, "space_examples": space_examples,
        "need_clean": bool(rep.get("skipped_before") or rep.get("blank_removed") or rep.get("merged_groups")
                           or rep.get("renamed") or rep.get("summary_removed") or rep.get("note_removed")
                           or rep.get("repeat_removed") or space_fixed),
    }
    return report, rows


def clean_preview(table_id):
    """清洗预览：返回这张表是怎么被清洗的（跳过/剔除/合并/改名了哪些）、清洗后多少行多少列、前 6 行预览。"""
    t = _active_by_id(table_id)
    if not t:
        return None
    report, _ = _clean_build(t)
    pr = _load_prefs()
    ent = (pr.get("tables") or {}).get(t["name"], {})
    report.update({"id": table_id, "name": t["name"], "stem": _short_base(t["name"]),
                   "cleaned_at": ent.get("cleaned_at", "")})
    return report


def apply_clean(table_id, trim_spaces=True):
    """确认应用清洗：整理多余空格并写回当前分析副本（原始上传文件不动），落一份清洗后 CSV 快照留痕。"""
    t = _active_by_id(table_id)
    if not t:
        return None
    report, rows = _clean_build(t, trim_spaces=trim_spaces)
    os.makedirs(CLEAN_DIR, exist_ok=True)
    safe = re.sub(r'[\\/:*?"<>|]+', "_", _short_base(t["name"]))[:40] or table_id
    out_path = os.path.join(CLEAN_DIR, f"{table_id}_{safe}_清洗后.csv")
    cols = report["columns"]
    with open(out_path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(cols)
        for r in rows:
            w.writerow([r.get(c, "") for c in cols])
    if trim_spaces and report.get("space_fixed"):
        try:
            bak = os.path.join(CLEAN_DIR, f"{table_id}_{safe}_清洗前.csv")
            if os.path.isfile(t["path"]):
                shutil.copy2(t["path"], bak)
            with open(t["path"], "w", encoding="utf-8-sig", newline="") as f:
                w = csv.writer(f)
                w.writerow(cols)
                for r in rows:
                    w.writerow([r.get(c, "") for c in cols])
            a = _active_raw()
            for x in a.get("tables") or []:
                if (x.get("name") or "") == t["name"]:
                    x["trim_applied"] = True
            _save_active_raw(a)
            # 刷新当前表 health 里的空格提示
            hh = dict(t.get("health") or {})
            hh["space_cells"] = 0; hh["space_examples"] = []
            hh["warnings"] = [w for w in (hh.get("warnings") or []) if "多余空格" not in w]
            for x in a.get("tables") or []:
                if (x.get("name") or "") == t["name"]:
                    x["health"] = hh
            a["active"] = bool(a.get("tables"))
            _save_active_raw(a)
        except Exception:
            pass
    pr = _load_prefs()
    ent = pr.setdefault("tables", {}).setdefault(t["name"], {})
    ent["cleaned_at"] = time.strftime("%Y-%m-%d %H:%M:%S")
    _save_prefs(pr)
    report.update({"id": table_id, "name": t["name"], "stem": _short_base(t["name"]),
                   "cleaned_at": ent["cleaned_at"], "saved_as": f"data/single/clean/{os.path.basename(out_path)}",
                   "applied": True})
    return report


def clean_csv(table_id):
    """返回清洗后的整表 CSV 文本（utf-8-sig），供下载。"""
    t = _active_by_id(table_id)
    if not t:
        return None
    report, rows = _clean_build(t)
    cols = report["columns"]
    import io
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(cols)
    for r in rows:
        w.writerow([r.get(c, "") for c in cols])
    return "\ufeff" + buf.getvalue()


# ---------------- 表管理（重命名 / 删除） + 跨表合并（按关联键横向并入 / 同结构纵向追加） ----------------
def _active_raw():
    try:
        with open(ACTIVE_PATH, encoding="utf-8") as f:
            a = json.load(f)
    except Exception:
        a = {}
    if not a.get("tables"):
        return {"active": False, "tables": []}
    return a


def _save_active_raw(a):
    os.makedirs(SINGLE_DIR, exist_ok=True)
    with open(ACTIVE_PATH, "w", encoding="utf-8") as f:
        json.dump({"active": bool(a.get("tables")), "tables": a.get("tables") or [],
                   "updated_at": time.strftime("%Y-%m-%d %H:%M:%S")}, f, ensure_ascii=False, indent=2)


def _tables_list_out():
    """给前端下拉/管理列表用：带 id、名称、列（名字+类型）、行数。"""
    out = []
    prof = profile()
    by_name = {t["name"]: t for t in prof.get("tables", [])}
    for i, t in enumerate(active_tables()):
        p = by_name.get(t["name"], {})
        out.append({"id": f"t{i + 1}", "name": t["name"], "stem": _short_base(t["name"]),
                    "rows": p.get("rows", 0),
                    "columns": [{"name": c["name"], "type": c.get("type", "text")} for c in p.get("columns", [])]})
    return out


def manage_tables(table_id, action, new_name=None):
    """管理当前分析表：rename 重命名 / remove 删除某张表。返回最新画像（及 tables 列表）。"""
    a = _active_raw()
    tabs = a.get("tables") or []
    idx = None
    for i in range(len(tabs)):
        if f"t{i + 1}" == str(table_id):
            idx = i
            break
    if idx is None:
        return None
    old_name = tabs[idx].get("name") or ""
    if action == "rename":
        nn = re.sub(r"\s+", " ", str(new_name or "")).strip()
        if not nn:
            raise ValueError("新表名不能为空")
        if len(nn) > 60:
            raise ValueError("新表名最长 60 个字")
        if any(i != idx and (t.get("name") or "") == nn for i, t in enumerate(tabs)):
            raise ValueError(f"已经有叫「{nn}」的表了，换个名字")
        tabs[idx]["name"] = nn
        _save_active_raw(a)
        pr = _load_prefs()
        ent = (pr.get("tables") or {}).pop(old_name, None)
        if ent is not None:
            pr.setdefault("tables", {})[nn] = ent
            _save_prefs(pr)
    elif action == "remove":
        ent = tabs[idx]
        try:
            _library_add_one(ent.get("name") or "", os.path.join(DATA_DIR, ent.get("csv", "") or ""),
                             created_at=ent.get("created_at"))
        except Exception:
            pass
        tabs.pop(idx)
        _save_active_raw(a)
        # 只删掉该表在我们自己 data/single/tables 下的分析副本（原始上传文件在「我的表格/archive」里不动）
        p0 = os.path.join(DATA_DIR, ent.get("csv", "") or "")
        if p0 and os.path.isfile(p0) and os.path.abspath(p0).startswith(os.path.abspath(TABLES_DIR)):
            try:
                os.remove(p0)
            except Exception:
                pass
        pr = _load_prefs()
        if old_name in (pr.get("tables") or {}):
            pr["tables"].pop(old_name, None)
            _save_prefs(pr)
        # 原始上传文件移出「我的表格」进归档目录：避免下次拖新表时把刚删掉的旧表又一起读回来
        try:
            archive_inbox()
        except Exception:
            pass
    else:
        raise ValueError("不支持的操作")
    prof = profile()
    prof["tables_meta"] = _tables_list_out()
    return prof


def _uniq_name(base, taken):
    nm = base
    n = 2
    while nm in taken:
        nm = f"{base}_{n}"
        n += 1
    return nm


def _create_derived_table(name, cols, rows):
    """把合并/追加后的行落成新的分析表（CSV 副本），追加到 active 并返回它的名字。"""
    a = _active_raw()
    tabs = a.get("tables") or []
    taken = {t.get("name") for t in tabs}
    name = _uniq_name(name, taken)
    os.makedirs(TABLES_DIR, exist_ok=True)
    stem = re.sub(r"[^\w\u4e00-\u9fff.-]+", "_", _stem(name))[:36] or "merged"
    fn = f"t_merge_{stem}_{int(time.time())}.csv"
    dst = os.path.join(TABLES_DIR, fn)
    with open(dst, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=cols, extrasaction="ignore")
        w.writeheader()
        for r in rows:
            w.writerow({c: r.get(c, "") for c in cols})
    tabs.append({"name": name, "csv": os.path.join("single", "tables", fn), "src": "",
                 "derived": True, "created_at": time.strftime("%Y-%m-%d %H:%M:%S")})
    _save_active_raw({"tables": tabs})
    return name


def _load_rows_with_calc(t):
    rows = _read_rows(t["path"])
    cfg = _cfg_for(t["name"])
    if cfg.get("calc"):
        try:
            rows = _apply_calc(rows, cfg["calc"])
        except Exception:
            pass
    return rows


def _key_norm(v):
    s = str(v if v is not None else "").strip()
    if not s:
        return ""
    x = _num(s)
    if x is not None and float(x).is_integer():
        return str(int(x))
    return s.lower()


def merge_tables(body):
    """跨表合并：
    - mode=left：主表 LEFT JOIN 副表（按关联键），把副表选定列带入主表；副表同一键多行时，
      数值列求和、文本列取第一个非空值（汇总后并入，避免行数爆炸）。支持主副表关联列名不同。
    - mode=append：多张同结构表上下追加（列名并集，缺的补空）。
    返回 {"ok":True,"data": profile, "merged": {...}}。
    """
    a = _active_raw()
    tabs = a.get("tables") or []
    if not tabs:
        raise ValueError("当前没有已导入的表")
    by_id = {f"t{i + 1}": (i, t) for i, t in enumerate(tabs)}

    def _get(tid):
        if tid not in by_id:
            raise ValueError("表不存在或已切换，请刷新")
        i, t = by_id[tid]
        t2 = dict(t)
        t2["path"] = os.path.join(DATA_DIR, t.get("csv", "") or "")
        if not os.path.isfile(t2["path"]):
            raise ValueError(f"表「{t.get('name', tid)}」的数据文件不在了，请重新拖入")
        return i, t, _load_rows_with_calc(t2)

    mode = str(body.get("mode") or "left").lower()
    if mode == "append":
        ids = [str(x) for x in (body.get("ids") or [])]
        if len(ids) < 2:
            raise ValueError("纵向追加至少要选 2 张表")
        cols, all_rows = [], []
        for tid in ids:
            _, _, rows = _get(tid)
            for c in (rows[0].keys() if rows else []):
                if c not in cols:
                    cols.append(c)
            all_rows.extend(rows)
        if not all_rows:
            raise ValueError("选中的表没有数据行")
        new_name = _create_derived_table(str(body.get("name") or "").strip() or "追加合并表", cols, all_rows)
        prof = profile()
        prof["tables_meta"] = _tables_list_out()
        return {"ok": True, "data": prof, "merged": {"name": new_name, "rows": len(all_rows), "cols": cols,
                                                    "mode": "append", "sources": len(ids)}}

    # ---- left join ----
    base_id, other_id = str(body.get("base_id") or ""), str(body.get("other_id") or "")
    if not base_id or not other_id or base_id == other_id:
        raise ValueError("请选择主表和另一张副表（不能是同一张）")
    _, base_t, base_rows = _get(base_id)
    _, other_t, other_rows = _get(other_id)
    key_base = str(body.get("key_base") or "").strip()
    key_other = str(body.get("key_other") or "").strip()
    base_cols = list(base_rows[0].keys()) if base_rows else []
    other_cols = list(other_rows[0].keys()) if other_rows else []
    if key_base not in base_cols:
        raise ValueError("主表的关联列不存在，请重新选择")
    if key_other not in other_cols:
        raise ValueError("副表的关联列不存在，请重新选择")
    want = [str(c) for c in (body.get("cols") or []) if str(c) in other_cols and str(c) != key_other]
    if not want:
        raise ValueError("请勾选至少一个要带入主表的副表列")
    # 列重名处理
    out_cols = list(base_cols)
    rename_map = {}
    for c in want:
        nc = c
        if nc in out_cols or nc == key_base:
            nc = f"{_short_base(other_t['name'])[:12]}_{c}"
        while nc in out_cols:
            nc = nc + "_2"
        rename_map[c] = nc
        out_cols.append(nc)

    # 副表按关联键汇总：数值列求和，文本列取第一个非空
    buckets = {}
    for r in other_rows:
        k = _key_norm(r.get(key_other))
        if not k:
            continue
        buckets.setdefault(k, []).append(r)
    agg = {}
    for k, grp in buckets.items():
        agg[k] = {}
        for c in want:
            vals = [g.get(c) for g in grp if _cell_text(g.get(c)) != ""]
            if not vals:
                agg[k][c] = ""
                continue
            nums = [_num(v) for v in vals]
            if all(x is not None for x in nums):
                agg[k][c] = int(sum(nums)) if all(float(x).is_integer() for x in nums) else round(sum(nums), 4)
            else:
                agg[k][c] = vals[0]

    matched = 0
    merged_rows = []
    base_keys = set()
    for r in base_rows:
        k = _key_norm(r.get(key_base))
        if k:
            base_keys.add(k)
        nr = {c: r.get(c, "") for c in base_cols}
        hit = agg.get(k) if k else None
        if hit:
            matched += 1
            for c in want:
                nr[rename_map[c]] = hit[c]
        else:
            for c in want:
                nr[rename_map[c]] = ""
        merged_rows.append(nr)
    if not merged_rows:
        raise ValueError("主表没有数据行")
    new_name = str(body.get("name") or "").strip() or f"合并_{_short_base(base_t['name'])[:16]}+{_short_base(other_t['name'])[:16]}"
    new_name = _create_derived_table(new_name, out_cols, merged_rows)
    prof = profile()
    prof["tables_meta"] = _tables_list_out()
    info = {"name": new_name, "mode": "left", "rows": len(merged_rows), "cols": out_cols,
            "added_cols": [{"from": c, "as": rename_map[c]} for c in want],
            "key_base": key_base, "key_other": key_other,
            "matched": matched, "matched_pct": round(matched * 100 / max(1, len(base_rows)), 1),
            "unmatched_base": len(base_rows) - matched,
            "other_rows_total": len(other_rows), "other_keys": len(buckets),
            "unmatched_other_keys": len([k for k in buckets if k not in base_keys])}
    return {"ok": True, "data": prof, "merged": info}

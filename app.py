# -*- coding: utf-8 -*-
"""知秋 · 经营分析 Agent（社区版）本地 Web 服务（纯标准库 http.server，端口 8767）。

启动：python app.py   或双击 启动经营分析.bat     打开：http://127.0.0.1:8767/
环境变量：PORT=8767（端口）  NO_BROWSER=1（启动后不自动开浏览器）
接口：
  GET  /                → web/index.html
  GET  /report          → eval/report.html（评测报告）
  GET  /api/overview    → 首页经营概览（KPI + 当年各月趋势）
  GET  /api/samples     → 样例问题
  GET  /api/stats       → 数据规模统计
  GET  /api/schema      → 指标/维度/口径定义
  POST /api/ask         → {"question": "..."} → 结构化答案（写 logs/queries.jsonl）
  POST /api/feedback    → {"question","helpful","note"} → 写 logs/feedback.jsonl
  POST /api/upload?name=订单.xlsx → 原始文件字节 → 存进「我的表格」并立即自动校验+导入
      三张标准表齐 → 经营分析模式；只拖一张/还不齐 → 自动进入单表模式分析这一张
  GET  /api/table       → 单表模式当前表的画像（未启用时 active=false）
  POST /api/table/clear → 退出单表模式，回到经营分析
"""
import json
import os
import sys
import threading
import time
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse

if getattr(sys, "frozen", False):
    RUN_DIR = os.path.dirname(sys.executable)          # 打包后：日志/数据放 exe 旁边
    RES_DIR = getattr(sys, "_MEIPASS", RUN_DIR)        # 打包后：web / eval 资源在临时解包目录
else:
    RUN_DIR = os.path.dirname(os.path.abspath(__file__))
    RES_DIR = RUN_DIR


def _ensure_frozen_runtime():
    """打包成 exe 后首次运行：把内置 data/ 复制到 exe 旁边（用户可改/会备份在这里），并准备「我的表格」目录。"""
    if not getattr(sys, "frozen", False):
        return
    try:
        import shutil
        src = os.path.join(RES_DIR, "data")
        dst = os.path.join(RUN_DIR, "data")
        if os.path.isdir(src) and not os.path.exists(dst):
            shutil.copytree(src, dst)
        inbox = os.path.join(RUN_DIR, "我的表格")
        os.makedirs(inbox, exist_ok=True)
        note = os.path.join(inbox, "把表格放这里.txt")
        if not os.path.exists(note):
            with open(note, "w", encoding="utf-8") as f:
                f.write("把你的订单 / 费用 / 目标表（或任意 Excel / CSV 表）放进这个文件夹，再双击程序启动，会自动识别并导入。\n"
                        "支持 .xlsx / .xls / .xlsm / .csv；别放 ~$ 开头的 Excel 临时文件。\n")
    except Exception as e:
        print(f"[warn] 初始化运行目录失败：{type(e).__name__}: {e}")


_ensure_frozen_runtime()

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)) if not getattr(sys, "frozen", False) else RES_DIR)
if os.path.isdir(os.path.join(RUN_DIR, "analyst_agent")) and RUN_DIR not in sys.path:
    sys.path.insert(0, RUN_DIR)

from analyst_agent.agent import answer, overview, samples, stats  # noqa: E402
from analyst_agent.semantic import METRICS, DIMS  # noqa: E402
from analyst_agent.importer import import_inbox, save_upload, INBOX_DIR  # noqa: E402
from analyst_agent import table_agent  # noqa: E402

HOST, PORT = "127.0.0.1", int(os.environ.get("PORT", "8767"))
WEB_DIR = os.path.join(RES_DIR, "web")
LOG_DIR = os.path.join(RUN_DIR, "logs")
os.makedirs(LOG_DIR, exist_ok=True)
QUERY_LOG = os.path.join(LOG_DIR, "queries.jsonl")
FEEDBACK_LOG = os.path.join(LOG_DIR, "feedback.jsonl")


def _append_jsonl(path, obj):
    try:
        with open(path, "a", encoding="utf-8") as f:
            f.write(json.dumps(obj, ensure_ascii=False) + "\n")
    except Exception as e:  # pragma: no cover
        print("[warn] log failed:", e)


def _biz_boss_report(rtype="month"):
    """标准三表经营模式下的一页简报数据（基于 /api/overview）。"""
    ov = overview()
    monthly = ov.get("monthly") or []
    cur = monthly[-1] if monthly else {}
    period = cur.get("month") or (ov.get("period") or {}).get("last") or "本期"
    label = "周报" if str(rtype).lower().startswith("w") else "月报"
    kpis = []
    for k in (ov.get("kpis") or [])[:4]:
        kpis.append({"label": k.get("label", ""), "value": k.get("value", ""), "sub": k.get("delta", "")})
    if cur and not kpis:
        kpis.append({"label": "营收", "value": f"{cur.get('revenue', 0):,.2f}", "sub": period})
    trend = monthly[-6:]
    vals = [round((m.get("revenue") or 0) / 10000.0, 2) for m in trend]
    bullets = []
    if cur:
        bullets.append(f"{period} 营收 {cur.get('revenue', 0):,.2f}，毛利率 {cur.get('gross_margin', 0):.2f}%，净利率 {cur.get('net_margin', 0):.2f}%。")
    gk = next((k for k in (ov.get("kpis") or []) if "毛利率" in k.get("label", "")), None)
    if gk:
        bullets.append(f"全年毛利率 {gk.get('value')}，较上年 {gk.get('delta')}。")
    if len(trend) >= 2:
        a0, a1 = trend[-2].get("revenue") or 0, trend[-1].get("revenue") or 0
        if a0:
            bullets.append(f"{trend[-1].get('month')} 营收较上月 {((a1 - a0) / abs(a0) * 100):+.1f}%。")
    if not bullets:
        bullets = ["当前是示例账套，拖入你的订单明细/费用/目标表即可生成你自己的简报。"]
    text_summary = f"知秋 · 老板{label}（{period}）\n" + "\n".join(
        [f"{k['label']}：{k['value']}（{k.get('sub', '')}）" for k in kpis] + bullets)
    return {"mode": "biz", "title": "知秋 · 老板经营简报", "report_type": label,
            "period_label": f"{period}（标准经营分析）", "generated_at": time.strftime("%Y-%m-%d %H:%M"),
            "source": ov.get("company", "知秋") + " · 标准经营账套", "measure": "营收",
            "kpis": kpis, "top": {"dim": "", "items": []},
            "trend": {"labels": [m.get("month", "") for m in trend], "values": vals, "unit": "万"},
            "bullets": bullets, "text_summary": text_summary,
            "note": "标准经营模式暂无自动 Top 客户/产品排行，可在单表模式导入订单明细后导出带排行的简报。"}


class Handler(BaseHTTPRequestHandler):
    server_version = "AnalystAgent/1.1"

    def log_message(self, fmt, *args):  # 安静一点：只打印错误
        if args and str(args[1]).startswith(("4", "5")):
            sys.stderr.write("[http] " + fmt % args + "\n")

    # ---------- helpers ----------
    def _send(self, code, body, ctype="application/json; charset=utf-8"):
        if isinstance(body, (dict, list)):
            body = json.dumps(body, ensure_ascii=False).encode("utf-8")
        elif isinstance(body, str):
            body = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _read_json(self):
        try:
            n = int(self.headers.get("Content-Length", "0") or 0)
            raw = self.rfile.read(n) if n else b"{}"
            return json.loads(raw.decode("utf-8") or "{}")
        except Exception:
            return {}

    # ---------- GET ----------
    def do_GET(self):
        parsed = urlparse(self.path)
        path = parsed.path
        try:
            if path in ("/", "/index.html"):
                with open(os.path.join(WEB_DIR, "index.html"), "rb") as f:
                    self._send(200, f.read(), "text/html; charset=utf-8")
            elif path in ("/dash", "/dashboard.html"):
                with open(os.path.join(WEB_DIR, "dashboard.html"), "rb") as f:
                    self._send(200, f.read(), "text/html; charset=utf-8")
            elif path.startswith("/vendor/"):
                fn = os.path.basename(path[len("/vendor/"):])
                fp = os.path.join(WEB_DIR, "vendor", fn)
                if not os.path.isfile(fp):
                    self._send(404, {"ok": False, "error": "not found"})
                    return
                ctype = "application/javascript; charset=utf-8" if fn.endswith(".js") else "application/octet-stream"
                with open(fp, "rb") as f:
                    self._send(200, f.read(), ctype)
            elif path == "/report":
                with open(os.path.join(RES_DIR, "eval", "report.html"), "rb") as f:
                    self._send(200, f.read(), "text/html; charset=utf-8")
            elif path == "/api/overview":
                self._send(200, {"ok": True, "data": overview()})
            elif path == "/api/samples":
                self._send(200, {"ok": True, "data": samples()})
            elif path == "/api/stats":
                self._send(200, {"ok": True, "data": stats()})
            elif path == "/api/table":
                self._send(200, {"ok": True, "data": table_agent.profile()})
            elif path == "/api/library":
                self._send(200, {"ok": True, "data": table_agent.library_list()})
            elif path == "/api/boss_report":
                from urllib.parse import parse_qs
                qs = parse_qs(parsed.query)
                rtype = (qs.get("type") or ["month"])[0]
                tid = (qs.get("table_id") or [""])[0] or None
                rep = table_agent.boss_report(rtype, tid)
                if rep is None:
                    rep = _biz_boss_report(rtype)
                self._send(200, {"ok": True, "data": rep})
            elif path == "/api/table/data":
                from urllib.parse import parse_qs
                tid = (parse_qs(parsed.query).get("id") or [""])[0]
                d = table_agent.table_data(tid)
                if d is None:
                    self._send(404, {"ok": False, "error": "表不存在或已切换，请刷新"})
                else:
                    self._send(200, {"ok": True, "data": d})
            elif path == "/api/table/prefs":
                from urllib.parse import parse_qs
                tid = (parse_qs(parsed.query).get("id") or [""])[0]
                pr = table_agent.get_prefs(tid)
                if pr is None:
                    self._send(404, {"ok": False, "error": "表不存在或已切换，请刷新"})
                else:
                    self._send(200, {"ok": True, "data": pr})
            elif path == "/api/table/config":
                from urllib.parse import parse_qs
                tid = (parse_qs(parsed.query).get("id") or [""])[0]
                cfg = table_agent.get_config(tid)
                if cfg is None:
                    self._send(404, {"ok": False, "error": "表不存在或已切换，请刷新"})
                else:
                    self._send(200, {"ok": True, "data": cfg})
            elif path == "/api/table/clean":
                from urllib.parse import parse_qs
                tid = (parse_qs(parsed.query).get("id") or [""])[0]
                rep = table_agent.clean_preview(tid)
                if rep is None:
                    self._send(404, {"ok": False, "error": "表不存在或已切换，请刷新"})
                else:
                    self._send(200, {"ok": True, "data": rep})
            elif path == "/api/table/clean/export":
                from urllib.parse import parse_qs
                tid = (parse_qs(parsed.query).get("id") or [""])[0]
                csv_text = table_agent.clean_csv(tid)
                if csv_text is None:
                    self._send(404, {"ok": False, "error": "表不存在或已切换，请刷新"})
                else:
                    self._send(200, csv_text, "text/csv; charset=utf-8")
            elif path == "/api/schema":
                self._send(200, {"ok": True, "data": {
                    "metrics": [{"key": k, **v} for k, v in METRICS.items()],
                    "dims": [{"key": k, **v} for k, v in DIMS.items()],
                }})
            else:
                self._send(404, {"ok": False, "error": "not found"})
        except FileNotFoundError:
            self._send(500, {"ok": False, "error": "web/index.html 不存在"})
        except Exception as e:
            self._send(500, {"ok": False, "error": f"{type(e).__name__}: {e}"})

    # ---------- 网页拖拽上传：存进「我的表格」并立即导入 ----------
    def _handle_upload(self, parsed):
        try:
            from urllib.parse import parse_qs, unquote
            qs = parse_qs(parsed.query)
            name = unquote(str((qs.get("name") or [""])[0]))
            n = int(self.headers.get("Content-Length", "0") or 0)
            if n <= 0:
                self._send(400, {"ok": False, "error": "文件内容为空"})
                return
            if n > 21 * 1024 * 1024:
                self._send(413, {"ok": False, "error": "文件超过 20 MB 上限"})
                return
            data = self.rfile.read(n)
            st = save_upload(name, data)
            if st.get("state") == "rejected":
                self._send(200, {"ok": False, "error": st.get("message", "上传被拒绝")})
                return
            if st.get("state") == "imported":
                # 三张标准表齐了 → 退出单表模式，回到经营分析
                table_agent.clear_active()
            elif st.get("state") in ("incomplete", "error"):
                # 还不齐三张标准表，或三张表校验没通过 → 把「我的表格」里能读的表都按「任意表格分析模式」出画像（1 张、2 张、N 张都行）
                try:
                    exts = (".csv", ".xlsx", ".xlsm", ".xls")
                    inbox = [os.path.join(INBOX_DIR, f) for f in sorted(os.listdir(INBOX_DIR))
                             if not f.startswith(("~$", ".")) and os.path.splitext(f)[1].lower() in exts] if os.path.isdir(INBOX_DIR) else []
                    if inbox:
                        prof = table_agent.register_tables(inbox, [os.path.basename(p) for p in inbox])
                        if prof.get("active"):
                            st["multi"] = {"count": prof.get("count", len(prof.get("tables", []))),
                                           "tables": [{k: t.get(k) for k in ("name", "stem", "rows", "cols", "measure", "time_col", "dims", "health")}
                                                      for t in prof.get("tables", [])],
                                           "relations": prof.get("relations", []),
                                           "samples": prof.get("samples", [])}
                            if prof.get("errors"):
                                st["multi"]["errors"] = prof["errors"]
                        else:
                            st["multi_error"] = prof.get("error", "画像失败")
                except Exception as e:
                    st["multi_error"] = f"{type(e).__name__}: {e}"
            self._send(200, {"ok": True, "data": st})
        except Exception as e:
            self._send(500, {"ok": False, "error": f"{type(e).__name__}: {e}"})

    # ---------- POST ----------
    def do_POST(self):
        parsed = urlparse(self.path)
        path = parsed.path
        if path == "/api/upload":
            self._handle_upload(parsed)
            return
        if path == "/api/table/clear":
            table_agent.clear_active()
            moved = table_agent.archive_inbox()  # 切回经营分析时把「我的表格」里已拖入的表归档，避免下次混进旧表
            self._send(200, {"ok": True, "data": {"active": False, "archived_files": moved}})
            return
        body = self._read_json()
        try:
            if path == "/api/ask":
                q = str(body.get("question", "")).strip()
                if not q:
                    self._send(400, {"ok": False, "error": "问题不能为空"})
                    return
                if len(q) > 200:
                    q = q[:200]
                t0 = time.time()
                ans = table_agent.answer_table(q) if table_agent.is_active() else answer(q)
                ans["elapsed_ms"] = int((time.time() - t0) * 1000)
                _append_jsonl(QUERY_LOG, {
                    "ts": time.strftime("%Y-%m-%d %H:%M:%S"), "question": q, "type": ans.get("type"),
                    "ready": ans.get("ready"), "headline": ans.get("headline"),
                    "confidence": (ans.get("confidence") or {}).get("score"),
                })
                self._send(200, {"ok": True, "data": ans})
            elif path == "/api/table/prefs":
                pr = table_agent.set_prefs(str(body.get("id", "")), body.get("hidden") or [], body.get("masked") or [])
                if pr is None:
                    self._send(404, {"ok": False, "error": "表不存在或已切换，请刷新"})
                else:
                    self._send(200, {"ok": True, "data": pr})
            elif path == "/api/table/config":
                try:
                    cfg = table_agent.set_config(str(body.get("id", "")), body)
                except ValueError as ve:
                    self._send(200, {"ok": False, "error": str(ve)})
                    return
                if cfg is None:
                    self._send(404, {"ok": False, "error": "表不存在或已切换，请刷新"})
                else:
                    self._send(200, {"ok": True, "data": cfg})
            elif path == "/api/table/clean":
                rep = table_agent.apply_clean(str(body.get("id", "")), bool(body.get("trim_spaces", True)))
                if rep is None:
                    self._send(404, {"ok": False, "error": "表不存在或已切换，请刷新"})
                else:
                    self._send(200, {"ok": True, "data": rep})
            elif path == "/api/table/manage":
                try:
                    prof = table_agent.manage_tables(str(body.get("id", "")), str(body.get("action", "")), body.get("name"))
                except ValueError as ve:
                    self._send(200, {"ok": False, "error": str(ve)})
                    return
                if prof is None:
                    self._send(404, {"ok": False, "error": "表不存在或已切换，请刷新"})
                else:
                    self._send(200, {"ok": True, "data": prof})
            elif path == "/api/library/load":
                try:
                    prof = table_agent.library_load(body.get("ids") or [])
                except ValueError as ve:
                    self._send(200, {"ok": False, "error": str(ve)})
                    return
                self._send(200, {"ok": True, "data": prof})
            elif path == "/api/table/merge":
                try:
                    res = table_agent.merge_tables(body)
                except ValueError as ve:
                    self._send(200, {"ok": False, "error": str(ve)})
                    return
                except Exception as ve:
                    self._send(200, {"ok": False, "error": f"合并失败：{type(ve).__name__}: {ve}"})
                    return
                self._send(200, res)
            elif path == "/api/feedback":
                _append_jsonl(FEEDBACK_LOG, {
                    "ts": time.strftime("%Y-%m-%d %H:%M:%S"),
                    "question": body.get("question", ""), "helpful": body.get("helpful"),
                    "note": str(body.get("note", ""))[:500],
                })
                self._send(200, {"ok": True})
            else:
                self._send(404, {"ok": False, "error": "not found"})
        except Exception as e:
            self._send(500, {"ok": False, "error": f"{type(e).__name__}: {e}"})


def _open_browser_later(url, delay=0.8):
    if os.environ.get("NO_BROWSER", "").strip() in ("1", "true", "yes"):
        return
    def _go():
        time.sleep(delay)
        try:
            webbrowser.open(url)
        except Exception:
            pass
    threading.Thread(target=_go, daemon=True).start()


def main():
    # 启动前先看「我的表格」文件夹：用户把自己的 Excel/CSV 放进去，这里自动校验+导入（原数据自动备份）
    try:
        st = import_inbox()
        if st.get("state") == "imported":
            table_agent.clear_active()  # 三张标准表齐了：退出单表/多表模式，回经营分析
        elif st.get("state") == "incomplete" and not table_agent.is_active():
            # 「我的表格」里的表还不齐三张标准表 → 自动按任意表格分析模式（1 张 / 多张都行）
            try:
                exts = (".csv", ".xlsx", ".xlsm", ".xls")
                inbox = [os.path.join(INBOX_DIR, f) for f in sorted(os.listdir(INBOX_DIR))
                         if not f.startswith(("~$", ".")) and os.path.splitext(f)[1].lower() in exts] if os.path.isdir(INBOX_DIR) else []
                if inbox:
                    table_agent.register_tables(inbox, [os.path.basename(p) for p in inbox])
            except Exception as e:
                print(f"[warn] 任意表格分析模式初始化失败：{type(e).__name__}: {e}")
        if st.get("state") in ("incomplete", "error"):
            print("[提示] 「我的表格」里的文件还没导入成功，详见 data\\import_report.md")
    except Exception as e:  # 自动导入失败不影响用原数据启动
        print(f"[warn] 「我的表格」自动导入失败：{type(e).__name__}: {e}")
    ThreadingHTTPServer.allow_reuse_address = True
    url = f"http://{HOST}:{PORT}/"
    try:
        srv = ThreadingHTTPServer((HOST, PORT), Handler)
    except OSError as e:
        print(f"[错误] 端口 {PORT} 被占用或无法监听：{e}")
        print("  可能已经有一个实例在运行——直接打开上面的地址即可；或设置环境变量 PORT=8768 换端口。")
        _open_browser_later(url)
        time.sleep(1.2)
        return
    print(f"[analyst-agent] {url}  (Ctrl+C 停止)")
    _open_browser_later(url)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\nbye")
    finally:
        srv.server_close()


if __name__ == "__main__":
    main()

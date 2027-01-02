#!/usr/bin/env python3
"""回归测试：发版前一键跑核心链。用临时库/临时配置，不碰真实数据、不联网、不花 API 费用。
用法：python3 selftest.py   全部通过退出码 0，有失败退出码 1。
"""
import io, json, os, sys, tempfile, threading, urllib.error, urllib.request
from pathlib import Path

BASE = Path(__file__).resolve().parent
tmp = Path(tempfile.mkdtemp(prefix="ledger-selftest-"))
os.environ["LEDGER_DB"] = str(tmp / "test.db")
os.environ["LEDGER_CONFIG"] = str(tmp / "config.json")
os.environ["LEDGER_BACKUP_DIR"] = str(tmp / "backups")
os.environ["LEDGER_DATA_DIR"] = str(tmp / "data")
sys.path.insert(0, str(BASE))
import server  # noqa: E402

RESULTS = []


def check(name, fn):
    try:
        detail = fn() or ""
        RESULTS.append((True, name, str(detail)))
        print(f"✓ {name}" + (f"：{detail}" if detail else ""))
    except Exception as e:
        RESULTS.append((False, name, f"{type(e).__name__}: {e}"))
        print(f"✗ {name}：{type(e).__name__}: {e}")


def t_selfcheck():
    r = server.run_selfcheck(network=False)
    names = [c["name"] for c in r["checks"]]
    for must in ("Python 版本", "XML 组件 expat", "Excel 组件 openpyxl",
                 "SQLite 可写", "截图收件箱 inbox", "备份目录 backups", "AI 配置"):
        assert must in names, f"缺检查项 {must}"
    fails = [c for c in r["checks"] if c["status"] == "fail"]
    assert not fails, f"自检有失败项：{fails}"
    assert server.SELFCHECK_PATH.exists()
    return f"v{r['version']} 通过{r['summary']['pass']} 警告{r['summary']['warn']} 失败0"


def t_no_expat_friendly():
    orig = server._import_expat
    server._import_expat = lambda: (_ for _ in ()).throw(
        ImportError("No module named expat; use SimpleXMLTreeBuilder instead"))
    try:
        r = server.run_selfcheck(network=False)
    finally:
        server._import_expat = orig
    c = [x for x in r["checks"] if x["name"].startswith("XML")][0]
    assert c["status"] == "fail" and "启动台账" in c["fix"], c
    return "无 expat 时自检报失败并给出换 Python 的修复建议"


def t_cert_friendly():
    orig = server.urllib.request.urlopen
    def boom(*a, **k):
        raise urllib.error.URLError(
            "[SSL: CERTIFICATE_VERIFY_FAILED] certificate verify failed: "
            "self-signed certificate in certificate chain")
    server.urllib.request.urlopen = boom
    try:
        c = server.check_deepseek_reachable("https://api.deepseek.com")
    finally:
        server.urllib.request.urlopen = orig
    assert c["status"] == "warn" and "curl" in c["fix"], c
    return "证书失败判为警告并提示自动走系统 curl"


def t_network_down():
    orig = server.urllib.request.urlopen
    server.urllib.request.urlopen = lambda *a, **k: (_ for _ in ()).throw(
        urllib.error.URLError("getaddrinfo failed"))
    try:
        c = server.check_deepseek_reachable("https://api.deepseek.com")
    finally:
        server.urllib.request.urlopen = orig
    assert c["status"] == "fail" and "网络" in c["fix"], c
    return "断网判为失败并提示查网络/代理"


def make_sample_excel(path):
    import openpyxl
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "事项台账"
    ws.append(server.COLUMNS)
    ws.append(["9001", "中卫", "示例事项", "临时工作", "进行中", "我方", "跟进",
               "2026-12-30", "", "", "lsy", "示例群", "待确认", "示例原话", "2026-12-30", ""])
    hs = wb.create_sheet("历史记录"); hs.append(server.HISTORY_COLS)
    hs.append(["2026-12-30 10:00", "9001", "新建", "示例", "lsy", "示例群"])
    wb.save(path)


def t_import_proposal_export():
    server.init_db()
    sample = tmp / "sample.xlsx"; make_sample_excel(sample)
    r = server.import_excel(sample)
    assert r["items"] == 1 and r["history"] == 1, r
    prev = server.preview_proposals([{"action": "update", "事项ID": "9001",
        "事项": "示例事项", "当前节点": "已推进", "置信状态": "已确认"}])
    assert prev[0]["kind"] == "update", prev
    applied = server.apply_proposals(
        [{"action": "create", "事项ID": "9002", "主体": "检验", "事项": "新示例",
          "分类": "开票", "当前节点": "待开票", "置信状态": "待确认"}], None)
    assert applied["created"] == 1, applied
    out = tmp / "export.xlsx"; exp = server.export_excel(out)
    assert exp["items"] == 2 and "事项台账" in exp["sheets"], exp
    v = server.validate(); assert v["total"] == 2, v
    return "导入1行→提案更新匹配→新建落账→导出2行→校验正常"


class FakeResp(io.BytesIO):
    def __enter__(self): return self
    def __exit__(self, *a): self.close()


def t_ai_mock():
    server.save_config(api_key="sk-selftest-fake-key-1234")
    payload = {"choices": [{"message": {"content": json.dumps(
        [{"action": "create", "事项ID": "9003", "主体": "中卫", "事项": "AI示例",
          "分类": "临时工作", "当前节点": "已识别", "置信状态": "待确认"}],
        ensure_ascii=False)}}], "usage": {"total_tokens": 10}}
    orig = server.urllib.request.urlopen
    seen = {}
    def fake(req, timeout=None, context=None):
        seen["auth"] = req.headers.get("Authorization", "")
        seen["body"] = json.loads(req.data.decode())
        return FakeResp(json.dumps(payload).encode())
    server.urllib.request.urlopen = fake
    try:
        r = server.ai_recognize([], "示例聊天文字")
    finally:
        server.urllib.request.urlopen = orig
    assert r["proposals"][0]["事项ID"] == "9003", r
    assert seen["body"]["model"] == "deepseek-flash", seen["body"].get("model")
    return "AI mock 返回提案并完成预览匹配（未联网、未花费用）"


def t_ai_cert_fallback_curl():
    payload = {"choices": [{"message": {"content": "[]"}}], "usage": {}}
    orig_open, orig_run = server.urllib.request.urlopen, server.subprocess.run
    server.urllib.request.urlopen = lambda *a, **k: (_ for _ in ()).throw(
        urllib.error.URLError("[SSL: CERTIFICATE_VERIFY_FAILED] self-signed"))
    class R: returncode = 0; stdout = json.dumps(payload).encode(); stderr = b""
    server.subprocess.run = lambda *a, **k: R()
    try:
        r = server.ai_recognize([], "示例文字")
    finally:
        server.urllib.request.urlopen, server.subprocess.run = orig_open, orig_run
    assert r["proposals"] == [], r
    return "证书失败时自动改走系统 curl 并拿到结果"


def t_diagnostics_redacted():
    server.record_error("selftest", ValueError(
        "boom sk-abcdefgh12345678 Bearer abcdefgh12345678"))
    txt = server.diagnostics_text(network=False)
    assert "sk-abcdefgh" not in txt and "abcdefgh12345678" not in txt, txt
    assert server.VERSION in txt and "自检" in txt
    return "诊断信息含版本/自检/最近错误，且 key 已脱敏"


def t_http_save_all_fields():
    from http.server import ThreadingHTTPServer
    srv = ThreadingHTTPServer(("127.0.0.1", 0), server.Handler)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    base = f"http://127.0.0.1:{srv.server_address[1]}"
    def req(method, path, body=None, raw=None, cookie=""):
        r = urllib.request.Request(base + path, method=method,
            data=raw if raw is not None else (json.dumps(body).encode() if body is not None else None),
            headers={"Content-Type": "application/json", "Cookie": cookie})
        try:
            with urllib.request.urlopen(r, timeout=10) as resp:
                return resp.status, json.loads(resp.read() or b"{}"), resp.headers
        except urllib.error.HTTPError as e:
            return e.code, json.loads(e.read() or b"{}"), e.headers
    try:
        # 未登录不能进台账；首次引导创建管理员
        code, d, _h = req("GET", "/api/items")
        assert code == 401 and d.get("needs_setup"), (code, d)
        code, d, h = req("POST", "/api/auth/setup",
                         {"name": "管理员甲", "password": "admin-pass"})
        assert code == 200 and d["user"]["role"] == "admin", (code, d)
        admin_cookie = h.get("Set-Cookie", "").split(";")[0]
        assert admin_cookie.startswith("ledger_session=")
        code, d, _h = req("POST", "/api/items", {"subject": "中卫", "title": "保存测试",
                      "category": "临时工作", "confidence": "待确认"},
                     cookie=admin_cookie)
        assert code == 200, (code, d); iid = d["id"]
        full = {f: f"值-{f}" for f in server.FIELDS}
        full.update({"subject": "检验", "title": "全字段保存", "category": "开票",
                     "confidence": "已确认", "shot_time": "2026-12-31 09:30",
                     "force_end": "", "evidence": "长" * 5000, "note": "备注" * 1000})
        code, d, _h = req("PUT", f"/api/items/{iid}", full, cookie=admin_cookie)
        assert code == 200 and d.get("ok"), (code, d)
        code, d, _h = req("GET", "/api/items", cookie=admin_cookie)
        it = [i for i in d["items"] if i["id"] == iid][0]
        assert it["title"] == "全字段保存" and len(it["evidence"]) == 5000, it
        # 坏 JSON / 空字段必须返回 JSON 错误，不能断连接
        code, d, _h = req("PUT", f"/api/items/{iid}", raw=b"{bad json", cookie=admin_cookie)
        assert code == 400 and "error" in d, (code, d)
        code, d, _h = req("PUT", f"/api/items/{iid}", {}, cookie=admin_cookie)
        assert code == 400 and "error" in d, (code, d)
        code, d, _h = req("PUT", "/api/items/999999", full, cookie=admin_cookie)
        assert code == 404, (code, d)
        # 员工账号 + 权限隔离 + 主体自定义
        code, d, _h = req("POST", "/api/users",
                          {"name": "员工乙", "password": "emp-pass",
                           "role": "employee", "subjects": ["检验"]},
                          cookie=admin_cookie)
        assert code == 200, (code, d); emp_id = d["user"]["id"]
        code, d, h = req("POST", "/api/auth/login",
                         {"name": "员工乙", "password": "emp-pass"})
        assert code == 200, (code, d)
        emp_cookie = h.get("Set-Cookie", "").split(";")[0]
        code, d, _h = req("GET", "/api/items", cookie=emp_cookie)
        titles = [i["title"] for i in d["items"]]
        assert "全字段保存" in titles, titles          # 分配主体检验可见
        assert "示例事项" not in titles, titles        # 中卫他人事项不可见
        code, d, _h = req("PUT", f"/api/items/{iid}", full, cookie=emp_cookie)
        assert code == 403, (code, d)                  # 不能改他人事项
        code, d, _h = req("POST", "/api/items",
                          {"subject": "中卫", "title": "员工自己的", "owner": "别人"},
                          cookie=emp_cookie)
        assert code == 200, (code, d)
        code, d, _h = req("GET", "/api/items", cookie=emp_cookie)
        own = [i for i in d["items"] if i["title"] == "员工自己的"][0]
        assert own["owner"] == "员工乙", own            # 负责人强制为当前用户
        code, d, _h = req("GET", "/api/history", cookie=emp_cookie)
        assert any(hh["operator"] == "员工乙" for hh in d["history"]), d
        # 停用员工后不能登录
        code, d, _h = req("PUT", f"/api/users/{emp_id}", {"active": False},
                          cookie=admin_cookie)
        assert code == 200, (code, d)
        code, d, _h = req("POST", "/api/auth/login",
                          {"name": "员工乙", "password": "emp-pass"})
        assert code == 401, (code, d)
        code, d, _h = req("PUT", f"/api/users/{emp_id}", {"active": True},
                          cookie=admin_cookie)
        assert code == 200, (code, d)
        # 主体增删改名
        code, d, _h = req("POST", "/api/subjects", {"name": "新主体甲"},
                          cookie=admin_cookie)
        assert code == 200 and "新主体甲" in d["subjects"], (code, d)
        code, d, _h = req("PUT", "/api/subjects",
                          {"old": "检验", "new": "检验改名"}, cookie=admin_cookie)
        assert code == 200 and d["updated_items"] >= 1, (code, d)
        code, d, _h = req("GET", "/api/items", cookie=admin_cookie)
        assert any(i["subject"] == "检验改名" for i in d["items"])
        assert "检验改名" in d["subjects"]
        code, d, _h = req("DELETE", "/api/subjects", {"name": "检验改名"},
                          cookie=admin_cookie)
        assert code == 400, (code, d)                  # 有事项禁止删
        code, d, _h = req("DELETE", "/api/subjects", {"name": "新主体甲"},
                          cookie=admin_cookie)
        assert code == 200 and "新主体甲" not in d["subjects"], (code, d)
        # 密码不明文
        with server.db() as c:
            stored = c.execute("SELECT pass_hash FROM users WHERE name='管理员甲'"
                               ).fetchone()["pass_hash"]
        assert "admin-pass" not in stored and stored.startswith("pbkdf2$")
        return "未登录401→建管理员→保存全字段→员工隔离/禁改他人/停用→主体增删改名同步→密码哈希"
    finally:
        srv.shutdown()


def t_auto_backup():
    import time as _time
    from datetime import datetime, timedelta
    # 导入/落账已触发自动备份（核心链测试后应有备份）
    st = server.backup_status()
    assert st["has_data"] and st["count"] >= 1, st
    assert st["last_time"] and st["age_hours"] <= 2, st
    # 立即备份生成新文件
    name = server.make_auto_backup("manual")
    assert name and (server.AUTO_BACKUP_DIR / name).exists(), name
    # 每小时线程逻辑：间隔改短后自动产生备份
    orig_interval = server.BACKUP_INTERVAL_SEC
    server.BACKUP_INTERVAL_SEC = 1
    before = server.backup_status()["count"]
    server.start_backup_thread()
    _time.sleep(2.6)
    server.BACKUP_INTERVAL_SEC = orig_interval
    after = server.backup_status()["count"]
    assert after > before, (before, after)
    # 轮转：造 60 份旧小时备份 + 20 天前每天一份，应删到保留规则内
    import shutil as _sh
    src = server.AUTO_BACKUP_DIR / server.list_auto_backups()[0]["name"]
    now = datetime.now()
    for h in range(3, 63):
        t = now - timedelta(hours=h)
        _sh.copy2(src, server.AUTO_BACKUP_DIR / f"ledger-{t:%Y%m%d-%H%M}.db")
    for d in range(15, 25):
        t = now - timedelta(days=d)
        _sh.copy2(src, server.AUTO_BACKUP_DIR / f"ledger-{t:%Y%m%d}-0800.db")
    server._rotate_backups(now)
    names = [b["name"] for b in server.list_auto_backups()]
    assert len(names) <= 48 + 14, len(names)
    old_day = (now - timedelta(days=20)).strftime("%Y%m%d")
    assert not any(old_day in n for n in names), names
    # 恢复：备份后加一行，恢复应回到备份时行数，且恢复前自动备份当前库
    snap = server.make_auto_backup("manual")
    with server.db() as c:
        n0 = c.execute("SELECT COUNT(*) n FROM items").fetchone()["n"]
        c.execute("INSERT INTO items(sort_order,item_id,subject,title) VALUES(9999,'9999','中卫','恢复测试行')")
    r = server.restore_auto_backup(snap)
    assert r["restored"] == snap and r["pre_backup"], r
    with server.db() as c:
        n1 = c.execute("SELECT COUNT(*) n FROM items").fetchone()["n"]
        assert not c.execute("SELECT 1 FROM items WHERE item_id='9999'").fetchone()
    assert n1 == n0, (n0, n1)
    # 自检含备份项且通过
    sc = server.run_selfcheck(network=False)
    bc = [c for c in sc["checks"] if c["name"] == "每小时自动备份"]
    assert bc and bc[0]["status"] == "pass", bc
    return f"导入触发+立即+短间隔线程+轮转保留{len(names)}份+恢复回滚{n0}行一致+自检通过"

def t_columns_and_note():
    import re as _re
    html = (BASE / "index.html").read_text(encoding="utf-8")
    cols = _re.findall(r'\{f:"(\w+)",label:"([^"]+)"', html.split("const COLS=[")[1].split("];")[0])
    labels = [x[1] for x in cols]
    assert labels[:6] == ["事项ID", "主体", "分类", "事项", "当前节点", "等谁"], labels
    assert "下一步" not in labels and labels[-1] == "备注", labels
    assert "next_step" not in html, "表格/抽屉仍有下一步"
    # AI mock 提案：依据原话自动进备注；更新已有备注不覆盖、新原文追加
    server.apply_proposals([{"action": "create", "事项ID": "9004", "主体": "中卫",
        "事项": "备注原文示例", "分类": "临时工作", "当前节点": "已识别",
        "依据原话": "对接方 10:00「原文摘录示例」", "备注": ""}], None)
    server.apply_proposals([{"action": "update", "事项ID": "9004", "主体": "中卫",
        "事项": "备注原文示例", "分类": "临时工作", "当前节点": "已推进",
        "依据原话": "对接方 11:00「第二段原文」", "备注": ""}], None)
    with server.db() as c:
        row = c.execute("SELECT note,evidence FROM items WHERE item_id='9004'").fetchone()
    assert "原文摘录示例" in row["note"] and "第二段原文" in row["note"], dict(row)
    assert row["evidence"] == "对接方 11:00「第二段原文」", dict(row)
    # 导出仍原 16 列
    out = tmp / "export16.xlsx"; server.export_excel(out)
    import openpyxl
    ws = openpyxl.load_workbook(out)["事项台账"]
    header = [c.value for c in ws[1]]
    assert len(header) == 16 and header == server.COLUMNS, header
    return "列序分类在事项前/无下一步/备注末列/AI原文进备注追加不覆盖/导出16列"


def t_stats_calendar():
    html = (BASE / "index.html").read_text(encoding="utf-8")
    for must in ('id="statsPanel"', 'id="calPanel"', "renderStats", "renderCalendar",
                 "calMove(-1)", "calMove(1)", "回到本月", "完成率", "按分类统计",
                 "本月新增", "本月完成", "selectedDate", "calPick"):
        assert must in html, f"统计/日历缺 {must}"
    assert 'id="summary"' not in html, "旧汇总卡未移除"
    # 定版：只留按分类大图，去掉按主体/停滞分档柱状图
    assert "按主体\"," not in html.split("renderStats")[1].split("function calMove")[0]
    assert "停滞分档" not in html and 'dist big' not in html  # big 由 distHtml cls 拼
    assert '"big")' in html and ".dist.big .drow" in html
    # 响应式断点
    # 两卡一排等高：统计/月历同为 .dash 直接子项，快递收进顶部浮层
    assert "minmax(0,var(--dw1,1.9fr)) 10px minmax(0,var(--dw2,1fr))" in html and "--dw3" not in html
    assert "align-items:stretch" in html and 'class="sidecol"' not in html
    assert html.index('id="statsPanel"') < html.index('id="calPanel"') < html.index('id="expressModal"')
    # 中屏两卡并排，窄屏堆叠，KPI 换行
    assert "@media(max-width:1180px){.dash{grid-template-columns:minmax(0,1.25fr) minmax(0,1fr);gap:14px;height:auto}.splitter,.hsplitter{display:none}}" in html
    assert "@media(max-width:760px){.dash{grid-template-columns:1fr}" in html
    assert "repeat(auto-fit,minmax(104px,1fr))" in html  # KPI 窄屏换行
    assert ".tablewrap{" in html and "overflow:auto" in html  # 表格横滚
    # 日历翻月跨年逻辑（与前端同算法校验）
    def move(y, m, n):
        total = y * 12 + m + n
        return total // 12, total % 12
    assert move(2026, 11, 1) == (2027, 0) and move(2026, 0, -1) == (2025, 11)
    return "统计只留分类大图/两卡一排等高/中窄屏响应式/日历翻月/点日期筛选"


def t_transfers_handover():
    admin = {"id": 1, "name": "管理员甲", "role": "admin", "subjects": []}
    emp = {"id": 2, "name": "员工乙", "role": "employee", "subjects": []}
    with server.db() as c:
        if not c.execute("SELECT id FROM users WHERE name='员工丙'").fetchone():
            server.create_user(c, "员工丙", "emp3-pass", "employee", [])
        def add_item(iid, owner, ended=""):
            cur = c.execute(
                "INSERT INTO items(sort_order,item_id,subject,title,category,node,"
                "owner,confidence,force_end) VALUES(999,?,?,?,?,?,?,?,?)",
                (iid, "中卫", f"转移示例{iid}", "临时工作", "进行中", owner,
                 "已确认", ended))
            return cur.lastrowid
        a = add_item("9101", "员工乙"); b = add_item("9102", "员工乙")
        d = add_item("9103", "员工乙", "结束"); e = add_item("9104", "管理员甲")
    # 员工只能转自己的
    try:
        server.create_transfers(emp, [e], "员工丙", "越权")
        raise AssertionError("员工转移他人事项未被拦")
    except PermissionError:
        pass
    # 申请→待审批期间归属不变→审批通过变更+历史+通知
    r = server.create_transfers(emp, [a], "员工丙", "工作交接")
    assert r["status"] == "pending" and len(r["created"]) == 1, r
    with server.db() as c:
        assert c.execute("SELECT owner FROM items WHERE id=?", (a,)).fetchone()[0] == "员工乙"
    server.decide_transfer(admin, r["created"][0], True, "同意")
    with server.db() as c:
        assert c.execute("SELECT owner FROM items WHERE id=?", (a,)).fetchone()[0] == "员工丙"
        hist = [x["node_change"] + x["evidence"] for x in c.execute(
            "SELECT * FROM history WHERE item_id='9101'")]
        assert any("事项转移：员工乙 → 员工丙" in h and "处理人 管理员甲" in h
                   for h in hist), hist
    assert server.list_notifications(
        {"name": "员工丙"})["unread"] >= 1
    # 驳回 + 撤回
    r2 = server.create_transfers(emp, [b], "员工丙", "再转")
    server.decide_transfer(admin, r2["created"][0], False, "先自己跟")
    with server.db() as c:
        assert c.execute("SELECT owner FROM items WHERE id=?", (b,)).fetchone()[0] == "员工乙"
    r3 = server.create_transfers(emp, [b], "管理员甲", "批量撤回测试")
    server.withdraw_transfer(emp, r3["created"][0])
    # 批量申请 + 管理员直接转移
    r4 = server.create_transfers(emp, [b, d], "员工丙", "批量")
    assert len(r4["created"]) == 2, r4
    for tid in r4["created"]:
        server.decide_transfer(admin, tid, True, "")
    r5 = server.create_transfers(admin, [e], "员工丙", "管理员直转")
    assert r5["direct"] and r5["status"] == "approved", r5
    # 离职交接：员工丙在办转回管理员，已完成不转（active 范围），账号停用，清单生成
    h = server.handover(admin, "员工丙", "管理员甲", "active")
    assert h["count"] >= 3 and h["deactivated"], h
    assert all(not it["ended"] for it in h["items"]), h["items"]
    with server.db() as c:
        u = c.execute("SELECT active FROM users WHERE name='员工丙'").fetchone()
        assert u["active"] == 0
        assert c.execute("SELECT owner FROM items WHERE id=?", (d,)).fetchone()[0] == "员工丙"
        hist = [x["node_change"] for x in c.execute(
            "SELECT * FROM history WHERE item_id='9102'")]
        assert any("事项转移" in x for x in hist), hist
    got = server.get_handover(admin, h["id"])
    assert got["count"] == h["count"] and len(got["items"]) == h["count"]
    # 权限隔离：员工看不到与自己无关的转移记录
    emp_rows = server.list_transfers(emp)
    assert emp_rows and all("员工乙" in (t["applicant"], t["from_owner"], t["to_owner"])
                            for t in emp_rows)
    return "申请审批通过/驳回/撤回/批量/管理员直转/离职交接停用+清单/历史留痕/权限隔离"


def t_employee_stats_role_ui():
    from datetime import date, timedelta
    today = date.today()
    d = lambda n: (today - timedelta(days=n)).isoformat()
    with server.db() as c:
        for name in ("统计甲", "统计乙"):
            if not c.execute("SELECT id FROM users WHERE name=?", (name,)).fetchone():
                server.create_user(c, name, "stat-pass", "employee", [])
        def add(iid, owner, shot, upd, ended="", conf="已确认"):
            c.execute("INSERT INTO items(sort_order,item_id,subject,title,category,node,"
                      "shot_time,force_end,owner,confidence,last_update)"
                      " VALUES(999,?,?,?,?,?,?,?,?,?,?)",
                      (iid, "中卫", f"统计示例{iid}", "临时工作", "进行中",
                       shot, ended, owner, conf, upd))
        add("9201", "统计甲", d(0), d(0))
        add("9202", "统计甲", d(10), d(10), conf="待确认")
        add("9203", "统计甲", d(20), d(0), ended="结束")
        add("9204", "统计乙", d(0), d(0))
        add("9205", "统计乙", d(0), d(0))
        add("9206", "", d(0), d(0))
        def hist(time, change, operator):
            c.execute("INSERT INTO history(time,item_id,node_change,evidence,operator,"
                      "source_group) VALUES(?,?,?,?,?,?)",
                      (time, "9201", change, "", operator, ""))
        hist(d(0), "节点推进一", "统计甲"); hist(d(0), "节点推进二", "统计甲")
        hist(d(8), "上周推进", "统计甲"); hist(d(0), "新建：进行中", "统计甲")
        hist(d(0), "事项转移：统计乙 → 统计甲", "管理员甲")
        hist(d(0), "无操作人记录", "")
    wk = server.employee_stats("week", 0)
    assert len(wk["periods"]) == 8, wk["periods"]
    by = {e["name"]: e for e in wk["employees"]}
    a, b = by["统计甲"], by["统计乙"]
    assert a["created"] == 1 and a["completed"] == 1 and a["updates"] == 2, a
    assert a["transfer_in"] == 1 and b["transfer_out"] == 1, (a, b)
    assert a["active"] == 2 and a["stale"] == 1 and a["pending"] == 1, a
    assert a["series"][-2]["created"] >= 1, a["series"]  # 10天前在近两周内
    assert by["未记录"]["updates"] >= 1, by.get("未记录")
    mo = server.employee_stats("month", 0)
    assert len(mo["periods"]) == 6
    assert server.employee_stats("week", -1)["current_label"] != wk["current_label"]
    # API 权限：管理员 200、员工 403、CSV 可导出
    from http.server import ThreadingHTTPServer
    srv = ThreadingHTTPServer(("127.0.0.1", 0), server.Handler)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    base = f"http://127.0.0.1:{srv.server_address[1]}"
    def login(name, pw):
        r = urllib.request.Request(base + "/api/auth/login", method="POST",
            data=json.dumps({"name": name, "password": pw}).encode(),
            headers={"Content-Type": "application/json"})
        with urllib.request.urlopen(r, timeout=10) as resp:
            return resp.headers.get("Set-Cookie", "").split(";")[0]
    def get(path, cookie):
        r = urllib.request.Request(base + path, headers={"Cookie": cookie})
        try:
            with urllib.request.urlopen(r, timeout=10) as resp:
                return resp.status, resp.read().decode()
        except urllib.error.HTTPError as e:
            return e.code, e.read().decode()
    try:
        ac = login("管理员甲", "admin-pass"); ec = login("员工乙", "emp-pass")
        code, body = get("/api/employee-stats?period=week", ac)
        assert code == 200 and "统计甲" in body, (code, body[:200])
        code, _ = get("/api/employee-stats?period=week", ec)
        assert code == 403, code
        code, body = get("/api/employee-stats/export?period=month", ac)
        assert code == 200 and "员工,周期,新建" in body, (code, body[:200])
        code, _ = get("/api/employee-stats/export", ec)
        assert code == 403, code
    finally:
        srv.shutdown()
    # 前台角色区分：员工渲染 DOM（去掉 data-admin-only 节点）无管理员入口/文案
    from html.parser import HTMLParser
    html = (BASE / "index.html").read_text(encoding="utf-8")
    for must in ('id="empStatsBtn" data-admin-only', "员工统计", "empBarChart",
                 "empLineChart", "empDrill", "导出 CSV", "applyRoleUI",
                 "我的转移", "处理中", "已通过", "未通过"):
        assert must in html, f"员工统计/角色区分缺 {must}"
    VOID = {"input", "br", "img", "hr", "meta", "link", "col"}
    class Strip(HTMLParser):
        def __init__(self):
            super().__init__(); self.stack = []; self.text = []
        def handle_starttag(self, tag, attrs):
            if tag in VOID:
                return
            skip = bool(self.stack and self.stack[-1]) or tag in ("script", "style") \
                or "data-admin-only" in dict(attrs)
            self.stack.append(skip)
        def handle_endtag(self, tag):
            if tag not in VOID and self.stack:
                self.stack.pop()
        def handle_data(self, data):
            if not (self.stack and self.stack[-1]):
                self.text.append(data)
    st = Strip(); st.feed(html); visible = "".join(st.text)
    for banned in ("管理员", "审批", "员工统计", "账号与主体", "离职交接",
                   "AI 设置", "导入 Excel", "检查更新", "备份恢复", "开通账号"):
        assert banned not in visible, f"员工前台仍有管理员痕迹：{banned}"
    return "周/月统计数字/转移/未记录/API403/CSV/员工DOM无管理员痕迹"



def t_config_fixed_migration():
    old_cfg, old_legacy = server.CONFIG_PATH, server.LEGACY_CONFIG_PATH
    try:
        fixed = tmp / "home" / ".progress-ledger" / "config.json"
        legacy = tmp / "old-tool" / "config.json"
        legacy.parent.mkdir(parents=True, exist_ok=True)
        legacy.write_text(json.dumps({"api_key": "sk-testlegacy1234",
                                      "model": "deepseek-flash"}), encoding="utf-8")
        server.CONFIG_PATH, server.LEGACY_CONFIG_PATH = fixed, legacy
        cfg = server.load_config()  # 首次自动迁移旧 key 到固定位置
        assert cfg["api_key"] == "sk-testlegacy1234", cfg
        assert fixed.exists() and "sk-testlegacy1234" in fixed.read_text(encoding="utf-8")
        pub = server.ai_config_public()
        assert pub["configured"] and pub["key_tail"] == "1234" and pub["config_path"] == str(fixed)
        # 模拟覆盖解压新版到新目录：旧目录 config 没了，固定位置 key 仍在
        legacy.unlink()
        server.LEGACY_CONFIG_PATH = tmp / "new-tool" / "config.json"
        assert server.load_config()["api_key"] == "sk-testlegacy1234"
        server.save_config(api_key="sk-testnewkey5678")
        assert server.load_config()["api_key"] == "sk-testnewkey5678"
        return "旧key自动迁移/覆盖新目录不丢/已配置状态+路径"
    finally:
        server.CONFIG_PATH, server.LEGACY_CONFIG_PATH = old_cfg, old_legacy


def t_first_use_guide():
    import openpyxl
    out = tmp / "template.xlsx"
    r = server.template_excel(out)
    assert "事项台账" in r["sheets"] and "填写说明" in r["sheets"] and "字典" in r["sheets"], r
    wb = openpyxl.load_workbook(out)
    ws = wb["事项台账"]
    header = [c.value for c in ws[1]]
    assert header == server.COLUMNS, header
    assert ws.freeze_panes == "A2" and ws.auto_filter.ref
    dvs = {(dv.type, str(dv.formula1)) for dv in ws.data_validations.dataValidation}
    assert any("劳务支付" in f for _, f in dvs), dvs
    assert any("待确认" in f for _, f in dvs), dvs
    assert any("结束" in f for _, f in dvs), dvs
    assert "示例行" in str(ws.cell(row=2, column=16).value)
    assert str(ws.cell(row=4, column=9).value).startswith("=IF(H4"), ws.cell(row=4, column=9).value
    guide = {row[0]: row[1] for row in wb["填写说明"].iter_rows(min_row=2, values_only=True) if row[0]}
    for col in server.COLUMNS:
        assert col in guide, f"填写说明缺 {col}"
    assert "只填项目编号" in guide["事项ID"] and "付款回单" in guide["强制结束"]
    assert "识别原文" in guide["备注"]
    # 模板删示例行后可被导入逻辑读（表头兼容）
    html = (BASE / "index.html").read_text(encoding="utf-8")
    for must in ("首次使用指南", 'id="guideModal"', "路线 A", "路线 B", "每批不超过 10 张",
                 "下载 Excel 模板", "/api/template-excel", "guideToInbox", "guideImport",
                 'data-guide="account"', 'data-guide="export"', "saveGuideCheck",
                 "付款回单不算完成", "银行账号、税号、身份证号不要入表",
                 "手动兜底", "inboxProposalText", "copyTask"):
        assert must in html, f"指南缺 {must}"
    assert "导入 Marvis 提案" not in html and "proposalModal" not in html, "顶部重复入口未去掉"
    return "模板表头/下拉/示例/说明/公式+指南双路线/清单/按钮+顶部无重复入口/数据引入兜底保留"



def t_update_script_permissions():
    import io as _io, stat, zipfile as _zip
    work = tmp / "upd-tool"
    work.mkdir(parents=True, exist_ok=True)
    # 旧版目录：脚本本来可执行
    for name in ("启动台账.command", "更新并重启.command", "start.sh", "update.sh"):
        f = work / name
        f.write_text("#!/bin/sh\necho old\n", encoding="utf-8")
        os.chmod(f, 0o755)
    (work / "server.py").write_text('VERSION = "1.0.0"\n', encoding="utf-8")
    (work / "index.html").write_text("old", encoding="utf-8")

    def make_pkg(server_src):
        buf = _io.BytesIO()
        with _zip.ZipFile(buf, "w") as zf:
            for name, content in (("server.py", server_src),
                                  ("index.html", "new"),
                                  ("启动台账.command", "#!/bin/sh\necho new\n"),
                                  ("更新并重启.command", "#!/bin/sh\necho new\n"),
                                  ("start.sh", "#!/bin/sh\necho new\n"),
                                  ("update.sh", "#!/bin/sh\necho new\n"),
                                  ("start.bat", "@echo new\r\n")):
                info = _zip.ZipInfo(name)
                info.external_attr = 0o644 << 16  # 更新包脚本无执行位
                zf.writestr(info, content)
        return buf.getvalue()

    good_src = (BASE / "server.py").read_text(encoding="utf-8").replace(
        f'VERSION = "{server.VERSION}"', 'VERSION = "9.9.9"', 1)
    saved = (server.BASE, server.BACKUP_DIR, server.check_update,
             server.fetch_bytes, server.backup_db)
    try:
        server.BASE = work
        server.BACKUP_DIR = tmp / "upd-backups"
        server.backup_db = lambda *a, **k: None
        server.check_update = lambda: {"has_update": True, "latest": "9.9.9",
                                       "zip_url": "https://example.invalid/x.zip",
                                       "notes": "test"}
        server.fetch_bytes = lambda url, timeout=60: make_pkg(good_src)
        r = server.apply_update()
        assert r["updated"] and r["to"] == "9.9.9", r
        for name in ("启动台账.command", "更新并重启.command", "start.sh", "update.sh", "start.bat"):
            mode = (work / name).stat().st_mode
            assert mode & 0o111 == 0o111, f"更新后 {name} 无执行位 {oct(mode)}"
            assert os.access(work / name, os.X_OK), name
        assert "echo new" in (work / "启动台账.command").read_text(encoding="utf-8")
        # 回滚：坏语法更新包 -> 回滚旧版且脚本仍可执行
        server.fetch_bytes = lambda url, timeout=60: make_pkg(
            'VERSION = "9.9.10"\ndef broken(:\n')
        try:
            server.apply_update()
            raise AssertionError("坏包应触发回滚报错")
        except ValueError as e:
            assert "回滚" in str(e), e
        for name in ("启动台账.command", "start.sh"):
            assert os.access(work / name, os.X_OK), f"回滚后 {name} 不可执行"
        # 启动自修复：手动去掉执行位后 fix 应恢复
        os.chmod(work / "启动台账.command", 0o644)
        fixed, failed = server.fix_script_permissions(work)
        assert "启动台账.command" in fixed and not failed, (fixed, failed)
        assert os.access(work / "启动台账.command", os.X_OK)
        return "无执行位更新包覆盖后脚本可执行/坏包回滚仍可执行/启动自修复"
    finally:
        (server.BASE, server.BACKUP_DIR, server.check_update,
         server.fetch_bytes, server.backup_db) = saved



def t_data_migration_app():
    legacy = tmp / "old-web-ledger"
    (legacy / "inbox" / "done").mkdir(parents=True, exist_ok=True)
    (legacy / "backups" / "auto").mkdir(parents=True, exist_ok=True)
    (legacy / "ledger.db").write_bytes(b"OLD-DB")
    (legacy / "config.json").write_text('{"api_key":"sk-test-migrate"}', encoding="utf-8")
    (legacy / "inbox" / "a.png").write_bytes(b"PNG")
    (legacy / "backups" / "auto" / "ledger-1.db").write_bytes(b"BK")
    data = tmp / "fixed-data"
    mig = server.migrate_legacy_data(base=legacy, data_dir=data,
                                     db_path=data / "ledger.db",
                                     inbox_dir=data / "inbox",
                                     backup_dir=data / "backups")
    assert "ledger.db" in mig and "config.json" in mig, mig
    assert (data / "ledger.db").read_bytes() == b"OLD-DB"
    assert (data / "inbox" / "a.png").exists()
    assert (data / "backups" / "auto" / "ledger-1.db").exists()
    # 已有新数据不被旧数据覆盖
    (data / "ledger.db").write_bytes(b"NEW-DB")
    mig2 = server.migrate_legacy_data(base=legacy, data_dir=data,
                                      db_path=data / "ledger.db",
                                      inbox_dir=data / "inbox",
                                      backup_dir=data / "backups")
    assert (data / "ledger.db").read_bytes() == b"NEW-DB", mig2
    # app 打包结构
    import make_app
    app, zp = make_app.build(tmp / "dist")
    launcher_bin = app / "Contents" / "MacOS" / "ProgressLedger"
    assert launcher_bin.exists() and os.access(launcher_bin, os.X_OK)
    assert launcher_bin.read_bytes()[:4] == bytes.fromhex("cafebabe"), "启动器须为 universal Mach-O（可签名）"
    assert (app / "Contents" / "Resources" / "launcher.sh").exists()
    import plistlib as _pl
    _plist = _pl.loads((app / "Contents" / "Info.plist").read_bytes())
    assert _plist["CFBundleExecutable"] == "ProgressLedger"
    assert _plist["CFBundleShortVersionString"] == server.VERSION
    assert (app / "Contents" / "Resources" / "app" / "server.py").exists()
    assert (app / "Contents" / "Resources" / "app" / "vendor").is_dir()
    assert (app / "Contents" / "Info.plist").exists()
    assert (app / "Contents" / "Resources" / "AppIcon.icns").exists()
    names = [str(f.relative_to(app)) for f in app.rglob("*") if f.is_file()]
    assert not any(n.endswith(("ledger.db", "config.json")) for n in names), names
    import zipfile as _z
    with _z.ZipFile(zp) as zf:
        zn = zf.namelist()
        assert any(n.endswith("进度台.app/Contents/MacOS/ProgressLedger") for n in zn), zn[:5]
        assert "使用说明.txt" in zn
        assert zp.name == "progress-mac.zip", zp.name
        info = [i for i in zf.infolist() if i.filename.endswith("MacOS/ProgressLedger")][0]
        assert (info.external_attr >> 16) & 0o111 == 0o111, oct(info.external_attr >> 16)
    return "旧数据迁移/不覆盖新数据/app结构/启动器可执行/zip无数据key"


def t_windows_compat():
    import zipfile as _z
    # bat：纯 ASCII + CRLF（cmd OEM 代码页解析，UTF-8 中文会乱码/乱行）
    for name in ("start.bat", "update.bat"):
        data = (BASE / name).read_bytes()
        assert all(b < 128 for b in data), f"{name} 含非 ASCII"
        assert b"\r\n" in data and data.replace(b"\r\n", b"").find(b"\n") == -1, \
            f"{name} 不是纯 CRLF"
    start = (BASE / "start.bat").read_text(encoding="ascii")
    for must in ("py -3", "WindowsApps", "127.0.0.1:8765/api/version",
                 'start "" "http://127.0.0.1:8765/"', "python.org",
                 "Add python.exe to PATH", 'cd /d "%~dp0"'):
        assert must in start, f"start.bat 缺 {must}"
    assert "taskkill" not in start, "start.bat 不应杀已有服务（重复启动只开页面）"
    upd = (BASE / "update.bat").read_text(encoding="ascii")
    assert ".progress-ledger" in upd and "robocopy" in upd
    # 更新覆盖换行修复：bat→CRLF，command/sh→LF
    assert server.normalize_script_newlines("start.bat", b"a\nb\r\nc") == b"a\r\nb\r\nc"
    assert server.normalize_script_newlines("x.command", b"a\r\nb") == b"a\nb"
    assert server.normalize_script_newlines("server.py", b"a\nb") == b"a\nb"
    # Windows 自重启走 Popen+退出，不用 execv；旧目录候选含 OneDrive/进度台
    src = (BASE / "server.py").read_text(encoding="utf-8")
    assert "CREATE_NEW_PROCESS_GROUP" in src and "IS_WINDOWS" in src
    cands = [str(c) for c in server._legacy_candidates()]
    assert any("OneDrive" in c for c in cands) and any(c.endswith("进度台") for c in cands), cands
    # Windows 单包结构：单文件夹、说明 BOM、无数据/key、bat CRLF
    import make_windows
    root, zp = make_windows.build(tmp / "win-dist")
    assert (root / "start.bat").exists() and (root / "server.py").exists()
    assert (root / "vendor" / "openpyxl").is_dir()
    guide = (root / "使用说明.txt").read_bytes()
    assert guide.startswith(b"\xef\xbb\xbf") and "桌面快捷方式".encode() in guide
    with _z.ZipFile(zp) as zf:
        zn = zf.namelist()
        assert zn and all(n.startswith("进度台/") for n in zn), zn[:5]
        assert not any(n.endswith(("ledger.db", "config.json")) or "__pycache__" in n
                       for n in zn), zn
        bat = zf.read("进度台/start.bat")
        assert b"\r\n" in bat and all(b < 128 for b in bat)
    return "bat ASCII/CRLF/Python探测/商店假python/重复启动/换行修复/Win自重启/OneDrive迁移/单包无数据"


def t_toolbar_express():
    html = (BASE / "index.html").read_text(encoding="utf-8")
    # 顶栏静态置顶、不悬浮遮挡
    assert ".toolbar{position:static" in html, "顶栏应为静态栏"
    assert ".toolbar{position:sticky" not in html and "backdrop-filter:blur(22px)" not in html.split(".toolbar{")[1].split("}")[0]
    assert "快递查询" in html and 'id="expressPanel"' in html and 'id="expressModal"' in html and "openExpress" in html
    assert html.index('id="calPanel"') < html.index('id="expressModal"')  # 两卡一排，快递浮层在 main 外
    assert "手机尾号" in html and "展开全部轨迹" in html and "focusExpress" not in html
    # 顶栏一排：nowrap + 更多/用户菜单收纳次要功能
    assert "flex-wrap:nowrap" in html.split(".toolbar{")[1].split("}")[0]
    for must in ('id="moreMenu"', 'id="userMenu"', "toggleMenu", "closeMenus",
                 'id="moreBtn"', 'id="userChipBtn"'):
        assert must in html, f"顶栏菜单缺 {must}"
    tb = html.split('<div class="toolbar">')[1].split("<main>")[0]
    assert "快递查询" in tb  # 顶栏快递入口开浮层
    assert tb.index("新建事项") < tb.index("数据引入") < tb.index("快递查询") < tb.index("通知") < tb.index("更多")
    assert tb.index('id="moreMenu"') < tb.index("首次使用指南") < tb.index("检查更新")
    # 两卡拖拽调宽：分隔条/按账号保存/双击恢复/窄屏禁用/最小宽
    assert html.count('class="splitter"') == 1 and "initDashDrag" in html
    assert "ledger-dash2-widths-" in html and "DATA.user.name" in html
    assert "dblclick" in html and "DASH_MIN" in html and "window.innerWidth<=1180" in html
    assert "restoreDashWidths();initDashDrag();restoreDashHeight();initDashHeightDrag();" in html
    # 两卡整体高度拖拽：底部横条/按账号保存/双击恢复/最小最大高/低高自适应不溢出
    assert 'id="dashHSplit"' in html and "initDashHeightDrag" in html and "ledger-dash-height-" in html
    assert "DASH_H_MIN=460" in html and "DASH_H_MAX=920" in html and "cursor:row-resize" in html
    assert ".dash.dash-low" in html and ".dash.dash-tall" in html and "#exResult{overflow-y:auto" in html
    assert "height:var(--dashH,auto)" in html
    assert "container-type:inline-size" in html and "@container (max-width:420px)" in html
    assert "@container (max-width:330px)" in html  # 拖窄时 KPI/月历/快递卡内自适应
    assert "phone_tail" in html and "exHistory" in html  # 历史只存后四位
    # 骑缝章入口：顶栏按钮/浮层/本地库 vendor/九宫格/拖拽/导出
    assert "openQfz" in html and 'id="qfzModal"' in html and "骑缝章" in tb
    for must in ("qfzPlacement","qfzSliceCanvas","qfzExport","qfzParsePages","vendor-js/pdf-lib.min.js","vendor-js/pdf.min.js","本地处理"):
        assert must in html, f"骑缝章缺 {must}"
    # 骑缝+单页叠加 / 拖动定位 / 顶栏统一
    for must in ("qfzAddExtra","qfzExtras","叠加完整章","qfzSnapDrag","qfzShowGuides",
                 "qfzHandle","已吸附页边","单页完整章",".toolbar button{white-space:nowrap;height:36px"):
        assert must in html, f"骑缝叠加/拖动/顶栏缺 {must}"
    for lib in ("pdf-lib.min.js","pdf.min.js","pdf.worker.min.js"):
        assert (BASE/"vendor-js"/lib).exists() and (BASE/"vendor-js"/lib).stat().st_size>100000
    # 无 key 兜底
    server.save_config(clear_kuaidi=True)
    r = server.query_express("SF1234567890", "13800001234")
    assert r["configured"] is False and r["com"] == "shunfeng", r
    assert "kuaidi100.com/chaxun" in r["fallback_url"] and "SF1234567890" in r["fallback_url"]
    assert r["phone_tail"] == "1234"
    # mock 官方返回解析/状态映射
    mock = {"status": "200", "state": "5", "ischeck": "0", "com": "shunfeng",
            "nu": "SF1234567890", "message": "ok",
            "data": [{"ftime": "2027-01-01 18:00:00", "context": "快件派送中", "status": "派件"},
                     {"ftime": "2027-01-01 08:00:00", "context": "快件到达网点", "status": "在途"}]}
    pr = server.parse_kuaidi_response(mock, "SF1234567890", "shunfeng")
    assert pr["status_text"] == "派送中" and pr["company"] == "顺丰速运", pr
    assert pr["latest"]["context"] == "快件派送中" and len(pr["tracks"]) == 2
    signed = server.parse_kuaidi_response({**mock, "state": "3"}, "SF1", "shunfeng")
    assert signed["status_text"] == "已签收"
    # 配置后 mock HTTP：验签名与 phone 后四位
    server.save_config(kuaidi_customer="CUSTTEST01", kuaidi_key="KEYTEST01")
    assert server.kuaidi_config_public()["configured"] is True
    assert "KEYTEST01" not in json.dumps(server.kuaidi_config_public())
    seen = {}
    orig = server._kuaidi_http
    def fake(url, form=None, timeout=20):
        seen["url"], seen["form"] = url, form
        return mock
    server._kuaidi_http = fake
    try:
        r2 = server.query_express("SF1234567890", "13800001234")
    finally:
        server._kuaidi_http = orig
    assert r2["status_text"] == "派送中" and r2["phone_tail"] == "1234"
    param = json.loads(seen["form"]["param"])
    assert param == {"com": "shunfeng", "num": "SF1234567890", "phone": "1234"}, param
    import hashlib as _h
    expect = _h.md5((seen["form"]["param"] + "KEYTEST01" + "CUSTTEST01").encode()).hexdigest().upper()
    assert seen["form"]["sign"] == expect and seen["form"]["customer"] == "CUSTTEST01"
    # 顺丰无手机号报错
    try:
        server.query_express("SF1234567890", "")
        raise AssertionError("顺丰无手机号应报错")
    except ValueError as e:
        assert "手机号" in str(e)
    # 官方失败形态 {result:false, returnCode, message}（无 status）必须报错不误报成功
    for code, msg, frag in [("400", "授权信息错误", "customer/key"),
                            ("408", "验证码错误", "后四位"),
                            ("500", "暂无结果", "暂无物流信息"),
                            ("503", "验证签名失败", "签名"),
                            ("601", "key过期", "额度")]:
        server._kuaidi_http = lambda u, form=None, timeout=20, c=code, m=msg: {
            "result": False, "returnCode": c, "message": m}
        try:
            server.query_express("SF1234567890", "1234")
            raise AssertionError(f"returnCode {code} 应报错")
        except ValueError as e:
            assert frag in str(e), (code, e)
        finally:
            server._kuaidi_http = orig
    # 状态码映射按官方文档（10待清关/12已清关/4已退回/14拒签/304柜签收）
    for state, text in [("4", "已退回"), ("10", "待清关"), ("12", "已清关"),
                        ("14", "拒签"), ("304", "柜/驿站签收"), ("501", "已投柜/驿站")]:
        assert server.parse_kuaidi_response(
            {"status": "200", "state": state, "com": "yuantong", "data": []},
            "YT1", "yuantong")["status_text"] == text, state
    server.save_config(clear_kuaidi=True)
    return "顶栏静态/快递卡月历下方/无key兜底/mock轨迹状态/签名+后四位/历史只存尾号"



def t_translocation_fixed_app():
    """模拟 AppTranslocation 只读 app：启动复制程序到固定目录运行，更新只写固定目录。"""
    import shutil as _sh, subprocess as _sp, time as _time, zipfile as _zip
    bundle = (tmp / "AppTranslocation" / "XYZ" / "d" / "进度台.app"
              / "Contents" / "Resources" / "app")
    bundle.mkdir(parents=True)
    for name in ("server.py", "index.html", "version.json", "start.sh"):
        _sh.copy2(BASE / name, bundle / name)
    _sh.copytree(BASE / "vendor", bundle / "vendor",
                 ignore=_sh.ignore_patterns("__pycache__"))
    data = tmp / "trans-data"
    env = dict(os.environ, LEDGER_BUNDLE="1", LEDGER_DATA_DIR=str(data),
               LEDGER_DB=str(data / "ledger.db"), LEDGER_CONFIG=str(data / "config.json"),
               LEDGER_BACKUP_DIR=str(data / "backups"), LEDGER_INBOX_DIR=str(data / "inbox"),
               PYTHONDONTWRITEBYTECODE="1")
    env.pop("LEDGER_FIXED_APP", None); env.pop("LEDGER_APP_HOME", None)
    env.pop("LEDGER_BUNDLE_ORIGIN", None)
    # app 包全只读（转位形态）
    for f in sorted(bundle.rglob("*"), reverse=True):
        os.chmod(f, 0o555 if f.is_dir() else 0o444)
    os.chmod(bundle, 0o555)
    port = 18765
    proc = _sp.Popen([sys.executable, str(bundle / "server.py"), "--port", str(port),
                      "--no-browser"], env=env, stdout=_sp.PIPE, stderr=_sp.STDOUT,
                     text=True)
    try:
        ver = None
        for _ in range(60):
            try:
                with urllib.request.urlopen(f"http://127.0.0.1:{port}/api/version",
                                            timeout=2) as r:
                    ver = json.loads(r.read()); break
            except Exception:
                _time.sleep(0.5)
        assert ver and ver["version"] == server.VERSION, ver
        assert ver["translocated"] is True and ver["fixed_app"] is True, ver
        fixed = data / "app"
        assert (fixed / "server.py").exists() and (fixed / "vendor").is_dir()
        assert os.access(fixed / "server.py", os.W_OK)
    finally:
        proc.terminate()
        try:
            proc.wait(timeout=5)
        except Exception:
            proc.kill()
    # 更新只写固定目录：bundle 只读也不报错，bundle 内 version.json 不变
    def make_pkg():
        buf = io.BytesIO()
        src = (BASE / "server.py").read_text(encoding="utf-8").replace(
            f'VERSION = "{server.VERSION}"', 'VERSION = "9.9.9"', 1)
        with _zip.ZipFile(buf, "w") as zf:
            zf.writestr("server.py", src); zf.writestr("index.html", "new")
            zf.writestr("version.json", '{"version":"9.9.9"}')
        return buf.getvalue()
    saved = (server.BASE, server.APP_HOME, server.BACKUP_DIR, server.check_update,
             server.fetch_bytes, server.backup_db)
    try:
        server.BASE = bundle; server.APP_HOME = data / "app"
        server.BACKUP_DIR = tmp / "trans-backups"
        server.backup_db = lambda *a, **k: None
        server.check_update = lambda: {"has_update": True, "latest": "9.9.9",
                                       "zip_url": "https://example.invalid/x.zip",
                                       "notes": "t"}
        server.fetch_bytes = lambda url, timeout=60: make_pkg()
        assert server.update_target() == data / "app"
        r = server.apply_update()
        assert r["updated"] and r["to"] == "9.9.9", r
        assert '"9.9.9"' in (data / "app" / "version.json").read_text()
        assert server.VERSION in (bundle / "version.json").read_text(), "不应写 app 包"
        # 固定目录更新后，旧 app 再启动不降级覆盖
        assert server.sync_program_to_fixed(src=bundle, dst=data / "app") is False
        assert '"9.9.9"' in (data / "app" / "version.json").read_text()
    finally:
        (server.BASE, server.APP_HOME, server.BACKUP_DIR, server.check_update,
         server.fetch_bytes, server.backup_db) = saved
        for f in sorted(bundle.rglob("*")):
            try: os.chmod(f, 0o755 if f.is_dir() else 0o644)
            except OSError: pass
    return "只读转位启动→固定目录运行/更新只写固定目录/旧app不降级"


def t_reminders():
    from datetime import datetime, timedelta
    server.init_db()
    admin = {"name": "提醒管理员", "role": "admin", "subjects": []}
    emp = {"name": "提醒员工", "role": "employee", "subjects": []}
    emp2 = {"name": "提醒员工二", "role": "employee", "subjects": []}
    with server.db() as c:
        for nm, role in (("提醒管理员", "admin"), ("提醒员工", "employee"),
                         ("提醒员工二", "employee")):
            if not c.execute("SELECT id FROM users WHERE name=?", (nm,)).fetchone():
                server.create_user(c, nm, "pass-1234", role, [])
        cur = c.execute(
            "INSERT INTO items(sort_order,item_id,subject,title,category,node,"
            "waiting,owner,confidence,last_update) VALUES(?,?,?,?,?,?,?,?,?,?)",
            (99901, "T001", "中卫", "提醒测试事项", "协议签署", "等盖章",
             "对方", "提醒员工", "已确认", "2027-01-01 09:00"))
        iid = cur.lastrowid
        cur = c.execute(
            "INSERT INTO items(sort_order,item_id,subject,title,category,node,"
            "owner,confidence,last_update) VALUES(?,?,?,?,?,?,?,?,?)",
            (99902, "T002", "检验", "他人事项", "开票", "等票",
             "别人", "已确认", "2027-01-01 09:00"))
        other_iid = cur.lastrowid
    past = (datetime.now() - timedelta(hours=1)).strftime("%Y-%m-%d %H:%M")
    future = (datetime.now() + timedelta(days=3)).strftime("%Y-%m-%d") + " 09:30"
    # 手动任务（到期）+ 勾选事项（未来）
    r1 = server.create_reminders(emp, {"title": "手动跟进", "note": "备注一",
                                       "remind_at": past})
    r2 = server.create_reminders(emp, {"item_ids": [iid], "remind_at": future})
    assert r1["ids"] and r2["ids"] and r1["ids"][0] != r2["ids"][0]
    lst = server.list_reminders(emp)
    mine = [x for x in lst["reminders"] if x["user_name"] == "提醒员工"]
    assert lst["due_count"] >= 1 and any(x["due"] for x in mine), lst
    linked = [x for x in mine if x["item_db_id"] == iid][0]
    assert linked["item"]["subject"] == "中卫" and linked["item"]["node"] == "等盖章"
    assert linked["remind_at"] == future and not linked["due"]
    # 勾选不可见事项被拒；空标题无事项被拒；坏时间被拒
    try:
        server.create_reminders(emp, {"item_ids": [other_iid], "remind_at": future})
        raise AssertionError("不可见事项不应能建提醒")
    except PermissionError:
        pass
    for bad in ({"remind_at": future}, {"title": "x", "remind_at": "明天"}):
        try:
            server.create_reminders(emp, bad)
            raise AssertionError(f"应拒绝 {bad}")
        except ValueError:
            pass
    # 权限隔离：员工二看不到、动不了员工的提醒；管理员看全部
    assert not [x for x in server.list_reminders(emp2)["reminders"]
                if x["user_name"] == "提醒员工"]
    assert [x for x in server.list_reminders(admin)["reminders"]
            if x["user_name"] == "提醒员工"]
    try:
        server.complete_reminder(emp2, r1["ids"][0])
        raise AssertionError("他人提醒不应能完成")
    except PermissionError:
        pass
    # 延期：删旧生新（新 id、新时间、旧行不存在）
    new_at = (datetime.now() + timedelta(days=5)).strftime("%Y-%m-%d") + " 14:00"
    sn = server.snooze_reminder(emp, r1["ids"][0], new_at)
    assert sn["id"] != r1["ids"][0] and sn["remind_at"] == new_at
    ids_now = [x["id"] for x in server.list_reminders(emp)["reminders"]]
    assert r1["ids"][0] not in ids_now and sn["id"] in ids_now
    # 编辑
    ed = server.edit_reminder(emp, sn["id"], {"title": "改过的标题",
                                              "remind_at": future})
    assert ed["remind_at"] == future
    # 完成：彻底删除，关联事项不动
    server.complete_reminder(emp, r2["ids"][0])
    assert r2["ids"][0] not in [x["id"] for x in
                                server.list_reminders(emp)["reminders"]]
    with server.db() as c:
        assert c.execute("SELECT id FROM items WHERE id=?", (iid,)).fetchone()
    # HTTP 链路：登录后建/查/延期/完成
    from http.server import ThreadingHTTPServer
    srv = ThreadingHTTPServer(("127.0.0.1", 0), server.Handler)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    base = f"http://127.0.0.1:{srv.server_address[1]}"
    def req(method, path, body=None, cookie=""):
        r = urllib.request.Request(
            base + path, method=method,
            data=json.dumps(body).encode() if body is not None else None,
            headers={"Content-Type": "application/json", "Cookie": cookie})
        try:
            with urllib.request.urlopen(r, timeout=10) as resp:
                return resp.status, json.loads(resp.read() or b"{}"), resp.headers
        except urllib.error.HTTPError as e:
            return e.code, json.loads(e.read() or b"{}"), e.headers
    try:
        code, d, _h = req("GET", "/api/reminders")
        assert code == 401, (code, d)
        code, d, h = req("POST", "/api/auth/login",
                         {"name": "提醒员工", "password": "pass-1234"})
        assert code == 200, (code, d)
        ck = h.get("Set-Cookie", "").split(";")[0]
        code, d, _h = req("POST", "/api/reminders",
                          {"title": "HTTP提醒", "remind_at": past}, cookie=ck)
        assert code == 200 and d["ids"], (code, d)
        rid = d["ids"][0]
        code, d, _h = req("GET", "/api/reminders", cookie=ck)
        assert code == 200 and d["due_count"] >= 1, (code, d)
        code, d, _h = req("POST", "/api/reminders/snooze",
                          {"id": rid, "remind_at": future}, cookie=ck)
        assert code == 200 and d["id"] != rid, (code, d)
        code, d, _h = req("POST", "/api/reminders/complete",
                          {"id": d["id"]}, cookie=ck)
        assert code == 200, (code, d)
    finally:
        srv.shutdown()
    # 前端：通知中心/月历标记/当天面板/延期完成文案，员工界面无管理员痕迹新增
    html = (BASE / "index.html").read_text(encoding="utf-8")
    for must in ("通知中心", "bellbadge", "openDay", "新建提醒", "勾选",
                 "确认延期", "已完成", "remCountsByDate", "loadReminders",
                 "到期未处理"):
        assert must in html, f"前端缺 {must}"
    return "手动/勾选创建、到期计数、延期删旧生新、完成删除、权限隔离、HTTP链路"

def t_materials():
    # mock GitHub API：内存仓库，验证材料库全链路（不联网、不碰真实材料）
    import base64 as b64mod
    from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
    from urllib.parse import unquote
    store = {}   # path -> bytes
    msgs = {}
    class Mock(BaseHTTPRequestHandler):
        def log_message(self, *a):
            pass
        def _json(self, obj, code=200):
            body = json.dumps(obj).encode()
            self.send_response(code)
            self.send_header("Content-Type", "application/json")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers(); self.wfile.write(body)
        def _path(self):
            from urllib.parse import urlparse
            return unquote(urlparse(self.path).path)
        def do_GET(self):
            path = self._path()
            if "/git/trees/" in path:
                return self._json({"tree": [{"path": k, "type": "blob",
                                             "size": len(v), "sha": "s" + k}
                                            for k, v in store.items()]})
            if "/commits" in path:
                from urllib.parse import urlparse, parse_qs
                q = parse_qs(urlparse(self.path).query)
                fp = (q.get("path") or [""])[0]
                return self._json([{"commit": {"message": msgs.get(fp, ""),
                                                "author": {"date": "2027-01-02T08:00:00Z"}}}])
            if "/contents" in path:
                rel = path.split("/contents", 1)[1].strip("/")
                if rel in store:
                    if "raw" in (self.headers.get("Accept") or ""):
                        body = store[rel]
                        self.send_response(200)
                        self.send_header("Content-Length", str(len(body)))
                        self.end_headers(); self.wfile.write(body); return
                    return self._json({"name": rel.rsplit("/", 1)[-1], "path": rel,
                                       "type": "file", "size": len(store[rel]),
                                       "sha": "s" + rel})
                prefix = (rel + "/") if rel else ""
                names = {}
                for k in store:
                    if k.startswith(prefix):
                        rest = k[len(prefix):]
                        first = rest.split("/")[0]
                        names[first] = "dir" if "/" in rest else "file"
                if not names and rel:
                    return self._json({"message": "Not Found"}, 404)
                return self._json([{"name": n, "path": prefix + n, "type": t,
                                    "size": len(store.get(prefix + n, b"")),
                                    "sha": "s" + prefix + n}
                                   for n, t in sorted(names.items())])
            return self._json({"message": "Not Found"}, 404)
        def do_PUT(self):
            rel = self._path().split("/contents", 1)[1].strip("/")
            data = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            store[rel] = b64mod.b64decode(data["content"])
            msgs[rel] = data.get("message", "")
            return self._json({"content": {"path": rel}}, 201)
        def do_DELETE(self):
            rel = self._path().split("/contents", 1)[1].strip("/")
            data = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            store.pop(rel, None)
            return self._json({"commit": {}})
    mock = ThreadingHTTPServer(("127.0.0.1", 0), Mock)
    threading.Thread(target=mock.serve_forever, daemon=True).start()
    orig_base = server.MATERIALS_API_BASE
    server.MATERIALS_API_BASE = f"http://127.0.0.1:{mock.server_address[1]}"
    try:
        # 无令牌引导
        server.save_config(clear_materials=True)
        assert not server.materials_config_public()["configured"]
        try:
            server.materials_list("")
            raise AssertionError("无令牌应报错引导")
        except ValueError as e:
            assert "令牌" in str(e)
        server.save_config(materials_token="test-token-1234",
                           materials_repo="lsy959697/progress-materials")
        pub = server.materials_config_public()
        assert pub["configured"] and pub["token_tail"] == "1234"
        assert "test-token" not in json.dumps(pub), "令牌不得回显"
        user = {"name": "测试员工"}
        for d in server.MATERIALS_PRESET_DIRS:
            server.materials_mkdir(d, user)
        root = server.materials_list("")
        assert {e["name"] for e in root["entries"]} >= {"中卫", "检验"}, root
        up = server.materials_upload("中卫", "结算包.zip",
                                     b64mod.b64encode(b"hello").decode(), user)
        assert up["ok"]
        conflict = server.materials_upload("中卫", "结算包.zip",
                                           b64mod.b64encode(b"x").decode(), user)
        assert conflict.get("conflict"), "重名应先确认覆盖"
        server.materials_upload("中卫", "结算包.zip",
                                b64mod.b64encode(b"world!").decode(), user,
                                overwrite=True)
        lst = server.materials_list("中卫")
        assert lst["entries"][0]["name"] == "结算包.zip"
        assert lst["entries"][0]["uploader"] == "测试员工", lst
        assert lst["entries"][0]["updated"].startswith("2027-01-02")
        found = server.materials_search("结算")
        assert found["entries"] and found["entries"][0]["path"] == "中卫/结算包.zip"
        fname, raw = server.materials_download("中卫/结算包.zip")
        assert fname == "结算包.zip" and raw == b"world!"
        server.materials_rename("中卫/结算包.zip", "中卫/结算包-终版.zip", user)
        assert "中卫/结算包-终版.zip" in store and "中卫/结算包.zip" not in store
        server.materials_delete("中卫/结算包-终版.zip", user)
        assert "中卫/结算包-终版.zip" not in store
        try:
            server.materials_upload("", "big.zip",
                                    b64mod.b64encode(b"0" * (server.MATERIALS_MAX_BYTES + 1)).decode(),
                                    user)
            raise AssertionError("超限应报错")
        except ValueError as e:
            assert "上限" in str(e)
    finally:
        server.MATERIALS_API_BASE = orig_base
        server.save_config(clear_materials=True)
        mock.shutdown()
    html = (BASE / "index.html").read_text(encoding="utf-8")
    for must in ("材料库", "openMaterials", "matUploadFiles", "私有",
                 "progress-materials", "Git 历史"):
        assert must in html, f"前端缺 {must}"
    assert 'data-admin-only onclick="openMaterials' not in html, "材料库全员同权限"
    assert 'id="materialsBtn"' in html.split('class="spacer"')[0], "材料库入口须在顶栏左侧常显，不进更多菜单"
    assert ".toolbar button.primary{background:color-mix" in html, "顶栏按钮统一底色"
    return "mock全链路列目录/上传/覆盖确认/搜索/下载/改名/删除/建文件夹/无令牌引导/超限"


def main():
    print(f"—— 回归测试 v{server.VERSION}（临时目录 {tmp}）——")
    check("启动自检", t_selfcheck)
    check("无 expat 报错友好", t_no_expat_friendly)
    check("证书失败分类", t_cert_friendly)
    check("断网分类", t_network_down)
    check("导入/提案/导出核心链", t_import_proposal_export)
    check("AI 识别 mock", t_ai_mock)
    check("AI 证书失败 curl 兜底", t_ai_cert_fallback_curl)
    check("诊断脱敏", t_diagnostics_redacted)
    check("HTTP 账号权限/主体/保存全字段", t_http_save_all_fields)
    check("每小时自动备份/轮转/恢复", t_auto_backup)
    check("列序/无下一步/备注原文", t_columns_and_note)
    check("统计区/实时日历", t_stats_calendar)
    check("事项转移/离职交接", t_transfers_handover)
    check("员工统计/前台角色区分", t_employee_stats_role_ui)
    check("API key 固定位置/迁移不丢", t_config_fixed_migration)
    check("首次使用指南/模板下载", t_first_use_guide)
    check("更新后脚本执行权限", t_update_script_permissions)
    check("固定数据目录迁移/app打包", t_data_migration_app)
    check("Windows兼容/单包", t_windows_compat)
    check("顶栏固定/快递100查询", t_toolbar_express)
    check("转位只读/程序固定目录", t_translocation_fixed_app)
    check("月历日程提醒/通知中心", t_reminders)
    check("材料库私有仓库", t_materials)
    failed = [r for r in RESULTS if not r[0]]
    print(f"—— 结果：{len(RESULTS) - len(failed)}/{len(RESULTS)} 通过"
          + (f"，失败：{[f[1] for f in failed]}" if failed else "，全部通过") + " ——")
    sys.exit(1 if failed else 0)


if __name__ == "__main__":
    main()

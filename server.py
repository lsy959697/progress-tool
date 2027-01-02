#!/usr/bin/env python3
"""本地网页版项目台账工具。只监听 127.0.0.1，数据存同目录 ledger.db (SQLite)。
依赖：Python 3.9+ 标准库 + openpyxl（仅 Excel 导入/导出需要）。
启动：python3 server.py [--port 8765] [--no-browser]
"""
import argparse, base64, io, zipfile, hashlib, hmac, platform, secrets, socket, ssl, json, mimetypes, os, re, shutil, sqlite3, subprocess, sys, threading, traceback, urllib.error, urllib.request, webbrowser
from collections import deque
from datetime import datetime, date, timedelta
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlparse, parse_qs, unquote, urlencode, quote

VERSION = "1.8.24"
BASE = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE / "vendor"))  # 内置 openpyxl，免安装
# 数据统一存固定目录 ~/.progress-ledger/（Windows %USERPROFILE%\.progress-ledger），
# app 本体可随便移动/覆盖更新，数据/备份/截图/config 都不动。
DATA_DIR = Path(os.environ.get("LEDGER_DATA_DIR", Path.home() / ".progress-ledger"))
# 程序也固定到 ~/.progress-ledger/app/ 运行：app 本体只作启动器。
# macOS 隔离转位（AppTranslocation）时 app 包只读，工具内更新写不进包内；
# 程序固定目录可写，更新只写这里，永不写 app 包。
APP_HOME = Path(os.environ.get("LEDGER_APP_HOME", DATA_DIR / "app"))
BUNDLE_ORIGIN = os.environ.get("LEDGER_BUNDLE_ORIGIN", "")
DB_PATH = Path(os.environ.get("LEDGER_DB", DATA_DIR / "ledger.db"))
FIXED_CONFIG_PATH = DATA_DIR / "config.json"
LEGACY_CONFIG_PATH = BASE / "config.json"  # v1.8.4 及以前的位置，首次自动迁移
CONFIG_PATH = Path(os.environ["LEDGER_CONFIG"]) if os.environ.get("LEDGER_CONFIG") else FIXED_CONFIG_PATH
BACKUP_DIR = Path(os.environ.get("LEDGER_BACKUP_DIR", DATA_DIR / "backups"))
AUTO_BACKUP_DIR = BACKUP_DIR / "auto"
BACKUP_INTERVAL_SEC = int(os.environ.get("LEDGER_BACKUP_INTERVAL_SEC", "3600"))
BACKUP_MAX_BYTES = int(os.environ.get("LEDGER_BACKUP_MAX_BYTES", str(2 * 1024**3)))
_BACKUP_LOCK = threading.Lock()
_BACKUP_STATE = {"last": None, "next": None, "last_file": None, "reason": None}
INBOX_DIR = Path(os.environ.get("LEDGER_INBOX_DIR", DATA_DIR / "inbox"))
DONE_DIR = INBOX_DIR / "done"
IMG_EXTS = {".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp"}
AI_DEFAULTS = {"model": "deepseek-flash", "base_url": "https://api.deepseek.com"}
AI_MAX_IMAGE_BYTES = 10 * 1024 * 1024
AI_MAX_IMAGES = 10
SELFCHECK_PATH = DATA_DIR / "last-selfcheck.json"
DIAG_LOG_PATH = DATA_DIR / "diagnostics.log"
SERVER_PORT = None
HTTP_SERVER = None
# 工具内一键更新：固定更新源（manifest version.json）。发版时把 version.json 与 web-ledger.zip
# 放到该仓库根目录覆盖同名文件即可；设置页可改 update_url。
DEFAULT_UPDATE_URL = "https://raw.githubusercontent.com/lsy959697/progress-tool/main/version.json"
RUNTIME_SKIP = {"ledger.db", "config.json", "inbox", "backups", "diagnostics.log",
                "last-selfcheck.json", "__pycache__", "_import.xlsx", "项目台账-导出.xlsx",
                "项目台账-模板.xlsx"}
SCRIPT_EXTS = {".command", ".sh", ".bat"}
IS_WINDOWS = os.name == "nt"
# Windows 控制台默认 GBK，中文/符号 print 会乱码甚至报错；统一 UTF-8 容错输出
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


def fix_script_permissions(base=None):
    """恢复启动/更新脚本执行位。更新包经 zip 覆盖后 .command/.sh 常丢执行位，
    双击会报「没有正确的访问权限」；覆盖完成、回滚、服务启动时都调用本函数修复。
    返回 (已修复文件名列表, 失败文件名列表)。"""
    base = Path(base) if base else BASE
    fixed, failed = [], []
    try:
        items = list(base.iterdir())
    except OSError:
        return fixed, failed
    for item in items:
        if not item.is_file() or item.suffix.lower() not in SCRIPT_EXTS:
            continue
        try:
            mode = item.stat().st_mode
            if mode & 0o111 != 0o111:
                os.chmod(item, 0o755)
                fixed.append(item.name)
        except OSError:
            failed.append(item.name)
    return fixed, failed


def _in_app_bundle(path=None):
    path = Path(path) if path else BASE
    return any(part.endswith(".app") for part in path.parts) or "AppTranslocation" in str(path)


def is_translocated():
    return "AppTranslocation" in str(BASE) or "AppTranslocation" in BUNDLE_ORIGIN


def update_target():
    """更新写入目录：app 包/固定运行模式写固定目录，散文件开发模式写自身目录。"""
    if BASE == APP_HOME or _in_app_bundle() or os.environ.get("LEDGER_FIXED_APP") == "1" \
            or os.environ.get("LEDGER_BUNDLE") == "1":
        return APP_HOME
    return BASE


def _program_version_in(directory):
    try:
        m = re.search(r'VERSION\s*=\s*"([0-9][^"]*)"',
                      (Path(directory) / "server.py").read_text(encoding="utf-8"))
        return m.group(1) if m else None
    except OSError:
        return None


def sync_program_to_fixed(src=None, dst=None):
    """把 app 包内程序同步到固定目录；固定目录版本更新则不降级覆盖。返回是否同步。"""
    src = Path(src) if src else BASE
    dst = Path(dst) if dst else APP_HOME
    if src.resolve() == dst.resolve():
        return False
    fixed_ver = _program_version_in(dst)
    if fixed_ver and _ver_tuple(fixed_ver) > _ver_tuple(VERSION):
        return False  # 固定目录已更新（工具内更新过），旧 app 只作启动器
    dst.mkdir(parents=True, exist_ok=True)
    for item in src.iterdir():
        if item.name in RUNTIME_SKIP or item.name == "__pycache__":
            continue
        if item.is_dir():
            shutil.copytree(item, dst / item.name, dirs_exist_ok=True,
                            ignore=shutil.ignore_patterns("__pycache__"))
        else:
            shutil.copy2(item, dst / item.name)
    fix_script_permissions(dst)
    return True


def ensure_fixed_app(argv=None):
    """app 包启动时：程序同步到固定目录并从那里运行（转位只读也不影响更新）。
    返回 True 表示已 exec 到固定目录（正常不返回）；非 app 形态直接返回 False。"""
    if os.environ.get("LEDGER_FIXED_APP") == "1" or BASE == APP_HOME:
        return False
    if not (_in_app_bundle() or os.environ.get("LEDGER_BUNDLE") == "1"):
        return False
    try:
        sync_program_to_fixed()
    except Exception as e:
        print(f"程序同步到固定目录失败（继续用 app 内程序运行，更新将写固定目录）：{e}", flush=True)
    fixed_server = APP_HOME / "server.py"
    if not fixed_server.exists():
        return False
    os.environ["LEDGER_FIXED_APP"] = "1"
    os.environ["LEDGER_BUNDLE_ORIGIN"] = str(BASE)
    args = [sys.executable, str(fixed_server)] + list((argv if argv is not None else sys.argv)[1:])
    print(f"程序固定目录运行：{APP_HOME}（app 本体只作启动器）", flush=True)
    if IS_WINDOWS:
        subprocess.Popen(args, cwd=str(APP_HOME),
                         creationflags=getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0),
                         close_fds=True)
        os._exit(0)
    os.execv(sys.executable, args)
    return True


def _legacy_candidates():
    home = Path.home()
    roots = [home, home / "OneDrive", home / "OneDrive - Personal"]
    cands = [BASE, home / "web-ledger", home / "进度台"]
    for r in roots:
        for sub in ("Desktop", "Downloads", "Documents"):
            cands += [r / sub / "web-ledger", r / sub / "进度台"]
    for pat in ("Desktop/*/ledger.db", "Downloads/*/ledger.db", "Documents/*/ledger.db",
                "OneDrive/Desktop/*/ledger.db", "OneDrive/Documents/*/ledger.db",
                "OneDrive/Downloads/*/ledger.db"):
        try:
            cands += [f.parent for f in home.glob(pat)]
        except OSError:
            pass
    seen, out = set(), []
    for c in cands:
        try:
            key = str(c.resolve())
        except OSError:
            key = str(c)
        if key not in seen:
            seen.add(key); out.append(c)
    return out


def migrate_legacy_data(base=None, data_dir=None, db_path=None,
                        inbox_dir=None, backup_dir=None):
    """首次启动把旧散文件目录的数据迁到固定数据目录，不丢数据、不覆盖已有新数据。
    旧目录候选：程序同目录、桌面/下载/文稿下的 web-ledger 等含 ledger.db 的文件夹，
    取 ledger.db 最新的一份。返回已迁移项列表。"""
    data_dir = Path(data_dir) if data_dir else DATA_DIR
    db_path = Path(db_path) if db_path else DB_PATH
    inbox_dir = Path(inbox_dir) if inbox_dir else INBOX_DIR
    backup_dir = Path(backup_dir) if backup_dir else BACKUP_DIR
    migrated = []
    try:
        data_dir.mkdir(parents=True, exist_ok=True)
    except OSError:
        return migrated
    legacy = None
    if base:
        legacy = Path(base)
    elif not db_path.exists():
        best = None
        for c in _legacy_candidates():
            f = c / "ledger.db"
            try:
                if f.exists() and f.stat().st_size > 0 and f.resolve() != db_path.resolve():
                    if best is None or f.stat().st_mtime > best.stat().st_mtime:
                        best = f
            except OSError:
                continue
        legacy = best.parent if best else None
    if legacy is None:
        return migrated
    try:
        if not db_path.exists() and (legacy / "ledger.db").exists():
            db_path.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(legacy / "ledger.db", db_path)
            for suf in ("-wal", "-shm"):
                side = legacy / ("ledger.db" + suf)
                if side.exists():
                    shutil.copy2(side, Path(str(db_path) + suf))
            migrated.append("ledger.db")
        cfg_target = data_dir / "config.json"
        if not cfg_target.exists() and (legacy / "config.json").exists():
            shutil.copy2(legacy / "config.json", cfg_target)
            try:
                os.chmod(cfg_target, 0o600)
            except OSError:
                pass
            migrated.append("config.json")
        for name, target in (("inbox", inbox_dir), ("backups", backup_dir)):
            src = legacy / name
            if src.is_dir() and (not target.exists() or not any(target.iterdir())):
                shutil.copytree(src, target, dirs_exist_ok=True)
                migrated.append(name + "/")
    except OSError as e:
        record_error("migrate-legacy-data", e)
    return migrated


RECENT_ERRORS = deque(maxlen=20)
_DIAG_LOCK = threading.Lock()


def redact(text):
    """诊断信息脱敏：去掉 API key / Bearer / 长令牌，绝不带业务数据。"""
    t = str(text or "")
    t = re.sub(r"sk-[A-Za-z0-9_\-]{8,}", "sk-***", t)
    t = re.sub(r"(?i)(bearer\s+)[A-Za-z0-9_\-\.]{8,}", r"\1***", t)
    t = re.sub(r"(?i)(api[_-]?key[\"']?\s*[:=]\s*[\"']?)[^\s\"',}]+", r"\1***", t)
    return t[:500]


def record_error(where, exc):
    entry = {"time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
             "where": str(where), "type": type(exc).__name__,
             "message": redact(str(exc))}
    with _DIAG_LOCK:
        RECENT_ERRORS.append(entry)
        try:
            DIAG_LOG_PATH.parent.mkdir(parents=True, exist_ok=True)
            with open(DIAG_LOG_PATH, "a", encoding="utf-8") as f:
                f.write(json.dumps(entry, ensure_ascii=False) + "\n")
        except OSError:
            pass
    return entry


def _import_expat():
    import xml.parsers.expat  # noqa
    return True


def _check(name, status, detail, fix=""):
    return {"name": name, "status": status, "detail": redact(detail), "fix": fix}


def check_deepseek_reachable(base_url=None, timeout=8):
    """不带 key 只测 TLS/HTTP 可达：401 也算通。区分证书/网络/正常。"""
    cfg = load_config() if base_url is None else {"base_url": base_url}
    url = cfg["base_url"].rstrip("/") + "/models"
    try:
        import certifi
        ctx = ssl.create_default_context(cafile=certifi.where())
    except Exception:
        ctx = ssl.create_default_context()
    req = urllib.request.Request(url, method="GET")
    try:
        with urllib.request.urlopen(req, timeout=timeout, context=ctx) as resp:
            return _check("DeepSeek 接口连通性", "pass",
                          f"{url} 可达（HTTP {resp.status}）")
    except urllib.error.HTTPError as e:
        return _check("DeepSeek 接口连通性", "pass",
                      f"{url} 可达（HTTP {e.code}，未带 key 属正常）")
    except (urllib.error.URLError, TimeoutError, OSError) as e:
        reason = str(getattr(e, "reason", e))
        if "CERTIFICATE_VERIFY_FAILED" in reason or "self-signed" in reason.lower():
            curl = shutil.which("curl") or shutil.which("curl.exe")
            return _check("DeepSeek 接口连通性", "warn",
                          "证书校验失败（公司网络代理证书？）：" + reason[:160],
                          "工具识别时会自动改走系统 curl（钥匙串信任）"
                          + ("，本机有 curl，可用。" if curl else "，但本机没找到 curl，请联系 IT 或换网络。"))
        return _check("DeepSeek 接口连通性", "fail",
                      "网络不通：" + reason[:160],
                      "检查网络/代理/VPN 后点「自检」重试；离线时可用手动任务单。")
    except Exception as e:
        return _check("DeepSeek 接口连通性", "fail", f"探测异常：{e}",
                      "点「复制诊断信息」发给维护者。")


def run_selfcheck(port=None, network=True):
    checks = []
    checks.append(_check("工具版本", "pass",
                         f"v{VERSION} · {platform.system()} {platform.release()} · {platform.machine()}"))
    if is_translocated():
        checks.append(_check("app 隔离转位", "warn",
                             "app 被 macOS 转位到只读位置运行；程序已固定到 "
                             f"{APP_HOME} 运行与更新，不受影响",
                             "建议把「进度台.app」拖到「应用程序」或桌面后再打开，避免每次转位。"))
    v = sys.version_info
    checks.append(_check("Python 版本", "pass" if v >= (3, 9) else "fail",
                         f"{v.major}.{v.minor}.{v.micro}（{sys.executable}）",
                         "" if v >= (3, 9) else "Python 太旧，请装 python.org 官方 3.11+ 后重启工具。"))
    try:
        _import_expat()
        checks.append(_check("XML 组件 expat", "pass", "可导入（Excel 解析需要）"))
    except Exception as e:
        checks.append(_check("XML 组件 expat", "fail", f"缺失：{e}",
                             "当前 Python 不完整。用启动台账.command 启动（会自动挑系统 Python），"
                             "或装 python.org 官方版后重启。"))
    try:
        import openpyxl
        where = "vendor 内置" if str(BASE / "vendor") in str(getattr(openpyxl, "__file__", "")) else "系统安装"
        checks.append(_check("Excel 组件 openpyxl", "pass",
                             f"{openpyxl.__version__}（{where}）"))
    except Exception as e:
        checks.append(_check("Excel 组件 openpyxl", "fail", f"导入失败：{e}",
                             "重新解压完整新版 zip（vendor 目录别删），再启动。"))
    try:
        import certifi
        checks.append(_check("证书库 certifi", "pass", "内置可用"))
    except Exception as e:
        checks.append(_check("证书库 certifi", "warn", f"不可用：{e}",
                             "重新解压完整新版 zip；公司代理证书场景工具还会自动走系统 curl。"))
    # SQLite 可写（临时库，不碰真实数据）
    try:
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        probe = DATA_DIR / ".selfcheck-probe.db"
        conn = sqlite3.connect(probe)
        conn.execute("CREATE TABLE t(x)"); conn.execute("INSERT INTO t VALUES(1)")
        conn.commit(); conn.close(); probe.unlink(missing_ok=True)
        checks.append(_check("SQLite 可写", "pass", f"数据目录可写：{DATA_DIR}（程序目录 {BASE}）"))
    except Exception as e:
        checks.append(_check("SQLite 可写", "fail", f"{e}",
                             f"检查 {DATA_DIR} 权限；数据固定存这里，app 本体可随便移动。"))
    for label, d in (("截图收件箱 inbox", INBOX_DIR), ("备份目录 backups", BACKUP_DIR)):
        try:
            d.mkdir(parents=True, exist_ok=True)
            t = d / ".write-test"; t.write_text("ok"); t.unlink()
            checks.append(_check(label, "pass", str(d)))
        except Exception as e:
            checks.append(_check(label, "fail", f"{e}",
                                 "检查文件夹权限，或把工具移到可写位置后重启。"))
    p = port or SERVER_PORT
    if p:
        try:
            with socket.create_connection(("127.0.0.1", p), timeout=2):
                checks.append(_check("本地端口", "pass", f"127.0.0.1:{p} 正在监听"))
        except OSError as e:
            checks.append(_check("本地端口", "warn", f"127.0.0.1:{p} 未监听：{e}",
                                 "若页面能打开可忽略；打不开就关掉旧终端窗口重新双击启动。"))
    else:
        checks.append(_check("本地端口", "warn", "服务尚未监听（启动自检阶段）",
                             "启动后在界面点「自检」可复查。"))
    # 自动备份新鲜度：最近备份应在 2 小时内
    try:
        bs = backup_status()
        if not bs["has_data"]:
            checks.append(_check("每小时自动备份", "warn", "尚未导入数据",
                                 "导入 Excel 台账后自动开启每小时备份，导入/落账时也会立即备份。"))
        elif bs["last_time"] and bs["age_hours"] is not None and bs["age_hours"] <= 2:
            checks.append(_check("每小时自动备份", "pass",
                                 f"最近备份 {bs['last_time']}，共 {bs['count']} 份，下次 {bs['next_time'] or '—'}"))
        else:
            checks.append(_check("每小时自动备份", "warn",
                                 f"最近备份 {bs['last_time'] or '无'}，已超过 2 小时",
                                 "到「账号与主体」→「自动备份」点「立即备份」；若反复出现，把诊断发给维护者。"))
    except Exception as e:
        checks.append(_check("每小时自动备份", "warn", f"检查失败：{e}",
                             "到「账号与主体」→「自动备份」点「立即备份」确认。"))
    try:
        fixed, failed = fix_script_permissions()
        scripts = [i.name for i in BASE.iterdir()
                   if i.is_file() and i.suffix.lower() in SCRIPT_EXTS]
        not_exec = [n for n in scripts if not os.access(BASE / n, os.X_OK)]
        if IS_WINDOWS:
            # Windows 无执行位概念，.bat 双击即可；只确认脚本文件齐全
            checks.append(_check("启动脚本", "pass",
                                 f"Windows 启动脚本齐全：{'、'.join(scripts)}（双击 start.bat 启动）"))
        elif failed or not_exec:
            checks.append(_check("启动脚本执行权限", "warn",
                                 f"脚本 {scripts}，未能恢复执行位：{failed or not_exec}",
                                 "在终端对工具目录执行 chmod +x *.command *.sh 后再双击启动。"))
        else:
            checks.append(_check("启动脚本执行权限", "pass",
                                 f"{len(scripts)} 个启动/更新脚本可执行"
                                 + (f"（本次已自动修复：{'、'.join(fixed)}）" if fixed else "")))
    except Exception as e:
        checks.append(_check("启动脚本执行权限", "warn", f"检查失败：{e}",
                             "双击启动脚本若报无权限，在终端执行 chmod +x *.command *.sh。"))
    cfg = load_config()
    if cfg.get("api_key"):
        checks.append(_check("AI 配置", "pass",
                             f"已配置 key（…{cfg['api_key'][-4:]}），模型 {cfg['model']}，"
                             f"配置固定存 {CONFIG_PATH}，更新不丢"))
    else:
        checks.append(_check("AI 配置", "warn", "未配置 DeepSeek API key",
                             "数据引入页展开「AI 设置」填 key；不填可用手动任务单。"))
    if network:
        checks.append(check_deepseek_reachable(cfg.get("base_url")))
    else:
        checks.append(_check("DeepSeek 接口连通性", "warn", "本次跳过联网探测",
                             "在界面点「自检」会联网探测。"))
    result = {"version": VERSION,
              "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
              "checks": checks,
              "summary": {st: sum(1 for c in checks if c["status"] == st)
                          for st in ("pass", "warn", "fail")}}
    try:
        SELFCHECK_PATH.parent.mkdir(parents=True, exist_ok=True)
        SELFCHECK_PATH.write_text(json.dumps(result, ensure_ascii=False, indent=2),
                                  encoding="utf-8")
    except OSError:
        pass
    return result


def print_selfcheck(result):
    icon = {"pass": "✓", "warn": "⚠", "fail": "✗"}
    print(f"—— 启动自检 v{VERSION} ——", flush=True)
    for c in result["checks"]:
        print(f"{icon.get(c['status'],'?')} {c['name']}：{c['detail']}"
              + (f"｜建议：{c['fix']}" if c["fix"] and c["status"] != "pass" else ""),
              flush=True)
    sm = result["summary"]
    print(f"自检结果：通过 {sm['pass']}，警告 {sm['warn']}，失败 {sm['fail']}"
          "（详情存 last-selfcheck.json，界面点「自检」可看）", flush=True)


def diagnostics_text(network=True):
    try:
        result = run_selfcheck(network=network)
    except Exception as e:
        result = {"checks": [], "summary": {}}
        record_error("diagnostics", e)
    lines = [f"项目台账诊断信息 v{VERSION}",
             f"时间：{datetime.now():%Y-%m-%d %H:%M:%S}",
             f"系统：{platform.platform()}",
             f"Python：{sys.version.split()[0]}（{sys.executable}）",
             f"工具目录：{BASE}", "", "自检："]
    for c in result["checks"]:
        lines.append(f"[{c['status']}] {c['name']}：{c['detail']}"
                     + (f"｜建议：{c['fix']}" if c["fix"] else ""))
    lines += ["", f"最近错误（{len(RECENT_ERRORS)} 条，已脱敏）："]
    for e in RECENT_ERRORS:
        lines.append(f"{e['time']} [{e['where']}] {e['type']}: {e['message']}")
    if not RECENT_ERRORS:
        lines.append("（无）")
    return redact("\n".join(lines))


COLUMNS = ["事项ID","主体","事项","分类","当前节点","等谁","下一步","截图时间","已过天数",
           "强制结束","负责人","来源群","置信状态","依据原话","最后更新","备注"]
# DB 字段（已过天数实时计算，不落库）
FIELDS = ["item_id","subject","title","category","node","waiting","next_step","shot_time",
          "force_end","owner","source_group","confidence","evidence","last_update","note"]
FIELD_OF = dict(zip([c for c in COLUMNS if c != "已过天数"], FIELDS))
HISTORY_COLS = ["时间","事项ID","节点变化","依据原话","操作人","来源群"]
HISTORY_FIELDS = ["time","item_id","node_change","evidence","operator","source_group"]

CATEGORIES = ["立项盖章","协议签署","到款","开票","到款开票","劳务支付","会务",
              "供应商付款","材料审核","归档","临时工作"]
CONFIDENCES = ["待确认","已确认","待分类"]
DEFAULT_SUBJECTS = ["中卫","检验","益研"]

RULES = [
    "事项ID 只用项目编号（如 1899），不带分类后缀，逐行重复填、不合并单元格；无编号留空标待分类，不猜。",
    "等谁 以群消息中实际点名的人为准；球在我方填「我方」。",
    "截图时间填消息日期；已过天数按截图时间起算到今天，自动计算。",
    "分类按实际动作判，不按文件类型；劳务与会务必须分行；同笔到款+开票合并一行，分类填「到款开票」。",
    "我方回复「收到」即视为已收到；未回复但已截图，同样以截图为证视为已收到。节点以最新为准。",
    "劳务事项以付款回单为完结标志；无回单一律未完结。",
    "编号一致优先：回复文件编号不同，不更新当前行。",
    "强制结束只有留空=在办、「结束」=完结；完成=结束=事项列标绿=折叠收起=不再催办，唯一判定源本列，禁止手工涂色。",
    "新行置信状态一律「待确认」，用户确认才改「已确认」；拿不准标「待分类」并说明疑问。",
    "备注（表格最后一列）放微信截图识别原文（依据原话摘录），附件名/单号可附后；已有备注不覆盖、新原文追加；银行账号、税号、身份证号不写入、不复述。",
    "一条消息含多个可独立推进的子事项时按子事项拆行（判据：能否各自完结、是否等不同的人），拆分在历史记录留痕。",
    "历史记录只追加不改旧行；每次节点变更自动追加。",
    "不允许未经允许更改规则、表结构、格式；规则变更须用户批准。",
]


def db():
    conn = sqlite3.connect(DB_PATH, timeout=15)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA busy_timeout=15000")
    conn.execute("PRAGMA journal_mode=WAL")
    return conn


def init_db():
    BACKUP_DIR.mkdir(exist_ok=True)
    DONE_DIR.mkdir(parents=True, exist_ok=True)
    with db() as c:
        c.execute("""CREATE TABLE IF NOT EXISTS items(
            id INTEGER PRIMARY KEY AUTOINCREMENT, sort_order INTEGER DEFAULT 0,
            %s)""" % ", ".join(f"{f} TEXT DEFAULT ''" for f in FIELDS))
        c.execute("""CREATE TABLE IF NOT EXISTS history(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            %s)""" % ", ".join(f"{f} TEXT DEFAULT ''" for f in HISTORY_FIELDS))
        c.execute("CREATE TABLE IF NOT EXISTS meta(key TEXT PRIMARY KEY, value TEXT)")
        c.execute("""CREATE TABLE IF NOT EXISTS users(
            id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT UNIQUE NOT NULL,
            pass_hash TEXT NOT NULL, role TEXT DEFAULT 'employee',
            subjects TEXT DEFAULT '[]', active INTEGER DEFAULT 1,
            created TEXT DEFAULT '')""")
        c.execute("""CREATE TABLE IF NOT EXISTS sessions(
            token_hash TEXT PRIMARY KEY, user_id INTEGER NOT NULL, expires TEXT NOT NULL)""")
        c.execute("""CREATE TABLE IF NOT EXISTS transfers(
            id INTEGER PRIMARY KEY AUTOINCREMENT, item_db_id INTEGER NOT NULL,
            item_id TEXT DEFAULT '', title TEXT DEFAULT '',
            from_owner TEXT DEFAULT '', to_owner TEXT DEFAULT '',
            applicant TEXT DEFAULT '', reason TEXT DEFAULT '',
            status TEXT DEFAULT 'pending', approver TEXT DEFAULT '',
            opinion TEXT DEFAULT '', created TEXT DEFAULT '', decided TEXT DEFAULT '')""")
        c.execute("""CREATE TABLE IF NOT EXISTS notifications(
            id INTEGER PRIMARY KEY AUTOINCREMENT, user_name TEXT NOT NULL,
            text TEXT DEFAULT '', created TEXT DEFAULT '', is_read INTEGER DEFAULT 0)""")
        c.execute("""CREATE TABLE IF NOT EXISTS reminders(
            id INTEGER PRIMARY KEY AUTOINCREMENT, user_name TEXT NOT NULL,
            title TEXT DEFAULT '', note TEXT DEFAULT '',
            item_db_id INTEGER DEFAULT 0,
            remind_at TEXT NOT NULL, created TEXT DEFAULT '')""")
        c.execute("""CREATE TABLE IF NOT EXISTS handovers(
            id INTEGER PRIMARY KEY AUTOINCREMENT, from_user TEXT DEFAULT '',
            to_user TEXT DEFAULT '', scope TEXT DEFAULT 'active',
            item_count INTEGER DEFAULT 0, items_json TEXT DEFAULT '[]',
            operator TEXT DEFAULT '', created TEXT DEFAULT '')""")


def get_subjects(c):
    row = c.execute("SELECT value FROM meta WHERE key='subjects'").fetchone()
    subjects = json.loads(row["value"]) if row else list(DEFAULT_SUBJECTS)
    for r in c.execute("SELECT DISTINCT subject FROM items WHERE subject<>''"):
        if r["subject"] not in subjects:
            subjects.append(r["subject"])
    return subjects



# ---------- 账号 / 权限 / 主体 ----------
# 本地账号防的是误看误改，不是强安全：数据文件在本机，谁拿到 ledger.db 都能看。

def hash_password(password, salt=None):
    salt = salt or secrets.token_hex(16)
    dk = hashlib.pbkdf2_hmac("sha256", str(password).encode(), bytes.fromhex(salt), 120000)
    return f"pbkdf2$120000${salt}${dk.hex()}"


def verify_password(password, stored):
    try:
        _, iters, salt, hexhash = str(stored).split("$")
        dk = hashlib.pbkdf2_hmac("sha256", str(password).encode(),
                                 bytes.fromhex(salt), int(iters))
        return hmac.compare_digest(dk.hex(), hexhash)
    except (ValueError, TypeError):
        return False


def user_public(r):
    if r is None:
        return None
    try:
        subjects = json.loads(r["subjects"] or "[]")
    except ValueError:
        subjects = []
    return {"id": r["id"], "name": r["name"], "role": r["role"],
            "subjects": subjects, "active": bool(r["active"])}


def count_users(c):
    return c.execute("SELECT COUNT(*) n FROM users").fetchone()["n"]


def create_user(c, name, password, role="employee", subjects=None):
    name = str(name or "").strip()
    if not name:
        raise ValueError("姓名不能为空")
    if len(str(password or "")) < 4:
        raise ValueError("密码至少 4 位")
    if role not in ("admin", "employee"):
        raise ValueError("角色只能是管理员或员工")
    if c.execute("SELECT id FROM users WHERE name=?", (name,)).fetchone():
        raise ValueError(f"账号「{name}」已存在")
    cur = c.execute(
        "INSERT INTO users(name,pass_hash,role,subjects,active,created) VALUES(?,?,?,?,1,?)",
        (name, hash_password(password), role,
         json.dumps(subjects or [], ensure_ascii=False),
         datetime.now().strftime("%Y-%m-%d %H:%M")))
    return cur.lastrowid


def login_user(name, password):
    with db() as c:
        r = c.execute("SELECT * FROM users WHERE name=?", (str(name or "").strip(),)).fetchone()
        if not r or not verify_password(password, r["pass_hash"]):
            raise ValueError("姓名或密码不对")
        if not r["active"]:
            raise ValueError("账号已停用")
        token = secrets.token_urlsafe(32)
        expires = (datetime.now() + timedelta(days=30)).strftime("%Y-%m-%d %H:%M:%S")
        c.execute("DELETE FROM sessions WHERE expires<?",
                  (datetime.now().strftime("%Y-%m-%d %H:%M:%S"),))
        c.execute("INSERT INTO sessions(token_hash,user_id,expires) VALUES(?,?,?)",
                  (hashlib.sha256(token.encode()).hexdigest(), r["id"], expires))
        return token, user_public(r)


def user_from_token(token):
    if not token:
        return None
    with db() as c:
        r = c.execute(
            "SELECT u.* FROM sessions s JOIN users u ON u.id=s.user_id "
            "WHERE s.token_hash=? AND s.expires>? AND u.active=1",
            (hashlib.sha256(str(token).encode()).hexdigest(),
             datetime.now().strftime("%Y-%m-%d %H:%M:%S"))).fetchone()
        return user_public(r)


def is_admin(user):
    return bool(user) and user.get("role") == "admin"


def visible_items(items, user):
    if is_admin(user) or user is None:
        return items
    subs = set(user.get("subjects") or [])
    return [i for i in items if i.get("owner") == user["name"] or i.get("subject") in subs]


def can_edit(item, user):
    return is_admin(user) or (user and item.get("owner") == user["name"])


def save_subjects(c, subjects):
    c.execute("INSERT OR REPLACE INTO meta(key,value) VALUES('subjects',?)",
              (json.dumps(subjects, ensure_ascii=False),))


def add_subject(name):
    name = str(name or "").strip()
    if not name:
        raise ValueError("主体名不能为空")
    if any(ch in name for ch in "[]:*?/\\"):
        raise ValueError("主体名不能含 []:*?/\\（导出分表表名限制）")
    with db() as c:
        subjects = get_subjects(c)
        if name in subjects:
            raise ValueError(f"主体「{name}」已存在")
        subjects.append(name); save_subjects(c, subjects)
        return subjects


def rename_subject(old, new):
    old, new = str(old or "").strip(), str(new or "").strip()
    if not new:
        raise ValueError("新主体名不能为空")
    if any(ch in new for ch in "[]:*?/\\"):
        raise ValueError("主体名不能含 []:*?/\\（导出分表表名限制）")
    with db() as c:
        subjects = get_subjects(c)
        if old not in subjects:
            raise ValueError(f"主体「{old}」不存在")
        if new != old and new in subjects:
            raise ValueError(f"主体「{new}」已存在")
        subjects = [new if x == old else x for x in subjects]
        save_subjects(c, subjects)
        cur = c.execute("UPDATE items SET subject=? WHERE subject=?", (new, old))
        for r in c.execute("SELECT id,subjects FROM users").fetchall():
            try:
                subs = json.loads(r["subjects"] or "[]")
            except ValueError:
                subs = []
            if old in subs:
                c.execute("UPDATE users SET subjects=? WHERE id=?",
                          (json.dumps([new if x == old else x for x in subs],
                                      ensure_ascii=False), r["id"]))
        return {"subjects": subjects, "updated_items": cur.rowcount}


def delete_subject(name):
    name = str(name or "").strip()
    with db() as c:
        n = c.execute("SELECT COUNT(*) n FROM items WHERE subject=?", (name,)).fetchone()["n"]
        if n:
            raise ValueError(f"主体「{name}」下还有 {n} 条事项，不能删除；请先把事项改到其他主体（或改名）")
        subjects = [x for x in get_subjects(c) if x != name]
        save_subjects(c, subjects)
        return subjects


def backup_db(tag="auto"):
    if DB_PATH.exists() and DB_PATH.stat().st_size > 0:
        BACKUP_DIR.mkdir(exist_ok=True)
        name = f"ledger-{tag}-{datetime.now():%Y%m%d-%H%M%S}.db"
        shutil.copy2(DB_PATH, BACKUP_DIR / name)
        return name
    return None


# ---------- 每小时自动备份 ----------
# 导入数据后开启：启动/导入/提案落账立即备份，运行期间每小时一份。
# 保留最近 48 份小时备份 + 最近 14 天每天首份，总量上限保护。

def _has_data():
    try:
        if not DB_PATH.exists() or DB_PATH.stat().st_size == 0:
            return False
        with db() as c:
            return c.execute("SELECT COUNT(*) n FROM items").fetchone()["n"] > 0
    except Exception:
        return False


def _parse_backup_time(name):
    m = re.match(r"ledger-(\d{8})-(\d{4})(?:-\d+)?\.db$", name)
    if not m:
        return None
    try:
        return datetime.strptime(m.group(1) + m.group(2), "%Y%m%d%H%M")
    except ValueError:
        return None


def list_auto_backups():
    if not AUTO_BACKUP_DIR.exists():
        return []
    out = []
    for f in AUTO_BACKUP_DIR.glob("ledger-*.db"):
        t = _parse_backup_time(f.name)
        if t is None:
            continue
        out.append({"name": f.name, "time": t.strftime("%Y-%m-%d %H:%M"),
                    "ts": t.timestamp(), "size": f.stat().st_size})
    return sorted(out, key=lambda x: x["ts"], reverse=True)


def _rotate_backups(now=None):
    now = now or datetime.now()
    backups = list_auto_backups()  # 新→旧
    keep = {b["name"] for b in backups[:48]}
    # 最近 14 天每天首份（当天最早一份）
    by_day = {}
    for b in backups:
        day = b["time"][:10]
        if day not in by_day or b["ts"] < by_day[day]["ts"]:
            by_day[day] = b
    cutoff = (now - timedelta(days=14)).date().isoformat()
    for day, b in by_day.items():
        if day >= cutoff:
            keep.add(b["name"])
    removed = 0
    for b in backups:
        if b["name"] not in keep:
            try:
                (AUTO_BACKUP_DIR / b["name"]).unlink(); removed += 1
            except OSError:
                pass
    # 总量上限：超了从最旧删起，至少留最新 1 份
    backups = list_auto_backups()
    total = sum(b["size"] for b in backups)
    for b in reversed(backups):
        if total <= BACKUP_MAX_BYTES or len(backups) <= 1:
            break
        try:
            (AUTO_BACKUP_DIR / b["name"]).unlink()
            total -= b["size"]; backups.remove(b); removed += 1
        except OSError:
            pass
    return removed


def make_auto_backup(reason="hourly", now=None):
    """SQLite backup API 一致性备份到 backups/auto/。无数据时跳过返回 None。"""
    if not _has_data():
        return None
    now = now or datetime.now()
    with _BACKUP_LOCK:
        AUTO_BACKUP_DIR.mkdir(parents=True, exist_ok=True)
        base = f"ledger-{now:%Y%m%d-%H%M}"
        dest = AUTO_BACKUP_DIR / f"{base}.db"
        n = 2
        while dest.exists():
            dest = AUTO_BACKUP_DIR / f"{base}-{n}.db"; n += 1
        tmp = AUTO_BACKUP_DIR / (dest.name + ".tmp")
        src = sqlite3.connect(DB_PATH, timeout=15)
        try:
            dst = sqlite3.connect(tmp)
            try:
                src.backup(dst)
            finally:
                dst.close()
        finally:
            src.close()
        tmp.replace(dest)
        _rotate_backups(now)
        _BACKUP_STATE.update({"last": now, "last_file": dest.name, "reason": reason,
                              "next": now + timedelta(seconds=BACKUP_INTERVAL_SEC)})
        return dest.name


def backup_status():
    backups = list_auto_backups()
    last = backups[0] if backups else None
    nxt = _BACKUP_STATE.get("next")
    if nxt is None and last:
        nxt = datetime.fromtimestamp(last["ts"]) + timedelta(seconds=BACKUP_INTERVAL_SEC)
    age = None
    if last:
        age = round((datetime.now().timestamp() - last["ts"]) / 3600, 2)
    return {"has_data": _has_data(), "count": len(backups),
            "last_time": last["time"] if last else None,
            "last_file": last["name"] if last else None,
            "age_hours": age,
            "next_time": nxt.strftime("%Y-%m-%d %H:%M") if nxt else None,
            "interval_hours": BACKUP_INTERVAL_SEC / 3600,
            "total_bytes": sum(b["size"] for b in backups),
            "backups": [{k: b[k] for k in ("name", "time", "size")} for b in backups]}


def restore_auto_backup(name):
    """恢复自动备份：先备份当前库，再原子替换。仅限 backups/auto 内文件。"""
    safe = Path(str(name or "")).name
    src_file = AUTO_BACKUP_DIR / safe
    if _parse_backup_time(safe) is None or not src_file.exists():
        raise ValueError("备份文件不存在，请刷新备份列表后重试")
    # 校验是可用 SQLite 且含 items 表
    try:
        c = sqlite3.connect(f"file:{src_file}?mode=ro", uri=True)
        c.execute("SELECT COUNT(*) FROM items").fetchone(); c.close()
    except Exception:
        raise ValueError("该备份文件损坏或不是台账备份，已中止恢复（当前数据未动）")
    pre = backup_db("before-restore")
    with _BACKUP_LOCK:
        tmp = DB_PATH.with_suffix(".db.restore-tmp")
        shutil.copy2(src_file, tmp)
        for suf in ("-wal", "-shm"):
            Path(str(DB_PATH) + suf).unlink(missing_ok=True)
        tmp.replace(DB_PATH)
    init_db()
    return {"restored": safe, "pre_backup": pre}


def start_backup_thread():
    def loop():
        try:
            name = make_auto_backup("startup")
            if name:
                print(f"自动备份完成：backups/auto/{name}（此后每小时一份）", flush=True)
        except Exception as e:
            record_error("auto-backup-startup", e)
        while True:
            _BACKUP_STATE["next"] = datetime.now() + timedelta(seconds=BACKUP_INTERVAL_SEC)
            threading.Event().wait(BACKUP_INTERVAL_SEC)
            try:
                make_auto_backup("hourly")
            except Exception as e:
                record_error("auto-backup", e)
    threading.Thread(target=loop, daemon=True, name="auto-backup").start()


def parse_dt(v):
    """把各种日期表示统一成 'YYYY-MM-DD' 或 'YYYY-MM-DD HH:MM'，解析不了返回原样字符串。"""
    if v is None or v == "":
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d %H:%M") if (v.hour or v.minute) else v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    s = str(v).strip().replace("/", "-").replace("T", " ")
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            d = datetime.strptime(s, fmt)
            return d.strftime("%Y-%m-%d %H:%M") if fmt != "%Y-%m-%d" else d.strftime("%Y-%m-%d")
        except ValueError:
            continue
    return s


def days_passed(shot_time):
    s = parse_dt(shot_time)
    try:
        d = datetime.strptime(s[:10], "%Y-%m-%d").date()
        return (date.today() - d).days
    except (ValueError, TypeError):
        return None


def row_to_item(r):
    item = {f: (r[f] or "") for f in FIELDS}
    item["id"] = r["id"]
    item["days"] = days_passed(item["shot_time"])
    item["ended"] = item["force_end"].strip() == "结束"
    return item


def list_items(c):
    rows = c.execute("SELECT * FROM items ORDER BY sort_order, id").fetchall()
    items = [row_to_item(r) for r in rows]
    items.sort(key=lambda x: x["ended"])  # 在办在前，稳定排序保持原顺序
    return items


def add_history(c, item_id, node_change, evidence, operator, source_group):
    c.execute("INSERT INTO history(time,item_id,node_change,evidence,operator,source_group)"
              " VALUES(?,?,?,?,?,?)",
              (datetime.now().strftime("%Y-%m-%d %H:%M"), item_id or "", node_change or "",
               evidence or "", operator or "", source_group or ""))


def normalize_input(data):
    """接受中文列名或英文 field 名，统一成 FIELDS dict（只含传入的键）。"""
    out = {}
    for k, v in (data or {}).items():
        f = FIELD_OF.get(k, k if k in FIELDS else None)
        if f and f != "id":
            out[f] = "" if v is None else str(v).strip()
    if "shot_time" in out:
        out["shot_time"] = parse_dt(out["shot_time"])
    if "last_update" in out:
        out["last_update"] = parse_dt(out["last_update"])
    if "force_end" in out:
        out["force_end"] = "结束" if out["force_end"] == "结束" else ""
    return out



# ---------- 事项转移 / 离职交接 / 通知 ----------

def _now():
    return datetime.now().strftime("%Y-%m-%d %H:%M")


def notify(c, user_name, text):
    if user_name:
        c.execute("INSERT INTO notifications(user_name,text,created) VALUES(?,?,?)",
                  (user_name, text, _now()))


def _active_user(c, name):
    return c.execute("SELECT * FROM users WHERE name=? AND active=1",
                     (str(name or "").strip(),)).fetchone()


def _do_transfer(c, item, to_owner, applicant, approver, reason, opinion=""):
    """真正变更负责人 + 历史留痕。item 为 items 行 dict。"""
    old = item.get("owner") or ""
    c.execute("UPDATE items SET owner=?, last_update=? WHERE id=?",
              (to_owner, _now(), item["id"]))
    add_history(c, item.get("item_id", ""),
                f"事项转移：{old or '（无）'} → {to_owner}",
                f"申请人 {applicant}；处理人 {approver}；理由：{reason or '—'}"
                + (f"；处理意见：{opinion}" if opinion else ""),
                approver, item.get("source_group", ""))


def create_transfers(user, item_db_ids, to_owner, reason):
    """员工发起转移申请（待审批）；管理员直接转移即时生效。"""
    to_owner = str(to_owner or "").strip()
    reason = str(reason or "").strip()
    ids = []
    for x in item_db_ids or []:
        try:
            ids.append(int(x))
        except (TypeError, ValueError):
            pass
    ids = list(dict.fromkeys(ids))
    if not ids:
        raise ValueError("请先勾选要转移的事项")
    if not to_owner:
        raise ValueError("请选择接收员工")
    direct = is_admin(user)
    created, skipped = [], []
    with db() as c:
        if not _active_user(c, to_owner):
            raise ValueError(f"接收员工「{to_owner}」不存在或已停用")
        for iid in ids:
            row = c.execute("SELECT * FROM items WHERE id=?", (iid,)).fetchone()
            if not row:
                skipped.append({"id": iid, "why": "事项不存在"}); continue
            item = dict(row)
            if not direct and item.get("owner") != user["name"]:
                raise PermissionError("员工只能申请转移自己名下的事项")
            if item.get("owner") == to_owner:
                skipped.append({"id": iid, "why": "负责人已是接收人"}); continue
            if c.execute("SELECT id FROM transfers WHERE item_db_id=? AND status='pending'",
                         (iid,)).fetchone():
                skipped.append({"id": iid, "why": "已有待审批转移申请"}); continue
            cur = c.execute(
                "INSERT INTO transfers(item_db_id,item_id,title,from_owner,to_owner,"
                "applicant,reason,status,approver,created,decided) VALUES(?,?,?,?,?,?,?,?,?,?,?)",
                (iid, item.get("item_id", ""), item.get("title", ""),
                 item.get("owner", ""), to_owner, user["name"], reason,
                 "approved" if direct else "pending",
                 user["name"] if direct else "", _now(), _now() if direct else ""))
            created.append(cur.lastrowid)
            if direct:
                _do_transfer(c, item, to_owner, user["name"], user["name"], reason)
                notify(c, to_owner,
                       f"已把事项「{item.get('item_id','')} {item.get('title','')}」转移给你")
                if item.get("owner") and item["owner"] != user["name"]:
                    notify(c, item["owner"],
                           f"已把你的事项「{item.get('item_id','')} {item.get('title','')}」转移给 {to_owner}")
            else:
                for adm in c.execute("SELECT name FROM users WHERE role='admin' AND active=1"):
                    notify(c, adm["name"],
                           f"{user['name']} 申请把事项「{item.get('item_id','')} {item.get('title','')}」转移给 {to_owner}，待处理")
    return {"created": created, "skipped": skipped, "direct": direct,
            "status": "approved" if direct else "pending"}


def decide_transfer(admin, transfer_id, approve, opinion=""):
    opinion = str(opinion or "").strip()
    with db() as c:
        t = c.execute("SELECT * FROM transfers WHERE id=?", (int(transfer_id),)).fetchone()
        if not t:
            raise ValueError("转移申请不存在")
        t = dict(t)
        if t["status"] != "pending":
            raise ValueError("该申请已处理，不能重复审批")
        if approve:
            row = c.execute("SELECT * FROM items WHERE id=?", (t["item_db_id"],)).fetchone()
            if not row:
                raise ValueError("事项已不存在，无法转移")
            item = dict(row)
            if (item.get("owner") or "") != (t["from_owner"] or ""):
                raise ValueError("事项负责人已变更，请驳回后重新申请")
            if not _active_user(c, t["to_owner"]):
                raise ValueError("接收员工已停用，无法转移")
            _do_transfer(c, item, t["to_owner"], t["applicant"], admin["name"],
                         t["reason"], opinion)
            c.execute("UPDATE transfers SET status='approved',approver=?,opinion=?,decided=? WHERE id=?",
                      (admin["name"], opinion, _now(), t["id"]))
            notify(c, t["to_owner"],
                   f"事项「{t['item_id']} {t['title']}」已转移给你（{t['from_owner']} → {t['to_owner']}）")
            notify(c, t["applicant"],
                   f"你申请转移的事项「{t['item_id']} {t['title']}」已通过")
        else:
            c.execute("UPDATE transfers SET status='rejected',approver=?,opinion=?,decided=? WHERE id=?",
                      (admin["name"], opinion, _now(), t["id"]))
            notify(c, t["applicant"],
                   f"你申请转移的事项「{t['item_id']} {t['title']}」被驳回"
                   + (f"：{opinion}" if opinion else ""))
    return {"ok": True, "status": "approved" if approve else "rejected"}


def withdraw_transfer(user, transfer_id):
    with db() as c:
        t = c.execute("SELECT * FROM transfers WHERE id=?", (int(transfer_id),)).fetchone()
        if not t:
            raise ValueError("转移申请不存在")
        if t["status"] != "pending":
            raise ValueError("该申请已处理，不能撤回")
        if not is_admin(user) and t["applicant"] != user["name"]:
            raise PermissionError("只能撤回自己发起的申请")
        c.execute("UPDATE transfers SET status='withdrawn',decided=? WHERE id=?",
                  (_now(), t["id"]))
    return {"ok": True, "status": "withdrawn"}


def list_transfers(user):
    with db() as c:
        rows = [dict(r) for r in c.execute(
            "SELECT * FROM transfers ORDER BY id DESC LIMIT 200")]
    if not is_admin(user):
        rows = [t for t in rows if user["name"] in
                (t["applicant"], t["from_owner"], t["to_owner"])]
    return rows


def list_notifications(user):
    with db() as c:
        rows = [dict(r) for r in c.execute(
            "SELECT * FROM notifications WHERE user_name=? ORDER BY id DESC LIMIT 50",
            (user["name"],))]
    return {"notifications": rows,
            "unread": sum(1 for r in rows if not r["is_read"])}


# ---------- 日程提醒（月历） ----------
# 提醒按账号隔离：员工只看/只动自己的；管理员可看全部（标注归属）并处理。
# 完成=彻底删除提醒行；延期=删旧行、在新时间生成新行；关联事项本身不动。

def parse_remind_at(value):
    v = str(value or "").strip().replace("T", " ")
    for fmt in ("%Y-%m-%d %H:%M", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
        try:
            return datetime.strptime(v, fmt).strftime("%Y-%m-%d %H:%M")
        except ValueError:
            continue
    raise ValueError("提醒时间格式不对，请选日期和时分")


def _reminder_public(c, r):
    d = dict(r)
    d["item"] = None
    if d.get("item_db_id"):
        it = c.execute("SELECT * FROM items WHERE id=?",
                       (d["item_db_id"],)).fetchone()
        if it:
            d["item"] = {"id": it["id"], "item_id": it["item_id"] or "",
                         "subject": it["subject"] or "",
                         "category": it["category"] or "",
                         "title": it["title"] or "", "node": it["node"] or "",
                         "waiting": it["waiting"] or "",
                         "owner": it["owner"] or "",
                         "ended": (it["force_end"] or "").strip() == "结束"}
    return d


def list_reminders(user):
    now = datetime.now().strftime("%Y-%m-%d %H:%M")
    with db() as c:
        if is_admin(user):
            rows = c.execute(
                "SELECT * FROM reminders ORDER BY remind_at, id").fetchall()
        else:
            rows = c.execute(
                "SELECT * FROM reminders WHERE user_name=? "
                "ORDER BY remind_at, id", (user["name"],)).fetchall()
        out = [_reminder_public(c, r) for r in rows]
    for d in out:
        d["due"] = d["remind_at"] <= now
        d["mine"] = d["user_name"] == user["name"]
    return {"reminders": out, "now": now,
            "due_count": sum(1 for d in out if d["due"])}


def create_reminders(user, data):
    remind_at = parse_remind_at(data.get("remind_at"))
    title = str(data.get("title") or "").strip()[:200]
    note = str(data.get("note") or "").strip()[:500]
    item_ids = data.get("item_ids") or []
    if not isinstance(item_ids, list):
        raise ValueError("事项选择格式不对")
    ids = []
    for x in item_ids:
        try:
            ids.append(int(x))
        except (TypeError, ValueError):
            raise ValueError("事项选择格式不对")
    if not ids and not title:
        raise ValueError("填一个提醒标题，或勾选要跟进的事项")
    created = []
    with db() as c:
        if ids:
            visible = {i["id"]: i for i in visible_items(list_items(c), user)}
            for iid in ids:
                it = visible.get(iid)
                if not it:
                    raise PermissionError("勾选的事项不存在或不在你的可见范围内")
                cur = c.execute(
                    "INSERT INTO reminders(user_name,title,note,item_db_id,"
                    "remind_at,created) VALUES(?,?,?,?,?,?)",
                    (user["name"], title or it["title"] or it["item_id"],
                     note, iid, remind_at, _now()))
                created.append(cur.lastrowid)
        else:
            cur = c.execute(
                "INSERT INTO reminders(user_name,title,note,item_db_id,"
                "remind_at,created) VALUES(?,?,?,?,?,?)",
                (user["name"], title, note, 0, remind_at, _now()))
            created.append(cur.lastrowid)
    return {"ok": True, "ids": created, "remind_at": remind_at}


def _get_reminder(c, user, rid):
    try:
        rid = int(rid)
    except (TypeError, ValueError):
        raise ValueError("提醒不存在")
    r = c.execute("SELECT * FROM reminders WHERE id=?", (rid,)).fetchone()
    if not r:
        raise ValueError("提醒不存在（可能已完成或已延期）")
    if not is_admin(user) and r["user_name"] != user["name"]:
        raise PermissionError("只能处理自己的提醒")
    return r


def snooze_reminder(user, rid, remind_at):
    """延期：删除当天这条，自动在新时间生成一条（新 id）。"""
    new_at = parse_remind_at(remind_at)
    with db() as c:
        r = _get_reminder(c, user, rid)
        c.execute("DELETE FROM reminders WHERE id=?", (r["id"],))
        cur = c.execute(
            "INSERT INTO reminders(user_name,title,note,item_db_id,"
            "remind_at,created) VALUES(?,?,?,?,?,?)",
            (r["user_name"], r["title"], r["note"], r["item_db_id"],
             new_at, _now()))
        return {"ok": True, "id": cur.lastrowid, "remind_at": new_at}


def complete_reminder(user, rid):
    """已完成：彻底删除提醒；关联事项本身不动。"""
    with db() as c:
        r = _get_reminder(c, user, rid)
        c.execute("DELETE FROM reminders WHERE id=?", (r["id"],))
    return {"ok": True, "deleted": int(rid)}


def edit_reminder(user, rid, data):
    with db() as c:
        r = _get_reminder(c, user, rid)
        title = str(data.get("title", r["title"]) or "").strip()[:200]
        note = str(data.get("note", r["note"]) or "").strip()[:500]
        remind_at = parse_remind_at(data.get("remind_at") or r["remind_at"])
        if not title and not r["item_db_id"]:
            raise ValueError("提醒标题不能为空")
        c.execute("UPDATE reminders SET title=?,note=?,remind_at=? WHERE id=?",
                  (title, note, remind_at, r["id"]))
    return {"ok": True, "id": int(rid), "remind_at": remind_at}


def handover(admin, from_name, to_name, scope="active"):
    """离职交接：批量转走事项、逐条记历史、原账号停用、生成清单。"""
    from_name, to_name = str(from_name or "").strip(), str(to_name or "").strip()
    scope = "all" if scope == "all" else "active"
    if not from_name or not to_name:
        raise ValueError("请选择离职员工和接收员工")
    if from_name == to_name:
        raise ValueError("接收员工不能是离职员工本人")
    if from_name == admin["name"]:
        raise ValueError("不能对自己做离职交接")
    backup_db("before-handover")
    with db() as c:
        src = c.execute("SELECT * FROM users WHERE name=?", (from_name,)).fetchone()
        if not src:
            raise ValueError(f"员工「{from_name}」不存在")
        if not _active_user(c, to_name):
            raise ValueError(f"接收员工「{to_name}」不存在或已停用")
        if src["role"] == "admin":
            n = c.execute("SELECT COUNT(*) n FROM users WHERE role='admin' AND active=1"
                          ).fetchone()["n"]
            if src["active"] and n <= 1:
                raise ValueError("不能交接停用最后一个管理员")
        rows = [dict(r) for r in c.execute(
            "SELECT * FROM items WHERE owner=? ORDER BY sort_order,id", (from_name,))]
        if scope == "active":
            rows = [r for r in rows if (r.get("force_end") or "") != "结束"]
        items_list = []
        for item in rows:
            _do_transfer(c, item, to_name, admin["name"], admin["name"],
                         f"离职交接（{from_name} → {to_name}）")
            items_list.append({"item_id": item.get("item_id", ""), "title": item.get("title", ""),
                         "subject": item.get("subject", ""), "category": item.get("category", ""),
                         "node": item.get("node", ""),
                         "ended": (item.get("force_end") or "") == "结束"})
        cur = c.execute(
            "INSERT INTO handovers(from_user,to_user,scope,item_count,items_json,operator,created)"
            " VALUES(?,?,?,?,?,?,?)",
            (from_name, to_name, scope, len(items_list),
             json.dumps(items_list, ensure_ascii=False), admin["name"], _now()))
        hid = cur.lastrowid
        c.execute("UPDATE users SET active=0 WHERE id=?", (src["id"],))
        c.execute("DELETE FROM sessions WHERE user_id=?", (src["id"],))
        # 该员工待审批的转移申请一并作废，避免悬空
        c.execute("UPDATE transfers SET status='withdrawn',decided=? "
                  "WHERE status='pending' AND (applicant=? OR from_owner=?)",
                  (_now(), from_name, from_name))
        notify(c, to_name, f"离职交接：{from_name} 的 {len(items_list)} 条事项已转给你")
    return {"id": hid, "from_user": from_name, "to_user": to_name, "scope": scope,
            "count": len(items_list), "items": items_list, "deactivated": True}


def get_handover(admin, hid):
    with db() as c:
        r = c.execute("SELECT * FROM handovers WHERE id=?", (int(hid),)).fetchone()
    if not r:
        raise ValueError("交接清单不存在")
    d = dict(r)
    d["items"] = json.loads(d.pop("items_json") or "[]")
    d["count"] = d.get("item_count", len(d["items"]))
    return d



# ---------- 管理员员工统计（每周/每月） ----------
# 口径：新建=负责人名下事项截图时间落在周期内（截图时间为空时用最后更新）；
# 完成=强制结束「结束」且最后更新落在周期内（按当前负责人）；
# 节点更新=历史记录按操作人、历史时间落在周期内（新建/转移记录不重复计）；
# 转移转入/转出=历史「事项转移」记录（含审批转移与离职交接）；
# 当前在办/停滞/待确认=当前快照（按负责人）。历史无操作人/事项无负责人归「未记录」。

def _period_starts(period, offset, today=None):
    today = today or date.today()
    starts = []
    if period == "month":
        base = today.year * 12 + (today.month - 1) + offset
        for k in range(5, -1, -1):
            t = base - k
            starts.append(date(t // 12, t % 12 + 1, 1))
    else:
        monday = today - timedelta(days=today.weekday()) + timedelta(weeks=offset)
        starts = [monday - timedelta(weeks=k) for k in range(7, -1, -1)]
    return starts


def _period_label(period, start):
    if period == "month":
        return f"{start.year}-{start.month:02d}"
    end = start + timedelta(days=6)
    return f"{start.month:02d}-{start.day:02d}~{end.month:02d}-{end.day:02d}"


def _date_of(v):
    s = parse_dt(v)
    try:
        return datetime.strptime(str(s)[:10], "%Y-%m-%d").date()
    except (ValueError, TypeError):
        return None


def employee_stats(period="week", offset=0):
    period = "month" if period == "month" else "week"
    try:
        offset = int(offset)
    except (TypeError, ValueError):
        offset = 0
    offset = max(-104, min(0, offset))
    starts = _period_starts(period, offset)
    span = [(_period_label(period, st), st,
             (date(st.year + (st.month == 12), st.month % 12 + 1, 1)
              if period == "month" else st + timedelta(weeks=1)))
            for st in starts]
    with db() as c:
        users = [dict(r) for r in c.execute("SELECT * FROM users ORDER BY id")]
        items = list_items(c)
        history = [dict(r) for r in c.execute("SELECT * FROM history ORDER BY id")]
    names = [u["name"] for u in users]
    meta = {u["name"]: {"role": u["role"], "active": bool(u["active"]),
                        "account": True} for u in users}
    def ensure(name):
        name = (name or "").strip() or "未记录"
        if name not in meta:
            meta[name] = {"role": "employee", "active": True, "account": False}
            names.append(name)
        return name
    for i in items:
        ensure(i.get("owner"))
    for h in history:
        ensure(h.get("operator"))
    transfer_re = re.compile(r"事项转移：(.+?) → (.+)")
    for h in history:
        m = transfer_re.search(h.get("node_change") or "")
        if m:
            ensure("" if m.group(1).strip() == "（无）" else m.group(1))
            ensure(m.group(2))
    if "未记录" in names:  # 未记录排最后
        names.remove("未记录"); names.append("未记录")
    blank = lambda: {"created": 0, "completed": 0, "updates": 0,
                     "transfer_in": 0, "transfer_out": 0}
    series = {n: [blank() for _ in span] for n in names}
    def bucket(d):
        if d is None:
            return None
        for idx, (_, st, en) in enumerate(span):
            if st <= d < en:
                return idx
        return None
    for i in items:
        owner = ensure(i.get("owner"))
        b = bucket(_date_of(i.get("shot_time")) or _date_of(i.get("last_update")))
        if b is not None:
            series[owner][b]["created"] += 1
        if i["ended"]:
            b = bucket(_date_of(i.get("last_update")))
            if b is not None:
                series[owner][b]["completed"] += 1
    for h in history:
        b = bucket(_date_of(h.get("time")))
        if b is None:
            continue
        change = h.get("node_change") or ""
        m = transfer_re.search(change)
        if m:
            frm = ensure("" if m.group(1).strip() == "（无）" else m.group(1))
            to = ensure(m.group(2))
            series[to][b]["transfer_in"] += 1
            series[frm][b]["transfer_out"] += 1
        elif change.startswith("新建"):
            continue
        else:
            series[ensure(h.get("operator"))][b]["updates"] += 1
    employees = []
    for n in names:
        mine = [i for i in items if ensure(i.get("owner")) == n]
        active = [i for i in mine if not i["ended"]]
        cur = series[n][-1]
        employees.append({
            "name": n, **meta[n], **cur,
            "processed": cur["created"] + cur["completed"] + cur["updates"],
            "active": len(active),
            "stale": sum(1 for i in active if i["days"] is not None and i["days"] >= 3),
            "pending": sum(1 for i in active
                           if i["confidence"] in ("待确认", "待分类")),
            "series": series[n]})
    return {"period": period, "offset": offset,
            "periods": [{"label": lb, "start": st.isoformat(),
                         "end": (en - timedelta(days=1)).isoformat()}
                        for lb, st, en in span],
            "current_label": span[-1][0], "employees": employees,
            "notes": "新建按截图时间（空时用最后更新）；完成按强制结束且最后更新在周期内；"
                     "节点更新按历史记录操作人（新建/转移不重复计）；"
                     "转移含审批转移与离职交接；当前在办/停滞/待确认为当前快照；"
                     "无操作人/无负责人归「未记录」。"}


# ---------- Excel 导入 / 导出 ----------

def import_excel(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    if "事项台账" not in wb.sheetnames:
        raise ValueError("找不到「事项台账」工作表")
    ws = wb["事项台账"]
    header = [str(c.value or "").strip() for c in ws[1]]
    col_idx = {FIELD_OF[h]: i for i, h in enumerate(header) if h in FIELD_OF}
    items = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not any(v is not None and str(v).strip() for v in row):
            continue
        rec = {f: "" for f in FIELDS}
        for f, i in col_idx.items():
            v = row[i] if i < len(row) else None
            rec[f] = parse_dt(v) if f in ("shot_time", "last_update") else ("" if v is None else str(v).strip())
        rec["force_end"] = "结束" if rec["force_end"] == "结束" else ""
        items.append(rec)
    history = []
    if "历史记录" in wb.sheetnames:
        hs = wb["历史记录"]
        hheader = [str(c.value or "").strip() for c in hs[1]]
        hmap = dict(zip(HISTORY_COLS, HISTORY_FIELDS))
        hidx = {hmap[h]: i for i, h in enumerate(hheader) if h in hmap}
        for row in hs.iter_rows(min_row=2, values_only=True):
            if not any(v is not None and str(v).strip() for v in row):
                continue
            rec = {f: "" for f in HISTORY_FIELDS}
            for f, i in hidx.items():
                v = row[i] if i < len(row) else None
                rec[f] = parse_dt(v) if f == "time" else ("" if v is None else str(v).strip())
            history.append(rec)
    subjects = list(DEFAULT_SUBJECTS)
    if "字典" in wb.sheetnames:
        found = [str(r[1]).strip() for r in wb["字典"].iter_rows(min_row=2, values_only=True)
                 if r and str(r[0] or "").strip() == "主体" and r[1]]
        if found:
            subjects = found
    backup = backup_db("before-import")
    with db() as c:
        c.execute("DELETE FROM items"); c.execute("DELETE FROM history")
        for n, rec in enumerate(items):
            c.execute("INSERT INTO items(sort_order,%s) VALUES(%s)"
                      % (",".join(FIELDS), ",".join("?" * (len(FIELDS) + 1))),
                      [n] + [rec[f] for f in FIELDS])
        for rec in history:
            c.execute("INSERT INTO history(%s) VALUES(%s)"
                      % (",".join(HISTORY_FIELDS), ",".join("?" * len(HISTORY_FIELDS))),
                      [rec[f] for f in HISTORY_FIELDS])
        c.execute("INSERT OR REPLACE INTO meta(key,value) VALUES('subjects',?)",
                  (json.dumps(subjects, ensure_ascii=False),))
    auto = make_auto_backup("import")
    return {"items": len(items), "ended": sum(1 for i in items if i["force_end"] == "结束"),
            "history": len(history), "subjects": subjects, "backup": backup,
            "auto_backup": auto}


def export_excel(path, user=None):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.worksheet.datavalidation import DataValidation
    with db() as c:
        items = visible_items(list_items(c), user)
        subjects = get_subjects(c)
        if not is_admin(user) and user is not None:
            keep = {i["subject"] for i in items} | set(user.get("subjects") or [])
            subjects = [x for x in subjects if x in keep]
        history = [dict(r) for r in c.execute("SELECT * FROM history ORDER BY id")]
        if not is_admin(user) and user is not None:
            ids = {i["item_id"] for i in items}
            history = [h for h in history
                       if h["operator"] == user["name"] or h["item_id"] in ids]
    wb = openpyxl.Workbook()
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="4472C4")
    widths = [10, 10, 34, 12, 44, 16, 30, 17, 10, 10, 10, 26, 10, 50, 17, 44]
    order = ["item_id","subject","title","category","node","waiting","next_step","shot_time",
             None,"force_end","owner","source_group","confidence","evidence","last_update","note"]

    def write_data_sheet(ws, rows):
        ws.append(COLUMNS)
        for cell in ws[1]:
            cell.font = header_font; cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for r_i, item in enumerate(rows, start=2):
            values = []
            for f in order:
                if f is None:
                    values.append(f'=IF(H{r_i}="","",TODAY()-INT(H{r_i}))')
                elif f in ("shot_time", "last_update"):
                    s = parse_dt(item[f])
                    try:
                        values.append(datetime.strptime(s, "%Y-%m-%d %H:%M") if len(s) > 10
                                      else datetime.strptime(s, "%Y-%m-%d"))
                    except ValueError:
                        values.append(s)
                else:
                    values.append(item[f])
            ws.append(values)
            if item["ended"]:
                ws.row_dimensions[r_i].outlineLevel = 1
            for cell in ws[r_i]:
                cell.alignment = Alignment(vertical="center", wrap_text=True)
            ws.cell(row=r_i, column=8).number_format = "yyyy-mm-dd hh:mm"
            ws.cell(row=r_i, column=15).number_format = "yyyy-mm-dd hh:mm"
        last = max(len(rows) + 1, 2)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:P{last}"
        ws.sheet_properties.outlinePr.summaryBelow = False
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
        ws.conditional_formatting.add(f"C2:C{last + 50}", FormulaRule(
            formula=['$J2="结束"'], fill=PatternFill("solid", fgColor="C6EFCE"),
            font=Font(color="006100")))
        dv_end = DataValidation(type="list", formula1='"结束"', allow_blank=True)
        dv_cat = DataValidation(type="list", formula1='"' + ",".join(CATEGORIES) + '"', allow_blank=True)
        dv_conf = DataValidation(type="list", formula1='"' + ",".join(CONFIDENCES) + '"', allow_blank=True)
        for dv, col in ((dv_end, "J"), (dv_cat, "D"), (dv_conf, "M")):
            ws.add_data_validation(dv); dv.add(f"{col}2:{col}{last + 50}")

    ws = wb.active; ws.title = "事项台账"
    write_data_sheet(ws, items)
    for s in subjects:
        write_data_sheet(wb.create_sheet(s[:31]), [i for i in items if i["subject"] == s])
    hs = wb.create_sheet("历史记录")
    hs.append(HISTORY_COLS)
    for cell in hs[1]:
        cell.font = header_font; cell.fill = header_fill
    for h in history:
        hs.append([h[f] for f in HISTORY_FIELDS])
    hs.freeze_panes = "A2"
    hs.auto_filter.ref = f"A1:F{max(len(history) + 1, 2)}"
    for i, w in enumerate([17, 10, 44, 50, 12, 26], start=1):
        hs.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ds = wb.create_sheet("字典")
    ds.append(["字段", "取值", "说明"])
    for cell in ds[1]:
        cell.font = header_font; cell.fill = header_fill
    for cat in CATEGORIES: ds.append(["分类", cat, ""])
    for conf in CONFIDENCES: ds.append(["置信状态", conf, ""])
    for s in subjects: ds.append(["主体", s, ""])
    ds.append(["强制结束", "结束", "留空＝在办；填「结束」＝完结＝事项列标绿＝折叠收起＝不再催办"])
    ds.freeze_panes = "A2"
    for i, w in enumerate([12, 16, 70], start=1):
        ds.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    rs = wb.create_sheet("规则说明")
    rs.append(["序号", "规则内容"])
    for cell in rs[1]:
        cell.font = header_font; cell.fill = header_fill
    for i, rule in enumerate(RULES, start=1):
        rs.append([i, rule])
    rs.freeze_panes = "A2"
    rs.column_dimensions["A"].width = 8
    rs.column_dimensions["B"].width = 110
    for row in rs.iter_rows(min_row=2):
        row[1].alignment = Alignment(wrap_text=True, vertical="center")
    wb.save(path)
    return {"items": len(items), "sheets": wb.sheetnames}


TEMPLATE_FIELD_GUIDE = [
    ("事项ID", "只填项目编号（如 1001），逐行重复填、不合并单元格、不带分类后缀；无编号留空，置信状态标「待分类」，不要猜。"),
    ("主体", "从下拉选所属主体；没有的先在设置里新增主体，再回来选。"),
    ("事项", "一句话写清这件事，如「1001项目劳务明细审核」；同一编号下不同事项分行。"),
    ("分类", "从下拉字典选，按实际动作判不按文件类型；劳务与会务分行；同笔到款+开票合并一行选「到款开票」。"),
    ("当前节点", "写最新进展和卡在哪，如「材料已提交，对方回复收到，待审核」；节点以最新消息为准。"),
    ("等谁", "填群消息里实际点名的人；球在自己这边填「我方」。"),
    ("下一步", "可留空；写下一步要催/要做的事。"),
    ("截图时间", "填最新消息的日期时间，格式 2026-12-31 09:30；已过天数会按它自动算。"),
    ("已过天数", "不用填，公式自动算（今天－截图时间）。"),
    ("强制结束", "在办留空；完结才填「结束」。劳务事项没有付款回单不算完结。"),
    ("负责人", "填跟进这件事的人姓名。"),
    ("来源群", "填微信群名，方便回头查原文。"),
    ("置信状态", "新整理的一律「待确认」，核对无误改「已确认」；拿不准标「待分类」。"),
    ("依据原话", "摘录群里关键原话（谁说的、说了什么），不要整段复制聊天记录。"),
    ("最后更新", "填最后一次更新的日期时间，可与截图时间相同。"),
    ("备注", "填微信截图识别原文摘录；银行账号、税号、身份证号不要写入。"),
]


def template_excel(path):
    """生成空白规范模板：表头/字典下拉/示例行/填写说明，不含真实数据。"""
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.worksheet.datavalidation import DataValidation
    with db() as c:
        subjects = get_subjects(c)
    wb = openpyxl.Workbook()
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="4472C4")
    example_fill = PatternFill("solid", fgColor="FFF2CC")
    widths = [10, 10, 34, 12, 44, 16, 30, 17, 10, 10, 10, 26, 10, 50, 17, 44]
    ws = wb.active; ws.title = "事项台账"
    ws.append(COLUMNS)
    for cell in ws[1]:
        cell.font = header_font; cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
    examples = [
        ["1001", subjects[0] if subjects else "示例主体", "1001项目劳务明细审核", "劳务支付",
         "材料已提交，对方回复收到，待审核支付，未见付款回单", "李老师", "催审核并索取支付回单",
         "2026-12-31 09:30", None, "", "张三", "示例项目对接群", "待确认",
         "李老师「收到，审核后支付」", "2026-12-31 09:30", "李老师「收到，审核后支付」（示例行，导入前删除）"],
        ["1002", subjects[0] if subjects else "示例主体", "1002项目到款开票", "到款开票",
         "已到款并开票，发票已发送对方", "我方", "",
         "2026-12-30 16:00", None, "结束", "张三", "示例项目对接群", "已确认",
         "我方「发票已开，请查收」", "2026-12-30 16:00", "我方「发票已开，请查收」（示例行，导入前删除）"],
    ]
    for r_i, row in enumerate(examples, start=2):
        row[8] = f'=IF(H{r_i}="","",TODAY()-INT(H{r_i}))'
        ws.append(row)
        for cell in ws[r_i]:
            cell.fill = example_fill
            cell.alignment = Alignment(vertical="center", wrap_text=True)
    for r_i in range(4, 204):  # 预填已过天数公式，填了截图时间自动算
        ws.cell(row=r_i, column=9).value = f'=IF(H{r_i}="","",TODAY()-INT(H{r_i}))'
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A1:P203"
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    dvs = [(DataValidation(type="list", formula1='"' + ",".join(subjects) + '"',
                           allow_blank=True), "B"),
           (DataValidation(type="list", formula1='"' + ",".join(CATEGORIES) + '"',
                           allow_blank=True), "D"),
           (DataValidation(type="list", formula1='"结束"', allow_blank=True), "J"),
           (DataValidation(type="list", formula1='"' + ",".join(CONFIDENCES) + '"',
                           allow_blank=True), "M")]
    for dv, col in dvs:
        ws.add_data_validation(dv); dv.add(f"{col}2:{col}203")
    gs = wb.create_sheet("填写说明")
    gs.append(["列名", "怎么填"])
    for cell in gs[1]:
        cell.font = header_font; cell.fill = header_fill
    gs.append(["先看这里", "黄色两行是示例，导入前删除。一行一件事；同一编号下劳务/会务/协议等不同事项分行。"
               "整理完保存后，在工具顶部点「导入 Excel 台账」选这个文件（会替换当前台账，导入前自动备份）。"])
    for name, guide in TEMPLATE_FIELD_GUIDE:
        gs.append([name, guide])
    gs.freeze_panes = "A2"
    gs.column_dimensions["A"].width = 16
    gs.column_dimensions["B"].width = 105
    for row in gs.iter_rows(min_row=2):
        row[1].alignment = Alignment(wrap_text=True, vertical="center")
        gs.row_dimensions[row[0].row].height = 30
    ds = wb.create_sheet("字典")
    ds.append(["字段", "取值", "说明"])
    for cell in ds[1]:
        cell.font = header_font; cell.fill = header_fill
    for cat in CATEGORIES: ds.append(["分类", cat, ""])
    for conf in CONFIDENCES: ds.append(["置信状态", conf, ""])
    for subj in subjects: ds.append(["主体", subj, ""])
    ds.append(["强制结束", "结束", "留空＝在办；填「结束」＝完结"])
    ds.freeze_panes = "A2"
    for i, w in enumerate([12, 16, 70], start=1):
        ds.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    hs = wb.create_sheet("历史记录")
    hs.append(HISTORY_COLS)
    for cell in hs[1]:
        cell.font = header_font; cell.fill = header_fill
    hs.freeze_panes = "A2"
    wb.save(path)
    return {"sheets": wb.sheetnames, "subjects": subjects}



# ---------- 提案导入 / 校验 ----------

def match_item(c, rec):
    rows = c.execute("SELECT * FROM items WHERE item_id=? AND title=?",
                     (rec.get("item_id", ""), rec.get("title", ""))).fetchall()
    return rows[0] if rows else None


def merge_note(existing, incoming, evidence):
    """备注=截图识别原文：已有备注不覆盖，新备注/依据原话未包含才追加。"""
    parts = []
    for x in (existing, incoming, evidence):
        x = str(x or "").strip()
        if x and not any(x in p for p in parts):
            parts.append(x)
    return "；".join(parts)


def preview_proposals(proposals, user=None):
    out = []
    with db() as c:
        for p in proposals:
            rec = normalize_input(p)
            action = str(p.get("action", "")).strip().lower()
            hit = match_item(c, rec)
            rec["note"] = merge_note(hit["note"] if hit else "",
                                     rec.get("note", ""), rec.get("evidence", ""))
            kind = "update" if hit else "create"
            warn = ""
            if action == "update" and not hit:
                warn = "声明 update 但未匹配到已有行，将新建"
            if action == "create" and hit:
                warn = "声明 create 但已有同事项ID+事项行，将更新"
            if rec.get("category") and rec["category"] not in CATEGORIES:
                warn = (warn + "；" if warn else "") + "分类不在字典"
            if hit and user is not None and not can_edit(dict(hit), user):
                warn = (warn + "；" if warn else "") + "这是他人的事项，你不能更新，落账将跳过"
            out.append({"kind": kind, "warn": warn, "record": rec,
                        "existing_id": hit["id"] if hit else None,
                        "existing_node": hit["node"] if hit else ""})
    return out


def apply_proposals(proposals, selected, user=None):
    backup = backup_db("before-proposals")
    created = updated = skipped = 0
    operator = user["name"] if user else "Marvis提案"
    with db() as c:
        max_order = c.execute("SELECT COALESCE(MAX(sort_order),0) m FROM items").fetchone()["m"]
        for i, p in enumerate(proposals):
            if selected is not None and i not in selected:
                continue
            rec = normalize_input(p)
            hit = match_item(c, rec)
            if hit and user is not None and not can_edit(dict(hit), user):
                skipped += 1
                continue
            rec["note"] = merge_note(hit["note"] if hit else "",
                                     rec.get("note", ""), rec.get("evidence", ""))
            if hit:
                old_node = hit["node"] or ""
                changes = {f: v for f, v in rec.items() if v != ""}
                # 强制结束允许显式清空：提案里出现该键才覆盖
                if "force_end" in rec:
                    changes["force_end"] = rec["force_end"]
                changes.setdefault("last_update", datetime.now().strftime("%Y-%m-%d %H:%M"))
                if changes:
                    c.execute("UPDATE items SET %s WHERE id=?"
                              % ", ".join(f"{f}=?" for f in changes),
                              list(changes.values()) + [hit["id"]])
                add_history(c, rec.get("item_id", hit["item_id"]),
                            f"{old_node} → {changes.get('node', old_node)}",
                            rec.get("evidence", ""), operator,
                            rec.get("source_group", hit["source_group"] or ""))
                updated += 1
            else:
                max_order += 1
                if user is not None and not is_admin(user):
                    rec["owner"] = user["name"]
                elif user is not None and not rec.get("owner"):
                    rec["owner"] = user["name"]
                rec.setdefault("confidence", "待确认")
                rec.setdefault("last_update", datetime.now().strftime("%Y-%m-%d %H:%M"))
                full = {f: rec.get(f, "") for f in FIELDS}
                c.execute("INSERT INTO items(sort_order,%s) VALUES(%s)"
                          % (",".join(FIELDS), ",".join("?" * (len(FIELDS) + 1))),
                          [max_order] + [full[f] for f in FIELDS])
                add_history(c, full["item_id"], f"新建：{full['node']}", full["evidence"],
                            operator, full["source_group"])
                created += 1
    auto = make_auto_backup("proposals") if (created or updated) else None
    return {"created": created, "updated": updated, "skipped": skipped, "backup": backup,
            "auto_backup": auto}


def validate(user=None):
    issues, pending, stale = [], [], []
    with db() as c:
        items = visible_items(list_items(c), user)
    seen = {}
    for it in items:
        label = f"{it['item_id'] or '(无编号)'} {it['title']}"
        if it["category"] and it["category"] not in CATEGORIES:
            issues.append({"type": "分类不在字典", "item": label, "detail": it["category"]})
        if it["confidence"] and it["confidence"] not in CONFIDENCES:
            issues.append({"type": "置信不在字典", "item": label, "detail": it["confidence"]})
        if it["shot_time"] and days_passed(it["shot_time"]) is None:
            issues.append({"type": "截图时间为文本/不可解析", "item": label, "detail": it["shot_time"]})
        key = (it["item_id"], it["title"])
        if key in seen:
            issues.append({"type": "重复行(事项ID+事项)", "item": label, "detail": f"与第{seen[key]}行重复"})
        else:
            seen[key] = it["id"]
        if not it["ended"] and it["confidence"] in ("待确认", "待分类"):
            pending.append({"item": label, "confidence": it["confidence"], "waiting": it["waiting"]})
        if not it["ended"] and it["days"] is not None and it["days"] >= 3:
            stale.append({"item": label, "days": it["days"], "waiting": it["waiting"],
                          "next_step": it["next_step"]})
    stale.sort(key=lambda x: -x["days"])
    return {"issues": issues, "pending": pending, "stale": stale,
            "total": len(items), "ended": sum(1 for i in items if i["ended"])}


# ---------- 数据引入（截图收件箱） ----------

def safe_inbox_name(name):
    name = Path(unquote(str(name or ""))).name
    return name if name and Path(name).suffix.lower() in IMG_EXTS else None


def save_inbox_image(raw, orig_name=""):
    DONE_DIR.mkdir(parents=True, exist_ok=True)
    ext = Path(orig_name or "").suffix.lower()
    if ext not in IMG_EXTS:
        ext = ".png"
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    n = 1
    while True:
        name = f"{stamp}-{n:02d}{ext}"
        if not (INBOX_DIR / name).exists() and not (DONE_DIR / name).exists():
            break
        n += 1
    (INBOX_DIR / name).write_bytes(raw)
    return name


def list_inbox():
    DONE_DIR.mkdir(parents=True, exist_ok=True)
    pending = []
    for p in sorted(INBOX_DIR.iterdir()):
        if p.is_file() and p.suffix.lower() in IMG_EXTS:
            pending.append({"name": p.name, "path": str(p), "size": p.stat().st_size,
                            "mtime": datetime.fromtimestamp(p.stat().st_mtime)
                                     .strftime("%Y-%m-%d %H:%M")})
    done = [p.name for p in DONE_DIR.iterdir()
            if p.is_file() and p.suffix.lower() in IMG_EXTS]
    return {"pending": pending, "done_count": len(done),
            "ocr_available": bool(shutil.which("tesseract"))}


def move_inbox_done(names):
    DONE_DIR.mkdir(parents=True, exist_ok=True)
    moved = []
    for raw in names or []:
        name = safe_inbox_name(raw)
        if name and (INBOX_DIR / name).exists():
            shutil.move(str(INBOX_DIR / name), str(DONE_DIR / name))
            moved.append(name)
    return moved


def delete_inbox(names):
    deleted = []
    for raw in names or []:
        name = safe_inbox_name(raw)
        if name and (INBOX_DIR / name).exists():
            (INBOX_DIR / name).unlink()
            deleted.append(name)
    return deleted


def build_task(names, text=""):
    paths = []
    for raw in names or []:
        name = safe_inbox_name(raw)
        if name and (INBOX_DIR / name).exists():
            paths.append(str((INBOX_DIR / name).resolve()))
    lines = [
        "你是我的项目进度助手。只输出提案 JSON，不读写任何 Excel/台账文件，不改规则和格式。",
        "",
    ]
    if paths:
        lines.append("请识别以下微信群截图文件（按顺序逐张看）：")
        lines += [f"{i}. {p}" for i, p in enumerate(paths, 1)]
        lines.append("")
    if text.strip():
        lines += ["以下是聊天文字记录：", text.strip(), ""]
    lines += [
        "按判定口径理解后，输出一个 JSON 数组（不要解释文字，不要 markdown 代码块之外的多余内容）。",
        "",
        "每条提案字段（用中文列名）：",
        "- action：create（新事项）或 update（更新已有事项）",
        "- 事项ID：只用项目编号（如 1899），不带后缀；无编号留空，置信状态标「待分类」",
        "- 主体：从现有主体中选（按群和上下文判）：" + " / ".join(_prompt_subjects()),
        "- 事项：一句话事项名；更新时必须与台账已有事项名完全一致（按「事项ID+事项」匹配）",
        "- 分类：只能取 " + "、".join(CATEGORIES),
        "- 当前节点：最新状态一句话",
        "- 等谁：以群消息实际点名的人为准；球在我方填「我方」",
        "- 截图时间：消息日期时间，格式 2026-12-31 09:30",
        "- 强制结束：完结填「结束」，未完结填 \"\"（空字符串）",
        "- 负责人、来源群",
        "- 置信状态：新行一律「待确认」；拿不准标「待分类」并在备注说明疑问，不要猜",
        "- 依据原话：谁说的+时间+原话摘录（200 字内）",
        "- 备注：填微信截图识别原文（与依据原话同一摘录，200 字内）；附件名/单号可附在原文后",
        "",
        "判定口径：",
        "1. 分类按实际动作判，不按文件类型；劳务与会务分行；同笔到款+开票合并一行，分类「到款开票」。",
        "2. 劳务以付款回单完结，无回单未完结，不得标结束。",
        "3. 编号一致优先：回复文件编号与当前事项不同，不更新该行，按其编号新建或更新对应行。",
        "4. 我方回复「收到」即视为已收到；未回复但已截图，同样以截图为证视为已收到。节点以最新为准。",
        "5. 一条消息含多个可独立推进的子事项时拆成多条提案（判据：能否各自完结、是否等不同的人）。",
        "6. 银行账号、税号、身份证号不写入提案、不复述。",
        "7. 只读截图内容，不发消息、不点红包转账、不下载文件；我方消息在右、对接方在左。",
        "",
        '输出示例：[{"action":"update","事项ID":"1899","主体":"中卫","事项":"到款发票","分类":"到款开票","当前节点":"已到款（回单已发），开票已催","等谁":"李老师","截图时间":"2026-12-31 09:30","强制结束":"","负责人":"lsy","来源群":"中卫项目对接","置信状态":"待确认","依据原话":"我方 09:30「1899项目到款，请帮处理」","备注":"我方 09:30「1899项目到款，请帮处理」"}]',
    ]
    return {"task": "\n".join(lines), "paths": paths}


def ocr_inbox(name):
    exe = shutil.which("tesseract")
    if not exe:
        raise ValueError("本机未安装 tesseract")
    safe = safe_inbox_name(name)
    if not safe or not (INBOX_DIR / safe).exists():
        raise ValueError("截图不存在")
    r = subprocess.run([exe, str(INBOX_DIR / safe), "stdout", "-l", "chi_sim+eng"],
                       capture_output=True, text=True, timeout=60)
    if r.returncode != 0:  # 无中文包时退英文
        r = subprocess.run([exe, str(INBOX_DIR / safe), "stdout"],
                           capture_output=True, text=True, timeout=60)
    return {"name": safe, "text": r.stdout.strip()}


# ---------- AI 自动识别（DeepSeek，OpenAI 兼容） ----------

def _read_config_file(path):
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def _write_config_file(cfg):
    CONFIG_PATH.parent.mkdir(parents=True, exist_ok=True)
    CONFIG_PATH.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
    try:
        os.chmod(CONFIG_PATH, 0o600)
    except OSError:
        pass


def load_config():
    cfg = dict(AI_DEFAULTS)
    cfg["api_key"] = ""
    cfg["kuaidi_customer"] = ""
    cfg["kuaidi_key"] = ""
    cfg["materials_token"] = ""
    cfg["materials_repo"] = "lsy959697/progress-materials"
    cfg["update_url"] = os.environ.get("LEDGER_UPDATE_URL", DEFAULT_UPDATE_URL)
    data = _read_config_file(CONFIG_PATH)
    # 首次迁移：固定位置没 key、旧程序目录 config.json 有，则把旧配置迁到固定位置。
    # 之后更新/覆盖解压/换目录都不再丢 key；旧文件保留不删作兜底。
    if not str(data.get("api_key", "")).strip() and CONFIG_PATH != LEGACY_CONFIG_PATH:
        legacy = _read_config_file(LEGACY_CONFIG_PATH)
        if str(legacy.get("api_key", "")).strip():
            merged = dict(legacy)
            merged.update({k: v for k, v in data.items() if str(v).strip()})
            if not str(merged.get("api_key", "")).strip():
                merged["api_key"] = legacy["api_key"]
            try:
                _write_config_file(merged)
                data = merged
            except OSError:
                data = merged  # 写不进去也先用旧 key，本次运行不丢
    for k in ("api_key", "model", "base_url", "update_url", "kuaidi_customer", "kuaidi_key",
              "materials_token", "materials_repo"):
        if str(data.get(k, "")).strip():
            cfg[k] = str(data[k]).strip()
    return cfg


def save_config(api_key=None, model=None, base_url=None, clear_key=False, update_url=None,
                kuaidi_customer=None, kuaidi_key=None, clear_kuaidi=False,
                materials_token=None, materials_repo=None, clear_materials=False):
    cfg = load_config()
    if clear_key:
        cfg["api_key"] = ""
    elif api_key:
        cfg["api_key"] = api_key.strip()
    if model and model.strip():
        cfg["model"] = model.strip()
    if base_url and base_url.strip():
        cfg["base_url"] = base_url.strip().rstrip("/")
    if update_url is not None:
        cfg["update_url"] = update_url.strip()
    if clear_kuaidi:
        cfg["kuaidi_customer"] = ""
        cfg["kuaidi_key"] = ""
    if kuaidi_customer:
        cfg["kuaidi_customer"] = kuaidi_customer.strip()
    if kuaidi_key:
        cfg["kuaidi_key"] = kuaidi_key.strip()
    if clear_materials:
        cfg["materials_token"] = ""
    if materials_token:
        cfg["materials_token"] = materials_token.strip()
    if materials_repo and materials_repo.strip():
        cfg["materials_repo"] = materials_repo.strip().strip("/")
    _write_config_file(cfg)
    return cfg


def ai_config_public():
    cfg = load_config()
    key = cfg.get("api_key", "")
    return {"configured": bool(key), "key_tail": key[-4:] if key else "",
            "model": cfg["model"], "base_url": cfg["base_url"],
            "config_path": str(CONFIG_PATH),
            "update_url": cfg.get("update_url", DEFAULT_UPDATE_URL), "version": VERSION}



# ---------- 快递100 查询 ----------
# 官方实时查询 API 需企业版 customer + key（api.kuaidi100.com 文档）：
# POST https://poll.kuaidi100.com/poll/query.do，sign=MD5(param+key+customer) 大写；
# 智能识别 GET https://www.kuaidi100.com/autonumber/auto?num=&key= 返回 comCode；
# 顺丰/顺丰快运/中通 phone 必填（收寄件人手机号，可只传后四位）。
# 无 key 时不抓官网接口绕验证码，只给官网查询页兜底链接。
KUAIDI_COMPANIES = {
    "shunfeng": "顺丰速运", "zhongtong": "中通快递", "yuantong": "圆通速递",
    "yunda": "韵达快递", "shentong": "申通快递", "jtexpress": "极兔速递",
    "jd": "京东物流", "ems": "EMS", "youzhengguonei": "邮政包裹",
    "debangwuliu": "德邦快递", "kuayue": "跨越速运", "annengwuliu": "安能物流",
    "zhaijisong": "宅急送", "tiantian": "天天快递", "suning": "苏宁物流",
    "cainiao": "菜鸟速递", "fengwang": "丰网速运", "chinasf": "顺丰快运",
}
# 状态码按快递100官方实时查询文档（2026-12-05 更新）state 值表；
# 含 resultv2 高级状态值，接口不传 resultv2 时返回基础值。
KUAIDI_STATE = {"0": "在途", "1": "已揽收", "2": "疑难件", "3": "已签收",
                "4": "已退回", "5": "派送中", "6": "退回中", "7": "转投",
                "8": "清关中", "10": "待清关", "11": "清关中", "12": "已清关",
                "13": "清关异常", "14": "拒签",
                "101": "已下单", "102": "待揽收", "103": "已揽收",
                "201": "派送超时", "202": "长时间未更新", "203": "拒收待确认",
                "204": "派送异常", "205": "柜/驿站超时未取", "206": "无法联系收件人",
                "207": "超出派送范围", "208": "滞留网点", "209": "快件破损",
                "210": "已取消", "301": "本人签收", "302": "异常后签收",
                "303": "他人代签", "304": "柜/驿站签收", "401": "已取消",
                "501": "已投柜/驿站", "1001": "到达派送城市",
                "1002": "干线运输", "1003": "转寄"}
# 单号前缀本地猜测（仅无 key 兜底/识别失败时提示，以快递100识别为准）
KUAIDI_PREFIX = [("SF", "shunfeng"), ("YT", "yuantong"), ("YD", "yunda"),
                 ("JT", "jtexpress"), ("JD", "jd"), ("EMS", "ems"),
                 ("DB", "debangwuliu"), ("KY", "kuayue"), ("ZTO", "zhongtong"),
                 ("STO", "shentong"), ("ANE", "annengwuliu")]


def kuaidi_config_public():
    cfg = load_config()
    return {"configured": bool(cfg.get("kuaidi_customer") and cfg.get("kuaidi_key")),
            "customer_tail": (cfg.get("kuaidi_customer") or "")[-4:],
            "key_tail": (cfg.get("kuaidi_key") or "")[-4:],
            "config_path": str(CONFIG_PATH)}


def guess_kuaidi_com(num):
    up = str(num or "").strip().upper()
    for pre, com in KUAIDI_PREFIX:
        if up.startswith(pre):
            return com
    return ""


def kuaidi_fallback_url(num, com=""):
    url = "https://www.kuaidi100.com/chaxun?nu=" + quote(str(num).strip())
    if com:
        url += "&com=" + quote(com)
    return url


def parse_kuaidi_response(data, num="", com=""):
    """把快递100实时查询返回解析成前端结构；data 为官方 JSON dict。"""
    if not isinstance(data, dict):
        raise ValueError("快递100返回结构异常，请稍后重试")
    com = str(data.get("com") or com or "")
    tracks = []
    for t in data.get("data") or []:
        if isinstance(t, dict):
            tracks.append({"time": str(t.get("ftime") or t.get("time") or ""),
                           "context": str(t.get("context") or ""),
                           "status": str(t.get("status") or "")})
    state = str(data.get("state") or "")
    status_text = KUAIDI_STATE.get(state, "")
    if not status_text and tracks:
        status_text = tracks[0]["status"] or "运输中"
    if str(data.get("ischeck")) == "1" and not status_text:
        status_text = "已签收"
    return {"ok": True, "configured": True, "num": str(data.get("nu") or num),
            "com": com, "company": KUAIDI_COMPANIES.get(com, com or "未知公司"),
            "state": state, "status_text": status_text or "运输中",
            "latest": tracks[0] if tracks else None, "tracks": tracks,
            "message": str(data.get("message") or ""),
            "fallback_url": kuaidi_fallback_url(num, com)}


def _kuaidi_http(url, form=None, timeout=20):
    body = urlencode(form).encode() if form is not None else None
    req = urllib.request.Request(
        url, data=body, method="POST" if body is not None else "GET",
        headers={"Content-Type": "application/x-www-form-urlencoded",
                 "User-Agent": "ProgressLedger/1.8"})
    try:
        import certifi
        ctx = ssl.create_default_context(cafile=certifi.where())
    except Exception:
        ctx = ssl.create_default_context()
    try:
        with urllib.request.urlopen(req, timeout=timeout, context=ctx) as resp:
            return json.loads(resp.read().decode("utf-8", "ignore"))
    except urllib.error.URLError as e:
        if "CERTIFICATE_VERIFY_FAILED" not in str(getattr(e, "reason", e)):
            raise
        cmd = [shutil.which("curl") or shutil.which("curl.exe") or "curl",
               "-sS", "-m", str(timeout)]
        if body is not None:
            cmd += ["-X", "POST", "--data-binary", "@-"]
        cmd.append(url)
        r = subprocess.run(cmd, input=body, capture_output=True, timeout=timeout + 10)
        if r.returncode != 0:
            raise ValueError("连接快递100失败（证书校验）："
                             + r.stderr.decode(errors="ignore")[:200])
        return json.loads(r.stdout.decode("utf-8", "ignore"))


def query_express(num, phone="", com=""):
    num = re.sub(r"\s+", "", str(num or ""))
    if not re.fullmatch(r"[A-Za-z0-9\-]{6,40}", num):
        raise ValueError("单号格式不对：应为 6–40 位字母/数字")
    digits = re.sub(r"\D", "", str(phone or ""))
    phone_tail = digits[-4:] if len(digits) >= 4 else ""
    if digits and len(digits) < 4:
        raise ValueError("手机号至少填后四位")
    cfg = load_config()
    customer, key = cfg.get("kuaidi_customer", ""), cfg.get("kuaidi_key", "")
    com = str(com or "").strip().lower() or guess_kuaidi_com(num)
    if not (customer and key):
        return {"ok": False, "configured": False, "num": num, "com": com,
                "company": KUAIDI_COMPANIES.get(com, ""),
                "phone_tail": phone_tail,
                "fallback_url": kuaidi_fallback_url(num, com),
                "message": "还没配置快递100企业版 customer/key，无法在工具内自动查询；"
                           "点下方按钮打开快递100官网查询（顺丰等需填手机号后四位）。"
                           "配置后即可在工具内直接看状态和轨迹。"}
    # 自动识别快递公司（官方智能识别接口）
    auto_err = ""
    if not com:
        try:
            auto = _kuaidi_http("https://www.kuaidi100.com/autonumber/auto?"
                                + urlencode({"num": num, "key": key}))
            if isinstance(auto, list) and auto and isinstance(auto[0], dict):
                com = str(auto[0].get("comCode") or "").lower()
            elif isinstance(auto, dict) and auto.get("result") is False:
                # 官方错误形态 {result:false, returnCode:601, message:key过期}
                auto_err = str(auto.get("message") or "")
        except Exception:
            com = ""
    if not com:
        extra = f"（智能识别返回：{auto_err}，请检查快递100 key/额度）" if auto_err else ""
        raise ValueError(f"没识别出快递公司{extra}，请手动选择公司后重试")
    if com in ("shunfeng", "chinasf", "zhongtong") and not phone_tail:
        raise ValueError(f"{KUAIDI_COMPANIES.get(com, com)}查询必须填收/寄件人手机号（至少后四位）")
    param_obj = {"com": com, "num": num}
    if phone_tail:
        param_obj["phone"] = phone_tail
    param = json.dumps(param_obj, ensure_ascii=False, separators=(",", ":"))
    sign = hashlib.md5((param + key + customer).encode()).hexdigest().upper()
    try:
        data = _kuaidi_http("https://poll.kuaidi100.com/poll/query.do",
                            {"customer": customer, "sign": sign, "param": param})
    except ValueError:
        raise
    except Exception as e:
        raise ValueError(f"连接快递100失败（网络/超时）：{getattr(e, 'reason', e)}，"
                         "可点官网查询兜底")
    # 官方失败形态 {result:false, returnCode:"400", message:"授权信息错误"}（无 status 字段，
    # 2027-01-01 假 key 实测）；成功形态 status/returnCode=200 且带 data。
    if isinstance(data, dict) and not data.get("data") and (
            data.get("result") is False
            or str(data.get("returnCode") or data.get("status") or "") not in ("200", "1", "")):
        msg = str(data.get("message") or "查询失败")
        code = str(data.get("returnCode") or data.get("status") or "")
        hints = {"400": "（请检查快递100 customer/key 配置）",
                 "401": "（快递公司编码不对，请手动选择公司）",
                 "408": "（顺丰/中通请核对手机号后四位）",
                 "500": "（暂无物流信息，核对公司和单号，或稍后再查）",
                 "501": "（请求格式错误）",
                 "502": "（快递100服务器忙，稍后再查）",
                 "503": "（签名校验失败，请检查快递100 customer/key 配置）",
                 "504": "（查询太频繁，请降低频率后再查）",
                 "601": "（key 已过期或额度不足，请到快递100充值/续费）"}
        hint = hints.get(code, "")
        if not hint and ("验证码" in msg or "电话" in msg):
            hint = "（顺丰/中通请核对手机号后四位）"
        elif not hint and ("签名" in msg or "授权" in msg):
            hint = "（请检查快递100 customer/key 配置）"
        raise ValueError(f"快递100：{msg}{hint}。也可打开官网查询兜底")
    result = parse_kuaidi_response(data, num, com)
    result["phone_tail"] = phone_tail
    return result


def ledger_summary_for_ai(user=None):
    with db() as c:
        items = visible_items(list_items(c), user)
    lines = []
    for it in items[:300]:
        state = "已结束" if it["ended"] else "在办"
        lines.append(f"{it['item_id'] or '(无编号)'} | {it['subject']} | {it['title']} | "
                     f"{it['category']} | {state} | 当前节点：{it['node']}")
    return "\n".join(lines) if lines else "（台账暂无事项）"


def ai_system_prompt(user=None):
    return "\n".join([
        "你是我的项目进度助手。识别微信群截图/聊天文字，按判定口径输出提案 JSON 数组。",
        "只输出 JSON 数组，不要解释文字，不要 markdown 代码块。",
        "",
        "每条提案字段（用中文列名）：",
        "- action：create（新事项）或 update（更新已有事项）",
        "- 事项ID：只用项目编号（如 1899），不带后缀；无编号留空，置信状态标「待分类」",
        "- 主体：中卫 / 检验 / 益研（按群和上下文判）",
        "- 事项：一句话事项名；更新已有事项时必须与下方台账已有事项名完全一致（按「事项ID+事项」匹配），不要自创近义名",
        "- 分类：只能取 " + "、".join(CATEGORIES),
        "- 当前节点：最新状态一句话",
        "- 等谁：以群消息实际点名的人为准；球在我方填「我方」",
        "- 截图时间：消息日期时间，格式 2026-12-31 09:30；看不清日期用今天日期",
        "- 强制结束：完结填「结束」，未完结填 \"\"（空字符串）",
        "- 负责人、来源群",
        "- 置信状态：新行一律「待确认」；拿不准标「待分类」并在备注说明疑问，不要猜",
        "- 依据原话：谁说的+时间+原话摘录（200 字内）",
        "- 备注：填微信截图识别原文（与依据原话同一摘录，200 字内）；附件名/单号可附在原文后",
        "",
        "判定口径：",
        "1. 分类按实际动作判，不按文件类型；劳务与会务分行；同笔到款+开票合并一行，分类「到款开票」。",
        "2. 劳务以付款回单完结，无回单未完结，不得标结束。",
        "3. 编号一致优先：回复文件编号与当前事项不同，不更新该行，按其编号新建或更新对应行。",
        "4. 我方回复「收到」即视为已收到；未回复但已截图，同样以截图为证视为已收到。节点以最新为准。",
        "5. 一条消息含多个可独立推进的子事项时拆成多条提案（判据：能否各自完结、是否等不同的人）。",
        "6. 银行账号、税号、身份证号不写入提案、不复述。",
        "7. 我方消息在右、对接方在左；只读截图内容。",
        "8. 先对照下方现有台账摘要：同一事项已有行就 action=update 并沿用原事项名，避免重复建行；确属新事项才 create。",
        "",
        "现有台账摘要（事项ID | 主体 | 事项 | 分类 | 状态 | 当前节点）：",
        ledger_summary_for_ai(user),
    ])


def _prompt_subjects():
    try:
        with db() as c:
            return get_subjects(c)
    except Exception:
        return list(DEFAULT_SUBJECTS)


def parse_ai_proposals(content):
    s = str(content or "").strip()
    s = re.sub(r"^```(?:json)?\s*|\s*```$", "", s, flags=re.I)
    start, end = s.find("["), s.rfind("]")
    if start < 0 or end <= start:
        raise ValueError("模型返回的不是 JSON 数组，请重试或改用手动任务单方式")
    try:
        data = json.loads(s[start:end + 1])
    except ValueError:
        raise ValueError("模型返回的 JSON 解析失败，请重试或改用手动任务单方式")
    if not isinstance(data, list) or not all(isinstance(x, dict) for x in data):
        raise ValueError("模型返回的不是提案数组，请重试或改用手动任务单方式")
    return data


def ai_recognize(names, text="", user=None):
    cfg = load_config()
    if not cfg.get("api_key"):
        raise ValueError("还没配置 DeepSeek API key：先在「AI 自动识别」设置里填入并保存，或用下方手动任务单方式")
    names = [safe_inbox_name(n) for n in (names or [])]
    names = [n for n in names if n and (INBOX_DIR / n).exists()]
    if not names and not str(text or "").strip():
        raise ValueError("先放入截图或粘贴聊天文字")
    if len(names) > AI_MAX_IMAGES:
        raise ValueError(f"一次最多识别 {AI_MAX_IMAGES} 张截图，请分批勾选")
    content = []
    for name in names:
        p = INBOX_DIR / name
        size = p.stat().st_size
        if size > AI_MAX_IMAGE_BYTES:
            raise ValueError(f"截图 {name} 太大（{size // 1024 // 1024}MB，限 10MB），请压缩或裁剪后再识别")
        mime = mimetypes.guess_type(name)[0] or "image/png"
        b64 = base64.b64encode(p.read_bytes()).decode()
        content.append({"type": "image_url",
                        "image_url": {"url": f"data:{mime};base64,{b64}"}})
    user_text = "请识别以上截图，按判定口径输出提案 JSON 数组。"
    if str(text or "").strip():
        user_text += "\n\n另有聊天文字记录：\n" + str(text).strip()
    content.append({"type": "text", "text": user_text})
    payload = {"model": cfg["model"], "temperature": 0.1,
               "messages": [{"role": "system", "content": ai_system_prompt(user)},
                            {"role": "user", "content": content}]}
    url = cfg["base_url"].rstrip("/") + "/chat/completions"
    req = urllib.request.Request(
        url, data=json.dumps(payload).encode(),
        headers={"Content-Type": "application/json",
                 "Authorization": "Bearer " + cfg["api_key"]}, method="POST")
    try:
        try:
            import certifi
            ctx = ssl.create_default_context(cafile=certifi.where())
        except Exception:
            ctx = ssl.create_default_context()
        try:
            with urllib.request.urlopen(req, timeout=120, context=ctx) as resp:
                data = json.loads(resp.read().decode())
        except urllib.error.URLError as e:
            if "CERTIFICATE_VERIFY_FAILED" not in str(getattr(e, "reason", e)):
                raise
            # 公司网络可能有代理证书：改用系统 curl（走系统钥匙串信任）
            r = subprocess.run([shutil.which("curl") or shutil.which("curl.exe") or "curl", "-sS", "-m", "120", "-X", "POST", url,
                                "-H", "Content-Type: application/json",
                                "-H", "Authorization: Bearer " + cfg["api_key"],
                                "--data-binary", "@-"],
                               input=json.dumps(payload).encode(),
                               capture_output=True, timeout=130)
            if r.returncode != 0:
                raise ValueError("连接 DeepSeek 失败（证书校验）：公司网络代理证书不被 Python 信任，系统 curl 也失败："
                                 + r.stderr.decode(errors="ignore")[:200])
            data = json.loads(r.stdout.decode())
            if isinstance(data.get("error"), dict):
                msg = str(data["error"].get("message") or "")[:200]
                raise ValueError(f"DeepSeek 接口报错：{msg or '请检查 API key 后重试'}")
    except urllib.error.HTTPError as e:
        detail = ""
        try:
            err = json.loads(e.read().decode())
            detail = str((err.get("error") or {}).get("message") or "")[:200]
        except Exception:
            pass
        if e.code in (401, 403):
            raise ValueError(f"DeepSeek 鉴权失败（{e.code}）：API key 无效或无权限，请检查设置。{detail}")
        raise ValueError(f"DeepSeek 接口报错（{e.code}）：{detail or '请稍后重试，或改用手动任务单方式'}")
    except (urllib.error.URLError, TimeoutError, OSError) as e:
        raise ValueError(f"连接 DeepSeek 失败（网络/超时）：{getattr(e, 'reason', e)}。请检查网络后重试，或改用手动任务单方式")
    try:
        answer = data["choices"][0]["message"]["content"]
    except (KeyError, IndexError, TypeError):
        raise ValueError("DeepSeek 返回结构异常，请重试或改用手动任务单方式")
    proposals = parse_ai_proposals(answer)
    return {"proposals": proposals, "preview": preview_proposals(proposals, user),
            "model": cfg["model"], "usage": data.get("usage") or {}}



# ---------- 工具内一键更新 ----------

def _ver_tuple(v):
    parts = []
    for x in str(v or "").strip().lstrip("v").split("."):
        digits = "".join(ch for ch in x if ch.isdigit())
        parts.append(int(digits) if digits else 0)
    return tuple(parts) or (0,)


def _check_update_url(url):
    u = urlparse(str(url or "").strip())
    if u.scheme == "https" and u.netloc:
        return str(url).strip()
    if u.scheme == "http" and u.hostname in ("127.0.0.1", "localhost"):
        return str(url).strip()  # 本地测试源例外
    raise ValueError("更新源必须是 https 地址（本地测试可用 http://127.0.0.1）")


def fetch_bytes(url, timeout=60):
    """下载字节：certifi 证书优先，公司网络自签证书时 curl 兜底（走系统钥匙串）。"""
    url = _check_update_url(url)
    req = urllib.request.Request(url, headers={"User-Agent": "Ledger/" + VERSION})
    try:
        import certifi
        ctx = ssl.create_default_context(cafile=certifi.where())
    except Exception:
        ctx = ssl.create_default_context()
    try:
        with urllib.request.urlopen(req, timeout=timeout, context=ctx) as resp:
            return resp.read()
    except urllib.error.URLError as e:
        if "CERTIFICATE_VERIFY_FAILED" not in str(getattr(e, "reason", e)):
            raise ValueError(f"连接更新源失败：{getattr(e, 'reason', e)}")
        r = subprocess.run([shutil.which("curl") or shutil.which("curl.exe") or "curl", "-fsSL", "-m", str(timeout), url],
                           capture_output=True, timeout=timeout + 10)
        if r.returncode != 0:
            raise ValueError("连接更新源失败（证书校验）：系统 curl 也失败："
                             + r.stderr.decode(errors="ignore")[:200])
        return r.stdout


def check_update():
    cfg = load_config()
    url = _check_update_url(cfg.get("update_url") or DEFAULT_UPDATE_URL)
    try:
        manifest = json.loads(fetch_bytes(url, timeout=20).decode("utf-8"))
    except ValueError as e:
        if "更新源" in str(e) or "https" in str(e):
            raise
        raise ValueError(f"更新源返回的不是有效 version.json：{e}")
    latest = str(manifest.get("version") or "").strip()
    zip_url = str(manifest.get("zip_url") or "").strip()
    if not latest or not zip_url:
        raise ValueError("更新源 version.json 缺 version 或 zip_url 字段")
    _check_update_url(zip_url)
    return {"current": VERSION, "latest": latest,
            "has_update": _ver_tuple(latest) > _ver_tuple(VERSION),
            "zip_url": zip_url, "notes": str(manifest.get("notes") or ""),
            "update_url": url}


def _zip_program_files(data):
    """校验更新包并返回 {相对路径: 字节}。拦截路径穿越与运行数据文件。"""
    try:
        zf = zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile:
        raise ValueError("下载到的不是有效 zip 更新包，已中止（未改动任何文件）")
    names = [n for n in zf.namelist() if n and not n.endswith("/")]
    # 去掉统一顶层目录（如 web-ledger/）
    tops = {n.split("/")[0] for n in names if "/" in n}
    prefix = ""
    if len(tops) == 1 and all(n.startswith(list(tops)[0] + "/") for n in names):
        prefix = list(tops)[0] + "/"
    files = {}
    for n in names:
        rel = n[len(prefix):] if prefix else n
        parts = rel.split("/")
        if not rel or rel.startswith("/") or ".." in parts or "\\" in rel:
            raise ValueError(f"更新包含不安全路径 {n}，已中止")
        if parts[0] in RUNTIME_SKIP:
            continue  # 数据/key/截图永不被更新包覆盖
        files[rel] = zf.read(n)
    if "server.py" not in files or "index.html" not in files:
        raise ValueError("更新包缺 server.py/index.html，已中止（未改动任何文件）")
    m = re.search(rb'VERSION\s*=\s*"([0-9][^"]*)"', files["server.py"])
    if not m:
        raise ValueError("更新包 server.py 里找不到版本号，已中止")
    new_ver = m.group(1).decode()
    if _ver_tuple(new_ver) <= _ver_tuple(VERSION):
        raise ValueError(f"更新包版本 v{new_ver} 不高于当前 v{VERSION}，已中止")
    return files, new_ver


def _backup_program_files(target=None):
    target = Path(target) if target else update_target()
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    dest = BACKUP_DIR / f"update-{VERSION}-{stamp}"
    dest.mkdir(parents=True, exist_ok=True)
    if not target.exists():
        return dest
    for item in target.iterdir():
        if item.name in RUNTIME_SKIP:
            continue
        if item.is_dir():
            shutil.copytree(item, dest / item.name, dirs_exist_ok=True)
        else:
            shutil.copy2(item, dest / item.name)
    return dest


def _restore_program_files(backup_dir, target_dir=None):
    target_dir = Path(target_dir) if target_dir else update_target()
    target_dir.mkdir(parents=True, exist_ok=True)
    for item in backup_dir.iterdir():
        target = target_dir / item.name
        if item.is_dir():
            if target.exists():
                shutil.rmtree(target)
            shutil.copytree(item, target)
        else:
            shutil.copy2(item, target)
    fix_script_permissions(target_dir)  # 回滚后同样恢复脚本执行位


def normalize_script_newlines(rel, content):
    """更新覆盖脚本时按平台修换行：.bat 必须 CRLF（LF 在 cmd 下会乱行），
    .command/.sh 必须 LF（CRLF 在 bash 下报错）。"""
    low = rel.lower()
    if low.endswith(".bat"):
        return content.replace(b"\r\n", b"\n").replace(b"\n", b"\r\n")
    if low.endswith((".command", ".sh")):
        return content.replace(b"\r\n", b"\n")
    return content


def resign_app_bundle(target=None):
    """更新写进 app 包时才需重签名；程序固定目录运行后更新不写 app 包，此处自动跳过。"""
    if sys.platform != "darwin":
        return
    base = Path(target) if target else update_target()
    parts = base.parts
    if len(parts) >= 3 and parts[-3].endswith(".app") and parts[-2:] == ("Contents", "Resources"):
        app = Path(*parts[:-2]) if parts[0] != "/" else Path("/", *parts[1:-2])
    elif base.name == "app" and base.parent.name == "Resources" \
            and base.parent.parent.name == "Contents" \
            and base.parent.parent.parent.name.endswith(".app"):
        app = base.parent.parent.parent
    else:
        return
    try:
        subprocess.run(["/usr/bin/codesign", "--force", "--deep", "--sign", "-",
                        str(app)], timeout=60, capture_output=True)
    except Exception:
        pass


def apply_update():
    info = check_update()
    if not info["has_update"]:
        return {"ok": True, "updated": False, "current": VERSION,
                "latest": info["latest"], "message": "已是最新版"}
    data = fetch_bytes(info["zip_url"], timeout=120)
    files, new_ver = _zip_program_files(data)  # 校验全过才动文件
    backup_db("before-update")
    target_dir = update_target()
    target_dir.mkdir(parents=True, exist_ok=True)
    backup_dir = _backup_program_files(target_dir)
    try:
        for rel, content in files.items():
            content = normalize_script_newlines(rel, content)
            target = target_dir / rel
            target.parent.mkdir(parents=True, exist_ok=True)
            tmp = target.with_suffix(target.suffix + ".upd-tmp")
            tmp.write_bytes(content)
            os.replace(tmp, target)
        # 新代码语法自检，不过则回滚
        compile((target_dir / "server.py").read_text(encoding="utf-8"), "server.py", "exec")
        # zip 覆盖会丢 .command/.sh 执行位，自重启前恢复，确保下次双击能启动
        fix_script_permissions(target_dir)
        resign_app_bundle(target_dir)
    except Exception as e:
        _restore_program_files(backup_dir, target_dir)
        resign_app_bundle(target_dir)
        raise ValueError(f"更新写入失败，已回滚到 v{VERSION}（数据未动）：{e}")
    return {"ok": True, "updated": True, "from": VERSION, "to": new_ver,
            "backup": str(backup_dir), "notes": info["notes"]}


def restart_self():
    """覆盖完成后重启自身：关监听后 exec 新 server.py（同端口、同数据环境）。"""
    def _go():
        import time
        time.sleep(0.6)
        try:
            if HTTP_SERVER is not None:
                HTTP_SERVER.socket.close()  # 直接关监听后 exec，避免 shutdown 后主线程先退出
        except Exception:
            pass
        script = update_target() / "server.py"
        if not script.exists():
            script = BASE / "server.py"
        os.environ["LEDGER_FIXED_APP"] = "1" if script.parent == APP_HOME else os.environ.get("LEDGER_FIXED_APP", "")
        args = [sys.executable, str(script),
                "--port", str(SERVER_PORT or 8765), "--no-browser"]
        if IS_WINDOWS:
            # Windows 无真 exec：新起进程（独立进程组）后本进程退出，端口已关监听释放
            flags = getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
            subprocess.Popen(args, cwd=str(script.parent), creationflags=flags,
                             close_fds=True)
            os._exit(0)
        os.execv(sys.executable, args)
    threading.Thread(target=_go, daemon=True).start()


# ---------- HTTP ----------

# ---------- 材料库（私有 GitHub 仓库，全员同权限） ----------
# 文件存私有仓库（默认 lsy959697/progress-materials），不进公开更新仓库；
# 访问令牌只存本机固定 config，不回显明文。删除/覆盖靠 Git 历史可恢复。
MATERIALS_API_BASE = os.environ.get("LEDGER_GITHUB_API", "https://api.github.com")
MATERIALS_MAX_BYTES = 25 * 1024 * 1024  # contents API 实用上限，超限提示压缩/拆分
MATERIALS_PRESET_DIRS = ["中卫", "检验", "益研", "通用资料"]


def materials_config_public():
    cfg = load_config()
    tok = cfg.get("materials_token", "")
    return {"configured": bool(tok), "token_tail": tok[-4:] if tok else "",
            "repo": cfg.get("materials_repo", "lsy959697/progress-materials"),
            "config_path": str(CONFIG_PATH),
            "preset_dirs": MATERIALS_PRESET_DIRS,
            "max_mb": MATERIALS_MAX_BYTES // 1024 // 1024}


def _mat_clean_path(p):
    p = str(p or "").strip().strip("/")
    parts = [x for x in p.split("/") if x not in ("", ".", "..")]
    return "/".join(parts)


def _gh_request(method, api_path, body=None, raw=False):
    cfg = load_config()
    token = cfg.get("materials_token", "")
    if not token:
        raise ValueError("材料库未配置访问令牌，请按界面引导配置")
    repo = cfg.get("materials_repo", "lsy959697/progress-materials")
    url = f"{MATERIALS_API_BASE}/repos/{repo}{api_path}"
    data = json.dumps(body).encode() if body is not None else None
    req = urllib.request.Request(url, data=data, method=method, headers={
        "Authorization": "Bearer " + token,
        "Accept": "application/vnd.github.raw+json" if raw else "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
        "User-Agent": "Ledger/" + VERSION,
        "Content-Type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            payload = r.read()
    except urllib.error.HTTPError as e:
        detail = ""
        try:
            detail = json.loads(e.read().decode("utf-8", "replace")).get("message", "")
        except Exception:
            pass
        if e.code == 401:
            raise ValueError("材料库令牌无效或已过期，请重新生成令牌后在材料库里更新")
        if e.code == 404:
            raise ValueError("材料库仓库或文件不存在：请确认私有仓库已建好、"
                             "令牌对该仓库有 Contents 读写权限、路径无误")
        if e.code == 422:
            raise ValueError("GitHub 拒绝了这次操作（可能文件已存在或内容冲突），刷新列表后重试")
        raise ValueError(f"GitHub 接口错误 {e.code}：{detail or e.reason}")
    except urllib.error.URLError as e:
        raise ValueError(f"连不上 GitHub：{e.reason}，请检查网络后重试")
    if raw:
        return payload
    return json.loads(payload.decode("utf-8")) if payload else {}


def _mat_contents_path(path):
    path = _mat_clean_path(path)
    return "/contents/" + quote(path, safe="/") if path else "/contents"


def _mat_latest_commit(path):
    try:
        commits = _gh_request("GET", "/commits?per_page=1&path=" + quote(path, safe=""))
        if commits:
            c = commits[0]
            return {"updated": (c.get("commit", {}).get("author", {}) or {}).get("date", ""),
                    "message": (c.get("commit", {}) or {}).get("message", "")}
    except Exception:
        pass
    return {"updated": "", "message": ""}


def materials_list(path=""):
    path = _mat_clean_path(path)
    data = _gh_request("GET", _mat_contents_path(path))
    if isinstance(data, dict):  # 单文件
        data = [data]
    entries = []
    for it in data or []:
        if it.get("name") == ".gitkeep":
            continue
        e = {"name": it.get("name", ""), "path": it.get("path", ""),
             "type": it.get("type", "file"), "size": it.get("size", 0),
             "sha": it.get("sha", ""), "updated": "", "uploader": ""}
        entries.append(e)
    # 并行取每个条目最近提交（更新时间/上传人写在提交信息里）
    def fill(e):
        info = _mat_latest_commit(e["path"])
        e["updated"] = info["updated"]
        m = re.search(r"by\s+(.+)$", info["message"] or "")
        e["uploader"] = m.group(1).strip() if m else ""
    threads = [threading.Thread(target=fill, args=(e,)) for e in entries]
    for t in threads:
        t.start()
    for t in threads:
        t.join(timeout=20)
    entries.sort(key=lambda e: (0 if e["type"] == "dir" else 1, e["name"]))
    return {"path": path, "entries": entries, "repo": materials_config_public()["repo"]}


def materials_search(q):
    q = str(q or "").strip().lower()
    if not q:
        return {"entries": []}
    data = _gh_request("GET", "/git/trees/HEAD?recursive=1")
    entries = []
    for it in (data.get("tree") or []):
        if it.get("type") != "blob" or it.get("path", "").endswith(".gitkeep"):
            continue
        if q in it.get("path", "").lower():
            entries.append({"name": it["path"].rsplit("/", 1)[-1], "path": it["path"],
                            "type": "file", "size": it.get("size", 0),
                            "sha": it.get("sha", ""), "updated": "", "uploader": ""})
    return {"entries": entries[:200], "truncated": bool(data.get("truncated"))}


def materials_upload(path, name, content_b64, user, overwrite=False):
    name = str(name or "").strip().strip("/")
    if not name or "/" in name:
        raise ValueError("文件名无效")
    try:
        raw = base64.b64decode(content_b64 or "", validate=False)
    except Exception:
        raise ValueError("文件内容读取失败，请重新选择文件")
    if len(raw) > MATERIALS_MAX_BYTES:
        raise ValueError(f"单文件超过 {MATERIALS_MAX_BYTES // 1024 // 1024}MB 上限"
                         "（GitHub 接口限制），请先压缩或拆分后再上传")
    full = _mat_clean_path((path or "") + "/" + name)
    sha = None
    try:
        existing = _gh_request("GET", _mat_contents_path(full))
        if isinstance(existing, dict) and existing.get("sha"):
            if not overwrite:
                return {"conflict": True, "path": full,
                        "error": f"「{name}」已存在，确认后将覆盖（旧版在 Git 历史里可恢复）"}
            sha = existing["sha"]
    except ValueError as e:
        if "不存在" not in str(e):
            raise
    body = {"message": f"材料库上传 {full} by {user.get('name','')}",
            "content": base64.b64encode(raw).decode()}
    if sha:
        body["sha"] = sha
    _gh_request("PUT", _mat_contents_path(full), body)
    return {"ok": True, "path": full, "size": len(raw)}


def materials_mkdir(path, user):
    path = _mat_clean_path(path)
    if not path:
        raise ValueError("文件夹名不能为空")
    keep = path + "/.gitkeep"
    try:
        _gh_request("GET", _mat_contents_path(keep))
        return {"ok": True, "path": path, "exists": True}
    except ValueError as e:
        if "不存在" not in str(e):
            raise
    _gh_request("PUT", _mat_contents_path(keep),
                {"message": f"材料库新建文件夹 {path} by {user.get('name','')}",
                 "content": base64.b64encode(b"").decode()})
    return {"ok": True, "path": path}


def materials_delete(path, user):
    path = _mat_clean_path(path)
    if not path:
        raise ValueError("路径无效")
    info = _gh_request("GET", _mat_contents_path(path))
    if isinstance(info, list):  # 文件夹：逐个删（含 .gitkeep）
        for it in info:
            if it.get("type") == "dir":
                materials_delete(it["path"], user)
            else:
                _gh_request("DELETE", _mat_contents_path(it["path"]),
                            {"message": f"材料库删除 {it['path']} by {user.get('name','')}",
                             "sha": it["sha"]})
        return {"ok": True, "path": path}
    _gh_request("DELETE", _mat_contents_path(path),
                {"message": f"材料库删除 {path} by {user.get('name','')}",
                 "sha": info["sha"]})
    return {"ok": True, "path": path}


def materials_rename(old, new, user):
    old, new = _mat_clean_path(old), _mat_clean_path(new)
    if not old or not new or old == new:
        raise ValueError("改名路径无效")
    info = _gh_request("GET", _mat_contents_path(old))
    if isinstance(info, list):
        raise ValueError("文件夹改名请逐个移动文件，或新建文件夹后重新上传")
    if (info.get("size") or 0) > MATERIALS_MAX_BYTES:
        raise ValueError("文件过大，改名请在 GitHub 仓库网页上操作")
    raw = _gh_request("GET", _mat_contents_path(old), raw=True)
    try:
        _gh_request("GET", _mat_contents_path(new))
        raise ValueError("目标名称已存在，请换个名字")
    except ValueError as e:
        if "不存在" not in str(e):
            raise
    _gh_request("PUT", _mat_contents_path(new),
                {"message": f"材料库改名 {old} -> {new} by {user.get('name','')}",
                 "content": base64.b64encode(raw).decode()})
    _gh_request("DELETE", _mat_contents_path(old),
                {"message": f"材料库改名删除旧文件 {old} by {user.get('name','')}",
                 "sha": info["sha"]})
    return {"ok": True, "path": new}


def materials_download(path):
    path = _mat_clean_path(path)
    if not path:
        raise ValueError("路径无效")
    raw = _gh_request("GET", _mat_contents_path(path), raw=True)
    return path.rsplit("/", 1)[-1], raw



class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"  # keep-alive，避免 Safari 复用已断连接报 Load failed
    server_version = "Ledger/" + VERSION

    def log_message(self, *a):
        pass

    def handle_error(self, request, client_address):
        pass  # 客户端断开等不刷屏、不影响服务

    def _send(self, body, code, ctype, extra=None):
        try:
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            for k, v in (extra or {}).items():
                self.send_header(k, v)
            self.end_headers()
            if self.command != "HEAD":
                self.wfile.write(body)
        except (BrokenPipeError, ConnectionResetError, OSError):
            self.close_connection = True

    def send_json(self, obj, code=200, extra=None):
        self._send(json.dumps(obj, ensure_ascii=False).encode(), code,
                   "application/json; charset=utf-8", extra)

    def current_user(self):
        cookie = self.headers.get("Cookie") or ""
        token = ""
        for part in cookie.split(";"):
            part = part.strip()
            if part.startswith("ledger_session="):
                token = part.split("=", 1)[1]
        return user_from_token(token)

    def require_user(self, admin=False):
        user = self.current_user()
        if not user:
            with db() as c:
                needs_setup = count_users(c) == 0
            self.send_json({"error": "请先登录", "needs_setup": needs_setup,
                            "auth_required": True}, 401)
            return None
        if admin and not is_admin(user):
            self.send_json({"error": "只有管理员能做这个操作"}, 403)
            return None
        return user

    def login_cookie(self, token):
        return {"Set-Cookie": f"ledger_session={token}; Path=/; HttpOnly; "
                              "SameSite=Lax; Max-Age=2592000"}

    def send_error_json(self, path, e, code=500):
        record_error(path, e)
        msg = redact(str(e)) or type(e).__name__
        self.send_json({"error": msg,
                        "hint": "点顶部「自检」→「复制诊断信息」发给维护者"}, code)

    def read_body(self, limit=64 * 1024 * 1024):
        try:
            n = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            raise ValueError("请求格式异常（Content-Length 无效），请刷新页面重试")
        if n < 0 or n > limit:
            raise ValueError("请求内容过大，请分批操作")
        chunks, left = [], n
        while left > 0:
            chunk = self.rfile.read(min(left, 65536))
            if not chunk:
                break
            chunks.append(chunk); left -= len(chunk)
        return b"".join(chunks)

    def read_json(self):
        raw = self.read_body()
        if not raw:
            return {}
        try:
            return json.loads(raw.decode("utf-8"))
        except (ValueError, UnicodeDecodeError):
            raise ValueError("请求数据不是有效 JSON，请刷新页面后重试")

    def do_GET(self):
        path = urlparse(self.path).path
        try:
            if path in ("/", "/index.html"):
                body = (BASE / "index.html").read_bytes()
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers(); self.wfile.write(body)
            elif path.startswith("/vendor-js/"):
                user = self.require_user()
                if not user:
                    return
                name = path.rsplit("/", 1)[-1]
                if name not in ("pdf-lib.min.js", "pdf.min.js", "pdf.worker.min.js"):
                    self.send_json({"error": "not found"}, 404); return
                body = (BASE / "vendor-js" / name).read_bytes()
                self.send_response(200)
                self.send_header("Content-Type", "application/javascript; charset=utf-8")
                self.send_header("Content-Length", str(len(body)))
                self.send_header("Cache-Control", "private, max-age=86400")
                self.end_headers(); self.wfile.write(body)
            elif path == "/api/auth/status":
                with db() as c:
                    needs_setup = count_users(c) == 0
                self.send_json({"needs_setup": needs_setup,
                                "user": self.current_user(), "version": VERSION})
            elif path == "/api/users":
                user = self.require_user(admin=True)
                if not user:
                    return
                with db() as c:
                    users = [user_public(r) for r in
                             c.execute("SELECT * FROM users ORDER BY id")]
                    subjects = get_subjects(c)
                self.send_json({"users": users, "subjects": subjects})
            elif path == "/api/items":
                user = self.require_user()
                if not user:
                    return
                with db() as c:
                    items = visible_items(list_items(c), user)
                    subjects = get_subjects(c)
                if not is_admin(user):
                    keep = {i["subject"] for i in items} | set(user.get("subjects") or [])
                    subjects = [x for x in subjects if x in keep]
                with db() as c:
                    people = [r["name"] for r in c.execute(
                        "SELECT name FROM users WHERE active=1 ORDER BY id")]
                self.send_json({"version": VERSION, "items": items, "subjects": subjects,
                                "user": user, "people": people,
                                "categories": CATEGORIES, "confidences": CONFIDENCES,
                                "summary": {
                                    "active": sum(1 for i in items if not i["ended"]),
                                    "ended": sum(1 for i in items if i["ended"]),
                                    "pending": sum(1 for i in items if not i["ended"]
                                                   and i["confidence"] in ("待确认", "待分类")),
                                    "stale": sum(1 for i in items if not i["ended"]
                                                 and i["days"] is not None and i["days"] >= 3)}})
            elif path == "/api/transfers":
                user = self.require_user()
                if not user:
                    return
                self.send_json({"transfers": list_transfers(user),
                                "pending": sum(1 for t in list_transfers(user)
                                               if t["status"] == "pending")})
            elif path == "/api/reminders":
                user = self.require_user()
                if not user:
                    return
                self.send_json(list_reminders(user))
            elif path == "/api/notifications":
                user = self.require_user()
                if not user:
                    return
                self.send_json(list_notifications(user))
            elif path == "/api/handover/export":
                user = self.require_user(admin=True)
                if not user:
                    return
                qs = parse_qs(urlparse(self.path).query)
                h = get_handover(user, (qs.get("id") or ["0"])[0])
                lines = ["事项ID,主体,分类,事项,当前节点,状态,原负责人,新负责人"]
                for it in h["items"]:
                    row = [it["item_id"], it["subject"], it["category"], it["title"],
                           it["node"], "已完成" if it["ended"] else "在办",
                           h["from_user"], h["to_user"]]
                    lines.append(",".join('"' + str(x).replace('"', '""') + '"'
                                          for x in row))
                body = ("\ufeff" + "\n".join(lines)).encode("utf-8")
                self._send(body, 200, "text/csv; charset=utf-8",
                           {"Content-Disposition":
                            "attachment; filename*=UTF-8''%E4%BA%A4%E6%8E%A5%E6%B8%85%E5%8D%95.csv"})
            elif path in ("/api/employee-stats", "/api/employee-stats/export"):
                if not self.require_user(admin=True):
                    return
                qs = parse_qs(urlparse(self.path).query)
                stats = employee_stats((qs.get("period") or ["week"])[0],
                                       (qs.get("offset") or ["0"])[0])
                if path.endswith("/export"):
                    lines = ["员工,周期,新建,完成,节点更新,处理合计,转移转入,转移转出,"
                             "当前在办,停滞3天+,待确认"]
                    for e in stats["employees"]:
                        row = [e["name"], stats["current_label"], e["created"],
                               e["completed"], e["updates"], e["processed"],
                               e["transfer_in"], e["transfer_out"], e["active"],
                               e["stale"], e["pending"]]
                        lines.append(",".join(
                            '"' + str(x).replace('"', '""') + '"' for x in row))
                    body = ("\ufeff" + "\n".join(lines)).encode("utf-8")
                    self._send(body, 200, "text/csv; charset=utf-8",
                               {"Content-Disposition":
                                "attachment; filename*=UTF-8''"
                                "%E5%91%98%E5%B7%A5%E7%BB%9F%E8%AE%A1.csv"})
                else:
                    self.send_json(stats)
            elif path == "/api/history":
                user = self.require_user()
                if not user:
                    return
                with db() as c:
                    rows = [dict(r) for r in c.execute("SELECT * FROM history ORDER BY id DESC")]
                    if not is_admin(user):
                        ids = {i["item_id"] for i in visible_items(list_items(c), user)}
                        rows = [h for h in rows if h["operator"] == user["name"]
                                or h["item_id"] in ids]
                self.send_json({"history": rows})
            elif path == "/api/validate":
                user = self.require_user()
                if not user:
                    return
                self.send_json(validate(user))
            elif path == "/api/inbox":
                if not self.require_user():
                    return
                self.send_json(list_inbox())
            elif path == "/api/ai/config":
                if not self.require_user():
                    return
                self.send_json(ai_config_public())
            elif path == "/api/express/config":
                if not self.require_user():
                    return
                self.send_json(kuaidi_config_public())
            elif path == "/api/materials/config":
                if not self.require_user():
                    return
                self.send_json(materials_config_public())
            elif path in ("/api/materials/list", "/api/materials/search",
                          "/api/materials/download"):
                if not self.require_user():
                    return
                qs = parse_qs(urlparse(self.path).query)
                try:
                    if path == "/api/materials/list":
                        self.send_json(materials_list((qs.get("path") or [""])[0]))
                    elif path == "/api/materials/search":
                        self.send_json(materials_search((qs.get("q") or [""])[0]))
                    else:
                        fname, raw = materials_download((qs.get("path") or [""])[0])
                        self._send(raw, 200, "application/octet-stream",
                                   {"Content-Disposition":
                                    "attachment; filename*=UTF-8''" + quote(fname)})
                except ValueError as e:
                    self.send_json({"error": redact(str(e)),
                                    "configured": materials_config_public()["configured"]}, 400)
            elif path == "/api/version":
                self.send_json({"version": VERSION, "translocated": is_translocated(),
                                "fixed_app": BASE == APP_HOME})
            elif path == "/api/update/check":
                if not self.require_user():
                    return
                self.send_json(check_update())
            elif path == "/api/selfcheck":
                if not self.require_user():
                    return
                qs = parse_qs(urlparse(self.path).query)
                self.send_json(run_selfcheck(network=(qs.get("network") or ["1"])[0] != "0"))
            elif path == "/api/diagnostics":
                if not self.require_user():
                    return
                body = diagnostics_text().encode()
                self.send_response(200)
                self.send_header("Content-Type", "text/plain; charset=utf-8")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers(); self.wfile.write(body)
            elif path.startswith("/inbox/"):
                if not self.require_user():
                    return
                parts = path.split("/")
                name = safe_inbox_name(parts[-1])
                folder = DONE_DIR if len(parts) > 2 and parts[2] == "done" else INBOX_DIR
                f = folder / name if name else None
                if not f or not f.exists():
                    return self.send_json({"error": "not found"}, 404)
                body = f.read_bytes()
                self.send_response(200)
                self.send_header("Content-Type",
                                 mimetypes.guess_type(name)[0] or "application/octet-stream")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers(); self.wfile.write(body)
            elif path == "/api/backups":
                if not self.require_user(admin=True):
                    return
                self.send_json(backup_status())
            elif path == "/api/backups/download":
                if not self.require_user(admin=True):
                    return
                qs = parse_qs(urlparse(self.path).query)
                safe = Path((qs.get("name") or [""])[0]).name
                f = AUTO_BACKUP_DIR / safe
                if _parse_backup_time(safe) is None or not f.exists():
                    return self.send_json({"error": "备份文件不存在"}, 404)
                body = f.read_bytes()
                self.send_response(200)
                self.send_header("Content-Type", "application/octet-stream")
                self.send_header("Content-Disposition",
                                 f'attachment; filename="{safe}"')
                self.send_header("Content-Length", str(len(body)))
                self.end_headers(); self.wfile.write(body)
            elif path == "/api/template-excel":
                if not self.require_user():
                    return
                tmp = DATA_DIR / "项目台账-模板.xlsx"
                template_excel(tmp)
                body = tmp.read_bytes()
                self.send_response(200)
                self.send_header("Content-Type",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                self.send_header("Content-Disposition",
                    "attachment; filename*=UTF-8''%E9%A1%B9%E7%9B%AE%E5%8F%B0%E8%B4%A6-%E6%A8%A1%E6%9D%BF.xlsx")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers(); self.wfile.write(body)
            elif path == "/api/export-excel":
                user = self.require_user()
                if not user:
                    return
                tmp = DATA_DIR / "项目台账-导出.xlsx"
                export_excel(tmp, user)
                body = tmp.read_bytes()
                self.send_response(200)
                self.send_header("Content-Type",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                self.send_header("Content-Disposition",
                    "attachment; filename*=UTF-8''%E9%A1%B9%E7%9B%AE%E5%8F%B0%E8%B4%A6.xlsx")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers(); self.wfile.write(body)
            else:
                self.send_json({"error": "not found"}, 404)
        except Exception as e:
            self.send_error_json(path, e, 400 if isinstance(e, ValueError) else 500)

    def do_POST(self):
        path = urlparse(self.path).path
        try:
            if path == "/api/auth/setup":
                data = self.read_json()
                with db() as c:
                    if count_users(c) > 0:
                        return self.send_json({"error": "管理员已创建，请直接登录"}, 400)
                    create_user(c, data.get("name"), data.get("password"), "admin", [])
                token, user = login_user(data.get("name"), data.get("password"))
                self.send_json({"user": user}, extra=self.login_cookie(token))
            elif path == "/api/auth/login":
                data = self.read_json()
                try:
                    token, user = login_user(data.get("name"), data.get("password"))
                except ValueError as e:
                    return self.send_json({"error": str(e)}, 401)
                self.send_json({"user": user}, extra=self.login_cookie(token))
            elif path == "/api/auth/logout":
                cookie = self.headers.get("Cookie") or ""
                token = ""
                for part in cookie.split(";"):
                    part = part.strip()
                    if part.startswith("ledger_session="):
                        token = part.split("=", 1)[1]
                if token:
                    with db() as c:
                        c.execute("DELETE FROM sessions WHERE token_hash=?",
                                  (hashlib.sha256(token.encode()).hexdigest(),))
                self.send_json({"ok": True}, extra={
                    "Set-Cookie": "ledger_session=; Path=/; HttpOnly; SameSite=Lax; Max-Age=0"})
            elif path == "/api/auth/password":
                user = self.require_user()
                if not user:
                    return
                data = self.read_json()
                with db() as c:
                    r = c.execute("SELECT * FROM users WHERE id=?", (user["id"],)).fetchone()
                    if not verify_password(data.get("old_password"), r["pass_hash"]):
                        return self.send_json({"error": "原密码不对"}, 400)
                    if len(str(data.get("new_password") or "")) < 4:
                        return self.send_json({"error": "新密码至少 4 位"}, 400)
                    c.execute("UPDATE users SET pass_hash=? WHERE id=?",
                              (hash_password(data["new_password"]), user["id"]))
                self.send_json({"ok": True})
            elif path == "/api/users":
                if not self.require_user(admin=True):
                    return
                data = self.read_json()
                with db() as c:
                    uid = create_user(c, data.get("name"), data.get("password"),
                                      data.get("role") or "employee",
                                      data.get("subjects") or [])
                    user = user_public(c.execute(
                        "SELECT * FROM users WHERE id=?", (uid,)).fetchone())
                self.send_json({"user": user})
            elif path == "/api/subjects":
                if not self.require_user(admin=True):
                    return
                self.send_json({"subjects": add_subject(self.read_json().get("name"))})
            elif path == "/api/items":
                user = self.require_user()
                if not user:
                    return
                rec = normalize_input(self.read_json())
                if not is_admin(user) or not rec.get("owner"):
                    rec["owner"] = user["name"]
                rec.setdefault("confidence", "待确认")
                rec.setdefault("last_update", datetime.now().strftime("%Y-%m-%d %H:%M"))
                with db() as c:
                    m = c.execute("SELECT COALESCE(MAX(sort_order),0) m FROM items").fetchone()["m"]
                    cur = c.execute("INSERT INTO items(sort_order,%s) VALUES(%s)"
                                    % (",".join(FIELDS), ",".join("?" * (len(FIELDS) + 1))),
                                    [m + 1] + [rec.get(f, "") for f in FIELDS])
                    add_history(c, rec.get("item_id", ""), f"新建：{rec.get('node','')}",
                                rec.get("evidence", ""), user["name"], rec.get("source_group", ""))
                    new_id = cur.lastrowid
                self.send_json({"id": new_id})
            elif path == "/api/transfers":
                user = self.require_user()
                if not user:
                    return
                data = self.read_json()
                try:
                    self.send_json(create_transfers(
                        user, data.get("item_ids") or data.get("ids") or [],
                        data.get("to_owner"), data.get("reason")))
                except PermissionError as e:
                    self.send_json({"error": str(e)}, 403)
            elif path == "/api/transfers/decide":
                user = self.require_user(admin=True)
                if not user:
                    return
                data = self.read_json()
                self.send_json(decide_transfer(
                    user, data.get("id"), bool(data.get("approve")),
                    data.get("opinion")))
            elif path == "/api/transfers/withdraw":
                user = self.require_user()
                if not user:
                    return
                try:
                    self.send_json(withdraw_transfer(
                        user, self.read_json().get("id")))
                except PermissionError as e:
                    self.send_json({"error": str(e)}, 403)
            elif path == "/api/notifications/read":
                user = self.require_user()
                if not user:
                    return
                with db() as c:
                    c.execute("UPDATE notifications SET is_read=1 WHERE user_name=?",
                              (user["name"],))
                self.send_json({"ok": True})
            elif path == "/api/reminders":
                user = self.require_user()
                if not user:
                    return
                try:
                    self.send_json(create_reminders(user, self.read_json()))
                except PermissionError as e:
                    self.send_json({"error": str(e)}, 403)
            elif path in ("/api/reminders/snooze", "/api/reminders/complete",
                          "/api/reminders/delete"):
                user = self.require_user()
                if not user:
                    return
                data = self.read_json()
                try:
                    if path.endswith("/snooze"):
                        self.send_json(snooze_reminder(
                            user, data.get("id"), data.get("remind_at")))
                    else:
                        self.send_json(complete_reminder(user, data.get("id")))
                except PermissionError as e:
                    self.send_json({"error": str(e)}, 403)
            elif path == "/api/handover":
                user = self.require_user(admin=True)
                if not user:
                    return
                data = self.read_json()
                if not data.get("confirm"):
                    return self.send_json({"error": "离职交接需确认"}, 400)
                self.send_json(handover(user, data.get("from_user"),
                                        data.get("to_user"), data.get("scope")))
            elif path == "/api/proposals/preview":
                if not self.require_user():
                    return
                data = self.read_json()
                proposals = data if isinstance(data, list) else data.get("proposals", [])
                self.send_json({"preview": preview_proposals(proposals, self.current_user())})
            elif path == "/api/proposals/apply":
                user = self.require_user()
                if not user:
                    return
                data = self.read_json()
                proposals = data.get("proposals", [])
                selected = data.get("selected")
                result = apply_proposals(proposals,
                                 set(selected) if selected is not None else None, user)
                if data.get("inbox_names"):
                    result["inbox_done"] = move_inbox_done(data["inbox_names"])
                self.send_json(result)
            elif path == "/api/inbox/upload":
                if not self.require_user():
                    return
                qs = parse_qs(urlparse(self.path).query)
                raw = self.read_body()
                if not raw:
                    return self.send_json({"error": "空文件"}, 400)
                name = save_inbox_image(raw, (qs.get("name") or [""])[0])
                self.send_json({"name": name, "path": str((INBOX_DIR / name).resolve())})
            elif path == "/api/inbox/delete":
                if not self.require_user():
                    return
                self.send_json({"deleted": delete_inbox(self.read_json().get("names", []))})
            elif path == "/api/inbox/done":
                if not self.require_user():
                    return
                self.send_json({"done": move_inbox_done(self.read_json().get("names", []))})
            elif path == "/api/inbox/task":
                if not self.require_user():
                    return
                data = self.read_json()
                self.send_json(build_task(data.get("names", []), data.get("text", "")))
            elif path == "/api/inbox/ocr":
                if not self.require_user():
                    return
                self.send_json(ocr_inbox(self.read_json().get("name", "")))
            elif path == "/api/ai/config":
                if not self.require_user(admin=True):
                    return
                data = self.read_json()
                save_config(api_key=data.get("api_key"), model=data.get("model"),
                            base_url=data.get("base_url"),
                            clear_key=bool(data.get("clear_key")),
                            update_url=data.get("update_url"))
                self.send_json(ai_config_public())
            elif path == "/api/express/config":
                if not self.require_user(admin=True):
                    return
                data = self.read_json()
                save_config(kuaidi_customer=data.get("customer"),
                            kuaidi_key=data.get("key"),
                            clear_kuaidi=bool(data.get("clear")))
                self.send_json(kuaidi_config_public())
            elif path == "/api/materials/config":
                if not self.require_user():  # 全员同权限：令牌存本机，谁的电脑谁配
                    return
                data = self.read_json()
                save_config(materials_token=data.get("token"),
                            materials_repo=data.get("repo"),
                            clear_materials=bool(data.get("clear")))
                self.send_json(materials_config_public())
            elif path.startswith("/api/materials/"):
                user = self.require_user()  # 材料库不分员工管理员
                if not user:
                    return
                data = self.read_json()
                try:
                    if path == "/api/materials/upload":
                        r = materials_upload(data.get("path"), data.get("name"),
                                             data.get("content_b64"), user,
                                             overwrite=bool(data.get("overwrite")))
                        self.send_json(r, 409 if r.get("conflict") else 200)
                    elif path == "/api/materials/mkdir":
                        self.send_json(materials_mkdir(data.get("path"), user))
                    elif path == "/api/materials/delete":
                        self.send_json(materials_delete(data.get("path"), user))
                    elif path == "/api/materials/rename":
                        self.send_json(materials_rename(data.get("from"),
                                                        data.get("to"), user))
                    else:
                        self.send_json({"error": "not found"}, 404)
                except ValueError as e:
                    self.send_json({"error": redact(str(e)),
                                    "configured": materials_config_public()["configured"]}, 400)
            elif path == "/api/express/query":
                if not self.require_user():
                    return
                data = self.read_json()
                try:
                    self.send_json(query_express(data.get("num"), data.get("phone"),
                                                 data.get("com")))
                except ValueError as e:
                    self.send_json({"error": redact(str(e)),
                                    "fallback_url": kuaidi_fallback_url(
                                        re.sub(r"\s+", "", str(data.get("num") or "")),
                                        str(data.get("com") or "").lower())}, 400)
            elif path == "/api/ai/recognize":
                user = self.require_user()
                if not user:
                    return
                data = self.read_json()
                try:
                    self.send_json(ai_recognize(data.get("names", []), data.get("text", ""), user))
                except ValueError as e:
                    record_error(path, e)
                    self.send_json({"error": redact(str(e)),
                                    "hint": "点顶部「自检」→「复制诊断信息」发给维护者"}, 400)
            elif path == "/api/update/apply":
                if not self.require_user(admin=True):
                    return
                result = apply_update()
                self.send_json(result)
                if result.get("updated"):
                    restart_self()
            elif path == "/api/backups/run":
                if not self.require_user(admin=True):
                    return
                name = make_auto_backup("manual")
                if not name:
                    return self.send_json({"error": "尚未导入数据，无可备份内容"}, 400)
                self.send_json({"ok": True, "file": name, **backup_status()})
            elif path == "/api/backups/restore":
                if not self.require_user(admin=True):
                    return
                data = self.read_json()
                if not data.get("confirm"):
                    return self.send_json({"error": "恢复需确认"}, 400)
                self.send_json({"ok": True, **restore_auto_backup(data.get("name"))})
            elif path == "/api/import-excel":
                if not self.require_user(admin=True):
                    return
                tmp = DATA_DIR / "_import.xlsx"
                tmp.write_bytes(self.read_body())
                try:
                    result = import_excel(tmp)
                finally:
                    tmp.unlink(missing_ok=True)
                self.send_json(result)
            else:
                self.send_json({"error": "not found"}, 404)
        except Exception as e:
            self.send_error_json(path, e, 400 if isinstance(e, ValueError) else 500)

    def do_PUT(self):
        path = urlparse(self.path).path
        try:
            if path.startswith("/api/reminders/"):
                user = self.require_user()
                if not user:
                    return
                try:
                    self.send_json(edit_reminder(
                        user, path.rsplit("/", 1)[1], self.read_json()))
                except PermissionError as e:
                    self.send_json({"error": str(e)}, 403)
            elif path == "/api/subjects":
                if not self.require_user(admin=True):
                    return
                data = self.read_json()
                self.send_json(rename_subject(data.get("old"), data.get("new")))
            elif path.startswith("/api/users/"):
                admin = self.require_user(admin=True)
                if not admin:
                    return
                uid = int(path.rsplit("/", 1)[1])
                data = self.read_json()
                with db() as c:
                    r = c.execute("SELECT * FROM users WHERE id=?", (uid,)).fetchone()
                    if not r:
                        return self.send_json({"error": "账号不存在"}, 404)
                    if "active" in data:
                        if uid == admin["id"] and not data["active"]:
                            return self.send_json({"error": "不能停用自己"}, 400)
                        if not data["active"] and r["role"] == "admin":
                            n = c.execute("SELECT COUNT(*) n FROM users "
                                          "WHERE role='admin' AND active=1").fetchone()["n"]
                            if n <= 1:
                                return self.send_json({"error": "不能停用最后一个管理员"}, 400)
                        c.execute("UPDATE users SET active=? WHERE id=?",
                                  (1 if data["active"] else 0, uid))
                        if not data["active"]:
                            c.execute("DELETE FROM sessions WHERE user_id=?", (uid,))
                    if data.get("role") in ("admin", "employee"):
                        if uid == admin["id"] and data["role"] != "admin":
                            return self.send_json({"error": "不能把自己降为员工"}, 400)
                        c.execute("UPDATE users SET role=? WHERE id=?", (data["role"], uid))
                    if "subjects" in data:
                        c.execute("UPDATE users SET subjects=? WHERE id=?",
                                  (json.dumps(data["subjects"] or [],
                                              ensure_ascii=False), uid))
                    if data.get("password"):
                        if len(str(data["password"])) < 4:
                            return self.send_json({"error": "密码至少 4 位"}, 400)
                        c.execute("UPDATE users SET pass_hash=? WHERE id=?",
                                  (hash_password(data["password"]), uid))
                        c.execute("DELETE FROM sessions WHERE user_id=?", (uid,))
                    user = user_public(c.execute(
                        "SELECT * FROM users WHERE id=?", (uid,)).fetchone())
                self.send_json({"user": user})
            elif path.startswith("/api/items/"):
                user = self.require_user()
                if not user:
                    return
                item_id = int(path.rsplit("/", 1)[1])
                rec = normalize_input(self.read_json())
                if not rec:
                    return self.send_json({"error": "没有可保存的字段，请刷新页面重试"}, 400)
                with db() as c:
                    old = c.execute("SELECT * FROM items WHERE id=?", (item_id,)).fetchone()
                    if not old:
                        return self.send_json({"error": "事项不存在"}, 404)
                    if not can_edit(dict(old), user):
                        return self.send_json({"error": "这是他人的事项，你不能修改"}, 403)
                    if not is_admin(user):
                        rec["owner"] = user["name"]
                    rec["last_update"] = datetime.now().strftime("%Y-%m-%d %H:%M")
                    c.execute("UPDATE items SET %s WHERE id=?"
                              % ", ".join(f"{f}=?" for f in rec),
                              list(rec.values()) + [item_id])
                    if rec.get("node", old["node"]) != (old["node"] or "") or \
                       rec.get("force_end", old["force_end"]) != (old["force_end"] or ""):
                        add_history(c, rec.get("item_id", old["item_id"]),
                                    f"{old['node'] or ''} → {rec.get('node', old['node'] or '')}"
                                    + ("（结束）" if rec.get("force_end") == "结束" else ""),
                                    rec.get("evidence", old["evidence"] or ""), user["name"],
                                    rec.get("source_group", old["source_group"] or ""))
                self.send_json({"ok": True})
            else:
                self.send_json({"error": "not found"}, 404)
        except Exception as e:
            self.send_error_json(path, e, 400 if isinstance(e, ValueError) else 500)

    def do_DELETE(self):
        path = urlparse(self.path).path
        try:
            if path == "/api/subjects":
                if not self.require_user(admin=True):
                    return
                self.send_json({"subjects": delete_subject(
                    self.read_json().get("name"))})
            elif path.startswith("/api/items/"):
                user = self.require_user()
                if not user:
                    return
                item_id = int(path.rsplit("/", 1)[1])
                backup_db("before-delete")
                with db() as c:
                    old = c.execute("SELECT * FROM items WHERE id=?", (item_id,)).fetchone()
                    if not old:
                        return self.send_json({"error": "事项不存在"}, 404)
                    if not can_edit(dict(old), user):
                        return self.send_json({"error": "这是他人的事项，你不能删除"}, 403)
                    c.execute("DELETE FROM items WHERE id=?", (item_id,))
                    if old:
                        add_history(c, old["item_id"], f"删除事项：{old['title']}",
                                    old["evidence"] or "", user["name"], old["source_group"] or "")
                self.send_json({"ok": True})
            else:
                self.send_json({"error": "not found"}, 404)
        except Exception as e:
            self.send_error_json(path, e, 400 if isinstance(e, ValueError) else 500)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--port", type=int, default=8765)
    ap.add_argument("--no-browser", action="store_true")
    args = ap.parse_args()
    ensure_fixed_app()  # app 包启动：程序固定到 ~/.progress-ledger/app/ 运行与更新
    _fixed, _failed = fix_script_permissions()
    if _fixed:
        print(f"已恢复启动脚本执行权限：{'、'.join(_fixed)}", flush=True)
    _migrated = migrate_legacy_data()
    if _migrated:
        print(f"已把旧数据迁移到固定数据目录 {DATA_DIR}：{'、'.join(_migrated)}", flush=True)
    init_db()
    start_backup_thread()
    def _startup_selfcheck():
        try:
            print_selfcheck(run_selfcheck(port=None, network=True))
        except Exception as e:
            record_error("startup-selfcheck", e)
            print(f"启动自检异常（不影响使用）：{redact(str(e))}", flush=True)
    threading.Thread(target=_startup_selfcheck, daemon=True).start()
    class Server(ThreadingHTTPServer):
        daemon_threads = True
        allow_reuse_address = True
    server = None
    for port in range(args.port, args.port + 20):
        try:
            server = Server(("127.0.0.1", port), Handler)
            break
        except OSError:
            if port == args.port:
                # 8765 已有旧版在跑：提示用更新脚本，不要悄悄换端口让旧标签页连死服务
                hint = ("请先关掉旧版台账的黑色窗口，再双击 start.bat 启动。"
                        if IS_WINDOWS else
                        "请双击「更新并重启.command」或先关掉旧终端窗口，再启动。")
                print(f"端口 {args.port} 已被占用（多半是旧版台账还在运行）。{hint}",
                      flush=True)
            continue
    if server is None:
        sys.exit("端口被占用，无法启动：请关掉旧版台账终端后重试")
    global SERVER_PORT, HTTP_SERVER
    HTTP_SERVER = server
    SERVER_PORT = server.server_address[1]
    url = f"http://127.0.0.1:{SERVER_PORT}/"
    print(f"项目台账 v{VERSION} 已启动：{url}（数据 {DB_PATH}，Ctrl+C 停止）", flush=True)
    if not args.no_browser:
        threading.Timer(0.5, webbrowser.open, args=(url,)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()

#!/bin/bash
# 原地更新：新版 zip 放工具目录（或拖到本脚本上）→ 覆盖程序文件 → 保留数据/API key/截图/备份 → 杀旧进程 → 重启
set -e
cd "$(dirname "$0")"
DIR="$(pwd)"
ZIP="${1:-}"
if [ -z "$ZIP" ]; then
  ZIP="$(ls -t "$DIR"/web-ledger*.zip "$DIR"/../web-ledger*.zip 2>/dev/null | head -1 || true)"
fi
if [ -z "$ZIP" ] || [ ! -f "$ZIP" ]; then
  echo "没找到新版 zip：请把下载的 web-ledger.zip 放到工具目录（$DIR）再双击本脚本，或把 zip 拖到本脚本上。"
  read -p "按回车关闭" _; exit 1
fi
echo "更新包：$ZIP"
TMP="$(mktemp -d)"
trap 'rm -rf "$TMP"' EXIT
unzip -qo "$ZIP" -d "$TMP"
SRC="$(dirname "$(find "$TMP" -maxdepth 3 -name server.py | head -1)")"
if [ -z "$SRC" ] || [ ! -f "$SRC/index.html" ]; then echo "zip 里没找到台账程序，更新中止（数据未动）"; read -p "按回车关闭" _; exit 1; fi
# 覆盖程序文件，明确跳过运行数据
python3 - "$SRC" "$DIR" <<'PY'
import shutil, sys
from pathlib import Path
src, dst = Path(sys.argv[1]), Path(sys.argv[2])
KEEP = {"ledger.db","ledger.db-wal","ledger.db-shm","config.json","inbox","backups",
        "diagnostics.log","last-selfcheck.json","项目台账-导出.xlsx","_import.xlsx"}
for item in src.iterdir():
    if item.name in KEEP: continue
    target = dst / item.name
    if item.is_dir():
        if target.exists(): shutil.rmtree(target)
        shutil.copytree(item, target)
    else:
        shutil.copy2(item, target)
print("程序文件已覆盖；ledger.db / config.json / inbox / backups 原样保留")
PY
chmod +x "$DIR/启动台账.command" "$DIR/更新并重启.command" "$DIR/update.sh" "$DIR/start.sh" 2>/dev/null || true
# 杀占用 8765 的旧进程
if command -v lsof >/dev/null 2>&1; then
  PIDS="$(lsof -ti tcp:8765 2>/dev/null || true)"
  [ -n "$PIDS" ] && kill $PIDS 2>/dev/null && sleep 1 || true
fi
pkill -f "$DIR/server.py" 2>/dev/null || true
sleep 1
VER="$(grep -o 'VERSION = "[^"]*"' "$DIR/server.py" | head -1)"
echo "已更新到 $VER，正在重启…（数据和 API key 不用重填）"
exec bash "$DIR/启动台账.command"

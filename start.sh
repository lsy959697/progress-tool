#!/bin/bash
cd "$(dirname "$0")"
# 先停掉占用 8765 的旧版，避免旧标签页连到死服务/旧代码
if command -v lsof >/dev/null 2>&1; then
  PIDS="$(lsof -ti tcp:8765 2>/dev/null || true)"
  if [ -n "$PIDS" ]; then echo "停掉旧版进程 $PIDS"; kill $PIDS 2>/dev/null; sleep 1; fi
fi
PY=""
for c in /usr/bin/python3 python3 /opt/homebrew/bin/python3 /usr/local/bin/python3; do
  if [ -x "$(command -v $c 2>/dev/null || echo $c)" ] && $c -c "import xml.parsers.expat" 2>/dev/null; then PY=$c; break; fi
done
if [ -z "$PY" ]; then echo "没找到可用的 Python3，请安装 python.org 官方版后重试"; read -p "按回车关闭"; exit 1; fi
echo "使用 $PY"
exec $PY server.py

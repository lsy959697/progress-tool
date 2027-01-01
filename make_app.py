#!/usr/bin/env python3
"""把进度台打包成单个 Mac 应用「进度台.app」+ zip。
用法：python3 make_app.py [输出目录]   默认输出到 ../dist/
app 内部：Contents/MacOS/进度台（启动器）+ Contents/Resources/app/（程序文件）
数据不在 app 内，固定存 ~/.progress-ledger/，app 可随便移动/覆盖。
不含任何真实数据/key。
"""
import base64, json, os, plistlib, shutil, struct, subprocess, sys, zipfile, zlib
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from launcher_b64 import LAUNCHER_B64  # universal Mach-O 启动器，可 ad-hoc 签名

BASE = Path(__file__).resolve().parent
APP_NAME = "进度台.app"
PROGRAM_FILES = ["server.py", "index.html", "selftest.py", "version.json",
                 "README.md", "Marvis提案提示词.md", "提案示例.json",
                 "start.sh", "start.bat", "update.sh", "update.bat",
                 "启动台账.command", "更新并重启.command", "make_app.py", "make_windows.py",
                 "launcher.c", "launcher_b64.py"]

LAUNCHER = """#!/bin/bash
# 进度台启动脚本（由 Mach-O 启动器 exec）：已在运行就直接开页面，不重复起服务
RES="$(cd "$(dirname "$0")/app" && pwd)"
if curl -s -m 2 "http://127.0.0.1:8765/api/version" >/dev/null 2>&1; then
  open "http://127.0.0.1:8765/"
  exit 0
fi
PY=""
for c in /usr/bin/python3 python3 /opt/homebrew/bin/python3 /usr/local/bin/python3; do
  if [ -x "$(command -v $c 2>/dev/null || echo $c)" ] && $c -c "import xml.parsers.expat" 2>/dev/null; then PY=$c; break; fi
done
if [ -z "$PY" ]; then
  osascript -e 'display alert "进度台" message "没找到可用的 Python3，请安装 python.org 官方版后重试。"' >/dev/null 2>&1
  exit 1
fi
cd "$RES"
export LEDGER_BUNDLE=1
exec "$PY" "$RES/server.py" --port 8765
"""

GUIDE = """进度台 使用说明

【Mac 安装（一次）】
1. 解压后把「进度台.app」拖到「应用程序」或桌面。
2. 第一次打开：右键点 app → 打开（未做 Apple 公证，系统会拦一次，右键打开后以后双击即可）。
3. 双击启动，浏览器自动打开台账页面；重复双击只开页面，不会重复起服务。
   若提示「已损坏或不完整」：打开「终端」，输入 xattr -dr com.apple.quarantine 后加空格，
   把「进度台.app」拖进终端窗口，回车，再双击打开（下载隔离属性导致，一次即可）。
4. 桌面快捷方式：app 本身放桌面就是快捷方式；或在「应用程序」里选中它按 ⌥⌘ 拖到桌面建替身，也可拖到 Dock 固定。

【数据在哪】
数据/备份/截图/API key 统一存 ~/.progress-ledger/，不在 app 里。
旧版散文件目录的数据首次启动自动迁移过去，不丢数据；app 可随便移动、覆盖更新。
程序首次启动自动固定到 ~/.progress-ledger/app/ 运行，app 本体只作启动器；
工具内「检查更新」只更新固定目录程序，永不写 app 包（macOS 隔离转位只读也不影响），
数据目录不动，更新后自动重启刷新。建议把 app 拖到「应用程序」或桌面再打开。

【Windows 员工】
1. 解压「进度台-Windows.zip」得到「进度台」文件夹。
2. 双击文件夹里的 start.bat，浏览器自动打开；黑色窗口使用期间不要关。
3. 右键 start.bat → 发送到 → 桌面快捷方式，以后双击桌面图标启动。
没装 Python 时脚本会提示：到 python.org 装 3.9+ 并勾选 Add python.exe to PATH
（微软商店的 python 假入口会被自动跳过）。数据固定存 %USERPROFILE%\\.progress-ledger\\。
"""


def _png(size):
    """纯标准库画一个图标 PNG：深蓝底 + 白色柱状图。"""
    rows = []
    for y in range(size):
        row = bytearray()
        for x in range(size):
            r = int(24 + 30 * y / size); g = int(70 + 40 * y / size); b = 190
            # 三根柱
            for i, h in enumerate((0.35, 0.55, 0.8)):
                x0 = size * (0.22 + i * 0.22); x1 = x0 + size * 0.13
                if x0 <= x <= x1 and y >= size * (0.85 - h) and y <= size * 0.85:
                    r, g, b = 255, 255, 255
            row += bytes((r, g, b, 255))
        rows.append(b"\x00" + bytes(row))
    raw = b"".join(rows)
    def chunk(tag, data):
        c = struct.pack(">I", len(data)) + tag + data
        return c + struct.pack(">I", zlib.crc32(tag + data) & 0xffffffff)
    ihdr = struct.pack(">IIBBBBB", size, size, 8, 6, 0, 0, 0)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr)
            + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


def _icns():
    parts = []
    for tag, size in ((b"ic07", 128), (b"ic08", 256), (b"ic09", 512), (b"ic10", 1024)):
        png = _png(size)
        parts.append(tag + struct.pack(">I", len(png) + 8) + png)
    body = b"".join(parts)
    return b"icns" + struct.pack(">I", len(body) + 8) + body


def sign_app(app):
    """ad-hoc 签名：未签名 app 带隔离属性时新 macOS 直接报「已损坏」。
    Mac 上用系统 codesign；Linux 云端用 rcodesign（环境变量 RCODESIGN 或 PATH）。都没有则警告。"""
    codesign = shutil.which("codesign")
    rcodesign = os.environ.get("RCODESIGN") or shutil.which("rcodesign")
    if sys.platform == "darwin" and codesign:
        subprocess.run([codesign, "--force", "--deep", "--sign", "-", str(app)],
                       check=True)
        subprocess.run([codesign, "--verify", "--deep", "--strict", str(app)],
                       check=True)
        print("已 ad-hoc 签名（codesign）并验证通过")
    elif rcodesign:
        subprocess.run([rcodesign, "sign", str(app)], check=True)
        print("已 ad-hoc 签名（rcodesign）")
    else:
        print("警告：无 codesign/rcodesign，app 未签名，下载后可能报「已损坏」，"
              "需按使用说明 xattr 去隔离")


def build(out_dir):
    out_dir = Path(out_dir)
    app = out_dir / APP_NAME
    if app.exists():
        shutil.rmtree(app)
    macos = app / "Contents" / "MacOS"
    res_app = app / "Contents" / "Resources" / "app"
    macos.mkdir(parents=True)
    res_app.mkdir(parents=True)
    launcher = macos / "ProgressLedger"
    launcher.write_bytes(base64.b64decode(LAUNCHER_B64))
    launcher.chmod(0o755)
    script = app / "Contents" / "Resources" / "launcher.sh"
    script.write_text(LAUNCHER, encoding="utf-8")
    script.chmod(0o755)
    for name in PROGRAM_FILES:
        src = BASE / name
        if src.exists():
            shutil.copy2(src, res_app / name)
    shutil.copytree(BASE / "vendor", res_app / "vendor",
                    ignore=shutil.ignore_patterns("__pycache__"))
    for f in res_app.iterdir():
        if f.suffix.lower() in (".command", ".sh", ".bat"):
            f.chmod(0o755)
    (app / "Contents" / "Resources" / "AppIcon.icns").write_bytes(_icns())
    ver = json.loads((BASE / "version.json").read_text(encoding="utf-8"))["version"]
    plist = {
        "CFBundleName": "进度台",
        "CFBundleDisplayName": "进度台",
        "CFBundleIdentifier": "com.jd.progress-ledger",
        "CFBundleVersion": ver,
        "CFBundleShortVersionString": ver,
        "CFBundleExecutable": "ProgressLedger",
        "CFBundleIconFile": "AppIcon",
        "CFBundlePackageType": "APPL",
        "LSMinimumSystemVersion": "11.0",
        "NSHighResolutionCapable": True,
    }
    with open(app / "Contents" / "Info.plist", "wb") as f:
        plistlib.dump(plist, f)
    guide = out_dir / "使用说明.txt"
    guide.write_text(GUIDE, encoding="utf-8")
    sign_app(app)
    zip_path = out_dir / "progress-mac.zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for f in sorted(app.rglob("*")):
            if f.is_file():
                info = zipfile.ZipInfo(str(f.relative_to(out_dir)))
                info.external_attr = (f.stat().st_mode & 0xFFFF) << 16
                info.compress_type = zipfile.ZIP_DEFLATED
                zf.writestr(info, f.read_bytes())
        info = zipfile.ZipInfo("使用说明.txt")
        info.external_attr = 0o644 << 16
        info.compress_type = zipfile.ZIP_DEFLATED
        zf.writestr(info, GUIDE.encode("utf-8"))
    return app, zip_path


if __name__ == "__main__":
    out = Path(sys.argv[1]) if len(sys.argv) > 1 else BASE.parent / "dist"
    app, zp = build(out)
    print(f"已打包：{app}")
    print(f"交付 zip：{zp}（{zp.stat().st_size} 字节）")

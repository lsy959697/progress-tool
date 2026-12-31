#!/usr/bin/env python3
"""把进度台打包成 Windows 单包「进度台」文件夹 zip。
用法：python3 make_windows.py [输出目录]   默认输出到 ../dist/
解压后双击 start.bat 启动；数据固定存 %USERPROFILE%\\.progress-ledger\\，
不在程序文件夹里，覆盖更新/换目录都不丢。不含任何真实数据/key。
"""
import shutil, sys, zipfile
from pathlib import Path

BASE = Path(__file__).resolve().parent
FOLDER = "进度台"
PROGRAM_FILES = ["server.py", "index.html", "selftest.py", "version.json",
                 "README.md", "Marvis提案提示词.md", "提案示例.json",
                 "start.bat", "update.bat", "make_windows.py"]

GUIDE = """进度台 使用说明（Windows）

【Windows 安装（一次）】
1. 把 zip 解压到桌面或文档，得到「进度台」文件夹（路径有中文/空格都可以）。
2. 打开文件夹，双击 start.bat，浏览器自动打开台账页面。
   - 黑色窗口是服务窗口，使用期间不要关；关掉即停止，下次双击再启动。
   - 重复双击只会打开页面，不会重复起服务。
3. 桌面快捷方式：右键 start.bat → 发送到 → 桌面快捷方式，以后双击桌面图标启动。

【第一次打不开 / 提示没找到 Python】
工具需要 Python 3.9+。到 https://www.python.org/downloads/ 下载安装，
安装时勾选「Add python.exe to PATH」。注意微软商店里的 python 是假入口，不算数，
启动脚本会自动识别并跳过它。装好后重新双击 start.bat。

【数据在哪】
数据/备份/截图/API key 统一存 %USERPROFILE%\\.progress-ledger\\（即 C:\\Users\\你的用户名\\.progress-ledger），
不在程序文件夹里。旧版散文件目录的数据首次启动自动迁移过去，不丢数据；
程序文件夹可随便移动、覆盖。更新优先用工具内「检查更新」，更新后自动重启刷新，
数据和 API key 保留。

【Mac 同事】
用「进度台.app」单包：拖到应用程序或桌面，第一次右键 → 打开，之后双击启动。
数据同样固定存 ~/.progress-ledger/。
"""


def build(out_dir):
    out_dir = Path(out_dir)
    root = out_dir / FOLDER
    if root.exists():
        shutil.rmtree(root)
    root.mkdir(parents=True)
    for name in PROGRAM_FILES:
        shutil.copy2(BASE / name, root / name)
    # vendor 内置依赖（openpyxl/certifi），排除 __pycache__
    shutil.copytree(BASE / "vendor", root / "vendor",
                    ignore=shutil.ignore_patterns("__pycache__", "*.pyc"))
    # 使用说明：UTF-8 BOM + CRLF，记事本打开不乱码
    (root / "使用说明.txt").write_bytes(
        b"\xef\xbb\xbf" + GUIDE.replace("\n", "\r\n").encode("utf-8"))
    # bat 强制 CRLF（cmd 对 LF 换行的 bat 会乱行）
    for bat in root.glob("*.bat"):
        data = bat.read_bytes().replace(b"\r\n", b"\n").replace(b"\n", b"\r\n")
        bat.write_bytes(data)
    zp = out_dir / "进度台-Windows.zip"
    if zp.exists():
        zp.unlink()
    with zipfile.ZipFile(zp, "w", zipfile.ZIP_DEFLATED) as zf:
        for f in sorted(root.rglob("*")):
            if f.is_file():
                zf.write(f, f.relative_to(out_dir))
    return root, zp


if __name__ == "__main__":
    out = Path(sys.argv[1]) if len(sys.argv) > 1 else BASE.parent / "dist"
    root, zp = build(out)
    print(f"Windows 包已生成：{zp}（{zp.stat().st_size // 1024}KB）")

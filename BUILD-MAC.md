# Mac 包构建（GitHub Actions 真机构建）

Muse 的 GitHub 集成没有 workflows 权限，workflow 文件需仓库主人在网页上建一次（约 2 分钟），之后每次发版自动在 macOS runner 上组装「进度台.app」、codesign ad-hoc 签名、发布 Release 资产 progress-mac.zip。

## 建 workflow（只做一次）
1. 打开 https://github.com/lsy959697/progress-tool/actions
2. 点「New workflow」→「set up a workflow yourself」
3. 文件名改成 build-mac.yml，删掉默认内容，粘贴下面全部内容
4. 点「Commit changes」提交到 main
5. 回 Actions 页，选「Build Mac App」→「Run workflow」手动跑一次
6. 成功后到 Releases 页下载 progress-mac.zip

之后每次 version.json 变更推送 main 会自动构建并更新 Release。

## workflow 内容
```yaml
name: Build Mac App

on:
  workflow_dispatch:
  push:
    branches: [main]
    paths:
      - "version.json"
      - "make_app.py"
      - "launcher.c"
      - "launcher_b64.py"
      - ".github/workflows/build-mac.yml"

permissions:
  contents: write

jobs:
  build-mac:
    runs-on: macos-latest
    steps:
      - uses: actions/checkout@v4

      - name: Build app bundle and ad-hoc sign
        run: |
          python3 make_app.py dist
          codesign --verify --deep --strict --verbose=2 "dist/进度台.app"
          codesign -dv "dist/进度台.app" 2>&1 | head -20
          ls -la dist

      - name: Package with ditto (preserve signature and exec bits)
        run: |
          cd dist
          rm -f progress-mac.zip
          ditto -c -k --sequesterRsrc --keepParent "进度台.app" progress-mac.zip
          ditto -c -k --sequesterRsrc "使用说明.txt" guide.zip
          # 合并说明文件进交付包：解压后 app + 使用说明.txt 并排
          mkdir -p pkg && cp -R "进度台.app" pkg/ && cp "使用说明.txt" pkg/
          ditto -c -k --sequesterRsrc pkg progress-mac.zip
          ls -la progress-mac.zip
          unzip -l progress-mac.zip | head -20

      - name: Publish Release asset
        env:
          GH_TOKEN: ${{ github.token }}
        run: |
          VER=$(python3 -c "import json;print(json.load(open('version.json'))['version'])")
          echo "version=$VER"
          if gh release view "v$VER" >/dev/null 2>&1; then
            gh release upload "v$VER" dist/progress-mac.zip --clobber
          else
            gh release create "v$VER" dist/progress-mac.zip \
              --title "进度台 v$VER" \
              --notes "Mac 单包：解压后把「进度台.app」拖到桌面/应用程序，第一次右键→打开。若报「已损坏」，终端执行 xattr -dr com.apple.quarantine 后拖 app 回车再双击。数据存 ~/.progress-ledger/，旧数据自动迁移。"
          fi
          gh release view "v$VER" --json assets,url
```

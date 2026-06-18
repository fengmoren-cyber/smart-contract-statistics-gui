# 智能合同周统计

把合同台账 Excel/CSV 生成按签署状态统计的周报 Excel。

## 本地运行

```bash
python3 -m pip install -r requirements.txt
python3 smart_contract_statistics_gui.py
```

## 本地打包 macOS App

```bash
chmod +x build_macos.sh
./build_macos.sh
```

生成文件在：

```text
dist/智能合同周统计.app
```

## GitHub 自动打包

这个仓库包含 `.github/workflows/build.yml`，推送到 GitHub 后可以在 Actions 里手动运行 `Build desktop apps`。

构建产物：

- Windows: `智能合同周统计.exe`
- macOS: `智能合同周统计.app`

注意：GitHub 可以构建 macOS `.app`，但未签名的 App 在其他 Mac 上第一次打开时可能会被系统拦截。正式分发需要 Apple Developer 证书做签名和 notarization。

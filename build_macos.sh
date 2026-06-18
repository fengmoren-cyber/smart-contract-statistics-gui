#!/usr/bin/env bash
set -euo pipefail

python3 -m PyInstaller \
  --noconfirm \
  --clean \
  --windowed \
  --name "智能合同周统计" \
  --exclude-module pandas.tests \
  --exclude-module matplotlib \
  --exclude-module pytest \
  smart_contract_statistics_gui.py

echo "已生成: dist/智能合同周统计.app"

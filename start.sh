#!/usr/bin/env bash
set -e
cd "$(dirname "$0")"
if ! python3 -c "import docx, pypdf" 2>/dev/null; then
  echo "首次运行，正在安装 python-docx 与 pypdf..."
  pip3 install -r requirements.txt
fi
echo "正在启动本地论文工作台..."
python3 server.py "$@"

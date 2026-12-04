#!/usr/bin/env bash
cd "$(dirname "$0")"
echo "=== Thesis Workbench Starting ==="
if ! command -v python3 >/dev/null 2>&1; then
  echo "[ERROR] 未检测到 python3，请先安装 Python 3。"
  read -p "按回车退出..."
  exit 1
fi
if ! python3 -c "import docx, pypdf" 2>/dev/null; then
  echo "首次运行，正在通过清华源安装依赖..."
  pip3 install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple || pip3 install -r requirements.txt
fi
echo "服务地址：http://127.0.0.1:8765"
python3 server.py "$@"
read -p "服务已结束，按回车退出..."

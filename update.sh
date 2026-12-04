#!/usr/bin/env bash
cd "$(dirname "$0")"
echo "正在从 GitHub 拉取最新版本..."
git pull origin main
read -p "同步完成，按回车退出..."

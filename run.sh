#!/usr/bin/env bash
# 全国标准信息公共服务平台 国家标准清单采集（Linux / macOS 启动脚本）
cd "$(dirname "$0")" || exit 1

echo "============================================================"
echo "  全国标准信息公共服务平台 国家标准清单采集"
echo "============================================================"

if ! command -v python3 >/dev/null 2>&1; then
    echo "[错误] 未检测到 python3，请先安装 Python 3.8+"
    exit 1
fi

echo "[1/2] 安装依赖..."
python3 -m pip install -r requirements.txt

echo "[2/2] 开始采集（推荐性国家标准）..."
python3 openstd_collector.py --category 2

echo "完成，结果文件：推荐性国家标准清单.xlsx"

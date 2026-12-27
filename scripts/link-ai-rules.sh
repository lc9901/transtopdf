#!/usr/bin/env sh
# 同步 .ai 规则到各 AI 工具的规则路径（与 link-ai-rules.bat 等价）
# 用法：sh scripts/link-ai-rules.sh [--tools=agents,claude] [--copy] [--check] [--force]
set -eu

SCRIPT_DIR=$(CDPATH= cd -- "$(dirname -- "$0")" && pwd)

if ! command -v node >/dev/null 2>&1; then
  echo "[ERROR] 未找到 node，请先安装 Node 18+" >&2
  exit 1
fi

exec node "$SCRIPT_DIR/link-ai-rules.mjs" "$@"

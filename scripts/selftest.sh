#!/usr/bin/env bash
# 用每个估值脚本 docstring 里的示例输入跑一遍，确认能出 Excel；装了 officecli 时顺便校验。
# 用法: bash selftest.sh
set -euo pipefail
cd "$(dirname "$0")"
tmp=$(mktemp -d)
trap 'rm -rf "$tmp"' EXIT

for f in dcf excess_return reit rnpv; do
  python3 - "$f.py" "$tmp/$f.json" <<'EOF'
import json, re, sys
doc = open(sys.argv[1], encoding="utf-8").read().split('"""')[1]
cfg = re.search(r"\{.*\n\}", doc, re.S).group(0)
json.loads(cfg)
open(sys.argv[2], "w", encoding="utf-8").write(cfg)
EOF
  echo "== $f"
  uv run --no-project --with openpyxl python "$f.py" "$tmp/$f.json" "$tmp/$f.xlsx" | head -3
  if command -v officecli >/dev/null; then
    officecli validate "$tmp/$f.xlsx" | tail -1
  fi
done
echo "全部通过"

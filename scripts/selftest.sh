#!/usr/bin/env bash
# 用每个估值脚本 docstring 里的示例输入跑一遍，确认能出 Excel；装了 officecli 时顺便校验。
# 用法: bash selftest.sh
set -euo pipefail
cd "$(dirname "$0")"
if [[ -n "${OPENPYXL_PYTHON:-}" ]]; then
  runner=("$OPENPYXL_PYTHON")
else
  runner=(uv run --no-project --with openpyxl python)
fi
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
  "${runner[@]}" "$f.py" "$tmp/$f.json" "$tmp/$f.xlsx" | head -20
  if command -v officecli >/dev/null; then
    officecli validate "$tmp/$f.xlsx" | tail -1
  fi
done
echo "== add_checks"
python3 - add_checks.py "$tmp/checks.json" <<'EOF'
import re, sys
doc = open(sys.argv[1], encoding="utf-8").read().split('"""')[1]
open(sys.argv[2], "w", encoding="utf-8").write(re.search(r"\[\n.*\n\]", doc, re.S).group(0))
EOF
"${runner[@]}" add_checks.py "$tmp/checks.json" "$tmp/dcf.xlsx"
if command -v officecli >/dev/null; then
  officecli validate "$tmp/dcf.xlsx" | tail -1
fi

echo "== beta（只测算法，不联网）"
python3 -c "
from beta import ols, blume
b, se, r2 = ols([1, 2, 3, 4], [3, 5, 7, 9])
assert abs(b - 2) < 1e-9 and se < 1e-6 and abs(r2 - 1) < 1e-9 and abs(blume(2) - 1.67) < 1e-9"
echo "== 估值复核、回报与压力测试"
"${runner[@]}" test_valuation_review.py
echo "全部通过"

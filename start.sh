#!/usr/bin/env bash
# 课程论文生成器 — macOS / Linux 启动脚本
set -u
cd "$(dirname "$0")"

echo
echo " ============================================"
echo "   课程论文生成器 - 启动中"
echo " ============================================"
echo

PY=""
FALLBACK=""

for cand in python3 python; do
  if command -v "$cand" >/dev/null 2>&1; then
    if "$cand" -c "import docx" >/dev/null 2>&1; then
      PY="$cand"
      break
    fi
    FALLBACK="$cand"
  fi
done

if [ -z "$PY" ] && [ -n "${FALLBACK:-}" ]; then
  echo " [!] 已找到 $FALLBACK，但缺少 python-docx，正在安装..."
  "$FALLBACK" -m pip install --quiet python-docx Pillow || true
  if "$FALLBACK" -c "import docx" >/dev/null 2>&1; then
    PY="$FALLBACK"
  fi
fi

if [ -z "$PY" ]; then
  cat <<'EOF'
 [X] 没有找到可用的 Python（需要 3.9+ 且安装了 python-docx）

 安装方法：
     python3 -m pip install python-docx Pillow

 然后重新运行： ./start.sh
EOF
  exit 1
fi

echo
echo " 正在启动服务，浏览器会自动打开。Ctrl+C 停止。"
echo
exec "$PY" app.py
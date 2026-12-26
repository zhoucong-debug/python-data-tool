#!/bin/zsh
set -eu
cd -- "${0:A:h}"
if [[ ! -x .venv/bin/python ]]; then
  echo "正在创建项目虚拟环境…"
  python3 -m venv .venv
fi
if ! .venv/bin/python -c 'import pandas, flask, openpyxl, xlsxwriter, xlrd, defusedxml' 2>/dev/null; then
  echo "首次启动需要安装依赖…"
  if command -v uv >/dev/null 2>&1; then
    UV_HTTP_TIMEOUT=240 uv pip install --native-tls --python .venv/bin/python --default-index https://pypi.org/simple -r requirements.txt
  else
    .venv/bin/python -m pip install -r requirements.txt
  fi
fi
exec .venv/bin/python app.py --open --port 0

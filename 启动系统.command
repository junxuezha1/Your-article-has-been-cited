#!/bin/zsh
cd -- "${0:A:h}" || exit 1
if [[ ! -x .venv/bin/python ]]; then
  print '未找到运行环境，请查看 Mac使用说明.md。'
  read '?按回车退出…'
  exit 1
fi
exec .venv/bin/python launch_mac.py

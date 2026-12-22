#!/bin/zsh
cd -- "${0:A:h}" || exit 1
exec /usr/local/bin/python3 -u "./3. 文本和相关性分析-加速版本.py" "$@"

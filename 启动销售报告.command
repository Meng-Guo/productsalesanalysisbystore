#!/bin/bash
# Use the verified Tk-enabled runtime, independent of Finder's PATH.
cd -- "$(dirname -- "$0")" || exit 1
PYTHON="/Library/Frameworks/Python.framework/Versions/3.13/bin/python3"

if [[ "${1:-}" == "--check" ]]; then
    "$PYTHON" -c 'import sys, tkinter, product_sales_reporter; print(sys.executable); print("Startup check OK")'
    exit $?
fi

LOG="$PWD/gui-startup.log"
printf 'Python: %s\nProject: %s\n' "$PYTHON" "$PWD" | /usr/bin/tee "$LOG"
"$PYTHON" -u "$PWD/product_sales_reporter.py" 2>&1 | /usr/bin/tee -a "$LOG"
status=${PIPESTATUS[0]}
if [[ "$status" -ne 0 ]]; then
    printf '\n启动失败，错误日志：%s\n请将日志内容发给维护人员。\n' "$LOG"
    read -r -p "按回车关闭窗口..." _
fi
exit "$status"

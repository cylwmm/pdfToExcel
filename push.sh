#!/usr/bin/env bash
# 一键推送：配好仓库地址后执行本脚本。
# 用法：
#   ./push.sh https://github.com/你的用户名/pdfToExcel.git
# 不传参数时，使用已配置的 origin。
set -euo pipefail
cd "$(dirname "$0")"

if [ $# -ge 1 ]; then
    url="$1"
    if git remote get-url origin >/dev/null 2>&1; then
        git remote set-url origin "$url"
    else
        git remote add origin "$url"
    fi
    echo "已设置远程仓库：$url"
fi

url="$(git remote get-url origin 2>/dev/null || true)"
if [ -z "$url" ]; then
    echo "错误：还没有配置远程仓库。请执行 ./push.sh <仓库地址>" >&2
    exit 1
fi
case "$url" in
    *GITHUB_USERNAME*)
        echo "错误：远程地址还是占位符：$url" >&2
        echo "请执行：./push.sh https://github.com/你的用户名/pdfToExcel.git" >&2
        exit 1
        ;;
esac

# 推送前再确认一次敏感文件没有被跟踪
leaked="$(git ls-files | grep -E '^pdf/|\.venv/|\.idea/|^dist/|^build/' || true)"
if [ -n "$leaked" ]; then
    echo "错误：以下不该提交的文件被 Git 跟踪了，请先处理：" >&2
    echo "$leaked" >&2
    exit 1
fi

branch="$(git branch --show-current)"
echo "推送 $branch → $url"
git push -u origin "$branch"

echo
echo "推送完成。"
echo "接下来在 GitHub 仓库页面 → Actions → build-windows → Run workflow，"
echo "即可在云端打出 Windows 单文件 exe 并下载。"

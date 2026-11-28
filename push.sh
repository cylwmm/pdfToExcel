#!/usr/bin/env bash
# 一键推送：配好仓库地址后执行本脚本。
# 用法：
#   ./push.sh https://github.com/你的用户名/pdfToExcel.git
#   GH_TOKEN=xxx ./push.sh                     # 临时覆盖 .env 里的 token
# 不传参数时，使用已配置的 origin。
#
# token 优先从环境变量取，其次读同目录的 .env（该文件已被 .gitignore 排除）。
set -euo pipefail
cd "$(dirname "$0")"

if [ -z "${GH_TOKEN:-}" ] && [ -f .env ]; then
    # 只取 GH_TOKEN= 那一行，不 source 整个文件，避免执行任意内容
    GH_TOKEN="$(sed -n 's/^[[:space:]]*GH_TOKEN[[:space:]]*=[[:space:]]*//p' .env | head -1 | tr -d '\r')"
    export GH_TOKEN
fi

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

# 推送前确认敏感文件没有被跟踪
leaked="$(git ls-files | grep -E '^pdf/|\.venv/|\.idea/|^dist/|^build/|\.ghtok' || true)"
if [ -n "$leaked" ]; then
    echo "错误：以下不该提交的文件被 Git 跟踪了，请先处理：" >&2
    echo "$leaked" >&2
    exit 1
fi

branch="$(git branch --show-current)"
echo "推送 $branch → $url"

# 有 GH_TOKEN 就走免交互推送；否则用 git 默认的凭据流程
if [ -n "${GH_TOKEN:-}" ]; then
    clean_url="$(printf '%s' "$url" | sed -E 's#https://[^@]*@#https://#')"
    remote_path="${clean_url#https://github.com/}"
    # 环境里设了 GIT_TERMINAL_PROMPT=0 / SSH_ASKPASS=/usr/bin/false，
    # 必须清掉并临时关掉 credential.helper，token 才会生效。
    env -u GIT_TERMINAL_PROMPT -u SSH_ASKPASS -u GIT_ASKPASS \
        git -c credential.helper= \
        push "https://x-access-token:${GH_TOKEN}@github.com/${remote_path}" "$branch:${branch}"
else
    git push -u origin "$branch"
fi

echo
echo "推送完成。"
echo "接下来在 GitHub 仓库页面 → Actions → build-windows → Run workflow，"
echo "即可在云端打出 Windows 单文件 exe 并下载。"

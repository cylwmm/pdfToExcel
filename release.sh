#!/usr/bin/env bash
# 一键发版：提交改动 → 推 main → 打 tag → 推 tag（触发云端构建并挂 Release）。
#
# 用法：
#   ./release.sh 1.1.2 "修复某某问题"           # 提交 + 推 main + 打 tag + 推 tag
#   ./release.sh 1.1.2 "说明" --dry-run         # 只打印将要做什么，不动仓库
#   ./release.sh                                # 只推送现有提交（不提交、不打 tag）
#
# token 来源：环境变量 GH_TOKEN > 同目录 .env（已被 .gitignore 排除）。
#
# 为什么要单独一个脚本：这个环境里 GIT_TERMINAL_PROMPT=0 且
# SSH_ASKPASS=/usr/bin/false，直接 `git push origin <tag>` 会报
# "could not read Username"。必须显式带上 token 并清掉这两个变量。
set -euo pipefail
cd "$(dirname "$0")"

# ---------- token ----------
if [ -z "${GH_TOKEN:-}" ] && [ -f .env ]; then
    GH_TOKEN="$(sed -n 's/^[[:space:]]*GH_TOKEN[[:space:]]*=[[:space:]]*//p' .env | head -1 | tr -d '\r')"
fi
if [ -z "${GH_TOKEN:-}" ]; then
    echo "错误：没有 token。请把 GH_TOKEN=xxx 写进 .env，或 export GH_TOKEN=xxx" >&2
    exit 1
fi

# ---------- 远程地址 ----------
url="$(git remote get-url origin 2>/dev/null || true)"
case "$url" in
    *github.com*) ;;
    *) echo "错误：origin 不是 GitHub 仓库地址：${url:-（未设置）}" >&2; exit 1 ;;
esac
clean_url="$(printf '%s' "$url" | sed -E 's#https://[^@]*@#https://#')"
remote_path="${clean_url#https://github.com/}"
auth_url="https://x-access-token:${GH_TOKEN}@github.com/${remote_path}"

# 统一的推送函数：清掉会阻止认证的环境变量
git_push() {
    env -u GIT_TERMINAL_PROMPT -u SSH_ASKPASS -u GIT_ASKPASS \
        git -c credential.helper= push "$auth_url" "$@"
}

# ---------- 敏感文件检查 ----------
leaked="$(git ls-files | grep -E '^pdf/|\.venv/|\.idea/|^dist/|^build/|^release/|\.ghtok|(^|/)\.env$' || true)"
if [ -n "$leaked" ]; then
    echo "错误：以下文件不该被 Git 跟踪，请先处理：" >&2
    echo "$leaked" >&2
    exit 1
fi

# ---------- 参数 ----------
DRY_RUN=0
ARGS=()
for a in "$@"; do
    case "$a" in
        --dry-run|-n) DRY_RUN=1 ;;
        *) ARGS+=("$a") ;;
    esac
done
VERSION="${ARGS[0]:-}"
MESSAGE="${ARGS[1]:-}"

if [ -n "$VERSION" ]; then
    case "$VERSION" in
        v*) TAG="$VERSION" ;;
        *)  TAG="v$VERSION" ;;
    esac
    # 版本号必须与 launcher.py 里的 APP_VERSION 一致，
    # 否则「换新 exe 仍跑旧逻辑」这类缓存问题会重现（虽有载荷指纹兜底，
    # 但版本号对不上会让用户困惑哪个版本在跑）。
    app_version="$(sed -n 's/^APP_VERSION[[:space:]]*=[[:space:]]*"\(.*\)"/\1/p' launcher.py | head -1)"
    if [ "v$app_version" != "$TAG" ]; then
        echo "提示：launcher.py 的 APP_VERSION=${app_version}，与 ${TAG} 不一致。"
        echo "      建议改成 ${TAG} 后再发版（解包目录会按版本号分目录）。"
    fi
fi

# ---------- 1. 提交 ----------
if [ -n "$(git status --porcelain)" ]; then
    if [ -z "$MESSAGE" ]; then
        echo "错误：有未提交的改动，请传入提交说明：./release.sh <版本号> \"说明\"" >&2
        git status --short >&2
        exit 1
    fi
    echo "=== 提交改动 ==="
    git status --short
    if [ "$DRY_RUN" = 1 ]; then
        echo "[dry-run] 将提交：$MESSAGE"
    else
        git add -A
        git commit -q -m "$MESSAGE" \
            --author="yulong.cai <yulong.cai@example.com>"
        git log --oneline -1
    fi
fi

# ---------- 2. 推 main ----------
branch="$(git branch --show-current)"
echo
echo "=== 推送 $branch ==="
if [ "$DRY_RUN" = 1 ]; then
    echo "[dry-run] 将推送 $branch 到 $clean_url"
else
    git_push "HEAD:${branch}"
    git fetch origin "$branch" -q
fi

# ---------- 3. 打 tag ----------
if [ -n "${TAG:-}" ]; then
    if git rev-parse "$TAG" >/dev/null 2>&1; then
        echo
        echo "错误：tag $TAG 已存在。删掉重打请执行：git tag -d $TAG && git push --delete origin $TAG" >&2
        exit 1
    fi
    echo
    echo "=== 打 tag $TAG ==="
    if [ "$DRY_RUN" = 1 ]; then
        echo "[dry-run] 将创建并推送 tag $TAG"
    else
        git tag -a "$TAG" -m "${MESSAGE:-$TAG}"
        git_push "$TAG"
    fi
fi

echo
if [ "$DRY_RUN" = 1 ]; then
    echo "=== dry-run 结束，仓库未改动 ==="
    exit 0
fi
echo "=== 完成 ==="
[ -n "${TAG:-}" ] && echo "tag: $TAG"
echo "构建在 GitHub Actions 里跑（约 2 分钟），完成后自动挂到 Release。"
# 去掉 .git 后缀，否则链接打不开
web_url="${clean_url%.git}"
echo "查看构建：${web_url}/actions"
echo "下载成品：${web_url}/releases"

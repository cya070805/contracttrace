#!/usr/bin/env bash
# ContractTrace installer for a fresh Linux box (Aliyun / Tencent Cloud / any VM).
#
# Two ways to use it:
#   1) from an extracted tarball (no network to GitHub needed):
#        tar xzf contracttrace.tar.gz && cd contracttrace
#        sudo bash deploy/install.sh 7860 sk-yourkey
#   2) standalone (clones from GitHub):
#        curl -fsSL <url> -o /tmp/ct.sh && sudo bash /tmp/ct.sh 7860 sk-yourkey
#
# args:  [port=7860] [api_key optional]        re-run to update
set -euo pipefail

PORT="${1:-7860}"
API_KEY="${2:-${LLM_API_KEY:-}}"
SERVICE="contracttrace"
RUN_USER="${RUN_USER:-contracttrace}"

say() { printf '\n==> %s\n' "$*"; }

# ---- where is the code? -----------------------------------------------------
SELF_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" 2>/dev/null && pwd || echo /tmp)"
REPO_ROOT="$(cd "$SELF_DIR/.." 2>/dev/null && pwd || echo "")"
if [ -n "$REPO_ROOT" ] && [ -f "$REPO_ROOT/app.py" ] && [ -f "$REPO_ROOT/engine.py" ]; then
  MODE="local"
  APP_DIR="${APP_DIR:-$REPO_ROOT}"
else
  MODE="git"
  APP_DIR="${APP_DIR:-/opt/contracttrace}"
  REPO="${REPO:-https://github.com/cya070805/contracttrace.git}"
fi
echo "mode=$MODE  app_dir=$APP_DIR  port=$PORT  key=$([ -n "$API_KEY" ] && echo set || echo none)"

say "1/6 install system packages"
PKG_MGR=""
if command -v apt-get >/dev/null 2>&1; then PKG_MGR=apt
elif command -v dnf >/dev/null 2>&1; then PKG_MGR=dnf
elif command -v yum >/dev/null 2>&1; then PKG_MGR=yum
else echo "!! no apt/dnf/yum found; install python3 + git by hand" >&2; exit 1; fi

if [ "$PKG_MGR" = apt ]; then
  apt-get update -qq
  DEBIAN_FRONTEND=noninteractive apt-get install -y -qq python3 python3-venv python3-pip git curl ca-certificates
else
  "$PKG_MGR" install -y -q python3 python3-pip git curl ca-certificates
fi

say "2/6 check python version"
PYV="$(python3 -c 'import sys;print("%d.%d"%sys.version_info[:2])')"
echo "python3 = $PYV"
case "$PYV" in
  3.[0-7]) echo "!! need python 3.8+, upgrade python3 first" >&2; exit 1 ;;
esac

if [ "$MODE" = git ]; then
  say "3/6 fetch code -> $APP_DIR"
  if [ -d "$APP_DIR/.git" ]; then
    git -C "$APP_DIR" fetch --depth 1 origin main
    git -C "$APP_DIR" reset --hard origin/main
  else
    rm -rf "$APP_DIR"
    git clone --depth 1 "$REPO" "$APP_DIR"
  fi
else
  say "3/6 use code in place: $APP_DIR"
fi

say "4/6 create venv and install requirements"
rm -rf "$APP_DIR/.venv"
python3 -m venv "$APP_DIR/.venv"
"$APP_DIR/.venv/bin/pip" -q install --upgrade pip 2>/dev/null || true
if ! "$APP_DIR/.venv/bin/pip" -q install -r "$APP_DIR/requirements.txt"; then
  echo "pypi slow, retry with aliyun mirror"
  "$APP_DIR/.venv/bin/pip" -q install -i https://mirrors.aliyun.com/pypi/simple/ \
      --trusted-host mirrors.aliyun.com -r "$APP_DIR/requirements.txt"
fi

say "5/6 systemd unit ($SERVICE, port $PORT)"
if ! id -u "$RUN_USER" >/dev/null 2>&1; then
  useradd --system --create-home --shell /usr/sbin/nologin "$RUN_USER" 2>/dev/null \
    || useradd --system --create-home "$RUN_USER"
fi
mkdir -p "$APP_DIR/runs_app"   # 资料_在线 交给程序自己从 资料/ 复制，别预先建空目录
chown -R "$RUN_USER" "$APP_DIR"

KEY_LINE=""
if [ -n "$API_KEY" ]; then
  KEY_LINE="Environment=LLM_API_KEY=$API_KEY"
fi

cat > "/etc/systemd/system/$SERVICE.service" <<EOF
[Unit]
Description=ContractTrace hackathon prototype
After=network.target

[Service]
Type=simple
User=$RUN_USER
WorkingDirectory=$APP_DIR
Environment=HOST=0.0.0.0
Environment=PORT=$PORT
Environment=PYTHONIOENCODING=utf-8
$KEY_LINE
ExecStart=$APP_DIR/.venv/bin/python app.py
Restart=always
RestartSec=3

[Install]
WantedBy=multi-user.target
EOF

# 关键：更新代码后必须 restart。enable --now 对已在运行的服务是空操作，
# 旧进程会继续用内存里的旧代码，看起来像“改了没生效”。
systemctl daemon-reload
systemctl enable "$SERVICE" >/dev/null 2>&1 || true
systemctl restart "$SERVICE"
sleep 3

if command -v firewall-cmd >/dev/null 2>&1 && firewall-cmd --state >/dev/null 2>&1; then
  firewall-cmd --permanent --add-port="$PORT/tcp" >/dev/null && firewall-cmd --reload >/dev/null
  echo "firewalld: opened $PORT/tcp"
fi
if command -v ufw >/dev/null 2>&1 && ufw status 2>/dev/null | grep -q "Status: active"; then
  ufw allow "$PORT/tcp" >/dev/null && echo "ufw: opened $PORT/tcp"
fi

say "6/6 self check"
CODE="$(curl -s -o /dev/null -w '%{http_code}' "http://127.0.0.1:$PORT/" || true)"
echo "local HTTP status: ${CODE:-none}"
PAGE="$(curl -s "http://127.0.0.1:$PORT/" || true)"
if printf '%s' "$PAGE" | grep -q "材料片段"; then
  echo "page check: ok (sample materials loaded)"
elif [ "$CODE" = "200" ]; then
  echo "!! page is up but analysis looks empty; make sure 资料_在线 is not an empty dir" >&2
  echo "   fix: rm -rf $APP_DIR/资料_在线 $APP_DIR/runs_app && systemctl restart $SERVICE" >&2
  CODE="empty"
fi

if [ "$CODE" = "200" ]; then
  cat <<EOF

  Done.  Open:  http://<public-ip>:$PORT/

  Remember the cloud security group (Aliyun: 安全组 -> 入方向 -> TCP $PORT, 0.0.0.0/0).

  Logs:    journalctl -u $SERVICE -n 80 --no-pager -f
  Restart: systemctl restart $SERVICE
  Update:  re-run this script
EOF
else
  echo "!! service did not answer, check: journalctl -u $SERVICE -n 80 --no-pager" >&2
  tail -20 "$APP_DIR/runs_app/latest.json" 2>/dev/null || true
  exit 1
fi

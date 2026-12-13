#!/usr/bin/env bash
# ContractTrace one-shot installer for a fresh Linux box.
#   sudo bash deploy/install.sh [port]        # default 7860
# Re-run the same command to update to the latest commit.
set -euo pipefail

PORT="${1:-7860}"
APP_DIR="${APP_DIR:-/opt/contracttrace}"
REPO="${REPO:-https://github.com/cya070805/contracttrace.git}"
SERVICE="contracttrace"
RUN_USER="${RUN_USER:-contracttrace}"

say() { printf '\n==> %s\n' "$*"; }

say "1/6 install system packages"
if command -v apt-get >/dev/null 2>&1; then
  apt-get update -qq
  DEBIAN_FRONTEND=noninteractive apt-get install -y -qq python3 python3-venv python3-pip git curl
elif command -v dnf >/dev/null 2>&1; then
  dnf install -y -q python3 python3-pip git curl
elif command -v yum >/dev/null 2>&1; then
  yum install -y -q python3 python3-pip git curl
else
  echo "!! no apt/dnf/yum found; please install python3, pip and git by hand" >&2
  exit 1
fi

say "2/6 check python version"
PYV="$(python3 -c 'import sys;print("%d.%d"%sys.version_info[:2])')"
echo "python3 = $PYV"
case "$PYV" in
  3.[0-7]) echo "!! need python 3.8 or newer, please upgrade python3 first" >&2; exit 1 ;;
esac

say "3/6 fetch code -> $APP_DIR"
if [ -d "$APP_DIR/.git" ]; then
  git -C "$APP_DIR" fetch --depth 1 origin main
  git -C "$APP_DIR" reset --hard origin/main
else
  rm -rf "$APP_DIR"
  git clone --depth 1 "$REPO" "$APP_DIR"
fi

say "4/6 create venv and install requirements"
python3 -m venv "$APP_DIR/.venv"
"$APP_DIR/.venv/bin/pip" -q install --upgrade pip
"$APP_DIR/.venv/bin/pip" -q install -r "$APP_DIR/requirements.txt"

say "5/6 systemd unit ($SERVICE, port $PORT)"
if ! id -u "$RUN_USER" >/dev/null 2>&1; then
  useradd --system --create-home --shell /usr/sbin/nologin "$RUN_USER" 2>/dev/null \
    || useradd --system --create-home "$RUN_USER"
fi
mkdir -p "$APP_DIR/资料_在线" "$APP_DIR/runs_app"
chown -R "$RUN_USER" "$APP_DIR"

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
# Uncomment and fill in to enable LLM annotations:
#Environment=LLM_API_KEY=sk-xxxxxxxxxxxxxxxx
ExecStart=$APP_DIR/.venv/bin/python app.py
Restart=always
RestartSec=3

[Install]
WantedBy=multi-user.target
EOF

systemctl daemon-reload
systemctl enable --now "$SERVICE" >/dev/null
sleep 2

if command -v firewall-cmd >/dev/null 2>&1 && firewall-cmd --state >/dev/null 2>&1; then
  firewall-cmd --permanent --add-port="$PORT/tcp" >/dev/null && firewall-cmd --reload >/dev/null
  echo "firewalld: opened $PORT/tcp"
fi
if command -v ufw >/dev/null 2>&1 && ufw status 2>/dev/null | grep -q "Status: active"; then
  ufw allow "$PORT/tcp" >/dev/null && echo "ufw: opened $PORT/tcp"
fi

say "6/6 self check"
systemctl --no-pager --lines=8 status "$SERVICE" || true
CODE="$(curl -s -o /dev/null -w '%{http_code}' "http://127.0.0.1:$PORT/" || true)"
echo "local HTTP status: ${CODE:-none}"

if [ "$CODE" = "200" ]; then
  cat <<EOF

  Done.  Open:  http://<public-ip>:$PORT/

  Do not forget the cloud firewall / security group:
  open TCP $PORT for 0.0.0.0/0 in the console (Aliyun: 安全组 -> 入方向 -> 添加规则).

  Logs:    journalctl -u $SERVICE -n 80 --no-pager -f
  Restart: systemctl restart $SERVICE
  Update:  sudo bash $APP_DIR/deploy/install.sh $PORT
EOF
else
  echo "!! service did not answer, check: journalctl -u $SERVICE -n 80 --no-pager" >&2
  exit 1
fi

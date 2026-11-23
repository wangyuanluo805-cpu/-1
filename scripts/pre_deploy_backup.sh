#!/bin/bash
set -euo pipefail
cd /opt/trademark-web
PASS=/opt/scripts/.backup_pass
test -s "$PASS" || { echo "FATAL: 密钥文件不存在"; exit 1; }
TS=$(date +%Y%m%d-%H%M%S)
D=/opt/trademark-web/.predeploy
mkdir -p "$D"
sqlite3 trademark.db ".backup $D/_tmp.db"
openssl enc -aes-256-cbc -pbkdf2 -salt -pass file:"$PASS" \
  -in "$D/_tmp.db" -out "$D/trademark.predeploy.$TS.enc"
rm -f "$D/_tmp.db"
# 只保留最近 5 份
ls -1t "$D"/trademark.predeploy.*.enc 2>/dev/null | tail -n +6 | xargs -r rm -f
echo "OK $D/trademark.predeploy.$TS.enc"
ls -l "$D" | tail -6

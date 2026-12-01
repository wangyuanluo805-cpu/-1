#!/bin/bash
# 部署前门禁：备份 → 冒烟 → 通过才继续。
# 备份落 ./backups/YYYYMMDD_HHMM_<短md5>.db，保留最近 10 份；
# 目录总量 > 200MB 时自动删最旧（磁盘曾告急）。
# 用法：  ./scripts/deploy_gate.sh && systemctl restart trademark-web
set -euo pipefail
cd /opt/trademark-web

BK=./backups
mkdir -p "$BK"
chmod 700 "$BK"

# 1) 明文快照（sqlite3 .backup 保证一致性）→ ./backups/YYYYMMDD_HHMM_<短md5>.db
TMP="$BK/.tmp_$$.db"
sqlite3 trademark.db ".backup $TMP"
SHORT=$(md5sum "$TMP" | cut -c1-8)
OUT="$BK/$(date +%Y%m%d_%H%M)_${SHORT}.db"
mv "$TMP" "$OUT"
chmod 600 "$OUT"
echo "BACKUP $OUT"

# 2) 保留最近 10 份
shopt -s nullglob
mapfile -t ALL < <(ls -1t "$BK"/*.db 2>/dev/null)
if [ "${#ALL[@]}" -gt 10 ]; then
  for f in "${ALL[@]:10}"; do rm -f "$f"; done
fi
shopt -u nullglob

# 3) 总量 > 200MB 自动删最旧（至少保留 1 份）
while [ "$(du -sm "$BK" | cut -f1)" -gt 200 ]; do
  victim=$(ls -1t "$BK"/*.db 2>/dev/null | tail -n 1 || true)
  [ -z "${victim:-}" ] && break
  # 不删刚生成的这一份
  if [ "$victim" = "$OUT" ]; then break; fi
  rm -f "$victim"
done

# 4) 附加加密备份（如密钥存在，best-effort，失败不阻断）
if [ -s /opt/scripts/.backup_pass ]; then
  bash scripts/pre_deploy_backup.sh >/dev/null 2>&1 || echo "WARN: 加密备份跳过"
fi

# 5) 冒烟，通过才 GO
echo "--- SMOKE ---"
if python3 scripts/deploy_smoke.py; then
  echo "GATE: GO"
else
  echo "GATE: NO-GO (冒烟未过，禁止继续部署)"
  exit 1
fi

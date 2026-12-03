#!/bin/sh
# 每天导出一次 KV（crontab：0 3 * * * /data/xlfp-server/app/backup.sh），保留 60 天。
# /data 每天 3:30 还会被系统备份到 /backup；异地备份另做。
set -e
DIR=/data/xlfp-server/backups
mkdir -p "$DIR"
F="$DIR/kv-$(date +%Y%m%d).json.gz"
curl -fsS -m 120 http://127.0.0.1:8789/export | gzip > "$F.tmp" && mv "$F.tmp" "$F"
chmod 600 "$F"
find "$DIR" -name 'kv-*.json.gz' -mtime +60 -delete

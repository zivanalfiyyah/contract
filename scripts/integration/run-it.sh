#!/bin/bash
# Uji integrasi API pada database Postgres UJI terpisah (default clm_it — DIHAPUS & dibuat ulang tiap kali).
# Pakai: PG_ADMIN_URL=postgresql://user:pass@localhost/postgres IT_DB=clm_it bash scripts/integration/run-it.sh
set -e
ADMIN=${PG_ADMIN_URL:-postgresql://clm:clm@localhost/clm}
IT_DB=${IT_DB:-clm_it}
IT=${ADMIN%/*}/$IT_DB
ROOT=$(cd "$(dirname "$0")/../.." && pwd)
PORT=${IT_PORT:-3999}
export OO_SECRET=it-oo-secret-it-oo-secret
psql "$ADMIN" -qc "DROP DATABASE IF EXISTS $IT_DB" -c "CREATE DATABASE $IT_DB"
cd "$ROOT"
stop() { [ -n "$PID" ] && kill -- -"$PID" 2>/dev/null || true; sleep 2; }
start() {
  DATABASE_URL=$IT JWT_SECRET=it-secret-it-secret-it-secret-it PORT=$PORT NODE_ENV=development \
  ONLYOFFICE_URL=http://localhost:${DS_PORT:-3998} ONLYOFFICE_JWT_SECRET=$OO_SECRET ONLYOFFICE_APP_URL=http://localhost:$PORT \
  setsid npx tsx server.ts > /tmp/it-server.log 2>&1 &
  PID=$!
  for i in $(seq 1 90); do curl -sf localhost:$PORT/api/health >/dev/null 2>&1 && return 0; sleep 1; done
  echo "server tidak hidup"; tail -20 /tmp/it-server.log; exit 1
}
trap stop EXIT
start; sleep 3; stop
HASH=$(node -e "console.log(require('bcryptjs').hashSync('Review2#2026',10))")
psql "$IT" -q -v h="$HASH" <<'SQL'
INSERT INTO users (id, data) VALUES ('usr-rev2', jsonb_build_object('id','usr-rev2','tenantId','t-01','name','Rina Reviewer','email','rina@semesta.co','role','manajemen','active',true,'createdAt',now()::text,'passwordHash',:'h'));
INSERT INTO contracts (id, data) SELECT 'ctr-it-parent', (data || jsonb_build_object('id','ctr-it-parent','contractNumber','IT/PARENT/1','status','Aktif','title','Kontrak Induk Uji')) FROM contracts WHERE data->>'tenantId'='t-01' LIMIT 1;
SQL
start
case "${IT_SCRIPT:-it-scenarios.mjs}" in
  *.ts) IT_BASE=http://localhost:$PORT ONLYOFFICE_JWT_SECRET=$OO_SECRET npx tsx scripts/integration/$IT_SCRIPT ;;
  *) IT_BASE=http://localhost:$PORT node scripts/integration/${IT_SCRIPT:-it-scenarios.mjs} ;;
esac

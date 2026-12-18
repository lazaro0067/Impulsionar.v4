#!/usr/bin/env bash
# Atualiza o Impulsionar com a última versão do GitHub (sem perder dados).
set -e
cd /opt/impulsionar
ARQS="-f hospedagem/docker-compose.junto.yml"; grep -q "^REDE_CADDY=" .env && ARQS="$ARQS -f hospedagem/docker-compose.rede.yml"
bash hospedagem/backup.sh
git pull --ff-only
docker compose --env-file .env $ARQS up -d --build
docker image prune -f >/dev/null
# limpa as sobras das montagens, guardando só 3 GB (deixa as próximas atualizações rápidas)
docker builder prune -f --reserved-space 3GB >/dev/null 2>&1 || docker builder prune -f --keep-storage 3GB >/dev/null 2>&1 || docker builder prune -f --filter until=72h >/dev/null 2>&1 || true
echo "✅ Atualizado."

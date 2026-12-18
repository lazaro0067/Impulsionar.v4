#!/usr/bin/env bash
# Atualiza o Impulsionar com a última versão do GitHub (sem perder dados).
set -e
cd /opt/impulsionar
ARQS="-f hospedagem/docker-compose.junto.yml"; grep -q "^REDE_CADDY=" .env && ARQS="$ARQS -f hospedagem/docker-compose.rede.yml"
bash hospedagem/backup.sh
git pull --ff-only
docker compose --env-file .env $ARQS up -d --build
docker image prune -f >/dev/null
echo "✅ Atualizado."

#!/usr/bin/env bash
# Atualiza o Impulsionar com a última versão do GitHub (sem perder dados).
set -e
cd /opt/impulsionar
bash hospedagem/backup.sh
git pull
docker compose --env-file .env -f hospedagem/docker-compose.junto.yml up -d --build
docker image prune -f >/dev/null
echo "✅ Atualizado."

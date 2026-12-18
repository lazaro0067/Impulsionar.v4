#!/usr/bin/env bash
# Reinicia o Impulsionar (depois de mudar o .env)
cd /opt/impulsionar && ARQS="-f hospedagem/docker-compose.junto.yml"; grep -q "^REDE_CADDY=" .env && ARQS="$ARQS -f hospedagem/docker-compose.rede.yml"; docker compose --env-file .env $ARQS up -d --force-recreate && echo "✅ Reiniciado."

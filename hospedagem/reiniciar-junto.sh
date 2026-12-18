#!/usr/bin/env bash
# Reinicia o Impulsionar (depois de mudar o .env)
cd /opt/impulsionar && docker compose --env-file .env -f hospedagem/docker-compose.junto.yml up -d --force-recreate && echo "✅ Reiniciado."

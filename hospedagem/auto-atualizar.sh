#!/usr/bin/env bash
# Roda sozinho a cada 2 minutos (cron). Se tiver versão nova no GitHub, atualiza o Impulsionar.
# Assim, deu Push no GitHub Desktop → em até 2 min a VPS já está com a versão nova (igual ao Railway).
cd /opt/impulsionar || exit 0
exec 9>/tmp/impulsionar-auto.lock
flock -n 9 || exit 0                       # se já estiver atualizando, não começa outra
# Guarda: o site do Impulsionar precisa continuar no Caddy do Ecossistema (se alguém recriar o Caddyfile, religa sozinho)
if grep -q '^REDE_CADDY=' .env 2>/dev/null; then
  CADDY=$(docker ps --format '{{.Names}} {{.Image}}' | awk '$2 ~ /^caddy/ {print $1; exit}')
  if [ -n "$CADDY" ] && [ "$(docker exec "$CADDY" grep -c 'Impulsionar V4' /etc/caddy/Caddyfile 2>/dev/null)" = "0" ]; then
    echo "$(date '+%F %T') Caddy sem o Impulsionar: religando..."
    bash hospedagem/ligar-caddy-eco.sh >/dev/null 2>&1 && echo "$(date '+%F %T') ✅ Caddy religado"
  fi
fi
git fetch -q origin main || exit 0
[ "$(git rev-parse HEAD)" = "$(git rev-parse origin/main)" ] && exit 0
echo "$(date '+%F %T') versão nova $(git rev-parse --short origin/main): atualizando..."
if bash hospedagem/atualizar-junto.sh; then
  echo "$(date '+%F %T') ✅ atualizado"
else
  echo "$(date '+%F %T') !! falhou — veja: docker compose -f hospedagem/docker-compose.junto.yml logs --tail 50"
fi

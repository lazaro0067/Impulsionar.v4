#!/usr/bin/env bash
# Instala o Impulsionar V4 numa VPS que JÁ TEM outro sistema rodando (ex.: o Ecossistema).
# Não mexe no outro sistema: só adiciona o site do Impulsionar no Nginx/Caddy que já existe.
# Uso (como root, na VPS):  bash instalar-junto.sh
set -e
echo "=== Impulsionar V4 — instalação na VPS compartilhada ==="
read -rp "Domínio [impulsionarv4.com.br]: " DOMINIO; DOMINIO=${DOMINIO:-impulsionarv4.com.br}
read -rp "Repositório [https://github.com/lazaro0067/Impulsionar.v4.git]: " REPO; REPO=${REPO:-https://github.com/lazaro0067/Impulsionar.v4.git}
read -rsp "Token do GitHub (só leitura; vazio se o repositório for público): " TOKEN; echo

command -v git >/dev/null || apt-get install -y git
command -v sqlite3 >/dev/null || apt-get install -y sqlite3
command -v docker >/dev/null || curl -fsSL https://get.docker.com | sh

# porta livre só para dentro da VPS (o público entra pelo 443 do Nginx/Caddy)
PORTA=3100; while ss -ltn | awk '{print $4}' | grep -q ":$PORTA$"; do PORTA=$((PORTA+1)); done

mkdir -p /opt && cd /opt
if [ ! -d impulsionar ]; then
  if [ -n "$TOKEN" ]; then git clone "${REPO/https:\/\//https://$TOKEN@}" impulsionar; else git clone "$REPO" impulsionar; fi
fi
cd /opt/impulsionar
mkdir -p dados/uploads hospedagem/backups
if [ ! -f .env ]; then
  cat > .env <<ENV
DOMINIO=$DOMINIO
APP_URL=https://www.$DOMINIO
PORTA_IMPULSIONAR=$PORTA
JWT_SECRET=$(openssl rand -hex 32)
# Cole abaixo as variáveis do Railway (Variables), uma por linha: NOME=valor
ENV
else
  grep -q '^PORTA_IMPULSIONAR=' .env && PORTA=$(grep '^PORTA_IMPULSIONAR=' .env | cut -d= -f2) || echo "PORTA_IMPULSIONAR=$PORTA" >> .env
fi

docker compose --env-file .env -f hospedagem/docker-compose.junto.yml up -d --build
echo ">> Sistema no ar dentro da VPS em 127.0.0.1:$PORTA"

# ----- quem atende as portas 80/443 nesta VPS? -----
QUEM=$(ss -ltnp 2>/dev/null | grep -E ':443 |:80 ' | grep -oE 'users:\(\("[^"]+' | head -1 | cut -d'"' -f2)
echo ">> Portas 80/443 atendidas por: ${QUEM:-ninguém}"
SITE_CFG_PRONTO=0
if [ "$QUEM" = "nginx" ]; then
  if grep -rqsE "server_name[^;]*[ ]$DOMINIO[ ;]" /etc/nginx/sites-enabled /etc/nginx/conf.d 2>/dev/null; then
    echo "!! Já existe um site do Nginx com server_name $DOMINIO. Não vou sobrescrever. Me mande o resultado de:"
    echo "   grep -rn 'server_name' /etc/nginx/sites-enabled /etc/nginx/conf.d"
  else
    cat > /etc/nginx/sites-available/impulsionar <<NGX
# Impulsionar V4 (gerado por hospedagem/instalar-junto.sh)
server {
    listen 80;
    server_name $DOMINIO www.$DOMINIO;
    client_max_body_size 10G;
    proxy_read_timeout 2h; proxy_send_timeout 2h; send_timeout 2h;
    proxy_request_buffering off;
    location / {
        proxy_pass http://127.0.0.1:$PORTA;
        proxy_http_version 1.1;
        proxy_set_header Upgrade \$http_upgrade;
        proxy_set_header Connection "upgrade";
        proxy_set_header Host \$host;
        proxy_set_header X-Real-IP \$remote_addr;
        proxy_set_header X-Forwarded-For \$proxy_add_x_forwarded_for;
        proxy_set_header X-Forwarded-Proto \$scheme;
    }
}
NGX
    ln -sf /etc/nginx/sites-available/impulsionar /etc/nginx/sites-enabled/impulsionar
    nginx -t && systemctl reload nginx && SITE_CFG_PRONTO=1
  fi
elif [ "$QUEM" = "caddy" ] && [ -f /etc/caddy/Caddyfile ]; then
  if grep -q "^$DOMINIO" /etc/caddy/Caddyfile; then echo "!! O Caddyfile já tem $DOMINIO. Não vou mexer."; else
  cat >> /etc/caddy/Caddyfile <<CAD

# Impulsionar V4 (gerado por hospedagem/instalar-junto.sh)
$DOMINIO, www.$DOMINIO {
	encode gzip
	request_body {
		max_size 10GB
	}
	reverse_proxy 127.0.0.1:$PORTA {
		transport http {
			read_timeout 2h
			write_timeout 2h
		}
	}
}
CAD
  caddy validate --config /etc/caddy/Caddyfile && systemctl reload caddy && echo ">> Caddy: HTTPS sai sozinho quando o DNS apontar para cá."; fi
elif [ -z "$QUEM" ]; then
  echo ">> Ninguém usa 80/443: vou instalar o Nginx."
  apt-get install -y nginx && echo "Rode de novo: bash hospedagem/instalar-junto.sh" && exit 0
else
  echo "!! As portas 80/443 estão com '$QUEM' (provavelmente outro Docker). Me mande o resultado de:"
  echo "   ss -ltnp | grep -E ':80 |:443 ' ; docker ps --format '{{.Names}} {{.Ports}}'"
fi

# backup diário às 3h
( crontab -l 2>/dev/null | grep -v impulsionar-backup; echo "0 3 * * * bash /opt/impulsionar/hospedagem/backup.sh >> /var/log/impulsionar-backup.log 2>&1 # impulsionar-backup" ) | crontab -

IP=$(curl -fsS https://api.ipify.org || true)
echo
echo "✅ Instalado. Próximos passos:"
echo " 1) nano /opt/impulsionar/.env   → cole as variáveis do Railway e depois: bash hospedagem/reiniciar-junto.sh"
echo " 2) bash hospedagem/trazer-do-railway.sh   → traz banco e vídeos do Railway"
echo " 3) No registro.br, aponte $DOMINIO e www para $IP (tipo A)"
[ "$SITE_CFG_PRONTO" = 1 ] && echo " 4) Depois do DNS: bash hospedagem/https-junto.sh   → cadeado (HTTPS)"

#!/usr/bin/env bash
# Liga o Impulsionar ao Caddy (em Docker) que já atende o Ecossistema.
# Só ACRESCENTA o bloco do Impulsionar no Caddyfile (guarda uma cópia antes) e confere se ficou válido.
set -e
cd /opt/impulsionar
CADDY=${1:-$(docker ps --format '{{.Names}} {{.Image}}' | awk '$2 ~ /^caddy/ {print $1; exit}')}
[ -n "$CADDY" ] || { echo "!! Não achei o Caddy rodando em Docker."; exit 1; }
ARQ=$(docker inspect -f '{{range .Mounts}}{{if eq .Destination "/etc/caddy/Caddyfile"}}{{.Source}}{{end}}{{end}}' "$CADDY")
[ -f "$ARQ" ] || { echo "!! Não achei o Caddyfile do $CADDY."; exit 1; }
REDE=$(docker inspect -f '{{range $k, $v := .NetworkSettings.Networks}}{{$k}} {{end}}' "$CADDY" | awk '{print $1}')
DOMINIO=$(grep '^DOMINIO=' .env | cut -d= -f2)
echo ">> Caddy: $CADDY | arquivo: $ARQ | rede: $REDE | domínio: $DOMINIO"

# 1) Impulsionar entra na rede do Caddy
if grep -q '^REDE_CADDY=' .env; then sed -i "s/^REDE_CADDY=.*/REDE_CADDY=$REDE/" .env; else echo "REDE_CADDY=$REDE" >> .env; fi
docker compose --env-file .env -f hospedagem/docker-compose.junto.yml -f hospedagem/docker-compose.rede.yml up -d

# 2) Bloco do site no Caddyfile (só se ainda não existir)
if grep -qE "(^|[ ,])(https?://)?(www\.)?$DOMINIO([ ,{]|$)" "$ARQ"; then
  echo ">> O Caddyfile já tem $DOMINIO — não alterei."
else
  COPIA="$ARQ.antes-impulsionar-$(date +%F_%H%M)"
  cp "$ARQ" "$COPIA"
  cat >> "$ARQ" <<CAD

# ===== Impulsionar V4 (acrescentado por /opt/impulsionar/hospedagem/ligar-caddy-eco.sh) =====
$DOMINIO, www.$DOMINIO {
	encode gzip
	request_body {
		max_size 10GB
	}
	reverse_proxy impulsionar:3000 {
		transport http {
			read_timeout 2h
			write_timeout 2h
			dial_timeout 30s
		}
	}
}
CAD
  if ! docker exec -i "$CADDY" sh -c 'cat > /tmp/Caddyfile.teste && caddy validate --config /tmp/Caddyfile.teste --adapter caddyfile' < "$ARQ" >/tmp/caddy-validate.log 2>&1; then
    cat "$COPIA" > "$ARQ"
    echo "!! A configuração nova não passou na checagem. Voltei o Caddyfile como estava. Detalhe:"; tail -5 /tmp/caddy-validate.log; exit 1
  fi
  echo ">> Bloco do Impulsionar acrescentado (cópia do original: $COPIA)"
fi

# 3) Recarrega o Caddy sem derrubar o Ecossistema.
# Se o Docker do Caddy estiver lendo uma cópia antiga do Caddyfile (acontece quando o arquivo é recriado),
# reinicia o Caddy (2-3 s fora do ar) para ele passar a ler o arquivo atual.
if [ "$(docker exec "$CADDY" grep -c 'Impulsionar V4' /etc/caddy/Caddyfile 2>/dev/null)" = "0" ]; then
  echo ">> O Caddy estava com uma cópia antiga do Caddyfile: reiniciando o Caddy..."
  docker restart "$CADDY" >/dev/null; sleep 15
else
  docker exec "$CADDY" caddy reload --config /etc/caddy/Caddyfile --adapter caddyfile
fi
sleep 2
if docker exec "$CADDY" wget -qO- http://impulsionar:3000/saude >/dev/null 2>&1; then
  echo "✅ Caddy já enxerga o Impulsionar. O cadeado (HTTPS) sai sozinho quando o DNS apontar para esta VPS."
else
  echo "!! O Caddy ainda não enxerga o Impulsionar. Me mande: docker compose -f hospedagem/docker-compose.junto.yml logs --tail 40"
fi

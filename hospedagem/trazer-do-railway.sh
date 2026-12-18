#!/usr/bin/env bash
# Traz o banco e os arquivos (vídeos, fotos, anexos) do Railway para esta VPS.
# O Railway precisa estar LIGADO e já com a versão que tem /api/admin/uploads-backup.
set -e
cd /opt/impulsionar
ARQS="-f hospedagem/docker-compose.junto.yml"; grep -q "^REDE_CADDY=" .env && ARQS="$ARQS -f hospedagem/docker-compose.rede.yml"
read -rp "Endereço do Railway (ex.: https://www.impulsionarv4.com.br ou https://xxxx.up.railway.app): " URL; URL=${URL%/}
read -rp "E-mail do Master: " EMAIL
read -rsp "Senha do Master (não aparece ao digitar): " SENHA; echo
RESP=$(curl -sS -X POST "$URL/api/login" -H 'Content-Type: application/json' \
  --data "$(python3 -c 'import json,sys;print(json.dumps({"email":sys.argv[1],"password":sys.argv[2]}))' "$EMAIL" "$SENHA")" || true)
TOKEN=$(printf '%s' "$RESP" | python3 -c 'import json,sys
try: print(json.load(sys.stdin).get("token",""))
except Exception: print("")')
[ -n "$TOKEN" ] || { echo "!! Não consegui entrar. Confira o endereço, o e-mail e a senha. Resposta: ${RESP:0:200}"; exit 1; }
H="Authorization: Bearer $TOKEN"
mkdir -p dados/uploads hospedagem/backups
echo ">> Baixando o banco..."
curl -fS -H "$H" "$URL/api/admin/database-backup" -o /tmp/banco-railway.sqlite
[ "$(head -c 15 /tmp/banco-railway.sqlite)" = "SQLite format 3" ] || { echo "!! O arquivo baixado não é um banco válido."; exit 1; }
MB=$(curl -fsS -H "$H" "$URL/api/admin/uploads-tamanho" | python3 -c 'import json,sys;print(json.load(sys.stdin).get("mb"))' || echo "?")
echo ">> Baixando os arquivos enviados (${MB} MB, pode demorar)..."
curl -fS -H "$H" "$URL/api/admin/uploads-backup" | tar -xf - -C dados/uploads
docker compose --env-file .env $ARQS stop app
[ -f dados/database.sqlite ] && cp dados/database.sqlite "hospedagem/backups/antes-da-migracao-$(date +%F_%H%M).sqlite"
mv /tmp/banco-railway.sqlite dados/database.sqlite
rm -f dados/database.sqlite-wal dados/database.sqlite-shm
docker compose --env-file .env $ARQS up -d
echo "✅ Dados trazidos: $(du -sh dados/uploads | cut -f1) de arquivos + banco."

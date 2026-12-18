#!/usr/bin/env bash
# Coloca o cadeado (HTTPS gratuito) no Nginx — rode DEPOIS que o domínio apontar para esta VPS.
set -e
DOMINIO=$(grep '^DOMINIO=' /opt/impulsionar/.env | cut -d= -f2)
IP=$(curl -fsS https://api.ipify.org)
for h in $DOMINIO www.$DOMINIO; do
  R=$(getent ahostsv4 $h | awk '{print $1; exit}')
  [ "$R" = "$IP" ] || { echo "!! $h ainda aponta para '$R' (esta VPS é $IP). Espere o DNS e rode de novo."; exit 1; }
done
command -v certbot >/dev/null || apt-get install -y certbot python3-certbot-nginx
certbot --nginx -d $DOMINIO -d www.$DOMINIO --redirect --non-interactive --agree-tos --register-unsafely-without-email
echo "✅ HTTPS ativo: https://www.$DOMINIO"

#!/usr/bin/env bash
# Liga a atualização automática (a cada Push no GitHub). Para desligar: bash hospedagem/ativar-auto.sh desligar
LINHA="*/2 * * * * bash /opt/impulsionar/hospedagem/auto-atualizar.sh >> /var/log/impulsionar-auto.log 2>&1 # impulsionar-auto"
if [ "$1" = "desligar" ]; then
  crontab -l 2>/dev/null | grep -v impulsionar-auto | crontab -
  echo "Atualização automática DESLIGADA."
else
  ( crontab -l 2>/dev/null | grep -v impulsionar-auto; echo "$LINHA" ) | crontab -
  echo "✅ Atualização automática LIGADA: a cada Push, a VPS atualiza sozinha em até 2 minutos."
  echo "   Ver o histórico: tail -20 /var/log/impulsionar-auto.log"
fi

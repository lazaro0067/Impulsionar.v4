# 🖥️ Impulsionar V4 na VPS Hostinger (junto com o Ecossistema)

O Impulsionar roda num Docker próprio, só dentro da VPS (porta 3100). O Nginx (ou Caddy) que já atende
o Ecossistema passa a atender também **impulsionarv4.com.br**. O Ecossistema não é alterado.

## 0. Antes de tudo
1. **Reative o Railway** (pague/libere o plano) só pelo tempo da mudança.
2. No GitHub Desktop, faça **Commit + Push** desta atualização (ela cria a rota que baixa os vídeos).
   O Railway atualiza sozinho. Espere o deploy ficar verde.
3. Anote o endereço que abre o sistema no Railway (o seu domínio ou o `xxxx.up.railway.app`).

## 1. Instalar na VPS (≈10 min)
No PowerShell: `ssh root@IP_DA_VPS` e depois:
```
cd /root && git clone https://github.com/lazaro0067/Impulsionar.v4.git imp-instalador
bash imp-instalador/hospedagem/instalar-junto.sh
```
(Repositório privado? Gere um token só leitura no GitHub e use
`git clone https://SEU_TOKEN@github.com/lazaro0067/Impulsionar.v4.git imp-instalador`.)

## 2. Copiar as chaves do Railway
Railway › serviço › **Variables** › copie tudo. Na VPS:
```
nano /opt/impulsionar/.env
```
Cole uma por linha (`NOME=valor`). **Use o mesmo `JWT_SECRET` do Railway** (troque o que foi gerado).
Salve (Ctrl+O, Enter, Ctrl+X) e rode: `bash /opt/impulsionar/hospedagem/reiniciar-junto.sh`

## 3. Trazer banco e vídeos do Railway
```
bash /opt/impulsionar/hospedagem/trazer-do-railway.sh
```
Pede o endereço do Railway, o e-mail e a senha do Master (digitados só na VPS).

## 4. Apontar o domínio (registro.br › DNS)
- Apague o que aponta para o Railway em `impulsionarv4.com.br` e `www` (CNAME/ALIAS).
- Crie: `impulsionarv4.com.br` → **A** → IP da VPS · `www` → **A** → IP da VPS
- **Não mexa** em `grupolima` (Ecossistema) nem nos registros de e-mail (MX/TXT do Zoho).

## 5. Cadeado (HTTPS)
Quando o domínio já abrir na VPS (minutos até ~1 h):
```
bash /opt/impulsionar/hospedagem/https-junto.sh
```
(Se a VPS usa Caddy, o cadeado sai sozinho e este passo não é preciso.)

Confira o site, o login e um vídeo. Tudo certo? **Aí sim desligue o Railway.**

## Dia a dia
| O que | Comando na VPS |
|---|---|
| Atualizar com o que subiu no GitHub | `bash /opt/impulsionar/hospedagem/atualizar-junto.sh` |
| Reiniciar | `bash /opt/impulsionar/hospedagem/reiniciar-junto.sh` |
| Ver erros | `cd /opt/impulsionar && docker compose -f hospedagem/docker-compose.junto.yml logs -f --tail 100` |
| Backup agora | `bash /opt/impulsionar/hospedagem/backup.sh` (automático todo dia às 3h) |

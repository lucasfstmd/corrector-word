#!/bin/sh
# Publica uma nova versão do painel: sobe o número em version.json, faz commit e push.
# Os painéis abertos mostram "Nova versão disponível" e quem abrir o painel depois
# já recebe a versão nova. Ninguém precisa reinstalar nem limpar o cache.
#
# Uso: ./publicar.sh "o que mudou"
set -e
cd "$(dirname "$0")"

msg="${1:-Atualiza o painel}"
atual=$(sed -n 's/.*"version": *\([0-9][0-9]*\).*/\1/p' version.json)
nova=$((atual + 1))
printf '{ "version": %s }\n' "$nova" > version.json

git add -A
git commit -q -m "$msg (versão $nova)"
git push -q
echo "Versão $nova enviada. O GitHub Pages publica em cerca de 1 minuto."

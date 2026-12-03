#!/usr/bin/env bash
# Publica o app de revisão. Uso:
#   ./publicar.sh "mensagem do que mudou"
# 1) puxa o que outra pessoa publicou; 2) faz commit de TUDO que mudou;
# 3) envia ao GitHub (o site no GitHub Pages atualiza em ~1 min);
# 4) se apps-script/ mudou, envia o backend ao Google (clasp) e atualiza a implantação.
set -e
cd "$(dirname "$0")"
DEPLOY_ID="AKfycbwISc4dkQlTsM5roKD0Td1u60rFguXHtZpojbKel0Fp9_KlwW_TfFzehO70czL8r8Q1gQ"
URL="https://script.google.com/macros/s/$DEPLOY_ID/exec"
MSG="$1"

if [ -n "$(git status --porcelain)" ]; then
  [ -z "$MSG" ] && { echo "❌ Há alterações. Rode: ./publicar.sh \"o que mudou\""; exit 1; }
  git add -A
  git commit -q -m "$MSG"
fi

ANTES=$(git rev-parse origin/main 2>/dev/null || echo "")
git pull -q --rebase origin main
git push -q origin main
echo "✅ Enviado ao GitHub. Site: https://diretoriamc.github.io/revisao-geral-pousada/ (atualiza em ~1 min)"

if [ -z "$ANTES" ] || ! git diff --quiet "$ANTES" HEAD -- apps-script/ || [ "$2" = "--backend" ]; then
  echo "🔧 Backend mudou: publicando no Google Apps Script..."
  ( cd apps-script && clasp push -f && clasp deploy --deploymentId "$DEPLOY_ID" --description "$(git log -1 --format=%s | cut -c1-90)" )
  printf "⏳ Aguardando a nova versão responder"
  for i in $(seq 1 18); do
    curl -sL "$URL?action=agenda" | grep -q '"status":"ok"' && { echo " ✅"; exit 0; }
    printf "."; sleep 10
  done
  echo " ⚠️ o backend ainda não respondeu; confira antes de testar gravações."
fi

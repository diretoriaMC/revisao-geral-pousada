#!/usr/bin/env bash
# Sincroniza este repositório com o GitHub e conta ao Claude o que OUTRA pessoa
# mudou desde a última vez que esta máquina olhou.
#   inicio  -> roda ao abrir a sessão (sempre imprime um resumo)
#   prompt  -> roda a cada mensagem do usuário (só imprime se houver novidade)
MODO="${1:-prompt}"
cd "${CLAUDE_PROJECT_DIR:-$(dirname "$0")/../..}" || exit 0

if ! timeout 20 git fetch -q origin 2>/dev/null; then
  [ "$MODO" = inicio ] && echo "⚠️ Sem conexão com o GitHub agora; trabalhando com a cópia local (pode estar desatualizada)."
  exit 0
fi

RAMO=$(git rev-parse --abbrev-ref HEAD)
ATRAS=$(git rev-list --count "HEAD..origin/$RAMO" 2>/dev/null || echo 0)
if [ "$ATRAS" -gt 0 ]; then
  if ! git pull -q --rebase --autostash origin "$RAMO" >/dev/null 2>&1; then
    git rebase --abort >/dev/null 2>&1
    echo "⚠️ Há $ATRAS alteração(ões) nova(s) no GitHub, mas o pull automático deu conflito com mudanças locais. Resolva isso (git status / git pull --rebase) ANTES de editar qualquer arquivo."
    exit 0
  fi
fi

MARCA=.git/claude-ultimo-visto
VISTO=$(cat "$MARCA" 2>/dev/null)
EU=$(git config user.email)
if [ -n "$VISTO" ] && git cat-file -e "$VISTO" 2>/dev/null; then
  NOVOS=$(git log --format='%H%x09%ae' "$VISTO..HEAD" | awk -F'\t' -v eu="$EU" '$2!=eu{print $1}')
else
  NOVOS=""
fi
git rev-parse HEAD > "$MARCA"

if [ -n "$NOVOS" ]; then
  N=$(echo "$NOVOS" | wc -l | tr -d ' ')
  echo "🔄 $N alteração(ões) feitas por OUTRA pessoa chegaram do GitHub e já foram aplicadas nesta cópia."
  echo "Leia-as antes de continuar (git show <hash> para ver o código):"
  for h in $NOVOS; do
    git log -1 --stat --format='--- %h · %an · %ad%n%B' --date=format:'%d/%m %H:%M' "$h"
  done
  if git diff --name-only "$VISTO" HEAD | grep -q '^apps-script/'; then
    echo "ℹ️ O backend (apps-script/) mudou. Quem fez a mudança já deve ter publicado com ./publicar.sh; confira no log acima."
  fi
elif [ "$MODO" = inicio ]; then
  echo "✅ Repositório sincronizado com o GitHub. Últimas alterações:"
  git log -5 --format='  %h · %an · %ad · %s' --date=format:'%d/%m %H:%M'
fi

if [ "$MODO" = inicio ] && [ -n "$(git status --porcelain)" ]; then
  echo "⚠️ Há alterações locais não commitadas:"; git status --short
fi
exit 0

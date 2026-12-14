#!/usr/bin/env bash
# Conecta ESTA carpeta con tu repositorio de GitHub (se hace una sola vez).
# Uso:  ./configurar_git.sh https://github.com/USUARIO/REPO.git
#
# No borra ni cambia ninguno de tus archivos: solo crea el vínculo con GitHub y alinea el
# historial. Al final muestra qué difiere entre tu carpeta y lo que hay en GitHub.
set -euo pipefail
cd "$(dirname "$0")"

URL="${1:-}"
if [ -z "$URL" ]; then
  echo "Uso: ./configurar_git.sh https://github.com/USUARIO/REPO.git"; exit 1
fi
if [ -d .git ]; then
  echo "Esta carpeta ya está conectada:"; git remote -v; exit 0
fi

git init -q
git remote add origin "$URL"
git fetch -q origin
git remote set-head origin -a >/dev/null 2>&1 || true
REMOTE_BRANCH="$(git symbolic-ref --short refs/remotes/origin/HEAD 2>/dev/null | sed 's#^origin/##' || true)"
REMOTE_BRANCH="${REMOTE_BRANCH:-main}"
git branch -m "$REMOTE_BRANCH"
git reset -q "origin/$REMOTE_BRANCH"            # alinea con GitHub sin tocar los archivos del disco
git branch -q --set-upstream-to="origin/$REMOTE_BRANCH" "$REMOTE_BRANCH" || true

echo "Conectado a $URL (rama $REMOTE_BRANCH)."
echo
echo "Diferencias entre esta carpeta y GitHub (M = modificado, D = borrado aquí, ?? = nuevo):"
git status --short | head -60
echo
echo "Si la lista se ve bien, publica con:  ./publicar.sh"

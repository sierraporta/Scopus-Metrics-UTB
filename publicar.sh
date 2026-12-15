#!/usr/bin/env bash
# Publica en GitHub todos los cambios de la carpeta en un solo paso.
# Uso:  ./publicar.sh                  (mensaje automático con la fecha)
#       ./publicar.sh "mi mensaje"
#
# Antes: python3 build_dashboard.py  (para que index.html y tables.xlsx estén al día).
# Si GitHub Actions regenera index.html después del push, el resultado es idéntico.
set -euo pipefail
cd "$(dirname "$0")"

if [ ! -d .git ]; then
  echo "Esta carpeta aún no está conectada a GitHub. Ejecuta primero:"
  echo "  ./configurar_git.sh https://github.com/USUARIO/REPO.git"; exit 1
fi

# Lo interno NUNCA se versiona: se saca del repositorio (sin borrarlo del disco) si alguna vez se subió.
git rm -r -q --cached --ignore-unmatch \
  interno \
  "Base de Datos Scopus 2025.xlsx" "Base de Datos Scopus 2025 copy.xlsx" \
  lineas_investigacion/lineas_investigacion.xlsx \
  autores_utb_faltantes.xlsx consultas_scopus_AUID.txt >/dev/null 2>&1 || true

git add -A

# Seguro: si algo interno se colara en el commit, se aborta.
if git diff --cached --name-only --diff-filter=ACMR | grep -E '^interno/|Base de Datos Scopus|lineas_investigacion/lineas_investigacion\.xlsx' >/dev/null; then
  echo "ABORTADO: hay archivos internos en el commit. Revisa .gitignore."; git reset -q; exit 1
fi

if git diff --cached --quiet; then
  echo "No hay cambios para publicar."; exit 0
fi

echo "Se publicarán estos cambios:"
git diff --cached --stat | tail -n 25
echo

MSG="${1:-Actualización de datos Scopus $(date +%Y-%m-%d)}"
git commit -q -m "$MSG"

# Por si el bot de GitHub Actions subió algo (index.html, tables.xlsx) desde la última vez.
# Esos dos archivos son generados: si chocan, gana tu versión local (la más reciente).
if ! git pull --rebase --autostash -q 2>/dev/null; then
  while [ -d .git/rebase-merge ] || [ -d .git/rebase-apply ]; do
    CONF="$(git diff --name-only --diff-filter=U)"
    if [ -z "$CONF" ] || echo "$CONF" | grep -qvE '^(index\.html|tables\.xlsx|docentes\.html)$'; then
      echo "Conflicto en archivos que no son generados:"; echo "$CONF"
      echo "Resuélvelos (git status), luego: git rebase --continue y vuelve a ejecutar."; exit 1
    fi
    git checkout --theirs -- $CONF && git add $CONF
    GIT_EDITOR=true git rebase --continue >/dev/null 2>&1 || true
  done
fi
git push -u origin HEAD
echo
echo "Listo: publicado. GitHub Actions y GitHub Pages se actualizan en 1–2 minutos."

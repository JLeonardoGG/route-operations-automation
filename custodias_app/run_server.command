#!/bin/zsh

APP_ROOT="$(cd "$(dirname "$0")" && pwd)"
CODEX_PYTHON="$HOME/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3"
if [[ -x "$CODEX_PYTHON" ]]; then
  PYTHON="$CODEX_PYTHON"
else
  PYTHON="$(command -v python3)"
fi
PORT="39217"

cd "${APP_ROOT}" || exit 1

pkill -f "${APP_ROOT}/app.py" >/dev/null 2>&1 || true
export RUTAS_PORT="${PORT}"

clear
echo "Route Operations Automation"
echo "Servidor local: http://127.0.0.1:${PORT}"
echo ""
echo "Deja esta ventana abierta mientras uses la aplicacion."
echo "Cuando termines, puedes cerrarla."
echo ""

exec "${PYTHON}" "${APP_ROOT}/app.py"

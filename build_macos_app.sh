#!/usr/bin/env bash
set -euo pipefail

ROOT_DIR="$(cd "$(dirname "$0")" && pwd)"
VENV_PYTHON="${ROOT_DIR}/.venv/bin/python"

if [[ ! -x "${VENV_PYTHON}" ]]; then
  echo "Ambiente virtual nao encontrado em .venv. Crie-o antes de executar este build."
  exit 1
fi

"${VENV_PYTHON}" -m pip install --upgrade pip
"${VENV_PYTHON}" -m pip install pyinstaller

cd "${ROOT_DIR}"
rm -rf build dist

"${VENV_PYTHON}" -m PyInstaller \
  --noconfirm \
  --clean \
  --windowed \
  --onedir \
  --name "ConversorExcelWordPDF" \
  --collect-all tkinterdnd2 \
  app.py

echo
echo "Build concluido. O aplicativo ficou em: ${ROOT_DIR}/dist/ConversorExcelWordPDF.app"

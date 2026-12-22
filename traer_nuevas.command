#!/bin/bash
# macOS: doble clic (la primera vez: clic derecho → Abrir).
# Trae del proveedor SOLO las camisetas nuevas y las agrega al catálogo.
cd "$(dirname "$0")"
[ -d .venv ] || python3 -m venv .venv
source .venv/bin/activate
pip install --quiet openpyxl pillow playwright
python herramientas/traer_nuevas.py "$@"
echo
echo "Si se agregaron productos: GitHub Desktop → Commit to main → Push origin"
read -p "Presione Enter para cerrar"

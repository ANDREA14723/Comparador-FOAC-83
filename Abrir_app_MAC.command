#!/bin/bash
cd "$(dirname "$0")"
if ! command -v python3 >/dev/null 2>&1; then
  echo "No se encontró Python 3. Instálalo desde https://www.python.org/downloads/ y vuelve a abrir este archivo."
  read -p "Presiona Enter para cerrar"; exit 1
fi
if ! python3 -c "import streamlit, pandas, openpyxl" >/dev/null 2>&1; then
  echo "Instalando lo necesario (solo la primera vez)..."
  python3 -m pip install --user -r requirements.txt || python3 -m pip install --user --break-system-packages -r requirements.txt
fi
python3 -m streamlit run app.py
read -p "La app se cerró. Presiona Enter para cerrar esta ventana"

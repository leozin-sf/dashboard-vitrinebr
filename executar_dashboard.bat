@echo off
cd /d "%~dp0"
if not exist data\processed\pedidos.parquet (
  python scriptsaixar_dados.py
  python src\preparar_dados.py
)
python -m streamlit run app.py

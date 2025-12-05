@echo off
setlocal
if exist ".venv\Scripts\activate.bat" (
  call ".venv\Scripts\activate.bat"
) else (
  echo [.info] Ambiente virtuale non trovato, uso il Python di sistema.
)
python -m app.main

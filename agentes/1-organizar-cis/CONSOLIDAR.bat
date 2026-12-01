@echo off
chcp 65001 >nul
rem Consolida os Excel da pasta ENTRADA (ou os arquivos/pastas arrastados sobre este .bat)
pushd "%~dp0"
python "%~dp0consolidar_excel.py" %*
popd
echo.
pause

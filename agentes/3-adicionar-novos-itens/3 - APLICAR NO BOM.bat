@echo off
chcp 65001 >nul
rem ETAPA 3 - Grava a proposta revisada no BOM (faz backup antes, na pasta BACKUPS).
rem  - Sem arquivo: usa a proposta mais recente da pasta SAIDA. Ou arraste a proposta sobre este .bat.
rem  - O BOM precisa estar FECHADO.
echo Esta etapa ALTERA o B.O.M. - EXEMPLO FICTICIO (com backup antes).
set /p OK=Confirma? (S/N) 
if /i not "%OK%"=="S" goto fim
pushd "%~dp0"
python "%~dp0adicionar_itens_bom.py" aplicar %*
popd
:fim
echo.
pause

@echo off
chcp 65001 >nul
rem ETAPA 1 - Gera a proposta de novos itens a partir do relatorio do verificador CI x BOM.
rem  - Sem arquivo: usa o relatorio mais recente da pasta ENTRADA (ou de ..\2-verificacao\SAIDA).
rem  - Ou arraste o relatorio verificacao_CI_x_BOM_....xlsx sobre este .bat.
pushd "%~dp0"
python "%~dp0adicionar_itens_bom.py" preparar %*
popd
echo.
pause

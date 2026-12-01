@echo off
chcp 65001 >nul
rem Verifica as CIs com o BOM.
rem  - Sem arquivos: usa a pasta ENTRADA (CIs + BOM). Se o BOM nao estiver la, abre uma janela para escolher.
rem  - Ou arraste sobre este .bat o BOM (B.O.M. ...xlsx) e as CIs.
pushd "%~dp0"
python "%~dp0verificar_ci_bom.py" %*
popd
echo.
pause

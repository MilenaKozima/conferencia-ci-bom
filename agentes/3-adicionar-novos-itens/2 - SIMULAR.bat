@echo off
chcp 65001 >nul
rem ETAPA 2 (teste) - Aplica a proposta numa COPIA do BOM, gravada na pasta SAIDA. O BOM nao muda.
pushd "%~dp0"
python "%~dp0adicionar_itens_bom.py" aplicar %* --simular
popd
echo.
pause

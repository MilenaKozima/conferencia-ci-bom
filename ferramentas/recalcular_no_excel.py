# Abre e salva planilhas no Excel (calcula as fórmulas e remove informações pessoais do arquivo).
# Necessário depois de gerar uma planilha com openpyxl, porque os agentes leem os valores calculados.
# Uso: python recalcular_no_excel.py ARQUIVO.xlsx [ARQUIVO2.xlsx ...]   (Windows + Excel)
import os
import sys

import win32com.client as w32

xl = w32.DispatchEx("Excel.Application")
xl.Visible = False
xl.DisplayAlerts = False
try:
    for p in sys.argv[1:]:
        wb = xl.Workbooks.Open(os.path.abspath(p), UpdateLinks=0)
        xl.CalculateFull()
        wb.RemovePersonalInformation = True
        wb.Save()
        wb.Close(False)
        print("ok:", p)
finally:
    xl.Quit()

@echo off
setlocal
cd /d "%~dp0"

if not exist "app_inventario_sap.py" (
    echo ERRO: app_inventario_sap.py nao foi encontrado nesta pasta.
    pause
    exit /b 1
)

where py >nul 2>nul
if not errorlevel 1 goto usar_py

where python >nul 2>nul
if errorlevel 1 goto sem_python

python "app_inventario_sap.py"
goto finalizado

:usar_py
py -3 "app_inventario_sap.py"
goto finalizado

:sem_python
echo ERRO: Python 3 nao foi encontrado.
echo Instale o Python 3 e marque a opcao para adiciona-lo ao PATH.
pause
exit /b 1

:finalizado
set "CODIGO_SAIDA=%ERRORLEVEL%"
if not "%CODIGO_SAIDA%"=="0" (
    echo.
    echo O sistema foi encerrado com erro. Confira as mensagens acima.
    pause
)
exit /b %CODIGO_SAIDA%

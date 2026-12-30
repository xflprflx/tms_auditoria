@echo off
chcp 65001 >nul
title Auditoria de frete de CT-e
cd /d "%~dp0"

rem Procura o Python: primeiro o lancador "py", depois "python"
set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY (
    where python >nul 2>nul && set "PY=python"
)
if not defined PY (
    echo.
    echo  Python nao encontrado neste computador.
    echo  Instale em https://www.python.org/downloads/
    echo  e marque a opcao "Add Python to PATH" durante a instalacao.
    echo.
    pause
    exit /b 1
)

if not exist "app.py" (
    echo.
    echo  Arquivo app.py nao encontrado em "%~dp0".
    echo  Deixe todos os arquivos do programa na mesma pasta.
    echo.
    pause
    exit /b 1
)

rem Bibliotecas da auditoria (Excel e PDF): instala so na primeira vez
%PY% -c "from importlib.metadata import version; version('openpyxl'); version('fpdf2')" >nul 2>nul
if errorlevel 1 (
    echo.
    echo  Instalando bibliotecas da auditoria ^(so na primeira vez, precisa de internet^)...
    %PY% -m pip install --user --disable-pip-version-check -q -r requirements.txt
    if errorlevel 1 (
        echo.
        echo  Nao foi possivel instalar as bibliotecas. O programa vai abrir,
        echo  mas a exportacao em Excel/PDF so funciona depois de instalar.
        echo  Verifique a internet e abra o Iniciar.bat de novo.
        echo.
        pause
    )
)

echo.
echo  Iniciando... o navegador vai abrir sozinho.
echo  Mantenha esta janela aberta. Para encerrar, feche esta janela.
echo.
%PY% app.py

rem Se o programa terminar com erro, mantem a janela aberta para ler a mensagem
if errorlevel 1 (
    echo.
    echo  O programa terminou com erro. Veja a mensagem acima.
    pause
)

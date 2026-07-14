@echo off
title ValeGen — Build do Instalador
color 0B
echo.
echo  =====================================================
echo   ValeGen v1.0  -  Build do Instalador
echo   FFA Infraestrutura
echo  =====================================================
echo.

:: Verifica se Python esta disponivel
py --version >nul 2>&1
if errorlevel 1 (
    echo [ERRO] Python nao encontrado. Instale Python 3.x e tente novamente.
    pause & exit /b 1
)

:: Instala / atualiza PyInstaller
echo [1/4] Instalando PyInstaller...
py -m pip install pyinstaller --quiet --upgrade
if errorlevel 1 ( echo [ERRO] Falha ao instalar PyInstaller. & pause & exit /b 1 )
echo       OK
echo.

:: Instala dependencias do projeto
echo [2/4] Instalando dependencias...
py -m pip install openpyxl lxml python-docx Pillow --quiet --upgrade
if errorlevel 1 ( echo [AVISO] Algumas dependencias falharam — verifique acima. )
echo       OK
echo.

:: Garante que os arquivos de dados estão na pasta antes de compilar
echo [2b/4] Verificando arquivos de dados...
if not exist "MODELO DE DANO AO PATRIMONIO VIVO.docx" (
    echo [AVISO] Template Word nao encontrado na pasta atual.
    echo         Copie o arquivo "MODELO DE DANO AO PATRIMONIO VIVO.docx" para esta pasta.
    pause & exit /b 1
)
if not exist "REGIONAL PR*VIVO.xlsx" (
    echo [AVISO] Planilha de precos nao encontrada na pasta atual.
    echo         Copie o arquivo "REGIONAL PRECOS VIVO.xlsx" para esta pasta.
    pause & exit /b 1
)
echo       OK — arquivos encontrados e serao embutidos no executavel
echo.

:: Compila com PyInstaller
echo [3/4] Compilando ValeGen.exe com PyInstaller...
py -m PyInstaller valegen.spec --clean --noconfirm
if errorlevel 1 (
    echo [ERRO] Falha na compilacao. Verifique os erros acima.
    pause & exit /b 1
)
echo       OK — dist\ValeGen.exe gerado
echo.

:: Verifica se Inno Setup esta instalado
echo [4/4] Verificando Inno Setup...
set ISCC=""
if exist "C:\Program Files (x86)\Inno Setup 6\ISCC.exe" (
    set ISCC="C:\Program Files (x86)\Inno Setup 6\ISCC.exe"
)
if exist "C:\Program Files\Inno Setup 6\ISCC.exe" (
    set ISCC="C:\Program Files\Inno Setup 6\ISCC.exe"
)

if %ISCC%=="" (
    echo.
    echo  [AVISO] Inno Setup nao encontrado.
    echo  Para gerar o instalador (.exe de setup):
    echo    1. Baixe em https://jrsoftware.org/isinfo.php
    echo    2. Instale e execute este script novamente.
    echo.
    echo  Por enquanto, o arquivo dist\ValeGen.exe ja esta pronto
    echo  e pode ser distribuido diretamente!
    echo.
) else (
    echo       Compilando instalador...
    if not exist installer_output mkdir installer_output
    %ISCC% setup_valegen.iss
    if errorlevel 1 (
        echo [ERRO] Falha ao gerar o instalador.
    ) else (
        echo       OK — installer_output\ValeGen_Setup_v1.0.exe gerado!
    )
)

echo.
echo  =====================================================
echo   Build concluido!
echo.
echo   Arquivos gerados:
echo     dist\ValeGen.exe          (executavel standalone)
echo     installer_output\         (instalador Windows, se Inno Setup disponivel)
echo  =====================================================
echo.
pause

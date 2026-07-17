python -m streamlit run app.py@echo off
echo =======================================================================
echo           INICIALIZADOR DO VALIDADOR DE PLANILHAS WEBFOPAG
echo =======================================================================
echo.
echo Verificando instalacao do Python...
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERRO] Python nao foi encontrado no sistema!
    echo Por favor, instale o Python 3.8 ou superior e adicione-o ao PATH.
    pause
    exit /b
)

echo Instalando dependencias (isso pode levar alguns segundos na primeira vez)...
python -m pip install --upgrade pip >nul
pip install -r requirements.txt
if %errorlevel% neq 0 (
    echo [ERRO] Falha ao instalar as dependencias. Verifique sua conexao de rede.
    pause
    exit /b
)   

echo.
echo =======================================================================
echo Iniciando o Servidor de Validacao Webfopag...
echo O navegador abrira automaticamente em instantes.
echo Mantenha esta janela aberta enquanto estiver utilizando a ferramenta.
echo =======================================================================
echo.
streamlit run app.py
pause

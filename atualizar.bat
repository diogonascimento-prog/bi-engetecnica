@echo off
chcp 65001 >nul
title ENGETECNICA — Atualizar Dashboard BI
cd /d "%~dp0"

echo.
echo  ╔══════════════════════════════════════════╗
echo  ║   ENGETECNICA — Dashboard BI Updater     ║
echo  ╚══════════════════════════════════════════╝
echo.

:: ── Etapa 1: Gerar data.json ─────────────────────────────────────
echo  [1/3] Gerando data.json a partir dos Excel...
python excel_to_json.py
if errorlevel 1 (
    echo.
    echo  [ERRO] Falha ao executar excel_to_json.py
    echo  Verifique se Python e pandas estao instalados:
    echo    pip install pandas openpyxl
    echo.
    pause
    exit /b 1
)

:: ── Etapa 2: Git commit ──────────────────────────────────────────
echo.
echo  [2/3] Registrando alteracoes no Git...
git add data.json index.html excel_to_json.py 2>nul
if errorlevel 1 (
    echo  [AVISO] Git nao encontrado ou repositorio nao inicializado.
    echo  Para configurar Git, siga as instrucoes em SETUP.md
    goto :sem_git
)

for /f "tokens=2 delims==" %%I in ('wmic os get localdatetime /value 2^>nul') do set DT=%%I
set DATEHORA=%DT:~0,4%-%DT:~4,2%-%DT:~6,2% %DT:~8,2%:%DT:~10,2%
git commit -m "dados: atualizar dashboard — %DATEHORA%" 2>nul
if errorlevel 1 echo  [INFO] Nenhuma alteracao para commitar.

:: ── Etapa 3: Push ────────────────────────────────────────────────
echo.
echo  [3/3] Enviando para GitHub Pages...
git push 2>nul
if errorlevel 1 (
    echo  [ERRO] Falha ao enviar para o GitHub.
    echo  Verifique sua conexao e autenticacao Git.
    pause
    exit /b 1
)

echo.
echo  ╔══════════════════════════════════════════╗
echo  ║  ✓  Dashboard atualizado com sucesso!    ║
echo  ╚══════════════════════════════════════════╝
echo.
echo  Acesse: https://SEU-USUARIO.github.io/SEU-REPOSITORIO
echo.
pause
exit /b 0

:sem_git
echo.
echo  [INFO] data.json gerado localmente.
echo  Para publicar no GitHub Pages, siga o guia SETUP.md
echo.
pause

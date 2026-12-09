@echo off
REM AskTrainMind - PAGINA WEB DBFlotte1000.html (voce W, di solito UNA SOLA VOLTA)
REM Crea DBFlotte1000.html direttamente nella cartella sincronizzata DB_ETR1000 (accanto al file Excel,
REM a MemoryDBFlotte1000.html e a DOC_FLOTTE) e la apre. Se DB_ETR1000 non esiste su questo computer
REM la crea in dist\<AAAA-MM-GG>\. A ogni apertura la pagina legge il file Excel della sua cartella:
REM non va rigenerata dopo gli aggiornamenti (voci A / P / C). Guida: USER.md
cd /d "%~dp0"
chcp 65001 >nul
set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY (
    where python >nul 2>nul && set "PY=python"
)
if defined PY (
    %PY% -W ignore opzione0.py --web
    if not errorlevel 1 goto :eof
    echo.
    echo  La pagina web non e' stata creata: leggi i messaggi sopra.
    pause
    goto :eof
)
echo  Python non trovato: apro l'ultima pagina gia' creata.
set "LAST="
if exist "dist\" (
    for /f "delims=" %%d in ('dir /b /ad /o-n "dist" 2^>nul') do (
        if not defined LAST if exist "dist\%%d\DBFlotte1000.html" set "LAST=dist\%%d\DBFlotte1000.html"
    )
)
if defined LAST (
    start "" "%LAST%"
    goto :eof
)
if exist "User\AskTrainMind.html" (
    start "" "User\AskTrainMind.html"
    goto :eof
)
echo  Nessuna pagina disponibile: installa Python oppure crea la pagina con AVVIA_DEVELOPER.bat.
pause

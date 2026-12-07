@echo off
REM AskTrainMind - PAGINA WEB DBFlotte1000.html (voce 0W, da eseguire UNA SOLA VOLTA)
REM Crea in dist\<AAAA-MM-GG>\ la pagina DBFlotte1000.html, MemoryDBFlotte1000.html, la copia del
REM file Excel con i dati della pagina (foglio nascosto _ATM_WEB) e LEGGIMI.txt, poi apre la pagina.
REM Copiali nella cartella sincronizzata DB_ETR1000 accanto a DOC_FLOTTE: la pagina legge a ogni
REM apertura il file Excel della sua cartella, quindi gli aggiornamenti passano dal file Excel (0, 0C, 1, 0D).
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

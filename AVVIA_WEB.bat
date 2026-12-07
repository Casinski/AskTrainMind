@echo off
REM AskTrainMind - PAGINA WEB DBFlotte1000.html (voce 0W, da eseguire UNA SOLA VOLTA)
REM Crea in dist\<AAAA-MM-GG>\ solo la pagina DBFlotte1000.html e LEGGIMI.txt (pochi secondi,
REM il file Excel non viene modificato) e la apre. Copiala nella cartella sincronizzata DB_ETR1000
REM accanto al file Excel e a DOC_FLOTTE: a ogni apertura legge il file Excel della sua cartella.
REM I dati della pagina e MemoryDBFlotte1000.html li crea la voce 0C. Procedura completa: USER.md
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

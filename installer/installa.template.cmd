@echo off
rem ---------------------------------------------------------------------------
rem  {{NAME}} - installazione per Excel su Windows
rem
rem  Che cosa fa, solo per l'utente corrente e senza privilegi di amministratore:
rem   1. scarica il manifest (un file XML di testo) da
rem      {{MANIFEST_URL}}
rem   2. lo salva in %LOCALAPPDATA%\ExcelSwissKnife\{{FOLDER}}
rem   3. lo indica a Excel nel registro, in
rem      HKCU\Software\Microsoft\Office\16.0\WEF\Developer
rem  Rilanciandolo si aggiorna o si disinstalla.
rem  Senza domande: /installa oppure /disinstalla
rem ---------------------------------------------------------------------------
setlocal EnableExtensions DisableDelayedExpansion
title {{NAME}}
set "ID={{ID}}"
set "URL={{MANIFEST_URL}}"
set "BASE=%LOCALAPPDATA%\ExcelSwissKnife"
set "CARTELLA=%BASE%\{{FOLDER}}"
set "CHIAVE=HKCU\Software\Microsoft\Office\16.0\WEF\Developer"
set "SYS=%SystemRoot%\System32"
set "ATTENDI=1"

if /i "%~1"=="/installa" set "ATTENDI=" & goto installa
if /i "%~1"=="/disinstalla" set "ATTENDI=" & goto disinstalla

echo.
echo  {{NAME}} per Excel
echo  ------------------------------------------
"%SYS%\reg.exe" query "%CHIAVE%" /v "%ID%" >nul 2>&1
if errorlevel 1 goto nuova

echo  Risulta gia' installato.
echo.
echo   A = aggiorna
echo   D = disinstalla
echo   E = esci
echo.
"%SYS%\choice.exe" /c ADE /n /m " Scegli A, D oppure E: "
if errorlevel 3 exit /b 0
if errorlevel 2 goto disinstalla
goto installa

:nuova
echo  Verra' installato solo per il tuo utente di Windows.
echo.
"%SYS%\choice.exe" /c SN /n /m " Procedo? S = si', N = no: "
if errorlevel 2 exit /b 0

:installa
echo.
if not exist "%SYS%\curl.exe" goto err_curl
if not exist "%CARTELLA%\" mkdir "%CARTELLA%"
if not exist "%CARTELLA%\" goto err_cartella
pushd "%CARTELLA%" || goto err_cartella
echo  Scarico il manifest...
"%SYS%\curl.exe" --fail --silent --show-error --location --proto "=https" --max-time 60 --output manifest.nuovo "%URL%"
if errorlevel 1 goto err_scarica
rem  Controlla che sia davvero il manifest, intero, e non per esempio la pagina di un proxy
"%SYS%\findstr.exe" /i /c:"%ID%" manifest.nuovo >nul || goto err_contenuto
"%SYS%\findstr.exe" /c:"</OfficeApp>" manifest.nuovo >nul || goto err_contenuto
move /y manifest.nuovo manifest.xml >nul || goto err_scarica
popd
"%SYS%\reg.exe" add "%CHIAVE%" /v "%ID%" /t REG_SZ /d "%CARTELLA%\manifest.xml" /f >nul
if errorlevel 1 goto err_registro
echo.
echo  Fatto. Chiudi tutte le finestre di Excel e riaprilo:
echo  sulla barra multifunzione comparira' la scheda {{NAME}}.
set "ESITO=0"
goto fine

:disinstalla
echo.
"%SYS%\reg.exe" delete "%CHIAVE%\%ID%" /f >nul 2>&1
"%SYS%\reg.exe" delete "%CHIAVE%" /v "%ID%" /f >nul 2>&1
"%SYS%\reg.exe" query "%CHIAVE%" /v "%ID%" >nul 2>&1
if not errorlevel 1 goto err_registro
if exist "%CARTELLA%\manifest.xml" del "%CARTELLA%\manifest.xml"
rem  rd senza /s: toglie le cartelle solo se sono vuote
rd "%CARTELLA%" 2>nul
rd "%BASE%" 2>nul
echo  {{NAME}} e' stato disinstallato. Chiudi e riapri Excel.
set "ESITO=0"
goto fine

:err_curl
echo  Serve Windows 10 versione 1803 o successiva (manca curl.exe).
goto errore
:err_cartella
echo  Non riesco a creare la cartella %CARTELLA%
goto errore
:err_scarica
if exist manifest.nuovo del manifest.nuovo
popd
echo  Non riesco a scaricare il manifest. Controlla la connessione a Internet:
echo  %URL%
goto errore
:err_contenuto
if exist manifest.nuovo del manifest.nuovo
popd
echo  Il file scaricato non e' il manifest di {{NAME}}: forse la rete lo blocca.
goto errore
:err_registro
echo  Windows non permette di modificare il registro.
echo  Sui PC aziendali puo' essere una regola dell'IT.
goto errore

:errore
echo  Operazione non completata.
set "ESITO=1"

:fine
echo.
if defined ATTENDI pause
exit /b %ESITO%

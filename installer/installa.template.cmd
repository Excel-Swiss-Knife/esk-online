@echo off
rem ============================================================================
rem  {{NAME}} - {{T:intestazione}}
rem  {{T:sorgente}} https://github.com/Excel-Swiss-Knife/esk-online
rem
rem  {{T:che_cosa}}
rem   {{T:fa_1}}
rem      {{MANIFEST_URL}}
rem   {{T:fa_2}}
rem   {{T:fa_3}}
rem      HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs
rem  {{T:non_installa}}
rem  {{T:senza_domande}}
rem ============================================================================
setlocal EnableExtensions DisableDelayedExpansion
set "NOME={{NAME}}"
set "ID={{ID}}"
set "URL={{MANIFEST_URL}}"
rem  Excel mostra UN SOLO catalogo di tipo cartella condivisa: la versione pubblica e quella DEV
rem  stanno percio' nella stessa cartella e nello stesso catalogo, con due file diversi
set "CARTELLA=%LOCALAPPDATA%\ESK Neo"
set "MANIFESTO={{MANIFEST_FILE}}"
set "WEF=HKCU\Software\Microsoft\Office\16.0\WEF"
set "CATALOGO={{CATALOG_ID}}"
set "CHIAVE=%WEF%\TrustedCatalogs\%CATALOGO%"
rem  Fino alla 0.9.0 il programma si chiamava ESK Online
set "CARTELLAONLINE=%LOCALAPPDATA%\ESK Online"
rem  Fino alla 0.6.1 la DEV aveva cartella e catalogo propri
set "CHIAVEDEV=%WEF%\TrustedCatalogs\{{OLD_DEV_CATALOG_ID}}"
set "CARTELLADEV=%LOCALAPPDATA%\ESK Online DEV"
set "MEMORIA=%LOCALAPPDATA%\Microsoft\Office\16.0\Wef"
set "SYS=%SystemRoot%\System32"
set "VECCHIA=%LOCALAPPDATA%\ExcelSwissKnife"
set "INTERATTIVO=1"
set "DOPO=installa"
rem  Excel accetta solo percorsi di rete: \\localhost\C$ e' il disco C visto da questo stesso PC
set "RETE=\\localhost\%LOCALAPPDATA:~0,1%$%LOCALAPPDATA:~2%"

if /i "%~1"=="/installa" set "INTERATTIVO=" & goto installa
if /i "%~1"=="/ripara" set "INTERATTIVO=" & goto controlla
if /i "%~1"=="/disinstalla" set "INTERATTIVO=" & set "DOPO=disinstalla" & goto controlla

{{T:titolo}}
mode con: cols=80 lines=32
color F0
call :logo
call :presente "%MANIFESTO%"
if not defined PRESENTE goto benvenuto

echo    {{T:gia_1}}
echo    {{T:gia_2}}
call :altra
echo.
echo       {{T:menu_aggiungi}}
echo       {{T:menu_ripara}}
echo       {{T:menu_rimuovi}}
echo       {{T:menu_esci}}
echo.
"%SYS%\choice.exe" {{T:menu_tasti}} /m "{{T:menu_premi}}"
if errorlevel 4 exit /b 0
if errorlevel 3 goto rimuovi
if errorlevel 2 goto ripara
goto installa

:benvenuto
echo    {{T:ciao}}
call :altra
echo.
echo     {{T:ciao_1}}
echo     {{T:ciao_2}}
echo     {{T:ciao_3}}
echo.
echo    {{T:procedo}}
echo.
"%SYS%\choice.exe" {{T:tasti_si_no}} /m "{{T:premi_si_no}}"
if errorlevel 2 exit /b 0

:installa
if defined INTERATTIVO call :logo
if not exist "%SYS%\curl.exe" goto err_curl
if not exist "%RETE%\" goto err_rete

echo    [1/3]  {{T:passo_1}}
if not exist "%CARTELLA%\" mkdir "%CARTELLA%"
pushd "%CARTELLA%" || goto err_cartella
"%SYS%\curl.exe" --fail --silent --show-error --location --proto "=https" --max-time 60 --output manifest.nuovo "%URL%"
if errorlevel 1 goto err_scarica

echo    [2/3]  {{T:passo_2}}
"%SYS%\findstr.exe" /i /c:"%ID%" manifest.nuovo >nul || goto err_contenuto
"%SYS%\findstr.exe" /c:"</OfficeApp>" manifest.nuovo >nul || goto err_contenuto
move /y manifest.nuovo "%MANIFESTO%" >nul || goto err_scarica
popd

echo    [3/3]  {{T:passo_3}}
"%SYS%\reg.exe" add "%CHIAVE%" /v Id /t REG_SZ /d "%CATALOGO%" /f >nul || goto err_registro
"%SYS%\reg.exe" add "%CHIAVE%" /v Url /t REG_SZ /d "%RETE%\ESK Neo" /f >nul || goto err_registro
"%SYS%\reg.exe" add "%CHIAVE%" /v Flags /t REG_DWORD /d 1 /f >nul || goto err_registro
call :unisci
call :pulisci
call :estranei
echo.
echo    ------------------------------------------------------------------------
echo     {{T:fatto}}
echo.
echo      {{T:fatto_1}}
echo      {{T:fatto_2}}
echo      {{T:fatto_3}}
echo      {{T:fatto_4}}
echo.
echo     {{T:fatto_resta}}
echo     {{T:fatto_togli}}
if defined PRESENTE echo     {{T:fatto_altra}}
if defined ESTRANEO echo.
if defined ESTRANEO echo     {{T:estraneo}}
if defined ESTRANEO echo     "%ESTRANEO%"
echo    ------------------------------------------------------------------------
set "ESITO=0"
goto fine

:ripara
call :logo
echo    {{T:ripara_1}}
echo    {{T:ripara_2}}
echo.
echo     {{T:ripara_3}}
echo     {{T:ripara_4}}
echo     {{T:ripara_5}}
echo     {{T:ripara_7}}
echo.
echo    {{T:ripara_6}}
echo    {{T:ripara_8}}
echo    {{T:procedo}}
echo.
"%SYS%\choice.exe" {{T:tasti_si_no}} /m "{{T:premi_si_no}}"
if errorlevel 2 exit /b 0

:controlla
rem  Svuota la memoria dei componenti, poi installa o rimuove (DOPO). Serve anche per rimuovere: togliendo solo il file,
rem  Excel continuerebbe a mostrare un componente senza nome che "non e' piu' disponibile nel server localhost"
for %%P in (EXCEL.EXE WINWORD.EXE POWERPNT.EXE OUTLOOK.EXE) do (
  "%SYS%\tasklist.exe" /fi "imagename eq %%P" 2>nul | "%SYS%\find.exe" /i "%%P" >nul && goto err_aperti
)
rem  Metodo documentato da Microsoft: learn.microsoft.com/office/dev/add-ins/testing/clear-cache
if exist "%MEMORIA%\" rd /s /q "%MEMORIA%" 2>nul
if exist "%MEMORIA%\" goto err_memoria
goto %DOPO%

:rimuovi
call :logo
echo    {{T:rimuovi_1}}
echo    {{T:rimuovi_2}}
echo.
echo     {{T:ripara_3}}
echo     {{T:ripara_4}}
echo     {{T:ripara_5}}
echo     {{T:ripara_7}}
echo.
echo    {{T:ripara_6}}
echo    {{T:ripara_8}}
echo    {{T:rimuovi_3}}
echo.
"%SYS%\choice.exe" {{T:tasti_si_no}} /m "{{T:premi_si_no}}"
if errorlevel 2 exit /b 0
set "DOPO=disinstalla"
goto controlla

:disinstalla
if defined INTERATTIVO call :logo
call :unisci
if exist "%CARTELLA%\%MANIFESTO%" del "%CARTELLA%\%MANIFESTO%"
rem  Il catalogo resta se serve ancora all'altra versione
if exist "%CARTELLA%\{{OTHER_MANIFEST_FILE}}" goto rimosso
"%SYS%\reg.exe" delete "%CHIAVE%" /f >nul 2>&1
"%SYS%\reg.exe" query "%CHIAVE%" >nul 2>&1
if not errorlevel 1 goto err_registro
rem  rd senza /s: toglie la cartella solo se e' vuota
if exist "%CARTELLA%\" rd "%CARTELLA%" 2>nul
:rimosso
call :pulisci
echo    {{T:rimosso}}
if defined PRESENTE echo    {{T:rimosso_altra}}
set "ESITO=0"
goto fine

:presente
rem  PRESENTE vale 1 se il file indicato e' installato
set "PRESENTE="
"%SYS%\reg.exe" query "%CHIAVE%" /v Url >nul 2>&1 && if exist "%CARTELLA%\%~1" set "PRESENTE=1"
"%SYS%\reg.exe" query "%CHIAVE%" /v Url >nul 2>&1 && if exist "%CARTELLAONLINE%\%~1" set "PRESENTE=1"
if not "%~1"=="{{DEV_MANIFEST_FILE}}" exit /b 0
"%SYS%\reg.exe" query "%CHIAVEDEV%" /v Url >nul 2>&1 && set "PRESENTE=1"
exit /b 0

:altra
call :presente "{{OTHER_MANIFEST_FILE}}"
if not defined PRESENTE exit /b 0
echo.
echo    {{T:altra}}
exit /b 0

:unisci
rem  Porta nella cartella nuova quello che c'era in quella con il vecchio nome, e aggiorna il catalogo se c'e' gia'
if not exist "%CARTELLAONLINE%\" goto unisci_dev
if not exist "%CARTELLA%\" mkdir "%CARTELLA%"
for %%F in (manifest.xml {{DEV_MANIFEST_FILE}}) do (
  if not exist "%CARTELLA%\%%F" if exist "%CARTELLAONLINE%\%%F" move /y "%CARTELLAONLINE%\%%F" "%CARTELLA%\%%F" >nul
  if exist "%CARTELLAONLINE%\%%F" del "%CARTELLAONLINE%\%%F"
)
rd "%CARTELLAONLINE%" 2>nul
"%SYS%\reg.exe" query "%CHIAVE%" /v Url >nul 2>&1 && "%SYS%\reg.exe" add "%CHIAVE%" /v Url /t REG_SZ /d "%RETE%\ESK Neo" /f >nul
:unisci_dev
rem  Porta la vecchia installazione DEV nel catalogo comune
"%SYS%\reg.exe" query "%CHIAVEDEV%" >nul 2>&1 || goto unisci_fine
if not exist "%CARTELLA%\" mkdir "%CARTELLA%"
if not exist "%CARTELLA%\{{DEV_MANIFEST_FILE}}" if exist "%CARTELLADEV%\manifest.xml" move /y "%CARTELLADEV%\manifest.xml" "%CARTELLA%\{{DEV_MANIFEST_FILE}}" >nul
if exist "%CARTELLADEV%\manifest.xml" del "%CARTELLADEV%\manifest.xml"
if exist "%CARTELLADEV%\" rd "%CARTELLADEV%" 2>nul
"%SYS%\reg.exe" delete "%CHIAVEDEV%" /f >nul 2>&1
:unisci_fine
rem  Serve per il messaggio finale: c'e' anche l'altra versione?
call :presente "{{OTHER_MANIFEST_FILE}}"
exit /b 0

:estranei
rem  Cerca altre cartelle condivise registrate come catalogo (non le tocca)
set "ESTRANEO="
for /f "tokens=2,*" %%A in ('%SYS%\reg.exe query "%WEF%\TrustedCatalogs" /s /v Url 2^>nul') do call :estraneo "%%B"
exit /b 0
:estraneo
set "U=%~1"
if not defined U exit /b 0
if not "%U:~0,2%"=="\\" exit /b 0
if /i "%U%"=="%RETE%\ESK Neo" exit /b 0
set "ESTRANEO=%U%"
exit /b 0

:pulisci
rem  Toglie quello che ha lasciato la prima versione di questo file (0.3.2)
"%SYS%\reg.exe" delete "%WEF%\Developer" /v "%ID%" /f >nul 2>&1
if exist "%VECCHIA%\{{CHANNEL}}\manifest.xml" del "%VECCHIA%\{{CHANNEL}}\manifest.xml"
if exist "%VECCHIA%\{{CHANNEL}}\" rd "%VECCHIA%\{{CHANNEL}}" 2>nul
if exist "%VECCHIA%\" rd "%VECCHIA%" 2>nul
exit /b 0

:logo
cls
echo {{VERDE}}
echo       _____ ____  _  __  _   _
echo      ^| ____/ ___^|^| ^|/ / ^| \ ^| ^| ___  ___
echo      ^|  _^| \___ \^| ' /  ^|  \^| ^|/ _ \/ _ \
echo      ^| ^|___ ___) ^| . \  ^| ^|\  ^|  __/ (_) ^|
echo      ^|_____^|____/^|_^|\_\ ^|_^| \_^|\___^|\___/
echo.
echo      {{TAGLINE}}{{NERO}}
echo    ------------------------------------------------------------------------
echo.
exit /b 0

:err_aperti
echo.
echo    {{T:err_aperti}}
echo    {{T:err_aperti_1}}
echo    {{T:err_aperti_3}}
if not defined INTERATTIVO goto errore
echo    {{T:err_aperti_2}}
pause >nul
goto controlla
:err_memoria
echo.
echo    {{T:err_memoria}}
goto errore
:err_curl
echo    {{T:err_curl}}
goto errore
:err_rete
echo    {{T:err_rete_1}}
echo    {{T:err_rete_2}}
echo    {{T:err_rete_3}}
goto errore
:err_cartella
echo    {{T:err_cartella}}
goto errore
:err_scarica
if exist manifest.nuovo del manifest.nuovo
popd
echo    {{T:err_scarica}}
echo    %URL%
goto errore
:err_contenuto
if exist manifest.nuovo del manifest.nuovo
popd
echo    {{T:err_contenuto}}
goto errore
:err_registro
echo    {{T:err_registro_1}}
echo    {{T:err_registro_2}}
goto errore

:errore
echo.
echo    {{T:non_completata}}
set "ESITO=1"

:fine
echo.
if defined INTERATTIVO echo    {{T:chiudere}}& pause >nul
exit /b %ESITO%

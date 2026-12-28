@echo off
rem ============================================================================
rem  {{NAME}} - installazione per Excel su Windows
rem  Codice sorgente: https://github.com/Excel-Swiss-Knife/esk-online
rem
rem  Che cosa fa, solo per il tuo utente e senza privilegi di amministratore:
rem   1. scarica il file di configurazione di {{NAME}} (testo XML) da
rem      {{MANIFEST_URL}}
rem   2. lo salva nella cartella %LOCALAPPDATA%\ESK Online
rem   3. indica a Excel quella cartella come catalogo attendibile, nel registro:
rem      HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs
rem  Non installa programmi. Rilanciandolo si ripara o si rimuove.
rem  Senza domande: /installa, /ripara oppure /disinstalla
rem ============================================================================
setlocal EnableExtensions DisableDelayedExpansion
set "NOME={{NAME}}"
set "ID={{ID}}"
set "URL={{MANIFEST_URL}}"
rem  La versione che usa lo stesso file: installando questa, quella viene sostituita (vuoto per la DEV)
set "IDGEMELLA={{TWIN_ID}}"
rem  Excel mostra UN SOLO catalogo di tipo cartella condivisa: tutte le versioni stanno percio'
rem  nella stessa cartella e nello stesso catalogo. La DEV ha un file suo, le altre si sostituiscono
set "CARTELLA=%LOCALAPPDATA%\ESK Online"
set "MANIFESTO={{MANIFEST_FILE}}"
set "WEF=HKCU\Software\Microsoft\Office\16.0\WEF"
set "CATALOGO={{CATALOG_ID}}"
set "CHIAVE=%WEF%\TrustedCatalogs\%CATALOGO%"
rem  Fino alla 0.6.1 la DEV aveva cartella e catalogo propri
set "CHIAVEDEV=%WEF%\TrustedCatalogs\{{OLD_DEV_CATALOG_ID}}"
set "CARTELLADEV=%LOCALAPPDATA%\ESK Online DEV"
set "MEMORIA=%LOCALAPPDATA%\Microsoft\Office\16.0\Wef"
set "SYS=%SystemRoot%\System32"
set "VECCHIA=%LOCALAPPDATA%\ExcelSwissKnife"
set "INTERATTIVO=1"
rem  Excel accetta solo percorsi di rete: \\localhost\C$ e' il disco C visto da questo stesso PC
set "RETE=\\localhost\%LOCALAPPDATA:~0,1%$%LOCALAPPDATA:~2%"

if /i "%~1"=="/installa" set "INTERATTIVO=" & goto installa
if /i "%~1"=="/ripara" set "INTERATTIVO=" & goto controlla
if /i "%~1"=="/disinstalla" set "INTERATTIVO=" & goto disinstalla

title {{NAME}} per Excel
mode con: cols=80 lines=32
color F0
call :logo
call :presente "%MANIFESTO%"
if not defined PRESENTE goto benvenuto
call :gemella
if defined GEMELLA goto scambio

echo    {{NAME}} e' gia' collegato a Excel su questo PC.
echo    Strumenti e correzioni arrivano da soli: non serve reinstallarlo.
call :altra
echo.
echo       [A]  Aggiungi di nuovo  (non vedo la scheda in Excel)
echo       [P]  Ripara             (la scheda ha voci vecchie, o A non basta)
echo       [R]  Rimuovi
echo       [E]  Esci senza cambiare nulla
echo.
"%SYS%\choice.exe" /c APRE /n /m "> Premi A, P, R oppure E: "
if errorlevel 4 exit /b 0
if errorlevel 3 goto rimuovi
if errorlevel 2 goto ripara
goto installa

:scambio
echo    Su questo PC c'e' {{TWIN_NAME}}.
echo    {{NAME}} prende il suo posto: in Excel ne resta una sola.
call :altra
echo.
echo     * I tuoi file non vengono toccati
echo     * Per tornare a {{TWIN_NAME}} basta riaprire il suo installatore
echo.
echo    Procedo?   [S] Si'   [N] No
echo.
"%SYS%\choice.exe" /c SN /n /m "> Premi S oppure N: "
if errorlevel 2 exit /b 0
goto installa

:benvenuto
echo    Ciao! {{NAME}} non e' installato: lo aggiungo a Excel.
call :altra
echo.
echo     * Non installo programmi, solo un file di configurazione
echo     * Vale solo per il tuo utente, senza privilegi di amministratore
echo     * Per rimuoverlo basta riaprire questo file
echo.
echo    Procedo?   [S] Si'   [N] No
echo.
"%SYS%\choice.exe" /c SN /n /m "> Premi S oppure N: "
if errorlevel 2 exit /b 0

:installa
if defined INTERATTIVO call :logo
if not exist "%SYS%\curl.exe" goto err_curl
if not exist "%RETE%\" goto err_rete

echo    [1/3]  Scarico il file di configurazione...
if not exist "%CARTELLA%\" mkdir "%CARTELLA%"
pushd "%CARTELLA%" || goto err_cartella
"%SYS%\curl.exe" --fail --silent --show-error --location --proto "=https" --max-time 60 --output manifest.nuovo "%URL%"
if errorlevel 1 goto err_scarica

echo    [2/3]  Controllo che sia integro...
"%SYS%\findstr.exe" /i /c:"%ID%" manifest.nuovo >nul || goto err_contenuto
"%SYS%\findstr.exe" /c:"</OfficeApp>" manifest.nuovo >nul || goto err_contenuto
rem  Va controllato prima di sovrascrivere il file
call :gemella
move /y manifest.nuovo "%MANIFESTO%" >nul || goto err_scarica
popd

echo    [3/3]  Lo collego a Excel...
"%SYS%\reg.exe" add "%CHIAVE%" /v Id /t REG_SZ /d "%CATALOGO%" /f >nul || goto err_registro
"%SYS%\reg.exe" add "%CHIAVE%" /v Url /t REG_SZ /d "%RETE%\ESK Online" /f >nul || goto err_registro
"%SYS%\reg.exe" add "%CHIAVE%" /v Flags /t REG_DWORD /d 1 /f >nul || goto err_registro
call :unisci
call :pulisci
call :estranei
echo.
echo    ------------------------------------------------------------------------
echo     {{VERDE}}FATTO!{{NERO}}  Manca un solo passaggio, da fare una volta:
echo.
echo      1.  Chiudi tutte le finestre di Excel e riaprilo
echo      2.  Home ^> Componenti aggiuntivi ^> Altri componenti aggiuntivi
echo      3.  Scegli CARTELLA CONDIVISA, poi {{NAME}} e Aggiungi
echo.
echo     La scheda resta sulla barra di Excel e si aggiorna da sola.
if defined GEMELLA echo     {{TWIN_NAME}} non c'e' piu'. Se dopo il riavvio vedi ancora la sua
if defined GEMELLA echo     scheda, riapri questo file e scegli Ripara.
if defined PRESENTE echo     Se manca la scheda {{OTHER_NAME}}, aggiungila dallo stesso elenco.
if defined ESTRANEO echo.
if defined ESTRANEO echo     Attenzione: Excel mostra una sola cartella condivisa e qui ce n'e' un'altra:
if defined ESTRANEO echo     "%ESTRANEO%"
echo    ------------------------------------------------------------------------
set "ESITO=0"
goto fine

:ripara
call :logo
echo    Svuoto la memoria dei componenti aggiuntivi di Office e ricollego
echo    {{NAME}}. I tuoi file non vengono toccati, ma:
echo.
echo     * gli altri componenti presi da una cartella condivisa vanno riaggiunti
echo     * alcuni componenti possono chiederti di accedere di nuovo
echo     * si azzerano preferiti, ultimi usati e opzioni degli strumenti
echo.
echo    Salva il lavoro e chiudi Excel, Word, PowerPoint e Outlook.
echo    Procedo?   [S] Si'   [N] No
echo.
"%SYS%\choice.exe" /c SN /n /m "> Premi S oppure N: "
if errorlevel 2 exit /b 0

:controlla
for %%P in (EXCEL.EXE WINWORD.EXE POWERPNT.EXE OUTLOOK.EXE) do (
  "%SYS%\tasklist.exe" /fi "imagename eq %%P" 2>nul | "%SYS%\find.exe" /i "%%P" >nul && goto err_aperti
)
rem  Metodo documentato da Microsoft: learn.microsoft.com/office/dev/add-ins/testing/clear-cache
if exist "%MEMORIA%\" rd /s /q "%MEMORIA%" 2>nul
if exist "%MEMORIA%\" goto err_memoria
goto installa

:rimuovi
call :logo
echo    Sto per RIMUOVERE {{NAME}} da Excel.
echo    I tuoi file non vengono toccati. Per rimetterlo riapri questo file.
echo.
echo    Lo rimuovo?   [S] Si'   [N] No
echo.
"%SYS%\choice.exe" /c SN /n /m "> Premi S oppure N: "
if errorlevel 2 exit /b 0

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
echo    {{NAME}} e' stato rimosso. Chiudi e riapri Excel.
set "ESITO=0"
goto fine

:presente
rem  PRESENTE vale 1 se il file indicato e' installato
set "PRESENTE="
"%SYS%\reg.exe" query "%CHIAVE%" /v Url >nul 2>&1 && if exist "%CARTELLA%\%~1" set "PRESENTE=1"
if not "%~1"=="{{DEV_MANIFEST_FILE}}" exit /b 0
"%SYS%\reg.exe" query "%CHIAVEDEV%" /v Url >nul 2>&1 && set "PRESENTE=1"
exit /b 0

:gemella
rem  GEMELLA vale 1 se il file installato e' quello della versione da sostituire
set "GEMELLA="
if not defined IDGEMELLA exit /b 0
"%SYS%\findstr.exe" /i /c:"%IDGEMELLA%" "%CARTELLA%\%MANIFESTO%" >nul 2>&1 && set "GEMELLA=1"
exit /b 0

:altra
call :presente "{{OTHER_MANIFEST_FILE}}"
if not defined PRESENTE exit /b 0
echo.
echo    Su questo PC c'e' anche {{OTHER_NAME}}, che ha una scheda sua: non la tolgo.
exit /b 0

:unisci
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
if /i "%U%"=="%RETE%\ESK Online" exit /b 0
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
echo       _____ ____  _  __   ___        _ _
echo      ^| ____/ ___^|^| ^|/ /  / _ \ _ __ ^| (_)_ __   ___
echo      ^|  _^| \___ \^| ' /  ^| ^| ^| ^| '_ \^| ^| ^| '_ \ / _ \
echo      ^| ^|___ ___) ^| . \  ^| ^|_^| ^| ^| ^| ^| ^| ^| ^| ^| ^|  __/
echo      ^|_____^|____/^|_^|\_\  \___/^|_^| ^|_^|_^|_^|_^| ^|_^|\___^|
echo.
echo      {{TAGLINE}}{{NERO}}
echo    ------------------------------------------------------------------------
echo.
exit /b 0

:err_aperti
echo.
echo    C'e' ancora un programma di Office aperto. Chiudi tutte le finestre.
if not defined INTERATTIVO goto errore
echo    Poi premi un tasto per riprovare.
pause >nul
goto controlla
:err_memoria
echo.
echo    Alcuni file sono ancora in uso. Riavvia il PC e riprova.
goto errore
:err_curl
echo    Serve Windows 10 versione 1803 o successiva.
goto errore
:err_rete
echo    Questo PC non permette a Excel di leggere la cartella di {{NAME}}
echo    (condivisione C$ disattivata). E' una regola frequente sui PC aziendali.
echo    Puoi usare {{NAME}} in Excel sul web.
goto errore
:err_cartella
echo    Non riesco a creare la cartella %CARTELLA%
goto errore
:err_scarica
if exist manifest.nuovo del manifest.nuovo
popd
echo    Non riesco a scaricare il file. Controlla la connessione a Internet:
echo    %URL%
goto errore
:err_contenuto
if exist manifest.nuovo del manifest.nuovo
popd
echo    Il file ricevuto non e' quello di {{NAME}}: forse la rete lo blocca.
goto errore
:err_registro
echo    Windows non permette di modificare le impostazioni di Excel.
echo    Sui PC aziendali puo' essere una regola dell'IT.
goto errore

:errore
echo.
echo    Operazione non completata.
set "ESITO=1"

:fine
echo.
if defined INTERATTIVO echo    Premi un tasto per chiudere.& pause >nul
exit /b %ESITO%

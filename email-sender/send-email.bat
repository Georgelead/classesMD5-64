@echo off
setlocal EnableExtensions DisableDelayedExpansion
cd /d "%~dp0"

set "CONFIG_FILE=%~dp0email.cfg"
set "ENGINE=%~dp0send-email.ps1"
set "MAIL_PRESET="
set "MAIL_TO="
set "MAIL_CC="
set "MAIL_BCC="
set "MAIL_SUBJECT="
set "MAIL_BODY="
set "MAIL_BODYFILE="
set "MAIL_ATTACH="
set "MAIL_HTML="
set "MAIL_DRYRUN="
set "MAIL_FROM="
set "MAIL_FROM_NAME="
set "MAIL_SMTP_SERVER="
set "MAIL_SMTP_PORT="
set "MAIL_SMTP_SSL="
set "MAIL_SMTP_USER="
set "CLI_SERVER="
set "CLI_PORT="
set "CLI_SSL="
set "CLI_USER="
set "CLI_FROM="
set "CLI_FROM_NAME="
set "CLI_METHOD="
set "CLI_CLIENT_ID="
set "MAIL_METHOD="
set "MAIL_CLIENT_ID="
set "MAIL_LOGIN="
set "SETUP_MODE="
set "SHOW_HELP="
set "LOGIN_MODE="
set "TEMP_BODY="
set "EXITCODE=0"

if "%~1"=="" goto :after_parse
call :parse_args %*
if errorlevel 1 goto :fail

:after_parse
if defined SHOW_HELP goto :help
if defined SETUP_MODE goto :setup
if defined LOGIN_MODE goto :login

if not exist "%ENGINE%" (
  echo Could not find send-email.ps1 next to this batch file.
  goto :fail
)

call :load_config
if errorlevel 1 goto :fail
call :apply_preset
if errorlevel 1 goto :fail
call :apply_defaults

if not defined MAIL_TO call :interactive
if errorlevel 1 goto :fail

call :validate
if errorlevel 1 goto :fail

where powershell >nul 2>&1
if errorlevel 1 (
  echo PowerShell was not found. This program needs Windows PowerShell.
  goto :fail
)

call :prepare_body
if errorlevel 1 goto :fail

call :ensure_password
if errorlevel 1 goto :fail

call :send
set "EXITCODE=%ERRORLEVEL%"
call :cleanup
exit /b %EXITCODE%

:parse_args
if "%~1"=="" goto :eof
set "ARG=%~1"

if /i "%ARG%"=="/help" goto :arg_help
if /i "%ARG%"=="-h" goto :arg_help
if /i "%ARG%"=="--help" goto :arg_help
if /i "%ARG%"=="/?" goto :arg_help
if /i "%ARG%"=="/setup" goto :arg_setup
if /i "%ARG%"=="/dryrun" goto :arg_dryrun
if /i "%ARG%"=="/html" goto :arg_html
if /i "%ARG%"=="/login" goto :arg_login

if /i "%ARG%"=="/to" goto :arg_to
if /i "%ARG%"=="/cc" goto :arg_cc
if /i "%ARG%"=="/bcc" goto :arg_bcc
if /i "%ARG%"=="/subject" goto :arg_subject
if /i "%ARG%"=="/body" goto :arg_body
if /i "%ARG%"=="/bodyfile" goto :arg_bodyfile
if /i "%ARG%"=="/attach" goto :arg_attach
if /i "%ARG%"=="/from" goto :arg_from
if /i "%ARG%"=="/fromname" goto :arg_fromname
if /i "%ARG%"=="/server" goto :arg_server
if /i "%ARG%"=="/port" goto :arg_port
if /i "%ARG%"=="/ssl" goto :arg_ssl
if /i "%ARG%"=="/user" goto :arg_user
if /i "%ARG%"=="/preset" goto :arg_preset
if /i "%ARG%"=="/config" goto :arg_config
if /i "%ARG%"=="/method" goto :arg_method
if /i "%ARG%"=="/clientid" goto :arg_clientid

echo Unknown option: %ARG%
echo Run send-email.bat /help for usage.
exit /b 1

:arg_help
set "SHOW_HELP=1"
shift
goto :parse_args

:arg_setup
set "SETUP_MODE=1"
shift
goto :parse_args

:arg_dryrun
set "MAIL_DRYRUN=true"
shift
goto :parse_args

:arg_html
set "MAIL_HTML=true"
shift
goto :parse_args

:arg_login
set "LOGIN_MODE=1"
shift
goto :parse_args

:arg_to
if "%~2"=="" goto :missing_value
call :append_list MAIL_TO "%~2"
shift
shift
goto :parse_args

:arg_cc
if "%~2"=="" goto :missing_value
call :append_list MAIL_CC "%~2"
shift
shift
goto :parse_args

:arg_bcc
if "%~2"=="" goto :missing_value
call :append_list MAIL_BCC "%~2"
shift
shift
goto :parse_args

:arg_subject
if "%~2"=="" goto :missing_value
set "MAIL_SUBJECT=%~2"
shift
shift
goto :parse_args

:arg_body
if "%~2"=="" goto :missing_value
set "MAIL_BODY=%~2"
shift
shift
goto :parse_args

:arg_bodyfile
if "%~2"=="" goto :missing_value
set "MAIL_BODYFILE=%~2"
shift
shift
goto :parse_args

:arg_attach
if "%~2"=="" goto :missing_value
call :append_list MAIL_ATTACH "%~2"
shift
shift
goto :parse_args

:arg_from
if "%~2"=="" goto :missing_value
set "MAIL_FROM=%~2"
set "CLI_FROM=1"
shift
shift
goto :parse_args

:arg_fromname
if "%~2"=="" goto :missing_value
set "MAIL_FROM_NAME=%~2"
set "CLI_FROM_NAME=1"
shift
shift
goto :parse_args

:arg_server
if "%~2"=="" goto :missing_value
set "MAIL_SMTP_SERVER=%~2"
set "CLI_SERVER=1"
shift
shift
goto :parse_args

:arg_port
if "%~2"=="" goto :missing_value
set "MAIL_SMTP_PORT=%~2"
set "CLI_PORT=1"
shift
shift
goto :parse_args

:arg_ssl
if "%~2"=="" goto :missing_value
set "MAIL_SMTP_SSL=%~2"
set "CLI_SSL=1"
shift
shift
goto :parse_args

:arg_user
if "%~2"=="" goto :missing_value
set "MAIL_SMTP_USER=%~2"
set "CLI_USER=1"
shift
shift
goto :parse_args

:arg_preset
if "%~2"=="" goto :missing_value
set "MAIL_PRESET=%~2"
shift
shift
goto :parse_args

:arg_config
if "%~2"=="" goto :missing_value
set "CONFIG_FILE=%~2"
shift
shift
goto :parse_args

:arg_method
if "%~2"=="" goto :missing_value
set "MAIL_METHOD=%~2"
set "CLI_METHOD=1"
shift
shift
goto :parse_args

:arg_clientid
if "%~2"=="" goto :missing_value
set "MAIL_CLIENT_ID=%~2"
set "CLI_CLIENT_ID=1"
shift
shift
goto :parse_args

:missing_value
echo Missing value for %ARG%
exit /b 1

:append_list
set "LIST_NAME=%~1"
set "LIST_VALUE=%~2"
call set "CURRENT=%%%LIST_NAME%%%"
if defined CURRENT (
  call set "%LIST_NAME%=%CURRENT%;%LIST_VALUE%"
) else (
  call set "%LIST_NAME%=%LIST_VALUE%"
)
goto :eof

:load_config
if not exist "%CONFIG_FILE%" goto :eof
for /f "usebackq eol=# tokens=1,* delims==" %%A in ("%CONFIG_FILE%") do (
  call :apply_config_line "%%A" "%%B"
)
goto :eof

:apply_config_line
set "CFG_KEY=%~1"
set "CFG_VAL=%~2"
if not defined CFG_KEY goto :eof
call :ltrim CFG_KEY
call :ltrim CFG_VAL

if /i "%CFG_KEY%"=="SMTP_SERVER" if not defined MAIL_SMTP_SERVER if not defined CLI_SERVER set "MAIL_SMTP_SERVER=%CFG_VAL%"
if /i "%CFG_KEY%"=="SMTP_PORT" if not defined MAIL_SMTP_PORT if not defined CLI_PORT set "MAIL_SMTP_PORT=%CFG_VAL%"
if /i "%CFG_KEY%"=="SMTP_SSL" if not defined MAIL_SMTP_SSL if not defined CLI_SSL set "MAIL_SMTP_SSL=%CFG_VAL%"
if /i "%CFG_KEY%"=="SMTP_USER" if not defined MAIL_SMTP_USER if not defined CLI_USER set "MAIL_SMTP_USER=%CFG_VAL%"
if /i "%CFG_KEY%"=="SMTP_PASS" if not defined MAIL_SMTP_PASS set "MAIL_SMTP_PASS=%CFG_VAL%"
if /i "%CFG_KEY%"=="FROM" if not defined MAIL_FROM if not defined CLI_FROM set "MAIL_FROM=%CFG_VAL%"
if /i "%CFG_KEY%"=="FROM_NAME" if not defined MAIL_FROM_NAME if not defined CLI_FROM_NAME set "MAIL_FROM_NAME=%CFG_VAL%"
if /i "%CFG_KEY%"=="METHOD" if not defined MAIL_METHOD if not defined CLI_METHOD set "MAIL_METHOD=%CFG_VAL%"
if /i "%CFG_KEY%"=="CLIENT_ID" if not defined MAIL_CLIENT_ID if not defined CLI_CLIENT_ID set "MAIL_CLIENT_ID=%CFG_VAL%"
goto :eof

:ltrim
call set "TRIM_SRC=%%%~1%%"
if not defined TRIM_SRC goto :eof
:ltrim_loop
if "%TRIM_SRC:~0,1%"==" " (
  set "TRIM_SRC=%TRIM_SRC:~1%"
  goto :ltrim_loop
)
call set "%~1=%TRIM_SRC%"
goto :eof

:apply_preset
if not defined MAIL_PRESET goto :eof
if defined CLI_SERVER goto :eof
if /i "%MAIL_PRESET%"=="gmail" (
  set "MAIL_SMTP_SERVER=smtp.gmail.com"
  if not defined CLI_PORT set "MAIL_SMTP_PORT=587"
  if not defined CLI_SSL set "MAIL_SMTP_SSL=true"
  goto :eof
)
if /i "%MAIL_PRESET%"=="outlook" (
  set "MAIL_SMTP_SERVER=smtp-mail.outlook.com"
  if not defined CLI_PORT set "MAIL_SMTP_PORT=587"
  if not defined CLI_SSL set "MAIL_SMTP_SSL=true"
  if not defined CLI_METHOD set "MAIL_METHOD=oauth"
  goto :eof
)
if /i "%MAIL_PRESET%"=="office365" (
  set "MAIL_SMTP_SERVER=smtp.office365.com"
  if not defined CLI_PORT set "MAIL_SMTP_PORT=587"
  if not defined CLI_SSL set "MAIL_SMTP_SSL=true"
  if not defined CLI_METHOD set "MAIL_METHOD=oauth"
  goto :eof
)
echo Unknown preset: %MAIL_PRESET%
echo Use gmail, outlook, or office365.
exit /b 1

:apply_defaults
if not defined MAIL_SMTP_PORT set "MAIL_SMTP_PORT=587"
if not defined MAIL_SMTP_SSL set "MAIL_SMTP_SSL=true"
if not defined MAIL_FROM if defined MAIL_SMTP_USER set "MAIL_FROM=%MAIL_SMTP_USER%"
if not defined MAIL_METHOD if defined MAIL_SMTP_SERVER (
  echo %MAIL_SMTP_SERVER% | findstr /i "outlook.com office365.com" >nul
  if not errorlevel 1 set "MAIL_METHOD=oauth"
)
if not defined MAIL_METHOD set "MAIL_METHOD=smtp"
if /i "%MAIL_METHOD%"=="oauth" if not defined MAIL_SMTP_SERVER set "MAIL_SMTP_SERVER=smtp-mail.outlook.com"
goto :eof

:interactive
echo Send Email
echo.
if not exist "%CONFIG_FILE%" (
  echo No email.cfg found. Run send-email.bat /setup first, or continue and enter SMTP details.
  echo.
)
set /p "MAIL_TO=To: "
if not defined MAIL_TO (
  echo A recipient is required.
  exit /b 1
)
set /p "MAIL_CC=CC (optional): "
set /p "MAIL_SUBJECT=Subject: "
set /p "MAIL_BODYFILE=Body file (optional, press Enter to type one line): "
if not defined MAIL_BODYFILE set /p "MAIL_BODY=Body: "
set /p "MAIL_ATTACH=Attachment (optional): "
if not defined MAIL_SMTP_SERVER set /p "MAIL_SMTP_SERVER=SMTP server: "
if not defined MAIL_FROM set /p "MAIL_FROM=From address: "
if not defined MAIL_SMTP_USER set /p "MAIL_SMTP_USER=SMTP username (optional): "
echo.
goto :eof

:validate
if not defined MAIL_SMTP_SERVER (
  echo SMTP server is missing. Set it in email.cfg or pass /server.
  exit /b 1
)
if not defined MAIL_FROM (
  echo From address is missing. Set FROM in email.cfg or pass /from.
  exit /b 1
)
if not defined MAIL_TO (
  echo Recipient is missing. Pass /to or run the program with no options.
  exit /b 1
)
if defined MAIL_BODY if defined MAIL_BODYFILE (
  echo Use either /body or /bodyfile, not both.
  exit /b 1
)
if not defined MAIL_BODY if not defined MAIL_BODYFILE (
  echo Message body is missing. Pass /body or /bodyfile.
  exit /b 1
)
if defined MAIL_BODYFILE if not exist "%MAIL_BODYFILE%" (
  echo Body file was not found: %MAIL_BODYFILE%
  exit /b 1
)
goto :eof

:prepare_body
if defined MAIL_BODYFILE goto :eof
set "TEMP_BODY=%TEMP%\send-email-body-%RANDOM%%RANDOM%.txt"
set "MAIL_BODYFILE=%TEMP_BODY%"
powershell -NoProfile -ExecutionPolicy Bypass -Command "[System.IO.File]::WriteAllText($env:MAIL_BODYFILE, [string]$env:MAIL_BODY, (New-Object System.Text.UTF8Encoding $false))"
if errorlevel 1 (
  echo Could not write the message body to a temporary file.
  exit /b 1
)
goto :eof

:ensure_password
if /i "%MAIL_METHOD%"=="oauth" goto :eof
if not defined MAIL_SMTP_USER goto :eof
if defined MAIL_SMTP_PASS goto :eof
if defined MAIL_DRYRUN goto :eof
for /f "usebackq delims=" %%P in (`powershell -NoProfile -ExecutionPolicy Bypass -Command "$secure = Read-Host -Prompt 'SMTP password' -AsSecureString; $ptr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure); try { [Runtime.InteropServices.Marshal]::PtrToStringAuto($ptr) } finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($ptr) }"`) do set "MAIL_SMTP_PASS=%%P"
if not defined MAIL_SMTP_PASS (
  echo SMTP password was not entered.
  exit /b 1
)
goto :eof

:send
powershell -NoProfile -ExecutionPolicy Bypass -File "%ENGINE%"
exit /b %ERRORLEVEL%

:cleanup
if defined TEMP_BODY if exist "%TEMP_BODY%" del /q "%TEMP_BODY%" >nul 2>&1
goto :eof

:login
if not exist "%ENGINE%" (
  echo Could not find send-email.ps1 next to this batch file.
  exit /b 1
)
call :load_config
where powershell >nul 2>&1
if errorlevel 1 (
  echo PowerShell was not found. This program needs Windows PowerShell.
  exit /b 1
)
if not defined MAIL_CLIENT_ID (
  echo CLIENT_ID is missing.
  echo Add the Microsoft app client ID to email.cfg, or pass /clientid.
  echo See README.md for the app registration steps.
  exit /b 1
)
set "MAIL_LOGIN=true"
powershell -NoProfile -ExecutionPolicy Bypass -File "%ENGINE%"
exit /b %ERRORLEVEL%

:setup
echo Create email.cfg
echo.
set "SETUP_PRESET="
set /p "SETUP_PRESET=Preset (gmail / outlook / office365 / blank for custom): "
set "SETUP_SERVER="
set "SETUP_PORT=587"
set "SETUP_SSL=true"
set "SETUP_USER="
set "SETUP_FROM="
set "SETUP_FROM_NAME="
if /i "%SETUP_PRESET%"=="gmail" set "SETUP_SERVER=smtp.gmail.com"
if /i "%SETUP_PRESET%"=="outlook" set "SETUP_SERVER=smtp-mail.outlook.com"
if /i "%SETUP_PRESET%"=="office365" set "SETUP_SERVER=smtp.office365.com"
if not defined SETUP_SERVER set /p "SETUP_SERVER=SMTP server: "
set /p "SETUP_PORT=SMTP port [587]: "
if not defined SETUP_PORT set "SETUP_PORT=587"
set /p "SETUP_USER=SMTP username: "
set /p "SETUP_FROM=From address [%SETUP_USER%]: "
if not defined SETUP_FROM set "SETUP_FROM=%SETUP_USER%"
set /p "SETUP_FROM_NAME=From display name: "
set "SETUP_CLIENT_ID="
if /i "%SETUP_PRESET%"=="outlook" set /p "SETUP_CLIENT_ID=Microsoft app client ID: "
if /i "%SETUP_PRESET%"=="office365" set /p "SETUP_CLIENT_ID=Microsoft app client ID: "
if exist "%CONFIG_FILE%" (
  set "SETUP_OVERWRITE="
  set /p "SETUP_OVERWRITE=email.cfg already exists. Overwrite? (y/n): "
  if /i not "%SETUP_OVERWRITE%"=="y" (
    echo Setup cancelled.
    exit /b 1
  )
)
if not defined SETUP_SERVER (
  echo SMTP server is required.
  exit /b 1
)
if not defined SETUP_FROM (
  echo From address is required.
  exit /b 1
)
> "%CONFIG_FILE%" echo # Created by send-email.bat /setup
>> "%CONFIG_FILE%" echo # Leave SMTP_PASS empty to be prompted when sending.
>> "%CONFIG_FILE%" echo SMTP_SERVER=%SETUP_SERVER%
>> "%CONFIG_FILE%" echo SMTP_PORT=%SETUP_PORT%
>> "%CONFIG_FILE%" echo SMTP_SSL=%SETUP_SSL%
>> "%CONFIG_FILE%" echo SMTP_USER=%SETUP_USER%
>> "%CONFIG_FILE%" echo SMTP_PASS=
>> "%CONFIG_FILE%" echo FROM=%SETUP_FROM%
>> "%CONFIG_FILE%" echo FROM_NAME=%SETUP_FROM_NAME%
if /i "%SETUP_PRESET%"=="outlook" >> "%CONFIG_FILE%" echo METHOD=oauth
if /i "%SETUP_PRESET%"=="office365" >> "%CONFIG_FILE%" echo METHOD=oauth
if /i "%SETUP_PRESET%"=="outlook" >> "%CONFIG_FILE%" echo CLIENT_ID=%SETUP_CLIENT_ID%
if /i "%SETUP_PRESET%"=="office365" >> "%CONFIG_FILE%" echo CLIENT_ID=%SETUP_CLIENT_ID%
echo Saved %CONFIG_FILE%
if /i "%SETUP_PRESET%"=="outlook" goto :setup_oauth_done
if /i "%SETUP_PRESET%"=="office365" goto :setup_oauth_done
echo Add an app password to SMTP_PASS only if you want unattended sending.
exit /b 0

:setup_oauth_done
echo Outlook and Microsoft 365 reject mailbox passwords for SMTP.
echo Put your app registration client ID in CLIENT_ID, then run send-email.bat /login
exit /b 0

:help
echo Send Email - Windows batch SMTP client
echo.
echo Usage:
echo   send-email.bat
echo   send-email.bat /setup
echo   send-email.bat /to ADDRESS /subject TEXT /body TEXT
echo   send-email.bat /to ADDRESS /subject TEXT /bodyfile FILE [/attach FILE]
echo.
echo Options:
echo   /to ADDRESS         Recipient, or several separated by ; or ,
echo   /cc ADDRESS         Carbon copy
echo   /bcc ADDRESS        Blind carbon copy
echo   /subject TEXT       Subject line
echo   /body TEXT          Message text
echo   /bodyfile FILE      Read the body from a UTF-8 text file
echo   /html               Send the body as HTML
echo   /attach FILE        Attach a file; repeat for more files
echo   /from ADDRESS       From address
echo   /fromname NAME      From display name
echo   /server HOST        SMTP server
echo   /port NUMBER        SMTP port ^(default 587^)
echo   /ssl true^|false     Use TLS ^(default true^)
echo   /user NAME          SMTP username
echo   /preset NAME        gmail, outlook, or office365
echo   /method NAME        smtp or oauth
echo   /clientid ID        Microsoft app client ID for Outlook sign-in
echo   /config FILE        Config file ^(default email.cfg^)
echo   /dryrun             Show the message and do not send
echo   /login              Sign in to Microsoft for Outlook sending
echo   /setup              Create email.cfg
echo   /help               Show this help
echo.
echo Config file keys: SMTP_SERVER, SMTP_PORT, SMTP_SSL, SMTP_USER, SMTP_PASS, FROM, FROM_NAME, METHOD, CLIENT_ID
echo Password may also be supplied in the MAIL_SMTP_PASS environment variable.
echo Outlook and Microsoft 365 need METHOD=oauth and CLIENT_ID. Mailbox passwords are rejected.
echo Use port 587 with SSL/TLS. Port 465 implicit TLS is not supported.
exit /b 0

:fail
call :cleanup
exit /b 1

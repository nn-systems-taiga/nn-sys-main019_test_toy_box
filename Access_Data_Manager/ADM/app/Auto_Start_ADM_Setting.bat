@echo off
rem Access_Data_Manager_ver0.0「Access_Data_Manager：サーバ設定用」
rem 用途  ：プログラムを各PCへコピーし、スタートアップ登録してサーバを起動する
rem 使い方：引数なし＝共有利用 ／ local＝単独デモ

rem --------------------------------------------------------------------------------------------------------------------------------------------------
rem 初期設定 開始
rem --------------------------------------------------------------------------------------------------------------------------------------------------
setlocal
chcp 932 >nul
set "APP_NAME=Access_Data_Manager"
set "NODE_MAJOR=26"
set "PORT=8766"
set "BASE_URL=http://127.0.0.1:%PORT%/"
set "SRC_DIR=%~dp0."
set "HOME_DIR=%LOCALAPPDATA%\%APP_NAME%"
set "APP_DIR=%HOME_DIR%\app"
set "LNK=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\%APP_NAME%.lnk"
set "PS_EXE=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
rem テスト用の共有先（JSの SOURCE_ROOT と合わせる）
set "DRIVE=J:"
set "SHARE=\\test\ADM"

rem 引数を検査する
set "MODE="
if "%~1"=="" goto ARGS_OK
if /i not "%~1"=="local" goto ERR_ARG
if not "%~2"=="" goto ERR_ARG
set "MODE=local"
:ARGS_OK
rem --------------------------------------------------------------------------------------------------------------------------------------------------
rem 初期設定 終了
rem --------------------------------------------------------------------------------------------------------------------------------------------------

rem --------------------------------------------------------------------------------------------------------------------------------------------------
rem 環境確認 開始
rem --------------------------------------------------------------------------------------------------------------------------------------------------
rem Node.jsの有無と版を確認する
where node >nul 2>&1
if errorlevel 1 goto ERR_NODE
set "NODE_VER="
for /f "tokens=1 delims=v." %%v in ('node -v') do set "NODE_VER=%%v"
if not "%NODE_VER%"=="%NODE_MAJOR%" goto ERR_NODE

rem Node.jsと同じビット数のDBドライバを確認する
set "NODE_ARCH="
for /f %%a in ('node -p process.arch') do set "NODE_ARCH=%%a"
set "REG_VIEW=/reg:64"
set "PS_DB=%PS_EXE%"
if "%NODE_ARCH%"=="ia32" set "REG_VIEW=/reg:32"
if "%NODE_ARCH%"=="ia32" set "PS_DB=%SystemRoot%\SysWOW64\WindowsPowerShell\v1.0\powershell.exe"
reg query "HKLM\SOFTWARE\ODBC\ODBCINST.INI\ODBC Drivers" /v "Microsoft Access Driver (*.mdb, *.accdb)" %REG_VIEW% >nul 2>&1
if errorlevel 1 goto ERR_DRIVER

rem 配布元のファイルを確認する
if not exist "%SRC_DIR%\%APP_NAME%.js" goto ERR_SOURCE
if not exist "%SRC_DIR%\%APP_NAME%.html" goto ERR_SOURCE
if not exist "%SRC_DIR%\%APP_NAME%.css" goto ERR_SOURCE
if not exist "%SRC_DIR%\Template.accdb" goto ERR_SOURCE

rem odbcライブラリを使う古いJSでないことを確認する
findstr /l /c:"require('odbc')" "%SRC_DIR%\%APP_NAME%.js" >nul
if not errorlevel 1 goto ERR_OLD_JS
rem --------------------------------------------------------------------------------------------------------------------------------------------------
rem 環境確認 終了
rem --------------------------------------------------------------------------------------------------------------------------------------------------

rem --------------------------------------------------------------------------------------------------------------------------------------------------
rem 実行確認 開始
rem --------------------------------------------------------------------------------------------------------------------------------------------------
echo.
echo 次の内容を実行します。
if "%MODE%"=="" echo   ・共有フォルダーを %DRIVE% ドライブに割り当て（未設定の場合）
echo   1. 起動中のサーバを停止
echo   2. プログラムをこのPCへコピー：%APP_DIR%
echo   3. スタートアップに登録し、画面を出さずにサーバを起動
echo.
echo 常駐の目的：普段のブラウザから %BASE_URL% でデータを扱えるようにするため
if "%MODE%"=="local" echo 利用方法　：単独デモ（DBはこのPC内に置きます）
if "%MODE%"=="" echo 利用方法　：共有利用
echo.
set "ANS="
set /p "ANS=実行しますか？ (y/N): "
if /i not "%ANS%"=="y" goto CANCEL
rem --------------------------------------------------------------------------------------------------------------------------------------------------
rem 実行確認 終了
rem --------------------------------------------------------------------------------------------------------------------------------------------------

rem --------------------------------------------------------------------------------------------------------------------------------------------------
rem サーバ停止とコピー 開始
rem --------------------------------------------------------------------------------------------------------------------------------------------------
rem 共有利用の場合は、共有フォルダーをドライブに割り当てる
if "%MODE%"=="local" goto DRIVE_DONE
if exist "%DRIVE%\app\%APP_NAME%.js" goto DRIVE_DONE
if exist "%DRIVE%\" goto ERR_DRIVE_USED
net use %DRIVE% "%SHARE%" /persistent:yes
if errorlevel 1 goto ERR_SHARE
:DRIVE_DONE

rem 起動中のサーバを停止し、ポートの空きを確認する
call :STOP_SERVER
if errorlevel 1 goto ERR_STOP
"%PS_EXE%" -NoProfile -Command "if (Get-NetTCPConnection -LocalPort $env:PORT -State Listen -ErrorAction SilentlyContinue) { exit 1 }; exit 0"
if errorlevel 1 goto ERR_PORT

rem 作業フォルダーを作成する
if not exist "%APP_DIR%" mkdir "%APP_DIR%"
if not exist "%HOME_DIR%\logs" mkdir "%HOME_DIR%\logs"

rem 手元のコピーから実行した場合はコピーを省く
if /i "%~dp0"=="%APP_DIR%\" goto COPY_DONE
robocopy "%SRC_DIR%" "%APP_DIR%" /MIR /R:2 /W:2 /NFL /NDL /NJH /NJS /NP
if errorlevel 8 goto ERR_COPY
:COPY_DONE

rem PowerShellからDBへ接続できるかを、手元のひな形で確認する
"%PS_DB%" -NoProfile -Command "$ErrorActionPreference='Stop'; if($ExecutionContext.SessionState.LanguageMode -ne 'FullLanguage'){ exit 1 }; try { $c=New-Object System.Data.Odbc.OdbcConnection('Driver={Microsoft Access Driver (*.mdb, *.accdb)};DBQ='+$env:APP_DIR+'\Template.accdb;'); $c.Open(); $c.Close() } catch { Write-Host $_.Exception.Message; exit 1 }"
if errorlevel 1 goto ERR_DB

rem 単独デモでDBがない場合だけ空のDBをコピーする
if not "%MODE%"=="local" goto DB_DONE
if not exist "%HOME_DIR%\data" mkdir "%HOME_DIR%\data"
if not exist "%HOME_DIR%\backup" mkdir "%HOME_DIR%\backup"
if exist "%HOME_DIR%\data\%APP_NAME%.accdb" goto DB_DONE
copy "%APP_DIR%\Template.accdb" "%HOME_DIR%\data\%APP_NAME%.accdb" >nul
if errorlevel 1 goto ERR_COPY
:DB_DONE
rem --------------------------------------------------------------------------------------------------------------------------------------------------
rem サーバ停止とコピー 終了
rem --------------------------------------------------------------------------------------------------------------------------------------------------

rem --------------------------------------------------------------------------------------------------------------------------------------------------
rem 登録と起動 開始
rem --------------------------------------------------------------------------------------------------------------------------------------------------
rem スタートアップに登録する（引数も引き継ぐ）
set "RUN_ARGS='%APP_NAME%.js','launch'"
if "%MODE%"=="local" set "RUN_ARGS=%RUN_ARGS%,'local'"
set "PS_ARGS=-NoProfile -WindowStyle Hidden -Command Start-Process node %RUN_ARGS% -WindowStyle Hidden"
"%PS_EXE%" -NoProfile -Command "$ErrorActionPreference='Stop'; $s=(New-Object -ComObject WScript.Shell).CreateShortcut($env:LNK); $s.TargetPath=$env:PS_EXE; $s.Arguments=$env:PS_ARGS; $s.WorkingDirectory=$env:APP_DIR; $s.WindowStyle=7; $s.Save()"
if errorlevel 1 goto ERR_REGIST

rem すぐに起動して待機を確認する
"%PS_EXE%" -NoProfile -Command "Start-Process -FilePath $env:LNK"
echo サーバの起動を確認しています...
"%PS_EXE%" -NoProfile -Command "for($i=0; $i -lt 30; $i++){ try { $r=Invoke-WebRequest -UseBasicParsing -Uri ($env:BASE_URL+'api/ping') -Headers @{'X-ADM-Control'='bat'} -TimeoutSec 2; if($r.Content -like ('*'+$env:APP_NAME+'*')){ exit 0 } } catch {}; Start-Sleep -Seconds 1 }; exit 1"
if errorlevel 1 goto ERR_START

echo.
echo 設定が完了しました。次のURLをブックマークしてください。
echo   %BASE_URL%
pause
exit /b 0
rem --------------------------------------------------------------------------------------------------------------------------------------------------
rem 登録と起動 終了
rem --------------------------------------------------------------------------------------------------------------------------------------------------

rem --------------------------------------------------------------------------------------------------------------------------------------------------
rem サーバ停止の共通処理 開始
rem --------------------------------------------------------------------------------------------------------------------------------------------------
:STOP_SERVER
rem 待機中の場合は停止を要求し、終了を最大10回確認する
"%PS_EXE%" -NoProfile -Command "$h=@{'X-ADM-Control'='bat'}; $p=$env:BASE_URL+'api/ping'; try { $r=Invoke-WebRequest -UseBasicParsing -Uri $p -Headers $h -TimeoutSec 2 } catch { exit 0 }; if($r.Content -notlike ('*'+$env:APP_NAME+'*')){ exit 0 }; try { $null=Invoke-WebRequest -UseBasicParsing -Method Post -Uri ($env:BASE_URL+'api/stop') -Headers $h -TimeoutSec 5 } catch { exit 1 }; for($i=0; $i -lt 10; $i++){ Start-Sleep -Seconds 1; try { $null=Invoke-WebRequest -UseBasicParsing -Uri $p -Headers $h -TimeoutSec 2 } catch { exit 0 } }; exit 1"
exit /b %errorlevel%
rem --------------------------------------------------------------------------------------------------------------------------------------------------
rem サーバ停止の共通処理 終了
rem --------------------------------------------------------------------------------------------------------------------------------------------------

rem --------------------------------------------------------------------------------------------------------------------------------------------------
rem エラー表示 開始
rem --------------------------------------------------------------------------------------------------------------------------------------------------
:ERR_ARG
echo 引数が正しくありません。引数なし、または local を指定してください。
goto FAILED
:ERR_NODE
echo Node.js %NODE_MAJOR% 系が見つかりません。インストールしてから実行し直してください。
goto FAILED
:ERR_DRIVER
echo Accessのドライバが見つかりません。
echo Node.js（%NODE_ARCH%）と同じビット数の Microsoft 365 Access Runtime を導入してください。
goto FAILED
:ERR_SOURCE
echo 必要なファイルがありません。appフォルダーの中から実行してください。
goto FAILED
:ERR_OLD_JS
echo JSが古い方式のままです。PowerShell接続に対応したJSに差し替えてください。
goto FAILED
:ERR_DRIVE_USED
echo %DRIVE% はほかの用途で使われています。管理者に連絡してください。
goto FAILED
:ERR_SHARE
echo %SHARE% に接続できません。ネットワークとアカウントを確認してください。
goto FAILED
:ERR_STOP
echo 起動中のサーバを停止できませんでした。サインアウトしてから実行し直してください。
goto FAILED
:ERR_PORT
echo ポート %PORT% が使用中です。使っているソフトを終了してから実行し直してください。
goto FAILED
:ERR_COPY
echo コピーに失敗しました。接続先と権限を確認してください。
goto FAILED
:ERR_DB
echo PowerShellからDBに接続できません。この画面を管理者か情報システム部門に見せてください。
goto FAILED
:ERR_REGIST
echo スタートアップへの登録に失敗しました。情報システム部門に確認してください。
goto FAILED
:ERR_START
echo サーバの起動を確認できませんでした。次のログを確認してください。
echo   %HOME_DIR%\logs
echo 登録を解除する場合は Auto_Start_ADM_Release.bat を実行してください。
goto FAILED
:CANCEL
echo 中止しました。
:FAILED
pause
exit /b 1
rem --------------------------------------------------------------------------------------------------------------------------------------------------
rem エラー表示 終了
rem --------------------------------------------------------------------------------------------------------------------------------------------------

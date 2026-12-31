@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
title 月次売上レポート作成

echo ============================================
echo  月次売上レポート作成ツール
echo ============================================
echo.

rem --- Python の確認（py ランチャー優先、なければ python） ---
set "PYCMD="
py --version >nul 2>&1
if not errorlevel 1 set "PYCMD=py"
if not defined PYCMD (
    python --version >nul 2>&1
    if not errorlevel 1 set "PYCMD=python"
)
if not defined PYCMD (
    echo [エラー] Python が見つかりませんでした。
    echo.
    echo 対処方法:
    echo   1. https://www.python.org/downloads/ から Python をインストールしてください。
    echo   2. インストール画面で「Add python.exe to PATH」にチェックを入れてください。
    echo   3. インストール後、このファイルをもう一度ダブルクリックしてください。
    echo.
    pause
    exit /b 10
)
echo Python を確認しました。
echo.

rem --- 必要ライブラリの確認・インストール ---
%PYCMD% -c "import pandas, openpyxl, chardet" >nul 2>&1
if errorlevel 1 (
    echo 必要な部品（ライブラリ）が足りないため、インストールします。
    echo インターネット接続が必要です。少し時間がかかる場合があります...
    echo.
    %PYCMD% -m pip install -r requirements.txt
    if errorlevel 1 (
        echo.
        echo [エラー] ライブラリのインストールに失敗しました。
        echo.
        echo 対処方法:
        echo   - インターネットに接続されているか確認してください。
        echo   - 社内ネットワークの場合は、プロキシ設定が必要なことがあります。
        echo   - 時間をおいて、もう一度ダブルクリックしてください。
        echo.
        pause
        exit /b 11
    )
    echo インストールが完了しました。
    echo.
)

rem --- レポート生成 ---
echo レポートを作成しています...
echo.
%PYCMD% build_monthly_report.py
set "RESULT=%errorlevel%"
echo.

if "%RESULT%"=="0" (
    echo ============================================
    echo  完了しました。
    echo  output フォルダの monthly_sales_report.xlsx を開いてください。
    echo  サマリーシートの「検算結果」が OK になっているか確認してください。
    echo ============================================
) else if "%RESULT%"=="2" (
    echo ============================================
    echo  入力ファイルに問題があり、レポートを作れませんでした。
    echo  上のメッセージを確認し、input フォルダに
    echo  売上ファイル（CSV / Excel）を入れてから再実行してください。
    echo ============================================
) else if "%RESULT%"=="3" (
    echo ============================================
    echo  有効な明細が1件も見つかりませんでした。
    echo  入力ファイルの列名・日付・数量などを確認してください。
    echo  詳しくは logs フォルダの最新ログを見てください。
    echo ============================================
) else (
    echo ============================================
    echo  エラーが発生しました（終了コード: %RESULT%）。
    echo  出力ファイルを Excel で開いたままにしていないか確認してください。
    echo  詳しくは logs フォルダの最新ログを見てください。
    echo ============================================
)
echo.
pause
exit /b %RESULT%

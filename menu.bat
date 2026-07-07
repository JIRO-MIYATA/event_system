@echo off
chcp 65001 > nul
cd /d "%~dp0"

echo ==================================================
echo   AI-OCR 名刺管理 ＆ 受付システム 統合ポータル
echo ==================================================

:: 実行PCでの初回起動時やライブラリ追加時のための自動セットアップ処理
echo [システム] 必要なパッケージの確認と自動インストールを実行しています...
python -m pip install -r requirements.txt --quiet
if %errorlevel% neq 0 (
    echo.
    echo ⚠️ [エラー] 必要なパッケージのインストールに失敗しました。
    echo インターネットに接続されていることを確認し、もう一度起動してください。
    echo.
    pause
    exit /b
)

echo.
echo [システム] 正常に準備が完了しました。
echo [システム] ブラウザでポータル画面を起動しています...
echo ==================================================
streamlit run menu_web.py --server.port 8501

@echo off
chcp 65001 >nul
rem ダブルクリックで OfficePDF を起動（Windows）。ファイルやフォルダをこのアイコンにドロップしてもOK
cd /d "%~dp0"
where pyw >nul 2>nul && (start "" pyw -3 officepdf.py %* & exit /b)
where pythonw >nul 2>nul && (start "" pythonw officepdf.py %* & exit /b)
echo Python 3 が見つかりません。https://www.python.org/ からインストールしてください。
pause

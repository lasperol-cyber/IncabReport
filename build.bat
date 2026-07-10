@chcp 65001 >nul
@echo off
rem ── Инкаб · Студия отчётов — сборка портативного exe ──
echo [1/3] Устанавливаю зависимости...
pip install -r requirements.txt pyinstaller || goto :err
echo [2/3] Собираю ReportStudio.exe (PyInstaller, один файл)...
pyinstaller --noconfirm --clean --onefile --windowed --name ReportStudio --add-data "ui;ui" app.py || goto :err
echo [3/3] Готово. Файл: dist\ReportStudio.exe
echo Рядом с exe появятся папка templates и settings.json — переносите их вместе.
pause
exit /b 0
:err
echo Сборка прервана — см. сообщение выше.
pause
exit /b 1

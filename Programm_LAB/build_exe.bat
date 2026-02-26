@echo off
echo Установка PyInstaller...
python -m pip install pyinstaller

echo.
echo Создание exe файла с встроенной иконкой...
if exist flask_icon-icons.com_50389.ico (
    python -m PyInstaller --onefile --windowed --name "Расчет" --icon=flask_icon-icons.com_50389.ico --add-data "flask_icon-icons.com_50389.ico;." main.py
) else (
    echo Предупреждение: файл flask_icon-icons.com_50389.ico не найден, exe будет без иконки.
    python -m PyInstaller --onefile --windowed --name "Расчет" main.py
)

echo.
echo Готово! exe файл находится в папке dist
pause


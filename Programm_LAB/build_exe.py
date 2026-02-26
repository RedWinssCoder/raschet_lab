#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Скрипт для сборки приложения в exe файл"""

import subprocess
import sys
import os

def main():
    print("Установка PyInstaller...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "pyinstaller"])
    
    print("\nСоздание exe файла с встроенной иконкой...")
    
    icon_file = "flask_icon-icons.com_50389.ico"
    if os.path.exists(icon_file):
        cmd = [
            sys.executable, "-m", "PyInstaller",
            "--onefile",
            "--windowed",
            "--name", "Расчет",
            "--icon", icon_file,
            "--add-data", f"{icon_file};.",
            "main.py"
        ]
    else:
        print("Предупреждение: файл flask_icon-icons.com_50389.ico не найден, exe будет без иконки.")
        cmd = [
            sys.executable, "-m", "PyInstaller",
            "--onefile",
            "--windowed",
            "--name", "Расчет",
            "main.py"
        ]
    
    subprocess.check_call(cmd)
    
    print("\nГотово! exe файл находится в папке dist")
    input("Нажмите Enter для выхода...")

if __name__ == "__main__":
    main()


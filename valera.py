#!/usr/bin/env python3
"""Фотоукладчик Валера — точка входа. Код приложения лежит в пакете valera_app.

Запуск из исходников:  python valera.py
Сборка exe (Windows):  pyinstaller --noconfirm --clean Valera.spec
"""
import sys

from valera_app.main import main

if __name__ == "__main__":
    sys.exit(main())

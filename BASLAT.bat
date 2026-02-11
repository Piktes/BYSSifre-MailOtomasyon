@echo off
title LDAP Sifre Degistirme Araci Yukleniyor...
color 0A

echo.
echo ==================================================
echo   Gerekli kutuphaneler kontrol ediliyor...
echo   Lutfen pencereyi kapatmayin.
echo ==================================================
echo.

python -m pip install pandas selenium python-docx webdriver-manager openpyxl

echo.
echo ==================================================
echo   Kurulum tamamlandi (veya zaten vardi).
echo   Program baslatiliyor...
echo ==================================================
echo.

python sifre_botu.py

pause
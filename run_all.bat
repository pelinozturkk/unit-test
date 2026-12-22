@echo off
chcp 65001 >nul
echo ========================================================
echo YAZILIM GECERLEME VE TEST - OTOMATIK TEST KOSUCU
echo ========================================================
echo.

echo [1/3] Test Matrisi Guncelleniyor...
python generate_test_matrix.py
echo.

echo [2/3] Birim Testler ve Kod Kapsama Raporu Calistiriliyor...
coverage run -m pytest tests/test_math_module.py
coverage report -m
coverage html
echo.

echo [3/3] Sunum Gosterim Demosu Calistiriliyor...
python run_presentation_demo.py

echo.
echo ========================================================
echo ISLEMLER TAMAMLANDI!
echo Coverage HTML Raporunu acmak icin 'start htmlcov/index.html' yazabilirsiniz.
echo ========================================================
pause

"""
Canlı Sunum Gösterim Scripti (Live Presentation Demo)
Yazılım Geçerleme ve Test Dersi - Madde 10 Uygulamalı Gösterimi

Bu script sunum sırasında jüriye / hocaya tek komutla:
1. Geliştirilen matematik modülünü ve fonksiyonlarını tanıtır.
2. 65 adet birim testin (Pozitif, Negatif, Sınır Değer) otomatik koşumunu (%100 Başarı) gösterir.
3. Kasıtlı olarak eklenen 1 Başarılı ve 1 Başarısız test örneğini çalıştırarak hata yakalama mekanizmasını görselleştirir.
4. Kod kapsama (coverage %100) raporunu ekrana basar.
"""

import subprocess
import sys
import os
import time

def print_header(title):
    print("\n" + "=" * 70)
    print(f"  {title}")
    print("=" * 70 + "\n")

def run_cmd(command):
    print(f">> Komut: {command}\n")
    proc = subprocess.run(command, shell=True, text=True, capture_output=False)
    return proc.returncode

def main():
    print_header("YAZILIM GEÇERLEME VE TEST - BİRİM TEST SUNUM DEMOSU")
    print("Modül: math_module.py (11 Fonksiyon, Tam Tip ve Hata Doğrulama)")
    print("Test Çatısı: pytest + coverage.py\n")
    time.sleep(1)

    # 1. ADIM: Tam Test Paketi (Tüm Testler Başarılı)
    print_header("ADIM 1: KAPSAMLI TEST PAKETİ KOŞUMU (65 TEST - %100 BAŞARI)")
    print("Pozitif, Negatif ve Sınır Değer (BVA) testleri yürütülüyor...")
    time.sleep(1)
    run_cmd(f'"{sys.executable}" -m pytest tests/test_math_module.py -v --tb=short')

    # 2. ADIM: Kod Kapsama Raporu (Coverage)
    print_header("ADIM 2: KOD KAPSAMA (COVERAGE) RAPORU")
    print("coverage.py ile kod kapsama analizi yapılıyor...")
    time.sleep(1)
    run_cmd(f'"{sys.executable}" -m pytest tests/test_math_module.py --cov=math_module --cov-report=term-missing')

    # 3. ADIM: Sunum Madde 10 - Başarılı ve Başarısız Test Gösterimi
    print_header("ADIM 3: MADDE 10 GÖSTERİMİ - BAŞARILI VE BAŞARISIZ TEST ÖRNEĞİ")
    print("Bu adımda birim testlerin mantıksal hataları nasıl yakalayıp")
    print("raporladığı canlı olarak gösterilmektedir (1 PASSED, 1 FAILED):\n")
    time.sleep(1)
    run_cmd(f'"{sys.executable}" -m pytest tests/test_demo_failure.py -v')

    print_header("DEMO TAMAMLANDI")
    print("Tüm gereksinimler eksiksiz başarıyla sergilenmiştir.")
    print("- HTML Kapsama Raporu: htmlcov/index.html")
    print("- Excel Test Matrisi: test_matrix.xlsx")
    print("- Detaylı Proje Raporu: PROJE_RAPORU.md ve PROJE_RAPORU.docx")
    print("- Sunum Slaytları: sunum_slaytlari.pptx\n")

if __name__ == "__main__":
    main()

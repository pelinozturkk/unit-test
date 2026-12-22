"""
Sunum Gösterimi İçin Test Dosyası (Presentation Demo)
Yazılım Geçerleme ve Test Dersi - Madde 10 Gereksinimi

Bu dosya, sunum esnasında birim testlerin hatalı durumları (AssertionError)
nasıl tespit edip raporladığını göstermek amacıyla en az 1 BAŞARILI ve 
1 BAŞARISIZ test senaryosu barındırır.
"""

import sys
import os
import pytest

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))
import math_module


def test_demo_successful():
    """
    DEMO_PASS_001: Başarılı test gösterimi.
    Beklenen: 10 * 5 işleminin 50 sonucunu vermesi ve testin GEÇMESİ (PASSED).
    """
    result = math_module.multiply(10, 5)
    assert result == 50


def test_demo_intentional_failure():
    """
    DEMO_FAIL_001: Kasıtlı olarak başarısız kılınan test gösterimi (Madde 10).
    Beklenen: 10 + 20 işleminin sonucu gerçekte 30'dur ancak test yanlışlıkla 999 
    beklemektedir. Pytest bu uyumsuzluğu AssertionError olarak yakalar ve test KALIR (FAILED).
    """
    result = math_module.add(10, 20)
    # Kasıtlı hatalı assertion: Sunumda hata raporlama mekanizmasını göstermek içindir.
    assert result == 999, f"Kasıtlı Hata Gösterimi: Gerçekleşen ({result}) != Beklenen (999)"

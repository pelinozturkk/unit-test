"""
Test Matrisi Oluşturucu (Test Matrix Generator)
Yazılım Geçerleme ve Test Dersi - Madde 6 Gereksinimi

Bu script, hazırlanan tüm test senaryolarını çalıştırır, gerçekleşen sonuçları
ve durumları (PASS/FAIL) tespit eder, ardından hem Excel (test_matrix.xlsx)
hem de Markdown formatında tam detaylı Test Matrisini üretir.
"""

import os
import sys
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

sys.path.insert(0, os.path.abspath(os.path.dirname(__file__)))
import math_module

test_cases_data = [
    # ADD
    {
        "id": "TC_ADD_001",
        "function": "add(a, b)",
        "type": "Pozitif / Normal",
        "description": "İki pozitif tam sayının toplanması",
        "inputs": "a = 10, b = 25",
        "expected": "35",
        "test_call": lambda: math_module.add(10, 25),
        "expected_val": 35
    },
    {
        "id": "TC_ADD_002",
        "function": "add(a, b)",
        "type": "Pozitif / Normal",
        "description": "İki negatif tam sayının toplanması",
        "inputs": "a = -15, b = -5",
        "expected": "-20",
        "test_call": lambda: math_module.add(-15, -5),
        "expected_val": -20
    },
    {
        "id": "TC_ADD_003",
        "function": "add(a, b)",
        "type": "Sınır Değer (BVA)",
        "description": "Sıfır ile toplama (etkisiz eleman)",
        "inputs": "a = 42, b = 0",
        "expected": "42",
        "test_call": lambda: math_module.add(42, 0),
        "expected_val": 42
    },
    {
        "id": "TC_ADD_004",
        "function": "add(a, b)",
        "type": "Pozitif / Hassasiyet",
        "description": "Ondalıklı sayıların toplanması",
        "inputs": "a = 0.1, b = 0.2",
        "expected": "0.3 (yaklaşık)",
        "test_call": lambda: round(math_module.add(0.1, 0.2), 4),
        "expected_val": 0.3
    },
    {
        "id": "TC_ADD_005",
        "function": "add(a, b)",
        "type": "Negatif / Tip Hatası",
        "description": "String veri girilmesi durumunda tip denetimi",
        "inputs": "a = '10', b = 5",
        "expected": "TypeError: 'a' sayısal bir değer olmalıdır.",
        "test_call": lambda: _expect_ex(lambda: math_module.add("10", 5), TypeError),
        "expected_val": "TypeError"
    },
    {
        "id": "TC_ADD_006",
        "function": "add(a, b)",
        "type": "Negatif / Tip Hatası",
        "description": "Boolean veri girilmesi durumunda tip denetimi",
        "inputs": "a = True, b = 5",
        "expected": "TypeError: 'a' sayısal bir değer olmalıdır.",
        "test_call": lambda: _expect_ex(lambda: math_module.add(True, 5), TypeError),
        "expected_val": "TypeError"
    },
    {
        "id": "TC_ADD_007",
        "function": "add(a, b)",
        "type": "Sınır Değer (BVA)",
        "description": "Çok büyük sayılarla toplama işlemi",
        "inputs": "a = 10^14, b = 10^14",
        "expected": "2 * 10^14",
        "test_call": lambda: math_module.add(10**14, 10**14),
        "expected_val": 2 * 10**14
    },

    # SUBTRACT
    {
        "id": "TC_SUB_001",
        "function": "subtract(a, b)",
        "type": "Pozitif / Normal",
        "description": "Pozitif tam sayıların çıkarılması",
        "inputs": "a = 50, b = 20",
        "expected": "30",
        "test_call": lambda: math_module.subtract(50, 20),
        "expected_val": 30
    },
    {
        "id": "TC_SUB_002",
        "function": "subtract(a, b)",
        "type": "Pozitif / Normal",
        "description": "Negatif sayılardan çıkarma",
        "inputs": "a = -10, b = -20",
        "expected": "10",
        "test_call": lambda: math_module.subtract(-10, -20),
        "expected_val": 10
    },
    {
        "id": "TC_SUB_003",
        "function": "subtract(a, b)",
        "type": "Sınır Değer (BVA)",
        "description": "Sayının kendisinden çıkarılması",
        "inputs": "a = 999.5, b = 999.5",
        "expected": "0.0",
        "test_call": lambda: math_module.subtract(999.5, 999.5),
        "expected_val": 0.0
    },
    {
        "id": "TC_SUB_004",
        "function": "subtract(a, b)",
        "type": "Pozitif / Normal",
        "description": "Ondalıklı sayılarla çıkarma",
        "inputs": "a = 5.5, b = 2.2",
        "expected": "3.3",
        "test_call": lambda: round(math_module.subtract(5.5, 2.2), 2),
        "expected_val": 3.3
    },
    {
        "id": "TC_SUB_005",
        "function": "subtract(a, b)",
        "type": "Negatif / Tip Hatası",
        "description": "Liste parametresi ile çıkarma işlemi",
        "inputs": "a = [1, 2], b = 5",
        "expected": "TypeError",
        "test_call": lambda: _expect_ex(lambda: math_module.subtract([1, 2], 5), TypeError),
        "expected_val": "TypeError"
    },

    # MULTIPLY
    {
        "id": "TC_MUL_001",
        "function": "multiply(a, b)",
        "type": "Pozitif / Normal",
        "description": "Pozitif tam sayıların çarpımı",
        "inputs": "a = 6, b = 7",
        "expected": "42",
        "test_call": lambda: math_module.multiply(6, 7),
        "expected_val": 42
    },
    {
        "id": "TC_MUL_002",
        "function": "multiply(a, b)",
        "type": "Pozitif / Normal",
        "description": "Ters işaretli sayıların çarpımı",
        "inputs": "a = 8, b = -4",
        "expected": "-32",
        "test_call": lambda: math_module.multiply(8, -4),
        "expected_val": -32
    },
    {
        "id": "TC_MUL_003",
        "function": "multiply(a, b)",
        "type": "Sınır Değer (BVA)",
        "description": "Sıfır ile çarpma (yutan eleman)",
        "inputs": "a = 999, b = 0",
        "expected": "0",
        "test_call": lambda: math_module.multiply(999, 0),
        "expected_val": 0
    },
    {
        "id": "TC_MUL_004",
        "function": "multiply(a, b)",
        "type": "Sınır Değer (BVA)",
        "description": "1 ile çarpma (etkisiz eleman)",
        "inputs": "a = 15, b = 1",
        "expected": "15",
        "test_call": lambda: math_module.multiply(15, 1),
        "expected_val": 15
    },
    {
        "id": "TC_MUL_005",
        "function": "multiply(a, b)",
        "type": "Pozitif / Normal",
        "description": "Ondalıklı sayıların çarpımı",
        "inputs": "a = 2.5, b = 4.0",
        "expected": "10.0",
        "test_call": lambda: math_module.multiply(2.5, 4.0),
        "expected_val": 10.0
    },
    {
        "id": "TC_MUL_006",
        "function": "multiply(a, b)",
        "type": "Negatif / Tip Hatası",
        "description": "None değeri ile çarpma",
        "inputs": "a = None, b = 4",
        "expected": "TypeError",
        "test_call": lambda: _expect_ex(lambda: math_module.multiply(None, 4), TypeError),
        "expected_val": "TypeError"
    },

    # DIVIDE
    {
        "id": "TC_DIV_001",
        "function": "divide(a, b)",
        "type": "Pozitif / Normal",
        "description": "Tam bölünen iki pozitif sayı",
        "inputs": "a = 20, b = 4",
        "expected": "5.0",
        "test_call": lambda: math_module.divide(20, 4),
        "expected_val": 5.0
    },
    {
        "id": "TC_DIV_002",
        "function": "divide(a, b)",
        "type": "Pozitif / Normal",
        "description": "Kesirli bölme sonucu",
        "inputs": "a = 7, b = 2",
        "expected": "3.5",
        "test_call": lambda: math_module.divide(7, 2),
        "expected_val": 3.5
    },
    {
        "id": "TC_DIV_003",
        "function": "divide(a, b)",
        "type": "Pozitif / Normal",
        "description": "Negatif sayının bölünmesi",
        "inputs": "a = -15, b = 3",
        "expected": "-5.0",
        "test_call": lambda: math_module.divide(-15, 3),
        "expected_val": -5.0
    },
    {
        "id": "TC_DIV_004",
        "function": "divide(a, b)",
        "type": "Sınır Değer (BVA)",
        "description": "Payın sıfır olması durumu",
        "inputs": "a = 0, b = 10",
        "expected": "0.0",
        "test_call": lambda: math_module.divide(0, 10),
        "expected_val": 0.0
    },
    {
        "id": "TC_DIV_005",
        "function": "divide(a, b)",
        "type": "Negatif / Hata Durumu",
        "description": "Sıfıra bölme hatası kontrolü",
        "inputs": "a = 10, b = 0",
        "expected": "ZeroDivisionError: Bölen 0 olamaz.",
        "test_call": lambda: _expect_ex(lambda: math_module.divide(10, 0), ZeroDivisionError),
        "expected_val": "ZeroDivisionError"
    },
    {
        "id": "TC_DIV_006",
        "function": "divide(a, b)",
        "type": "Negatif / Tip Hatası",
        "description": "Bölenin string olması durumu",
        "inputs": "a = 10, b = '2'",
        "expected": "TypeError",
        "test_call": lambda: _expect_ex(lambda: math_module.divide(10, "2"), TypeError),
        "expected_val": "TypeError"
    },

    # POWER
    {
        "id": "TC_POW_001",
        "function": "power(base, exponent)",
        "type": "Pozitif / Normal",
        "description": "Standart pozitif üs alma",
        "inputs": "base = 2, exponent = 8",
        "expected": "256",
        "test_call": lambda: math_module.power(2, 8),
        "expected_val": 256
    },
    {
        "id": "TC_POW_002",
        "function": "power(base, exponent)",
        "type": "Sınır Değer (BVA)",
        "description": "Sıfırıncı kuvvet (x^0 = 1)",
        "inputs": "base = 5, exponent = 0",
        "expected": "1",
        "test_call": lambda: math_module.power(5, 0),
        "expected_val": 1
    },
    {
        "id": "TC_POW_003",
        "function": "power(base, exponent)",
        "type": "Pozitif / Normal",
        "description": "Negatif üs alma (x^-n)",
        "inputs": "base = 2, exponent = -2",
        "expected": "0.25",
        "test_call": lambda: math_module.power(2, -2),
        "expected_val": 0.25
    },
    {
        "id": "TC_POW_004",
        "function": "power(base, exponent)",
        "type": "Pozitif / Normal",
        "description": "Kesirli üs alma (karekök hesabı)",
        "inputs": "base = 16, exponent = 0.5",
        "expected": "4.0",
        "test_call": lambda: math_module.power(16, 0.5),
        "expected_val": 4.0
    },
    {
        "id": "TC_POW_005",
        "function": "power(base, exponent)",
        "type": "Sınır / Hata Durumu",
        "description": "0^0 belirsizliği denetimi",
        "inputs": "base = 0, exponent = 0",
        "expected": "ValueError: 0^0 matematiksel olarak tanımsız",
        "test_call": lambda: _expect_ex(lambda: math_module.power(0, 0), ValueError),
        "expected_val": "ValueError"
    },
    {
        "id": "TC_POW_006",
        "function": "power(base, exponent)",
        "type": "Negatif / Hata Durumu",
        "description": "Negatif tabanın kesirli reel üssü",
        "inputs": "base = -4, exponent = 0.5",
        "expected": "ValueError",
        "test_call": lambda: _expect_ex(lambda: math_module.power(-4, 0.5), ValueError),
        "expected_val": "ValueError"
    },
    {
        "id": "TC_POW_007",
        "function": "power(base, exponent)",
        "type": "Negatif / Tip Hatası",
        "description": "Geçersiz parametre tipi girilmesi",
        "inputs": "base = '2', exponent = 3",
        "expected": "TypeError",
        "test_call": lambda: _expect_ex(lambda: math_module.power("2", 3), TypeError),
        "expected_val": "TypeError"
    },

    # SQUARE ROOT
    {
        "id": "TC_SQRT_001",
        "function": "square_root(x)",
        "type": "Pozitif / Normal",
        "description": "Tam kare sayının karekökü",
        "inputs": "x = 49",
        "expected": "7.0",
        "test_call": lambda: math_module.square_root(49),
        "expected_val": 7.0
    },
    {
        "id": "TC_SQRT_002",
        "function": "square_root(x)",
        "type": "Pozitif / Normal",
        "description": "Ondalıklı sayının karekökü",
        "inputs": "x = 2.25",
        "expected": "1.5",
        "test_call": lambda: math_module.square_root(2.25),
        "expected_val": 1.5
    },
    {
        "id": "TC_SQRT_003",
        "function": "square_root(x)",
        "type": "Sınır Değer (BVA)",
        "description": "Sıfırın karekökü",
        "inputs": "x = 0",
        "expected": "0.0",
        "test_call": lambda: math_module.square_root(0),
        "expected_val": 0.0
    },
    {
        "id": "TC_SQRT_004",
        "function": "square_root(x)",
        "type": "Negatif / Hata Durumu",
        "description": "Negatif sayının karekökü hatası",
        "inputs": "x = -9",
        "expected": "ValueError: Negatif bir sayının karekökü...",
        "test_call": lambda: _expect_ex(lambda: math_module.square_root(-9), ValueError),
        "expected_val": "ValueError"
    },
    {
        "id": "TC_SQRT_005",
        "function": "square_root(x)",
        "type": "Negatif / Tip Hatası",
        "description": "String veri için tip hatası",
        "inputs": "x = '16'",
        "expected": "TypeError",
        "test_call": lambda: _expect_ex(lambda: math_module.square_root("16"), TypeError),
        "expected_val": "TypeError"
    },

    # FACTORIAL
    {
        "id": "TC_FACT_001",
        "function": "factorial(n)",
        "type": "Pozitif / Normal",
        "description": "Pozitif tam sayının faktöriyeli",
        "inputs": "n = 5",
        "expected": "120",
        "test_call": lambda: math_module.factorial(5),
        "expected_val": 120
    },
    {
        "id": "TC_FACT_002",
        "function": "factorial(n)",
        "type": "Sınır Değer (Alt Sınır)",
        "description": "0! sınır değeri kontrolü",
        "inputs": "n = 0",
        "expected": "1",
        "test_call": lambda: math_module.factorial(0),
        "expected_val": 1
    },
    {
        "id": "TC_FACT_003",
        "function": "factorial(n)",
        "type": "Sınır Değer (BVA)",
        "description": "1! sınır değeri kontrolü",
        "inputs": "n = 1",
        "expected": "1",
        "test_call": lambda: math_module.factorial(1),
        "expected_val": 1
    },
    {
        "id": "TC_FACT_004",
        "function": "factorial(n)",
        "type": "Sınır Değer (Üst Sınır)",
        "description": "n=1000 izin verilen üst sınır değeri",
        "inputs": "n = 1000",
        "expected": "Başarılı (Büyük int üretimi)",
        "test_call": lambda: "Başarılı (Büyük int üretimi)" if math_module.factorial(1000) > 0 else "Hata",
        "expected_val": "Başarılı (Büyük int üretimi)"
    },
    {
        "id": "TC_FACT_005",
        "function": "factorial(n)",
        "type": "Sınır Değer (Sınır Aşımı)",
        "description": "n=1001 üst sınır aşımı hatası",
        "inputs": "n = 1001",
        "expected": "ValueError: maksimum faktöriyel sınırı 1000'dir",
        "test_call": lambda: _expect_ex(lambda: math_module.factorial(1001), ValueError),
        "expected_val": "ValueError"
    },
    {
        "id": "TC_FACT_006",
        "function": "factorial(n)",
        "type": "Negatif / Hata Durumu",
        "description": "Negatif sayı faktöriyel tanımsızlığı",
        "inputs": "n = -1",
        "expected": "ValueError: Negatif sayıların faktöriyeli tanımlı değildir",
        "test_call": lambda: _expect_ex(lambda: math_module.factorial(-1), ValueError),
        "expected_val": "ValueError"
    },
    {
        "id": "TC_FACT_007",
        "function": "factorial(n)",
        "type": "Negatif / Tip Hatası",
        "description": "Ondalıklı float sayısı verilmesi",
        "inputs": "n = 4.5",
        "expected": "TypeError: yalnızca tam sayı kabul eder",
        "test_call": lambda: _expect_ex(lambda: math_module.factorial(4.5), TypeError),
        "expected_val": "TypeError"
    },
    {
        "id": "TC_FACT_008",
        "function": "factorial(n)",
        "type": "Negatif / Tip Hatası",
        "description": "Boolean veri girilmesi",
        "inputs": "n = True",
        "expected": "TypeError",
        "test_call": lambda: _expect_ex(lambda: math_module.factorial(True), TypeError),
        "expected_val": "TypeError"
    },

    # MODULUS
    {
        "id": "TC_MOD_001",
        "function": "modulus(a, b)",
        "type": "Pozitif / Normal",
        "description": "Standart modüler kalan hesabı",
        "inputs": "a = 17, b = 5",
        "expected": "2",
        "test_call": lambda: math_module.modulus(17, 5),
        "expected_val": 2
    },
    {
        "id": "TC_MOD_002",
        "function": "modulus(a, b)",
        "type": "Sınır Değer (BVA)",
        "description": "Tam katı olan sayılarda mod (kalan 0)",
        "inputs": "a = 20, b = 5",
        "expected": "0",
        "test_call": lambda: math_module.modulus(20, 5),
        "expected_val": 0
    },
    {
        "id": "TC_MOD_003",
        "function": "modulus(a, b)",
        "type": "Negatif / Hata Durumu",
        "description": "Sıfıra göre mod alma hatası",
        "inputs": "a = 10, b = 0",
        "expected": "ZeroDivisionError: Sıfır ile mod alma yapılamaz",
        "test_call": lambda: _expect_ex(lambda: math_module.modulus(10, 0), ZeroDivisionError),
        "expected_val": "ZeroDivisionError"
    },
    {
        "id": "TC_MOD_004",
        "function": "modulus(a, b)",
        "type": "Negatif / Tip Hatası",
        "description": "String girdi ile mod alma",
        "inputs": "a = '10', b = 2",
        "expected": "TypeError",
        "test_call": lambda: _expect_ex(lambda: math_module.modulus("10", 2), TypeError),
        "expected_val": "TypeError"
    },

    # PERCENTAGE
    {
        "id": "TC_PERC_001",
        "function": "percentage(part, whole)",
        "type": "Pozitif / Normal",
        "description": "Standart yüzde hesaplama",
        "inputs": "part = 25, whole = 100",
        "expected": "25.0",
        "test_call": lambda: math_module.percentage(25, 100),
        "expected_val": 25.0
    },
    {
        "id": "TC_PERC_002",
        "function": "percentage(part, whole)",
        "type": "Pozitif / Normal",
        "description": "Parçanın bütünden büyük olması (>%100)",
        "inputs": "part = 150, whole = 100",
        "expected": "150.0",
        "test_call": lambda: math_module.percentage(150, 100),
        "expected_val": 150.0
    },
    {
        "id": "TC_PERC_003",
        "function": "percentage(part, whole)",
        "type": "Sınır Değer (BVA)",
        "description": "Parçanın sıfır olması durumu",
        "inputs": "part = 0, whole = 50",
        "expected": "0.0",
        "test_call": lambda: math_module.percentage(0, 50),
        "expected_val": 0.0
    },
    {
        "id": "TC_PERC_004",
        "function": "percentage(part, whole)",
        "type": "Negatif / Hata Durumu",
        "description": "Bütünün (paydanın) sıfır olması",
        "inputs": "part = 50, whole = 0",
        "expected": "ZeroDivisionError: bütün (payda) 0 olamaz",
        "test_call": lambda: _expect_ex(lambda: math_module.percentage(50, 0), ZeroDivisionError),
        "expected_val": "ZeroDivisionError"
    },
    {
        "id": "TC_PERC_005",
        "function": "percentage(part, whole)",
        "type": "Negatif / Tip Hatası",
        "description": "Geçersiz tip parametresi",
        "inputs": "part = 50, whole = '100'",
        "expected": "TypeError",
        "test_call": lambda: _expect_ex(lambda: math_module.percentage(50, "100"), TypeError),
        "expected_val": "TypeError"
    },

    # LOGARITHM
    {
        "id": "TC_LOG_001",
        "function": "logarithm(x, base)",
        "type": "Pozitif / Normal",
        "description": "Varsayılan 10 tabanında logaritma",
        "inputs": "x = 100, base = 10",
        "expected": "2.0",
        "test_call": lambda: round(math_module.logarithm(100), 2),
        "expected_val": 2.0
    },
    {
        "id": "TC_LOG_002",
        "function": "logarithm(x, base)",
        "type": "Pozitif / Normal",
        "description": "2 tabanında logaritma (log2(32))",
        "inputs": "x = 32, base = 2",
        "expected": "5.0",
        "test_call": lambda: round(math_module.logarithm(32, 2), 2),
        "expected_val": 5.0
    },
    {
        "id": "TC_LOG_003",
        "function": "logarithm(x, base)",
        "type": "Sınır Değer (BVA)",
        "description": "log(1) = 0 sınır testi",
        "inputs": "x = 1, base = 10",
        "expected": "0.0",
        "test_call": lambda: math_module.logarithm(1, 10),
        "expected_val": 0.0
    },
    {
        "id": "TC_LOG_004",
        "function": "logarithm(x, base)",
        "type": "Sınır / Hata Durumu",
        "description": "x = 0 için tanımsızlık hatası",
        "inputs": "x = 0, base = 10",
        "expected": "ValueError: x sayısı kesinlikle 0'dan büyük olmalıdır",
        "test_call": lambda: _expect_ex(lambda: math_module.logarithm(0), ValueError),
        "expected_val": "ValueError"
    },
    {
        "id": "TC_LOG_005",
        "function": "logarithm(x, base)",
        "type": "Negatif / Hata Durumu",
        "description": "x < 0 için tanımsızlık hatası",
        "inputs": "x = -5, base = 10",
        "expected": "ValueError",
        "test_call": lambda: _expect_ex(lambda: math_module.logarithm(-5), ValueError),
        "expected_val": "ValueError"
    },
    {
        "id": "TC_LOG_006",
        "function": "logarithm(x, base)",
        "type": "Sınır / Hata Durumu",
        "description": "Tabanın base = 1 olması hatası",
        "inputs": "x = 10, base = 1",
        "expected": "ValueError: Logaritma tabanı 1 olamaz",
        "test_call": lambda: _expect_ex(lambda: math_module.logarithm(10, 1), ValueError),
        "expected_val": "ValueError"
    },
    {
        "id": "TC_LOG_007",
        "function": "logarithm(x, base)",
        "type": "Negatif / Hata Durumu",
        "description": "Tabanın negatif veya sıfır olması",
        "inputs": "x = 10, base = -2",
        "expected": "ValueError: Logaritma tabanı kesinlikle 0'dan büyük olmalıdır",
        "test_call": lambda: _expect_ex(lambda: math_module.logarithm(10, -2), ValueError),
        "expected_val": "ValueError"
    },
    {
        "id": "TC_LOG_008",
        "function": "logarithm(x, base)",
        "type": "Negatif / Tip Hatası",
        "description": "Geçersiz string parametre",
        "inputs": "x = '10', base = 2",
        "expected": "TypeError",
        "test_call": lambda: _expect_ex(lambda: math_module.logarithm("10", 2), TypeError),
        "expected_val": "TypeError"
    },

    # ABSOLUTE
    {
        "id": "TC_ABS_001",
        "function": "absolute(x)",
        "type": "Pozitif / Normal",
        "description": "Pozitif sayının mutlak değeri",
        "inputs": "x = 15",
        "expected": "15",
        "test_call": lambda: math_module.absolute(15),
        "expected_val": 15
    },
    {
        "id": "TC_ABS_002",
        "function": "absolute(x)",
        "type": "Pozitif / Normal",
        "description": "Negatif ondalıklı sayının mutlak değeri",
        "inputs": "x = -24.5",
        "expected": "24.5",
        "test_call": lambda: math_module.absolute(-24.5),
        "expected_val": 24.5
    },
    {
        "id": "TC_ABS_003",
        "function": "absolute(x)",
        "type": "Sınır Değer (BVA)",
        "description": "Sıfırın mutlak değeri",
        "inputs": "x = 0",
        "expected": "0",
        "test_call": lambda: math_module.absolute(0),
        "expected_val": 0
    },
    {
        "id": "TC_ABS_004",
        "function": "absolute(x)",
        "type": "Negatif / Tip Hatası",
        "description": "String girdi için tip hatası",
        "inputs": "x = '-5'",
        "expected": "TypeError",
        "test_call": lambda: _expect_ex(lambda: math_module.absolute("-5"), TypeError),
        "expected_val": "TypeError"
    }
]


def _expect_ex(func, ex_type):
    try:
        func()
        return "Beklenen hata fırlatılmadı!"
    except ex_type as e:
        return ex_type.__name__
    except Exception as e:
        return f"Beklenmeyen hata: {type(e).__name__}"


def run_and_generate():
    results = []
    for tc in test_cases_data:
        try:
            actual = tc["test_call"]()
            if actual == tc["expected_val"]:
                status = "BAŞARILI (PASS)"
            else:
                status = "BAŞARISIZ (FAIL)"
        except Exception as e:
            actual = f"Hata: {str(e)}"
            status = "BAŞARISIZ (FAIL)"
            
        results.append({
            "Test ID": tc["id"],
            "Test Edilen Fonksiyon": tc["function"],
            "Test Türü": tc["type"],
            "Test Açıklaması": tc["description"],
            "Girdi (Inputs)": tc["inputs"],
            "Beklenen Sonuç": tc["expected"],
            "Gerçekleşen Sonuç": str(actual),
            "Durum": status
        })

    df = pd.DataFrame(results)

    # Excel Kaydetme ve Biçimlendirme
    excel_path = os.path.join(os.path.dirname(__file__), "test_matrix.xlsx")
    with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Birim Test Matrisi")

    # Stil Düzenlemeleri
    wb = openpyxl.load_workbook(excel_path)
    ws = wb["Birim Test Matrisi"]

    header_font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    pass_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    pass_font = Font(name="Segoe UI", size=10, color="006100", bold=True)
    border_thin = Border(left=Side(style='thin', color="D9D9D9"),
                         right=Side(style='thin', color="D9D9D9"),
                         top=Side(style='thin', color="D9D9D9"),
                         bottom=Side(style='thin', color="D9D9D9"))

    for col_idx, col in enumerate(ws.iter_cols(min_row=1, max_row=1), start=1):
        cell = col[0]
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            cell.border = border_thin
            cell.alignment = Alignment(vertical="center")
            if cell.column_letter == "H":  # Durum Kolonu
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if "BAŞARILI" in str(cell.value):
                    cell.fill = pass_fill
                    cell.font = pass_font

    # Kolon genişlikleri
    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = col[0].column_letter
        ws.column_dimensions[col_letter].width = max(max_len + 3, 12)

    wb.save(excel_path)
    print(f"[+] Excel Test Matrisi başarıyla oluşturuldu: {excel_path}")
    print(f"[+] Toplam Test Senaryosu Sayısı: {len(results)}")
    pass_count = sum(1 for r in results if "BAŞARILI" in r["Durum"])
    print(f"[+] Başarılı: {pass_count}/{len(results)} (%{pass_count/len(results)*100:.1f})")


if __name__ == "__main__":
    run_and_generate()

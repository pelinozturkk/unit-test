"""
Matematik Modülü Birim Test Paketi (Unit Tests)
Yazılım Geçerleme ve Test Dersi

Bu test dosyası, math_module.py modülü içerisindeki tüm fonksiyonları;
- Pozitif / Normal Durumlar
- Negatif / Geçersiz Girdiler ve Hata Durumları
- Sınır Değer Analizleri (Boundary Value Analysis - BVA)
kapsamında test eder.
"""

import math
import pytest
import sys
import os

# Modül import yolunu garantiye alalım
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

import math_module


# ==============================================================================
# 1. TOPLAMA (ADD) TESTLERİ
# ==============================================================================

class TestAdd:
    def test_add_positive_integers(self):
        """TC_ADD_001: İki pozitif tam sayının toplanması (Normal Durum)"""
        result = math_module.add(10, 25)
        assert result == 35

    def test_add_negative_integers(self):
        """TC_ADD_002: İki negatif tam sayının toplanması (Normal Durum)"""
        result = math_module.add(-15, -5)
        assert result == -20

    def test_add_zero_boundary(self):
        """TC_ADD_003: Sıfır ile toplama etkisiz eleman kontrolü (Sınır Değer)"""
        assert math_module.add(42, 0) == 42
        assert math_module.add(0, 0) == 0

    def test_add_floating_point(self):
        """TC_ADD_004: Ondalıklı sayıların toplanması ve hassasiyet kontrolü (Normal Durum)"""
        result = math_module.add(0.1, 0.2)
        assert result == pytest.approx(0.3)

    def test_add_invalid_type_string(self):
        """TC_ADD_005: Sayı yerine string girilmesi durumunda TypeError (Negatif Durum)"""
        with pytest.raises(TypeError, match="sayısal .* bir değer olmalıdır"):
            math_module.add("10", 5)

    def test_add_invalid_type_boolean(self):
        """TC_ADD_006: Sayı yerine boolean girilmesi durumunda TypeError (Negatif Durum)"""
        with pytest.raises(TypeError, match="sayısal .* bir değer olmalıdır"):
            math_module.add(True, 5)

    def test_add_large_numbers_boundary(self):
        """TC_ADD_007: Çok büyük sayılarla toplama işlemi (Sınır Değer)"""
        val = 10**14
        assert math_module.add(val, val) == 2 * 10**14


# ==============================================================================
# 2. ÇIKARMA (SUBTRACT) TESTLERİ
# ==============================================================================

class TestSubtract:
    def test_subtract_positive_numbers(self):
        """TC_SUB_001: Pozitif iki sayının farkı (Normal Durum)"""
        assert math_module.subtract(50, 20) == 30

    def test_subtract_negative_numbers(self):
        """TC_SUB_002: Negatif sayılarla çıkarma işlemi (Normal Durum)"""
        assert math_module.subtract(-10, 5) == -15
        assert math_module.subtract(-10, -20) == 10

    def test_subtract_same_numbers_boundary(self):
        """TC_SUB_003: Bir sayının kendisinden çıkarılması (Sınır Değer)"""
        assert math_module.subtract(999.5, 999.5) == 0.0

    def test_subtract_floating_point(self):
        """TC_SUB_004: Ondalıklı sayılarla çıkarma (Normal Durum)"""
        assert math_module.subtract(5.5, 2.2) == pytest.approx(3.3)

    def test_subtract_invalid_type_list(self):
        """TC_SUB_005: Liste tipi verildiğinde TypeError fırlatılması (Negatif Durum)"""
        with pytest.raises(TypeError):
            math_module.subtract([1, 2], 5)


# ==============================================================================
# 3. ÇARPMA (MULTIPLY) TESTLERİ
# ==============================================================================

class TestMultiply:
    def test_multiply_positive_numbers(self):
        """TC_MUL_001: Pozitif tam sayıların çarpımı (Normal Durum)"""
        assert math_module.multiply(6, 7) == 42

    def test_multiply_positive_and_negative(self):
        """TC_MUL_002: Pozitif ve negatif sayı çarpımı (Normal Durum)"""
        assert math_module.multiply(8, -4) == -32

    def test_multiply_by_zero_boundary(self):
        """TC_MUL_003: Sıfır ile çarpma yutan eleman kontrolü (Sınır Değer)"""
        assert math_module.multiply(999, 0) == 0
        assert math_module.multiply(0, -50) == 0

    def test_multiply_by_one_boundary(self):
        """TC_MUL_004: Bir ile çarpma etkisiz eleman kontrolü (Sınır Değer)"""
        assert math_module.multiply(15, 1) == 15

    def test_multiply_floating_point(self):
        """TC_MUL_005: Ondalıklı sayıların çarpımı (Normal Durum)"""
        assert math_module.multiply(2.5, 4.0) == 10.0

    def test_multiply_invalid_type_none(self):
        """TC_MUL_006: None tipi verildiğinde TypeError (Negatif Durum)"""
        with pytest.raises(TypeError):
            math_module.multiply(None, 4)


# ==============================================================================
# 4. BÖLME (DIVIDE) TESTLERİ
# ==============================================================================

class TestDivide:
    def test_divide_exact(self):
        """TC_DIV_001: Tam bölünen pozitif sayılar (Normal Durum)"""
        assert math_module.divide(20, 4) == 5.0

    def test_divide_float_result(self):
        """TC_DIV_002: Küsurlu bölme işlemi (Normal Durum)"""
        assert math_module.divide(7, 2) == 3.5

    def test_divide_negative_numbers(self):
        """TC_DIV_003: Negatif sayı bölmesi (Normal Durum)"""
        assert math_module.divide(-15, 3) == -5.0

    def test_divide_zero_numerator_boundary(self):
        """TC_DIV_004: Payın sıfır olması durumu (Sınır Değer)"""
        assert math_module.divide(0, 10) == 0.0

    def test_divide_by_zero_exception(self):
        """TC_DIV_005: Sıfıra bölme hatası kontrolü (Negatif / Hata Durumu)"""
        with pytest.raises(ZeroDivisionError, match="Bölen 0 olamaz"):
            math_module.divide(10, 0)

    def test_divide_invalid_type_string(self):
        """TC_DIV_006: String parametre verilmesi durumunda TypeError (Negatif Durum)"""
        with pytest.raises(TypeError):
            math_module.divide(10, "2")


# ==============================================================================
# 5. ÜS ALMA (POWER) TESTLERİ
# ==============================================================================

class TestPower:
    def test_power_positive(self):
        """TC_POW_001: Standart pozitif üs alma (Normal Durum)"""
        assert math_module.power(2, 8) == 256

    def test_power_zero_exponent_boundary(self):
        """TC_POW_002: Sıfırıncı kuvvet sınır testi (x^0 = 1) (Sınır Değer)"""
        assert math_module.power(5, 0) == 1
        assert math_module.power(-3, 0) == 1

    def test_power_negative_exponent(self):
        """TC_POW_003: Negatif kuvvet (Normal Durum)"""
        assert math_module.power(2, -2) == 0.25

    def test_power_fractional_exponent(self):
        """TC_POW_004: Kesirli üs (karekök) (Normal Durum)"""
        assert math_module.power(16, 0.5) == 4.0

    def test_power_zero_to_zero_exception(self):
        """TC_POW_005: 0^0 belirsizliği için ValueError (Sınır / Hata Durumu)"""
        with pytest.raises(ValueError, match="0\\^0 matematiksel olarak tanımsız"):
            math_module.power(0, 0)

    def test_power_negative_base_fractional_exponent_exception(self):
        """TC_POW_006: Negatif tabanın kesirli üssü hatası (Negatif / Hata Durumu)"""
        with pytest.raises(ValueError, match="Reel sayılar kümesinde"):
            math_module.power(-4, 0.5)

    def test_power_invalid_type(self):
        """TC_POW_007: Geçersiz parametre tipi girilmesi (Negatif Durum)"""
        with pytest.raises(TypeError):
            math_module.power("2", 3)


# ==============================================================================
# 6. KAREKÖK (SQUARE_ROOT) TESTLERİ
# ==============================================================================

class TestSquareRoot:
    def test_square_root_perfect_square(self):
        """TC_SQRT_001: Tam kare sayının karekökü (Normal Durum)"""
        assert math_module.square_root(49) == 7.0

    def test_square_root_float(self):
        """TC_SQRT_002: Ondalıklı sayının karekökü (Normal Durum)"""
        assert math_module.square_root(2.25) == 1.5

    def test_square_root_zero_boundary(self):
        """TC_SQRT_003: Sıfırın karekökü (Sınır Değer)"""
        assert math_module.square_root(0) == 0.0

    def test_square_root_negative_exception(self):
        """TC_SQRT_004: Negatif sayının karekökü için ValueError (Negatif / Hata Durumu)"""
        with pytest.raises(ValueError, match="Negatif bir sayının karekökü"):
            math_module.square_root(-9)

    def test_square_root_invalid_type(self):
        """TC_SQRT_005: Sayısal olmayan tip için TypeError (Negatif Durum)"""
        with pytest.raises(TypeError):
            math_module.square_root("16")


# ==============================================================================
# 7. FAKTÖRİYEL (FACTORIAL) TESTLERİ
# ==============================================================================

class TestFactorial:
    def test_factorial_standard(self):
        """TC_FACT_001: Pozitif tam sayının faktöriyeli (Normal Durum)"""
        assert math_module.factorial(5) == 120

    def test_factorial_zero_boundary(self):
        """TC_FACT_002: 0! sınır değeri kontrolü (Sınır Değer - Alt Sınır)"""
        assert math_module.factorial(0) == 1

    def test_factorial_one_boundary(self):
        """TC_FACT_003: 1! sınır değeri kontrolü (Sınır Değer)"""
        assert math_module.factorial(1) == 1

    def test_factorial_upper_boundary(self):
        """TC_FACT_004: n=1000 izin verilen üst sınır değeri (Sınır Değer - Üst Sınır)"""
        result = math_module.factorial(1000)
        assert isinstance(result, int)
        assert result > 0

    def test_factorial_upper_boundary_exceeded(self):
        """TC_FACT_005: n=1001 üst sınır aşımı hatası (Sınır Değer / Hata Durumu)"""
        with pytest.raises(ValueError, match="maksimum faktöriyel sınırı 1000'dir"):
            math_module.factorial(1001)

    def test_factorial_negative_exception(self):
        """TC_FACT_006: Negatif sayı için faktöriyel hatası (Negatif / Hata Durumu)"""
        with pytest.raises(ValueError, match="Negatif sayıların faktöriyeli tanımlı değildir"):
            math_module.factorial(-1)

    def test_factorial_float_type_exception(self):
        """TC_FACT_007: Ondalıklı float sayısı için TypeError (Negatif Durum)"""
        with pytest.raises(TypeError, match="yalnızca tam sayı .* kabul eder"):
            math_module.factorial(4.5)

    def test_factorial_bool_type_exception(self):
        """TC_FACT_008: Bool girdisi için TypeError (Negatif Durum)"""
        with pytest.raises(TypeError, match="yalnızca tam sayı .* kabul eder"):
            math_module.factorial(True)


# ==============================================================================
# 8. MODÜL ALMA (MODULUS) TESTLERİ
# ==============================================================================

class TestModulus:
    def test_modulus_standard(self):
        """TC_MOD_001: Standart mod alma işlemi (Normal Durum)"""
        assert math_module.modulus(17, 5) == 2

    def test_modulus_exact_division_boundary(self):
        """TC_MOD_002: Tam bölünen sayılarda mod sonucu 0 (Sınır Değer)"""
        assert math_module.modulus(20, 5) == 0

    def test_modulus_by_zero_exception(self):
        """TC_MOD_003: Sıfır ile mod alma hatası (Negatif / Hata Durumu)"""
        with pytest.raises(ZeroDivisionError, match="Sıfır ile mod alma işlemi yapılamaz"):
            math_module.modulus(10, 0)

    def test_modulus_invalid_type(self):
        """TC_MOD_004: Geçersiz tip girilmesi durumunda TypeError (Negatif Durum)"""
        with pytest.raises(TypeError):
            math_module.modulus("10", 2)


# ==============================================================================
# 9. YÜZDE HESAPLAMA (PERCENTAGE) TESTLERİ
# ==============================================================================

class TestPercentage:
    def test_percentage_standard(self):
        """TC_PERC_001: Standart yüzde hesaplama (Normal Durum)"""
        assert math_module.percentage(25, 100) == 25.0

    def test_percentage_greater_than_whole(self):
        """TC_PERC_002: Parçanın bütünden büyük olması (>%100) (Normal Durum)"""
        assert math_module.percentage(150, 100) == 150.0

    def test_percentage_zero_part_boundary(self):
        """TC_PERC_003: Parçanın sıfır olması durumu (Sınır Değer)"""
        assert math_module.percentage(0, 50) == 0.0

    def test_percentage_zero_whole_exception(self):
        """TC_PERC_004: Bütünün sıfır olması hatası (Negatif / Hata Durumu)"""
        with pytest.raises(ZeroDivisionError, match="bütün \\(payda\\) 0 olamaz"):
            math_module.percentage(50, 0)

    def test_percentage_invalid_type(self):
        """TC_PERC_005: Geçersiz parametre tipi için TypeError (Negatif Durum)"""
        with pytest.raises(TypeError):
            math_module.percentage(50, "100")


# ==============================================================================
# 10. LOGARİTMA (LOGARITHM) TESTLERİ
# ==============================================================================

class TestLogarithm:
    def test_logarithm_base_10_default(self):
        """TC_LOG_001: Varsayılan 10 tabanında logaritma (Normal Durum)"""
        assert math_module.logarithm(100) == pytest.approx(2.0)

    def test_logarithm_custom_base(self):
        """TC_LOG_002: Özel tabanda (2 tabanında) logaritma (Normal Durum)"""
        assert math_module.logarithm(32, 2) == pytest.approx(5.0)

    def test_logarithm_x_equals_one_boundary(self):
        """TC_LOG_003: log_b(1) = 0 sınır testi (Sınır Değer)"""
        assert math_module.logarithm(1, 10) == 0.0

    def test_logarithm_x_zero_exception(self):
        """TC_LOG_004: x=0 için logaritma tanımsızlık hatası (Sınır / Hata Durumu)"""
        with pytest.raises(ValueError, match="x sayısı kesinlikle 0'dan büyük olmalıdır"):
            math_module.logarithm(0)

    def test_logarithm_x_negative_exception(self):
        """TC_LOG_005: x negatif için logaritma hatası (Negatif / Hata Durumu)"""
        with pytest.raises(ValueError, match="x sayısı kesinlikle 0'dan büyük olmalıdır"):
            math_module.logarithm(-5)

    def test_logarithm_base_one_exception(self):
        """TC_LOG_006: Tabanın 1 olması hatası (Sınır / Hata Durumu)"""
        with pytest.raises(ValueError, match="Logaritma tabanı 1 olamaz"):
            math_module.logarithm(10, 1)

    def test_logarithm_base_non_positive_exception(self):
        """TC_LOG_007: Tabanın sıfır veya negatif olması hatası (Negatif / Hata Durumu)"""
        with pytest.raises(ValueError, match="Logaritma tabanı kesinlikle 0'dan büyük olmalıdır"):
            math_module.logarithm(10, 0)
        with pytest.raises(ValueError, match="Logaritma tabanı kesinlikle 0'dan büyük olmalıdır"):
            math_module.logarithm(10, -2)

    def test_logarithm_invalid_type(self):
        """TC_LOG_008: Sayısal olmayan tip için TypeError (Negatif Durum)"""
        with pytest.raises(TypeError):
            math_module.logarithm("10", 2)


# ==============================================================================
# 11. MUTLAK DEĞER (ABSOLUTE) TESTLERİ
# ==============================================================================

class TestAbsolute:
    def test_absolute_positive_number(self):
        """TC_ABS_001: Pozitif sayının mutlak değeri (Normal Durum)"""
        assert math_module.absolute(15) == 15

    def test_absolute_negative_number(self):
        """TC_ABS_002: Negatif sayının mutlak değeri (Normal Durum)"""
        assert math_module.absolute(-24.5) == 24.5

    def test_absolute_zero_boundary(self):
        """TC_ABS_003: Sıfırın mutlak değeri (Sınır Değer)"""
        assert math_module.absolute(0) == 0

    def test_absolute_invalid_type(self):
        """TC_ABS_004: Sayısal olmayan tip için TypeError (Negatif Durum)"""
        with pytest.raises(TypeError):
            math_module.absolute("-5")

"""
Matematik Modülü (Math Module)
Yazılım Geçerleme ve Test Dersi - Birim Test Uygulaması

Bu modül, temel ve ileri matematiksel işlemleri gerçekleştirmek üzere
tasarlanmış olup, girdi tipi ve sınır doğrulama mekanizmaları içerir.
"""

import math
from typing import Union

Number = Union[int, float]


def _validate_number(val: Number, param_name: str = "Değer") -> None:
    """
    Parametrenin geçerli bir int veya float olup olmadığını kontrol eder.
    Python'da bool, int sınıfından türediği için isinstance(True, int) True döner;
    bu nedenle bool tipleri açıkça engellenir.
    """
    if isinstance(val, bool) or not isinstance(val, (int, float)):
        raise TypeError(f"'{param_name}' sayısal (int veya float) bir değer olmalıdır. Alınan tip: {type(val).__name__}")


def add(a: Number, b: Number) -> Number:
    """
    İki sayıyı toplar.
    
    Args:
        a (int | float): Birinci toplanan
        b (int | float): İkinci toplanan
        
    Returns:
        int | float: İki sayının toplamı
        
    Raises:
        TypeError: Parametrelerden biri sayısal değilse
    """
    _validate_number(a, "a")
    _validate_number(b, "b")
    return a + b


def subtract(a: Number, b: Number) -> Number:
    """
    İki sayının farkını hesaplar (a - b).
    
    Args:
        a (int | float): Eksilen
        b (int | float): Çıkan
        
    Returns:
        int | float: Fark
        
    Raises:
        TypeError: Parametrelerden biri sayısal değilse
    """
    _validate_number(a, "a")
    _validate_number(b, "b")
    return a - b


def multiply(a: Number, b: Number) -> Number:
    """
    İki sayıyı çarpar.
    
    Args:
        a (int | float): Birinci çarpan
        b (int | float): İkinci çarpan
        
    Returns:
        int | float: Çarpım sonucu
        
    Raises:
        TypeError: Parametrelerden biri sayısal değilse
    """
    _validate_number(a, "a")
    _validate_number(b, "b")
    return a * b


def divide(a: Number, b: Number) -> float:
    """
    İki sayıyı böler (a / b).
    
    Args:
        a (int | float): Bölünen
        b (int | float): Bölen (sıfır olamaz)
        
    Returns:
        float: Bölüm sonucu
        
    Raises:
        TypeError: Parametrelerden biri sayısal değilse
        ZeroDivisionError: Bölen sıfır ise
    """
    _validate_number(a, "a")
    _validate_number(b, "b")
    if b == 0:
        raise ZeroDivisionError("Sıfıra bölme hatası: Bölen 0 olamaz.")
    return a / b


def power(base: Number, exponent: Number) -> Number:
    """
    Tabanın üssünü hesaplar (base ^ exponent).
    
    Args:
        base (int | float): Taban değeri
        exponent (int | float): Üs değeri
        
    Returns:
        int | float: Üs alma sonucu
        
    Raises:
        TypeError: Parametrelerden biri sayısal değilse
        ValueError: 0^0 belirsizliği veya negatif tabanın kesirli üssü (reel sayılar kümesinde)
    """
    _validate_number(base, "base")
    _validate_number(exponent, "exponent")
    
    if base == 0 and exponent == 0:
        raise ValueError("0^0 matematiksel olarak tanımsız/belirsiz bir ifadedir.")
    
    if base < 0 and isinstance(exponent, float) and not exponent.is_integer():
        raise ValueError("Reel sayılar kümesinde negatif tabanın kesirli üssü hesaplanamaz.")
        
    return base ** exponent


def square_root(x: Number) -> float:
    """
    Bir sayının karekökünü hesaplar.
    
    Args:
        x (int | float): Karekökü alınacak sayı (>= 0 olmalıdır)
        
    Returns:
        float: Sayının karekökü
        
    Raises:
        TypeError: x sayısal değilse
        ValueError: x negatif ise
    """
    _validate_number(x, "x")
    if x < 0:
        raise ValueError("Negatif bir sayının karekökü reel sayılar kümesinde hesaplanamaz.")
    return math.sqrt(x)


def factorial(n: int) -> int:
    """
    Bir tam sayının faktöriyelini hesaplar (n!).
    
    Args:
        n (int): Faktöriyeli alınacak pozitif tam sayı veya sıfır
        
    Returns:
        int: n! sonucu
        
    Raises:
        TypeError: n tam sayı değilse veya bool ise
        ValueError: n negatif ise veya belirlenen üst sınırı (1000) aşıyorsa
    """
    if isinstance(n, bool) or not isinstance(n, int):
        raise TypeError("Faktöriyel fonksiyonu yalnızca tam sayı (int) kabul eder.")
    if n < 0:
        raise ValueError("Negatif sayıların faktöriyeli tanımlı değildir.")
    if n > 1000:
        raise ValueError("Hesaplanabilecek maksimum faktöriyel sınırı 1000'dir.")
    return math.factorial(n)


def modulus(a: Number, b: Number) -> Number:
    """
    İki sayının modüler bölümünden kalanı hesaplar (a % b).
    
    Args:
        a (int | float): Bölünen sayı
        b (int | float): Mod böleni (sıfır olamaz)
        
    Returns:
        int | float: Mod alma sonucu
        
    Raises:
        TypeError: Parametrelerden biri sayısal değilse
        ZeroDivisionError: b sıfır ise
    """
    _validate_number(a, "a")
    _validate_number(b, "b")
    if b == 0:
        raise ZeroDivisionError("Sıfır ile mod alma işlemi yapılamaz.")
    return a % b


def percentage(part: Number, whole: Number) -> float:
    """
    Bir parçanın bütüne oranını yüzde (%) cinsinden hesaplar.
    
    Args:
        part (int | float): Parça miktarı
        whole (int | float): Bütün miktarı (sıfır olamaz)
        
    Returns:
        float: Yüzdelik oran ((part / whole) * 100)
        
    Raises:
        TypeError: Parametrelerden biri sayısal değilse
        ZeroDivisionError: whole sıfır ise
    """
    _validate_number(part, "part")
    _validate_number(whole, "whole")
    if whole == 0:
        raise ZeroDivisionError("Yüzde hesaplamasında bütün (payda) 0 olamaz.")
    return (part / whole) * 100.0


def logarithm(x: Number, base: Number = 10.0) -> float:
    """
    Verilen tabanda logaritma hesaplar (log_base(x)).
    
    Args:
        x (int | float): Logaritması alınacak pozitif sayı (x > 0)
        base (int | float, optional): Logaritma tabanı (base > 0 ve base != 1). Varsayılan 10.0'dır.
        
    Returns:
        float: Logaritma sonucu
        
    Raises:
        TypeError: Parametrelerden biri sayısal değilse
        ValueError: x <= 0 veya base <= 0 veya base == 1 ise
    """
    _validate_number(x, "x")
    _validate_number(base, "base")
    if x <= 0:
        raise ValueError("Logaritma tanım kümesi gereği x sayısı kesinlikle 0'dan büyük olmalıdır.")
    if base <= 0:
        raise ValueError("Logaritma tabanı kesinlikle 0'dan büyük olmalıdır.")
    if base == 1:
        raise ValueError("Logaritma tabanı 1 olamaz.")
    return math.log(x, base)


def absolute(x: Number) -> Number:
    """
    Bir sayının mutlak değerini hesaplar (|x|).
    
    Args:
        x (int | float): Sayı
        
    Returns:
        int | float: Mutlak değer
        
    Raises:
        TypeError: x sayısal değilse
    """
    _validate_number(x, "x")
    return abs(x)

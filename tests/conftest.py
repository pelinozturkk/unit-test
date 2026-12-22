"""
Test Türü Etiketleri (pytest markers)

Ana test paketindeki her teste, docstring'inin sonundaki tür bilgisine göre
otomatik olarak bir pytest etiketi (marker) eklenir:

    (Normal Durum)            → pozitif
    (Sınır Değer ...)         → sinir
    (Sınır / Hata Durumu)     → sinir
    (Negatif ...)             → negatif

Böylece test dosyası değiştirilmeden testler türe göre çalıştırılabilir:

    python -m pytest tests/test_math_module.py -m pozitif -v   # 25 test
    python -m pytest tests/test_math_module.py -m sinir -v     # 19 test
    python -m pytest tests/test_math_module.py -m negatif -v   # 21 test
"""

import re

import pytest

ETIKETLER = {
    "pozitif": "Pozitif / normal durum testleri",
    "sinir": "Sınır değer testleri",
    "negatif": "Negatif / geçersiz girdi ve hata durumu testleri",
}

_TUR_DESENI = re.compile(r"\(([^()]*)\)\s*$")


def tur_bul(docstring):
    """Docstring'in ilk satırındaki parantezden test türünü döndürür (bulunamazsa None)."""
    if not docstring:
        return None
    eslesme = _TUR_DESENI.search(docstring.strip().splitlines()[0])
    if not eslesme:
        return None
    ilk_kelime = eslesme.group(1).split()[0]
    return {"Normal": "pozitif", "Sınır": "sinir", "Negatif": "negatif"}.get(ilk_kelime)


def pytest_configure(config):
    for ad, aciklama in ETIKETLER.items():
        config.addinivalue_line("markers", f"{ad}: {aciklama}")


def pytest_collection_modifyitems(config, items):
    for item in items:
        tur = tur_bul(getattr(item.function, "__doc__", None))
        if tur:
            item.add_marker(getattr(pytest.mark, tur))

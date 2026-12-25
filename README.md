# Yazılım Geçerleme ve Test - Birim Test ve Kod Kapsama Projesi

Bu proje, **Yazılım Geçerleme ve Doğrulama** dersi birim test yönergesi gereksinimlerine göre hazırlanmıştır.

---

## 📁 Proje Dosya Yapısı

```text
yazılım_geçerleme/
│
├── math_module.py                  # 11 Fonksiyonlu Ana Matematik Modülü (Tip ve Hata Denetimli)
│
├── tests/
│   ├── __init__.py                 # Test paketi tanımı
│   ├── conftest.py                 # Test türü etiketleri (pozitif, negatif, sinir)
│   ├── test_math_module.py         # 65 Test Senaryosu (Pozitif, Negatif, Sınır Değer - BVA)
│   └── test_demo_failure.py        # Madde 10: Canlı Sunum İçin Başarılı + Başarısız Test Demosu
│
├── test_matrix.xlsx                # 65 Testin Ayrıntılı Excel Matrisi (ID, Girdi, Beklenen, Gerçekleşen, PASS)
├── report_assets/                  # Rapor için üretilen grafik ve diyagramlar
│
├── demo_sunum.py                   # Menülü, adım adım canlı sunum demosu
├── run_presentation_demo.py        # Sunum Sırasında Tek Tıkla Canlı Demo Gösteren Python Scripti
├── run_all.bat                     # Windows İçin Tek Tıkla Tüm Süreci Çalıştıran Toplu İş Dosyası
├── generate_test_matrix.py         # Test Matrisini ve Excel Tablosunu Üreten Kod
├── generate_report_visuals.py      # Rapor grafiklerini üreten kod
├── build_presentation_slides.py    # PowerPoint Slaytlarını Oluşturan Kod
├── build_word_report.py            # Word Raporunu Oluşturan Kod
├── fill_report_template.py         # Rapor şablonunu dolduran kod
│
├── requirements.txt                # Gerekli Python kütüphaneleri
└── .github/workflows/tests.yml     # Her push'ta testleri ve %100 kapsamayı otomatik doğrulayan GitHub Actions
```

> `htmlcov/` klasörü depoda tutulmaz; aşağıdaki `coverage html` komutuyla yerelde üretilir.

---

## 🚀 Hızlı Başlangıç ve Çalıştırma Komutları

### 0. Kurulum:
```powershell
git clone <depo-adresi>
cd <depo-klasörü>
pip install -r requirements.txt
```

### 1. Tüm Testleri Çalıştırma ve Doğrulama:
```powershell
pytest tests/test_math_module.py -v
```
*(65 testin tamamı ~0.1 saniyede %100 başarıyla sonuçlanır).*

### 2. Kod Kapsama (Coverage) Raporu Alma:
```powershell
coverage run -m pytest tests/test_math_module.py
coverage report -m
coverage html
```
*(math_module.py için %100 kapsama oranı elde edilir).*

HTML raporunu web tarayıcısında açmak için:
```powershell
start htmlcov/index.html
```

### 3. Sunum Demosunu Çalıştırma (Madde 10):
```powershell
python run_presentation_demo.py
```
Veya doğrudan başarısız test mekanizmasını görmek için:
```powershell
pytest tests/test_demo_failure.py
```

### 4. Tek Tıkla Windows Çalıştırması:
Klasördeki `run_all.bat` dosyasına çift tıklayarak tüm testleri, matris üretimini ve demoları otomatik koşturabilirsiniz.

---

## 📋 Yönerge Maddeleri ve Proje Karşılıkları

| Madde No | Yönerge Gereksinimi | Projedeki Karşılığı |
|:---:|:---|:---|
| **1** | Python matematik modülü tasarlanması | `math_module.py` (11 zengin fonksiyon) |
| **2** | Beklenen davranış, girdi, çıktı ve olası hataların belirlenmesi | Fonksiyon docstring'leri + Proje Raporu Tablosu |
| **3** | Normal / Pozitif durum testleri | `tests/test_math_module.py` (Pozitif testler) |
| **4** | Negatif, geçersiz ve hata durum testleri | `tests/test_math_module.py` (TypeError, ValueError, ZeroDivisionError testleri) |
| **5** | Sınır Değer Analizi (BVA) testleri | 0, 1, 1000, 1001, tanımsızlık sınır testleri |
| **6** | Test ID, fonksiyon, girdi, beklenen, gerçekleşen, durum dokümantasyonu | `test_matrix.xlsx` |
| **7** | Pytest ile otomasyon ve assertion doğrulamaları | `pytest` ve `tests/test_math_module.py` |
| **8** | Coverage.py ile kod kapsama raporu | `htmlcov/` ve %100 kapsama raporu |
| **9** | Proje raporu | `build_word_report.py`, `fill_report_template.py`, `report_assets/` |
| **10** | Sunumda canlı gösterim (en az 1 başarılı ve 1 başarısız test) | `tests/test_demo_failure.py`, `demo_sunum.py`, `run_presentation_demo.py` |

## 👥 Proje Ekibi
Zeynep Buse Gürbüz [@zeynepbusegurbuz9(https://github.com/zeynepbusegurbuz9)]

> **Not:** `tests/test_demo_failure.py` içindeki bir test, hata raporlamayı göstermek için **kasıtlı olarak** başarısızdır. Bu yüzden GitHub Actions yalnızca `tests/test_math_module.py` dosyasını çalıştırır.

"""
Proje Rapor Şablonu.docx dosyasını görseller, tablolar ve grafiklerle
eksiksiz dolduran idempotent script.
"""

import os
import sys
from collections import Counter, defaultdict
import docx
from docx.shared import Pt, Cm, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

sys.path.insert(0, os.path.abspath(os.path.dirname(__file__)))
from generate_test_matrix import test_cases_data

BASE_DIR = os.path.dirname(__file__)
TEMPLATE = os.path.join(BASE_DIR, "Proje Rapor Şablonu.docx")
OUTPUT = TEMPLATE
ASSETS_DIR = os.path.join(BASE_DIR, "report_assets")


def set_run_font(run, font_name="Times New Roman", size_pt=11, bold=False, italic=False, color=None):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    if color is not None:
        run.font.color.rgb = color
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:eastAsia"), font_name)
    rFonts.set(qn("w:cs"), font_name)


def clear_document_body(doc):
    """sectPr hariç tüm gövde elemanlarını temizler (tekrar çalıştırmada çoğalmayı önler)."""
    body = doc._body._body
    for child in list(body):
        if child.tag != qn("w:sectPr"):
            body.remove(child)


def add_heading_para(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    set_run_font(r, size_pt=11, bold=True)
    return p


def add_body_para(doc, text, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=6, left_indent_cm=0):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    if left_indent_cm > 0:
        p.paragraph_format.left_indent = Cm(left_indent_cm)
    r = p.add_run(text)
    set_run_font(r, size_pt=11, bold=False)
    return p


def add_bullet_para(doc, lead_bold, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.left_indent = Cm(0.6)
    p.paragraph_format.first_line_indent = Cm(-0.3)
    r1 = p.add_run("• " + lead_bold)
    set_run_font(r1, size_pt=11, bold=True)
    r2 = p.add_run(text)
    set_run_font(r2, size_pt=11, bold=False)
    return p


def add_figure(doc, img_filename, caption_text, width_cm=15.5):
    img_path = os.path.join(ASSETS_DIR, img_filename)
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(3)
    p_img.paragraph_format.keep_with_next = True
    r_img = p_img.add_run()
    r_img.add_picture(img_path, width=Cm(width_cm))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(8)
    r_cap = p_cap.add_run(caption_text)
    set_run_font(r_cap, size_pt=10, italic=True)


def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    tcPr.append(shd)


def set_table_borders(table, border_color="BFBFBF"):
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), border_color)
        borders.append(el)
    tblPr.append(borders)


def add_styled_table(doc, caption_text, headers, rows, col_widths_cm=None, center_cols=None):
    center_cols = set(center_cols or [])

    # Tablo başlığı (numaralandırılmış, üstte)
    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(3)
    p_cap.paragraph_format.keep_with_next = True
    r_cap = p_cap.add_run(caption_text)
    set_run_font(r_cap, size_pt=10.5, bold=True)

    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table)

    # Başlık satırı
    hdr_cells = table.rows[0].cells
    for idx, h in enumerate(headers):
        cell = hdr_cells[idx]
        if col_widths_cm:
            cell.width = Cm(col_widths_cm[idx])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, "1F4E78")
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if idx in center_cols else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(h)
        set_run_font(r, size_pt=9.5, bold=True, color=RGBColor(255, 255, 255))

    # Veri satırları
    for r_idx, row_vals in enumerate(rows):
        row_cells = table.rows[r_idx + 1].cells
        is_total_row = str(row_vals[0]).startswith("TOPLAM")
        bg_hex = "D9E2F3" if is_total_row else ("F4F7FA" if r_idx % 2 == 1 else "FFFFFF")
        for c_idx, val in enumerate(row_vals):
            cell = row_cells[c_idx]
            if col_widths_cm:
                cell.width = Cm(col_widths_cm[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_shading(cell, bg_hex)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if c_idx in center_cols else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            r = p.add_run(str(val))
            set_run_font(r, size_pt=9.5, bold=(is_total_row or c_idx == 0 and len(rows) > 5))

    # Tablo sonrası boşluk
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)
    return table


def build_report():
    doc = docx.Document(TEMPLATE)
    clear_document_body(doc)

    # ── Kapak / Başlık Bilgileri ──
    p_meta = doc.add_paragraph()
    p_meta.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_meta.paragraph_format.space_before = Pt(0)
    p_meta.paragraph_format.space_after = Pt(10)
    p_meta.paragraph_format.line_spacing = 1.25

    meta_items = [
        ("Proje Başlığı: ", "Python Matematik Modülü – Birim Test (Unit Test) ve Kod Kapsama (Code Coverage) Uygulaması\n"),
        ("Gruptaki Öğrencilerin Adı – Soyadı: ", "Pelin Öztürk\n"),
        ("Gruptaki Öğrencilerin Numarası: ", "[Numara giriniz]"),
    ]
    for lbl, val in meta_items:
        rl = p_meta.add_run(lbl)
        set_run_font(rl, size_pt=11, bold=True)
        rv = p_meta.add_run(val)
        set_run_font(rv, size_pt=11, bold=False)

    # ── 1. GİRİŞ ──
    add_heading_para(doc, "1. Giriş")
    add_body_para(
        doc,
        "Bu projenin amacı, Yazılım Geçerleme ve Doğrulama dersinin birim test yönergesi doğrultusunda, "
        "endüstri standardı yazılım test prensiplerini uygulamalı olarak deneyimlemektir. Yazılım kalitesinin "
        "sağlanması; geliştirme sürecinin her aşamasında doğrulama (verification), geçerleme (validation) ve "
        "test (testing) tekniklerinin birlikte uygulanmasını gerektirmektedir [1]. Bu projede söz konusu "
        "yaklaşımlardan birim test (unit testing) düzeyindeki doğrulama ve test teknikleri ele alınmıştır."
    )
    add_body_para(
        doc,
        "Proje kapsamında, birden fazla fonksiyon içeren bir Python matematik modülü (math_module.py) "
        "tasarlanmış; bu modül üzerinde sistematik birim testleri geliştirilmiş, pytest çatısı ile "
        "otomatikleştirilmiş ve coverage.py aracı ile kod kapsama analizi gerçekleştirilmiştir."
    )
    add_body_para(
        doc,
        "Çözülmek istenen temel problem, yazılım bileşenlerinin güvenilirliğinin bireysel fonksiyon düzeyinde "
        "nasıl doğrulanabileceğidir. Literatürde birim testin yazılım kalitesini artırdığı ve hata maliyetini "
        "düşürdüğü pek çok çalışma ile ortaya konmuştur [2], [3]. Bununla birlikte, testlerin yalnızca "
        "normal (pozitif) girdilerle yazılması yeterli olmayıp, hatalı girdilerin ve sınır değerlerin de "
        "sistematik biçimde kapsanması gerekmektedir [4], [5]. Bu proje, söz konusu prensipleri somut bir "
        "uygulama üzerinden gerçekleştirmektedir."
    )
    add_body_para(
        doc,
        "Projede 11 adet matematik fonksiyonu (toplama, çıkarma, çarpma, bölme, üs alma, karekök, faktöriyel, "
        "mod alma, yüzde hesaplama, logaritma ve mutlak değer) ele alınmıştır. Her bir fonksiyon için kabul "
        "edilen girdi tipleri, üretilen çıktılar ve olası hata fırlatma durumları (TypeError, ValueError, "
        "ZeroDivisionError) net bir şekilde tanımlanmıştır. Toplam 65 test senaryosu ile %100 kod kapsama "
        "oranına ulaşılması hedeflenmiş ve bu hedefe başarıyla erişilmiştir."
    )

    # ── 2. YÖNTEM ──
    add_heading_para(doc, "2. Yöntem")
    add_body_para(
        doc,
        "Adrion vd. [1] tarafından belirtildiği üzere, yazılım doğrulama ve geçerleme (VV&T) teknikleri "
        "yazılım yaşam döngüsünün her aşamasında uygulanmalıdır. Bu projede, geliştirme (construction) "
        "aşamasına karşılık gelen birim test düzeyinde doğrulama gerçekleştirilmiştir. Kullanılan araç ve "
        "teknolojiler aşağıda özetlenmiştir:"
    )
    add_bullet_para(doc, "Programlama Dili: ", "Python 3.12.0")
    add_bullet_para(
        doc, "Test Çatısı (pytest v9.1.1): ",
        "Otomatik test keşfi, sınıf tabanlı test organizasyonu, pytest.raises ile istisna doğrulama ve "
        "pytest.approx ile ondalıklı hassasiyet kontrolü için kullanılmıştır."
    )
    add_bullet_para(
        doc, "Kapsama Aracı (coverage.py v7.16.2): ",
        "Çalıştırılan testlerin kaynak koddaki ifade (statement) ve dal (branch) kapsama düzeylerini "
        "ölçmek ve htmlcov/ dizininde interaktif HTML raporu üretmek amacıyla kullanılmıştır."
    )
    add_bullet_para(
        doc, "Dokümantasyon ve Raporlama Araçları: ",
        "Test matrisi için pandas/openpyxl (test_matrix.xlsx), görselleştirme için matplotlib/Pillow "
        "ve raporlama için python-docx kullanılmıştır."
    )
    add_body_para(
        doc,
        "Test senaryolarının tasarımında aşağıdaki kara kutu (black-box) test teknikleri uygulanmıştır:"
    )
    add_bullet_para(
        doc, "Eşdeğerlik Bölümleme (Equivalence Partitioning – EP): ",
        "Girdi uzayı; pozitif tam sayılar, negatif tam sayılar, ondalıklı sayılar ve geçersiz tipler "
        "(str, list, None, bool) olmak üzere denklik sınıflarına ayrılmış ve her sınıftan temsilci değerler "
        "seçilmiştir [4]."
    )
    add_bullet_para(
        doc, "Sınır Değer Analizi (Boundary Value Analysis – BVA): ",
        "Hataların yoğunlaştığı sınır noktaları (0, 1, faktöriyel alt/üst sınırları n=0, 1, 1000, 1001 ve "
        "tanımsızlık sınırları 0^0, log(0), log tabanı=1) hedeflenmiştir [4]."
    )
    add_bullet_para(
        doc, "Negatif Test ve Hata Tahmini: ",
        "Yanlış tip girişleri, sıfıra bölme ve matematiksel tanımsızlık durumları pytest.raises blokları ile "
        "test edilmiştir. Daka ve Fraser [2] da birim test otomasyonunun pratikteki önemini vurgulamıştır."
    )

    # ── 3. UYGULAMA / GELİŞTİRİM AŞAMALARI ──
    add_heading_para(doc, "3. Uygulama / Geliştirim Aşamaları")
    add_body_para(
        doc,
        "Proje geliştirme süreci Şekil 1'de gösterilen beş aşamalı akış izlenerek tamamlanmıştır."
    )
    add_figure(
        doc,
        "fig1_akis_diyagrami.png",
        "Şekil 1. Yazılım geçerleme ve birim test geliştirme süreç akış diyagramı.",
        width_cm=15.8
    )

    add_bullet_para(
        doc, "Adım 1 – Modül Tasarımı (math_module.py): ",
        "11 adet matematik fonksiyonu ve merkezi girdi doğrulama yardımcısı (_validate_number) tasarlanmıştır. "
        "Python'da bool tipinin int sınıfından türemesi (isinstance(True, int) == True) nedeniyle, tip "
        "kontrolünde isinstance(val, bool) açıkça engellenmiştir [6]. Modül fonksiyonlarının girdi, çıktı "
        "ve hata tanımları Tablo 1'de verilmiştir."
    )

    fn_headers = ["No", "Fonksiyon", "Açıklama", "Kabul Edilen Girdiler", "Olası Hata Durumları"]
    fn_rows = [
        ("1", "add(a, b)", "İki sayıyı toplar", "int, float", "TypeError"),
        ("2", "subtract(a, b)", "Fark hesaplar (a - b)", "int, float", "TypeError"),
        ("3", "multiply(a, b)", "İki sayıyı çarpar", "int, float", "TypeError"),
        ("4", "divide(a, b)", "Bölme işlemi (a / b)", "int, float (b != 0)", "TypeError, ZeroDivisionError"),
        ("5", "power(base, exp)", "Üs alma (base ^ exp)", "int, float", "TypeError, ValueError"),
        ("6", "square_root(x)", "Karekök hesaplar", "int, float (x >= 0)", "TypeError, ValueError"),
        ("7", "factorial(n)", "Faktöriyel (n!)", "int (0 <= n <= 1000)", "TypeError, ValueError"),
        ("8", "modulus(a, b)", "Modüler kalan (a % b)", "int, float (b != 0)", "TypeError, ZeroDivisionError"),
        ("9", "percentage(p, w)", "Yüzde ((p / w) * 100)", "int, float (w != 0)", "TypeError, ZeroDivisionError"),
        ("10", "logarithm(x, b)", "Logaritma (log_b(x))", "int, float (x>0, b>0, b!=1)", "TypeError, ValueError"),
        ("11", "absolute(x)", "Mutlak değer (|x|)", "int, float", "TypeError"),
    ]
    add_styled_table(
        doc,
        "Tablo 1. math_module.py modülü fonksiyon özellikleri ve hata durumları",
        fn_headers,
        fn_rows,
        col_widths_cm=[0.9, 3.1, 3.7, 4.1, 4.2],
        center_cols={0}
    )

    add_bullet_para(
        doc, "Adım 2 – Test Senaryolarının Oluşturulması (tests/test_math_module.py): ",
        "EP ve BVA teknikleriyle toplam 65 birim test senaryosu tasarlanmış ve 11 test sınıfı "
        "(TestAdd, TestSubtract, ..., TestAbsolute) altında yapılandırılmıştır."
    )
    add_bullet_para(
        doc, "Adım 3 – Test Otomasyonu ve Demo Hazırlığı: ",
        "Tüm testler pytest ile otomatik koşturulmuştur. Yönergenin 10. maddesi kapsamında sunumda canlı "
        "gösterilmek üzere tests/test_demo_failure.py dosyasında 1 başarılı (multiply(10, 5) == 50) ve "
        "1 kasıtlı başarısız (add(10, 20) == 999) test senaryosu hazırlanmıştır (Şekil 2)."
    )
    add_figure(
        doc,
        "fig2_pytest_cikti.png",
        "Şekil 2. pytest birim test koşumu (65/65 PASSED) ve sunum demo dosyası (test_demo_failure.py) terminal çıktısı.",
        width_cm=15.8
    )
    add_bullet_para(
        doc, "Adım 4 – Kod Kapsama ve Matris Dokümantasyonu: ",
        "coverage run --branch -m pytest komutuyla ifade ve dal kapsamaları ölçülmüş, htmlcov/ raporu "
        "üretilmiş ve 65 testin ayrıntılı matrisi test_matrix.xlsx dosyasına aktarılmıştır."
    )

    # ── 4. SONUÇLAR ──
    add_heading_para(doc, "4. Sonuçlar")
    add_body_para(
        doc,
        "Gerçekleştirilen test koşumları ve kod kapsama ölçümlerinden elde edilen bulgular Tablo 2 ve "
        "Tablo 3'te sunulmuştur."
    )

    summary_headers = ["Ölçüm Kategorisi", "Metrik", "Elde Edilen Değer", "Durum"]
    summary_rows = [
        ("Test Koşumu (test_math_module.py)", "Toplam Test Senaryosu", "65 adet", "Tamamlandı"),
        ("Test Koşumu (test_math_module.py)", "Başarılı / Başarısız Test", "65 PASSED / 0 FAILED", "%100 Başarı"),
        ("Test Koşumu (test_math_module.py)", "Toplam Çalışma Süresi", "0.06 saniye", "Başarılı"),
        ("Kod Kapsama (math_module.py)", "İfade Kapsama (Statement)", "70 / 70 ifade (0 Miss)", "%100 Kapsama"),
        ("Kod Kapsama (math_module.py)", "Dal Kapsama (Branch)", "26 / 26 dal (0 BrPart)", "%100 Kapsama"),
        ("Kod Kapsama (test_math_module.py)", "Test Dosyası İfade Kapsama", "184 / 184 ifade (0 Miss)", "%100 Kapsama"),
        ("Demo Testi (test_demo_failure.py)", "Başarılı / Başarısız Gösterim", "1 PASSED, 1 FAILED (AssertionError)", "Doğrulandı"),
    ]
    add_styled_table(
        doc,
        "Tablo 2. Test koşum ve kod kapsama genel ölçüm sonuçları",
        summary_headers,
        summary_rows,
        col_widths_cm=[5.2, 4.3, 4.3, 2.2],
        center_cols={3}
    )

    # Dinamik fonksiyon bazlı tablo
    by_fn = defaultdict(Counter)
    fn_order = []
    for tc in test_cases_data:
        fn = tc["function"]
        if fn not in fn_order:
            fn_order.append(fn)
        t = tc["type"]
        if "Sınır" in t:
            cat = "BVA"
        elif "Negatif" in t:
            cat = "NEG"
        else:
            cat = "POS"
        by_fn[fn][cat] += 1

    fn_dist_headers = ["Fonksiyon", "Pozitif / Normal", "Sınır Değer (BVA)", "Negatif / Hata", "Toplam Test", "Durum"]
    fn_dist_rows = []
    tot_pos = tot_bva = tot_neg = 0
    for fn in fn_order:
        p_cnt = by_fn[fn]["POS"]
        b_cnt = by_fn[fn]["BVA"]
        n_cnt = by_fn[fn]["NEG"]
        tot = p_cnt + b_cnt + n_cnt
        tot_pos += p_cnt
        tot_bva += b_cnt
        tot_neg += n_cnt
        fn_dist_rows.append((fn, p_cnt, b_cnt, n_cnt, tot, "PASS"))
    fn_dist_rows.append(("TOPLAM", tot_pos, tot_bva, tot_neg, tot_pos + tot_bva + tot_neg, "65/65 PASS"))

    add_styled_table(
        doc,
        "Tablo 3. Fonksiyon bazlı test senaryosu dağılımı ve doğrulama sonuçları",
        fn_dist_headers,
        fn_dist_rows,
        col_widths_cm=[4.2, 2.6, 2.6, 2.5, 2.1, 2.0],
        center_cols={1, 2, 3, 4, 5}
    )

    add_figure(
        doc,
        "grafik1_test_dagilimi.png",
        "Grafik 1. Fonksiyonlara ve test türlerine göre 65 birim test senaryosunun sayısal ve oransal dağılımı.",
        width_cm=15.8
    )

    add_figure(
        doc,
        "grafik2_kapsama_sonuclari.png",
        "Grafik 2. coverage.py aracı ile elde edilen ifade (statement) ve dal (branch) kapsama ölçüm sonuçları.",
        width_cm=15.8
    )

    add_body_para(
        doc,
        "Geliştirme sürecinde karşılaşılan teknik sorun, Python'da bool tipinin int sınıfından kalıtılması "
        "nedeniyle isinstance(True, int) ifadesinin True dönmesidir. Bu sorun, _validate_number fonksiyonunda "
        "isinstance(val, bool) kontrolünün sayısal tip kontrolünden önce uygulanmasıyla giderilmiştir. "
        "Kochhar vd. [7] tarafından 100 açık kaynak proje üzerinde raporlanan kapsama–hata bulgularıyla uyumlu "
        "olarak, modülde test edilmemiş satır bırakılmamıştır."
    )

    # ── 5. DEĞERLENDİRME VE SONUÇ ──
    add_heading_para(doc, "5. Değerlendirme ve Sonuç")
    add_body_para(
        doc,
        "Bu proje ile birim testlerin yazılım kalite güvencesindeki kritik rolü somut bir uygulama "
        "üzerinden ortaya konmuştur. Adrion vd. [1] tarafından vurgulandığı üzere, yazılım kalitesi "
        "yalnızca son aşamada yapılan testlerle değil, geliştirme sürecinin tamamında uygulanan "
        "doğrulama teknikleriyle sağlanabilir. Başlangıçta belirlenen hedefler olan sağlam bir Python "
        "modülünün tasarlanması, EP ve BVA tekniklerinin uygulanması, pytest otomasyonunun kurulması ve "
        "%100 kod kapsama oranına ulaşılması hedeflerinin tamamı gerçekleştirilmiştir."
    )
    add_body_para(
        doc,
        "Projenin güçlü yönleri değerlendirildiğinde; 65 test senaryosunun tamamının başarılı olması, "
        "hem ifade hem de dal kapsamada %100 oranına ulaşılması ve pozitif, negatif ile sınır değer "
        "senaryolarının dengeli biçimde dağılması öne çıkmaktadır. Ellims vd. [3] tarafından endüstriyel "
        "projelerde ortaya konduğu gibi, erken aşamada yapılan birim testlerin hata yakalama maliyeti "
        "açısından sağladığı fayda bu uygulamada da gözlemlenmiştir."
    )
    add_body_para(
        doc,
        "Projenin sınırlılıkları da mevcuttur. Test edilen modül yalnızca saf matematiksel işlemlerden "
        "oluştuğu için veritabanı, dosya sistemi veya ağ çağrısı gibi dış bağımlılıkları içermemekte; "
        "dolayısıyla mock veya stub gibi yalıtım teknikleri kullanılmamıştır. Ayrıca Shi vd. [5] ve "
        "Kamma ile Maruthi [8] tarafından belirtildiği üzere, %100 ifade/dal kapsaması tek başına tüm "
        "mantıksal hataların yakalandığını garanti etmez; daha yüksek güvence için MCDC veya mutasyon "
        "testi gibi ek ölçütler gereklidir."
    )
    add_body_para(
        doc,
        "Gelecek çalışmalarda projenin geliştirilebileceği yönler; dış bağımlılık içeren modüller için "
        "mocking yaklaşımlarının uygulanması, entegrasyon ve performans testlerinin eklenmesi, mutasyon "
        "testi (mutation testing) ile test kalitesinin ölçülmesi ve test paketinin CI/CD süreçlerine "
        "entegre edilmesidir."
    )

    # ── KAYNAKÇA ──
    add_heading_para(doc, "Kaynakça")
    refs = [
        '[1] W. R. Adrion, M. A. Branstad, and J. C. Cherniavsky, "Validation, Verification, and Testing of Computer Software," ACM Comput. Surv., vol. 14, no. 2, pp. 159–192, Jun. 1982.',
        '[2] E. Daka and G. Fraser, "A Survey on Unit Testing Practices and Problems," in Proc. IEEE 25th Int. Symp. Softw. Rel. Eng. (ISSRE), 2014, pp. 201–211.',
        '[3] M. Ellims, J. Bridges, and D. C. Ince, "Unit Testing in Practice," in Proc. 15th Int. Symp. Softw. Rel. Eng. (ISSRE), 2004.',
        '[4] S. C. Reid, "An Empirical Analysis of Equivalence Partitioning, Boundary Value Analysis and Random Testing," in Proc. IEEE 4th Int. Softw. Metrics Symp. (METRICS), 1997, pp. 64–73.',
        '[5] X. Shi, W. Luo, B. Yang, and H. Tian, "Beyond Coverage and Mutation: A Blind-Spot Analysis of LLM-Generated Unit Tests," arXiv preprint arXiv:2610.32548, Oct. 2026.',
        '[6] A. Pajankar, Python Unit Test Automation, Berkeley, CA, USA: Apress, 2022, ch. 3, pp. 43–90.',
        '[7] P. S. Kochhar, D. Lo, J. Lawall, and N. Nagappan, "Code Coverage and Postrelease Defects: A Large-Scale Study on Open Source Projects," IEEE Trans. Rel., vol. 66, no. 4, pp. 1213–1228, Dec. 2017.',
        '[8] D. Kamma and P. Maruthi, "Effective Unit-Testing in Model-Based Software Development," in Proc. 9th Int. Workshop Autom. Softw. Test (AST), Hyderabad, India, 2014, pp. 36–42.',
    ]
    for ref in refs:
        add_body_para(doc, ref, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=4)

    doc.save(OUTPUT)
    print(f"✅ Rapor tablolar, görseller ve grafiklerle başarıyla güncellendi: {OUTPUT}")


if __name__ == "__main__":
    build_report()

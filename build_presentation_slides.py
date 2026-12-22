"""
Sunum Slaytları Oluşturucu (PowerPoint Presentation Generator)
Yazılım Geçerleme ve Test Dersi - Madde 10 Gereksinimi
"""

import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

def create_deck():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # Renk Paleti
    NAVY = RGBColor(24, 43, 73)
    LIGHT_BG = RGBColor(245, 247, 250)
    ACCENT_BLUE = RGBColor(31, 78, 120)
    DARK_TEXT = RGBColor(33, 37, 41)
    WHITE = RGBColor(255, 255, 255)
    GREEN = RGBColor(46, 125, 50)
    RED = RGBColor(198, 40, 40)

    blank_layout = prs.slide_layouts[6]

    def add_header(slide, title_text, subtitle_text=""):
        # Üst Başlık Bandı
        banner = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.2))
        banner.fill.solid()
        banner.fill.fore_color.rgb = NAVY
        banner.line.color.rgb = NAVY

        tb = slide.shapes.add_textbox(Inches(0.8), Inches(0.15), Inches(11.7), Inches(0.9))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = title_text
        p.font.name = "Segoe UI"
        p.font.size = Pt(26)
        p.font.bold = True
        p.font.color.rgb = WHITE

        if subtitle_text:
            p2 = tf.add_paragraph()
            p2.text = subtitle_text
            p2.font.name = "Segoe UI"
            p2.font.size = Pt(13)
            p2.font.color.rgb = RGBColor(200, 220, 245)

    # -------------------------------------------------------------
    # SLAYT 1: KAPAK SLAYTI
    # -------------------------------------------------------------
    slide1 = prs.slides.add_slide(blank_layout)
    bg1 = slide1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    bg1.fill.solid()
    bg1.fill.fore_color.rgb = NAVY
    bg1.line.color.rgb = NAVY

    tb1 = slide1.shapes.add_textbox(Inches(1.5), Inches(2.0), Inches(10.3), Inches(3.5))
    tf1 = tb1.text_frame
    tf1.word_wrap = True

    p = tf1.paragraphs[0]
    p.text = "YAZILIM GEÇERLEME VE DOĞRULAMA"
    p.font.name = "Segoe UI"
    p.font.size = Pt(22)
    p.font.bold = True
    p.font.color.rgb = RGBColor(180, 210, 255)

    p2 = tf1.add_paragraph()
    p2.text = "Sistematik Birim Test ve Kod Kapsama Uygulaması"
    p2.font.name = "Segoe UI"
    p2.font.size = Pt(36)
    p2.font.bold = True
    p2.font.color.rgb = WHITE

    p3 = tf1.add_paragraph()
    p3.text = "\nMatematik Modülü | Pytest | Coverage.py | Sınır Değer Analizi (BVA)"
    p3.font.name = "Segoe UI"
    p3.font.size = Pt(18)
    p3.font.color.rgb = RGBColor(220, 230, 245)

    # -------------------------------------------------------------
    # SLAYT 2: PROJE AMACI VE GEREKSİNİMLER
    # -------------------------------------------------------------
    slide2 = prs.slides.add_slide(blank_layout)
    add_header(slide2, "Proje Amacı ve Kapsamı", "Yazılım Geçerleme Prensipleri")

    tb2 = slide2.shapes.add_textbox(Inches(0.8), Inches(1.6), Inches(11.7), Inches(5.3))
    tf2 = tb2.text_frame
    tf2.word_wrap = True

    bullets = [
        ("Kapsamlı Matematik Modülü Tasarımı:", "Tek fonksiyonla sınırlı kalmayan; temel, üstel, faktöriyel, logaritma ve yüzde gibi 11 farklı fonksiyon içeren robust bir Python modülü geliştirildi."),
        ("Sistematik Test Metodolojisi:", "Her fonksiyon için Normal (Pozitif), Negatif (Geçersiz Tip / Değer) ve Sınır Değer Analizi (Boundary Value Analysis - BVA) uygulandı."),
        ("Tam Otomasyon (Pytest):", "Birim testler Pytest çatısı ile otomatikleştirildi, dinamik assertion'lar ve exception denetimleri kurgulandı."),
        ("Kod Kapsama Analizi (Coverage.py):", "Kod satırlarının ve dallanmalarının %100 kapsama oranına (100% Code Coverage) ulaşması sağlandı."),
        ("Hata Yakalama Gösterimi (Madde 10):", "Test mekanizmasının güvenilirliğini kanıtlamak amacıyla hem başarılı hem de kasıtlı başarısız test senaryoları canlı olarak gösterildi.")
    ]

    for title, desc in bullets:
        p_t = tf2.add_paragraph()
        p_t.text = f"• {title} "
        p_t.font.name = "Segoe UI"
        p_t.font.size = Pt(16)
        p_t.font.bold = True
        p_t.font.color.rgb = ACCENT_BLUE

        run = p_t.add_run()
        run.text = desc
        run.font.bold = False
        run.font.color.rgb = DARK_TEXT

    # -------------------------------------------------------------
    # SLAYT 3: MODÜL MİMARİSİ (math_module.py)
    # -------------------------------------------------------------
    slide3 = prs.slides.add_slide(blank_layout)
    add_header(slide3, "Modül Mimarisi ve Fonksiyonlar", "math_module.py - 11 Matematiksel İşlev")

    box_data = [
        ("Temel Dört İşlem", "add, subtract, multiply, divide\n• Tam/küsurlu sayılar\n• Sıfıra bölme denetimi (ZeroDivisionError)\n• Tip kontrolleri (TypeError)"),
        ("Üstel & Kök İşlemleri", "power, square_root\n• Negatif üsler, kesirli kuvvetler\n• 0^0 belirsizlik denetimi (ValueError)\n• Negatif sayının kökü (ValueError)"),
        ("İleri Matematik", "factorial, logarithm, modulus, percentage, absolute\n• n=0 ve n=1000 sınır kontrolleri\n• log x<=0 ve base<=0 veya base=1 denetimleri\n• Yüzde payda sıfır denetimi")
    ]

    lefts = [Inches(0.8), Inches(4.8), Inches(8.8)]
    for i, (b_title, b_content) in enumerate(box_data):
        card = slide3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, lefts[i], Inches(1.7), Inches(3.7), Inches(5.0))
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor(240, 244, 250)
        card.line.color.rgb = RGBColor(190, 210, 235)

        tb = slide3.shapes.add_textbox(lefts[i] + Inches(0.2), Inches(1.9), Inches(3.3), Inches(4.6))
        tf = tb.text_frame
        tf.word_wrap = True

        p = tf.paragraphs[0]
        p.text = b_title
        p.font.name = "Segoe UI"
        p.font.size = Pt(18)
        p.font.bold = True
        p.font.color.rgb = NAVY

        for line in b_content.split("\n"):
            p_l = tf.add_paragraph()
            p_l.text = line
            p_l.font.name = "Segoe UI"
            p_l.font.size = Pt(14)
            p_l.font.color.rgb = DARK_TEXT

    # -------------------------------------------------------------
    # SLAYT 4: TEST TASARIM TEKNİKLERİ
    # -------------------------------------------------------------
    slide4 = prs.slides.add_slide(blank_layout)
    add_header(slide4, "Test Tasarım Metodolojileri", "Doğrulama ve Hata Önleme Yaklaşımları")

    tb4 = slide4.shapes.add_textbox(Inches(0.8), Inches(1.6), Inches(11.7), Inches(5.3))
    tf4 = tb4.text_frame
    tf4.word_wrap = True

    techs = [
        ("1. Eşdeğerlik Bölümleme (Equivalence Partitioning):", "Girdiler geçerli (pozitif reel/tam sayılar) ve geçersiz (negatif karekök, string vb.) sınıflara ayrılarak her sınıfı temsil eden minimum test seti oluşturuldu."),
        ("2. Sınır Değer Analizi (Boundary Value Analysis - BVA):", "Hataların en sık kümelendiği sınır noktaları test edildi: 0, 1, negatif geçişleri, faktöriyel üst sınırı (1000 ve 1001), 0^0 belirsizliği, log tabanı (base=1)."),
        ("3. Hata Tahmini ve Negatif Testler (Negative Testing):", "Kullanıcının yanlış tip girmesi (bool, str, list, None) veya mantıksız parametreler (sıfıra bölme, 0 ile mod alma) kontrollü istisnalar (Exception) ile güvenceye alındı.")
    ]

    for title, desc in techs:
        p_t = tf4.add_paragraph()
        p_t.text = f"{title}\n"
        p_t.font.name = "Segoe UI"
        p_t.font.size = Pt(18)
        p_t.font.bold = True
        p_t.font.color.rgb = ACCENT_BLUE

        p_d = tf4.add_paragraph()
        p_d.text = f"{desc}\n"
        p_d.font.name = "Segoe UI"
        p_d.font.size = Pt(15)
        p_d.font.color.rgb = DARK_TEXT

    # -------------------------------------------------------------
    # SLAYT 5: TEST MATRİSİ VE KOŞUM SONUÇLARI
    # -------------------------------------------------------------
    slide5 = prs.slides.add_slide(blank_layout)
    add_header(slide5, "Test Matrisi ve Koşum Sonuçları", "test_matrix.xlsx & Otomasyon Verileri")

    stats = [
        ("Toplam Test Senaryosu", "65 Adet", NAVY),
        ("Başarı Oranı", "%100 (65/65)", GREEN),
        ("Test Koşum Süresi", "~0.13 Saniye", ACCENT_BLUE),
        ("Kod Kapsama (Coverage)", "%100", GREEN)
    ]

    left_s = [Inches(0.8), Inches(3.8), Inches(6.8), Inches(9.8)]
    for i, (label, val, col) in enumerate(stats):
        box = slide5.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_s[i], Inches(1.8), Inches(2.7), Inches(2.0))
        box.fill.solid()
        box.fill.fore_color.rgb = RGBColor(245, 248, 252)
        box.line.color.rgb = RGBColor(200, 215, 235)

        tb = slide5.shapes.add_textbox(left_s[i], Inches(2.0), Inches(2.7), Inches(1.6))
        tf = tb.text_frame
        p1 = tf.paragraphs[0]
        p1.text = val
        p1.alignment = PP_ALIGN.CENTER
        p1.font.name = "Segoe UI"
        p1.font.size = Pt(24)
        p1.font.bold = True
        p1.font.color.rgb = col

        p2 = tf.add_paragraph()
        p2.text = label
        p2.alignment = PP_ALIGN.CENTER
        p2.font.name = "Segoe UI"
        p2.font.size = Pt(13)
        p2.font.color.rgb = DARK_TEXT

    tb_bottom = slide5.shapes.add_textbox(Inches(0.8), Inches(4.3), Inches(11.7), Inches(2.5))
    tf_b = tb_bottom.text_frame
    tf_b.word_wrap = True

    p = tf_b.paragraphs[0]
    p.text = "Her test senaryosu için Test ID (örn. TC_ADD_001), Test Edilen Fonksiyon, Girdi Parametreleri, Beklenen Sonuç, Gerçekleşen Sonuç ve Başarılı/Başarısız bilgisi 'test_matrix.xlsx' ve proje raporunda eksiksiz belgelenmiştir."
    p.font.name = "Segoe UI"
    p.font.size = Pt(16)
    p.font.color.rgb = DARK_TEXT

    # -------------------------------------------------------------
    # SLAYT 6: KOD KAPSAMA (COVERAGE.PY) ANALİZİ
    # -------------------------------------------------------------
    slide6 = prs.slides.add_slide(blank_layout)
    add_header(slide6, "Kod Kapsama (Code Coverage) Raporu", "Coverage.py ve HTML Rapor İncelemesi")

    tb6 = slide6.shapes.add_textbox(Inches(0.8), Inches(1.6), Inches(11.7), Inches(5.3))
    tf6 = tb6.text_frame
    tf6.word_wrap = True

    cov_info = [
        ("• Modül Kapsama Düzeyi:", "math_module.py içerisinde yer alan 70 programlama ifadesinin (statements) tamamı test edilmiştir (Miss: 0, Cover: %100)."),
        ("• Dal ve Karar Kapsama (Branch Coverage):", "Tüm if-else koşulları, istisna fırlatma blokları (raise TypeError / ValueError / ZeroDivisionError) ve sınır şartları test edilmiştir."),
        ("• HTML Görsel Raporu:", "'htmlcov/index.html' üzerinden kod satırlarının yeşil (çalıştırılan) olarak renklendirildiği interaktif rapor üretilmiştir."),
        ("• Değerlendirme:", "Kapsanmayan tek bir satır dahi bırakılmayarak matematik modülünün geçerlemesi en üst standartta tamamlanmıştır.")
    ]

    for title, desc in cov_info:
        p = tf6.add_paragraph()
        p.text = f"{title} "
        p.font.name = "Segoe UI"
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = NAVY

        run = p.add_run()
        run.text = desc + "\n"
        run.font.bold = False
        run.font.color.rgb = DARK_TEXT

    # -------------------------------------------------------------
    # SLAYT 7: SUNUM ŞARTI - BAŞARILI VE BAŞARISIZ TEST DEMOSU (MADDE 10)
    # -------------------------------------------------------------
    slide7 = prs.slides.add_slide(blank_layout)
    add_header(slide7, "Uygulamalı Gösterim: Başarılı vs. Başarısız Test", "Madde 10 Gereksinimi - test_demo_failure.py")

    # Sol Kutu: Başarılı Test
    box_pass = slide7.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.7), Inches(5.6), Inches(5.0))
    box_pass.fill.solid()
    box_pass.fill.fore_color.rgb = RGBColor(235, 247, 235)
    box_pass.line.color.rgb = GREEN

    tb_p = slide7.shapes.add_textbox(Inches(1.0), Inches(1.9), Inches(5.2), Inches(4.5))
    tf_p = tb_p.text_frame
    tf_p.word_wrap = True
    p = tf_p.paragraphs[0]
    p.text = "1. Başarılı Test (PASSED)"
    p.font.name = "Segoe UI"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = GREEN

    p_body = tf_p.add_paragraph()
    p_body.text = (
        "\n• Test ID: DEMO_PASS_001\n"
        "• Fonksiyon: multiply(10, 5)\n"
        "• Beklenen: 50 | Gerçekleşen: 50\n"
        "• Sonuç: PASSED [100%]\n\n"
        "Doğrulama başarılı olduğunda test çatısı yeşil bayrakla işlemin onaylandığını bildirir."
    )
    p_body.font.name = "Consolas"
    p_body.font.size = Pt(13)
    p_body.font.color.rgb = DARK_TEXT

    # Sağ Kutu: Başarısız Test
    box_fail = slide7.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.9), Inches(1.7), Inches(5.6), Inches(5.0))
    box_fail.fill.solid()
    box_fail.fill.fore_color.rgb = RGBColor(253, 237, 237)
    box_fail.line.color.rgb = RED

    tb_f = slide7.shapes.add_textbox(Inches(7.1), Inches(1.9), Inches(5.2), Inches(4.5))
    tf_f = tb_f.text_frame
    tf_f.word_wrap = True
    p = tf_f.paragraphs[0]
    p.text = "2. Başarısız Test (FAILED)"
    p.font.name = "Segoe UI"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = RED

    p_fbody = tf_f.add_paragraph()
    p_fbody.text = (
        "\n• Test ID: DEMO_FAIL_001\n"
        "• Fonksiyon: add(10, 20)\n"
        "• Gerçekleşen: 30 | Beklenen: 999 (Kasıtlı Hata)\n"
        "• Sonuç: FAILED (AssertionError)\n\n"
        "AssertionError: Gerçekleşen (30) != Beklenen (999)\n\n"
        "Pytest, uyuşmazlığı tespit ederek kırmızı uyarı basar ve hatanın satır numarasını bildirir."
    )
    p_fbody.font.name = "Consolas"
    p_fbody.font.size = Pt(13)
    p_fbody.font.color.rgb = DARK_TEXT

    # -------------------------------------------------------------
    # SLAYT 8: SONUÇ VE KAZANIMLAR
    # -------------------------------------------------------------
    slide8 = prs.slides.add_slide(blank_layout)
    add_header(slide8, "Sonuç ve Değerlendirme", "Yazılım Geçerleme Sürecinin Çıkarımları")

    tb8 = slide8.shapes.add_textbox(Inches(0.8), Inches(1.6), Inches(11.7), Inches(5.3))
    tf8 = tb8.text_frame
    tf8.word_wrap = True

    concl = [
        ("Kalite ve Güvenilirlik:", "Sistematik birim testler, yazılım bileşenlerinin her türlü öngörülen ve öngörülemeyen girdi altında kararlı çalışmasını güvence altına almıştır."),
        ("Erken Hata Tespiti:", "Sınır değer testleri (BVA) ve negatif test senaryoları sayesinde olası çalışma zamanı (runtime) çökmeleri baştan önlenmiştir."),
        ("Otomasyon ve Sürdürülebilirlik:", "Pytest ve coverage araçları sayesinde kod tabanında gelecekte yapılacak değişikliklerde regresyon hataları saniyeler içinde tespit edilebilir."),
        ("Tam Kapsama Güvencesi:", "%100 kod kapsama oranıyla projenin tüm isterleri eksiksiz karşılanmıştır.")
    ]

    for title, desc in concl:
        p = tf8.add_paragraph()
        p.text = f"✔ {title} "
        p.font.name = "Segoe UI"
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = ACCENT_BLUE

        run = p.add_run()
        run.text = desc + "\n"
        run.font.bold = False
        run.font.color.rgb = DARK_TEXT

    out_file = os.path.join(os.path.dirname(__file__), "sunum_slaytlari.pptx")
    prs.save(out_file)
    print(f"[+] Sunum Slaytları başarıyla oluşturuldu: {out_file}")

if __name__ == "__main__":
    create_deck()

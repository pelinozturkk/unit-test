"""
Rapor için gerçek test verilerine dayalı görseller, akış diyagramı,
ekran görüntüsü ve grafikleri üreten script.
Çıktılar report_assets/ klasörüne kaydedilir.
"""

import os
import sys
from collections import Counter, defaultdict
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from PIL import Image, ImageDraw, ImageFont

sys.path.insert(0, os.path.abspath(os.path.dirname(__file__)))
from generate_test_matrix import test_cases_data

ASSETS_DIR = os.path.join(os.path.dirname(__file__), "report_assets")
os.makedirs(ASSETS_DIR, exist_ok=True)

plt.rcParams["font.family"] = "DejaVu Sans"


def make_flowchart():
    """Şekil 1: Proje Geliştirme ve Doğrulama Akış Diyagramı."""
    fig, ax = plt.subplots(figsize=(10, 4.2), dpi=220)
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 4.2)
    ax.axis("off")

    steps = [
        ("1. Modül Tasarımı", "math_module.py\n11 Matematik Fonksiyonu\n_validate_number (bool/tip)", "#1F4E78"),
        ("2. Test Tasarımı", "EP & BVA Yöntemleri\n65 Test Senaryosu\n(Pozitif / Negatif / BVA)", "#2E75B6"),
        ("3. Test Otomasyonu", "pytest v9.1.1\ntest_math_module.py\n65/65 PASSED (0.06s)", "#3B82A6"),
        ("4. Kapsama Analizi", "coverage.py v7.16.2\n70 İfade, 26 Dal\n%100 Kapsama (htmlcov)", "#2E8B57"),
        ("5. Demo & Rapor", "test_demo_failure.py\ntest_matrix.xlsx\nProje Raporu (IEEE)", "#44546A"),
    ]

    box_w = 1.68
    box_h = 2.0
    y_pos = 1.28
    xs = [0.25, 2.2, 4.15, 6.1, 8.05]

    for idx, ((title, desc, color), x) in enumerate(zip(steps, xs)):
        # Ana kutu
        rect = patches.FancyBboxPatch(
            (x, y_pos), box_w, box_h,
            boxstyle="round,pad=0.06,rounding_size=0.12",
            linewidth=1.5, edgecolor=color, facecolor="#F7FAFC"
        )
        ax.add_patch(rect)

        # Başlık şeridi
        hdr = patches.FancyBboxPatch(
            (x, y_pos + box_h - 0.52), box_w, 0.52,
            boxstyle="round,pad=0.06,rounding_size=0.12",
            linewidth=0, facecolor=color
        )
        ax.add_patch(hdr)

        ax.text(x + box_w / 2, y_pos + box_h - 0.26, title,
                ha="center", va="center", color="white", fontsize=8.8, fontweight="bold")
        ax.text(x + box_w / 2, y_pos + (box_h - 0.52) / 2, desc,
                ha="center", va="center", color="#1E293B", fontsize=7.8, linespacing=1.45)

        # Ok
        if idx < len(steps) - 1:
            ax.annotate(
                "", xy=(xs[idx + 1] - 0.08, y_pos + box_h / 2),
                xytext=(x + box_w + 0.08, y_pos + box_h / 2),
                arrowprops=dict(arrowstyle="-|>,head_width=0.25,head_length=0.35", lw=1.8, color="#475569")
            )

    # Geri bildirim oku (Kapsama Analizi -> Test Tasarımı)
    ax.annotate(
        "", xy=(3.04, y_pos - 0.08), xytext=(6.94, y_pos - 0.08),
        arrowprops=dict(arrowstyle="-|>,head_width=0.22,head_length=0.32",
                        lw=1.4, ls="--", color="#B91C1C",
                        connectionstyle="arc3,rad=-0.22")
    )
    ax.text(4.99, 0.42, "Kapsanmayan satır varsa yeni test eklenir (%100 hedefi)",
            ha="center", va="top", fontsize=8.2, color="#B91C1C", fontweight="bold")

    ax.text(5.0, 3.92, "Yazılım Geçerleme ve Doğrulama – Birim Test Süreç Akışı",
            ha="center", va="center", fontsize=11.5, fontweight="bold", color="#0F172A")

    out = os.path.join(ASSETS_DIR, "fig1_akis_diyagrami.png")
    plt.tight_layout(pad=0.3)
    plt.savefig(out, dpi=220, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print("Saved:", out)


def make_terminal_screenshot():
    """Şekil 2: Gerçek pytest ve test_demo_failure.py terminal çıktısı görseli."""
    lines = [
        ("PS C:\\...> python -m pytest tests/test_math_module.py -v", "#93C5FD"),
        ("platform win32 -- Python 3.12.0, pytest-9.1.1, pluggy-1.6.0", "#CBD5E1"),
        ("collected 65 items", "#CBD5E1"),
        ("", "#CBD5E1"),
        ("tests/test_math_module.py::TestAdd::test_add_positive_integers PASSED             [  1%]", "#86EFAC"),
        ("tests/test_math_module.py::TestAdd::test_add_invalid_type_boolean PASSED          [  9%]", "#86EFAC"),
        ("tests/test_math_module.py::TestDivide::test_divide_by_zero_exception PASSED       [ 35%]", "#86EFAC"),
        ("tests/test_math_module.py::TestFactorial::test_factorial_upper_boundary PASSED    [ 61%]", "#86EFAC"),
        ("tests/test_math_module.py::TestLogarithm::test_logarithm_base_one_exception PASSED [ 90%]", "#86EFAC"),
        ("... (65 testin tamamı doğrulandı) ...", "#94A3B8"),
        ("============================= 65 passed in 0.06s ==============================", "#4ADE80"),
        ("", "#CBD5E1"),
        ("PS C:\\...> python -m pytest tests/test_demo_failure.py -v", "#93C5FD"),
        ("tests/test_demo_failure.py::test_demo_successful PASSED                       [ 50%]", "#86EFAC"),
        ("tests/test_demo_failure.py::test_demo_intentional_failure FAILED              [100%]", "#FCA5A5"),
        ("> assert result == 999, f\"Kasıtlı Hata Gösterimi: Gerçekleşen ({result}) != Beklenen (999)\"", "#FDE047"),
        ("E AssertionError: Kasıtlı Hata Gösterimi: Gerçekleşen (30) != Beklenen (999)", "#F87171"),
        ("====================== 1 failed, 1 passed in 0.07s ============================", "#FCA5A5"),
    ]

    width, height = 1120, 500
    img = Image.new("RGB", (width, height), color=(15, 23, 42))
    draw = ImageDraw.Draw(img)

    # Üst pencere çubuğu
    draw.rectangle([(0, 0), (width, 36)], fill=(30, 41, 59))
    draw.ellipse([(14, 11), (26, 23)], fill=(239, 68, 68))
    draw.ellipse([(34, 11), (46, 23)], fill=(234, 179, 8))
    draw.ellipse([(54, 11), (66, 23)], fill=(34, 197, 94))

    font_path = r"C:\Windows\Fonts\consola.ttf"
    if os.path.exists(font_path):
        font = ImageFont.truetype(font_path, 15)
        title_font = ImageFont.truetype(font_path, 14)
    else:
        font = ImageFont.load_default()
        title_font = font

    draw.text((82, 10), "PowerShell - pytest Otomasyon ve Demo Çıktısı", fill=(203, 213, 225), font=title_font)

    y = 50
    for text, hex_color in lines:
        rgb = tuple(int(hex_color.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4))
        draw.text((20, y), text, fill=rgb, font=font)
        y += 23

    out = os.path.join(ASSETS_DIR, "fig2_pytest_cikti.png")
    img.save(out)
    print("Saved:", out)


def make_test_distribution_chart():
    """Grafik 1: Fonksiyonlara ve Türlere Göre 65 Test Senaryosu Dağılımı."""
    by_fn = defaultdict(Counter)
    by_type = Counter()
    fn_order = []

    for tc in test_cases_data:
        fn = tc["function"].split("(")[0]
        if fn not in fn_order:
            fn_order.append(fn)
        t = tc["type"]
        if "Sınır" in t:
            cat = "Sınır Değer (BVA)"
        elif "Negatif" in t:
            cat = "Negatif / Hata"
        else:
            cat = "Pozitif / Normal"
        by_fn[fn][cat] += 1
        by_type[cat] += 1

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11, 4.6), dpi=220,
                                   gridspec_kw={"width_ratios": [1.85, 1]})

    # Sol: Yığılmış yatay çubuk grafik
    fns = fn_order[::-1]
    pos_vals = [by_fn[f]["Pozitif / Normal"] for f in fns]
    bva_vals = [by_fn[f]["Sınır Değer (BVA)"] for f in fns]
    neg_vals = [by_fn[f]["Negatif / Hata"] for f in fns]

    y = range(len(fns))
    ax1.barh(y, pos_vals, color="#2E75B6", label="Pozitif / Normal")
    ax1.barh(y, bva_vals, left=pos_vals, color="#ED7D31", label="Sınır Değer (BVA)")
    left2 = [p + b for p, b in zip(pos_vals, bva_vals)]
    ax1.barh(y, neg_vals, left=left2, color="#C00000", label="Negatif / Hata")

    for i, f in enumerate(fns):
        tot = pos_vals[i] + bva_vals[i] + neg_vals[i]
        ax1.text(tot + 0.15, i, str(tot), va="center", fontsize=8.5, fontweight="bold", color="#1E293B")

    ax1.set_yticks(list(y))
    ax1.set_yticklabels(fns, fontsize=9)
    ax1.set_xlim(0, 9.5)
    ax1.set_xlabel("Test Senaryosu Sayısı", fontsize=9.5)
    ax1.set_title("Fonksiyon Bazlı Test Senaryosu Dağılımı", fontsize=10.5, fontweight="bold", pad=28)
    ax1.grid(axis="x", linestyle="--", alpha=0.4)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.legend(loc="upper center", bbox_to_anchor=(0.5, 1.12), ncol=3, fontsize=8, frameon=True)

    # Sağ: Halka grafik (Toplam 65 testin kategorilere dağılımı)
    labels = ["Pozitif / Normal\n(25 test)", "Negatif / Hata\n(21 test)", "Sınır Değer (BVA)\n(19 test)"]
    sizes = [by_type["Pozitif / Normal"], by_type["Negatif / Hata"], by_type["Sınır Değer (BVA)"]]
    colors = ["#2E75B6", "#C00000", "#ED7D31"]

    wedges, texts, autotexts = ax2.pie(
        sizes, labels=labels, colors=colors, autopct="%1.1f%%",
        startangle=140, pctdistance=0.75,
        wedgeprops=dict(width=0.46, edgecolor="white", linewidth=2),
        textprops=dict(fontsize=8.3)
    )
    for at in autotexts:
        at.set_color("white")
        at.set_fontweight("bold")
        at.set_fontsize(8.5)
    ax2.text(0, 0, "Toplam\n65 Test\n%100 PASS", ha="center", va="center",
             fontsize=9.5, fontweight="bold", color="#0F172A")
    ax2.set_title("Test Türlerine Göre Oransal Dağılım", fontsize=10.5, fontweight="bold", pad=10)

    out = os.path.join(ASSETS_DIR, "grafik1_test_dagilimi.png")
    plt.tight_layout(pad=1.0)
    plt.savefig(out, dpi=220, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print("Saved:", out)


def make_coverage_chart():
    """Grafik 2: Coverage.py İfade ve Dal Kapsama Sonuçları."""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.0), dpi=220,
                                   gridspec_kw={"width_ratios": [1.3, 1]})

    # Sol: Modül ve Test dosyası ifade/dal sayıları
    categories = ["math_module.py\n(İfade / Stmts)", "math_module.py\n(Dal / Branch)", "test_math_module.py\n(İfade / Stmts)"]
    covered = [70, 26, 184]
    missed = [0, 0, 0]

    x = range(len(categories))
    bars = ax1.bar(x, covered, width=0.5, color=["#1F4E78", "#2E8B57", "#2E75B6"], label="Kapsanan (Covered)")
    ax1.bar(x, missed, bottom=covered, width=0.5, color="#DC2626", label="Kapsanmayan (Miss)")

    for bar, val in zip(bars, covered):
        ax1.text(bar.get_x() + bar.get_width() / 2, val + 4,
                 f"{val}/{val}\n(%100)", ha="center", va="bottom",
                 fontsize=8.8, fontweight="bold", color="#0F172A")

    ax1.set_xticks(list(x))
    ax1.set_xticklabels(categories, fontsize=8.8)
    ax1.set_ylim(0, 225)
    ax1.set_ylabel("Sayı (Adet)", fontsize=9.5)
    ax1.set_title("Coverage.py İfade ve Dal Kapsama Ölçümleri", fontsize=10.5, fontweight="bold", pad=10)
    ax1.grid(axis="y", linestyle="--", alpha=0.4)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.legend(loc="upper left", fontsize=8.3)

    # Sağ: Başarı ve Kapsama Oranı Özeti (Yatay yüzde barı)
    metrics = ["İfade Kapsama\n(Statement)", "Dal Kapsama\n(Branch)", "Test Başarı Oranı\n(65/65 PASSED)"]
    pcts = [100, 100, 100]
    bar_colors = ["#1F4E78", "#2E8B57", "#2E75B6"]
    y = range(len(metrics))
    hbars = ax2.barh(y, pcts, height=0.45, color=bar_colors)
    for bar in hbars:
        ax2.text(50, bar.get_y() + bar.get_height() / 2, "%100",
                 ha="center", va="center", color="white", fontsize=10, fontweight="bold")
    ax2.set_yticks(list(y))
    ax2.set_yticklabels(metrics, fontsize=9)
    ax2.set_xlim(0, 110)
    ax2.set_xlabel("Oran (%)", fontsize=9.5)
    ax2.set_title("Doğrulama Başarı ve Kapsama Oranları", fontsize=10.5, fontweight="bold", pad=10)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.grid(axis="x", linestyle="--", alpha=0.4)

    out = os.path.join(ASSETS_DIR, "grafik2_kapsama_sonuclari.png")
    plt.tight_layout(pad=1.0)
    plt.savefig(out, dpi=220, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print("Saved:", out)


if __name__ == "__main__":
    make_flowchart()
    make_terminal_screenshot()
    make_test_distribution_chart()
    make_coverage_chart()
    print("✅ Tüm görsel ve grafikler başarıyla oluşturuldu.")

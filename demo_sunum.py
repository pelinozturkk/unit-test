"""
Canlı Sunum Demosu - Python Matematik Modülü Birim Test ve Kod Kapsama
YMÜ 415 Yazılım Geçerleme ve Sınama

Menüden istenen fonksiyon seçilir; o fonksiyonun kodu, tüm birim test senaryoları
(canlı çağrılarla), test kodu ve pytest koşumu adım adım gösterilir.

Kullanım:
    python demo_sunum.py              # menüyü açar
    python demo_sunum.py --otomatik   # her şeyi beklemeden çalıştırır (prova / kontrol için)

Fonksiyon ekranında her duraklamada:
    Enter  sonraki adım
    a      bu adımı atla
    m      menüye dön
"""

import argparse
import ast
import inspect
import math
import os
import re
import subprocess
import sys
import textwrap
import webbrowser
from pathlib import Path

ROOT = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, ROOT)

import math_module  # noqa: E402
from tests import test_math_module as T  # noqa: E402
from tests import test_demo_failure as TD  # noqa: E402
from tests import conftest as CF  # noqa: E402

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

os.system("")  # Windows terminalinde ANSI renklerini etkinleştirir

W = 80
AUTO = False
CHILD_ENV = {**os.environ, "PYTHONIOENCODING": "utf-8"}

C = {
    "reset": "\033[0m", "bold": "\033[1m", "gray": "\033[90m",
    "red": "\033[91m", "green": "\033[92m", "yellow": "\033[93m",
    "blue": "\033[94m", "magenta": "\033[95m", "cyan": "\033[96m",
}


def c(text, *styles):
    return "".join(C[s] for s in styles) + str(text) + C["reset"]


class BackToMenu(Exception):
    pass


def clear():
    if not AUTO:
        print("\033[2J\033[3J\033[H", end="")


def hr(ch="═", color="blue"):
    print(c(ch * W, color))


def pause(action="devam"):
    """True: adımı göster, False: atla. 'm' menüye döner."""
    if AUTO:
        return True
    ans = input(c(f"\n  Enter ▸ {action}   a ▸ atla   m ▸ menü  ", "gray")).strip().lower()
    if ans == "m":
        raise BackToMenu
    return ans != "a"


def wait_menu():
    if not AUTO:
        input(c("\n  Menüye dönmek için Enter  ", "gray"))


def show_cmd(text):
    print(c("    $ ", "gray") + c(text, "bold"))
    print()


def run(display, args):
    show_cmd(display)
    sys.stdout.flush()
    subprocess.run([sys.executable, "-m", *args], cwd=ROOT, env=CHILD_ENV)


PYTEST_FLAGS = ["--tb=short", "--no-header", "-p", "no:cacheprovider", "--color=yes"]


# ==============================================================================
# TEST SENARYOLARI (tests/test_math_module.py ile birebir aynı girdiler)
# ==============================================================================

P, S, N = "Pozitif", "Sınır Değer", "Negatif"
KIND_COLOR = {P: "green", S: "yellow", N: "magenta"}
MARKER = {P: "pozitif", S: "sinir", N: "negatif"}  # tests/conftest.py'deki pytest etiketleri


class Check:
    """Tek bir değerle değil, bir koşulla doğrulanan beklenen sonuç."""

    def __init__(self, label, fn):
        self.label, self.fn = label, fn


FUNCTIONS = [
    {
        "name": "add", "sig": "add(a, b)", "desc": "İki sayıyı toplar",
        "inputs": "int, float", "errors": "TypeError", "cls": T.TestAdd,
        "tests": [
            ("TC_ADD_001", P, [("add(10, 25)", 35)]),
            ("TC_ADD_002", P, [("add(-15, -5)", -20)]),
            ("TC_ADD_003", S, [("add(42, 0)", 42), ("add(0, 0)", 0)]),
            ("TC_ADD_004", P, [("add(0.1, 0.2)", 0.3)]),
            ("TC_ADD_005", N, [('add("10", 5)', TypeError)]),
            ("TC_ADD_006", N, [("add(True, 5)", TypeError)]),
            ("TC_ADD_007", S, [("add(10**14, 10**14)", 2 * 10**14)]),
        ],
    },
    {
        "name": "subtract", "sig": "subtract(a, b)", "desc": "Fark hesaplar (a - b)",
        "inputs": "int, float", "errors": "TypeError", "cls": T.TestSubtract,
        "tests": [
            ("TC_SUB_001", P, [("subtract(50, 20)", 30)]),
            ("TC_SUB_002", P, [("subtract(-10, 5)", -15), ("subtract(-10, -20)", 10)]),
            ("TC_SUB_003", S, [("subtract(999.5, 999.5)", 0.0)]),
            ("TC_SUB_004", P, [("subtract(5.5, 2.2)", 3.3)]),
            ("TC_SUB_005", N, [("subtract([1, 2], 5)", TypeError)]),
        ],
    },
    {
        "name": "multiply", "sig": "multiply(a, b)", "desc": "İki sayıyı çarpar",
        "inputs": "int, float", "errors": "TypeError", "cls": T.TestMultiply,
        "tests": [
            ("TC_MUL_001", P, [("multiply(6, 7)", 42)]),
            ("TC_MUL_002", P, [("multiply(8, -4)", -32)]),
            ("TC_MUL_003", S, [("multiply(999, 0)", 0), ("multiply(0, -50)", 0)]),
            ("TC_MUL_004", S, [("multiply(15, 1)", 15)]),
            ("TC_MUL_005", P, [("multiply(2.5, 4.0)", 10.0)]),
            ("TC_MUL_006", N, [("multiply(None, 4)", TypeError)]),
        ],
    },
    {
        "name": "divide", "sig": "divide(a, b)", "desc": "Bölme işlemi (a / b)",
        "inputs": "int, float (b ≠ 0)", "errors": "TypeError, ZeroDivisionError", "cls": T.TestDivide,
        "tests": [
            ("TC_DIV_001", P, [("divide(20, 4)", 5.0)]),
            ("TC_DIV_002", P, [("divide(7, 2)", 3.5)]),
            ("TC_DIV_003", P, [("divide(-15, 3)", -5.0)]),
            ("TC_DIV_004", S, [("divide(0, 10)", 0.0)]),
            ("TC_DIV_005", N, [("divide(10, 0)", ZeroDivisionError)]),
            ("TC_DIV_006", N, [('divide(10, "2")', TypeError)]),
        ],
    },
    {
        "name": "power", "sig": "power(base, exponent)", "desc": "Üs alma (base ^ exponent)",
        "inputs": "int, float", "errors": "TypeError, ValueError", "cls": T.TestPower,
        "tests": [
            ("TC_POW_001", P, [("power(2, 8)", 256)]),
            ("TC_POW_002", S, [("power(5, 0)", 1), ("power(-3, 0)", 1)]),
            ("TC_POW_003", P, [("power(2, -2)", 0.25)]),
            ("TC_POW_004", P, [("power(16, 0.5)", 4.0)]),
            ("TC_POW_005", S, [("power(0, 0)", ValueError)]),
            ("TC_POW_006", N, [("power(-4, 0.5)", ValueError)]),
            ("TC_POW_007", N, [('power("2", 3)', TypeError)]),
        ],
    },
    {
        "name": "square_root", "sig": "square_root(x)", "desc": "Karekök hesaplar",
        "inputs": "int, float (x ≥ 0)", "errors": "TypeError, ValueError", "cls": T.TestSquareRoot,
        "tests": [
            ("TC_SQRT_001", P, [("square_root(49)", 7.0)]),
            ("TC_SQRT_002", P, [("square_root(2.25)", 1.5)]),
            ("TC_SQRT_003", S, [("square_root(0)", 0.0)]),
            ("TC_SQRT_004", N, [("square_root(-9)", ValueError)]),
            ("TC_SQRT_005", N, [('square_root("16")', TypeError)]),
        ],
    },
    {
        "name": "factorial", "sig": "factorial(n)", "desc": "Faktöriyel (n!)",
        "inputs": "int (0 ≤ n ≤ 1000)", "errors": "TypeError, ValueError", "cls": T.TestFactorial,
        "tests": [
            ("TC_FACT_001", P, [("factorial(5)", 120)]),
            ("TC_FACT_002", S, [("factorial(0)", 1)]),
            ("TC_FACT_003", S, [("factorial(1)", 1)]),
            ("TC_FACT_004", S, [("factorial(1000)",
                                 Check("pozitif bir int", lambda v: isinstance(v, int) and v > 0))]),
            ("TC_FACT_005", S, [("factorial(1001)", ValueError)]),
            ("TC_FACT_006", N, [("factorial(-1)", ValueError)]),
            ("TC_FACT_007", N, [("factorial(4.5)", TypeError)]),
            ("TC_FACT_008", N, [("factorial(True)", TypeError)]),
        ],
    },
    {
        "name": "modulus", "sig": "modulus(a, b)", "desc": "Modüler kalan (a % b)",
        "inputs": "int, float (b ≠ 0)", "errors": "TypeError, ZeroDivisionError", "cls": T.TestModulus,
        "tests": [
            ("TC_MOD_001", P, [("modulus(17, 5)", 2)]),
            ("TC_MOD_002", S, [("modulus(20, 5)", 0)]),
            ("TC_MOD_003", N, [("modulus(10, 0)", ZeroDivisionError)]),
            ("TC_MOD_004", N, [('modulus("10", 2)', TypeError)]),
        ],
    },
    {
        "name": "percentage", "sig": "percentage(part, whole)", "desc": "Yüzde ((part / whole) * 100)",
        "inputs": "int, float (whole ≠ 0)", "errors": "TypeError, ZeroDivisionError", "cls": T.TestPercentage,
        "tests": [
            ("TC_PERC_001", P, [("percentage(25, 100)", 25.0)]),
            ("TC_PERC_002", P, [("percentage(150, 100)", 150.0)]),
            ("TC_PERC_003", S, [("percentage(0, 50)", 0.0)]),
            ("TC_PERC_004", N, [("percentage(50, 0)", ZeroDivisionError)]),
            ("TC_PERC_005", N, [('percentage(50, "100")', TypeError)]),
        ],
    },
    {
        "name": "logarithm", "sig": "logarithm(x, base)", "desc": "Logaritma (log_base(x))",
        "inputs": "int, float (x > 0, base > 0, base ≠ 1)", "errors": "TypeError, ValueError",
        "cls": T.TestLogarithm,
        "tests": [
            ("TC_LOG_001", P, [("logarithm(100)", 2.0)]),
            ("TC_LOG_002", P, [("logarithm(32, 2)", 5.0)]),
            ("TC_LOG_003", S, [("logarithm(1, 10)", 0.0)]),
            ("TC_LOG_004", S, [("logarithm(0)", ValueError)]),
            ("TC_LOG_005", N, [("logarithm(-5)", ValueError)]),
            ("TC_LOG_006", S, [("logarithm(10, 1)", ValueError)]),
            ("TC_LOG_007", N, [("logarithm(10, 0)", ValueError), ("logarithm(10, -2)", ValueError)]),
            ("TC_LOG_008", N, [('logarithm("10", 2)', TypeError)]),
        ],
    },
    {
        "name": "absolute", "sig": "absolute(x)", "desc": "Mutlak değer (|x|)",
        "inputs": "int, float", "errors": "TypeError", "cls": T.TestAbsolute,
        "tests": [
            ("TC_ABS_001", P, [("absolute(15)", 15)]),
            ("TC_ABS_002", P, [("absolute(-24.5)", 24.5)]),
            ("TC_ABS_003", S, [("absolute(0)", 0)]),
            ("TC_ABS_004", N, [('absolute("-5")', TypeError)]),
        ],
    },
]

TOTAL_TESTS = sum(len(f["tests"]) for f in FUNCTIONS)


def test_methods(cls):
    """Test sınıfındaki metotları docstring'deki Test ID ile eşler: {id: (açıklama, metot)}."""
    out = {}
    for name, fn in inspect.getmembers(cls, inspect.isfunction):
        if not name.startswith("test_"):
            continue
        doc = inspect.getdoc(fn) or ""
        m = re.match(r"(TC_\w+):\s*(.*?)\s*(\([^()]*\))?\s*$", doc.splitlines()[0] if doc else "")
        if m:
            out[m.group(1)] = (m.group(2), fn)
    return out


def counts(func):
    k = [t[1] for t in func["tests"]]
    return k.count(P), k.count(S), k.count(N)


# ==============================================================================
# GÖSTERİM YARDIMCILARI
# ==============================================================================

NS = {n: getattr(math_module, n) for n in dir(math_module) if not n.startswith("__")}


def bullets(*lines):
    for line in lines:
        print("    " + c("•", "cyan") + " " + textwrap.fill(line, width=W - 6, subsequent_indent="      "))


def show_source(f):
    """Fonksiyon kodunu docstring'i gizleyip math_module.py satır numaralarıyla gösterir."""
    lines, start = inspect.getsourcelines(f)
    node = ast.parse(textwrap.dedent("".join(lines))).body[0]
    skip = set()
    first = node.body[0] if node.body else None
    if isinstance(first, ast.Expr) and isinstance(first.value, ast.Constant) and isinstance(first.value.value, str):
        skip = set(range(first.lineno - 1, first.end_lineno))
    print(c("    # math_module.py", "gray"))
    for i, line in enumerate(lines):
        if i in skip or (not line.strip() and (i - 1) in skip):
            continue
        print(f"    {c(f'{start + i:>3}', 'gray')} │ {line.rstrip()}")
    print()


def show_code(obj):
    print(c(f"    # {os.path.relpath(inspect.getsourcefile(obj), ROOT)}", "gray"))
    for line in textwrap.dedent(inspect.getsource(obj)).rstrip().splitlines():
        print("    " + c(line, "cyan"))
    print()


def _short(v):
    s = repr(v)
    if isinstance(v, int) and len(s) > 40:
        return f"{s[:10]}…{s[-6:]} ({len(s)} basamak)"
    return s


def evaluate(expr, expected):
    """(geçti_mi, beklenen_metni, gerçekleşen_metni, hata_mı)"""
    is_exc = isinstance(expected, type) and issubclass(expected, BaseException)
    if is_exc:
        exp_txt = expected.__name__
    elif isinstance(expected, Check):
        exp_txt = expected.label
    else:
        exp_txt = _short(expected)
    try:
        val = eval(expr, dict(NS))
    except Exception as ex:
        return (is_exc and isinstance(ex, expected)), exp_txt, f"{type(ex).__name__}: {ex}", True
    if is_exc:
        return False, exp_txt, _short(val), False
    if isinstance(expected, Check):
        ok = expected.fn(val)
    elif isinstance(val, float) or isinstance(expected, float):
        ok = math.isclose(val, expected, rel_tol=1e-9, abs_tol=1e-12)
        if ok and repr(val) != exp_txt:
            exp_txt = f"≈ {exp_txt}  (pytest.approx ile yaklaşık eşitlik)"
    else:
        ok = val == expected
    return ok, exp_txt, _short(val), False


# ==============================================================================
# FONKSİYON EKRANI
# ==============================================================================

def function_screen(func):
    methods = test_methods(func["cls"])
    p, s, n = counts(func)
    clear()
    hr()
    print(c(f"  {func['sig']}", "bold", "cyan") + c(f"   ·   {len(func['tests'])} test", "bold"))
    print(c(f"  {p} pozitif · {s} sınır değer · {n} negatif", "gray"))
    hr()

    steps = [
        ("Fonksiyon tanımı ve kaynak kodu", lambda: step_definition(func)),
        (f"Birim test senaryoları - canlı çağrılar ({len(func['tests'])} test)", lambda: step_scenarios(func, methods)),
        (f"Test kodu: {func['cls'].__name__}", lambda: show_code(func["cls"])),
        (f"pytest ile otomatik koşum: {func['cls'].__name__}",
         lambda: run(f"python -m pytest tests/test_math_module.py::{func['cls'].__name__} -v",
                     ["pytest", f"tests/test_math_module.py::{func['cls'].__name__}", "-v", *PYTEST_FLAGS])),
        ("Test türüne göre koşum (pytest etiketleri)", lambda: step_by_marker(func)),
    ]
    for i, (title, fn) in enumerate(steps, 1):
        print()
        print(c(f"  ▶ Adım {i}/{len(steps)} · {title}", "bold", "yellow"))
        if pause("göster"):
            print()
            fn()
        else:
            print(c("    (atlandı)", "gray"))
    wait_menu()


def step_definition(func):
    rows = [("Açıklama", func["desc"]), ("Kabul edilen girdiler", func["inputs"]),
            ("Olası hata durumları", func["errors"])]
    for k, v in rows:
        print(f"    {c(f'{k:<22}', 'gray')} {c(v, 'bold')}")
    print()
    show_source(getattr(math_module, func["name"]))


def step_scenarios(func, methods):
    passed = 0
    for tc, kind, call_list in func["tests"]:
        desc = methods.get(tc, ("",))[0]
        print(f"    {c(tc, 'bold')}  {c(f'[{kind}]', KIND_COLOR[kind])}  {desc}")
        tc_ok = True
        for expr, expected in call_list:
            ok, exp_txt, got, raised = evaluate(expr, expected)
            tc_ok &= ok
            mark = c("✓", "green", "bold") if ok else c("✗", "red", "bold")
            print(f"      {mark} {expr}")
            print(f"          {c('beklenen:', 'gray')}    {exp_txt}")
            print(f"          {c('gerçekleşen:', 'gray')} {c(got, 'red' if raised else 'green')}")
        passed += tc_ok
        print()
    total = len(func["tests"])
    color = "green" if passed == total else "red"
    print("    " + c(f"Sonuç: {passed}/{total} senaryo beklendiği gibi sonuçlandı", color, "bold"))


def step_by_marker(func):
    """Seçili fonksiyonun test sınıfını her tür etiketiyle ayrı ayrı çalıştırır."""
    target = f"tests/test_math_module.py::{func['cls'].__name__}"
    for kind, count in zip((P, S, N), counts(func)):
        mk = MARKER[kind]
        print(c(f"    [{kind}] → beklenen: {count} passed, {len(func['tests']) - count} deselected",
                KIND_COLOR[kind]))
        run(f"python -m pytest {target} -m {mk} -q", ["pytest", target, "-m", mk, "-q", *PYTEST_FLAGS])
        print()
    print(c("    deselected = etiketi eşleşmediği için bu koşumda seçilmeyen test (başarısız değil).", "gray"))


# ==============================================================================
# GENEL EKRANLAR
# ==============================================================================

def screen(title):
    clear()
    hr()
    print(c(f"  {title}", "bold", "cyan"))
    hr()
    print()


def overview_screen():
    screen("PROJE VE MODÜL ÖZETİ")
    bullets(
        "Amaç: bir Python matematik modülünün fonksiyonlarını birim testlerle doğrulamak ve kod kapsamasını ölçmek.",
        "Araçlar: Python 3.12 · pytest 9.1.1 · coverage.py 7.16.2.",
        f"math_module.py → {len(FUNCTIONS)} fonksiyon · tests/test_math_module.py → "
        f"{len(FUNCTIONS)} test sınıfı, {TOTAL_TESTS} test.",
        "Her fonksiyon için üç tür birim test yazıldı: pozitif (normal girdi), sınır değer, "
        "negatif (geçersiz tip / hata durumu).",
        "Her test türüne göre bir pytest etiketi taşır (pozitif / sinir / negatif); "
        "testler türe göre ayrı ayrı çalıştırılabilir.",
    )
    print()
    print(c("    Dosya yapısı", "bold"))
    for path, desc in [
        ("math_module.py", "11 fonksiyon + ortak doğrulama (_validate_number)"),
        ("tests/test_math_module.py", f"Ana birim test paketi ({TOTAL_TESTS} test)"),
        ("tests/conftest.py", "Test türü etiketleri (pytest markers)"),
        ("tests/test_demo_failure.py", "1 başarılı + 1 kasıtlı başarısız test"),
        ("test_matrix.xlsx", "Test ID, girdi, beklenen, gerçekleşen, durum"),
        ("htmlcov/", "coverage.py HTML raporu"),
    ]:
        print(f"      {c(f'{path:<28}', 'cyan')} {desc}")
    if not pause("ortak doğrulamayı göster"):
        return wait_menu()
    print()
    print(c("    Tasarımda karşılaşılan sorun: Python'da bool, int'ten türer", "bold"))
    for e in ("isinstance(True, int)", "True + 5"):
        print("    " + c(">>> ", "gray") + e)
        print("    " + repr(eval(e)))
    print()
    print(c("    Çözüm: tüm fonksiyonların kullandığı ortak tip kontrolü", "bold"))
    show_source(math_module._validate_number)
    wait_menu()


def all_tests_screen():
    screen(f"TÜM BİRİM TEST PAKETİ ({TOTAL_TESTS} TEST)")
    run("python -m pytest tests/test_math_module.py -v",
        ["pytest", "tests/test_math_module.py", "-v", *PYTEST_FLAGS])
    wait_menu()


def marker_screen():
    screen("TEST TÜRÜNE GÖRE KOŞUM (pytest etiketleri)")
    totals = [sum(counts(f)[i] for f in FUNCTIONS) for i in range(3)]
    bullets(
        "Her teste türüne göre bir pytest etiketi (marker) verildi: pozitif, sinir, negatif.",
        "Etiketler tests/conftest.py tarafından, test docstring'indeki türden otomatik atanır; "
        "test dosyası ve 65 testlik paket değişmedi.",
        "-m <etiket> seçeneği yalnızca o etiketi taşıyan testleri çalıştırır.",
    )
    print()
    for i, kind in enumerate((P, S, N), 1):
        print(f"    {c(i, 'cyan', 'bold')}  {c(f'{MARKER[kind]:<9}', KIND_COLOR[kind], 'bold')} "
              f"{c(f'{totals[i - 1]:>2} test', 'bold')}   {kind}")
    print(f"    {c(4, 'cyan', 'bold')}  {'hepsi':<9} sırayla üç tür")

    if pause("etiketlerin nasıl verildiğini göster"):
        print()
        show_code(CF.tur_bul)
        show_code(CF.pytest_collection_modifyitems)

    if AUTO:
        picks, func = [P, S, N], None
    else:
        ans = input(c("\n  Tür (1-4, Enter = 4): ", "bold")).strip() or "4"
        picks = {"1": [P], "2": [S], "3": [N]}.get(ans, [P, S, N])
        fsel = input(c("  Fonksiyon (numara veya ad, Enter = tüm paket): ", "bold")).strip().lower()
        func = next((f for i, f in enumerate(FUNCTIONS, 1) if fsel in (str(i), f["name"])), None) if fsel else None

    target = f"tests/test_math_module.py::{func['cls'].__name__}" if func else "tests/test_math_module.py"
    for kind in picks:
        mk = MARKER[kind]
        print()
        print(c(f"  ▶ {kind} testleri ({mk})", "bold", KIND_COLOR[kind]))
        run(f"python -m pytest {target} -m {mk} -v", ["pytest", target, "-m", mk, "-v", *PYTEST_FLAGS])
    print()
    bullets(
        "passed: seçilen ve geçen test sayısı.",
        "deselected: etiketi eşleşmediği için bu koşumda çalıştırılmayan test; başarısızlık değildir.",
        f"Tüm paket için: {totals[0]} pozitif + {totals[1]} sınır değer + {totals[2]} negatif = {sum(totals)} test.",
    )
    wait_menu()


def coverage_run():
    run("python -m coverage run --branch --source=math_module -m pytest tests/test_math_module.py -q",
        ["coverage", "run", "--branch", "--source=math_module", "-m", "pytest",
         "tests/test_math_module.py", "-q", *PYTEST_FLAGS])


def coverage_screen():
    screen("KOD KAPSAMA (coverage.py · ifade + dal)")
    coverage_run()
    print()
    run("python -m coverage report -m", ["coverage", "report", "-m"])
    print()
    bullets(
        "Stmts / Miss: çalıştırılan ve çalıştırılmayan ifade (satır) sayısı.",
        "Branch / BrPart: koşul dalları ve yalnızca bir yönü denenmiş dallar.",
        "Missing sütunu boş: test edilmemiş satır ya da dal yok.",
    )
    wait_menu()


def html_screen():
    screen("İNTERAKTİF HTML KAPSAMA RAPORU")
    if not Path(ROOT, ".coverage").exists():
        coverage_run()
        print()
    run("python -m coverage html", ["coverage", "html"])
    index = Path(ROOT, "htmlcov", "index.html")
    print(c(f"    {index}", "gray"))
    if not AUTO:
        webbrowser.open(index.as_uri())
        print(c("    Tarayıcıda açıldı → math_module.py'ye tıklayarak satır ve dal kapsamasını gösterin.", "gray"))
    wait_menu()


def failure_demo_screen():
    screen("BAŞARILI VE BAŞARISIZ TEST ÖRNEĞİ (tests/test_demo_failure.py)")
    show_code(TD.test_demo_successful)
    show_code(TD.test_demo_intentional_failure)
    if pause("pytest ile çalıştır"):
        print()
        run("python -m pytest tests/test_demo_failure.py -v",
            ["pytest", "tests/test_demo_failure.py", "-v", *PYTEST_FLAGS])
    if pause("analizi göster"):
        print()
        bullets(
            "multiply(10, 5) = 50 → beklenen değerle aynı, test geçti (PASSED).",
            "add(10, 20) doğru olarak 30 döndürdü; test ise bilerek yanlış bir değer (999) bekliyordu.",
            "pytest uyuşmazlığı AssertionError ile yakaladı ve beklenen ile gerçekleşen değeri ayrı ayrı raporladı.",
            "Bu bir kaynak kod hatası değil, kontrollü bir örnek. Bu dosya ana test paketine ve başarı oranına dahil değildir.",
        )
    wait_menu()


# ==============================================================================
# MENÜ
# ==============================================================================

GENERAL = [
    ("O", "Proje ve modül özeti", overview_screen),
    ("T", f"Tüm birim test paketini çalıştır ({TOTAL_TESTS} test)", all_tests_screen),
    ("E", "Test türüne göre çalıştır (pytest etiketleri)", marker_screen),
    ("K", "Kod kapsama raporu (ifade + dal)", coverage_screen),
    ("H", "HTML kapsama raporunu tarayıcıda aç", html_screen),
    ("D", "Başarılı / başarısız test örneği", failure_demo_screen),
]


def menu():
    clear()
    hr()
    print(c("  PYTHON MATEMATİK MODÜLÜ · BİRİM TEST VE KOD KAPSAMA DEMOSU", "bold", "cyan"))
    print(c("  YMÜ 415 Yazılım Geçerleme ve Sınama", "gray"))
    hr()
    print()
    print(c(f"    {'':<4}{'FONKSİYON':<28}{'Pozitif':>8}{'Sınır':>8}{'Negatif':>9}{'Toplam':>9}", "bold"))
    tp = ts = tn = 0
    for i, f in enumerate(FUNCTIONS, 1):
        p, s, n = counts(f)
        tp, ts, tn = tp + p, ts + s, tn + n
        print(f"    {c(f'{i:>2}', 'cyan', 'bold')}  {f['sig']:<28}{p:>8}{s:>8}{n:>9}{c(f'{p + s + n:>9}', 'bold')}")
    print(c(f"    {'─' * 66}", "gray"))
    print(c(f"    {'':<4}{'TOPLAM':<28}{tp:>8}{ts:>8}{tn:>9}{tp + ts + tn:>9}", "bold"))
    print()
    for key, label, _ in GENERAL:
        print(f"    {c(f'{key:>2}', 'cyan', 'bold')}  {label}")
    print(f"    {c(' Q', 'cyan', 'bold')}  Çıkış")
    print()


def select(choice):
    """Numara, fonksiyon adı veya harf ile seçim → çalıştırılacak ekran."""
    choice = choice.strip().lower()
    if choice.isdigit() and 1 <= int(choice) <= len(FUNCTIONS):
        return lambda: function_screen(FUNCTIONS[int(choice) - 1])
    for f in FUNCTIONS:
        if choice == f["name"]:
            return lambda f=f: function_screen(f)
    for key, _, fn in GENERAL:
        if choice == key.lower():
            return fn
    return None


def self_check():
    """Demodaki senaryoların test dosyasıyla birebir eşleştiğini doğrular."""
    problems = []
    for f in FUNCTIONS:
        file_ids = set(test_methods(f["cls"]))
        demo_ids = {t[0] for t in f["tests"]}
        if file_ids != demo_ids:
            problems.append(f"{f['name']}: test dosyası {sorted(file_ids ^ demo_ids)}")
        for tc, kind, _ in f["tests"]:
            method = test_methods(f["cls"]).get(tc, (None, None))[1]
            if method and CF.tur_bul(method.__doc__) != MARKER[kind]:
                problems.append(f"{tc}: demodaki tür {kind}, etiket {CF.tur_bul(method.__doc__)}")
    return problems


def main():
    global AUTO
    parser = argparse.ArgumentParser(description="Birim test canlı sunum demosu")
    parser.add_argument("--otomatik", action="store_true", help="Tüm ekranları beklemeden çalıştır")
    args = parser.parse_args()
    AUTO = args.otomatik

    problems = self_check()
    if problems:
        print(c("Uyarı: demo senaryoları test dosyasıyla eşleşmiyor:", "red"))
        for p in problems:
            print("  " + p)

    if AUTO:
        for key in ["O"] + [str(i) for i in range(1, len(FUNCTIONS) + 1)] + ["D", "T", "E", "K", "H"]:
            select(key)()
        return

    while True:
        menu()
        try:
            choice = input(c("  Seçiminiz (numara, fonksiyon adı veya harf): ", "bold"))
        except (KeyboardInterrupt, EOFError):
            break
        if choice.strip().lower() == "q":
            break
        action = select(choice)
        if action is None:
            continue
        try:
            action()
        except BackToMenu:
            pass
        except KeyboardInterrupt:
            pass
    print(c("\n  Demo sonlandırıldı.", "gray"))


if __name__ == "__main__":
    main()

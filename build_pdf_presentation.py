"""Generuje PDF prezentacji dla projektu MZSI – DEKA Furniture."""
from reportlab.lib.pagesizes import landscape, A4
from reportlab.lib import colors
from reportlab.lib.units import cm, mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
import os

PAGE = landscape(A4)
W, H = PAGE
M = 1.8 * cm  # margin

# ── Kolory ───────────────────────────────────────────────────────────────────
NAVY   = colors.HexColor("#1F3864")
BLUE   = colors.HexColor("#2E74B5")
LGRAY  = colors.HexColor("#F2F2F2")
WHITE  = colors.white
BLACK  = colors.black
GREEN  = colors.HexColor("#378648")
ORANGE = colors.HexColor("#ED7D31")
LBLUE  = colors.HexColor("#BDD7EE")
DBGR   = colors.HexColor("#172A50")
MBGR   = colors.HexColor("#2E4D7A")

# ── Helper: draw_slide_bg ─────────────────────────────────────────────────────
def slide_base(c, title_text, title_bg=NAVY, text_bg=LGRAY):
    c.setFillColor(text_bg)
    c.rect(0, 0, W, H, fill=1, stroke=0)
    c.setFillColor(title_bg)
    c.rect(0, H - 2.2*cm, W, 2.2*cm, fill=1, stroke=0)
    c.setFillColor(WHITE)
    c.setFont("Helvetica-Bold", 18)
    c.drawString(M, H - 1.6*cm, title_text)

def draw_rect(c, x, y, w, h, fill_color, stroke=False):
    c.setFillColor(fill_color)
    c.rect(x, y, w, h, fill=1, stroke=1 if stroke else 0)

def draw_text(c, text, x, y, size=12, bold=False, color=BLACK, align="left", max_width=None):
    c.setFillColor(color)
    font = "Helvetica-Bold" if bold else "Helvetica"
    c.setFont(font, size)
    if align == "center" and max_width:
        c.drawCentredString(x + max_width/2, y, text)
    elif align == "right" and max_width:
        c.drawRightString(x + max_width, y, text)
    else:
        c.drawString(x, y, text)

def draw_wrapped(c, text, x, y, max_width, size=12, bold=False, color=BLACK, line_height=None):
    if line_height is None:
        line_height = size * 1.5
    c.setFillColor(color)
    font = "Helvetica-Bold" if bold else "Helvetica"
    c.setFont(font, size)
    words = text.split()
    lines = []
    current = ""
    for word in words:
        test = (current + " " + word).strip()
        if c.stringWidth(test, font, size) <= max_width:
            current = test
        else:
            if current:
                lines.append(current)
            current = word
    if current:
        lines.append(current)
    cur_y = y
    for line in lines:
        c.drawString(x, cur_y, line)
        cur_y -= line_height
    return cur_y  # return end y

def multiline(c, lines_data, x, y, size=12, line_height=None, default_color=BLACK):
    if line_height is None:
        line_height = size * 1.55
    cur_y = y
    for item in lines_data:
        if isinstance(item, tuple):
            text, bold, col, sz = item
        else:
            text, bold, col, sz = item, False, default_color, size
        c.setFillColor(col)
        font = "Helvetica-Bold" if bold else "Helvetica"
        c.setFont(font, sz)
        c.drawString(x, cur_y, text)
        cur_y -= sz * 1.55
    return cur_y

OUTPUT = "/home/user/kacper/prezentacja_deka.pdf"
c = canvas.Canvas(OUTPUT, pagesize=PAGE)
c.setTitle("DEKA Furniture – Projekt AI | MZSI")

# ══════════════════════════════════════════════════════════════════════════════
# SLAJD 1 – TYTUŁ
# ══════════════════════════════════════════════════════════════════════════════
c.setFillColor(NAVY)
c.rect(0, 0, W, H, fill=1, stroke=0)

# dolny pasek
c.setFillColor(BLUE)
c.rect(0, 0, W, 1.8*cm, fill=1, stroke=0)

c.setFillColor(WHITE)
c.setFont("Helvetica-Bold", 34)
c.drawCentredString(W/2, H - 5*cm, "DEKA Furniture – Projekt AI")

c.setFillColor(LBLUE)
c.setFont("Helvetica", 20)
c.drawCentredString(W/2, H - 6.8*cm, "Optymalizacja rozkroju tkanin i pianki")
c.drawCentredString(W/2, H - 7.8*cm, "z wykorzystaniem sztucznej inteligencji")

c.setFillColor(WHITE)
c.setFont("Helvetica", 12)
c.drawCentredString(W/2, 0.8*cm, "Metody zarządzania sztuczną inteligencją  |  2026")
c.showPage()

# ══════════════════════════════════════════════════════════════════════════════
# SLAJD 2 – CHARAKTERYSTYKA FIRMY
# ══════════════════════════════════════════════════════════════════════════════
slide_base(c, "1. Charakterystyka firmy – DEKA Furniture")

mid = W/2
bx, by, bw, bh = M, 1.5*cm, mid - M - 0.4*cm, H - 4.0*cm

# lewy box
draw_rect(c, bx, by, bw, bh, WHITE, stroke=True)
c.setFillColor(WHITE)
lx, ly = bx + 0.4*cm, by + bh - 0.6*cm

lines_l = [
    ("Branża i produkt", True, NAVY, 13),
    ("Meble tapicerowane: sofy, narozniki,", False, BLACK, 11),
    ("fotele, lozka – produkcja na zamowienie", False, BLACK, 11),
    ("", False, BLACK, 5),
    ("Skala dzialalnosci", True, NAVY, 13),
    ("~220 pracownikow", False, BLACK, 11),
    ("Zakład produkcyjny w Polsce", False, BLACK, 11),
    ("Roczny przychod: ~45 mln zl", False, BLACK, 11),
    ("", False, BLACK, 5),
    ("Klienci", True, NAVY, 13),
    ("B2B: sieci meblowe PL, DE, CZ, Skandynawia", False, BLACK, 11),
    ("B2C: sklep online (konfiguracja na zamowienie)", False, BLACK, 11),
    ("Eksport: ~55% przychodow", False, BLACK, 11),
]
multiline(c, lines_l, lx, ly, size=11)

# prawy box
rx = mid + 0.4*cm
draw_rect(c, rx, by, bw, bh, WHITE, stroke=True)
rl_x, rl_y = rx + 0.4*cm, by + bh - 0.6*cm

lines_r = [
    ("Kluczowe procesy produkcyjne", True, NAVY, 13),
    ("1. Rozkroj tkanin obiciowych i pianki", False, BLACK, 11),
    ("2. Szycie i tapicerowanie elementow", False, BLACK, 11),
    ("3. Montaz i kontrola jakosci", False, BLACK, 11),
    ("4. Pakowanie i logistyka wysylkowa", False, BLACK, 11),
    ("", False, BLACK, 5),
    ("Glowne problemy operacyjne", True, NAVY, 13),
    ("  ~20% odpadu tkaniny przy recznym rozkroju", False, ORANGE, 11),
    ("  Wycena zamowien: 3-5 dni roboczych", False, ORANGE, 11),
    ("  Nieplanowane awarie maszyn krojczych", False, ORANGE, 11),
    ("  Brak prognozowania popytu na materialy", False, ORANGE, 11),
]
multiline(c, lines_r, rl_x, rl_y, size=11)
c.showPage()

# ══════════════════════════════════════════════════════════════════════════════
# SLAJD 3 – OBSZARY AI
# ══════════════════════════════════════════════════════════════════════════════
slide_base(c, "2. Mozliwe obszary wykorzystania AI w DEKA Furniture")

cards = [
    (BLUE,   "Optymalizacja rozkroju tkanin",
     "Algorytmy nesting minimalizuja odpad",
     "materiałowy – dopasowuja ksztalty",
     "elementow do dostepnych rolek tkaniny.",
     "Redukcja odpadu: 20% → <12%",
     "Oszczednosc ~120-200 tys. zl/rok"),
    (ORANGE, "Automatyczna wycena zamowien",
     "Model ML wylicza cene na podstawie",
     "parametrow: wymiary, tkanina, termin",
     "dostawy – bez recznych kalkulacji.",
     "Wycena w minutach (z 3-5 dni)",
     "Wieksza zdolnosc obslugi zapytan"),
    (colors.HexColor("#703090"), "Predykcja awarii maszyn (PdM)",
     "AI analizuje dane z czujnikow maszyn",
     "krojczych i przewiduje awarie przed",
     "ich wystąpieniem.",
     "Redukcja przestojow o 30-40%",
     "Nizsze koszty napraw awaryjnych"),
]

card_w = (W - 2*M - 2*0.3*cm) / 3
card_h = H - 4.2*cm
card_y = 1.3*cm

for i, (col, title, l1, l2, l3, b1, b2) in enumerate(cards):
    cx = M + i * (card_w + 0.3*cm)
    draw_rect(c, cx, card_y, card_w, card_h, WHITE, stroke=True)
    draw_rect(c, cx, card_y + card_h - 1.2*cm, card_w, 1.2*cm, col)
    c.setFillColor(WHITE)
    c.setFont("Helvetica-Bold", 12)
    c.drawCentredString(cx + card_w/2, card_y + card_h - 0.85*cm, title)

    c.setFillColor(BLACK)
    c.setFont("Helvetica", 10)
    for j, line in enumerate([l1, l2, l3]):
        c.drawString(cx + 0.3*cm, card_y + card_h - 2.0*cm - j*0.5*cm, line)

    draw_rect(c, cx, card_y, card_w, 1.9*cm, colors.HexColor("#E2EFDA"))
    c.setFillColor(GREEN)
    c.setFont("Helvetica-Bold", 10)
    c.drawString(cx + 0.3*cm, card_y + 1.55*cm, "Korzysci:")
    c.setFont("Helvetica-Bold", 10)
    c.drawString(cx + 0.3*cm, card_y + 1.05*cm, b1)
    c.drawString(cx + 0.3*cm, card_y + 0.55*cm, b2)

c.showPage()

# ══════════════════════════════════════════════════════════════════════════════
# SLAJD 4 – PRIORYTET
# ══════════════════════════════════════════════════════════════════════════════
slide_base(c, "3. Wybrany priorytet wdrozenia")

draw_rect(c, M, H - 3.8*cm, W - 2*M, 1.2*cm, BLUE)
c.setFillColor(WHITE)
c.setFont("Helvetica-Bold", 14)
c.drawCentredString(W/2, H - 3.25*cm, "PRIORYTET: Optymalizacja rozkroju tkanin i pianki z wykorzystaniem AI")

reasons = [
    ("Dlaczego właśnie to?",
     ["Tkanina i pianka = 40-50% kosztu wyrobu gotowego",
      "Redukcja odpadu 20%→12% = ~100 tys. zl oszczednosci rocznie",
      "Efekty mierzalne juz od 1. miesiaca dzialania systemu"]),
    ("Czas i koszt wdrozenia",
     ["Czas wdrozenia: 2-4 miesiace",
      "Koszt: ~25-40 tys. zl (licencja + wdrozenie)",
      "ROI ponizej 12 miesiecy"]),
    ("Dlaczego nie inne opcje?",
     ["Predykcja awarii - wymaga montazu czujnikow IoT (wyzszy koszt)",
      "Automatyczna wycena - wymaga duzej historii danych",
      "Rozkroj - dziala na istniejacych danych od 1. dnia"]),
]

for i, (heading, bullets) in enumerate(reasons):
    ry = H - 5.4*cm - i * 1.9*cm
    draw_rect(c, M, ry - 1.4*cm, 3.5*cm, 1.5*cm, NAVY)
    c.setFillColor(WHITE)
    c.setFont("Helvetica-Bold", 11)
    c.drawCentredString(M + 1.75*cm, ry - 0.55*cm, heading[:18])
    if len(heading) > 18:
        c.drawCentredString(M + 1.75*cm, ry - 0.95*cm, heading[18:])
    draw_rect(c, M + 3.7*cm, ry - 1.4*cm, W - 2*M - 3.7*cm, 1.5*cm, WHITE, stroke=True)
    c.setFillColor(BLACK)
    c.setFont("Helvetica", 11)
    for j, b in enumerate(bullets):
        c.drawString(M + 4.1*cm, ry - 0.5*cm - j*0.45*cm, "• " + b)

c.showPage()

# ══════════════════════════════════════════════════════════════════════════════
# SLAJD 5 – PRZYPADEK UZYCIA
# ══════════════════════════════════════════════════════════════════════════════
slide_base(c, "4. Opis przypadku uzycia AI – jak to dziala?")

flow = [
    (BLUE,   "WEJSCIE",
     ["Lista zamowien", "(wymiary elementow)", "", "Dostepne rolki", "tkaniny (szer., dl., wzor)"]),
    (NAVY,   "AI / MODEL",
     ["Algorytm nesting", "optymalizuje ulozenie", "wzorow na rolce", "(minimalizacja odpadu)"]),
    (GREEN,  "WYJSCIE",
     ["Plan rozkroju", "(mapa ciecia CNC)", "", "Raport zuzycia", "materialow"]),
    (ORANGE, "KORZYSCI",
     ["Odpad: 20% → <12%", "Czas: 2-4h → 30 min", "Oszczednosc ~100k zl"]),
]

fw = (W - 2*M - 3*0.5*cm) / 4
fh = H - 4.5*cm
fy = 1.8*cm

for i, (col, label, body) in enumerate(flow):
    fx = M + i * (fw + 0.5*cm)
    draw_rect(c, fx, fy, fw, fh, WHITE, stroke=True)
    draw_rect(c, fx, fy + fh - 1.1*cm, fw, 1.1*cm, col)
    c.setFillColor(WHITE)
    c.setFont("Helvetica-Bold", 13)
    c.drawCentredString(fx + fw/2, fy + fh - 0.75*cm, label)
    c.setFillColor(BLACK)
    c.setFont("Helvetica", 11)
    for j, line in enumerate(body):
        c.drawString(fx + 0.3*cm, fy + fh - 1.8*cm - j*0.52*cm, line)
    if i < 3:
        c.setFillColor(NAVY)
        c.setFont("Helvetica-Bold", 18)
        c.drawString(fx + fw + 0.1*cm, fy + fh/2, "→")

draw_rect(c, M, 0.3*cm, W - 2*M, 1.0*cm, colors.HexColor("#FFF2CC"))
c.setFillColor(ORANGE)
c.setFont("Helvetica-Bold", 10)
c.drawCentredString(W/2, 0.75*cm,
    "Ryzyko: opor pracownikow  |  bledy w danych wejsciowych  |  lock-in dostawcy oprogramowania")
c.showPage()

# ══════════════════════════════════════════════════════════════════════════════
# SLAJD 6 – PLAN WDROZENIA
# ══════════════════════════════════════════════════════════════════════════════
slide_base(c, "5. Wstepny plan wdrozenia")

stages = [
    (BLUE,   "Etap 1\n(mies. 1-2)",
     ["Audyt i przygotowanie",
      "• Inwentaryzacja danych hist. zamowien",
      "• Digitalizacja wzorow elementow (CAD)",
      "• Wybor i zakup oprogramowania",
      "  (budzet ~25-40 tys. zl)"]),
    (colors.HexColor("#20609A"), "Etap 2\n(mies. 2-3)",
     ["Pilotaz",
      "• Wdrozenie na 1 produkcie",
      "  (naroznik 3-osobowy)",
      "• Szkolenie planisty",
      "• Weryfikacja wynikow"]),
    (NAVY,   "Etap 3\n(mies. 3-4)",
     ["Pelne wdrozenie",
      "• Rozszerzenie na caly asortyment",
      "• Integracja z maszyna krojcza",
      "  i systemem ERP",
      "• Dokumentacja i procedury"]),
    (GREEN,  "Etap 4\n(od mies. 5)",
     ["Monitorowanie KPI",
      "• Miesieczny pomiar % odpadu",
      "• Porownanie kosztu mat./produkt",
      "• Optymalizacja modelu AI"]),
]

sw = (W - 2*M - 3*0.4*cm) / 4
sh = H - 4.3*cm
sy = 1.6*cm

for i, (col, label, body) in enumerate(stages):
    sx = M + i * (sw + 0.4*cm)
    draw_rect(c, sx, sy, sw, sh, WHITE, stroke=True)
    draw_rect(c, sx, sy + sh - 1.3*cm, sw, 1.3*cm, col)
    c.setFillColor(WHITE)
    c.setFont("Helvetica-Bold", 12)
    lines = label.split("\n")
    c.drawCentredString(sx + sw/2, sy + sh - 0.75*cm, lines[0])
    if len(lines) > 1:
        c.setFont("Helvetica", 10)
        c.drawCentredString(sx + sw/2, sy + sh - 1.1*cm, lines[1])
    c.setFillColor(BLACK)
    for j, line in enumerate(body):
        bold = j == 0
        c.setFont("Helvetica-Bold" if bold else "Helvetica", 10 if bold else 10)
        c.setFillColor(NAVY if bold else BLACK)
        c.drawString(sx + 0.3*cm, sy + sh - 1.7*cm - j*0.52*cm, line)

c.showPage()

# ══════════════════════════════════════════════════════════════════════════════
# SLAJD 7 – MIERNIKI SUKCESU
# ══════════════════════════════════════════════════════════════════════════════
c.setFillColor(NAVY)
c.rect(0, 0, W, H, fill=1, stroke=0)
c.setFillColor(BLUE)
c.rect(0, H - 2.2*cm, W, 2.2*cm, fill=1, stroke=0)
c.setFillColor(WHITE)
c.setFont("Helvetica-Bold", 18)
c.drawString(M, H - 1.6*cm, "6. Mierniki sukcesu i podsumowanie")

kpis = [
    ("Odpad materiałowy",         "20%  →  ≤ 12%"),
    ("Czas planowania rozkroju",  "2-4 h  →  ≤ 30 min"),
    ("Oszczednosc kosztow mat.",  "≥ 80 tys. zl / rok"),
    ("ROI wdrozenia",             "< 12 miesiecy"),
]

kw = (W - 2*M - 0.5*cm) / 2
kh = 2.4*cm

for i, (label, value) in enumerate(kpis):
    kx = M + (i % 2) * (kw + 0.5*cm)
    ky = H - 4.0*cm - (i // 2) * (kh + 0.4*cm)
    draw_rect(c, kx, ky, kw, kh, MBGR)
    c.setFillColor(LBLUE)
    c.setFont("Helvetica", 12)
    c.drawString(kx + 0.4*cm, ky + kh - 0.75*cm, label)
    c.setFillColor(GREEN)
    c.setFont("Helvetica-Bold", 22)
    c.drawString(kx + 0.4*cm, ky + 0.45*cm, value)

draw_rect(c, M, 0.4*cm, W - 2*M, 1.6*cm, DBGR)
c.setFillColor(WHITE)
c.setFont("Helvetica-Oblique", 12)
c.drawCentredString(W/2, 1.35*cm,
    "DEKA Furniture moze osiagnac wymierna przewage kosztowa dzieki AI")
c.drawCentredString(W/2, 0.85*cm,
    "bez zmian w linii produkcyjnej, w krotkim czasie i przy niskim ryzyku.")
c.showPage()

c.save()
print("Saved:", OUTPUT)

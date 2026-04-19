"""Generuje prezentację PowerPoint dla projektu MZSI – DEKA Furniture."""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

# ── Paleta kolorów ──────────────────────────────────────────────────────────
NAVY   = RGBColor(0x1F, 0x38, 0x64)   # ciemny granat
BLUE   = RGBColor(0x2E, 0x74, 0xB5)   # niebieski akcent
LGRAY  = RGBColor(0xF2, 0xF2, 0xF2)   # jasne tło
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
BLACK  = RGBColor(0x00, 0x00, 0x00)
GREEN  = RGBColor(0x37, 0x86, 0x48)
ORANGE = RGBColor(0xED, 0x7D, 0x31)

W = Inches(13.33)   # szerokość slajdu widescreen 16:9
H = Inches(7.5)

def prs_new():
    prs = Presentation()
    prs.slide_width  = W
    prs.slide_height = H
    return prs

def blank_slide(prs):
    blank = prs.slide_layouts[6]  # blank
    return prs.slides.add_slide(blank)

def bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_rect(slide, x, y, w, h, color, alpha=None):
    shape = slide.shapes.add_shape(1, x, y, w, h)  # MSO_SHAPE.RECTANGLE=1
    shape.line.fill.background()
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    return shape

def add_text(slide, text, x, y, w, h, size=18, bold=False, color=WHITE,
             align=PP_ALIGN.LEFT, wrap=True, italic=False):
    txb = slide.shapes.add_textbox(x, y, w, h)
    tf  = txb.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size  = Pt(size)
    run.font.bold  = bold
    run.font.color.rgb = color
    run.font.italic = italic
    return txb

def add_para(tf, text, size=16, bold=False, color=BLACK, align=PP_ALIGN.LEFT,
             space_before=6, italic=False, bullet=False):
    from pptx.util import Pt as _Pt
    from pptx.oxml.ns import qn
    import lxml.etree as etree
    p = tf.add_paragraph()
    p.alignment = align
    p.space_before = Pt(space_before)
    run = p.add_run()
    run.text = text
    run.font.size  = _Pt(size)
    run.font.bold  = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return p

def textbox_multiline(slide, lines, x, y, w, h, size=16, color=BLACK,
                      bold_first=False, line_space=6):
    txb = slide.shapes.add_textbox(x, y, w, h)
    tf  = txb.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.space_before = Pt(line_space)
        run = p.add_run()
        run.text = line
        run.font.size  = Pt(size)
        run.font.bold  = (bold_first and i == 0)
        run.font.color.rgb = color
    return txb

# ─────────────────────────────────────────────────────────────────────────────
prs = prs_new()

# ══════════════════════════════════════════════════════════════════════════════
# SLAJD 1 – TYTUŁ
# ══════════════════════════════════════════════════════════════════════════════
s = blank_slide(prs)
bg(s, NAVY)

# pasek dekoracyjny
add_rect(s, 0, H - Inches(0.9), W, Inches(0.9), BLUE)

# tytuł główny
add_text(s, "DEKA Furniture – Projekt AI",
         Inches(0.8), Inches(1.5), Inches(11.5), Inches(1.2),
         size=38, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_text(s, "Optymalizacja rozkroju tkanin i pianki\nz wykorzystaniem sztucznej inteligencji",
         Inches(0.8), Inches(2.9), Inches(11.5), Inches(1.4),
         size=24, bold=False, color=RGBColor(0xBD, 0xD7, 0xEE),
         align=PP_ALIGN.CENTER)

add_text(s, "Metody zarządzania sztuczną inteligencją  |  2026",
         Inches(0.8), H - Inches(0.75), Inches(11.5), Inches(0.5),
         size=13, color=WHITE, align=PP_ALIGN.CENTER)

# ══════════════════════════════════════════════════════════════════════════════
# SLAJD 2 – CHARAKTERYSTYKA FIRMY
# ══════════════════════════════════════════════════════════════════════════════
s = blank_slide(prs)
bg(s, LGRAY)

# nagłówek
add_rect(s, 0, 0, W, Inches(1.1), NAVY)
add_text(s, "1. Charakterystyka firmy – DEKA Furniture",
         Inches(0.4), Inches(0.15), Inches(12), Inches(0.8),
         size=22, bold=True, color=WHITE)

# lewy blok
add_rect(s, Inches(0.4), Inches(1.3), Inches(5.8), Inches(5.5), WHITE)
txb = slide_txb = s.shapes.add_textbox(Inches(0.55), Inches(1.4), Inches(5.5), Inches(5.2))
tf = txb.text_frame; tf.word_wrap = True
lines_l = [
    ("Branża i produkt", True, NAVY, 15),
    ("Meble tapicerowane: sofy, narożniki, fotele,", False, BLACK, 13),
    ("łóżka tapicerowane – na zamówienie", False, BLACK, 13),
    ("", False, BLACK, 8),
    ("Skala działalności", True, NAVY, 15),
    ("~220 pracowników", False, BLACK, 13),
    ("Zakład produkcyjny w Polsce", False, BLACK, 13),
    ("Roczny przychód: ~45 mln zł", False, BLACK, 13),
    ("", False, BLACK, 8),
    ("Klienci", True, NAVY, 15),
    ("B2B: sieci meblowe PL, DE, CZ, Skandynawia", False, BLACK, 13),
    ("B2C: sklep online (konfiguracja na zamówienie)", False, BLACK, 13),
    ("Eksport: ~55% przychodów", False, BLACK, 13),
]
for i, (txt, bold, col, sz) in enumerate(lines_l):
    p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
    p.space_before = Pt(3)
    r = p.add_run(); r.text = txt
    r.font.size = Pt(sz); r.font.bold = bold; r.font.color.rgb = col

# prawy blok
add_rect(s, Inches(6.55), Inches(1.3), Inches(6.3), Inches(5.5), WHITE)
txb2 = s.shapes.add_textbox(Inches(6.7), Inches(1.4), Inches(6.0), Inches(5.2))
tf2 = txb2.text_frame; tf2.word_wrap = True
lines_r = [
    ("Kluczowe procesy produkcyjne", True, NAVY, 15),
    ("1.  Rozkrój tkanin obiciowych i pianki", False, BLACK, 13),
    ("2.  Szycie i tapicerowanie elementów", False, BLACK, 13),
    ("3.  Montaż i kontrola jakości", False, BLACK, 13),
    ("4.  Pakowanie i logistyka wysyłkowa", False, BLACK, 13),
    ("", False, BLACK, 8),
    ("Główne problemy operacyjne", True, NAVY, 15),
    ("⚠  ~20% odpadu tkaniny przy ręcznym rozkroju", False, ORANGE, 13),
    ("⚠  Wycena zamówień: 3–5 dni roboczych", False, ORANGE, 13),
    ("⚠  Nieplanowane awarie maszyn krojczych", False, ORANGE, 13),
    ("⚠  Brak prognozowania popytu na materiały", False, ORANGE, 13),
]
for i, (txt, bold, col, sz) in enumerate(lines_r):
    p = tf2.paragraphs[0] if i == 0 else tf2.add_paragraph()
    p.space_before = Pt(3)
    r = p.add_run(); r.text = txt
    r.font.size = Pt(sz); r.font.bold = bold; r.font.color.rgb = col

# ══════════════════════════════════════════════════════════════════════════════
# SLAJD 3 – OBSZARY ZASTOSOWAŃ AI
# ══════════════════════════════════════════════════════════════════════════════
s = blank_slide(prs)
bg(s, LGRAY)

add_rect(s, 0, 0, W, Inches(1.1), NAVY)
add_text(s, "2. Możliwe obszary wykorzystania AI w DEKA Furniture",
         Inches(0.4), Inches(0.15), Inches(12.5), Inches(0.8),
         size=22, bold=True, color=WHITE)

cards = [
    ("🔹 Optymalizacja rozkroju tkanin", BLUE,
     "Algorytmy nesting minimalizują odpad\nmateriałowy przy krojeniu tkanin i pianki",
     "Redukcja odpadu z 20% → <12%\nOszczędność ~120–200 tys. zł/rok", GREEN),
    ("🔸 Automatyczna wycena zamówień", ORANGE,
     "Model ML wylicza cenę na podstawie\nparametrów: wymiary, tkanina, termin",
     "Wycena w minutach zamiast 3–5 dni\nWiększa zdolność obsługi zapytań", GREEN),
    ("🔺 Predykcja awarii maszyn (PdM)", RGBColor(0x70,0x30,0xA0),
     "AI analizuje dane z czujników maszyn\ni przewiduje awarie przed ich wystąpieniem",
     "Redukcja przestojów o 30–40%\nNiższe koszty napraw awaryjnych", GREEN),
]

for i, (title, hcol, desc, benefit, bcol) in enumerate(cards):
    x = Inches(0.4 + i * 4.3)
    add_rect(s, x, Inches(1.25), Inches(4.1), Inches(5.8), WHITE)
    add_rect(s, x, Inches(1.25), Inches(4.1), Inches(0.65), hcol)
    add_text(s, title, x + Inches(0.1), Inches(1.28), Inches(3.9), Inches(0.6),
             size=13, bold=True, color=WHITE)
    txb = s.shapes.add_textbox(x + Inches(0.15), Inches(2.05), Inches(3.8), Inches(2.6))
    tf = txb.text_frame; tf.word_wrap = True
    r = tf.paragraphs[0].add_run()
    r.text = desc; r.font.size = Pt(13); r.font.color.rgb = BLACK

    add_rect(s, x, Inches(4.75), Inches(4.1), Inches(2.1), RGBColor(0xE2,0xEF,0xDA))
    add_text(s, "Korzyść:", x + Inches(0.15), Inches(4.8), Inches(3.8), Inches(0.35),
             size=12, bold=True, color=GREEN)
    txb2 = s.shapes.add_textbox(x + Inches(0.15), Inches(5.15), Inches(3.8), Inches(1.5))
    tf2 = txb2.text_frame; tf2.word_wrap = True
    r2 = tf2.paragraphs[0].add_run()
    r2.text = benefit; r2.font.size = Pt(12); r2.font.color.rgb = GREEN; r2.font.bold = True

# ══════════════════════════════════════════════════════════════════════════════
# SLAJD 4 – WYBRANY PRIORYTET
# ══════════════════════════════════════════════════════════════════════════════
s = blank_slide(prs)
bg(s, LGRAY)

add_rect(s, 0, 0, W, Inches(1.1), NAVY)
add_text(s, "3. Wybrany priorytet wdrożenia",
         Inches(0.4), Inches(0.15), Inches(12), Inches(0.8),
         size=22, bold=True, color=WHITE)

add_rect(s, Inches(0.4), Inches(1.2), Inches(12.5), Inches(0.7), BLUE)
add_text(s, "PRIORYTET: Optymalizacja rozkroju tkanin i pianki z wykorzystaniem AI",
         Inches(0.55), Inches(1.25), Inches(12.2), Inches(0.6),
         size=17, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

reasons = [
    ("Dlaczego właśnie to?",
     "Tkanina i pianka = 40–50% kosztu wyrobu gotowego\n"
     "Redukcja odpadu z 20% → 12% = ~100 tys. zł oszczędności rocznie\n"
     "Efekty mierzalne już od 1. miesiąca działania"),
    ("Czas i koszt wdrożenia",
     "Czas wdrożenia: 2–4 miesiące\n"
     "Koszt: ~25–40 tys. zł (licencja + wdrożenie)\n"
     "ROI poniżej 12 miesięcy"),
    ("Dlaczego nie inne opcje?",
     "Predykcja awarii → wymaga montażu czujników IoT (wyższy koszt)\n"
     "Automatyczna wycena → wymaga dużej historii danych (długi czas przygotowania)\n"
     "Rozkrój → działa na istniejących danych od 1. dnia"),
]

for i, (heading, body) in enumerate(reasons):
    y = Inches(2.1 + i * 1.65)
    add_rect(s, Inches(0.4), y, Inches(2.4), Inches(1.45), NAVY)
    add_text(s, heading, Inches(0.5), y + Inches(0.05), Inches(2.2), Inches(1.35),
             size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_rect(s, Inches(2.85), y, Inches(10.1), Inches(1.45), WHITE)
    txb = s.shapes.add_textbox(Inches(3.0), y + Inches(0.05), Inches(9.8), Inches(1.35))
    tf = txb.text_frame; tf.word_wrap = True
    r = tf.paragraphs[0].add_run()
    r.text = body; r.font.size = Pt(13); r.font.color.rgb = BLACK

# ══════════════════════════════════════════════════════════════════════════════
# SLAJD 5 – OPIS PRZYPADKU UŻYCIA AI
# ══════════════════════════════════════════════════════════════════════════════
s = blank_slide(prs)
bg(s, LGRAY)

add_rect(s, 0, 0, W, Inches(1.1), NAVY)
add_text(s, "4. Opis przypadku użycia AI – jak to działa?",
         Inches(0.4), Inches(0.15), Inches(12), Inches(0.8),
         size=22, bold=True, color=WHITE)

flow = [
    (BLUE,   "WEJŚCIE",   "Lista zamówień\n(wymiary elementów)\n\nDostępne rolki tkaniny\n(szer., dł., wzór)"),
    (NAVY,   "AI / MODEL", "Algorytm nesting\noptymalizuje ułożenie\nwzorów na rolce\n(min. odpad)"),
    (GREEN,  "WYJŚCIE",   "Plan rozkroju\n(mapa cięcia CNC)\n\nRaport zużycia\nmateriałów"),
    (ORANGE, "KORZYŚĆ",   "Odpad: 20% → <12%\nCzas planowania:\n2–4 h → 30 min\nOszczędność ~100k zł"),
]

for i, (col, label, body) in enumerate(flow):
    x = Inches(0.4 + i * 3.2)
    add_rect(s, x, Inches(1.25), Inches(3.0), Inches(5.8), WHITE)
    add_rect(s, x, Inches(1.25), Inches(3.0), Inches(0.6), col)
    add_text(s, label, x + Inches(0.05), Inches(1.27), Inches(2.9), Inches(0.55),
             size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    txb = s.shapes.add_textbox(x + Inches(0.15), Inches(2.0), Inches(2.75), Inches(4.8))
    tf = txb.text_frame; tf.word_wrap = True
    r = tf.paragraphs[0].add_run()
    r.text = body; r.font.size = Pt(13); r.font.color.rgb = BLACK
    if i < 3:
        add_text(s, "→", Inches(3.25 + i * 3.2), Inches(3.6), Inches(0.25), Inches(0.6),
                 size=22, bold=True, color=NAVY, align=PP_ALIGN.CENTER)

# blok ryzyka
add_rect(s, Inches(0.4), Inches(7.0), Inches(12.5), Inches(0.35), RGBColor(0xFF,0xF2,0xCC))
add_text(s, "⚠ Ryzyko: opór pracowników  |  błędy w danych wejściowych  |  lock-in dostawcy oprogramowania",
         Inches(0.55), Inches(7.02), Inches(12.2), Inches(0.32),
         size=11, color=ORANGE, align=PP_ALIGN.CENTER, bold=True)

# ══════════════════════════════════════════════════════════════════════════════
# SLAJD 6 – PLAN WDROŻENIA
# ══════════════════════════════════════════════════════════════════════════════
s = blank_slide(prs)
bg(s, LGRAY)

add_rect(s, 0, 0, W, Inches(1.1), NAVY)
add_text(s, "5. Wstępny plan wdrożenia",
         Inches(0.4), Inches(0.15), Inches(12), Inches(0.8),
         size=22, bold=True, color=WHITE)

stages = [
    ("Etap 1\n(mies. 1–2)", BLUE,
     "Audyt i przygotowanie\n• Inwentaryzacja danych historycznych zamówień\n"
     "• Digitalizacja wzorów elementów tapicerskich (CAD)\n"
     "• Wybór i zakup oprogramowania (budżet ~25–40 tys. zł)"),
    ("Etap 2\n(mies. 2–3)", RGBColor(0x20,0x60,0xA0),
     "Pilotaż\n• Wdrożenie na 1 produkcie (narożnik 3-osobowy)\n"
     "• Szkolenie planisty i kierownika produkcji\n"
     "• Weryfikacja wyników vs. ręczny rozkrój"),
    ("Etap 3\n(mies. 3–4)", NAVY,
     "Pełne wdrożenie\n• Rozszerzenie na cały asortyment\n"
     "• Integracja z maszyną krojczą i systemem ERP\n"
     "• Dokumentacja i procedury"),
    ("Etap 4\n(od mies. 5)", GREEN,
     "Monitorowanie KPI\n• Miesięczny pomiar % odpadu tkaniny\n"
     "• Porównanie kosztu materiałów/produkt\n"
     "• Optymalizacja parametrów modelu AI"),
]

for i, (label, col, body) in enumerate(stages):
    x = Inches(0.35 + i * 3.2)
    add_rect(s, x, Inches(1.25), Inches(3.05), Inches(5.9), WHITE)
    add_rect(s, x, Inches(1.25), Inches(3.05), Inches(0.8), col)
    add_text(s, label, x + Inches(0.05), Inches(1.27), Inches(2.9), Inches(0.75),
             size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    txb = s.shapes.add_textbox(x + Inches(0.15), Inches(2.15), Inches(2.75), Inches(4.8))
    tf = txb.text_frame; tf.word_wrap = True
    r = tf.paragraphs[0].add_run()
    r.text = body; r.font.size = Pt(12); r.font.color.rgb = BLACK

# ══════════════════════════════════════════════════════════════════════════════
# SLAJD 7 – MIERNIKI SUKCESU / PODSUMOWANIE
# ══════════════════════════════════════════════════════════════════════════════
s = blank_slide(prs)
bg(s, NAVY)

add_rect(s, 0, 0, W, Inches(1.1), BLUE)
add_text(s, "6. Mierniki sukcesu i podsumowanie",
         Inches(0.4), Inches(0.15), Inches(12), Inches(0.8),
         size=22, bold=True, color=WHITE)

kpis = [
    ("Odpad materiałowy", "20%  →  ≤ 12%", GREEN),
    ("Czas planowania rozkroju", "2–4 h  →  ≤ 30 min", GREEN),
    ("Oszczędność kosztów materiałów", "≥ 80 tys. zł / rok", GREEN),
    ("ROI wdrożenia", "< 12 miesięcy", GREEN),
]

for i, (label, value, col) in enumerate(kpis):
    x = Inches(0.4 + (i % 2) * 6.5)
    y = Inches(1.3 + (i // 2) * 2.3)
    add_rect(s, x, y, Inches(6.0), Inches(2.0), RGBColor(0x2E,0x4D,0x7A))
    add_text(s, label, x + Inches(0.2), y + Inches(0.15), Inches(5.7), Inches(0.6),
             size=14, color=RGBColor(0xBD,0xD7,0xEE))
    add_text(s, value, x + Inches(0.2), y + Inches(0.75), Inches(5.7), Inches(0.9),
             size=26, bold=True, color=col)

add_rect(s, Inches(0.4), Inches(6.0), Inches(12.5), Inches(1.15), RGBColor(0x17,0x2A,0x50))
add_text(s,
    "DEKA Furniture może osiągnąć wymierną przewagę kosztową dzięki AI – bez zmian w linii produkcyjnej,\n"
    "w krótkim czasie i przy niskim ryzyku wdrożeniowym.",
    Inches(0.55), Inches(6.05), Inches(12.2), Inches(1.05),
    size=14, color=WHITE, align=PP_ALIGN.CENTER, italic=True)

# ── Zapis ────────────────────────────────────────────────────────────────────
prs.save("/home/user/kacper/prezentacja_deka.pptx")
print("Saved: prezentacja_deka.pptx")

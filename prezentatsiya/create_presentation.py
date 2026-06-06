"""
Prezentatsiya generatori
Ishlatish: pip install python-pptx
            python create_presentation.py
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import os

# === RANGLAR ===
QORA        = RGBColor(0x1A, 0x1A, 0x2E)   # Asosiy fon (to'q ko'k-qora)
TO_Q_KOK    = RGBColor(0x16, 0x21, 0x3E)   # Ikkinchi fon
YASHIL      = RGBColor(0x0F, 0x7B, 0x40)   # Harbiy yashil
OCHIQ_YASH  = RGBColor(0x4C, 0xAF, 0x50)   # Accent yashil
OQ          = RGBColor(0xFF, 0xFF, 0xFF)   # Oq matn
KULRANG     = RGBColor(0xB0, 0xBE, 0xC5)   # Ikkinchi matn
SARIQ       = RGBColor(0xFF, 0xD7, 0x00)   # Ajratish rangi

prs = Presentation()
prs.slide_width  = Inches(13.33)
prs.slide_height = Inches(7.5)

BLANK = prs.slide_layouts[6]   # Bo'sh slayd


# ─────────────────────────────────────────────
# Yordamchi funksiyalar
# ─────────────────────────────────────────────

def set_bg(slide, color: RGBColor):
    """Slayd fonini to'ldirish."""
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide, l, t, w, h, color: RGBColor, alpha=None):
    """Rangli to'rtburchak qo'shish."""
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        Inches(l), Inches(t), Inches(w), Inches(h)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape


def add_text(slide, text, l, t, w, h,
             font_size=24, bold=False, color=OQ,
             align=PP_ALIGN.LEFT, italic=False):
    """Matn qutisi qo'shish."""
    txBox = slide.shapes.add_textbox(
        Inches(l), Inches(t), Inches(w), Inches(h)
    )
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return txBox


def add_multiline(slide, lines, l, t, w, h,
                  font_size=18, color=OQ, spacing=1.15):
    """Ko'p qatorli matn."""
    from pptx.oxml.ns import qn
    from lxml import etree
    txBox = slide.shapes.add_textbox(
        Inches(l), Inches(t), Inches(w), Inches(h)
    )
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        run = p.add_run()
        run.text = line
        run.font.size = Pt(font_size)
        run.font.color.rgb = color
    return txBox


def add_placeholder_image(slide, l, t, w, h, label="[Screenshot bu yerga]"):
    """Screenshot uchun placeholder to'rtburchak."""
    rect = add_rect(slide, l, t, w, h, RGBColor(0x2D, 0x3A, 0x2D))
    # Border
    shape = slide.shapes[-1]
    shape.line.color.rgb = OCHIQ_YASH
    shape.line.width = Pt(1.5)
    add_text(slide, label, l + 0.1, t + h/2 - 0.3, w - 0.2, 0.6,
             font_size=14, color=KULRANG, align=PP_ALIGN.CENTER, italic=True)


# ─────────────────────────────────────────────
# SLAYD 1 — Sarlavha va talaba haqida
# ─────────────────────────────────────────────
def slide1(prs):
    slide = prs.slides.add_slide(BLANK)
    set_bg(slide, QORA)

    # Yashil chiziq — chap tomonda
    add_rect(slide, 0, 0, 0.08, 7.5, YASHIL)

    # Yashil chiziq — pastki
    add_rect(slide, 0, 6.9, 13.33, 0.6, YASHIL)

    # Yuqori — kichik yozuv
    add_text(slide, "O'ZBEKISTON RESPUBLIKASI MUDOFAA VAZIRLIGI",
             0.3, 0.2, 12.7, 0.5,
             font_size=11, color=KULRANG, align=PP_ALIGN.CENTER)

    # Asosiy sarlavha
    add_text(slide,
             "Radio-aloqa qoidalari va chaqiriq signallarini\no'rgatuvchi interaktiv simulyator",
             0.5, 1.1, 12.3, 2.0,
             font_size=32, bold=True, color=OQ, align=PP_ALIGN.CENTER)

    # Yashil chizig'i — sarlavha ostida
    add_rect(slide, 2.5, 3.2, 8.33, 0.05, OCHIQ_YASH)

    # Talaba ma'lumotlari
    add_text(slide, "Ijrochi:", 1.5, 3.5, 3, 0.5,
             font_size=14, color=KULRANG)
    add_text(slide, "Shakarov Navro'zbek Shavkat o'g'li",
             1.5, 3.95, 10, 0.6,
             font_size=20, bold=True, color=OQ)
    add_text(slide, "AKTvaHAI  |  4-kurs, 4.3-seksiya",
             1.5, 4.55, 10, 0.5,
             font_size=16, color=OCHIQ_YASH)

    # Amaliyot
    add_text(slide, "Amaliyot joyi:",
             1.5, 5.1, 3, 0.45, font_size=14, color=KULRANG)
    add_text(slide, "Markaziy Aloqa Uzeli — O'zbekiston Respublikasi Mudofaa Vazirligi",
             1.5, 5.55, 11, 0.5,
             font_size=15, color=SARIQ)

    # Pastki chiziq matni
    add_text(slide, "2025-yil  |  Ishlab chiquvchi amaliyoti",
             0, 6.95, 13.33, 0.45,
             font_size=12, color=OQ, align=PP_ALIGN.CENTER)

    print("✅ Slayd 1 tayyor")


# ─────────────────────────────────────────────
# SLAYD 2 — Markaziy Aloqa Uzeli haqida
# ─────────────────────────────────────────────
def slide2(prs):
    slide = prs.slides.add_slide(BLANK)
    set_bg(slide, TO_Q_KOK)

    add_rect(slide, 0, 0, 0.08, 7.5, YASHIL)
    add_rect(slide, 0, 6.9, 13.33, 0.6, YASHIL)

    # Sarlavha
    add_rect(slide, 0.08, 0, 13.25, 1.1, RGBColor(0x0A, 0x3D, 0x1A))
    add_text(slide, "Markaziy Aloqa Uzeli",
             0.3, 0.1, 12.7, 0.9,
             font_size=30, bold=True, color=OQ, align=PP_ALIGN.CENTER)

    # Chap blok — tavsif
    add_rect(slide, 0.3, 1.3, 6.0, 5.3, RGBColor(0x1E, 0x2E, 0x1E))
    shape = slide.shapes[-1]
    shape.line.color.rgb = YASHIL
    shape.line.width = Pt(1)

    add_text(slide, "Tashkilot haqida", 0.5, 1.4, 5.6, 0.5,
             font_size=16, bold=True, color=OCHIQ_YASH)

    info_lines = [
        "🏛  O'zbekiston Respublikasi Mudofaa",
        "     Vazirligiga qarashli tuzilma",
        "",
        "📡  Harbiy aloqa tizimlarini boshqarish",
        "     va nazorat qilish vazifalari",
        "",
        "🔒  Davlat siri va maxfiy ma'lumotlar",
        "     bilan ishlash talablari",
        "",
        "📶  Radio-aloqa, shifrlash va uzatish",
        "     kanallarini ta'minlash",
    ]
    add_multiline(slide, info_lines, 0.5, 1.95, 5.6, 4.3,
                  font_size=14, color=OQ)

    # O'ng blok — amaliyot nima berdi
    add_rect(slide, 6.8, 1.3, 6.0, 5.3, RGBColor(0x1E, 0x2E, 0x1E))
    shape = slide.shapes[-1]
    shape.line.color.rgb = YASHIL
    shape.line.width = Pt(1)

    add_text(slide, "Amaliyot davomida", 7.0, 1.4, 5.6, 0.5,
             font_size=16, bold=True, color=OCHIQ_YASH)

    practice_lines = [
        "✅  Harbiy aloqa qoidalari bilan",
        "     tanishish",
        "",
        "✅  Radio to'lqinlari va chaqiriq",
        "     signallari tizimini o'rganish",
        "",
        "✅  Real muhitda dasturiy ta'minot",
        "     yaratish tajribasi",
        "",
        "✅  Harbiy standartlarga mos",
        "     loyiha ishlab chiqish",
    ]
    add_multiline(slide, practice_lines, 7.0, 1.95, 5.6, 4.3,
                  font_size=14, color=OQ)

    add_text(slide, "2025-yil  |  Amaliyot hisoboti",
             0, 6.95, 13.33, 0.45,
             font_size=12, color=OQ, align=PP_ALIGN.CENTER)

    print("✅ Slayd 2 tayyor")


# ─────────────────────────────────────────────
# SLAYD 3 — Loyiha tavsifi
# ─────────────────────────────────────────────
def slide3(prs):
    slide = prs.slides.add_slide(BLANK)
    set_bg(slide, QORA)

    add_rect(slide, 0, 0, 0.08, 7.5, YASHIL)
    add_rect(slide, 0, 6.9, 13.33, 0.6, YASHIL)

    # Sarlavha
    add_rect(slide, 0.08, 0, 13.25, 1.1, RGBColor(0x0A, 0x3D, 0x1A))
    add_text(slide, "Loyiha: Interaktiv Radio-aloqa Simulyatori",
             0.3, 0.1, 12.7, 0.9,
             font_size=26, bold=True, color=OQ, align=PP_ALIGN.CENTER)

    # Texnologiya badge
    add_rect(slide, 0.3, 1.2, 2.5, 0.55, RGBColor(0x1B, 0x5E, 0x20))
    add_text(slide, "🛠  PySide6 (Python)",
             0.35, 1.25, 2.4, 0.45, font_size=13, bold=True, color=OCHIQ_YASH)

    add_rect(slide, 3.0, 1.2, 2.2, 0.55, RGBColor(0x1B, 0x5E, 0x20))
    add_text(slide, "🖥  Desktop Ilova",
             3.05, 1.25, 2.1, 0.45, font_size=13, bold=True, color=OCHIQ_YASH)

    add_rect(slide, 5.4, 1.2, 2.5, 0.55, RGBColor(0x1B, 0x5E, 0x20))
    add_text(slide, "📡  Radio Protokollar",
             5.45, 1.25, 2.4, 0.45, font_size=13, bold=True, color=OCHIQ_YASH)

    # Chap — maqsad va imkoniyatlar
    add_text(slide, "Loyiha maqsadi", 0.3, 2.0, 6.0, 0.5,
             font_size=16, bold=True, color=SARIQ)

    goal_lines = [
        "Harbiy aloqa sohasida xizmat qiluvchi",
        "shaxslar va talabalar uchun radio-aloqa",
        "qoidalarini o'rgatuvchi interaktiv",
        "dasturiy ta'minot yaratish.",
        "",
        "Simulyator orqali foydalanuvchi:",
        "  •  Chaqiriq signallarini o'rganadi",
        "  •  Radio aloqa qoidalarini mashq qiladi",
        "  •  Test topshirib natija ko'radi",
    ]
    add_multiline(slide, goal_lines, 0.3, 2.55, 6.2, 4.0,
                  font_size=14, color=OQ)

    # O'ng — texnik tafsilotlar
    add_text(slide, "Texnik xususiyatlar", 6.9, 2.0, 6.0, 0.5,
             font_size=16, bold=True, color=SARIQ)

    tech_lines = [
        "📌  Til:        Python 3.11+",
        "📌  UI:         PySide6 (Qt6)",
        "📌  Arxitektura: MVC pattern",
        "📌  Ma'lumotlar:  JSON / SQLite",
        "",
        "🔧  Asosiy modullar:",
        "  •  Simulyatsiya dvigatel (engine)",
        "  •  O'quv kursi moduli",
        "  •  Test va baholash tizimi",
        "  •  Natijalar hisoboti (PDF)",
    ]
    add_multiline(slide, tech_lines, 6.9, 2.55, 6.0, 4.0,
                  font_size=14, color=OQ)

    # Vertikal ajratuvchi chiziq
    add_rect(slide, 6.6, 1.9, 0.05, 4.7, RGBColor(0x33, 0x66, 0x33))

    add_text(slide, "2025-yil  |  Amaliyot hisoboti",
             0, 6.95, 13.33, 0.45,
             font_size=12, color=OQ, align=PP_ALIGN.CENTER)

    print("✅ Slayd 3 tayyor")


# ─────────────────────────────────────────────
# SLAYD 4 — Screenshot 1 va 2
# ─────────────────────────────────────────────
def slide4(prs):
    slide = prs.slides.add_slide(BLANK)
    set_bg(slide, TO_Q_KOK)

    add_rect(slide, 0, 0, 0.08, 7.5, YASHIL)
    add_rect(slide, 0, 6.9, 13.33, 0.6, YASHIL)

    add_rect(slide, 0.08, 0, 13.25, 1.0, RGBColor(0x0A, 0x3D, 0x1A))
    add_text(slide, "Dastur ko'rinishi — Asosiy oyna",
             0.3, 0.1, 12.7, 0.8,
             font_size=26, bold=True, color=OQ, align=PP_ALIGN.CENTER)

    # Chap screenshot placeholder
    add_placeholder_image(slide, 0.3, 1.15, 6.0, 5.4,
                          "📸 Screenshot 1\n(Asosiy menyu)")

    # O'ng screenshot placeholder
    add_placeholder_image(slide, 6.8, 1.15, 6.0, 5.4,
                          "📸 Screenshot 2\n(O'quv moduli)")

    add_text(slide, "2025-yil  |  Amaliyot hisoboti",
             0, 6.95, 13.33, 0.45,
             font_size=12, color=OQ, align=PP_ALIGN.CENTER)

    print("✅ Slayd 4 tayyor")


# ─────────────────────────────────────────────
# SLAYD 5 — Screenshot 3 va 4
# ─────────────────────────────────────────────
def slide5(prs):
    slide = prs.slides.add_slide(BLANK)
    set_bg(slide, QORA)

    add_rect(slide, 0, 0, 0.08, 7.5, YASHIL)
    add_rect(slide, 0, 6.9, 13.33, 0.6, YASHIL)

    add_rect(slide, 0.08, 0, 13.25, 1.0, RGBColor(0x0A, 0x3D, 0x1A))
    add_text(slide, "Dastur ko'rinishi — Simulyatsiya va test",
             0.3, 0.1, 12.7, 0.8,
             font_size=26, bold=True, color=OQ, align=PP_ALIGN.CENTER)

    # Chap screenshot placeholder
    add_placeholder_image(slide, 0.3, 1.15, 6.0, 5.4,
                          "📸 Screenshot 3\n(Simulyatsiya oynasi)")

    # O'ng screenshot placeholder
    add_placeholder_image(slide, 6.8, 1.15, 6.0, 5.4,
                          "📸 Screenshot 4\n(Test natijalari)")

    add_text(slide, "2025-yil  |  Amaliyot hisoboti",
             0, 6.95, 13.33, 0.45,
             font_size=12, color=OQ, align=PP_ALIGN.CENTER)

    print("✅ Slayd 5 tayyor")


# ─────────────────────────────────────────────
# SLAYD 6 — Xulosa
# ─────────────────────────────────────────────
def slide6(prs):
    slide = prs.slides.add_slide(BLANK)
    set_bg(slide, QORA)

    add_rect(slide, 0, 0, 0.08, 7.5, YASHIL)
    add_rect(slide, 0, 6.9, 13.33, 0.6, YASHIL)

    add_rect(slide, 0.08, 0, 13.25, 1.0, RGBColor(0x0A, 0x3D, 0x1A))
    add_text(slide, "Xulosa",
             0.3, 0.1, 12.7, 0.8,
             font_size=32, bold=True, color=OQ, align=PP_ALIGN.CENTER)

    # Asosiy xulosalar
    conclusions = [
        ("🎯", "Maqsad bajarildi",
         "Radio-aloqa qoidalari va chaqiriq signallarini o'rgatuvchi\ninteraktiv simulyator muvaffaqiyatli ishlab chiqildi."),
        ("💻", "Texnik natija",
         "PySide6 yordamida to'liq funksional desktop ilova yaratildi.\nMVC arxitekturasi qo'llanildi."),
        ("📚", "O'quv natijasi",
         "Harbiy aloqa standartlari, radio protokollari va\nsimulatsiya tizimlarini amalda o'rgandim."),
        ("🚀", "Keyingi qadam",
         "Ilovani kengaytirish, AI-asosli baholash tizimi\nva ko'p foydalanuvchi rejimini qo'shish."),
    ]

    for i, (icon, title, desc) in enumerate(conclusions):
        col = i % 2
        row = i // 2
        x = 0.4 + col * 6.5
        y = 1.2 + row * 2.7

        add_rect(slide, x, y, 6.1, 2.4, RGBColor(0x1A, 0x2E, 0x1A))
        shape = slide.shapes[-1]
        shape.line.color.rgb = YASHIL
        shape.line.width = Pt(1)

        add_text(slide, icon + "  " + title,
                 x + 0.15, y + 0.1, 5.8, 0.5,
                 font_size=16, bold=True, color=OCHIQ_YASH)
        add_text(slide, desc,
                 x + 0.15, y + 0.65, 5.8, 1.65,
                 font_size=13, color=OQ)

    add_text(slide, "Shakarov Navro'zbek  |  AKTvaHAI  |  4-kurs  |  2025",
             0, 6.95, 13.33, 0.45,
             font_size=12, color=OQ, align=PP_ALIGN.CENTER)

    print("✅ Slayd 6 tayyor")


# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────
if __name__ == "__main__":
    print("🚀 Prezentatsiya yaratilmoqda...")
    slide1(prs)
    slide2(prs)
    slide3(prs)
    slide4(prs)
    slide5(prs)
    slide6(prs)

    output = "amaliyot_prezentatsiya.pptx"
    prs.save(output)
    print(f"\n✅ TAYYOR! Fayl saqlandi: {output}")
    print("📌 Slayd 4 va 5 dagi placeholder larni real screenshotlar bilan almashtiring.")

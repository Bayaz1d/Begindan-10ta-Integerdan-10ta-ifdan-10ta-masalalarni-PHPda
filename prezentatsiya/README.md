# Prezentatsiya generatori

## Ishlatish

1. **python-pptx** o'rnating:
```bash
pip install python-pptx
```

2. Skriptni ishga tushiring:
```bash
python create_presentation.py
```

3. `amaliyot_prezentatsiya.pptx` fayli yaratiladi.

## Slaydlar tarkibi

| # | Slayd | Tarkib |
|---|-------|--------|
| 1 | Sarlavha | Talaba ma'lumotlari, amaliyot joyi |
| 2 | Tashkilot | Markaziy Aloqa Uzeli haqida |
| 3 | Loyiha | Radio-aloqa simulyatori tavsifi |
| 4 | Screenshot | 2 ta screenshot (placeholder) |
| 5 | Screenshot | 2 ta screenshot (placeholder) |
| 6 | Xulosa | Asosiy natijalar |

## Screenshot qo'shish

Slayd 4 va 5 dagi yashil qutichalarni screenshotlar bilan almashtirish uchun:

```python
from pptx.util import Inches

slide = prs.slides[3]  # 4-slayd (0 dan boshlanadi)
slide.shapes.add_picture("screenshot1.png", 
    Inches(0.3), Inches(1.15), 
    Inches(6.0), Inches(5.4))
```

## Rang sxemasi

- **Fon:** To'q ko'k-qora (harbiy uslub)
- **Accent:** Harbiy yashil
- **Matn:** Oq va kulrang

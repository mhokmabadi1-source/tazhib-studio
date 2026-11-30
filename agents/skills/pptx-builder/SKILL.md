---
name: pptx-builder
description: ساخت فایل پاورپوینت استاندارد 16:9 به سبک تذهیب ایرانی با پشتیبانی کامل از فونت فارسی Vazirmatn، فونت قرآنی Amiri و راست‌چین واقعی (RTL).
---

# دستورالعمل فنی ساخت پاورپوینت (python-pptx)

1. ابعاد اسلاید همیشه Widescreen 16:9 باشد (`Inches(13.333)` در `Inches(7.5)`).
2. روی تمام اسلایدها بافت کاغذ کاهی (برش‌خورده به نسبت 16:9 بدون کشیدگی) را به عنوان پس‌زمینه قرار بده و المان‌های دوربری‌شده تذهیب (`assets/tazhib_clean/`) مثل لچکی گوشه و کتیبه عنوان را با نسبت ابعاد اصلی روی اسلاید بچین.
3. برای اعمال قطعی فونت فارسی و عربی در پاورپوینت، همیشه **بعد از تنظیم سایز، بولد و رنگ متن**، این دو تابع کمکی را روی تمام Runها و پاراگراف‌ها صدا بزن:

```python
from lxml import etree
from pptx.oxml.ns import qn

def apply_persian_arabic_font(run, font_name="Vazirmatn"):
    """تنظیم همزمان فونت لاتین و Complex Script برای نمایش قطعی در PowerPoint و LibreOffice"""
    run.font.name = font_name
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        existing = rPr.find(qn(tag))
        if existing is not None:
            rPr.remove(existing)
        el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", font_name)

def apply_rtl_paragraph(paragraph, align="r"):
    """تنظیم راست‌به‌چپ واقعی روی پاراگراف (align: 'r' راست‌چین، 'ctr' وسط‌چین)"""
    pPr = paragraph._p.get_or_add_pPr()
    pPr.set("rtl", "1")
    pPr.set("algn", align)

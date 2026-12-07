import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.chart.data import CategoryChartData
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn

# Initialize 16:9 presentation
prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
blank_layout = prs.slide_layouts[6]

# Color Palette
NAVY = RGBColor(0x14, 0x1B, 0x34)        # #141B34
NAVY_LIGHT = RGBColor(0x1E, 0x29, 0x4B)  # #1E294B
ORANGE = RGBColor(0xF2, 0x64, 0x30)      # #F26430
ORANGE_SOFT = RGBColor(0xFF, 0xF1, 0xEB) # #FFF1EB
PURPLE = RGBColor(0x6C, 0x4A, 0xB6)      # #6C4AB6
PURPLE_SOFT = RGBColor(0xF3, 0xEE, 0xFA) # #F3EEFA
BG_LIGHT = RGBColor(0xF8, 0xF9, 0xFC)    # #F8F9FC
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
TEXT_DARK = RGBColor(0x2D, 0x33, 0x4A)   # #2D334A
TEXT_MUTED = RGBColor(0x64, 0x74, 0x8B)  # #64748B
BORDER_GRAY = RGBColor(0xE2, 0xE8, 0xF0) # #E2E8F0
SLATE_GRAY = RGBColor(0x94, 0xA3, 0xB8)  # #94A3B8
YELLOW_BG = RGBColor(0xFE, 0xF3, 0xC7)   # #FEF3C7
YELLOW_BORDER = RGBColor(0xF5, 0x9E, 0x0B)
GREEN = RGBColor(0x16, 0xA3, 0x4A)
GREEN_SOFT = RGBColor(0xDC, 0xFC, 0xE7)
RED = RGBColor(0xDC, 0x26, 0x26)
RED_SOFT = RGBColor(0xFE, 0xE2, 0xE2)

FONT_FA = "Vazirmatn"

def set_slide_bg(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color

def set_rtl_paragraph(p, align=PP_ALIGN.RIGHT):
    p.alignment = align
    pPr = p._p.get_or_add_pPr()
    pPr.set('rtl', '1')

def set_font(run, size=15, bold=False, color=TEXT_DARK, font_name=FONT_FA):
    run.font.name = font_name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    rPr.set('lang', 'fa-IR')
    cs = rPr.find(qn('a:cs'))
    if cs is None:
        cs = OxmlElement('a:cs')
        rPr.append(cs)
    cs.set('typeface', font_name)

def add_text_box(slide, left, top, width, height, text, size=15, bold=False,
                 color=TEXT_DARK, align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.TOP,
                 line_spacing=1.25):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.03)
    tf.margin_bottom = Inches(0.03)
    lines = text.split("\n")
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        set_rtl_paragraph(p, align)
        p.line_spacing = line_spacing
        run = p.add_run()
        run.text = line
        set_font(run, size=size, bold=bold, color=color)
    return tb

def add_rect(slide, left, top, width, height, fill_color=WHITE, border_color=None,
             border_pt=1.0, rounded=True):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(shape_type, left, top, width, height)
    if rounded:
        shape.adjustments[0] = 0.06
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if border_color:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(border_pt)
    else:
        shape.line.fill.background()
    return shape

def add_oval(slide, left, top, width, height, fill_color=ORANGE, border_color=None):
    shape = slide.shapes.add_shape(MSO_SHAPE.OVAL, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if border_color:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(1.5)
    else:
        shape.line.fill.background()
    return shape

def add_header_and_footer(slide, title, subtitle, slide_num):
    set_slide_bg(slide, BG_LIGHT)
    add_rect(slide, Inches(0), Inches(0), Inches(13.333), Inches(0.08), fill_color=NAVY, rounded=False)
    add_rect(slide, Inches(10.5), Inches(0), Inches(2.833), Inches(0.08), fill_color=ORANGE, rounded=False)

    logo_box = add_rect(slide, Inches(0.55), Inches(0.35), Inches(1.7), Inches(0.42), fill_color=NAVY, rounded=True)
    logo_box.adjustments[0] = 0.25
    tf = logo_box.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "BookSync"
    set_font(r, size=13, bold=True, color=WHITE, font_name="Segoe UI")

    add_text_box(slide, Inches(2.5), Inches(0.28), Inches(10.25), Inches(0.65),
                 title, size=28, bold=True, color=NAVY, align=PP_ALIGN.RIGHT)
    if subtitle:
        add_text_box(slide, Inches(2.5), Inches(0.90), Inches(10.25), Inches(0.4),
                     subtitle, size=13.5, bold=False, color=TEXT_MUTED, align=PP_ALIGN.RIGHT)

    add_rect(slide, Inches(0.55), Inches(7.05), Inches(12.23), Inches(0.015), fill_color=BORDER_GRAY, rounded=False)
    add_text_box(slide, Inches(0.55), Inches(7.10), Inches(1.5), Inches(0.32),
                 f"{slide_num} / 10", size=11, bold=True, color=TEXT_MUTED, align=PP_ALIGN.LEFT)
    add_text_box(slide, Inches(7.5), Inches(7.10), Inches(5.28), Inches(0.32),
                 "بوک‌سینک (BookSync) | دستیار هوشمند انبارداری و ثبت فاکتور کتاب‌فروشی‌ها",
                 size=10.5, bold=False, color=TEXT_MUTED, align=PP_ALIGN.RIGHT)

def add_bullets_in_box(slide, left, top, width, height, items, size=14, color=TEXT_DARK,
                       bullet_color=ORANGE, space_after=8):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    for idx, (head, body) in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        set_rtl_paragraph(p, PP_ALIGN.RIGHT)
        p.space_after = Pt(space_after)
        p.line_spacing = 1.25
        r_dot = p.add_run()
        r_dot.text = "●  "
        set_font(r_dot, size=size-2, bold=True, color=bullet_color)
        if head:
            r_h = p.add_run()
            r_h.text = head + ": "
            set_font(r_h, size=size, bold=True, color=NAVY)
        r_b = p.add_run()
        r_b.text = body
        set_font(r_b, size=size, bold=False, color=color)
    return tb


# ==============================================================================
# SLIDE 1: COVER
# ==============================================================================
s1 = prs.slides.add_slide(blank_layout)
set_slide_bg(s1, NAVY)

add_rect(s1, Inches(0), Inches(0), Inches(5.1), Inches(7.5), fill_color=BG_LIGHT, rounded=False)
add_rect(s1, Inches(5.1), Inches(0), Inches(0.14), Inches(7.5), fill_color=ORANGE, rounded=False)

add_oval(s1, Inches(0.45), Inches(1.1), Inches(4.2), Inches(4.2), fill_color=ORANGE_SOFT)

# Paper Invoice representation
inv = add_rect(s1, Inches(0.65), Inches(2.0), Inches(1.75), Inches(2.35), fill_color=WHITE, border_color=BORDER_GRAY, border_pt=1.5, rounded=True)
add_rect(s1, Inches(0.82), Inches(2.2), Inches(1.4), Inches(0.22), fill_color=NAVY, rounded=False)
for i in range(5):
    y = 2.58 + i * 0.28
    add_rect(s1, Inches(0.82), Inches(y), Inches(1.4), Inches(0.12), fill_color=BORDER_GRAY if i != 2 else YELLOW_BG, rounded=False)
add_text_box(s1, Inches(0.65), Inches(4.45), Inches(1.75), Inches(0.35), "فاکتور + بارکد", size=12, bold=True, color=NAVY, align=PP_ALIGN.CENTER)

# Smartphone frame overlapping invoice
phone = add_rect(s1, Inches(1.55), Inches(1.55), Inches(1.25), Inches(2.25), fill_color=NAVY, border_color=ORANGE, border_pt=2.0, rounded=True)
phone.adjustments[0] = 0.14
add_rect(s1, Inches(1.65), Inches(1.72), Inches(1.05), Inches(1.88), fill_color=NAVY_LIGHT, rounded=True)
vf = add_rect(s1, Inches(1.77), Inches(2.05), Inches(0.81), Inches(0.95), fill_color=NAVY_LIGHT, border_color=ORANGE, border_pt=1.75, rounded=False)
add_text_box(s1, Inches(1.65), Inches(3.15), Inches(1.05), Inches(0.35), "AI + بارکد", size=10, bold=True, color=ORANGE, align=PP_ALIGN.CENTER)

# Arrow to Laptop/Excel
arrow1 = s1.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(2.92), Inches(2.55), Inches(0.45), Inches(0.32))
arrow1.fill.solid()
arrow1.fill.fore_color.rgb = ORANGE
arrow1.line.fill.background()

# Excel / Laptop card
xl_card = add_rect(s1, Inches(3.48), Inches(2.0), Inches(1.35), Inches(1.85), fill_color=WHITE, border_color=GREEN, border_pt=2.0, rounded=True)
xl_badge = add_rect(s1, Inches(3.73), Inches(2.22), Inches(0.85), Inches(0.75), fill_color=GREEN, rounded=True)
add_text_box(s1, Inches(3.73), Inches(2.35), Inches(0.85), Inches(0.5), "XLSX", size=15, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_text_box(s1, Inches(3.50), Inches(3.10), Inches(1.32), Inches(0.65), "هلو / سپیدار / رادین", size=10.5, bold=True, color=NAVY, align=PP_ALIGN.CENTER)

pill = add_rect(s1, Inches(0.75), Inches(5.65), Inches(3.6), Inches(0.6), fill_color=NAVY, rounded=True)
pill.adjustments[0] = 0.45
add_text_box(s1, Inches(0.85), Inches(5.77), Inches(3.4), Inches(0.4),
             "سریع  •  دقیق  •  یکپارچه با حسابداری ایران", size=12.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

# Right Panel Text (Dark Navy)
tag1 = add_rect(s1, Inches(9.55), Inches(1.15), Inches(3.1), Inches(0.45), fill_color=NAVY_LIGHT, border_color=ORANGE, border_pt=1.0, rounded=True)
tag1.adjustments[0] = 0.4
add_text_box(s1, Inches(9.6), Inches(1.22), Inches(3.0), Inches(0.35),
             "کسب‌وکار به کسب‌وکار  |  SaaS", size=12, bold=True, color=ORANGE, align=PP_ALIGN.CENTER)

add_text_box(s1, Inches(5.7), Inches(1.85), Inches(6.95), Inches(1.15),
             "بوک‌سینک (BookSync)", size=44, bold=True, color=WHITE, align=PP_ALIGN.RIGHT)

add_text_box(s1, Inches(5.7), Inches(3.05), Inches(6.95), Inches(1.0),
             "دستیار هوشمند انبارداری و ثبت فاکتور\nبرای کتاب‌فروشی‌ها", size=24, bold=True, color=ORANGE, align=PP_ALIGN.RIGHT, line_spacing=1.35)

add_text_box(s1, Inches(5.7), Inches(4.45), Inches(6.95), Inches(0.85),
             "پیوند فاکتور پخش و بارکد کتاب تا فایل اکسل آماده نرم‌افزارهایی مانند هلو، سپیدار و رادین؛\nبا دقت کامل در قطع و چاپ.", size=15.5, bold=False, color=BORDER_GRAY, align=PP_ALIGN.RIGHT, line_spacing=1.4)

add_rect(s1, Inches(10.65), Inches(5.65), Inches(2.0), Inches(0.05), fill_color=ORANGE, rounded=False)
add_text_box(s1, Inches(5.7), Inches(5.9), Inches(6.95), Inches(0.7),
             "ارائه روز دمو (Demo Day)\nدرس مباحث ویژه در چندرسانه‌ای", size=13.5, bold=False, color=SLATE_GRAY, align=PP_ALIGN.RIGHT, line_spacing=1.4)


# ==============================================================================
# SLIDE 2: THE PROBLEM (UPDATED: EDITION CONFUSION WITHOUT SHABAK)
# ==============================================================================
s2 = prs.slides.add_slide(blank_layout)
add_header_and_footer(s2, "۱. همه چیز از یک کلافگی واقعی شروع شد...",
                      "مسئله واقعی و تکرارشونده در انبارداری روزمره کتاب‌فروشی‌ها", 2)

add_rect(s2, Inches(0.65), Inches(1.55), Inches(12.03), Inches(1.75), fill_color=WHITE, border_color=BORDER_GRAY, border_pt=1.0, rounded=True)
add_rect(s2, Inches(12.53), Inches(1.55), Inches(0.15), Inches(1.75), fill_color=ORANGE, rounded=False)
add_text_box(s2, Inches(0.95), Inches(1.75), Inches(11.35), Inches(1.4),
             "«در کتاب‌فروشی همسرم، با ورود هر محموله جدید، پرسنل باید ساعت‌ها پشت سیستم بنشینند تا ردیف‌های فاکتور شرکت پخش و مشخصات شناسنامه‌ای کتاب‌ها (نام، نویسنده، ناشر، قطع و قیمت) را دانه‌دانه در نرم‌افزار حسابداری تایپ کنند.»",
             size=16.5, bold=True, color=NAVY, align=PP_ALIGN.RIGHT, line_spacing=1.45)

cards_s2 = [
    ("۰۱", "اتلاف وقت شدید", "جستجوی دستی نام کتاب و تایپ ده‌ها فیلد اطلاعاتی برای هر محموله ۲۰۰تایی، ده‌ها ساعت زمان پرسنل را در ماه می‌بلعد.", ORANGE, ORANGE_SOFT),
    ("۰۲", "خطای انسانی و تداخل چاپ‌ها", "فاکتورهای پخش شابک ندارند؛ خستگی تایپ و جستجو با اسم کتاب باعث اشتباه در تخفیف و قاطی شدن قطع وزیری و جیبی یا چاپ‌های مختلف می‌شود.", RED, RED_SOFT),
    ("۰۳", "خواب سرمایه در انبار", "کندی ثبت دستی باعث تأخیر در چیدمان قفسه فروش می‌شود؛ به‌ویژه در پیک‌های فروش مهرماه و نمایشگاه‌ها.", PURPLE, PURPLE_SOFT),
]

card_w = Inches(3.8)
gap = Inches(0.31)
start_x = Inches(12.68) - card_w

for idx, (num, title, desc, accent, soft) in enumerate(cards_s2):
    cx = start_x - idx * (card_w + gap)
    add_rect(s2, cx, Inches(3.65), card_w, Inches(3.0), fill_color=WHITE, border_color=BORDER_GRAY, border_pt=1.0, rounded=True)
    add_rect(s2, cx, Inches(3.65), card_w, Inches(0.1), fill_color=accent, rounded=False)
    badge = add_oval(s2, cx + card_w - Inches(0.85), Inches(3.98), Inches(0.6), Inches(0.6), fill_color=soft)
    add_text_box(s2, cx + card_w - Inches(0.85), Inches(4.08), Inches(0.6), Inches(0.42),
                 num, size=15, bold=True, color=accent, align=PP_ALIGN.CENTER)
    add_text_box(s2, cx + Inches(0.2), Inches(4.72), card_w - Inches(0.4), Inches(0.45),
                 title, size=17.5, bold=True, color=NAVY, align=PP_ALIGN.RIGHT)
    add_text_box(s2, cx + Inches(0.2), Inches(5.22), card_w - Inches(0.4), Inches(1.3),
                 desc, size=13.5, bold=False, color=TEXT_DARK, align=PP_ALIGN.RIGHT, line_spacing=1.35)


# ==============================================================================
# SLIDE 3: MARKET GAP
# ==============================================================================
s3 = prs.slides.add_slide(blank_layout)
add_header_and_footer(s3, "۲. چرا راهکارهای فعلی ناکارآمدند؟",
                      "مقایسه روش‌های موجود در بازار ایران و شناسایی خلأ اصلی", 3)

rows, cols = 4, 2
tbl_shape = s3.shapes.add_table(rows, cols, Inches(0.65), Inches(1.55), Inches(12.03), Inches(3.95))
table = tbl_shape.table
tblPr = table._tbl.tblPr
tblPr.set('rtl', '1')

table.columns[0].width = Inches(4.2)
table.columns[1].width = Inches(7.83)

headers_s3 = ["روش فعلی در بازار", "نقطه ضعف کلیدی"]
data_s3 = [
    ["ثبت دستی توسط پرسنل", "اتلاف ده‌ها ساعت زمان در ماه، پرداخت هزینه‌های اضافه‌کاری و نرخ بالای خطای تایپی و مغایرت انبار"],
    ["ماژول‌های انحصاری حسابداری", "قیمت‌های ۲۰ تا ۵۰ میلیون تومانی که برای کتاب‌فروشی‌های مستقل هیچ توجیه اقتصادی ندارد"],
    ["بارکدخوان‌های فیزیکی (سیمی)", "فقط بارکد پشت جلد را می‌خوانند؛ فاکتور خرید، درصد تخفیف و مشخصات شناسنامه‌ای کتاب را ثبت نمی‌کنند و اپراتور را به کابل محدود می‌کنند"],
]

for c_idx, h_text in enumerate(headers_s3):
    cell = table.cell(0, c_idx)
    cell.fill.solid()
    cell.fill.fore_color.rgb = NAVY
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = cell.text_frame.paragraphs[0]
    set_rtl_paragraph(p, PP_ALIGN.RIGHT)
    r = p.add_run()
    r.text = "  " + h_text
    set_font(r, size=16, bold=True, color=WHITE)

for r_idx, row_vals in enumerate(data_s3, start=1):
    bg_c = WHITE if r_idx % 2 == 1 else RGBColor(0xF1, 0xF5, 0xF9)
    for c_idx, val in enumerate(row_vals):
        cell = table.cell(r_idx, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = bg_c
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        set_rtl_paragraph(p, PP_ALIGN.RIGHT)
        p.line_spacing = 1.25
        if c_idx == 1:
            r_x = p.add_run()
            r_x.text = "  ✖  "
            set_font(r_x, size=14, bold=True, color=RED)
        else:
            r_sp = p.add_run()
            r_sp.text = "  "
            set_font(r_sp, size=14, bold=True, color=NAVY)
        r = p.add_run()
        r.text = val
        set_font(r, size=14.5, bold=(c_idx == 0), color=NAVY if c_idx == 0 else TEXT_DARK)

add_rect(s3, Inches(0.65), Inches(5.8), Inches(12.03), Inches(0.95), fill_color=NAVY, rounded=True)
add_rect(s3, Inches(12.53), Inches(5.8), Inches(0.15), Inches(0.95), fill_color=ORANGE, rounded=False)
add_text_box(s3, Inches(0.95), Inches(5.98), Inches(11.35), Inches(0.65),
             "خلأ بازار: نبود یک میان‌افزار سبک، ارزان و مستقل از نرم‌افزار مالی برای طی کردن خودکار کل مسیر «فاکتور پخش و بارکد تا فایل اکسل حسابداری».",
             size=15.5, bold=True, color=WHITE, align=PP_ALIGN.RIGHT)


# ==============================================================================
# SLIDE 4: THE SOLUTION (UPDATED: INVOICE FOR FINANCIALS + BARCODE FOR EXACT EDITION + DUPLICATE HANDLING)
# ==============================================================================
s4 = prs.slides.add_slide(blank_layout)
add_header_and_footer(s4, "۳. راه‌حل ما: بوک‌سینک (ترکیب فاکتور و بارکد پشت جلد)",
                      "فاکتور پخش برای اعداد مالی (تعداد و تخفیف) + بارکد پشت جلد برای شناسنامه دقیق قطع و چاپ", 4)

steps_s4 = [
    ("۰۱", "عکاسی از فاکتور پخش", "تعداد، قیمت و تخفیف",
     "چون فاکتور پخش شابک ندارد، هوش مصنوعی از عکس یا PDF فاکتور فقط نام اولیه، تعداد، قیمت و درصد تخفیف را می‌خواند تا قطع جیبی و وزیری با یک نام کتاب قاطی نشود.",
     ORANGE, ORANGE_SOFT),
    ("۰۲", "اسکن بارکد و ویرایش زنده", "شناسنامه دقیق و رفع تداخل",
     "انباردار از هر عنوان یک جلد را اسکن می‌کند تا شناسنامه دقیق همان چاپ و قطع از خانه کتاب و کتابخانه ملی به سطر فاکتور وصل شود؛ اگر دو چاپ از یک کتاب در یک فاکتور باشد، با قیمت تطبیق می‌خورد یا با یک لمس انتخاب می‌شود.",
     PURPLE, PURPLE_SOFT),
    ("۰۳", "نگاشت هوشمند داده", "خروجی اکسل آماده",
     "با انتخاب سامانه حسابداری فروشگاه (مانند هلو، سپیدار، رادین و...)، هم فایل اکسل «تعریف کالای جدید» و هم فایل «ثبت فاکتور خرید» دقیقاً مطابق شابلون استاندارد همان نرم‌افزار یک‌جا دانلود می‌شود.",
     GREEN, GREEN_SOFT),
]

cw = Inches(3.65)
cgap = Inches(0.54)
sx = Inches(12.68) - cw

for idx, (num, title, sub, desc, accent, soft) in enumerate(steps_s4):
    cx = sx - idx * (cw + cgap)
    add_rect(s4, cx, Inches(1.75), cw, Inches(4.85), fill_color=WHITE, border_color=BORDER_GRAY, border_pt=1.2, rounded=True)
    pill = add_rect(s4, cx + cw - Inches(1.05), Inches(2.0), Inches(0.8), Inches(0.52), fill_color=accent, rounded=True)
    pill.adjustments[0] = 0.25
    add_text_box(s4, cx + cw - Inches(1.05), Inches(2.07), Inches(0.8), Inches(0.4),
                 num, size=18, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    sub_pill = add_rect(s4, cx + Inches(0.22), Inches(2.05), Inches(2.15), Inches(0.42), fill_color=soft, rounded=True)
    sub_pill.adjustments[0] = 0.35
    add_text_box(s4, cx + Inches(0.22), Inches(2.11), Inches(2.15), Inches(0.32),
                 sub, size=11.5, bold=True, color=accent, align=PP_ALIGN.CENTER)

    add_text_box(s4, cx + Inches(0.22), Inches(2.72), cw - Inches(0.44), Inches(0.5),
                 title, size=18, bold=True, color=NAVY, align=PP_ALIGN.RIGHT)
    add_rect(s4, cx + cw - Inches(1.2), Inches(3.28), Inches(0.98), Inches(0.05), fill_color=accent, rounded=False)
    add_text_box(s4, cx + Inches(0.22), Inches(3.48), cw - Inches(0.44), Inches(2.9),
                 desc, size=12.5, bold=False, color=TEXT_DARK, align=PP_ALIGN.RIGHT, line_spacing=1.35)

    if idx < 2:
        ax = cx - Inches(0.42)
        arr = s4.shapes.add_shape(MSO_SHAPE.LEFT_ARROW, ax, Inches(3.95), Inches(0.32), Inches(0.38))
        arr.fill.solid()
        arr.fill.fore_color.rgb = ORANGE
        arr.line.fill.background()


# ==============================================================================
# SLIDE 5: UI/UX DESIGN & MULTIMEDIA CONNECTION (UPDATED: MULTI-EDITION CHOICE)
# ==============================================================================
s5 = prs.slides.add_slide(blank_layout)
add_header_and_footer(s5, "۴. طراحی تجربه کاربری (UI/UX) و پیوند با چندرسانه‌ای",
                      "تمرکز بر طراحی تعامل (Interaction Design) و حل ابهام‌های واقعی در محیط انبار", 5)

mock_bg = add_rect(s5, Inches(0.65), Inches(1.65), Inches(6.25), Inches(5.0), fill_color=NAVY, rounded=True)

add_rect(s5, Inches(0.95), Inches(2.0), Inches(4.45), Inches(3.15), fill_color=WHITE, border_color=SLATE_GRAY, border_pt=2.0, rounded=True)
add_rect(s5, Inches(0.95), Inches(2.0), Inches(4.45), Inches(0.45), fill_color=NAVY_LIGHT, rounded=False)
add_text_box(s5, Inches(2.5), Inches(2.07), Inches(2.75), Inches(0.32),
             "ایستگاه ویرایش زنده BookSync", size=11, bold=True, color=WHITE, align=PP_ALIGN.RIGHT)
add_oval(s5, Inches(1.12), Inches(2.14), Inches(0.14), Inches(0.14), fill_color=RED)
add_oval(s5, Inches(1.32), Inches(2.14), Inches(0.14), Inches(0.14), fill_color=YELLOW_BORDER)
add_oval(s5, Inches(1.52), Inches(2.14), Inches(0.14), Inches(0.14), fill_color=GREEN)

mock_rows = [
    ("شازده کوچولو (وزیری)  |  تعداد: ۱۰  |  ۱۸۰٬۰۰۰ ت", WHITE, TEXT_DARK, False),
    ("بوف کور (۲ چاپ در فاکتور) ➔ انتخاب ردیف ۴ یا ۹ ⚠", YELLOW_BG, NAVY, True),
    ("سمفونی مردگان  |  تعداد: ۸  |  ۲۴۰٬۰۰۰ ت", WHITE, TEXT_DARK, False),
    ("کیمیاگر  |  تعداد: ۱۲  |  ۲۱۰٬۰۰۰ ت", WHITE, TEXT_DARK, False),
]
for idx, (txt, rbg, rcol, is_warn) in enumerate(mock_rows):
    ry = 2.6 + idx * 0.48
    add_rect(s5, Inches(1.12), Inches(ry), Inches(4.1), Inches(0.4),
             fill_color=rbg, border_color=YELLOW_BORDER if is_warn else BORDER_GRAY, border_pt=1.2 if is_warn else 0.75, rounded=True)
    add_text_box(s5, Inches(1.2), Inches(ry + 0.05), Inches(3.92), Inches(0.32),
                 txt, size=10.2, bold=is_warn, color=rcol, align=PP_ALIGN.RIGHT)

dl_btn = add_rect(s5, Inches(1.12), Inches(4.62), Inches(2.35), Inches(0.38), fill_color=ORANGE, rounded=True)
dl_btn.adjustments[0] = 0.3
add_text_box(s5, Inches(1.15), Inches(4.67), Inches(2.28), Inches(0.3),
             "دانلود اکسل هلو / رادین", size=10.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_rect(s5, Inches(0.78), Inches(5.18), Inches(4.8), Inches(0.16), fill_color=SLATE_GRAY, rounded=True)

ph2 = add_rect(s5, Inches(5.45), Inches(2.85), Inches(1.25), Inches(2.45), fill_color=NAVY_LIGHT, border_color=ORANGE, border_pt=2.0, rounded=True)
ph2.adjustments[0] = 0.14
add_rect(s5, Inches(5.58), Inches(3.12), Inches(0.99), Inches(1.45), fill_color=WHITE, rounded=True)
add_rect(s5, Inches(5.68), Inches(3.28), Inches(0.79), Inches(0.85), fill_color=ORANGE_SOFT, border_color=ORANGE, border_pt=1.2, rounded=False)
add_text_box(s5, Inches(5.55), Inches(4.65), Inches(1.05), Inches(0.45),
             "فاکتور + بارکد\n(زنده)", size=9.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_text_box(s5, Inches(0.85), Inches(5.68), Inches(5.85), Inches(0.7),
             "همگام‌سازی آنی (Real-Time Sync): گوشی فاکتور و بارکد را ثبت می‌کند و مانیتور حسابداری لیست زنده و موارد نیازمند تأیید را نمایش می‌دهد.",
             size=12, bold=False, color=BORDER_GRAY, align=PP_ALIGN.RIGHT, line_spacing=1.35)

ux_items = [
    ("حذف انتقال دستی فایل", "دیگر نیازی به ارسال فایل اکسل با تلگرام یا کابل از گوشی به کامپیوتر نیست؛ لیست به‌صورت زنده روی مانیتور ظاهر می‌شود.", ORANGE),
    ("انتخاب سریع در حالت چندچاپی", "اگر یک کتاب در یک فاکتور دو چاپ داشته باشد، سیستم بر اساس قیمت تطبیق می‌دهد یا با یک لمس ردیف درست را مشخص می‌کند.", PURPLE),
    ("طراحی فارسی برای بازار سنتی", "رابط کاربری کاملاً راست‌چین، خلوت و بدون اصطلاحات فنی پیچیده تا انبارداران بدون نیاز به آموزش سنگین با آن کار کنند.", NAVY),
]

for idx, (t, d, acc) in enumerate(ux_items):
    uy = 1.65 + idx * 1.72
    add_rect(s5, Inches(7.2), Inches(uy), Inches(5.48), Inches(1.52), fill_color=WHITE, border_color=BORDER_GRAY, border_pt=1.0, rounded=True)
    add_rect(s5, Inches(12.56), Inches(uy), Inches(0.12), Inches(1.52), fill_color=acc, rounded=False)
    add_text_box(s5, Inches(7.4), Inches(uy + 0.16), Inches(5.0), Inches(0.4),
                 t, size=16.5, bold=True, color=NAVY, align=PP_ALIGN.RIGHT)
    add_text_box(s5, Inches(7.4), Inches(uy + 0.6), Inches(5.0), Inches(0.85),
                 d, size=13, bold=False, color=TEXT_DARK, align=PP_ALIGN.RIGHT, line_spacing=1.35)


# ==============================================================================
# SLIDE 6: TECH ARCHITECTURE & RISK MITIGATION (UPDATED: PRICE MATCHING & BARCODE LOOKUP)
# ==============================================================================
s6 = prs.slides.add_slide(blank_layout)
add_header_and_footer(s6, "۵. معماری فنی و مدیریت ریسک‌های بازار ایران",
                      "طراحی‌شده برای غلبه بر بدقلقی نرم‌افزارهای حسابداری ایرانی و ناپایداری اینترنت", 6)

# Right Column: Accounting Software Compatibility
add_rect(s6, Inches(6.85), Inches(1.65), Inches(5.83), Inches(5.05), fill_color=WHITE, border_color=BORDER_GRAY, border_pt=1.0, rounded=True)
add_rect(s6, Inches(6.85), Inches(1.65), Inches(5.83), Inches(0.65), fill_color=NAVY, rounded=False)
add_text_box(s6, Inches(7.05), Inches(1.78), Inches(5.4), Inches(0.42),
             "انطباق با سامانه‌های حسابداری (هلو، سپیدار، رادین و...)", size=16.5, bold=True, color=WHITE, align=PP_ALIGN.RIGHT)

add_bullets_in_box(s6, Inches(7.05), Inches(2.5), Inches(5.4), Inches(4.05), [
    ("انکودینگ بدون خطای فارسی", "خروجی اصلی با فرمت استاندارد اکسل و برای نسخه‌های قدیمی‌تر، فایل CSV با انکودینگ سالم فارسی جهت ایمپورت بی‌دردسر در نرم‌افزارهایی مانند هلو، سپیدار و رادین."),
    ("تفکیک چاپ‌ها و تطبیق قیمت", "استفاده از قیمت پشت جلد برای تطبیق خودکار بارکد با ردیف فاکتور و افزودن پسوند تمایزدهنده برای جلوگیری از تداخل چاپ‌های مختلف."),
    ("انطباق با کدینگ فروشگاه (Onboarding)", "آپلود یک‌باره فایل کدینگ فعلی انبار در روز اول تا کالاهای جدید دقیقاً در ادامه گروه و شماره سریال فروشگاه ساخته شوند."),
    ("دقت عملی روی فاکتور فارسی", "ترکیب هوش مصنوعی بینایی با هایلایت کردن موارد با اطمینان پایین جهت به صفر رساندن خطای ثبت.")
], size=13, bullet_color=ORANGE, space_after=10)

# Left Column: Resilience & Data Moat
add_rect(s6, Inches(0.65), Inches(1.65), Inches(5.83), Inches(5.05), fill_color=WHITE, border_color=BORDER_GRAY, border_pt=1.0, rounded=True)
add_rect(s6, Inches(0.65), Inches(1.65), Inches(5.83), Inches(0.65), fill_color=PURPLE, rounded=False)
add_text_box(s6, Inches(0.85), Inches(1.78), Inches(5.4), Inches(0.42),
             "منابع مرجع کتاب‌شناسی و تاب‌آوری زیرساختی", size=16.5, bold=True, color=WHITE, align=PP_ALIGN.RIGHT)

add_bullets_in_box(s6, Inches(0.85), Inches(2.5), Inches(5.4), Inches(4.05), [
    ("تأمین داده از مراجع رسمی کتاب", "استخراج خودکار شناسنامه دقیق همان چاپ و قطع (نویسنده، ناشر، قطع و وزن) بر اساس شابک بارکد از پایگاه‌های مرجع مانند خانه کتاب و کتابخانه ملی ایران."),
    ("اثر شبکه‌ای داده (Data Cache)", "ذخیره دائمی اطلاعات تأییدشده کاربران در دیتابیس مرکزی روی سرور داخلی برای افزایش سرعت و کاهش وابستگی به جستجوی مجدد."),
    ("معماری آفلاین (Offline-First PWA)", "در صورت قطعی اینترنت در پیک فروش (مهرماه)، عکس فاکتورها و اسکن‌ها در صف محلی گوشی ذخیره و با اتصال مجدد پردازش می‌شوند."),
    ("مسیر پایدار تأمین داده", "حرکت تدریجی به سمت اتصال مستقیم API با شرکت‌های بزرگ پخش کتاب و ناشران.")
], size=13, bullet_color=PURPLE, space_after=10)


# ==============================================================================
# SLIDE 7: TARGET MARKET (B2B)
# ==============================================================================
s7 = prs.slides.add_slide(blank_layout)
add_header_and_footer(s7, "۶. بازار هدف ما: تمرکز تخصصی بر کسب‌وکارهای کتاب",
                      "مخاطب ما «همه مردم» نیستند؛ تمرکز دقیق روی کسب‌وکارهای کتاب (B2B) با تنوع کالایی بالا", 7)

seg_cards = [
    ("کتاب‌فروشی‌های مستقل و محلی", "فروشگاه‌هایی که توان خرید ماژول‌های ۲۰ تا ۵۰ میلیونی حسابداری را ندارند اما مدام با ورود محموله‌های جدید کتاب درگیرند.", ORANGE),
    ("شهرکتاب‌ها و فروشگاه‌های بزرگ", "مجموعه‌هایی با هزاران عنوان کالا، چاپ‌های متعدد و تغییر قیمت‌های مداوم که به سرعت و دقت بالا در انبارداری نیاز دارند.", NAVY),
    ("شرکت‌های پخش و انبار ناشران", "مراکزی که روزانه حجم بالایی از کتاب را جابه‌جا می‌کنند و کوچک‌ترین خطای انسانی خسارت مالی سنگینی برایشان دارد.", PURPLE),
    ("کتاب‌فروشی‌های آنلاین", "فروشگاه‌هایی که برای ثبت هم‌زمان کالا در سیستم مالی و سایت، به اطلاعات کامل شناسنامه‌ای (نویسنده، ناشر، قطع و وزن) نیاز دارند.", GREEN),
]

gw = Inches(5.85)
gh = Inches(1.85)
for idx, (stitle, sdesc, sacc) in enumerate(seg_cards):
    row = idx // 2
    col = idx % 2
    gx = Inches(6.83) if col == 0 else Inches(0.65)
    gy = Inches(1.62) + row * Inches(2.08)
    add_rect(s7, gx, gy, gw, gh, fill_color=WHITE, border_color=BORDER_GRAY, border_pt=1.0, rounded=True)
    add_rect(s7, gx + gw - Inches(0.14), gy, Inches(0.14), gh, fill_color=sacc, rounded=False)
    add_text_box(s7, gx + Inches(0.25), gy + Inches(0.2), gw - Inches(0.6), Inches(0.42),
                 stitle, size=17.5, bold=True, color=NAVY, align=PP_ALIGN.RIGHT)
    add_text_box(s7, gx + Inches(0.25), gy + Inches(0.72), gw - Inches(0.6), Inches(1.0),
                 sdesc, size=13.5, bold=False, color=TEXT_DARK, align=PP_ALIGN.RIGHT, line_spacing=1.35)

add_rect(s7, Inches(0.65), Inches(5.9), Inches(12.03), Inches(0.92), fill_color=NAVY, rounded=True)
add_text_box(s7, Inches(8.8), Inches(6.05), Inches(3.55), Inches(0.6),
             "۵۰۰ تا ۱٬۵۰۰", size=28, bold=True, color=ORANGE, align=PP_ALIGN.CENTER)
add_rect(s7, Inches(8.65), Inches(6.08), Inches(0.03), Inches(0.56), fill_color=SLATE_GRAY, rounded=False)
add_text_box(s7, Inches(0.95), Inches(6.06), Inches(7.45), Inches(0.65),
             "اندازه بازار ورود (Beachhead Market): کتاب‌فروشی فعال، فروشگاه زنجیره‌ای و مرکز پخش مجهز به نرم‌افزار مالی در سراسر ایران.",
             size=14.5, bold=True, color=WHITE, align=PP_ALIGN.RIGHT, line_spacing=1.3)


# ==============================================================================
# SLIDE 8: BUSINESS MODEL & PRICING (1M / 3M / 350K)
# ==============================================================================
s8 = prs.slides.add_slide(blank_layout)
add_header_and_footer(s8, "۷. مدل درآمدی اشتراکی و توجیه اقتصادی",
                      "قیمت‌گذاری مبتنی بر ارزش‌آفرینی (Value-Based) با بازگشت سرمایه سریع برای مدیر فروشگاه", 8)

plans = [
    ("پلن پایه", "کتاب‌فروشی‌های مستقل", "۱ میلیون تومان / ماه", "یا ۱۰ میلیون تومان سالانه (با ۲ ماه رایگان)",
     ["ثبت تا ۱۰۰ برگه فاکتور در ماه", "اسکن بارکد مکمل نامحدود", "خروجی برای ۱ سامانه مالی (مانند هلو، سپیدار یا رادین)", "پشتیبانی آنلاین و آنبوردینگ کدینگ"],
     False, NAVY),
    ("پلن سازمانی", "شهرکتاب‌ها و شرکت‌های پخش", "۳ میلیون تومان / ماه", "یا ۳۰ میلیون تومان سالانه (با ۲ ماه رایگان)",
     ["ثبت نامحدود فاکتور پخش و بارکد", "چند کاربر هم‌زمان (انباردار + حسابدار)", "پشتیبانی از چند شابلون خروجی اکسل", "پشتیبانی اختصاصی و اولویت پردازش"],
     True, ORANGE),
    ("بسته شارژی فصلی", "مشتریان سنتی و پیک مهرماه", "۳۵۰ هزار تومان", "یک‌بار پرداخت — بدون محدودیت زمانی",
     ["ثبت ۵۰۰ عنوان کالا (فاکتور یا بارکد)", "رفع مقاومت در برابر اشتراک ماهانه", "مناسب بازه‌های شلوغ و نمایشگاه کتاب", "خروجی استاندارد هلو، سپیدار و رادین"],
     False, PURPLE),
]

pw = Inches(3.8)
pgap = Inches(0.31)
psx = Inches(12.68) - pw

for idx, (pname, psub, pprice, pyear, feats, featured, pcol) in enumerate(plans):
    px = psx - idx * (pw + pgap)
    py = Inches(1.55) if featured else Inches(1.75)
    ph = Inches(4.25) if featured else Inches(4.05)

    add_rect(s8, px, py, pw, ph, fill_color=WHITE,
             border_color=ORANGE if featured else BORDER_GRAY,
             border_pt=2.5 if featured else 1.0, rounded=True)

    if featured:
        b_tag = add_rect(s8, px + Inches(1.05), py - Inches(0.22), Inches(1.7), Inches(0.4), fill_color=ORANGE, rounded=True)
        b_tag.adjustments[0] = 0.4
        add_text_box(s8, px + Inches(1.05), py - Inches(0.16), Inches(1.7), Inches(0.32),
                     "پیشنهاد ویژه", size=11.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    add_text_box(s8, px + Inches(0.2), py + Inches(0.25), pw - Inches(0.4), Inches(0.42),
                 pname, size=19, bold=True, color=NAVY, align=PP_ALIGN.CENTER)
    add_text_box(s8, px + Inches(0.2), py + Inches(0.68), pw - Inches(0.4), Inches(0.32),
                 psub, size=12, bold=False, color=TEXT_MUTED, align=PP_ALIGN.CENTER)
    add_text_box(s8, px + Inches(0.15), py + Inches(1.08), pw - Inches(0.3), Inches(0.5),
                 pprice, size=21, bold=True, color=pcol, align=PP_ALIGN.CENTER)
    add_text_box(s8, px + Inches(0.15), py + Inches(1.55), pw - Inches(0.3), Inches(0.32),
                 pyear, size=11, bold=False, color=TEXT_MUTED, align=PP_ALIGN.CENTER)

    add_rect(s8, px + Inches(0.3), py + Inches(1.98), pw - Inches(0.6), Inches(0.02), fill_color=BORDER_GRAY, rounded=False)

    tb = s8.shapes.add_textbox(px + Inches(0.22), py + Inches(2.12), pw - Inches(0.44), Inches(1.85))
    tf = tb.text_frame
    tf.word_wrap = True
    for f_idx, f_txt in enumerate(feats):
        p = tf.paragraphs[0] if f_idx == 0 else tf.add_paragraph()
        set_rtl_paragraph(p, PP_ALIGN.RIGHT)
        p.space_after = Pt(5)
        r_chk = p.add_run()
        r_chk.text = "✓  "
        set_font(r_chk, size=12, bold=True, color=GREEN)
        r_f = p.add_run()
        r_f.text = f_txt
        set_font(r_f, size=12, bold=False, color=TEXT_DARK)

add_rect(s8, Inches(0.65), Inches(6.02), Inches(12.03), Inches(0.82), fill_color=ORANGE_SOFT, border_color=ORANGE, border_pt=1.2, rounded=True)
add_text_box(s8, Inches(0.9), Inches(6.16), Inches(11.55), Inches(0.55),
             "۱۴ روز تست رایگان (Free Trial)  |  توجیه اقتصادی (ROI): هزینه اشتراک پایه معادل تنها ۱ تا ۱.۵ روز حقوق یک کارمند است، اما ۳ تا ۴ برابر ارزش زمانی و مالی برمی‌گرداند.",
             size=13.5, bold=True, color=NAVY, align=PP_ALIGN.RIGHT)


# ==============================================================================
# SLIDE 9: TEAM, FOUNDER-MARKET FIT & MVP
# ==============================================================================
s9 = prs.slides.add_slide(blank_layout)
add_header_and_footer(s9, "۸. مزیت بنیان‌گذار، تعهد اجرایی و وضعیت MVP",
                      "سرمایه‌گذاری روی تیمِ پایِ کار با دسترسی مستقیم به آزمایشگاه واقعی بازار", 9)

add_rect(s9, Inches(6.85), Inches(1.65), Inches(5.83), Inches(2.35), fill_color=WHITE, border_color=BORDER_GRAY, border_pt=1.0, rounded=True)
add_rect(s9, Inches(12.54), Inches(1.65), Inches(0.14), Inches(2.35), fill_color=ORANGE, rounded=False)
add_text_box(s9, Inches(7.1), Inches(1.85), Inches(5.25), Inches(0.42),
             "پوست در بازی (Skin in the Game)", size=17.5, bold=True, color=NAVY, align=PP_ALIGN.RIGHT)
add_text_box(s9, Inches(7.1), Inches(2.35), Inches(5.25), Inches(1.5),
             "اولین مشتری و آزمایشگاه واقعی بوک‌سینک، کتاب‌فروشی تحت مدیریت همسر بنیان‌گذار است. این پیوند مستقیم باعث شناخت عمیق صنف، تست روزمره و تعهد تمام‌وقت در برابر مقاومت اولیه بازار سنتی می‌شود.",
             size=13.5, bold=False, color=TEXT_DARK, align=PP_ALIGN.RIGHT, line_spacing=1.4)

add_rect(s9, Inches(6.85), Inches(4.25), Inches(5.83), Inches(2.4), fill_color=WHITE, border_color=BORDER_GRAY, border_pt=1.0, rounded=True)
add_rect(s9, Inches(12.54), Inches(4.25), Inches(0.14), Inches(2.4), fill_color=PURPLE, rounded=False)
add_text_box(s9, Inches(7.1), Inches(4.45), Inches(5.25), Inches(0.42),
             "توانمندی ترکیبی (محصول + فنی)", size=17.5, bold=True, color=NAVY, align=PP_ALIGN.RIGHT)
add_text_box(s9, Inches(7.1), Inches(4.95), Inches(5.25), Inches(1.55),
             "بنیان‌گذار در کنار تسلط بر طراحی UX و بازار کتاب، شخصاً در حال یادگیری برنامه‌نویسی است و نسخه اولیه (MVP) را با ابزارهای هوش مصنوعی پیش می‌برد؛ در فاز تجاری‌سازی نیز توان مدیریت فنی و جذب CTO را دارد.",
             size=13.5, bold=False, color=TEXT_DARK, align=PP_ALIGN.RIGHT, line_spacing=1.4)

add_rect(s9, Inches(0.65), Inches(1.65), Inches(5.83), Inches(5.0), fill_color=NAVY, rounded=True)
add_text_box(s9, Inches(0.95), Inches(1.92), Inches(5.2), Inches(0.45),
             "وضعیت فعلی (MVP) و نقشه راه ۳ ماهه", size=18.5, bold=True, color=WHITE, align=PP_ALIGN.RIGHT)
add_rect(s9, Inches(4.65), Inches(2.45), Inches(1.5), Inches(0.05), fill_color=ORANGE, rounded=False)

mvp_steps = [
    ("فاز فعلی (اثبات کانسپت)", "اتصال به داده‌های خانه کتاب و کتابخانه ملی و تولید خروجی اکسل استاندارد برای سامانه‌هایی مانند هلو، سپیدار و رادین."),
    ("ماه ۱ تا ۳ (پایلوت میدانی)", "اجرای آزمایشی روی محموله‌های واقعی در کتاب‌فروشی همسر جهت ثبت دقیق زمان صرفه‌جویی‌شده و رفع خطاهای ایمپورت."),
    ("ماه ۴ تا ۱۲ (تجاری‌سازی)", "تکمیل معماری Offline-First و جذب ۱۰۰ کتاب‌فروشی و مرکز پخش پرداخت‌کننده.")
]
tb_m = s9.shapes.add_textbox(Inches(0.95), Inches(2.7), Inches(5.2), Inches(2.65))
tf_m = tb_m.text_frame
tf_m.word_wrap = True
for idx, (mh, mb) in enumerate(mvp_steps):
    p = tf_m.paragraphs[0] if idx == 0 else tf_m.add_paragraph()
    set_rtl_paragraph(p, PP_ALIGN.RIGHT)
    p.space_after = Pt(10)
    p.line_spacing = 1.3
    r1 = p.add_run()
    r1.text = "▸ " + mh + ": "
    set_font(r1, size=13.5, bold=True, color=ORANGE)
    r2 = p.add_run()
    r2.text = mb
    set_font(r2, size=13, bold=False, color=BORDER_GRAY)

demo_btn = add_rect(s9, Inches(1.45), Inches(5.65), Inches(4.2), Inches(0.68), fill_color=ORANGE, rounded=True)
demo_btn.adjustments[0] = 0.35
add_text_box(s9, Inches(1.55), Inches(5.79), Inches(4.0), Inches(0.42),
             "مشاهده دموی زنده خروجی اکسل  ←", size=15.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)


# ==============================================================================
# SLIDE 10: THE ASK & USE OF FUNDS (NATIVE DOUGHNUT CHART)
# ==============================================================================
s10 = prs.slides.add_slide(blank_layout)
add_header_and_footer(s10, "۹. درخواست سرمایه‌گذاری (The Ask) و مسیر سودآوری",
                      "باند فرود ۱۲ ماهه برای رسیدن به ۱۰۰ مشتری فعال و سودآوری عملیاتی", 10)

kpis = [
    ("سرمایه درخواستی (Pre-Seed)", "۱ میلیارد تومان", "در ازای ۱۵ تا ۲۰ درصد سهام (ارزش‌گذاری ۴ تا ۵ میلیارد)", NAVY, WHITE, ORANGE),
    ("نقطه سربه‌سر عملیاتی", "فقط ۶۰ مشتری فعال", "پوشش کامل هزینه ماهانه ۸۳.۳ میلیونی سال اول (میانگین ۱.۴ میلیون)", WHITE, NAVY, ORANGE),
    ("هدف پایان سال اول (۱۰۰ مشتری)", "۱۴۰ میلیون درآمد ماهانه", "معادل ۵۶.۷ میلیون تومان سود خالص ماهانه (حاشیه سود ۴۰.۵٪)", WHITE, NAVY, GREEN),
]

for idx, (kl, kv, ks, kbg, ktcol, kvcol) in enumerate(kpis):
    ky = 1.62 + idx * 1.72
    add_rect(s10, Inches(7.15), Inches(ky), Inches(5.53), Inches(1.52), fill_color=kbg,
             border_color=BORDER_GRAY if kbg == WHITE else None, border_pt=1.0, rounded=True)
    if kbg == WHITE:
        add_rect(s10, Inches(12.54), Inches(ky), Inches(0.14), Inches(1.52), fill_color=kvcol, rounded=False)
    add_text_box(s10, Inches(7.35), Inches(ky + 0.14), Inches(5.05), Inches(0.35),
                 kl, size=13, bold=True, color=SLATE_GRAY if kbg == NAVY else TEXT_MUTED, align=PP_ALIGN.RIGHT)
    add_text_box(s10, Inches(7.35), Inches(ky + 0.48), Inches(5.05), Inches(0.5),
                 kv, size=23, bold=True, color=kvcol, align=PP_ALIGN.RIGHT)
    add_text_box(s10, Inches(7.35), Inches(ky + 1.03), Inches(5.05), Inches(0.38),
                 ks, size=11.5, bold=False, color=BORDER_GRAY if kbg == NAVY else TEXT_DARK, align=PP_ALIGN.RIGHT)

add_rect(s10, Inches(0.65), Inches(1.62), Inches(6.15), Inches(5.03), fill_color=WHITE, border_color=BORDER_GRAY, border_pt=1.0, rounded=True)
add_text_box(s10, Inches(0.85), Inches(1.78), Inches(5.75), Inches(0.42),
             "توزیع محل مصرف سرمایه ۱ میلیارد تومانی", size=16.5, bold=True, color=NAVY, align=PP_ALIGN.RIGHT)

chart_data = CategoryChartData()
chart_data.categories = [
    "توسعه فنی و هوش مصنوعی (۴۵۰م)",
    "بازاریابی و فروش حضوری (۲۵۰م)",
    "آنبوردینگ و پشتیبانی (۱۵۰م)",
    "حقوقی و ذخیره اضطراری (۱۵۰م)"
]
chart_data.add_series("محل مصرف", (45, 25, 15, 15))

chart_shape = s10.shapes.add_chart(
    XL_CHART_TYPE.DOUGHNUT, Inches(0.85), Inches(2.25), Inches(5.75), Inches(4.25), chart_data
)
chart = chart_shape.chart
chart.has_title = False
chart.has_legend = True
chart.legend.position = XL_LEGEND_POSITION.BOTTOM
chart.legend.include_in_layout = False
chart.legend.font.name = FONT_FA
chart.legend.font.size = Pt(10.5)
chart.legend.font.color.rgb = TEXT_DARK

plot = chart.plots[0]
plot.has_data_labels = True
data_labels = plot.data_labels
data_labels.show_percentage = True
data_labels.show_value = False
data_labels.show_category_name = False
data_labels.font.name = FONT_FA
data_labels.font.size = Pt(12)
data_labels.font.bold = True
data_labels.font.color.rgb = WHITE

slice_colors = [NAVY, ORANGE, PURPLE, SLATE_GRAY]
series = plot.series[0]
for i, col in enumerate(slice_colors):
    pt = series.points[i]
    pt.format.fill.solid()
    pt.format.fill.fore_color.rgb = col

output_path = "BookSync-Pitch-Deck-v4.pptx"
prs.save(output_path)
print("Saved successfully:", output_path, "Size:", os.path.getsize(output_path), "bytes")

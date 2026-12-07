# -*- coding: utf-8 -*-
"""Build the Persian (RTL) RCA report PowerPoint for the SMD line defects."""

import os
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from lxml import etree

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "report", "SMD_RCA_Report.pptx")

# ------------------------------------------------------------------ colors
NAVY = RGBColor(0x0B, 0x3D, 0x5C)
NAVY2 = RGBColor(0x14, 0x5A, 0x84)
ORANGE = RGBColor(0xE8, 0x6C, 0x00)
RED = RGBColor(0xC0, 0x39, 0x2B)
GREEN = RGBColor(0x1E, 0x84, 0x4E)
DARK = RGBColor(0x2B, 0x2B, 0x2B)
GRAY = RGBColor(0x59, 0x59, 0x59)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT = RGBColor(0xEE, 0xF3, 0xF7)
LIGHT2 = RGBColor(0xF7, 0xF9, 0xFB)
BORDER = RGBColor(0xC8, 0xD4, 0xDE)

FONT = "Tahoma"
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)


# ------------------------------------------------------------------ helpers
def set_cs_font(run, name=FONT):
    """Set complex-script (Arabic/Persian) typeface on a run."""
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:cs", "a:ea"):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", name)


def style_run(run, size=14, bold=False, color=DARK, italic=False):
    f = run.font
    f.name = FONT
    f.size = Pt(size)
    f.bold = bold
    f.italic = italic
    f.color.rgb = color
    set_cs_font(run)


def rtl_para(p, align=PP_ALIGN.RIGHT):
    p.alignment = align
    pPr = p._p.get_or_add_pPr()
    pPr.set("rtl", "1")


def add_textbox(slide, x, y, w, h, anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(0.06)
    tf.margin_right = Inches(0.06)
    tf.margin_top = Inches(0.03)
    tf.margin_bottom = Inches(0.03)
    return tb, tf


def write_lines(tf, lines, size=14, color=DARK, bold=False, align=PP_ALIGN.RIGHT,
                space_after=6, space_before=0, first=True):
    """lines: list of str or (text, {opts}) tuples."""
    for i, item in enumerate(lines):
        if isinstance(item, tuple):
            text, opts = item
        else:
            text, opts = item, {}
        p = tf.paragraphs[0] if (i == 0 and first) else tf.add_paragraph()
        rtl_para(p, opts.get("align", align))
        p.space_after = Pt(opts.get("space_after", space_after))
        p.space_before = Pt(opts.get("space_before", space_before))
        run = p.add_run()
        run.text = text
        style_run(run,
                  size=opts.get("size", size),
                  bold=opts.get("bold", bold),
                  color=opts.get("color", color))
    return tf


def add_rect(slide, x, y, w, h, fill=NAVY, line=None, shape=MSO_SHAPE.RECTANGLE):
    sp = slide.shapes.add_shape(shape, x, y, w, h)
    sp.fill.solid()
    sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line
        sp.line.width = Pt(0.75)
    sp.shadow.inherit = False
    return sp


_PAGE = {"n": 2}


def new_slide(prs, title=None, subtitle=None, page=None):
    """Add a slide; page numbers are assigned automatically (title slide = 1)."""
    n = _PAGE["n"]
    _PAGE["n"] += 1
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    # top bar
    bar = add_rect(slide, 0, 0, SLIDE_W, Inches(0.95), fill=NAVY)
    if title is not None:
        tb, tf = add_textbox(slide, Inches(0.35), Inches(0.08),
                             SLIDE_W - Inches(2.0), Inches(0.8),
                             anchor=MSO_ANCHOR.MIDDLE)
        lines = [(title, {"size": 26, "bold": True, "color": WHITE,
                          "align": PP_ALIGN.RIGHT, "space_after": 0})]
        if subtitle:
            lines.append((subtitle, {"size": 13, "bold": False,
                                     "color": RGBColor(0xBF, 0xD8, 0xEA),
                                     "align": PP_ALIGN.RIGHT, "space_after": 0,
                                     "space_before": 2}))
        write_lines(tf, lines, first=True)
    # accent strip
    add_rect(slide, 0, Inches(0.95), SLIDE_W, Inches(0.06), fill=ORANGE)
    tb, tf = add_textbox(slide, SLIDE_W - Inches(1.0), SLIDE_H - Inches(0.42),
                         Inches(0.7), Inches(0.3))
    write_lines(tf, [(str(n), {"size": 11, "color": GRAY,
                               "align": PP_ALIGN.CENTER, "space_after": 0})])
    return slide


def add_bullets(slide, x, y, w, h, items, size=14, color=DARK, title=None,
                title_color=NAVY, title_size=17, fill=None, line=None,
                space_after=4):
    if fill is not None:
        add_rect(slide, x, y, w, h, fill=fill, line=line)
    tb, tf = add_textbox(slide, x + Inches(0.12), y + Inches(0.08),
                         w - Inches(0.24), h - Inches(0.16))
    lines = []
    if title:
        lines.append((title, {"size": title_size, "bold": True,
                              "color": title_color, "space_after": 6}))
    for it in items:
        if isinstance(it, tuple):
            txt, opts = it
        else:
            txt, opts = it, {}
        o = {"size": size, "color": color, "space_after": space_after}
        o.update(opts)
        lines.append((txt, o))
    write_lines(tf, lines)
    return tf


def add_table(slide, x, y, w, h, data, col_widths=None, header_fill=NAVY,
              font_size=12, header_size=12.5, row_h=None):
    rows = len(data)
    cols = len(data[0])
    shape = slide.shapes.add_table(rows, cols, x, y, w, h)
    tbl = shape.table
    if col_widths:
        total = sum(col_widths)
        for i, cw in enumerate(col_widths):
            tbl.columns[i].width = Emu(int(w * cw / total))
    if row_h:
        for i in range(rows):
            tbl.rows[i].height = row_h
    for r, row in enumerate(data):
        for c, val in enumerate(row):
            cell = tbl.cell(r, c)
            cell.margin_left = Inches(0.06)
            cell.margin_right = Inches(0.06)
            cell.margin_top = Inches(0.03)
            cell.margin_bottom = Inches(0.03)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            rtl_para(p, PP_ALIGN.CENTER if r == 0 else PP_ALIGN.RIGHT)
            run = p.add_run()
            run.text = str(val)
            if r == 0:
                style_run(run, size=header_size, bold=True, color=WHITE)
                cell.fill.solid()
                cell.fill.fore_color.rgb = header_fill
            else:
                style_run(run, size=font_size, bold=False,
                          color=DARK if r % 2 else RGBColor(0x1A, 0x1A, 0x1A))
                cell.fill.solid()
                cell.fill.fore_color.rgb = WHITE if r % 2 else LIGHT2
    return tbl


def add_photo_cell(slide, path, x, y, cell_w, cell_h, caption):
    """Fit a 16:9 photo into the cell (by height) and put a caption below."""
    from PIL import Image
    with Image.open(path) as im:
        iw, ih = im.size
    img_h = cell_h - Inches(0.52)          # leave room for caption
    img_w = int(img_h * iw / ih)
    max_w = int(cell_w - Inches(0.1))
    if img_w > max_w:
        img_w = max_w
        img_h = int(img_w * ih / iw)
    px = x + int((cell_w - img_w) / 2)
    py = y
    # frame
    add_rect(slide, px - Emu(9525 * 3), py - Emu(9525 * 3),
             img_w + Emu(9525 * 6), img_h + Emu(9525 * 6),
             fill=WHITE, line=BORDER)
    slide.shapes.add_picture(path, px, py, img_w, img_h)
    tb, tf = add_textbox(slide, x, py + img_h + Inches(0.06),
                         cell_w, Inches(0.44))
    write_lines(tf, [(caption, {"size": 11.5, "bold": True, "color": NAVY,
                                "align": PP_ALIGN.CENTER, "space_after": 0})])


# ================================================================== content
# مرحله‌های جمع‌آوری اطلاعات: (عنوان مرحله، لیست (پارامتر، هدف/استاندارد))
STAGES = [
    ("مرحله ۱ — خط، مواد و شیفت", [
        ("تاریخ / شیفت / اپراتور", "ثبت برای هر شیفت"),
        ("دستگاه P&P و وضعیت کالیبراسیون", "SM481/SM471 — کالیبراسیون روزانه"),
        ("خمیر لحیم: برند، تاریخ انقضا، آم‌است", "آم‌است ≤ ۲۴ ساعت، تاریخ معتبر"),
        ("منبع قطعه (نواری/لوله‌ای) و سلامت نوار", "both — جیب قطعه بدون آسیب"),
        ("کنترل MSL: بلیستر / بیک‌ووک", "طبق زمان‌بندی سازنده"),
        ("دما و رطوبت محیط", "دما ۲۲–۲۵°C"),
        ("عیوب ثبت‌شده شیفت قبل (Pareto)", "مبنای مقایسه شیفت جاری"),
    ]),
    ("مرحله ۲ — چاپ خمیر (SPI)", [
        ("استنسیل: ضخامت و نوع برش", "AR ≥ ۰٫۶۶ (IPC-7525B)"),
        ("تراز استنسیل با پد / fiducial", "انحراف < ۲۵٪ عرض پد"),
        ("تمیزکاری کف و آپرچر استنسیل", "طبق برنامه — بعد از هر n برد"),
        ("فشار و سرعت تیغه (سکویی)", "طبق داده فنی خمیر"),
        ("SPI: حجم خمیر روی پد", "۸۵–۱۱۵٪ هدف (±۱۵٪)"),
        ("آپرچر مسدود یا ناقص", "صفر"),
        ("پد بدون خمیر (Missing)", "صفر"),
    ]),
    ("مرحله ۳ — پلیس SM481", [
        ("شماره نازل‌های در حال استفاده و وضعیت سطح مکش", "تمیز، بدون سایش/انسداد"),
        ("مقدار خلأ هر نازل نسبت به baseline", "در محدوده مرجع"),
        ("کالیبراسیون Z / pickup / head / C-V offset", "تکرارپذیری محور Z ±۰٫۰۱mm"),
        ("فیدر: pitch، دندانه سپروک، cover tape، قفل", "بدون لغزش (آزمون swap)"),
        ("tolerance بینایی — آیا تغییر کرده؟", "بدون افزایش برای رفع آلارم"),
        ("rejectهای ماشین در شیفت (تعداد/نوع)", "ثبت و تحلیل بر اساس نازل/فیدر"),
        ("دمای محیط نسبت به دمای کالیبراسیون", "±۴°C برای پیچ ریز (<۰٫۴mm)"),
    ]),
    ("مرحله ۴ — رفلو (oven)", [
        ("پروفایل ثبت‌شده این شیفت (شماره فایل)", "داخل پنجره داده خمیر"),
        ("نرخ گرمایش (ramp)", "۱٫۵–۳ °C/s"),
        ("ناحیه soak", "۱۷۰–۱۹۰°C به مدت ۶۰–۱۲۰s (SAC305)"),
        ("دمای پیک", "۲۳۵–۲۵۰ °C"),
        ("زمان بالاتر از مایع‌شدن (TAL)", "۵۰–۷۰s"),
        ("ΔT بین کوچک‌ترین و بزرگ‌ترین جرم حرارتی", "≤ ۵ °C"),
        ("تغییرات اخیر (مواد/سرعت نوار/نیتروژن)", "ثبت هر تغییر قبل از اجرا"),
    ]),
    ("مرحله ۵ — بازرسی و تست", [
        ("مرحله کشف عیب (چشمی / AOI / ICT / FCT)", "mixed — ثبت دقیق مرحله"),
        ("Pareto عیوب این شیفت", "اولویت با ۲۰٪ عیب پرتکرار"),
        ("تعداد عیوب پایه IC (تفکیک‌شده)", "شاخص اصلی این گزارش"),
        ("FPY و نرخ تجدیدکاری", "FPY ≥ ۹۵٪ — rework < ۲٪"),
        ("نرخ false call دستگاه AOI", "< ۵٪"),
        ("نتیجه ICT / FCT", "صفر خرابی پنهان"),
        ("محل تکرار عیب روی برد (نقشه عیب)", "شناسایی الگوی تکرار"),
    ]),
    ("مرحله ۶ — عکس، نمونه و برداشت‌ها", [
        ("عکس‌های جدید (نام فایل، محل، بزرگ‌نمایی)", "آرشیو در مخزن پروژه"),
        ("نمونه‌های فیزیکی نگهداری‌شده", "برای مقایسه و آزمایش مجدد"),
        ("مقایسه با عکس‌های قبلی", "آیا عیب تکراری/مشترک است؟"),
        ("تغییرات انجام‌شده پس از هر اقدام", "ثبت وضعیت قبل / بعد"),
        ("برداشت کلیدی شما از این مرحله", "چند خط — الزامی"),
        ("سؤالات و ابهامات باز", "برای جلسه پیگیری بعدی"),
    ]),
]


def build():
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    # ---------------------------------------------------------- 1. title
    s = prs.slides.add_slide(prs.slide_layouts[6])
    add_rect(s, 0, 0, SLIDE_W, SLIDE_H, fill=NAVY)
    add_rect(s, 0, Inches(4.62), SLIDE_W, Inches(0.08), fill=ORANGE)
    tb, tf = add_textbox(s, Inches(0.9), Inches(1.6), Inches(11.5), Inches(2.9))
    write_lines(tf, [
        ("گزارش تحلیل و ریشه‌یابی عیوب خط SMD", {"size": 40, "bold": True,
                                                "color": WHITE,
                                                "align": PP_ALIGN.CENTER,
                                                "space_after": 10}),
        ("قطعه‌گذاری ماشینی — بردهای جلوآمپر خودرو و بوردهای BCMI / NBCM",
         {"size": 20, "bold": False, "color": RGBColor(0xBF, 0xD8, 0xEA),
          "align": PP_ALIGN.CENTER, "space_after": 6}),
        ("ماشین قطعه‌گذار: Samsung SM481  |  بررسی تطبیقی: SM471",
         {"size": 17, "bold": False, "color": RGBColor(0x9F, 0xC5, 0xE0),
          "align": PP_ALIGN.CENTER, "space_after": 6}),
        ("۷ آذر ۱۴۰۵", {"size": 16, "bold": True, "color": ORANGE,
                        "align": PP_ALIGN.CENTER, "space_after": 0}),
    ])
    tb, tf = add_textbox(s, Inches(0.9), Inches(6.4), Inches(11.5), Inches(0.6))
    write_lines(tf, [("بر اساس بازرسی میکروسکوپی ۲۲ نمونه عکس از خط تولید + استانداردهای IPC + راهنمای فنی Samsung/Hanwha",
                      {"size": 13, "color": RGBColor(0x8F, 0xB4, 0xCE),
                       "align": PP_ALIGN.CENTER, "space_after": 0})])

    # ---------------------------------------------------------- 2. TOC
    s = new_slide(prs, "فهرست مطالب")
    left_items = [
        "۱. زمینه و اطلاعات فرآیند",
        "۲. روش بررسی و دامنه کار",
        "۳. چارچوب جمع‌آوری اطلاعات مرحله‌به‌مرحله",
        "۴. ثبت داده در ۶ مرحله (جدول‌های قابل تکمیل)",
        "۵. طبقه‌بندی عیوب مشاهده‌شده",
        "۶. گالری شواهد عکسبرداری",
        "۷. تحلیل ریشه‌ای — ماهیت مرگب 5M",
    ]
    right_items = [
        "۸. ریشه‌های هر گروه عیب",
        "۹. نقاط تنظیم حساس SM481 / SM471",
        "۱۰. تجربه و بنچ‌مارک شرکت‌های معتبر دنیا",
        "۱۱. برنامه اقدام اصلاحی (8D)",
        "۱۲. چک‌لیست بازرسی و عیب‌یابی",
        "۱۳. شاخص‌های کلیدی عملکرد (KPI)",
        "۱۴. یادداشت‌ها و برداشت‌های شما",
        "۱۵. جمع‌بندی و منابع",
    ]
    add_bullets(s, Inches(6.85), Inches(1.4), Inches(6.1), Inches(5.4),
                [(t, {"size": 15.5, "space_after": 11}) for t in left_items],
                fill=LIGHT, line=BORDER, title="بخش اول", title_size=18)
    add_bullets(s, Inches(0.4), Inches(1.4), Inches(6.1), Inches(5.4),
                [(t, {"size": 15.5, "space_after": 11}) for t in right_items],
                fill=LIGHT, line=BORDER, title="بخش دوم", title_size=18)

    # ---------------------------------------------------------- 3. background
    s = new_slide(prs, "۱. زمینه و اطلاعات فرآیند")
    add_bullets(s, Inches(6.85), Inches(1.35), Inches(6.1), Inches(5.5), [
        ("منبع قطعه: both (نواری / لوله‌ای)", {"bold": True, "color": NAVY, "size": 16}),
        "دستگاه Pick & Place: Samsung SM481",
        "مرحله کشف عیب: mixed (بازرسی چشمی، AOI، تست)",
        "نوع عیب: mixed — با تمرکز ویژه بر عیوب پایه IC",
        "ماشین‌های مورد بررسی تطبیقی: SM481 و SM471",
    ], title="اطلاعات فرآیند (ثبت‌شده از گفتگوی کارشناسی)", fill=LIGHT, line=BORDER)
    add_bullets(s, Inches(0.4), Inches(1.35), Inches(6.1), Inches(5.5), [
        "جلوآمپرهای ۲۰۷، دنا، تارا، DENA",
        "بوردهای BCMI و NBCM",
        ("مجموعاً ۲۲ عکس میکروسکوپی از عیوب واقعی تولید",
         {"bold": True, "color": RED, "size": 15}),
        "عیوب در چند مرحله و با انواع متفاوت گزارش شده (mixed)",
        "محصولات خودرویی → الزام کیفی بالا (IPC-A-610 کلاس ۲/۳)",
    ], title="محصولات و دامنه بررسی", fill=LIGHT, line=BORDER)

    # ---------------------------------------------------------- 4. method
    s = new_slide(prs, "۲. روش بررسی و دامنه کار")
    steps = [
        ("۱. مستندسازی", "عکسبرداری میکروسکوپی ۲۲ نمونه از ۶ خانواده محصول و طبقه‌بندی بصری عیوب"),
        ("۲. استاندارد", "طبقه‌بندی بر اساس IPC-A-610 (قبول‌پذیری) و IPC-7525/7527 (چاپ خمیر)"),
        ("۳. تحلیل ریشه‌ای", "ماهیت مرگب 5M (ماشین، متریال، روش، اندازه‌گیری، محیط/نیرو) + 5-Why"),
        ("۴. تطبیق با دستگاه", "ارزیابی نقاط تنظیم حساس SM481/SM471: نازل، خلأ، Z، فیدر، بینایی"),
        ("۵. بنچ‌مارک صنعت", "مقایسه با تجربه شرکت‌های معتبر EMS و استانداردهای IPC/SMTA"),
        ("۶. اقدام", "برنامه 8D، چک‌لیست شیفتی و شاخص‌های کلیدی برای پایش مستمر"),
    ]
    x0, y0 = Inches(0.4), Inches(1.35)
    cw, ch = Inches(4.12), Inches(2.55)
    gap = Inches(0.14)
    for i, (t, d) in enumerate(steps):
        col = i % 3
        row = i // 3
        x = x0 + col * (cw + gap)
        y = y0 + row * (ch + Inches(0.25))
        add_rect(s, x, y, cw, ch, fill=LIGHT, line=BORDER)
        add_rect(s, x, y, cw, Inches(0.5), fill=NAVY2)
        tb, tf = add_textbox(s, x + Inches(0.1), y + Inches(0.03),
                             cw - Inches(0.2), Inches(0.45),
                             anchor=MSO_ANCHOR.MIDDLE)
        write_lines(tf, [(t, {"size": 15, "bold": True, "color": WHITE,
                              "align": PP_ALIGN.CENTER, "space_after": 0})])
        tb, tf = add_textbox(s, x + Inches(0.12), y + Inches(0.62),
                             cw - Inches(0.24), ch - Inches(0.72))
        write_lines(tf, [(d, {"size": 13.5, "color": DARK,
                              "align": PP_ALIGN.RIGHT, "space_after": 0})])

    # ------------------------------------------------- 3. data-collection frame
    s = new_slide(prs, "۳. چارچوب جمع‌آوری اطلاعات مرحله‌به‌مرحله",
                  "اطلاعات خط را قدم‌به‌قدم جمع کنید، در جدول‌های مرحله ۴ تکمیل کنید و برداشت خود را بنویسید")
    steps = [
        ("مرحله ۱ — خط، مواد و شیفت",
         "شیفت، دستگاه، خمیر لحیم، منبع قطعه، MSL، دما/رطوبت، عیوب شیفت قبل"),
        ("مرحله ۲ — چاپ خمیر",
         "استنسیل، تراز، تمیزکاری، فشار تیغه، خروجی SPI (حجم ±۱۵٪)"),
        ("مرحله ۳ — پلیس SM481",
         "نازل، خلأ، کالیبراسیون Z، فیدر، tolerance بینایی، rejectهای ماشین"),
        ("مرحله ۴ — رفلو",
         "پروفایل دما: ramp، soak، پیک، TAL، ΔT برد، تغییرات اخیر"),
        ("مرحله ۵ — بازرسی و تست",
         "مرحله کشف عیب، Pareto، FPY، AOI/ICT/FCT، نقشه تکرار عیب"),
        ("مرحله ۶ — عکس، نمونه و برداشت‌ها",
         "عکس‌های جدید، نمونه فیزیکی، مقایسه قبل/بعد، برداشت کلیدی شما"),
    ]
    x0, y0 = Inches(0.4), Inches(1.35)
    cw, ch = Inches(4.12), Inches(2.55)
    gap = Inches(0.14)
    for i, (t, d) in enumerate(steps):
        col = i % 3
        row = i // 3
        x = x0 + col * (cw + gap)
        y = y0 + row * (ch + Inches(0.25))
        add_rect(s, x, y, cw, ch, fill=LIGHT, line=BORDER)
        add_rect(s, x, y, cw, Inches(0.5), fill=GREEN)
        tb, tf = add_textbox(s, x + Inches(0.1), y + Inches(0.03),
                             cw - Inches(0.2), Inches(0.45),
                             anchor=MSO_ANCHOR.MIDDLE)
        write_lines(tf, [(t, {"size": 14, "bold": True, "color": WHITE,
                              "align": PP_ALIGN.CENTER, "space_after": 0})])
        tb, tf = add_textbox(s, x + Inches(0.12), y + Inches(0.62),
                             cw - Inches(0.24), ch - Inches(0.72))
        write_lines(tf, [(d, {"size": 13, "color": DARK,
                              "align": PP_ALIGN.RIGHT, "space_after": 0})])
    tb, tf = add_textbox(s, Inches(0.4), Inches(6.85), Inches(12.53), Inches(0.5))
    write_lines(tf, [("خروجی هر مرحله: تکمیل جدول مربوطه + ثبت برداشت در اسلاید «یادداشت‌ها» (بخش ۱۴) + آرشیو عکس/فایل در مخزن پروژه.",
                      {"size": 13, "bold": True, "color": NAVY,
                       "align": PP_ALIGN.CENTER, "space_after": 0})])

    # ------------------------------------------------- 4. stage data tables
    PALE_YELLOW = RGBColor(0xFF, 0xF6, 0xDC)
    fa = "۰۱۲۳۴۵۶۷۸۹"
    for idx, (stage_name, rows_def) in enumerate(STAGES, start=1):
        s = new_slide(prs, f"۴-{fa[idx]}. جمع‌آوری اطلاعات — {stage_name}",
                      "جدول قابل تکمیل: ستون‌های زرد را در PowerPoint پر کنید (مرحله به مرحله)")
        data = [["پارامتر / آیتم", "هدف / استاندارد",
                 "مقدار مشاهده‌شده", "برداشت / اقدام شما"]]
        for param, target in rows_def:
            data.append([param, target, "", ""])
        tbl = add_table(s, Inches(0.4), Inches(1.4), Inches(12.53),
                        Inches(0.55) * len(data), data,
                        col_widths=[30, 30, 20, 20], font_size=12,
                        header_size=12.5, row_h=Inches(0.55))
        for r in range(1, len(data)):
            for c in (2, 3):
                cell = tbl.cell(r, c)
                cell.fill.solid()
                cell.fill.fore_color.rgb = PALE_YELLOW
        note_y = Inches(1.4) + Inches(0.55) * len(data) + Inches(0.2)
        tb, tf = add_textbox(s, Inches(0.4), note_y, Inches(12.53), Inches(0.7))
        write_lines(tf, [
            (f"✔ پس از تکمیل این مرحله، برداشت کلیدی خود را در اسلاید «یادداشت‌ها و برداشت‌های شما» نیز بنویسید — نسخه اکسل همراه: report/data_collection_form.xlsx",
             {"size": 12.5, "bold": True, "color": NAVY,
              "align": PP_ALIGN.CENTER, "space_after": 0})])

    # ---------------------------------------------------------- 5. classification
    s = new_slide(prs, "۵. طبقه‌بندی عیوب مشاهده‌شده",
                  "طبقه‌بندی بر اساس شواهد عکس و معیار IPC-A-610 کلاس ۲")
    data = [
        ["ردیف", "نوع عیب", "شواهد عکس (نمونه)", "مرحله وقوع احتمالی", "قضاوت IPC"],
        ["۱", "پل / اتصال کوتاه لحیم (Bridging)", "جلوآمپر دنا، دنا۱، تار۲، BCMI(2)", "چاپ خمیر / رفلو", "رد"],
        ["۲", "لحیم ناکافی، پایه بلند، عدم خیس‌شدگی", "۲۰۷، ۲۰۷-۳، BCMI، دنا۴", "چاپ / پلیس / رفلو", "رد"],
        ["۳", "ایستادن قطعه (Tombstone)", "NBCM، NBCM(2)، BCMI2(2)", "رفلو", "رد"],
        ["۴", "خمیدگی / آسیب پایه IC", "دنا۳، ۲۰۷-۱، BCMI1", "پلیس (نازل/فیدر)", "رد"],
        ["۵", "گوی یا لحیم اضافی (Solder ball)", "تار۳، DENA(2)", "چاپ / رفلو", "رد با بازبینی"],
        ["۶", "باقیمانده فلکس سوخته", "DENA، ۲۰۷-۳، BCMI2", "رفلو / تمیزکاری", "نامطلوب"],
        ["۷", "لحیم سرد / نامنظم (Cold joint)", "تارا، تارا۱", "رفلو", "رد"],
    ]
    add_table(s, Inches(0.4), Inches(1.35), Inches(12.53), Inches(4.9), data,
              col_widths=[6, 26, 27, 22, 19], font_size=12, header_size=13,
              row_h=Inches(0.6))
    tb, tf = add_textbox(s, Inches(0.4), Inches(6.45), Inches(12.53), Inches(0.6))
    write_lines(tf, [
        ("الگوی توزیع: سه عیب پر تکرار = پل لحیم + لحیم ناکافی/پایه بلند + خمیدگی پایه → همگی به حجم خمیر، سلامت نازل/فیدر و پروفایل رفلو گره می‌خورند.",
         {"size": 13.5, "bold": True, "color": RED, "space_after": 0})])

    # ---------------------------------------------------------- 6-9 galleries
    galleries = [
        ("گالری شواهد (۱) — عیوب پایه IC و لحیم ناکافی", [
            ("جلوآمپر دنا3.jpg", "دنا۳: پایه‌های IC خمیده و بلند؛ لحیم ناکافی در پاشنه"),
            ("جلوآمپر 207.jpg", "۲۰۷: پایه‌های IC بدون فیلت کامل؛ خیس‌شدگی ناکافی"),
            ("جلوآمپر 207  3.jpg", "۲۰۷: پایه‌های SOIC جدا از پد؛ عدم تشکیل فیلت"),
            ("BCMI.jpg", "BCMI: پایه روی پد با حجم لحیم ناکافی (خطر Open)"),
        ]),
        ("گالری شواهد (۲) — پل / اتصال کوتاه لحیم", [
            ("جلوآمپردنا1.jpg", "دنا۱: پل لحیم شدید بین پایه‌های ریز QFP"),
            ("جلوآمپردنا2.jpg", "دنا۲: لحیم اضافی و پل بین پایه‌های QFP"),
            ("جلوآمپر تار2.jpg", "تار۲: اتصال کوتاه لحیم روی پایه‌های IC"),
            ("BCMI (2).jpg", "BCMI(2): اتصال کوتاه چندپایه همراه فلکس"),
        ]),
        ("گالری شواهد (۳) — خمیدگی پایه و لحیم اضافی", [
            ("جلوآمپر دنا4.jpg", "دنا۴: پایه دیود خمیده؛ فیلت نامناسب"),
            ("جلوآمپر 207 1.jpg", "۲۰۷: پایه دیود بلند و خمیده روی پد"),
            ("جلوآمپر تار3.jpg", "تار۳: گوی لحیم (Solder ball) روی پایه"),
            ("جلوآمپر DENA (2).jpg", "DENA: توده لحیم اضافی و نامنظم"),
        ]),
        ("گالری شواهد (۴) — ایستادن قطعه و فلکس سوخته", [
            ("NBCM.jpg", "NBCM: ایستادن قطعه (Tombstone) روی یک سر"),
            ("NBCM (2).jpg", "NBCM(2): مقاومت SMD عمودی ایستاده"),
            ("جلوآمپر DENA.jpg", "DENA: فلکس سوخته و لحیم نامنظم پایه‌ها"),
            ("BCMI2 (2).jpg", "BCMI2(2): قطعه نیمه‌ایستاده (تومب‌استون)"),
        ]),
    ]
    for gi, (title, photos) in enumerate(galleries, start=6):
        s = new_slide(prs, title, page=gi)
        cell_w = Inches(6.27)
        cell_h = Inches(2.9)
        positions = [
            (Inches(6.66), Inches(1.25)),
            (Inches(0.4), Inches(1.25)),
            (Inches(6.66), Inches(4.28)),
            (Inches(0.4), Inches(4.28)),
        ]
        for (px, py), (fn, cap) in zip(positions, photos):
            add_photo_cell(s, os.path.join(ROOT, fn), px, py,
                           cell_w, cell_h, cap)

    # ---------------------------------------------------------- 10. Ishikawa
    s = new_slide(prs, "۷. تحلیل ریشه‌ای — ماهیت مرگب 5M",
                  "منشا مشترک عیوب پایه IC و لحیم در سه مرحله چاپ، پلیس و رفلو", page=10)
    cats = [
        ("ماشین (Machine)", [
            "سایش/انسداد نازل → خلأ ضعیف و آفست پلیس",
            "عدم کالیبراسیون محور Z (تکرارپذیری ±۰٫۰۱mm)",
            "لقی یا کالیبره نبودن فیدر (pitch/سپروک)",
            "دقت پلیس خارج از ±۵۰μm چیپ / ±۳۰μm QFP",
        ]),
        ("متریال (Material)", [
            "خمیر لحیم تاریخ‌گذشته یا بدون آم‌است",
            "اکسید/آلودگی پدها و پایه‌های IC",
            "پایه خمیده از تأمین‌کننده (بسته‌بندی تیوپ)",
            "نوار (tape) آسیب‌دیده / جابه‌جایی در جیب",
        ]),
        ("روش (Method)", [
            "طراحی استنسیل: AR < ۰٫۶۶ (IPC-7525B)",
            "پروفایل رفلو خارج از پنجره استاندارد",
            "عدم تقارن پدها (پلان زمین) → Tombstone",
            "تمیزکاری نامنظم استنسیل و فیدر",
        ]),
        ("اندازه‌گیری (Measurement)", [
            "نبود SPI بعد از چاپ (کنترل حجم خمیر)",
            "بازرسی نمونه‌ای به‌جای ۱۰۰٪ AOI",
            "نبود SPC و Cpk روی پارامترهای بحرانی",
            "عدم ثبت پروفایل رفلو در هر شیفت",
        ]),
        ("محیط و نیرو (Env / Man)", [
            "رطوبت و MSL — بلیستر/بیک‌ووک نامنظم",
            "دما خارج از محدوده کالیبراسیون (±۴°C)",
            "افزایش tolerance بینایی برای رفع آلارم",
            "بارگذاری نادرست نوار/فیدر توسط اپراتور",
        ]),
    ]
    # 5 boxes: top row 3, bottom row 2
    bw, bh = Inches(4.15), Inches(2.45)
    top_y = Inches(1.3)
    bot_y = Inches(3.95)
    xs_top = [Inches(0.3), Inches(4.62), Inches(8.94)]
    xs_bot = [Inches(2.45), Inches(6.77)]
    coords = [(xs_top[0], top_y), (xs_top[1], top_y), (xs_top[2], top_y),
              (xs_bot[0], bot_y), (xs_bot[1], bot_y)]
    # shift problem box to bottom-right area instead
    # (reposition problem box: clear previous by drawing order — move it)
    for (bx, by), (t, items) in zip(coords, cats):
        add_rect(s, bx, by, bw, bh, fill=LIGHT, line=NAVY2)
        add_rect(s, bx, by, bw, Inches(0.44), fill=NAVY2)
        tb, tf = add_textbox(s, bx + Inches(0.08), by + Inches(0.02),
                             bw - Inches(0.16), Inches(0.4),
                             anchor=MSO_ANCHOR.MIDDLE)
        write_lines(tf, [(t, {"size": 14, "bold": True, "color": WHITE,
                              "align": PP_ALIGN.CENTER, "space_after": 0})])
        tb, tf = add_textbox(s, bx + Inches(0.1), by + Inches(0.5),
                             bw - Inches(0.2), bh - Inches(0.58))
        write_lines(tf, [("• " + it, {"size": 12, "color": DARK,
                                      "space_after": 3}) for it in items])
    # problem box bottom-right
    add_rect(s, Inches(11.1), bot_y, Inches(1.9), bh, fill=RED,
             shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    tb, tf = add_textbox(s, Inches(11.2), bot_y + Inches(0.2),
                         Inches(1.7), bh - Inches(0.4),
                         anchor=MSO_ANCHOR.MIDDLE)
    write_lines(tf, [
        ("عیوب خط SMD", {"size": 15, "bold": True, "color": WHITE,
                        "align": PP_ALIGN.CENTER, "space_after": 6}),
        ("پایه IC • پل لحیم • لحیم ناکافی • ایستادن قطعه",
         {"size": 12, "color": WHITE, "align": PP_ALIGN.CENTER,
          "space_after": 0}),
    ])

    # ---------------------------------------------------------- 11. bridging RCA
    s = new_slide(prs, "۸-۱. ریشه‌های عیب: پل / اتصال کوتاه لحیم",
                  "پرتکرارترین عیب مشاهده‌شده روی پایه‌های ریز IC", page=11)
    add_bullets(s, Inches(6.85), Inches(1.35), Inches(6.1), Inches(5.5), [
        ("مرحله چاپ خمیر (رایج‌ترین ریشه)", {"bold": True, "color": RED, "size": 15}),
        "• حجم خمیر بیش از حد (آپرچر بزرگ‌تر از پد)",
        "• AR < ۰٫۶۶ → آزادسازی ناکامل خمیر (IPC-7525B)",
        "• عدم تراز استنسیل با پد / شلی طناب استنسیل",
        "• روان‌شدن (slump) خمیر در رمپ تند ناحیه soak",
        "• تمیز نبودن کف استنسیل → پخش خمیر بین پدها",
        ("مرحله پلیس", {"bold": True, "color": RED, "size": 15, "space_before": 6}),
        "• آفست قطعه → نازل خمیر جابه‌جا را جمع می‌کند",
        ("مرحله رفلو", {"bold": True, "color": RED, "size": 15, "space_before": 6}),
        "• فعال نشدن به‌موقع فلکس؛ ذوب پیش از پایداری خمیر",
        "• نبود سد ماسک بین پدهای ریز (< ۳ میل)",
        "• پایه کوتاه‌تر از پد (foot ≠ land) → جمع‌شدگی لحیم",
    ], fill=LIGHT2, line=BORDER, size=13.5)
    add_bullets(s, Inches(0.4), Inches(1.35), Inches(6.1), Inches(5.5), [
        ("اقدامات اصلاحی", {"bold": True, "color": GREEN, "size": 15}),
        "• بازبینی آپرچرها با قانون Half-Pitch و کاهش ۵–۲۰٪ برای پیچ ریز",
        "• نصب SPI و کنترل حجم ±۱۵٪ قبل از پلیس",
        "• ترازسازی اپتیکی چاپ و بررسی fiducialها",
        "• تمیزکاری کف استنسیل با IPA پس از هر n برد",
        "• بازبینی پروفایل رفلو (رمپ ۱٫۵–۳°C/s، soak ۱۷۰–۱۹۰°C)",
        "• بررسی مطابقت footprint با datasheet قطعه",
        ("شاخص موفقیت", {"bold": True, "color": GREEN, "size": 15, "space_before": 6}),
        "کاهش عیب پل لحیم ≥ ۵۰٪ پس از ۴ هفته (هدف)",
        "Cpk حجم خمیر ≥ ۱٫۳۳ با SPI",
    ], fill=LIGHT2, line=BORDER, size=13.5)

    # ---------------------------------------------------------- 12. insufficient RCA
    s = new_slide(prs, "۸-۲. ریشه‌های عیب: لحیم ناکافی، پایه بلند و عدم خیس‌شدگی",
                  "شامل پایه‌های IC جدا از پد و فیلت ناقص (عکس‌های ۲۰۷، BCMI، دنا)", page=12)
    add_bullets(s, Inches(6.85), Inches(1.35), Inches(6.1), Inches(5.5), [
        ("ریشه‌های اصلی", {"bold": True, "color": RED, "size": 15}),
        "• حجم کم خمیر: آپرچر مسدود/فرسوده، فشار تیغه پایین",
        "• پایه IC خمیده یا بلند (آسیب در تیوپ/فیدر یا Pick & Place)",
        "• فشار یا سرعت محور Z نامناسب هنگام پلیس",
        "• نازل نامناسب (اشتباه در جدول CN) → گرفتگی نامنظم",
        "• خلأ ضعیف → جابه‌جایی قطعه حین شتاب Head",
        "• پد/پایه اکسیده یا آلوده (روغن، گرد) → عدم خیس‌شدگی",
        "• فلکس ناکافی یا مرده؛ خمیر تاریخ‌گذشته",
        "• دمای پیک پایین‌تر از ۲۳۵°C (SAC305) یا TAL کوتاه",
    ], fill=LIGHT2, line=BORDER, size=13.5)
    add_bullets(s, Inches(0.4), Inches(1.35), Inches(6.1), Inches(5.5), [
        ("اقدامات اصلاحی", {"bold": True, "color": GREEN, "size": 15}),
        "• بازرسی ۱۰۰٪ پایه‌های IC با میکروسکوپ تا تثبیت فرآیند",
        "• تعویض نازل‌های ساییده/مسدود؛ تمیزکاری زیر ذره‌بین",
        "• مقایسه مقدار خلأ هر نازل با baseline و پیگیری به تبع شماره نازل",
        "• آزمون جابه‌جایی فیدر (swap test) برای یافتن فیدر معیوب",
        "• کالیبراسیون pickup offset / head / C/V offset",
        "• ثبت پروفایل رفلو با ترموکوپل روی کوچک‌ترین و بزرگ‌ترین جرم حرارتی",
        "• بازرسی ورودی مواد: پایه‌های خمیده از تأمین‌کننده",
        ("شاخص موفقیت", {"bold": True, "color": GREEN, "size": 15, "space_before": 6}),
        "صفر شدن عیب Open پایه IC در دو شیفت متوالی",
    ], fill=LIGHT2, line=BORDER, size=13.5)

    # ---------------------------------------------------------- 13. tombstone etc
    s = new_slide(prs, "۸-۳. ریشه‌های عیب: ایستادن قطعه، خمیدگی پایه، گوی لحیم و فلکس", page=13)
    add_bullets(s, Inches(6.85), Inches(1.35), Inches(6.1), Inches(5.5), [
        ("ایستادن قطعه (Tombstone) — NBCM, BCMI2(2)", {"bold": True, "color": RED, "size": 14.5}),
        "• عدم تقارن حرارتی: یک پد به پلان زمین وصل است",
        "• حجم نامتقارن خمیر یا آفست پلیس",
        "• رمپ تند پیش‌گرم → ذوب ناهم‌زمان (tenting ramp پیشنهادی)",
        "• توجه: رفلو با نیتروژن با افزایش نیروی خیس‌شدگی، تشدید می‌کند",
        ("خمیدگی/آسیب پایه — دنا۳، ۲۰۷-۱", {"bold": True, "color": RED,
                                       "size": 14.5, "space_before": 6}),
        "• نازل نامناسب / فشار Z بیش از حد / برخورد با همسایه",
        "• پایه خمیده از تأمین‌کننده — بدون بازرسی ورودی",
        "• دست‌کاری دستی و بسته‌بندی نامناسب تیوپ",
    ], fill=LIGHT2, line=BORDER, size=13.5)
    add_bullets(s, Inches(0.4), Inches(1.35), Inches(6.1), Inches(5.5), [
        ("گوی/لحیم اضافی — تار۳، DENA(2)", {"bold": True, "color": RED, "size": 14.5}),
        "• سرعت جدایش (separation speed) استنسیل بالا",
        "• آلودگی کف استنسیل؛ حجم زیاد خمیر",
        "• اسپلتر فلکس و گازگیری در رفلو",
        ("فلکس سوخته — DENA، ۲۰۷-۳", {"bold": True, "color": RED,
                                   "size": 14.5, "space_before": 6}),
        "• دمای ناکافی تبخیر حلال / رمپ نامناسب",
        "• ترکیب فلکس‌های سازگار ناهمسان (no-clean + water-soluble)",
        "• عدم شست‌وشوی بعد از فلکس آب‌شونده",
        ("اقدام اصلاحی مشترک", {"bold": True, "color": GREEN,
                            "size": 14.5, "space_before": 6}),
        "• تقارن‌سازی پد/ترمال ریلیف در DFM",
        "• بازبینی پروفایل + تمیزکاری استنسیل + آموزش MSL",
    ], fill=LIGHT2, line=BORDER, size=13.5)

    # ---------------------------------------------------------- 14. SM481
    s = new_slide(prs, "۹. نقاط تنظیم حساس SM481 / SM471",
                  "بر اساس راهنمای فنی Samsung/Hanwha و تجربه عیب‌یابی P&P", page=14)
    data = [
        ["سیستم", "نکات تنظیم و بازرسی", "عیب مرتبط در خط ما"],
        ["نازل",
         "انتخاب بر اساس حداقل سطح مکش (CN030=چیپ، CN065=TR، CN140=SOP، CN220/CN400=QFP)؛ بازرسی زیر ذره‌بین؛ تمیزکاری؛ پیگیری خطا به تبع شماره نازل",
         "پایه بلند، آفست، لحیم ناکافی"],
        ["خلأ (Vacuum)",
         "پایه‌گذاری baseline و مقایسه بین نازل‌ها؛ بررسی شیلنگ، فیلتر، آب‌بند Head؛ پایداری در شیفت طولانی",
         "گرفتگی نامنظم، ریزش قطعه"],
        ["محور Z",
         "صفر کردن روی سطح برد؛ تکرارپذیری ±۰٫۰۱mm؛ کنترل فشار پلیس",
         "پایه خمیده/فرو رفته، پایه بلند"],
        ["فیدر",
         "کالیبراسیون pitch؛ دندانه سپروک؛ مسیر cover tape؛ قفل فیدر (آزمون جابه‌جایی)؛ تمیزکاری هر ۲–۴ هفته",
         "آفست پلیس، reject مکرر"],
        ["بینایی (Vision)",
         "On-the-Fly؛ عدم افزایش tolerance برای رفع آلارم؛ بررسی روشنایی/لنز/کتابخانه قطعه؛ بررسی تصاویر reject",
         "پل لحیم، چرخش اشتباه"],
        ["دقت و کالیبراسیون",
         "Chip ±۵۰μm / QFP ±۳۰μm (Cpk≥۱)؛ کالیبراسیون pickup/head/CV offset؛ دمای محیط ±۴°C برای پیچ <۰٫۴mm",
         "همه عیوب پلیس"],
        ["مواد حساس رطوبت",
         "کنترل MSL، بلیستر/بیک‌ووک، بیک‌پک؛ پایش رطوبت انبار",
         "بلیستینگ، عدم خیس‌شدگی"],
    ]
    add_table(s, Inches(0.4), Inches(1.35), Inches(12.53), Inches(5.6), data,
              col_widths=[16, 56, 28], font_size=12, header_size=13,
              row_h=Inches(0.66))

    # ---------------------------------------------------------- 15. benchmarks
    s = new_slide(prs, "۱۰. تجربه و بنچ‌مارک شرکت‌های معتبر دنیا",
                  "استانداردهای IPC، SMTA و شاخص‌های شرکت‌های پیشرو EMS", page=15)
    add_bullets(s, Inches(6.85), Inches(1.35), Inches(6.1), Inches(5.5), [
        ("کیفیت هدف", {"bold": True, "color": NAVY, "size": 15.5}),
        "• Six Sigma برای مفصل لحیم: ۳٫۴ DPMO",
        "• جهان‌شناخته (world-class): ≤ ۵۰ DPMO لحیم",
        "• خط با کنترل آماری متعارف: حدود ۲۵۰ DPMO پایه",
        "• FPY صنعت ۸۵–۹۵٪؛ رتبه برتر ۹۵–۹۸٪",
        ("الزامات استاندارد", {"bold": True, "color": NAVY, "size": 15.5,
                           "space_before": 6}),
        "• IPC-A-610 کلاس ۲ (صنعتی/خودرو): مستندسازی معیار ≈ کاهش ۲۵–۴۰٪ خرابی فیلد",
        "• IPC-7525B: آپرچر با AR ≥ ۰٫۶۶",
        "• IPC-7527: بازرسی خمیر و ارتباط عیب ↔ علت ↔ اقدام",
        "• Cpk ≥ ۱٫۳۳ برای پارامترهای بحرانی",
    ], fill=LIGHT, line=BORDER, size=13.5)
    add_bullets(s, Inches(0.4), Inches(1.35), Inches(6.1), Inches(5.5), [
        ("تجربه عملیاتی", {"bold": True, "color": NAVY, "size": 15.5}),
        "• SPI بعد از چاپ + AOI بعد از رفلو (۱۰۰٪) + X-ray برای BGA + ICT/FCT",
        "• حلقه بسته داده SPI/AOI به پرینتر و P&P: کاهش ۴۰–۶۰٪ عیوب تکراری",
        "• پروفایل رفلو هر شیفت و پس از هر تغییر مواد",
        "• آموزش رسمی IPC-A-610 برای بازرسان → کاهش false call زیر ۵٪",
        "• SPC روی ۲–۳ پارامتر بحرانی + پایش روزانه نمودار کنترل",
        "• نگهداری پیشگیرانه (TPM): تمیزکاری دوره‌ای نازل/فیدر بر اساس راهنمای سازنده",
        "• Pareto عیوب هفتگی و اقدام روی ۲۰٪ عیب با ۸۰٪ تکرار",
        ("نکته کلیدی", {"bold": True, "color": ORANGE, "size": 15.5, "space_before": 6}),
        "بیشتر عیوب لحیم در مرحله چاپ خمیر متولد می‌شوند — کنترل همان‌جا ارزان‌ترین سرمایه‌گذاری است.",
    ], fill=LIGHT, line=BORDER, size=13.5)

    # ---------------------------------------------------------- 16. 8D
    s = new_slide(prs, "۱۱. برنامه اقدام اصلاحی (8D)", page=16)
    data = [
        ["مرحله", "شرح اقدام", "مسئول (پیشنهادی)"],
        ["D1", "تشکیل تیم متقابل: فرآیند، تجهیزات، کیفیت، مهندسی محصول", "مدیر تولید"],
        ["D2", "توصیف مسأله با داده: Pareto عیوب از AOI/بازرسی + محاسبه DPMO فعلی", "مهندس کیفیت"],
        ["D3", "اقدام موقت: ۱۰۰٪ بازرسی پایه‌های IC، تفکیک برد، توقف دسته معیوب", "سرپرست شیفت"],
        ["D4", "تحلیل ریشه‌ای: 5-Why + لاگ‌های SM481 (نازل/فیدر/خلأ) + بررسی میکروسکوپی", "مهندس فرآیند"],
        ["D5", "اقدام اصلاحی: کالیبراسیون، تعویض نازل/فیدر معیوب، بازبینی استنسیل و پروفایل", "مهندس تجهیزات"],
        ["D6", "تأیید اثربخشی: اجرای آزمایشی ۵۰ برد و مقایسه DPMO قبل/بعد", "تیم کیفیت"],
        ["D7", "پیشگیری: SOP، چک‌لیست شیفتی، آموزش اپراتور، به‌روزرسانی کتابخانه قطعه", "مهندس فرآیند"],
        ["D8", "بستن پروژه: استانداردسازی تغییر و افزودن به کنترل تغییرات", "مدیر کیفیت"],
    ]
    add_table(s, Inches(0.4), Inches(1.35), Inches(12.53), Inches(5.5), data,
              col_widths=[8, 68, 24], font_size=13, header_size=13.5,
              row_h=Inches(0.62))

    # ---------------------------------------------------------- 17. checklist
    s = new_slide(prs, "۱۲. چک‌لیست بازرسی و عیب‌یابی",
                  "قابل استفاده در شیفت برای خط و دستگاه SM481 / SM471", page=17)
    add_bullets(s, Inches(6.85), Inches(1.3), Inches(6.1), Inches(5.7), [
        ("چک‌لیست خط SMD", {"bold": True, "color": NAVY, "size": 16}),
        "☐ تأیید نسخه فایل برنامه، BOM و اولین برد (First Article)",
        "☐ SPI: حجم خمیر ±۱۵٪، بدون missing/bridge قبل از پلیس",
        "☐ پروفایل رفلو این شیفت ثبت و داخل پنجره استاندارد است",
        "☐ خمیر لحیم: تاریخ، آم‌است کامل، دمای محیط ۲۲–۲۵°C",
        "☐ بازرسی ۱۰۰٪ پایه‌های IC با میکروسکوپ در شروع تولید",
        "☐ AOI بعد از رفلو ۱۰۰٪؛ ثبت عیب در Pareto روزانه",
        "☐ تمیزکاری کف/آپرچر استنسیل طبق برنامه",
        "☐ کنترل MSL: بلیستر/بیک‌ووک پس از باز شدن بسته",
        "☐ بازرسی چشمی نوار (tape) و جیب قطعات پیش از شارژ",
    ], fill=LIGHT, line=BORDER, title_size=16)
    add_bullets(s, Inches(0.4), Inches(1.3), Inches(6.1), Inches(5.7), [
        ("چک‌لیست دستگاه SM481 / SM471", {"bold": True, "color": NAVY, "size": 16}),
        "☐ بازرسی نازل‌ها زیر ذره‌بین + مقایسه خلأ با baseline",
        "☐ تخصیص نازل به قطعه (جدول CN) و شماره نازل در برنامه",
        "☐ فیدر: pitch، دندانه سپروک، مسیر cover tape، قفل (swap test)",
        "☐ صفر کردن محور Z و بررسی تکرارپذیری ±۰٫۰۱mm",
        "☐ کالیبراسیون pickup offset / head offset / C/V offset",
        "☐ بینایی: بررسی تصاویر reject؛ ممنوعیت افزایش tolerance",
        "☐ دمای محیط در محدوده کالیبراسیون (±۴°C برای پیچ ریز)",
        "☐ ثبت لاگ‌ها: خلأ، rejectها، شماره نازل/فیدر/هد",
        "☐ برنامه نگهداری: تمیزکاری دوره‌ای هر ۲–۴ هفته فیدرها",
    ], fill=LIGHT, line=BORDER, title_size=16)

    # ---------------------------------------------------------- 18. KPI
    s = new_slide(prs, "۱۳. شاخص‌های کلیدی عملکرد (KPI)", page=18)
    kpis = [
        ("FPY (_yield اولیه)", "≥ ۹۵٪", "کوتاه‌مدت: ۹۲٪"),
        ("DPMO لحیم", "< ۵۰۰", "بلندمدت: < ۲۵۰"),
        ("Cpk پارامترهای بحرانی", "≥ ۱٫۳۳", "حجم خمیر، پیک دما"),
        ("نرخ تجدیدکاری", "< ۲٪", "بردهای نیازمند rework"),
        ("عیوب تکراری هر عیب", "کاهش ≥ ۵۰٪", "ظرف ۳ ماه"),
        ("False call نرخ AOI", "< ۵٪", "پس از آموزش بازرسان"),
    ]
    x0, y0 = Inches(0.4), Inches(1.4)
    cw, ch = Inches(4.12), Inches(2.5)
    gap = Inches(0.14)
    for i, (name, target, note) in enumerate(kpis):
        col = i % 3
        row = i // 3
        x = x0 + col * (cw + gap)
        y = y0 + row * (ch + Inches(0.3))
        add_rect(s, x, y, cw, ch, fill=WHITE, line=NAVY2)
        add_rect(s, x, y, cw, Inches(0.55), fill=NAVY)
        tb, tf = add_textbox(s, x + Inches(0.1), y + Inches(0.05),
                             cw - Inches(0.2), Inches(0.48),
                             anchor=MSO_ANCHOR.MIDDLE)
        write_lines(tf, [(name, {"size": 14.5, "bold": True, "color": WHITE,
                                 "align": PP_ALIGN.CENTER, "space_after": 0})])
        tb, tf = add_textbox(s, x + Inches(0.1), y + Inches(0.7),
                             cw - Inches(0.2), ch - Inches(0.8),
                             anchor=MSO_ANCHOR.MIDDLE)
        write_lines(tf, [
            (target, {"size": 30, "bold": True, "color": ORANGE,
                      "align": PP_ALIGN.CENTER, "space_after": 6}),
            (note, {"size": 13, "color": GRAY,
                    "align": PP_ALIGN.CENTER, "space_after": 0}),
        ])
    tb, tf = add_textbox(s, Inches(0.4), Inches(6.85), Inches(11.7), Inches(0.5))
    write_lines(tf, [("پایش هفتگی این شاخص‌ها در جلسه کنترل فرآیند؛ هر خروج از حد کنترل → اقدام فوری در همان شیفت.",
                      {"size": 13.5, "bold": True, "color": NAVY,
                       "align": PP_ALIGN.CENTER, "space_after": 0})])

    # ---------------------------------------------------------- 14. notes
    s = new_slide(prs, "۱۴. یادداشت‌ها و برداشت‌های شما",
                  "هر برداشت، دیدگاه یا نکته‌ای حین بررسی خط دارید اینجا بنویسید — در PowerPoint قابل ویرایش است")
    add_rect(s, Inches(0.4), Inches(1.35), Inches(12.53), Inches(5.6),
             fill=WHITE, line=NAVY2)
    tb, tf = add_textbox(s, Inches(0.6), Inches(1.45), Inches(12.1), Inches(0.35))
    write_lines(tf, [("یادداشت آزاد — برداشت‌ها، دیدگاه‌ها و سؤالات باز شما:",
                      {"size": 14, "bold": True, "color": NAVY,
                       "space_after": 0})])
    tb, tf = add_textbox(s, Inches(0.6), Inches(1.8), Inches(12.1), Inches(0.35))
    write_lines(tf, [("در هر سطر: تاریخ/مرحله + برداشت شما — نمونه: «فیدر شماره ۱۲ با آزمون swap عیب را حمل کرد؛ تعویض شد»",
                      {"size": 11.5, "color": GRAY, "italic": True,
                       "space_after": 0})])
    ly = 2.35
    while ly <= 6.75:
        add_rect(s, Inches(0.6), Inches(ly), Inches(12.13), Emu(9525),
                 fill=BORDER)
        ly += 0.5
    tb, tf = add_textbox(s, Inches(0.6), Inches(6.98), Inches(11.4), Inches(0.4))
    write_lines(tf, [("نکته: پس از تکمیل هر مرحله از بخش ۴، برداشت همان مرحله را نیز در همین اسلاید ثبت کنید.",
                      {"size": 12, "bold": True, "color": NAVY,
                       "space_after": 0})])

    # ---------------------------------------------------------- 19. summary
    s = new_slide(prs, "۱۵. جمع‌بندی — علل اصلی ایرادها", page=19)
    add_bullets(s, Inches(6.85), Inches(1.35), Inches(6.1), Inches(5.6), [
        ("یافته‌ها", {"bold": True, "color": NAVY, "size": 16}),
        "• عیوب چندریشه‌ای‌اند: ۷ خانواده عیب با منشا مشترک در ۳ مرحله چاپ، پلیس و رفلو",
        "• پرتکرارترین‌ها: پل لحیم، لحیم ناکافی/پایه بلند، خمیدگی پایه IC",
        "• الگوی پایه‌های خمیده/بلند و آفست‌ها → سلامت نازل/فیدر/محور Z SM481 زیر سؤال است",
        "• ایستادن قطعه → عدم تقارن حرارتی و پروفایل/طرح پد",
        "• فلکس سوخته → پروفایل رفلو و تمیزکاری",
    ], fill=LIGHT, line=BORDER)
    add_bullets(s, Inches(0.4), Inches(1.35), Inches(6.1), Inches(5.6), [
        ("اقدامات فوری (این هفته)", {"bold": True, "color": RED, "size": 16}),
        "• کالیبراسیون کامل SM481 + بازرسی/تعویض نازل و فیدر",
        "• ۱۰۰٪ بازرسی میکروسکوپی پایه‌های IC تا تثبیت فرآیند",
        "• ثبت پروفایل رفلو و بررسی خمیر/استنسیل",
        ("اقدامات میان‌مدت (۱–۳ ماه)", {"bold": True, "color": GREEN,
                                  "size": 16, "space_before": 6}),
        "• نصب SPI و راه‌اندازی حلقه بسته (کاهش ۴۰–۶۰٪ عیوب تکراری)",
        "• استقرار چک‌لیست شیفتی + آموزش IPC-A-610",
        "• SPC/Cpk و جلسه هفتگی Pareto عیوب",
        ("اقدام بلندمدت", {"bold": True, "color": NAVY, "size": 16,
                       "space_before": 6}),
        "• هدف: FPY ≥ ۹۵٪ و DPMO لحیم < ۲۵۰ (نزدیک به بنچ‌مارک جهانی)",
    ], fill=LIGHT, line=BORDER)

    # ---------------------------------------------------------- 20. refs
    s = new_slide(prs, "منابع و مراجع", page=20)
    add_bullets(s, Inches(0.4), Inches(1.35), Inches(12.53), Inches(5.6), [
        "• IPC-A-610 — Acceptability of Electronic Assemblies (کلاس ۱/۲/۳)",
        "• IPC-7525B — Stencil Design Guidelines (قاعده Area Ratio ≥ ۰٫۶۶، Half-Pitch Rule)",
        "• IPC-7527 — Requirements for Solder Paste Printing / بازرسی خمیر لحیم",
        "• راهنمای فنی Samsung / Hanwha SM481 و SM471 (دقت پلیس، جدول نازل‌ها، محور Z، فیدر، بینایی)",
        "• SMTA — راهنمای عیب‌یابی Pick & Place: نازل، فیدر، خلأ، بینایی (troubleshooting guides)",
        "• مقالات بنچ‌مارک DPMO لحیم (world-class ≤ 50 DPMO) و پایش آماری فرآیند SMT",
        "• شواهد عکس: بازرسی میکروسکوپی خط تولید داخلی (۲۲ نمونه — جلوآمپرهای ۲۰۷/دنا/تارا/DENA و BCMI/NBCM)",
        "",
        ("این گزارش بر اساس داده‌های موجود در همین مخزن (عکس‌های عیوب) و منابع فوق تهیه شده است.",
         {"bold": True, "color": NAVY, "size": 14}),
    ], fill=LIGHT, line=BORDER, title=None)

    prs.save(OUT)
    print("saved:", OUT)


def build_xlsx():
    """Companion data-collection workbook (step-by-step logging form)."""
    import xlsxwriter
    path = os.path.join(ROOT, "report", "data_collection_form.xlsx")
    wb = xlsxwriter.Workbook(path)

    f_title = wb.add_format({"bold": True, "font_size": 14, "font_name": "Tahoma",
                             "align": "center", "valign": "vcenter",
                             "bg_color": "#0B3D5C", "font_color": "#FFFFFF"})
    f_head = wb.add_format({"bold": True, "font_size": 11, "font_name": "Tahoma",
                            "align": "center", "valign": "vcenter",
                            "bg_color": "#145A84", "font_color": "#FFFFFF",
                            "border": 1, "text_wrap": True})
    f_cell = wb.add_format({"font_size": 11, "font_name": "Tahoma",
                            "valign": "vcenter", "text_wrap": True, "border": 1})
    f_cell_c = wb.add_format({"font_size": 11, "font_name": "Tahoma",
                              "align": "center", "valign": "vcenter",
                              "text_wrap": True, "border": 1})
    f_input = wb.add_format({"font_size": 11, "font_name": "Tahoma",
                             "valign": "vcenter", "text_wrap": True,
                             "border": 1, "bg_color": "#FFF6DC"})
    f_hint = wb.add_format({"font_size": 11, "font_name": "Tahoma",
                            "italic": True, "font_color": "#595959",
                            "text_wrap": True, "valign": "top"})
    f_kv = wb.add_format({"font_size": 11, "font_name": "Tahoma", "bold": True,
                          "border": 1, "valign": "vcenter", "bg_color": "#EEF3F7"})

    # ---------------- راهنما
    ws = wb.add_worksheet("راهنما")
    ws.right_to_left()
    ws.set_column(0, 0, 100)
    guide = [
        ("فرم جمع‌آوری اطلاعات مرحله‌به‌مرحله — خط SMD", f_title),
        ("این فایل مکمل گزارش پاورپوینت report/SMD_RCA_Report.pptx است.", f_cell),
        ("روش استفاده:", f_kv),
        ("۱) برای هر شیفت، اطلاعات هر مرحله را در ستون زرد «مقدار مشاهده‌شده» وارد کنید.", f_cell),
        ("۲) تصمیم یا توضیح خود را در ستون «برداشت / اقدام شما» بنویسید.", f_cell),
        ("۳) ستون «تاریخ / مسئول» را برای پیگیری خالی نگذارید.", f_cell),
        ("۴) برداشت کلیدی هر مرحله را در اسلاید «یادداشت‌ها» گزارش نیز منتقل کنید.", f_cell),
        ("۵) عکس‌های جدید را با نام مشخص در مخزن پروژه آرشیو کنید.", f_cell),
        ("منابع معیارها:", f_kv),
        ("IPC-A-610 (قبول‌پذیری مونتاژ) — IPC-7525B (استنسیل، AR ≥ 0.66) — IPC-7527 (بازرسی خمیر)", f_cell),
        ("راهنمای فنی Samsung/Hanwha SM481 و SM471 — پروفایل‌های استاندارد SAC305", f_cell),
        ("", f_cell),
        ("نکته: سلول‌های زرد = فیلدهای ورودی شما (قابل تکمیل در Excel / Google Sheets).", f_hint),
    ]
    for r, (text, fmt) in enumerate(guide):
        ws.write(r, 0, text, fmt)
    ws.set_row(0, 26)

    # ---------------- stage sheets
    headers = ["پارامتر / آیتم", "هدف / استاندارد", "مقدار مشاهده‌شده",
               "برداشت / اقدام شما", "تاریخ / مسئول"]
    sheet_names = ["۱-خط و مواد", "۲-چاپ خمیر", "۳-پلیس SM481",
                   "۴-رفلو", "۵-بازرسی و تست", "۶-عکس و برداشت"]
    for sname, (stage_name, rows_def) in zip(sheet_names, STAGES):
        ws = wb.add_worksheet(sname)
        ws.right_to_left()
        ws.freeze_panes(1, 0)
        ws.set_column(0, 0, 44)
        ws.set_column(1, 1, 36)
        ws.set_column(2, 2, 26)
        ws.set_column(3, 3, 34)
        ws.set_column(4, 4, 18)
        ws.set_row(0, 32)
        for c, h in enumerate(headers):
            ws.write(0, c, h, f_head)
        for r, (param, target) in enumerate(rows_def, start=1):
            ws.set_row(r, 30)
            ws.write(r, 0, param, f_cell)
            ws.write(r, 1, target, f_cell)
            ws.write(r, 2, "", f_input)
            ws.write(r, 3, "", f_input)
            ws.write(r, 4, "", f_input)
        ws.autofilter(0, 0, len(rows_def), 4)

    # ---------------- notes sheet
    ws = wb.add_worksheet("یادداشت‌ها")
    ws.right_to_left()
    ws.set_column(0, 0, 14)
    ws.set_column(1, 1, 70)
    ws.set_column(2, 2, 24)
    ws.set_row(0, 30)
    for c, h in enumerate(["تاریخ / مرحله", "برداشت / دیدگاه / سؤال باز",
                           "مسئول پیگیری"]):
        ws.write(0, c, h, f_head)
    for r in range(1, 40):
        ws.set_row(r, 26)
        for c in range(3):
            ws.write(r, c, "", f_input)

    wb.close()
    print("saved:", path)


if __name__ == "__main__":
    build()
    build_xlsx()

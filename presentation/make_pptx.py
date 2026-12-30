#!/usr/bin/env python3
"""Build Ghaith Matrouh 10-slide presentation (light theme, Arabic + English mix)."""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
import os

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SHOTS = os.path.join(BASE, "screenshots")
OUT = os.path.join(BASE, "presentation", "Ghaith-Matrouh-Presentation.pptx")

# Light palette
BG = RGBColor(0xF4, 0xFB, 0xFB)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
INK = RGBColor(0x12, 0x3C, 0x40)
MUTED = RGBColor(0x5D, 0x7D, 0x80)
TEAL = RGBColor(0x0E, 0x9A, 0xA7)
TEAL_D = RGBColor(0x08, 0x7F, 0x8C)
SKY = RGBColor(0x38, 0xBD, 0xF8)
MINT = RGBColor(0xD9, 0xF4, 0xEE)
SAND = RGBColor(0xF7, 0xD7, 0x74)
SAND_SOFT = RGBColor(0xFF, 0xF3, 0xCF)
CORAL = RGBColor(0xFF, 0x7A, 0x66)
CORAL_SOFT = RGBColor(0xFF, 0xE7, 0xE1)
GREEN = RGBColor(0x2F, 0xBF, 0x71)
GREEN_SOFT = RGBColor(0xDC, 0xF7, 0xE8)
LINE = RGBColor(0xDC, 0xEE, 0xED)

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]
W, H = 13.333, 7.5


def set_font(run, size=18, bold=False, color=INK, name="Calibri"):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = name
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {})
            rPr.append(el)
        el.set("typeface", name)


def add_shape(slide, shape, x, y, w, h, fill=WHITE, line=None, radius=None):
    sp = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    sp.fill.solid()
    sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line
        sp.line.width = Pt(1)
    sp.shadow.inherit = False
    if radius is not None:
        try:
            sp.adjustments[0] = radius
        except Exception:
            pass
    return sp


def text(slide, x, y, w, h, content, size=18, bold=False, color=INK,
         align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.TOP, line_spacing=1.15):
    tx = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tx.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    lines = content.split("\n")
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        p.space_after = Pt(4)
        run = p.add_run()
        run.text = ln
        set_font(run, size=size, bold=bold, color=color)
    return tx


def bullets(slide, x, y, w, h, items, size=17, color=INK, gap=8, bullet_color=TEAL):
    tx = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tx.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.RIGHT
        p.line_spacing = 1.2
        p.space_after = Pt(gap)
        r = p.add_run(); r.text = "●  "; set_font(r, size=size - 5, bold=True, color=bullet_color)
        r = p.add_run(); r.text = item; set_font(r, size=size, color=color)
    return tx


def background(slide, num=None, kicker=None):
    add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, W, H, fill=BG)
    # soft decorative circles (light)
    add_shape(slide, MSO_SHAPE.OVAL, -1.2, -1.6, 3.4, 3.4, fill=RGBColor(0xDE, 0xF5, 0xF8))
    add_shape(slide, MSO_SHAPE.OVAL, 11.4, 5.6, 3.0, 3.0, fill=SAND_SOFT)
    add_shape(slide, MSO_SHAPE.OVAL, 12.1, -0.9, 2.0, 2.0, fill=MINT)
    if kicker:
        pill = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 10.55, 0.42, 2.25, 0.42, fill=MINT, radius=0.5)
        tf = pill.text_frame; tf.word_wrap = True
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = kicker; set_font(r, size=11, bold=True, color=TEAL_D)
    if num:
        text(slide, 0.45, 6.95, 1.2, 0.4, f"{num} / 10", size=12, bold=True, color=MUTED, align=PP_ALIGN.LEFT)
        text(slide, 4.6, 6.95, 4.1, 0.4, "GHAITH MATROUH  •  غيث مطروح", size=11, bold=True, color=MUTED, align=PP_ALIGN.CENTER)


def header(slide, title, subtitle=None, num=None, kicker=None):
    background(slide, num=num, kicker=kicker)
    text(slide, 0.7, 0.55, 11.9, 0.85, title, size=36, bold=True, color=INK)
    if subtitle:
        text(slide, 0.7, 1.38, 11.9, 0.55, subtitle, size=18, color=MUTED)
    add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 12.15, 1.32, 0.55, 0.09, fill=SAND, radius=0.5)


def card(slide, x, y, w, h, title, items, fill=WHITE, title_color=TEAL_D, size=16):
    add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, fill=fill, line=LINE, radius=0.07)
    text(slide, x + 0.25, y + 0.22, w - 0.5, 0.55, title, size=20, bold=True, color=title_color)
    bullets(slide, x + 0.3, y + 0.9, w - 0.6, h - 1.1, items, size=size, gap=7)


def screenshot_slide(num, kicker, title, subtitle, img, points):
    slide = prs.slides.add_slide(BLANK)
    header(slide, title, subtitle, num=num, kicker=kicker)
    # image left (LTR visual), points right
    path = os.path.join(SHOTS, img)
    if os.path.exists(path):
        add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 0.55, 2.05, 8.55, 4.75, fill=WHITE, line=LINE, radius=0.04)
        slide.shapes.add_picture(path, Inches(0.65), Inches(2.15), Inches(8.35), Inches(4.55))
    card(slide, 9.35, 2.05, 3.45, 4.75, "👀 إيه اللي شايفينه؟", points, size=16)
    return slide


# ---------- 1 Title ----------
s = prs.slides.add_slide(BLANK)
background(s)
add_shape(s, MSO_SHAPE.OVAL, 8.6, 0.7, 3.6, 3.6, fill=RGBColor(0xDE, 0xF5, 0xF8))
text(s, 7.3, 1.05, 5.2, 1.0, "💧", size=54, align=PP_ALIGN.CENTER)
text(s, 2.2, 2.15, 8.9, 1.2, "غيث مطروح", size=66, bold=True, color=INK, align=PP_ALIGN.CENTER)
text(s, 2.2, 3.35, 8.9, 0.6, "GHAITH MATROUH", size=22, bold=True, color=TEAL, align=PP_ALIGN.CENTER)
pill = add_shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, 3.85, 4.15, 5.6, 0.72, fill=SAND_SOFT, line=SAND, radius=0.5)
tf = pill.text_frame; tf.word_wrap = True; p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
r = p.add_run(); r.text = "قبل المطرة... كل قطرة بحساب 🌧️"; set_font(r, size=20, bold=True, color=INK)
text(s, 2.7, 5.15, 7.9, 0.9,
     "منصة ذكاء اصطناعي لحصاد مياه الأمطار والصيانة التنبؤية والتنبيه من السيول\nAI Platform for Rainwater Harvesting & Predictive Maintenance",
     size=17, color=MUTED, align=PP_ALIGN.CENTER)
pill2 = add_shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, 3.4, 6.35, 6.5, 0.62, fill=MINT, line=TEAL, radius=0.5)
tf = pill2.text_frame; tf.word_wrap = True; pp = tf.paragraphs[0]; pp.alignment = PP_ALIGN.CENTER
r = pp.add_run(); r.text = "👩‍💻 Eng. Nada Ahmed  |  AI & Web Developer 🤖"; set_font(r, size=17, bold=True, color=TEAL_D)


# ---------- 2 Outline ----------
s = prs.slides.add_slide(BLANK)
header(s, "🗺️ خطة العرض  Outline", "رحلتنا في خمس محطات — من المشكلة إلى الحل والأثر", num=2, kicker="OUTLINE")
outline_items = [
    ("🔍", "المشكلة والفجوة", "The Problem & The Gap", "إيه الموجود؟ وإيه الناقص؟"),
    ("💧", "مشروعي هيضيف إيه؟", "What Ghaith Adds", "الحل والذكاء الاصطناعي"),
    ("🖥️", "صور النموذج الأولي", "Prototype Screens", "Dashboard • Smart Map • AI Forecast"),
    ("🎯", "الفايدة للمحافظة", "The Impact", "قيمة عملية ومؤشرات قياس KPIs"),
    ("🚀", "خطة التنفيذ والختام", "Roadmap & Closing", "مراحل قابلة للتنفيذ... وضحكة أخيرة 😄"),
]
for i, (icon, ar, en, desc) in enumerate(outline_items):
    y = 2.05 + i * 0.92
    add_shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, 1.6, y, 10.1, 0.78, fill=WHITE, line=LINE, radius=0.16)
    add_shape(s, MSO_SHAPE.OVAL, 10.75, y + 0.09, 0.6, 0.6, fill=[MINT, SAND_SOFT, CORAL_SOFT, GREEN_SOFT, MINT][i])
    text(s, 10.75, y + 0.18, 0.6, 0.45, icon, size=20, align=PP_ALIGN.CENTER)
    text(s, 6.4, y + 0.14, 4.15, 0.55, f"{i+1}. {ar}", size=21, bold=True)
    text(s, 3.6, y + 0.2, 2.7, 0.45, en, size=14, bold=True, color=TEAL, align=PP_ALIGN.CENTER)
    text(s, 1.85, y + 0.2, 1.9, 0.45, desc, size=12, color=MUTED, align=PP_ALIGN.CENTER)

# ---------- 3 Problem & Gap ----------
s = prs.slides.add_slide(BLANK)
header(s, "🔍 المشكلة: أين الفجوة؟  The Gap", "راجعت الجهود المعلنة في مطروح... ووجدت عناصر قوية، لكنها غير مربوطة في منظومة قرار واحدة", num=3, kicker="THE GAP")
card(s, 9.15, 2.15, 3.65, 3.5, "✅ موجود بالفعل", [
    "آبار وخزانات وسدود لحصاد الأمطار",
    "تحذيرات طقس وسيول",
    "خرائط وبيانات لدى جهات متعددة",
], fill=GREEN_SOFT, title_color=RGBColor(0x14, 0x7A, 0x45))
card(s, 4.85, 2.15, 3.95, 3.5, "⚠️ غير مكتمل", [
    "لا توجد صورة موحدة لحالة كل بئر وخزان قبل الموسم",
    "الصيانة لا تُرتب دائمًا حسب الخطر وعدد المستفيدين",
    "التحذير لا يصل لمستوى الوادي والطريق والتجمع",
], fill=SAND_SOFT, title_color=RGBColor(0x9A, 0x74, 0x14))
card(s, 0.55, 2.15, 3.95, 3.5, "💧 ما يضيفه غيث", [
    "Digital Twin لكل أصل حصاد مطر",
    "توقع الامتلاء وأيام كفاية المياه",
    "أولويات صيانة وتنبيه سيول قبل المشكلة",
], fill=WHITE, title_color=TEAL_D)

add_shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, 0.55, 5.8, 12.25, 0.95, fill=SAND_SOFT, line=SAND, radius=0.14)
text(s, 0.8, 6.02, 11.75, 0.55, "🌧️ مطروح لديها 13,690 بئر نشو  •  680 بئر روماني  •  2,041 خزان وجابية — التحدي هو إدارتها بذكاء قبل كل مطرة", size=17, bold=True, color=INK, align=PP_ALIGN.CENTER)

# ---------- 4 Solution ----------
s = prs.slides.add_slide(BLANK)
header(s, "💧 مشروعي هيضيف إيه؟  The Solution", "الجديد ليس البئر ولا الخريطة ولا توقع المطر منفردين... الجديد هو الربط بينهم", num=4, kicker="THE SOLUTION")
steps = [
    ("1  DATA", "بيانات", "طقس • آبار وخزانات\nوديان • مستفيدون\nصور أقمار صناعية"),
    ("2  AI ENGINE", "ذكاء اصطناعي", "توقع الامتلاء\nدرجة خطر Risk Score\nترتيب أولويات"),
    ("3  DECISION", "قرار جاهز", "أين نصون؟ أين نحذر؟\nأين نوجه الدعم؟\nومتى؟"),
    ("4  IMPACT", "أثر قابل للقياس", "جاهزية أعلى\nمياه محصودة أكثر\nمخاطر أقل"),
]
for i, (en, ar, body) in enumerate(steps):
    x = 9.85 - i * 3.22
    fill = [WHITE, MINT, SAND_SOFT, GREEN_SOFT][i]
    add_shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x, 2.3, 2.95, 3.15, fill=fill, line=LINE, radius=0.08)
    text(s, x + 0.15, 2.55, 2.65, 0.4, en, size=13, bold=True, color=TEAL_D, align=PP_ALIGN.CENTER)
    text(s, x + 0.15, 3.0, 2.65, 0.6, ar, size=24, bold=True, align=PP_ALIGN.CENTER)
    text(s, x + 0.2, 3.85, 2.55, 1.4, body, size=16, color=MUTED, align=PP_ALIGN.CENTER)
    if i < 3:
        text(s, x - 0.42, 3.55, 0.5, 0.5, "←", size=28, bold=True, color=TEAL, align=PP_ALIGN.CENTER)
pill = add_shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, 3.15, 5.85, 7.0, 0.75, fill=WHITE, line=TEAL, radius=0.5)
tf = pill.text_frame; tf.word_wrap = True; p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
r = p.add_run(); r.text = "Human in the Loop — القرار النهائي للمسؤول، وغيث يشرح سبب التوصية"; set_font(r, size=16, bold=True, color=TEAL_D)

# ---------- 5-7 Screenshots ----------
screenshot_slide(5, "PROTOTYPE 1", "📊 النموذج الأولي: لوحة القيادة  Dashboard",
                 "صورة واحدة لحالة المحافظة قبل المطرة — Readiness Score وتنبيهات ذكية",
                 "01-dashboard.png",
                 ["✅ جاهزية أصول حصاد المطر 86%", "🌧️ محاكي مطر تفاعلي AI Simulator", "🔔 تنبيهات مرتبة بالأولوية", "🤖 توصية ذكاء اصطناعي واضحة"])
screenshot_slide(6, "PROTOTYPE 2", "🗺️ خريطة الخطر الذكية  Smart Map",
                 "كل بئر وخزان وسد على الخريطة بلون يعبر عن حالته ودرجة خطره",
                 "02-map.png",
                 ["🟢 أخضر = جاهز Ready", "🟡 أصفر = يحتاج متابعة Watch", "🔴 أحمر = صيانة عاجلة Urgent", "👆 تفاصيل كل أصل بضغطة واحدة"])
screenshot_slide(7, "PROTOTYPE 3", "🤖 توقع البئر وخطة الصيانة  AI Forecast",
                 "نفس المطرة... نتيجة مختلفة تمامًا إذا تم تجهيز البئر قبلها",
                 "03-well.png",
                 ["📈 امتلاء متوقع قبل / بعد الصيانة", "🧠 Explainable AI: سبب التوصية", "🛠️ خطة صيانة مرتبة بالأولوية", "🧭 مسار ذكي لفرق الصيانة"])

# ---------- 8 Impact ----------
s = prs.slides.add_slide(BLANK)
header(s, "🎯 المشروع هيفيد المحافظة في إيه؟  The Impact", "دي أهم سلايد: قيمة عملية للقرار والمواطن والموارد", num=8, kicker="THE IMPACT")
impacts = [
    ("🛡️ حماية استثمارات موجودة", "صيانة قبل الموسم للأصول الأعلى خطرًا والأكثر خدمة للناس، بدل التدخل بعد التعطل."),
    ("💧 مياه أكثر من نفس المطرة", "تجهيز الآبار والخزانات قبل المطر يقلل الفاقد ويرفع أيام كفاية المياه."),
    ("🐑 دعم الزراعة والبرقي", "إنذار مبكر لنقص المياه والمراعي وتوجيه الدعم والقوافل للتجمعات الأشد احتياجًا."),
    ("🌊 سيول أقل مفاجأة", "تنبيه على مستوى الوادي والطريق والتجمع، لا تحذير عام فقط."),
    ("🎯 قرار أسرع وأوضح", "لوحة واحدة تجيب: أين الخطر؟ أين الاحتياج؟ وما الإجراء المقترح؟"),
    ("📊 أثر قابل للقياس KPIs", "نسبة الجاهزية، زمن الاستجابة، دقة التوقع، وعدد الأسر المستفيدة."),
]
for i, (title, body) in enumerate(impacts):
    col = i % 3; row = i // 3
    x = 9.05 - col * 4.28; y = 2.15 + row * 2.35
    add_shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, 3.95, 2.1, fill=WHITE, line=LINE, radius=0.08)
    text(s, x + 0.25, y + 0.18, 3.45, 0.65, title, size=18, bold=True, color=TEAL_D)
    text(s, x + 0.25, y + 0.95, 3.45, 1.05, body, size=15, color=MUTED)

# ---------- 9 Roadmap ----------
s = prs.slides.add_slide(BLANK)
header(s, "🚀 قابل للتنفيذ على مراحل  Roadmap", "نبدأ صغيرًا ببيانات حقيقية، ونثبت القيمة، ثم نتوسع", num=9, kicker="ROADMAP")
phases = [
    ("Phase 1 — MVP", "حصر ورقمنة", "قاعدة بيانات الآبار والخزانات والسدود + خريطة تفاعلية"),
    ("Phase 2 — Forecast", "تنبؤ وتنبيه", "ربط الطقس وتوقع الامتلاء وخطر الوديان"),
    ("Phase 3 — Optimize", "تحسين القرار", "أولويات صيانة ومسارات فرق وتوجيه دعم"),
    ("Phase 4 — Learn", "تعلم مستمر", "مقارنة التوقع بالواقع بعد كل مطرة وتحسين النموذج"),
]
for i, (en, ar, body) in enumerate(phases):
    x = 9.85 - i * 3.22
    add_shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, x, 2.35, 2.95, 3.0, fill=WHITE, line=LINE, radius=0.08)
    add_shape(s, MSO_SHAPE.OVAL, x + 1.05, 2.6, 0.85, 0.85, fill=[MINT, SAND_SOFT, CORAL_SOFT, GREEN_SOFT][i])
    text(s, x + 1.05, 2.78, 0.85, 0.5, str(i + 1), size=26, bold=True, color=TEAL_D, align=PP_ALIGN.CENTER)
    text(s, x + 0.15, 3.6, 2.65, 0.4, en, size=12, bold=True, color=TEAL, align=PP_ALIGN.CENTER)
    text(s, x + 0.15, 4.0, 2.65, 0.55, ar, size=21, bold=True, align=PP_ALIGN.CENTER)
    text(s, x + 0.25, 4.65, 2.45, 0.85, body, size=14, color=MUTED, align=PP_ALIGN.CENTER)
text(s, 1.7, 5.85, 9.9, 0.7,
     "شركاء البيانات: المحافظة • مركز التنمية المستدامة • الزراعة • الموارد المائية والري • الأرصاد",
     size=17, bold=True, color=TEAL_D, align=PP_ALIGN.CENTER)

# ---------- 10 Closing ----------
s = prs.slides.add_slide(BLANK)
background(s, num=10, kicker="THANK YOU")
text(s, 1.6, 0.9, 10.1, 0.8, "💧🌧️", size=44, align=PP_ALIGN.CENTER)
text(s, 1.4, 1.85, 10.5, 1.6,
     "إحنا مش هنقدر نقول للمطرة:\n«استني شوية لحد ما نجهز!» 😄",
     size=38, bold=True, align=PP_ALIGN.CENTER)
text(s, 1.9, 3.65, 9.5, 1.1,
     "بس مع «غيث مطروح» هنكون جاهزين قبل ما توصل...\nيعني بدل ما المطرة تفاجئنا، إحنا اللي نفاجئها بالاستعداد.",
     size=24, color=TEAL_D, align=PP_ALIGN.CENTER)
pill = add_shape(s, MSO_SHAPE.ROUNDED_RECTANGLE, 4.15, 5.15, 5.0, 0.8, fill=SAND_SOFT, line=SAND, radius=0.5)
tf = pill.text_frame; tf.word_wrap = True; p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
r = p.add_run(); r.text = "قبل المطرة... كل قطرة بحساب"; set_font(r, size=21, bold=True, color=INK)
text(s, 3.4, 6.2, 6.5, 0.55, "Thank You — شكرًا لحسن استماعكم  •  أسئلتكم؟", size=18, bold=True, color=MUTED, align=PP_ALIGN.CENTER)

# Speaker notes (Arabic talking points)
notes = [
    "عرفي بنفسك: Eng. Nada Ahmed, AI & Web Developer. ثم السؤال الافتتاحي: في مطروح المطرة مصدر حياة وممكن تتحول لخطر، هل إحنا جاهزين لها قبل ما تنزل؟",
    "اعرضي خطة العرض بسرعة: مشكلة وفجوة، مشروعي هيضيف إيه، صور النموذج، الفايدة للمحافظة، خطة التنفيذ والختام.",
    "لا تقولي الفكرة غير موجودة بشكل مطلق. قولي: راجعت الجهود المعلنة ولم أجد منظومة موحدة تربط الحصاد والصيانة التنبؤية وخطر السيول في قرار واحد. واذكري أرقام الآبار والخزانات.",
    "الجديد هو الربط: بيانات ثم ذكاء اصطناعي ثم قرار ثم أثر. القرار النهائي للمسؤول والمنصة تشرح سبب التوصية.",
    "اعرضي النموذج: جاهزية عامة، محاكي مطر تفاعلي، تنبيهات وتوصية. البيانات تجريبية للتوضيح.",
    "الخريطة تحول الأصول المنتشرة إلى صورة واحدة ملونة حسب الخطر، وكل أصل له تفاصيل وإجراء مقترح.",
    "ركزي على مثال البئر: نفس المطرة تعطي نتيجة أفضل إذا تم التطهير قبلها. ثم اذكري خطة الصيانة والمسار الذكي.",
    "أهم سلايد: حماية الاستثمارات، مياه أكثر من نفس المطرة، دعم الزراعة والبرقي، تقليل مفاجأة السيول، قرار أسرع، ومؤشرات قياس واضحة.",
    "التنفيذ مرحلي: حصر ورقمنة، تنبؤ وتنبيه، تحسين قرار، تعلم بعد كل مطرة. نبدأ بنطاق محدود ونثبت القيمة.",
    "اختمي بابتسامة: مش هنقدر نقول للمطرة استني لحد ما نجهز، بس مع غيث هنكون جاهزين قبل ما توصل. ثم اشكري اللجنة وافتحي الأسئلة.",
]
for slide, note in zip(prs.slides, notes):
    slide.notes_slide.placeholders[1].text = note

os.makedirs(os.path.dirname(OUT), exist_ok=True)
prs.save(OUT)
print(f"Saved {OUT} with {len(prs.slides.slides if hasattr(prs.slides,'slides') else prs.slides._sldIdLst)} slides")

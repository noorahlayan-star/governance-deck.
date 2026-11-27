# -*- coding: utf-8 -*-
"""
توليد عرض تقديمي عربي (RTL) عن نموذج الحوكمة لشركة ناشئة
الهيكل التنظيمي + السياسات الأساسية + تحليل SWOT

التشغيل:  python build_deck.py
المخرج :  output/governance_deck.pptx
ملاحظة :  كل البيانات المستخدمة افتراضية/تقديرية، عدّلها في قسم CONTENT.
"""
import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# ---------- الهوية البصرية ----------
NAVY = RGBColor(0x0B, 0x1F, 0x3A)
GOLD = RGBColor(0xC9, 0xA2, 0x27)
LIGHT = RGBColor(0xF5, 0xF1, 0xE6)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GRAY = RGBColor(0x44, 0x4B, 0x57)
FONT = "Cairo"  # بدائل: Tajawal / Segoe UI

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
BLANK = prs.slide_layouts[6]
W, H = 13.333, 7.5


# ---------- دوال مساعدة ----------
def rtl(par, align=PP_ALIGN.RIGHT):
    par._p.get_or_add_pPr().set("rtl", "1")
    par.alignment = align


def style(run, size, color=GRAY, bold=False):
    run.font.name, run.font.size, run.font.bold = FONT, Pt(size), bold
    run.font.color.rgb = color


def add_text(slide, text, x, y, w, h, size=18, color=GRAY, bold=False,
             align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap, tf.vertical_anchor = True, anchor
    p = tf.paragraphs[0]
    rtl(p, align)
    style(p.add_run(), size, color, bold)
    p.runs[0].text = text
    return tb


def add_bullets(slide, items, x, y, w, h, size=20, color=GRAY):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    for i, it in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        rtl(p)
        p.space_after = Pt(10)
        r = p.add_run()
        r.text = "◄  " + it
        style(r, size, color)


def add_box(slide, x, y, w, h, fill, text="", size=16, color=WHITE, bold=True,
            shape=MSO_SHAPE.ROUNDED_RECTANGLE):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    s.line.fill.background()
    tf = s.text_frame
    tf.word_wrap, tf.vertical_anchor = True, MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    rtl(p, PP_ALIGN.CENTER)
    r = p.add_run()
    r.text = text
    style(r, size, color, bold)
    return s


def new_slide(title, notes="", dark=False):
    s = prs.slides.add_slide(BLANK)
    bg = s.background.fill
    bg.solid()
    bg.fore_color.rgb = NAVY if dark else WHITE
    if not dark:
        add_box(s, 0, 0, W, 1.2, NAVY, shape=MSO_SHAPE.RECTANGLE)
        add_box(s, 0, 1.2, W, 0.06, GOLD, shape=MSO_SHAPE.RECTANGLE)
        add_text(s, title, 0.6, 0.2, W - 1.2, 0.8, 30, WHITE, True,
                 anchor=MSO_ANCHOR.MIDDLE)
    if notes:
        s.notes_slide.notes_text_frame.text = notes
    return s


def add_table(slide, header, rows, x=0.6, y=1.7, w=W - 1.2, row_h=0.6, size=15):
    # الأعمدة تُعكس ليظهر العمود الأول على اليمين
    header = header[::-1]
    rows = [r[::-1] for r in rows]
    shape = slide.shapes.add_table(len(rows) + 1, len(header), Inches(x),
                                   Inches(y), Inches(w), Inches(row_h * (len(rows) + 1)))
    tbl = shape.table
    for c, txt in enumerate(header):
        fill_cell(tbl.cell(0, c), txt, NAVY, WHITE, size, True)
    for r, row in enumerate(rows, start=1):
        for c, txt in enumerate(row):
            fill_cell(tbl.cell(r, c), txt, LIGHT if r % 2 else WHITE, GRAY, size)


def fill_cell(cell, text, bg, fg, size, bold=False):
    cell.fill.solid()
    cell.fill.fore_color.rgb = bg
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = cell.text_frame.paragraphs[0]
    rtl(p)
    r = p.add_run()
    r.text = text
    style(r, size, fg, bold)


# ============================================================
# المحتوى (افتراضي – عدّله ليناسب شركتك)
# ============================================================
COMPANY = "نوفا باي (NovaPay) – شركة افتراضية"
PRESENTER = "اسم المقدّم"
DATE = "2026"

# 1) العنوان
s = new_slide("", "افتتاح العرض وتعريف الموضوع.", dark=True)
add_box(s, 0, 3.0, W, 0.06, GOLD, shape=MSO_SHAPE.RECTANGLE)
add_text(s, "نموذج الحوكمة في شركة ناشئة", 0.8, 1.2, W - 1.6, 1.0, 44, WHITE, True, PP_ALIGN.CENTER)
add_text(s, "الهيكل التنظيمي · السياسات الأساسية · تحليل SWOT", 0.8, 2.1, W - 1.6, 0.7, 24, GOLD, False, PP_ALIGN.CENTER)
add_text(s, COMPANY, 0.8, 3.4, W - 1.6, 0.6, 22, WHITE, False, PP_ALIGN.CENTER)
add_text(s, f"{PRESENTER}  |  {DATE}", 0.8, 4.2, W - 1.6, 0.6, 18, LIGHT, False, PP_ALIGN.CENTER)

# 2) المقدمة
s = new_slide("المقدمة: لماذا الحوكمة للشركات الناشئة؟",
              "الحوكمة ليست رفاهية؛ هي أساس جذب المستثمرين وتقليل المخاطر منذ البداية.")
add_bullets(s, ["الحوكمة تضع قواعد واضحة لاتخاذ القرار والمساءلة",
                "تزيد ثقة المستثمرين والشركاء وتسهّل التمويل",
                "تحدّ من النزاعات بين المؤسسين والمخاطر التشغيلية",
                "تدعم قابلية النمو والتوسع المنظّم",
                "هدف العرض: بناء نموذج حوكمة عملي وخفيف"], 0.8, 1.7, W - 1.6, 5)

# 3) نبذة عن الشركة
s = new_slide("نبذة عن الشركة المختارة",
              "بيانات افتراضية لأغراض العرض؛ استبدلها ببيانات شركتك الحقيقية.")
add_table(s, ["البند", "التفاصيل"], [
    ["الاسم", "نوفا باي (افتراضية)"],
    ["المجال", "التقنية المالية – المدفوعات الإلكترونية"],
    ["الدولة", "الجزائر"],
    ["عدد الموظفين", "15 (تقديري)"],
    ["المرحلة", "تأسيس / بداية النمو"],
    ["الرؤية", "حلول دفع رقمية آمنة وميسّرة للمتاجر الصغيرة"],
], y=1.7, row_h=0.7, size=18)

# 4) الإطار النظري
s = new_slide("الإطار النظري للحوكمة",
              "نعتمد مبادئ منظمة OECD كمرجع، مع تبسيطها لتناسب حجم الشركة الناشئة.")
for i, (t, d) in enumerate([("الشفافية", "إفصاح واضح"), ("المساءلة", "تحديد المسؤول"),
                            ("العدالة", "حقوق متساوية"), ("المسؤولية", "التزام أخلاقي وقانوني")]):
    x = W - 0.8 - (i + 1) * 3.0 + 0.2
    add_box(s, x, 2.0, 2.7, 1.2, NAVY, t, 24)
    add_text(s, d, x, 3.3, 2.7, 0.6, 18, GRAY, False, PP_ALIGN.CENTER)
add_text(s, "النموذج المعتمد: مبادئ OECD لحوكمة الشركات (مبسّطة)", 0.8, 5.0, W - 1.6, 0.8, 22, NAVY, True, PP_ALIGN.CENTER)

# 5) تقييم الوضع الحالي
s = new_slide("تقييم وضع الحوكمة الحالي",
              "الدرجات تقديرية من 5 لأغراض التوضيح.")
add_table(s, ["المحور", "درجة النضج", "نقطة الضعف"], [
    ["هيكل القرار", "2 / 5", "تمركز القرار عند المؤسس"],
    ["الرقابة المالية", "2 / 5", "لا فصل بين المهام"],
    ["السياسات المكتوبة", "1 / 5", "غياب وثائق رسمية"],
    ["حماية البيانات", "2 / 5", "لا سياسة وصول واضحة"],
    ["التقارير والمتابعة", "2 / 5", "لا مؤشرات أداء دورية"],
], row_h=0.75, size=18)

# 6) الهيكل التنظيمي
s = new_slide("الهيكل التنظيمي المقترح",
              "هيكل مبسّط من ثلاثة مستويات مع لجنتين مصغّرتين مناسبتين لحجم الشركة.")
add_box(s, 5.2, 1.5, 2.9, 0.7, NAVY, "الجمعية العامة للشركاء", 16)
add_box(s, 5.2, 2.5, 2.9, 0.7, NAVY, "مجلس الإدارة", 16)
add_box(s, 9.2, 2.5, 3.2, 0.7, GOLD, "لجنة التدقيق والمخاطر", 15, NAVY)
add_box(s, 0.9, 2.5, 3.2, 0.7, GOLD, "لجنة التعيينات والمكافآت", 15, NAVY)
add_box(s, 5.2, 3.5, 2.9, 0.7, NAVY, "المدير العام", 16)
for i, d in enumerate(["الإدارة المالية", "العمليات", "التسويق", "الموارد البشرية", "التقنية"]):
    add_box(s, W - 0.7 - (i + 1) * 2.45 + 0.15, 4.9, 2.2, 0.9, RGBColor(0x2F, 0x4B, 0x73), d, 15)
for (x1, y1, x2, y2) in [(6.65, 2.2, 6.65, 2.5), (6.65, 3.2, 6.65, 3.5), (6.65, 4.2, 6.65, 4.55),
                         (1.2, 4.55, 12.1, 4.55), (9.2, 2.85, 8.1, 2.85), (4.1, 2.85, 5.2, 2.85)]:
    ln = s.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    ln.line.color.rgb, ln.line.width = GRAY, Pt(1.5)

# 7) الأدوار والمسؤوليات
s = new_slide("الأدوار والمسؤوليات", "كل منصب مرتبط بمخرجات قابلة للقياس.")
add_table(s, ["المنصب", "المهام الرئيسية"], [
    ["مجلس الإدارة", "الاستراتيجية، اعتماد الميزانية، الإشراف على الإدارة"],
    ["المدير العام", "التنفيذ اليومي ورفع التقارير للمجلس"],
    ["الإدارة المالية", "الميزانية، الرقابة الداخلية، التقارير المالية"],
    ["الموارد البشرية", "التوظيف، التقييم، تطبيق مدونة السلوك"],
    ["التقنية", "أمن المعلومات وحماية البيانات"],
    ["لجنة التدقيق", "مراجعة المخاطر والالتزام"],
], row_h=0.7, size=17)

# 8) السياسات (شريحتان)
policies = [
    ("سياسة الحوكمة وصنع القرار", "هدف: وضوح الصلاحيات.", "نطاق: جميع الإدارات.",
     "بنود: مصفوفة صلاحيات، اجتماع مجلس ربع سنوي، توثيق القرارات.", "المسؤول: المدير العام"),
    ("سياسة تضارب المصالح", "هدف: منع التعارض بين المصلحة الشخصية والشركة.", "نطاق: الموظفون والمجلس.",
     "بنود: إفصاح سنوي، الامتناع عن التصويت، سجل للحالات.", "المسؤول: لجنة التدقيق"),
    ("سياسة الموارد البشرية", "هدف: توظيف عادل وتطوير الكفاءات.", "نطاق: كل الموظفين.",
     "بنود: وصف وظيفي، تقييم سنوي، آلية للشكاوى.", "المسؤول: الموارد البشرية"),
    ("السياسة المالية والرقابة الداخلية", "هدف: سلامة الأموال ودقة التقارير.", "نطاق: الإدارة المالية.",
     "بنود: فصل المهام، توقيعان للمدفوعات الكبرى، مراجعة ربع سنوية.", "المسؤول: المدير المالي"),
    ("سياسة حماية البيانات", "هدف: حماية بيانات العملاء.", "نطاق: الأنظمة والموظفون.",
     "بنود: تصنيف البيانات، صلاحيات الوصول، التبليغ عن الحوادث.", "المسؤول: مدير التقنية"),
    ("مدونة السلوك المهني", "هدف: ترسيخ الأخلاقيات.", "نطاق: الجميع.",
     "بنود: النزاهة، السرية، الهدايا، الإبلاغ عن المخالفات.", "المسؤول: الموارد البشرية"),
]
for part in (0, 1):
    s = new_slide(f"السياسات الأساسية ({part + 1}/2)", "نص مختصر لكل سياسة: الهدف، النطاق، البنود، المسؤول.")
    for i, pol in enumerate(policies[part * 3:(part + 1) * 3]):
        x = W - 0.5 - (i + 1) * 4.1 + 0.1
        add_box(s, x, 1.6, 3.9, 0.8, NAVY, pol[0], 16)
        add_bullets(s, list(pol[1:]), x, 2.5, 3.9, 4.5, 14)

# 9) الرقابة والمتابعة
s = new_slide("آليات الرقابة والمتابعة", "مؤشرات بسيطة تُراجع شهريًا وتُرفع للمجلس ربع سنويًا.")
add_bullets(s, ["مؤشرات الأداء: نسبة تنفيذ القرارات، التزام الميزانية، زمن حل الشكاوى",
                "تقرير شهري للمدير العام وربع سنوي للمجلس",
                "تدقيق داخلي سنوي (أو استعانة بمدقق خارجي)",
                "سجل المخاطر يُحدَّث كل ربع سنة",
                "قناة آمنة للإبلاغ عن المخالفات"], 0.8, 1.7, W - 1.6, 5)

# 10) SWOT
s = new_slide("تحليل SWOT", "جميع النقاط تقديرية وقابلة للتعديل حسب الشركة.")
swot = [
    ("نقاط القوة", RGBColor(0x2E, 0x7D, 0x32), ["فريق تقني شاب ومرن", "قرارات سريعة", "منتج مبتكر", "تكلفة تشغيل منخفضة"]),
    ("نقاط الضعف", RGBColor(0xC6, 0x28, 0x28), ["غياب سياسات مكتوبة", "تمركز القرار", "موارد مالية محدودة", "خبرة إدارية قليلة"]),
    ("الفرص", RGBColor(0x15, 0x65, 0xC0), ["نمو الدفع الإلكتروني", "دعم الدولة للشركات الناشئة", "شراكات مع البنوك", "رقمنة التجارة"]),
    ("التهديدات", RGBColor(0xEF, 0x6C, 0x00), ["منافسة قوية", "تغيّر اللوائح", "مخاطر الأمن السيبراني", "صعوبة التمويل"]),
]
for i, (t, col, pts) in enumerate(swot):
    x = 6.8 if i % 2 == 0 else 0.5
    y = 1.5 if i < 2 else 4.4
    add_box(s, x, y, 6.0, 0.55, col, t, 18)
    add_bullets(s, pts, x, y + 0.6, 6.0, 2.2, 14)

# 11) استراتيجيات TOWS
s = new_slide("استراتيجيات مستخلصة من SWOT", "ربط كل استراتيجية بتحسين الحوكمة.")
add_table(s, ["النوع", "الاستراتيجية"], [
    ["SO", "استثمار المرونة التقنية لبناء حوكمة رقمية خفيفة"],
    ["WO", "الاستفادة من برامج الدعم لتمويل التدقيق والتدريب"],
    ["ST", "استخدام الفريق التقني لتعزيز الأمن السيبراني والامتثال"],
    ["WT", "كتابة السياسات وتوزيع الصلاحيات لتقليل المخاطر"],
], row_h=0.9, size=18)

# 12) خارطة الطريق
s = new_slide("خارطة طريق التنفيذ (6–12 شهرًا)", "الجدول الزمني تقديري.")
add_table(s, ["المرحلة", "المدة", "المسؤول", "المخرجات"], [
    ["التشخيص", "الشهر 1", "المدير العام", "تقرير الوضع الحالي"],
    ["الهيكل واللجان", "الشهران 2–3", "مجلس الإدارة", "هيكل معتمد"],
    ["كتابة السياسات", "الأشهر 3–5", "الإدارات", "6 سياسات معتمدة"],
    ["التدريب والنشر", "الأشهر 5–7", "الموارد البشرية", "تدريب شامل"],
    ["المتابعة والتدقيق", "الأشهر 8–12", "لجنة التدقيق", "تقرير تدقيق أول"],
], row_h=0.8, size=16)

# 13) المخاطر
s = new_slide("المخاطر المحتملة وكيفية التعامل معها", "المخاطر مرتبطة بتطبيق نموذج الحوكمة نفسه.")
add_table(s, ["الخطر", "المعالجة"], [
    ["مقاومة التغيير", "إشراك الفريق والتدريب المبكر"],
    ["بيروقراطية زائدة", "الحفاظ على سياسات مختصرة ومرنة"],
    ["نقص الموارد", "ترتيب الأولويات وتنفيذ تدريجي"],
    ["ضعف الالتزام", "ربط التقييم بمؤشرات الحوكمة"],
], row_h=0.85, size=18)

# 14) الخاتمة
s = new_slide("الخاتمة والتوصيات", "تلخيص أهم الرسائل ودعوة لاعتماد النموذج.")
add_bullets(s, ["الحوكمة الخفيفة تناسب الشركات الناشئة وتدعم نموها",
                "اعتماد الهيكل واللجان المقترحة خلال 3 أشهر",
                "إصدار السياسات الست وتعميمها على الجميع",
                "متابعة المؤشرات وتحديث التحليل سنويًا"], 0.8, 1.7, W - 1.6, 5)

# 15) الأسئلة
s = new_slide("", "فتح باب النقاش.", dark=True)
add_text(s, "شكرًا لكم", 0.8, 2.2, W - 1.6, 1.2, 54, WHITE, True, PP_ALIGN.CENTER)
add_text(s, "الأسئلة والمناقشة", 0.8, 3.5, W - 1.6, 0.8, 28, GOLD, False, PP_ALIGN.CENTER)
add_text(s, "المراجع: OECD Principles of Corporate Governance (G20/OECD) – قوانين الشركات المحلية",
         0.8, 5.6, W - 1.6, 0.8, 16, LIGHT, False, PP_ALIGN.CENTER)

# ---------- الحفظ ----------
os.makedirs("output", exist_ok=True)
prs.save("output/governance_deck.pptx")
print("تم إنشاء: output/governance_deck.pptx")

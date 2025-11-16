#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
إنشاء عرض تقديمي احترافي لنادي الإسماعيلي الرياضي
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
import arabic_reshaper
from bidi.algorithm import get_display

# ألوان نادي الإسماعيلي (أصفر وأسود)
ISMAILY_YELLOW = RGBColor(255, 204, 0)  # الأصفر الذهبي
ISMAILY_BLACK = RGBColor(0, 0, 0)  # الأسود
ISMAILY_DARK_YELLOW = RGBColor(204, 163, 0)  # أصفر داكن
WHITE = RGBColor(255, 255, 255)  # أبيض
GRAY = RGBColor(128, 128, 128)  # رمادي

def fix_arabic_text(text):
    """تصحيح اتجاه النص العربي"""
    reshaped_text = arabic_reshaper.reshape(text)
    bidi_text = get_display(reshaped_text)
    return bidi_text

def add_title_slide(prs, title, subtitle=""):
    """إضافة شريحة عنوان رئيسية"""
    slide_layout = prs.slide_layouts[6]  # Blank layout
    slide = prs.slides.add_slide(slide_layout)
    
    # خلفية صفراء
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = ISMAILY_YELLOW
    
    # إضافة شريط أسود في الأعلى
    top_bar = slide.shapes.add_shape(
        1,  # Rectangle
        Inches(0), Inches(0),
        Inches(10), Inches(1.5)
    )
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = ISMAILY_BLACK
    top_bar.line.fill.background()
    
    # العنوان الرئيسي
    title_box = slide.shapes.add_textbox(
        Inches(0.5), Inches(0.3),
        Inches(9), Inches(1)
    )
    title_frame = title_box.text_frame
    title_frame.text = fix_arabic_text(title)
    title_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    title_frame.paragraphs[0].font.size = Pt(44)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = ISMAILY_YELLOW
    
    # العنوان الفرعي
    if subtitle:
        subtitle_box = slide.shapes.add_textbox(
            Inches(1), Inches(3),
            Inches(8), Inches(2)
        )
        subtitle_frame = subtitle_box.text_frame
        subtitle_frame.text = fix_arabic_text(subtitle)
        subtitle_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        subtitle_frame.paragraphs[0].font.size = Pt(28)
        subtitle_frame.paragraphs[0].font.color.rgb = ISMAILY_BLACK
    
    return slide

def add_content_slide(prs, title, content_list, slide_number=""):
    """إضافة شريحة محتوى"""
    slide_layout = prs.slide_layouts[6]  # Blank layout
    slide = prs.slides.add_slide(slide_layout)
    
    # خلفية بيضاء
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = WHITE
    
    # شريط علوي أصفر
    top_bar = slide.shapes.add_shape(
        1,  # Rectangle
        Inches(0), Inches(0),
        Inches(10), Inches(0.8)
    )
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = ISMAILY_YELLOW
    top_bar.line.fill.background()
    
    # العنوان
    title_box = slide.shapes.add_textbox(
        Inches(0.5), Inches(0.15),
        Inches(8.5), Inches(0.5)
    )
    title_frame = title_box.text_frame
    title_frame.text = fix_arabic_text(title)
    title_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
    title_frame.paragraphs[0].font.size = Pt(32)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = ISMAILY_BLACK
    
    # رقم الشريحة
    if slide_number:
        number_box = slide.shapes.add_textbox(
            Inches(9), Inches(0.15),
            Inches(0.5), Inches(0.5)
        )
        number_frame = number_box.text_frame
        number_frame.text = slide_number
        number_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        number_frame.paragraphs[0].font.size = Pt(24)
        number_frame.paragraphs[0].font.bold = True
        number_frame.paragraphs[0].font.color.rgb = ISMAILY_BLACK
    
    # المحتوى
    content_box = slide.shapes.add_textbox(
        Inches(0.8), Inches(1.2),
        Inches(8.4), Inches(5)
    )
    content_frame = content_box.text_frame
    content_frame.word_wrap = True
    
    for item in content_list:
        p = content_frame.add_paragraph()
        p.text = fix_arabic_text(item)
        p.alignment = PP_ALIGN.RIGHT
        p.font.size = Pt(18)
        p.font.color.rgb = ISMAILY_BLACK
        p.space_before = Pt(10)
        p.level = 0
        
        # إضافة bullet point
        p.bullet = True
    
    # إزالة الفقرة الأولى الفارغة
    if content_frame.paragraphs[0].text == "":
        content_frame.paragraphs[0]._element.getparent().remove(content_frame.paragraphs[0]._element)
    
    # شريط سفلي أسود
    bottom_bar = slide.shapes.add_shape(
        1,  # Rectangle
        Inches(0), Inches(6.7),
        Inches(10), Inches(0.8)
    )
    bottom_bar.fill.solid()
    bottom_bar.fill.fore_color.rgb = ISMAILY_BLACK
    bottom_bar.line.fill.background()
    
    return slide

def create_ismaily_presentation():
    """إنشاء العرض التقديمي الكامل"""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # الشريحة 1: العنوان الرئيسي
    add_title_slide(
        prs,
        "النادي الإسماعيلي: استثمار في المستقبل",
        "عرض تقديمي شامل لمشروع تطوير وإدارة النادي الإسماعيلي"
    )
    
    # الشريحة 2: رؤية عامة عن المشروع
    add_content_slide(
        prs,
        "رؤية عامة عن المشروع",
        [
            "الجهة المقدمة: شركة الماسة للإعلان والتسويق",
            "شركة رائدة في مجال التسويق والإعلان في الإمارات ودول مجلس التعاون الخليجي",
            "تأسست عام 2008 وتعمل في المجال التجاري والرياضي",
            "تمتلك الكوادر البشرية القادرة على إدارة المشاريع التجارية والرياضية"
        ],
        "1"
    )
    
    # الشريحة 3: الأهداف الرئيسية
    add_content_slide(
        prs,
        "الأهداف الرئيسية للمشروع",
        [
            "تأسيس شركة الكرة وتأمين التمويل اللازم لإنشائها",
            "إدارة الأصول المملوكة للنادي بما يضمن الاستدامة المالية",
            "النهوض بالنادي اجتماعياً وتفعيل دوره المجتمعي",
            "زيادة ارتباط أبناء المحافظة بالنادي",
            "عودة النادي رياضياً لمكانته كقطب من أقطاب الرياضة المصرية",
            "تنمية موارد النادي وجعله مؤسسة قائمة تدر الأموال والربح"
        ],
        "2"
    )
    
    # الشريحة 4: الإسماعيلي - الهوية والتاريخ
    add_content_slide(
        prs,
        "الإسماعيلي... هوية الإسماعيلية وقلب منطقة القناة",
        [
            "أول نادٍ مصري من خارج العاصمتين يفوز ببطولة أفريقيا",
            "قاعدة جماهيرية ضخمة في منطقة القناة",
            "تاريخ عريق وإنجازات رياضية مشرفة",
            "رمز للهوية المحلية والفخر الوطني"
        ],
        "3"
    )
    
    # الشريحة 5: التحديات والفرص
    add_content_slide(
        prs,
        "التحديات الحالية تفتح الباب لفرص استثمارية غير مسبوقة",
        [
            "تحليل SWOT شامل للنادي",
            "نقاط القوة: التاريخ العريق والقاعدة الجماهيرية",
            "نقاط الضعف: التحديات المالية والإدارية الحالية",
            "الفرص: إمكانيات استثمارية هائلة غير مستغلة",
            "التهديدات: المنافسة والتحديات الاقتصادية"
        ],
        "4"
    )
    
    # الشريحة 6: الرؤية الاستراتيجية
    add_content_slide(
        prs,
        "رؤيتنا: التميز الرياضي والاجتماعي عبر حوكمة احترافية",
        [
            "رؤية استراتيجية على المدى الطويل (10 سنوات)",
            "إدارة احترافية لأصول النادي",
            "التركيز على الشفافية والحوكمة الرشيدة",
            "التنمية المجتمعية والمسؤولية الاجتماعية",
            "بناء مؤسسة رياضية مستدامة"
        ],
        "5"
    )
    
    # الشريحة 7: المنظومة الرياضية
    add_content_slide(
        prs,
        "بناء منظومة رياضية مستدامة لا تعتمد على الأفراد",
        [
            "هيكلة احترافية للفريق الأول",
            "تطوير شامل لقطاع الناشئين",
            "التعاقدات الاحترافية وفق معايير دولية",
            "برامج تدريبية متطورة",
            "استقطاب الكفاءات الفنية والإدارية"
        ],
        "6"
    )
    
    # الشريحة 8: البنية التحتية
    add_content_slide(
        prs,
        "تحديث وإدارة المنشآت لخدمة الأعضاء وتحقيق عوائد مالية",
        [
            "تطوير الملعب الرئيسي والملاعب الفرعية",
            "تحديث المنشآت الاجتماعية والترفيهية",
            "إنشاء أكاديميات رياضية متخصصة",
            "بناء فندق داخل النادي للمعسكرات",
            "إنشاء متحف النادي للتراث الرياضي"
        ],
        "7"
    )
    
    # الشريحة 9: الدور المجتمعي
    add_content_slide(
        prs,
        "النادي كشريك فاعل في تنمية محافظة الإسماعيلية",
        [
            "برامج التنمية المجتمعية والاجتماعية",
            "خدمة المجتمع المحلي وأبناء المحافظة",
            "زيادة عدد المشتركين والأعضاء",
            "برامج تقسيط بالتعاون مع البنوك",
            "إنشاء مصايف للأعضاء خارج المحافظة"
        ],
        "8"
    )
    
    # الشريحة 10: الاستدامة المالية
    add_content_slide(
        prs,
        "تحقيق الاكتفاء الذاتي المالي وتنويع مصادر الدخل",
        [
            "زيادة قيمة حقوق البث التلفزيوني",
            "عقود الرعاية والشراكات التجارية",
            "إيرادات المنشآت والخدمات",
            "الأكاديميات الرياضية داخل وخارج مصر",
            "المعسكرات الداخلية والخارجية",
            "الفعاليات والبطولات الودية"
        ],
        "9"
    )
    
    # الشريحة 11: الفكر التسويقي
    add_content_slide(
        prs,
        "الفكر التسويقي المتبع لزيادة قيم الاستثمار",
        [
            "إنشاء المركز الإعلامي وتطوير الهوية الرقمية",
            "إنشاء راديو الدراويش واستضافة النجوم",
            "إنشاء متحف النادي للصور التذكارية",
            "شراكات استثمارية وتوأمة مع أندية خليجية",
            "معسكرات للفرق الأجنبية داخل النادي",
            "حفل مئوية النادي ومباريات دعائية"
        ],
        "10"
    )
    
    # الشريحة 12: مراحل التنفيذ
    add_content_slide(
        prs,
        "خطة عمل واضحة ومراحل تنفيذ محددة",
        [
            "المرحلة الأولى: الإنقاذ والهيكلة",
            "المرحلة الثانية: البناء والتطوير",
            "المرحلة الثالثة: التميز والاستدامة",
            "جداول زمنية واضحة لكل مرحلة",
            "مؤشرات أداء قابلة للقياس"
        ],
        "11"
    )
    
    # الشريحة 13: العوائد المتوقعة
    add_content_slide(
        prs,
        "استثمار في شغف جماهيري وعائد اجتماعي ورياضي مضمون",
        [
            "عوائد رياضية: العودة للمنافسة على البطولات",
            "عوائد اجتماعية: خدمة المجتمع وزيادة الانتماء",
            "عوائد مالية: تجاوز المليار جنيه خلال أول عامين",
            "عوائد استثمارية طويلة المدى",
            "تحسين صورة النادي محلياً وإقليمياً"
        ],
        "12"
    )
    
    # الشريحة الختامية
    add_title_slide(
        prs,
        "شكراً لكم",
        "النادي الإسماعيلي... استثمار في المستقبل"
    )
    
    # حفظ العرض التقديمي
    prs.save('/vercel/sandbox/Ismaily_Presentation.pptx')
    print("✅ تم إنشاء العرض التقديمي بنجاح!")
    print("📁 اسم الملف: Ismaily_Presentation.pptx")

if __name__ == "__main__":
    create_ismaily_presentation()

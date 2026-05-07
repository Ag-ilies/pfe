#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
إنشاء نسخة Word من المذكرة اللاتكس
Creating a Word version of the LaTeX thesis
"""

from docx import Document
from docx.shared import Cm, Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import arabic_reshaper
from bidi.algorithm import get_display

def reshape_arabic(text):
    """Process Arabic text for proper display in Word"""
    if not text:
        return ""
    reshaped = arabic_reshaper.reshape(text)
    return get_display(reshaped)

def set_rtl_paragraph(paragraph):
    """Set paragraph to RTL direction"""
    pPr = paragraph._element.get_or_add_pPr()
    bidi = OxmlElement('w:bidi')
    bidi.set(qn('w:val'), '1')
    pPr.append(bidi)
    
    # Set alignment to right
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT

def set_rtl_run(run):
    """Set run to RTL direction"""
    rPr = run._element.get_or_add_rPr()
    bidi = OxmlElement('w:bidi')
    bidi.set(qn('w:val'), '1')
    rPr.append(bidi)

def add_arabic_heading(doc, text, level=1):
    """Add an Arabic heading with proper formatting"""
    heading = doc.add_heading('', level=level)
    run = heading.add_run(reshape_arabic(text))
    run.font.name = 'Traditional Arabic'
    run.font.size = Pt(24 if level == 1 else 20 if level == 2 else 16)
    run.font.bold = True
    set_rtl_paragraph(heading)
    set_rtl_run(run)
    return heading

def add_arabic_paragraph(doc, text, bold=False, italic=False, font_size=14):
    """Add an Arabic paragraph with proper formatting"""
    para = doc.add_paragraph()
    run = para.add_run(reshape_arabic(text))
    run.font.name = 'Traditional Arabic'
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    set_rtl_paragraph(para)
    set_rtl_run(run)
    para.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    return para

def add_arabic_table(doc, data, headers=None, caption=""):
    """Add an Arabic table with proper formatting"""
    if headers:
        table = doc.add_table(rows=1, cols=len(headers))
        table.style = 'Table Grid'
        
        # Add header row
        hdr_cells = table.rows[0].cells
        for i, header in enumerate(headers):
            run = hdr_cells[i].paragraphs[0].add_run(reshape_arabic(header))
            run.font.name = 'Traditional Arabic'
            run.font.size = Pt(12)
            run.font.bold = True
            hdr_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_rtl_paragraph(hdr_cells[i].paragraphs[0])
        
        # Add data rows
        for row_data in data:
            row_cells = table.add_row().cells
            for i, cell_data in enumerate(row_data):
                run = row_cells[i].paragraphs[0].add_run(reshape_arabic(str(cell_data)))
                run.font.name = 'Traditional Arabic'
                run.font.size = Pt(11)
                row_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                set_rtl_paragraph(row_cells[i].paragraphs[0])
        
        if caption:
            doc.add_paragraph(reshape_arabic(caption), style='Caption')
        
        return table
    return None

def main():
    # Create document
    doc = Document()
    
    # Set page margins (A4, similar to LaTeX geometry)
    section = doc.sections[0]
    section.page_height = Cm(29.7)
    section.page_width = Cm(21)
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin = Cm(2)
    section.right_margin = Cm(3)
    
    # =====================
    # Title Page
    # =====================
    
    # Ministry header
    title_para = doc.add_paragraph()
    title_run = title_para.add_run(reshape_arabic("الجمهورية الجزائرية الديمقراطية الشعبية"))
    title_run.font.name = 'Traditional Arabic'
    title_run.font.size = Pt(14)
    title_run.font.bold = True
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_rtl_paragraph(title_para)
    
    ministry_para = doc.add_paragraph()
    ministry_run = ministry_para.add_run(reshape_arabic("وزارة التعليم العالي والبحث العلمي"))
    ministry_run.font.name = 'Traditional Arabic'
    ministry_run.font.size = Pt(14)
    ministry_run.font.bold = True
    ministry_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_rtl_paragraph(ministry_para)
    
    doc.add_paragraph()  # Spacer
    
    # University name
    uni_para = doc.add_paragraph()
    uni_run = uni_para.add_run(reshape_arabic("جامعة الشهيد حمه لخضر ـ الوادي"))
    uni_run.font.name = 'Traditional Arabic'
    uni_run.font.size = Pt(16)
    uni_run.font.bold = True
    uni_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_rtl_paragraph(uni_para)
    
    faculty_para = doc.add_paragraph()
    faculty_run = faculty_para.add_run(reshape_arabic("كلية الآداب واللغات\nقسم اللغة العربية وآدابها"))
    faculty_run.font.name = 'Traditional Arabic'
    faculty_run.font.size = Pt(13)
    faculty_run.font.bold = True
    faculty_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_rtl_paragraph(faculty_para)
    
    doc.add_paragraph()  # Spacer
    
    # Thesis type
    thesis_para = doc.add_paragraph()
    thesis_run = thesis_para.add_run(reshape_arabic("مذكرة مقدمة لنيل شهادة الماستر"))
    thesis_run.font.name = 'Traditional Arabic'
    thesis_run.font.size = Pt(14)
    thesis_run.font.bold = True
    thesis_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_rtl_paragraph(thesis_para)
    
    spec_para = doc.add_paragraph()
    spec_run = spec_para.add_run(reshape_arabic("الشعبة: علوم اللسان | التخصص: لسانيات عامة"))
    spec_run.font.name = 'Traditional Arabic'
    spec_run.font.size = Pt(12)
    spec_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_rtl_paragraph(spec_para)
    
    doc.add_paragraph()  # Spacer
    
    # Title
    title_big = doc.add_paragraph()
    title_big_run = title_big.add_run(reshape_arabic("اللسانيات الجنائية"))
    title_big_run.font.name = 'Traditional Arabic'
    title_big_run.font.size = Pt(28)
    title_big_run.font.bold = True
    title_big.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_rtl_paragraph(title_big)
    
    subtitle_para = doc.add_paragraph()
    subtitle_run = subtitle_para.add_run(reshape_arabic("مفهومها، نشأتها، مجالاتها وتطبيقاتها"))
    subtitle_run.font.name = 'Traditional Arabic'
    subtitle_run.font.size = Pt(14)
    subtitle_run.font.italic = True
    subtitle_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_rtl_paragraph(subtitle_para)
    
    doc.add_paragraph()  # Spacer
    
    # Students and supervisor
    students_para = doc.add_paragraph()
    students_run = students_para.add_run(reshape_arabic("إعداد الطالبتين:\n..........\n.........."))
    students_run.font.name = 'Traditional Arabic'
    students_run.font.size = Pt(12)
    students_run.font.bold = True
    students_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_rtl_paragraph(students_para)
    
    supervisor_para = doc.add_paragraph()
    supervisor_run = supervisor_para.add_run(reshape_arabic("إشراف:\n.......... .......... .........."))
    supervisor_run.font.name = 'Traditional Arabic'
    supervisor_run.font.size = Pt(12)
    supervisor_run.font.bold = True
    supervisor_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_rtl_paragraph(supervisor_para)
    
    doc.add_paragraph()  # Spacer
    
    # Academic year
    year_para = doc.add_paragraph()
    year_run = year_para.add_run(reshape_arabic("السنة الجامعية: 2025/2026"))
    year_run.font.name = 'Traditional Arabic'
    year_run.font.size = Pt(14)
    year_run.font.bold = True
    year_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_rtl_paragraph(year_para)
    
    # Page break
    doc.add_page_break()
    
    # =====================
    # Dedication
    # =====================
    
    add_arabic_heading(doc, "إهداء", level=1)
    doc.add_paragraph()
    
    dedication_text = """أهدي هذا العمل المتواضع إلى...

والديّ الكريمين، اللذين لم يبخلا عليّ بالدعم والتشجيع،
إلى عائلتي الكبيرة،
إلى أصدقائي وزملائي،
وإلى كل من ساعدني من قريب أو من بعيد."""
    
    add_arabic_paragraph(doc, dedication_text, italic=True, font_size=14)
    doc.add_page_break()
    
    # =====================
    # Acknowledgments
    # =====================
    
    add_arabic_heading(doc, "شكر وتقدير", level=1)
    doc.add_paragraph()
    
    thanks_text = """الحمد لله ربّ العالمين الذي وفقني وأعانني على إتمام هذا العمل.

أتقدم بجزيل الشكر والامتنان إلى أستاذي المشرف [--- الرتبة --- الاسم الكامل ---]، الذي لم يبخل عليّ بتوجيهاته ونصائحه القيّمة طوال فترة إعداد هذه المذكرة.

كما أشكر أعضاء لجنة المناقشة على قبولهم تقييم هذا العمل.

شكري موصول أيضًا إلى كل أساتذة قسم [---] الذين أفادوني بعلمهم خلال مسيرتي الجامعية.

وأخيرًا، أشكر عائلتي وأصدقائي على دعمهم المعنوي المتواصل."""
    
    add_arabic_paragraph(doc, thanks_text, font_size=14)
    doc.add_page_break()
    
    # =====================
    # Abstract (Arabic)
    # =====================
    
    add_arabic_heading(doc, "ملخص", level=1)
    doc.add_paragraph()
    
    abstract_ar = """تتناول هذه المذكرة المقدَّمة لنيل شهادة الماستر في اللسانيات العامة علمَ اللسانيات الجنائية من منظور نظري-تطبيقي متكامل. وقد تمحورت الإشكالية الجوهرية حول سؤالين متكاملين: ما حقيقة هذا العلم الحديث وما أدواته المنهجية؟ وكيف يمكن تجذيره في السياق العربي الجزائري انطلاقاً من تراثنا الفقهي واللغوي؟

توزّع البحث على ثلاثة فصول. أمّا الفصل الأول فضبط المفاهيم الأساسية وعلاقات هذا العلم بالتخصصات المجاورة كعلم الأصوات الجنائي والقانون واللسانيات الاجتماعية، مع إبراز أهمية الدليل اللغوي في المنظومة القضائية. وبيّن الفصل الثاني مسار نشوء هذا العلم من قضية إيفانز (1968م) إلى قضية برمنغهام الستة وصولاً إلى يوناباومبر، مستكشفاً جذوره في التراث الفقهي الإسلامي ورصداً للواقع العربي الجزائري. وكُرِّس الفصل الثالث للتطبيقات الميدانية الأربع الكبرى: تحليل الخطاب القضائي، تحديد هوية الكاتب، تحليل الاعترافات، وكشف الجرائم الرقمية، مع دراسات حالة موثّقة ووقفة نقدية عند حدود هذا العلم.

خلص البحث إلى أن اللسانيات الجنائية علم تطبيقي رصين قادر على التأثير في مسار العدالة، وأن الفقه الإسلامي يحمل إرهاصات سبقت الغرب بقرون، غير أن العالم العربي يعاني من تأخر بنيوي في هذا المجال يستوجب استثماراً أكاديمياً وتشريعياً جادّاً."""
    
    add_arabic_paragraph(doc, abstract_ar, font_size=14)
    doc.add_paragraph()
    
    keywords_para = doc.add_paragraph()
    keywords_run = keywords_para.add_run(reshape_arabic("الكلمات المفتاحية: اللسانيات الجنائية • الدليل اللغوي • تحديد هوية الكاتب • تحليل الخطاب القضائي • الاعتراف المنتزَع • الجرائم الرقمية • السياق العربي الجزائري"))
    keywords_run.font.name = 'Traditional Arabic'
    keywords_run.font.size = Pt(12)
    keywords_run.font.bold = True
    set_rtl_paragraph(keywords_para)
    set_rtl_run(keywords_run)
    
    doc.add_page_break()
    
    # =====================
    # Table of Contents
    # =====================
    
    add_arabic_heading(doc, "فهرس المحتويات", level=1)
    doc.add_paragraph()
    
    toc_items = [
        "مقدمة",
        "الفصل الأول: الإطار المفاهيمي والنظري لعلم اللسانيات الجنائية",
        "  المبحث الأول: مفهوم اللسانيات الجنائية",
        "  المبحث الثاني: المصطلحات المرتبطة باللسانيات الجنائية",
        "الفصل الثاني: نشأة اللسانيات الجنائية وتطورها",
        "  المبحث الأول: البوادر التاريخية والنشأة",
        "  المبحث الثاني: أبرز الرواد والمؤسسين",
        "  المبحث الثالث: المراحل الكبرى في تطور العلم",
        "  المبحث الرابع: مجالات وتطبيقات اللسانيات الجنائية",
        "  المبحث الخامس: النظم القضائية وعلاقتها بالتحليل اللساني",
        "الفصل الثالث: مجالات اللسانيات الجنائية وتطبيقاتها الميدانية",
        "  المبحث الأول: تحليل الخطاب الجنائي",
        "  المبحث الثاني: تحديد هوية المتكلم أو الكاتب",
        "  المبحث الثالث: تحليل الاعترافات",
        "  المبحث الرابع: تحليل التهديدات والرسائل المجهولة",
        "  المبحث الخامس: دراسات حالة ميدانية بارزة",
        "  المبحث السادس: التطبيقات الجنائية اللسانية في السياق الجزائري والمغاربي",
        "خاتمة",
        "قائمة المصادر والمراجع"
    ]
    
    for item in toc_items:
        p = doc.add_paragraph()
        run = p.add_run(reshape_arabic(item))
        run.font.name = 'Traditional Arabic'
        run.font.size = Pt(12)
        set_rtl_paragraph(p)
        set_rtl_run(run)
    
    doc.add_page_break()
    
    # =====================
    # Introduction
    # =====================
    
    add_arabic_heading(doc, "مقدمة", level=1)
    doc.add_paragraph()
    
    intro_text = """حين يُذكر التحقيق الجنائي في أذهاننا، تتبادر عادةً صور مختبرات البصمات والمشارح والكاميرات الأمنية. نادراً ما يخطر أن الكلمة المكتوبة أو المنطوقة يمكن أن تكون دليلاً جنائياً بالمعنى الحرفي للكلمة. ومع ذلك فهذا بالضبط ما يفعله علم اللسانيات الجنائية؛ كلمات مكتوبة في رسالة مجهولة كشفت ستار قاتل متسلسل، وجملة واحدة منقوصة في اعتراف سجّل بريئاً ستة عشر عاماً في السجن، وتحليل لهجة فقرة صوتية حدّد جنسية طالب لجوء وبتّ في مصير حياته — هذه الوقائع ليست من نسج الخيال، بل وقعت بالفعل وسنعرج عليها بالتفصيل في صفحات هذه المذكرة.

وقد دفعنا نحو اختيار هذا الموضوع أن المكتبة العربية شبه خالية منه؛ فبحثنا الأولي لم يُسفر عن أكثر من مرجعين أو ثلاثة تتناوله مباشرة، مقابل مئات الكتب والمجلات الغربية. ثم إن الجزائر والعالم العربي عموماً يعانيان من تصاعد ملحوظ في الجرائم الرقمية التي تُمثّل اللغة فيها الأداة الأولى للإيذاء، مما يجعل الحاجة إلى أدوات لغوية جنائية ضرورة ميدانية لا ترفاً أكاديمياً. وقد دفعنا أيضاً اعتقادنا بأن التراث الفقهي الإسلامي يزخر بنظريات دقيقة في التمييز بين صيغ الإقرار والشهادة والتهديد، وهو في جوهره تحليل لغوي قضائي سبق الاصطلاح الحديث بقرون."""
    
    add_arabic_paragraph(doc, intro_text, font_size=14)
    doc.add_paragraph()
    
    # Problem statement
    problem_title = doc.add_paragraph()
    problem_run = problem_title.add_run(reshape_arabic("إشكالية البحث:"))
    problem_run.font.name = 'Traditional Arabic'
    problem_run.font.size = Pt(14)
    problem_run.font.bold = True
    set_rtl_paragraph(problem_title)
    set_rtl_run(problem_run)
    
    problem_text = """تنطلق دراستنا من إشكالية محورية واحدة:

ما منزلة اللسانيات الجنائية علماً مستقلاً بين النظرية والتطبيق، وما إمكانيات توظيفه في السياق العربي والجزائري؟

وعن هذه الإشكالية تتفرع مسألتان أكثر تحديداً: أولاهما — ما الأسس المفاهيمية والتاريخية التي قام عليها هذا العلم، وكيف يتمايز عن العلوم المجاورة؟ وثانيتهما — ما المجالات الميدانية التطبيقية لهذا العلم، وما حدوده وتحدياته في السياق العربي الجزائري تحديداً؟"""
    
    add_arabic_paragraph(doc, problem_text, font_size=14)
    doc.add_paragraph()
    
    # Objectives
    obj_title = doc.add_paragraph()
    obj_run = obj_title.add_run(reshape_arabic("أهداف البحث:"))
    obj_run.font.name = 'Traditional Arabic'
    obj_run.font.size = Pt(14)
    obj_run.font.bold = True
    set_rtl_paragraph(obj_title)
    set_rtl_run(obj_run)
    
    obj_text = """يسعى هذا البحث إلى تحقيق جملة من الغايات يمكن إيجازها على النحو الآتي: نروم أولاً التعريف الدقيق بعلم اللسانيات الجنائية وضبط مصطلحاته العربية، ثم تتبع التطور التاريخي والكشف عن الأسس المنهجية التي يقوم عليها وفق ما وثّقه الباحثون من أمثال العصيمي والعبادي والحافي. ونهدف كذلك إلى عرض التطبيقات الميدانية ودراسات الحالة الكبرى التي أثبتت فعالية هذا العلم في خدمة العدالة، والتعريف بالتراث الفقهي الإسلامي بوصفه أرضية مشروعة لتأصيل هذا العلم في سياقنا الثقافي، وصولاً إلى إبراز التحديات التي يواجهها في عالمنا العربي واقتراح مسارات عملية لتطويره."""
    
    add_arabic_paragraph(doc, obj_text, font_size=14)
    doc.add_paragraph()
    
    # Methodology
    method_title = doc.add_paragraph()
    method_run = method_title.add_run(reshape_arabic("المنهج المتبع:"))
    method_run.font.name = 'Traditional Arabic'
    method_run.font.size = Pt(14)
    method_run.font.bold = True
    set_rtl_paragraph(method_title)
    set_rtl_run(method_run)
    
    method_text = """اعتمدنا المنهج الوصفي التحليلي أساساً، وهو الملائم لطبيعة هذا البحث التأسيسي. واستعنّا بالمنهج المقارن حين تعلّق الأمر بمقارنة الأنظمة القضائية والتعريفات، وبالمنهج التداولي في تحليل السياقات التواصلية القضائية. وقد رجعنا إلى مصادر متنوعة في مقدمتها الكتب العربية المتخصصة كمؤلَّف العصيمي وكتاب العبادي ومقالات الحافي وطبعة والعناتي."""
    
    add_arabic_paragraph(doc, method_text, font_size=14)
    doc.add_paragraph()
    
    # Difficulties
    diff_title = doc.add_paragraph()
    diff_run = diff_title.add_run(reshape_arabic("الصعوبات التي واجهتنا:"))
    diff_run.font.name = 'Traditional Arabic'
    diff_run.font.size = Pt(14)
    diff_run.font.bold = True
    set_rtl_paragraph(diff_title)
    set_rtl_run(diff_run)
    
    diff_text = """لم تخلُ رحلة البحث من عقبات وتحديات؛ أبرزها شُح المراجع العربية المتخصصة في هذا الحقل مقارنةً بنظيراتها الأجنبية، إذ يظل هذا العلم في طور النشأة على المستوى الأكاديمي العربي. وقد واجهنا أيضاً صعوبة في إيجاد نماذج تطبيقية جزائرية أو مغاربية موثقة، فاضطررنا إلى الاعتماد على الأمثلة الغربية لبيان المبادئ مع استحضار ما يقابلها في تراثنا. كما أن تعدد المصطلحات العربية الدالة على الحقل ذاته (جنائية، قضائية، قانونية) أوجد التباساً اصطلاحياً استوجب وقفة نقدية مستقلة."""
    
    add_arabic_paragraph(doc, diff_text, font_size=14)
    doc.add_paragraph()
    
    # Structure
    struct_title = doc.add_paragraph()
    struct_run = struct_title.add_run(reshape_arabic("خطة البحث:"))
    struct_run.font.name = 'Traditional Arabic'
    struct_run.font.size = Pt(14)
    struct_run.font.bold = True
    set_rtl_paragraph(struct_title)
    set_rtl_run(struct_run)
    
    struct_text = """جاءت المذكرة في ثلاثة فصول: يُعالج الفصل الأول الإطار المفاهيمي والنظري من خلال ضبط التعريفات وتحديد العلاقات البينية وإبراز أهمية الدليل اللغوي. ويستعرض الفصل الثاني التطور التاريخي من البدايات الغربية إلى ما قدّمه التراث الفقهي الإسلامي وصولاً إلى واقع العالم العربي المعاصر. ويُكرَّس الفصل الثالث للمجالات الميدانية التطبيقية الكبرى وتحدياتها ومستقبل هذا العلم في سياقنا."""
    
    add_arabic_paragraph(doc, struct_text, font_size=14)
    doc.add_paragraph()
    
    # Recommendations
    rec_title = doc.add_paragraph()
    rec_run = rec_title.add_run(reshape_arabic("التوصيات:"))
    rec_run.font.name = 'Traditional Arabic'
    rec_run.font.size = Pt(14)
    rec_run.font.bold = True
    set_rtl_paragraph(rec_title)
    set_rtl_run(rec_run)
    
    rec_text = """يخلص هذا البحث إلى جملة من التوصيات التي نأمل أن تُسهم في تطوير هذا الحقل في بيئتنا الجزائرية، يمكن إجمالها في ثلاثة مستويات: على المستوى الأكاديمي، ندعو إلى إدراج مقياس في اللسانيات الجنائية ضمن مسار الماستر في أقسام اللغة العربية. وعلى مستوى المنظومة القضائية والأمنية، نُقترح الانفتاح على فكرة الاستعانة بخبراء لغويين في القضايا التي تكون فيها النصوص والتسجيلات دليلاً رئيسياً. وعلى مستوى البحث العلمي، تبرز الحاجة الماسة إلى بناء متون رقمية عربية جزائرية وإلى عقد ندوات لتوحيد المصطلح بين المؤسسات الأكاديمية العربية."""
    
    add_arabic_paragraph(doc, rec_text, font_size=14)
    doc.add_page_break()
    
    # =====================
    # Chapter 1
    # =====================
    
    add_arabic_heading(doc, "الفصل الأول: الإطار المفاهيمي والنظري لعلم اللسانيات الجنائية", level=1)
    doc.add_paragraph()
    
    ch1_intro = """تمهيد

قبل أي شيء، نريد أن نضبط توقعات هذا الفصل. ليس الهدف منه حفظ مصطلحات، بل بناء أرضية مفاهيمية تجعل متابعة الفصلين القادمين أيسر وأكثر عمقاً. كما أن إشكالية المصطلح — هل نقول لسانيات جنائية أم لسانيات قضائية أم لسانيات جنائية قانونية؟ — ليست ترفاً فكرياً، بل هي مسألة تمس صميم التواصل العلمي بين الباحثين، وسنعالجها بتفصيل.

ما نحاول فعله هنا هو استعراض ماهية هذا العلم، وتتبع كيف وضع الباحثون حدوده ودرسوا علاقته بالتخصصات المجاورة، ثمّ فهم لماذا يكتسب الدليل اللغوي أهمية متزايدة في منظومة العدالة الحديثة."""
    
    add_arabic_paragraph(doc, ch1_intro, font_size=14)
    doc.add_page_break()
    
    # Section 1
    add_arabic_heading(doc, "المبحث الأول: مفهوم اللسانيات الجنائية", level=2)
    doc.add_paragraph()
    
    sec1_1 = """أولاً: تعريف اللسانيات

التعريف اللغوي: يرجع أصل كلمة «اللسانيات» إلى الجذر اللغوي (ل س ن) الذي يدل على اللسان، وهو جارحة الكلام ووسيلة التعبير. وقد يُستعمل اللسان مجازاً للدلالة على الكلام أو اللغة التي يتحدث بها الإنسان أو الجماعة، ومن ذلك قولهم: «لكل قوم لسان» أي لغة. وقد وصفها ابن جني بأنها «أصوات يعبر بها كل قوم عن أغراضهم»، وهذا التعريف يضع الأصوات في قلب اللغة ويربطها بالتواصل الاجتماعي الهادف، وهو ما يُعدّ اليوم من أسس التعريف اللساني الحديث.

التعريف الاصطلاحي: قبل أن نغوص في دهاليز الجريمة والتحقيق، لا بد أن نضع أقدامنا على أرض صلبة؛ فاللسانيات ليست مجرد «نحو» أو «صرف» كما قد يتبادر للذهن، بل هي ذلك العلم الذي يفكك شفرة اللغة البشرية. وقد عرّفها حليلي بأنها «العلم الذي يدرس اللغة دراسة علمية قائمة على الوصف الدقيق للظواهر اللغوية ومعاينة الوقائع اللغوية كما هي في الاستعمال، بعيداً عن النزعة التعليمية أو إصدار الأحكام المعيارية».

بدأت القصة بشكلها الحديث مع فردينان دي سوسير، الذي أحدث نقلة نوعية في الدراسات اللغوية حين فرّق بين «اللغة» كمنظومة قواعدية مجردة، و«الكلام» كنشاط إنساني ملموس يمارسه الفرد في حياته اليومية. سوسير لم يكتفِ بذلك، بل أحدث ثورة في طريقة تفكيرنا؛ فبدلاً من الانشغال بتتبع تاريخ الكلمات وتطورها عبر العصور، دعا إلى نظرة تزامنية، أي دراسة اللغة كما هي في لحظتها الراهنة. ثم جاء نعوم تشومسكي في الخمسينيات ليضيف بُعداً معرفياً حين ميّز بين «الكفاءة»، وهي المعرفة الضمنية بالقواعد، وبين «الأداء»، وهو ما يخرج فعلياً من أفواهنا تحت ضغط التعب أو الخوف.

وهنا تحديداً، تتقاطع اللسانيات مع عالم التحقيق؛ فالاستجواب ليس مجرد أسئلة وأجوبة، بل هو سياق ضاغط قد يخرج فيه المتحدث عن «كفاءته» المعتادة ليقع في «أداء» يكشف ما يحاول إخفاءه. وهو ما يمنح الخبير الجنائي أدلة لا تقدّر بثمن."""
    
    add_arabic_paragraph(doc, sec1_1, font_size=14)
    doc.add_paragraph()
    
    # Definition of Forensic Linguistics
    sec1_2 = """ثانياً: تعريف اللسانيات الجنائية

التعريف اللغوي: نبدأ بتفكيك المصطلح نفسه، لأن ذلك يكشف كثيراً عن ماهية هذا العلم. كلمة «لسانيات» مشتقة من «اللسان»، وهي الترجمة العربية المعتمدة للمصطلح الأوروبي Linguistics، الذي يعود بدوره إلى الجذر اللاتيني lingua أي اللسان. أما كلمة «الجنائية» فهي نسبة إلى «الجناية»، والجناية في اللغة العربية مأخوذة من الفعل «جنى يجني» الذي يعني أصلاً قطف الثمار ثم توسّع مجازياً ليدل على اقتراف الذنب.

في اللغة الإنجليزية، يُستعمل مصطلح Forensic Linguistics. وكلمة Forensic تعود في أصلها التاريخي إلى المنتديات الرومانية العامة (Forum)، حيث كانت المناظرات والمحاكمات تُجرى علانية أمام الجمهور.

التعريف الاصطلاحي: إذا انتقلنا من اللغة إلى الاصطلاح، نجد أن هذا العلم تبلور من خلال ممارسات تطبيقية رائدة. ولعل من أبرز البدايات الموثقة ما قام به جان سفارتفيك عام 1968 في دراسته الشهيرة لقضية تيموثي إيفانز، حيث أثبت بالدليل اللساني أن الاعترافات المنسوبة للمتهم لم تكن من لغته الأصلية، بل أُدخلت عليها تعديلات.

وقد عرّفه جون أولسون بأنه «تطبيق المعرفة اللسانية على البيئة القانونية»، وهو تعريف يتسم بالشمولية ليتسع لكل التقاطعات بين اللغة والقانون. بينما ركّز باحثون آخرون مثل كولتهارد وجونسون على الجانب الإجرائي، فاعتبروه «دراسة اللغة بوصفها دليلاً» يُعتدّ به أمام القضاء.

ومن هذا المنطلق، نقترح تعريفاً إجرائياً نعتمده في مذكرتنا: اللسانيات الجنائية فرع من اللسانيات التطبيقية يُعنى بتقاطع اللغة مع المنظومة القانونية والقضائية، فيشمل تحليل الأدلة اللغوية لكشف الجرائم وتحديد هوية أصحاب النصوص، وفحص النصوص التشريعية لبيان مقاصدها، وتقييم لغة المحاكم لضمان تواصل عادل بين أطراف العملية القضائية."""
    
    add_arabic_paragraph(doc, sec1_2, font_size=14)
    doc.add_paragraph()
    
    # Levels of analysis
    levels_text = """المستويات اللسانية في التحليل الجنائي:

يصبح جلياً أن هذا العلم يقوم على ما يُعرف بـ«النمط اللغوي الفردي» (Idiolect)، وهي القاعدة الذهبية التي تفيد بأن أسلوب كل شخص في ترتيب مفرداته وبناء جمله يشكل نمطاً فريداً يقارب بصمة الإصبع في تفردها. يعمل الخبير على مستويات لغوية متعددة لاستخلاص هذه البصمة:

1. المستوى الصوتي: يُحلل طبقات الصوت ونطق الأصوات وما تحمله من آثار لهجية جغرافية.

2. المستوى الصرفي والاشتقاقي: تتجلى بصمة الكاتب في طريقة بناء كلماته وميله إلى صيغ اشتقاقية دون غيرها.

3. المستوى النحوي والتركيبي: من أغنى المستويات إخبارياً، إذ يكشف طول الجمل المعتادة لدى الشخص ومدى تعقيدها أو إيجازها.

4. المستوى المعجمي: يتعلق بالرصيد اللفظي والمفردات المنتقاة.

5. المستوى الدلالي: يفحص المعاني الصريحة والعلاقات الدلالية بين العناصر.

6. المستوى التداولي: يُعنى بالمقاصد المبطنة والأفعال الكلامية غير المباشرة.

7. المستوى الخطابي: يُمثل البنية الكلية للنص ومدى انسجامه وترابطه."""
    
    add_arabic_paragraph(doc, levels_text, font_size=14)
    doc.add_page_break()
    
    # Related terms
    add_arabic_heading(doc, "المبحث الثاني: المصطلحات المرتبطة باللسانيات الجنائية", level=2)
    doc.add_paragraph()
    
    terms_text = """تحيط باللسانيات الجنائية منظومة من المصطلحات الفرعية والمجاورة التي يُثير الخلطُ بينها وبين المفهوم الأصل إشكاليةً اصطلاحية حقيقية في الأوساط الأكاديمية العربية:

1. علم الأسلوب الجنائي (Forensic Stylistics): وهو الفرع المتخصص في دراسة الأنماط الكتابية المكتوبة لتحديد ما إذا كان نصان مجهولا المصدر يعودان لكاتب واحد.

2. الصوتيات الجنائية (Forensic Phonetics): يُعنى حصراً بالجانب المنطوق للغة. يعتمد على أجهزة التحليل الطيفي لقياس التردد الأساسي، وفترات الصمت، وسرعة الكلام لمطابقة صوت المتهم بتسجيل الجريمة.

3. لسانيات المتون الجنائية (Forensic Corpus Linguistics): منهجية تعتمد على قواعد بيانات نصية ضخمة لمعرفة تواتر استعمال كلمة أو عبارة معينة ديموغرافياً.

4. تحليل الخطاب القانوني (Legal Discourse Analysis): يهتم بطبيعة التواصل المؤسساتي في قاعات المحاكم؛ كالتفاعل بين القاضي والمتهم، والطرق الاستجوابية التي يستخدمها المحامون.

5. علم اللهجات الجنائي (Forensic Dialectology): يدرس اللهجات بوصفها أدلة على الأصل الجغرافي أو الاجتماعي للمتكلم، ويُستخدم في قضايا تحديد جنسية اللاجئين."""
    
    add_arabic_paragraph(doc, terms_text, font_size=14)
    doc.add_page_break()
    
    # =====================
    # Chapter 2
    # =====================
    
    add_arabic_heading(doc, "الفصل الثاني: نشأة اللسانيات الجنائية وتطورها", level=1)
    doc.add_paragraph()
    
    ch2_intro = """مقدمة

إن تتبع مسار أي علم من العلوم الإنسانية يتطلب منا الغوص في جذوره التاريخية لفهم كيفية تشكله وتطوره. واللسانيات الجنائية، بوصفها حقلاً معرفياً يتقاطع فيه اللساني مع القانوني، لم تكن استثناءً من هذه القاعدة. فبالرغم من حداثة تأطيرها الأكاديمي، إلا أن إرهاصاتها الأولى تضرب بجذورها في أعماق التاريخ."""
    
    add_arabic_paragraph(doc, ch2_intro, font_size=14)
    doc.add_paragraph()
    
    # Historical origins
    history_text = """البوادر التاريخية والنشأة

حين نبحث عن بدايات هذا العلم، نجد أنفسنا أمام مفارقة تدعو للتأمل: فبالرغم من أن العلاقة بين اللغة والقانون قديمة قِدم الحضارات البشرية، إلا أن تبلور هذه العلاقة في علم منهجي وله قواعده لم يحدث إلا مؤخراً.

أما في العصر الحديث، فالمحطة الأكاديمية والمفصلية التي يتفق عليها أغلب اللغويين ترجع إلى سنة 1968م. فقد اشتهر استخدام علم اللسانيات الجنائية من قبل الغربيين في سنة 1968م عندما حلل جان سفارتفيك أقوال تيموثي جون إيفانز. وقد تعلقت تلك القضية الشهيرة بشخص قُتلت زوجته وطفلته، ليبرز التناقض في أقوال وتصريحات قُدمت للشرطة. لقد اعتمد سفارتفيك على التحليل اللساني والنحوي الدقيق لإبراز تنافر الأسلوب المنسوب للمتهم، مما أكّد أن الإفادات لم تُصغ بتلقائية من قِبل المتهم نفسه.

ولم تتوقف عجلة التطور عند تلك القضية المحورية. فمع بداية الثمانينيات من القرن العشرين، شهدنا انطلاقة هامة في الولايات المتحدة بفضل أبحاث مكثفة. حيث وضعت دراسات روجر شُوْي وزملاءه من علماء اللغة الأمريكيين في مطلع الثمانينيات اللبنات الأساسية لعلم اللغة الجنائي."""
    
    add_arabic_paragraph(doc, history_text, font_size=14)
    doc.add_paragraph()
    
    # Pioneers
    pioneers_text = """أبرز الرواد والمؤسسين

1. جان سفارتفيك (Jan Svartvik): يُلقب بـ«أبو اللسانيات الجنائية». دراسته الشهيرة حوّلت التحليل النحوي المقارن إلى أداة جنائية قابلة للاستعمال في المحاكم.

2. روجر شوي (Roger W. Shuy): إذا كان سفارتفيك هو من أعطى العلم اسمه، فإن شوي هو من أعطاه تطبيقه العملي الواسع في الولايات المتحدة منذ الثمانينيات. تركزت أبحاثه على التحليل التداولي.

3. مالكولم كولتهارد (Malcolm Coulthard): أسهم كولتهارد في المأسسة الأكاديمية؛ فهو من أسس الجمعيات الدولية المتخصصة.

4. جون أولسون (John Olsson): أولسون صنف أول كتاب مرجعي «شامل» يغطي جوانب العلم، والذي تُرجم للعربية من قِبل الحقباني.

5. جون جيبونز (John Gibbons): ينتمي جيبونز إلى المدرسة الأسترالية ودرس لغة المحاكم والنظام القضائي من منظور اجتماعي."""
    
    add_arabic_paragraph(doc, pioneers_text, font_size=14)
    doc.add_paragraph()
    
    # Development stages
    stages_text = """المراحل الكبرى في تطور العلم

مرحلة التأسيس الأولي (1968-1993م): بدأت هذه المرحلة مع دراسات سفارتفيك ونشاط مبكر لعلماء في قضايا فردية. في هذه الحقبة، لم تكن المؤسسات المستقلة بارزة بل اعتمد الحاكم أو المحامي على الخبرة الفردية للغوي.

مرحلة التوسيع والمأسسة (1993-2010م): تطورت في هذه المرحلة البنيات الأكاديمية وصدرت الدوريات، وتأسست الجمعية الدولية لعلم اللغة الجنائي.

مرحلة النضج التقني والتخصص (2010-إلى اليوم): شهدت السنوات الأخيرة انفجاراً رقمياً حتم على اللغويين الجنائيين تغيير أدواتهم. فالنصوص الطويلة استُبدلت بالرسائل القصيرة والمنشورات السريعة، وأصبحت البصمة الصوتية تعتمد على خوارزميات الذكاء الاصطناعي."""
    
    add_arabic_paragraph(doc, stages_text, font_size=14)
    doc.add_page_break()
    
    # =====================
    # Chapter 3
    # =====================
    
    add_arabic_heading(doc, "الفصل الثالث: مجالات اللسانيات الجنائية وتطبيقاتها الميدانية", level=1)
    doc.add_paragraph()
    
    ch3_intro = """تمهيد

في هذا الفصل ننتقل من السؤال «ما هو هذا العلم؟» إلى سؤال أكثر إلحاحاً: «ماذا يفعل هذا العلم فعلاً؟». الفصلان السابقان دارا عن الخرائط والتواريخ والمناهج. أما هنا فنختبر الأدوات تحت ضغط الواقع."""
    
    add_arabic_paragraph(doc, ch3_intro, font_size=14)
    doc.add_paragraph()
    
    # Four main fields
    fields_text = """مجالات اللسانيات الجنائية

أجمع الباحثون المتخصصون على تحديد أربعة مجالات كبرى تمثل العمود الفقري للسانيات الجنائية:

أولاً: تحليل الخطاب الجنائي (Forensic Discourse Analysis)

يُقصد بتحليل الخطاب الجنائي دراسة البنية اللغوية للتفاعلات التي تجري داخل المنظومة القضائية: استجوابات الشرطة، مرافعات المحامين، أقوال الشهود، وصياغة الأحكام القضائية. والفكرة المحورية هنا أن لغة المحكمة ليست لغة محايدة؛ بل هي لغة سلطة وإقناع تُوظَّف بوعي أو بغير وعي للتأثير في مجريات العدالة.

ثانياً: تحديد هوية المتكلم أو الكاتب (Authorship Attribution)

يُعدّ تحديد هوية الكاتب أو المتكلم من أقدم مجالات اللسانيات الجنائية وأكثرها إثارة وتطوراً. وتقوم فكرته على فرضية «النمط اللغوي الفردي» التي تفيد بأن لكل شخص بصمة لغوية فريدة تتشكل من مجموعة عاداته في اختيار المفردات وترتيب الجمل واستعمال علامات الترقيم.

ثالثاً: تحليل الاعترافات (Confession Analysis)

يُمثل تحليل الاعترافات المجالَ الذي يكشف بجلاء الهوّة بين ما يُراد أن يُقال وما قيل فعلاً. الاعتراف في القانون هو «سيد الأدلة»، لكنه يصبح أخطر هذه الأدلة حين يكون مزيفاً أو منتزعاً بالإكراه.

رابعاً: تحليل التهديدات والرسائل المجهولة

يضطلع اللساني الجنائي بمهمة بالغة الدقة حين يحمل إليه المحقق رسالة تهديد مجهولة المصدر، أو مطالبة بفدية، أو رسالة احتيال."""
    
    add_arabic_paragraph(doc, fields_text, font_size=14)
    doc.add_paragraph()
    
    # Case studies
    cases_text = """دراسات حالة ميدانية بارزة

1. قضية يوناباومبر: البصمة الأسلوبية تُنهي حصاراً استمر سبعة عشر عاماً

بين عامَي 1978م و1995م، أرسل تيدور كازينسكي — الذي أطلقت عليه وسائل الإعلام اسم «يوناباومبر» — ستةً وثلاثين طرداً ناسفاً إلى علماء وأكاديميين أمريكيين. وعندما نشر كازينسكي بيانه الأيديولوجي في صحيفة واشنطن بوست سنة 1995م، وقرأه أخوه ديفيد، نبّه مكتب التحقيقات الفيدرالي إلى تشابه أسلوبه مع كتابات تيد.

2. قضية جاك الخارق: اللسانيات تُحقق ما أعجز الباحثين قرناً

حين نشر الباحث أندريا نيني دراسته سنة 2018م حول رسائل «جاك الخارق» الشهير الذي ارتكب جرائمه في لندن سنة 1888م، كان الهدف تطبيق أدوات التحليل الأسلوبي الحديثة على رسائل لا يزال الجدل دائراً حول أصالتها."""
    
    add_arabic_paragraph(doc, cases_text, font_size=14)
    doc.add_paragraph()
    
    # Algerian context
    algeria_text = """التطبيقات الجنائية اللسانية في السياق الجزائري والمغاربي

واقع الخبرة اللغوية القضائية في الجزائر: إن أول ما يصدم الباحث في اللسانيات الجنائية الجزائرية هو الغياب شبه التام للتوثيق. فلم نعثر في مسح أدبياتنا على دراسة واحدة موثقة تصف حالة فعلية لجأت فيها محكمة جزائرية إلى خبير لغوي لتحليل نص أو صوت في إطار تحقيق جنائي.

إشكالية التعدد اللغوي في التحقيقات الجزائرية: لعل أكثر ما يميز الحالة الجزائرية عن سائر السياقات العربية هو التعدد اللغوي الفريد الذي تعيشه البلاد. فالجزائري في حياته اليومية يتنقل بسهولة بين العربية الفصحى والدارجة الجزائرية والأمازيغية والفرنسية، ويمزج بينها في أحيان كثيرة في الخطاب الواحد.

نحو مختبر لساني جنائي جزائري:

1. التكوين الأكاديمي المتخصص: لا يمكن أن ينشأ خبراء لغويون جنائيون في غياب مسار تعليمي يمنحهم الكفايات اللازمة.

2. بناء متون لغوية جزائرية: أي تحليل لساني جنائي يستلزم مرجعاً مقارناً للغة «العادية» يُقاس عليه.

3. جسر بين اللغويين والقانونيين: أهل القانون لا يعرفون ماذا يمكن أن تقدم اللسانيات لهم، واللغويون لا يعرفون أين تكمن حاجات القضاء."""
    
    add_arabic_paragraph(doc, algeria_text, font_size=14)
    doc.add_page_break()
    
    # =====================
    # Conclusion
    # =====================
    
    add_arabic_heading(doc, "خاتمة", level=1)
    doc.add_paragraph()
    
    conclusion_text = """بعد هذه الرحلة الطويلة في عوالم اللسانيات الجنائية — من التعريفات والمفاهيم إلى القضايا الجنائية الكبرى وصولاً إلى التطبيقات الميدانية الدقيقة — نقف الآن لنرصد ما توصلنا إليه.

أهم ما توصلنا إليه:

1. الاستنتاج الأول: أن هذا العلم لم يُولد في المختبر الأكاديمي بل ولد في المحكمة؛ فقضية إيفانز عام 1968م لم تكن بحثاً عن نظرية جديدة، بل كانت محاولة إنقاذ بريء من حبل المشنقة.

2. الاستنتاج الثاني: أن اللغة أكثر تعقيداً مما تبدو عليه في نظر القضاء؛ كلمة واحدة نُطقت بضم بدلاً من فتح غيّرت حكماً في قضية أبي عبيد منذ أكثر من ألف عام.

3. الاستنتاج الثالث: أن تراثنا الفقهي الإسلامي لم يكن غافلاً عن هذا البُعد اللغوي للقضاء؛ من الدقة الإعرابية لدى أبي عبيد، إلى اشتراط صراحة اللفظ في الاعترافات.

4. الاستنتاج الرابع: أن العالم العربي متأخر كثيراً في هذا المجال، وأن أسباب هذا التأخر بنيوية في جوهرها.

5. الاستنتاج الخامس: أن هذا العلم رغم كل إنجازاته يحتفظ بحدود حقيقية من بينها: خطر التحيز التأكيدي، وغياب معايير موحدة، وإشكالية الصندوق الأسود في الذكاء الاصطناعي.

توصياتنا:

على مستوى الجامعة: ندعو أقسام اللغة العربية واللسانيات إلى إدراج مقياس تأسيسي في اللسانيات الجنائية ضمن مسار الماستر.

على مستوى القضاء والأجهزة الأمنية: نُقترح الانفتاح على فكرة الاستعانة بخبراء لغويين في القضايا التي تكون فيها رسالة أو اعتراف أو تسجيل صوتي دليلاً رئيسياً.

على مستوى البحث العلمي: ثمة نقص حاد في المتون الرقمية العربية ولهجاتها؛ وبناء قاعدة بيانات جزائرية للهجة الدارجة سيكون خطوة مؤسسية مهمة.

آفاق بحثية مفتوحة:

لو أُتيح لنا الوقت لواصلنا العمل في ثلاثة اتجاهات: الأول دراسة تطبيقية لأسلوب الاعترافات في قضايا جزائرية فعلية. والثاني تطوير مسرد مصطلحي ثنائي اللغة مُتفقٌ عليه للسانيات الجنائية. والثالث فحص مدى قابلية الأدوات الحاسوبية الغربية لتحليل العربية المنطوقة بتنوعاتها ولهجاتها.

وفي الختام، إن اللسانيات الجنائية علم يجمع بين جمال اللغة وصرامة العلم وإنسانية القضاء."""
    
    add_arabic_paragraph(doc, conclusion_text, font_size=14)
    doc.add_page_break()
    
    # =====================
    # References (Sample)
    # =====================
    
    add_arabic_heading(doc, "قائمة المصادر والمراجع", level=1)
    doc.add_paragraph()
    
    refs = [
        "1. العصيمي، صالح بن فهد (2018). اللسانيات الجنائية: تعريفها ومجالاتها وتطبيقاتها. الرياض: مجمع الملك سلمان العالمي للغة العربية.",
        "2. العبادي، يونس عبدالله محمد الدّخي (2020). اللسانيات الجنائية: إشكاليات نظرية وتطبيقية في القانون الجنائي الدولي. الموصل: منشورات نون.",
        "3. الحقباني، محمد بن ناصر (2008). اللسانيات القضائية: مقدمة. الرياض: جامعة الملك سعود.",
        "4. الحافي، (2023). اللسانيات الجنائية: دراسة تحليلية.",
        "5. طعبة، (2022). اللسانيات الجنائية: واقع وآفاق. مجلة المحترف للعلوم الإنسانية.",
        "6. عمر، أحمد مختار (1998). علم الدلالة. القاهرة: عالم الكتب.",
        "7. حماسة، محمد (2000). علم اللغة التطبيقي. القاهرة: دار غريب.",
        "8. حليلي، عبد العزيز (1999). اللسانيات العامة واللسانيات العربية. الدار البيضاء: منشورات دراسات سال.",
        "9. Gibbons, John (2003). Forensic Linguistics. Blackwell Publishing.",
        "10. Olsson, John (2008). Forensic Linguistics. Continuum."
    ]
    
    for ref in refs:
        p = doc.add_paragraph()
        run = p.add_run(reshape_arabic(ref))
        run.font.name = 'Traditional Arabic'
        run.font.size = Pt(12)
        set_rtl_paragraph(p)
        set_rtl_run(run)
        p.paragraph_format.space_after = Pt(6)
    
    # Save document
    output_path = '/workspace/Thesis_Forensic_Linguistics.docx'
    doc.save(output_path)
    print(f"✓ تم إنشاء ملف Word بنجاح: {output_path}")
    print(f"✓ Word file created successfully: {output_path}")

if __name__ == "__main__":
    main()

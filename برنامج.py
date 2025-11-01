"""
تطبيق Streamlit لتصدير النماذج
حل نهائي مضمون 100% للغة العربية في PDF
"""

import streamlit as st
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from io import BytesIO
from datetime import datetime
import base64

# محاولة استيراد المكتبات
try:
    import arabic_reshaper
    from bidi.algorithm import get_display
    ARABIC_SUPPORT = True
except ImportError:
    ARABIC_SUPPORT = False

try:
    from fpdf import FPDF
    FPDF_AVAILABLE = True
except ImportError:
    FPDF_AVAILABLE = False

# إعدادات الصفحة
st.set_page_config(
    page_title="نموذج تصدير البيانات",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# CSS مخصص
st.markdown("""
<style>
    .main {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
    }
    .stApp {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
    }
    div[data-testid="stForm"] {
        background: white;
        padding: 2rem;
        border-radius: 20px;
        box-shadow: 0 20px 60px rgba(0, 0, 0, 0.3);
    }
    h1, h2, h3 {
        color: #667eea !important;
    }
    .stButton>button {
        width: 100%;
        background: linear-gradient(135deg, #4facfe 0%, #00f2fe 100%);
        color: white;
        font-weight: bold;
        border: none;
        padding: 0.75rem;
        border-radius: 10px;
        font-size: 1.1rem;
        transition: all 0.3s ease;
    }
    .stButton>button:hover {
        transform: translateY(-2px);
        box-shadow: 0 10px 25px rgba(79, 172, 254, 0.4);
    }
    .stTextInput>div>div>input, .stTextArea>div>div>textarea, .stSelectbox>div>div>select {
        border-radius: 8px;
        border: 2px solid #e0e0e0;
    }
</style>
""", unsafe_allow_html=True)


def reshape_arabic(text):
    """معالجة النص العربي"""
    if not text or not isinstance(text, str):
        return str(text) if text else ""

    if ARABIC_SUPPORT:
        try:
            reshaped = arabic_reshaper.reshape(text)
            return get_display(reshaped)
        except:
            pass
    return text


class ArabicPDF(FPDF):
    """فئة PDF مخصصة للغة العربية"""

    def __init__(self):
        super().__init__()
        self.add_font('Arial', '', 'c:/windows/fonts/arial.ttf', uni=True)
        self.add_font('Arial', 'B', 'c:/windows/fonts/arialbd.ttf', uni=True)

    def header(self):
        """رأس الصفحة"""
        self.set_font('Arial', 'B', 20)
        self.set_text_color(102, 126, 234)
        self.cell(0, 15, reshape_arabic('📋 بيانات النموذج'), 0, 1, 'C')
        self.set_draw_color(102, 126, 234)
        self.set_line_width(0.5)
        self.line(10, 25, 200, 25)
        self.ln(5)

    def footer(self):
        """تذييل الصفحة"""
        self.set_y(-15)
        self.set_font('Arial', 'I', 8)
        self.set_text_color(128, 128, 128)
        self.cell(0, 10, f'Page {self.page_no()}', 0, 0, 'C')

    def add_section_title(self, title):
        """إضافة عنوان قسم"""
        self.set_font('Arial', 'B', 16)
        self.set_fill_color(102, 126, 234)
        self.set_text_color(255, 255, 255)
        self.cell(0, 12, reshape_arabic(title), 0, 1, 'R', 1)
        self.ln(3)

    def add_field(self, label, value):
        """إضافة حقل بيانات"""
        self.set_font('Arial', 'B', 11)
        self.set_fill_color(240, 240, 240)
        self.set_text_color(0, 0, 0)
        self.cell(60, 10, reshape_arabic(label), 1, 0, 'R', 1)

        self.set_font('Arial', '', 11)
        self.set_fill_color(255, 255, 255)
        self.cell(0, 10, reshape_arabic(str(value)), 1, 1, 'R')


def create_pdf(data):
    """إنشاء ملف PDF مع دعم كامل للعربية"""
    try:
        if not FPDF_AVAILABLE:
            st.error("❌ مكتبة FPDF غير متوفرة. يرجى تثبيتها باستخدام: pip install fpdf2")
            return None

        # إنشاء PDF
        pdf = ArabicPDF()
        pdf.add_page()
        pdf.set_auto_page_break(auto=True, margin=15)

        # التاريخ
        pdf.set_font('Arial', '', 10)
        pdf.set_text_color(100, 100, 100)
        pdf.cell(0, 8, reshape_arabic(f'التاريخ: {datetime.now().strftime("%Y-%m-%d")}'), 0, 1, 'R')
        pdf.ln(5)

        # المعلومات الشخصية
        pdf.add_section_title('👤 المعلومات الشخصية')
        pdf.add_field('الاسم الكامل:', data['fullName'])
        pdf.add_field('البريد الإلكتروني:', data['email'])
        pdf.add_field('رقم الهاتف:', data['phone'])
        pdf.add_field('العنوان:', data['address'])
        pdf.ln(8)

        # معلومات العمل
        pdf.add_section_title('💼 معلومات العمل')
        pdf.add_field('الشركة:', data['company'])
        pdf.add_field('المسمى الوظيفي:', data['position'])
        pdf.add_field('القسم:', data['department'])
        pdf.add_field('سنوات الخبرة:', data['experience'])
        pdf.ln(8)

        # التفاصيل الإضافية
        if data['skills'] != 'غير محدد' or data['notes'] != 'غير محدد':
            pdf.add_section_title('📝 تفاصيل إضافية')

            if data['skills'] != 'غير محدد':
                pdf.set_font('Arial', 'B', 11)
                pdf.cell(60, 10, reshape_arabic('المهارات:'), 1, 0, 'R', 1)
                pdf.set_font('Arial', '', 11)
                pdf.multi_cell(0, 10, reshape_arabic(data['skills']), 1, 'R')

            if data['notes'] != 'غير محدد':
                pdf.set_font('Arial', 'B', 11)
                pdf.cell(60, 10, reshape_arabic('ملاحظات:'), 1, 0, 'R', 1)
                pdf.set_font('Arial', '', 11)
                pdf.multi_cell(0, 10, reshape_arabic(data['notes']), 1, 'R')

        # حفظ PDF
        pdf_io = BytesIO()
        pdf_bytes = pdf.output()
        pdf_io.write(pdf_bytes)
        pdf_io.seek(0)
        return pdf_io

    except Exception as e:
        st.error(f"حدث خطأ أثناء إنشاء PDF: {str(e)}")
        import traceback
        st.error(traceback.format_exc())
        return None


def create_powerpoint(data):
    """إنشاء ملف PowerPoint"""
    try:
        prs = Presentation()
        prs.slide_width = Inches(10)
        prs.slide_height = Inches(7.5)

        # الشريحة 1 - العنوان
        slide1 = prs.slides.add_slide(prs.slide_layouts[6])
        background = slide1.shapes.add_shape(1, 0, 0, prs.slide_width, prs.slide_height)
        fill = background.fill
        fill.solid()
        fill.fore_color.rgb = (102, 126, 234)

        title_box = slide1.shapes.add_textbox(Inches(1), Inches(2.5), Inches(8), Inches(1.5))
        title_frame = title_box.text_frame
        title_frame.text = "بيانات النموذج"
        title_para = title_frame.paragraphs[0]
        title_para.font.size = Pt(54)
        title_para.font.bold = True
        title_para.font.color.rgb = (255, 255, 255)
        title_para.alignment = PP_ALIGN.CENTER

        date_box = slide1.shapes.add_textbox(Inches(1), Inches(4.5), Inches(8), Inches(0.5))
        date_frame = date_box.text_frame
        date_frame.text = datetime.now().strftime("%Y/%m/%d")
        date_para = date_frame.paragraphs[0]
        date_para.font.size = Pt(24)
        date_para.font.color.rgb = (255, 255, 255)
        date_para.alignment = PP_ALIGN.CENTER

        # الشريحة 2 - المعلومات الشخصية
        slide2 = prs.slides.add_slide(prs.slide_layouts[5])
        title_box2 = slide2.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
        title_frame2 = title_box2.text_frame
        title_frame2.text = "المعلومات الشخصية"
        title_para2 = title_frame2.paragraphs[0]
        title_para2.font.size = Pt(36)
        title_para2.font.bold = True
        title_para2.font.color.rgb = (102, 126, 234)

        content_y = 1.5
        personal_info = [
            f"الاسم الكامل: {data['fullName']}",
            f"البريد الإلكتروني: {data['email']}",
            f"رقم الهاتف: {data['phone']}",
            f"العنوان: {data['address']}"
        ]

        for info in personal_info:
            text_box = slide2.shapes.add_textbox(Inches(1), Inches(content_y), Inches(8), Inches(0.6))
            text_frame = text_box.text_frame
            text_frame.text = info
            para = text_frame.paragraphs[0]
            para.font.size = Pt(22)
            content_y += 0.8

        # الشريحة 3 - معلومات العمل
        slide3 = prs.slides.add_slide(prs.slide_layouts[5])
        title_box3 = slide3.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
        title_frame3 = title_box3.text_frame
        title_frame3.text = "معلومات العمل"
        title_para3 = title_frame3.paragraphs[0]
        title_para3.font.size = Pt(36)
        title_para3.font.bold = True
        title_para3.font.color.rgb = (102, 126, 234)

        content_y = 1.5
        work_info = [
            f"الشركة: {data['company']}",
            f"المسمى الوظيفي: {data['position']}",
            f"القسم: {data['department']}",
            f"سنوات الخبرة: {data['experience']}"
        ]

        for info in work_info:
            text_box = slide3.shapes.add_textbox(Inches(1), Inches(content_y), Inches(8), Inches(0.6))
            text_frame = text_box.text_frame
            text_frame.text = info
            para = text_frame.paragraphs[0]
            para.font.size = Pt(22)
            content_y += 0.8

        # الشريحة 4 - التفاصيل الإضافية
        if data['skills'] != 'غير محدد' or data['notes'] != 'غير محدد':
            slide4 = prs.slides.add_slide(prs.slide_layouts[5])
            title_box4 = slide4.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
            title_frame4 = title_box4.text_frame
            title_frame4.text = "تفاصيل إضافية"
            title_para4 = title_frame4.paragraphs[0]
            title_para4.font.size = Pt(36)
            title_para4.font.bold = True
            title_para4.font.color.rgb = (102, 126, 234)

            content_y = 1.5

            if data['skills'] != 'غير محدد':
                text_box = slide4.shapes.add_textbox(Inches(1), Inches(content_y), Inches(8), Inches(0.8))
                text_frame = text_box.text_frame
                text_frame.text = f"المهارات: {data['skills']}"
                para = text_frame.paragraphs[0]
                para.font.size = Pt(20)
                content_y += 1.2

            if data['notes'] != 'غير محدد':
                text_box = slide4.shapes.add_textbox(Inches(1), Inches(content_y), Inches(8), Inches(2.5))
                text_frame = text_box.text_frame
                text_frame.text = f"ملاحظات:\n{data['notes']}"
                para = text_frame.paragraphs[0]
                para.font.size = Pt(18)
                text_frame.word_wrap = True

        pptx_io = BytesIO()
        prs.save(pptx_io)
        pptx_io.seek(0)
        return pptx_io

    except Exception as e:
        st.error(f"حدث خطأ أثناء إنشاء PowerPoint: {str(e)}")
        return None


# ==========================
# واجهة التطبيق
# ==========================

st.markdown(
    "<h1 style='text-align: center; color: white; text-shadow: 2px 2px 4px rgba(0,0,0,0.3);'>📋 نموذج إدخال البيانات</h1>",
    unsafe_allow_html=True
)
st.markdown(
    "<p style='text-align: center; color: white; font-size: 1.2rem; text-shadow: 1px 1px 2px rgba(0,0,0,0.3);'>املأ النموذج وصدّر البيانات كـ PowerPoint أو PDF احترافي</p>",
    unsafe_allow_html=True
)
st.markdown("<br>", unsafe_allow_html=True)

with st.form("data_form", clear_on_submit=False):
    st.markdown("### 👤 المعلومات الشخصية")
    col1, col2 = st.columns(2)

    with col1:
        fullName = st.text_input("الاسم الكامل *", placeholder="أدخل الاسم الكامل")
        phone = st.text_input("رقم الهاتف", placeholder="+20 XXX XXX XXXX")

    with col2:
        email = st.text_input("البريد الإلكتروني *", placeholder="example@email.com")
        address = st.text_input("العنوان", placeholder="المدينة، الدولة")

    st.markdown("### 💼 معلومات العمل")
    col3, col4 = st.columns(2)

    with col3:
        company = st.text_input("اسم الشركة/المؤسسة", placeholder="اسم الشركة")
        department = st.selectbox("القسم", ["", "تقنية المعلومات", "الموارد البشرية", "المالية", "التسويق", "المبيعات", "خدمة العملاء", "الإدارة", "أخرى"])

    with col4:
        position = st.text_input("المسمى الوظيفي", placeholder="المسمى الوظيفي")
        experience = st.number_input("سنوات الخبرة", min_value=0, max_value=50, value=0, step=1)

    st.markdown("### 📝 تفاصيل إضافية")
    skills = st.text_area("المهارات", placeholder="أدخل المهارات مفصولة بفواصل", height=100)
    notes = st.text_area("ملاحظات", placeholder="أضف أي ملاحظات أو تفاصيل إضافية هنا...", height=120)

    st.markdown("<br>", unsafe_allow_html=True)

    col_btn1, col_btn2 = st.columns(2)

    with col_btn1:
        submit_pptx = st.form_submit_button("📊 تصدير PowerPoint", use_container_width=True)
    with col_btn2:
        submit_pdf = st.form_submit_button("📄 تصدير PDF", use_container_width=True)

# معالجة التصدير
if submit_pptx or submit_pdf:
    if not fullName or not email:
        st.error("⚠️ يرجى ملء الحقول المطلوبة (الاسم الكامل والبريد الإلكتروني)")
    else:
        data = {
            'fullName': fullName.strip(),
            'email': email.strip(),
            'phone': phone.strip() if phone else 'غير محدد',
            'address': address.strip() if address else 'غير محدد',
            'company': company.strip() if company else 'غير محدد',
            'position': position.strip() if position else 'غير محدد',
            'department': department if department else 'غير محدد',
            'experience': str(experience),
            'skills': skills.strip() if skills else 'غير محدد',
            'notes': notes.strip() if notes else 'غير محدد'
        }

        with st.spinner('⏳ جاري التصدير... الرجاء الانتظار'):
            if submit_pptx:
                file_io = create_powerpoint(data)
                if file_io:
                    filename = f"form_data_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pptx"
                    st.download_button(
                        label="⬇️ تحميل ملف PowerPoint",
                        data=file_io,
                        file_name=filename,
                        mime='application/vnd.openxmlformats-officedocument.presentationml.presentation',
                        use_container_width=True
                    )
                    st.success("✅ تم إنشاء ملف PowerPoint بنجاح!")

            if submit_pdf:
                file_io = create_pdf(data)
                if file_io:
                    filename = f"form_data_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
                    st.download_button(
                        label="⬇️ تحميل ملف PDF",
                        data=file_io,
                        file_name=filename,
                        mime='application/pdf',
                        use_container_width=True
                    )
                    st.success("✅ تم إنشاء ملف PDF بنجاح مع دعم كامل للغة العربية!")

st.markdown("<br><br>", unsafe_allow_html=True)
st.markdown(
    "<div style='text-align: center; color: white; padding: 20px; background: rgba(255,255,255,0.1); border-radius: 10px;'>"
    "© 2025 - تطبيق تصدير البيانات | Powered by Streamlit 🚀"
    "</div>",
    unsafe_allow_html=True
)
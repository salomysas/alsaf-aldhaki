import streamlit as st
import os
import pdfplumber
from pptx import Presentation
import random

# =========================
# ⚙️ إعداد التطبيق
# =========================
st.set_page_config(page_title="الصف الذكي", layout="wide")

DATA = "content"

# =========================
# 🔐 تسجيل دخول بسيط
# =========================
if "login" not in st.session_state:
    st.session_state.login = False

if "plan" not in st.session_state:
    st.session_state.plan = "free"

st.sidebar.title("🔐 الصف الذكي")

user = st.sidebar.text_input("اسم المستخدم")
password = st.sidebar.text_input("كلمة المرور", type="password")

plan = st.sidebar.selectbox("الخطة", ["free", "pro", "school"])

if st.sidebar.button("دخول"):
    if user and password:
        st.session_state.login = True
        st.session_state.plan = plan

if not st.session_state.login:
    st.warning("⚠️ سجل دخول أولاً")
    st.stop()

st.sidebar.markdown("---")
st.sidebar.write(f"💳 خطتك: {st.session_state.plan}")

def is_premium():
    return st.session_state.plan in ["pro", "school"]

# =========================
# 📄 استخراج PDF
# =========================
def extract_pdf(path):
    text = ""
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            text += page.extract_text() or ""
    return text

# =========================
# 🎞️ استخراج PPT
# =========================
def extract_ppt(path):
    text = ""
    prs = Presentation(path)
    for slide in prs.slides:
        for shape in slide.shapes:
            if hasattr(shape, "text"):
                text += shape.text + " "
    return text

# =========================
# 🧠 قراءة المحتوى
# =========================
def get_content(folder):
    text = ""
    for file in os.listdir(folder):
        path = os.path.join(folder, file)

        if file.endswith(".pdf"):
            text += extract_pdf(path)
        elif file.endswith(".pptx"):
            text += extract_ppt(path)
        elif file.endswith(".txt"):
            with open(path, "r", encoding="utf-8") as f:
                text += f.read()

    return text

# =========================
# ❓ أسئلة ذكية
# =========================
def generate_questions(text):
    sentences = [s for s in text.split(".") if len(s) > 20]
    random.shuffle(sentences)

    return [f"اشرح: {s}" for s in sentences[:6]] or [
        "ما الفكرة الأساسية؟",
        "اذكر مثال",
        "وضح المفهوم"
    ]

# =========================
# 🎞️ توليد PPT
# =========================
def make_ppt(title, text, out="lesson.pptx"):
    prs = Presentation()

    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = title
    slide.placeholders[1].text = "الصف الذكي - عرض تلقائي"

    sentences = [s for s in text.split(".") if len(s) > 20]

    for s in sentences[:6]:
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = "شرح"
        slide.placeholders[1].text = s

    prs.save(out)
    return out

# =========================
# 🧠 التحقق من المحتوى
# =========================
if not os.path.exists(DATA):
    st.error("content غير موجود")
    st.stop()

# =========================
# 🏫 اختيار المنهج
# =========================
st.title("🏫 الصف الذكي")
st.subheader("منصة تعليمية ذكية للمدارس")

stage = st.selectbox("المرحلة", os.listdir(DATA))
grade = st.selectbox("الصف", os.listdir(f"{DATA}/{stage}"))
subject = st.selectbox("المادة", os.listdir(f"{DATA}/{stage}/{grade}"))
lesson = st.selectbox("الدرس", os.listdir(f"{DATA}/{stage}/{grade}/{subject}"))

path = f"{DATA}/{stage}/{grade}/{subject}/{lesson}"
files = os.listdir(path)

# =========================
# 📁 عرض الملفات
# =========================
st.markdown("## 📁 ملفات الدرس")

for f in files:
    fp = os.path.join(path, f)

    with open(fp, "rb") as file:
        st.download_button("تحميل " + f, file, file_name=f)

# =========================
# 🧠 أسئلة
# =========================
st.markdown("---")
st.markdown("## 🧠 أسئلة ذكية")

if st.button("❓ توليد أسئلة"):
    content = get_content(path)
    qs = generate_questions(content)

    for i, q in enumerate(qs, 1):
        st.write(f"{i}- {q}")

# =========================
# 🎞️ PPT
# =========================
st.markdown("---")
st.markdown("## 🎞️ عرض تلقائي")

if st.button("🚀 إنشاء PPT"):

    if not is_premium():
        st.error("هذه الميزة للمشتركين Pro و School 💰")
    else:
        content = get_content(path)
        file = make_ppt(lesson, content)

        with open(file, "rb") as f:
            st.download_button("تحميل العرض", f, file_name=file)
import streamlit as st
import google.generativeai as genai
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from pdf2docx import Converter
import os
import json
import tempfile

# ==========================================
# CẤU HÌNH TRANG WEB
# ==========================================
st.set_page_config(
    page_title="Trường TH&THCS Nà Sáy",
    page_icon="🏫",
    layout="centered"
)

# CSS tùy chỉnh để giao diện đẹp hơn cho học sinh
st.markdown("""
    <style>
    .main {
        background-color: #f0f8ff;
    }
    h1 {
        color: #d32f2f;
        font-family: 'Arial', sans-serif;
        text-align: center;
    }
    .stButton>button {
        background-color: #0288d1;
        color: white;
        border-radius: 20px;
        width: 100%;
    }
    </style>
""", unsafe_allow_html=True)

# ==========================================
# XỬ LÝ API KEY (BẢO MẬT)
# ==========================================
# Khi chạy trên máy: Bạn thay mã của bạn vào dòng dưới
# Khi đưa lên mạng: Sẽ dùng st.secrets (sẽ hướng dẫn ở bước cuối)
try:
    if "GOOGLE_API_KEY" in st.secrets:
        api_key = st.secrets["GOOGLE_API_KEY"]
    else:
        # THAY MÃ API CỦA BẠN VÀO ĐÂY ĐỂ CHẠY TRÊN MÁY TÍNH
        api_key = ""DÁN_MÃ_API_GOOGLE_CỦA_BẠN_VÀO_ĐÂY"" 
    
    genai.configure(api_key=api_key)
    model = genai.GenerativeModel('gemini-1.5-flash')
except Exception as e:
    st.error("Chưa cấu hình API Key. Vui lòng kiểm tra lại.")

# ==========================================
# CÁC HÀM HỖ TRỢ (GIỮ NGUYÊN LOGIC)
# ==========================================
def create_exam_header(doc, semester, subject, grade):
    section = doc.sections[0]
    header = section.header
    table = header.add_table(rows=1, cols=2, width=Inches(6))
    
    cell_left = table.cell(0, 0)
    p_left = cell_left.paragraphs[0]
    p_left.add_run("UBND XÃ CHIỀNG SINH\n").bold = True
    p_left.add_run("TRƯỜNG TH&THCS NÀ SÁY").bold = True
    p_left.alignment = WD_ALIGN_PARAGRAPH.CENTER

    cell_right = table.cell(0, 1)
    p_right = cell_right.paragraphs[0]
    p_right.add_run(f"ĐỀ KIỂM TRA {semester.upper()}\n").bold = True
    p_right.add_run(f"Môn: {subject} - Khối {grade}").bold = True
    p_right.alignment = WD_ALIGN_PARAGRAPH.CENTER

def ask_gemini_exam(subject, grade):
    prompt = f"""
    Đóng vai giáo viên tiểu học. Hãy tạo nội dung đề thi môn {subject} lớp {grade}.
    Yêu cầu trả về định dạng JSON thuần túy (không markdown):
    {{
        "trac_nghiem": [
            {{"cau": "Câu hỏi 1?", "A": "...", "B": "...", "C": "...", "D": "..."}},
            {{"cau": "Câu hỏi 2?", "A": "...", "B": "...", "C": "...", "D": "..."}}
        ],
        "noi_cot": [
             {{"A": "Nội dung A1", "B": "Nội dung B1"}},
             {{"A": "Nội dung A2", "B": "Nội dung B2"}}
        ],
        "dien_tu": {{
            "goi_y": "từ 1, từ 2",
            "doan_van": "Đoạn văn có chỗ trống ....... để điền."
        }}
    }}
    Tạo ít nhất 5 câu trắc nghiệm.
    """
    try:
        response = model.generate_content(prompt)
        text = response.text.replace('```json', '').replace('```', '').strip()
        return json.loads(text)
    except:
        return None

def generate_word_file(data):
    doc = Document()
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Times New Roman'
    font.size = Pt(13)

    create_exam_header(doc, data['semester'], data['subject'], data['grade'])
    doc.add_heading("\nBÀI LÀM CHI TIẾT", level=1)
    
    # Gọi AI
    with st.spinner('AI đang soạn đề thi... (vui lòng đợi)'):
        content = ask_gemini_exam(data['subject'], data['grade'])
    
    if not content:
        doc.add_paragraph("Lỗi kết nối AI.")
    else:
        doc.add_paragraph("I. PHẦN TRẮC NGHIỆM", style='Heading 2')
        for i, q in enumerate(content.get('trac_nghiem', []), 1):
            doc.add_paragraph(f"Câu {i}: {q['cau']}")
            doc.add_paragraph(f"A. {q['A']}    B. {q['B']}    C. {q['C']}    D. {q['D']}")

        if data['subject'] in ['Tin học', 'Công nghệ']:
            doc.add_paragraph("\nII. PHẦN TỰ LUẬN", style='Heading 2')
            doc.add_paragraph("Câu 17: Nối cột A với cột B:", style='Heading 3')
            table = doc.add_table(rows=len(content.get('noi_cot', [])) + 1, cols=2)
            table.style = 'Table Grid'
            for i, row in enumerate(content.get('noi_cot', []), 1):
                table.cell(i, 0).text = row.get('A', '')
                table.cell(i, 1).text = row.get('B', '')
            
            if 'dien_tu' in content:
                doc.add_paragraph("\nCâu 18: Điền từ:", style='Heading 3')
                doc.add_paragraph(f"Gợi ý: {content['dien_tu'].get('goi_y', '')}")
                doc.add_paragraph(content['dien_tu'].get('doan_van', ''))

    # Lưu vào file tạm để Streamlit tải xuống
    with tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as tmp:
        doc.save(tmp.name)
        return tmp.name

# ==========================================
# GIAO DIỆN CHÍNH (STREAMLIT UI)
# ==========================================

# Header
col1, col2 = st.columns([1, 4])
with col1:
    st.image("https://cdn-icons-png.flaticon.com/512/3209/3209265.png", width=80)
with col2:
    st.markdown("#### UBND Xã Chiềng Sinh")
    st.markdown("# Trường TH&THCS Nà Sáy")

st.divider()

# Tabs chức năng
tab1, tab2, tab3 = st.tabs(["🔮 Ghép Ảnh AI", "📝 Tạo Đề Thi", "📄 Chuyển PDF"])

# --- TAB 1: GHÉP ẢNH ---
with tab1:
    st.header("Phòng Thí Nghiệm Hình Ảnh")
    uploaded_file = st.file_uploader("Tải ảnh học sinh lên", type=['jpg', 'png', 'jpeg'])
    job = st.selectbox("Chọn nghề mơ ước", ["Bác sĩ", "Công an", "Giáo viên", "Phi hành gia", "Đầu bếp"])
    
    if st.button("✨ Biến hình ngay"):
        if uploaded_file and api_key:
            with st.spinner("AI đang quan sát và tưởng tượng..."):
                try:
                    # Lưu file tạm để gửi lên Google
                    with tempfile.NamedTemporaryFile(delete=False, suffix=".jpg") as tmp_img:
                        tmp_img.write(uploaded_file.getvalue())
                        tmp_path = tmp_img.name
                    
                    # Upload và gọi AI
                    sample_file = genai.upload_file(path=tmp_path, display_name="User Image")
                    prompt = f"Mô tả chi tiết hình ảnh học sinh này trong vai trò {job}. Viết vui vẻ cho trẻ em."
                    response = model.generate_content([prompt, sample_file])
                    
                    st.success("Thành công!")
                    st.write(response.text)
                    st.info("Lưu ý: Đây là mô tả của AI. Tính năng tạo ra file ảnh mới đang được cập nhật.")
                    st.image("https://img.freepik.com/free-vector/cute-astronaut-working-laptop-cartoon-vector-icon-illustration-science-technology-icon-concept_138676-5666.jpg", caption="Ảnh minh họa", width=300)
                except Exception as e:
                    st.error(f"Lỗi: {e}")
        else:
            st.warning("Vui lòng tải ảnh lên trước!")

# --- TAB 2: TẠO ĐỀ THI ---
with tab2:
    st.header("Hệ Thống Sinh Đề Tự Động")
    with st.form("exam_form"):
        c1, c2, c3 = st.columns(3)
        with c1:
            grade = st.selectbox("Khối Lớp", ["3", "4", "5"])
        with c2:
            subject = st.selectbox("Môn Học", ["Tin học", "Công nghệ", "Tiếng Anh", "Toán"])
        with c3:
            semester = st.selectbox("Học Kỳ", ["Học Kỳ I", "Cuối Học Kỳ II"])
            
        submitted = st.form_submit_button("⚙️ Tạo Đề & Tải Về")
        
        if submitted:
            data = {'grade': grade, 'subject': subject, 'semester': semester}
            file_path = generate_word_file(data)
            
            # Tạo nút tải xuống
            with open(file_path, "rb") as file:
                btn = st.download_button(
                    label="📥 Tải file Word về máy",
                    data=file,
                    file_name=f"De_{subject}_K{grade}.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )

# --- TAB 3: CHUYỂN PDF ---
with tab3:
    st.header("Chuyển PDF sang Word")
    pdf_file = st.file_uploader("Chọn file PDF", type=['pdf'])
    if pdf_file is not None:
        if st.button("🔄 Chuyển đổi"):
            with st.spinner("Đang chuyển đổi..."):
                with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp_pdf:
                    tmp_pdf.write(pdf_file.getvalue())
                    pdf_path = tmp_pdf.name
                
                docx_path = pdf_path.replace(".pdf", ".docx")
                cv = Converter(pdf_path)
                cv.convert(docx_path)
                cv.close()
                
                with open(docx_path, "rb") as f:
                    st.download_button("📥 Tải File Word", f, "Converted.docx")
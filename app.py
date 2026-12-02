"""
PDFstudio - Profesyonel Belge ve PDF Dönüştürme Platformu
Professional Document & PDF Conversion Suite
"""

import io
import os
import sys
import tempfile
from typing import List, Tuple, Optional
import streamlit as st
from PIL import Image

# Import PDF and Document manipulation libraries with fallbacks
try:
    from pypdf import PdfReader, PdfWriter, PdfMerger
except ImportError:
    from PyPDF2 import PdfReader, PdfWriter, PdfMerger

try:
    from pdf2docx import Converter as DocxConverter
    PDF2DOCX_AVAILABLE = True
except ImportError:
    PDF2DOCX_AVAILABLE = False

try:
    import docx
    from reportlab.lib.pagesizes import letter, A4
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib import colors
    WORD2PDF_AVAILABLE = True
except ImportError:
    WORD2PDF_AVAILABLE = False


# ==========================================
# STREAMLIT PAGE CONFIGURATION
# ==========================================
st.set_page_config(
    page_title="PDFstudio | Belge & PDF Dönüştürücü",
    page_icon="📄",
    layout="wide",
    initial_sidebar_state="expanded"
)


# ==========================================
# MULTILINGUAL DICTIONARY (TR & EN)
# Professional & Formal Tone
# ==========================================
STRINGS = {
    "tr": {
        "app_title": "PDFstudio",
        "app_tagline": "Modern, Güvenli ve Hızlı Belge Dönüştürme Merkezi",
        "app_subtext": "PDF ve ofis belgelerinizi saniyeler içinde dönüştürün, birleştirin ve yönetin.",
        "lang_select": "Dil / Language",
        "privacy_title": "Veri Güvenliği Taahhüdü",
        "privacy_desc": "Yüklediğiniz belgeler sunucuda kalıcı olarak saklanmaz. İşlem tamamlandığında geçici dosyalar sistemden derhal silinmektedir.",
        "about_title": "PDFstudio Hakkında",
        "about_desc": "PDFstudio; PDF, Word ve görsel formatları arasında kayıpsız dönüştürme ve birleştirme işlemleri sunan profesyonel bir web uygulamasıdır.",
        
        # Tabs
        "tab_pdf2docx": "📄 PDF'ten Word'e (.docx)",
        "tab_merge": "📑 PDF Birleştirme",
        "tab_to_pdf": "🔄 PDF'e Dönüştürme (Word & Görsel)",
        
        # Tab 1: PDF to Word
        "pdf2docx_title": "PDF Belgesini Word (.docx) Formatına Dönüştürme",
        "pdf2docx_desc": "Lütfen Word formatına dönüştürmek istediğiniz PDF dosyasını yükleyiniz. Metinler, tablolar ve sayfa düzeni azami hassasiyetle korunur.",
        "upload_single_pdf": "Bir PDF Dosyası Seçiniz veya Buraya Sürükleyiniz",
        "convert_btn": "Word Formatına Dönüştür",
        "conversion_success": "Dönüştürme işlemi başarıyla tamamlanmıştır. Belgenizi aşağıdaki butonu kullanarak indirebilirsiniz.",
        "download_word": "Dönüştürülen Word Belgesini İndir (.docx)",
        "page_range_label": "Sayfa Aralığı Tercihi",
        "all_pages": "Tüm Sayfalar",
        "custom_range": "Özel Sayfa Aralığı",
        "start_page": "Başlangıç Sayfası",
        "end_page": "Bitiş Sayfası",
        "invalid_page_range": "Lütfen geçerli bir sayfa aralığı belirtiniz.",
        
        # Tab 2: Merge PDF
        "merge_title": "Birden Fazla PDF Belgesini Tek Dosyada Birleştirme",
        "merge_desc": "Birleştirmek istediğiniz PDF belgelerini yükleyiniz. Dosyalar yükleme sırasına göre tek bir PDF dokümanı haline getirilecektir.",
        "upload_multiple_pdf": "Birleştirilecek PDF Dosyalarını Seçiniz (Çoklu seçim yapabilirsiniz)",
        "merge_btn": "PDF Dosyalarını Birleştir",
        "merge_success": "Belirtilen {count} adet PDF belgesi başarıyla tek bir dokümanda birleştirilmiştir.",
        "download_merged": "Birleştirilmiş PDF Belgesini İndir (.pdf)",
        "merge_file_list": "Birleştirilecek Dosyalar Listesi",
        "total_pages": "Toplam Sayfa",
        "file_size": "Dosya Boyutu",
        "min_two_files": "Birleştirme işlemi yapabilmek için lütfen en az iki adet PDF dosyası yükleyiniz.",
        
        # Tab 3: Convert to PDF
        "to_pdf_title": "Diğer Formatlardan PDF'e Dönüştürme",
        "to_pdf_desc": "Word belgelerinizi (.docx) veya görsellerinizi (JPG, PNG) yüksek kalitede PDF dokümanına dönüştürünüz.",
        "select_source_format": "Kaynak Formatı Seçiniz",
        "format_images": "🖼️ Görsellerden PDF'e (JPG, JPEG, PNG)",
        "format_word": "📝 Word Dokümanından PDF'e (.docx)",
        
        # Images to PDF
        "img_upload_label": "PDF'e Dönüştürülecek Görselleri Seçiniz",
        "img_to_pdf_btn": "Görselleri PDF Olarak Derle",
        "img_success": "Yüklenen {count} adet görsel başarıyla PDF belgesine dönüştürülmüştür.",
        "download_img_pdf": "Oluşturulan PDF Belgesini İndir (.pdf)",
        "image_list": "Yüklenen Görseller",
        
        # Word to PDF
        "word_upload_label": "PDF'e Dönüştürülecek Word (.docx) Dosyasını Seçiniz",
        "word_to_pdf_btn": "Word Belgesini PDF'e Dönüştür",
        "word_success": "Word belgesi başarıyla PDF formatına dönüştürülmüştür.",
        "download_doc_pdf": "Dönüştürülen PDF Belgesini İndir (.pdf)",
        
        # Common Messages & UI
        "no_file_warn": "Lütfen işleme devam etmeden önce geçerli bir dosya yükleyiniz.",
        "processing": "Belgeniz işleniyor, lütfen bekleyiniz...",
        "error_general": "İşlem sırasında beklenmeyen bir teknik hata meydana geldi. Lütfen dosyanızın bozuk veya şifreli olmadığını kontrol edip tekrar deneyiniz.",
        "files_selected": "seçildi",
        "file_info": "Dosya Bilgisi",
        "clear_btn": "Seçimleri Temizle",
        "footer_text": "PDFstudio © 2026 • Güvenli ve Profesyonel Belge Çözümleri",
    },
    "en": {
        "app_title": "PDFstudio",
        "app_tagline": "Modern, Secure & Efficient Document Conversion Platform",
        "app_subtext": "Convert, merge, and transform your PDF and office documents in seconds.",
        "lang_select": "Language / Dil",
        "privacy_title": "Data Privacy Commitment",
        "privacy_desc": "Uploaded documents are never permanently stored on the server. Temporary processing files are purged immediately upon operation completion.",
        "about_title": "About PDFstudio",
        "about_desc": "PDFstudio is a professional web suite providing high-fidelity conversion and merging tools across PDF, Word, and raster image formats.",
        
        # Tabs
        "tab_pdf2docx": "📄 PDF to Word (.docx)",
        "tab_merge": "📑 Merge PDFs",
        "tab_to_pdf": "🔄 Convert to PDF (Word & Images)",
        
        # Tab 1: PDF to Word
        "pdf2docx_title": "Convert PDF Document to Word (.docx)",
        "pdf2docx_desc": "Please upload the PDF document you wish to convert into Microsoft Word format. Layouts, tables, and typography are preserved with precision.",
        "upload_single_pdf": "Select or drag and drop a PDF file here",
        "convert_btn": "Convert to Word Format",
        "conversion_success": "The conversion operation has been completed successfully. You may download your document using the link below.",
        "download_word": "Download Converted Word File (.docx)",
        "page_range_label": "Page Range Option",
        "all_pages": "All Pages",
        "custom_range": "Custom Page Range",
        "start_page": "Start Page",
        "end_page": "End Page",
        "invalid_page_range": "Please specify a valid page range.",
        
        # Tab 2: Merge PDF
        "merge_title": "Merge Multiple PDF Documents into a Single File",
        "merge_desc": "Upload the PDF documents you wish to combine. The files will be concatenated in the exact order they are listed.",
        "upload_multiple_pdf": "Select PDF files to merge (multiple files supported)",
        "merge_btn": "Merge PDF Files",
        "merge_success": "The specified {count} PDF documents have been successfully merged into a single file.",
        "download_merged": "Download Merged PDF (.pdf)",
        "merge_file_list": "Queue of Files to be Merged",
        "total_pages": "Total Pages",
        "file_size": "File Size",
        "min_two_files": "Please upload at least two PDF documents to perform a merge operation.",
        
        # Tab 3: Convert to PDF
        "to_pdf_title": "Convert Other Formats to PDF",
        "to_pdf_desc": "Convert your Word documents (.docx) or image assets (JPG, PNG) into standardized high-quality PDF files.",
        "select_source_format": "Select Source Format",
        "format_images": "🖼️ Images to PDF (JPG, JPEG, PNG)",
        "format_word": "📝 Word Document to PDF (.docx)",
        
        # Images to PDF
        "img_upload_label": "Select Images to Convert to PDF",
        "img_to_pdf_btn": "Compile Images into PDF",
        "img_success": "The uploaded {count} image(s) have been successfully compiled into a PDF document.",
        "download_img_pdf": "Download Generated PDF (.pdf)",
        "image_list": "Uploaded Images",
        
        # Word to PDF
        "word_upload_label": "Select a Word (.docx) File to Convert to PDF",
        "word_to_pdf_btn": "Convert Word Document to PDF",
        "word_success": "The Word document has been successfully converted into PDF format.",
        "download_doc_pdf": "Download Converted PDF (.pdf)",
        
        # Common Messages & UI
        "no_file_warn": "Please upload a valid file prior to initiating the operation.",
        "processing": "Your document is being processed, please wait...",
        "error_general": "An unexpected technical error occurred during processing. Please verify that your file is neither corrupted nor password-protected, then retry.",
        "files_selected": "selected",
        "file_info": "Document Information",
        "clear_btn": "Reset Queue",
        "footer_text": "PDFstudio © 2026 • Secure & Professional Document Solutions",
    }
}


# ==========================================
# MINIMALIST PASTEL CSS INJECTION
# Soft pastel tones: Slate, Sage, Cream, Soft Rose
# ==========================================
def inject_custom_css():
    st.markdown("""
    <style>
    /* Google Fonts */
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@300;400;500;600;700&display=swap');
    
    html, body, [class*="css"] {
        font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif;
    }

    /* Main background */
    .stApp {
        background-color: #F8FAF9;
    }
    
    /* Header hero styling */
    .hero-container {
        background: linear-gradient(135deg, #EAF0F2 0%, #F5ECEB 50%, #E8EFE9 100%);
        border-radius: 18px;
        padding: 2.2rem 2.5rem;
        margin-bottom: 2rem;
        border: 1px solid rgba(136, 160, 168, 0.25);
        box-shadow: 0 4px 20px -2px rgba(108, 130, 157, 0.06);
    }
    
    .hero-badge {
        display: inline-block;
        background-color: #5C768D;
        color: #FFFFFF;
        font-size: 0.75rem;
        font-weight: 600;
        letter-spacing: 0.08em;
        text-transform: uppercase;
        padding: 0.35rem 0.85rem;
        border-radius: 9999px;
        margin-bottom: 0.75rem;
    }
    
    .hero-title {
        color: #2D3748;
        font-size: 2.2rem;
        font-weight: 700;
        margin: 0;
        letter-spacing: -0.02em;
    }
    
    .hero-tagline {
        color: #4A5568;
        font-size: 1.05rem;
        margin-top: 0.4rem;
        font-weight: 400;
    }

    /* Pastel Cards */
    .pastel-card {
        background: #FFFFFF;
        border-radius: 14px;
        padding: 1.5rem;
        margin-bottom: 1.5rem;
        border: 1px solid #E2E8F0;
        box-shadow: 0 4px 14px rgba(0, 0, 0, 0.03);
    }

    .pastel-card-title {
        color: #2D3748;
        font-size: 1.15rem;
        font-weight: 600;
        margin-bottom: 0.5rem;
        display: flex;
        align-items: center;
        gap: 0.5rem;
    }

    .pastel-card-desc {
        color: #718096;
        font-size: 0.9rem;
        margin-bottom: 1.2rem;
        line-height: 1.5;
    }

    /* Info Badges */
    .stat-badge {
        display: inline-flex;
        align-items: center;
        background: #F0F4F8;
        border: 1px solid #D9E2EC;
        padding: 0.4rem 0.8rem;
        border-radius: 8px;
        font-size: 0.85rem;
        color: #334E68;
        margin-right: 0.5rem;
        margin-top: 0.3rem;
    }

    .stat-badge strong {
        margin-left: 0.3rem;
        color: #102A43;
    }

    /* Tabs Styling */
    .stTabs [data-baseweb="tab-list"] {
        gap: 12px;
        background-color: #EDF2F7;
        padding: 6px;
        border-radius: 12px;
        border: 1px solid #E2E8F0;
    }

    .stTabs [data-baseweb="tab"] {
        height: 44px;
        border-radius: 8px;
        color: #4A5568;
        font-weight: 500;
        font-size: 0.95rem;
        padding: 0 20px;
        background-color: transparent;
        transition: all 0.2s ease;
    }

    .stTabs [aria-selected="true"] {
        background-color: #FFFFFF !important;
        color: #2D3748 !important;
        font-weight: 600 !important;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.06);
    }

    /* Primary Buttons */
    div.stButton > button:first-child {
        background-color: #5C768D;
        color: #FFFFFF;
        font-weight: 600;
        border-radius: 10px;
        border: none;
        padding: 0.65rem 1.6rem;
        transition: all 0.2s ease;
        box-shadow: 0 2px 6px rgba(92, 118, 141, 0.2);
    }

    div.stButton > button:first-child:hover {
        background-color: #4A6277;
        box-shadow: 0 4px 12px rgba(92, 118, 141, 0.35);
        color: #FFFFFF;
        transform: translateY(-1px);
    }

    /* Download Buttons */
    div.stDownloadButton > button:first-child {
        background-color: #6E8879 !important;
        color: #FFFFFF !important;
        font-weight: 600 !important;
        border-radius: 10px !important;
        border: none !important;
        padding: 0.65rem 1.6rem !important;
        box-shadow: 0 2px 6px rgba(110, 136, 121, 0.25) !important;
    }

    div.stDownloadButton > button:first-child:hover {
        background-color: #5B7365 !important;
        box-shadow: 0 4px 12px rgba(110, 136, 121, 0.4) !important;
        transform: translateY(-1px);
    }

    /* Custom File Uploader border */
    [data-testid="stFileUploadDropzone"] {
        background-color: #FAFCFC;
        border: 2px dashed #CBD5E0;
        border-radius: 12px;
        padding: 1.5rem;
        transition: border 0.2s ease;
    }
    [data-testid="stFileUploadDropzone"]:hover {
        border-color: #5C768D;
    }

    /* Sidebar Styling */
    section[data-testid="stSidebar"] {
        background-color: #F4F6F8;
        border-right: 1px solid #E2E8F0;
    }

    /* Footer */
    .app-footer {
        margin-top: 3.5rem;
        padding: 1.5rem 0;
        text-align: center;
        border-top: 1px solid #E2E8F0;
        color: #718096;
        font-size: 0.85rem;
    }
    </style>
    """, unsafe_allow_html=True)


# ==========================================
# HELPER CONVERSION UTILITIES
# ==========================================

def get_pdf_page_count(file_bytes: bytes) -> int:
    """Reads PDF page count safely using pypdf/PyPDF2."""
    try:
        reader = PdfReader(io.BytesIO(file_bytes))
        return len(reader.pages)
    except Exception:
        return 1


def convert_pdf_to_docx(pdf_bytes: bytes, start_page: int = 0, end_page: Optional[int] = None) -> bytes:
    """
    Converts a PDF byte stream to a Word (.docx) byte stream using pdf2docx.
    Guarantees cleanup of temporary files.
    """
    if not PDF2DOCX_AVAILABLE:
        raise RuntimeError("pdf2docx kütüphanesi ortamda yüklü değildir.")

    with tempfile.TemporaryDirectory() as tmp_dir:
        input_pdf_path = os.path.join(tmp_dir, "input.pdf")
        output_docx_path = os.path.join(tmp_dir, "output.docx")

        with open(input_pdf_path, "wb") as f:
            f.write(pdf_bytes)

        cv = DocxConverter(input_pdf_path)
        try:
            cv.convert(output_docx_path, start=start_page, end=end_page)
        finally:
            cv.close()

        with open(output_docx_path, "rb") as f:
            docx_bytes = f.read()

        return docx_bytes


def merge_pdf_files(pdf_bytes_list: List[bytes]) -> bytes:
    """
    Merges multiple PDF byte streams into a single PDF byte stream using pypdf / PyPDF2.
    """
    merger = PdfMerger()
    try:
        for pdf_b in pdf_bytes_list:
            merger.append(io.BytesIO(pdf_b))
        
        output_stream = io.BytesIO()
        merger.write(output_stream)
        output_stream.seek(0)
        return output_stream.getvalue()
    finally:
        merger.close()


def convert_images_to_pdf(image_files: List) -> bytes:
    """
    Combines one or multiple images (JPG, PNG) into a single high-quality PDF.
    Ensures safe RGBA/P to RGB conversion.
    """
    converted_images = []
    for img_file in image_files:
        img = Image.open(img_file)
        # Convert any transparent or palette images to RGB with white background
        if img.mode in ("RGBA", "LA", "P"):
            bg = Image.new("RGB", img.size, (255, 255, 255))
            if img.mode == "P":
                img = img.convert("RGBA")
            bg.paste(img, mask=img.split()[-1] if "A" in img.mode else None)
            converted_images.append(bg)
        elif img.mode != "RGB":
            converted_images.append(img.convert("RGB"))
        else:
            converted_images.append(img)

    if not converted_images:
        raise ValueError("Dönüştürülecek geçerli görsel bulunamadı.")

    output_stream = io.BytesIO()
    first_image = converted_images[0]
    first_image.save(
        output_stream,
        format="PDF",
        save_all=True,
        append_images=converted_images[1:] if len(converted_images) > 1 else [],
        resolution=100.0
    )
    output_stream.seek(0)
    return output_stream.getvalue()


def convert_docx_to_pdf_pure(docx_bytes: bytes) -> bytes:
    """
    Cross-platform Word (.docx) to PDF converter using python-docx and ReportLab.
    Runs reliably on Render, Linux, Windows and macOS without external OS dependencies.
    """
    if not WORD2PDF_AVAILABLE:
        raise RuntimeError("python-docx ve reportlab kütüphaneleri ortamda yüklü değildir.")

    doc = docx.Document(io.BytesIO(docx_bytes))
    output_stream = io.BytesIO()
    
    # Create ReportLab PDF document
    pdf_doc = SimpleDocTemplate(
        output_stream,
        pagesize=A4,
        rightMargin=40,
        leftMargin=40,
        topMargin=40,
        bottomMargin=40
    )
    
    styles = getSampleStyleSheet()
    normal_style = styles['Normal']
    normal_style.fontSize = 10
    normal_style.leading = 14
    normal_style.textColor = colors.HexColor("#2D3748")

    h1_style = ParagraphStyle(
        'DocxH1',
        parent=styles['Heading1'],
        fontSize=16,
        leading=20,
        textColor=colors.HexColor("#1A202C"),
        spaceAfter=8,
        spaceBefore=14
    )
    
    h2_style = ParagraphStyle(
        'DocxH2',
        parent=styles['Heading2'],
        fontSize=13,
        leading=17,
        textColor=colors.HexColor("#2D3748"),
        spaceAfter=6,
        spaceBefore=10
    )

    story = []

    # Process paragraphs
    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            story.append(Spacer(1, 6))
            continue
        
        # Escape XML entities for ReportLab Paragraph
        safe_text = (
            text.replace("&", "&amp;")
                .replace("<", "&lt;")
                .replace(">", "&gt;")
        )

        if para.style.name.startswith('Heading 1'):
            story.append(Paragraph(safe_text, h1_style))
        elif para.style.name.startswith('Heading 2'):
            story.append(Paragraph(safe_text, h2_style))
        else:
            story.append(Paragraph(safe_text, normal_style))
        
        story.append(Spacer(1, 4))

    # Process tables if any
    for table in doc.tables:
        table_data = []
        for row in table.rows:
            row_data = []
            for cell in row.cells:
                safe_cell = cell.text.strip().replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
                row_data.append(Paragraph(safe_cell, normal_style))
            table_data.append(row_data)
        
        if table_data:
            rl_table = Table(table_data)
            rl_table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor("#EDF2F7")),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.HexColor("#2D3748")),
                ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
                ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
                ('INNERGRID', (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E0")),
                ('BOX', (0, 0), (-1, -1), 1, colors.HexColor("#A0AEC0")),
                ('TOPPADDING', (0, 0), (-1, -1), 6),
                ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
            ]))
            story.append(rl_table)
            story.append(Spacer(1, 10))

    if not story:
        story.append(Paragraph("Belge içeriği boş görünüyor.", normal_style))

    pdf_doc.build(story)
    output_stream.seek(0)
    return output_stream.getvalue()


def format_bytes(size: int) -> str:
    """Formats file size into human-readable string."""
    for unit in ['B', 'KB', 'MB', 'GB']:
        if size < 1024.0:
            return f"{size:.1f} {unit}"
        size /= 1024.0
    return f"{size:.1f} TB"


# ==========================================
# MAIN APPLICATION INTERFACE
# ==========================================
def main():
    inject_custom_css()

    # Session State Initialization
    if "lang" not in st.session_state:
        st.session_state["lang"] = "tr"

    # ==========================================
    # SIDEBAR CONFIGURATION
    # ==========================================
    with st.sidebar:
        st.markdown(f"""
        <div style="text-align: center; padding: 1rem 0;">
            <div style="font-size: 2.2rem; margin-bottom: 0.2rem;">📄</div>
            <h2 style="color: #2D3748; margin: 0; font-weight: 700;">PDFstudio</h2>
            <p style="color: #718096; font-size: 0.85rem; margin-top: 0.2rem;">v1.2.0 • Pro Edition</p>
        </div>
        """, unsafe_allow_html=True)

        st.markdown("---")

        # Language Selector
        lang_choice = st.selectbox(
            "🌍 " + STRINGS[st.session_state["lang"]]["lang_select"],
            options=["tr", "en"],
            format_func=lambda x: "🇹🇷 Türkçe" if x == "tr" else "🇬🇧 English",
            index=0 if st.session_state["lang"] == "tr" else 1
        )
        st.session_state["lang"] = lang_choice
        T = STRINGS[st.session_state["lang"]]

        st.markdown("---")

        # Privacy and Security Assurance Card
        st.markdown(f"""
        <div class="pastel-card" style="padding: 1.1rem; background: #FFFFFF; border-radius: 10px;">
            <div style="font-weight: 600; font-size: 0.9rem; color: #2D3748; margin-bottom: 0.4rem;">
                🛡️ {T["privacy_title"]}
            </div>
            <div style="font-size: 0.8rem; color: #718096; line-height: 1.45;">
                {T["privacy_desc"]}
            </div>
        </div>
        """, unsafe_allow_html=True)

        # About Card
        st.markdown(f"""
        <div class="pastel-card" style="padding: 1.1rem; background: #FFFFFF; border-radius: 10px;">
            <div style="font-weight: 600; font-size: 0.9rem; color: #2D3748; margin-bottom: 0.4rem;">
                ℹ️ {T["about_title"]}
            </div>
            <div style="font-size: 0.8rem; color: #718096; line-height: 1.45;">
                {T["about_desc"]}
            </div>
        </div>
        """, unsafe_allow_html=True)

    T = STRINGS[st.session_state["lang"]]

    # ==========================================
    # HERO SECTION
    # ==========================================
    st.markdown(f"""
    <div class="hero-container">
        <span class="hero-badge">PDFstudio Platform</span>
        <h1 class="hero-title">{T["app_title"]}</h1>
        <div class="hero-tagline">{T["app_tagline"]}</div>
        <p style="color: #718096; font-size: 0.95rem; margin-top: 0.5rem; margin-bottom: 0;">{T["app_subtext"]}</p>
    </div>
    """, unsafe_allow_html=True)

    # ==========================================
    # NAVIGATION TABS
    # ==========================================
    tab1, tab2, tab3 = st.tabs([
        T["tab_pdf2docx"],
        T["tab_merge"],
        T["tab_to_pdf"]
    ])

    # ==========================================
    # TAB 1: PDF to Word (.docx)
    # ==========================================
    with tab1:
        st.markdown(f"""
        <div class="pastel-card">
            <div class="pastel-card-title">📄 {T["pdf2docx_title"]}</div>
            <div class="pastel-card-desc">{T["pdf2docx_desc"]}</div>
        </div>
        """, unsafe_allow_html=True)

        uploaded_pdf = st.file_uploader(
            T["upload_single_pdf"],
            type=["pdf"],
            key="pdf_to_docx_uploader"
        )

        if uploaded_pdf is not None:
            pdf_bytes = uploaded_pdf.getvalue()
            total_pages = get_pdf_page_count(pdf_bytes)
            file_size_str = format_bytes(len(pdf_bytes))

            # File Information Pill
            st.markdown(f"""
            <div style="margin-bottom: 1.2rem;">
                <span class="stat-badge">📄 <strong>{uploaded_pdf.name}</strong></span>
                <span class="stat-badge">📏 {T["file_size"]}: <strong>{file_size_str}</strong></span>
                <span class="stat-badge">📑 {T["total_pages"]}: <strong>{total_pages}</strong></span>
            </div>
            """, unsafe_allow_html=True)

            # Page Range Configuration
            range_mode = st.radio(
                T["page_range_label"],
                options=["all", "custom"],
                format_func=lambda x: T["all_pages"] if x == "all" else T["custom_range"],
                horizontal=True
            )

            start_page_val = 0
            end_page_val = None

            if range_mode == "custom":
                col_p1, col_p2 = st.columns(2)
                with col_p1:
                    start_input = st.number_input(T["start_page"], min_value=1, max_value=total_pages, value=1)
                with col_p2:
                    end_input = st.number_input(T["end_page"], min_value=start_input, max_value=total_pages, value=min(total_pages, 5))
                start_page_val = int(start_input) - 1
                end_page_val = int(end_input)

            if st.button(f"🚀 {T['convert_btn']}", key="btn_convert_pdf2docx", use_container_width=True):
                with st.spinner(T["processing"]):
                    try:
                        docx_result = convert_pdf_to_docx(pdf_bytes, start_page=start_page_val, end_page=end_page_val)
                        base_name = os.path.splitext(uploaded_pdf.name)[0]
                        download_name = f"{base_name}.docx"

                        st.success(f"✅ {T['conversion_success']}")
                        st.download_button(
                            label=f"📥 {T['download_word']} ({download_name})",
                            data=docx_result,
                            file_name=download_name,
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            use_container_width=True
                        )
                    except Exception as ex:
                        st.error(f"❌ {T['error_general']}")
                        with st.expander("Teknik Hata Detayı / Error Details"):
                            st.write(str(ex))

    # ==========================================
    # TAB 2: MERGE MULTIPLE PDFs
    # ==========================================
    with tab2:
        st.markdown(f"""
        <div class="pastel-card">
            <div class="pastel-card-title">📑 {T["merge_title"]}</div>
            <div class="pastel-card-desc">{T["merge_desc"]}</div>
        </div>
        """, unsafe_allow_html=True)

        uploaded_pdfs = st.file_uploader(
            T["upload_multiple_pdf"],
            type=["pdf"],
            accept_multiple_files=True,
            key="merge_pdf_uploader"
        )

        if uploaded_pdfs:
            file_count = len(uploaded_pdfs)
            st.markdown(f"**{T['merge_file_list']} ({file_count} {T['files_selected']}):**")

            # Display uploaded files queue
            total_merge_pages = 0
            for idx, pfile in enumerate(uploaded_pdfs, start=1):
                p_bytes = pfile.getvalue()
                p_pages = get_pdf_page_count(p_bytes)
                total_merge_pages += p_pages
                st.markdown(f"""
                <div style="background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 8px; padding: 0.6rem 1rem; margin-bottom: 0.4rem; display: flex; justify-content: space-between; align-items: center;">
                    <div>
                        <span style="font-weight: 600; color: #5C768D; margin-right: 0.6rem;">#{idx}</span>
                        <span style="color: #2D3748; font-weight: 500;">{pfile.name}</span>
                    </div>
                    <div>
                        <span class="stat-badge">{T["file_size"]}: <strong>{format_bytes(len(p_bytes))}</strong></span>
                        <span class="stat-badge">{T["total_pages"]}: <strong>{p_pages}</strong></span>
                    </div>
                </div>
                """, unsafe_allow_html=True)

            if file_count < 2:
                st.info(f"ℹ️ {T['min_two_files']}")
            else:
                if st.button(f"🔗 {T['merge_btn']} ({file_count} Dosya)", key="btn_merge_pdf", use_container_width=True):
                    with st.spinner(T["processing"]):
                        try:
                            pdf_bytes_list = [f.getvalue() for f in uploaded_pdfs]
                            merged_pdf_bytes = merge_pdf_files(pdf_bytes_list)
                            out_name = "PDFstudio_Birlestirilmis_Belge.pdf" if st.session_state["lang"] == "tr" else "PDFstudio_Merged_Document.pdf"

                            st.success(f"✅ {T['merge_success'].format(count=file_count)}")
                            st.download_button(
                                label=f"📥 {T['download_merged']} ({format_bytes(len(merged_pdf_bytes))})",
                                data=merged_pdf_bytes,
                                file_name=out_name,
                                mime="application/pdf",
                                use_container_width=True
                            )
                        except Exception as ex:
                            st.error(f"❌ {T['error_general']}")
                            with st.expander("Teknik Hata Detayı / Error Details"):
                                st.write(str(ex))

    # ==========================================
    # TAB 3: CONVERT TO PDF (Images / Word)
    # ==========================================
    with tab3:
        st.markdown(f"""
        <div class="pastel-card">
            <div class="pastel-card-title">🔄 {T["to_pdf_title"]}</div>
            <div class="pastel-card-desc">{T["to_pdf_desc"]}</div>
        </div>
        """, unsafe_allow_html=True)

        source_format = st.radio(
            T["select_source_format"],
            options=["images", "word"],
            format_func=lambda x: T["format_images"] if x == "images" else T["format_word"],
            horizontal=True
        )

        # ------------------------------------------
        # Sub-mode A: Images to PDF
        # ------------------------------------------
        if source_format == "images":
            uploaded_images = st.file_uploader(
                T["img_upload_label"],
                type=["jpg", "jpeg", "png"],
                accept_multiple_files=True,
                key="images_to_pdf_uploader"
            )

            if uploaded_images:
                img_count = len(uploaded_images)
                st.markdown(f"**{T['image_list']} ({img_count} {T['files_selected']}):**")

                # Preview thumbnails in responsive columns
                preview_cols = st.columns(min(img_count, 4))
                for idx, img_file in enumerate(uploaded_images):
                    with preview_cols[idx % 4]:
                        try:
                            image_obj = Image.open(img_file)
                            st.image(image_obj, caption=f"#{idx+1} {img_file.name}", use_container_width=True)
                        except Exception:
                            st.write(f"#{idx+1} {img_file.name}")

                if st.button(f"🖼️ {T['img_to_pdf_btn']} ({img_count} Görsel)", key="btn_img2pdf", use_container_width=True):
                    with st.spinner(T["processing"]):
                        try:
                            pdf_result = convert_images_to_pdf(uploaded_images)
                            out_img_pdf = "PDFstudio_Gorseller.pdf" if st.session_state["lang"] == "tr" else "PDFstudio_Images.pdf"

                            st.success(f"✅ {T['img_success'].format(count=img_count)}")
                            st.download_button(
                                label=f"📥 {T['download_img_pdf']} ({format_bytes(len(pdf_result))})",
                                data=pdf_result,
                                file_name=out_img_pdf,
                                mime="application/pdf",
                                use_container_width=True
                            )
                        except Exception as ex:
                            st.error(f"❌ {T['error_general']}")
                            with st.expander("Teknik Hata Detayı / Error Details"):
                                st.write(str(ex))

        # ------------------------------------------
        # Sub-mode B: Word to PDF
        # ------------------------------------------
        else:
            uploaded_docx = st.file_uploader(
                T["word_upload_label"],
                type=["docx"],
                key="word_to_pdf_uploader"
            )

            if uploaded_docx is not None:
                docx_raw_bytes = uploaded_docx.getvalue()
                st.markdown(f"""
                <div style="margin-bottom: 1.2rem;">
                    <span class="stat-badge">📝 <strong>{uploaded_docx.name}</strong></span>
                    <span class="stat-badge">📏 {T["file_size"]}: <strong>{format_bytes(len(docx_raw_bytes))}</strong></span>
                </div>
                """, unsafe_allow_html=True)

                if st.button(f"🚀 {T['word_to_pdf_btn']}", key="btn_docx2pdf", use_container_width=True):
                    with st.spinner(T["processing"]):
                        try:
                            pdf_from_word = convert_docx_to_pdf_pure(docx_raw_bytes)
                            base_word_name = os.path.splitext(uploaded_docx.name)[0]
                            out_word_pdf = f"{base_word_name}.pdf"

                            st.success(f"✅ {T['word_success']}")
                            st.download_button(
                                label=f"📥 {T['download_doc_pdf']} ({format_bytes(len(pdf_from_word))})",
                                data=pdf_from_word,
                                file_name=out_word_pdf,
                                mime="application/pdf",
                                use_container_width=True
                            )
                        except Exception as ex:
                            st.error(f"❌ {T['error_general']}")
                            with st.expander("Teknik Hata Detayı / Error Details"):
                                st.write(str(ex))

    # ==========================================
    # FOOTER
    # ==========================================
    st.markdown(f"""
    <div class="app-footer">
        {T["footer_text"]}
    </div>
    """, unsafe_allow_html=True)


if __name__ == "__main__":
    main()


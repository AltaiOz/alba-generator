import streamlit as st
from docx import Document
from docx.shared import RGBColor, Pt, Cm, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from pptx import Presentation
from pptx.util import Inches, Pt, Cm
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor as PPTX_RGB
from pptx.enum.shapes import MSO_SHAPE
import plotly.express as px
import pandas as pd
import io
import os
import json
import copy
import requests
import base64
from datetime import datetime
st.set_page_config(page_title="ALBA Generator Pro", layout="wide", page_icon="🧬")

# ==========================================
# STREAMLIT CONFIG (İLK ÇAĞIRI OLMALI)
# ==========================================
st.set_page_config(
    page_title="ALBA Generator Pro",
    layout="wide",
    page_icon="🧬",
    initial_sidebar_state="expanded"
)

# ==========================================
# YOL VE YAPILANDIRMA
# ==========================================
BASE_DIR = os.path.expanduser("~/Desktop/Projeler/ALBA_Generator")
TEMPLATE_DIR = os.path.join(BASE_DIR, "templates")
DATA_DIR = os.path.join(BASE_DIR, "data")
SAVE_DIR = os.path.join(BASE_DIR, "saves")
UPLOAD_DIR = os.path.join(BASE_DIR, "uploads")
LOGO_PATHS = [
    os.path.expanduser("~/Desktop/Projeler/Alba sonn.png"),
    os.path.expanduser("~/Desktop/projeler/Alba sonn.png")
]

for d in [TEMPLATE_DIR, DATA_DIR, SAVE_DIR, UPLOAD_DIR]:
    os.makedirs(d, exist_ok=True)

LOGO_PATH = next((p for p in LOGO_PATHS if os.path.exists(p)), None)

# ==========================================
# 🎯 OTOMATİK PLOTLY CHART KEY YÖNETİMİ
# ==========================================
def safe_plotly_chart(fig, context="default", use_container_width=True, **kwargs):
    """
    Her plotly_chart çağrısı için otomatik benzersiz key üreten helper.
    
    Args:
        fig: Plotly figure objesi
        context: "edit", "preview", "export" gibi context adı (aynı fig farklı context'lerde farklı key alır)
        use_container_width: Genişlik kullanımı
        **kwargs: st.plotly_chart'a geçilecek diğer parametreler
    """
    # Session state'te counter başlat (ilk çağrıda)
    if '_plotly_counter' not in st.session_state:
        st.session_state._plotly_counter = {}
    
    # Bu context için counter'ı artır
    if context not in st.session_state._plotly_counter:
        st.session_state._plotly_counter[context] = 0
    st.session_state._plotly_counter[context] += 1
    
    # Benzersiz key üret
    unique_key = f"plotly_{context}_{st.session_state._plotly_counter[context]}"
    
    # Streamlit'e gönder
    st.plotly_chart(
        fig, 
        use_container_width=use_container_width, 
        key=unique_key,
        **kwargs
    )

def reset_plotly_counters():
    """Sayaçları sıfırla (her render başında çağrılır)"""
    st.session_state._plotly_counter = {}

# Her render başında sayaçları sıfırla (tutarlı key'ler için)
reset_plotly_counters()

# ==========================================
# ŞABLON YÖNETİMİ
# ==========================================
def load_local_templates():
    templates = {}
    if os.path.exists(TEMPLATE_DIR):
        for file in os.listdir(TEMPLATE_DIR):
            if file.endswith(".json"):
                try:
                    with open(os.path.join(TEMPLATE_DIR, file), 'r', encoding='utf-8') as f:
                        templates[file.replace('.json', '')] = json.load(f)
                except Exception as e:
                    st.warning(f"⚠️ {file} yüklenemedi: {e}")
    return templates

def load_github_template(url):
    try:
        response = requests.get(url)
        response.raise_for_status()
        return response.json()
    except Exception as e:
        st.error(f"GitHub şablonu yüklenemedi: {e}")
        return None

def apply_template(template_data):
    if not template_data:
        return
    if 'style' in template_data:
        style = template_data['style']
        st.session_state.primary_color = style.get('primary_color', '#0B2B3C')
        st.session_state.secondary_color = style.get('secondary_color', '#0E7C7B')
        st.session_state.accent_color = style.get('accent_color', '#4ECDC4')
        st.session_state.text_color = style.get('text_color', '#1B2730')
        st.session_state.title_font = style.get('title_font', 'Cambria')
        st.session_state.body_font = style.get('body_font', 'Calibri')
    
    if 'sections' in template_data:
        st.session_state.sections = copy.deepcopy(template_data['sections'])
    
    if 'tables' in template_data:
        tables = template_data['tables']
        st.session_state.financial_tables = []
        for tbl in tables.get('fixed', []):
            data = {}
            for i, col in enumerate(tbl['columns']):
                if 'placeholder_rows' in tbl:
                    data[col] = [row[i] for row in tbl['placeholder_rows']]
                else:
                    data[col] = [""] * tbl['rows']
            st.session_state.financial_tables.append({
                "name": tbl['name'], "data": data, "type": "sabit"
            })
        for tbl in tables.get('flexible', []):
            data = {col: [""] * tbl['rows'] for col in tbl['columns']}
            st.session_state.financial_tables.append({
                "name": tbl['name'], "data": data, "type": "esnek"
            })
    
    if 'charts' in template_data:
        st.session_state.charts = []
        for ch in template_data['charts']:
            st.session_state.charts.append({
                "type": ch['type'], "title": ch['name'],
                "data": ch['data'],
                "x_label": ch.get('x_label', ''),
                "y_label": ch.get('y_label', '')
            })

# ==========================================
# EXCEL YÜKLEME
# ==========================================
def process_excel_upload(uploaded_file):
    try:
        df = pd.read_excel(uploaded_file)
        table_name = uploaded_file.name.replace('.xlsx', '').replace('.xls', '')
        data = df.to_dict('list')
        st.session_state.financial_tables.append({
            "name": table_name, "data": data, "type": "excel"
        })
        st.success(f"✅ '{table_name}' tablosu Excel'den yüklendi!")
        return True
    except Exception as e:
        st.error(f"Excel yüklenemedi: {e}")
        return False

# ==========================================
# HAZIR MODÜLLER
# ==========================================
def load_ngs_module():
    st.session_state.sections = [
        {"type": "Başlık", "title": "NGS DİSTRİBÜTÖRLÜK MODELİ", "content": ""},
        {"type": "Metin", "title": "Vizyon", "content": "Türkiye'de NGS ekosisteminin 4 temel bileşenini tek çatı altında birleştirmek."},
        {"type": "Alt Başlık", "title": "Hedef Pazar", "content": "Kamu Hastaneleri (Yüksek), Üniversite Hastaneleri (Yüksek), Özel Sektör (Düşük)."},
        {"type": "Metin", "title": "Finansal Özet", "content": "Kurulum: 250K-570K USD | Yıllık OPEX: 500K-985K USD | Yıl 1 Hedef: 8.9M USD"}
    ]
    st.success("✅ NGS Modülü Yüklendi!")

def load_public_health_module():
    st.session_state.sections.extend([
        {"type": "Başlık", "title": "KAMU SAĞLIĞI TARAMA PROGRAMLARI", "content": ""},
        {"type": "Metin", "title": "Öncelik 1: Taşıyıcı Tarama", "content": "İsrail ECSP modeli. 600K çift/yıl. Pazar: 120-240M USD."},
        {"type": "Metin", "title": "Öncelik 2: Kardiyovasküler Genetik", "content": "40 yaş altı MI ve aile taraması. Pazar: 50-100M USD."},
        {"type": "Metin", "title": "Öncelik 3: Multi-Cancer (MCED)", "content": "Liquid biopsy ile 50+ kanser türü erken tanı."}
    ])
    st.success("✅ Kamu Sağlığı Modülü Yüklendi!")

# ==========================================
# DURUM YÖNETİMİ
# ==========================================
def init_state():
    defaults = {
        'sections': [], 'financial_tables': [], 'charts': [],
        'primary_color': "#0B2B3C", 'secondary_color': "#0E7C7B",
        'accent_color': "#4ECDC4", 'text_color': "#1B2730",
        'title_font': "Cambria", 'body_font': "Calibri",
        'history': [], 'report_title': "Araştırma Raporu",
        'author_name': "ALBA İş Geliştirme"
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v

def push_history():
    snapshot = {
        'sections': copy.deepcopy(st.session_state.sections),
        'financial_tables': copy.deepcopy(st.session_state.financial_tables),
        'charts': copy.deepcopy(st.session_state.charts)
    }
    st.session_state.history.append(snapshot)
    if len(st.session_state.history) > 15:
        st.session_state.history.pop(0)

def undo_action():
    if st.session_state.history:
        last_state = st.session_state.history.pop()
        st.session_state.sections = last_state['sections']
        st.session_state.financial_tables = last_state['financial_tables']
        st.session_state.charts = last_state['charts']
        st.success("↩️ Son işlem geri alındı!")
        st.rerun()
    else:
        st.warning("Geri alınacak işlem yok.")

def reset_all():
    st.session_state.sections = []
    st.session_state.financial_tables = []
    st.session_state.charts = []
    st.session_state.history = []
    st.success("🗑️ Tüm içerik sıfırlandı!")
    st.rerun()

# ==========================================
# KAYDET / YÜKLE
# ==========================================
def save_project(project_name):
    if not project_name:
        st.error("Proje adı boş olamaz!")
        return
    data = {
        'sections': st.session_state.sections,
        'financial_tables': st.session_state.financial_tables,
        'charts': st.session_state.charts,
        'report_title': st.session_state.report_title,
        'author_name': st.session_state.author_name,
        'style': {
            'primary_color': st.session_state.primary_color,
            'secondary_color': st.session_state.secondary_color,
            'accent_color': st.session_state.accent_color,
            'text_color': st.session_state.text_color,
            'title_font': st.session_state.title_font,
            'body_font': st.session_state.body_font
        }
    }
    filepath = os.path.join(SAVE_DIR, f"{project_name}.json")
    with open(filepath, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    st.success(f"💾 Proje '{project_name}' olarak kaydedildi!")

def load_project(filepath):
    with open(filepath, 'r', encoding='utf-8') as f:
        data = json.load(f)
    st.session_state.sections = data.get('sections', [])
    st.session_state.financial_tables = data.get('financial_tables', [])
    st.session_state.charts = data.get('charts', [])
    st.session_state.report_title = data.get('report_title', "Araştırma Raporu")
    st.session_state.author_name = data.get('author_name', "ALBA İş Geliştirme")
    if 'style' in data:
        style = data['style']
        st.session_state.primary_color = style.get('primary_color', '#0B2B3C')
        st.session_state.secondary_color = style.get('secondary_color', '#0E7C7B')
        st.session_state.accent_color = style.get('accent_color', '#4ECDC4')
        st.session_state.text_color = style.get('text_color', '#1B2730')
        st.session_state.title_font = style.get('title_font', 'Cambria')
        st.session_state.body_font = style.get('body_font', 'Calibri')
    st.success(f"📂 Proje yüklendi!")
    st.rerun()

# ==========================================
# WORD OLUŞTURUCU (GELİŞMİŞ TASARIM)
# ==========================================
def hex_to_rgb(hex_color):
    hex_color = hex_color.lstrip('#')
    return RGBColor(int(hex_color[0:2], 16), int(hex_color[2:4], 16), int(hex_color[4:6], 16))

def set_cell_shading(cell, color_hex):
    shading_elm = OxmlElement('w:shd')
    shading_elm.set(qn('w:fill'), color_hex.lstrip('#'))
    shading_elm.set(qn('w:val'), 'clear')
    cell._tc.get_or_add_tcPr().append(shading_elm)

def generate_word_docx():
    doc = Document()
    style = doc.styles['Normal']
    style.font.name = st.session_state.body_font
    style.font.size = Pt(11)
    style.font.color.rgb = hex_to_rgb(st.session_state.text_color)
    
    if LOGO_PATH and os.path.exists(LOGO_PATH):
        logo_para = doc.add_paragraph()
        logo_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = logo_para.add_run()
        run.add_picture(LOGO_PATH, width=Inches(2.5))
        doc.add_paragraph()
    
    title = doc.add_heading("ALBA İŞ GELİŞTİRME", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in title.runs:
        run.font.color.rgb = hex_to_rgb(st.session_state.primary_color)
        run.font.name = st.session_state.title_font
        run.font.size = Pt(32)
    
    subtitle = doc.add_paragraph(st.session_state.report_title)
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = subtitle.runs[0]
    run.font.size = Pt(18)
    run.font.color.rgb = hex_to_rgb(st.session_state.secondary_color)
    run.font.italic = True
    
    meta = doc.add_paragraph(f"{datetime.now().strftime('%B %Y')}\n{st.session_state.author_name}")
    meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in meta.runs:
        run.font.size = Pt(12)
        run.font.color.rgb = hex_to_rgb('#6B7B82')
    
    doc.add_page_break()
    
    toc_heading = doc.add_heading("İÇİNDEKİLER", level=1)
    for run in toc_heading.runs:
        run.font.color.rgb = hex_to_rgb(st.session_state.primary_color)
    
    for i, sec in enumerate(st.session_state.sections, 1):
        p = doc.add_paragraph(f"{i}. {sec['title']}", style='List Number')
    
    doc.add_page_break()
    
    for sec in st.session_state.sections:
        if sec['type'] == "Başlık":
            h = doc.add_heading(sec['title'], level=1)
            for run in h.runs:
                run.font.color.rgb = hex_to_rgb(st.session_state.primary_color)
        elif sec['type'] == "Alt Başlık":
            h = doc.add_heading(sec['title'], level=2)
            for run in h.runs:
                run.font.color.rgb = hex_to_rgb(st.session_state.secondary_color)
        elif sec['type'] == "Madde İşareti":
            doc.add_paragraph(f"• {sec['title']}: {sec['content']}", style='List Bullet')
        else:
            h = doc.add_heading(sec['title'], level=3)
            if sec['content']:
                doc.add_paragraph(sec['content'])
    
    if st.session_state.financial_tables:
        doc.add_page_break()
        doc.add_heading("TABLOLAR", level=1)
        for tbl in st.session_state.financial_tables:
            doc.add_heading(tbl['name'], level=2)
            df = pd.DataFrame(tbl['data'])
            table = doc.add_table(rows=df.shape[0]+1, cols=df.shape[1], style='Table Grid')
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            for i, col in enumerate(df.columns):
                cell = table.rows[0].cells[i]
                cell.text = col
                set_cell_shading(cell, st.session_state.primary_color)
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.font.bold = True
                        run.font.color.rgb = RGBColor(255, 255, 255)
            for i, row in df.iterrows():
                for j, val in enumerate(row):
                    cell = table.rows[i+1].cells[j]
                    cell.text = str(val) if pd.notna(val) else ""
                    if i % 2 == 0:
                        set_cell_shading(cell, '#F7F8F9')
    
    section = doc.sections[0]
    footer = section.footer
    footer_para = footer.paragraphs[0]
    footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = footer_para.add_run(f"ALBA İş Geliştirme | {st.session_state.report_title} | Gizli")
    run.font.size = Pt(8)
    run.font.color.rgb = hex_to_rgb('#6B7B82')
    run.font.italic = True
    
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

# ==========================================
# POWERPOINT OLUŞTURUCU
# ==========================================
def generate_pptx():
    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)
    
    primary = PPTX_RGB(int(st.session_state.primary_color[1:3], 16),
                       int(st.session_state.primary_color[3:5], 16),
                       int(st.session_state.primary_color[5:7], 16))
    secondary = PPTX_RGB(int(st.session_state.secondary_color[1:3], 16),
                         int(st.session_state.secondary_color[3:5], 16),
                         int(st.session_state.secondary_color[5:7], 16))
    white = PPTX_RGB(255, 255, 255)
    
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = primary
    
    if LOGO_PATH and os.path.exists(LOGO_PATH):
        slide.shapes.add_picture(LOGO_PATH, Inches(0.8), Inches(0.5), height=Inches(1.2))
    
    txBox = slide.shapes.add_textbox(Inches(0.8), Inches(2.0), Inches(11), Inches(1))
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    p.text = "ALBA İŞ GELİŞTİRME"
    p.font.size = Pt(44)
    p.font.bold = True
    p.font.color.rgb = white
    
    txBox = slide.shapes.add_textbox(Inches(0.8), Inches(3.2), Inches(11), Inches(1.5))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = st.session_state.report_title
    p.font.size = Pt(28)
    p.font.color.rgb = PPTX_RGB(201, 221, 224)
    p.font.italic = True
    
    for sec in st.session_state.sections:
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        background = slide.background
        fill = background.fill
        fill.solid()
        fill.fore_color.rgb = PPTX_RGB(255, 255, 255)
        
        txBox = slide.shapes.add_textbox(Inches(0.6), Inches(0.7), Inches(11.5), Inches(0.8))
        tf = txBox.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = sec['title']
        p.font.size = Pt(32)
        p.font.bold = True
        p.font.color.rgb = primary
        
        if sec['content']:
            txBox = slide.shapes.add_textbox(Inches(0.6), Inches(1.6), Inches(11.5), Inches(5.5))
            tf = txBox.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = sec['content']
            p.font.size = Pt(16)
            p.font.color.rgb = PPTX_RGB(27, 39, 48)
            p.line_spacing = Pt(22)
    
    for tbl in st.session_state.financial_tables:
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        background = slide.background
        fill = background.fill
        fill.solid()
        fill.fore_color.rgb = PPTX_RGB(255, 255, 255)
        
        txBox = slide.shapes.add_textbox(Inches(0.6), Inches(0.4), Inches(11.5), Inches(0.7))
        tf = txBox.text_frame
        p = tf.paragraphs[0]
        p.text = tbl['name']
        p.font.size = Pt(28)
        p.font.bold = True
        p.font.color.rgb = primary
        
        df = pd.DataFrame(tbl['data'])
        rows, cols = df.shape
        table_shape = slide.shapes.add_table(rows+1, cols, Inches(0.6), Inches(1.3), Inches(12), Inches(0.5 * rows))
        table = table_shape.table
        
        for i, col_name in enumerate(df.columns):
            cell = table.cell(0, i)
            cell.text = col_name
            cell.fill.solid()
            cell.fill.fore_color.rgb = primary
            for paragraph in cell.text_frame.paragraphs:
                for run in paragraph.runs:
                    run.font.bold = True
                    run.font.color.rgb = white
        
        for i, row in df.iterrows():
            for j, val in enumerate(row):
                cell = table.cell(i+1, j)
                cell.text = str(val) if pd.notna(val) else ""
                if i % 2 == 0:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = PPTX_RGB(247, 248, 249)
    
    buffer = io.BytesIO()
    prs.save(buffer)
    buffer.seek(0)
    return buffer

# ==========================================
# STREAMLIT ARAYÜZÜ BAŞLAR
# ==========================================
init_state()

# --- SOL PANEL ---
with st.sidebar:
    st.title("🧬 ALBA Generator Pro")
    if LOGO_PATH:
        st.image(LOGO_PATH, width=150)
    
    st.markdown("---")
    st.subheader("📦 Şablonlar")
    
    local_templates = load_local_templates()
    if local_templates:
        selected_local = st.selectbox("Yerel Şablon", list(local_templates.keys()))
        if st.button("Yerel Şablonu Uygula", use_container_width=True):
            push_history()
            apply_template(local_templates[selected_local])
            st.success(f"✅ '{selected_local}' şablonu uygulandı!")
            st.rerun()
    
    st.markdown("**GitHub'dan Yükle:**")
    github_url = st.text_input("Raw JSON URL", placeholder="https://raw.githubusercontent.com/...")
    if st.button("GitHub'dan Çek", use_container_width=True):
        tpl = load_github_template(github_url)
        if tpl:
            push_history()
            apply_template(tpl)
            with open(os.path.join(TEMPLATE_DIR, "github_imported.json"), 'w', encoding='utf-8') as f:
                json.dump(tpl, f, ensure_ascii=False, indent=2)
            st.success("✅ GitHub şablonu uygulandı ve kaydedildi!")
            st.rerun()
    
    st.markdown("---")
    st.subheader("📚 Hazır Modüller")
    if st.button("NGS Modelini Yükle", use_container_width=True):
        push_history()
        load_ngs_module()
        st.rerun()
    if st.button("Kamu Sağlığını Yükle", use_container_width=True):
        push_history()
        load_public_health_module()
        st.rerun()
    
    st.markdown("---")
    st.subheader("📊 Excel Yükle")
    uploaded_file = st.file_uploader("Excel dosyası seçin", type=['xlsx', 'xls'])
    if uploaded_file and st.button("Excel'i Tabloya Dönüştür"):
        push_history()
        process_excel_upload(uploaded_file)
        st.rerun()
    
    st.markdown("---")
    st.subheader("📂 Proje Yönetimi")
    proj_name = st.text_input("Proje Adı", "yeni_rapor")
    if st.button("💾 Projeyi Kaydet", use_container_width=True):
        save_project(proj_name)
        
    saved_files = [f for f in os.listdir(SAVE_DIR) if f.endswith('.json')]
    if saved_files:
        selected_file = st.selectbox("Kayıtlı Projeler", saved_files)
        if st.button("📂 Projeyi Yükle", use_container_width=True):
            load_project(os.path.join(SAVE_DIR, selected_file))
    
    st.markdown("---")
    st.subheader("⚙️ Aksiyonlar")
    col_u, col_r = st.columns(2)
    with col_u:
        if st.button("↩️ Geri Al", use_container_width=True):
            undo_action()
    with col_r:
        if st.button("🗑️ Sıfırla", use_container_width=True):
            if st.checkbox("Emin misiniz?", key="confirm_reset"):
                reset_all()
    
    st.markdown("---")
    st.subheader("🎨 Tema & Bilgiler")
    st.session_state.primary_color = st.color_picker("Ana Renk", st.session_state.primary_color)
    st.session_state.secondary_color = st.color_picker("İkincil Renk", st.session_state.secondary_color)
    st.session_state.accent_color = st.color_picker("Vurgu Rengi", st.session_state.accent_color)
    st.session_state.text_color = st.color_picker("Metin Rengi", st.session_state.text_color)
    
    st.session_state.report_title = st.text_input("Rapor Başlığı", st.session_state.report_title)
    st.session_state.author_name = st.text_input("Yazar / Kurum", st.session_state.author_name)

# --- ANA PANEL ---
st.title("🧬 ALBA Generator Pro")
st.markdown("**Genel Araştırma Raporu Oluşturucu** — Otomatik Plotly Yönetimi Aktif")

tab1, tab2, tab3, tab4, tab5 = st.tabs(["📝 İçerik", "📊 Tablolar", "📈 Grafikler", "👁️ Önizleme", "💾 Dışa Aktar"])

# TAB 1: İÇERİK
with tab1:
    st.header("Bölüm Yönetimi")
    col1, col2 = st.columns([2, 1])
    with col1:
        new_type = st.selectbox("Bölüm Tipi", ["Başlık", "Alt Başlık", "Metin", "Madde İşareti"])
        new_title = st.text_input("Başlık")
        new_content = st.text_area("İçerik", height=100)
    with col2:
        st.write("")
        st.write("")
        if st.button("➕ Ekle", type="primary", use_container_width=True):
            push_history()
            st.session_state.sections.append({
                "type": new_type, "title": new_title, "content": new_content
            })
            st.rerun()
    
    st.markdown("---")
    st.subheader("Ekli Bölümler")
    for i, sec in enumerate(st.session_state.sections):
        with st.expander(f"{sec['type']}: {sec['title']}", expanded=False):
            st.write(sec['content'])
            if st.button(f"🗑️ Sil ({i})", key=f"del_{i}"):
                push_history()
                st.session_state.sections.pop(i)
                st.rerun()

# TAB 2: TABLOLAR
with tab2:
    st.header("Tablo Yönetimi")
    if st.button("➕ Yeni Esnek Tablo Ekle"):
        push_history()
        st.session_state.financial_tables.append({
            "name": "Yeni Tablo",
            "data": {"Sütun 1": [""], "Sütun 2": [""]},
            "type": "esnek"
        })
        st.rerun()
    
    for i, tbl in enumerate(st.session_state.financial_tables):
        with st.expander(f"{tbl['name']} ({tbl['type']})", expanded=True):
            df = pd.DataFrame(tbl['data'])
            edited = st.data_editor(df, key=f"tbl_{i}", use_container_width=True)
            tbl['data'] = edited.to_dict('list')
            tbl['name'] = st.text_input("Tablo Adı", tbl['name'], key=f"tname_{i}")
            if st.button(f"🗑️ Tabloyu Sil ({i})", key=f"del_tbl_{i}"):
                push_history()
                st.session_state.financial_tables.pop(i)
                st.rerun()

# TAB 3: GRAFİKLER - safe_plotly_chart kullanılıyor
with tab3:
    st.header("Grafik Yönetimi")
    if st.button("➕ Yeni Grafik Ekle"):
        push_history()
        st.session_state.charts.append({
            "type": "Çubuk", "title": "Yeni Grafik",
            "data": {"X": ["2025", "2026"], "Y": [10, 20]},
            "x_label": "X Ekseni", "y_label": "Y Ekseni"
        })
        st.rerun()
    
    for i, ch in enumerate(st.session_state.charts):
        with st.expander(ch['title'], expanded=True):
            ch['title'] = st.text_input("Grafik Başlığı", ch['title'], key=f"chtitle_{i}")
            ch['type'] = st.selectbox("Tip", ["Çubuk", "Çizgi", "Pasta", "Alan"], key=f"chtype_{i}")
            ch['x_label'] = st.text_input("X Ekseni Etiketi", ch['x_label'], key=f"chxlabel_{i}")
            ch['y_label'] = st.text_input("Y Ekseni Etiketi", ch['y_label'], key=f"chylabel_{i}")
            
            df = pd.DataFrame(ch['data'])
            edited = st.data_editor(df, key=f"ch_{i}", use_container_width=True)
            ch['data'] = edited.to_dict('list')
            
            if ch['type'] == "Çubuk":
                fig = px.bar(edited, x=edited.columns[0], y=edited.columns[1], title=ch['title'])
            elif ch['type'] == "Çizgi":
                fig = px.line(edited, x=edited.columns[0], y=edited.columns[1], title=ch['title'])
            elif ch['type'] == "Pasta":
                fig = px.pie(edited, values=edited.columns[1], names=edited.columns[0], title=ch['title'])
            else:
                fig = px.area(edited, x=edited.columns[0], y=edited.columns[1], title=ch['title'])
            
            # 🎯 OTOMATİK KEY: context="edit" ile benzersiz key üretilir
            safe_plotly_chart(fig, context="edit")
            
            if st.button(f"🗑️ Grafiği Sil ({i})", key=f"del_ch_{i}"):
                push_history()
                st.session_state.charts.pop(i)
                st.rerun()

# TAB 4: ÖNİZLEME - safe_plotly_chart kullanılıyor
with tab4:
    st.header("👁️ Detaylı Önizleme")
    st.subheader("📄 Word Önizleme")
    st.markdown(f"""
    <div style='background: linear-gradient(135deg, {st.session_state.primary_color} 0%, {st.session_state.secondary_color} 100%); 
                padding: 30px; border-radius: 10px; color: white; margin-bottom: 20px;'>
        <h1 style='margin: 0; font-family: {st.session_state.title_font};'>ALBA İŞ GELİŞTİRME</h1>
        <h2 style='margin: 10px 0 0 0; opacity: 0.9; font-family: {st.session_state.body_font};'>{st.session_state.report_title}</h2>
        <p style='margin: 10px 0 0 0; opacity: 0.8;'>{datetime.now().strftime("%B %Y")} | {st.session_state.author_name}</p>
    </div>
    """, unsafe_allow_html=True)
    
    for sec in st.session_state.sections:
        if sec['type'] == "Başlık":
            st.markdown(f"<h2 style='color:{st.session_state.primary_color};'>{sec['title']}</h2>", unsafe_allow_html=True)
        elif sec['type'] == "Alt Başlık":
            st.markdown(f"<h3 style='color:{st.session_state.secondary_color};'>{sec['title']}</h3>", unsafe_allow_html=True)
        elif sec['type'] == "Madde İşareti":
            st.markdown(f"<ul><li><b>{sec['title']}</b>: {sec['content']}</li></ul>", unsafe_allow_html=True)
        else:
            st.markdown(f"<h4>{sec['title']}</h4>", unsafe_allow_html=True)
            st.write(sec['content'])
    
    if st.session_state.financial_tables:
        st.markdown("---")
        st.subheader("📊 Tablolar")
        for tbl in st.session_state.financial_tables:
            st.write(f"**{tbl['name']}** ({tbl['type']})")
            st.dataframe(pd.DataFrame(tbl['data']), use_container_width=True)
    
    if st.session_state.charts:
        st.markdown("---")
        st.subheader("📈 Grafikler")
        for ch in st.session_state.charts:
            df = pd.DataFrame(ch['data'])
            if ch['type'] == "Çubuk":
                fig = px.bar(df, x=df.columns[0], y=df.columns[1], title=ch['title'])
            elif ch['type'] == "Çizgi":
                fig = px.line(df, x=df.columns[0], y=df.columns[1], title=ch['title'])
            elif ch['type'] == "Pasta":
                fig = px.pie(df, values=df.columns[1], names=df.columns[0], title=ch['title'])
            else:
                fig = px.area(df, x=df.columns[0], y=df.columns[1], title=ch['title'])
            
            # 🎯 OTOMATİK KEY: context="preview" ile Tab 3'ten ayrı key üretilir
            safe_plotly_chart(fig, context="preview")

# TAB 5: DIŞA AKTAR
with tab5:
    st.header("📤 Raporu Oluştur")
    col1, col2 = st.columns(2)
    
    with col1:
        st.subheader("📄 Word (.docx)")
        st.write("Profesyonel kapak, renkli tablolar ve footer ile oluşturulur.")
        if st.button("Word Oluştur ve İndir", type="primary", use_container_width=True):
            with st.spinner("Word belgesi oluşturuluyor..."):
                buffer = generate_word_docx()
            st.download_button(
                "📥 Word İndir", buffer,
                f"ALBA_{st.session_state.report_title.replace(' ', '_')}_{datetime.now().strftime('%Y%m%d')}.docx",
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True
            )
    
    with col2:
        st.subheader("📊 PowerPoint (.pptx)")
        st.write("Koyu tema kapak, temiz içerik slaytları ve renkli tablolar.")
        if st.button("PowerPoint Oluştur ve İndir", type="primary", use_container_width=True):
            with st.spinner("PowerPoint sunumu oluşturuluyor..."):
                buffer = generate_pptx()
            st.download_button(
                "📥 PowerPoint İndir", buffer,
                f"ALBA_{st.session_state.report_title.replace(' ', '_')}_{datetime.now().strftime('%Y%m%d')}.pptx",
                "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                use_container_width=True
            )

st.markdown("---")
st.markdown(f"© {datetime.now().year} {st.session_state.author_name} | Tüm Hakları Saklıdır")
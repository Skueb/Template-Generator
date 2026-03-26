"""
Template Generator v4
Modern UI — template selection — download clean templates — apply formatting.
"""

import os
import streamlit as st

from config import TemplateConfig, FONT_ICHITA, FONT_SRYA
from engine import apply_template


st.set_page_config(
    page_title="Template Generator",
    page_icon="📄",
    layout="wide",
)

# ── Template files ──────────────────────────────────────────────────────────
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

TEMPLATES = {
    "ICHITA": {
        "file": os.path.join(SCRIPT_DIR, "ICHITA-Report_Template.docx"),
        "label": "ICHITA",
        "font": FONT_ICHITA,
        "font_file": "TH-Aeonik-Regular.otf",
        "accent": "#2978FF",
        "accent_light": "#EBF3FF",
        "accent_mid": "#B8D4FF",
        "desc": "สีน้ำเงิน / Blue theme / TH Aeonik",
        "team": "ICHITA Team",
    },
    "SRYA": {
        "file": os.path.join(SCRIPT_DIR, "SRYA-Report_Template.docx"),
        "label": "SRYA",
        "font": FONT_SRYA,
        "font_file": "TH-Slussen-Regular.otf",
        "accent": "#FF6B35",
        "accent_light": "#FFF2EC",
        "accent_mid": "#FFB899",
        "desc": "สีส้ม / Orange theme / TH Slussen",
        "team": "SRYA Team",
    },
}

# ── Global CSS ──────────────────────────────────────────────────────────────
st.markdown("""
<style>
    /* --- Page --- */
    .block-container { padding-top: 2rem; }
    div[data-testid="stSidebar"] {
        background: linear-gradient(180deg, #1a1f2e 0%, #252b3b 100%);
    }
    div[data-testid="stSidebar"] * {
        color: #c8d0dc !important;
    }
    div[data-testid="stSidebar"] .stTextInput label,
    div[data-testid="stSidebar"] .stFileUploader label,
    div[data-testid="stSidebar"] h1, div[data-testid="stSidebar"] h2,
    div[data-testid="stSidebar"] h3 {
        color: #ffffff !important;
    }
    div[data-testid="stSidebar"] .stTextInput input {
        background: #2d3446 !important;
        border: 1px solid #3d4556 !important;
        color: #e0e6ef !important;
    }
    div[data-testid="stSidebar"] hr {
        border-color: #3d4556 !important;
    }

    /* --- Header --- */
    .app-header {
        background: linear-gradient(135deg, #1a1f2e 0%, #2d3446 100%);
        border-radius: 16px;
        padding: 2rem 2.5rem;
        margin-bottom: 2rem;
        border: 1px solid #3d4556;
    }
    .app-header h1 {
        color: #ffffff;
        font-size: 2rem;
        font-weight: 700;
        margin: 0 0 0.3rem 0;
        letter-spacing: -0.5px;
    }
    .app-header p {
        color: #8b95a8;
        font-size: 1rem;
        margin: 0;
    }

    /* --- Template Cards --- */
    .tpl-card {
        border-radius: 14px;
        padding: 1.8rem 1.5rem;
        text-align: center;
        cursor: pointer;
        transition: all 0.25s ease;
        border: 2px solid transparent;
        position: relative;
    }
    .tpl-card h3 {
        margin: 0.5rem 0 0.3rem 0;
        font-size: 1.3rem;
        font-weight: 700;
        letter-spacing: 1px;
    }
    .tpl-card p {
        margin: 0;
        font-size: 0.85rem;
    }
    .tpl-card .tpl-team {
        font-size: 0.75rem;
        margin-top: 0.5rem;
        opacity: 0.7;
    }

    .tpl-ichita {
        background: linear-gradient(135deg, #EBF3FF 0%, #D6E8FF 100%);
        border-color: #B8D4FF;
    }
    .tpl-ichita h3 { color: #1a5cb5; }
    .tpl-ichita p { color: #4a7dc7; }
    .tpl-ichita:hover { border-color: #2978FF; box-shadow: 0 4px 20px rgba(41,120,255,0.15); }
    .tpl-ichita-active {
        border-color: #2978FF !important;
        box-shadow: 0 4px 24px rgba(41,120,255,0.25) !important;
    }
    .tpl-ichita-active::after {
        content: "SELECTED";
        position: absolute; top: 10px; right: 12px;
        background: #2978FF; color: white;
        font-size: 0.6rem; font-weight: 700;
        padding: 2px 8px; border-radius: 6px; letter-spacing: 0.5px;
    }

    .tpl-srya {
        background: linear-gradient(135deg, #FFF2EC 0%, #FFE4D6 100%);
        border-color: #FFB899;
    }
    .tpl-srya h3 { color: #c4491a; }
    .tpl-srya p { color: #d4744a; }
    .tpl-srya:hover { border-color: #FF6B35; box-shadow: 0 4px 20px rgba(255,107,53,0.15); }
    .tpl-srya-active {
        border-color: #FF6B35 !important;
        box-shadow: 0 4px 24px rgba(255,107,53,0.25) !important;
    }
    .tpl-srya-active::after {
        content: "SELECTED";
        position: absolute; top: 10px; right: 12px;
        background: #FF6B35; color: white;
        font-size: 0.6rem; font-weight: 700;
        padding: 2px 8px; border-radius: 6px; letter-spacing: 0.5px;
    }

    /* --- Section headers --- */
    .section-header {
        color: #1a1f2e;
        font-size: 1.1rem;
        font-weight: 600;
        margin: 1.5rem 0 0.8rem 0;
        display: flex;
        align-items: center;
        gap: 0.5rem;
    }
    .section-header .icon {
        font-size: 1.2rem;
    }

    /* --- Upload area --- */
    div[data-testid="stFileUploader"] {
        border-radius: 12px;
    }

    /* --- Download template cards --- */
    .dl-card {
        background: #f8f9fb;
        border: 1px solid #e2e6ed;
        border-radius: 12px;
        padding: 1.2rem 1.5rem;
        text-align: center;
    }
    .dl-card h4 {
        margin: 0 0 0.2rem 0;
        font-size: 0.95rem;
        color: #1a1f2e;
    }
    .dl-card p {
        margin: 0 0 0.8rem 0;
        font-size: 0.8rem;
        color: #8b95a8;
    }

    /* --- Info boxes --- */
    .info-grid {
        display: grid;
        grid-template-columns: 1fr 1fr;
        gap: 1rem;
        margin: 1rem 0;
    }
    .info-box {
        background: #f8f9fb;
        border: 1px solid #e8ecf2;
        border-radius: 10px;
        padding: 1.2rem;
    }
    .info-box h4 {
        color: #1a1f2e;
        font-size: 0.95rem;
        margin: 0 0 0.8rem 0;
    }
    .info-box li {
        color: #4a5568;
        font-size: 0.85rem;
        margin-bottom: 0.3rem;
    }

    /* --- Tabs --- */
    .stTabs [data-baseweb="tab-list"] {
        gap: 0.5rem;
    }
    .stTabs [data-baseweb="tab"] {
        border-radius: 8px;
        padding: 0.5rem 1.2rem;
        font-weight: 600;
    }
</style>
""", unsafe_allow_html=True)

# ── Header ──────────────────────────────────────────────────────────────────
st.markdown("""
<div class="app-header">
    <h1>Template Generator</h1>
    <p>อัปโหลดไฟล์ Word &mdash; เลือกแม่แบบ &mdash; รับเอกสารที่จัดรูปแบบแล้ว</p>
</div>
""", unsafe_allow_html=True)

# ── Sidebar (must be before tabs so variables are available) ─────────────────

st.sidebar.markdown("""
<div style="text-align:center; padding:1rem 0 0.5rem 0;">
    <h2 style="margin:0; font-weight:700; letter-spacing:0.5px;">TEMPLATE<br/>GENERATOR</h2>
    <p style="font-size:0.75rem; opacity:0.5; margin:0.3rem 0 0 0;">v4.0</p>
</div>
""", unsafe_allow_html=True)

st.sidebar.markdown("---")

st.sidebar.header("หน้าปก")
report_title = st.sidebar.text_input(
    "ชื่อรายงาน",
    value="รายงาน [ชื่อโครงการ]",
    help="แสดงเป็นหัวข้อใหญ่บนหน้าปก"
)
report_subtitle = st.sidebar.text_input(
    "หัวข้อรอง",
    value="[ระบบที่ทำการทดสอบ] — [ชื่อบริษัท/ลูกค้า]",
    help="แสดงใต้ชื่อรายงาน"
)

st.sidebar.markdown("---")

st.sidebar.header("ตารางข้อมูลโครงการ")
project_name = st.sidebar.text_input("ชื่อโครงการ", value="")
task_name = st.sidebar.text_input("ชื่องาน", value="")
client_name = st.sidebar.text_input("ลูกค้า", value="")
report_date = st.sidebar.text_input("วันที่จัดทำ", value="")
project_note = st.sidebar.text_input("หมายเหตุโครงการ", value="")

st.sidebar.markdown("---")

st.sidebar.header("ตั้งค่า")
custom_template = st.sidebar.file_uploader(
    "อัปโหลดแม่แบบอื่น",
    type=["docx"],
    help="ปล่อยว่างเพื่อใช้แม่แบบที่เลือก",
)

# ── Tabs ────────────────────────────────────────────────────────────────────
tab_generate, tab_download = st.tabs(["  Generate Report  ", "  Download Template  "])

# ═════════════════════════════════════════════════════════════════════════════
# TAB 1: Generate Report
# ═════════════════════════════════════════════════════════════════════════════
with tab_generate:

    # ── Template Selection ──────────────────────────────────────────────────
    st.markdown('<div class="section-header"><span class="icon">1</span> เลือกแม่แบบ (Select Template)</div>', unsafe_allow_html=True)

    selected_template = st.radio(
        "template_select",
        options=list(TEMPLATES.keys()),
        format_func=lambda k: f"{TEMPLATES[k]['label']} — {TEMPLATES[k]['desc']}",
        horizontal=True,
        label_visibility="collapsed",
    )

    col_t1, col_t2 = st.columns(2)

    with col_t1:
        t = TEMPLATES["ICHITA"]
        active = "tpl-ichita-active" if selected_template == "ICHITA" else ""
        st.markdown(
            f'<div class="tpl-card tpl-ichita {active}">'
            f'<h3>ICHITA</h3>'
            f'<p>{t["desc"]}</p>'
            f'<p class="tpl-team">{t["team"]}</p>'
            f'</div>',
            unsafe_allow_html=True
        )

    with col_t2:
        t = TEMPLATES["SRYA"]
        active = "tpl-srya-active" if selected_template == "SRYA" else ""
        st.markdown(
            f'<div class="tpl-card tpl-srya {active}">'
            f'<h3>SRYA</h3>'
            f'<p>{t["desc"]}</p>'
            f'<p class="tpl-team">{t["team"]}</p>'
            f'</div>',
            unsafe_allow_html=True
        )

    st.markdown("")

    # ── Upload ──────────────────────────────────────────────────────────────
    st.markdown('<div class="section-header"><span class="icon">2</span> อัปโหลดไฟล์ (Upload Document)</div>', unsafe_allow_html=True)

    uploaded_file = st.file_uploader(
        "อัปโหลดไฟล์ Word (.docx) ที่ต้องการจัดรูปแบบ",
        type=["docx"],
        help="อัปโหลดไฟล์ .docx — ระบบจะนำเนื้อหาไปใส่ในแม่แบบที่เลือกอัตโนมัติ",
        label_visibility="collapsed",
    )

    if uploaded_file is not None:
        tpl = TEMPLATES[selected_template]

        st.markdown(
            f'<div style="background:{tpl["accent_light"]}; border-left:4px solid {tpl["accent"]}; '
            f'padding:0.8rem 1.2rem; border-radius:0 8px 8px 0; margin:0.5rem 0 1rem 0;">'
            f'<strong>{uploaded_file.name}</strong> ({uploaded_file.size / 1024:.1f} KB) '
            f'&rarr; แม่แบบ: <strong style="color:{tpl["accent"]}">{tpl["label"]}</strong>'
            f'</div>',
            unsafe_allow_html=True
        )

        # ── Apply ───────────────────────────────────────────────────────────
        st.markdown('<div class="section-header"><span class="icon">3</span> สร้างรายงาน (Generate)</div>', unsafe_allow_html=True)

        if st.button(
            f"ใช้แม่แบบ {tpl['label']}",
            type="primary",
            use_container_width=True,
        ):
            with st.spinner("กำลังจัดรูปแบบเอกสาร..."):

                # Determine template path
                if custom_template is not None:
                    import tempfile
                    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".docx")
                    tmp.write(custom_template.read())
                    tmp.flush()
                    tpl_path = tmp.name
                else:
                    tpl_path = tpl["file"]

                if not os.path.exists(tpl_path):
                    st.error(f"ไม่พบไฟล์แม่แบบ: {tpl_path}")
                    st.info(f"กรุณาวางไฟล์ {os.path.basename(tpl['file'])} ไว้ในโฟลเดอร์เดียวกับโปรแกรม")
                    st.stop()

                config = TemplateConfig(font_name=tpl["font"])

                try:
                    input_bytes = uploaded_file.read()
                    output_bytes = apply_template(
                        input_bytes, config,
                        template_path=tpl_path,
                        report_title=report_title,
                        report_subtitle=report_subtitle,
                        project_name=project_name,
                        task_name=task_name,
                        client_name=client_name,
                        report_date=report_date,
                        project_note=project_note,
                    )

                    output_name = uploaded_file.name.replace(
                        ".docx", f"_{selected_template}.docx"
                    )

                    st.download_button(
                        label=f"ดาวน์โหลด {output_name}",
                        data=output_bytes,
                        file_name=output_name,
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True,
                    )
                    st.success("จัดรูปแบบสำเร็จ!")

                except Exception as e:
                    st.error(f"เกิดข้อผิดพลาด: {e}")
                    st.exception(e)

    else:
        # ── Instructions ────────────────────────────────────────────────────
        st.markdown("""
        <div class="info-grid">
            <div class="info-box">
                <h4>วิธีใช้งาน</h4>
                <ol>
                    <li>เลือกแม่แบบ &mdash; ICHITA หรือ SRYA</li>
                    <li>อัปโหลดไฟล์ <code>.docx</code> ที่มีเนื้อหา</li>
                    <li>กรอกข้อมูลหน้าปกในแถบด้านซ้าย</li>
                    <li>กดปุ่มสร้างรายงาน</li>
                    <li>ดาวน์โหลดไฟล์ที่จัดรูปแบบแล้ว</li>
                </ol>
            </div>
            <div class="info-box">
                <h4>สิ่งที่ระบบทำ</h4>
                <ul>
                    <li><strong>หน้าปก</strong> &mdash; ชื่อรายงาน, หัวข้อรอง, ตารางโครงการ</li>
                    <li><strong>ฟอนต์ TH Aeonik</strong> ทั้งเอกสาร (ภาษาไทย)</li>
                    <li><strong>Heading 1</strong> &mdash; ตัวหนา, เส้นสี Accent ด้านซ้าย</li>
                    <li><strong>Heading 2</strong> &mdash; สี Accent, ย่อหน้า</li>
                    <li><strong>ตาราง</strong> &mdash; หัวตารางสีเข้ม, เส้นขอบบาง</li>
                    <li><strong>รูปภาพ</strong> &mdash; รักษารูปภาพจากต้นฉบับ</li>
                    <li><strong>โลโก้</strong> และ <strong>เลขหน้า</strong> จากแม่แบบ</li>
                </ul>
            </div>
        </div>
        """, unsafe_allow_html=True)


# ═════════════════════════════════════════════════════════════════════════════
# TAB 2: Download Template
# ═════════════════════════════════════════════════════════════════════════════
with tab_download:

    st.markdown("""
    <div style="background:#f0f4f8; border-radius:12px; padding:1.5rem 2rem; margin-bottom:1.5rem;">
        <h3 style="margin:0 0 0.3rem 0; color:#1a1f2e;">ดาวน์โหลดแม่แบบเปล่า</h3>
        <p style="margin:0; color:#6b7a8d; font-size:0.9rem;">
            ดาวน์โหลดไฟล์แม่แบบเปล่า (Clean Template) เพื่อใช้เป็นจุดเริ่มต้นในการเขียนรายงาน
            — มีหน้าปก, สไตล์ Heading, ตาราง, โลโก้ พร้อมใช้งาน
        </p>
    </div>
    """, unsafe_allow_html=True)

    col_d1, col_d2 = st.columns(2)

    with col_d1:
        tpl_ichita = TEMPLATES["ICHITA"]
        st.markdown(
            f'<div class="dl-card">'
            f'<h4 style="color:#1a5cb5;">ICHITA Report Template</h4>'
            f'<p>แม่แบบรายงาน ICHITA — สีน้ำเงิน, TH Aeonik</p>'
            f'</div>',
            unsafe_allow_html=True
        )
        if os.path.exists(tpl_ichita["file"]):
            with open(tpl_ichita["file"], "rb") as f:
                st.download_button(
                    label="ดาวน์โหลด ICHITA Template",
                    data=f.read(),
                    file_name="ICHITA-Report_Template.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True,
                    key="dl_ichita",
                )
        else:
            st.warning("ไม่พบไฟล์ ICHITA-Report_Template.docx")

    with col_d2:
        tpl_srya = TEMPLATES["SRYA"]
        st.markdown(
            f'<div class="dl-card">'
            f'<h4 style="color:#c4491a;">SRYA Report Template</h4>'
            f'<p>แม่แบบรายงาน SRYA — สีส้ม, TH Aeonik</p>'
            f'</div>',
            unsafe_allow_html=True
        )
        if os.path.exists(tpl_srya["file"]):
            with open(tpl_srya["file"], "rb") as f:
                st.download_button(
                    label="ดาวน์โหลด SRYA Template",
                    data=f.read(),
                    file_name="SRYA-Report_Template.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True,
                    key="dl_srya",
                )
        else:
            st.warning("ไม่พบไฟล์ SRYA-Report_Template.docx")

    st.markdown("")
    st.markdown("""
    <div style="background:#fff8f0; border:1px solid #ffd6b8; border-radius:10px; padding:1rem 1.5rem;">
        <p style="margin:0; color:#8a5a2a; font-size:0.85rem;">
            <strong>วิธีใช้แม่แบบเปล่า:</strong>
            เปิดไฟล์ใน Microsoft Word &rarr; แทนที่ข้อความตัวอย่าง (รายงาน [ชื่อโครงการ] ฯลฯ)
            ด้วยเนื้อหาของคุณ &rarr; ใช้สไตล์ ICHITA-Heading_1, ICHITA-Heading_2, ICHITA-Normal
            จาก Style Gallery ของ Word &rarr; บันทึก
        </p>
    </div>
    """, unsafe_allow_html=True)

    st.markdown("")

    # Style reference table
    st.markdown("#### Style Reference")
    st.markdown("""
    | สไตล์ | ฟอนต์ | ขนาด | สี | หมายเหตุ |
    |:------|:------|:-----|:---|:---------|
    | `ICHITA-Topic_1` | TH Aeonik | 29pt | `#263338` | หัวข้อหน้าปก, ตัวหนา |
    | `ICHITA-Topic_2` | TH Aeonik | 15.5pt | `#788F9C` | หัวข้อรองหน้าปก |
    | `ICHITA-Heading_1` | TH Aeonik | 14pt | auto | เส้นสี Accent ด้านซ้าย, ตัวหนา |
    | `ICHITA-Heading_2` | TH Aeonik | 12pt | `#2978FF` | ย่อหน้า, ไม่หนา |
    | `ICHITA-Normal` | TH Aeonik | 12pt | `#263338` | จัดเต็มบรรทัด |
    | `ICHITA-Table_1` | TH Aeonik | 12pt | `#263338` | ตาราง, หัว 14pt ขาวบนพื้นเข้ม |
    """)

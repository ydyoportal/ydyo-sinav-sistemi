import streamlit as st
import pandas as pd
from db_utils import (
    get_logo_b64,
    hash_sifre,
    sifre_dogrula,
    get_db_connection,
    check_and_update_schema,
    get_db_backup_excel,
    get_arsivli_moduller,
    set_modul_arsiv,
    filtrele_sube_sinavlari,
)
from admin_analitik import render_analitik_raporlar
from hoca_paneli import render_hoca_paneli, render_cift_okuma_girisi

st.set_page_config(page_title="KTO Karatay YDY Portalı", page_icon="🎓", layout="wide")

def kurumsal_tema_uygula(dark_mode: bool = False):
    if dark_mode:
        vars_css = """
        :root {
            --app-bg: #0F172A;
            --card-bg: #1E293B;
            --text-main: #F1F5F9;
            --text-muted: #94A3B8;
            --heading-col: #F8FAFC;
            --border-col: #334155;
            --input-bg: #0F172A;
            --pill-bg: #1E293B;
            --pill-hover: #334155;
            --tab-text: #CBD5E1;
            --kpi-bg: #1E293B;
        }
        """
    else:
        vars_css = """
        :root {
            --app-bg: #F4F6F9;
            --card-bg: #FFFFFF;
            --text-main: #1E293B;
            --text-muted: #64748B;
            --heading-col: #1A365D;
            --border-col: #CBD5E1;
            --input-bg: #FFFFFF;
            --pill-bg: #F8FAFC;
            --pill-hover: #EFF6FF;
            --tab-text: #334155;
            --kpi-bg: #FFFFFF;
        }
        """

    st.markdown(f"""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;700&family=Jost:wght@400;500;600&display=swap');
    {vars_css}

    html, body, [class*="css"] {{ font-family: 'DM Sans', sans-serif !important; }}
    .stApp, [data-testid="stAppViewContainer"] {{
        background-color: var(--app-bg) !important;
        color: var(--text-main) !important;
    }}
    [data-testid="stHeader"] {{
        background-color: transparent !important;
    }}
    h1, h2, h3, h4, h5, h6 {{
        font-family: 'Jost', sans-serif !important;
        color: var(--heading-col) !important;
    }}

    /* Ana alandaki tüm metin, etiket, caption ve widget yazılarının görünürlük garantisi */
    [data-testid="stMain"] p, [data-testid="stMain"] li, [data-testid="stMain"] label, [data-testid="stMain"] span,
    .main p, .main li, .main label, .main span,
    [data-testid="stMain"] [data-testid="stWidgetLabel"], [data-testid="stMain"] [data-testid="stWidgetLabel"] p,
    [data-testid="stMain"] [data-testid="stMarkdownContainer"] p,
    [data-testid="stMain"] [data-testid="stCaptionContainer"], [data-testid="stMain"] [data-testid="stCaptionContainer"] p {{
        color: var(--text-main) !important;
    }}
    [data-testid="stMain"] [data-testid="stCaptionContainer"] p,
    .main [data-testid="stCaptionContainer"] p {{
        color: var(--text-muted) !important;
    }}

    /* Sekmeler (Tabs) - Dark mode hover-only sorununu tamamen çözer */
    button[data-baseweb="tab"] {{
        color: var(--tab-text) !important;
        background-color: transparent !important;
        font-weight: 600 !important;
    }}
    button[data-baseweb="tab"] p, button[data-baseweb="tab"] span {{
        color: var(--tab-text) !important;
    }}
    button[data-baseweb="tab"][aria-selected="true"] {{
        color: #E84C0F !important;
        border-bottom-color: #E84C0F !important;
    }}
    button[data-baseweb="tab"][aria-selected="true"] p,
    button[data-baseweb="tab"][aria-selected="true"] span {{
        color: #E84C0F !important;
        font-weight: 700 !important;
    }}

    /* Expander & Bordered Containers */
    [data-testid="stExpander"] {{
        background-color: var(--card-bg) !important;
        border: 1px solid var(--border-col) !important;
        border-radius: 10px !important;
    }}
    [data-testid="stExpander"] summary, [data-testid="stExpander"] summary p {{
        color: var(--heading-col) !important;
        font-weight: 600 !important;
    }}
    [data-testid="stVerticalBlockBorderWrapper"] {{
        background-color: var(--card-bg) !important;
        border-color: var(--border-col) !important;
    }}

    /* Input, Selectbox, Multiselect yüksek kontrast */
    .main input, .main textarea {{
        background-color: var(--input-bg) !important;
        color: var(--text-main) !important;
        border-color: var(--border-col) !important;
    }}
    .main [data-baseweb="select"] > div {{
        background-color: var(--input-bg) !important;
        color: var(--text-main) !important;
        border-color: var(--border-col) !important;
    }}
    .main [data-baseweb="select"] span, .main [data-baseweb="select"] div {{
        color: var(--text-main) !important;
    }}

    /* Sol Menü (Her iki temada da kurumsal koyu lacivert ve net beyaz metin) */
    [data-testid="stSidebar"] {{ background-color: #1A365D !important; }}
    [data-testid="stSidebar"] *,
    [data-testid="stSidebar"] p,
    [data-testid="stSidebar"] span,
    [data-testid="stSidebar"] label,
    [data-testid="stSidebar"] [data-testid="stWidgetLabel"],
    [data-testid="stSidebar"] [data-testid="stWidgetLabel"] p,
    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p,
    [data-testid="stSidebar"] [data-testid="stCheckbox"] label,
    [data-testid="stSidebar"] [data-testid="stCheckbox"] p,
    [data-testid="stSidebar"] [data-testid="stCheckbox"] span,
    [data-testid="stSidebar"] [data-testid="stExpander"] summary,
    [data-testid="stSidebar"] [data-testid="stExpander"] summary p {{
        color: #FFFFFF !important;
    }}
    [data-testid="stSidebar"] [data-testid="stExpander"] {{
        background-color: rgba(255, 255, 255, 0.08) !important;
        border: 1px solid rgba(255, 255, 255, 0.22) !important;
        border-radius: 8px !important;
    }}
    [data-testid="stSidebar"] button,
    [data-testid="stSidebar"] button[kind="secondary"] {{
        background-color: rgba(255, 255, 255, 0.12) !important;
        border: 1px solid rgba(255, 255, 255, 0.28) !important;
        color: #FFFFFF !important;
        border-radius: 8px !important;
        font-weight: 600 !important;
        transition: all 0.2s ease;
    }}
    [data-testid="stSidebar"] button p,
    [data-testid="stSidebar"] button span,
    [data-testid="stSidebar"] button[kind="secondary"] p,
    [data-testid="stSidebar"] button[kind="secondary"] span {{
        color: #FFFFFF !important;
    }}
    [data-testid="stSidebar"] button:hover {{
        background-color: #E84C0F !important;
        border-color: #E84C0F !important;
        color: #FFFFFF !important;
    }}
    [data-testid="stSidebar"] input {{
        color: #1E293B !important;
        background-color: #FFFFFF !important;
    }}

    /* Birincil ve İkincil Butonlar */
    [data-testid="stMain"] button[kind="primary"],
    [data-testid="stMain"] button[kind="primaryFormSubmit"],
    [data-testid="stMain"] button[data-testid="stBaseButton-primary"],
    [data-testid="stMain"] button[data-testid="stBaseButton-primaryFormSubmit"],
    button[kind="primary"],
    button[kind="primaryFormSubmit"],
    button[data-testid="stBaseButton-primary"],
    button[data-testid="stBaseButton-primaryFormSubmit"] {{
        background-color: #E84C0F !important;
        border-color: #E84C0F !important;
        color: #FFFFFF !important;
        font-weight: 600 !important;
        border-radius: 8px !important;
        transition: all 0.2s ease;
    }}
    [data-testid="stMain"] button[kind="primary"] [data-testid="stMarkdownContainer"],
    [data-testid="stMain"] button[kind="primary"] [data-testid="stMarkdownContainer"] p,
    [data-testid="stMain"] button[kind="primary"] [data-testid="stMarkdownContainer"] span,
    [data-testid="stMain"] button[kind="primaryFormSubmit"] [data-testid="stMarkdownContainer"],
    [data-testid="stMain"] button[kind="primaryFormSubmit"] [data-testid="stMarkdownContainer"] p,
    [data-testid="stMain"] button[kind="primaryFormSubmit"] [data-testid="stMarkdownContainer"] span,
    [data-testid="stMain"] button[data-testid="stBaseButton-primary"] [data-testid="stMarkdownContainer"],
    [data-testid="stMain"] button[data-testid="stBaseButton-primary"] [data-testid="stMarkdownContainer"] p,
    [data-testid="stMain"] button[data-testid="stBaseButton-primary"] [data-testid="stMarkdownContainer"] span,
    [data-testid="stMain"] button[data-testid="stBaseButton-primaryFormSubmit"] [data-testid="stMarkdownContainer"],
    [data-testid="stMain"] button[data-testid="stBaseButton-primaryFormSubmit"] [data-testid="stMarkdownContainer"] p,
    [data-testid="stMain"] button[data-testid="stBaseButton-primaryFormSubmit"] [data-testid="stMarkdownContainer"] span,
    [data-testid="stMain"] button[kind="primary"] *,
    [data-testid="stMain"] button[kind="primaryFormSubmit"] *,
    [data-testid="stMain"] button[data-testid="stBaseButton-primary"] *,
    [data-testid="stMain"] button[data-testid="stBaseButton-primaryFormSubmit"] *,
    button[kind="primary"] p,
    button[kind="primary"] span,
    button[kind="primaryFormSubmit"] p,
    button[kind="primaryFormSubmit"] span,
    button[data-testid="stBaseButton-primary"] p,
    button[data-testid="stBaseButton-primary"] span,
    button[data-testid="stBaseButton-primaryFormSubmit"] p,
    button[data-testid="stBaseButton-primaryFormSubmit"] span {{
        color: #FFFFFF !important;
    }}
    [data-testid="stMain"] button[kind="primary"]:hover,
    [data-testid="stMain"] button[kind="primaryFormSubmit"]:hover,
    [data-testid="stMain"] button[data-testid="stBaseButton-primary"]:hover,
    [data-testid="stMain"] button[data-testid="stBaseButton-primaryFormSubmit"]:hover,
    button[kind="primary"]:hover,
    button[kind="primaryFormSubmit"]:hover,
    button[data-testid="stBaseButton-primary"]:hover,
    button[data-testid="stBaseButton-primaryFormSubmit"]:hover {{
        background-color: #CC400A !important;
        border-color: #CC400A !important;
        color: #FFFFFF !important;
        transform: translateY(-1px);
    }}
    button[kind="secondary"] {{
        background-color: var(--card-bg) !important;
        border-color: var(--border-col) !important;
        color: var(--heading-col) !important;
        border-radius: 8px !important;
    }}
    button[kind="secondary"] p, button[kind="secondary"] span {{
        color: var(--heading-col) !important;
    }}
    button[kind="secondary"]:hover {{
        border-color: #E84C0F !important;
        color: #E84C0F !important;
    }}

    [data-testid="stMetricValue"] {{ color: #E84C0F !important; font-family: 'Jost', sans-serif !important; font-weight: 600; }}
    [data-testid="stDataFrame"] {{
        border-radius: 8px;
        box-shadow: 0 2px 8px rgba(26, 54, 93, 0.06);
    }}

    /* Modern Kart Giriş Ekranı */
    .login-card-header {{
        background: linear-gradient(135deg, #1A365D 0%, #24477A 100%);
        padding: 28px 24px 22px 24px;
        border-radius: 14px 14px 0 0;
        text-align: center;
        border-bottom: 4px solid #E84C0F;
        margin-bottom: -1px;
    }}
    .login-card-header img {{ max-height: 54px; margin-bottom: 12px; }}
    .login-card-title {{ font-family: 'DM Sans', sans-serif; font-size: 20px; font-weight: 700; color: #FFFFFF !important; margin: 0; letter-spacing: 0.4px; }}
    .login-card-sub {{ font-family: 'Jost', sans-serif; font-size: 13px; color: #CBD5E1 !important; margin-top: 4px; }}

    /* Kompakt Profesyonel Üst Bant */
    .c-header-bar {{
        background: linear-gradient(135deg, #1A365D 0%, #234575 100%);
        padding: 16px 22px;
        border-radius: 10px;
        border-bottom: 3px solid #E84C0F;
        display: flex;
        justify-content: space-between;
        align-items: center;
        margin-bottom: 16px;
        box-shadow: 0 4px 12px rgba(26, 54, 93, 0.12);
    }}
    .c-header-title {{ font-family: 'DM Sans', sans-serif; font-size: 18px; font-weight: 700; color: #FFFFFF !important; margin: 0; }}
    .c-header-sub {{ font-family: 'Jost', sans-serif; font-size: 12.5px; color: #CBD5E1 !important; margin-top: 2px; }}
    [data-testid="stMain"] .c-header-bar span.c-badge-open,
    .main .c-header-bar span.c-badge-open,
    .c-badge-open {{ background-color: rgba(22, 163, 74, 0.22); color: #86EFAC !important; border: 1px solid #22C55E; padding: 5px 12px; border-radius: 20px; font-size: 12px; font-weight: 600; }}
    [data-testid="stMain"] .c-header-bar span.c-badge-locked,
    .main .c-header-bar span.c-badge-locked,
    .c-badge-locked {{ background-color: rgba(220, 38, 38, 0.28); color: #FCA5A5 !important; border: 1px solid #EF4444; padding: 5px 12px; border-radius: 20px; font-size: 12px; font-weight: 600; }}
    [data-testid="stMain"] .c-header-bar span.c-badge-role,
    .main .c-header-bar span.c-badge-role,
    .c-badge-role {{ background-color: rgba(232, 76, 15, 0.25); color: #FFFFFF !important; border: 1px solid #E84C0F; padding: 5px 12px; border-radius: 20px; font-size: 12px; font-weight: 600; }}
    [data-testid="stMain"] .c-header-bar span.c-badge-readonly,
    .main .c-header-bar span.c-badge-readonly,
    .c-badge-readonly {{ background-color: rgba(59, 130, 246, 0.22); color: #BFDBFE !important; border: 1px solid #60A5FA; padding: 5px 12px; border-radius: 20px; font-size: 12px; font-weight: 600; }}

    /* Kurumsal KPI Kartları */
    .c-kpi-grid {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 12px; margin-bottom: 14px; }}
    .c-kpi-card {{ background: var(--kpi-bg); border: 1px solid var(--border-col); border-top: 3px solid #1A365D; border-radius: 8px; padding: 12px 16px; box-shadow: 0 1px 4px rgba(0,0,0,0.06); }}
    .c-kpi-card.accent {{ border-top-color: #E84C0F; }}
    .c-kpi-lbl {{ font-size: 11px; font-weight: 700; color: var(--text-muted) !important; text-transform: uppercase; letter-spacing: 0.5px; }}
    .c-kpi-val {{ font-family: 'Jost', sans-serif; font-size: 22px; font-weight: 600; color: var(--heading-col) !important; margin-top: 2px; }}
    .c-kpi-card.accent .c-kpi-val {{ color: #E84C0F !important; }}

    /* Analitik Bölüm Başlıkları */
    .analytics-section-title {{ font-family: 'Jost', sans-serif; font-size: 19px; font-weight: 600; color: var(--heading-col) !important; margin-bottom: 10px; }}
    .analytics-sub-title {{ font-family: 'DM Sans', sans-serif; font-size: 14px; font-weight: 700; color: var(--heading-col) !important; margin: 14px 0 8px 0; border-left: 3px solid #E84C0F; padding-left: 8px; }}

    /* Modül Arşiv Rozetleri */
    .mod-pill-active {{ display: inline-block; background: #DCFCE7; color: #166534 !important; border: 1px solid #86EFAC; padding: 3px 10px; border-radius: 14px; font-size: 12px; font-weight: 700; }}
    .mod-pill-archived {{ display: inline-block; background: #E2E8F0; color: #334155 !important; border: 1px solid #94A3B8; padding: 3px 10px; border-radius: 14px; font-size: 12px; font-weight: 700; }}

    .sidebar-profile {{ background: rgba(255, 255, 255, 0.08); border: 1px solid rgba(255, 255, 255, 0.14); border-radius: 10px; padding: 12px 14px; margin-bottom: 14px; }}
    .sidebar-role-badge {{ display: inline-block; background: #E84C0F; color: #FFFFFF !important; font-size: 11px; font-weight: 600; padding: 2px 9px; border-radius: 12px; margin-top: 5px; }}
    </style>
    """, unsafe_allow_html=True)

if "dark_mode" not in st.session_state:
    st.session_state["dark_mode"] = False

kurumsal_tema_uygula(st.session_state.get("dark_mode", False))
check_and_update_schema()

if not st.session_state.get("_danisman_schema_ok"):
    try:
        _c_mig = get_db_connection()
        _cur_mig = _c_mig.cursor()
        _cur_mig.execute("ALTER TABLE hoca_atamalari ADD COLUMN IF NOT EXISTS sinif_danismani BOOLEAN DEFAULT FALSE;")
        _c_mig.commit()
        _cur_mig.close()
        _c_mig.close()
        st.session_state["_danisman_schema_ok"] = True
    except Exception:
        pass

if 'giris_basarili' not in st.session_state:
    st.session_state.update({'giris_basarili': False, 'kullanici_adi': "", 'rol': "", 'isim': ""})

def giris_yap(k_adi, sifre):
    conn = get_db_connection()
    cur = conn.cursor()
    cur.execute("SELECT sifre, rol, isim FROM kullanicilar WHERE kullanici_adi=%s", (k_adi,))
    kullanici = cur.fetchone()
    cur.close(); conn.close()
    if kullanici and sifre_dogrula(sifre, kullanici[0]):
        st.session_state.update({'giris_basarili': True, 'kullanici_adi': k_adi, 'rol': kullanici[1], 'isim': kullanici[2]})
        st.rerun()
    else:
        st.error("Kullanıcı adı veya şifre hatalı!")

def cikis_yap():
    st.session_state.update({'giris_basarili': False, 'kullanici_adi': "", 'rol': "", 'isim': ""})
    st.rerun()

logo_b64 = get_logo_b64()

if not st.session_state['giris_basarili']:
    st.markdown("<div style='height: 30px;'></div>", unsafe_allow_html=True)
    col1, col2, col3 = st.columns([1.2, 1.6, 1.2])
    with col2:
        logo_html = f"<img src='data:image/png;base64,{logo_b64}' alt='KTO Logo'/>" if logo_b64 else ""
        st.markdown(f"""
        <div class="login-card-header">
            {logo_html}
            <div class="login-card-title">KTO KARATAY UNIVERSITY</div>
            <div class="login-card-sub">Department of Foreign Languages | Exam &amp; Analytics Portal</div>
        </div>
        """, unsafe_allow_html=True)
        with st.form("giris_formu"):
            k_adi = st.text_input("Kullanıcı Adı", placeholder="Kullanıcı adınızı girin")
            sifre = st.text_input("Şifre", type="password", placeholder="••••••••")
            st.markdown("<div style='height: 6px;'></div>", unsafe_allow_html=True)
            if st.form_submit_button("Sisteme Giriş Yap", type="primary", use_container_width=True):
                giris_yap(k_adi, sifre)
        st.markdown("<p style='text-align:center; color:#64748B; font-size:12px; margin-top:14px;'>SoFL | Testing and Evaluation Office</p>", unsafe_allow_html=True)
else:
    if logo_b64:
        st.sidebar.markdown(
            f"<div style='text-align:center; padding: 6px 0 14px 0; border-bottom: 1px solid rgba(255,255,255,0.12); margin-bottom:14px;'>"
            f"<img src='data:image/png;base64,{logo_b64}' style='max-height:46px;'/></div>",
            unsafe_allow_html=True
        )
    st.sidebar.markdown(
        f"""
        <div class="sidebar-profile">
            <div style="font-size:15px; font-weight:700;">{st.session_state['isim']}</div>
            <span class="sidebar-role-badge">{st.session_state['rol']}</span>
        </div>
        """,
        unsafe_allow_html=True
    )
    st.sidebar.toggle("🌙 Koyu Tema (Dark Mode)", key="dark_mode")
    if st.sidebar.button("🚪 Güvenli Çıkış", use_container_width=True):
        cikis_yap()

    with st.sidebar.expander("🔑 Şifremi Değiştir"):
        eski_sifre = st.text_input("Mevcut Şifre", type="password", key="eski_s")
        yeni_sifre_1 = st.text_input("Yeni Şifre", type="password", key="yeni_s1")
        if st.button("Şifreyi Güncelle", key="btn_sifre_degis"):
            if eski_sifre and yeni_sifre_1:
                conn = get_db_connection()
                cur = conn.cursor()
                cur.execute("SELECT sifre FROM kullanicilar WHERE kullanici_adi=%s", (st.session_state['kullanici_adi'],))
                mevcut_hash = cur.fetchone()[0]
                if sifre_dogrula(eski_sifre, mevcut_hash):
                    cur.execute("UPDATE kullanicilar SET sifre=%s WHERE kullanici_adi=%s", (hash_sifre(yeni_sifre_1), st.session_state['kullanici_adi']))
                    conn.commit()
                    st.success("Şifreniz güncellendi!")
                else:
                    st.error("Mevcut şifreniz yanlış!")
                cur.close(); conn.close()

    if st.session_state['rol'] in ["Admin", "Testing"]:
        st.markdown(f"""
        <div class="c-header-bar">
            <div>
                <div class="c-header-title">KTO Karatay YDY Öğrenme Analitiği Sistemi</div>
                <div class="c-header-sub">Department of Foreign Languages | Testing and Evaluation Office</div>
            </div>
            <div><span class="c-badge-role">{st.session_state['rol']} Paneli</span></div>
        </div>
        """, unsafe_allow_html=True)

        if st.session_state['rol'] == "Admin":
            tabs = st.tabs(["📝 Sınav Tanımla", "🎙️ Speaking & Writing Girişi", "🔒 Sınav & Veri Yönetimi", "📋 Öğrenci & Atamalar", "👥 Kullanıcılar", "📊 Analitik Raporlar"])
            tab_sinav, tab_cift_okuma, tab_yonetim, tab_atamalar, tab_kullanici, tab_rapor = tabs[0], tabs[1], tabs[2], tabs[3], tabs[4], tabs[5]
        else:
            tabs = st.tabs(["📝 Sınav Tanımla", "🎙️ Speaking & Writing Girişi", "🔒 Sınav & Veri Yönetimi", "📊 Analitik Raporlar"])
            tab_sinav, tab_cift_okuma, tab_yonetim, tab_rapor = tabs[0], tabs[1], tabs[2], tabs[3]

        ANA_BOLUMLER = ["Listening I", "Listening II", "Reading I", "Reading II", "Grammar", "Functional Language", "Use of English", "Vocabulary", "Speaking", "Speaking 1st", "Speaking 2nd", "Speaking 3rd", "Writing", "Writing (1. Okuma)", "Writing (2. Okuma)", "Writing (3. Okuma)"]

        with tab_sinav:
            st.subheader("Standart Sınav Kodu Oluşturucu")
            c1, c2, c3, c4 = st.columns(4)
            with c1: secilen_modul = st.selectbox("Modül", ["M1", "M2", "M3", "M4", "YazOkulu"])
            with c2: secilen_kur = st.selectbox("Kur Seviyesi", ["A1", "A2", "B1", "B2", "PF"])
            with c3: secilen_tur = st.selectbox("Sınav Türü", ["Quiz_1", "Quiz_2", "Midterm", "Final"])
            with c4: tolerans_baremi = st.number_input("Çift Okuma Tolerans Farkı", min_value=0, value=6)

            st.markdown("---")
            kitapcik_turu = st.radio("Sınav Formatı (Kitapçık Yapısı)", ["Tek Kitapçık (Standart)", "Çoklu Kitapçık (A ve B)"], horizontal=True)
            sinav_kodu = f"{secilen_modul}_{secilen_kur}_{secilen_tur}"

            st.subheader("Gelişmiş Belirtke Tablosu (ToS) İnşaatçısı")
            tos_file = st.file_uploader("📥 Excel'den Hazır ToS Yükle", type=["xlsx", "xls"])
            if tos_file:
                try:
                    df_up_tos = pd.read_excel(tos_file)
                    st.session_state['taslak_df'] = df_up_tos
                    st.success("ToS Excel'den aktarıldı!")
                except Exception:
                    st.error("Format uyumsuz.")

            if 'taslak_df' not in st.session_state:
                st.session_state['taslak_df'] = pd.DataFrame({
                    "Ana Bölüm": ["Grammar"],
                    "Alt Bölüm (A Kitapçığı Yeri)": ["Part A"],
                    "B Kitapçığındaki Yeri (İsteğe Bağlı)": [""],
                    "Ölçülen Kazanımlar": ["Present Simple"],
                    "Max Puan": ["15,0"]
                })

            col_config_tos = {
                "Ana Bölüm": st.column_config.SelectboxColumn("Ana Bölüm", options=ANA_BOLUMLER, required=True),
                "Alt Bölüm (A Kitapçığı Yeri)": st.column_config.TextColumn("Bölüm Adı / Yeri", required=True),
                "Ölçülen Kazanımlar": st.column_config.TextColumn("Ölçülen Kazanımlar"),
                "Max Puan": st.column_config.TextColumn("Max Puan")
            }
            if "Çoklu" in kitapcik_turu:
                col_config_tos["B Kitapçığındaki Yeri (İsteğe Bağlı)"] = st.column_config.TextColumn("B Kitapçığındaki Yeri")
            else:
                col_config_tos["B Kitapçığındaki Yeri (İsteğe Bağlı)"] = None

            duzenlenen_rubrik = st.data_editor(st.session_state['taslak_df'], num_rows="dynamic", column_config=col_config_tos, use_container_width=True)

            if st.button("🚀 Sınavı Onayla & Öğretim Elemanlarına Aç", type="primary"):
                conn = get_db_connection()
                cur = conn.cursor()
                cur.execute("SELECT sinav_kodu FROM sinavlar WHERE sinav_kodu=%s", (sinav_kodu,))
                if cur.fetchone():
                    st.warning("Bu sınav kodu zaten açık!")
                else:
                    cur.execute("INSERT INTO sinavlar (sinav_kodu, kilitli) VALUES (%s, FALSE)", (sinav_kodu,))
                    cur.execute("INSERT INTO sinav_ayarlari (sinav_kodu, tolerans, kitapcik_turu) VALUES (%s, %s, %s)", (sinav_kodu, tolerans_baremi, kitapcik_turu))
                    tos_data = []
                    for _, row in duzenlenen_rubrik.iterrows():
                        saf_max = float(str(row.get('Max Puan', '0')).replace(',', '.'))
                        b_grubu = str(row.get('B Kitapçığındaki Yeri (İsteğe Bağlı)', '')).strip() if "Çoklu" in kitapcik_turu else ""
                        tos_data.append((sinav_kodu, row['Ana Bölüm'], row['Alt Bölüm (A Kitapçığı Yeri)'], row['Ölçülen Kazanımlar'], saf_max, b_grubu))
                    if tos_data:
                        cur.executemany("INSERT INTO sinav_tos (sinav_kodu, ana_bolum, alt_bolum, kazanimlar, max_puan, b_grubu_karsiligi) VALUES (%s, %s, %s, %s, %s, %s)", tos_data)
                    conn.commit()
                    st.success(f"{sinav_kodu} ({kitapcik_turu}) başarıyla oluşturuldu!")
                cur.close(); conn.close()

        with tab_cift_okuma:
            render_cift_okuma_girisi()

        with tab_yonetim:
            conn = get_db_connection()
            df_sinav_durum = pd.read_sql_query("SELECT sinav_kodu, kilitli FROM sinavlar ORDER BY sinav_kodu", conn)

            # ----------------------------------------------------
            # MODÜL ARŞİVLEME & AKTİF MODÜL YÖNETİMİ
            # ----------------------------------------------------
            st.markdown("### 🗂️ Modül Yönetimi (Aktif / Arşiv)")
            st.caption("Arşive alınan modüller Öğretim Elemanı ekranından gizlenir; Admin ve Testing geçmiş verilere, karnelere ve analizlere erişmeye devam eder.")
            arsivli_moduller = get_arsivli_moduller(conn)
            standart_moduller = ["M1", "M2", "M3", "M4", "YazOkulu", "PF"]
            cur_m = conn.cursor()
            cur_m.execute("SELECT DISTINCT modul FROM hoca_atamalari")
            db_moduller = [r[0] for r in cur_m.fetchall() if r[0]]
            cur_m.close()
            sinav_modulleri = [s.split("_")[0] for s in df_sinav_durum['sinav_kodu'].tolist()] if not df_sinav_durum.empty else []
            tum_moduller = list(dict.fromkeys(standart_moduller + db_moduller + sinav_modulleri))

            with st.container(border=True):
                m_cols = st.columns(len(tum_moduller))
                for idx_m, mod_adi in enumerate(tum_moduller):
                    is_arch = mod_adi in arsivli_moduller
                    pill = '<span class="mod-pill-archived">📦 ARŞİVDE</span>' if is_arch else '<span class="mod-pill-active">🟢 AKTİF</span>'
                    m_cols[idx_m].markdown(f"<div style='text-align:center;'><strong>{mod_adi}</strong><br>{pill}</div>", unsafe_allow_html=True)

                st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)
                c_m1, c_m2 = st.columns([1.2, 1.8])
                with c_m1:
                    sec_yonetim_modul = st.selectbox("İşlem Yapılacak Modül", tum_moduller, key="mod_arsiv_select")
                sec_mod_arsivli = sec_yonetim_modul in arsivli_moduller
                with c_m2:
                    if not sec_mod_arsivli:
                        oto_kilitle = st.checkbox(f"{sec_yonetim_modul} modülüne ait tüm açık sınavları da otomatik kilitle", value=True, key="mod_oto_kilit")
                        if st.button(f"📦 {sec_yonetim_modul} Modülünü Arşive Al", type="primary"):
                            set_modul_arsiv(sec_yonetim_modul, True, sinavlari_kilitle=oto_kilitle)
                            st.success(f"{sec_yonetim_modul} arşive alındı! Öğretim elemanları artık bu modülü görmeyecek.")
                            st.rerun()
                    else:
                        st.write("")
                        if st.button(f"🔓 {sec_yonetim_modul} Modülünü Arşivden Çıkar (Aktifleştir)"):
                            set_modul_arsiv(sec_yonetim_modul, False, sinavlari_kilitle=False)
                            st.success(f"{sec_yonetim_modul} tekrar aktif hale getirildi.")
                            st.rerun()

            st.divider()

            if not df_sinav_durum.empty:
                def _yonetim_kademeli_sinav(key_pref, sinav_etiket):
                    tum_sk = df_sinav_durum['sinav_kodu'].tolist()
                    sk_moduller = sorted(set(s.split("_")[0] for s in tum_sk))
                    cy1, cy2, cy3 = st.columns([1, 1.2, 2])
                    with cy1:
                        s_mod = st.selectbox("1. Modül", sk_moduller, index=len(sk_moduller) - 1, key=f"{key_pref}_mod")
                    cur_y = conn.cursor()
                    cur_y.execute(
                        """
                        SELECT DISTINCT sube FROM ogrenciler WHERE modul=%s AND sube IS NOT NULL AND TRIM(sube) != ''
                        UNION
                        SELECT DISTINCT sube FROM hoca_atamalari WHERE modul=%s AND sube IS NOT NULL AND TRIM(sube) != ''
                        ORDER BY sube
                        """,
                        (s_mod, s_mod),
                    )
                    y_subeler = [r[0] for r in cur_y.fetchall()]
                    cur_y.close()
                    with cy2:
                        s_sube = st.selectbox("2. Şube", ["Tüm Şubeler"] + y_subeler, key=f"{key_pref}_sube")
                    mod_sk = [s for s in tum_sk if s.split("_")[0] == s_mod]
                    uygun_sk = mod_sk if s_sube == "Tüm Şubeler" else filtrele_sube_sinavlari(mod_sk, s_mod, s_sube)
                    with cy3:
                        if uygun_sk:
                            return st.selectbox(sinav_etiket, uygun_sk, key=f"{key_pref}_sinav")
                        st.warning(f"{s_mod} / {s_sube} için sınav bulunamadı.")
                        return None

                st.markdown("### 🔒 Sınav Kilitleme (Finalization)")
                islem_yapilacak_sinav = _yonetim_kademeli_sinav("kilit", "3. Kilidi Değiştirilecek Sınav")
                if islem_yapilacak_sinav:
                    col_kilit1, col_kilit2 = st.columns(2)
                    with col_kilit1:
                        mevcut_durum = df_sinav_durum[df_sinav_durum['sinav_kodu'] == islem_yapilacak_sinav]['kilitli'].iloc[0]
                        st.markdown(f"**Mevcut Durum:** {'🔒 KİLİTLİ (Not girilemez)' if mevcut_durum else '🟢 AÇIK (Not girilebilir)'}")
                    with col_kilit2:
                        if mevcut_durum and st.button("🔓 Sınav Kilidini Aç"):
                            conn.cursor().execute("UPDATE sinavlar SET kilitli=FALSE WHERE sinav_kodu=%s", (islem_yapilacak_sinav,))
                            conn.commit(); st.rerun()
                        elif not mevcut_durum and st.button("🔒 Sınavı Kilitle", type="primary"):
                            conn.cursor().execute("UPDATE sinavlar SET kilitli=TRUE WHERE sinav_kodu=%s", (islem_yapilacak_sinav,))
                            conn.commit(); st.rerun()
                st.divider()

                st.markdown("### ✏️ Sınav Düzenle (Ayarlar ve ToS)")
                duzenlenecek_sinav = _yonetim_kademeli_sinav("edit_exam", "3. Düzenlenecek Sınav")
                cur = conn.cursor()
                if duzenlenecek_sinav:
                    cur.execute("SELECT tolerans, kitapcik_turu FROM sinav_ayarlari WHERE sinav_kodu=%s", (duzenlenecek_sinav,))
                    ayarlar_res = cur.fetchone()

                    mevcut_tolerans = int(ayarlar_res[0]) if (ayarlar_res and ayarlar_res[0] is not None) else 6
                    mevcut_kturu = ayarlar_res[1] if (ayarlar_res and ayarlar_res[1] is not None) else "Çoklu Kitapçık (A ve B)"

                    col_e1, col_e2 = st.columns(2)
                    with col_e1: yeni_tolerans = st.number_input("Güncel Çift Okuma Tolerans Farkı", min_value=0, value=mevcut_tolerans, key=f"tol_{duzenlenecek_sinav}")
                    with col_e2: yeni_kturu = st.radio("Sınav Formatını Değiştir", ["Tek Kitapçık (Standart)", "Çoklu Kitapçık (A ve B)"], index=0 if "Tek" in mevcut_kturu else 1, key=f"kt_{duzenlenecek_sinav}")

                    df_mevcut_tos = pd.read_sql_query('SELECT ana_bolum AS "Ana Bölüm", alt_bolum AS "Alt Bölüm (A Kitapçığı Yeri)", b_grubu_karsiligi AS "B Kitapçığındaki Yeri (İsteğe Bağlı)", kazanimlar AS "Ölçülen Kazanımlar", max_puan AS "Max Puan" FROM sinav_tos WHERE sinav_kodu=%s', conn, params=(duzenlenecek_sinav,))
                    df_mevcut_tos["Max Puan"] = df_mevcut_tos["Max Puan"].astype(str).str.replace(".", ",")

                    edit_col_config = {
                        "Ana Bölüm": st.column_config.SelectboxColumn("Ana Bölüm", options=ANA_BOLUMLER, required=True),
                        "Alt Bölüm (A Kitapçığı Yeri)": st.column_config.TextColumn("Bölüm Adı / Yeri", required=True),
                        "Max Puan": st.column_config.TextColumn("Max Puan")
                    }
                    if "Çoklu" in yeni_kturu:
                        edit_col_config["B Kitapçığındaki Yeri (İsteğe Bağlı)"] = st.column_config.TextColumn("B Kitapçığındaki Yeri")
                    else:
                        edit_col_config["B Kitapçığındaki Yeri (İsteğe Bağlı)"] = None

                    st.markdown("**Güncel Belirtke Tablosu (ToS):**")
                    guncel_tos = st.data_editor(df_mevcut_tos, num_rows="dynamic", column_config=edit_col_config, use_container_width=True, key=f"edit_tos_editor_{duzenlenecek_sinav}")

                    if st.button("💾 Değişiklikleri Kaydet (Sınavı Güncelle)", type="primary"):
                        cur.execute("UPDATE sinav_ayarlari SET tolerans=%s, kitapcik_turu=%s WHERE sinav_kodu=%s", (yeni_tolerans, yeni_kturu, duzenlenecek_sinav))
                        cur.execute("DELETE FROM sinav_tos WHERE sinav_kodu=%s", (duzenlenecek_sinav,))
                        tos_data = []
                        for _, row in guncel_tos.iterrows():
                            saf_max = float(str(row.get('Max Puan', '0')).replace(',', '.'))
                            b_grubu = str(row.get('B Kitapçığındaki Yeri (İsteğe Bağlı)', '')).strip() if "Çoklu" in yeni_kturu else ""
                            tos_data.append((duzenlenecek_sinav, row['Ana Bölüm'], row['Alt Bölüm (A Kitapçığı Yeri)'], row['Ölçülen Kazanımlar'], saf_max, b_grubu))
                        if tos_data:
                            cur.executemany("INSERT INTO sinav_tos (sinav_kodu, ana_bolum, alt_bolum, kazanimlar, max_puan, b_grubu_karsiligi) VALUES (%s, %s, %s, %s, %s, %s)", tos_data)
                        conn.commit(); st.success(f"{duzenlenecek_sinav} başarıyla güncellendi!")
                st.divider()

                st.markdown("### 🗑️ Sınav Silme (Çift Güvenlikli Kalkan)")
                silinecek_sinav = _yonetim_kademeli_sinav("sil_exam", "3. Silinecek Sınav")
                if silinecek_sinav:
                    silme_onay = st.checkbox("⚠️ Bu sınavı ve öğrencilere ait tüm not kayıtlarını kalıcı olarak silmeyi onaylıyorum.")
                    silme_sifre = st.text_input("İşlemi onaylamak için giriş şifrenizi tekrar girin:", type="password")

                    if st.button("🗑️ Seçili Sınavı Tamamen Sil"):
                        if not silme_onay:
                            st.error("Lütfen yukarıdaki onay kutusunu işaretleyin.")
                        else:
                            cur.execute("SELECT sifre FROM kullanicilar WHERE kullanici_adi=%s", (st.session_state['kullanici_adi'],))
                            admin_hash = cur.fetchone()[0]
                            if sifre_dogrula(silme_sifre, admin_hash):
                                cur.execute("DELETE FROM sinavlar WHERE sinav_kodu=%s", (silinecek_sinav,))
                                conn.commit()
                                st.success(f"{silinecek_sinav} sınavı ve tüm verileri sistemden kalıcı olarak silindi!")
                                st.rerun()
                            else:
                                st.error("Şifre hatalı! Güvenlik nedeniyle silme işlemi reddedildi.")
            else:
                st.info("Sistemde kayıtlı sınav yok.")

            if st.session_state['rol'] == "Admin":
                st.divider()
                st.markdown("### 💾 Felaket Kurtarma Yedeği")
                st.download_button(label="📦 Tüm Veritabanını Excel Olarak İndir", data=get_db_backup_excel(), file_name="YDYO_Tam_Sistem_Yedegi.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")
            conn.close()

        if st.session_state['rol'] == "Admin":
            with tab_kullanici:
                st.subheader("👥 Kullanıcı Yönetimi")
                if st.session_state.get("kullanici_islem_mesaj"):
                    _k_msg = st.session_state.pop("kullanici_islem_mesaj")
                    st.success(_k_msg)
                    st.toast(_k_msg, icon="✅")

                conn = get_db_connection()
                df_kullanicilar = pd.read_sql_query("SELECT kullanici_adi, rol, isim, COALESCE(kapsam_uzmani, FALSE) AS kapsam_uzmani FROM kullanicilar ORDER BY isim", conn)

                with st.expander("➕ Yeni Kullanıcı Ekle", expanded=False):
                    with st.form("yeni_kullanici_formu", clear_on_submit=True):
                        c_k1, c_k2 = st.columns(2)
                        with c_k1:
                            yeni_k_adi = st.text_input("Kullanıcı Adı (ID)", key="new_id")
                            yeni_sifre = st.text_input("Şifre", type="password", key="new_pw")
                        with c_k2:
                            yeni_rol = st.selectbox("Rol", ["Öğretim Elemanı", "Testing", "Admin"], key="new_role")
                            yeni_isim = st.text_input("İsim (Örn: Dr. Ahmet)", key="new_name")
                        yeni_uzman = st.checkbox("🛡️ Kapsam Geçerliği Uzmanı (Bağımsız Değerlendirici)", value=False, key="new_uzman")
                        if st.form_submit_button("💾 Yeni Kullanıcıyı Kaydet", type="primary"):
                            if yeni_k_adi and yeni_sifre and yeni_isim:
                                cur = conn.cursor()
                                cur.execute("SELECT kullanici_adi FROM kullanicilar WHERE kullanici_adi=%s", (yeni_k_adi,))
                                if cur.fetchone():
                                    st.error("Bu ID zaten mevcut!")
                                else:
                                    cur.execute("INSERT INTO kullanicilar (kullanici_adi, sifre, rol, isim, kapsam_uzmani) VALUES (%s, %s, %s, %s, %s)", (yeni_k_adi, hash_sifre(yeni_sifre), yeni_rol, yeni_isim, yeni_uzman))
                                    conn.commit()
                                    st.session_state["kullanici_islem_mesaj"] = f"✅ Değişiklikler Kaydedildi! ({yeni_isim} eklendi)"
                                    st.rerun()
                            else:
                                st.warning("Tüm alanları doldurunuz.")

                with st.expander("✏️ Mevcut Kullanıcıyı Düzenle", expanded=True):
                    if not df_kullanicilar.empty:
                        duzenlenecek_kullanici = st.selectbox(
                            "Düzenlenecek Kullanıcı",
                            df_kullanicilar['kullanici_adi'].tolist(),
                            format_func=lambda x: f"{df_kullanicilar.loc[df_kullanicilar['kullanici_adi'] == x, 'isim'].iloc[0]} ({x})",
                            key="sec_duzenlenecek_kullanici",
                        )
                        mevcut_bilgi = df_kullanicilar[df_kullanicilar['kullanici_adi'] == duzenlenecek_kullanici].iloc[0]

                        with st.form(f"edit_user_form_{duzenlenecek_kullanici}"):
                            c_e1, c_e2 = st.columns(2)
                            with c_e1:
                                edit_id = st.text_input("Kullanıcı Adı (ID)", value=mevcut_bilgi['kullanici_adi'], key=f"e_id_{duzenlenecek_kullanici}")
                                edit_pw = st.text_input("Yeni Şifre (Değişmeyecekse BOŞ Bırakın)", type="password", key=f"e_pw_{duzenlenecek_kullanici}")
                            with c_e2:
                                roller = ["Öğretim Elemanı", "Testing", "Admin"]
                                edit_rol = st.selectbox("Rol", roller, index=roller.index(mevcut_bilgi['rol']) if mevcut_bilgi['rol'] in roller else 0, key=f"e_rol_{duzenlenecek_kullanici}")
                                edit_isim = st.text_input("İsim", value=mevcut_bilgi['isim'], key=f"e_isim_{duzenlenecek_kullanici}")
                            edit_uzman = st.checkbox("🛡️ Kapsam Geçerliği Uzmanı (Bağımsız Değerlendirici)", value=bool(mevcut_bilgi.get('kapsam_uzmani', False)), key=f"e_uzman_{duzenlenecek_kullanici}")

                            if st.form_submit_button("💾 Bilgileri Güncelle", type="primary"):
                                cur = conn.cursor()
                                if edit_id != duzenlenecek_kullanici:
                                    cur.execute("SELECT kullanici_adi FROM kullanicilar WHERE kullanici_adi=%s", (edit_id,))
                                    if cur.fetchone():
                                        st.error("Bu ID zaten kullanımda!")
                                        st.stop()
                                    cur.execute("UPDATE hoca_atamalari SET kullanici_adi=%s WHERE kullanici_adi=%s", (edit_id, duzenlenecek_kullanici))
                                    cur.execute("UPDATE kullanicilar SET kullanici_adi=%s, rol=%s, isim=%s, kapsam_uzmani=%s WHERE kullanici_adi=%s", (edit_id, edit_rol, edit_isim, edit_uzman, duzenlenecek_kullanici))
                                else:
                                    cur.execute("UPDATE kullanicilar SET rol=%s, isim=%s, kapsam_uzmani=%s WHERE kullanici_adi=%s", (edit_rol, edit_isim, edit_uzman, duzenlenecek_kullanici))
                                if edit_pw:
                                    cur.execute("UPDATE kullanicilar SET sifre=%s WHERE kullanici_adi=%s", (hash_sifre(edit_pw), edit_id))
                                conn.commit()
                                st.session_state["kullanici_islem_mesaj"] = f"✅ Değişiklikler Kaydedildi! ({edit_isim})"
                                st.rerun()

                st.markdown("**Sistemdeki Kullanıcılar**")
                st.dataframe(df_kullanicilar, use_container_width=True, hide_index=True)
                sil_k_adi = st.selectbox("Silinecek Kullanıcı", df_kullanicilar['kullanici_adi'].tolist() if not df_kullanicilar.empty else [])
                if st.button("Kullanıcıyı Sil") and sil_k_adi:
                    if sil_k_adi == st.session_state['kullanici_adi']:
                        st.error("Kendinizi silemezsiniz!")
                    else:
                        conn.cursor().execute("DELETE FROM kullanicilar WHERE kullanici_adi=%s", (sil_k_adi,))
                        conn.commit()
                        st.session_state["kullanici_islem_mesaj"] = f"✅ Değişiklikler Kaydedildi! ({sil_k_adi} silindi)"
                        st.rerun()
                conn.close()

            with tab_atamalar:
                if st.session_state.get("atama_islem_mesaj"):
                    _a_msg = st.session_state.pop("atama_islem_mesaj")
                    st.success(_a_msg)
                    st.toast(_a_msg, icon="✅")

                conn = get_db_connection()
                arsivli_moduller = get_arsivli_moduller(conn)
                st.markdown("### 🏫 Toplu Sınıf - Hoca Atama Merkezi")
                st.caption("Modülü seçtiğinizde öğrenci kütüğündeki tüm şubeler otomatik listelenir. Her şubeye birden fazla hoca seçip tek seferde kaydedebilirsiniz.")

                df_hocalar = pd.read_sql_query("SELECT kullanici_adi, isim FROM kullanicilar WHERE rol != 'Admin' ORDER BY isim", conn)
                hoca_dict = dict(zip(df_hocalar.kullanici_adi, df_hocalar.isim)) if not df_hocalar.empty else {}
                hoca_listesi = list(hoca_dict.keys())

                c_mod_sel, c_ek_sube = st.columns([1, 2])
                with c_mod_sel:
                    atama_modulu = st.selectbox("Atama Yapılacak Modül", ["M1", "M2", "M3", "M4", "YazOkulu", "PF"], index=1, key="toplu_atama_modul")
                with c_ek_sube:
                    ekstra_subeler_raw = st.text_input("Listede olmayan şube ekle (İsteğe bağlı, virgülle ayırın: Örn: A1S5, B1S3)", key="ekstra_sube_input")

                cur_a = conn.cursor()
                cur_a.execute("SELECT DISTINCT sube FROM ogrenciler WHERE modul=%s AND sube IS NOT NULL AND TRIM(sube) != ''", (atama_modulu,))
                kutuk_subeleri = [r[0].upper().strip() for r in cur_a.fetchall()]
                cur_a.execute("SELECT sube, kullanici_adi, COALESCE(sinif_danismani, FALSE) FROM hoca_atamalari WHERE modul=%s", (atama_modulu,))
                mevcut_mod_atamalari = cur_a.fetchall()
                cur_a.close()

                mevcut_sube_hoca = {}
                mevcut_danisman_set = set()
                for sb, ka, is_dan in mevcut_mod_atamalari:
                    sb_clean = str(sb).upper().strip()
                    mevcut_sube_hoca.setdefault(sb_clean, [])
                    if ka in hoca_dict and ka not in mevcut_sube_hoca[sb_clean]:
                        mevcut_sube_hoca[sb_clean].append(ka)
                    if is_dan:
                        mevcut_danisman_set.add((sb_clean, ka))

                ekstra_subeler = [s.upper().strip() for s in ekstra_subeler_raw.split(",") if s.strip()] if ekstra_subeler_raw else []
                tum_subeler = sorted(set(kutuk_subeleri + list(mevcut_sube_hoca.keys()) + ekstra_subeler))

                if not hoca_listesi:
                    st.warning("Sistemde atanabilecek öğretim elemanı bulunmuyor.")
                elif not tum_subeler:
                    st.info(f"**{atama_modulu}** modülünde henüz kayıtlı şube bulunamadı. Önce aşağıdan öğrenci kütüğünü yükleyebilir veya yukarıdaki kutudan şube adı ekleyebilirsiniz.")
                else:
                    with st.form(f"toplu_atama_form_{atama_modulu}"):
                        secilen_atamalar = {}
                        for sb in tum_subeler:
                            c_s1, c_s2 = st.columns([1, 4])
                            c_s1.markdown(f"<div style='padding-top:8px; font-weight:700; color:var(--heading-col, #1A365D);'>🔹 {sb}</div>", unsafe_allow_html=True)
                            secilen_atamalar[sb] = c_s2.multiselect(
                                f"{sb} Hocaları",
                                options=hoca_listesi,
                                default=mevcut_sube_hoca.get(sb, []),
                                format_func=lambda x: hoca_dict.get(x, x),
                                key=f"ms_ata_{atama_modulu}_{sb}",
                                label_visibility="collapsed",
                                placeholder="Hoca seçin (birden fazla seçilebilir)...",
                            )

                        if st.form_submit_button(f"💾 {atama_modulu} Modülü Tüm Atamalarını Tek Seferde Kaydet", type="primary", use_container_width=True):
                            cur_save = conn.cursor()
                            cur_save.execute("DELETE FROM hoca_atamalari WHERE modul=%s", (atama_modulu,))
                            yeni_kayitlar = []
                            for sb, hocalar in secilen_atamalar.items():
                                for h_id in dict.fromkeys(hocalar):
                                    yeni_kayitlar.append((atama_modulu, sb, h_id, (sb, h_id) in mevcut_danisman_set))
                            if yeni_kayitlar:
                                cur_save.executemany(
                                    "INSERT INTO hoca_atamalari (modul, sube, kullanici_adi, sinif_danismani) VALUES (%s, %s, %s, %s)",
                                    yeni_kayitlar,
                                )
                            conn.commit()
                            cur_save.close()
                            st.session_state["atama_islem_mesaj"] = f"✅ Değişiklikler Kaydedildi! ({atama_modulu} modülü: {len(tum_subeler)} şubede {len(yeni_kayitlar)} hoca ataması)"
                            st.rerun()

                # ----------------------------------------------------
                # SINIF DANIŞMANI ATAMA (NOT GİRİŞ YETKİSİ)
                # ----------------------------------------------------
                st.divider()
                st.markdown("### 🎓 Sınıf Danışmanı Atama (Not Giriş Yetkisi)")
                st.caption("Modül ve şube seçerek o şubeye atanmış hocalar arasından sınıf danışmanını işaretleyin. Yalnızca sınıf danışmanı not girişi yapabilir; diğer şube hocaları notları salt okunur olarak görüntüler.")

                with st.container(border=True):
                    cd1, cd2 = st.columns([1, 1.5])
                    with cd1:
                        dan_modul = st.selectbox(
                            "1. Modül",
                            ["M1", "M2", "M3", "M4", "YazOkulu", "PF"],
                            index=1,
                            key="danisman_modul_sec",
                        )

                    cur_d = conn.cursor()
                    cur_d.execute(
                        """
                        SELECT h.sube, h.kullanici_adi, COALESCE(k.isim, h.kullanici_adi) AS isim,
                               BOOL_OR(COALESCE(h.sinif_danismani, FALSE)) AS sinif_danismani
                        FROM hoca_atamalari h
                        LEFT JOIN kullanicilar k ON h.kullanici_adi = k.kullanici_adi
                        WHERE h.modul=%s
                        GROUP BY h.sube, h.kullanici_adi, k.isim
                        ORDER BY h.sube, isim
                        """,
                        (dan_modul,),
                    )
                    dan_rows = cur_d.fetchall()
                    cur_d.close()

                    dan_sube_map = {}
                    for sb, ka, ism, is_d in dan_rows:
                        sb_c = str(sb).upper().strip()
                        dan_sube_map.setdefault(sb_c, []).append((ka, ism, bool(is_d)))

                    dan_subeler = sorted(dan_sube_map.keys())
                    if not dan_subeler:
                        st.info(f"**{dan_modul}** modülünde henüz hoca atanmış şube bulunmuyor. Önce yukarıdan şubelere hoca atayın.")
                    else:
                        with cd2:
                            dan_sube = st.selectbox("2. Şube", dan_subeler, key="danisman_sube_sec")

                        sube_hocalari = dan_sube_map.get(dan_sube, [])
                        with st.form(f"danisman_form_{dan_modul}_{dan_sube}"):
                            st.markdown(f"**{dan_modul} — {dan_sube} Şubesine Atanmış Hocalar:**")
                            danisman_secimleri = {}
                            for ka, ism, is_d in sube_hocalari:
                                danisman_secimleri[ka] = st.checkbox(
                                    f"🎓 {ism} ({ka}) — Sınıf Danışmanı (Not Giriş Yetkili)",
                                    value=is_d,
                                    key=f"chk_dan_{dan_modul}_{dan_sube}_{ka}",
                                )

                            if st.form_submit_button("💾 Sınıf Danışmanını Kaydet", type="primary"):
                                cur_ds = conn.cursor()
                                for ka, secili_mi in danisman_secimleri.items():
                                    cur_ds.execute(
                                        "UPDATE hoca_atamalari SET sinif_danismani=%s WHERE modul=%s AND UPPER(TRIM(sube))=%s AND kullanici_adi=%s",
                                        (bool(secili_mi), dan_modul, dan_sube, ka),
                                    )
                                conn.commit()
                                cur_ds.close()
                                secilen_isimler = [ism for ka, ism, _ in sube_hocalari if danisman_secimleri.get(ka)]
                                ozet_txt = ", ".join(secilen_isimler) if secilen_isimler else "Danışman kaldırıldı"
                                st.session_state["atama_islem_mesaj"] = f"✅ Değişiklikler Kaydedildi! ({dan_modul} - {dan_sube} Sınıf Danışmanı: {ozet_txt})"
                                st.rerun()

                        with st.expander(f"📋 {dan_modul} Modülü Sınıf Danışmanı Özeti ({len(dan_subeler)} Şube)", expanded=False):
                            ozet_satirlar = []
                            for sb in dan_subeler:
                                h_list = dan_sube_map[sb]
                                tum_h_str = ", ".join(ism for _, ism, _ in h_list)
                                dan_list = [ism for _, ism, is_d in h_list if is_d]
                                dan_str = ", ".join(dan_list) if dan_list else "⚠️ Atanmadı"
                                ozet_satirlar.append({
                                    "Şube": sb,
                                    "Sınıf Danışmanı (Not Giriş Yetkili)": dan_str,
                                    "Şubedeki Tüm Hocalar": tum_h_str,
                                })
                            st.dataframe(pd.DataFrame(ozet_satirlar), use_container_width=True, hide_index=True)

                st.divider()
                st.markdown("**Öğrenci Kütüğü Yükleme Terminali**")
                kutuk_modulu = st.selectbox(
                    "Düzenlenecek Modül (Sadece seçili modülün öğrencileri güncellenir; diğer modüller korunur)",
                    ["M1", "M2", "M3", "M4", "YazOkulu", "PF", "Tümü (Tüm Modüller)"],
                    index=1,
                    key="kutuk_modul_sec",
                )
                if kutuk_modulu == "Tümü (Tüm Modüller)":
                    df_ogr_mevcut = pd.read_sql_query("SELECT ogrenci_no, ad_soyad, modul, sube FROM ogrenciler ORDER BY modul, sube, ad_soyad", conn)
                else:
                    df_ogr_mevcut = pd.read_sql_query("SELECT ogrenci_no, ad_soyad, modul, sube FROM ogrenciler WHERE modul=%s ORDER BY sube, ad_soyad", conn, params=(kutuk_modulu,))

                duzenlenen_ogr = st.data_editor(df_ogr_mevcut, num_rows="dynamic", use_container_width=True, key=f"ogr_editor_{kutuk_modulu}")

                if st.button("Öğrenci Kütüğünü Kaydet", type="primary"):
                    cur = conn.cursor()
                    if kutuk_modulu == "Tümü (Tüm Modüller)":
                        cur.execute("DELETE FROM ogrenciler")
                        ogr_data = [
                            (str(r['ogrenci_no']).strip(), str(r['ad_soyad']).strip(), str(r['modul']).strip(), str(r['sube']).strip().upper())
                            for _, r in duzenlenen_ogr.iterrows()
                            if pd.notnull(r['ogrenci_no']) and str(r['ogrenci_no']).strip() != ""
                        ]
                    else:
                        cur.execute("DELETE FROM ogrenciler WHERE modul=%s", (kutuk_modulu,))
                        ogr_data = [
                            (str(r['ogrenci_no']).strip(), str(r['ad_soyad']).strip(), kutuk_modulu, str(r['sube']).strip().upper())
                            for _, r in duzenlenen_ogr.iterrows()
                            if pd.notnull(r['ogrenci_no']) and str(r['ogrenci_no']).strip() != ""
                        ]
                    if ogr_data:
                        cur.executemany("INSERT INTO ogrenciler (ogrenci_no, ad_soyad, modul, sube) VALUES (%s, %s, %s, %s)", ogr_data)
                    conn.commit()
                    st.success(f"Öğrenci kütüğü ({kutuk_modulu}) başarıyla güncellendi! ({len(ogr_data)} kayıt)")

                conn.close()

        with tab_rapor:
            render_analitik_raporlar()

    elif st.session_state['rol'] == "Öğretim Elemanı":
        render_hoca_paneli()

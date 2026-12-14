import io
import os
import streamlit as st
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLImage
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image
from reportlab.lib.utils import ImageReader
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib import colors

from db_utils import get_db_connection, get_arsivli_moduller, filtrele_sube_sinavlari
from rapor_motoru import FONT_HEADING, FONT_BODY, FONT_BODY_MED, pdf_txt

DAVIS_SECENEKLERI = [
    "4 - Tamamen Uygun",
    "3 - Hafif Revizyon Gerekli (Uygun)",
    "2 - Ciddi Revizyon Gerekli",
    "1 - Uygun Değil",
]
DAVIS_MAP_TO_INT = {s: int(s[0]) for s in DAVIS_SECENEKLERI}
DAVIS_INT_TO_STR = {int(s[0]): s for s in DAVIS_SECENEKLERI}

ANA_BOLUMLER_LIST = [
    "Listening", "Reading", "Grammar", "Vocabulary",
    "Use of English", "Functional Language", "Writing", "Speaking"
]


def _normalize_makro_beceri(bolum_adi: str) -> str:
    ad = str(bolum_adi or "").strip()
    low = ad.lower()
    if low.startswith("listening"):
        return "Listening"
    if low.startswith("reading"):
        return "Reading"
    if low.startswith("speaking"):
        return "Speaking"
    if low.startswith("writing"):
        return "Writing"
    if low.startswith("grammar"):
        return "Grammar"
    if low.startswith("vocabulary"):
        return "Vocabulary"
    if "use of english" in low:
        return "Use of English"
    if "functional" in low:
        return "Functional Language"
    return ad


def _is_ikincil_okuma(ana_bolum: str, alt_bolum: str = "") -> bool:
    txt = f"{ana_bolum} {alt_bolum}".lower()
    ikincil_isaretler = [
        "2. okuma", "3. okuma", "2nd", "3rd",
        "2. hoca", "3. hoca", "rater 2", "rater 3",
        "okuma 2", "okuma 3", "(2)", "(3)"
    ]
    return any(m in txt for m in ikincil_isaretler)


def _kpi_cards_html(items):
    cols = len(items)
    cards = "".join(
        f'<div class="{"c-kpi-card accent" if is_accent else "c-kpi-card"}">'
        f'<div class="c-kpi-lbl">{lbl}</div>'
        f'<div class="c-kpi-val">{val}</div>'
        f'</div>'
        for lbl, val, is_accent in items
    )
    return f'<div class="c-kpi-grid" style="grid-template-columns: repeat({cols}, 1fr);">{cards}</div>'


def _ensure_atama_table(cur):
    cur.execute("""
        CREATE TABLE IF NOT EXISTS kapsam_uzman_atamalari (
            sinav_kodu TEXT NOT NULL,
            uzman_id TEXT NOT NULL,
            PRIMARY KEY (sinav_kodu, uzman_id)
        );
    """)


def _create_kapsam_excel(sinav_kodu, df_rapor, s_cvi, n_uzman):
    wb = Workbook()
    ws = wb.active
    ws.title = "Kapsam Geçerliği"
    ws.views.sheetView[0].showGridLines = False

    headers = list(df_rapor.columns)
    num_cols = max(len(headers), 6)
    last_col = get_column_letter(num_cols)

    fill_navy = PatternFill(start_color="1A365D", end_color="1A365D", fill_type="solid")
    fill_zebra = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    fill_white = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    fill_green = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    fill_red = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    fill_kpi = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")

    font_uni = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    font_sub = Font(name="Calibri", size=9.5, color="CBD5E1")
    font_th = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
    font_td = Font(name="Calibri", size=9, color="1E293B")
    font_td_bold = Font(name="Calibri", size=9, bold=True, color="1A365D")
    font_green = Font(name="Calibri", size=9, bold=True, color="166534")
    font_red = Font(name="Calibri", size=9, bold=True, color="991B1B")
    font_kpi_lbl = Font(name="Calibri", size=8, bold=True, color="64748B")
    font_kpi_val = Font(name="Calibri", size=12, bold=True, color="1A365D")
    font_kpi_orange = Font(name="Calibri", size=12, bold=True, color="E84C0F")

    thin = Side(border_style="thin", color="E2E8F0")
    med_orange = Side(border_style="medium", color="E84C0F")
    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.row_dimensions[1].height = 26
    ws.row_dimensions[2].height = 18
    for r in [1, 2]:
        for c in range(1, num_cols + 1):
            cell = ws.cell(row=r, column=c)
            cell.fill = fill_navy
            if r == 2:
                cell.border = Border(bottom=med_orange)

    logo_added = False
    if os.path.exists("logo.png"):
        try:
            xl_img = XLImage("logo.png")
            ratio = xl_img.width / float(xl_img.height) if xl_img.height else 1.0
            xl_img.height = 42
            xl_img.width = int(42 * ratio)
            ws.add_image(xl_img, "A1")
            logo_added = True
        except Exception:
            logo_added = False

    sc = "B" if logo_added else "A"
    ws.merge_cells(f"{sc}1:{last_col}1")
    ws.merge_cells(f"{sc}2:{last_col}2")
    ws[f"{sc}1"] = f"KTO KARATAY UNIVERSITY  |  {sinav_kodu.replace('_', ' ')} CONTENT VALIDITY REPORT"
    ws[f"{sc}1"].font = font_uni
    ws[f"{sc}1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws[f"{sc}2"] = "Department of Foreign Languages | Testing and Evaluation Office (Davis & Lawshe Analysis)"
    ws[f"{sc}2"].font = font_sub
    ws[f"{sc}2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    gecen = int((df_rapor["Karar"] == "Uygun").sum()) if "Karar" in df_rapor.columns else 0
    revize = int((df_rapor["Karar"] != "Uygun").sum()) if "Karar" in df_rapor.columns else 0
    ws.row_dimensions[4].height = 18
    ws.row_dimensions[5].height = 22
    kpis = [
        ("S-CVI (DAVIS ORT.)", f"{s_cvi:.3f}", True),
        ("UZMAN SAYISI (N)", str(n_uzman), False),
        ("UYGUN BÖLÜM", str(gecen), False),
        ("REVİZE EDİLMELİ", str(revize), False),
    ]
    for idx, (lbl, val, is_p) in enumerate(kpis, start=1):
        c1 = ws.cell(row=4, column=idx, value=lbl)
        c1.font, c1.fill, c1.alignment, c1.border = font_kpi_lbl, fill_kpi, Alignment(horizontal="center", vertical="center"), border_cell
        c2 = ws.cell(row=5, column=idx, value=val)
        c2.font, c2.fill, c2.alignment, c2.border = (font_kpi_orange if is_p else font_kpi_val), fill_white, Alignment(horizontal="center", vertical="center"), border_cell

    h_row = 7
    ws.row_dimensions[h_row].height = 26
    for c_i, h in enumerate(headers, start=1):
        cell = ws.cell(row=h_row, column=c_i, value=h)
        cell.font, cell.fill, cell.border = font_th, fill_navy, border_cell
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    curr = h_row + 1
    for r_i, (_, row) in enumerate(df_rapor.iterrows()):
        ws.row_dimensions[curr].height = 22
        r_fill = fill_zebra if r_i % 2 == 1 else fill_white
        for c_i, col in enumerate(headers, start=1):
            val = row[col]
            cell = ws.cell(row=curr, column=c_i, value=val)
            cell.fill, cell.border, cell.font = r_fill, border_cell, font_td
            if col in ["Bölüm", "Ölçülen Kazanım", "Uzman Notları"]:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                if col == "Bölüm":
                    cell.font = font_td_bold
            elif col == "Karar":
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if str(val) == "Uygun":
                    cell.fill, cell.font = fill_green, font_green
                else:
                    cell.fill, cell.font = fill_red, font_red
            else:
                cell.alignment = Alignment(horizontal="center", vertical="center")
        curr += 1

    widths = {1: 24, 2: 32, 3: 10, 4: 10, 5: 12, 6: 13, 7: 13, 8: 16, 9: 30}
    for c_i in range(1, num_cols + 1):
        ws.column_dimensions[get_column_letter(c_i)].width = widths.get(c_i, 14)

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def _create_kapsam_pdf(sinav_kodu, df_rapor, s_cvi, n_uzman):
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), rightMargin=26, leftMargin=26, topMargin=24, bottomMargin=34)
    elements = []

    st_uni = ParagraphStyle('KU', fontName=FONT_HEADING, fontSize=12, leading=14, textColor=colors.white)
    st_dept = ParagraphStyle('KD', fontName=FONT_BODY, fontSize=8.5, leading=11, textColor=colors.HexColor("#CBD5E1"))
    st_ex = ParagraphStyle('KE', fontName=FONT_HEADING, fontSize=11, leading=13, textColor=colors.white, alignment=2)
    st_sub = ParagraphStyle('KS', fontName=FONT_BODY_MED, fontSize=7.5, leading=10, textColor=colors.HexColor("#FDBA74"), alignment=2)
    st_th = ParagraphStyle('KTH', fontName=FONT_HEADING, fontSize=7.5, leading=9.5, textColor=colors.white, alignment=1)
    st_th_l = ParagraphStyle('KTHL', fontName=FONT_HEADING, fontSize=7.5, leading=9.5, textColor=colors.white, alignment=0)
    st_td = ParagraphStyle('KTD', fontName=FONT_BODY, fontSize=7.5, leading=9.5, textColor=colors.HexColor("#1E293B"))
    st_td_c = ParagraphStyle('KTDC', fontName=FONT_BODY_MED, fontSize=7.5, leading=9.5, textColor=colors.HexColor("#1E293B"), alignment=1)

    sol = [Paragraph("KTO KARATAY UNIVERSITY", st_uni), Paragraph("Department of Foreign Languages | Testing and Evaluation Office", st_dept)]
    sag = [Paragraph(pdf_txt(sinav_kodu.replace("_", " ")), st_ex), Paragraph("CONTENT VALIDITY REPORT (DAVIS & LAWSHE)", st_sub)]

    if os.path.exists("logo.png"):
        try:
            ir = ImageReader("logo.png")
            iw, ih = ir.getSize()
            lh = 30
            lw = min(lh * (iw / float(ih)), 95)
            b_data = [[Image("logo.png", width=lw, height=lh), sol, sag]]
            b_w = [lw + 10, 790 - (lw + 10) - 220, 220]
        except Exception:
            b_data, b_w = [[sol, sag]], [570, 220]
    else:
        b_data, b_w = [[sol, sag]], [570, 220]

    banner = Table(b_data, colWidths=b_w)
    banner.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, -1), colors.HexColor("#1A365D")),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 9),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 9),
        ('LEFTPADDING', (0, 0), (0, -1), 10),
        ('RIGHTPADDING', (-1, 0), (-1, -1), 10),
        ('LINEBELOW', (0, 0), (-1, 0), 2.5, colors.HexColor("#E84C0F")),
    ]))
    elements.append(banner)
    elements.append(Spacer(1, 10))

    gecen = int((df_rapor["Karar"] == "Uygun").sum())
    revize = int((df_rapor["Karar"] != "Uygun").sum())
    summary = Paragraph(
        pdf_txt(f"S-CVI (Davis Ortalamasi): {s_cvi:.3f}  |  Bagimsiz Uzman Sayisi (N): {n_uzman}  |  Uygun Bolum: {gecen}  |  Revize Edilmeli: {revize}"),
        ParagraphStyle('Sum', fontName=FONT_HEADING, fontSize=9, textColor=colors.HexColor("#1A365D"))
    )
    elements.append(summary)
    elements.append(Spacer(1, 8))

    t_data = [[
        Paragraph("BOLUM", st_th_l),
        Paragraph("OLCULEN KAZANIM", st_th_l),
        Paragraph("MAX", st_th),
        Paragraph("N", st_th),
        Paragraph("3-4 PUAN", st_th),
        Paragraph("I-CVI (DAVIS)", st_th),
        Paragraph("CVR (LAWSHE)", st_th),
        Paragraph("KARAR", st_th),
        Paragraph("UZMAN NOTLARI", st_th_l),
    ]]
    for _, r in df_rapor.iterrows():
        t_data.append([
            Paragraph(pdf_txt(r["Bölüm"]), st_td),
            Paragraph(pdf_txt(r["Ölçülen Kazanım"]), st_td),
            Paragraph(str(r["Max Puan"]), st_td_c),
            Paragraph(str(r["Uzman (N)"]), st_td_c),
            Paragraph(str(r["3-4 Veren"]), st_td_c),
            Paragraph(f"{r['I-CVI (Davis)']:.3f}", st_td_c),
            Paragraph(f"{r['CVR (Lawshe)']:.3f}", st_td_c),
            Paragraph(pdf_txt(r["Karar"]), st_td_c),
            Paragraph(pdf_txt(r["Uzman Notları"]), st_td),
        ])

    tbl = Table(t_data, colWidths=[115, 175, 36, 30, 48, 62, 62, 72, 190], repeatRows=1)
    style = [
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor("#1A365D")),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 5),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
        ('LEFTPADDING', (0, 0), (-1, -1), 5),
        ('RIGHTPADDING', (0, 0), (-1, -1), 5),
        ('LINEBELOW', (0, 1), (-1, -1), 0.4, colors.HexColor("#E2E8F0")),
    ]
    for i in range(1, len(t_data)):
        if i % 2 == 0:
            style.append(('BACKGROUND', (0, i), (-1, i), colors.HexColor("#F8FAFC")))
        karar_txt = df_rapor.iloc[i - 1]["Karar"]
        if karar_txt == "Uygun":
            style.append(('BACKGROUND', (7, i), (7, i), colors.HexColor("#DCFCE7")))
        else:
            style.append(('BACKGROUND', (7, i), (7, i), colors.HexColor("#FEE2E2")))
    tbl.setStyle(TableStyle(style))
    elements.append(tbl)

    doc.build(elements)
    buf.seek(0)
    return buf


# =========================================================
# 1. BAĞIMSIZ UZMAN DEĞERLENDİRME EKRANI (HOCA PANELİ)
# =========================================================
def render_uzman_kapsam_ekrani():
    st.markdown(
        '<div class="c-header-bar">'
        '<div><div class="c-header-title">🛡️ Kapsam Geçerliği Uzman Değerlendirme Paneli</div>'
        '<div class="c-header-sub">Bağımsız Alan Uzmanı Görüşü (Davis 4\'lü Ölçek) · Diğer uzmanların puanları gizlidir</div></div>'
        '<div><span class="c-badge-open">● Kapsam Uzmanı</span></div>'
        '</div>',
        unsafe_allow_html=True,
    )

    conn = get_db_connection()
    cur = conn.cursor()
    _ensure_atama_table(cur)
    conn.commit()

    arsivli_moduller = get_arsivli_moduller(conn)
    uzman_id = st.session_state["kullanici_adi"]

    cur.execute(
        """
        SELECT a.sinav_kodu
        FROM kapsam_uzman_atamalari a
        INNER JOIN sinavlar s ON a.sinav_kodu = s.sinav_kodu
        WHERE a.uzman_id = %s
        ORDER BY a.sinav_kodu
        """,
        (uzman_id,),
    )
    atanan_sinavlar = [r[0] for r in cur.fetchall() if r[0].split("_")[0] not in arsivli_moduller]

    if not atanan_sinavlar:
        st.info("ℹ️ Şu an için tarafınıza atanmış aktif bir kapsam geçerliği değerlendirmesi bulunmamaktadır.")
        cur.close()
        conn.close()
        return

    with st.container(border=True):
        sec_sinav = st.selectbox("Size Atanan Değerlendirilecek Sınav", atanan_sinavlar, key="uzman_kapsam_sinav")

    df_tos = pd.read_sql_query(
        "SELECT ana_bolum, alt_bolum, kazanimlar, max_puan FROM sinav_tos WHERE sinav_kodu=%s",
        conn,
        params=(sec_sinav,),
    )
    if df_tos.empty:
        st.warning("Bu sınav için henüz Belirtke Tablosu (ToS) tanımlanmamış.")
        cur.close()
        conn.close()
        return

    cur.execute(
        "SELECT tos_key, puan, yorum FROM kapsam_degerlendirmeleri WHERE sinav_kodu=%s AND uzman_id=%s",
        (sec_sinav, uzman_id),
    )
    mevcut_puanlar = {r[0]: (int(r[1]), str(r[2] or "")) for r in cur.fetchall()}

    st.info(
        "**Ölçek Rehberi (Davis):** `4` Tamamen Uygun · `3` Hafif Revizyon Gerekli (Uygun) · "
        "`2` Ciddi Revizyon Gerekli · `1` Uygun Değil. Değerlendirmeniz diğer uzmanlara gizlidir."
    )

    satirlar = []
    seen = set()
    for _, r in df_tos.iterrows():
        t_key = f"{r['ana_bolum']} - {r['alt_bolum']}"
        if t_key in seen:
            continue
        seen.add(t_key)
        p_int, yrm = mevcut_puanlar.get(t_key, (4, ""))
        satirlar.append({
            "Bölüm": t_key,
            "Ölçülen Kazanım": str(r["kazanimlar"] or ""),
            "Max Puan": float(r["max_puan"]),
            "Değerlendirme (Davis)": DAVIS_INT_TO_STR.get(p_int, DAVIS_SECENEKLERI[0]),
            "Revizyon Notu (İsteğe Bağlı)": yrm,
        })

    df_form = pd.DataFrame(satirlar)
    durum_mesaj = (
        f"✅ Bu sınav için daha önce kayıtlı değerlendirmeniz var ({len(mevcut_puanlar)} bölüm). Dilerseniz güncelleyebilirsiniz."
        if mevcut_puanlar
        else "📝 Bu sınav için henüz değerlendirme kaydetmediniz."
    )
    st.caption(durum_mesaj)

    with st.form(f"uzman_davis_form_{sec_sinav}"):
        edited = st.data_editor(
            df_form,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Bölüm": st.column_config.TextColumn("Bölüm", disabled=True),
                "Ölçülen Kazanım": st.column_config.TextColumn("Ölçülen Kazanım", disabled=True),
                "Max Puan": st.column_config.NumberColumn("Max Puan", disabled=True),
                "Değerlendirme (Davis)": st.column_config.SelectboxColumn(
                    "Değerlendirme (Davis)", options=DAVIS_SECENEKLERI, required=True
                ),
                "Revizyon Notu (İsteğe Bağlı)": st.column_config.TextColumn("Revizyon Notu (İsteğe Bağlı)"),
            },
        )
        if st.form_submit_button("💾 Bağımsız Değerlendirmemi Kaydet", type="primary", use_container_width=True):
            kayitlar = []
            for _, row in edited.iterrows():
                p_val = DAVIS_MAP_TO_INT.get(str(row["Değerlendirme (Davis)"]), 4)
                y_val = str(row["Revizyon Notu (İsteğe Bağlı)"] or "").strip()
                kayitlar.append((sec_sinav, row["Bölüm"], uzman_id, p_val, y_val))
            cur.executemany(
                """
                INSERT INTO kapsam_degerlendirmeleri (sinav_kodu, tos_key, uzman_id, puan, yorum, guncelleme)
                VALUES (%s, %s, %s, %s, %s, CURRENT_TIMESTAMP)
                ON CONFLICT (sinav_kodu, tos_key, uzman_id)
                DO UPDATE SET puan = EXCLUDED.puan, yorum = EXCLUDED.yorum, guncelleme = CURRENT_TIMESTAMP;
                """,
                kayitlar,
            )
            conn.commit()
            st.success("Değerlendirmeniz güvenle kaydedildi! Teşekkürler.")
            st.rerun()

    cur.close()
    conn.close()


# =========================================================
# 2. ADMIN / TESTING MODERATÖR EKRANI (ANALİTİK RAPORLAR)
# =========================================================
def render_admin_kapsam_analizi():
    tab_uzman, tab_atama, tab_mufredat = st.tabs([
        "📊 Uzman Görüşü Analizi (Davis & Lawshe)",
        "👥 Sınav – Uzman Atamaları",
        "📚 Müfredat – Sınav Eşleştirme Matrisi",
    ])

    conn = get_db_connection()
    cur = conn.cursor()
    _ensure_atama_table(cur)
    conn.commit()

    # ----------------------------------------------------
    # ALT SEKME A: DAVIS & LAWSHE RAPORU + PUAN SIFIRLAMA
    # ----------------------------------------------------
    with tab_uzman:
        cur.execute("SELECT sinav_kodu FROM sinavlar ORDER BY sinav_kodu")
        sinavlar = [r[0] for r in cur.fetchall()]
        if not sinavlar:
            st.warning("Sistemde kayıtlı sınav yok.")
        else:
            sec_sinav = None
            with st.container(border=True):
                kg_moduller = sorted(set(s.split("_")[0] for s in sinavlar))
                ck1, ck2, ck3 = st.columns([1, 1.2, 2])
                with ck1:
                    kg_mod = st.selectbox("1. Modül", kg_moduller, index=len(kg_moduller) - 1, key="kg_admin_mod")
                cur.execute(
                    """
                    SELECT DISTINCT sube FROM ogrenciler WHERE modul=%s AND sube IS NOT NULL AND TRIM(sube) != ''
                    UNION
                    SELECT DISTINCT sube FROM hoca_atamalari WHERE modul=%s AND sube IS NOT NULL AND TRIM(sube) != ''
                    ORDER BY sube
                    """,
                    (kg_mod, kg_mod),
                )
                kg_subeler = [r[0] for r in cur.fetchall()]
                with ck2:
                    kg_sube = st.selectbox("2. Şube", ["Tüm Şubeler"] + kg_subeler, key="kg_admin_sube")
                mod_sinavlari = [s for s in sinavlar if s.split("_")[0] == kg_mod]
                filtreli_sinavlar = mod_sinavlari if kg_sube == "Tüm Şubeler" else filtrele_sube_sinavlari(mod_sinavlari, kg_mod, kg_sube)
                with ck3:
                    if filtreli_sinavlar:
                        sec_sinav = st.selectbox("3. Analiz Edilecek Sınav", filtreli_sinavlar, key="kg_admin_sinav")
                    else:
                        st.warning(f"{kg_mod} / {kg_sube} için sınav bulunamadı.")
            if not sec_sinav:
                cur.close(); conn.close()
                return

            df_tos = pd.read_sql_query(
                "SELECT ana_bolum, alt_bolum, kazanimlar, max_puan FROM sinav_tos WHERE sinav_kodu=%s",
                conn,
                params=(sec_sinav,),
            )
            df_deg = pd.read_sql_query(
                """
                SELECT d.tos_key, d.uzman_id, COALESCE(k.isim, d.uzman_id) AS uzman_isim, d.puan, d.yorum
                FROM kapsam_degerlendirmeleri d
                LEFT JOIN kullanicilar k ON d.uzman_id = k.kullanici_adi
                WHERE d.sinav_kodu=%s
                """,
                conn,
                params=(sec_sinav,),
            )

            cur.execute(
                """
                SELECT a.uzman_id, COALESCE(k.isim, a.uzman_id)
                FROM kapsam_uzman_atamalari a
                LEFT JOIN kullanicilar k ON a.uzman_id = k.kullanici_adi
                WHERE a.sinav_kodu = %s
                ORDER BY COALESCE(k.isim, a.uzman_id)
                """,
                (sec_sinav,),
            )
            atanmis_uzmanlar = cur.fetchall()
            katilan_idler = set(df_deg["uzman_id"].unique()) if not df_deg.empty else set()

            if atanmis_uzmanlar:
                durum_rozetleri = " · ".join(
                    f"{'✅' if uid in katilan_idler else '⏳'} {isim}"
                    for uid, isim in atanmis_uzmanlar
                )
                tamam_say = sum(1 for uid, _ in atanmis_uzmanlar if uid in katilan_idler)
                st.caption(f"**Bu Sınava Atanan Uzmanlar ({tamam_say}/{len(atanmis_uzmanlar)}):** {durum_rozetleri}")
            else:
                st.warning("⚠️ Bu sınava henüz kapsam uzmanı atanmamış. Sağdaki **👥 Sınav – Uzman Atamaları** sekmesinden uzman atayabilirsiniz.")

            if df_deg.empty:
                st.info("Bu sınav için henüz uzman değerlendirmesi girilmemiş. Atanan uzmanlar kendi panellerinden puanlama yaptıkça sonuçlar burada otomatik hesaplanır.")
            else:
                n_uzman = int(df_deg["uzman_id"].nunique())
                satirlar = []
                seen = set()
                for _, r in df_tos.iterrows():
                    t_key = f"{r['ana_bolum']} - {r['alt_bolum']}"
                    if t_key in seen:
                        continue
                    seen.add(t_key)
                    sub = df_deg[df_deg["tos_key"] == t_key]
                    n_item = len(sub)
                    if n_item == 0:
                        continue
                    uygun_say = int((sub["puan"] >= 3).sum())
                    i_cvi = uygun_say / float(n_item)
                    cvr = (uygun_say - (n_item / 2.0)) / (n_item / 2.0)
                    karar = "Uygun" if i_cvi >= 0.80 else "Revize Edilmeli"
                    notlar = " | ".join(
                        f"{x['uzman_isim']}: {x['yorum']}"
                        for _, x in sub.iterrows()
                        if str(x["yorum"] or "").strip()
                    )
                    satirlar.append({
                        "Bölüm": t_key,
                        "Ölçülen Kazanım": str(r["kazanimlar"] or ""),
                        "Max Puan": float(r["max_puan"]),
                        "Uzman (N)": n_item,
                        "3-4 Veren": uygun_say,
                        "I-CVI (Davis)": round(i_cvi, 3),
                        "CVR (Lawshe)": round(cvr, 3),
                        "Karar": karar,
                        "Uzman Notları": notlar if notlar else "-",
                    })

                df_rapor = pd.DataFrame(satirlar)
                if not df_rapor.empty:
                    s_cvi = float(df_rapor["I-CVI (Davis)"].mean())
                    gecen = int((df_rapor["Karar"] == "Uygun").sum())
                    revize = int((df_rapor["Karar"] != "Uygun").sum())

                    st.markdown(
                        _kpi_cards_html([
                            ("S-CVI (Davis Ort.)", f"{s_cvi:.3f}", True),
                            ("Katılan Uzman (N)", str(n_uzman), False),
                            ("Uygun Bölüm (≥ 0.80)", str(gecen), False),
                            ("Revize Edilmeli", str(revize), False),
                        ]),
                        unsafe_allow_html=True,
                    )

                    def _renk(val):
                        if val == "Uygun":
                            return "background-color: #DCFCE7; color: #166534; font-weight: bold;"
                        return "background-color: #FEE2E2; color: #991B1B; font-weight: bold;"

                    try:
                        styler = df_rapor.style.map(_renk, subset=["Karar"])
                    except AttributeError:
                        styler = df_rapor.style.applymap(_renk, subset=["Karar"])
                    st.dataframe(styler, use_container_width=True, hide_index=True)

                    c_dl1, c_dl2 = st.columns(2)
                    with c_dl1:
                        xl_buf = _create_kapsam_excel(sec_sinav, df_rapor, s_cvi, n_uzman)
                        st.download_button(
                            "📥 Kapsam Geçerliği Raporu (Excel)",
                            data=xl_buf,
                            file_name=f"{sec_sinav}_Kapsam_Gecerligi.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            type="primary",
                            use_container_width=True,
                        )
                    with c_dl2:
                        pdf_buf = _create_kapsam_pdf(sec_sinav, df_rapor, s_cvi, n_uzman)
                        st.download_button(
                            "📄 Kapsam Geçerliği Raporu (PDF)",
                            data=pdf_buf,
                            file_name=f"{sec_sinav}_Kapsam_Gecerligi.pdf",
                            mime="application/pdf",
                            use_container_width=True,
                        )

                # Değerlendirme Sıfırlama / Deneme Temizleme
                with st.expander("🗑️ Deneme / Uzman Değerlendirmesi Sıfırla", expanded=False):
                    uzman_isim_map = dict(zip(df_deg["uzman_id"], df_deg["uzman_isim"]))
                    c_r1, c_r2 = st.columns([2, 1])
                    with c_r1:
                        sil_secim = st.selectbox(
                            "Sıfırlanacak Kayıt",
                            ["TÜM UZMANLAR (Bu sınavın tüm değerlendirmeleri)"] + list(uzman_isim_map.keys()),
                            format_func=lambda x: x if x.startswith("TÜM") else f"{uzman_isim_map.get(x, x)} ({x})",
                            key=f"kg_reset_sel_{sec_sinav}",
                        )
                    onay_sil = st.checkbox(
                        f"⚠️ {sec_sinav} sınavına ait seçili uzman değerlendirmesini kalıcı olarak silmeyi onaylıyorum.",
                        key=f"kg_reset_chk_{sec_sinav}",
                    )
                    if st.button("🗑️ Seçili Değerlendirmeyi Sıfırla", key=f"kg_reset_btn_{sec_sinav}"):
                        if not onay_sil:
                            st.error("Lütfen önce onay kutusunu işaretleyin.")
                        else:
                            if sil_secim.startswith("TÜM"):
                                cur.execute("DELETE FROM kapsam_degerlendirmeleri WHERE sinav_kodu=%s", (sec_sinav,))
                            else:
                                cur.execute(
                                    "DELETE FROM kapsam_degerlendirmeleri WHERE sinav_kodu=%s AND uzman_id=%s",
                                    (sec_sinav, sil_secim),
                                )
                            conn.commit()
                            st.success("Seçili değerlendirme kaydı sıfırlandı!")
                            st.rerun()

    # ----------------------------------------------------
    # ALT SEKME B: SINAV – UZMAN ATAMALARI (TOPLU MATRİS)
    # ----------------------------------------------------
    with tab_atama:
        st.caption("Her sınavı hangi bağımsız kapsam uzmanlarının değerlendireceğini seçip tek seferde kaydedin. Uzmanlar kendi ekranlarında yalnızca kendilerine atanan sınavları görür.")
        arsivli_moduller = get_arsivli_moduller(conn)
        cur.execute("SELECT kullanici_adi, isim, rol FROM kullanicilar ORDER BY isim")
        uzman_rows = cur.fetchall()
        uzman_dict = {r[0]: f"{r[1]} ({r[2]})" if r[2] != "Öğretim Elemanı" else r[1] for r in uzman_rows}
        uzman_listesi = list(uzman_dict.keys())

        cur.execute("SELECT sinav_kodu FROM sinavlar ORDER BY sinav_kodu")
        tum_sinavlar = [r[0] for r in cur.fetchall()]
        arsiv_goster = st.checkbox("Arşivlenmiş modüllerin sınavlarını da göster", value=False, key="kg_atama_arsiv")
        gosterilecek_sinavlar = tum_sinavlar if arsiv_goster else [s for s in tum_sinavlar if s.split("_")[0] not in arsivli_moduller]

        if not uzman_listesi:
            st.warning("⚠️ Sistemde kayıtlı kullanıcı bulunamadı.")
        elif not gosterilecek_sinavlar:
            st.info("Atama yapılabilecek aktif sınav bulunmamaktadır.")
        else:
            cur.execute("SELECT sinav_kodu, uzman_id FROM kapsam_uzman_atamalari")
            mevcut_atama_map = {}
            for sk, uid in cur.fetchall():
                mevcut_atama_map.setdefault(sk, [])
                if uid in uzman_dict and uid not in mevcut_atama_map[sk]:
                    mevcut_atama_map[sk].append(uid)

            with st.form("kg_toplu_uzman_atama_form"):
                secilen_map = {}
                for sk in gosterilecek_sinavlar:
                    c_a1, c_a2 = st.columns([1.3, 3.7])
                    c_a1.markdown(f"<div style='padding-top:8px; font-weight:700; color:#1A365D;'>📝 {sk}</div>", unsafe_allow_html=True)
                    secilen_map[sk] = c_a2.multiselect(
                        f"{sk} Uzmanları",
                        options=uzman_listesi,
                        default=mevcut_atama_map.get(sk, []),
                        format_func=lambda x: uzman_dict.get(x, x),
                        key=f"kg_ms_{sk}",
                        label_visibility="collapsed",
                        placeholder="Bu sınavı değerlendirecek uzmanları seçin...",
                    )

                if st.form_submit_button("💾 Tüm Sınav – Uzman Atamalarını Kaydet", type="primary", use_container_width=True):
                    tum_atanan_uzmanlar = set()
                    for sk, u_list in secilen_map.items():
                        cur.execute("DELETE FROM kapsam_uzman_atamalari WHERE sinav_kodu=%s", (sk,))
                        tekil = list(dict.fromkeys(u_list))
                        tum_atanan_uzmanlar.update(tekil)
                        yeni_rows = [(sk, uid) for uid in tekil]
                        if yeni_rows:
                            cur.executemany(
                                "INSERT INTO kapsam_uzman_atamalari (sinav_kodu, uzman_id) VALUES (%s, %s)",
                                yeni_rows,
                            )
                    if tum_atanan_uzmanlar:
                        cur.execute(
                            "UPDATE kullanicilar SET kapsam_uzmani = TRUE WHERE kullanici_adi = ANY(%s)",
                            (list(tum_atanan_uzmanlar),),
                        )
                    conn.commit()
                    st.success("Sınav – Kapsam Uzmanı atamaları kaydedildi ve seçilen hocaların uzman panelleri otomatik aktifleştirildi!")
                    st.rerun()

    # ----------------------------------------------------
    # ALT SEKME C: MÜFREDAT - SINAV EŞLEŞTİRME MATRİSİ
    # ----------------------------------------------------
    with tab_mufredat:
        st.caption("Modül ve Kur bazlı hedef müfredat (pacing) ağırlıklarını tanımlayın; sistem seçili sınavın gerçek puan dağılımıyla otomatik karşılaştırır.")
        with st.container(border=True):
            c_m1, c_m2 = st.columns(2)
            with c_m1:
                muf_modul = st.selectbox("Modül", ["M1", "M2", "M3", "M4", "YazOkulu"], index=1, key="muf_mod")
            with c_m2:
                muf_kur = st.selectbox("Kur", ["A1", "A2", "B1", "B2", "PF"], key="muf_kur")

        df_muf = pd.read_sql_query(
            "SELECT ana_bolum, kazanim, hedef_agirlik FROM mufredat_kazanimlari WHERE modul=%s AND kur=%s ORDER BY id",
            conn,
            params=(muf_modul, muf_kur),
        )
        df_muf = df_muf.rename(columns={
            "ana_bolum": "Ana Bölüm",
            "kazanim": "Hedef Kazanım / Konu",
            "hedef_agirlik": "Hedef Ağırlık (%)",
        })
        if not df_muf.empty:
            df_muf["Ana Bölüm"] = df_muf["Ana Bölüm"].apply(_normalize_makro_beceri)
        if df_muf.empty:
            df_muf = pd.DataFrame({
                "Ana Bölüm": ["Grammar", "Vocabulary"],
                "Hedef Kazanım / Konu": ["Present Simple / Continuous", "Unit 1-2 Target Lexis"],
                "Hedef Ağırlık (%)": [50.0, 50.0],
            })

        with st.expander(f"✏️ {muf_modul} {muf_kur} Müfredat Kazanım Havuzunu Düzenle", expanded=False):
            edited_muf = st.data_editor(
                df_muf,
                num_rows="dynamic",
                use_container_width=True,
                column_config={
                    "Ana Bölüm": st.column_config.SelectboxColumn("Ana Bölüm", options=ANA_BOLUMLER_LIST, required=True),
                    "Hedef Kazanım / Konu": st.column_config.TextColumn("Hedef Kazanım / Konu", required=True),
                    "Hedef Ağırlık (%)": st.column_config.NumberColumn("Hedef Ağırlık (%)", min_value=0.0, max_value=100.0, step=1.0),
                },
                key=f"muf_ed_{muf_modul}_{muf_kur}",
            )
            if st.button("💾 Müfredat Havuzunu Kaydet", type="primary", key=f"save_muf_{muf_modul}_{muf_kur}"):
                cur.execute("DELETE FROM mufredat_kazanimlari WHERE modul=%s AND kur=%s", (muf_modul, muf_kur))
                m_rows = []
                for _, r in edited_muf.iterrows():
                    if pd.notnull(r["Ana Bölüm"]) and str(r["Hedef Kazanım / Konu"] or "").strip():
                        m_rows.append((muf_modul, muf_kur, str(r["Ana Bölüm"]).strip(), str(r["Hedef Kazanım / Konu"]).strip(), float(r["Hedef Ağırlık (%)"] or 0)))
                if m_rows:
                    cur.executemany(
                        "INSERT INTO mufredat_kazanimlari (modul, kur, ana_bolum, kazanim, hedef_agirlik) VALUES (%s, %s, %s, %s, %s)",
                        m_rows,
                    )
                conn.commit()
                st.success(f"{muf_modul} {muf_kur} müfredat havuzu kaydedildi! ({len(m_rows)} kazanım)")
                st.rerun()

        cur.execute("SELECT sinav_kodu FROM sinavlar WHERE sinav_kodu LIKE %s ORDER BY sinav_kodu", (f"{muf_modul}_{muf_kur}_%",))
        eslesen_sinavlar = [r[0] for r in cur.fetchall()]
        if not eslesen_sinavlar:
            st.info(f"**{muf_modul}_{muf_kur}** için tanımlanmış sınav bulunamadı.")
        else:
            sec_m_sinav = st.selectbox("Karşılaştırılacak Sınavı Seçin", eslesen_sinavlar, key="muf_sinav_sec")
            df_tos_m = pd.read_sql_query("SELECT ana_bolum, alt_bolum, kazanimlar, max_puan FROM sinav_tos WHERE sinav_kodu=%s", conn, params=(sec_m_sinav,))
            if not df_tos_m.empty and not df_muf.empty:
                # Çift okuma (2. Okuma / 3. Okuma / 2nd / 3rd) satırlarını ağırlık hesabında mükerrer sayma
                df_tos_eff = df_tos_m[
                    ~df_tos_m.apply(lambda r: _is_ikincil_okuma(r["ana_bolum"], r.get("alt_bolum", "")), axis=1)
                ].copy()
                if df_tos_eff.empty:
                    df_tos_eff = df_tos_m.copy()

                df_tos_eff["makro_bolum"] = df_tos_eff["ana_bolum"].apply(_normalize_makro_beceri)
                df_muf_norm = df_muf.copy()
                df_muf_norm["makro_bolum"] = df_muf_norm["Ana Bölüm"].apply(_normalize_makro_beceri)

                toplam_sinav_puan = float(df_tos_eff["max_puan"].sum()) or 1.0
                hedef_grup = df_muf_norm.groupby("makro_bolum")["Hedef Ağırlık (%)"].sum().to_dict()
                gercek_grup = (df_tos_eff.groupby("makro_bolum")["max_puan"].sum() / toplam_sinav_puan * 100.0).to_dict()
                tum_bolumler = sorted(set(list(hedef_grup.keys()) + list(gercek_grup.keys())))

                karsilastirma = []
                for b in tum_bolumler:
                    h_ag = round(float(hedef_grup.get(b, 0.0)), 1)
                    g_ag = round(float(gercek_grup.get(b, 0.0)), 1)
                    fark = round(g_ag - h_ag, 1)
                    if h_ag > 0 and g_ag == 0:
                        durum = "Kapsanmamış"
                    elif abs(fark) <= 5.0:
                        durum = "Dengeli"
                    elif fark > 5.0:
                        durum = "Ağırlık Fazla"
                    else:
                        durum = "Ağırlık Eksik"
                    karsilastirma.append({
                        "Ana Bölüm": b,
                        "Hedef Müfredat (%)": h_ag,
                        "Sınav Ağırlığı (%)": g_ag,
                        "Sapma (%)": fark,
                        "Durum": durum,
                    })

                df_kars = pd.DataFrame(karsilastirma)
                kapsanan_say = int((df_kars["Durum"] != "Kapsanmamış").sum())
                st.markdown(
                    _kpi_cards_html([
                        ("Kapsanan Bölüm", f"{kapsanan_say} / {len(df_kars)}", True),
                        ("Sınav Toplam Puanı", f"{toplam_sinav_puan:g}", False),
                        ("Kapsanmayan Bölüm", str(int((df_kars["Durum"] == "Kapsanmamış").sum())), False),
                    ]),
                    unsafe_allow_html=True,
                )
                st.dataframe(df_kars, use_container_width=True, hide_index=True)

    cur.close()
    conn.close()

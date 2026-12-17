import streamlit as st
import pandas as pd
import io
from db_utils import get_db_connection, filtrele_sube_sinavlari, get_arsivli_moduller, is_kapsam_uzmani
from kapsam_gecerliligi import render_uzman_kapsam_ekrani


def _to_float_safe(val):
    s = str(val if val is not None else "").strip().replace(",", ".")
    if s in ["", "nan", "None", "<NA>"]:
        return 0.0
    try:
        return float(s)
    except Exception:
        return 0.0


def _has_entry(val):
    s = str(val if val is not None else "").strip()
    return s not in ["", "nan", "None", "<NA>"]


def _is_girdi(val):
    if val is None:
        return True
    if isinstance(val, bool):
        return val
    s = str(val).strip().lower()
    if s in ["false", "0", "0.0", "no", "hayır", "hayir"]:
        return False
    return True


def _is_score_entered(raw_val, num_val):
    if not _has_entry(raw_val):
        return False
    if num_val > 0:
        return True
    # Kullanıcının bilerek "0" girmesi ile önceki kayıttan kalan boş "0,0" değerini ayır
    return str(raw_val).strip() == "0"


def _format_score_display(raw_val, empty_if_zero_float=False):
    if raw_val is None:
        return ""
    s = str(raw_val).strip()
    if s in ["", "nan", "None", "<NA>"]:
        return ""
    if empty_if_zero_float and s in ["0.0", "0,0"]:
        return ""
    if s == "0":
        return "0"
    try:
        v = float(s.replace(",", "."))
        if v == 0.0 and empty_if_zero_float:
            return ""
        return f"{v:g}".replace(".", ",")
    except Exception:
        return s.replace(".", ",")


def _cift_okuma_etiket(c1: str) -> str:
    ana = c1.split(" - ")[0].strip()
    low = ana.lower()
    if "speaking" in low:
        return "Speaking (Ort.)"
    if "writing" in low:
        return "Writing (Ort.)"
    for tag in ["(1. Okuma)", "1. Okuma", "1.Okuma", "1st", "1. Hoca", "1. Değerlendirme", "(1)", "Okuma 1", "Rater 1"]:
        ana = ana.replace(tag, "").strip()
    return f"{ana} (Ort.)" if ana else "Çift Okuma (Ort.)"


def _tespit_cift_okumalar(current_tos_cols, max_puan_sozlugu):
    """
    ToS sütunlarındaki tüm çift okuma (Speaking, Writing vb.) çiftlerini tespit eder.
    ToS'ta 3. okuma sütunu tanımlı olmasa bile otomatik tutarlı bir sanal 3. okuma anahtarı üretir.
    Döner: (cift_ort_etiketler, islenenler, c3_max_map, sanal_c3_sutunlar)
      - cift_ort_etiketler: [(ort_etiket, col1, col2, col3), ...]
      - islenenler: set (col1, col2, col3 - gerçek + sanal tüm çift okuma sütunları)
      - c3_max_map: {col3: float max puan}
      - sanal_c3_sutunlar: [ToS'ta olmayıp otomatik oluşturulan col3 sütun adları]
    """
    isaretler = [
        ("1. Okuma", "2. Okuma", "3. Okuma"),
        ("(1. Okuma)", "(2. Okuma)", "(3. Okuma)"),
        ("1.Okuma", "2.Okuma", "3.Okuma"),
        ("1st", "2nd", "3rd"),
        ("1. Hoca", "2. Hoca", "3. Hoca"),
        ("1. Değerlendirme", "2. Değerlendirme", "3. Değerlendirme"),
        ("(1)", "(2)", "(3)"),
        ("Okuma 1", "Okuma 2", "Okuma 3"),
        ("Rater 1", "Rater 2", "Rater 3"),
        (" 1 ", " 2 ", " 3 "),
        (" 1", " 2", " 3"),
        ("1.", "2.", "3."),
    ]
    ucuncu_isaretler = ["3. okuma", "3.okuma", "3rd", "3. hoca", "3. değerlendirme", "(3)", "okuma 3", "rater 3", "hakem"]
    lower_key_map = {k.lower(): k for k in max_puan_sozlugu.keys()}

    cift_okumalar = []
    islenenler = set()
    c3_max_map = {}
    sanal_c3_sutunlar = []

    for col1 in current_tos_cols:
        if col1 in islenenler:
            continue
        c2_match, c3_match, sanal_c3_aday = None, None, None
        for m1, m2, m3 in isaretler:
            if m1 in col1:
                hedef_c2 = col1.replace(m1, m2)
                hedef_c3 = col1.replace(m1, m3)
                gercek_c2 = hedef_c2 if hedef_c2 in max_puan_sozlugu else lower_key_map.get(hedef_c2.lower())
                if gercek_c2 and gercek_c2 != col1 and gercek_c2 not in islenenler:
                    c2_match = gercek_c2
                    sanal_c3_aday = hedef_c3
                    gercek_c3 = hedef_c3 if hedef_c3 in max_puan_sozlugu else lower_key_map.get(hedef_c3.lower())
                    if gercek_c3 and gercek_c3 not in (col1, c2_match) and gercek_c3 not in islenenler:
                        c3_match = gercek_c3
                    break

        # Alternatif: Hem Ana Bölüm (1st/2nd) hem Alt Bölüm (Inst 1/Inst 2) birlikte değiştiyse de eşleştir
        if c2_match is None and " - " in col1:
            ana1, alt1 = col1.split(" - ", 1)
            for m1, m2, m3 in isaretler[:9]:
                if m1 in ana1:
                    ana2 = ana1.replace(m1, m2)
                    ana3 = ana1.replace(m1, m3)
                    alt2_adaylari = [alt1]
                    if "1" in alt1:
                        alt2_adaylari.append(alt1.replace("1", "2"))
                    for alt2 in alt2_adaylari:
                        hedef_c2 = f"{ana2} - {alt2}"
                        gercek_c2 = hedef_c2 if hedef_c2 in max_puan_sozlugu else lower_key_map.get(hedef_c2.lower())
                        if gercek_c2 and gercek_c2 != col1 and gercek_c2 not in islenenler:
                            c2_match = gercek_c2
                            alt3 = alt1.replace("1", "3") if "1" in alt1 else alt1
                            sanal_c3_aday = f"{ana3} - {alt3}"
                            gercek_c3 = sanal_c3_aday if sanal_c3_aday in max_puan_sozlugu else lower_key_map.get(sanal_c3_aday.lower())
                            if gercek_c3 and gercek_c3 not in (col1, c2_match) and gercek_c3 not in islenenler:
                                c3_match = gercek_c3
                            break
                    if c2_match:
                        break

        # 3. okuma sütunu ToS'ta farklı alt bölüm adıyla tanımlandıysa aynı becerideki 3. okuma sütununu yakala
        if c2_match and c3_match is None:
            beceri_low = "speaking" if "speaking" in col1.lower() else ("writing" if "writing" in col1.lower() else "")
            if beceri_low:
                for cand in current_tos_cols:
                    if cand in islenenler or cand in (col1, c2_match):
                        continue
                    cl = cand.lower()
                    if beceri_low in cl and any(u in cl for u in ucuncu_isaretler):
                        c3_match = cand
                        break

        if c2_match:
            if c3_match is None:
                c3_name = sanal_c3_aday
                if not c3_name or c3_name in (col1, c2_match) or c3_name in max_puan_sozlugu or c3_name in islenenler:
                    c3_name = f"{_cift_okuma_etiket(col1).replace(' (Ort.)', '').strip()} - 3. Okuma"
                c3_match = c3_name
                sanal_c3_sutunlar.append(c3_match)
                c3_max_map[c3_match] = max(max_puan_sozlugu[col1], max_puan_sozlugu[c2_match])
            else:
                c3_max_map[c3_match] = float(max_puan_sozlugu[c3_match])

            cift_okumalar.append((col1, c2_match, c3_match))
            islenenler.update([col1, c2_match, c3_match])

    cift_ort_etiketler = []
    kullanilan_etiket = set()
    for col1, col2, col3 in cift_okumalar:
        etk = _cift_okuma_etiket(col1)
        if etk in kullanilan_etiket:
            etk = f"{etk} ({col1.split('-')[-1].strip()})"
        kullanilan_etiket.add(etk)
        cift_ort_etiketler.append((etk, col1, col2, col3))

    return cift_ort_etiketler, islenenler, c3_max_map, sanal_c3_sutunlar


def _hesapla_cift_okuma_ort(row, c1, c2, c3, tolerans):
    """
    Çift okuma ortalama hesabı. Döner: (ortalama_puan, tamamlandi_mi)
    - |v1 - v2| <= tolerans -> (v1 + v2) / 2
    - |v1 - v2| > tolerans ve 3. okuma girilmişse:
        * En yakın olan not ile ortalaması alınır.
        * Tam ortadaysa (|v3 - v1| == |v3 - v2|) yüksek olan not ile ortalaması alınır.
    - |v1 - v2| > tolerans ve 3. okuma girilmemişse -> (v1 + v2) / 2, tamamlandi_mi = False
    """
    raw1 = row.get(c1, "")
    raw2 = row.get(c2, "")
    v1 = _to_float_safe(raw1)
    v2 = _to_float_safe(raw2)
    has1 = _is_score_entered(raw1, v1)
    has2 = _is_score_entered(raw2, v2)

    if not (has1 and has2):
        if has1 and not has2:
            return round(v1, 2), False
        if has2 and not has1:
            return round(v2, 2), False
        return 0.0, False

    if round(abs(v1 - v2), 4) > tolerans:
        raw3 = row.get(c3, "") if c3 else ""
        v3 = _to_float_safe(raw3) if c3 else 0.0
        has3 = bool(c3) and _is_score_entered(raw3, v3)
        if not has3:
            return round((v1 + v2) / 2.0, 2), False
        diff1 = round(abs(v3 - v1), 4)
        diff2 = round(abs(v3 - v2), 4)
        if diff1 < diff2:
            return round((v3 + v1) / 2.0, 2), True
        elif diff2 < diff1:
            return round((v3 + v2) / 2.0, 2), True
        else:
            return round((v3 + max(v1, v2)) / 2.0, 2), True
    return round((v1 + v2) / 2.0, 2), True


def _recalc_sinav_notlari(df_to_save, current_tos_cols, diger_sutunlar, cift_ort_etiketler, sanal_c3_set, tolerans):
    """
    Tüm öğrencilerin toplam Sınav Notu değerini güvenli biçimde yeniden hesaplar.
    Çift okuma alt sütunları (1., 2. ve 3. okuma) ASLA ham olarak toplama eklenmez;
    her çift okuma becerisi için yalnızca hesaplanan tek ortalama puan eklenir.
    Döner: (guncel_df, bekleyen_tol_say)
    """
    all_c3_cols = {c3 for _, _, _, c3 in cift_ort_etiketler if c3}
    numeric_cols = [c for c in current_tos_cols if c not in all_c3_cols]

    for col in numeric_cols:
        if col not in df_to_save.columns:
            df_to_save[col] = 0.0
        df_to_save[col] = pd.to_numeric(
            df_to_save[col].astype(str).str.replace(",", ".").replace(["", "nan", "None", "<NA>"], "0"),
            errors="coerce",
        ).fillna(0.0)

    for c3 in all_c3_cols:
        if c3 not in df_to_save.columns:
            df_to_save[c3] = ""
        else:
            df_to_save[c3] = df_to_save[c3].astype(object)

    df_to_save["Sınav Notu"] = 0.0
    bekleyen_tol_say = 0

    for idx, row in df_to_save.iterrows():
        if not _is_girdi(row.get("Sınava Girdi", True)):
            for col in numeric_cols:
                df_to_save.at[idx, col] = 0.0
            for c3 in all_c3_cols:
                df_to_save.at[idx, c3] = "" if c3 in sanal_c3_set else 0.0
            df_to_save.at[idx, "Sınav Notu"] = 0.0
            continue

        ogrenci_toplam = 0.0

        # Sadece tek okuma (çift okuma dışı) bölümleri ekle
        for col in diger_sutunlar:
            ogrenci_toplam += _to_float_safe(df_to_save.at[idx, col])

        # Çift okuma bölümleri: her beceri için SADECE tek ortalama eklenir
        for _, col1, col2, col3 in cift_ort_etiketler:
            v1 = _to_float_safe(df_to_save.at[idx, col1])
            v2 = _to_float_safe(df_to_save.at[idx, col2])
            has1 = _is_score_entered(df_to_save.at[idx, col1], v1)
            has2 = _is_score_entered(df_to_save.at[idx, col2], v2)

            # 1. ve 2. okuma artık tolerans içindeyse (veya eksikse) eski 3. okuma kalıntısını temizle
            if not (has1 and has2 and round(abs(v1 - v2), 4) > tolerans):
                df_to_save.at[idx, col3] = "" if col3 in sanal_c3_set else 0.0
            else:
                raw3 = df_to_save.at[idx, col3]
                v3 = _to_float_safe(raw3)
                if _is_score_entered(raw3, v3):
                    df_to_save.at[idx, col3] = round(v3, 2) if v3 > 0 else "0"
                else:
                    df_to_save.at[idx, col3] = "" if col3 in sanal_c3_set else 0.0
                    bekleyen_tol_say += 1

            ort_p, _ = _hesapla_cift_okuma_ort(df_to_save.loc[idx], col1, col2, col3, tolerans)
            ogrenci_toplam += ort_p

        df_to_save.at[idx, "Sınav Notu"] = round(ogrenci_toplam, 2)

    return df_to_save, bekleyen_tol_say


def _build_obs_excel(df_kayitli: pd.DataFrame) -> io.BytesIO:
    obs_listesi = []
    if "Ogrenci_No" in df_kayitli.columns and "Sınav Notu" in df_kayitli.columns:
        for _, row in df_kayitli.iterrows():
            ogr_no = str(row["Ogrenci_No"]).strip()
            notu = row["Sınav Notu"]
            if ogr_no and ogr_no.lower() != "nan":
                obs_listesi.append({"Öğrenci No": ogr_no, "Notu": notu})
    df_obs = pd.DataFrame(obs_listesi).sort_values(by="Öğrenci No") if obs_listesi else pd.DataFrame(columns=["Öğrenci No", "Notu"])
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_obs.to_excel(writer, index=False, sheet_name="OBS_Aktarim")
    buffer.seek(0)
    return buffer


def render_hoca_paneli():
    if is_kapsam_uzmani(st.session_state.get('kullanici_adi', '')):
        t_not, t_kapsam = st.tabs(['✍️ Sınav Not Girişi', '🛡️ Kapsam Geçerliği Değerlendirmesi'])
        with t_kapsam:
            render_uzman_kapsam_ekrani()
        with t_not:
            _render_hoca_not_girisi()
    else:
        _render_hoca_not_girisi()


def _render_hoca_not_girisi():
    conn = get_db_connection()
    cur = conn.cursor()

    try:
        cur.execute(
            """
            SELECT modul, sube, BOOL_OR(COALESCE(sinif_danismani, FALSE)) AS sinif_danismani
            FROM hoca_atamalari
            WHERE kullanici_adi=%s
            GROUP BY modul, sube
            ORDER BY modul, sube
            """,
            (st.session_state['kullanici_adi'],),
        )
        tum_atamalar = cur.fetchall()
    except Exception:
        conn.rollback()
        cur.execute("SELECT DISTINCT modul, sube, FALSE FROM hoca_atamalari WHERE kullanici_adi=%s ORDER BY modul, sube", (st.session_state['kullanici_adi'],))
        tum_atamalar = cur.fetchall()

    arsivli_moduller = get_arsivli_moduller(conn)
    hoca_atamalari = [(m, s, bool(d)) for m, s, d in tum_atamalar if m not in arsivli_moduller]

    if not hoca_atamalari:
        if tum_atamalar:
            st.info("ℹ️ Aktif modülde size tanımlanmış bir şube bulunmamaktadır. Önceki modüllere ait kayıtlar arşive alınmıştır.")
        else:
            st.error("⚠️ Size tanımlanmış herhangi bir şube ataması bulunmamaktadır.")
        cur.close(); conn.close()
        st.stop()

    cur.execute("SELECT sinav_kodu, kilitli FROM sinavlar ORDER BY sinav_kodu")
    sinav_data = cur.fetchall()
    if not sinav_data:
        st.warning("Sistemde açık sınav bulunmuyor.")
        cur.close(); conn.close()
        st.stop()

    tum_sinav_kodlari = [row[0] for row in sinav_data if row[0].split("_")[0] not in arsivli_moduller]
    sinav_kilit_durumlari = {row[0]: row[1] for row in sinav_data}

    sube_map = {}
    sube_secenekleri = []
    for m, s, is_d in hoca_atamalari:
        etiket = f"{m} - {s} · {'🎓 Sınıf Danışmanı' if is_d else '👁️ Salt Okunur'}"
        sube_secenekleri.append(etiket)
        sube_map[etiket] = (m, s, is_d)

    with st.container(border=True):
        col_sel1, col_sel2 = st.columns([1.2, 1.8])
        with col_sel1:
            secilen_sube_etiket = st.selectbox("Sorumlu Olduğunuz Şube", sube_secenekleri)
        ilgili_modul, secilen_sube, is_danisman = sube_map[secilen_sube_etiket]

        sube_sinavlari = filtrele_sube_sinavlari(tum_sinav_kodlari, ilgili_modul, secilen_sube)
        if not sube_sinavlari:
            st.warning(f"⚠️ **{secilen_sube}** şubesine ({ilgili_modul}) tanımlı aktif bir sınav bulunmamaktadır.")
            cur.close(); conn.close()
            st.stop()

        with col_sel2:
            secilen_islem_sinavi = st.selectbox("Şubeye Ait Sınav", sube_sinavlari)
    is_locked = sinav_kilit_durumlari.get(secilen_islem_sinavi, False)
    is_readonly = is_locked or (not is_danisman)

    sinav_temiz_baslik = secilen_islem_sinavi.replace("_", " ")
    if is_locked:
        durum_badge = '<span class="c-badge-locked">🔒 KİLİTLİ</span>'
    elif not is_danisman:
        durum_badge = '<span class="c-badge-readonly">👁️ Salt Okunur</span>'
    else:
        durum_badge = '<span class="c-badge-open">● Not Girişine Açık</span>'

    st.markdown(f"""
    <div class="c-header-bar">
        <div>
            <div class="c-header-title">{sinav_temiz_baslik}  —  {secilen_sube} Şubesi</div>
            <div class="c-header-sub">Department of Foreign Languages | Hızlı Veri Giriş Terminali</div>
        </div>
        <div>{durum_badge}</div>
    </div>
    """, unsafe_allow_html=True)

    if not is_danisman:
        st.info("👁️ **Salt Okunur Görünüm:** Bu şubede sınıf danışmanı olarak tanımlı olmadığınız için notları yalnızca görüntüleyebilirsiniz. Not girişi ve değişiklik yetkisi şube danışmanına aittir.")

    cur.execute("SELECT tolerans, kitapcik_turu FROM sinav_ayarlari WHERE sinav_kodu=%s", (secilen_islem_sinavi,))
    ayarlar_res = cur.fetchone()
    tolerans = int(ayarlar_res[0]) if (ayarlar_res and ayarlar_res[0] is not None) else 6
    kitapcik_turu = ayarlar_res[1] if (ayarlar_res and ayarlar_res[1] is not None) else "Çoklu Kitapçık (A ve B)"
    is_multi_booklet = "Çoklu" in kitapcik_turu

    try:
        rubrik_df = pd.read_sql_query("SELECT ana_bolum, alt_bolum, max_puan, b_grubu_karsiligi FROM sinav_tos WHERE sinav_kodu=%s", conn, params=(secilen_islem_sinavi,))
    except Exception:
        rubrik_df = pd.read_sql_query("SELECT ana_bolum, alt_bolum, max_puan FROM sinav_tos WHERE sinav_kodu=%s", conn, params=(secilen_islem_sinavi,))
        rubrik_df['b_grubu_karsiligi'] = ""

    current_tos_cols = list(dict.fromkeys([f"{r['ana_bolum']} - {r['alt_bolum']}" for _, r in rubrik_df.iterrows()]))
    max_puan_sozlugu = {f"{r['ana_bolum']} - {r['alt_bolum']}": float(r['max_puan']) for _, r in rubrik_df.iterrows()}

    # Sınıf hocasından gizlenecek çift okuma alt sütunları (gerçek + sanal 3. okuma dahil)
    cift_ort_etiketler, islenenler, c3_max_map, sanal_c3_sutunlar = _tespit_cift_okumalar(current_tos_cols, max_puan_sozlugu)
    gizli_cift_sutunlar = set(islenenler)
    sanal_c3_set = set(sanal_c3_sutunlar)

    cift_bolum_adlari = list(dict.fromkeys(
        etk.replace(" (Ort.)", "").strip() for etk, _, _, _ in cift_ort_etiketler
    ))
    tek_okuma_ozel = []
    for _col in max_puan_sozlugu.keys():
        if _col in gizli_cift_sutunlar:
            continue
        _low = _col.lower()
        if "writing" in _low and "Writing" not in tek_okuma_ozel:
            tek_okuma_ozel.append("Writing")
        elif "speaking" in _low and "Speaking" not in tek_okuma_ozel:
            tek_okuma_ozel.append("Speaking")

    bilgi_maddeleri = []
    if cift_bolum_adlari:
        if len(cift_bolum_adlari) == 1:
            bilgi_maddeleri.append(
                f"• **{cift_bolum_adlari[0]}** bölümü çift değerlendiricili olduğundan not girişi **Ölçme ve Değerlendirme Ofisi** tarafından yapılacaktır; "
                "tabloda yalnızca salt okunur ortalama puanı görebilirsiniz."
            )
        else:
            bilgi_maddeleri.append(
                f"• **{' ve '.join(cift_bolum_adlari)}** bölümleri çift değerlendiricili olduğundan not girişleri **Ölçme ve Değerlendirme Ofisi** tarafından yapılacaktır; "
                "tabloda yalnızca salt okunur ortalama puanları görebilirsiniz."
            )

    if tek_okuma_ozel:
        if len(tek_okuma_ozel) == 1:
            bilgi_maddeleri.append(
                f"• **{tek_okuma_ozel[0]}** bölümü tek okuma olarak yapılandırıldığından not girişinin diğer bölümlerle birlikte tarafınızca yapılması gerekmektedir."
            )
        else:
            bilgi_maddeleri.append(
                f"• **{' ve '.join(tek_okuma_ozel)}** bölümleri tek okuma olarak yapılandırıldığından not girişlerinin diğer bölümlerle birlikte tarafınızca yapılması gerekmektedir."
            )

    if cift_bolum_adlari:
        bilgi_maddeleri.append(
            "• Tüm bölüm notları eksiksiz tamamlandığında alttaki **OBS İçin Excel İndir** butonu otomatik olarak aktifleşecektir."
        )

    ort_mesaj = ("ℹ️ **Sınav Not Girişi Bilgilendirmesi:**\n\n" + "\n".join(bilgi_maddeleri)) if bilgi_maddeleri else None

    safe_b_map = {}
    reverse_b_map = {}
    for _, row in rubrik_df.iterrows():
        a_name = f"{row['ana_bolum']} - {row['alt_bolum']}"
        b_karsi_raw = str(row.get('b_grubu_karsiligi', '')).strip()

        if b_karsi_raw.lower() in ['nan', 'none', '']:
            safe_b_map[a_name] = a_name
            reverse_b_map[a_name] = a_name
        elif is_multi_booklet:
            b_name = f"{row['ana_bolum']} - {b_karsi_raw}"
            safe_b_map[a_name] = b_name
            reverse_b_map[b_name] = a_name
        else:
            safe_b_map[a_name] = a_name
            reverse_b_map[a_name] = a_name

    cur.execute("SELECT veri_json FROM notlar WHERE sinav_kodu=%s AND sube=%s", (secilen_islem_sinavi, secilen_sube))
    kaydedilmis_veri = cur.fetchone()

    base_cols = ["Ogrenci_No", "Ad_Soyad", "Sınava Girdi", "Kitapçık", "Sınav Notu"]
    valid_saved_cols = set(current_tos_cols) | set(base_cols) | set(gizli_cift_sutunlar)

    if kaydedilmis_veri:
        df_giris = pd.read_json(io.StringIO(kaydedilmis_veri[0]))
        df_giris.columns = [str(c).strip() for c in df_giris.columns]
        df_giris = df_giris.loc[:, ~df_giris.columns.duplicated()]

        if "Sınava Girdi" not in df_giris.columns: df_giris.insert(2, "Sınava Girdi", True)
        if "Kitapçık" not in df_giris.columns: df_giris.insert(3, "Kitapçık", "A")

        old_cols = [c for c in df_giris.columns if c not in valid_saved_cols]
        if old_cols:
            for nc in current_tos_cols:
                if nc not in df_giris.columns: df_giris[nc] = ""
            old_speak = sorted([c for c in old_cols if 'speaking' in c.lower() and c.lower() != 'nan'])
            new_speak = sorted([c for c in current_tos_cols if 'speaking' in c.lower()])
            if len(old_speak) == len(new_speak) and len(old_speak) > 0:
                for oc, nc in zip(old_speak, new_speak):
                    df_giris[nc] = df_giris[oc].fillna('')
            df_giris.drop(columns=old_cols, inplace=True, errors='ignore')
    else:
        gercek_ogrenciler = pd.read_sql_query('SELECT ogrenci_no AS "Ogrenci_No", ad_soyad AS "Ad_Soyad" FROM ogrenciler WHERE modul=%s AND sube=%s', conn, params=(ilgili_modul, secilen_sube))
        df_giris = gercek_ogrenciler.copy() if not gercek_ogrenciler.empty else pd.DataFrame(columns=["Ogrenci_No", "Ad_Soyad"])
        df_giris.insert(2, "Sınava Girdi", True)
        df_giris.insert(3, "Kitapçık", "A")
        df_giris["Sınav Notu"] = 0.0

    for nc in current_tos_cols:
        if nc not in df_giris.columns:
            df_giris[nc] = ""
        else:
            df_giris[nc] = df_giris[nc].apply(lambda x: str(x).replace(".", ",") if pd.notnull(x) else "")
    for sc3 in sanal_c3_sutunlar:
        if sc3 not in df_giris.columns:
            df_giris[sc3] = ""
        else:
            df_giris[sc3] = df_giris[sc3].apply(lambda x: _format_score_display(x, empty_if_zero_float=True))

    # Sınıf hocasının düzenleyeceği sütunlar (çift okuma alt sütunları hariç)
    hoca_skill_cols = [c for c in current_tos_cols if c not in gizli_cift_sutunlar]
    ort_col_names = [etk for etk, _, _, _ in cift_ort_etiketler]

    # Salt-okunur ortalama sütunlarını ve OBS hazırlık durumunu hesapla
    obs_hazir = False
    obs_engel_nedeni = ""

    if not df_giris.empty:
        for etk, c1, c2, c3 in cift_ort_etiketler:
            df_giris[etk] = [
                _hesapla_cift_okuma_ort(r, c1, c2, c3, tolerans)[0] if bool(r.get("Sınava Girdi", True)) else 0.0
                for _, r in df_giris.iterrows()
            ]

    total_ogr = len(df_giris)
    if total_ogr > 0:
        df_giris["Sınav Notu"] = pd.to_numeric(df_giris["Sınav Notu"], errors='coerce').fillna(0.0)
        girdi_mask = df_giris["Sınava Girdi"].apply(lambda x: False if str(x).strip().lower() in ["false", "0", "0.0"] or x is False else True)
        girmeyen_ogr = int((~girdi_mask).sum()) if kaydedilmis_veri else 0
        graded_ogr = int((girdi_mask & (df_giris['Sınav Notu'] > 0)).sum())
        islenen_ogr = graded_ogr + girmeyen_ogr
        tamamlanma_yuzdesi = min(int(round((islenen_ogr / total_ogr) * 100)), 100)
        sube_ort_str = f"{df_giris[girdi_mask & (df_giris['Sınav Notu'] > 0)]['Sınav Notu'].mean():.1f}" if graded_ogr > 0 else "0.0"
        max_not_str = f"{df_giris[girdi_mask]['Sınav Notu'].max():.1f}" if graded_ogr > 0 else "0.0"
        ilerleme_detay = f" ({graded_ogr} Not + {girmeyen_ogr} Girmedi)" if girmeyen_ogr > 0 else ""

        st.markdown(
            f'<div class="c-kpi-grid">'
            f'<div class="c-kpi-card accent"><div class="c-kpi-lbl">Şube Ortalaması</div><div class="c-kpi-val">{sube_ort_str}</div></div>'
            f'<div class="c-kpi-card"><div class="c-kpi-lbl">En Yüksek Not</div><div class="c-kpi-val">{max_not_str}</div></div>'
            f'<div class="c-kpi-card"><div class="c-kpi-lbl">İşlenen / Kayıtlı</div><div class="c-kpi-val">{islenen_ogr} / {total_ogr}</div></div>'
            f'</div>',
            unsafe_allow_html=True,
        )
        st.progress(tamamlanma_yuzdesi, text=f"Sınıf Notlandırma İlerlemesi: %{tamamlanma_yuzdesi}{ilerleme_detay}")

        # OBS Excel İndirme Kilidi Kontrolü
        if not kaydedilmis_veri:
            obs_hazir = False
            obs_engel_nedeni = "OBS Excel çıktısı alabilmek için önce notları buluta kaydetmelisiniz."
        else:
            aktif_rows = df_giris[df_giris["Sınava Girdi"] == True]
            if aktif_rows.empty:
                obs_hazir = True
            else:
                eksik_hoca = 0
                if hoca_skill_cols:
                    for _, r in aktif_rows.iterrows():
                        if all(_to_float_safe(r.get(c, 0)) == 0.0 for c in hoca_skill_cols):
                            eksik_hoca += 1

                eksik_cift = 0
                if cift_ort_etiketler:
                    for _, r in aktif_rows.iterrows():
                        for _, c1, c2, c3 in cift_ort_etiketler:
                            _, ok_mi = _hesapla_cift_okuma_ort(r, c1, c2, c3, tolerans)
                            if not ok_mi:
                                eksik_cift += 1
                                break

                if eksik_hoca > 0:
                    obs_hazir = False
                    obs_engel_nedeni = f"Şubede sınava giren {eksik_hoca} öğrencinin henüz not girişi tamamlanmamış. Tüm notlar kaydedildiğinde OBS Excel butonu aktif olacaktır."
                elif eksik_cift > 0:
                    obs_hazir = False
                    obs_engel_nedeni = f"Speaking / Writing çift okuma girişleri ({eksik_cift} öğrenci) henüz tamamlanmadığı için OBS Excel çıktısı pasiftir. Tüm not girişleri tamamlandığında otomatik açılacaktır."
                else:
                    obs_hazir = True

    def _hesapla_ve_kaydet(girilen_notlar_df):
        hatalar = []
        df_to_save = df_giris.drop(columns=ort_col_names, errors="ignore").copy()

        # Yalnızca hoca düzenleyebilir sütunları güncelle; gizli çift okuma sütunlarını (Testing/Admin verisi) koru!
        guncellenecek_sutunlar = [
            c for c in girilen_notlar_df.columns
            if c not in ort_col_names and c not in gizli_cift_sutunlar and c != "Sınav Notu"
        ]
        df_to_save.update(girilen_notlar_df[guncellenecek_sutunlar])

        for c in hoca_skill_cols:
            df_to_save[c] = pd.to_numeric(
                df_to_save[c].astype(str).str.replace(',', '.').replace(['', 'nan', 'None', '<NA>'], '0'),
                errors='coerce'
            ).fillna(0.0)

        for idx, row in df_to_save.iterrows():
            if _is_girdi(row.get("Sınava Girdi", True)):
                for c in hoca_skill_cols:
                    m_puan = max_puan_sozlugu[c]
                    val = _to_float_safe(df_to_save.at[idx, c])
                    if val > m_puan:
                        hatalar.append(f"**{row.get('Ogrenci_No', '')}**: '{c.split('-')[-1].strip()}' notu ({val:g}), max ({m_puan:g}) aşıyor!")

        df_to_save, _ = _recalc_sinav_notlari(
            df_to_save,
            current_tos_cols,
            hoca_skill_cols,
            cift_ort_etiketler,
            sanal_c3_set,
            tolerans,
        )

        if hatalar:
            st.error("🛑 SİSTEM KAYDI DURDURDU: KURALLAR İHLAL EDİLDİ VEYA MAX PUAN AŞILDI!")
            for h in hatalar:
                st.warning(h)
            st.stop()

        cur.execute("""INSERT INTO notlar (sinav_kodu, sube, veri_json) VALUES (%s, %s, %s) ON CONFLICT (sinav_kodu, sube) DO UPDATE SET veri_json = EXCLUDED.veri_json;""", (secilen_islem_sinavi, secilen_sube, df_to_save.to_json(orient="records")))
        conn.commit()
        cur.close()
        conn.close()
        st.success("Notlar bulut veritabanına başarıyla kaydedildi!")
        st.rerun()

    if is_multi_booklet:
        tab_yoklama, tab_notlar = st.tabs(["📍 1. Aşama: Yoklama ve Kitapçık Seçimi", "✍️ 2. Aşama: Not Girişi (A/B Görünümlü)"])

        with tab_yoklama:
            st.info("Lütfen 2. Aşamaya geçmeden önce sınıftaki öğrencilerin yoklamasını alın ve dağıtılan kitapçık (A/B/C/D) türlerini belirleyip KAYDET butonuna basın.")
            with st.form("form_yoklama"):
                col_conf_yok = {
                    "Ogrenci_No": st.column_config.TextColumn("Öğrenci No", disabled=True),
                    "Ad_Soyad": st.column_config.TextColumn("Ad Soyad", disabled=True, pinned=True),
                    "Sınava Girdi": st.column_config.CheckboxColumn("Sınava Girdi"),
                    "Kitapçık": st.column_config.SelectboxColumn("Kitapçık", options=["A", "B", "C", "D"])
                }
                y_df = st.data_editor(df_giris, column_order=["Ogrenci_No", "Ad_Soyad", "Sınava Girdi", "Kitapçık"], column_config=col_conf_yok, use_container_width=True, disabled=is_readonly)
                if st.form_submit_button("💾 1. Aşamayı Kaydet (Yoklama ve Kitapçıklar)", type="primary", disabled=is_readonly) and not is_readonly:
                    df_to_save = df_giris.drop(columns=ort_col_names, errors="ignore").copy()
                    df_to_save["Sınava Girdi"] = y_df["Sınava Girdi"]
                    df_to_save["Kitapçık"] = y_df["Kitapçık"]
                    cur.execute("""INSERT INTO notlar (sinav_kodu, sube, veri_json) VALUES (%s, %s, %s) ON CONFLICT (sinav_kodu, sube) DO UPDATE SET veri_json = EXCLUDED.veri_json;""", (secilen_islem_sinavi, secilen_sube, df_to_save.to_json(orient="records")))
                    conn.commit()
                    st.success("Kitapçık eşleştirmeleri kaydedildi! Artık yukarıdan 2. Aşama (Not Girişi) sekmesine geçebilirsiniz.")
                    st.rerun()

        with tab_notlar:
            gorunum = st.radio("Not Giriş Modu (Excel'deki sıralamanıza göre seçin):", ["👥 Tüm Sınıf (Karma Görünüm)", "📘 Sadece A Kitapçığı Alanlar", "📕 Sadece B Kitapçığı Alanlar"], horizontal=True)
            df_view = df_giris.copy()
            gosterilecek_sutunlar = base_cols + hoca_skill_cols + ort_col_names

            if "A Kitapçığı" in gorunum:
                df_view = df_view[df_view["Kitapçık"] == "A"][gosterilecek_sutunlar].copy()
            elif "B Kitapçığı" in gorunum:
                df_view = df_view[df_view["Kitapçık"] == "B"][gosterilecek_sutunlar].copy()
                active_safe_map = {k: v for k, v in safe_b_map.items() if k in hoca_skill_cols}
                df_view = df_view.rename(columns=active_safe_map)
            else:
                df_view = df_view[gosterilecek_sutunlar].copy()

            if df_view.empty:
                st.warning("⚠️ Seçtiğiniz filtreye uygun öğrenci bulunamadı. Lütfen önce 1. Aşamadan öğrencilere o kitapçığı atayıp atamadığınızı kontrol edin.")
            else:
                if ort_mesaj:
                    st.info(ort_mesaj)
                col_conf_not = {
                    "Ogrenci_No": st.column_config.TextColumn("Öğrenci No", disabled=True),
                    "Ad_Soyad": st.column_config.TextColumn("Ad Soyad", disabled=True, pinned=True),
                    "Sınava Girdi": st.column_config.CheckboxColumn("Sınava Girdi", disabled=True),
                    "Kitapçık": st.column_config.TextColumn("Kitapçık", disabled=True),
                    "Sınav Notu": st.column_config.NumberColumn("Sınav Notu", disabled=True)
                }
                for c in df_view.columns:
                    if c in ort_col_names:
                        col_conf_not[c] = st.column_config.NumberColumn(c, disabled=True, format="%.2f")
                    elif c not in base_cols:
                        col_conf_not[c] = st.column_config.TextColumn(c)

                with st.form("hoca_veri_giris_formu"):
                    girilen_notlar_df = st.data_editor(df_view, num_rows="fixed" if is_readonly else "dynamic", use_container_width=True, column_config=col_conf_not, disabled=is_readonly)
                    kaydet_btn = st.form_submit_button("💾 Notları Buluta Kaydet", type="primary", disabled=is_readonly)

                if kaydet_btn and not is_readonly:
                    if "B Kitapçığı" in gorunum:
                        girilen_notlar_df = girilen_notlar_df.rename(columns=reverse_b_map)
                    _hesapla_ve_kaydet(girilen_notlar_df)
    else:
        base_cols_tek = ["Ogrenci_No", "Ad_Soyad", "Sınava Girdi", "Sınav Notu"]
        df_view = df_giris[base_cols_tek + hoca_skill_cols + ort_col_names].copy()

        if ort_mesaj:
            st.info(ort_mesaj)

        col_conf_not = {
            "Ogrenci_No": st.column_config.TextColumn("Öğrenci No", disabled=True),
            "Ad_Soyad": st.column_config.TextColumn("Ad Soyad", disabled=True, pinned=True),
            "Sınava Girdi": st.column_config.CheckboxColumn("Sınava Girdi"),
            "Sınav Notu": st.column_config.NumberColumn("Sınav Notu", disabled=True)
        }
        for c in df_view.columns:
            if c in ort_col_names:
                col_conf_not[c] = st.column_config.NumberColumn(c, disabled=True, format="%.2f")
            elif c not in base_cols_tek:
                col_conf_not[c] = st.column_config.TextColumn(c)

        st.info("Bu sınav **Tek Kitapçık** olarak yapılandırılmıştır. Tüm notları doğrudan aşağıdaki tabloya girebilirsiniz.")

        with st.form("hoca_veri_giris_formu_tek"):
            girilen_notlar_df = st.data_editor(df_view, num_rows="fixed" if is_readonly else "dynamic", use_container_width=True, column_config=col_conf_not, disabled=is_readonly)
            kaydet_btn = st.form_submit_button("💾 Notları Buluta Kaydet", type="primary", disabled=is_readonly)

        if kaydet_btn and not is_readonly:
            _hesapla_ve_kaydet(girilen_notlar_df)

    # ----------------------------------------------------
    # OBS NOT AKTARIM EXCEL ÇIKTISI (AKILLI KİLİT İLE)
    # ----------------------------------------------------
    if total_ogr > 0:
        st.divider()
        with st.container(border=True):
            c_obs1, c_obs2 = st.columns([2.2, 1.3])
            with c_obs1:
                st.markdown("**📥 OBS Not Aktarım Çıktısı (Öğrenci No + Notu)**")
                if obs_hazir:
                    st.caption(f"✅ {secilen_sube} şubesine ait tüm not girişleri tamamlandı. OBS'ye doğrudan yükleyebilirsiniz.")
                else:
                    st.caption(f"🔒 {obs_engel_nedeni}")
            with c_obs2:
                obs_buf = _build_obs_excel(df_giris) if obs_hazir else io.BytesIO()
                st.download_button(
                    "📥 OBS İçin Excel İndir",
                    data=obs_buf,
                    file_name=f"OBS_{secilen_islem_sinavi}_{secilen_sube}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary" if obs_hazir else "secondary",
                    disabled=not obs_hazir,
                    use_container_width=True,
                )

    cur.close()
    conn.close()


# =========================================================
# ADMIN & TESTING: MERKEZİ SPEAKING / WRITING (ÇİFT OKUMA) GİRİŞİ
# =========================================================
def render_cift_okuma_girisi():
    st.markdown(
        '<div class="c-header-bar">'
        '<div><div class="c-header-title">🎙️ Speaking &amp; Writing (Çift Okuma) Giriş Merkezi</div>'
        '<div class="c-header-sub">Admin &amp; Testing Paneli · Sınava girmedi işaretleme, tolerans kontrolü ve koşullu 3. okuma hakem puanlaması</div></div>'
        '<div><span class="c-badge-role">Merkezi Puanlama</span></div>'
        '</div>',
        unsafe_allow_html=True,
    )

    if st.session_state.get("cift_okuma_mesaj"):
        _msg = st.session_state.pop("cift_okuma_mesaj")
        st.success(_msg)
        st.toast(_msg, icon="✅")

    if st.session_state.get("cift_okuma_tol_toast"):
        _t_msg = st.session_state.pop("cift_okuma_tol_toast")
        st.toast(_t_msg, icon="⚠️")

    conn = get_db_connection()
    cur = conn.cursor()

    cur.execute("SELECT sinav_kodu, kilitli FROM sinavlar ORDER BY sinav_kodu")
    sinav_data = cur.fetchall()
    if not sinav_data:
        st.warning("Sistemde kayıtlı sınav bulunmuyor.")
        cur.close(); conn.close()
        return

    tum_sinavlar = [r[0] for r in sinav_data]
    kilit_map = {r[0]: bool(r[1]) for r in sinav_data}

    cur.execute("SELECT DISTINCT modul FROM ogrenciler WHERE modul IS NOT NULL AND TRIM(modul) != ''")
    mod_ogr = [r[0] for r in cur.fetchall()]
    mod_sinav = [s.split("_")[0] for s in tum_sinavlar]
    tum_moduller = sorted(set(mod_ogr + mod_sinav))

    if not tum_moduller:
        st.info("Sistemde kayıtlı modül bulunamadı.")
        cur.close(); conn.close()
        return

    with st.container(border=True):
        c1, c2, c3 = st.columns([1, 1.2, 2])
        with c1:
            sec_modul = st.selectbox("1. Modül Seçin", tum_moduller, index=len(tum_moduller) - 1, key="co_modul")

        cur.execute(
            """
            SELECT DISTINCT sube FROM ogrenciler WHERE modul=%s AND sube IS NOT NULL AND TRIM(sube) != ''
            UNION
            SELECT DISTINCT sube FROM hoca_atamalari WHERE modul=%s AND sube IS NOT NULL AND TRIM(sube) != ''
            UNION
            SELECT DISTINCT sube FROM notlar WHERE sinav_kodu LIKE %s AND sube IS NOT NULL AND TRIM(sube) != ''
            ORDER BY sube
            """,
            (sec_modul, sec_modul, f"{sec_modul}_%"),
        )
        modul_subeleri = [r[0] for r in cur.fetchall()]

        if not modul_subeleri:
            st.warning(f"**{sec_modul}** modülünde kayıtlı şube bulunamadı.")
            cur.close(); conn.close()
            return

        with c2:
            sec_sube = st.selectbox("2. Şube Seçin", modul_subeleri, key="co_sube")

        sube_sinavlari = filtrele_sube_sinavlari(tum_sinavlar, sec_modul, sec_sube)
        if not sube_sinavlari:
            st.warning(f"**{sec_sube}** ({sec_modul}) şubesine tanımlı sınav bulunamadı.")
            cur.close(); conn.close()
            return

        with c3:
            sec_sinav = st.selectbox("3. Sınav Seçin", sube_sinavlari, key="co_sinav")

    is_locked = kilit_map.get(sec_sinav, False)
    if is_locked:
        st.warning("🔒 Bu sınav şu an **KİLİTLİ** durumdadır. Düzenleme yapmak için önce **Sınav & Veri Yönetimi** sekmesinden kilidi açabilirsiniz.")

    cur.execute("SELECT tolerans FROM sinav_ayarlari WHERE sinav_kodu=%s", (sec_sinav,))
    tol_res = cur.fetchone()
    tolerans = int(tol_res[0]) if (tol_res and tol_res[0] is not None) else 6

    rubrik_df = pd.read_sql_query(
        "SELECT ana_bolum, alt_bolum, max_puan FROM sinav_tos WHERE sinav_kodu=%s",
        conn,
        params=(sec_sinav,),
    )
    if rubrik_df.empty:
        st.warning("Bu sınav için Belirtke Tablosu (ToS) tanımlanmamış.")
        cur.close(); conn.close()
        return

    current_tos_cols = list(dict.fromkeys([f"{r['ana_bolum']} - {r['alt_bolum']}" for _, r in rubrik_df.iterrows()]))
    max_puan_sozlugu = {f"{r['ana_bolum']} - {r['alt_bolum']}": float(r['max_puan']) for _, r in rubrik_df.iterrows()}

    cift_ort_etiketler, islenenler, c3_max_map, sanal_c3_sutunlar = _tespit_cift_okumalar(current_tos_cols, max_puan_sozlugu)
    sanal_c3_set = set(sanal_c3_sutunlar)

    if not cift_ort_etiketler:
        st.info(f"ℹ️ **{sec_sinav}** sınavında çift okuma (1. Okuma / 2. Okuma veya 1st / 2nd) bölümü tanımlı değildir. Tüm bölümler doğrudan sınıf hocasının ekranına açıktır.")
        cur.close(); conn.close()
        return

    # Ana tabloda yalnızca 1. ve 2. okuma sütunları görünür; 3. okuma sadece toleransı aşan öğrenciler için özel alanda açılır
    cift_ana_sutunlar = []
    for _, col1, col2, _ in cift_ort_etiketler:
        cift_ana_sutunlar.extend([col1, col2])

    ort_col_names = [etk for etk, _, _, _ in cift_ort_etiketler]
    diger_sutunlar = [c for c in current_tos_cols if c not in islenenler]

    cur.execute("SELECT veri_json FROM notlar WHERE sinav_kodu=%s AND sube=%s", (sec_sinav, sec_sube))
    kaydedilmis_veri = cur.fetchone()

    if kaydedilmis_veri:
        df_kayit = pd.read_json(io.StringIO(kaydedilmis_veri[0]))
        df_kayit.columns = [str(c).strip() for c in df_kayit.columns]
        df_kayit = df_kayit.loc[:, ~df_kayit.columns.duplicated()]
        if "Sınava Girdi" not in df_kayit.columns:
            df_kayit.insert(2, "Sınava Girdi", True)
        if "Kitapçık" not in df_kayit.columns:
            df_kayit.insert(3, "Kitapçık", "A")
        if "Sınav Notu" not in df_kayit.columns:
            df_kayit["Sınav Notu"] = 0.0
    else:
        df_ogr = pd.read_sql_query(
            'SELECT ogrenci_no AS "Ogrenci_No", ad_soyad AS "Ad_Soyad" FROM ogrenciler WHERE modul=%s AND sube=%s ORDER BY ad_soyad',
            conn,
            params=(sec_modul, sec_sube),
        )
        if df_ogr.empty:
            st.warning(f"**{sec_modul} - {sec_sube}** şubesinde kayıtlı öğrenci bulunamadı.")
            cur.close(); conn.close()
            return
        df_kayit = df_ogr.copy()
        df_kayit.insert(2, "Sınava Girdi", True)
        df_kayit.insert(3, "Kitapçık", "A")
        df_kayit["Sınav Notu"] = 0.0

    df_kayit = df_kayit.reset_index(drop=True)
    df_kayit["Sınava Girdi"] = df_kayit["Sınava Girdi"].apply(_is_girdi).astype(bool)

    all_c3_cols = {c3 for _, _, _, c3 in cift_ort_etiketler if c3}
    for nc in current_tos_cols:
        if nc not in df_kayit.columns:
            df_kayit[nc] = ""
        else:
            if nc in all_c3_cols:
                df_kayit[nc] = df_kayit[nc].apply(lambda x: _format_score_display(x, empty_if_zero_float=True))
            else:
                df_kayit[nc] = df_kayit[nc].apply(lambda x: str(x).replace(".", ",") if pd.notnull(x) else "")

    for sc3 in sanal_c3_sutunlar:
        if sc3 not in df_kayit.columns:
            df_kayit[sc3] = ""
        else:
            df_kayit[sc3] = df_kayit[sc3].apply(lambda x: _format_score_display(x, empty_if_zero_float=True))

    df_kayit["Sınav Notu"] = pd.to_numeric(df_kayit["Sınav Notu"], errors="coerce").fillna(0.0)

    # Mevcut ortalamaları, durum etiketlerini ve sadece toleransı aşan 3. okuma kayıtlarını hesapla
    tamamlanan_say = 0
    aktif_say = 0
    girmeyen_say = 0
    mevcut_tol_uyarilari = []
    ucuncu_okuma_kayitlari = []  # Toleransı aşan (bekleyen + tamamlanan) tüm öğrenci-beceri satırları
    durum_listesi = []
    coklu_beceri = len(cift_ort_etiketler) > 1

    for idx, r in df_kayit.iterrows():
        girdi_mi = bool(r.get("Sınava Girdi", True))
        if not girdi_mi:
            girmeyen_say += 1
            for etk, _, _, _ in cift_ort_etiketler:
                df_kayit.at[idx, etk] = 0.0
            durum_listesi.append("🚫 Girmedi")
            continue

        aktif_say += 1
        hepsi_tamam = True
        satir_uyari_etiketleri = []
        satir_tamam_etiketleri = []
        satir_eksik = False

        for etk, col1, col2, col3 in cift_ort_etiketler:
            v1 = _to_float_safe(r.get(col1, 0))
            v2 = _to_float_safe(r.get(col2, 0))
            has1 = _is_score_entered(r.get(col1, ""), v1)
            has2 = _is_score_entered(r.get(col2, ""), v2)
            raw3 = r.get(col3, "")
            v3 = _to_float_safe(raw3)
            has3 = _is_score_entered(raw3, v3)
            beceri_ad = etk.replace(" (Ort.)", "").strip()
            etiket_on = f"{beceri_ad}: " if coklu_beceri else ""

            ort_v, ok_mi = _hesapla_cift_okuma_ort(r, col1, col2, col3, tolerans)
            df_kayit.at[idx, etk] = ort_v

            if has1 and has2:
                fark = round(abs(v1 - v2), 2)
                if round(fark, 4) > tolerans:
                    ucuncu_okuma_kayitlari.append({
                        "_row_idx": idx,
                        "_col3": col3,
                        "_max_puan": float(c3_max_map.get(col3, max(max_puan_sozlugu[col1], max_puan_sozlugu[col2]))),
                        "Öğrenci No": str(r.get("Ogrenci_No", "")),
                        "Ad Soyad": str(r.get("Ad_Soyad", "")),
                        "Beceri": beceri_ad,
                        "1. Okuma": round(v1, 2),
                        "2. Okuma": round(v2, 2),
                        "Fark": fark,
                        "Max Puan": float(c3_max_map.get(col3, max(max_puan_sozlugu[col1], max_puan_sozlugu[col2]))),
                        "3. Okuma Notu": _format_score_display(raw3, empty_if_zero_float=True) if has3 else "",
                        "Hesaplanan Ort.": ort_v,
                        "Durum": "✅ Tamamlandı" if has3 else "⚠️ 3. Okuma Bekliyor",
                    })
                    if has3:
                        v3_str = f"{v3:g}".replace(".", ",")
                        ort_str = f"{ort_v:g}".replace(".", ",")
                        satir_tamam_etiketleri.append(f"✅ {etiket_on}3. Okuma={v3_str} → Ort: {ort_str}")
                    else:
                        hepsi_tamam = False
                        satir_uyari_etiketleri.append(f"⚠️ {etiket_on}3. Okuma Gerekli (Fark: {fark:g})")
                        mevcut_tol_uyarilari.append(
                            f"**{r.get('Ogrenci_No', '')} — {r.get('Ad_Soyad', '')}** ({beceri_ad}): "
                            f"1. Okuma: **{v1:g}**, 2. Okuma: **{v2:g}** → Fark: **{fark:g}** (Tolerans: ±{tolerans})"
                        )
                else:
                    satir_tamam_etiketleri.append(f"✅ {etiket_on}Uygun (Fark: {fark:g})")
            else:
                hepsi_tamam = False
                satir_eksik = True

        if hepsi_tamam:
            tamamlanan_say += 1

        if satir_uyari_etiketleri:
            durum_listesi.append(" | ".join(satir_uyari_etiketleri))
        elif satir_eksik:
            durum_listesi.append("⏳ Eksik Okuma")
        else:
            durum_listesi.append(" | ".join(satir_tamam_etiketleri) if satir_tamam_etiketleri else "✅ Tamam")

    df_kayit["Tolerans Durumu"] = durum_listesi
    ort_genel_str = (
        f"{df_kayit[df_kayit['Sınava Girdi'] & (df_kayit['Sınav Notu'] > 0)]['Sınav Notu'].mean():.1f}"
        if (df_kayit["Sınava Girdi"] & (df_kayit["Sınav Notu"] > 0)).any()
        else "0.0"
    )
    tol_asan_say = len(mevcut_tol_uyarilari)

    st.markdown(
        f'<div class="c-kpi-grid" style="grid-template-columns: repeat(4, 1fr);">'
        f'<div class="c-kpi-card {"accent" if tol_asan_say > 0 else ""}"><div class="c-kpi-lbl">Bekleyen 3. Okuma</div><div class="c-kpi-val">{tol_asan_say}</div></div>'
        f'<div class="c-kpi-card"><div class="c-kpi-lbl">Tamamlanan / Giren</div><div class="c-kpi-val">{tamamlanan_say} / {aktif_say}</div></div>'
        f'<div class="c-kpi-card"><div class="c-kpi-lbl">Sınava Girmedi</div><div class="c-kpi-val">{girmeyen_say}</div></div>'
        f'<div class="c-kpi-card"><div class="c-kpi-lbl">Tolerans / Şube Ort.</div><div class="c-kpi-val">±{tolerans} · {ort_genel_str}</div></div>'
        f'</div>',
        unsafe_allow_html=True,
    )

    if mevcut_tol_uyarilari:
        st.error(
            f"⚠️ **TOLERANS FARKI UYARISI ({len(mevcut_tol_uyarilari)} kayıt ±{tolerans} puan sınırını aşıyor — 3. Okuma Gerekli):**\n\n"
            + "\n".join(f"- {u}" for u in mevcut_tol_uyarilari)
        )
    elif ucuncu_okuma_kayitlari:
        st.success(
            f"✅ Tolerans farkını aşan **{len(ucuncu_okuma_kayitlari)}** kayıt için 3. okuma notları girildi ve ortalamalar güncellendi "
            "(en yakın okuma ile, tam ortadaysa yüksek olan okuma ile)."
        )
    else:
        st.info(
            f"📌 **Tolerans Kuralı (±{tolerans} puan):** Sınava girmeyen öğrencilerin **Sınava Girdi** işaretini kaldırabilirsiniz. "
            f"1. ve 2. okuma arasındaki fark **{tolerans}** puanı aşarsa yalnızca o öğrenciler için **3. Okuma Not Giriş Alanı** otomatik olarak açılır."
        )

    # ---------------------------------------------------------
    # KOŞULLU 3. OKUMA (HAKEM) GİRİŞ ALANI — YALNIZCA TOLERANSI AŞAN ÖĞRENCİLER İÇİN AÇILIR
    # ---------------------------------------------------------
    if ucuncu_okuma_kayitlari:
        df_c3_meta = pd.DataFrame(ucuncu_okuma_kayitlari)
        df_c3_view = df_c3_meta[
            ["Öğrenci No", "Ad Soyad", "Beceri", "1. Okuma", "2. Okuma", "Fark", "Max Puan", "3. Okuma Notu", "Hesaplanan Ort.", "Durum"]
        ].copy()

        c3_col_conf = {
            "Öğrenci No": st.column_config.TextColumn("Öğrenci No", disabled=True),
            "Ad Soyad": st.column_config.TextColumn("Ad Soyad", disabled=True, pinned=True),
            "Beceri": st.column_config.TextColumn("Beceri", disabled=True),
            "1. Okuma": st.column_config.NumberColumn("1. Okuma", disabled=True, format="%.2f"),
            "2. Okuma": st.column_config.NumberColumn("2. Okuma", disabled=True, format="%.2f"),
            "Fark": st.column_config.NumberColumn("Fark", disabled=True, format="%.2f"),
            "Max Puan": st.column_config.NumberColumn("Max", disabled=True, format="%.0f"),
            "3. Okuma Notu": st.column_config.TextColumn(
                "3. Okuma Notu ✍️",
                help="3. okuma notunu girin. En yakın not ile, tam ortadaysa yüksek olan not ile ortalaması alınır.",
            ),
            "Hesaplanan Ort.": st.column_config.NumberColumn("Hesaplanan Ort.", disabled=True, format="%.2f"),
            "Durum": st.column_config.TextColumn("Durum", disabled=True),
        }

        def _render_c3_form():
            st.caption(
                "⚖️ **Hesaplama Kuralı:** Girilen 3. okuma notunun, 1. ve 2. okumalardan **hangisine daha yakınsa onunla** ortalaması alınır; "
                "**tam ortadaysa yüksek olan not ile** ortalaması alınır ve genel sınav notuna yalnızca bu ortalama yansır."
            )
            with st.form(f"cift_okuma_c3_form_{sec_sinav}_{sec_sube}"):
                edited_c3 = st.data_editor(
                    df_c3_view,
                    use_container_width=True,
                    hide_index=True,
                    column_config=c3_col_conf,
                    disabled=is_locked,
                )
                kaydet_c3 = st.form_submit_button(
                    "💾 3. Okuma Notlarını Kaydet ve Ortalamaları Güncelle",
                    type="primary",
                    disabled=is_locked,
                    use_container_width=True,
                )
            return edited_c3, kaydet_c3

        if tol_asan_say > 0:
            with st.container(border=True):
                st.markdown(f"#### ⚖️ 3. Okuma Not Girişi (Sadece Toleransı Aşan {len(ucuncu_okuma_kayitlari)} Kayıt)")
                edited_c3, kaydet_c3 = _render_c3_form()
        else:
            with st.expander(f"⚖️ Girilen 3. Okuma Kayıtlarını Görüntüle / Düzenle ({len(ucuncu_okuma_kayitlari)} kayıt)", expanded=False):
                edited_c3, kaydet_c3 = _render_c3_form()

        if kaydet_c3 and not is_locked:
            c3_hatalar = []
            df_to_save = df_kayit.drop(columns=ort_col_names + ["Tolerans Durumu"], errors="ignore").copy()

            for i, meta_row in df_c3_meta.iterrows():
                r_idx = int(meta_row["_row_idx"])
                col3_name = meta_row["_col3"]
                max_p = float(meta_row["_max_puan"])
                raw_in = str(edited_c3.at[i, "3. Okuma Notu"] if edited_c3.at[i, "3. Okuma Notu"] is not None else "").strip()

                if col3_name not in df_to_save.columns:
                    df_to_save[col3_name] = ""
                df_to_save[col3_name] = df_to_save[col3_name].astype(object)

                if raw_in == "" or raw_in.lower() in ["nan", "none", "<na>"]:
                    df_to_save.at[r_idx, col3_name] = "" if col3_name in sanal_c3_set else 0.0
                else:
                    try:
                        val_c3 = float(raw_in.replace(",", "."))
                    except Exception:
                        c3_hatalar.append(
                            f"**{meta_row['Öğrenci No']} ({meta_row['Ad Soyad']}) — {meta_row['Beceri']}**: "
                            f"Geçersiz sayısal değer: '{raw_in}'"
                        )
                        continue
                    if val_c3 < 0 or val_c3 > max_p:
                        c3_hatalar.append(
                            f"**{meta_row['Öğrenci No']} ({meta_row['Ad Soyad']}) — {meta_row['Beceri']}**: "
                            f"3. okuma notu ({val_c3:g}), 0 ile {max_p:g} aralığında olmalıdır!"
                        )
                    else:
                        df_to_save.at[r_idx, col3_name] = round(val_c3, 2) if val_c3 > 0 else "0"

            if c3_hatalar:
                st.error("🛑 3. OKUMA KAYDI DURDURULDU: GEÇERSİZ VEYA MAX PUANI AŞAN DEĞER!")
                for h in c3_hatalar:
                    st.warning(h)
            else:
                df_to_save, kalan_bekleyen = _recalc_sinav_notlari(
                    df_to_save,
                    current_tos_cols,
                    diger_sutunlar,
                    cift_ort_etiketler,
                    sanal_c3_set,
                    tolerans,
                )
                cur.execute(
                    """
                    INSERT INTO notlar (sinav_kodu, sube, veri_json)
                    VALUES (%s, %s, %s)
                    ON CONFLICT (sinav_kodu, sube) DO UPDATE SET veri_json = EXCLUDED.veri_json;
                    """,
                    (sec_sinav, sec_sube, df_to_save.to_json(orient="records")),
                )
                conn.commit()
                if kalan_bekleyen > 0:
                    st.session_state["cift_okuma_mesaj"] = f"💾 3. okuma notları kaydedildi; hâlâ 3. okuma bekleyen {kalan_bekleyen} kayıt bulunuyor."
                else:
                    st.session_state["cift_okuma_mesaj"] = f"✅ Tüm 3. okuma notları kaydedildi ve sınav ortalamaları güncellendi! ({sec_sube} — {sec_sinav})"
                cur.close(); conn.close()
                st.rerun()

    # ---------------------------------------------------------
    # ANA TABLO: 1. VE 2. OKUMA NOT GİRİŞİ (3. OKUMA SÜTUNU YOK — TEMİZ GÖRÜNÜM)
    # ---------------------------------------------------------
    gorunum_cols = ["Ogrenci_No", "Ad_Soyad", "Sınava Girdi"] + cift_ana_sutunlar + ort_col_names + ["Tolerans Durumu", "Sınav Notu"]
    df_view = df_kayit[gorunum_cols].copy()

    col_conf = {
        "Ogrenci_No": st.column_config.TextColumn("Öğrenci No", disabled=True),
        "Ad_Soyad": st.column_config.TextColumn("Ad Soyad", disabled=True, pinned=True),
        "Sınava Girdi": st.column_config.CheckboxColumn("Sınava Girdi", help="Sınava girmeyen öğrencilerin işaretini kaldırın"),
        "Tolerans Durumu": st.column_config.TextColumn("Tolerans Durumu", disabled=True),
        "Sınav Notu": st.column_config.NumberColumn("Toplam Sınav Notu", disabled=True, format="%.2f"),
    }
    for c in cift_ana_sutunlar:
        col_conf[c] = st.column_config.TextColumn(f"{c} (Max {max_puan_sozlugu[c]:g})")
    for etk in ort_col_names:
        col_conf[etk] = st.column_config.NumberColumn(etk, disabled=True, format="%.2f")

    with st.form(f"cift_okuma_form_{sec_sinav}_{sec_sube}"):
        edited_co = st.data_editor(
            df_view,
            use_container_width=True,
            hide_index=True,
            column_config=col_conf,
            disabled=is_locked,
        )
        kaydet_co = st.form_submit_button("💾 Speaking & Writing (1. ve 2. Okuma) Notlarını Kaydet", type="primary", disabled=is_locked, use_container_width=True)

    if kaydet_co and not is_locked:
        max_hatalar = []
        df_to_save = df_kayit.drop(columns=ort_col_names + ["Tolerans Durumu"], errors="ignore").copy()
        df_to_save["Sınava Girdi"] = edited_co["Sınava Girdi"].apply(_is_girdi).values
        for c in cift_ana_sutunlar:
            df_to_save[c] = edited_co[c].values

        for idx, row in df_to_save.iterrows():
            if _is_girdi(row.get("Sınava Girdi", True)):
                for col in cift_ana_sutunlar:
                    val = _to_float_safe(df_to_save.at[idx, col])
                    m_puan = max_puan_sozlugu[col]
                    if val < 0 or val > m_puan:
                        max_hatalar.append(
                            f"**{row.get('Ogrenci_No', '')} ({row.get('Ad_Soyad', '')})**: '{col}' notu ({val:g}), 0 ile {m_puan:g} aralığında olmalıdır!"
                        )

        if max_hatalar:
            st.error("🛑 KAYIT DURDURULDU: MAX PUAN SINIRI AŞILDI!")
            for h in max_hatalar:
                st.warning(h)
        else:
            df_to_save, tol_uyari_say = _recalc_sinav_notlari(
                df_to_save,
                current_tos_cols,
                diger_sutunlar,
                cift_ort_etiketler,
                sanal_c3_set,
                tolerans,
            )
            cur.execute(
                """
                INSERT INTO notlar (sinav_kodu, sube, veri_json)
                VALUES (%s, %s, %s)
                ON CONFLICT (sinav_kodu, sube) DO UPDATE SET veri_json = EXCLUDED.veri_json;
                """,
                (sec_sinav, sec_sube, df_to_save.to_json(orient="records")),
            )
            conn.commit()
            if tol_uyari_say > 0:
                st.session_state["cift_okuma_mesaj"] = (
                    f"💾 Notlar kaydedildi; {tol_uyari_say} kayıtta ±{tolerans} tolerans farkı aşıldığı için "
                    "yukarıda 3. Okuma Giriş Alanı açıldı."
                )
                st.session_state["cift_okuma_tol_toast"] = f"⚠️ {tol_uyari_say} kayıtta 3. okuma alanı açıldı!"
            else:
                st.session_state["cift_okuma_mesaj"] = f"✅ Değişiklikler Kaydedildi! ({sec_sube} — {sec_sinav} Speaking/Writing notları güncellendi)"
            cur.close(); conn.close()
            st.rerun()

    cur.close()
    conn.close()

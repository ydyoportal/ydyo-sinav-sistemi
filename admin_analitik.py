import streamlit as st
import pandas as pd
import io
import zipfile
from db_utils import get_db_connection, filtrele_sube_sinavlari
from hoca_paneli import _tespit_cift_okumalar, _hesapla_cift_okuma_ort, _is_girdi
from kapsam_gecerliligi import render_admin_kapsam_analizi
from rapor_motoru import (
    tr_to_eng,
    karne_satirlari_hazirla,
    create_modern_pdf,
    create_corporate_class_excel,
)


def _analitik_css_uygula():
    st.markdown(
        "<style>"
        "div[data-testid='stRadio'] > div[role='radiogroup'] {"
        "display: flex; flex-wrap: wrap; gap: 8px; background: var(--card-bg, #FFFFFF);"
        "padding: 10px 12px; border-radius: 10px; border: 1px solid var(--border-col, #E2E8F0);"
        "box-shadow: 0 2px 6px rgba(26, 54, 93, 0.04); margin-bottom: 6px; }"
        "div[data-testid='stRadio'] > div[role='radiogroup'] label {"
        "background: var(--pill-bg, #F8FAFC); border: 1px solid var(--border-col, #E2E8F0); border-radius: 8px;"
        "padding: 6px 12px; margin: 0 !important; cursor: pointer;"
        "transition: all 0.18s ease; font-size: 13px; font-weight: 500; color: var(--text-main, #334155) !important; }"
        "div[data-testid='stRadio'] > div[role='radiogroup'] label * {"
        "color: var(--text-main, #334155) !important; }"
        "div[data-testid='stRadio'] > div[role='radiogroup'] label:hover {"
        "border-color: #E84C0F; background: var(--pill-hover, #EFF6FF); }"
        "div[data-testid='stRadio'] > div[role='radiogroup'] label:has(input:checked) {"
        "background: #1A365D !important; border-color: #E84C0F !important;"
        "box-shadow: 0 2px 6px rgba(26, 54, 93, 0.18); }"
        "div[data-testid='stRadio'] > div[role='radiogroup'] label:has(input:checked) * {"
        "color: #FFFFFF !important; font-weight: 600 !important; }"
        "div[data-testid='stRadio'] > div[role='radiogroup'] label > div:first-child {"
        "display: none !important; }"
        ".an-banner { background: var(--card-bg, #FFFFFF); border: 1px solid var(--border-col, #E2E8F0);"
        "border-left: 4px solid #E84C0F; border-radius: 10px; padding: 14px 18px;"
        "margin: 10px 0 14px 0; display: flex; justify-content: space-between; align-items: center;"
        "box-shadow: 0 2px 6px rgba(26, 54, 93, 0.04); }"
        ".an-banner-title { font-family: 'DM Sans', sans-serif; font-size: 15.5px;"
        "font-weight: 700; color: var(--heading-col, #1A365D); margin: 0; }"
        ".an-banner-sub { font-family: 'Jost', sans-serif; font-size: 12.5px;"
        "color: var(--text-muted, #64748B); margin-top: 2px; }"
        ".an-pill { background: var(--pill-hover, #EFF6FF); color: var(--heading-col, #1A365D); border: 1px solid var(--border-col, #BFDBFE);"
        "padding: 4px 11px; border-radius: 20px; font-size: 11.5px; font-weight: 600; }"
        ".an-skill-row { padding: 8px 2px; border-bottom: 1px solid var(--border-col, #F1F5F9); }"
        ".an-skill-row:last-child { border-bottom: none; }"
        ".an-skill-top { display: flex; justify-content: space-between; align-items: baseline;"
        "margin-bottom: 5px; gap: 12px; }"
        ".an-skill-name { font-family: 'DM Sans', sans-serif; font-size: 13px;"
        "font-weight: 700; color: var(--text-main, #1E293B); }"
        ".an-skill-obj { font-family: 'Jost', sans-serif; font-size: 12px; color: var(--text-muted, #64748B);"
        "font-weight: 400; margin-left: 6px; }"
        ".an-skill-stat { font-family: 'Jost', sans-serif; font-size: 12.5px;"
        "font-weight: 600; color: var(--heading-col, #1A365D); white-space: nowrap; }"
        ".an-bar-bg { width: 100%; height: 8px; background: var(--border-col, #E2E8F0); border-radius: 99px; overflow: hidden; }"
        ".an-bar-fill { height: 100%; border-radius: 99px; transition: width 0.3s ease; }"
        ".an-radar-card { background: var(--card-bg, #FFFFFF); border: 1px solid var(--border-col, #E2E8F0); border-radius: 10px;"
        "padding: 12px 16px; margin-bottom: 10px; box-shadow: 0 1px 4px rgba(0,0,0,0.03); }"
        ".an-radar-top { display: flex; justify-content: space-between; align-items: center; margin-bottom: 7px; }"
        ".an-status-ok { background: #DCFCE7; color: #166534; padding: 2px 10px; border-radius: 12px; font-size: 11px; font-weight: 700; }"
        ".an-status-mid { background: #FEF9C3; color: #854D0E; padding: 2px 10px; border-radius: 12px; font-size: 11px; font-weight: 700; }"
        ".an-status-low { background: #FEE2E2; color: #991B1B; padding: 2px 10px; border-radius: 12px; font-size: 11px; font-weight: 700; }"
        ".an-radar-group { background: var(--card-bg, #FFFFFF); border: 1px solid var(--border-col, #E2E8F0);"
        "border-top: 3px solid #1A365D; border-radius: 10px; padding: 14px 18px; margin-bottom: 14px;"
        "box-shadow: 0 2px 6px rgba(26, 54, 93, 0.05); }"
        ".an-radar-group-head { display: flex; justify-content: space-between; align-items: center;"
        "padding-bottom: 10px; margin-bottom: 10px; border-bottom: 1px solid var(--border-col, #E2E8F0); gap: 10px; flex-wrap: wrap; }"
        ".an-radar-sub-row { padding: 7px 2px; border-bottom: 1px dashed var(--border-col, #E2E8F0); }"
        ".an-radar-sub-row:last-child { border-bottom: none; padding-bottom: 2px; }"
        ".an-radar-sub-top { display: flex; justify-content: space-between; align-items: center; margin-bottom: 5px; gap: 10px; flex-wrap: wrap; }"
        "</style>",
        unsafe_allow_html=True,
    )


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


def _banner_html(title, subtitle, badge_text=""):
    badge = f'<span class="an-pill">{badge_text}</span>' if badge_text else ""
    return (
        f'<div class="an-banner">'
        f'<div><div class="an-banner-title">{title}</div>'
        f'<div class="an-banner-sub">{subtitle}</div></div>'
        f'<div>{badge}</div>'
        f'</div>'
    )


def _bar_color(yuzde):
    if yuzde >= 75:
        return "#16A34A"
    if yuzde >= 50:
        return "#EAB308"
    return "#DC2626"


def _skill_rows_html(rows):
    parts = []
    for name, obj, stat_text, yuzde in rows:
        pct = max(0.0, min(100.0, float(yuzde)))
        color = _bar_color(pct)
        obj_html = f'<span class="an-skill-obj">— {obj}</span>' if obj else ""
        parts.append(
            f'<div class="an-skill-row">'
            f'<div class="an-skill-top">'
            f'<div><span class="an-skill-name">{name}</span>{obj_html}</div>'
            f'<div class="an-skill-stat">{stat_text} ({pct:.0f}%)</div>'
            f'</div>'
            f'<div class="an-bar-bg"><div class="an-bar-fill" style="width:{pct:.1f}%; background:{color};"></div></div>'
            f'</div>'
        )
    return "".join(parts)


def _kademeli_modul_sube_sinav(cur, key_prefix, allow_all_sube=True, only_with_notes=False, multi_exam=False):
    """Önce Modül -> Sonra Şube -> Sonra Sınav kademeli filtresi.
    Döner: (sec_modul, sec_sube, sec_sinav_veya_listesi)
    """
    if only_with_notes:
        cur.execute("SELECT DISTINCT sinav_kodu FROM notlar ORDER BY sinav_kodu")
    else:
        cur.execute("SELECT sinav_kodu FROM sinavlar ORDER BY sinav_kodu")
    tum_sinavlar = [r[0] for r in cur.fetchall()]

    if not tum_sinavlar:
        st.warning("Bu görünüm için kayıtlı sınav bulunamadı.")
        return None, None, ([] if multi_exam else None)

    moduller = sorted(set(s.split("_")[0] for s in tum_sinavlar if "_" in s))
    if not moduller:
        moduller = sorted(set(s.split("_")[0] for s in tum_sinavlar))

    c1, c2, c3 = st.columns([1, 1.2, 2])
    with c1:
        sec_modul = st.selectbox("1. Modül", moduller, index=len(moduller) - 1, key=f"{key_prefix}_mod")

    if only_with_notes:
        cur.execute(
            "SELECT DISTINCT sube FROM notlar WHERE sinav_kodu LIKE %s AND sube IS NOT NULL AND TRIM(sube) != '' ORDER BY sube",
            (f"{sec_modul}_%",),
        )
    else:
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

    if not modul_subeleri and not allow_all_sube:
        st.warning(f"**{sec_modul}** modülünde uygun şube bulunamadı.")
        return sec_modul, None, ([] if multi_exam else None)

    sube_opts = (["Tüm Şubeler"] + modul_subeleri) if allow_all_sube else modul_subeleri
    with c2:
        sec_sube = st.selectbox("2. Şube", sube_opts, key=f"{key_prefix}_sube")

    modul_sinavlari = [s for s in tum_sinavlar if s.split("_")[0] == sec_modul]
    if sec_sube == "Tüm Şubeler":
        uygun_sinavlar = modul_sinavlari
    else:
        if only_with_notes:
            cur.execute(
                "SELECT DISTINCT sinav_kodu FROM notlar WHERE sube=%s AND sinav_kodu LIKE %s ORDER BY sinav_kodu",
                (sec_sube, f"{sec_modul}_%"),
            )
            uygun_sinavlar = [r[0] for r in cur.fetchall()]
        else:
            uygun_sinavlar = filtrele_sube_sinavlari(modul_sinavlari, sec_modul, sec_sube)

    if not uygun_sinavlar:
        st.warning(f"**{sec_modul} / {sec_sube}** için tanımlı sınav bulunamadı.")
        return sec_modul, sec_sube, ([] if multi_exam else None)

    with c3:
        if multi_exam:
            sec_sinav = st.multiselect("3. Sınavları Seçin", uygun_sinavlar, key=f"{key_prefix}_sinav_ms")
        else:
            sec_sinav = st.selectbox("3. Sınav", uygun_sinavlar, key=f"{key_prefix}_sinav")

    return sec_modul, sec_sube, sec_sinav


def render_analitik_raporlar():
    _analitik_css_uygula()
    st.markdown('<div class="analytics-section-title">🔬 Gelişmiş Ölçme &amp; Değerlendirme Analitiği</div>', unsafe_allow_html=True)

    rapor_kapsami = st.radio(
        "Analiz Türü:",
        [
            "🏫 Sınıf / Şube Raporu",
            "👤 Bireysel Karneler",
            "🎯 Madde Ayırt Edicilik",
            "⚖️ Puanlayıcı Güvenirliği",
            "🏆 Dönem Sonu Konsolide",
            "📡 Canlı Sınav Radarı",
            "📥 OBS Excel Çıktısı",
            "🛡️ Kapsam Geçerliği",
        ],
        horizontal=True,
        label_visibility="collapsed",
    )

    conn = get_db_connection()
    cur = conn.cursor()

    # ----------------------------------------------------
    # 0. KAPSAM GEÇERLİĞİ
    # ----------------------------------------------------
    if rapor_kapsami == "🛡️ Kapsam Geçerliği":
        cur.close()
        conn.close()
        render_admin_kapsam_analizi()
        return

    # ----------------------------------------------------
    # 1. CANLI SINAV TAKİP RADARI (MODÜL -> ŞUBE -> SINAV ADI)
    # ----------------------------------------------------
    if rapor_kapsami == "📡 Canlı Sınav Radarı":
        cur.execute("SELECT sinav_kodu FROM sinavlar ORDER BY sinav_kodu")
        tum_sinavlar_r = [r[0] for r in cur.fetchall()]
        if not tum_sinavlar_r:
            st.warning("Sistemde kayıtlı sınav bulunmuyor.")
        else:
            moduller_r = sorted(set(s.split("_")[0] for s in tum_sinavlar_r))
            with st.container(border=True):
                cr1, cr2 = st.columns([1.4, 2.0])
                with cr1:
                    sec_modul_r = st.selectbox(
                        "Modül Seçin",
                        moduller_r,
                        index=len(moduller_r) - 1,
                        key="radar_modul_tek",
                    )
                with cr2:
                    st.markdown("<div style='height:26px;'></div>", unsafe_allow_html=True)
                    sadece_eksikler = st.checkbox(
                        "Sadece tamamlanmayan şube / sınavları göster",
                        value=False,
                        key="radar_sadece_eksik",
                    )

            modul_sinavlari = sorted(s for s in tum_sinavlar_r if s.split("_")[0] == sec_modul_r)

            cur.execute(
                "SELECT UPPER(TRIM(sube)), COUNT(*) FROM ogrenciler "
                "WHERE modul=%s AND sube IS NOT NULL AND TRIM(sube) != '' "
                "GROUP BY UPPER(TRIM(sube)) ORDER BY UPPER(TRIM(sube))",
                (sec_modul_r,),
            )
            sube_ogr_counts = {r[0]: int(r[1]) for r in cur.fetchall()}

            try:
                cur.execute(
                    """
                    SELECT UPPER(TRIM(h.sube)), COALESCE(k.isim, h.kullanici_adi) AS isim,
                           BOOL_OR(COALESCE(h.sinif_danismani, FALSE)) AS sinif_danismani
                    FROM hoca_atamalari h
                    LEFT JOIN kullanicilar k ON h.kullanici_adi = k.kullanici_adi
                    WHERE h.modul=%s AND h.sube IS NOT NULL AND TRIM(h.sube) != ''
                    GROUP BY UPPER(TRIM(h.sube)), h.kullanici_adi, k.isim
                    ORDER BY UPPER(TRIM(h.sube)), sinif_danismani DESC, isim
                    """,
                    (sec_modul_r,),
                )
                atama_rows_r = cur.fetchall()
            except Exception:
                conn.rollback()
                cur.execute(
                    """
                    SELECT UPPER(TRIM(h.sube)), COALESCE(k.isim, h.kullanici_adi) AS isim, FALSE
                    FROM hoca_atamalari h
                    LEFT JOIN kullanicilar k ON h.kullanici_adi = k.kullanici_adi
                    WHERE h.modul=%s AND h.sube IS NOT NULL AND TRIM(h.sube) != ''
                    ORDER BY UPPER(TRIM(h.sube)), isim
                    """,
                    (sec_modul_r,),
                )
                atama_rows_r = cur.fetchall()

            sube_danisman_map = {}
            atama_subeleri = set()
            for sb, h_isim, is_d in atama_rows_r:
                atama_subeleri.add(sb)
                if is_d:
                    sube_danisman_map.setdefault(sb, [])
                    if h_isim not in sube_danisman_map[sb]:
                        sube_danisman_map[sb].append(h_isim)

            cur.execute("SELECT sinav_kodu, UPPER(TRIM(sube)), veri_json FROM notlar WHERE sinav_kodu LIKE %s", (f"{sec_modul_r}_%",))
            notlar_map = {(r[0], r[1]): r[2] for r in cur.fetchall()}

            tum_subeler_r = sorted(set(sube_ogr_counts.keys()) | atama_subeleri | {sb for (_, sb) in notlar_map.keys()})

            if not tum_subeler_r:
                st.info(f"**{sec_modul_r}** modülünde kayıtlı şube bulunmuyor.")
            else:
                st.markdown(
                    _banner_html(
                        f"{sec_modul_r} Modülü — Canlı Sınav Radarı",
                        "Şube bazlı ve alt kırılımda sınav adına göre sıralı tamamlanma takibi (Sınava girmedi işaretlenen öğrenciler tamamlanmış sayılır)",
                        f"{len(tum_subeler_r)} Şube · {len(modul_sinavlari)} Sınav",
                    ),
                    unsafe_allow_html=True,
                )

                toplam_sinav_kaydi = 0
                tamamlanan_sinav_kaydi = 0
                toplam_ogr_all = 0
                islenen_ogr_all = 0
                grup_kartlari = []

                for sube in tum_subeler_r:
                    sube_sinavlari = filtrele_sube_sinavlari(modul_sinavlari, sec_modul_r, sube)
                    ek_not_sinavlari = [sk for (sk, sb) in notlar_map.keys() if sb == sube and sk not in sube_sinavlari]
                    sube_sinavlari = sorted(set(sube_sinavlari + ek_not_sinavlari))
                    if not sube_sinavlari:
                        continue

                    toplam_ogrenci = sube_ogr_counts.get(sube, 0)
                    dan_list = sube_danisman_map.get(sube, [])
                    dan_etiket = f"🎓 Danışman: {', '.join(dan_list)}" if dan_list else "Danışman atanmadı"

                    sube_tamam_say = 0
                    sube_satir_html = []

                    for sk in sube_sinavlari:
                        v_json = notlar_map.get((sk, sube))
                        notlanan_say = 0
                        girmeyen_say = 0
                        kayit_satir_say = 0

                        if v_json:
                            df_not = pd.read_json(io.StringIO(v_json))
                            kayit_satir_say = len(df_not)
                            if "Sınava Girdi" in df_not.columns:
                                girdi_ser = df_not["Sınava Girdi"].apply(
                                    lambda x: False if str(x).strip().lower() in ["false", "0", "0.0"] or x is False else True
                                )
                            else:
                                girdi_ser = pd.Series([True] * len(df_not), index=df_not.index)

                            not_ser = (
                                pd.to_numeric(df_not["Sınav Notu"], errors="coerce").fillna(0.0)
                                if "Sınav Notu" in df_not.columns
                                else pd.Series([0.0] * len(df_not), index=df_not.index)
                            )
                            girmeyen_say = int((~girdi_ser).sum())
                            notlanan_say = int((girdi_ser & (not_ser > 0)).sum())

                        payda = max(toplam_ogrenci, kayit_satir_say)
                        islenen_ogr = min(notlanan_say + girmeyen_say, payda) if payda > 0 else 0
                        yuzde = min(int(round((islenen_ogr / payda) * 100)), 100) if payda > 0 else 0
                        tamam_mi = (payda > 0 and islenen_ogr >= payda)

                        toplam_sinav_kaydi += 1
                        toplam_ogr_all += payda
                        islenen_ogr_all += islenen_ogr
                        if tamam_mi:
                            tamamlanan_sinav_kaydi += 1
                            sube_tamam_say += 1

                        if sadece_eksikler and tamam_mi:
                            continue

                        if tamam_mi:
                            st_badge = '<span class="an-status-ok">Tamamlandı</span>'
                        elif islenen_ogr > 0:
                            st_badge = '<span class="an-status-mid">Devam Ediyor</span>'
                        else:
                            st_badge = '<span class="an-status-low">Başlanmadı</span>'

                        if girmeyen_say > 0:
                            detay_txt = f"{notlanan_say} Not + {girmeyen_say} Girmedi · {islenen_ogr}/{payda} (%{yuzde})"
                        else:
                            detay_txt = f"{islenen_ogr} / {payda} (%{yuzde})"

                        bar_col = _bar_color(yuzde)
                        sube_satir_html.append(
                            f'<div class="an-radar-sub-row">'
                            f'<div class="an-radar-sub-top">'
                            f'<div style="font-size:13px; font-weight:600; color:var(--text-main, #1E293B);">📝 {sk.replace("_", " ")}</div>'
                            f'<div style="display:flex; align-items:center; gap:10px;">'
                            f'<span style="font-size:12px; font-weight:600; color:var(--text-muted, #64748B);">{detay_txt}</span>'
                            f'{st_badge}</div>'
                            f'</div>'
                            f'<div class="an-bar-bg"><div class="an-bar-fill" style="width:{yuzde}%; background:{bar_col};"></div></div>'
                            f'</div>'
                        )

                    if not sube_satir_html:
                        continue

                    sube_ozet_cls = "an-status-ok" if sube_tamam_say == len(sube_sinavlari) else ("an-status-mid" if sube_tamam_say > 0 else "an-status-low")
                    grup_kartlari.append(
                        f'<div class="an-radar-group">'
                        f'<div class="an-radar-group-head">'
                        f'<div>'
                        f'<strong style="color:var(--heading-col, #1A365D); font-size:15px;">🏫 {sube}</strong> '
                        f'<span style="color:var(--text-muted, #64748B); font-size:12.5px; margin-left:6px;">{dan_etiket} · {toplam_ogrenci} Öğrenci</span>'
                        f'</div>'
                        f'<div><span class="{sube_ozet_cls}">{sube_tamam_say} / {len(sube_sinavlari)} Sınav Tamam</span></div>'
                        f'</div>'
                        f'{"".join(sube_satir_html)}'
                        f'</div>'
                    )

                genel_yuzde = (islenen_ogr_all / toplam_ogr_all * 100) if toplam_ogr_all > 0 else 0.0
                st.markdown(
                    _kpi_cards_html([
                        ("Genel İlerleme", f"%{genel_yuzde:.1f}", True),
                        ("Tamamlanan Sınav Kaydı", f"{tamamlanan_sinav_kaydi} / {toplam_sinav_kaydi}", False),
                        ("İşlenen / Toplam Öğrenci", f"{islenen_ogr_all} / {toplam_ogr_all}", False),
                    ]),
                    unsafe_allow_html=True,
                )
                if grup_kartlari:
                    st.markdown("".join(grup_kartlari), unsafe_allow_html=True)
                else:
                    st.success(f"🎉 {sec_modul_r} modülündeki tüm şube ve sınav girişleri eksiksiz tamamlanmış!")

    # ----------------------------------------------------
    # 2. OBS EXCEL ÇIKTISI (MODÜL -> ŞUBE -> SINAV)
    # ----------------------------------------------------
    elif rapor_kapsami == "📥 OBS Excel Çıktısı":
        st.markdown(
            _banner_html(
                "OBS Toplu Not Aktarım Çıktısı",
                "Seçili modül, şube (veya tüm şubeler) ve sınav için öğrenci notlarını OBS formatında dışa aktarır",
                "Excel (.xlsx)",
            ),
            unsafe_allow_html=True,
        )
        with st.container(border=True):
            _, sec_sube_obs, sec_sinav = _kademeli_modul_sube_sinav(
                cur, "obs", allow_all_sube=True, only_with_notes=False
            )
            if sec_sinav and st.button("🚀 OBS Formatında Excel Üret", type="primary"):
                if sec_sube_obs == "Tüm Şubeler":
                    cur.execute("SELECT sube, veri_json FROM notlar WHERE sinav_kodu=%s", (sec_sinav,))
                else:
                    cur.execute("SELECT sube, veri_json FROM notlar WHERE sinav_kodu=%s AND sube=%s", (sec_sinav, sec_sube_obs))
                not_verileri = cur.fetchall()
                if not not_verileri:
                    st.error("Bu seçim için girilmiş hiçbir not bulunamadı!")
                else:
                    obs_listesi = []
                    for sube, veri_json in not_verileri:
                        df_temp = pd.read_json(io.StringIO(veri_json))
                        if "Ogrenci_No" in df_temp.columns and "Sınav Notu" in df_temp.columns:
                            for _, row in df_temp.iterrows():
                                ogr_no = str(row["Ogrenci_No"]).strip()
                                notu = row["Sınav Notu"]
                                if ogr_no and ogr_no.lower() != "nan":
                                    obs_listesi.append({"Öğrenci No": ogr_no, "Notu": notu})

                    if obs_listesi:
                        df_obs = pd.DataFrame(obs_listesi).sort_values(by="Öğrenci No")
                        buffer = io.BytesIO()
                        with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
                            df_obs.to_excel(writer, index=False, sheet_name="OBS_Aktarim")
                        buffer.seek(0)
                        dosya_ek = "" if sec_sube_obs == "Tüm Şubeler" else f"_{sec_sube_obs}"
                        st.success(f"{len(df_obs)} öğrenci için OBS formatı hazır!")
                        st.download_button("📥 Excel Dosyasını İndir", data=buffer, file_name=f"OBS_{sec_sinav}{dosya_ek}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                    else:
                        st.warning("Excel formatına uygun öğrenci/not kaydı bulunamadı.")

    # ----------------------------------------------------
    # 3. DÖNEM SONU KONSOLİDE BAŞARI (MODÜL -> ŞUBE -> SINAVLAR)
    # ----------------------------------------------------
    elif rapor_kapsami == "🏆 Dönem Sonu Konsolide":
        st.markdown(
            _banner_html(
                "Dönem Sonu Konsolide Başarı Hesaplayıcı",
                "Birden fazla sınavı ağırlıklı ortalama ile birleştirip geçme/kalma durumlarını analiz eder",
                "Çoklu Sınav",
            ),
            unsafe_allow_html=True,
        )
        with st.container(border=True):
            _, sec_sube_k, secilen_sinavlar_konsolide = _kademeli_modul_sube_sinav(
                cur, "kons", allow_all_sube=True, only_with_notes=False, multi_exam=True
            )
            hesapla_btn = False
            agirliklar = {}
            gecme_notu = 65
            if secilen_sinavlar_konsolide:
                c_weights = st.columns(len(secilen_sinavlar_konsolide))
                toplam_agirlik = 0
                for i, sk in enumerate(secilen_sinavlar_konsolide):
                    with c_weights[i]:
                        w = st.number_input(f"{sk} Ağırlığı (%)", min_value=0, max_value=100, value=100 // len(secilen_sinavlar_konsolide), key=f"kw_{sk}")
                        agirliklar[sk] = w
                        toplam_agirlik += w
                if toplam_agirlik != 100:
                    st.error(f"⚠️ Toplam ağırlık 100 olmalıdır! (Şu an: {toplam_agirlik})")
                else:
                    gecme_notu = st.number_input("Geçme Barajı", min_value=0, max_value=100, value=65)
                    hesapla_btn = st.button("Hesapla", type="primary")

        if secilen_sinavlar_konsolide and hesapla_btn:
            if sec_sube_k == "Tüm Şubeler":
                cur.execute("SELECT sinav_kodu, sube, veri_json FROM notlar WHERE sinav_kodu = ANY(%s)", (secilen_sinavlar_konsolide,))
            else:
                cur.execute("SELECT sinav_kodu, sube, veri_json FROM notlar WHERE sinav_kodu = ANY(%s) AND sube=%s", (secilen_sinavlar_konsolide, sec_sube_k))
            ogr_dict = {}
            for s_kodu, s_sube, v_json in cur.fetchall():
                df_temp = pd.read_json(io.StringIO(v_json))
                if "Sınav Notu" in df_temp.columns:
                    for _, r in df_temp.iterrows():
                        o_no = str(r.get("Ogrenci_No", ""))
                        if not o_no:
                            continue
                        if o_no not in ogr_dict:
                            ogr_dict[o_no] = {"Öğrenci No": o_no, "Ad Soyad": r.get("Ad_Soyad", ""), "Şube": s_sube}
                        ogr_dict[o_no][s_kodu] = r["Sınav Notu"]
            if not ogr_dict:
                st.warning("Not bulunamadı.")
            else:
                sonuclar = []
                for o_no, data in ogr_dict.items():
                    nihai_puan = sum(data.get(sk, 0) * (agirliklar[sk] / 100) for sk in secilen_sinavlar_konsolide)
                    for sk in secilen_sinavlar_konsolide:
                        if sk not in data:
                            data[sk] = 0
                    data["Nihai Puan"] = round(nihai_puan, 2)
                    data["Durum"] = "BAŞARILI" if nihai_puan >= gecme_notu else "BAŞARISIZ"
                    sonuclar.append(data)
                df_sonuc = pd.DataFrame(sonuclar).sort_values(by="Nihai Puan", ascending=False)
                basarili_say = int((df_sonuc["Durum"] == "BAŞARILI").sum())
                basarisiz_say = int((df_sonuc["Durum"] == "BAŞARISIZ").sum())
                basari_orani = (basarili_say / len(df_sonuc) * 100) if len(df_sonuc) > 0 else 0.0
                st.markdown(
                    _kpi_cards_html([
                        ("Başarı Oranı", f"%{basari_orani:.1f}", True),
                        ("Başarılı Öğrenci", str(basarili_say), False),
                        ("Başarısız Öğrenci", str(basarisiz_say), False),
                        ("Genel Ortalama", f"{df_sonuc['Nihai Puan'].mean():.2f}", False),
                    ]),
                    unsafe_allow_html=True,
                )
                try:
                    styled_df = df_sonuc.style.map(lambda x: 'background-color: #DCFCE7; color: #166534; font-weight: bold;' if x == 'BAŞARILI' else 'background-color: #FEE2E2; color: #991B1B; font-weight: bold;' if x == 'BAŞARISIZ' else '', subset=['Durum'])
                except Exception:
                    styled_df = df_sonuc.style.applymap(lambda x: 'background-color: #DCFCE7; color: #166534; font-weight: bold;' if x == 'BAŞARILI' else 'background-color: #FEE2E2; color: #991B1B; font-weight: bold;' if x == 'BAŞARISIZ' else '', subset=['Durum'])
                st.dataframe(styled_df, use_container_width=True, hide_index=True)

    # ----------------------------------------------------
    # 4. MADDE AYIRT EDİCİLİK (MODÜL -> ŞUBE -> SINAV)
    # ----------------------------------------------------
    elif rapor_kapsami == "🎯 Madde Ayırt Edicilik":
        with st.container(border=True):
            _, sec_sube_md, secilen_sinav = _kademeli_modul_sube_sinav(
                cur, "md", allow_all_sube=True, only_with_notes=True
            )
            baslat = st.button("Analizi Başlat", type="primary") if secilen_sinav else False

        if secilen_sinav and baslat:
            df_tos = pd.read_sql_query("SELECT ana_bolum, alt_bolum, max_puan FROM sinav_tos WHERE sinav_kodu=%s", conn, params=(secilen_sinav,))
            max_puanlar = {f"{r['ana_bolum']} - {r['alt_bolum']}": float(r['max_puan']) for _, r in df_tos.iterrows()}
            if sec_sube_md == "Tüm Şubeler":
                cur.execute("SELECT veri_json FROM notlar WHERE sinav_kodu=%s", (secilen_sinav,))
            else:
                cur.execute("SELECT veri_json FROM notlar WHERE sinav_kodu=%s AND sube=%s", (secilen_sinav, sec_sube_md))
            tum_ogrenciler = []
            for j in cur.fetchall():
                tum_ogrenciler.extend(pd.read_json(io.StringIO(j[0])).to_dict('records'))
            df_hepsi = pd.DataFrame(tum_ogrenciler)
            if "Sınava Girdi" in df_hepsi.columns:
                df_hepsi = df_hepsi[df_hepsi["Sınava Girdi"] == True]
            if "Sınav Notu" not in df_hepsi.columns or len(df_hepsi) < 10:
                st.warning("Aktif katılımcı verisi yetersiz (En az 10 öğrenci).")
            else:
                df_hepsi = df_hepsi.sort_values(by="Sınav Notu", ascending=False)
                n_27 = max(1, int(len(df_hepsi) * 0.27))
                df_ust, df_alt = df_hepsi.head(n_27), df_hepsi.tail(n_27)
                sonuclar = []
                for bolum, max_p in max_puanlar.items():
                    if bolum in df_hepsi.columns:
                        ust_ortalama = df_ust[bolum].mean()
                        alt_ortalama = df_alt[bolum].mean()
                        d_index = (ust_ortalama / max_p if max_p > 0 else 0) - (alt_ortalama / max_p if max_p > 0 else 0)
                        durum = "Çok İyi Madde" if d_index >= 0.40 else "İyi Madde" if d_index >= 0.30 else "Zayıf Madde" if d_index >= 0.20 else "Revize Edilmeli"
                        sonuclar.append({"Bölüm": bolum, "Max": max_p, "Üst %27": round(ust_ortalama, 2), "Alt %27": round(alt_ortalama, 2), "D İndeksi": round(d_index, 3), "Yorum": durum})
                df_s = pd.DataFrame(sonuclar)
                if not df_s.empty:
                    iyi_say = int(df_s["Yorum"].isin(["Çok İyi Madde", "İyi Madde"]).sum())
                    revize_say = int((df_s["Yorum"] == "Revize Edilmeli").sum())
                    st.markdown(
                        _banner_html(
                            f"{secilen_sinav.replace('_', ' ')} — Madde Ayırt Edicilik Analizi",
                            f"Kapsam: {sec_sube_md} · Üst ve Alt %27 grup karşılaştırması (n={len(df_hepsi)})",
                            f"{len(df_s)} Bölüm",
                        ),
                        unsafe_allow_html=True,
                    )
                    st.markdown(
                        _kpi_cards_html([
                            ("Ortalama D İndeksi", f"{df_s['D İndeksi'].mean():.3f}", True),
                            ("Çok İyi / İyi Madde", str(iyi_say), False),
                            ("Revize Edilmeli", str(revize_say), False),
                            ("Aktif Katılımcı", str(len(df_hepsi)), False),
                        ]),
                        unsafe_allow_html=True,
                    )

                    def renk_ver(val):
                        if not isinstance(val, str): return ''
                        if "Çok İyi" in val: return 'background-color: #DCFCE7; color: #166534; font-weight: bold;'
                        if "İyi Madde" in val: return 'color: #166534; font-weight: bold;'
                        if "Zayıf" in val: return 'background-color: #FEF9C3; color: #854D0E; font-weight: bold;'
                        if "Revize" in val: return 'background-color: #FEE2E2; color: #991B1B; font-weight: bold;'
                        return ''

                    try:
                        styler = df_s.style.map(renk_ver, subset=['Yorum'])
                    except AttributeError:
                        styler = df_s.style.applymap(renk_ver, subset=['Yorum'])
                    st.dataframe(styler, use_container_width=True, hide_index=True)

    # ----------------------------------------------------
    # 5. PUANLAYICI GÜVENİRLİĞİ (MODÜL -> ŞUBE -> SINAV)
    # ----------------------------------------------------
    elif rapor_kapsami == "⚖️ Puanlayıcı Güvenirliği":
        with st.container(border=True):
            _, sec_sube_ir, secilen_sinav_ir = _kademeli_modul_sube_sinav(
                cur, "ir", allow_all_sube=True, only_with_notes=True
            )
            baslat_ir = st.button("Güvenirlik Analizi Çıkar", type="primary") if secilen_sinav_ir else False

        if secilen_sinav_ir and baslat_ir:
            if sec_sube_ir == "Tüm Şubeler":
                cur.execute("SELECT veri_json FROM notlar WHERE sinav_kodu=%s", (secilen_sinav_ir,))
            else:
                cur.execute("SELECT veri_json FROM notlar WHERE sinav_kodu=%s AND sube=%s", (secilen_sinav_ir, sec_sube_ir))
            tum_ogrenciler = []
            for j in cur.fetchall():
                tum_ogrenciler.extend(pd.read_json(io.StringIO(j[0])).to_dict('records'))
            df_ir = pd.DataFrame(tum_ogrenciler)
            if "Sınava Girdi" in df_ir.columns:
                df_ir = df_ir[df_ir["Sınava Girdi"] == True]
            okuma_1_kolonlari = [c for c in df_ir.columns if "(1. Okuma)" in c or "1st" in c]
            if not okuma_1_kolonlari:
                st.warning("'(1. Okuma)' veya '1st' etiketi taşıyan çift okuma sütunu bulunamadı.")
            else:
                st.markdown(
                    _banner_html(
                        f"{secilen_sinav_ir.replace('_', ' ')} — Puanlayıcı Güvenirliği",
                        f"Kapsam: {sec_sube_ir} · Çift okuma korelasyon ve sapma analizi",
                        "Inter-Rater",
                    ),
                    unsafe_allow_html=True,
                )
                for ok1_col in okuma_1_kolonlari:
                    ok2_col = ok1_col.replace("(1. Okuma)", "(2. Okuma)") if "(1. Okuma)" in ok1_col else ok1_col.replace("1st", "2nd")
                    if ok2_col in df_ir.columns:
                        st.markdown(f'<div class="analytics-sub-title">📊 Beceri: {ok1_col.replace(" - (1. Okuma)", "").replace(" 1st", "")}</div>', unsafe_allow_html=True)
                        df_cift = df_ir[['Ad_Soyad', ok1_col, ok2_col]].copy().dropna()
                        df_cift[ok1_col] = pd.to_numeric(df_cift[ok1_col], errors='coerce')
                        df_cift[ok2_col] = pd.to_numeric(df_cift[ok2_col], errors='coerce')
                        df_cift = df_cift.dropna()
                        df_cift['Puan Farkı'] = abs(df_cift[ok1_col] - df_cift[ok2_col])
                        if len(df_cift) > 2:
                            r_degeri = df_cift[ok1_col].corr(df_cift[ok2_col])
                            st.markdown(
                                _kpi_cards_html([
                                    ("Korelasyon (r)", f"{r_degeri:.2f}", True),
                                    ("1. Okuma Ort.", f"{df_cift[ok1_col].mean():.2f}", False),
                                    ("2. Okuma Ort.", f"{df_cift[ok2_col].mean():.2f}", False),
                                ]),
                                unsafe_allow_html=True,
                            )
                            st.write("**⚠️ Yüksek Sapma (Fark > 10):**")
                            st.dataframe(df_cift[df_cift['Puan Farkı'] > 10].sort_values(by="Puan Farkı", ascending=False), use_container_width=True, hide_index=True)

    # ----------------------------------------------------
    # 6. BİREYSEL KARNELER (MODÜL -> ŞUBE -> SINAV -> ÖĞRENCİ)
    # ----------------------------------------------------
    elif rapor_kapsami == "👤 Bireysel Karneler":
        with st.container(border=True):
            _, sec_sube, sec_sinav = _kademeli_modul_sube_sinav(
                cur, "bk", allow_all_sube=False, only_with_notes=True
            )

        if sec_sube and sec_sinav:
            cur.execute("SELECT tolerans FROM sinav_ayarlari WHERE sinav_kodu=%s", (sec_sinav,))
            tol_res = cur.fetchone()
            sinav_tol = int(tol_res[0]) if (tol_res and tol_res[0] is not None) else 6

            cur.execute("SELECT ana_bolum, alt_bolum, kazanimlar, max_puan FROM sinav_tos WHERE sinav_kodu=%s", (sec_sinav,))
            tos_df = pd.DataFrame(cur.fetchall(), columns=["ana_bolum", "alt_bolum", "kazanimlar", "max_puan"])

            cur.execute("SELECT veri_json FROM notlar WHERE sinav_kodu=%s AND sube=%s", (sec_sinav, sec_sube))
            row_json = cur.fetchone()
            df_k = pd.read_json(io.StringIO(row_json[0])) if row_json else pd.DataFrame()

            if not df_k.empty:
                if "Sınava Girdi" not in df_k.columns:
                    df_k["Sınava Girdi"] = True
                df_k_aktif = df_k[df_k["Sınava Girdi"] == True].copy()
                sinif_genel_ort = pd.to_numeric(df_k_aktif["Sınav Notu"], errors='coerce').fillna(0.0).mean() if not df_k_aktif.empty else 0.0

                with st.container(border=True):
                    sec_ogr = st.selectbox("4. Öğrenci Seçin", df_k['Ad_Soyad'].tolist())
                ogr_veri = df_k[df_k['Ad_Soyad'] == sec_ogr].iloc[0]

                bkl = ogr_veri.get('Kitapçık', 'A')
                st.markdown(
                    _banner_html(
                        f"{sec_ogr} — Bireysel Performans Karnesi",
                        f"{sec_sinav.replace('_', ' ')} · Şube: {sec_sube} · Öğrenci No: {ogr_veri.get('Ogrenci_No', '')}",
                        f"Kitapçık {bkl}",
                    ),
                    unsafe_allow_html=True,
                )
                st.markdown(
                    _kpi_cards_html([
                        ("Toplam Puan", f"{ogr_veri.get('Sınav Notu', 0)}", True),
                        ("Sınıf Ortalaması", f"{sinif_genel_ort:.2f}", False),
                        ("Şube", str(sec_sube), False),
                        ("Kitapçık", str(bkl), False),
                    ]),
                    unsafe_allow_html=True,
                )

                katildi_mi = bool(ogr_veri.get('Sınava Girdi', True))
                if not katildi_mi:
                    st.error("⚠️ Bu öğrenci sınava katılmamıştır. (Absent)")
                else:
                    satirlar = karne_satirlari_hazirla(tos_df, df_k_aktif, ogr_veri, sinav_tol)
                    st.markdown('<div class="analytics-sub-title">🎯 Beceri ve Kazanım Profili</div>', unsafe_allow_html=True)
                    with st.container(border=True):
                        skill_data = [
                            (s['bolum'], s['kazanim'], f"{s['puan']:g} / {s['max']:g} · Ort: {s['sinif_ort']:.1f}", s['yuzde'])
                            for s in satirlar
                        ]
                        st.markdown(_skill_rows_html(skill_data), unsafe_allow_html=True)

                    if st.button("📄 PDF Karne Oluştur", type="primary"):
                        r_veri = [{
                            'sinav_kodu': sec_sinav,
                            'ogr_no': str(ogr_veri.get('Ogrenci_No', '')).strip(),
                            'ogr_ad': sec_ogr,
                            'sube': sec_sube,
                            'kitapcik': bkl,
                            'toplam_not': ogr_veri.get('Sınav Notu', 0),
                            'sinif_genel_ort': sinif_genel_ort,
                            'satirlar': satirlar
                        }]
                        pdf_buf = create_modern_pdf(r_veri)
                        if pdf_buf:
                            st.success("PDF başarıyla oluşturuldu!")
                            st.download_button("📥 PDF Olarak İndir", data=pdf_buf, file_name=f"{tr_to_eng(sec_ogr).replace(' ', '_')}_ReportCard.pdf", mime="application/pdf")

    # ----------------------------------------------------
    # 7. SINIF / ŞUBE RAPORU (MODÜL -> ŞUBE -> SINAV)
    # ----------------------------------------------------
    elif rapor_kapsami == "🏫 Sınıf / Şube Raporu":
        with st.container(border=True):
            _, sec_sube, sec_sinav = _kademeli_modul_sube_sinav(
                cur, "sr", allow_all_sube=False, only_with_notes=True
            )

        if sec_sube and sec_sinav:
            cur.execute("SELECT tolerans FROM sinav_ayarlari WHERE sinav_kodu=%s", (sec_sinav,))
            _tol_sr = cur.fetchone()
            sinav_tol_sr = int(_tol_sr[0]) if (_tol_sr and _tol_sr[0] is not None) else 6

            cur.execute("SELECT ana_bolum, alt_bolum, kazanimlar, max_puan FROM sinav_tos WHERE sinav_kodu=%s", (sec_sinav,))
            tos_df = pd.DataFrame(cur.fetchall(), columns=["ana_bolum", "alt_bolum", "kazanimlar", "max_puan"])
            current_tos_cols_sr = list(dict.fromkeys([f"{row['ana_bolum']} - {row['alt_bolum']}" for _, row in tos_df.iterrows()]))
            tos_dict = {f"{row['ana_bolum']} - {row['alt_bolum']}": {"max": float(row['max_puan']), "kazanim": row['kazanimlar']} for _, row in tos_df.iterrows()}
            max_puan_sr = {k: v["max"] for k, v in tos_dict.items()}

            cift_ort_sr, islenenler_sr, _, _ = _tespit_cift_okumalar(current_tos_cols_sr, max_puan_sr)
            c1_to_pair_sr = {col1: (etk, col1, col2, col3) for etk, col1, col2, col3 in cift_ort_sr}

            cur.execute("SELECT veri_json FROM notlar WHERE sinav_kodu=%s AND sube=%s", (sec_sinav, sec_sube))
            row_json = cur.fetchone()
            df_s = pd.read_json(io.StringIO(row_json[0])) if row_json else pd.DataFrame()

            if not df_s.empty:
                if "Sınava Girdi" not in df_s.columns:
                    df_s["Sınava Girdi"] = True
                if "Kitapçık" not in df_s.columns:
                    df_s["Kitapçık"] = "A"
                df_s["Sınava Girdi"] = df_s["Sınava Girdi"].apply(_is_girdi).astype(bool)
                df_s["Sınav Notu"] = pd.to_numeric(df_s["Sınav Notu"], errors="coerce").fillna(0.0)
                df_aktif = df_s[df_s["Sınava Girdi"] == True].copy()

                for c in tos_dict.keys():
                    if c in df_aktif.columns:
                        df_aktif[c] = pd.to_numeric(df_aktif[c].astype(str).str.replace(',', '.'), errors='coerce').fillna(0.0)

                # Sınıf Raporu ve Excel çıktısı için çift okuma (1st/2nd/3rd) sütunlarını tek ortalama sütununda birleştir
                df_rapor_s = df_s.copy()
                rapor_tos_dict = {}
                for col in current_tos_cols_sr:
                    if col in c1_to_pair_sr:
                        etk, col1, col2, col3 = c1_to_pair_sr[col]
                        if (col1 in df_s.columns) or (col2 in df_s.columns):
                            ort_degerler = []
                            for _, r in df_s.iterrows():
                                if bool(r.get("Sınava Girdi", True)):
                                    ort_degerler.append(_hesapla_cift_okuma_ort(r, col1, col2, col3, sinav_tol_sr)[0])
                                else:
                                    ort_degerler.append(0.0)
                            df_rapor_s[etk] = ort_degerler
                            kaz_txt = tos_dict[col1]["kazanim"] or tos_dict.get(col2, {}).get("kazanim", "")
                            rapor_tos_dict[etk] = {
                                "max": max(tos_dict[col1]["max"], tos_dict.get(col2, {}).get("max", 0.0)),
                                "kazanim": kaz_txt,
                            }
                    elif col in islenenler_sr:
                        # 2. ve 3. okuma alt sütunlarını sınıf raporu ve Excel çıktısında gizle
                        continue
                    else:
                        if col in df_rapor_s.columns:
                            df_rapor_s[col] = pd.to_numeric(
                                df_rapor_s[col].astype(str).str.replace(',', '.'), errors='coerce'
                            ).fillna(0.0)
                            rapor_tos_dict[col] = tos_dict[col]

                df_rapor_aktif = df_rapor_s[df_rapor_s["Sınava Girdi"] == True].copy()

                st.markdown(
                    _banner_html(
                        f"{sec_sube} Şubesi — {sec_sinav.replace('_', ' ')} Performans Raporu",
                        "Genel sınıf istatistikleri, beceri kazanım analizi ve toplu dışa aktarım merkezi",
                        f"{len(df_rapor_aktif)} / {len(df_rapor_s)} Katılım",
                    ),
                    unsafe_allow_html=True,
                )

                st.markdown(
                    _kpi_cards_html([
                        ("Sınıf Ortalaması", f"{df_rapor_aktif['Sınav Notu'].mean():.2f}" if not df_rapor_aktif.empty else "0.00", True),
                        ("Medyan", f"{df_rapor_aktif['Sınav Notu'].median():.2f}" if not df_rapor_aktif.empty else "0.00", False),
                        ("En Yüksek Not", f"{df_rapor_aktif['Sınav Notu'].max():.2f}" if not df_rapor_aktif.empty else "0.00", False),
                        ("En Düşük Not", f"{df_rapor_aktif['Sınav Notu'].min():.2f}" if not df_rapor_aktif.empty else "0.00", False),
                    ]),
                    unsafe_allow_html=True,
                )

                st.markdown('<div class="analytics-sub-title">🎯 Beceri Bazlı Sınıf Ortalamaları</div>', unsafe_allow_html=True)
                beceri_listesi_pdf = []
                skill_rows = []
                for col, veri_dict in rapor_tos_dict.items():
                    if col in df_rapor_aktif.columns:
                        ort = df_rapor_aktif[col].mean() if not df_rapor_aktif.empty else 0
                        m_puan = veri_dict['max']
                        yuzde = (ort / m_puan * 100) if m_puan > 0 else 0
                        beceri_listesi_pdf.append({"isim": col, "kazanim": veri_dict['kazanim'], "ort": ort, "max": m_puan, "yuzde": yuzde})
                        skill_rows.append((col, veri_dict['kazanim'], f"Ort: {ort:.1f} / {m_puan:g}", yuzde))

                with st.container(border=True):
                    if skill_rows:
                        st.markdown(_skill_rows_html(skill_rows), unsafe_allow_html=True)
                    else:
                        st.info("Beceri verisi bulunamadı.")

                st.markdown('<div class="analytics-sub-title">📋 Öğrenci Detay Tablosu</div>', unsafe_allow_html=True)
                cols_to_show = ["Ogrenci_No", "Ad_Soyad", "Kitapçık", "Sınava Girdi", "Sınav Notu"] + [c for c in rapor_tos_dict.keys() if c in df_rapor_s.columns]
                st.dataframe(df_rapor_s[cols_to_show].sort_values(by="Sınav Notu", ascending=False), use_container_width=True, hide_index=True)

                st.markdown('<div class="analytics-sub-title">📤 Rapor ve Karne Dışa Aktarım</div>', unsafe_allow_html=True)
                with st.container(border=True):
                    c_btn1, c_btn2 = st.columns(2)
                    with c_btn1:
                        if st.button("📊 Sınıf Raporunu Excel Olarak İndir (Tek Sayfa - Kurumsal)", type="primary", use_container_width=True):
                            buffer = create_corporate_class_excel(sec_sinav, sec_sube, df_rapor_s, df_rapor_aktif, cols_to_show, beceri_listesi_pdf)
                            st.success("Kurumsal tek sayfalık Excel sınıf raporu hazırlandı!")
                            st.download_button("📥 Excel Raporunu İndir", data=buffer, file_name=f"{sec_sube}_{sec_sinav}_Sinif_Raporu.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)

                    with c_btn2:
                        if st.button("📦 Tüm Sınıfın Karnelerini Oluştur (Ayrı PDF - ZIP)", use_container_width=True):
                            if df_aktif.empty:
                                st.warning("Sınava giren öğrenci bulunmuyor.")
                            else:
                                cur.execute("SELECT tolerans FROM sinav_ayarlari WHERE sinav_kodu=%s", (sec_sinav,))
                                tol_res = cur.fetchone()
                                sinav_tol = int(tol_res[0]) if (tol_res and tol_res[0] is not None) else 6
                                sinif_genel_ort = pd.to_numeric(df_aktif["Sınav Notu"], errors='coerce').fillna(0.0).mean() if not df_aktif.empty else 0.0

                                zip_buffer = io.BytesIO()
                                with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
                                    for _, row in df_aktif.sort_values(by="Ad_Soyad").iterrows():
                                        ogr_no = str(row.get('Ogrenci_No', '')).strip()
                                        ogr_ad = str(row.get('Ad_Soyad', '')).strip()
                                        toplam = row.get('Sınav Notu', 0)
                                        bkl = row.get('Kitapçık', 'A')
                                        satirlar = karne_satirlari_hazirla(tos_df, df_aktif, row, sinav_tol)

                                        tek_veri = [{
                                            'sinav_kodu': sec_sinav,
                                            'ogr_no': ogr_no,
                                            'ogr_ad': ogr_ad,
                                            'sube': sec_sube,
                                            'kitapcik': bkl,
                                            'toplam_not': toplam,
                                            'sinif_genel_ort': sinif_genel_ort,
                                            'satirlar': satirlar
                                        }]
                                        pdf_buf = create_modern_pdf(tek_veri)
                                        temiz_ad = tr_to_eng(ogr_ad).replace(" ", "_")
                                        dosya_adi = f"{ogr_no}_{temiz_ad}_ReportCard.pdf"
                                        zf.writestr(dosya_adi, pdf_buf.getvalue())

                                zip_buffer.seek(0)
                                st.success(f"{len(df_aktif)} öğrencinin karnesi ayrı PDF'ler halinde paketlendi!")
                                st.download_button(
                                    "📥 Tüm Karneleri İndir (ZIP)",
                                    data=zip_buffer,
                                    file_name=f"{sec_sube}_{sec_sinav}_Karneler.zip",
                                    mime="application/zip",
                                    use_container_width=True,
                                )

    cur.close()
    conn.close()

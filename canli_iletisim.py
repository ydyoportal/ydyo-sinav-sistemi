import html
from datetime import datetime, timezone, timedelta
import streamlit as st
from db_utils import (
    aktif_oturum_guncelle,
    get_aktif_kullanicilar,
    get_son_sohbet_mesajlari,
    sohbet_mesaji_ekle,
    sohbeti_temizle,
    get_sistem_duyurusu,
    set_sistem_duyurusu,
)

try:
    from zoneinfo import ZoneInfo
    _TR_TZ = ZoneInfo("Europe/Istanbul")
except Exception:
    _TR_TZ = timezone(timedelta(hours=3))

VARSAYILAN_BAKIM_METNI = (
    "Sistem kısa süre içinde güncellenip yeniden başlatılacaktır. "
    "Lütfen girdiğiniz notları ve değişiklikleri kaydediniz."
)


def _format_tr_saat(ts) -> str:
    """PostgreSQL timestamp değerini Türkiye saatine (HH:MM) çevirir."""
    if ts is None:
        return ""
    try:
        if isinstance(ts, str):
            ts = datetime.fromisoformat(ts.replace("Z", "+00:00"))
        if ts.tzinfo is None:
            ts = ts.replace(tzinfo=timezone.utc)
        return ts.astimezone(_TR_TZ).strftime("%H:%M")
    except Exception:
        return ""


def _kisa_rol_etiketi(rol: str) -> str:
    if rol == "Admin":
        return "Admin"
    if rol == "Testing":
        return "Testing"
    if rol == "Öğretim Elemanı":
        return "Hoca"
    return rol or "Kullanıcı"


def _rol_badge_sinifi(rol: str) -> str:
    if rol == "Admin":
        return "chat-role-admin"
    if rol == "Testing":
        return "chat-role-testing"
    return "chat-role-hoca"


@st.fragment(run_every="30s")
def render_duyuru_bandi():
    """
    Tüm kullanıcılara ekranın üstünde görünen Bakım / Yeniden Başlatma Duyuru Bandı.
    İzole fragment içinde 30 saniyede bir kendini yeniler; ana sayfayı ve not tablolarını asla sıfırlamaz.
    """
    if not st.session_state.get("giris_basarili"):
        return

    duyuru = get_sistem_duyurusu()
    if not duyuru.get("aktif") or not duyuru.get("mesaj", "").strip():
        return

    mesaj_html = html.escape(duyuru["mesaj"].strip()).replace("\n", "<br>")
    guncelleyen_html = html.escape(duyuru.get("guncelleyen") or "Sistem Yöneticisi")
    saat_str = _format_tr_saat(duyuru.get("guncelleme_zamani"))
    meta_str = f"{guncelleyen_html} · {saat_str}" if saat_str else guncelleyen_html

    st.markdown(
        f"""
        <div class="maintenance-banner" role="alert">
            <div class="maintenance-banner-icon">⚠️</div>
            <div class="maintenance-banner-body">
                <div class="maintenance-banner-title">SİSTEM DUYURUSU / BAKIM &amp; YENİDEN BAŞLATMA BİLDİRİMİ</div>
                <div class="maintenance-banner-text">{mesaj_html}</div>
                <div class="maintenance-banner-meta">Yayınlayan: {meta_str}</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


@st.fragment(run_every="30s")
def render_sidebar_canli_panel():
    """
    Sol menünün en altında yer alan izole canlı iletişim paneli:
    - 30 saniyede bir aktiflik (heartbeat) kaydını günceller (son 5 dk çevrimiçi sayılır)
    - Çevrimiçi kullanıcı listesini gösterir
    - Açılır genel sohbet kutusunu (son 40 mesaj) sunar
    - Admin için tek tıkla Sohbeti Temizle ve Bakım/Reboot Duyuru Bandı aç/kapa kontrollerini içerir
    Tam sayfayı asla yenilemez.
    """
    if not st.session_state.get("giris_basarili"):
        return

    k_adi = st.session_state.get("kullanici_adi", "")
    isim = st.session_state.get("isim", "") or k_adi
    rol = st.session_state.get("rol", "")

    # Aktiflik heartbeat kaydını güncelle
    aktif_oturum_guncelle(k_adi, isim, rol)

    aktifler = get_aktif_kullanicilar(dakika=5)
    mesajlar = get_son_sohbet_mesajlari(limit=40)

    st.markdown("<div class='sidebar-live-divider'></div>", unsafe_allow_html=True)

    # 1) Aktif Kullanıcı Listesi
    with st.expander(f"🟢 Çevrimiçi Kullanıcılar ({len(aktifler)})", expanded=True):
        if not aktifler:
            st.markdown(
                "<div class='sidebar-live-empty'>Şu an çevrimiçi kullanıcı görünmüyor.</div>",
                unsafe_allow_html=True,
            )
        else:
            satir_html = []
            for u in aktifler:
                u_isim = html.escape(u["isim"])
                u_rol = html.escape(_kisa_rol_etiketi(u["rol"]))
                rol_cls = _rol_badge_sinifi(u["rol"])
                siz_etiket = " <span class='sidebar-online-you'>(Siz)</span>" if u["kullanici_adi"] == k_adi else ""
                satir_html.append(
                    f"<div class='sidebar-online-item'>"
                    f"  <span class='sidebar-online-left'>"
                    f"    <span class='sidebar-online-dot'></span>"
                    f"    <span class='sidebar-online-name'>{u_isim}{siz_etiket}</span>"
                    f"  </span>"
                    f"  <span class='sidebar-role-pill {rol_cls}'>{u_rol}</span>"
                    f"</div>"
                )
            st.markdown(
                f"<div class='sidebar-online-list'>{''.join(satir_html)}</div>",
                unsafe_allow_html=True,
            )
        st.markdown(
            "<div class='sidebar-live-hint'>Son 5 dk aktif · 30 sn'de bir güncellenir</div>",
            unsafe_allow_html=True,
        )

    # 2) Açılır Genel Sohbet Kutusu (Son 40 Mesaj)
    with st.expander(f"💬 Genel Sohbet ({len(mesajlar)})", expanded=False):
        if not mesajlar:
            st.markdown(
                "<div class='sidebar-live-empty'>Henüz mesaj yok. Sistemdeki kullanıcılarla buradan hızlıca haberleşebilirsiniz.</div>",
                unsafe_allow_html=True,
            )
        else:
            msg_html = []
            for m in mesajlar:
                gonderen = html.escape(m["isim"])
                g_rol = html.escape(_kisa_rol_etiketi(m["rol"]))
                rol_cls = _rol_badge_sinifi(m["rol"])
                saat = _format_tr_saat(m.get("olusturma_zamani"))
                icerik = html.escape(m["mesaj"]).replace("\n", "<br>")
                kendi_cls = " own" if m["kullanici_adi"] == k_adi else ""
                msg_html.append(
                    f"<div class='sidebar-chat-msg{kendi_cls}'>"
                    f"  <div class='sidebar-chat-meta'>"
                    f"    <span class='sidebar-chat-author'>{gonderen}</span>"
                    f"    <span class='sidebar-chat-right'>"
                    f"      <span class='sidebar-role-pill {rol_cls}'>{g_rol}</span>"
                    f"      <span class='sidebar-chat-time'>{saat}</span>"
                    f"    </span>"
                    f"  </div>"
                    f"  <div class='sidebar-chat-text'>{icerik}</div>"
                    f"</div>"
                )
            st.markdown(
                f"<div class='sidebar-chat-box'><div class='sidebar-chat-inner'>{''.join(msg_html)}</div></div>",
                unsafe_allow_html=True,
            )

        with st.form("canli_sohbet_form", clear_on_submit=True):
            yeni_mesaj = st.text_input(
                "Mesajınız",
                placeholder="Mesaj yazın (örn. 5 dk sonra güncelleme var)...",
                max_chars=500,
                label_visibility="collapsed",
                key="canli_sohbet_input",
            )
            gonderildi = st.form_submit_button("📤 Gönder", use_container_width=True)
            if gonderildi and yeni_mesaj and yeni_mesaj.strip():
                sohbet_mesaji_ekle(k_adi, isim, rol, yeni_mesaj)
                st.rerun(scope="fragment")

        if st.button("🔄 Yenile", key="btn_sohbet_yenile", use_container_width=True):
            st.rerun(scope="fragment")
        if rol == "Admin":
            if st.button("🗑️ Sohbeti Temizle", key="btn_sohbet_temizle", use_container_width=True):
                sohbeti_temizle()
                st.rerun(scope="fragment")

    # 3) Admin İçin Bakım / Yeniden Başlatma Duyuru Bandı Aç/Kapa Alanı
    if rol == "Admin":
        duyuru = get_sistem_duyurusu()
        duyuru_aktif = bool(duyuru.get("aktif"))
        durum_etiket = "Aktif" if duyuru_aktif else "Kapalı"
        with st.expander(f"📢 Bakım / Reboot Duyurusu ({durum_etiket})", expanded=False):
            mevcut_metin = duyuru.get("mesaj") or VARSAYILAN_BAKIM_METNI
            duyuru_metni = st.text_area(
                "Duyuru Metni",
                value=mevcut_metin,
                max_chars=400,
                height=88,
                key="admin_duyuru_metni",
            )
            c_d1, c_d2 = st.columns(2)
            with c_d1:
                if st.button("📢 Yayınla", key="btn_duyuru_ac", use_container_width=True):
                    if duyuru_metni.strip():
                        set_sistem_duyurusu(True, duyuru_metni, isim)
                        st.session_state["_duyuru_bilgi"] = "Duyuru bandı açıldı (tüm ekranlarda en geç 30 sn içinde görünür)."
                        st.rerun(scope="fragment")
            with c_d2:
                if st.button("✅ Kapat", key="btn_duyuru_kapat", use_container_width=True, disabled=not duyuru_aktif):
                    set_sistem_duyurusu(False, duyuru_metni, isim)
                    st.session_state["_duyuru_bilgi"] = "Duyuru bandı kapatıldı."
                    st.rerun(scope="fragment")

            if st.session_state.get("_duyuru_bilgi"):
                st.markdown(
                    f"<div class='sidebar-live-hint'>{html.escape(st.session_state.pop('_duyuru_bilgi'))}</div>",
                    unsafe_allow_html=True,
                )

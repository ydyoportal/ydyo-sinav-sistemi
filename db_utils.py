import streamlit as st
import pandas as pd
import psycopg2
import io
import os
import base64
import hashlib

def get_logo_b64():
    if os.path.exists("logo.png"):
        try:
            with open("logo.png", "rb") as f:
                return base64.b64encode(f.read()).decode()
        except Exception:
            return ""
    return ""

def filtrele_sube_sinavlari(tum_sinavlar, modul, sube):
    modul_sinavlari = [s for s in tum_sinavlar if s.split("_")[0] == modul]
    sube_up = str(sube).upper().strip()
    tespit_kur = None
    for kur in ["A1", "A2", "B1", "B2", "PF"]:
        if sube_up.startswith(kur):
            tespit_kur = kur
            break
    if tespit_kur:
        kur_sinavlari = [s for s in modul_sinavlari if len(s.split("_")) > 1 and s.split("_")[1].upper() == tespit_kur]
        if kur_sinavlari:
            return kur_sinavlari
    return modul_sinavlari

def hash_sifre(sifre: str) -> str:
    if not sifre:
        return ""
    if len(sifre) == 64 and all(c in '0123456789abcdefABCDEF' for c in sifre):
        return sifre
    return hashlib.sha256((sifre + st.secrets["PASSWORD_SALT"]).encode('utf-8')).hexdigest()

def sifre_dogrula(girilen_sifre: str, hashli_sifre: str) -> bool:
    return hash_sifre(girilen_sifre) == hashli_sifre

def get_db_connection():
    return psycopg2.connect(st.secrets["SUPABASE_URI"])

@st.cache_resource
def check_and_update_schema():
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute("ALTER TABLE sinav_tos ADD COLUMN IF NOT EXISTS b_grubu_karsiligi TEXT DEFAULT '';")
        cur.execute("ALTER TABLE sinav_ayarlari ADD COLUMN IF NOT EXISTS kitapcik_turu TEXT DEFAULT 'Çoklu Kitapçık (A ve B)';")
        cur.execute("ALTER TABLE kullanicilar ADD COLUMN IF NOT EXISTS kapsam_uzmani BOOLEAN DEFAULT FALSE;")
        cur.execute("""
            CREATE TABLE IF NOT EXISTS modul_ayarlari (
                modul TEXT PRIMARY KEY,
                arsivli BOOLEAN DEFAULT FALSE
            );
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS mufredat_kazanimlari (
                id SERIAL PRIMARY KEY,
                modul TEXT NOT NULL,
                kur TEXT NOT NULL,
                ana_bolum TEXT NOT NULL,
                kazanim TEXT NOT NULL,
                hedef_agirlik REAL DEFAULT 0
            );
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS kapsam_degerlendirmeleri (
                sinav_kodu TEXT NOT NULL,
                tos_key TEXT NOT NULL,
                uzman_id TEXT NOT NULL,
                puan INTEGER NOT NULL,
                yorum TEXT DEFAULT '',
                guncelleme TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                PRIMARY KEY (sinav_kodu, tos_key, uzman_id)
            );
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS kapsam_uzman_atamalari (
                sinav_kodu TEXT NOT NULL,
                uzman_id TEXT NOT NULL,
                PRIMARY KEY (sinav_kodu, uzman_id)
            );
        """)
        conn.commit()
        cur.close()
        conn.close()
    except Exception:
        pass
    return True

def get_arsivli_moduller(conn=None):
    kendi_conn = False
    try:
        if conn is None:
            conn = get_db_connection()
            kendi_conn = True
        cur = conn.cursor()
        cur.execute("SELECT modul FROM modul_ayarlari WHERE arsivli = TRUE")
        arsivliler = {r[0] for r in cur.fetchall()}
        cur.close()
        if kendi_conn:
            conn.close()
        return arsivliler
    except Exception:
        if kendi_conn and conn is not None:
            try:
                conn.close()
            except Exception:
                pass
        return set()

def set_modul_arsiv(modul: str, arsivli: bool, sinavlari_kilitle: bool = False):
    conn = get_db_connection()
    cur = conn.cursor()
    cur.execute("""
        CREATE TABLE IF NOT EXISTS modul_ayarlari (
            modul TEXT PRIMARY KEY,
            arsivli BOOLEAN DEFAULT FALSE
        );
    """)
    cur.execute("""
        INSERT INTO modul_ayarlari (modul, arsivli)
        VALUES (%s, %s)
        ON CONFLICT (modul) DO UPDATE SET arsivli = EXCLUDED.arsivli;
    """, (modul, arsivli))
    if arsivli and sinavlari_kilitle:
        cur.execute("UPDATE sinavlar SET kilitli = TRUE WHERE sinav_kodu LIKE %s", (f"{modul}_%",))
    conn.commit()
    cur.close()
    conn.close()

def is_kapsam_uzmani(kullanici_adi: str) -> bool:
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute("SELECT COALESCE(kapsam_uzmani, FALSE) FROM kullanicilar WHERE kullanici_adi=%s", (kullanici_adi,))
        res = cur.fetchone()
        cur.close()
        conn.close()
        return bool(res[0]) if res else False
    except Exception:
        return False

def get_db_backup_excel():
    conn = get_db_connection()
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        tablolar = [
            "sinavlar", "sinav_ayarlari", "sinav_tos", "kullanicilar",
            "ogrenciler", "hoca_atamalari", "notlar", "modul_ayarlari",
            "mufredat_kazanimlari", "kapsam_degerlendirmeleri", "kapsam_uzman_atamalari"
        ]
        for t in tablolar:
            try:
                df = pd.read_sql_query(f"SELECT * FROM {t}", conn)
                df.to_excel(writer, sheet_name=t, index=False)
            except Exception:
                pass
    conn.close()
    buffer.seek(0)
    return buffer

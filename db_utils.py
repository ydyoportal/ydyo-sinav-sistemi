import streamlit as st
import pandas as pd
import psycopg2
from psycopg2 import extensions as pg_ext
from psycopg2.pool import ThreadedConnectionPool, PoolError
import io
import os
import time
import threading
import base64
import hashlib

_POOL_LOCK = threading.Lock()
_CONN_LAST_USED = {}
_PING_IDLE_SECONDS = 30.0


@st.cache_data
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


@st.cache_resource
def _get_db_pool():
    dsn = st.secrets["SUPABASE_URI"]
    try:
        return ThreadedConnectionPool(
            minconn=1,
            maxconn=8,
            dsn=dsn,
            keepalives=1,
            keepalives_idle=30,
            keepalives_interval=10,
            keepalives_count=5,
        )
    except Exception:
        return ThreadedConnectionPool(minconn=1, maxconn=8, dsn=dsn)


def _is_raw_conn_healthy(raw_conn) -> bool:
    if raw_conn is None or getattr(raw_conn, "closed", 1) != 0:
        return False
    conn_id = id(raw_conn)
    with _POOL_LOCK:
        last_used = _CONN_LAST_USED.get(conn_id, 0.0)
    needs_ping = (time.monotonic() - last_used) > _PING_IDLE_SECONDS
    try:
        if raw_conn.info.transaction_status != pg_ext.TRANSACTION_STATUS_IDLE:
            raw_conn.rollback()
        if needs_ping:
            with raw_conn.cursor() as cur:
                cur.execute("SELECT 1")
                cur.fetchone()
            raw_conn.rollback()
        return True
    except Exception:
        return False


class _PooledConnection:
    """psycopg2 bağlantısını saran hafif proxy; close() bağlantıyı havuza geri bırakır."""

    def __init__(self, raw_conn, pool):
        self._conn = raw_conn
        self._pool = pool
        self._returned = False

    def close(self):
        if self._returned:
            return
        self._returned = True
        raw_conn = self._conn
        self._conn = None
        if raw_conn is None:
            return
        conn_id = id(raw_conn)
        if self._pool is None:
            try:
                if raw_conn.closed == 0:
                    if raw_conn.info.transaction_status != pg_ext.TRANSACTION_STATUS_IDLE:
                        raw_conn.rollback()
                    raw_conn.close()
            except Exception:
                pass
            return

        broken = False
        try:
            if raw_conn.closed != 0:
                broken = True
            elif raw_conn.info.transaction_status != pg_ext.TRANSACTION_STATUS_IDLE:
                raw_conn.rollback()
        except Exception:
            broken = True

        try:
            if broken:
                with _POOL_LOCK:
                    _CONN_LAST_USED.pop(conn_id, None)
                self._pool.putconn(raw_conn, close=True)
            else:
                with _POOL_LOCK:
                    _CONN_LAST_USED[conn_id] = time.monotonic()
                self._pool.putconn(raw_conn)
        except Exception:
            with _POOL_LOCK:
                _CONN_LAST_USED.pop(conn_id, None)
            try:
                raw_conn.close()
            except Exception:
                pass

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        if self._conn is not None and not self._returned:
            try:
                if exc_type is not None:
                    self._conn.rollback()
            except Exception:
                pass
        self.close()
        return False

    def __del__(self):
        try:
            self.close()
        except Exception:
            pass

    def __getattr__(self, name):
        if self._conn is None:
            raise psycopg2.InterfaceError("Bağlantı havuza iade edildi veya kapatıldı.")
        return getattr(self._conn, name)


def get_db_connection():
    pool = _get_db_pool()
    for _ in range(3):
        try:
            raw_conn = pool.getconn()
        except PoolError:
            # Havuz geçici olarak doluysa doğrudan tek kullanımlık bağlantı aç
            return _PooledConnection(psycopg2.connect(st.secrets["SUPABASE_URI"]), pool=None)
        except Exception:
            _get_db_pool.clear()
            pool = _get_db_pool()
            raw_conn = pool.getconn()

        if _is_raw_conn_healthy(raw_conn):
            with _POOL_LOCK:
                _CONN_LAST_USED[id(raw_conn)] = time.monotonic()
            return _PooledConnection(raw_conn, pool=pool)

        # Kopmuş veya bozuk bağlantıyı havuzdan at ve yenisini dene
        with _POOL_LOCK:
            _CONN_LAST_USED.pop(id(raw_conn), None)
        try:
            pool.putconn(raw_conn, close=True)
        except Exception:
            try:
                raw_conn.close()
            except Exception:
                pass

    # Son çare: doğrudan temiz bir bağlantı aç
    return _PooledConnection(psycopg2.connect(st.secrets["SUPABASE_URI"]), pool=None)


@st.cache_resource
def check_and_update_schema():
    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute("ALTER TABLE sinav_tos ADD COLUMN IF NOT EXISTS b_grubu_karsiligi TEXT DEFAULT '';")
        cur.execute("ALTER TABLE sinav_ayarlari ADD COLUMN IF NOT EXISTS kitapcik_turu TEXT DEFAULT 'Çoklu Kitapçık (A ve B)';")
        cur.execute("ALTER TABLE kullanicilar ADD COLUMN IF NOT EXISTS kapsam_uzmani BOOLEAN DEFAULT FALSE;")
        cur.execute("ALTER TABLE hoca_atamalari ADD COLUMN IF NOT EXISTS sinif_danismani BOOLEAN DEFAULT FALSE;")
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
        cur.execute("""
            CREATE TABLE IF NOT EXISTS aktif_oturumlar (
                kullanici_adi TEXT PRIMARY KEY,
                isim TEXT NOT NULL,
                rol TEXT NOT NULL,
                son_gorulme TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            );
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS genel_sohbet (
                id SERIAL PRIMARY KEY,
                kullanici_adi TEXT NOT NULL,
                isim TEXT NOT NULL,
                rol TEXT NOT NULL,
                mesaj TEXT NOT NULL,
                olusturma_zamani TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            );
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS sistem_duyurulari (
                id INTEGER PRIMARY KEY CHECK (id = 1),
                aktif BOOLEAN DEFAULT FALSE,
                mesaj TEXT DEFAULT '',
                guncelleyen TEXT DEFAULT '',
                guncelleme_zamani TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            );
        """)
        conn.commit()
        cur.close()
    except Exception:
        if conn is not None:
            try:
                conn.rollback()
            except Exception:
                pass
    finally:
        if conn is not None:
            conn.close()
    return True


@st.cache_data(ttl=30)
def _get_arsivli_moduller_cached():
    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute("SELECT modul FROM modul_ayarlari WHERE arsivli = TRUE")
        arsivliler = frozenset(r[0] for r in cur.fetchall())
        cur.close()
        return arsivliler
    except Exception:
        return frozenset()
    finally:
        if conn is not None:
            conn.close()


def get_arsivli_moduller(conn=None):
    return set(_get_arsivli_moduller_cached())


def set_modul_arsiv(modul: str, arsivli: bool, sinavlari_kilitle: bool = False):
    conn = get_db_connection()
    try:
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
    finally:
        conn.close()
    st.cache_data.clear()


@st.cache_data(ttl=30)
def is_kapsam_uzmani(kullanici_adi: str) -> bool:
    if not kullanici_adi:
        return False
    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute("SELECT COALESCE(kapsam_uzmani, FALSE) FROM kullanicilar WHERE kullanici_adi=%s", (kullanici_adi,))
        res = cur.fetchone()
        cur.close()
        return bool(res[0]) if res else False
    except Exception:
        return False
    finally:
        if conn is not None:
            conn.close()


def get_db_backup_excel():
    conn = get_db_connection()
    buffer = io.BytesIO()
    try:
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
                    try:
                        conn.rollback()
                    except Exception:
                        pass
    finally:
        conn.close()
    buffer.seek(0)
    return buffer


# ==========================================
# CANLI AKTİFLİK, GENEL SOHBET VE DUYURU BANDI
# ==========================================

def aktif_oturum_guncelle(kullanici_adi: str, isim: str, rol: str) -> bool:
    """Kullanıcının son görülme zamanını veritabanında günceller."""
    if not kullanici_adi:
        return False
    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO aktif_oturumlar (kullanici_adi, isim, rol, son_gorulme)
            VALUES (%s, %s, %s, CURRENT_TIMESTAMP)
            ON CONFLICT (kullanici_adi) DO UPDATE
            SET isim = EXCLUDED.isim,
                rol = EXCLUDED.rol,
                son_gorulme = CURRENT_TIMESTAMP;
            """,
            (kullanici_adi, isim or kullanici_adi, rol or ""),
        )
        conn.commit()
        cur.close()
        return True
    except Exception:
        if conn is not None:
            try:
                conn.rollback()
            except Exception:
                pass
        return False
    finally:
        if conn is not None:
            conn.close()


def aktif_oturum_sil(kullanici_adi: str) -> bool:
    """Güvenli çıkışta kullanıcının aktiflik kaydını hemen siler."""
    if not kullanici_adi:
        return False
    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute("DELETE FROM aktif_oturumlar WHERE kullanici_adi = %s;", (kullanici_adi,))
        conn.commit()
        cur.close()
        return True
    except Exception:
        if conn is not None:
            try:
                conn.rollback()
            except Exception:
                pass
        return False
    finally:
        if conn is not None:
            conn.close()


def get_aktif_kullanicilar(dakika: int = 5):
    """Son N dakika (varsayılan 5 dk) içinde görülen çevrimiçi kullanıcıları döndürür."""
    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute(
            """
            SELECT kullanici_adi, isim, rol, son_gorulme
            FROM aktif_oturumlar
            WHERE son_gorulme >= CURRENT_TIMESTAMP - (%s * INTERVAL '1 minute')
            ORDER BY CASE rol WHEN 'Admin' THEN 1 WHEN 'Testing' THEN 2 ELSE 3 END,
                     isim ASC;
            """,
            (int(dakika),),
        )
        satirlar = cur.fetchall()
        cur.close()
        return [
            {
                "kullanici_adi": r[0],
                "isim": r[1],
                "rol": r[2],
                "son_gorulme": r[3],
            }
            for r in satirlar
        ]
    except Exception:
        return []
    finally:
        if conn is not None:
            conn.close()


def get_son_sohbet_mesajlari(limit: int = 40):
    """Genel sohbetteki en güncel N (varsayılan 40) mesajı kronolojik sırada döndürür."""
    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute(
            """
            SELECT id, kullanici_adi, isim, rol, mesaj, olusturma_zamani
            FROM (
                SELECT id, kullanici_adi, isim, rol, mesaj, olusturma_zamani
                FROM genel_sohbet
                ORDER BY id DESC
                LIMIT %s
            ) son_mesajlar
            ORDER BY id ASC;
            """,
            (int(limit),),
        )
        satirlar = cur.fetchall()
        cur.close()
        return [
            {
                "id": r[0],
                "kullanici_adi": r[1],
                "isim": r[2],
                "rol": r[3],
                "mesaj": r[4],
                "olusturma_zamani": r[5],
            }
            for r in satirlar
        ]
    except Exception:
        return []
    finally:
        if conn is not None:
            conn.close()


def sohbet_mesaji_ekle(kullanici_adi: str, isim: str, rol: str, mesaj: str) -> bool:
    """Genel sohbete yeni mesaj kaydeder."""
    temiz_mesaj = (mesaj or "").strip()
    if not kullanici_adi or not temiz_mesaj:
        return False
    temiz_mesaj = temiz_mesaj[:500]
    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO genel_sohbet (kullanici_adi, isim, rol, mesaj, olusturma_zamani)
            VALUES (%s, %s, %s, %s, CURRENT_TIMESTAMP);
            """,
            (kullanici_adi, isim or kullanici_adi, rol or "", temiz_mesaj),
        )
        conn.commit()
        cur.close()
        return True
    except Exception:
        if conn is not None:
            try:
                conn.rollback()
            except Exception:
                pass
        return False
    finally:
        if conn is not None:
            conn.close()


def sohbeti_temizle() -> bool:
    """Admin için genel sohbet geçmişini tek tıkla temizler."""
    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute("DELETE FROM genel_sohbet;")
        conn.commit()
        cur.close()
        return True
    except Exception:
        if conn is not None:
            try:
                conn.rollback()
            except Exception:
                pass
        return False
    finally:
        if conn is not None:
            conn.close()


def get_sistem_duyurusu():
    """Aktif bakım / yeniden başlatma duyuru bandı bilgisini döndürür."""
    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute(
            """
            SELECT aktif, mesaj, guncelleyen, guncelleme_zamani
            FROM sistem_duyurulari
            WHERE id = 1;
            """
        )
        row = cur.fetchone()
        cur.close()
        if not row:
            return {"aktif": False, "mesaj": "", "guncelleyen": "", "guncelleme_zamani": None}
        return {
            "aktif": bool(row[0]),
            "mesaj": row[1] or "",
            "guncelleyen": row[2] or "",
            "guncelleme_zamani": row[3],
        }
    except Exception:
        return {"aktif": False, "mesaj": "", "guncelleyen": "", "guncelleme_zamani": None}
    finally:
        if conn is not None:
            conn.close()


def set_sistem_duyurusu(aktif: bool, mesaj: str, guncelleyen: str) -> bool:
    """Bakım / yeniden başlatma duyuru bandını açar, günceller veya kapatır."""
    temiz_mesaj = (mesaj or "").strip()[:400]
    conn = None
    try:
        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO sistem_duyurulari (id, aktif, mesaj, guncelleyen, guncelleme_zamani)
            VALUES (1, %s, %s, %s, CURRENT_TIMESTAMP)
            ON CONFLICT (id) DO UPDATE
            SET aktif = EXCLUDED.aktif,
                mesaj = EXCLUDED.mesaj,
                guncelleyen = EXCLUDED.guncelleyen,
                guncelleme_zamani = CURRENT_TIMESTAMP;
            """,
            (bool(aktif), temiz_mesaj, guncelleyen or "Admin"),
        )
        conn.commit()
        cur.close()
        return True
    except Exception:
        if conn is not None:
            try:
                conn.rollback()
            except Exception:
                pass
        return False
    finally:
        if conn is not None:
            conn.close()

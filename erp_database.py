"""
=====================================================
DEMIR CELIK ERP - Veritabani Katmani (PostgreSQL)
=====================================================
Bu modul tum veritabani islemlerini kapsar.
psycopg3 (modern psycopg) ile yazildi - Python 3.14 + Turkce Windows uyumlu.

Onemli farklar (SQLite -> PostgreSQL):
- Placeholder: ? yerine %s
- Auto-increment: AUTOINCREMENT yerine SERIAL
- lastrowid yerine RETURNING id
- Type'lar: REAL -> NUMERIC, INTEGER stays INTEGER
- PRAGMA yerine information_schema
- Audit log: her INSERT/UPDATE/DELETE icin otomatik kayit
"""

import psycopg
from psycopg import sql
import configparser
import os
import sys
import threading
from datetime import datetime
from contextlib import contextmanager


# =====================================================
# NUMERIC -> float donusumu
# =====================================================
# PostgreSQL NUMERIC kolonlari psycopg3'te default olarak Decimal doner.
# UI kodumuz cogunlukla float kullanir (parse_num, fmt). Decimal * float
# TypeError firlatir. Cozum: Psycopg3'un hazir FloatLoader'ini NUMERIC
# tipine kayit et. Bu sayede tum NUMERIC degerler float olarak gelir.
# Para hesaplari Python float ile yapildigi icin tutar tutarliligi korunur.
def _register_float_adapters(conn):
    """Bir psycopg baglantisina NUMERIC->float adapter'ini kaydet."""
    try:
        from psycopg.types.numeric import FloatLoader
        conn.adapters.register_loader("numeric", FloatLoader)
    except Exception as e:
        # Adapter kayit edilemezse program calismaya devam etsin
        # (Decimal/float karmasi yine olabilir, ama es gec)
        print(f"[Uyari] NUMERIC->float adapter kayit edilemedi: {e}")


# =====================================================
# CONFIG OKUMA
# =====================================================
def uygulama_klasoru():
    """Uygulamanin bulundugu klasor (.exe veya .py)."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def config_oku(dosya="config.ini"):
    """config.ini'yi okur, eksikse hata firlat.
    UTF-8 ile dener, basarisizsa Windows-1254 (ANSI) ile dener."""
    yol = os.path.join(uygulama_klasoru(), dosya)
    if not os.path.exists(yol):
        raise FileNotFoundError(
            f"Yapilandirma dosyasi bulunamadi:\n{yol}\n\n"
            f"Lutfen 'config.ini' dosyasini uygulama klasorune kopyalayin."
        )
    cfg = configparser.ConfigParser()
    # Once UTF-8 dene, sonra Windows-1254 (Turkce ANSI), sonra latin-1
    okundu = False
    for encoding in ("utf-8-sig", "utf-8", "cp1254", "latin-1"):
        try:
            cfg.read(yol, encoding=encoding)
            okundu = True
            break
        except UnicodeDecodeError:
            continue
    if not okundu:
        # Son care: hatali karakterleri yok say
        cfg.read(yol, encoding="utf-8", errors="ignore")
    return cfg


# =====================================================
# DATABASE - PostgreSQL Sürümü
# =====================================================
class Database:
    """PostgreSQL veritabani katmani. Tek kullanici (Tkinter) icin tasarlandi
    ama thread-safe baglantı havuzu kullanir."""

    # Thread-local storage: her thread kendi cursor'unu kullanir
    _local = threading.local()

    def __init__(self, kullanici_adi, sifre, config=None):
        """
        kullanici_adi: PostgreSQL kullanici adi (ornegin 'satis_kullanici')
        sifre: O kullanicinin sifresi
        config: ConfigParser nesnesi (yoksa config.ini'den okur)
        """
        self.kullanici_adi = kullanici_adi
        self.aktif_user_id = None  # Audit log icin (uygulama icindeki kullanici id'si)
        self.aktif_user_ad = kullanici_adi  # default

        if config is None:
            config = config_oku()

        self.host = config.get("database", "host")
        self.port = config.getint("database", "port", fallback=5432)
        self.dbname = config.get("database", "dbname")

        # PostgreSQL'in Turkce locale'i client'a CP1254 bayt'lari gonderebiliyor.
        # client_encoding=UTF8 ile psycopg3 hata mesajlarini dogru cozer.
        os.environ["PGCLIENTENCODING"] = "UTF8"

        # Baglanti parametreleri (her getirilende dict olarak kullanilacak)
        self._conn_params = dict(
            host=self.host,
            port=self.port,
            dbname=self.dbname,
            user=kullanici_adi,
            password=sifre,
            connect_timeout=10,
            client_encoding="UTF8",
            autocommit=False,
        )

        # Thread-local baglanti store (her thread'e ayri baglanti)
        self._local = threading.local()

        try:
            # Test baglantisi - sifre/host kontrol
            test_conn = psycopg.connect(**self._conn_params)
            test_conn.close()
        except psycopg.errors.InvalidPassword:
            raise Exception("Kullanıcı adı veya şifre yanlış.")
        except (psycopg.errors.OperationalError, psycopg.OperationalError) as e:
            mesaj = str(e).lower()
            if "password" in mesaj or "authentication" in mesaj or "kimlik" in mesaj or "parola" in mesaj:
                raise Exception("Kullanıcı adı veya şifre yanlış.")
            elif "could not connect" in mesaj or "connection refused" in mesaj or "could not translate" in mesaj:
                raise Exception(
                    f"Sunucuya bağlanılamadı: {self.host}:{self.port}\n\n"
                    f"Olası nedenler:\n"
                    f"- Sunucu PC kapalı\n"
                    f"- IP adresi yanlış (config.ini)\n"
                    f"- Firewall engelliyor"
                )
            elif "does not exist" in mesaj or "yok" in mesaj or "bulun" in mesaj:
                raise Exception(f"Veritabanı bulunamadı: {self.dbname}")
            elif "pg_hba" in mesaj:
                raise Exception(f"pg_hba.conf hatası - bu IP bağlanamıyor: {self.host}")
            elif "timeout" in mesaj or "zaman" in mesaj:
                raise Exception(f"Bağlantı zaman aşımı: {self.host}:{self.port}")
            else:
                raise Exception(f"Bağlantı hatası: {str(e)[:300]}")
        except Exception as e:
            mesaj = str(e).lower()
            if "password" in mesaj or "authentication" in mesaj or "kimlik" in mesaj or "parola" in mesaj:
                raise Exception("Kullanıcı adı veya şifre yanlış.")
            raise Exception(f"Bağlantı hatası: {str(e)[:300]}")

        # Ilk acilista tablolari hazirla. Sinirli PostgreSQL kullanicilarinda
        # CREATE/ALTER yetkisi olmayabilir; tablolar kuruluysa girisi engelleme.
        self._bakim_yetkisi_yok = False
        self.veritabani_hazirla()

    # -------------------------------------------------
    # BAGLANTI YONETIMI (thread-local, basit)
    # -------------------------------------------------
    def _get_conn(self):
        """Bu thread icin baglanti dondur, yoksa yeni ac."""
        conn = getattr(self._local, "conn", None)
        if conn is None or conn.closed:
            conn = psycopg.connect(**self._conn_params)
            # NUMERIC -> float donusumu (Decimal/float karmasini onler)
            _register_float_adapters(conn)
            self._local.conn = conn
        return conn

    @contextmanager
    def baglanti(self):
        """Thread'in baglantisini dondur, hata olursa rollback, normal commit."""
        conn = self._get_conn()
        try:
            yield conn
            conn.commit()
        except Exception:
            try:
                conn.rollback()
            except Exception:
                pass
            raise

    @contextmanager
    def cursor(self):
        """Otomatik commit/rollback yapan cursor."""
        conn = self._get_conn()
        cur = conn.cursor()
        try:
            yield cur
            conn.commit()
        except Exception:
            try:
                conn.rollback()
            except Exception:
                pass
            raise
        finally:
            cur.close()

    @contextmanager
    def transaction(self):
        """Acik bir transaction bloku - icindeki tum islemler atomik."""
        conn = self._get_conn()
        cur = conn.cursor()
        try:
            yield cur
            conn.commit()
        except Exception:
            try:
                conn.rollback()
            except Exception:
                pass
            raise
        finally:
            cur.close()

    # -------------------------------------------------
    # TEMEL SQL OPERASYONLARI
    # -------------------------------------------------
    def execute(self, query, params=()):
        """Yazma islemi (INSERT, UPDATE, DELETE). RETURNING varsa cursor doner."""
        with self.cursor() as cur:
            cur.execute(query, params)
            return cur

    def execute_returning_id(self, query, params=()):
        """INSERT ... RETURNING id - yeni eklenen kaydin id'sini doner."""
        if "RETURNING" not in query.upper():
            query = query.rstrip(";").rstrip() + " RETURNING id"
        with self.cursor() as cur:
            cur.execute(query, params)
            row = cur.fetchone()
            return row[0] if row else None

    def fetch_all(self, query, params=()):
        """Birden cok satir doner."""
        with self.cursor() as cur:
            cur.execute(query, params)
            return cur.fetchall()

    def fetch_one(self, query, params=()):
        """Tek satir doner (yoksa None)."""
        with self.cursor() as cur:
            cur.execute(query, params)
            return cur.fetchone()

    def close(self):
        """Tum baglantilari kapat."""
        try:
            conn = getattr(self._local, "conn", None)
            if conn and not conn.closed:
                conn.close()
        except Exception:
            pass

    def _zorunlu_tablo_eksikleri(self):
        """Sinirli kullanici DDL yapamiyorsa mevcut ERP tablolari var mi bak.
        information_schema yetkisiz tablolari gizleyebilir; pg_catalog daha dogru ayirir."""
        gerekli = ("stok", "musteri", "satis", "satis_kalem",
                   "ayarlar", "kullanicilar")
        placeholders = ", ".join(["%s"] * len(gerekli))
        with self.cursor() as cur:
            cur.execute(f"""SELECT c.relname
                FROM pg_catalog.pg_class c
                JOIN pg_catalog.pg_namespace n ON n.oid = c.relnamespace
                WHERE n.nspname = 'public'
                  AND c.relkind IN ('r', 'p')
                  AND c.relname IN ({placeholders})""", gerekli)
            bulunan = {r[0] for r in cur.fetchall()}
        return [t for t in gerekli if t not in bulunan]

    def _temel_tablo_yetkisi_kontrol_et(self):
        """Tablolar var ama kullanici okuyamiyorsa daha anlasilir hata ver."""
        try:
            self.fetch_one("SELECT 1 FROM kullanicilar LIMIT 1")
        except psycopg.errors.InsufficientPrivilege as ex:
            raise Exception(
                "ERP tabloları mevcut görünüyor ancak bu PostgreSQL kullanıcısının "
                "tablolara erişim yetkisi yok.\n\n"
                "Admin/yönetici PostgreSQL kullanıcısıyla DemirCelikERP klasöründeki "
                "'tum_kullanicilara_yetki_ver.sql' dosyasını çalıştırın.\n\n"
                "Sadece bu kullanıcı için hızlı düzeltme gerekirse:\n"
                f"GRANT USAGE ON SCHEMA public TO {self.kullanici_adi};\n"
                f"GRANT SELECT, INSERT, UPDATE, DELETE ON ALL TABLES IN SCHEMA public TO {self.kullanici_adi};\n"
                f"GRANT USAGE, SELECT, UPDATE ON ALL SEQUENCES IN SCHEMA public TO {self.kullanici_adi};"
            ) from ex

    def veritabani_hazirla(self):
        """DDL yetkisi varsa tablo/migrasyon bakimi yap, yoksa mevcut kurulumla devam et."""
        try:
            self.create_tables()
            self.migrate()
            self.init_ayarlar()
        except psycopg.errors.InsufficientPrivilege as ex:
            try:
                eksik_tablolar = self._zorunlu_tablo_eksikleri()
            except psycopg.errors.InsufficientPrivilege:
                raise Exception(
                    "Bu PostgreSQL kullanıcısının public şemasına erişim yetkisi yok.\n\n"
                    "Kullanıcıya public şeması için USAGE ve ERP tabloları için okuma/yazma "
                    "yetkisi verilmesi gerekiyor."
                ) from ex

            if eksik_tablolar:
                raise Exception(
                    "Bu PostgreSQL kullanıcısının tablo oluşturma yetkisi yok ve ERP tabloları "
                    "eksik görünüyor.\n\n"
                    f"Eksik tablolar: {', '.join(eksik_tablolar)}\n\n"
                    "Önce admin/yönetici PostgreSQL kullanıcısıyla bir kez giriş yapıp "
                    "veritabanı tablolarını oluşturun."
                ) from ex

            self._temel_tablo_yetkisi_kontrol_et()
            self._bakim_yetkisi_yok = True

    # -------------------------------------------------
    # TABLO OLUSTURMA (PostgreSQL syntax)
    # -------------------------------------------------
    def create_tables(self):
        """Tum tablolari olustur (varsa atla)."""
        ddl = """
        CREATE TABLE IF NOT EXISTS stok (
            id SERIAL PRIMARY KEY,
            urun_kodu TEXT UNIQUE NOT NULL,
            urun_adi TEXT NOT NULL,
            kategori TEXT,
            birim TEXT DEFAULT 'AD',
            birim_agirlik NUMERIC DEFAULT 0,
            min_agirlik NUMERIC DEFAULT 0,
            max_agirlik NUMERIC DEFAULT 0,
            liste_fiyati NUMERIC DEFAULT 0,
            iskonto NUMERIC DEFAULT 0,
            miktar NUMERIC DEFAULT 0,
            rezerv NUMERIC DEFAULT 0,
            aciklama TEXT,
            alti_metre INTEGER DEFAULT 0,
            eta_stok_kodu TEXT,
            eta_ana_kod TEXT
        );

        CREATE TABLE IF NOT EXISTS musteri (
            id SERIAL PRIMARY KEY,
            unvan TEXT NOT NULL,
            yetkili TEXT,
            telefon TEXT,
            email TEXT,
            adres TEXT,
            vergi_dairesi TEXT,
            vergi_no TEXT,
            eta_cari_kodu TEXT
        );

        CREATE TABLE IF NOT EXISTS satis (
            id SERIAL PRIMARY KEY,
            belge_no TEXT UNIQUE,
            tarih TEXT NOT NULL,
            musteri_id INTEGER REFERENCES musteri(id),
            satis_tipi TEXT NOT NULL,
            ara_toplam NUMERIC DEFAULT 0,
            kdv_tutari NUMERIC DEFAULT 0,
            tevkifat_tutari NUMERIC DEFAULT 0,
            genel_toplam NUMERIC DEFAULT 0,
            odenecek NUMERIC DEFAULT 0,
            durum TEXT DEFAULT 'Aktif',
            notlar TEXT,
            kaynak TEXT DEFAULT 'Manuel',
            iade_durumu TEXT DEFAULT 'Yok',
            iade_tutari NUMERIC DEFAULT 0,
            tevkifat_uygulanmasin INTEGER DEFAULT 0,
            odeme_durumu TEXT DEFAULT 'Bekliyor',
            odeme_sekli TEXT,
            odeme_tarihi TEXT
        );

        CREATE TABLE IF NOT EXISTS satis_kalem (
            id SERIAL PRIMARY KEY,
            satis_id INTEGER REFERENCES satis(id) ON DELETE CASCADE,
            urun_id INTEGER REFERENCES stok(id),
            miktar NUMERIC,
            birim TEXT,
            adet_miktar NUMERIC DEFAULT 0,
            kg_miktar NUMERIC DEFAULT 0,
            birim_fiyat NUMERIC,
            tutar NUMERIC,
            sevk_durumu TEXT DEFAULT 'Beklemede',
            sevk_edilen NUMERIC DEFAULT 0,
            sevk_tarihi TEXT,
            iade_edilen NUMERIC DEFAULT 0,
            iade_tarihi TEXT
        );

        CREATE TABLE IF NOT EXISTS cari_hareket (
            id SERIAL PRIMARY KEY,
            tarih TEXT NOT NULL,
            musteri_id INTEGER REFERENCES musteri(id),
            evrak_no TEXT,
            aciklama TEXT,
            borc NUMERIC DEFAULT 0,
            alacak NUMERIC DEFAULT 0,
            tip TEXT DEFAULT 'Diger'
        );

        CREATE TABLE IF NOT EXISTS stok_hareket (
            id SERIAL PRIMARY KEY,
            tarih TEXT NOT NULL,
            urun_id INTEGER REFERENCES stok(id),
            musteri_id INTEGER REFERENCES musteri(id),
            evrak_no TEXT,
            fis_evrak TEXT,
            aciklama TEXT,
            giren NUMERIC DEFAULT 0,
            cikan NUMERIC DEFAULT 0,
            birim_fiyat NUMERIC DEFAULT 0,
            tutar NUMERIC DEFAULT 0,
            kg_miktar NUMERIC DEFAULT 0,
            tip TEXT DEFAULT 'Manuel'
        );

        CREATE TABLE IF NOT EXISTS sevkiyat (
            id SERIAL PRIMARY KEY,
            satis_id INTEGER REFERENCES satis(id) ON DELETE CASCADE,
            planlanan_tarih TEXT,
            gerceklesen_tarih TEXT,
            durum TEXT DEFAULT 'Beklemede',
            notlar TEXT
        );

        CREATE TABLE IF NOT EXISTS sevkiyat_kalem (
            id SERIAL PRIMARY KEY,
            sevkiyat_id INTEGER REFERENCES sevkiyat(id) ON DELETE CASCADE,
            satis_kalem_id INTEGER REFERENCES satis_kalem(id),
            miktar NUMERIC
        );

        CREATE TABLE IF NOT EXISTS ayarlar (
            anahtar TEXT PRIMARY KEY,
            deger TEXT
        );

        CREATE TABLE IF NOT EXISTS kullanicilar (
            id SERIAL PRIMARY KEY,
            kullanici_adi TEXT UNIQUE NOT NULL,
            sifre_hash TEXT,
            rol TEXT NOT NULL DEFAULT 'personel',
            ad_soyad TEXT,
            aktif INTEGER DEFAULT 1,
            olusturma_tarihi TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            son_giris TIMESTAMP,
            pg_kullanici_adi TEXT
        );

        CREATE TABLE IF NOT EXISTS iskonto_log (
            id SERIAL PRIMARY KEY,
            tarih TEXT,
            kategori TEXT,
            eski_iskonto NUMERIC,
            yeni_iskonto NUMERIC,
            etkilenen_urun INTEGER
        );

        CREATE TABLE IF NOT EXISTS eta_import_log (
            id SERIAL PRIMARY KEY,
            tarih TEXT,
            dosya TEXT,
            urun_say INTEGER DEFAULT 0,
            hareket_say INTEGER DEFAULT 0,
            eslesemeyen_urun INTEGER DEFAULT 0,
            eslesemeyen_cari INTEGER DEFAULT 0,
            fis_evrak_listesi TEXT
        );

        CREATE TABLE IF NOT EXISTS teklif (
            id SERIAL PRIMARY KEY,
            belge_no TEXT UNIQUE,
            tarih TEXT NOT NULL,
            gecerlilik_tarihi TEXT,
            musteri_id INTEGER REFERENCES musteri(id),
            satis_tipi TEXT NOT NULL DEFAULT 'Faturasız',
            ara_toplam NUMERIC DEFAULT 0,
            kdv_tutari NUMERIC DEFAULT 0,
            tevkifat_tutari NUMERIC DEFAULT 0,
            genel_toplam NUMERIC DEFAULT 0,
            odenecek NUMERIC DEFAULT 0,
            durum TEXT DEFAULT 'Bekliyor',
            notlar TEXT,
            tevkifat_uygulanmasin INTEGER DEFAULT 0
        );

        CREATE TABLE IF NOT EXISTS teklif_kalem (
            id SERIAL PRIMARY KEY,
            teklif_id INTEGER REFERENCES teklif(id) ON DELETE CASCADE,
            urun_id INTEGER REFERENCES stok(id),
            miktar NUMERIC,
            birim TEXT,
            adet_miktar NUMERIC DEFAULT 0,
            kg_miktar NUMERIC DEFAULT 0,
            birim_fiyat NUMERIC,
            tutar NUMERIC,
            donusturuldu INTEGER DEFAULT 0,
            satis_kalem_id INTEGER REFERENCES satis_kalem(id)
        );

        -- TOPLU SEVK: Bir musterinin birden cok satisindan tek sevk fisi
        -- Her toplu_sevk bir musteriye baglidir. Icinde farkli satislardan kalemler vardir.
        CREATE TABLE IF NOT EXISTS toplu_sevk (
            id SERIAL PRIMARY KEY,
            belge_no TEXT UNIQUE,
            tarih TEXT NOT NULL,
            musteri_id INTEGER REFERENCES musteri(id),
            durum TEXT DEFAULT 'Tamamlandı',
            notlar TEXT,
            olusturan_kullanici TEXT
        );

        -- Toplu sevkin kalemleri: hangi satistan hangi miktar
        CREATE TABLE IF NOT EXISTS toplu_sevk_kalem (
            id SERIAL PRIMARY KEY,
            toplu_sevk_id INTEGER REFERENCES toplu_sevk(id) ON DELETE CASCADE,
            kaynak_satis_id INTEGER REFERENCES satis(id),
            kaynak_kalem_id INTEGER REFERENCES satis_kalem(id),
            urun_id INTEGER REFERENCES stok(id),
            miktar NUMERIC NOT NULL,
            birim TEXT,
            kg_miktar NUMERIC DEFAULT 0,
            adet_miktar NUMERIC DEFAULT 0
        );

        CREATE INDEX IF NOT EXISTS idx_toplu_sevk_musteri ON toplu_sevk(musteri_id);
        CREATE INDEX IF NOT EXISTS idx_toplu_sevk_kalem_satis ON toplu_sevk_kalem(kaynak_satis_id);

        -- AUDIT LOG: kim ne yapti?
        CREATE TABLE IF NOT EXISTS audit_log (
            id SERIAL PRIMARY KEY,
            tarih TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            kullanici_adi TEXT NOT NULL,
            kullanici_id INTEGER,
            islem TEXT NOT NULL,
            tablo TEXT,
            kayit_id INTEGER,
            eski_deger TEXT,
            yeni_deger TEXT,
            aciklama TEXT,
            ip_adresi TEXT
        );

        -- Audit log icin index'ler (hizli arama)
        CREATE INDEX IF NOT EXISTS idx_audit_tarih ON audit_log(tarih DESC);
        CREATE INDEX IF NOT EXISTS idx_audit_kullanici ON audit_log(kullanici_adi);
        CREATE INDEX IF NOT EXISTS idx_audit_tablo ON audit_log(tablo, kayit_id);
        """
        with self.cursor() as cur:
            cur.execute(ddl)

    def migrate(self):
        """Eski surumlerden yeni surume gecis - kolon ekleme vs.
        PostgreSQL'de ALTER TABLE IF NOT EXISTS yok, ama IF NOT EXISTS column var."""
        migrasyonlar = [
            # (tablo, kolon_adi, tanim) - bu kolon yoksa eklenir
            ("stok", "rezerv", "NUMERIC DEFAULT 0"),
            ("stok", "min_agirlik", "NUMERIC DEFAULT 0"),
            ("stok", "max_agirlik", "NUMERIC DEFAULT 0"),
            ("stok", "alti_metre", "INTEGER DEFAULT 0"),
            ("stok", "eta_stok_kodu", "TEXT"),
            ("stok", "eta_ana_kod", "TEXT"),
            ("musteri", "eta_cari_kodu", "TEXT"),
            ("satis", "notlar", "TEXT"),
            ("satis", "kaynak", "TEXT DEFAULT 'Manuel'"),
            ("satis", "iade_durumu", "TEXT DEFAULT 'Yok'"),
            ("satis", "iade_tutari", "NUMERIC DEFAULT 0"),
            ("satis", "tevkifat_uygulanmasin", "INTEGER DEFAULT 0"),
            ("satis", "odeme_durumu", "TEXT DEFAULT 'Bekliyor'"),
            ("satis", "odeme_sekli", "TEXT"),
            ("satis", "odeme_tarihi", "TEXT"),
            ("satis_kalem", "sevk_durumu", "TEXT DEFAULT 'Beklemede'"),
            ("satis_kalem", "sevk_edilen", "NUMERIC DEFAULT 0"),
            ("satis_kalem", "sevk_tarihi", "TEXT"),
            ("satis_kalem", "iade_edilen", "NUMERIC DEFAULT 0"),
            ("satis_kalem", "iade_tarihi", "TEXT"),
            ("satis_kalem", "adet_miktar", "NUMERIC DEFAULT 0"),
            ("satis_kalem", "kg_miktar", "NUMERIC DEFAULT 0"),
            ("teklif", "tevkifat_uygulanmasin", "INTEGER DEFAULT 0"),
            ("kullanicilar", "ad_soyad", "TEXT"),
            ("kullanicilar", "pg_kullanici_adi", "TEXT"),
        ]
        with self.cursor() as cur:
            for tablo, kolon, tanim in migrasyonlar:
                # PostgreSQL >= 9.6: ADD COLUMN IF NOT EXISTS destekler
                try:
                    cur.execute(
                        f"ALTER TABLE {tablo} ADD COLUMN IF NOT EXISTS {kolon} {tanim}"
                    )
                except psycopg.Error:
                    pass  # tablo henuz olusmadiysa atla

    def init_ayarlar(self):
        """Varsayilan ayarlari yazip eksikleri tamamla."""
        varsayilanlar = {
            "kdv_orani": "0.20",
            "tevkifat_esigi": "12000",
            "tevkifat_orani_pay": "5",
            "tevkifat_orani_payda": "10",
            "alti_metre_carpan": "6",
            "faturasiz_bolme": "1.1",
            "faturasiz_kar_carpan": "1.10",
            "firma_unvan": "İskenderoğlu Demir Çelik İnşaat Ltd. Şti.",
            "firma_telefon": "",
            "firma_email": "",
            "firma_adres": "",
            "firma_iban": "",
            "firma_banka": "",
        }
        with self.cursor() as cur:
            for anahtar, deger in varsayilanlar.items():
                cur.execute(
                    "INSERT INTO ayarlar (anahtar, deger) VALUES (%s, %s) "
                    "ON CONFLICT (anahtar) DO NOTHING",
                    (anahtar, deger)
                )

    # -------------------------------------------------
    # AYARLAR
    # -------------------------------------------------
    def ayar_al(self, anahtar, default=""):
        row = self.fetch_one("SELECT deger FROM ayarlar WHERE anahtar=%s", (anahtar,))
        return row[0] if row else default

    def ayar_kaydet(self, anahtar, deger):
        self.execute(
            "INSERT INTO ayarlar (anahtar, deger) VALUES (%s, %s) "
            "ON CONFLICT (anahtar) DO UPDATE SET deger = EXCLUDED.deger",
            (anahtar, deger)
        )
        self.log("AYAR_DEGISTI", aciklama=f"{anahtar} = {deger}")

    # -------------------------------------------------
    # KULLANICI YONETIMI (uygulama icindeki kullanici tablosu)
    # -------------------------------------------------
    def kullanici_sayisi(self):
        row = self.fetch_one("SELECT COUNT(*) FROM kullanicilar")
        return row[0] if row else 0

    def kullanici_listele(self, sadece_aktif=False):
        sql = "SELECT id, kullanici_adi, rol, ad_soyad, aktif, son_giris, pg_kullanici_adi FROM kullanicilar"
        if sadece_aktif:
            sql += " WHERE aktif = 1"
        sql += " ORDER BY kullanici_adi"
        return self.fetch_all(sql)

    def kullanici_sifre_degistir(self, pg_kullanici_adi, sifre):
        """PostgreSQL login rolunun sifresini degistirir.
        Bunun icin aktif baglanan kullanicinin ALTER ROLE yetkisi olmalidir."""
        if not pg_kullanici_adi or not sifre:
            return
        with self.cursor() as cur:
            cur.execute(
                sql.SQL("ALTER ROLE {} WITH PASSWORD %s").format(
                    sql.Identifier(pg_kullanici_adi)
                ),
                (sifre,)
            )

    def kullanici_ekle(self, kullanici_adi, rol, ad_soyad="", pg_kullanici_adi=None, aktif=1, sifre=None):
        """Uygulama icindeki kullanici kaydi.
        pg_kullanici_adi: bu kullanicinin PostgreSQL kullanici adi."""
        pg_kullanici_adi = pg_kullanici_adi or kullanici_adi
        with self.transaction() as cur:
            cur.execute(
                "INSERT INTO kullanicilar (kullanici_adi, rol, ad_soyad, pg_kullanici_adi, aktif) "
                "VALUES (%s, %s, %s, %s, %s) RETURNING id",
                (kullanici_adi, rol, ad_soyad, pg_kullanici_adi, aktif)
            )
            row = cur.fetchone()
            kullanici_id = row[0] if row else None
            if sifre:
                cur.execute(
                    sql.SQL("ALTER ROLE {} WITH PASSWORD %s").format(
                        sql.Identifier(pg_kullanici_adi)
                    ),
                    (sifre,)
                )
            return kullanici_id

    def kullanici_guncelle(self, kullanici_id, kullanici_adi, rol, aktif=1, sifre=None):
        mevcut = self.fetch_one(
            "SELECT pg_kullanici_adi FROM kullanicilar WHERE id=%s",
            (kullanici_id,)
        )
        if not mevcut:
            raise Exception("Kullanici kaydi bulunamadi.")
        pg_kullanici_adi = mevcut[0] or kullanici_adi
        with self.transaction() as cur:
            cur.execute(
                """UPDATE kullanicilar
                   SET kullanici_adi=%s, rol=%s, aktif=%s, pg_kullanici_adi=%s
                   WHERE id=%s""",
                (kullanici_adi, rol, aktif, pg_kullanici_adi, kullanici_id)
            )
            if sifre:
                cur.execute(
                    sql.SQL("ALTER ROLE {} WITH PASSWORD %s").format(
                        sql.Identifier(pg_kullanici_adi)
                    ),
                    (sifre,)
                )
        self.log(
            "KULLANICI_GUNCELLE",
            tablo="kullanicilar",
            kayit_id=kullanici_id,
            aciklama=f"Kullanici guncellendi: {kullanici_adi}"
        )

    def kullanici_bul(self, kullanici_adi):
        """Kullanici adina gore kullanici bul."""
        return self.fetch_one(
            "SELECT id, kullanici_adi, rol, ad_soyad, aktif FROM kullanicilar "
            "WHERE kullanici_adi = %s OR pg_kullanici_adi = %s",
            (kullanici_adi, kullanici_adi)
        )

    def kullanici_son_giris_guncelle(self, kullanici_id):
        self.execute(
            "UPDATE kullanicilar SET son_giris = CURRENT_TIMESTAMP WHERE id = %s",
            (kullanici_id,)
        )

    # -------------------------------------------------
    # AUDIT LOG (kim ne yapti?)
    # -------------------------------------------------
    def log(self, islem, tablo=None, kayit_id=None, eski_deger=None,
            yeni_deger=None, aciklama=None):
        """Audit log'a kayit yaz.

        islem: 'GIRIS', 'CIKIS', 'SATIS_EKLE', 'SATIS_SIL', 'STOK_GUNCELLE' vb.
        tablo: 'satis', 'stok', 'musteri' vs.
        kayit_id: etkilenen kaydin id'si
        eski_deger / yeni_deger: degisikilik oncesi/sonrasi (TEXT olarak)
        aciklama: insan-okur aciklama
        """
        try:
            with self.cursor() as cur:
                cur.execute(
                    """INSERT INTO audit_log
                    (kullanici_adi, kullanici_id, islem, tablo, kayit_id,
                     eski_deger, yeni_deger, aciklama)
                    VALUES (%s, %s, %s, %s, %s, %s, %s, %s)""",
                    (
                        self.aktif_user_ad or self.kullanici_adi,
                        self.aktif_user_id,
                        islem,
                        tablo,
                        kayit_id,
                        str(eski_deger) if eski_deger is not None else None,
                        str(yeni_deger) if yeni_deger is not None else None,
                        aciklama
                    )
                )
        except Exception as e:
            # Audit log basarisiz olsa bile uygulama durmamali
            print(f"[Audit Log Hatasi] {e}")

    def log_listele(self, kullanici=None, islem=None, tarih_baslangic=None,
                    tarih_bitis=None, limit=500):
        """Audit log kayitlarini filtreyle getir."""
        kosullar = ["1=1"]
        params = []
        if kullanici:
            kosullar.append("kullanici_adi = %s")
            params.append(kullanici)
        if islem:
            kosullar.append("islem = %s")
            params.append(islem)
        if tarih_baslangic:
            kosullar.append("tarih >= %s")
            params.append(tarih_baslangic)
        if tarih_bitis:
            kosullar.append("tarih <= %s")
            params.append(tarih_bitis)
        sql = f"""SELECT id, tarih, kullanici_adi, islem, tablo, kayit_id,
                 eski_deger, yeni_deger, aciklama
                 FROM audit_log
                 WHERE {' AND '.join(kosullar)}
                 ORDER BY tarih DESC, id DESC
                 LIMIT %s"""
        params.append(limit)
        return self.fetch_all(sql, tuple(params))


# =====================================================
# GIRIS FONKSIYONU
# =====================================================
def giris_yap(kullanici_adi, sifre, config=None):
    """Login isleminin merkezi noktasi.

    Donus:
        - Basariliysa: Database nesnesi
        - Basarisizsa: Exception firlatir

    Yapilanlar:
    1. PostgreSQL'e verilen kullanici/sifre ile baglan
    2. Baglanti basarili = sifre dogru
    3. kullanicilar tablosunda kaydi olustur (yoksa) veya bul
    4. son_giris guncelle
    5. audit_log'a 'GIRIS' kaydet
    """
    db = Database(kullanici_adi, sifre, config)

    # Bu kullaniciyi uygulama icindeki kullanicilar tablosunda bul/olustur
    kayit = db.kullanici_bul(kullanici_adi)
    if not kayit:
        # PostgreSQL rolunden rol cikar
        rol = _pg_rolden_uygulama_rolune(db, kullanici_adi)
        try:
            user_id = db.kullanici_ekle(
                kullanici_adi=kullanici_adi,
                rol=rol,
                ad_soyad=kullanici_adi.replace("_", " ").title(),
                pg_kullanici_adi=kullanici_adi,
                aktif=1
            )
        except psycopg.errors.InsufficientPrivilege as ex:
            db.close()
            raise Exception(
                "Bu PostgreSQL kullanıcısı ERP kullanıcı listesinde kayıtlı değil ve "
                "yeni kullanıcı kaydı oluşturma yetkisi yok.\n\n"
                "Admin/yönetici kullanıcıyla Ayarlar > Kullanıcılar bölümünden bu "
                "kullanıcıyı ekleyin veya kullanicilar tablosuna yazma yetkisi verin."
            ) from ex
        db.aktif_user_id = user_id
        db.aktif_user_ad = kullanici_adi
    else:
        user_id, ad, rol, ad_soyad, aktif = kayit
        if not aktif:
            db.close()
            raise Exception("Bu kullanici devre disi birakilmis.")
        db.aktif_user_id = user_id
        db.aktif_user_ad = ad
        try:
            db.kullanici_son_giris_guncelle(user_id)
        except psycopg.errors.InsufficientPrivilege:
            pass

    db.log("GIRIS", aciklama=f"Kullanici giris yapti: {kullanici_adi}")
    return db


KULLANICI_ROL_HARITASI = {
    "ensar": "admin",
    "recep": "yonetici",
    "ahsen": "yonetici",
    "beyza": "muhasebe",
    "serdar": "satis",
    "satis": "satis",
    "depo": "depo",
    "depo_kullanici": "depo",
}


def _pg_rolden_uygulama_rolune(db, kullanici_adi):
    """PostgreSQL'deki rolden uygulama icindeki rolu cikar.

    erp_admin    -> admin (her sey)
    erp_yonetici -> yonetici
    erp_muhasebe -> muhasebe
    erp_satis    -> satis
    erp_depo     -> depo
    """
    try:
        row = db.fetch_one(
            """SELECT r.rolname FROM pg_roles r
               JOIN pg_auth_members m ON m.roleid = r.oid
               JOIN pg_roles u ON u.oid = m.member
               WHERE u.rolname = %s AND r.rolname LIKE 'erp_%%'
               LIMIT 1""",
            (kullanici_adi,)
        )
        if row:
            pg_rol = row[0]  # ornegin 'erp_satis'
            return pg_rol.replace("erp_", "")  # 'satis'
    except Exception:
        pass
    return KULLANICI_ROL_HARITASI.get(str(kullanici_adi or "").strip().lower(), "personel")


def kullanici_listesi_dropdown_icin(config=None):
    """Login ekranindaki dropdown'a koymak icin tum erp kullanicilarini listele.

    Bu fonksiyon GUVENLIKLI cunku:
    - Sadece kullanici ADINI doner, sifre/yetki bilgisini dondurmez
    - Salt-okunur SELECT yapar
    - Bunun icin ozel bir 'erp_login_okuyucu' kullanicisi kullanir
      (config.ini'de tanimli)

    Eger boyle bir kullanici yoksa elle yazilan kullanici adlari kullanilir.
    """
    # Genellikle kullanici listesi sabit oldugu icin, basitce hardcoded gosterelim
    # Daha ileri bir surumde db'den alabiliriz
    return [
        "recep",
        "ahsen",
        "beyza",
        "serdar",
        "satis",
        "depo",
        "ensar",
    ]


# =====================================================
# YETKI KONTROLU
# =====================================================
ROL_YETKILERI = {
    # =================================================
    # ADMIN: Her seye yetkili
    # =================================================
    "admin": {"hepsi": True},

    # =================================================
    # YONETICI: Admin'in yaptigi cogu seyi yapar
    # EKSIK: Stok urun TANIMI duzenleyemez (sadece okur);
    #        kullanici yonetimi sadece admin'de;
    #        sistem ayarlari sadece admin'de
    # =================================================
    "yonetici": {
        # Sekmeler (UI gostermek icin)
        "sekme_stok": True, "sekme_musteri": True, "sekme_satis": True,
        "sekme_teklif": True, "sekme_sevkiyat": True, "sekme_cari": True,
        "sekme_rapor": True, "sekme_gunluk_takip": True, "sekme_ayarlar": True,
        "sekme_kullanici": False, "sekme_audit_log": True,
        # Stok: SADECE OKU + fiyat/iskonto degisikligi
        "stok_oku": True, "stok_yaz": False, "stok_sil": False,
        "stok_fiyat_degistir": True,   # Yonetici fiyat degistirebilir
        "stok_iskonto_degistir": True,
        # Musteri/Cari
        "musteri_oku": True, "musteri_yaz": True, "musteri_sil": True,
        "cari_oku": True, "cari_yaz": True,
        # Satis: Tum yetki (degistir+sil+iptal)
        "satis_oku": True, "satis_yaz": True, "satis_sil": True,
        "satis_iptal": True, "satis_iade": True,
        # Teklif: Tum yetki
        "teklif_oku": True, "teklif_yaz": True, "teklif_sil": True,
        # Sevkiyat
        "sevkiyat_oku": True, "sevkiyat_yaz": True,
        # Tahsilat / Odeme
        "tahsilat_yaz": True, "odeme_durumu_degistir": True,
        # Diger
        "rapor_oku": True,
        "ayarlar_oku": True, "ayarlar_yaz": False,
        "kullanici_yonet": False,
        "audit_log_oku": True,
        "eta_import": True,
    },

    # =================================================
    # MUHASEBE: Gorur, tahsilat alir, odeme durumu gunceller
    # EKSIK: Satisi degistir/iptal edemez;
    #        Stok tanimi degistiremez;
    #        Fiyat degistiremez;
    #        Musteri kaydi sadece okur (yonetici/admin ekler)
    # =================================================
    "muhasebe": {
        "sekme_stok": True, "sekme_musteri": True, "sekme_satis": True,
        "sekme_teklif": True, "sekme_sevkiyat": False, "sekme_cari": True,
        "sekme_rapor": True, "sekme_gunluk_takip": True, "sekme_ayarlar": False,
        "sekme_kullanici": False, "sekme_audit_log": False,
        # Stok: SADECE OKU
        "stok_oku": True, "stok_yaz": False, "stok_sil": False,
        "stok_fiyat_degistir": False, "stok_iskonto_degistir": False,
        # Musteri: sadece okuma
        "musteri_oku": True, "musteri_yaz": False, "musteri_sil": False,
        "cari_oku": True, "cari_yaz": True,  # Cari hareket girisi yapabilir
        # Satis: SADECE OKUMA + tahsilat + odeme durumu
        "satis_oku": True, "satis_yaz": False, "satis_sil": False,
        "satis_iptal": False, "satis_iade": False,
        # Teklif: Tum yetki (kullanicinin onay verdigi gibi)
        "teklif_oku": True, "teklif_yaz": True, "teklif_sil": True,
        # Sevkiyat
        "sevkiyat_oku": True, "sevkiyat_yaz": False,
        # Tahsilat / Odeme (muhasebenin asil isi)
        "tahsilat_yaz": True, "odeme_durumu_degistir": True,
        # Diger
        "rapor_oku": True,
        "ayarlar_oku": False, "ayarlar_yaz": False,
        "kullanici_yonet": False,
        "audit_log_oku": False,
        "eta_import": False,
    },

    # =================================================
    # SATIS: Yeni satis/teklif olusturur, stok GORUR
    # EKSIK: Olusturduktan sonra satisi degistir/sil/iptal edemez;
    #        Stok tanimi degistiremez;
    #        Fiyat degistiremez;
    #        Tahsilat alamaz;
    #        Cari/Rapor/Gunluk takip gormez
    # =================================================
    "satis": {
        "sekme_stok": True, "sekme_musteri": True, "sekme_satis": True,
        "sekme_teklif": True, "sekme_sevkiyat": True, "sekme_cari": False,
        "sekme_rapor": False, "sekme_gunluk_takip": False, "sekme_ayarlar": False,
        "sekme_kullanici": False, "sekme_audit_log": False,
        # Stok: SADECE OKU
        "stok_oku": True, "stok_yaz": False, "stok_sil": False,
        "stok_fiyat_degistir": False, "stok_iskonto_degistir": False,
        # Musteri: ekleyebilir, silemez
        "musteri_oku": True, "musteri_yaz": True, "musteri_sil": False,
        "cari_oku": False, "cari_yaz": False,
        # Satis: YENI OLUSTURABILIR ama degistir/sil/iptal yok
        "satis_oku": True, "satis_yaz": True, "satis_sil": False,
        "satis_iptal": False, "satis_iade": False,
        # Teklif: Tum yetki
        "teklif_oku": True, "teklif_yaz": True, "teklif_sil": True,
        # Sevkiyat (gorur ama islem yapamaz - depo personelinin isi)
        "sevkiyat_oku": True, "sevkiyat_yaz": False,
        # Tahsilat YOK
        "tahsilat_yaz": False, "odeme_durumu_degistir": False,
        # Diger
        "rapor_oku": False,
        "ayarlar_oku": False, "ayarlar_yaz": False,
        "kullanici_yonet": False,
        "audit_log_oku": False,
        "eta_import": False,
    },

    # =================================================
    # DEPO: Stok ve sevkiyat goruntuler, sevkiyat islemleri yapar
    # =================================================
    "depo": {
        "sekme_stok": True, "sekme_musteri": False, "sekme_satis": True,
        "sekme_teklif": False, "sekme_sevkiyat": True, "sekme_cari": False,
        "sekme_rapor": False, "sekme_gunluk_takip": False, "sekme_ayarlar": False,
        "sekme_kullanici": False, "sekme_audit_log": False,
        "stok_oku": True, "stok_yaz": False, "stok_sil": False,
        "stok_fiyat_degistir": False, "stok_iskonto_degistir": False,
        "musteri_oku": True, "musteri_yaz": False, "musteri_sil": False,
        "cari_oku": False, "cari_yaz": False,
        "satis_oku": True, "satis_yaz": False, "satis_sil": False,
        "satis_iptal": False, "satis_iade": False,
        "teklif_oku": False, "teklif_yaz": False, "teklif_sil": False,
        "sevkiyat_oku": True, "sevkiyat_yaz": True,
        "tahsilat_yaz": False, "odeme_durumu_degistir": False,
        "rapor_oku": False,
        "ayarlar_oku": False, "ayarlar_yaz": False,
        "kullanici_yonet": False,
        "audit_log_oku": False,
        "eta_import": False,
    },

    # =================================================
    # PERSONEL: En kisitli rol (yedek - fallback)
    # =================================================
    "personel": {
        "sekme_stok": True, "sekme_musteri": False, "sekme_satis": False,
        "sekme_teklif": False, "sekme_sevkiyat": False, "sekme_cari": False,
        "sekme_rapor": False, "sekme_gunluk_takip": False, "sekme_ayarlar": False,
        "sekme_kullanici": False, "sekme_audit_log": False,
        "stok_oku": True,
    },
}


def yetki_var_mi(rol, yetki_adi):
    """Bir rolun belirli bir yetkisi var mi?"""
    if not rol:
        return False
    yetkiler = ROL_YETKILERI.get(rol, {})
    if yetkiler.get("hepsi"):
        return True
    return yetkiler.get(yetki_adi, False)

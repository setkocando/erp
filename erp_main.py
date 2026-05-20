"""
İskenderoğlu Demir Çelik - ERP v4.0
Yenilikler: Min/Max birim ağırlık, 6m boy etiketi, Stok kart ekstresi,
            ETA içe aktarımı (prin0870.xls)

Gerekli paketler: pip install reportlab openpyxl
EXE: python -m PyInstaller --onefile --windowed --name "DemirCelikERP" demir_celik_erp.py
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog
from datetime import datetime, date
import hashlib
import hmac
import os
import math
import secrets
import sys
import unicodedata
import ctypes
from ctypes import wintypes
from difflib import get_close_matches, SequenceMatcher
from contextlib import contextmanager

# Windows'ta 4K/high-DPI ekranlarda doğru ölçekleme için
def _ayarla_dpi_awareness():
    """Windows'ta DPI farkındalığı ayarla. Linux/Mac'te no-op."""
    if sys.platform != "win32":
        return
    try:
        from ctypes import windll
        # PER_MONITOR_AWARE_V2 (Windows 10 1703+)
        try:
            windll.shcore.SetProcessDpiAwareness(2)
        except Exception:
            try:
                # PROCESS_SYSTEM_DPI_AWARE (Windows 8.1+)
                windll.shcore.SetProcessDpiAwareness(1)
            except Exception:
                # SetProcessDPIAware (Windows Vista+)
                try:
                    windll.user32.SetProcessDPIAware()
                except Exception:
                    pass
    except Exception:
        pass

_ayarla_dpi_awareness()

# =====================================================
# YENI: PostgreSQL veritabani katmani
# =====================================================
from erp_database import (
    Database as _PgDatabase,
    giris_yap as _erp_giris_yap,
    kullanici_listesi_dropdown_icin,
    yetki_var_mi,
    ROL_YETKILERI,
)
from erp_login import LoginPenceresi as _PgLoginPenceresi

try:
    from reportlab.lib.pagesizes import A4, A5
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    PDF_AVAILABLE = True
except ImportError:
    PDF_AVAILABLE = False

SEVK_PDF_A5_MM = (148.0, 210.0)
if PDF_AVAILABLE:
    SEVK_PDF_A5 = (SEVK_PDF_A5_MM[0] / 10 * cm, SEVK_PDF_A5_MM[1] / 10 * cm)
else:
    SEVK_PDF_A5 = None

try:
    import openpyxl
    EXCEL_AVAILABLE = True
except ImportError:
    EXCEL_AVAILABLE = False


def uygulama_klasoru():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


PDF_KLASOR_ADLARI = {
    "satis": "Satis_PDF",
    "teklif": "Teklif_PDF",
    "sevk": "Sevk_PDF",
}


def guvenli_pdf_dosya_adi(dosya_adi, musteri=None):
    """Belge dosya adını güvenli hale getirir.

    Eğer `musteri` parametresi verilirse, dosya adına "BELGE_NO - MÜŞTERİ.pdf"
    şeklinde eklenir. Müşteri adındaki Türkçe karakterler korunur, sadece dosya
    sisteminde yasak karakterler ('/', '\\', '<', '>', ':', '"', '|', '?', '*')
    tire ile değiştirilir.
    """
    dosya_adi = str(dosya_adi or "belge.pdf").strip()
    # Önce uzantıyı ayır - müşteri eklemek için
    if dosya_adi.lower().endswith(".pdf"):
        govde = dosya_adi[:-4]
    else:
        govde = dosya_adi

    if musteri:
        # Müşteri unvanını ekle - 60 karakteri geç me, fazla uzun olmasın
        musteri_temiz = str(musteri).strip()
        if musteri_temiz:
            if len(musteri_temiz) > 60:
                musteri_temiz = musteri_temiz[:60].rstrip()
            govde = f"{govde} - {musteri_temiz}"

    dosya_adi = govde + ".pdf"
    yasak = '<>:"/\\|?*'
    temiz = "".join("-" if ch in yasak else ch for ch in dosya_adi)
    return temiz.strip(" .") or "belge.pdf"


def pdf_kayit_yolu(pdf_turu, dosya_adi, musteri=None):
    """PDF dosyasının kaydedileceği tam yolu döndürür.

    `musteri` verilirse dosya adına eklenir. Klasör de pdf_turu'na göre seçilir
    (Satis_PDF, Teklif_PDF, Sevk_PDF).
    """
    klasor_adi = PDF_KLASOR_ADLARI.get(pdf_turu, "PDF")
    klasor = os.path.join(uygulama_klasoru(), klasor_adi)
    os.makedirs(klasor, exist_ok=True)
    return os.path.join(klasor, guvenli_pdf_dosya_adi(dosya_adi, musteri=musteri))


def pdf_ilk_sayfa_boyutu_mm(path):
    """PDF'in ilk sayfa MediaBox boyutunu mm olarak dondurur."""
    try:
        import re
        with open(path, "rb") as f:
            text = f.read().decode("latin-1", errors="ignore")
        m = re.search(
            r"/MediaBox\s*\[\s*([0-9.\-]+)\s+([0-9.\-]+)\s+([0-9.\-]+)\s+([0-9.\-]+)\s*\]",
            text)
        if not m:
            return None
        x1, y1, x2, y2 = [float(v) for v in m.groups()]
        w_mm = abs(x2 - x1) * 25.4 / 72
        h_mm = abs(y2 - y1) * 25.4 / 72
        return (w_mm, h_mm)
    except Exception:
        return None


def pdf_a5_mi(path, tolerans_mm=2.0):
    boyut = pdf_ilk_sayfa_boyutu_mm(path)
    if not boyut:
        return None, None
    hedef = sorted(SEVK_PDF_A5_MM)
    olculen = sorted(boyut)
    uygun = all(abs(olculen[i] - hedef[i]) <= tolerans_mm for i in range(2))
    return uygun, boyut


# DB_NAME artik kullanilmiyor - PostgreSQL config.ini'den okunuyor
# Geriye uyumluluk icin:
DB_NAME = "postgresql://demir_celik_erp"

KATEGORILER = [
    "Siyah Profil", "Boyalı Profil", "Siyah Sac", "Galvaniz Sac",
    "DKP Sac", "Baklava Sac", "Silme", "Lama", "NPI", "NPU",
    "Köşebent", "Transmisyon Mili", "Çesan", "Kare", "T Demir",
    "Kesme Taşları", "Elektrod", "Hırdavat", "Ferforje", "Plaka",
    "Galvanizli Boru", "ETA'dan Gelen"
]
VARSAYILAN_KATEGORILER = KATEGORILER.copy()
ETA_OTOMATIK_KATEGORI = "ETA'dan Gelen"
ETA_MANUEL_KATEGORI_HARITASI = {
    "BOYA": "Boya",
    "ISLENMISDEMIR": "Plaka",
    "MOTIF": "Motif",
    "TINER": "Boya",
}
ETA_CINSI_ONCELIKLI_KODLAR = set(ETA_MANUEL_KATEGORI_HARITASI)

BIRIMLER = ["AD"]
SATIS_TIPLERI = ["Faturalı", "Faturasız"]
ODEME_TIPLERI = ["Nakit", "Havale/EFT", "Çek", "Kredi Kartı", "Diğer"]
FATURALI_TEKLIF_PDF_NOTLARI = [
    "Ödeme Koşulları: İşbu teklif kapsamındaki tüm ödemelerin, mal yüklemesinden önce peşin olarak tamamlanması esastır. Ödemesi tamamlanmamış siparişlerin yüklemesi gerçekleştirilmeyecektir.",
    "Fiyat ve Miktar Esası: Teklifte yer alan miktar ve tutar bilgileri tahmini olup, fatura düzenlenmesi aşamasında İskenderoğlu Demir Çelik İnşaat Ltd. Şti. bünyesinde bulunan kantar ölçümü esas alınacaktır. Birim fiyatlar değişmemekle birlikte, nihai tutar fiili tartım sonucuna göre belirlenir.",
    "Nakliye: Belirtilen birim fiyatlara nakliye/sevkiyat ücreti dahil değildir. Sevkiyat talep edilmesi halinde, mesafe ve tonaja göre ayrıca fiyatlandırılır.",
    "Yükleme Şartları: Kapalı kasa veya tente sistemli araçlara, malzeme güvenliği ve yükleme prosedürleri gereği yükleme yapılmamaktadır. Yükleme yapılacak aracın açık kasa, römork veya treyler olması zorunludur.",
    "Yükleme Saatleri: 12:30 - 13:00 saatleri arasında öğle molası nedeniyle ve 18:10'dan sonra mesai bitimi nedeniyle yükleme işlemi gerçekleştirilmez. Yükleme randevuları bu saat aralıkları dikkate alınarak planlanmalıdır.",
    "Geçerlilik: İşbu teklifte yer alan fiyat ve stok bilgileri opsiyonsuz olup, döviz kuru ve hammadde piyasasındaki dalgalanmalara bağlı olarak önceden haber verilmeksizin değiştirilebilir. Sipariş onayı, geçerli güncel fiyat üzerinden alınacaktır.",
    "Sorumluluk: Yüklemenin tamamlanmasının ardından, malzemenin taşınması, depolanması ve kullanımı esnasında oluşabilecek her türlü hasar, kayıp veya zarardan firmamız sorumlu tutulamaz. Yükleme sonrası malzeme kontrolü müşterinin sorumluluğundadır.",
    "Sipariş Onayı: İşbu teklifin kabulü, müşteri tarafından yazılı veya elektronik olarak iletilmesi ile gerçekleşir. Sipariş onayını takiben üretim/temin süreci başlatılır ve ödeme talimatı oluşturulur.",
    "Mücbir Sebep: Doğal afet, salgın hastalık, grev, lokavt, hammadde temininde yaşanabilecek aksaklıklar gibi mücbir sebep hallerinde firmamız teslimat süresinde değişiklik yapma hakkını saklı tutar.",
]

FATURASIZ_TEKLIF_PDF_NOTLARI = [
    "Ödeme Koşulları: İşbu teklif kapsamındaki tüm ödemelerin, mal yüklemesinden önce nakit veya banka havalesi yoluyla peşin olarak tamamlanması esastır. Ödemesi tamamlanmamış siparişlerin yüklemesi gerçekleştirilmeyecektir.",
    "Fiyat ve Miktar Esası: Teklifte yer alan miktar ve tutar bilgileri tahmini olup, yükleme aşamasında İskenderoğlu Demir Çelik İnşaat Ltd. Şti. bünyesinde bulunan kantar ölçümü esas alınacaktır.",
    "Nakliye: Belirtilen birim fiyatlara nakliye/sevkiyat ücreti dahil değildir.",
    "Yükleme Şartları: Kapalı kasa veya tente sistemli araçlara yükleme yapılmamaktadır. Yükleme yapılacak aracın açık kasa, römork veya treyler olması zorunludur.",
    "Yükleme Saatleri: 12:30 - 13:00 saatleri arasında ve 18:10'dan sonra yükleme işlemi gerçekleştirilmez.",
    "Geçerlilik: İşbu teklifte yer alan fiyat ve stok bilgileri opsiyonsuz olup, önceden haber verilmeksizin değiştirilebilir.",
    "Sorumluluk: Yüklemenin tamamlanmasının ardından oluşabilecek her türlü hasar, kayıp veya zarardan firmamız sorumlu tutulamaz.",
]
ROLLER = {
    "admin": "Yönetici",
    "yonetici": "Yönetici",
    "satis": "Satış",
    "depo": "Depo",
    "muhasebe": "Muhasebe",
    "personel": "Personel",
}
# NOT: ROL_YETKILERI artik erp_database.py'den import ediliyor (en uste bakin).
# Burada tekrar tanimlanmaz - merkezi tek kaynak.
SIFRE_ITERASYON = 200_000

def kategori_temizle(s):
    if s is None:
        return ""
    return " ".join(str(s).strip().split())


def kategori_anahtar(s):
    s = kategori_temizle(s)
    s = s.replace("İ", "I").replace("ı", "i").casefold()
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = "".join(ch if ch.isalnum() else " " for ch in s)
    return " ".join(s.split())


PDF_DUZENLEYEN_HARITASI = {
    "ensar": ("Ensar Yüzücü", "EY"),
    "recep": ("Recep Tayyip Erdoğan", "RTE"),
    "serdar": ("Serdar Çatal", "SC"),
}


def pdf_duzenleyen_bilgisi(kullanici=None):
    if isinstance(kullanici, dict):
        kullanici_adi = kullanici.get("kullanici_adi") or ""
        ad_soyad = kullanici.get("ad_soyad") or kullanici_adi
    else:
        kullanici_adi = str(kullanici or "")
        ad_soyad = kullanici_adi

    anahtar = kategori_anahtar(kullanici_adi).replace(" ", "")
    if anahtar in PDF_DUZENLEYEN_HARITASI:
        ad, kod = PDF_DUZENLEYEN_HARITASI[anahtar]
    else:
        ad = kategori_temizle(ad_soyad or kullanici_adi) or "-"
        parcalar = kategori_anahtar(ad).split()
        if len(parcalar) >= 2:
            kod = "".join(p[0] for p in parcalar[:3]).upper()
        elif parcalar:
            kod = parcalar[0][:3].upper()
        else:
            kod = "-"
    return ad, kod, f"{ad} ({kod})" if kod and kod != "-" else ad


BELGE_NO_TABLOLARI = {
    "satis": "satis",
    "teklif": "teklif",
    "toplu_sevk": "toplu_sevk",
}


def islem_belge_no_uret(db, belge_turu, kullanici=None, tablo=None):
    _ad, kod, _satir = pdf_duzenleyen_bilgisi(kullanici)
    kod = kategori_anahtar(kod).replace(" ", "").upper() or "GEN"
    belge_turu = kategori_anahtar(belge_turu).replace(" ", "").upper() or "ISL"
    tarih = datetime.now().strftime("%Y%m%d")
    onek = f"{belge_turu}-{kod}-{tarih}"

    tablo_adi = BELGE_NO_TABLOLARI.get(tablo or "")
    if not db or not tablo_adi:
        return f"{onek}-{datetime.now().strftime('%H%M%S')}"

    son_sira = 0
    try:
        rows = db.fetch_all(
            f"SELECT belge_no FROM {tablo_adi} WHERE belge_no ILIKE %s",
            (f"{onek}-%",)
        )
        for row in rows:
            mevcut = str(row[0] if row else "")
            parca = mevcut.rsplit("-", 1)[-1]
            if parca.isdigit():
                son_sira = max(son_sira, int(parca))
    except Exception:
        return f"{onek}-{datetime.now().strftime('%H%M%S')}"
    return f"{onek}-{son_sira + 1:03d}"


def kullanici_admin_yonetici_mi(app):
    try:
        user = getattr(app, "current_user", None) or {}
        rol = kategori_anahtar(user.get("rol", ""))
        rol_adi = kategori_anahtar(ROLLER.get(user.get("rol", ""), ""))
        kullanici_adi = kategori_anahtar(user.get("kullanici_adi", ""))
        return (
            rol in ("admin", "yonetici")
            or rol_adi == "yonetici"
            or kullanici_adi in ("admin", "yonetici")
        )
    except Exception:
        return False


def kategori_bul(kategori, kaynak=None):
    hedef = kategori_anahtar(kategori)
    if not hedef:
        return None
    kaynak = KATEGORILER if kaynak is None else kaynak
    for mevcut in kaynak:
        if kategori_anahtar(mevcut) == hedef:
            return mevcut
    anahtarlar = {kategori_anahtar(k): k for k in kaynak}
    yakin = get_close_matches(hedef, list(anahtarlar.keys()), n=1, cutoff=0.84)
    if yakin:
        return anahtarlar[yakin[0]]
    return None


def kategorileri_kaydet(db):
    temiz_liste = []
    for kategori in KATEGORILER:
        kategori = kategori_temizle(kategori)
        if kategori and not kategori_bul(kategori, temiz_liste):
            temiz_liste.append(kategori)
    KATEGORILER[:] = temiz_liste or VARSAYILAN_KATEGORILER.copy()
    db.ayar_kaydet("kategori_listesi", "\n".join(KATEGORILER))

    ekstra = []
    for kategori in KATEGORILER:
        if kategori_bul(kategori, VARSAYILAN_KATEGORILER):
            continue
        if not kategori_bul(kategori, ekstra):
            ekstra.append(kategori)
    db.ayar_kaydet("ek_kategoriler", "\n".join(ekstra))


def kategori_ekle(kategori, db=None):
    kategori = kategori_temizle(kategori)
    if not kategori:
        return None
    mevcut = kategori_bul(kategori)
    if mevcut:
        return mevcut
    KATEGORILER.append(kategori)
    if db is not None:
        kategorileri_kaydet(db)
    return kategori


def kategorileri_yukle(db):
    kayitli_liste = db.ayar_al("kategori_listesi", "") or ""
    if kayitli_liste.strip():
        yeni_liste = []
        for satir in kayitli_liste.splitlines():
            kategori = kategori_temizle(satir)
            if kategori and not kategori_bul(kategori, yeni_liste):
                yeni_liste.append(kategori)
        if yeni_liste:
            KATEGORILER[:] = yeni_liste
            return

    for satir in (db.ayar_al("ek_kategoriler", "") or "").splitlines():
        kategori_ekle(satir)


def kategori_eslestir(kategori, varsayilan=None, ekle=False, db=None):
    kategori = kategori_temizle(kategori)
    if not kategori:
        return varsayilan or KATEGORILER[0]
    bulundu = kategori_bul(kategori)
    if bulundu:
        return bulundu
    if ekle:
        return kategori_ekle(kategori, db) or (varsayilan or KATEGORILER[0])
    return varsayilan or KATEGORILER[0]


def kategori_db_degerleri(db, kategori):
    hedef = kategori_anahtar(kategori)
    degerler = []
    gorulen = set()
    kaynaklar = list(KATEGORILER)
    try:
        kaynaklar += [r[0] for r in db.fetch_all(
            "SELECT DISTINCT kategori FROM stok WHERE kategori IS NOT NULL AND kategori != ''")]
    except Exception:
        pass
    for deger in kaynaklar:
        if kategori_anahtar(deger) == hedef and deger not in gorulen:
            degerler.append(deger)
            gorulen.add(deger)
    return degerler or [kategori_eslestir(kategori)]


def kategori_in_sorgu(db, kategori):
    degerler = kategori_db_degerleri(db, kategori)
    return ",".join("%s" for _ in degerler), degerler


MUSTERI_COMBO_LIMIT = 80
MUSTERI_COMBO_YOK = "(eşleşen müşteri yok)"
MUSTERI_COMBO_NAV_KEYS = {
    "Up", "Down", "Left", "Right", "Return", "Tab", "Escape",
    "Prior", "Next", "Home", "End",
}


def musteri_combo_metni(musteri):
    return f"{musteri[0]} - {musteri[1] or ''}"


def musteri_combo_arama_metni(musteri):
    parcalar = [str(musteri[0]), str(musteri[1] or "")]
    if len(musteri) > 2:
        parcalar.append(str(musteri[2] or ""))
    if len(musteri) > 3:
        parcalar.append(str(musteri[3] or ""))
    return kategori_anahtar(" ".join(parcalar))


def musteri_combo_eslesenler(musteriler, arama):
    arama = (arama or "").strip()
    if not arama or arama == MUSTERI_COMBO_YOK:
        return list(musteriler[:MUSTERI_COMBO_LIMIT])
    hedefler = kategori_anahtar(arama).split()
    if not hedefler:
        return list(musteriler[:MUSTERI_COMBO_LIMIT])
    sonuc = []
    for musteri in musteriler:
        kaynak = musteri_combo_arama_metni(musteri)
        if all(h in kaynak for h in hedefler):
            sonuc.append(musteri)
            if len(sonuc) >= MUSTERI_COMBO_LIMIT:
                break
    return sonuc


def musteri_combo_yenile(owner, arama=None):
    arama = owner.cb_musteri.get() if arama is None else arama
    owner.musteriler = musteri_combo_eslesenler(
        getattr(owner, "musteriler_tum", []), arama)
    degerler = [musteri_combo_metni(m) for m in owner.musteriler]
    owner.cb_musteri["values"] = degerler if degerler else [MUSTERI_COMBO_YOK]


def combobox_popup_kapat(combobox):
    try:
        combobox.tk.call("ttk::combobox::Unpost", combobox)
    except Exception:
        pass


def autocomplete_liste_bagla(widget, kaynak_fn, metin_fn=str, secim_fn=None,
                             enter_callback=None, min_karakter=1,
                             max_sonuc=80, min_genislik=420,
                             satir_sayisi=10, kaynak_filtreli=False):
    state = {
        "win": None, "listbox": None, "items": [], "texts": [],
        "son_yazi": None
    }

    def _kapat():
        if state["win"] is not None:
            try:
                state["win"].destroy()
            except Exception:
                pass
        state["win"] = None
        state["listbox"] = None
        state["items"] = []
        state["texts"] = []

    def _metin_yaz(metin):
        try:
            widget.set(metin)
        except Exception:
            try:
                widget.delete(0, tk.END)
                widget.insert(0, metin)
            except Exception:
                pass
        try:
            widget.icursor(tk.END)
        except Exception:
            pass

    def _kaynak_al(yazi):
        try:
            items = list(kaynak_fn(yazi) or [])
        except TypeError:
            items = list(kaynak_fn() or [])
        except Exception:
            items = []
        if yazi.strip() and not kaynak_filtreli:
            kelimeler = [k for k in kategori_anahtar(yazi).split() if k]
            if kelimeler:
                items = [
                    item for item in items
                    if all(k in kategori_anahtar(metin_fn(item)) for k in kelimeler)
                ]
        return items[:max_sonuc]

    def _liste_olustur():
        if state["win"] is not None and state["listbox"] is not None:
            return
        win = tk.Toplevel(widget)
        win.overrideredirect(True)
        try:
            win.transient(widget.winfo_toplevel())
        except Exception:
            pass
        lb = tk.Listbox(win, font=("Segoe UI", 9), activestyle="dotbox",
                        selectmode="single", highlightthickness=1,
                        relief="solid", borderwidth=1)
        lb.pack(fill="both", expand=True)
        lb.bind("<ButtonRelease-1>", lambda e: _uygula(e, devam=False))
        lb.bind("<Return>", lambda e: _uygula(e, devam=True))
        lb.bind("<Escape>", lambda e: (_kapat(), "break")[-1])
        lb.bind("<FocusOut>", _focus_out)
        state["win"] = win
        state["listbox"] = lb

    def _goster(secim_idx=0):
        try:
            yazi = widget.get()
        except Exception:
            yazi = ""
        if len(yazi.strip()) < min_karakter:
            _kapat()
            return
        items = _kaynak_al(yazi)
        if not items:
            _kapat()
            return
        _liste_olustur()
        lb = state["listbox"]
        try:
            lb.delete(0, tk.END)
            texts = [str(metin_fn(item)) for item in items]
            for metin in texts:
                lb.insert(tk.END, metin)
            state["items"] = items
            state["texts"] = texts
            secim_idx = max(0, min(secim_idx, len(items) - 1))
            lb.selection_clear(0, tk.END)
            lb.selection_set(secim_idx)
            lb.activate(secim_idx)
            lb.see(secim_idx)

            widget.update_idletasks()
            x = widget.winfo_rootx()
            y = widget.winfo_rooty() + widget.winfo_height()
            w = max(widget.winfo_width(), min_genislik)
            h = max(28, min(len(items), satir_sayisi) * 22 + 4)
            state["win"].geometry(f"{w}x{h}+{x}+{y}")
            state["win"].deiconify()
        except Exception:
            _kapat()

    def _mevcut_idx():
        lb = state["listbox"]
        if lb is None:
            return -1
        try:
            sec = lb.curselection()
            return sec[0] if sec else -1
        except Exception:
            return -1

    def _hareket(yon):
        if state["listbox"] is None:
            _goster(0 if yon > 0 else max_sonuc - 1)
            return "break"
        lb = state["listbox"]
        try:
            idx = _mevcut_idx()
            if idx < 0:
                idx = 0 if yon > 0 else lb.size() - 1
            else:
                idx = max(0, min(lb.size() - 1, idx + yon))
            lb.selection_clear(0, tk.END)
            lb.selection_set(idx)
            lb.activate(idx)
            lb.see(idx)
        except Exception:
            pass
        return "break"

    def _uygula(event=None, devam=False):
        if state["listbox"] is None:
            _goster()
        idx = _mevcut_idx()
        if idx < 0 and state["items"]:
            idx = 0
        if 0 <= idx < len(state["items"]):
            item = state["items"][idx]
            metin = state["texts"][idx]
            _metin_yaz(metin)
            if secim_fn:
                try:
                    secim_fn(item, metin)
                except TypeError:
                    secim_fn(item)
        _kapat()
        if devam and enter_callback:
            enter_callback(event)
        return "break"

    def _keyrelease(event):
        if event is not None and event.keysym in (
            "Up", "Down", "Left", "Right", "Return", "Tab", "Escape",
            "Shift_L", "Shift_R", "Control_L", "Control_R", "Alt_L", "Alt_R"
        ):
            return
        try:
            yazi = widget.get()
        except Exception:
            yazi = ""
        if yazi == state["son_yazi"]:
            return
        state["son_yazi"] = yazi
        _goster()

    def _focus_out(event=None):
        try:
            widget.after(120, _focus_out_kontrol)
        except Exception:
            _kapat()

    def _focus_out_kontrol():
        try:
            odak = widget.focus_get()
        except Exception:
            odak = None
        if odak is widget or odak is state.get("listbox"):
            return
        _kapat()

    widget.bind("<KeyRelease>", _keyrelease, add="+")
    widget.bind("<Down>", lambda e: _hareket(+1), add="+")
    widget.bind("<Up>", lambda e: _hareket(-1), add="+")
    widget.bind("<Return>", lambda e: _uygula(e, devam=True), add="+")
    widget.bind("<Tab>", lambda e: _uygula(e, devam=True), add="+")
    widget.bind("<Escape>", lambda e: (_kapat(), "break")[-1], add="+")
    widget.bind("<FocusOut>", _focus_out, add="+")


def entry_gecikmeli_arama_bagla(entry, callback, gecikme=180):
    state = {"after_id": None}

    def _calistir():
        state["after_id"] = None
        callback()

    def _key(event=None):
        if event is not None and event.keysym in (
            "Shift_L", "Shift_R", "Control_L", "Control_R", "Alt_L", "Alt_R",
            "Left", "Right", "Up", "Down", "Tab"
        ):
            return
        if event is not None and event.keysym == "Return":
            if state["after_id"] is not None:
                try:
                    entry.after_cancel(state["after_id"])
                except Exception:
                    pass
                state["after_id"] = None
            callback()
            return "break"
        if state["after_id"] is not None:
            try:
                entry.after_cancel(state["after_id"])
            except Exception:
                pass
        state["after_id"] = entry.after(gecikme, _calistir)

    entry.bind("<KeyRelease>", _key)


def form_widget_aktif_mi(widget):
    try:
        return str(widget.cget("state")) != "disabled"
    except Exception:
        return True


def form_widget_odakla(widget):
    if widget is None or not form_widget_aktif_mi(widget):
        return False
    try:
        widget.focus_set()
        try:
            widget.selection_range(0, tk.END)
        except Exception:
            pass
        try:
            widget.icursor(tk.END)
        except Exception:
            pass
        return True
    except Exception:
        return False


def form_sonraki_odakla(widgets, mevcut, yon=1, dongu=False):
    liste = [w for w in widgets if w is not None]
    if not liste:
        return "break"
    try:
        bas = liste.index(mevcut)
    except ValueError:
        bas = -1 if yon > 0 else len(liste)

    for adim in range(1, len(liste) + 1):
        idx = bas + (yon * adim)
        if dongu:
            idx %= len(liste)
        elif idx < 0 or idx >= len(liste):
            break
        if form_widget_odakla(liste[idx]):
            break
    return "break"


def _widget_secim_var(widget):
    try:
        return bool(widget.selection_present())
    except Exception:
        return False


def _widget_cursor_solda(widget):
    if _widget_secim_var(widget):
        return False
    try:
        return int(widget.index(tk.INSERT)) <= 0
    except Exception:
        return True


def _widget_cursor_sagda(widget):
    if _widget_secim_var(widget):
        return False
    try:
        return int(widget.index(tk.INSERT)) >= len(widget.get())
    except Exception:
        return True


def form_klavye_gezinme_bagla(widgets, son_enter_callback=None):
    widgets = [w for w in widgets if w is not None]

    def _sinif(widget):
        try:
            return widget.winfo_class()
        except Exception:
            return ""

    def _sol(event, widget):
        if _widget_cursor_solda(widget):
            return form_sonraki_odakla(widgets, widget, -1)
        return None

    def _sag(event, widget):
        if _widget_cursor_sagda(widget):
            return form_sonraki_odakla(widgets, widget, +1)
        return None

    def _enter(event, widget):
        aktifler = [w for w in widgets if form_widget_aktif_mi(w)]
        if son_enter_callback and aktifler and widget is aktifler[-1]:
            son_enter_callback()
            return "break"
        return form_sonraki_odakla(widgets, widget, +1)

    for widget in widgets:
        cls = _sinif(widget)
        try:
            widget.bind("<Left>", lambda e, w=widget: _sol(e, w), add="+")
            widget.bind("<Right>", lambda e, w=widget: _sag(e, w), add="+")
            if cls in ("Entry", "TEntry"):
                widget.bind("<Up>", lambda e, w=widget: form_sonraki_odakla(widgets, w, -1), add="+")
                widget.bind("<Down>", lambda e, w=widget: form_sonraki_odakla(widgets, w, +1), add="+")
                widget.bind("<Return>", lambda e, w=widget: _enter(e, w), add="+")
            elif cls == "TCombobox" and str(widget.cget("state")) == "readonly":
                widget.bind("<Return>", lambda e, w=widget: _enter(e, w), add="+")
        except Exception:
            pass


def combobox_klavye_secim_bagla(combobox, secim_callback=None, enter_callback=None):
    def _values():
        try:
            vals = list(combobox["values"] or [])
        except Exception:
            vals = []
        yok = globals().get("MUSTERI_COMBO_YOK", None)
        return [v for v in vals if str(v).strip() and v != yok]

    def _current_index(vals):
        try:
            idx = combobox.current()
        except Exception:
            idx = -1
        try:
            metin = combobox.get()
        except Exception:
            metin = ""
        if 0 <= idx < len(vals) and str(vals[idx]) == metin:
            return idx
        for i, v in enumerate(vals):
            if str(v) == metin:
                return i
        if not metin and 0 <= idx < len(vals):
            return idx
        return -1

    def _post():
        try:
            combobox.tk.call("ttk::combobox::Post", combobox)
        except Exception:
            pass

    def _sec(event, yon):
        vals = _values()
        if not vals:
            return "break"
        idx = _current_index(vals)
        if idx < 0:
            idx = 0 if yon > 0 else len(vals) - 1
        else:
            idx = max(0, min(len(vals) - 1, idx + yon))
        try:
            combobox.current(idx)
        except Exception:
            combobox.set(vals[idx])
        _post()
        if secim_callback:
            secim_callback(event)
        return "break"

    def _enter(event):
        vals = _values()
        if vals and _current_index(vals) < 0:
            try:
                combobox.current(0)
            except Exception:
                combobox.set(vals[0])
        combobox_popup_kapat(combobox)
        if secim_callback:
            secim_callback(event)
        elif vals:
            try:
                combobox.event_generate("<<ComboboxSelected>>")
            except Exception:
                pass
        if enter_callback:
            enter_callback(event)
        return "break"

    combobox.bind("<Down>", lambda e: _sec(e, +1), add="+")
    combobox.bind("<Up>", lambda e: _sec(e, -1), add="+")
    combobox.bind("<Return>", _enter, add="+")


def combobox_autocomplete_baglat(combobox, kaynak_listesi, filtre_fn=None,
                                   min_karakter=0):
    """Bir ttk.Combobox'a Excel benzeri yazdıkça-filtreleme + dropdown açma
    davranışı bağlar.

    Parametreler:
      combobox: ttk.Combobox örneği (state='readonly' OLMAMALI - yazılabilir)
      kaynak_listesi: Tüm öneri metinlerinin listesi (string veya callable
                     dönen liste). Callable verilirse her yazma'da çağrılır,
                     güncel listeyi alır.
      filtre_fn: opsiyonel(yazi, item) -> bool fonksiyonu. None ise default
                 "yazılan tüm kelimeler item'da geçiyor mu" (büyük/küçük
                 harf duyarsız).
      min_karakter: bu kadar karakter yazılmadan dropdown açma (varsayılan 0)

    Kullanim:
        cb = ttk.Combobox(parent, values=[])
        combobox_autocomplete_baglat(cb, urun_listesi)

    Not: Bu fonksiyon mevcut bind'leri override etmez, sadece ek bağlar.
    """
    def _onerileri_al():
        if callable(kaynak_listesi):
            try:
                return list(kaynak_listesi() or [])
            except Exception:
                return []
        return list(kaynak_listesi or [])

    def _default_filtre(yazi, item):
        kelimeler = [k for k in yazi.lower().split() if k]
        if not kelimeler:
            return True
        it_lower = item.lower()
        return all(k in it_lower for k in kelimeler)

    fltr = filtre_fn or _default_filtre

    # State'i takip etmek için flag
    state = {"son_yazi": "", "secim_yapildi": False}

    def _on_keyrelease(event):
        # Navigation tuşlarında filtreleme yapma
        if event.keysym in ("Up", "Down", "Left", "Right", "Return", "Tab",
                              "Escape", "Shift_L", "Shift_R", "Control_L",
                              "Control_R", "Alt_L", "Alt_R"):
            # Return basılırsa, dropdown'u kapat (kullanıcı seçimini kaydetti)
            if event.keysym == "Return":
                try:
                    combobox.tk.call("ttk::combobox::Unpost", combobox)
                except Exception:
                    pass
            return

        yazi = combobox.get()
        if yazi == state["son_yazi"]:
            return
        state["son_yazi"] = yazi

        if len(yazi) < min_karakter:
            return

        oneriler = _onerileri_al()
        if yazi.strip():
            filtreli = [o for o in oneriler if fltr(yazi, str(o))]
        else:
            filtreli = oneriler

        if filtreli:
            combobox["values"] = filtreli
        else:
            combobox["values"] = oneriler

        # Dropdown'u aç. Map binding'i patch'lendiği için focus combobox'ta
        # kalır. Kullanıcı yazmaya devam edebilir.
        try:
            combobox.tk.call("ttk::combobox::Post", combobox)
        except Exception:
            pass

    def _on_focus_in(event):
        state["son_yazi"] = ""

    def _on_focus_out(event):
        # Combobox focus kaybedince dropdown'u kapat
        try:
            combobox.tk.call("ttk::combobox::Unpost", combobox)
        except Exception:
            pass

    combobox.bind("<KeyRelease>", _on_keyrelease, add="+")
    combobox.bind("<FocusIn>", _on_focus_in, add="+")
    combobox.bind("<FocusOut>", _on_focus_out, add="+")


def musteri_combo_yazdikca(owner, event=None):
    if event is not None and event.keysym in MUSTERI_COMBO_NAV_KEYS:
        return
    metin = owner.cb_musteri.get()
    musteri_combo_yenile(owner, metin)
    owner.cb_musteri.set(metin)
    try:
        owner.cb_musteri.icursor(tk.END)
    except Exception:
        pass
    # YENI: Excel benzeri davranis - yazinca dropdown'u otomatik ac.
    # Sadece kullanici en az 1 karakter yazdiysa ve liste boş değilse.
    if event is not None and metin.strip() and event.keysym not in (
        "Return", "Tab", "Escape", "Up", "Down"
    ):
        try:
            degerler = owner.cb_musteri["values"]
            if degerler and (len(degerler) > 1 or
                             (len(degerler) == 1 and degerler[0] != MUSTERI_COMBO_YOK)):
                cb = owner.cb_musteri
                # Global Map binding patch'i sayesinde Post focus'u listbox'a
                # vermez, kullanici yazmaya devam edebilir.
                try:
                    cb.tk.call("ttk::combobox::Post", cb)
                except Exception:
                    pass
        except Exception:
            pass


def musteri_combo_sec(owner, musteri_id):
    for musteri in getattr(owner, "musteriler_tum", []):
        if musteri[0] == musteri_id:
            owner.musteriler = [musteri]
            owner.cb_musteri["values"] = [musteri_combo_metni(musteri)]
            owner.cb_musteri.set(musteri_combo_metni(musteri))
            return True
    return False


def musteri_combo_secili_id(owner):
    idx = owner.cb_musteri.current()
    if 0 <= idx < len(getattr(owner, "musteriler", [])):
        if (owner.cb_musteri.get() or "").strip() == musteri_combo_metni(owner.musteriler[idx]):
            return owner.musteriler[idx][0]
        # Kullanıcı seçili satırın üstüne yazmaya başladıysa eski index'e güvenme.

    metin = (owner.cb_musteri.get() or "").strip()
    if not metin or metin == MUSTERI_COMBO_YOK:
        return None

    if " - " in metin:
        ilk = metin.split(" - ", 1)[0].strip()
        if ilk.isdigit():
            musteri_id = int(ilk)
            if any(m[0] == musteri_id for m in getattr(owner, "musteriler_tum", [])):
                return musteri_id

    metin_anahtar = kategori_anahtar(metin)
    birebir = [
        m for m in getattr(owner, "musteriler_tum", [])
        if musteri_combo_metni(m).strip() == metin
        or kategori_anahtar(m[1] or "") == metin_anahtar
    ]
    if len(birebir) == 1:
        return birebir[0][0]
    if len(getattr(owner, "musteriler", [])) == 1:
        return owner.musteriler[0][0]
    return None


def musteri_combo_ilk_urun_satirina_gec(owner):
    try:
        editor = getattr(owner, "inline_editor", None)
        tree = getattr(owner, "tree", None)
        if editor is None or tree is None:
            return "break"
        satirlar = list(tree.get_children())
        if not satirlar and hasattr(owner, "yeni_satir"):
            owner.yeni_satir()
            satirlar = list(tree.get_children())
        if not satirlar:
            return "break"
        ilk_satir = satirlar[0]
        tree.selection_set(ilk_satir)
        tree.focus(ilk_satir)
        tree.see(ilk_satir)
        tree.after_idle(lambda: editor._editor_ac(ilk_satir, "urun"))
    except Exception:
        pass
    return "break"


def musteri_combo_bagla(owner):
    def _kaynak(yazi):
        owner.musteriler = musteri_combo_eslesenler(
            getattr(owner, "musteriler_tum", []), yazi)
        return owner.musteriler

    def _sec(item, metin):
        owner.musteriler = [item]
        owner.cb_musteri["values"] = [metin]
        owner.cb_musteri.set(metin)

    def _combo_secildi(event=None):
        metin = (owner.cb_musteri.get() or "").strip()
        for musteri in getattr(owner, "musteriler_tum", []):
            if musteri_combo_metni(musteri) == metin:
                owner.musteriler = [musteri]
                break

    owner.cb_musteri.bind("<FocusIn>", lambda e: musteri_combo_yenile(owner))
    owner.cb_musteri.bind("<<ComboboxSelected>>", _combo_secildi, add="+")
    autocomplete_liste_bagla(
        owner.cb_musteri,
        _kaynak,
        metin_fn=musteri_combo_metni,
        secim_fn=_sec,
        enter_callback=lambda e: musteri_combo_ilk_urun_satirina_gec(owner),
        min_karakter=1,
        max_sonuc=MUSTERI_COMBO_LIMIT,
        min_genislik=520,
        satir_sayisi=10,
        kaynak_filtreli=True)


def telefon_rakamlar(telefon):
    return "".join(ch for ch in str(telefon or "") if ch.isdigit())


def telefon_gecerli_mi(telefon):
    return len(telefon_rakamlar(telefon)) >= 7


def musteri_telefon_eslesmeleri(db, telefon, haric_id=None):
    hedef = telefon_rakamlar(telefon)
    if not hedef:
        return []
    eslesenler = []
    for row in db.fetch_all("""SELECT id, unvan, telefon FROM musteri
        WHERE telefon IS NOT NULL AND telefon != ''"""):
        if haric_id and row[0] == haric_id:
            continue
        if telefon_rakamlar(row[2]) == hedef:
            eslesenler.append(row)
    return eslesenler


def musteri_telefon_uyarisi(parent, db, telefon, haric_id=None):
    eslesenler = musteri_telefon_eslesmeleri(db, telefon, haric_id)
    if not eslesenler:
        return True
    satirlar = "\n".join(f"- {r[1]} ({r[2]})" for r in eslesenler[:5])
    return messagebox.askyesno(
        "Telefon Numarası Mevcut",
        "Bu telefon numarası başka cari kartta kayıtlı görünüyor:\n\n"
        f"{satirlar}\n\n"
        "Yine de bu cariyi kaydetmek istiyor musunuz?",
        parent=parent)


FATURASIZ_MAX_KG_HARIC_KATEGORILER = {
    "boyalı profil",
    "siyah profil",
    "boru",
    "çesan",
    "kesme taşları",
    "elektrod",
    "hırdavat",
    "plaka",
    "ferforje",
    "boya",
    "baskılı kapı sac",
    "dirsek",
}
FATURASIZ_MAX_KG_HARIC_ANAHTARLAR = {
    kategori_anahtar(k) for k in FATURASIZ_MAX_KG_HARIC_KATEGORILER
}


def faturasiz_max_kg_fiyati_kullan(kategori):
    return kategori_anahtar(kategori) not in FATURASIZ_MAX_KG_HARIC_ANAHTARLAR


def urun_max_agirlik(u):
    try:
        return parse_num(u[6] or u[5] or 0)
    except Exception:
        return 0


def urun_ort_agirlik(u):
    try:
        min_ag = parse_num(u[5])
        max_ag = parse_num(u[6] or u[5])
        return (min_ag + max_ag) / 2
    except Exception:
        return 0


def urun_max_kg_kapsaminda_mi(u):
    try:
        return urun_max_agirlik(u) > 0 and faturasiz_max_kg_fiyati_kullan(u[3] or "")
    except Exception:
        return False


def urun_faturali_kg_satis_mi(u, satis_tipi):
    return satis_tipi == "Faturalı" and urun_max_kg_kapsaminda_mi(u)


def urun_satis_birim_bilgisi(u, satis_tipi):
    max_agirlik = urun_max_agirlik(u)
    kg_satis = urun_faturali_kg_satis_mi(u, satis_tipi)
    if kg_satis:
        return "AD", max_agirlik, max_agirlik, True
    return (u[4] or "AD"), urun_ort_agirlik(u), max_agirlik, False


def kalem_teorik_kg_ozeti(kalemler):
    toplam_kg = 0
    belirsiz = False
    for k in kalemler:
        if not k.get("urun_id"):
            continue
        miktar = k.get("miktar", 0) or 0
        agirlik = k.get("agirlik", 0) or 0
        if k.get("kg_satis"):
            toplam_kg += k.get("kg_miktar", 0) or (miktar * (k.get("max_agirlik") or agirlik or 0))
        elif agirlik > 0:
            toplam_kg += miktar * agirlik
        elif miktar > 0:
            belirsiz = True
    if toplam_kg > 0 or belirsiz:
        metin = f"≈ Toplam: {fmt(toplam_kg, 1)} kg"
        if belirsiz:
            metin += " (+?)"
        return metin
    return "≈ Toplam: - kg"

DEFAULT_AYARLAR = {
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

UI = {
    "bg": "#F4F7FA",
    "surface": "#FFFFFF",
    "surface_soft": "#F8FAFC",
    "surface_hover": "#EEF5F7",
    "line": "#D7E0EA",
    "line_dark": "#B7C5D4",
    "text": "#1F2937",
    "muted": "#64748B",
    "primary": "#1F6F78",
    "primary_dark": "#15525A",
    "accent": "#B58B2B",
    "success": "#1B7F5A",
    "danger": "#B42318",
    "warning": "#B7791F",
    "info": "#2563EB",
    "purple": "#6D5BD0",
    "row_alt": "#F8FAFC",
    "selection": "#DCECEF",
    "steel": "#2F4858",
}


def uygula_arayuz_temasi(root):
    root.configure(bg=UI["bg"])
    style = ttk.Style(root)
    try:
        style.theme_use("clam")
    except Exception:
        pass

    base_font = ("Segoe UI", 9)
    title_font = ("Segoe UI Semibold", 10)
    metric_font = ("Segoe UI Semibold", 15)

    style.configure(".", background=UI["bg"], foreground=UI["text"], font=base_font)
    style.configure("TFrame", background=UI["bg"])
    style.configure("Panel.TFrame", background=UI["surface"])
    style.configure("Card.TFrame", background=UI["surface"], relief="solid", borderwidth=1)
    style.configure("Soft.TFrame", background=UI["surface_soft"])

    style.configure("TLabel", background=UI["bg"], foreground=UI["text"], font=base_font)
    style.configure("Muted.TLabel", background=UI["surface"], foreground=UI["muted"])
    style.configure("Status.TLabel", background="#E9EFF5", foreground=UI["muted"], padding=(9, 5))
    style.configure("CardTitle.TLabel", background=UI["surface"], foreground=UI["muted"], font=("Segoe UI", 9))
    style.configure("Metric.TLabel", background=UI["surface"], foreground=UI["text"], font=metric_font)
    style.configure("Positive.Metric.TLabel", background=UI["surface"], foreground=UI["success"], font=metric_font)
    style.configure("Negative.Metric.TLabel", background=UI["surface"], foreground=UI["danger"], font=metric_font)
    style.configure("Info.Metric.TLabel", background=UI["surface"], foreground=UI["primary"], font=metric_font)
    style.configure("Gold.Metric.TLabel", background=UI["surface"], foreground=UI["accent"], font=metric_font)
    style.configure("Purple.Metric.TLabel", background=UI["surface"], foreground=UI["purple"], font=metric_font)

    # LabelFrame: daha belirgin kenar + iç padding
    style.configure("TLabelframe", background=UI["bg"], bordercolor=UI["line_dark"],
                    relief="solid", borderwidth=1)
    style.configure("TLabelframe.Label", background=UI["bg"], foreground=UI["primary_dark"],
                    font=title_font, padding=(5, 0))

    # Entry: focus'ta primary çerçeve, geniş padding
    style.configure("TEntry", fieldbackground=UI["surface"], bordercolor=UI["line_dark"],
                    lightcolor=UI["line"], darkcolor=UI["line"], padding=(5, 4),
                    insertcolor=UI["primary_dark"], insertwidth=2)
    style.map("TEntry",
              bordercolor=[("focus", UI["primary"])],
              lightcolor=[("focus", UI["primary"])],
              darkcolor=[("focus", UI["primary"])])

    # Combobox: focus halkası + ok rengi
    style.configure("TCombobox", fieldbackground=UI["surface"], background=UI["surface"],
                    bordercolor=UI["line_dark"], arrowcolor=UI["primary_dark"], padding=(4, 3))
    style.map("TCombobox",
              fieldbackground=[("readonly", UI["surface"]), ("disabled", UI["surface_soft"])],
              bordercolor=[("focus", UI["primary"])],
              arrowcolor=[("active", UI["primary"])])

    # Spinbox
    style.configure("TSpinbox", fieldbackground=UI["surface"], bordercolor=UI["line_dark"],
                    arrowcolor=UI["primary_dark"], padding=(4, 3))
    style.map("TSpinbox", bordercolor=[("focus", UI["primary"])])

    # Checkbutton / Radiobutton
    style.configure("TCheckbutton", background=UI["bg"], foreground=UI["text"], padding=3)
    style.map("TCheckbutton", foreground=[("active", UI["primary_dark"])])
    style.configure("TRadiobutton", background=UI["bg"], foreground=UI["text"])

    # Butonlar - varsayılan (ikincil)
    style.configure("TButton", background=UI["surface"], foreground=UI["text"],
                    bordercolor=UI["line_dark"], focusthickness=0, padding=(12, 7),
                    relief="solid", borderwidth=1, font=("Segoe UI", 9))
    style.map("TButton",
              background=[("active", UI["surface_hover"]), ("pressed", "#DDE9EE"),
                          ("disabled", UI["surface_soft"])],
              foreground=[("disabled", "#94A3B8")],
              bordercolor=[("active", UI["primary"]), ("focus", UI["primary"])])

    # Birincil eylem butonu (Kaydet, Onayla, Tamamla vb.)
    style.configure("Accent.TButton", background=UI["primary"], foreground="#FFFFFF",
                    bordercolor=UI["primary"], padding=(14, 7),
                    font=("Segoe UI Semibold", 9), relief="flat", borderwidth=0)
    style.map("Accent.TButton",
              background=[("active", UI["primary_dark"]), ("pressed", UI["primary_dark"]),
                          ("disabled", "#94A3B8")],
              foreground=[("disabled", "#E2E8F0")])

    style.configure("Success.TButton", background=UI["success"], foreground="#FFFFFF",
                    bordercolor=UI["success"], padding=(14, 7),
                    font=("Segoe UI Semibold", 9), relief="flat", borderwidth=0)
    style.map("Success.TButton",
              background=[("active", "#146C4D"), ("pressed", "#146C4D")])

    style.configure("Danger.TButton", background=UI["danger"], foreground="#FFFFFF",
                    bordercolor=UI["danger"], padding=(14, 7),
                    font=("Segoe UI Semibold", 9), relief="flat", borderwidth=0)
    style.map("Danger.TButton",
              background=[("active", "#8F1C14"), ("pressed", "#8F1C14")])

    style.configure("Gold.TButton", background=UI["accent"], foreground="#FFFFFF",
                    bordercolor=UI["accent"], padding=(14, 7),
                    font=("Segoe UI Semibold", 9), relief="flat", borderwidth=0)
    style.map("Gold.TButton",
              background=[("active", "#946E1E"), ("pressed", "#946E1E")])

    # Notebook (sekmeler) — daha rahat padding, alt çizgili seçili sekme görünümü
    style.configure("TNotebook", background=UI["bg"], borderwidth=0, tabmargins=(4, 6, 4, 0))
    style.configure("TNotebook.Tab", padding=(22, 10), font=("Segoe UI Semibold", 10),
                    background="#E8EEF5", foreground=UI["muted"], borderwidth=0)
    style.map("TNotebook.Tab",
              background=[("selected", UI["surface"]), ("active", UI["selection"])],
              foreground=[("selected", UI["primary_dark"]), ("active", UI["text"])],
              expand=[("selected", (1, 1, 1, 0))])

    # Treeview tabloları - daha geniş satırlar + başlık vurgusu
    style.configure("Treeview", background=UI["surface"], fieldbackground=UI["surface"],
                    foreground=UI["text"], rowheight=30, bordercolor=UI["line_dark"],
                    borderwidth=1, relief="solid", font=("Segoe UI", 9))
    style.configure("Treeview.Heading", background="#E2EAF2", foreground=UI["steel"],
                    font=("Segoe UI Semibold", 9), relief="flat",
                    padding=(8, 7), borderwidth=0)
    style.map("Treeview.Heading",
              background=[("active", "#D3DCE6"), ("pressed", "#C2CDD9")])
    style.map("Treeview",
              background=[("selected", UI["primary"])],
              foreground=[("selected", "#FFFFFF")])

    # Scrollbar - ince ve modern
    style.configure("Vertical.TScrollbar", background=UI["surface"], troughcolor=UI["bg"],
                    bordercolor=UI["line"], arrowcolor=UI["muted"],
                    gripcount=0, relief="flat", arrowsize=14, width=12)
    style.configure("Horizontal.TScrollbar", background=UI["surface"], troughcolor=UI["bg"],
                    bordercolor=UI["line"], arrowcolor=UI["muted"],
                    gripcount=0, relief="flat", arrowsize=14)
    style.map("Vertical.TScrollbar",
              background=[("active", UI["surface_hover"]), ("pressed", UI["line_dark"])])
    style.map("Horizontal.TScrollbar",
              background=[("active", UI["surface_hover"]), ("pressed", UI["line_dark"])])

    # Separator: ince mavi-gri
    style.configure("TSeparator", background=UI["line_dark"])

    # PanedWindow ayraç
    style.configure("TPanedwindow", background=UI["bg"])

    # Progressbar
    style.configure("TProgressbar", background=UI["primary"], troughcolor=UI["surface_soft"],
                    bordercolor=UI["line"], lightcolor=UI["primary"], darkcolor=UI["primary"])

    # Combobox dropdown otomatik focus zorlamasını kaldır - autocomplete davranışı için
    # Default Tcl binding'i: bind ComboboxListbox <Map> { focus -force %W }
    # Bu listbox açıldığında focus'u zorla listbox'a alıyor, kullanıcı yazamaz hale geliyor.
    # Boş binding ile patch'lersek dropdown açılır ama focus combobox'ta kalır.
    try:
        root.tk.eval("bind ComboboxListbox <Map> {}")
    except Exception:
        pass

    return style


class ScrollableFrame(ttk.Frame):
    """Scrollbar'li dikey kaydirilabilir frame. Icine widget eklemek icin
    .interior kullanin (ttk.Frame). Mouse wheel ile scroll edilir.

    Kullanim:
        sf = ScrollableFrame(parent)
        sf.pack(fill='both', expand=True)
        # widget'lar .interior icine konulur
        ttk.Label(sf.interior, text='X').pack()
    """
    def __init__(self, parent, **kwargs):
        super().__init__(parent, **kwargs)
        # Canvas + Scrollbar
        self.canvas = tk.Canvas(self, borderwidth=0, highlightthickness=0,
                                  background=UI.get("bg", "#F4F7FA"))
        self.scrollbar = ttk.Scrollbar(self, orient="vertical",
                                         command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        self.scrollbar.pack(side="right", fill="y")

        # Icerik frame
        self.interior = ttk.Frame(self.canvas)
        self._interior_id = self.canvas.create_window(
            (0, 0), window=self.interior, anchor="nw")

        # Boyut degisikliklerini dinle
        self.interior.bind("<Configure>", self._on_interior_configure)
        self.canvas.bind("<Configure>", self._on_canvas_configure)

        # Mouse wheel scroll (Windows + Mac + Linux)
        self.canvas.bind("<Enter>", self._mousewheel_bind)
        self.canvas.bind("<Leave>", self._mousewheel_unbind)
        self.interior.bind("<Enter>", self._mousewheel_bind)
        self.interior.bind("<Leave>", self._mousewheel_unbind)

    def _on_interior_configure(self, event):
        # Icerik boyutu degistiginde scroll bolgesini guncelle
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _on_canvas_configure(self, event):
        # Canvas yeniden boyutlanirsa interior'un genisligini ona esitle
        self.canvas.itemconfigure(self._interior_id, width=event.width)

    def _mousewheel_bind(self, event=None):
        # Mouse canvas uzerine geldiginde wheel olaylarini dinle
        self.canvas.bind_all("<MouseWheel>", self._on_mousewheel)
        self.canvas.bind_all("<Button-4>", self._on_mousewheel_linux)
        self.canvas.bind_all("<Button-5>", self._on_mousewheel_linux)

    def _mousewheel_unbind(self, event=None):
        self.canvas.unbind_all("<MouseWheel>")
        self.canvas.unbind_all("<Button-4>")
        self.canvas.unbind_all("<Button-5>")

    def _on_mousewheel(self, event):
        # Windows/Mac: event.delta var
        try:
            self.canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        except Exception:
            pass

    def _on_mousewheel_linux(self, event):
        # X11: Button-4 (yukari) / Button-5 (asagi)
        if event.num == 4:
            self.canvas.yview_scroll(-1, "units")
        elif event.num == 5:
            self.canvas.yview_scroll(1, "units")


def sifre_hashle(sifre, salt=None):
    if salt is None:
        salt = secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac(
        "sha256",
        sifre.encode("utf-8"),
        bytes.fromhex(salt),
        SIFRE_ITERASYON,
    ).hex()
    return f"{salt}${digest}"


def sifre_dogrula(sifre, kayitli_hash):
    try:
        salt, digest = kayitli_hash.split("$", 1)
        hesaplanan = sifre_hashle(sifre, salt).split("$", 1)[1]
        return hmac.compare_digest(hesaplanan, digest)
    except Exception:
        return False



class _FakeCursor:
    """SQLite cursor.lastrowid uyumu icin sahte cursor."""
    def __init__(self, last_id):
        self.lastrowid = last_id
        self.rowcount = 1 if last_id else 0


class _FakeCursorWithRows(_FakeCursor):
    """SELECT sonucu olan sahte cursor."""
    def __init__(self, rows):
        super().__init__(None)
        self._rows = rows
        self.rowcount = len(rows) if rows else 0

    def fetchall(self):
        return self._rows

    def fetchone(self):
        return self._rows[0] if self._rows else None


class Database:
    """Eski SQLite Database sinifina UYUMLU adapter.
    Tum metodlari yeni PostgreSQL katmanina (erp_database.py) yonlendirir.

    UI kodu hala db.execute(), db.fetch_all(), db.transaction() gibi cagirir
    - bu sinif onlari yeni katmana cevirir.
    """

    def __init__(self, pg_db=None):
        # pg_db: erp_database.Database nesnesi (login sonrasi gelir)
        self._pg = pg_db
        self._tx_cur = None
        self._tx_depth = 0
        # Mevcut kullanici bilgisi (UI'a sunmak icin)
        if pg_db:
            self.kullanici_adi = pg_db.aktif_user_ad
            self.kullanici_id = pg_db.aktif_user_id

    def set_pg_db(self, pg_db):
        """Login sonrasi pg_db'yi baglar."""
        self._pg = pg_db
        self._tx_cur = None
        self._tx_depth = 0
        if pg_db:
            self.kullanici_adi = pg_db.aktif_user_ad
            self.kullanici_id = pg_db.aktif_user_id

    # ============================================
    # Eski API ile uyumlu metodlar
    # ============================================
    def execute(self, query, params=()):
        """Execute calistir. INSERT ise otomatik RETURNING id ekler
        ve cursor.lastrowid simulasyonu yapar (eski SQLite uyumu)."""
        q_upper = query.lstrip().upper()
        is_insert = q_upper.startswith("INSERT")
        has_returning = "RETURNING" in q_upper
        tx_cur = self._tx_cur

        # INSERT ve RETURNING yoksa ekle
        if is_insert and not has_returning:
            query_eklenmis = query.rstrip().rstrip(";") + " RETURNING id"
            if tx_cur is not None:
                tx_cur.execute(query_eklenmis, params)
                row = tx_cur.fetchone()
                last_id = row[0] if row else None
                return _FakeCursor(last_id)
            else:
                try:
                    with self._pg.cursor() as cur:
                        cur.execute(query_eklenmis, params)
                        row = cur.fetchone()
                        last_id = row[0] if row else None
                        # Eski API uyumu: cursor objesi gibi davransin
                        return _FakeCursor(last_id)
                except Exception:
                    # RETURNING basarisizsa (orn. id kolonlu olmayan tablo) normal execute dene
                    pass

        # Diger durumlar (UPDATE, DELETE, SELECT vs)
        if tx_cur is not None:
            tx_cur.execute(query, params)
            try:
                if tx_cur.description:
                    return _FakeCursorWithRows(tx_cur.fetchall())
            except Exception:
                pass
            return _FakeCursor(None)

        with self._pg.cursor() as cur:
            cur.execute(query, params)
            try:
                # SELECT/UPDATE sonuclari icin
                if cur.description:
                    return _FakeCursorWithRows(cur.fetchall())
            except Exception:
                pass
            return _FakeCursor(None)

    def fetch_all(self, query, params=()):
        if self._tx_cur is not None:
            self._tx_cur.execute(query, params)
            return self._tx_cur.fetchall()
        return self._pg.fetch_all(query, params)

    def fetch_one(self, query, params=()):
        if self._tx_cur is not None:
            self._tx_cur.execute(query, params)
            return self._tx_cur.fetchone()
        return self._pg.fetch_one(query, params)

    @contextmanager
    def transaction(self):
        if self._tx_cur is not None:
            self._tx_depth += 1
            try:
                yield self._tx_cur
            finally:
                self._tx_depth -= 1
            return

        with self._pg.transaction() as cur:
            self._tx_cur = cur
            self._tx_depth = 1
            try:
                yield cur
            finally:
                self._tx_cur = None
                self._tx_depth = 0

    def close(self):
        if self._pg:
            self._pg.close()

    # ============================================
    # Ayarlar
    # ============================================
    def ayar_al(self, anahtar, default=""):
        return self._pg.ayar_al(anahtar, default)

    def ayar_kaydet(self, anahtar, deger):
        return self._pg.ayar_kaydet(anahtar, deger)

    # ============================================
    # Audit log (her UI yerinden cagirilabilir)
    # ============================================
    def log(self, islem, tablo=None, kayit_id=None, eski_deger=None,
            yeni_deger=None, aciklama=None):
        return self._pg.log(islem, tablo, kayit_id, eski_deger, yeni_deger, aciklama)

    # ============================================
    # Kullanici tablosu (eski sistemde 'kullanicilar' tablosu)
    # Eskiden hashlenmis sifre ile login yapilirdi, simdi PostgreSQL kullanici sistemi
    # Geriye uyumluluk icin bu metodlari da expose edelim
    # ============================================
    def kullanici_sayisi(self):
        return self._pg.kullanici_sayisi()

    def kullanici_listele(self):
        return self._pg.kullanici_listele()

    def giris_kontrol(self, kullanici_adi, sifre):
        """Eski API: bu artik kullanilmiyor, yeni login sistemi erp_login.py uzerinden."""
        return None

    def kullanici_ekle(self, kullanici_adi, sifre=None, rol="personel", aktif=1):
        return self._pg.kullanici_ekle(
            kullanici_adi=kullanici_adi,
            rol=rol,
            ad_soyad=kullanici_adi.replace("_", " ").title(),
            pg_kullanici_adi=kullanici_adi,
            aktif=aktif,
            sifre=sifre or None)

    def kullanici_guncelle(self, kullanici_id, kullanici_adi, rol, aktif=1, sifre=None):
        return self._pg.kullanici_guncelle(
            kullanici_id, kullanici_adi, rol, aktif, sifre or None)

    # ============================================
    # YETKI KONTROLU (UI her yerinden cagrilabilir)
    # ============================================
    def yetki_var(self, yetki_adi):
        """Aktif kullanicinin belirli bir yetkisi var mi?

        Kullanim:
            if db.yetki_var("satis_yaz"):
                # buton göster
            if not db.yetki_var("stok_sil"):
                buton.config(state="disabled")
        """
        try:
            from erp_database import yetki_var_mi, ROL_YETKILERI
            rol = self._rol_al()
            return yetki_var_mi(rol, yetki_adi)
        except Exception:
            return False

    def rol(self):
        """Aktif kullanicinin rolu."""
        return self._rol_al()

    def _rol_al(self):
        """Aktif kullanicinin rolunu bulmak icin yardimci."""
        if self._pg and self._pg.aktif_user_id:
            try:
                row = self._pg.fetch_one(
                    "SELECT rol FROM kullanicilar WHERE id=%s",
                    (self._pg.aktif_user_id,)
                )
                if row:
                    return row[0]
            except Exception:
                pass
        return "personel"




def hesapla_6m_fiyat(liste_fiyati, iskonto, carpan=6):
    try:
        liste_fiyati = parse_num(liste_fiyati)
        iskonto = parse_num(iskonto)
        carpan = parse_num(carpan)
        return math.ceil((liste_fiyati * (1 - iskonto)) * carpan)
    except Exception:
        return 0


def urun_fiyat_bilgisi(u, db, satis_tipi="Faturalı"):
    liste = parse_num(u[7])
    isk = parse_num(u[8])
    kategori = u[3] or ""
    alti_m = u[11] if len(u) > 11 else 0
    carpan = parse_num(db.ayar_al("alti_metre_carpan", "6"))
    max_agirlik = urun_max_agirlik(u)
    max_kg_kapsami = max_agirlik > 0 and faturasiz_max_kg_fiyati_kullan(kategori)
    if satis_tipi == "Faturasız" and max_kg_kapsami:
        baz_fiyat = liste * max_agirlik
        onerilen = baz_fiyat
    elif satis_tipi == "Faturalı" and max_kg_kapsami:
        baz_fiyat = liste
        onerilen = liste * (1 - isk)
    elif alti_m:
        baz_fiyat = liste * carpan
        onerilen = hesapla_6m_fiyat(liste, isk, carpan)
    else:
        baz_fiyat = liste
        onerilen = liste * (1 - isk)
    # Faturasız satışlarda malzeme maliyetinin üzerine kâr çarpanı (varsayılan %10)
    if satis_tipi == "Faturasız":
        kar_carpan = parse_num(db.ayar_al("faturasiz_kar_carpan", "1.10"))
        if kar_carpan > 0:
            baz_fiyat = baz_fiyat * kar_carpan
            onerilen = onerilen * kar_carpan
    return baz_fiyat, onerilen


def kalem_iskonto_orani(kalem):
    baz = kalem.get("baz_fiyat", 0) or 0
    fiyat = kalem.get("fiyat", 0) or 0
    if baz <= 0 or fiyat <= 0:
        return ""
    return f"%{fmt((1 - (fiyat / baz)) * 100, 2)}"


def adet_tahmini_kg(adet, max_agirlik):
    if not adet or adet <= 0 or not max_agirlik or max_agirlik <= 0:
        return 0
    return adet * max_agirlik


def kg_satis_adedi(kg, max_agirlik):
    if not kg or kg <= 0:
        return 0
    if not max_agirlik or max_agirlik <= 0:
        return max(1, round(kg))
    return max(1, round(kg / max_agirlik))


def kalem_fiyat_miktari(kalem):
    if kalem.get("kg_satis"):
        return kalem.get("kg_miktar", 0) or adet_tahmini_kg(
            kalem.get("miktar", 0) or 0,
            kalem.get("max_agirlik") or kalem.get("agirlik"))
    return kalem.get("miktar", 0) or 0


def kalem_tutar_guncelle(kalem):
    kalem["tutar"] = kalem_fiyat_miktari(kalem) * (kalem.get("fiyat", 0) or 0)


def kalem_miktar_guncelle(kalem, miktar):
    kalem["miktar"] = miktar
    if kalem.get("kg_satis"):
        kalem["adet_miktar"] = miktar
        kalem["kg_miktar"] = adet_tahmini_kg(
            miktar, kalem.get("max_agirlik") or kalem.get("agirlik"))
    else:
        kalem["adet_miktar"] = 0
        kalem["kg_miktar"] = 0
    kalem_tutar_guncelle(kalem)


def kalem_kg_guncelle(kalem, kg_miktar):
    if kalem.get("kg_satis"):
        kalem["kg_miktar"] = kg_miktar
    kalem_tutar_guncelle(kalem)


def kalemleri_tipe_gore_yeniden_fiyatlandir(kalemler, urunler, db, yeni_tip):
    """Satış/teklif tipi değiştiğinde her kalemin birim/fiyat bilgisini
    yeni tipe göre yeniden ayarlar. Stok kartı silinmiş veya boş satırlar
    atlanır.

    Davranış:
      - 'onerilen_fiyat' ve 'baz_fiyat' yeni tipe göre güncellenir
      - 'fiyat' (yazılan fiyat) SIFIRLANIR — kullanıcı yeniden girsin
      - 'miktar' SIFIRLANIR — farklı tipte birim mantığı (adet vs kg) değiştiği
        için eski miktar yanıltıcı olur; kullanıcı baştan girsin
      - 'tutar' otomatik 0 olur (miktar × fiyat)

    Args:
        kalemler: self.kalemler listesi (in-place güncellenir)
        urunler: self.urunler tuple listesi (stok kartları)
        db: Database örneği
        yeni_tip: "Faturalı" | "Faturasız" | "Stok Düşme Formu"
    """
    # Stok kartlarını id->row sözlüğüne dönüştür (O(n) lookup)
    urun_by_id = {u[0]: u for u in urunler}

    for kalem in kalemler:
        urun_id = kalem.get("urun_id")
        if not urun_id:
            continue  # Boş satır, atla
        u = urun_by_id.get(urun_id)
        if not u:
            continue  # Stok kartı silinmiş, dokunma

        # Tipe göre yeni fiyat ve birim bilgisi
        baz_fiyat, onerilen_fiyat = urun_fiyat_bilgisi(u, db, yeni_tip)
        birim, agirlik, max_agirlik, kg_satis = urun_satis_birim_bilgisi(u, yeni_tip)

        # Ürün/birim meta bilgileri yeni tipe göre
        kalem["birim"] = birim
        kalem["agirlik"] = agirlik
        kalem["max_agirlik"] = max_agirlik
        kalem["kg_satis"] = kg_satis
        kalem["baz_fiyat"] = baz_fiyat
        kalem["onerilen_fiyat"] = onerilen_fiyat

        # Yazılan fiyat ve miktar sıfırlanır: kullanıcı yeni tipe göre baştan girsin
        kalem["fiyat"] = 0
        kalem_miktar_guncelle(kalem, 0)


def kalem_stok_miktari(kalem):
    if kalem.get("kg_satis"):
        return kalem.get("miktar", 0) or kalem.get("adet_miktar", 0) or 0
    return kalem.get("miktar", 0) or 0


def oranli_stok_miktari(miktar, toplam_miktar, toplam_adet):
    miktar = miktar or 0
    toplam_miktar = toplam_miktar or 0
    toplam_adet = toplam_adet or 0
    if miktar <= 0:
        return 0
    if toplam_adet <= 0 or toplam_miktar <= 0:
        return miktar
    if miktar >= toplam_miktar:
        return toplam_adet
    return max(1, round(toplam_adet * miktar / toplam_miktar))


def oranli_kg_miktari(miktar, toplam_miktar, toplam_kg):
    miktar = miktar or 0
    toplam_miktar = toplam_miktar or 0
    toplam_kg = toplam_kg or 0
    if miktar <= 0:
        return 0
    if toplam_kg <= 0 or toplam_miktar <= 0:
        return miktar
    if miktar >= toplam_miktar:
        return toplam_kg
    return toplam_kg * miktar / toplam_miktar


def kalem_kg_metni(kalem):
    if not kalem.get("urun_id"):
        return ""
    if not (kalem.get("miktar", 0) or 0):
        return ""
    if kalem.get("kg_satis"):
        return fmt(kalem_fiyat_miktari(kalem))
    return ""


def kalem_adet_metni(kalem):
    if not kalem.get("urun_id"):
        return ""
    if kalem.get("birim") == "KG" and kalem.get("agirlik") and kalem.get("miktar"):
        return str(kg_to_adet(kalem.get("miktar"), kalem.get("agirlik")))
    return ""


def kg_to_adet_aralik(kg, min_agirlik, max_agirlik):
    """KG'yi aralık mantığıyla adete çevirir.
    Dönüş: (adet, durum, adet_min, adet_max)
    durum: 'kesin' | 'orta' | 'supheli' | 'no_weight'
    """
    if not min_agirlik or min_agirlik <= 0:
        return max(1, round(kg)), 'no_weight', 0, 0
    if not max_agirlik or max_agirlik <= 0:
        max_agirlik = min_agirlik
    if max_agirlik < min_agirlik:
        min_agirlik, max_agirlik = max_agirlik, min_agirlik

    adet_max_olasi = math.ceil(kg / min_agirlik) if min_agirlik > 0 else 1
    adet_min_olasi = math.floor(kg / max_agirlik) if max_agirlik > 0 else 1
    adet_min_olasi = max(1, adet_min_olasi)

    if adet_min_olasi == adet_max_olasi:
        return adet_min_olasi, 'kesin', adet_min_olasi, adet_max_olasi
    elif (adet_max_olasi - adet_min_olasi) == 1:
        # Ortalama ağırlığa göre en yakını seç
        ort = (min_agirlik + max_agirlik) / 2
        adet = max(1, round(kg / ort))
        return adet, 'orta', adet_min_olasi, adet_max_olasi
    else:
        ort = (min_agirlik + max_agirlik) / 2
        adet = max(1, round(kg / ort))
        return adet, 'supheli', adet_min_olasi, adet_max_olasi


def kg_to_adet(kg, birim_agirlik):
    """Eski tek değerli fonksiyon (geriye uyumluluk için)"""
    if not birim_agirlik or birim_agirlik <= 0:
        return max(1, round(kg))
    return max(1, round(kg / birim_agirlik))


def fmt(x, dec=2):
    try:
        s = f"{float(x):,.{dec}f}"
        return s.replace(",", "X").replace(".", ",").replace("X", ".")
    except Exception:
        return str(x)


def parse_num(s):
    if s is None:
        return 0.0
    s = str(s).strip()
    if not s:
        return 0.0
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def satis_tahsilat_toplami(db, belge_no):
    if not belge_no:
        return 0
    row = db.fetch_one("""SELECT COALESCE(SUM(alacak),0)
        FROM cari_hareket WHERE evrak_no=%s AND tip='Tahsilat'""", (belge_no,))
    return row[0] if row else 0


def satis_odeme_metni(odenecek, tahsilat, odeme_durumu="", odeme_sekli=""):
    odenecek = odenecek or 0
    tahsilat = tahsilat or 0
    if odenecek <= 0:
        return "-"
    if tahsilat >= odenecek - 0.01:
        return odeme_sekli or "Tamamlandı"
    if tahsilat > 0:
        ek = f" - {odeme_sekli}" if odeme_sekli else ""
        return f"Kısmi{ek}"
    return odeme_durumu or "Bekliyor"


def parse_evet_hayir(s):
    """EVET/HAYIR/E/H/1/0/True/False -> 1 veya 0"""
    if s is None:
        return 0
    s = str(s).strip().upper()
    if s in ("EVET", "E", "1", "TRUE", "VAR", "YES", "Y"):
        return 1
    return 0


def veritabani_tekil_hatasi(ex):
    """PostgreSQL/uyumluluk katmanindan gelen benzersiz alan hatasini tanir."""
    ad = ex.__class__.__name__.lower()
    metin = str(ex).lower()
    return (
        "uniqueviolation" in ad
        or "integrityerror" in ad
        or "duplicate key" in metin
        or "unique constraint" in metin
        or "already exists" in metin
        or "zaten mevcut" in metin
        or "benzersiz" in metin
    )


def eta_kod_temizle(kod):
    """ETA stok/ana kodlarini karsilastirma icin standart hale getirir."""
    return " ".join(str(kod or "").strip().upper().split())


def eta_kod_sikisik(kod):
    return eta_kod_temizle(kod).replace(" ", "")


def eta_ortak_kod_anahtar(kod):
    return kategori_anahtar(kod).replace(" ", "").upper()


def eta_ortak_kod_mu(kod):
    return eta_ortak_kod_anahtar(kod) in ETA_CINSI_ONCELIKLI_KODLAR


def eta_manuel_kategori(eta_kod):
    return ETA_MANUEL_KATEGORI_HARITASI.get(eta_ortak_kod_anahtar(eta_kod), "")


def eta_cinsi_eslesme_puani(stok_cinsi, *alanlar):
    """ETA stok cinsini ERP stok kodu/adlariyla eslestirmek icin puanlar."""
    hedef = kategori_anahtar(stok_cinsi)
    if not hedef:
        return 0
    hedef_sikisik = hedef.replace(" ", "")
    hedef_token = set(hedef.split())
    en_iyi = 0
    for alan in alanlar:
        aday = kategori_anahtar(alan)
        if not aday:
            continue
        aday_sikisik = aday.replace(" ", "")
        aday_token = set(aday.split())
        if hedef == aday:
            puan = 100
        elif hedef_sikisik and hedef_sikisik == aday_sikisik:
            puan = 98
        elif len(hedef) >= 4 and (hedef in aday or aday in hedef):
            puan = 88
        else:
            benzerlik = SequenceMatcher(None, hedef, aday).ratio() * 82
            ortak = len(hedef_token & aday_token)
            token_puan = (ortak / max(1, len(hedef_token))) * 86
            puan = max(benzerlik, token_puan)
        en_iyi = max(en_iyi, puan)
    return en_iyi


def eta_fis_sirala_anahtari(fis):
    """SF-033667 gibi fisleri metin degil, numara agirlikli siralar."""
    metin = str(fis or "").strip().upper()
    if not metin:
        return (1, "", -1, "")
    sayilar = []
    gecici = ""
    for ch in metin:
        if ch.isdigit():
            gecici += ch
        elif gecici:
            sayilar.append(int(gecici))
            gecici = ""
    if gecici:
        sayilar.append(int(gecici))
    prefix = "".join(ch for ch in metin if not ch.isdigit()).strip()
    return (0, prefix, sayilar[-1] if sayilar else -1, metin)


def hesapla_kdv_tevkifat(ara_toplam, satis_tipi, db, tevkifat_uygulanmasin=False):
    kdv_orani = parse_num(db.ayar_al("kdv_orani", "0.20"))
    esik = parse_num(db.ayar_al("tevkifat_esigi", "12000"))
    pay = parse_num(db.ayar_al("tevkifat_orani_pay", "5"))
    payda = parse_num(db.ayar_al("tevkifat_orani_payda", "10"))
    tev_orani = pay / payda if payda > 0 else 0

    if satis_tipi == "Faturasız":
        return 0, 0, ara_toplam, ara_toplam, 0
    if satis_tipi == "Stok Düşme Formu":
        return 0, 0, ara_toplam, 0, 0

    kdv = ara_toplam * kdv_orani
    genel = ara_toplam + kdv

    # Kullanıcı bu belge için tevkifat uygulanmasın dediyse atla
    if tevkifat_uygulanmasin:
        return kdv, 0, genel, genel, kdv_orani

    if genel > esik:
        tev = kdv * tev_orani
        odenecek = genel - tev
    else:
        tev = 0
        odenecek = genel

    return kdv, tev, genel, odenecek, kdv_orani



PDF_FONT_NAME = "Helvetica"
PDF_FONT_BOLD = "Helvetica-Bold"


def register_pdf_fonts():
    global PDF_FONT_NAME, PDF_FONT_BOLD
    if not PDF_AVAILABLE:
        return
    candidates = [
        (r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\arialbd.ttf", "Arial", "Arial-Bold"),
        (r"C:\Windows\Fonts\tahoma.ttf", r"C:\Windows\Fonts\tahomabd.ttf", "Tahoma", "Tahoma-Bold"),
        (r"C:\Windows\Fonts\verdana.ttf", r"C:\Windows\Fonts\verdanab.ttf", "Verdana", "Verdana-Bold"),
        (r"C:\Windows\Fonts\segoeui.ttf", r"C:\Windows\Fonts\segoeuib.ttf", "SegoeUI", "SegoeUI-Bold"),
        ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
         "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf", "DejaVuSans", "DejaVuSans-Bold"),
    ]
    for normal_path, bold_path, name, bold_name in candidates:
        if os.path.exists(normal_path):
            try:
                pdfmetrics.registerFont(TTFont(name, normal_path))
                if os.path.exists(bold_path):
                    pdfmetrics.registerFont(TTFont(bold_name, bold_path))
                    PDF_FONT_BOLD = bold_name
                else:
                    PDF_FONT_BOLD = name
                PDF_FONT_NAME = name
                return
            except Exception:
                continue


def windows_varsayilan_yazici():
    if sys.platform != "win32":
        raise Exception("Doğrudan yazdırma sadece Windows'ta destekleniyor.")
    winspool = ctypes.WinDLL("winspool.drv")
    winspool.GetDefaultPrinterW.argtypes = [ctypes.c_wchar_p, ctypes.POINTER(ctypes.c_ulong)]
    winspool.GetDefaultPrinterW.restype = wintypes.BOOL
    gereken = ctypes.c_ulong(0)
    winspool.GetDefaultPrinterW(None, ctypes.byref(gereken))
    if gereken.value <= 0:
        raise Exception("Varsayılan yazıcı bulunamadı.")
    buf = ctypes.create_unicode_buffer(gereken.value)
    if not winspool.GetDefaultPrinterW(buf, ctypes.byref(gereken)):
        raise ctypes.WinError()
    return buf.value


def yazici_bypass_kaseti_bul(yazici_adi, db=None):
    """Yazıcının A5 / bypass / manual kasetini bulmaya çalışır.

    Öncelik sırası:
      1. DB'de 'sevk_a5_kaset_kodu' ayarı varsa (sayısal), onu kullan
      2. Yazıcı sürücüsünde 'A5' geçen kaset varsa onu seç
      3. Yazıcı sürücüsünde 'bypass/manual/cok amacli' geçen kaset varsa onu seç
      4. Hiçbiri yoksa DMBIN_MANUAL döner
    """
    DC_BINS = 6
    DC_BINNAMES = 12
    DMBIN_MANUAL = 4

    # 1) Kullanici ayarı override
    if db is not None:
        try:
            ozel = str(db.ayar_al("sevk_a5_kaset_kodu", "") or "").strip()
            if ozel and ozel.isdigit():
                return int(ozel), f"Ayar #{ozel}"
        except Exception:
            pass

    try:
        winspool = ctypes.WinDLL("winspool.drv")
        winspool.DeviceCapabilitiesW.argtypes = [
            ctypes.c_wchar_p, ctypes.c_wchar_p, ctypes.c_uint16,
            ctypes.c_void_p, ctypes.c_void_p]
        winspool.DeviceCapabilitiesW.restype = ctypes.c_int
        adet = winspool.DeviceCapabilitiesW(yazici_adi, None, DC_BINS, None, None)
        if adet <= 0:
            return DMBIN_MANUAL, "Manual/Bypass"
        kodlar = (ctypes.c_ushort * adet)()
        adlar = ctypes.create_unicode_buffer(adet * 24)
        winspool.DeviceCapabilitiesW(yazici_adi, None, DC_BINS,
                                     ctypes.cast(kodlar, ctypes.c_void_p), None)
        winspool.DeviceCapabilitiesW(yazici_adi, None, DC_BINNAMES,
                                     ctypes.cast(adlar, ctypes.c_void_p), None)

        # Tum kasetleri topla
        kasetler = []
        for i in range(adet):
            ad = adlar[i*24:(i+1)*24].rstrip("\x00").strip()
            kod = int(kodlar[i])
            kasetler.append((kod, ad, ad.upper()))

        # 2) Once A5 ara
        a5_anahtarlari = ("A5", "A 5", "A-5")
        for kod, ad, buyuk in kasetler:
            if any(a in buyuk for a in a5_anahtarlari):
                return kod, ad or "A5"

        # 3) Bypass/manual ara
        bypass_anahtarlari = (
            "BYPASS", "BY PASS", "MANUAL", "ELLE", "ÇOK", "COK",
            "MULTI", "MP", "MANUEL", "BESLEME", "AMAÇL", "AMACL"
        )
        for kod, ad, buyuk in kasetler:
            if any(a in buyuk for a in bypass_anahtarlari):
                return kod, ad or "Bypass"

        # 4) Hiçbiri uymuyorsa manual
        return DMBIN_MANUAL, "Manual/Bypass"
    except Exception:
        return DMBIN_MANUAL, "Manual/Bypass"


def sevk_kagidi_dogrudan_yazdir(db, belge_no, tarih, musteri_id, kalemler,
                                parent=None, baslik="SEVK EMRİ FORMU"):
    """A5 sevk formunu PDF üretmeden varsayılan yazıcı bypass kasetine yollar."""
    if sys.platform != "win32":
        messagebox.showerror("Yazdırma", "Doğrudan yazdırma sadece Windows'ta destekleniyor.", parent=parent)
        return False
    try:
        from ctypes import wintypes

        DMPAPER_A5 = 11
        DM_ORIENTATION = 0x00000001
        DM_PAPERSIZE = 0x00000002
        DM_PAPERLENGTH = 0x00000004
        DM_PAPERWIDTH = 0x00000008
        DM_DEFAULTSOURCE = 0x00000200
        DMORIENT_PORTRAIT = 1
        DM_OUT_BUFFER = 2
        DM_IN_BUFFER = 8
        GM_ADVANCED = 2
        TRANSPARENT = 1
        FW_NORMAL = 400
        FW_BOLD = 700
        LOGPIXELSX = 88
        LOGPIXELSY = 90
        HORZRES = 8
        VERTRES = 10
        DT_LEFT = 0x00000000
        DT_CENTER = 0x00000001
        DT_RIGHT = 0x00000002
        DT_VCENTER = 0x00000004
        DT_WORDBREAK = 0x00000010
        DT_SINGLELINE = 0x00000020
        DT_END_ELLIPSIS = 0x00008000

        class DOCINFOW(ctypes.Structure):
            _fields_ = [
                ("cbSize", ctypes.c_int),
                ("lpszDocName", ctypes.c_wchar_p),
                ("lpszOutput", ctypes.c_wchar_p),
                ("lpszDatatype", ctypes.c_wchar_p),
                ("fwType", wintypes.DWORD),
            ]

        class DEVMODEW(ctypes.Structure):
            _fields_ = [
                ("dmDeviceName", ctypes.c_wchar * 32),
                ("dmSpecVersion", wintypes.WORD),
                ("dmDriverVersion", wintypes.WORD),
                ("dmSize", wintypes.WORD),
                ("dmDriverExtra", wintypes.WORD),
                ("dmFields", wintypes.DWORD),
                ("dmOrientation", ctypes.c_short),
                ("dmPaperSize", ctypes.c_short),
                ("dmPaperLength", ctypes.c_short),
                ("dmPaperWidth", ctypes.c_short),
                ("dmScale", ctypes.c_short),
                ("dmCopies", ctypes.c_short),
                ("dmDefaultSource", ctypes.c_short),
                ("dmPrintQuality", ctypes.c_short),
                ("dmColor", ctypes.c_short),
                ("dmDuplex", ctypes.c_short),
                ("dmYResolution", ctypes.c_short),
                ("dmTTOption", ctypes.c_short),
                ("dmCollate", ctypes.c_short),
                ("dmFormName", ctypes.c_wchar * 32),
                ("dmLogPixels", wintypes.WORD),
                ("dmBitsPerPel", wintypes.DWORD),
                ("dmPelsWidth", wintypes.DWORD),
                ("dmPelsHeight", wintypes.DWORD),
                ("dmDisplayFlags", wintypes.DWORD),
                ("dmDisplayFrequency", wintypes.DWORD),
                ("dmICMMethod", wintypes.DWORD),
                ("dmICMIntent", wintypes.DWORD),
                ("dmMediaType", wintypes.DWORD),
                ("dmDitherType", wintypes.DWORD),
                ("dmReserved1", wintypes.DWORD),
                ("dmReserved2", wintypes.DWORD),
                ("dmPanningWidth", wintypes.DWORD),
                ("dmPanningHeight", wintypes.DWORD),
            ]

        class XFORM(ctypes.Structure):
            _fields_ = [
                ("eM11", ctypes.c_float),
                ("eM12", ctypes.c_float),
                ("eM21", ctypes.c_float),
                ("eM22", ctypes.c_float),
                ("eDx", ctypes.c_float),
                ("eDy", ctypes.c_float),
            ]

        winspool = ctypes.WinDLL("winspool.drv")
        gdi32 = ctypes.WinDLL("gdi32")
        user32 = ctypes.WinDLL("user32")
        winspool.OpenPrinterW.argtypes = [ctypes.c_wchar_p, ctypes.POINTER(wintypes.HANDLE), ctypes.c_void_p]
        winspool.OpenPrinterW.restype = wintypes.BOOL
        winspool.ClosePrinter.argtypes = [wintypes.HANDLE]
        winspool.ClosePrinter.restype = wintypes.BOOL
        winspool.DocumentPropertiesW.argtypes = [
            ctypes.c_void_p, wintypes.HANDLE, ctypes.c_wchar_p,
            ctypes.c_void_p, ctypes.c_void_p, wintypes.DWORD]
        winspool.DocumentPropertiesW.restype = ctypes.c_long
        gdi32.CreateDCW.argtypes = [ctypes.c_wchar_p, ctypes.c_wchar_p, ctypes.c_wchar_p, ctypes.c_void_p]
        gdi32.CreateDCW.restype = wintypes.HDC
        gdi32.DeleteDC.argtypes = [wintypes.HDC]
        gdi32.DeleteDC.restype = wintypes.BOOL
        gdi32.StartDocW.argtypes = [wintypes.HDC, ctypes.POINTER(DOCINFOW)]
        gdi32.StartDocW.restype = ctypes.c_int
        gdi32.StartPage.argtypes = [wintypes.HDC]
        gdi32.StartPage.restype = ctypes.c_int
        gdi32.EndPage.argtypes = [wintypes.HDC]
        gdi32.EndPage.restype = ctypes.c_int
        gdi32.EndDoc.argtypes = [wintypes.HDC]
        gdi32.EndDoc.restype = ctypes.c_int
        gdi32.GetDeviceCaps.argtypes = [wintypes.HDC, ctypes.c_int]
        gdi32.GetDeviceCaps.restype = ctypes.c_int
        gdi32.SetGraphicsMode.argtypes = [wintypes.HDC, ctypes.c_int]
        gdi32.SetGraphicsMode.restype = ctypes.c_int
        gdi32.SetWorldTransform.argtypes = [wintypes.HDC, ctypes.POINTER(XFORM)]
        gdi32.SetWorldTransform.restype = wintypes.BOOL
        gdi32.CreateFontW.argtypes = [
            ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
            wintypes.DWORD, wintypes.DWORD, wintypes.DWORD, wintypes.DWORD,
            wintypes.DWORD, wintypes.DWORD, wintypes.DWORD, wintypes.DWORD,
            ctypes.c_wchar_p]
        gdi32.CreateFontW.restype = wintypes.HFONT
        gdi32.SelectObject.argtypes = [wintypes.HDC, wintypes.HGDIOBJ]
        gdi32.SelectObject.restype = wintypes.HGDIOBJ
        gdi32.DeleteObject.argtypes = [wintypes.HGDIOBJ]
        gdi32.DeleteObject.restype = wintypes.BOOL
        user32.DrawTextW.argtypes = [wintypes.HDC, ctypes.c_wchar_p, ctypes.c_int,
                                     ctypes.POINTER(wintypes.RECT), ctypes.c_uint]
        user32.DrawTextW.restype = ctypes.c_int
        gdi32.MoveToEx.argtypes = [wintypes.HDC, ctypes.c_int, ctypes.c_int, ctypes.c_void_p]
        gdi32.MoveToEx.restype = wintypes.BOOL
        gdi32.LineTo.argtypes = [wintypes.HDC, ctypes.c_int, ctypes.c_int]
        gdi32.LineTo.restype = wintypes.BOOL
        gdi32.Rectangle.argtypes = [wintypes.HDC, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int]
        gdi32.Rectangle.restype = wintypes.BOOL
        gdi32.SetBkMode.argtypes = [wintypes.HDC, ctypes.c_int]
        gdi32.SetBkMode.restype = ctypes.c_int
        hprinter = wintypes.HANDLE()
        yazici = windows_varsayilan_yazici()
        kaset_kodu, kaset_adi = yazici_bypass_kaseti_bul(yazici, db=db)
        if not winspool.OpenPrinterW(ctypes.c_wchar_p(yazici), ctypes.byref(hprinter), None):
            raise ctypes.WinError()
        try:
            boyut = winspool.DocumentPropertiesW(None, hprinter, ctypes.c_wchar_p(yazici),
                                                 None, None, 0)
            if boyut <= 0:
                raise Exception("Yazıcı ayarları okunamadı.")
            devmode_buf = ctypes.create_string_buffer(boyut)
            devmode = ctypes.cast(devmode_buf, ctypes.POINTER(DEVMODEW))
            sonuc = winspool.DocumentPropertiesW(None, hprinter, ctypes.c_wchar_p(yazici),
                                                 devmode, None, DM_OUT_BUFFER)
            if sonuc < 0:
                raise Exception("Yazıcı ayarları hazırlanamadı.")
            devmode.contents.dmFields |= (
                DM_PAPERSIZE | DM_PAPERLENGTH | DM_PAPERWIDTH |
                DM_DEFAULTSOURCE | DM_ORIENTATION
            )
            devmode.contents.dmPaperSize = DMPAPER_A5
            devmode.contents.dmPaperLength = 2100  # A5 portrait: 210.0 mm
            devmode.contents.dmPaperWidth = 1480   # A5 portrait: 148.0 mm
            devmode.contents.dmDefaultSource = kaset_kodu
            devmode.contents.dmOrientation = DMORIENT_PORTRAIT
            winspool.DocumentPropertiesW(None, hprinter, ctypes.c_wchar_p(yazici),
                                         devmode, devmode, DM_IN_BUFFER | DM_OUT_BUFFER)
        finally:
            winspool.ClosePrinter(hprinter)

        hdc = gdi32.CreateDCW("WINSPOOL", yazici, None, devmode)
        if not hdc:
            raise ctypes.WinError()

        def px_mm(mm, dpi):
            return int(mm * dpi / 25.4)

        def font(pt, bold=False):
            dpi_y = gdi32.GetDeviceCaps(hdc, LOGPIXELSY)
            return gdi32.CreateFontW(
                -int(pt * dpi_y / 72), 0, 0, 0,
                FW_BOLD if bold else FW_NORMAL,
                0, 0, 0, 0, 0, 0, 0, 0, "Arial")

        def sec_font(hfont):
            return gdi32.SelectObject(hdc, hfont)

        def rect(x1, y1, x2, y2):
            return wintypes.RECT(int(x1), int(y1), int(x2), int(y2))

        def draw(text, x1, y1, x2, y2, hfont, flags=DT_LEFT | DT_WORDBREAK):
            r = rect(x1, y1, x2, y2)
            eski = sec_font(hfont)
            user32.DrawTextW(hdc, str(text or ""), -1, ctypes.byref(r), flags)
            sec_font(eski)

        def line(x1, y1, x2, y2):
            gdi32.MoveToEx(hdc, int(x1), int(y1), None)
            gdi32.LineTo(hdc, int(x2), int(y2))

        m = db.fetch_one("SELECT unvan, yetkili, telefon, adres FROM musteri WHERE id=%s", (musteri_id,))
        unvan, yetkili, tel, adres = (m if m else ("-", "", "", ""))
        firma_unvan = db.ayar_al("firma_unvan", DEFAULT_AYARLAR["firma_unvan"])
        firma_tel = db.ayar_al("firma_telefon", "")
        firma_adres = db.ayar_al("firma_adres", "")

        docinfo = DOCINFOW()
        docinfo.cbSize = ctypes.sizeof(DOCINFOW)
        docinfo.lpszDocName = f"Sevk Kağıdı {belge_no}"
        if gdi32.StartDocW(hdc, ctypes.byref(docinfo)) <= 0:
            raise ctypes.WinError()
        gdi32.StartPage(hdc)
        gdi32.SetBkMode(hdc, TRANSPARENT)

        dpi_x = gdi32.GetDeviceCaps(hdc, LOGPIXELSX)
        dpi_y = gdi32.GetDeviceCaps(hdc, LOGPIXELSY)
        raw_w = gdi32.GetDeviceCaps(hdc, HORZRES)
        raw_h = gdi32.GetDeviceCaps(hdc, VERTRES)
        # HORZRES/VERTRES = yazıcının kullanabileceği piksel sayısı (zaten
        # fiziksel margin'leri çıkarılmış). A5 kasete basıldığında ~140x202mm
        # değerinde gelir. Hiç cap'lemiyoruz, kullanılabilir alanı tam kullan.
        physical_w = raw_w
        physical_h = raw_h
        # Keep the printer in stable A5 portrait mode and rotate our drawing
        # into a landscape layout. Some drivers offset/clamp native landscape
        # output on bypass trays, which clips the left/top side.
        if gdi32.SetGraphicsMode(hdc, GM_ADVANCED) == 0:
            raise ctypes.WinError()
        try:
            olcek = float(str(db.ayar_al("sevk_a5_olcek", "0.78")).replace(",", "."))
        except Exception:
            olcek = 0.78
        olcek = max(0.55, min(1.0, olcek))
        pad_x = (physical_w - (physical_w * olcek)) / 2
        pad_y = (physical_h - (physical_h * olcek)) / 2
        yon = str(db.ayar_al("sevk_a5_donus_yonu", "saat_yonu") or "").lower()
        if yon in ("ters", "sol", "ccw", "counterclockwise"):
            xform = XFORM(0.0, olcek, -olcek, 0.0,
                           float(physical_w - pad_x), float(pad_y))
        else:
            xform = XFORM(0.0, -olcek, olcek, 0.0,
                           float(pad_x), float(physical_h - pad_y))
        if not gdi32.SetWorldTransform(hdc, ctypes.byref(xform)):
            raise ctypes.WinError()
        w = physical_h
        h = physical_w
        ml = px_mm(4, dpi_x)
        mt = px_mm(4, dpi_y)
        mr = w - ml

        f_title = font(10, True)
        f_head = font(7, True)
        f_norm = font(6.6, False)
        f_small = font(5.8, False)

        y = mt
        draw(firma_unvan, ml, y, mr, y + px_mm(6, dpi_y), f_title, DT_CENTER | DT_SINGLELINE | DT_END_ELLIPSIS)
        y += px_mm(6, dpi_y)
        alt = " · ".join(p for p in [firma_adres, f"Tel: {firma_tel}" if firma_tel else ""] if p)
        draw(alt, ml, y, mr, y + px_mm(5, dpi_y), f_small, DT_CENTER | DT_SINGLELINE | DT_END_ELLIPSIS)
        y += px_mm(5, dpi_y)
        draw(baslik, ml, y, mr, y + px_mm(6, dpi_y), f_head, DT_CENTER | DT_SINGLELINE)
        y += px_mm(7, dpi_y)

        draw(f"Belge No: {belge_no}", ml, y, (ml + mr)//2, y + px_mm(5, dpi_y), f_norm, DT_SINGLELINE | DT_END_ELLIPSIS)
        draw(f"Tarih: {tarih}", (ml + mr)//2, y, mr, y + px_mm(5, dpi_y), f_norm, DT_RIGHT | DT_SINGLELINE)
        y += px_mm(6, dpi_y)
        line(ml, y, mr, y)
        y += px_mm(2, dpi_y)

        draw("Müşteri:", ml, y, ml + px_mm(18, dpi_x), y + px_mm(5, dpi_y), f_head)
        draw(unvan or "-", ml + px_mm(19, dpi_x), y, mr, y + px_mm(5, dpi_y), f_norm, DT_SINGLELINE | DT_END_ELLIPSIS)
        y += px_mm(5, dpi_y)
        if yetkili or tel:
            draw(f"Yetkili: {yetkili or '-'}    Tel: {tel or '-'}", ml, y, mr, y + px_mm(5, dpi_y), f_norm, DT_SINGLELINE | DT_END_ELLIPSIS)
            y += px_mm(5, dpi_y)
        if adres:
            draw(f"Adres: {adres}", ml, y, mr, y + px_mm(7, dpi_y), f_small, DT_WORDBREAK | DT_END_ELLIPSIS)
            y += px_mm(7, dpi_y)
        y += px_mm(1, dpi_y)

        row_h = px_mm(5.5, dpi_y)
        headers = ["#", "Kod", "Ürün Adı", "Miktar", "Birim"]
        usable_w = max(1, mr - ml)
        xs = [
            ml,
            ml + int(usable_w * 0.07),
            ml + int(usable_w * 0.25),
            ml + int(usable_w * 0.70),
            ml + int(usable_w * 0.90),
            mr,
        ]
        gdi32.Rectangle(hdc, ml, y, mr, y + row_h)
        for x in xs[1:-1]:
            line(x, y, x, y + row_h)
        for i, bas in enumerate(headers):
            draw(bas, xs[i] + 3, y + 2, xs[i+1] - 3, y + row_h - 2,
                 f_head, DT_CENTER | DT_VCENTER | DT_SINGLELINE)
        y += row_h

        bottom_limit = h - px_mm(24, dpi_y)
        for no, k in enumerate(kalemler, 1):
            if y + row_h > bottom_limit:
                break
            _urun_id, kod, ad, birim, miktar, _fiyat, _tutar = k[:7]
            kg_miktar = k[7] if len(k) > 7 else 0
            # kg=0 ise stoktan tahmin et (min_agirlik/max_agirlik/birim_agirlik)
            if (kg_miktar or 0) <= 0:
                min_ag = k[8] if len(k) > 8 else 0
                max_ag = k[9] if len(k) > 9 else 0
                birim_ag = k[10] if len(k) > 10 else 0
                if (min_ag or 0) > 0 or (max_ag or 0) > 0:
                    ort_ag = ((min_ag or 0) + (max_ag or min_ag or 0)) / 2
                    kg_miktar = (miktar or 0) * ort_ag
                elif (birim_ag or 0) > 0:
                    kg_miktar = (miktar or 0) * birim_ag
            miktar_text = f"{fmt(miktar)} AD / {fmt(kg_miktar)} KG" if kg_miktar else fmt(miktar)
            birim_text = "" if kg_miktar else (birim or "")
            gdi32.Rectangle(hdc, ml, y, mr, y + row_h)
            for x in xs[1:-1]:
                line(x, y, x, y + row_h)
            draw(str(no), xs[0] + 2, y + 2, xs[1] - 2, y + row_h - 2, f_norm, DT_CENTER | DT_VCENTER | DT_SINGLELINE)
            draw(kod or "-", xs[1] + 3, y + 2, xs[2] - 3, y + row_h - 2, f_small, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS)
            draw(ad or "-", xs[2] + 3, y + 2, xs[3] - 3, y + row_h - 2, f_small, DT_LEFT | DT_WORDBREAK | DT_END_ELLIPSIS)
            draw(miktar_text, xs[3] + 3, y + 2, xs[4] - 3, y + row_h - 2, f_small, DT_RIGHT | DT_VCENTER | DT_SINGLELINE)
            draw(birim_text, xs[4] + 3, y + 2, xs[5] - 3, y + row_h - 2, f_small, DT_CENTER | DT_VCENTER | DT_SINGLELINE)
            y += row_h

        y = max(y + px_mm(7, dpi_y), h - px_mm(23, dpi_y))
        orta = (ml + mr) // 2
        draw("Teslim Eden", ml, y, orta - px_mm(4, dpi_x), y + px_mm(5, dpi_y), f_head, DT_CENTER | DT_SINGLELINE)
        draw("Teslim Alan", orta + px_mm(4, dpi_x), y, mr, y + px_mm(5, dpi_y), f_head, DT_CENTER | DT_SINGLELINE)
        y += px_mm(11, dpi_y)
        line(ml + px_mm(8, dpi_x), y, orta - px_mm(12, dpi_x), y)
        line(orta + px_mm(12, dpi_x), y, mr - px_mm(8, dpi_x), y)
        y += px_mm(2, dpi_y)
        draw("İmza", ml, y, orta - px_mm(4, dpi_x), y + px_mm(4, dpi_y), f_small, DT_CENTER | DT_SINGLELINE)
        draw("İmza", orta + px_mm(4, dpi_x), y, mr, y + px_mm(4, dpi_y), f_small, DT_CENTER | DT_SINGLELINE)

        gdi32.EndPage(hdc)
        gdi32.EndDoc(hdc)
        for f in (f_title, f_head, f_norm, f_small):
            gdi32.DeleteObject(f)
        gdi32.DeleteDC(hdc)
        # Tanilama: yazici alanı/dpi/olcek
        kullanilan_mm_w = physical_w * 25.4 / dpi_x
        kullanilan_mm_h = physical_h * 25.4 / dpi_y
        tani_metni = (
            f"Yazıcı: {yazici}\n"
            f"Kaset: {kaset_adi}\n"
            f"Kullanılan alan: {physical_w}x{physical_h} px "
            f"({kullanilan_mm_w:.0f}x{kullanilan_mm_h:.0f} mm)\n"
            f"Ölçek: {olcek}"
        )
        # A5 = 148x210 mm. Yazılabilir alan ~140x202 mm beklenir.
        # Eğer 180mm+ değer geliyorsa yazıcı sürücüsü A4 modunda; bu durum
        # genellikle yazıcının kendi panelinde bypass kaset boyutu yanlış
        # tanımlandığı için olur (Xerox hatası 03-450 gibi).
        uyari = ""
        if kullanilan_mm_w > 180 or kullanilan_mm_h > 240:
            uyari = ("\n\n⚠ DİKKAT: Yazıcı A4 alanı kullandı. "
                     "A5 çıktı için yazıcının panelinden Bypass Kaseti'nde "
                     "kağıt boyutunu 'A5' olarak ayarlamanız gerekir. "
                     "(Xerox: Tools → Tray Settings → Bypass → A5)")
        messagebox.showinfo("Yazdırma",
            f"Sevk kağıdı yazıcıya gönderildi.\n\n{tani_metni}{uyari}",
            parent=parent)
        return True
    except Exception as ex:
        try:
            ctypes.WinDLL("gdi32").DeleteDC(hdc)
        except Exception:
            pass
        messagebox.showerror("Yazdırma Hatası",
            f"Sevk kağıdı doğrudan yazdırılamadı.\n\nHata: {ex}\n\n"
            "Yazıcı sürücüsü bypass kasetini farklı isimle kullanıyor olabilir.",
            parent=parent)
        return False


def stok_hareket_kaydet(db, urun_id, musteri_id=None, evrak_no="", fis_evrak="",
                        aciklama="", giren=0, cikan=0, birim_fiyat=0,
                        tarih=None, kg_miktar=0, tip="Manuel"):
    """Stok kart ekstresine bir hareket ekler."""
    if tarih is None:
        tarih = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    tutar_miktar = kg_miktar if (kg_miktar or 0) > 0 else (giren + cikan)
    tutar = tutar_miktar * birim_fiyat
    db.execute("""
        INSERT INTO stok_hareket (tarih, urun_id, musteri_id, evrak_no, fis_evrak,
            aciklama, giren, cikan, birim_fiyat, tutar, kg_miktar, tip)
        VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
    """, (tarih, urun_id, musteri_id, evrak_no, fis_evrak, aciklama,
          giren, cikan, birim_fiyat, tutar, kg_miktar, tip))


# =====================================================
# KULLANICI GİRİŞİ
# =====================================================
class StokFrame(ttk.Frame):
    def __init__(self, parent, db, app):
        super().__init__(parent)
        self.db = db
        self.app = app
        self.selected_id = None
        self.stok_sirala = ("urun_adi", False)
        self.create_widgets()
        self.refresh_list()

    def create_widgets(self):
        form = ttk.LabelFrame(self, text="Ürün Kartı (F2: Yeni · Ctrl+S: Kaydet · Esc: Temizle)", padding=10)
        form.pack(fill="x", padx=10, pady=5)

        # Satır 1
        ttk.Label(form, text="Ürün Kodu:").grid(row=0, column=0, sticky="w", padx=5, pady=3)
        self.e_kod = ttk.Entry(form, width=18)
        self.e_kod.grid(row=0, column=1, padx=5, pady=3)

        ttk.Label(form, text="Ürün Adı:").grid(row=0, column=2, sticky="w", padx=5, pady=3)
        self.e_ad = ttk.Entry(form, width=35)
        self.e_ad.grid(row=0, column=3, padx=5, pady=3)

        ttk.Label(form, text="Kategori:").grid(row=0, column=4, sticky="w", padx=5, pady=3)
        self.cb_kategori = ttk.Combobox(form, values=KATEGORILER, width=22)
        self.cb_kategori.grid(row=0, column=5, padx=5, pady=3)
        self.cb_kategori.set(KATEGORILER[0])
        self.cb_kategori.bind("<FocusOut>", self._kategori_ekle_eger_yeni)
        self.cb_kategori.bind("<Return>", self._kategori_ekle_eger_yeni)

        # Satır 2
        ttk.Label(form, text="Stok Birimi:").grid(row=1, column=0, sticky="w", padx=5, pady=3)
        self.cb_birim = ttk.Combobox(form, values=BIRIMLER, width=15, state="readonly")
        self.cb_birim.grid(row=1, column=1, padx=5, pady=3)
        self.cb_birim.set("AD")

        ttk.Label(form, text="Min Ağırlık (kg):").grid(row=1, column=2, sticky="w", padx=5, pady=3)
        self.e_min_ag = ttk.Entry(form, width=12)
        self.e_min_ag.grid(row=1, column=3, padx=5, pady=3, sticky="w")

        ttk.Label(form, text="Max Ağırlık (kg):").grid(row=1, column=4, sticky="w", padx=5, pady=3)
        self.e_max_ag = ttk.Entry(form, width=12)
        self.e_max_ag.grid(row=1, column=5, padx=5, pady=3, sticky="w")

        # Satır 3
        ttk.Label(form, text="Mevcut Adet:").grid(row=2, column=0, sticky="w", padx=5, pady=3)
        self.e_miktar = ttk.Entry(form, width=18)
        self.e_miktar.grid(row=2, column=1, padx=5, pady=3)

        ttk.Label(form, text="Liste Fiyatı:").grid(row=2, column=2, sticky="w", padx=5, pady=3)
        self.e_liste = ttk.Entry(form, width=15)
        self.e_liste.grid(row=2, column=3, padx=5, pady=3, sticky="w")
        self.e_liste.bind("<KeyRelease>", lambda e: self.guncelle_6m())

        ttk.Label(form, text="İskonto (0-1):").grid(row=2, column=4, sticky="w", padx=5, pady=3)
        self.e_iskonto = ttk.Entry(form, width=15)
        self.e_iskonto.grid(row=2, column=5, padx=5, pady=3, sticky="w")
        self.e_iskonto.bind("<KeyRelease>", lambda e: self.guncelle_6m())

        # Satır 4
        self.var_alti_m = tk.IntVar()
        ttk.Checkbutton(form, text="6m boy malzemesi (profil, lama, NPI vb.)",
                        variable=self.var_alti_m,
                        command=self.guncelle_6m).grid(row=3, column=0, columnspan=2,
                                                         sticky="w", padx=5, pady=3)

        ttk.Label(form, text="6m Fiyatı:").grid(row=3, column=2, sticky="w", padx=5, pady=3)
        self.lbl_6m = ttk.Label(form, text="-", foreground="blue", font=("Arial", 10, "bold"))
        self.lbl_6m.grid(row=3, column=3, padx=5, pady=3, sticky="w")

        ttk.Label(form, text="ETA Stok Kodu:").grid(row=3, column=4, sticky="w", padx=5, pady=3)
        self.e_eta = ttk.Entry(form, width=15)
        self.e_eta.grid(row=3, column=5, padx=5, pady=3, sticky="w")

        # Satır 5
        ttk.Label(form, text="ETA Ana Kod:").grid(row=4, column=4, sticky="w", padx=5, pady=3)
        self.e_eta_ana = ttk.Entry(form, width=15)
        self.e_eta_ana.grid(row=4, column=5, padx=5, pady=3, sticky="w")
        # Yardım için tooltip benzeri etiket
        self.lbl_eta_ana_yardim = ttk.Label(form,
            text="ℹ ETA'da tek kod kullanıyorsanız (örn: BOYA → Beyaz/Mavi/Kırmızı): bu alana 'BOYA' yazın",
            foreground="darkblue", font=("Arial", 8))
        self.lbl_eta_ana_yardim.grid(row=5, column=1, columnspan=5, sticky="w", padx=5, pady=2)

        # Açıklama satırı (eski 4. satır şimdi 6'ya kaydı)
        ttk.Label(form, text="Açıklama:").grid(row=4, column=0, sticky="w", padx=5, pady=3)
        self.e_aciklama = ttk.Entry(form, width=55)
        self.e_aciklama.grid(row=4, column=1, columnspan=3, padx=5, pady=3, sticky="we")

        btn = ttk.Frame(self)
        btn.pack(fill="x", padx=10, pady=5)
        # Yetki kontrolu: yeni urun ekleme/kaydetme/silme sadece stok_yaz yetkisi olanlarda
        self._yetki_yaz = self.db.yetki_var("stok_yaz")
        self._yetki_sil = self.db.yetki_var("stok_sil")
        self._yetki_fiyat = self.db.yetki_var("stok_fiyat_degistir")

        if self._yetki_yaz:
            ttk.Button(btn, text="Yeni (F2)", command=self.temizle).pack(side="left", padx=3)
            ttk.Button(btn, text="Kaydet (Ctrl+S)", command=self.kaydet).pack(side="left", padx=3)
        if self._yetki_sil:
            ttk.Button(btn, text="Sil", command=self.sil).pack(side="left", padx=3)
        ttk.Button(btn, text="📜 Stok Ekstresi", command=self.ekstre_ac).pack(side="left", padx=3)
        if self._yetki_yaz:
            ttk.Button(btn, text="Excel'den İçe Aktar", command=self.excel_import).pack(side="left", padx=3)
        ttk.Button(btn, text="Excel'e Dışa Aktar", command=self.excel_export).pack(side="left", padx=3)

        # Yazma yetkisi yoksa form alanlarini disable et (goruntuleme modu)
        if not self._yetki_yaz:
            self.after(50, self._form_relock_yap)  # widget'lar create olduktan sonra

        ttk.Label(btn, text="   Ara (F4):").pack(side="left", padx=(15, 3))
        self.e_arama = ttk.Entry(btn, width=22)
        self.e_arama.pack(side="left", padx=3)
        self.e_arama.bind("<KeyRelease>", lambda e: self.refresh_list())

        ttk.Label(btn, text="Kategori:").pack(side="left", padx=(8, 3))
        self.cb_filtre_kat = ttk.Combobox(btn, values=["(Tümü)"] + KATEGORILER, width=20, state="readonly")
        self.cb_filtre_kat.pack(side="left", padx=3)
        self.cb_filtre_kat.set("(Tümü)")
        self.cb_filtre_kat.bind("<<ComboboxSelected>>", lambda e: self.refresh_list())

        ttk.Label(btn, text="Durum:").pack(side="left", padx=(8, 3))
        self.cb_filtre_durum = ttk.Combobox(btn,
            values=["(Tümü)", "Stokta olan", "Sıfır/Eksi", "Düşük (<5)", "Rezervli"],
            width=13, state="readonly")
        self.cb_filtre_durum.pack(side="left", padx=3)
        self.cb_filtre_durum.set("(Tümü)")
        self.cb_filtre_durum.bind("<<ComboboxSelected>>", lambda e: self.refresh_list())

        list_frame = ttk.LabelFrame(self, text="Stok Listesi (çift tık → ekstre)", padding=5)
        list_frame.pack(fill="both", expand=True, padx=10, pady=5)

        cols = ("id", "kod", "ad", "kategori", "birim", "agirlik", "alti_m", "liste",
                "iskonto", "alti_m_fiyat", "fiziki", "rezerv", "satilabilir")
        self.tree = ttk.Treeview(list_frame, columns=cols, show="headings", height=14)
        for col, txt, w, anchor in [
            ("id", "ID", 35, "center"), ("kod", "Kod", 90, "w"),
            ("ad", "Ürün Adı", 230, "w"), ("kategori", "Kategori", 120, "w"),
            ("birim", "Birim", 50, "center"),
            ("agirlik", "Kg/Adet (min-max)", 120, "e"),
            ("alti_m", "6m?", 45, "center"),
            ("liste", "Liste", 80, "e"), ("iskonto", "İsk.", 55, "e"),
            ("alti_m_fiyat", "6m Fiyat", 80, "e"),
            ("fiziki", "Fiziki Adet", 80, "e"), ("rezerv", "Rez.", 55, "e"),
            ("satilabilir", "Satılabilir Adet", 95, "e"),
        ]:
            self.tree.heading(col, text=txt, command=lambda c=col: self.stok_sirala_degistir(c))
            self.tree.column(col, width=w, anchor=anchor)
        self.tree.pack(fill="both", expand=True, side="left")
        sb = ttk.Scrollbar(list_frame, orient="vertical", command=self.tree.yview)
        sb.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.bind("<<TreeviewSelect>>", self.on_select)
        self.tree.bind("<Double-1>", lambda e: self.ekstre_ac())
        self.tree.tag_configure("sifir", background="#FEE2E2", foreground="#7F1D1D")
        self.tree.tag_configure("dusuk", background="#FEF3C7", foreground="#78350F")
        self.tree.tag_configure("rezervli", background="#DBEAFE", foreground="#1E3A8A")
        self.lbl_stok_ozet = ttk.Label(self, text="", anchor="w", foreground="darkblue")
        self.lbl_stok_ozet.pack(fill="x", padx=12, pady=(0, 5))

        # Yönetici için inline edit (Excel benzeri)
        # Sadece admin rolü için aktif; diğer rollerde varsayılan davranış
        try:
            kullanici = self.app.current_user if hasattr(self.app, "current_user") else None
            if kullanici and kullanici.get("rol") == "admin":
                self.inline_editor = InlineStokEditor(self)
                # Yöneticiye özel ipucu
                ipucu = ttk.Label(self,
                    text="💡 Yönetici modu: Filtre → ↓↑ satır seç → Enter/F2 düzenle · "
                         "Tab/→ sonraki sütun · ↓↑ alt-üst satır · Esc iptal · "
                         "Düzenlenebilir: Liste, İskonto, Ağırlık (min-max)",
                    foreground="#7B1FA2", font=("Arial", 9, "italic"))
                ipucu.pack(fill="x", padx=12, pady=(0, 5))
        except Exception:
            pass

    def guncelle_6m(self):
        try:
            if not self.var_alti_m.get():
                self.lbl_6m.config(text="-", foreground="gray")
                return
            liste = parse_num(self.e_liste.get())
            isk = parse_num(self.e_iskonto.get())
            carpan = parse_num(self.db.ayar_al("alti_metre_carpan", "6"))
            self.lbl_6m.config(text=fmt(hesapla_6m_fiyat(liste, isk, carpan), 0),
                              foreground="blue")
        except Exception:
            self.lbl_6m.config(text="-", foreground="gray")

    def kategori_degerleri_yenile(self):
        self.cb_kategori["values"] = KATEGORILER
        self.cb_filtre_kat["values"] = ["(Tümü)"] + KATEGORILER

    def _kategori_ekle_eger_yeni(self, event=None):
        """Kullanıcı combobox'a yeni bir kategori yazdıysa otomatik ekle."""
        yeni = (self.cb_kategori.get() or "").strip()
        if not yeni:
            return
        # kategori_eslestir mevcut bir kategoriye eşliyorsa onu kullan,
        # yoksa ekle (ekle=True parametresiyle)
        sonuc = kategori_eslestir(yeni, ekle=True, db=self.db)
        if sonuc != yeni:
            # Eşleşen mevcut kategoriye normalize edildi
            self.cb_kategori.set(sonuc)
        # Combobox listelerini güncelle (yeni eklendiyse)
        self.kategori_degerleri_yenile()
        # İskonto sayfası da güncellensin
        try:
            if hasattr(self.app, "iskonto_frame"):
                self.app.iskonto_frame.cb_kategori["values"] = KATEGORILER
        except Exception:
            pass

    def temizle(self):
        self.selected_id = None
        # Readonly modda bile programatik temizleme calismaliyiz
        self._form_unlock_yap()
        for e in [self.e_kod, self.e_ad, self.e_min_ag, self.e_max_ag, self.e_miktar,
                  self.e_liste, self.e_iskonto, self.e_aciklama, self.e_eta,
                  self.e_eta_ana]:
            e.delete(0, tk.END)
        self.cb_kategori.set(KATEGORILER[0])
        self.cb_birim.set("AD")
        self.var_alti_m.set(0)
        self.lbl_6m.config(text="-", foreground="gray")
        self._form_relock_yap()
        try:
            if getattr(self, "_yetki_yaz", True):
                self.e_kod.focus_set()
        except Exception:
            pass

    def _form_unlock_yap(self):
        """Yetki yoksa bile programatik doldurma/temizleme icin gecici unlock."""
        for widget_adi in ("e_kod", "e_ad", "e_min_ag", "e_max_ag", "e_miktar",
                           "e_liste", "e_iskonto", "e_aciklama", "e_eta", "e_eta_ana"):
            w = getattr(self, widget_adi, None)
            if w is not None:
                try:
                    w.config(state="normal")
                except Exception:
                    pass

    def _form_relock_yap(self):
        """Eger yazma yetkisi yoksa formu tekrar readonly yap."""
        if getattr(self, "_yetki_yaz", True):
            return  # yetki var, kilitlemeye gerek yok
        for widget_adi in ("e_kod", "e_ad", "e_min_ag", "e_max_ag", "e_miktar",
                           "e_liste", "e_iskonto", "e_aciklama", "e_eta", "e_eta_ana"):
            w = getattr(self, widget_adi, None)
            if w is not None:
                try:
                    w.config(state="readonly")
                except Exception:
                    pass
        # Combobox'lari da readonly yap
        for cb_adi in ("cb_kategori", "cb_birim"):
            cb = getattr(self, cb_adi, None)
            if cb is not None:
                try:
                    cb.config(state="readonly")
                except Exception:
                    pass

    def kaydet(self):
        # Yetki kontrolu (savunmaci - buton zaten gizli olmali)
        if not self.db.yetki_var("stok_yaz"):
            messagebox.showwarning("Yetkisiz İşlem",
                "Stok kalemi ekleme/düzenleme yetkiniz yok.\n"
                "Bu işlemi sadece yöneticiler yapabilir.")
            return
        kod = self.e_kod.get().strip()
        ad = self.e_ad.get().strip()
        if not kod or not ad:
            messagebox.showwarning("Uyarı", "Ürün kodu ve adı zorunludur!")
            return
        try:
            min_ag = parse_num(self.e_min_ag.get())
            max_ag = parse_num(self.e_max_ag.get())
            if max_ag == 0:
                max_ag = min_ag
            # Geriye uyumluluk için birim_agirlik = ortalama
            ort_ag = (min_ag + max_ag) / 2 if (min_ag and max_ag) else min_ag
            kategori = kategori_eslestir(self.cb_kategori.get())
            params = (
                kod, ad, kategori, "AD",
                ort_ag, min_ag, max_ag,
                parse_num(self.e_liste.get()), parse_num(self.e_iskonto.get()),
                parse_num(self.e_miktar.get()), self.e_aciklama.get(),
                self.var_alti_m.get(),
                self.e_eta.get().strip() or None,
                self.e_eta_ana.get().strip().upper() or None,
            )
            if self.selected_id:
                self.db.execute("""UPDATE stok SET urun_kodu=%s, urun_adi=%s, kategori=%s, birim=%s,
                    birim_agirlik=%s, min_agirlik=%s, max_agirlik=%s,
                    liste_fiyati=%s, iskonto=%s, miktar=%s, aciklama=%s,
                    alti_metre=%s, eta_stok_kodu=%s, eta_ana_kod=%s WHERE id=%s""",
                    params + (self.selected_id,))
                messagebox.showinfo("Başarılı", "Ürün güncellendi.")
            else:
                self.db.execute("""INSERT INTO stok (urun_kodu, urun_adi, kategori, birim,
                    birim_agirlik, min_agirlik, max_agirlik, liste_fiyati, iskonto,
                    miktar, aciklama, alti_metre, eta_stok_kodu, eta_ana_kod)
                    VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)""", params)
                messagebox.showinfo("Başarılı", "Ürün eklendi.")
            self.temizle()
            self.refresh_list()
            try:
                self.app.refresh_all()
            except Exception:
                pass
        except Exception as ex:
            if veritabani_tekil_hatasi(ex):
                messagebox.showerror("Hata", "Bu ürün kodu zaten mevcut!")
            else:
                messagebox.showerror("Hata", f"Kayıt hatası: {ex}")

    def sil(self):
        # Yetki kontrolu
        if not self.db.yetki_var("stok_sil"):
            messagebox.showwarning("Yetkisiz İşlem",
                "Stok kalemi silme yetkiniz yok.\n"
                "Bu işlemi sadece yöneticiler yapabilir.")
            return
        if not self.selected_id:
            messagebox.showwarning("Uyarı", "Önce listeden ürün seçin!")
            return
        if messagebox.askyesno("Onay", "Ürünü silmek istediğinizden emin misiniz?"):
            self.db.execute("DELETE FROM stok WHERE id=%s", (self.selected_id,))
            self.temizle()
            self.refresh_list()
            try:
                self.app.refresh_all()
            except Exception:
                pass

    def _form_alanlarini_kilitle(self):
        """Geriye uyumluluk icin - artik _form_relock_yap kullaniliyor."""
        self._form_relock_yap()

    def ekstre_ac(self):
        if not self.selected_id:
            messagebox.showwarning("Uyarı", "Önce listeden ürün seçin!")
            return
        StokEkstreWindow(self, self.db, self.selected_id)

    def on_select(self, event):
        sel = self.tree.selection()
        if not sel:
            return
        v = self.tree.item(sel[0])["values"]
        self.selected_id = v[0]
        row = self.db.fetch_one("""SELECT id, urun_kodu, urun_adi, kategori, birim,
            birim_agirlik, min_agirlik, max_agirlik, liste_fiyati, iskonto,
            miktar, rezerv, aciklama, alti_metre, eta_stok_kodu, eta_ana_kod
            FROM stok WHERE id=%s""", (self.selected_id,))
        if not row:
            return
        self.temizle()  # zaten unlock/relock yapiyor
        self.selected_id = row[0]
        # Readonly modda bile programatik doldurma icin gecici unlock
        self._form_unlock_yap()
        self.e_kod.insert(0, row[1])
        self.e_ad.insert(0, row[2])
        self.cb_kategori.set(kategori_eslestir(row[3]))
        self.cb_birim.set("AD")
        # min/max ağırlık öncelikli; yoksa birim_ağırlık'tan al
        min_ag = row[6] if row[6] else (row[5] or 0)
        max_ag = row[7] if row[7] else (row[5] or 0)
        self.e_min_ag.insert(0, fmt(min_ag, 3) if min_ag else "")
        self.e_max_ag.insert(0, fmt(max_ag, 3) if max_ag else "")
        self.e_liste.insert(0, fmt(row[8] or 0))
        self.e_iskonto.insert(0, fmt(row[9] or 0, 2))
        self.e_miktar.insert(0, fmt(row[10] or 0))
        self.e_aciklama.insert(0, row[12] or "")
        self.var_alti_m.set(row[13] or 0)
        self.e_eta.insert(0, row[14] or "")
        self.e_eta_ana.insert(0, row[15] or "")
        self.guncelle_6m()
        self._form_relock_yap()

    def stok_sirala_sql(self, col):
        return {
            "id": "id",
            "kod": "urun_kodu",
            "ad": "urun_adi",
            "kategori": "kategori",
            "birim": "birim",
            "agirlik": "min_agirlik",
            "alti_m": "alti_metre",
            "liste": "liste_fiyati",
            "iskonto": "iskonto",
            "alti_m_fiyat": "liste_fiyati",
            "fiziki": "miktar",
            "rezerv": "rezerv",
            "satilabilir": "(miktar - rezerv)",
        }.get(col, "urun_adi")

    def stok_sirala_degistir(self, col):
        sql = self.stok_sirala_sql(col)
        aktif_sql, desc = self.stok_sirala
        self.stok_sirala = (sql, not desc if aktif_sql == sql else False)
        self.refresh_list()

    def refresh_list(self):
        for r in self.tree.get_children():
            self.tree.delete(r)
        q = """SELECT id, urun_kodu, urun_adi, kategori, birim,
               min_agirlik, max_agirlik, liste_fiyati, iskonto,
               miktar, rezerv, alti_metre FROM stok WHERE 1=1"""
        params = []
        arama = self.e_arama.get().strip()
        if arama:
            q += """ AND (urun_kodu ILIKE %s OR urun_adi ILIKE %s OR eta_stok_kodu ILIKE %s
                     OR eta_ana_kod ILIKE %s OR kategori ILIKE %s)"""
            params += [f"%{arama}%", f"%{arama}%", f"%{arama}%", f"%{arama}%", f"%{arama}%"]
        kat = self.cb_filtre_kat.get()
        if kat and kat != "(Tümü)":
            placeholders, kat_degerleri = kategori_in_sorgu(self.db, kat)
            q += f" AND kategori IN ({placeholders})"
            params.extend(kat_degerleri)
        durum = self.cb_filtre_durum.get()
        if durum == "Stokta olan":
            q += " AND (miktar - rezerv) > 0"
        elif durum == "Sıfır/Eksi":
            q += " AND (miktar - rezerv) <= 0"
        elif durum == "Düşük (<5)":
            q += " AND (miktar - rezerv) > 0 AND (miktar - rezerv) < 5"
        elif durum == "Rezervli":
            q += " AND rezerv > 0"
        sirala_sql, desc = self.stok_sirala
        q += f" ORDER BY {sirala_sql} {'DESC' if desc else 'ASC'}, urun_adi"
        carpan = parse_num(self.db.ayar_al("alti_metre_carpan", "6"))
        say = toplam_fiziki = toplam_rezerv = toplam_satilabilir = 0
        for row in self.db.fetch_all(q, tuple(params)):
            id_, kod, ad, kategori, birim, min_a, max_a, liste, isk, fiziki, rezerv, alti_m = row
            satilabilir = (fiziki or 0) - (rezerv or 0)
            say += 1
            toplam_fiziki += fiziki or 0
            toplam_rezerv += rezerv or 0
            toplam_satilabilir += satilabilir
            min_a = min_a or 0
            max_a = max_a or min_a
            if min_a == max_a:
                ag_str = fmt(min_a, 3) if min_a else "-"
            else:
                ag_str = f"{fmt(min_a, 2)} - {fmt(max_a, 2)}"
            alti_str = "✓" if alti_m else "-"
            alti_fiyat = fmt(hesapla_6m_fiyat(liste or 0, isk or 0, carpan), 0) if alti_m else "-"
            tag = ""
            if satilabilir <= 0:
                tag = "sifir"
            elif satilabilir < 5:
                tag = "dusuk"
            elif (rezerv or 0) > 0:
                tag = "rezervli"
            self.tree.insert("", "end", values=(
                id_, kod, ad, kategori or "", "AD",
                ag_str, alti_str, fmt(liste or 0), fmt(isk or 0, 2),
                alti_fiyat, fmt(fiziki or 0), fmt(rezerv or 0), fmt(satilabilir)
            ), tags=(tag,))
        self.lbl_stok_ozet.config(
            text=f"Kayıt: {say}  |  Fiziki adet: {fmt(toplam_fiziki, 0)}  |  Rezerv: {fmt(toplam_rezerv, 0)}  |  Satılabilir: {fmt(toplam_satilabilir, 0)}")

    def excel_import(self):
        if not EXCEL_AVAILABLE:
            messagebox.showerror("Hata", "openpyxl kurulu değil.")
            return
        path = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xls")])
        if not path:
            return
        try:
            wb = openpyxl.load_workbook(path, data_only=True)
            ws = wb.active
            eklenen = guncellenen = atlanan = 0
            # Yeni format: KOD | AD | KATEGORI | BIRIM | MIN_AGIRLIK | MAX_AGIRLIK |
            #              LISTE | ISKONTO | MIKTAR | ALTI_M | ETA_KOD
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row or not row[0]:
                    continue
                try:
                    kod = str(row[0]).strip()
                    ad = str(row[1]).strip() if len(row) > 1 and row[1] else kod
                    kategori = str(row[2]).strip() if len(row) > 2 and row[2] else KATEGORILER[0]
                    kategori = kategori_eslestir(kategori, ekle=True, db=self.db)
                    birim = "AD"
                    min_ag = float(row[4] or 0) if len(row) > 4 else 0
                    max_ag = float(row[5] or 0) if len(row) > 5 else 0
                    if max_ag == 0:
                        max_ag = min_ag
                    liste = float(row[6] or 0) if len(row) > 6 else 0
                    iskonto = float(row[7] or 0) if len(row) > 7 else 0
                    miktar = float(row[8] or 0) if len(row) > 8 else 0
                    alti_m = parse_evet_hayir(row[9]) if len(row) > 9 else 0
                    eta_kod = (str(row[10]).strip() if len(row) > 10 and row[10] else None)

                    ort_ag = (min_ag + max_ag) / 2 if (min_ag and max_ag) else min_ag

                    mevcut = self.db.fetch_one("SELECT id FROM stok WHERE urun_kodu=%s", (kod,))
                    if mevcut:
                        self.db.execute("""UPDATE stok SET urun_adi=%s, kategori=%s, birim=%s,
                            birim_agirlik=%s, min_agirlik=%s, max_agirlik=%s,
                            liste_fiyati=%s, iskonto=%s, miktar=%s, alti_metre=%s, eta_stok_kodu=%s
                            WHERE urun_kodu=%s""",
                            (ad, kategori, birim, ort_ag, min_ag, max_ag,
                             liste, iskonto, miktar, alti_m, eta_kod, kod))
                        guncellenen += 1
                    else:
                        self.db.execute("""INSERT INTO stok (urun_kodu, urun_adi, kategori, birim,
                            birim_agirlik, min_agirlik, max_agirlik, liste_fiyati, iskonto,
                            miktar, alti_metre, eta_stok_kodu)
                            VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)""",
                            (kod, ad, kategori, birim, ort_ag, min_ag, max_ag,
                             liste, iskonto, miktar, alti_m, eta_kod))
                        eklenen += 1
                except Exception as ex:
                    print(f"Atlanan satır: {ex}")
                    atlanan += 1
            messagebox.showinfo("İçe Aktarım Tamamlandı",
                f"Eklenen: {eklenen}\nGüncellenen: {guncellenen}\nAtlanan: {atlanan}\n\n"
                f"Sütun sırası:\n"
                f"KOD | AD | KATEGORI | BIRIM(AD olarak saklanır) | MIN_AGIRLIK | MAX_AGIRLIK |\n"
                f"LISTE | ISKONTO | MIKTAR | ALTI_M (EVET/HAYIR) | ETA_KOD")
            self.refresh_list()
            try:
                self.app.refresh_all()
            except Exception:
                pass
        except Exception as e:
            messagebox.showerror("Hata", f"Dosya okunamadı: {e}")

    def excel_export(self):
        if not EXCEL_AVAILABLE:
            messagebox.showerror("Hata", "openpyxl kurulu değil.")
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                             filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Stok"
        ws.append(["KOD", "AD", "KATEGORI", "BIRIM", "MIN_AGIRLIK", "MAX_AGIRLIK",
                   "LISTE", "ISKONTO", "MIKTAR", "ALTI_M", "ETA_KOD",
                   "6M_FIYAT", "FIZIKI", "REZERV", "SATILABILIR"])
        carpan = parse_num(self.db.ayar_al("alti_metre_carpan", "6"))
        for row in self.db.fetch_all("""SELECT urun_kodu, urun_adi, kategori, birim,
                min_agirlik, max_agirlik, liste_fiyati, iskonto, miktar,
                alti_metre, eta_stok_kodu, rezerv FROM stok ORDER BY urun_adi"""):
            kod, ad, kat, birim, min_a, max_a, liste, isk, mk, alti_m, eta_k, rez = row
            alti = hesapla_6m_fiyat(liste or 0, isk or 0, carpan) if alti_m else 0
            satilabilir = (mk or 0) - (rez or 0)
            ws.append([kod, ad, kat, birim, min_a or 0, max_a or 0, liste, isk, mk,
                       "EVET" if alti_m else "HAYIR", eta_k or "",
                       alti, mk, rez, satilabilir])
        wb.save(path)
        messagebox.showinfo("Başarılı", f"Stok listesi kaydedildi:\n{path}")


# =====================================================
# INLINE STOK EDITOR (Excel-tarzı hücre düzenleme)
# Sadece yönetici (admin) kullanabilir.
# =====================================================
class InlineStokEditor:
    """StokFrame'in tree'sinde Excel-tarzı klavye akışıyla hücre düzenleme.
    Sadece yönetici (admin) için aktif. Çift tık ekstre açma davranışı korunur.

    Klavye akışı (A seçeneği):
    - ↓↑ : satır seç
    - Enter veya F2 : seçili satırın ilk düzenlenebilir hücresinde edit aç
    - Tab veya → : sonraki düzenlenebilir sütuna geç
    - Shift+Tab veya ← : önceki sütuna
    - ↑↓ (edit modundayken) : alt/üst satırda AYNI sütunda edit aç
    - Enter (edit modundayken) : kaydet ve ALT satıra geç (Excel mantığı)
    - Esc : kaydetmeden çık
    - F (büyük) : Filtre kutusuna odak ver

    Filtre kutusunda Enter → otomatik ilk satıra odak ver (akış için).
    """

    DUZENLENEBILIR = ["liste", "iskonto", "agirlik"]

    def __init__(self, stok_frame):
        self.owner = stok_frame
        self.tree = stok_frame.tree
        self.db = stok_frame.db
        self.entry = None
        self.aktif_iid = None
        self.aktif_col = None

        # Tree olayları
        # Çift tık → ekstre (mevcut, dokunmuyoruz)
        # Tek tık → satır seç + (yönetici ise) hücreye direkt edit aç (mevcut davranışı koruyalım)
        self.tree.bind("<Button-1>", self._tek_tik, add="+")
        self.tree.bind("<Return>", self._enter_basildi, add="+")
        self.tree.bind("<F2>", self._enter_basildi, add="+")

        # Filtre kutusunda Enter → ilk satıra odak ver
        try:
            if hasattr(stok_frame, "e_arama"):
                stok_frame.e_arama.bind("<Return>", self._filtre_enter, add="+")
        except Exception:
            pass

    def _yetkili_mi(self):
        """Inline (hizli) duzenleme editoru icin yetki.
        Fiyat ve iskonto degistirme yetkisi olan kullanicilar (admin/yonetici)."""
        try:
            db = self.owner.db
            return db.yetki_var("stok_fiyat_degistir") or db.yetki_var("stok_iskonto_degistir")
        except Exception:
            return False

    # ============ TIKLAMA AKIŞLARI ============

    def _tek_tik(self, event):
        if not self._yetkili_mi():
            return
        region = self.tree.identify_region(event.x, event.y)
        if region != "cell":
            return
        col_id = self.tree.identify_column(event.x)
        row_id = self.tree.identify_row(event.y)
        if not row_id:
            return
        try:
            col_idx = int(col_id.replace("#", "")) - 1
        except Exception:
            return
        cols = self.tree["columns"]
        if col_idx < 0 or col_idx >= len(cols):
            return
        col_name = cols[col_idx]
        if col_name not in self.DUZENLENEBILIR:
            return
        secili = self.tree.selection()
        if row_id not in secili:
            return
        self._editor_ac(row_id, col_name)
        return "break"

    def _enter_basildi(self, event):
        """Tree üzerinde Enter veya F2: seçili satırın ilk düzenlenebilir hücresinde edit aç."""
        if not self._yetkili_mi():
            return
        if self.entry is not None:
            return  # Zaten açık
        sel = self.tree.selection()
        if not sel:
            return
        self._editor_ac(sel[0], self.DUZENLENEBILIR[0])  # 'liste'
        return "break"

    def _filtre_enter(self, event):
        """Filtre kutusunda Enter: filtre uygulansın ve ilk satıra odak ver."""
        try:
            self.owner.refresh_list()
        except Exception:
            pass
        try:
            cocuklar = self.tree.get_children()
            if cocuklar:
                self.tree.focus_set()
                self.tree.selection_set(cocuklar[0])
                self.tree.focus(cocuklar[0])
                self.tree.see(cocuklar[0])
        except Exception:
            pass
        return "break"

    # ============ EDITOR ============

    def _editor_ac(self, row_id, col_name):
        if self.entry is not None:
            self._editor_kapat(kaydet=True)

        self.aktif_iid = row_id
        self.aktif_col = col_name

        bbox = self.tree.bbox(row_id, col_name)
        if not bbox:
            self.tree.see(row_id)
            self.tree.update_idletasks()
            bbox = self.tree.bbox(row_id, col_name)
            if not bbox:
                return
        x, y, w, h = bbox

        stok_id = self._stok_id_al(row_id)
        if not stok_id:
            return
        mevcut = self._db_deger_al(stok_id, col_name)

        self.entry = tk.Entry(self.tree, font=("Segoe UI", 10),
                               relief="solid", borderwidth=2,
                               highlightthickness=0,
                               background="#FFFDE7")
        try:
            self.entry.configure(highlightbackground="#1F6F78", highlightcolor="#1F6F78")
        except Exception:
            pass
        self.entry.place(x=x, y=y, width=max(w, 100), height=h)
        self.entry.insert(0, mevcut)
        self.entry.select_range(0, tk.END)
        self.entry.focus_set()

        # Klavye olayları
        self.entry.bind("<Tab>", lambda e: self._sutun_kaydir(+1))
        self.entry.bind("<Shift-Tab>", lambda e: self._sutun_kaydir(-1))
        self.entry.bind("<Right>", self._sag_basildi)
        self.entry.bind("<Left>", self._sol_basildi)
        self.entry.bind("<Down>", lambda e: self._satir_kaydir(+1))
        self.entry.bind("<Up>", lambda e: self._satir_kaydir(-1))
        self.entry.bind("<Return>", lambda e: self._satir_kaydir(+1, ilk_sutun=False))
        self.entry.bind("<Escape>", self._iptal)
        # FocusOut KALDIRILDI - kalıcı edit modu için odak değişimi normal,
        # kaydet sadece açık klavye komutuyla olsun

    def _sag_basildi(self, event):
        """→ ok: cursor sondaysa sonraki sütuna, değilse normal davranış."""
        try:
            cursor_pos = self.entry.index(tk.INSERT)
            metin_uz = len(self.entry.get())
            if cursor_pos >= metin_uz:
                return self._sutun_kaydir(+1)
        except Exception:
            pass
        # Normal cursor hareketi
        return None

    def _sol_basildi(self, event):
        try:
            cursor_pos = self.entry.index(tk.INSERT)
            if cursor_pos <= 0:
                return self._sutun_kaydir(-1)
        except Exception:
            pass
        return None

    # ============ DB ============

    def _stok_id_al(self, row_id):
        try:
            v = self.tree.item(row_id, "values")
            return int(v[0])
        except Exception:
            return None

    def _db_deger_al(self, stok_id, col_name):
        if col_name == "liste":
            r = self.db.fetch_one("SELECT liste_fiyati FROM stok WHERE id=%s", (stok_id,))
            return fmt(r[0] or 0) if r else ""
        elif col_name == "iskonto":
            r = self.db.fetch_one("SELECT iskonto FROM stok WHERE id=%s", (stok_id,))
            return fmt(r[0] or 0, 2) if r else ""
        elif col_name == "agirlik":
            r = self.db.fetch_one("SELECT min_agirlik, max_agirlik FROM stok WHERE id=%s", (stok_id,))
            if not r:
                return ""
            min_a, max_a = r
            if (min_a or 0) > 0 and (max_a or 0) > 0:
                if abs((min_a or 0) - (max_a or 0)) < 0.0001:
                    return fmt(min_a, 3)
                return f"{fmt(min_a, 3)}-{fmt(max_a, 3)}"
            elif (min_a or 0) > 0:
                return fmt(min_a, 3)
            return ""
        return ""

    def _db_kaydet(self, stok_id, col_name, deger):
        if col_name == "liste":
            yeni = parse_num(deger)
            if yeni < 0:
                raise ValueError("Liste fiyatı negatif olamaz")
            self.db.execute("UPDATE stok SET liste_fiyati=%s WHERE id=%s", (yeni, stok_id))
        elif col_name == "iskonto":
            yeni = parse_num(deger)
            if yeni < 0 or yeni > 1:
                raise ValueError("İskonto 0 ile 1 arasında olmalı")
            self.db.execute("UPDATE stok SET iskonto=%s WHERE id=%s", (yeni, stok_id))
        elif col_name == "agirlik":
            if not deger:
                self.db.execute("UPDATE stok SET min_agirlik=0, max_agirlik=0, birim_agirlik=0 WHERE id=%s",
                                (stok_id,))
                return
            if "-" in deger:
                parcalar = deger.split("-", 1)
                min_a = parse_num(parcalar[0])
                max_a = parse_num(parcalar[1])
            else:
                min_a = max_a = parse_num(deger)
            if min_a < 0 or max_a < 0:
                raise ValueError("Ağırlık negatif olamaz")
            if max_a < min_a:
                min_a, max_a = max_a, min_a
            ort = (min_a + max_a) / 2 if min_a and max_a else min_a
            self.db.execute("""UPDATE stok SET min_agirlik=%s, max_agirlik=%s, birim_agirlik=%s
                WHERE id=%s""", (min_a, max_a, ort, stok_id))

    # ============ KAPATMA / GEÇİŞ ============

    def _editor_kapat(self, kaydet=True, refresh=True):
        if self.entry is None:
            return True  # zaten kapalı
        kaydedildi = True
        guncellenecek_iid = None
        guncellenecek_col = None
        if kaydet:
            try:
                deger = self.entry.get().strip()
                stok_id = self._stok_id_al(self.aktif_iid)
                if stok_id:
                    self._db_kaydet(stok_id, self.aktif_col, deger)
                    guncellenecek_iid = self.aktif_iid
                    guncellenecek_col = self.aktif_col
            except Exception as ex:
                messagebox.showwarning("Geçersiz Değer",
                    f"Kaydedilemedi: {ex}\nLütfen düzeltin veya Esc ile iptal edin.")
                # Edit açık kalsın, kullanıcı düzeltsin
                try:
                    self.entry.focus_set()
                    self.entry.select_range(0, tk.END)
                except Exception:
                    pass
                return False

        try:
            self.entry.destroy()
        except Exception:
            pass
        self.entry = None
        eski_iid = self.aktif_iid
        self.aktif_iid = None
        self.aktif_col = None

        # Sadece güncellenen hücreyi yenile (tüm tabloyu yeniden çizmiyoruz,
        # böylece filtre/scroll/seçim kaybolmaz)
        if guncellenecek_iid:
            try:
                self._hucre_yenile(guncellenecek_iid, guncellenecek_col)
            except Exception:
                pass

        if refresh:
            try:
                self.owner.refresh_list()
                # Seçimi koru
                if eski_iid:
                    try:
                        cocuklar = self.tree.get_children()
                        if eski_iid in cocuklar:
                            self.tree.selection_set(eski_iid)
                            self.tree.focus(eski_iid)
                            self.tree.see(eski_iid)
                    except Exception:
                        pass
            except Exception:
                pass
        return kaydedildi

    def _hucre_yenile(self, row_iid, col_name):
        """Sadece belirtilen hücreyi yenile (tüm tablo refresh'i tetiklemeden)."""
        try:
            stok_id = self._stok_id_al(row_iid)
            if not stok_id:
                return
            yeni_deger = self._db_deger_al(stok_id, col_name)
            # Mevcut değerleri al
            mevcut = list(self.tree.item(row_iid, "values"))
            # Sütun indexini bul
            try:
                col_idx = self.tree["columns"].index(col_name)
            except ValueError:
                return
            if col_idx < len(mevcut):
                mevcut[col_idx] = yeni_deger
                # Tag'leri koru
                eski_tags = self.tree.item(row_iid, "tags")
                self.tree.item(row_iid, values=tuple(mevcut), tags=eski_tags)
        except Exception:
            pass

    def _sutun_kaydir(self, yon):
        """Sonraki/önceki düzenlenebilir sütuna geç (aynı satırda)."""
        if self.entry is None:
            return "break"
        cur_iid = self.aktif_iid
        cur_col = self.aktif_col
        try:
            cur_pos = self.DUZENLENEBILIR.index(cur_col)
        except ValueError:
            return "break"
        yeni_pos = cur_pos + yon
        if yeni_pos < 0 or yeni_pos >= len(self.DUZENLENEBILIR):
            return "break"
        siradaki_col = self.DUZENLENEBILIR[yeni_pos]
        if not self._editor_kapat(kaydet=True, refresh=False):
            return "break"
        try:
            self.tree.after_idle(lambda: self._editor_ac(cur_iid, siradaki_col))
        except Exception:
            pass
        return "break"

    def _satir_kaydir(self, yon, ilk_sutun=False):
        """Alt/üst satıra geç (aynı sütunda kal).
        ilk_sutun=True: ilk düzenlenebilir sütundan (liste) başla (Enter için).
        ilk_sutun=False: mevcut sütunda kal (↓↑ için)."""
        if self.entry is None:
            return "break"
        cur_col = self.aktif_col if not ilk_sutun else self.DUZENLENEBILIR[0]
        cur_iid = self.aktif_iid

        # Sonraki/önceki satırı bul
        cocuklar = self.tree.get_children()
        try:
            idx = cocuklar.index(cur_iid)
        except ValueError:
            return "break"
        yeni_idx = idx + yon
        if yeni_idx < 0 or yeni_idx >= len(cocuklar):
            return "break"  # sınır
        yeni_iid = cocuklar[yeni_idx]

        if not self._editor_kapat(kaydet=True, refresh=False):
            return "break"

        try:
            self.tree.selection_set(yeni_iid)
            self.tree.focus(yeni_iid)
            self.tree.see(yeni_iid)
            self.tree.after_idle(lambda: self._editor_ac(yeni_iid, cur_col))
        except Exception:
            pass
        return "break"

    def _iptal(self, event):
        self._editor_kapat(kaydet=False)
        return "break"


# Stok Kart Ekstresi Penceresi
# Stok Kart Ekstresi Penceresi
class StokEkstreWindow(tk.Toplevel):
    def __init__(self, parent, db, urun_id):
        super().__init__(parent)
        self.db = db
        self.urun_id = urun_id
        u = db.fetch_one("""SELECT urun_kodu, urun_adi, birim, miktar, rezerv,
            min_agirlik, max_agirlik FROM stok WHERE id=%s""", (urun_id,))
        if not u:
            self.destroy()
            return
        self.title(f"Stok Kart Ekstresi - {u[0]} {u[1]}")
        self.geometry("1200x600")

        # Üst bilgi
        bilgi = ttk.LabelFrame(self, text="Ürün Bilgileri", padding=10)
        bilgi.pack(fill="x", padx=10, pady=5)
        ttk.Label(bilgi, text=f"Kod: {u[0]}", font=("Arial", 10, "bold")).pack(side="left", padx=10)
        ttk.Label(bilgi, text=f"Ad: {u[1]}").pack(side="left", padx=10)
        ttk.Label(bilgi, text=f"Birim: {u[2]}").pack(side="left", padx=10)
        ttk.Label(bilgi, text=f"Mevcut: {fmt(u[3] or 0)}", foreground="blue",
                  font=("Arial", 10, "bold")).pack(side="left", padx=10)
        if u[4]:
            ttk.Label(bilgi, text=f"Rezerv: {fmt(u[4])}", foreground="orange").pack(side="left", padx=10)
        if u[5] or u[6]:
            ag = f"{fmt(u[5] or 0,3)} - {fmt(u[6] or u[5] or 0,3)} kg/adet"
            ttk.Label(bilgi, text=f"Ağırlık: {ag}").pack(side="left", padx=10)

        # Liste
        list_frame = ttk.Frame(self)
        list_frame.pack(fill="both", expand=True, padx=10, pady=5)

        cols = ("tarih", "evrak", "fis", "musteri", "aciklama",
                "giren", "cikan", "kg_miktar", "fiyat", "tutar", "tip")
        tree = ttk.Treeview(list_frame, columns=cols, show="headings")
        for c, t, w, a in [
            ("tarih", "Tarih", 130, "w"),
            ("evrak", "Belge No", 170, "w"),
            ("fis", "Fiş Evrak", 100, "w"),
            ("musteri", "Müşteri", 200, "w"),
            ("aciklama", "Açıklama", 200, "w"),
            ("giren", "Giren", 80, "e"),
            ("cikan", "Çıkan", 80, "e"),
            ("kg_miktar", "KG (orj.)", 80, "e"),
            ("fiyat", "Fiyat", 90, "e"),
            ("tutar", "Tutar", 100, "e"),
            ("tip", "Tip", 80, "center"),
        ]:
            tree.heading(c, text=t)
            tree.column(c, width=w, anchor=a)
        tree.pack(fill="both", expand=True, side="left")
        sb = ttk.Scrollbar(list_frame, orient="vertical", command=tree.yview)
        sb.pack(side="right", fill="y")
        tree.configure(yscrollcommand=sb.set)
        tree.tag_configure("giren", background="#E8F5E9")
        tree.tag_configure("cikan", background="#FFF3E0")
        tree.tag_configure("eta", background="#E1F5FE")

        rows = db.fetch_all("""SELECT sh.tarih, sh.evrak_no, sh.fis_evrak,
            COALESCE(m.unvan, '-'), sh.aciklama,
            sh.giren, sh.cikan, sh.kg_miktar, sh.birim_fiyat, sh.tutar, sh.tip
            FROM stok_hareket sh
            LEFT JOIN musteri m ON sh.musteri_id=m.id
            WHERE sh.urun_id=%s ORDER BY sh.tarih, sh.id""", (urun_id,))

        toplam_giren = toplam_cikan = 0
        for r in rows:
            tarih, ev, fis, musteri, ac, gi, ci, kg, fi, tu, tip = r
            toplam_giren += (gi or 0)
            toplam_cikan += (ci or 0)
            tag = "eta" if tip == "ETA" else ("giren" if (gi or 0) > 0 else "cikan")
            tree.insert("", "end", values=(
                tarih, ev or "", fis or "", musteri, ac or "",
                fmt(gi or 0) if gi else "",
                fmt(ci or 0) if ci else "",
                fmt(kg or 0) if kg else "",
                fmt(fi or 0) if fi else "",
                fmt(tu or 0) if tu else "",
                tip or ""
            ), tags=(tag,))

        ozet = ttk.Frame(self)
        ozet.pack(fill="x", padx=10, pady=5)
        ttk.Label(ozet, text=f"Toplam Giren: {fmt(toplam_giren)}",
                  foreground="green", font=("Arial", 10, "bold")).pack(side="left", padx=15)
        ttk.Label(ozet, text=f"Toplam Çıkan: {fmt(toplam_cikan)}",
                  foreground="red", font=("Arial", 10, "bold")).pack(side="left", padx=15)
        ttk.Label(ozet, text=f"Net Hareket: {fmt(toplam_giren - toplam_cikan)}",
                  foreground="blue", font=("Arial", 10, "bold")).pack(side="left", padx=15)
        ttk.Label(ozet, text=f"Mevcut Stok: {fmt(u[3] or 0)}",
                  foreground="purple", font=("Arial", 11, "bold")).pack(side="right", padx=15)
# =====================================================
# KATEGORİ İSKONTOSU
# =====================================================
class IskontoFrame(ttk.Frame):
    def __init__(self, parent, db, app):
        super().__init__(parent)
        self.db = db
        self.app = app
        self.create_widgets()
        self.refresh_log()

    def create_widgets(self):
        form = ttk.LabelFrame(self, text="Kategori Bazlı Toplu İskonto Güncelleme", padding=15)
        form.pack(fill="x", padx=10, pady=10)

        ttk.Label(form, text="Kategori:", font=("Arial", 10)).grid(row=0, column=0, sticky="w", padx=5, pady=8)
        self.cb_kategori = ttk.Combobox(form, values=KATEGORILER, width=30, state="readonly")
        self.cb_kategori.grid(row=0, column=1, padx=5, pady=8)
        self.cb_kategori.bind("<<ComboboxSelected>>", lambda e: self.kategori_bilgisi())

        self.lbl_urun_sayi = ttk.Label(form, text="", foreground="blue")
        self.lbl_urun_sayi.grid(row=0, column=2, padx=10)

        ttk.Label(form, text="Yeni İskonto (0-1):", font=("Arial", 10)).grid(row=1, column=0, sticky="w", padx=5, pady=8)
        self.e_iskonto = ttk.Entry(form, width=15)
        self.e_iskonto.grid(row=1, column=1, sticky="w", padx=5, pady=8)
        ttk.Label(form, text="(örn: 0.20 = %20)", foreground="gray").grid(row=1, column=2, sticky="w")

        ttk.Button(form, text="Uygula", command=self.uygula,
                   width=20).grid(row=2, column=1, sticky="w", padx=5, pady=10)

        prev = ttk.LabelFrame(self, text="Kategorideki Ürünler (Önizleme)", padding=5)
        prev.pack(fill="both", expand=True, padx=10, pady=5)

        cols = ("kod", "ad", "eski_isk", "liste", "alti_m", "yeni_6m")
        self.tree = ttk.Treeview(prev, columns=cols, show="headings", height=10)
        for c, t, w, a in [
            ("kod", "Kod", 100, "w"), ("ad", "Ürün Adı", 320, "w"),
            ("eski_isk", "Mevcut İskonto", 110, "e"),
            ("liste", "Liste Fiyatı", 110, "e"),
            ("alti_m", "6m?", 50, "center"),
            ("yeni_6m", "Yeni 6m Fiyat (Önizl.)", 150, "e"),
        ]:
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor=a)
        self.tree.pack(fill="both", expand=True, side="left")
        sb = ttk.Scrollbar(prev, orient="vertical", command=self.tree.yview)
        sb.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=sb.set)
        self.e_iskonto.bind("<KeyRelease>", lambda e: self.refresh_preview())

        log_frame = ttk.LabelFrame(self, text="Değişiklik Geçmişi", padding=5)
        log_frame.pack(fill="x", padx=10, pady=5)

        cols2 = ("tarih", "kategori", "eski", "yeni", "etk")
        self.tree_log = ttk.Treeview(log_frame, columns=cols2, show="headings", height=4)
        for c, t, w, a in [
            ("tarih", "Tarih", 150, "w"), ("kategori", "Kategori", 200, "w"),
            ("eski", "Eski İsk.", 100, "e"), ("yeni", "Yeni İsk.", 100, "e"),
            ("etk", "Etkilenen Ürün", 130, "e"),
        ]:
            self.tree_log.heading(c, text=t)
            self.tree_log.column(c, width=w, anchor=a)
        self.tree_log.pack(fill="x", side="left", expand=True)

    def kategori_degerleri_yenile(self):
        self.cb_kategori["values"] = KATEGORILER
        if self.cb_kategori.get() and not kategori_bul(self.cb_kategori.get()):
            self.cb_kategori.set("")

    def kategori_bilgisi(self):
        secim = self.cb_kategori.get()
        if not secim:
            return
        kat = kategori_eslestir(secim)
        placeholders, kat_degerleri = kategori_in_sorgu(self.db, kat)
        say = self.db.fetch_one(
            f"SELECT COUNT(*) FROM stok WHERE kategori IN ({placeholders})",
            tuple(kat_degerleri))[0]
        ort = self.db.fetch_one(
            f"SELECT AVG(iskonto) FROM stok WHERE kategori IN ({placeholders})",
            tuple(kat_degerleri))[0]
        self.lbl_urun_sayi.config(
            text=f"Bu kategoride {say} ürün var · Ortalama iskonto: {fmt(ort or 0, 2)}"
        )
        self.refresh_preview()

    def refresh_preview(self):
        for r in self.tree.get_children():
            self.tree.delete(r)
        secim = self.cb_kategori.get()
        if not secim:
            return
        kat = kategori_eslestir(secim)
        placeholders, kat_degerleri = kategori_in_sorgu(self.db, kat)
        try:
            yeni_isk = parse_num(self.e_iskonto.get()) if self.e_iskonto.get() else None
        except Exception:
            yeni_isk = None
        carpan = parse_num(self.db.ayar_al("alti_metre_carpan", "6"))
        for row in self.db.fetch_all("""SELECT urun_kodu, urun_adi, iskonto, liste_fiyati, alti_metre
            FROM stok WHERE kategori IN ({}) ORDER BY urun_adi""".format(placeholders), tuple(kat_degerleri)):
            kod, ad, isk, liste, alti_m = row
            kullan_isk = yeni_isk if yeni_isk is not None else (isk or 0)
            yeni_6m = hesapla_6m_fiyat(liste or 0, kullan_isk, carpan) if alti_m else 0
            self.tree.insert("", "end", values=(
                kod, ad, fmt(isk or 0, 2), fmt(liste or 0),
                "✓" if alti_m else "-",
                fmt(yeni_6m, 0) if alti_m else "-"
            ))

    def uygula(self):
        if not self.db.yetki_var("stok_iskonto_degistir"):
            messagebox.showwarning("Yetkisiz İşlem",
                "Kategori iskonto değiştirme yetkisi sadece yönetici/admin'dedir.")
            return
        secim = self.cb_kategori.get()
        if not secim:
            messagebox.showwarning("Uyarı", "Kategori seçin!")
            return
        kat = kategori_eslestir(secim)
        try:
            yeni_isk = parse_num(self.e_iskonto.get())
        except Exception:
            messagebox.showerror("Hata", "Geçersiz iskonto değeri!")
            return
        if yeni_isk < 0 or yeni_isk > 1:
            messagebox.showwarning("Uyarı", "İskonto 0 ile 1 arasında olmalı!")
            return
        placeholders, kat_degerleri = kategori_in_sorgu(self.db, kat)
        say = self.db.fetch_one(
            f"SELECT COUNT(*) FROM stok WHERE kategori IN ({placeholders})",
            tuple(kat_degerleri))[0]
        ort = self.db.fetch_one(
            f"SELECT AVG(iskonto) FROM stok WHERE kategori IN ({placeholders})",
            tuple(kat_degerleri))[0] or 0
        if not messagebox.askyesno("Onay",
            f"{kat} kategorisindeki {say} ürünün iskontosu\n"
            f"{fmt(ort, 2)} → {fmt(yeni_isk, 2)} olarak güncellenecek.\n\nDevam edilsin mi?"):
            return
        self.db.execute(
            f"UPDATE stok SET iskonto=%s WHERE kategori IN ({placeholders})",
            (yeni_isk, *kat_degerleri))
        self.db.execute("""INSERT INTO iskonto_log (tarih, kategori, eski_iskonto, yeni_iskonto, etkilenen_urun)
            VALUES (%s,%s,%s,%s,%s)""", (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), kat, ort, yeni_isk, say))
        messagebox.showinfo("Başarılı", f"{say} ürünün iskontosu güncellendi.")
        self.refresh_log()
        self.kategori_bilgisi()
        self.app.refresh_all()

    def refresh_log(self):
        for r in self.tree_log.get_children():
            self.tree_log.delete(r)
        for row in self.db.fetch_all("""SELECT tarih, kategori, eski_iskonto, yeni_iskonto, etkilenen_urun
            FROM iskonto_log ORDER BY id DESC LIMIT 30"""):
            self.tree_log.insert("", "end", values=(
                row[0], row[1], fmt(row[2] or 0, 2), fmt(row[3] or 0, 2), row[4]
            ))


# =====================================================
# CARİ MODÜLÜ
# =====================================================
class MusteriFrame(ttk.Frame):
    def __init__(self, parent, db, app):
        super().__init__(parent)
        self.db = db
        self.app = app
        self.selected_id = None
        self.musteri_sirala = ("unvan", False)
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=5, pady=5)
        self.tab_musteriler = ttk.Frame(self.notebook)
        self.tab_tahsilat = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_musteriler, text="Müşteriler")
        # Tahsilat/Odeme sekmesi: muhasebe/yonetici/admin gorur
        self._yetki_tahsilat = self.db.yetki_var("tahsilat_yaz")
        if self._yetki_tahsilat:
            self.notebook.add(self.tab_tahsilat, text="Tahsilat / Ödeme")
        self.create_musteri_tab()
        if self._yetki_tahsilat:
            self.create_tahsilat_tab()
        self.refresh_list()

    def create_musteri_tab(self):
        form = ttk.LabelFrame(self.tab_musteriler, text="Cari Kartı", padding=10)
        form.pack(fill="x", padx=10, pady=5)

        ttk.Label(form, text="Ünvan:").grid(row=0, column=0, sticky="w", padx=5, pady=3)
        self.e_unvan = ttk.Entry(form, width=40)
        self.e_unvan.grid(row=0, column=1, padx=5, pady=3)

        ttk.Label(form, text="Yetkili:").grid(row=0, column=2, sticky="w", padx=5, pady=3)
        self.e_yetkili = ttk.Entry(form, width=25)
        self.e_yetkili.grid(row=0, column=3, padx=5, pady=3)

        ttk.Label(form, text="Telefon:").grid(row=1, column=0, sticky="w", padx=5, pady=3)
        self.e_tel = ttk.Entry(form, width=40)
        self.e_tel.grid(row=1, column=1, padx=5, pady=3)

        ttk.Label(form, text="E-posta:").grid(row=1, column=2, sticky="w", padx=5, pady=3)
        self.e_email = ttk.Entry(form, width=25)
        self.e_email.grid(row=1, column=3, padx=5, pady=3)

        ttk.Label(form, text="Vergi Dairesi:").grid(row=2, column=0, sticky="w", padx=5, pady=3)
        self.e_vd = ttk.Entry(form, width=40)
        self.e_vd.grid(row=2, column=1, padx=5, pady=3)

        ttk.Label(form, text="Vergi No:").grid(row=2, column=2, sticky="w", padx=5, pady=3)
        self.e_vno = ttk.Entry(form, width=25)
        self.e_vno.grid(row=2, column=3, padx=5, pady=3)

        ttk.Label(form, text="ETA Cari Kodu:").grid(row=3, column=0, sticky="w", padx=5, pady=3)
        self.e_eta = ttk.Entry(form, width=40)
        self.e_eta.grid(row=3, column=1, padx=5, pady=3)
        ttk.Label(form, text="(ETA'daki kod, eşleşme için)",
                  foreground="gray").grid(row=3, column=2, columnspan=2, sticky="w", padx=5)

        ttk.Label(form, text="Adres:").grid(row=4, column=0, sticky="w", padx=5, pady=3)
        self.e_adres = ttk.Entry(form, width=85)
        self.e_adres.grid(row=4, column=1, columnspan=3, padx=5, pady=3, sticky="we")

        btn = ttk.Frame(self.tab_musteriler)
        btn.pack(fill="x", padx=10, pady=5)
        # Yetkiler
        self._yetki_musteri_yaz = self.db.yetki_var("musteri_yaz")
        self._yetki_musteri_sil = self.db.yetki_var("musteri_sil")
        if self._yetki_musteri_yaz:
            ttk.Button(btn, text="Yeni", command=self.temizle).pack(side="left", padx=3)
            ttk.Button(btn, text="Kaydet", command=self.kaydet).pack(side="left", padx=3)
        if self._yetki_musteri_sil:
            ttk.Button(btn, text="Sil", command=self.sil).pack(side="left", padx=3)
        ttk.Button(btn, text="Cari Ekstre", command=self.ekstre).pack(side="left", padx=3)
        if self._yetki_musteri_yaz:
            ttk.Button(btn, text="Excel'den İçe Aktar", command=self.musteri_excel_import).pack(side="left", padx=3)
        ttk.Button(btn, text="Excel'e Dışa Aktar", command=self.musteri_excel_export).pack(side="left", padx=3)

        ttk.Label(btn, text="   Ara:").pack(side="left", padx=(15, 3))
        self.e_arama = ttk.Entry(btn, width=25)
        self.e_arama.pack(side="left", padx=3)
        entry_gecikmeli_arama_bagla(self.e_arama, self.refresh_list)

        ttk.Label(btn, text="Bakiye:").pack(side="left", padx=(8, 3))
        self.cb_bakiye_filtre = ttk.Combobox(btn,
            values=["(Tümü)", "Borçlu (+)", "Alacaklı (-)", "Bakiyesiz"],
            width=13, state="readonly")
        self.cb_bakiye_filtre.pack(side="left", padx=3)
        self.cb_bakiye_filtre.set("(Tümü)")
        self.cb_bakiye_filtre.bind("<<ComboboxSelected>>", lambda e: self.refresh_list())

        list_frame = ttk.LabelFrame(self.tab_musteriler, text="Müşteri Listesi", padding=5)
        list_frame.pack(fill="both", expand=True, padx=10, pady=5)

        cols = ("id", "unvan", "eta_kod", "yetkili", "tel", "email", "vno", "bakiye")
        self.tree = ttk.Treeview(list_frame, columns=cols, show="headings", height=14)
        for col, txt, w, anc in [
            ("id", "ID", 40, "center"), ("unvan", "Ünvan", 220, "w"),
            ("eta_kod", "ETA Kod", 90, "w"),
            ("yetkili", "Yetkili", 120, "w"), ("tel", "Telefon", 110, "w"),
            ("email", "E-posta", 130, "w"),
            ("vno", "V.No", 100, "w"), ("bakiye", "Bakiye (TL)", 120, "e")
        ]:
            self.tree.heading(col, text=txt, command=lambda c=col: self.musteri_sirala_degistir(c))
            self.tree.column(col, width=w, anchor=anc)
        self.tree.pack(fill="both", expand=True, side="left")
        sb = ttk.Scrollbar(list_frame, orient="vertical", command=self.tree.yview)
        sb.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.bind("<<TreeviewSelect>>", self.on_select)
        self.tree.bind("<Double-1>", lambda e: self.ekstre())
        self.tree.tag_configure("borclu", background="#FEE2E2", foreground="#7F1D1D")
        self.tree.tag_configure("alacakli", background="#DCFCE7", foreground="#14532D")
        self.tree.tag_configure("bakiyesiz", background="#F8FAFC", foreground=UI["muted"])
        self.lbl_musteri_ozet = ttk.Label(self.tab_musteriler, text="", anchor="w", foreground="darkblue")
        self.lbl_musteri_ozet.pack(fill="x", padx=12, pady=(0, 5))

    def create_tahsilat_tab(self):
        form = ttk.LabelFrame(self.tab_tahsilat, text="Yeni Tahsilat / Ödeme Kaydı", padding=15)
        form.pack(fill="x", padx=10, pady=10)

        ttk.Label(form, text="Müşteri:", font=("Arial", 10)).grid(row=0, column=0, sticky="w", padx=5, pady=5)
        self.cb_t_musteri = ttk.Combobox(form, width=40, state="readonly")
        self.cb_t_musteri.grid(row=0, column=1, padx=5, pady=5)
        self.cb_t_musteri.bind("<<ComboboxSelected>>", lambda e: self.t_bakiye_goster())

        self.lbl_t_bakiye = ttk.Label(form, text="", foreground="blue", font=("Arial", 10, "bold"))
        self.lbl_t_bakiye.grid(row=0, column=2, padx=10)

        ttk.Label(form, text="Tarih:").grid(row=1, column=0, sticky="w", padx=5, pady=5)
        self.e_t_tarih = ttk.Entry(form, width=20)
        self.e_t_tarih.grid(row=1, column=1, sticky="w", padx=5, pady=5)
        self.e_t_tarih.insert(0, datetime.now().strftime("%Y-%m-%d"))

        ttk.Label(form, text="Tutar (TL):").grid(row=2, column=0, sticky="w", padx=5, pady=5)
        self.e_t_tutar = ttk.Entry(form, width=20)
        self.e_t_tutar.grid(row=2, column=1, sticky="w", padx=5, pady=5)

        ttk.Label(form, text="Ödeme Tipi:").grid(row=3, column=0, sticky="w", padx=5, pady=5)
        self.cb_t_tip = ttk.Combobox(form, values=ODEME_TIPLERI, width=18, state="readonly")
        self.cb_t_tip.grid(row=3, column=1, sticky="w", padx=5, pady=5)
        self.cb_t_tip.set(ODEME_TIPLERI[0])

        ttk.Label(form, text="İşlem Türü:").grid(row=4, column=0, sticky="w", padx=5, pady=5)
        self.var_t_islem = tk.StringVar(value="Tahsilat")
        ttk.Radiobutton(form, text="Tahsilat (müşteriden alınan)",
                        variable=self.var_t_islem, value="Tahsilat").grid(row=4, column=1, sticky="w")
        ttk.Radiobutton(form, text="Ödeme (müşteriye yapılan)",
                        variable=self.var_t_islem, value="Ödeme").grid(row=4, column=2, sticky="w")

        ttk.Label(form, text="Açıklama:").grid(row=5, column=0, sticky="w", padx=5, pady=5)
        self.e_t_aciklama = ttk.Entry(form, width=50)
        self.e_t_aciklama.grid(row=5, column=1, columnspan=2, sticky="we", padx=5, pady=5)

        ttk.Button(form, text="Kaydet", command=self.tahsilat_kaydet,
                   width=20).grid(row=6, column=1, sticky="w", padx=5, pady=10)

        list_frame = ttk.LabelFrame(self.tab_tahsilat, text="Son Tahsilat/Ödeme Kayıtları", padding=5)
        list_frame.pack(fill="both", expand=True, padx=10, pady=5)

        cols = ("tarih", "musteri", "tip", "borc", "alacak", "evrak", "aciklama")
        self.tree_t = ttk.Treeview(list_frame, columns=cols, show="headings", height=10)
        for c, t, w, a in [
            ("tarih", "Tarih", 130, "w"), ("musteri", "Müşteri", 220, "w"),
            ("tip", "Tip", 100, "w"), ("borc", "Borç", 100, "e"),
            ("alacak", "Alacak", 100, "e"), ("evrak", "Evrak No", 170, "w"),
            ("aciklama", "Açıklama", 250, "w")
        ]:
            self.tree_t.heading(c, text=t)
            self.tree_t.column(c, width=w, anchor=a)
        self.tree_t.pack(fill="both", expand=True, side="left")
        sb = ttk.Scrollbar(list_frame, orient="vertical", command=self.tree_t.yview)
        sb.pack(side="right", fill="y")
        self.tree_t.configure(yscrollcommand=sb.set)

    def t_bakiye_goster(self):
        idx = self.cb_t_musteri.current()
        if idx < 0:
            return
        m_id = self.t_musteriler[idx][0]
        bak = self.db.fetch_one("""SELECT COALESCE(SUM(borc),0) - COALESCE(SUM(alacak),0)
            FROM cari_hareket WHERE musteri_id=%s""", (m_id,))
        bakiye = bak[0] if bak else 0
        renk = "red" if bakiye > 0 else ("green" if bakiye < 0 else "black")
        self.lbl_t_bakiye.config(text=f"Mevcut Bakiye: {fmt(bakiye)} TL", foreground=renk)

    def tahsilat_kaydet(self):
        if not self.db.yetki_var("tahsilat_yaz"):
            messagebox.showwarning("Yetkisiz İşlem",
                "Tahsilat/Ödeme kaydı yetkiniz yok.")
            return
        idx = self.cb_t_musteri.current()
        if idx < 0:
            messagebox.showwarning("Uyarı", "Müşteri seçin!")
            return
        m_id = self.t_musteriler[idx][0]
        tutar = parse_num(self.e_t_tutar.get())
        if tutar <= 0:
            messagebox.showwarning("Uyarı", "Tutar 0'dan büyük olmalı!")
            return
        tarih = self.e_t_tarih.get().strip() or datetime.now().strftime("%Y-%m-%d")
        islem = self.var_t_islem.get()
        odeme_tipi = self.cb_t_tip.get()
        aciklama = self.e_t_aciklama.get().strip() or f"{islem} - {odeme_tipi}"
        evrak = f"TH-{datetime.now().strftime('%Y%m%d-%H%M%S')}"
        if islem == "Tahsilat":
            borc, alacak = 0, tutar
        else:
            borc, alacak = tutar, 0
        self.db.execute("""INSERT INTO cari_hareket (tarih, musteri_id, evrak_no, aciklama, borc, alacak, tip)
            VALUES (%s,%s,%s,%s,%s,%s,%s)""", (tarih, m_id, evrak, aciklama, borc, alacak, islem))
        messagebox.showinfo("Başarılı", f"{islem} kaydedildi.\nEvrak No: {evrak}")
        self.e_t_tutar.delete(0, tk.END)
        self.e_t_aciklama.delete(0, tk.END)
        self.t_bakiye_goster()
        self.refresh_list()
        self.refresh_tahsilat_list()
        self.app.refresh_all()

    def refresh_tahsilat_list(self):
        for r in self.tree_t.get_children():
            self.tree_t.delete(r)
        for r in self.db.fetch_all("""SELECT ch.tarih, m.unvan, ch.tip, ch.borc, ch.alacak, ch.evrak_no, ch.aciklama
            FROM cari_hareket ch LEFT JOIN musteri m ON ch.musteri_id=m.id
            WHERE ch.tip IN ('Tahsilat','Ödeme') ORDER BY ch.id DESC LIMIT 50"""):
            self.tree_t.insert("", "end", values=(
                r[0], r[1] or "(silinmiş)", r[2], fmt(r[3] or 0),
                fmt(r[4] or 0), r[5] or "", r[6] or ""
            ))

    def temizle(self):
        self.selected_id = None
        for e in [self.e_unvan, self.e_yetkili, self.e_tel, self.e_email,
                  self.e_vd, self.e_vno, self.e_adres, self.e_eta]:
            e.delete(0, tk.END)
        self.e_unvan.focus_set()

    def kaydet(self):
        if not self.db.yetki_var("musteri_yaz"):
            messagebox.showwarning("Yetkisiz İşlem",
                "Müşteri kaydı ekleme/düzenleme yetkiniz yok.")
            return
        unvan = self.e_unvan.get().strip()
        if not unvan:
            messagebox.showwarning("Uyarı", "Ünvan zorunludur!")
            return
        telefon = self.e_tel.get().strip()
        if not telefon_gecerli_mi(telefon):
            messagebox.showwarning("Uyarı", "Telefon numarası zorunludur!")
            self.e_tel.focus_set()
            return
        if not musteri_telefon_uyarisi(self, self.db, telefon, self.selected_id):
            self.e_tel.focus_set()
            return
        params = (unvan, self.e_yetkili.get(), telefon,
                  self.e_email.get(), self.e_adres.get(),
                  self.e_vd.get(), self.e_vno.get(),
                  self.e_eta.get().strip() or None)
        if self.selected_id:
            self.db.execute("""UPDATE musteri SET unvan=%s, yetkili=%s, telefon=%s, email=%s, adres=%s,
                vergi_dairesi=%s, vergi_no=%s, eta_cari_kodu=%s WHERE id=%s""",
                params + (self.selected_id,))
            messagebox.showinfo("Başarılı", "Müşteri güncellendi.")
        else:
            self.db.execute("""INSERT INTO musteri (unvan, yetkili, telefon, email, adres,
                vergi_dairesi, vergi_no, eta_cari_kodu) VALUES (%s,%s,%s,%s,%s,%s,%s,%s)""", params)
            messagebox.showinfo("Başarılı", "Müşteri eklendi.")
        self.temizle()
        self.refresh_list()

    def sil(self):
        if not self.db.yetki_var("musteri_sil"):
            messagebox.showwarning("Yetkisiz İşlem",
                "Müşteri silme yetkiniz yok.")
            return
        if not self.selected_id:
            messagebox.showwarning("Uyarı", "Önce listeden müşteri seçin!")
            return
        if messagebox.askyesno("Onay", "Müşteriyi silmek istediğinizden emin misiniz?"):
            self.db.execute("DELETE FROM musteri WHERE id=%s", (self.selected_id,))
            self.temizle()
            self.refresh_list()

    def ekstre(self):
        if not self.selected_id:
            messagebox.showwarning("Uyarı", "Önce müşteri seçin!")
            return
        EkstreWindow(self, self.db, self.selected_id, app=self.app)

    def on_select(self, event):
        sel = self.tree.selection()
        if not sel:
            return
        v = self.tree.item(sel[0])["values"]
        self.selected_id = v[0]
        row = self.db.fetch_one("""SELECT id, unvan, yetkili, telefon, email, adres,
            vergi_dairesi, vergi_no, eta_cari_kodu FROM musteri WHERE id=%s""", (self.selected_id,))
        if not row:
            return
        self.temizle()
        self.selected_id = row[0]
        self.e_unvan.insert(0, row[1] or "")
        self.e_yetkili.insert(0, row[2] or "")
        self.e_tel.insert(0, row[3] or "")
        self.e_email.insert(0, row[4] or "")
        self.e_adres.insert(0, row[5] or "")
        self.e_vd.insert(0, row[6] or "")
        self.e_vno.insert(0, row[7] or "")
        self.e_eta.insert(0, row[8] or "")

    def musteri_sirala_sql(self, col):
        return {
            "id": "id",
            "unvan": "unvan",
            "eta_kod": "eta_cari_kodu",
            "yetkili": "yetkili",
            "tel": "telefon",
            "email": "email",
            "vno": "vergi_no",
            "bakiye": "bakiye",
        }.get(col, "unvan")

    def musteri_sirala_degistir(self, col):
        sql = self.musteri_sirala_sql(col)
        aktif_sql, desc = self.musteri_sirala
        self.musteri_sirala = (sql, not desc if aktif_sql == sql else False)
        self.refresh_list()

    def refresh_list(self):
        for r in self.tree.get_children():
            self.tree.delete(r)
        arama = self.e_arama.get().strip()
        q = """SELECT * FROM (
            SELECT m.id, m.unvan, m.eta_cari_kodu, m.yetkili, m.telefon, m.email, m.vergi_no,
                COALESCE((SELECT SUM(borc) FROM cari_hareket WHERE musteri_id=m.id),0) -
                COALESCE((SELECT SUM(alacak) FROM cari_hareket WHERE musteri_id=m.id),0) AS bakiye
            FROM musteri m
        ) WHERE 1=1"""
        params = []
        if arama:
            q += """ AND (unvan ILIKE %s OR yetkili ILIKE %s OR eta_cari_kodu ILIKE %s
                OR telefon ILIKE %s OR email ILIKE %s OR vergi_no ILIKE %s)"""
            params += [f"%{arama}%"] * 6
        bakiye_filtre = self.cb_bakiye_filtre.get()
        if bakiye_filtre == "Borçlu (+)":
            q += " AND bakiye > 0"
        elif bakiye_filtre == "Alacaklı (-)":
            q += " AND bakiye < 0"
        elif bakiye_filtre == "Bakiyesiz":
            q += " AND bakiye = 0"
        sirala_sql, desc = self.musteri_sirala
        q += f" ORDER BY {sirala_sql} {'DESC' if desc else 'ASC'}, unvan"

        say = borc_toplam = alacak_toplam = 0
        for row in self.db.fetch_all(q, tuple(params)):
            id_, un, eta_k, yt, tl, em, vno, bak = row
            say += 1
            if (bak or 0) > 0:
                borc_toplam += bak or 0
                tag = "borclu"
            elif (bak or 0) < 0:
                alacak_toplam += abs(bak or 0)
                tag = "alacakli"
            else:
                tag = "bakiyesiz"
            self.tree.insert("", "end", values=(
                id_, un, eta_k or "", yt or "", tl or "", em or "", vno or "", fmt(bak or 0)
            ), tags=(tag,))
        net = borc_toplam - alacak_toplam
        self.lbl_musteri_ozet.config(
            text=f"Kayıt: {say}  |  Borçlu toplam: {fmt(borc_toplam)} TL  |  Alacaklı toplam: {fmt(alacak_toplam)} TL  |  Net: {fmt(net)} TL")
        self.t_musteriler = self.db.fetch_all("SELECT id, unvan FROM musteri ORDER BY unvan")
        self.cb_t_musteri["values"] = [f"{m[0]} - {m[1]}" for m in self.t_musteriler]
        self.refresh_tahsilat_list()

    def musteri_excel_import(self):
        if not EXCEL_AVAILABLE:
            messagebox.showerror("Hata", "openpyxl kurulu değil.")
            return
        path = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xls")])
        if not path:
            return
        try:
            wb = openpyxl.load_workbook(path, data_only=True)
            ws = wb.active
            eklenen = guncellenen = atlanan = 0
            # Format: UNVAN | ETA_KOD | YETKILI | TELEFON | EMAIL | ADRES | VD | VNO
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row or not row[0]:
                    continue
                try:
                    unvan = str(row[0]).strip()
                    eta_kod = str(row[1]).strip() if len(row) > 1 and row[1] else None
                    yetkili = str(row[2]).strip() if len(row) > 2 and row[2] else ""
                    tel = str(row[3]).strip() if len(row) > 3 and row[3] else ""
                    email = str(row[4]).strip() if len(row) > 4 and row[4] else ""
                    adres = str(row[5]).strip() if len(row) > 5 and row[5] else ""
                    vd = str(row[6]).strip() if len(row) > 6 and row[6] else ""
                    vno = str(row[7]).strip() if len(row) > 7 and row[7] else ""
                    if not telefon_gecerli_mi(tel):
                        atlanan += 1
                        continue

                    # ETA kodu varsa onunla eşleştir, yoksa unvanla
                    mevcut = None
                    if eta_kod:
                        mevcut = self.db.fetch_one("SELECT id FROM musteri WHERE eta_cari_kodu=%s", (eta_kod,))
                    if not mevcut:
                        mevcut = self.db.fetch_one("SELECT id FROM musteri WHERE unvan=%s", (unvan,))
                    if not mevcut:
                        tel_eslesen = musteri_telefon_eslesmeleri(self.db, tel)
                        if tel_eslesen:
                            mevcut = (tel_eslesen[0][0],)
                    if mevcut:
                        self.db.execute("""UPDATE musteri SET unvan=%s, yetkili=%s, telefon=%s, email=%s,
                            adres=%s, vergi_dairesi=%s, vergi_no=%s, eta_cari_kodu=%s WHERE id=%s""",
                            (unvan, yetkili, tel, email, adres, vd, vno, eta_kod, mevcut[0]))
                        guncellenen += 1
                    else:
                        self.db.execute("""INSERT INTO musteri (unvan, eta_cari_kodu, yetkili, telefon,
                            email, adres, vergi_dairesi, vergi_no) VALUES (%s,%s,%s,%s,%s,%s,%s,%s)""",
                            (unvan, eta_kod, yetkili, tel, email, adres, vd, vno))
                        eklenen += 1
                except Exception:
                    atlanan += 1
            messagebox.showinfo("İçe Aktarım Tamamlandı",
                f"Eklenen: {eklenen}\nGüncellenen: {guncellenen}\nAtlanan: {atlanan}\n\n"
                f"Sütunlar: UNVAN | ETA_KOD | YETKILI | TELEFON | EMAIL | ADRES | VD | VNO")
            self.refresh_list()
        except Exception as e:
            messagebox.showerror("Hata", f"Dosya okunamadı: {e}")

    def musteri_excel_export(self):
        if not EXCEL_AVAILABLE:
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Müşteriler"
        ws.append(["UNVAN", "ETA_KOD", "YETKILI", "TELEFON", "EMAIL", "ADRES", "VD", "VNO"])
        for row in self.db.fetch_all("""SELECT unvan, eta_cari_kodu, yetkili, telefon, email,
            adres, vergi_dairesi, vergi_no FROM musteri ORDER BY unvan"""):
            ws.append([(c or "") for c in row])
        wb.save(path)
        messagebox.showinfo("Başarılı", f"Müşteri listesi kaydedildi:\n{path}")


class EkstreWindow(tk.Toplevel):
    """Cari ekstre — satışları genişletilebilir (▶), çift tıkla detay penceresi açılır.
    Bakiye yürüyen toplamı gösterir. ETA satışları cari hareketten yazılmadığı için
    burada yalnızca manuel satış + tahsilat/ödeme + iade görünür."""

    def __init__(self, parent, db, musteri_id, app=None):
        super().__init__(parent)
        self.db = db
        self.musteri_id = musteri_id
        self.app = app
        self.acik_satislar = set()

        m = db.fetch_one("SELECT unvan FROM musteri WHERE id=%s", (musteri_id,))
        self.title(f"Cari Ekstre - {m[0] if m else ''}")

        # Pencere boyutu - ekrana göre dinamik (4K destek)
        self.update_idletasks()
        ekran_w = self.winfo_screenwidth()
        ekran_h = self.winfo_screenheight()
        w = min(1300, max(1000, int(ekran_w * 0.65)))
        h = min(800, max(550, int(ekran_h * 0.75)))
        x = (ekran_w - w) // 2
        y = max(20, (ekran_h - h) // 2 - 30)
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.minsize(900, 500)

        # Bilgi etiketi
        ust = ttk.Frame(self, padding=8)
        ust.pack(fill="x")
        ttk.Label(ust,
            text="ℹ Soldaki ▶ ile satışı açın · Çift tıkla satış detay penceresini açın",
            foreground="darkblue", font=("Arial", 9)).pack(side="left")

        # Treeview - expandable
        cont = ttk.Frame(self)
        cont.pack(fill="both", expand=True, padx=10, pady=5)

        cols = ("tarih", "evrak", "tip", "aciklama", "borc", "alacak", "bakiye")
        self.tree = ttk.Treeview(cont, columns=cols, show="tree headings")
        self.tree.heading("#0", text="")
        self.tree.column("#0", width=40, stretch=False, anchor="center")
        for c, t, w_c, a in [
            ("tarih", "Tarih", 130, "w"),
            ("evrak", "Evrak No", 130, "w"),
            ("tip", "Tip", 100, "w"),
            ("aciklama", "Açıklama / Detay", 420, "w"),
            ("borc", "Borç", 100, "e"),
            ("alacak", "Alacak", 100, "e"),
            ("bakiye", "Bakiye", 110, "e")
        ]:
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w_c, anchor=a)
        self.tree.pack(fill="both", expand=True, side="left")
        sb = ttk.Scrollbar(cont, orient="vertical", command=self.tree.yview)
        sb.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=sb.set)

        # Tag renkleri
        self.tree.tag_configure("satis", background="#FFFFFF")
        self.tree.tag_configure("tahsilat", background="#E8F5E9", foreground="#1B5E20")
        self.tree.tag_configure("odeme", background="#FFEBEE", foreground="#B71C1C")
        self.tree.tag_configure("iade", background="#FFF3E0", foreground="#E65100")
        self.tree.tag_configure("eta_satis", background="#E1F5FE", foreground="#01579B")
        self.tree.tag_configure("urun", background="#FAFAFA", foreground="#555")
        self.tree.tag_configure("alt_baslik", background="#ECEFF1",
                                 foreground="#37474F", font=("Arial", 9, "bold"))
        self.tree.tag_configure("iptal", background="#FFCDD2", foreground="#666")

        # Olaylar
        self.tree.bind("<Double-1>", self._satis_detay_ac)
        self.tree.bind("<<TreeviewOpen>>", self._satis_acildi)
        self.tree.bind("<<TreeviewClose>>", self._satis_kapandi)

        # Bakiye etiketi
        self.lbl_bakiye = ttk.Label(self, text="", font=("Arial", 13, "bold"))
        self.lbl_bakiye.pack(pady=8)

        self._yukle()

    def _yukle(self):
        """Ekstre satırlarını yükle."""
        for r in self.tree.get_children():
            self.tree.delete(r)

        rows = self.db.fetch_all("""SELECT tarih, evrak_no, tip, aciklama, borc, alacak
            FROM cari_hareket WHERE musteri_id=%s ORDER BY tarih, id""",
            (self.musteri_id,))

        bakiye = 0
        for i, r in enumerate(rows):
            tarih, ev, tip, ac, bo, al = r
            ev = ev or ""

            # ETA Satış: bilgi amaçlı, bakiyeyi etkilemez (zaten borç=0, alacak=0)
            eta_satis_mi = (tip == "ETA Satış")
            if not eta_satis_mi:
                # Sadece parasal işlemler bakiyeyi etkiler
                bakiye += (bo or 0) - (al or 0)

            # Satışın iptal/iade durumunu kontrol et
            iptal = False
            iade_durumu = "Yok"
            if tip in ("Satış", "ETA Satış") and ev:
                s_kontrol = self.db.fetch_one("""SELECT durum, iade_durumu
                    FROM satis WHERE belge_no=%s""", (ev,))
                if s_kontrol:
                    if s_kontrol[0] == "İptal":
                        iptal = True
                    iade_durumu = s_kontrol[1] or "Yok"

            # Tag belirle
            if iptal:
                tag = "iptal"
            elif tip == "Tahsilat":
                tag = "tahsilat"
            elif tip == "Ödeme":
                tag = "odeme"
            elif tip == "İade":
                tag = "iade"
            elif eta_satis_mi:
                tag = "eta_satis"
            else:
                tag = "satis"

            # Açıklamayı zenginleştir
            detay = ac or ""
            if iade_durumu and iade_durumu != "Yok" and tip in ("Satış", "ETA Satış"):
                detay = f"{detay} [İade: {iade_durumu}]"
            if iptal:
                detay = f"[İPTAL] {detay}"

            # Görüntülenecek değerler:
            # ETA Satış için borç/alacak/bakiye boş ("-")
            if eta_satis_mi:
                borc_str = "-"
                alacak_str = "-"
                bakiye_str = "-"  # ETA satışı bakiyeyi göstermez
            else:
                borc_str = fmt(bo or 0) if (bo or 0) > 0 else "-"
                alacak_str = fmt(al or 0) if (al or 0) > 0 else "-"
                bakiye_str = fmt(bakiye)

            # Bu hareketin satışa ait olup olmadığını kontrol et → ▶ göster
            iid = f"hareket_{i}"
            tree_text = ""
            if tip in ("Satış", "ETA Satış") and ev:
                s_var = self.db.fetch_one("SELECT id FROM satis WHERE belge_no=%s", (ev,))
                if s_var:
                    iid = f"satis_{s_var[0]}"
                    tree_text = "▶"

            try:
                self.tree.insert("", "end", iid=iid, text=tree_text, values=(
                    tarih or "", ev, tip or "", detay,
                    borc_str, alacak_str, bakiye_str
                ), tags=(tag,))
            except Exception:
                self.tree.insert("", "end", text=tree_text, values=(
                    tarih or "", ev, tip or "", detay,
                    borc_str, alacak_str, bakiye_str
                ), tags=(tag,))
                continue

            # Expandable satışlarda dummy child ekle
            if iid.startswith("satis_"):
                self.tree.insert(iid, "end",
                    iid=f"dummy_{iid}",
                    values=("yükleniyor...", "", "", "", "", "", ""),
                    tags=("urun",))
                # Daha önce açılmış mı?
                if iid in self.acik_satislar:
                    self._cocuklari_yukle(iid)
                    self.tree.item(iid, open=True, text="▼")

        renk = "red" if bakiye > 0 else ("green" if bakiye < 0 else "black")
        durum = "BORÇLU" if bakiye > 0 else ("ALACAKLI" if bakiye < 0 else "BAKİYESİZ")
        self.lbl_bakiye.config(text=f"Güncel Bakiye: {fmt(bakiye)} TL  ({durum})",
                                foreground=renk)

    def _cocuklari_yukle(self, parent_iid):
        """Bir satışın ürünlerini parent altında child olarak ekle."""
        try:
            satis_id = int(parent_iid.replace("satis_", ""))
        except Exception:
            return

        # Mevcut child'ları sil (dummy dahil)
        for c in self.tree.get_children(parent_iid):
            self.tree.delete(c)

        # Ürünleri çek
        kalemler = self.db.fetch_all("""SELECT st.urun_kodu, st.urun_adi, sk.miktar, sk.birim,
            sk.birim_fiyat, sk.tutar, sk.sevk_durumu, sk.sevk_edilen, sk.iade_edilen
            FROM satis_kalem sk LEFT JOIN stok st ON st.id=sk.urun_id
            WHERE sk.satis_id=%s""", (satis_id,))

        if kalemler:
            self.tree.insert(parent_iid, "end",
                values=("📦 ÜRÜNLER", "", "", "", "", "", ""),
                tags=("alt_baslik",))
            for k in kalemler:
                kod, ad, miktar, birim, fiyat, tutar, sevk_d, sevk_e, iade_e = k
                ad_str = f"{kod or '-'} - {ad or '-'}"
                if iade_e and iade_e > 0:
                    ad_str += f" [İade: {fmt(iade_e)}]"
                self.tree.insert(parent_iid, "end", text="  ",
                    values=("",
                            ad_str,
                            f"{fmt(miktar)} {birim or 'AD'}",
                            f"Birim: {fmt(fiyat or 0)}  Tutar: {fmt(tutar or 0)} TL",
                            "", "", ""),
                    tags=("urun",))

        # Sevkiyat bilgisi
        sevk = self.db.fetch_one("""SELECT planlanan_tarih, gerceklesen_tarih, durum, notlar
            FROM sevkiyat WHERE satis_id=%s ORDER BY id DESC LIMIT 1""", (satis_id,))
        if sevk:
            plan, gercek, sv_durum, sv_not = sevk
            metin = f"🚚 Sevkiyat: {sv_durum}"
            if plan and plan != gercek:
                metin += f"  ·  Planlanan: {plan}"
            if gercek:
                metin += f"  ·  Gerçekleşen: {gercek}"
            if sv_not:
                metin += f"  ·  Not: {sv_not}"
            self.tree.insert(parent_iid, "end",
                values=(metin, "", "", "", "", "", ""),
                tags=("alt_baslik",))

    def _satis_acildi(self, event=None):
        sel = self.tree.focus()
        if not sel or not sel.startswith("satis_"):
            return
        self.acik_satislar.add(sel)
        self._cocuklari_yukle(sel)
        self.tree.item(sel, text="▼")

    def _satis_kapandi(self, event=None):
        sel = self.tree.focus()
        if not sel or not sel.startswith("satis_"):
            return
        self.acik_satislar.discard(sel)
        # Çocukları sil, dummy tekrar ekle
        for c in self.tree.get_children(sel):
            self.tree.delete(c)
        self.tree.insert(sel, "end",
            iid=f"dummy_{sel}",
            values=("yükleniyor...", "", "", "", "", "", ""),
            tags=("urun",))
        self.tree.item(sel, text="▶")

    def _satis_detay_ac(self, event=None):
        """Çift tık ile satış detay penceresini aç."""
        sel = self.tree.selection()
        if not sel:
            return
        item = sel[0]
        # Eğer alt satırsa parent'a çık
        if not item.startswith("satis_"):
            par = self.tree.parent(item)
            if par.startswith("satis_"):
                item = par
            else:
                return
        try:
            satis_id = int(item.replace("satis_", ""))
        except Exception:
            return
        SatisDetayWindow(self, self.db, satis_id, self.app)



# =====================================================
# SATIŞ MODÜLÜ
# =====================================================
class SatisFrame(ttk.Frame):
    def __init__(self, parent, db, app):
        super().__init__(parent)
        self.db = db
        self.app = app
        self.kalemler = []
        self.editing_row = None
        # Yetkiler tek noktada topla - widget olusturmada kullanilacak
        self.yetki_yaz = db.yetki_var("satis_yaz")
        self.yetki_sil = db.yetki_var("satis_sil")
        self.yetki_iptal = db.yetki_var("satis_iptal")
        self.yetki_iade = db.yetki_var("satis_iade")
        self.yetki_tahsilat = db.yetki_var("tahsilat_yaz")
        self.yetki_odeme = db.yetki_var("odeme_durumu_degistir")
        self.create_widgets()
        self.refresh_combos()

    def create_widgets(self):
        # Alt sekmeler: Yeni Satış (yetki gerektirir) | Eski Satışlar (herkes)
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=5, pady=5)
        self.tab_yeni = ttk.Frame(self.notebook)
        self.tab_eski = ttk.Frame(self.notebook)
        if self.yetki_yaz:
            self.notebook.add(self.tab_yeni, text="Yeni Satış")
        self.notebook.add(self.tab_eski, text="Eski Satışlar")
        self.notebook.bind("<<NotebookTabChanged>>", self._alt_tab_degisti)

        # === YENİ SATIŞ SEKMESİ (eski içerik buraya geliyor) ===
        ust = ttk.LabelFrame(self.tab_yeni, text="Satış Bilgileri (F2: Yeni · Ctrl+Enter: Tamamla)", padding=8)
        ust.pack(fill="x", padx=10, pady=5)

        ttk.Label(ust, text="Satış Tipi:").grid(row=0, column=0, sticky="w", padx=5)
        self.cb_tip = ttk.Combobox(ust, values=SATIS_TIPLERI, width=22, state="readonly")
        self.cb_tip.grid(row=0, column=1, padx=5, pady=2)
        self.cb_tip.set(SATIS_TIPLERI[1])
        self.cb_tip.bind("<<ComboboxSelected>>", lambda e: self.tip_degisti())

        # Tevkifat uygulanmasın onay kutusu - Faturalıda 12.000 TL üzerinde
        # bile tevkifat hesaplanmasın (plaka, boyalı sac vb. ürünler için)
        self.var_tev_yok = tk.IntVar(value=0)
        self.chk_tev_yok = ttk.Checkbutton(ust,
            text="⚠ Tevkifat Uygulama",
            variable=self.var_tev_yok,
            command=self.hesapla_toplam)
        self.chk_tev_yok.grid(row=1, column=0, columnspan=2, sticky="w", padx=5, pady=(2, 0))

        ttk.Label(ust, text="Müşteri:").grid(row=0, column=2, sticky="w", padx=15)
        self.cb_musteri = ttk.Combobox(ust, width=40)
        self.cb_musteri.grid(row=0, column=3, padx=5, pady=2)
        musteri_combo_bagla(self)
        ttk.Button(ust, text="+ Yeni Müşteri", command=self.hizli_musteri).grid(row=0, column=4, padx=5)

        ttk.Label(ust, text="Tarih:").grid(row=0, column=5, sticky="w", padx=15)
        self.e_tarih = ttk.Entry(ust, width=15)
        self.e_tarih.grid(row=0, column=6, padx=5)
        self.e_tarih.insert(0, datetime.now().strftime("%Y-%m-%d"))
        self._form_gezinme_widgets = [self.cb_tip, self.cb_musteri, self.e_tarih]
        form_klavye_gezinme_bagla(self._form_gezinme_widgets)

        self.lbl_kdv_durum = ttk.Label(ust, text="", foreground="darkblue", font=("Arial", 9))
        self.lbl_kdv_durum.grid(row=1, column=0, columnspan=7, sticky="w", padx=5, pady=2)

        kalem_frame = ttk.LabelFrame(self.tab_yeni,
            text="Satış Kalemleri — Tıkla ve yaz (Excel gibi) · Tab/Enter: sonraki hücre · Esc: iptal",
            padding=5)
        kalem_frame.pack(fill="both", expand=True, padx=10, pady=5)

        cols = ("no", "urun", "stok", "birim", "miktar", "kg_adet", "onerilen", "fiyat", "isk_oran", "tutar")
        self.tree = ttk.Treeview(kalem_frame, columns=cols, show="headings", height=12)
        for c, t, w, a in [
            ("no", "#", 35, "center"), ("urun", "Ürün", 320, "w"),
            ("stok", "Mevcut", 75, "e"), ("birim", "Birim", 55, "center"),
            ("miktar", "Adet / Miktar", 95, "e"), ("kg_adet", "KG", 80, "e"),
            ("onerilen", "Önerilen Satış", 105, "e"),
            ("fiyat", "Yazılan Fiyat", 95, "e"),
            ("isk_oran", "Gerç. İsk.", 80, "e"),
            ("tutar", "Tutar", 110, "e"),
        ]:
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor=a)
        self.tree.pack(fill="both", expand=True, side="left")
        sb = ttk.Scrollbar(kalem_frame, orient="vertical", command=self.tree.yview)
        sb.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=sb.set)
        # Zebra şeritleri - dolu satırlar koyu/mavi, boş satırlar açık gri
        self.tree.tag_configure("dolu_tek", background="#FFFFFF")
        self.tree.tag_configure("dolu_cift", background="#E3F2FD")  # açık mavi
        self.tree.tag_configure("bos_tek", background="#FAFAFA", foreground="#9E9E9E")
        self.tree.tag_configure("bos_cift", background="#EEEEEE", foreground="#9E9E9E")
        self.tree.bind("<Double-1>", self.on_double_click)
        self.tree.bind("<Return>", self.on_double_click)
        self.tree.bind("<Delete>", lambda e: self.kalem_sil())

        # Excel-tarzı inline cell editor (urun, miktar, fiyat sütunlarında)
        # NOT: Çift tık ile eski dialog hala çalışıyor (yedek olarak)
        self.inline_editor = InlineKalemEditor(self)

        btn_kalem = ttk.Frame(self.tab_yeni)
        btn_kalem.pack(fill="x", padx=10)
        ttk.Button(btn_kalem, text="+ Yeni Satır", command=self.yeni_satir).pack(side="left", padx=3)
        ttk.Button(btn_kalem, text="Seçili Satırı Sil (Del)", command=self.kalem_sil).pack(side="left", padx=3)

        toplam = ttk.LabelFrame(self.tab_yeni, text="Tutarlar", padding=10)
        toplam.pack(fill="x", padx=10, pady=5)

        self.lbl_ara = ttk.Label(toplam, text="Ara Toplam: 0,00 TL", font=("Arial", 11))
        self.lbl_ara.grid(row=0, column=0, padx=12, sticky="w")
        self.lbl_kdv = ttk.Label(toplam, text="KDV: 0,00 TL", font=("Arial", 11))
        self.lbl_kdv.grid(row=0, column=1, padx=12, sticky="w")
        self.lbl_tev = ttk.Label(toplam, text="Tevkifat: 0,00 TL", font=("Arial", 11), foreground="red")
        self.lbl_tev.grid(row=0, column=2, padx=12, sticky="w")
        self.lbl_genel = ttk.Label(toplam, text="Genel Toplam: 0,00 TL",
                                   font=("Arial", 11), foreground="blue")
        self.lbl_genel.grid(row=0, column=3, padx=12, sticky="w")
        self.lbl_odenecek = ttk.Label(toplam, text="ÖDENECEK: 0,00 TL",
                                       font=("Arial", 13, "bold"), foreground="darkgreen")
        self.lbl_odenecek.grid(row=0, column=4, padx=20, sticky="w")
        self.lbl_teorik_kg = ttk.Label(toplam, text="≈ Toplam: - kg",
                                       font=("Arial", 10, "bold"), foreground="#7B1FA2")
        self.lbl_teorik_kg.grid(row=0, column=5, padx=12, sticky="w")

        btn = ttk.Frame(self.tab_yeni)
        btn.pack(fill="x", padx=10, pady=8)
        ttk.Button(btn, text="Yeni Satış (F2)", command=self.yeni_satis).pack(side="left", padx=3)
        ttk.Button(btn, text="Satışı Tamamla (Ctrl+Enter)",
                   command=self.satis_tamamla).pack(side="left", padx=3)
        ttk.Button(btn, text="PDF Önizleme",
                   command=self.pdf_olustur).pack(side="left", padx=3)
        ttk.Button(btn, text="🖨 Sevk Kağıdı Yazdır",
                   command=self.sevk_kagidi_yazdir_form).pack(side="left", padx=3)

        # === ESKİ SATIŞLAR SEKMESİ ===
        self._eski_widgets()

        self.tip_degisti()
        for _ in range(3):
            self.yeni_satir()

    def _eski_widgets(self):
        # Filtreler
        f = ttk.Frame(self.tab_eski, padding=8)
        f.pack(fill="x")
        ttk.Label(f, text="Tarih Aralığı:").pack(side="left", padx=(5, 3))
        self.e_es_bas = ttk.Entry(f, width=12)
        self.e_es_bas.pack(side="left", padx=2)
        ttk.Label(f, text=" — ").pack(side="left")
        self.e_es_son = ttk.Entry(f, width=12)
        self.e_es_son.pack(side="left", padx=2)
        ttk.Label(f, text="(YYYY-AA-GG, boş bırakılabilir)", foreground="gray").pack(side="left", padx=5)

        ttk.Label(f, text="   Müşteri/Belge:").pack(side="left", padx=(15, 3))
        self.e_es_arama = ttk.Entry(f, width=22)
        self.e_es_arama.pack(side="left", padx=3)
        self.e_es_arama.bind("<KeyRelease>", lambda e: self.eski_yukle())

        ttk.Label(f, text="Tip:").pack(side="left", padx=(10, 3))
        self.cb_es_tip = ttk.Combobox(f, values=["(Tümü)", "Faturalı", "Faturasız"],
                                       width=15, state="readonly")
        self.cb_es_tip.pack(side="left", padx=3)
        self.cb_es_tip.set("(Tümü)")
        self.cb_es_tip.bind("<<ComboboxSelected>>", lambda e: self.eski_yukle())

        ttk.Label(f, text="Durum:").pack(side="left", padx=(10, 3))
        self.cb_es_durum = ttk.Combobox(f, values=["(Tümü)", "Aktif", "İptal"],
                                          width=10, state="readonly")
        self.cb_es_durum.pack(side="left", padx=3)
        self.cb_es_durum.set("Aktif")
        self.cb_es_durum.bind("<<ComboboxSelected>>", lambda e: self.eski_yukle())

        ttk.Button(f, text="🔄 Yenile", command=self.eski_yukle).pack(side="left", padx=8)

        # Liste
        list_frame = ttk.LabelFrame(self.tab_eski,
            text="Eski Satışlar — Çift tıkla detayı aç", padding=5)
        list_frame.pack(fill="both", expand=True, padx=10, pady=5)

        cols = ("id", "belge", "tarih", "musteri", "tip", "kaynak",
                "ara", "kdv", "tev", "odenecek", "sevk", "durum")
        self.tree_eski = ttk.Treeview(list_frame, columns=cols, show="headings", height=18)
        for c, t, w, a in [
            ("id", "ID", 40, "center"), ("belge", "Belge No", 185, "w"),
            ("tarih", "Tarih", 130, "w"), ("musteri", "Müşteri", 200, "w"),
            ("tip", "Tip", 100, "w"), ("kaynak", "Kaynak", 75, "center"),
            ("ara", "Ara", 95, "e"), ("kdv", "KDV", 85, "e"),
            ("tev", "Tevkifat", 85, "e"),
            ("odenecek", "Ödenecek", 100, "e"),
            ("sevk", "Sevk", 110, "center"),
            ("durum", "Durum", 75, "center")
        ]:
            self.tree_eski.heading(c, text=t,
                                    command=lambda cc=c: self._eski_sirala(cc))
            self.tree_eski.column(c, width=w, anchor=a)
        self.tree_eski.pack(fill="both", expand=True, side="left")
        sb_e = ttk.Scrollbar(list_frame, orient="vertical", command=self.tree_eski.yview)
        sb_e.pack(side="right", fill="y")
        self.tree_eski.configure(yscrollcommand=sb_e.set)
        self.tree_eski.tag_configure("iptal", background="#FFCDD2")
        self.tree_eski.tag_configure("eta", background="#E1F5FE")
        self.tree_eski.tag_configure("bekleyen", background="#FFE0B2")
        self.tree_eski.tag_configure("kismi", background="#FFF9C4")
        self.tree_eski.tag_configure("tamam", background="#C8E6C9")
        self.tree_eski.bind("<Double-1>", self._eski_detay_ac)

        # Özet
        self.lbl_eski_ozet = ttk.Label(self.tab_eski, text="",
                                        font=("Arial", 10, "bold"))
        self.lbl_eski_ozet.pack(fill="x", padx=10, pady=3)

        # Aksiyon butonları - yetkiye gore
        btn = ttk.Frame(self.tab_eski)
        btn.pack(fill="x", padx=10, pady=8)
        ttk.Button(btn, text="📜 Detayı Göster", command=self._eski_detay_ac).pack(side="left", padx=3)
        ttk.Button(btn, text="📄 PDF Çıktısı Al", command=self._eski_pdf).pack(side="left", padx=3)
        if self.yetki_iptal:
            ttk.Button(btn, text="🗑 Seçili Satışı İptal Et", command=self._eski_iptal).pack(side="left", padx=3)

        self._eski_sort_col = "tarih"
        self._eski_sort_reverse = True

    def _alt_tab_degisti(self, event=None):
        try:
            # "Eski Satislar" sekmesinin gercek index'i: Yeni Satis yetkisi varsa 1, yoksa 0
            secili = self.notebook.select()
            if secili and self.notebook.nametowidget(secili) is self.tab_eski:
                self.eski_yukle()
        except Exception:
            return

    def eski_yukle(self):
        try:
            for r in self.tree_eski.get_children():
                self.tree_eski.delete(r)
        except Exception:
            return

        bas = self.e_es_bas.get().strip()
        son = self.e_es_son.get().strip()
        arama = self.e_es_arama.get().strip()
        tip = self.cb_es_tip.get()
        durum = self.cb_es_durum.get()

        q = """SELECT s.id, s.belge_no, s.tarih,
            COALESCE(m.unvan, '(Silinmiş)'), s.satis_tipi, s.kaynak,
            s.ara_toplam, s.kdv_tutari, s.tevkifat_tutari, s.odenecek, s.durum,
            (SELECT sevk_durumu FROM satis_kalem WHERE satis_id=s.id LIMIT 1) AS sk_durum,
            (SELECT COUNT(*) FROM satis_kalem WHERE satis_id=s.id AND sevk_edilen >= miktar) AS tam,
            (SELECT COUNT(*) FROM satis_kalem WHERE satis_id=s.id) AS toplam_k
            FROM satis s LEFT JOIN musteri m ON m.id=s.musteri_id WHERE 1=1"""
        params = []
        if bas:
            q += " AND substr(s.tarih,1,10) >= %s"
            params.append(bas)
        if son:
            q += " AND substr(s.tarih,1,10) <= %s"
            params.append(son)
        if tip and tip != "(Tümü)":
            q += " AND s.satis_tipi = %s"
            params.append(tip)
        if durum and durum != "(Tümü)":
            q += " AND s.durum = %s"
            params.append(durum)
        if arama:
            q += " AND (m.unvan ILIKE %s OR s.belge_no ILIKE %s)"
            params += [f"%{arama}%", f"%{arama}%"]
        q += " ORDER BY s.id DESC LIMIT 500"

        rows = self.db.fetch_all(q, tuple(params))
        toplam_satis = 0
        toplam_tutar = 0
        for r in rows:
            satis_id, belge, tarih, musteri, s_tip, kaynak, ara, kdv, tev, odenecek, drm, _, tam, top_k = r
            if drm == "İptal":
                tag = "iptal"
                sevk_str = "İptal"
            elif top_k == 0:
                tag = ""
                sevk_str = "-"
            elif tam == top_k:
                tag = "tamam" if kaynak != "ETA" else "eta"
                sevk_str = "✓ Tamamlandı"
            elif tam > 0:
                tag = "kismi"
                sevk_str = f"Kısmi ({tam}/{top_k})"
            else:
                tag = "bekleyen"
                sevk_str = "Bekliyor"

            self.tree_eski.insert("", "end", iid=str(satis_id), values=(
                satis_id, belge, tarih[:16] if tarih else "", musteri,
                s_tip or "", kaynak or "Manuel",
                fmt(ara or 0), fmt(kdv or 0), fmt(tev or 0), fmt(odenecek or 0),
                sevk_str, drm
            ), tags=(tag,))
            if drm == "Aktif":
                toplam_satis += 1
                toplam_tutar += odenecek or 0

        self.lbl_eski_ozet.config(
            text=f"Toplam: {len(rows)} kayıt  ·  Aktif: {toplam_satis}  ·  Toplam Ödenecek: {fmt(toplam_tutar)} TL")

    def _eski_sirala(self, col):
        if self._eski_sort_col == col:
            self._eski_sort_reverse = not self._eski_sort_reverse
        else:
            self._eski_sort_col = col
            self._eski_sort_reverse = False
        items = [(self.tree_eski.set(k, col), k) for k in self.tree_eski.get_children('')]
        # Sayısal mı yoksa metin mi?
        try:
            items.sort(key=lambda t: parse_num(t[0]) if t[0] else 0, reverse=self._eski_sort_reverse)
        except Exception:
            items.sort(reverse=self._eski_sort_reverse)
        for index, (_, k) in enumerate(items):
            self.tree_eski.move(k, '', index)

    def _eski_detay_ac(self, event=None):
        sel = self.tree_eski.selection()
        if not sel:
            messagebox.showwarning("Uyarı", "Bir satış seçin.")
            return
        try:
            satis_id = int(sel[0])
        except Exception:
            return
        SatisDetayWindow(self, self.db, satis_id, self.app)

    def _eski_pdf(self):
        sel = self.tree_eski.selection()
        if not sel:
            messagebox.showwarning("Uyarı", "Bir satış seçin.")
            return
        try:
            satis_id = int(sel[0])
        except Exception:
            return
        # Mevcut PDF metodunu kullan
        self._pdf_olustur(satis_id)

    def _eski_iptal(self):
        # Yetki kontrolu (buton zaten gizli olmali ama savunmaci)
        if not self.db.yetki_var("satis_iptal"):
            messagebox.showwarning("Yetkisiz İşlem",
                "Satış iptal etme yetkiniz yok.\nBu işlemi sadece admin ve yöneticiler yapabilir.")
            return
        sel = self.tree_eski.selection()
        if not sel:
            messagebox.showwarning("Uyarı", "Bir satış seçin.")
            return
        try:
            satis_id = int(sel[0])
        except Exception:
            return
        v = self.tree_eski.item(sel[0])["values"]
        if v[11] == "İptal":
            messagebox.showinfo("Bilgi", "Zaten iptal edilmiş.")
            return
        if not messagebox.askyesno("Onay",
            "Satış iptal edilecek.\n• Sevk edilenler stoğa iade\n• Rezervler kaldırılacak\n"
            "• Cari hareketi silinecek\n• Stok hareketleri silinecek\n\nDevam?"):
            return

        # TRANSACTION: iptal atomik
        try:
            with self.db.transaction():
                belge = self.db.fetch_one("SELECT belge_no FROM satis WHERE id=%s", (satis_id,))
                for k in self.db.fetch_all("""SELECT urun_id, miktar, sevk_durumu, sevk_edilen, adet_miktar FROM satis_kalem WHERE satis_id=%s""",
                                            (satis_id,)):
                    urun_id, miktar, sevk_durum, sevk_edilen, adet_miktar = k
                    if (sevk_edilen or 0) > 0:
                        stok_iade = oranli_stok_miktari(sevk_edilen, miktar, adet_miktar)
                        self.db.execute("UPDATE stok SET miktar = miktar + %s WHERE id=%s",
                                        (stok_iade, urun_id))
                    kalan_rezerv = oranli_stok_miktari(
                        (miktar or 0) - (sevk_edilen or 0), miktar, adet_miktar)
                    if kalan_rezerv > 0:
                        self.db.execute("UPDATE stok SET rezerv = rezerv - %s WHERE id=%s",
                                        (kalan_rezerv, urun_id))
                if belge:
                    self.db.execute("DELETE FROM cari_hareket WHERE evrak_no=%s", (belge[0],))
                    self.db.execute("DELETE FROM stok_hareket WHERE evrak_no=%s", (belge[0],))
                self.db.execute("UPDATE sevkiyat SET durum='İptal' WHERE satis_id=%s", (satis_id,))
                self.db.execute("UPDATE satis SET durum='İptal' WHERE id=%s", (satis_id,))
        except Exception as ex:
            messagebox.showerror("İptal Hatası",
                f"Satış iptal edilemedi, tüm işlemler geri alındı.\n\nHata: {ex}\n\n"
                f"Veriler güvende.")
            return

        messagebox.showinfo("Başarılı", "Satış iptal edildi.")
        self.app.refresh_all()
        self.eski_yukle()

    def tip_degisti(self):
        tip = self.cb_tip.get()
        kdv_or = parse_num(self.db.ayar_al("kdv_orani", "0.20"))
        esik = parse_num(self.db.ayar_al("tevkifat_esigi", "12000"))
        pay = self.db.ayar_al("tevkifat_orani_pay", "5")
        payda = self.db.ayar_al("tevkifat_orani_payda", "10")
        if tip == "Faturasız":
            metin = "ℹ Faturasız satış: KDV %0. Kapsam ürünlerde max kg × liste fiyatı, diğerlerinde eski faturasız fiyat uygulanır."
        elif tip == "Stok Düşme Formu":
            metin = "ℹ Stok Düşme Formu: ödeme ve KDV yok, sadece stok hareketi."
        else:
            metin = (f"ℹ Faturalı: KDV %{int(kdv_or*100)}. "
                     f"Kapsam ürünlerde adet yazılır, KG otomatik hesaplanır ve kantardan sonra düzenlenebilir. "
                     f"Genel toplam {fmt(esik,0)} TL'yi aşarsa otomatik {pay}/{payda} tevkifat uygulanır.")
        self.lbl_kdv_durum.config(text=metin)
        if hasattr(self, "tree"):
            if tip == "Faturalı":
                self.tree.heading("miktar", text="Adet / Miktar")
                self.tree.column("kg_adet", width=80, minwidth=60, stretch=True)
                self.tree.heading("kg_adet", text="KG")
            else:
                self.tree.heading("miktar", text="Miktar")
                self.tree.column("kg_adet", width=0, minwidth=0, stretch=False)
                self.tree.heading("kg_adet", text="")
        # Tevkifat checkbox sadece Faturalı'da anlamlı (SatisFrame)
        if hasattr(self, "chk_tev_yok"):
            if tip == "Faturalı":
                self.chk_tev_yok.grid()
            else:
                self.chk_tev_yok.grid_remove()
                self.var_tev_yok.set(0)
        # Mevcut kalemleri yeni tipe göre yeniden fiyatlandır (faturasız↔faturalı
        # geçişinde fiyat ve birim/kg satış mantığı değişebilir)
        if getattr(self, "kalemler", None) and getattr(self, "urunler", None):
            kalemleri_tipe_gore_yeniden_fiyatlandir(
                self.kalemler, self.urunler, self.db, tip)
            if hasattr(self, "tree"):
                self.refresh_kalem_list()
        self.hesapla_toplam()

    def refresh_combos(self):
        secili_id = musteri_combo_secili_id(self)
        self.musteriler_tum = self.db.fetch_all(
            "SELECT id, unvan, eta_cari_kodu, yetkili FROM musteri ORDER BY unvan")
        if secili_id and musteri_combo_sec(self, secili_id):
            pass
        else:
            musteri_combo_yenile(self)
        self.urunler = self.db.fetch_all("""SELECT id, urun_kodu, urun_adi, kategori, 'AD',
            min_agirlik, max_agirlik, liste_fiyati, iskonto, miktar, rezerv, alti_metre
            FROM stok ORDER BY urun_adi""")

    def hizli_musteri(self):
        dlg = tk.Toplevel(self)
        dlg.title("Yeni Müşteri (Hızlı)")
        dlg.geometry("400x200")
        dlg.transient(self.winfo_toplevel())
        dlg.grab_set()
        ttk.Label(dlg, text="Ünvan:", font=("Arial", 10)).pack(pady=5)
        e_un = ttk.Entry(dlg, width=40)
        e_un.pack(pady=3)
        e_un.focus_set()
        ttk.Label(dlg, text="Telefon:").pack(pady=2)
        e_tel = ttk.Entry(dlg, width=40)
        e_tel.pack(pady=3)
        def kaydet():
            unvan = e_un.get().strip()
            if not unvan:
                messagebox.showwarning("Uyarı", "Ünvan boş olamaz!", parent=dlg)
                return
            telefon = e_tel.get().strip()
            if not telefon_gecerli_mi(telefon):
                messagebox.showwarning("Uyarı", "Telefon numarası zorunludur!", parent=dlg)
                e_tel.focus_set()
                return
            if not musteri_telefon_uyarisi(dlg, self.db, telefon):
                e_tel.focus_set()
                return
            self.db.execute("INSERT INTO musteri (unvan, telefon) VALUES (%s,%s)",
                            (unvan, telefon))
            self.refresh_combos()
            yeni = self.db.fetch_one("SELECT id FROM musteri WHERE unvan=%s ORDER BY id DESC LIMIT 1", (unvan,))
            if yeni:
                musteri_combo_sec(self, yeni[0])
            self.app.refresh_all()
            dlg.destroy()
        ttk.Button(dlg, text="Kaydet", command=kaydet).pack(pady=10)
        e_un.bind("<Return>", lambda ev: e_tel.focus_set())
        e_tel.bind("<Return>", lambda ev: kaydet())

    def yeni_satir(self):
        self.kalemler.append({
            "urun_id": None, "kod": "", "ad": "", "birim": "", "agirlik": 0,
            "miktar": 0, "fiyat": 0, "tutar": 0, "stok": 0,
            "onerilen_fiyat": 0, "baz_fiyat": 0,
            "kg_satis": False, "max_agirlik": 0, "adet_miktar": 0, "kg_miktar": 0
        })
        self.refresh_kalem_list()

    def refresh_kalem_list(self):
        for r in self.tree.get_children():
            self.tree.delete(r)
        for i, k in enumerate(self.kalemler, 1):
            kg_miktar = kalem_kg_metni(k)
            # Zebra: tek/çift satır + dolu/boş kombinasyonu
            zebra = "cift" if i % 2 == 0 else "tek"
            tag = f"dolu_{zebra}" if k["urun_id"] else f"bos_{zebra}"
            urun_text = f"{k['kod']} - {k['ad']}" if k["urun_id"] else "(Tıkla ve ürün adı/kodu yaz)"
            self.tree.insert("", "end", values=(
                i, urun_text,
                fmt(k["stok"], 0) if k["urun_id"] else "",
                k["birim"], fmt(k["miktar"]) if k["miktar"] else "",
                kg_miktar,
                fmt(k.get("onerilen_fiyat", 0)) if k.get("onerilen_fiyat") else "",
                fmt(k["fiyat"]) if k["fiyat"] else "",
                kalem_iskonto_orani(k),
                fmt(k["tutar"]) if k["tutar"] else ""
            ), tags=(tag,))

    def on_double_click(self, event):
        sel = self.tree.selection()
        if not sel:
            return
        idx = self.tree.index(sel[0])
        if idx >= len(self.kalemler):
            return
        self.editing_row = idx
        KalemEditDialog(self, self.kalemler[idx], self.urunler,
                         self.cb_tip.get(), self.db, self.kalem_kaydet)

    def kalem_kaydet(self, idx, yeni_kalem):
        self.kalemler[idx] = yeni_kalem
        self.refresh_kalem_list()
        self.hesapla_toplam()
        if idx == len(self.kalemler) - 1 and yeni_kalem["urun_id"]:
            self.yeni_satir()

    def kalem_sil(self):
        sel = self.tree.selection()
        if not sel:
            return
        idx = self.tree.index(sel[0])
        if idx < len(self.kalemler):
            del self.kalemler[idx]
            self.refresh_kalem_list()
            self.hesapla_toplam()

    def hesapla_toplam(self):
        ara = sum((k["tutar"] or 0) for k in self.kalemler if k.get("urun_id"))
        tip = self.cb_tip.get()
        tev_yok = bool(self.var_tev_yok.get())
        kdv, tev, genel, odenecek, _ = hesapla_kdv_tevkifat(ara, tip, self.db, tev_yok)
        self.lbl_ara.config(text=f"Ara Toplam: {fmt(ara)} TL")
        self.lbl_kdv.config(text=f"KDV: {fmt(kdv)} TL")
        if tev_yok and tip == "Faturalı":
            self.lbl_tev.config(text="Tevkifat: UYGULANMIYOR", foreground="orange")
        else:
            self.lbl_tev.config(text=f"Tevkifat: {fmt(tev)} TL", foreground="red")
        self.lbl_genel.config(text=f"Genel Toplam: {fmt(genel)} TL")
        self.lbl_odenecek.config(text=f"ÖDENECEK: {fmt(odenecek)} TL")
        self.lbl_teorik_kg.config(text=kalem_teorik_kg_ozeti(self.kalemler))
        return ara, kdv, tev, genel, odenecek

    def yeni_satis(self):
        # Alt sekmeyi Yeni Satış'a getir
        try:
            self.notebook.select(self.tab_yeni)
        except Exception:
            pass
        if any(k.get("urun_id") for k in self.kalemler):
            if not messagebox.askyesno("Onay", "Mevcut satış silinecek, devam edilsin mi?"):
                return
        self.kalemler.clear()
        self.cb_musteri.set("")
        self.cb_tip.set(SATIS_TIPLERI[1])
        self.var_tev_yok.set(0)
        self.e_tarih.delete(0, tk.END)
        self.e_tarih.insert(0, datetime.now().strftime("%Y-%m-%d"))
        for _ in range(3):
            self.yeni_satir()
        self.hesapla_toplam()
        self.refresh_combos()

    def satis_tamamla(self):
        # Savunmaci yetki kontrolu (Yeni Satis sekmesi zaten gizli olmali)
        if not self.db.yetki_var("satis_yaz"):
            messagebox.showwarning("Yetkisiz İşlem",
                "Yeni satış oluşturma yetkiniz yok.\n"
                "Bu işlemi sadece admin, yönetici ve satış kullanıcıları yapabilir.")
            return
        gecerli = [k for k in self.kalemler if k.get("urun_id")]
        if not gecerli:
            messagebox.showwarning("Uyarı", "En az bir kalem ekleyin!")
            return
        musteri_id = musteri_combo_secili_id(self)
        if not musteri_id:
            messagebox.showwarning("Uyarı", "Müşteri seçin!")
            return
        ara, kdv, tev, genel, odenecek = self.hesapla_toplam()
        tarih_str = self.e_tarih.get().strip() + " " + datetime.now().strftime("%H:%M:%S")
        belge_no = islem_belge_no_uret(
            self.db, "ISL", getattr(self.app, "current_user", None), "satis")
        tip = self.cb_tip.get()

        sevk_bilgi = SevkTarihDialog(self).goster()
        if sevk_bilgi is None:
            return

        # TRANSACTION: Tüm satış işlemi atomik. Yarıda kalırsa hiçbir şey kaydedilmez.
        try:
            with self.db.transaction():
                cur = self.db.execute("""INSERT INTO satis (belge_no, tarih, musteri_id, satis_tipi,
                    ara_toplam, kdv_tutari, tevkifat_tutari, genel_toplam, odenecek, kaynak,
                    tevkifat_uygulanmasin)
                    VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s) RETURNING id""",
                    (belge_no, tarih_str, musteri_id, tip, ara, kdv, tev, genel, odenecek, "Manuel",
                     int(self.var_tev_yok.get())))
                satis_id = cur.fetchone()[0]

                for k in gecerli:
                    stok_miktar = kalem_stok_miktari(k)
                    kg_miktar = kalem_fiyat_miktari(k) if k.get("kg_satis") else 0
                    cur2 = self.db.execute("""INSERT INTO satis_kalem (satis_id, urun_id, miktar, birim, adet_miktar, kg_miktar, birim_fiyat, tutar)
                        VALUES (%s,%s,%s,%s,%s,%s,%s,%s) RETURNING id""", (satis_id, k["urun_id"], k["miktar"], k["birim"],
                            stok_miktar if k.get("kg_satis") else 0, kg_miktar, k["fiyat"], k["tutar"]))
                    sk_id = cur2.fetchone()[0]
                    if sevk_bilgi["mod"] == "bugun":
                        # Hemen stoktan düş
                        self.db.execute("UPDATE stok SET miktar = miktar - %s WHERE id=%s",
                                        (stok_miktar, k["urun_id"]))
                        self.db.execute("UPDATE satis_kalem SET sevk_durumu='Tamamlandı', sevk_edilen=%s, sevk_tarihi=%s WHERE id=%s",
                                        (k["miktar"], date.today().isoformat(), sk_id))
                        # Stok hareketi yaz (çıkan)
                        stok_hareket_kaydet(self.db, k["urun_id"], musteri_id, belge_no, "",
                            f"{tip} satış", 0, stok_miktar, k["fiyat"], tarih_str,
                            kg_miktar, "Satış")
                    else:
                        # Rezerve et
                        self.db.execute("UPDATE stok SET rezerv = rezerv + %s WHERE id=%s",
                                        (stok_miktar, k["urun_id"]))

                if sevk_bilgi["mod"] == "bugun":
                    self.db.execute("""INSERT INTO sevkiyat (satis_id, planlanan_tarih, gerceklesen_tarih, durum, notlar)
                        VALUES (%s,%s,%s,%s,%s)""", (satis_id, date.today().isoformat(), date.today().isoformat(),
                          "Tamamlandı", sevk_bilgi.get("not", "")))
                else:
                    self.db.execute("""INSERT INTO sevkiyat (satis_id, planlanan_tarih, durum, notlar)
                        VALUES (%s,%s,%s,%s)""", (satis_id, sevk_bilgi.get("tarih"), "Beklemede", sevk_bilgi.get("not", "")))

                if tip != "Stok Düşme Formu" and odenecek > 0:
                    self.db.execute("""INSERT INTO cari_hareket (tarih, musteri_id, evrak_no, aciklama, borc, tip)
                        VALUES (%s,%s,%s,%s,%s,%s)""", (tarih_str, musteri_id, belge_no, f"{tip} satış", odenecek, "Satış"))
        except Exception as ex:
            messagebox.showerror("Satış Kayıt Hatası",
                f"Satış kaydedilemedi, tüm işlemler geri alındı.\n\nHata: {ex}\n\n"
                f"Veriler güvende, hiçbir şey bozulmadı. Tekrar deneyin.")
            return

        sevk_msg = "Bugün sevk edildi, stoktan düşüldü." if sevk_bilgi["mod"] == "bugun" \
                   else f"Sevkiyat planlandı: {sevk_bilgi.get('tarih') or 'Belirsiz tarih'} (rezerv aktif)"
        messagebox.showinfo("Başarılı",
            f"Satış kaydedildi!\n\nBelge No: {belge_no}\n"
            f"Ödenecek: {fmt(odenecek)} TL\n\n{sevk_msg}\n\n"
            f"PDF çıktısı veya sevk kağıdı için sonraki ekranda format seçebilirsiniz.\n"
            f"İstemiyorsanız 'İptal' deyin — daha sonra Eski Satışlar'dan da alabilirsiniz.")

        # Format seçimi diyaloğu
        format_tipi = self._pdf_format_sec()
        if format_tipi == "sevk_yazdir":
            self.sevk_kagidi_yazdir_satis(satis_id, parent=self)
        elif format_tipi:
            self._pdf_olustur(satis_id, format_tipi)
        self.yeni_satis()
        self.app.refresh_all()

    def gecmis_goster(self):
        GecmisSatislarWindow(self, self.db, self.app)

    def _pdf_format_sec(self):
        """Fatura/Teklif mi yoksa Sevk Emri mi? Diyaloğu açar, format str döndürür ('fatura'/'sevk') ya da None."""
        dlg = tk.Toplevel(self)
        dlg.title("PDF Formatı Seçin")
        dlg.geometry("430x295")
        dlg.transient(self.winfo_toplevel())
        dlg.grab_set()
        sonuc = {"format": None}

        ttk.Label(dlg, text="Hangi formatta PDF oluşturmak istersiniz?",
                  font=("Arial", 11, "bold")).pack(pady=15)

        def sec_fatura():
            sonuc["format"] = "fatura"
            dlg.destroy()
        def sec_sevk():
            sonuc["format"] = "sevk"
            dlg.destroy()
        def sec_sevk_yazdir():
            sonuc["format"] = "sevk_yazdir"
            dlg.destroy()
        def iptal():
            dlg.destroy()

        f1 = ttk.Frame(dlg)
        f1.pack(pady=5, padx=20, fill="x")
        ttk.Button(f1, text="📄 Fatura / Teklif (fiyatlı)",
                   command=sec_fatura, width=35).pack()
        ttk.Label(f1, text="Tüm fiyatlar, KDV, tevkifat dahil", foreground="gray",
                  font=("Arial", 8)).pack()

        f2 = ttk.Frame(dlg)
        f2.pack(pady=10, padx=20, fill="x")
        ttk.Button(f2, text="🚚 Sevk Emri PDF (A5, fiyatsız)",
                   command=sec_sevk, width=35).pack()
        ttk.Label(f2, text="A5 PDF: sadece ürün, miktar, birim — şoför/depocu için",
                  foreground="gray", font=("Arial", 8)).pack()

        f3 = ttk.Frame(dlg)
        f3.pack(pady=5, padx=20, fill="x")
        ttk.Button(f3, text="🖨 Sevk Kağıdı Yazdır (Bypass)",
                   command=sec_sevk_yazdir, width=35).pack()
        ttk.Label(f3, text="PDF oluşturmadan varsayılan yazıcının bypass/manual kasetine gönderir",
                  foreground="gray", font=("Arial", 8), wraplength=360).pack()

        ttk.Button(dlg, text="İptal", command=iptal, width=15).pack(pady=10)
        dlg.wait_window()
        return sonuc["format"]

    def pdf_olustur(self):
        gecerli = [k for k in self.kalemler if k.get("urun_id")]
        if not gecerli:
            messagebox.showwarning("Uyarı", "Kalem yok!")
            return
        musteri_id = musteri_combo_secili_id(self)
        if not musteri_id:
            messagebox.showwarning("Uyarı", "Müşteri seçin!")
            return
        format_tipi = self._pdf_format_sec()
        if not format_tipi:
            return
        if format_tipi == "sevk_yazdir":
            self.sevk_kagidi_yazdir_form()
            return
        ara, kdv, tev, genel, odenecek = self.hesapla_toplam()
        tip = self.cb_tip.get()
        prefix = "SEVK" if format_tipi == "sevk" else "ISL"
        belge_no = islem_belge_no_uret(
            self.db, prefix, getattr(self.app, "current_user", None))
        tarih = datetime.now().strftime("%d.%m.%Y %H:%M")
        pdf_turu = "sevk" if format_tipi == "sevk" else "satis"
        # Müşteri unvanını al — PDF dosya adına ekleyeceğiz
        m_unvan = None
        try:
            mu = self.db.fetch_one("SELECT unvan FROM musteri WHERE id=%s", (musteri_id,))
            m_unvan = mu[0] if mu else None
        except Exception:
            pass
        path = pdf_kayit_yolu(pdf_turu, f"{belge_no}.pdf", musteri=m_unvan)
        kalemler_pdf = [(k["urun_id"], k["kod"], k["ad"], k["birim"],
                          k["miktar"], k["fiyat"], k["tutar"],
                          kalem_fiyat_miktari(k) if k.get("kg_satis") else 0) for k in gecerli]
        self._pdf_yaz(path, belge_no, tarih, musteri_id,
                       tip, kalemler_pdf, ara, kdv, tev, genel, odenecek, format_tipi)

    def sevk_kagidi_yazdir_form(self):
        gecerli = [k for k in self.kalemler if k.get("urun_id")]
        if not gecerli:
            messagebox.showwarning("Uyarı", "Kalem yok!")
            return
        musteri_id = musteri_combo_secili_id(self)
        if not musteri_id:
            messagebox.showwarning("Uyarı", "Müşteri seçin!")
            return
        belge_no = islem_belge_no_uret(
            self.db, "SEVK", getattr(self.app, "current_user", None))
        tarih = datetime.now().strftime("%d.%m.%Y %H:%M")
        kalemler = [(k["urun_id"], k["kod"], k["ad"], k["birim"],
                     k["miktar"], k["fiyat"], k["tutar"],
                     kalem_fiyat_miktari(k) if k.get("kg_satis") else 0)
                    for k in gecerli]
        sevk_kagidi_dogrudan_yazdir(
            self.db, belge_no, tarih, musteri_id, kalemler, parent=self)

    def sevk_kagidi_yazdir_satis(self, satis_id, parent=None):
        s = self.db.fetch_one("""SELECT belge_no, tarih, musteri_id
            FROM satis WHERE id=%s""", (satis_id,))
        if not s:
            messagebox.showerror("Hata", "Satış kaydı bulunamadı.", parent=parent or self)
            return
        belge_no, tarih_db, musteri_id = s
        try:
            tarih = datetime.strptime(tarih_db, "%Y-%m-%d %H:%M:%S").strftime("%d.%m.%Y %H:%M")
        except Exception:
            tarih = tarih_db
        kalemler = self.db.fetch_all("""SELECT sk.urun_id, st.urun_kodu, st.urun_adi,
            sk.birim, sk.miktar, sk.birim_fiyat, sk.tutar, sk.kg_miktar,
            COALESCE(st.min_agirlik,0), COALESCE(st.max_agirlik,0),
            COALESCE(st.birim_agirlik,0)
            FROM satis_kalem sk LEFT JOIN stok st ON st.id=sk.urun_id
            WHERE sk.satis_id=%s""", (satis_id,))
        sevk_kagidi_dogrudan_yazdir(
            self.db, belge_no, tarih, musteri_id, kalemler, parent=parent or self)

    def _pdf_olustur(self, satis_id, format_tipi=None):
        if not PDF_AVAILABLE:
            return
        if not format_tipi:
            format_tipi = self._pdf_format_sec()
            if not format_tipi:
                return
        s = self.db.fetch_one("""SELECT belge_no, tarih, musteri_id, satis_tipi,
            ara_toplam, kdv_tutari, tevkifat_tutari, genel_toplam, odenecek
            FROM satis WHERE id=%s""", (satis_id,))
        if not s:
            return
        belge_no, tarih_db, musteri_id, tip, ara, kdv, tev, genel, odenecek = s
        try:
            tarih = datetime.strptime(tarih_db, "%Y-%m-%d %H:%M:%S").strftime("%d.%m.%Y %H:%M")
        except Exception:
            tarih = tarih_db
        kalemler = []
        for k in self.db.fetch_all("""SELECT sk.urun_id, st.urun_kodu, st.urun_adi, sk.birim,
                sk.miktar, sk.birim_fiyat, sk.tutar, sk.kg_miktar,
                COALESCE(st.min_agirlik,0), COALESCE(st.max_agirlik,0),
                COALESCE(st.birim_agirlik,0)
            FROM satis_kalem sk LEFT JOIN stok st ON st.id=sk.urun_id WHERE sk.satis_id=%s""", (satis_id,)):
            kalemler.append(k)
        # Sevk emri için belge_no SEVK- öneki ekle
        if format_tipi == "sevk":
            initial = f"SEVK-{belge_no}.pdf"
            pdf_turu = "sevk"
        else:
            initial = f"{belge_no}.pdf"
            pdf_turu = "satis"
        # Müşteri unvanını al — PDF dosya adına ekleyeceğiz
        m_unvan = None
        try:
            mu = self.db.fetch_one("SELECT unvan FROM musteri WHERE id=%s", (musteri_id,))
            m_unvan = mu[0] if mu else None
        except Exception:
            pass
        path = pdf_kayit_yolu(pdf_turu, initial, musteri=m_unvan)
        self._pdf_yaz(path, belge_no, tarih, musteri_id, tip,
                      kalemler, ara, kdv, tev, genel, odenecek, format_tipi)

    def _pdf_yaz(self, path, belge_no, tarih, musteri_id, tip,
                 kalemler, ara, kdv, tev, genel, odenecek, format_tipi="fatura",
                 baslik_override=None, duzenleyen=None):
        """format_tipi: 'fatura' (Fatura/Teklif, fiyatlı) veya 'sevk' (Sevk Emri, fiyatsız)
        baslik_override: 'TEKLİF' verirse fatura yerine TEKLİF yazar"""
        m = self.db.fetch_one("SELECT unvan, yetkili, telefon, adres FROM musteri WHERE id=%s", (musteri_id,))
        unvan = m[0] if m else "-"
        yetkili = m[1] if m else ""
        tel = m[2] if m else ""
        adres = m[3] if m else ""

        firma_unvan = self.db.ayar_al("firma_unvan", DEFAULT_AYARLAR["firma_unvan"])
        firma_tel = self.db.ayar_al("firma_telefon", "")
        firma_adres = self.db.ayar_al("firma_adres", "")
        firma_email = self.db.ayar_al("firma_email", "")
        if duzenleyen is None:
            duzenleyen = getattr(getattr(self, "app", None), "current_user", None)
        duzenleyen_ad, duzenleyen_kod, duzenleyen_satir = pdf_duzenleyen_bilgisi(duzenleyen)

        # Sevk emri A5 (yarı boy), diğerleri A4
        if format_tipi == "sevk":
            sayfa_boyut = SEVK_PDF_A5 or A5
            margin = 0.65*cm
        else:
            sayfa_boyut = A4
            margin = 1.5*cm

        doc = SimpleDocTemplate(path, pagesize=sayfa_boyut,
            leftMargin=margin, rightMargin=margin,
            topMargin=margin, bottomMargin=margin)

        # A5 için fontlar daha küçük, kompakt
        if format_tipi == "sevk":
            title_st = ParagraphStyle("title", fontName=PDF_FONT_BOLD,
                                       fontSize=16, alignment=1, spaceAfter=5)
            sub_st = ParagraphStyle("sub", fontName=PDF_FONT_NAME,
                                     fontSize=10, alignment=1, spaceAfter=3,
                                     textColor=colors.HexColor("#555555"))
            h_st = ParagraphStyle("h", fontName=PDF_FONT_BOLD, fontSize=11, spaceAfter=4)
            n_st = ParagraphStyle("n", fontName=PDF_FONT_NAME, fontSize=10)
        else:
            title_st = ParagraphStyle("title", fontName=PDF_FONT_BOLD,
                                       fontSize=16, alignment=1, spaceAfter=6)
            sub_st = ParagraphStyle("sub", fontName=PDF_FONT_NAME,
                                     fontSize=9, alignment=1, spaceAfter=3,
                                     textColor=colors.HexColor("#555555"))
            h_st = ParagraphStyle("h", fontName=PDF_FONT_BOLD, fontSize=10, spaceAfter=4)
            n_st = ParagraphStyle("n", fontName=PDF_FONT_NAME, fontSize=9)

        elems = []
        if baslik_override:
            baslik = baslik_override
        elif format_tipi == "sevk":
            baslik = "SEVK EMRİ FORMU"
        else:
            baslik = "SATIŞ FORMU" if tip in ("Faturalı", "Faturasız") else "STOK DÜŞME FORMU"

        elems.append(Paragraph(firma_unvan, title_st))
        if firma_adres or firma_tel or firma_email:
            sub_parts = [p for p in [firma_adres, f"Tel: {firma_tel}" if firma_tel else "",
                                       f"E-posta: {firma_email}" if firma_email else ""] if p]
            elems.append(Paragraph(" · ".join(sub_parts), sub_st))
        elems.append(Spacer(1, 0.3*cm))
        elems.append(Paragraph(baslik, ParagraphStyle("baslik", fontName=PDF_FONT_BOLD,
                                                        fontSize=17 if format_tipi == "sevk" else 14,
                                                        alignment=1, spaceAfter=8,
                                                        textColor=colors.HexColor("#37474F"))))
        elems.append(Spacer(1, 0.2*cm))

        bilgi = [
            ["Belge No:", belge_no, "Tarih:", tarih],
            ["Düzenleyen:", duzenleyen_ad, "", ""],
        ]
        if format_tipi == "sevk":
            t = Table(bilgi, colWidths=[1.9*cm, 4.8*cm, 1.6*cm, 5.1*cm])
        else:
            t = Table(bilgi, colWidths=[2.5*cm, 7*cm, 2.5*cm, 5.5*cm])
        t.setStyle(TableStyle([
            ("FONTNAME", (0,0), (-1,-1), PDF_FONT_NAME),
            ("FONTSIZE", (0,0), (-1,-1), 10 if format_tipi == "sevk" else 9),
            ("FONTNAME", (0,0), (0,-1), PDF_FONT_BOLD),
            ("FONTNAME", (2,0), (2,-1), PDF_FONT_BOLD),
            ("BOTTOMPADDING", (0,0), (-1,-1), 3),
        ]))
        elems.append(t)
        elems.append(Spacer(1, 0.3*cm if format_tipi == "sevk" else 0.4*cm))

        elems.append(Paragraph("<b>Müşteri Bilgileri</b>", h_st))
        m_bilgi = [["Ünvan:", unvan]]
        if yetkili:
            m_bilgi.append(["Yetkili:", yetkili])
        if tel:
            m_bilgi.append(["Telefon:", tel])
        if adres:
            m_bilgi.append(["Adres:", adres])
        if format_tipi == "sevk":
            t = Table(m_bilgi, colWidths=[2.0*cm, 11.4*cm])
        else:
            t = Table(m_bilgi, colWidths=[2.5*cm, 14.5*cm])
        t.setStyle(TableStyle([
            ("FONTNAME", (0,0), (-1,-1), PDF_FONT_NAME),
            ("FONTSIZE", (0,0), (-1,-1), 10 if format_tipi == "sevk" else 9),
            ("FONTNAME", (0,0), (0,-1), PDF_FONT_BOLD),
            ("BOTTOMPADDING", (0,0), (-1,-1), 2),
        ]))
        elems.append(t)
        elems.append(Spacer(1, 0.3*cm if format_tipi == "sevk" else 0.4*cm))

        elems.append(Paragraph("<b>Ürünler</b>", h_st))

        if format_tipi == "sevk":
            # SEVK EMRİ - A5 formatı: kod, ad, miktar, birim, ağırlık (kg)
            data = [["#", "Kod", "Ürün Adı", "Miktar", "Birim", "Ağırlık (kg)"]]
            toplam_kg_pdf = 0
            for i, k in enumerate(kalemler, 1):
                urun_id, kod, ad, birim, miktar, fiyat, tutar = k[:7]
                kg_miktar = k[7] if len(k) > 7 else 0
                # Stoktan ortalama agirlik (kg_miktar 0 ise tahmin icin)
                min_ag = k[8] if len(k) > 8 else 0
                max_ag = k[9] if len(k) > 9 else 0
                birim_ag = k[10] if len(k) > 10 else 0
                if (kg_miktar or 0) > 0:
                    kg_goster = kg_miktar
                elif (min_ag or 0) > 0 or (max_ag or 0) > 0:
                    ort_ag = ((min_ag or 0) + (max_ag or min_ag or 0)) / 2
                    kg_goster = (miktar or 0) * ort_ag
                elif (birim_ag or 0) > 0:
                    kg_goster = (miktar or 0) * birim_ag
                else:
                    kg_goster = 0
                toplam_kg_pdf += kg_goster
                data.append([str(i), kod or "-", ad or "-",
                              fmt(miktar), birim or "",
                              fmt(kg_goster, 2) if kg_goster else "-"])
            # Toplam satiri
            data.append(["", "", "TOPLAM:", fmt(sum(k[4] or 0 for k in kalemler)),
                          "", fmt(toplam_kg_pdf, 2) if toplam_kg_pdf else "-"])
            # A5 kullanilabilir alan: ~13.5 cm - 6 kolon
            t = Table(data, colWidths=[0.7*cm, 2.0*cm, 5.1*cm, 2.0*cm, 1.3*cm, 2.4*cm])
            t.setStyle(TableStyle([
                ("FONTNAME", (0,0), (-1,-1), PDF_FONT_NAME),
                ("FONTNAME", (0,0), (-1,0), PDF_FONT_BOLD),
                ("FONTNAME", (0,-1), (-1,-1), PDF_FONT_BOLD),
                ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#37474F")),
                ("TEXTCOLOR", (0,0), (-1,0), colors.white),
                ("BACKGROUND", (0,-1), (-1,-1), colors.HexColor("#ECEFF1")),
                ("FONTSIZE", (0,0), (-1,-1), 10),
                ("GRID", (0,0), (-1,-1), 0.5, colors.grey),
                ("ALIGN", (3,1), (3,-1), "RIGHT"),
                ("ALIGN", (4,1), (4,-1), "CENTER"),
                ("ALIGN", (5,1), (5,-1), "RIGHT"),
                ("ALIGN", (0,1), (0,-2), "CENTER"),
                ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
                ("ROWBACKGROUNDS", (0,1), (-1,-2), [colors.white, colors.HexColor("#F5F5F5")]),
                ("LEFTPADDING", (0,0), (-1,-1), 3),
                ("RIGHTPADDING", (0,0), (-1,-1), 3),
                ("TOPPADDING", (0,0), (-1,-1), 3),
                ("BOTTOMPADDING", (0,0), (-1,-1), 3),
            ]))
            elems.append(t)
            elems.append(Spacer(1, 0.8*cm))

            # İmza alanları (A5 kompakt)
            imza_data = [
                ["Teslim Eden", "Teslim Alan"],
                ["", ""],
                ["", ""],
                ["İmza:", "İmza:"],
            ]
            t = Table(imza_data, colWidths=[6.75*cm, 6.75*cm])
            t.setStyle(TableStyle([
                ("FONTNAME", (0,0), (-1,-1), PDF_FONT_NAME),
                ("FONTNAME", (0,0), (-1,0), PDF_FONT_BOLD),
                ("FONTSIZE", (0,0), (-1,-1), 11),
                ("ALIGN", (0,0), (-1,-1), "CENTER"),
                ("LINEABOVE", (0,3), (-1,3), 0.5, colors.black),
                ("BOTTOMPADDING", (0,0), (-1,0), 5),
                ("TOPPADDING", (0,3), (-1,3), 3),
            ]))
            elems.append(t)
        else:
            # FATURA/TEKLİF formatı - fiyatlı (Birim sütunu kaldırıldı, miktar içinde gösterilir)
            data = [["#", "Kod", "Ürün Adı", "Miktar", "Birim Fiyat", "Tutar"]]
            for i, k in enumerate(kalemler, 1):
                urun_id, kod, ad, birim, miktar, fiyat, tutar = k[:7]
                kg_miktar = k[7] if len(k) > 7 else 0
                if kg_miktar:
                    miktar_text = f"{fmt(miktar)} AD / {fmt(kg_miktar)} KG"
                else:
                    # Birim adı (AD, MT, KG vb.) miktarın yanında
                    miktar_text = f"{fmt(miktar)} {birim}" if birim else fmt(miktar)
                data.append([str(i), kod or "-", ad or "-",
                              miktar_text, fmt(fiyat), fmt(tutar)])
            t = Table(data, colWidths=[0.8*cm, 2.2*cm, 6.5*cm, 3.5*cm, 2.6*cm, 2.6*cm])
            t.setStyle(TableStyle([
                ("FONTNAME", (0,0), (-1,-1), PDF_FONT_NAME),
                ("FONTNAME", (0,0), (-1,0), PDF_FONT_BOLD),
                ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#37474F")),
                ("TEXTCOLOR", (0,0), (-1,0), colors.white),
                ("FONTSIZE", (0,0), (-1,-1), 8),
                ("GRID", (0,0), (-1,-1), 0.5, colors.grey),
                ("ALIGN", (3,1), (-1,-1), "RIGHT"),
                ("ALIGN", (0,1), (0,-1), "CENTER"),
                ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
                ("ROWBACKGROUNDS", (0,1), (-1,-1), [colors.white, colors.HexColor("#F5F5F5")]),
            ]))
            elems.append(t)
            elems.append(Spacer(1, 0.5*cm))

            toplam_data = [["Ara Toplam:", f"{fmt(ara)} TL"]]
            if kdv > 0:
                toplam_data.append(["KDV:", f"{fmt(kdv)} TL"])
            if tev > 0:
                toplam_data.append(["Tevkifat:", f"-{fmt(tev)} TL"])
            toplam_data.append(["Genel Toplam:", f"{fmt(genel)} TL"])
            toplam_data.append(["ÖDENECEK TUTAR:", f"{fmt(odenecek)} TL"])

            t = Table(toplam_data, colWidths=[10*cm, 5*cm], hAlign="RIGHT")
            t.setStyle(TableStyle([
                ("FONTNAME", (0,0), (-1,-1), PDF_FONT_NAME),
                ("FONTSIZE", (0,0), (-1,-1), 10),
                ("FONTNAME", (0,-1), (-1,-1), PDF_FONT_BOLD),
                ("FONTSIZE", (0,-1), (-1,-1), 12),
                ("BACKGROUND", (0,-1), (-1,-1), colors.HexColor("#FFF59D")),
                ("ALIGN", (0,0), (-1,-1), "RIGHT"),
                ("BOTTOMPADDING", (0,0), (-1,-1), 4),
                ("TOPPADDING", (0,0), (-1,-1), 4),
                ("LINEABOVE", (0,-1), (-1,-1), 1, colors.black),
            ]))
            elems.append(t)

            if baslik_override == "TEKLİF FORMU":
                # Tip'e göre uygun bilgilendirme listesi
                if tip == "Faturalı":
                    notlar_listesi = FATURALI_TEKLIF_PDF_NOTLARI
                elif tip == "Faturasız":
                    notlar_listesi = FATURASIZ_TEKLIF_PDF_NOTLARI
                else:
                    notlar_listesi = None

                if notlar_listesi:
                    elems.append(Spacer(1, 0.5*cm))
                    # Bilgilendirme başlığı - kurumsal stil
                    bilg_baslik_st = ParagraphStyle("teklif_bilg_baslik",
                        fontName=PDF_FONT_BOLD, fontSize=10, leading=12,
                        textColor=colors.HexColor("#37474F"), spaceAfter=4,
                        borderColor=colors.HexColor("#37474F"),
                        borderPadding=2, borderWidth=0)
                    elems.append(Paragraph(
                        "TEKLİF KOŞULLARI VE BİLGİLENDİRME", bilg_baslik_st))
                    # Çizgi
                    from reportlab.platypus import HRFlowable
                    elems.append(HRFlowable(width="100%", thickness=0.8,
                                              color=colors.HexColor("#37474F"),
                                              spaceBefore=1, spaceAfter=6))
                    # Maddeler - başlık koyu, açıklama normal
                    not_st = ParagraphStyle("teklif_not",
                        fontName=PDF_FONT_NAME, fontSize=7.8, leading=10,
                        textColor=colors.HexColor("#2C3E50"),
                        spaceAfter=4, alignment=4,  # 4 = justify
                        leftIndent=12, firstLineIndent=-12)
                    for no, metin in enumerate(notlar_listesi, 1):
                        # Madde başlığını ":" konumuna göre koyu yap
                        if ":" in metin:
                            baslik_kismi, aciklama = metin.split(":", 1)
                            formatli = f'<b>{no}. {baslik_kismi}:</b>{aciklama}'
                        else:
                            formatli = f"<b>{no}.</b> {metin}"
                        elems.append(Paragraph(formatli, not_st))

                    # İmza alanı - kurumsal
                    elems.append(Spacer(1, 0.6*cm))
                    imza_st = ParagraphStyle("imza", fontName=PDF_FONT_NAME,
                                              fontSize=8, alignment=1)
                    imza_data = [
                        ["", ""],
                        ["__________________________", "__________________________"],
                        ["Teklifi Düzenleyen", "Teklifi Onaylayan (Müşteri)"],
                        [duzenleyen_satir, ""],
                    ]
                    imza_t = Table(imza_data, colWidths=[8.5*cm, 8.5*cm])
                    imza_t.setStyle(TableStyle([
                        ("FONTNAME", (0,0), (-1,-1), PDF_FONT_NAME),
                        ("FONTSIZE", (0,0), (-1,-1), 8),
                        ("FONTNAME", (0,2), (-1,2), PDF_FONT_BOLD),
                        ("ALIGN", (0,0), (-1,-1), "CENTER"),
                        ("TEXTCOLOR", (0,3), (-1,3), colors.HexColor("#37474F")),
                        ("TOPPADDING", (0,0), (-1,0), 8),
                    ]))
                    elems.append(imza_t)

        elems.append(Spacer(1, 1*cm))

        try:
            doc.build(elems)
            a5_mesaj = ""
            if format_tipi == "sevk":
                a5_uygun, boyut = pdf_a5_mi(path)
                if a5_uygun is False and boyut:
                    messagebox.showwarning(
                        "PDF Boyutu",
                        f"Sevk PDF A5 olusmadi.\n\n"
                        f"Olusan boyut: {boyut[0]:.1f} x {boyut[1]:.1f} mm\n"
                        f"Beklenen: 148.0 x 210.0 mm")
                elif a5_uygun:
                    a5_mesaj = "\n\nSayfa boyutu: A5 (148 x 210 mm)"
            messagebox.showinfo("PDF", f"PDF oluşturuldu:\n{path}{a5_mesaj}")
            try:
                os.startfile(path)
            except Exception:
                pass
        except Exception as e:
            messagebox.showerror("PDF Hatası", f"PDF oluşturulamadı: {e}")


class KalemEditDialog:
    def __init__(self, parent, kalem, urunler, satis_tipi, db, callback):
        self.parent = parent
        self.kalem = dict(kalem)
        self.urunler = urunler
        self.satis_tipi = satis_tipi
        self.db = db
        self.callback = callback

        self.dlg = tk.Toplevel(parent)
        self.dlg.title("Satır Düzenle")
        self.dlg.geometry("580x385")
        self.dlg.transient(parent.winfo_toplevel())
        self.dlg.grab_set()

        ttk.Label(self.dlg, text="Kategori Filtresi:").grid(row=0, column=0, sticky="w", padx=10, pady=5)
        self.cb_kat = ttk.Combobox(self.dlg, values=["(Tümü)"] + KATEGORILER, width=25, state="readonly")
        self.cb_kat.grid(row=0, column=1, padx=5, pady=5, sticky="w")
        self.cb_kat.set("(Tümü)")
        self.cb_kat.bind("<<ComboboxSelected>>", lambda e: self.urun_listesi_yenile())

        ttk.Label(self.dlg, text="Ürün:").grid(row=1, column=0, sticky="w", padx=10, pady=5)
        self.cb_urun = ttk.Combobox(self.dlg, width=55)
        self.cb_urun.grid(row=1, column=1, columnspan=2, padx=5, pady=5, sticky="we")
        self.cb_urun.bind("<<ComboboxSelected>>", self.urun_secildi)

        # YENİ: Excel benzeri yazdıkça filtreleme + dropdown otomatik açma
        # cb_urun["values"] urun_listesi_yenile tarafından doldurulur. Burada
        # asıl listeyi callable olarak veriyoruz - her keyrelease'de güncel
        # listeyi alır.
        def _urun_tum_degerler():
            return [
                f"{u[1]} - {u[2]} (Stok: {fmt((u[9] or 0)-(u[10] or 0), 0)} {u[4]})"
                for u in self.filtreli_urunler
            ]
        combobox_autocomplete_baglat(self.cb_urun, _urun_tum_degerler)
        combobox_klavye_secim_bagla(
            self.cb_urun,
            secim_callback=self.urun_secildi,
            enter_callback=lambda e: self._sonraki_dialog_alani(self.cb_urun, +1))

        ttk.Label(self.dlg, text="Adet / Miktar:").grid(row=2, column=0, sticky="w", padx=10, pady=5)
        self.e_miktar = ttk.Entry(self.dlg, width=20)
        self.e_miktar.grid(row=2, column=1, sticky="w", padx=5, pady=5)
        self.e_miktar.bind("<KeyRelease>", lambda e: self.tutar_guncelle())

        self.lbl_birim = ttk.Label(self.dlg, text="-", font=("Arial", 9, "bold"), foreground="purple")
        self.lbl_birim.grid(row=2, column=2, sticky="w", padx=5)

        ttk.Label(self.dlg, text="KG:").grid(row=3, column=0, sticky="w", padx=10, pady=5)
        self.e_kg = ttk.Entry(self.dlg, width=20)
        self.e_kg.grid(row=3, column=1, sticky="w", padx=5, pady=5)
        self.e_kg.bind("<KeyRelease>", lambda e: self.tutar_guncelle())
        self.lbl_kg_info = ttk.Label(self.dlg, text="", foreground="darkblue")
        self.lbl_kg_info.grid(row=3, column=2, sticky="w", padx=5, pady=5)

        ttk.Label(self.dlg, text="Yazılan Fiyat:").grid(row=4, column=0, sticky="w", padx=10, pady=5)
        self.e_fiyat = ttk.Entry(self.dlg, width=20)
        self.e_fiyat.grid(row=4, column=1, sticky="w", padx=5, pady=5)
        self.e_fiyat.bind("<KeyRelease>", lambda e: self.tutar_guncelle())
        self.lbl_onerilen = ttk.Label(self.dlg, text="Önerilen: -", foreground="darkblue")
        self.lbl_onerilen.grid(row=4, column=2, sticky="w", padx=5, pady=5)

        ttk.Label(self.dlg, text="Tutar:").grid(row=5, column=0, sticky="w", padx=10, pady=5)
        self.lbl_tutar = ttk.Label(self.dlg, text="0,00 TL", font=("Arial", 11, "bold"), foreground="darkblue")
        self.lbl_tutar.grid(row=5, column=1, sticky="w", padx=5, pady=5)

        self.lbl_info = ttk.Label(self.dlg, text="", foreground="darkgreen", font=("Arial", 9, "italic"))
        self.lbl_info.grid(row=6, column=0, columnspan=3, sticky="w", padx=10, pady=3)

        btn = ttk.Frame(self.dlg)
        btn.grid(row=7, column=0, columnspan=3, pady=15)
        ttk.Button(btn, text="Kaydet", command=self.kaydet, width=15).pack(side="left", padx=5)
        ttk.Button(btn, text="İptal", command=self.dlg.destroy, width=15).pack(side="left", padx=5)
        form_klavye_gezinme_bagla(
            self._dialog_gezinme_widgets(),
            son_enter_callback=self.kaydet)

        self.urun_listesi_yenile()
        if kalem.get("urun_id"):
            for i, u in enumerate(self.filtreli_urunler):
                if u[0] == kalem["urun_id"]:
                    self.cb_urun.current(i)
                    self.urun_secildi(None)
                    break
            self.e_miktar.delete(0, tk.END)
            self.e_miktar.insert(0, fmt(kalem["miktar"]))
            self.e_kg.delete(0, tk.END)
            self.e_kg.insert(0, fmt(kalem.get("kg_miktar", 0)) if kalem.get("kg_miktar") else "")
            self.e_fiyat.delete(0, tk.END)
            self.e_fiyat.insert(0, fmt(kalem["fiyat"]))
            self.tutar_guncelle()

        self.cb_urun.focus_set()
        self.dlg.bind("<Return>", lambda e: self.kaydet())
        self.dlg.bind("<Escape>", lambda e: self.dlg.destroy())

    def _dialog_gezinme_widgets(self):
        return [self.cb_urun, self.e_miktar, self.e_kg, self.e_fiyat]

    def _sonraki_dialog_alani(self, mevcut, yon=1):
        return form_sonraki_odakla(self._dialog_gezinme_widgets(), mevcut, yon)

    def urun_listesi_yenile(self):
        kat = self.cb_kat.get()
        if kat == "(Tümü)" or not kat:
            self.filtreli_urunler = list(self.urunler)
        else:
            self.filtreli_urunler = [u for u in self.urunler if u[3] == kat]
        # urunler: id, kod, ad, kategori, birim, min_a, max_a, liste, isk, miktar, rezerv, alti_m
        self.cb_urun["values"] = [
            f"{u[1]} - {u[2]} (Stok: {fmt((u[9] or 0)-(u[10] or 0), 0)} {u[4]})"
            for u in self.filtreli_urunler
        ]

    def _secili_urun_bul(self):
        """Mevcut Combobox metnine göre filtreli_urunler'den ürünü döner.
        Filtreleme sonrası current() güvenilir değil; metni parse ederek bul."""
        metin = (self.cb_urun.get() or "").strip()
        if not metin:
            return None
        # "KOD - AD (Stok: ...)" formatı. Kod ilk " - "den önce.
        kod_kisim = metin.split(" - ", 1)[0].strip()
        for u in self.filtreli_urunler:
            if (u[1] or "").strip() == kod_kisim:
                return u
        # Tam eşleşme yoksa: metnin başı kodla başlıyor mu
        for u in self.filtreli_urunler:
            kod = (u[1] or "").strip()
            if kod and metin.startswith(kod):
                return u
        return None

    def urun_secildi(self, event):
        u = self._secili_urun_bul()
        if u is None:
            return
        birim, _, _, kg_satis = urun_satis_birim_bilgisi(u, self.satis_tipi)
        self.lbl_birim.config(text=birim)
        self.e_kg.configure(state="normal")
        if not kg_satis:
            self.e_kg.delete(0, tk.END)
            self.lbl_kg_info.config(text="")
            self.e_kg.configure(state="disabled")
        self.baz_fiyat, self.onerilen_fiyat = urun_fiyat_bilgisi(u, self.db, self.satis_tipi)
        self.lbl_onerilen.config(text=f"Önerilen: {fmt(self.onerilen_fiyat)} TL")
        self.e_fiyat.delete(0, tk.END)
        if not self.e_miktar.get():
            self.e_miktar.focus_set()
        self.bilgi_guncelle()
        self.tutar_guncelle()

    def bilgi_guncelle(self):
        u = self._secili_urun_bul()
        if u is None:
            self.lbl_info.config(text="")
            return
        miktar = parse_num(self.e_miktar.get())
        bilgiler = []
        birim, agirlik, max_agirlik, kg_satis = urun_satis_birim_bilgisi(u, self.satis_tipi)
        if kg_satis and max_agirlik > 0 and miktar > 0:
            if not self.e_kg.get().strip():
                self.e_kg.configure(state="normal")
                self.e_kg.delete(0, tk.END)
                self.e_kg.insert(0, fmt(adet_tahmini_kg(miktar, max_agirlik)))
            bilgiler.append(f"Tahmini KG: {fmt(adet_tahmini_kg(miktar, max_agirlik))} (max {fmt(max_agirlik,3)} kg/adet)")
        elif birim == "KG" and agirlik > 0 and miktar > 0:
            adet = kg_to_adet(miktar, agirlik)
            bilgiler.append(f"≈ {adet} adet (ort. {fmt(agirlik,3)} kg/adet)")
        satilabilir = (u[9] or 0) - (u[10] or 0)
        stok_miktar = miktar
        if stok_miktar > satilabilir:
            bilgiler.append(f"⚠ Stok yetersiz! Satılabilir: {fmt(satilabilir)} AD")
        self.lbl_info.config(text="  ·  ".join(bilgiler))

    def tutar_guncelle(self):
        miktar = parse_num(self.e_miktar.get())
        fiyat = parse_num(self.e_fiyat.get())
        kg_miktar = parse_num(self.e_kg.get())
        u = self._secili_urun_bul()
        kg_satis = False
        max_agirlik = 0
        if u is not None:
            _, _, max_agirlik, kg_satis = urun_satis_birim_bilgisi(
                u, self.satis_tipi)
        if kg_satis and miktar > 0:
            try:
                if self.dlg.focus_get() is self.e_miktar:
                    self.e_kg.configure(state="normal")
                    self.e_kg.delete(0, tk.END)
                    self.e_kg.insert(0, fmt(adet_tahmini_kg(miktar, max_agirlik)))
            except Exception:
                pass
            kg_miktar = parse_num(self.e_kg.get())
        if kg_satis and not kg_miktar and miktar > 0:
            kg_miktar = adet_tahmini_kg(miktar, max_agirlik)
        tutar = (kg_miktar if kg_satis else miktar) * fiyat
        self.lbl_tutar.config(text=f"{fmt(tutar)} TL")
        self.bilgi_guncelle()

    def kaydet(self):
        u = self._secili_urun_bul()
        if u is None:
            messagebox.showwarning("Uyarı",
                "Ürün seçin (dropdown'dan veya kod yazıp Enter ile)!",
                parent=self.dlg)
            return
        miktar = parse_num(self.e_miktar.get())
        fiyat = parse_num(self.e_fiyat.get())
        if miktar <= 0:
            messagebox.showwarning("Uyarı", "Miktar 0'dan büyük olmalı!", parent=self.dlg)
            return
        birim, agirlik, max_agirlik, kg_satis = urun_satis_birim_bilgisi(u, self.satis_tipi)
        kalem = {
            "urun_id": u[0], "kod": u[1], "ad": u[2],
            "birim": birim, "agirlik": agirlik,
            "miktar": miktar, "fiyat": fiyat, "tutar": 0,
            "stok": (u[9] or 0) - (u[10] or 0),
            "onerilen_fiyat": getattr(self, "onerilen_fiyat", 0),
            "baz_fiyat": getattr(self, "baz_fiyat", 0),
            "kg_satis": kg_satis, "max_agirlik": max_agirlik,
            "adet_miktar": miktar if kg_satis else 0,
            "kg_miktar": 0
        }
        kalem_miktar_guncelle(kalem, miktar)
        if kg_satis:
            kalem_kg_guncelle(kalem, parse_num(self.e_kg.get()) or kalem.get("kg_miktar", 0))
        else:
            kalem_tutar_guncelle(kalem)
        idx_kalem = self.parent.editing_row
        self.callback(idx_kalem, kalem)
        self.dlg.destroy()


# =====================================================
# INLINE KALEM EDITOR (Excel-tarzı inline düzenleme)
# =====================================================
class InlineKalemEditor:
    """Treeview üzerine yerleştirilen Entry/Listbox bileşeni.
    SatisFrame ve TeklifFrame'in kalem tablosuna takılır.
    
    Düzenlenebilir hücreler: 'urun' (kod+ad), 'miktar', 'fiyat'
    Otomatik hücreler: '#', 'mevcut', 'birim', 'tutar'
    
    Klavye:
    - Tab/Enter: sonraki düzenlenebilir hücre
    - Shift+Tab: önceki
    - Esc: iptal
    - ↓↑: ürün hücresinde autocomplete listesinde gezin; diğer hücrelerde alt/üst satır
    """

    DUZENLENEBILIR = ["urun", "miktar", "kg_adet", "fiyat"]

    def __init__(self, owner_frame):
        """owner_frame: SatisFrame veya TeklifFrame örneği.
        Beklenen özellikler:
          - owner_frame.tree: Treeview
          - owner_frame.kalemler: list[dict]
          - owner_frame.urunler: db'den çekilen ürün listesi
          - owner_frame.cb_tip: satış tipi combobox
          - owner_frame.db: Database
          - owner_frame.hesapla_toplam(): toplam günceller
          - owner_frame.refresh_kalem_list(): tabloyu yeniler
          - owner_frame.yeni_satir(): yeni satır ekler
        """
        self.owner = owner_frame
        self.tree = owner_frame.tree
        self.entry = None
        self.listbox_win = None
        self.listbox = None
        self.aktif_iid = None
        self.aktif_col = None
        self.aktif_idx = None
        self.iptal_edildi = False

        # Tree olaylarını bağla
        self.tree.bind("<Button-1>", self._tree_tikla, add="+")
        self.tree.bind("<Return>", self._tree_enter, add="+")

    def _satir_duzen_kolonlari(self, idx):
        kolonlar = ["urun", "miktar"]
        try:
            kalem = self.owner.kalemler[idx]
        except Exception:
            kalem = {}
        if kalem.get("kg_satis"):
            kolonlar.append("kg_adet")
        kolonlar.append("fiyat")
        return kolonlar

    def _tree_tikla(self, event):
        """Treeview'a tıklandığında o hücrede editor aç."""
        region = self.tree.identify_region(event.x, event.y)
        if region != "cell":
            self._dis_tiklamayla_kapat()
            return
        col_id = self.tree.identify_column(event.x)  # '#1', '#2', ...
        row_id = self.tree.identify_row(event.y)
        if not row_id:
            return
        # Sütun id'yi sütun adına çevir
        try:
            col_idx = int(col_id.replace("#", "")) - 1
        except Exception:
            return
        cols = self.tree["columns"]
        if col_idx < 0 or col_idx >= len(cols):
            return
        col_name = cols[col_idx]
        if col_name not in self.DUZENLENEBILIR:
            self._dis_tiklamayla_kapat()
            return  # Düzenlenemez hücre
        # Editör aç
        self._editor_ac(row_id, col_name)
        # Default tıklama davranışını engelleme — sadece editor açıyoruz
        return "break"

    def _tree_enter(self, event):
        """Tree'de bir satır seçili Enter'a basıldığında ilk düzenlenebilir hücreyi aç."""
        sel = self.tree.selection()
        if not sel:
            return
        self._editor_ac(sel[0], "urun")
        return "break"

    def _editor_ac(self, row_id, col_name):
        """Belirtilen hücrede editor aç."""
        # Önce mevcut editor'ü kapat (kaydetmeden)
        if self.entry is not None:
            self._dis_tiklamayla_kapat()

        try:
            idx = self.tree.index(row_id)
        except Exception:
            return
        if idx >= len(self.owner.kalemler):
            return

        self.aktif_iid = row_id
        self.aktif_col = col_name
        self.aktif_idx = idx
        self.iptal_edildi = False

        # Hücre koordinatlarını al
        bbox = self.tree.bbox(row_id, col_name)
        if not bbox:
            # Görünmüyor olabilir, scroll
            self.tree.see(row_id)
            self.tree.update_idletasks()
            bbox = self.tree.bbox(row_id, col_name)
            if not bbox:
                return
        x, y, w, h = bbox

        # Mevcut değeri al
        kalem = self.owner.kalemler[idx]
        if col_name == "urun":
            mevcut = f"{kalem.get('kod', '')} - {kalem.get('ad', '')}".strip(" -") if kalem.get("urun_id") else ""
        elif col_name == "miktar":
            mevcut = fmt(kalem.get("miktar", 0)) if kalem.get("miktar") else ""
        elif col_name == "kg_adet":
            if not kalem.get("kg_satis"):
                return
            mevcut = fmt(kalem_fiyat_miktari(kalem)) if kalem_fiyat_miktari(kalem) else ""
        elif col_name == "fiyat":
            mevcut = fmt(kalem.get("fiyat", 0)) if kalem.get("fiyat") else ""
        else:
            mevcut = ""

        # Entry oluştur (Treeview'ın üzerinde overlay)
        self.entry = tk.Entry(self.tree, font=("Segoe UI", 10),
                               relief="solid", borderwidth=2,
                               highlightthickness=0)
        try:
            self.entry.configure(highlightbackground="#1F6F78", highlightcolor="#1F6F78")
        except Exception:
            pass
        self.entry.place(x=x, y=y, width=w, height=h)
        self.entry.insert(0, mevcut)
        self.entry.select_range(0, tk.END)
        self.entry.focus_set()

        # Klavye olayları
        self.entry.bind("<Tab>", self._sonraki_hucre)
        self.entry.bind("<Shift-Tab>", self._onceki_hucre)
        self.entry.bind("<Return>", self._sonraki_hucre)
        self.entry.bind("<Right>", self._sag_hucre)
        self.entry.bind("<Left>", self._sol_hucre)
        self.entry.bind("<Escape>", self._iptal)
        self.entry.bind("<FocusOut>", self._focus_out)

        if col_name == "urun":
            # Autocomplete için gerekli olaylar
            self.entry.bind("<KeyRelease>", self._urun_filtrele)
            self.entry.bind("<Down>", self._listbox_asagi)
            self.entry.bind("<Up>", self._listbox_yukari)
        else:
            # Miktar/Fiyat için ↓ ↑ alt/üst satır
            self.entry.bind("<Down>", lambda e: self._satir_kaydir(+1))
            self.entry.bind("<Up>", lambda e: self._satir_kaydir(-1))

    def _focus_out(self, event=None):
        try:
            self.tree.after(120, self._focus_out_kontrol)
        except Exception:
            self._editor_kapat(kaydet=True)

    def _focus_out_kontrol(self):
        if self.entry is None:
            return
        try:
            odak = self.tree.focus_get()
        except Exception:
            odak = None
        if odak is self.entry or odak is self.listbox:
            return
        self._dis_tiklamayla_kapat()

    def _dis_tiklamayla_kapat(self):
        self._editor_kapat(kaydet=(self.aktif_col != "urun"))

    def _urun_listesi_goster(self, filtre):
        """Autocomplete listbox'ı oluştur ve göster."""
        # Filtreleme
        f_key = kategori_anahtar(filtre)
        if not f_key:
            self._listbox_kapat()
            return
        eslesenler = []
        for u in self.owner.urunler:
            # u: id, kod, ad, kategori, birim, min_a, max_a, liste, isk, miktar, rezerv, alti_m
            kod = kategori_anahtar(u[1] or "")
            ad = kategori_anahtar(u[2] or "")
            if f_key in kod or f_key in ad:
                eslesenler.append(u)
        # En fazla 100 sonuç göster (performans)
        eslesenler = eslesenler[:100]

        # Mevcut listbox varsa güncelle
        if self.listbox_win is not None:
            try:
                self.listbox.delete(0, tk.END)
            except Exception:
                self._listbox_kapat()
                return self._urun_listesi_goster(filtre)
        else:
            # Yeni Toplevel listbox oluştur
            self.listbox_win = tk.Toplevel(self.tree)
            self.listbox_win.overrideredirect(True)  # Pencere çerçevesi yok
            self.listbox = tk.Listbox(self.listbox_win, font=("Segoe UI", 9),
                                       activestyle="dotbox", height=10,
                                       selectmode="single",
                                       highlightthickness=1,
                                       relief="solid", borderwidth=1)
            self.listbox.pack(fill="both", expand=True)
            self.listbox.bind("<<ListboxSelect>>", lambda e: None)
            self.listbox.bind("<Button-1>", self._listbox_tikla)
            self.listbox.bind("<Double-Button-1>", self._listbox_tikla_secim)
            self.listbox.bind("<Return>", self._listbox_tikla_secim)
            self.listbox.bind("<FocusOut>", self._focus_out)

        # Listeyi doldur
        self._listbox_urun_listesi = eslesenler
        for u in eslesenler:
            satilabilir = (u[9] or 0) - (u[10] or 0)
            self.listbox.insert(tk.END,
                f"{u[1]:<14} {(u[2] or '')[:42]:<42}  Stok: {fmt(satilabilir, 0)}")

        if eslesenler:
            self.listbox.selection_clear(0, tk.END)
            self.listbox.selection_set(0)
            self.listbox.activate(0)
        else:
            self._listbox_kapat()
            return

        # Konumlandır - entry'nin altına
        self.tree.update_idletasks()
        try:
            ex = self.entry.winfo_rootx()
            ey = self.entry.winfo_rooty() + self.entry.winfo_height()
            ew = max(self.entry.winfo_width(), 480)
            self.listbox_win.geometry(f"{ew}x220+{ex}+{ey}")
        except Exception:
            pass

    def _listbox_kapat(self):
        if self.listbox_win is not None:
            try:
                self.listbox_win.destroy()
            except Exception:
                pass
            self.listbox_win = None
            self.listbox = None
            self._listbox_urun_listesi = []

    def _urun_filtrele(self, event):
        """Entry'de yazı değişince listbox'ı filtrele."""
        # Tab, Enter, Shift, Escape gibi tuşlarda filtreleme yapma
        if event.keysym in ("Tab", "Return", "Escape", "Shift_L", "Shift_R",
                             "Control_L", "Control_R", "Alt_L", "Alt_R", "Up", "Down"):
            return
        if self.aktif_col != "urun":
            return
        try:
            metin = self.entry.get()
        except Exception:
            return
        self._urun_listesi_goster(metin)

    def _listbox_asagi(self, event):
        if self.listbox is None:
            return self._satir_kaydir(+1)
        try:
            cur = self.listbox.curselection()
            idx = cur[0] if cur else -1
            yeni = min(idx + 1, self.listbox.size() - 1)
            self.listbox.selection_clear(0, tk.END)
            self.listbox.selection_set(yeni)
            self.listbox.activate(yeni)
            self.listbox.see(yeni)
        except Exception:
            pass
        return "break"

    def _listbox_yukari(self, event):
        if self.listbox is None:
            return self._satir_kaydir(-1)
        try:
            cur = self.listbox.curselection()
            idx = cur[0] if cur else 0
            yeni = max(idx - 1, 0)
            self.listbox.selection_clear(0, tk.END)
            self.listbox.selection_set(yeni)
            self.listbox.activate(yeni)
            self.listbox.see(yeni)
        except Exception:
            pass
        return "break"

    def _listbox_tikla(self, event):
        # Tek tık sadece seçim yapsın, kapatmasın
        try:
            self.listbox.focus_set()
            idx = self.listbox.nearest(event.y)
            self.listbox.selection_clear(0, tk.END)
            self.listbox.selection_set(idx)
        except Exception:
            pass

    def _listbox_tikla_secim(self, event):
        """Çift tık veya Listbox'ta Enter — ürünü seç ve sonraki hücreye geç."""
        self._urun_secimi_uygula()
        # Sonraki hücreye geç
        self._sonraki_hucre(None)
        return "break"

    def _urun_secimi_uygula(self):
        """Listbox'tan seçili ürünü kaleme uygula (kod, ad, fiyat hesabı)."""
        if self.listbox is None:
            return False
        try:
            sel = self.listbox.curselection()
            if not sel:
                return False
            u = self._listbox_urun_listesi[sel[0]]
        except Exception:
            return False
        # Ürün verilerini kaleme uygula
        kalem = self.owner.kalemler[self.aktif_idx]
        try:
            tip = self.owner.cb_tip.get()
        except Exception:
            tip = "Faturalı"
        baz_fiyat, onerilen_fiyat = urun_fiyat_bilgisi(u, self.owner.db, tip)
        birim, agirlik, max_agirlik, kg_satis = urun_satis_birim_bilgisi(u, tip)
        kalem["urun_id"] = u[0]
        kalem["kod"] = u[1] or ""
        kalem["ad"] = u[2] or ""
        kalem["birim"] = birim
        kalem["agirlik"] = agirlik
        kalem["max_agirlik"] = max_agirlik
        kalem["kg_satis"] = kg_satis
        kalem["onerilen_fiyat"] = onerilen_fiyat
        kalem["baz_fiyat"] = baz_fiyat
        kalem["fiyat"] = 0
        kalem["stok"] = (u[9] or 0) - (u[10] or 0)
        kalem_miktar_guncelle(kalem, kalem.get("miktar", 0) or 0)
        return True

    def _editor_kapat(self, kaydet=True):
        """Mevcut editor'ü kapat. kaydet=True ise içeriği kalemlere yaz."""
        if self.entry is None:
            return

        if kaydet and not self.iptal_edildi:
            try:
                deger = self.entry.get()
            except Exception:
                deger = ""
            kalem = self.owner.kalemler[self.aktif_idx] if self.aktif_idx < len(self.owner.kalemler) else None

            if kalem is not None:
                if self.aktif_col == "urun":
                    # Eğer hala urun_id yoksa ve metin varsa, ilk eşleşeni dene
                    if deger.strip() and not kalem.get("urun_id"):
                        d_key = kategori_anahtar(deger)
                        for u in self.owner.urunler:
                            if d_key in kategori_anahtar(u[1] or "") or d_key in kategori_anahtar(u[2] or ""):
                                # Geçici olarak listbox kur
                                self._listbox_urun_listesi = [u]
                                self.listbox = type("FakeListbox", (), {
                                    "curselection": lambda s: (0,),
                                    "size": lambda s: 1,
                                })()
                                self._urun_secimi_uygula()
                                self.listbox = None
                                break
                elif self.aktif_col == "miktar":
                    miktar = parse_num(deger)
                    kalem_miktar_guncelle(kalem, miktar)
                elif self.aktif_col == "kg_adet":
                    kalem_kg_guncelle(kalem, parse_num(deger))
                elif self.aktif_col == "fiyat":
                    fiyat = parse_num(deger)
                    kalem["fiyat"] = fiyat
                    kalem_tutar_guncelle(kalem)

        # Listbox'ı kapat
        self._listbox_kapat()
        # Entry'yi yok et
        try:
            self.entry.destroy()
        except Exception:
            pass
        self.entry = None
        self.aktif_iid = None
        self.aktif_col = None
        self.aktif_idx = None

        # Tabloyu ve toplamı yenile
        try:
            self.owner.refresh_kalem_list()
            self.owner.hesapla_toplam()
        except Exception:
            pass

    def _sonraki_hucre(self, event):
        """Tab veya Enter — sonraki düzenlenebilir hücre."""
        if self.entry is None:
            return "break"
        # Mevcut hücreyi kaydet
        cur_idx = self.aktif_idx
        cur_col = self.aktif_col
        if cur_col == "urun" and self.listbox is not None:
            self._urun_secimi_uygula()

        # Sıradaki hücreyi bul: aynı satırda ürün → miktar → KG (gerekirse) → fiyat
        siradaki_col = None
        try:
            kolonlar = self._satir_duzen_kolonlari(cur_idx)
            cur_pos = kolonlar.index(cur_col)
            if cur_pos + 1 < len(kolonlar):
                siradaki_col = kolonlar[cur_pos + 1]
        except Exception:
            pass

        self._editor_kapat(kaydet=True)

        if siradaki_col:
            # Aynı satırda sonraki hücre
            try:
                row_id = self.tree.get_children()[cur_idx]
                self.tree.after_idle(lambda: self._editor_ac(row_id, siradaki_col))
            except Exception:
                pass
        else:
            # Sonraki satıra geç (miktar/fiyat'tan sonra)
            self._sonraki_satira_gec(cur_idx)
        return "break"

    def _onceki_hucre(self, event):
        """Shift+Tab — önceki düzenlenebilir hücre."""
        if self.entry is None:
            return "break"
        cur_idx = self.aktif_idx
        cur_col = self.aktif_col
        onceki_col = None
        try:
            kolonlar = self._satir_duzen_kolonlari(cur_idx)
            cur_pos = kolonlar.index(cur_col)
            if cur_pos > 0:
                onceki_col = kolonlar[cur_pos - 1]
        except Exception:
            pass
        self._editor_kapat(kaydet=True)
        if onceki_col:
            try:
                row_id = self.tree.get_children()[cur_idx]
                self.tree.after_idle(lambda: self._editor_ac(row_id, onceki_col))
            except Exception:
                pass
        elif cur_idx > 0:
            # Önceki satırın son hücresi
            try:
                row_id = self.tree.get_children()[cur_idx - 1]
                self.tree.after_idle(lambda: self._editor_ac(row_id, "fiyat"))
            except Exception:
                pass
        return "break"

    def _sonraki_satira_gec(self, cur_idx):
        """Bir sonraki satıra geç. Yoksa yeni satır ekle."""
        toplam = len(self.tree.get_children())
        if cur_idx + 1 >= toplam:
            # Yeni satır ekle
            try:
                self.owner.yeni_satir()
            except Exception:
                pass
        # Sonraki satırın 'urun' hücresini aç
        try:
            cocuklar = self.tree.get_children()
            if cur_idx + 1 < len(cocuklar):
                yeni_row = cocuklar[cur_idx + 1]
                self.tree.after_idle(lambda: self._editor_ac(yeni_row, "urun"))
        except Exception:
            pass

    def _satir_kaydir(self, yon):
        """Miktar/Fiyat hücresinde ↓↑ ile alt/üst satıra geç."""
        if self.entry is None:
            return "break"
        cur_idx = self.aktif_idx
        cur_col = self.aktif_col
        self._editor_kapat(kaydet=True)
        yeni_idx = cur_idx + yon
        if yeni_idx < 0:
            return "break"
        cocuklar = self.tree.get_children()
        if yeni_idx >= len(cocuklar):
            return "break"
        yeni_row = cocuklar[yeni_idx]
        self.tree.after_idle(lambda: self._editor_ac(yeni_row, cur_col))
        return "break"

    def _entry_secim_var(self):
        try:
            return bool(self.entry.selection_present())
        except Exception:
            return False

    def _sag_hucre(self, event):
        if self.entry is None or self._entry_secim_var():
            return None
        try:
            sonda = int(self.entry.index(tk.INSERT)) >= len(self.entry.get())
        except Exception:
            sonda = True
        if sonda:
            return self._sonraki_hucre(event)
        return None

    def _sol_hucre(self, event):
        if self.entry is None or self._entry_secim_var():
            return None
        try:
            solda = int(self.entry.index(tk.INSERT)) <= 0
        except Exception:
            solda = True
        if solda:
            return self._onceki_hucre(event)
        return None

    def _iptal(self, event):
        """Esc — kaydetmeden kapat."""
        self.iptal_edildi = True
        self._editor_kapat(kaydet=False)
        return "break"


class SevkTarihDialog:
    def __init__(self, parent):
        self.parent = parent
        self.sonuc = None

    def goster(self):
        self.dlg = tk.Toplevel(self.parent)
        self.dlg.title("Sevkiyat Bilgileri")
        self.dlg.geometry("450x320")
        self.dlg.transient(self.parent.winfo_toplevel())
        self.dlg.grab_set()

        ttk.Label(self.dlg, text="Sevk durumu:", font=("Arial", 11, "bold")).pack(pady=10)

        self.var = tk.StringVar(value="bugun")
        ttk.Radiobutton(self.dlg, text="✓ Bugün sevk edilecek (stoktan hemen düş)",
                        variable=self.var, value="bugun",
                        command=self.tarih_disable).pack(anchor="w", padx=30, pady=4)
        ttk.Radiobutton(self.dlg, text="📅 Belirli bir tarihte sevk edilecek (rezerv)",
                        variable=self.var, value="tarih",
                        command=self.tarih_enable).pack(anchor="w", padx=30, pady=4)
        ttk.Radiobutton(self.dlg, text="❓ Belirsiz tarih (sevk bekliyor, rezerv)",
                        variable=self.var, value="belirsiz",
                        command=self.tarih_disable).pack(anchor="w", padx=30, pady=4)

        f_tarih = ttk.Frame(self.dlg)
        f_tarih.pack(pady=8)
        ttk.Label(f_tarih, text="Sevk Tarihi:").pack(side="left", padx=5)
        self.e_tarih = ttk.Entry(f_tarih, width=15)
        self.e_tarih.pack(side="left", padx=5)
        self.e_tarih.insert(0, (date.today()).isoformat())
        self.e_tarih.config(state="disabled")
        ttk.Label(f_tarih, text="(YYYY-AA-GG)", foreground="gray").pack(side="left")

        ttk.Label(self.dlg, text="Not (opsiyonel):").pack(anchor="w", padx=30, pady=(10, 2))
        self.e_not = ttk.Entry(self.dlg, width=50)
        self.e_not.pack(padx=30)

        btn = ttk.Frame(self.dlg)
        btn.pack(pady=20)
        ttk.Button(btn, text="Onayla ve Devam Et", command=self.onay, width=22).pack(side="left", padx=5)
        ttk.Button(btn, text="İptal", command=self.iptal, width=12).pack(side="left", padx=5)

        self.dlg.wait_window()
        return self.sonuc

    def tarih_enable(self):
        self.e_tarih.config(state="normal")

    def tarih_disable(self):
        self.e_tarih.config(state="disabled")

    def onay(self):
        mod = self.var.get()
        sonuc = {"mod": mod, "not": self.e_not.get().strip()}
        if mod == "tarih":
            t = self.e_tarih.get().strip()
            if not t:
                messagebox.showwarning("Uyarı", "Tarih girin!", parent=self.dlg)
                return
            sonuc["tarih"] = t
        elif mod == "belirsiz":
            sonuc["tarih"] = None
        else:
            sonuc["tarih"] = date.today().isoformat()
        self.sonuc = sonuc
        self.dlg.destroy()

    def iptal(self):
        self.sonuc = None
        self.dlg.destroy()


class GecmisSatislarWindow(tk.Toplevel):
    def __init__(self, parent, db, app):
        super().__init__(parent)
        self.db = db
        self.app = app
        self.title("Geçmiş Satışlar")
        self.geometry("1280x550")

        cols = ("id", "belge", "tarih", "musteri", "tip", "kaynak", "ara", "kdv", "tev", "odenecek", "durum")
        self.tree = ttk.Treeview(self, columns=cols, show="headings")
        for c, t, w, a in [
            ("id", "ID", 40, "center"), ("belge", "Belge No", 185, "w"),
            ("tarih", "Tarih", 130, "w"), ("musteri", "Müşteri", 200, "w"),
            ("tip", "Tip", 100, "w"), ("kaynak", "Kaynak", 80, "center"),
            ("ara", "Ara", 100, "e"), ("kdv", "KDV", 90, "e"),
            ("tev", "Tevkifat", 90, "e"),
            ("odenecek", "Ödenecek", 110, "e"), ("durum", "Durum", 80, "center")
        ]:
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor=a)
        self.tree.pack(fill="both", expand=True, padx=10, pady=10)
        self.tree.tag_configure("iptal", background="#FFCDD2")
        self.tree.tag_configure("eta", background="#E1F5FE")

        rows = db.fetch_all("""SELECT s.id, s.belge_no, s.tarih,
            COALESCE(m.unvan, '(Silinmiş)'), s.satis_tipi, s.kaynak,
            s.ara_toplam, s.kdv_tutari, s.tevkifat_tutari, s.odenecek, s.durum
            FROM satis s LEFT JOIN musteri m ON s.musteri_id = m.id ORDER BY s.id DESC""")
        for r in rows:
            tag = "iptal" if r[10] == "İptal" else ("eta" if r[5] == "ETA" else "")
            self.tree.insert("", "end", values=(
                r[0], r[1], r[2], r[3], r[4], r[5] or "Manuel",
                fmt(r[6] or 0), fmt(r[7] or 0), fmt(r[8] or 0), fmt(r[9] or 0), r[10]
            ), tags=(tag,))

        btn = ttk.Frame(self)
        btn.pack(pady=5)
        # Sadece satis_iptal yetkisi olanlara iptal butonu (admin/yonetici)
        if db.yetki_var("satis_iptal"):
            ttk.Button(btn, text="Seçili Satışı İptal Et", command=self.iptal).pack(side="left", padx=5)

    def iptal(self):
        # Yetki kontrolu (savunmaci)
        if not self.db.yetki_var("satis_iptal"):
            messagebox.showwarning("Yetkisiz İşlem",
                "Satış iptal etme yetkiniz yok.\nBu işlemi sadece admin ve yöneticiler yapabilir.")
            return
        sel = self.tree.selection()
        if not sel:
            return
        v = self.tree.item(sel[0])["values"]
        satis_id = v[0]
        if v[10] == "İptal":
            messagebox.showinfo("Bilgi", "Zaten iptal edilmiş.")
            return
        if not messagebox.askyesno("Onay",
            "Satış iptal edilecek.\n• Sevk edilenler stoğa iade\n• Rezervler kaldırılacak\n• Cari hareketi silinecek\n• Stok hareketleri silinecek\n\nDevam?"):
            return

        # TRANSACTION: iptal atomik. Yarıda kalırsa hiçbir şey silinmez/değişmez.
        try:
            with self.db.transaction():
                belge = self.db.fetch_one("SELECT belge_no FROM satis WHERE id=%s", (satis_id,))
                for k in self.db.fetch_all("""SELECT urun_id, miktar, sevk_durumu, sevk_edilen, adet_miktar FROM satis_kalem WHERE satis_id=%s""",
                                            (satis_id,)):
                    urun_id, miktar, sevk_durum, sevk_edilen, adet_miktar = k
                    if (sevk_edilen or 0) > 0:
                        stok_iade = oranli_stok_miktari(sevk_edilen, miktar, adet_miktar)
                        self.db.execute("UPDATE stok SET miktar = miktar + %s WHERE id=%s",
                                        (stok_iade, urun_id))
                    kalan_rezerv = oranli_stok_miktari(
                        (miktar or 0) - (sevk_edilen or 0), miktar, adet_miktar)
                    if kalan_rezerv > 0:
                        self.db.execute("UPDATE stok SET rezerv = rezerv - %s WHERE id=%s",
                                        (kalan_rezerv, urun_id))
                if belge:
                    self.db.execute("DELETE FROM cari_hareket WHERE evrak_no=%s", (belge[0],))
                    self.db.execute("DELETE FROM stok_hareket WHERE evrak_no=%s", (belge[0],))
                self.db.execute("UPDATE sevkiyat SET durum='İptal' WHERE satis_id=%s", (satis_id,))
                self.db.execute("UPDATE satis SET durum='İptal' WHERE id=%s", (satis_id,))
        except Exception as ex:
            messagebox.showerror("İptal Hatası",
                f"Satış iptal edilemedi, tüm işlemler geri alındı.\n\nHata: {ex}\n\n"
                f"Veriler güvende.")
            return

        messagebox.showinfo("Başarılı", "Satış iptal edildi.")
        self.app.refresh_all()
        self.destroy()


# =====================================================
# SEVKİYAT
# =====================================================
class SevkiyatFrame(ttk.Frame):
    def __init__(self, parent, db, app):
        super().__init__(parent)
        self.db = db
        self.app = app
        self.create_widgets()
        self.refresh_list()

    def create_widgets(self):
        # Alt sekmeler: Tek satislardan sevk | Coklu satislardan toplu sevk | Toplu sevk gecmisi
        self.alt_notebook = ttk.Notebook(self)
        self.alt_notebook.pack(fill="both", expand=True, padx=5, pady=5)

        self.tab_tek = ttk.Frame(self.alt_notebook)
        self.tab_toplu = ttk.Frame(self.alt_notebook)
        self.tab_toplu_gecmis = ttk.Frame(self.alt_notebook)

        self.alt_notebook.add(self.tab_tek, text="Bekleyen Sevkiyatlar")
        self.alt_notebook.add(self.tab_toplu, text="📦 Toplu Sevk Oluştur")
        self.alt_notebook.add(self.tab_toplu_gecmis, text="📋 Toplu Sevk Geçmişi")

        self.alt_notebook.bind("<<NotebookTabChanged>>", self._alt_tab_degisti)

        self._build_tek_tab()
        self._build_toplu_tab()
        self._build_toplu_gecmis_tab()

    def _alt_tab_degisti(self, event=None):
        try:
            secili = self.alt_notebook.select()
            if not secili:
                return
            w = self.alt_notebook.nametowidget(secili)
            if w is self.tab_toplu:
                self.toplu_musterileri_yukle()
            elif w is self.tab_toplu_gecmis:
                self.toplu_gecmis_yukle()
            else:
                self.refresh_list()
        except Exception:
            pass

    def _build_tek_tab(self):
        # Eski tek-satis-sevk ekrani
        ust = ttk.LabelFrame(self.tab_tek, text="Filtreler", padding=8)
        ust.pack(fill="x", padx=10, pady=5)
        ttk.Label(ust, text="Durum:").grid(row=0, column=0, padx=5)
        self.cb_durum = ttk.Combobox(ust, values=["(Tümü)", "Beklemede", "Tamamlandı", "İptal"],
                                       width=15, state="readonly")
        self.cb_durum.grid(row=0, column=1, padx=5)
        self.cb_durum.set("Beklemede")
        self.cb_durum.bind("<<ComboboxSelected>>", lambda e: self.refresh_list())
        ttk.Button(ust, text="Yenile", command=self.refresh_list).grid(row=0, column=2, padx=10)
        ttk.Label(ust,
            text="ℹ Bu sekme tek satışlardan sevkiyatları gösterir. Birden çok satışı tek fişte sevk etmek için 'Toplu Sevk' sekmesine geçin.",
            foreground="darkblue", font=("Arial", 9)).grid(row=0, column=3, padx=15, sticky="w")

        list_frame = ttk.LabelFrame(self.tab_tek,
            text="Sevkiyatlar — Çift tıklayarak detay aç", padding=5)
        list_frame.pack(fill="both", expand=True, padx=10, pady=5)
        cols = ("id", "belge", "satis_tarih", "musteri", "planlanan", "tutar", "kalem", "durum", "not")
        self.tree = ttk.Treeview(list_frame, columns=cols, show="headings", height=18)
        for c, t, w, a in [
            ("id", "ID", 40, "center"), ("belge", "Belge No", 185, "w"),
            ("satis_tarih", "Satış Tarihi", 130, "w"),
            ("musteri", "Müşteri", 200, "w"),
            ("planlanan", "Planlanan Sevk", 130, "w"),
            ("tutar", "Toplam Tutar", 110, "e"),
            ("kalem", "Kalem", 60, "center"),
            ("durum", "Durum", 100, "center"), ("not", "Not", 200, "w"),
        ]:
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor=a)
        self.tree.pack(fill="both", expand=True, side="left")
        sb = ttk.Scrollbar(list_frame, orient="vertical", command=self.tree.yview)
        sb.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.bind("<Double-1>", self.detay_ac)
        self.tree.tag_configure("bekliyor", background="#FFF9C4")
        self.tree.tag_configure("tamam", background="#C8E6C9")
        self.tree.tag_configure("iptal", background="#FFCDD2")
        self.tree.tag_configure("gecikti", background="#FFAB91")

        btn = ttk.Frame(self.tab_tek)
        btn.pack(fill="x", padx=10, pady=5)
        ttk.Button(btn, text="Detay / Sevk Et", command=lambda: self.detay_ac(None)).pack(side="left", padx=3)

    # ============================================
    # TOPLU SEVK SEKMESI
    # ============================================
    def _build_toplu_tab(self):
        """Bir musterinin birden cok satisindan tek sevk fisi olustur."""
        # Yetki: sevkiyat_yaz olmayanlar bu sekmeye buton goremez
        self._toplu_yetki = self.db.yetki_var("sevkiyat_yaz")

        ust = ttk.LabelFrame(self.tab_toplu,
            text="1. Adım: Müşteri Seçin (sevk edilmemiş kalemleri olan müşteriler)",
            padding=8)
        ust.pack(fill="x", padx=10, pady=5)

        ttk.Label(ust, text="Müşteri:").grid(row=0, column=0, sticky="w", padx=5)
        self.cb_toplu_musteri = ttk.Combobox(ust, width=55, state="readonly")
        self.cb_toplu_musteri.grid(row=0, column=1, padx=5, pady=3, sticky="we")
        self.cb_toplu_musteri.bind("<<ComboboxSelected>>",
                                    lambda e: self.toplu_kalemleri_yukle())
        ttk.Button(ust, text="Yenile",
                   command=self.toplu_musterileri_yukle).grid(row=0, column=2, padx=5)

        ttk.Label(ust, text="Sevk Tarihi:").grid(row=1, column=0, sticky="w", padx=5)
        self.e_toplu_tarih = ttk.Entry(ust, width=15)
        self.e_toplu_tarih.grid(row=1, column=1, padx=5, pady=3, sticky="w")
        self.e_toplu_tarih.insert(0, date.today().isoformat())

        ttk.Label(ust, text="Not:").grid(row=2, column=0, sticky="w", padx=5)
        self.e_toplu_not = ttk.Entry(ust, width=55)
        self.e_toplu_not.grid(row=2, column=1, padx=5, pady=3, sticky="we")
        ust.columnconfigure(1, weight=1)

        # Bilgi cubugu
        self.lbl_toplu_bilgi = ttk.Label(self.tab_toplu, text="", foreground="darkblue")
        self.lbl_toplu_bilgi.pack(fill="x", padx=10)

        orta = ttk.LabelFrame(self.tab_toplu,
            text="2. Adım: Sevk Edilecek Kalemleri Seçin ve Miktarları Belirleyin",
            padding=5)
        orta.pack(fill="both", expand=True, padx=10, pady=5)

        cols = ("sec", "belge", "tarih", "kod", "ad", "birim",
                "satilan", "sevk_edilen", "kalan", "sevk_miktar")
        self.tree_toplu = ttk.Treeview(orta, columns=cols, show="headings", height=14)
        for c, t, w, a in [
            ("sec", "✓", 30, "center"),
            ("belge", "Sipariş No", 170, "w"),
            ("tarih", "Tarih", 90, "w"),
            ("kod", "Ürün Kodu", 100, "w"),
            ("ad", "Ürün Adı", 230, "w"),
            ("birim", "Birim", 50, "center"),
            ("satilan", "Satılan", 80, "e"),
            ("sevk_edilen", "Sevk Edilmiş", 90, "e"),
            ("kalan", "Kalan", 80, "e"),
            ("sevk_miktar", "Bu Sevkte", 90, "e"),
        ]:
            self.tree_toplu.heading(c, text=t)
            self.tree_toplu.column(c, width=w, anchor=a)
        self.tree_toplu.pack(fill="both", expand=True, side="left")
        sb2 = ttk.Scrollbar(orta, orient="vertical", command=self.tree_toplu.yview)
        sb2.pack(side="right", fill="y")
        self.tree_toplu.configure(yscrollcommand=sb2.set)
        self.tree_toplu.bind("<Button-1>", self._toplu_tikla)
        self.tree_toplu.bind("<Double-1>", self._toplu_cift_tikla)
        self.tree_toplu.tag_configure("secili", background="#C8E6C9")
        self.tree_toplu.tag_configure("kismi", background="#FFF9C4")

        ip = ttk.Label(self.tab_toplu,
            text="ℹ Sol kolondaki ✓ kutusuna tıklayarak kalemi seçin. 'Bu Sevkte' kolonuna çift tıklayıp miktarı değiştirebilirsiniz (kalan miktardan az).",
            foreground="gray", font=("Arial", 9))
        ip.pack(fill="x", padx=10)

        # Aksiyon butonlari
        alt = ttk.Frame(self.tab_toplu)
        alt.pack(fill="x", padx=10, pady=8)
        ttk.Button(alt, text="✓ Tümünü Seç (Kalan tümü)",
                   command=lambda: self._toplu_topluca_sec(True)).pack(side="left", padx=3)
        ttk.Button(alt, text="✗ Seçimi Temizle",
                   command=lambda: self._toplu_topluca_sec(False)).pack(side="left", padx=3)

        self.lbl_toplu_ozet = ttk.Label(alt, text="Seçili: 0 kalem · 0,00 birim",
                                          font=("Arial", 10, "bold"),
                                          foreground="darkblue")
        self.lbl_toplu_ozet.pack(side="left", padx=20)

        if self._toplu_yetki:
            ttk.Button(alt, text="📦 Toplu Sevk Fişini Oluştur",
                       command=self._toplu_sevk_olustur,
                       style="Accent.TButton").pack(side="right", padx=3)
        else:
            ttk.Label(alt, text="(Sevkiyat oluşturma yetkiniz yok — yönetici/depo yetkisi gerekiyor)",
                      foreground="gray").pack(side="right", padx=3)

        # Secimi tutan dict: {kalem_id: {bilgiler, secili, sevk_miktari}}
        self._toplu_kalemler = {}

    def _build_toplu_gecmis_tab(self):
        """Olusturulmus toplu sevkleri listele."""
        ust = ttk.Frame(self.tab_toplu_gecmis, padding=8)
        ust.pack(fill="x", padx=10, pady=5)
        ttk.Button(ust, text="Yenile", command=self.toplu_gecmis_yukle).pack(side="left", padx=3)
        ttk.Label(ust, text="ℹ Tüm toplu sevk fişleri. Çift tıklayarak detay/PDF açın.",
                  foreground="darkblue").pack(side="left", padx=15)

        lf = ttk.LabelFrame(self.tab_toplu_gecmis, text="Toplu Sevk Fişleri", padding=5)
        lf.pack(fill="both", expand=True, padx=10, pady=5)
        cols = ("id", "belge", "tarih", "musteri", "kalem_say", "kaynak_say",
                "olusturan", "not")
        self.tree_toplu_gecmis = ttk.Treeview(lf, columns=cols, show="headings", height=16)
        for c, t, w, a in [
            ("id", "ID", 40, "center"),
            ("belge", "Belge No", 185, "w"),
            ("tarih", "Tarih", 100, "w"),
            ("musteri", "Müşteri", 240, "w"),
            ("kalem_say", "Kalem", 60, "center"),
            ("kaynak_say", "Kaynak Sipariş", 110, "center"),
            ("olusturan", "Oluşturan", 110, "w"),
            ("not", "Not", 200, "w"),
        ]:
            self.tree_toplu_gecmis.heading(c, text=t)
            self.tree_toplu_gecmis.column(c, width=w, anchor=a)
        self.tree_toplu_gecmis.pack(fill="both", expand=True, side="left")
        sb = ttk.Scrollbar(lf, orient="vertical", command=self.tree_toplu_gecmis.yview)
        sb.pack(side="right", fill="y")
        self.tree_toplu_gecmis.configure(yscrollcommand=sb.set)
        self.tree_toplu_gecmis.bind("<Double-1>", self._toplu_gecmis_ac)

        btn = ttk.Frame(self.tab_toplu_gecmis)
        btn.pack(fill="x", padx=10, pady=5)
        ttk.Button(btn, text="📄 PDF Olarak Aç",
                   command=lambda: self._toplu_gecmis_ac(None)).pack(side="left", padx=3)
        ttk.Button(btn, text="🖨 A5 Bypass Yazdır",
                   command=lambda: self._toplu_gecmis_yazdir(None)).pack(side="left", padx=3)

    # ============================================
    # TOPLU SEVK - LOGIC
    # ============================================
    def toplu_musterileri_yukle(self):
        """Sevkedilmemis kalemi olan musterileri dropdown'a yukle."""
        rows = self.db.fetch_all("""
            SELECT m.id, m.unvan,
                   COUNT(DISTINCT s.id) AS satis_say,
                   SUM(COALESCE(sk.miktar,0) - COALESCE(sk.sevk_edilen,0)) AS kalan_toplam
            FROM musteri m
            JOIN satis s ON s.musteri_id = m.id
            JOIN satis_kalem sk ON sk.satis_id = s.id
            WHERE s.durum != 'İptal'
              AND s.satis_tipi != 'Stok Düşme Formu'
              AND COALESCE(sk.miktar,0) > COALESCE(sk.sevk_edilen,0)
            GROUP BY m.id, m.unvan
            HAVING SUM(COALESCE(sk.miktar,0) - COALESCE(sk.sevk_edilen,0)) > 0
            ORDER BY m.unvan
        """)
        self._toplu_musteri_listesi = [(r[0], r[1], r[2], r[3]) for r in rows]
        gosterimler = [f"{r[1]}  ({r[2]} sipariş, kalan {fmt(r[3] or 0)})"
                       for r in self._toplu_musteri_listesi]
        self.cb_toplu_musteri["values"] = gosterimler
        if gosterimler:
            self.cb_toplu_musteri.current(0)
            self.toplu_kalemleri_yukle()
        else:
            self.cb_toplu_musteri.set("")
            self._toplu_kalemler.clear()
            for r in self.tree_toplu.get_children():
                self.tree_toplu.delete(r)
            self.lbl_toplu_bilgi.config(
                text="ℹ Sevk edilmemiş kalemi olan müşteri bulunamadı.")

    def toplu_kalemleri_yukle(self):
        """Secili musterinin sevkedilmemis kalemlerini tree'ye yukle."""
        idx = self.cb_toplu_musteri.current()
        if idx < 0 or idx >= len(self._toplu_musteri_listesi):
            return
        m_id, m_unvan = self._toplu_musteri_listesi[idx][:2]

        for r in self.tree_toplu.get_children():
            self.tree_toplu.delete(r)
        self._toplu_kalemler.clear()

        rows = self.db.fetch_all("""
            SELECT sk.id, s.id, s.belge_no, s.tarih,
                   st.id, COALESCE(st.urun_kodu,''), COALESCE(st.urun_adi,'(Silinmiş ürün)'),
                   COALESCE(sk.birim,''),
                   COALESCE(sk.miktar,0), COALESCE(sk.sevk_edilen,0),
                   COALESCE(sk.adet_miktar,0), COALESCE(sk.kg_miktar,0),
                   COALESCE(st.min_agirlik,0), COALESCE(st.max_agirlik,0),
                   COALESCE(st.birim_agirlik,0)
            FROM satis_kalem sk
            JOIN satis s ON s.id = sk.satis_id
            LEFT JOIN stok st ON st.id = sk.urun_id
            WHERE s.musteri_id = %s
              AND s.durum != 'İptal'
              AND s.satis_tipi != 'Stok Düşme Formu'
              AND COALESCE(sk.miktar,0) > COALESCE(sk.sevk_edilen,0)
            ORDER BY s.tarih, s.belge_no, sk.id
        """, (m_id,))

        siparis_set = set()
        toplam_kalan = 0
        for (sk_id, satis_id, belge, tarih, urun_id, kod, ad, birim,
             satilan, sevk_ed, adet_m, kg_m,
             min_ag, max_ag, birim_ag) in rows:
            kalan = max(0, (satilan or 0) - (sevk_ed or 0))
            if kalan <= 0:
                continue
            siparis_set.add(belge)
            toplam_kalan += kalan
            # Tag: sevk_ed > 0 ise kismi
            tag = "kismi" if (sevk_ed or 0) > 0 else ""
            # Birim agirlik: stoktan ortalama (min+max)/2, yoksa birim_agirlik
            if (min_ag or 0) > 0 or (max_ag or 0) > 0:
                ort_ag = ((min_ag or 0) + (max_ag or min_ag or 0)) / 2
            else:
                ort_ag = birim_ag or 0
            # satislarda kg_miktar dolu mu? Doluysa orantili, degilse stoktan hesapla
            if (kg_m or 0) > 0:
                # Satista kg bazli girilmis - oransal pay
                toplam_kg = kg_m
            else:
                # Adet bazli satilmis, stoktan ort_agirlik ile tahmin et
                toplam_kg = (satilan or 0) * ort_ag
            self.tree_toplu.insert("", "end", iid=str(sk_id), values=(
                "☐", belge, (tarih or "")[:10], kod, ad, birim,
                fmt(satilan), fmt(sevk_ed), fmt(kalan), "0,00"
            ), tags=(tag,))
            self._toplu_kalemler[sk_id] = {
                "satis_id": satis_id, "belge_no": belge,
                "urun_id": urun_id, "kod": kod, "ad": ad, "birim": birim,
                "satilan": satilan or 0, "sevk_edilen": sevk_ed or 0,
                "kalan": kalan, "adet_miktar": adet_m or 0,
                "kg_miktar": kg_m or 0,
                "toplam_kg": toplam_kg or 0,  # tum kalemin kg toplami (gercek veya tahmini)
                "ort_agirlik": ort_ag or 0,    # adet basina kg
                "secili": False, "sevk_miktari": 0.0,
            }

        self.lbl_toplu_bilgi.config(
            text=f"ℹ {m_unvan}: {len(siparis_set)} farklı sipariş, "
                 f"toplam kalan {fmt(toplam_kalan)} birim sevk edilmeyi bekliyor.")
        self._toplu_ozet_guncelle()

    def _toplu_tikla(self, event):
        """Sol kolondaki ✓ kutusuna tiklayinca toggle."""
        region = self.tree_toplu.identify("region", event.x, event.y)
        if region != "cell":
            return
        col = self.tree_toplu.identify_column(event.x)
        if col != "#1":  # ilk kolon: secim
            return
        row_id = self.tree_toplu.identify_row(event.y)
        if not row_id:
            return
        try:
            sk_id = int(row_id)
        except Exception:
            return
        if sk_id not in self._toplu_kalemler:
            return
        d = self._toplu_kalemler[sk_id]
        d["secili"] = not d["secili"]
        if d["secili"]:
            # Sevk miktari = kalan (varsayilan)
            d["sevk_miktari"] = d["kalan"]
        else:
            d["sevk_miktari"] = 0.0
        # Tree'yi guncelle
        self.tree_toplu.set(row_id, "sec", "☑" if d["secili"] else "☐")
        self.tree_toplu.set(row_id, "sevk_miktar", fmt(d["sevk_miktari"]))
        self._toplu_ozet_guncelle()

    def _toplu_cift_tikla(self, event):
        """'Bu Sevkte' kolonuna cift tikladi - miktar duzenleme dialogu."""
        region = self.tree_toplu.identify("region", event.x, event.y)
        if region != "cell":
            return
        col = self.tree_toplu.identify_column(event.x)
        if col != "#10":  # sevk_miktar kolonu
            return
        row_id = self.tree_toplu.identify_row(event.y)
        if not row_id:
            return
        try:
            sk_id = int(row_id)
        except Exception:
            return
        if sk_id not in self._toplu_kalemler:
            return
        d = self._toplu_kalemler[sk_id]
        self._toplu_miktar_duzenle_dialog(sk_id, d, row_id)

    def _toplu_miktar_duzenle_dialog(self, sk_id, d, row_id):
        dlg = tk.Toplevel(self)
        dlg.title("Sevk Miktarı Düzenle")
        dlg.geometry("420x220")
        dlg.transient(self.winfo_toplevel())
        dlg.grab_set()
        f = ttk.Frame(dlg, padding=15)
        f.pack(fill="both", expand=True)
        ttk.Label(f, text=f"Ürün: {d['ad']}", font=("Arial", 10, "bold")).pack(anchor="w")
        ttk.Label(f, text=f"Sipariş: {d['belge_no']}").pack(anchor="w")
        ttk.Label(f, text=f"Kalan: {fmt(d['kalan'])} {d['birim']}",
                  foreground="darkblue").pack(anchor="w", pady=(5, 10))
        ttk.Label(f, text="Bu sevkte yollanacak miktar:").pack(anchor="w")
        ent = ttk.Entry(f, width=20)
        ent.pack(anchor="w", pady=5)
        ent.insert(0, fmt(d["sevk_miktari"] or d["kalan"]))
        ent.select_range(0, tk.END)
        ent.focus_set()

        def kaydet():
            try:
                yeni = parse_num(ent.get())
            except Exception:
                messagebox.showerror("Hata", "Geçerli sayı girin.", parent=dlg)
                return
            if yeni < 0:
                messagebox.showerror("Hata", "Miktar 0'dan küçük olamaz.", parent=dlg)
                return
            if yeni > d["kalan"]:
                messagebox.showerror("Hata",
                    f"Miktar kalandan büyük olamaz ({fmt(d['kalan'])}).", parent=dlg)
                return
            d["sevk_miktari"] = yeni
            d["secili"] = yeni > 0
            self.tree_toplu.set(row_id, "sec", "☑" if d["secili"] else "☐")
            self.tree_toplu.set(row_id, "sevk_miktar", fmt(yeni))
            self._toplu_ozet_guncelle()
            dlg.destroy()

        btn = ttk.Frame(f)
        btn.pack(fill="x", pady=(15, 0))
        ttk.Button(btn, text="Tamam", command=kaydet,
                   style="Accent.TButton").pack(side="left", padx=3)
        ttk.Button(btn, text="İptal", command=dlg.destroy).pack(side="left", padx=3)
        dlg.bind("<Return>", lambda e: kaydet())
        dlg.bind("<Escape>", lambda e: dlg.destroy())

    def _toplu_topluca_sec(self, sec):
        """Tum kalemleri sec/secimi temizle."""
        for sk_id, d in self._toplu_kalemler.items():
            d["secili"] = sec
            d["sevk_miktari"] = d["kalan"] if sec else 0.0
            row_id = str(sk_id)
            try:
                self.tree_toplu.set(row_id, "sec", "☑" if sec else "☐")
                self.tree_toplu.set(row_id, "sevk_miktar", fmt(d["sevk_miktari"]))
            except Exception:
                pass
        self._toplu_ozet_guncelle()

    def _toplu_ozet_guncelle(self):
        secili = [d for d in self._toplu_kalemler.values() if d["secili"] and d["sevk_miktari"] > 0]
        siparis = set(d["belge_no"] for d in secili)
        toplam = sum(d["sevk_miktari"] for d in secili)
        # Toplam kg: her kalemin sevk_miktari × ort_agirlik
        toplam_kg = sum(
            d["sevk_miktari"] * (d.get("ort_agirlik") or 0)
            for d in secili
        )
        kg_metin = f" · {fmt(toplam_kg, 2)} kg" if toplam_kg > 0 else ""
        self.lbl_toplu_ozet.config(
            text=f"Seçili: {len(secili)} kalem · {len(siparis)} sipariş · "
                 f"{fmt(toplam)} birim{kg_metin}")

    def _toplu_sevk_olustur(self):
        """Secili kalemlerden toplu sevk fisi olustur (transaction)."""
        if not self.db.yetki_var("sevkiyat_yaz"):
            messagebox.showwarning("Yetkisiz İşlem",
                "Sevkiyat oluşturma yetkiniz yok.")
            return

        secili = [(sk_id, d) for sk_id, d in self._toplu_kalemler.items()
                  if d["secili"] and d["sevk_miktari"] > 0]
        if not secili:
            messagebox.showwarning("Uyarı",
                "Sevk edilecek en az bir kalem seçin (✓ işaretleyin).")
            return

        idx = self.cb_toplu_musteri.current()
        if idx < 0:
            messagebox.showwarning("Uyarı", "Müşteri seçin.")
            return
        m_id, m_unvan = self._toplu_musteri_listesi[idx][:2]

        tarih = self.e_toplu_tarih.get().strip() or date.today().isoformat()
        not_ = self.e_toplu_not.get().strip()

        # Onay
        siparisler = sorted(set(d["belge_no"] for _, d in secili))
        toplam_kalem = len(secili)
        toplam_miktar = sum(d["sevk_miktari"] for _, d in secili)
        toplam_kg = sum(
            d["sevk_miktari"] * (d.get("ort_agirlik") or 0)
            for _, d in secili
        )
        kg_satiri = f"\n  Toplam ağırlık: {fmt(toplam_kg, 2)} kg" if toplam_kg > 0 else ""
        onay_msg = (
            f"Toplu sevk fişi oluşturulacak:\n\n"
            f"  Müşteri: {m_unvan}\n"
            f"  Kalem sayısı: {toplam_kalem}\n"
            f"  Kaynak sipariş(ler): {', '.join(siparisler[:5])}"
            f"{' ...' if len(siparisler) > 5 else ''}  ({len(siparisler)} adet)\n"
            f"  Toplam: {fmt(toplam_miktar)} birim{kg_satiri}\n\n"
            f"Her satışın sevk_edilen miktarı güncellenecek.\nDevam edilsin mi?"
        )
        if not messagebox.askyesno("Toplu Sevk Onayı", onay_msg):
            return

        olusturan = "?"
        try:
            olusturan = (self.app.current_user or {}).get("kullanici_adi") or "?"
        except Exception:
            pass
        belge_no = islem_belge_no_uret(
            self.db, "TS", getattr(self.app, "current_user", None), "toplu_sevk")

        # TRANSACTION: hem toplu_sevk hem satis_kalem.sevk_edilen birlikte
        try:
            with self.db.transaction():
                # 1) toplu_sevk kaydi
                ts_row = self.db.fetch_one("""
                    INSERT INTO toplu_sevk (belge_no, tarih, musteri_id, durum, notlar, olusturan_kullanici)
                    VALUES (%s, %s, %s, 'Tamamlandı', %s, %s)
                    RETURNING id
                """, (belge_no, tarih, m_id, not_ or None, olusturan))
                ts_id = ts_row[0]

                # 2) Her secili kalem icin: toplu_sevk_kalem ekle + satis_kalem.sevk_edilen artir
                for sk_id, d in secili:
                    miktar = d["sevk_miktari"]
                    # Adet ve kg orantili hesap - satilan adet uzerinden
                    if d["satilan"] > 0:
                        oran = miktar / d["satilan"]
                    else:
                        oran = 1.0
                    bu_adet = (d["adet_miktar"] or 0) * oran
                    # Kg: kalemin toplam_kg degeri var, oransal pay al
                    bu_kg = (d["toplam_kg"] or 0) * oran

                    self.db.execute("""
                        INSERT INTO toplu_sevk_kalem
                            (toplu_sevk_id, kaynak_satis_id, kaynak_kalem_id, urun_id,
                             miktar, birim, kg_miktar, adet_miktar)
                        VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
                    """, (ts_id, d["satis_id"], sk_id, d["urun_id"],
                          miktar, d["birim"], bu_kg, bu_adet))

                    # satis_kalem.sevk_edilen artir; tam sevk olduysa durum guncelle
                    yeni_sevk = d["sevk_edilen"] + miktar
                    yeni_durum = "Tam" if yeni_sevk >= d["satilan"] - 0.001 else "Kısmi"
                    self.db.execute("""
                        UPDATE satis_kalem
                        SET sevk_edilen=%s, sevk_durumu=%s, sevk_tarihi=%s
                        WHERE id=%s
                    """, (yeni_sevk, yeni_durum, tarih, sk_id))

                    # Stoktan dus (sevk fiilen yapildi)
                    if d["urun_id"]:
                        # Stok adet bazli dusuyor (miktar = adet)
                        stok_dus = miktar
                        self.db.execute("""
                            UPDATE stok SET miktar = miktar - %s,
                                            rezerv = GREATEST(0, rezerv - %s)
                            WHERE id=%s
                        """, (stok_dus, stok_dus, d["urun_id"]))
                        # Stok hareketi - dogru helper kullan
                        stok_hareket_kaydet(
                            self.db,
                            urun_id=d["urun_id"],
                            musteri_id=m_id,
                            evrak_no=belge_no,
                            aciklama=f"Toplu sevk - kaynak: {d['belge_no']}",
                            giren=0,
                            cikan=stok_dus,
                            tarih=tarih,
                            kg_miktar=bu_kg,
                            tip="Sevk",
                        )

                # 3) Eski sevkiyat kayitlarinda etkilenenleri "Tamamlandi"ya cek
                # (Tum kalemleri sevk edilmis satislar icin)
                etkilenen_satis = set(d["satis_id"] for _, d in secili)
                for sid in etkilenen_satis:
                    kalan = self.db.fetch_one("""
                        SELECT COALESCE(SUM(COALESCE(miktar,0) - COALESCE(sevk_edilen,0)), 0)
                        FROM satis_kalem WHERE satis_id=%s
                    """, (sid,))
                    if kalan and kalan[0] <= 0.001:
                        self.db.execute("""
                            UPDATE sevkiyat SET durum='Tamamlandı',
                                                 gerceklesen_tarih=%s
                            WHERE satis_id=%s AND durum='Beklemede'
                        """, (tarih, sid))

        except Exception as ex:
            import traceback
            traceback.print_exc()
            messagebox.showerror("Hata",
                f"Toplu sevk oluşturulamadı, işlem geri alındı.\n\nHata: {ex}")
            return

        messagebox.showinfo("Başarılı",
            f"Toplu sevk fişi oluşturuldu: {belge_no}\n\n"
            f"{toplam_kalem} kalem · {len(siparisler)} sipariş\n"
            f"İlgili satışların sevk durumu güncellendi.")

        # Liste yenile + A5 bypass yazdırma teklif et
        self.toplu_kalemleri_yukle()
        try:
            self.app.refresh_all()
        except Exception:
            pass
        if messagebox.askyesno("Yazdır", "Toplu sevk fişini şimdi A5 bypass kasetine yazdırmak ister misiniz?"):
            self._toplu_sevk_yazdir(ts_id, parent=self)

    # ============================================
    # TOPLU SEVK GECMISI
    # ============================================
    def toplu_gecmis_yukle(self):
        for r in self.tree_toplu_gecmis.get_children():
            self.tree_toplu_gecmis.delete(r)
        rows = self.db.fetch_all("""
            SELECT ts.id, ts.belge_no, ts.tarih,
                   COALESCE(m.unvan, '(Silinmiş)'),
                   (SELECT COUNT(*) FROM toplu_sevk_kalem WHERE toplu_sevk_id=ts.id),
                   (SELECT COUNT(DISTINCT kaynak_satis_id) FROM toplu_sevk_kalem WHERE toplu_sevk_id=ts.id),
                   COALESCE(ts.olusturan_kullanici, '-'),
                   COALESCE(ts.notlar, '')
            FROM toplu_sevk ts
            LEFT JOIN musteri m ON m.id = ts.musteri_id
            ORDER BY ts.id DESC
        """)
        for r in rows:
            self.tree_toplu_gecmis.insert("", "end", iid=str(r[0]), values=r)

    def _toplu_gecmis_ac(self, event=None):
        sel = self.tree_toplu_gecmis.selection()
        if not sel:
            messagebox.showwarning("Uyarı", "Bir toplu sevk fişi seçin.")
            return
        try:
            ts_id = int(sel[0])
        except Exception:
            return
        self._toplu_sevk_pdf(ts_id)

    def _toplu_gecmis_yazdir(self, event=None):
        sel = self.tree_toplu_gecmis.selection()
        if not sel:
            messagebox.showwarning("Uyarı", "Bir toplu sevk fişi seçin.")
            return
        try:
            ts_id = int(sel[0])
        except Exception:
            return
        self._toplu_sevk_yazdir(ts_id, parent=self)

    def _toplu_sevk_yazdir(self, ts_id, parent=None):
        """Toplu sevk fişini PDF oluşturmadan A5 bypass kasetine yollar."""
        head = self.db.fetch_one("""
            SELECT belge_no, tarih, musteri_id
            FROM toplu_sevk
            WHERE id=%s
        """, (ts_id,))
        if not head:
            messagebox.showerror("Hata", "Toplu sevk kaydı bulunamadı.", parent=parent or self)
            return False
        belge, tarih, musteri_id = head
        kalemler = self.db.fetch_all("""
            SELECT tsk.urun_id,
                   COALESCE(st.urun_kodu,''),
                   COALESCE(st.urun_adi,''),
                   tsk.birim,
                   tsk.miktar,
                   0,
                   0,
                   tsk.kg_miktar
            FROM toplu_sevk_kalem tsk
            LEFT JOIN satis s ON s.id = tsk.kaynak_satis_id
            LEFT JOIN stok st ON st.id = tsk.urun_id
            WHERE tsk.toplu_sevk_id=%s
            ORDER BY s.belge_no, st.urun_kodu
        """, (ts_id,))
        tarih_goster = (tarih or "")[:10] if tarih else datetime.now().strftime("%d.%m.%Y")
        return sevk_kagidi_dogrudan_yazdir(
            self.db, belge, tarih_goster, musteri_id, kalemler,
            parent=parent or self, baslik="TOPLU SEVK FİŞİ")

    def _toplu_sevk_pdf(self, ts_id):
        """Toplu sevk fisi PDF'i olustur."""
        if not PDF_AVAILABLE:
            messagebox.showerror("PDF Yok",
                "reportlab kütüphanesi yüklü değil. PDF oluşturulamıyor.\n\n"
                "Kurulum: pip install reportlab")
            return
        # Toplu sevk bilgileri
        head = self.db.fetch_one("""
            SELECT ts.belge_no, ts.tarih, m.unvan, m.yetkili, m.telefon, m.adres,
                   ts.notlar, ts.olusturan_kullanici
            FROM toplu_sevk ts
            LEFT JOIN musteri m ON m.id = ts.musteri_id
            WHERE ts.id=%s
        """, (ts_id,))
        if not head:
            messagebox.showerror("Hata", "Toplu sevk kaydı bulunamadı.")
            return
        belge, tarih, unvan, yetkili, tel, adres, notlar, olusturan = head
        _duz_ad, _duz_kod, duzenleyen_satir = pdf_duzenleyen_bilgisi(olusturan)

        # Kalemler + kaynak siparis bilgisi
        kalemler = self.db.fetch_all("""
            SELECT s.belge_no, COALESCE(st.urun_kodu,''), COALESCE(st.urun_adi,''),
                   tsk.miktar, tsk.birim, tsk.kg_miktar, tsk.adet_miktar
            FROM toplu_sevk_kalem tsk
            LEFT JOIN satis s ON s.id = tsk.kaynak_satis_id
            LEFT JOIN stok st ON st.id = tsk.urun_id
            WHERE tsk.toplu_sevk_id=%s
            ORDER BY s.belge_no, st.urun_kodu
        """, (ts_id,))

        # Kaynak siparis listesi (uniq)
        kaynak_siparisler = sorted(set(k[0] for k in kalemler if k[0]))

        # Dosya
        dosya = pdf_kayit_yolu("sevk", f"{belge}.pdf", musteri=unvan)

        try:
            from reportlab.lib.pagesizes import A5
            from reportlab.lib import colors
            from reportlab.lib.units import mm
            from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer,
                                              Table, TableStyle)
            from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
            from reportlab.lib.enums import TA_CENTER, TA_LEFT

            firma_unvan = self.db.ayar_al("firma_unvan", DEFAULT_AYARLAR.get("firma_unvan", ""))
            firma_tel = self.db.ayar_al("firma_telefon", "")
            firma_adres = self.db.ayar_al("firma_adres", "")

            register_pdf_fonts()
            # A5 portrait: 148x210mm, 7mm margin -> kullanilabilir 134mm
            doc = SimpleDocTemplate(dosya, pagesize=SEVK_PDF_A5 or A5,
                topMargin=7*mm, bottomMargin=7*mm,
                leftMargin=7*mm, rightMargin=7*mm)
            elems = []
            # A5 icin kompakt font boyutlari
            title_st = ParagraphStyle("title",
                fontName=PDF_FONT_BOLD, fontSize=15,
                alignment=TA_CENTER, spaceAfter=3)
            sub_st = ParagraphStyle("sub",
                fontName=PDF_FONT_NAME, fontSize=9,
                alignment=TA_CENTER, spaceAfter=2,
                textColor=colors.HexColor("#555"))
            h_st = ParagraphStyle("h",
                fontName=PDF_FONT_BOLD, fontSize=11, spaceAfter=2)
            n_st = ParagraphStyle("n",
                fontName=PDF_FONT_NAME, fontSize=10)
            kc_st = ParagraphStyle("kc",
                fontName=PDF_FONT_NAME, fontSize=9,
                textColor=colors.HexColor("#444"))

            # Baslik
            elems.append(Paragraph(firma_unvan, title_st))
            alt_b = []
            if firma_adres: alt_b.append(firma_adres)
            if firma_tel: alt_b.append(f"Tel: {firma_tel}")
            if alt_b:
                elems.append(Paragraph(" · ".join(alt_b), sub_st))
            elems.append(Spacer(1, 3))
            elems.append(Paragraph("TOPLU SEVK FİŞİ", title_st))
            elems.append(Spacer(1, 4))

            # Belge bilgileri - 4 kolon, toplam 134mm
            bilgi_data = [
                ["Belge No:", belge, "Tarih:", (tarih or "")[:10]],
                ["Müşteri:", unvan or "-", "Yetkili:", yetkili or "-"],
                ["Tel:", tel or "-", "Düzenleyen:", duzenleyen_satir or "-"],
            ]
            if adres:
                bilgi_data.append(["Adres:", adres, "", ""])
            t_bilgi = Table(bilgi_data, colWidths=[20*mm, 52*mm, 22*mm, 40*mm])
            t_bilgi.setStyle(TableStyle([
                ("FONT", (0, 0), (-1, -1), PDF_FONT_NAME, 9.5),
                ("FONT", (0, 0), (0, -1), PDF_FONT_BOLD, 9.5),
                ("FONT", (2, 0), (2, -1), PDF_FONT_BOLD, 9.5),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
                ("TOPPADDING", (0, 0), (-1, -1), 1),
            ]))
            elems.append(t_bilgi)
            elems.append(Spacer(1, 4))

            # KAYNAK SIPARISLER (referans no listesi)
            if kaynak_siparisler:
                kaynak_metni = "<b>Kaynak Sipariş No(ları):</b> " + ", ".join(kaynak_siparisler)
            else:
                kaynak_metni = "<b>Kaynak Sipariş:</b> -"
            elems.append(Paragraph(kaynak_metni, n_st))
            elems.append(Spacer(1, 3))

            # KALEMLER TABLOSU - 6 kolon, toplam 134mm
            kalem_data = [["#", "Ürün Kodu", "Ürün Adı", "Miktar", "Birim", "Ağırlık (kg)"]]
            sira = 0
            toplam_kg = 0
            toplam_miktar = 0
            for k in kalemler:
                sira += 1
                kaynak_belge, kod, ad, miktar, birim, kg_m, adet_m = k
                kalem_data.append([
                    str(sira),
                    kod or "-",
                    ad or "-",
                    fmt(miktar or 0),
                    birim or "",
                    fmt(kg_m or 0, 2) if kg_m else "-",
                ])
                toplam_kg += (kg_m or 0)
                toplam_miktar += (miktar or 0)
            # Toplam satiri
            kalem_data.append([
                "", "", "TOPLAM:",
                fmt(toplam_miktar), "",
                fmt(toplam_kg, 2) if toplam_kg else "-",
            ])

            # Kolon genislikleri toplam 134mm: 8+23+55+20+11+17
            t_kalem = Table(kalem_data,
                colWidths=[8*mm, 23*mm, 55*mm, 20*mm, 11*mm, 17*mm],
                repeatRows=1)
            t_kalem.setStyle(TableStyle([
                ("FONT", (0, 0), (-1, -1), PDF_FONT_NAME, 9.5),
                ("FONT", (0, 0), (-1, 0), PDF_FONT_BOLD, 9.5),
                ("FONT", (0, -1), (-1, -1), PDF_FONT_BOLD, 9.5),
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#37474F")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#ECEFF1")),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#90A4AE")),
                ("ALIGN", (0, 0), (-1, 0), "CENTER"),
                ("ALIGN", (3, 1), (3, -1), "RIGHT"),
                ("ALIGN", (5, 1), (5, -1), "RIGHT"),
                ("ALIGN", (0, 1), (0, -1), "CENTER"),
                ("ALIGN", (4, 1), (4, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
                ("TOPPADDING", (0, 0), (-1, -1), 2),
                ("LEFTPADDING", (0, 0), (-1, -1), 2),
                ("RIGHTPADDING", (0, 0), (-1, -1), 2),
            ]))
            elems.append(t_kalem)
            elems.append(Spacer(1, 6))

            if notlar:
                elems.append(Paragraph(f"<b>Not:</b> {notlar}", n_st))
                elems.append(Spacer(1, 4))

            # Imza alanlari - kompakt
            imza_data = [
                ["Teslim Eden", "", "Teslim Alan"],
                ["İmza/Kaşe", "", "İmza/Kaşe"],
            ]
            t_imza = Table(imza_data, colWidths=[58*mm, 18*mm, 58*mm])
            t_imza.setStyle(TableStyle([
                ("FONT", (0, 0), (-1, -1), PDF_FONT_NAME, 10),
                ("FONT", (0, 0), (-1, 0), PDF_FONT_BOLD, 10),
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("LINEABOVE", (0, 1), (0, 1), 0.5, colors.black),
                ("LINEABOVE", (2, 1), (2, 1), 0.5, colors.black),
                ("TOPPADDING", (0, 0), (-1, -1), 12),
            ]))
            elems.append(Spacer(1, 10))
            elems.append(t_imza)

            doc.build(elems)
            try:
                import os, sys
                if sys.platform.startswith("win"):
                    os.startfile(dosya)
                elif sys.platform == "darwin":
                    os.system(f'open "{dosya}"')
                else:
                    os.system(f'xdg-open "{dosya}"')
            except Exception:
                pass
            a5_mesaj = ""
            a5_uygun, boyut = pdf_a5_mi(dosya)
            if a5_uygun is False and boyut:
                messagebox.showwarning(
                    "PDF Boyutu",
                    f"Toplu sevk PDF A5 olusmadi.\n\n"
                    f"Olusan boyut: {boyut[0]:.1f} x {boyut[1]:.1f} mm\n"
                    f"Beklenen: 148.0 x 210.0 mm")
            elif a5_uygun:
                a5_mesaj = "\n\nSayfa boyutu: A5 (148 x 210 mm)"
            messagebox.showinfo("Başarılı", f"PDF oluşturuldu:\n{dosya}{a5_mesaj}")
        except Exception as ex:
            import traceback
            traceback.print_exc()
            messagebox.showerror("PDF Hatası",
                f"PDF oluşturulamadı:\n{ex}")

    def refresh_list(self):
        for r in self.tree.get_children():
            self.tree.delete(r)
        durum = self.cb_durum.get()
        q = """SELECT sv.id, s.belge_no, s.tarih,
            COALESCE(m.unvan, '(Silinmiş)'),
            sv.planlanan_tarih, s.genel_toplam,
            (SELECT COUNT(*) FROM satis_kalem WHERE satis_id=s.id),
            sv.durum, sv.notlar, s.id
            FROM sevkiyat sv
            JOIN satis s ON s.id = sv.satis_id
            LEFT JOIN musteri m ON s.musteri_id = m.id"""
        params = ()
        if durum and durum != "(Tümü)":
            q += " WHERE sv.durum=%s"
            params = (durum,)
        q += " ORDER BY sv.planlanan_tarih, sv.id DESC"
        bugun = date.today().isoformat()
        for row in self.db.fetch_all(q, params):
            sv_id, belge, tarih, musteri, plan, tutar, kalem_say, dur, notu, satis_id = row
            tag = ""
            if dur == "İptal":
                tag = "iptal"
            elif dur == "Tamamlandı":
                tag = "tamam"
            elif dur == "Beklemede":
                if plan and plan < bugun:
                    tag = "gecikti"
                else:
                    tag = "bekliyor"
            plan_g = plan or "(belirsiz)"
            self.tree.insert("", "end", values=(
                sv_id, belge, tarih[:10] if tarih else "", musteri,
                plan_g, fmt(tutar or 0), kalem_say, dur, notu or ""
            ), tags=(tag,))

    def detay_ac(self, event):
        sel = self.tree.selection()
        if not sel:
            return
        sv_id = self.tree.item(sel[0])["values"][0]
        SevkDetayDialog(self, self.db, sv_id, self.refresh_list, self.app)


class SevkDetayDialog(tk.Toplevel):
    def __init__(self, parent, db, sevkiyat_id, refresh_callback, app):
        super().__init__(parent)
        self.db = db
        self.sv_id = sevkiyat_id
        self.refresh_cb = refresh_callback
        self.app = app
        self.title("Sevkiyat Detayı")
        self.geometry("950x500")
        sv = db.fetch_one("""SELECT sv.id, s.belge_no, s.tarih, m.unvan, m.telefon,
            sv.planlanan_tarih, sv.durum, sv.notlar, s.id
            FROM sevkiyat sv JOIN satis s ON s.id=sv.satis_id
            LEFT JOIN musteri m ON s.musteri_id=m.id WHERE sv.id=%s""", (sevkiyat_id,))
        if not sv:
            self.destroy()
            return
        self.satis_id = sv[8]
        self.belge_no = sv[1]
        self.musteri_id = db.fetch_one("SELECT musteri_id FROM satis WHERE id=%s", (sv[8],))[0]
        self.durum = sv[6]
        bilgi = ttk.LabelFrame(self, text="Sevkiyat Bilgileri", padding=10)
        bilgi.pack(fill="x", padx=10, pady=5)
        ttk.Label(bilgi, text=f"Belge No: {sv[1]}", font=("Arial", 10, "bold")).grid(row=0, column=0, sticky="w", padx=10)
        ttk.Label(bilgi, text=f"Satış Tarihi: {sv[2]}").grid(row=0, column=1, sticky="w", padx=10)
        ttk.Label(bilgi, text=f"Müşteri: {sv[3] or '-'}").grid(row=1, column=0, sticky="w", padx=10)
        ttk.Label(bilgi, text=f"Telefon: {sv[4] or '-'}").grid(row=1, column=1, sticky="w", padx=10)
        ttk.Label(bilgi, text=f"Planlanan: {sv[5] or '(belirsiz)'}").grid(row=2, column=0, sticky="w", padx=10)
        renk = "green" if sv[6] == "Tamamlandı" else ("red" if sv[6] == "İptal" else "orange")
        ttk.Label(bilgi, text=f"Durum: {sv[6]}", foreground=renk,
                  font=("Arial", 10, "bold")).grid(row=2, column=1, sticky="w", padx=10)
        if sv[7]:
            ttk.Label(bilgi, text=f"Not: {sv[7]}").grid(row=3, column=0, columnspan=2, sticky="w", padx=10, pady=3)

        kalem_frame = ttk.LabelFrame(self, text="Sevk Edilecek Kalemler", padding=5)
        kalem_frame.pack(fill="both", expand=True, padx=10, pady=5)
        cols = ("id", "kod", "ad", "birim", "satilan", "fiyat", "sevk_edilen", "kalan", "sevk_durum")
        self.tree = ttk.Treeview(kalem_frame, columns=cols, show="headings")
        for c, t, w, a in [
            ("id", "ID", 40, "center"), ("kod", "Kod", 90, "w"),
            ("ad", "Ürün", 250, "w"), ("birim", "Birim", 60, "center"),
            ("satilan", "Satılan", 80, "e"),
            ("fiyat", "Fiyat", 80, "e"),
            ("sevk_edilen", "Sevk Edilen", 90, "e"),
            ("kalan", "Bekleyen", 80, "e"),
            ("sevk_durum", "Durum", 100, "center"),
        ]:
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor=a)
        self.tree.pack(fill="both", expand=True, side="left")
        sb = ttk.Scrollbar(kalem_frame, orient="vertical", command=self.tree.yview)
        sb.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.tag_configure("kalan", background="#FFF9C4")
        self.tree.tag_configure("tamam", background="#C8E6C9")
        self.kalemleri_yukle()
        btn = ttk.Frame(self)
        btn.pack(fill="x", padx=10, pady=10)
        # Sevk butonlari: sadece sevkiyat_yaz yetkisi olanlarda (admin/yonetici/depo)
        if self.durum == "Beklemede" and self.db.yetki_var("sevkiyat_yaz"):
            ttk.Button(btn, text="✓ Tamamen Sevk Et",
                       command=self.tam_sevk).pack(side="left", padx=3)
            ttk.Button(btn, text="◐ Kısmi Sevk Et",
                       command=self.kismi_sevk).pack(side="left", padx=3)
            ttk.Button(btn, text="✓✓ Tüm Kalemleri Sevk Et",
                       command=self.tum_sevk).pack(side="left", padx=3)
        ttk.Button(btn, text="Kapat", command=self.destroy).pack(side="right", padx=3)

    def kalemleri_yukle(self):
        for r in self.tree.get_children():
            self.tree.delete(r)
        for row in self.db.fetch_all("""SELECT sk.id, st.urun_kodu, st.urun_adi, sk.birim, sk.miktar,
            sk.birim_fiyat, sk.sevk_edilen, sk.sevk_durumu FROM satis_kalem sk
            LEFT JOIN stok st ON st.id=sk.urun_id WHERE sk.satis_id=%s""", (self.satis_id,)):
            sk_id, kod, ad, birim, satilan, fiyat, sevk_ed, durum = row
            kalan = (satilan or 0) - (sevk_ed or 0)
            tag = "tamam" if kalan <= 0 else "kalan"
            self.tree.insert("", "end", values=(
                sk_id, kod or "-", ad or "-", birim,
                fmt(satilan), fmt(fiyat or 0), fmt(sevk_ed or 0), fmt(kalan), durum or "Beklemede"
            ), tags=(tag,))

    def tam_sevk(self):
        sel = self.tree.selection()
        if not sel:
            return
        v = self.tree.item(sel[0])["values"]
        sk_id = v[0]
        kalan = parse_num(v[7])
        if kalan <= 0:
            messagebox.showinfo("Bilgi", "Bu kalem zaten sevk edilmiş.")
            return
        self._sevk_uygula(sk_id, kalan)

    def kismi_sevk(self):
        sel = self.tree.selection()
        if not sel:
            return
        v = self.tree.item(sel[0])["values"]
        sk_id = v[0]
        kalan = parse_num(v[7])
        if kalan <= 0:
            messagebox.showinfo("Bilgi", "Bu kalem zaten sevk edilmiş.")
            return
        dlg = tk.Toplevel(self)
        dlg.title("Kısmi Sevk")
        dlg.geometry("350x150")
        dlg.transient(self)
        dlg.grab_set()
        ttk.Label(dlg, text=f"Bekleyen miktar: {fmt(kalan)} {v[3]}",
                  font=("Arial", 10)).pack(pady=10)
        ttk.Label(dlg, text="Sevk edilecek miktar:").pack()
        e = ttk.Entry(dlg, width=15)
        e.pack(pady=5)
        e.focus_set()
        def onay():
            mk = parse_num(e.get())
            if mk <= 0 or mk > kalan:
                messagebox.showwarning("Uyarı", f"Miktar 0 ile {fmt(kalan)} arasında olmalı!", parent=dlg)
                return
            dlg.destroy()
            self._sevk_uygula(sk_id, mk)
        ttk.Button(dlg, text="Sevk Et", command=onay).pack(pady=5)
        e.bind("<Return>", lambda ev: onay())

    def tum_sevk(self):
        if not messagebox.askyesno("Onay", "Tüm bekleyen kalemler sevk edilecek. Devam?"):
            return
        for child in self.tree.get_children():
            v = self.tree.item(child)["values"]
            kalan = parse_num(v[7])
            if kalan > 0:
                self._sevk_uygula(v[0], kalan, sessiz=True)
        messagebox.showinfo("Başarılı", "Tüm bekleyen kalemler sevk edildi.")

    def _sevk_uygula(self, satis_kalem_id, miktar, sessiz=False):
        sk = self.db.fetch_one("SELECT urun_id, miktar, sevk_edilen, birim, birim_fiyat, adet_miktar, kg_miktar FROM satis_kalem WHERE id=%s",
                               (satis_kalem_id,))
        if not sk:
            return
        urun_id, top_miktar, sevk_ed, birim, fiyat, adet_miktar, kg_miktar = sk
        sevk_ed = sevk_ed or 0
        yeni_sevk = sevk_ed + miktar
        onceki_stok_sevk = oranli_stok_miktari(sevk_ed, top_miktar, adet_miktar)
        yeni_stok_sevk = oranli_stok_miktari(min(yeni_sevk, top_miktar or yeni_sevk),
                                             top_miktar, adet_miktar)
        stok_miktar = max(0, yeni_stok_sevk - onceki_stok_sevk)
        onceki_kg_sevk = oranli_kg_miktari(sevk_ed, top_miktar, kg_miktar)
        yeni_kg_sevk = oranli_kg_miktari(min(yeni_sevk, top_miktar or yeni_sevk),
                                         top_miktar, kg_miktar)
        hareket_kg = max(0, yeni_kg_sevk - onceki_kg_sevk)

        # TRANSACTION: sevk işlemi atomik (stok düşme + hareket + güncelleme)
        try:
            with self.db.transaction():
                # Stoktan düş + rezervden de düş
                self.db.execute("UPDATE stok SET miktar = miktar - %s, rezerv = rezerv - %s WHERE id=%s",
                                (stok_miktar, stok_miktar, urun_id))
                # Stok hareketi yaz
                stok_hareket_kaydet(self.db, urun_id, self.musteri_id, self.belge_no, "",
                    "Sevkiyat", 0, stok_miktar, fiyat, datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    hareket_kg if (kg_miktar or 0) > 0 else 0, "Sevkiyat")
                if yeni_sevk >= top_miktar:
                    self.db.execute("""UPDATE satis_kalem SET sevk_edilen=%s, sevk_durumu='Tamamlandı', sevk_tarihi=%s
                        WHERE id=%s""", (yeni_sevk, date.today().isoformat(), satis_kalem_id))
                else:
                    self.db.execute("""UPDATE satis_kalem SET sevk_edilen=%s, sevk_durumu='Kısmi'
                        WHERE id=%s""", (yeni_sevk, satis_kalem_id))
                self.db.execute("""INSERT INTO sevkiyat_kalem (sevkiyat_id, satis_kalem_id, miktar)
                    VALUES (%s,%s,%s)""", (self.sv_id, satis_kalem_id, miktar))
                eksik = self.db.fetch_one("""SELECT COUNT(*) FROM satis_kalem
                    WHERE satis_id=%s AND sevk_edilen < miktar""", (self.satis_id,))[0]
                if eksik == 0:
                    self.db.execute("""UPDATE sevkiyat SET durum='Tamamlandı', gerceklesen_tarih=%s
                        WHERE id=%s""", (date.today().isoformat(), self.sv_id))
                    self.durum = "Tamamlandı"
        except Exception as ex:
            messagebox.showerror("Sevkiyat Hatası",
                f"Sevkiyat kaydedilemedi, işlemler geri alındı.\n\nHata: {ex}")
            return

        self.kalemleri_yukle()
        self.refresh_cb()
        self.app.refresh_all()
        if not sessiz:
            messagebox.showinfo("Başarılı", f"{fmt(miktar)} sevk edildi, stoktan düşüldü.")


# =====================================================
# İADE DİYALOGU (kısmi/tam iade)
# =====================================================
class IadeDialog(tk.Toplevel):
    """Bir satışın kalemlerini kısmi veya tam iade etme diyaloğu.
    Stok geri eklenir, satışta iade işaretlenir, cari ekstreye iade satırı düşer."""

    def __init__(self, parent, db, satis_id, app=None, on_done=None):
        super().__init__(parent)
        self.db = db
        self.satis_id = satis_id
        self.app = app
        self.on_done = on_done

        s = db.fetch_one("""SELECT s.belge_no, s.tarih, s.musteri_id, s.satis_tipi,
            s.odenecek, s.iade_durumu, s.iade_tutari, m.unvan
            FROM satis s LEFT JOIN musteri m ON m.id=s.musteri_id WHERE s.id=%s""", (satis_id,))
        if not s:
            self.destroy()
            return
        self.belge_no, self.tarih, self.musteri_id, self.satis_tipi, \
            self.odenecek, self.iade_durumu, self.iade_tutari, self.unvan = s

        self.title(f"Kısmi İade - {self.belge_no}")
        self.geometry("950x600")
        self.transient(parent.winfo_toplevel())
        self.grab_set()

        # Pencereyi ekran ortasına
        self.update_idletasks()
        ekran_w = self.winfo_screenwidth()
        ekran_h = self.winfo_screenheight()
        x = (ekran_w - 950) // 2
        y = max(20, (ekran_h - 600) // 2 - 30)
        self.geometry(f"950x600+{x}+{y}")

        ust = ttk.LabelFrame(self, text="Satış Bilgileri", padding=10)
        ust.pack(side="top", fill="x", padx=10, pady=5)
        ttk.Label(ust, text=f"Belge No: {self.belge_no}",
                  font=("Arial", 10, "bold")).pack(side="left", padx=10)
        ttk.Label(ust, text=f"Müşteri: {self.unvan or '(silinmiş)'}").pack(side="left", padx=10)
        ttk.Label(ust, text=f"Tip: {self.satis_tipi}").pack(side="left", padx=10)
        renk = "green" if self.iade_durumu == "Yok" else ("orange" if self.iade_durumu == "Kısmi" else "red")
        ttk.Label(ust, text=f"İade Durumu: {self.iade_durumu}",
                  foreground=renk, font=("Arial", 10, "bold")).pack(side="left", padx=10)

        bilgi = ttk.Label(self,
            text="ℹ Her kalem için iade etmek istediğiniz miktarı girin. "
                 "Çift tık ile manuel düzenleme, sağ tık ile hepsi/sıfır seçenekleri.",
            foreground="darkblue", padding=10)
        bilgi.pack(side="top", fill="x")

        # ALT BUTONLARI ÖNCE PACK ET (side=bottom) - boyut taşsa bile sabit altta kalsın
        # Aksiyon butonları
        btn = ttk.Frame(self, padding=10)
        btn.pack(side="bottom", fill="x")
        ttk.Button(btn, text="✓ İADEYİ ONAYLA",
                   command=self._iade_onayla, width=25).pack(side="right", padx=5)
        ttk.Button(btn, text="İptal",
                   command=self.destroy).pack(side="right", padx=5)
        ttk.Label(btn,
            text="⚠ Onaylanan iade: stok geri eklenir, cari ekstreye iade satırı düşer.",
            foreground="darkblue").pack(side="left", padx=5)
        ttk.Separator(self, orient="horizontal").pack(side="bottom", fill="x")

        # Hızlı butonlar + toplam (alt buton bölümünden hemen üstte sabit)
        alt = ttk.Frame(self, padding=8)
        alt.pack(side="bottom", fill="x", padx=10)
        ttk.Button(alt, text="↩ Tümünü İade Et",
                   command=self._hepsi_iade).pack(side="left", padx=5)
        ttk.Button(alt, text="0 Yap (Hiçbiri)",
                   command=self._hicbiri_iade).pack(side="left", padx=5)

        self.lbl_toplam = ttk.Label(alt, text="İade Toplamı: 0,00 TL",
                                      font=("Arial", 11, "bold"),
                                      foreground="red")
        self.lbl_toplam.pack(side="right", padx=10)

        # Kalem listesi - ORTADA, kalan tum alani kaplasin
        kalem_frame = ttk.LabelFrame(self,
            text="İade Edilecek Kalemler — Çift tıkla miktarı düzenle", padding=5)
        kalem_frame.pack(side="top", fill="both", expand=True, padx=10, pady=5)

        cols = ("no", "kod", "ad", "satilan", "sevk", "iade_onceki",
                "iade_yeni", "fiyat", "iade_tutar")
        self.tree = ttk.Treeview(kalem_frame, columns=cols, show="headings", height=12)
        for c, t, w, a in [
            ("no", "#", 30, "center"),
            ("kod", "Kod", 80, "w"),
            ("ad", "Ürün", 240, "w"),
            ("satilan", "Satılan", 70, "e"),
            ("sevk", "Sevk", 70, "e"),
            ("iade_onceki", "Önceki İade", 90, "e"),
            ("iade_yeni", "Yeni İade", 90, "e"),
            ("fiyat", "Fiyat", 80, "e"),
            ("iade_tutar", "İade Tutarı", 110, "e"),
        ]:
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor=a)
        self.tree.pack(fill="both", expand=True, side="left")
        sb = ttk.Scrollbar(kalem_frame, orient="vertical", command=self.tree.yview)
        sb.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.tag_configure("yapildi", background="#FFE0B2", foreground="#666")
        self.tree.tag_configure("yeni", background="#C8E6C9")
        self.tree.bind("<Double-1>", self._miktar_duzenle)

        # Kalem datasını yükle
        self.kalem_data = {}  # sk_id -> dict
        rows = db.fetch_all("""SELECT sk.id, sk.urun_id, st.urun_kodu, st.urun_adi,
            sk.miktar, sk.sevk_edilen, sk.iade_edilen, sk.birim_fiyat, sk.tutar, sk.adet_miktar, sk.kg_miktar
            FROM satis_kalem sk LEFT JOIN stok st ON st.id=sk.urun_id
            WHERE sk.satis_id=%s ORDER BY sk.id""", (satis_id,))
        for i, r in enumerate(rows, 1):
            sk_id, urun_id, kod, ad, miktar, sevk_ed, iade_ed, fiyat, tutar, adet_miktar, kg_miktar = r
            kalan_iade = (sevk_ed or 0) - (iade_ed or 0)  # sevk edilenden iade edilebilir
            self.kalem_data[str(sk_id)] = {
                "urun_id": urun_id, "kod": kod, "ad": ad,
                "miktar": miktar or 0,
                "adet_miktar": adet_miktar or 0,
                "kg_miktar": kg_miktar or 0,
                "sevk_edilen": sevk_ed or 0,
                "iade_onceki": iade_ed or 0,
                "iade_yeni": 0,  # bu seferki iade miktarı
                "kalan_iade": kalan_iade,
                "fiyat": fiyat or 0,
                "tutar": tutar or 0
            }
            self.tree.insert("", "end", iid=str(sk_id), values=(
                i, kod or "-", ad or "-",
                fmt(miktar), fmt(sevk_ed or 0),
                fmt(iade_ed or 0) if iade_ed else "-",
                "0", fmt(fiyat or 0), "-"
            ))

    def _miktar_duzenle(self, event=None):
        sel = self.tree.selection()
        if not sel:
            return
        sk_id = sel[0]
        data = self.kalem_data.get(sk_id)
        if not data:
            return

        if data["kalan_iade"] <= 0:
            messagebox.showinfo("Bilgi",
                "Bu kalemde iade edilebilecek miktar yok.\n"
                f"Satılan: {fmt(data['miktar'])}\n"
                f"Sevk edilen: {fmt(data['sevk_edilen'])}\n"
                f"Önceki iade: {fmt(data['iade_onceki'])}",
                parent=self)
            return

        dlg = tk.Toplevel(self)
        dlg.title("İade Miktarı")
        dlg.geometry("400x230")
        dlg.transient(self)
        dlg.grab_set()
        ttk.Label(dlg, text=f"{data['kod']} - {data['ad']}",
                  font=("Arial", 10, "bold")).pack(pady=8, padx=10)
        info = ttk.Frame(dlg)
        info.pack(pady=5)
        ttk.Label(info, text=f"Sevk edilen: {fmt(data['sevk_edilen'])}").pack(anchor="w")
        ttk.Label(info, text=f"Önceki iade: {fmt(data['iade_onceki'])}").pack(anchor="w")
        ttk.Label(info, text=f"İade edilebilir: {fmt(data['kalan_iade'])}",
                  foreground="darkgreen", font=("Arial", 10, "bold")).pack(anchor="w")

        ttk.Label(dlg, text="İade edilecek miktar:",
                  font=("Arial", 10)).pack(pady=(10, 3))
        e = ttk.Entry(dlg, width=15, font=("Arial", 12))
        e.pack()
        e.insert(0, fmt(data["iade_yeni"]) if data["iade_yeni"] else "")
        e.focus_set()
        e.select_range(0, "end")

        def kaydet():
            try:
                yeni = parse_num(e.get())
                if yeni < 0:
                    raise ValueError("0'dan küçük olamaz")
                if yeni > data["kalan_iade"]:
                    messagebox.showwarning("Uyarı",
                        f"İade miktarı {fmt(data['kalan_iade'])}'den büyük olamaz!",
                        parent=dlg)
                    return
                data["iade_yeni"] = yeni
                self._tree_yenile(sk_id)
                self._toplam_guncelle()
                dlg.destroy()
            except Exception as ex:
                messagebox.showwarning("Hata", f"Geçersiz miktar: {ex}", parent=dlg)
        ttk.Button(dlg, text="Kaydet", command=kaydet).pack(pady=10)
        e.bind("<Return>", lambda ev: kaydet())

    def _tree_yenile(self, sk_id):
        data = self.kalem_data[sk_id]
        v = list(self.tree.item(sk_id, "values"))
        v[6] = fmt(data["iade_yeni"]) if data["iade_yeni"] else "0"
        v[8] = fmt(data["iade_yeni"] * data["fiyat"]) if data["iade_yeni"] else "-"
        tag = "yeni" if data["iade_yeni"] > 0 else ""
        self.tree.item(sk_id, values=v, tags=(tag,))

    def _toplam_guncelle(self):
        toplam = sum(d["iade_yeni"] * d["fiyat"] for d in self.kalem_data.values())
        self.lbl_toplam.config(text=f"İade Toplamı: {fmt(toplam)} TL")

    def _hepsi_iade(self):
        for sk_id, data in self.kalem_data.items():
            if data["kalan_iade"] > 0:
                data["iade_yeni"] = data["kalan_iade"]
                self._tree_yenile(sk_id)
        self._toplam_guncelle()

    def _hicbiri_iade(self):
        for sk_id, data in self.kalem_data.items():
            data["iade_yeni"] = 0
            self._tree_yenile(sk_id)
        self._toplam_guncelle()

    def _iade_onayla(self):
        iadeler = [(sk_id, d) for sk_id, d in self.kalem_data.items() if d["iade_yeni"] > 0]
        if not iadeler:
            messagebox.showwarning("Uyarı", "İade edilecek kalem yok!", parent=self)
            return

        # Tutar hesabı
        iade_ara = sum(oranli_kg_miktari(d["iade_yeni"], d["miktar"], d.get("kg_miktar", 0)) * d["fiyat"]
                       if d.get("kg_miktar", 0) else d["iade_yeni"] * d["fiyat"]
                       for _, d in iadeler)
        # KDV/tevkifat aynı oranlarla hesapla
        iade_kdv, iade_tev, iade_genel, iade_odenecek, _ = hesapla_kdv_tevkifat(
            iade_ara, self.satis_tipi, self.db)

        mesaj = "İADE ÖZETİ:\n\n"
        for sk_id, d in iadeler:
            iade_fiyat_miktari = oranli_kg_miktari(d["iade_yeni"], d["miktar"], d.get("kg_miktar", 0)) \
                if d.get("kg_miktar", 0) else d["iade_yeni"]
            if d.get("kg_miktar", 0):
                mesaj += f"• {d['kod']} - {d['ad'][:30]}: {fmt(d['iade_yeni'])} adet / {fmt(iade_fiyat_miktari)} kg = {fmt(iade_fiyat_miktari * d['fiyat'])} TL\n"
            else:
                mesaj += f"• {d['kod']} - {d['ad'][:30]}: {fmt(d['iade_yeni'])} {fmt(d['fiyat'])} = {fmt(iade_fiyat_miktari * d['fiyat'])} TL\n"
        mesaj += f"\nAra Toplam: {fmt(iade_ara)} TL\n"
        if iade_kdv > 0:
            mesaj += f"KDV: {fmt(iade_kdv)} TL\n"
        if iade_tev > 0:
            mesaj += f"Tevkifat: -{fmt(iade_tev)} TL\n"
        mesaj += f"İADE TOPLAMI: {fmt(iade_odenecek)} TL\n\n"
        mesaj += "Onaylıyor musunuz?"

        if not messagebox.askyesno("İade Onayı", mesaj, parent=self):
            return

        tarih_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        # Benzersiz iade belge no
        iade_belge_no = f"IAD-{datetime.now().strftime('%Y%m%d-%H%M%S')}-{secrets.token_hex(2)}"

        # TRANSACTION: tüm iade işlemleri atomik
        try:
            with self.db.transaction():
                # Her kalem için iade işlemini uygula
                for sk_id, d in iadeler:
                    yeni_iade = (d["iade_onceki"] or 0) + d["iade_yeni"]
                    onceki_stok_iade = oranli_stok_miktari(
                        d["iade_onceki"], d["miktar"], d.get("adet_miktar", 0))
                    yeni_stok_iade = oranli_stok_miktari(
                        yeni_iade, d["miktar"], d.get("adet_miktar", 0))
                    stok_iade = max(0, yeni_stok_iade - onceki_stok_iade)
                    onceki_kg_iade = oranli_kg_miktari(
                        d["iade_onceki"], d["miktar"], d.get("kg_miktar", 0))
                    yeni_kg_iade = oranli_kg_miktari(
                        yeni_iade, d["miktar"], d.get("kg_miktar", 0))
                    hareket_kg = max(0, yeni_kg_iade - onceki_kg_iade)
                    self.db.execute("""UPDATE satis_kalem SET iade_edilen=%s, iade_tarihi=%s
                        WHERE id=%s""", (yeni_iade, tarih_str, int(sk_id)))
                    # Stok geri ekle
                    self.db.execute("UPDATE stok SET miktar = miktar + %s WHERE id=%s",
                                    (stok_iade, d["urun_id"]))
                    # Stok hareketi (giriş olarak)
                    stok_hareket_kaydet(self.db, d["urun_id"], self.musteri_id,
                        iade_belge_no, "",
                        f"İade ({self.belge_no})",
                        stok_iade, 0, d["fiyat"], tarih_str,
                        hareket_kg if d.get("kg_miktar", 0) else 0, "İade")

                # Satışın iade durumunu güncelle
                durum_kontrol = self.db.fetch_one("""SELECT
                    COALESCE(SUM(sevk_edilen), 0) AS tsevk,
                    COALESCE(SUM(iade_edilen), 0) AS tiade
                    FROM satis_kalem WHERE satis_id=%s""", (self.satis_id,))
                if durum_kontrol:
                    tsevk, tiade = durum_kontrol
                    if tiade >= tsevk and tsevk > 0:
                        yeni_iade_durumu = "Tam"
                    elif tiade > 0:
                        yeni_iade_durumu = "Kısmi"
                    else:
                        yeni_iade_durumu = "Yok"
                else:
                    yeni_iade_durumu = "Kısmi"

                yeni_iade_tutari = (self.iade_tutari or 0) + iade_odenecek
                self.db.execute("""UPDATE satis SET iade_durumu=%s, iade_tutari=%s
                    WHERE id=%s""", (yeni_iade_durumu, yeni_iade_tutari, self.satis_id))

                # Cari ekstreye iade satırı: alacak olarak ekle
                self.db.execute("""INSERT INTO cari_hareket
                    (tarih, musteri_id, evrak_no, aciklama, borc, alacak, tip)
                    VALUES (%s,%s,%s,%s,%s,%s,%s)""",
                    (tarih_str, self.musteri_id, iade_belge_no,
                     f"İade ({self.belge_no}) - {len(iadeler)} kalem",
                     0, iade_odenecek, "İade"))
        except Exception as ex:
            messagebox.showerror("İade Hatası",
                f"İade kaydedilemedi, tüm işlemler geri alındı.\n\nHata: {ex}\n\n"
                f"Veriler güvende.", parent=self)
            return

        messagebox.showinfo("Başarılı",
            f"İade kaydedildi!\n\n"
            f"İade Belge: {iade_belge_no}\n"
            f"Tutar: {fmt(iade_odenecek)} TL\n"
            f"Satış İade Durumu: {yeni_iade_durumu}",
            parent=self)

        if self.app:
            try:
                self.app.refresh_all()
            except Exception:
                pass
        if self.on_done:
            try:
                self.on_done()
            except Exception:
                pass
        self.destroy()


# =====================================================
# SATIŞ DETAY PENCERESİ (mini PDF görünümü)
# =====================================================
class OdemeTamamlaDialog(tk.Toplevel):
    def __init__(self, parent, kalan_tutar):
        super().__init__(parent)
        self.sonuc = None
        self.kalan_tutar = max(0, kalan_tutar or 0)

        self.title("Ödeme Tamamla")
        self.geometry("420x260")
        self.resizable(False, False)
        self.transient(parent.winfo_toplevel())
        self.grab_set()

        main = ttk.Frame(self, padding=15)
        main.pack(fill="both", expand=True)
        ttk.Label(main, text=f"Kalan: {fmt(self.kalan_tutar)} TL",
                  font=("Segoe UI Semibold", 12),
                  foreground=UI["primary_dark"]).pack(anchor="w", pady=(0, 10))

        form = ttk.LabelFrame(main, text="Tahsilat Bilgisi", padding=10)
        form.pack(fill="x")

        ttk.Label(form, text="Ödeme Şekli:").grid(row=0, column=0, sticky="w", padx=4, pady=5)
        self.cb_sekil = ttk.Combobox(form, values=ODEME_TIPLERI, state="readonly", width=22)
        self.cb_sekil.grid(row=0, column=1, sticky="we", padx=4, pady=5)
        self.cb_sekil.set(ODEME_TIPLERI[0])

        ttk.Label(form, text="Tutar:").grid(row=1, column=0, sticky="w", padx=4, pady=5)
        self.e_tutar = ttk.Entry(form, width=24)
        self.e_tutar.grid(row=1, column=1, sticky="we", padx=4, pady=5)
        self.e_tutar.insert(0, fmt(self.kalan_tutar))

        ttk.Label(form, text="Not:").grid(row=2, column=0, sticky="w", padx=4, pady=5)
        self.e_not = ttk.Entry(form, width=24)
        self.e_not.grid(row=2, column=1, sticky="we", padx=4, pady=5)
        form.columnconfigure(1, weight=1)

        btn = ttk.Frame(main)
        btn.pack(fill="x", pady=(14, 0))
        ttk.Button(btn, text="Vazgeç", command=self.destroy).pack(side="right", padx=5)
        ttk.Button(btn, text="Ödemeyi Kaydet", command=self._onayla,
                   style="Success.TButton").pack(side="right", padx=5)

        self.bind("<Return>", lambda e: self._onayla())
        self.bind("<Escape>", lambda e: self.destroy())
        self.e_tutar.focus_set()
        self.e_tutar.selection_range(0, tk.END)

    def _onayla(self):
        tutar = parse_num(self.e_tutar.get())
        if tutar <= 0:
            messagebox.showwarning("Uyarı", "Ödeme tutarı sıfırdan büyük olmalı.", parent=self)
            return
        if tutar > self.kalan_tutar + 0.01:
            messagebox.showwarning("Uyarı",
                f"Ödeme tutarı kalan tutardan büyük olamaz.\nKalan: {fmt(self.kalan_tutar)} TL",
                parent=self)
            return
        self.sonuc = {
            "tutar": tutar,
            "odeme_sekli": self.cb_sekil.get() or ODEME_TIPLERI[0],
            "not": self.e_not.get().strip(),
        }
        self.destroy()

    def goster(self):
        self.wait_window()
        return self.sonuc


class SatisDetayWindow(tk.Toplevel):
    """Bir satışın detayını fatura/teklif benzeri biçimde gösterir.
    Basit yapı: butonlar altta sabit, ürün tablosu kalan alanı doldurur.

    Opsiyonel navigasyon: kardes_idler verilirse alt barda ◀/▶ butonları
    görünür. Bu pencereyi kapatıp aynı listede önceki/sonraki satışı açar.
    """
    def __init__(self, parent, db, satis_id, app=None,
                 kardes_idler=None, mevcut_idx=None,
                 _pencere_durumu=None):
        super().__init__(parent)
        self.db = db
        self.satis_id = satis_id
        self.app = app
        # Navigasyon bilgisi (opsiyonel)
        self._parent = parent
        self._kardes_idler = list(kardes_idler) if kardes_idler else None
        self._mevcut_idx = mevcut_idx if (
            kardes_idler and mevcut_idx is not None
            and 0 <= mevcut_idx < len(kardes_idler)
        ) else None

        s = db.fetch_one("""SELECT s.belge_no, s.tarih, s.musteri_id, s.satis_tipi, s.kaynak,
            s.ara_toplam, s.kdv_tutari, s.tevkifat_tutari, s.genel_toplam, s.odenecek, s.durum,
            m.unvan, m.yetkili, m.telefon, m.adres, m.eta_cari_kodu,
            s.odeme_durumu, s.odeme_sekli, s.odeme_tarihi
            FROM satis s LEFT JOIN musteri m ON m.id=s.musteri_id WHERE s.id=%s""", (satis_id,))
        if not s:
            self.destroy()
            return
        belge, tarih, musteri_id, tip, kaynak, ara, kdv, tev, genel, odenecek, durum, \
            unvan, yetkili, telefon, adres, eta_kod, odeme_durumu, odeme_sekli, odeme_tarihi = s
        self.belge_no = belge
        self.musteri_id = musteri_id
        self.odenecek = odenecek or 0
        self.tahsilat_toplam = satis_tahsilat_toplami(db, belge)
        self.kalan_odeme = max(0, self.odenecek - (self.tahsilat_toplam or 0))
        self.odeme_metni = satis_odeme_metni(self.odenecek, self.tahsilat_toplam,
                                             odeme_durumu, odeme_sekli)

        self.title(f"Satış Detayı - {belge}")

        # Pencere boyutu - ekrana göre dinamik (4K destek)
        self.update_idletasks()
        ekran_w = self.winfo_screenwidth()
        ekran_h = self.winfo_screenheight()
        w = min(1100, max(950, int(ekran_w * 0.55)))
        h = min(950, max(750, int(ekran_h * 0.80)))
        x = (ekran_w - w) // 2
        y = max(20, (ekran_h - h) // 2 - 30)
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.minsize(850, 600)

        # Navigasyondan geldiyse önceki pencerenin boyut/durumunu devral
        if _pencere_durumu:
            try:
                geo = _pencere_durumu.get("geometry")
                if geo:
                    self.geometry(geo)
                if _pencere_durumu.get("zoomed"):
                    # Linux'ta 'zoomed' state desteklenmeyebilir; sessizce yut
                    try:
                        self.state("zoomed")
                    except Exception:
                        try:
                            self.attributes("-zoomed", True)
                        except Exception:
                            pass
            except Exception:
                pass

        # ÖNCE ALT BUTONLAR (sabit alta yapışsın diye ilk pack)
        btn = ttk.Frame(self, padding=8)
        btn.pack(side="bottom", fill="x")
        ttk.Button(btn, text="📄 Fatura/Teklif PDF", command=self._pdf_fatura,
                   width=22).pack(side="left", padx=5)
        ttk.Button(btn, text="🚚 Sevk Emri PDF (A5)", command=self._pdf_sevk,
                   width=24).pack(side="left", padx=5)
        ttk.Button(btn, text="🖨 Sevk Kağıdı Yazdır", command=self._sevk_yazdir,
                   width=22).pack(side="left", padx=5)
        # Odeme tamamla: tahsilat yetkisi VEYA odeme durumu degistirme yetkisi gerekiyor
        odeme_yetkisi = db.yetki_var("tahsilat_yaz") or db.yetki_var("odeme_durumu_degistir")
        if durum != "İptal" and tip != "Stok Düşme Formu" and self.kalan_odeme > 0.01 and odeme_yetkisi:
            ttk.Button(btn, text="Ödeme Tamamla", command=self._odeme_tamamla,
                       style="Success.TButton", width=18).pack(side="left", padx=5)
        # İade butonu: satis_iade yetkisi olanlarda, sadece aktif satışlarda
        if durum != "İptal" and db.yetki_var("satis_iade"):
            iade_buton_metni = "↩️ Kısmi İade Et"
            iade_durumu = self.db.fetch_one("SELECT iade_durumu FROM satis WHERE id=%s",
                                              (satis_id,))
            iade_durumu_str = iade_durumu[0] if iade_durumu else "Yok"
            if iade_durumu_str == "Kısmi":
                iade_buton_metni = f"↩️ İade Ekle (Mevcut: Kısmi)"
            elif iade_durumu_str == "Tam":
                iade_buton_metni = "↩️ İade (Tamamlandı)"
            ttk.Button(btn, text=iade_buton_metni, command=self._iade_ac,
                       width=24).pack(side="left", padx=5)
        ttk.Button(btn, text="Kapat", command=self.destroy, width=12).pack(side="right", padx=5)

        # Navigasyon butonları (sadece kardes_idler verilmişse)
        if self._kardes_idler is not None and self._mevcut_idx is not None:
            toplam = len(self._kardes_idler)
            sirano = self._mevcut_idx + 1
            ileri_state = "normal" if self._mevcut_idx < toplam - 1 else "disabled"
            geri_state = "normal" if self._mevcut_idx > 0 else "disabled"
            # Kompakt: tek karakter ikon + ortada sıra göstergesi
            self._btn_ileri = ttk.Button(btn, text="▶",
                                          command=lambda: self._navige_et(1),
                                          width=3, state=ileri_state)
            self._btn_ileri.pack(side="right", padx=1)
            ttk.Label(btn, text=f"{sirano}/{toplam}",
                      foreground="#475569",
                      font=("Segoe UI", 9, "bold")).pack(side="right", padx=4)
            self._btn_geri = ttk.Button(btn, text="◀",
                                         command=lambda: self._navige_et(-1),
                                         width=3, state=geri_state)
            self._btn_geri.pack(side="right", padx=1)
            # Klavye kısayolları
            self.bind("<Alt-Left>", lambda e: self._navige_et(-1))
            self.bind("<Alt-Right>", lambda e: self._navige_et(1))
            self.bind("<Prior>", lambda e: self._navige_et(-1))  # PageUp
            self.bind("<Next>", lambda e: self._navige_et(1))    # PageDown
        ttk.Separator(self, orient="horizontal").pack(side="bottom", fill="x")

        # Üst alan: Başlık + Bilgiler + Toplam (sabit)
        firma_unvan = db.ayar_al("firma_unvan", DEFAULT_AYARLAR["firma_unvan"])
        firma_tel = db.ayar_al("firma_telefon", "")
        firma_adres = db.ayar_al("firma_adres", "")

        ust = ttk.Frame(self, padding=15)
        ust.pack(side="top", fill="x")
        ttk.Label(ust, text=firma_unvan, font=("Arial", 14, "bold"),
                  foreground="#37474F").pack()
        sub = []
        if firma_adres: sub.append(firma_adres)
        if firma_tel: sub.append(f"Tel: {firma_tel}")
        if sub:
            ttk.Label(ust, text=" · ".join(sub), foreground="gray",
                      font=("Arial", 9)).pack()

        baslik = "SATIŞ FORMU" if tip in ("Faturalı", "Faturasız") else "STOK DÜŞME FORMU"
        if durum == "İptal":
            baslik = f"[İPTAL] {baslik}"
        ttk.Label(ust, text=baslik, font=("Arial", 12, "bold"),
                  foreground="red" if durum == "İptal" else "#37474F").pack(pady=(8, 0))

        bilgi = ttk.Frame(self, padding=10)
        bilgi.pack(side="top", fill="x", padx=15)
        sol = ttk.LabelFrame(bilgi, text="Belge Bilgileri", padding=10)
        sol.pack(side="left", fill="both", expand=True, padx=(0, 5))
        try:
            tarih_g = datetime.strptime(tarih, "%Y-%m-%d %H:%M:%S").strftime("%d.%m.%Y %H:%M")
        except Exception:
            tarih_g = tarih
        ttk.Label(sol, text=f"Belge No: {belge}", font=("Arial", 10, "bold")).pack(anchor="w")
        ttk.Label(sol, text=f"Tarih: {tarih_g}").pack(anchor="w")
        ttk.Label(sol, text=f"Tip: {tip}").pack(anchor="w")
        ttk.Label(sol, text=f"Kaynak: {kaynak or 'Manuel'}").pack(anchor="w")
        ttk.Label(sol, text=f"Durum: {durum}",
                  foreground="red" if durum == "İptal" else "green").pack(anchor="w")
        ttk.Label(sol, text=f"Ödeme: {self.odeme_metni}",
                  foreground=UI["success"] if self.kalan_odeme <= 0.01 else UI["warning"]).pack(anchor="w")
        if odeme_tarihi:
            ttk.Label(sol, text=f"Ödeme Tarihi: {odeme_tarihi[:16]}").pack(anchor="w")

        sag = ttk.LabelFrame(bilgi, text="Müşteri", padding=10)
        sag.pack(side="left", fill="both", expand=True, padx=(5, 0))
        ttk.Label(sag, text=unvan or "-", font=("Arial", 10, "bold")).pack(anchor="w")
        if yetkili:
            ttk.Label(sag, text=f"Yetkili: {yetkili}").pack(anchor="w")
        if telefon:
            ttk.Label(sag, text=f"Tel: {telefon}").pack(anchor="w")
        if adres:
            ttk.Label(sag, text=f"Adres: {adres}").pack(anchor="w")
        if eta_kod:
            ttk.Label(sag, text=f"ETA Kod: {eta_kod}", foreground="gray").pack(anchor="w")

        # Toplam paneli (sevkiyat ve cari hareketten önce, üstte)
        tp = ttk.Frame(self, padding=10)
        tp.pack(side="top", fill="x", padx=15)
        sat = []
        sat.append(("Ara Toplam:", f"{fmt(ara or 0)} TL", "black"))
        if (kdv or 0) > 0:
            sat.append(("KDV:", f"{fmt(kdv)} TL", "black"))
        if (tev or 0) > 0:
            sat.append(("Tevkifat:", f"-{fmt(tev)} TL", "red"))
        sat.append(("Genel Toplam:", f"{fmt(genel or 0)} TL", "blue"))
        if (self.tahsilat_toplam or 0) > 0:
            sat.append(("Tahsilat:", f"{fmt(self.tahsilat_toplam)} TL", "darkgreen"))
        if self.kalan_odeme > 0.01:
            sat.append(("Kalan:", f"{fmt(self.kalan_odeme)} TL", "darkorange"))
        sat.append(("ÖDENECEK:", f"{fmt(odenecek or 0)} TL", "darkgreen"))
        for i, (et, val, col) in enumerate(sat):
            font = ("Arial", 12, "bold") if i == len(sat)-1 else ("Arial", 10)
            ttk.Label(tp, text=et, foreground=col, font=font).grid(row=i, column=0, sticky="e", padx=5)
            ttk.Label(tp, text=val, foreground=col, font=font).grid(row=i, column=1, sticky="e", padx=5)

        # Sevkiyat
        sv = db.fetch_one("""SELECT planlanan_tarih, gerceklesen_tarih, durum, notlar
            FROM sevkiyat WHERE satis_id=%s ORDER BY id DESC LIMIT 1""", (satis_id,))
        if sv:
            sf = ttk.LabelFrame(self, text="Sevkiyat", padding=8)
            sf.pack(side="top", fill="x", padx=15, pady=5)
            plan, gercek, sv_durum, sv_not = sv
            ttk.Label(sf, text=f"Planlanan Sevk: {plan or '(belirsiz)'}").pack(side="left", padx=10)
            if gercek:
                ttk.Label(sf, text=f"Gerçekleşen: {gercek}",
                          foreground="green").pack(side="left", padx=10)
            ttk.Label(sf, text=f"Durum: {sv_durum}",
                      foreground="green" if sv_durum == "Tamamlandı" else "orange",
                      font=("Arial", 10, "bold")).pack(side="left", padx=10)
            if sv_not:
                ttk.Label(sf, text=f"Not: {sv_not}", foreground="gray").pack(side="left", padx=10)

        # Cari hareketler
        odeme_rows = db.fetch_all("""SELECT tarih, tip, borc, alacak, aciklama
            FROM cari_hareket WHERE evrak_no=%s ORDER BY tarih""", (belge,))
        if odeme_rows:
            of = ttk.LabelFrame(self, text="İlgili Cari Hareketler", padding=5)
            of.pack(side="top", fill="x", padx=15, pady=5)
            for r in odeme_rows:
                tar, ti, bo, al, ac = r
                metin = f"{tar[:10]} · {ti} · "
                if (bo or 0) > 0:
                    metin += f"Borç: {fmt(bo)} TL"
                if (al or 0) > 0:
                    metin += f"Alacak: {fmt(al)} TL"
                if ac:
                    metin += f" · {ac}"
                ttk.Label(of, text=metin).pack(anchor="w")

        # Ürünler tablosu en altta (kalan alanı doldur)
        urun_frame = ttk.LabelFrame(self, text="Ürünler", padding=5)
        urun_frame.pack(side="top", fill="both", expand=True, padx=15, pady=5)
        cols = ("no", "kod", "ad", "miktar", "birim", "fiyat", "tutar", "sevk")
        tree = ttk.Treeview(urun_frame, columns=cols, show="headings")
        for c, t, w_c, a in [
            ("no", "#", 30, "center"), ("kod", "Kod", 80, "w"),
            ("ad", "Ürün Adı", 280, "w"), ("miktar", "Miktar", 70, "e"),
            ("birim", "Birim", 50, "center"), ("fiyat", "Fiyat", 90, "e"),
            ("tutar", "Tutar", 110, "e"), ("sevk", "Sevk", 110, "center"),
        ]:
            tree.heading(c, text=t)
            tree.column(c, width=w_c, anchor=a)
        tree.pack(side="left", fill="both", expand=True)
        sb_t = ttk.Scrollbar(urun_frame, orient="vertical", command=tree.yview)
        sb_t.pack(side="right", fill="y")
        tree.configure(yscrollcommand=sb_t.set)
        tree.tag_configure("tamam", background="#C8E6C9")
        tree.tag_configure("kismi", background="#FFF9C4")
        tree.tag_configure("bekliyor", background="#FFE0B2")

        kalemler = db.fetch_all("""SELECT st.urun_kodu, st.urun_adi, sk.miktar, sk.birim,
            sk.birim_fiyat, sk.tutar, sk.sevk_durumu, sk.sevk_edilen, sk.kg_miktar,
            sk.adet_miktar
            FROM satis_kalem sk LEFT JOIN stok st ON st.id=sk.urun_id
            WHERE sk.satis_id=%s""", (satis_id,))
        for i, k in enumerate(kalemler, 1):
            kod, ad, miktar, birim, fiyat, tutar, sevk_d, sevk_e, kg_miktar, adet_m = k
            kalan = (miktar or 0) - (sevk_e or 0)
            if kalan <= 0:
                sevk_str = "✓ Tamamlandı"
                tag = "tamam"
            elif (sevk_e or 0) > 0:
                sevk_str = f"Kısmi ({fmt(sevk_e)}/{fmt(miktar)})"
                tag = "kismi"
            else:
                sevk_str = "Bekliyor"
                tag = "bekliyor"
            # Kg bazlı satış (demir/profil): adet_miktar > 0 ise "20 AD / 503,2 KG"
            # Adet bazlı satış (menteşe vb.): sadece miktar+birim
            if (adet_m or 0) > 0 and (kg_miktar or 0) > 0:
                miktar_text = f"{fmt(adet_m, 0)} AD / {fmt(kg_miktar)} KG"
                birim_text = ""
            else:
                miktar_text = fmt(miktar)
                birim_text = birim or "AD"
            tree.insert("", "end", values=(
                i, kod or "-", ad or "-", miktar_text,
                birim_text, fmt(fiyat or 0), fmt(tutar or 0), sevk_str
            ), tags=(tag,))

    def _odeme_tamamla(self):
        if self.kalan_odeme <= 0.01:
            messagebox.showinfo("Bilgi", "Bu satış için ödeme tamamlanmış görünüyor.", parent=self)
            return

        sonuc = OdemeTamamlaDialog(self, self.kalan_odeme).goster()
        if not sonuc:
            return

        tarih_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        odeme_sekli = sonuc["odeme_sekli"]
        aciklama = f"Satış ödemesi - {odeme_sekli}"
        if sonuc.get("not"):
            aciklama += f" - {sonuc['not']}"

        try:
            with self.db.transaction():
                self.db.execute("""INSERT INTO cari_hareket
                    (tarih, musteri_id, evrak_no, aciklama, borc, alacak, tip)
                    VALUES (%s,%s,%s,%s,%s,%s,%s)""",
                    (tarih_str, self.musteri_id, self.belge_no, aciklama,
                     0, sonuc["tutar"], "Tahsilat"))

                tahsilat = satis_tahsilat_toplami(self.db, self.belge_no)
                yeni_durum = "Tamamlandı" if tahsilat >= (self.odenecek or 0) - 0.01 else "Kısmi"
                self.db.execute("""UPDATE satis
                    SET odeme_durumu=%s, odeme_sekli=%s, odeme_tarihi=%s
                    WHERE id=%s""", (yeni_durum, odeme_sekli, tarih_str, self.satis_id))
        except Exception as ex:
            messagebox.showerror("Hata", f"Ödeme kaydedilemedi:\n{ex}", parent=self)
            return

        if self.app:
            try:
                self.app.refresh_all()
            except Exception:
                pass

        messagebox.showinfo("Başarılı", "Ödeme kaydedildi.", parent=self)
        parent = self.master
        # Navigasyon bilgisini ve pencere durumunu koru
        kardes = self._kardes_idler
        idx = self._mevcut_idx
        durum = self._pencere_durumu_yakala()
        self.destroy()
        SatisDetayWindow(parent, self.db, self.satis_id, self.app,
                         kardes_idler=kardes, mevcut_idx=idx,
                         _pencere_durumu=durum)

    def _pencere_durumu_yakala(self):
        """Mevcut pencerenin geometry'sini ve zoomed durumunu sözlük olarak döner.
        Navigasyonda yeni pencereye aktarılır."""
        durum = {"geometry": None, "zoomed": False}
        try:
            # Önce state'i al; zoomed ise geometry zaten ekran boyutu olur
            try:
                wm_state = self.state()
            except Exception:
                wm_state = "normal"
            if wm_state == "zoomed":
                durum["zoomed"] = True
            # Linux için alternatif kontrol
            try:
                if self.attributes("-zoomed"):
                    durum["zoomed"] = True
            except Exception:
                pass
            # Geometry'yi her durumda al (zoomed olmazsa baz boyut)
            durum["geometry"] = self.geometry()
        except Exception:
            pass
        return durum

    def _navige_et(self, yon):
        """Aynı listede önceki (yon=-1) veya sonraki (yon=+1) satışa geç.
        Bu pencereyi kapatıp aynı parent üzerinden yeni pencere açar.
        Pencere boyutu ve zoomed durumu yeni pencereye aktarılır.
        Sınır kontrolü yapılır; aşılırsa hiçbir şey yapmaz."""
        if self._kardes_idler is None or self._mevcut_idx is None:
            return
        yeni_idx = self._mevcut_idx + yon
        if yeni_idx < 0 or yeni_idx >= len(self._kardes_idler):
            return
        yeni_id = self._kardes_idler[yeni_idx]
        parent = self._parent
        kardes = self._kardes_idler
        durum = self._pencere_durumu_yakala()
        self.destroy()
        SatisDetayWindow(parent, self.db, yeni_id, self.app,
                         kardes_idler=kardes, mevcut_idx=yeni_idx,
                         _pencere_durumu=durum)

    def _pdf_fatura(self):
        if self.app and hasattr(self.app, "satis_frame"):
            self.app.satis_frame._pdf_olustur(self.satis_id, "fatura")
        else:
            messagebox.showerror("Hata", "PDF üretici erişilemiyor.")

    def _pdf_sevk(self):
        if self.app and hasattr(self.app, "satis_frame"):
            self.app.satis_frame._pdf_olustur(self.satis_id, "sevk")
        else:
            messagebox.showerror("Hata", "PDF üretici erişilemiyor.")

    def _sevk_yazdir(self):
        if self.app and hasattr(self.app, "satis_frame"):
            self.app.satis_frame.sevk_kagidi_yazdir_satis(self.satis_id, parent=self)
        else:
            messagebox.showerror("Hata", "Yazdırma modülü erişilemiyor.", parent=self)

    def _iade_ac(self):
        """Kısmi iade diyaloğunu aç."""
        IadeDialog(self, self.db, self.satis_id, app=self.app,
                   on_done=lambda: (self.destroy() if self.winfo_exists() else None))


# =====================================================
# GÜNLÜK TAKİP
# =====================================================
class GunlukTakipFrame(ttk.Frame):
    def __init__(self, parent, db, app):
        super().__init__(parent)
        self.db = db
        self.app = app
        self.acik_satislar = set()
        self.create_widgets()
        self.refresh()

    def create_widgets(self):
        ust = tk.Frame(self, bg=UI["primary_dark"], padx=18, pady=14)
        ust.pack(fill="x", padx=10, pady=(10, 6))

        baslik = tk.Frame(ust, bg=UI["primary_dark"])
        baslik.pack(side="left", fill="x", expand=True)
        tk.Label(baslik, text="Günlük Operasyon Paneli", bg=UI["primary_dark"],
                 fg="#FFFFFF", font=("Segoe UI Semibold", 17)).pack(anchor="w")
        tk.Label(baslik, text="Satış, tahsilat, ödeme ve sevkiyat akışını tek ekrandan izle",
                 bg=UI["primary_dark"], fg="#CFE3E7", font=("Segoe UI", 9)).pack(anchor="w", pady=(2, 0))

        kontrol = tk.Frame(ust, bg=UI["primary_dark"])
        kontrol.pack(side="right")
        tk.Label(kontrol, text="Tarih", bg=UI["primary_dark"], fg="#CFE3E7",
                 font=("Segoe UI", 9)).pack(side="left", padx=(0, 5))
        self.e_tarih = ttk.Entry(kontrol, width=14)
        self.e_tarih.pack(side="left", padx=3)
        self.e_tarih.insert(0, date.today().isoformat())
        self.e_tarih.bind("<Return>", lambda e: self.refresh())
        ttk.Button(kontrol, text="Bugün", command=self.bugun, style="Accent.TButton").pack(side="left", padx=3)
        ttk.Button(kontrol, text="Yenile", command=self.refresh).pack(side="left", padx=3)
        ttk.Button(kontrol, text="◀ Önceki Gün",
                   command=lambda: self.gun_kaydir(-1)).pack(side="left", padx=3)
        ttk.Button(kontrol, text="Sonraki Gün ▶",
                   command=lambda: self.gun_kaydir(+1)).pack(side="left", padx=3)

        # Ana sekme bölücü: Faturalı vs Faturasız (her biri kendi özet + tablosuna sahip)
        ana_nb = ttk.Notebook(self)
        ana_nb.pack(fill="both", expand=True, padx=10, pady=5)
        self.tab_ana_faturali = ttk.Frame(ana_nb)
        self.tab_ana_faturasiz = ttk.Frame(ana_nb)
        ana_nb.add(self.tab_ana_faturali, text="📄  FATURALI GÜNLÜK")
        ana_nb.add(self.tab_ana_faturasiz, text="📝  FATURASIZ GÜNLÜK")

        # === FATURALI ALT SAYFASI ===
        # Üst özet kutuları
        ozet_f = ttk.Frame(self.tab_ana_faturali, style="Panel.TFrame", padding=8)
        ozet_f.pack(fill="x", padx=5, pady=(8, 4))
        for i in range(4):
            ozet_f.columnconfigure(i, weight=1)
        self.lbl_f_satis_adet = self.ozet_kutusu(ozet_f, "Satış Adedi", "Faturalı belge", 0, 0, UI["primary"])
        self.lbl_f_satis_toplam = self.ozet_kutusu(ozet_f, "Satış Toplamı", "Ödenecek toplam", 0, 1, UI["accent"])
        self.lbl_f_kdv = self.ozet_kutusu(ozet_f, "KDV", "Hesaplanan KDV", 0, 2, UI["info"])
        self.lbl_f_kalem_say = self.ozet_kutusu(ozet_f, "Kalem Adedi", "Satılan ürün satırı", 0, 3, UI["purple"])
        self.lbl_f_tahsilat = self.ozet_kutusu(ozet_f, "Tahsilat", "Faturalı belgelerden", 1, 0, UI["success"])
        self.lbl_f_odeme = self.ozet_kutusu(ozet_f, "Tevkifat Toplamı", "Hesaplanan", 1, 1, UI["warning"])
        self.lbl_f_net_nakit = self.ozet_kutusu(ozet_f, "Ortalama Tutar", "Belge başına", 1, 2, UI["success"])
        self.lbl_f_cari_etki = self.ozet_kutusu(ozet_f, "Cari Etki", "Bakiyeye etki", 1, 3, UI["danger"])

        # Faturalı alt: satışlar + ilgili tahsilat/ödemeler
        sub_nb_f = ttk.Notebook(self.tab_ana_faturali)
        sub_nb_f.pack(fill="both", expand=True, padx=5, pady=5)
        self.tab_faturali = ttk.Frame(sub_nb_f)
        self.tab_faturali_odeme = ttk.Frame(sub_nb_f)
        sub_nb_f.add(self.tab_faturali, text="Satışlar")
        sub_nb_f.add(self.tab_faturali_odeme, text="💵 Tahsilat / Ödemeler")
        self.tree_faturali = self._satis_tree_olustur(self.tab_faturali)
        self.tree_odeme_f = self._odeme_tree_olustur(self.tab_faturali_odeme)

        # === FATURASIZ ALT SAYFASI ===
        ozet_fz = ttk.Frame(self.tab_ana_faturasiz, style="Panel.TFrame", padding=8)
        ozet_fz.pack(fill="x", padx=5, pady=(8, 4))
        for i in range(4):
            ozet_fz.columnconfigure(i, weight=1)
        self.lbl_fz_satis_adet = self.ozet_kutusu(ozet_fz, "Satış Adedi", "Faturasız belge", 0, 0, UI["primary"])
        self.lbl_fz_satis_toplam = self.ozet_kutusu(ozet_fz, "Satış Toplamı", "Ödenecek toplam", 0, 1, UI["accent"])
        self.lbl_fz_tahsilat = self.ozet_kutusu(ozet_fz, "Tahsilat", "Gün içi giriş", 0, 2, UI["success"])
        self.lbl_fz_kalem_say = self.ozet_kutusu(ozet_fz, "Kalem Adedi", "Satılan ürün satırı", 0, 3, UI["purple"])
        self.lbl_fz_odeme = self.ozet_kutusu(ozet_fz, "Ödeme", "Gün içi çıkış", 1, 0, UI["warning"])
        self.lbl_fz_net_nakit = self.ozet_kutusu(ozet_fz, "Net Nakit", "Tahsilat - ödeme", 1, 1, UI["success"])
        self.lbl_fz_cari_etki = self.ozet_kutusu(ozet_fz, "Cari Etki", "Borç/alacak neti", 1, 2, UI["danger"])
        self.lbl_fz_ort = self.ozet_kutusu(ozet_fz, "Ortalama Tutar", "Belge başına", 1, 3, UI["info"])

        # Faturasız alt: satışlar + ilgili tahsilat/ödemeler
        sub_nb_fz = ttk.Notebook(self.tab_ana_faturasiz)
        sub_nb_fz.pack(fill="both", expand=True, padx=5, pady=5)
        self.tab_faturasiz = ttk.Frame(sub_nb_fz)
        self.tab_faturasiz_odeme = ttk.Frame(sub_nb_fz)
        sub_nb_fz.add(self.tab_faturasiz, text="Satışlar")
        sub_nb_fz.add(self.tab_faturasiz_odeme, text="💵 Tahsilat / Ödemeler")
        self.tree_faturasiz = self._satis_tree_olustur(self.tab_faturasiz)
        self.tree_odeme_fz = self._odeme_tree_olustur(self.tab_faturasiz_odeme)

    def _odeme_tree_olustur(self, parent):
        """Tahsilat/Ödeme tablosu oluşturucu (her sekme için ayrı kullanılır)."""
        cols_o = ("tarih", "musteri", "tip", "tutar", "evrak", "aciklama")
        tree = ttk.Treeview(parent, columns=cols_o, show="headings", height=14)
        for c, t, w, a in [
            ("tarih", "Tarih", 135, "w"), ("musteri", "Müşteri", 260, "w"),
            ("tip", "İşlem", 110, "w"), ("tutar", "Tutar", 120, "e"),
            ("evrak", "Evrak No", 180, "w"), ("aciklama", "Açıklama", 360, "w"),
        ]:
            tree.heading(c, text=t)
            tree.column(c, width=w, anchor=a)
        tree.pack(fill="both", expand=True, side="left")
        sb = ttk.Scrollbar(parent, orient="vertical", command=tree.yview)
        sb.pack(side="right", fill="y")
        tree.configure(yscrollcommand=sb.set)
        tree.tag_configure("tahsilat", background="#DCFCE7", foreground="#14532D")
        tree.tag_configure("odeme", background="#FEF3C7", foreground="#78350F")
        return tree

    def _satis_tree_olustur(self, parent):
        """Genişletilebilir satış treeview'ı oluşturur (kaynak filtresiz)."""
        info_lbl = ttk.Label(parent,
            text="ℹ Soldaki ▶ oka tıklayarak satışı açıp ürünleri ve ödemeleri görebilirsiniz · Çift tık → detay penceresi",
            foreground="darkblue", font=("Arial", 9))
        info_lbl.pack(fill="x", padx=8, pady=(5, 0))

        cont = ttk.Frame(parent)
        cont.pack(fill="both", expand=True, padx=5, pady=5)

        cols = ("tarih", "musteri", "tip", "ara", "odenecek", "sevk", "nakit", "kart")
        tree = ttk.Treeview(cont, columns=cols, show="tree headings", height=14)
        tree.heading("#0", text="")
        tree.column("#0", width=40, stretch=False, anchor="center")
        for c, t, w, a in [
            ("tarih", "Tarih", 130, "w"),
            ("musteri", "Müşteri", 300, "w"), ("tip", "Tip", 100, "w"),
            ("ara", "Ara Toplam", 105, "e"),
            ("odenecek", "Ödenecek", 105, "e"),
            ("sevk", "Sevk", 100, "center"),
            ("nakit", "Nakit", 110, "e"),
            ("kart", "Kredi Kartı", 120, "e"),
        ]:
            tree.heading(c, text=t)
            tree.column(c, width=w, anchor=a)
        tree.pack(fill="both", expand=True, side="left")
        sb = ttk.Scrollbar(cont, orient="vertical", command=tree.yview)
        sb.pack(side="right", fill="y")
        tree.configure(yscrollcommand=sb.set)

        tree.tag_configure("eta", background="#DBEAFE", foreground="#1E3A8A")
        tree.tag_configure("urun", background="#F8FAFC", foreground=UI["text"])
        tree.tag_configure("odeme", background="#DCFCE7", foreground="#14532D")
        tree.tag_configure("tahsilatli_satis", background="#F0FDF4", foreground="#14532D")
        tree.tag_configure("sevk_info", background="#FEF3C7", foreground="#78350F")
        tree.tag_configure("alt_baslik", background="#E9EFF5",
                           foreground=UI["primary_dark"], font=("Segoe UI Semibold", 9))
        tree.tag_configure("dummy", foreground="#94A3B8")

        tree.bind("<Double-1>", lambda e, t=tree: self.satis_detay_ac(t))
        tree.bind("<<TreeviewOpen>>", lambda e, t=tree: self._satis_acildi(t))
        tree.bind("<<TreeviewClose>>", lambda e, t=tree: self._satis_kapandi(t))
        return tree

    def ozet_kutusu(self, parent, baslik, alt_metin, row, col, renk):
        box = tk.Frame(parent, bg=UI["surface"], highlightbackground=UI["line"],
                       highlightthickness=1, padx=0, pady=0)
        box.grid(row=row, column=col, sticky="we", padx=5, pady=5)
        tk.Frame(box, bg=renk, width=4).pack(side="left", fill="y")
        icerik = tk.Frame(box, bg=UI["surface"], padx=11, pady=9)
        icerik.pack(side="left", fill="both", expand=True)
        tk.Label(icerik, text=baslik, bg=UI["surface"], fg=UI["muted"],
                 font=("Segoe UI", 9)).pack(anchor="w")
        lbl = tk.Label(icerik, text="-", bg=UI["surface"], fg=renk,
                       font=("Segoe UI Semibold", 15))
        lbl.pack(anchor="w", pady=(2, 0))
        tk.Label(icerik, text=alt_metin, bg=UI["surface"], fg="#94A3B8",
                 font=("Segoe UI", 8)).pack(anchor="w", pady=(2, 0))
        return lbl

    def bugun(self):
        self.e_tarih.delete(0, tk.END)
        self.e_tarih.insert(0, date.today().isoformat())
        self.refresh()

    def gun_kaydir(self, gun):
        try:
            t = self.e_tarih.get().strip() or date.today().isoformat()
            d = datetime.strptime(t, "%Y-%m-%d").date()
            from datetime import timedelta
            yeni = d + timedelta(days=gun)
            self.e_tarih.delete(0, tk.END)
            self.e_tarih.insert(0, yeni.isoformat())
            self.refresh()
        except Exception:
            pass

    def refresh(self):
        tarih = self.e_tarih.get().strip() or date.today().isoformat()
        self.e_tarih.delete(0, tk.END)
        self.e_tarih.insert(0, tarih)

        # FATURALI satışlar
        f = self.db.fetch_one("""SELECT COUNT(*), COALESCE(SUM(ara_toplam),0),
            COALESCE(SUM(kdv_tutari),0), COALESCE(SUM(tevkifat_tutari),0),
            COALESCE(SUM(odenecek),0)
            FROM satis
            WHERE substr(tarih,1,10)=%s AND durum='Aktif'
              AND satis_tipi='Faturalı'""", (tarih,))
        f_adet, f_ara, f_kdv, f_tev, f_oden = f or (0, 0, 0, 0, 0)

        f_kalem = self.db.fetch_one("""SELECT COUNT(*) FROM satis_kalem sk
            JOIN satis s ON s.id=sk.satis_id
            WHERE substr(s.tarih,1,10)=%s AND s.durum='Aktif'
              AND s.satis_tipi='Faturalı'""", (tarih,))
        f_kalem_n = f_kalem[0] if f_kalem else 0

        # Faturalı belgelere yapılan tahsilat (evrak numarası eşleşmesi)
        f_tahsilat = self.db.fetch_one("""SELECT COUNT(*), COALESCE(SUM(ch.alacak),0)
            FROM cari_hareket ch
            JOIN satis s ON s.belge_no = ch.evrak_no
            WHERE substr(ch.tarih,1,10)=%s AND ch.tip='Tahsilat'
              AND s.satis_tipi='Faturalı'""", (tarih,))
        f_tah_adet, f_tah_top = f_tahsilat or (0, 0)

        f_ort = (f_oden / f_adet) if f_adet else 0
        f_cari = (f_oden or 0) - (f_tah_top or 0)

        self.lbl_f_satis_adet.config(text=str(f_adet or 0))
        self.lbl_f_satis_toplam.config(text=f"{fmt(f_oden or 0)} TL")
        self.lbl_f_kdv.config(text=f"{fmt(f_kdv or 0)} TL")
        self.lbl_f_kalem_say.config(text=str(f_kalem_n))
        self.lbl_f_tahsilat.config(text=f"{fmt(f_tah_top)} TL ({f_tah_adet})")
        self.lbl_f_odeme.config(text=f"{fmt(f_tev or 0)} TL")  # Tevkifat
        self.lbl_f_net_nakit.config(text=f"{fmt(f_ort)} TL")  # Ortalama
        self.lbl_f_cari_etki.config(
            text=f"{fmt(f_cari)} TL",
            foreground=UI["danger"] if f_cari > 0 else UI["success"])

        # FATURASIZ satışlar
        fz = self.db.fetch_one("""SELECT COUNT(*), COALESCE(SUM(ara_toplam),0),
            COALESCE(SUM(odenecek),0)
            FROM satis
            WHERE substr(tarih,1,10)=%s AND durum='Aktif'
              AND satis_tipi='Faturasız'""", (tarih,))
        fz_adet, fz_ara, fz_oden = fz or (0, 0, 0)

        fz_kalem = self.db.fetch_one("""SELECT COUNT(*) FROM satis_kalem sk
            JOIN satis s ON s.id=sk.satis_id
            WHERE substr(s.tarih,1,10)=%s AND s.durum='Aktif'
              AND s.satis_tipi='Faturasız'""", (tarih,))
        fz_kalem_n = fz_kalem[0] if fz_kalem else 0

        # Faturasız belgelere yapılan tahsilat
        fz_tahsilat = self.db.fetch_one("""SELECT COUNT(*), COALESCE(SUM(ch.alacak),0)
            FROM cari_hareket ch
            JOIN satis s ON s.belge_no = ch.evrak_no
            WHERE substr(ch.tarih,1,10)=%s AND ch.tip='Tahsilat'
              AND s.satis_tipi='Faturasız'""", (tarih,))
        fz_tah_adet, fz_tah_top = fz_tahsilat or (0, 0)

        # Genel ödemeler (faturasız işlemlerde genelde kasadan çıkış)
        odeme = self.db.fetch_one("""SELECT COUNT(*), COALESCE(SUM(borc),0)
            FROM cari_hareket WHERE substr(tarih,1,10)=%s AND tip='Ödeme'""", (tarih,))
        ode_adet, ode_top = odeme or (0, 0)

        fz_net = (fz_tah_top or 0) - (ode_top or 0)
        fz_cari = (fz_oden or 0) - (fz_tah_top or 0)
        fz_ort = (fz_oden / fz_adet) if fz_adet else 0

        self.lbl_fz_satis_adet.config(text=str(fz_adet or 0))
        self.lbl_fz_satis_toplam.config(text=f"{fmt(fz_oden or 0)} TL")
        self.lbl_fz_tahsilat.config(text=f"{fmt(fz_tah_top)} TL ({fz_tah_adet})")
        self.lbl_fz_kalem_say.config(text=str(fz_kalem_n))
        self.lbl_fz_odeme.config(text=f"{fmt(ode_top)} TL ({ode_adet})")
        self.lbl_fz_net_nakit.config(
            text=f"{fmt(fz_net)} TL",
            foreground=UI["success"] if fz_net >= 0 else UI["danger"])
        self.lbl_fz_cari_etki.config(
            text=f"{fmt(fz_cari)} TL",
            foreground=UI["danger"] if fz_cari > 0 else UI["success"])
        self.lbl_fz_ort.config(text=f"{fmt(fz_ort)} TL")

        self._satislari_yukle(tarih, "Faturalı", self.tree_faturali)
        self._satislari_yukle(tarih, "Faturasız", self.tree_faturasiz)
        self._odemeleri_yukle_filtre(tarih, "Faturalı", self.tree_odeme_f)
        self._odemeleri_yukle_filtre(tarih, "Faturasız", self.tree_odeme_fz)

    def _satislari_yukle(self, tarih, satis_tipi, tree):
        for r in tree.get_children():
            tree.delete(r)

        rows = self.db.fetch_all("""SELECT s.id, s.tarih, s.belge_no, m.unvan, s.satis_tipi,
                s.ara_toplam, s.odenecek, s.kaynak,
                s.odeme_durumu, s.odeme_sekli,
                COALESCE((SELECT SUM(ch.alacak) FROM cari_hareket ch
                    WHERE ch.evrak_no=s.belge_no AND ch.tip='Tahsilat'),0) AS tahsilat_toplam,
                COALESCE((SELECT SUM(ch.alacak) FROM cari_hareket ch
                    WHERE ch.evrak_no=s.belge_no AND ch.tip='Tahsilat'
                      AND ch.aciklama LIKE '%%Nakit%%'),0) AS nakit_toplam,
                COALESCE((SELECT SUM(ch.alacak) FROM cari_hareket ch
                    WHERE ch.evrak_no=s.belge_no AND ch.tip='Tahsilat'
                      AND (ch.aciklama LIKE '%%Kredi Kart%%' OR ch.aciklama LIKE '%%Kart%%')),0) AS kart_toplam
            FROM satis s LEFT JOIN musteri m ON m.id=s.musteri_id
            WHERE substr(s.tarih,1,10)=%s AND s.durum='Aktif'
              AND s.satis_tipi=%s
            ORDER BY s.tarih DESC, s.id DESC""", (tarih, satis_tipi))

        for r in rows:
            satis_id, tarih_v, belge, musteri, tip, ara, odenecek, kaynak, \
                odeme_durumu, odeme_sekli, tahsilat_toplam, nakit_toplam, kart_toplam = r

            sevk_info = self.db.fetch_one("""SELECT planlanan_tarih, gerceklesen_tarih, durum
                FROM sevkiyat WHERE satis_id=%s ORDER BY id DESC LIMIT 1""", (satis_id,))
            if sevk_info:
                plan, gercek, sv_durum = sevk_info
                if sv_durum == "Tamamlandı":
                    sevk_str = f"✓ {gercek or 'Bugün'}"
                elif sv_durum == "Beklemede":
                    sevk_str = f"📅 {plan or 'Belirsiz'}"
                elif sv_durum == "İptal":
                    sevk_str = "✗ İptal"
                else:
                    sevk_str = sv_durum or "-"
            else:
                sevk_str = "-"

            bilinmeyen_tahsilat = (tahsilat_toplam or 0) - (nakit_toplam or 0) - (kart_toplam or 0)
            if bilinmeyen_tahsilat > 0.01:
                if odeme_sekli == "Nakit":
                    nakit_toplam = (nakit_toplam or 0) + bilinmeyen_tahsilat
                elif odeme_sekli == "Kredi Kartı":
                    kart_toplam = (kart_toplam or 0) + bilinmeyen_tahsilat

            tag = "tahsilatli_satis" if (tahsilat_toplam or 0) > 0 else ("eta" if kaynak == "ETA" else "")

            parent_id = f"satis_{satis_id}"
            tree.insert("", "end", iid=parent_id, text="▶", values=(
                tarih_v[:16] if tarih_v else "",
                musteri or "(silinmiş)",
                tip or "", fmt(ara or 0),
                fmt(odenecek or 0), sevk_str,
                fmt(nakit_toplam) if (nakit_toplam or 0) > 0 else "",
                fmt(kart_toplam) if (kart_toplam or 0) > 0 else ""
            ), tags=(tag,))

            # ÖNEMLİ: TreeviewOpen event'inin çalışması için her parent'a
            # en az 1 dummy child gerekir. Açılınca dummy silinip gerçek içerik gelir.
            tree.insert(parent_id, "end", iid=f"dummy_{satis_id}",
                        text="", values=("yükleniyor...", "", "", "", "", "", "", ""),
                        tags=("dummy",))

            # Açıkça hatırlanan satışları yükle ve open=True yap
            if parent_id in self.acik_satislar:
                self._cocuklari_yukle(tree, satis_id, parent_id)
                tree.item(parent_id, open=True, text="▼")

    def _cocuklari_yukle(self, tree, satis_id, parent_id):
        """Bir satış için ürünleri, ödemeleri, sevk bilgisini parent altına ekler."""
        # Önce mevcut çocukları (dummy dahil) sil
        for c in tree.get_children(parent_id):
            tree.delete(c)

        # ÜRÜNLER
        kalemler = self.db.fetch_all("""SELECT st.urun_kodu, st.urun_adi, sk.miktar, sk.birim,
            sk.birim_fiyat, sk.tutar, sk.sevk_durumu, sk.sevk_edilen, sk.kg_miktar,
            sk.adet_miktar
            FROM satis_kalem sk LEFT JOIN stok st ON st.id=sk.urun_id
            WHERE sk.satis_id=%s""", (satis_id,))
        if kalemler:
            tree.insert(parent_id, "end", text="",
                        values=("📦 ÜRÜNLER", "", "", "", "", "", "", ""),
                        tags=("alt_baslik",))
            for k in kalemler:
                kod, ad, miktar, birim, fiyat, tutar, sevk_d, sevk_e, kg, adet_m = k
                kalan = (miktar or 0) - (sevk_e or 0)
                if kalan <= 0:
                    sevk_str = "✓"
                elif (sevk_e or 0) > 0:
                    sevk_str = f"Kısmi {fmt(sevk_e)}/{fmt(miktar)}"
                else:
                    sevk_str = "Bekliyor"
                # Kg bazlı satış (demir/profil): adet_miktar > 0 ise "20 AD / 503,2 KG"
                # Adet bazlı satış (menteşe vb.): sadece miktar+birim göster
                if (adet_m or 0) > 0 and (kg or 0) > 0:
                    miktar_str = f"{fmt(adet_m, 0)} AD / {fmt(kg)} KG"
                    fiyat_str = f"{fmt(fiyat or 0)} TL/kg"
                else:
                    miktar_str = f"{fmt(miktar)} {birim or 'AD'}"
                    fiyat_str = fmt(fiyat or 0)
                tree.insert(parent_id, "end", text="  ",
                            values=("", f"{kod or '-'}  {ad or '-'}",
                                    miktar_str,
                                    fiyat_str,
                                    fmt(tutar or 0), sevk_str, "", ""),
                            tags=("urun",))

        # SEVKİYAT
        sevk = self.db.fetch_one("""SELECT planlanan_tarih, gerceklesen_tarih, durum, notlar
            FROM sevkiyat WHERE satis_id=%s ORDER BY id DESC LIMIT 1""", (satis_id,))
        if sevk:
            plan, gercek, sv_durum, sv_not = sevk
            metin = f"🚚 Sevkiyat: {sv_durum}"
            if plan and plan != gercek:
                metin += f"  ·  Planlanan: {plan}"
            if gercek:
                metin += f"  ·  Gerçekleşen: {gercek}"
            if sv_not:
                metin += f"  ·  Not: {sv_not}"
            tree.insert(parent_id, "end", text="",
                        values=(metin, "", "", "", "", "", "", ""),
                        tags=("sevk_info",))

        # ÖDEMELER
        belge = self.db.fetch_one("SELECT belge_no FROM satis WHERE id=%s", (satis_id,))
        if belge:
            odemeler = self.db.fetch_all("""SELECT tarih, tip, borc, alacak, aciklama
                FROM cari_hareket WHERE evrak_no=%s ORDER BY tarih""", (belge[0],))
            odemeler_filt = [o for o in odemeler if o[1] in ("Tahsilat", "Ödeme")]
            if odemeler_filt:
                tree.insert(parent_id, "end", text="",
                            values=("💵 ÖDEMELER", "", "", "", "", "", "", ""),
                            tags=("alt_baslik",))
                for o in odemeler_filt:
                    o_tar, o_tip, o_bo, o_al, o_ac = o
                    tutar_str = fmt(o_al if o_tip == "Tahsilat" else o_bo)
                    tree.insert(parent_id, "end", text="  ",
                                values=(o_tar[:10] if o_tar else "", "",
                                        f"{o_tip}: {tutar_str} TL",
                                        o_ac or "", "", "", "", ""),
                                tags=("odeme",))

    def _satis_acildi(self, tree):
        sel = tree.focus()
        if not sel or not sel.startswith("satis_"):
            return
        try:
            satis_id = int(sel.replace("satis_", ""))
        except Exception:
            return
        self.acik_satislar.add(sel)
        # Dummy varsa sil ve gerçek içeriği yükle
        self._cocuklari_yukle(tree, satis_id, sel)
        tree.item(sel, text="▼")

    def _satis_kapandi(self, tree):
        sel = tree.focus()
        if not sel or not sel.startswith("satis_"):
            return
        self.acik_satislar.discard(sel)
        # Çocukları sil ve dummy ekle (yeniden açılırsa tetiklenebilsin)
        for c in tree.get_children(sel):
            tree.delete(c)
        try:
            satis_id = int(sel.replace("satis_", ""))
            tree.insert(sel, "end", iid=f"dummy_{satis_id}",
                        text="", values=("yükleniyor...", "", "", "", "", "", "", ""),
                        tags=("dummy",))
        except Exception:
            pass
        tree.item(sel, text="▶")

    def satis_detay_ac(self, tree=None):
        if tree is None:
            return
        sel = tree.selection()
        if not sel:
            return
        item = sel[0]
        if not item.startswith("satis_"):
            par = tree.parent(item)
            if par.startswith("satis_"):
                item = par
            else:
                return
        try:
            satis_id = int(item.replace("satis_", ""))
        except Exception:
            return
        # Aynı tree'deki görünür satışların sıralı ID listesini çıkar
        # (alt seviye dummy/kalem satırları hariç, sadece üst seviye satis_*)
        kardes_idler = []
        for iid in tree.get_children(""):
            if iid.startswith("satis_"):
                try:
                    kardes_idler.append(int(iid.replace("satis_", "")))
                except ValueError:
                    continue
        try:
            mevcut_idx = kardes_idler.index(satis_id)
        except ValueError:
            kardes_idler = None
            mevcut_idx = None
        SatisDetayWindow(self, self.db, satis_id, self.app,
                         kardes_idler=kardes_idler, mevcut_idx=mevcut_idx)

    # Geri uyumluluk
    def satislari_yukle(self, tarih):
        pass

    def _odemeleri_yukle_filtre(self, tarih, satis_tipi, tree):
        """Belirli bir satış tipine (Faturalı/Faturasız) ait belgelere yapılan
        tahsilatları + tüm ödemeleri o güne göre listeler."""
        for r in tree.get_children():
            tree.delete(r)

        # Tahsilatlar: satışa bağlı (belge_no eşleşmesi) + satış tipi filtresi
        tahsilat_rows = self.db.fetch_all("""
            SELECT ch.tarih, m.unvan, ch.tip,
                   ch.alacak AS tutar, ch.evrak_no, ch.aciklama
            FROM cari_hareket ch
            LEFT JOIN musteri m ON m.id=ch.musteri_id
            JOIN satis s ON s.belge_no = ch.evrak_no
            WHERE substr(ch.tarih,1,10)=%s AND ch.tip='Tahsilat'
              AND s.satis_tipi=%s
            ORDER BY ch.tarih DESC, ch.id DESC""", (tarih, satis_tipi))

        for r in tahsilat_rows:
            tree.insert("", "end", values=(
                r[0], r[1] or "(silinmiş)", r[2] or "",
                fmt(r[3] or 0), r[4] or "", r[5] or ""
            ), tags=("tahsilat",))

        # Ödemeler: sadece Faturasız sekmesinde göster (genel kasa çıkışları)
        if satis_tipi == "Faturasız":
            odeme_rows = self.db.fetch_all("""
                SELECT ch.tarih, m.unvan, ch.tip,
                       ch.borc AS tutar, ch.evrak_no, ch.aciklama
                FROM cari_hareket ch
                LEFT JOIN musteri m ON m.id=ch.musteri_id
                WHERE substr(ch.tarih,1,10)=%s AND ch.tip='Ödeme'
                ORDER BY ch.tarih DESC, ch.id DESC""", (tarih,))
            for r in odeme_rows:
                tree.insert("", "end", values=(
                    r[0], r[1] or "(silinmiş)", r[2] or "",
                    fmt(r[3] or 0), r[4] or "", r[5] or ""
                ), tags=("odeme",))

    def odemeleri_yukle(self, tarih):
        # Eski tek-tablo metodu yerine yeni iki filtreli tabloyu çağır
        self._odemeleri_yukle_filtre(tarih, "Faturalı", self.tree_odeme_f)
        self._odemeleri_yukle_filtre(tarih, "Faturasız", self.tree_odeme_fz)


# =====================================================
# TEKLİFLER MODÜLÜ
# =====================================================
class TeklifFrame(ttk.Frame):
    """Müşteri tekliflerini yönetir. Stok rezerv etmez, cari hareket yazmaz.
    Onaylanırsa satışa dönüştürülebilir (tam veya kısmi)."""

    def __init__(self, parent, db, app):
        super().__init__(parent)
        self.db = db
        self.app = app
        self.kalemler = []
        self.editing_row = None
        self.duzenlenen_teklif_id = None
        self.create_widgets()
        self.refresh_combos()

    def _teklif_sevk_ciktisi_izinli_mi(self, teklif_id=None, parent=None):
        if kullanici_admin_yonetici_mi(self.app):
            return True

        mesaj = (
            "Teklif ekranından sevk emri veya sevk kağıdı oluşturma yetkisi "
            "yalnızca yönetici/admin kullanıcıdadır.\n\n"
            "Normal akış: Teklifi satışa dönüştürün, sevk kağıdını Satışlar "
            "ekranındaki satış kaydından yazdırın."
        )
        if teklif_id:
            try:
                row = self.db.fetch_one("""SELECT durum,
                    (SELECT COUNT(*) FROM teklif_kalem
                     WHERE teklif_id=teklif.id AND donusturuldu=1) AS donusen
                    FROM teklif WHERE id=%s""", (teklif_id,))
                if row and (row[0] in ("Onaylandı", "Kısmi Onay") or (row[1] or 0) > 0):
                    mesaj = (
                        "Bu teklif satışa dönüşmüş görünüyor; normal kullanıcılar "
                        "sevk çıktısını tekliften değil, oluşan satış kaydından almalıdır.\n\n"
                        "Satışlar ekranında ilgili satışı açıp Sevk Kağıdı Yazdır "
                        "butonunu kullanın."
                    )
            except Exception:
                pass

        messagebox.showwarning("Sevk Emri", mesaj, parent=parent or self)
        return False

    def create_widgets(self):
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=5, pady=5)
        self.tab_yeni = ttk.Frame(self.notebook)
        self.tab_liste = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_yeni, text="Yeni Teklif")
        self.notebook.add(self.tab_liste, text="Teklif Listesi")
        self.notebook.bind("<<NotebookTabChanged>>", self._alt_tab_degisti)

        self._yeni_teklif_widgets()
        self._liste_widgets()

        self.tip_degisti()
        for _ in range(3):
            self.yeni_satir()

    def _yeni_teklif_widgets(self):
        ust = ttk.LabelFrame(self.tab_yeni,
            text="Yeni Teklif Bilgileri", padding=8)
        ust.pack(fill="x", padx=10, pady=5)

        ttk.Label(ust, text="Teklif Tipi:").grid(row=0, column=0, sticky="w", padx=5)
        self.cb_tip = ttk.Combobox(ust, values=SATIS_TIPLERI, width=18, state="readonly")
        self.cb_tip.grid(row=0, column=1, padx=5, pady=2)
        self.cb_tip.set(SATIS_TIPLERI[1])
        self.cb_tip.bind("<<ComboboxSelected>>", lambda e: self.tip_degisti())

        # Tevkifat uygulanmasın onay kutusu (Faturalıda gösterilir)
        self.var_tev_yok = tk.IntVar(value=0)
        self.chk_tev_yok = ttk.Checkbutton(ust,
            text="⚠ Tevkifat Uygulama",
            variable=self.var_tev_yok,
            command=self.hesapla_toplam)
        self.chk_tev_yok.grid(row=1, column=0, columnspan=2, sticky="w", padx=5, pady=(2, 0))

        ttk.Label(ust, text="Müşteri:").grid(row=0, column=2, sticky="w", padx=15)
        self.cb_musteri = ttk.Combobox(ust, width=35)
        self.cb_musteri.grid(row=0, column=3, padx=5, pady=2)
        musteri_combo_bagla(self)

        ttk.Label(ust, text="Tarih:").grid(row=0, column=4, sticky="w", padx=15)
        self.e_tarih = ttk.Entry(ust, width=13)
        self.e_tarih.grid(row=0, column=5, padx=5)
        self.e_tarih.insert(0, datetime.now().strftime("%Y-%m-%d"))

        ttk.Label(ust, text="Geçerlilik:").grid(row=0, column=6, sticky="w", padx=15)
        self.e_gecerlilik = ttk.Entry(ust, width=13)
        self.e_gecerlilik.grid(row=0, column=7, padx=5)
        # Varsayılan: 7 gün sonra
        from datetime import timedelta
        self.e_gecerlilik.insert(0, (date.today() + timedelta(days=7)).isoformat())

        self.lbl_kdv_durum = ttk.Label(ust, text="", foreground="darkblue", font=("Arial", 9))
        self.lbl_kdv_durum.grid(row=1, column=2, columnspan=6, sticky="w", padx=5, pady=2)

        # Notlar
        ttk.Label(ust, text="Notlar:").grid(row=2, column=0, sticky="w", padx=5, pady=3)
        self.e_notlar = ttk.Entry(ust, width=80)
        self.e_notlar.grid(row=2, column=1, columnspan=7, sticky="we", padx=5, pady=3)
        self._form_gezinme_widgets = [
            self.cb_tip, self.cb_musteri, self.e_tarih,
            self.e_gecerlilik, self.e_notlar
        ]
        form_klavye_gezinme_bagla(self._form_gezinme_widgets)

        # Kalemler tablosu (SatisFrame'e benzer)
        kalem_frame = ttk.LabelFrame(self.tab_yeni,
            text="Teklif Kalemleri — Tıkla ve yaz (Excel gibi) · Tab/Enter: sonraki hücre · Esc: iptal", padding=5)
        kalem_frame.pack(fill="both", expand=True, padx=10, pady=5)

        cols = ("no", "urun", "stok", "birim", "miktar", "kg_adet", "onerilen", "fiyat", "isk_oran", "tutar")
        self.tree = ttk.Treeview(kalem_frame, columns=cols, show="headings", height=10)
        for c, t, w, a in [
            ("no", "#", 35, "center"), ("urun", "Ürün", 330, "w"),
            ("stok", "Mevcut Stok", 85, "e"), ("birim", "Birim", 55, "center"),
            ("miktar", "Adet / Miktar", 95, "e"), ("kg_adet", "KG", 80, "e"),
            ("onerilen", "Önerilen Satış", 105, "e"),
            ("fiyat", "Yazılan Fiyat", 95, "e"),
            ("isk_oran", "Gerç. İsk.", 80, "e"),
            ("tutar", "Tutar", 110, "e"),
        ]:
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor=a)
        self.tree.pack(fill="both", expand=True, side="left")
        sb = ttk.Scrollbar(kalem_frame, orient="vertical", command=self.tree.yview)
        sb.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=sb.set)
        # Zebra şeritleri - dolu satırlar koyu/mavi, boş satırlar açık gri
        self.tree.tag_configure("dolu_tek", background="#FFFFFF")
        self.tree.tag_configure("dolu_cift", background="#E3F2FD")  # açık mavi
        self.tree.tag_configure("bos_tek", background="#FAFAFA", foreground="#9E9E9E")
        self.tree.tag_configure("bos_cift", background="#EEEEEE", foreground="#9E9E9E")
        self.tree.bind("<Double-1>", self.on_double_click)
        self.tree.bind("<Return>", self.on_double_click)
        self.tree.bind("<Delete>", lambda e: self.kalem_sil())

        # Excel-tarzı inline cell editor (urun, miktar, fiyat sütunlarında)
        # NOT: Çift tık ile eski dialog hala çalışıyor (yedek olarak)
        self.inline_editor = InlineKalemEditor(self)

        btn_kalem = ttk.Frame(self.tab_yeni)
        btn_kalem.pack(fill="x", padx=10)
        ttk.Button(btn_kalem, text="+ Yeni Satır", command=self.yeni_satir).pack(side="left", padx=3)
        ttk.Button(btn_kalem, text="Seçili Satırı Sil (Del)", command=self.kalem_sil).pack(side="left", padx=3)

        toplam = ttk.LabelFrame(self.tab_yeni, text="Tutarlar", padding=10)
        toplam.pack(fill="x", padx=10, pady=5)

        self.lbl_ara = ttk.Label(toplam, text="Ara Toplam: 0,00 TL", font=("Arial", 11))
        self.lbl_ara.grid(row=0, column=0, padx=12, sticky="w")
        self.lbl_kdv = ttk.Label(toplam, text="KDV: 0,00 TL", font=("Arial", 11))
        self.lbl_kdv.grid(row=0, column=1, padx=12, sticky="w")
        self.lbl_tev = ttk.Label(toplam, text="Tevkifat: 0,00 TL", font=("Arial", 11), foreground="red")
        self.lbl_tev.grid(row=0, column=2, padx=12, sticky="w")
        self.lbl_genel = ttk.Label(toplam, text="Genel Toplam: 0,00 TL",
                                   font=("Arial", 11), foreground="blue")
        self.lbl_genel.grid(row=0, column=3, padx=12, sticky="w")
        self.lbl_odenecek = ttk.Label(toplam, text="ÖDENECEK: 0,00 TL",
                                       font=("Arial", 13, "bold"), foreground="darkgreen")
        self.lbl_odenecek.grid(row=0, column=4, padx=20, sticky="w")
        self.lbl_teorik_kg = ttk.Label(toplam, text="≈ Toplam: - kg",
                                       font=("Arial", 10, "bold"), foreground="#7B1FA2")
        self.lbl_teorik_kg.grid(row=0, column=5, padx=12, sticky="w")

        btn = ttk.Frame(self.tab_yeni)
        btn.pack(fill="x", padx=10, pady=8)
        ttk.Button(btn, text="📋 Yeni Teklif", command=self.yeni_teklif).pack(side="left", padx=3)
        ttk.Button(btn, text="💾 Teklifi Kaydet", command=self.teklif_kaydet,
                   width=20).pack(side="left", padx=3)
        ttk.Button(btn, text="📄 PDF Olarak Çıktı Al",
                   command=self.pdf_onizleme).pack(side="left", padx=3)
        ttk.Button(btn, text="🖨 Sevk Kağıdı Yazdır",
                   command=self.sevk_kagidi_yazdir_form).pack(side="left", padx=3)

    def _liste_widgets(self):
        # Filtreler
        f = ttk.Frame(self.tab_liste, padding=8)
        f.pack(fill="x")

        ttk.Label(f, text="Tip:").pack(side="left", padx=(5, 3))
        self.cb_l_tip = ttk.Combobox(f, values=["(Tümü)", "Faturalı", "Faturasız"],
                                       width=12, state="readonly")
        self.cb_l_tip.pack(side="left", padx=3)
        self.cb_l_tip.set("(Tümü)")
        self.cb_l_tip.bind("<<ComboboxSelected>>", lambda e: self.liste_yukle())

        ttk.Label(f, text="Durum:").pack(side="left", padx=(15, 3))
        self.cb_l_durum = ttk.Combobox(f,
            values=["(Tümü)", "Bekliyor", "Onaylandı", "Kısmi Onay", "Reddedildi", "Süresi Doldu"],
            width=14, state="readonly")
        self.cb_l_durum.pack(side="left", padx=3)
        self.cb_l_durum.set("(Tümü)")
        self.cb_l_durum.bind("<<ComboboxSelected>>", lambda e: self.liste_yukle())

        ttk.Label(f, text="Müşteri/Belge:").pack(side="left", padx=(15, 3))
        self.e_l_arama = ttk.Entry(f, width=22)
        self.e_l_arama.pack(side="left", padx=3)
        self.e_l_arama.bind("<KeyRelease>", lambda e: self.liste_yukle())

        ttk.Button(f, text="🔄 Yenile", command=self.liste_yukle).pack(side="left", padx=8)

        info = ttk.Label(self.tab_liste,
            text="ℹ Teklifler stok rezerv etmez. Onaylanırsa Satışa Dönüştür ile satışa çevrilebilir.",
            foreground="darkblue", font=("Arial", 9))
        info.pack(fill="x", padx=10, pady=2)

        # Liste
        list_frame = ttk.LabelFrame(self.tab_liste,
            text="Teklif Listesi — Çift tıkla detayı aç", padding=5)
        list_frame.pack(fill="both", expand=True, padx=10, pady=5)

        cols = ("id", "belge", "tarih", "gecerlilik", "musteri", "tip",
                "ara", "odenecek", "donusum", "durum")
        self.tree_liste = ttk.Treeview(list_frame, columns=cols, show="headings", height=18)
        for c, t, w, a in [
            ("id", "ID", 40, "center"), ("belge", "Belge No", 185, "w"),
            ("tarih", "Tarih", 110, "w"),
            ("gecerlilik", "Geçerlilik", 100, "w"),
            ("musteri", "Müşteri", 220, "w"),
            ("tip", "Tip", 90, "w"),
            ("ara", "Ara Toplam", 100, "e"),
            ("odenecek", "Ödenecek", 100, "e"),
            ("donusum", "Dönüşüm", 90, "center"),
            ("durum", "Durum", 100, "center")
        ]:
            self.tree_liste.heading(c, text=t,
                                     command=lambda cc=c: self._liste_sirala(cc))
            self.tree_liste.column(c, width=w, anchor=a)
        self.tree_liste.pack(fill="both", expand=True, side="left")
        sb = ttk.Scrollbar(list_frame, orient="vertical", command=self.tree_liste.yview)
        sb.pack(side="right", fill="y")
        self.tree_liste.configure(yscrollcommand=sb.set)

        self.tree_liste.tag_configure("bekliyor", background="#FFF9C4")
        self.tree_liste.tag_configure("onay", background="#C8E6C9")
        self.tree_liste.tag_configure("kismi", background="#FFE0B2")
        self.tree_liste.tag_configure("red", background="#FFCDD2")
        self.tree_liste.tag_configure("dolu", background="#E1F5FE")
        self.tree_liste.bind("<Double-1>", self._teklif_detay_ac)

        self.lbl_l_ozet = ttk.Label(self.tab_liste, text="",
                                      font=("Arial", 10, "bold"))
        self.lbl_l_ozet.pack(fill="x", padx=10, pady=3)

        # Aksiyon butonları
        btn = ttk.Frame(self.tab_liste)
        btn.pack(fill="x", padx=10, pady=8)
        ttk.Button(btn, text="📜 Detayı Göster", command=self._teklif_detay_ac).pack(side="left", padx=3)
        ttk.Button(btn, text="📄 PDF Çıktısı Al", command=self._teklif_pdf).pack(side="left", padx=3)
        ttk.Button(btn, text="✏ Düzenle (Kopyala)",
                   command=self._teklif_duzenle).pack(side="left", padx=3)
        ttk.Button(btn, text="✓ SATIŞA DÖNÜŞTÜR (Tam/Kısmi)",
                   command=self._satisa_donustur,
                   width=32).pack(side="left", padx=10)
        ttk.Button(btn, text="❌ Reddedildi olarak işaretle",
                   command=lambda: self._durum_degistir("Reddedildi")).pack(side="left", padx=3)
        ttk.Button(btn, text="🗑 Teklifi Sil", command=self._teklif_sil).pack(side="left", padx=3)

        self._liste_sort_col = "tarih"
        self._liste_sort_reverse = True

    def _alt_tab_degisti(self, event=None):
        try:
            idx = self.notebook.index("current")
        except Exception:
            return
        if idx == 1:
            self.liste_yukle()

    def tip_degisti(self):
        tip = self.cb_tip.get()
        kdv_or = parse_num(self.db.ayar_al("kdv_orani", "0.20"))
        esik = parse_num(self.db.ayar_al("tevkifat_esigi", "12000"))
        pay = self.db.ayar_al("tevkifat_orani_pay", "5")
        payda = self.db.ayar_al("tevkifat_orani_payda", "10")
        if tip == "Faturasız":
            metin = "ℹ Faturasız teklif: KDV %0. Kapsam ürünlerde max kg × liste fiyatı, diğerlerinde eski faturasız fiyat uygulanır."
        else:
            metin = (f"ℹ Faturalı: KDV %{int(kdv_or*100)}. "
                     f"Kapsam ürünlerde adet yazılır, KG otomatik hesaplanır ve kantardan sonra düzenlenebilir. "
                     f"Genel toplam {fmt(esik,0)} TL'yi aşarsa otomatik {pay}/{payda} tevkifat uygulanır.")
        self.lbl_kdv_durum.config(text=metin)
        if hasattr(self, "tree"):
            if tip == "Faturalı":
                self.tree.heading("miktar", text="Adet / Miktar")
                self.tree.column("kg_adet", width=80, minwidth=60, stretch=True)
                self.tree.heading("kg_adet", text="KG")
            else:
                self.tree.heading("miktar", text="Miktar")
                self.tree.column("kg_adet", width=0, minwidth=0, stretch=False)
                self.tree.heading("kg_adet", text="")
        # Tevkifat checkbox sadece Faturalı'da anlamlı (TeklifFrame)
        if hasattr(self, "chk_tev_yok"):
            if tip == "Faturalı":
                self.chk_tev_yok.grid()
            else:
                self.chk_tev_yok.grid_remove()
                self.var_tev_yok.set(0)
        # Mevcut kalemleri yeni tipe göre yeniden fiyatlandır
        if getattr(self, "kalemler", None) and getattr(self, "urunler", None):
            kalemleri_tipe_gore_yeniden_fiyatlandir(
                self.kalemler, self.urunler, self.db, tip)
            if hasattr(self, "tree"):
                self.refresh_kalem_list()
        self.hesapla_toplam()

    def refresh_combos(self):
        secili_id = musteri_combo_secili_id(self)
        self.musteriler_tum = self.db.fetch_all(
            "SELECT id, unvan, eta_cari_kodu, yetkili FROM musteri ORDER BY unvan")
        if secili_id and musteri_combo_sec(self, secili_id):
            pass
        else:
            musteri_combo_yenile(self)
        self.urunler = self.db.fetch_all("""SELECT id, urun_kodu, urun_adi, kategori, 'AD',
            min_agirlik, max_agirlik, liste_fiyati, iskonto, miktar, rezerv, alti_metre
            FROM stok ORDER BY urun_adi""")

    def yeni_satir(self):
        self.kalemler.append({
            "urun_id": None, "kod": "", "ad": "", "birim": "AD", "agirlik": 0,
            "miktar": 0, "fiyat": 0, "tutar": 0, "stok": 0,
            "onerilen_fiyat": 0, "baz_fiyat": 0,
            "kg_satis": False, "max_agirlik": 0, "adet_miktar": 0, "kg_miktar": 0
        })
        self.refresh_kalem_list()

    def refresh_kalem_list(self):
        for r in self.tree.get_children():
            self.tree.delete(r)
        for i, k in enumerate(self.kalemler, 1):
            # Zebra: tek/çift satır + dolu/boş kombinasyonu
            zebra = "cift" if i % 2 == 0 else "tek"
            tag = f"dolu_{zebra}" if k["urun_id"] else f"bos_{zebra}"
            urun_text = f"{k['kod']} - {k['ad']}" if k["urun_id"] else "(Tıkla ve ürün adı/kodu yaz)"
            self.tree.insert("", "end", values=(
                i, urun_text,
                fmt(k["stok"], 0) if k["urun_id"] else "",
                k["birim"], fmt(k["miktar"]) if k["miktar"] else "",
                kalem_kg_metni(k),
                fmt(k.get("onerilen_fiyat", 0)) if k.get("onerilen_fiyat") else "",
                fmt(k["fiyat"]) if k["fiyat"] else "",
                kalem_iskonto_orani(k),
                fmt(k["tutar"]) if k["tutar"] else ""
            ), tags=(tag,))

    def on_double_click(self, event):
        sel = self.tree.selection()
        if not sel:
            return
        idx = self.tree.index(sel[0])
        if idx >= len(self.kalemler):
            return
        self.editing_row = idx
        # SatisFrame'in KalemEditDialog'unu kullan
        KalemEditDialog(self, self.kalemler[idx], self.urunler,
                         self.cb_tip.get(), self.db, self.kalem_kaydet)

    def kalem_kaydet(self, idx, yeni_kalem):
        self.kalemler[idx] = yeni_kalem
        self.refresh_kalem_list()
        self.hesapla_toplam()
        if idx == len(self.kalemler) - 1 and yeni_kalem["urun_id"]:
            self.yeni_satir()

    def kalem_sil(self):
        sel = self.tree.selection()
        if not sel:
            return
        idx = self.tree.index(sel[0])
        if idx < len(self.kalemler):
            del self.kalemler[idx]
            self.refresh_kalem_list()
            self.hesapla_toplam()

    def hesapla_toplam(self):
        ara = sum((k["tutar"] or 0) for k in self.kalemler if k.get("urun_id"))
        tip = self.cb_tip.get()
        tev_yok = bool(self.var_tev_yok.get())
        kdv, tev, genel, odenecek, _ = hesapla_kdv_tevkifat(ara, tip, self.db, tev_yok)
        self.lbl_ara.config(text=f"Ara Toplam: {fmt(ara)} TL")
        self.lbl_kdv.config(text=f"KDV: {fmt(kdv)} TL")
        if tev_yok and tip == "Faturalı":
            self.lbl_tev.config(text="Tevkifat: UYGULANMIYOR", foreground="orange")
        else:
            self.lbl_tev.config(text=f"Tevkifat: {fmt(tev)} TL", foreground="red")
        self.lbl_genel.config(text=f"Genel Toplam: {fmt(genel)} TL")
        self.lbl_odenecek.config(text=f"ÖDENECEK: {fmt(odenecek)} TL")
        self.lbl_teorik_kg.config(text=kalem_teorik_kg_ozeti(self.kalemler))
        return ara, kdv, tev, genel, odenecek

    def yeni_teklif(self):
        try:
            self.notebook.select(self.tab_yeni)
        except Exception:
            pass
        if any(k.get("urun_id") for k in self.kalemler):
            if not messagebox.askyesno("Onay", "Mevcut teklif silinecek, devam edilsin mi?"):
                return
        self.duzenlenen_teklif_id = None
        self.kalemler.clear()
        self.cb_musteri.set("")
        self.cb_tip.set(SATIS_TIPLERI[1])
        self.var_tev_yok.set(0)
        self.e_tarih.delete(0, tk.END)
        self.e_tarih.insert(0, datetime.now().strftime("%Y-%m-%d"))
        from datetime import timedelta
        self.e_gecerlilik.delete(0, tk.END)
        self.e_gecerlilik.insert(0, (date.today() + timedelta(days=7)).isoformat())
        self.e_notlar.delete(0, tk.END)
        for _ in range(3):
            self.yeni_satir()
        self.hesapla_toplam()
        self.refresh_combos()

    def teklif_kaydet(self):
        gecerli = [k for k in self.kalemler if k.get("urun_id")]
        if not gecerli:
            messagebox.showwarning("Uyarı", "En az bir kalem ekleyin!")
            return
        musteri_id = musteri_combo_secili_id(self)
        if not musteri_id:
            messagebox.showwarning("Uyarı", "Müşteri seçin!")
            return
        ara, kdv, tev, genel, odenecek = self.hesapla_toplam()
        tarih_str = self.e_tarih.get().strip() + " " + datetime.now().strftime("%H:%M:%S")
        gecerlilik = self.e_gecerlilik.get().strip()
        tip = self.cb_tip.get()
        notlar = self.e_notlar.get().strip()

        if self.duzenlenen_teklif_id:
            # Mevcut teklifi güncelle (eski kalemleri sil, yenilerini ekle)
            self.db.execute("""UPDATE teklif SET tarih=%s, gecerlilik_tarihi=%s, musteri_id=%s,
                satis_tipi=%s, ara_toplam=%s, kdv_tutari=%s, tevkifat_tutari=%s, genel_toplam=%s,
                odenecek=%s, notlar=%s, tevkifat_uygulanmasin=%s WHERE id=%s""",
                (tarih_str, gecerlilik, musteri_id, tip, ara, kdv, tev, genel,
                 odenecek, notlar, int(self.var_tev_yok.get()), self.duzenlenen_teklif_id))
            self.db.execute("DELETE FROM teklif_kalem WHERE teklif_id=%s",
                            (self.duzenlenen_teklif_id,))
            teklif_id = self.duzenlenen_teklif_id
            belge_no = self.db.fetch_one("SELECT belge_no FROM teklif WHERE id=%s",
                                          (teklif_id,))[0]
            mesaj = f"Teklif güncellendi!\n\nBelge No: {belge_no}"
        else:
            belge_no = islem_belge_no_uret(
                self.db, "TEK", getattr(self.app, "current_user", None), "teklif")
            cur = self.db.execute("""INSERT INTO teklif (belge_no, tarih, gecerlilik_tarihi,
                musteri_id, satis_tipi, ara_toplam, kdv_tutari, tevkifat_tutari, genel_toplam,
                odenecek, durum, notlar, tevkifat_uygulanmasin)
                VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s) RETURNING id""",
                (belge_no, tarih_str, gecerlilik, musteri_id, tip, ara, kdv, tev, genel,
                 odenecek, "Bekliyor", notlar, int(self.var_tev_yok.get())))
            teklif_id = cur.fetchone()[0]
            mesaj = f"Teklif kaydedildi!\n\nBelge No: {belge_no}"

        for k in gecerli:
            stok_miktar = kalem_stok_miktari(k)
            kg_miktar = kalem_fiyat_miktari(k) if k.get("kg_satis") else 0
            self.db.execute("""INSERT INTO teklif_kalem (teklif_id, urun_id, miktar, birim,
                adet_miktar, kg_miktar, birim_fiyat, tutar) VALUES (%s,%s,%s,%s,%s,%s,%s,%s)""",
                (teklif_id, k["urun_id"], k["miktar"], k["birim"],
                 stok_miktar if k.get("kg_satis") else 0, kg_miktar, k["fiyat"], k["tutar"]))

        messagebox.showinfo("Başarılı", mesaj + f"\nÖdenecek: {fmt(odenecek)} TL")

        # PDF iste
        format_tipi = self._pdf_format_sec()
        if format_tipi == "sevk_yazdir":
            self.sevk_kagidi_yazdir_teklif(teklif_id, parent=self)
        elif format_tipi:
            self._pdf_olustur_teklif(teklif_id, format_tipi)

        self.yeni_teklif()
        self.app.refresh_all()

    def _pdf_format_sec(self):
        """SatisFrame ile aynı diyalog."""
        dlg = tk.Toplevel(self)
        dlg.title("PDF Formatı Seçin")
        dlg.geometry("430x295")
        dlg.transient(self.winfo_toplevel())
        dlg.grab_set()
        sonuc = {"format": None}

        ttk.Label(dlg, text="Hangi formatta PDF oluşturmak istersiniz?",
                  font=("Arial", 11, "bold")).pack(pady=15)

        def sec_fatura():
            sonuc["format"] = "fatura"
            dlg.destroy()
        def sec_sevk():
            sonuc["format"] = "sevk"
            dlg.destroy()
        def sec_sevk_yazdir():
            sonuc["format"] = "sevk_yazdir"
            dlg.destroy()
        def iptal():
            dlg.destroy()

        f1 = ttk.Frame(dlg)
        f1.pack(pady=5, padx=20, fill="x")
        ttk.Button(f1, text="📄 Teklif (fiyatlı)",
                   command=sec_fatura, width=35).pack()
        ttk.Label(f1, text="Tüm fiyatlar, KDV, tevkifat dahil", foreground="gray",
                  font=("Arial", 8)).pack()

        f2 = ttk.Frame(dlg)
        f2.pack(pady=10, padx=20, fill="x")
        ttk.Button(f2, text="🚚 Sevk Emri PDF (A5, fiyatsız)",
                   command=sec_sevk, width=35).pack()
        ttk.Label(f2, text="A5 PDF: sadece ürün, miktar, birim", foreground="gray",
                  font=("Arial", 8)).pack()

        f3 = ttk.Frame(dlg)
        f3.pack(pady=5, padx=20, fill="x")
        ttk.Button(f3, text="🖨 Sevk Kağıdı Yazdır (Bypass)",
                   command=sec_sevk_yazdir, width=35).pack()
        ttk.Label(f3, text="PDF oluşturmadan varsayılan yazıcının bypass/manual kasetine gönderir",
                  foreground="gray", font=("Arial", 8), wraplength=360).pack()

        ttk.Button(dlg, text="İptal", command=iptal, width=15).pack(pady=10)
        dlg.wait_window()
        return sonuc["format"]

    def pdf_onizleme(self):
        gecerli = [k for k in self.kalemler if k.get("urun_id")]
        if not gecerli:
            messagebox.showwarning("Uyarı", "Kalem yok!")
            return
        musteri_id = musteri_combo_secili_id(self)
        if not musteri_id:
            messagebox.showwarning("Uyarı", "Müşteri seçin!")
            return
        format_tipi = self._pdf_format_sec()
        if not format_tipi:
            return
        if format_tipi in ("sevk", "sevk_yazdir"):
            if not self._teklif_sevk_ciktisi_izinli_mi(parent=self):
                return
        if format_tipi == "sevk_yazdir":
            self.sevk_kagidi_yazdir_form()
            return
        ara, kdv, tev, genel, odenecek = self.hesapla_toplam()
        tip = self.cb_tip.get()
        prefix = "SEVK" if format_tipi == "sevk" else "TEK"
        belge_no = islem_belge_no_uret(
            self.db, prefix, getattr(self.app, "current_user", None))
        tarih = datetime.now().strftime("%d.%m.%Y %H:%M")
        pdf_turu = "sevk" if format_tipi == "sevk" else "teklif"
        # Müşteri unvanını al — PDF dosya adına ekleyeceğiz
        m_unvan = None
        try:
            mu = self.db.fetch_one("SELECT unvan FROM musteri WHERE id=%s", (musteri_id,))
            m_unvan = mu[0] if mu else None
        except Exception:
            pass
        path = pdf_kayit_yolu(pdf_turu, f"{belge_no}.pdf", musteri=m_unvan)
        kalemler_pdf = [(k["urun_id"], k["kod"], k["ad"], k["birim"],
                          k["miktar"], k["fiyat"], k["tutar"],
                          kalem_fiyat_miktari(k) if k.get("kg_satis") else 0) for k in gecerli]
        # SatisFrame'in _pdf_yaz metodunu kullan, ama "TEKLİF" başlıklı
        self.app.satis_frame._pdf_yaz(path, belge_no, tarih,
            musteri_id, tip, kalemler_pdf,
            ara, kdv, tev, genel, odenecek, format_tipi,
            baslik_override="TEKLİF FORMU" if format_tipi == "fatura" else None)

    def _pdf_olustur_teklif(self, teklif_id, format_tipi, parent=None):
        if format_tipi == "sevk_yazdir":
            self.sevk_kagidi_yazdir_teklif(teklif_id, parent=parent or self)
            return
        if format_tipi == "sevk":
            if not self._teklif_sevk_ciktisi_izinli_mi(teklif_id, parent=parent or self):
                return
        if not PDF_AVAILABLE:
            return
        s = self.db.fetch_one("""SELECT belge_no, tarih, musteri_id, satis_tipi,
            ara_toplam, kdv_tutari, tevkifat_tutari, genel_toplam, odenecek
            FROM teklif WHERE id=%s""", (teklif_id,))
        if not s:
            return
        belge_no, tarih_db, musteri_id, tip, ara, kdv, tev, genel, odenecek = s
        try:
            tarih = datetime.strptime(tarih_db, "%Y-%m-%d %H:%M:%S").strftime("%d.%m.%Y %H:%M")
        except Exception:
            tarih = tarih_db
        kalemler = []
        for k in self.db.fetch_all("""SELECT tk.urun_id, st.urun_kodu, st.urun_adi, tk.birim,
            tk.miktar, tk.birim_fiyat, tk.tutar, tk.kg_miktar
            FROM teklif_kalem tk LEFT JOIN stok st ON st.id=tk.urun_id WHERE tk.teklif_id=%s""",
            (teklif_id,)):
            kalemler.append(k)
        if format_tipi == "sevk":
            initial = f"SEVK-{belge_no}.pdf"
            pdf_turu = "sevk"
        else:
            initial = f"{belge_no}.pdf"
            pdf_turu = "teklif"
        # Müşteri unvanını al — PDF dosya adına ekleyeceğiz
        m_unvan = None
        try:
            mu = self.db.fetch_one("SELECT unvan FROM musteri WHERE id=%s", (musteri_id,))
            m_unvan = mu[0] if mu else None
        except Exception:
            pass
        path = pdf_kayit_yolu(pdf_turu, initial, musteri=m_unvan)
        self.app.satis_frame._pdf_yaz(path, belge_no, tarih, musteri_id, tip,
            kalemler, ara, kdv, tev, genel, odenecek, format_tipi,
            baslik_override="TEKLİF FORMU" if format_tipi == "fatura" else None)

    def sevk_kagidi_yazdir_form(self):
        if not self._teklif_sevk_ciktisi_izinli_mi(parent=self):
            return
        gecerli = [k for k in self.kalemler if k.get("urun_id")]
        if not gecerli:
            messagebox.showwarning("Uyarı", "Kalem yok!")
            return
        musteri_id = musteri_combo_secili_id(self)
        if not musteri_id:
            messagebox.showwarning("Uyarı", "Müşteri seçin!")
            return
        belge_no = islem_belge_no_uret(
            self.db, "SEVK", getattr(self.app, "current_user", None))
        tarih = datetime.now().strftime("%d.%m.%Y %H:%M")
        kalemler = [(k["urun_id"], k["kod"], k["ad"], k["birim"],
                     k["miktar"], k["fiyat"], k["tutar"],
                     kalem_fiyat_miktari(k) if k.get("kg_satis") else 0)
                    for k in gecerli]
        sevk_kagidi_dogrudan_yazdir(
            self.db, belge_no, tarih, musteri_id, kalemler,
            parent=self, baslik="TEKLİF SEVK EMRİ")

    def sevk_kagidi_yazdir_teklif(self, teklif_id, parent=None):
        if not self._teklif_sevk_ciktisi_izinli_mi(teklif_id, parent=parent or self):
            return
        s = self.db.fetch_one("""SELECT belge_no, tarih, musteri_id
            FROM teklif WHERE id=%s""", (teklif_id,))
        if not s:
            messagebox.showerror("Hata", "Teklif kaydı bulunamadı.", parent=parent or self)
            return
        belge_no, tarih_db, musteri_id = s
        try:
            tarih = datetime.strptime(tarih_db, "%Y-%m-%d %H:%M:%S").strftime("%d.%m.%Y %H:%M")
        except Exception:
            tarih = tarih_db
        kalemler = self.db.fetch_all("""SELECT tk.urun_id, st.urun_kodu, st.urun_adi,
            tk.birim, tk.miktar, tk.birim_fiyat, tk.tutar, tk.kg_miktar
            FROM teklif_kalem tk LEFT JOIN stok st ON st.id=tk.urun_id
            WHERE tk.teklif_id=%s""", (teklif_id,))
        sevk_kagidi_dogrudan_yazdir(
            self.db, belge_no, tarih, musteri_id, kalemler,
            parent=parent or self, baslik="TEKLİF SEVK EMRİ")

    # ============= LİSTE METODLARI =============

    def liste_yukle(self):
        try:
            for r in self.tree_liste.get_children():
                self.tree_liste.delete(r)
        except Exception:
            return

        # Süresi dolmuş teklifleri otomatik işaretle
        bugun = date.today().isoformat()
        self.db.execute("""UPDATE teklif SET durum='Süresi Doldu'
            WHERE durum='Bekliyor' AND gecerlilik_tarihi IS NOT NULL
              AND gecerlilik_tarihi < %s""", (bugun,))

        tip = self.cb_l_tip.get()
        durum = self.cb_l_durum.get()
        arama = self.e_l_arama.get().strip()

        q = """SELECT t.id, t.belge_no, t.tarih, t.gecerlilik_tarihi,
            COALESCE(m.unvan, '(Silinmiş)'), t.satis_tipi,
            t.ara_toplam, t.odenecek, t.durum,
            (SELECT COUNT(*) FROM teklif_kalem WHERE teklif_id=t.id AND donusturuldu=1) AS donusen,
            (SELECT COUNT(*) FROM teklif_kalem WHERE teklif_id=t.id) AS toplam_k
            FROM teklif t LEFT JOIN musteri m ON m.id=t.musteri_id WHERE 1=1"""
        params = []
        if tip and tip != "(Tümü)":
            q += " AND t.satis_tipi=%s"
            params.append(tip)
        if durum and durum != "(Tümü)":
            q += " AND t.durum=%s"
            params.append(durum)
        if arama:
            q += " AND (m.unvan ILIKE %s OR t.belge_no ILIKE %s)"
            params += [f"%{arama}%", f"%{arama}%"]
        q += " ORDER BY t.id DESC LIMIT 500"

        rows = self.db.fetch_all(q, tuple(params))
        toplam = 0
        bekleyen_tutar = 0
        for r in rows:
            tid, belge, tarih, gecerli, musteri, t_tip, ara, odenecek, drm, donusen, top_k = r
            if drm == "Onaylandı":
                tag = "onay"
            elif drm == "Kısmi Onay":
                tag = "kismi"
            elif drm in ("Reddedildi", "Süresi Doldu"):
                tag = "red"
            else:
                tag = "bekliyor"
            if top_k and donusen and donusen >= top_k:
                donusum_str = "✓ Tam"
            elif donusen:
                donusum_str = f"Kısmi ({donusen}/{top_k})"
            else:
                donusum_str = "-"
            self.tree_liste.insert("", "end", iid=str(tid), values=(
                tid, belge, (tarih or "")[:10], gecerli or "-", musteri,
                t_tip or "", fmt(ara or 0), fmt(odenecek or 0),
                donusum_str, drm
            ), tags=(tag,))
            toplam += 1
            if drm == "Bekliyor":
                bekleyen_tutar += odenecek or 0

        self.lbl_l_ozet.config(
            text=f"Toplam: {toplam} teklif  ·  Bekleyen tutar: {fmt(bekleyen_tutar)} TL")

    def _liste_sirala(self, col):
        if self._liste_sort_col == col:
            self._liste_sort_reverse = not self._liste_sort_reverse
        else:
            self._liste_sort_col = col
            self._liste_sort_reverse = False
        items = [(self.tree_liste.set(k, col), k) for k in self.tree_liste.get_children('')]
        try:
            items.sort(key=lambda t: parse_num(t[0]) if t[0] else 0, reverse=self._liste_sort_reverse)
        except Exception:
            items.sort(reverse=self._liste_sort_reverse)
        for index, (_, k) in enumerate(items):
            self.tree_liste.move(k, '', index)

    def _teklif_detay_ac(self, event=None):
        sel = self.tree_liste.selection()
        if not sel:
            messagebox.showwarning("Uyarı", "Bir teklif seçin.")
            return
        try:
            tid = int(sel[0])
        except Exception:
            return
        TeklifDetayWindow(self, self.db, tid, self.app)

    def _teklif_pdf(self):
        sel = self.tree_liste.selection()
        if not sel:
            messagebox.showwarning("Uyarı", "Bir teklif seçin.")
            return
        try:
            tid = int(sel[0])
        except Exception:
            return
        format_tipi = self._pdf_format_sec()
        if not format_tipi:
            return
        self._pdf_olustur_teklif(tid, format_tipi)

    def _teklif_duzenle(self):
        """Bir teklifi forma yükler — kullanıcı düzenleyip kaydedebilir."""
        sel = self.tree_liste.selection()
        if not sel:
            messagebox.showwarning("Uyarı", "Bir teklif seçin.")
            return
        try:
            tid = int(sel[0])
        except Exception:
            return
        t = self.db.fetch_one("""SELECT belge_no, tarih, gecerlilik_tarihi, musteri_id,
            satis_tipi, notlar, durum, tevkifat_uygulanmasin FROM teklif WHERE id=%s""", (tid,))
        if not t:
            return
        belge, tarih, gecerli, musteri_id, tip, notlar, drm, tev_uyg_yok = t

        if drm in ("Onaylandı", "Kısmi Onay"):
            messagebox.showwarning("Uyarı",
                "Onaylanmış teklifler düzenlenemez (satışları etkiler).\n"
                "Yeni bir teklif oluşturun.")
            return

        # Forma yükle
        try:
            self.notebook.select(self.tab_yeni)
        except Exception:
            pass
        self.duzenlenen_teklif_id = tid
        self.kalemler.clear()
        # Müşteriyi seç
        musteri_combo_sec(self, musteri_id)
        self.cb_tip.set(tip or "Faturasız")
        self.var_tev_yok.set(int(tev_uyg_yok or 0))
        self.tip_degisti()  # checkbox göster/gizle
        self.e_tarih.delete(0, tk.END)
        self.e_tarih.insert(0, (tarih or "")[:10])
        self.e_gecerlilik.delete(0, tk.END)
        self.e_gecerlilik.insert(0, gecerli or "")
        self.e_notlar.delete(0, tk.END)
        self.e_notlar.insert(0, notlar or "")

        # Kalemleri yükle
        kalemler = self.db.fetch_all("""SELECT tk.urun_id, st.urun_kodu, st.urun_adi, tk.birim,
            tk.miktar, tk.adet_miktar, tk.kg_miktar, tk.birim_fiyat, tk.tutar, st.miktar, st.rezerv,
            st.min_agirlik, st.max_agirlik, st.liste_fiyati, st.iskonto, st.alti_metre, st.kategori
            FROM teklif_kalem tk LEFT JOIN stok st ON st.id=tk.urun_id WHERE tk.teklif_id=%s""",
            (tid,))
        for k in kalemler:
            uid, kod, ad, birim, miktar, adet_miktar, kg_miktar, fiyat, tutar, mk, rez, min_a, max_a, liste, isk, alti_m, kategori = k
            u_bilgi = (uid, kod, ad, kategori or "", birim or "AD", min_a, max_a, liste, isk, mk, rez, alti_m)
            satir_birim, agirlik, max_agirlik, kg_satis = urun_satis_birim_bilgisi(
                u_bilgi, tip or "Faturasız")
            baz_fiyat, onerilen_fiyat = urun_fiyat_bilgisi(
                u_bilgi, self.db, tip or "Faturasız")
            if kg_satis and not kg_miktar and (birim or "").upper() == "KG" and (adet_miktar or 0) > 0:
                kg_miktar, miktar = miktar or 0, adet_miktar or 0
            self.kalemler.append({
                "urun_id": uid, "kod": kod or "", "ad": ad or "",
                "birim": satir_birim, "agirlik": agirlik,
                "miktar": miktar or 0, "fiyat": fiyat or 0,
                "tutar": tutar or 0, "stok": (mk or 0) - (rez or 0),
                "onerilen_fiyat": onerilen_fiyat, "baz_fiyat": baz_fiyat,
                "kg_satis": kg_satis, "max_agirlik": max_agirlik,
                "adet_miktar": (miktar or 0) if kg_satis else 0,
                "kg_miktar": kg_miktar or (adet_tahmini_kg(miktar or 0, max_agirlik) if kg_satis else 0)
            })
        self.yeni_satir()  # boş satır ekle
        self.refresh_kalem_list()
        self.hesapla_toplam()
        messagebox.showinfo("Bilgi",
            f"Teklif {belge} formda düzenlemeye hazır.\n"
            "Kaydet'e basınca mevcut teklif güncellenir.")

    def _teklif_sil(self):
        if not self.db.yetki_var("teklif_sil"):
            messagebox.showwarning("Yetkisiz İşlem",
                "Teklif silme yetkiniz yok.")
            return
        sel = self.tree_liste.selection()
        if not sel:
            return
        try:
            tid = int(sel[0])
        except Exception:
            return
        # Dönüşmüş kalem var mı kontrol
        donusen = self.db.fetch_one("""SELECT COUNT(*) FROM teklif_kalem
            WHERE teklif_id=%s AND donusturuldu=1""", (tid,))
        if donusen and donusen[0] > 0:
            messagebox.showerror("Hata",
                "Bu teklifin bazı kalemleri satışa dönüştürülmüş, silinemez.\n"
                "Önce ilgili satışları iptal edin.")
            return
        if not messagebox.askyesno("Onay", "Teklif silinsin mi?"):
            return
        self.db.execute("DELETE FROM teklif WHERE id=%s", (tid,))
        self.liste_yukle()

    def _durum_degistir(self, yeni_durum):
        sel = self.tree_liste.selection()
        if not sel:
            messagebox.showwarning("Uyarı", "Bir teklif seçin.")
            return
        try:
            tid = int(sel[0])
        except Exception:
            return
        if not messagebox.askyesno("Onay",
            f"Teklif durumu '{yeni_durum}' olarak güncellensin mi?"):
            return
        self.db.execute("UPDATE teklif SET durum=%s WHERE id=%s", (yeni_durum, tid))
        self.liste_yukle()

    def _satisa_donustur(self):
        if not self.db.yetki_var("satis_yaz"):
            messagebox.showwarning("Yetkisiz İşlem",
                "Teklifi satışa dönüştürme yetkiniz yok.\n"
                "Bu işlem yeni satış oluşturduğu için satış yazma yetkisi gerekir.")
            return
        sel = self.tree_liste.selection()
        if not sel:
            messagebox.showwarning("Uyarı", "Bir teklif seçin.")
            return
        try:
            tid = int(sel[0])
        except Exception:
            return
        TeklifSatisaDonusturDialog(self, self.db, tid, self.app)


class TeklifDetayWindow(tk.Toplevel):
    """Teklif detayını fatura/teklif görünümünde gösterir."""
    def __init__(self, parent, db, teklif_id, app=None):
        super().__init__(parent)
        self.db = db
        self.teklif_id = teklif_id
        self.app = app

        t = db.fetch_one("""SELECT t.belge_no, t.tarih, t.gecerlilik_tarihi, t.musteri_id,
            t.satis_tipi, t.ara_toplam, t.kdv_tutari, t.tevkifat_tutari, t.genel_toplam,
            t.odenecek, t.durum, t.notlar,
            m.unvan, m.yetkili, m.telefon, m.adres, m.eta_cari_kodu
            FROM teklif t LEFT JOIN musteri m ON m.id=t.musteri_id WHERE t.id=%s""", (teklif_id,))
        if not t:
            self.destroy()
            return
        belge, tarih, gecerli, musteri_id, tip, ara, kdv, tev, genel, odenecek, durum, notlar, \
            unvan, yetkili, telefon, adres, eta_kod = t

        self.title(f"Teklif Detayı - {belge}")
        self.geometry("900x720")

        firma_unvan = db.ayar_al("firma_unvan", DEFAULT_AYARLAR["firma_unvan"])
        firma_tel = db.ayar_al("firma_telefon", "")
        firma_adres = db.ayar_al("firma_adres", "")

        ust = ttk.Frame(self, padding=15)
        ust.pack(fill="x")
        ttk.Label(ust, text=firma_unvan, font=("Arial", 14, "bold"),
                  foreground="#37474F").pack()
        sub = []
        if firma_adres: sub.append(firma_adres)
        if firma_tel: sub.append(f"Tel: {firma_tel}")
        if sub:
            ttk.Label(ust, text=" · ".join(sub), foreground="gray",
                      font=("Arial", 9)).pack()
        baslik = "TEKLİF FORMU"
        if durum != "Bekliyor":
            baslik = f"[{durum}] TEKLİF FORMU"
        ttk.Label(ust, text=baslik, font=("Arial", 12, "bold"),
                  foreground="red" if durum in ("Reddedildi", "Süresi Doldu") else "#37474F").pack(pady=(8, 0))

        bilgi = ttk.Frame(self, padding=10)
        bilgi.pack(fill="x", padx=15)
        sol = ttk.LabelFrame(bilgi, text="Belge Bilgileri", padding=10)
        sol.pack(side="left", fill="both", expand=True, padx=(0, 5))
        try:
            tarih_g = datetime.strptime(tarih, "%Y-%m-%d %H:%M:%S").strftime("%d.%m.%Y %H:%M")
        except Exception:
            tarih_g = tarih
        ttk.Label(sol, text=f"Belge No: {belge}", font=("Arial", 10, "bold")).pack(anchor="w")
        ttk.Label(sol, text=f"Tarih: {tarih_g}").pack(anchor="w")
        ttk.Label(sol, text=f"Geçerlilik: {gecerli or '-'}").pack(anchor="w")
        ttk.Label(sol, text=f"Tip: {tip}").pack(anchor="w")
        ttk.Label(sol, text=f"Durum: {durum}",
                  foreground="green" if durum == "Onaylandı" else
                              ("red" if durum in ("Reddedildi", "Süresi Doldu") else "orange")).pack(anchor="w")

        sag = ttk.LabelFrame(bilgi, text="Müşteri", padding=10)
        sag.pack(side="left", fill="both", expand=True, padx=(5, 0))
        ttk.Label(sag, text=unvan or "-", font=("Arial", 10, "bold")).pack(anchor="w")
        if yetkili:
            ttk.Label(sag, text=f"Yetkili: {yetkili}").pack(anchor="w")
        if telefon:
            ttk.Label(sag, text=f"Tel: {telefon}").pack(anchor="w")
        if adres:
            ttk.Label(sag, text=f"Adres: {adres}").pack(anchor="w")

        urun_frame = ttk.LabelFrame(self, text="Ürünler", padding=5)
        urun_frame.pack(fill="both", expand=True, padx=15, pady=5)
        cols = ("no", "kod", "ad", "miktar", "birim", "fiyat", "tutar", "donusum")
        tree = ttk.Treeview(urun_frame, columns=cols, show="headings", height=8)
        for c, t_ad, w, a in [
            ("no", "#", 30, "center"), ("kod", "Kod", 80, "w"),
            ("ad", "Ürün Adı", 280, "w"), ("miktar", "Miktar", 70, "e"),
            ("birim", "Birim", 50, "center"), ("fiyat", "Fiyat", 90, "e"),
            ("tutar", "Tutar", 110, "e"), ("donusum", "Dönüşüm", 110, "center"),
        ]:
            tree.heading(c, text=t_ad)
            tree.column(c, width=w, anchor=a)
        tree.pack(fill="both", expand=True, side="left")
        sb = ttk.Scrollbar(urun_frame, orient="vertical", command=tree.yview)
        sb.pack(side="right", fill="y")
        tree.configure(yscrollcommand=sb.set)
        tree.tag_configure("donusen", background="#C8E6C9")
        kalemler = db.fetch_all("""SELECT st.urun_kodu, st.urun_adi, tk.miktar, tk.birim,
            tk.birim_fiyat, tk.tutar, tk.donusturuldu, tk.kg_miktar
            FROM teklif_kalem tk LEFT JOIN stok st ON st.id=tk.urun_id WHERE tk.teklif_id=%s""",
            (teklif_id,))
        for i, k in enumerate(kalemler, 1):
            kod, ad, miktar, birim, fiyat, tutar, donusen, kg_miktar = k
            don_str = "✓ Satışa çevrildi" if donusen else "Bekliyor"
            tag = "donusen" if donusen else ""
            miktar_text = f"{fmt(miktar)} AD / {fmt(kg_miktar)} KG" if kg_miktar else fmt(miktar)
            birim_text = "" if kg_miktar else (birim or "AD")
            tree.insert("", "end", values=(
                i, kod or "-", ad or "-", miktar_text,
                birim_text, fmt(fiyat or 0), fmt(tutar or 0), don_str
            ), tags=(tag,))

        tp = ttk.Frame(self, padding=10)
        tp.pack(fill="x", padx=15)
        sat = []
        sat.append(("Ara Toplam:", f"{fmt(ara or 0)} TL", "black"))
        if (kdv or 0) > 0:
            sat.append(("KDV:", f"{fmt(kdv)} TL", "black"))
        if (tev or 0) > 0:
            sat.append(("Tevkifat:", f"-{fmt(tev)} TL", "red"))
        sat.append(("Genel Toplam:", f"{fmt(genel or 0)} TL", "blue"))
        sat.append(("ÖDENECEK:", f"{fmt(odenecek or 0)} TL", "darkgreen"))
        for i, (et, val, col) in enumerate(sat):
            font = ("Arial", 12, "bold") if i == len(sat)-1 else ("Arial", 10)
            ttk.Label(tp, text=et, foreground=col, font=font).grid(row=i, column=0, sticky="e", padx=5)
            ttk.Label(tp, text=val, foreground=col, font=font).grid(row=i, column=1, sticky="e", padx=5)

        if notlar:
            nf = ttk.LabelFrame(self, text="Notlar", padding=8)
            nf.pack(fill="x", padx=15, pady=5)
            ttk.Label(nf, text=notlar, wraplength=850, justify="left").pack(anchor="w")

        btn = ttk.Frame(self, padding=8)
        btn.pack(fill="x")
        ttk.Button(btn, text="📄 Teklif PDF", command=self._pdf_teklif,
                   width=18).pack(side="left", padx=5)
        ttk.Button(btn, text="🚚 Sevk Emri PDF (A5)", command=self._pdf_sevk,
                   width=24).pack(side="left", padx=5)
        ttk.Button(btn, text="🖨 Sevk Kağıdı Yazdır", command=self._sevk_yazdir,
                   width=22).pack(side="left", padx=5)
        ttk.Button(btn, text="Kapat", command=self.destroy, width=15).pack(side="right", padx=5)

    def _pdf_teklif(self):
        if self.app and hasattr(self.app, "teklif_frame"):
            self.app.teklif_frame._pdf_olustur_teklif(self.teklif_id, "fatura")

    def _pdf_sevk(self):
        if self.app and hasattr(self.app, "teklif_frame"):
            self.app.teklif_frame._pdf_olustur_teklif(self.teklif_id, "sevk")

    def _sevk_yazdir(self):
        if self.app and hasattr(self.app, "teklif_frame"):
            self.app.teklif_frame.sevk_kagidi_yazdir_teklif(self.teklif_id, parent=self)


class TeklifSatisaDonusturDialog(tk.Toplevel):
    """Bir teklifi tamamen veya kısmen satışa dönüştürür."""
    def __init__(self, parent, db, teklif_id, app):
        super().__init__(parent)
        self.db = db
        self.teklif_id = teklif_id
        self.app = app
        self.title("Teklifi Satışa Dönüştür")
        self.geometry("950x600")
        self.transient(parent.winfo_toplevel())
        self.grab_set()

        t = db.fetch_one("""SELECT t.belge_no, t.musteri_id, t.satis_tipi, t.durum,
            m.unvan FROM teklif t LEFT JOIN musteri m ON m.id=t.musteri_id WHERE t.id=%s""",
            (teklif_id,))
        if not t:
            self.destroy()
            return
        belge, musteri_id, tip, durum, unvan = t
        self.musteri_id = musteri_id
        self.tip = tip

        if durum in ("Reddedildi", "Süresi Doldu"):
            if not messagebox.askyesno("Uyarı",
                f"Bu teklif '{durum}' durumda. Yine de satışa dönüştürülsün mü?",
                parent=self):
                self.destroy()
                return

        ust = ttk.LabelFrame(self, text="Teklif Bilgileri", padding=10)
        ust.pack(side="top", fill="x", padx=10, pady=5)
        ttk.Label(ust, text=f"Belge: {belge}", font=("Arial", 10, "bold")).pack(side="left", padx=10)
        ttk.Label(ust, text=f"Müşteri: {unvan}").pack(side="left", padx=10)
        ttk.Label(ust, text=f"Tip: {tip}").pack(side="left", padx=10)

        bilgi = ttk.Label(self,
            text="Aşağıdaki tabloda her kalemin onaylanan miktarını girin.\n"
                 "0 yazarsanız o kalem satışa dahil edilmez.\nBoş bırakırsanız tüm miktarı satışa çevrilir.",
            foreground="darkblue", padding=10)
        bilgi.pack(side="top", fill="x")

        # ALT BUTONLARI ÖNCE PACK ET (side=bottom) - tablo büyüse bile sabit altta
        btn = ttk.Frame(self, padding=10)
        btn.pack(side="bottom", fill="x")
        ttk.Button(btn, text="✅ Tüm Kalemleri Onayla (Tam Dönüşüm)",
                   command=self._hepsini_onayla).pack(side="left", padx=5)
        ttk.Button(btn, text="❌ Hiçbirini Onaylama",
                   command=self._hicbirini_onayla).pack(side="left", padx=5)
        ttk.Button(btn, text="✓ SATIŞA DÖNÜŞTÜR",
                   command=self._satisa_cevir, width=25).pack(side="right", padx=5)
        ttk.Button(btn, text="İptal",
                   command=self.destroy).pack(side="right", padx=5)
        ttk.Separator(self, orient="horizontal").pack(side="bottom", fill="x")

        kalem_frame = ttk.LabelFrame(self,
            text="Kalemler — Çift tıkla onaylanan miktarı düzenle", padding=5)
        kalem_frame.pack(side="top", fill="both", expand=True, padx=10, pady=5)

        cols = ("no", "kod", "ad", "miktar", "fiyat", "tutar", "onaylanan", "donusum")
        self.tree = ttk.Treeview(kalem_frame, columns=cols, show="headings", height=12)
        for c, t_ad, w, a in [
            ("no", "#", 35, "center"), ("kod", "Kod", 80, "w"),
            ("ad", "Ürün", 280, "w"), ("miktar", "Teklif Miktar", 100, "e"),
            ("fiyat", "Fiyat", 90, "e"), ("tutar", "Tutar", 100, "e"),
            ("onaylanan", "Onaylanan", 100, "e"),
            ("donusum", "Durum", 110, "center"),
        ]:
            self.tree.heading(c, text=t_ad)
            self.tree.column(c, width=w, anchor=a)
        self.tree.pack(fill="both", expand=True, side="left")
        sb = ttk.Scrollbar(kalem_frame, orient="vertical", command=self.tree.yview)
        sb.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.tag_configure("donusen", background="#C8E6C9", foreground="#666")
        self.tree.bind("<Double-1>", self._miktar_duzenle)

        self.kalem_data = {}  # tk_id -> {kod, ad, miktar, fiyat, onaylanan, donusturuldu, urun_id}

        rows = db.fetch_all("""SELECT tk.id, tk.urun_id, st.urun_kodu, st.urun_adi,
            tk.miktar, tk.birim, tk.adet_miktar, tk.kg_miktar, tk.birim_fiyat, tk.tutar, tk.donusturuldu
            FROM teklif_kalem tk LEFT JOIN stok st ON st.id=tk.urun_id
            WHERE tk.teklif_id=%s ORDER BY tk.id""", (teklif_id,))
        for i, r in enumerate(rows, 1):
            tk_id, urun_id, kod, ad, miktar, birim, adet_miktar, kg_miktar, fiyat, tutar, donusen = r
            self.kalem_data[str(tk_id)] = {
                "urun_id": urun_id, "kod": kod, "ad": ad,
                "miktar": miktar, "birim": birim, "fiyat": fiyat, "tutar": tutar,
                "adet_miktar": adet_miktar or 0, "kg_miktar": kg_miktar or 0,
                "onaylanan": miktar if not donusen else 0,
                "donusturuldu": donusen
            }
            tag = "donusen" if donusen else ""
            don_str = "✓ Çevrildi" if donusen else "-"
            self.tree.insert("", "end", iid=str(tk_id), values=(
                i, kod or "-", ad or "-", fmt(miktar),
                fmt(fiyat or 0), fmt(tutar or 0),
                fmt(miktar) if not donusen else "0",
                don_str
            ), tags=(tag,))

    def _miktar_duzenle(self, event=None):
        sel = self.tree.selection()
        if not sel:
            return
        tk_id = sel[0]
        data = self.kalem_data.get(tk_id)
        if not data or data["donusturuldu"]:
            messagebox.showinfo("Bilgi", "Bu kalem zaten dönüştürülmüş.", parent=self)
            return

        dlg = tk.Toplevel(self)
        dlg.title("Onaylanan Miktar")
        dlg.geometry("380x180")
        dlg.transient(self)
        dlg.grab_set()
        ttk.Label(dlg, text=f"{data['kod']} - {data['ad']}",
                  font=("Arial", 10, "bold")).pack(pady=8, padx=10)
        ttk.Label(dlg, text=f"Teklif miktarı: {fmt(data['miktar'])} {data['birim']}").pack()
        ttk.Label(dlg, text="Onaylanan miktar:").pack(pady=(10, 3))
        e = ttk.Entry(dlg, width=15, font=("Arial", 11))
        e.pack()
        e.insert(0, fmt(data["onaylanan"]))
        e.focus_set()
        e.select_range(0, "end")

        def kaydet():
            try:
                yeni = parse_num(e.get())
                if yeni < 0:
                    raise ValueError
                if yeni > data["miktar"]:
                    if not messagebox.askyesno("Uyarı",
                        f"Onaylanan ({fmt(yeni)}) teklif miktarından ({fmt(data['miktar'])}) büyük.\nDevam?",
                        parent=dlg):
                        return
                data["onaylanan"] = yeni
                self._tree_yenile(tk_id)
                dlg.destroy()
            except Exception:
                messagebox.showwarning("Hata", "Geçersiz miktar.", parent=dlg)
        ttk.Button(dlg, text="Kaydet", command=kaydet).pack(pady=10)
        e.bind("<Return>", lambda ev: kaydet())

    def _tree_yenile(self, tk_id):
        data = self.kalem_data[tk_id]
        v = self.tree.item(tk_id, "values")
        new_v = list(v)
        new_v[6] = fmt(data["onaylanan"])
        if data["donusturuldu"]:
            pass
        elif data["onaylanan"] >= data["miktar"]:
            new_v[7] = "→ Tam"
        elif data["onaylanan"] > 0:
            new_v[7] = f"→ Kısmi {fmt(data['onaylanan'])}"
        else:
            new_v[7] = "Atlanır"
        self.tree.item(tk_id, values=new_v)

    def _hepsini_onayla(self):
        for tk_id, data in self.kalem_data.items():
            if not data["donusturuldu"]:
                data["onaylanan"] = data["miktar"]
                self._tree_yenile(tk_id)

    def _hicbirini_onayla(self):
        for tk_id, data in self.kalem_data.items():
            if not data["donusturuldu"]:
                data["onaylanan"] = 0
                self._tree_yenile(tk_id)

    def _satisa_cevir(self):
        # Kalemleri filtrele
        cevirilecekler = [(tk_id, d) for tk_id, d in self.kalem_data.items()
                          if not d["donusturuldu"] and d["onaylanan"] > 0]
        if not cevirilecekler:
            messagebox.showwarning("Uyarı", "Hiçbir kalem onaylanmadı (miktar 0).",
                                   parent=self)
            return

        # Stok kontrolü
        eksikler = []
        for tk_id, d in cevirilecekler:
            stok = self.db.fetch_one("SELECT miktar, rezerv FROM stok WHERE id=%s",
                                       (d["urun_id"],))
            if stok:
                satilabilir = (stok[0] or 0) - (stok[1] or 0)
                stok_miktar = oranli_stok_miktari(
                    d["onaylanan"], d["miktar"], d.get("adet_miktar", 0))
                if stok_miktar > satilabilir:
                    eksikler.append(f"{d['kod']}: gerekli {fmt(stok_miktar)}, satılabilir {fmt(satilabilir)}")
        if eksikler:
            if not messagebox.askyesno("Stok Yetersiz",
                "Bazı ürünlerde stok yetersiz:\n\n" + "\n".join(eksikler[:10]) +
                "\n\nYine de devam etmek istiyor musunuz? (Stok eksiye düşebilir)",
                parent=self):
                return

        # Sevkiyat tarihi sor
        sevk_bilgi = SevkTarihDialog(self).goster()
        if sevk_bilgi is None:
            return

        # Satış oluştur
        ara = sum(oranli_kg_miktari(d["onaylanan"], d["miktar"], d.get("kg_miktar", 0)) * d["fiyat"]
                  if d.get("kg_miktar", 0) else d["onaylanan"] * d["fiyat"]
                  for _, d in cevirilecekler)
        kdv, tev, genel, odenecek, _ = hesapla_kdv_tevkifat(ara, self.tip, self.db)
        tarih_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        belge_no = islem_belge_no_uret(
            self.db, "ISL", getattr(self.app, "current_user", None), "satis")

        # TRANSACTION: teklif → satış dönüşümü atomik
        try:
            with self.db.transaction():
                cur = self.db.execute("""INSERT INTO satis (belge_no, tarih, musteri_id, satis_tipi,
                    ara_toplam, kdv_tutari, tevkifat_tutari, genel_toplam, odenecek, kaynak, notlar)
                    VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s) RETURNING id""",
                    (belge_no, tarih_str, self.musteri_id, self.tip, ara, kdv, tev, genel, odenecek,
                     "Manuel", f"Teklif dönüşümü"))
                satis_id = cur.fetchone()[0]

                for tk_id, d in cevirilecekler:
                    kg_miktar = oranli_kg_miktari(d["onaylanan"], d["miktar"], d.get("kg_miktar", 0))
                    tutar = (kg_miktar if d.get("kg_miktar", 0) else d["onaylanan"]) * d["fiyat"]
                    stok_miktar = oranli_stok_miktari(
                        d["onaylanan"], d["miktar"], d.get("adet_miktar", 0))
                    cur2 = self.db.execute("""INSERT INTO satis_kalem (satis_id, urun_id, miktar,
                        birim, adet_miktar, kg_miktar, birim_fiyat, tutar) VALUES (%s,%s,%s,%s,%s,%s,%s,%s) RETURNING id""",
                        (satis_id, d["urun_id"], d["onaylanan"], d["birim"] or "AD",
                         stok_miktar if d.get("adet_miktar", 0) else 0,
                         kg_miktar if d.get("kg_miktar", 0) else 0, d["fiyat"], tutar))
                    sk_id = cur2.fetchone()[0]
                    # Sevk ve stok hareketi
                    if sevk_bilgi["mod"] == "bugun":
                        self.db.execute("UPDATE stok SET miktar = miktar - %s WHERE id=%s",
                                        (stok_miktar, d["urun_id"]))
                        self.db.execute("""UPDATE satis_kalem SET sevk_durumu='Tamamlandı',
                            sevk_edilen=%s, sevk_tarihi=%s WHERE id=%s""",
                            (d["onaylanan"], date.today().isoformat(), sk_id))
                        stok_hareket_kaydet(self.db, d["urun_id"], self.musteri_id, belge_no, "",
                            f"{self.tip} satış (teklif)", 0, stok_miktar, d["fiyat"],
                            tarih_str, kg_miktar if d.get("kg_miktar", 0) else 0, "Satış")
                    else:
                        self.db.execute("UPDATE stok SET rezerv = rezerv + %s WHERE id=%s",
                                        (stok_miktar, d["urun_id"]))
                    # Teklif kaleminde işaretle
                    self.db.execute("""UPDATE teklif_kalem SET donusturuldu=1, satis_kalem_id=%s
                        WHERE id=%s""", (sk_id, int(tk_id)))

                # Sevkiyat
                if sevk_bilgi["mod"] == "bugun":
                    self.db.execute("""INSERT INTO sevkiyat (satis_id, planlanan_tarih, gerceklesen_tarih,
                        durum, notlar) VALUES (%s,%s,%s,%s,%s)""",
                        (satis_id, date.today().isoformat(), date.today().isoformat(),
                         "Tamamlandı", sevk_bilgi.get("not", "")))
                else:
                    self.db.execute("""INSERT INTO sevkiyat (satis_id, planlanan_tarih, durum, notlar)
                        VALUES (%s,%s,%s,%s)""",
                        (satis_id, sevk_bilgi.get("tarih"), "Beklemede", sevk_bilgi.get("not", "")))

                # Cari hareket
                if odenecek > 0:
                    self.db.execute("""INSERT INTO cari_hareket (tarih, musteri_id, evrak_no,
                        aciklama, borc, tip) VALUES (%s,%s,%s,%s,%s,%s)""",
                        (tarih_str, self.musteri_id, belge_no, f"{self.tip} satış (teklif)",
                         odenecek, "Satış"))

                # Teklif durumunu güncelle
                toplam_kalem = self.db.fetch_one("SELECT COUNT(*) FROM teklif_kalem WHERE teklif_id=%s",
                                                   (self.teklif_id,))[0]
                donusen_kalem = self.db.fetch_one("""SELECT COUNT(*) FROM teklif_kalem
                    WHERE teklif_id=%s AND donusturuldu=1""", (self.teklif_id,))[0]
                if donusen_kalem >= toplam_kalem:
                    yeni_durum = "Onaylandı"
                else:
                    yeni_durum = "Kısmi Onay"
                self.db.execute("UPDATE teklif SET durum=%s WHERE id=%s",
                                (yeni_durum, self.teklif_id))
        except Exception as ex:
            messagebox.showerror("Dönüşüm Hatası",
                f"Teklif → Satış dönüşümü başarısız, tüm işlemler geri alındı.\n\nHata: {ex}\n\n"
                f"Veriler güvende, teklif aynen duruyor.",
                parent=self)
            return

        messagebox.showinfo("Başarılı",
            f"Teklif satışa dönüştürüldü!\n\n"
            f"Satış Belge No: {belge_no}\n"
            f"Onaylanan kalem: {len(cevirilecekler)}\n"
            f"Toplam: {fmt(odenecek)} TL\n"
            f"Teklif durumu: {yeni_durum}",
            parent=self)
        self.app.refresh_all()
        self.destroy()


# =====================================================
# AYARLAR
# =====================================================
class AyarlarFrame(ttk.Frame):
    def __init__(self, parent, db, app):
        super().__init__(parent)
        self.db = db
        self.app = app
        self.create_widgets()
        self.yukle()

    def create_widgets(self):
        # Tum icerik kaydirilabilir bir frame icinde - kucuk ekranlarda alt
        # kisimlar gizli kalmasin
        self._scroll = ScrollableFrame(self)
        self._scroll.pack(fill="both", expand=True)
        host = self._scroll.interior  # widget'larin parent'i

        f1 = ttk.LabelFrame(host, text="Fiyatlandırma Ayarları", padding=15)
        f1.pack(fill="x", padx=10, pady=5)

        ttk.Label(f1, text="KDV Oranı (0-1):").grid(row=0, column=0, sticky="w", padx=5, pady=5)
        self.e_kdv = ttk.Entry(f1, width=15)
        self.e_kdv.grid(row=0, column=1, padx=5, pady=5, sticky="w")
        ttk.Label(f1, text="(örn: 0.20 = %20)", foreground="gray").grid(row=0, column=2, sticky="w")

        ttk.Label(f1, text="Tevkifat Eşiği (KDV dahil):").grid(row=1, column=0, sticky="w", padx=5, pady=5)
        self.e_esik = ttk.Entry(f1, width=15)
        self.e_esik.grid(row=1, column=1, padx=5, pady=5, sticky="w")
        ttk.Label(f1, text="TL — bu tutarı aşan faturalı satışlarda tevkifat",
                  foreground="gray").grid(row=1, column=2, sticky="w")

        ttk.Label(f1, text="Tevkifat Oranı:").grid(row=2, column=0, sticky="w", padx=5, pady=5)
        f_tev = ttk.Frame(f1)
        f_tev.grid(row=2, column=1, columnspan=2, sticky="w", padx=5, pady=5)
        self.e_tev_pay = ttk.Entry(f_tev, width=5)
        self.e_tev_pay.pack(side="left")
        ttk.Label(f_tev, text=" / ").pack(side="left")
        self.e_tev_payda = ttk.Entry(f_tev, width=5)
        self.e_tev_payda.pack(side="left")
        ttk.Label(f_tev, text="  (KDV'nin oranı)", foreground="gray").pack(side="left")

        ttk.Label(f1, text="6m Çarpanı:").grid(row=3, column=0, sticky="w", padx=5, pady=5)
        self.e_6m = ttk.Entry(f1, width=15)
        self.e_6m.grid(row=3, column=1, padx=5, pady=5, sticky="w")
        ttk.Label(f1, text="(varsayılan: 6)", foreground="gray").grid(row=3, column=2, sticky="w")

        ttk.Label(f1, text="Faturasız Kâr Çarpanı:").grid(row=4, column=0, sticky="w", padx=5, pady=5)
        self.e_bolme = ttk.Entry(f1, width=15)
        self.e_bolme.grid(row=4, column=1, padx=5, pady=5, sticky="w")
        ttk.Label(f1, text="(varsayılan: 1.10 — fiyat ×1.10, yani +%10)", foreground="gray").grid(row=4, column=2, sticky="w")

        f2 = ttk.LabelFrame(host, text="Firma Bilgileri (PDF Çıktısında Görünür)", padding=15)
        f2.pack(fill="x", padx=10, pady=5)
        ttk.Label(f2, text="Ünvan:").grid(row=0, column=0, sticky="w", padx=5, pady=4)
        self.e_unvan = ttk.Entry(f2, width=60)
        self.e_unvan.grid(row=0, column=1, columnspan=2, padx=5, pady=4, sticky="we")
        ttk.Label(f2, text="Telefon:").grid(row=1, column=0, sticky="w", padx=5, pady=4)
        self.e_tel = ttk.Entry(f2, width=30)
        self.e_tel.grid(row=1, column=1, padx=5, pady=4, sticky="w")
        ttk.Label(f2, text="E-posta:").grid(row=1, column=2, sticky="w", padx=5)
        self.e_email = ttk.Entry(f2, width=30)
        self.e_email.grid(row=1, column=3, padx=5, pady=4, sticky="w")
        ttk.Label(f2, text="Adres:").grid(row=2, column=0, sticky="w", padx=5, pady=4)
        self.e_adres = ttk.Entry(f2, width=80)
        self.e_adres.grid(row=2, column=1, columnspan=3, padx=5, pady=4, sticky="we")
        ttk.Label(f2, text="IBAN:").grid(row=3, column=0, sticky="w", padx=5, pady=4)
        self.e_iban = ttk.Entry(f2, width=40)
        self.e_iban.grid(row=3, column=1, padx=5, pady=4, sticky="w")
        ttk.Label(f2, text="Banka:").grid(row=3, column=2, sticky="w", padx=5)
        self.e_banka = ttk.Entry(f2, width=25)
        self.e_banka.grid(row=3, column=3, padx=5, pady=4, sticky="w")

        # _content_host'u sakla - alt fonksiyonlar (kategori/kullanici panel) buraya ekleyecek
        self._content_host = host

        self.create_kategori_panel()

        self.kullanici_selected_id = None
        if self.app.current_user.get("rol") == "admin":
            self.create_kullanici_panel()

        btn = ttk.Frame(host)
        btn.pack(fill="x", padx=10, pady=10)
        ttk.Button(btn, text="Tüm Ayarları Kaydet", command=self.kaydet, width=25).pack(side="left", padx=3)
        ttk.Button(btn, text="Varsayılana Dön", command=self.varsayilan).pack(side="left", padx=3)

        # Bakım panel - eski ETA verilerini temizleme
        bakim = ttk.LabelFrame(host, text="🔧 Bakım Araçları", padding=10)
        bakim.pack(fill="x", padx=10, pady=5)
        ttk.Label(bakim,
            text="ℹ ETA içe aktarımı yeni sürümde para yazmadan sadece bilgi olarak kaydeder.\n"
                 "Eski sürümde eklenmiş parasal ETA satış kayıtları varsa buradan temizleyebilirsiniz.",
            foreground="darkblue").pack(anchor="w", pady=3)
        b_btn = ttk.Frame(bakim)
        b_btn.pack(fill="x", pady=5)
        ttk.Button(b_btn,
            text="🧹 Eski ETA Cari Hareketlerini Temizle/Düzelt",
            command=self.eski_eta_temizle,
            width=45).pack(side="left", padx=3)

    def create_kategori_panel(self):
        host = getattr(self, "_content_host", self)
        fkat = ttk.LabelFrame(host, text="Kategori Yönetimi", padding=10)
        fkat.pack(fill="x", padx=10, pady=5)
        fkat.columnconfigure(2, weight=1)

        ttk.Label(fkat, text="Yeni kategori:").grid(row=0, column=0, sticky="w", padx=5, pady=4)
        self.e_yeni_kategori = ttk.Entry(fkat, width=30)
        self.e_yeni_kategori.grid(row=0, column=1, sticky="w", padx=5, pady=4)
        ttk.Button(fkat, text="Kategori Ekle", command=self.kategori_ekle_ayar).grid(
            row=0, column=2, sticky="w", padx=5, pady=4)
        ttk.Button(fkat, text="Seçiliyi Düzenle", command=self.kategori_duzenle_ayar).grid(
            row=0, column=3, sticky="w", padx=5, pady=4)
        ttk.Button(fkat, text="Seçiliyi Sil", command=self.kategori_sil_ayar).grid(
            row=0, column=4, sticky="w", padx=5, pady=4)
        ttk.Label(fkat,
                  text="Excel'de eşleşmeyen yeni kategoriler de bu listeye otomatik eklenir.",
                  foreground="gray").grid(row=1, column=0, columnspan=5, sticky="w", padx=5)

        self.tree_kategori = ttk.Treeview(fkat, columns=("kategori",), show="headings", height=5)
        self.tree_kategori.heading("kategori", text="Mevcut Kategoriler")
        self.tree_kategori.column("kategori", width=260, anchor="w")
        self.tree_kategori.grid(row=2, column=0, columnspan=5, sticky="we", padx=5, pady=(6, 2))
        self.tree_kategori.bind("<<TreeviewSelect>>", self.kategori_sec)
        self.tree_kategori.bind("<Double-Button-1>", self.kategori_sec)
        self.e_yeni_kategori.bind("<Return>", lambda e: self.kategori_ekle_ayar())
        self.kategori_listesi_yukle()

    def kategori_secili_ad(self):
        if not hasattr(self, "tree_kategori"):
            return ""
        sel = self.tree_kategori.selection()
        if not sel:
            return ""
        vals = self.tree_kategori.item(sel[0]).get("values", [])
        return str(vals[0] or "").strip() if vals else ""

    def kategori_sec(self, event=None):
        secili = self.kategori_secili_ad()
        if not secili:
            return
        self.e_yeni_kategori.delete(0, tk.END)
        self.e_yeni_kategori.insert(0, secili)

    def kategori_listesi_yukle(self):
        if not hasattr(self, "tree_kategori"):
            return
        for r in self.tree_kategori.get_children():
            self.tree_kategori.delete(r)
        for kategori in KATEGORILER:
            self.tree_kategori.insert("", "end", values=(kategori,))

    def kategori_ekle_ayar(self):
        yeni = self.e_yeni_kategori.get().strip()
        if not yeni:
            messagebox.showwarning("Uyarı", "Kategori adı boş olamaz.")
            return
        mevcut = kategori_bul(yeni)
        sonuc = kategori_ekle(yeni, self.db)
        self.e_yeni_kategori.delete(0, tk.END)
        self.kategori_listesi_yukle()
        try:
            self.app.refresh_all()
        except Exception:
            pass
        if mevcut:
            messagebox.showinfo("Bilgi", f"Bu kategori zaten var:\n{sonuc}")
        else:
            messagebox.showinfo("Başarılı", f"Kategori eklendi:\n{sonuc}")

    def kategori_duzenle_ayar(self):
        eski = self.kategori_secili_ad()
        yeni = kategori_temizle(self.e_yeni_kategori.get())
        if not eski:
            messagebox.showwarning("Uyarı", "Düzenlemek için listeden kategori seçin.")
            return
        if not yeni:
            messagebox.showwarning("Uyarı", "Kategori adı boş olamaz.")
            return
        if kategori_anahtar(eski) == kategori_anahtar(yeni):
            return
        mevcut = kategori_bul(yeni)
        if mevcut:
            messagebox.showwarning("Uyarı", f"Bu kategori zaten var:\n{mevcut}")
            return
        try:
            idx = next(
                i for i, k in enumerate(KATEGORILER)
                if kategori_anahtar(k) == kategori_anahtar(eski)
            )
        except StopIteration:
            messagebox.showerror("Hata", "Seçili kategori listede bulunamadı.")
            return
        if not messagebox.askyesno(
            "Kategori Düzenle",
            f"'{eski}' kategorisi '{yeni}' olarak değiştirilsin mi?\n\n"
            "Bu kategorideki stok kartları da yeni kategoriye taşınacak."):
            return
        try:
            placeholders, degerler = kategori_in_sorgu(self.db, eski)
            self.db.execute(
                f"UPDATE stok SET kategori=%s WHERE kategori IN ({placeholders})",
                tuple([yeni] + degerler))
            KATEGORILER[idx] = yeni
            kategorileri_kaydet(self.db)
            self.kategori_listesi_yukle()
            self.e_yeni_kategori.delete(0, tk.END)
            self.app.refresh_all()
            messagebox.showinfo("Başarılı", "Kategori düzenlendi.")
        except Exception as ex:
            messagebox.showerror("Hata", f"Kategori düzenlenemedi:\n{ex}")

    def kategori_sil_ayar(self):
        secili = self.kategori_secili_ad()
        if not secili:
            messagebox.showwarning("Uyarı", "Silmek için listeden kategori seçin.")
            return
        if len(KATEGORILER) <= 1:
            messagebox.showwarning("Uyarı", "Son kategori silinemez.")
            return
        try:
            placeholders, degerler = kategori_in_sorgu(self.db, secili)
            row = self.db.fetch_one(
                f"SELECT COUNT(*) FROM stok WHERE kategori IN ({placeholders})",
                tuple(degerler))
            say = row[0] if row else 0
        except Exception:
            placeholders, degerler, say = "%s", [secili], 0

        hedef = None
        if say:
            alternatifler = [
                k for k in KATEGORILER
                if kategori_anahtar(k) != kategori_anahtar(secili)
            ]
            if not alternatifler:
                messagebox.showwarning("Uyarı", "Bu kategori kullanılıyor ve taşınacak başka kategori yok.")
                return
            hedef_giris = simpledialog.askstring(
                "Kategori Taşı",
                f"'{secili}' kategorisi {say} stok kartında kullanılıyor.\n\n"
                "Silmeden önce bu stoklar hangi kategoriye taşınsın?",
                initialvalue=alternatifler[0],
                parent=self)
            if not hedef_giris:
                return
            hedef = kategori_bul(hedef_giris)
            if not hedef or kategori_anahtar(hedef) == kategori_anahtar(secili):
                messagebox.showwarning("Uyarı", "Geçerli bir hedef kategori seçmelisiniz.")
                return
        if not messagebox.askyesno("Kategori Sil", f"'{secili}' kategorisi silinsin mi?"):
            return
        try:
            if hedef and say:
                self.db.execute(
                    f"UPDATE stok SET kategori=%s WHERE kategori IN ({placeholders})",
                    tuple([hedef] + degerler))
            KATEGORILER[:] = [
                k for k in KATEGORILER
                if kategori_anahtar(k) != kategori_anahtar(secili)
            ]
            kategorileri_kaydet(self.db)
            self.kategori_listesi_yukle()
            self.e_yeni_kategori.delete(0, tk.END)
            self.app.refresh_all()
            messagebox.showinfo("Başarılı", "Kategori silindi.")
        except Exception as ex:
            messagebox.showerror("Hata", f"Kategori silinemedi:\n{ex}")

    def create_kullanici_panel(self):
        host = getattr(self, "_content_host", self)
        f3 = ttk.LabelFrame(host, text="Kullanıcı Yönetimi", padding=10)
        f3.pack(fill="x", padx=10, pady=5)
        f3.columnconfigure(5, weight=1)

        ttk.Label(f3, text="Kullanıcı adı:").grid(row=0, column=0, sticky="w", padx=5, pady=4)
        self.e_kul_adi = ttk.Entry(f3, width=22)
        self.e_kul_adi.grid(row=0, column=1, sticky="w", padx=5, pady=4)
        ttk.Label(f3, text="Şifre:").grid(row=0, column=2, sticky="w", padx=5, pady=4)
        self.e_kul_sifre = ttk.Entry(f3, width=20, show="*")
        self.e_kul_sifre.grid(row=0, column=3, sticky="w", padx=5, pady=4)
        ttk.Label(f3, text="Rol:").grid(row=0, column=4, sticky="w", padx=5, pady=4)
        self.cb_kul_rol = ttk.Combobox(f3, values=list(ROLLER.keys()), width=14, state="readonly")
        self.cb_kul_rol.grid(row=0, column=5, sticky="w", padx=5, pady=4)
        self.cb_kul_rol.set("personel")

        self.var_kul_aktif = tk.IntVar(value=1)
        ttk.Checkbutton(f3, text="Aktif", variable=self.var_kul_aktif).grid(
            row=1, column=0, sticky="w", padx=5, pady=4)
        ttk.Button(f3, text="Yeni", command=self.kullanici_temizle).grid(
            row=1, column=1, sticky="w", padx=5, pady=4)
        ttk.Button(f3, text="Kullanıcı Kaydet", command=self.kullanici_kaydet).grid(
            row=1, column=2, sticky="w", padx=5, pady=4)
        ttk.Label(f3, text="Güncellemede şifre boş bırakılırsa mevcut şifre korunur.",
                  foreground="gray").grid(row=1, column=3, columnspan=3, sticky="w", padx=5)

        cols = ("id", "kullanici", "rol", "aktif", "son_giris")
        self.tree_kul = ttk.Treeview(f3, columns=cols, show="headings", height=5)
        for c, t, w, a in [
            ("id", "ID", 45, "center"), ("kullanici", "Kullanıcı", 180, "w"),
            ("rol", "Rol", 120, "w"), ("aktif", "Aktif", 70, "center"),
            ("son_giris", "Son Giriş", 160, "w"),
        ]:
            self.tree_kul.heading(c, text=t)
            self.tree_kul.column(c, width=w, anchor=a)
        self.tree_kul.grid(row=2, column=0, columnspan=6, sticky="we", padx=5, pady=(8, 2))
        self.tree_kul.bind("<<TreeviewSelect>>", self.kullanici_sec)
        self.kullanici_listesi_yukle()

    def yukle(self):
        for e, k in [
            (self.e_kdv, "kdv_orani"), (self.e_esik, "tevkifat_esigi"),
            (self.e_tev_pay, "tevkifat_orani_pay"), (self.e_tev_payda, "tevkifat_orani_payda"),
            (self.e_6m, "alti_metre_carpan"), (self.e_bolme, "faturasiz_kar_carpan"),
            (self.e_unvan, "firma_unvan"), (self.e_tel, "firma_telefon"),
            (self.e_email, "firma_email"), (self.e_adres, "firma_adres"),
            (self.e_iban, "firma_iban"), (self.e_banka, "firma_banka"),
        ]:
            e.delete(0, tk.END)
            e.insert(0, self.db.ayar_al(k, ""))
        if hasattr(self, "tree_kul"):
            self.kullanici_listesi_yukle()
        self.kategori_listesi_yukle()

    def kullanici_temizle(self):
        self.kullanici_selected_id = None
        self.e_kul_adi.delete(0, tk.END)
        self.e_kul_sifre.delete(0, tk.END)
        self.cb_kul_rol.set("personel")
        self.var_kul_aktif.set(1)
        self.e_kul_adi.focus_set()

    def kullanici_listesi_yukle(self):
        for r in self.tree_kul.get_children():
            self.tree_kul.delete(r)
        for row in self.db.kullanici_listele():
            row = (row[0], row[1], row[2], row[4], row[5] if len(row) > 5 else "")
            aktif = "Evet" if row[3] else "Hayır"
            rol = ROLLER.get(row[2], row[2])
            self.tree_kul.insert("", "end", values=(row[0], row[1], rol, aktif, row[4] or ""))

    def kullanici_sec(self, event=None):
        sel = self.tree_kul.selection()
        if not sel:
            return
        v = self.tree_kul.item(sel[0])["values"]
        self.kullanici_selected_id = int(v[0])
        row = self.db.fetch_one("""SELECT id, kullanici_adi, rol, aktif
            FROM kullanicilar WHERE id=%s""", (self.kullanici_selected_id,))
        if not row:
            return
        self.e_kul_adi.delete(0, tk.END)
        self.e_kul_adi.insert(0, row[1])
        self.e_kul_sifre.delete(0, tk.END)
        self.cb_kul_rol.set(row[2] if row[2] in ROLLER else "personel")
        self.var_kul_aktif.set(1 if row[3] else 0)

    def kullanici_kaydet(self):
        kullanici = self.e_kul_adi.get().strip()
        sifre = self.e_kul_sifre.get().strip()
        rol = self.cb_kul_rol.get()
        aktif = self.var_kul_aktif.get()
        if not kullanici:
            messagebox.showwarning("Uyarı", "Kullanıcı adı boş olamaz.")
            return
        if not self.kullanici_selected_id and len(sifre) < 6:
            messagebox.showwarning("Uyarı", "Yeni kullanıcı için şifre en az 6 karakter olmalı.")
            return
        if sifre and len(sifre) < 6:
            messagebox.showwarning("Uyarı", "Şifre en az 6 karakter olmalı.")
            return
        if self.kullanici_selected_id == self.app.current_user.get("id") and not aktif:
            messagebox.showwarning("Uyarı", "Kendi kullanıcınızı pasifleştiremezsiniz.")
            return
        try:
            if self.kullanici_selected_id:
                self.db.kullanici_guncelle(
                    kullanici_id=self.kullanici_selected_id,
                    kullanici_adi=kullanici,
                    rol=rol,
                    aktif=aktif,
                    sifre=sifre or None)
                messagebox.showinfo("Başarılı", "Kullanıcı güncellendi.")
            else:
                self.db.kullanici_ekle(
                    kullanici_adi=kullanici,
                    sifre=sifre,
                    rol=rol,
                    aktif=aktif)
                messagebox.showinfo("Başarılı", "Kullanıcı eklendi.")
            self.kullanici_temizle()
            self.kullanici_listesi_yukle()
        except Exception as ex:
            if veritabani_tekil_hatasi(ex):
                messagebox.showerror("Hata", "Bu kullanıcı adı zaten kullanılıyor.")
            elif any(k in str(ex).lower() for k in (
                "permission denied", "must have createrole", "createrole",
                "alter role", "rol", "yetki"
            )):
                messagebox.showerror(
                    "PostgreSQL Yetki Hatası",
                    "Şifre değiştirmek PostgreSQL rol yönetimi yetkisi gerektirir.\n\n"
                    "ensar_sifre_yetkisi_ver.sql dosyasını postgres/admin "
                    "kullanıcısıyla bir kez çalıştırın; bu dosya mevcut şifreleri "
                    "değiştirmeden ensar kullanıcısına gereken CREATEROLE yetkisini verir.")
            else:
                messagebox.showerror("Hata", f"Kullanıcı kaydı hatası: {ex}")

    def kaydet(self):
        if not self.db.yetki_var("ayarlar_yaz"):
            messagebox.showwarning("Yetkisiz İşlem",
                "Sistem ayarlarını değiştirme yetkisi sadece admin'dedir.")
            return
        try:
            for e, k in [
                (self.e_kdv, "kdv_orani"), (self.e_esik, "tevkifat_esigi"),
                (self.e_tev_pay, "tevkifat_orani_pay"), (self.e_tev_payda, "tevkifat_orani_payda"),
                (self.e_6m, "alti_metre_carpan"), (self.e_bolme, "faturasiz_kar_carpan"),
                (self.e_unvan, "firma_unvan"), (self.e_tel, "firma_telefon"),
                (self.e_email, "firma_email"), (self.e_adres, "firma_adres"),
                (self.e_iban, "firma_iban"), (self.e_banka, "firma_banka"),
            ]:
                self.db.ayar_kaydet(k, e.get().strip())
            messagebox.showinfo("Başarılı", "Ayarlar kaydedildi.")
            self.app.refresh_all()
        except Exception as ex:
            messagebox.showerror("Hata", f"Kayıt hatası: {ex}")

    def varsayilan(self):
        if not self.db.yetki_var("ayarlar_yaz"):
            messagebox.showwarning("Yetkisiz İşlem",
                "Sistem ayarlarını değiştirme yetkisi sadece admin'dedir.")
            return
        if not messagebox.askyesno("Onay", "Tüm fiyatlandırma ayarları varsayılana dönecek. Devam?"):
            return
        for k, v in DEFAULT_AYARLAR.items():
            self.db.ayar_kaydet(k, v)
        self.yukle()

    def eski_eta_temizle(self):
        """Eski ETA cari hareket satırlarını bul, kullanıcıya sor, temizle/düzelt."""
        # Tip='Satış' olan ama satıs.kaynak='ETA' olan kayıtları say
        eski_eta_kayitlar = self.db.fetch_all("""SELECT ch.id, ch.tarih, ch.borc, m.unvan, ch.evrak_no
            FROM cari_hareket ch
            LEFT JOIN musteri m ON m.id=ch.musteri_id
            WHERE ch.tip='Satış' AND ch.evrak_no LIKE 'ETA-%%'""")
        # ya da: aciklama'sında "ETA Faturalı satış" geçen kayıtlar
        eski_eta_kayitlar2 = self.db.fetch_all("""SELECT ch.id, ch.tarih, ch.borc, m.unvan, ch.evrak_no
            FROM cari_hareket ch
            LEFT JOIN musteri m ON m.id=ch.musteri_id
            WHERE ch.tip='Satış' AND ch.aciklama LIKE '%%ETA%%' AND ch.evrak_no NOT LIKE 'ETA-%%'""")

        toplam = len(eski_eta_kayitlar) + len(eski_eta_kayitlar2)
        if toplam == 0:
            messagebox.showinfo("Bilgi",
                "Eski ETA cari hareket kaydı bulunamadı.\nTemizleme gerekmez.")
            return

        toplam_tutar = sum((r[2] or 0) for r in eski_eta_kayitlar + eski_eta_kayitlar2)

        mesaj = (f"Bulunan eski ETA cari hareketleri: {toplam} adet\n"
                 f"Toplam parasal tutar: {fmt(toplam_tutar)} TL\n\n"
                 f"Bu kayıtlar müşteri bakiyelerini etkiliyor.\n"
                 f"ETA zaten kendi cari muhasebesini tutuyor, bu kayıtlar çift girişe sebep oluyor.\n\n"
                 f"İki seçenek var:\n"
                 f"• EVET → Bu kayıtları 'ETA Satış' tipine çevir (bilgi amaçlı, bakiyeyi etkilemez)\n"
                 f"• HAYIR → Tamamen sil (ekstrelerde hiç görünmesin)\n"
                 f"• İPTAL → Geri dön\n\n"
                 f"Hangisini istersiniz?")

        secim = messagebox.askyesnocancel("Eski ETA Temizliği", mesaj)
        if secim is None:
            return

        if secim:
            # ETA Satış'a çevir, borç/alacak=0 yap
            for kayitlar in (eski_eta_kayitlar, eski_eta_kayitlar2):
                for r in kayitlar:
                    self.db.execute("""UPDATE cari_hareket
                        SET tip='ETA Satış', borc=0, alacak=0,
                            aciklama=COALESCE(aciklama, '') || ' [ETA bakiyesiz]'
                        WHERE id=%s""", (r[0],))
            messagebox.showinfo("Başarılı",
                f"{toplam} kayıt 'ETA Satış' tipine çevrildi.\n"
                f"Cari bakiyeleri yeniden hesaplandı.")
        else:
            # Sil
            if not messagebox.askyesno("Son Onay",
                f"{toplam} kayıt KALICI olarak SİLİNECEK.\n"
                f"Devam edilsin mi?"):
                return
            for kayitlar in (eski_eta_kayitlar, eski_eta_kayitlar2):
                for r in kayitlar:
                    self.db.execute("DELETE FROM cari_hareket WHERE id=%s", (r[0],))
            messagebox.showinfo("Başarılı",
                f"{toplam} eski ETA kaydı silindi.")

        try:
            self.app.refresh_all()
        except Exception:
            pass


# =====================================================
# ETA İÇE AKTARIM MODÜLÜ (prin0870.xls)
# =====================================================
class ETAImportFrame(ttk.Frame):
    def __init__(self, parent, db, app):
        super().__init__(parent)
        self.db = db
        self.app = app
        self.parsed_data = None  # Ayrıştırılmış veri
        self.preview_rows = []   # Önizleme satırları
        self.eta_sirala = (None, False)
        self.eta_kolon_basliklari = {}
        self.create_widgets()

    def create_widgets(self):
        # Üst kontrol paneli
        ust = ttk.LabelFrame(self, text="ETA Stok Ekstre İçe Aktarımı (prin0870.xls)", padding=10)
        ust.pack(fill="x", padx=10, pady=5)

        ttk.Label(ust, text="ETA dosyası:", font=("Arial", 10)).grid(row=0, column=0, sticky="w", padx=5, pady=5)
        self.lbl_dosya = ttk.Label(ust, text="(seçilmedi)", foreground="gray", width=60, anchor="w")
        self.lbl_dosya.grid(row=0, column=1, padx=5, pady=5, sticky="w")

        ttk.Button(ust, text="📂 Dosya Seç ve Ayrıştır",
                   command=self.dosya_sec).grid(row=0, column=2, padx=5)

        bilgi = ttk.Label(ust, text=(
            "ℹ Bu modül ETA'dan alınan stok ekstre raporunu (prin0870.xls) okur.\n"
            "  Her ürün ve hareket otomatik ayrıştırılır, KG miktarlar adete çevrilir.\n"
            "  Önizleme tablosunu inceleyip onayladıktan sonra stok düşürülür."),
            foreground="darkblue", justify="left")
        bilgi.grid(row=1, column=0, columnspan=3, sticky="w", padx=5, pady=5)

        # Özet bilgisi
        self.lbl_ozet = ttk.Label(self, text="", foreground="darkgreen",
                                    font=("Arial", 10, "bold"))
        self.lbl_ozet.pack(fill="x", padx=10, pady=3)

        # Filtreleme
        filtre = ttk.Frame(self)
        filtre.pack(fill="x", padx=10, pady=3)
        ttk.Label(filtre, text="Göster:").pack(side="left", padx=5)
        self.cb_filtre = ttk.Combobox(filtre, values=["Hepsi", "🟢 Kesin", "🟡 Orta",
                                       "🎨 Ürün seçilecek", "🔴 Şüpheli/Eşleşmeyen"],
                                       width=22, state="readonly")
        self.cb_filtre.pack(side="left", padx=5)
        self.cb_filtre.set("Hepsi")
        self.cb_filtre.bind("<<ComboboxSelected>>", lambda e: self.refresh_preview())

        # Önizleme tablosu
        prev = ttk.LabelFrame(self,
            text="Önizleme — İlk sütundaki ✓ kutusuna tıkla: dahil et/çıkar · Çift tıkla: detay düzenle",
            padding=5)
        prev.pack(fill="both", expand=True, padx=10, pady=5)

        # Toplu seçim çubuğu
        ust = ttk.Frame(prev)
        ust.pack(fill="x", padx=4, pady=(2, 4))
        ttk.Button(ust, text="☑ Tümünü Seç",
                   command=lambda: self._toplu_secim(True)).pack(side="left", padx=2)
        ttk.Button(ust, text="☐ Hiçbirini Seçme",
                   command=lambda: self._toplu_secim(False)).pack(side="left", padx=2)
        ttk.Button(ust, text="↻ Görünenleri Ters Çevir",
                   command=self._secimi_ters_cevir).pack(side="left", padx=2)
        self.lbl_secim_say = ttk.Label(ust, text="", foreground=UI["primary_dark"],
                                         font=("Segoe UI Semibold", 9))
        self.lbl_secim_say.pack(side="right", padx=8)

        cols = ("sec", "durum", "tarih", "stok_kod", "urun", "cari_kod", "musteri",
                "kg_miktar", "adet_min", "adet_max", "adet_sec", "fiyat", "tutar", "fis")
        self.tree = ttk.Treeview(prev, columns=cols, show="headings", height=18)
        for c, t, w, a in [
            ("sec", "✓", 36, "center"),
            ("durum", "Durum", 70, "center"),
            ("tarih", "Tarih", 90, "w"),
            ("stok_kod", "Stok Kod", 100, "w"),
            ("urun", "Ürün", 200, "w"),
            ("cari_kod", "Cari Kod", 90, "w"),
            ("musteri", "Müşteri", 200, "w"),
            ("kg_miktar", "ETA Miktar", 80, "e"),
            ("adet_min", "Min Adet", 70, "e"),
            ("adet_max", "Max Adet", 70, "e"),
            ("adet_sec", "Seçilen", 70, "e"),
            ("fiyat", "Fiyat", 80, "e"),
            ("tutar", "Tutar", 110, "e"),
            ("fis", "SF No", 90, "w"),
        ]:
            self.eta_kolon_basliklari[c] = t
            self.tree.heading(c, text=t, command=lambda col=c: self.eta_sirala_degistir(col))
            self.tree.column(c, width=w, anchor=a)
        self.tree.pack(fill="both", expand=True, side="left")
        sb = ttk.Scrollbar(prev, orient="vertical", command=self.tree.yview)
        sb.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.tag_configure("kesin", background="#C8E6C9")
        self.tree.tag_configure("orta", background="#FFF9C4")
        self.tree.tag_configure("supheli", background="#FFCCBC")
        self.tree.tag_configure("hata_urun", background="#FFCDD2")
        self.tree.tag_configure("hata_cari", background="#F8BBD0")
        self.tree.tag_configure("ad_birim", background="#E1F5FE")
        self.tree.tag_configure("yeni_stok", background="#D1C4E9")
        self.tree.tag_configure("alt_secim", background="#EDE9FE", foreground="#4C1D95")
        # Seçili olmayan satırı görsel olarak soluklaştır
        self.tree.tag_configure("secilmedi", background="#F1F5F9", foreground="#94A3B8")
        # Tek tık: secili kolonundaysa toggle, değilse normal seçim
        self.tree.bind("<Button-1>", self._on_tree_click, add="+")
        self.tree.bind("<Double-1>", self.satir_duzenle)
        # Space tuşu da toggle yapsın (klavyeden hızlı)
        self.tree.bind("<space>", self._space_toggle)

        # Aksiyon butonları
        btn = ttk.Frame(self)
        btn.pack(fill="x", padx=10, pady=10)
        ttk.Button(btn, text="✓✓ Onayla ve Tüm Hareketleri Uygula",
                   command=self.uygula, width=35).pack(side="left", padx=3)
        ttk.Button(btn, text="🗑 Önizlemeyi Temizle",
                   command=self.temizle).pack(side="left", padx=3)

    def dosya_sec(self):
        path = filedialog.askopenfilename(
            title="ETA Dosyası Seçin",
            filetypes=[("Excel", "*.xlsx *.xls")])
        if not path:
            return
        self.lbl_dosya.config(text=os.path.basename(path), foreground="black")
        self.dosya_yolu = path
        try:
            self.parsed_data = self.parse_eta(path)
        except Exception as e:
            uzanti = os.path.splitext(path)[1].lower()
            if uzanti == ".xls":
                ek_not = (
                    "\n\nNot: .xls formatı doğrudan okunamayabilir.\n"
                    "ETA'dan dosyayı .xlsx olarak kaydetmeyi deneyin\n"
                    "(Excel'de Aç → Farklı Kaydet → .xlsx)."
                )
            else:
                ek_not = (
                    "\n\nBu dosya .xlsx görünüyor. Hata uzantıdan değil, dosya içindeki ETA stok ekstre formatından kaynaklanıyor olabilir."
                )
            messagebox.showerror("Hata", f"Dosya ayrıştırılamadı: {e}{ek_not}")
            return

        try:
            self.olustur_preview()
            self.refresh_preview()
        except Exception as e:
            messagebox.showerror(
                "Hata",
                "Dosya okundu ama önizleme hazırlanamadı.\n\n"
                f"Hata: {e}\n\n"
                "Bu genelde stok/cari eşleştirme veya stok kartındaki ağırlık bilgisi okunurken oluşur."
            )

    def eta_stok_bul(self, kod, kolonlar, stok_cinsi=""):
        """ETA satirini ERP stok kartiyla eslestirir.

        BOYA/MOTIF gibi ortak ETA kodlarinda asil ayirici bilgi STOK CINSI'dir.
        Bu durumda stok cinsi once ERP urun kodu/adiyla eslestirilir; ana kod
        sadece adaylari daraltmak icin kullanilir.
        """
        kod_std = eta_kod_temizle(kod)
        kod_sks = eta_kod_sikisik(kod)
        cinsi_oncelikli = eta_ortak_kod_mu(kod)
        stok_cinsi = (stok_cinsi or "").strip()
        if not kod_std:
            return None

        def sadece_istenen_kolonlar(satir):
            return satir[:-4]

        def cinsiyle_en_iyi(satirlar, min_puan):
            if not stok_cinsi or not satirlar:
                return None
            puanlilar = []
            for satir in satirlar:
                urun_kodu, urun_adi, eta_stok_kodu, _eta_ana_kod = satir[-4:]
                puan = eta_cinsi_eslesme_puani(
                    stok_cinsi, urun_kodu, urun_adi, eta_stok_kodu)
                if puan >= min_puan:
                    puanlilar.append((puan, satir))
            if not puanlilar:
                return None
            puanlilar.sort(key=lambda x: x[0], reverse=True)
            if len(puanlilar) > 1 and puanlilar[0][0] < 96 and puanlilar[1][0] >= puanlilar[0][0] - 2:
                return None
            return sadece_istenen_kolonlar(puanlilar[0][1])

        # BOYA gibi ortak kodlarda once STOK CINSI -> ERP urun kodu/adi denenir.
        if cinsi_oncelikli and stok_cinsi:
            tum_stoklar = self.db.fetch_all(f"""SELECT {kolonlar}, urun_kodu, urun_adi,
                eta_stok_kodu, eta_ana_kod FROM stok""")
            cinsi_eslesen = cinsiyle_en_iyi(tum_stoklar, 88)
            if cinsi_eslesen:
                return cinsi_eslesen

        # Net ETA stok kodu / ERP urun kodu eslesmesi.
        dogrudan = self.db.fetch_one(f"""SELECT {kolonlar} FROM stok
            WHERE UPPER(TRIM(COALESCE(eta_stok_kodu, '')))=%s
               OR UPPER(TRIM(COALESCE(urun_kodu, '')))=%s
               OR REPLACE(UPPER(TRIM(COALESCE(eta_stok_kodu, ''))), ' ', '')=%s
               OR REPLACE(UPPER(TRIM(COALESCE(urun_kodu, ''))), ' ', '')=%s
            ORDER BY CASE
                WHEN UPPER(TRIM(COALESCE(eta_stok_kodu, '')))=%s THEN 0
                WHEN UPPER(TRIM(COALESCE(urun_kodu, '')))=%s THEN 1
                ELSE 3
            END
            LIMIT 1""", (kod_std, kod_std, kod_sks, kod_sks, kod_std, kod_std))
        if dogrudan:
            return dogrudan

        # ETA ana kodu ayni olan adaylar varsa STOK CINSI ile iclerinden sec.
        ana_kod_adaylari = self.db.fetch_all(f"""SELECT {kolonlar}, urun_kodu, urun_adi,
            eta_stok_kodu, eta_ana_kod FROM stok
            WHERE UPPER(TRIM(COALESCE(eta_ana_kod, '')))=%s
               OR REPLACE(UPPER(TRIM(COALESCE(eta_ana_kod, ''))), ' ', '')=%s""",
            (kod_std, kod_sks))
        cinsi_eslesen = cinsiyle_en_iyi(ana_kod_adaylari, 72)
        if cinsi_eslesen:
            return cinsi_eslesen
        if len(ana_kod_adaylari) == 1:
            return sadece_istenen_kolonlar(ana_kod_adaylari[0])

        # Normal urunlerde kod bulunamazsa, stok cinsi cok netse son kez genel arama yap.
        if stok_cinsi and not cinsi_oncelikli:
            tum_stoklar = self.db.fetch_all(f"""SELECT {kolonlar}, urun_kodu, urun_adi,
                eta_stok_kodu, eta_ana_kod FROM stok""")
            cinsi_eslesen = cinsiyle_en_iyi(tum_stoklar, 94)
            if cinsi_eslesen:
                return cinsi_eslesen

        return None

    def parse_eta(self, path):
        """ETA prin0870 dosyasını ayrıştırır."""
        if not EXCEL_AVAILABLE:
            raise Exception("openpyxl yüklü değil")
        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))

        def eta_alan_degeri(deger, alan):
            metin = str(deger or "").strip()
            if kategori_anahtar(alan) not in kategori_anahtar(metin):
                return None
            if ":" not in metin:
                return ""
            return metin.split(":", 1)[1].strip()

        urunler = []
        i = 0
        while i < len(rows):
            r = rows[i]
            cell0 = str(r[0]) if r[0] else ""
            stok_kodu = eta_alan_degeri(cell0, "STOK KODU")
            if stok_kodu is not None:
                urun_adi = ""
                birim = ""
                if i+1 < len(rows):
                    urun_adi = eta_alan_degeri(rows[i+1][0], "STOK CINSI") or ""
                if i+2 < len(rows):
                    birim = eta_alan_degeri(rows[i+2][0], "BIRIM") or ""

                hareketler = []
                j = i + 5
                while j < len(rows):
                    rr = rows[j]
                    cell0_j = str(rr[0]) if rr[0] else ""
                    if eta_alan_degeri(cell0_j, "STOK KODU") is not None:
                        break
                    # Tarihli satırlar = hareketler
                    if isinstance(rr[0], (datetime, date)):
                        cari = str(rr[1]).strip() if rr[1] else ""
                        # Not: Eskiden boşlukları silip "320222" şeklinde normalize
                        # edilmiş versiyon da eşleşmeye dahil ediliyordu, ancak
                        # "320 222" ile "320222" farklı carilere ait olabildiği
                        # için yanlış eşleşmelere yol açıyordu. Şimdi sadece
                        # birebir cari_kodu eşleşmesi yapılıyor.
                        gm = rr[2] if rr[2] not in (None, " ", "") else None
                        cm = rr[3] if rr[3] not in (None, " ", "") else None
                        hareketler.append({
                            "tarih": rr[0],
                            "cari_kodu": cari,
                            "giren_miktar": parse_num(gm) if gm else 0,
                            "cikan_miktar": parse_num(cm) if cm else 0,
                            "fiyat": parse_num(rr[5]) if rr[5] not in (None, " ", "") else 0,
                            "fis_evrak": str(rr[9]).strip() if rr[9] else ""
                        })
                    j += 1

                urunler.append({
                    "kod": stok_kodu,
                    "ad": urun_adi,
                    "birim": birim,
                    "hareketler": hareketler
                })
                i = j
            else:
                i += 1

        return urunler

    def eta_stok_satis_bilgisi(self, stok_id):
        if not stok_id:
            return {
                "birim": "AD",
                "min_agirlik": 0,
                "max_agirlik": 0,
                "kg_satis": False
            }
        r = self.db.fetch_one("""SELECT kategori, birim, min_agirlik, max_agirlik
            FROM stok WHERE id=%s""", (stok_id,))
        if not r:
            return {
                "birim": "AD",
                "min_agirlik": 0,
                "max_agirlik": 0,
                "kg_satis": False
            }
        kategori, birim, min_agirlik, max_agirlik = r
        min_agirlik = parse_num(min_agirlik)
        max_agirlik = parse_num(max_agirlik or min_agirlik)
        return {
            "birim": birim or "AD",
            "min_agirlik": min_agirlik,
            "max_agirlik": max_agirlik,
            "kg_satis": max_agirlik > 0 and faturasiz_max_kg_fiyati_kullan(kategori or "")
        }

    def eta_satir_kg_satis_mi(self, row):
        if row.get("kg_satis") is not None:
            return bool(row.get("kg_satis"))
        stok_id = row.get("stok_db_id") or row.get("secilen_alt_stok_id")
        if stok_id:
            bilgi = self.eta_stok_satis_bilgisi(stok_id)
            row["stok_birim"] = bilgi["birim"]
            row["kg_satis"] = bilgi["kg_satis"]
            return bilgi["kg_satis"]
        return str(row.get("stok_birim_eta") or "").strip().upper() not in ("", "AD")

    def eta_satir_fiyat_miktari(self, row):
        if self.eta_satir_kg_satis_mi(row):
            return row.get("kg_miktar") or 0
        return row.get("adet_sec") or 0

    def olustur_preview(self):
        """parsed_data'dan preview_rows oluştur"""
        if not self.parsed_data:
            return

        self.preview_rows = []
        for urun in self.parsed_data:
            manuel_secim_gerekli = eta_ortak_kod_mu(urun["kod"])
            if manuel_secim_gerekli:
                stok_db = None
            else:
                # Sistemde bu ürünü bul (ETA stok kodu, ürün kodu veya ETA ana kod ile)
                stok_db = self.eta_stok_bul(
                    urun["kod"],
                    "id, urun_kodu, urun_adi, birim, min_agirlik, max_agirlik",
                    urun["ad"])
            stok_bilgi = self.eta_stok_satis_bilgisi(stok_db[0]) if stok_db else None

            for h in urun["hareketler"]:
                # Cari eşleşmesi - BIREBIR aynı olmalı (boşluk dahil).
                # Önceki sürümde "320 222" ile "320222" eşleşiyordu, bu yanlış
                # eşleştirmelere yol açıyordu (320 222 farklı bir cari).
                cari_db = None
                if h["cari_kodu"]:
                    cari_db = self.db.fetch_one(
                        "SELECT id, unvan FROM musteri WHERE eta_cari_kodu=%s",
                        (h["cari_kodu"],))

                # Birim ve KG → Adet hesabı
                kg_miktar = h["giren_miktar"] or h["cikan_miktar"]
                adet_min = adet_max = adet_sec = 0
                durum = ""
                renk = "ad_birim"
                kg_satis = stok_bilgi["kg_satis"] if stok_bilgi else str(urun["birim"]).strip().upper() != "AD"
                stok_birim = stok_bilgi["birim"] if stok_bilgi else (urun["birim"] or "AD")

                if manuel_secim_gerekli:
                    durum = "Ürün seç"
                    renk = "alt_secim"
                    adet_min = adet_max = adet_sec = round(kg_miktar)
                elif not stok_db:
                    durum = "Yeni stok"
                    renk = "yeni_stok"
                    adet_sec = round(kg_miktar)  # ağırlık bilinmiyorsa kullanıcı önizlemede düzeltebilir
                elif not kg_satis:
                    # Adet, direkt al
                    adet_min = adet_max = adet_sec = round(kg_miktar)
                    durum = "AD"
                    renk = "ad_birim"
                else:
                    # KG → adet çevirisi
                    min_a = stok_bilgi["min_agirlik"]
                    max_a = stok_bilgi["max_agirlik"] or min_a
                    if min_a <= 0:
                        durum = "Ağırlık ?"
                        renk = "supheli"
                        adet_sec = round(kg_miktar)
                    else:
                        adet, drm, a_min, a_max = kg_to_adet_aralik(kg_miktar, min_a, max_a)
                        adet_sec = adet
                        adet_min = a_min
                        adet_max = a_max
                        if drm == "kesin":
                            durum = "Kesin"
                            renk = "kesin"
                        elif drm == "orta":
                            durum = "Orta"
                            renk = "orta"
                        else:
                            durum = "Şüpheli"
                            renk = "supheli"

                # Cari yoksa renk kırmızı
                if not cari_db and h["cari_kodu"]:
                    if renk in ("ad_birim", "kesin"):
                        renk = "hata_cari"
                    durum = (durum + " Cari?").strip()

                self.preview_rows.append({
                    "stok_db_id": stok_db[0] if stok_db else None,
                    "eta_stok_kod": urun["kod"],
                    "eta_urun_adi": urun["ad"],
                    "stok_kod": stok_db[1] if stok_db else urun["kod"],
                    "urun_adi": stok_db[2] if stok_db else urun["ad"],
                    "stok_birim_eta": urun["birim"],
                    "musteri_id": cari_db[0] if cari_db else None,
                    "musteri_adi": cari_db[1] if cari_db else "(eşleşmedi)",
                    "cari_kod": h["cari_kodu"],
                    "tarih": h["tarih"],
                    "kg_miktar": kg_miktar,
                    "stok_birim": stok_birim,
                    "kg_satis": kg_satis,
                    "adet_min": adet_min,
                    "adet_max": adet_max,
                    "adet_sec": adet_sec,
                    "fiyat": h["fiyat"],
                    "fis_evrak": h["fis_evrak"],
                    "giren": h["giren_miktar"] > 0,
                    "durum": durum,
                    "renk": renk,
                    "alt_urun_secim_gerekli": manuel_secim_gerekli,
                    "secilen_alt_stok_id": None,
                    "secili": True  # işleme dahil edilecek mi
                })

        toplam_urun = len(self.parsed_data)
        toplam_hareket = len(self.preview_rows)
        kesin = sum(1 for r in self.preview_rows if r["renk"] == "kesin")
        ad = sum(1 for r in self.preview_rows if r["renk"] == "ad_birim")
        orta = sum(1 for r in self.preview_rows if r["renk"] == "orta")
        supheli = sum(1 for r in self.preview_rows if r["renk"] == "supheli")
        hata_urun = sum(1 for r in self.preview_rows if r["renk"] == "hata_urun")
        yeni_stok = sum(1 for r in self.preview_rows if r["renk"] == "yeni_stok")
        hata_cari = sum(1 for r in self.preview_rows if r["renk"] == "hata_cari")
        manuel = sum(1 for r in self.preview_rows if r.get("alt_urun_secim_gerekli"))

        self.lbl_ozet.config(text=
            f"📊 {toplam_urun} ürün, {toplam_hareket} hareket bulundu  ·  "
            f"🟢 Kesin: {kesin}  ·  AD: {ad}  ·  🟡 Orta: {orta}  ·  "
            f"🔴 Şüpheli: {supheli}  ·  🆕 Açılacak stok: {yeni_stok}  ·  "
            f"🎨 Ürün seçilecek: {manuel}  ·  ❌ Ürün eşleşmedi: {hata_urun}  ·  ❌ Cari eşleşmedi: {hata_cari}")

    def eta_sirala_deger(self, row, col):
        if col == "sec":
            return 0 if row.get("secili", True) else 1
        if col == "durum":
            return str(row.get("durum") or "").casefold()
        if col == "tarih":
            tarih = row.get("tarih")
            if isinstance(tarih, datetime):
                return tarih
            if isinstance(tarih, date):
                return datetime.combine(tarih, datetime.min.time())
            return datetime.min
        if col == "stok_kod":
            return str(row.get("stok_kod") or "").casefold()
        if col == "urun":
            return str(row.get("urun_adi") or "").casefold()
        if col == "cari_kod":
            return str(row.get("cari_kod") or "").casefold()
        if col == "musteri":
            return str(row.get("musteri_adi") or "").casefold()
        if col == "kg_miktar":
            return parse_num(row.get("kg_miktar"))
        if col == "adet_min":
            return parse_num(row.get("adet_min"))
        if col == "adet_max":
            return parse_num(row.get("adet_max"))
        if col == "adet_sec":
            return parse_num(row.get("adet_sec"))
        if col == "fiyat":
            return parse_num(row.get("fiyat"))
        if col == "tutar":
            return parse_num(self.eta_satir_fiyat_miktari(row)) * parse_num(row.get("fiyat"))
        if col == "fis":
            return eta_fis_sirala_anahtari(row.get("fis_evrak"))
        return ""

    def eta_basliklari_guncelle(self):
        aktif, desc = self.eta_sirala
        for col, baslik in self.eta_kolon_basliklari.items():
            ok = ""
            if col == aktif:
                ok = " ▼" if desc else " ▲"
            self.tree.heading(
                col,
                text=baslik + ok,
                command=lambda c=col: self.eta_sirala_degistir(c))

    def eta_sirala_degistir(self, col):
        aktif, desc = self.eta_sirala
        self.eta_sirala = (col, not desc if aktif == col else False)
        self.eta_basliklari_guncelle()
        self.refresh_preview()

    def refresh_preview(self):
        for r in self.tree.get_children():
            self.tree.delete(r)
        filtre = self.cb_filtre.get()
        gorunenler = []
        for i, row in enumerate(self.preview_rows):
            if filtre == "🟢 Kesin" and row["renk"] != "kesin":
                continue
            if filtre == "🟡 Orta" and row["renk"] != "orta":
                continue
            if filtre == "🎨 Ürün seçilecek" and not row.get("alt_urun_secim_gerekli"):
                continue
            if filtre == "🔴 Şüpheli/Eşleşmeyen" and row["renk"] not in ("supheli", "hata_urun", "hata_cari", "yeni_stok", "alt_secim"):
                continue
            gorunenler.append((i, row))

        sirala_col, sirala_desc = self.eta_sirala
        if sirala_col:
            gorunenler.sort(
                key=lambda item: self.eta_sirala_deger(item[1], sirala_col),
                reverse=sirala_desc)

        for i, row in gorunenler:
            tarih_str = row["tarih"].strftime("%d.%m.%Y") if isinstance(row["tarih"], datetime) else str(row["tarih"])
            adet_str = f"{'+' if row['giren'] else '-'}{fmt(row['adet_sec'], 0)}"
            kg = row["kg_miktar"] or 0
            fiyat = row["fiyat"] or 0
            tutar = self.eta_satir_fiyat_miktari(row) * fiyat
            secili = row.get("secili", True)
            sec_isaret = "☑" if secili else "☐"
            # Seçili değilse soluklaştır (orijinal renk tag'inin üstüne secilmedi gelir)
            tags = (row["renk"],) if secili else (row["renk"], "secilmedi")
            self.tree.insert("", "end", iid=str(i), values=(
                sec_isaret,
                row["durum"],
                tarih_str,
                row["stok_kod"],
                row["urun_adi"][:30],
                row["cari_kod"],
                row["musteri_adi"][:25],
                fmt(row["kg_miktar"]),
                fmt(row["adet_min"], 0) if row["adet_min"] else "-",
                fmt(row["adet_max"], 0) if row["adet_max"] else "-",
                adet_str,
                fmt(row["fiyat"]),
                fmt(tutar),
                row["fis_evrak"]
            ), tags=tags)
        self._secim_sayacini_guncelle()

    def _secim_sayacini_guncelle(self):
        """Kaç satır seçili görüntüsünü günceller."""
        if not hasattr(self, "lbl_secim_say"):
            return
        if not self.preview_rows:
            self.lbl_secim_say.config(text="")
            return
        secili = sum(1 for r in self.preview_rows if r.get("secili", True))
        toplam = len(self.preview_rows)
        # Sadece görünenler içinde
        gorulen_iids = self.tree.get_children()
        gor_secili = sum(1 for iid in gorulen_iids
                          if self.preview_rows[int(iid)].get("secili", True))
        gor_top = len(gorulen_iids)
        self.lbl_secim_say.config(
            text=f"Görünenden {gor_secili}/{gor_top} dahil  ·  Toplamdan {secili}/{toplam} dahil")

    def _on_tree_click(self, event):
        """Tree'de ilk kolona (sec) tıklanırsa secimi toggle eder."""
        region = self.tree.identify("region", event.x, event.y)
        if region != "cell":
            return
        col = self.tree.identify_column(event.x)  # "#1", "#2", vs
        if col != "#1":
            return  # sec kolonu değilse normal davran
        row_id = self.tree.identify_row(event.y)
        if not row_id:
            return
        try:
            i = int(row_id)
        except ValueError:
            return
        row = self.preview_rows[i]
        row["secili"] = not row.get("secili", True)
        self.refresh_preview()
        # Yeni tıklanan satırı seçili tut (kullanıcı kayboldu hissetmesin)
        try:
            self.tree.selection_set(row_id)
            self.tree.focus(row_id)
        except Exception:
            pass
        return "break"  # normal selection değişimini engelle

    def _space_toggle(self, event):
        """Space tuşu seçili satırların dahil durumunu toggle eder."""
        sel = self.tree.selection()
        if not sel:
            return
        for iid in sel:
            try:
                i = int(iid)
                row = self.preview_rows[i]
                row["secili"] = not row.get("secili", True)
            except (ValueError, IndexError):
                continue
        # Selection'ı koruyarak refresh
        eski_sel = list(sel)
        self.refresh_preview()
        try:
            self.tree.selection_set(eski_sel)
        except Exception:
            pass
        return "break"

    def _toplu_secim(self, deger):
        """Görünen tüm satırları seçili / seçili değil yapar."""
        for iid in self.tree.get_children():
            try:
                i = int(iid)
                self.preview_rows[i]["secili"] = bool(deger)
            except (ValueError, IndexError):
                continue
        self.refresh_preview()

    def _secimi_ters_cevir(self):
        """Görünen satırların seçimini ters çevirir."""
        for iid in self.tree.get_children():
            try:
                i = int(iid)
                r = self.preview_rows[i]
                r["secili"] = not r.get("secili", True)
            except (ValueError, IndexError):
                continue
        self.refresh_preview()

    def eta_manuel_stok_adaylari(self, eta_kod="", stok_cinsi=""):
        """Manuel eslestirme icin stok kartlarini oncelikli sirayla getirir."""
        rows = self.db.fetch_all("""SELECT id, urun_kodu, urun_adi, kategori, eta_ana_kod
            FROM stok ORDER BY urun_adi""")
        hedef_kategori = eta_manuel_kategori(eta_kod)
        if hedef_kategori:
            hedef_anahtar = kategori_anahtar(hedef_kategori)
            rows = [r for r in rows if kategori_anahtar(r[3]) == hedef_anahtar]
        eta_anahtar = eta_ortak_kod_anahtar(eta_kod)

        def siralama_puani(row):
            _id, kod, ad, kategori, eta_ana = row
            puan = eta_cinsi_eslesme_puani(stok_cinsi, kod, ad, kategori)
            if eta_anahtar and eta_ortak_kod_anahtar(eta_ana) == eta_anahtar:
                puan += 40
            if hedef_kategori and kategori_anahtar(kategori) == kategori_anahtar(hedef_kategori):
                puan += 15
            return puan

        return sorted(rows, key=lambda r: (-siralama_puani(r), str(r[2] or "")))

    def satir_duzenle(self, event):
        sel = self.tree.selection()
        if not sel:
            return
        i = int(sel[0])
        row = self.preview_rows[i]

        dlg = tk.Toplevel(self)
        dlg.title("Satır Düzenle — ETA İçe Aktarım")
        dlg.geometry("620x600")
        dlg.minsize(560, 400)
        dlg.resizable(True, True)
        dlg.transient(self.winfo_toplevel())
        dlg.grab_set()

        ttk.Label(dlg, text=f"ETA: {row.get('eta_stok_kod', row['stok_kod'])} - {row.get('eta_urun_adi', row['urun_adi'])}",
                  font=("Arial", 10, "bold")).pack(pady=5, padx=10, anchor="w")
        ttk.Label(dlg, text=f"ERP Stok: {row['stok_kod']} - {row['urun_adi']}").pack(padx=10, anchor="w")
        ttk.Label(dlg, text=f"Müşteri: {row['musteri_adi']}").pack(padx=10, anchor="w")
        ttk.Label(dlg, text=f"ETA Miktar: {fmt(row['kg_miktar'])}",
                  foreground="blue").pack(padx=10, anchor="w")
        # Sistem önerisi: stok seçilince güncellenir; ilk içerik mevcut satırın hesabıdır
        if row["adet_min"]:
            ilk_oneri_metni = f"Sistem önerisi: {row['adet_min']} - {row['adet_max']} adet aralığı"
            ilk_oneri_rengi = "darkgreen"
        else:
            ilk_oneri_metni = ""
            ilk_oneri_rengi = "darkgreen"
        lbl_oneri = ttk.Label(dlg, text=ilk_oneri_metni, foreground=ilk_oneri_rengi)
        lbl_oneri.pack(padx=10, anchor="w", pady=2)

        ttk.Label(dlg, text="Manuel Adet:", font=("Arial", 10)).pack(pady=8)
        e = ttk.Entry(dlg, width=15, font=("Arial", 12))
        e.pack()
        e.insert(0, str(row["adet_sec"]))
        e.focus_set()

        stok_secim_map = {}
        cb_stok = None
        _stok_tum_degerler = []   # Filtreleme icin tüm değerler
        if row.get("alt_urun_secim_gerekli") or row["renk"] in ("yeni_stok", "hata_urun"):
            stok_frame = ttk.LabelFrame(dlg, text="ERP Stok Kartı Seç", padding=8)
            stok_frame.pack(fill="x", padx=10, pady=(10, 2))
            hedef_kategori = eta_manuel_kategori(row.get("eta_stok_kod") or row.get("stok_kod"))
            if hedef_kategori:
                secim_metni = f"Bu ETA satırının hangi stoktan düşeceğini seç: sadece {hedef_kategori} kategorisi"
            else:
                secim_metni = "Bu ETA satırının hangi stoktan düşeceğini seç:"
            ttk.Label(stok_frame, text=secim_metni).pack(anchor="w")
            adaylar = self.eta_manuel_stok_adaylari(
                row.get("eta_stok_kod") or row.get("stok_kod"),
                row.get("eta_urun_adi") or row.get("urun_adi"))
            degerler = []
            for aday in adaylar:
                stok_id, kod, ad, kategori, eta_ana = aday
                metin = f"{kod} - {ad}"
                if kategori:
                    metin += f" [{kategori}]"
                if eta_ana:
                    metin += f" / ETA Ana: {eta_ana}"
                metin += f" #{stok_id}"
                stok_secim_map[metin] = aday
                degerler.append(metin)
            _stok_tum_degerler = list(degerler)
            cb_stok = ttk.Combobox(stok_frame, values=degerler, width=72)
            cb_stok.pack(fill="x", pady=(4, 0))

            # ETA satırının kg miktarı — adet hesabı için kullanılacak
            _kg_miktar = row.get("kg_miktar", 0) or 0

            def _secime_gore_adet_oner(yaz_entry=True):
                """cb_stok'tan seçilen stoğun min/max kg değerleriyle adet aralığını
                hesaplar; sistem önerisi label'ını güncel renkle yeniden yazar ve
                istenirse manuel adet entry'sine en olası adedi yerleştirir.

                ÖNEMLİ: Bu hesap sadece kg bazlı satılan ürünler için anlamlıdır
                (min_agirlik VE max_agirlik ikisi de > 0). Adet bazlı satılan
                ürünlerde (menteşe, cıvata vs.) ETA'dan gelen adet bilgisi
                ezilmez, sadece bilgi mesajı gösterilir."""
                secim = cb_stok.get().strip()
                aday = stok_secim_map.get(secim)
                if not aday:
                    # Geçerli seçim yok — label'ı temizle, entry'ye dokunma
                    lbl_oneri.config(text="", foreground="darkgreen")
                    return
                stok_id = aday[0]
                bilgi = self.eta_stok_satis_bilgisi(stok_id)
                min_a = float(bilgi["min_agirlik"] or 0)
                max_a = float(bilgi["max_agirlik"] or 0)
                # Hesap yapma koşulları: bu durumlarda ETA'dan gelen adet korunur
                if not bilgi["kg_satis"] or min_a <= 0 or max_a <= 0:
                    # Min/max ağırlık tanımlı değil — adet bazlı satılan ürün
                    lbl_oneri.config(
                        text="Bu stok kg bazlı satılmıyor (min/max ağırlık tanımsız) "
                             "— ETA'daki adet korunuyor",
                        foreground="#6B7280")
                    if yaz_entry:
                        try:
                            e.delete(0, tk.END)
                            e.insert(0, str(round(_kg_miktar)))
                        except Exception:
                            pass
                    return
                if _kg_miktar <= 0:
                    lbl_oneri.config(
                        text="ETA satırında kg miktarı yok — adeti elle gir",
                        foreground="#9CA3AF")
                    return
                # Min ve max kg tanımlı — adet aralığı hesabı yapılır
                adet, durum, adet_min, adet_max = kg_to_adet_aralik(
                    _kg_miktar, min_a, max_a)
                # Durum -> metin + renk
                if durum == "kesin":
                    metin = f"Kesin: {adet} adet  (min/max ağırlıkla aynı sonuç)"
                    renk = "#15803D"  # koyu yeşil
                elif durum == "orta":
                    metin = (f"Orta güven: {adet_min} veya {adet_max} adet  "
                             f"·  Önerilen: {adet}")
                    renk = "#C2410C"  # turuncu/kırmızımsı
                elif durum == "supheli":
                    metin = (f"Şüpheli: {adet_min} – {adet_max} adet aralığı  "
                             f"·  Önerilen: {adet}")
                    renk = "#B91C1C"  # kırmızı
                else:  # no_weight - kg_to_adet_aralik'in kendi fallback'i
                    lbl_oneri.config(
                        text="Ağırlık tanımsız — ETA'daki adet korunuyor",
                        foreground="#6B7280")
                    return
                lbl_oneri.config(text=metin, foreground=renk)
                if yaz_entry:
                    try:
                        e.delete(0, tk.END)
                        e.insert(0, str(adet))
                    except Exception:
                        pass

            # YAZDIKÇA FILTRELEME + dropdown otomatik açma (Excel benzeri)
            def _stok_filtrele(event=None):
                # Navigation tuslarinda atla
                if event is not None and event.keysym in (
                    "Up", "Down", "Left", "Right", "Return", "Tab", "Escape",
                    "Shift_L", "Shift_R", "Control_L", "Control_R"
                ):
                    return
                try:
                    yazi = cb_stok.get().strip().lower()
                except Exception:
                    return
                if not yazi:
                    cb_stok["values"] = _stok_tum_degerler
                    return
                kelimeler = [k for k in yazi.split() if k]
                yeni = [d for d in _stok_tum_degerler
                         if all(k in d.lower() for k in kelimeler)]
                cb_stok["values"] = yeni if yeni else _stok_tum_degerler
                # Dropdown'u aç - Global Map patch sayesinde focus listbox'a
                # gitmez, kullanıcı yazmaya devam edebilir.
                try:
                    cb_stok.tk.call("ttk::combobox::Post", cb_stok)
                except Exception:
                    pass
            cb_stok.bind("<KeyRelease>", _stok_filtrele)

            def _stok_sec_enter(event=None):
                try:
                    vals = list(cb_stok["values"] or [])
                    if vals and cb_stok.current() < 0:
                        cb_stok.current(0)
                    combobox_popup_kapat(cb_stok)
                except Exception:
                    pass
                _secime_gore_adet_oner()
                form_widget_odakla(e)
                return "break"

            combobox_klavye_secim_bagla(
                cb_stok,
                enter_callback=_stok_sec_enter)
            cb_stok.bind("<Tab>", _stok_sec_enter, add="+")
            for _evt in ("<KeyRelease>", "<Down>", "<Up>", "<Return>", "<Tab>"):
                try:
                    cb_stok.unbind(_evt)
                except Exception:
                    pass

            def _stok_sec(item, metin):
                cb_stok.set(metin)
                _secime_gore_adet_oner()

            autocomplete_liste_bagla(
                cb_stok,
                lambda yazi=None: _stok_tum_degerler,
                metin_fn=str,
                secim_fn=_stok_sec,
                enter_callback=lambda ev: form_widget_odakla(e),
                min_karakter=1,
                max_sonuc=100,
                min_genislik=620,
                satir_sayisi=10)

            if not degerler:
                ttk.Label(stok_frame,
                    text=f"{hedef_kategori or 'Uygun'} kategorisinde stok kartı bulunamadı.",
                    foreground="red").pack(anchor="w", pady=(4, 0))
            if row.get("stok_db_id"):
                for metin, aday in stok_secim_map.items():
                    if aday[0] == row["stok_db_id"]:
                        cb_stok.set(metin)
                        break
            elif degerler:
                cb_stok.set(degerler[0])

            # Dropdown'dan fare ile seçim için
            cb_stok.bind("<<ComboboxSelected>>",
                         lambda e: _secime_gore_adet_oner(), add="+")
            # İlk açılışta mevcut seçime göre öneriyi göster
            # (entry'yi değiştirme — kullanıcının eski seçimi kalsın)
            _secime_gore_adet_oner(yaz_entry=False)

            # YENI: Yeni stok karti olusturma butonu
            stok_btn = ttk.Frame(stok_frame)
            stok_btn.pack(fill="x", pady=(4, 0))

            def _yeni_stok_olustur():
                """ETA satirindan yeni stok karti olustur ve secime ekle."""
                eta_kod = (row.get("eta_stok_kod") or row.get("stok_kod") or "").strip()
                eta_ad = (row.get("eta_urun_adi") or row.get("urun_adi") or "").strip()
                # Diyaloga sor: kod ve ad doğrulansin
                dlg2 = tk.Toplevel(dlg)
                dlg2.title("Yeni Stok Kartı Aç")
                dlg2.geometry("520x320")
                dlg2.transient(dlg)
                dlg2.grab_set()

                ttk.Label(dlg2,
                    text=f"ETA Bilgisi: {eta_kod} - {eta_ad}",
                    font=("Arial", 10, "bold"),
                    foreground="#6D28D9").pack(padx=10, pady=(10, 4), anchor="w")

                form = ttk.Frame(dlg2, padding=10)
                form.pack(fill="both", expand=True)

                ttk.Label(form, text="Ürün Kodu:").grid(row=0, column=0, sticky="w", pady=4)
                e_kod = ttk.Entry(form, width=40)
                e_kod.grid(row=0, column=1, sticky="we", padx=5, pady=4)
                e_kod.insert(0, eta_kod)

                ttk.Label(form, text="Ürün Adı:").grid(row=1, column=0, sticky="w", pady=4)
                e_ad = ttk.Entry(form, width=40)
                e_ad.grid(row=1, column=1, sticky="we", padx=5, pady=4)
                e_ad.insert(0, eta_ad)

                ttk.Label(form, text="Kategori:").grid(row=2, column=0, sticky="w", pady=4)
                cb_kat = ttk.Combobox(form, values=KATEGORILER, width=37, state="readonly")
                cb_kat.grid(row=2, column=1, sticky="we", padx=5, pady=4)
                # Ön-secim: ETA'nin hedef kategorisi varsa onu yaz
                onsec_kat = hedef_kategori or kategori_eslestir(eta_ad) or KATEGORILER[0]
                cb_kat.set(onsec_kat)

                ttk.Label(form, text="Birim:").grid(row=3, column=0, sticky="w", pady=4)
                cb_brm = ttk.Combobox(form, values=["AD", "KG", "MT"], width=10, state="readonly")
                cb_brm.grid(row=3, column=1, sticky="w", padx=5, pady=4)
                cb_brm.set("AD")

                ttk.Label(form, text="Min Ağırlık (kg/ad):").grid(row=4, column=0, sticky="w", pady=4)
                e_min_ag = ttk.Entry(form, width=15)
                e_min_ag.grid(row=4, column=1, sticky="w", padx=5, pady=4)
                e_min_ag.insert(0, "0")

                ttk.Label(form, text="Max Ağırlık (kg/ad):").grid(row=5, column=0, sticky="w", pady=4)
                e_max_ag = ttk.Entry(form, width=15)
                e_max_ag.grid(row=5, column=1, sticky="w", padx=5, pady=4)
                e_max_ag.insert(0, "0")

                form.columnconfigure(1, weight=1)

                ttk.Label(form,
                    text="ℹ Bu kart minimum bilgilerle açılır. Stok ekranından sonra düzenleyebilirsiniz.",
                    foreground="gray").grid(row=6, column=0, columnspan=2, sticky="w", pady=8)

                def _aç():
                    kod2 = e_kod.get().strip()
                    ad2 = e_ad.get().strip()
                    if not kod2 or not ad2:
                        messagebox.showwarning("Eksik Bilgi",
                            "Ürün kodu ve adı zorunludur.", parent=dlg2)
                        return
                    try:
                        cur = self.db.execute("""
                            INSERT INTO stok
                                (urun_kodu, urun_adi, kategori, birim,
                                 min_agirlik, max_agirlik, birim_agirlik,
                                 liste_fiyati, iskonto, miktar,
                                 aciklama, alti_metre, eta_stok_kodu)
                            VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                            RETURNING id
                        """, (kod2, ad2, cb_kat.get(), cb_brm.get(),
                              parse_num(e_min_ag.get()),
                              parse_num(e_max_ag.get()),
                              0,  # birim_agirlik
                              0, 0, 0,  # liste_fiyati, iskonto, miktar
                              f"ETA içe aktarımında manuel olarak açıldı: {eta_kod}",
                              0, eta_kod))
                        yeni_id = cur.fetchone()[0]
                        # Adaylara ekle, dropdown'da seç
                        metin = f"{kod2} - {ad2} [{cb_kat.get()}] #{yeni_id}"
                        aday_yeni = (yeni_id, kod2, ad2, cb_kat.get(), eta_kod)
                        stok_secim_map[metin] = aday_yeni
                        _stok_tum_degerler.append(metin)
                        cb_stok["values"] = _stok_tum_degerler
                        cb_stok.set(metin)
                        messagebox.showinfo("Başarılı",
                            f"Stok kartı oluşturuldu:\n{kod2} - {ad2}",
                            parent=dlg2)
                        dlg2.destroy()
                    except Exception as ex:
                        messagebox.showerror("Hata",
                            f"Stok kartı oluşturulamadı:\n{ex}",
                            parent=dlg2)

                btn2 = ttk.Frame(dlg2, padding=8)
                btn2.pack(side="bottom", fill="x")
                ttk.Button(btn2, text="✓ Stok Kartı Aç", command=_aç,
                           style="Accent.TButton").pack(side="right", padx=3)
                ttk.Button(btn2, text="İptal",
                           command=dlg2.destroy).pack(side="right", padx=3)
                ttk.Separator(dlg2, orient="horizontal").pack(side="bottom", fill="x")
                e_ad.focus_set()
                dlg2.bind("<Escape>", lambda ev: dlg2.destroy())

            ttk.Button(stok_btn, text="➕ Yeni Stok Olarak Aç",
                       command=_yeni_stok_olustur).pack(side="left", padx=2)
            ttk.Label(stok_btn,
                text="(ETA bilgileriyle yeni stok kartı oluşturur)",
                foreground="gray").pack(side="left", padx=8)

        # YENİ: Cari (müşteri) seçimi/eşleştirme
        # Eğer ETA satırının cari kodu var ama veritabanında eşleşen müşteri
        # yoksa, kullanıcıya mevcut müşterilerle eşleştirme veya yeni müşteri
        # oluşturma seçeneği sun.
        cari_secim_map = {}
        cb_cari = None
        _cari_tum_degerler = []
        if row.get("cari_kod") and not row.get("musteri_id"):
            cari_frame = ttk.LabelFrame(dlg,
                text="Müşteri (Cari) Eşleştirme — Bu cari ERP'de yok",
                padding=8)
            cari_frame.pack(fill="x", padx=10, pady=(6, 2))
            ttk.Label(cari_frame,
                text=f"ETA Cari Kodu: {row['cari_kod']} · Ad: {row.get('musteri_adi','')}",
                foreground="#6D28D9").pack(anchor="w")
            ttk.Label(cari_frame,
                text="Bu hareketi mevcut bir müşteriyle eşleştirin (yazınca filtrelenir):",
                foreground="gray").pack(anchor="w", pady=(4, 2))

            # Tüm müşterileri çek
            try:
                musteriler = self.db.fetch_all(
                    "SELECT id, unvan, COALESCE(eta_cari_kodu,'') FROM musteri ORDER BY unvan")
            except Exception:
                musteriler = []
            for m_id, unvan, eta_kod in musteriler:
                metin = f"{unvan}"
                if eta_kod:
                    metin += f" [ETA: {eta_kod}]"
                metin += f" #{m_id}"
                cari_secim_map[metin] = (m_id, unvan, eta_kod)
            _cari_tum_degerler = list(cari_secim_map.keys())

            cb_cari = ttk.Combobox(cari_frame, values=_cari_tum_degerler, width=72)
            cb_cari.pack(fill="x", pady=(2, 4))

            def _cari_filtrele(event=None):
                if event is not None and event.keysym in (
                    "Up", "Down", "Left", "Right", "Return", "Tab", "Escape",
                    "Shift_L", "Shift_R", "Control_L", "Control_R"
                ):
                    return
                try:
                    yazi = cb_cari.get().strip().lower()
                except Exception:
                    return
                if not yazi:
                    cb_cari["values"] = _cari_tum_degerler
                    return
                kelimeler = [k for k in yazi.split() if k]
                yeni = [d for d in _cari_tum_degerler
                         if all(k in d.lower() for k in kelimeler)]
                cb_cari["values"] = yeni if yeni else _cari_tum_degerler
                # Dropdown'u aç - Global Map patch sayesinde focus listbox'a
                # gitmez, kullanıcı yazmaya devam edebilir.
                try:
                    cb_cari.tk.call("ttk::combobox::Post", cb_cari)
                except Exception:
                    pass
            cb_cari.bind("<KeyRelease>", _cari_filtrele)

            def _cari_sec_enter(event=None):
                try:
                    vals = list(cb_cari["values"] or [])
                    if vals and cb_cari.current() < 0:
                        cb_cari.current(0)
                    combobox_popup_kapat(cb_cari)
                except Exception:
                    pass
                return "break"

            combobox_klavye_secim_bagla(
                cb_cari,
                enter_callback=_cari_sec_enter)
            cb_cari.bind("<Tab>", _cari_sec_enter, add="+")
            for _evt in ("<KeyRelease>", "<Down>", "<Up>", "<Return>", "<Tab>"):
                try:
                    cb_cari.unbind(_evt)
                except Exception:
                    pass

            def _cari_sec(item, metin):
                cb_cari.set(metin)

            autocomplete_liste_bagla(
                cb_cari,
                lambda yazi=None: _cari_tum_degerler,
                metin_fn=str,
                secim_fn=_cari_sec,
                enter_callback=None,
                min_karakter=1,
                max_sonuc=100,
                min_genislik=620,
                satir_sayisi=10)

            # Yeni müşteri oluşturma butonu
            cari_btn = ttk.Frame(cari_frame)
            cari_btn.pack(fill="x", pady=(2, 0))

            def _yeni_cari_olustur():
                """Bu ETA cari kodundan yeni müşteri kartı aç."""
                ad_default = (row.get("musteri_adi") or "").strip() or row["cari_kod"]
                yeni_unvan = simpledialog.askstring(
                    "Yeni Müşteri",
                    f"ETA cari kodu: {row['cari_kod']}\n\n"
                    f"Yeni müşteri ünvanını girin:",
                    parent=dlg, initialvalue=ad_default)
                if not yeni_unvan or not yeni_unvan.strip():
                    return
                yeni_unvan = yeni_unvan.strip()
                try:
                    cur = self.db.execute("""
                        INSERT INTO musteri (unvan, eta_cari_kodu, telefon)
                        VALUES (%s, %s, %s)
                        RETURNING id
                    """, (yeni_unvan, row["cari_kod"], "00000000000"))
                    yeni_id = cur.fetchone()[0]
                    # Liste'ye ekle, dropdown'da seç
                    metin = f"{yeni_unvan} [ETA: {row['cari_kod']}] #{yeni_id}"
                    cari_secim_map[metin] = (yeni_id, yeni_unvan, row["cari_kod"])
                    _cari_tum_degerler.append(metin)
                    cb_cari["values"] = _cari_tum_degerler
                    cb_cari.set(metin)
                    messagebox.showinfo("Başarılı",
                        f"Müşteri oluşturuldu: {yeni_unvan}\n"
                        f"ETA Kodu: {row['cari_kod']}\n\n"
                        f"Not: Telefon alanı geçici (00000000000), "
                        f"Müşteri ekranından düzenleyebilirsiniz.",
                        parent=dlg)
                except Exception as ex:
                    messagebox.showerror("Hata",
                        f"Müşteri oluşturulamadı:\n{ex}", parent=dlg)

            ttk.Button(cari_btn, text="➕ Yeni Müşteri Olarak Aç",
                       command=_yeni_cari_olustur).pack(side="left", padx=2)
            ttk.Label(cari_btn,
                text="(seçim yapmazsanız cari hareket bu satır için yazılmaz)",
                foreground="gray").pack(side="left", padx=8)

        var_secili = tk.BooleanVar(value=row["secili"])
        ttk.Checkbutton(dlg, text="Bu satır içe aktarmaya dahil edilsin",
                        variable=var_secili).pack(pady=10)

        if row.get("alt_urun_secim_gerekli"):
            hedef_kategori = eta_manuel_kategori(row.get("eta_stok_kod") or row.get("stok_kod"))
            kategori_notu = f" ({hedef_kategori} kategorisi)" if hedef_kategori else ""
            ttk.Label(dlg,
                text=f"Bu satır ortak ETA kodundan geliyor; stok kartı seçilmeden uygulanmaz{kategori_notu}.",
                foreground="#6D28D9").pack(pady=5)
        elif row["renk"] in ("hata_urun", "hata_cari", "yeni_stok"):
            ttk.Label(dlg,
                text="⚠ Bu satırda yeni/eşleşmeyen stok veya cari var.\nAdet bilgisini kontrol ederek uygulayın.",
                foreground="red").pack(pady=5)

        def kaydet():
            try:
                yeni = parse_num(e.get())
                if yeni < 0:
                    raise ValueError("0'dan küçük olamaz")
                row["adet_sec"] = yeni
                row["secili"] = var_secili.get()
                if cb_stok is not None and row["secili"]:
                    secilen = stok_secim_map.get(cb_stok.get())
                    if not secilen:
                        messagebox.showwarning("Uyarı", "ERP stok kartı seçmelisiniz.", parent=dlg)
                        return
                    stok_id, kod, ad, kategori, eta_ana = secilen
                    row["stok_db_id"] = stok_id
                    row["secilen_alt_stok_id"] = stok_id
                    row["stok_kod"] = kod
                    row["urun_adi"] = ad
                    bilgi = self.eta_stok_satis_bilgisi(stok_id)
                    row["stok_birim"] = bilgi["birim"]
                    row["kg_satis"] = bilgi["kg_satis"]
                    if bilgi["kg_satis"] and (row.get("kg_miktar") or 0) > 0 and bilgi["min_agirlik"] > 0:
                        _adet, _durum, adet_min, adet_max = kg_to_adet_aralik(
                            row.get("kg_miktar") or 0,
                            bilgi["min_agirlik"],
                            bilgi["max_agirlik"])
                        row["adet_min"] = adet_min
                        row["adet_max"] = adet_max
                    else:
                        row["adet_min"] = 0
                        row["adet_max"] = 0
                    row["alt_urun_secim_gerekli"] = False
                    row["durum"] = "Manuel"
                    row["renk"] = "hata_cari" if row["cari_kod"] and not row["musteri_id"] else "ad_birim"
                # YENİ: Cari seçimi/atama
                if cb_cari is not None:
                    secilen_cari = cari_secim_map.get(cb_cari.get())
                    if secilen_cari:
                        m_id, unvan, eta_kod = secilen_cari
                        row["musteri_id"] = m_id
                        row["musteri_adi"] = unvan
                        # Renk durumunu güncelle: artık cari eşleşti
                        if row["renk"] == "hata_cari":
                            row["renk"] = "ad_birim" if row.get("stok_db_id") else row["renk"]
                self.refresh_preview()
                dlg.destroy()
            except Exception as ex:
                messagebox.showwarning("Uyarı", f"Geçersiz değer: {ex}", parent=dlg)
        # Buton frame'i en alta sabit yapıştır
        btn_dlg = ttk.Frame(dlg, padding=8)
        btn_dlg.pack(side="bottom", fill="x")
        ttk.Button(btn_dlg, text="✓ Kaydet", command=kaydet,
                   style="Accent.TButton", width=18).pack(side="right", padx=3)
        ttk.Button(btn_dlg, text="İptal", command=dlg.destroy, width=12).pack(side="right", padx=3)
        ttk.Separator(dlg, orient="horizontal").pack(side="bottom", fill="x")
        e.bind("<Return>", lambda ev: kaydet())
        dlg.bind("<Escape>", lambda ev: dlg.destroy())

    def eta_stok_karti_ac(self, row):
        kod = (row.get("stok_kod") or "").strip()
        if not kod:
            kod = f"ETA-{datetime.now().strftime('%Y%m%d%H%M%S%f')}"
        mevcut = self.eta_stok_bul(
            kod, "id", row.get("eta_urun_adi") or row.get("urun_adi") or "")
        if mevcut:
            return mevcut[0]

        ad = (row.get("urun_adi") or kod).strip() or kod
        fiyat = row.get("fiyat") or 0
        try:
            cur = self.db.execute("""INSERT INTO stok (urun_kodu, urun_adi, kategori, birim,
                birim_agirlik, min_agirlik, max_agirlik, liste_fiyati, iskonto,
                miktar, aciklama, alti_metre, eta_stok_kodu)
                VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s) RETURNING id""",
                (kod, ad, ETA_OTOMATIK_KATEGORI, "AD", 0, 0, 0, fiyat, 0,
                 0, "ETA içe aktarımında otomatik açıldı", 0, kod))
            return cur.fetchone()[0]
        except Exception as ex:
            if veritabani_tekil_hatasi(ex):
                mevcut = self.eta_stok_bul(
                    kod, "id", row.get("eta_urun_adi") or row.get("urun_adi") or "")
                return mevcut[0] if mevcut else None
            raise

    def temizle(self):
        if not messagebox.askyesno("Onay", "Önizleme temizlensin mi?"):
            return
        self.parsed_data = None
        self.preview_rows = []
        self.lbl_dosya.config(text="(seçilmedi)", foreground="gray")
        self.lbl_ozet.config(text="")
        for r in self.tree.get_children():
            self.tree.delete(r)

    def uygula(self):
        if not self.preview_rows:
            messagebox.showwarning("Uyarı", "Önce dosya seçip ayrıştırın!")
            return

        # Daha önce uygulanmış fiş evraklarını kontrol et
        mevcut_fisler = set()
        for r in self.db.fetch_all("SELECT DISTINCT fis_evrak FROM stok_hareket WHERE tip='ETA' AND fis_evrak IS NOT NULL AND fis_evrak != ''"):
            mevcut_fisler.add(r[0])

        secili_satirlar = [r for r in self.preview_rows if r["secili"]]
        if not secili_satirlar:
            messagebox.showwarning("Uyarı", "Hiçbir satır seçili değil!")
            return

        # ALT-ÜRÜN SEÇİMİ KONTROLÜ: Seçim gerekli ama yapılmamış satırlar varsa uyarı
        eksik_secim = [r for r in secili_satirlar
                       if r.get("alt_urun_secim_gerekli") and not r.get("secilen_alt_stok_id")]
        if eksik_secim:
            cevap = messagebox.askyesnocancel("Alt Ürün Seçimi Eksik",
                f"🎨 {len(eksik_secim)} satırda alt-ürün seçilmedi.\n\n"
                f"Bunlar BOYA, İŞLENMİŞ DEMİR, MOTİF, TİNER gibi paylaşılan ETA kodlarına ait.\n"
                f"Çift tıklayarak hangi alt-üründen düşeceğini seçmeniz gerekir.\n\n"
                f"• EVET → Bu satırları ATLA, diğerlerini uygula\n"
                f"• HAYIR → İşlemi iptal et, ben gidip seçeceğim\n"
                f"• İPTAL → Geri dön (önizleme açık kalsın)")
            if cevap is None:
                return
            if not cevap:  # Hayır → iptal
                self.cb_filtre.set("🎨 Ürün seçilecek")
                self.refresh_preview()
                return
            # Evet → eksik seçimleri secili=False yap
            for r in eksik_secim:
                r["secili"] = False
            secili_satirlar = [r for r in self.preview_rows if r["secili"]]

        cift_olanlar = [r for r in secili_satirlar
                        if r["fis_evrak"] and r["fis_evrak"] in mevcut_fisler]
        yeni_stok_say = len({(r.get("stok_kod") or "") for r in secili_satirlar
                              if not r["stok_db_id"] and not r.get("secilen_alt_stok_id")})
        eslesmeyen_cari = sum(1 for r in secili_satirlar if r["cari_kod"] and not r["musteri_id"])
        alt_secilmis = sum(1 for r in secili_satirlar if r.get("secilen_alt_stok_id"))

        mesaj = f"İşlem özeti:\n"
        mesaj += f"  • Toplam seçili satır: {len(secili_satirlar)}\n"
        if alt_secilmis:
            mesaj += f"  • 🎨 Alt-ürün seçilmiş (BOYA tipi): {alt_secilmis}\n"
        if cift_olanlar:
            mesaj += f"  • ⚠ Daha önce işlenmiş fiş: {len(cift_olanlar)} (atlanır)\n"
        if yeni_stok_say:
            mesaj += f"  • 🆕 Yeni stok kartı açılacak: {yeni_stok_say}\n"
        if eslesmeyen_cari:
            mesaj += f"  • ⚠ Eşleşmeyen cari: {eslesmeyen_cari} (cari hareketi yazılmaz)\n"
        mesaj += f"\nİşleme devam edilsin mi?"

        if not messagebox.askyesno("Onay", mesaj):
            return

        acilan_stok = 0
        acilan_stok_kodlari = set()
        for r in secili_satirlar:
            if r["fis_evrak"] and r["fis_evrak"] in mevcut_fisler:
                continue
            # Alt-ürün seçilmişse o id'yi kullan
            if r.get("secilen_alt_stok_id"):
                r["stok_db_id"] = r["secilen_alt_stok_id"]
                bilgi = self.eta_stok_satis_bilgisi(r["stok_db_id"])
                r["stok_birim"] = bilgi["birim"]
                r["kg_satis"] = bilgi["kg_satis"]
                continue
            if not r["stok_db_id"]:
                stok_id = self.eta_stok_karti_ac(r)
                if stok_id:
                    r["stok_db_id"] = stok_id
                    bilgi = self.eta_stok_satis_bilgisi(stok_id)
                    r["stok_birim"] = bilgi["birim"]
                    r["kg_satis"] = bilgi["kg_satis"]
                    r["durum"] = "Yeni stok açıldı"
                    r["renk"] = "ad_birim"
                    kod = r.get("stok_kod") or stok_id
                    if kod not in acilan_stok_kodlari:
                        acilan_stok += 1
                        acilan_stok_kodlari.add(kod)

        # Tarih bazlı grupla — aynı tarih + cari + fiş = tek satış
        from collections import defaultdict
        gruplar = defaultdict(list)
        for r in secili_satirlar:
            if not r["stok_db_id"]:
                continue
            if r["fis_evrak"] and r["fis_evrak"] in mevcut_fisler:
                continue
            tarih_str = r["tarih"].strftime("%Y-%m-%d") if isinstance(r["tarih"], datetime) else str(r["tarih"])
            anahtar = (tarih_str, r["musteri_id"], r["fis_evrak"], r["giren"])
            gruplar[anahtar].append(r)

        eslesmeyen_urun = sum(1 for r in secili_satirlar if not r["stok_db_id"])
        toplam_satis = 0
        toplam_hareket = 0
        islenen_fisler = []

        for (tarih_str, musteri_id, fis_evrak, giren), kalemler in gruplar.items():
            tarih_full = tarih_str + " " + datetime.now().strftime("%H:%M:%S")
            ara_toplam = sum(self.eta_satir_fiyat_miktari(k) * (k["fiyat"] or 0) for k in kalemler)

            if not giren and musteri_id:  # Çıkan = satış
                # ETA satirinda kg bazli stoklar kg*fiyat, adet bazli stoklar adet*fiyat yazilir.
                ara_toplam = sum(self.eta_satir_fiyat_miktari(k) * (k["fiyat"] or 0) for k in kalemler)
                ara = ara_toplam
                # ETA'dan gelen fiyatlar zaten KDV'siz/KDV dahil bilinmiyor, varsayılan KDV hesapla
                kdv, tev, genel, odenecek, _ = hesapla_kdv_tevkifat(ara, "Faturalı", self.db)
                belge_no = f"ETA-{fis_evrak}" if fis_evrak else f"ETA-{datetime.now().strftime('%Y%m%d%H%M%S%f')}"

                # Aynı belge no var mı kontrol
                mevcut_satis = self.db.fetch_one("SELECT id FROM satis WHERE belge_no=%s", (belge_no,))
                if mevcut_satis:
                    continue

                # TRANSACTION: bu satış grubunun TÜMÜ atomik. Bir hata olursa bu grup geri alınır,
                # diğer gruplar etkilenmez (her grup ayrı transaction).
                try:
                    with self.db.transaction():
                        cur = self.db.execute("""INSERT INTO satis (belge_no, tarih, musteri_id, satis_tipi,
                            ara_toplam, kdv_tutari, tevkifat_tutari, genel_toplam, odenecek, kaynak)
                            VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s) RETURNING id""",
                            (belge_no, tarih_full, musteri_id, "Faturalı",
                             ara, kdv, tev, genel, odenecek, "ETA"))
                        satis_id = cur.fetchone()[0]

                        for k in kalemler:
                            adet = k["adet_sec"] or 0
                            kg_satis = self.eta_satir_kg_satis_mi(k)
                            kg = (k["kg_miktar"] or 0) if kg_satis else 0
                            fiyat = k["fiyat"] or 0
                            fiyat_miktari = kg if kg_satis else adet
                            tutar = fiyat_miktari * fiyat
                            satis_birimi = "AD" if kg_satis else (k.get("stok_birim") or "AD")
                            adet_miktar = adet if kg_satis else 0
                            # birim_fiyat secilen stokun satis esasina gore kg veya adet fiyatidir.
                            # miktar stok hareketini, kg_miktar ise sadece kg bazli satirlari temsil eder.
                            self.db.execute("""INSERT INTO satis_kalem
                                (satis_id, urun_id, miktar, birim,
                                 adet_miktar, kg_miktar, birim_fiyat, tutar,
                                 sevk_durumu, sevk_edilen, sevk_tarihi)
                                VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)""",
                                (satis_id, k["stok_db_id"], adet, satis_birimi,
                                 adet_miktar, kg, fiyat, tutar,
                                 "Tamamlandı", adet, tarih_str))
                            # Stoktan düş (adet bazlı)
                            self.db.execute("UPDATE stok SET miktar = miktar - %s WHERE id=%s",
                                            (adet, k["stok_db_id"]))
                            # Stok hareketi
                            stok_hareket_kaydet(self.db, k["stok_db_id"], musteri_id,
                                belge_no, k["fis_evrak"],
                                f"ETA satis ({fmt(fiyat_miktari)} {('KG' if kg_satis else satis_birimi)} x {fmt(fiyat)} TL/{('KG' if kg_satis else satis_birimi)})",
                                0, adet, fiyat, tarih_full,
                                kg, "ETA")
                            toplam_hareket += 1
                            if k["fis_evrak"]:
                                islenen_fisler.append(k["fis_evrak"])

                        # Sevkiyat kaydı (tamamlanmış)
                        self.db.execute("""INSERT INTO sevkiyat (satis_id, planlanan_tarih, gerceklesen_tarih, durum, notlar)
                            VALUES (%s,%s,%s,%s,%s)""", (satis_id, tarih_str, tarih_str,
                                "Tamamlandı", "ETA'dan içe aktarılmış"))

                        # ETA satışı için cari_hareket'e BİLGİ AMAÇLI satır yaz (borç=0, alacak=0)
                        # Bakiyeyi etkilemez, sadece cari ekstrede görüntüleme için.
                        kalem_say = len(kalemler)
                        self.db.execute("""INSERT INTO cari_hareket
                            (tarih, musteri_id, evrak_no, aciklama, borc, alacak, tip)
                            VALUES (%s,%s,%s,%s,%s,%s,%s)""",
                            (tarih_full, musteri_id, belge_no,
                             f"ETA satışı - {kalem_say} kalem (parasal: ETA'da)",
                             0, 0, "ETA Satış"))
                    toplam_satis += 1
                except Exception as ex:
                    # Bu satış grubu yarıda kaldı - rollback edildi, devam et
                    print(f"ETA satış grubu atlandı ({belge_no}): {ex}")
                    continue

            else:
                # Giren (alış) veya cari yok → sadece stok hareketi
                # Her hareket TEKİL transaction (alış/çıkış)
                for k in kalemler:
                    miktar = k["adet_sec"]
                    fiyat = k["fiyat"]
                    hareket_kg = (k["kg_miktar"] or 0) if self.eta_satir_kg_satis_mi(k) else 0
                    try:
                        with self.db.transaction():
                            if k["giren"]:
                                self.db.execute("UPDATE stok SET miktar = miktar + %s WHERE id=%s",
                                                (miktar, k["stok_db_id"]))
                                stok_hareket_kaydet(self.db, k["stok_db_id"], k["musteri_id"],
                                    "", k["fis_evrak"],
                                    f"ETA alış (orj. {fmt(k['kg_miktar'])} {k['stok_birim_eta']})",
                                    miktar, 0, fiyat, tarih_full,
                                    hareket_kg, "ETA")
                            else:
                                self.db.execute("UPDATE stok SET miktar = miktar - %s WHERE id=%s",
                                                (miktar, k["stok_db_id"]))
                                stok_hareket_kaydet(self.db, k["stok_db_id"], k["musteri_id"],
                                    "", k["fis_evrak"],
                                    f"ETA çıkış (orj. {fmt(k['kg_miktar'])} {k['stok_birim_eta']})",
                                    0, miktar, fiyat, tarih_full,
                                    hareket_kg, "ETA")
                        toplam_hareket += 1
                        if k["fis_evrak"]:
                            islenen_fisler.append(k["fis_evrak"])
                    except Exception as ex:
                        print(f"ETA hareket atlandı: {ex}")
                        continue

        # Log kaydı
        self.db.execute("""INSERT INTO eta_import_log (tarih, dosya, urun_say, hareket_say,
            eslesemeyen_urun, eslesemeyen_cari, fis_evrak_listesi)
            VALUES (%s,%s,%s,%s,%s,%s,%s)""",
            (datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
             os.path.basename(self.dosya_yolu),
             len(self.parsed_data), toplam_hareket,
             eslesmeyen_urun, eslesmeyen_cari, ",".join(islenen_fisler[:100])))

        messagebox.showinfo("Başarılı",
            f"İçe aktarım tamamlandı!\n\n"
            f"• Oluşturulan satış: {toplam_satis}\n"
            f"• Stok hareketi: {toplam_hareket}\n"
            f"• Açılan yeni stok kartı: {acilan_stok}\n"
            f"• Atlanmış (zaten var): {len(cift_olanlar)}\n"
            f"• Eşleşmeyen ürün: {eslesmeyen_urun}\n"
            f"• Eşleşmeyen cari: {eslesmeyen_cari}")

        # Temizle
        self.parsed_data = None
        self.preview_rows = []
        self.lbl_dosya.config(text="(seçilmedi)", foreground="gray")
        self.lbl_ozet.config(text="")
        for r in self.tree.get_children():
            self.tree.delete(r)
        self.app.refresh_all()


# =====================================================
# ANA UYGULAMA
# =====================================================
class ERPApp:
    def __init__(self, root, db=None, current_user=None):
        self.root = root
        self._pencereyi_ayarla()
        self.db = db or Database()
        self.current_user = current_user or {"id": 0, "kullanici_adi": "Yerel", "rol": "admin"}
        rol_adi = ROLLER.get(self.current_user.get("rol"), self.current_user.get("rol", ""))
        self.root.title(
            f"İskenderoğlu Demir Çelik - ERP v4.0 | {self.current_user.get('kullanici_adi')} ({rol_adi})")
        register_pdf_fonts()

        uygula_arayuz_temasi(root)

        # Pencere kapanma onayı
        self.root.protocol("WM_DELETE_WINDOW", self._kapat_onay)

        self.notebook = ttk.Notebook(root)
        self.notebook.pack(fill="both", expand=True, padx=5, pady=5)

        self.gunluk_frame = GunlukTakipFrame(self.notebook, self.db, self)
        self.stok_frame = StokFrame(self.notebook, self.db, self)
        self.iskonto_frame = IskontoFrame(self.notebook, self.db, self)
        self.musteri_frame = MusteriFrame(self.notebook, self.db, self)
        self.satis_frame = SatisFrame(self.notebook, self.db, self)
        self.teklif_frame = TeklifFrame(self.notebook, self.db, self)
        self.sevkiyat_frame = SevkiyatFrame(self.notebook, self.db, self)
        self.eta_frame = ETAImportFrame(self.notebook, self.db, self)
        self.ayarlar_frame = AyarlarFrame(self.notebook, self.db, self)

        self.tab_bilgileri = [
            ("gunluk", self.gunluk_frame, "📊 Günlük Takip"),
            ("teklif", self.teklif_frame, "📋 Teklifler"),
            ("satis", self.satis_frame, "💰 Satışlar"),
            ("sevkiyat", self.sevkiyat_frame, "🚚 Sevkiyat"),
            ("stok", self.stok_frame, "📦 Stok"),
            ("musteri", self.musteri_frame, "👥 Cari"),
            ("iskonto", self.iskonto_frame, "🏷️ Kategori İskonto"),
            ("eta", self.eta_frame, "📥 ETA İçe Aktar"),
            ("ayarlar", self.ayarlar_frame, "⚙️ Ayarlar"),
        ]
        for kod, frame, baslik in self.tab_bilgileri:
            if self.yetkili_mi(kod):
                self.notebook.add(frame, text=baslik)

        self.notebook.bind("<<NotebookTabChanged>>", self.on_tab)

        root.bind("<F2>", self.kisayol_yeni)
        root.bind("<Control-s>", self.kisayol_kaydet)
        root.bind("<Control-S>", self.kisayol_kaydet)
        root.bind("<Control-Return>", self.kisayol_tamamla)
        root.bind("<Escape>", self.kisayol_temizle)
        root.bind("<F4>", self.kisayol_arama)

        durum = ttk.Label(root, anchor="w", style="Status.TLabel",
            text=f"  Kullanıcı: {self.current_user.get('kullanici_adi')} ({rol_adi})    "
                 f"|  DB: {os.path.abspath(DB_NAME)}    "
                 f"|  PDF Font: {PDF_FONT_NAME}    "
                 f"|  PDF: {'✓' if PDF_AVAILABLE else '✗'}    "
                 f"|  Excel: {'✓' if EXCEL_AVAILABLE else '✗'}    "
                 f"|  F2 Yeni · Ctrl+S Kaydet · Ctrl+Enter Sat · F4 Ara · Esc Temizle")
        durum.pack(side="bottom", fill="x")

    def _pencereyi_ayarla(self):
        """Pencereyi ekran boyutuna göre boyutlandır ve merkeze al.
        4K/yüksek DPI ekranlarda doğru konumlanması için."""
        try:
            self.root.update_idletasks()
            ekran_w = self.root.winfo_screenwidth()
            ekran_h = self.root.winfo_screenheight()
            # Ekranın %80'i kadar bir pencere (ama 1400x800 minimum)
            w = max(1400, int(ekran_w * 0.8))
            h = max(800, int(ekran_h * 0.85))
            # Eğer ekran çok büyükse (4K) makul bir tavan koy
            w = min(w, 2200)
            h = min(h, 1400)
            x = (ekran_w - w) // 2
            y = max(20, (ekran_h - h) // 2 - 30)  # Hafif yukarı
            self.root.geometry(f"{w}x{h}+{x}+{y}")
            try:
                self.root.minsize(1200, 700)
            except Exception:
                pass
        except Exception:
            # Yedek olarak sabit boyut
            self.root.geometry("1400x800")

    def _kapat_onay(self):
        """Çıkışta kullanıcıdan onay al."""
        if messagebox.askyesno("Çıkış",
            "Programdan çıkmak istediğinizden emin misiniz?\n\n"
            "Kaydedilmemiş değişiklikleriniz varsa kaybolabilir.",
            icon="question"):
            self.kapat()

    def yetkili_mi(self, modul_kodu):
        """Aktif kullanici belirli bir sekmeyi gormeye yetkili mi?

        modul_kodu: 'gunluk', 'teklif', 'satis', 'sevkiyat', 'stok',
                    'musteri', 'iskonto', 'eta', 'ayarlar' gibi
        """
        rol = self.current_user.get("rol", "personel")
        # Admin her seyi gorur
        if rol == "admin":
            return True
        yetkiler = ROL_YETKILERI.get(rol, {})
        # Modül kodu -> yetki anahtari eslesmesi
        eslesme = {
            "gunluk": "sekme_gunluk_takip",
            "teklif": "sekme_teklif",
            "satis": "sekme_satis",
            "sevkiyat": "sekme_sevkiyat",
            "stok": "sekme_stok",
            "musteri": "sekme_cari",     # 'Cari' sekmesi MusteriFrame
            "iskonto": "stok_iskonto_degistir",  # Iskonto sadece yetkililer
            "eta": "eta_import",
            "ayarlar": "sekme_ayarlar",
        }
        yetki_adi = eslesme.get(modul_kodu, modul_kodu)
        return bool(yetkiler.get(yetki_adi, False))

    def aktif_frame(self):
        try:
            secili = self.notebook.select()
            return self.root.nametowidget(secili) if secili else None
        except Exception:
            return None

    def refresh_all(self):
        for fn in [
            lambda: self.gunluk_frame.refresh(),
            lambda: self.stok_frame.kategori_degerleri_yenile(),
            lambda: self.stok_frame.refresh_list(),
            lambda: self.musteri_frame.refresh_list(),
            lambda: self.satis_frame.refresh_combos(),
            lambda: self.satis_frame.eski_yukle(),
            lambda: self.teklif_frame.refresh_combos(),
            lambda: self.teklif_frame.liste_yukle(),
            lambda: self.sevkiyat_frame.refresh_list(),
            lambda: self.iskonto_frame.kategori_degerleri_yenile(),
            lambda: self.iskonto_frame.kategori_bilgisi(),
        ]:
            try:
                fn()
            except Exception:
                pass

    def on_tab(self, event):
        frame = self.aktif_frame()
        if frame is self.gunluk_frame:
            self.gunluk_frame.refresh()
        elif frame is self.satis_frame:
            self.satis_frame.refresh_combos()
        elif frame is self.teklif_frame:
            self.teklif_frame.refresh_combos()
        elif frame is self.sevkiyat_frame:
            self.sevkiyat_frame.refresh_list()

    def kisayol_yeni(self, e=None):
        frame = self.aktif_frame()
        if frame is self.stok_frame: self.stok_frame.temizle()
        elif frame is self.musteri_frame: self.musteri_frame.temizle()
        elif frame is self.satis_frame: self.satis_frame.yeni_satis()

    def kisayol_kaydet(self, e=None):
        frame = self.aktif_frame()
        if frame is self.stok_frame: self.stok_frame.kaydet()
        elif frame is self.musteri_frame: self.musteri_frame.kaydet()
        elif frame is self.ayarlar_frame: self.ayarlar_frame.kaydet()

    def kisayol_tamamla(self, e=None):
        if self.aktif_frame() is self.satis_frame:
            self.satis_frame.satis_tamamla()

    def kisayol_temizle(self, e=None):
        frame = self.aktif_frame()
        if frame is self.stok_frame: self.stok_frame.temizle()
        elif frame is self.musteri_frame: self.musteri_frame.temizle()

    def kisayol_arama(self, e=None):
        frame = self.aktif_frame()
        if frame is self.stok_frame:
            try:
                self.stok_frame.e_arama.focus_set()
            except Exception:
                pass
        elif frame is self.musteri_frame:
            try:
                self.musteri_frame.e_arama.focus_set()
            except Exception:
                pass

    def kapat(self):
        self.db.close()
        self.root.destroy()


if __name__ == "__main__":
    # 1) Login penceresi (kendi root'unu olusturur)
    login_pencere = _PgLoginPenceresi()
    pg_db, kullanici_adi = login_pencere.calistir()

    if pg_db is None:
        # Iptal edildi veya hata
        sys.exit(0)

    # 2) Adapter ile sarmala (eski UI kodu db.execute() vs cagiriyor)
    db = Database(pg_db)

    # 3) Kullaniciyi olustur (user dict formatinda, eski UI bunu bekliyor)
    pg_user_kaydi = pg_db.kullanici_bul(kullanici_adi)
    if pg_user_kaydi:
        uid, kad, rol, ad_soyad, aktif = pg_user_kaydi
        user = {
            "id": uid,
            "kullanici_adi": kad,
            "rol": rol,
            "ad_soyad": ad_soyad or kad,
            "aktif": aktif,
        }
    else:
        user = {"id": 0, "kullanici_adi": kullanici_adi, "rol": "admin",
                "ad_soyad": kullanici_adi, "aktif": 1}

    # 4) Ana ERP penceresi
    root = tk.Tk()
    uygula_arayuz_temasi(root)
    app = ERPApp(root, db, user)
    try:
        root.mainloop()
    finally:
        # Cikista log
        try:
            db.log("CIKIS", aciklama=f"Kullanici cikis yapti: {kullanici_adi}")
        except Exception:
            pass
        db.close()

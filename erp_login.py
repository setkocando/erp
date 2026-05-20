"""
=====================================================
DEMIR CELIK ERP - Login Penceresi
=====================================================
PostgreSQL kullanici adi (dropdown) + sifre ile giris.
Basariliysa Database nesnesi doner.
"""

import tkinter as tk
from tkinter import ttk, messagebox
from erp_database import giris_yap, kullanici_listesi_dropdown_icin


class LoginPenceresi:
    """Modal login dialog. .db nitelgi basarili giriste set edilir,
    iptal/hata durumunda None kalir."""

    def __init__(self, parent=None):
        self.db = None
        self.kullanici_adi = None

        # Root yoksa Tk olustur, varsa Toplevel
        if parent is None:
            self.root = tk.Tk()
            self.standalone = True
        else:
            self.root = tk.Toplevel(parent)
            self.standalone = False

        self.root.title("İskenderoğlu Demir Çelik ERP - Giriş")
        self.root.geometry("440x340")
        self.root.resizable(False, False)
        try:
            self.root.iconbitmap(default="")
        except Exception:
            pass

        # Tema (varsa)
        try:
            from erp_main import uygula_arayuz_temasi
            uygula_arayuz_temasi(self.root)
        except Exception:
            self.root.configure(bg="#F4F7FA")

        self._widgets_olustur()
        self._ortala()
        self.root.bind("<Return>", lambda e: self._giris_yap())
        self.root.bind("<Escape>", lambda e: self._iptal())

    def _widgets_olustur(self):
        # Üst başlık
        ust = tk.Frame(self.root, bg="#1F6F78", height=70)
        ust.pack(fill="x")
        ust.pack_propagate(False)
        tk.Label(ust, text="🏭 İSKENDEROĞLU DEMİR ÇELİK",
                 bg="#1F6F78", fg="white",
                 font=("Segoe UI", 13, "bold")).pack(pady=(10, 0))
        tk.Label(ust, text="ERP Yönetim Sistemi",
                 bg="#1F6F78", fg="#C5E8EC",
                 font=("Segoe UI", 9)).pack()

        # Form
        form = tk.Frame(self.root, bg="#F4F7FA", padx=30, pady=20)
        form.pack(fill="both", expand=True)

        tk.Label(form, text="Kullanıcı:", bg="#F4F7FA",
                 font=("Segoe UI", 10)).grid(row=0, column=0, sticky="w", pady=(8, 2))
        self.cb_kullanici = ttk.Combobox(form, values=kullanici_listesi_dropdown_icin(),
                                          width=30, state="readonly", font=("Segoe UI", 10))
        self.cb_kullanici.grid(row=1, column=0, columnspan=2, sticky="we", pady=(0, 10))
        # Varsayılan ilk kullanıcı
        try:
            self.cb_kullanici.current(0)
        except Exception:
            pass

        tk.Label(form, text="Şifre:", bg="#F4F7FA",
                 font=("Segoe UI", 10)).grid(row=2, column=0, sticky="w", pady=(8, 2))
        self.e_sifre = ttk.Entry(form, show="●", width=30, font=("Segoe UI", 10))
        self.e_sifre.grid(row=3, column=0, columnspan=2, sticky="we", pady=(0, 10))

        # Şifreyi göster/gizle checkbox
        self.var_goster = tk.IntVar(value=0)
        ttk.Checkbutton(form, text="Şifreyi göster",
                        variable=self.var_goster,
                        command=self._sifre_gorunurluk).grid(
            row=4, column=0, sticky="w", pady=(0, 10))

        # Butonlar
        btn = tk.Frame(form, bg="#F4F7FA")
        btn.grid(row=5, column=0, columnspan=2, sticky="we", pady=(8, 0))
        btn.columnconfigure(0, weight=1)
        btn.columnconfigure(1, weight=1)
        ttk.Button(btn, text="Giriş Yap (Enter)",
                   command=self._giris_yap,
                   style="Accent.TButton").grid(row=0, column=0, sticky="we", padx=(0, 4))
        ttk.Button(btn, text="İptal (Esc)",
                   command=self._iptal).grid(row=0, column=1, sticky="we", padx=(4, 0))

        # Alt bilgi
        self.lbl_durum = tk.Label(self.root, text="", bg="#F4F7FA",
                                   fg="#B42318", font=("Segoe UI", 9))
        self.lbl_durum.pack(pady=(0, 5))

        # Odak: şifre alanı (kullanıcı zaten dropdown'da seçili)
        self.e_sifre.focus_set()

    def _sifre_gorunurluk(self):
        if self.var_goster.get():
            self.e_sifre.config(show="")
        else:
            self.e_sifre.config(show="●")

    def _giris_yap(self):
        kullanici = self.cb_kullanici.get().strip()
        sifre = self.e_sifre.get()
        if not kullanici:
            self.lbl_durum.config(text="Lütfen kullanıcı seçin.")
            return
        if not sifre:
            self.lbl_durum.config(text="Lütfen şifre girin.")
            self.e_sifre.focus_set()
            return
        self.lbl_durum.config(text="Bağlanılıyor...", fg="#1F6F78")
        self.root.update_idletasks()

        try:
            db = giris_yap(kullanici, sifre)
            self.db = db
            self.kullanici_adi = kullanici
            self.root.destroy()
        except FileNotFoundError as e:
            messagebox.showerror("Yapılandırma Hatası", str(e), parent=self.root)
            self.lbl_durum.config(text="config.ini eksik!", fg="#B42318")
        except Exception as e:
            # Hata detaylarını PowerShell'e yaz (tanılama için)
            import traceback
            print("=" * 60)
            print("HATA DETAYI:")
            print("=" * 60)
            traceback.print_exc()
            print("=" * 60)
            mesaj = str(e)
            self.lbl_durum.config(text=mesaj[:80], fg="#B42318")
            self.e_sifre.delete(0, tk.END)
            self.e_sifre.focus_set()

    def _iptal(self):
        self.db = None
        self.root.destroy()

    def _ortala(self):
        self.root.update_idletasks()
        w = self.root.winfo_width()
        h = self.root.winfo_height()
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        x = (sw - w) // 2
        y = (sh - h) // 2
        self.root.geometry(f"{w}x{h}+{x}+{y}")

    def calistir(self):
        """Pencereyi göster, kapanana kadar bekle, sonuç doner."""
        if self.standalone:
            self.root.mainloop()
        else:
            self.root.wait_window()
        return self.db, self.kullanici_adi


# =====================================================
# Yardimci: Tek satirda login dialog acmak icin
# =====================================================
def login_goster(parent=None):
    """Login penceresini ac, sonuc doner.

    Donus: (db_nesnesi, kullanici_adi) veya (None, None)
    """
    pencere = LoginPenceresi(parent)
    return pencere.calistir()


# =====================================================
# Tek basina calistirilabilir test
# =====================================================
if __name__ == "__main__":
    db, kullanici = login_goster()
    if db:
        print(f"[OK] Giris basarili: {kullanici}")
        print(f"     Rol: {db.aktif_user_id}")
        # Test sorgusu
        try:
            sonuc = db.fetch_one("SELECT current_user, current_database()")
            print(f"     PostgreSQL kullanici: {sonuc[0]}")
            print(f"     Veritabani: {sonuc[1]}")
        except Exception as e:
            print(f"[!] Test sorgusu hatasi: {e}")
        db.close()
    else:
        print("[X] Giris iptal edildi veya hatali.")

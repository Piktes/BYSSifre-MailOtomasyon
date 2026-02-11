# -*- coding: utf-8 -*-
"""
BYS Şifre Değiştirme ve Otomatik Mail Gönderme Uygulaması
Kullanım Rehberi: KULLANIM_REHBERI.md
"""

import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
import threading
import time
import os
import sys
import shutil
import json
from datetime import datetime

# ---------------------------------------------------------------------------
# Kütüphane kontrolü
# ---------------------------------------------------------------------------
REQUIRED_PACKAGES = {
    "openpyxl": "openpyxl",
    "selenium": "selenium",
    "win32com": "pywin32",
    "webdriver_manager": "webdriver-manager",
}


def check_and_install():
    import subprocess
    for mod, pkg in REQUIRED_PACKAGES.items():
        try:
            __import__(mod)
        except ImportError:
            subprocess.check_call([sys.executable, "-m", "pip", "install", pkg])


check_and_install()

import openpyxl
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager

try:
    import win32com.client as win32
    OUTLOOK_AVAILABLE = True
except ImportError:
    OUTLOOK_AVAILABLE = False

# ---------------------------------------------------------------------------
# Sabit Erişim Linkleri
# ---------------------------------------------------------------------------
ERISIM_LINKLERI = {
    "il":   "https://meb.ai/6Fufbn",
    "ilce": "https://meb.ai/r1DS66",
}

# ---------------------------------------------------------------------------
# Varsayılan Şablonlar (linkler sabit olarak gömülü)
# ---------------------------------------------------------------------------
DEFAULT_IL_TEMPLATE = """Sayın İl Milli Eğitim Müdürüm,


Millî Eğitim Bakanlığı merkez ve taşra teşkilatı yöneticileri için tasarlanan, eğitim-öğretim, insan kaynakları, fiziki altyapı ve yönetim gibi konularda ortaya çıkabilecek sorunları önceden tespit ederek uyaran ve çözüm önerileri sunan; coğrafi bilgi sistemi ile entegre, iş zekâsı yöntemlerini de kullanan yapay zekâ temelli karar destek sistemi Bakanlık Yönetim Sistemi (BYS) hayata geçirilmiştir.


BYS erişim bilgileriniz aşağıda yer almaktadır:

Erişim Adresi: https://meb.ai/6Fufbn

Kullanıcı Adı: {kullanici_adi}

Şifre: {yeni_sifre}


Kullanıcı adı ve şifreniz yalnızca şahsınıza ve iliniz özelinde tanımlanmıştır. BYS üzerinden erişilen raporlar hassas nitelikte veri ve kurum içi bilgileri içermektedir. Bu nedenle kullanıcı bilgilerinizin güvenliği büyük önem taşımaktadır. Lütfen kullanıcı adı ve şifrenizi üçüncü kişilerle paylaşmayınız ve yetkisiz erişime karşı koruyunuz.


Sistemle ilgili sorularınız için bys@eba.gov.tr adresinden destek alabilirsiniz.



İyi çalışmalar dilerim.

Saygılarımla,



Armağan ÇEVİK ATAHAN
Veri Analisti - Modelleme ve Simülasyon Koordinatörlüğü
Yapay Zeka ve Büyük Veri Uygulamaları Dairesi
YEĞİTEK Genel Müdürlüğü
Millî Eğitim Bakanlığı"""

DEFAULT_ILCE_TEMPLATE = """Sayın İlçe Milli Eğitim Müdürüm,

 
Millî Eğitim Bakanlığı merkez ve taşra teşkilatı yöneticileri için tasarlanan, eğitim-öğretim, insan kaynakları, fiziki altyapı ve yönetim gibi konularda ortaya çıkabilecek sorunları önceden tespit ederek uyaran ve çözüm önerileri sunan; coğrafi bilgi sistemi ile entegre, iş zekâsı yöntemlerini de kullanan yapay zekâ temelli karar destek sistemi Bakanlık Yönetim Sistemi (BYS) hayata geçirilmiştir.

BYS erişim bilgileriniz aşağıda yer almaktadır:


Erişim Adresi: https://meb.ai/r1DS66
Kullanıcı Adı: {kullanici_adi}
Şifre: {yeni_sifre}

Kullanıcı adı ve şifreniz yalnızca şahsınıza tanımlanmıştır. BYS üzerinden erişilen raporlar hassas nitelikte veri ve kurum içi bilgileri içermektedir. Bu nedenle kullanıcı bilgilerinizin güvenliği büyük önem taşımaktadır. Lütfen kullanıcı adı ve şifrenizi üçüncü kişilerle paylaşmayınız ve yetkisiz erişime karşı koruyunuz.

Sistemle ilgili sorularınız için bys@eba.gov.tr adresinden destek alabilirsiniz.

 
Saygılarımızla, iyi çalışmalar."""


# ---------------------------------------------------------------------------
# Temalar
# ---------------------------------------------------------------------------
THEMES = {
    "light": {
        "name": "☀️ Açık Tema",
        "bg": "#f0f2f5",
        "bg_sec": "#ffffff",
        "fg": "#1a1a2e",
        "fg_sec": "#555555",
        "accent": "#4361ee",
        "green": "#16a34a",
        "orange": "#ea580c",
        "red": "#dc2626",
        "blue": "#2563eb",
        "border": "#d1d5db",
        "entry_bg": "#f8f9fa",
        "entry_fg": "#1a1a2e",
        "log_bg": "#fafafa",
        "log_fg": "#333333",
        "tree_bg": "#ffffff",
        "tree_fg": "#1a1a2e",
        "tree_heading_bg": "#e5e7eb",
        "tree_heading_fg": "#1a1a2e",
        "tree_sel": "#4361ee",
        "status_bg": "#e5e7eb",
        "status_fg": "#555555",
        "il_row": "#e8f5e9",
        "ilce_row": "#e3f2fd",
        "unknown_row": "#fce4ec",
        "tab_bg": "#e5e7eb",
        "tab_sel": "#4361ee",
        "btn_fg": "white",
        # Modern toolbar renkleri
        "fmt_btn_bg": "#e8eaef",
        "fmt_btn_fg": "#3a3f55",
        "fmt_btn_hover": "#d0d4e0",
        "fmt_bar_bg": "#eef0f4",
        "tpl_save_bg": "#4361ee",
        "tpl_add_bg": "#6366f1",
        "tpl_del_bg": "#94a3b8",
        "tpl_del_hover": "#dc2626",
        # Buton renkleri (dosya + aksiyon)
        "file_browse_bg": "#6366f1",
        "file_load_bg": "#4361ee",
        "file_tpl_bg": "#818cf8",
        "action_pw_bg": "#4361ee",
        "action_mail_bg": "#6366f1",
        "action_all_bg": "#7c3aed",
        "action_hover": "#3730a3",
        "theme_btn_bg": "#e0e7ff",
        "theme_btn_fg": "#3730a3",
        "status_clear_bg": "#94a3b8",
        # Mail Ayarları
        "mail_opts_bg": "#f8f9fa",
        "mail_opts_border": "#d1d5db",
        "mail_opts_fg": "#333333",
    },
    "dark": {
        "name": "🌙 Koyu Tema",
        "bg": "#1e1e2e",
        "bg_sec": "#2a2a3e",
        "fg": "#e0e0e0",
        "fg_sec": "#8888aa",
        "accent": "#7c3aed",
        "green": "#22c55e",
        "orange": "#f59e0b",
        "red": "#ef4444",
        "blue": "#3b82f6",
        "border": "#3a3a5e",
        "entry_bg": "#333350",
        "entry_fg": "#e0e0e0",
        "log_bg": "#1a1a2e",
        "log_fg": "#c0c0e0",
        "tree_bg": "#2a2a3e",
        "tree_fg": "#e0e0e0",
        "tree_heading_bg": "#333350",
        "tree_heading_fg": "#e0e0e0",
        "tree_sel": "#7c3aed",
        "status_bg": "#16162a",
        "status_fg": "#8888aa",
        "il_row": "#1a2e1a",
        "ilce_row": "#1a1a2e",
        "unknown_row": "#2e1a1a",
        "tab_bg": "#2a2a3e",
        "tab_sel": "#7c3aed",
        "btn_fg": "white",
        # Modern toolbar renkleri
        "fmt_btn_bg": "#353550",
        "fmt_btn_fg": "#c8c8e0",
        "fmt_btn_hover": "#454565",
        "fmt_bar_bg": "#2f2f48",
        "tpl_save_bg": "#6366f1",
        "tpl_add_bg": "#7c3aed",
        "tpl_del_bg": "#4a4a65",
        "tpl_del_hover": "#ef4444",
        # Buton renkleri (dosya + aksiyon)
        "file_browse_bg": "#6366f1",
        "file_load_bg": "#4f46e5",
        "file_tpl_bg": "#7c3aed",
        "action_pw_bg": "#4f46e5",
        "action_mail_bg": "#6366f1",
        "action_all_bg": "#7c3aed",
        "action_hover": "#818cf8",
        "theme_btn_bg": "#353560",
        "theme_btn_fg": "#c8c8f0",
        "status_clear_bg": "#4a4a65",
        # Mail Ayarları
        "mail_opts_bg": "#252535",
        "mail_opts_border": "#3a3a5e",
        "mail_opts_fg": "#e0e0e0",
    },
}

# ---------------------------------------------------------------------------
# Yardımcı
# ---------------------------------------------------------------------------

def _ts():
    return datetime.now().strftime("%H:%M:%S")


def detect_tur(kullanici_adi: str) -> str:
    k = kullanici_adi.lower().replace("İ", "i").replace("ı", "i")
    if "ilce" in k:
        return "ilce"
    if "_il_" in k:
        return "il"
    return "bilinmiyor"


# ---------------------------------------------------------------------------
# Ana Uygulama
# ---------------------------------------------------------------------------

class BYSOtomasyonApp:

    def __init__(self, root):
        self.root = root
        self.root.title("BYS Şifre Değiştirme ve Mail Gönderme")
        self.root.geometry("1060x800")
        self.root.minsize(900, 700)

        # Veri
        self.file_path = tk.StringVar()
        self.users_data = []
        self.templates = {
            "il":   DEFAULT_IL_TEMPLATE,
            "ilce": DEFAULT_ILCE_TEMPLATE,
        }
        
        # Mail Ayarları Verileri
        self.email_subject = tk.StringVar(value="BYS Hesap Bilgileri")
        self.cc_address = tk.StringVar()
        self.sender_account = tk.StringVar()
        self.attachments = []  # Dosya yolları listesi
        self.request_delivery = tk.BooleanVar(value=False)
        self.request_read = tk.BooleanVar(value=False)
        self.is_running = False
        self.current_theme_key = "light"  # varsayılan açık tema

        # Widget referansları (tema değişimi için)
        self._widgets = {}

        # Arayüzü oluştur
        self._build_ui()
        self._apply_theme("light")

    # ==================================================================
    # Arayüz Oluşturma
    # ==================================================================
    def _build_ui(self):
        # --- Başlık + Tema ---
        header = tk.Frame(self.root)
        header.pack(fill="x", padx=24, pady=(14, 2))
        self._widgets["header"] = header

        title_lbl = tk.Label(header, text="🔐  BYS Şifre & Mail Otomasyon",
                             font=("Segoe UI", 18, "bold"))
        title_lbl.pack(side="left")
        self._widgets["title_lbl"] = title_lbl

        # Tema butonu
        self.theme_btn = tk.Button(header, text="🌙 Koyu Tema", command=self._toggle_theme,
                                   font=("Segoe UI", 9, "bold"), relief="flat",
                                   padx=14, pady=5, cursor="hand2", bd=0,
                                   highlightthickness=0)
        self.theme_btn.pack(side="right")

        sub_lbl = tk.Label(self.root,
                           text="Toplu şifre değiştirme ve bilgilendirme maili  •  "
                                "İl/İlçe türü kullanıcı adından otomatik tespit edilir",
                           font=("Segoe UI", 9))
        sub_lbl.pack(anchor="w", padx=24)
        self._widgets["sub_lbl"] = sub_lbl

        # --- Dosya seçimi ---
        file_frame = tk.Frame(self.root, highlightthickness=1)
        file_frame.pack(fill="x", padx=24, pady=8)
        self._widgets["file_frame"] = file_frame

        file_inner = tk.Frame(file_frame)
        file_inner.pack(fill="x", padx=14, pady=8)
        self._widgets["file_inner"] = file_inner

        file_lbl = tk.Label(file_inner, text="📂  Excel Dosyası:",
                            font=("Segoe UI", 10, "bold"))
        file_lbl.pack(side="left")
        self._widgets["file_lbl"] = file_lbl

        self.entry_file = tk.Entry(file_inner, textvariable=self.file_path, width=45,
                                   font=("Segoe UI", 10), relief="flat", bd=0)
        self.entry_file.pack(side="left", padx=(8, 6), ipady=4)

        self.btn_browse = tk.Button(file_inner, text="📂 Gözat", command=self._on_browse,
                                    font=("Segoe UI", 9, "bold"), relief="flat",
                                    padx=14, pady=3, cursor="hand2", bd=0,
                                    highlightthickness=0)
        self.btn_browse.pack(side="left", padx=(0, 6))

        self.btn_load = tk.Button(file_inner, text="⬆ Excel Yükle ve Önizle",
                                  command=self._on_load_excel,
                                  font=("Segoe UI", 9, "bold"), relief="flat",
                                  padx=14, pady=3, cursor="hand2", bd=0,
                                  highlightthickness=0)
        self.btn_load.pack(side="left")

        self.btn_template = tk.Button(file_inner, text="⬇ Örnek Excel İndir",
                                      command=self._on_download_template,
                                      font=("Segoe UI", 9, "bold"), relief="flat",
                                      padx=14, pady=3, cursor="hand2", bd=0,
                                      highlightthickness=0)
        self.btn_template.pack(side="left", padx=(6, 0))

        self.btn_history = tk.Button(file_inner, text="📂 Geçmiş",
                                      command=self._open_history_folder,
                                      font=("Segoe UI", 9, "bold"), relief="flat",
                                      padx=14, pady=3, cursor="hand2", bd=0,
                                      highlightthickness=0)
        self.btn_history.pack(side="left", padx=(6, 0))

        self.btn_clear = tk.Button(file_inner, text="🗑 Temizle",
                                    command=self._on_reset_app,
                                    font=("Segoe UI", 9, "bold"), relief="flat",
                                    padx=14, pady=3, cursor="hand2", bd=0,
                                    highlightthickness=0)
        self.btn_clear.pack(side="left", padx=(6, 0))

        # --- Mail Ayarları ---
        mail_frame = tk.LabelFrame(self.root, text="✉ Mail Ayarları", font=("Segoe UI", 10, "bold"))
        mail_frame.pack(fill="x", padx=24, pady=(0, 10))
        self._widgets["mail_frame"] = mail_frame

        # Sütun ayarları
        mail_frame.columnconfigure(1, weight=1)

        # 1. Satır: Konu
        tk.Label(mail_frame, text="Konu:", font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="w", padx=10, pady=5)
        self.subject_entry = tk.Entry(mail_frame, textvariable=self.email_subject, font=("Segoe UI", 9))
        self.subject_entry.grid(row=0, column=1, sticky="ew", padx=10, pady=5)

        # 2. Satır: CC
        tk.Label(mail_frame, text="CC Adresi:", font=("Segoe UI", 9, "bold")).grid(row=1, column=0, sticky="w", padx=10, pady=5)
        self.cc_entry = tk.Entry(mail_frame, textvariable=self.cc_address, font=("Segoe UI", 9))
        self.cc_entry.grid(row=1, column=1, sticky="ew", padx=10, pady=5)

        # 3. Satır: Dosya
        tk.Label(mail_frame, text="Ek Dosyalar:", font=("Segoe UI", 9, "bold")).grid(row=2, column=0, sticky="w", padx=10, pady=5)
        
        att_row = tk.Frame(mail_frame)
        att_row.grid(row=2, column=1, sticky="w", padx=10, pady=5)
        self._widgets["att_row"] = att_row
        
        self.btn_add_att = tk.Button(att_row, text="📎 Dosya Ekle", command=self._on_add_attachment,
                                     font=("Segoe UI", 9), cursor="hand2", relief="flat")
        self.btn_add_att.pack(side="left")
        
        self.att_list_frame = tk.Frame(att_row)
        self.att_list_frame.pack(side="left", padx=10)
        self._widgets["att_list"] = self.att_list_frame

        # 4. Satır: Gönderen & Seçenekler
        row3 = tk.Frame(mail_frame)
        row3.grid(row=3, column=0, columnspan=2, sticky="ew", padx=10, pady=5)
        self._widgets["mail_row3"] = row3

        tk.Label(row3, text="Gönderen:", font=("Segoe UI", 9, "bold")).pack(side="left")
        
        self.sender_combo = ttk.Combobox(row3, textvariable=self.sender_account, 
                                         state="readonly", font=("Segoe UI", 9), width=35)
        self.sender_combo.pack(side="left", padx=(10, 20))
        
        self.cb_delivery = tk.Checkbutton(row3, text="İletildi Raporu", variable=self.request_delivery,
                                          font=("Segoe UI", 9), cursor="hand2")
        self.cb_delivery.pack(side="left", padx=10)
        
        self.cb_read = tk.Checkbutton(row3, text="Okundu Raporu", variable=self.request_read,
                                      font=("Segoe UI", 9), cursor="hand2")
        self.cb_read.pack(side="left", padx=10)
        
        self.root.after(500, self._load_outlook_accounts)

        # --- Önizleme tablosu ---
        pf = tk.Frame(self.root)
        pf.pack(fill="both", expand=True, padx=24, pady=(0, 2))
        self._widgets["preview_frame"] = pf

        preview_lbl = tk.Label(pf, text="📋  Önizleme  (Şablon otomatik tespit edilir, çift tıkla değiştir)",
                               font=("Segoe UI", 10, "bold"))
        preview_lbl.pack(anchor="w", pady=(0, 4))
        self._widgets["preview_lbl"] = preview_lbl

        cols = ("sira", "kullanici", "eski_sifre", "yeni_sifre", "mail", "tur", "durum")
        col_headings = ("No", "Kullanıcı Adı", "Eski Şifre", "Yeni Şifre",
                        "Mail", "Şablon", "Durum")

        tree_frame = tk.Frame(pf)
        tree_frame.pack(fill="both", expand=True)
        self._widgets["tree_frame"] = tree_frame

        self.tree = ttk.Treeview(tree_frame, columns=cols, show="headings", height=6)
        widths = [40, 200, 100, 100, 200, 100, 120]
        for c, h, w in zip(cols, col_headings, widths):
            self.tree.heading(c, text=h)
            self.tree.column(c, width=w, minwidth=40)

        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(tree_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        tree_frame.grid_rowconfigure(0, weight=1)
        tree_frame.grid_columnconfigure(0, weight=1)
        self.tree.bind("<<TreeviewSelect>>", self._on_tree_select)
        self.tree.bind("<Double-1>", self._on_tree_double_click)
        self._combo_editor = None  # Aktif combobox referansı

        # --- Butonlar ---
        bf = tk.Frame(self.root)
        bf.pack(fill="x", padx=24, pady=6)
        self._widgets["btn_frame"] = bf

        self.action_buttons = []
        buttons_info = [
            ("🔐  Şifre Değiştir", "pw",   self._on_change_passwords),
            ("✉  Mail Gönder",     "mail", self._on_send_mails),
            ("🔐 + ✉  Hepsini Yap","all",  self._on_do_all),
        ]
        for text, color_key, cmd in buttons_info:
            btn = tk.Button(bf, text=text, command=cmd,
                            font=("Segoe UI", 11, "bold"), relief="flat",
                            padx=22, pady=9, cursor="hand2", bd=0,
                            highlightthickness=0)
            btn.pack(side="left", padx=(0, 10))
            self.action_buttons.append((btn, color_key))

        # --- Notebook ---
        nb_frame = tk.Frame(self.root)
        nb_frame.pack(fill="both", expand=True, padx=24, pady=(2, 4))
        self._widgets["nb_frame"] = nb_frame

        self.notebook = ttk.Notebook(nb_frame)
        self.notebook.pack(fill="both", expand=True)

        # Tab 1: Şablonlar
        tpl_frame = tk.Frame(self.notebook)
        self.notebook.add(tpl_frame, text="  📄  Şablonlar  ")
        self._widgets["tpl_frame"] = tpl_frame

        # --- Şablon seçim çubuğu ---
        sel_bar = tk.Frame(tpl_frame)
        sel_bar.pack(fill="x", padx=10, pady=(8, 4))
        self._widgets["sel_bar"] = sel_bar

        tpl_lbl = tk.Label(sel_bar, text="Şablon:", font=("Segoe UI", 10, "bold"))
        tpl_lbl.pack(side="left")
        self._widgets["tpl_lbl"] = tpl_lbl

        self.tpl_combo = ttk.Combobox(sel_bar, values=list(self.templates.keys()),
                                      state="readonly", width=14, font=("Segoe UI", 10))
        self.tpl_combo.set("il")
        self.tpl_combo.pack(side="left", padx=(8, 0))
        self.tpl_combo.bind("<<ComboboxSelected>>", self._on_tpl_combo_change)

        self.btn_add_tpl = tk.Button(sel_bar, text="➕ Şablon Ekle",
                                     command=self._on_add_template,
                                     font=("Segoe UI", 9, "bold"), relief="flat",
                                     padx=10, pady=2, cursor="hand2")
        self.btn_add_tpl.pack(side="left", padx=(8, 0))

        self.btn_del_tpl = tk.Button(sel_bar, text="🗑 Sil",
                                     command=self._on_delete_template,
                                     font=("Segoe UI", 9, "bold"), relief="flat",
                                     padx=10, pady=2, cursor="hand2")
        self.btn_del_tpl.pack(side="left", padx=(4, 0))

        self.btn_save_tpl = tk.Button(sel_bar, text="💾  Şablonu Kaydet",
                                      command=self._on_save_template,
                                      font=("Segoe UI", 9, "bold"), relief="flat",
                                      padx=10, pady=2, cursor="hand2")
        self.btn_save_tpl.pack(side="right", padx=4)

        # --- Biçimlendirme araç çubuğu ---
        fmt_bar = tk.Frame(tpl_frame, highlightthickness=0)
        fmt_bar.pack(fill="x", padx=10, pady=(2, 4))
        self._widgets["fmt_bar"] = fmt_bar

        self.fmt_buttons = []
        fmt_defs = [
            ("B",   "Bold",      self._fmt_bold,      "Segoe UI", 10, "bold"),
            ("I",   "Italic",    self._fmt_italic,    "Segoe UI", 10, "italic"),
            ("U",   "Altı Çizili", self._fmt_underline, "Segoe UI", 10, "underline"),
            ("|",    None,        None,                None, None, None),  # ayırıcı
            ("😀",  "Emoji",     self._fmt_emoji,     "Segoe UI", 10, "normal"),
            ("🔗",  "Bağlantı",   self._fmt_link,      "Segoe UI", 10, "normal"),
            ("|",    None,        None,                None, None, None),  # ayırıcı
            ("◀",  "Sola Yasla", self._fmt_align_left,  "Segoe UI", 9, "normal"),
            ("▶◀", "Ortala",    self._fmt_align_center,"Segoe UI", 9, "normal"),
            ("▶",  "Sağa Yasla",self._fmt_align_right, "Segoe UI", 9, "normal"),
            ("|",    None,        None,                None, None, None),  # ayırıcı
            ("{x}", "Değişken Ekle", self._fmt_insert_var, "Consolas", 9, "bold"),
        ]
        for text, tip, cmd, family, size, weight in fmt_defs:
            if text == "|":
                sep = tk.Frame(fmt_bar, width=1, height=22, bg="#c0c0c0")
                sep.pack(side="left", padx=6, pady=3)
                self.fmt_buttons.append((sep, "sep"))
                continue
            btn = tk.Button(fmt_bar, text=text, command=cmd,
                            font=(family, size, weight) if weight != "normal" else (family, size),
                            relief="flat", padx=8, pady=3, cursor="hand2", bd=0,
                            highlightthickness=0)
            btn.pack(side="left", padx=2)
            if tip:
                btn._tip = tip
            self.fmt_buttons.append((btn, "btn"))

        # --- Metin editörü ---
        self.tpl_editor = scrolledtext.ScrolledText(
            tpl_frame, width=80, height=10, font=("Consolas", 10),
            relief="flat", bd=0, wrap="word", undo=True)
        self.tpl_editor.pack(fill="both", expand=True, padx=10, pady=(0, 4))
        self.tpl_editor.insert("1.0", self.templates["il"])

        # Text tag'leri
        self.tpl_editor.tag_configure("bold", font=("Consolas", 10, "bold"))
        self.tpl_editor.tag_configure("italic", font=("Consolas", 10, "italic"))
        self.tpl_editor.tag_configure("underline", underline=True)
        self.tpl_editor.tag_configure("center", justify="center")
        self.tpl_editor.tag_configure("right", justify="right")
        self.tpl_editor.tag_configure("left", justify="left")

        info_lbl = tk.Label(tpl_frame,
                            text="Yer tutucular:  {kullanici_adi}   {yeni_sifre}   •   "
                                 "Erişim adresi şablonda sabittir (İl: meb.ai/6Fufbn  İlçe: meb.ai/r1DS66)",
                            font=("Segoe UI", 8))
        info_lbl.pack(anchor="w", padx=10, pady=(0, 6))
        self._widgets["tpl_info"] = info_lbl

        # Tab 2: Mail Önizleme
        preview_tab = tk.Frame(self.notebook)
        self.notebook.add(preview_tab, text="  👁  Mail Önizleme  ")
        self._widgets["preview_tab"] = preview_tab

        self.preview_text = scrolledtext.ScrolledText(
            preview_tab, width=80, height=10, font=("Consolas", 9),
            relief="flat", bd=0, wrap="word", state="disabled")
        self.preview_text.pack(fill="both", expand=True, padx=10, pady=8)

        # Tab 3: Gönderim Durumu
        status_tab = tk.Frame(self.notebook)
        self.notebook.add(status_tab, text="  📊  Gönderim Durumu  ")
        self._widgets["status_tab"] = status_tab

        status_header = tk.Frame(status_tab)
        status_header.pack(fill="x", padx=10, pady=(8, 4))
        self._widgets["status_header"] = status_header

        status_title = tk.Label(status_header, text="📊  İşlem Sonuçları",
                                font=("Segoe UI", 10, "bold"))
        status_title.pack(side="left")
        self._widgets["status_title"] = status_title

        self.btn_clear_status = tk.Button(status_header, text="🗑 Temizle",
                                          command=self._on_clear_status,
                                          font=("Segoe UI", 9, "bold"), relief="flat",
                                          padx=10, pady=2, cursor="hand2")
        self.btn_clear_status.pack(side="right", padx=4)

        st_cols = ("kullanici", "tur", "sifre_durum", "mail_durum", "ayrinti", "zaman")
        st_headings = ("Kullanıcı Adı", "Şablon", "Şifre Durumu", "Mail Durumu", "Ayrıntı", "İşlem Zamanı")
        st_widths = [180, 80, 120, 120, 200, 100]

        st_tree_frame = tk.Frame(status_tab)
        st_tree_frame.pack(fill="both", expand=True, padx=10, pady=(0, 8))
        self._widgets["st_tree_frame"] = st_tree_frame

        self.status_tree = ttk.Treeview(st_tree_frame, columns=st_cols, show="headings", height=8)
        for c, h, w in zip(st_cols, st_headings, st_widths):
            self.status_tree.heading(c, text=h)
            self.status_tree.column(c, width=w, minwidth=40)

        st_vsb = ttk.Scrollbar(st_tree_frame, orient="vertical", command=self.status_tree.yview)
        st_hsb = ttk.Scrollbar(st_tree_frame, orient="horizontal", command=self.status_tree.xview)
        self.status_tree.configure(yscrollcommand=st_vsb.set, xscrollcommand=st_hsb.set)
        self.status_tree.grid(row=0, column=0, sticky="nsew")
        st_vsb.grid(row=0, column=1, sticky="ns")
        st_hsb.grid(row=1, column=0, sticky="ew")
        st_tree_frame.grid_rowconfigure(0, weight=1)
        st_tree_frame.grid_columnconfigure(0, weight=1)

        # Status tree row tags
        self.status_tree.tag_configure("basarili", background="#d4edda", foreground="#155724")
        self.status_tree.tag_configure("hata", background="#f8d7da", foreground="#721c24")
        self.status_tree.tag_configure("bekliyor", background="#fff3cd", foreground="#856404")
        self.status_tree.tag_configure("atlandi", background="#e2e3e5", foreground="#383d41")

        # Status tracking dict: {index: {sifre_durum, mail_durum, ayrinti}}
        self._status_data = {}

        # Tab 4: Log
        log_tab = tk.Frame(self.notebook)
        self.notebook.add(log_tab, text="  📝  İşlem Günlüğü  ")
        self._widgets["log_tab"] = log_tab

        self.log_area = scrolledtext.ScrolledText(
            log_tab, width=80, height=10, font=("Consolas", 9),
            relief="flat", bd=0, wrap="word")
        self.log_area.pack(fill="both", expand=True, padx=10, pady=8)

        # --- Durum çubuğu ---
        self.status_var = tk.StringVar(value="Hazır — Excel dosyanızı seçin.")
        self.status_bar = tk.Label(self.root, textvariable=self.status_var,
                                   font=("Segoe UI", 9), anchor="w", padx=10, pady=4)
        self.status_bar.pack(fill="x", side="bottom")

    # ==================================================================
    # Tema Sistemi
    # ==================================================================
    # ------------------------------------------------------------------
    # Mail Yardımcıları
    # ------------------------------------------------------------------
        self.notebook.add(status_tab, text="Gönderim Durumu")
        self._widgets["status_tab"] = status_tab
        self._widgets["nb_frame"] = self.notebook

        # Şablonları Yükle (Başlangıçta)
        self._load_templates_from_disk()
        
        # Reset defaults if empty (but preserve loaded ones)
        if "il" not in self.templates:
            self.templates["il"] = DEFAULT_IL_TEMPLATE
        if "ilce" not in self.templates:
            self.templates["ilce"] = DEFAULT_ILCE_TEMPLATE

        # Initial combo update
        self.tpl_combo.configure(values=list(self.templates.keys()))
        self.tpl_combo.set("il" if "il" in self.templates else list(self.templates.keys())[0])
        self._on_tpl_combo_change()
    
    def _load_outlook_accounts(self):
        if not OUTLOOK_AVAILABLE:
            return
        try:
            outlook = win32.Dispatch("Outlook.Application")
            # Namespace MAPI al
            namespace = outlook.GetNamespace("MAPI")
            # Logon (False, False) = (ShowDialog=False, NewSession=False)
            # Eğer halihazırda açıksa bağlanır.
            try:
                namespace.Logon("", "", False, False)
            except:
                pass 
                
            accounts = []
            try:
                # Session.Accounts bazen "Bağlı değilsiniz" hatası veriyor (özellikle New Outlook)
                # Bu durumda Accounts erişimi çalışmayabilir.
                if outlook.Session and outlook.Session.Accounts:
                    accounts = [acc.SmtpAddress for acc in outlook.Session.Accounts]
            except Exception as acc_err:
                self.log(f"⚠️ Hesap listesi alınamadı (Varsayılan kullanılacak): {acc_err}")

            if accounts:
                self.sender_combo['values'] = accounts
                self.sender_combo.set(accounts[0])
            else:
                # Hesaplar alınamazsa manuel giriş veya varsayılan
                self.sender_combo['values'] = ["Varsayılan Hesap"]
                self.sender_combo.set("Varsayılan Hesap")
                
        except Exception as e:
            self.log(f"⚠️ Outlook erişim hatası: {e}")
            # Hiç erişilemezse bile combobox boş kalmasın
            self.sender_combo['values'] = ["Varsayılan Hesap"]
            self.sender_combo.set("Varsayılan Hesap")

    def _on_add_attachment(self):
        files = filedialog.askopenfilenames(title="Dosya Seç")
        if not files:
            return
        for f in files:
            if f not in self.attachments:
                self.attachments.append(f)
        self._refresh_attachments_ui()

    def _on_remove_attachment(self, path):
        if path in self.attachments:
            self.attachments.remove(path)
            self._refresh_attachments_ui()

    def _refresh_attachments_ui(self):
        for widget in self.att_list_frame.winfo_children():
            widget.destroy()
        
        t = THEMES[self.current_theme_key]
        for fpath in self.attachments:
            fname = os.path.basename(fpath)
            if len(fname) > 20: fname = fname[:17] + "..."
            
            f_frame = tk.Frame(self.att_list_frame, bg=t["mail_opts_bg"])
            f_frame.pack(side="left", padx=4)
            
            lbl = tk.Label(f_frame, text=fname, font=("Segoe UI", 8),
                           bg=t["mail_opts_border"], fg=t["fg"])
            lbl.pack(side="left")
            
            btn = tk.Button(f_frame, text="✕", font=("Segoe UI", 8, "bold"),
                            relief="flat", bg=t["red"], fg="white",
                            padx=2, pady=0, cursor="hand2",
                            command=lambda p=fpath: self._on_remove_attachment(p))
            btn.pack(side="left")

    def _toggle_theme(self):
        new_key = "dark" if self.current_theme_key == "light" else "light"
        self._apply_theme(new_key)

    def _apply_theme(self, key):
        t = THEMES[key]
        self.current_theme_key = key

        # Toggle buton metni
        opposite = "dark" if key == "light" else "light"
        self.theme_btn.configure(text=THEMES[opposite]["name"],
                                 bg=t["accent"], fg=t["btn_fg"],
                                 activebackground=t["blue"], activeforeground=t["btn_fg"])

        # Root
        self.root.configure(bg=t["bg"])

        # Genel frame/label güncelleme
        for w_key in ["header", "preview_frame", "btn_frame"]:
            if w_key in self._widgets:
                self._widgets[w_key].configure(bg=t["bg"])

        for w_key in ["title_lbl", "preview_lbl"]:
            if w_key in self._widgets:
                self._widgets[w_key].configure(bg=t["bg"], fg=t["fg"])

        self._widgets["sub_lbl"].configure(bg=t["bg"], fg=t["fg_sec"])

        # Dosya bölümü
        self._widgets["file_frame"].configure(bg=t["bg_sec"],
                                              highlightbackground=t["border"])
        self._widgets["file_inner"].configure(bg=t["bg_sec"])
        self._widgets["file_lbl"].configure(bg=t["bg_sec"], fg=t["fg"])
        self.entry_file.configure(bg=t["entry_bg"], fg=t["entry_fg"],
                                  insertbackground=t["fg"])
        self.btn_browse.configure(bg=t["file_browse_bg"], fg=t["btn_fg"],
                                  activebackground=t["action_hover"], activeforeground=t["btn_fg"])
        self.btn_load.configure(bg=t["file_load_bg"], fg=t["btn_fg"],
                                activebackground=t["action_hover"], activeforeground=t["btn_fg"])
        self.btn_template.configure(bg=t["file_tpl_bg"], fg=t["btn_fg"],
                                    activebackground=t["action_hover"], activeforeground=t["btn_fg"])
        try:
            self.btn_history.configure(bg=t["file_tpl_bg"], fg=t["btn_fg"],
                                       activebackground=t["action_hover"], activeforeground=t["btn_fg"])
            self.btn_clear.configure(bg=t["red"], fg="white",
                                     activebackground=t["action_hover"], activeforeground="white")
        except Exception: pass

        # Aksiyon butonları
        action_color_map = {
            "pw": t["action_pw_bg"],
            "mail": t["action_mail_bg"],
            "all": t["action_all_bg"],
        }
        for btn, ck in self.action_buttons:
            btn.configure(bg=action_color_map[ck], fg=t["btn_fg"],
                          activebackground=t["action_hover"], activeforeground=t["btn_fg"])

        # Tema butonu
        self.theme_btn.configure(bg=t["theme_btn_bg"], fg=t["theme_btn_fg"],
                                 activebackground=t["accent"], activeforeground="white")

        # Treeview stili
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Treeview",
                         background=t["tree_bg"], foreground=t["tree_fg"],
                         fieldbackground=t["tree_bg"], rowheight=24,
                         font=("Segoe UI", 9))
        style.configure("Treeview.Heading",
                         background=t["tree_heading_bg"], foreground=t["tree_heading_fg"],
                         font=("Segoe UI", 9, "bold"))
        style.map("Treeview",
                  background=[("selected", t["tree_sel"])],
                  foreground=[("selected", "white")])
        style.map("Treeview.Heading",
                  background=[("active", t["tree_heading_bg"])])

        # Scrollbar stili
        style.configure("Vertical.TScrollbar",
                         background=t["bg_sec"], troughcolor=t["bg"],
                         bordercolor=t["border"], arrowcolor=t["fg_sec"])
        style.configure("Horizontal.TScrollbar",
                         background=t["bg_sec"], troughcolor=t["bg"],
                         bordercolor=t["border"], arrowcolor=t["fg_sec"])

        # Satır renkleri güncelle
        self.tree.tag_configure("il", background=t["il_row"])
        self.tree.tag_configure("ilce", background=t["ilce_row"])
        self.tree.tag_configure("bilinmiyor", background=t["unknown_row"])

        self._widgets["tree_frame"].configure(bg=t["border"])

        # Status tree renkleri
        if key == "dark":
            self.status_tree.tag_configure("basarili", background="#1a3a1a", foreground="#6ee76e")
            self.status_tree.tag_configure("hata", background="#3a1a1a", foreground="#f87171")
            self.status_tree.tag_configure("bekliyor", background="#3a3a1a", foreground="#fbbf24")
            self.status_tree.tag_configure("atlandi", background="#2a2a3e", foreground="#8888aa")
        else:
            self.status_tree.tag_configure("basarili", background="#d4edda", foreground="#155724")
            self.status_tree.tag_configure("hata", background="#f8d7da", foreground="#721c24")
            self.status_tree.tag_configure("bekliyor", background="#fff3cd", foreground="#856404")
            self.status_tree.tag_configure("atlandi", background="#e2e3e5", foreground="#383d41")

        # Mail Ayarları Teması
        if "mail_frame" in self._widgets:
            mf = self._widgets["mail_frame"]
            mf.configure(bg=t["mail_opts_bg"], fg=t["mail_opts_fg"])
            
            # İç widget'ları döngüyle güncelle (Label, Checkbutton vb.)
            for child in mf.winfo_children():
                if isinstance(child, tk.Label):
                    child.configure(bg=t["mail_opts_bg"], fg=t["mail_opts_fg"])
                elif isinstance(child, tk.Checkbutton):
                    child.configure(bg=t["mail_opts_bg"], fg=t["mail_opts_fg"],
                                    selectcolor=t["mail_opts_bg"], activebackground=t["mail_opts_bg"],
                                    activeforeground=t["mail_opts_fg"])
                elif isinstance(child, tk.Entry):
                    child.configure(bg=t["entry_bg"], fg=t["entry_fg"], insertbackground=t["fg"])
            
            # Alt frameler
            for k in ["att_row", "mail_row3"]:
                if k in self._widgets:
                    w = self._widgets[k]
                    w.configure(bg=t["mail_opts_bg"])
                    # Alt frame içindekiler
                    for child in w.winfo_children():
                        if isinstance(child, tk.Label):
                            child.configure(bg=t["mail_opts_bg"], fg=t["mail_opts_fg"])
                        elif isinstance(child, tk.Checkbutton):
                            child.configure(bg=t["mail_opts_bg"], fg=t["mail_opts_fg"],
                                            selectcolor=t["mail_opts_bg"], activebackground=t["mail_opts_bg"],
                                            activeforeground=t["mail_opts_fg"])
            
            # Ekler listesi
            if "att_list" in self._widgets:
                self._widgets["att_list"].configure(bg=t["mail_opts_bg"])
                self._refresh_attachments_ui() # Yeniden çiz
            
            # Butonlar
            self.btn_add_att.configure(bg=t["file_browse_bg"], fg=t["btn_fg"],
                                       activebackground=t["action_hover"], activeforeground=t["btn_fg"])
            self.status_tree.tag_configure("bekliyor", background="#fff3cd", foreground="#856404")
            self.status_tree.tag_configure("atlandi", background="#e2e3e5", foreground="#383d41")

        self._widgets["st_tree_frame"].configure(bg=t["border"])

        # Notebook
        style.configure("TNotebook", background=t["bg"], borderwidth=0)
        style.configure("TNotebook.Tab",
                         background=t["tab_bg"], foreground=t["fg"],
                         font=("Segoe UI", 9, "bold"), padding=[12, 4])
        style.map("TNotebook.Tab",
                  background=[("selected", t["tab_sel"]), ("active", t["accent"])],
                  foreground=[("selected", "white"), ("active", "white")])
        style.layout("TNotebook", [("TNotebook.client", {"sticky": "nswe"})])

        # Şablon sekmesi
        for w_key in ["tpl_frame", "sel_bar"]:
            if w_key in self._widgets:
                self._widgets[w_key].configure(bg=t["bg_sec"])
        self._widgets["tpl_lbl"].configure(bg=t["bg_sec"], fg=t["fg"])
        self._widgets["tpl_info"].configure(bg=t["bg_sec"], fg=t["fg_sec"])



        self.btn_save_tpl.configure(bg=t["tpl_save_bg"], fg=t["btn_fg"],
                                    activebackground=t["accent"])
        self.btn_add_tpl.configure(bg=t["tpl_add_bg"], fg=t["btn_fg"],
                                   activebackground=t["accent"])
        self.btn_del_tpl.configure(bg=t["tpl_del_bg"], fg=t["btn_fg"],
                                   activebackground=t["tpl_del_hover"])

        # Biçimlendirme çubuğu
        self._widgets["fmt_bar"].configure(bg=t["fmt_bar_bg"])
        for widget, wtype in self.fmt_buttons:
            if wtype == "sep":
                widget.configure(bg=t["border"])
            else:
                widget.configure(bg=t["fmt_btn_bg"], fg=t["fmt_btn_fg"],
                                 activebackground=t["fmt_btn_hover"],
                                 activeforeground=t["fg"])
        # Gönderim Durumu sekmesi
        for w_key in ["status_tab", "status_header"]:
            if w_key in self._widgets:
                self._widgets[w_key].configure(bg=t["bg_sec"])
        if "status_title" in self._widgets:
            self._widgets["status_title"].configure(bg=t["bg_sec"], fg=t["fg"])
        self.btn_clear_status.configure(bg=t["status_clear_bg"], fg=t["btn_fg"],
                                         activebackground=t["action_hover"],
                                         activeforeground=t["btn_fg"])

        # Metin alanları
        for widget in [self.tpl_editor, self.log_area]:
            widget.configure(bg=t["log_bg"], fg=t["log_fg"], insertbackground=t["fg"])
        self.preview_text.configure(bg=t["log_bg"], fg=t["log_fg"],
                                    insertbackground=t["fg"])

        # Tab frame'leri
        for w_key in ["tpl_frame", "preview_tab", "status_tab", "log_tab"]:
            if w_key in self._widgets:
                self._widgets[w_key].configure(bg=t["bg_sec"])

        # Durum çubuğu
        self.status_bar.configure(bg=t["status_bg"], fg=t["status_fg"])

    # ==================================================================
    # ŞABLON İŞLEYİCİLER
    # ==================================================================
    def _on_tpl_combo_change(self, event=None):
        """Seçilen şablonu editöre yükle (Rich Text destekli)."""
        name = self.tpl_combo.get()
        self.tpl_editor.delete("1.0", tk.END)
        if name in self.templates:
            data = self.templates[name]
            self._data_to_text_widget(self.tpl_editor, data)

    def _on_save_template(self):
        """Şablonu hafızaya ve diske kaydet."""
        name = self.tpl_combo.get().strip()
        if not name:
            messagebox.showwarning("Uyarı", "Şablon adı boş olamaz.")
            return
            
        # Rich Text verisini al
        data = self._text_widget_to_data(self.tpl_editor)
        self.templates[name] = data
        
        # Listeyi güncelle
        if name not in self.tpl_combo["values"]:
            vals = list(self.tpl_combo["values"])
            vals.append(name)
            self.tpl_combo.configure(values=vals)
            
        self._save_templates_to_disk()
        messagebox.showinfo("Başarılı", f"'{name}' şablonu ve biçimlendirmeler kaydedildi.")

    def _on_add_template(self):
        """Yeni şablon ekle."""
        dialog = tk.Toplevel(self.root)
        dialog.title("📄 Yeni Şablon Ekle")
        dialog.geometry("380x160")
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()

        t = THEMES[self.current_theme_key]
        dialog.configure(bg=t["bg_sec"])

        tk.Label(dialog, text="Şablon Adı:", font=("Segoe UI", 11, "bold"),
                 bg=t["bg_sec"], fg=t["fg"]).pack(pady=(16, 4), padx=20, anchor="w")

        name_entry = tk.Entry(dialog, font=("Segoe UI", 11), relief="flat",
                              bg=t["entry_bg"], fg=t["entry_fg"])
        name_entry.pack(fill="x", padx=20, ipady=4)
        name_entry.focus_set()

        tk.Label(dialog, text="Örnek: merkez, bakan, daire_baskani ...",
                 font=("Segoe UI", 8), bg=t["bg_sec"], fg=t["fg_sec"]).pack(
            padx=20, anchor="w", pady=(2, 8))

        def do_add():
            name = name_entry.get().strip().lower().replace(" ", "_")
            if not name:
                messagebox.showwarning("Uyarı", "Lütfen bir şablon adı girin.", parent=dialog)
                return
            if name in self.templates:
                messagebox.showwarning("Uyarı", f"'{name}' şablonu zaten var.", parent=dialog)
                return
            # Yeni şablonu rich text formatında kaydet
            default_text = "Sayın Yetkilim,\n\nBYS erişim bilgileriniz:\n\nKullanıcı Adı: {kullanici_adi}\nŞifre: {yeni_sifre}\n\nİyi çalışmalar."
            self.templates[name] = {"text": default_text, "tags": []}
            self.tpl_combo.configure(values=list(self.templates.keys()))
            self.tpl_combo.set(name)
            self._on_tpl_combo_change()
            self.log(f"➕ Yeni şablon eklendi: '{name}'")
            dialog.destroy()

        btn_frame = tk.Frame(dialog, bg=t["bg_sec"])
        btn_frame.pack(fill="x", padx=20, pady=(0, 12))

        tk.Button(btn_frame, text="➕  Ekle", command=do_add,
                  font=("Segoe UI", 10, "bold"), relief="flat",
                  bg=t["green"], fg="white", padx=16, pady=4,
                  cursor="hand2").pack(side="left")
        tk.Button(btn_frame, text="İptal", command=dialog.destroy,
                  font=("Segoe UI", 10), relief="flat",
                  bg="#888", fg="white", padx=16, pady=4,
                  cursor="hand2").pack(side="left", padx=(8, 0))

    def _on_delete_template(self):
        """Seçili şablonu sil."""
        choice = self.tpl_combo.get()
        if choice in ("il", "ilce"):
            messagebox.showwarning("Uyarı", "İl ve İlçe varsayılan şablonlarıdır, silinemez.")
            return
        if not choice:
            return
        if messagebox.askyesno("Onay", f"'{choice}' şablonunu silmek istediğinize emin misiniz?"):
            del self.templates[choice]
            self.tpl_combo.configure(values=list(self.templates.keys()))
            self.tpl_combo.set("il")
            self._on_tpl_combo_change()
            self.log(f"🗑 'şablon silindi: {choice}'")

    # ==================================================================
    # BİÇİMLENDİRME ARAÇ ÇUBUĞU
    # ==================================================================
    def _toggle_tag(self, tag_name):
        """Seçili metne tag ekle/çıkar."""
        try:
            sel_start = self.tpl_editor.index(tk.SEL_FIRST)
            sel_end = self.tpl_editor.index(tk.SEL_LAST)
        except tk.TclError:
            return  # Seçim yok

        current_tags = self.tpl_editor.tag_names(sel_start)
        if tag_name in current_tags:
            self.tpl_editor.tag_remove(tag_name, sel_start, sel_end)
        else:
            self.tpl_editor.tag_add(tag_name, sel_start, sel_end)

    def _fmt_bold(self):
        self._toggle_tag("bold")

    def _fmt_italic(self):
        self._toggle_tag("italic")

    def _fmt_underline(self):
        self._toggle_tag("underline")

    def _fmt_align_left(self):
        self._apply_line_tag("left", ["center", "right"])

    def _fmt_align_center(self):
        self._apply_line_tag("center", ["left", "right"])

    def _fmt_align_right(self):
        self._apply_line_tag("right", ["left", "center"])

    def _apply_line_tag(self, tag, remove_tags):
        """Satır bazında hizalama uygula."""
        try:
            sel_start = self.tpl_editor.index(tk.SEL_FIRST)
            sel_end = self.tpl_editor.index(tk.SEL_LAST)
        except tk.TclError:
            # Seçim yoksa imlecin bulunduğu satırı al
            sel_start = self.tpl_editor.index("insert linestart")
            sel_end = self.tpl_editor.index("insert lineend")

        line_start = self.tpl_editor.index(f"{sel_start} linestart")
        line_end = self.tpl_editor.index(f"{sel_end} lineend")

        for rt in remove_tags:
            self.tpl_editor.tag_remove(rt, line_start, line_end)
        self.tpl_editor.tag_add(tag, line_start, line_end)

    def _fmt_emoji(self):
        """Emoji seçici popup."""
        popup = tk.Toplevel(self.root)
        popup.title("Emoji Seç")
        popup.geometry("340x220")
        popup.resizable(False, False)
        popup.transient(self.root)
        popup.grab_set()

        t = THEMES[self.current_theme_key]
        popup.configure(bg=t["bg_sec"])

        emojis = [
            "👋", "😊", "👍", "✅", "❌", "⚠️", "📧", "🔐", "🔑", "🔒",
            "📌", "📝", "📢", "📣", "⭐", "🏆", "🌟", "💡", "📊", "📈",
            "📞", "🔗", "🏢", "🏫", "📁", "📂", "💻", "🔧", "⚙️", "🚀",
            "❤️", "💙", "💚", "💯", "🎉", "🙏", "🤝", "✍️", "📨", "📩",
        ]

        emoji_frame = tk.Frame(popup, bg=t["bg_sec"])
        emoji_frame.pack(padx=10, pady=10)

        for idx, em in enumerate(emojis):
            r, c = divmod(idx, 10)
            btn = tk.Button(emoji_frame, text=em, font=("Segoe UI Emoji", 14),
                            relief="flat", bg=t["bg_sec"],
                            cursor="hand2", padx=2, pady=2,
                            command=lambda e=em: self._insert_emoji(e, popup))
            btn.grid(row=r, column=c, padx=2, pady=2)

    def _insert_emoji(self, emoji, popup):
        self.tpl_editor.insert(tk.INSERT, emoji)
        popup.destroy()

    def _fmt_link(self):
        """Bağlantı ekleme popup."""
        dialog = tk.Toplevel(self.root)
        dialog.title("🔗 Bağlantı Ekle")
        dialog.geometry("380x140")
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()

        t = THEMES[self.current_theme_key]
        dialog.configure(bg=t["bg_sec"])

        tk.Label(dialog, text="URL:", font=("Segoe UI", 10, "bold"),
                 bg=t["bg_sec"], fg=t["fg"]).pack(pady=(12, 4), padx=20, anchor="w")
        url_entry = tk.Entry(dialog, font=("Segoe UI", 10), relief="flat",
                             bg=t["entry_bg"], fg=t["entry_fg"])
        url_entry.pack(fill="x", padx=20, ipady=4)
        url_entry.insert(0, "https://")
        url_entry.focus_set()

        def do_insert():
            url = url_entry.get().strip()
            if url:
                self.tpl_editor.insert(tk.INSERT, url)
            dialog.destroy()

        tk.Button(dialog, text="Ekle", command=do_insert,
                  font=("Segoe UI", 10, "bold"), relief="flat",
                  bg=t["green"], fg="white", padx=16, pady=4,
                  cursor="hand2").pack(pady=(8, 0))

    def _fmt_insert_var(self):
        """Değişken ekleme popup."""
        popup = tk.Toplevel(self.root)
        popup.title("Değişken Ekle")
        popup.geometry("260x120")
        popup.resizable(False, False)
        popup.transient(self.root)
        popup.grab_set()

        t = THEMES[self.current_theme_key]
        popup.configure(bg=t["bg_sec"])

        variables = [
            ("{kullanici_adi}", "Kullanıcı Adı"),
            ("{yeni_sifre}", "Yeni Şifre"),
        ]

        for var, label in variables:
            btn = tk.Button(popup, text=f"{label}  →  {var}",
                            font=("Segoe UI", 10),
                            relief="flat", bg=t["accent"], fg="white",
                            padx=12, pady=6, cursor="hand2",
                            command=lambda v=var: self._insert_var(v, popup))
            btn.pack(fill="x", padx=16, pady=(8, 0))

    def _insert_var(self, var, popup):
        self.tpl_editor.insert(tk.INSERT, var)
        popup.destroy()

    def _on_reset_template(self):
        choice = self.tpl_combo.get()
        defaults = {"il": DEFAULT_IL_TEMPLATE, "ilce": DEFAULT_ILCE_TEMPLATE}
        if choice in defaults:
            # Varsayılanı rich text formatında kaydet
            self.templates[choice] = {"text": defaults[choice], "tags": []}
            self._on_tpl_combo_change() # Editörü güncelle
            self.log(f"↩ '{choice}' şablonu varsayılana döndürüldü.")
        else:
            messagebox.showinfo("Bilgi", "Bu şablon için varsayılan bulunmuyor.")

    def _on_tree_select(self, event):
        sel = self.tree.selection()
        if not sel:
            return

        # Row index bul
        children = self.tree.get_children()
        try:
            row_index = list(children).index(sel[0])
        except ValueError:
            return

        self._update_preview(row_index)

    def _update_preview(self, row_index):
        """Belirtilen satır için mail önizlemesini güncelle."""
        if row_index >= len(self.users_data):
            return

        u = self.users_data[row_index]
        kullanici = u["kullanici_adi"]
        yeni_sifre = u["yeni_sifre"]
        tur = u["tur"]

        tpl_data = self.templates.get(tur, None)
        if not tpl_data:
            preview = f"⚠️ '{tur}' şablonu için içerik bulunamadı."
            self.preview_text.configure(state="normal")
            self.preview_text.delete("1.0", tk.END)
            self.preview_text.insert("1.0", f"━━━ {kullanici} (Şablon: {tur.upper()}) ━━━\n\n{preview}")
            self.preview_text.configure(state="disabled")
        else:
            # Preview için doğrudan ham metni kullan
            if isinstance(tpl_data, str):
                raw_text = tpl_data
            else:
                raw_text = tpl_data.get("text", "")
            
            preview_text = raw_text.replace("{kullanici_adi}", kullanici)
            preview_text = preview_text.replace("{yeni_sifre}", yeni_sifre)
            
            self.preview_text.configure(state="normal")
            self.preview_text.delete("1.0", tk.END)
            self.preview_text.insert("1.0",
                                     f"━━━ {kullanici} (Şablon: {tur.upper()}) ━━━\n\n{preview_text}")
            self.preview_text.configure(state="disabled")
        self.notebook.select(1)

    def _on_tree_double_click(self, event):
        """Şablon sütununa çift tıklanınca combobox göster."""
        # Önceki combobox varsa kapat
        self._close_combo_editor()

        # Tıklanan hücreyi bul
        region = self.tree.identify_region(event.x, event.y)
        if region != "cell":
            return

        col = self.tree.identify_column(event.x)
        # col "#6" => 6. sütun = tur/Şablon (Sıra No eklendiği için kaydı)
        if col != "#6":
            return

        row_id = self.tree.identify_row(event.y)
        if not row_id:
            return

        # Row index bul
        children = self.tree.get_children()
        row_index = list(children).index(row_id)

        # Hücrenin bbox'ını al
        bbox = self.tree.bbox(row_id, col)
        if not bbox:
            return

        x, y, w, h = bbox
        current_val = self.users_data[row_index]["tur"]

        # Combobox oluştur
        t = THEMES[self.current_theme_key]
        combo = ttk.Combobox(self.tree, values=list(self.templates.keys()),
                             state="readonly", width=w // 8)
        combo.set(current_val)
        combo.place(x=x, y=y, width=w, height=h)
        combo.focus_set()

        def on_select(e):
            new_val = combo.get()
            if new_val and new_val != current_val:
                self.users_data[row_index]["tur"] = new_val
                self._update_tree_row(row_index, self.users_data[row_index])
                # Tag güncelle
                t = THEMES[self.current_theme_key]
                self.tree.item(row_id, tags=(new_val,))
                self.log(f"🔄 {self.users_data[row_index]['kullanici_adi']} → Şablon: {new_val.upper()}")
                # Önizlemeyi güncelle
                self._update_preview(row_index)
            self._close_combo_editor()

        def on_focus_out(e):
            self.root.after(100, self._close_combo_editor)

        combo.bind("<<ComboboxSelected>>", on_select)
        combo.bind("<FocusOut>", on_focus_out)
        combo.bind("<Escape>", lambda e: self._close_combo_editor())

        self._combo_editor = combo

    def _close_combo_editor(self):
        """Açık combobox editörünü kapat."""
        if self._combo_editor is not None:
            try:
                self._combo_editor.destroy()
            except Exception:
                pass
            self._combo_editor = None

    # ==================================================================
    # OLAY İŞLEYİCİLER
    # ==================================================================
    def log(self, msg):
        def _insert():
            self.log_area.insert(tk.END, f"[{_ts()}] {msg}\n")
            self.log_area.see(tk.END)
        self.root.after(0, _insert)

    def _set_status(self, msg):
        self.root.after(0, lambda: self.status_var.set(msg))

    # ==================================================================
    # ŞABLON VE DOSYA İŞLEMLERİ (Rich Text + Persistence)
    # ==================================================================
    def _text_widget_to_data(self, widget):
        """Text widget içeriğini ve tag'lerini serializable sözlüğe çevir."""
        text = widget.get("1.0", "end-1c")
        tags_data = []
        # Kaydedilecek tag'ler
        for tag in ["bold", "italic", "underline", "left", "center", "right"]:
            try:
                ranges = widget.tag_ranges(tag)
                # ranges: (start, end, start, end, ...)
                if ranges:
                    rng_list = [str(r) for r in ranges]
                    tags_data.append({"name": tag, "ranges": rng_list})
            except: pass
        return {"text": text, "tags": tags_data}

    def _data_to_text_widget(self, widget, data):
        """Sözlük verisini Text widget'a yükle."""
        widget.delete("1.0", tk.END)
        # Eğer data string ise (eski format), direkt yükle
        if isinstance(data, str):
            widget.insert("1.0", data)
            return

        text = data.get("text", "")
        widget.insert("1.0", text)
        for tag_info in data.get("tags", []):
            try:
                name = tag_info["name"]
                ranges = tag_info["ranges"]
                for i in range(0, len(ranges), 2):
                    if i+1 < len(ranges):
                        widget.tag_add(name, ranges[i], ranges[i+1])
            except: pass

    def _data_to_html(self, data):
        """Veriyi Outlook için HTML'e çevir."""
        # Eski format (string) desteği
        if isinstance(data, str):
            return data.replace("\n", "<br>")

        text = data.get("text", "")
        tags_data = data.get("tags", [])
        
        # Tag haritası (row.col -> op list)
        tag_ops = {}
        for t in tags_data:
            name = t["name"]
            ranges = t["ranges"]
            for i in range(0, len(ranges), 2):
                start = ranges[i] # row.col string
                end = ranges[i+1] # row.col string
                if start not in tag_ops: tag_ops[start] = {"start": [], "end": []}
                tag_ops[start]["start"].append(name)
                if end not in tag_ops: tag_ops[end] = {"start": [], "end": []}
                tag_ops[end]["end"].append(name)

        html = ["<html><body><div style='font-family: Calibri, sans-serif; font-size: 11pt;'>"]
        
        tag_map = {"bold": "b", "italic": "i", "underline": "u"}
        active_tags = set()
        current_align = "left"
        html.append(f"<div align='{current_align}'>")

        rows = text.split('\n')
        # Iterate logical rows
        for r_idx, line in enumerate(rows):
            row_num = r_idx + 1
            
            # Satırdaki her karakteri gez (ve satır sonunu da bir pozisyon gibi düşün)
            # +1 length for newline handling check at buffer end
            for c_idx in range(len(line) + 1):
                pos = f"{row_num}.{c_idx}"
                
                # Check updates at this position
                if pos in tag_ops:
                    updates = tag_ops[pos]
                    
                    # 1. Close current formatting
                    for t in sorted(list(active_tags)):
                        if t in tag_map: html.append(f"</{tag_map[t]}>")
                    
                    # 2. Update stats
                    for t in updates["end"]: active_tags.discard(t)
                    for t in updates["start"]: active_tags.add(t)
                    
                    # 3. Check Alignment
                    new_align = "left"
                    if "center" in active_tags: new_align = "center"
                    elif "right" in active_tags: new_align = "right"
                    
                    if new_align != current_align:
                        html.append("</div>")
                        html.append(f"<div align='{new_align}'>")
                        current_align = new_align
                    
                    # 4. Re-open formatting
                    for t in sorted(list(active_tags)):
                        if t in tag_map: html.append(f"<{tag_map[t]}>")

                # Append char if not at end
                if c_idx < len(line):
                    char = line[c_idx]
                    if char == '<': html.append("&lt;")
                    elif char == '>': html.append("&gt;")
                    elif char == '&': html.append("&amp;")
                    else: html.append(char)
            
            html.append("<br>")

        html.append("</div></div></body></html>")
        return "".join(html)

    def _save_templates_to_disk(self):
        """Şablonları JSON olarak diske kaydet (Program dizinine)."""
        # Programın çalıştığı dizini bul
        base_dir = os.path.dirname(os.path.abspath(sys.argv[0]))
        path = os.path.join(base_dir, "sablonlar.json")
        try:
            with open(path, "w", encoding="utf-8") as f:
                json.dump(self.templates, f, ensure_ascii=False, indent=2)
            self.log("💾 Şablonlar program dizinine kaydedildi.")
        except Exception as e:
            self.log(f"⚠️ Şablon kaydetme hatası: {e}")

    def _load_templates_from_disk(self):
        """Şablonları diskten yükle (Program dizininden)."""
        base_dir = os.path.dirname(os.path.abspath(sys.argv[0]))
        path = os.path.join(base_dir, "sablonlar.json")
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    loaded_templates = json.load(f)
                    for key, value in loaded_templates.items():
                        if isinstance(value, str):
                            self.templates[key] = {"text": value, "tags": []}
                        else:
                            self.templates[key] = value
                self.log("📂 Şablonlar yüklendi.")
            except Exception as e:
                self.log(f"⚠️ Şablon yükleme hatası: {e}")
        else:
            # Varsayılanları dict yapısına uygun yükle
            # (Eğer persistence yoksa zaten default stringler kullanılıyor, kod bunları handle ediyor)
            pass

    def _on_browse(self):
        filename = filedialog.askopenfilename(
            title="Excel Dosyası Seçin",
            filetypes=[("Excel Dosyaları", "*.xlsx"), ("Tüm Dosyalar", "*.*")])
        if filename:
            self.file_path.set(filename)
            self.log(f"Dosya seçildi: {filename}")

    def _on_download_template(self):
        """Boş örnek Excel şablonunu oluştur ve kaydet."""
        save_path = filedialog.asksaveasfilename(
            title="Örnek Excel Şablonunu Kaydet",
            defaultextension=".xlsx",
            initialfile="BYS_Sifre_Sablonu.xlsx",
            filetypes=[("Excel Dosyaları", "*.xlsx")])
        if not save_path:
            return

        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Kullanıcılar"

            headers = ["Kullanıcı Adı", "Eski Şifre", "Yeni Şifre", "Mail", "Durum"]
            header_widths = [30, 18, 18, 35, 20]

            from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

            header_font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
            header_fill = PatternFill(start_color="4361EE", end_color="4361EE", fill_type="solid")
            header_align = Alignment(horizontal="center", vertical="center")
            thin_border = Border(
                left=Side(style="thin", color="D1D5DB"),
                right=Side(style="thin", color="D1D5DB"),
                top=Side(style="thin", color="D1D5DB"),
                bottom=Side(style="thin", color="D1D5DB"),
            )

            for col_idx, (header, width) in enumerate(zip(headers, header_widths), 1):
                cell = ws.cell(row=1, column=col_idx, value=header)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = header_align
                cell.border = thin_border
                ws.column_dimensions[cell.column_letter].width = width

            ws.row_dimensions[1].height = 28
            ws.sheet_properties.tabColor = "4361EE"

            wb.save(save_path)
            wb.close()

            self.log(f"📥 Örnek Excel şablonu oluşturuldu: {save_path}")
            messagebox.showinfo("Başarılı",
                                f"Örnek Excel şablonu kaydedildi:\n{save_path}\n\n"
                                "Sütunları doldurup 'Excel Yükle ve Önizle' ile yükleyebilirsiniz.")

            # Oluşturulan dosyayı otomatik olarak dosya yoluna ata
            self.file_path.set(save_path)

        except Exception as e:
            self.log(f"❌ Şablon oluşturma hatası: {e}")
            messagebox.showerror("Hata", f"Şablon oluşturulamadı:\n{e}")

    # ------------------------------------------------------------------
    # Excel yükleme (Erişim Adresi sütunu yok)
    # ------------------------------------------------------------------
    def _on_load_excel(self):
        path = self.file_path.get().strip()
        if not path:
            messagebox.showwarning("Uyarı", "Lütfen önce bir Excel dosyası seçin.")
            return
        if not os.path.isfile(path):
            messagebox.showerror("Hata", f"Dosya bulunamadı:\n{path}")
            return

        try:
            wb = openpyxl.load_workbook(path)
        except Exception as e:
            messagebox.showerror("Hata", f"Excel açılamadı:\n{e}")
            return

        ws = wb.worksheets[0]
        self.users_data.clear()

        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row[0]:
                continue
            kullanici_adi = str(row[0]).strip()
            tur = detect_tur(kullanici_adi)

            # Mail başlığı kontrolü (Geriye dönük uyumluluk)
            mail_val = ""
            if len(row) > 3:
                mail_val = str(row[3]).strip() if row[3] else ""
            
            # Eğer "Bilgi Mail" veya "Mail" başlığı varsa (başlığı değil içeriği okuyoruz ama index sabit)
            # 4. Sütun (Index 3) = Mail
            
            record = {
                "kullanici_adi": kullanici_adi,
                "eski_sifre":    str(row[1]).strip() if len(row) > 1 and row[1] else "",
                "yeni_sifre":    str(row[2]).strip() if len(row) > 2 and row[2] else "",
                "bilgi_mail":    mail_val,
                "tur":           tur,
                "durum":         str(row[4]).strip() if len(row) > 4 and row[4] else "",
            }
            self.users_data.append(record)

        wb.close()

        # Tabloya yükle
        for item in self.tree.get_children():
            self.tree.delete(item)

        il_count = ilce_count = unknown_count = 0
        il_count = ilce_count = unknown_count = 0
        for i, u in enumerate(self.users_data):
            tag = u["tur"]
            self.tree.insert("", "end", values=(
                i + 1,  # Sıra No
                u["kullanici_adi"], u["eski_sifre"], u["yeni_sifre"],
                u["bilgi_mail"], u["tur"], u["durum"]
            ), tags=(tag,))
            if tag == "il":
                il_count += 1
            elif tag == "ilce":
                ilce_count += 1
            else:
                unknown_count += 1

        # Renkleri re-apply
        t = THEMES[self.current_theme_key]
        self.tree.tag_configure("il", background=t["il_row"])
        self.tree.tag_configure("ilce", background=t["ilce_row"])
        self.tree.tag_configure("bilinmiyor", background=t["unknown_row"])

        summary = f"✅ {len(self.users_data)} kullanıcı yüklendi (İl: {il_count}, İlçe: {ilce_count}"
        if unknown_count:
            summary += f", Bilinmiyor: {unknown_count}"
        summary += ")"
        self.log(summary)
        self._set_status(f"Yüklendi — {len(self.users_data)} kullanıcı hazır.")

        if unknown_count:
            self.log(f"⚠️  {unknown_count} kullanıcının şablonu tespit edilemedi. "
                     "Şablon sütununa çift tıklayarak manuel olarak seçebilirsiniz.")

    # ------------------------------------------------------------------
    # Excel'e durum yazma
    # ------------------------------------------------------------------
    def _write_status_to_excel(self, index, status_text):
        try:
            path = self.file_path.get().strip()
            wb = openpyxl.load_workbook(path)
            ws = wb.worksheets[0]
            ws.cell(row=index + 2, column=5, value=status_text)  # 5. sütun = Durum (E)
            wb.save(path)
            wb.close()
        except Exception as e:
            self.log(f"⚠️  Excel güncelleme hatası: {e}")

    # ------------------------------------------------------------------
    # Şifre değiştirme
    # ------------------------------------------------------------------
    def _find_element(self, driver, wait, strategies):
        """Birden fazla strateji ile element bul."""
        for by, selector in strategies:
            try:
                el = wait.until(EC.presence_of_element_located((by, selector)))
                return el
            except Exception:
                continue
        # Son çare: tüm input'ları topla
        raise Exception(f"Element bulunamadı: {strategies}")

    def sifre_degistir(self, driver, user, old_pass, new_pass):
        target_url = "https://bys.eba.gov.tr/ldap"
        driver.get(target_url)
        wait = WebDriverWait(driver, 15)

        try:
            # Sayfanın yüklenmesini bekle
            wait.until(EC.presence_of_element_located((By.TAG_NAME, "input")))
            time.sleep(1)

            # Tüm input alanlarını bul
            inputs = driver.find_elements(By.TAG_NAME, "input")

            if len(inputs) >= 4:
                # Sırasıyla: Kullanıcı Adı, Mevcut Şifre, Yeni Şifre, Yeni Şifre Tekrar
                username_field = inputs[0]
                old_pass_field = inputs[1]
                new_pass_field = inputs[2]
                confirm_pass_field = inputs[3]
            else:
                # Placeholder ile bul
                username_field = self._find_element(driver, wait, [
                    (By.CSS_SELECTOR, "input[placeholder*='kullanıcı']"),
                    (By.CSS_SELECTOR, "input[placeholder*='LDAP']"),
                    (By.ID, "username"),
                    (By.NAME, "username"),
                ])
                old_pass_field = self._find_element(driver, wait, [
                    (By.CSS_SELECTOR, "input[placeholder*='Mevcut']"),
                    (By.CSS_SELECTOR, "input[placeholder*='mevcut']"),
                    (By.ID, "oldPassword"),
                    (By.NAME, "oldPassword"),
                ])
                new_pass_field = self._find_element(driver, wait, [
                    (By.CSS_SELECTOR, "input[placeholder*='Yeni şifrenizi girin']"),
                    (By.ID, "newPassword"),
                    (By.NAME, "newPassword"),
                ])
                confirm_pass_field = self._find_element(driver, wait, [
                    (By.CSS_SELECTOR, "input[placeholder*='tekrar']"),
                    (By.ID, "confirmPassword"),
                    (By.NAME, "confirmPassword"),
                ])

            # Buton bul
            try:
                submit_btn = driver.find_element(
                    By.XPATH, "//button[contains(text(),'Değiştir')]")
            except Exception:
                try:
                    submit_btn = driver.find_element(By.CSS_SELECTOR, "button[type='submit']")
                except Exception:
                    submit_btn = driver.find_element(By.TAG_NAME, "button")

            username_field.clear()
            username_field.send_keys(user)
            old_pass_field.clear()
            old_pass_field.send_keys(old_pass)
            new_pass_field.clear()
            new_pass_field.send_keys(new_pass)
            confirm_pass_field.clear()
            confirm_pass_field.send_keys(new_pass)

            submit_btn.click()
            time.sleep(3)

            page = driver.page_source.lower()
            if "başarılı" in page or "değiştirildi" in page or "success" in page:
                return "BAŞARILI"
            elif "hatalı" in page or "yanlış" in page or "error" in page:
                return "HATA — Şifre/kullanıcı adı hatalı"
            else:
                return "BİLİNMİYOR — Sayfa kontrol edin"
        except Exception as e:
            return f"HATA — {str(e)[:80]}"

    def _run_password_change(self, save_history=True):
        self.is_running = True
        self.log("🚀 Şifre değiştirme işlemi başlatılıyor...")
        self._set_status("Şifre değiştirme devam ediyor...")
        self.root.after(0, lambda: self.notebook.select(2))  # Gönderim Durumu tab

        # Status initialization removed to keep history log
        # self._refresh_status_tree()

        try:
            options = webdriver.ChromeOptions()
            options.add_argument("--start-maximized")
            driver = webdriver.Chrome(
                service=Service(ChromeDriverManager().install()), options=options)
        except Exception as e:
            self.log(f"❌ Chrome başlatılamadı: {e}")
            self.is_running = False
            return

        total = len(self.users_data)
        success = fail = 0

        for i, u in enumerate(self.users_data):
            if not self.is_running:
                self.log("⛔ İşlem iptal edildi.")
                break

            self.log(f"[{i+1}/{total}] İşleniyor: {u['kullanici_adi']} ({u['tur']})")
            self._set_status(f"Şifre değiştiriliyor: {i+1}/{total}")

            result = self.sifre_degistir(
                driver, u["kullanici_adi"], u["eski_sifre"], u["yeni_sifre"])

            u["durum"] = result
            self._write_status_to_excel(i, result)
            self._update_tree_row(i, u)

            if "BAŞARILI" in result:
                self.log(f"   ✅ {result}")
                self._add_status_row(u, "✅ Başarılı", "—", "", "basarili")
                success += 1
            else:
                self.log(f"   ❌ {result}")
                self._add_status_row(u, "❌ Hata", "—", result, "hata")
                fail += 1

        driver.quit()
        self.log(f"🏁 Şifre işlemi tamamlandı — Başarılı: {success}, Hata: {fail}")
        self._set_status(f"Tamamlandı — Başarılı: {success}, Hata: {fail}")
        
        if save_history and (success + fail > 0):
            self._save_history("pw")
        self.is_running = False

    # ------------------------------------------------------------------
    # Mail gönderme
    # ------------------------------------------------------------------
    def _send_single_mail(self, outlook, to_addr, subject, body):
        mail = outlook.CreateItem(0)
        mail.To = to_addr
        mail.Subject = subject
        # mail.Body = body  <-- Plain text iptal
        mail.HTMLBody = body # <-- HTML kullan
        
        # CC
        cc = self.cc_address.get().strip()
        if cc:
            mail.CC = cc
        
        # Dosya Ekleri
        for fpath in self.attachments:
            if os.path.exists(fpath):
                mail.Attachments.Add(fpath)
        
        # Gönderen Hesap (SendUsingAccount)
        sender = self.sender_account.get()
        if sender and sender != "Varsayılan Hesap":
            # Outlook hesapları arasında eşleşeni bul
            try:
                for acc in outlook.Session.Accounts:
                    if acc.SmtpAddress == sender:
                         # MailItem.SendUsingAccount özelliğini ayarla
                        mail._oleobj_.Invoke(*(64209, 0, 8, 0, acc))
                        break
            except:
                pass # Hesap seçimi başarısızsa varsayılan ile devam et
        
        # Raporlar
        if self.request_delivery.get():
            mail.OriginatorDeliveryReportRequested = True
        if self.request_read.get():
            mail.ReadReceiptRequested = True
            
        mail.Send()

    def _run_mail_send(self, save_history=True):
        if not OUTLOOK_AVAILABLE:
            self.log("❌ pywin32 yüklü değil — Outlook entegrasyonu kullanılamıyor.")
            messagebox.showerror("Hata", "pywin32 kütüphanesi bulunamadı.\npip install pywin32")
            return

        self.is_running = True
        self.log("📧 Mail gönderme işlemi başlatılıyor...")
        self._set_status("Mail gönderme devam ediyor...")
        self.root.after(0, lambda: self.notebook.select(2))

        try:
            outlook = win32.Dispatch("Outlook.Application")
        except Exception as e:
            self.log(f"❌ Outlook başlatılamadı: {e}")
            self.is_running = False
            return

        total = len(self.users_data)
        sent = fail = 0

        # Initialize status data for mail removed
        # self._refresh_status_tree()

        for i, u in enumerate(self.users_data):
            if not self.is_running:
                self.log("⛔ Mail gönderimi iptal edildi.")
                break

            mail_addr = u.get("bilgi_mail", "").strip()
            if not mail_addr:
                self.log(f"[{i+1}/{total}] ⚠️  {u['kullanici_adi']} — Mail adresi yok, atlanıyor.")
                self._add_status_row(u, "—", "⚠️ Atlandı", "Mail adresi yok", "atlandi")
                continue

            tur = u.get("tur", "")
            template_data = self.templates.get(tur, None) # template artık rich text data
            if not template_data:
                self.log(f"[{i+1}/{total}] ⚠️  '{tur}' türü için şablon bulunamadı, atlanıyor.")
                self._add_status_row(u, "—", "⚠️ Atlandı", f"'{tur}' türü için şablon yok", "atlandi")
                continue

            # HTML Oluştur (Değişkenleri değiştirmeden önce mi sonra mı?)
            # Değişkenler metin içinde ({kullanici_adi}). HTML yapısında da metin olarak duruyor.
            # Önce HTML'e çevir, sonra replace yap.
            
            html_body = self._data_to_html(template_data)
            
            # Replace variables
            # HTML içinde {kullanici_adi} stringi de <br> vb taglerle bölünmüş olabilir mi?
            # Genelde hayır, ama safe olması için replace'i text seviyesinde yapmak zordur (tagler kayar).
            # String replace HTML üzerinde yapacağız.
            
            final_body = html_body.replace("{kullanici_adi}", u["kullanici_adi"])
            final_body = final_body.replace("{yeni_sifre}", u.get("yeni_sifre", ""))
            
            subject = self.email_subject.get().strip() or "BYS Hesap Bilgileri"
            
            self.log(f"[{i+1}/{total}] 📧 Gönderiliyor → {mail_addr} ({tur})")
            self._set_status(f"Mail gönderiliyor: {i+1}/{total}")

            try:
                self._send_single_mail(outlook, mail_addr, subject, final_body)
                prev = u.get("durum", "")
                new_status = (prev + " | MAIL GÖNDERİLDİ").strip(" |")
                u["durum"] = new_status
                self._write_status_to_excel(i, new_status)
                self._update_tree_row(i, u)
                self.log(f"   ✅ Mail gönderildi.")
                self._add_status_row(u, "—", "✅ Gönderildi", "", "basarili")
                sent += 1
            except Exception as e:
                err_msg = str(e)[:120]
                self.log(f"   ❌ Mail hatası: {err_msg}")
                self._add_status_row(u, "—", "❌ Hata", f"Mail hatası: {err_msg}", "hata")
                # Excel'e de hata yaz
                prev = u.get("durum", "")
                new_status = (prev + " | MAIL HATASI").strip(" |")
                u["durum"] = new_status
                self._write_status_to_excel(i, new_status)
                self._update_tree_row(i, u)
                fail += 1

        self.log(f"🏁 Mail işlemi tamamlandı — Gönderilen: {sent}, Hata: {fail}")
        self._set_status(f"Mail tamamlandı — Gönderilen: {sent}, Hata: {fail}")
        
        if save_history and (sent + fail > 0):
            self._save_history("mail")
        self.is_running = False

    # ------------------------------------------------------------------
    # Tablo güncelleme
    # ------------------------------------------------------------------
    def _update_tree_row(self, index, u):
        def _update():
            children = self.tree.get_children()
            if index < len(children):
                iid = children[index]
                self.tree.item(iid, values=(
                    index + 1,
                    u["kullanici_adi"], u["eski_sifre"], u["yeni_sifre"],
                    u["bilgi_mail"], u["tur"], u["durum"]
                ))
        self.root.after(0, _update)

    def _add_status_row(self, u, sifre_d, mail_d, ayrinti, tag=""):
        """Durum ağacına yeni bir işlem satırı ekle."""
        def _do():
            timestamp = datetime.now().strftime("%H:%M:%S")
            item = self.status_tree.insert("", "end", values=(
                u["kullanici_adi"], u["tur"].upper(),
                sifre_d, mail_d, ayrinti, timestamp
            ), tags=(tag,) if tag else ())
            self.status_tree.see(item)
        self.root.after(0, _do)

    def _on_clear_status(self):
        """Gönderim durumu tablosunu temizle."""
        self._status_data.clear()
        for item in self.status_tree.get_children():
            self.status_tree.delete(item)
        self.log("🗑 Gönderim durumu tablosu temizlendi.")

    # ------------------------------------------------------------------
    # Buton komutları
    # ------------------------------------------------------------------
    # ------------------------------------------------------------------
    # GEÇMİŞ / LOGLAMA
    # ------------------------------------------------------------------
    def _save_history(self, op_type):
        """İşlem geçmişini kaydet (Excel + Log)."""
        if not self.file_path.get():
            return

        base_dir = os.path.expanduser("~/Documents/BYS Mail Otomasyon")
        sub_dirs = {
            "pw": "SifreDegistirme",
            "mail": "MailGonderme",
            "all": "HepsiniYap"
        }
        folder_name = sub_dirs.get(op_type, "Diger")
        target_dir = os.path.join(base_dir, folder_name)
        
        try:
            os.makedirs(target_dir, exist_ok=True)
            
            # Zaman damgası
            timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
            
            # Excel Kopyala
            src_excel = self.file_path.get()
            if os.path.exists(src_excel):
                dst_excel = os.path.join(target_dir, f"{timestamp}_Sonuc.xlsx")
                shutil.copy2(src_excel, dst_excel)
            
            # Log Kaydet
            log_content = self.log_area.get("1.0", tk.END)
            dst_log = os.path.join(target_dir, f"{timestamp}_Log.txt")
            with open(dst_log, "w", encoding="utf-8") as f:
                f.write(log_content)
                
            self.log(f"💾 Geçmiş kaydedildi: {folder_name}")
            
        except Exception as e:
            self.log(f"⚠️ Geçmiş kaydetme hatası: {e}")

    def _open_history_folder(self):
        """Geçmiş klasörünü aç."""
        path = os.path.expanduser("~/Documents/BYS Mail Otomasyon")
        if not os.path.exists(path):
            os.makedirs(path, exist_ok=True)
        os.startfile(path)

    def _check_ready(self):
        if self.is_running:
            messagebox.showwarning("Uyarı", "Zaten bir işlem devam ediyor.")
            return False
        if not self.users_data:
            messagebox.showwarning("Uyarı", "Önce Excel dosyasını yükleyin ve önizleyin.")
            return False
        return True

    def _on_reset_app(self):
        """Uygulamayı sıfırla/temizle."""
        if self.users_data or self.log_area.get("1.0", "end-1c"):
            if not messagebox.askyesno("Temizle", "Ekran temizlenecek ve veriler silinecek. Emin misiniz?"):
                return

        # Verileri temizle
        self.file_path.set("")
        self.users_data.clear()
        
        # UI temizle (Main Tree)
        for item in self.tree.get_children():
            self.tree.delete(item)
        # UI temizle (Status Log)
        for item in self.status_tree.get_children():
            self.status_tree.delete(item)
        
        self.log_area.delete("1.0", tk.END)
        self.preview_text.configure(state="normal")
        self.preview_text.delete("1.0", tk.END)
        self.preview_text.configure(state="disabled")
        
        # Ekleri temizle
        self.attachments.clear()
        self._refresh_attachments_ui()
        
        # CC temizle
        self.cc_address.set("")
        
        # Checkboxları varsayılana getir
        self.request_delivery.set(False)
        self.request_read.set(False)

        self._set_status("Hazır — Ekran temizlendi.")
        self.log("✨ Uygulama temizlendi.")

    def _on_change_passwords(self):
        if not self._check_ready():
            return
        if not messagebox.askyesno("Onay",
                f"{len(self.users_data)} kullanıcının şifresi değiştirilecek.\n"
                "Devam etmek istiyor musunuz?"):
            return
        threading.Thread(target=self._run_password_change, daemon=True).start()

    def _on_send_mails(self):
        if not self._check_ready():
            return
            
        # Bilinmeyen tür kontrolü
        unknown = sum(1 for u in self.users_data if u["tur"] == "bilinmiyor")
        if unknown:
            messagebox.showwarning("Uyarı",
                f"{unknown} kullanıcının türü tespit edilemedi ve mail gönderilemeyecek.\n"
                "Kullanıcı adında '_il_' veya 'ilce' geçmelidir.")

        # Detaylı Onay Dialogu
        total_user = len(self.users_data)
        sender = self.sender_account.get() or "Varsayılan"
        subject = self.email_subject.get() or "BYS Hesap Bilgileri"
        cc = self.cc_address.get() or "Yok"
        att_count = len(self.attachments)
        
        opts = []
        if self.request_delivery.get(): opts.append("İletildi Raporu")
        if self.request_read.get(): opts.append("Okundu Raporu")
        opts_str = ", ".join(opts) if opts else "Yok"
        
        confirm_msg = (
            f"📧 Mail Gönderim Özeti\n"
            f"─────────────────────────────\n"
            f"• Alıcı Sayısı:  {total_user}\n"
            f"• Gönderen:      {sender}\n"
            f"• Konu:          {subject}\n"
            f"• CC:            {cc}\n"
            f"• Ek Dosyalar:   {att_count} adet\n"
            f"• Seçenekler:    {opts_str}\n"
            f"─────────────────────────────\n\n"
            f"Mail gönderim işlemini başlatmak istiyor musunuz?"
        )
        
        if not messagebox.askyesno("Mail Gönderim Onayı", confirm_msg):
            return
            
        threading.Thread(target=self._run_mail_send, daemon=True).start()

    def _on_do_all(self):
        if not self._check_ready():
            return
        if not messagebox.askyesno("Onay",
                f"{len(self.users_data)} kullanıcı için:\n"
                "1) Şifre değiştirilecek\n"
                "2) Bilgilendirme maili gönderilecek\n\n"
                "Devam etmek istiyor musunuz?"):
            return

        def _combined():
            self._run_password_change(save_history=False)
            self._run_mail_send(save_history=False)
            self._save_history("all")

        threading.Thread(target=_combined, daemon=True).start()


# ===========================================================================
if __name__ == "__main__":
    root = tk.Tk()
    app = BYSOtomasyonApp(root)
    root.mainloop()

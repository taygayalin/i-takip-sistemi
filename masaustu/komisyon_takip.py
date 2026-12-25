#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Tali Komisyon Takip
====================
Sofis'ten (veya benzeri sigorta muhasebe programindan) alinan
"Police Raporu" Excel dosyalarini yukleyip veritabaninda saklayan ve
tali komisyon tutarini otomatik hesaplayan masaustu uygulamasi.

Hesaplama:
    Acente Komisyon Tutari = Net Prim x (Ac.Kom Orani / 100)
    Tali Komisyon Tutari   = Net Prim x (Tali Kom Orani / 100)

Donem (ay) tespiti:
    Her poliçe satirinin kendi "BaslamaTar" (baslama tarihi) sutunundaki
    aya gore otomatik olarak ilgili doneme eklenir (dosyanin ustundeki
    "Tanzim Tarihi" araligi KULLANILMAZ). Yani tek bir Excel dosyasinda
    farkli aylara ait baslama tarihli poliçeler varsa, program bunlari
    otomatik olarak doğru aylara ayirir.

    Her satir (Poliçe No + Başlama Tarihi + Net Prim) uclusune gore
    benzersiz kabul edilir -- Sofis raporlarinda ayni "Poliçe No" bazen
    ayni kisinin FARKLI araclarina/policelerine ait iki ayri satirda
    tekrar edebildigi icin (orn. ayni police no, farkli plaka/tarih),
    sadece Poliçe No'ya guvenmek yanlis birlestirmeye yol acabilir. Bu
    ucluyle eslesen bir satir tekrar yuklenirse kaydi GUNCELLER; eslesen
    satir yoksa yeni kayit olarak EKLER. Boylece bir donemin butun
    kayitlarini silip yeniden yazma riski olmadan, aylar ustune ekleme
    yapilabilir.

Police bitis hatirlatmasi (hatirlatma.py):
    Bitis = Baslama Tarihi + 1 yil. Bitimine N (varsayilan 15) gun veya daha az
    kalan policeler icin acilista uyari penceresi + Windows bildirimi + "Yaklasan
    Bitisler" sekmesi.

Telefon senkronu (bulut_senkron.py):
    Ozet veriler Firebase Firestore'a gonderilir, telefon uygulamasi
    (telefon_pwa/) gercek zamanli okur. Kurulum: KURULUM_FIREBASE.txt.

Veriler, uygulamanin (veya .exe'nin) bulundugu klasordeki "komisyon.db"
adli SQLite dosyasinda kalici olarak saklanir.

Bagimliliklar: openpyxl (pip install openpyxl). tkinter Python ile birlikte gelir.

EXE'YE CEVIRME (Windows, cmd):
    pip install openpyxl pyinstaller
    pyinstaller --onefile --noconsole --name TaliKomisyonTakip komisyon_takip.py
    -> dist\\TaliKomisyonTakip.exe olusur.
"""

import sys
import os
import re
import json
import queue
import sqlite3
import datetime
import threading
import traceback
from pathlib import Path

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

try:
    import openpyxl
except ImportError:
    openpyxl = None

import hatirlatma
import bulut_senkron
import sigortali
import isaretler

APP_TITLE = "Tali Komisyon Takip"

TR_MONTHS = {
    1: "Ocak", 2: "Şubat", 3: "Mart", 4: "Nisan", 5: "Mayıs", 6: "Haziran",
    7: "Temmuz", 8: "Ağustos", 9: "Eylül", 10: "Ekim", 11: "Kasım", 12: "Aralık",
}

COLUMN_MAP = {
    "ünvanı": "unvan",
    "unvani": "unvan",
    "poliçeno": "police_no",
    "policeno": "police_no",
    "netprim": "net_prim",
    "plaka": "plaka",
    "şirket": "sirket",
    "sirket": "sirket",
    "poliçe": "police_turu",
    "police": "police_turu",
    "başlamatar": "baslama_tarihi",
    "baslamatar": "baslama_tarihi",
    "ackomoranı": "ac_kom_orani",
    "ackomorani": "ac_kom_orani",
    "talikomoranı": "tali_kom_orani",
    "talikomorani": "tali_kom_orani",
}

# --------------------------------------------------------------------------
# Yardimci fonksiyonlar
# --------------------------------------------------------------------------

def get_base_dir() -> Path:
    """.exe'ye cevrildiginde exe'nin bulundugu klasor, aksi halde script klasoru."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


DB_PATH = get_base_dir() / "komisyon.db"
AYAR_PATH = get_base_dir() / "ayarlar.json"


def norm_key(s):
    if s is None:
        return ""
    s = str(s).strip().replace(" ", "").replace(".", "")
    return s.lower()


def to_float(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(".", "").replace(",", ".") if "," in str(v) else str(v).strip()
    try:
        return float(s)
    except ValueError:
        return None


def fmt_tl(v):
    if v is None:
        return ""
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def fmt_date(v):
    if v is None:
        return ""
    if isinstance(v, (datetime.datetime, datetime.date)):
        return v.strftime("%d.%m.%Y")
    return str(v)


TARIHSIZ_KODU = "9999-99"


def donem_kodu_for_value(v):
    """Bir hucre degerinden (datetime/date/str) 'YYYY-AA' donem kodu uretir.
    Tarih ayristirilamazsa None doner."""
    if v is None:
        return None
    if isinstance(v, (datetime.datetime, datetime.date)):
        return f"{v.year:04d}-{v.month:02d}"
    if isinstance(v, str):
        s = v.strip()
        m = re.match(r'^(\d{2})\.(\d{2})\.(\d{4})', s)
        if m:
            return f"{m.group(3)}-{m.group(2)}"
        m = re.match(r'^(\d{4})-(\d{2})', s)
        if m:
            return f"{m.group(1)}-{m.group(2)}"
    return None


def donem_adi_for_kodu(kodu):
    if kodu == TARIHSIZ_KODU:
        return "⚠ Tarihsiz / Belirsiz Poliçeler"
    try:
        y, m = kodu.split("-")
        return f"{TR_MONTHS[int(m)]} {y}"
    except Exception:
        return kodu


# --------------------------------------------------------------------------
# Veritabani
# --------------------------------------------------------------------------

def init_db():
    conn = sqlite3.connect(str(DB_PATH))
    conn.execute("""
        CREATE TABLE IF NOT EXISTS donemler (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            donem_kodu TEXT UNIQUE,
            donem_adi TEXT,
            aciklama TEXT,
            dosya_adi TEXT,
            yuklenme_zamani TEXT
        )
    """)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS policeler (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            donem_id INTEGER NOT NULL,
            unvan TEXT,
            police_no TEXT,
            net_prim REAL,
            plaka TEXT,
            sirket TEXT,
            police_turu TEXT,
            baslama_tarihi TEXT,
            ac_kom_orani REAL,
            tali_kom_orani REAL,
            ac_komisyon_tutari REAL,
            tali_komisyon_tutari REAL,
            FOREIGN KEY (donem_id) REFERENCES donemler(id) ON DELETE CASCADE
        )
    """)
    isaretler.tablo_olustur(conn)
    conn.commit()
    return conn


# --------------------------------------------------------------------------
# Excel okuma
# --------------------------------------------------------------------------

class ParseError(Exception):
    pass


def find_header_row(ws):
    """'Poliçe No' ve 'Net Prim' basliklarinin oldugu satiri bulur."""
    max_scan = min(20, ws.max_row)
    for r in range(1, max_scan + 1):
        row_vals = [ws.cell(row=r, column=c).value for c in range(1, ws.max_column + 1)]
        keys = [norm_key(v) for v in row_vals]
        if ("policeno" in keys or "poliçeno" in keys) and "netprim" in keys:
            return r, row_vals
    return None, None


def parse_excel(path):
    """Excel dosyasini okuyup poliçe satirlarinin listesini dondurur.
    Donem/ay bilgisi burada belirlenmez; her satirin kendi baslama
    tarihine gore hangi doneme ait oldugu, App.on_yukle icinde
    donem_kodu_for_value() ile hesaplanir."""
    if openpyxl is None:
        raise ParseError("openpyxl kutuphanesi kurulu degil. 'pip install openpyxl' calistirin.")

    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active

    header_row, header_vals = find_header_row(ws)
    if header_row is None:
        raise ParseError(
            "Excel dosyasinda 'Poliçe No' ve 'Net Prim' basliklari bulunamadi.\n"
            "Bu dosya beklenen Sofis komisyon listesi formatinda olmayabilir."
        )

    col_field = {}
    for idx, val in enumerate(header_vals, start=1):
        key = norm_key(val)
        field = COLUMN_MAP.get(key)
        if field and field not in col_field.values():
            col_field[idx] = field

    required = {"police_no", "net_prim", "tali_kom_orani", "baslama_tarihi"}
    found_fields = set(col_field.values())
    missing = required - found_fields
    if missing:
        raise ParseError(
            "Beklenen sutunlar bulunamadi: " + ", ".join(sorted(missing)) +
            "\nBulunan basliklar: " + ", ".join(str(v) for v in header_vals if v)
        )

    rows = []
    for r in range(header_row + 1, ws.max_row + 1):
        row_data = {f: None for f in COLUMN_MAP.values()}
        any_val = False
        for c, field in col_field.items():
            v = ws.cell(row=r, column=c).value
            row_data[field] = v
            if v is not None and str(v).strip() != "":
                any_val = True
        if not any_val:
            continue
        if row_data.get("police_no") is None:
            continue

        net_prim = to_float(row_data.get("net_prim"))
        ac_oran = to_float(row_data.get("ac_kom_orani"))
        tali_oran = to_float(row_data.get("tali_kom_orani"))

        ac_tutar = round(net_prim * ac_oran / 100.0, 2) if (net_prim is not None and ac_oran is not None) else None
        tali_tutar = round(net_prim * tali_oran / 100.0, 2) if (net_prim is not None and tali_oran is not None) else None

        rows.append({
            "unvan": (row_data.get("unvan") or "").strip() if isinstance(row_data.get("unvan"), str) else row_data.get("unvan"),
            "police_no": str(row_data.get("police_no")).strip(),
            "net_prim": net_prim,
            "plaka": row_data.get("plaka"),
            "sirket": row_data.get("sirket"),
            "police_turu": row_data.get("police_turu"),
            "baslama_tarihi": row_data.get("baslama_tarihi"),
            "ac_kom_orani": ac_oran,
            "tali_kom_orani": tali_oran,
            "ac_komisyon_tutari": ac_tutar,
            "tali_komisyon_tutari": tali_tutar,
        })

    if not rows:
        raise ParseError("Dosyada islenecek poliçe satiri bulunamadi.")

    return rows


# --------------------------------------------------------------------------
# Ana uygulama
# --------------------------------------------------------------------------

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1200x650")

        self.conn = init_db()
        self.current_donem_ids = None  # None => "Tüm Dönemler"; aksi halde secili donem id listesi

        # Ayarlar (esik gun, bulut baglantisi) - ayarlar.json
        self.ayarlar = bulut_senkron.ayar_yukle(AYAR_PATH)
        self.esik_gun = int(self.ayarlar.get("esik_gun", hatirlatma.VARSAYILAN_ESIK_GUN))
        # Yenilenmeyen (tek seferlik) poliçe türleri: hatırlatmaya hiç girmez. Varsayılan: seyahat.
        self.haric_turler = [str(x) for x in self.ayarlar.get("haric_turler", ["SEYAHAT"])]
        self._yaklasan_son = {}
        self._sync_kuyruk = queue.Queue()
        self._sync_calisiyor = False
        self._sync_bekliyor = False
        self._son_bildirim_tarihi = None

        self._build_ui()
        self._refresh_donem_list()
        self._refresh_yaklasan()
        self._refresh_sigortalilar()

        self.after(400, self._sync_poll)
        self.after(5000, self._isaret_dongusu)
        self.after(600, self._acilis_kontrolu)
        self.after(3600 * 1000, self._saatlik_kontrol)

    # ---------------- UI kurulumu ----------------

    def _build_ui(self):
        toolbar = ttk.Frame(self, padding=8)
        toolbar.pack(side=tk.TOP, fill=tk.X)

        ttk.Button(toolbar, text="📂 Excel Yükle (Ay Ekle)", command=self.on_yukle).pack(side=tk.LEFT, padx=4)
        ttk.Button(toolbar, text="🗑 Seçili Dönemleri Sil", command=self.on_sil).pack(side=tk.LEFT, padx=4)
        ttk.Button(toolbar, text="⬇ Excel'e Aktar (Seçili)", command=self.on_export_secili).pack(side=tk.LEFT, padx=4)
        ttk.Button(toolbar, text="⬇ Excel'e Aktar (Tüm Dönemler)", command=self.on_export_tumu).pack(side=tk.LEFT, padx=4)
        ttk.Button(toolbar, text="⚙ Bulut Ayarları", command=self.on_bulut_ayarlari).pack(side=tk.RIGHT, padx=4)
        ttk.Button(toolbar, text="☁ Telefona Gönder", command=lambda: self._sync_baslat(manuel=True)).pack(side=tk.RIGHT, padx=4)

        body = ttk.Frame(self)
        body.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=8, pady=4)

        # Sol panel: donem listesi
        left = ttk.Frame(body, width=280)
        left.pack(side=tk.LEFT, fill=tk.Y)
        left.pack_propagate(False)

        ttk.Label(left, text="Dönemler", font=("", 10, "bold")).pack(anchor="w", pady=(0, 4))
        ttk.Label(left, text="(Ctrl/Shift ile birden fazla seçebilirsiniz)",
                  font=("", 8), foreground="#666").pack(anchor="w", pady=(0, 4))
        self.donem_listbox = tk.Listbox(left, exportselection=False, selectmode=tk.EXTENDED)
        self.donem_listbox.pack(fill=tk.BOTH, expand=True)
        self.donem_listbox.bind("<<ListboxSelect>>", self.on_donem_select)

        # Sag panel: sekmeler
        right = ttk.Frame(body)
        right.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(8, 0))

        self.notebook = ttk.Notebook(right)
        self.notebook.pack(fill=tk.BOTH, expand=True)

        # Detay sekmesi
        detay_frame = ttk.Frame(self.notebook)
        self.notebook.add(detay_frame, text="Poliçe Detayı")

        cols = ("unvan", "police_no", "sirket", "police_turu", "baslama", "net_prim",
                "ac_oran", "ac_tutar", "tali_oran", "tali_tutar")
        headers = {
            "unvan": "Ünvanı", "police_no": "Poliçe No", "sirket": "Şirket",
            "police_turu": "Poliçe Türü", "baslama": "Başlama Tar.", "net_prim": "Net Prim",
            "ac_oran": "Ac.Kom %", "ac_tutar": "Ac.Komisyon", "tali_oran": "Tali Kom %",
            "tali_tutar": "Tali Komisyon",
        }
        self.tree = ttk.Treeview(detay_frame, columns=cols, show="headings")
        for c in cols:
            self.tree.heading(c, text=headers[c])
            width = 160 if c == "unvan" else 100
            anchor = "w" if c in ("unvan", "police_no", "sirket", "police_turu") else "e"
            self.tree.column(c, width=width, anchor=anchor)
        vsb = ttk.Scrollbar(detay_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.LEFT, fill=tk.Y)

        # Ozet sekmesi
        ozet_frame = ttk.Frame(self.notebook)
        self.notebook.add(ozet_frame, text="Özet (Şirket / Tür)")

        ttk.Label(ozet_frame, text="Şirket bazında toplam", font=("", 9, "bold")).pack(anchor="w", padx=8, pady=(8, 2))
        self.tree_sirket = ttk.Treeview(ozet_frame, columns=("sirket", "adet", "net_prim", "ac_tutar", "tali_tutar"),
                                         show="headings", height=8)
        for c, t, w in [("sirket", "Şirket", 160), ("adet", "Poliçe Adedi", 100),
                        ("net_prim", "Net Prim", 120), ("ac_tutar", "Ac.Komisyon", 120),
                        ("tali_tutar", "Tali Komisyon", 120)]:
            self.tree_sirket.heading(c, text=t)
            self.tree_sirket.column(c, width=w, anchor="e" if c != "sirket" else "w")
        self.tree_sirket.pack(fill=tk.X, padx=8, pady=(0, 8))

        ttk.Label(ozet_frame, text="Poliçe türü bazında toplam", font=("", 9, "bold")).pack(anchor="w", padx=8, pady=(8, 2))
        self.tree_turu = ttk.Treeview(ozet_frame, columns=("turu", "adet", "net_prim", "ac_tutar", "tali_tutar"),
                                       show="headings", height=8)
        for c, t, w in [("turu", "Poliçe Türü", 160), ("adet", "Poliçe Adedi", 100),
                        ("net_prim", "Net Prim", 120), ("ac_tutar", "Ac.Komisyon", 120),
                        ("tali_tutar", "Tali Komisyon", 120)]:
            self.tree_turu.heading(c, text=t)
            self.tree_turu.column(c, width=w, anchor="e" if c != "turu" else "w")
        self.tree_turu.pack(fill=tk.X, padx=8, pady=(0, 8))

        # Aylik Ozet sekmesi
        aylik_frame = ttk.Frame(self.notebook)
        self.notebook.add(aylik_frame, text="Aylık Özet")

        ttk.Label(aylik_frame, text="Her ayın (dönemin) toplamları — bir satıra çift tıklayınca o dönem sol listede seçilir",
                  font=("", 9)).pack(anchor="w", padx=8, pady=(8, 4))
        self.tree_aylik = ttk.Treeview(
            aylik_frame, columns=("donem", "adet", "net_prim", "ac_tutar", "tali_tutar"),
            show="headings"
        )
        for c, t, w in [("donem", "Dönem (Ay)", 180), ("adet", "Poliçe Adedi", 110),
                        ("net_prim", "Net Prim", 130), ("ac_tutar", "Ac.Komisyon", 130),
                        ("tali_tutar", "Tali Komisyon", 130)]:
            self.tree_aylik.heading(c, text=t)
            self.tree_aylik.column(c, width=w, anchor="e" if c != "donem" else "w")
        self.tree_aylik.pack(fill=tk.BOTH, expand=True, padx=8, pady=(0, 8))
        self.tree_aylik.bind("<Double-1>", self.on_aylik_ozet_double_click)

        # Yillik Ozet sekmesi
        yillik_frame = ttk.Frame(self.notebook)
        self.notebook.add(yillik_frame, text="Yıllık Özet")

        ttk.Label(yillik_frame, text="Yıl bazında toplamlar — bir satıra çift tıklayınca o yılın tüm ayları sol listede seçilir",
                  font=("", 9)).pack(anchor="w", padx=8, pady=(8, 4))
        self.tree_yillik = ttk.Treeview(
            yillik_frame, columns=("yil", "adet", "net_prim", "ac_tutar", "tali_tutar"),
            show="headings"
        )
        for c, t, w in [("yil", "Yıl", 180), ("adet", "Poliçe Adedi", 110),
                        ("net_prim", "Net Prim", 130), ("ac_tutar", "Ac.Komisyon", 130),
                        ("tali_tutar", "Tali Komisyon", 130)]:
            self.tree_yillik.heading(c, text=t)
            self.tree_yillik.column(c, width=w, anchor="e" if c != "yil" else "w")
        self.tree_yillik.pack(fill=tk.BOTH, expand=True, padx=8, pady=(0, 8))
        self.tree_yillik.bind("<Double-1>", self.on_yillik_ozet_double_click)

        # Yaklasan Bitisler sekmesi
        self.yaklasan_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.yaklasan_frame, text="⏰ Yaklaşan Bitişler")

        ust = ttk.Frame(self.yaklasan_frame)
        ust.pack(fill=tk.X, padx=8, pady=(8, 4))
        ttk.Label(ust, text="Bitimine kaç gün kala göster/uyar:").pack(side=tk.LEFT)
        self.esik_var = tk.IntVar(value=self.esik_gun)
        sp = ttk.Spinbox(ust, from_=1, to=90, width=4, textvariable=self.esik_var, command=self._esik_degisti)
        sp.pack(side=tk.LEFT, padx=(6, 12))
        sp.bind("<Return>", lambda e: self._esik_degisti())
        sp.bind("<FocusOut>", lambda e: self._esik_degisti())
        self.yenilenen_gizle_var = tk.BooleanVar(value=bool(self.ayarlar.get("yenilenen_gizle", True)))
        ttk.Checkbutton(ust, text="Yenilenenleri gizle", variable=self.yenilenen_gizle_var,
                        command=self._esik_degisti).pack(side=tk.LEFT)
        self.yaklasan_ozet_label = ttk.Label(ust, text="", font=("", 9, "bold"))
        self.yaklasan_ozet_label.pack(side=tk.RIGHT)

        ust2 = ttk.Frame(self.yaklasan_frame)
        ust2.pack(fill=tk.X, padx=8, pady=(0, 4))
        ttk.Button(ust2, text="✔ Seçiliyi Yenilendi / Yenilenmedi yap",
                   command=self._yenilendi_secili).pack(side=tk.LEFT)
        ttk.Button(ust2, text="⚙ Yenilenmeyen Türler…", command=self.on_haric_turler).pack(side=tk.LEFT, padx=8)
        self.haric_label = ttk.Label(ust2, text="", font=("", 8), foreground="#666")
        self.haric_label.pack(side=tk.LEFT)

        ttk.Label(self.yaklasan_frame,
                  text="Bitiş tarihi = Başlama tarihi + 1 yıl. İptal (eksi prim) satırları ve yenilenmiş poliçeler "
                       "varsayılan olarak listelenmez. Soldaki kutuya (☐) tıklayarak 'Yenilendi' işaretleyin; "
                       "tekrar tıklarsanız geri alırsınız.", font=("", 8), foreground="#666").pack(anchor="w", padx=8)

        ycols = ("kalan", "bitis", "unvan", "police_no", "plaka", "sirket", "tur", "baslama", "net_prim", "durum")
        yhead = {"kalan": "Kalan Gün", "bitis": "Bitiş", "unvan": "Ünvanı", "police_no": "Poliçe No",
                 "plaka": "Plaka", "sirket": "Şirket", "tur": "Poliçe Türü", "baslama": "Başlama",
                 "net_prim": "Net Prim", "durum": "Durum"}
        self.tree_yaklasan = ttk.Treeview(self.yaklasan_frame, columns=ycols, show="tree headings",
                                          selectmode="extended")
        self.tree_yaklasan.heading("#0", text="Yenilendi")
        self.tree_yaklasan.column("#0", width=80, minwidth=70, stretch=False, anchor="center")
        self.tree_yaklasan.bind("<Button-1>", self._yaklasan_tikla)
        self.tree_yaklasan.bind("<space>", lambda e: (self._yenilendi_secili(), "break")[1])
        for c in ycols:
            self.tree_yaklasan.heading(c, text=yhead[c])
            self.tree_yaklasan.column(c, width=170 if c == "unvan" else 95,
                                      anchor="w" if c in ("unvan", "police_no", "plaka", "sirket", "tur", "durum") else "e")
        self.tree_yaklasan.tag_configure("kritik", background="#f8d7da")
        self.tree_yaklasan.tag_configure("uyari", background="#ffe5b4")
        self.tree_yaklasan.tag_configure("normal", background="#fff8d6")
        self.tree_yaklasan.tag_configure("yenilendi", foreground="#888")
        yvsb = ttk.Scrollbar(self.yaklasan_frame, orient="vertical", command=self.tree_yaklasan.yview)
        self.tree_yaklasan.configure(yscrollcommand=yvsb.set)
        yvsb.pack(side=tk.RIGHT, fill=tk.Y, pady=(0, 8))
        self.tree_yaklasan.pack(fill=tk.BOTH, expand=True, padx=(8, 0), pady=(0, 8))

        # Sigortalilar sekmesi (en sona eklenir; onceki sekme sirasi degismez)
        sg = ttk.Frame(self.notebook)
        self.notebook.add(sg, text="👥 Sigortalılar")
        sust = ttk.Frame(sg)
        sust.pack(fill=tk.X, padx=8, pady=(8, 4))
        ttk.Label(sust, text="Ara (ad, plaka, poliçe no):").pack(side=tk.LEFT)
        self.sigortali_ara_var = tk.StringVar()
        ent = ttk.Entry(sust, textvariable=self.sigortali_ara_var, width=28)
        ent.pack(side=tk.LEFT, padx=(6, 10))
        self.sigortali_ara_var.trace_add("write", lambda *_: self._refresh_sigortalilar())
        ttk.Button(sust, text="Tümünü aç", command=lambda: self._sigortali_ac_kapa(True)).pack(side=tk.LEFT, padx=2)
        ttk.Button(sust, text="Tümünü kapat", command=lambda: self._sigortali_ac_kapa(False)).pack(side=tk.LEFT, padx=2)
        self.sigortali_ozet_label = ttk.Label(sust, text="", font=("", 9, "bold"))
        self.sigortali_ozet_label.pack(side=tk.RIGHT)
        ttk.Label(sg, text="Tüm dönemlerdeki poliçeler, sigortalı adına göre gruplanır; her grubun içinde Başlama "
                           "Tarihi'ne göre eskiden yeniye sıralanır. Bitiş = Başlama + 1 yıl.",
                  font=("", 8), foreground="#666").pack(anchor="w", padx=8)
        scols = ("bitis", "sirket", "tur", "plaka", "police_no", "net_prim", "tali")
        shead = {"bitis": "Bitiş", "sirket": "Şirket", "tur": "Poliçe Türü", "plaka": "Plaka",
                 "police_no": "Poliçe No", "net_prim": "Net Prim", "tali": "Tali Komisyon"}
        self.tree_sigortali = ttk.Treeview(sg, columns=scols, show="tree headings")
        self.tree_sigortali.heading("#0", text="Sigortalı  /  Başlama Tarihi")
        self.tree_sigortali.column("#0", width=330, anchor="w")
        for c in scols:
            self.tree_sigortali.heading(c, text=shead[c])
            self.tree_sigortali.column(c, width=100 if c in ("bitis", "net_prim", "tali") else 110,
                                       anchor="e" if c in ("net_prim", "tali", "bitis") else "w")
        self.tree_sigortali.tag_configure("grup", background="#e8eefc", font=("", 9, "bold"))
        self.tree_sigortali.tag_configure("eksi", foreground="#b00020")
        ssb = ttk.Scrollbar(sg, orient="vertical", command=self.tree_sigortali.yview)
        self.tree_sigortali.configure(yscrollcommand=ssb.set)
        ssb.pack(side=tk.RIGHT, fill=tk.Y, pady=(0, 8))
        self.tree_sigortali.pack(fill=tk.BOTH, expand=True, padx=(8, 0), pady=(0, 8))

        # Alt toplam cubugu
        bottom = ttk.Frame(self, padding=8, relief="groove")
        bottom.pack(side=tk.BOTTOM, fill=tk.X)
        self.cloud_var = tk.StringVar(value=self._bulut_durum_metni())
        ttk.Label(bottom, textvariable=self.cloud_var, font=("", 9)).pack(side=tk.LEFT)
        self.total_label = ttk.Label(bottom, text="", font=("", 10, "bold"))
        self.total_label.pack(side=tk.RIGHT)

    # ---------------- Veri yukleme / listeleme ----------------

    def _refresh_donem_list(self, select_donem_id=None, select_donem_ids=None):
        self.donem_listbox.delete(0, tk.END)
        self.donem_ids = []

        self.donem_listbox.insert(tk.END, "📊 TÜM DÖNEMLER")
        self.donem_ids.append(None)

        cur = self.conn.execute(
            "SELECT id, donem_kodu, donem_adi, aciklama FROM donemler ORDER BY donem_kodu"
        )
        rows = cur.fetchall()

        if select_donem_ids is not None:
            wanted = set(select_donem_ids)
        elif select_donem_id is not None:
            wanted = {select_donem_id}
        else:
            wanted = None

        sel_indexes = []
        for i, (did, kod, ad, aciklama) in enumerate(rows, start=1):
            label = ad or kod or f"Dönem {did}"
            if aciklama:
                label += f"  ({aciklama})"
            self.donem_listbox.insert(tk.END, label)
            self.donem_ids.append(did)
            if wanted is not None and did in wanted:
                sel_indexes.append(i)

        if not sel_indexes:
            sel_indexes = [0]  # "TÜM DÖNEMLER"

        for idx in sel_indexes:
            self.donem_listbox.selection_set(idx)

        if sel_indexes == [0]:
            self.current_donem_ids = None
        else:
            self.current_donem_ids = [self.donem_ids[i] for i in sel_indexes]

        self._refresh_view()

    def on_donem_select(self, event=None):
        sel = self.donem_listbox.curselection()
        if not sel:
            return
        ids = [self.donem_ids[i] for i in sel]
        if 0 in sel or None in ids:
            # "TÜM DÖNEMLER" secildiyse (tek basina veya digerleriyle birlikte) hepsini goster
            self.current_donem_ids = None
        else:
            self.current_donem_ids = ids
        self._refresh_view()

    def _fetch_rows(self, donem_ids):
        if donem_ids is None:
            cur = self.conn.execute("""
                SELECT unvan, police_no, sirket, police_turu, baslama_tarihi, net_prim,
                       ac_kom_orani, ac_komisyon_tutari, tali_kom_orani, tali_komisyon_tutari
                FROM policeler
            """)
        else:
            placeholders = ",".join("?" for _ in donem_ids)
            cur = self.conn.execute(f"""
                SELECT unvan, police_no, sirket, police_turu, baslama_tarihi, net_prim,
                       ac_kom_orani, ac_komisyon_tutari, tali_kom_orani, tali_komisyon_tutari
                FROM policeler WHERE donem_id IN ({placeholders})
            """, list(donem_ids))
        return cur.fetchall()

    def _refresh_view(self):
        rows = self._fetch_rows(self.current_donem_ids)

        for item in self.tree.get_children():
            self.tree.delete(item)

        total_net = 0.0
        total_ac = 0.0
        total_tali = 0.0
        by_sirket = {}
        by_turu = {}

        for (unvan, pno, sirket, turu, bas, net_prim, ac_oran, ac_tutar, tali_oran, tali_tutar) in rows:
            self.tree.insert("", tk.END, values=(
                unvan or "", pno or "", sirket or "", turu or "",
                fmt_date(bas), fmt_tl(net_prim),
                f"{ac_oran:g}" if ac_oran is not None else "",
                fmt_tl(ac_tutar),
                f"{tali_oran:g}" if tali_oran is not None else "",
                fmt_tl(tali_tutar),
            ))
            total_net += net_prim or 0.0
            total_ac += ac_tutar or 0.0
            total_tali += tali_tutar or 0.0

            sk = sirket or "(Belirsiz)"
            d = by_sirket.setdefault(sk, {"adet": 0, "net": 0.0, "ac": 0.0, "tali": 0.0})
            d["adet"] += 1
            d["net"] += net_prim or 0.0
            d["ac"] += ac_tutar or 0.0
            d["tali"] += tali_tutar or 0.0

            tk_ = turu or "(Belirsiz)"
            d2 = by_turu.setdefault(tk_, {"adet": 0, "net": 0.0, "ac": 0.0, "tali": 0.0})
            d2["adet"] += 1
            d2["net"] += net_prim or 0.0
            d2["ac"] += ac_tutar or 0.0
            d2["tali"] += tali_tutar or 0.0

        for item in self.tree_sirket.get_children():
            self.tree_sirket.delete(item)
        for sk, d in sorted(by_sirket.items()):
            self.tree_sirket.insert("", tk.END, values=(sk, d["adet"], fmt_tl(d["net"]), fmt_tl(d["ac"]), fmt_tl(d["tali"])))

        for item in self.tree_turu.get_children():
            self.tree_turu.delete(item)
        for tk_, d in sorted(by_turu.items()):
            self.tree_turu.insert("", tk.END, values=(tk_, d["adet"], fmt_tl(d["net"]), fmt_tl(d["ac"]), fmt_tl(d["tali"])))

        self.total_label.config(
            text=(f"Poliçe Adedi: {len(rows)}    |    Toplam Net Prim: {fmt_tl(total_net)} TL    |    "
                  f"Toplam Ac.Komisyon: {fmt_tl(total_ac)} TL    |    Toplam Tali Komisyon: {fmt_tl(total_tali)} TL")
        )

        self._refresh_aylik_ozet()
        self._refresh_yillik_ozet()

    def _refresh_aylik_ozet(self):
        for item in self.tree_aylik.get_children():
            self.tree_aylik.delete(item)

        cur = self.conn.execute("""
            SELECT d.id, d.donem_kodu, d.donem_adi,
                   COUNT(p.id), COALESCE(SUM(p.net_prim), 0),
                   COALESCE(SUM(p.ac_komisyon_tutari), 0), COALESCE(SUM(p.tali_komisyon_tutari), 0)
            FROM donemler d
            LEFT JOIN policeler p ON p.donem_id = d.id
            GROUP BY d.id
            ORDER BY d.donem_kodu
        """)
        toplam_adet = 0
        toplam_net = toplam_ac = toplam_tali = 0.0
        self._aylik_donem_id_by_item = {}
        for did, kod, ad, adet, net_prim, ac_tutar, tali_tutar in cur.fetchall():
            item = self.tree_aylik.insert("", tk.END, values=(
                ad or kod, adet, fmt_tl(net_prim), fmt_tl(ac_tutar), fmt_tl(tali_tutar)
            ))
            self._aylik_donem_id_by_item[item] = did
            toplam_adet += adet
            toplam_net += net_prim
            toplam_ac += ac_tutar
            toplam_tali += tali_tutar

        self.tree_aylik.insert("", tk.END, values=(
            "TOPLAM", toplam_adet, fmt_tl(toplam_net), fmt_tl(toplam_ac), fmt_tl(toplam_tali)
        ), tags=("toplam",))
        self.tree_aylik.tag_configure("toplam", font=("", 9, "bold"))

    def _refresh_yillik_ozet(self):
        for item in self.tree_yillik.get_children():
            self.tree_yillik.delete(item)

        cur = self.conn.execute("""
            SELECT substr(d.donem_kodu, 1, 4) AS yil,
                   COUNT(p.id), COALESCE(SUM(p.net_prim), 0),
                   COALESCE(SUM(p.ac_komisyon_tutari), 0), COALESCE(SUM(p.tali_komisyon_tutari), 0)
            FROM donemler d
            LEFT JOIN policeler p ON p.donem_id = d.id
            GROUP BY yil
            ORDER BY yil
        """)
        toplam_adet = 0
        toplam_net = toplam_ac = toplam_tali = 0.0
        self._yillik_year_by_item = {}
        for yil, adet, net_prim, ac_tutar, tali_tutar in cur.fetchall():
            label = "⚠ Tarihsiz" if yil == "9999" else yil
            item = self.tree_yillik.insert("", tk.END, values=(
                label, adet, fmt_tl(net_prim), fmt_tl(ac_tutar), fmt_tl(tali_tutar)
            ))
            self._yillik_year_by_item[item] = yil
            toplam_adet += adet
            toplam_net += net_prim
            toplam_ac += ac_tutar
            toplam_tali += tali_tutar

        self.tree_yillik.insert("", tk.END, values=(
            "TOPLAM", toplam_adet, fmt_tl(toplam_net), fmt_tl(toplam_ac), fmt_tl(toplam_tali)
        ), tags=("toplam",))
        self.tree_yillik.tag_configure("toplam", font=("", 9, "bold"))

    def on_aylik_ozet_double_click(self, event=None):
        item = self.tree_aylik.identify_row(event.y) if event else None
        if not item or item not in getattr(self, "_aylik_donem_id_by_item", {}):
            return
        donem_id = self._aylik_donem_id_by_item[item]
        self._refresh_donem_list(select_donem_id=donem_id)
        self.notebook.select(0)  # Poliçe Detayı sekmesi

    def on_yillik_ozet_double_click(self, event=None):
        item = self.tree_yillik.identify_row(event.y) if event else None
        if not item or item not in getattr(self, "_yillik_year_by_item", {}):
            return
        yil = self._yillik_year_by_item[item]
        ids = [row[0] for row in self.conn.execute(
            "SELECT id FROM donemler WHERE substr(donem_kodu, 1, 4) = ?", (yil,)
        ).fetchall()]
        if not ids:
            return
        self._refresh_donem_list(select_donem_ids=ids)
        self.notebook.select(0)  # Poliçe Detayı sekmesi

    # ---------------- Islemler ----------------

    def _get_or_create_donem(self, donem_kodu):
        row = self.conn.execute("SELECT id FROM donemler WHERE donem_kodu=?", (donem_kodu,)).fetchone()
        if row:
            return row[0]
        cur = self.conn.execute(
            "INSERT INTO donemler (donem_kodu, donem_adi) VALUES (?, ?)",
            (donem_kodu, donem_adi_for_kodu(donem_kodu))
        )
        return cur.lastrowid

    def on_yukle(self):
        path = filedialog.askopenfilename(
            title="Komisyon listesi Excel dosyasını seçin",
            filetypes=[("Excel dosyaları", "*.xlsx *.xlsm"), ("Tüm dosyalar", "*.*")],
        )
        if not path:
            return
        try:
            rows = parse_excel(path)
        except ParseError as e:
            messagebox.showerror(APP_TITLE, str(e))
            return
        except Exception as e:
            messagebox.showerror(APP_TITLE, f"Dosya okunurken hata oluştu:\n{e}\n\n{traceback.format_exc()}")
            return

        now_iso = datetime.datetime.now().isoformat()
        fname = os.path.basename(path)

        inserted = 0
        updated = 0
        tarihsiz_count = 0
        donem_counts = {}  # donem_id -> bu dosyadan gelen satir sayisi

        for r in rows:
            donem_kodu = donem_kodu_for_value(r["baslama_tarihi"])
            if donem_kodu is None:
                donem_kodu = TARIHSIZ_KODU
                tarihsiz_count += 1
            donem_id = self._get_or_create_donem(donem_kodu)
            donem_counts[donem_id] = donem_counts.get(donem_id, 0) + 1

            params = (
                donem_id, r["unvan"], r["police_no"], r["net_prim"], r["plaka"], r["sirket"], r["police_turu"],
                fmt_date(r["baslama_tarihi"]) if r["baslama_tarihi"] else None,
                r["ac_kom_orani"], r["tali_kom_orani"], r["ac_komisyon_tutari"], r["tali_komisyon_tutari"],
            )

            baslama_str = fmt_date(r["baslama_tarihi"]) if r["baslama_tarihi"] else None
            net_prim_val = r["net_prim"] if r["net_prim"] is not None else 0.0
            if baslama_str is not None:
                existing = self.conn.execute(
                    """SELECT id FROM policeler
                       WHERE police_no = ? AND baslama_tarihi = ? AND ABS(net_prim - ?) < 0.005""",
                    (r["police_no"], baslama_str, net_prim_val)
                ).fetchone()
            else:
                existing = self.conn.execute(
                    """SELECT id FROM policeler
                       WHERE police_no = ? AND baslama_tarihi IS NULL AND ABS(net_prim - ?) < 0.005""",
                    (r["police_no"], net_prim_val)
                ).fetchone()

            if existing:
                self.conn.execute("""
                    UPDATE policeler
                       SET donem_id=?, unvan=?, police_no=?, net_prim=?, plaka=?, sirket=?, police_turu=?,
                           baslama_tarihi=?, ac_kom_orani=?, tali_kom_orani=?,
                           ac_komisyon_tutari=?, tali_komisyon_tutari=?
                     WHERE id=?
                """, params + (existing[0],))
                updated += 1
            else:
                self.conn.execute("""
                    INSERT INTO policeler (donem_id, unvan, police_no, net_prim, plaka, sirket, police_turu,
                                            baslama_tarihi, ac_kom_orani, tali_kom_orani,
                                            ac_komisyon_tutari, tali_komisyon_tutari)
                    VALUES (?,?,?,?,?,?,?,?,?,?,?,?)
                """, params)
                inserted += 1

        for donem_id in donem_counts:
            self.conn.execute(
                "UPDATE donemler SET dosya_adi=?, yuklenme_zamani=? WHERE id=?",
                (fname, now_iso, donem_id)
            )
        self.conn.commit()

        detay_satirlari = []
        for donem_id, cnt in sorted(donem_counts.items(), key=lambda kv: self._donem_kodu_of(kv[0])):
            ad = self.conn.execute("SELECT donem_adi FROM donemler WHERE id=?", (donem_id,)).fetchone()[0]
            detay_satirlari.append(f"   • {ad}: {cnt} satır")

        msg = (
            f"{len(rows)} poliçe satırı işlendi.\n"
            f"({inserted} yeni eklendi, {updated} güncellendi)\n\n"
            f"Etkilenen dönemler (başlama tarihine göre):\n" + "\n".join(detay_satirlari)
        )
        if tarihsiz_count:
            msg += (f"\n\n⚠ {tarihsiz_count} satırın başlama tarihi okunamadı, "
                    f"'Tarihsiz / Belirsiz Poliçeler' dönemine eklendi. Lütfen kontrol edin.")

        messagebox.showinfo(APP_TITLE, msg)
        self._refresh_donem_list(select_donem_ids=list(donem_counts.keys()))
        self._veri_degisti()

    def _donem_kodu_of(self, donem_id):
        row = self.conn.execute("SELECT donem_kodu FROM donemler WHERE id=?", (donem_id,)).fetchone()
        return row[0] if row else ""

    def on_sil(self):
        if not self.current_donem_ids:
            messagebox.showwarning(APP_TITLE, "Lütfen silinecek bir veya birden fazla dönem seçin (Tüm Dönemler tek başına silinemez).")
            return
        isimler = []
        for did in self.current_donem_ids:
            row = self.conn.execute("SELECT donem_adi, donem_kodu FROM donemler WHERE id=?", (did,)).fetchone()
            isimler.append(row[0] or row[1])
        liste = "\n".join(f"   • {ad}" for ad in isimler)
        if not messagebox.askyesno(
            APP_TITLE,
            f"Aşağıdaki {len(isimler)} dönem ve tüm poliçe kayıtları silinsin mi?\n\n{liste}"
        ):
            return
        for did in self.current_donem_ids:
            self.conn.execute("DELETE FROM policeler WHERE donem_id=?", (did,))
            self.conn.execute("DELETE FROM donemler WHERE id=?", (did,))
        self.conn.commit()
        self._refresh_donem_list()
        self._veri_degisti()

    def _export_rows(self, donem_ids, path, title):
        rows = self._fetch_rows(donem_ids)
        if not rows:
            messagebox.showwarning(APP_TITLE, "Aktarılacak veri yok.")
            return

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Komisyon"
        headers = ["Ünvanı", "Poliçe No", "Şirket", "Poliçe Türü", "Başlama Tarihi", "Net Prim",
                   "Ac.Kom Oranı", "Ac.Komisyon Tutarı", "Tali Kom Oranı", "Tali Komisyon Tutarı"]
        ws.append(headers)
        for cell in ws[1]:
            cell.font = openpyxl.styles.Font(bold=True)

        total_net = total_ac = total_tali = 0.0
        for (unvan, pno, sirket, turu, bas, net_prim, ac_oran, ac_tutar, tali_oran, tali_tutar) in rows:
            ws.append([unvan, pno, sirket, turu, bas, net_prim, ac_oran, ac_tutar, tali_oran, tali_tutar])
            total_net += net_prim or 0.0
            total_ac += ac_tutar or 0.0
            total_tali += tali_tutar or 0.0

        ws.append([])
        total_row = ["TOPLAM", "", "", "", "", total_net, "", total_ac, "", total_tali]
        ws.append(total_row)
        for cell in ws[ws.max_row]:
            cell.font = openpyxl.styles.Font(bold=True)

        for col_idx, width in enumerate([28, 16, 14, 14, 14, 14, 12, 16, 12, 16], start=1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = width

        wb.save(path)
        messagebox.showinfo(APP_TITLE, f"Excel dosyası kaydedildi:\n{path}")

    def on_export_secili(self):
        if not self.current_donem_ids:
            messagebox.showwarning(APP_TITLE, "Lütfen bir veya birden fazla dönem seçin (ya da 'Tüm Dönemler' için diğer butonu kullanın).")
            return
        if len(self.current_donem_ids) == 1:
            kod = self.conn.execute("SELECT donem_kodu FROM donemler WHERE id=?", (self.current_donem_ids[0],)).fetchone()[0]
            default_name = f"Tali_Komisyon_{kod}.xlsx"
            title = kod
        else:
            default_name = "Tali_Komisyon_Secili_Donemler.xlsx"
            title = "Seçili Dönemler"
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile=default_name,
                                             filetypes=[("Excel dosyası", "*.xlsx")])
        if not path:
            return
        self._export_rows(self.current_donem_ids, path, title)

    def on_export_tumu(self):
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="Tali_Komisyon_Tum_Donemler.xlsx",
                                             filetypes=[("Excel dosyası", "*.xlsx")])
        if not path:
            return
        self._export_rows(None, path, "Tüm Dönemler")

    # ---------------- Yaklasan bitisler / hatirlatma ----------------

    def _ayar_yaz(self):
        try:
            bulut_senkron.ayar_kaydet(AYAR_PATH, self.ayarlar)
        except OSError as e:
            messagebox.showwarning(APP_TITLE, f"Ayarlar kaydedilemedi:\n{e}")

    def _yaklasan_hesapla(self, ekstra=0):
        return hatirlatma.yaklasan_policeler(
            bulut_senkron.yaklasan_satirlari(self.conn), datetime.date.today(), self.esik_gun, ekstra,
            haric_turler=self.haric_turler, isaretler=isaretler.durumlar(self.conn))

    def _uyari_listesi(self):
        return hatirlatma.uyari_sayisi(self._yaklasan_hesapla(), self.esik_gun)

    def _esik_degisti(self):
        try:
            yeni = int(self.esik_var.get())
        except (tk.TclError, ValueError):
            self.esik_var.set(self.esik_gun)
            return
        yeni = max(1, min(90, yeni))
        self.esik_var.set(yeni)
        degisti = (yeni != self.esik_gun) or (
            self.yenilenen_gizle_var.get() != bool(self.ayarlar.get("yenilenen_gizle", True)))
        self.esik_gun = yeni
        self.ayarlar["esik_gun"] = yeni
        self.ayarlar["yenilenen_gizle"] = bool(self.yenilenen_gizle_var.get())
        if degisti:
            self._ayar_yaz()
            self._refresh_yaklasan()

    def _refresh_yaklasan(self):
        for item in self.tree_yaklasan.get_children():
            self.tree_yaklasan.delete(item)
        liste = self._yaklasan_hesapla()
        self._yaklasan_son = {p["anahtar"]: p for p in liste}
        self.haric_label.config(text="Hariç türler: " + (", ".join(self.haric_turler) if self.haric_turler else "(yok)"))
        gizle = self.yenilenen_gizle_var.get()
        gosterilen = [p for p in liste if not (gizle and p["yenilendi"])]
        for p in gosterilen:
            if p["yenilendi"]:
                etiket, durum = "yenilendi", "Yenilendi ✓" + (" (elle)" if p["elle"] else "")
            elif p["kalan"] <= 3:
                etiket, durum = "kritik", "ACİL"
            elif p["kalan"] <= 7:
                etiket, durum = "uyari", "Yaklaşıyor"
            else:
                etiket, durum = "normal", "Takip"
            if not p["yenilendi"] and p["elle"]:
                durum += " (elle)"
            self.tree_yaklasan.insert("", tk.END, iid=p["anahtar"], tags=(etiket,),
                                      text="☑" if p["yenilendi"] else "☐", values=(
                "BUGÜN" if p["kalan"] == 0 else p["kalan"], p["bitis"].strftime("%d.%m.%Y"), p["unvan"],
                p["police_no"], p["plaka"], p["sirket"], p["tur"], p["baslama"].strftime("%d.%m.%Y"),
                fmt_tl(p["net_prim"]), durum))
        bekleyen = sum(1 for p in liste if not p["yenilendi"])
        self.yaklasan_ozet_label.config(text=f"{bekleyen} poliçenin bitimi {self.esik_gun} gün içinde")

    def _yaklasan_tikla(self, event):
        """Soldaki ☐/☑ kutusuna tıklanınca o poliçenin 'yenilendi' durumunu değiştirir."""
        tree = self.tree_yaklasan
        if tree.identify_region(event.x, event.y) == "tree" and tree.identify_column(event.x) == "#0":
            iid = tree.identify_row(event.y)
            if iid:
                self._yenilendi_degistir([iid])
                return "break"
        return None

    def _yenilendi_secili(self):
        secili = list(self.tree_yaklasan.selection())
        if not secili:
            messagebox.showinfo(APP_TITLE, "Önce listeden bir veya birkaç poliçe seçin (ya da soldaki kutuya tıklayın).")
            return
        self._yenilendi_degistir(secili)

    def _yenilendi_degistir(self, anahtarlar):
        """Her poliçenin etkin durumunun tersini elle işaret olarak kaydeder, listeyi yeniler, buluta iletir."""
        zaman = isaretler.simdi_ms()
        for a in anahtarlar:
            p = self._yaklasan_son.get(a)
            if p is None:
                continue
            isaretler.ayarla(self.conn, a, not p["yenilendi"], zaman)
        self._refresh_yaklasan()
        self._sync_baslat()

    def on_haric_turler(self):
        win = tk.Toplevel(self)
        win.title("Yenilenmeyen Poliçe Türleri")
        win.transient(self)
        win.resizable(False, False)
        ttk.Label(win, justify="left", padding=10, wraplength=420,
                  text="Seyahat gibi tek seferlik (yenilenmeyen) poliçe türlerini virgülle ayırarak yazın. "
                       "Bu türler 'Yaklaşan Bitişler'de, uyarı penceresinde, bildirimde ve telefondaki rozette "
                       "çıkmaz; 'Sigortalılar' listesinde yine görünürler.\n\n"
                       "Yazdığınız ifade türün içinde geçiyorsa eşleşir (ör. SEYAHAT → 'YURTDIŞI SEYAHAT SAĞLIK'). "
                       "Büyük/küçük harf ve Türkçe karakter fark etmez.").pack()
        var = tk.StringVar(value=", ".join(self.haric_turler))
        ent = ttk.Entry(win, textvariable=var, width=60)
        ent.pack(padx=10, pady=(0, 6))
        mevcut = sorted({(r[0] or "").strip() for r in self.conn.execute("SELECT DISTINCT police_turu FROM policeler")} - {""})
        if mevcut:
            ttk.Label(win, wraplength=420, justify="left", padding=(10, 0), foreground="#666", font=("", 8),
                      text="Veritabanınızdaki poliçe türleri: " + ", ".join(mevcut)).pack(anchor="w")

        def kaydet():
            yeni = [x.strip() for x in var.get().replace(";", ",").split(",") if x.strip()]
            self.haric_turler = yeni
            self.ayarlar["haric_turler"] = yeni
            self._ayar_yaz()
            win.destroy()
            self._refresh_yaklasan()
            self._sync_baslat()

        f = ttk.Frame(win, padding=10)
        f.pack(fill=tk.X)
        ttk.Button(f, text="Kaydet", command=kaydet).pack(side=tk.RIGHT)
        ttk.Button(f, text="Vazgeç", command=win.destroy).pack(side=tk.RIGHT, padx=6)
        ent.focus_set()
        self._haric_pencere = win

    def _toast(self, baslik, mesaj):
        """Windows masaustu bildirimi (winotify kuruluysa). Basarisiz olursa False doner."""
        try:
            from winotify import Notification
            Notification(app_id=APP_TITLE, title=baslik, msg=mesaj[:250], duration="long").show()
            return True
        except Exception:
            return False

    def _acilis_kontrolu(self):
        uyarilar = self._uyari_listesi()
        self._son_bildirim_tarihi = datetime.date.today()
        if uyarilar:
            metin = hatirlatma.uyari_metni(uyarilar, self.esik_gun)
            self._toast("Poliçe bitişi yaklaşıyor", f"{len(uyarilar)} poliçenin bitimine {self.esik_gun} gün veya daha az kaldı")
            self.notebook.select(self.yaklasan_frame)
            messagebox.showwarning(APP_TITLE, metin)
        if bulut_senkron.client_from_ayar(self.ayarlar) is not None:
            self._sync_baslat()

    def _saatlik_kontrol(self):
        """Uygulama gun boyu acik kalirsa, tarih degistiginde bir kez daha hatirlat."""
        try:
            bugun = datetime.date.today()
            if bugun != self._son_bildirim_tarihi:
                self._son_bildirim_tarihi = bugun
                self._refresh_yaklasan()
                uyarilar = self._uyari_listesi()
                if uyarilar:
                    ozet = f"{len(uyarilar)} poliçenin bitimine {self.esik_gun} gün veya daha az kaldı"
                    if not self._toast("Poliçe bitişi yaklaşıyor", ozet):
                        messagebox.showwarning(APP_TITLE, hatirlatma.uyari_metni(uyarilar, self.esik_gun))
                if bulut_senkron.client_from_ayar(self.ayarlar) is not None:
                    self._sync_baslat()
        finally:
            self.after(3600 * 1000, self._saatlik_kontrol)

    # ---------------- Bulut (telefon) senkronu ----------------

    def _sigortali_ac_kapa(self, ac):
        for iid in self.tree_sigortali.get_children():
            self.tree_sigortali.item(iid, open=ac)

    def _refresh_sigortalilar(self):
        """Sigortali listesi: tum donemler; arama kutusuna gore suzulur."""
        if not hasattr(self, "tree_sigortali"):
            return
        tree = self.tree_sigortali
        for iid in tree.get_children():
            tree.delete(iid)
        sorgu = sigortali.ara_anahtari(self.sigortali_ara_var.get())
        gruplar = sigortali.gruplari_getir(self.conn)
        sg_say, pol_say = 0, 0
        for g in gruplar:
            if sorgu:
                ad_uyar = sorgu in sigortali.ara_anahtari(g["unvan"])
                pol = g["policeler"] if ad_uyar else [
                    p for p in g["policeler"]
                    if sorgu in sigortali.ara_anahtari(p["plaka"]) or sorgu in sigortali.ara_anahtari(p["police_no"])]
                if not pol:
                    continue
            else:
                pol = g["policeler"]
            sg_say += 1
            pol_say += len(pol)
            parent = tree.insert(
                "", tk.END, open=bool(sorgu), tags=("grup",),
                text=f"{g['unvan']}  ({len(pol)} poliçe)",
                values=("", "", "", "", "", fmt_tl(sum(p["net_prim"] for p in pol)),
                        fmt_tl(sum(p["tali"] for p in pol))))
            for p in pol:
                tree.insert(parent, tk.END, tags=("eksi",) if p["net_prim"] < 0 else (),
                            text="    " + (p["baslama"].strftime("%d.%m.%Y") if p["baslama"] else "(tarihsiz)"),
                            values=(p["bitis"].strftime("%d.%m.%Y") if p["bitis"] else "", p["sirket"], p["tur"],
                                    p["plaka"], p["police_no"], fmt_tl(p["net_prim"]), fmt_tl(p["tali"])))
        self.sigortali_ozet_label.config(text=f"{sg_say} sigortalı · {pol_say} poliçe")

    def _bulut_durum_metni(self, son=None):
        if bulut_senkron.client_from_ayar(self.ayarlar) is None:
            return "☁ Telefon senkronu kapalı (⚙ Bulut Ayarları'ndan bağlanın)"
        return f"☁ Telefon senkronu açık{(' - son gönderim: ' + son) if son else ''}"

    def _snapshot_hazirla(self):
        parcalar, ozet = bulut_senkron.build_sigortali(self.conn)
        snap = bulut_senkron.build_snapshot(
            self.conn, datetime.date.today(), self.esik_gun, sigortali_ozeti=ozet,
            haric_turler=self.haric_turler, isaretler=isaretler.durumlar(self.conn))
        return snap, parcalar

    def _sync_baslat(self, manuel=False, sadece_cek=False):
        """Senkron: (1) telefonun yazdığı 'yenilendi' işaretlerini çek ve birleştir, (2) işaretleri,
        sigortalı listesini ve özet verileri gönder. sadece_cek=True: yalnızca yeni işaret varsa gönderir."""
        client = bulut_senkron.client_from_ayar(self.ayarlar)
        if client is None:
            if manuel:
                messagebox.showinfo(APP_TITLE, "Telefon senkronu için önce '⚙ Bulut Ayarları'ndan Firebase bağlantısını kurun.\n"
                                               "Adımlar KURULUM_FIREBASE.txt dosyasında anlatılıyor.")
            return
        if self._sync_calisiyor:
            if not sadece_cek:
                self._sync_bekliyor = True
            return
        self._sync_calisiyor = True
        self._sync_client = client
        if not sadece_cek:
            self.cloud_var.set("☁ Telefona gönderiliyor…")

        def cek_parcacigi():
            try:
                uzak = client.get_isaretler()
                self._sync_kuyruk.put(("isaret", manuel, (uzak, sadece_cek)))
            except Exception as e:  # noqa: BLE001
                self._sync_kuyruk.put(("hata_sessiz" if sadece_cek else "hata", manuel, str(e)))

        threading.Thread(target=cek_parcacigi, daemon=True).start()

    def _sync_gonder_adimi(self, uzak, sadece_cek, manuel):
        """Ana iş parçacığında: işaretleri birleştir, anlık görüntüyü hazırla, ağ işini başlat."""
        client = self._sync_client
        yerel = isaretler.hepsi(self.conn)
        yerele, uzaga = isaretler.birlestir(yerel, uzak)
        if yerele:
            isaretler.yerele_uygula(self.conn, yerele)
            self._refresh_yaklasan()
        if sadece_cek and not yerele and not uzaga:
            self._sync_calisiyor = False          # değişen bir şey yok: sessizce bitir
            return
        snap, parcalar = self._snapshot_hazirla()
        self.cloud_var.set("☁ Telefona gönderiliyor…")

        def gonder_parcacigi():
            try:
                client.put_isaretler(uzaga)
                client.put_hepsi(snap, parcalar)
                self._sync_kuyruk.put(("ok", manuel, client.refresh_token))
            except Exception as e:  # noqa: BLE001 - kullaniciya mesaj olarak gosterilir
                self._sync_kuyruk.put(("hata", manuel, str(e)))

        threading.Thread(target=gonder_parcacigi, daemon=True).start()

    def _isaret_dongusu(self):
        """Telefondan atılan 'yenilendi' tiklerini PC'ye almak için aralıklı yoklama (küçük bir belge okur)."""
        try:
            self._sync_baslat(sadece_cek=True)
        finally:
            self.after(90 * 1000, self._isaret_dongusu)

    def _sync_poll(self):
        try:
            while True:
                durum, manuel, veri = self._sync_kuyruk.get_nowait()
                if durum == "isaret":
                    try:
                        self._sync_gonder_adimi(veri[0], veri[1], manuel)
                    except Exception as e:  # noqa: BLE001 - dongu kopmasin
                        self._sync_calisiyor = False
                        self.cloud_var.set("☁ Senkron hatası: " + str(e)[:90])
                        if manuel:
                            messagebox.showerror(APP_TITLE, "Telefona gönderilemedi:\n" + str(e))
                    continue
                self._sync_calisiyor = False
                if durum == "hata_sessiz":
                    continue                      # arka plan yoklaması: kullanıcıyı rahatsız etme
                if durum == "ok":
                    fb = self.ayarlar.get("firebase") or {}
                    if veri and fb.get("refresh_token") != veri:
                        fb["refresh_token"] = veri
                        self.ayarlar["firebase"] = fb
                        self._ayar_yaz()
                    self.cloud_var.set(self._bulut_durum_metni(datetime.datetime.now().strftime("%H:%M")))
                    if manuel:
                        messagebox.showinfo(APP_TITLE, "Veriler telefona gönderildi (bulutta güncellendi).")
                else:
                    self.cloud_var.set("☁ Senkron hatası: " + veri[:90])
                    if manuel:
                        messagebox.showerror(APP_TITLE, "Telefona gönderilemedi:\n" + veri)
                if self._sync_bekliyor:
                    self._sync_bekliyor = False
                    self._sync_baslat()
        except queue.Empty:
            pass
        self.after(400, self._sync_poll)

    def _veri_degisti(self):
        """Excel yukleme/silme sonrasi: hatirlatma listesini ve (bagliysa) bulutu guncelle."""
        self._refresh_yaklasan()
        self._refresh_sigortalilar()
        self._sync_baslat()

    def on_bulut_ayarlari(self):
        fb = self.ayarlar.get("firebase") or {}
        win = tk.Toplevel(self)
        win.title("Bulut (Telefon) Ayarları")
        win.transient(self)
        win.resizable(False, False)
        frm = ttk.Frame(win, padding=14)
        frm.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frm, text="Firebase bilgileri (KURULUM_FIREBASE.txt dosyasındaki adımlarla edinilir)",
                  font=("", 9, "bold")).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 8))
        girdiler = {}
        for i, (anahtar, etiket, gizli) in enumerate([
                ("api_key", "Web API Key", False), ("project_id", "Proje Kimliği (Project ID)", False),
                ("email", "Firebase kullanıcı e-postası", False), ("password", "Şifre", True)], start=1):
            ttk.Label(frm, text=etiket).grid(row=i, column=0, sticky="w", pady=3, padx=(0, 10))
            var = tk.StringVar(value=fb.get(anahtar, "") if anahtar != "password" else "")
            ttk.Entry(frm, textvariable=var, width=46, show="*" if gizli else "").grid(row=i, column=1, pady=3)
            girdiler[anahtar] = var
        ttk.Label(frm, text="Şifre kaydedilmez; yalnızca oturum anahtarı bu bilgisayarda saklanır.",
                  font=("", 8), foreground="#666").grid(row=5, column=0, columnspan=2, sticky="w", pady=(4, 8))

        def baglan():
            api, proje = girdiler["api_key"].get().strip(), girdiler["project_id"].get().strip()
            eposta, sifre = girdiler["email"].get().strip(), girdiler["password"].get()
            if not (api and proje and eposta and sifre):
                messagebox.showwarning(APP_TITLE, "Lütfen dört alanı da doldurun.", parent=win)
                return
            win.config(cursor="watch")
            win.update()
            try:
                client = bulut_senkron.FirebaseClient(api, proje)
                client.sign_in(eposta, sifre)
                snap, parcalar = self._snapshot_hazirla()
                client.put_hepsi(snap, parcalar)
            except Exception as e:  # noqa: BLE001
                win.config(cursor="")
                messagebox.showerror(APP_TITLE, str(e), parent=win)
                return
            win.config(cursor="")
            self.ayarlar["firebase"] = {"api_key": api, "project_id": proje, "email": eposta,
                                        "refresh_token": client.refresh_token}
            self._ayar_yaz()
            self.cloud_var.set(self._bulut_durum_metni(datetime.datetime.now().strftime("%H:%M")))
            messagebox.showinfo(APP_TITLE, "Bağlantı kuruldu ve ilk veriler buluta gönderildi.\n"
                                           "Artık her Excel yüklemesinden sonra telefon otomatik güncellenir.", parent=win)
            win.destroy()

        def kaldir():
            if messagebox.askyesno(APP_TITLE, "Bulut bağlantısı kaldırılsın mı? (Buluttaki veri silinmez.)", parent=win):
                self.ayarlar.pop("firebase", None)
                self._ayar_yaz()
                self.cloud_var.set(self._bulut_durum_metni())
                win.destroy()

        bt = ttk.Frame(frm)
        bt.grid(row=6, column=0, columnspan=2, sticky="e")
        ttk.Button(bt, text="Bağlantıyı Kaldır", command=kaldir).pack(side=tk.LEFT, padx=6)
        ttk.Button(bt, text="Bağlan ve Kaydet", command=baglan).pack(side=tk.LEFT)


def main():
    if openpyxl is None:
        # Basit bir hata penceresi goster
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror(APP_TITLE, "openpyxl kütüphanesi bulunamadı.\nKurmak için: pip install openpyxl")
        return
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()

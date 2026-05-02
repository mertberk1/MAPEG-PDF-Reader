#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
MAPEG PDF Reader
================
MAPEG belgelerinden otomatik veri çıkarma, takip ve raporlama aracı.

Maden ruhsat sahalarına ait MAPEG PDF belgelerini (kurum içi yazışmalar,
faaliyet raporları, izin belgeleri vb.) ayrıştırarak; ruhsat sahibi, sicil/erişim
numarası, il/ilçe, tarih, konu, sayı gibi alanları otomatik olarak çıkarır,
yapılandırılmış formatta listeler ve takvim/istatistik görünümleriyle takibini
sağlar.

Geliştirici : Mert Berk
Sürüm       : 2.0
Lisans      : MIT
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import threading
import os
import re
import csv
import json
from datetime import date, datetime as _dt
import sys

try:
    import pdfplumber
except ImportError:
    pdfplumber = None

try:
    import fitz  # PyMuPDF
    HAS_FITZ = True
except ImportError:
    HAS_FITZ = False

try:
    from PIL import Image, ImageTk
    HAS_PIL = True
except ImportError:
    HAS_PIL = False


def _days_until(date_str: str):
    """DD.MM.YYYY formatındaki tarihe kaç gün kaldığını döndürür. None = geçersiz/boş."""
    if not date_str:
        return None
    for fmt in ("%d.%m.%Y", "%d/%m/%Y", "%Y-%m-%d"):
        try:
            return (_dt.strptime(date_str.strip(), fmt).date() - date.today()).days
        except Exception:
            pass
    return None


COLUMNS = [
    ("ruhsatSahibi", "Ruhsat Sahibi",  200),
    ("sicilNo",      "Sicil No",        110),
    ("erisimNo",     "Erişim No",       110),
    ("il",           "İl",               80),
    ("ilce",         "İlçe",             90),
    ("tarih",        "Tarih",           100),
    ("konu",         "Konu",            200),
    ("sayi",         "Sayı",            130),
    ("bitimTarihi",  "Bitim Tarihi",    110),
    ("durum",        "Durum",           120),
    ("notlar",       "Notlar",          200),
    ("dosyaAdi",     "Dosya",           160),
]

DURUM_OPTIONS = ["—", "Beklemede", "İşlemde", "Tamamlandı", "İptal"]
DURUM_COLORS  = {
    "Beklemede":  ("#fff8d0", "#7a5f00"),
    "İşlemde":   ("#d0eaff", "#003f7a"),
    "Tamamlandı": ("#d4f7e0", "#1a6e3a"),
    "İptal":     ("#fde8e8", "#8b0000"),
}

ACCENT  = "#1a1a1a"
BG      = "#f0f2f5"
PANEL   = "#ffffff"
BORDER  = "#e0e0e0"
SEL     = "#dce8f5"
GREEN   = "#1e8a3e"
ORANGE  = "#c47a00"
RED     = "#cc2222"
MUTED   = "#888888"

THEMES = {
    "light": {
        "BG":     "#f0f2f5",
        "PANEL":  "#ffffff",
        "BORDER": "#e0e0e0",
        "SEL":    "#dce8f5",
        "MUTED":  "#888888",
        "TV_BG":  "#ffffff",
        "TV_HDR": "#eaeaea",
        "TV_HDR_FG": "#333333",
        "TV_ODD": "#f7f8fa",
        "TV_EVEN":"#ffffff",
        "SB_BG":  "#e4e4e4",
        "SB_FG":  "#666666",
        "SUMMARY_FG": "#888888",
        "TOGGLE_TXT": "🌙  Koyu Tema",
    },
    "dark": {
        "BG":     "#1e1e2e",
        "PANEL":  "#2a2a3e",
        "BORDER": "#3a3a5a",
        "SEL":    "#3a4a6e",
        "MUTED":  "#8888aa",
        "TV_BG":  "#2a2a3e",
        "TV_HDR": "#1a1a2e",
        "TV_HDR_FG": "#ccccdd",
        "TV_ODD": "#252535",
        "TV_EVEN":"#2a2a3e",
        "SB_BG":  "#1a1a2a",
        "SB_FG":  "#aaaacc",
        "SUMMARY_FG": "#8888aa",
        "TOGGLE_TXT": "☀  Açık Tema",
    },
}


# ─── Kaynak yolu ─────────────────────────────────────────────────────────────

def resource_path(rel):
    if getattr(sys, "frozen", False):
        base = sys._MEIPASS
    else:
        base = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, rel)


def data_path():
    """Kayıt dosyasının yolu — exe'nin yanında (veya script klasöründe)."""
    if getattr(sys, "frozen", False):
        base = os.path.dirname(sys.executable)
    else:
        base = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, "kayitlar.json")


# ─── PDF metin çıkarma ────────────────────────────────────────────────────────

def extract_texts(pdf_path: str):
    """
    İki şey döndürür:
    - full_text : tüm metin (Tarih, Sayı, Konu için)
    - table_map : PDF tablolarından çekilen etiket→değer sözlüğü (form alanları için)
    """
    if pdfplumber is None:
        raise ImportError("pdfplumber kurulu değil.")

    full_parts = []
    table_map = {}          # Etiket → değer eşleşmesi (örn: "tüzel kişi unvanı" -> "ABC Madencilik ...")

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            # Tam metin
            t = page.extract_text()
            if t:
                full_parts.append(t)

            # Tablo hücreleri — en güvenilir yol
            try:
                tables = page.extract_tables()
                for table in (tables or []):
                    for row in (table or []):
                        if not row:
                            continue
                        cells = [str(c or "").strip().replace("\n", " ") for c in row]
                        # Satırda en az 2 dolu hücre varsa etiket→değer olarak kaydet
                        non_empty = [c for c in cells if c]
                        if len(non_empty) >= 2:
                            label = non_empty[0].lower()
                            value = non_empty[1]
                            table_map[label] = value
            except Exception:
                pass

    return "\n".join(full_parts), table_map


# ─── Regex yardımcıları ───────────────────────────────────────────────────────

def _find(patterns, text, flags=re.IGNORECASE | re.MULTILINE):
    for pat in patterns:
        m = re.search(pat, text, flags)
        if m:
            val = m.group(1).strip()
            val = val.splitlines()[0].strip()
            val = val.rstrip(":,;")
            return val
    return ""


def _sayi(text: str) -> str:
    m = re.search(r"say[ıi]\s*[:/]\s*(.+)", text, re.IGNORECASE)
    if not m:
        return ""
    raw = m.group(1).strip().splitlines()[0].strip()
    parts_slash = re.split(r"\s*/\s*", raw)
    last = parts_slash[-1].strip()
    parts_dash = last.split("-")
    result = parts_dash[-1].strip()
    # Sondaki tarih veya boşluklu ek metni at (örn: "2026215148 30.03.2026" → "2026215148")
    result = result.split()[0].strip()
    return result



def _table_get(table_map: dict, *keywords) -> str:
    """table_map icinde anahtar kelime eslesmesi arar, ilk 2 kelimeyi dondurur."""
    for key, val in table_map.items():
        if any(kw in key for kw in keywords):
            words = val.split()
            return " ".join(words[:2]) if words else ""
    return ""


def _ruhsat_sahibi(full_text: str, table_map: dict) -> str:
    # 1) Tablo hucresi - en guvenilir
    val = _table_get(table_map, "tuzel kisi", "tüzel kişi", "adı soyadı", "adi soyadi",
                     "ruhsat sahibi", "firma", "unvan")
    if val:
        return val

    # 2) Regex fallback
    m = re.search(
        r"[Aa]d[ıi]\s+[Ss]oyad[ıi]\s*[:\-]?\s*"
        r"([A-ZÇĞIÖŞÜ][a-zçğışöşü]+(?:\s+[A-ZÇĞIÖŞÜ][a-zçğışöşü]+)*\s+[A-ZÇĞIÖŞÜ]{2,})",
        full_text,
    )
    if m:
        return m.group(1).strip()

    # Büyük harfli muhatap satırı — İ dahil tüm harfler (regex char class sorunu yok)
    m = re.search(
        r"(.+?)\n?(LİMİTED\s+ŞİRKETİNE|A\.Ş\.'[Yy][Ee]|ŞİRKETİNE|ŞİRKETİ)",
        full_text,
    )
    if m:
        first_part = m.group(1).strip()
        lines = [l.strip() for l in first_part.splitlines() if l.strip()]
        candidate = lines[-1] if lines else first_part
        words = candidate.split()
        return " ".join(words[:2])

    return ""


# ___ Alan cikarma ____

def parse_fields(full_text: str, table_map: dict) -> dict:
    result = {}

    result["ruhsatSahibi"] = _ruhsat_sahibi(full_text, table_map)

    # Sicil / Erisim - once tablodan
    val = _table_get(table_map, "sicil no/erişim", "sicil no/erisim", "sicil no /")
    if val:
        parts = re.split(r"\s*/\s*", val)
        result["sicilNo"]  = parts[0].strip() if parts else ""
        result["erisimNo"] = parts[1].strip() if len(parts) > 1 else ""
    else:
        result["sicilNo"] = _find([
            r"[Ss]icil\s+[Nn]o\s*/\s*[Ee]ri[şs]im\s+[Nn]o\s*[:\-]?\s*(\d+)",
            r"[Ss]icil\s*(?:[Nn]o\s*)?[:\-]?\s*(\d+)",
        ], full_text)
        m2 = re.search(
            r"[Ss]icil\s+[Nn]o\s*/\s*[Ee]ri[şs]im\s+[Nn]o\s*[:\-]?\s*\d+\s*/\s*(\d+)",
            full_text, re.IGNORECASE,
        )
        result["erisimNo"] = m2.group(1).strip() if m2 else ""

    # Il / Ilce - once tablodan
    val = _table_get(table_map, "ruhsat il/ilçe", "ruhsat il/ilce", "il/ilçe", "il/ilce")
    if val:
        parts = re.split(r"\s*/\s*|\s+", val)
        result["il"]   = parts[0].strip() if parts else ""
        result["ilce"] = parts[1].strip() if len(parts) > 1 else ""
    else:
        il_ilce = re.search(
            r"[Rr]uhsat\s+[İIi]l[/\\][İIi]l[çc]e\s*[:\-]?\s*([^\s/\n,]+)\s*/\s*([^\s/\n,]+)",
            full_text,
        )
        if il_ilce:
            result["il"]   = il_ilce.group(1).strip()
            result["ilce"] = il_ilce.group(2).strip()
        else:
            body = re.search(
                r"([A-ZÇĞIÖŞÜ][a-zçğışöşü]+)\s+ili[,\s]+([A-ZÇĞIÖŞÜ][a-zçğışöşü\-]+)\s+ilçesi",
                full_text,
            )
            if body:
                result["il"]   = body.group(1).strip()
                result["ilce"] = body.group(2).strip()
            else:
                # "Adana ili dâhilinde" — ilçe olmadan sadece il
                m_il = re.search(
                    r"([A-ZÇĞIÖŞÜİ][a-zçğışöşü]+)\s+ili[\s,\.]",
                    full_text,
                )
                result["il"]   = m_il.group(1).strip() if m_il else ""
                result["ilce"] = ""

    result["tarih"] = _find([
        r"[Tt]arih\s*(?:/\s*[Ss]ay[ıi])?\s*[:\-]?\s*(\d{1,2}[./]\d{1,2}[./]\d{2,4})",
        r"\b(\d{1,2}[./]\d{1,2}[./]\d{4})\b",
    ], full_text)

    result["konu"] = _find([
        r"[Kk]onu\s*[:\-]?\s*:?\s*(.+)",
        r"[Kk]onusu\s*[:\-]?\s*(.+)",
    ], full_text)

    result["sayi"] = _sayi(full_text)

    return result


# ─── Logo yükleme ─────────────────────────────────────────────────────────────

def load_logo(size: int):
    """PIL veya tk.PhotoImage ile logo yükler, (img_ref, tk_image) döner."""
    logo_file = resource_path("logo.PNG")
    if not os.path.exists(logo_file):
        return None, None
    try:
        if HAS_PIL:
            img = Image.open(logo_file).convert("RGBA")
            img.thumbnail((size, size), Image.LANCZOS)
            tk_img = ImageTk.PhotoImage(img)
            return img, tk_img
        else:
            tk_img = tk.PhotoImage(file=logo_file)
            w, h = tk_img.width(), tk_img.height()
            factor = max(1, h // size)
            if factor > 1:
                tk_img = tk_img.subsample(factor, factor)
            return None, tk_img
    except Exception:
        return None, None


# ─── Diyaloglar ───────────────────────────────────────────────────────────────

class _CenteredDialog(tk.Toplevel):
    def _center(self, parent):
        self.update_idletasks()
        x = parent.winfo_x() + (parent.winfo_width()  - self.winfo_width())  // 2
        y = parent.winfo_y() + (parent.winfo_height() - self.winfo_height()) // 2
        self.geometry(f"+{x}+{y}")


class DateDialog(_CenteredDialog):
    def __init__(self, parent, file_name: str):
        super().__init__(parent)
        self.result = None
        self.title("Bitim Tarihi")
        self.configure(bg=PANEL)
        self.resizable(False, False)
        self.grab_set()
        self.transient(parent)

        pad = 20

        # Başlık şeridi
        header = tk.Frame(self, bg=ACCENT, height=4)
        header.pack(fill="x")

        tk.Label(self, text=f"Dosya:  {file_name}",
                 font=("Segoe UI", 9), fg=MUTED, bg=PANEL
                 ).pack(anchor="w", padx=pad, pady=(16, 4))

        tk.Label(self, text="Bitim Tarihi",
                 font=("Segoe UI", 11, "bold"), bg=PANEL
                 ).pack(anchor="w", padx=pad)
        tk.Label(self, text="GG.AA.YYYY formatında girin",
                 font=("Segoe UI", 8), fg=MUTED, bg=PANEL
                 ).pack(anchor="w", padx=pad, pady=(0, 8))

        entry_frame = tk.Frame(self, bg=PANEL)
        entry_frame.pack(padx=pad, pady=(0, 4), fill="x")
        self.entry = tk.Entry(entry_frame, font=("Segoe UI", 13), width=14,
                              justify="center", relief="solid", bd=1,
                              highlightthickness=1, highlightcolor=ACCENT)
        self.entry.insert(0, date.today().strftime("%d.%m.%Y"))
        self.entry.pack()
        self.entry.select_range(0, tk.END)
        self.entry.focus_set()

        tk.Label(self, text="Enter → onayla    Esc → iptal",
                 font=("Segoe UI", 8), fg=MUTED, bg=PANEL).pack(pady=(0, 10))

        bf = tk.Frame(self, bg=PANEL)
        bf.pack(padx=pad, pady=(0, 20), fill="x")

        cancel_btn = tk.Button(bf, text="İptal", command=self._cancel, width=10,
                               bg=PANEL, fg="#555", relief="flat",
                               bd=0, cursor="hand2", font=("Segoe UI", 9),
                               highlightthickness=1, highlightbackground=BORDER)
        cancel_btn.pack(side="right", padx=(6, 0))

        ok_btn = tk.Button(bf, text="Onayla", command=self._confirm, width=10,
                           bg=ACCENT, fg="white", relief="flat", bd=0,
                           cursor="hand2", font=("Segoe UI", 9, "bold"),
                           activebackground="#333", activeforeground="white")
        ok_btn.pack(side="right")

        self.bind("<Return>", lambda _: self._confirm())
        self.bind("<Escape>", lambda _: self._cancel())
        self._center(parent)

    def _confirm(self):
        val = self.entry.get().strip()
        if not val:
            messagebox.showwarning("Uyarı", "Tarih boş olamaz.", parent=self)
            return
        self.result = val
        self.destroy()

    def _cancel(self):
        self.destroy()



# ─── Sürükle-bırak desteği (opsiyonel) ──────────────────────────────────────
try:
    from tkinterdnd2 import TkinterDnD, DND_FILES
    _HAS_DND = True
except ImportError:
    _HAS_DND = False


# ─── Düzenleme Diyalogu ───────────────────────────────────────────────────────

class EditDialog(_CenteredDialog):
    """Seçili satırın tüm alanlarını düzenlemeye izin verir."""

    LABELS = [
        ("ruhsatSahibi", "Ruhsat Sahibi"),
        ("sicilNo",      "Sicil No"),
        ("erisimNo",     "Erişim No"),
        ("il",           "İl"),
        ("ilce",         "İlçe"),
        ("tarih",        "Tarih"),
        ("konu",         "Konu"),
        ("sayi",         "Sayı"),
        ("bitimTarihi",  "Bitim Tarihi"),
        ("durum",        "Durum"),
        ("notlar",       "Notlar"),
    ]

    def __init__(self, parent, data: dict):
        super().__init__(parent)
        self.result = None
        self.title("Kaydı Düzenle")
        self.configure(bg=PANEL)
        self.resizable(False, False)
        self.grab_set()
        self.transient(parent)

        tk.Frame(self, bg=ACCENT, height=4).pack(fill="x")
        tk.Label(self, text="Kaydı Düzenle", font=("Segoe UI", 11, "bold"),
                 bg=PANEL).pack(anchor="w", padx=20, pady=(14, 10))

        form = tk.Frame(self, bg=PANEL)
        form.pack(padx=20, pady=(0, 10), fill="x")

        self._entries = {}
        self._durum_var = tk.StringVar(value=data.get("durum", "—"))
        for key, label in self.LABELS:
            row_f = tk.Frame(form, bg=PANEL)
            row_f.pack(fill="x", pady=3)
            tk.Label(row_f, text=label, font=("Segoe UI", 9),
                     fg=MUTED, bg=PANEL, width=14, anchor="w").pack(side="left")
            if key == "durum":
                om = tk.OptionMenu(row_f, self._durum_var, *DURUM_OPTIONS)
                om.config(font=("Segoe UI", 9), relief="solid", bd=1,
                          bg=PANEL, activebackground="#eee", width=14)
                om.pack(side="left", padx=(4, 0))
                self._entries[key] = None  # handled via _durum_var
            elif key == "notlar":
                e = tk.Entry(row_f, font=("Segoe UI", 9), relief="solid", bd=1, width=38)
                e.insert(0, data.get(key, ""))
                e.pack(side="left", padx=(4, 0))
                self._entries[key] = e
            else:
                e = tk.Entry(row_f, font=("Segoe UI", 9), relief="solid", bd=1, width=38)
                e.insert(0, data.get(key, ""))
                e.pack(side="left", padx=(4, 0))
                self._entries[key] = e

        bf = tk.Frame(self, bg=PANEL)
        bf.pack(padx=20, pady=(0, 16), fill="x")
        tk.Button(bf, text="İptal", command=self.destroy, width=10,
                  bg=PANEL, fg="#555", relief="flat", bd=0, cursor="hand2",
                  font=("Segoe UI", 9),
                  highlightthickness=1, highlightbackground=BORDER
                  ).pack(side="right", padx=(6, 0))
        tk.Button(bf, text="Kaydet", command=self._save, width=10,
                  bg=ACCENT, fg="white", relief="flat", bd=0, cursor="hand2",
                  font=("Segoe UI", 9, "bold"),
                  activebackground="#333", activeforeground="white"
                  ).pack(side="right")

        self.bind("<Return>", lambda _: self._save())
        self.bind("<Escape>", lambda _: self.destroy())
        self._center(parent)

    def _save(self):
        self.result = {}
        for key, _ in self.LABELS:
            if key == "durum":
                self.result[key] = self._durum_var.get()
            else:
                self.result[key] = self._entries[key].get().strip()
        self.destroy()


# ─── Ana Uygulama ─────────────────────────────────────────────────────────────


# ─── İstatistik Penceresi ─────────────────────────────────────────────────────


# ─── Takvim Penceresi ─────────────────────────────────────────────────────────

class CalendarWindow(tk.Toplevel):
    """
    Aylık takvim görünümü.
    - Bitim tarihleri takvimde işaretlenir.
    - Kırmızı (≤7 gün), Sarı (8-15 gün), Mavi (normal).
    - Tarihe tıklayınca ana tabloda o güne ait kayıtlar filtrelenir.
    - Ay navigasyonu ile ileri-geri gidilebilir.
    """

    DAYS_TR   = ["Pzt", "Sal", "Çar", "Per", "Cum", "Cmt", "Paz"]
    MONTHS_TR = ["", "Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran",
                 "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"]

    def __init__(self, parent, rows: list, dark: bool, on_date_click=None):
        super().__init__(parent)
        self.title("Takvim")
        self.geometry("760x580")
        self.minsize(640, 480)
        self.transient(parent)

        self._rows       = rows
        self._dark       = dark
        self._on_click   = on_date_click  # callback(date_str) → filtreler ana tabloyu

        # Tema
        self._bg    = "#1e1e2e" if dark else "#f0f2f5"
        self._panel = "#2a2a3e" if dark else "#ffffff"
        self._fg    = "#ccccdd" if dark else "#1a1a1a"
        self._muted = "#8888aa" if dark else "#888888"
        self._brd   = "#3a3a5a" if dark else "#e0e0e0"
        self._hdr   = "#1a1a2e" if dark else "#1a1a1a"

        self.configure(bg=self._bg)

        # Başlangıç ayı: bugün
        today = date.today()
        self._year  = today.year
        self._month = today.month

        # Tarih → [row, ...] haritası
        self._date_map = self._build_date_map()

        self._build_ui()
        self._draw_calendar()

    # ── Veri Haritası ─────────────────────────────────────────────────────────

    def _build_date_map(self):
        """Her bitim tarihine ait satırları eşleştirir."""
        dmap = {}
        for r in self._rows:
            bt = r.get("bitimTarihi", "").strip()
            if not bt:
                continue
            dmap.setdefault(bt, []).append(r)
        return dmap

    # ── UI ────────────────────────────────────────────────────────────────────

    def _build_ui(self):
        # Navigasyon çubuğu
        nav = tk.Frame(self, bg=self._hdr, height=52)
        nav.pack(fill="x")
        nav.pack_propagate(False)

        tk.Button(nav, text="◀", command=self._prev_month,
                  bg=self._hdr, fg="white", relief="flat", bd=0,
                  font=("Segoe UI", 13), cursor="hand2",
                  activebackground="#333", activeforeground="white",
                  padx=16).pack(side="left", pady=8)

        self._month_lbl = tk.Label(nav, text="", font=("Segoe UI", 13, "bold"),
                                    bg=self._hdr, fg="white")
        self._month_lbl.pack(side="left", expand=True)

        tk.Button(nav, text="▶", command=self._next_month,
                  bg=self._hdr, fg="white", relief="flat", bd=0,
                  font=("Segoe UI", 13), cursor="hand2",
                  activebackground="#333", activeforeground="white",
                  padx=16).pack(side="right", pady=8)

        tk.Button(nav, text="Bugün", command=self._goto_today,
                  bg="#2e2e3e", fg="#aaaacc", relief="flat", bd=0,
                  font=("Segoe UI", 9), cursor="hand2",
                  activebackground="#444", padx=10).pack(side="right", pady=14)

        # Gün başlıkları
        hdr_row = tk.Frame(self, bg=self._bg)
        hdr_row.pack(fill="x", padx=12, pady=(10, 0))
        for d in self.DAYS_TR:
            tk.Label(hdr_row, text=d, font=("Segoe UI", 9, "bold"),
                     fg=self._muted, bg=self._bg, width=9, anchor="center"
                     ).pack(side="left", expand=True, fill="x")

        # Takvim ızgarası
        self._grid_frame = tk.Frame(self, bg=self._bg)
        self._grid_frame.pack(fill="both", expand=True, padx=12, pady=6)

        # Alt bilgi
        legend = tk.Frame(self, bg=self._bg)
        legend.pack(fill="x", padx=14, pady=(0, 10))

        for color, label in [
            ("#1a1a1a", "Kritik (≤7 gün)"),
            ("#f5c518", "Yaklaşıyor (8-15 gün)"),
            ("#4e79a7", "Normal"),
            ("#2ecc71", "Tamamlandı"),
        ]:
            dot = tk.Frame(legend, bg=color, width=12, height=12)
            dot.pack(side="left", padx=(0,4))
            tk.Label(legend, text=label, font=("Segoe UI", 8),
                     fg=self._muted, bg=self._bg).pack(side="left", padx=(0,16))

    # ── Takvim Çizimi ─────────────────────────────────────────────────────────

    def _draw_calendar(self):
        # Başlık güncelle
        self._month_lbl.config(
            text=f"{self.MONTHS_TR[self._month]}  {self._year}")

        # Önceki hücreleri temizle
        for w in self._grid_frame.winfo_children():
            w.destroy()

        import calendar
        cal = calendar.monthcalendar(self._year, self._month)
        today = date.today()

        for week in cal:
            row_f = tk.Frame(self._grid_frame, bg=self._bg)
            row_f.pack(fill="both", expand=True, pady=2)

            for day in week:
                cell = tk.Frame(row_f, bg=self._panel,
                                highlightthickness=1, highlightbackground=self._brd,
                                width=90, height=70)
                cell.pack(side="left", expand=True, fill="both", padx=2)
                cell.pack_propagate(False)

                if day == 0:
                    cell.configure(bg=self._bg,
                                   highlightbackground=self._bg)
                    continue

                cell_date = date(self._year, self._month, day)
                date_str  = cell_date.strftime("%d.%m.%Y")
                records   = self._date_map.get(date_str, [])
                days_left = (cell_date - today).days

                # Renk belirleme
                cell_bg   = self._panel
                day_color = self._fg
                dot_color = None

                if records:
                    # En kritik kaydı baz al
                    durumlar = [r.get("durum","") for r in records]
                    if "Tamamlandı" in durumlar and all(d=="Tamamlandı" for d in durumlar):
                        cell_bg   = "#1a3d2e" if self._dark else "#eafaf1"
                        dot_color = "#2ecc71"
                    elif days_left <= 0:
                        cell_bg   = "#3d1a1a" if self._dark else "#fff0f0"
                        dot_color = "#e74c3c"
                    elif days_left <= 7:
                        cell_bg   = "#2a1a1a" if self._dark else "#1a1a1a"
                        day_color = "#ffffff"
                        dot_color = "#ffffff"
                    elif days_left <= 15:
                        cell_bg   = "#3d3510" if self._dark else "#fffbea"
                        dot_color = "#f5c518"
                    else:
                        cell_bg   = "#1a2a3d" if self._dark else "#eaf2fb"
                        dot_color = "#4e79a7"

                # Bugün ise çerçeve
                border_c = "#f5c518" if cell_date == today else self._brd
                cell.configure(bg=cell_bg,
                               highlightbackground=border_c,
                               highlightthickness=2 if cell_date == today else 1)

                # Gün numarası
                tk.Label(cell, text=str(day),
                         font=("Segoe UI", 10, "bold" if cell_date == today else "normal"),
                         bg=cell_bg, fg=day_color,
                         anchor="nw").pack(anchor="nw", padx=5, pady=(3,0))

                # Kayıt bilgisi
                if records:
                    count_lbl = tk.Label(cell,
                                         text=f"{len(records)} kayıt",
                                         font=("Segoe UI", 7, "bold"),
                                         bg=cell_bg, fg=dot_color or day_color,
                                         anchor="sw", cursor="hand2")
                    count_lbl.pack(anchor="sw", padx=5, pady=(0,3))

                    # İlk 2 kaydın ruhsat sahibini göster
                    for r in records[:2]:
                        rs = r.get("ruhsatSahibi","") or r.get("dosyaAdi","")
                        rs = rs[:14] + "…" if len(rs) > 14 else rs
                        tk.Label(cell, text=rs,
                                 font=("Segoe UI", 7),
                                 bg=cell_bg, fg=dot_color or day_color,
                                 anchor="w").pack(anchor="w", padx=5)

                # Tıklama olayı
                if records:
                    for w in [cell] + cell.winfo_children():
                        w.bind("<Button-1>",
                               lambda e, ds=date_str: self._on_date_click(ds))
                        w.configure(cursor="hand2")

    # ── Navigasyon ───────────────────────────────────────────────────────────

    def _prev_month(self):
        if self._month == 1:
            self._month, self._year = 12, self._year - 1
        else:
            self._month -= 1
        self._draw_calendar()

    def _next_month(self):
        if self._month == 12:
            self._month, self._year = 1, self._year + 1
        else:
            self._month += 1
        self._draw_calendar()

    def _goto_today(self):
        today = date.today()
        self._year, self._month = today.year, today.month
        self._draw_calendar()

    # ── Tarih Tıklama ────────────────────────────────────────────────────────

    def _on_date_click(self, date_str: str):
        records = self._date_map.get(date_str, [])
        if not records:
            return
        # Ana tabloya filtre uygula
        if self._on_click:
            self._on_click(date_str)
            self.focus_force()

        # Popup: o güne ait kayıtlar
        popup = tk.Toplevel(self)
        popup.title(f"{date_str} — Kayıtlar")
        popup.geometry("480x320")
        popup.transient(self)
        popup.grab_set()
        popup.configure(bg=self._bg)

        tk.Label(popup, text=f"{date_str} tarihinde biten kayıtlar",
                 font=("Segoe UI", 11, "bold"),
                 bg=self._bg, fg=self._fg).pack(anchor="w", padx=14, pady=(14,8))

        frame = tk.Frame(popup, bg=self._bg)
        frame.pack(fill="both", expand=True, padx=14, pady=(0,10))

        cols = ("ruhsatSahibi","sicilNo","il","ilce","durum")
        lbls = ("Ruhsat Sahibi","Sicil No","İl","İlçe","Durum")
        tree = ttk.Treeview(frame, columns=cols, show="headings",
                            selectmode="none", height=8)
        for c, l in zip(cols, lbls):
            tree.heading(c, text=l)
            tree.column(c, width=80 if c != "ruhsatSahibi" else 160, stretch=True)
        for r in records:
            tree.insert("", "end", values=[r.get(c,"") for c in cols])
        tree.pack(fill="both", expand=True)

        tk.Button(popup, text="Kapat", command=popup.destroy,
                  bg=self._hdr, fg="white", relief="flat", bd=0,
                  font=("Segoe UI", 9), padx=16, pady=5,
                  cursor="hand2").pack(pady=(0,10))

class StatsWindow(tk.Toplevel):

    PALETTE = ["#4e79a7","#f28e2b","#e15759","#76b7b2",
               "#59a14f","#edc948","#b07aa1","#ff9da7","#9c755f"]

    def __init__(self, parent, rows: list, dark: bool):
        super().__init__(parent)
        self.title("İstatistikler")
        self.geometry("900x620")
        self.minsize(700, 500)
        self.transient(parent)
        self.grab_set()

        bg   = "#1e1e2e" if dark else "#f0f2f5"
        panel= "#2a2a3e" if dark else "#ffffff"
        fg   = "#ccccdd" if dark else "#1a1a1a"
        muted= "#8888aa" if dark else "#888888"
        brd  = "#3a3a5a" if dark else "#e0e0e0"

        self.configure(bg=bg)
        self._bg = bg; self._panel = panel
        self._fg = fg; self._muted = muted
        self._brd = brd; self._dark = dark

        self._build(rows)

    # ── Veri Hazırlama ────────────────────────────────────────────────────────

    def _prepare(self, rows):
        from collections import Counter
        today = date.today()

        total = len(rows)
        doldu = kritik = yaklasan = normal = 0

        ay_counter = Counter()   # "Oca 2026" -> count
        il_counter = Counter()
        durum_counter = Counter()

        for r in rows:
            d = _days_until(r.get("bitimTarihi",""))
            if d is None:
                normal += 1
            elif d <= 0:
                doldu += 1
            elif d <= 7:
                kritik += 1
            elif d <= 15:
                yaklasan += 1
            else:
                normal += 1

            # Aylık dağılım
            bt = r.get("bitimTarihi","")
            try:
                from datetime import datetime as _dt2
                for fmt in ("%d.%m.%Y","%d/%m/%Y"):
                    try:
                        dt = _dt2.strptime(bt.strip(), fmt)
                        ay_key = dt.strftime("%b %Y")
                        ay_counter[ay_key] += 1
                        break
                    except Exception:
                        pass
            except Exception:
                pass

            il = r.get("il","").strip()
            if il:
                il_counter[il] += 1

            dur = r.get("durum","").strip() or "—"
            durum_counter[dur] += 1

        # Aylık: sırala
        from datetime import datetime as _dt3
        def _ay_sort(k):
            try:
                return _dt3.strptime(k, "%b %Y")
            except Exception:
                return _dt3(2099,1,1)

        ay_sorted = sorted(ay_counter.items(), key=lambda x: _ay_sort(x[0]))

        return {
            "total": total, "doldu": doldu, "kritik": kritik,
            "yaklasan": yaklasan, "normal": normal,
            "aylar": ay_sorted,
            "iller": il_counter.most_common(8),
            "durumlar": durum_counter.most_common(),
        }

    # ── UI ────────────────────────────────────────────────────────────────────

    def _build(self, rows):
        data = self._prepare(rows)

        # ── Özet Kartları ──────────────────────────────────────────────────
        card_row = tk.Frame(self, bg=self._bg)
        card_row.pack(fill="x", padx=16, pady=(14, 0))

        cards = [
            ("Toplam",      str(data["total"]),    "#4e79a7"),
            ("Süresi Doldu",str(data["doldu"]),    "#e15759"),
            ("Kritik (≤7g)",str(data["kritik"]),   "#1a1a1a"),
            ("Yaklaşıyor",  str(data["yaklasan"]), "#f28e2b"),
            ("Normal",      str(data["normal"]),   "#59a14f"),
        ]
        for lbl, val, color in cards:
            f = tk.Frame(card_row, bg=self._panel,
                         highlightthickness=1, highlightbackground=self._brd)
            f.pack(side="left", expand=True, fill="x", padx=5)
            tk.Frame(f, bg=color, height=4).pack(fill="x")
            tk.Label(f, text=val, font=("Segoe UI", 22, "bold"),
                     bg=self._panel, fg=color).pack(pady=(10,2))
            tk.Label(f, text=lbl, font=("Segoe UI", 8),
                     bg=self._panel, fg=self._muted).pack(pady=(0,10))

        # ── Grafikler ──────────────────────────────────────────────────────
        charts = tk.Frame(self, bg=self._bg)
        charts.pack(fill="both", expand=True, padx=16, pady=12)

        # Sol: aylık çubuk grafik
        left_card = tk.Frame(charts, bg=self._panel,
                             highlightthickness=1, highlightbackground=self._brd)
        left_card.pack(side="left", fill="both", expand=True, padx=(0,6))
        tk.Label(left_card, text="Aylara Göre Bitim Tarihi Dağılımı",
                 font=("Segoe UI", 9, "bold"),
                 bg=self._panel, fg=self._fg).pack(anchor="w", padx=12, pady=(10,4))
        bar_canvas = tk.Canvas(left_card, bg=self._panel,
                               highlightthickness=0, height=280)
        bar_canvas.pack(fill="both", expand=True, padx=8, pady=(0,10))
        bar_canvas.bind("<Configure>",
                        lambda e, d=data: self._draw_bar(bar_canvas, d["aylar"]))
        self._draw_bar(bar_canvas, data["aylar"])

        # Sağ: iki pasta grafiği
        right_col = tk.Frame(charts, bg=self._bg)
        right_col.pack(side="left", fill="both", padx=(6,0))

        for title, items in [
            ("Durum Dağılımı",   data["durumlar"]),
            ("İllere Göre Dağılım", data["iller"]),
        ]:
            pc = tk.Frame(right_col, bg=self._panel,
                          highlightthickness=1, highlightbackground=self._brd)
            pc.pack(fill="both", expand=True, pady=(0,6) if title.startswith("Durum") else 0)
            tk.Label(pc, text=title, font=("Segoe UI", 9, "bold"),
                     bg=self._panel, fg=self._fg).pack(anchor="w", padx=12, pady=(8,2))
            pie_c = tk.Canvas(pc, bg=self._panel, highlightthickness=0, height=180, width=320)
            pie_c.pack(fill="both", expand=True, padx=8, pady=(0,8))
            pie_c.bind("<Configure>",
                       lambda e, cv=pie_c, it=items: self._draw_pie(cv, it))
            self._draw_pie(pie_c, items)

    # ── Çubuk Grafik ─────────────────────────────────────────────────────────

    def _draw_bar(self, canvas, aylar):
        canvas.delete("all")
        canvas.update_idletasks()
        W = canvas.winfo_width()
        H = canvas.winfo_height()
        if W < 10 or H < 10 or not aylar:
            return

        pad_l, pad_r, pad_t, pad_b = 44, 16, 12, 36
        cw = W - pad_l - pad_r
        ch = H - pad_t - pad_b
        max_v = max(v for _, v in aylar) or 1
        bar_w = max(6, cw // len(aylar) - 6)
        gap   = (cw - bar_w * len(aylar)) // max(len(aylar),1)
        color = "#4e79a7" if not self._dark else "#7aafd4"
        txt_c = self._fg

        # Y ekseni çizgileri
        for i in range(1, 6):
            y = pad_t + ch - int(ch * i / 5)
            canvas.create_line(pad_l, y, W-pad_r, y,
                               fill=self._brd, dash=(2,4))
            canvas.create_text(pad_l-4, y, text=str(int(max_v*i/5)),
                               anchor="e", font=("Segoe UI",7), fill=self._muted)

        # Çubuklar
        for i, (ay, val) in enumerate(aylar):
            x0 = pad_l + i*(bar_w + gap) + gap//2
            x1 = x0 + bar_w
            bh = int(ch * val / max_v)
            y0 = pad_t + ch - bh
            y1 = pad_t + ch
            canvas.create_rectangle(x0, y0, x1, y1, fill=color, outline="")
            canvas.create_text((x0+x1)//2, y0-4, text=str(val),
                               font=("Segoe UI",7,"bold"), fill=txt_c)
            canvas.create_text((x0+x1)//2, y1+10, text=ay,
                               font=("Segoe UI",7), fill=txt_c, angle=0)

    # ── Pasta Grafik ─────────────────────────────────────────────────────────

    def _draw_pie(self, canvas, items):
        canvas.delete("all")
        canvas.update_idletasks()
        W = canvas.winfo_width()
        H = canvas.winfo_height()
        if W < 10 or H < 10 or not items:
            return

        total = sum(v for _, v in items) or 1
        r = min(W//2, H) // 2 - 10
        cx = W // 3
        cy = H // 2
        import math

        start = -90.0
        for i, (lbl, val) in enumerate(items):
            extent = 360.0 * val / total
            color  = self.PALETTE[i % len(self.PALETTE)]
            canvas.create_arc(cx-r, cy-r, cx+r, cy+r,
                              start=start, extent=extent,
                              fill=color, outline=self._panel, width=2)
            start += extent

        # Lejant
        lx = cx + r + 16
        ly = 10
        for i, (lbl, val) in enumerate(items):
            color = self.PALETTE[i % len(self.PALETTE)]
            canvas.create_rectangle(lx, ly+i*20, lx+12, ly+i*20+12,
                                    fill=color, outline="")
            pct = f"{val/total*100:.0f}%"
            canvas.create_text(lx+16, ly+i*20+6,
                               text=f"{lbl}  {val} ({pct})",
                               anchor="w", font=("Segoe UI",8), fill=self._fg)



_AppBase = TkinterDnD.Tk if _HAS_DND else tk.Tk

import collections, configparser

# ─── Renkler (iki tema) ───────────────────────────────────────────────────────

LIGHT = {
    "BG":       "#f4f6f9", "PANEL":   "#ffffff", "BORDER":  "#e2e8f0",
    "ACCENT":   "#1a1a2e", "ACCENT2": "#16213e", "SEL":     "#e8f0fe",
    "FG":       "#1a1a2e", "MUTED":   "#94a3b8",
    "TV_BG":    "#ffffff", "TV_ODD":  "#f8fafc", "TV_EVEN": "#ffffff",
    "TV_HDR":   "#f1f5f9", "TV_HDR_FG": "#475569",
    "SB_BG":    "#e2e8f0", "SB_FG":   "#64748b",
    "BTN_BG":   "#ffffff", "BTN_FG":  "#374151",
    "BTN_PRI":  "#1a1a2e", "BTN_PRI_FG": "#ffffff",
    "BTN_DNG":  "#fee2e2", "BTN_DNG_FG": "#991b1b",
    "CANVAS":   "#f1f5f9", "GREEN":   "#059669",
    "ORANGE":   "#d97706", "RED":     "#dc2626",
}
DARK = {
    "BG":       "#0f0f1a", "PANEL":   "#1a1a2e", "BORDER":  "#2d2d4e",
    "ACCENT":   "#6366f1", "ACCENT2": "#4f46e5", "SEL":     "#2d2d4e",
    "FG":       "#e2e8f0", "MUTED":   "#64748b",
    "TV_BG":    "#1a1a2e", "TV_ODD":  "#161626", "TV_EVEN": "#1a1a2e",
    "TV_HDR":   "#0f0f1a", "TV_HDR_FG": "#94a3b8",
    "SB_BG":    "#0f0f1a", "SB_FG":   "#64748b",
    "BTN_BG":   "#1e1e38", "BTN_FG":  "#cbd5e1",
    "BTN_PRI":  "#6366f1", "BTN_PRI_FG": "#ffffff",
    "BTN_DNG":  "#3b1a1a", "BTN_DNG_FG": "#fca5a5",
    "CANVAS":   "#0f0f1a", "GREEN":   "#10b981",
    "ORANGE":   "#f59e0b", "RED":     "#ef4444",
}


# ─── Masaüstü Widget ──────────────────────────────────────────────────────────

class DesktopWidget(tk.Toplevel):
    """Her zaman üstte duran küçük özet widget."""

    def __init__(self, parent, get_rows_fn, dark: bool, on_show_main):
        super().__init__(parent)
        self._get_rows  = get_rows_fn
        self._dark      = dark
        self._on_show   = on_show_main
        self._dragging  = False
        self._drag_x = self._drag_y = 0

        self.overrideredirect(True)   # çerçevesiz
        self.attributes("-topmost", True)
        self.attributes("-alpha", 0.93)
        self.geometry("220x130+20+20")

        self._build()
        self.refresh()

    def _t(self, key):
        return (DARK if self._dark else LIGHT)[key]

    def _build(self):
        self._fr = tk.Frame(self, bg=self._t("PANEL"),
                            highlightthickness=2,
                            highlightbackground=self._t("ACCENT"))
        self._fr.pack(fill="both", expand=True)

        # Başlık çubuğu (sürükleme)
        hdr = tk.Frame(self._fr, bg=self._t("ACCENT"), height=28)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        tk.Label(hdr, text="⬡  MAPEG PDF Reader",
                 font=("Segoe UI", 8, "bold"),
                 bg=self._t("ACCENT"), fg="white").pack(side="left", padx=8)
        tk.Button(hdr, text="✕", command=self.withdraw,
                  bg=self._t("ACCENT"), fg="#aaa", relief="flat", bd=0,
                  font=("Segoe UI", 9), cursor="hand2",
                  activebackground=self._t("ACCENT2"),
                  activeforeground="white").pack(side="right", padx=4)

        hdr.bind("<ButtonPress-1>",   self._drag_start)
        hdr.bind("<B1-Motion>",       self._drag_move)

        # İçerik
        body = tk.Frame(self._fr, bg=self._t("PANEL"))
        body.pack(fill="both", expand=True, padx=10, pady=6)

        self._lbl_total    = self._make_row(body, "📋 Toplam",    "—")
        self._lbl_critical = self._make_row(body, "🔴 Kritik",    "—", "#ef4444")
        self._lbl_upcoming = self._make_row(body, "🟡 Yaklaşıyor","—", "#f59e0b")

        # Aç butonu
        tk.Button(self._fr, text="Programı Aç",
                  command=self._on_show,
                  bg=self._t("ACCENT"), fg="white",
                  relief="flat", bd=0, font=("Segoe UI", 8, "bold"),
                  cursor="hand2", pady=4,
                  activebackground=self._t("ACCENT2"),
                  activeforeground="white").pack(fill="x", padx=10, pady=(0,8))

    def _make_row(self, parent, label, val, color=None):
        f = tk.Frame(parent, bg=self._t("PANEL"))
        f.pack(fill="x", pady=1)
        tk.Label(f, text=label, font=("Segoe UI", 8),
                 bg=self._t("PANEL"),
                 fg=color or self._t("MUTED")).pack(side="left")
        lbl = tk.Label(f, text=val, font=("Segoe UI", 8, "bold"),
                       bg=self._t("PANEL"),
                       fg=color or self._t("FG"))
        lbl.pack(side="right")
        return lbl

    def refresh(self):
        rows   = self._get_rows()
        total  = len(rows)
        crit   = sum(1 for r in rows if (d:=_days_until(r.get("bitimTarihi",""))) is not None and d<=7)
        yakl   = sum(1 for r in rows if (d:=_days_until(r.get("bitimTarihi",""))) is not None and 8<=d<=15)
        self._lbl_total.config(text=str(total))
        self._lbl_critical.config(text=str(crit) if crit else "—")
        self._lbl_upcoming.config(text=str(yakl) if yakl else "—")
        self.after(30000, self.refresh)   # 30 sn'de bir yenile

    def _drag_start(self, e):
        self._drag_x, self._drag_y = e.x_root, e.y_root

    def _drag_move(self, e):
        dx = e.x_root - self._drag_x
        dy = e.y_root - self._drag_y
        x  = self.winfo_x() + dx
        y  = self.winfo_y() + dy
        self.geometry(f"+{x}+{y}")
        self._drag_x, self._drag_y = e.x_root, e.y_root


# ─── Ana Uygulama ─────────────────────────────────────────────────────────────

class App(_AppBase):

    def __init__(self):
        super().__init__()
        self.title("MAPEG PDF Reader")
        self.geometry("1380x780")
        self.minsize(960, 560)

        self.rows        = []
        self._lock       = threading.Lock()
        self._logo_refs  = []
        self._sort_states= {}
        self._dark_mode  = False
        self._filter_text= tk.StringVar()
        self._preview_img= None
        self._preview_pdf_path  = None
        self._preview_page_data = None
        self._undo_stack = collections.deque(maxlen=50)  # [(op, data), ...]
        self._widget_win = None

        self._filter_text.trace_add("write", lambda *_: self._apply_filter())

        self._check_deps()
        self._build_ui()
        self._apply_theme()
        self._setup_dnd()
        self._setup_shortcuts()
        self._load_saved_data()
        self.after(400, self._check_warnings)

    # ── Tema yardımcıları ─────────────────────────────────────────────────────

    def _t(self, key):
        return (DARK if self._dark_mode else LIGHT)[key]

    def _toggle_theme(self):
        self._dark_mode = not self._dark_mode
        self._apply_theme()
        if self._widget_win:
            self._widget_win._dark = self._dark_mode

    def _apply_theme(self):
        t = DARK if self._dark_mode else LIGHT
        self.configure(bg=t["BG"])

        s = ttk.Style(self)
        s.theme_use("clam")
        s.configure("Treeview", font=("Segoe UI", 9), rowheight=28,
                    background=t["TV_BG"], fieldbackground=t["TV_BG"],
                    foreground=t["FG"], borderwidth=0)
        s.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"),
                    background=t["TV_HDR"], foreground=t["TV_HDR_FG"],
                    relief="flat", borderwidth=0)
        s.map("Treeview",
              background=[("selected", t["SEL"])],
              foreground=[("selected", t["FG"])])
        s.configure("TScrollbar", troughcolor=t["BG"],
                    background=t["BORDER"], bordercolor=t["BG"])

        try:
            self._tree.tag_configure("odd",  background=t["TV_ODD"])
            self._tree.tag_configure("even", background=t["TV_EVEN"])
            for _d, (_bg, _fg) in DURUM_COLORS.items():
                self._tree.tag_configure(f"durum_{_d}", background=_bg, foreground=_fg)
            self._restripe()
        except Exception:
            pass

        # Tüm kayıtlı widget'ları güncelle
        self._repaint_all()

        # Tema butonu
        try:
            txt = "☀  Açık" if self._dark_mode else "🌙  Koyu"
            self._theme_btn.config(text=txt,
                                   bg=t["BTN_BG"], fg=t["BTN_FG"])
        except Exception:
            pass

    def _repaint_all(self):
        t = DARK if self._dark_mode else LIGHT

        def _paint(widget):
            cls = widget.__class__.__name__
            try:
                if cls == "Frame":
                    bg = widget.cget("bg")
                    for old, new in [(LIGHT["BG"], t["BG"]),
                                     (LIGHT["PANEL"], t["PANEL"]),
                                     (DARK["BG"], t["BG"]),
                                     (DARK["PANEL"], t["PANEL"])]:
                        if bg == old:
                            widget.configure(bg=new)
                            break
                elif cls == "Label":
                    widget.configure(fg=t["FG"] if widget.cget("fg") not in ("#ffffff","#aaaaaa","white") else widget.cget("fg"))
            except Exception:
                pass
            for child in widget.winfo_children():
                _paint(child)

        try:
            self._status_bar.configure(bg=t["SB_BG"])
            self._status_lbl.configure(bg=t["SB_BG"], fg=t["SB_FG"])
            self._summary_lbl.configure(fg=t["MUTED"], bg=t["BG"])
        except Exception:
            pass

        try:
            canvas_bg = t["CANVAS"]
            self._prev_canvas.configure(bg=canvas_bg)
            self._prev_placeholder.configure(bg=canvas_bg, fg=t["MUTED"])
        except Exception:
            pass

    # ── Bağımlılık kontrolü ───────────────────────────────────────────────────

    def _check_deps(self):
        if pdfplumber is None:
            messagebox.showerror("Eksik Kütüphane",
                "pdfplumber kurulu değil!\n\npip install pdfplumber")
            self.after(100, self.destroy)

    # ── Kısayollar ────────────────────────────────────────────────────────────

    def _setup_shortcuts(self):
        self.bind("<Control-n>", lambda e: self._select_files())
        self.bind("<Control-N>", lambda e: self._select_files())
        self.bind("<Control-f>", lambda e: self._focus_search())
        self.bind("<Control-F>", lambda e: self._focus_search())
        self.bind("<Control-s>", lambda e: self._export_xlsx())
        self.bind("<Control-S>", lambda e: self._export_xlsx())
        self.bind("<Control-b>", lambda e: self._backup())
        self.bind("<Control-B>", lambda e: self._backup())
        self.bind("<Control-z>", lambda e: self._undo())
        self.bind("<Control-Z>", lambda e: self._undo())
        self.bind("<Control-i>", lambda e: self._open_stats())
        self.bind("<Control-I>", lambda e: self._open_stats())
        self.bind("<Control-k>", lambda e: self._open_calendar())
        self.bind("<Control-K>", lambda e: self._open_calendar())
        self.bind("<Control-d>", lambda e: self._toggle_theme())
        self.bind("<Control-D>", lambda e: self._toggle_theme())
        self.bind("<Control-w>", lambda e: self._toggle_widget())
        self.bind("<Control-W>", lambda e: self._toggle_widget())
        self.bind("<Delete>",    lambda e: self._delete_selected())
        self.bind("<F5>",        lambda e: self._check_warnings())
        self.bind("<Escape>",    lambda e: self._filter_text.set(""))

    def _focus_search(self):
        try:
            self._search_entry.focus_set()
            self._search_entry.select_range(0, tk.END)
        except Exception:
            pass

    def _delete_selected(self):
        sel = self._tree.selection()
        if sel and messagebox.askyesno("Sil", "Seçili kayıt silinsin mi?"):
            self._delete_row(sel[0])

    # ── Logo ──────────────────────────────────────────────────────────────────

    def _place_logo(self, parent, size, bg_color):
        _, tk_img = load_logo(size)
        if tk_img is None:
            return
        self._logo_refs.append(tk_img)
        tk.Label(parent, image=tk_img, bg=bg_color, cursor="arrow"
                 ).pack(side="left", padx=(0, 10))

    # ── Modern buton fabrikası ────────────────────────────────────────────────

    def _btn(self, parent, icon, label, cmd, kind="default", side="right", padx=3):
        colors = {
            "default": (self._t("BTN_BG"),  self._t("BTN_FG"),  self._t("BORDER")),
            "primary": (self._t("BTN_PRI"), self._t("BTN_PRI_FG"), self._t("BTN_PRI")),
            "danger":  (self._t("BTN_DNG"), self._t("BTN_DNG_FG"), self._t("BTN_DNG")),
        }
        bg, fg, brd = colors.get(kind, colors["default"])
        b = tk.Button(parent, text=f"{icon}  {label}" if icon else label,
                      command=cmd, bg=bg, fg=fg,
                      relief="flat", bd=0, cursor="hand2",
                      font=("Segoe UI", 9),
                      activebackground=self._t("SEL"),
                      activeforeground=self._t("FG"),
                      padx=12, pady=6,
                      highlightthickness=1,
                      highlightbackground=brd)
        b.pack(side=side, padx=padx, pady=0)
        return b

    # ── UI ────────────────────────────────────────────────────────────────────

    def _build_ui(self):
        t = LIGHT  # başlangıç teması

        # ── Header ────────────────────────────────────────────────────────────
        hdr = tk.Frame(self, bg=t["ACCENT"], height=58)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)

        left_g = tk.Frame(hdr, bg=t["ACCENT"])
        left_g.pack(side="left", padx=18, pady=8)
        self._place_logo(left_g, 40, t["ACCENT"])

        tf = tk.Frame(left_g, bg=t["ACCENT"])
        tf.pack(side="left")
        tk.Label(tf, text="MAPEG PDF Reader", font=("Segoe UI", 13, "bold"),
                 bg=t["ACCENT"], fg="white").pack(anchor="w")
        tk.Label(tf, text="Mert Berk · v2.0", font=("Segoe UI", 8),
                 bg=t["ACCENT"], fg="#9999bb").pack(anchor="w")

        # Sağ üst butonlar
        right_g = tk.Frame(hdr, bg=t["ACCENT"])
        right_g.pack(side="right", padx=12, pady=10)

        self._theme_btn = tk.Button(right_g, text="🌙  Koyu",
                                     command=self._toggle_theme,
                                     bg="#2a2a44", fg="#9999cc",
                                     relief="flat", bd=0, cursor="hand2",
                                     font=("Segoe UI", 8),
                                     activebackground="#3a3a5e",
                                     activeforeground="white",
                                     padx=10, pady=4)
        self._theme_btn.pack(side="right", padx=4)

        tk.Button(right_g, text="⊞  Widget",
                  command=self._toggle_widget,
                  bg="#2a2a44", fg="#9999cc",
                  relief="flat", bd=0, cursor="hand2",
                  font=("Segoe UI", 8),
                  activebackground="#3a3a5e", activeforeground="white",
                  padx=10, pady=4).pack(side="right", padx=4)

        # ── Toolbar ───────────────────────────────────────────────────────────
        toolbar = tk.Frame(self, bg=t["BG"], height=48)
        toolbar.pack(fill="x", padx=16, pady=(10, 0))
        toolbar.pack_propagate(False)

        # Sol: arama
        sf = tk.Frame(toolbar, bg=t["PANEL"],
                      highlightthickness=1, highlightbackground=t["BORDER"])
        sf.pack(side="left", ipady=2)
        tk.Label(sf, text="🔍", font=("Segoe UI", 10),
                 bg=t["PANEL"], fg=t["MUTED"]).pack(side="left", padx=(8,2))
        self._search_entry = tk.Entry(sf, textvariable=self._filter_text,
                                       font=("Segoe UI", 9), relief="flat",
                                       bd=0, bg=t["PANEL"], width=24,
                                       fg=t["FG"])
        self._search_entry.pack(side="left", pady=6, padx=(0,10))

        # Orta: özet
        self._summary_lbl = tk.Label(toolbar, text="",
                                      font=("Segoe UI", 9),
                                      fg=t["MUTED"], bg=t["BG"])
        self._summary_lbl.pack(side="left", padx=14)

        # Sağ: aksiyon butonları
        btn_frame = tk.Frame(toolbar, bg=t["BG"])
        btn_frame.pack(side="right")

        for icon, label, cmd, kind in [
            ("🗑",  "Temizle",      self._clear,        "danger"),
            ("↩",  "Geri Al",      self._undo,          "default"),
            ("💾",  "Yedek",        self._backup,        "default"),
            ("📅",  "Takvim",       self._open_calendar, "default"),
            ("📊",  "İstatistik",   self._open_stats,    "default"),
            ("⬇",  "CSV",          self._export_csv,    "default"),
            ("⬇",  "Excel",        self._export_xlsx,   "primary"),
            ("📂",  "PDF Yükle",   self._select_files,  "primary"),
        ]:
            self._btn(btn_frame, icon, label, cmd, kind, side="right")

        # ── Body ──────────────────────────────────────────────────────────────
        body = tk.Frame(self, bg=t["BG"])
        body.pack(fill="both", expand=True, padx=16, pady=10)

        # Sol panel
        left = tk.Frame(body, bg=t["BG"], width=210)
        left.pack(side="left", fill="y", padx=(0,10))
        left.pack_propagate(False)

        # Kuyruk kartı
        q_card = tk.Frame(left, bg=t["PANEL"],
                          highlightthickness=1, highlightbackground=t["BORDER"])
        q_card.pack(fill="both", expand=True)
        tk.Frame(q_card, bg=t["ACCENT"], height=3).pack(fill="x")

        q_hdr = tk.Frame(q_card, bg=t["PANEL"])
        q_hdr.pack(fill="x", padx=10, pady=(8,4))
        tk.Label(q_hdr, text="İşlem Kuyruğu",
                 font=("Segoe UI", 9, "bold"),
                 bg=t["PANEL"], fg=t["FG"]).pack(side="left")

        self._q_list = tk.Listbox(q_card, font=("Segoe UI", 8),
                                   bd=0, relief="flat", selectmode="none",
                                   activestyle="none",
                                   bg=t["PANEL"], fg=t["FG"])
        q_sb = ttk.Scrollbar(q_card, command=self._q_list.yview)
        self._q_list.configure(yscrollcommand=q_sb.set)
        q_sb.pack(side="right", fill="y")
        self._q_list.pack(fill="both", expand=True, padx=4, pady=4)

        # Sağ panel — PanedWindow
        right = tk.Frame(body, bg=t["BG"])
        right.pack(side="left", fill="both", expand=True)

        paned = tk.PanedWindow(right, orient="horizontal", bg=t["BG"],
                               sashwidth=6, sashrelief="flat", handlesize=0)
        paned.pack(fill="both", expand=True)

        # Tablo kartı
        t_card = tk.Frame(paned, bg=t["PANEL"],
                          highlightthickness=1, highlightbackground=t["BORDER"])
        paned.add(t_card, stretch="always", minsize=400)

        cols = [c[0] for c in COLUMNS]
        self._tree = ttk.Treeview(t_card, columns=cols,
                                   show="headings", selectmode="browse")

        _cc = {"sicilNo","erisimNo","il","ilce","tarih","sayi","bitimTarihi","durum"}
        for key, lbl, w in COLUMNS:
            anchor = "center" if key in _cc else "w"
            self._tree.heading(key, text=lbl, anchor=anchor,
                               command=lambda k=key: self._sort_by(k))
            self._tree.column(key, width=w, minwidth=40, stretch=True, anchor=anchor)

        vsb = ttk.Scrollbar(t_card, orient="vertical",   command=self._tree.yview)
        hsb = ttk.Scrollbar(t_card, orient="horizontal", command=self._tree.xview)
        self._tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        vsb.pack(side="right",  fill="y")
        hsb.pack(side="bottom", fill="x")
        self._tree.pack(fill="both", expand=True)

        # Klavye navigasyonu
        self._tree.bind("<Return>",          self._on_double_click)
        self._tree.bind("<Double-1>",        self._on_double_click)
        self._tree.bind("<Button-3>",        self._row_right_click)
        self._tree.bind("<<TreeviewSelect>>",self._on_select)
        self._tree.bind("<Up>",              self._key_up)
        self._tree.bind("<Down>",            self._key_down)

        # Önizleme paneli
        prev_panel = tk.Frame(paned, bg=t["PANEL"],
                              highlightthickness=1, highlightbackground=t["BORDER"])
        paned.add(prev_panel, stretch="never", minsize=220, width=290)

        tk.Frame(prev_panel, bg=t["ACCENT"], height=3).pack(fill="x")
        ph = tk.Frame(prev_panel, bg=t["PANEL"])
        ph.pack(fill="x", padx=10, pady=(8,2))
        tk.Label(ph, text="Önizleme", font=("Segoe UI", 9, "bold"),
                 bg=t["PANEL"], fg=t["FG"]).pack(side="left")

        self._prev_fname = tk.Label(prev_panel, text="",
                                    font=("Segoe UI", 7), fg=t["MUTED"],
                                    bg=t["PANEL"], wraplength=250, justify="left")
        self._prev_fname.pack(fill="x", padx=10)

        self._prev_canvas = tk.Canvas(prev_panel, bg=t["CANVAS"],
                                       highlightthickness=0, cursor="hand2")
        self._prev_canvas.pack(fill="both", expand=True, padx=8, pady=(4,2))
        self._prev_canvas.bind("<Configure>", lambda e: self._redraw_preview())
        self._prev_canvas.bind("<Button-1>",  lambda e: self._open_preview_fullscreen())

        self._prev_placeholder = tk.Label(self._prev_canvas,
                                           text="Satıra tıklayın\nPDF önizlenir",
                                           font=("Segoe UI", 9),
                                           fg=t["MUTED"], bg=t["CANVAS"],
                                           justify="center")
        self._prev_placeholder.place(relx=0.5, rely=0.5, anchor="center")

        tk.Label(prev_panel, text="🔍 Tıklayarak büyüt",
                 font=("Segoe UI", 7), fg=t["MUTED"],
                 bg=t["PANEL"], cursor="hand2").pack(pady=(0,6))

        # ── Durum çubuğu ──────────────────────────────────────────────────────
        self._status_bar = tk.Frame(self, bg=t["SB_BG"], height=26)
        self._status_bar.pack(fill="x", side="bottom")
        self._status_bar.pack_propagate(False)

        self._status = tk.StringVar(
            value="Ctrl+N: PDF yükle  │  Ctrl+F: ara  │  Ctrl+Z: geri al  │  Ctrl+I: istatistik  │  Ctrl+K: takvim  │  Ctrl+W: widget  │  F5: uyarılar  │  Ctrl+D: tema")
        self._status_lbl = tk.Label(self._status_bar, textvariable=self._status,
                                     font=("Segoe UI", 8), fg=t["SB_FG"],
                                     bg=t["SB_BG"], anchor="w")
        self._status_lbl.pack(fill="both", padx=12)

        # Sürükle-bırak
        try:
            self._upload_zone = self._tree  # DnD hedefi olarak treeview
        except Exception:
            pass

    # ── Drag & Drop ───────────────────────────────────────────────────────────

    def _setup_dnd(self):
        if not _HAS_DND:
            return
        try:
            self._tree.drop_target_register(DND_FILES)
            self._tree.dnd_bind("<<Drop>>", self._on_drop)
        except Exception:
            pass

    def _on_drop(self, event):
        import re as _re
        for p in _re.findall(r'\{[^}]+\}|[^\s]+', event.data):
            p = p.strip("{}")
            if p.lower().endswith(".pdf") and os.path.isfile(p):
                self._start_file(p)

    # ── Klavye navigasyonu ────────────────────────────────────────────────────

    def _key_up(self, event):
        sel = self._tree.selection()
        if not sel:
            children = self._tree.get_children()
            if children:
                self._tree.selection_set(children[-1])
                self._tree.see(children[-1])
            return "break"
        prev = self._tree.prev(sel[0])
        if prev:
            self._tree.selection_set(prev)
            self._tree.see(prev)
        return "break"

    def _key_down(self, event):
        sel = self._tree.selection()
        if not sel:
            children = self._tree.get_children()
            if children:
                self._tree.selection_set(children[0])
                self._tree.see(children[0])
            return "break"
        nxt = self._tree.next(sel[0])
        if nxt:
            self._tree.selection_set(nxt)
            self._tree.see(nxt)
        return "break"

    # ── Masaüstü Widget ───────────────────────────────────────────────────────

    def _toggle_widget(self):
        if self._widget_win is None or not self._widget_win.winfo_exists():
            self._widget_win = DesktopWidget(
                self,
                get_rows_fn=lambda: self.rows,
                dark=self._dark_mode,
                on_show_main=lambda: (self.deiconify(), self.lift(), self.focus_force())
            )
        else:
            if self._widget_win.winfo_viewable():
                self._widget_win.withdraw()
            else:
                self._widget_win.deiconify()

    # ── Geri Al (Undo) ────────────────────────────────────────────────────────

    def _push_undo(self, op: str, data):
        self._undo_stack.append((op, data))

    def _undo(self):
        if not self._undo_stack:
            self._status.set("Geri alınacak işlem yok.")
            return
        op, data = self._undo_stack.pop()
        if op == "add":
            # Eklemeyi geri al → son eklenen satırı sil
            fname = data.get("dosyaAdi","")
            iid = next((i for i in self._tree.get_children()
                        if self._tree.set(i,"dosyaAdi")==fname), None)
            if iid:
                self._tree.delete(iid)
            with self._lock:
                self.rows = [r for r in self.rows if r.get("dosyaAdi")!=fname]
        elif op == "delete":
            # Silmeyi geri al → kaydı geri ekle
            idx, row = data
            with self._lock:
                self.rows.insert(idx, row)
            vals = [row.get(c[0],"") for c in COLUMNS]
            self._tree.insert("","end", values=vals,
                              tags=("odd" if len(self._tree.get_children())%2 else "even",))
        elif op == "edit":
            # Düzenlemeyi geri al → eski veriyi geri yükle
            fname, old_data = data
            row_idx = next((i for i,r in enumerate(self.rows)
                            if r.get("dosyaAdi")==fname), None)
            if row_idx is not None:
                self.rows[row_idx] = old_data
                iid = next((i for i in self._tree.get_children()
                            if self._tree.set(i,"dosyaAdi")==fname), None)
                if iid:
                    vals = [old_data.get(c[0],"") for c in COLUMNS]
                    self._tree.item(iid, values=vals)

        self._restripe()
        self._update_summary()
        self._save_data()
        self._status.set(f"✓ Geri alındı: {op}")

    # ── Veri Kalıcılığı ───────────────────────────────────────────────────────

    def _save_data(self):
        try:
            with open(data_path(),"w",encoding="utf-8") as f:
                json.dump(self.rows, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _load_saved_data(self):
        path = data_path()
        if not os.path.exists(path):
            return
        try:
            with open(path,"r",encoding="utf-8") as f:
                saved = json.load(f)
            if not isinstance(saved, list):
                return
            for data in saved:
                self.rows.append(data)
                idx = len(self._tree.get_children())
                vals = [data.get(c[0],"") for c in COLUMNS]
                iid = self._tree.insert("","end",values=vals,tags=("even",))
                self._tree.item(iid, tags=(self._row_display_tag(iid,idx),))
            self._update_summary()
        except Exception:
            pass

    # ── Özet güncelleme ───────────────────────────────────────────────────────

    def _update_summary(self):
        total = len(self.rows)
        red   = sum(1 for r in self.rows if (d:=_days_until(r.get("bitimTarihi",""))) is not None and d<=7)
        yel   = sum(1 for r in self.rows if (d:=_days_until(r.get("bitimTarihi",""))) is not None and 8<=d<=15)
        parts = [f"{total} kayıt"]
        if red: parts.append(f"🔴 {red} kritik")
        if yel: parts.append(f"🟡 {yel} yaklaşıyor")
        self._summary_lbl.config(text="  │  ".join(parts))
        if self._widget_win and self._widget_win.winfo_exists():
            self._widget_win.refresh()

    # ── Uyarı popup ───────────────────────────────────────────────────────────

    def _check_warnings(self):
        red_l, yel_l = [], []
        for row in self.rows:
            days = _days_until(row.get("bitimTarihi",""))
            if days is None:
                continue
            rs  = row.get("ruhsatSahibi","") or row.get("dosyaAdi","")
            bit = row.get("bitimTarihi","")
            if days <= 0:
                red_l.append(f"  • {rs} — süresi DOLDU ({bit})")
            elif days <= 7:
                red_l.append(f"  • {rs} — {days} gün kaldı ({bit})")
            elif days <= 15:
                yel_l.append(f"  • {rs} — {days} gün kaldı ({bit})")
        if not red_l and not yel_l:
            return
        lines = []
        if red_l:
            lines.append("🔴  KRİTİK (7 gün ve altı):")
            lines.extend(red_l)
        if yel_l:
            if lines: lines.append("")
            lines.append("🟡  YAKINLAŞIYOR (8-15 gün):")
            lines.extend(yel_l)
        messagebox.showwarning("Bitim Tarihi Uyarısı", "\n".join(lines))

    # ── Arama / Filtre ────────────────────────────────────────────────────────

    def _apply_filter(self):
        query = self._filter_text.get().strip().lower()
        self._tree.delete(*self._tree.get_children())
        for i, data in enumerate(self.rows):
            if query and not any(query in str(v).lower() for v in data.values()):
                continue
            tag = "odd" if len(self._tree.get_children())%2 else "even"
            vals = [data.get(c[0],"") for c in COLUMNS]
            self._tree.insert("","end",values=vals,tags=(tag,))

    def _filter_by_date(self, date_str: str):
        self._filter_text.set(date_str)
        self.focus_force()
        self.lift()

    # ── Dosya seçimi ──────────────────────────────────────────────────────────

    def _select_files(self):
        paths = filedialog.askopenfilenames(
            title="PDF Dosyalarını Seç",
            filetypes=[("PDF","*.pdf"),("Tüm dosyalar","*.*")],
        )
        for p in paths:
            self._start_file(p)

    def _start_file(self, path: str):
        fname = os.path.basename(path)
        if any(r.get("dosyaAdi","") == fname for r in self.rows):
            if not messagebox.askyesno("Tekrar Yükleme",
                f"'{fname}' zaten tabloda var.\nYine de eklemek istiyor musunuz?"):
                return
        dlg = DateDialog(self, fname)
        self.wait_window(dlg)
        if not dlg.result:
            return
        bitim = dlg.result
        idx = self._q_list.size()
        self._q_list.insert(tk.END, f"⏳  {fname}")
        self._q_list.itemconfig(idx, fg=LIGHT["ORANGE"])
        threading.Thread(target=self._worker,
                         args=(path,fname,bitim,idx), daemon=True).start()

    # ── İşçi ─────────────────────────────────────────────────────────────────

    def _worker(self, path, fname, bitim, q_idx):
        try:
            self.after(0, lambda: self._status.set(f"Okunuyor: {fname} …"))
            full_text, table_map = extract_texts(path)
            data = parse_fields(full_text, table_map)
            data["bitimTarihi"] = bitim
            data["dosyaAdi"]    = fname
            with self._lock:
                self.rows.append(data)
            self._push_undo("add", data)
            self.after(0, lambda d=data, qi=q_idx, fn=fname: self._on_ok(d,qi,fn))
        except Exception as exc:
            msg = str(exc)
            self.after(0, lambda qi=q_idx, fn=fname, m=msg: self._on_err(qi,fn,m))

    def _on_ok(self, data, q_idx, fname):
        self._q_list.delete(q_idx)
        self._q_list.insert(q_idx, f"✓  {fname}")
        self._q_list.itemconfig(q_idx, fg=LIGHT["GREEN"])
        query = self._filter_text.get().strip().lower()
        if not query or any(query in str(v).lower() for v in data.values()):
            vals = [data.get(c[0],"") for c in COLUMNS]
            iid  = self._tree.insert("","end",values=vals,tags=("even",))
            idx2 = len(self._tree.get_children())-1
            self._tree.item(iid, tags=(self._row_display_tag(iid,idx2),))
        self._update_summary()
        self._save_data()

    def _on_err(self, q_idx, fname, msg):
        self._q_list.delete(q_idx)
        self._q_list.insert(q_idx, f"✗  {fname}")
        self._q_list.itemconfig(q_idx, fg=LIGHT["RED"])
        self._status.set(f"✗ Hata ({fname}): {msg[:100]}")
        messagebox.showerror("İşlem Hatası", f"{fname} işlenirken hata:\n\n{msg}")

    # ── Satır etiket / renk ───────────────────────────────────────────────────

    def _row_display_tag(self, iid, idx):
        durum = self._tree.set(iid,"durum")
        if durum in DURUM_COLORS:
            return f"durum_{durum}"
        return "odd" if idx%2 else "even"

    def _restripe(self):
        for i, iid in enumerate(self._tree.get_children()):
            self._tree.item(iid, tags=(self._row_display_tag(iid,i),))

    # ── Önizleme ──────────────────────────────────────────────────────────────

    def _on_select(self, event=None):
        sel = self._tree.selection()
        if not sel:
            return
        fname = self._tree.set(sel[0],"dosyaAdi")
        search_dirs = [
            os.path.dirname(data_path()),
            os.path.expanduser("~/Desktop"),
            os.path.expanduser("~/Downloads"),
        ]
        found = None
        for d in search_dirs:
            c = os.path.join(d, fname)
            if os.path.isfile(c):
                found = c
                break
        if found != self._preview_pdf_path:
            self._preview_pdf_path = found
            self._preview_page_data = None
        self._prev_fname.config(text=fname)
        if found:
            self._render_preview(found)
        else:
            self._show_preview_message(f"Dosya bulunamadı:\n{fname}")

    def _render_preview(self, pdf_path):
        if not HAS_FITZ:
            self._show_preview_message("pip install pymupdf")
            return
        try:
            if self._preview_page_data is None:
                doc = fitz.open(pdf_path)
                page = doc[0]
                pix  = page.get_pixmap(matrix=fitz.Matrix(1.5,1.5), alpha=False)
                self._preview_page_data = (pix.tobytes("ppm"), pix.width, pix.height)
                doc.close()
            self._redraw_preview()
        except Exception as e:
            self._show_preview_message("Render hatası:\n"+str(e)[:60])

    def _redraw_preview(self):
        if self._preview_page_data is None:
            return
        if not HAS_PIL:
            self._show_preview_message("pip install Pillow")
            return
        try:
            import io
            raw, pw, ph = self._preview_page_data
            img = Image.open(io.BytesIO(raw))
            cw  = self._prev_canvas.winfo_width()
            ch  = self._prev_canvas.winfo_height()
            if cw < 10 or ch < 10:
                return
            scale = min(cw/pw, ch/ph)
            img   = img.resize((int(pw*scale), int(ph*scale)), Image.LANCZOS)
            self._preview_img = ImageTk.PhotoImage(img)
            self._prev_canvas.delete("all")
            self._prev_canvas.create_image(cw//2, ch//2, anchor="center",
                                            image=self._preview_img)
            self._prev_placeholder.place_forget()
        except Exception:
            pass

    def _show_preview_message(self, msg):
        self._prev_canvas.delete("all")
        self._preview_img = self._preview_page_data = None
        self._prev_placeholder.config(text=msg)
        self._prev_placeholder.place(relx=0.5, rely=0.5, anchor="center")

    def _open_preview_fullscreen(self):
        if self._preview_page_data is None or not HAS_FITZ or not HAS_PIL:
            return
        win = tk.Toplevel(self)
        win.title(f"PDF — {self._prev_fname.cget('text')}")
        win.geometry("900x1100")
        win.configure(bg="#1a1a2e")

        tb = tk.Frame(win, bg="#0f0f1a", height=44)
        tb.pack(fill="x"); tb.pack_propagate(False)
        tk.Label(tb, text=self._prev_fname.cget("text"),
                 font=("Segoe UI",9), bg="#0f0f1a", fg="#ccc").pack(side="left",padx=14,pady=10)
        tk.Button(tb, text="✕ Kapat", command=win.destroy,
                  bg="#0f0f1a", fg="#ccc", relief="flat", bd=0,
                  font=("Segoe UI",9), cursor="hand2",
                  activebackground="#333", padx=12).pack(side="right",pady=8)

        zoom_var = tk.DoubleVar(value=1.0)
        zoom_lbl = tk.Label(tb, text="100%", font=("Segoe UI",9),
                             bg="#0f0f1a", fg="#aaa")
        zoom_lbl.pack(side="right", padx=8)

        def _zoom(f):
            zoom_var.set(round(min(4.0, max(0.3, zoom_var.get()*f)),2))
            _redraw()

        for txt, f in [("＋",1.25),("－",0.8)]:
            tk.Button(tb, text=txt, command=lambda x=f: _zoom(x),
                      bg="#0f0f1a", fg="white", relief="flat", bd=0,
                      font=("Segoe UI",13), cursor="hand2",
                      activebackground="#333", padx=10).pack(side="right")

        page_var = tk.IntVar(value=0)
        all_pages= {}
        num_pages= 1
        try:
            doc = fitz.open(self._preview_pdf_path)
            num_pages = len(doc); doc.close()
        except Exception:
            pass

        def _load_page(idx):
            if idx in all_pages: return all_pages[idx]
            try:
                doc2 = fitz.open(self._preview_pdf_path)
                pix  = doc2[idx].get_pixmap(matrix=fitz.Matrix(2,2), alpha=False)
                data = (pix.tobytes("ppm"), pix.width, pix.height)
                doc2.close(); all_pages[idx] = data; return data
            except Exception: return None

        outer = tk.Frame(win, bg="#1a1a2e")
        outer.pack(fill="both", expand=True)
        canvas = tk.Canvas(outer, bg="#1a1a2e", highlightthickness=0)
        vs = tk.Scrollbar(outer, orient="vertical",   command=canvas.yview)
        hs = tk.Scrollbar(outer, orient="horizontal", command=canvas.xview)
        canvas.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        vs.pack(side="right", fill="y")
        hs.pack(side="bottom", fill="x")
        canvas.pack(fill="both", expand=True)
        refs = []

        page_lbl = tk.Label(tb, text=f"1/{num_pages}",
                             font=("Segoe UI",9), bg="#0f0f1a", fg="#aaa")
        page_lbl.pack(side="right", padx=12)

        def _redraw():
            import io; canvas.delete("all"); refs.clear()
            z = zoom_var.get()
            zoom_lbl.config(text=f"{int(z*100)}%")
            pidx = page_var.get()
            page_lbl.config(text=f"{pidx+1}/{num_pages}")
            d = _load_page(pidx)
            if not d: return
            raw,pw,ph = d
            img = Image.open(io.BytesIO(raw)).resize((int(pw*z),int(ph*z)), Image.LANCZOS)
            photo = ImageTk.PhotoImage(img); refs.append(photo)
            canvas.config(scrollregion=(0,0,int(pw*z)+40,int(ph*z)+40))
            canvas.create_image(20,20, anchor="nw", image=photo)

        def _pg(delta):
            nv = page_var.get()+delta
            if 0 <= nv < num_pages:
                page_var.set(nv); _redraw()

        if num_pages > 1:
            nav = tk.Frame(win, bg="#0f0f1a", height=36)
            nav.pack(fill="x"); nav.pack_propagate(False)
            for txt, d in [("◀ Önceki",-1),("Sonraki ▶",1)]:
                s = "left" if d<0 else "right"
                tk.Button(nav, text=txt, command=lambda x=d: _pg(x),
                          bg="#0f0f1a", fg="#ccc", relief="flat", bd=0,
                          font=("Segoe UI",9), cursor="hand2",
                          activebackground="#333", padx=12).pack(side=s,pady=6)

        win.bind("<plus>",       lambda e: _zoom(1.25))
        win.bind("<minus>",      lambda e: _zoom(0.8))
        win.bind("<Left>",       lambda e: _pg(-1))
        win.bind("<Right>",      lambda e: _pg(1))
        win.bind("<Escape>",     lambda e: win.destroy())
        canvas.bind("<MouseWheel>", lambda e: canvas.yview_scroll(-1*(e.delta//120),"units"))
        _redraw(); win.focus_set()

    # ── Çift tıklama / düzenleme ──────────────────────────────────────────────

    def _on_double_click(self, event):
        sel = self._tree.selection()
        if not sel: return
        iid   = sel[0]
        fname = self._tree.set(iid,"dosyaAdi")
        row_idx = next((i for i,r in enumerate(self.rows)
                        if r.get("dosyaAdi")==fname), None)
        if row_idx is None: return
        data = dict(self.rows[row_idx])
        dlg  = EditDialog(self, data)
        self.wait_window(dlg)
        if dlg.result:
            dlg.result["dosyaAdi"] = data.get("dosyaAdi","")
            self._push_undo("edit", (fname, dict(self.rows[row_idx])))
            self.rows[row_idx] = dlg.result
            vals = [dlg.result.get(c[0],"") for c in COLUMNS]
            self._tree.item(iid, values=vals)
            cur_idx = self._tree.index(iid)
            self._tree.item(iid, tags=(self._row_display_tag(iid,cur_idx),))
            self._update_summary()
            self._save_data()
            self._status.set("✓ Kayıt güncellendi.")

    # ── Sağ tık ───────────────────────────────────────────────────────────────

    def _row_right_click(self, event):
        iid = self._tree.identify_row(event.y)
        if not iid: return
        self._tree.selection_set(iid)
        menu = tk.Menu(self, tearoff=0)
        menu.add_command(label="✏  Düzenle",
                         command=lambda: self._on_double_click(None))
        menu.add_separator()
        menu.add_command(label="📋  Bilgileri Kopyala",
                         command=lambda: self._copy_row(iid))
        menu.add_separator()
        menu.add_command(label="🗑  Sil",
                         command=lambda: self._delete_row(iid))
        menu.tk_popup(event.x_root, event.y_root)

    def _copy_row(self, iid):
        parts = []
        for key, lbl, _ in COLUMNS:
            v = self._tree.set(iid, key)
            if v:
                parts.append(f"{lbl}: {v}")
        self.clipboard_clear()
        self.clipboard_append("  |  ".join(parts))
        self._status.set("✓ Satır bilgileri panoya kopyalandı.")

    def _delete_row(self, iid):
        idx   = self._tree.index(iid)
        fname = self._tree.set(iid,"dosyaAdi")
        self._tree.delete(iid)
        with self._lock:
            removed = next((r for r in self.rows if r.get("dosyaAdi")==fname), None)
            self.rows = [r for r in self.rows if r.get("dosyaAdi")!=fname]
        if removed:
            self._push_undo("delete", (idx, removed))
        self._restripe()
        self._update_summary()
        self._save_data()

    # ── Sıralama ──────────────────────────────────────────────────────────────

    def _sort_by(self, col_key):
        asc = self._sort_states.get(col_key, True)
        self._sort_states[col_key] = not asc
        items = [(self._tree.set(iid, col_key), iid)
                 for iid in self._tree.get_children()]
        if col_key == "bitimTarihi":
            items.sort(key=lambda x: (_days_until(x[0]) or 99999), reverse=not asc)
        else:
            items.sort(key=lambda x: x[0].lower(), reverse=not asc)
        for i, (_, iid) in enumerate(items):
            self._tree.move(iid,"",i)
        _cc = {"sicilNo","erisimNo","il","ilce","tarih","sayi","bitimTarihi","durum"}
        for key, lbl, _ in COLUMNS:
            arrow  = (" ▲" if asc else " ▼") if key==col_key else ""
            anchor = "center" if key in _cc else "w"
            self._tree.heading(key, text=lbl+arrow, anchor=anchor,
                               command=lambda k=key: self._sort_by(k))
        self._restripe()

    # ── Temizle ───────────────────────────────────────────────────────────────

    def _clear(self):
        if not self.rows: return
        if messagebox.askyesno("Onayla","Tüm kayıtlar silinsin mi?"):
            self._tree.delete(*self._tree.get_children())
            self._q_list.delete(0, tk.END)
            with self._lock:
                self.rows.clear()
            self._undo_stack.clear()
            self._update_summary()
            self._save_data()

    # ── İstatistik ────────────────────────────────────────────────────────────

    def _open_stats(self):
        if not self.rows:
            messagebox.showinfo("Bilgi","Tabloda veri yok.")
            return
        StatsWindow(self, self.rows, self._dark_mode)

    # ── Takvim ────────────────────────────────────────────────────────────────

    def _open_calendar(self):
        if not self.rows:
            messagebox.showinfo("Bilgi","Tabloda veri yok.")
            return
        CalendarWindow(self, self.rows, self._dark_mode,
                       on_date_click=self._filter_by_date)

    # ── Yedek ─────────────────────────────────────────────────────────────────

    def _backup(self):
        if not self.rows:
            messagebox.showinfo("Bilgi","Tabloda veri yok.")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".json",
            filetypes=[("JSON yedek","*.json")],
            initialfile=f"kayitlar_yedek_{date.today().strftime('%d%m%Y')}.json",
        )
        if not path: return
        try:
            with open(path,"w",encoding="utf-8") as f:
                json.dump(self.rows, f, ensure_ascii=False, indent=2)
            messagebox.showinfo("Başarılı",f"Yedek kaydedildi:\n{path}")
        except Exception as e:
            messagebox.showerror("Hata",f"Yedek alınamadı:\n{e}")

    # ── CSV ───────────────────────────────────────────────────────────────────

    def _export_csv(self):
        if not self.rows:
            messagebox.showinfo("Bilgi","Tabloda veri yok."); return
        path = filedialog.asksaveasfilename(
            defaultextension=".csv", filetypes=[("CSV","*.csv")],
            initialfile="ruhsat_tablosu.csv")
        if not path: return
        with open(path,"w",newline="",encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow([c[1] for c in COLUMNS])
            for row in self.rows:
                w.writerow([row.get(c[0],"") for c in COLUMNS])
        messagebox.showinfo("Başarılı",f"CSV kaydedildi:\n{path}")

    # ── Excel ─────────────────────────────────────────────────────────────────

    def _export_xlsx(self):
        if not self.rows:
            messagebox.showinfo("Bilgi","Tabloda veri yok."); return
        try:
            import openpyxl
            from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        except ImportError:
            messagebox.showerror("Hata","pip install openpyxl"); return
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx", filetypes=[("Excel","*.xlsx")],
            initialfile="ruhsat_tablosu.xlsx")
        if not path: return
        wb = openpyxl.Workbook()
        ws = wb.active; ws.title = "Ruhsat Tablosu"
        ws.append([c[1] for c in COLUMNS])
        for cell in ws[1]:
            cell.font      = Font(bold=True, color="FFFFFF")
            cell.fill      = PatternFill("solid", fgColor="1A1A2E")
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for row in self.rows:
            ws.append([row.get(c[0],"") for c in COLUMNS])
        thin = Side(style="thin", color="CCCCCC")
        brd  = Border(left=thin,right=thin,top=thin,bottom=thin)
        for row in ws.iter_rows():
            for cell in row:
                cell.border = brd
        for col in ws.columns:
            w = max((len(str(c.value or "")) for c in col), default=10)
            ws.column_dimensions[col[0].column_letter].width = min(w+4, 45)
        wb.save(path)
        messagebox.showinfo("Başarılı",f"Excel kaydedildi:\n{path}")


if __name__ == "__main__":
    app = App()
    app.mainloop()

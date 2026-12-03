#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""MIRNEX - Windows mühəndislik və material analizi proqramı."""
import multiprocessing

if __name__ == "__main__":
    multiprocessing.freeze_support()

import csv
import json
import os
import queue
import subprocess
import sys
import threading
import time
import traceback
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

try:
    import customtkinter as ctk
except ImportError:
    _r = tk.Tk(); _r.withdraw()
    messagebox.showerror("Kitabxana yoxdur", "Işlədin:  pip install customtkinter")
    raise SystemExit(1)

try:
    import spool_bom as core
except SystemExit as e:
    _r = tk.Tk(); _r.withdraw()
    messagebox.showerror("Kitabxana yoxdur", str(e))
    raise

from safe_io import default_bom_path
import spool_register as reg

APP_NAME = "MIRNEX"
VERSION = "2.5-beta"
APP_AUTHOR = "Mirzəliyev Mirzəli"
SPECIAL_THANKS = "Elşad Əsədov"

# ---------------------------------------------------------------- reng paleti
BG = ("#EEF2F7", "#0A1424")
SIDE = ("#E1E8F1", "#070F1C")
CARD = ("#FFFFFF", "#101E33")
CARD2 = ("#F3F6FA", "#16294A")
TEXT = ("#0F1B2D", "#E8EEF7")
DIM = ("#5B6B80", "#8FA3BD")
GOLD = "#D9AD4D"
GOLD_H = "#C29A3E"
GREEN = "#2EAA6B"
RED = "#E0564A"
AMBER = "#E8A33D"

# ------------------------------------------------------------------ ayarlar
def settings_path():
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    d = os.path.join(base, "SpoolBOM")
    os.makedirs(d, exist_ok=True)
    return os.path.join(d, "settings.json")


def load_settings():
    try:
        with open(settings_path(), encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def save_settings(d):
    try:
        with open(settings_path(), "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def open_path(p):
    try:
        if hasattr(os, "startfile"):
            os.startfile(p)
        else:
            subprocess.Popen(["xdg-open", p])
    except Exception:
        pass


def fmt(n):
    return f"{n:,}" if isinstance(n, int) else str(n)


# ------------------------------------------------------------------- cedvel
class Table(ctk.CTkFrame):
    """Siralana bilen, reng-lenmis cedvel (ttk.Treeview)."""

    def __init__(self, master, columns, height=14):
        super().__init__(master, fg_color="transparent")
        self.columns = columns
        self.tree = ttk.Treeview(self, columns=[c[0] for c in columns], show="headings",
                                 height=height, style="Spool.Treeview")
        for cid, title, width, anchor in columns:
            self.tree.heading(cid, text=title, command=lambda c=cid: self.sort_by(c))
            self.tree.column(cid, width=width, anchor=anchor, stretch=(cid in ("desc", "msg")))
        ys = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        xs = ttk.Scrollbar(self, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        xs.grid(row=1, column=0, sticky="ew")
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)
        self._desc = {}
        self.rows = []

    def set_rows(self, rows):
        """rows: [(values_tuple, tag), ...]"""
        self.rows = rows
        self.tree.delete(*self.tree.get_children())
        for i, (vals, tag) in enumerate(rows):
            tags = (tag,) if tag else (("odd",) if i % 2 else ())
            self.tree.insert("", "end", values=vals, tags=tags)

    def sort_by(self, col):
        idx = [c[0] for c in self.columns].index(col)
        rev = self._desc.get(col, False)

        def key(item):
            v = str(item[0][idx]).replace(",", "").replace(" ", "")
            try:
                return (0, float(v))
            except ValueError:
                return (1, str(item[0][idx]).lower())
        self.rows.sort(key=key, reverse=rev)
        self._desc[col] = not rev
        self.set_rows(self.rows)


def style_tables():
    dark = ctk.get_appearance_mode() == "Dark"
    bg = "#101E33" if dark else "#FFFFFF"
    fg = "#E8EEF7" if dark else "#0F1B2D"
    head = "#1B3358" if dark else "#DCE5F1"
    odd = "#13253F" if dark else "#F5F8FC"
    st = ttk.Style()
    st.theme_use("clam")
    st.configure("Spool.Treeview", background=bg, fieldbackground=bg, foreground=fg, rowheight=26,
                 borderwidth=0, font=("Segoe UI", 10))
    st.configure("Spool.Treeview.Heading", background=head, foreground=fg, relief="flat",
                 font=("Segoe UI", 10, "bold"))
    st.configure("Spool.Treeview", bordercolor=bg, lightcolor=bg, darkcolor=bg)
    st.layout("Spool.Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
    sbg = "#1B3358" if dark else "#C9D5E6"
    for orient in ("Vertical", "Horizontal"):
        st.configure(f"{orient}.TScrollbar", background=sbg, troughcolor=bg, bordercolor=bg,
                     arrowcolor=fg, lightcolor=sbg, darkcolor=sbg)
    st.map("Spool.Treeview", background=[("selected", GOLD)], foreground=[("selected", "#101010")])
    st.map("Spool.Treeview.Heading", background=[("active", head)])


def tag_tables(tables):
    dark = ctk.get_appearance_mode() == "Dark"
    for t in tables:
        t.tree.tag_configure("odd", background="#13253F" if dark else "#F5F8FC")
        t.tree.tag_configure("bad", background="#5A2A2A" if dark else "#FAD4CF")
        t.tree.tag_configure("hold", background="#4F4420" if dark else "#FFF2CC")
        t.tree.tag_configure("ok", foreground="#6FD39B" if dark else "#1B7F4B")


# ---------------------------------------------------------------- esas pencere
class App(ctk.CTk):
    def __init__(self):
        self.cfg = load_settings()
        ctk.set_appearance_mode(self.cfg.get("theme", "Dark"))
        ctk.set_default_color_theme("blue")
        super().__init__()
        self.title(APP_NAME)
        self.geometry("1180x760")
        self.minsize(1000, 640)
        self.configure(fg_color=BG)
        style_tables()

        self.q = queue.Queue()
        self.pdfs = []
        self.last_output = None
        self.cancel = threading.Event()
        self.t0 = None
        self.running = False
        self.bom, self.sl, self.warns = [], [], []

        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        self._build_sidebar()
        self.pages = {}
        for name, builder in (("analiz", self._page_analiz), ("netice", self._page_results),
                              ("spool", self._page_spools), ("reg", self._page_register), ("xeb", self._page_warnings),
                              ("about", self._page_about)):
            f = ctk.CTkFrame(self, fg_color="transparent")
            f.grid(row=0, column=1, sticky="nsew", padx=18, pady=16)
            f.grid_columnconfigure(0, weight=1)
            builder(f)
            self.pages[name] = f
        tag_tables([self.t_bom, self.t_spool, self.t_warn, self.t_reg])
        self.show("analiz")
        self.protocol("WM_DELETE_WINDOW", self._close)
        self.after(100, self._poll)

    # ---------------------------------------------------------------- yan panel
    def _build_sidebar(self):
        side = ctk.CTkFrame(self, width=210, corner_radius=0, fg_color=SIDE)
        side.grid(row=0, column=0, sticky="nsw")
        side.grid_propagate(False)
        ctk.CTkLabel(side, text=APP_NAME, font=ctk.CTkFont("Segoe UI", 24, "bold"),
                     text_color=GOLD).pack(anchor="w", padx=20, pady=(24, 0))
        ctk.CTkLabel(side, text="Engineering & Automation", font=ctk.CTkFont("Segoe UI", 12),
                     text_color=DIM).pack(anchor="w", padx=20, pady=(0, 22))
        self.nav = {}
        for key, text in (("analiz", "▶  Analiz"), ("netice", "▦  BOM nəticələri"),
                          ("spool", "☰  Spool-lar"), ("reg", "▤  Reyestr (Excel)"), ("xeb", "⚠  Xəbərdarlıqlar")):
            b = ctk.CTkButton(side, text=text, anchor="w", height=40, corner_radius=8,
                              fg_color="transparent", text_color=TEXT, hover_color=CARD2,
                              font=ctk.CTkFont("Segoe UI", 14), command=lambda k=key: self.show(k))
            b.pack(fill="x", padx=12, pady=2)
            self.nav[key] = b
        about = ctk.CTkButton(side, text="ⓘ  Proqram haqqında", anchor="w", height=40, corner_radius=8,
                              fg_color="transparent", text_color=TEXT, hover_color=CARD2,
                              font=ctk.CTkFont("Segoe UI", 14), command=lambda: self.show("about"))
        about.pack(fill="x", padx=12, pady=2)
        self.nav["about"] = about
        ctk.CTkLabel(side, text="Görünüş", text_color=DIM, font=ctk.CTkFont("Segoe UI", 11)
                     ).pack(side="bottom", anchor="w", padx=20, pady=(0, 4))
        self.theme_var = tk.StringVar(value="Tünd" if self.cfg.get("theme", "Dark") == "Dark" else "Açıq")
        ctk.CTkSegmentedButton(side, values=["Tünd", "Açıq"], variable=self.theme_var,
                               command=self._set_theme, selected_color=GOLD,
                               selected_hover_color=GOLD_H, unselected_color=CARD2,
                               text_color=("#0F1B2D", "#0F1B2D"), unselected_hover_color=("#D5DFEC", "#21406E")
                               ).pack(side="bottom", fill="x", padx=14, pady=(0, 6))
        self.theme_seg = None
        ctk.CTkLabel(side, text=f"v{VERSION}", text_color=DIM).pack(side="bottom", pady=(0, 16))

    def _page_about(self, p):
        """Application identity and credits; keep the main engineering modules separate."""
        ctk.CTkLabel(p, text="Proqram haqqında", font=ctk.CTkFont("Segoe UI", 20, "bold"),
                     text_color=TEXT).grid(row=0, column=0, sticky="w", pady=(0, 14))
        identity = self._card(p)
        identity.grid(row=1, column=0, sticky="ew")
        ctk.CTkLabel(identity, text=APP_NAME, font=ctk.CTkFont("Segoe UI", 38, "bold"),
                     text_color=GOLD).pack(anchor="w", padx=24, pady=(20, 0))
        ctk.CTkLabel(identity, text="ENGINEERING & AUTOMATION", font=ctk.CTkFont("Segoe UI", 13),
                     text_color=DIM).pack(anchor="w", padx=24, pady=(0, 8))
        ctk.CTkLabel(identity, text=f"Versiya: {VERSION}  •  Windows",
                     font=ctk.CTkFont("Segoe UI", 12), text_color=DIM
                     ).pack(anchor="w", padx=24)
        ctk.CTkLabel(identity, text="Boru sistemlərinin material analizi, BOM, spool reyestri və ilkin material hesablamaları.",
                     font=ctk.CTkFont("Segoe UI", 13), text_color=TEXT, wraplength=570,
                     justify="left").pack(anchor="w", padx=24, pady=(12, 20))
        for row, heading, person in (
            (2, "Proqramın yaradıcısı və müəllifi", APP_AUTHOR),
            (3, "Xüsusi təşəkkürlər", SPECIAL_THANKS),
        ):
            credit = self._card(p)
            credit.grid(row=row, column=0, sticky="ew", pady=(12, 0))
            ctk.CTkLabel(credit, text=heading, text_color=DIM,
                         font=ctk.CTkFont("Segoe UI", 13)).pack(anchor="w", padx=24, pady=(14, 2))
            ctk.CTkLabel(credit, text=person, text_color=TEXT,
                         font=ctk.CTkFont("Segoe UI", 22, "bold")).pack(anchor="w", padx=24, pady=(0, 16))

    def show(self, name):
        for k, f in self.pages.items():
            f.grid_remove() if k != name else f.grid()
        for k, b in self.nav.items():
            b.configure(fg_color=(CARD2 if k == name else "transparent"),
                        text_color=(GOLD if k == name else TEXT))

    def _set_theme(self, val):
        mode = "Dark" if val == "Tünd" else "Light"
        ctk.set_appearance_mode(mode)
        self.cfg["theme"] = mode
        style_tables()
        tag_tables([self.t_bom, self.t_spool, self.t_warn, self.t_reg])

    # ---------------------------------------------------------------- yardimcilar
    def _card(self, parent, title=None):
        c = ctk.CTkFrame(parent, fg_color=CARD, corner_radius=12)
        if title:
            ctk.CTkLabel(c, text=title, font=ctk.CTkFont("Segoe UI", 14, "bold"), text_color=TEXT
                         ).pack(anchor="w", padx=16, pady=(12, 4))
        return c

    def _btn(self, parent, text, cmd, gold=False, width=130, **kw):
        if gold:
            return ctk.CTkButton(parent, text=text, command=cmd, width=width, height=36,
                                 fg_color=GOLD, hover_color=GOLD_H, text_color="#101010",
                                 font=ctk.CTkFont("Segoe UI", 13, "bold"), **kw)
        return ctk.CTkButton(parent, text=text, command=cmd, width=width, height=34,
                             fg_color=CARD2, hover_color=("#D5DFEC", "#21406E"), text_color=TEXT,
                             font=ctk.CTkFont("Segoe UI", 12), **kw)

    # ---------------------------------------------------------------- Analiz sehifesi
    def _page_analiz(self, p):
        p.grid_rowconfigure(0, weight=1)
        # PDF kartı
        c1 = self._card(p, "1. PDF çertyojlar")
        c1.grid(row=0, column=0, sticky="nsew")
        bar = ctk.CTkFrame(c1, fg_color="transparent"); bar.pack(fill="x", padx=16)
        self._btn(bar, "＋ PDF əlavə et", self.add_pdfs, gold=True).pack(side="left")
        self._btn(bar, "📁 Qovluq əlavə et", self.add_folder, width=150).pack(side="left", padx=8)
        self._btn(bar, "Təmizlə", self.clear_pdfs, width=90).pack(side="left")
        self.count_lbl = ctk.CTkLabel(bar, text="", text_color=DIM)
        self.count_lbl.pack(side="right")
        self.listf = ctk.CTkScrollableFrame(c1, fg_color=CARD2, corner_radius=8)
        self.listf.pack(fill="both", expand=True, padx=16, pady=(10, 14))
        self._refresh_list()

        # Parametrler
        c2 = self._card(p, "2. Parametrlər")
        c2.grid(row=1, column=0, sticky="ew", pady=(12, 0))
        g = ctk.CTkFrame(c2, fg_color="transparent"); g.pack(fill="x", padx=16, pady=(0, 12))
        g.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(g, text="Gəmi nömrəsi", text_color=DIM).grid(row=0, column=0, sticky="w", pady=4)
        self.ship = tk.StringVar(value=self.cfg.get("ship", "SHIP"))
        ctk.CTkEntry(g, textvariable=self.ship, width=140).grid(row=0, column=1, sticky="w", padx=12)
        ctk.CTkLabel(g, text="Excel faylı", text_color=DIM).grid(row=1, column=0, sticky="w", pady=4)
        self.out = tk.StringVar()
        self.out_auto = True
        e = ctk.CTkEntry(g, textvariable=self.out)
        e.grid(row=1, column=1, sticky="ew", padx=12)
        e.bind("<Key>", lambda ev: setattr(self, "out_auto", False))
        self._btn(g, "Dəyiş...", self.pick_output, width=90).grid(row=1, column=2)
        opts = ctk.CTkFrame(g, fg_color="transparent"); opts.grid(row=2, column=0, columnspan=3, sticky="w", pady=(8, 0))
        self.par = tk.BooleanVar(value=self.cfg.get("parallel", True))
        ctk.CTkSwitch(opts, text="Sürətli (paralel) oxuma", variable=self.par,
                      progress_color=GOLD).pack(side="left")
        ctk.CTkLabel(opts, text="   Prosessor sayı:", text_color=DIM).pack(side="left")
        self.workers = tk.StringVar(value=self.cfg.get("workers", "Avto"))
        ctk.CTkOptionMenu(opts, values=["Avto", "2", "4", "6", "8"], variable=self.workers, width=80,
                          fg_color=CARD2, button_color=CARD2, text_color=TEXT).pack(side="left", padx=6)
        self.autoopen = tk.BooleanVar(value=self.cfg.get("autoopen", False))
        ctk.CTkSwitch(opts, text="   Bitəndə Excel-i aç", variable=self.autoopen,
                      progress_color=GOLD).pack(side="left", padx=(16, 0))

        # Isletme
        c3 = self._card(p)
        c3.grid(row=2, column=0, sticky="ew", pady=(12, 0))
        r = ctk.CTkFrame(c3, fg_color="transparent"); r.pack(fill="x", padx=16, pady=14)
        self.run_btn = self._btn(r, "ANALİZ ET", self.start, gold=True, width=170)
        self.run_btn.configure(height=42, font=ctk.CTkFont("Segoe UI", 15, "bold"))
        self.run_btn.pack(side="left")
        self.cancel_btn = self._btn(r, "Dayandır", self._cancel, width=100, state="disabled")
        self.cancel_btn.pack(side="left", padx=8)
        self.open_btn = self._btn(r, "Excel-i aç", self.open_excel, width=110, state="disabled")
        self.open_btn.pack(side="right")
        self.folder_btn = self._btn(r, "Qovluğu aç", self.open_folder, width=110, state="disabled")
        self.folder_btn.pack(side="right", padx=8)
        self.progress = ctk.CTkProgressBar(c3, progress_color=GOLD, height=10)
        self.progress.set(0)
        self.progress.pack(fill="x", padx=16)
        sr = ctk.CTkFrame(c3, fg_color="transparent"); sr.pack(fill="x", padx=16, pady=(6, 12))
        self.status = ctk.CTkLabel(sr, text="PDF seçilməyib", text_color=DIM, anchor="w")
        self.status.pack(side="left")
        self.elapsed = ctk.CTkLabel(sr, text="", text_color=DIM)
        self.elapsed.pack(side="right")

    # ---- PDF siyahisi
    def _refresh_list(self):
        for w in self.listf.winfo_children():
            w.destroy()
        if not self.pdfs:
            ctk.CTkLabel(self.listf, text="Hələ PDF yoxdur.\n“PDF əlavə et” düyməsini basın və ya qovluq seçin.",
                         text_color=DIM, justify="center").pack(pady=40)
        for p, pages in self.pdfs:
            row = ctk.CTkFrame(self.listf, fg_color=CARD, corner_radius=8)
            row.pack(fill="x", pady=3, padx=2)
            ctk.CTkLabel(row, text="📄", width=30).pack(side="left", padx=(8, 0))
            ctk.CTkLabel(row, text=os.path.basename(p), anchor="w", text_color=TEXT,
                         font=ctk.CTkFont("Segoe UI", 12, "bold")).pack(side="left", padx=6, pady=8)
            ctk.CTkLabel(row, text=os.path.dirname(p), anchor="w", text_color=DIM,
                         font=ctk.CTkFont("Segoe UI", 10)).pack(side="left", padx=6)
            ctk.CTkButton(row, text="✕", width=30, height=26, fg_color="transparent", text_color=DIM,
                          hover_color=RED, command=lambda x=p: self.remove_pdf(x)).pack(side="right", padx=6)
            ctk.CTkLabel(row, text=f"{pages} səh." if pages else "", text_color=GOLD).pack(side="right", padx=8)
        total = sum(pg or 0 for _, pg in self.pdfs)
        self.count_lbl.configure(text=f"{len(self.pdfs)} fayl • {total} səhifə" if self.pdfs else "")
        if hasattr(self, "status") and not self.running:
            self.status.configure(text=f"{len(self.pdfs)} PDF seçildi" if self.pdfs else "PDF seçilməyib")
        if self.pdfs and getattr(self, "out_auto", True) and hasattr(self, "out"):
            self.out.set(default_bom_path(self.pdfs[0][0]))

    def _add(self, files):
        known = {p for p, _ in self.pdfs}
        for f in files:
            f = os.path.normpath(f)
            if f in known or not f.lower().endswith(".pdf"):
                continue
            try:
                pages = core.count_pages(f)
            except Exception:
                pages = 0
            self.pdfs.append((f, pages))
            known.add(f)
        self._refresh_list()

    def add_pdfs(self):
        files = filedialog.askopenfilenames(title="Spool sketch PDF seç", filetypes=[("PDF", "*.pdf")],
                                            initialdir=self.cfg.get("last_dir") or None)
        if files:
            self.cfg["last_dir"] = os.path.dirname(files[0])
            self._add(files)

    def add_folder(self):
        d = filedialog.askdirectory(title="PDF qovluğu", initialdir=self.cfg.get("last_dir") or None)
        if d:
            self.cfg["last_dir"] = d
            self._add(sorted(os.path.join(d, f) for f in os.listdir(d)))

    def remove_pdf(self, path):
        self.pdfs = [x for x in self.pdfs if x[0] != path]
        self._refresh_list()

    def clear_pdfs(self):
        self.pdfs = []
        self._refresh_list()

    def pick_output(self):
        f = filedialog.asksaveasfilename(title="Excel faylını saxla", defaultextension=".xlsx",
                                         filetypes=[("Excel", "*.xlsx")],
                                         initialfile=os.path.basename(self.out.get()) or "BOM.xlsx")
        if f:
            self.out.set(os.path.normpath(f))
            self.out_auto = False

    # ---------------------------------------------------------------- Netice sehifesi
    def _page_results(self, p):
        p.grid_rowconfigure(2, weight=1)
        ctk.CTkLabel(p, text="BOM nəticələri", font=ctk.CTkFont("Segoe UI", 20, "bold"),
                     text_color=TEXT).grid(row=0, column=0, sticky="w")
        cards = ctk.CTkFrame(p, fg_color="transparent")
        cards.grid(row=1, column=0, sticky="ew", pady=10)
        self.stat = {}
        for i, (k, cap) in enumerate((("spool", "Spool"), ("rows", "Mövqe sətri"), ("pipe", "Boru cəmi (mm)"),
                                      ("types", "BOM mövqeyi"), ("hold", "ON HOLD spool"),
                                      ("chk", "Cut List uyğunsuz"), ("warn", "Xəbərdarlıq"))):
            cards.grid_columnconfigure(i, weight=1, uniform="s")
            c = ctk.CTkFrame(cards, fg_color=CARD, corner_radius=10)
            c.grid(row=0, column=i, sticky="ew", padx=4)
            v = ctk.CTkLabel(c, text="–", font=ctk.CTkFont("Segoe UI", 20, "bold"), text_color=GOLD)
            v.pack(pady=(10, 0))
            ctk.CTkLabel(c, text=cap, text_color=DIM, font=ctk.CTkFont("Segoe UI", 10)).pack(pady=(0, 10))
            self.stat[k] = v
        box = self._card(p)
        box.grid(row=2, column=0, sticky="nsew")
        box.grid_rowconfigure(1, weight=1)
        box.grid_columnconfigure(0, weight=1)
        tb = ctk.CTkFrame(box, fg_color="transparent")
        tb.grid(row=0, column=0, sticky="ew", padx=14, pady=12)
        self.q_entry = ctk.CTkEntry(tb, placeholder_text="🔍 Axtar (təsvir, area, class)...", width=300)
        self.q_entry.pack(side="left")
        self.q_entry.bind("<KeyRelease>", lambda e: self._filter_bom())
        self.type_var = tk.StringVar(value="Hamısı")
        ctk.CTkOptionMenu(tb, values=["Hamısı"] + core.TYPE_ORDER, variable=self.type_var, width=170,
                          fg_color=CARD2, button_color=CARD2, text_color=TEXT,
                          command=lambda v: self._filter_bom()).pack(side="left", padx=8)
        self.shown_lbl = ctk.CTkLabel(tb, text="", text_color=DIM)
        self.shown_lbl.pack(side="left", padx=8)
        self._btn(tb, "CSV saxla", self.export_csv, width=100).pack(side="right")
        self._btn(tb, "Excel-i aç", self.open_excel, width=100).pack(side="right", padx=8)
        self.t_bom = Table(box, [("no", "№", 38, "center"), ("type", "Tip", 115, "w"), ("desc", "Təsvir", 280, "w"),
                                 ("mm", "Uzunluq (mm)", 100, "e"), ("ea", "Say (ea)", 65, "e"),
                                 ("area", "Area", 55, "center"), ("cls", "Class", 70, "center"),
                                 ("hold", "ON HOLD", 70, "e"), ("tbc", "TBC", 50, "e"), ("pcs", "Kəsik", 55, "e")])
        self.t_bom.grid(row=1, column=0, sticky="nsew", padx=14, pady=(0, 14))

    def _filter_bom(self):
        q = self.q_entry.get().strip().lower()
        t = self.type_var.get()
        rows = []
        for b in self.bom:
            if t != "Hamısı" and b["type"] != t:
                continue
            if q and q not in (b["desc"] + " " + b["area"] + " " + b["cls"] + " " + b["type"]).lower():
                continue
            vals = (b["no"], b["type"], b["desc"], fmt(b["mm"]) if b["type"] == "PIPE" else "",
                    fmt(b["ea"]) if b["type"] != "PIPE" else "", b["area"], b["cls"],
                    fmt(b["hold"]) if b["hold"] else "", fmt(b["tbc"]) if b["tbc"] else "",
                    b["pcs"] if b["type"] == "PIPE" else "")
            rows.append((vals, "bad" if b["type"] == "OTHER" else None))
        self.t_bom.set_rows(rows)
        self.shown_lbl.configure(text=f"{len(rows)} / {len(self.bom)} sətir")

    def export_csv(self):
        if not self.bom:
            messagebox.showinfo(APP_NAME, "Əvvəl analiz edin.")
            return
        f = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV", "*.csv")],
                                         initialfile="BOM.csv")
        if not f:
            return
        with open(f, "w", newline="", encoding="utf-8-sig") as fh:
            w = csv.writer(fh, delimiter=";")
            w.writerow(["No", "Type", "Description", "Length_mm", "Qty_ea", "Area", "Class", "ON_HOLD", "TBC", "Cut_pcs"])
            for b in self.bom:
                w.writerow([b["no"], b["type"], b["desc"], b["mm"] if b["type"] == "PIPE" else "",
                            b["ea"] if b["type"] != "PIPE" else "", b["area"], b["cls"], b["hold"], b["tbc"],
                            b["pcs"] if b["type"] == "PIPE" else ""])
        self.status.configure(text="CSV saxlandı: " + os.path.basename(f))

    # ---------------------------------------------------------------- Spool sehifesi
    def _page_spools(self, p):
        p.grid_rowconfigure(1, weight=1)
        ctk.CTkLabel(p, text="Spool-lar və Cut List yoxlaması", font=ctk.CTkFont("Segoe UI", 20, "bold"),
                     text_color=TEXT).grid(row=0, column=0, sticky="w", pady=(0, 10))
        box = self._card(p)
        box.grid(row=1, column=0, sticky="nsew")
        box.grid_rowconfigure(0, weight=1); box.grid_columnconfigure(0, weight=1)
        self.t_spool = Table(box, [("sp", "Spool", 150, "w"), ("pg", "Səh.", 50, "center"),
                                   ("sys", "System", 120, "w"), ("area", "Area", 70, "center"),
                                   ("cls", "Class", 80, "center"), ("w", "Çəki (kg)", 80, "e"),
                                   ("mm", "Part List (mm)", 105, "e"), ("cut", "Cut List (mm)", 105, "e"),
                                   ("pcs", "Boru/Kəsik", 85, "center"), ("st", "Status", 70, "center"),
                                   ("hold", "ON HOLD", 75, "center"), ("tbc", "TBC", 60, "center")])
        self.t_spool.grid(row=0, column=0, sticky="nsew", padx=14, pady=14)

    # ---------------------------------------------------------------- Xeberdarliq
    def _page_warnings(self, p):
        p.grid_rowconfigure(1, weight=1)
        ctk.CTkLabel(p, text="Xəbərdarlıqlar (REVIEW)", font=ctk.CTkFont("Segoe UI", 20, "bold"),
                     text_color=TEXT).grid(row=0, column=0, sticky="w", pady=(0, 10))
        box = self._card(p)
        box.grid(row=1, column=0, sticky="nsew")
        box.grid_rowconfigure(0, weight=1); box.grid_columnconfigure(0, weight=1)
        self.t_warn = Table(box, [("src", "Fayl", 200, "w"), ("pg", "Səh.", 55, "center"),
                                  ("msg", "Mesaj", 800, "w")])
        self.t_warn.grid(row=0, column=0, sticky="nsew", padx=14, pady=14)

    # ---------------------------------------------------------------- Isletme
    def start(self):
        if self.running:
            return
        if not self.pdfs:
            messagebox.showwarning(APP_NAME, "Əvvəl PDF seçin.")
            return
        paths = [p for p, _ in self.pdfs]
        missing = [p for p in paths if not os.path.isfile(p)]
        if missing:
            messagebox.showerror(APP_NAME, "Fayl tapılmadı:\n" + "\n".join(missing))
            return
        out = self.out.get().strip()
        if not out:
            messagebox.showwarning(APP_NAME, "Excel faylının yolunu göstərin.")
            return
        if not out.lower().endswith(".xlsx"):
            messagebox.showwarning(APP_NAME, "Çıxış faylı .xlsx olmalıdır.")
            return
        if self.out_auto and os.path.normcase(os.path.abspath(out)) == os.path.normcase(default_bom_path(paths[0])):
            try:
                os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
            except OSError as exc:
                messagebox.showerror(APP_NAME, f"Excel qovluğu açıla bilmir: {exc}")
                return
        self.cfg.update(ship=self.ship.get(), parallel=self.par.get(), workers=self.workers.get(),
                        autoopen=self.autoopen.get())
        save_settings(self.cfg)
        w = self.workers.get()
        workers = (int(w) if w.isdigit() else min(8, max(1, (os.cpu_count() or 2) - 1))) if self.par.get() else 1
        self.cancel.clear()
        self.running = True
        self.t0 = time.time()
        self.progress.set(0)
        for b in (self.open_btn, self.folder_btn):
            b.configure(state="disabled")
        self.run_btn.configure(state="disabled")
        self.cancel_btn.configure(state="normal")
        self.status.configure(text="Analiz edilir...")
        threading.Thread(target=self._worker, args=(paths, out, self.ship.get().strip() or "SHIP", workers),
                         daemon=True).start()
        self._tick()

    def _cancel(self):
        self.cancel.set()
        self.status.configure(text="Dayandırılır...")

    def _tick(self):
        if self.running:
            self.elapsed.configure(text=f"⏱ {time.time() - self.t0:0.1f} san")
            self.after(200, self._tick)

    def _worker(self, pdfs, out, ship, workers):
        try:
            warnings, rows, spools = [], [], {}
            started = time.perf_counter()
            n = len(pdfs)
            for idx, p in enumerate(pdfs):
                def cb(phase, cur, tot, idx=idx, p=p):
                    frac = (idx + (cur / tot if tot else 0)) / n
                    label = f"səhifə {cur}/{tot}" if tot else phase
                    self.q.put(("progress", frac * 0.9, f"{os.path.basename(p)}: {label}"))
                r, s = core.parse_pdf_parallel(p, warnings, progress_callback=cb, workers=workers,
                                               cancel=self.cancel)
                if self.cancel.is_set():
                    raise core.Cancelled()
                core.merge_spool_results(rows, spools, r, s)
            if not rows:
                raise ValueError("Part List tapılmadı - PDF formatını yoxlayın.")
            self.q.put(("progress", 0.93, "Excel faylı yaradılır..."))
            read_seconds = time.perf_counter() - started
            def excel_progress(stage, current, total):
                if self.cancel.is_set():
                    raise core.Cancelled()
                count = f" {current}/{total}" if total else ""
                fraction = 0.93 + 0.05 * (current / total if total else 1)
                self.q.put(("progress", fraction, f"{stage}{count} · PDF oxunuşu {read_seconds:.1f} san"))
            try:
                core.build_excel(rows, spools, warnings, out, ship, [os.path.basename(p) for p in pdfs], excel_progress)
            except PermissionError:
                raise PermissionError(f"Fayl yazıla bilmir (Excel-də açıqdır?): {out}")
            excel_seconds = time.perf_counter() - started - read_seconds
            bom, sl = core.summarize(rows, spools)
            pipe = sum(r["length"] or 0 for r in rows if r["type"] == "PIPE")
            self.q.put(("done", out, rows, spools, warnings, bom, sl, pipe, read_seconds, excel_seconds))
        except core.Cancelled:
            self.q.put(("cancel",))
        except Exception as e:
            self.q.put(("error", f"{type(e).__name__}: {e}", traceback.format_exc()))

    # ---------------------------------------------------------------- Reyestr sehifesi
    REG_COLS = [("sp", "Spool", 150, "w"), ("sys", "System", 60, "center"),
                ("dia", "Boru DIA", 150, "w"), ("sch", "SCH", 130, "w"),
                ("l1", "Boru 1 (mm)", 100, "e"), ("l2", "Boru 2 (mm)", 100, "e"),
                ("wt", "Çəki (kg)", 80, "e"), ("cut", "Kəsim", 70, "center"),
                ("elb", "Dirsək", 70, "center"), ("fl", "Flanş", 70, "center"),
                ("fl2", "Flanş 2", 70, "center"), ("fab", "Fab Dia INCH", 105, "e"),
                ("rem", "Qeyd", 420, "w")]

    def _page_register(self, p):
        self.reg_src = None
        self.last_reg_output = None
        p.grid_rowconfigure(2, weight=1)
        ctk.CTkLabel(p, text="Spool reyestri — universal Excel + Fab Dia INCH",
                     font=ctk.CTkFont("Segoe UI", 20, "bold"), text_color=TEXT
                     ).grid(row=0, column=0, sticky="w", pady=(0, 10))
        c1 = self._card(p, "Mənbə və çıxış")
        c1.grid(row=1, column=0, sticky="ew")
        g = ctk.CTkFrame(c1, fg_color="transparent"); g.pack(fill="x", padx=16, pady=(0, 8))
        self.reg_rev = tk.StringVar(value="C01")
        ctk.CTkLabel(g, text="Rev", text_color=DIM).grid(row=0, column=0, sticky="w", pady=4)
        ctk.CTkEntry(g, textvariable=self.reg_rev, width=90).grid(row=0, column=1, sticky="w", padx=12)
        self.reg_src_var = tk.StringVar(value="seçilməyib - yeni reyestr yaradılacaq")
        ctk.CTkLabel(g, text="Mövcud reyestr", text_color=DIM).grid(row=1, column=0, sticky="w", pady=4)
        ctk.CTkLabel(g, textvariable=self.reg_src_var, text_color=TEXT).grid(row=1, column=1, sticky="w", padx=12)
        self._btn(g, "Seç...", self.pick_reg_src, width=90).grid(row=1, column=2)
        self._btn(g, "Təmizlə", self.clear_reg_src, width=90).grid(row=1, column=3, padx=6)
        self.reg_fab_estimate = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(g, text="Fab Dia: PDF məlumatı yoxdursa fitting təxmini (REVIEW)",
                        variable=self.reg_fab_estimate).grid(row=2, column=0, columnspan=4, sticky="w", pady=5)
        r = ctk.CTkFrame(c1, fg_color="transparent"); r.pack(fill="x", padx=16, pady=(4, 14))
        self.reg_run = self._btn(r, "Reyestr yarat", self.run_register, gold=True, width=170)
        self.reg_run.pack(side="left")
        self.reg_status = ctk.CTkLabel(r, text="", text_color=DIM)
        self.reg_status.pack(side="left", padx=12)
        self._btn(r, "Excel-i aç", self.open_reg_excel, width=110).pack(side="right")
        c2 = self._card(p, None)
        c2.grid(row=2, column=0, sticky="nsew", pady=(12, 0))
        c2.grid_rowconfigure(0, weight=1); c2.grid_columnconfigure(0, weight=1)
        self.t_reg = Table(c2, self.REG_COLS)
        self.t_reg.grid(row=0, column=0, sticky="nsew", padx=14, pady=14)

    def pick_reg_src(self):
        f = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")])
        if f:
            self.reg_src = f
            self.reg_src_var.set(os.path.basename(f))

    def clear_reg_src(self):
        self.reg_src = None
        self.reg_src_var.set("seçilməyib - yeni reyestr yaradılacaq")

    def run_register(self):
        if self.running:
            return
        if not self.pdfs:
            messagebox.showwarning(APP_NAME, "Əvvəlcə PDF əlavə edin (Analiz səhifəsi).")
            return
        out = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="Spool_Register.xlsx",
                                           filetypes=[("Excel", "*.xlsx")])
        if not out:
            return
        self.running = True
        self.reg_run.configure(state="disabled")
        self.reg_status.configure(text="Oxunur...")
        paths = [x[0] if isinstance(x, (tuple, list)) else x for x in self.pdfs]
        args = (paths, out, self.reg_rev.get().strip() or "C01", self.reg_src, self.reg_fab_estimate.get())
        threading.Thread(target=self._register_worker, args=args, daemon=True).start()

    def _register_worker(self, pdfs, out, rev, src, fab_estimate=True):
        try:
            warnings, rows_all, spools_all = [], [], {}
            for pdf in pdfs:
                rows, spools = core.parse_pdf_parallel(pdf, warnings)
                core.merge_spool_results(rows_all, spools_all, rows, spools)
            if not rows_all:
                raise ValueError("Part List tapılmadı - PDF formatını yoxlayın.")
            reg_rows = reg.build_rows(rows_all, spools_all, {"rev": rev, "fab_estimate": fab_estimate})
            info = reg.write_excel(out, reg_rows, source_register=src)
            self.q.put(("reg_done", out, reg_rows, info, warnings))
        except Exception as e:
            self.q.put(("reg_error", str(e), traceback.format_exc()))

    def _reg_finish(self, out, reg_rows, info, warnings):
        self.running = False
        self.reg_run.configure(state="normal")
        self.last_reg_output = out
        vals = []
        for row in reg_rows:
            g = lambda h: row[reg.COL[h]]
            fab_value = g("Fab Dia \nINCH")
            vals.append(((g("SPOOL NOM"), g("System"), g("Pipe (DIA)") or "", g("Pipe (SCH)") or "",
                          g("Pipe length,\n mm") or "", g("Pipe length 2,\n mm") or "",
                          g("WEIGHT") or "", g("Cutting quantity"), g("Elbow qua"),
                          g("flange qua"), g("flange qua 2"),
                          "" if fab_value is None else f"{fab_value:g}",
                          g("REMARKS") or ""), None))
        self.t_reg.set_rows(vals)
        txt = f"Hazırdır: {info['added']} yeni, {info['updated']} yenilənib"
        self.warns = [w for w in warnings if w[0] != "-"]
        self.t_warn.set_rows([((w[0], w[1], w[2]), "bad") for w in self.warns])
        self.nav["xeb"].configure(text=f"⚠  Xəbərdarlıqlar ({len(self.warns)})" if self.warns else "⚠  Xəbərdarlıqlar")
        if self.warns:
            txt += f"  |  ⚠ {len(self.warns)} xəbərdarlıq (Xəbərdarlıqlar səhifəsinə baxın)"
        self.reg_status.configure(text=txt)

    def _reg_fail(self, msg, tb):
        self.running = False
        self.reg_run.configure(state="normal")
        self.reg_status.configure(text="XƏTA")
        messagebox.showerror(APP_NAME, msg + "\n\n" + tb[-900:])

    def open_reg_excel(self):
        if self.last_reg_output and os.path.isfile(self.last_reg_output):
            open_path(self.last_reg_output)

    def _poll(self):
        try:
            while True:
                m = self.q.get_nowait()
                k = m[0]
                if k == "progress":
                    self.progress.set(m[1])
                    self.status.configure(text=m[2])
                elif k == "done":
                    self._finish(*m[1:])
                elif k == "cancel":
                    self._end(); self.status.configure(text="Dayandırıldı")
                elif k == "reg_done":
                    self._reg_finish(*m[1:])
                elif k == "reg_error":
                    self._reg_fail(m[1], m[2])
                elif k == "error":
                    self._end(); self.progress.set(0)
                    self.status.configure(text="XƏTA: " + m[1])
                    messagebox.showerror(APP_NAME, m[1] + "\n\n" + m[2][-900:])
        except queue.Empty:
            pass
        self.after(100, self._poll)

    def _end(self):
        self.running = False
        self.run_btn.configure(state="normal")
        self.cancel_btn.configure(state="disabled")
        if self.t0:
            self.elapsed.configure(text=f"⏱ {time.time() - self.t0:0.1f} san")

    def _finish(self, out, rows, spools, warnings, bom, sl, pipe, read_seconds, excel_seconds):
        self._end()
        self.progress.set(1)
        self.last_output = out
        self.bom, self.sl = bom, sl
        self.warns = [w for w in warnings if w[0] != "-"]
        bad = [s for s in sl if not s["ok"]]
        self.stat["spool"].configure(text=fmt(len(spools)))
        self.stat["rows"].configure(text=fmt(len(rows)))
        self.stat["pipe"].configure(text=fmt(pipe))
        self.stat["types"].configure(text=fmt(len(bom)))
        self.stat["hold"].configure(text=fmt(sum(1 for s in sl if s["hold"])))
        self.stat["chk"].configure(text=fmt(len(bad)), text_color=(RED if bad else GREEN))
        self.stat["warn"].configure(text=fmt(len(self.warns)), text_color=(AMBER if self.warns else GREEN))
        self._filter_bom()
        self.t_spool.set_rows([((s["spool"], s["page"], s["system"], s["area"], s["cls"],
                                 f'{s["weight"]:.1f}' if s["weight"] is not None else "", fmt(s["mm"]),
                                 fmt(s["cut_mm"]), f'{s["pcs"]}/{s["cut_pcs"]}', "OK" if s["ok"] else "CHECK",
                                 "Bəli" if s["hold"] else "", "Bəli" if s["tbc"] else ""),
                                "bad" if not s["ok"] else ("hold" if s["hold"] else None)) for s in sl])
        self.t_warn.set_rows([((w[0], w[1], w[2]), "bad" if "REVIEW" in str(w[2]) else None) for w in self.warns])
        self.nav["xeb"].configure(text=f"⚠  Xəbərdarlıqlar ({len(self.warns)})" if self.warns else "⚠  Xəbərdarlıqlar")
        for b in (self.open_btn, self.folder_btn):
            b.configure(state="normal")
        self.status.configure(text=f"Hazırdır: {os.path.basename(out)}  •  PDF {read_seconds:.1f} san · Excel {excel_seconds:.1f} san  •  Cut List uyğunsuz: {len(bad)}")
        self.show("netice")
        if self.autoopen.get():
            open_path(out)

    def open_excel(self):
        if self.last_output and os.path.isfile(self.last_output):
            open_path(self.last_output)

    def open_folder(self):
        if self.last_output:
            open_path(os.path.dirname(self.last_output))

    def _close(self):
        self.cancel.set()
        save_settings({**self.cfg, "ship": self.ship.get(), "parallel": self.par.get(),
                       "workers": self.workers.get(), "autoopen": self.autoopen.get()})
        self.destroy()


if __name__ == "__main__":
    App().mainloop()

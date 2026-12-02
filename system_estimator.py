"""MIRNEX System Estimator: assisted, calibrated preliminary takeoff."""
import os
import queue
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import fitz

from system_estimate_core import (
    Segment, append_segment, calibration, export_excel, number,
    pipe_size, pipe_size_candidates, polyline_mm, summarize,
)


class PdfPane(ttk.Frame):
    def __init__(self, parent, title, on_context=None, on_click=None, allow_open=None):
        super().__init__(parent, padding=4)
        self.doc = None
        self.path = ""
        self.page = 0
        self.angle = 0
        self.zoom = 0.8
        self.photo = None
        self.on_context = on_context
        self.on_click = on_click
        self.allow_open = allow_open
        toolbar = ttk.Frame(self)
        toolbar.pack(fill="x")
        ttk.Label(toolbar, text=title).pack(side="left", padx=4)
        for label, command in (
            ("PDF seç", self.open), ("‹", lambda: self.move(-1)), ("›", lambda: self.move(1)),
            ("−", lambda: self.change_zoom(1 / 1.25)), ("+", lambda: self.change_zoom(1.25)),
            ("↻", self.rotate),
        ):
            ttk.Button(toolbar, text=label, command=command, width=8 if label == "PDF seç" else 3).pack(side="left", padx=1)
        self.status = ttk.Label(self, text="PDF seçilməyib")
        self.status.pack(fill="x")
        inner = ttk.Frame(self)
        inner.pack(fill="both", expand=True)
        self.canvas = tk.Canvas(inner, background="#dddddd", highlightthickness=0)
        y = ttk.Scrollbar(inner, orient="vertical", command=self.canvas.yview)
        x = ttk.Scrollbar(inner, orient="horizontal", command=self.canvas.xview)
        self.canvas.configure(xscrollcommand=x.set, yscrollcommand=y.set)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        y.grid(row=0, column=1, sticky="ns")
        x.grid(row=1, column=0, sticky="ew")
        inner.grid_rowconfigure(0, weight=1)
        inner.grid_columnconfigure(0, weight=1)
        self.canvas.bind("<Button-1>", self.click)

    def open(self):
        path = filedialog.askopenfilename(parent=self, filetypes=[("PDF", "*.pdf")])
        if not path:
            return
        doc = None
        try:
            doc = fitz.open(path)
            if doc.needs_pass or not len(doc):
                raise ValueError("PDF şifrəlidir və ya boşdur")
            if self.allow_open and not self.allow_open():
                doc.close()
                return
            self.close()
            self.doc, self.path, self.page, self.angle = doc, path, 0, 0
            self.context_changed()
            self.render()
        except Exception as exc:
            if doc is not None and doc is not self.doc:
                doc.close()
            messagebox.showerror("PDF", str(exc), parent=self)

    def context_changed(self):
        if self.on_context:
            self.on_context()

    def move(self, offset):
        if self.doc is None:
            return
        page = max(0, min(len(self.doc) - 1, self.page + offset))
        if page != self.page:
            self.page, self.angle = page, 0
            self.context_changed()
            self.render()

    def rotate(self):
        if self.doc is not None:
            self.angle = (self.angle + 90) % 360
            self.context_changed()
            self.render()

    def change_zoom(self, factor):
        if self.doc is not None:
            self.zoom = max(0.25, min(3.0, self.zoom * factor))
            self.render()

    def render(self):
        if self.doc is None:
            return
        try:
            page = self.doc[self.page]
            matrix = fitz.Matrix(self.zoom, self.zoom).prerotate(self.angle)
            # Alpha-free PPM can be loaded by Tk without another dependency.
            pix = page.get_pixmap(matrix=matrix, alpha=False, colorspace=fitz.csRGB)
            self.photo = tk.PhotoImage(data=pix.tobytes("ppm"), format="PPM")
            self.canvas.delete("all")
            self.canvas.create_image(0, 0, image=self.photo, anchor="nw")
            self.canvas.configure(scrollregion=(0, 0, pix.width, pix.height))
            self.status.configure(text=f"{os.path.basename(self.path)} | {self.page + 1}/{len(self.doc)} | {self.zoom:.0%}")
            if hasattr(self, "draw_overlay"):
                self.draw_overlay()
        except Exception as exc:
            self.photo = None
            self.canvas.delete("all")
            messagebox.showerror("PDF", str(exc), parent=self)

    def click(self, event):
        if self.doc is None or self.photo is None or not self.on_click:
            return
        x, y = self.canvas.canvasx(event.x), self.canvas.canvasy(event.y)
        if 0 <= x < self.photo.width() and 0 <= y < self.photo.height():
            self.on_click((x / self.zoom, y / self.zoom))

    def close(self):
        if self.doc is not None:
            self.doc.close()
            self.doc = None


class EstimatorWindow(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("MIRNEX | System Estimator - ilkin material hesabı")
        self.geometry("1320x850")
        self.minsize(920, 620)
        self.segments = []
        self.auto_running = False
        self.auto_queue = queue.Queue()
        self.scale = None
        self.cal_points = []
        self.route_points = []
        self.mode = None
        self.known_mm = tk.StringVar()
        self.route_id = tk.StringVar()
        self.view = tk.StringVar()
        self.material = tk.StringVar()
        self.size = tk.StringVar()
        self.vertical = tk.StringVar(value="0")
        self.note = tk.StringVar()
        self.info = tk.StringVar(value="GA və P&ID seçin, sonra AVTOMATİK ANALİZ ET düyməsini basın.")
        self.protocol("WM_DELETE_WINDOW", self.close)

        ttk.Label(self, text="İLKİN TƏXMİN — avtomatik ssenari və əl ilə ölçmə ayrı nəticələrdir.",
                  foreground="#a04020").pack(fill="x", padx=10, pady=5)
        automatic = ttk.Frame(self, padding=8)
        automatic.pack(fill="x")
        self.auto_btn = ttk.Button(automatic, text="AVTOMATİK ANALİZ ET", command=self.start_auto)
        self.auto_btn.pack(side="left", padx=5)
        ttk.Label(automatic, text="GA ölçüləri + P&ID boru etiketləri → ilkin ssenari (OCR, REVIEW)").pack(side="left", padx=8)
        panes = ttk.Panedwindow(self, orient="horizontal")
        panes.pack(fill="both", expand=True, padx=8)
        self.ga = PdfPane(panes, "GA", on_context=self.reset_view, on_click=self.ga_click, allow_open=self.replace_source)
        self.pid = PdfPane(panes, "P&ID", allow_open=self.replace_source)
        self.ga.draw_overlay = self.draw_overlay
        panes.add(self.ga, weight=1)
        panes.add(self.pid, weight=1)

        form = ttk.Frame(self, padding=6)
        form.pack(fill="x")
        ttk.Label(form, text="Kalibr ölçüsü (mm)").grid(row=0, column=0, sticky="w")
        ttk.Entry(form, textvariable=self.known_mm, width=12).grid(row=0, column=1, sticky="w")
        ttk.Button(form, text="2 kalibr nöqtəsi", command=self.start_calibration).grid(row=0, column=2, padx=4)
        ttk.Button(form, text="Marşrutu çək", command=self.start_route).grid(row=0, column=3, padx=4)
        ttk.Button(form, text="Son nöqtəni sil", command=self.undo).grid(row=0, column=4, padx=4)
        ttk.Button(form, text="P&ID ölçü namizədləri", command=self.suggest_sizes).grid(row=0, column=5, columnspan=2, padx=4)
        for col, (label, var, width) in enumerate((
            ("Marşrut ID", self.route_id, 16), ("GA görünüşü / deck", self.view, 18),
            ("Material", self.material, 18), ("OD x qalınlıq (mm)", self.size, 19),
            ("Şaquli cəm (mm)", self.vertical, 13), ("Qeyd", self.note, 20),
        )):
            ttk.Label(form, text=label).grid(row=1, column=col, sticky="w", padx=2)
            ttk.Entry(form, textvariable=var, width=width).grid(row=2, column=col, sticky="ew", padx=2)
        ttk.Button(form, text="Marşrutu əlavə et", command=self.add_route).grid(row=2, column=6, padx=4)
        ttk.Label(self, textvariable=self.info, wraplength=1150).pack(fill="x", padx=10)

        bottom = ttk.Frame(self, padding=6)
        bottom.pack(fill="x")
        columns = ("id", "size", "material", "plan", "vertical", "total", "source")
        self.table = ttk.Treeview(bottom, columns=columns, show="headings", height=5, selectmode="browse")
        for name, title, width in zip(columns, ("Route ID", "OD x t (mm)", "Material", "Plan (mm)", "Şaquli (mm)", "Cəm (mm)", "GA / P&ID"),
                                      (140, 130, 160, 100, 100, 120, 160)):
            self.table.heading(name, text=title)
            self.table.column(name, width=width)
        self.table.pack(fill="x")
        controls = ttk.Frame(bottom)
        controls.pack(fill="x", pady=(5, 0))
        ttk.Button(controls, text="Seçilən marşrutu sil", command=self.delete_route).pack(side="left")
        ttk.Button(controls, text="Diametr üzrə cəm", command=self.show_summary).pack(side="left", padx=5)
        ttk.Button(controls, text="Excel saxla", command=self.export).pack(side="right")
        self.total_label = ttk.Label(controls, text="0 marşrut")
        self.total_label.pack(side="right", padx=12)

    def start_auto(self):
        if self.auto_running:
            return
        if not self.ga.path or not self.pid.path:
            messagebox.showwarning("Avtomatik analiz", "Əvvəl hər iki PDF-i seçin.", parent=self)
            return
        self.auto_running = True
        self.auto_btn.configure(state="disabled")
        self.info.set("Avtomatik analiz: PDF oxunur...")
        ga_path, pid_path = self.ga.path, self.pid.path
        def worker():
            try:
                from system_auto import analyze
                result = analyze(ga_path, pid_path, lambda msg: self.auto_queue.put(("progress", msg)))
                self.auto_queue.put(("done", result))
            except Exception as exc:
                self.auto_queue.put(("error", str(exc)))
        threading.Thread(target=worker, daemon=True).start()
        self.after(150, self.poll_auto)

    def poll_auto(self):
        try:
            while True:
                event, data = self.auto_queue.get_nowait()
                if event == "progress":
                    self.info.set(data)
                else:
                    self.auto_running = False
                    self.auto_btn.configure(state="normal")
                    if event == "done":
                        self.info.set(f"Avtomatik analiz tamamlandı: {len(data['rows'])} ölçü namizədi. REVIEW.")
                        self.show_auto(data)
                        if not data["rows"]:
                            messagebox.showwarning("Avtomatik analiz", "Heç bir boru ölçüsü tapılmadı. Aşağıdakı diaqnostika məlumatını yoxlayın; boş cədvəl sıfır boru demək deyil.", parent=self)
                    else:
                        self.info.set("Avtomatik analiz xətası")
                        messagebox.showerror("Avtomatik analiz", data, parent=self)
        except queue.Empty:
            pass
        if self.auto_running:
            self.after(150, self.poll_auto)

    def show_auto(self, result):
        win = tk.Toplevel(self)
        win.title("MIRNEX | Avtomatik sistem ssenarisi")
        win.geometry("1200x650")
        ttk.Label(win, text="TƏXMİNİ SSENARİ — bütün sistemin dəqiq boru tələbatı deyil. OCR və marşrutları yoxlayın.",
                  foreground="#a04020", wraplength=1120).pack(fill="x", padx=10, pady=8)
        dimensions = " | ".join(f"{k}: {v:g} m" for k, v in result["dimensions"].items())
        ttk.Label(win, text="GA: " + (dimensions or "Ölçülər oxunmadı"), wraplength=1100).pack(fill="x", padx=10)
        frame = ttk.Frame(win)
        frame.pack(fill="both", expand=True, padx=10, pady=6)
        columns=("mat","od","wall","tags","axis","low","mid","high","status","pages")
        tree=ttk.Treeview(frame, columns=columns, show="headings")
        for c,t,w in zip(columns,("Material","OD mm","t mm","Tag","Ox boyu m","Aşağı m","Orta m","Yuxarı m","Status","P&ID səh."),(145,70,65,50,90,85,85,85,330,90)):
            tree.heading(c,text=t); tree.column(c,width=w,stretch=False)
        y=ttk.Scrollbar(frame,orient="vertical",command=tree.yview)
        x=ttk.Scrollbar(frame,orient="horizontal",command=tree.xview)
        tree.configure(yscrollcommand=y.set,xscrollcommand=x.set)
        tree.grid(row=0,column=0,sticky="nsew"); y.grid(row=0,column=1,sticky="ns"); x.grid(row=1,column=0,sticky="ew")
        frame.grid_rowconfigure(0,weight=1); frame.grid_columnconfigure(0,weight=1)
        def f(v):
            return "—" if v is None else f"{v:.2f}"
        for r in result["rows"]:
            tree.insert("","end",values=(r["material"],r["od"],r["wall"],r["tags"],f(r["trunk"]),f(r["low"]),f(r["estimate"]),f(r["high"]),r["status"],r["pages"]))
        notes=tk.Text(win,height=6,wrap="word")
        notes.pack(fill="x",padx=10,pady=4)
        notes.insert("end","Model: bir lokal tag üçün B/2 (B/4..B) fərziyyəsi; frame oxu üzrə əsas xətt ssenarisi ayrıdır. Bu, boru yolunun ölçülməsi deyil.\n"+"\n".join(result["warnings"]))
        notes.configure(state="disabled")
        def save():
            if not result["rows"]:
                messagebox.showwarning("Excel","Ölçü namizədi tapılmadı.",parent=win); return
            path=filedialog.asksaveasfilename(parent=win,initialfile="MIRNEX_Auto_System_Estimate.xlsx",defaultextension=".xlsx",filetypes=[("Excel","*.xlsx")])
            if path:
                try:
                    from system_auto import export_auto
                    export_auto(path,result)
                    messagebox.showinfo("Excel","İlkin ssenari saxlanıldı.",parent=win)
                except Exception as exc:
                    messagebox.showerror("Excel",str(exc),parent=win)
        ttk.Button(win,text="Avtomatik Excel saxla",command=save).pack(anchor="e",padx=10,pady=8)

    def replace_source(self):
        if self.auto_running:
            messagebox.showwarning("Avtomatik analiz", "Analiz gedərkən PDF dəyişdirilə bilməz.", parent=self)
            return False
        if self.segments and not messagebox.askyesno("Yeni PDF", "PDF dəyişirsə cari marşrut siyahısı silinəcək. Davam edilsin?", parent=self):
            return False
        if self.segments:
            self.segments.clear()
            self.refresh()
        self.reset_view()
        return True

    def reset_view(self):
        self.scale, self.mode = None, None
        self.cal_points.clear()
        self.route_points.clear()
        self.info.set("GA və P&ID seçin → AVTOMATİK ANALİZ ET; əl ilə ölçmə üçün kalibr seçin.")

    def start_calibration(self):
        if self.ga.doc is None:
            messagebox.showwarning("GA", "Əvvəl GA PDF seçin.", parent=self)
            return
        try:
            number(self.known_mm.get(), "Kalibr ölçüsü")
        except ValueError as exc:
            messagebox.showwarning("Kalibr", str(exc), parent=self)
            return
        self.reset_view()
        self.mode = "calibration"
        self.draw_overlay()
        self.info.set("Eyni GA görünüşündə məlum məsafənin iki ucuna klik edin.")

    def start_route(self):
        if self.scale is None:
            messagebox.showwarning("Kalibr", "GA görünüşünü əvvəl kalibr edin.", parent=self)
            return
        self.route_points.clear()
        self.mode = "route"
        self.draw_overlay()
        self.info.set("Ehtimal olunan boru marşrutunun dönmə nöqtələrini GA-da ardıcıl işarələyin.")

    def ga_click(self, point):
        try:
            if self.mode == "calibration":
                self.cal_points.append(point)
                if len(self.cal_points) == 2:
                    self.scale = calibration(self.cal_points, self.known_mm.get())
                    self.mode = None
                    self.info.set(f"Kalibr: {self.scale:.3f} mm/PDF point. Marşrutu çək düyməsini seçin.")
            elif self.mode == "route":
                self.route_points.append(point)
                if len(self.route_points) >= 2:
                    self.info.set(f"Plan uzunluğu: {polyline_mm(self.route_points, self.scale):,.0f} mm (təxmini)")
            self.draw_overlay()
        except ValueError as exc:
            self.info.set(str(exc))
            if self.mode == "calibration":
                self.cal_points.clear()

    def undo(self):
        if self.route_points:
            self.route_points.pop()
            self.draw_overlay()
            self.info.set(f"Marşrut nöqtələri: {len(self.route_points)}")

    def draw_overlay(self):
        canvas = self.ga.canvas
        canvas.delete("overlay")
        for points, color in ((self.cal_points, "#007acc"), (self.route_points, "#c43220")):
            xy = [(x * self.ga.zoom, y * self.ga.zoom) for x, y in points]
            if len(xy) >= 2:
                canvas.create_line(*[v for p in xy for v in p], fill=color, width=3, tags="overlay")
            for x, y in xy:
                canvas.create_oval(x - 4, y - 4, x + 4, y + 4, fill=color, outline="white", tags="overlay")

    def suggest_sizes(self):
        if self.pid.doc is None:
            messagebox.showwarning("P&ID", "Əvvəl P&ID PDF seçin.", parent=self)
            return
        text = self.pid.doc[self.pid.page].get_text()
        candidates = pipe_size_candidates(text)
        if not candidates:
            self.info.set("Bu səhifədən ölçü avtomatik oxunmadı (vektor yazı/skan ola bilər). P&ID-yə baxıb OD x qalınlığı daxil edin.")
            return
        win = tk.Toplevel(self)
        win.title("P&ID mətnindən ölçü namizədləri — təsdiqləyin")
        ttk.Label(win, text="Bunlar yalnız namizəddir; ölçünü və materialı çertyojla yoxlayın.").pack(padx=10, pady=5)
        lb = tk.Listbox(win, width=32)
        lb.pack(padx=10, pady=5)
        for od, wall in candidates:
            lb.insert("end", f"{od:g} x {wall:g}")
        def choose():
            if lb.curselection():
                self.size.set(lb.get(lb.curselection()[0]))
                win.destroy()
        ttk.Button(win, text="Ölçünü seç", command=choose).pack(pady=6)

    def add_route(self):
        try:
            if self.ga.doc is None or self.pid.doc is None:
                raise ValueError("GA və P&ID PDF seçilməlidir")
            if self.ga.photo is None or self.pid.photo is None:
                raise ValueError("Hər iki PDF görünüşü yüklənməlidir")
            od, wall = pipe_size(self.size.get())
            vertical = number(self.vertical.get(), "Şaquli cəm", allow_zero=True)
            plan = polyline_mm(self.route_points, self.scale) if self.route_points else 0
            segment = Segment(
                self.route_id.get().strip(), self.material.get().strip(), od, wall, plan, vertical,
                os.path.basename(self.ga.path), self.ga.page + 1, self.view.get().strip(),
                os.path.basename(self.pid.path), self.pid.page + 1,
                self.scale if plan else 0,
                "; ".join(f"{x:.3f},{y:.3f}" for x, y in self.route_points),
                (f"GA display rotation={self.ga.angle}; " if plan else "") + self.note.get().strip(),
            )
            append_segment(self.segments, segment)
            self.route_points.clear()
            self.route_id.set("")
            self.vertical.set("0")
            self.note.set("")
            self.mode = None
            self.draw_overlay()
            self.refresh()
            self.info.set("Marşrut əlavə edildi. Növbəti seqmenti seçin. Eyni xətti iki dəfə saymayın.")
        except (ValueError, TypeError) as exc:
            messagebox.showwarning("Marşrut", str(exc), parent=self)

    def refresh(self):
        self.table.delete(*self.table.get_children())
        for i, s in enumerate(self.segments):
            self.table.insert("", "end", iid=str(i), values=(s.route_id, f"{s.od_mm:g} x {s.wall_mm:g}", s.material,
                              f"{s.plan_mm:,.0f}", f"{s.vertical_mm:,.0f}", f"{s.total_mm:,.0f}",
                              f"GA {s.ga_page} / P&ID {s.pid_page}"))
        self.total_label.configure(text=f"{len(self.segments)} marşrut | {sum(s.total_mm for s in self.segments) / 1000:,.2f} m")

    def delete_route(self):
        if self.table.selection():
            self.segments.pop(int(self.table.selection()[0]))
            self.refresh()

    def show_summary(self):
        if not self.segments:
            messagebox.showinfo("Cəm", "Ölçülmüş marşrut yoxdur.", parent=self)
            return
        win = tk.Toplevel(self)
        win.title("İlkin boru miqdarı — yalnız ölçülmüş marşrutlar")
        columns = ("material", "od", "wall", "count", "mm", "m")
        tree = ttk.Treeview(win, columns=columns, show="headings")
        for c, title, width in zip(columns, ("Material", "OD (mm)", "t (mm)", "Say", "Uzunluq (mm)", "Uzunluq (m)"),
                                   (170, 95, 95, 70, 135, 135)):
            tree.heading(c, text=title)
            tree.column(c, width=width)
        for material, od, wall, count, total in summarize(self.segments):
            tree.insert("", "end", values=(material, od, wall, count, f"{total:,.0f}", f"{total / 1000:,.3f}"))
        tree.pack(fill="both", expand=True, padx=8, pady=8)

    def export(self):
        if not self.segments:
            messagebox.showwarning("Excel", "Əvvəl marşrut əlavə edin.", parent=self)
            return
        path = filedialog.asksaveasfilename(parent=self, initialfile="System_Pipe_Estimate.xlsx",
                                            defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if path:
            try:
                export_excel(path, self.segments)
                self.info.set(f"İlkin hesab Excel-ə yazıldı: {os.path.basename(path)}")
            except Exception as exc:
                messagebox.showerror("Excel", str(exc), parent=self)

    def close(self):
        if self.auto_running:
            messagebox.showinfo("Avtomatik analiz", "Analiz bitmədən bu pəncərəni bağlamayın.", parent=self)
            return
        if self.segments and not messagebox.askyesno("Bağla", "Cari marşrut siyahısı pəncərə ilə bağlanacaq. Excel-i saxladınızmı? Bağlansın?", parent=self):
            return
        self.ga.close()
        self.pid.close()
        self.destroy()


def open_estimator(parent):
    existing = getattr(parent, "_estimator_window", None)
    if existing is not None and existing.winfo_exists():
        existing.lift()
        existing.focus_set()
        return
    parent._estimator_window = EstimatorWindow(parent)

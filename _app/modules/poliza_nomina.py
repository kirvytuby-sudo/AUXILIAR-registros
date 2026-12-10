# -*- coding: utf-8 -*-
"""
modules/poliza_nomina.py
========================
Mixin para WorkspaceWindow: Módulo Póliza de Nómina.
Contiene _tab_poliza_nomina y todos los métodos _pnom_*.
"""
import os
import threading
import traceback
import tkinter as tk
from tkinter import ttk, filedialog, messagebox


class PolizaNominaMixin:
    """
    Mixin que añade el módulo "Póliza de Nómina" a WorkspaceWindow.
    Heredar junto con tk.Toplevel (orden: WorkspaceWindow > PolizaNominaMixin > tk.Toplevel).
    """


    def _tab_poliza_nomina(self, nb):
        tab = ttk.Frame(nb)
        nb.add(tab, text="  📋 Póliza de Nómina  ")
        self._pnom_resultado_path = None

        # -- Barra inferior: resultado + visor (pack side=bottom primero) --
        _bot = tk.Frame(tab, bg=COLOR_FUCSIA)
        _bot.pack(side="bottom", fill="x")

        _brow0 = tk.Frame(_bot, bg=COLOR_FUCSIA, height=40)
        _brow0.pack(side="top", fill="x")
        _brow0.pack_propagate(False)

        tk.Label(_brow0, text="📄  Reporte:",
                 bg=COLOR_FUCSIA, fg=COLOR_BLANCO,
                 font=("Segoe UI", 9, "bold")).pack(side="left", padx=(12, 4))
        self._pnom_lbl_archivo = tk.Label(
            _brow0, text="—  (genera el reporte primero)",
            bg=COLOR_FUCSIA, fg="#BFDBFE",
            font=("Segoe UI", 9))
        self._pnom_lbl_archivo.pack(side="left", padx=4)
        ttk.Button(_brow0, text="💾  Guardar como...",
                   command=self._pnom_guardar_como).pack(
                       side="right", padx=6, pady=4)
        ttk.Button(_brow0, text="📂  Abrir en Excel",
                   command=self._pnom_abrir).pack(
                       side="right", padx=(0, 4), pady=4)

        _brow1 = tk.Frame(_bot, bg=COLOR_FONDO)
        _brow1.pack(side="top", fill="x")
        self._pnom_tv = ttk.Treeview(_brow1, show="headings",
                                      height=4, selectmode="browse")
        _tv_vsb = ttk.Scrollbar(_brow1, orient="vertical",
                                 command=self._pnom_tv.yview)
        _tv_hsb = ttk.Scrollbar(_brow1, orient="horizontal",
                                 command=self._pnom_tv.xview)
        self._pnom_tv.configure(yscrollcommand=_tv_vsb.set,
                                 xscrollcommand=_tv_hsb.set)
        _tv_hsb.pack(side="bottom", fill="x", padx=4)
        _tv_vsb.pack(side="right", fill="y", pady=4)
        self._pnom_tv.pack(side="left", fill="both", expand=True, padx=4, pady=4)
        self._pnom_tv["columns"] = ["msg"]
        self._pnom_tv.heading("msg",
            text="📊  Genera el reporte para ver la vista previa aquí")
        self._pnom_tv.column("msg", width=500, anchor="center")
        self._pnom_tv.insert("", "end", values=("—",))

        # -- Área superior: controles --
        top = ttk.Frame(tab)
        top.pack(side="top", fill="both", expand=True)
        top.columnconfigure(0, weight=1)

        cfg = ttk.Frame(top, style="Tarjeta.TFrame")
        cfg.grid(row=0, column=0, sticky="ew", padx=6, pady=(8, 4))
        inner = ttk.Frame(cfg, style="Tarjeta.TFrame")
        inner.pack(fill="x", padx=10, pady=8)

        ttk.Label(inner, text="📊 Pagos Bancarios (Excel):", width=28,
                  style="Tarjeta.TLabel").grid(row=0, column=0, sticky="w")
        self._pnom_pagos_var = tk.StringVar()
        _ent_pagos = ttk.Entry(inner, textvariable=self._pnom_pagos_var)
        _ent_pagos.grid(row=0, column=1, sticky="ew", padx=6, pady=2)
        _ent_pagos.bind("<Button-3>", lambda e: self._recent_menu(
            _ent_pagos, self._pnom_pagos_var, "poliza_pagos"))
        self._bind_drop(_ent_pagos, self._pnom_pagos_var,
                        accept_exts=(".xlsx", ".xls"))
        ttk.Button(inner, text="Elegir...",
                   command=self._pnom_elegir_pagos).grid(row=0, column=2, padx=4)

        ttk.Label(inner, text="📋 Plantilla (opcional):", width=28,
                  style="Tarjeta.TLabel").grid(row=1, column=0, sticky="w")
        self._pnom_plantilla_var = tk.StringVar()
        _ent_plant = ttk.Entry(inner, textvariable=self._pnom_plantilla_var)
        _ent_plant.grid(row=1, column=1, sticky="ew", padx=6, pady=2)
        _ent_plant.bind("<Button-3>", lambda e: self._recent_menu(
            _ent_plant, self._pnom_plantilla_var, "poliza_plantilla"))
        self._bind_drop(_ent_plant, self._pnom_plantilla_var,
                        accept_exts=(".xlsx", ".xls"))
        ttk.Button(inner, text="Elegir...",
                   command=self._pnom_elegir_plantilla).grid(row=1, column=2, padx=4)
        inner.columnconfigure(1, weight=1)

        ttk.Button(cfg,
                   text="🔄  Generar Póliza de Nómina",
                   style="Grande.TButton",
                   command=self._pnom_generar).pack(pady=(0, 8))

        # Barra de progreso
        _pb_frame = ttk.Frame(top)
        _pb_frame.grid(row=1, column=0, sticky="ew", padx=8, pady=(2, 2))
        _pb_frame.grid_remove()
        self._pnom_pb_frame = _pb_frame
        self._pnom_pb = FunkyProgressBar(_pb_frame, maximum=100, height=50)
        self._pnom_pb.pack(side="left", fill="x", expand=True, padx=(0, 6))
        self._pnom_pb_lbl = ttk.Label(
            _pb_frame, text="0 %", width=8,
            foreground=COLOR_FUCSIA_OSCURO,
            font=("Segoe UI", 8, "bold"))
        self._pnom_pb_lbl.pack(side="left")

    def _pnom_elegir_pagos(self):
        path = filedialog.askopenfilename(
            title="Seleccionar Excel de Pagos Bancarios",
            filetypes=[("Excel", "*.xlsx *.xls"), ("Todos", "*.*")])
        if path:
            self._pnom_pagos_var.set(path)
            self._recent_add("poliza_pagos", path)

    def _pnom_elegir_plantilla(self):
        path = filedialog.askopenfilename(
            title="Seleccionar Plantilla (opcional)",
            filetypes=[("Excel", "*.xlsx *.xls"), ("Todos", "*.*")])
        if path:
            self._pnom_plantilla_var.set(path)
            self._recent_add("poliza_plantilla", path)

    def _pnom_generar(self):
        pagos = self._pnom_pagos_var.get().strip()
        if not pagos or not os.path.isfile(pagos):
            messagebox.showwarning("Archivo no encontrado",
                                   "Selecciona el Excel de Pagos Bancarios primero.")
            return
        try:
            self._pnom_pb_frame.grid()
            self._pb_iniciar(self._pnom_pb, self._pnom_pb_lbl)
        except Exception:
            pass
        threading.Thread(target=self._pnom_generar_hilo, daemon=True).start()

    def _pnom_generar_hilo(self):
        try:
            pagos     = self._pnom_pagos_var.get().strip()
            plantilla = self._pnom_plantilla_var.get().strip() or None
            out_dir   = self._resultados_dir()
            out_path  = os.path.join(out_dir, self._nombre_salida("PolizaNomina"))
            self.after(0, self._log, "Generando Póliza de Nómina...")
            n_hojas, n_emp = cn.generar_poliza_nomina(pagos, out_path, plantilla)
            self.after(0, self._log,
                       f"  [OK] {n_hojas} hoja(s) · {n_emp} empleado(s) → "
                       f"{os.path.basename(out_path)}", False, True)
            self.after(0, self._pnom_set_resultado, out_path)
            self.after(0, self._pnom_cargar_visor, out_path)
            self.after(0, self._pb_detener, self._pnom_pb, self._pnom_pb_lbl)
            self.after(50, self._pnom_pb_frame.grid_remove)
        except Exception as exc:
            self.after(0, self._log,
                       f"[Error] {exc}\n{traceback.format_exc()}", True)
            self.after(0, self._pb_error, self._pnom_pb, self._pnom_pb_lbl)

    def _pnom_set_resultado(self, path):
        self._pnom_resultado_path = path
        nombre = os.path.basename(path) if path else "—"
        self._pnom_lbl_archivo.config(text=nombre)

    def _pnom_abrir(self):
        p = getattr(self, "_pnom_resultado_path", None)
        if not p or not os.path.isfile(p):
            messagebox.showinfo("Sin reporte", "Genera el reporte primero.")
            return
        try:
            os.startfile(p)
        except Exception as e:
            messagebox.showerror("Error al abrir", str(e))

    def _pnom_guardar_como(self):
        p = getattr(self, "_pnom_resultado_path", None)
        if not p or not os.path.isfile(p):
            messagebox.showinfo("Sin reporte", "Genera el reporte primero.")
            return
        dest = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=os.path.basename(p),
            filetypes=[("Excel", "*.xlsx"), ("Todos", "*.*")])
        if dest:
            import shutil as _sh
            _sh.copy2(p, dest)
            self._pnom_set_resultado(dest)
            self._log(f"  Guardado: {dest}")

    def _pnom_cargar_visor(self, path):
        tv = getattr(self, "_pnom_tv", None)
        if tv is None:
            return
        for item in tv.get_children():
            tv.delete(item)
        if not path or not os.path.isfile(path):
            return
        try:
            import openpyxl as _opxl
            wb = _opxl.load_workbook(path, data_only=True, read_only=True)
            ws = wb.active
            all_rows = list(ws.iter_rows(values_only=True))
            wb.close()
            if len(all_rows) < 3:
                return
            # Fila 3 = nombres de empleados
            headers = [str(c) if c is not None else "" for c in all_rows[2]]
            tv["columns"] = headers
            tv["show"]    = "headings"
            for h in headers:
                tv.heading(h, text=h)
                tv.column(h, width=120, anchor="w", stretch=True)
            for row in all_rows[3:53]:
                vals = [str(c) if c is not None else "" for c in row]
                tv.insert("", "end", values=vals)
            self._log(f"  Vista previa: {min(len(all_rows)-3, 50)} fila(s).")
        except Exception as _e:
            self._log(f"  ⚠  Vista previa: {_e}", True)


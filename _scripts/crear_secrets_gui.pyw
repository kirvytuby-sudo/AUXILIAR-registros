"""
crear_secrets_gui.pyw
Interfaz gráfica para crear .streamlit/secrets.toml
Doble clic en Windows para ejecutar (sin consola).
"""
import base64
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
import sys

BASE_DIR     = Path(__file__).parent
SECRETS_DIR  = BASE_DIR / ".streamlit"
SECRETS_FILE = SECRETS_DIR / "secrets.toml"

SAT_USERS_BLOCK = """
[sat_users.kirvy]
name = "KIRVY"
password_hash = "0c91096a106d82b000389c8beae7d87f:26f370fe2a1fab624d6703ee5ccbee482d4729765305542f64cf24773cba0543"
"""

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Configurar e.firmas — sat_auto")
        self.resizable(False, False)
        self.configure(bg="#1E3A8A")

        # ── Título ────────────────────────────────────────────────
        tk.Label(self, text="🔐 Configuración de e.firmas",
                 font=("Segoe UI", 14, "bold"),
                 fg="white", bg="#1E3A8A").pack(pady=(18, 4))
        tk.Label(self, text="Crea .streamlit/secrets.toml para sat_auto.py",
                 font=("Segoe UI", 9), fg="#93C5FD", bg="#1E3A8A").pack(pady=(0, 12))

        self.frame = tk.Frame(self, bg="white", padx=24, pady=20)
        self.frame.pack(padx=16, pady=(0, 16))

        self.empresas = []   # lista de dicts con datos capturados
        # Pre-rellena las 3 empresas actualmente guardadas en Streamlit Cloud
        self._agregar_empresa("SME980224UV0", "SERVICIO MENA")
        self._agregar_empresa("SSP950710PL9", "SUPER SERVICIO PERIFERICO")
        self._agregar_empresa("SSV990224DC5", "SUPER SERVICIO VALLEJO")

        # ── Botón agregar otra ────────────────────────────────────
        self.btn_agregar = tk.Button(
            self.frame, text="+ Agregar otra empresa",
            command=self._nueva_empresa,
            font=("Segoe UI", 9), bg="#E0E7FF", relief="flat", cursor="hand2")
        self.btn_agregar.grid(row=100, column=0, columnspan=4,
                              pady=(12, 0), sticky="w")

        # ── Botón crear ───────────────────────────────────────────
        self.btn_crear = tk.Button(
            self, text="✅  Crear secrets.toml",
            command=self._crear,
            font=("Segoe UI", 11, "bold"),
            bg="#16A34A", fg="white", activebackground="#15803D",
            relief="flat", cursor="hand2", pady=8)
        self.btn_crear.pack(padx=16, pady=(0, 16), fill="x")

        self.status = tk.Label(self, text="", font=("Segoe UI", 9),
                               fg="white", bg="#1E3A8A", wraplength=440)
        self.status.pack(pady=(0, 10))

    # ── Helpers ───────────────────────────────────────────────────────────────
    def _agregar_empresa(self, rfc_default="", nombre_default=""):
        row_base = len(self.empresas) * 7
        datos = {}

        tk.Label(self.frame, text=f"Empresa {len(self.empresas)+1}",
                 font=("Segoe UI", 10, "bold"), bg="white",
                 fg="#1E3A8A").grid(row=row_base, column=0, columnspan=4,
                                   sticky="w", pady=(8 if self.empresas else 0, 2))

        # RFC
        tk.Label(self.frame, text="RFC:", bg="white",
                 font=("Segoe UI", 9)).grid(row=row_base+1, column=0, sticky="e", padx=(0,6))
        rfc_var = tk.StringVar(value=rfc_default)
        datos["rfc"] = rfc_var
        tk.Entry(self.frame, textvariable=rfc_var, width=22,
                 font=("Segoe UI", 9)).grid(row=row_base+1, column=1, sticky="w")

        # Nombre
        tk.Label(self.frame, text="Nombre:", bg="white",
                 font=("Segoe UI", 9)).grid(row=row_base+1, column=2, sticky="e", padx=(12,6))
        nombre_var = tk.StringVar(value=nombre_default)
        datos["nombre"] = nombre_var
        tk.Entry(self.frame, textvariable=nombre_var, width=28,
                 font=("Segoe UI", 9)).grid(row=row_base+1, column=3, sticky="w")

        # .cer
        tk.Label(self.frame, text="Archivo .cer:", bg="white",
                 font=("Segoe UI", 9)).grid(row=row_base+2, column=0, sticky="e", padx=(0,6))
        cer_var = tk.StringVar()
        datos["cer"] = cer_var
        tk.Entry(self.frame, textvariable=cer_var, width=38,
                 font=("Segoe UI", 8)).grid(row=row_base+2, column=1, columnspan=2, sticky="we")
        tk.Button(self.frame, text="📂",
                  command=lambda v=cer_var: self._browse_file(v, "cer"),
                  font=("Segoe UI", 9), relief="flat", bg="#DBEAFE",
                  cursor="hand2").grid(row=row_base+2, column=3, sticky="w", padx=(4,0))

        # .key
        tk.Label(self.frame, text="Archivo .key:", bg="white",
                 font=("Segoe UI", 9)).grid(row=row_base+3, column=0, sticky="e", padx=(0,6))
        key_var = tk.StringVar()
        datos["key"] = key_var
        tk.Entry(self.frame, textvariable=key_var, width=38,
                 font=("Segoe UI", 8)).grid(row=row_base+3, column=1, columnspan=2, sticky="we")
        tk.Button(self.frame, text="📂",
                  command=lambda v=key_var: self._browse_file(v, "key"),
                  font=("Segoe UI", 9), relief="flat", bg="#DBEAFE",
                  cursor="hand2").grid(row=row_base+3, column=3, sticky="w", padx=(4,0))

        # Contraseña
        tk.Label(self.frame, text="Contraseña:", bg="white",
                 font=("Segoe UI", 9)).grid(row=row_base+4, column=0, sticky="e", padx=(0,6))
        pwd_var = tk.StringVar()
        datos["password"] = pwd_var
        pwd_entry = tk.Entry(self.frame, textvariable=pwd_var, show="•",
                             width=30, font=("Segoe UI", 9))
        pwd_entry.grid(row=row_base+4, column=1, columnspan=2, sticky="w")

        # ── Mostrar/ocultar contraseña ─────────────────────────────
        show_var = tk.BooleanVar(value=False)
        def _toggle_pwd(e=pwd_entry, sv=show_var):
            e.configure(show="" if sv.get() else "•")
        tk.Checkbutton(self.frame, text="Mostrar", variable=show_var,
                       command=_toggle_pwd, bg="white",
                       font=("Segoe UI", 8)).grid(row=row_base+4, column=3, sticky="w")

        # Separador
        ttk.Separator(self.frame, orient="horizontal").grid(
            row=row_base+5, column=0, columnspan=4, sticky="we", pady=(10,0))

        self.empresas.append(datos)
        self.btn_agregar.grid(row=100, column=0, columnspan=4, pady=(12,0), sticky="w")

    def _nueva_empresa(self):
        self._agregar_empresa()

    def _browse_file(self, var, ext):
        path = filedialog.askopenfilename(
            filetypes=[(f"Archivo .{ext}", f"*.{ext}"), ("Todos", "*.*")])
        if path:
            var.set(path)

    def _crear(self):
        lineas = []
        for d in self.empresas:
            rfc     = d["rfc"].get().strip().upper()
            nombre  = d["nombre"].get().strip()
            cer_p   = d["cer"].get().strip().strip('"')
            key_p   = d["key"].get().strip().strip('"')
            pwd     = d["password"].get()

            if not rfc or not nombre:
                messagebox.showerror("Error", "RFC y Nombre son obligatorios.")
                return
            if not Path(cer_p).exists():
                messagebox.showerror("Error", f"No se encontró el .cer:\n{cer_p}")
                return
            if not Path(key_p).exists():
                messagebox.showerror("Error", f"No se encontró el .key:\n{key_p}")
                return
            if not pwd:
                messagebox.showerror("Error", f"Ingresa la contraseña de {nombre}.")
                return

            cer_b64 = base64.b64encode(Path(cer_p).read_bytes()).decode()
            key_b64 = base64.b64encode(Path(key_p).read_bytes()).decode()

            lineas.append(f"[empresas.{rfc}]")
            lineas.append(f'nombre   = "{nombre}"')
            lineas.append(f'cer_b64  = "{cer_b64}"')
            lineas.append(f'key_b64  = "{key_b64}"')
            lineas.append(f'password = "{pwd}"')
            lineas.append("")

        lineas.append(SAT_USERS_BLOCK.strip())
        lineas.append("")

        SECRETS_DIR.mkdir(exist_ok=True)
        contenido = "\n".join(lineas)
        SECRETS_FILE.write_text(contenido, encoding="utf-8")

        self.status.configure(
            text=f"✅ Creado: {SECRETS_FILE}\n"
                 f"sat_auto.py usará este archivo automáticamente cada día a las 8 AM.",
            fg="#86EFAC")
        messagebox.showinfo(
            "¡Listo!",
            f"✅ secrets.toml creado con {len(self.empresas)} empresa(s).\n\n"
            f"{SECRETS_FILE}\n\n"
            "sat_auto.py generará los PDFs cada día a las 8 AM.\n"
            "⚠️ Este archivo NO se sube a GitHub (está en .gitignore).")

if __name__ == "__main__":
    app = App()
    app.mainloop()

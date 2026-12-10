"""
aprendizaje.py — Sistema de aprendizaje para Auxiliar de Registros La Sanitaria.

Tres capacidades:
  A) Correcciones de descripciones: el usuario corrige → se guarda → se aplica automáticamente.
  B) Memoria de bancos: recuerda qué banco corresponde a cada archivo.
  C) Parseo con IA: cuando el parser falla, llama a la API de Claude.

Almacenamiento: aprendizaje.json (mismo directorio que este archivo).
Configuración: config_aprendizaje.json (contiene API key, nunca va a GitHub).
"""

import json
import os
import re
import logging
from datetime import date, datetime
from pathlib import Path

_DIR = Path(__file__).parent
_JSON = _DIR / "aprendizaje.json"
_CFG  = _DIR / "config_aprendizaje.json"

log = logging.getLogger("aprendizaje")

# ── Estructura base del JSON ──────────────────────────────────────────────────

_ESTRUCTURA_BASE = {
    "version": 2,
    "correcciones_descripcion": {},   # {original: corregido}
    "patrones_banco": {},             # {patron_nombre_archivo: banco_key}
    "feedback_log": [],               # historial de uso
    "estadisticas": {
        "total_correcciones": 0,
        "total_archivos_procesados": 0,
        "ultima_actualizacion": None,
    }
}

# ── Carga / Guardado ──────────────────────────────────────────────────────────

def cargar() -> dict:
    """Carga el JSON de aprendizaje. Crea uno vacío si no existe."""
    if not _JSON.exists():
        guardar(_ESTRUCTURA_BASE.copy())
        return _ESTRUCTURA_BASE.copy()
    try:
        with open(_JSON, encoding="utf-8") as f:
            data = json.load(f)
        # Rellenar claves faltantes si el archivo es de versión anterior
        for k, v in _ESTRUCTURA_BASE.items():
            if k not in data:
                data[k] = v if not isinstance(v, dict) else v.copy()
        return data
    except Exception as e:
        log.warning(f"aprendizaje.json corrupto, reiniciando: {e}")
        d = _ESTRUCTURA_BASE.copy()
        guardar(d)
        return d


def guardar(data: dict) -> None:
    """Guarda el JSON de aprendizaje."""
    data["estadisticas"]["ultima_actualizacion"] = datetime.now().isoformat(timespec="seconds")
    try:
        with open(_JSON, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception as e:
        log.error(f"Error guardando aprendizaje.json: {e}")


# ── Opción A — Correcciones de descripciones ─────────────────────────────────

def aplicar_correcciones(movimientos: list) -> tuple[list, int]:
    """
    Aplica las correcciones aprendidas a una lista de movimientos.

    Cada movimiento es una tupla (fecha, desc, dep, ret) o (fecha, desc, dep, ret, saldo).
    Retorna (movimientos_corregidos, num_correcciones_aplicadas).
    """
    data = cargar()
    correcciones = data.get("correcciones_descripcion", {})
    if not correcciones:
        return movimientos, 0

    resultado = []
    n_aplicadas = 0

    for mov in movimientos:
        fecha, desc, dep, ret = mov[0], mov[1], mov[2], mov[3]
        saldo = mov[4] if len(mov) == 5 else None

        # Buscar corrección exacta primero
        if desc in correcciones:
            desc = correcciones[desc]
            n_aplicadas += 1
        else:
            # Buscar corrección por fragmento (si desc empieza con el patrón)
            for patron, correccion in correcciones.items():
                if desc.startswith(patron) or patron in desc:
                    desc = desc.replace(patron, correccion, 1)
                    n_aplicadas += 1
                    break

        if saldo is not None:
            resultado.append((fecha, desc, dep, ret, saldo))
        else:
            resultado.append((fecha, desc, dep, ret))

    return resultado, n_aplicadas


def guardar_correccion(original: str, corregido: str) -> None:
    """Guarda una corrección de descripción aprendida del usuario."""
    if not original or not corregido or original == corregido:
        return
    data = cargar()
    data["correcciones_descripcion"][original.strip()] = corregido.strip()
    data["estadisticas"]["total_correcciones"] += 1
    guardar(data)
    log.info(f"Corrección guardada: '{original}' → '{corregido}'")


def eliminar_correccion(original: str) -> bool:
    """Elimina una corrección previamente aprendida. Retorna True si existía."""
    data = cargar()
    if original in data["correcciones_descripcion"]:
        del data["correcciones_descripcion"][original]
        guardar(data)
        return True
    return False


def listar_correcciones() -> dict:
    """Retorna todas las correcciones guardadas."""
    return cargar().get("correcciones_descripcion", {})


# ── Opción B — Memoria de bancos ──────────────────────────────────────────────

# Patrones fijos por si el usuario nunca ha guardado nada
_PATRONES_FIJOS = [
    (r"amex|american.?express|gold.?card|corporate.?card", "American Express"),
    (r"afirme|banca.?afirme",                              "Afirme"),
    (r"bbva.*pyme|maestra.*pyme|cash.?manag",              "BBVA Pyme"),
    (r"bbva|bancomer",                                     "BBVA Débito"),
    (r"banamex|citi|citibanamex",                          "Banamex Débito"),
    (r"banorte|mercantil.?norte",                          "Banorte Débito"),
    (r"santander",                                         "Santander"),
    (r"hsbc",                                              "HSBC"),
    (r"scotiabank|scotia",                                 "Scotiabank"),
    (r"banregio|regio",                                    "Banregio"),
    (r"inbursa",                                           "Inbursa"),
]


def sugerir_banco(ruta_archivo: str) -> str | None:
    """
    Sugiere el banco basándose en el nombre del archivo.
    Primero revisa los patrones aprendidos, luego los fijos.
    Retorna el banco_key o None si no reconoce.
    """
    nombre = Path(ruta_archivo).stem.upper()
    data = cargar()

    # Patrones aprendidos (exactos o por fragmento)
    for patron, banco in data.get("patrones_banco", {}).items():
        if patron.upper() in nombre:
            log.info(f"Banco sugerido (aprendido): {banco} para '{nombre}'")
            return banco

    # Patrones fijos con regex
    nombre_lower = nombre.lower()
    for patron_re, banco in _PATRONES_FIJOS:
        if re.search(patron_re, nombre_lower):
            log.info(f"Banco sugerido (fijo): {banco} para '{nombre}'")
            return banco

    return None


def recordar_banco(ruta_archivo: str, banco_key: str) -> None:
    """Guarda la asociación nombre_archivo → banco para uso futuro."""
    nombre = Path(ruta_archivo).stem.upper()
    # Guardar fragmentos significativos del nombre (palabras >= 4 letras)
    palabras = [p for p in re.findall(r"[A-Z]{4,}", nombre) if p not in
                ("ESTADO", "CUENTA", "BANCARIO", "MENSUAL", "PERIODO", "EJERCICIO")]
    if not palabras:
        return
    patron = palabras[0]  # Guardar el fragmento más significativo
    data = cargar()
    data["patrones_banco"][patron] = banco_key
    guardar(data)
    log.info(f"Banco memorizado: '{patron}' → '{banco_key}'")


def listar_patrones_banco() -> dict:
    """Retorna los patrones de banco aprendidos."""
    return cargar().get("patrones_banco", {})


# ── Opción C — Parseo con IA (API de Claude) ─────────────────────────────────

def cargar_config() -> dict:
    """Carga la configuración (API key, etc.)."""
    if not _CFG.exists():
        return {}
    try:
        with open(_CFG, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def guardar_api_key(api_key: str) -> None:
    """Guarda la API key de Anthropic en config_aprendizaje.json."""
    cfg = cargar_config()
    cfg["anthropic_api_key"] = api_key.strip()
    with open(_CFG, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)
    log.info("API key guardada en config_aprendizaje.json")


def obtener_api_key() -> str | None:
    """Retorna la API key guardada, o None si no existe."""
    return cargar_config().get("anthropic_api_key") or os.environ.get("ANTHROPIC_API_KEY")


def parsear_con_ia(texto: str, banco_hint: str = "") -> list:
    """
    Usa la API de Claude para extraer movimientos cuando el parser falla.

    Retorna lista de tuplas (fecha, desc, dep, ret) o [] si falla.
    Requiere que la API key esté configurada.
    """
    api_key = obtener_api_key()
    if not api_key:
        log.warning("No hay API key configurada. Configúrala en Estado de Cuenta → Configuración IA.")
        return []

    try:
        import anthropic
    except ImportError:
        log.error("Paquete 'anthropic' no instalado. Ejecuta: pip install anthropic")
        return []

    # Limitar el texto para no exceder tokens (aprox 8000 chars ~ 2000 tokens)
    texto_recortado = texto[:8000] if len(texto) > 8000 else texto

    prompt = f"""Eres un asistente especializado en extraer movimientos bancarios de estados de cuenta mexicanos.

Banco: {banco_hint or 'desconocido'}

Analiza el siguiente texto y extrae TODOS los movimientos bancarios. Para cada movimiento devuelve:
- fecha: en formato DD/MM/YYYY
- descripcion: descripción del movimiento (sin montos)
- deposito: monto depositado/abonado (0 si es retiro)
- retiro: monto retirado/cargado (0 si es depósito)

Responde ÚNICAMENTE con un JSON válido con esta estructura exacta:
{{"movimientos": [{{"fecha": "DD/MM/YYYY", "descripcion": "...", "deposito": 0.0, "retiro": 0.0}}]}}

Si no encuentras movimientos, responde: {{"movimientos": []}}

Texto del estado de cuenta:
{texto_recortado}"""

    try:
        client = anthropic.Anthropic(api_key=api_key)
        respuesta = client.messages.create(
            model="claude-haiku-4-5-20251001",
            max_tokens=4096,
            messages=[{"role": "user", "content": prompt}]
        )
        contenido = respuesta.content[0].text.strip()

        # Extraer JSON de la respuesta
        json_match = re.search(r'\{.*\}', contenido, re.DOTALL)
        if not json_match:
            log.error("La IA no devolvió JSON válido")
            return []

        data_ia = json.loads(json_match.group())
        movimientos = []

        for mov in data_ia.get("movimientos", []):
            try:
                # Parsear fecha
                fecha_str = mov.get("fecha", "")
                for fmt in ("%d/%m/%Y", "%d/%m/%y", "%Y-%m-%d", "%d-%m-%Y"):
                    try:
                        fecha = datetime.strptime(fecha_str, fmt).date()
                        break
                    except ValueError:
                        continue
                else:
                    continue  # fecha inválida

                desc = str(mov.get("descripcion", "—")).strip() or "—"
                dep  = float(mov.get("deposito", 0) or 0)
                ret  = float(mov.get("retiro", 0) or 0)
                movimientos.append((fecha, desc, dep, ret))
            except Exception as e:
                log.debug(f"Movimiento IA inválido: {mov} — {e}")
                continue

        log.info(f"IA extrajo {len(movimientos)} movimientos")
        return movimientos

    except Exception as e:
        log.error(f"Error llamando a la API de Claude: {e}")
        return []


# ── Feedback / Registro ───────────────────────────────────────────────────────

def registrar_uso(banco: str, num_movimientos: int, archivo: str = "") -> None:
    """Registra un uso exitoso del sistema."""
    data = cargar()
    data["feedback_log"].append({
        "fecha": datetime.now().isoformat(timespec="seconds"),
        "banco": banco,
        "movimientos": num_movimientos,
        "archivo": Path(archivo).name if archivo else "",
    })
    # Mantener solo los últimos 500 registros
    if len(data["feedback_log"]) > 500:
        data["feedback_log"] = data["feedback_log"][-500:]
    data["estadisticas"]["total_archivos_procesados"] += 1
    guardar(data)


def obtener_estadisticas() -> dict:
    """Retorna un resumen de las estadísticas de aprendizaje."""
    data = cargar()
    stats = data.get("estadisticas", {}).copy()
    stats["num_correcciones"] = len(data.get("correcciones_descripcion", {}))
    stats["num_patrones_banco"] = len(data.get("patrones_banco", {}))
    stats["num_registros_log"] = len(data.get("feedback_log", []))
    stats["ia_configurada"] = bool(obtener_api_key())
    return stats


# ── Utilidad: Ventana de gestión de correcciones ─────────────────────────────

def abrir_ventana_correcciones(parent=None):
    """
    Abre una ventana Tkinter para ver y editar las correcciones aprendidas.
    Se puede llamar desde cualquier parte de la GUI.
    """
    try:
        import tkinter as tk
        from tkinter import ttk, messagebox
    except ImportError:
        return

    root = tk.Toplevel(parent) if parent else tk.Tk()
    root.title("✏️ Correcciones aprendidas")
    root.geometry("800x500")
    root.configure(bg="#0D1117")

    tk.Label(root, text="Correcciones de descripciones aprendidas",
             bg="#0D1117", fg="#E5E7EB", font=("Segoe UI", 12, "bold")).pack(pady=(12,4))
    tk.Label(root, text="El sistema aplica estas correcciones automáticamente al procesar PDFs.",
             bg="#0D1117", fg="#9CA3AF", font=("Segoe UI", 9)).pack(pady=(0,8))

    frame = tk.Frame(root, bg="#0D1117")
    frame.pack(fill="both", expand=True, padx=12, pady=4)

    cols = ("Original", "Corregido")
    tree = ttk.Treeview(frame, columns=cols, show="headings", height=14)
    for c in cols:
        tree.heading(c, text=c)
        tree.column(c, width=360, anchor="w")
    sb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=sb.set)
    tree.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")

    def _refrescar():
        tree.delete(*tree.get_children())
        for orig, corr in listar_correcciones().items():
            tree.insert("", "end", values=(orig, corr))

    _refrescar()

    btn_frame = tk.Frame(root, bg="#0D1117")
    btn_frame.pack(fill="x", padx=12, pady=8)

    def _eliminar():
        sel = tree.selection()
        if not sel:
            return
        orig = tree.item(sel[0])["values"][0]
        if messagebox.askyesno("Eliminar", f"¿Eliminar corrección para:\n'{orig}'?", parent=root):
            eliminar_correccion(orig)
            _refrescar()

    tk.Button(btn_frame, text="🗑 Eliminar seleccionada", command=_eliminar,
              bg="#7F1D1D", fg="white", relief="flat", padx=10, pady=4,
              font=("Segoe UI", 9)).pack(side="left", padx=4)

    tk.Button(btn_frame, text="✕ Cerrar", command=root.destroy,
              bg="#374151", fg="white", relief="flat", padx=10, pady=4,
              font=("Segoe UI", 9)).pack(side="right", padx=4)

    if parent:
        root.transient(parent)
        root.grab_set()
        root.wait_window()

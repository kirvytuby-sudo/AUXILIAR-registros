"""
Aplica las correcciones al archivo RAIZ pages/4_Ventas_del_Dia.py
(el que Streamlit realmente sirve, en el directorio raiz del repo).
"""
import re, sys, pathlib

ROOT_FILE = pathlib.Path(r"C:\Users\irvin_x1nk6\Desktop\pages\4_Ventas_del_Dia.py")
if not ROOT_FILE.exists():
    print(f"ERROR: no encontre el archivo en {ROOT_FILE}")
    sys.exit(1)

src = ROOT_FILE.read_text(encoding="utf-8")

# ── 1. Agregar _norm() y _match_cliente() despues de _leer_cuentas_plantilla ──
NUEVO_BLOQUE = '''

def _norm(s):
    """Normaliza nombre para comparación: mayúsculas, sin saltos de línea ni espacios extra."""
    return str(s or "").replace('\\n', ' ').strip().upper()


def _match_cliente(raw, clientes_list):
    """Mapea nombre de cliente del despacho al nombre exacto de la plantilla.
    1) Vacío → 'CONTADO' si existe, o primer cliente.
    2) Coincidencia exacta (sin distinción de mayúsculas/minúsculas).
    3) Subcadena: uno contiene al otro.
    4) Sin coincidencia → retorna el nombre original.
    """
    raw_s = str(raw or "").strip()
    raw_n = _norm(raw_s) if raw_s else ""
    if not raw_n:
        # busca CONTADO en la lista o devuelve el primero
        for nm in clientes_list:
            if _norm(nm) == "CONTADO":
                return nm
        return clientes_list[0] if clientes_list else raw_s
    # Exacto
    for nm in clientes_list:
        if _norm(nm) == raw_n:
            return nm
    # Subcadena
    for nm in clientes_list:
        nm_n = _norm(nm)
        if raw_n in nm_n or nm_n in raw_n:
            return nm
    # Sin coincidencia
    return raw_s

'''

# Insertar justo antes de def _leer_despachos
if "_norm" not in src:
    src = src.replace("def _leer_despachos(", NUEVO_BLOQUE + "def _leer_despachos(")
    print("✅ Funciones _norm y _match_cliente agregadas")
else:
    print("ℹ _norm ya existe, saltando")

# ── 2. Cambiar r[16] → r[17] y agregar _match_cliente ──────────────────────
OLD_ACUM = (
    '            fecha = str(r[0])[:10] if r[0] is not None else ""\n'
    '            cliente = str(r[16] or "").strip()\n'
    '            if not cliente or cliente.upper() == "CONTADO":\n'
    '                cliente = "CONTADO" # vacío o variante → nombre exacto de la hoja CUENTAS\n'
    '            prod = str(r[3] or "")'
)
NEW_ACUM = (
    '            fecha = str(r[0])[:10] if r[0] is not None else ""\n'
    '            cliente_raw = str(r[17] or "").strip()  # col R = Cliente\n'
    '            cliente = _match_cliente(cliente_raw, _clientes_tpl)\n'
    '            prod = str(r[3] or "")'
)
if OLD_ACUM in src:
    src = src.replace(OLD_ACUM, NEW_ACUM)
    print("✅ r[16] → r[17] corregido")
elif 'r[17]' in src:
    print("ℹ r[17] ya existe, saltando")
else:
    print("⚠️  No encontré el bloque de acumulación exacto — revisa manualmente")

# ── 3. Quitar _activos filter ────────────────────────────────────────────────
ACTIVOS_PAT = re.compile(
    r'\s*_activos\s*=\s*\[.*?\]\s*\n'     # _activos = [...]
    r'(\s*_sin_datos.*?\n)*'               # _sin_datos lines
    r'\s*if\s+_sin_datos\s*:.*?\n'
    r'\s+logs\.append.*?\n'
    r'\s*_sin_cuenta.*?\n'
    r'\s*if\s+_sin_cuenta\s*:.*?\n'
    r'\s+logs\.append.*?\n'
    r'\s*if\s+_activos\s*:.*?\n'
    r'\s+_cuentas_tpl\s*=.*?\n'
    r'\s+_clientes_tpl\s*=.*?\n'
    r'\s+logs\.append.*?\n',
    re.DOTALL
)

# Reemplazo mas simple: si _activos aparece, quitarlo y poner codigo correcto
if '_activos' in src:
    # Bloque de diagnostico que queremos tener (sin filtrado)
    DIAG_NUEVO = '''
    all_cli_despachos = sorted(set(k[1] for k in cli_day.keys() if k[1]))
    logs.append(f"  Clientes únicos en despachos ({len(all_cli_despachos)}): {', '.join(all_cli_despachos)}")
    logs.append(f"  Cuentas cargadas de plantilla ({len(_clientes_tpl)}): {', '.join(_clientes_tpl)}")

    _sin_cuenta = [cli for cli in all_cli_despachos if cli not in _clientes_tpl]
    if _sin_cuenta:
        logs.append(f"  ⚠️ En despachos pero SIN cuenta en plantilla: {', '.join(_sin_cuenta)}")
    logs.append(f"  ✅ {len(_clientes_tpl)} cliente(s) en la póliza.")
'''
    # Eliminar bloque _activos completo con regex flexible
    src = re.sub(
        r'(# ── Diagnóstico clientes.*?)'   # header comment
        r'all_cli_despachos.*?'              # old all_cli_despachos
        r'logs\.append\(f" ✅.*?\n',        # last log line
        lambda m: DIAG_NUEVO,
        src,
        flags=re.DOTALL
    )
    if '_activos' not in src:
        print("✅ Filtro _activos eliminado")
    else:
        # Intento alternativo: simplemente quitar el bloque _activos
        src = re.sub(
            r'\n    _activos = \[.*?\]\n.*?if _activos:\n.*?_cuentas_tpl = \[.*?\]\n.*?_clientes_tpl = \[.*?\]\n.*?logs\.append.*?\n',
            '\n',
            src,
            flags=re.DOTALL
        )
        print("⚠️  Intento alternativo de quitar _activos")
else:
    print("ℹ _activos no encontrado, ya fue eliminado")

ROOT_FILE.write_text(src, encoding="utf-8")
print(f"\n✅ Archivo guardado: {ROOT_FILE}")
print("Ahora ejecuta _push_root.bat")

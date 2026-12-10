#!/usr/bin/env python3
"""
Aplicar Tema - La Sanitaria
Cambia la apariencia de gui_conciliacion.py sin tocar el codigo.

Uso:
    python aplicar_tema.py                              # menu interactivo
    python aplicar_tema.py TEMAS/tema_01_navy_rosa.py   # directo
"""

import re
import sys
import shutil
from pathlib import Path
from datetime import datetime

BASE_DIR = Path(__file__).parent
GUI_FILE = BASE_DIR / "gui_conciliacion.py"
TEMAS_DIR = BASE_DIR / "TEMAS"


def cargar_tema(path):
    ns = {}
    exec(path.read_text(encoding="utf-8"), ns)
    return ns["TEMA"]


def listar_temas():
    return sorted(TEMAS_DIR.glob("tema_*.py"))


def aplicar_colores(content, colores):
    for nombre, valor in colores.items():
        content = re.sub(
            rf'({re.escape(nombre)}\s*=\s*)"[^"]+"',
            rf'\1"{valor}"',
            content,
        )
    return content


def aplicar_estilos(content, estilos):
    # 1. TNotebook.Tab configure: background y foreground
    content = re.sub(
        r'(s\.configure\("TNotebook\.Tab",\s*\n\s+background=")[^"]+(",\s+foreground=")[^"]+(")',
        rf'\g<1>{estilos["tab_bg"]}\g<2>{estilos["tab_fg"]}\g<3>',
        content, flags=re.MULTILINE,
    )

    # 2. TNotebook.Tab map: background [("selected","X"), ("active","Y")]
    content = re.sub(
        r'(s\.map\("TNotebook\.Tab",\s*\n\s+background=\[\("selected",\s+")[^"]+("\),\s+\("active",\s+")[^"]+(")',
        rf'\g<1>{estilos["tab_sel_bg"]}\g<2>{estilos["tab_act_bg"]}\g<3>',
        content, flags=re.MULTILINE,
    )

    # 3. TNotebook.Tab map: foreground [("selected","X"), ("active","Y")]
    content = re.sub(
        r'(s\.map\("TNotebook\.Tab".*?foreground=\[\("selected",\s+")[^"]+("\),\s+\("active",\s+")[^"]+(")',
        rf'\g<1>{estilos["tab_text"]}\g<2>{estilos["tab_text"]}\g<3>',
        content, flags=re.DOTALL,
    )

    # 4. Titulo.TLabel configure: background y foreground
    content = re.sub(
        r'(s\.configure\("Titulo\.TLabel",\s*\n\s+background=")[^"]+(",\s+foreground=")[^"]+(")',
        rf'\g<1>{estilos["titulo_bg"]}\g<2>{estilos["titulo_fg"]}\g<3>',
        content, flags=re.MULTILINE,
    )

    # 5. Grande.TButton configure: background y foreground
    content = re.sub(
        r'(s\.configure\("Grande\.TButton",\s*\n\s+background=")[^"]+(",\s+foreground=")[^"]+(")',
        rf'\g<1>{estilos["btn_bg"]}\g<2>{estilos["btn_fg"]}\g<3>',
        content, flags=re.MULTILINE,
    )

    # 6. _construir_launcher: tk.Frame bg
    content = re.sub(
        r'(hdr\s*=\s*tk\.Frame\(self,\s*bg=")[^"]+(")',
        rf'\g<1>{estilos["launcher_hdr"]}\g<2>',
        content,
    )

    # 7. _construir_launcher: tk.Label bg
    content = re.sub(
        r'(tk\.Label\(hdr,\s*text="AUXILIAR DE REGISTROS",\s*bg=")[^"]+(")',
        rf'\g<1>{estilos["launcher_hdr"]}\g<2>',
        content,
    )

    return content


def main():
    print()

    if not GUI_FILE.exists():
        print(f"  ERROR: No se encontro {GUI_FILE}")
        sys.exit(1)

    if len(sys.argv) > 1:
        tema_path = Path(sys.argv[1])
        if not tema_path.exists():
            tema_path = BASE_DIR / sys.argv[1]
        if not tema_path.exists():
            print(f"  ERROR: Archivo no encontrado: {sys.argv[1]}")
            sys.exit(1)
    else:
        temas = listar_temas()
        if not temas:
            print(f"  ERROR: No hay archivos tema_*.py en {TEMAS_DIR}")
            sys.exit(1)

        print("  Temas disponibles:\n")
        for i, t in enumerate(temas):
            try:
                nombre = cargar_tema(t).get("nombre", t.stem)
            except Exception:
                nombre = t.stem
            print(f"    [{i}]  {nombre}")
        print()

        try:
            idx = int(input("  Elige un numero: "))
            tema_path = temas[idx]
        except (ValueError, IndexError):
            print("  ERROR: Opcion invalida.")
            sys.exit(1)

    try:
        tema = cargar_tema(tema_path)
    except Exception as e:
        print(f"  ERROR al leer el tema: {e}")
        sys.exit(1)

    print(f"\n  -> Aplicando: {tema['nombre']}")

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = GUI_FILE.with_name(f"gui_conciliacion_BACKUP_{ts}.py")
    shutil.copy2(GUI_FILE, backup)
    print(f"  -> Backup: {backup.name}")

    try:
        content = GUI_FILE.read_text(encoding="utf-8")
        content = aplicar_colores(content, tema["colores"])
        content = aplicar_estilos(content, tema["estilos"])
        GUI_FILE.write_text(content, encoding="utf-8")
    except Exception as e:
        print(f"\n  ERROR al aplicar tema: {e}")
        print(f"  Restaurando backup...")
        shutil.copy2(backup, GUI_FILE)
        sys.exit(1)

    print(f"\n  OK - Tema '{tema['nombre']}' aplicado.")
    print(f"       Reinicia gui_conciliacion.py para ver los cambios.\n")


if __name__ == "__main__":
    main()

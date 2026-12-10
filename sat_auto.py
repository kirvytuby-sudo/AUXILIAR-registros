"""
sat_auto.py — Generación automática de Constancias y Opiniones SAT
Lee las e.firmas desde el archivo .streamlit/secrets.toml (misma estructura
que usas en Streamlit Cloud), genera los PDFs y los guarda organizados por día.

Instalación (una sola vez):
    pip install satcfdi

Configuración:
    1. Edita sat_auto_config.json  →  pon la ruta de tu carpeta de salida
    2. Crea/actualiza .streamlit/secrets.toml con tus empresas (ver ejemplo abajo)

Formato esperado en .streamlit/secrets.toml:
    [empresas.MI_RFC]
    nombre   = "Nombre Empresa"
    cer_b64  = "base64_del_cer..."
    key_b64  = "base64_del_key..."
    password = "contraseña_efirma"

Uso:
    python sat_auto.py
"""

import base64
import json
import logging
import sys
from datetime import datetime
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor, TimeoutError as FuturoTimeout

# ── Paths ──────────────────────────────────────────────────────────────────────
BASE_DIR    = Path(__file__).parent
CONFIG_PATH = BASE_DIR / "sat_auto_config.json"
SECRETS_TOML = BASE_DIR / ".streamlit" / "secrets.toml"
LOG_PATH    = BASE_DIR / "sat_auto.log"
TIMEOUT_SEG = 150

# ── Logging ────────────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-7s  %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
    handlers=[
        logging.FileHandler(LOG_PATH, encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)
log = logging.getLogger("sat_auto")


# ── Leer TOML ──────────────────────────────────────────────────────────────────
def _leer_toml(path: Path) -> dict:
    """Lee un archivo TOML. Usa tomllib (Py 3.11+) o toml como fallback."""
    try:
        import tomllib
        with open(path, "rb") as f:
            return tomllib.load(f)
    except ImportError:
        pass
    try:
        import tomli
        with open(path, "rb") as f:
            return tomli.load(f)
    except ImportError:
        pass
    try:
        import toml
        return toml.load(str(path))
    except ImportError:
        log.error("Instala 'toml': pip install toml --break-system-packages")
        sys.exit(1)


# ── Dependencia satcfdi ────────────────────────────────────────────────────────
try:
    from satcfdi.models import Signer
    from satcfdi.portal import SATPortalConstancia, SATPortalOpinionCumplimiento
    from satcfdi.exceptions import CFDIError
except ImportError:
    log.error("Falta satcfdi. Ejecuta:  pip install satcfdi")
    sys.exit(1)


def _con_timeout(fn, segundos=TIMEOUT_SEG):
    with ThreadPoolExecutor(max_workers=1) as ex:
        return ex.submit(fn).result(timeout=segundos)


def procesar_empresa(nombre: str, cer_bytes: bytes, key_bytes: bytes,
                     password: str, output_dir: Path) -> dict:
    res = {"nombre": nombre, "constancia": False, "opinion": False, "errores": []}

    # Autenticar
    try:
        signer = Signer.load(certificate=cer_bytes, key=key_bytes, password=password)
    except CFDIError:
        res["errores"].append("Llave (.key) no corresponde al certificado (.cer).")
        return res
    except ValueError:
        res["errores"].append("Contraseña de la e.firma incorrecta.")
        return res
    except Exception as exc:
        res["errores"].append(f"No se pudo leer la e.firma: {exc}")
        return res

    rfc = signer.rfc or nombre
    res["rfc"] = rfc

    # Vigencia
    try:
        vence = datetime.strptime(
            signer.certificate.get_notAfter().decode()[:14], "%Y%m%d%H%M%S"
        )
        if vence < datetime.utcnow():
            res["errores"].append(f"E.firma VENCIDA el {vence:%d/%m/%Y}.")
            return res
    except Exception:
        pass

    fecha_str = datetime.now().strftime("%Y-%m-%d")

    # Constancia de Situación Fiscal
    try:
        pdf = _con_timeout(lambda: SATPortalConstancia(signer).generar_constancia())
        if pdf and pdf[:4] == b"%PDF":
            ruta = output_dir / f"{rfc}_Constancia_{fecha_str}.pdf"
            ruta.write_bytes(pdf)
            res["constancia"] = True
            log.info(f"  ✅ {rfc} — Constancia → {ruta.name}")
        else:
            res["errores"].append("SAT no devolvió PDF válido para Constancia.")
    except FuturoTimeout:
        res["errores"].append("Timeout — el SAT tardó demasiado en Constancia.")
    except Exception as exc:
        res["errores"].append(f"Error Constancia: {exc}")

    # Opinión de Cumplimiento 32-D
    try:
        pdf = _con_timeout(
            lambda: SATPortalOpinionCumplimiento(signer).generar_opinion_cumplimiento()
        )
        if pdf and pdf[:4] == b"%PDF":
            ruta = output_dir / f"{rfc}_Opinion32D_{fecha_str}.pdf"
            ruta.write_bytes(pdf)
            res["opinion"] = True
            log.info(f"  ✅ {rfc} — Opinión 32-D → {ruta.name}")
        else:
            res["errores"].append("SAT no devolvió PDF válido para Opinión 32-D.")
    except FuturoTimeout:
        res["errores"].append("Timeout — el SAT tardó demasiado en Opinión 32-D.")
    except Exception as exc:
        res["errores"].append(f"Error Opinión 32-D: {exc}")

    return res


def main():
    log.info("=" * 60)
    log.info(f"SAT AUTO — {datetime.now():%Y-%m-%d %H:%M}")
    log.info("=" * 60)

    # ── Leer carpeta de salida desde config ────────────────────────────────────
    if not CONFIG_PATH.exists():
        log.error(f"No se encontró {CONFIG_PATH}")
        sys.exit(1)

    with open(CONFIG_PATH, encoding="utf-8") as f:
        config = json.load(f)

    carpeta_salida = Path(config["carpeta_salida"])
    fecha_hoy      = datetime.now().strftime("%Y-%m-%d")
    output_dir     = carpeta_salida / fecha_hoy          # subcarpeta por día
    output_dir.mkdir(parents=True, exist_ok=True)
    log.info(f"Carpeta del día: {output_dir}")

    # ── Leer e.firmas desde .streamlit/secrets.toml ───────────────────────────
    if not SECRETS_TOML.exists():
        log.error(f"No se encontró {SECRETS_TOML}")
        log.error("Crea el archivo con la misma estructura que tienes en Streamlit Cloud.")
        sys.exit(1)

    secrets = _leer_toml(SECRETS_TOML)
    empresas_secrets = secrets.get("empresas", {})

    if not empresas_secrets:
        log.warning("No hay empresas en secrets.toml  ([empresas.RFC] ...).")
        return

    log.info(f"Empresas encontradas: {len(empresas_secrets)}")

    # ── Procesar cada empresa ──────────────────────────────────────────────────
    resumen = []
    for rfc, datos in empresas_secrets.items():
        nombre = datos.get("nombre", rfc)
        log.info(f"\n▶ {nombre}  ({rfc})")

        try:
            cer_bytes = base64.b64decode(datos["cer_b64"])
            key_bytes = base64.b64decode(datos["key_b64"])
            password  = datos.get("password", "")
        except KeyError as k:
            log.error(f"  ❌ Falta campo {k} en secrets.toml para {rfc}.")
            resumen.append({"nombre": nombre, "errores": [f"Falta {k} en secrets.toml"]})
            continue
        except Exception as exc:
            log.error(f"  ❌ Error leyendo datos de {rfc}: {exc}")
            continue

        r = procesar_empresa(nombre, cer_bytes, key_bytes, password, output_dir)
        resumen.append(r)
        for err in r.get("errores", []):
            log.warning(f"  ⚠  {err}")

    # ── Resumen ────────────────────────────────────────────────────────────────
    log.info("\n" + "=" * 60)
    total = len(resumen)
    ok    = sum(1 for r in resumen if r.get("constancia") and r.get("opinion"))
    log.info(f"Completadas: {ok}/{total}  |  PDFs en: {output_dir}")
    if total - ok:
        log.info("Con errores:")
        for r in resumen:
            if r.get("errores"):
                log.info(f"  • {r['nombre']}: {'; '.join(r['errores'])}")
    log.info("=" * 60)


if __name__ == "__main__":
    main()

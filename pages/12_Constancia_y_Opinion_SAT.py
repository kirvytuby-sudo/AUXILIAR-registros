"""
pages/12_Constancia_y_Opinion_SAT.py — Módulo Constancia y Opinión SAT
Genera con un solo botón, para una o varias empresas:
  · Constancia de Situación Fiscal (CSF)
  · Opinión de Cumplimiento de Obligaciones Fiscales (32-D)
Se autentica en el portal del SAT con la e.firma (FIEL): .cer + .key + contraseña.

Las e.firmas pueden guardarse de forma segura en los SECRETS de Streamlit Cloud
(cifrados, privados, NUNCA en el repositorio) para no subirlas cada vez.
Si existe `app_password` en los Secrets, la página pide esa clave para entrar.
"""
import streamlit as st
import re
import base64
import zipfile
import secrets as _secrets_mod
from io import BytesIO
from datetime import datetime
from concurrent.futures import ThreadPoolExecutor, TimeoutError as FuturoTimeout

st.set_page_config(
    page_title="Constancia y Opinión SAT | Auxiliar de Registros",
    page_icon="🏛️",
    layout="wide",
)

# ─── Estilos (tema azul corporativo) ──────────────────────────────────────────
import _theme
import _auth as _auth_mod
_theme.aplicar_header("🏛️ Constancia y Opinión SAT", "Genera Constancia Fiscal y Opinión 32-D con e.firma")
# ─── Dependencia satcfdi ──────────────────────────────────────────────────────
try:
    from satcfdi.models import Signer
    from satcfdi.portal import SATPortalConstancia, SATPortalOpinionCumplimiento
    from satcfdi.exceptions import CFDIError
except ImportError:
    st.error("Falta la librería **satcfdi**. Agrega `satcfdi` a `requirements.txt` "
             "y reinicia la app para usar este módulo.")
    st.stop()

RFC_RE = re.compile(r"[A-ZÑ&]{3,4}\d{6}[A-Z0-9]{3}", re.IGNORECASE)
TIMEOUT_SEG = 150  # tiempo máximo por documento


def _get_secret(clave, default=None):
    """Lee un secret de Streamlit sin tronar si no hay archivo de secrets."""
    try:
        return st.secrets.get(clave, default)
    except Exception:
        return default



# ─── Supabase helpers ─────────────────────────────────────────────────────────
def _sb_url() -> str:
    """Devuelve el URL de Supabase o cadena vacía si no está configurado."""
    try:
        return st.secrets["supabase"]["url"] or ""
    except Exception:
        return ""


def _sb_configurado() -> bool:
    """True solo si todos los secrets de Supabase están presentes y el URL parece válido."""
    url = _sb_url()
    return bool(url and url.startswith("https://") and ".supabase." in url)


@st.cache_resource(ttl=60)
def _sb_client():
    if not _sb_configurado():
        return None
    try:
        from supabase import create_client
        return create_client(
            st.secrets["supabase"]["url"],
            st.secrets["supabase"]["key"],
        )
    except Exception:
        return None


def _sb_fernet():
    try:
        from cryptography.fernet import Fernet
        return Fernet(st.secrets["supabase"]["enc_key"].encode())
    except Exception:
        return None


@st.cache_data(ttl=30)
def _sb_load_empresas():
    """Carga todas las empresas de Supabase y las devuelve como dict."""
    if not _sb_configurado():
        return {}
    sb = _sb_client()
    f  = _sb_fernet()
    if not sb or not f:
        return {}
    try:
        rows = sb.table("empresas").select("*").execute().data or []
    except Exception:
        return {}
    result = {}
    for row in rows:
        rfc = row["rfc"]
        try:
            import base64 as _b64
            cer_bytes = f.decrypt(row["cer_enc"].encode())
            key_bytes = f.decrypt(row["key_enc"].encode())
            pwd       = f.decrypt(row["pwd_enc"].encode()).decode()
            result[rfc] = {
                "nombre": row.get("nombre", rfc),
                "cer_b64": _b64.b64encode(cer_bytes).decode(),
                "key_b64": _b64.b64encode(key_bytes).decode(),
                "password": pwd,
            }
        except Exception:
            pass
    return result


def _sb_save_empresa(rfc, nombre, cer_bytes, key_bytes, pwd, vigencia, tipo):
    if not _sb_configurado():
        st.error(
            "⚙️ **Supabase no está configurado correctamente.** "
            "Verifica que en Secrets exista `[supabase]` con `url`, `key` y `enc_key`. "
            f"URL actual: `{_sb_url() or '(vacío)'}`"
        )
        return False
    sb = _sb_client()
    f  = _sb_fernet()
    if not sb or not f:
        st.error("No se pudo crear el cliente de Supabase. Revisa `url` y `key` en Secrets.")
        return False
    try:
        _pwd_b = pwd.encode() if isinstance(pwd, str) else (pwd or b"")
        sb.table("empresas").upsert({
            "rfc":     rfc,
            "nombre":  nombre,
            "cer_enc": f.encrypt(cer_bytes).decode(),
            "key_enc": f.encrypt(key_bytes).decode(),
            "pwd_enc": f.encrypt(_pwd_b).decode(),
            "vigencia": vigencia.strftime("%d/%m/%Y") if hasattr(vigencia, "strftime") else str(vigencia or ""),
            "tipo":    tipo or "",
        }).execute()
        return True
    except Exception as _e:
        _msg = str(_e)
        if "Name or service not known" in _msg or "getaddrinfo" in _msg or "Errno -2" in _msg:
            st.error(
                "🌐 **No se puede conectar a Supabase** — fallo de DNS. "
                "El URL configurado en Secrets no existe o es incorrecto. "
                f"URL actual: `{_sb_url()}` — "
                "Verifica en **Supabase → Project Settings → API → Project URL**."
            )
        elif "invalid_api_key" in _msg or "401" in _msg:
            st.error("🔑 **API key de Supabase inválida.** Copia la `anon public key` "
                     "desde Supabase → Project Settings → API.")
        elif "relation" in _msg and "does not exist" in _msg:
            st.error("🗄️ **La tabla `empresas` no existe en Supabase.** "
                     "Créala con: `rfc text, nombre text, cer_enc text, key_enc text, "
                     "pwd_enc text, vigencia text, tipo text` (rfc como primary key).")
        else:
            st.error(f"❌ Error guardando en Supabase: {_e}")
        return False


def _sb_delete_empresa(rfc):
    sb = _sb_client()
    if not sb:
        st.error("Supabase no configurado en Secrets.")
        return False
    try:
        sb.table("empresas").delete().eq("rfc", rfc).execute()
        _sb_load_empresas.clear()
        return True
    except Exception as _e:
        st.error(f"Error borrando de Supabase: {_e}")
        return False


@st.cache_resource(ttl=300)
def _sb_reachable() -> bool:
    """Prueba resolución DNS del host de Supabase. Cachea 5 min para no bloquear en cada rerun."""
    if not _sb_configurado():
        return False
    try:
        import socket
        from urllib.parse import urlparse
        host = urlparse(_sb_url()).hostname or ""
        socket.getaddrinfo(host, 443, proto=socket.IPPROTO_TCP)
        return True
    except Exception:
        return False


_USE_SUPABASE = bool(_sb_reachable() and _sb_fernet())

def _correo_actual():
    """Correo del usuario que inició sesión en la app (si la app es privada)."""
    try:
        u = getattr(st, "user", None)
        correo = getattr(u, "email", None) if u is not None else None
        if not correo:
            u = getattr(st, "experimental_user", None)
            correo = getattr(u, "email", None) if u is not None else None
        return (correo or "").strip().lower()
    except Exception:
        return ""


# ─── Candado 1: lista de correos autorizados (solo KIRVY la edita en Secrets) ──
_correos_aut = _get_secret("correos_autorizados")
if _correos_aut:
    _correo = _correo_actual()
    _lista = [str(c).strip().lower() for c in _correos_aut]
    if not _correo or _correo not in _lista:
        if _correo:
            st.markdown(f'<div class="err-box">⛔ El correo <b>{_correo}</b> no está '
                        'autorizado para usar este módulo. Pide al administrador '
                        'que agregue tu correo a la lista de autorizados.</div>',
                        unsafe_allow_html=True)
        else:
            st.markdown('<div class="warn-box">⚠️ No se pudo identificar tu correo. '
                        'Este módulo requiere que la app sea <b>privada</b> y que '
                        'inicies sesión con tu correo invitado.</div>',
                        unsafe_allow_html=True)
        st.stop()

# ─── Candado 2: usuarios con contraseña ───────────────────────────────────────
# Secrets esperados (en .streamlit/secrets.toml o Streamlit Cloud Secrets):
#
#   [sat_users.kirvy]
#   name = "KIRVY"
#   password_hash = "<salt>:<pbkdf2_hex>"   # generado con generar_hash_sat.py
#
#   [sat_users.contador]
#   name = "Contador"
#   password_hash = "<salt>:<pbkdf2_hex>"
#
# Si no existe la sección [sat_users], el candado se omite (modo desarrollo).

# ── Autenticación unificada ───────────────────────────────────────────────────
_auth_user, _auth_name, _es_admin = _auth_mod.require_login("Constancia SAT")
_sat_users = _auth_mod._get_sat_users()

if _es_admin:
    with st.sidebar:
        st.markdown("---")
        st.markdown("**⚙️ Administración**")

        with st.expander("👥 Usuarios con acceso"):
            if _sat_users:
                for _uname, _udata in _sat_users.items():
                    _udisp = (_udata.get("name", _uname.upper())
                              if isinstance(_udata, dict) else _uname.upper())
                    st.markdown(f"• **{_udisp}** — `{_uname}`")
            else:
                st.caption("Sin usuarios registrados.")

        with st.expander("🗑️ Quitar usuario"):
            if _sat_users:
                _unames = [u for u in _sat_users if u != "kirvy"]
                if _unames:
                    _usel = st.selectbox("Usuario a quitar", _unames, key="adm_quitar_sel")
                    if st.button("Generar Secrets sin este usuario",
                                 key="btn_quitar", type="primary"):
                        _restantes = {k: v for k, v in _sat_users.items() if k != _usel}
                        _lineas = []
                        for _un, _ud in _restantes.items():
                            _lineas.append(f"[sat_users.{_un}]")
                            if isinstance(_ud, dict):
                                for _k, _v in _ud.items():
                                    _lineas.append(f'{_k} = "{_v}"')
                            _lineas.append("")
                        st.session_state["adm_quitar_toml"] = "\n".join(_lineas).strip()
                        st.session_state["adm_quitar_nombre"] = _usel
                    if st.session_state.get("adm_quitar_toml"):
                        _qn = st.session_state["adm_quitar_nombre"]
                        st.warning(f"Reemplaza la sección `sat_users` en Secrets para quitar a **{_qn}**:")
                        st.code(st.session_state["adm_quitar_toml"], language="toml")
                        if st.button("✔ Listo, ya lo actualicé", key="btn_quitar_done"):
                            del st.session_state["adm_quitar_toml"]
                            del st.session_state["adm_quitar_nombre"]
                            st.rerun()
                else:
                    st.caption("No hay otros usuarios que quitar.")
            else:
                st.caption("Sin usuarios registrados.")

        with st.expander("➕ Crear usuario"):
            adm_nombre  = st.text_input("Nombre", key="adm_nombre")
            adm_usuario = st.text_input("Usuario", key="adm_usuario")
            adm_pwd     = st.text_input("Contraseña", type="password", key="adm_pwd")
            if st.button("Generar acceso", key="adm_gen", type="primary"):
                if all([adm_nombre.strip(), adm_usuario.strip(), adm_pwd]):
                    _sa = _secrets_mod.token_hex(16)
                    _ha = f"{_sa}:{_auth_mod._pw_hash(adm_pwd, _sa)}"
                    st.session_state["adm_toml"] = (
                        f"[sat_users.{adm_usuario.strip().lower()}]\n"
                        f'name = "{adm_nombre.strip()}"\n'
                        f'password_hash = "{_ha}"'
                    )
                else:
                    st.error("Completa todos los campos.")
        if st.session_state.get("adm_toml"):
            st.markdown("**Copia en Secrets de Streamlit Cloud:**")
            st.code(st.session_state["adm_toml"], language="toml")
            if st.button("✔ Listo, ya lo agregué", key="adm_done"):
                del st.session_state["adm_toml"]
                st.rerun()

# Solicitudes pendientes — solo admin
if _es_admin:
    _pendientes = _auth_mod._get_pendientes()["lista"]
    if _pendientes:
        st.warning(f"📬 **{len(_pendientes)} solicitud(es) de acceso pendiente(s)**")
        for _i, _req in enumerate(list(_pendientes)):
            with st.expander(f"👤 {_req['nombre']} — @{_req['usuario']} — {_req['fecha']}"):
                st.code(
                    f"[sat_users.{_req['usuario']}]\n"
                    f"name = \"{_req['nombre']}\"\n"
                    f"password_hash = \"{_req['password_hash']}\"",
                    language="toml",
                )
                st.caption("Copia el bloque y agrégalo a Settings → Secrets, luego aprueba.")
                _ca, _cb = st.columns(2)
                with _ca:
                    if st.button("✅ Aprobar — ya lo agregué", key=f"apr_{_i}",
                                 type="primary", use_container_width=True):
                        _auth_mod._get_pendientes()["lista"].remove(_req)
                        st.success(f"✅ Usuario '{_req['usuario']}' aprobado.")
                        st.rerun()
                with _cb:
                    if st.button("❌ Rechazar", key=f"rec_{_i}", use_container_width=True):
                        _auth_mod._get_pendientes()["lista"].remove(_req)
                        st.info(f"Solicitud de {_req['nombre']} rechazada.")
                        st.rerun()

st.markdown("""
<div class="priv-note">🔒 <b>Privacidad:</b> las e.firmas guardadas viven cifradas en los
<b>Secrets</b> de Streamlit Cloud (nunca en GitHub). Las que subas manualmente solo se usan
en memoria durante esta sesión.</div>
""", unsafe_allow_html=True)


# ─── Utilidades ───────────────────────────────────────────────────────────────
def _stem(nombre: str) -> str:
    base = nombre.rsplit("/", 1)[-1]
    return base.rsplit(".", 1)[0].strip().lower()


def _info_cer(cer_bytes: bytes):
    """Lee el .cer y regresa (rfc, razon_social, vigencia_fin, tipo)."""
    from satcfdi.models import Certificate
    cert = Certificate.load_certificate(cer_bytes)
    rfc = (cert.rfc or "").upper()
    nombre = cert.legal_name or ""
    not_after = cert.certificate.get_notAfter()  # b'AAAAMMDDHHMMSSZ'
    vig = datetime.strptime(not_after.decode()[:14], "%Y%m%d%H%M%S")
    tipo = str(cert.type.name) if cert.type else "?"
    return rfc, nombre, vig, tipo


def _emparejar(cers: dict, keys: dict):
    """Empareja archivos .key con .cer: por nombre idéntico, por RFC en el
    nombre del .key, o por orden. Regresa lista de dicts."""
    pares, usados = [], set()

    def _tomar(cer_nombre, key_nombre):
        usados.add(cer_nombre)
        pares.append({"cer": cer_nombre, "key": key_nombre})

    for key_nombre in keys:
        ks = _stem(key_nombre)
        # 1) mismo nombre base
        match = next((c for c in cers if c not in usados and _stem(c) == ks), None)
        # 2) RFC del cer aparece en el nombre del key
        if not match:
            m = RFC_RE.search(ks.upper())
            rfc_key = m.group(0).upper() if m else None
            if rfc_key:
                match = next((c for c in cers if c not in usados
                              and cers[c]["rfc"] == rfc_key), None)
        # 3) primer cer libre
        if not match:
            match = next((c for c in cers if c not in usados), None)
        if match:
            _tomar(match, key_nombre)
    return pares


def _con_timeout(fn, segundos):
    """Ejecuta fn() con límite de tiempo; el portal del SAT a veces se cuelga."""
    with ThreadPoolExecutor(max_workers=1) as ex:
        fut = ex.submit(fn)
        return fut.result(timeout=segundos)


def _descargar_documentos(cer_bytes, key_bytes, password):
    """Autentica con la e.firma y descarga (constancia, opinion).
    Regresa dict con resultados y errores por documento."""
    res = {"rfc": None, "nombre": None,
           "constancia": None, "err_constancia": None,
           "opinion": None, "err_opinion": None, "err_general": None}
    try:
        signer = Signer.load(certificate=cer_bytes, key=key_bytes, password=password)
    except CFDIError:
        res["err_general"] = "El archivo .key NO corresponde a este .cer (llave y certificado no coinciden)."
        return res
    except ValueError:
        res["err_general"] = "Contraseña de la e.firma incorrecta (no se pudo abrir el .key)."
        return res
    except Exception as e:
        res["err_general"] = f"No se pudo leer la e.firma: {e}"
        return res

    res["rfc"] = signer.rfc
    res["nombre"] = signer.legal_name or ""

    # Vigencia
    try:
        vence = datetime.strptime(signer.certificate.get_notAfter().decode()[:14], "%Y%m%d%H%M%S")
        if vence < datetime.utcnow():
            res["err_general"] = f"La e.firma está VENCIDA (venció el {vence:%d/%m/%Y}). Renuévala en el SAT."
            return res
    except Exception:
        pass

    # 1) Constancia de Situación Fiscal
    try:
        pdf = _con_timeout(lambda: SATPortalConstancia(signer).generar_constancia(), TIMEOUT_SEG)
        if pdf and pdf[:4] == b"%PDF":
            res["constancia"] = pdf
        else:
            res["err_constancia"] = "El SAT no regresó un PDF válido (intenta de nuevo en unos minutos)."
    except FuturoTimeout:
        res["err_constancia"] = "El portal del SAT tardó demasiado (timeout). Intenta más tarde."
    except AssertionError:
        res["err_constancia"] = "El portal del SAT rechazó la sesión (¿e.firma revocada o portal en mantenimiento?)."
    except Exception as e:
        res["err_constancia"] = f"Error del portal SAT: {e}"

    # 2) Opinión de Cumplimiento 32-D
    try:
        pdf = _con_timeout(lambda: SATPortalOpinionCumplimiento(signer).generar_opinion_cumplimiento(), TIMEOUT_SEG)
        if pdf and pdf[:4] == b"%PDF":
            res["opinion"] = pdf
        else:
            res["err_opinion"] = "El SAT no regresó un PDF válido de la opinión (intenta de nuevo)."
    except FuturoTimeout:
        res["err_opinion"] = "El portal del SAT tardó demasiado (timeout). Intenta más tarde."
    except AssertionError:
        res["err_opinion"] = "El portal del SAT rechazó la sesión para la opinión 32-D."
    except Exception as e:
        res["err_opinion"] = f"Error del portal SAT: {e}"

    return res


empresas = []          # lista final: guardadas seleccionadas + subidas manualmente
toml_empresas = {}     # para el generador de Secrets (solo manuales)

# ─── 0. Empresas guardadas en Secrets ─────────────────────────────────────────
import efirma_boveda as _bov

_guardadas = dict(_sb_load_empresas() if _USE_SUPABASE else (_get_secret("empresas", {}) or {}))
_guardadas.update(st.session_state.get("boveda_empresas", {}))   # las abiertas desde el archivo .efirmas

# ─── 0a. Bóveda: UN archivo cifrado + UNA clave (la forma más fácil de guardar) ─
with st.expander("🔑 Abrir mi bóveda de e.firmas (archivo .efirmas + clave maestra)",
                 expanded=not _guardadas):
    st.caption("Si ya guardaste tus e.firmas en un archivo **.efirmas**, súbelo y escribe tu clave maestra: "
               "se cargan todas las empresas con sus contraseñas, sin subir .cer/.key uno por uno.")
    _bv_c1, _bv_c2 = st.columns([3, 2])
    with _bv_c1:
        _bv_file = st.file_uploader("Archivo .efirmas", type=["efirmas"], key="bv_file")
    with _bv_c2:
        _bv_clave = st.text_input("Clave maestra", type="password", key="bv_clave")
    if st.button("🔓 Abrir bóveda", key="bv_abrir", disabled=not (_bv_file and _bv_clave)):
        try:
            _abiertas = _bov.abrir(_bv_file.getvalue(), _bv_clave)
            st.session_state["boveda_empresas"] = _abiertas
            st.session_state["boveda_clave"] = _bv_clave
            st.rerun()
        except ValueError as _e:
            st.error(str(_e))
    if st.session_state.get("boveda_empresas"):
        st.success(f"✅ Bóveda abierta: {len(st.session_state['boveda_empresas'])} empresa(s).")

if _guardadas:
    st.subheader("🔐 Empresas guardadas")
    st.caption("Marca las empresas y genera. (Vienen de tu bóveda, de los Secrets o de la base de datos.)")

    # ── Pasar todas las guardadas a la bóveda (.efirmas) ─────────────────────
    with st.expander(f"📦 Pasar estas {len(_guardadas)} empresa(s) a mi bóveda (archivo .efirmas)"):
        st.caption("Crea un solo archivo cifrado con todas las empresas guardadas, con la clave maestra que elijas.")
        _pb1 = st.text_input("Clave maestra (mínimo 6 caracteres)", type="password", key="pb_k1")
        _pb2 = st.text_input("Repite la clave maestra", type="password", key="pb_k2")
        if _pb1 and (_pb1 != _pb2 or len(_pb1) < 6):
            st.warning("Las claves no coinciden o son muy cortas.")
        elif _pb1:
            _pq = {k: {"nombre": str(v.get("nombre", k)), "cer_b64": v["cer_b64"],
                       "key_b64": v["key_b64"], "password": v.get("password", "")}
                   for k, v in _guardadas.items() if v.get("cer_b64") and v.get("key_b64")}
            st.download_button(f"📥 Descargar bóveda ({len(_pq)} empresa(s))",
                               data=_bov.empaquetar(_pq, _pb1), file_name="MIS_EFIRMAS.efirmas",
                               mime="application/octet-stream", type="primary", key="pb_dl")

    # ── Seleccionar / Deseleccionar todos ────────────────────────────────────
    _claves_ord = sorted(_guardadas.keys())
    _todos_marcados = all(st.session_state.get(f"sec_{c}", True) for c in _claves_ord)
    _col_sel, _ = st.columns([2, 6])
    with _col_sel:
        if _todos_marcados:
            if st.button("☑️ Deseleccionar todos", key="btn_desel_todos", use_container_width=True):
                for _c in _claves_ord:
                    st.session_state[f"sec_{_c}"] = False
                st.rerun()
        else:
            if st.button("✅ Seleccionar todos", key="btn_sel_todos", use_container_width=True):
                for _c in _claves_ord:
                    st.session_state[f"sec_{_c}"] = True
                st.rerun()

    for clave_emp in _claves_ord:
        datos = _guardadas[clave_emp]
        try:
            cer_b = base64.b64decode(datos["cer_b64"])
            key_b = base64.b64decode(datos["key_b64"])
            rfc, nombre, vig, tipo = _info_cer(cer_b)
        except Exception as e:
            st.markdown(f'<div class="err-box">❌ <b>{clave_emp}</b>: datos mal guardados en Secrets ({e})</div>',
                        unsafe_allow_html=True)
            continue
        c1, c2 = st.columns([1, 8])
        with c1:
            usar = st.checkbox(" ", value=True, key=f"sec_{clave_emp}",
                               label_visibility="collapsed")
        with c2:
            st.markdown(f"""
            <div class="emp-card">
                <div class="rfc">🏢 {rfc}</div>
                <div class="name">{nombre or datos.get('nombre', clave_emp)}</div>
                <div class="vig">vigente hasta {vig:%d/%m/%Y}</div>
            </div>""", unsafe_allow_html=True)
        if usar:
            empresas.append({"cer": cer_b, "key": key_b,
                             "pwd": datos.get("password", ""),
                             "rfc": rfc, "nombre": nombre})

    # ── Botón rápido: generar solo las empresas marcadas ─────────────────────
    _claves_marcadas = [c for c in sorted(_guardadas.keys())
                        if st.session_state.get(f"sec_{c}", True)]
    _sin_pwd_g = [c for c in _claves_marcadas
                  if not _guardadas[c].get("password")]
    if _sin_pwd_g:
        st.caption(f"⚠️ Falta contraseña guardada en Secrets para: {', '.join(_sin_pwd_g)}")
    _n_sel = len(_claves_marcadas)
    _btn_label = (f"🤖  GENERAR  —  {_n_sel} empresa{'s' if _n_sel != 1 else ''}"
                  if _n_sel else "🤖  GENERAR  —  (ninguna seleccionada)")
    if st.button(
        _btn_label,
        type="primary", use_container_width=True,
        key="btn_auto_todas", disabled=(bool(_sin_pwd_g) or _n_sel == 0)
    ):
        _auto_list = []
        for _k in _claves_marcadas:
            _d = _guardadas[_k]
            try:
                _cb = base64.b64decode(_d["cer_b64"])
                _kb = base64.b64decode(_d["key_b64"])
                _r2, _n2, _v2, _t2 = _info_cer(_cb)
                _auto_list.append({"cer": _cb, "key": _kb,
                                   "pwd": _d.get("password", ""),
                                   "rfc": _r2, "nombre": _n2})
            except Exception as _ex:
                st.error(f"Error leyendo {_k}: {_ex}")
        if _auto_list:
            _res_auto = []
            _bar_auto = st.progress(0.0, text="Conectando con el SAT…")
            for _ia, _ea in enumerate(_auto_list):
                _bar_auto.progress(
                    _ia / len(_auto_list),
                    text=f"🏢 {_ea['rfc']} — generando documentos…")
                _ra = _descargar_documentos(_ea["cer"], _ea["key"], _ea["pwd"])
                _ra["rfc"] = _ra["rfc"] or _ea["rfc"]
                _ra["nombre"] = _ra["nombre"] or _ea["nombre"]
                _res_auto.append(_ra)
            _bar_auto.progress(1.0, text="✅ Terminado")
            st.session_state["sat_resultados"] = _res_auto
            st.session_state["sat_timestamp"] = datetime.now().strftime("%Y%m%d_%H%M")
            st.rerun()
    st.markdown("#### 🗑️ Quitar empresa guardada")
    _emp_claves_del = sorted(_guardadas.keys())
    _col_qsel, _col_qbtn = st.columns([3, 1])
    with _col_qsel:
        _esel = st.selectbox(
            "Empresa", _emp_claves_del, key="del_emp_sel",
            format_func=lambda k: f"{k}  —  {str(_guardadas[k].get('nombre', k))[:50]}",
            label_visibility="collapsed"
        )
    with _col_qbtn:
        if st.button("🗑️ Quitar", key="btn_del_emp",
                     use_container_width=True, type="primary"):
            if _esel in st.session_state.get("boveda_empresas", {}):
                st.session_state["boveda_empresas"].pop(_esel, None)
                st.info("Se quitó de la sesión. Para quitarla del archivo, vuelve a guardar la bóveda "
                        "(sección «Guardar en mi bóveda»).")
                st.rerun()
            elif _USE_SUPABASE:
                if _sb_delete_empresa(_esel):
                    st.success(f"✅ Empresa {_esel} eliminada.")
                    st.rerun()
            else:
                _restantes_emp = {k: v for k, v in _guardadas.items() if k != _esel}
                if _restantes_emp:
                    _lineas_emp = []
                    for _ek, _ed in _restantes_emp.items():
                        _lineas_emp.append(f"[empresas.{_ek}]")
                        if isinstance(_ed, dict):
                            for _ek2, _ev2 in _ed.items():
                                _lineas_emp.append(f'  {_ek2} = "{_ev2}"')
                        _lineas_emp.append("")
                    st.session_state["del_emp_toml"] = "\n".join(_lineas_emp).strip()
                else:
                    st.session_state["del_emp_toml"] = ""
                st.session_state["del_emp_nombre"] = _esel
    if not _USE_SUPABASE and "del_emp_toml" in st.session_state:
        _qen = st.session_state.get("del_emp_nombre", "")
        _toml_del = st.session_state["del_emp_toml"]
        if _toml_del:
            st.warning(
                f"Reemplaza **toda** la sección `[empresas]` en "
                f"Settings → Secrets con este bloque para borrar **{_qen}**:"
            )
            st.code(_toml_del, language="toml")
        else:
            st.warning(
                f"Al borrar **{_qen}** no quedan más empresas. "
                "Elimina **toda** la sección `[empresas]` de Settings → Secrets."
            )
        if st.button("✔ Listo, ya lo actualicé en Secrets",
                     key="btn_del_emp_done"):
            del st.session_state["del_emp_toml"]
            st.session_state.pop("del_emp_nombre", None)
            st.rerun()
    st.divider()

# ─── 1. Carga manual de e.firmas ──────────────────────────────────────────────
titulo_manual = "➕ Agregar otras empresas (subir .cer y .key)" if _guardadas \
                else "1️⃣ Sube las e.firmas (.cer y .key)"
st.subheader(titulo_manual)
st.caption("Puedes subir los archivos de **varias empresas a la vez** — se emparejan solos.")

archivos = st.file_uploader(
    "Arrastra aquí los .cer y .key de todas las empresas",
    type=["cer", "key"], accept_multiple_files=True, key="efirmas",
)

cers, keys = {}, {}
for f in archivos or []:
    data = f.getvalue()
    if f.name.lower().endswith(".cer"):
        try:
            rfc, nombre, vig, tipo = _info_cer(data)
            cers[f.name] = {"bytes": data, "rfc": rfc, "nombre": nombre, "vig": vig, "tipo": tipo}
        except Exception:
            st.markdown(f'<div class="err-box">❌ No se pudo leer <b>{f.name}</b> — ¿es un .cer válido?</div>',
                        unsafe_allow_html=True)
    else:
        keys[f.name] = data

# Avisos de certificados CSD (sello) en lugar de FIEL
for nombre_c, info in cers.items():
    if info["tipo"].upper() == "CSD":
        st.markdown(
            f'<div class="warn-box">⚠️ <b>{nombre_c}</b> es un certificado de <b>sello (CSD)</b>, '
            f'no la e.firma (FIEL). El portal del SAT solo acepta la <b>e.firma</b>.</div>',
            unsafe_allow_html=True)

pares = _emparejar(cers, keys) if (cers and keys) else []

# ─── 2. Empresas detectadas manualmente y contraseñas ─────────────────────────
if pares:
    st.subheader("2️⃣ Empresas detectadas")
    misma_pwd = False
    if len(pares) > 1:
        misma_pwd = st.checkbox("Usar la misma contraseña para todas las empresas")
    pwd_comun = st.text_input("Contraseña de la e.firma (todas)", type="password",
                              key="pwd_comun") if misma_pwd else None

    for i, par in enumerate(pares):
        info = cers[par["cer"]]
        c1, c2 = st.columns([3, 2])
        with c1:
            st.markdown(f"""
            <div class="emp-card">
                <div class="rfc">🏢 {info['rfc'] or '(RFC no leído)'}</div>
                <div class="name">{info['nombre']}</div>
                <div class="vig">📜 {par['cer']} &nbsp;·&nbsp; 🔑 {par['key']}
                     &nbsp;·&nbsp; vigente hasta {info['vig']:%d/%m/%Y}</div>
            </div>""", unsafe_allow_html=True)
        with c2:
            pwd = pwd_comun if misma_pwd else st.text_input(
                f"Contraseña e.firma — {info['rfc']}", type="password", key=f"pwd_{i}")
        empresas.append({"cer": info["bytes"], "key": keys[par["key"]],
                         "pwd": pwd or "", "rfc": info["rfc"], "nombre": info["nombre"]})
        toml_empresas[info["rfc"]] = {"nombre": info["nombre"],
                                      "cer": info["bytes"], "key": keys[par["key"]],
                                      "pwd": pwd or ""}

    faltan_key = [c for c in cers if c not in {p["cer"] for p in pares}]
    for c in faltan_key:
        st.markdown(f'<div class="warn-box">⚠️ <b>{c}</b> no tiene archivo .key — súbelo para incluir esta empresa.</div>',
                    unsafe_allow_html=True)
elif cers and not keys:
    st.info("Ya subiste los .cer — ahora falta el archivo **.key** de cada empresa.")
elif keys and not cers:
    st.info("Ya subiste los .key — ahora falta el archivo **.cer** de cada empresa.")

# ─── 2.5 Generador de Secrets (guardar para siempre) ──────────────────────────
if toml_empresas:
    with st.expander("💾 Guardar en mi bóveda (archivo cifrado) — lo más fácil", expanded=True):
        st.markdown("Se crea **un solo archivo `.efirmas`** con todas tus empresas (cifrado con una clave maestra "
                    "que tú eliges). La próxima vez solo subes ese archivo y escribes la clave. "
                    "Guárdalo donde quieras (PC, USB, tu correo): sin la clave no sirve.")
        _bv_k1 = st.text_input("Clave maestra (mínimo 6 caracteres)", type="password", key="bv_nueva1")
        _bv_k2 = st.text_input("Repite la clave maestra", type="password", key="bv_nueva2")
        _sin_pwd_bv = [r for r, d in toml_empresas.items() if not d["pwd"]]
        if _sin_pwd_bv:
            st.caption(f"⚠️ Sin contraseña de e.firma: {', '.join(_sin_pwd_bv)} (se guardarán sin contraseña).")
        if _bv_k1 and _bv_k1 != _bv_k2:
            st.warning("Las claves no coinciden.")
        elif _bv_k1 and len(_bv_k1) < 6:
            st.warning("La clave maestra debe tener al menos 6 caracteres.")
        elif _bv_k1:
            _paquete = {k: dict(v) for k, v in st.session_state.get("boveda_empresas", {}).items()}
            for _r, _d in toml_empresas.items():
                _paquete[_r] = {"nombre": _d["nombre"],
                                "cer_b64": base64.b64encode(_d["cer"]).decode(),
                                "key_b64": base64.b64encode(_d["key"]).decode(),
                                "password": _d["pwd"]}
            st.download_button(f"📥 Descargar mi bóveda ({len(_paquete)} empresa(s))",
                               data=_bov.empaquetar(_paquete, _bv_k1),
                               file_name="MIS_EFIRMAS.efirmas", mime="application/octet-stream",
                               type="primary", key="bv_dl")
            st.caption("Guarda ese archivo. Si ya tenías una bóveda abierta, este archivo nuevo incluye las anteriores.")
    with st.expander("☁️ Guardar en Secrets / base de datos (opción avanzada)"):
        if _USE_SUPABASE:
            st.markdown(
                "Guarda las e.firmas **directamente en la base de datos** — "
                "aparecerán automáticamente la próxima vez."
            )
            _sb_btn_col, _ = st.columns([1, 2])
            with _sb_btn_col:
                if st.button("☁️ Guardar en Supabase", type="primary",
                             use_container_width=True, key="btn_sb_guardar"):
                    _sb_ok = True
                    for _srfc, _sd in toml_empresas.items():
                        _svig = cers.get(
                            next((p["cer"] for p in pares if cers[p["cer"]]["rfc"] == _srfc), ""),
                            {}
                        ).get("vig")
                        _stipo = cers.get(
                            next((p["cer"] for p in pares if cers[p["cer"]]["rfc"] == _srfc), ""),
                            {}
                        ).get("tipo", "")
                        if not _sb_save_empresa(
                            _srfc, _sd["nombre"], _sd["cer"], _sd["key"],
                            _sd["pwd"], _svig, _stipo
                        ):
                            _sb_ok = False
                    if _sb_ok:
                        st.success("✅ Empresa(s) guardadas. Recarga la página para verlas arriba.")
                        _sb_load_empresas.clear()
        else:
            st.markdown("""
Copia el texto de abajo y pégalo en **share.streamlit.io → tu app → ⚙️ Settings → Secrets**
(agrega las secciones nuevas debajo de lo que ya tengas). La próxima vez, las empresas
aparecerán arriba ya listas, sin subir archivos ni escribir contraseñas.

⚠️ Hazlo desde una computadora de confianza: el texto incluye tus llaves y contraseñas.
Los Secrets están cifrados y **nunca** se publican en GitHub.
""")
            incluir_pwd = st.checkbox("Incluir contraseñas en el texto", value=True,
                                      help="Si lo desmarcas, tendrás que escribir la contraseña cada vez (más seguro).")
            lineas = []
            if not _get_secret("app_password"):
                lineas.append('# Clave para entrar a esta página (cámbiala por la tuya):')
                lineas.append('app_password = "CAMBIA_ESTA_CLAVE"')
                lineas.append('')
            for rfc, d in toml_empresas.items():
                lineas.append(f'[empresas.{rfc}]')
                lineas.append(f'nombre = "{d["nombre"]}"')
                lineas.append(f'cer_b64 = "{base64.b64encode(d["cer"]).decode()}"')
                lineas.append(f'key_b64 = "{base64.b64encode(d["key"]).decode()}"')
                pwd_txt = d["pwd"] if incluir_pwd else ""
                lineas.append(f'password = "{pwd_txt}"')
                lineas.append('')
            st.code("\n".join(lineas), language="toml")

# ─── 3. Botón único ───────────────────────────────────────────────────────────
if empresas:
    st.subheader("3️⃣ Generar documentos")
    sin_pwd = [e["rfc"] for e in empresas if not e["pwd"]]
    if sin_pwd:
        st.caption(f"✏️ Escribe la contraseña de: {', '.join(sin_pwd)}")

    if st.button("🏛️ GENERAR CONSTANCIAS Y OPINIONES", type="primary",
                 use_container_width=True, disabled=bool(sin_pwd)):
        resultados = []
        barra = st.progress(0.0, text="Conectando con el SAT…")
        for i, emp in enumerate(empresas):
            barra.progress(i / len(empresas),
                           text=f"🏢 {emp['rfc']} — autenticando con e.firma y generando documentos…")
            r = _descargar_documentos(emp["cer"], emp["key"], emp["pwd"])
            r["rfc"] = r["rfc"] or emp["rfc"]
            r["nombre"] = r["nombre"] or emp["nombre"]
            resultados.append(r)
        barra.progress(1.0, text="✅ Proceso terminado")
        st.session_state["sat_resultados"] = resultados
        st.session_state["sat_timestamp"] = datetime.now().strftime("%Y%m%d_%H%M")

# ─── 4. Resultados ────────────────────────────────────────────────────────────
resultados = st.session_state.get("sat_resultados")
if resultados:
    st.divider()
    st.subheader("📄 Resultados")
    ts = st.session_state.get("sat_timestamp", datetime.now().strftime("%Y%m%d_%H%M"))
    zip_buf = BytesIO()
    hay_algo = False

    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for _i_res, r in enumerate(resultados):
            rfc = r["rfc"] or "SIN_RFC"
            st.markdown(f"""
            <div class="emp-card"><div class="rfc">🏢 {rfc}</div>
            <div class="name">{r['nombre'] or ''}</div></div>""", unsafe_allow_html=True)

            if r["err_general"]:
                st.markdown(f'<div class="err-box">❌ {r["err_general"]}</div>', unsafe_allow_html=True)
                continue

            c1, c2 = st.columns(2)
            with c1:
                if r["constancia"]:
                    hay_algo = True
                    nombre_pdf = f"{rfc}_Constancia_Situacion_Fiscal_{ts}.pdf"
                    zf.writestr(nombre_pdf, r["constancia"])
                    st.download_button(f"📥 Constancia de Situación Fiscal — {rfc}",
                                       data=r["constancia"], file_name=nombre_pdf,
                                       mime="application/pdf", key=f"dl_csf_{rfc}_{_i_res}",
                                       use_container_width=True)
                else:
                    st.markdown(f'<div class="err-box">❌ Constancia: {r["err_constancia"]}</div>',
                                unsafe_allow_html=True)
            with c2:
                if r["opinion"]:
                    hay_algo = True
                    nombre_pdf = f"{rfc}_Opinion_Cumplimiento_32D_{ts}.pdf"
                    zf.writestr(nombre_pdf, r["opinion"])
                    st.download_button(f"📥 Opinión de Cumplimiento 32-D — {rfc}",
                                       data=r["opinion"], file_name=nombre_pdf,
                                       mime="application/pdf", key=f"dl_op_{rfc}_{_i_res}",
                                       use_container_width=True)
                else:
                    st.markdown(f'<div class="err-box">❌ Opinión 32-D: {r["err_opinion"]}</div>',
                                unsafe_allow_html=True)

    if hay_algo:
        st.divider()
        st.download_button("🗜️ DESCARGAR TODO (ZIP)", data=zip_buf.getvalue(),
                           file_name=f"SAT_Constancias_y_Opiniones_{ts}.zip",
                           mime="application/zip", type="primary",
                           use_container_width=True, key="dl_zip")

# ─── Ayuda ────────────────────────────────────────────────────────────────────
with st.expander("❓ ¿Qué necesito? / Preguntas frecuentes"):
    st.markdown("""
- **e.firma (FIEL) vigente** de cada empresa: archivo **.cer**, archivo **.key** y su **contraseña**.
  *No sirve el CSD (certificado de sello digital) ni la Contraseña/CIEC.*
- **¿Cómo guardo las empresas?** Sube las e.firmas una vez, abre
  "💾 Guardar en mi bóveda", elige una clave maestra y descarga **un solo archivo `.efirmas`**.
  La próxima vez: "🔑 Abrir mi bóveda" → subes ese archivo + tu clave y listo (todas las empresas con sus contraseñas).
  *(Opción avanzada: guardarlas en Secrets de Streamlit Cloud o en Supabase.)*
- **Protege la app:** agrega `app_password = "tu_clave"` en los Secrets para que
  esta página pida clave antes de entrar.
- Los documentos se generan directamente en los portales oficiales del SAT
  (Constancia: `rfcampc.siat.sat.gob.mx` · Opinión 32-D: `ptsc32d.clouda.sat.gob.mx`).
- Si el SAT está en mantenimiento (frecuente en la noche o en cierres de mes),
  vuelve a intentar más tarde.
- La **Opinión 32-D** indica si la empresa está al corriente (sentido *positivo* o *negativo*).
""")

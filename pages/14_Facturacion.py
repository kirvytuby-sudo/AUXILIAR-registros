"""
pages/14_Facturacion.py
CFDI 4.0 — Factura de Ingreso y Recibo de Nómina
Firma con e.firma (FIEL) · Timbrado vía SW Sapien
"""
from __future__ import annotations
import io
from datetime import datetime, date
from decimal import Decimal

import streamlit as st

# ── satcfdi ─────────────────────────────────────────────────────────────────
try:
    from satcfdi.create.cfd import cfdi40, nomina12
    from satcfdi.models.signer import Signer
    from satcfdi.pacs.swsapien import SWSapien
    from satcfdi.pacs import Environment, Accept
    SATCFDI_OK = True
except ImportError as _e:
    SATCFDI_OK = False
    _IMPORT_ERR = str(_e)

# ── catálogos SAT ─────────────────────────────────────────────────────────────
FORMAS_PAGO = {
    "01": "01 · Efectivo",
    "02": "02 · Cheque nominativo",
    "03": "03 · Transferencia electrónica",
    "04": "04 · Tarjeta de crédito",
    "28": "28 · Tarjeta de débito",
    "99": "99 · Por definir",
}
METODOS_PAGO = {
    "PUE": "PUE · Pago en una sola exhibición",
    "PPD": "PPD · Pago en parcialidades o diferido",
}
USOS_CFDI = {
    "G01": "G01 · Adquisición de mercancias",
    "G02": "G02 · Devoluciones / descuentos",
    "G03": "G03 · Gastos en general",
    "I01": "I01 · Construcciones",
    "I03": "I03 · Equipo de transporte",
    "I04": "I04 · Equipo de cómputo",
    "D01": "D01 · Honorarios médicos / gastos hospitalarios",
    "D07": "D07 · Primas seguros médicos",
    "D10": "D10 · Servicios educativos",
    "S01": "S01 · Sin efectos fiscales",
    "CP01": "CP01 · Pagos",
    "CN01": "CN01 · Nómina",
}
REGIMENES = {
    "601": "601 · General Personas Morales",
    "603": "603 · PM sin Fines Lucrativos",
    "605": "605 · Sueldos y Salarios",
    "606": "606 · Arrendamiento",
    "612": "612 · PF Actividades Empresariales y Prof.",
    "616": "616 · Sin obligaciones fiscales",
    "621": "621 · Incorporación Fiscal",
    "622": "622 · Agric./Ganad./Silvícola/Pesquera",
    "625": "625 · Plataformas Tecnológicas",
    "626": "626 · RESICO",
}
CLAVES_UNIDAD = {
    "H87": "H87 · Pieza",
    "E48": "E48 · Unidad de Servicio",
    "ACT": "ACT · Actividad",
    "KGM": "KGM · Kilogramo",
    "LTR": "LTR · Litro",
    "MTR": "MTR · Metro",
    "MON": "MON · Mes",
    "HUR": "HUR · Hora",
    "DAY": "DAY · Día",
    "SET": "SET · Conjunto",
}
PROD_SERV = {
    "84111506": "84111506 · Servicios de contabilidad",
    "84111507": "84111507 · Servicios de auditoría",
    "80141600": "80141600 · Consultoría empresarial",
    "84111605": "84111605 · Servicios de nómina",
    "78101803": "78101803 · Transporte de carga",
    "43232404": "43232404 · Software",
    "80101500": "80101500 · Gestión de proyectos",
    "01010101": "01010101 · No existe en catálogo",
}
CONTRATOS = {
    "01": "01 · Por tiempo indeterminado",
    "02": "02 · Para obra determinada",
    "03": "03 · Por tiempo determinado",
    "04": "04 · Por temporada",
    "10": "10 · Jubilación / pensión / retiro",
    "99": "99 · Otro",
}
JORNADAS = {
    "01": "01 · Diurna", "02": "02 · Nocturna", "03": "03 · Mixta",
    "04": "04 · Por hora", "99": "99 · Otra",
}
PERIODICIDADES = {
    "01": "01 · Diario", "02": "02 · Semanal", "03": "03 · Catorcenal",
    "04": "04 · Quincenal", "05": "05 · Mensual", "99": "99 · Otra",
}
TIPOS_PERCEPCION = {
    "001": "001 · Sueldos y Salarios",
    "002": "002 · Aguinaldo",
    "003": "003 · PTU",
    "010": "010 · Horas extra",
    "011": "011 · Prima de Vacaciones",
    "012": "012 · Prima de antigüedad",
    "013": "013 · Pagos por separación",
    "046": "046 · Ingresos asimilados",
    "047": "047 · Alimentación",
    "050": "050 · Viáticos",
}
TIPOS_DEDUCCION = {
    "001": "001 · Seguridad Social (IMSS)",
    "002": "002 · ISR",
    "003": "003 · Aportaciones AFORE",
    "004": "004 · Otros",
    "005": "005 · Aportaciones INFONAVIT",
    "007": "007 · Pensión alimenticia",
    "018": "018 · Préstamo empresarial",
    "019": "019 · Fondo de ahorro",
}
TIPOS_OTRO_PAGO = {
    "002": "002 · Subsidio para el empleo (efectivamente entregado)",
    "003": "003 · Viáticos entregados",
    "007": "007 · ISR ajustado por subsidio",
}

# ── helpers ───────────────────────────────────────────────────────────────────
def _D(v) -> Decimal:
    """Convierte float/str a Decimal con 2 decimales."""
    return Decimal(str(v)).quantize(Decimal("0.01"))


def _D6(v) -> Decimal:
    """Decimal con 6 decimales (para TasaOCuota)."""
    return Decimal(str(v)).quantize(Decimal("0.000001"))


def _fmt(v: Decimal | None) -> str:
    if v is None:
        return "$0.00"
    return f"${v:,.2f}"


def _cargar_signer(cer_bytes: bytes, key_bytes: bytes, password: str) -> Signer | None:
    try:
        return Signer.load(cer_bytes, key_bytes, password)
    except Exception as e:
        st.error(f"❌ Error al cargar e.firma: {e}")
        return None


def _get_pac(env: str, user: str, pwd: str) -> SWSapien:
    environment = Environment.TEST if env == "Sandbox" else Environment.PRODUCTION
    return SWSapien(user=user, password=pwd, environment=environment)


# ── página ────────────────────────────────────────────────────────────────────
st.set_page_config(page_title="Facturación CFDI 4.0", page_icon="🧾", layout="wide")
st.title("🧾 Facturación CFDI 4.0")

if not SATCFDI_OK:
    st.error(f"satcfdi no disponible: {_IMPORT_ERR}")
    st.code("pip install satcfdi", language="bash")
    st.stop()

# ═══════════════════════ SIDEBAR — FIEL + PAC ════════════════════════════════
with st.sidebar:
    st.header("🔑 e.Firma (FIEL)")

    cer_file = st.file_uploader("Certificado (.cer)", type=["cer"], key="fac_cer")
    key_file = st.file_uploader("Clave privada (.key)", type=["key"], key="fac_key")
    fiel_pwd = st.text_input("Contraseña", type="password", key="fac_pwd")

    if st.button("✅ Cargar e.firma", use_container_width=True):
        if cer_file and key_file and fiel_pwd:
            signer = _cargar_signer(cer_file.read(), key_file.read(), fiel_pwd)
            if signer:
                st.session_state["fac_signer"] = signer
                st.session_state["fac_rfc"] = str(signer.rfc)
                st.session_state["fac_nombre"] = signer.legal_name or ""
                st.success(f"✅ {signer.rfc}")
        else:
            st.warning("Sube los 3 archivos.")

    if "fac_signer" in st.session_state:
        st.info(f"**RFC:** {st.session_state['fac_rfc']}\n\n**Nombre:** {st.session_state['fac_nombre']}")

    st.divider()
    st.header("📡 PAC — SW Sapien")
    pac_env = st.radio("Entorno", ["Sandbox (demo)", "Producción"], key="fac_pac_env")
    _env_key = "Sandbox" if pac_env.startswith("Sandbox") else "Producción"

    if _env_key == "Sandbox":
        st.caption("Demo gratuito · UUID no fiscal")
        _sw_user = st.text_input("Usuario SW Sapien", value="", key="sw_user")
        _sw_pwd  = st.text_input("Contraseña SW Sapien", type="password", key="sw_pwd")
        st.caption("Regístrate gratis en [sw.com.mx](https://sw.com.mx)")
    else:
        st.caption("Requiere cuenta de producción con timbres")
        _sw_user = st.text_input("Usuario SW Sapien", key="sw_user_prod")
        _sw_pwd  = st.text_input("Contraseña SW Sapien", type="password", key="sw_pwd_prod")

# ═══════════════════════ TABS PRINCIPALES ════════════════════════════════════
tab_ing, tab_nom = st.tabs(["📄 Factura de Ingreso", "💼 Recibo de Nómina"])

# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  TAB 1 — FACTURA DE INGRESO                                             ║
# ╚══════════════════════════════════════════════════════════════════════════╝
with tab_ing:

    if "fac_signer" not in st.session_state:
        st.info("Carga tu e.firma en el panel izquierdo para continuar.")
        st.stop()

    signer: Signer = st.session_state["fac_signer"]

    # ── Emisor ──────────────────────────────────────────────────────────────
    with st.expander("🏢 Emisor", expanded=True):
        col1, col2, col3 = st.columns([2, 3, 2])
        with col1:
            em_rfc = st.text_input("RFC emisor", value=st.session_state["fac_rfc"], disabled=True, key="em_rfc")
        with col2:
            em_nombre = st.text_input("Nombre / razón social", value=st.session_state["fac_nombre"], key="em_nombre")
        with col3:
            em_regimen = st.selectbox("Régimen fiscal", list(REGIMENES.keys()),
                                       format_func=lambda k: REGIMENES[k], key="em_regimen")
        em_cp = st.text_input("Código postal (lugar expedición)", max_chars=5, key="em_cp")

    # ── Receptor ─────────────────────────────────────────────────────────────
    with st.expander("👤 Receptor", expanded=True):
        col1, col2 = st.columns(2)
        with col1:
            rec_rfc = st.text_input("RFC receptor", key="rec_rfc").upper()
            rec_nombre = st.text_input("Nombre / razón social", key="rec_nombre").upper()
        with col2:
            rec_cp = st.text_input("Código postal fiscal receptor", max_chars=5, key="rec_cp")
            rec_regimen = st.selectbox("Régimen fiscal receptor", list(REGIMENES.keys()),
                                        format_func=lambda k: REGIMENES[k], key="rec_regimen")
        rec_uso = st.selectbox("Uso CFDI", list(USOS_CFDI.keys()),
                                format_func=lambda k: USOS_CFDI[k], key="rec_uso",
                                index=list(USOS_CFDI.keys()).index("G03"))

    # ── Datos del comprobante ────────────────────────────────────────────────
    with st.expander("📋 Datos del comprobante", expanded=True):
        col1, col2, col3, col4 = st.columns(4)
        with col1:
            ing_serie = st.text_input("Serie", max_chars=25, key="ing_serie")
        with col2:
            ing_folio = st.text_input("Folio", key="ing_folio")
        with col3:
            ing_forma = st.selectbox("Forma de pago", list(FORMAS_PAGO.keys()),
                                      format_func=lambda k: FORMAS_PAGO[k], key="ing_forma")
        with col4:
            ing_metodo = st.selectbox("Método de pago", list(METODOS_PAGO.keys()),
                                       format_func=lambda k: METODOS_PAGO[k], key="ing_metodo")
        ing_condiciones = st.text_input("Condiciones de pago (opcional)", key="ing_condiciones")

    # ── Conceptos ────────────────────────────────────────────────────────────
    st.subheader("📦 Conceptos")

    # Inicializar lista de conceptos
    if "fac_conceptos" not in st.session_state:
        st.session_state["fac_conceptos"] = [
            {"prod": "84111506", "desc": "", "unidad": "E48", "cant": 1.0,
             "precio": 0.0, "desc_pct": 0.0, "iva": True, "ret_isr": False, "obj": "02"}
        ]

    conceptos_data = st.session_state["fac_conceptos"]
    to_delete = None

    for i, con in enumerate(conceptos_data):
        with st.container(border=True):
            st.caption(f"Concepto {i+1}")
            c1, c2 = st.columns([3, 1])
            with c1:
                con["desc"] = st.text_input("Descripción", value=con["desc"], key=f"cdesc_{i}")
            with c2:
                con["prod"] = st.selectbox("Clave producto/serv.", list(PROD_SERV.keys()),
                                            format_func=lambda k: PROD_SERV[k],
                                            index=list(PROD_SERV.keys()).index(con.get("prod", "84111506")),
                                            key=f"cprod_{i}")
            c1, c2, c3, c4 = st.columns(4)
            with c1:
                con["unidad"] = st.selectbox("Clave unidad", list(CLAVES_UNIDAD.keys()),
                                              format_func=lambda k: CLAVES_UNIDAD[k],
                                              index=list(CLAVES_UNIDAD.keys()).index(con.get("unidad", "E48")),
                                              key=f"cunidad_{i}")
            with c2:
                con["cant"] = st.number_input("Cantidad", min_value=0.001, value=float(con.get("cant", 1)),
                                               step=1.0, format="%.3f", key=f"ccant_{i}")
            with c3:
                con["precio"] = st.number_input("Precio unitario", min_value=0.0,
                                                 value=float(con.get("precio", 0)),
                                                 step=100.0, format="%.2f", key=f"cprecio_{i}")
            with c4:
                con["desc_pct"] = st.number_input("Descuento %", min_value=0.0, max_value=100.0,
                                                    value=float(con.get("desc_pct", 0)),
                                                    step=1.0, key=f"cdescpct_{i}")
            c1, c2, c3 = st.columns(3)
            with c1:
                con["iva"] = st.checkbox("IVA 16%", value=con.get("iva", True), key=f"civa_{i}")
            with c2:
                con["ret_isr"] = st.checkbox("Ret. ISR 10%", value=con.get("ret_isr", False), key=f"cretisr_{i}")
            with c3:
                obj_opts = {"01": "01 · No objeto", "02": "02 · Sí objeto", "03": "03 · Sí obj. no oblig."}
                con["obj"] = st.selectbox("Objeto imp.", list(obj_opts.keys()),
                                           format_func=lambda k: obj_opts[k],
                                           index=list(obj_opts.keys()).index(con.get("obj", "02")),
                                           key=f"cobj_{i}")

            # Subtotal visual
            importe = Decimal(str(con["cant"])) * Decimal(str(con["precio"]))
            desc_monto = importe * Decimal(str(con["desc_pct"])) / decimal_100
            base = importe - desc_monto
            iva_monto = base * Decimal("0.16") if con["iva"] else Decimal("0")
            ret_monto = base * Decimal("0.10") if con["ret_isr"] else Decimal("0")
            total_c = base + iva_monto - ret_monto
            st.caption(f"Importe: {_fmt(importe)} | Base: {_fmt(base)} | IVA: {_fmt(iva_monto)} | Ret ISR: {_fmt(ret_monto)} | **Total: {_fmt(total_c)}**")

            if st.button("🗑 Quitar", key=f"cdel_{i}"):
                to_delete = i

    if to_delete is not None and len(conceptos_data) > 1:
        conceptos_data.pop(to_delete)
        st.rerun()

    if st.button("➕ Agregar concepto"):
        conceptos_data.append(
            {"prod": "84111506", "desc": "", "unidad": "E48", "cant": 1.0,
             "precio": 0.0, "desc_pct": 0.0, "iva": True, "ret_isr": False, "obj": "02"}
        )
        st.rerun()

    # ── Totales preview ──────────────────────────────────────────────────────
    decimal_100 = Decimal("100")
    subtotal = Decimal("0")
    total_iva = Decimal("0")
    total_ret = Decimal("0")
    for con in conceptos_data:
        imp = Decimal(str(con["cant"])) * Decimal(str(con["precio"]))
        desc = imp * Decimal(str(con["desc_pct"])) / decimal_100
        base = imp - desc
        subtotal += base
        if con["iva"]:
            total_iva += base * Decimal("0.16")
        if con["ret_isr"]:
            total_ret += base * Decimal("0.10")
    total_final = subtotal + total_iva - total_ret

    st.divider()
    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Subtotal", _fmt(subtotal))
    col2.metric("IVA 16%", _fmt(total_iva))
    col3.metric("Ret. ISR 10%", _fmt(total_ret))
    col4.metric("**Total**", _fmt(total_final))

    # ── Timbrar ──────────────────────────────────────────────────────────────
    st.divider()
    col_btn, col_info = st.columns([1, 3])
    with col_btn:
        timbrar = st.button("⚡ Firmar y Timbrar", type="primary", use_container_width=True)
    with col_info:
        if _env_key == "Sandbox":
            st.info("Modo sandbox · El UUID generado es de prueba y no tiene validez fiscal.")
        else:
            st.warning("Modo producción · Se consumirá un timbre de tu cuenta SW Sapien.")

    if timbrar:
        # Validaciones básicas
        errores = []
        if not em_cp or len(em_cp) != 5:
            errores.append("Código postal del emisor inválido (5 dígitos)")
        if not rec_rfc:
            errores.append("RFC del receptor requerido")
        if not rec_cp or len(rec_cp) != 5:
            errores.append("Código postal del receptor inválido")
        if not rec_nombre:
            errores.append("Nombre del receptor requerido")
        if not all(con["desc"] for con in conceptos_data):
            errores.append("Todos los conceptos deben tener descripción")
        if not _sw_user or not _sw_pwd:
            errores.append("Credenciales SW Sapien requeridas (panel izquierdo)")

        if errores:
            for e in errores:
                st.error(f"• {e}")
        else:
            with st.spinner("Construyendo CFDI..."):
                try:
                    # Construir conceptos satcfdi
                    _conceptos_cfdi = []
                    for con in conceptos_data:
                        imp = _D(con["cant"]) * _D(con["precio"])
                        desc_m = imp * _D(con["desc_pct"]) / _D(100)
                        base = imp - desc_m
                        traslados = []
                        retenciones = []
                        if con["iva"]:
                            traslados.append(cfdi40.Traslado(
                                base=base, impuesto="002",
                                tipo_factor="Tasa", tasa_o_cuota=_D6("0.160000"),
                                importe=_D(base * Decimal("0.16")),
                            ))
                        if con["ret_isr"]:
                            retenciones.append(cfdi40.Retencion(
                                base=base, impuesto="001",
                                tipo_factor="Tasa", tasa_o_cuota=_D6("0.100000"),
                                importe=_D(base * Decimal("0.10")),
                            ))
                        impuestos_con = {}
                        if traslados:
                            impuestos_con["Traslados"] = traslados
                        if retenciones:
                            impuestos_con["Retenciones"] = retenciones

                        _conceptos_cfdi.append(cfdi40.Concepto(
                            clave_prod_serv=con["prod"],
                            cantidad=_D(con["cant"]),
                            clave_unidad=con["unidad"],
                            descripcion=con["desc"],
                            valor_unitario=_D(con["precio"]),
                            objeto_imp=con["obj"],
                            descuento=_D(desc_m) if desc_m > 0 else None,
                            impuestos=impuestos_con or None,
                        ))

                    # Construir comprobante
                    comp = cfdi40.Comprobante(
                        emisor=cfdi40.Emisor(
                            rfc=st.session_state["fac_rfc"],
                            nombre=em_nombre.upper(),
                            regimen_fiscal=em_regimen,
                        ),
                        lugar_expedicion=em_cp,
                        receptor=cfdi40.Receptor(
                            rfc=rec_rfc,
                            nombre=rec_nombre,
                            domicilio_fiscal_receptor=rec_cp,
                            regimen_fiscal_receptor=rec_regimen,
                            uso_cfdi=rec_uso,
                        ),
                        conceptos=_conceptos_cfdi,
                        tipo_de_comprobante="I",
                        exportacion="01",
                        moneda="MXN",
                        forma_pago=ing_forma,
                        metodo_pago=ing_metodo,
                        condiciones_de_pago=ing_condiciones or None,
                        serie=ing_serie or None,
                        folio=ing_folio or None,
                    )

                    # Firmar con FIEL
                    comp.sign(signer)
                    st.success("✅ CFDI firmado")

                except Exception as e:
                    st.error(f"❌ Error al construir/firmar: {e}")
                    st.exception(e)
                    st.stop()

            with st.spinner("Timbrando con SW Sapien..."):
                try:
                    pac = _get_pac(_env_key, _sw_user, _sw_pwd)
                    doc = pac.stamp(comp, accept=Accept.XML)
                    xml_bytes = doc.xml if isinstance(doc.xml, bytes) else doc.xml.encode()
                    uuid = doc.document_id
                    st.session_state["fac_ultimo_xml"] = xml_bytes
                    st.session_state["fac_ultimo_uuid"] = uuid
                    st.success(f"🎉 Timbrado exitoso · UUID: **{uuid}**")
                except Exception as e:
                    st.error(f"❌ Error al timbrar: {e}")
                    st.exception(e)

    # Descarga del último CFDI timbrado
    if "fac_ultimo_xml" in st.session_state:
        st.divider()
        uuid = st.session_state.get("fac_ultimo_uuid", "cfdi")
        xml_bytes = st.session_state["fac_ultimo_xml"]
        st.download_button(
            label="⬇️ Descargar XML timbrado",
            data=xml_bytes,
            file_name=f"{st.session_state['fac_rfc']}_{uuid}.xml",
            mime="application/xml",
            use_container_width=True,
        )
        with st.expander("Ver XML"):
            st.code(xml_bytes.decode("utf-8"), language="xml")


# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  TAB 2 — RECIBO DE NÓMINA                                               ║
# ╚══════════════════════════════════════════════════════════════════════════╝
with tab_nom:

    if "fac_signer" not in st.session_state:
        st.info("Carga tu e.firma en el panel izquierdo para continuar.")
        st.stop()

    signer_n: Signer = st.session_state["fac_signer"]

    # ── Emisor ──────────────────────────────────────────────────────────────
    with st.expander("🏢 Emisor / Patrón", expanded=True):
        c1, c2, c3, c4 = st.columns([2, 3, 2, 2])
        with c1:
            nom_em_rfc = st.text_input("RFC patrón", value=st.session_state["fac_rfc"],
                                        disabled=True, key="nom_em_rfc")
        with c2:
            nom_em_nombre = st.text_input("Nombre / razón social",
                                           value=st.session_state["fac_nombre"], key="nom_em_nombre")
        with c3:
            nom_em_regimen = st.selectbox("Régimen fiscal", list(REGIMENES.keys()),
                                           format_func=lambda k: REGIMENES[k], key="nom_em_regimen",
                                           index=list(REGIMENES.keys()).index("601"))
        with c4:
            nom_em_cp = st.text_input("CP expedición", max_chars=5, key="nom_em_cp")
        nom_em_curp_patron = st.text_input("CURP patrón (PF) — opcional", key="nom_em_curp_patron")
        nom_em_registro = st.text_input("Registro patronal IMSS", key="nom_em_registro")

    # ── Receptor / Empleado ──────────────────────────────────────────────────
    with st.expander("👤 Receptor / Empleado", expanded=True):
        c1, c2 = st.columns(2)
        with c1:
            nom_rec_rfc = st.text_input("RFC empleado", key="nom_rec_rfc").upper()
            nom_rec_curp = st.text_input("CURP empleado", key="nom_rec_curp").upper()
            nom_rec_nombre = st.text_input("Nombre completo", key="nom_rec_nombre").upper()
            nom_rec_nss = st.text_input("NSS (número seguridad social)", key="nom_rec_nss")
        with c2:
            nom_rec_cp = st.text_input("CP fiscal empleado", max_chars=5, key="nom_rec_cp")
            nom_rec_tipo_reg = st.selectbox("Tipo régimen contratación", {
                "02": "02 · Sueldos", "06": "06 · Honorarios asimilados",
                "07": "07 · Sub. a salarios", "08": "08 · Comisión",
            }.keys(), format_func=lambda k: {
                "02": "02 · Sueldos", "06": "06 · Honorarios asimilados",
                "07": "07 · Sub. a salarios", "08": "08 · Comisión",
            }[k], key="nom_rec_tiporeg")
            nom_rec_contrato = st.selectbox("Tipo contrato", list(CONTRATOS.keys()),
                                             format_func=lambda k: CONTRATOS[k], key="nom_rec_contrato")
            nom_rec_jornada = st.selectbox("Tipo jornada", list(JORNADAS.keys()),
                                            format_func=lambda k: JORNADAS[k], key="nom_rec_jornada")
            nom_rec_depto = st.text_input("Departamento", key="nom_rec_depto")
            nom_rec_puesto = st.text_input("Puesto", key="nom_rec_puesto")
            nom_rec_fecha_alta = st.date_input("Fecha de alta", value=date.today(), key="nom_rec_alta")
            nom_rec_sbc = st.number_input("SBC diario", min_value=0.0, step=1.0,
                                           format="%.4f", key="nom_rec_sbc",
                                           help="Salario Base de Cotización diario para IMSS")
            nom_rec_antiguedad = st.text_input("Antigüedad (P1Y = 1 año, P6M = 6 meses)", value="P1Y",
                                                key="nom_rec_antiguedad")

    # ── Periodo de nómina ────────────────────────────────────────────────────
    with st.expander("📅 Periodo de nómina", expanded=True):
        c1, c2, c3, c4 = st.columns(4)
        with c1:
            nom_tipo = st.radio("Tipo nómina", ["O · Ordinaria", "E · Extraordinaria"], key="nom_tipo")
        with c2:
            nom_periodicity = st.selectbox("Periodicidad pago", list(PERIODICIDADES.keys()),
                                            format_func=lambda k: PERIODICIDADES[k], key="nom_period",
                                            index=list(PERIODICIDADES.keys()).index("04"))
        with c3:
            nom_fecha_ini = st.date_input("Fecha inicio periodo", key="nom_fini")
            nom_fecha_fin = st.date_input("Fecha fin periodo", key="nom_ffin")
        with c4:
            nom_fecha_pago = st.date_input("Fecha de pago", key="nom_fpago")
            nom_num_dias = st.number_input("Días pagados", min_value=0.001,
                                            value=15.0, step=0.5, key="nom_dias")

    # ── Percepciones ────────────────────────────────────────────────────────
    st.subheader("📥 Percepciones")
    if "nom_percepciones" not in st.session_state:
        st.session_state["nom_percepciones"] = [
            {"tipo": "001", "clave": "001", "concepto": "Sueldo", "grav": 0.0, "exento": 0.0}
        ]
    perc_data = st.session_state["nom_percepciones"]
    perc_to_del = None
    for i, p in enumerate(perc_data):
        with st.container(border=True):
            c1, c2, c3, c4, c5 = st.columns([2, 1, 2, 1.5, 1.5])
            with c1:
                p["tipo"] = st.selectbox("Tipo", list(TIPOS_PERCEPCION.keys()),
                                          format_func=lambda k: TIPOS_PERCEPCION[k],
                                          index=list(TIPOS_PERCEPCION.keys()).index(p.get("tipo", "001")),
                                          key=f"ptypo_{i}")
            with c2:
                p["clave"] = st.text_input("Clave", value=p.get("clave", "001"), key=f"pclave_{i}")
            with c3:
                p["concepto"] = st.text_input("Concepto", value=p.get("concepto", ""), key=f"pconc_{i}")
            with c4:
                p["grav"] = st.number_input("Importe gravado", min_value=0.0,
                                             value=float(p.get("grav", 0)), step=100.0,
                                             format="%.2f", key=f"pgrav_{i}")
            with c5:
                p["exento"] = st.number_input("Importe exento", min_value=0.0,
                                               value=float(p.get("exento", 0)), step=10.0,
                                               format="%.2f", key=f"pexe_{i}")
            if st.button("🗑", key=f"pdel_{i}") and len(perc_data) > 1:
                perc_to_del = i
    if perc_to_del is not None:
        perc_data.pop(perc_to_del); st.rerun()
    if st.button("➕ Agregar percepción"):
        perc_data.append({"tipo": "001", "clave": "001", "concepto": "", "grav": 0.0, "exento": 0.0})
        st.rerun()

    total_perc_grav = sum(_D(p["grav"]) for p in perc_data)
    total_perc_exe  = sum(_D(p["exento"]) for p in perc_data)
    st.caption(f"Total percepciones — Gravado: {_fmt(total_perc_grav)} | Exento: {_fmt(total_perc_exe)}")

    # ── Deducciones ──────────────────────────────────────────────────────────
    st.subheader("📤 Deducciones")
    if "nom_deducciones" not in st.session_state:
        st.session_state["nom_deducciones"] = [
            {"tipo": "002", "clave": "001", "concepto": "ISR", "importe": 0.0},
            {"tipo": "001", "clave": "002", "concepto": "IMSS obrero", "importe": 0.0},
        ]
    ded_data = st.session_state["nom_deducciones"]
    ded_to_del = None
    for i, d in enumerate(ded_data):
        with st.container(border=True):
            c1, c2, c3, c4 = st.columns([2, 1, 3, 2])
            with c1:
                d["tipo"] = st.selectbox("Tipo", list(TIPOS_DEDUCCION.keys()),
                                          format_func=lambda k: TIPOS_DEDUCCION[k],
                                          index=list(TIPOS_DEDUCCION.keys()).index(d.get("tipo", "002")),
                                          key=f"dtype_{i}")
            with c2:
                d["clave"] = st.text_input("Clave", value=d.get("clave", "001"), key=f"dclave_{i}")
            with c3:
                d["concepto"] = st.text_input("Concepto", value=d.get("concepto", ""), key=f"dconc_{i}")
            with c4:
                d["importe"] = st.number_input("Importe", min_value=0.0,
                                                value=float(d.get("importe", 0)), step=10.0,
                                                format="%.2f", key=f"dimp_{i}")
            if st.button("🗑", key=f"ddel_{i}") and len(ded_data) > 1:
                ded_to_del = i
    if ded_to_del is not None:
        ded_data.pop(ded_to_del); st.rerun()
    if st.button("➕ Agregar deducción"):
        ded_data.append({"tipo": "004", "clave": "001", "concepto": "", "importe": 0.0})
        st.rerun()

    total_ded = sum(_D(d["importe"]) for d in ded_data)
    st.caption(f"Total deducciones: {_fmt(total_ded)}")

    # ── Otros pagos (subsidio al empleo) ────────────────────────────────────
    st.subheader("💡 Otros pagos (subsidio / cero ISR)")
    subsidio_check = st.checkbox("Incluir Subsidio para el empleo entregado", key="nom_subsidio")
    subsidio_monto = Decimal("0")
    if subsidio_check:
        subsidio_monto = _D(st.number_input("Monto subsidio entregado", min_value=0.0,
                                             step=1.0, format="%.2f", key="nom_sub_monto"))

    # ── Resumen neto ────────────────────────────────────────────────────────
    neto_nom = total_perc_grav + total_perc_exe - total_ded + subsidio_monto
    st.divider()
    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Total percepciones", _fmt(total_perc_grav + total_perc_exe))
    col2.metric("Total deducciones",  _fmt(total_ded))
    col3.metric("Subsidio",           _fmt(subsidio_monto))
    col4.metric("**Neto a pagar**",   _fmt(neto_nom))

    # ── Timbrar nómina ───────────────────────────────────────────────────────
    st.divider()
    col_btn2, col_info2 = st.columns([1, 3])
    with col_btn2:
        timbrar_nom = st.button("⚡ Firmar y Timbrar Nómina", type="primary",
                                 use_container_width=True, key="btn_timbrar_nom")
    with col_info2:
        if _env_key == "Sandbox":
            st.info("Modo sandbox · UUID de prueba sin validez fiscal.")
        else:
            st.warning("Modo producción · Se consumirá un timbre de nómina.")

    if timbrar_nom:
        errores_n = []
        if not nom_em_cp or len(nom_em_cp) != 5:
            errores_n.append("CP de expedición inválido")
        if not nom_rec_rfc:
            errores_n.append("RFC del empleado requerido")
        if not nom_rec_curp:
            errores_n.append("CURP del empleado requerido")
        if not nom_rec_nombre:
            errores_n.append("Nombre del empleado requerido")
        if not nom_rec_cp or len(nom_rec_cp) != 5:
            errores_n.append("CP fiscal del empleado inválido")
        if not _sw_user or not _sw_pwd:
            errores_n.append("Credenciales SW Sapien requeridas")

        if errores_n:
            for e in errores_n:
                st.error(f"• {e}")
        else:
            with st.spinner("Construyendo CFDI de nómina..."):
                try:
                    _tipo_nom = "O" if nom_tipo.startswith("O") else "E"

                    # Percepciones
                    _percepciones = nomina12.Percepciones(
                        percepcion=[
                            nomina12.Percepcion(
                                tipo_percepcion=p["tipo"],
                                clave=p["clave"],
                                concepto=p["concepto"],
                                importe_gravado=_D(p["grav"]),
                                importe_exento=_D(p["exento"]),
                            )
                            for p in perc_data
                        ]
                    )

                    # Deducciones
                    _deducciones = None
                    if any(_D(d["importe"]) > 0 for d in ded_data):
                        _deducciones = nomina12.Deducciones(
                            deduccion=[
                                nomina12.Deduccion(
                                    tipo_deduccion=d["tipo"],
                                    clave=d["clave"],
                                    concepto=d["concepto"],
                                    importe=_D(d["importe"]),
                                )
                                for d in ded_data if _D(d["importe"]) > 0
                            ]
                        )

                    # Subsidio
                    _otros_pagos = None
                    if subsidio_check and subsidio_monto > 0:
                        _otros_pagos = [
                            nomina12.OtroPago(
                                tipo_otro_pago="002",
                                clave="002",
                                concepto="Subsidio para el empleo (efectivamente entregado)",
                                importe=subsidio_monto,
                                subsidio_al_empleo=nomina12.SubsidioAlEmpleo(
                                    subsidio_causado=subsidio_monto,
                                ),
                            )
                        ]

                    # Receptor nómina
                    _receptor_nom = nomina12.Receptor(
                        curp=nom_rec_curp,
                        tipo_regimen=nom_rec_tipo_reg,
                        num_empleado="001",
                        departamento=nom_rec_depto or None,
                        puesto=nom_rec_puesto or None,
                        riesgo_puesto="1",
                        periodicidad_pago=nom_periodicity,
                        banco=None,
                        cuenta_bancaria=None,
                        salario_base_cot_apor=_D(nom_rec_sbc) if nom_rec_sbc else None,
                        salario_diario_integrado=_D(nom_rec_sbc) if nom_rec_sbc else None,
                        clave_ent_fed="CMX",
                        fecha_inicio_rel_laboral=nom_rec_fecha_alta,
                        antigüedad=nom_rec_antiguedad,
                        tipo_contrato=nom_rec_contrato,
                        tipo_jornada=nom_rec_jornada,
                    )

                    # Emisor nómina
                    _emisor_nom = nomina12.Emisor(
                        curp=nom_em_curp_patron or None,
                        registro_patronal_imss=nom_em_registro or None,
                    ) if (nom_em_curp_patron or nom_em_registro) else None

                    # Complemento nómina
                    complemento_nom = nomina12.Nomina(
                        tipo_nomina=_tipo_nom,
                        fecha_pago=nom_fecha_pago,
                        fecha_inicial_pago=nom_fecha_ini,
                        fecha_final_pago=nom_fecha_fin,
                        num_dias_pagados=_D(nom_num_dias),
                        receptor=_receptor_nom,
                        emisor=_emisor_nom,
                        percepciones=_percepciones,
                        deducciones=_deducciones,
                        otros_pagos=_otros_pagos,
                    )

                    # Concepto nómina (importe = neto)
                    neto_total = total_perc_grav + total_perc_exe - total_ded + subsidio_monto
                    _concepto_nom = cfdi40.Concepto(
                        clave_prod_serv="84111505",
                        cantidad=_D(nom_num_dias),
                        clave_unidad="ACT",
                        descripcion="Pago de nómina",
                        valor_unitario=_D(neto_total / _D(nom_num_dias)) if nom_num_dias else Decimal("0"),
                        objeto_imp="01",  # No objeto de impuesto
                    )

                    # Comprobante nómina
                    comp_nom = cfdi40.Comprobante(
                        emisor=cfdi40.Emisor(
                            rfc=st.session_state["fac_rfc"],
                            nombre=nom_em_nombre.upper(),
                            regimen_fiscal=nom_em_regimen,
                        ),
                        lugar_expedicion=nom_em_cp,
                        receptor=cfdi40.Receptor(
                            rfc=nom_rec_rfc,
                            nombre=nom_rec_nombre,
                            domicilio_fiscal_receptor=nom_rec_cp,
                            regimen_fiscal_receptor="605",
                            uso_cfdi="CN01",
                        ),
                        conceptos=[_concepto_nom],
                        tipo_de_comprobante="N",
                        exportacion="01",
                        moneda="MXN",
                        complemento=[complemento_nom],
                    )

                    # Firmar
                    comp_nom.sign(signer_n)
                    st.success("✅ CFDI de nómina firmado")

                except Exception as e:
                    st.error(f"❌ Error construyendo nómina: {e}")
                    st.exception(e)
                    st.stop()

            with st.spinner("Timbrando nómina con SW Sapien..."):
                try:
                    pac_n = _get_pac(_env_key, _sw_user, _sw_pwd)
                    doc_n = pac_n.stamp(comp_nom, accept=Accept.XML)
                    xml_n = doc_n.xml if isinstance(doc_n.xml, bytes) else doc_n.xml.encode()
                    uuid_n = doc_n.document_id
                    st.session_state["nom_ultimo_xml"] = xml_n
                    st.session_state["nom_ultimo_uuid"] = uuid_n
                    st.success(f"🎉 Nómina timbrada · UUID: **{uuid_n}**")
                except Exception as e:
                    st.error(f"❌ Error al timbrar nómina: {e}")
                    st.exception(e)

    # Descarga nómina
    if "nom_ultimo_xml" in st.session_state:
        st.divider()
        uuid_n = st.session_state.get("nom_ultimo_uuid", "nomina")
        xml_n  = st.session_state["nom_ultimo_xml"]
        st.download_button(
            label="⬇️ Descargar XML de Nómina",
            data=xml_n,
            file_name=f"{st.session_state['fac_rfc']}_{nom_rec_rfc}_{uuid_n}.xml",
            mime="application/xml",
            use_container_width=True,
        )
        with st.expander("Ver XML nómina"):
            st.code(xml_n.decode("utf-8"), language="xml")

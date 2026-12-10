"""
pages/25_Conciliacion_Bancaria_Faltantes.py
Concilia estados de cuenta (varios meses) contra el auxiliar contable y entrega
lo que FALTA por registrar: depósitos, retiros y movimientos del auxiliar sin banco.
"""
import streamlit as st

st.set_page_config(page_title="Conciliación bancaria | Auxiliar de Registros", page_icon="🏦", layout="wide")

import _theme
_theme.aplicar_header("🏦 Conciliación bancaria — faltantes",
                      "Estados de cuenta vs auxiliar: qué falta por registrar")

import pandas as pd
from io import BytesIO
import conciliacion_bancaria as cb

import os
import zipfile

st.markdown("**1. Sube el auxiliar** (Excel exportado del sistema contable) y **2. los estados de cuenta** (Excel o PDF): "
            "arrastra los archivos, sube un **.zip** con toda la carpeta, o escribe la **ruta de la carpeta** "
            "(esta última solo funciona si la app corre en tu computadora).")

c1, c2 = st.columns(2)
with c1:
    f_aux = st.file_uploader("Auxiliar de cuentas (.xlsx)", type=["xlsx"], key="cb_aux")
with c2:
    f_bancos = st.file_uploader("Estados de cuenta (.xlsx, .pdf o un .zip con la carpeta)", type=["xlsx", "pdf", "zip"],
                                accept_multiple_files=True, key="cb_bancos")

c3, c4 = st.columns(2)
with c3:
    ruta_carpeta = st.text_input("Ruta de la carpeta con los estados de cuenta (opcional)",
                                 placeholder=r"C:\2026\CLIENTE\2025\Banorte", key="cb_ruta")
with c4:
    filtro = st.text_input("Solo usar archivos cuyo nombre contenga (opcional)",
                           placeholder="BANORTE   (varios: BANORTE, 3481)", key="cb_filtro")

incl_com = st.checkbox("Incluir comisiones e IVA bancarios en los retiros faltantes", value=True)


def _acepta(nombre):
    n = nombre.lower()
    base = os.path.basename(n)
    if not (n.endswith(".xlsx") or n.endswith(".pdf")) or base.startswith("~$"):
        return False
    if any(x in base for x in ("conciliacion", "conciliación", "faltantes")):   # salidas ya generadas
        return False
    palabras = [w.strip().lower() for w in filtro.replace(";", ",").split(",") if w.strip()]
    return all(w in base for w in palabras)


avisos_info = []


def _reunir_estados():
    """Devuelve lista de (nombre, bytes) de la carpeta, de los archivos subidos y de los .zip."""
    out, avisos = [], []
    for f in f_bancos or []:
        if f.name.lower().endswith(".zip"):
            try:
                with zipfile.ZipFile(BytesIO(f.getvalue())) as z:
                    for n in z.namelist():
                        if _acepta(n):
                            out.append((os.path.basename(n), z.read(n)))
            except Exception as e:
                avisos.append(f"No pude abrir {f.name}: {e}")
        elif _acepta(f.name):
            out.append((f.name, f.getvalue()))
    if ruta_carpeta.strip():
        carpeta = ruta_carpeta.strip().strip('"')
        if os.path.isdir(carpeta):
            for raiz, _d, archivos in os.walk(carpeta):
                for n in sorted(archivos):
                    if _acepta(n):
                        with open(os.path.join(raiz, n), "rb") as fh:
                            out.append((n, fh.read()))
        else:
            avisos.append("No encontré esa carpeta desde el servidor. En la app en línea no se puede leer tu disco: "
                          "sube los archivos, o un .zip de la carpeta.")
    # Si el mismo mes viene en Excel y en PDF (p. ej. 638703481_20250131.PDF y 638703481_20250131_Enero.xlsx), se usa el Excel
    import re
    def _clave(n):
        m = re.search(r"(\d{6,}_\d{6,8})", n)
        return m.group(1) if m else os.path.splitext(n)[0].lower()
    por_clave = {}
    for n, b in sorted(out):
        k = _clave(n)
        if k not in por_clave or (n.lower().endswith(".xlsx") and not por_clave[k][0].lower().endswith(".xlsx")):
            por_clave[k] = (n, b)
    ignorados = len(out) - len(por_clave)
    if ignorados > 0:
        avisos_info.append(f"{ignorados} archivo(s) repetido(s) en Excel y PDF: se usó solo el Excel.")
    vistos, unicos = set(), []
    for n, b in sorted(por_clave.values()):
        if (n, len(b)) not in vistos:
            vistos.add((n, len(b))); unicos.append((n, b))
    return unicos, avisos


estados, avisos = _reunir_estados()
for a in avisos:
    st.warning(a)
for a in avisos_info:
    st.info(a)
if estados:
    st.caption(f"{len(estados)} estado(s) de cuenta listos: " + ", ".join(n for n, _ in estados[:8]) + ("…" if len(estados) > 8 else ""))

if f_aux and estados and st.button("Conciliar", type="primary"):
    try:
        with st.spinner("Leyendo archivos..."):
            aux, cuenta, ncuenta, empresa = cb.leer_auxiliar(BytesIO(f_aux.getvalue()))
            banco, omitidos = [], []
            for nombre, datos in estados:
                try:
                    banco += cb.leer_estado_cuenta(BytesIO(datos), nombre)
                except Exception as e:
                    omitidos.append(f"{nombre}: {e}")
        for o in omitidos:
            st.warning(f"Omití {o}")
        if not banco:
            st.error("No encontré movimientos en los estados de cuenta.")
        else:
            with st.spinner(f"Conciliando {len(banco):,} movimientos del banco contra {len(aux):,} del auxiliar..."):
                res = cb.conciliar(banco, aux)
            st.session_state["cb_res"] = dict(res=res, titulo=f"{empresa} — {ncuenta}".strip(" —"), cuenta=cuenta,
                                              n_banco=len(banco), n_aux=len(aux))
    except Exception as e:
        st.error(f"No pude procesar los archivos: {e}")

R = st.session_state.get("cb_res")
if R:
    res = R["res"]
    st.markdown(f"**{R['titulo']}** · cuenta {R['cuenta']} · {R['n_banco']:,} mov. banco · {R['n_aux']:,} mov. auxiliar")
    m = st.columns(4)
    m[0].metric("Pares conciliados", f"{res['pares']:,}")
    m[1].metric("Depósitos faltantes", f"{len(res['dep_faltan']):,}", f"${sum(b['dep'] for b in res['dep_faltan']):,.2f}")
    m[2].metric("Retiros faltantes", f"{len(res['ret_faltan']):,}", f"${sum(b['ret'] for b in res['ret_faltan']):,.2f}")
    m[3].metric("Auxiliar sin banco", f"{len(res['aux_sin_banco']):,}")

    def _df(lst, campo):
        return pd.DataFrame([{"Fecha": b["fecha"].strftime("%d/%m/%Y"), "Descripción": b["desc"][:110],
                              "Importe": b[campo], "Categoría": cb.categoria(b["desc"], "dep" if campo == "dep" else "ret")}
                             for b in lst])
    t1, t2, t3 = st.tabs(["Depósitos faltantes", "Retiros faltantes", "Auxiliar sin banco"])
    with t1:
        if res["dep_faltan"]:
            st.dataframe(_df(res["dep_faltan"], "dep").style.format({"Importe": "${:,.2f}"}), use_container_width=True, height=350)
        else:
            st.success("No faltan depósitos.")
    with t2:
        if res["ret_faltan"]:
            st.dataframe(_df(res["ret_faltan"], "ret").style.format({"Importe": "${:,.2f}"}), use_container_width=True, height=350)
        else:
            st.success("No faltan retiros.")
    with t3:
        if res["aux_sin_banco"]:
            st.dataframe(pd.DataFrame([{"Fecha": a["fecha"].strftime("%d/%m/%Y"), "Póliza": f"{a['tipo']} {a['num']}",
                                        "Descripción": a["desc"][:100], "Cargo": a["cargo"], "Abono": a["abono"]}
                                       for a in res["aux_sin_banco"]]), use_container_width=True, height=300)
        else:
            st.success("Todo el auxiliar tiene su movimiento en el banco.")

    data = cb.generar_excel_faltantes(res, R["titulo"], incluir_comisiones=incl_com)
    st.download_button("📥 Descargar Excel de faltantes", data=data,
                       file_name=f"Faltantes_{R['cuenta'] or 'cuenta'}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")

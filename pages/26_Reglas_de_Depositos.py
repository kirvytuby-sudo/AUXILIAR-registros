"""
pages/26_Reglas_de_Depositos.py — Editor de reglas de clasificación de depósitos (sin tocar código).
Las reglas se guardan en reglas_depositos.json y las usan Depósitos Bancarios (web y escritorio).
"""
import json
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Reglas de depósitos | Auxiliar de Registros", page_icon="⚙️", layout="wide")

import _theme
_theme.aplicar_header("⚙️ Reglas de depósitos", "Enseña al sistema a qué cuenta va cada depósito")

import depositos_core as dc

st.markdown(
    "Tus reglas se revisan **antes** que las que ya trae el programa. "
    "**Reglas:** si la descripción del depósito contiene el texto, va a la cuenta destino. "
    "**Ignorar:** esos depósitos no entran a la póliza. En *Contiene* puedes poner varios textos separados por `;` "
    "(deben aparecer todos). En *Excluye*, si aparece alguno, la regla no aplica."
)

def _a_texto(v):
    return "; ".join(v) if isinstance(v, list) else str(v or "")

def _a_lista(t):
    return [x.strip() for x in str(t or "").split(";") if x.strip()]

actual = dc.cargar_reglas()

if "reglas_df" not in st.session_state:
    st.session_state["reglas_df"] = pd.DataFrame(
        [{"Banco": r.get("banco", ""), "Contiene": _a_texto(r.get("contiene")),
          "Excluye": _a_texto(r.get("excluye")), "Destino": r.get("destino", "")} for r in actual["reglas"]],
        columns=["Banco", "Contiene", "Excluye", "Destino"])
    st.session_state["ignorar_df"] = pd.DataFrame(
        [{"Banco": r.get("banco", ""), "Contiene": _a_texto(r.get("contiene")),
          "Excluye": _a_texto(r.get("excluye"))} for r in actual["ignorar"]],
        columns=["Banco", "Contiene", "Excluye"])

st.subheader("Reglas: este texto → esta cuenta")
reglas_ed = st.data_editor(
    st.session_state["reglas_df"], num_rows="dynamic", use_container_width=True, key="ed_reglas",
    column_config={
        "Banco": st.column_config.SelectboxColumn("Banco", options=["(todos)"] + dc.BANCOS, width="small"),
        "Contiene": st.column_config.TextColumn("Contiene (texto de la descripción)", width="large"),
        "Excluye": st.column_config.TextColumn("Excluye (opcional)", width="medium"),
        "Destino": st.column_config.SelectboxColumn("Cuenta destino", options=dc.DESTINOS, width="medium"),
    })

st.subheader("Ignorar: no incluir en la póliza")
ignorar_ed = st.data_editor(
    st.session_state["ignorar_df"], num_rows="dynamic", use_container_width=True, key="ed_ignorar",
    column_config={
        "Banco": st.column_config.SelectboxColumn("Banco", options=["(todos)"] + dc.BANCOS, width="small"),
        "Contiene": st.column_config.TextColumn("Contiene (texto de la descripción)", width="large"),
        "Excluye": st.column_config.TextColumn("Excluye (opcional)", width="medium"),
    })

def _construir():
    def banco(v):
        v = str(v or "").strip()
        return "" if v in ("", "(todos)", "nan", "None") else v
    reglas, ignorar = [], []
    for _, r in reglas_ed.iterrows():
        if not str(r["Contiene"] or "").strip() and not str(r["Destino"] or "").strip():
            continue
        x = {"banco": banco(r["Banco"]), "contiene": _a_lista(r["Contiene"]), "destino": str(r["Destino"] or "")}
        if _a_lista(r["Excluye"]): x["excluye"] = _a_lista(r["Excluye"])
        reglas.append(x)
    for _, r in ignorar_ed.iterrows():
        if not str(r["Contiene"] or "").strip():
            continue
        x = {"banco": banco(r["Banco"]), "contiene": _a_lista(r["Contiene"])}
        if _a_lista(r["Excluye"]): x["excluye"] = _a_lista(r["Excluye"])
        ignorar.append(x)
    return reglas, ignorar

c1, c2, c3 = st.columns([1, 1, 2])
with c1:
    if st.button("💾 Guardar reglas", type="primary"):
        reglas, ignorar = _construir()
        problemas = dc.guardar_reglas(reglas, ignorar)
        if problemas:
            for p in problemas:
                st.error(p)
        else:
            st.session_state["reglas_df"] = reglas_ed.copy()
            st.session_state["ignorar_df"] = ignorar_ed.copy()
            st.success(f"Guardado: {len(reglas)} reglas y {len(ignorar)} para ignorar.")
with c2:
    reglas, ignorar = _construir()
    st.download_button("⬇️ Descargar reglas (.json)",
                       data=json.dumps({"reglas": reglas, "ignorar": ignorar}, ensure_ascii=False, indent=2),
                       file_name="reglas_depositos.json", mime="application/json")
with c3:
    subida = st.file_uploader("Cargar reglas desde un .json", type=["json"], label_visibility="collapsed")
    if subida is not None and st.session_state.get("_reglas_subida") != subida.name + str(subida.size):
        try:
            d = json.loads(subida.getvalue().decode("utf-8"))
            prob = dc.guardar_reglas(list(d.get("reglas", [])), list(d.get("ignorar", [])))
            if prob:
                for p in prob: st.error(p)
            else:
                st.session_state["_reglas_subida"] = subida.name + str(subida.size)
                st.session_state.pop("reglas_df", None)
                st.rerun()
        except Exception as e:
            st.error(f"El archivo no es válido: {e}")

st.info("**Importante:** en la app web, lo que guardas aquí vale mientras el servidor no se reinicie. "
        "Para dejarlo permanente, descarga el .json y reemplaza `reglas_depositos.json` en la carpeta del proyecto "
        "(la app de escritorio lo lee desde ahí; la web lo toma al subir con `SUBIR_APP.bat`).", icon="ℹ️")

st.divider()
st.subheader("Probar una descripción")
t1, t2 = st.columns([1, 4])
b = t1.selectbox("Banco", dc.BANCOS)
d = t2.text_input("Descripción del depósito", placeholder="Pega aquí la descripción tal como viene en el estado de cuenta")
if d.strip():
    origen, destino = dc.probar(b, d)
    (st.warning if destino == "SIN CLASIFICAR" else st.success)(f"**{destino}**  ·  según {origen}")

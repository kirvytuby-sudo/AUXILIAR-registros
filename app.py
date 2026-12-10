"""
AUXILIAR DE REGISTROS — Punto de entrada con st.navigation()
Controla el sidebar: labels correctos, orden definido, sin páginas duplicadas.
v3 — secciones: Nomina / Ventas / Banco / SAT-IMSS-Contabilidad
     divisores CSS via stNavSectionHeader (2026-08-12)
     rebuild: 2026-10-12
"""
import streamlit as st

pg = st.navigation(
    {
        "": [
            st.Page("pages/0_Inicio.py",                      title="Inicio",                      icon="🏠"),
        ],
        "Nómina": [
            st.Page("pages/1_Pagos_Bancarios.py",             title="Pagos Bancarios",             icon="💼"),
            st.Page("pages/2_Provision_Nomina.py",            title="Provisión de Nómina",         icon="📋"),
            st.Page("pages/14_Poliza_Nomina.py",              title="Póliza de Nómina",            icon="📄"),
            st.Page("pages/18_Poliza_Pago_Nomina.py",         title="Póliza Pago de Nómina",       icon="💸"),
        ],
        "Ventas": [
            st.Page("pages/4_Ventas_del_Dia.py",              title="Ventas del Día",              icon="⛽"),
            st.Page("pages/19_Ventas_del_Dia_Prepago.py",     title="Ventas del Día Prepago",      icon="🏷️"),
            st.Page("pages/20_Ventas_del_Dia_MENA_2024.py",   title="Ventas del Día MENA 2024",    icon="⛽"),
            st.Page("pages/10_Control_Despacho_vs_Ventas.py", title="Control Despacho vs Ventas",  icon="📊"),
        ],
        "Banco": [
            st.Page("pages/11_Depositos_Bancarios.py",        title="Depósitos Bancarios",         icon="🏦"),
            st.Page("pages/17_Depositos_Bancarios_Fortez.py", title="Depósitos Bancarios FORTEZ",  icon="🏧"),
            st.Page("pages/9_Estado_de_Cuenta.py",            title="Estado de Cuenta",            icon="📈"),
            st.Page("pages/8_Conciliacion_Banco_Auxiliar.py", title="Conciliación Banco/Auxiliar", icon="🔀"),
            st.Page("pages/25_Conciliacion_Bancaria_Faltantes.py", title="Conciliación bancaria (faltantes)", icon="🏦"),
            st.Page("pages/26_Reglas_de_Depositos.py",        title="Reglas de depósitos",         icon="⚙️"),
        ],
        "SAT / Contabilidad": [
            st.Page("pages/5_Conciliacion_SAT.py",            title="Conciliación SAT",            icon="🔗"),
            st.Page("pages/6_Reconciliacion.py",              title="Reconciliación",              icon="📑"),
            st.Page("pages/12_Constancia_y_Opinion_SAT.py",   title="Constancia y Opinión SAT",    icon="🏛️"),
            st.Page("pages/21_Facturacion_CFDI.py",           title="Facturación CFDI",            icon="🧾"),
            st.Page("pages/23_Facturas_de_Tickets.py",        title="Facturas de Tickets",         icon="🎫"),
            st.Page("pages/13_Impuestos_PF.py",               title="Impuestos PF",                icon="📊"),
            st.Page("pages/24_Impuestos_PM_SC.py",            title="Impuestos PM S.C.",           icon="🏛️"),
            st.Page("pages/22_Depuracion_de_Cuentas.py",      title="DEPURACIÓN DE CUENTAS",       icon="🧹"),
        ],
    },
    position="sidebar",
)
pg.run()

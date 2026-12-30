# REGLAS DEL PROYECTO — LA SANITARIA

## 🔓 SIN CANDADOS (quitados por orden de KIRVY — 10 dic 2026)

Ningún archivo ni módulo está bloqueado. `conciliacion_nomina.py`, `gui_conciliacion.py` y todos sus módulos
(Ventas del Día, Control de Despacho vs Ventas, Pagos Bancarios, Préstamos, Reconciliación, Provisión de Nómina,
Estado de Cuenta, Conciliación Banco vs Auxiliar, Depósitos Bancarios) pueden modificarse cuando KIRVY lo pida.

### Buenas prácticas (no son candados):
1. Hacer una copia de respaldo en `_HISTORIAL/` antes de cambios grandes en `gui_conciliacion.py` o `conciliacion_nomina.py`.
2. Probar la generación de Excel con una copia de trabajo (`/tmp`) antes de tocar el archivo original.
3. Si se detecta un bug fuera de lo pedido, avisar a KIRVY en lugar de cambiarlo por iniciativa propia.
4. ⚠️ `sat_efirmas.json` NUNCA debe subirse a GitHub.

### Estilo de reportes Excel:
Todos los reportes usan el estilo "azul claro" definido en `_estilo_excel.py` (`aplicar(wb)` / `aplicar_bytes(data)`).
Tema web "Marino con fucsia": #0F2A52 (marino), #EC4899 / #DB2777 (fucsia). Los Excel nuevos deben llamar `_estilo_excel.aplicar(wb)` antes de guardar.

### Arquitectura (actualizado 10 dic 2026):
- **Código compartido** (web y escritorio): `depositos_core.py` (clasificación de depósitos + `reglas_depositos.json` editable por el usuario + alertas),
  `conciliacion_bancaria.py` (conciliación y Excel de faltantes; página web `pages/25_Conciliacion_Bancaria_Faltantes.py`),
  `_estilo_excel.py` (estilo azul claro; en escritorio se instala solo con `instalar_hooks()`).
- La app de escritorio que se ejecuta es `_app/gui_conciliacion.py`; `gui_conciliacion.py` de la raíz es copia idéntica (mantener sincronizadas).
- Pruebas: `PROBAR.bat` (pytest, carpeta `tests/`). Subir a GitHub: `SUBIR_APP.bat` (sube a `main` y verifica que quedó igual).
- Reglas nuevas de depósitos: editar `reglas_depositos.json` (ver ejemplo en `depositos_core.py`), no el código.

### Estado actual (última actualización: 9 Jul 2026 — noche):
- **Constancia y Opinión SAT** (`sat_docs` / `_tab_sat_docs`, métodos `_satdoc_*`) → NUEVO módulo en GUI y en Streamlit (`pages/12_Constancia_y_Opinion_SAT.py`). Genera Constancia de Situación Fiscal y Opinión de Cumplimiento 32-D con e.firma vía librería `satcfdi` (sin captcha). GUI: e.firmas guardadas en `sat_efirmas.json` cifradas con DPAPI de Windows (`_satdoc_protect/_satdoc_unprotect`), PDFs a subcarpeta `SAT_<fecha>` de resultados. Web: e.firmas en Secrets de Streamlit Cloud + candado `app_password`. `Iniciar_Interfaz.bat` auto-instala `satcfdi`. Sin candado (módulo nuevo). ⚠️ `sat_efirmas.json` NUNCA debe subirse a GitHub.
- `conciliacion_nomina.py` → v6 — Pagos Bancarios: cruza PDFs con tabla EMPLEADOS; si fila/PDF indica "prestamo" usa tabla PRÉSTAMOS. `load_poliza()` retorna dict con 'empleados' y 'prestamos'.
- `gui_conciliacion.py` → ~10,768 líneas. Módulos: Pagos Bancarios ✅ | Préstamos ✅ | Ventas del Día ✅ | Provisión ✅ | Estado de Cuenta ✅ | Conciliación SAT ✅ | Conciliación Banco vs Auxiliar ✅ | Control de Despacho vs Ventas ✅ | Depósitos Bancarios ✅
- **Depósitos Bancarios** → BBVA/Banorte/Inbursa → póliza Excel. Selector "PLANTILLA DE DEPOSITOS" (opcional): carga plantilla existente y escribe datos en ella desde fila 4. Sección "Estados de cuenta marcados": tras generar, `_dep_hilo` marca las filas incluidas en la póliza en el archivo original de cada banco (colores: A9C9EF/BBVA, FBBDBD/Banorte, C8E6C9/Inbursa) y guarda copias en temp. `_dep_mostrar_marcados` muestra frame con botones por banco. `_dep_guardar_marcado` abre diálogo "Guardar como" para cada copia marcada. `leer_banco` rastrea `fila_excel` con `enumerate(..., start=ini+1)`..
- **Estado de Cuenta** → `_es_comision` removida en BBVA y Banorte (bug: `"IVA" in desc` coincidía con "EFECTIVALE", "PRIVADO", etc.). Todos los movimientos se muestran individualmente sin agrupar. `ec_parser.py` en GitHub también corregido (commit `6818d2a`).
- **Ventas del Día** → Soporta `.xls` y `.xlsx`. Fechas en formato DD/MM/YYYY. Genera póliza con xlsxwriter. Vista previa inline en `row=6` (`self._vd_tv`). `_vd_cargar_visor_inline` carga primeras 50 filas con openpyxl; se llama desde `_vd_generar_hilo` al terminar.
- **Control de Despacho vs Ventas** → Sub-tab dentro del módulo ⛽ Ventas del Día (wrapper `_tab_ventas_grupo` con `ttk.Notebook` interno). Lee DESPACHOS (col Q=cliente, col W=uuid; uuid="-----" → sin comprobante) y VENTAS DÍA. Genera Excel 3 hojas: Conciliación diaria, Detalle UUID (sin-comprobante en naranja por cliente + CFDIs por RFC, separado por producto GS/GP/GD), Resumen. Sin auto-apertura. Vista previa inline (`self._vdc_tv`).
- **Provisión de Nómina** → Plantilla `PROVICION DE NOMINA.xlsx`. Columnas dinámicas desde CUENTAS: percepciones (A/B), préstamos OtroPago percepción (D/E antes TOTAL 1), deducciones (M/N), préstamos deducción (D/E antes TOTAL 2), neto empleados (G/H y J/K). ISR asimilado → 216-02. Fila 1 numerada 0-based. Estilos: azul corporativo + ámbar totales + verde conciliación. Columna CONCILIACION = TOTAL 1 − TOTAL 2 con diagnóstico en log.
- **Diseño UI** → Tema 06 activo (azul royal #1E3A8A + rosa #FFF0F5). Sidebar izquierda oscura (#111827, 178px) con lista vertical de módulos. Log oscuro (#0D1117). Título: "AUXILIAR DE REGISTROS" (sin empresa). Logo en launcher header. Funciones clave de layout: `_construir_ui`, `_ribbon_add_btn`, `_panel_log`, `_panel_superior` — modificables con orden de KIRVY.
- **Pagos Bancarios — Visor** → Barra inferior con `pack(side="bottom")` que garantiza visibilidad. Muestra nombre del archivo, botones "📂 Abrir en Excel" y "💾 Guardar como", y Treeview de 4 filas con vista previa del Excel. `_conc_cargar_visor` lee con openpyxl (primeras 50 filas). Visor.
- **Pagos Bancarios — Selección PDFs** → Botón "📂 PDFs..." abre `askopenfilenames` (multi-selección). Los PDFs elegidos se categorizan con `clasificar_pdf()` y se cargan directamente en los tres listboxes (Nómina/Complementos/Vacaciones). El botón "Escanear carpeta" sigue disponible para escaneo masivo.
- **Launcher** → Root `App` (Tk) siempre oculto. Launcher es `self._launcher_top` (Toplevel independiente). Usa `wm_attributes("-alpha", 0.0)` para ocultarlo (evita que `withdraw()` afecte otros Toplevels en Windows). `_on_cerrar_launcher`: alpha=0 si hay workspaces; `self.destroy()` directo si no hay nada (sin confirmación). `_abrir_seleccionada` tiene try/except que atrapa errores de init y escribe traceback en `debug_launcher.txt`.
- **Pestañas con ✕** → `_cargar_tab` añade "  ✕" al texto de cada tab. `_asegurar_x_tabs()` retroactivo (llamado en `_ribbon_select`). `_on_tab_close_click` en `<ButtonRelease-1>`: sin filtro de `element` (incompatible con clam/Windows), umbral 40px desde borde derecho del tab. Llama `_toggle_modulo(key)`.
- **FunkyProgressBar** → `__init__` usa try/except al llamar `master.cget("bg")` para compatibilidad con padres `ttk.Frame` (que no soportan `-bg`). Fallback: intenta `cget("background")`, luego `"#CFE7F8"`.

### Formato de altas de cuentas contables (orden de KIRVY — 23 dic 2026, "SIEMPRE RECORDAR"):
Cuando KIRVY pida generar cuentas (proveedores, clientes, bancos, etc.) el Excel SIEMPRE usa el formato de `plantillas_formatos/Cuentas_A_formato.xlsx`:
hoja `Hoja1`, columnas en este orden: Cuenta | Descripcion | Moneda | Agrupador SAT | Cuenta complementaria | Aplica DIOT | DescripcionAux | Rubro | Agrupador.
- Cuenta como TEXTO fijo (sin fórmulas), ej. `201-01-0001-0303`; consecutivo sin repetir cuentas ya existentes (si la pedida ya existe, avisar y usar la siguiente libre).
- Proveedores nacionales: Moneda `MXN`, Agrupador SAT `201.01`, Aplica DIOT vacío.
- Guardar en la carpeta de Descargas.

### Portal de Documentos (otra app de KIRVY):
Carpeta `C:\2026\CLAUDE\Portal-documentos` (repo público `kirvytuby-sudo/Portal-documentos`). Trabajar igual que aquí: respaldo en `_HISTORIAL/`, `PROBAR.bat`, y publicar con `SUBIR_PORTAL.bat`. Reglas completas en su propio `CLAUDE.md`.

### Formato de póliza para subir a Sinube (orden de KIRVY — 29 dic 2026, "guárdalo"):
Plantilla: `plantillas_formatos/Poliza_formato.xlsx`, hoja `Hoja1`, columnas en este orden:
Renglón | Sucursal | Cuenta | Cargo | Abono | Diario | Referencia | Ref. bancaria | Diario | Centro de costos | Proveedor.
- Renglón consecutivo (1,2,3…), Sucursal `Sucursal01`, Cuenta como TEXTO (ej. `110-0001`), Referencia = texto descriptivo.
- Cargo/Abono numéricos en su columna (la otra vacía). Ejemplo de la plantilla: 110-0001 cargo 2115.84 / 211-0001 abono 291.84 / 400-0004 abono 1824.00.
- Guardar en la carpeta de Descargas.

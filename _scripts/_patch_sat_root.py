import sys

ROOT_FILE = r"C:\Users\irvin_x1nk6\Desktop\pages\12_Constancia_y_Opinion_SAT.py"

with open(ROOT_FILE, 'rb') as f:
    content = f.read()

lines = content.split(b'\r\n')
print(f"Archivo: {len(lines)} lineas, {len(content)} bytes")

if b'del_emp_sel' in content:
    print("Ya parchado. Sin cambios.")
    sys.exit(0)

target = b'    st.divider()'
idx = content.find(target)
if idx == -1:
    print("ERROR: No se encontro st.divider()")
    sys.exit(1)

lines_before = content[:idx].split(b'\r\n')
line_num = len(lines_before)
print(f"st.divider() en linea {line_num}")
for i in range(max(0, line_num-4), min(len(lines), line_num+2)):
    print(f"  {i+1}: {lines[i][:80].decode('utf-8', errors='replace')}")

INSERT = (
    b'    st.markdown("#### \xf0\x9f\x97\x91\xef\xb8\x8f Quitar empresa guardada")\r\n'
    b'    _emp_claves_del = sorted(_guardadas.keys())\r\n'
    b'    _col_qsel, _col_qbtn = st.columns([3, 1])\r\n'
    b'    with _col_qsel:\r\n'
    b'        _esel = st.selectbox(\r\n'
    b'            "Empresa", _emp_claves_del, key="del_emp_sel",\r\n'
    b'            format_func=lambda k: f"{k}  \xe2\x80\x94  {str(_guardadas[k].get(\'nombre\', k))[:50]}",\r\n'
    b'            label_visibility="collapsed"\r\n'
    b'        )\r\n'
    b'    with _col_qbtn:\r\n'
    b'        if st.button("\xf0\x9f\x97\x91\xef\xb8\x8f Quitar", key="btn_del_emp",\r\n'
    b'                     use_container_width=True):\r\n'
    b'            _restantes_emp = {k: v for k, v in _guardadas.items() if k != _esel}\r\n'
    b'            if _restantes_emp:\r\n'
    b'                _lineas_emp = []\r\n'
    b'                for _ek, _ed in _restantes_emp.items():\r\n'
    b'                    _lineas_emp.append(f"[empresas.{_ek}]")\r\n'
    b'                    if isinstance(_ed, dict):\r\n'
    b'                        for _ek2, _ev2 in _ed.items():\r\n'
    b'                            _lineas_emp.append(f\'  {_ek2} = "{_ev2}"\')\r\n'
    b'                    _lineas_emp.append("")\r\n'
    b'                st.session_state["del_emp_toml"] = "\\n".join(_lineas_emp).strip()\r\n'
    b'            else:\r\n'
    b'                st.session_state["del_emp_toml"] = ""\r\n'
    b'            st.session_state["del_emp_nombre"] = _esel\r\n'
    b'    if "del_emp_toml" in st.session_state:\r\n'
    b'        _qen = st.session_state.get("del_emp_nombre", "")\r\n'
    b'        _toml_del = st.session_state["del_emp_toml"]\r\n'
    b'        if _toml_del:\r\n'
    b'            st.warning(\r\n'
    b'                f"Reemplaza **toda** la secci\xc3\xb3n `[empresas]` en "\r\n'
    b'                f"Settings \xe2\x86\x92 Secrets con este bloque para borrar **{_qen}**:"\r\n'
    b'            )\r\n'
    b'            st.code(_toml_del, language="toml")\r\n'
    b'        else:\r\n'
    b'            st.warning(\r\n'
    b'                f"Al borrar **{_qen}** no quedan m\xc3\xa1s empresas. "\r\n'
    b'                "Elimina **toda** la secci\xc3\xb3n `[empresas]` de Settings \xe2\x86\x92 Secrets."\r\n'
    b'            )\r\n'
    b'        if st.button("\xe2\x9c\x94 Listo, ya lo actualic\xc3\xa9 en Secrets",\r\n'
    b'                     key="btn_del_emp_done"):\r\n'
    b'            del st.session_state["del_emp_toml"]\r\n'
    b'            st.session_state.pop("del_emp_nombre", None)\r\n'
    b'            st.rerun()\r\n'
)

new_content = content[:idx] + INSERT + content[idx:]
with open(ROOT_FILE, 'wb') as f:
    f.write(new_content)

new_lines = new_content.split(b'\r\n')
print(f"\nListo! {len(new_lines)} lineas, {len(new_content)} bytes")

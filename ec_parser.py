"""
ec_parser.py — Parsers de estados de cuenta bancarios (sin GUI).
Portado desde gui_conciliacion.py para uso en Streamlit.
v2025-07-24 — fix AMEX Corporate Card (Formato A + B)
"""
import re
from datetime import date, datetime
from collections import defaultdict


# ── Utilidad ──────────────────────────────────────────────────────────────────

def parse_fecha(s):
    """Convierte una cadena de fecha a datetime.date, o devuelve la cadena original."""
    for fmt in ("%d/%m/%Y", "%d/%m/%y", "%Y/%m/%d", "%d-%m-%Y",
                "%d-%m-%y", "%Y-%m-%d", "%m/%d/%Y", "%m/%d/%y"):
        try:
            return datetime.strptime(str(s).strip(), fmt).date()
        except ValueError:
            pass
    return str(s).strip()


# ── Parsers por banco ──────────────────────────────────────────────────────────

def _parsear_bbva(texto, tablas, variante="BBVA Débito"):
    """Parser BBVA: tablas pdfplumber → fallback texto DD/MM/YYYY."""
    movimientos = []
    for tbl in tablas:
        if not tbl or len(tbl) < 2:
            continue
        encabezado = [str(c or "").upper() for c in tbl[0]]
        def col_idx(keywords):
            for kw in keywords:
                for i, h in enumerate(encabezado):
                    if kw in h:
                        return i
            return -1
        i_fecha = col_idx(["FECHA"])
        i_desc  = col_idx(["DESCRIPCI", "CONCEPTO", "MOVIMIENTO"])
        i_cargo = col_idx(["CARGO", "RETIRO", "DÉBITO", "DEBITO"])
        i_abono = col_idx(["ABONO", "DEPÓSITO", "DEPOSITO", "CRÉDITO", "CREDITO"])
        i_saldo = col_idx(["SALDO"])
        if i_fecha < 0 or i_desc < 0:
            continue
        for fila in tbl[1:]:
            if not fila or len(fila) <= max(i_fecha, i_desc):
                continue
            f_str = str(fila[i_fecha] or "").strip()
            desc  = str(fila[i_desc]  or "").strip()
            if not f_str or not desc:
                continue
            fecha = parse_fecha(f_str)
            if not fecha or (isinstance(fecha, str) and len(fecha) > 12):
                continue
            def _num(idx):
                if idx < 0 or idx >= len(fila):
                    return 0.0
                try:
                    return float(str(fila[idx] or "0").replace(",","").replace("$","") or "0")
                except Exception:
                    return 0.0
            cargo = _num(i_cargo); abono = _num(i_abono)
            saldo = _num(i_saldo) if i_saldo >= 0 else None
            dep = abono; ret = cargo
            if saldo is not None:
                movimientos.append((fecha, desc, dep, ret, saldo))
            else:
                movimientos.append((fecha, desc, dep, ret))
        if movimientos:
            return movimientos
    # fallback texto
    pat_f = re.compile(r"(\d{2}[/\-]\d{2}[/\-]\d{4})")
    pat_n = re.compile(r"[\d,]+\.\d{2}")
    for linea in texto.splitlines():
        m = pat_f.search(linea)
        if not m:
            continue
        fecha = parse_fecha(m.group(1))
        montos = [float(x.replace(",","")) for x in pat_n.findall(linea)]
        if not montos:
            continue
        desc = linea[:m.start()].strip() + " " + linea[m.end():].strip()
        desc = re.sub(r"[\d,]+\.\d{2}", "", desc).strip() or "—"
        if len(montos) >= 3:
            cargo, abono, saldo = montos[-3], montos[-2], montos[-1]
            movimientos.append((fecha, desc, abono, cargo, saldo))
        elif len(montos) == 2:
            monto, saldo = montos
            movimientos.append((fecha, desc, monto, 0.0, saldo))
        elif len(montos) == 1:
            movimientos.append((fecha, desc, montos[0], 0.0))
    return movimientos


def _parsear_bbva_cashmanagement(ruta, pdfplumber_mod):
    """Parser BBVA Cash Management posicional.
    Soporta PDFs digitales (pdfplumber extract_words) y PDFs imagen escaneados
    (fallback OCR vía pdf2image + pytesseract image_to_data).
    """
    MESES = {"ENE":1,"FEB":2,"MAR":3,"ABR":4,"MAY":5,"JUN":6,
             "JUL":7,"AGO":8,"SEP":9,"OCT":10,"NOV":11,"DIC":12}
    pat_fecha = re.compile(
        r"^(\d{2})/(ENE|FEB|MAR|ABR|MAY|JUN|JUL|AGO|SEP|OCT|NOV|DIC)$", re.IGNORECASE)
    pat_monto = re.compile(r"^\d{1,3}(?:,\d{3})*\.\d{2}$")
    movimientos = []

    with pdfplumber_mod.open(ruta) as pdf:
        anio = date.today().year  # default; se actualiza con el año real del PDF (solo pág. 1 lo trae)
        for page in pdf.pages:
            words = page.extract_words(keep_blank_chars=False, x_tolerance=2, y_tolerance=3)
            if not words:
                continue
            rows_tmp = defaultdict(list)
            for w in words:
                rows_tmp[round(w["top"])].append(w)

            x_cargo_hdr = x_abono_hdr = x_saldo_hdr = None
            for y_h in sorted(rows_tmp.keys()):
                row_w = rows_tmp[y_h]
                row_texts = [w["text"].upper() for w in row_w]
                if "CARGOS" in row_texts and "ABONOS" in row_texts:
                    for w in sorted(row_w, key=lambda w: w["x0"]):
                        t = w["text"].upper()
                        if t == "CARGOS" and x_cargo_hdr is None:
                            x_cargo_hdr = w["x0"]
                        elif t == "ABONOS" and x_abono_hdr is None:
                            x_abono_hdr = w["x0"]
                        elif t in ("OPERACIÓN","OPERACION","LIQUIDACIÓN","LIQUIDACION") \
                             and x_saldo_hdr is None:
                            x_saldo_hdr = w["x0"]
                    break
            if x_cargo_hdr is None or x_abono_hdr is None:
                continue

            x_sep   = (x_cargo_hdr + x_abono_hdr) / 2
            x_saldo = x_saldo_hdr if x_saldo_hdr else x_abono_hdr + 50
            rows = rows_tmp

            texto_pag = page.extract_text() or ""
            m_anio = re.search(r"/(\d{4})", texto_pag)
            if m_anio:
                _y = int(m_anio.group(1))
                if 2000 <= _y <= 2100:
                    anio = _y

            pat_solo_num = re.compile(r"^[\d\s]+$")
            pat_hex      = re.compile(r"^[0-9A-Fa-f]{8,}$")
            pat_clabe    = re.compile(r"^\d{10,}$")
            _SKIP_CONT = ("BBVA MEXICO","AV. PASEO DE","ESTIMADO CLIENTE",
                          "SU ESTADO DE CUENTA","TOTAL DE MOVIMIENTOS","TOTAL IMPORTE",
                          "INSTITUCION DE BANCA")

            def _util_cont(tok):
                t = tok.strip()
                if not t or len(t) < 3: return False
                if pat_clabe.match(t): return False
                if pat_hex.match(t): return False
                if pat_solo_num.match(t): return False
                if len(t) > 100: return False
                letters = sum(1 for c in t if c.isalpha())
                if letters < 4: return False
                tu = t.upper()
                if any(s in tu for s in _SKIP_CONT): return False
                return True

            cur_fecha = cur_desc = None
            cur_dep = cur_ret = 0.0
            cur_saldo = None
            cur_conts = []

            def _flush():
                if cur_fecha is None or cur_desc is None:
                    return
                utiles = [c for c in cur_conts if _util_cont(c)]
                desc_final = cur_desc
                if utiles:
                    # Unir tal como aparece en el PDF: espacio simple, sin límite artificial
                    desc_final = (cur_desc + " " + " ".join(utiles)).strip()
                if cur_saldo is not None:
                    movimientos.append((cur_fecha, desc_final, cur_dep, cur_ret, cur_saldo))
                else:
                    movimientos.append((cur_fecha, desc_final, cur_dep, cur_ret))

            for y in sorted(rows.keys()):
                ws2 = sorted(rows[y], key=lambda w: w["x0"])
                tokens = [w["text"] for w in ws2]
                xs     = [w["x0"]  for w in ws2]
                if len(tokens) < 2:
                    continue
                m1 = pat_fecha.match(tokens[0])
                m2 = pat_fecha.match(tokens[1]) if len(tokens) > 1 else None
                if m1 and m2:
                    _flush(); cur_conts = []
                    try:
                        dia = int(m1.group(1))
                        mes = MESES[m1.group(2).upper()]
                        cur_fecha = date(anio, mes, dia)
                    except Exception:
                        cur_fecha = None; continue
                    cur_dep = cur_ret = 0.0; cur_saldo = None
                    for tok, x in zip(tokens, xs):
                        if not pat_monto.match(tok): continue
                        val = float(tok.replace(",", ""))
                        if x >= x_saldo - 5:   cur_saldo = val
                        elif x >= x_sep:        cur_dep   = val
                        else:                   cur_ret   = val
                    if cur_dep == 0.0 and cur_ret == 0.0:
                        cur_fecha = None; continue
                    desc_tokens = []
                    for tok in tokens[3:]:
                        if pat_monto.match(tok): break
                        desc_tokens.append(tok)
                    cur_desc = " ".join(desc_tokens).strip() or (tokens[2] if len(tokens) > 2 else "")
                elif cur_fecha is not None:
                    line = " ".join(tokens).strip()
                    if line: cur_conts.append(line)
            _flush()

    if movimientos:
        return movimientos

    # ── OCR fallback: PDF escaneado (extract_words devuelve vacío) ────────────
    try:
        from pdf2image import convert_from_path as _cvt
        import pytesseract as _tsr
        from pytesseract import Output as _TsrOut
    except ImportError:
        return movimientos

    try:
        # Determinar DPI seguro según tamaño del PDF
        try:
            import pdfplumber as _ppl_sz2
            with _ppl_sz2.open(ruta) as _pdf_sz2:
                _n_pags2 = len(_pdf_sz2.pages)
        except Exception:
            _n_pags2 = 999
        _dpi2 = 200 if _n_pags2 <= 10 else (150 if _n_pags2 <= 20 else 120)
        imgs = _cvt(ruta, dpi=_dpi2)
    except Exception:
        return movimientos

    def _agrupar_filas_ocr(data):
        """Agrupa palabras OCR en filas con tolerancia de 8px."""
        words_raw = []
        for i, conf in enumerate(data['conf']):
            if int(conf) < 20:
                continue
            txt = data['text'][i].strip()
            if not txt:
                continue
            words_raw.append({'text': txt, 'x0': data['left'][i],
                               'top': data['top'][i] + data['height'][i] // 2})
        if not words_raw:
            return defaultdict(list)
        words_raw.sort(key=lambda w: w['top'])
        rows = defaultdict(list)
        cur_y = words_raw[0]['top']
        row_key = cur_y
        for w in words_raw:
            if abs(w['top'] - cur_y) > 8:
                cur_y = w['top']
                row_key = cur_y
            rows[row_key].append(w)
        return rows

    # ── Pasada 1: OCR de todas las páginas; header y año se buscan globalmente ─
    anio_ocr = date.today().year
    x_cargo_hdr = x_abono_hdr = x_saldo_hdr = None
    all_page_rows = []

    for img in imgs:
        data = _tsr.image_to_data(img, output_type=_TsrOut.DICT, config='--psm 6')
        rows_tmp = _agrupar_filas_ocr(data)
        all_page_rows.append(rows_tmp)

        # Actualizar año si se encuentra en esta página
        for y_h in sorted(rows_tmp.keys()):
            raw_line = ' '.join(w['text'] for w in rows_tmp[y_h])
            m_yr = re.search(r'/(\d{4})', raw_line)
            if m_yr:
                yp = int(m_yr.group(1))
                if 2000 <= yp <= 2100:
                    anio_ocr = yp
                    break

        # Buscar header CARGOS/ABONOS si aún no encontrado
        if x_cargo_hdr is None:
            for y_h in sorted(rows_tmp.keys()):
                row_w = rows_tmp[y_h]
                row_texts = [w['text'].upper() for w in row_w]
                if 'CARGOS' in row_texts and 'ABONOS' in row_texts:
                    for w in sorted(row_w, key=lambda w: w['x0']):
                        t = w['text'].upper()
                        if t == 'CARGOS' and x_cargo_hdr is None:
                            x_cargo_hdr = w['x0']
                        elif t == 'ABONOS' and x_abono_hdr is None:
                            x_abono_hdr = w['x0']
                        elif t in ('OPERACION', 'OPERACIÓN', 'LIQUIDACION', 'LIQUIDACIÓN') \
                                and x_saldo_hdr is None:
                            x_saldo_hdr = w['x0']
                    break

    if x_cargo_hdr is None or x_abono_hdr is None:
        return movimientos

    x_sep   = (x_cargo_hdr + x_abono_hdr) / 2
    x_saldo = x_saldo_hdr if x_saldo_hdr else x_abono_hdr + 50

    # ── Pasada 2: extraer movimientos de cada página con coordenadas globales ──
    _SKIP_CONT_OCR = ("BBVA MEXICO", "AV. PASEO", "ESTIMADO CLIENTE",
                      "SU ESTADO DE CUENTA", "TOTAL DE MOVIMIENTOS",
                      "TOTAL IMPORTE", "INSTITUCION DE BANCA",
                      "TAMBI", "CON BBVA ADELANTE", "WWW.",
                      "LA GAT REAL", "PUEDE CONSULTARLO",
                      "EL CUAL PUEDE", "SU CONTRATO")

    _OCR_DIG = {'S': '3', 's': '3', 'B': '8', 'b': '6', 'G': '6', 'g': '9',
                'O': '0', 'o': '0', 'l': '1', 'I': '1', 'Z': '2', 'z': '2'}

    def _util_cont_ocr(tok):
        t = tok.strip()
        if not t or len(t) < 3: return False
        if re.match(r'^\d{10,}$', t): return False
        if re.match(r'^[\d\s]+$', t): return False
        if len(t) > 100: return False
        if sum(1 for c in t if c.isalpha()) < 4: return False
        if any(s in t.upper() for s in _SKIP_CONT_OCR): return False
        return True

    def _fix_fecha_tok(tok):
        sl = tok.split('/')
        if len(sl) != 2:
            return tok
        dia_s = ''.join(_OCR_DIG.get(c, c) for c in sl[0])
        return dia_s + '/' + sl[1]

    for rows_tmp in all_page_rows:
        cur_fecha = cur_desc = None
        cur_dep = cur_ret = 0.0
        cur_saldo = None
        cur_conts = []

        def _flush_ocr():
            if cur_fecha is None or cur_desc is None:
                return
            utiles = [c for c in cur_conts if _util_cont_ocr(c)]
            desc_f = (cur_desc + " " + " ".join(utiles)).strip() if utiles else cur_desc
            if cur_saldo is not None:
                movimientos.append((cur_fecha, desc_f, cur_dep, cur_ret, cur_saldo))
            else:
                movimientos.append((cur_fecha, desc_f, cur_dep, cur_ret))

        for y in sorted(rows_tmp.keys()):
            ws2 = sorted(rows_tmp[y], key=lambda w: w['x0'])
            tokens_raw = [w['text'] for w in ws2]
            xs         = [w['x0']  for w in ws2]
            if len(tokens_raw) < 2:
                continue
            tokens = [_fix_fecha_tok(tokens_raw[0]),
                      _fix_fecha_tok(tokens_raw[1])] + list(tokens_raw[2:])
            m1 = pat_fecha.match(tokens[0])
            m2 = pat_fecha.match(tokens[1]) if len(tokens) > 1 else None
            if m1 and m2:
                _flush_ocr(); cur_conts = []
                try:
                    dia = int(m1.group(1))
                    mes = MESES[m1.group(2).upper()]
                    cur_fecha = date(anio_ocr, mes, dia)
                except Exception:
                    cur_fecha = None; continue
                cur_dep = cur_ret = 0.0; cur_saldo = None
                for tok, x in zip(tokens, xs):
                    if not pat_monto.match(tok): continue
                    val = float(tok.replace(',', ''))
                    if x >= x_saldo - 20:
                        cur_saldo = val
                    elif x >= x_sep:
                        cur_dep = val
                    else:
                        cur_ret = val
                if cur_dep == 0.0 and cur_ret == 0.0:
                    cur_fecha = None; continue
                desc_tokens = []
                for tok in tokens[3:]:
                    if pat_monto.match(tok): break
                    desc_tokens.append(tok)
                cur_desc = " ".join(desc_tokens).strip() or (tokens[2] if len(tokens) > 2 else "")
            elif cur_fecha is not None:
                line = " ".join(tokens).strip()
                if line: cur_conts.append(line)
        _flush_ocr()

    return movimientos


def _parsear_bbva_libreton(ruta, pdfplumber_mod):
    """Parser BBVA Libretón / Cuenta Digital.

    El header CARGOS/ABONOS sólo aparece en la página de resumen;
    se hace un pre-pase global para obtener las posiciones X y luego
    se procesan todas las páginas con esas referencias.
    Fechas en formato DD/ABR.
    """
    MESES = {"ENE":1,"FEB":2,"MAR":3,"ABR":4,"MAY":5,"JUN":6,
             "JUL":7,"AGO":8,"SEP":9,"OCT":10,"NOV":11,"DIC":12}
    pat_fecha = re.compile(
        r"^(\d{2})/(ENE|FEB|MAR|ABR|MAY|JUN|JUL|AGO|SEP|OCT|NOV|DIC)$", re.IGNORECASE)
    pat_monto = re.compile(r"^\d{1,3}(?:,\d{3})*\.\d{2}$")
    movimientos = []

    # ── Pre-pase: obtener x_cargo, x_abono, x_saldo de cualquier página ────────
    x_cargo_hdr = x_abono_hdr = x_saldo_hdr = None
    all_page_rows = []   # lista de defaultdict(list) por página
    anio_global = date.today().year

    with pdfplumber_mod.open(ruta) as pdf:
        for page in pdf.pages:
            words = page.extract_words(keep_blank_chars=False, x_tolerance=2, y_tolerance=3)
            rows_tmp = defaultdict(list)
            for w in words:
                rows_tmp[round(w["top"])].append(w)
            all_page_rows.append(rows_tmp)

            # Año del documento
            txt = page.extract_text() or ""
            m_anio = re.search(r"/(\d{4})", txt)
            if m_anio:
                anio_global = int(m_anio.group(1))

            # Buscar fila header con CARGOS y ABONOS
            if x_cargo_hdr is None:
                for y_h in sorted(rows_tmp.keys()):
                    row_w = rows_tmp[y_h]
                    row_texts = [w["text"].upper() for w in row_w]
                    if "CARGOS" in row_texts and "ABONOS" in row_texts:
                        for w in sorted(row_w, key=lambda w: w["x0"]):
                            t = w["text"].upper()
                            if t == "CARGOS" and x_cargo_hdr is None:
                                x_cargo_hdr = w["x0"]
                            elif t == "ABONOS" and x_abono_hdr is None:
                                x_abono_hdr = w["x0"]
                            elif t in ("OPERACION","OPERACIÓN","LIQUIDACION","LIQUIDACIÓN") \
                                 and x_saldo_hdr is None:
                                x_saldo_hdr = w["x0"]
                        break

    if x_cargo_hdr is None or x_abono_hdr is None:
        return []

    x_sep   = (x_cargo_hdr + x_abono_hdr) / 2
    x_saldo = x_saldo_hdr if x_saldo_hdr else (x_abono_hdr + 45)

    _SKIP_ROWS = ("BBVA MEXICO","AV. PASEO","ESTADO DE CUENTA","LIBRETON","PAGINA",
                  "NO. DE CUENTA","NO. DE CLIENTE","LA GAT","DETALLE DE",
                  "TOTAL IMPORTE","TOTAL DE MOVIMIENTOS","TOTAL MOVIMIENTOS",
                  "SALDO INICIAL","DEPOSITOS / ABONOS","RETIROS / CARGOS",
                  "INTERESES A FAVOR","ISR RETENIDO","SALDO PROMEDIO")

    def _es_ruido(tokens):
        txt = " ".join(tokens).upper()
        return any(s in txt for s in _SKIP_ROWS)

    # ── Procesar todas las páginas con las posiciones fijas ─────────────────────
    for rows_tmp in all_page_rows:
        cur_fecha = cur_desc = None
        cur_dep = cur_ret = 0.0
        cur_saldo = None

        def _flush():
            nonlocal cur_fecha, cur_desc, cur_dep, cur_ret, cur_saldo
            if cur_fecha is not None and cur_desc is not None and (cur_dep or cur_ret):
                if cur_saldo is not None:
                    movimientos.append((cur_fecha, cur_desc, cur_dep, cur_ret, cur_saldo))
                else:
                    movimientos.append((cur_fecha, cur_desc, cur_dep, cur_ret))
            cur_fecha = cur_desc = None
            cur_dep = cur_ret = 0.0
            cur_saldo = None

        def _clasificar_montos(tokens, xs):
            """Clasifica los montos de una fila según su columna X."""
            nonlocal cur_dep, cur_ret, cur_saldo
            for tok, x in zip(tokens, xs):
                if not pat_monto.match(tok):
                    continue
                val = float(tok.replace(",", ""))
                if x >= x_saldo - 5:
                    cur_saldo = val
                elif x >= x_sep:
                    if cur_dep == 0.0:
                        cur_dep = val
                else:
                    if cur_ret == 0.0:
                        cur_ret = val

        for y in sorted(rows_tmp.keys()):
            ws2 = sorted(rows_tmp[y], key=lambda w: w["x0"])
            tokens = [w["text"] for w in ws2]
            xs     = [w["x0"]  for w in ws2]

            if not tokens or _es_ruido(tokens):
                continue

            m1 = pat_fecha.match(tokens[0]) if tokens else None
            m2 = pat_fecha.match(tokens[1]) if len(tokens) > 1 else None

            if m1 and m2:
                # Nueva transacción
                _flush()
                try:
                    dia = int(m2.group(1))   # fecha de liquidación
                    mes = MESES[m2.group(2).upper()]
                    cur_fecha = date(anio_global, mes, dia)
                except Exception:
                    cur_fecha = None; continue
                cur_dep = cur_ret = 0.0; cur_saldo = None
                # Tokens después de las dos fechas
                rest_tokens = tokens[2:]
                rest_xs     = xs[2:]
                desc_parts = []
                for tok, x in zip(rest_tokens, rest_xs):
                    if pat_monto.match(tok):
                        val = float(tok.replace(",", ""))
                        if x >= x_saldo - 5:
                            cur_saldo = val
                        elif x >= x_sep:
                            if cur_dep == 0.0: cur_dep = val
                        else:
                            if cur_ret == 0.0: cur_ret = val
                    else:
                        desc_parts.append(tok)
                cur_desc = " ".join(desc_parts).strip() or None

            elif cur_fecha is not None:
                # Fila de continuación
                has_monto = any(pat_monto.match(t) for t in tokens)
                if has_monto:
                    _clasificar_montos(tokens, xs)
                    # Si descripción aún vacía, tomar tokens no-monto de esta fila
                    if cur_desc is None:
                        non_amt = [t for t, x in zip(tokens, xs)
                                   if not pat_monto.match(t) and x < x_cargo_hdr]
                        if non_amt:
                            cur_desc = " ".join(non_amt).strip()

        _flush()

    return movimientos


def _parsear_bbva_pyme(texto):
    """Parser BBVA Maestra PYME."""
    MESES = {"ENE":1,"FEB":2,"MAR":3,"ABR":4,"MAY":5,"JUN":6,
             "JUL":7,"AGO":8,"SEP":9,"OCT":10,"NOV":11,"DIC":12}
    y = re.search(r"\b(20\d{2})\b", texto)
    anio = int(y.group(1)) if y else date.today().year
    pat = re.compile(
        r"^(\d{2})/(ENE|FEB|MAR|ABR|MAY|JUN|JUL|AGO|SEP|OCT|NOV|DIC)"
        r"\s+\d{2}/[A-Z]{3}\s+(\w+)\s+(.*?)$", re.IGNORECASE)
    pat_monto = re.compile(r"([\d,]+\.\d{2})")
    _BBVA_SKIP = ("BBVA MEXICO","MAESTRA PYME BBVA","ESTADO DE CUENTA",
                  "PAGINA ","PÁGINA ","NO. CUENTA","NO. CLIENTE",
                  "FECHA SALDO","OPER LIQ COD","AV. PASEO DE LA REFORMA",
                  "R.F.C. BBA","ALCALDIA","CIUDAD DE MEXICO")
    movimientos = []
    cur_fecha = cur_cod = cur_desc = None
    cur_dep = cur_ret = 0.0; cur_saldo = None; cur_conts = []

    def _flush_bbva():
        if cur_fecha is None or cur_desc is None: return
        desc = cur_desc
        if cur_conts:
            utiles = []
            for cl in cur_conts[:6]:
                if len(cl) > 120: continue
                if re.match(r"^\d{6,}", cl): continue
                if re.match(r"^BNET", cl, re.I): continue
                if re.match(r"^\d+TRANSFERENCIA", cl, re.I): continue
                utiles.append(cl.strip())
            if utiles: desc = desc + " | " + " ".join(utiles)
        desc = re.sub(r"\s+", " ", desc).strip() or "—"
        if cur_saldo is not None:
            movimientos.append((cur_fecha, desc, cur_dep, cur_ret, cur_saldo))
        else:
            movimientos.append((cur_fecha, desc, cur_dep, cur_ret))

    for line in texto.splitlines():
        lu = line.strip().upper()
        if any(s in lu for s in _BBVA_SKIP): continue
        m = pat.match(line.strip())
        if m:
            _flush_bbva()
            dia = int(m.group(1)); mes_str = m.group(2).upper()
            cur_cod = m.group(3); resto = m.group(4).strip()
            try: cur_fecha = date(anio, MESES[mes_str], dia)
            except Exception: cur_fecha = None; continue
            numeros = [float(x.replace(",","")) for x in pat_monto.findall(resto)]
            if not numeros: cur_fecha = None; continue
            monto = numeros[0]
            is_abono = (cur_cod.upper() == "V45")
            cur_dep = monto if is_abono else 0.0
            cur_ret = 0.0 if is_abono else monto
            cur_desc = re.sub(r"\s+", " ", pat_monto.sub("", resto)).strip() or cur_cod
            cur_saldo = numeros[-1] if len(numeros) >= 2 else None
            cur_conts = []
        else:
            if cur_fecha is not None and line.strip():
                cur_conts.append(line.strip())
    _flush_bbva()

    return movimientos


def _parsear_banamex(texto, variante="Banamex Débito"):
    """Parser Citibanamex MiCuenta."""
    MESES = {"ENE":1,"FEB":2,"MAR":3,"ABR":4,"MAY":5,"JUN":6,
             "JUL":7,"AGO":8,"SEP":9,"OCT":10,"NOV":11,"DIC":12}
    anio_m = re.search(r"AL\s+\d+\s+DE\s+\w+\s+DE\s+(20\d{2})", texto, re.I)
    anio = int(anio_m.group(1)) if anio_m else date.today().year
    si_m = re.search(r"Saldo Anterior\s+\$?([\d,]+\.\d{2})", texto)
    saldo_ant = float(si_m.group(1).replace(",","")) if si_m else 0.0
    pat_fecha = re.compile(
        r"^(\d{1,2})\s+(ENE|FEB|MAR|ABR|MAY|JUN|JUL|AGO|SEP|OCT|NOV|DIC)\s+(.*?)$", re.IGNORECASE)
    pat_fin   = re.compile(r"([\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s*$")
    pat_num   = re.compile(r"([\d,]+\.\d{2})")
    pat_skip  = re.compile(
        r"^ESTADO DE CUENTA|^CLIENTE:|^P[aá]gina\s*\d|^IRVING|"
        r"Centro de Atenci|^Ciudad de M[eé]xico|^Resto del pa[ií]s|"
        r"^DETALLE DE OPERACIONES|^FECHA\s+CONCEPTO|^\d{6}\.", re.IGNORECASE)
    pat_fin_det = re.compile(
        r"GRAFICO TRANSACCIONAL|Otros cargos|TOTAL DE MOVIMIENTOS|"
        r"CONCEPTOS\s*$|ClavProd Serv|SUBTOTALES", re.IGNORECASE)
    lineas = texto.splitlines(); i = 0; movimientos = []; saldo_act = saldo_ant
    while i < len(lineas):
        linea = lineas[i].strip()
        if pat_fin_det.search(linea): break
        m = pat_fecha.match(linea)
        if not m: i += 1; continue
        dia, mes_str, desc_ini = int(m.group(1)), m.group(2).upper(), m.group(3).strip()
        if re.search(r"SALDO ANTERIOR", desc_ini, re.I):
            nums = pat_num.findall(desc_ini)
            if nums: saldo_act = float(nums[-1].replace(",",""))
            i += 1; continue
        if re.search(r"^(FECHA|CONCEPTO|RETIROS|DEPOSITOS)", desc_ini, re.I):
            i += 1; continue
        try: fecha = date(anio, MESES[mes_str], dia)
        except Exception: i += 1; continue
        j = i + 1; bloque_lines = [linea]
        while j < len(lineas):
            nl = lineas[j].strip()
            if pat_fin_det.search(nl): break
            if pat_fecha.match(nl): break
            if pat_skip.search(nl): j += 1; continue
            if nl: bloque_lines.append(nl)
            j += 1
        monto = None; saldo_nuevo = None
        for bl in reversed(bloque_lines):
            pm = pat_fin.search(bl)
            if pm:
                monto = float(pm.group(1).replace(",",""))
                saldo_nuevo = float(pm.group(2).replace(",",""))
                break
        if saldo_nuevo is not None:
            diff = round(saldo_nuevo - saldo_act, 2)
            if monto is None: monto = abs(diff)
            dep = monto if diff >= 0 else 0.0
            ret = 0.0 if diff >= 0 else monto
            saldo_act = saldo_nuevo
            desc = re.sub(r"\s*([\d,]+\.\d{2})\s*", " ", desc_ini).strip()
            desc = re.sub(r"\s+", " ", desc).strip() or "—"
            movimientos.append((fecha, desc, dep, ret, saldo_nuevo))
        i = j
    return movimientos


def _parsear_santander(texto):
    """Parser Santander/HSBC/Banregio."""
    MESES = {"ENE":1,"FEB":2,"MAR":3,"ABR":4,"MAY":5,"JUN":6,
             "JUL":7,"AGO":8,"SEP":9,"OCT":10,"NOV":11,"DIC":12}
    pat_fecha = re.compile(r"^(\d{2})-([A-Z]{3})-(\d{4})\s+(\d+)\s+(.*?)$")
    pat_monto = re.compile(r"([\d,]+\.\d{2})")
    movimientos = []; saldo_ant = None
    si_m = re.search(
        r"(?:SALDO\s+FINAL\s+DEL\s+PERIODO\s+ANTERIOR|SALDO\s+ANTERIOR|Saldo\s+inicial)"
        r"[:\s\$]*([\d,]+\.\d{2})", texto, re.I)
    if si_m:
        try: saldo_ant = float(si_m.group(1).replace(",",""))
        except Exception: pass
    lineas = texto.splitlines(); i = 0
    while i < len(lineas):
        m = pat_fecha.match(lineas[i].strip())
        if not m: i += 1; continue
        dia = int(m.group(1)); mes_str = m.group(2); year = int(m.group(3))
        desc_ini = m.group(5).strip()
        if mes_str not in MESES: i += 1; continue
        try: fecha = date(year, MESES[mes_str], dia)
        except Exception: i += 1; continue
        j = i + 1; bloque = desc_ini
        while j < len(lineas) and not pat_fecha.match(lineas[j].strip()):
            nl = lineas[j].strip()
            if nl: bloque += " " + nl
            j += 1
        montos = [float(x.replace(",","")) for x in pat_monto.findall(bloque)]
        if montos:
            saldo = montos[-1]; monto = montos[-2] if len(montos) >= 2 else 0.0
            if saldo_ant is not None:
                diff = round(saldo - saldo_ant, 2)
                dep, ret = (monto, 0.0) if diff >= 0 else (0.0, monto)
            else:
                dep, ret = monto, 0.0
            desc = pat_monto.sub("", desc_ini).strip()
            desc = re.sub(r"\s+", " ", desc).strip() or "—"
            saldo_ant = saldo
            movimientos.append((fecha, desc, dep, ret, saldo))
        i = j
    if not movimientos:
        pat_f2 = re.compile(r"(\d{2}/\d{2}/\d{4})")
        for linea in texto.splitlines():
            m2 = pat_f2.search(linea)
            if not m2: continue
            fecha = parse_fecha(m2.group(1))
            montos = [float(x.replace(",","")) for x in pat_monto.findall(linea)]
            if not montos: continue
            saldo = montos[-1]; monto = montos[-2] if len(montos) >= 2 else 0.0
            if saldo_ant is not None:
                diff = round(saldo - saldo_ant, 2)
                dep, ret = (monto, 0.0) if diff >= 0 else (0.0, monto)
            else:
                dep, ret = monto, 0.0
            desc = pat_f2.sub("", linea); desc = pat_monto.sub("", desc).strip() or "—"
            saldo_ant = saldo
            movimientos.append((fecha, desc, dep, ret, saldo))
    return movimientos


def _parsear_scotiabank(texto, tablas=None):
    """Parser Scotiabank."""
    MESES = {"ENE":1,"FEB":2,"MAR":3,"ABR":4,"MAY":5,"JUN":6,
             "JUL":7,"AGO":8,"SEP":9,"OCT":10,"NOV":11,"DIC":12,
             "JAN":1,"APR":4,"AUG":8,"OCT":10,"NOV":11,"DEC":12}
    anio = 2024
    y4 = re.search(r"\b(20\d{2})\b", texto)
    if y4: anio = int(y4.group(1))
    else:
        y2 = re.search(r"\b(\d{2})[/\-](\d{2})[/\-](\d{2})\b", texto)
        if y2: anio = 2000 + int(y2.group(3))
    pat_fecha = re.compile(r"^(\d{2})\s+([A-Z]{3})\s+(.*?)$")
    pat_monto_d = re.compile(r"\$([\d,]+\.\d{2})")
    pat_monto   = re.compile(r"([\d,]+\.\d{2})")
    movimientos = []; saldo_ant = None
    si_m = re.search(r"(?:Saldo\s+inicial|SALDO\s+ANTERIOR|Saldo\s+anterior)[^\d]+([\d,]+\.\d{2})", texto, re.I)
    if si_m:
        try: saldo_ant = float(si_m.group(1).replace(",",""))
        except Exception: pass
    lineas = texto.splitlines(); i = 0
    while i < len(lineas):
        m = pat_fecha.match(lineas[i].strip())
        if not m: i += 1; continue
        dia = int(m.group(1)); mes_str = m.group(2); desc_ini = m.group(3).strip()
        if mes_str not in MESES or dia < 1 or dia > 31: i += 1; continue
        try: fecha = date(anio, MESES[mes_str], dia)
        except Exception: i += 1; continue
        j = i + 1; bloque_lines = [desc_ini]
        while j < len(lineas) and not pat_fecha.match(lineas[j].strip()):
            nl = lineas[j].strip()
            if nl: bloque_lines.append(nl)
            j += 1
        bloque = " ".join(bloque_lines)
        montos = [float(x.replace(",","")) for x in pat_monto_d.findall(bloque)]
        if not montos: montos = [float(x.replace(",","")) for x in pat_monto.findall(bloque)]
        if montos:
            saldo = montos[-1]; monto = montos[-2] if len(montos) >= 2 else 0.0
            if saldo_ant is not None:
                diff = round(saldo - saldo_ant, 2)
                dep, ret = (monto, 0.0) if diff >= 0 else (0.0, monto)
            else:
                dep, ret = monto, 0.0
            desc = pat_monto_d.sub("", desc_ini); desc = pat_monto.sub("", desc).strip() or "—"
            desc = re.sub(r"\s+", " ", desc).strip() or "—"
            saldo_ant = saldo
            movimientos.append((fecha, desc, dep, ret, saldo))
        i = j
    return movimientos


def _parsear_inbursa(texto):
    """Parser Inbursa — soporta dos formatos según año/versión del PDF:

    Formato A (PDF ≥ 2024): "OCT. [DD?] REF CONCEPTO  cargo/abono  saldo"
        · Mes con punto: 'OCT.', 'ENE.', etc.
        · Los montos están en la MISMA línea que el mes.
        · El día puede estar en la misma línea ('OCT. 11 ref concepto')
          o en la SIGUIENTE ('OCT. ref concepto … \\n02 ref2').

    Formato B (PDF ≤ 2023): "ENE 02 REF CONCEPTO"  (sin punto)
        · Los montos están en líneas POSTERIORES al encabezado.
        · Todos los datos hasta el siguiente 'MMM DD' forman el bloque.

    Detección automática: si el texto contiene 'MMM.\\s' (con punto) → Formato A,
    de lo contrario → Formato B.
    """
    MESES = {"ENE":1,"FEB":2,"MAR":3,"ABR":4,"MAY":5,"JUN":6,
             "JUL":7,"AGO":8,"SEP":9,"OCT":10,"NOV":11,"DIC":12}
    year_m = re.search(r"\b(20\d{2})\b", texto)
    anio = int(year_m.group(1)) if year_m else date.today().year
    pat_monto = re.compile(r"([\d,]+\.\d{2})")
    movimientos = []
    saldo_ant = None
    lineas = texto.splitlines()

    usa_punto = bool(re.search(r"^[A-Z]{3}\.\s", texto, re.MULTILINE))

    # ── Formato A: montos en la misma línea, día a veces en línea siguiente ──
    if usa_punto:
        pat_enc = re.compile(r"^([A-Z]{3})\.\s+(.*)")
        pat_dia_ini = re.compile(r"^(\d{1,2})\s+(.*)")
        pat_dia_sola = re.compile(r"^(\d{1,2})\s*$")

        i = 0
        while i < len(lineas):
            m = pat_enc.match(lineas[i])
            if not m or m.group(1) not in MESES:
                i += 1; continue
            mes_str = m.group(1)
            resto   = m.group(2).strip()
            if re.search(r"\b(REFERENCIA|CONCEPTO|FECHA)\b", resto):
                i += 1; continue

            # Intentar extraer el día del inicio de `resto`
            dia = None
            m_dia = pat_dia_ini.match(resto)
            if m_dia:
                d = int(m_dia.group(1))
                if 1 <= d <= 31:
                    dia   = d
                    resto = m_dia.group(2).strip()
            # Si el día no estaba en esta línea, buscar en la siguiente
            if dia is None and i + 1 < len(lineas):
                sig = lineas[i + 1].strip()
                m_dia2 = pat_dia_ini.match(sig) or pat_dia_sola.match(sig)
                if m_dia2:
                    d = int(m_dia2.group(1))
                    if 1 <= d <= 31:
                        dia = d
            if dia is None:
                dia = 1  # fallback

            try:
                fecha = date(anio, MESES[mes_str], dia)
            except Exception:
                i += 1; continue

            montos = []
            for s in pat_monto.findall(resto):
                try: montos.append(float(s.replace(",", "")))
                except Exception: pass

            if "BALANCE INICIAL" in resto.upper():
                if montos: saldo_ant = montos[-1]
                i += 1; continue
            if not montos:
                i += 1; continue

            saldo = montos[-1]
            monto = montos[-2] if len(montos) >= 2 else abs(saldo - (saldo_ant or saldo))
            if saldo_ant is not None:
                diff = round(saldo - saldo_ant, 2)
                dep, ret = (monto, 0.0) if diff >= 0 else (0.0, monto)
            else:
                dep, ret = monto, 0.0

            desc = pat_monto.sub("", resto).strip()
            desc = re.sub(r"^\S+\s+", "", desc).strip()  # quitar referencia
            desc = re.sub(r"\s+", " ", desc).strip() or "—"
            saldo_ant = saldo
            movimientos.append((fecha, desc, dep, ret, saldo))
            i += 1

    # ── Formato B: sin punto, montos en líneas posteriores ────────────────────
    else:
        pat_enc = re.compile(r"^([A-Z]{3})\s+(\d{1,2})\s+(.*)")
        headers = []
        for i, linea in enumerate(lineas):
            m = pat_enc.match(linea)
            if m and m.group(1) in MESES:
                headers.append((i, m))

        for idx, (li, m) in enumerate(headers):
            mes_str = m.group(1)
            dia_str = m.group(2)
            resto   = m.group(3).strip()
            if re.search(r"\b(REFERENCIA|CONCEPTO|FECHA)\b", resto):
                continue
            try:
                fecha = date(anio, MESES[mes_str], int(dia_str))
            except Exception:
                continue

            # Limitar bloque a las siguientes 10 líneas si no hay otro encabezado,
            # para evitar capturar números de secciones ajenas (CFDI, Constancia, etc.)
            if idx + 1 < len(headers):
                next_li = headers[idx + 1][0]
            else:
                next_li = min(li + 10, len(lineas))
            bloque  = "\n".join(lineas[li:next_li])
            montos  = []
            for s in pat_monto.findall(bloque):
                try: montos.append(float(s.replace(",", "")))
                except Exception: pass

            if "BALANCE INICIAL" in resto.upper():
                if montos: saldo_ant = montos[-1]
                continue
            if not montos:
                continue

            saldo = montos[-1]
            monto = montos[-2] if len(montos) >= 2 else abs(saldo - (saldo_ant or saldo))
            if saldo_ant is not None:
                diff = round(saldo - saldo_ant, 2)
                dep, ret = (monto, 0.0) if diff >= 0 else (0.0, monto)
            else:
                dep, ret = monto, 0.0

            desc = pat_monto.sub("", resto).strip()
            desc = re.sub(r"^\S+\s+", "", desc).strip()
            desc = re.sub(r"\s+", " ", desc).strip() or "—"
            saldo_ant = saldo
            movimientos.append((fecha, desc, dep, ret, saldo))

    return movimientos


def _parsear_amex(texto):
    """Parser American Express — soporta dos formatos:

    Formato A — "Estado de Cuenta" (Corporate Card oficial):
        Detectado por: "Corporate Card" en el texto.
        Fechas: "3 deMar" o "2 deAbr" (sin espacio entre "de" y el mes).
        Importes: sin signo $, p.ej. "211.50", "1,988.07".
        Créditos: línea "CR" inmediatamente después, o "PAGO RECIBIDO" en descripción.

    Formato B — "Detalle de Transacción" (resumen online):
        Detectado por: "Detalle de Transacción" en el texto.
        Fechas: "30 ene 2024", "-$33.10" (con año en la misma línea).
        Importes: con $, p.ej. "$1,029.60" o "-$33.10" (negativo = abono).
    """
    MESES = {
        "enero":1,"ene":1,"febrero":2,"feb":2,"marzo":3,"mar":3,
        "abril":4,"abr":4,"mayo":5,"may":5,"junio":6,"jun":6,
        "julio":7,"jul":7,"agosto":8,"ago":8,
        "septiembre":9,"sep":9,"sept":9,"octubre":10,"oct":10,
        "noviembre":11,"nov":11,"diciembre":12,"dic":12,
    }
    year_m = re.search(r"\b(20\d{2})\b", texto)
    anio = int(year_m.group(1)) if year_m else date.today().year

    # ── Formato A: Corporate Card ──────────────────────────────────────────────
    # Normalizar "3 deMar" → "3 Mar" (sin espacio entre "de" y el mes)
    # Solo aplica al inicio de línea seguido de un dígito-espacio-"de"-letra.
    es_formato_a = bool(re.search(r"Corporate Card", texto, re.I))
    if es_formato_a:
        texto = re.sub(r'(?im)^(\d{1,2})\s+de([A-Za-záéíóú])', r'\1 \2', texto)

    # ── Expresiones regulares comunes ──────────────────────────────────────────
    # (?:de\s+)? hace opcional la partícula "de" con espacio (Formato A normalizado y clásico)
    pat_fecha = re.compile(
        r"^(\d{1,2})\s+(?:de\s+)?([A-Za-záéíóúÁÉÍÓÚ]+)\s+(.*?)$", re.IGNORECASE)
    # Captura montos: -$1,234.56 | $1,234.56 | 1,234.56
    pat_monto = re.compile(r"-?\$?[\d,]+\.\d{2}")
    pat_corte = re.compile(
        r"Total de las|Estado de Cuenta P[aá]g|Este no es un|Resumen de|"
        r"Abreviaci[oó]n|N[uú]mero de Cuenta|Saldo total al corte|"
        r"Nuevos Cargos|Pagos y Cr[eé]ditos|Saldo a la fecha", re.I)

    movimientos = []
    lineas = texto.splitlines()
    i = 0
    while i < len(lineas):
        linea = lineas[i].strip()
        m = pat_fecha.match(linea)
        if not m:
            i += 1; continue

        dia      = int(m.group(1))
        mes_str  = m.group(2).lower().strip()
        desc_ini = m.group(3).strip()

        if mes_str not in MESES:
            i += 1; continue

        # Saltar líneas sin monto en la misma línea (cabeceras, texto legal, rangos de fecha)
        # Ej: "03 ene 2024 al 02 feb 2024", "1 de junio de 2024, el monto de la Cuota…"
        if not pat_monto.search(desc_ini):
            i += 1; continue

        try:
            fecha = date(anio, MESES[mes_str], dia)
        except Exception:
            i += 1; continue

        # Recolectar líneas siguientes para obtener descripción completa y "CR"
        j = i + 1; cont = 0; bloque_lines = [desc_ini]
        while j < len(lineas) and cont < 5:
            nl = lineas[j].strip()
            if pat_fecha.match(nl) or pat_corte.search(nl):
                break
            if nl:
                bloque_lines.append(nl)
                cont += 1
            j += 1

        bloque = " ".join(bloque_lines)
        montos_raw = pat_monto.findall(bloque)
        if not montos_raw:
            i += 1; continue

        monto_str  = montos_raw[0]
        es_negativo = monto_str.startswith("-")
        monto = float(monto_str.replace(",","").replace("$","").replace("-",""))

        # Crédito si: monto negativo (-$) | "CR" en bloque | "PAGO RECIBIDO" | "GRACIAS POR SU PAGO"
        is_cr = (
            es_negativo
            or bool(re.search(r"\bCR\b", bloque))
            or bool(re.search(r"PAGO RECIBIDO|GRACIAS POR SU PAGO", bloque, re.I))
        )
        dep = monto if is_cr else 0.0
        ret = 0.0   if is_cr else monto

        # Limpiar descripción: quitar año, montos, "CR", RFC/REF, "Negocios como:", etc.
        desc = re.sub(r"\b20\d{2}\b", "", desc_ini)
        desc = pat_monto.sub("", desc)
        desc = re.sub(r"\bCR\b", "", desc)
        desc = re.sub(r"RFC\w+\s*/REF\S+", "", desc)
        desc = re.sub(r"Negocios como:.*", "", desc, flags=re.I)
        desc = re.sub(r"Fecha de Compra:.*", "", desc, flags=re.I)
        desc = re.sub(r"\s+", " ", desc).strip() or "—"

        movimientos.append((fecha, desc, dep, ret))
        i += 1

    return movimientos


def _parsear_bansi(texto, ruta=None, pdfplumber_mod=None):
    """Parser BANSI S.A. — estados de cuenta.
    Formato tabla: FECHA | REFERENCIA | CONCEPTO | DEPÓSITOS Y ABONOS |
                   RETIROS Y CARGOS | TASA BRUTA ANUAL | RENDIMIENTO | SALDO
    Fecha: DD/MM/YYYY. Detección: 'BANSI' o RFC 'BAN950525MD6' en texto.
    """
    # ── Extracción por tabla (pdfplumber) ─────────────────────────────────────
    if ruta and pdfplumber_mod:
        try:
            movimientos = []
            with pdfplumber_mod.open(ruta) as pdf:
                for page in pdf.pages:
                    tbls = page.extract_tables() or []
                    for tbl in tbls:
                        if not tbl or len(tbl) < 2: continue
                        # Buscar fila de encabezado que contenga FECHA
                        hdr_idx = None
                        for ri, row in enumerate(tbl):
                            vals = [str(c or "").upper().strip() for c in row]
                            if any("FECHA" in v for v in vals):
                                hdr_idx = ri; break
                        if hdr_idx is None: continue
                        hdr = [str(c or "").upper().strip() for c in tbl[hdr_idx]]
                        col_f = next((i for i,h in enumerate(hdr) if "FECHA" in h), None)
                        col_c = next((i for i,h in enumerate(hdr) if "CONCEPTO" in h), None)
                        if col_c is None:
                            col_c = next((i for i,h in enumerate(hdr) if "REFERENCIA" in h), None)
                        col_d = next((i for i,h in enumerate(hdr)
                                      if ("DEP" in h or "ABONO" in h) and "RETIRO" not in h), None)
                        col_r = next((i for i,h in enumerate(hdr)
                                      if ("RETIRO" in h or "CARGO" in h) and "ABONO" not in h), None)
                        col_s = next((i for i,h in enumerate(hdr) if "SALDO" in h), None)
                        if col_f is None: continue
                        n = len(hdr)
                        if col_s is None and n >= 1: col_s = n - 1
                        for fila in tbl[hdr_idx + 1:]:
                            if not fila: continue
                            try:
                                fecha_raw = str(fila[col_f] or "").strip() if col_f < len(fila) else ""
                                if not re.match(r"\d{2}/\d{2}/\d{4}", fecha_raw): continue
                                fecha = datetime.strptime(fecha_raw, "%d/%m/%Y").date()
                                desc = str(fila[col_c] or "").strip() if col_c is not None and col_c < len(fila) else "—"
                                dep_raw = str(fila[col_d] or "").strip() if col_d is not None and col_d < len(fila) else ""
                                ret_raw = str(fila[col_r] or "").strip() if col_r is not None and col_r < len(fila) else ""
                                sal_raw = str(fila[col_s] or "").strip() if col_s is not None and col_s < len(fila) else ""
                                dep = float(dep_raw.replace(",","")) if re.search(r"\d", dep_raw) else 0.0
                                ret = float(ret_raw.replace(",","")) if re.search(r"\d", ret_raw) else 0.0
                                sal = float(sal_raw.replace(",","")) if re.search(r"\d", sal_raw) else None
                                if dep == 0.0 and ret == 0.0: continue
                                if not desc or desc in ("None","—"): desc = "—"
                                tup = (fecha, desc, dep, ret, sal) if sal is not None else (fecha, desc, dep, ret)
                                movimientos.append(tup)
                            except Exception: continue
            if movimientos: return movimientos
        except Exception: pass

    # ── Fallback: texto ────────────────────────────────────────────────────────
    pat_fecha = re.compile(r"^(\d{2}/\d{2}/\d{4})\s+(.+)")
    pat_monto = re.compile(r"([\d,]+\.\d{2})")
    dep_keys = ("ABONO","SPEI","DEPOSITO","DEPÓSITO","INTERESES","RENDIMIENTO","PAGO RECIBIDO")
    ret_keys = ("RETIRO","CARGO","COMISION","COMISIÓN","TARIFA","IVA","RETENCION","RETENCIÓN","ISR","CHEQUE","CAMARA")
    skip_hdr = ("TASA BRUTA","REFERENCIA","CONCEPTO","DEPÓSITOS","RETIROS")
    movimientos = []; lineas = texto.splitlines(); i = 0
    while i < len(lineas):
        m = pat_fecha.match(lineas[i].strip())
        if not m: i += 1; continue
        try: fecha = datetime.strptime(m.group(1), "%d/%m/%Y").date()
        except Exception: i += 1; continue
        resto = m.group(2).strip()
        j = i + 1
        while j < len(lineas):
            nl = lineas[j].strip()
            if pat_fecha.match(nl): break
            if nl and not any(kw in nl.upper() for kw in skip_hdr):
                resto += " " + nl
            j += 1
        montos = [float(x.replace(",","")) for x in pat_monto.findall(resto)]
        if not montos: i = j; continue
        # Último número probable = saldo; penúltimo = monto del movimiento
        sal = montos[-1] if len(montos) >= 2 else None
        monto = montos[-2] if len(montos) >= 2 else montos[0]
        cu = resto.upper()
        if any(k in cu for k in dep_keys): dep, ret = monto, 0.0
        elif any(k in cu for k in ret_keys): dep, ret = 0.0, monto
        else: dep, ret = monto, 0.0
        desc = pat_monto.sub("", resto)
        desc = re.sub(r"\s+", " ", desc).strip() or "—"
        tup = (fecha, desc, dep, ret, sal) if sal is not None else (fecha, desc, dep, ret)
        movimientos.append(tup)
        i = j
    return movimientos


def _parsear_afirme(texto, ruta=None, pdfplumber_mod=None):
    """Parser Banca Afirme."""
    import unicodedata as _ud
    MESES = {"ENE":1,"FEB":2,"MAR":3,"ABR":4,"MAY":5,"JUN":6,
             "JUL":7,"AGO":8,"SEP":9,"OCT":10,"NOV":11,"DIC":12}
    per_m = re.search(r'Per[ií]odo\s+de\s+(\d{2})([A-Z]{3})(\d{4})AL', texto, re.IGNORECASE)
    if not per_m: per_m = re.search(r'(\d{2})([A-Z]{3})(\d{4})AL', texto)
    if per_m:
        mes = MESES.get(per_m.group(2).upper(), 1); anio = int(per_m.group(3))
    else:
        anio, mes = date.today().year, date.today().month
    ini_m = re.search(r'Saldo\s+inicial\s+\$\s*([\d,]+\.\d{2})', texto)
    saldo_ant = float(ini_m.group(1).replace(",","")) if ini_m else None
    pat_monto = re.compile(r'\$\s*([\d,]+\.\d{2})')
    _SKIP_TX = ("descripci","detalle","informaci","resumen","comision","deposito","retiro",
                "saldo","ganancia","rendimient","numero de","tasa de","pagina","sucursal",
                "direcci","cliente","pyme","periodo","fecha de")
    _SKIP_CONT = ("pagina","sello digital","cadena original","este documento",
                  "representaci","detalle de operaciones","regimen fiscal",
                  "av. ju","banca afirme","instituci","r.f.c. ba","ipab","condusef",
                  "sus ahorros","saldo inicial","numero de cuenta","clave bancaria",
                  "lider pyme","gas 122 sa de cv","cll poniente","estado de cuenta al",
                  "numero de cliente","metodo de pago","tipo o factor","uso cfdi",
                  "claveprodserv","forma de pago","||1.0|","dqgfup","ty5ilfr","20-104",
                  "dia descripcion","referencia depositos")
    def _norm(s):
        return _ud.normalize('NFKD', s).encode('ascii','ignore').decode('ascii').lower()
    def _es_cont_valida(line):
        ln = _norm(line)
        if any(s in ln for s in _SKIP_CONT): return False
        if len(line) > 200: return False
        if line.count('+') + line.count('=') + line.count('/') > 10: return False
        if '||' in line: return False
        if re.search(r'[A-Za-z0-9+/]{40,}', line): return False
        return True
    movimientos = []
    if ruta is not None and pdfplumber_mod is not None:
        X_DIA_MAX = 50; all_rows = []
        with pdfplumber_mod.open(ruta) as pdf:
            for page in pdf.pages:
                words = page.extract_words(keep_blank_chars=False, x_tolerance=2, y_tolerance=3)
                if not words: continue
                rows_tmp = defaultdict(list)
                for w in words: rows_tmp[round(w["top"])].append(w)
                for y in sorted(rows_tmp.keys()):
                    ws2 = sorted(rows_tmp[y], key=lambda w: w["x0"])
                    line = " ".join(w["text"] for w in ws2)
                    all_rows.append((y, ws2[0]["x0"], line))
        pat_dia = re.compile(r"^(\d{1,2})\s+")
        blocks = []; cur_dia = None; cur_rows = []
        for y, x0, line in all_rows:
            m = pat_dia.match(line)
            if m and x0 < X_DIA_MAX:
                dia = int(m.group(1))
                if 1 <= dia <= 31:
                    if not any(kw in line.lower() for kw in _SKIP_TX):
                        if cur_dia is not None: blocks.append((cur_dia, cur_rows))
                        cur_dia = dia; cur_rows = [line]; continue
            if cur_dia is not None and _es_cont_valida(line): cur_rows.append(line)
        if cur_dia is not None: blocks.append((cur_dia, cur_rows))
        for dia, rows in blocks:
            bt = " ".join(rows)
            montos = pat_monto.findall(bt)
            if len(montos) < 2: continue
            try:
                saldo = float(montos[-1].replace(",",""))
                monto = float(montos[-2].replace(",",""))
                fecha = date(anio, mes, dia)
            except Exception: continue
            fl = rows[0]; desc = pat_monto.sub("", fl)
            desc = re.sub(r"\$\s*", "", desc); desc = re.sub(r"^\d{1,2}\s+", "", desc)
            desc = re.sub(r"\s+", " ", desc).strip() or "—"
            dest_m = re.search(r"DESTINATARIO\s*[:\|]\s*(.+?)(?=\s*(?:\(?DATO\s+NO|RFC\s+DEST|ND\s+CVE|CVE\s*RASTREO|CONCEPTO|$))", bt, re.IGNORECASE)
            dest = ""
            if dest_m:
                dest = dest_m.group(1).strip()
                dest = re.sub(r"\s*\(?DA\s+TO\s+NO.+$", "", dest, flags=re.I).strip()
                dest = re.sub(r"\s*\(?DATO\s+NO.+$", "", dest, flags=re.I).strip()
                dest = dest.rstrip("(").strip()
            conc_m = re.search(r"CONCEPTO\s*[:\|]\s*(.+?)(?=\s*(?:HORA|CVE\s+RASTREO|M[eé]todo|RFC|$))", bt, re.IGNORECASE)
            concepto = conc_m.group(1).strip()[:80] if conc_m else ""
            if dest: desc += " | " + dest
            if concepto and concepto.upper() not in desc.upper(): desc += " | " + concepto
            if saldo_ant is not None:
                diff = round(saldo - saldo_ant, 2)
                dep = round(diff, 2) if diff > 0 else 0.0
                ret = round(-diff, 2) if diff < 0 else 0.0
            else:
                dep, ret = 0.0, monto
            saldo_ant = saldo
            movimientos.append((fecha, desc, dep, ret, saldo))
        if movimientos: return movimientos
    # ── OCR fallback: PDF escaneado sin texto seleccionable ──────────────────
    if not texto.strip() and ruta is not None:
        try:
            from pdf2image import convert_from_path as _c2p
            import pytesseract as _tsr
            # ── Determinar parámetros seguros según número de páginas ──
            try:
                import pdfplumber as _ppl_sz
                with _ppl_sz.open(ruta) as _pdf_sz:
                    _n_pags = len(_pdf_sz.pages)
            except Exception:
                _n_pags = 999
            # PDFs grandes: reducir DPI para no agotar memoria en Streamlit Cloud.
            # 200 DPI: ~12 MB/pág → 36 págs → ~430 MB (crash).
            # 120 DPI: ~4 MB/pág → 36 págs → ~145 MB (viable).
            _ocr_dpi = 200 if _n_pags <= 10 else (150 if _n_pags <= 20 else 120)
            # Procesar en lotes de 15 páginas para liberar memoria entre lotes
            _lote = 15
            _textos_lote = []
            for _ini_pag in range(1, _n_pags + 1, _lote):
                _fin_pag = min(_ini_pag + _lote - 1, _n_pags)
                _imgs_lote = _c2p(ruta, dpi=_ocr_dpi, first_page=_ini_pag, last_page=_fin_pag)
                for _img in _imgs_lote:
                    _textos_lote.append(_tsr.image_to_string(_img, lang="eng"))
                del _imgs_lote  # liberar memoria entre lotes
            _imgs = []  # no se usa más, solo el texto
            texto = "\n".join(_textos_lote)
            # Normalizar palabras clave frecuentemente partidas por OCR
            texto = re.sub(r'DESTI\s+NATARIO', 'DESTINATARIO', texto, flags=re.I)
            texto = re.sub(r'CON\s+CEPTO', 'CONCEPTO', texto, flags=re.I)
            texto = re.sub(r'RA\s+STREO', 'RASTREO', texto, flags=re.I)
            # Re-calcular año/mes desde texto OCR
            _pm = re.search(r'(\d{2})\s*([A-Z]{3})\s*(\d{4})\s+AL', texto, re.IGNORECASE)
            if _pm:
                mes = MESES.get(_pm.group(2).upper(), mes); anio = int(_pm.group(3))
            else:
                _pm2 = re.search(r'Fecha\s+de\s+corte\s+\d{1,2}\s+([A-Z]{3})\s+(\d{4})', texto, re.IGNORECASE)
                if _pm2:
                    mes = MESES.get(_pm2.group(1).upper(), mes); anio = int(_pm2.group(2))
            _ini = re.search(r'Saldo\s+inicial\s+\$\s*([\d,]+\.\d{2})', texto)
            if _ini: saldo_ant = float(_ini.group(1).replace(",",""))
        except Exception:
            pass
    # fallback texto — agrupado por bloques para capturar descripción completa
    saldo_ant2 = saldo_ant
    ini_m2 = re.search(r"Saldo\s+inicial\s+\$\s*([\d,]+\.\d{2})", texto)
    if ini_m2: saldo_ant2 = float(ini_m2.group(1).replace(",",""))
    # Agrupar líneas en bloques de transacción (una nueva transacción empieza con DD + texto)
    pat_inicio = re.compile(r"^(\d{1,2})\s+([A-ZÁÉÍÓÚÑ].+)")
    lineas = texto.splitlines()
    bloques = []  # lista de (dia, [líneas])
    cur_dia = None; cur_lines = []
    for linea in lineas:
        ln = linea.strip()
        if not ln: continue
        m = pat_inicio.match(ln)
        if m:
            dia = int(m.group(1))
            # Líneas de metadatos SPEI nunca son inicio de transacción, aunque el OCR
            # les añada un dígito al inicio (artefacto de columna de numeración)
            _NO_TX_KW = ("destinatario", "rfc dest", "rfc: ", "hora:", "cve rastreo",
                         "nd cve", "concepto:", "dato no")
            if any(kw in ln.lower() for kw in _NO_TX_KW):
                if cur_dia is not None and _es_cont_valida(ln):
                    cur_lines.append(ln)
                continue
            if 1 <= dia <= 31 and not any(kw in ln.lower() for kw in _SKIP_TX):
                if cur_dia is not None: bloques.append((cur_dia, cur_lines))
                cur_dia = dia; cur_lines = [ln]; continue
        if cur_dia is not None and _es_cont_valida(ln):
            cur_lines.append(ln)
    if cur_dia is not None: bloques.append((cur_dia, cur_lines))
    for dia, rows in bloques:
        # Unir líneas — el OCR parte palabras entre líneas (ej. "LET" + "ICIA")
        bt = " ".join(rows)
        montos = pat_monto.findall(bt)
        if len(montos) < 2: continue
        try:
            saldo = float(montos[-1].replace(",",""))
            monto = float(montos[-2].replace(",",""))
            fecha = date(anio, mes, dia)
        except Exception: continue
        # Descripción base: primera línea sin día ni montos
        fl = rows[0]
        desc = pat_monto.sub("", fl); desc = re.sub(r"\$\s*", "", desc)
        desc = re.sub(r"^\d{1,2}\s+", "", desc); desc = re.sub(r"\s+", " ", desc).strip() or "—"
        # Intentar extracción de keywords (DESTINATARIO, CONCEPTO)
        dest_m = re.search(
            r"DESTINATARIO\s*[:\|]\s*(.+?)(?=\s*(?:\(DA|\(DATO|RFC\s+DEST|ND\s+CVE|CVE\s*RASTREO|CON\s*CEPTO|CONCEPTO|$))",
            bt, re.IGNORECASE)
        dest = ""
        if dest_m:
            dest = dest_m.group(1).strip().rstrip("(").strip()
            dest = re.sub(r"\s*\(?DA\s*TO\s*NO.+$", "", dest, flags=re.I).strip()
        conc_m = re.search(
            r"(?:CON\s+)?CEPTO\s*[:\|]\s*(.+?)(?=\s*(?:HORA|CVE|RFC|$))",
            bt, re.IGNORECASE)
        if not conc_m:
            conc_m = re.search(r"CONCEPTO\s*[:\|]\s*(.+?)(?=\s*(?:HORA|CVE|RFC|$))", bt, re.IGNORECASE)
        concepto = conc_m.group(1).strip()[:80] if conc_m else ""
        if dest: desc += " | " + dest
        if concepto and concepto.upper() not in desc.upper(): desc += " | " + concepto
        # Si no se encontraron keywords, incluir texto adicional del bloque directamente
        if not dest and not concepto and len(rows) > 1:
            extra = []
            for row in rows[1:]:
                cl = pat_monto.sub("", row); cl = re.sub(r"\$\s*", "", cl)
                cl = re.sub(r"\s+", " ", cl).strip()
                # Excluir líneas con solo números/referencias largas
                if len(cl) > 4 and not re.match(r'^[\d\s,\.]+$', cl):
                    extra.append(cl)
            if extra:
                desc += " — " + " ".join(extra)[:180]
        if saldo_ant2 is not None:
            diff = round(saldo - saldo_ant2, 2)
            dep = round(diff, 2) if diff > 0 else 0.0
            ret = round(-diff, 2) if diff < 0 else 0.0
        else:
            dep, ret = 0.0, monto
        saldo_ant2 = saldo
        movimientos.append((fecha, desc, dep, ret, saldo))
    return movimientos


def _parsear_banorte(texto, ruta=None, pdfplumber_mod=None):
    """Parser Banorte: DD-MMM-YY."""
    MESES = {"ENE":1,"FEB":2,"MAR":3,"ABR":4,"MAY":5,"JUN":6,
             "JUL":7,"AGO":8,"SEP":9,"OCT":10,"NOV":11,"DIC":12}
    pat_fecha = re.compile(r"^(\d{2}-(?:ENE|FEB|MAR|ABR|MAY|JUN|JUL|AGO|SEP|OCT|NOV|DIC)-\d{2})")
    pat_monto = re.compile(r"(?<!\S)([\d,]+\.\d{2})(?!\S|\d)")
    if ruta is not None and pdfplumber_mod is not None:
        lineas = []
        with pdfplumber_mod.open(ruta) as _pdf:
            for _page in _pdf.pages:
                _words = _page.extract_words(keep_blank_chars=False, x_tolerance=1, y_tolerance=3)
                _rows = defaultdict(list)
                for _w in _words: _rows[round(_w["top"])].append(_w)
                for _y in sorted(_rows.keys()):
                    _ws = sorted(_rows[_y], key=lambda w: w["x0"])
                    lineas.append(" ".join(w["text"] for w in _ws))
    else:
        lineas = texto.splitlines()
    _SKIP_HDR = ("FECHA DESCRIPCI","MONTO DEL","DETALLE DE MOVIMIENTOS",
                 "ESTADO DE CUENTA","ENLACE GLOBAL","LINEA DIRECTA","LÍNEA DIRECTA",
                 "BANCO MERCANTIL","CIUDAD DE MEXICO","NUEVO LEON",
                 "PAGINA ","PÁGINA ","TIPO DE ENVIO","INFORMACION DEL",
                 "NO. DE CLIENTE","DATOS DE SUCURSAL","PLAZA:","TELEFONO:",
                 "RESUMEN INTEGRAL","RESUMEN DEL PERIODO","BANCO MERCANTIL DEL NORTE",
                 "/63","5140 5640","3669 9040")
    movimientos = []; saldo_anterior = None; cur_fecha_str = None; cur_lineas = []

    def _flush(fecha_str, lineas_desc):
        nonlocal saldo_anterior
        if not fecha_str or not lineas_desc: return
        try:
            d, mes_str, a = fecha_str.split("-")
            mes = MESES[mes_str]; anio = 2000 + int(a)
            fecha = date(anio, mes, int(d))
        except Exception: return
        linea1 = lineas_desc[0] if lineas_desc else ""
        continuas = lineas_desc[1:] if len(lineas_desc) > 1 else []
        tu = linea1.upper()
        if "SALDO ANTERIOR" in tu:
            m2 = pat_monto.findall(" " + linea1)
            if m2:
                try: saldo_anterior = float(m2[-1].replace(",",""))
                except Exception: pass
            return
        if any(s in tu for s in ("DETALLE DE MOVIMIENTOS","MONTO DEL","DESCRIPCIÓN",
                                   "FECHA DESCRIPCI","SALDO FINAL","TOTAL DE")): return
        montos_raw = pat_monto.findall(" " + linea1)
        montos = []
        for s in montos_raw:
            try: montos.append(float(s.replace(",","")))
            except ValueError: pass
        # FIX: CARGO DOMICILIACION y similares ponen el monto en linea1 y el saldo
        # en la primera línea de continuación — si solo hay 1 número en linea1,
        # buscar un número mayor en las líneas de continuación como candidato a saldo.
        if len(montos) == 1:
            for _cl in continuas:
                _nc = pat_monto.findall(" " + _cl)
                if _nc:
                    try:
                        _cand = float(_nc[-1].replace(",", ""))
                        if _cand > montos[0]:
                            montos = [montos[0], _cand]
                            break
                    except Exception:
                        pass
        if not montos: return
        saldo = montos[-1]
        if len(montos) >= 2: monto = montos[-2]
        else: monto = abs(saldo - saldo_anterior) if saldo_anterior is not None else 0.0
        if saldo_anterior is not None:
            diff = round(saldo - saldo_anterior, 2)
            dep, ret = (monto, 0.0) if diff >= 0 else (0.0, monto)
        else:
            if any(k in tu for k in ("DEP","DEPOSITO","ABONO","SPEI RECIBIDO","SUPER SERV")):
                dep, ret = monto, 0.0
            else:
                dep, ret = 0.0, monto
        desc1 = linea1.strip()
        for s in montos_raw[-2:]:
            idx = desc1.rfind(s)
            if idx >= 0: desc1 = desc1[:idx].rstrip()
        desc1 = re.sub(r"\s+", " ", desc1).strip()
        extras = []
        for cl in continuas:
            cl = cl.strip()
            if re.match(r"^[\d\s]{1,20}$", cl): continue
            if "CVE RAST" in cl.upper() or "HORA LIQ" in cl.upper(): continue
            extras.append(cl)
        desc_extra = " ".join(extras).strip()
        texto_cont = " ".join(continuas)
        if "BENEF:" in texto_cont.upper():
            _bm = re.search(r"BENEF:([^,\(\[]+)", texto_cont, re.IGNORECASE)
            _rm = re.search(r"RFC:\s*([A-Z&\xc0-\xff0-9]{10,13})", texto_cont, re.IGNORECASE)
            _benef = _bm.group(1).strip() if _bm else ""
            _rfc   = _rm.group(1).strip() if _rm else ""
            if _benef: desc = desc1 + " | " + _benef + (" RFC:"+_rfc if _rfc else "")
            else: desc = (desc1 + " " + desc_extra).strip() or "—"
        else:
            desc = (desc1 + (" " + desc_extra if desc_extra else "")).strip() or "—"
        desc = re.sub(r"\s+", " ", desc).strip() or "—"
        saldo_anterior = saldo
        movimientos.append((fecha, desc, dep, ret, saldo))

    for linea in lineas:
        lu = linea.upper()
        if any(s in lu for s in _SKIP_HDR): continue
        m = pat_fecha.match(linea)
        if m:
            _flush(cur_fecha_str, cur_lineas)
            cur_fecha_str = m.group(1)
            _resto = linea[m.end():]
            _resto = re.sub(r"^([A-ZÁÉÍÓÚÑ]) ([A-ZÁÉÍÓÚÑ])", r"\1\2", _resto)
            cur_lineas = [_resto.strip()]
        else:
            if cur_fecha_str is not None: cur_lineas.append(linea.strip())
    _flush(cur_fecha_str, cur_lineas)

    return movimientos


def _parsear_fila(fila):
    """Parsea fila de tabla. Retorna (fecha,desc,dep,ret) o None."""
    patron_monto = re.compile(r"^-?[\d,]+\.\d{2}$")
    patron_fecha = re.compile(r"\b(\d{1,2}[/\-]\d{1,2}[/\-]\d{2,4})\b")
    celdas = [str(c).strip() if c else "" for c in fila]
    fecha_str = ""; desc_parts = []; montos = []
    for celda in celdas:
        m = patron_fecha.search(celda)
        if m and not fecha_str: fecha_str = m.group(1)
        elif patron_monto.match(celda.replace(" ","").replace("(","-").replace(")","")):
            val = celda.replace(",","").replace(" ","").replace("(","-").replace(")","")
            try: montos.append(float(val))
            except ValueError: pass
        elif celda and not patron_fecha.search(celda): desc_parts.append(celda)
    if not fecha_str: return None
    fecha = parse_fecha(fecha_str); desc = " ".join(desc_parts).strip() or "—"
    dep = ret = 0.0
    if len(montos) == 1:
        v = montos[0]; dep, ret = (v, 0.0) if v > 0 else (0.0, abs(v))
    elif len(montos) >= 2:
        dep = montos[0] if montos[0] > 0 else 0.0
        ret = montos[1] if montos[1] > 0 else 0.0
        if montos[0] < 0 and montos[1] >= 0: ret, dep = abs(montos[0]), montos[1]
    else: return None
    return (fecha, desc, dep, ret)


def _parsear_linea(linea, patron_fecha, patron_monto):
    """Parsea línea de texto libre."""
    m_fecha = patron_fecha.search(linea)
    if not m_fecha: return None
    fecha = parse_fecha(m_fecha.group(1))
    montos_raw = patron_monto.findall(linea)
    montos = []
    for s in montos_raw:
        try: montos.append(float(s.replace(",","")))
        except ValueError: pass
    pos_fecha_fin = m_fecha.end()
    primer_monto_pos = linea.find(montos_raw[0]) if montos_raw else len(linea)
    desc = linea[pos_fecha_fin:primer_monto_pos].strip(" |-\t") or "—"
    dep = ret = 0.0
    if len(montos) == 1: dep = montos[0]
    elif len(montos) >= 2: dep = montos[0]; ret = montos[1]
    else: return None
    return (fecha, desc, dep, ret)


# ── BBVA TDC (Tarjeta de Crédito Digital) ─────────────────────────────────────

_TDC_REAL_STOP = (
    "RESUMEN INFORMATIVO", "SI ESTAS ADHERIDO", "PLAN DE APOYO",
    "RESUMEN DE SUS", "FECHA NOMBRE DE", "FECHA TRANSACCION",
    "SUBTOTAL DE", "TOTAL DE PARCIALIDADES",
)
_TDC_SKIP = (
    "IVA :", "IVA:", "INTERES:", "BBVA MEXICO", "AV. PASEO", "LINEA BBVA",
    "T NEGOC", "LCDIGITAL", "ESTADO DE CUENTA", "MOVIMIENTOS EFECTUADOS",
    "AUTORIZACION APLICACION", "TASA ANUAL", "SUCURSAL", "CREDITO DISPONIBLE",
    "LIMITE", "INTERESES", "ESTIMADO TARJETA", "R.F.C.", "NO. DE",
    "PAGO MINIMO", "RENDIMIENTO", "OTROS ABONOS", "OTROS CARGOS",
    "COMISIONES COBRADAS", "MONTO BASE", "DIRECCION", "CENTENO",
    "GRANJAS", "08400", "TOTAL DE", "INCLUIDO EN", "SUBTOTAL",
    "WWW.", "FECHA DE CORTE", "FECHA LIMITE", "CREMACION",
    "CAT ACTUAL", "TASA DE INTERES", "RFC BBA", "REGIMEN",
    "COMPRAS +", "IVA. +", "SALDO INICIAL", "SALDO AL CORTE",
    "FECHA AUTORIZACION", "IMPORTE CARGOS", "IMPORTE ABONOS",
    "LINEA BBVA:", "CIUDAD DE MEXICO", "PAGINA ",
)


def _limpiar_desc_tdc(raw):
    """Limpia la parte de descripción de una línea TDC (prefijo antes del monto)."""
    desc = raw
    desc = re.sub(r'\s*\$\s*[—–]?\s*-?\s*$', '', desc)   # quitar "$ -" al final
    desc = re.sub(r'\s*[S§s]\$?\s*$', '', desc)            # artefacto OCR del $
    desc = re.sub(r'\s*\$\s*$', '', desc)
    desc = re.sub(r'\s+[#H*]{2,}\w*', '', desc)            # referencias enmascaradas
    desc = re.sub(r'\s+\w{8,}\s*$', '', desc)              # código largo al final
    desc = re.sub(r'\s+[A-Z]{3}\s+\d{6,}[A-Z0-9]*\s*$', '', desc)  # patrón RFC
    desc = re.sub(r'\s+[a-z]{2,6}\s*$', '', desc)          # artefacto minúsculas OCR
    desc = re.sub(r'\s+[a-zA-Z/\\|]{1,2}\s*$', '', desc)   # carácter suelto OCR
    desc = re.sub(r'\s+', ' ', desc).strip()
    return desc or "—"


def _parsear_bbva_tdc_texto(texto):
    """Parser BBVA TDC para PDFs con texto extraíble (pdfplumber)."""
    pat_tx  = re.compile(r"^(\d{2}/\d{2}/\d{2})\s+(\d{2}/\d{2}/\d{2})\s+(.+)$")
    pat_neg = re.compile(r"\$\s*[—–]?\s*-")
    pat_amt = re.compile(r'([\d,]+\.\d{2})')
    movimientos = []
    for linea in texto.splitlines():
        ls = linea.strip()
        if not ls:
            continue
        lu = ls.upper()
        if any(sw in lu for sw in _TDC_REAL_STOP):
            break
        if "TOTAL IMPORTES" in lu:
            if len(pat_amt.findall(ls)) >= 2:
                break
            continue
        if any(sk in lu for sk in _TDC_SKIP):
            continue
        m = pat_tx.match(ls)
        if not m:
            continue
        try:
            fecha = parse_fecha(m.group(2))
            if isinstance(fecha, str):
                continue
        except Exception:
            continue
        desc_raw = m.group(3).strip()
        amounts = list(re.finditer(r'([\d,]+\.\d{2})', desc_raw))
        if not amounts:
            continue
        last_m   = amounts[-1]
        amount   = float(last_m.group(1).replace(",", ""))
        prefix   = desc_raw[:last_m.start()]
        is_abono = bool(pat_neg.search(prefix))
        dep = amount if is_abono else 0.0
        ret = 0.0   if is_abono else amount
        movimientos.append((fecha, _limpiar_desc_tdc(prefix), dep, ret))
    return movimientos


def _parsear_bbva_tdc(texto, tablas, ruta=None, pdfplumber_mod=None):
    """
    Parser BBVA T Negoc / LCDigital (Tarjeta de Crédito Digital).
    Soporta PDFs digitales (texto extraíble) y PDFs imagen (via OCR con
    pdf2image + pytesseract; requiere tesseract-ocr instalado en el sistema).

    Convenio dep/ret para TDC:
        dep = abonos (pagos)   → reducen la deuda
        ret = cargos (compras) → aumentan la deuda
    """
    # Primero intentar text-based si el PDF tiene texto
    if texto.strip():
        movs = _parsear_bbva_tdc_texto(texto)
        if movs:
            return movs

    # OCR fallback para PDFs imagen (e.g. "Print to PDF")
    if ruta is None:
        return []

    try:
        from pdf2image import convert_from_path
        import pytesseract
    except ImportError:
        return []

    pat_tx  = re.compile(r"^(\d{2}/\d{2}/\d{2})\s+(\d{2}/\d{2}/\d{2})\s+(.+)$")
    # S y § son lecturas OCR frecuentes del símbolo $
    # Abono si: hay signo menos precedido de $/$S/§, O si la línea termina en "s" sola
    # (s minúscula = $ subrayado en la columna ABONOS sin guión explícito)
    # Abono: signo menos tras $/$S/§, O símbolo de moneda suelto sin guión (abono subrayado)
    pat_neg = re.compile(r'[$S§]\s*[—–]?\s*-|\b[sS§]\s*$')
    pat_amt = re.compile(r'([\d,]+\.\d{2})')
    movimientos = []

    try:
        try:
            import pdfplumber as _ppl_sz3
            with _ppl_sz3.open(ruta) as _pdf_sz3:
                _n_pags3 = len(_pdf_sz3.pages)
        except Exception:
            _n_pags3 = 999
        _dpi3 = 200 if _n_pags3 <= 10 else (150 if _n_pags3 <= 20 else 120)
        imgs = convert_from_path(ruta, dpi=_dpi3)
    except Exception:
        return []

    for img in imgs:
        text = pytesseract.image_to_string(img, config='--psm 6')

        # ── Normalizar y unir líneas partidas por OCR ─────────────────────
        raw_lines = []
        for l in text.splitlines():
            ls = l.strip()
            # Corregir "1,551 00" → "1,551.00" (punto decimal leído como espacio)
            ls = re.sub(r'(\d{1,3}(?:,\d{3})+)\s(\d{2})(?=\s|$)', r'\1.\2', ls)
            # Corregir "3,339,.54" → "3,339.54" (coma extra antes del decimal por OCR)
            ls = re.sub(r',(?=\.\d)', '', ls)
            if ls:
                raw_lines.append(ls)

        # Unir: línea con fecha pero sin monto + siguiente línea con monto pero sin fecha
        joined = []
        skip_next = False
        for idx, ls in enumerate(raw_lines):
            if skip_next:
                skip_next = False
                continue
            has_date = bool(pat_tx.search(ls))
            has_amt  = bool(pat_amt.search(ls))
            if has_date and not has_amt and idx + 1 < len(raw_lines):
                nxt = raw_lines[idx + 1]
                if pat_amt.search(nxt) and not pat_tx.search(nxt):
                    joined.append(ls + ' ' + nxt)
                    skip_next = True
                    continue
            joined.append(ls)

        # ── Procesar líneas ya unidas ─────────────────────────────────────
        stop = False
        for ls in joined:
            lu = ls.upper()
            if any(sw in lu for sw in _TDC_REAL_STOP):
                stop = True
                break
            if "TOTAL IMPORTES" in lu:
                if len(pat_amt.findall(ls)) >= 2:
                    stop = True
                    break
                continue
            # Saltar solo si NO tiene patrón de fecha — ruido OCR de columnas adyacentes
            if any(sk in lu for sk in _TDC_SKIP) and not pat_tx.search(ls):
                continue
            m = pat_tx.search(ls)
            if not m:
                continue
            try:
                fecha = parse_fecha(m.group(2))
                if isinstance(fecha, str):
                    continue
            except Exception:
                continue
            desc_raw = m.group(3).strip()
            amounts  = list(re.finditer(r'([\d,]+\.\d{2})', desc_raw))
            if not amounts:
                continue
            last_m   = amounts[-1]
            try:
                amount = float(last_m.group(1).replace(",", ""))
            except ValueError:
                continue   # monto corrupto por OCR, saltar línea
            prefix   = desc_raw[:last_m.start()]
            is_abono = bool(pat_neg.search(prefix))
            dep = amount if is_abono else 0.0
            ret = 0.0   if is_abono else amount
            movimientos.append((fecha, _limpiar_desc_tdc(prefix), dep, ret))
        if stop:
            break

    return movimientos


# ── API pública ────────────────────────────────────────────────────────────────

def leer_pdf(ruta, pdfplumber_mod, banco_key=""):
    """Extrae movimientos de un PDF de estado de cuenta.
    Retorna lista de tuplas (fecha, desc, dep, ret) o (fecha, desc, dep, ret, saldo).
    """
    paginas_texto = []; paginas_tablas = []
    with pdfplumber_mod.open(ruta) as pdf:
        for page in pdf.pages:
            txt = page.extract_text() or ""
            if txt.strip(): paginas_texto.append(txt)
            tbls = page.extract_tables() or []
            paginas_tablas.extend(tbls)
    texto_total = "\n".join(paginas_texto)
    bk = banco_key.lstrip("🔍 ─").strip()

    # ── Despacho explícito por banco ────────────────────────────────────────
    if bk == "BBVA TDC":
        return _parsear_bbva_tdc(texto_total, paginas_tablas, ruta=ruta, pdfplumber_mod=pdfplumber_mod)

    if bk.startswith("Banorte"):
        return _parsear_banorte(texto_total, ruta=ruta, pdfplumber_mod=pdfplumber_mod)

    if bk.startswith("BBVA"):
        # Detectar TDC antes que otras variantes BBVA
        if any(k in texto_total.upper() for k in ("T NEGOC", "LCDIGITAL", "FECHA AUTORIZACION")):
            movs = _parsear_bbva_tdc(texto_total, paginas_tablas, ruta=ruta, pdfplumber_mod=pdfplumber_mod)
            if movs: return movs
        # Llamada directa si el usuario seleccionó BBVA Libretón, o por detección automática
        if "LIBRETON" in bk.upper() or any(k in texto_total.upper() for k in ("LIBRETON","LIBRETÓN","CUENTA DIGITAL")):
            movs = _parsear_bbva_libreton(ruta, pdfplumber_mod)
            if movs: return movs
        if any(k in texto_total.upper() for k in ("CASH MANAGEMENT","MAESTRA PYME","OPER LIQ COD")):
            movs = _parsear_bbva_cashmanagement(ruta, pdfplumber_mod)
            if movs: return movs
        if bk == "BBVA Pyme":
            movs = _parsear_bbva_pyme(texto_total)
            if movs: return movs
        movs = _parsear_bbva(texto_total, paginas_tablas, bk)
        if movs: return movs

    if bk.startswith("Banamex"):
        movs = _parsear_banamex(texto_total, bk)
        if movs: return movs
    if bk.startswith("Santander") or bk.startswith("HSBC") or bk.startswith("Banregio"):
        movs = _parsear_santander(texto_total)
        if movs: return movs
    if bk.startswith("Scotiabank"):
        movs = _parsear_scotiabank(texto_total, paginas_tablas)
        if movs: return movs
    if bk.startswith("Inbursa"):
        movs = _parsear_inbursa(texto_total)
        if movs: return movs
    if bk.startswith("American Express"):
        movs = _parsear_amex(texto_total)
        if movs: return movs
    if bk.startswith("Afirme"):
        movs = _parsear_afirme(texto_total, ruta=ruta, pdfplumber_mod=pdfplumber_mod)
        if movs: return movs
    if bk.startswith("BANSI"):
        movs = _parsear_bansi(texto_total, ruta=ruta, pdfplumber_mod=pdfplumber_mod)
        if movs: return movs

    # ── Auto-detección ──────────────────────────────────────────────────────
    # Afirme
    if any(k in texto_total.upper() for k in ("BANCA AFIRME", "AFIRME GRUPO FINANCIERO",
                                               "BAF-950102-JP5", "AFIRMENET")):
        movs = _parsear_afirme(texto_total, ruta=ruta, pdfplumber_mod=pdfplumber_mod)
        if movs: return movs
    # American Express
    if any(k in texto_total for k in ("Corporate Card", "American Express", "Detalle de Transacción")):
        movs = _parsear_amex(texto_total)
        if movs: return movs
    # Inbursa
    if any(k in texto_total.upper() for k in ("BANCO INBURSA", "BII931004P61",
                                               "GRUPO FINANCIERO INBURSA", "INBURSA")):
        movs = _parsear_inbursa(texto_total)
        if movs: return movs
    # BANSI
    if any(k in texto_total.upper() for k in ("BANSI", "BAN950525MD6")):
        movs = _parsear_bansi(texto_total, ruta=ruta, pdfplumber_mod=pdfplumber_mod)
        if movs: return movs
    # Banorte: patrón de fecha DD-MMM-YY
    BANORTE_PAT = re.compile(r"\d{2}-(?:ENE|FEB|MAR|ABR|MAY|JUN|JUL|AGO|SEP|OCT|NOV|DIC)-\d{2}")
    if BANORTE_PAT.search(texto_total) or any(k in texto_total.upper() for k in
                                               ("BANORTE", "BXON830831LJ4")):
        movs = _parsear_banorte(texto_total, ruta=ruta, pdfplumber_mod=pdfplumber_mod)
        if movs: return movs
    # Banamex / Citibanamex
    if any(k in texto_total.upper() for k in ("BANAMEX", "CITIBANAMEX", "CITI BANAMEX",
                                               "CNB970115PN4")):
        movs = _parsear_banamex(texto_total, "Banamex Débito")
        if movs: return movs
    # Santander / HSBC / Banregio (mismo parser)
    if any(k in texto_total.upper() for k in ("BANCO SANTANDER", "HSBC MEXICO", "HSBC MÉXICO",
                                               "BANREGIO", "BANCO REGIONAL")):
        movs = _parsear_santander(texto_total)
        if movs: return movs
    # Scotiabank
    if any(k in texto_total.upper() for k in ("SCOTIABANK", "BBSC950831")):
        movs = _parsear_scotiabank(texto_total, paginas_tablas)
        if movs: return movs
    # BBVA variantes
    if any(k in texto_total.upper() for k in ("LIBRETON","LIBRETÓN","CUENTA DIGITAL")):
        movs = _parsear_bbva_libreton(ruta, pdfplumber_mod)
        if movs: return movs
    if any(k in texto_total.upper() for k in ("CASH MANAGEMENT","MAESTRA PYME","OPER LIQ COD")):
        movs = _parsear_bbva_cashmanagement(ruta, pdfplumber_mod)
        if movs: return movs
    # Marcadores TDC en texto
    if any(k in texto_total.upper() for k in ("T NEGOC", "LCDIGITAL")):
        movs = _parsear_bbva_tdc(texto_total, paginas_tablas, ruta=ruta, pdfplumber_mod=pdfplumber_mod)
        if movs: return movs
    if any("CARGO" in str(t) or "ABONO" in str(t) for t in paginas_tablas):
        movs = _parsear_bbva(texto_total, paginas_tablas, "BBVA Débito")
        if movs: return movs
    if not texto_total.strip():
        # PDF escaneado: OCR rápido de pág 1 para detectar el formato antes de ir a TDC
        _ocr_pag1 = ""
        try:
            from pdf2image import convert_from_path as _cvt2
            import pytesseract as _tsr2
            _imgs2 = _cvt2(ruta, dpi=150, first_page=1, last_page=1)
            if _imgs2:
                _ocr_pag1 = _tsr2.image_to_string(_imgs2[0], config='--psm 6')
        except Exception:
            pass
        _op1u = _ocr_pag1.upper()
        if any(k in _op1u for k in ("MAESTRA PYME", "OPER LIQ COD", "CASH MANAGEMENT")):
            movs = _parsear_bbva_cashmanagement(ruta, pdfplumber_mod)
            if movs: return movs
        if any(k in _op1u for k in ("LIBRETON", "LIBRETÓN", "CUENTA DIGITAL")):
            movs = _parsear_bbva_libreton(ruta, pdfplumber_mod)
            if movs: return movs
        # Fallback: TDC OCR
        movs = _parsear_bbva_tdc("", paginas_tablas, ruta=ruta, pdfplumber_mod=pdfplumber_mod)
        if movs: return movs
    patron_fecha = re.compile(r"\b(\d{1,2}[/\-]\d{1,2}[/\-]\d{2,4})\b")
    patron_monto = re.compile(r"[\d,]+\.\d{2}")
    movimientos = []
    for linea in texto_total.splitlines():
        if not patron_fecha.search(linea): continue
        mov = _parsear_linea(linea, patron_fecha, patron_monto)
        if mov: movimientos.append(mov)
    return movimientos


def leer_excel(ruta, openpyxl_mod):
    """Extrae movimientos de un Excel de estado de cuenta."""
    patron_fecha = re.compile(r"\d{1,2}[/\-]\d{1,2}[/\-]\d{2,4}")
    wb = openpyxl_mod.load_workbook(ruta, data_only=True); ws = wb.active
    movimientos = []; col_fecha = col_desc = col_dep = col_ret = None
    for row in ws.iter_rows():
        vals = [str(c.value or "").lower() for c in row]
        for i, v in enumerate(vals):
            if "fecha" in v and col_fecha is None: col_fecha = i
            if any(x in v for x in ("concepto","descripci","referencia")) and col_desc is None: col_desc = i
            if any(x in v for x in ("dep","abono","cargo_cr")) and col_dep is None: col_dep = i
            if any(x in v for x in ("retiro","cargo","egreso")) and col_ret is None: col_ret = i
        if col_fecha is not None: break
    if col_fecha is None: col_fecha, col_desc, col_dep, col_ret = 0, 1, 2, 3
    for row in ws.iter_rows(min_row=2, values_only=True):
        try:
            fecha_raw = row[col_fecha] if col_fecha < len(row) else None
            desc_raw  = row[col_desc]  if col_desc  < len(row) else None
            dep_raw   = row[col_dep]   if col_dep   < len(row) else None
            ret_raw   = row[col_ret]   if col_ret   < len(row) else None
            if fecha_raw is None: continue
            fecha = parse_fecha(str(fecha_raw)) if not hasattr(fecha_raw, "year") else fecha_raw
            dep = float(str(dep_raw).replace(",","")) if dep_raw not in (None,"","None") else 0.0
            ret = float(str(ret_raw).replace(",","")) if ret_raw not in (None,"","None") else 0.0
            desc = str(desc_raw or "—").strip()
            if dep == 0.0 and ret == 0.0: continue
            movimientos.append((fecha, desc, abs(dep), abs(ret)))
        except Exception: continue
    wb.close()
    return movimientos


def extraer_saldo_ini(texto, banco_key=""):
    """Extrae el saldo inicial del período desde el texto del PDF.
    Funciona para todos los bancos soportados. Retorna float o None.
    """
    # Banorte — más específico primero
    m = re.search(r"Saldo\s+inicial\s+del\s+periodo[^0-9\n]*([\d,]+\.\d{2})", texto, re.I)
    if m:
        try: return float(m.group(1).replace(",", ""))
        except ValueError: pass
    # BBVA / Banamex / genérico
    m = re.search(
        r"(?:SALDO\s+FINAL\s+DEL\s+PERIODO\s+ANTERIOR|SALDO\s+ANTERIOR|"
        r"Saldo\s+[Aa]nterior|Saldo\s+inicial|Balance\s+[Ii]nicial)"
        r"[:\s\$]*([\d,]+\.\d{2})",
        texto, re.I
    )
    if m:
        try: return float(m.group(1).replace(",", ""))
        except ValueError: pass
    return None


def calcular_saldos(movimientos, saldo_ini=0.0):
    """Calcula saldo acumulado para movimientos que no lo traen."""
    filas = []; saldo = saldo_ini; total_dep = total_ret = 0.0
    for mov in movimientos:
        if len(mov) == 5:
            fecha, desc, dep, ret, saldo = mov
        else:
            fecha, desc, dep, ret = mov
            saldo += dep - ret
        total_dep += dep; total_ret += ret
        filas.append((fecha, desc, dep, ret, saldo))
    return filas, total_dep, total_ret


def generar_excel_bytes(filas, nombre_base, saldo_ini=0.0, saldo_esp=None, banco=""):
    """Genera el Excel de reporte y lo retorna como bytes."""
    import io
    import xlsxwriter

    total_dep = sum(f[2] for f in filas)
    total_ret = sum(f[3] for f in filas)
    saldo_fin_real = filas[-1][4] if filas else saldo_ini

    buf = io.BytesIO()
    wb = xlsxwriter.Workbook(buf, {"in_memory": True})
    ws  = wb.add_worksheet("Movimientos")
    ws_c = wb.add_worksheet("Conciliación")

    fmt_h   = wb.add_format({"bold":True,"bg_color":"#1E6FBF","font_color":"#FFFFFF","border":1,"align":"center"})
    fmt_d   = wb.add_format({"num_format":"DD/MM/YYYY","border":1})
    fmt_t   = wb.add_format({"border":1})
    fmt_dep = wb.add_format({"num_format":"#,##0.00","border":1,"bg_color":"#E6F2FB"})
    fmt_ret = wb.add_format({"num_format":"#,##0.00","border":1,"bg_color":"#FDE8E4"})
    fmt_sal = wb.add_format({"num_format":"#,##0.00","border":1,"bold":True})
    fmt_ttl = wb.add_format({"bold":True,"bg_color":"#CFE7F8","num_format":"#,##0.00","border":1})
    fmt_lbl = wb.add_format({"bold":True,"border":1})
    fmt_tit = wb.add_format({"bold":True,"font_size":14,"font_color":"#1E6FBF","align":"center","valign":"vcenter"})
    fmt_sub = wb.add_format({"bold":True,"font_size":11,"bg_color":"#AED6F2","border":1,"align":"center"})
    fmt_cl  = wb.add_format({"bold":True,"border":1,"bg_color":"#B7D9EF","align":"left","indent":1})
    fmt_cv  = wb.add_format({"num_format":"#,##0.00","border":1,"align":"right"})
    fmt_ct  = wb.add_format({"bold":True,"num_format":"#,##0.00","border":2,"bg_color":"#CFE7F8","align":"right"})
    fmt_ok  = wb.add_format({"bold":True,"num_format":"#,##0.00","border":2,"bg_color":"#E6F2FB","font_color":"#3E6E96","align":"right"})
    fmt_err = wb.add_format({"bold":True,"num_format":"#,##0.00","border":2,"bg_color":"#FDE8E4","font_color":"#E14B3D","align":"right"})

    n_filas = len(filas)
    _banco_lbl = banco if banco and banco not in ("", "Auto-detectar") else ""
    _titulo = (f"Estado de Cuenta — {_banco_lbl}  |  {nombre_base}  ({n_filas} movimientos)"
               if _banco_lbl
               else f"Estado de Cuenta — {nombre_base}  ({n_filas} movimientos)")
    ws.merge_range(0,0,0,4, _titulo, fmt_tit)
    ws.set_row(0, 24)
    ws.set_column(0,0,14); ws.set_column(1,1,55); ws.set_column(2,4,17)
    for c, h in enumerate(["Fecha","Descripci\u00f3n","Dep\u00f3sito","Retiro","Saldo"]):
        ws.write(1, c, h, fmt_h)
    ws.freeze_panes(2, 0)
    ws.autofilter(1, 0, 1+n_filas, 4)
    for r, (fecha, desc, dep, ret, sal) in enumerate(filas, start=2):
        if isinstance(fecha, str): ws.write(r, 0, fecha, fmt_t)
        else: ws.write_datetime(r, 0, datetime.combine(fecha, datetime.min.time()), fmt_d)
        ws.write(r, 1, desc, fmt_t)
        ws.write(r, 2, dep if dep else "", fmt_dep if dep else fmt_t)
        ws.write(r, 3, ret if ret else "", fmt_ret if ret else fmt_t)
        ws.write(r, 4, sal, fmt_sal)
    tot_row = n_filas + 2
    ws.write(tot_row, 1, "TOTALES", fmt_lbl)
    ws.write_formula(tot_row, 2, f"=SUM(C3:C{tot_row})", fmt_ttl)
    ws.write_formula(tot_row, 3, f"=SUM(D3:D{tot_row})", fmt_ttl)
    ws.write(tot_row, 4, saldo_fin_real, fmt_ttl)
    ws.set_landscape(); ws.fit_to_pages(1, 0); ws.repeat_rows(1)

    diferencia = (saldo_fin_real - saldo_esp) if saldo_esp is not None else None
    ws_c.set_column(0,0,36); ws_c.set_column(1,1,20)
    ws_c.merge_range(0,0,0,1,"Conciliaci\u00f3n Bancaria", fmt_tit)
    ws_c.set_row(0, 24)
    _sub_lbl = f"{_banco_lbl} — {nombre_base}" if _banco_lbl else nombre_base
    ws_c.merge_range(1,0,1,1, _sub_lbl, fmt_sub)
    conc_data = [
        ("Saldo inicial", saldo_ini, fmt_cv),
        ("(+) Total dep\u00f3sitos", total_dep, fmt_cv),
        ("(-) Total retiros", total_ret, fmt_cv),
        ("= Saldo final calculado", saldo_fin_real, fmt_ct),
    ]
    if saldo_esp is not None:
        conc_data.append(("Saldo final esperado (banco)", saldo_esp, fmt_cv))
        f_dif = fmt_ok if diferencia is not None and abs(diferencia) < 0.01 else fmt_err
        conc_data.append(("Diferencia (calculado \u2212 esperado)", diferencia, f_dif))
    for i, (lbl, val, fmt_v) in enumerate(conc_data, start=2):
        ws_c.write(i, 0, lbl, fmt_cl); ws_c.write(i, 1, val, fmt_v)

    wb.close()
    buf.seek(0)
    _ee_data = buf.read()
    try:
        import _estilo_excel as _ee; _ee_data = _ee.aplicar_bytes(_ee_data)
    except Exception:
        pass
    return _ee_data


BANCOS = [
    "Auto-detectar",
    "Banorte D\u00e9bito", "Banorte Empresarial",
    "BBVA D\u00e9bito", "BBVA Pyme", "BBVA Cash Management", "BBVA TDC", "BBVA Libret\u00f3n",
    "Banamex D\u00e9bito", "Banamex Empresarial",
    "Santander", "HSBC", "Scotiabank",
    "Banregio", "Inbursa", "American Express", "Afirme", "BANSI",
]

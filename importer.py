"""
Módulo de importación multiformato para Inventario Automotriz.
Soporta Excel (.xlsx, .xls), CSV, JSON y XML de forma ligera (apto 4 GB RAM),
segura (validación de firma, límites de tamaño y protección XXE/ZipBomb) y
totalmente compatible con la tabla `productos` y `ubicaciones` existentes.
"""
import csv
import hashlib
import json
import os
import re
import unicodedata
import xml.etree.ElementTree as ET
import zipfile

# Límites de seguridad y memoria (optimizado para equipos con 4 GB de RAM)
MAX_FILE_SIZE_BYTES = 15 * 1024 * 1024          # 15 MB máximo por archivo
MAX_XLSX_UNCOMPRESSED_BYTES = 60 * 1024 * 1024  # 60 MB descomprimidos máximo (anti zip-bomb)
MAX_ROWS = 25000                                 # Límite seguro de filas por importación

SUPPORTED_EXTENSIONS = {".xlsx", ".xls", ".csv", ".json", ".xml"}
_DANGEROUS_XML_RE = re.compile(rb"<!(?:DOCTYPE|ENTITY)\b", re.IGNORECASE)

# Campos reales del sistema (productos + referencia a ubicaciones)
CAMPOS_DESTINO = [
    ("", "-- Ignorar columna --"),
    ("codigo", "Código * (Obligatorio)"),
    ("nombre", "Nombre * (Obligatorio)"),
    ("detalle", "Detalle"),
    ("modelo", "Marca"),
    ("cantidad", "Cantidad (Stock)"),
    ("ubicacion", "Ubicación Repuesto"),
    ("precio_neto", "Precio Neto (CLP)"),
    ("porcentaje_ganancia", "% Ganancia"),
    ("precio_venta", "Precio Venta (Solo revisión)"),
]

CAMPO_LABELS = dict(CAMPOS_DESTINO)
LABEL_TO_CAMPO = {label: key for key, label in CAMPOS_DESTINO}

# Alias normalizados para detección automática de encabezados
ALIASES_CAMPOS = {
    "codigo": {
        "codigo", "cod", "sku", "codigo producto", "cod producto", "codigo repuesto",
        "cod repuesto", "codigo barra", "codigo de barra", "codigo barras", "part number",
        "nro parte", "numero parte", "numero de parte", "n parte", "ref", "referencia",
        "id producto", "clave", "code", "barcode"
    },
    "nombre": {
        "nombre", "producto", "nombre producto", "nombre del producto", "repuesto",
        "nombre repuesto", "nombre del repuesto", "descripcion", "articulo", "item",
        "nombre articulo", "title", "name", "product"
    },
    "detalle": {
        "detalle", "detalles", "observacion", "observaciones", "nota", "notas",
        "comentario", "comentarios", "especificacion", "especificaciones",
        "descripcion larga", "aplicacion", "compatibilidad", "detail", "notes"
    },
    "modelo": {
        "marca", "modelo", "fabricante", "brand", "linea", "maker", "model",
        "marca repuesto", "marca producto"
    },
    "cantidad": {
        "cantidad", "stock", "stock actual", "existencia", "existencias", "unidades",
        "cant", "uds", "disponible", "inventario", "qty", "quantity", "saldo"
    },
    "ubicacion": {
        "ubicacion", "ubicacion repuesto", "estante", "pasillo", "bodega", "almacen",
        "gaveta", "rack", "seccion", "sector", "posicion", "location", "lugar", "deposito"
    },
    "precio_neto": {
        "precio neto", "neto", "costo", "costo neto", "precio compra", "valor neto",
        "precio costo", "costo unitario", "p neto", "neto clp", "costo clp", "cost", "net price"
    },
    "porcentaje_ganancia": {
        "ganancia", "porcentaje ganancia", "porcentaje", "pct ganancia", "margen",
        "utilidad", "porcentaje utilidad", "recargo", "markup", "margin"
    },
    "precio_venta": {
        "precio venta", "precio de venta", "venta", "pvp", "precio publico",
        "valor venta", "precio unitario", "precio unit", "venta clp", "precio",
        "precio final", "price", "sale price"
    },
}


def normalizar_texto(texto):
    """Normaliza encabezados quitando acentos, mayúsculas, símbolos y espacios extra."""
    if texto is None:
        return ""
    s = str(texto).strip().lower()
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = re.sub(r"[^a-z0-9]+", " ", s).strip()
    return s


def limpiar_numero_estricto(val):
    """
    Convierte valores monetarios (CLP como '$1.350', '1.250.000', '19,5%') en float.
    Retorna (True, None) si está vacío, (True, float) si es válido, o (False, None) si es inválido.
    """
    if val is None:
        return True, None
    if isinstance(val, bool):
        return False, None
    if isinstance(val, (int, float)):
        if val != val:  # NaN
            return False, None
        return True, float(val)

    s = str(val).strip()
    if not s:
        return True, None

    s_clean = s.upper().replace("CLP", "").replace("$", "").replace("%", "").replace(" ", "")
    if not s_clean:
        return True, None

    if s_clean.count(".") > 1 and "," not in s_clean:
        s_clean = s_clean.replace(".", "")
    elif "." in s_clean and "," in s_clean:
        if s_clean.rfind(",") > s_clean.rfind("."):
            s_clean = s_clean.replace(".", "").replace(",", ".")
        else:
            s_clean = s_clean.replace(",", "")
    elif "," in s_clean:
        s_clean = s_clean.replace(",", ".")
    elif "." in s_clean:
        partes = s_clean.split(".")
        entera = partes[0].lstrip("-")
        if len(partes) == 2 and len(partes[1]) == 3 and entera.isdigit() and partes[1].isdigit() and entera != "0":
            s_clean = s_clean.replace(".", "")

    try:
        num = float(s_clean)
        if num != num:
            return False, None
        return True, num
    except ValueError:
        return False, None


def formatear_valor_celda(val):
    """Convierte valores de celdas Excel/CSV/JSON/XML a texto limpio."""
    if val is None:
        return ""
    if isinstance(val, bool):
        return "1" if val else "0"
    if isinstance(val, float):
        if val != val:
            return ""
        if val.is_integer():
            return str(int(val))
        return str(val)
    return str(val).strip()


def validar_archivo_seguro(filepath):
    """
    Valida permisos, tipo real de archivo, ausencia de enlaces simbólicos y límites de tamaño.
    Devuelve (ok, extension, sha256_hex, mensaje_error).
    """
    if not filepath or not isinstance(filepath, str):
        return False, "", "", "Ruta de archivo inválida."

    if os.path.islink(filepath):
        return False, "", "", "No se permiten enlaces simbólicos por seguridad."

    if not os.path.isfile(filepath):
        return False, "", "", "El archivo seleccionado no existe o no es un archivo regular."

    if not os.access(filepath, os.R_OK):
        return False, "", "", "No tienes permisos de lectura sobre el archivo seleccionado."

    ext = os.path.splitext(filepath)[1].lower()
    if ext not in SUPPORTED_EXTENSIONS:
        return False, ext, "", f"Formato no soportado ({ext or 'sin extensión'}). Usa .xlsx, .xls, .csv, .json o .xml."

    size = os.path.getsize(filepath)
    if size <= 0:
        return False, ext, "", "El archivo está vacío."
    if size > MAX_FILE_SIZE_BYTES:
        mb = MAX_FILE_SIZE_BYTES // (1024 * 1024)
        return False, ext, "", f"El archivo supera el límite máximo permitido ({mb} MB)."

    # Verificar firma real de contenido y calcular SHA-256 por bloques (bajo uso de RAM)
    hasher = hashlib.sha256()
    with open(filepath, "rb") as f:
        header_bytes = f.read(65536)
        hasher.update(header_bytes)
        while True:
            chunk = f.read(65536)
            if not chunk:
                break
            hasher.update(chunk)
    file_hash = hasher.hexdigest()

    if ext == ".xlsx":
        if not header_bytes.startswith(b"PK"):
            return False, ext, file_hash, "El archivo .xlsx no tiene una firma ZIP/OOXML válida."
        try:
            with zipfile.ZipFile(filepath, "r") as zf:
                total_uncompressed = 0
                for info in zf.infolist():
                    name = info.filename
                    if ".." in name or name.startswith("/") or "\\" in name:
                        return False, ext, file_hash, "El archivo .xlsx contiene rutas internas sospechosas."
                    total_uncompressed += info.file_size
                    if total_uncompressed > MAX_XLSX_UNCOMPRESSED_BYTES:
                        return False, ext, file_hash, "El archivo .xlsx excede el tamaño descomprimido seguro (posible zip bomb)."
                    if name.endswith(".xml") or name.endswith(".rels"):
                        with zf.open(info, "r") as member:
                            raw_head = member.read(4096)
                            if _DANGEROUS_XML_RE.search(raw_head):
                                return False, ext, file_hash, "El archivo .xlsx contiene declaraciones XML no permitidas."
        except zipfile.BadZipFile:
            return False, ext, file_hash, "El archivo .xlsx está corrupto o no es un libro Excel válido."

    elif ext == ".xls":
        if not header_bytes.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
            return False, ext, file_hash, "El archivo .xls no corresponde al formato binario Excel 97-2003 válido."

    elif ext in (".csv", ".json", ".xml"):
        if b"\x00" in header_bytes:
            return False, ext, file_hash, f"El archivo {ext} contiene bytes binarios no válidos."
        if ext == ".xml":
            # Revisión rápida de entidades XML en todo el archivo
            with open(filepath, "rb") as f:
                raw = f.read()
            if _DANGEROUS_XML_RE.search(raw):
                return False, ext, file_hash, "El archivo XML contiene declaraciones DOCTYPE o ENTITY bloqueadas por seguridad (anti-XXE)."

    return True, ext, file_hash, ""


def _normalizar_filas_tabulares(raw_rows):
    """Detecta la primera fila no vacía como encabezados y normaliza ancho de columnas."""
    start_idx = None
    for idx, row in enumerate(raw_rows):
        if any(formatear_valor_celda(c) != "" for c in row):
            start_idx = idx
            break
    if start_idx is None:
        return [], []

    header_row = [formatear_valor_celda(c) for c in raw_rows[start_idx]]
    # Recortar columnas vacías al final del encabezado si tampoco tienen datos abajo
    max_cols = len(header_row)
    for row in raw_rows[start_idx + 1:]:
        if len(row) > max_cols:
            max_cols = len(row)

    headers = []
    seen_headers = {}
    for col_i in range(max_cols):
        base = header_row[col_i] if col_i < len(header_row) else ""
        if not base:
            base = f"Columna_{col_i + 1}"
        # Evitar nombres de encabezado duplicados
        count = seen_headers.get(base, 0) + 1
        seen_headers[base] = count
        headers.append(base if count == 1 else f"{base} ({count})")

    data_rows = []
    for row in raw_rows[start_idx + 1:]:
        vals = [formatear_valor_celda(row[i]) if i < len(row) else "" for i in range(max_cols)]
        if any(v != "" for v in vals):
            data_rows.append(vals)

    # Eliminar columnas completamente vacías sin nombre significativo (Columna_N)
    keep_indices = []
    for i, h in enumerate(headers):
        has_data = any(r[i] != "" for r in data_rows)
        if not h.startswith("Columna_") or has_data:
            keep_indices.append(i)

    final_headers = [headers[i] for i in keep_indices]
    final_rows = [[r[i] for i in keep_indices] for r in data_rows]
    return final_headers, final_rows


def _formatear_celda_con_formato(val, number_format=""):
    """Convierte celdas numéricas con formato porcentaje en Excel (0.3 -> '30%') antes de normalizar."""
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        if val != val:
            return ""
        fmt = str(number_format or "")
        fmt_clean = re.sub(r'"[^"]*"', "", fmt)
        if "%" in fmt_clean:
            pct = round(float(val) * 100.0, 6)
            if pct.is_integer():
                return f"{int(pct)}%"
            return f"{pct:g}%"
    return val


def _leer_xlsx(filepath, sheet_name=None):
    """Lee un archivo .xlsx en modo streaming (read_only) con bajo consumo de RAM."""
    try:
        import openpyxl
    except ImportError:
        return _leer_xlsx_nativo(filepath, sheet_name=sheet_name)

    wb = None
    try:
        wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
        sheets = list(wb.sheetnames)
        if not sheets:
            return False, None, "El libro Excel no contiene hojas."
        selected = sheet_name if sheet_name in sheets else sheets[0]
        ws = wb[selected]

        raw_rows = []
        for idx, row in enumerate(ws.iter_rows(values_only=False)):
            if idx >= MAX_ROWS + 5:
                raise ValueError(f"El archivo supera el límite de {MAX_ROWS} filas.")
            raw_rows.append([
                _formatear_celda_con_formato(cell.value, getattr(cell, "number_format", ""))
                for cell in row
            ])

        headers, rows = _normalizar_filas_tabulares(raw_rows)
        if not headers or not rows:
            return False, None, f"La hoja '{selected}' no contiene registros válidos."
        return True, {
            "headers": headers,
            "rows": rows,
            "sheets": sheets,
            "selected_sheet": selected,
            "formato": "XLSX",
        }, ""
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                pass


def _leer_xlsx_nativo(filepath, sheet_name=None):
    """Lector OOXML ligero basado en stdlib (respaldo si openpyxl no está disponible)."""
    ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ns_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

    def _col_to_idx(cell_ref):
        letters = "".join(ch for ch in cell_ref if ch.isalpha()).upper()
        idx = 0
        for ch in letters:
            idx = idx * 26 + (ord(ch) - ord("A") + 1)
        return max(0, idx - 1)

    with zipfile.ZipFile(filepath, "r") as zf:
        shared_strings = []
        if "xl/sharedStrings.xml" in zf.namelist():
            root_ss = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in root_ss.findall(f"{{{ns_main}}}si"):
                parts = [t.text or "" for t in si.iter(f"{{{ns_main}}}t")]
                shared_strings.append("".join(parts))

        wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
        rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        rel_map = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels_root}

        sheets_info = []
        for sh in wb_root.findall(f".//{{{ns_main}}}sheet"):
            name = sh.attrib.get("name", "Hoja1")
            rid = sh.attrib.get(f"{{{ns_rel}}}id")
            target = rel_map.get(rid, "").lstrip("/")
            if target and not target.startswith("xl/"):
                target = "xl/" + target
            sheets_info.append((name, target))

        if not sheets_info:
            return False, None, "El archivo .xlsx no contiene hojas."

        sheet_names = [s[0] for s in sheets_info]
        selected = sheet_name if sheet_name in sheet_names else sheet_names[0]
        target_xml = dict(sheets_info)[selected]
        sh_root = ET.fromstring(zf.read(target_xml))

        raw_rows = []
        for r_idx, row_el in enumerate(sh_root.findall(f".//{{{ns_main}}}sheetData/{{{ns_main}}}row")):
            if r_idx >= MAX_ROWS + 5:
                raise ValueError(f"El archivo supera el límite de {MAX_ROWS} filas.")
            row_dict = {}
            max_c = -1
            for c_el in row_el.findall(f"{{{ns_main}}}c"):
                ref = c_el.attrib.get("r", "")
                c_idx = _col_to_idx(ref) if ref else (max_c + 1)
                max_c = max(max_c, c_idx)
                c_type = c_el.attrib.get("t", "")
                v_el = c_el.find(f"{{{ns_main}}}v")
                is_el = c_el.find(f"{{{ns_main}}}is")
                val = ""
                if c_type == "inlineStr" and is_el is not None:
                    val = "".join(t.text or "" for t in is_el.iter(f"{{{ns_main}}}t"))
                elif v_el is not None and v_el.text is not None:
                    if c_type == "s":
                        try:
                            val = shared_strings[int(v_el.text)]
                        except (ValueError, IndexError):
                            val = v_el.text
                    else:
                        val = v_el.text
                row_dict[c_idx] = val
            row_list = [row_dict.get(i, "") for i in range(max_c + 1)] if max_c >= 0 else []
            raw_rows.append(row_list)

        headers, rows = _normalizar_filas_tabulares(raw_rows)
        if not headers or not rows:
            return False, None, f"La hoja '{selected}' no contiene registros válidos."
        return True, {
            "headers": headers,
            "rows": rows,
            "sheets": sheet_names,
            "selected_sheet": selected,
            "formato": "XLSX",
        }, ""


def _leer_xls(filepath, sheet_name=None):
    """Lee un archivo Excel antiguo (.xls) usando xlrd con bajo consumo de RAM."""
    try:
        import xlrd
    except ImportError:
        return False, None, (
            "Falta la librería ligera 'xlrd' para leer archivos .xls antiguos.\n"
            "Puedes instalarla ejecutando: pip install xlrd"
        )

    wb = None
    try:
        try:
            wb = xlrd.open_workbook(filepath, on_demand=True, formatting_info=True)
            tiene_formatos = True
        except Exception:
            wb = xlrd.open_workbook(filepath, on_demand=True)
            tiene_formatos = False
        sheets = list(wb.sheet_names())
        if not sheets:
            return False, None, "El libro .xls no contiene hojas."
        selected = sheet_name if sheet_name in sheets else sheets[0]
        ws = wb.sheet_by_name(selected)
        if ws.nrows > MAX_ROWS + 5:
            raise ValueError(f"El archivo supera el límite de {MAX_ROWS} filas.")

        raw_rows = []
        for r_i in range(ws.nrows):
            fila_vals = []
            for c_i in range(ws.ncols):
                val = ws.cell_value(r_i, c_i)
                fmt_str = ""
                if tiene_formatos and ws.cell_type(r_i, c_i) == xlrd.XL_CELL_NUMBER:
                    try:
                        xf_idx = ws.cell_xf_index(r_i, c_i)
                        fmt_key = wb.xf_list[xf_idx].format_key
                        fmt_str = wb.format_map[fmt_key].format_str
                    except Exception:
                        fmt_str = ""
                fila_vals.append(_formatear_celda_con_formato(val, fmt_str))
            raw_rows.append(fila_vals)

        headers, rows = _normalizar_filas_tabulares(raw_rows)
        if not headers or not rows:
            return False, None, f"La hoja '{selected}' no contiene registros válidos."
        return True, {
            "headers": headers,
            "rows": rows,
            "sheets": sheets,
            "selected_sheet": selected,
            "formato": "XLS",
        }, ""
    finally:
        if wb is not None:
            try:
                wb.release_resources()
            except Exception:
                pass


def _leer_csv(filepath):
    """Lee un archivo CSV detectando codificación y separador automáticamente."""
    text = None
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            with open(filepath, "r", encoding=enc, newline="") as f:
                sample = f.read(8192)
                f.seek(0)
                text = (enc, sample)
            break
        except UnicodeDecodeError:
            continue

    if text is None:
        return False, None, "No se pudo decodificar el archivo CSV (codificación no reconocida)."

    encoding, sample = text
    delimiter = ","
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        delimiter = dialect.delimiter
    except csv.Error:
        counts = {sep: sample.count(sep) for sep in (";", ",", "\t", "|")}
        best = max(counts, key=counts.get)
        if counts[best] > 0:
            delimiter = best

    raw_rows = []
    with open(filepath, "r", encoding=encoding, newline="") as f:
        reader = csv.reader(f, delimiter=delimiter)
        for idx, row in enumerate(reader):
            if idx >= MAX_ROWS + 5:
                raise ValueError(f"El archivo CSV supera el límite de {MAX_ROWS} filas.")
            raw_rows.append(row)

    headers, rows = _normalizar_filas_tabulares(raw_rows)
    if not headers or not rows:
        return False, None, "El archivo CSV no contiene registros válidos."

    return True, {
        "headers": headers,
        "rows": rows,
        "sheets": [],
        "selected_sheet": "",
        "formato": f"CSV ({encoding}, '{delimiter}')",
    }, ""


def _leer_json(filepath):
    """Lee un archivo JSON con una lista de productos o una clave contenedora de lista."""
    data = None
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            with open(filepath, "r", encoding=enc) as f:
                data = json.load(f)
            break
        except UnicodeDecodeError:
            continue

    if data is None:
        return False, None, "No se pudo leer la codificación del archivo JSON."

    records = None
    if isinstance(data, list):
        records = [r for r in data if isinstance(r, dict)]
    elif isinstance(data, dict):
        for key in ("productos", "inventario", "items", "datos", "data", "registros", "rows"):
            val = data.get(key)
            if isinstance(val, list) and any(isinstance(r, dict) for r in val):
                records = [r for r in val if isinstance(r, dict)]
                break
        if records is None:
            for val in data.values():
                if isinstance(val, list) and any(isinstance(r, dict) for r in val):
                    records = [r for r in val if isinstance(r, dict)]
                    break

    if not records:
        return False, None, "El JSON debe contener una lista de objetos (productos)."
    if len(records) > MAX_ROWS:
        return False, None, f"El archivo JSON supera el límite de {MAX_ROWS} registros."

    headers = []
    seen = set()
    for rec in records:
        for k in rec.keys():
            ks = str(k).strip() or "campo"
            if ks not in seen:
                seen.add(ks)
                headers.append(ks)

    rows = []
    for rec in records:
        row_vals = []
        for h in headers:
            v = rec.get(h, "")
            if isinstance(v, (dict, list)):
                row_vals.append(json.dumps(v, ensure_ascii=False))
            else:
                row_vals.append(formatear_valor_celda(v))
        if any(x != "" for x in row_vals):
            rows.append(row_vals)

    if not rows:
        return False, None, "El archivo JSON no contiene registros válidos."

    return True, {
        "headers": headers,
        "rows": rows,
        "sheets": [],
        "selected_sheet": "",
        "formato": "JSON",
    }, ""


def _leer_xml(filepath):
    """Lee un archivo XML tabular detectando los nodos repetidos de producto (protegido contra XXE)."""
    with open(filepath, "rb") as f:
        raw = f.read()

    if _DANGEROUS_XML_RE.search(raw):
        return False, None, "El XML contiene DOCTYPE o ENTITY no permitidos por seguridad."

    root = ET.fromstring(raw)

    # Buscar lista de nodos hijos directos o de segundo nivel que representen registros
    candidates = [el for el in list(root) if len(list(el)) > 0 or el.attrib]
    if len(candidates) == 1 and len(list(candidates[0])) > 0:
        sub = [el for el in list(candidates[0]) if len(list(el)) > 0 or el.attrib]
        if sub:
            candidates = sub

    if not candidates:
        return False, None, "No se encontraron registros estructurados dentro del archivo XML."
    if len(candidates) > MAX_ROWS:
        return False, None, f"El archivo XML supera el límite de {MAX_ROWS} registros."

    def _strip_ns(tag):
        return tag.split("}", 1)[-1] if "}" in tag else tag

    headers = []
    seen = set()
    extracted = []
    for el in candidates:
        item = {}
        for k, v in el.attrib.items():
            ks = _strip_ns(k).strip()
            if ks:
                item[ks] = formatear_valor_celda(v)
                if ks not in seen:
                    seen.add(ks)
                    headers.append(ks)
        for child in list(el):
            ks = _strip_ns(child.tag).strip()
            if ks:
                txt = "".join(child.itertext()).strip()
                item[ks] = txt
                if ks not in seen:
                    seen.add(ks)
                    headers.append(ks)
        if any(val != "" for val in item.values()):
            extracted.append(item)

    if not headers or not extracted:
        return False, None, "El archivo XML no contiene columnas ni filas válidas."

    rows = [[it.get(h, "") for h in headers] for it in extracted]
    return True, {
        "headers": headers,
        "rows": rows,
        "sheets": [],
        "selected_sheet": "",
        "formato": "XML",
    }, ""


def cargar_archivo_importacion(filepath, sheet_name=None):
    """
    Valida seguridad y lee un archivo (.xlsx, .xls, .csv, .json o .xml).
    Retorna (ok, paquete_datos, mensaje_error).
    """
    ok_sec, ext, file_hash, err_sec = validar_archivo_seguro(filepath)
    if not ok_sec:
        return False, None, err_sec

    try:
        if ext == ".xlsx":
            ok, data, msg = _leer_xlsx(filepath, sheet_name=sheet_name)
        elif ext == ".xls":
            ok, data, msg = _leer_xls(filepath, sheet_name=sheet_name)
        elif ext == ".csv":
            ok, data, msg = _leer_csv(filepath)
        elif ext == ".json":
            ok, data, msg = _leer_json(filepath)
        elif ext == ".xml":
            ok, data, msg = _leer_xml(filepath)
        else:
            return False, None, f"Formato no soportado: {ext}"

        if not ok:
            return False, None, msg

        data["filepath"] = filepath
        data["filename"] = os.path.basename(filepath)
        data["extension"] = ext
        data["hash"] = file_hash
        return True, data, ""
    except Exception as e:
        return False, None, f"No se pudo leer el archivo ({ext}): {e}"


def detectar_mapeo_columnas(headers):
    """
    Analiza los encabezados del archivo y sugiere asociaciones a campos reales del proyecto.
    Retorna (mapeo_dict, no_reconocidas) donde mapeo_dict = {col_idx: campo_destino}.
    """
    mapeo = {i: "" for i in range(len(headers))}
    usados = set()
    candidatos = []

    for idx, raw_h in enumerate(headers):
        norm = normalizar_texto(raw_h)
        if not norm:
            continue

        mejor_campo = ""
        mejor_puntaje = 0
        for campo, aliases in ALIASES_CAMPOS.items():
            if norm in aliases:
                puntaje = 100
                if puntaje > mejor_puntaje:
                    mejor_puntaje = puntaje
                    mejor_campo = campo
                continue

            # Coincidencia parcial segura
            for alias in aliases:
                if len(alias) >= 4 and (alias in norm or norm in alias):
                    puntaje = 70 if alias == "precio neto" or alias == "precio venta" else 60
                    if puntaje > mejor_puntaje:
                        mejor_puntaje = puntaje
                        mejor_campo = campo

        if mejor_campo and mejor_puntaje > 0:
            candidatos.append((mejor_puntaje, idx, mejor_campo))

    # Asignar primero las coincidencias más fuertes sin duplicar destino automáticamente
    candidatos.sort(key=lambda x: (-x[0], x[1]))
    for puntaje, idx, campo in candidatos:
        if campo not in usados and mapeo[idx] == "":
            mapeo[idx] = campo
            usados.add(campo)

    no_reconocidas = [headers[i] for i in range(len(headers)) if mapeo[i] == ""]
    return mapeo, no_reconocidas


def analizar_y_validar_filas(headers, rows, mapeo, productos_exacto, productos_lower, ubicaciones_map):
    """
    Valida y clasifica cada fila antes de guardarla.
    Estados posibles por fila:
      - 'nuevo'            : Válido y listo para insertar.
      - 'duplicado_bd'     : Código ya existe en la BD (por defecto 'omitir', requiere autorización).
      - 'revision'         : Marcado para revisión manual (ej. trae Precio Venta sin Precio Neto).
      - 'duplicado_archivo': Código repetido dentro del mismo archivo importado.
      - 'error'            : Datos obligatorios faltantes o formatos inválidos.
    """
    campo_a_indice = {}
    for idx, campo in mapeo.items():
        if campo and campo not in campo_a_indice:
            campo_a_indice[campo] = idx

    resultados = []
    codigos_vistos_archivo = {}  # cod_lower -> fila_origen (1-based)
    ubicaciones_nuevas = {}      # lower -> nombre original limpio

    contadores = {
        "total": len(rows),
        "nuevos": 0,
        "duplicados_bd": 0,
        "revision": 0,
        "duplicados_archivo": 0,
        "errores": 0,
    }

    def _get_val(row, campo):
        c_idx = campo_a_indice.get(campo)
        if c_idx is None or c_idx >= len(row):
            return ""
        return str(row[c_idx]).strip()

    for num_fila, row in enumerate(rows, start=1):
        codigo = _get_val(row, "codigo")
        nombre = _get_val(row, "nombre")
        detalle = _get_val(row, "detalle")
        modelo = _get_val(row, "modelo")
        cant_raw = _get_val(row, "cantidad")
        ubi_raw = _get_val(row, "ubicacion")
        neto_raw = _get_val(row, "precio_neto")
        pct_raw = _get_val(row, "porcentaje_ganancia")
        venta_raw = _get_val(row, "precio_venta")

        errores_fila = []
        avisos_revision = []

        # 1. Campos obligatorios reales del modelo productos
        if not codigo:
            errores_fila.append("Falta Código obligatorio")
        if not nombre:
            errores_fila.append("Falta Nombre obligatorio")

        # 2. Validar cantidad (entero >= 0, vacío -> 0)
        ok_c, cant_num = limpiar_numero_estricto(cant_raw)
        if not ok_c:
            errores_fila.append(f"Cantidad inválida ('{cant_raw}')")
            cantidad = 0
        elif cant_num is None:
            cantidad = 0
        else:
            if cant_num < 0:
                errores_fila.append(f"Cantidad negativa ({cant_num})")
                cantidad = 0
            elif not float(cant_num).is_integer():
                errores_fila.append(f"Cantidad debe ser entero ({cant_raw})")
                cantidad = int(round(cant_num))
            else:
                cantidad = int(cant_num)

        # 3. Validar Precio Neto, % Ganancia y Precio Venta
        ok_n, neto_num = limpiar_numero_estricto(neto_raw)
        ok_p, pct_num = limpiar_numero_estricto(pct_raw)
        ok_v, venta_num = limpiar_numero_estricto(venta_raw)

        if not ok_n:
            errores_fila.append(f"Precio Neto inválido ('{neto_raw}')")
        elif neto_num is not None and neto_num < 0:
            errores_fila.append("Precio Neto no puede ser negativo")

        if not ok_p:
            errores_fila.append(f"% Ganancia inválido ('{pct_raw}')")
        elif pct_num is not None and pct_num < 0:
            errores_fila.append("% Ganancia no puede ser negativo")

        if not ok_v:
            errores_fila.append(f"Precio Venta inválido ('{venta_raw}')")
        elif venta_num is not None and venta_num < 0:
            errores_fila.append("Precio Venta no puede ser negativo")

        # Regla acordada: si trae Precio Venta pero NO trae Precio Neto -> marcar para revisión
        if ok_v and venta_num is not None and neto_num is None:
            avisos_revision.append(
                f"Trae Precio Venta (${int(round(venta_num)):,}".replace(",", ".")
                + ") sin Precio Neto: revisa y define Precio Neto / % Ganancia."
            )

        precio_neto = float(neto_num) if (ok_n and neto_num is not None) else 0.0
        pct_ganancia = float(pct_num) if (ok_p and pct_num is not None) else 0.0
        ganancia = precio_neto * (pct_ganancia / 100.0)
        precio_venta_calc = precio_neto + ganancia

        # 4. Verificar ubicación contra tabla `ubicaciones`
        ubi_id = None
        ubi_estado = "vacia"
        if ubi_raw:
            ubi_info = ubicaciones_map.get(ubi_raw.lower())
            if ubi_info:
                ubi_id = ubi_info["id"]
                ubi_raw = ubi_info["nombre"]
                ubi_estado = "existente"
            else:
                ubi_estado = "nueva"
                ubicaciones_nuevas.setdefault(ubi_raw.lower(), ubi_raw)

        # 5. Clasificación final de la fila
        prod_existente = None
        estado = "nuevo"
        accion = "importar"
        motivo = "Listo para importar"

        if errores_fila:
            estado = "error"
            accion = "rechazar"
            motivo = "; ".join(errores_fila)
            contadores["errores"] += 1
        else:
            cod_lower = codigo.lower()
            if cod_lower in codigos_vistos_archivo:
                estado = "duplicado_archivo"
                accion = "rechazar"
                motivo = f"Código repetido en el archivo (ya visto en fila {codigos_vistos_archivo[cod_lower]})"
                contadores["duplicados_archivo"] += 1
            else:
                codigos_vistos_archivo[cod_lower] = num_fila
                prod_existente = productos_exacto.get(codigo) or productos_lower.get(cod_lower)
                if avisos_revision:
                    estado = "revision"
                    accion = "omitir"
                    motivo = "; ".join(avisos_revision)
                    contadores["revision"] += 1
                elif prod_existente is not None:
                    estado = "duplicado_bd"
                    accion = "omitir"  # Nunca sobrescribir automáticamente
                    motivo = f"Código existente en BD (ID #{prod_existente['id']}: {prod_existente['nombre']})"
                    contadores["duplicados_bd"] += 1
                else:
                    contadores["nuevos"] += 1

        resultados.append({
            "fila": num_fila,
            "estado": estado,
            "accion": accion,
            "motivo": motivo,
            "codigo": codigo,
            "nombre": nombre,
            "detalle": detalle,
            "modelo": modelo,
            "cantidad": cantidad,
            "ubicacion_id": ubi_id,
            "ubicacion_nombre": ubi_raw,
            "ubicacion_estado": ubi_estado,
            "precio_neto": precio_neto,
            "porcentaje_ganancia": pct_ganancia,
            "ganancia": ganancia,
            "precio_venta": precio_venta_calc,
            "precio_venta_archivo": venta_num if ok_v else None,
            "prod_existente": prod_existente,
        })

    return resultados, contadores, list(ubicaciones_nuevas.values())


def reevaluar_fila_individual(registro, productos_exacto, productos_lower, ubicaciones_map):
    """Reevalúa una fila después de haber sido editada manualmente en la vista previa."""
    codigo = str(registro.get("codigo", "")).strip()
    nombre = str(registro.get("nombre", "")).strip()
    ubi_nom = str(registro.get("ubicacion_nombre", "")).strip()
    neto = float(registro.get("precio_neto", 0.0))
    pct = float(registro.get("porcentaje_ganancia", 0.0))
    cantidad = int(registro.get("cantidad", 0))

    if not codigo or not nombre:
        registro["estado"] = "error"
        registro["accion"] = "rechazar"
        registro["motivo"] = "Código y Nombre son obligatorios"
        return registro

    if cantidad < 0 or neto < 0 or pct < 0:
        registro["estado"] = "error"
        registro["accion"] = "rechazar"
        registro["motivo"] = "Cantidad, Precio Neto y % Ganancia deben ser >= 0"
        return registro

    registro["ganancia"] = neto * (pct / 100.0)
    registro["precio_venta"] = neto + registro["ganancia"]

    if ubi_nom:
        ubi_info = ubicaciones_map.get(ubi_nom.lower())
        if ubi_info:
            registro["ubicacion_id"] = ubi_info["id"]
            registro["ubicacion_nombre"] = ubi_info["nombre"]
            registro["ubicacion_estado"] = "existente"
        else:
            registro["ubicacion_id"] = None
            registro["ubicacion_estado"] = "nueva"
    else:
        registro["ubicacion_id"] = None
        registro["ubicacion_estado"] = "vacia"

    prod_ex = productos_exacto.get(codigo) or productos_lower.get(codigo.lower())
    registro["prod_existente"] = prod_ex
    if prod_ex is not None:
        registro["estado"] = "duplicado_bd"
        if registro.get("accion") not in ("actualizar", "omitir"):
            registro["accion"] = "omitir"
        registro["motivo"] = f"Código existente en BD (ID #{prod_ex['id']}: {prod_ex['nombre']})"
    else:
        registro["estado"] = "nuevo"
        registro["accion"] = "importar"
        registro["motivo"] = "Corregido y listo para importar"

    return registro

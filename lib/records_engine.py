"""
records_engine.py
=================
Núcleo de procesamiento: parseo de archivos CADA → generación de Excel.
Trabaja completamente en memoria (BytesIO), sin tocar el sistema de archivos.

Los "PDF" de la CADA son archivos ZIP que contienen:
  - N.jpeg  (imagen de cada página)
  - N.txt   (texto extraído de cada página)
  - manifest.json

Este módulo acepta bytes crudos de cada archivo y devuelve un workbook
Excel también en bytes, listo para enviar como respuesta HTTP.
"""

import io
import re
import zipfile
from collections import Counter

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


# ─────────────────────────────────────────────────────────────────────────────
# CONSTANTES
# ─────────────────────────────────────────────────────────────────────────────

MONTHS = {
    "ene": "01", "feb": "02", "mar": "03", "abr": "04",
    "may": "05", "jun": "06", "jul": "07", "ago": "08",
    "sep": "09", "oct": "10", "nov": "11", "dic": "12",
}

STYLES_MAP = {
    "Free":              "Libre",
    "Back":              "Espalda",
    "Breast":            "Pecho",
    "Fly":               "Mariposa",
    "IM":                "Combinado",
    "Free Relay":        "Relevo Libre",
    "Medley Relay":      "Relevo Combinado",
    "Relevo (Masters)":  "Relevo (Masters)",
}

CAT_ORDER = {
    "Absolutos": 1, "Juniors": 2, "Juveniles": 3, "Cadetes": 4, "Menores": 5,
}

STYLE_ORDER = {
    "Libre": 1, "Espalda": 2, "Pecho": 3, "Mariposa": 4, "Combinado": 5,
    "Relevo Libre": 6, "Relevo Combinado": 7, "Relevo (Masters)": 8,
}

LOWER_PARTICLES = {
    "de", "del", "la", "las", "los", "el", "y", "e",
    "van", "von", "di", "da", "le",
}

GRP_COLORS = {
    1: {"hdr": "1B5E20", "l": "E8F5E9", "a": "F1FAF2"},  # verde  – identificación
    2: {"hdr": "0D47A1", "l": "DDEEFF", "a": "EEF5FF"},  # azul   – prueba
    3: {"hdr": "4A148C", "l": "EDE7F6", "a": "F5F0FC"},  # violeta– tiempo/fecha
    4: {"hdr": "B71C1C", "l": "FFEBEE", "a": "FFF5F6"},  # rojo   – club/atleta
}
GRP_LABELS = {
    1: "IDENTIFICACIÓN",
    2: "PRUEBA",
    3: "TIEMPO / FECHA",
    4: "CLUB & ATLETA/S",
}
NAVY = "001F5B"

COLUMNS = [
    ("Categoría",     "Categoría",     14, 1, "c"),
    ("Pileta",        "Pileta",        17, 1, "c"),
    ("Grupo de Edad", "Grupo de Edad", 13, 1, "c"),
    ("Distancia (m)", "Distancia",     13, 2, "c"),
    ("Estilo",        "Estilo",        20, 2, "l"),
    ("Tiempo",        "Tiempo",        11, 3, "c"),
    ("Empate",        "Empate",         8, 3, "c"),
    ("Fecha",         "Fecha",         13, 3, "c"),
    ("Club",          "Club",          10, 4, "c"),
    ("Atleta/s",      "Atleta/s",      52, 4, "l"),
]


# ─────────────────────────────────────────────────────────────────────────────
# HELPERS DE ESTILO
# ─────────────────────────────────────────────────────────────────────────────

def _fill(c):
    return PatternFill("solid", start_color=c, fgColor=c)

def _font(bold=False, color="111111", size=9, italic=False):
    return Font(name="Arial", bold=bold, color=color, size=size, italic=italic)

def _border(color="CCCCCC"):
    s = Side(style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def _align(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)


# ─────────────────────────────────────────────────────────────────────────────
# ESTANDARIZACIÓN DE TIEMPOS Y FECHAS
# ─────────────────────────────────────────────────────────────────────────────

def standardize_time(t: str) -> str:
    t = t.strip().replace(",", ".")
    m = re.match(r"^(\d{1,2}):(\d{2})\.(\d{2})$", t)
    if m:
        return f"{int(m.group(1)):02d}:{m.group(2)}.{m.group(3)}"
    m = re.match(r"^(\d{1,2}):(\d{2})$", t)
    if m:
        return f"{int(m.group(1)):02d}:{m.group(2)}.00"
    m = re.match(r"^(\d{1,2})\.(\d{2})$", t)
    if m:
        return f"00:{int(m.group(1)):02d}.{m.group(2)}"
    m = re.match(r"^(\d{1,2})$", t)
    if m:
        return f"00:{int(m.group(1)):02d}.00"
    return t


def standardize_date(d: str) -> str:
    d = str(d).strip()
    if re.match(r"^\d{2}/\d{2}/\d{4}$", d):
        return d
    m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{2,4})$", d)
    if m:
        day, mo, yr = int(m.group(1)), int(m.group(2)), m.group(3)
        if len(yr) == 2:
            yr = ("19" if int(yr) > 30 else "20") + yr
        return f"{day:02d}/{mo:02d}/{yr}"
    m = re.match(r"^(\d{1,2})-(\w+?)\.?-?(\d{2,4})$", d)
    if m:
        day = int(m.group(1))
        mon_key = m.group(2).lower()[:3]
        yr = m.group(3)
        mon = MONTHS.get(mon_key, "??")
        if len(yr) == 2:
            yr = ("19" if int(yr) > 30 else "20") + yr
        return f"{day:02d}/{mon}/{yr}"
    m = re.match(r"^(\w+)-(\d{2,4})$", d)
    if m:
        mon_key = m.group(1).lower()[:3]
        yr = m.group(2)
        mon = MONTHS.get(mon_key, "??")
        if len(yr) == 2:
            yr = ("19" if int(yr) > 30 else "20") + yr
        return f"??/{mon}/{yr}"
    return d


# ─────────────────────────────────────────────────────────────────────────────
# FORMATEO DE NOMBRES
# ─────────────────────────────────────────────────────────────────────────────

def _format_single_name(name: str) -> str:
    name = name.strip()
    if not name:
        return name
    tokens = name.split()
    if len(tokens) == 1:
        return tokens[0].upper()
    surname = tokens[0].upper()
    given_parts = []
    for token in tokens[1:]:
        tc = token.strip()
        if tc.lower() in LOWER_PARTICLES:
            given_parts.append(tc.lower())
        elif len(tc) <= 2 and re.match(r"^[A-Za-z]\.?$", tc):
            given_parts.append(tc.upper())
        else:
            given_parts.append(tc.capitalize())
    return surname + " " + " ".join(given_parts)


def format_name_field(athlete_str: str, is_relay: bool) -> str:
    if not athlete_str or not athlete_str.strip():
        return athlete_str
    s = athlete_str.strip()
    if is_relay:
        s = re.sub(r"^[A-Z]{2,5}\s+(?=[A-Z])", "", s)
        s = re.sub(r"^-\s*", "", s)
        parts = re.split(r"\s*[-–—]\s*", s)
        result = [_format_single_name(p.strip()) for p in parts if p.strip()]
        return " - ".join(result)
    return _format_single_name(s)


# ─────────────────────────────────────────────────────────────────────────────
# INFERENCIA DE CATEGORÍA DESDE NOMBRE DE ARCHIVO
# ─────────────────────────────────────────────────────────────────────────────

def infer_metadata(filename: str) -> dict:
    """
    Infiere pool, categoría, is_relay e is_club desde el nombre del archivo.
    Acepta nombres con o sin extensión, con tildes o sin ellas.
    """
    fn = filename.lower().replace("é", "e").replace(".pdf", "")

    pool = "Pileta Corta (SC)" if "corta" in fn else "Pileta Larga (LC)"

    if "absolutos" in fn or "mayores" in fn:
        cat = "Absolutos"
    elif "masters" in fn:
        cat = "Masters"
    elif "menores" in fn:
        cat = "Menores"
    elif "cadetes" in fn:
        cat = "Cadetes"
    elif "juveniles" in fn or "juveni" in fn:
        cat = "Juveniles"
    elif "juniors" in fn:
        cat = "Juniors"
    else:
        cat = "Desconocido"

    is_relay = "relevo" in fn
    is_club  = "club"   in fn

    return {"pool": pool, "category": cat, "is_relay": is_relay, "is_club": is_club}


# ─────────────────────────────────────────────────────────────────────────────
# PARSEO DE TEXTO → REGISTROS
# ─────────────────────────────────────────────────────────────────────────────

def _split_event(event: str) -> tuple:
    parts = event.split()
    dist = parts[0] if parts else ""
    style_raw = " ".join(parts[1:])
    return dist, STYLES_MAP.get(style_raw, style_raw)


def _extract_club_masters(text: str) -> tuple:
    tokens = text.split()
    skip = {"LA", "EL", "DE", "DEL", "LOS", "LAS", "MAR", "SAN", "BUENOS"}
    for i in range(len(tokens) - 1, -1, -1):
        t = tokens[i]
        if re.match(r"^[A-Z]{2,6}$", t) and t not in skip:
            return t, " ".join(tokens[:i]).strip()
    return "", text


def _parse_masters_relay(text: str, pool: str, source: str) -> list:
    records = []
    for line in text.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        line = line.strip()
        if not line:
            continue
        if any(x in line for x in ["GRUPO", "TIEMPO", "NADADOR", "Licensed", "HY-TEK"]):
            continue
        m = re.match(r"^(\w[\w\-]*)\s+([\d:\.]+)\s+(.+)$", line)
        if not m:
            continue
        group, time_raw, rest = m.group(1), m.group(2), m.group(3)
        date_m   = re.search(r"(\d{1,2}/\d{1,2}/\d{2,4}|\w+-\d{2,4})$", rest)
        date_raw = date_m.group(1) if date_m else ""
        ath_raw  = rest[: date_m.start()].strip() if date_m else rest
        club, ath_clean = _extract_club_masters(ath_raw)
        records.append({
            "Categoría":        "Masters",
            "Pileta":           pool,
            "Grupo de Edad":    group,
            "Distancia":        "",
            "Estilo":           "Relevo (Masters)",
            "Tiempo":           standardize_time(time_raw),
            "Empate":           "",
            "Fecha":            standardize_date(date_raw),
            "Club":             club,
            "Atleta/s":         format_name_field(ath_clean, is_relay=True),
            "Archivo Fuente":   source,
        })
    return records


def _parse_hytek(text: str, pool: str, category: str, is_club: bool, source: str) -> list:
    records = []
    current_gender    = None
    current_age_group = None

    for line in text.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        line = line.strip()
        if not line:
            continue
        if "LC Meters-Women" in line or "SC Meters-Women" in line:
            current_gender = "Femenino"; current_age_group = None; continue
        elif "LC Meters-Men" in line or "SC Meters-Men" in line:
            current_gender = "Masculino"; current_age_group = None; continue
        elif "LC Meters-Mixed" in line or "SC Meters-Mixed" in line:
            current_gender = "Mixto"; current_age_group = None; continue
        if any(x in line for x in ["Licensed To:", "HY-TEK's", "RECORDS", "Page "]):
            continue

        age_m = re.match(r"^(\d{1,2}-\d{1,2})\s+", line)
        if age_m:
            current_age_group = age_m.group(1)
            line = line[age_m.end():]

        m = re.match(
            r"^(\d+\s+(?:Free Relay|Medley Relay|Free|Back|Breast|Fly|IM))\s+"
            r"([\d:]+[,\.]?\d*)\s*(\*?)\s+"
            r"(\d{1,2}-\w+[\.-]+\d{2,4})\s+"
            r"(.*)$",
            line, re.IGNORECASE,
        )
        if not m:
            continue

        event    = m.group(1).strip()
        time_raw = m.group(2).replace(",", ".")
        tied     = "*" if m.group(3) else ""
        date_raw = m.group(4)
        rest     = m.group(5).strip()

        parts   = rest.split(None, 1)
        club    = parts[0] if parts else ""
        ath_raw = parts[1].strip() if len(parts) > 1 else ""

        dist, style   = _split_event(event)
        is_relay_event = "Relay" in event
        ath_clean     = format_name_field(ath_raw, is_relay=is_relay_event)

        records.append({
            "Categoría":     category,
            "Pileta":        pool,
            "Grupo de Edad": current_age_group or "General",
            "Distancia":     dist,
            "Estilo":        style,
            "Tiempo":        standardize_time(time_raw),
            "Empate":        tied,
            "Fecha":         standardize_date(date_raw),
            "Club":          club,
            "Atleta/s":      ath_clean,
            "Archivo Fuente": source,
        })
    return records


# ─────────────────────────────────────────────────────────────────────────────
# API PÚBLICA: PROCESAR UN ARCHIVO
# ─────────────────────────────────────────────────────────────────────────────

def process_file(filename: str, file_bytes: bytes) -> list:
    """
    Procesa un único archivo CADA (ZIP disfrazado de PDF) recibido como bytes.

    Args:
        filename:   Nombre original del archivo (usado para inferir categoría).
        file_bytes: Contenido binario del archivo.

    Returns:
        Lista de dicts con los registros parseados.

    Raises:
        ValueError: Si el archivo no es un ZIP válido o no contiene .txt.
    """
    meta = infer_metadata(filename)

    try:
        with zipfile.ZipFile(io.BytesIO(file_bytes)) as zf:
            txt_names = sorted(n for n in zf.namelist() if n.endswith(".txt"))
            if not txt_names:
                raise ValueError(f"El archivo '{filename}' no contiene archivos .txt internos.")
            all_text = "".join(zf.read(n).decode("utf-8") + "\n" for n in txt_names)
    except zipfile.BadZipFile:
        raise ValueError(
            f"'{filename}' no es un archivo ZIP válido. "
            "Los archivos de la CADA deben ser los descargados directamente de HY-TEK."
        )

    fn_lower = filename.lower().replace("é", "e")
    is_masters_relay = "masters" in fn_lower and "relevo" in fn_lower

    if is_masters_relay:
        return _parse_masters_relay(all_text, meta["pool"], filename)
    else:
        return _parse_hytek(all_text, meta["pool"], meta["category"], meta["is_club"], filename)


# ─────────────────────────────────────────────────────────────────────────────
# CONSTRUCCIÓN DEL EXCEL (en memoria)
# ─────────────────────────────────────────────────────────────────────────────

def _build_data_sheet(ws, data: list, title: str, subtitle: str):
    ws.sheet_view.showGridLines = False
    last_col = get_column_letter(len(COLUMNS))

    ws.merge_cells(f"A1:{last_col}1")
    ws["A1"] = title
    ws["A1"].font      = Font(name="Arial", bold=True, color="FFFFFF", size=14)
    ws["A1"].fill      = _fill(NAVY)
    ws["A1"].alignment = _align("center")
    ws.row_dimensions[1].height = 30

    ws.merge_cells(f"A2:{last_col}2")
    ws["A2"] = subtitle
    ws["A2"].font      = Font(name="Arial", italic=True, color="444444", size=8)
    ws["A2"].fill      = _fill("E8F0FA")
    ws["A2"].alignment = _align("center")
    ws.row_dimensions[2].height = 14

    for grp in range(1, 5):
        cols_in_grp = [i + 1 for i, c in enumerate(COLUMNS) if c[3] == grp]
        if cols_in_grp:
            s, e = cols_in_grp[0], cols_in_grp[-1]
            ws.merge_cells(start_row=3, start_column=s, end_row=3, end_column=e)
            cell = ws.cell(row=3, column=s, value=GRP_LABELS[grp])
            cell.font      = Font(name="Arial", bold=True, color="FFFFFF", size=9)
            cell.fill      = _fill(GRP_COLORS[grp]["hdr"])
            cell.alignment = _align("center")
            cell.border    = _border("FFFFFF")
    ws.row_dimensions[3].height = 18

    for ci, (hdr, key, width, grp, aln) in enumerate(COLUMNS, 1):
        cell = ws.cell(row=4, column=ci, value=hdr)
        cell.font      = Font(name="Arial", bold=True, color="FFFFFF", size=9)
        cell.fill      = _fill(GRP_COLORS[grp]["hdr"])
        cell.alignment = _align("center")
        cell.border    = _border("FFFFFF")
        ws.column_dimensions[get_column_letter(ci)].width = width
    ws.row_dimensions[4].height = 24

    for i, rec in enumerate(data):
        row     = i + 5
        is_even = (i % 2 == 0)
        for ci, (hdr, key, width, grp, aln) in enumerate(COLUMNS, 1):
            val  = rec.get(key, "")
            cell = ws.cell(row=row, column=ci, value=val)
            cell.font      = _font(size=9)
            cell.fill      = _fill(GRP_COLORS[grp]["l"] if is_even else GRP_COLORS[grp]["a"])
            cell.border    = _border()
            cell.alignment = _align("center") if aln == "c" else _align("left")
        ws.row_dimensions[row].height = 15

    ws.auto_filter.ref = f"A4:{last_col}{4 + len(data)}"
    ws.freeze_panes    = "A5"


def _build_resumen_sheet(ws, main_records: list):
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:C1")
    ws["A1"] = "📊  RESUMEN DE RÉCORDS"
    ws["A1"].font      = Font(name="Arial", bold=True, color="FFFFFF", size=12)
    ws["A1"].fill      = _fill(NAVY)
    ws["A1"].alignment = _align("center")
    ws.row_dimensions[1].height = 26

    for hdr, ci in [("Categoría", 1), ("Pileta", 2), ("Cantidad", 3)]:
        cell = ws.cell(row=3, column=ci, value=hdr)
        cell.font      = _font(bold=True, color="FFFFFF")
        cell.fill      = _fill("003087")
        cell.alignment = _align("center")
        cell.border    = _border()
    ws.row_dimensions[3].height = 20

    combo = Counter((r["Categoría"], r["Pileta"]) for r in main_records)
    rows  = []
    for cat in ["Absolutos", "Juniors", "Juveniles", "Cadetes", "Menores"]:
        for pool in ["Pileta Larga (LC)", "Pileta Corta (SC)"]:
            cnt = combo.get((cat, pool), 0)
            if cnt:
                rows.append((cat, pool, cnt))

    for i, (cat, pool, cnt) in enumerate(rows, 1):
        bg = "EEF4FB" if i % 2 == 0 else "FFFFFF"
        for ci, val in enumerate([cat, pool, cnt], 1):
            cell = ws.cell(row=3 + i, column=ci, value=val)
            cell.font      = _font(size=9)
            cell.fill      = _fill(bg)
            cell.border    = _border()
            cell.alignment = _align("center" if ci == 3 else "left")

    tr = 3 + len(rows) + 1
    ws.merge_cells(start_row=tr, start_column=1, end_row=tr, end_column=2)
    for ci, val in [(1, "TOTAL (sin Masters)"), (3, f"=SUM(C4:C{tr - 1})")]:
        cell = ws.cell(row=tr, column=ci, value=val)
        cell.font      = _font(bold=True, color="FFFFFF")
        cell.fill      = _fill("003087")
        cell.border    = _border()
        cell.alignment = _align("center")

    for col, w in [("A", 16), ("B", 20), ("C", 14)]:
        ws.column_dimensions[col].width = w


def _build_info_sheet(ws, total: int):
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:B1")
    ws["A1"] = "ℹ️  INFORMACIÓN Y GUÍA DE ACTUALIZACIÓN"
    ws["A1"].font      = Font(name="Arial", bold=True, color="FFFFFF", size=12)
    ws["A1"].fill      = _fill(NAVY)
    ws["A1"].alignment = _align("center")
    ws.row_dimensions[1].height = 26

    sections = {
        "ESTRUCTURA DEL ARCHIVO", "FUENTE", "FORMATOS ESTÁNDAR",
        "ORDEN DE LOS DATOS", "CÓMO AGREGAR NUEVOS RÉCORDS",
    }
    info = [
        ("", ""),
        ("ESTRUCTURA DEL ARCHIVO", ""),
        ("Récords Principales:", "Categorías del circuito oficial: Absolutos · Juniors · Juveniles · Cadetes · Menores"),
        ("Masters:", "Categoría separada. No forma parte del circuito oficial competitivo."),
        ("", ""),
        ("FUENTE", ""),
        ("Organismo:", "Confederación Argentina de Deportes Acuáticos (CADA)"),
        ("Sistema:", "HY-TEK TEAM MANAGER 8.0"),
        ("Total de registros:", str(total)),
        ("", ""),
        ("FORMATOS ESTÁNDAR", ""),
        ("Tiempo:", "MM:SS.cc   (ej: 01:02.34)"),
        ("Fecha:", 'DD/MM/AAAA. "??" en el día = fuente solo registra mes/año.'),
        ("Atleta/s:", "APELLIDO Nombre. En relevos: APELLIDO1 - APELLIDO2 - APELLIDO3 - APELLIDO4"),
        ("", ""),
        ("ORDEN DE LOS DATOS", ""),
        ("Categorías:", "Absolutos → Juniors → Juveniles → Cadetes → Menores"),
        ("Estilos:", "Libre → Espalda → Pecho → Mariposa → Combinado → Relevo Libre → Relevo Combinado"),
        ("Distancias:", "Ascendente dentro de cada estilo"),
        ("", ""),
        ("CÓMO AGREGAR NUEVOS RÉCORDS", ""),
        ("1.", "Descargá los nuevos archivos de récords desde el sistema HY-TEK de la CADA."),
        ("2.", "Subílos a través de la interfaz web de la aplicación."),
        ("3.", "Descargá el nuevo Excel generado automáticamente."),
    ]
    for i, (k, v) in enumerate(info, 2):
        ck = ws.cell(row=i, column=1, value=k)
        cv = ws.cell(row=i, column=2, value=v)
        if k in sections:
            ck.font = Font(name="Arial", bold=True, size=9, color=NAVY)
        else:
            ck.font = _font(bold=True, size=9)
            cv.font = _font(size=9)

    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 85


def generate_excel_bytes(all_records: list) -> bytes:
    """
    Toma una lista de registros parseados y devuelve el Excel como bytes.
    Esta función es el punto de entrada para el servidor web.
    """
    def sort_main(r):
        cat   = CAT_ORDER.get(r.get("Categoría", ""), 99)
        style = STYLE_ORDER.get(r.get("Estilo", ""), 99)
        try:
            dist = int(r.get("Distancia", "0"))
        except (ValueError, TypeError):
            dist = 0
        pool = 0 if "Larga" in r.get("Pileta", "") else 1
        return (cat, pool, style, dist, r.get("Grupo de Edad", ""))

    def sort_masters(r):
        style = STYLE_ORDER.get(r.get("Estilo", ""), 99)
        try:
            dist = int(r.get("Distancia", "0"))
        except (ValueError, TypeError):
            dist = 0
        pool = 0 if "Larga" in r.get("Pileta", "") else 1
        return (pool, style, dist, r.get("Grupo de Edad", ""))

    main_recs    = sorted([r for r in all_records if r["Categoría"] != "Masters"], key=sort_main)
    masters_recs = sorted([r for r in all_records if r["Categoría"] == "Masters"],  key=sort_masters)

    wb = openpyxl.Workbook()

    ws1 = wb.active
    ws1.title = "Récords Principales"
    _build_data_sheet(
        ws1, main_recs,
        "🏊  RÉCORDS NACIONALES DE NATACIÓN ARGENTINA",
        "Fuente: Confederación Argentina de Deportes Acuáticos (CADA) – HY-TEK TEAM MANAGER 8.0"
        "  |  Categorías: Absolutos · Juniors · Juveniles · Cadetes · Menores",
    )

    ws2 = wb.create_sheet("Masters")
    _build_data_sheet(
        ws2, masters_recs,
        "🏊  RÉCORDS MASTERS – NATACIÓN ARGENTINA",
        "Fuente: Confederación Argentina de Deportes Acuáticos (CADA) – HY-TEK TEAM MANAGER 8.0"
        "  |  Nota: Categoría no incluida en el circuito oficial competitivo",
    )

    ws3 = wb.create_sheet("Resumen")
    _build_resumen_sheet(ws3, main_recs)

    ws4 = wb.create_sheet("Info")
    _build_info_sheet(ws4, len(all_records))

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()

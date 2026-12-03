import os
import re
import io
import csv
import shutil
import tempfile
import subprocess
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from copy import copy
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP
import openpyxl
from openpyxl.styles import Alignment, Font

from db import get_connection, BASE_DIR
from ingest import calcular_puntaje_asistencia

TEMPLATE_PRIMARY = os.path.join(BASE_DIR, 'templates', 'plantilla_itse.xlsx')
TEMPLATE_FALLBACK = os.path.join(os.path.dirname(BASE_DIR), 'plantilla_base.xlsx')

COL_ASIST = ['D', 'E', 'F', 'G', 'H', 'I', 'J', 'K']  # Estricto: 8 columnas de asistencia en formato ISO

MESES_MAP = {
    'ENE': 'ENERO', 'ENERO': 'ENERO', '01': 'ENERO', '1': 'ENERO',
    'FEB': 'FEBRERO', 'FEBRERO': 'FEBRERO', '02': 'FEBRERO', '2': 'FEBRERO',
    'MAR': 'MARZO', 'MARZO': 'MARZO', '03': 'MARZO', '3': 'MARZO',
    'ABR': 'ABRIL', 'ABRIL': 'ABRIL', '04': 'ABRIL', '4': 'ABRIL',
    'MAY': 'MAYO', 'MAYO': 'MAYO', '05': 'MAYO', '5': 'MAYO',
    'JUN': 'JUNIO', 'JUNIO': 'JUNIO', '06': 'JUNIO', '6': 'JUNIO',
    'JUL': 'JULIO', 'JULIO': 'JULIO', '07': 'JULIO', '7': 'JULIO',
    'AGO': 'AGOSTO', 'AGOSTO': 'AGOSTO', '08': 'AGOSTO', '8': 'AGOSTO',
    'SEP': 'SEPTIEMBRE', 'SEPT': 'SEPTIEMBRE', 'SEPTIEMBRE': 'SEPTIEMBRE', '09': 'SEPTIEMBRE', '9': 'SEPTIEMBRE',
    'OCT': 'OCTUBRE', 'OCTUBRE': 'OCTUBRE', '10': 'OCTUBRE',
    'NOV': 'NOVIEMBRE', 'NOVIEMBRE': 'NOVIEMBRE', '11': 'NOVIEMBRE',
    'DIC': 'DICIEMBRE', 'DICIEMBRE': 'DICIEMBRE', '12': 'DICIEMBRE',
}

ESTADO_A_SIMBOLO = {
    'P': '·',
    'F': '/',
    'R': 'R',
    'J': 'J',
}


def _round_half_up_int(val):
    return int(Decimal(str(round(float(val or 0.0), 2))).quantize(Decimal('1'), rounding=ROUND_HALF_UP))


def _parse_etiqueta_sesion(etiqueta):
    """
    Convierte una etiqueta de sesión (ej. '24 AGO', '1 SEP', '07/09', '2026-08-24', 'Sesión 1')
    en (mes_completo_mayus, dia_valor).
    """
    txt = (etiqueta or '').strip()
    if not txt:
        return ('', '')

    # Formato '24 AGO' o '24 AGOSTO' o '24-AGO'
    m1 = re.match(r'^(\d{1,2})\s*[-/\s]\s*([A-Za-zÁÉÍÓÚáéíóú]+)$', txt)
    if m1:
        dia = int(m1.group(1))
        mes_key = m1.group(2).upper()
        mes_full = MESES_MAP.get(mes_key, MESES_MAP.get(mes_key[:3], mes_key))
        return (mes_full, dia)

    # Formato 'AGO 24'
    m2 = re.match(r'^([A-Za-zÁÉÍÓÚáéíóú]+)\s*[-/\s]\s*(\d{1,2})$', txt)
    if m2:
        mes_key = m2.group(1).upper()
        dia = int(m2.group(2))
        mes_full = MESES_MAP.get(mes_key, MESES_MAP.get(mes_key[:3], mes_key))
        return (mes_full, dia)

    # Formato '24/08' o '24-08' (dia/mes)
    m3 = re.match(r'^(\d{1,2})\s*[-/]\s*(\d{1,2})(?:\s*[-/]\s*\d{2,4})?$', txt)
    if m3:
        dia = int(m3.group(1))
        mes_num = str(int(m3.group(2)))
        return (MESES_MAP.get(mes_num, ''), dia)

    # Formato ISO '2026-08-24'
    m4 = re.match(r'^\d{4}-(\d{1,2})-(\d{1,2})$', txt)
    if m4:
        mes_num = str(int(m4.group(1)))
        dia = int(m4.group(2))
        return (MESES_MAP.get(mes_num, ''), dia)

    # Si es solo un número de día
    if txt.isdigit():
        return ('', int(txt))

    # Cualquier otro texto libre (ej. 'S1', 'Sesión 1')
    return ('', txt[:6])


MES_NUMERO = {
    'ENERO': 1, 'FEBRERO': 2, 'MARZO': 3, 'ABRIL': 4,
    'MAYO': 5, 'JUNIO': 6, 'JULIO': 7, 'AGOSTO': 8,
    'SEPTIEMBRE': 9, 'OCTUBRE': 10, 'NOVIEMBRE': 11, 'DICIEMBRE': 12,
}


def _resolver_anio_mes(mes_full, periodo):
    years = [int(y) for y in re.findall(r'\b(20\d{2})\b', periodo or '')]
    if len(years) >= 2:
        m_num = MES_NUMERO.get(mes_full, 8)
        # Periodo típico "Agosto 2026 - Enero 2027": Ago-Dic = primer año, Ene-Jul = segundo año
        return years[0] if m_num >= 8 else years[1]
    if len(years) == 1:
        return years[0]
    return datetime.now().year


def _formatear_fecha_larga(mes_full, dia_val, periodo):
    if not mes_full or not isinstance(dia_val, int):
        return ''
    anio = _resolver_anio_mes(mes_full, periodo)
    return f"{dia_val:02d}-{mes_full.lower()}-{anio}"


def _formatear_fecha_corta(mes_full, dia_val, periodo):
    if not mes_full or not isinstance(dia_val, int):
        return ''
    anio = _resolver_anio_mes(mes_full, periodo)
    mes_abrev = mes_full[:3].lower()
    return f"{dia_val:02d}-{mes_abrev}-{str(anio)[-2:]}"


def sugerir_fechas_desde_sesiones(sesiones, periodo=''):
    """
    Deriva automáticamente:
      - fecha_inicio: primera sesión (ej. '24-agosto-2026')
      - fecha_fin: última sesión (ej. '07-septiembre-2026')
      - fecha_entrega: fecha corta de la última sesión (ej. '07-sep-26')
    """
    if not sesiones:
        return {'fecha_inicio': '', 'fecha_fin': '', 'fecha_entrega': ''}

    etiquetas = [s['etiqueta'] if isinstance(s, dict) else str(s) for s in sesiones]
    parsed = [_parse_etiqueta_sesion(e) for e in etiquetas]
    validos = [(m, d) for (m, d) in parsed if m and isinstance(d, int)]
    if not validos:
        return {'fecha_inicio': '', 'fecha_fin': '', 'fecha_entrega': ''}

    mes_ini, dia_ini = validos[0]
    mes_fin, dia_fin = validos[-1]
    return {
        'fecha_inicio': _formatear_fecha_larga(mes_ini, dia_ini, periodo),
        'fecha_fin': _formatear_fecha_larga(mes_fin, dia_fin, periodo),
        'fecha_entrega': _formatear_fecha_corta(mes_fin, dia_fin, periodo),
    }


def _get_template_path(use_local_base=True):
    # Si existe plantilla_base.xlsx en la carpeta local del docente (con su firma), usarla para el docente principal
    if use_local_base and os.path.exists(TEMPLATE_FALLBACK):
        return TEMPLATE_FALLBACK
    if os.path.exists(TEMPLATE_PRIMARY):
        return TEMPLATE_PRIMARY
    if os.path.exists(TEMPLATE_FALLBACK):
        return TEMPLATE_FALLBACK
    raise FileNotFoundError(
        f"No se encontró la plantilla base ISO en {TEMPLATE_PRIMARY} ni en {TEMPLATE_FALLBACK}"
    )


def generar_excel_unidad(unidad_id,
                         fecha_inicio=None,
                         fecha_fin=None,
                         fecha_entrega=None,
                         sd_como_cero=False,
                         limitar_100=True,
                         output_path=None):
    """
    Genera una hoja de cálculo Excel (.xlsx) 100% fiel a plantilla_base.xlsx (ITSE ISO 9001/14001/45001)
    a partir de los datos almacenados en SQLite para una unidad temática.
    Jamas mueve encabezados (filas 1-5), pie de página (oddFooter), logos, fila 54 TOTAL ni firmas (filas 56-61).
    """
    conn = get_connection()
    cur = conn.cursor()

    # 1. Metadatos completos de unidad, curso, materia, grupo y docente
    cur.execute("""
        SELECT
            u.id, u.numero, u.nombre,
            COALESCE(u.asistencia_puntos, 0) as asistencia_puntos,
            COALESCE(u.asistencia_regla, 'proporcional') as asistencia_regla,
            COALESCE(u.fecha_inicio, '') as fecha_inicio,
            COALESCE(u.fecha_fin, '') as fecha_fin,
            COALESCE(u.fecha_entrega, '') as fecha_entrega,
            c.grupo_id,
            c.docente_id,
            COALESCE(c.periodo, g.periodo, '') as periodo,
            g.codigo as grupo_codigo,
            m.nombre as materia_nombre,
            d.nombre as docente_nombre
        FROM unidades u
        JOIN cursos c ON u.curso_id = c.id
        JOIN grupos g ON c.grupo_id = g.id
        JOIN materias m ON c.materia_id = m.id
        JOIN docentes d ON c.docente_id = d.id
        WHERE u.id = ?
    """, (unidad_id,))
    u = cur.fetchone()
    if not u:
        conn.close()
        raise ValueError(f"Unidad ID {unidad_id} no encontrada")

    # 2. Tareas de la unidad
    cur.execute("SELECT id, titulo, puntos_maximos FROM tareas WHERE unidad_id = ? ORDER BY id ASC", (unidad_id,))
    tareas = [dict(r) for r in cur.fetchall()]

    # 3. Sesiones de asistencia (máximo 8 columnas D..K en formato ISO)
    cur.execute(
        "SELECT id, etiqueta, fecha, orden FROM sesiones_asistencia WHERE unidad_id = ? ORDER BY orden ASC, id ASC",
        (unidad_id,)
    )
    sesiones_all = [dict(r) for r in cur.fetchall()]
    sesiones = sesiones_all[:len(COL_ASIST)]
    total_sesiones_calc = len(sesiones_all)

    # Resolver fechas: prioridad al valor enviado > guardado en BD > sugerido desde 1a y última sesión
    sug = sugerir_fechas_desde_sesiones(sesiones_all, u['periodo'])
    f_ini = (fecha_inicio if fecha_inicio is not None else u['fecha_inicio']).strip() or sug['fecha_inicio']
    f_fin = (fecha_fin if fecha_fin is not None else u['fecha_fin']).strip() or sug['fecha_fin']
    f_ent = (fecha_entrega if fecha_entrega is not None else u['fecha_entrega']).strip() or sug['fecha_entrega']

    if fecha_inicio is not None or fecha_fin is not None or fecha_entrega is not None:
        cur.execute(
            "UPDATE unidades SET fecha_inicio = ?, fecha_fin = ?, fecha_entrega = ? WHERE id = ?",
            (f_ini, f_fin, f_ent, unidad_id)
        )
        conn.commit()

    # 4. Alumnos del grupo ordenados por número de lista
    cur.execute("""
        SELECT e.id as estudiante_id, ge.numero_lista, e.matricula, e.nombre_completo
        FROM grupo_estudiantes ge
        JOIN estudiantes e ON ge.estudiante_id = e.id
        WHERE ge.grupo_id = ?
        ORDER BY ge.numero_lista ASC, e.nombre_completo ASC
    """, (u['grupo_id'],))
    alumnos = [dict(r) for r in cur.fetchall()]

    # 5. Entregas y asistencias en dos consultas limpias
    entregas_map = {}
    if tareas:
        t_ids = [t['id'] for t in tareas]
        ph = ','.join('?' for _ in t_ids)
        cur.execute(f"SELECT tarea_id, estudiante_id, calificacion FROM entregas WHERE tarea_id IN ({ph})", t_ids)
        for row in cur.fetchall():
            entregas_map[(row['tarea_id'], row['estudiante_id'])] = row['calificacion']

    asist_map = {}
    if sesiones_all:
        s_ids = [s['id'] for s in sesiones_all]
        ph = ','.join('?' for _ in s_ids)
        cur.execute(f"SELECT sesion_id, estudiante_id, estado FROM asistencias WHERE sesion_id IN ({ph})", s_ids)
        for row in cur.fetchall():
            asist_map[(row['sesion_id'], row['estudiante_id'])] = row['estado']

    conn.close()

    # 6. Cargar plantilla oficial preservando 100% de encabezados, logos, bordes y pie de página
    template_path = _get_template_path(use_local_base=(u['docente_id'] == 1))
    wb = openpyxl.load_workbook(template_path)
    ws = wb.active

    # Nombre de pestaña seguro para Excel (<= 31 caracteres, sin caracteres prohibidos)
    grupo_clean = re.sub(r'[\[\]\*\?\/\\:]', '', (u['grupo_codigo'] or 'GRUPO')).strip()
    ws.title = f"{grupo_clean[:24]}_U{u['numero']}"

    # 7. Metadatos (sin tocar etiquetas fijas A6:B9, D6, J6, D7:D9)
    ws['C6'] = u['materia_nombre']
    ws['F6'] = u['grupo_codigo']
    ws['L6'] = int(u['numero'])
    ws['C7'] = u['docente_nombre']
    ws['F8'] = u['periodo']

    if f_ini and f_fin:
        ws['C9'] = f"Del {f_ini} al {f_fin}"
    elif f_ini:
        ws['C9'] = f_ini
    else:
        ws['C9'] = ''

    ws['F9'] = f_ent

    # Firma del docente en fila 59 (nunca se mueve de C59)
    ws['C59'] = (u['docente_nombre'] or '').upper()

    # 8. Encabezados dinámicos de meses (Fila 12) y días (Fila 13) dentro de D12:K13
    ref_font_r12 = copy(ws['D12'].font) if ws['D12'].font else Font(name='Arial', size=9)
    ref_border_r12 = copy(ws['D12'].border)
    ref_font_r13 = copy(ws['D13'].font) if ws['D13'].font else Font(name='Arial', size=9)
    ref_border_r13 = copy(ws['D13'].border)
    center_align = Alignment(horizontal='center', vertical='center')

    # Descombinar únicamente celdas combinadas dentro de la fila 12 (columnas D..K)
    for m in list(ws.merged_cells.ranges):
        if m.min_row == 12 and m.max_row == 12 and m.min_col >= 4 and m.max_col <= 11:
            ws.unmerge_cells(str(m))

    # Limpiar D12:K13 restaurando borde y fuente uniforme
    for col_l in COL_ASIST:
        c12 = ws[f"{col_l}12"]
        c12.value = None
        c12.font = copy(ref_font_r12)
        c12.border = copy(ref_border_r12)
        c12.alignment = copy(center_align)

        c13 = ws[f"{col_l}13"]
        c13.value = None
        c13.font = copy(ref_font_r13)
        c13.border = copy(ref_border_r13)
        c13.alignment = copy(center_align)

    # Agrupar meses consecutivos y escribir días
    parsed_sessions = [_parse_etiqueta_sesion(s['etiqueta']) for s in sesiones]
    month_groups = []  # lista de [mes_full, [col_letters]]
    for idx, (mes_full, dia_val) in enumerate(parsed_sessions):
        col_l = COL_ASIST[idx]
        c13 = ws[f"{col_l}13"]
        c13.value = dia_val
        if isinstance(dia_val, str) and len(dia_val) > 3:
            c13.font = Font(name='Arial', size=7)
        else:
            c13.font = copy(ref_font_r13)
        c13.alignment = copy(center_align)

        if mes_full:
            if month_groups and month_groups[-1][0] == mes_full:
                month_groups[-1][1].append(col_l)
            else:
                month_groups.append([mes_full, [col_l]])
        else:
            month_groups.append(['', [col_l]])

    for mes_full, cols_mes in month_groups:
        if not mes_full:
            continue
        start_col = cols_mes[0]
        end_col = cols_mes[-1]
        if start_col != end_col:
            ws.merge_cells(f"{start_col}12:{end_col}12")
            display_mes = mes_full
        else:
            # En 1 sola columna angosta, abreviar meses largos para evitar recorte en impresión
            display_mes = mes_full[:3] if len(mes_full) > 5 else mes_full
        ws[f"{start_col}12"] = display_mes
        ws[f"{start_col}12"].font = copy(ref_font_r12)
        ws[f"{start_col}12"].alignment = copy(center_align)

    # L12 = 'TOTAL' y L13 = 1 (formato 0% -> '100%') nunca se cambian al número de unidad
    ws['L13'] = 1

    # 9. Limpiar valores previos en A14:L53 (sin borrar filas ni estilos!)
    for r in range(14, 54):
        for c in range(1, 13):
            ws.cell(r, c).value = None

    # 10. Poblar alumnos (máximo 40 filas: 14 a 53, para nunca mover Fila 54 TOTAL)
    asist_puntos = float(u['asistencia_puntos'] or 0.0)
    asist_regla = u['asistencia_regla'] or 'proporcional'

    for idx, al in enumerate(alumnos[:40]):
        r = 14 + idx
        est_id = al['estudiante_id']
        num_lista = al['numero_lista'] if al['numero_lista'] is not None else (idx + 1)
        mat_raw = str(al['matricula'] or '').strip()
        mat_val = int(mat_raw) if mat_raw.isdigit() else mat_raw

        ws.cell(r, 1).value = int(num_lista)
        ws.cell(r, 2).value = mat_val
        ws.cell(r, 3).value = (al['nombre_completo'] or '').upper()

        # Asistencias (D..K)
        for s_idx, ses in enumerate(sesiones):
            col_l = COL_ASIST[s_idx]
            st_code = asist_map.get((ses['id'], est_id), 'P')
            cell_att = ws[f"{col_l}{r}"]
            cell_att.value = ESTADO_A_SIMBOLO.get(st_code, '·')
            cell_att.alignment = copy(center_align)

        # Calcular suma total de la unidad (tareas + asistencia)
        suma = 0.0
        for t in tareas:
            val = entregas_map.get((t['id'], est_id))
            if val is not None:
                suma += float(val)

        estados_all = [asist_map.get((s['id'], est_id), 'P') for s in sesiones_all]
        asist_stats = calcular_puntaje_asistencia(estados_all, total_sesiones_calc, asist_puntos, asist_regla)
        if asist_puntos > 0 and total_sesiones_calc > 0:
            suma += asist_stats['puntos']

        nota_final = _round_half_up_int(suma)
        if sd_como_cero and total_sesiones_calc > 0 and asist_stats['alerta_80']:
            nota_final = 0
        if limitar_100 and nota_final > 100:
            nota_final = 100
        if nota_final < 0:
            nota_final = 0

        cell_total = ws[f"L{r}"]
        cell_total.value = nota_final
        cell_total.alignment = copy(center_align)

    # 11. Asegurar fórmula de suma en L54 intacta
    ws['L54'] = '=SUM(L14:L53)'

    # Nombre de archivo limpio sugerido
    safe_grupo = re.sub(r'[^A-Za-z0-9_\-]', '_', u['grupo_codigo'] or 'Grupo')
    suggested_name = f"Lista_Asistencia_Calificaciones_{safe_grupo}_Unidad_{u['numero']}.xlsx"

    if not output_path:
        tmp = tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False)
        output_path = tmp.name
        tmp.close()

    wb.save(output_path)

    return {
        'output_path': output_path,
        'filename': suggested_name,
        'total_alumnos': min(len(alumnos), 40),
        'alumnos_omitidos': max(0, len(alumnos) - 40),
        'sesiones_incluidas': len(sesiones),
        'sesiones_omitidas': max(0, len(sesiones_all) - len(COL_ASIST)),
    }


def convertir_xlsx_a_pdf(xlsx_path):
    """
    Convierte un archivo .xlsx generado a PDF usando LibreOffice en modo headless.
    Retorna la ruta del PDF generado o lanza RuntimeError si LibreOffice no está disponible.
    """
    lo_bin = shutil.which('libreoffice') or shutil.which('soffice')
    if not lo_bin:
        raise RuntimeError('LibreOffice no está instalado en este equipo para convertir a PDF.')

    out_dir = tempfile.mkdtemp(prefix='sg_pdf_')
    cmd = [lo_bin, '--headless', '--convert-to', 'pdf', '--outdir', out_dir, xlsx_path]
    res = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
    if res.returncode != 0:
        shutil.rmtree(out_dir, ignore_errors=True)
        raise RuntimeError(f"Error convirtiendo a PDF con LibreOffice: {res.stderr or res.stdout}")

    base_name = os.path.splitext(os.path.basename(xlsx_path))[0] + '.pdf'
    pdf_path = os.path.join(out_dir, base_name)
    if not os.path.isfile(pdf_path):
        shutil.rmtree(out_dir, ignore_errors=True)
        raise RuntimeError('No se generó el archivo PDF esperado.')

    return pdf_path, out_dir


def _format_num_csv(val):
    if val is None or val == '':
        return ''
    n = round(float(val), 2)
    return str(int(n)) if n.is_integer() else f"{n:.2f}".rstrip('0').rstrip('.')


def generar_csv_moodle(unidad_id,
                       tarea_id=None,
                       dominio_email='escarcega.tecnm.mx',
                       incluir_comentarios=True,
                       escalar_100=False,
                       incluir_total=False):
    """
    Genera un archivo CSV (UTF-8, separado por comas) listo para subir en:
    Moodle -> Calificaciones -> Importar -> Archivo CSV.
    Incluye Email (<matricula>@<dominio>) y Matricula para mapeo directo de estudiantes,
    más las columnas de calificación y comentarios (retroalimentación) por tarea.
    """
    conn = get_connection()
    cur = conn.cursor()

    cur.execute("""
        SELECT u.id, u.numero, u.nombre, c.grupo_id, g.codigo as grupo_codigo, m.nombre as materia_nombre,
               COALESCE(u.asistencia_puntos, 0) as asistencia_puntos,
               COALESCE(u.asistencia_regla, 'proporcional') as asistencia_regla
        FROM unidades u
        JOIN cursos c ON u.curso_id = c.id
        JOIN grupos g ON c.grupo_id = g.id
        JOIN materias m ON c.materia_id = m.id
        WHERE u.id = ?
    """, (unidad_id,))
    u = cur.fetchone()
    if not u:
        conn.close()
        raise ValueError(f"Unidad ID {unidad_id} no encontrada")

    if tarea_id:
        cur.execute(
            "SELECT id, titulo, puntos_maximos FROM tareas WHERE id = ? AND unidad_id = ?",
            (int(tarea_id), unidad_id)
        )
    else:
        cur.execute(
            "SELECT id, titulo, puntos_maximos FROM tareas WHERE unidad_id = ? ORDER BY id ASC",
            (unidad_id,)
        )
    tareas = [dict(r) for r in cur.fetchall()]
    if not tareas:
        conn.close()
        raise ValueError('No hay tareas en esta unidad para exportar a Moodle.')

    cur.execute("""
        SELECT e.id as estudiante_id, ge.numero_lista, e.matricula, e.nombre_completo
        FROM grupo_estudiantes ge
        JOIN estudiantes e ON ge.estudiante_id = e.id
        WHERE ge.grupo_id = ?
        ORDER BY ge.numero_lista ASC, e.nombre_completo ASC
    """, (u['grupo_id'],))
    alumnos = [dict(r) for r in cur.fetchall()]

    t_ids = [t['id'] for t in tareas]
    ph = ','.join('?' for _ in t_ids)
    cur.execute(f"""
        SELECT tarea_id, estudiante_id, calificacion, observaciones, estado
        FROM entregas
        WHERE tarea_id IN ({ph})
    """, t_ids)
    entregas_map = {(r['tarea_id'], r['estudiante_id']): dict(r) for r in cur.fetchall()}

    # Si se solicita incluir Total Unidad, cargar sesiones de asistencia también
    sesiones_ids = []
    asist_map = {}
    if incluir_total and not tarea_id:
        cur.execute("SELECT id FROM sesiones_asistencia WHERE unidad_id = ?", (unidad_id,))
        sesiones_ids = [r['id'] for r in cur.fetchall()]
        if sesiones_ids:
            ph_s = ','.join('?' for _ in sesiones_ids)
            cur.execute(f"SELECT sesion_id, estudiante_id, estado FROM asistencias WHERE sesion_id IN ({ph_s})", sesiones_ids)
            asist_map = {(r['sesion_id'], r['estudiante_id']): r['estado'] for r in cur.fetchall()}

    conn.close()

    dom = (dominio_email or '').strip().lstrip('@')

    # Construir encabezados
    headers = ['Email', 'Matricula', 'Nombre']
    for t in tareas:
        headers.append(t['titulo'])
        if incluir_comentarios:
            headers.append(f"Comentarios - {t['titulo']}")
    if incluir_total and not tarea_id:
        headers.append(f"Total Unidad {u['numero']}")

    buf = io.StringIO(newline='')
    writer = csv.writer(buf, delimiter=',', quoting=csv.QUOTE_MINIMAL)
    writer.writerow(headers)

    for al in alumnos:
        mat = str(al['matricula'] or '').strip()
        email = mat.lower() if '@' in mat else (f"{mat.lower()}@{dom.lower()}" if dom else mat.lower())
        row = [email, mat, al['nombre_completo']]

        suma_unidad = 0.0
        for t in tareas:
            ent = entregas_map.get((t['id'], al['estudiante_id']))
            calif = ent['calificacion'] if ent else None
            obs = (ent['observaciones'] or '').strip() if ent else ''

            if calif is not None:
                suma_unidad += float(calif)
                if escalar_100 and (t['puntos_maximos'] or 0) > 0:
                    calif_out = round((float(calif) / float(t['puntos_maximos'])) * 100.0, 2)
                else:
                    calif_out = float(calif)
                row.append(_format_num_csv(calif_out))
            else:
                row.append('')

            if incluir_comentarios:
                row.append(obs)

        if incluir_total and not tarea_id:
            if float(u['asistencia_puntos'] or 0) > 0 and sesiones_ids:
                estados = [asist_map.get((sid, al['estudiante_id']), 'P') for sid in sesiones_ids]
                st_a = calcular_puntaje_asistencia(estados, len(sesiones_ids), u['asistencia_puntos'], u['asistencia_regla'])
                suma_unidad += st_a['puntos']
            row.append(str(_round_half_up_int(suma_unidad)))

        writer.writerow(row)

    safe_grupo = re.sub(r'[^A-Za-z0-9_\-]', '_', u['grupo_codigo'] or 'Grupo')
    if tarea_id and len(tareas) == 1:
        safe_t = re.sub(r'[^A-Za-z0-9_\-]', '_', tareas[0]['titulo'])[:35]
        filename = f"Moodle_{safe_grupo}_U{u['numero']}_{safe_t}.csv"
    else:
        filename = f"Moodle_{safe_grupo}_Unidad_{u['numero']}.csv"

    return {
        'csv_bytes': buf.getvalue().encode('utf-8'),
        'filename': filename,
        'total_alumnos': len(alumnos),
        'total_tareas': len(tareas),
    }


def generar_csv_sitse(curso_id,
                      clave=None,
                      materia=None,
                      grupo=None,
                      total_unidades=None,
                      primera_oport='SI',
                      sd_como_cero=False,
                      limitar_100=True):
    """
    Genera un archivo CSV (UTF-8, coma, saltos CRLF de Windows, sin comillas innecesarias)
    100% compatible con el formato oficial de carga de calificaciones del sistema SITSE (TecNM/ITSE),
    equivalente al generado por convertidor_sitse_calificaciones:
      CLAVE,<CLAVE>
      MATERIA,<MATERIA>
      GRUPO,<GRUPO>
      Matricula,Nombre,Primera Oport,Unidad 1,Unidad 2,...,Unidad N
      <matricula>,<APELLIDOS NOMBRE>,SI,<u1>,<u2>,...,<uN>
    """
    conn = get_connection()
    cur = conn.cursor()

    cur.execute("""
        SELECT c.id, c.grupo_id, c.materia_id,
               COALESCE(c.periodo, g.periodo, '') as periodo,
               g.codigo as grupo_codigo,
               m.codigo as materia_codigo,
               m.nombre as materia_nombre
        FROM cursos c
        JOIN grupos g ON c.grupo_id = g.id
        JOIN materias m ON c.materia_id = m.id
        WHERE c.id = ?
    """, (curso_id,))
    curso = cur.fetchone()
    if not curso:
        conn.close()
        raise ValueError(f"Curso ID {curso_id} no encontrado")

    cur.execute("""
        SELECT id, numero, nombre,
               COALESCE(asistencia_puntos, 0) as asistencia_puntos,
               COALESCE(asistencia_regla, 'proporcional') as asistencia_regla
        FROM unidades
        WHERE curso_id = ?
        ORDER BY numero ASC, id ASC
    """, (curso_id,))
    unidades = [dict(r) for r in cur.fetchall()]

    cur.execute("""
        SELECT e.id as estudiante_id, ge.numero_lista, e.matricula, e.nombre_completo
        FROM grupo_estudiantes ge
        JOIN estudiantes e ON ge.estudiante_id = e.id
        WHERE ge.grupo_id = ?
        ORDER BY ge.numero_lista ASC, e.nombre_completo ASC
    """, (curso['grupo_id'],))
    alumnos = [dict(r) for r in cur.fetchall()]

    if not alumnos:
        conn.close()
        raise ValueError('No hay alumnos registrados en este grupo para exportar a SITSE.')

    u_ids = [u['id'] for u in unidades]
    tareas_por_u = {uid: [] for uid in u_ids}
    entregas_map = {}
    sesiones_por_u = {uid: [] for uid in u_ids}
    asist_map = {}

    if u_ids:
        ph_u = ','.join('?' for _ in u_ids)
        cur.execute(
            f"SELECT id, unidad_id, puntos_maximos FROM tareas WHERE unidad_id IN ({ph_u}) ORDER BY id ASC",
            u_ids
        )
        all_tareas = [dict(t) for t in cur.fetchall()]
        for t in all_tareas:
            tareas_por_u[t['unidad_id']].append(t)

        if all_tareas:
            t_ids = [t['id'] for t in all_tareas]
            ph_t = ','.join('?' for _ in t_ids)
            cur.execute(
                f"SELECT tarea_id, estudiante_id, calificacion FROM entregas WHERE tarea_id IN ({ph_t})",
                t_ids
            )
            for row in cur.fetchall():
                if row['calificacion'] is not None:
                    entregas_map[(row['tarea_id'], row['estudiante_id'])] = float(row['calificacion'])

        cur.execute(
            f"SELECT id, unidad_id FROM sesiones_asistencia WHERE unidad_id IN ({ph_u}) ORDER BY orden ASC, id ASC",
            u_ids
        )
        all_ses = [dict(s) for s in cur.fetchall()]
        for s in all_ses:
            sesiones_por_u[s['unidad_id']].append(s['id'])

        if all_ses:
            s_ids = [s['id'] for s in all_ses]
            ph_s = ','.join('?' for _ in s_ids)
            cur.execute(
                f"SELECT sesion_id, estudiante_id, estado FROM asistencias WHERE sesion_id IN ({ph_s})",
                s_ids
            )
            for row in cur.fetchall():
                asist_map[(row['sesion_id'], row['estudiante_id'])] = row['estado']

    conn.close()

    clave_out = (clave if clave is not None else (curso['materia_codigo'] or '')).strip().upper()
    materia_out = (materia if materia is not None else (curso['materia_nombre'] or '')).strip().upper()
    grupo_out = (grupo if grupo is not None else (curso['grupo_codigo'] or '')).strip().upper()

    if not clave_out:
        raise ValueError('Captura la CLAVE de la materia para el encabezado de SITSE (ej. SCC-1019).')
    if not materia_out:
        raise ValueError('Captura el nombre de la MATERIA para el encabezado de SITSE.')
    if not grupo_out:
        raise ValueError('Captura el GRUPO para el encabezado de SITSE.')

    prim_oport = 'NO' if str(primera_oport or 'SI').strip().upper() == 'NO' else 'SI'

    # Mapear unidades por su número oficial (Unidad 1..N)
    unidad_por_num = {}
    for u in unidades:
        num = int(u['numero'])
        if num not in unidad_por_num:
            unidad_por_num[num] = u

    max_num_bd = max(unidad_por_num.keys(), default=1)
    if total_unidades is not None and str(total_unidades).strip() != '':
        n_unidades = int(total_unidades)
        if n_unidades < 1 or n_unidades > 20:
            raise ValueError('El número de unidades para SITSE debe estar entre 1 y 20.')
    else:
        n_unidades = max_num_bd

    def _clean_field(txt):
        # Evita comas en campos de texto para mantener formato plano sin comillas (quoted: false)
        return re.sub(r'\s+', ' ', str(txt or '').replace(',', ' ')).strip()

    filas_salida = [
        ['CLAVE', _clean_field(clave_out)],
        ['MATERIA', _clean_field(materia_out)],
        ['GRUPO', _clean_field(grupo_out)],
        ['Matricula', 'Nombre', 'Primera Oport', *[f'Unidad {i}' for i in range(1, n_unidades + 1)]],
    ]

    for al in alumnos:
        est_id = al['estudiante_id']
        mat = _clean_field(al['matricula'])
        nombre = _clean_field(al['nombre_completo']).upper()
        fila = [mat, nombre, prim_oport]

        for u_num in range(1, n_unidades + 1):
            u = unidad_por_num.get(u_num)
            if not u:
                fila.append('0')
                continue

            uid = u['id']
            t_list = tareas_por_u[uid]
            s_list = sesiones_por_u[uid]
            asist_pts = float(u['asistencia_puntos'] or 0.0)
            asist_regla = u['asistencia_regla'] or 'proporcional'

            suma = 0.0
            for t in t_list:
                val = entregas_map.get((t['id'], est_id))
                if val is not None:
                    suma += val

            estados_al = [asist_map.get((sid, est_id), 'P') for sid in s_list]
            asist_stats = calcular_puntaje_asistencia(estados_al, len(s_list), asist_pts, asist_regla)
            if asist_pts > 0 and len(s_list) > 0:
                suma += asist_stats['puntos']

            nota_final = _round_half_up_int(suma)
            if sd_como_cero and len(s_list) > 0 and asist_stats['alerta_80']:
                nota_final = 0
            if limitar_100 and nota_final > 100:
                nota_final = 100
            if nota_final < 0:
                nota_final = 0

            fila.append(str(nota_final))

        filas_salida.append(fila)

    buf = io.StringIO(newline='')
    writer = csv.writer(buf, delimiter=',', lineterminator='\r\n', quoting=csv.QUOTE_MINIMAL)
    writer.writerows(filas_salida)

    safe_grupo = re.sub(r'[^A-Za-z0-9_\-]', '_', grupo_out)
    safe_clave = re.sub(r'[^A-Za-z0-9_\-]', '_', clave_out)
    filename = f"SITSE_Calificaciones_{safe_grupo}_{safe_clave}.csv"

    return {
        'csv_bytes': buf.getvalue().encode('utf-8'),
        'filename': filename,
        'total_alumnos': len(alumnos),
        'total_unidades': n_unidades,
    }


PARTICULAS_APELLIDO = {'DE', 'DEL', 'LA', 'LAS', 'LOS', 'SAN', 'SANTA', 'Y'}

MES_ABREV_ES = {
    1: 'ene', 2: 'feb', 3: 'mar', 4: 'abr', 5: 'may', 6: 'jun',
    7: 'jul', 8: 'ago', 9: 'sep', 10: 'oct', 11: 'nov', 12: 'dic',
}


def _separar_apellidos_nombre(nombre_completo):
    """
    Separa 'APELLIDO_PATERNO APELLIDO_MATERNO NOMBRE(S)' en (apellidos, nombre)
    respetando partículas compuestas en español (DE, DEL, DE LA, DE LOS, SAN, SANTA).
    """
    txt = ' '.join((nombre_completo or '').strip().upper().split())
    if not txt:
        return ('', '')
    tokens = txt.split(' ')
    if len(tokens) == 1:
        return ('', tokens[0])
    if len(tokens) == 2:
        return (tokens[0], tokens[1])

    apellidos_tokens = []
    idx = 0
    apellidos_contados = 0
    n = len(tokens)

    while idx < n and apellidos_contados < 2:
        # Dejar al menos 1 palabra para Nombre
        if idx >= n - 1:
            break
        # Consumir partículas iniciales del apellido (ej. 'DE', 'LA', 'DEL', 'SAN')
        while idx < n - 2 and tokens[idx] in PARTICULAS_APELLIDO:
            apellidos_tokens.append(tokens[idx])
            idx += 1
        apellidos_tokens.append(tokens[idx])
        idx += 1
        apellidos_contados += 1

    nombre_tokens = tokens[idx:]
    return (' '.join(apellidos_tokens).strip(), ' '.join(nombre_tokens).strip())


def _clave_alfabetica_es(texto):
    txt = (texto or '').strip().upper().replace('Ñ', 'N~')
    nfkd = unicodedata.normalize('NFKD', txt)
    return ''.join(ch for ch in nfkd if not unicodedata.combining(ch))


def _formatear_encabezado_sesion_moodle(etiqueta, fecha_raw, periodo, grupo_codigo):
    """
    Convierte una sesión de ScrollGrade al encabezado estilo export de Moodle Attendance:
    ej. '24 ago 2026 9.00 ISMA-5'
    """
    grp = (grupo_codigo or '').strip().upper()
    f_raw = (fecha_raw or '').strip()
    m_iso = re.match(r'^(\d{4})-(\d{1,2})-(\d{1,2})$', f_raw)
    if m_iso:
        y, m, d = int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))
        return f"{d} {MES_ABREV_ES.get(m, str(m))} {y} 9.00 {grp}".strip()

    mes_full, dia_val = _parse_etiqueta_sesion(etiqueta)
    if mes_full and isinstance(dia_val, int):
        m_num = MES_NUMERO.get(mes_full)
        if m_num:
            anio = _resolver_anio_mes(mes_full, periodo)
            return f"{dia_val} {MES_ABREV_ES.get(m_num, mes_full[:3].lower())} {anio} 9.00 {grp}".strip()

    clean_et = (etiqueta or 'Sesión').replace(',', ' ').strip()
    return f"{clean_et} {grp}".strip()


def generar_asistencia_sitse(curso_id,
                             materia=None,
                             grupo=None,
                             incluir_sesiones=True,
                             orden_alfabetico=True,
                             formato='xlsx'):
    """
    Genera el reporte global de asistencias de toda la materia en el formato del export
    de Moodle Attendance aceptado por SITSE (.xlsx o .csv):
      Fila 1: Curso, <MATERIA>
      Fila 2: Grupo, Todos los participantes
      Fila 3: (vacía)
      Fila 4: Nombre de usuario, Apellido(s), Nombre, Grupos, [sesiones...], Calificación, Porcentaje
      Filas 5+: <matricula>, <APELLIDOS>, <NOMBRE>, <GRUPO>, [P/A/E...], <pts / max>, <porcentaje>
    Mapeo de estados ScrollGrade -> Moodle Attendance:
      P -> P (2.0 pts, 100%)
      J -> P (2.0 pts, 100% — justificada no penaliza asistencia)
      R -> E (1.0 pt, 50% — igual que Excused/Retardo en Moodle)
      F -> A (0.0 pts, 0%)
    """
    conn = get_connection()
    cur = conn.cursor()

    cur.execute("""
        SELECT c.id, c.grupo_id,
               COALESCE(c.periodo, g.periodo, '') as periodo,
               g.codigo as grupo_codigo,
               m.codigo as materia_codigo,
               m.nombre as materia_nombre
        FROM cursos c
        JOIN grupos g ON c.grupo_id = g.id
        JOIN materias m ON c.materia_id = m.id
        WHERE c.id = ?
    """, (curso_id,))
    curso = cur.fetchone()
    if not curso:
        conn.close()
        raise ValueError(f"Curso ID {curso_id} no encontrado")

    cur.execute("""
        SELECT sa.id, sa.etiqueta, sa.fecha, sa.orden, u.numero as unidad_numero
        FROM sesiones_asistencia sa
        JOIN unidades u ON sa.unidad_id = u.id
        WHERE u.curso_id = ?
        ORDER BY u.numero ASC, sa.orden ASC, sa.id ASC
    """, (curso_id,))
    sesiones = [dict(r) for r in cur.fetchall()]
    if not sesiones:
        conn.close()
        raise ValueError('No hay sesiones de asistencia registradas en esta materia para exportar a SITSE.')

    cur.execute("""
        SELECT e.id as estudiante_id, ge.numero_lista, e.matricula, e.nombre_completo
        FROM grupo_estudiantes ge
        JOIN estudiantes e ON ge.estudiante_id = e.id
        WHERE ge.grupo_id = ?
        ORDER BY ge.numero_lista ASC, e.nombre_completo ASC
    """, (curso['grupo_id'],))
    alumnos = [dict(r) for r in cur.fetchall()]
    if not alumnos:
        conn.close()
        raise ValueError('No hay alumnos registrados en este grupo.')

    s_ids = [s['id'] for s in sesiones]
    ph_s = ','.join('?' for _ in s_ids)
    cur.execute(
        f"SELECT sesion_id, estudiante_id, estado FROM asistencias WHERE sesion_id IN ({ph_s})",
        s_ids
    )
    asist_map = {(r['sesion_id'], r['estudiante_id']): r['estado'] for r in cur.fetchall()}
    conn.close()

    if orden_alfabetico:
        alumnos.sort(key=lambda a: (_clave_alfabetica_es(a['nombre_completo']), a['matricula'] or ''))

    materia_out = (materia if materia is not None else (curso['materia_nombre'] or '')).strip().upper()
    grupo_out = (grupo if grupo is not None else (curso['grupo_codigo'] or '')).strip().upper()
    if not materia_out:
        raise ValueError('El nombre de la materia (Curso) es obligatorio.')
    if not grupo_out:
        raise ValueError('El código del grupo es obligatorio.')

    def _clean(txt):
        return re.sub(r'\s+', ' ', str(txt or '').replace(',', ' ')).strip()

    sesion_headers = [
        _formatear_encabezado_sesion_moodle(s['etiqueta'], s['fecha'], curso['periodo'], grupo_out)
        for s in sesiones
    ]

    if incluir_sesiones:
        header_row = ['Nombre de usuario', 'Apellido(s)', 'Nombre', 'Grupos', *sesion_headers, 'Calificación', 'Porcentaje']
    else:
        header_row = ['Nombre de usuario', 'Apellido(s)', 'Nombre', 'Grupos', 'Calificación', 'Porcentaje']

    ncols = len(header_row)
    pad = lambda row: row + [''] * max(0, ncols - len(row))

    filas_csv = [
        pad(['Curso', _clean(materia_out)]),
        pad(['Grupo', 'Todos los participantes']),
        pad([]),
        header_row,
    ]
    filas_xlsx = [
        ['Curso', _clean(materia_out)],
        ['Grupo', 'Todos los participantes'],
        [],
        header_row,
    ]

    total_ses = len(sesiones)
    max_pts = total_ses * 2.0

    # Mapeo exacto ScrollGrade -> Moodle Attendance (letra, puntos sobre 2)
    MAP_MOODLE = {
        'P': ('P', 2.0),
        'J': ('P', 2.0),
        'R': ('E', 1.0),
        'F': ('A', 0.0),
    }

    for al in alumnos:
        est_id = al['estudiante_id']
        mat = _clean(al['matricula'])
        apellidos, nombre = _separar_apellidos_nombre(al['nombre_completo'])
        apellidos = _clean(apellidos)
        nombre = _clean(nombre)

        pts_obtenidos = 0.0
        letras_ses = []
        for s in sesiones:
            st = asist_map.get((s['id'], est_id), 'P')
            letra, pts = MAP_MOODLE.get(st, ('P', 2.0))
            pts_obtenidos += pts
            letras_ses.append(letra)

        calif_str = f"{pts_obtenidos:.1f} / {max_pts:.1f}"
        pct_raw = (pts_obtenidos / max_pts) * 100.0 if max_pts > 0 else 100.0
        pct_num = int(round(pct_raw)) if abs(pct_raw - round(pct_raw)) < 1e-9 else round(pct_raw, 2)
        pct_str = str(pct_num)

        if incluir_sesiones:
            row_csv = [mat, apellidos, nombre, _clean(grupo_out), *letras_ses, calif_str, pct_str]
            row_xlsx = [mat, apellidos, nombre, _clean(grupo_out), *letras_ses, calif_str, pct_num]
        else:
            row_csv = [mat, apellidos, nombre, _clean(grupo_out), calif_str, pct_str]
            row_xlsx = [mat, apellidos, nombre, _clean(grupo_out), calif_str, pct_num]

        filas_csv.append(row_csv)
        filas_xlsx.append(row_xlsx)

    safe_grupo = re.sub(r'[^A-Za-z0-9_\-]', '_', grupo_out)
    safe_mat = re.sub(r'[^A-Za-z0-9_\-]', '_', materia_out)[:30]
    fmt = (formato or 'xlsx').lower().strip()

    buf_csv = io.StringIO(newline='')
    writer = csv.writer(buf_csv, delimiter=',', lineterminator='\r\n', quoting=csv.QUOTE_MINIMAL)
    writer.writerows(filas_csv)
    csv_bytes = buf_csv.getvalue().encode('utf-8')

    if fmt == 'csv':
        return {
            'file_bytes': csv_bytes,
            'csv_preview_lines': buf_csv.getvalue().splitlines()[:10],
            'total_lines': len(filas_csv),
            'mime_type': 'text/csv; charset=utf-8',
            'filename': f"SITSE_Asistencia_{safe_grupo}_{safe_mat}.csv",
            'total_alumnos': len(alumnos),
            'total_sesiones': total_ses,
        }

    # Generar .xlsx limpio con openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Asistencia'

    bold_font = Font(name='Arial', size=10, bold=True)
    reg_font = Font(name='Arial', size=10)
    center_align = Alignment(horizontal='center', vertical='center')

    for r_idx, row_vals in enumerate(filas_xlsx, start=1):
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.font = bold_font if r_idx in (1, 2, 4) else reg_font
            if r_idx >= 4 and c_idx >= 5:
                cell.alignment = center_align

    # Ajustar anchos básicos legibles
    ws.column_dimensions['A'].width = 18
    ws.column_dimensions['B'].width = 24
    ws.column_dimensions['C'].width = 24
    ws.column_dimensions['D'].width = 12
    for c_idx in range(5, ncols + 1):
        col_letter = openpyxl.utils.get_column_letter(c_idx)
        ws.column_dimensions[col_letter].width = 14 if c_idx >= ncols - 1 else 10

    out_xlsx = io.BytesIO()
    wb.save(out_xlsx)
    xlsx_bytes = _convertir_xlsx_inlinestr_a_sharedstrings(out_xlsx.getvalue())

    return {
        'file_bytes': xlsx_bytes,
        'csv_preview_lines': buf_csv.getvalue().splitlines()[:10],
        'total_lines': len(filas_csv),
        'mime_type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'filename': f"SITSE_Asistencia_{safe_grupo}_{safe_mat}.xlsx",
        'total_alumnos': len(alumnos),
        'total_sesiones': total_ses,
    }


def _convertir_xlsx_inlinestr_a_sharedstrings(xlsx_bytes):
    """
    Convierte las celdas t="inlineStr" generadas por openpyxl al formato estándar
    de Excel/Moodle con xl/sharedStrings.xml (t="s"><v>idx</v>), garantizando
    compatibilidad total con parsers PHP/SimpleXML antiguos como el de SITSE.
    """
    NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    NS_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
    NS_CT = 'http://schemas.openxmlformats.org/package/2006/content-types'
    SS_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings'
    SS_CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml'

    ET.register_namespace('', NS_MAIN)

    in_zf = zipfile.ZipFile(io.BytesIO(xlsx_bytes), 'r')
    strings_list = []
    strings_idx = {}

    def _add_shared(text):
        if text not in strings_idx:
            strings_idx[text] = len(strings_list)
            strings_list.append(text)
        return strings_idx[text]

    # 1. Transformar todas las hojas xl/worksheets/sheet*.xml
    modified_files = {}
    for name in in_zf.namelist():
        if name.startswith('xl/worksheets/sheet') and name.endswith('.xml'):
            root = ET.fromstring(in_zf.read(name))
            for c in root.findall(f'.//{{{NS_MAIN}}}c'):
                if c.get('t') == 'inlineStr':
                    is_el = c.find(f'{{{NS_MAIN}}}is')
                    txt = ''
                    if is_el is not None:
                        t_els = is_el.findall(f'.//{{{NS_MAIN}}}t')
                        txt = ''.join(el.text or '' for el in t_els)
                        c.remove(is_el)
                    idx = _add_shared(txt)
                    c.set('t', 's')
                    v_el = ET.SubElement(c, f'{{{NS_MAIN}}}v')
                    v_el.text = str(idx)
            modified_files[name] = ET.tostring(root, encoding='utf-8', xml_declaration=True)

    if not strings_list:
        in_zf.close()
        return xlsx_bytes

    # 2. Construir xl/sharedStrings.xml
    sst = ET.Element(f'{{{NS_MAIN}}}sst', {
        'count': str(len(strings_list)),
        'uniqueCount': str(len(strings_list)),
    })
    for txt in strings_list:
        si = ET.SubElement(sst, f'{{{NS_MAIN}}}si')
        t_el = ET.SubElement(si, f'{{{NS_MAIN}}}t')
        if txt != txt.strip():
            t_el.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        t_el.text = txt
    modified_files['xl/sharedStrings.xml'] = ET.tostring(sst, encoding='utf-8', xml_declaration=True)

    # 3. Registrar xl/sharedStrings.xml en [Content_Types].xml
    ET.register_namespace('', NS_CT)
    ct_root = ET.fromstring(in_zf.read('[Content_Types].xml'))
    has_ss_ct = any(el.get('PartName') == '/xl/sharedStrings.xml' for el in ct_root.findall(f'{{{NS_CT}}}Override'))
    if not has_ss_ct:
        ET.SubElement(ct_root, f'{{{NS_CT}}}Override', {
            'PartName': '/xl/sharedStrings.xml',
            'ContentType': SS_CT,
        })
    modified_files['[Content_Types].xml'] = ET.tostring(ct_root, encoding='utf-8', xml_declaration=True)

    # 4. Registrar relación en xl/_rels/workbook.xml.rels
    ET.register_namespace('', NS_REL)
    rels_path = 'xl/_rels/workbook.xml.rels'
    rels_root = ET.fromstring(in_zf.read(rels_path))
    rels = rels_root.findall(f'{{{NS_REL}}}Relationship')
    has_ss_rel = any(el.get('Type') == SS_REL_TYPE for el in rels)
    if not has_ss_rel:
        used_ids = {el.get('Id') for el in rels}
        n = len(rels) + 1
        while f'rId{n}' in used_ids:
            n += 1
        ET.SubElement(rels_root, f'{{{NS_REL}}}Relationship', {
            'Id': f'rId{n}',
            'Type': SS_REL_TYPE,
            'Target': 'sharedStrings.xml',
        })
    modified_files[rels_path] = ET.tostring(rels_root, encoding='utf-8', xml_declaration=True)

    # 5. Reempaquetar el .xlsx
    out_buf = io.BytesIO()
    with zipfile.ZipFile(out_buf, 'w', zipfile.ZIP_DEFLATED) as out_zf:
        for item in in_zf.infolist():
            if item.filename in modified_files:
                out_zf.writestr(item.filename, modified_files[item.filename])
            else:
                out_zf.writestr(item, in_zf.read(item.filename))
        if 'xl/sharedStrings.xml' not in in_zf.namelist():
            out_zf.writestr('xl/sharedStrings.xml', modified_files['xl/sharedStrings.xml'])

    in_zf.close()
    return out_buf.getvalue()

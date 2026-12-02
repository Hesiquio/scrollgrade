import os
import re
import io
import csv
import shutil
import tempfile
import subprocess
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


def _normalizar_hora_hhmm(val, default_val='08:00'):
    txt = (val or '').strip()
    m = re.match(r'^(\d{1,2}):(\d{2})$', txt)
    if not m:
        return default_val
    hh, mm = int(m.group(1)), int(m.group(2))
    if not (0 <= hh <= 23 and 0 <= mm <= 59):
        return default_val
    return f"{hh:02d}:{mm:02d}"


def _resolver_fecha_sesion_ymd(etiqueta, fecha_raw, periodo):
    """
    Resuelve (anio, mes, dia) para una sesión de asistencia usando su columna fecha
    (si es YYYY-MM-DD) o su etiqueta (ej. '24 AGO', '3 SEP', '24/08', '2026-08-24') + periodo.
    Retorna (anio, mes, dia) o None si la sesión no tiene una fecha reconocible.
    """
    f_raw = (fecha_raw or '').strip()
    m_iso = re.match(r'^(\d{4})-(\d{1,2})-(\d{1,2})$', f_raw)
    if m_iso:
        y, m, d = int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))
        try:
            datetime(y, m, d)
            return (y, m, d)
        except ValueError:
            pass

    txt = (etiqueta or '').strip()
    m_etiq_iso = re.match(r'^(\d{4})-(\d{1,2})-(\d{1,2})$', txt)
    if m_etiq_iso:
        y, m, d = int(m_etiq_iso.group(1)), int(m_etiq_iso.group(2)), int(m_etiq_iso.group(3))
        try:
            datetime(y, m, d)
            return (y, m, d)
        except ValueError:
            pass

    m_etiq_dmy = re.match(r'^(\d{1,2})\s*[-/]\s*(\d{1,2})\s*[-/]\s*(\d{2,4})$', txt)
    if m_etiq_dmy:
        d, m, y = int(m_etiq_dmy.group(1)), int(m_etiq_dmy.group(2)), int(m_etiq_dmy.group(3))
        if y < 100:
            y += 2000
        try:
            datetime(y, m, d)
            return (y, m, d)
        except ValueError:
            pass

    mes_full, dia_val = _parse_etiqueta_sesion(txt)
    if mes_full and isinstance(dia_val, int):
        mes_num = MES_NUMERO.get(mes_full)
        if mes_num:
            anio = _resolver_anio_mes(mes_full, periodo)
            try:
                datetime(anio, mes_num, dia_val)
                return (anio, mes_num, dia_val)
            except ValueError:
                return None
    return None


def generar_csv_sesiones_moodle(unidad_id,
                                hora_inicio='08:00',
                                hora_fin='10:00',
                                delimitador=';',
                                formato_fecha='YYYY-MM-DD',
                                incluir_calendario=True,
                                grupo_moodle='',
                                todas_unidades_curso=False):
    """
    Genera un archivo CSV (UTF-8) compatible con el plugin mod_attendance de Moodle:
    Asistencia (Attendance) -> Importar.
    Crea el calendario de sesiones (sessiondate, from, to, description, calendarevent[, groups])
    a partir de las fechas de sesiones ya registradas en ScrollGrade.
    """
    conn = get_connection()
    cur = conn.cursor()

    cur.execute("""
        SELECT u.id, u.curso_id, u.numero, u.nombre,
               COALESCE(c.periodo, g.periodo, '') as periodo,
               g.codigo as grupo_codigo,
               m.nombre as materia_nombre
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

    if todas_unidades_curso:
        cur.execute("""
            SELECT sa.id, sa.etiqueta, sa.fecha, sa.orden,
                   u.numero as unidad_numero, u.nombre as unidad_nombre
            FROM sesiones_asistencia sa
            JOIN unidades u ON sa.unidad_id = u.id
            WHERE u.curso_id = ?
            ORDER BY u.numero ASC, sa.orden ASC, sa.id ASC
        """, (u['curso_id'],))
    else:
        cur.execute("""
            SELECT sa.id, sa.etiqueta, sa.fecha, sa.orden,
                   u.numero as unidad_numero, u.nombre as unidad_nombre
            FROM sesiones_asistencia sa
            JOIN unidades u ON sa.unidad_id = u.id
            WHERE sa.unidad_id = ?
            ORDER BY sa.orden ASC, sa.id ASC
        """, (unidad_id,))

    sesiones = [dict(r) for r in cur.fetchall()]
    conn.close()

    if not sesiones:
        raise ValueError('No hay sesiones de asistencia registradas para exportar a Moodle.')

    delim = ';' if delimitador not in (';', ',') else delimitador
    h_ini = _normalizar_hora_hhmm(hora_inicio, '08:00')
    h_fin = _normalizar_hora_hhmm(hora_fin, '10:00')
    fmt = (formato_fecha or 'YYYY-MM-DD').upper().strip()
    if fmt not in ('YYYY-MM-DD', 'DD-MM-YYYY', 'MM/DD/YYYY'):
        fmt = 'YYYY-MM-DD'
    grp_clean = (grupo_moodle or '').strip()
    cal_flag = '1' if incluir_calendario else '0'

    headers = ['sessiondate', 'from', 'to', 'description', 'calendarevent']
    if grp_clean:
        headers.append('groups')

    rows_out = []
    omitidas = []
    conteo_por_unidad = {}

    for ses in sesiones:
        ymd = _resolver_fecha_sesion_ymd(ses['etiqueta'], ses['fecha'], u['periodo'])
        if not ymd:
            omitidas.append(ses['etiqueta'])
            continue
        anio, mes_num, dia_val = ymd
        if fmt == 'DD-MM-YYYY':
            fecha_str = f"{dia_val:02d}-{mes_num:02d}-{anio:04d}"
        elif fmt == 'MM/DD/YYYY':
            fecha_str = f"{mes_num:02d}/{dia_val:02d}/{anio:04d}"
        else:
            fecha_str = f"{anio:04d}-{mes_num:02d}-{dia_val:02d}"

        u_num = ses['unidad_numero']
        conteo_por_unidad[u_num] = conteo_por_unidad.get(u_num, 0) + 1
        u_label = (ses['unidad_nombre'] or f"Unidad {u_num}").strip()
        desc = f"{u_label} - Sesión {conteo_por_unidad[u_num]}"

        row = [fecha_str, h_ini, h_fin, desc, cal_flag]
        if grp_clean:
            row.append(grp_clean)
        rows_out.append(row)

    if not rows_out:
        raise ValueError(
            'Ninguna sesión tiene una fecha reconocible (ej. 24 AGO, 03 SEP o 2026-08-24) para generar el CSV de Moodle.'
        )

    buf = io.StringIO(newline='')
    writer = csv.writer(buf, delimiter=delim, quoting=csv.QUOTE_MINIMAL)
    writer.writerow(headers)
    writer.writerows(rows_out)

    safe_grupo = re.sub(r'[^A-Za-z0-9_\-]', '_', u['grupo_codigo'] or 'Grupo')
    if todas_unidades_curso:
        filename = f"Moodle_Sesiones_{safe_grupo}_Curso_Completo.csv"
    else:
        filename = f"Moodle_Sesiones_{safe_grupo}_Unidad_{u['numero']}.csv"

    return {
        'csv_bytes': buf.getvalue().encode('utf-8'),
        'filename': filename,
        'total_sesiones': len(rows_out),
        'sesiones_omitidas': len(omitidas),
    }

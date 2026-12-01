import os
import re
import glob
import shutil
import zipfile
import subprocess
import openpyxl
from db import get_connection, init_db

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
STORAGE_DIR = os.path.join(BASE_DIR, 'storage')
STATIC_DIR = os.path.join(BASE_DIR, 'static')
RENDERS_DIR = os.path.join(STATIC_DIR, 'renders')

os.makedirs(STORAGE_DIR, exist_ok=True)
os.makedirs(RENDERS_DIR, exist_ok=True)


def normalize_tokens(text):
    text = (text or '').upper()
    text = re.sub(r'[ÁÀÄÂ]', 'A', text)
    text = re.sub(r'[ÉÈËÊ]', 'E', text)
    text = re.sub(r'[ÍÌÏÎ]', 'I', text)
    text = re.sub(r'[ÓÒÖÔ]', 'O', text)
    text = re.sub(r'[ÚÙÜÛ]', 'U', text)
    text = re.sub(r'[Ñ]', 'N', text)
    return set(re.findall(r'\b[A-Z]{2,}\b', text))


def _upsert_estudiantes_a_grupo(cur, grupo_id, lista_estudiantes):
    """
    lista_estudiantes: list of tuples (numero_lista_or_none, matricula, nombre_completo)
    """
    cur.execute("SELECT COALESCE(MAX(numero_lista), 0) as max_num FROM grupo_estudiantes WHERE grupo_id = ?", (grupo_id,))
    next_num = cur.fetchone()['max_num'] + 1
    cargados = 0

    for num, mat, nom in lista_estudiantes:
        mat_str = str(mat).strip()
        nom_str = ' '.join(str(nom).strip().split())
        if not mat_str or not nom_str:
            continue

        num_int = None
        if num is not None and str(num).strip().isdigit():
            num_int = int(str(num).strip())
        else:
            # Conservar numero existente si ya estaba en el grupo
            cur.execute("""
                SELECT ge.numero_lista FROM grupo_estudiantes ge
                JOIN estudiantes e ON e.id = ge.estudiante_id
                WHERE ge.grupo_id = ? AND e.matricula = ?
            """, (grupo_id, mat_str))
            existing = cur.fetchone()
            if existing and existing['numero_lista']:
                num_int = existing['numero_lista']
            else:
                num_int = next_num
                next_num += 1

        cur.execute("""
            INSERT INTO estudiantes (matricula, nombre_completo)
            VALUES (?, ?)
            ON CONFLICT(matricula) DO UPDATE SET nombre_completo = excluded.nombre_completo
        """, (mat_str, nom_str))

        cur.execute("SELECT id FROM estudiantes WHERE matricula = ?", (mat_str,))
        est_id = cur.fetchone()['id']

        cur.execute("""
            INSERT INTO grupo_estudiantes (grupo_id, estudiante_id, numero_lista)
            VALUES (?, ?, ?)
            ON CONFLICT(grupo_id, estudiante_id) DO UPDATE SET numero_lista = excluded.numero_lista
        """, (grupo_id, est_id, num_int))
        cargados += 1

    return cargados


def importar_alumnos_excel_a_grupo(excel_path, grupo_id):
    """
    Lee una lista de alumnos desde un archivo .xlsx y los vincula a un grupo.
    Soporta automáticamente el formato oficial ITSE (filas 14+, cols A/B/C) y hojas genéricas con encabezados.
    """
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb.active

    # Detectar fila de encabezados o formato ITSE
    header_row = None
    col_num, col_mat, col_nom = 1, 2, 3

    for r in range(1, min(25, ws.max_row + 1)):
        row_texts = [str(ws.cell(r, c).value or '').strip().upper() for c in range(1, min(15, ws.max_column + 1))]
        mat_idx = None
        nom_idx = None
        num_idx = None
        for idx, txt in enumerate(row_texts, 1):
            if any(k in txt for k in ('MATRÍCULA', 'MATRICULA', 'NO. CONTROL', 'CONTROL', 'NOCONTROL')):
                mat_idx = idx
            elif any(k in txt for k in ('NOMBRE', 'ALUMN', 'ESTUDIANTE')):
                nom_idx = idx
            elif txt in ('NO.', 'NO', '#', 'NUM', 'N°'):
                num_idx = idx
        if mat_idx and nom_idx:
            header_row = r
            col_mat = mat_idx
            col_nom = nom_idx
            col_num = num_idx
            break

    start_row = (header_row + 1) if header_row else 1
    lista = []

    for r in range(start_row, ws.max_row + 1):
        mat = ws.cell(r, col_mat).value
        nom = ws.cell(r, col_nom).value
        num = ws.cell(r, col_num).value if col_num else None

        if not mat or not nom:
            continue

        mat_str = str(mat).strip()
        nom_str = str(nom).strip()

        # Ignorar filas de encabezado secundarias o totales
        upper_nom = nom_str.upper()
        upper_mat = mat_str.upper()
        if any(k in upper_mat for k in ('MATRICULA', 'MATRÍCULA', 'CONTROL', 'TOTAL', 'DOCENTE')):
            continue
        if any(k in upper_nom for k in ('NOMBRE DEL', 'TOTAL', 'DOCENTE', 'FIRMA')):
            continue
        if len(nom_str) < 3:
            continue

        # Si el excel trae números decimales como float (e.g. 250204031.0)
        if isinstance(mat, float) and mat.is_integer():
            mat_str = str(int(mat))
        if isinstance(num, float) and num.is_integer():
            num = int(num)

        lista.append((num, mat_str, nom_str))

    conn = get_connection()
    cur = conn.cursor()
    cargados = _upsert_estudiantes_a_grupo(cur, grupo_id, lista)
    conn.commit()
    conn.close()
    return cargados


def importar_alumnos_texto_a_grupo(texto, grupo_id):
    """
    Parsea líneas pegadas desde Excel/CSV/texto:
    Formatos aceptados por línea (separados por tab, coma o punto y coma):
      - numero, matricula, nombre
      - matricula, nombre
      - nombre (genera matrícula temporal si no hay dígitos)
    """
    lista = []
    auto_idx = 1
    for raw_line in (texto or '').splitlines():
        line = raw_line.strip()
        if not line:
            continue
        if '\t' in line:
            parts = [p.strip() for p in line.split('\t') if p.strip()]
        elif ';' in line:
            parts = [p.strip() for p in line.split(';') if p.strip()]
        elif ',' in line:
            parts = [p.strip() for p in line.split(',') if p.strip()]
        else:
            # Intentar separar matricula al inicio seguida de espacio y nombre
            m = re.match(r'^(\d+\s+)?([A-Za-z0-9\-]{5,})\s+(.+)$', line)
            if m:
                parts = [p.strip() for p in m.groups() if p and p.strip()]
            else:
                parts = [line]

        if len(parts) >= 3 and parts[0].isdigit():
            num, mat, nom = int(parts[0]), parts[1], ' '.join(parts[2:])
        elif len(parts) >= 2:
            num, mat, nom = None, parts[0], ' '.join(parts[1:])
        else:
            num, mat, nom = None, f'G{grupo_id}-{auto_idx:03d}', parts[0]
            auto_idx += 1

        if mat.upper() in ('MATRICULA', 'MATRÍCULA', 'CONTROL', 'NO. CONTROL'):
            continue
        lista.append((num, mat, nom))

    conn = get_connection()
    cur = conn.cursor()
    cargados = _upsert_estudiantes_a_grupo(cur, grupo_id, lista)
    conn.commit()
    conn.close()
    return cargados


def _safe_extract_zip(zip_path, target_dir):
    with zipfile.ZipFile(zip_path, 'r') as z:
        for member in z.infolist():
            member_path = os.path.realpath(os.path.join(target_dir, member.filename))
            if not member_path.startswith(os.path.realpath(target_dir)):
                continue
            z.extract(member, target_dir)


def _match_student(candidate_text, alumnos):
    # 1. Match exacto por matrícula en el texto
    for al in alumnos:
        mat = str(al['matricula']).strip()
        if len(mat) >= 5 and mat in candidate_text:
            return al, 1.0

    # 2. Match difuso por tokens de nombre
    f_tokens = normalize_tokens(candidate_text)
    if not f_tokens:
        return None, 0.0

    best_alumno = None
    best_score = 0.0
    for al in alumnos:
        e_tokens = normalize_tokens(al['nombre_completo'])
        if not e_tokens:
            continue
        common = f_tokens.intersection(e_tokens)
        if not common:
            continue
        # Usar denominador balanceado para tolerar palabras extras del nombre del archivo
        score_union = len(common) / max(len(f_tokens), len(e_tokens))
        score_student = len(common) / len(e_tokens)
        score = max(score_union, score_student * 0.92 if len(common) >= 2 else 0.0)
        if score > best_score:
            best_score = score
            best_alumno = al

    if best_alumno and best_score >= 0.5:
        return best_alumno, best_score
    return None, best_score


def procesar_zip_en_tarea(zip_path, tarea_id):
    """
    Extrae un archivo ZIP de entregas (Moodle, Classroom, Teams o carpetas/PDFs sueltos),
    empareja cada PDF con los estudiantes del grupo de la tarea y renderiza todas sus páginas a PNG.
    """
    conn = get_connection()
    cur = conn.cursor()

    cur.execute("""
        SELECT t.id, t.titulo, u.curso_id, c.grupo_id
        FROM tareas t
        JOIN unidades u ON t.unidad_id = u.id
        JOIN cursos c ON u.curso_id = c.id
        WHERE t.id = ?
    """, (tarea_id,))
    tarea = cur.fetchone()
    if not tarea:
        conn.close()
        raise ValueError(f"Tarea ID {tarea_id} no encontrada")

    grupo_id = tarea['grupo_id']

    cur.execute("""
        SELECT e.id, e.matricula, e.nombre_completo, ge.numero_lista
        FROM estudiantes e
        JOIN grupo_estudiantes ge ON e.id = ge.estudiante_id
        WHERE ge.grupo_id = ?
        ORDER BY ge.numero_lista ASC, e.nombre_completo ASC
    """, (grupo_id,))
    alumnos = [dict(r) for r in cur.fetchall()]

    tarea_storage = os.path.join(STORAGE_DIR, f'tarea_{tarea_id}')
    if os.path.exists(tarea_storage):
        shutil.rmtree(tarea_storage)
    os.makedirs(tarea_storage, exist_ok=True)

    _safe_extract_zip(zip_path, tarea_storage)

    # Descubrir todos los PDFs recursivamente (ignorando basura de macOS)
    student_pdfs = {}  # est_id -> { 'folder': str, 'pdfs': [(rel_name, abs_path)] }
    no_emparejados = []

    for root, dirs, files in os.walk(tarea_storage):
        dirs[:] = [d for d in dirs if not d.startswith('.') and d != '__MACOSX']
        pdf_files = sorted([f for f in files if f.lower().endswith('.pdf') and not f.startswith('._')])
        if not pdf_files:
            continue

        rel_root = os.path.relpath(root, tarea_storage)
        folder_label = '' if rel_root == '.' else rel_root.split(os.sep)[0]
        moodle_name = re.sub(r'_\d+_assignsubmission_file.*', '', folder_label).strip()

        for pdf_file in pdf_files:
            pdf_path = os.path.join(root, pdf_file)
            # Primero intentar emparejar por carpeta Moodle, luego por nombre del PDF
            matched_al, score = _match_student(moodle_name, alumnos) if moodle_name else (None, 0.0)
            if not matched_al:
                matched_al, score = _match_student(os.path.splitext(pdf_file)[0], alumnos)
            if not matched_al and rel_root != '.':
                matched_al, score = _match_student(rel_root, alumnos)

            if matched_al:
                est_id = matched_al['id']
                if est_id not in student_pdfs:
                    student_pdfs[est_id] = {
                        'alumno': matched_al,
                        'folder': folder_label or pdf_file,
                        'pdfs': []
                    }
                student_pdfs[est_id]['pdfs'].append((pdf_file, pdf_path))
            else:
                no_emparejados.append(os.path.join(rel_root, pdf_file) if rel_root != '.' else pdf_file)

    tarea_renders_dir = os.path.join(RENDERS_DIR, f'tarea_{tarea_id}')
    os.makedirs(tarea_renders_dir, exist_ok=True)

    entregas_procesadas = 0
    total_paginas_tarea = 0
    alumnos_con_entrega = set()

    for est_id, info in student_pdfs.items():
        alumnos_con_entrega.add(est_id)
        student_render_dir = os.path.join(tarea_renders_dir, f'est_{est_id}')
        os.makedirs(student_render_dir, exist_ok=True)

        # Limpiar renders previos de este alumno
        for old_img in glob.glob(os.path.join(student_render_dir, '*.png')):
            os.remove(old_img)

        page_counter = 0
        pdf_names = []
        for idx_pdf, (pdf_name, pdf_path) in enumerate(info['pdfs'], 1):
            pdf_names.append(pdf_name)
            prefix = os.path.join(student_render_dir, f'tmp_{idx_pdf:02d}')
            subprocess.run(['pdftoppm', '-png', '-r', '130', pdf_path, prefix], capture_output=True)
            generated = sorted(glob.glob(os.path.join(student_render_dir, f'tmp_{idx_pdf:02d}-*.png')))
            for p_path in generated:
                page_counter += 1
                clean_target = os.path.join(student_render_dir, f'page_{page_counter:03d}.png')
                os.rename(p_path, clean_target)

        pdf_summary_name = ' + '.join(pdf_names)
        total_paginas_tarea += page_counter

        # Conservar calificación si ya estaba calificado; si era 'no_entrego', pasar a 'pendiente'
        cur.execute("SELECT id, estado, calificacion FROM entregas WHERE tarea_id = ? AND estudiante_id = ?", (tarea_id, est_id))
        prev = cur.fetchone()
        if prev and prev['estado'] == 'calificado':
            cur.execute("""
                UPDATE entregas SET moodle_folder = ?, pdf_filename = ?, total_paginas = ?
                WHERE id = ?
            """, (info['folder'], pdf_summary_name, page_counter, prev['id']))
        else:
            cur.execute("""
                INSERT INTO entregas (tarea_id, estudiante_id, moodle_folder, pdf_filename, total_paginas, estado, calificacion)
                VALUES (?, ?, ?, ?, ?, 'pendiente', NULL)
                ON CONFLICT(tarea_id, estudiante_id) DO UPDATE SET
                    moodle_folder = excluded.moodle_folder,
                    pdf_filename = excluded.pdf_filename,
                    total_paginas = excluded.total_paginas,
                    estado = 'pendiente',
                    calificacion = CASE WHEN entregas.estado = 'no_entrego' THEN NULL ELSE entregas.calificacion END
            """, (tarea_id, est_id, info['folder'], pdf_summary_name, page_counter))

        entregas_procesadas += 1

    sin_entrega = 0
    for al in alumnos:
        if al['id'] not in alumnos_con_entrega:
            sin_entrega += 1
            cur.execute("""
                INSERT OR IGNORE INTO entregas (tarea_id, estudiante_id, moodle_folder, pdf_filename, total_paginas, estado, calificacion)
                VALUES (?, ?, 'NO_ENTREGO', 'Sin entrega', 0, 'no_entrego', 0.0)
            """, (tarea_id, al['id']))

    conn.commit()
    conn.close()

    return {
        'tarea_id': tarea_id,
        'entregados': entregas_procesadas,
        'total_alumnos': len(alumnos),
        'sin_entrega': sin_entrega,
        'total_paginas': total_paginas_tarea,
        'no_emparejados': no_emparejados
    }


ASISTENCIA_PESO = {
    'P': 1.0,  # Presente (·)
    'J': 1.0,  # Justificada (J)
    'R': 0.5,  # Retardo (R)
    'F': 0.0,  # Falta (/)
}


def normalizar_estado_asistencia(val):
    if val is None:
        return None
    s = str(val).strip()
    if not s:
        return None
    su = s.upper()
    if s in ('·', '.', '•', '∙', '●', '✓', '✔', '1') or su in ('P', 'PRESENTE', 'SI', 'SÍ', 'ASISTIO', 'ASISTIÓ'):
        return 'P'
    if s in ('/', '\\', '0', '✗', '✘', '-') or su in ('F', 'FALTA', 'X', 'NO', 'AUSENTE', 'N'):
        return 'F'
    if su in ('R', 'RET', 'RETARDO'):
        return 'R'
    if su in ('J', 'JUST', 'JUSTIFICADA', 'JUSTIFICADO'):
        return 'J'
    return None


def calcular_puntaje_asistencia(estados, total_sesiones, puntos_maximos, regla='proporcional'):
    """
    Calcula estadísticas y puntaje de asistencia para un estudiante.
    estados: lista de códigos ('P', 'F', 'R', 'J') para las sesiones de la unidad.
    """
    if total_sesiones <= 0:
        return {
            'asistencias': 0.0,
            'faltas': 0,
            'retardos': 0,
            'justificadas': 0,
            'total_sesiones': 0,
            'porcentaje': 100.0,
            'alerta_80': False,
            'puntos': 0.0,
        }

    equiv = 0.0
    faltas = 0
    retardos = 0
    justificadas = 0

    for st in estados:
        code = st if st in ASISTENCIA_PESO else 'P'
        equiv += ASISTENCIA_PESO[code]
        if code == 'F':
            faltas += 1
        elif code == 'R':
            retardos += 1
        elif code == 'J':
            justificadas += 1

    porcentaje = round((equiv / total_sesiones) * 100.0, 1)
    alerta_80 = porcentaje < 80.0

    puntos = 0.0
    max_pts = float(puntos_maximos or 0.0)
    if max_pts > 0:
        if regla == 'umbral_80' and alerta_80:
            puntos = 0.0
        else:
            puntos = round((equiv / total_sesiones) * max_pts, 2)

    return {
        'asistencias': round(equiv, 1),
        'faltas': faltas,
        'retardos': retardos,
        'justificadas': justificadas,
        'total_sesiones': total_sesiones,
        'porcentaje': porcentaje,
        'alerta_80': alerta_80,
        'puntos': puntos,
    }


def parsear_excel_asistencia(excel_path):
    """
    Extrae las sesiones (etiquetas de fecha) y asistencias por alumno de un archivo Excel (.xlsx).
    Soporta automáticamente:
      - Formato oficial ITSE (fila 11 encabezados, fila 12 meses, fila 13 días, cols D..K hasta TOTAL)
      - Hojas genéricas con columnas Matrícula/Nombre seguidas de columnas de fechas/sesiones.
    Retorna: { 'sesiones': [str], 'registros': [ { 'matricula', 'nombre', 'estados': [code] } ] }
    """
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb.active

    # 1. Localizar fila de encabezados (Matrícula y Nombre)
    header_row = None
    col_mat = 2
    col_nom = 3
    for r in range(1, min(25, ws.max_row + 1)):
        row_texts = [str(ws.cell(r, c).value or '').strip().upper() for c in range(1, min(15, ws.max_column + 1))]
        mat_idx = None
        nom_idx = None
        for idx, txt in enumerate(row_texts, 1):
            if any(k in txt for k in ('MATRÍCULA', 'MATRICULA', 'NO. CONTROL', 'CONTROL', 'NOCONTROL')):
                mat_idx = idx
            elif any(k in txt for k in ('NOMBRE', 'ALUMN', 'ESTUDIANTE')):
                nom_idx = idx
        if mat_idx and nom_idx:
            header_row = r
            col_mat = mat_idx
            col_nom = nom_idx
            break

    if not header_row:
        raise ValueError('No se encontraron las columnas de Matrícula y Nombre en el archivo Excel.')

    # 2. Detectar columnas de sesiones (ITSE: filas header_row+1=Meses, header_row+2=Días; o genérico en header_row)
    start_col = max(col_mat, col_nom) + 1
    session_cols = []  # lista de (col_idx, etiqueta)

    # Revisar si hay patrón ITSE (header_row + 2 contiene días numéricos 1..31)
    r_mes = header_row + 1
    r_dia = header_row + 2
    itse_days = []
    if r_dia <= ws.max_row:
        current_month = ''
        for c in range(start_col, min(ws.max_column + 1, start_col + 25)):
            h_txt = str(ws.cell(header_row, c).value or '').strip().upper()
            m_val = ws.cell(r_mes, c).value
            d_val = ws.cell(r_dia, c).value

            m_str = str(m_val or '').strip().upper()
            if any(stop in m_str for stop in ('TOTAL', 'CALIF', 'PROMEDIO')) or any(stop in h_txt for stop in ('TOTAL', 'CALIF', 'PROMEDIO')):
                break
            if m_str:
                current_month = m_str[:3]

            if d_val is not None:
                d_str = str(d_val).strip()
                if d_str.replace('.0', '').isdigit():
                    day_num = int(float(d_str))
                    if 1 <= day_num <= 31:
                        label = f"{day_num} {current_month}".strip() if current_month else f"Día {day_num}"
                        itse_days.append((c, label))

    if itse_days:
        session_cols = itse_days
        data_start_row = r_dia + 1
    else:
        # Formato genérico: encabezados en header_row
        for c in range(start_col, min(ws.max_column + 1, start_col + 35)):
            h_val = ws.cell(header_row, c).value
            if h_val is None:
                continue
            h_str = str(h_val).strip()
            h_up = h_str.upper()
            if any(stop in h_up for stop in ('TOTAL', 'CALIF', 'PROMEDIO', 'OBSERV', 'PORCENT', '%')):
                break
            if h_str:
                # Si es datetime de openpyxl, formatear bonito
                if hasattr(h_val, 'strftime'):
                    h_str = h_val.strftime('%d/%m')
                session_cols.append((c, h_str))
        data_start_row = header_row + 1

    if not session_cols:
        raise ValueError('No se detectaron columnas de fechas/sesiones de asistencia en el archivo Excel.')

    # 3. Leer filas de estudiantes y sus marcas de asistencia
    registros = []
    for r in range(data_start_row, ws.max_row + 1):
        mat = ws.cell(r, col_mat).value
        nom = ws.cell(r, col_nom).value
        if not mat and not nom:
            continue

        mat_str = str(int(mat)) if isinstance(mat, float) and mat.is_integer() else str(mat or '').strip()
        nom_str = ' '.join(str(nom or '').strip().split())

        upper_nom = nom_str.upper()
        upper_mat = mat_str.upper()
        if any(k in upper_nom for k in ('TOTAL', 'DOCENTE', 'FIRMA', 'NOMBRE DEL')) or any(k in upper_mat for k in ('TOTAL', 'DOCENTE')):
            continue
        if len(nom_str) < 3 and not mat_str:
            continue

        estados = []
        any_mark = False
        for c, _ in session_cols:
            code = normalizar_estado_asistencia(ws.cell(r, c).value)
            if code:
                any_mark = True
            estados.append(code or 'P')

        if any_mark or (mat_str and nom_str):
            registros.append({
                'matricula': mat_str,
                'nombre': nom_str,
                'estados': estados,
            })

    return {
        'sesiones': [lbl for _, lbl in session_cols],
        'registros': registros,
    }


def importar_asistencia_excel_a_unidad(excel_path, unidad_id, reemplazar=True):
    """
    Importa las sesiones y marcas de asistencia de un archivo Excel (.xlsx) hacia una unidad temática.
    Empareja alumnos por matrícula o coincidencia difusa de nombre dentro del grupo de esa unidad.
    """
    parsed = parsear_excel_asistencia(excel_path)
    sesiones_labels = parsed['sesiones']
    registros = parsed['registros']

    conn = get_connection()
    cur = conn.cursor()

    cur.execute("""
        SELECT u.id, c.grupo_id
        FROM unidades u
        JOIN cursos c ON u.curso_id = c.id
        WHERE u.id = ?
    """, (unidad_id,))
    u_row = cur.fetchone()
    if not u_row:
        conn.close()
        raise ValueError(f"Unidad ID {unidad_id} no encontrada")

    grupo_id = u_row['grupo_id']

    cur.execute("""
        SELECT e.id, e.matricula, e.nombre_completo, ge.numero_lista
        FROM grupo_estudiantes ge
        JOIN estudiantes e ON ge.estudiante_id = e.id
        WHERE ge.grupo_id = ?
        ORDER BY ge.numero_lista ASC, e.nombre_completo ASC
    """, (grupo_id,))
    alumnos = [dict(r) for r in cur.fetchall()]
    by_matricula = {str(a['matricula']).strip(): a for a in alumnos}

    if reemplazar:
        cur.execute("DELETE FROM sesiones_asistencia WHERE unidad_id = ?", (unidad_id,))
        base_orden = 0
    else:
        cur.execute("SELECT COALESCE(MAX(orden), 0) as mx FROM sesiones_asistencia WHERE unidad_id = ?", (unidad_id,))
        base_orden = cur.fetchone()['mx']

    sesion_ids = []
    for idx, lbl in enumerate(sesiones_labels, 1):
        cur.execute(
            "INSERT INTO sesiones_asistencia (unidad_id, etiqueta, fecha, orden) VALUES (?, ?, '', ?)",
            (unidad_id, lbl, base_orden + idx)
        )
        sesion_ids.append(cur.lastrowid)

    alumnos_actualizados = 0
    registros_guardados = 0
    no_encontrados = []

    for reg in registros:
        al = by_matricula.get(reg['matricula'])
        if not al and reg['nombre']:
            al, _ = _match_student(reg['nombre'], alumnos)

        if not al:
            no_encontrados.append(f"{reg['matricula']} {reg['nombre']}".strip())
            continue

        alumnos_actualizados += 1
        for sid, estado in zip(sesion_ids, reg['estados']):
            cur.execute("""
                INSERT INTO asistencias (sesion_id, estudiante_id, estado)
                VALUES (?, ?, ?)
                ON CONFLICT(sesion_id, estudiante_id) DO UPDATE SET estado = excluded.estado
            """, (sid, al['id'], estado))
            registros_guardados += 1

    # Para cualquier alumno del grupo que no vino en el Excel, inicializar como Presente ('P') o dejar vacío -> mejor 'F'? No, dejar sin marcar no distorsiona, o 'P'? Dejamos sin filas explícitas y UI mostrará '—' si no existe, pero mejor no inventar.

    conn.commit()
    conn.close()

    return {
        'unidad_id': unidad_id,
        'sesiones_importadas': len(sesion_ids),
        'etiquetas': sesiones_labels,
        'alumnos_actualizados': alumnos_actualizados,
        'registros_guardados': registros_guardados,
        'no_encontrados': no_encontrados,
    }


def cli_importar_y_procesar(excel_path=None, zip_path=None, materia='Métodos Numéricos', materia_codigo='',
                            grupo='ISMA-3', periodo='Agosto 2026 - Enero 2027', unidad_num=1,
                            titulo_tarea='Nueva Tarea', puntos_maximos=100.0, docente_id=1):
    init_db()
    conn = get_connection()
    cur = conn.cursor()

    cur.execute("INSERT OR IGNORE INTO materias (codigo, nombre) VALUES (?, ?)", (materia_codigo, materia))
    cur.execute("SELECT id FROM materias WHERE nombre = ?", (materia,))
    materia_id = cur.fetchone()['id']

    cur.execute("INSERT OR IGNORE INTO grupos (codigo, periodo) VALUES (?, ?)", (grupo, periodo))
    cur.execute("SELECT id FROM grupos WHERE codigo = ? AND periodo = ?", (grupo, periodo))
    grupo_id = cur.fetchone()['id']

    cur.execute(
        "INSERT OR IGNORE INTO cursos (docente_id, materia_id, grupo_id, periodo) VALUES (?, ?, ?, ?)",
        (docente_id, materia_id, grupo_id, periodo)
    )
    cur.execute(
        "SELECT id FROM cursos WHERE docente_id = ? AND materia_id = ? AND grupo_id = ? AND periodo = ?",
        (docente_id, materia_id, grupo_id, periodo)
    )
    curso_id = cur.fetchone()['id']

    cur.execute(
        "INSERT OR IGNORE INTO unidades (curso_id, numero, nombre) VALUES (?, ?, ?)",
        (curso_id, unidad_num, f'Unidad {unidad_num}')
    )
    cur.execute("SELECT id FROM unidades WHERE curso_id = ? AND numero = ?", (curso_id, unidad_num))
    unidad_id = cur.fetchone()['id']

    cur.execute("SELECT id FROM tareas WHERE unidad_id = ? AND titulo = ?", (unidad_id, titulo_tarea))
    row_t = cur.fetchone()
    if row_t:
        tarea_id = row_t['id']
    else:
        cur.execute(
            "INSERT INTO tareas (unidad_id, titulo, puntos_maximos) VALUES (?, ?, ?)",
            (unidad_id, titulo_tarea, puntos_maximos)
        )
        tarea_id = cur.lastrowid

    conn.commit()
    conn.close()

    if excel_path and os.path.exists(excel_path):
        n_al = importar_alumnos_excel_a_grupo(excel_path, grupo_id)
        print(f"-> Grupo {grupo} actualizado con {n_al} alumnos desde {excel_path}.")

    if zip_path and os.path.exists(zip_path):
        report = procesar_zip_en_tarea(zip_path, tarea_id)
        print(
            f"-> Tarea '{titulo_tarea}' (ID: {tarea_id}, {puntos_maximos} pts): "
            f"{report['entregados']}/{report['total_alumnos']} entregas, {report['total_paginas']} págs."
        )
        if report['no_emparejados']:
            print("-> Archivos sin emparejar:", report['no_emparejados'])


if __name__ == '__main__':
    import argparse
    parser = argparse.ArgumentParser(description="ScrollGrade Ingest Engine v2 - Procesa entregas ZIP y listas Excel")
    parser.add_argument('--zip', type=str, help='Ruta al archivo .zip de entregas')
    parser.add_argument('--excel', type=str, help='Ruta a la lista de alumnos en Excel (.xlsx)')
    parser.add_argument('--materia', type=str, default='Métodos Numéricos', help='Nombre de la materia')
    parser.add_argument('--codigo-materia', type=str, default='', help='Clave de la materia')
    parser.add_argument('--grupo', type=str, default='ISMA-3', help='Código del grupo')
    parser.add_argument('--periodo', type=str, default='Agosto 2026 - Enero 2027', help='Periodo escolar')
    parser.add_argument('--unidad', type=int, default=1, help='Número de unidad temática')
    parser.add_argument('--tarea', type=str, default='Nueva Tarea', help='Título de la tarea')
    parser.add_argument('--puntos', type=float, default=100.0, help='Puntaje máximo de la tarea')
    parser.add_argument('--docente-id', type=int, default=1, help='ID del docente')

    args = parser.parse_args()
    cli_importar_y_procesar(
        excel_path=args.excel,
        zip_path=args.zip,
        materia=args.materia,
        materia_codigo=args.codigo_materia,
        grupo=args.grupo,
        periodo=args.periodo,
        unidad_num=args.unidad,
        titulo_tarea=args.tarea,
        puntos_maximos=args.puntos,
        docente_id=args.docente_id
    )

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

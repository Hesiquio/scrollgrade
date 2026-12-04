import os
import re
import csv
import glob
import time
import shutil
import hashlib
import zipfile
import tempfile
import textwrap
import subprocess
from datetime import datetime
import xml.etree.ElementTree as ET
import openpyxl
try:
    from PIL import Image, ImageOps, ImageDraw, ImageFont
except ImportError:
    Image = None
    ImageOps = None
    ImageDraw = None
    ImageFont = None
from db import get_connection, init_db

EXT_PDF = {'.pdf'}
EXT_IMAGE = {'.png', '.jpg', '.jpeg', '.webp', '.bmp', '.gif', '.tif', '.tiff'}
EXT_OFFICE = {'.docx', '.doc', '.odt', '.rtf', '.pptx', '.ppt', '.odp', '.xlsx', '.xls', '.ods'}
EXT_TEXT_CODE = {
    '.txt', '.md', '.py', '.java', '.c', '.cpp', '.h', '.hpp', '.cs',
    '.js', '.ts', '.jsx', '.tsx', '.html', '.htm', '.css', '.sql',
    '.pl', '.pro', '.json', '.xml', '.yaml', '.yml', '.sh', '.bat', '.csv'
}
IGNORED_SYSTEM_FILES = {'thumbs.db', 'desktop.ini', '.ds_store'}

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
    """
    Extrae un ZIP de forma segura y retorna un mapa {realpath: 'YYYY-MM-DD HH:MM:SS'}
    con la fecha y hora exacta registrada por Moodle en cada archivo del ZIP.
    """
    timestamps = {}
    with zipfile.ZipFile(zip_path, 'r') as z:
        for member in z.infolist():
            member_path = os.path.realpath(os.path.join(target_dir, member.filename))
            if not member_path.startswith(os.path.realpath(target_dir)):
                continue
            z.extract(member, target_dir)
            if not member.is_dir():
                dt_tuple = member.date_time
                if dt_tuple and dt_tuple[0] >= 2000:
                    dt_str = f"{dt_tuple[0]:04d}-{dt_tuple[1]:02d}-{dt_tuple[2]:02d} {dt_tuple[3]:02d}:{dt_tuple[4]:02d}:{dt_tuple[5]:02d}"
                    timestamps[member_path] = dt_str
                    try:
                        epoch = time.mktime((dt_tuple[0], dt_tuple[1], dt_tuple[2], dt_tuple[3], dt_tuple[4], dt_tuple[5], 0, 0, -1))
                        os.utime(member_path, (epoch, epoch))
                    except Exception:
                        pass
    return timestamps


def _parse_pdfinfo_date(raw_str):
    """
    Convierte fechas de pdfinfo como 'Mon Sep 28 23:32:16 2026 CST' a 'YYYY-MM-DD HH:MM:SS'.
    """
    s = (raw_str or '').strip()
    if not s:
        return ''
    # Quitar zona horaria al final (ej. CST, CDT, UTC, -06)
    parts = s.split()
    if len(parts) >= 5:
        candidate = ' '.join(parts[:5])
        for fmt in ('%a %b %d %H:%M:%S %Y', '%b %d %H:%M:%S %Y'):
            try:
                dt = datetime.strptime(candidate, fmt)
                return dt.strftime('%Y-%m-%d %H:%M:%S')
            except ValueError:
                pass
    return ''


def _extraer_autor_office(file_path):
    """
    Extrae el autor interno (creator / lastModifiedBy) de archivos Office (.docx/.pptx/.xlsx)
    u OpenDocument (.odt/.odp/.ods) sin dependencias externas.
    """
    ext = os.path.splitext(file_path)[1].lower()
    if ext not in ('.docx', '.pptx', '.xlsx', '.odt', '.odp', '.ods'):
        return ''
    try:
        if not zipfile.is_zipfile(file_path):
            return ''
        with zipfile.ZipFile(file_path, 'r') as zf:
            names = set(zf.namelist())
            if 'docProps/core.xml' in names:
                root = ET.fromstring(zf.read('docProps/core.xml'))
                for tag in (
                    '{http://purl.org/dc/elements/1.1/}creator',
                    '{http://schemas.openxmlformats.org/package/2006/metadata/core-properties}lastModifiedBy',
                ):
                    el = root.find(tag)
                    if el is not None and (el.text or '').strip():
                        return el.text.strip()[:120]
            if 'meta.xml' in names:
                root = ET.fromstring(zf.read('meta.xml'))
                for tag in (
                    './/{urn:oasis:names:tc:opendocument:xmlns:meta:1.0}initial-creator',
                    './/{http://purl.org/dc/elements/1.1/}creator',
                ):
                    el = root.find(tag)
                    if el is not None and (el.text or '').strip():
                        return el.text.strip()[:120]
    except Exception:
        pass
    return ''


def _extraer_meta_pdf(file_paths):
    """
    Calcula hash SHA-256 combinado de los archivos originales de una entrega (PDF, Office, imagen, código, etc.)
    y extrae Author / ModDate / CreationDate (vía pdfinfo para PDF o docProps/meta.xml para Office).
    """
    h = hashlib.sha256()
    autor = ''
    fecha_pdf = ''
    for p in file_paths:
        if not os.path.isfile(p):
            continue
        with open(p, 'rb') as f:
            while True:
                chunk = f.read(65536)
                if not chunk:
                    break
                h.update(chunk)
        ext = os.path.splitext(p)[1].lower()
        if not autor and ext == '.pdf':
            try:
                res = subprocess.run(['pdfinfo', p], capture_output=True, text=True, timeout=5)
                if res.returncode == 0:
                    mod_d = ''
                    cre_d = ''
                    for ln in res.stdout.splitlines():
                        if ln.startswith('Author:'):
                            autor = ln.split(':', 1)[1].strip()[:120]
                        elif ln.startswith('ModDate:'):
                            mod_d = _parse_pdfinfo_date(ln.split(':', 1)[1].strip())
                        elif ln.startswith('CreationDate:'):
                            cre_d = _parse_pdfinfo_date(ln.split(':', 1)[1].strip())
                    if not fecha_pdf:
                        fecha_pdf = mod_d or cre_d
            except Exception:
                pass
        elif not autor and ext in EXT_OFFICE:
            autor = _extraer_autor_office(p)
    return {
        'pdf_hash': h.hexdigest() if file_paths else '',
        'pdf_autor': autor,
        'fecha_pdf': fecha_pdf,
    }


def _renderizar_imagen_a_png(img_path, out_png_path, max_width=1650):
    """
    Convierte una imagen entregada por el estudiante (JPG/PNG/WEBP/BMP/GIF/TIFF) a PNG
    corrigiendo la orientación EXIF (fotos de celular) y usando fondo blanco si tiene transparencia.
    """
    if Image is None:
        return False
    try:
        with Image.open(img_path) as im:
            im = ImageOps.exif_transpose(im)
            if im.mode in ('RGBA', 'LA') or (im.mode == 'P' and 'transparency' in im.info):
                rgba = im.convert('RGBA')
                bg = Image.new('RGB', rgba.size, (255, 255, 255))
                bg.paste(rgba, mask=rgba.split()[-1])
                im = bg
            elif im.mode != 'RGB':
                im = im.convert('RGB')

            w, h = im.size
            if w > max_width:
                new_h = max(1, int(round(h * (max_width / float(w)))))
                im = im.resize((max_width, new_h), Image.Resampling.LANCZOS)
            im.save(out_png_path, format='PNG', optimize=True)
        return os.path.isfile(out_png_path)
    except Exception:
        return False


def _convertir_office_lote_a_pdf(office_items):
    """
    Convierte en lote todos los archivos Office (.docx/.pptx/.xlsx/.odt/.odp/.ods/.doc/.ppt/.xls/.rtf)
    a PDF usando una sola instancia de LibreOffice headless con perfil temporal aislado.
    office_items: lista de rutas absolutas a archivos Office.
    Retorna (mapa { abs_path: pdf_path }, temp_dir_para_limpiar).
    """
    lo_bin = shutil.which('libreoffice') or shutil.which('soffice')
    if not lo_bin or not office_items:
        return {}, None

    work_dir = tempfile.mkdtemp(prefix='sg_office_')
    staging_dir = os.path.join(work_dir, 'in')
    out_dir = os.path.join(work_dir, 'out')
    profile_dir = os.path.join(work_dir, 'lo_profile')
    os.makedirs(staging_dir, exist_ok=True)
    os.makedirs(out_dir, exist_ok=True)
    os.makedirs(profile_dir, exist_ok=True)

    # Nombres únicos para evitar colisiones si dos alumnos subieron "Tarea1.docx"
    staged_map = []  # (orig_abs_path, staged_path, expected_pdf_path)
    for idx, orig_path in enumerate(office_items, 1):
        ext = os.path.splitext(orig_path)[1].lower()
        stem = f'doc_{idx:04d}'
        staged_path = os.path.join(staging_dir, stem + ext)
        try:
            os.symlink(orig_path, staged_path)
        except Exception:
            shutil.copy2(orig_path, staged_path)
        staged_map.append((orig_path, staged_path, os.path.join(out_dir, stem + '.pdf')))

    env_flag = f'-env:UserInstallation=file://{profile_dir}'
    cmd_batch = [lo_bin, env_flag, '--headless', '--norestore', '--convert-to', 'pdf', '--outdir', out_dir] + [s for _, s, _ in staged_map]
    try:
        subprocess.run(cmd_batch, capture_output=True, text=True, timeout=max(90, len(staged_map) * 12))
    except Exception:
        pass

    result = {}
    faltantes = []
    for orig_path, staged_path, pdf_path in staged_map:
        if os.path.isfile(pdf_path) and os.path.getsize(pdf_path) > 0:
            result[orig_path] = pdf_path
        else:
            faltantes.append((orig_path, staged_path, pdf_path))

    # Fallback individual solo para archivos que hayan fallado en el lote
    for orig_path, staged_path, pdf_path in faltantes:
        try:
            subprocess.run(
                [lo_bin, env_flag, '--headless', '--norestore', '--convert-to', 'pdf', '--outdir', out_dir, staged_path],
                capture_output=True, text=True, timeout=45
            )
            if os.path.isfile(pdf_path) and os.path.getsize(pdf_path) > 0:
                result[orig_path] = pdf_path
        except Exception:
            pass

    return result, work_dir


def _cargar_fuente_mono(size=18):
    if ImageFont is None:
        return None
    candidates = [
        '/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf',
        '/usr/share/fonts/TTF/DejaVuSansMono.ttf',
        '/usr/share/fonts/truetype/liberation/LiberationMono-Regular.ttf',
        '/usr/share/fonts/liberation/LiberationMono-Regular.ttf',
    ]
    for path in candidates:
        if os.path.isfile(path):
            try:
                return ImageFont.truetype(path, size)
            except Exception:
                pass
    return ImageFont.load_default()


def _renderizar_texto_a_pngs(txt_path, out_dir, prefix, max_pages=15):
    """
    Renderiza un archivo de texto plano o código fuente (.py, .sql, .java, .txt, etc.)
    en páginas PNG limpias y legibles para el Feed y Flow Deck.
    """
    if Image is None or ImageDraw is None:
        return []
    try:
        raw_bytes = open(txt_path, 'rb').read(400_000)
        try:
            content = raw_bytes.decode('utf-8')
        except UnicodeDecodeError:
            content = raw_bytes.decode('latin-1', errors='replace')
    except Exception:
        return []

    content = content.replace('\r\n', '\n').replace('\r', '\n').replace('\t', '    ')
    raw_lines = content.split('\n')

    wrapped = []
    for ln_no, line in enumerate(raw_lines, 1):
        chunks = textwrap.wrap(line, width=92, replace_whitespace=False, drop_whitespace=False) or ['']
        for c_idx, ch in enumerate(chunks):
            num_lbl = f"{ln_no:4d} │ " if c_idx == 0 else "     │ "
            wrapped.append(num_lbl + ch)

    if not wrapped:
        wrapped = ['   1 │ (Archivo vacío)']

    lines_per_page = 56
    total_chunks = min(max_pages, max(1, (len(wrapped) + lines_per_page - 1) // lines_per_page))
    truncated = len(wrapped) > max_pages * lines_per_page

    font_body = _cargar_fuente_mono(17)
    font_hdr = _cargar_fuente_mono(19)
    page_w, page_h = 1240, 1650
    out_paths = []
    fname = os.path.basename(txt_path)

    for p_idx in range(total_chunks):
        chunk = wrapped[p_idx * lines_per_page:(p_idx + 1) * lines_per_page]
        im = Image.new('RGB', (page_w, page_h), (250, 251, 253))
        draw = ImageDraw.Draw(im)

        # Encabezado limpio
        draw.rectangle([0, 0, page_w, 64], fill=(238, 242, 247))
        draw.line([0, 64, page_w, 64], fill=(203, 213, 225), width=2)
        hdr_txt = f"{fname}   —   Hoja {p_idx + 1} de {total_chunks}"
        draw.text((34, 20), hdr_txt, fill=(15, 23, 42), font=font_hdr)

        y = 88
        for ln in chunk:
            draw.text((30, y), ln, fill=(30, 41, 59), font=font_body)
            y += 26

        if truncated and p_idx == total_chunks - 1:
            draw.text((30, page_h - 46), '... (Archivo largo truncado a 15 páginas; usa el botón Descargar para verlo completo)', fill=(180, 83, 9), font=font_body)

        out_p = os.path.join(out_dir, f"{prefix}-{p_idx + 1:03d}.png")
        im.save(out_p, format='PNG', optimize=True)
        out_paths.append(out_p)

    return out_paths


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

    zip_timestamps = _safe_extract_zip(zip_path, tarea_storage)

    # Descubrir todos los archivos entregados recursivamente (PDF, imágenes, Office, código y otros)
    student_files = {}  # est_id -> { 'folder': str, 'files': [(rel_name, abs_path)] }
    no_emparejados = []
    office_to_convert = []

    for root, dirs, files in os.walk(tarea_storage):
        dirs[:] = [d for d in dirs if not d.startswith('.') and d != '__MACOSX']
        valid_files = sorted([
            f for f in files
            if not f.startswith('.') and not f.startswith('._') and f.lower() not in IGNORED_SYSTEM_FILES
        ])
        if not valid_files:
            continue

        rel_root = os.path.relpath(root, tarea_storage)
        folder_label = '' if rel_root == '.' else rel_root.split(os.sep)[0]
        moodle_name = re.sub(r'_\d+_assignsubmission_file.*', '', folder_label).strip()

        for fname in valid_files:
            fpath = os.path.join(root, fname)
            # Primero intentar emparejar por carpeta Moodle, luego por nombre del archivo
            matched_al, score = _match_student(moodle_name, alumnos) if moodle_name else (None, 0.0)
            if not matched_al:
                matched_al, score = _match_student(os.path.splitext(fname)[0], alumnos)
            if not matched_al and rel_root != '.':
                matched_al, score = _match_student(rel_root, alumnos)

            if matched_al:
                est_id = matched_al['id']
                if est_id not in student_files:
                    student_files[est_id] = {
                        'alumno': matched_al,
                        'folder': folder_label or fname,
                        'files': []
                    }
                student_files[est_id]['files'].append((fname, fpath))
                if os.path.splitext(fname)[1].lower() in EXT_OFFICE:
                    office_to_convert.append(fpath)
            else:
                no_emparejados.append(os.path.join(rel_root, fname) if rel_root != '.' else fname)

    tarea_renders_dir = os.path.join(RENDERS_DIR, f'tarea_{tarea_id}')
    os.makedirs(tarea_renders_dir, exist_ok=True)

    # Convertir en lote todos los documentos/presentaciones/hojas Office con LibreOffice (una sola instancia)
    office_pdf_map, office_work_dir = _convertir_office_lote_a_pdf(office_to_convert)

    entregas_procesadas = 0
    total_paginas_tarea = 0
    alumnos_con_entrega = set()
    formatos_conteo = {}

    try:
        for est_id, info in student_files.items():
            alumnos_con_entrega.add(est_id)
            student_render_dir = os.path.join(tarea_renders_dir, f'est_{est_id}')
            os.makedirs(student_render_dir, exist_ok=True)

            # Limpiar renders previos de este alumno
            for old_img in glob.glob(os.path.join(student_render_dir, '*.png')):
                os.remove(old_img)

            page_counter = 0
            file_names = []
            for idx_f, (fname, fpath) in enumerate(info['files'], 1):
                file_names.append(fname)
                ext = os.path.splitext(fname)[1].lower()
                ext_lbl = ext.lstrip('.').upper() or 'BIN'
                formatos_conteo[ext_lbl] = formatos_conteo.get(ext_lbl, 0) + 1

                prefix = os.path.join(student_render_dir, f'tmp_{idx_f:02d}')
                if ext in EXT_PDF:
                    subprocess.run(['pdftoppm', '-png', '-r', '130', fpath, prefix], capture_output=True)
                    generated = sorted(glob.glob(os.path.join(student_render_dir, f'tmp_{idx_f:02d}-*.png')))
                    for p_path in generated:
                        page_counter += 1
                        os.rename(p_path, os.path.join(student_render_dir, f'page_{page_counter:03d}.png'))
                elif ext in EXT_OFFICE:
                    conv_pdf = office_pdf_map.get(fpath)
                    if conv_pdf and os.path.isfile(conv_pdf):
                        subprocess.run(['pdftoppm', '-png', '-r', '130', conv_pdf, prefix], capture_output=True)
                        generated = sorted(glob.glob(os.path.join(student_render_dir, f'tmp_{idx_f:02d}-*.png')))
                        for p_path in generated:
                            page_counter += 1
                            os.rename(p_path, os.path.join(student_render_dir, f'page_{page_counter:03d}.png'))
                elif ext in EXT_IMAGE:
                    tmp_png = os.path.join(student_render_dir, f'tmp_{idx_f:02d}-001.png')
                    if _renderizar_imagen_a_png(fpath, tmp_png):
                        page_counter += 1
                        os.rename(tmp_png, os.path.join(student_render_dir, f'page_{page_counter:03d}.png'))
                elif ext in EXT_TEXT_CODE:
                    generated = _renderizar_texto_a_pngs(fpath, student_render_dir, f'tmp_{idx_f:02d}')
                    for p_path in generated:
                        page_counter += 1
                        os.rename(p_path, os.path.join(student_render_dir, f'page_{page_counter:03d}.png'))
                else:
                    # Otros archivos binarios/comprimidos/multimedia: se guardan en storage para descarga directa
                    pass

            summary_name = ' + '.join(file_names)
            total_paginas_tarea += page_counter

            # Extraer fecha de subida exacta del ZIP (o respaldo desde metadatos), hash SHA-256 y autor interno
            abs_paths = [p_path for _, p_path in info['files']]
            zip_dts = [zip_timestamps.get(os.path.realpath(p)) for p in abs_paths if zip_timestamps.get(os.path.realpath(p))]
            meta = _extraer_meta_pdf(abs_paths)
            if zip_dts:
                fecha_subida = max(zip_dts)
                fecha_origen = 'moodle_zip'
            elif meta['fecha_pdf']:
                fecha_subida = meta['fecha_pdf']
                fecha_origen = 'pdf_meta'
            else:
                fecha_subida = ''
                fecha_origen = ''

            # Conservar calificación si ya estaba calificado; si era 'no_entrego', pasar a 'pendiente'
            cur.execute("SELECT id, estado, calificacion FROM entregas WHERE tarea_id = ? AND estudiante_id = ?", (tarea_id, est_id))
            prev = cur.fetchone()
            if prev and prev['estado'] == 'calificado':
                cur.execute("""
                    UPDATE entregas
                    SET moodle_folder = ?, pdf_filename = ?, total_paginas = ?,
                        fecha_subida = ?, fecha_subida_origen = ?, pdf_hash = ?, pdf_autor = ?
                    WHERE id = ?
                """, (info['folder'], summary_name, page_counter,
                      fecha_subida, fecha_origen, meta['pdf_hash'], meta['pdf_autor'], prev['id']))
            else:
                cur.execute("""
                    INSERT INTO entregas (
                        tarea_id, estudiante_id, moodle_folder, pdf_filename, total_paginas,
                        estado, calificacion, fecha_subida, fecha_subida_origen, pdf_hash, pdf_autor
                    )
                    VALUES (?, ?, ?, ?, ?, 'pendiente', NULL, ?, ?, ?, ?)
                    ON CONFLICT(tarea_id, estudiante_id) DO UPDATE SET
                        moodle_folder = excluded.moodle_folder,
                        pdf_filename = excluded.pdf_filename,
                        total_paginas = excluded.total_paginas,
                        estado = 'pendiente',
                        fecha_subida = excluded.fecha_subida,
                        fecha_subida_origen = excluded.fecha_subida_origen,
                        pdf_hash = excluded.pdf_hash,
                        pdf_autor = excluded.pdf_autor,
                        calificacion = CASE WHEN entregas.estado = 'no_entrego' THEN NULL ELSE entregas.calificacion END
                """, (tarea_id, est_id, info['folder'], summary_name, page_counter,
                      fecha_subida, fecha_origen, meta['pdf_hash'], meta['pdf_autor']))

            entregas_procesadas += 1
    finally:
        if office_work_dir and os.path.isdir(office_work_dir):
            shutil.rmtree(office_work_dir, ignore_errors=True)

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
        'formatos': formatos_conteo,
        'no_emparejados': no_emparejados
    }


def backfill_metadata_entregas_existentes():
    """
    Rellena pdf_hash, pdf_autor y fecha (desde metadatos internos del PDF si aún no tiene fecha_subida)
    para entregas que fueron subidas antes de v2.4.0 y siguen en storage/.
    No modifica ninguna calificación ni estado.
    """
    conn = get_connection()
    cur = conn.cursor()
    cur.execute("""
        SELECT id, tarea_id, moodle_folder, pdf_filename, COALESCE(fecha_subida, '') as fecha_subida, COALESCE(pdf_hash, '') as pdf_hash
        FROM entregas
        WHERE total_paginas > 0 AND (pdf_hash IS NULL OR pdf_hash = '')
    """)
    rows = cur.fetchall()
    updated = 0
    for r in rows:
        tarea_dir = os.path.join(STORAGE_DIR, f"tarea_{r['tarea_id']}")
        folder = r['moodle_folder'] or ''
        pdf_paths = []
        cand_dir = os.path.join(tarea_dir, folder) if folder else tarea_dir
        if os.path.isdir(cand_dir):
            for root, _, files in os.walk(cand_dir):
                for fn in sorted(files):
                    if fn.lower().endswith('.pdf') and not fn.startswith('._'):
                        pdf_paths.append(os.path.join(root, fn))
        elif folder and os.path.isfile(os.path.join(tarea_dir, folder)):
            pdf_paths.append(os.path.join(tarea_dir, folder))

        if not pdf_paths:
            continue

        meta = _extraer_meta_pdf(pdf_paths)
        fecha_sub = r['fecha_subida']
        fecha_ori = 'moodle_zip' if fecha_sub else ''
        if not fecha_sub and meta['fecha_pdf']:
            fecha_sub = meta['fecha_pdf']
            fecha_ori = 'pdf_meta'

        cur.execute("""
            UPDATE entregas
            SET pdf_hash = ?, pdf_autor = ?,
                fecha_subida = CASE WHEN COALESCE(fecha_subida, '') = '' THEN ? ELSE fecha_subida END,
                fecha_subida_origen = CASE WHEN COALESCE(fecha_subida, '') = '' THEN ? ELSE fecha_subida_origen END
            WHERE id = ?
        """, (meta['pdf_hash'], meta['pdf_autor'], fecha_sub, fecha_ori, r['id']))
        updated += 1

    conn.commit()
    conn.close()
    return updated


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


def _formatear_etiqueta_fecha_texto(raw):
    """
    Normaliza etiquetas de fecha pegadas desde Excel/Sheets:
    '24-ago' -> '24 AGO', '03-sep' -> '3 SEP', '24/08' -> '24 AGO', etc.
    """
    s = (raw or '').strip()
    if not s:
        return ''
    m1 = re.match(r'^(\d{1,2})\s*[-/\s]\s*([A-Za-zÁÉÍÓÚáéíóú]{3,})$', s)
    if m1:
        dia = int(m1.group(1))
        mes = m1.group(2).upper()[:3]
        return f"{dia} {mes}"
    m2 = re.match(r'^(\d{1,2})\s*[-/]\s*(\d{1,2})(?:\s*[-/]\s*\d{2,4})?$', s)
    if m2:
        meses = ['', 'ENE', 'FEB', 'MAR', 'ABR', 'MAY', 'JUN', 'JUL', 'AGO', 'SEP', 'OCT', 'NOV', 'DIC']
        dia = int(m2.group(1))
        mes_n = int(m2.group(2))
        if 1 <= mes_n <= 12:
            return f"{dia} {meses[mes_n]}"
    return s


def _es_etiqueta_fecha(txt):
    s = (txt or '').strip()
    if not s:
        return False
    return bool(
        re.match(r'^\d{1,2}\s*[-/\s]\s*[A-Za-zÁÉÍÓÚáéíóú]{3,}$', s)
        or re.match(r'^\d{1,2}\s*[-/]\s*\d{1,2}(\s*[-/]\s*\d{2,4})?$', s)
        or re.match(r'^\d{4}-\d{1,2}-\d{1,2}$', s)
    )


def parsear_texto_asistencia(texto):
    """
    Parsea bloques de asistencia pegados directo desde Excel / Google Sheets (Ctrl+C -> Ctrl+V),
    por ejemplo:
        \t\tUT 1\tUT 1\tUT 1
        \t\tLu\tJu\tLu
        \t\t24-ago\t27-ago\t31-ago
        240204034\tALONSO CHI ARTURO\tp\tp\tp
    Soporta filas con (Matrícula, Nombre, marcas...) o (No., Matrícula, Nombre, marcas...).
    """
    raw_lines = [ln.rstrip('\r\n') for ln in (texto or '').splitlines() if ln.strip()]
    if not raw_lines:
        raise ValueError('No se pegó ningún dato de asistencia.')

    # Detectar delimitador predominante
    has_tabs = any('\t' in ln for ln in raw_lines)
    delim = '\t' if has_tabs else (';' if any(';' in ln for ln in raw_lines) else ',')

    grid = [[c.strip() for c in ln.split(delim)] for ln in raw_lines]

    # 1. Separar filas de estudiantes (tienen matrícula o nombre + marcas válidas al final)
    student_rows = []
    header_rows = []

    for row in grid:
        non_empty = [c for c in row if c != '']
        if not non_empty:
            continue

        # Determinar dónde empiezan los datos de identidad del estudiante
        # Caso A: col0=No.(digitos cortos <=3), col1=Matrícula(>=5 chars), col2=Nombre, col3+=marcas
        # Caso B: col0=Matrícula(>=5 chars), col1=Nombre, col2+=marcas
        c0 = row[0] if len(row) > 0 else ''
        c1 = row[1] if len(row) > 1 else ''
        c2 = row[2] if len(row) > 2 else ''

        is_student = False
        mark_start = 2
        mat = ''
        nom = ''

        if c0.isdigit() and len(c0) <= 3 and len(c1) >= 5 and any(ch.isdigit() for ch in c1) and len(c2) >= 3:
            is_student = True
            mark_start = 3
            mat, nom = c1, c2
        elif len(c0) >= 5 and any(ch.isdigit() for ch in c0) and len(c1) >= 3 and not _es_etiqueta_fecha(c0):
            is_student = True
            mark_start = 2
            mat, nom = c0, c1
        elif c0 and not _es_etiqueta_fecha(c0) and len(row) >= 2:
            # Verificar si las columnas a partir de 1 o 2 son mayormente marcas válidas (p, f, J, r, ·, /)
            marks_from_2 = [normalizar_estado_asistencia(x) for x in row[2:] if x != '']
            marks_from_1 = [normalizar_estado_asistencia(x) for x in row[1:] if x != '']
            if len(row) >= 3 and marks_from_2 and all(m is not None for m in marks_from_2) and len(c1) >= 3:
                is_student = True
                mark_start = 2
                mat, nom = c0, c1
            elif marks_from_1 and all(m is not None for m in marks_from_1) and len(c0) >= 5 and ' ' in c0:
                is_student = True
                mark_start = 1
                mat, nom = '', c0

        if is_student:
            student_rows.append((row, mark_start, mat, nom))
        else:
            header_rows.append(row)

    if not student_rows:
        raise ValueError('No se reconocieron filas de estudiantes con asistencias (verifica incluir Matrícula, Nombre y marcas p/f/J/r).')

    # Determinar índice de inicio de marcas y cantidad máxima de columnas de sesiones
    mark_start = student_rows[0][1]
    num_sessions = max(len(r) - mark_start for (r, _, _, _) in student_rows)
    if num_sessions <= 0:
        raise ValueError('No se encontraron columnas de asistencia (p, f, J, r, ·, /).')

    # 2. Buscar la mejor fila de fechas entre header_rows (prioridad a la que contiene fechas como 24-ago, 03-sep)
    sesiones_labels = []
    best_header = None
    best_date_hits = -1

    for hrow in header_rows:
        # Las etiquetas pueden estar alineadas en mark_start.. o desde 0 si se copió sin tabs iniciales
        slice_aligned = hrow[mark_start:mark_start + num_sessions] if len(hrow) > mark_start else []
        date_hits_aligned = sum(1 for x in slice_aligned if _es_etiqueta_fecha(x))

        # Si el usuario pegó la fila de fechas sin los tabs iniciales (p. ej. '24-ago\t27-ago...')
        non_empty_h = [x for x in hrow if x != '']
        date_hits_compact = sum(1 for x in non_empty_h if _es_etiqueta_fecha(x))

        if date_hits_aligned > best_date_hits and date_hits_aligned > 0:
            best_date_hits = date_hits_aligned
            best_header = slice_aligned
        elif date_hits_compact > best_date_hits and date_hits_compact > 0 and len(non_empty_h) == num_sessions:
            best_date_hits = date_hits_compact
            best_header = non_empty_h

    if best_header:
        for i in range(num_sessions):
            lbl = _formatear_etiqueta_fecha_texto(best_header[i]) if i < len(best_header) else ''
            sesiones_labels.append(lbl or f"Sesión {i + 1}")
    else:
        # Respaldo: usar la última fila de encabezado no vacía que no sea UT / días semana, o "Sesión N"
        sesiones_labels = [f"Sesión {i + 1}" for i in range(num_sessions)]

    # 3. Construir registros normalizados
    registros = []
    for row, m_start, mat, nom in student_rows:
        estados = []
        for i in range(num_sessions):
            raw_val = row[m_start + i] if (m_start + i) < len(row) else ''
            code = normalizar_estado_asistencia(raw_val)
            estados.append(code or 'P')
        registros.append({
            'matricula': mat.strip(),
            'nombre': ' '.join(nom.strip().split()),
            'estados': estados,
        })

    return {
        'sesiones': sesiones_labels,
        'registros': registros,
    }


def importar_asistencia_texto_a_unidad(texto, unidad_id, reemplazar=True, agregar_faltantes=False):
    """
    Importa asistencias pegadas directamente desde Excel / Google Sheets hacia una unidad temática.
    """
    parsed = parsear_texto_asistencia(texto)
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

    if agregar_faltantes:
        lista_upsert = [(None, r['matricula'], r['nombre']) for r in registros if r['matricula'] and r['nombre']]
        if lista_upsert:
            _upsert_estudiantes_a_grupo(cur, grupo_id, lista_upsert)

    cur.execute("""
        SELECT e.id, e.matricula, e.nombre_completo, ge.numero_lista
        FROM grupo_estudiantes ge
        JOIN estudiantes e ON ge.estudiante_id = e.id
        WHERE ge.grupo_id = ?
        ORDER BY ge.numero_lista ASC, e.nombre_completo ASC
    """, (grupo_id,))
    alumnos = [dict(r) for r in cur.fetchall()]
    by_matricula = {str(a['matricula']).strip().upper(): a for a in alumnos}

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
        al = by_matricula.get(reg['matricula'].upper()) if reg['matricula'] else None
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


# ----------------------------------------------------------------------
# IMPORTADOR DE EXÁMENES Y CALIFICACIONES DE MOODLE (.ods, .xlsx, .csv)
# ----------------------------------------------------------------------
def _leer_filas_ods(file_path):
    ns = {
        'table': 'urn:oasis:names:tc:opendocument:xmlns:table:1.0',
        'text': 'urn:oasis:names:tc:opendocument:xmlns:text:1.0',
        'office': 'urn:oasis:names:tc:opendocument:xmlns:office:1.0',
    }
    t_rep = '{urn:oasis:names:tc:opendocument:xmlns:table:1.0}number-columns-repeated'
    o_type = '{urn:oasis:names:tc:opendocument:xmlns:office:1.0}value-type'
    o_val = '{urn:oasis:names:tc:opendocument:xmlns:office:1.0}value'

    with zipfile.ZipFile(file_path, 'r') as z:
        root = ET.fromstring(z.read('content.xml'))

    table = root.find('.//table:table', ns)
    if table is None:
        return []

    rows = []
    for row_el in table.findall('table:table-row', ns):
        row = []
        for cell in row_el.findall('table:table-cell', ns):
            rep = int(cell.attrib.get(t_rep, '1'))
            val_type = cell.attrib.get(o_type)
            if val_type in ('float', 'percentage', 'currency') and o_val in cell.attrib:
                val = cell.attrib.get(o_val, '')
            else:
                val = ' '.join(''.join(p.itertext()) for p in cell.findall('text:p', ns)).strip()
            if val == '' and rep > 50:
                continue
            row.extend([val] * min(rep, 50))
        while row and row[-1] == '':
            row.pop()
        if row:
            rows.append(row)
    return rows


def _leer_filas_xlsx(file_path):
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb.active
    rows = []
    for r in range(1, ws.max_row + 1):
        row = []
        for c in range(1, ws.max_column + 1):
            v = ws.cell(r, c).value
            if v is None:
                row.append('')
            elif isinstance(v, float) and v.is_integer():
                row.append(str(int(v)))
            else:
                row.append(str(v).strip())
        while row and row[-1] == '':
            row.pop()
        if row:
            rows.append(row)
    return rows


def _leer_filas_csv(file_path):
    raw_text = None
    for enc in ('utf-8-sig', 'utf-8', 'latin-1'):
        try:
            with open(file_path, 'r', encoding=enc, newline='') as f:
                raw_text = f.read()
            break
        except UnicodeDecodeError:
            continue
    if raw_text is None:
        return []
    sample = raw_text[:2048]
    delim = ';' if sample.count(';') > sample.count(',') else ','
    reader = csv.reader(raw_text.splitlines(), delimiter=delim)
    return [[c.strip() for c in row] for row in reader if any(c.strip() for c in row)]


def _limpiar_titulo_moodle(raw_header):
    s = (raw_header or '').strip()
    # Quitar sufijos típicos de Moodle como (Real), (Porcentaje), (Letra)
    s = re.sub(r'\s*\((Real|Porcentaje|Percentage|Letra|Letter)\)\s*$', '', s, flags=re.IGNORECASE).strip()
    # Limpiar "Foro:Valoración para Foro: ..." -> "Foro: ..."
    s = re.sub(r'^Foro\s*:\s*Valoraci[oó]n\s+para\s+Foro\s*:\s*', 'Foro: ', s, flags=re.IGNORECASE).strip()
    # Quitar prefijos duplicados como "Examen:Examen ..." o "Cuestionario:Cuestionario ..."
    s = re.sub(r'^(Examen|Cuestionario|Tarea|Actividad|Quiz)\s*:\s*(?=\1\b)', '', s, flags=re.IGNORECASE).strip()
    # Si queda "Tarea: ...", limpiarlo de forma legible
    s = re.sub(r'^(Tarea|Actividad)\s*:\s*', '', s, flags=re.IGNORECASE).strip()
    return s or raw_header


def _parse_numero_moodle(val):
    if val is None:
        return None
    s = str(val).strip()
    if not s or s in ('-', '—', 'N/A', 'NP', 'Sin calificar'):
        return None
    # Soportar coma decimal (ej. "32,5") o porcentaje ("85 %")
    s_clean = s.replace('%', '').replace(',', '.').strip()
    try:
        return round(float(s_clean), 2)
    except ValueError:
        return None


def parsear_calificaciones_moodle(file_path, filename=''):
    """
    Lee una exportación del libro de calificaciones de Moodle (.ods, .xlsx o .csv).
    Detecta columnas de identidad (Nombre, Apellido(s), Número de ID, Email) y todas las columnas de puntaje.
    """
    ext = os.path.splitext(filename or file_path)[1].lower()
    if ext == '.ods':
        rows = _leer_filas_ods(file_path)
    elif ext == '.xlsx':
        rows = _leer_filas_xlsx(file_path)
    elif ext == '.csv':
        rows = _leer_filas_csv(file_path)
    else:
        # Autodetectar por contenido ZIP (ods vs xlsx) o texto CSV
        if zipfile.is_zipfile(file_path):
            with zipfile.ZipFile(file_path, 'r') as z:
                names = set(z.namelist())
            rows = _leer_filas_ods(file_path) if 'content.xml' in names else _leer_filas_xlsx(file_path)
        else:
            rows = _leer_filas_csv(file_path)

    if len(rows) < 2:
        raise ValueError('El archivo no contiene suficientes filas con calificaciones.')

    headers = rows[0]
    meta_keywords = (
        'NOMBRE', 'APELLIDO', 'FIRST NAME', 'LAST NAME', 'SURNAME',
        'NÚMERO DE ID', 'NUMERO DE ID', 'ID NUMBER', 'MATRICULA', 'MATRÍCULA',
        'INSTITUCIÓN', 'INSTITUCION', 'INSTITUTION', 'DEPARTAMENTO', 'DEPARTMENT',
        'DIRECCIÓN EMAIL', 'DIRECCION EMAIL', 'EMAIL', 'CORREO',
        'ÚLTIMO DESCARGADO', 'ULTIMO DESCARGADO', 'LAST DOWNLOADED',
        'TOTAL DEL CURSO', 'COURSE TOTAL', 'TOTAL DE LA CATEGOR', 'CATEGORY TOTAL'
    )

    col_nombre = None
    col_apellido = None
    col_id = None
    col_email = None
    grade_cols = []

    for idx, h in enumerate(headers):
        hu = (h or '').strip().upper()
        if not hu:
            continue
        if hu in ('NOMBRE', 'FIRST NAME', 'NOMBRE(S)', 'NOMBRE COMPLETO') and col_nombre is None:
            col_nombre = idx
        elif any(k in hu for k in ('APELLIDO', 'LAST NAME', 'SURNAME')) and col_apellido is None:
            col_apellido = idx
        elif any(k in hu for k in ('NÚMERO DE ID', 'NUMERO DE ID', 'ID NUMBER', 'MATRICULA', 'MATRÍCULA')) and col_id is None:
            col_id = idx
        elif any(k in hu for k in ('EMAIL', 'CORREO')) and col_email is None:
            col_email = idx
        elif not any(k in hu for k in meta_keywords):
            clean_title = _limpiar_titulo_moodle(h)
            es_examen = any(k in hu for k in ('EXAMEN', 'CUESTIONARIO', 'QUIZ', 'TEST', 'EVALUACI'))
            grade_cols.append({
                'col_idx': idx,
                'header_raw': h,
                'titulo': clean_title,
                'tipo': 'examen' if es_examen else 'tarea',
            })

    if not grade_cols:
        raise ValueError('No se encontraron columnas de calificaciones en el archivo de Moodle.')

    # Extraer filas de estudiantes
    filas_alumnos = []
    for r in rows[1:]:
        nombre_part = r[col_nombre].strip() if (col_nombre is not None and col_nombre < len(r)) else ''
        apellido_part = r[col_apellido].strip() if (col_apellido is not None and col_apellido < len(r)) else ''
        full_name = ' '.join(f"{nombre_part} {apellido_part}".split())
        id_val = r[col_id].strip() if (col_id is not None and col_id < len(r)) else ''
        email_val = r[col_email].strip() if (col_email is not None and col_email < len(r)) else ''

        if not full_name and not email_val and not id_val:
            continue

        # Extraer matrícula desde Número de ID o prefijo del correo institucional (ej. 250204031@escarcega.tecnm.mx)
        matricula_candidata = id_val
        if not matricula_candidata and '@' in email_val:
            prefix = email_val.split('@')[0].strip()
            if re.match(r'^[A-Za-z0-9\-]{5,}$', prefix):
                matricula_candidata = prefix

        scores_by_col = {}
        for gc in grade_cols:
            c_idx = gc['col_idx']
            raw_v = r[c_idx].strip() if c_idx < len(r) else ''
            scores_by_col[c_idx] = {
                'raw': raw_v,
                'valor': _parse_numero_moodle(raw_v),
            }

        filas_alumnos.append({
            'nombre_moodle': full_name,
            'nombre_oficial': ' '.join(f"{apellido_part} {nombre_part}".split()).upper() if apellido_part else full_name.upper(),
            'email': email_val,
            'matricula_candidata': matricula_candidata,
            'scores': scores_by_col,
        })

    # Calcular puntaje máximo observado por cada columna
    columnas_out = []
    for gc in grade_cols:
        c_idx = gc['col_idx']
        vals = [f['scores'][c_idx]['valor'] for f in filas_alumnos if f['scores'][c_idx]['valor'] is not None]
        max_obs = max(vals) if vals else 100.0
        # Sugerencia limpia (si es entero o decimal limpio)
        max_sugerido = int(max_obs) if float(max_obs).is_integer() else round(max_obs, 2)
        if max_sugerido <= 0:
            max_sugerido = 100
        columnas_out.append({
            'col_idx': c_idx,
            'header_raw': gc['header_raw'],
            'titulo': gc['titulo'],
            'tipo': gc['tipo'],
            'max_detectado': max_sugerido,
            'con_nota': len(vals),
            'sin_nota': len(filas_alumnos) - len(vals),
        })

    return {
        'columnas': columnas_out,
        'filas': filas_alumnos,
    }


def previsualizar_moodle_para_unidad(file_path, filename, unidad_id):
    """
    Parsea un archivo de Moodle (.ods/.xlsx/.csv) y empareja cada fila con los alumnos del grupo de la unidad.
    """
    parsed = parsear_calificaciones_moodle(file_path, filename)

    conn = get_connection()
    cur = conn.cursor()
    cur.execute("""
        SELECT u.id, c.grupo_id, g.codigo as grupo_codigo, m.nombre as materia_nombre
        FROM unidades u
        JOIN cursos c ON u.curso_id = c.id
        JOIN grupos g ON c.grupo_id = g.id
        JOIN materias m ON c.materia_id = m.id
        WHERE u.id = ?
    """, (unidad_id,))
    u_row = cur.fetchone()
    if not u_row:
        conn.close()
        raise ValueError(f"Unidad ID {unidad_id} no encontrada")

    cur.execute("""
        SELECT e.id, e.matricula, e.nombre_completo, ge.numero_lista
        FROM grupo_estudiantes ge
        JOIN estudiantes e ON ge.estudiante_id = e.id
        WHERE ge.grupo_id = ?
        ORDER BY ge.numero_lista ASC, e.nombre_completo ASC
    """, (u_row['grupo_id'],))
    alumnos = [dict(r) for r in cur.fetchall()]
    conn.close()

    by_matricula = {str(a['matricula']).strip().upper(): a for a in alumnos}

    registros_emparejados = []
    no_encontrados = []

    for fila in parsed['filas']:
        al = None
        mat_cand = (fila['matricula_candidata'] or '').strip().upper()
        if mat_cand and mat_cand in by_matricula:
            al = by_matricula[mat_cand]
        if not al and fila['nombre_moodle']:
            al, _ = _match_student(fila['nombre_moodle'], alumnos)

        if not al:
            no_encontrados.append(f"{fila['nombre_moodle']} ({fila['email'] or fila['matricula_candidata']})")
            continue

        registros_emparejados.append({
            'estudiante_id': al['id'],
            'numero_lista': al['numero_lista'],
            'matricula': al['matricula'],
            'nombre_completo': al['nombre_completo'],
            'scores': {str(k): v for k, v in fila['scores'].items()},
        })

    registros_emparejados.sort(key=lambda x: (x['numero_lista'] or 999, x['nombre_completo']))

    return {
        'unidad_id': unidad_id,
        'grupo_codigo': u_row['grupo_codigo'],
        'total_alumnos_grupo': len(alumnos),
        'emparejados': len(registros_emparejados),
        'no_encontrados': no_encontrados,
        'columnas': parsed['columnas'],
        'registros': registros_emparejados,
    }


def importar_moodle_confirmado(unidad_id, titulo, tipo, puntos_moodle, puntos_destino, marcar_guion_cero, registros):
    """
    Crea (o actualiza si se indica) una actividad/examen en la unidad e inserta las calificaciones de Moodle,
    aplicando escala proporcional si puntos_destino != puntos_moodle.
    """
    puntos_moodle_f = float(puntos_moodle or 100.0)
    puntos_destino_f = float(puntos_destino or puntos_moodle_f)
    if puntos_moodle_f <= 0 or puntos_destino_f <= 0:
        raise ValueError('Los puntajes deben ser mayores que 0')

    tipo_clean = 'examen' if tipo == 'examen' else 'tarea'
    escala = puntos_destino_f / puntos_moodle_f

    conn = get_connection()
    cur = conn.cursor()

    cur.execute(
        "INSERT INTO tareas (unidad_id, titulo, descripcion, tipo, ponderacion, puntos_maximos) VALUES (?, ?, ?, ?, ?, ?)",
        (unidad_id, titulo.strip(), 'Importado desde Moodle', tipo_clean, puntos_destino_f, puntos_destino_f)
    )
    tarea_id = cur.lastrowid

    importados = 0
    sin_presentar = 0

    for reg in registros:
        est_id = int(reg['estudiante_id'])
        val = reg.get('valor')
        if val is not None and val != '':
            nota_final = round(float(val) * escala, 2)
            estado = 'calificado'
            obs = ''
            importados += 1
        elif marcar_guion_cero:
            nota_final = 0.0
            estado = 'no_entrego'
            obs = 'No presentó en Moodle'
            sin_presentar += 1
        else:
            nota_final = None
            estado = 'pendiente'
            obs = ''
            sin_presentar += 1

        cur.execute("""
            INSERT INTO entregas (tarea_id, estudiante_id, moodle_folder, pdf_filename, total_paginas, calificacion, observaciones, estado, fecha_calificacion)
            VALUES (?, ?, 'MOODLE_IMPORT', 'Calificación importada de Moodle', 0, ?, ?, ?, datetime('now', 'localtime'))
            ON CONFLICT(tarea_id, estudiante_id) DO UPDATE SET
                calificacion = excluded.calificacion,
                observaciones = excluded.observaciones,
                estado = excluded.estado,
                fecha_calificacion = excluded.fecha_calificacion
        """, (tarea_id, est_id, nota_final, obs, estado))

    conn.commit()
    conn.close()

    return {
        'tarea_id': tarea_id,
        'unidad_id': unidad_id,
        'titulo': titulo.strip(),
        'tipo': tipo_clean,
        'puntos_maximos': puntos_destino_f,
        'importados': importados,
        'sin_presentar': sin_presentar,
    }


def _detectar_separador_unidad_moodle(header_raw, titulo_clean):
    """
    Detecta columnas de resumen por tema/unidad en Moodle:
    ej. 'Total TEMA 1 (Real)', 'Total Unidad 2 (Real)', 'Total U3'.
    Retorna el número entero de unidad si es un total de tema/unidad, o None si es una actividad real.
    """
    for txt in (titulo_clean or '', header_raw or ''):
        m = re.search(r'\bTOTAL\s+(?:DEL?\s+)?(?:TEMA|UNIDAD|U)\s*\.?\s*(\d+)\b', txt.strip(), flags=re.IGNORECASE)
        if m:
            return int(m.group(1))
    return None


def previsualizar_curso_moodle(file_path, filename, curso_id):
    """
    Parsea un libro completo de calificaciones de Moodle (.ods/.xlsx/.csv),
    agrupa automáticamente las actividades por Unidad usando los separadores 'Total TEMA N'
    (descartando las columnas de totales para no arrastrar asistencias ocultas),
    marca columnas de Asistencia como excluidas por defecto y empareja alumnos contra el grupo del curso.
    """
    parsed = parsear_calificaciones_moodle(file_path, filename)

    conn = get_connection()
    cur = conn.cursor()
    cur.execute("""
        SELECT c.id, c.grupo_id, c.periodo, g.codigo as grupo_codigo,
               m.nombre as materia_nombre, m.codigo as materia_codigo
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
        SELECT u.id, u.numero, u.nombre,
               (SELECT COUNT(*) FROM tareas t WHERE t.unidad_id = u.id) as total_tareas
        FROM unidades u
        WHERE u.curso_id = ?
        ORDER BY u.numero ASC, u.id ASC
    """, (curso_id,))
    unidades_bd = {int(r['numero']): dict(r) for r in cur.fetchall()}

    cur.execute("""
        SELECT e.id, e.matricula, e.nombre_completo, ge.numero_lista
        FROM grupo_estudiantes ge
        JOIN estudiantes e ON ge.estudiante_id = e.id
        WHERE ge.grupo_id = ?
        ORDER BY ge.numero_lista ASC, e.nombre_completo ASC
    """, (curso['grupo_id'],))
    alumnos_bd = [dict(r) for r in cur.fetchall()]
    conn.close()

    # 1. Agrupar columnas en unidades usando 'Total TEMA N' / 'Total Unidad N' como separadores
    unidades_detectadas = []
    bloque_actual = []
    totales_ignorados = []
    usados_nums = set()

    def _build_actividad(col):
        hu = (col['header_raw'] or '').upper()
        es_asist = any(k in hu for k in ('ASISTENCIA', 'ATTENDANCE', 'INASISTENCIA'))
        return {
            'col_idx': col['col_idx'],
            'header_raw': col['header_raw'],
            'titulo': col['titulo'],
            'tipo': col['tipo'],
            'puntos_maximos': col['max_detectado'],
            'max_detectado': col['max_detectado'],
            'con_nota': col['con_nota'],
            'sin_nota': col['sin_nota'],
            'es_asistencia': es_asist,
            'incluir': not es_asist,
        }

    for col in parsed['columnas']:
        u_num = _detectar_separador_unidad_moodle(col['header_raw'], col['titulo'])
        if u_num is not None:
            totales_ignorados.append(col['header_raw'])
            if bloque_actual:
                existente = unidades_bd.get(u_num)
                suma_act = round(sum(a['puntos_maximos'] for a in bloque_actual if a['incluir']), 2)
                restante = round(100.0 - suma_act, 2)
                asist_sug = restante if (0 < restante <= 30) else 0
                unidades_detectadas.append({
                    'numero': u_num,
                    'nombre': existente['nombre'] if existente else f"Unidad {u_num}",
                    'existe_en_bd': bool(existente),
                    'unidad_id_bd': existente['id'] if existente else None,
                    'tareas_existentes_bd': existente['total_tareas'] if existente else 0,
                    'incluir': True,
                    'suma_puntos': suma_act,
                    'asistencia_sugerida': asist_sug,
                    'actividades': bloque_actual,
                })
                usados_nums.add(u_num)
                bloque_actual = []
            continue

        # Ignorar también totales genéricos de categoría que no traigan número
        if re.match(r'^TOTAL\b', (col['titulo'] or '').strip(), flags=re.IGNORECASE):
            totales_ignorados.append(col['header_raw'])
            continue

        bloque_actual.append(_build_actividad(col))

    if bloque_actual:
        nxt_num = (max(usados_nums) + 1) if usados_nums else 1
        existente = unidades_bd.get(nxt_num)
        suma_act = round(sum(a['puntos_maximos'] for a in bloque_actual if a['incluir']), 2)
        restante = round(100.0 - suma_act, 2)
        asist_sug = restante if (0 < restante <= 30) else 0
        unidades_detectadas.append({
            'numero': nxt_num,
            'nombre': existente['nombre'] if existente else f"Unidad {nxt_num}",
            'existe_en_bd': bool(existente),
            'unidad_id_bd': existente['id'] if existente else None,
            'tareas_existentes_bd': existente['total_tareas'] if existente else 0,
            'incluir': True,
            'suma_puntos': suma_act,
            'asistencia_sugerida': asist_sug,
            'actividades': bloque_actual,
        })

    # 2. Emparejar alumnos contra el grupo actual (y preparar alta automática para faltantes)
    by_matricula = {str(a['matricula']).strip().upper(): a for a in alumnos_bd}
    registros = []
    emparejados_count = 0
    nuevos_count = 0

    for fila in parsed['filas']:
        al = None
        metodo = 'nuevo'
        mat_cand = (fila['matricula_candidata'] or '').strip().upper()
        if mat_cand and mat_cand in by_matricula:
            al = by_matricula[mat_cand]
            metodo = 'matricula'
        if not al and fila['nombre_moodle'] and alumnos_bd:
            al, _ = _match_student(fila['nombre_moodle'], alumnos_bd)
            if al:
                metodo = 'nombre'

        scores_clean = {str(k): v['valor'] for k, v in fila['scores'].items()}

        if al:
            emparejados_count += 1
            registros.append({
                'estudiante_id': al['id'],
                'matched': True,
                'metodo': metodo,
                'numero_lista': al['numero_lista'],
                'matricula': al['matricula'],
                'nombre_completo': al['nombre_completo'],
                'email': fila['email'],
                'scores': scores_clean,
            })
        else:
            nuevos_count += 1
            registros.append({
                'estudiante_id': None,
                'matched': False,
                'metodo': 'nuevo',
                'numero_lista': None,
                'matricula': mat_cand,
                'nombre_completo': fila.get('nombre_oficial') or fila['nombre_moodle'].upper(),
                'email': fila['email'],
                'scores': scores_clean,
            })

    return {
        'curso': dict(curso),
        'total_alumnos_grupo': len(alumnos_bd),
        'total_alumnos_archivo': len(registros),
        'emparejados': emparejados_count,
        'nuevos_detectados': nuevos_count,
        'totales_ignorados': totales_ignorados,
        'unidades': unidades_detectadas,
        'registros': registros,
    }


def importar_curso_moodle_confirmado(curso_id,
                                     unidades_plan,
                                     registros,
                                     agregar_faltantes=True,
                                     marcar_guion_cero=True,
                                     configurar_asistencia=False,
                                     actualizar_existentes=True):
    """
    Importa en una sola transacción todas las unidades, actividades y calificaciones
    de un curso completo de Moodle (sin sobreescribir sesiones de asistencia).
    Opcionalmente da de alta en el grupo a los alumnos nuevos del archivo.
    """
    if not unidades_plan:
        raise ValueError('No hay unidades seleccionadas para importar.')
    if not registros:
        raise ValueError('No hay registros de estudiantes para importar.')

    conn = get_connection()
    cur = conn.cursor()

    cur.execute("SELECT id, grupo_id FROM cursos WHERE id = ?", (curso_id,))
    curso = cur.fetchone()
    if not curso:
        conn.close()
        raise ValueError(f"Curso ID {curso_id} no encontrado")
    grupo_id = curso['grupo_id']

    # 1. Resolver o dar de alta alumnos faltantes
    cur.execute("SELECT COALESCE(MAX(numero_lista), 0) as mx FROM grupo_estudiantes WHERE grupo_id = ?", (grupo_id,))
    next_num_lista = int(cur.fetchone()['mx'] or 0) + 1

    alumnos_agregados = 0
    registros_resueltos = []

    for reg in registros:
        est_id = reg.get('estudiante_id')
        if est_id:
            registros_resueltos.append((int(est_id), reg.get('scores') or {}))
            continue

        if not agregar_faltantes:
            continue

        mat = (reg.get('matricula') or '').strip()
        nom = ' '.join((reg.get('nombre_completo') or '').strip().split()).upper()
        if not mat or not nom:
            continue

        cur.execute("""
            INSERT INTO estudiantes (matricula, nombre_completo)
            VALUES (?, ?)
            ON CONFLICT(matricula) DO UPDATE SET nombre_completo = excluded.nombre_completo
        """, (mat, nom))
        cur.execute("SELECT id FROM estudiantes WHERE matricula = ?", (mat,))
        new_est_id = int(cur.fetchone()['id'])

        cur.execute(
            "SELECT 1 FROM grupo_estudiantes WHERE grupo_id = ? AND estudiante_id = ?",
            (grupo_id, new_est_id)
        )
        if not cur.fetchone():
            cur.execute(
                "INSERT INTO grupo_estudiantes (grupo_id, estudiante_id, numero_lista) VALUES (?, ?, ?)",
                (grupo_id, new_est_id, next_num_lista)
            )
            next_num_lista += 1
            alumnos_agregados += 1

        registros_resueltos.append((new_est_id, reg.get('scores') or {}))

    if not registros_resueltos:
        conn.close()
        raise ValueError('Ningún alumno pudo vincularse al grupo. Activa "Agregar alumnos faltantes al grupo" o importa la lista del grupo primero.')

    # 2. Crear/reutilizar unidades, tareas y guardar calificaciones
    unidades_creadas = 0
    unidades_reutilizadas = 0
    tareas_creadas = 0
    tareas_actualizadas = 0
    calificaciones_guardadas = 0
    sin_entregar = 0

    for u_item in unidades_plan:
        if not u_item.get('incluir', True):
            continue
        actividades = [a for a in (u_item.get('actividades') or []) if a.get('incluir', True)]
        if not actividades:
            continue

        u_num = int(u_item['numero'])
        u_nom = (u_item.get('nombre') or f"Unidad {u_num}").strip()
        asist_pts_sug = float(u_item.get('asistencia_sugerida') or 0.0)

        cur.execute("SELECT id FROM unidades WHERE curso_id = ? AND numero = ?", (curso_id, u_num))
        u_row = cur.fetchone()
        if u_row:
            unidad_id = int(u_row['id'])
            unidades_reutilizadas += 1
            if configurar_asistencia and asist_pts_sug > 0:
                cur.execute("UPDATE unidades SET asistencia_puntos = ? WHERE id = ?", (asist_pts_sug, unidad_id))
        else:
            asist_init = asist_pts_sug if (configurar_asistencia and asist_pts_sug > 0) else 0.0
            cur.execute(
                "INSERT INTO unidades (curso_id, numero, nombre, asistencia_puntos, asistencia_regla) VALUES (?, ?, ?, ?, 'proporcional')",
                (curso_id, u_num, u_nom, asist_init)
            )
            unidad_id = int(cur.lastrowid)
            unidades_creadas += 1

        # Mapa de tareas existentes por título en minúsculas para idempotencia
        cur.execute("SELECT id, titulo FROM tareas WHERE unidad_id = ?", (unidad_id,))
        tareas_existentes = {r['titulo'].strip().lower(): int(r['id']) for r in cur.fetchall()}

        for act in actividades:
            col_key = str(act['col_idx'])
            titulo = (act.get('titulo') or 'Actividad Moodle').strip()
            tipo = 'examen' if act.get('tipo') == 'examen' else 'tarea'
            pts_max = float(act.get('puntos_maximos') or 100.0)
            if pts_max <= 0:
                pts_max = 100.0

            existing_tid = tareas_existentes.get(titulo.lower()) if actualizar_existentes else None
            if existing_tid:
                tarea_id = existing_tid
                cur.execute(
                    "UPDATE tareas SET tipo = ?, ponderacion = ?, puntos_maximos = ? WHERE id = ?",
                    (tipo, pts_max, pts_max, tarea_id)
                )
                tareas_actualizadas += 1
            else:
                cur.execute(
                    "INSERT INTO tareas (unidad_id, titulo, descripcion, tipo, ponderacion, puntos_maximos) VALUES (?, ?, ?, ?, ?, ?)",
                    (unidad_id, titulo, 'Importado de curso Moodle', tipo, pts_max, pts_max)
                )
                tarea_id = int(cur.lastrowid)
                tareas_existentes[titulo.lower()] = tarea_id
                tareas_creadas += 1

            for est_id, scores_map in registros_resueltos:
                val = scores_map.get(col_key)
                if val is not None and val != '':
                    nota_final = round(float(val), 2)
                    estado = 'calificado'
                    obs = ''
                    calificaciones_guardadas += 1
                elif marcar_guion_cero:
                    nota_final = 0.0
                    estado = 'no_entrego'
                    obs = 'No presentó en Moodle'
                    sin_entregar += 1
                else:
                    nota_final = None
                    estado = 'pendiente'
                    obs = ''
                    sin_entregar += 1

                cur.execute("""
                    INSERT INTO entregas (tarea_id, estudiante_id, moodle_folder, pdf_filename, total_paginas, calificacion, observaciones, estado, fecha_calificacion)
                    VALUES (?, ?, 'MOODLE_IMPORT', 'Calificación importada de Moodle', 0, ?, ?, ?, datetime('now', 'localtime'))
                    ON CONFLICT(tarea_id, estudiante_id) DO UPDATE SET
                        calificacion = excluded.calificacion,
                        observaciones = excluded.observaciones,
                        estado = excluded.estado,
                        fecha_calificacion = excluded.fecha_calificacion
                """, (tarea_id, est_id, nota_final, obs, estado))

    conn.commit()
    conn.close()

    return {
        'curso_id': curso_id,
        'alumnos_agregados': alumnos_agregados,
        'alumnos_procesados': len(registros_resueltos),
        'unidades_creadas': unidades_creadas,
        'unidades_reutilizadas': unidades_reutilizadas,
        'tareas_creadas': tareas_creadas,
        'tareas_actualizadas': tareas_actualizadas,
        'calificaciones_guardadas': calificaciones_guardadas,
        'sin_entregar': sin_entregar,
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

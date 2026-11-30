import os
import re
import glob
import zipfile
import subprocess
import openpyxl
from db import get_connection

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
STORAGE_DIR = os.path.join(BASE_DIR, 'storage')
STATIC_DIR = os.path.join(BASE_DIR, 'static')
RENDERS_DIR = os.path.join(STATIC_DIR, 'renders')

os.makedirs(STORAGE_DIR, exist_ok=True)
os.makedirs(RENDERS_DIR, exist_ok=True)

def normalize_tokens(text):
    text = text.upper()
    text = re.sub(r'[ÁÀÄÂ]', 'A', text)
    text = re.sub(r'[ÉÈËÊ]', 'E', text)
    text = re.sub(r'[ÍÌÏÎ]', 'I', text)
    text = re.sub(r'[ÓÒÖÔ]', 'O', text)
    text = re.sub(r'[ÚÙÜÛ]', 'U', text)
    text = re.sub(r'[Ñ]', 'N', text)
    return set(re.findall(r'\b[A-Z]+\b', text))

def importar_alumnos_desde_excel(excel_path, materia_nombre="Métodos Numéricos", grupo_codigo="ISMA-3", periodo="Agosto 2026 - Enero 2027"):
    conn = get_connection()
    cur = conn.cursor()
    
    # Asegurar materia
    cur.execute("INSERT OR IGNORE INTO materias (codigo, nombre) VALUES (?, ?)", ('SCC-1017', materia_nombre))
    cur.execute("SELECT id FROM materias WHERE nombre = ?", (materia_nombre,))
    materia_id = cur.fetchone()['id']
    
    # Asegurar grupo
    cur.execute("INSERT OR IGNORE INTO grupos (materia_id, codigo, periodo) VALUES (?, ?, ?)", (materia_id, grupo_codigo, periodo))
    cur.execute("SELECT id FROM grupos WHERE materia_id = ? AND codigo = ?", (materia_id, grupo_codigo))
    grupo_id = cur.fetchone()['id']
    
    # Leer alumnos de Excel
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb.active
    
    alumnos_cargados = 0
    for r in range(14, 54):
        num = ws.cell(r, 1).value
        mat = ws.cell(r, 2).value
        nom = ws.cell(r, 3).value
        if nom and mat:
            mat_str = str(mat).strip()
            nom_str = str(nom).strip()
            num_int = int(num) if num else None
            
            # Insertar estudiante
            cur.execute("""
                INSERT INTO estudiantes (matricula, nombre_completo) 
                VALUES (?, ?) 
                ON CONFLICT(matricula) DO UPDATE SET nombre_completo = excluded.nombre_completo
            """, (mat_str, nom_str))
            
            cur.execute("SELECT id FROM estudiantes WHERE matricula = ?", (mat_str,))
            est_id = cur.fetchone()['id']
            
            # Asociar a grupo
            cur.execute("""
                INSERT OR REPLACE INTO grupo_estudiantes (grupo_id, estudiante_id, numero_lista)
                VALUES (?, ?, ?)
            """, (grupo_id, est_id, num_int))
            alumnos_cargados += 1
            
    conn.commit()
    conn.close()
    return grupo_id, alumnos_cargados

def procesar_zip_tarea(zip_path, grupo_id, unidad_num=1, titulo_tarea="Problemario de Métodos (AE1, CD1.1)", puntos_maximos=100.0):
    conn = get_connection()
    cur = conn.cursor()
    
    # Asegurar unidad
    cur.execute("INSERT OR IGNORE INTO unidades (grupo_id, numero, nombre) VALUES (?, ?, ?)", 
                (grupo_id, unidad_num, f'Unidad {unidad_num}'))
    cur.execute("SELECT id FROM unidades WHERE grupo_id = ? AND numero = ?", (grupo_id, unidad_num))
    unidad_id = cur.fetchone()['id']
    
    # Asegurar tarea
    cur.execute("SELECT id FROM tareas WHERE unidad_id = ? AND titulo = ?", (unidad_id, titulo_tarea))
    row_t = cur.fetchone()
    if row_t:
        tarea_id = row_t['id']
    else:
        cur.execute("INSERT INTO tareas (unidad_id, titulo, puntos_maximos) VALUES (?, ?, ?)", 
                    (unidad_id, titulo_tarea, puntos_maximos))
        tarea_id = cur.lastrowid
        
    # Obtener alumnos del grupo
    cur.execute("""
        SELECT e.id, e.matricula, e.nombre_completo, ge.numero_lista 
        FROM estudiantes e
        JOIN grupo_estudiantes ge ON e.id = ge.estudiante_id
        WHERE ge.grupo_id = ?
        ORDER BY ge.numero_lista ASC
    """, (grupo_id,))
    alumnos = [dict(r) for r in cur.fetchall()]
    
    # Extraer ZIP en storage/tareas/<tarea_id>
    tarea_storage = os.path.join(STORAGE_DIR, f'tarea_{tarea_id}')
    os.makedirs(tarea_storage, exist_ok=True)
    
    with zipfile.ZipFile(zip_path, 'r') as z:
        z.extractall(tarea_storage)
        
    # Identificar carpetas en el ZIP extraído
    folders = [f for f in os.listdir(tarea_storage) if os.path.isdir(os.path.join(tarea_storage, f))]
    
    # Renderizado y guardado de entregas
    tarea_renders_dir = os.path.join(RENDERS_DIR, f'tarea_{tarea_id}')
    os.makedirs(tarea_renders_dir, exist_ok=True)
    
    entregas_procesadas = 0
    alumnos_con_entrega = set()
    
    for f in folders:
        # Extraer nombre del estudiante del folder Moodle
        moodle_name = re.sub(r'_\d+_assignsubmission_file.*', '', f).strip()
        f_tokens = normalize_tokens(moodle_name)
        
        # Buscar el mejor match en los alumnos del grupo
        best_alumno = None
        best_score = 0
        for al in alumnos:
            e_tokens = normalize_tokens(al['nombre_completo'])
            common = f_tokens.intersection(e_tokens)
            score = len(common) / max(len(f_tokens), len(e_tokens))
            if score > best_score:
                best_score = score
                best_alumno = al
                
        if best_alumno and best_score >= 0.5:
            est_id = best_alumno['id']
            alumnos_con_entrega.add(est_id)
            folder_path = os.path.join(tarea_storage, f)
            
            # Buscar el archivo PDF en la carpeta del alumno
            pdfs = [p for p in os.listdir(folder_path) if p.lower().endswith('.pdf')]
            if not pdfs:
                continue
                
            pdf_file = pdfs[0]
            pdf_path = os.path.join(folder_path, pdf_file)
            
            # Directorio para los renders de este alumno
            student_render_dir = os.path.join(tarea_renders_dir, f'est_{est_id}')
            os.makedirs(student_render_dir, exist_ok=True)
            
            # Limpiar renders previos si existen
            for old_img in glob.glob(os.path.join(student_render_dir, 'page_*.png')):
                os.remove(old_img)
                
            # Renderizar con pdftoppm (-png, -r 130 para resolución óptima y ligera)
            prefix = os.path.join(student_render_dir, 'page')
            cmd = ['pdftoppm', '-png', '-r', '130', pdf_path, prefix]
            res = subprocess.run(cmd, capture_output=True)
            
            # Contar páginas generadas y normalizar nombres
            generated_pages = sorted(glob.glob(os.path.join(student_render_dir, 'page-*.png')))
            total_paginas = len(generated_pages)
            
            # Renombrar page-1.png -> page_001.png para orden natural perfecto
            for idx, p_path in enumerate(generated_pages, 1):
                clean_target = os.path.join(student_render_dir, f'page_{idx:03d}.png')
                os.rename(p_path, clean_target)
                
            # Registrar entrega en la BD
            cur.execute("""
                INSERT INTO entregas (tarea_id, estudiante_id, moodle_folder, pdf_filename, total_paginas, estado)
                VALUES (?, ?, ?, ?, ?, 'pendiente')
                ON CONFLICT(tarea_id, estudiante_id) DO UPDATE SET
                    moodle_folder = excluded.moodle_folder,
                    pdf_filename = excluded.pdf_filename,
                    total_paginas = excluded.total_paginas
            """, (tarea_id, est_id, f, pdf_file, total_paginas))
            entregas_procesadas += 1
            print(f"[{best_alumno['numero_lista']:2d}] {best_alumno['nombre_completo']}: {total_paginas} págs renderizadas ({pdf_file})")

    # Registrar a los alumnos que NO entregaron
    for al in alumnos:
        if al['id'] not in alumnos_con_entrega:
            cur.execute("""
                INSERT OR IGNORE INTO entregas (tarea_id, estudiante_id, moodle_folder, pdf_filename, total_paginas, estado, calificacion)
                VALUES (?, ?, 'NO_ENTREGO', 'Sin entrega', 0, 'no_entrego', 0.0)
            """, (tarea_id, al['id']))
            print(f"[{al['numero_lista']:2d}] {al['nombre_completo']}: SIN ENTREGA")

    conn.commit()
    conn.close()
    return tarea_id, entregas_procesadas, len(alumnos)

if __name__ == '__main__':
    import argparse
    parser = argparse.ArgumentParser(description="ScrollGrade Ingest Engine - Procesa entregas ZIP y listas Excel")
    parser.add_argument('--zip', type=str, help='Ruta al archivo .zip descargado de Moodle/Classroom')
    parser.add_argument('--excel', type=str, help='Ruta a la lista de asistencia/calificaciones Excel (.xlsx)')
    parser.add_argument('--materia', type=str, default='Métodos Numéricos', help='Nombre de la asignatura')
    parser.add_argument('--grupo', type=str, default='ISMA-3', help='Código del grupo')
    parser.add_argument('--unidad', type=int, default=1, help='Número de unidad')
    parser.add_argument('--tarea', type=str, default='Problemario de Métodos (AE1, CD1.1)', help='Título de la tarea')
    parser.add_argument('--puntos', type=float, default=100.0, help='Puntos máximos')
    
    args = parser.parse_args()

    excel_path = args.excel or os.path.join(os.path.dirname(BASE_DIR), 'plantilla_base.xlsx')
    zip_path = args.zip or '/home/hesiquio/.gemini/antigravity/brain/72e3afa5-6488-4fcc-8a03-8f8bdc7c9259/.user_uploaded/media_1796078853013_6353a4ba.zip'
    
    if os.path.exists(excel_path):
        print(f"1. Importando alumnos desde {excel_path}...")
        grupo_id, num_al = importar_alumnos_desde_excel(excel_path, materia_nombre=args.materia, grupo_codigo=args.grupo)
        print(f"-> Grupo cargado (ID: {grupo_id}) con {num_al} alumnos.\n")
    else:
        print(f"Aviso: Archivo Excel no encontrado en {excel_path}. Usando grupo ID 1 existente.")
        grupo_id = 1

    if os.path.exists(zip_path):
        print(f"2. Procesando Zip de entregas ({zip_path})...")
        t_id, entr_proc, total_al = procesar_zip_tarea(zip_path, grupo_id, unidad_num=args.unidad, titulo_tarea=args.tarea, puntos_maximos=args.puntos)
        print(f"\n-> Tarea ID: {t_id} procesada exitosamente. Entregas: {entr_proc}/{total_al}")
    else:
        print(f"Aviso: Archivo ZIP no encontrado en {zip_path}.")

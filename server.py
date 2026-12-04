import os
import re
import json
import shutil
import secrets
import tempfile
import mimetypes
import sqlite3
import unicodedata
from decimal import Decimal, ROUND_HALF_UP
from http.cookies import SimpleCookie
from urllib.parse import urlparse, parse_qs, unquote, quote
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler

from db import get_connection, init_db, hash_password, verify_password, BASE_DIR
from exportador import (
    generar_excel_unidad,
    convertir_xlsx_a_pdf,
    sugerir_fechas_desde_sesiones,
    generar_csv_moodle,
    generar_csv_sitse,
    generar_asistencia_sitse,
)
from ingest import (
    STORAGE_DIR,
    RENDERS_DIR,
    importar_alumnos_excel_a_grupo,
    importar_alumnos_texto_a_grupo,
    procesar_zip_en_tarea,
    importar_asistencia_excel_a_unidad,
    importar_asistencia_texto_a_unidad,
    calcular_puntaje_asistencia,
    ASISTENCIA_PESO,
    previsualizar_moodle_para_unidad,
    importar_moodle_confirmado,
    previsualizar_curso_moodle,
    importar_curso_moodle_confirmado,
)

PORT = int(os.environ.get('SCROLLGRADE_PORT', '8085'))
STATIC_DIR = os.path.join(BASE_DIR, 'static')
SESSION_COOKIE = 'scrollgrade_session'


def _safe_docente(row):
    if not row:
        return None
    d = dict(row)
    return {
        'id': d['id'],
        'nombre': d['nombre'],
        'usuario': d.get('usuario') or '',
        'email': d.get('email') or '',
        'institucion': d.get('institucion') or '',
        'rol': d.get('rol') or 'docente',
        'activo': bool(d.get('activo', 1)),
        'has_password': bool(d.get('password_hash')),
    }


class CalificadorHandler(BaseHTTPRequestHandler):
    def log_message(self, format, *args):
        if args and '/static/renders/' not in str(args[0]):
            super().log_message(format, *args)

    def send_json(self, data, status=200, extra_headers=None):
        body = json.dumps(data, ensure_ascii=False).encode('utf-8')
        self.send_response(status)
        self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Cache-Control', 'no-store')
        if extra_headers:
            for k, v in extra_headers:
                self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def _read_json_body(self):
        content_length = int(self.headers.get('Content-Length', 0))
        if content_length <= 0:
            return {}
        raw = self.rfile.read(content_length).decode('utf-8')
        return json.loads(raw)

    def _read_binary_body(self, max_bytes=250 * 1024 * 1024):
        content_length = int(self.headers.get('Content-Length', 0))
        if content_length <= 0:
            raise ValueError('Archivo vacío')
        if content_length > max_bytes:
            raise ValueError('El archivo excede el tamaño máximo permitido (250 MB)')
        return self.rfile.read(content_length)

    def _get_active_docente(self, conn):
        cur = conn.cursor()
        cookie_hdr = self.headers.get('Cookie', '')
        if cookie_hdr:
            cookie = SimpleCookie()
            try:
                cookie.load(cookie_hdr)
                if SESSION_COOKIE in cookie:
                    token = cookie[SESSION_COOKIE].value
                    cur.execute("""
                        SELECT d.* FROM sesiones s
                        JOIN docentes d ON s.docente_id = d.id
                        WHERE s.token = ? AND d.activo = 1
                    """, (token,))
                    row = cur.fetchone()
                    if row:
                        return row
            except Exception:
                pass

        # Fallback: primer docente activo (modo local sin fricción)
        cur.execute("SELECT * FROM docentes WHERE activo = 1 ORDER BY id ASC LIMIT 1")
        return cur.fetchone()

    def do_HEAD(self):
        self.do_GET()

    def do_OPTIONS(self):
        self.send_response(200)
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Access-Control-Allow-Methods', 'GET, POST, PUT, DELETE, OPTIONS')
        self.send_header('Access-Control-Allow-Headers', 'Content-Type, X-Filename')
        self.end_headers()

    def do_GET(self):
        parsed = urlparse(self.path)
        path = parsed.path
        query = parse_qs(parsed.query)

        try:
            if path == '/api/info':
                self.handle_api_info(query)
                return
            elif path == '/api/feed':
                tarea_id = int(query.get('tarea_id', [0])[0])
                self.handle_api_feed(tarea_id)
                return
            elif path == '/api/resumen_unidad':
                unidad_id = int(query.get('unidad_id', [0])[0])
                self.handle_api_resumen_unidad(unidad_id)
                return
            elif path == '/api/concentrado_curso':
                curso_id = int(query.get('curso_id', [0])[0])
                self.handle_api_concentrado_curso(curso_id)
                return
            elif path == '/api/asistencias':
                unidad_id = int(query.get('unidad_id', [0])[0])
                self.handle_api_asistencias(unidad_id)
                return

            m_grp_est = re.match(r'^/api/grupos/(\d+)/estudiantes$', path)
            if m_grp_est:
                self.handle_get_grupo_estudiantes(int(m_grp_est.group(1)))
                return

            m_ent_file = re.match(r'^/api/tareas/(\d+)/estudiantes/(\d+)/archivo$', path)
            if m_ent_file:
                self.handle_download_entrega_archivo(int(m_ent_file.group(1)), int(m_ent_file.group(2)), query)
                return
        except Exception as e:
            self.send_json({'error': str(e)}, status=500)
            return

        # Archivos estáticos y Single Page App
        if path == '/' or path == '/index.html':
            filepath = os.path.join(STATIC_DIR, 'index.html')
        elif path.startswith('/static/'):
            rel_path = unquote(path[len('/static/'):])
            filepath = os.path.realpath(os.path.join(STATIC_DIR, rel_path))
            if not filepath.startswith(os.path.realpath(STATIC_DIR)):
                self.send_error(403, 'Forbidden')
                return
        else:
            filepath = os.path.realpath(os.path.join(STATIC_DIR, path.lstrip('/')))
            if not filepath.startswith(os.path.realpath(STATIC_DIR)):
                self.send_error(403, 'Forbidden')
                return

        if os.path.isfile(filepath):
            mime_type, _ = mimetypes.guess_type(filepath)
            if not mime_type:
                mime_type = 'application/octet-stream'
            if mime_type.startswith('text/') or mime_type in ('application/javascript', 'application/json'):
                mime_type += '; charset=utf-8'

            try:
                with open(filepath, 'rb') as f:
                    content = f.read()
                self.send_response(200)
                self.send_header('Content-Type', mime_type)
                self.send_header('Content-Length', str(len(content)))
                if '/renders/' in path:
                    self.send_header('Cache-Control', 'public, max-age=3600')
                else:
                    self.send_header('Cache-Control', 'no-cache')
                self.end_headers()
                if self.command != 'HEAD':
                    self.wfile.write(content)
            except Exception as e:
                self.send_error(500, str(e))
        else:
            self.send_error(404, 'File not found')

    def do_POST(self):
        parsed = urlparse(self.path)
        path = parsed.path

        try:
            # Rutas de carga binaria (ZIP / Excel)
            m_upload_zip = re.match(r'^/api/tareas/(\d+)/upload_zip$', path)
            if m_upload_zip:
                self.handle_upload_zip(int(m_upload_zip.group(1)))
                return

            m_import_xlsx = re.match(r'^/api/grupos/(\d+)/importar_excel$', path)
            if m_import_xlsx:
                self.handle_import_excel(int(m_import_xlsx.group(1)))
                return

            m_import_asist = re.match(r'^/api/unidades/(\d+)/importar_asistencia_excel$', path)
            if m_import_asist:
                self.handle_import_asistencia_excel(int(m_import_asist.group(1)))
                return

            if path == '/api/moodle/preview':
                query = parse_qs(parsed.query)
                unidad_id = int(query.get('unidad_id', [0])[0])
                self.handle_moodle_preview(unidad_id)
                return

            m_moodle_cur_prev = re.match(r'^/api/cursos/(\d+)/moodle_curso_preview$', path)
            if m_moodle_cur_prev:
                self.handle_moodle_curso_preview(int(m_moodle_cur_prev.group(1)))
                return

            # Rutas JSON
            try:
                body = self._read_json_body()
            except Exception:
                self.send_json({'error': 'JSON inválido'}, status=400)
                return

            if path == '/api/calificar':
                self.handle_api_calificar(body)
            elif path == '/api/auth/switch':
                self.handle_auth_switch(body)
            elif path == '/api/docente':
                self.handle_update_active_docente(body)
            elif path == '/api/docentes':
                self.handle_create_docente(body)
            elif path == '/api/materias':
                self.handle_create_materia(body)
            elif path == '/api/grupos':
                self.handle_create_grupo(body)
            elif path == '/api/cursos':
                self.handle_create_curso(body)
            elif path == '/api/unidades':
                self.handle_create_unidad(body)
            elif path == '/api/tareas':
                self.handle_create_tarea(body)
            elif path == '/api/asistencias/marcar':
                self.handle_marcar_asistencia(body)
            else:
                m_grp_est = re.match(r'^/api/grupos/(\d+)/estudiantes$', path)
                m_grp_txt = re.match(r'^/api/grupos/(\d+)/importar_texto$', path)
                m_uni_ses = re.match(r'^/api/unidades/(\d+)/sesiones$', path)
                m_uni_moo = re.match(r'^/api/unidades/(\d+)/importar_moodle$', path)
                m_uni_exp = re.match(r'^/api/unidades/(\d+)/exportar_excel$', path)
                m_uni_mcsv = re.match(r'^/api/unidades/(\d+)/exportar_moodle_csv$', path)
                m_cur_sitse = re.match(r'^/api/cursos/(\d+)/exportar_sitse_csv$', path)
                m_cur_asitse = re.match(r'^/api/cursos/(\d+)/exportar_asistencia_sitse$', path)
                m_cur_imoo = re.match(r'^/api/cursos/(\d+)/importar_curso_moodle$', path)
                m_uni_atx = re.match(r'^/api/unidades/(\d+)/importar_asistencia_texto$', path)
                m_tar_mas = re.match(r'^/api/tareas/(\d+)/calificar_masivo$', path)
                m_ses_fal = re.match(r'^/api/sesiones/(\d+)/faltas_rapidas$', path)
                if m_grp_est:
                    self.handle_add_estudiante(int(m_grp_est.group(1)), body)
                elif m_grp_txt:
                    self.handle_import_texto(int(m_grp_txt.group(1)), body)
                elif m_uni_ses:
                    self.handle_create_sesion(int(m_uni_ses.group(1)), body)
                elif m_uni_moo:
                    self.handle_importar_moodle(int(m_uni_moo.group(1)), body)
                elif m_uni_exp:
                    self.handle_exportar_excel(int(m_uni_exp.group(1)), body)
                elif m_uni_mcsv:
                    self.handle_exportar_moodle_csv(int(m_uni_mcsv.group(1)), body)
                elif m_cur_sitse:
                    self.handle_exportar_sitse_csv(int(m_cur_sitse.group(1)), body)
                elif m_cur_asitse:
                    self.handle_exportar_asistencia_sitse(int(m_cur_asitse.group(1)), body)
                elif m_cur_imoo:
                    self.handle_importar_curso_moodle(int(m_cur_imoo.group(1)), body)
                elif m_uni_atx:
                    self.handle_import_asistencia_texto(int(m_uni_atx.group(1)), body)
                elif m_tar_mas:
                    self.handle_calificar_masivo(int(m_tar_mas.group(1)), body)
                elif m_ses_fal:
                    self.handle_faltas_rapidas(int(m_ses_fal.group(1)), body)
                else:
                    self.send_json({'error': 'Ruta no encontrada'}, status=404)
        except sqlite3.IntegrityError as e:
            self.send_json({'error': f'Ya existe un registro duplicado o conflicto de datos ({e})'}, status=409)
        except ValueError as e:
            self.send_json({'error': str(e)}, status=400)
        except Exception as e:
            self.send_json({'error': str(e)}, status=500)

    def do_PUT(self):
        parsed = urlparse(self.path)
        path = parsed.path

        try:
            body = self._read_json_body()
        except Exception:
            self.send_json({'error': 'JSON inválido'}, status=400)
            return

        try:
            m_doc = re.match(r'^/api/docentes/(\d+)$', path)
            m_mat = re.match(r'^/api/materias/(\d+)$', path)
            m_grp_ord = re.match(r'^/api/grupos/(\d+)/estudiantes/orden$', path)
            m_grp = re.match(r'^/api/grupos/(\d+)$', path)
            m_uni_cfg = re.match(r'^/api/unidades/(\d+)/asistencia_config$', path)
            m_uni = re.match(r'^/api/unidades/(\d+)$', path)
            m_tar = re.match(r'^/api/tareas/(\d+)$', path)

            if m_doc:
                self.handle_update_docente(int(m_doc.group(1)), body)
            elif m_mat:
                self.handle_update_materia(int(m_mat.group(1)), body)
            elif m_grp_ord:
                self.handle_reordenar_estudiantes(int(m_grp_ord.group(1)), body)
            elif m_grp:
                self.handle_update_grupo(int(m_grp.group(1)), body)
            elif m_uni_cfg:
                self.handle_update_asistencia_config(int(m_uni_cfg.group(1)), body)
            elif m_uni:
                self.handle_update_unidad(int(m_uni.group(1)), body)
            elif m_tar:
                self.handle_update_tarea(int(m_tar.group(1)), body)
            else:
                self.send_json({'error': 'Ruta no encontrada'}, status=404)
        except sqlite3.IntegrityError as e:
            self.send_json({'error': f'Conflicto de unicidad ({e})'}, status=409)
        except Exception as e:
            self.send_json({'error': str(e)}, status=500)

    def do_DELETE(self):
        parsed = urlparse(self.path)
        path = parsed.path

        try:
            m_doc = re.match(r'^/api/docentes/(\d+)$', path)
            m_mat = re.match(r'^/api/materias/(\d+)$', path)
            m_grp = re.match(r'^/api/grupos/(\d+)$', path)
            m_grp_est = re.match(r'^/api/grupos/(\d+)/estudiantes/(\d+)$', path)
            m_cur = re.match(r'^/api/cursos/(\d+)$', path)
            m_uni = re.match(r'^/api/unidades/(\d+)$', path)
            m_tar = re.match(r'^/api/tareas/(\d+)$', path)
            m_ses = re.match(r'^/api/sesiones/(\d+)$', path)

            if m_doc:
                self.handle_delete_docente(int(m_doc.group(1)))
            elif m_mat:
                self.handle_delete_materia(int(m_mat.group(1)))
            elif m_grp_est:
                self.handle_remove_estudiante(int(m_grp_est.group(1)), int(m_grp_est.group(2)))
            elif m_grp:
                self.handle_delete_grupo(int(m_grp.group(1)))
            elif m_cur:
                self.handle_delete_curso(int(m_cur.group(1)))
            elif m_uni:
                self.handle_delete_unidad(int(m_uni.group(1)))
            elif m_tar:
                self.handle_delete_tarea(int(m_tar.group(1)))
            elif m_ses:
                self.handle_delete_sesion(int(m_ses.group(1)))
            else:
                self.send_json({'error': 'Ruta no encontrada'}, status=404)
        except Exception as e:
            self.send_json({'error': str(e)}, status=500)

    # ------------------------------------------------------------------
    # INFO GENERAL Y SESIÓN DE DOCENTES
    # ------------------------------------------------------------------
    def handle_api_info(self, query):
        conn = get_connection()
        cur = conn.cursor()

        docente_row = self._get_active_docente(conn)
        docente_activo = _safe_docente(docente_row)
        docente_id = docente_activo['id'] if docente_activo else 1

        cur.execute("SELECT * FROM docentes WHERE activo = 1 ORDER BY id ASC")
        docentes = [_safe_docente(r) for r in cur.fetchall()]

        cur.execute("SELECT * FROM materias ORDER BY nombre ASC")
        materias = [dict(r) for r in cur.fetchall()]

        cur.execute("""
            SELECT g.*, COUNT(ge.estudiante_id) as total_alumnos
            FROM grupos g
            LEFT JOIN grupo_estudiantes ge ON g.id = ge.grupo_id
            GROUP BY g.id
            ORDER BY g.codigo ASC, g.periodo DESC
        """)
        grupos = [dict(r) for r in cur.fetchall()]

        cur.execute("""
            SELECT
                c.id, c.docente_id, c.materia_id, c.grupo_id, c.periodo,
                m.nombre as materia_nombre, m.codigo as materia_codigo,
                g.codigo as grupo_codigo, g.carrera as grupo_carrera,
                d.nombre as docente_nombre,
                (SELECT COUNT(*) FROM grupo_estudiantes ge WHERE ge.grupo_id = c.grupo_id) as total_alumnos,
                (SELECT COUNT(*) FROM unidades u WHERE u.curso_id = c.id) as total_unidades
            FROM cursos c
            JOIN materias m ON c.materia_id = m.id
            JOIN grupos g ON c.grupo_id = g.id
            JOIN docentes d ON c.docente_id = d.id
            WHERE c.docente_id = ?
            ORDER BY c.id ASC
        """, (docente_id,))
        cursos = [dict(r) for r in cur.fetchall()]

        curso_ids = [c['id'] for c in cursos]
        if curso_ids:
            placeholders = ','.join('?' for _ in curso_ids)
            cur.execute(f"""
                SELECT
                    u.*,
                    (SELECT COUNT(*) FROM tareas t WHERE t.unidad_id = u.id) as total_tareas,
                    (SELECT COUNT(*) FROM sesiones_asistencia sa WHERE sa.unidad_id = u.id) as total_sesiones,
                    (SELECT COALESCE(SUM(t.puntos_maximos), 0) FROM tareas t WHERE t.unidad_id = u.id) + COALESCE(u.asistencia_puntos, 0) as total_puntos
                FROM unidades u
                WHERE u.curso_id IN ({placeholders})
                ORDER BY u.curso_id ASC, u.numero ASC
            """, curso_ids)
            unidades = [dict(r) for r in cur.fetchall()]
        else:
            unidades = []

        unidad_ids = [u['id'] for u in unidades]
        if unidad_ids:
            placeholders = ','.join('?' for _ in unidad_ids)
            cur.execute(f"""
                SELECT
                    t.*,
                    u.curso_id,
                    c.grupo_id,
                    (SELECT COUNT(*) FROM grupo_estudiantes ge WHERE ge.grupo_id = c.grupo_id) as total_alumnos,
                    (SELECT COUNT(*) FROM entregas e WHERE e.tarea_id = t.id AND e.total_paginas > 0 AND e.estado != 'no_entrego') as entregados,
                    (SELECT COUNT(*) FROM entregas e WHERE e.tarea_id = t.id AND e.estado = 'calificado' AND e.calificacion IS NOT NULL) as calificados
                FROM tareas t
                JOIN unidades u ON t.unidad_id = u.id
                JOIN cursos c ON u.curso_id = c.id
                WHERE t.unidad_id IN ({placeholders})
                ORDER BY t.id ASC
            """, unidad_ids)
            tareas = [dict(r) for r in cur.fetchall()]
        else:
            tareas = []

        conn.close()
        self.send_json({
            'docente': docente_activo,
            'docentes': docentes,
            'materias': materias,
            'grupos': grupos,
            'cursos': cursos,
            'unidades': unidades,
            'tareas': tareas,
        })

    def handle_auth_switch(self, body):
        docente_id = body.get('docente_id')
        password = body.get('password', '')
        if not docente_id:
            self.send_json({'error': 'docente_id requerido'}, status=400)
            return

        conn = get_connection()
        cur = conn.cursor()
        cur.execute("SELECT * FROM docentes WHERE id = ? AND activo = 1", (int(docente_id),))
        row = cur.fetchone()
        if not row:
            conn.close()
            self.send_json({'error': 'Docente no encontrado'}, status=404)
            return

        if row['password_hash']:
            if not password:
                conn.close()
                self.send_json({'error': 'Este perfil requiere contraseña', 'password_required': True}, status=401)
                return
            if not verify_password(password, row['password_hash']):
                conn.close()
                self.send_json({'error': 'Contraseña incorrecta', 'password_required': True}, status=401)
                return

        token = secrets.token_urlsafe(32)
        cur.execute("INSERT INTO sesiones (token, docente_id) VALUES (?, ?)", (token, row['id']))
        conn.commit()
        conn.close()

        cookie_header = f"{SESSION_COOKIE}={token}; Path=/; HttpOnly; SameSite=Lax; Max-Age=2592000"
        self.send_json(
            {'success': True, 'docente': _safe_docente(row)},
            extra_headers=[('Set-Cookie', cookie_header)]
        )

    def handle_create_docente(self, body):
        nombre = (body.get('nombre') or '').strip()
        usuario = (body.get('usuario') or '').strip().lower()
        email = (body.get('email') or '').strip()
        institucion = (body.get('institucion') or 'ITSE').strip()
        password = body.get('password') or ''
        rol = body.get('rol') if body.get('rol') in ('admin', 'docente') else 'docente'

        if not nombre:
            self.send_json({'error': 'El nombre del docente es obligatorio'}, status=400)
            return
        if not usuario:
            base = ''.join(ch for ch in nombre.split()[0].lower() if ch.isalnum()) or 'docente'
            usuario = f"{base}_{secrets.token_hex(2)}"

        pw_hash = hash_password(password) if password else ''

        conn = get_connection()
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO docentes (nombre, usuario, email, institucion, password_hash, rol, activo)
            VALUES (?, ?, ?, ?, ?, ?, 1)
        """, (nombre, usuario, email, institucion, pw_hash, rol))
        new_id = cur.lastrowid
        cur.execute("SELECT * FROM docentes WHERE id = ?", (new_id,))
        doc = _safe_docente(cur.fetchone())
        conn.commit()
        conn.close()
        self.send_json({'success': True, 'docente': doc}, status=201)

    def handle_update_active_docente(self, body):
        conn = get_connection()
        active = self._get_active_docente(conn)
        conn.close()
        if not active:
            self.send_json({'error': 'No hay docente activo'}, status=404)
            return
        self.handle_update_docente(active['id'], body)

    def handle_update_docente(self, docente_id, body):
        nombre = (body.get('nombre') or '').strip()
        institucion = (body.get('institucion') or '').strip()
        email = (body.get('email') or '').strip()
        usuario = (body.get('usuario') or '').strip().lower()
        new_password = body.get('password')
        clear_password = bool(body.get('clear_password', False))
        rol = body.get('rol')

        if not nombre:
            self.send_json({'error': 'El nombre es obligatorio'}, status=400)
            return

        conn = get_connection()
        cur = conn.cursor()
        cur.execute("SELECT * FROM docentes WHERE id = ?", (docente_id,))
        row = cur.fetchone()
        if not row:
            conn.close()
            self.send_json({'error': 'Docente no encontrado'}, status=404)
            return

        final_usuario = usuario or row['usuario']
        final_rol = rol if rol in ('admin', 'docente') else row['rol']
        final_pw = row['password_hash']
        if clear_password:
            final_pw = ''
        elif new_password:
            final_pw = hash_password(new_password)

        cur.execute("""
            UPDATE docentes
            SET nombre = ?, usuario = ?, email = ?, institucion = ?, password_hash = ?, rol = ?
            WHERE id = ?
        """, (nombre, final_usuario, email, institucion, final_pw, final_rol, docente_id))
        cur.execute("SELECT * FROM docentes WHERE id = ?", (docente_id,))
        updated = _safe_docente(cur.fetchone())
        conn.commit()
        conn.close()
        self.send_json({'success': True, 'docente': updated})

    def handle_delete_docente(self, docente_id):
        conn = get_connection()
        cur = conn.cursor()
        active = self._get_active_docente(conn)
        cur.execute("SELECT COUNT(*) as c FROM docentes WHERE activo = 1")
        if cur.fetchone()['c'] <= 1:
            conn.close()
            self.send_json({'error': 'Debe quedar al menos un docente activo en el sistema'}, status=400)
            return
        if active and active['id'] == docente_id:
            conn.close()
            self.send_json({'error': 'Cambia primero a otro docente antes de eliminar este perfil'}, status=400)
            return
        cur.execute("DELETE FROM docentes WHERE id = ?", (docente_id,))
        conn.commit()
        conn.close()
        self.send_json({'success': True})

    # ------------------------------------------------------------------
    # MATERIAS
    # ------------------------------------------------------------------
    def handle_create_materia(self, body):
        nombre = (body.get('nombre') or '').strip()
        codigo = (body.get('codigo') or '').strip().upper()
        if not nombre:
            self.send_json({'error': 'El nombre de la materia es obligatorio'}, status=400)
            return

        conn = get_connection()
        cur = conn.cursor()
        cur.execute("INSERT INTO materias (codigo, nombre) VALUES (?, ?)", (codigo, nombre))
        new_id = cur.lastrowid
        conn.commit()
        conn.close()
        self.send_json({'success': True, 'materia': {'id': new_id, 'codigo': codigo, 'nombre': nombre}}, status=201)

    def handle_update_materia(self, materia_id, body):
        nombre = (body.get('nombre') or '').strip()
        codigo = (body.get('codigo') or '').strip().upper()
        if not nombre:
            self.send_json({'error': 'El nombre de la materia es obligatorio'}, status=400)
            return

        conn = get_connection()
        cur = conn.cursor()
        cur.execute("UPDATE materias SET codigo = ?, nombre = ? WHERE id = ?", (codigo, nombre, materia_id))
        conn.commit()
        conn.close()
        self.send_json({'success': True})

    def handle_delete_materia(self, materia_id):
        conn = get_connection()
        cur = conn.cursor()
        cur.execute("DELETE FROM materias WHERE id = ?", (materia_id,))
        conn.commit()
        conn.close()
        self.send_json({'success': True})

    # ------------------------------------------------------------------
    # GRUPOS Y ESTUDIANTES
    # ------------------------------------------------------------------
    def handle_create_grupo(self, body):
        codigo = (body.get('codigo') or '').strip().upper()
        periodo = (body.get('periodo') or '').strip()
        carrera = (body.get('carrera') or '').strip()
        alumnos_texto = (body.get('alumnos_texto') or '').strip()

        if not codigo:
            self.send_json({'error': 'El código del grupo (ej. ISC-5, ISMA-3) es obligatorio'}, status=400)
            return

        conn = get_connection()
        cur = conn.cursor()
        cur.execute("INSERT INTO grupos (codigo, periodo, carrera) VALUES (?, ?, ?)", (codigo, periodo, carrera))
        grupo_id = cur.lastrowid
        conn.commit()
        conn.close()

        alumnos_cargados = 0
        if alumnos_texto:
            alumnos_cargados = importar_alumnos_texto_a_grupo(alumnos_texto, grupo_id)

        self.send_json({
            'success': True,
            'grupo': {
                'id': grupo_id,
                'codigo': codigo,
                'periodo': periodo,
                'carrera': carrera,
                'total_alumnos': alumnos_cargados
            }
        }, status=201)

    def handle_update_grupo(self, grupo_id, body):
        codigo = (body.get('codigo') or '').strip().upper()
        periodo = (body.get('periodo') or '').strip()
        carrera = (body.get('carrera') or '').strip()
        if not codigo:
            self.send_json({'error': 'El código del grupo es obligatorio'}, status=400)
            return

        conn = get_connection()
        cur = conn.cursor()
        cur.execute("UPDATE grupos SET codigo = ?, periodo = ?, carrera = ? WHERE id = ?", (codigo, periodo, carrera, grupo_id))
        conn.commit()
        conn.close()
        self.send_json({'success': True})

    def handle_delete_grupo(self, grupo_id):
        conn = get_connection()
        cur = conn.cursor()
        cur.execute("DELETE FROM grupos WHERE id = ?", (grupo_id,))
        conn.commit()
        conn.close()
        self.send_json({'success': True})

    def handle_get_grupo_estudiantes(self, grupo_id):
        conn = get_connection()
        cur = conn.cursor()
        cur.execute("""
            SELECT e.id, ge.numero_lista, e.matricula, e.nombre_completo
            FROM grupo_estudiantes ge
            JOIN estudiantes e ON ge.estudiante_id = e.id
            WHERE ge.grupo_id = ?
            ORDER BY ge.numero_lista ASC, e.nombre_completo ASC
        """, (grupo_id,))
        estudiantes = [dict(r) for r in cur.fetchall()]
        conn.close()
        self.send_json({'grupo_id': grupo_id, 'estudiantes': estudiantes})

    def handle_add_estudiante(self, grupo_id, body):
        matricula = (body.get('matricula') or '').strip()
        nombre = ' '.join((body.get('nombre_completo') or '').strip().split())
        numero_lista = body.get('numero_lista')

        if not matricula or not nombre:
            self.send_json({'error': 'Matrícula y nombre completo son obligatorios'}, status=400)
            return

        conn = get_connection()
        cur = conn.cursor()
        if not numero_lista:
            cur.execute("SELECT COALESCE(MAX(numero_lista), 0) + 1 as nxt FROM grupo_estudiantes WHERE grupo_id = ?", (grupo_id,))
            numero_lista = cur.fetchone()['nxt']
        else:
            numero_lista = int(numero_lista)

        cur.execute("""
            INSERT INTO estudiantes (matricula, nombre_completo)
            VALUES (?, ?)
            ON CONFLICT(matricula) DO UPDATE SET nombre_completo = excluded.nombre_completo
        """, (matricula, nombre))
        cur.execute("SELECT id FROM estudiantes WHERE matricula = ?", (matricula,))
        est_id = cur.fetchone()['id']

        cur.execute("""
            INSERT INTO grupo_estudiantes (grupo_id, estudiante_id, numero_lista)
            VALUES (?, ?, ?)
            ON CONFLICT(grupo_id, estudiante_id) DO UPDATE SET numero_lista = excluded.numero_lista
        """, (grupo_id, est_id, numero_lista))
        conn.commit()
        conn.close()
        self.send_json({'success': True, 'estudiante': {'id': est_id, 'matricula': matricula, 'nombre_completo': nombre, 'numero_lista': numero_lista}}, status=201)

    def handle_remove_estudiante(self, grupo_id, est_id):
        conn = get_connection()
        cur = conn.cursor()
        cur.execute("DELETE FROM grupo_estudiantes WHERE grupo_id = ? AND estudiante_id = ?", (grupo_id, est_id))
        conn.commit()
        conn.close()
        self.send_json({'success': True})

    def handle_reordenar_estudiantes(self, grupo_id, body):
        """
        Reordena los números de lista (1..N) de un grupo en grupo_estudiantes
        sin alterar calificaciones, entregas ni asistencias.
        Soporta:
          - modo='alfabetico': orden alfabético en español (ignorando acentos, preservando ñ)
          - orden_ids=[id1, id2, ...]: orden explícito definido por el docente
        """
        modo = (body.get('modo') or '').strip().lower()
        orden_ids = body.get('orden_ids')

        conn = get_connection()
        cur = conn.cursor()
        cur.execute("""
            SELECT e.id, ge.numero_lista, e.matricula, e.nombre_completo
            FROM grupo_estudiantes ge
            JOIN estudiantes e ON ge.estudiante_id = e.id
            WHERE ge.grupo_id = ?
            ORDER BY ge.numero_lista ASC, e.nombre_completo ASC
        """, (grupo_id,))
        actuales = [dict(r) for r in cur.fetchall()]
        if not actuales:
            conn.close()
            self.send_json({'success': True, 'estudiantes': []})
            return

        def _clave_alfabetica_es(nombre):
            txt = (nombre or '').strip().upper()
            # Preservar Ñ justo después de N en orden español antes de quitar diacríticos
            txt = txt.replace('Ñ', 'N~')
            nfkd = unicodedata.normalize('NFKD', txt)
            return ''.join(ch for ch in nfkd if not unicodedata.combining(ch))

        if modo == 'alfabetico':
            ordenados = sorted(actuales, key=lambda r: (_clave_alfabetica_es(r['nombre_completo']), r['matricula'] or ''))
            final_ids = [r['id'] for r in ordenados]
        elif isinstance(orden_ids, list) and orden_ids:
            valid_set = {r['id'] for r in actuales}
            seen = set()
            final_ids = []
            for raw_id in orden_ids:
                eid = int(raw_id)
                if eid in valid_set and eid not in seen:
                    final_ids.append(eid)
                    seen.add(eid)
            # Cualquier alumno no incluido queda al final en su orden previo
            for r in actuales:
                if r['id'] not in seen:
                    final_ids.append(r['id'])
        else:
            conn.close()
            self.send_json({'error': 'Debes indicar modo="alfabetico" o una lista orden_ids'}, status=400)
            return

        for idx, eid in enumerate(final_ids, start=1):
            cur.execute(
                "UPDATE grupo_estudiantes SET numero_lista = ? WHERE grupo_id = ? AND estudiante_id = ?",
                (idx, grupo_id, eid)
            )
        conn.commit()

        cur.execute("""
            SELECT e.id, ge.numero_lista, e.matricula, e.nombre_completo
            FROM grupo_estudiantes ge
            JOIN estudiantes e ON ge.estudiante_id = e.id
            WHERE ge.grupo_id = ?
            ORDER BY ge.numero_lista ASC, e.nombre_completo ASC
        """, (grupo_id,))
        actualizados = [dict(r) for r in cur.fetchall()]
        conn.close()
        self.send_json({'success': True, 'grupo_id': grupo_id, 'estudiantes': actualizados})

    def handle_import_excel(self, grupo_id):
        data = self._read_binary_body()
        with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
            tmp.write(data)
            tmp_path = tmp.name
        try:
            cargados = importar_alumnos_excel_a_grupo(tmp_path, grupo_id)
        finally:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        self.send_json({'success': True, 'grupo_id': grupo_id, 'alumnos_cargados': cargados})

    def handle_import_texto(self, grupo_id, body):
        texto = body.get('texto') or ''
        cargados = importar_alumnos_texto_a_grupo(texto, grupo_id)
        self.send_json({'success': True, 'grupo_id': grupo_id, 'alumnos_cargados': cargados})

    # ------------------------------------------------------------------
    # CURSOS (MATERIA + GRUPO + DOCENTE)
    # ------------------------------------------------------------------
    def handle_create_curso(self, body):
        materia_id = body.get('materia_id')
        grupo_id = body.get('grupo_id')
        periodo = (body.get('periodo') or '').strip()
        crear_unidad_1 = body.get('crear_unidad_1', True)

        if not materia_id or not grupo_id:
            self.send_json({'error': 'Debes seleccionar una materia y un grupo'}, status=400)
            return

        conn = get_connection()
        cur = conn.cursor()
        active_doc = self._get_active_docente(conn)
        docente_id = int(body.get('docente_id') or active_doc['id'])

        if not periodo:
            cur.execute("SELECT periodo FROM grupos WHERE id = ?", (int(grupo_id),))
            g_row = cur.fetchone()
            periodo = (g_row['periodo'] if g_row else '') or ''

        cur.execute(
            "INSERT INTO cursos (docente_id, materia_id, grupo_id, periodo) VALUES (?, ?, ?, ?)",
            (docente_id, int(materia_id), int(grupo_id), periodo)
        )
        curso_id = cur.lastrowid

        unidad_id = None
        if crear_unidad_1:
            cur.execute(
                "INSERT INTO unidades (curso_id, numero, nombre) VALUES (?, 1, 'Unidad 1')",
                (curso_id,)
            )
            unidad_id = cur.lastrowid

        conn.commit()
        conn.close()
        self.send_json({'success': True, 'curso_id': curso_id, 'unidad_id': unidad_id}, status=201)

    def handle_delete_curso(self, curso_id):
        conn = get_connection()
        cur = conn.cursor()
        cur.execute("DELETE FROM cursos WHERE id = ?", (curso_id,))
        conn.commit()
        conn.close()
        self.send_json({'success': True})

    # ------------------------------------------------------------------
    # UNIDADES TEMÁTICAS
    # ------------------------------------------------------------------
    def handle_create_unidad(self, body):
        curso_id = body.get('curso_id')
        numero = body.get('numero')
        nombre = (body.get('nombre') or '').strip()

        if not curso_id:
            self.send_json({'error': 'curso_id requerido'}, status=400)
            return

        conn = get_connection()
        cur = conn.cursor()
        if not numero:
            cur.execute("SELECT COALESCE(MAX(numero), 0) + 1 as nxt FROM unidades WHERE curso_id = ?", (int(curso_id),))
            numero = cur.fetchone()['nxt']
        else:
            numero = int(numero)

        if not nombre:
            nombre = f'Unidad {numero}'

        cur.execute(
            "INSERT INTO unidades (curso_id, numero, nombre) VALUES (?, ?, ?)",
            (int(curso_id), numero, nombre)
        )
        unidad_id = cur.lastrowid
        conn.commit()
        conn.close()
        self.send_json({'success': True, 'unidad': {'id': unidad_id, 'curso_id': int(curso_id), 'numero': numero, 'nombre': nombre}}, status=201)

    def handle_update_unidad(self, unidad_id, body):
        nombre = (body.get('nombre') or '').strip()
        numero = body.get('numero')
        if not nombre:
            self.send_json({'error': 'El nombre de la unidad es obligatorio'}, status=400)
            return

        conn = get_connection()
        cur = conn.cursor()
        if numero is not None:
            cur.execute("UPDATE unidades SET numero = ?, nombre = ? WHERE id = ?", (int(numero), nombre, unidad_id))
        else:
            cur.execute("UPDATE unidades SET nombre = ? WHERE id = ?", (nombre, unidad_id))
        conn.commit()
        conn.close()
        self.send_json({'success': True})

    def handle_delete_unidad(self, unidad_id):
        conn = get_connection()
        cur = conn.cursor()
        cur.execute("SELECT id FROM tareas WHERE unidad_id = ?", (unidad_id,))
        t_ids = [r['id'] for r in cur.fetchall()]
        cur.execute("DELETE FROM unidades WHERE id = ?", (unidad_id,))
        conn.commit()
        conn.close()

        for tid in t_ids:
            self._cleanup_tarea_files(tid)
        self.send_json({'success': True})

    # ------------------------------------------------------------------
    # TAREAS Y CARGA DE ZIP
    # ------------------------------------------------------------------
    def handle_create_tarea(self, body):
        unidad_id = body.get('unidad_id')
        titulo = (body.get('titulo') or '').strip()
        descripcion = (body.get('descripcion') or '').strip()
        puntos_maximos = body.get('puntos_maximos', 100.0)

        if not unidad_id or not titulo:
            self.send_json({'error': 'Debes indicar la unidad y el título de la tarea'}, status=400)
            return

        puntos_val = float(puntos_maximos)
        if puntos_val <= 0:
            self.send_json({'error': 'El puntaje máximo debe ser mayor que 0'}, status=400)
            return

        conn = get_connection()
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO tareas (unidad_id, titulo, descripcion, ponderacion, puntos_maximos) VALUES (?, ?, ?, ?, ?)",
            (int(unidad_id), titulo, descripcion, puntos_val, puntos_val)
        )
        tarea_id = cur.lastrowid
        conn.commit()
        conn.close()
        self.send_json({
            'success': True,
            'tarea': {
                'id': tarea_id,
                'unidad_id': int(unidad_id),
                'titulo': titulo,
                'descripcion': descripcion,
                'puntos_maximos': puntos_val
            }
        }, status=201)

    def handle_update_tarea(self, tarea_id, body):
        titulo = (body.get('titulo') or '').strip()
        descripcion = (body.get('descripcion') or '').strip()
        puntos_maximos = body.get('puntos_maximos')
        recalcular_notas = body.get('recalcular_notas', True)
        new_unidad_id = body.get('unidad_id')

        if not titulo:
            self.send_json({'error': 'El título de la tarea es obligatorio'}, status=400)
            return

        puntos_val = float(puntos_maximos) if puntos_maximos is not None else 100.0
        if puntos_val <= 0:
            self.send_json({'error': 'El puntaje máximo debe ser mayor que 0'}, status=400)
            return

        conn = get_connection()
        cur = conn.cursor()
        cur.execute("""
            SELECT t.puntos_maximos, t.unidad_id, u.curso_id
            FROM tareas t
            JOIN unidades u ON t.unidad_id = u.id
            WHERE t.id = ?
        """, (tarea_id,))
        row = cur.fetchone()
        if not row:
            conn.close()
            self.send_json({'error': 'Tarea no encontrada'}, status=404)
            return

        old_puntos = float(row['puntos_maximos'] or 100.0)
        final_unidad_id = int(row['unidad_id'])
        moved_unit = False

        if new_unidad_id is not None and int(new_unidad_id) != final_unidad_id:
            target_uid = int(new_unidad_id)
            cur.execute("SELECT id, curso_id FROM unidades WHERE id = ?", (target_uid,))
            target_u = cur.fetchone()
            if not target_u:
                conn.close()
                self.send_json({'error': 'Unidad destino no encontrada'}, status=404)
                return
            if target_u['curso_id'] != row['curso_id']:
                conn.close()
                self.send_json({'error': 'Solo puedes mover una tarea a otra unidad del mismo curso'}, status=400)
                return
            final_unidad_id = target_uid
            moved_unit = True

        cur.execute(
            "UPDATE tareas SET unidad_id = ?, titulo = ?, descripcion = ?, ponderacion = ?, puntos_maximos = ? WHERE id = ?",
            (final_unidad_id, titulo, descripcion, puntos_val, puntos_val, tarea_id)
        )

        recalculadas = 0
        if recalcular_notas and old_puntos > 0 and abs(puntos_val - old_puntos) > 1e-9:
            cur.execute("""
                UPDATE entregas
                SET calificacion = ROUND((calificacion * ?) / ?, 2)
                WHERE tarea_id = ? AND calificacion IS NOT NULL
            """, (puntos_val, old_puntos, tarea_id))
            recalculadas = cur.rowcount

        conn.commit()
        conn.close()
        self.send_json({
            'success': True,
            'unidad_id': final_unidad_id,
            'moved_unit': moved_unit,
            'old_puntos': old_puntos,
            'new_puntos': puntos_val,
            'recalculadas': recalculadas
        })

    def _cleanup_tarea_files(self, tarea_id):
        for path in (os.path.join(STORAGE_DIR, f'tarea_{tarea_id}'), os.path.join(RENDERS_DIR, f'tarea_{tarea_id}')):
            if os.path.isdir(path):
                shutil.rmtree(path, ignore_errors=True)

    def handle_delete_tarea(self, tarea_id):
        conn = get_connection()
        cur = conn.cursor()
        cur.execute("DELETE FROM tareas WHERE id = ?", (tarea_id,))
        conn.commit()
        conn.close()
        self._cleanup_tarea_files(tarea_id)
        self.send_json({'success': True})

    def handle_upload_zip(self, tarea_id):
        data = self._read_binary_body()
        with tempfile.NamedTemporaryFile(suffix='.zip', delete=False) as tmp:
            tmp.write(data)
            tmp_path = tmp.name
        try:
            report = procesar_zip_en_tarea(tmp_path, tarea_id)
        finally:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        self.send_json({'success': True, **report})

    # ------------------------------------------------------------------
    # FEED DE REVISIÓN, CALIFICACIÓN Y RESUMEN DE UNIDAD
    # ------------------------------------------------------------------
    def handle_api_feed(self, tarea_id):
        conn = get_connection()
        cur = conn.cursor()

        cur.execute("""
            SELECT
                t.*,
                u.curso_id,
                u.numero as unidad_numero,
                u.nombre as unidad_nombre,
                c.grupo_id,
                g.codigo as grupo_codigo,
                m.nombre as materia_nombre,
                m.codigo as materia_codigo
            FROM tareas t
            JOIN unidades u ON t.unidad_id = u.id
            JOIN cursos c ON u.curso_id = c.id
            JOIN grupos g ON c.grupo_id = g.id
            JOIN materias m ON c.materia_id = m.id
            WHERE t.id = ?
        """, (tarea_id,))
        tarea = cur.fetchone()
        if not tarea:
            conn.close()
            self.send_json({'error': 'Tarea no encontrada'}, status=404)
            return

        tarea_dict = dict(tarea)

        # Cargar asistencias de la unidad para detectar alumnos Sin Derecho (< 80%)
        cur.execute(
            "SELECT id FROM sesiones_asistencia WHERE unidad_id = ? ORDER BY orden ASC, id ASC",
            (tarea['unidad_id'],)
        )
        sesiones_ids = [r['id'] for r in cur.fetchall()]
        total_sesiones = len(sesiones_ids)
        asist_map = {}
        if sesiones_ids:
            placeholders = ','.join('?' for _ in sesiones_ids)
            cur.execute(f"""
                SELECT sesion_id, estudiante_id, estado
                FROM asistencias
                WHERE sesion_id IN ({placeholders})
            """, sesiones_ids)
            for row in cur.fetchall():
                asist_map[(row['sesion_id'], row['estudiante_id'])] = row['estado']

        cur.execute("""
            SELECT
                e.id as estudiante_id,
                ge.numero_lista,
                e.matricula,
                e.nombre_completo,
                COALESCE(ent.id, 0) as entrega_id,
                COALESCE(ent.moodle_folder, '') as moodle_folder,
                ent.pdf_filename,
                COALESCE(ent.total_paginas, 0) as total_paginas,
                ent.calificacion,
                ent.observaciones,
                COALESCE(ent.estado, 'pendiente') as estado,
                ent.fecha_calificacion,
                COALESCE(ent.fecha_subida, '') as fecha_subida,
                COALESCE(ent.fecha_subida_origen, '') as fecha_subida_origen,
                COALESCE(ent.pdf_hash, '') as pdf_hash,
                COALESCE(ent.pdf_autor, '') as pdf_autor
            FROM grupo_estudiantes ge
            JOIN estudiantes e ON ge.estudiante_id = e.id
            LEFT JOIN entregas ent ON ent.estudiante_id = e.id AND ent.tarea_id = ?
            WHERE ge.grupo_id = ?
            ORDER BY ge.numero_lista ASC, e.nombre_completo ASC
        """, (tarea_id, tarea['grupo_id']))

        estudiantes = []
        calificados_count = 0
        entregados_count = 0

        tarea_storage = os.path.join(STORAGE_DIR, f'tarea_{tarea_id}')

        for r in cur.fetchall():
            item = dict(r)
            est_id = item['estudiante_id']
            tot_p = item['total_paginas'] or 0
            folder = item.get('moodle_folder') or ''

            # Listar archivos originales en storage para descarga directa (útil para .docx/.pptx/.py/.mp4/.pbix)
            orig_files = self._listar_archivos_entrega(tarea_storage, folder, item.get('pdf_filename') or '')
            archivos_originales = [
                {
                    'name': fn,
                    'url': f'/api/tareas/{tarea_id}/estudiantes/{est_id}/archivo?name={quote(fn)}'
                }
                for fn in orig_files
            ]

            pages = []
            if tot_p > 0 and item['estado'] != 'no_entrego':
                pages = [f'/static/renders/tarea_{tarea_id}/est_{est_id}/page_{p:03d}.png' for p in range(1, tot_p + 1)]
                entregados_count += 1
            elif archivos_originales and item['estado'] != 'no_entrego':
                entregados_count += 1
            elif item['estado'] == 'no_entrego' and item['calificacion'] is None:
                item['calificacion'] = 0.0

            if item['calificacion'] is not None and item['estado'] == 'calificado':
                calificados_count += 1

            if total_sesiones > 0:
                estados_al = [asist_map.get((sid, est_id), 'P') for sid in sesiones_ids]
                st_asist = calcular_puntaje_asistencia(estados_al, total_sesiones, 0, 'proporcional')
                item['sin_derecho'] = bool(st_asist['alerta_80'])
                item['asistencia_porcentaje'] = st_asist['porcentaje']
                item['asistencia_resumen'] = f"{st_asist['asistencias']:g}/{total_sesiones}"
            else:
                item['sin_derecho'] = False
                item['asistencia_porcentaje'] = None
                item['asistencia_resumen'] = ''

            item['pages'] = pages
            item['archivos_originales'] = archivos_originales
            item['orden_subida'] = None
            item['duplicado_grupo'] = None
            estudiantes.append(item)

        # Calcular orden cronológico de subida (#1 = primero en subir, #N = último)
        con_fecha = [e for e in estudiantes if e['fecha_subida']]
        con_fecha.sort(key=lambda e: (e['fecha_subida'], e['numero_lista'] or 999))
        for rank, est in enumerate(con_fecha, 1):
            est['orden_subida'] = rank

        # Detectar archivos PDF idénticos (mismo SHA-256)
        hash_groups = {}
        for est in estudiantes:
            h = est['pdf_hash']
            if h:
                hash_groups.setdefault(h, []).append(est)

        grupos_duplicados = 0
        for h, members in hash_groups.items():
            if len(members) < 2:
                continue
            grupos_duplicados += 1
            # Ordenar miembros por fecha de subida (o número de lista si no hay fecha)
            ordered = sorted(members, key=lambda e: (e['fecha_subida'] or '9999', e['numero_lista'] or 999))
            primero = ordered[0]
            for est in members:
                companeros = [m['nombre_completo'] for m in ordered if m['estudiante_id'] != est['estudiante_id']]
                est['duplicado_grupo'] = {
                    'hash_corto': h[:8],
                    'total': len(members),
                    'primero_nombre': primero['nombre_completo'],
                    'primero_fecha': primero['fecha_subida'],
                    'es_primero': est['estudiante_id'] == primero['estudiante_id'],
                    'companeros': companeros,
                }

        conn.close()
        self.send_json({
            'tarea': tarea_dict,
            'total_alumnos': len(estudiantes),
            'entregados': entregados_count,
            'calificados': calificados_count,
            'resumen_subidas': {
                'total_con_fecha': len(con_fecha),
                'grupos_duplicados': grupos_duplicados,
            },
            'estudiantes': estudiantes
        })

    def _listar_archivos_entrega(self, tarea_storage, moodle_folder, pdf_filename=''):
        if not os.path.isdir(tarea_storage) or not moodle_folder or moodle_folder in ('NO_ENTREGO', 'MOODLE_IMPORT'):
            return []
        expected_names = [p.strip() for p in (pdf_filename or '').split(' + ') if p.strip()]
        cand = os.path.join(tarea_storage, moodle_folder)
        found = []
        if os.path.isdir(cand):
            for root, dirs, files in os.walk(cand):
                dirs[:] = [d for d in dirs if not d.startswith('.') and d != '__MACOSX']
                for f in sorted(files):
                    if not f.startswith('.') and not f.startswith('._') and f.lower() not in ('thumbs.db', 'desktop.ini'):
                        found.append(f)
        elif os.path.isfile(cand):
            found.append(os.path.basename(cand))
        elif expected_names:
            for nm in expected_names:
                fp = os.path.join(tarea_storage, nm)
                if os.path.isfile(fp):
                    found.append(nm)
        return found

    def _resolver_ruta_archivo_entrega(self, tarea_id, estudiante_id, req_name):
        conn = get_connection()
        cur = conn.cursor()
        cur.execute(
            "SELECT moodle_folder, pdf_filename FROM entregas WHERE tarea_id = ? AND estudiante_id = ?",
            (tarea_id, estudiante_id)
        )
        row = cur.fetchone()
        conn.close()
        if not row:
            return None
        folder = row['moodle_folder'] or ''
        if not folder or folder in ('NO_ENTREGO', 'MOODLE_IMPORT'):
            return None

        tarea_storage = os.path.realpath(os.path.join(STORAGE_DIR, f'tarea_{tarea_id}'))
        if not os.path.isdir(tarea_storage):
            return None

        target_name = os.path.basename(req_name or '').strip()
        cand = os.path.realpath(os.path.join(tarea_storage, folder))
        if not cand.startswith(tarea_storage):
            return None

        if os.path.isfile(cand):
            if not target_name or os.path.basename(cand) == target_name:
                return cand
            return None

        if os.path.isdir(cand):
            for root, dirs, files in os.walk(cand):
                dirs[:] = [d for d in dirs if not d.startswith('.') and d != '__MACOSX']
                for f in sorted(files):
                    if f.startswith('.') or f.startswith('._'):
                        continue
                    if not target_name or f == target_name:
                        real_f = os.path.realpath(os.path.join(root, f))
                        if real_f.startswith(tarea_storage) and os.path.isfile(real_f):
                            return real_f
        return None

    def handle_download_entrega_archivo(self, tarea_id, estudiante_id, query):
        req_name = unquote(query.get('name', [''])[0])
        filepath = self._resolver_ruta_archivo_entrega(tarea_id, estudiante_id, req_name)
        if not filepath or not os.path.isfile(filepath):
            self.send_json({'error': 'Archivo de entrega no encontrado'}, status=404)
            return

        out_name = os.path.basename(filepath)
        mime_type, _ = mimetypes.guess_type(filepath)
        if not mime_type:
            mime_type = 'application/octet-stream'

        with open(filepath, 'rb') as f:
            file_bytes = f.read()

        self.send_response(200)
        self.send_header('Content-Type', mime_type)
        self.send_header('Content-Length', str(len(file_bytes)))
        self.send_header('Content-Disposition', f'attachment; filename="{out_name}"')
        self.send_header('Cache-Control', 'no-store')
        self.end_headers()
        self.wfile.write(file_bytes)

    def handle_calificar_masivo(self, tarea_id, body):
        """
        Asigna una calificación base (por defecto puntos_maximos) a los alumnos que entregaron
        para acelerar la calificación por excepción.
        modo: 'pendientes' (solo los entregados sin nota) | 'entregados' (todos los que entregaron)
        """
        modo = body.get('modo', 'pendientes')
        excluir_sd = bool(body.get('excluir_sd', False))

        conn = get_connection()
        cur = conn.cursor()

        cur.execute("""
            SELECT t.id, t.unidad_id, t.puntos_maximos, c.grupo_id
            FROM tareas t
            JOIN unidades u ON t.unidad_id = u.id
            JOIN cursos c ON u.curso_id = c.id
            WHERE t.id = ?
        """, (tarea_id,))
        tarea = cur.fetchone()
        if not tarea:
            conn.close()
            self.send_json({'error': 'Tarea no encontrada'}, status=404)
            return

        calif_raw = body.get('calificacion')
        calif_val = float(calif_raw) if (calif_raw is not None and calif_raw != '') else float(tarea['puntos_maximos'] or 100.0)
        if calif_val < 0:
            conn.close()
            self.send_json({'error': 'La calificación no puede ser negativa'}, status=400)
            return

        # Verificar asistencia si se excluyen alumnos SD (< 80%)
        sd_set = set()
        if excluir_sd:
            cur.execute("SELECT id FROM sesiones_asistencia WHERE unidad_id = ?", (tarea['unidad_id'],))
            s_ids = [r['id'] for r in cur.fetchall()]
            if s_ids:
                ph = ','.join('?' for _ in s_ids)
                cur.execute(f"SELECT sesion_id, estudiante_id, estado FROM asistencias WHERE sesion_id IN ({ph})", s_ids)
                asist_map = {(r['sesion_id'], r['estudiante_id']): r['estado'] for r in cur.fetchall()}
                cur.execute("SELECT estudiante_id FROM grupo_estudiantes WHERE grupo_id = ?", (tarea['grupo_id'],))
                for r in cur.fetchall():
                    eid = r['estudiante_id']
                    estados = [asist_map.get((sid, eid), 'P') for sid in s_ids]
                    if calcular_puntaje_asistencia(estados, len(s_ids), 0, 'proporcional')['alerta_80']:
                        sd_set.add(eid)

        # Detectar si esta tarea tiene archivos PDF subidos (ZIP) o es evaluación directa sin PDFs
        cur.execute("SELECT COUNT(*) as c FROM entregas WHERE tarea_id = ? AND total_paginas > 0", (tarea_id,))
        tiene_pdfs = cur.fetchone()['c'] > 0

        cur.execute("""
            SELECT
                e.id as estudiante_id,
                COALESCE(ent.total_paginas, 0) as total_paginas,
                ent.calificacion,
                COALESCE(ent.estado, 'pendiente') as estado
            FROM grupo_estudiantes ge
            JOIN estudiantes e ON ge.estudiante_id = e.id
            LEFT JOIN entregas ent ON ent.estudiante_id = e.id AND ent.tarea_id = ?
            WHERE ge.grupo_id = ?
        """, (tarea_id, tarea['grupo_id']))

        actualizados = 0
        omitidos_sin_entrega = 0
        omitidos_sd = 0
        omitidos_ya_calificados = 0

        for al in cur.fetchall():
            eid = al['estudiante_id']
            entrego = (al['total_paginas'] > 0 and al['estado'] != 'no_entrego') if tiene_pdfs else (al['estado'] != 'no_entrego')

            if not entrego:
                omitidos_sin_entrega += 1
                continue
            if excluir_sd and eid in sd_set:
                omitidos_sd += 1
                continue
            if modo == 'pendientes' and al['estado'] == 'calificado' and al['calificacion'] is not None:
                omitidos_ya_calificados += 1
                continue

            cur.execute("""
                INSERT INTO entregas (tarea_id, estudiante_id, calificacion, estado, fecha_calificacion)
                VALUES (?, ?, ?, 'calificado', datetime('now', 'localtime'))
                ON CONFLICT(tarea_id, estudiante_id) DO UPDATE SET
                    calificacion = excluded.calificacion,
                    estado = 'calificado',
                    fecha_calificacion = excluded.fecha_calificacion
            """, (tarea_id, eid, calif_val))
            actualizados += 1

        conn.commit()
        conn.close()
        self.send_json({
            'success': True,
            'calificacion': calif_val,
            'actualizados': actualizados,
            'omitidos_sin_entrega': omitidos_sin_entrega,
            'omitidos_sd': omitidos_sd,
            'omitidos_ya_calificados': omitidos_ya_calificados,
        })

    def handle_api_calificar(self, body):
        tarea_id = body.get('tarea_id')
        estudiante_id = body.get('estudiante_id')
        calificacion = body.get('calificacion')
        observaciones = (body.get('observaciones') or '').strip()

        if tarea_id is None or estudiante_id is None:
            self.send_json({'error': 'Datos insuficientes'}, status=400)
            return

        if calificacion is not None and calificacion != '':
            calif_val = float(calificacion)
            if calif_val < 0:
                self.send_json({'error': 'La calificación no puede ser negativa'}, status=400)
                return
        else:
            calif_val = None

        conn = get_connection()
        cur = conn.cursor()

        # Determinar estado si se limpia la calificación
        cur.execute("SELECT moodle_folder, total_paginas FROM entregas WHERE tarea_id = ? AND estudiante_id = ?", (tarea_id, estudiante_id))
        existing = cur.fetchone()
        if calif_val is not None:
            nuevo_estado = 'calificado'
        elif existing and existing['moodle_folder'] == 'NO_ENTREGO' and (existing['total_paginas'] or 0) == 0:
            nuevo_estado = 'no_entrego'
        else:
            nuevo_estado = 'pendiente'

        cur.execute("""
            INSERT INTO entregas (tarea_id, estudiante_id, calificacion, observaciones, estado, fecha_calificacion)
            VALUES (?, ?, ?, ?, ?, datetime('now', 'localtime'))
            ON CONFLICT(tarea_id, estudiante_id) DO UPDATE SET
                calificacion = excluded.calificacion,
                observaciones = excluded.observaciones,
                estado = excluded.estado,
                fecha_calificacion = excluded.fecha_calificacion
        """, (tarea_id, estudiante_id, calif_val, observaciones, nuevo_estado))

        conn.commit()
        conn.close()

        self.send_json({
            'success': True,
            'tarea_id': tarea_id,
            'estudiante_id': estudiante_id,
            'calificacion': calif_val,
            'observaciones': observaciones,
            'estado': nuevo_estado
        })

    def handle_api_resumen_unidad(self, unidad_id):
        conn = get_connection()
        cur = conn.cursor()

        cur.execute("""
            SELECT
                u.*,
                c.grupo_id,
                c.periodo,
                g.codigo as grupo_codigo,
                m.nombre as materia_nombre,
                m.codigo as materia_codigo
            FROM unidades u
            JOIN cursos c ON u.curso_id = c.id
            JOIN grupos g ON c.grupo_id = g.id
            JOIN materias m ON c.materia_id = m.id
            WHERE u.id = ?
        """, (unidad_id,))
        unidad = cur.fetchone()
        if not unidad:
            conn.close()
            self.send_json({'error': 'Unidad no encontrada'}, status=404)
            return

        cur.execute(
            "SELECT id, titulo, COALESCE(tipo, 'tarea') as tipo, puntos_maximos FROM tareas WHERE unidad_id = ? ORDER BY id ASC",
            (unidad_id,)
        )
        tareas = [dict(t) for t in cur.fetchall()]

        asist_puntos = float(unidad['asistencia_puntos'] or 0.0)
        asist_regla = unidad['asistencia_regla'] or 'proporcional'

        cur.execute(
            "SELECT id, etiqueta, fecha, orden FROM sesiones_asistencia WHERE unidad_id = ? ORDER BY orden ASC, id ASC",
            (unidad_id,)
        )
        sesiones = [dict(s) for s in cur.fetchall()]
        total_sesiones = len(sesiones)

        total_puntos_posibles = round(sum((t['puntos_maximos'] or 0) for t in tareas) + asist_puntos, 2)

        cur.execute("""
            SELECT e.id as estudiante_id, ge.numero_lista, e.matricula, e.nombre_completo
            FROM grupo_estudiantes ge
            JOIN estudiantes e ON ge.estudiante_id = e.id
            WHERE ge.grupo_id = ?
            ORDER BY ge.numero_lista ASC, e.nombre_completo ASC
        """, (unidad['grupo_id'],))
        alumnos = [dict(a) for a in cur.fetchall()]

        # Obtener todas las entregas de las tareas de esta unidad en un solo query
        entregas_map = {}
        if tareas:
            t_ids = [t['id'] for t in tareas]
            placeholders = ','.join('?' for _ in t_ids)
            cur.execute(f"""
                SELECT tarea_id, estudiante_id, calificacion, estado, observaciones
                FROM entregas
                WHERE tarea_id IN ({placeholders})
            """, t_ids)
            for row in cur.fetchall():
                entregas_map[(row['tarea_id'], row['estudiante_id'])] = dict(row)

        # Obtener todas las asistencias de las sesiones de esta unidad en un solo query
        asist_map = {}
        if sesiones:
            s_ids = [s['id'] for s in sesiones]
            placeholders = ','.join('?' for _ in s_ids)
            cur.execute(f"""
                SELECT sesion_id, estudiante_id, estado
                FROM asistencias
                WHERE sesion_id IN ({placeholders})
            """, s_ids)
            for row in cur.fetchall():
                asist_map[(row['sesion_id'], row['estudiante_id'])] = row['estado']

        resumen_alumnos = []
        for al in alumnos:
            notas = {}
            suma_unidad = 0.0
            todas_calificadas = bool(tareas)
            obs_list = []

            for t in tareas:
                row_e = entregas_map.get((t['id'], al['estudiante_id']))
                calif = row_e['calificacion'] if row_e else None
                obs = (row_e['observaciones'] or '').strip() if row_e else ''
                estado = row_e['estado'] if row_e else 'pendiente'
                notas[str(t['id'])] = {
                    'calificacion': calif,
                    'estado': estado,
                    'observaciones': obs
                }
                if calif is not None:
                    suma_unidad += calif
                else:
                    todas_calificadas = False
                if obs:
                    obs_list.append(f"{t['titulo']}: {obs}" if len(tareas) > 1 else obs)

            # Calcular asistencia y sumarla a la unidad si corresponde
            estados_al = [asist_map.get((s['id'], al['estudiante_id']), 'P') for s in sesiones]
            asist_stats = calcular_puntaje_asistencia(estados_al, total_sesiones, asist_puntos, asist_regla)
            if asist_puntos > 0 and total_sesiones > 0:
                suma_unidad += asist_stats['puntos']

            suma_exacta = round(suma_unidad, 2)
            suma_entera = int(Decimal(str(suma_exacta)).quantize(Decimal('1'), rounding=ROUND_HALF_UP))

            resumen_alumnos.append({
                'estudiante_id': al['estudiante_id'],
                'numero_lista': al['numero_lista'],
                'matricula': al['matricula'],
                'nombre_completo': al['nombre_completo'],
                'notas': notas,
                'asistencia': asist_stats,
                'suma_exacta': suma_exacta,
                'suma_unidad': suma_entera,
                'observaciones_resumen': ' | '.join(obs_list),
                'completo': todas_calificadas
            })

        fechas_sugeridas = sugerir_fechas_desde_sesiones(sesiones, unidad['periodo'])

        conn.close()
        self.send_json({
            'unidad': dict(unidad),
            'tareas': tareas,
            'asistencia_config': {
                'puntos_maximos': asist_puntos,
                'regla': asist_regla,
                'total_sesiones': total_sesiones
            },
            'fechas_sugeridas': fechas_sugeridas,
            'total_puntos_posibles': total_puntos_posibles,
            'alumnos': resumen_alumnos
        })

    def handle_api_concentrado_curso(self, curso_id):
        conn = get_connection()
        cur = conn.cursor()

        cur.execute("""
            SELECT
                c.id, c.grupo_id, c.materia_id, c.docente_id,
                COALESCE(c.periodo, g.periodo, '') as periodo,
                g.codigo as grupo_codigo,
                m.nombre as materia_nombre,
                m.codigo as materia_codigo,
                d.nombre as docente_nombre
            FROM cursos c
            JOIN grupos g ON c.grupo_id = g.id
            JOIN materias m ON c.materia_id = m.id
            JOIN docentes d ON c.docente_id = d.id
            WHERE c.id = ?
        """, (curso_id,))
        curso = cur.fetchone()
        if not curso:
            conn.close()
            self.send_json({'error': 'Curso no encontrado'}, status=404)
            return

        cur.execute("""
            SELECT
                id, numero, nombre,
                COALESCE(asistencia_puntos, 0) as asistencia_puntos,
                COALESCE(asistencia_regla, 'proporcional') as asistencia_regla
            FROM unidades
            WHERE curso_id = ?
            ORDER BY numero ASC, id ASC
        """, (curso_id,))
        unidades = [dict(u) for u in cur.fetchall()]

        cur.execute("""
            SELECT e.id as estudiante_id, ge.numero_lista, e.matricula, e.nombre_completo
            FROM grupo_estudiantes ge
            JOIN estudiantes e ON ge.estudiante_id = e.id
            WHERE ge.grupo_id = ?
            ORDER BY ge.numero_lista ASC, e.nombre_completo ASC
        """, (curso['grupo_id'],))
        alumnos = [dict(a) for a in cur.fetchall()]

        u_ids = [u['id'] for u in unidades]
        tareas_por_u = {uid: [] for uid in u_ids}
        entregas_map = {}
        unidades_con_calif = set()

        if u_ids:
            ph_u = ','.join('?' for _ in u_ids)
            cur.execute(
                f"SELECT id, unidad_id, puntos_maximos FROM tareas WHERE unidad_id IN ({ph_u}) ORDER BY id ASC",
                u_ids
            )
            all_tareas = [dict(t) for t in cur.fetchall()]
            t_to_u = {}
            for t in all_tareas:
                tareas_por_u[t['unidad_id']].append(t)
                t_to_u[t['id']] = t['unidad_id']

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
                        unidades_con_calif.add(t_to_u[row['tarea_id']])

        sesiones_por_u = {uid: [] for uid in u_ids}
        asist_map = {}
        if u_ids:
            ph_u = ','.join('?' for _ in u_ids)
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

        unidades_meta = []
        for u in unidades:
            uid = u['id']
            t_list = tareas_por_u[uid]
            s_list = sesiones_por_u[uid]
            asist_pts = float(u['asistencia_puntos'] or 0.0)
            tiene_datos = (uid in unidades_con_calif) or (asist_pts > 0 and len(s_list) > 0)
            unidades_meta.append({
                'id': uid,
                'numero': u['numero'],
                'nombre': u['nombre'] or f"Unidad {u['numero']}",
                'total_tareas': len(t_list),
                'total_sesiones': len(s_list),
                'asistencia_puntos': asist_pts,
                'total_puntos_posibles': round(sum((t['puntos_maximos'] or 0) for t in t_list) + asist_pts, 2),
                'tiene_datos': tiene_datos,
            })

        alumnos_out = []
        for al in alumnos:
            est_id = al['estudiante_id']
            notas_unidades = {}
            for u in unidades:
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

                suma_exacta = round(suma, 2)
                total_int = int(Decimal(str(suma_exacta)).quantize(Decimal('1'), rounding=ROUND_HALF_UP))
                alerta_80 = bool(len(s_list) > 0 and asist_stats['alerta_80'])
                total_sd = 0 if alerta_80 else total_int

                notas_unidades[str(uid)] = {
                    'total': total_int,
                    'total_sd': total_sd,
                    'alerta_80': alerta_80,
                    'porcentaje_asistencia': asist_stats['porcentaje'],
                    'asistencias_equiv': asist_stats['asistencias'],
                    'sesiones_total': asist_stats['total_sesiones'],
                    'faltas': asist_stats['faltas'],
                    'retardos': asist_stats['retardos'],
                }

            alumnos_out.append({
                'estudiante_id': est_id,
                'numero_lista': al['numero_lista'],
                'matricula': al['matricula'],
                'nombre_completo': al['nombre_completo'],
                'unidades': notas_unidades,
            })

        self.send_json({
            'curso': dict(curso),
            'unidades': unidades_meta,
            'alumnos': alumnos_out,
        })

    # ------------------------------------------------------------------
    # MÓDULO DE ASISTENCIAS (IMPORTACIÓN EXCEL, PASE RÁPIDO Y PUNTAJE)
    # ------------------------------------------------------------------
    def handle_api_asistencias(self, unidad_id):
        conn = get_connection()
        cur = conn.cursor()

        cur.execute("""
            SELECT
                u.*,
                c.grupo_id,
                g.codigo as grupo_codigo,
                m.nombre as materia_nombre
            FROM unidades u
            JOIN cursos c ON u.curso_id = c.id
            JOIN grupos g ON c.grupo_id = g.id
            JOIN materias m ON c.materia_id = m.id
            WHERE u.id = ?
        """, (unidad_id,))
        unidad = cur.fetchone()
        if not unidad:
            conn.close()
            self.send_json({'error': 'Unidad no encontrada'}, status=404)
            return

        asist_puntos = float(unidad['asistencia_puntos'] or 0.0)
        asist_regla = unidad['asistencia_regla'] or 'proporcional'

        cur.execute(
            "SELECT id, etiqueta, fecha, orden FROM sesiones_asistencia WHERE unidad_id = ? ORDER BY orden ASC, id ASC",
            (unidad_id,)
        )
        sesiones = [dict(s) for s in cur.fetchall()]
        total_sesiones = len(sesiones)

        cur.execute("""
            SELECT e.id as estudiante_id, ge.numero_lista, e.matricula, e.nombre_completo
            FROM grupo_estudiantes ge
            JOIN estudiantes e ON ge.estudiante_id = e.id
            WHERE ge.grupo_id = ?
            ORDER BY ge.numero_lista ASC, e.nombre_completo ASC
        """, (unidad['grupo_id'],))
        alumnos = [dict(a) for a in cur.fetchall()]

        asist_map = {}
        if sesiones:
            s_ids = [s['id'] for s in sesiones]
            placeholders = ','.join('?' for _ in s_ids)
            cur.execute(f"""
                SELECT sesion_id, estudiante_id, estado
                FROM asistencias
                WHERE sesion_id IN ({placeholders})
            """, s_ids)
            for row in cur.fetchall():
                asist_map[(row['sesion_id'], row['estudiante_id'])] = row['estado']

        alumnos_out = []
        for al in alumnos:
            marcas = {}
            estados = []
            for s in sesiones:
                st = asist_map.get((s['id'], al['estudiante_id']), 'P')
                marcas[str(s['id'])] = st
                estados.append(st)
            stats = calcular_puntaje_asistencia(estados, total_sesiones, asist_puntos, asist_regla)
            alumnos_out.append({
                'estudiante_id': al['estudiante_id'],
                'numero_lista': al['numero_lista'],
                'matricula': al['matricula'],
                'nombre_completo': al['nombre_completo'],
                'marcas': marcas,
                'stats': stats,
            })

        conn.close()
        self.send_json({
            'unidad': {
                'id': unidad['id'],
                'numero': unidad['numero'],
                'nombre': unidad['nombre'],
                'materia_nombre': unidad['materia_nombre'],
                'grupo_codigo': unidad['grupo_codigo'],
                'asistencia_puntos': asist_puntos,
                'asistencia_regla': asist_regla,
            },
            'sesiones': sesiones,
            'alumnos': alumnos_out,
        })

    def handle_update_asistencia_config(self, unidad_id, body):
        puntos = float(body.get('asistencia_puntos', 0.0))
        regla = body.get('asistencia_regla', 'proporcional')
        if puntos < 0:
            self.send_json({'error': 'El puntaje de asistencia no puede ser negativo'}, status=400)
            return
        if regla not in ('proporcional', 'umbral_80'):
            regla = 'proporcional'

        conn = get_connection()
        cur = conn.cursor()
        cur.execute(
            "UPDATE unidades SET asistencia_puntos = ?, asistencia_regla = ? WHERE id = ?",
            (puntos, regla, unidad_id)
        )
        conn.commit()
        conn.close()
        self.send_json({'success': True, 'asistencia_puntos': puntos, 'asistencia_regla': regla})

    def handle_create_sesion(self, unidad_id, body):
        etiqueta = (body.get('etiqueta') or '').strip()
        fecha = (body.get('fecha') or '').strip()

        conn = get_connection()
        cur = conn.cursor()
        cur.execute("""
            SELECT u.id, c.grupo_id FROM unidades u
            JOIN cursos c ON u.curso_id = c.id
            WHERE u.id = ?
        """, (unidad_id,))
        u_row = cur.fetchone()
        if not u_row:
            conn.close()
            self.send_json({'error': 'Unidad no encontrada'}, status=404)
            return

        cur.execute("SELECT COALESCE(MAX(orden), 0) + 1 as nxt FROM sesiones_asistencia WHERE unidad_id = ?", (unidad_id,))
        orden = cur.fetchone()['nxt']
        if not etiqueta:
            etiqueta = f"Sesión {orden}"

        cur.execute(
            "INSERT INTO sesiones_asistencia (unidad_id, etiqueta, fecha, orden) VALUES (?, ?, ?, ?)",
            (unidad_id, etiqueta, fecha, orden)
        )
        sesion_id = cur.lastrowid

        # Por excepción: marcar a todos presentes ('P') por defecto
        cur.execute("SELECT estudiante_id FROM grupo_estudiantes WHERE grupo_id = ?", (u_row['grupo_id'],))
        for r in cur.fetchall():
            cur.execute(
                "INSERT OR IGNORE INTO asistencias (sesion_id, estudiante_id, estado) VALUES (?, ?, 'P')",
                (sesion_id, r['estudiante_id'])
            )

        conn.commit()
        conn.close()
        self.send_json({'success': True, 'sesion': {'id': sesion_id, 'etiqueta': etiqueta, 'fecha': fecha, 'orden': orden}}, status=201)

    def handle_delete_sesion(self, sesion_id):
        conn = get_connection()
        cur = conn.cursor()
        cur.execute("DELETE FROM sesiones_asistencia WHERE id = ?", (sesion_id,))
        conn.commit()
        conn.close()
        self.send_json({'success': True})

    def handle_marcar_asistencia(self, body):
        sesion_id = body.get('sesion_id')
        estudiante_id = body.get('estudiante_id')
        estado = (body.get('estado') or 'P').upper()
        if sesion_id is None or estudiante_id is None or estado not in ASISTENCIA_PESO:
            self.send_json({'error': 'Datos de asistencia inválidos'}, status=400)
            return

        conn = get_connection()
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO asistencias (sesion_id, estudiante_id, estado)
            VALUES (?, ?, ?)
            ON CONFLICT(sesion_id, estudiante_id) DO UPDATE SET estado = excluded.estado
        """, (int(sesion_id), int(estudiante_id), estado))
        conn.commit()
        conn.close()
        self.send_json({'success': True, 'sesion_id': int(sesion_id), 'estudiante_id': int(estudiante_id), 'estado': estado})

    def handle_faltas_rapidas(self, sesion_id, body):
        """
        Marca presentes ('P') a todos los alumnos del grupo en esa sesión,
        y marca con estado_falta (por defecto 'F') a los números de lista indicados.
        """
        numeros_raw = body.get('numeros', [])
        estado_falta = (body.get('estado_falta') or 'F').upper()
        if estado_falta not in ASISTENCIA_PESO:
            estado_falta = 'F'

        if isinstance(numeros_raw, str):
            nums_set = {int(n) for n in re.findall(r'\d+', numeros_raw)}
        else:
            nums_set = {int(n) for n in numeros_raw if str(n).isdigit()}

        conn = get_connection()
        cur = conn.cursor()
        cur.execute("""
            SELECT sa.id, c.grupo_id
            FROM sesiones_asistencia sa
            JOIN unidades u ON sa.unidad_id = u.id
            JOIN cursos c ON u.curso_id = c.id
            WHERE sa.id = ?
        """, (sesion_id,))
        row = cur.fetchone()
        if not row:
            conn.close()
            self.send_json({'error': 'Sesión no encontrada'}, status=404)
            return

        cur.execute("SELECT estudiante_id, numero_lista FROM grupo_estudiantes WHERE grupo_id = ?", (row['grupo_id'],))
        marcados = 0
        for al in cur.fetchall():
            st = estado_falta if (al['numero_lista'] in nums_set) else 'P'
            if st == estado_falta:
                marcados += 1
            cur.execute("""
                INSERT INTO asistencias (sesion_id, estudiante_id, estado)
                VALUES (?, ?, ?)
                ON CONFLICT(sesion_id, estudiante_id) DO UPDATE SET estado = excluded.estado
            """, (sesion_id, al['estudiante_id'], st))

        conn.commit()
        conn.close()
        self.send_json({'success': True, 'sesion_id': sesion_id, 'marcados': marcados})

    def handle_import_asistencia_excel(self, unidad_id):
        data = self._read_binary_body()
        with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as tmp:
            tmp.write(data)
            tmp_path = tmp.name
        try:
            report = importar_asistencia_excel_a_unidad(tmp_path, unidad_id, reemplazar=True)
        finally:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        self.send_json({'success': True, **report})

    def handle_import_asistencia_texto(self, unidad_id, body):
        texto = body.get('texto') or ''
        reemplazar = bool(body.get('reemplazar', True))
        agregar_faltantes = bool(body.get('agregar_faltantes', False))
        report = importar_asistencia_texto_a_unidad(
            texto,
            unidad_id,
            reemplazar=reemplazar,
            agregar_faltantes=agregar_faltantes,
        )
        self.send_json({'success': True, **report})

    # ------------------------------------------------------------------
    # IMPORTADOR DE EXÁMENES / CALIFICACIONES DE MOODLE (.ods/.xlsx/.csv)
    # ------------------------------------------------------------------
    def handle_moodle_preview(self, unidad_id):
        if not unidad_id:
            self.send_json({'error': 'unidad_id requerido'}, status=400)
            return
        data = self._read_binary_body()
        filename = unquote(self.headers.get('X-Filename', 'calificaciones.ods'))
        ext = os.path.splitext(filename)[1].lower() or '.ods'
        with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
            tmp.write(data)
            tmp_path = tmp.name
        try:
            preview = previsualizar_moodle_para_unidad(tmp_path, filename, unidad_id)
        finally:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        self.send_json({'success': True, **preview})

    def handle_importar_moodle(self, unidad_id, body):
        titulo = (body.get('titulo') or '').strip()
        if not titulo:
            self.send_json({'error': 'El título del examen/actividad es obligatorio'}, status=400)
            return
        tipo = body.get('tipo', 'examen')
        puntos_moodle = body.get('puntos_moodle', 100.0)
        puntos_destino = body.get('puntos_destino', puntos_moodle)
        marcar_guion_cero = bool(body.get('marcar_guion_cero', True))
        registros = body.get('registros') or []

        report = importar_moodle_confirmado(
            unidad_id=unidad_id,
            titulo=titulo,
            tipo=tipo,
            puntos_moodle=puntos_moodle,
            puntos_destino=puntos_destino,
            marcar_guion_cero=marcar_guion_cero,
            registros=registros,
        )
        self.send_json({'success': True, **report}, status=201)

    def handle_moodle_curso_preview(self, curso_id):
        if not curso_id:
            self.send_json({'error': 'curso_id requerido'}, status=400)
            return
        data = self._read_binary_body()
        filename = unquote(self.headers.get('X-Filename', 'calificaciones.ods'))
        ext = os.path.splitext(filename)[1].lower() or '.ods'
        with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
            tmp.write(data)
            tmp_path = tmp.name
        try:
            preview = previsualizar_curso_moodle(tmp_path, filename, curso_id)
        finally:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        self.send_json({'success': True, **preview})

    def handle_importar_curso_moodle(self, curso_id, body):
        unidades_plan = body.get('unidades') or []
        registros = body.get('registros') or []
        agregar_faltantes = bool(body.get('agregar_faltantes', True))
        marcar_guion_cero = bool(body.get('marcar_guion_cero', True))
        configurar_asistencia = bool(body.get('configurar_asistencia', False))
        actualizar_existentes = bool(body.get('actualizar_existentes', True))

        report = importar_curso_moodle_confirmado(
            curso_id=curso_id,
            unidades_plan=unidades_plan,
            registros=registros,
            agregar_faltantes=agregar_faltantes,
            marcar_guion_cero=marcar_guion_cero,
            configurar_asistencia=configurar_asistencia,
            actualizar_existentes=actualizar_existentes,
        )
        self.send_json({'success': True, **report}, status=201)

    # ------------------------------------------------------------------
    # EXPORTACIÓN OFICIAL ISO (PLANTILLA BASE EXCEL / PDF)
    # ------------------------------------------------------------------
    def handle_exportar_excel(self, unidad_id, body):
        fecha_inicio = body.get('fecha_inicio')
        fecha_fin = body.get('fecha_fin')
        fecha_entrega = body.get('fecha_entrega')
        sd_como_cero = bool(body.get('sd_como_cero', False))
        limitar_100 = bool(body.get('limitar_100', True))
        formato = (body.get('formato') or 'xlsx').lower()

        res = generar_excel_unidad(
            unidad_id=unidad_id,
            fecha_inicio=fecha_inicio,
            fecha_fin=fecha_fin,
            fecha_entrega=fecha_entrega,
            sd_como_cero=sd_como_cero,
            limitar_100=limitar_100,
        )
        xlsx_path = res['output_path']
        pdf_dir = None

        try:
            if formato == 'pdf':
                pdf_path, pdf_dir = convertir_xlsx_a_pdf(xlsx_path)
                out_filename = os.path.splitext(res['filename'])[0] + '.pdf'
                mime_type = 'application/pdf'
                with open(pdf_path, 'rb') as f:
                    file_bytes = f.read()
            else:
                out_filename = res['filename']
                mime_type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                with open(xlsx_path, 'rb') as f:
                    file_bytes = f.read()

            self.send_response(200)
            self.send_header('Content-Type', mime_type)
            self.send_header('Content-Length', str(len(file_bytes)))
            self.send_header('Content-Disposition', f'attachment; filename="{out_filename}"')
            self.send_header('X-Export-Filename', quote(out_filename))
            self.send_header('Cache-Control', 'no-store')
            self.end_headers()
            self.wfile.write(file_bytes)
        finally:
            if os.path.exists(xlsx_path):
                os.remove(xlsx_path)
            if pdf_dir and os.path.isdir(pdf_dir):
                shutil.rmtree(pdf_dir, ignore_errors=True)

    def handle_exportar_moodle_csv(self, unidad_id, body):
        tarea_id = body.get('tarea_id') or None
        dominio_email = body.get('dominio_email', 'escarcega.tecnm.mx')
        incluir_comentarios = bool(body.get('incluir_comentarios', True))
        escalar_100 = bool(body.get('escalar_100', False))
        incluir_total = bool(body.get('incluir_total', False))

        res = generar_csv_moodle(
            unidad_id=unidad_id,
            tarea_id=tarea_id,
            dominio_email=dominio_email,
            incluir_comentarios=incluir_comentarios,
            escalar_100=escalar_100,
            incluir_total=incluir_total,
        )
        csv_bytes = res['csv_bytes']
        out_filename = res['filename']

        self.send_response(200)
        self.send_header('Content-Type', 'text/csv; charset=utf-8')
        self.send_header('Content-Length', str(len(csv_bytes)))
        self.send_header('Content-Disposition', f'attachment; filename="{out_filename}"')
        self.send_header('X-Export-Filename', quote(out_filename))
        self.send_header('Cache-Control', 'no-store')
        self.end_headers()
        self.wfile.write(csv_bytes)

    def handle_exportar_sitse_csv(self, curso_id, body):
        clave = body.get('clave')
        materia = body.get('materia')
        grupo = body.get('grupo')
        total_unidades = body.get('total_unidades')
        primera_oport = body.get('primera_oport', 'SI')
        sd_como_cero = bool(body.get('sd_como_cero', False))
        limitar_100 = bool(body.get('limitar_100', True))
        preview_only = bool(body.get('preview', False))

        res = generar_csv_sitse(
            curso_id=curso_id,
            clave=clave,
            materia=materia,
            grupo=grupo,
            total_unidades=total_unidades,
            primera_oport=primera_oport,
            sd_como_cero=sd_como_cero,
            limitar_100=limitar_100,
        )

        if preview_only:
            lines = res['csv_bytes'].decode('utf-8').splitlines()
            self.send_json({
                'success': True,
                'filename': res['filename'],
                'total_alumnos': res['total_alumnos'],
                'total_unidades': res['total_unidades'],
                'preview_lines': lines[:10],
                'total_lines': len(lines),
            })
            return

        csv_bytes = res['csv_bytes']
        out_filename = res['filename']

        self.send_response(200)
        self.send_header('Content-Type', 'text/csv; charset=utf-8')
        self.send_header('Content-Length', str(len(csv_bytes)))
        self.send_header('Content-Disposition', f'attachment; filename="{out_filename}"')
        self.send_header('X-Export-Filename', quote(out_filename))
        self.send_header('Cache-Control', 'no-store')
        self.end_headers()
        self.wfile.write(csv_bytes)

    def handle_exportar_asistencia_sitse(self, curso_id, body):
        materia = body.get('materia')
        grupo = body.get('grupo')
        incluir_sesiones = bool(body.get('incluir_sesiones', True))
        orden_alfabetico = bool(body.get('orden_alfabetico', True))
        formato = (body.get('formato') or 'xlsx').lower().strip()
        preview_only = bool(body.get('preview', False))

        res = generar_asistencia_sitse(
            curso_id=curso_id,
            materia=materia,
            grupo=grupo,
            incluir_sesiones=incluir_sesiones,
            orden_alfabetico=orden_alfabetico,
            formato='csv' if preview_only else formato,
        )

        if preview_only:
            self.send_json({
                'success': True,
                'filename': res['filename'],
                'total_alumnos': res['total_alumnos'],
                'total_sesiones': res['total_sesiones'],
                'preview_lines': res['csv_preview_lines'],
                'total_lines': res['total_lines'],
            })
            return

        file_bytes = res['file_bytes']
        out_filename = res['filename']
        self.send_response(200)
        self.send_header('Content-Type', res['mime_type'])
        self.send_header('Content-Length', str(len(file_bytes)))
        self.send_header('Content-Disposition', f'attachment; filename="{out_filename}"')
        self.send_header('X-Export-Filename', quote(out_filename))
        self.send_header('Cache-Control', 'no-store')
        self.end_headers()
        self.wfile.write(file_bytes)


class ReusableThreadingHTTPServer(ThreadingHTTPServer):
    allow_reuse_address = True


def run_server(port=PORT):
    init_db()
    server_address = ('', port)
    httpd = ReusableThreadingHTTPServer(server_address, CalificadorHandler)
    print(f"ScrollGrade v2 iniciado en http://localhost:{port}")
    httpd.serve_forever()


if __name__ == '__main__':
    run_server()

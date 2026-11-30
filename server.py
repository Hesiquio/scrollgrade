import os
import json
import sqlite3
import mimetypes
from urllib.parse import urlparse, parse_qs
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from db import get_connection, BASE_DIR

PORT = 8085
STATIC_DIR = os.path.join(BASE_DIR, 'static')

class CalificadorHandler(BaseHTTPRequestHandler):
    def log_message(self, format, *args):
        # Reducir ruido de logs para imágenes
        if '/static/renders/' not in args[0]:
            super().log_message(format, *args)

    def send_json(self, data, status=200):
        body = json.dumps(data, ensure_ascii=False).encode('utf-8')
        self.send_response(status)
        self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
        self.send_header('Access-Control-Allow-Headers', 'Content-Type')
        self.end_headers()
        self.wfile.write(body)

    def do_HEAD(self):
        self.do_GET()

    def do_OPTIONS(self):
        self.send_response(200)
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
        self.send_header('Access-Control-Allow-Headers', 'Content-Type')
        self.end_headers()

    def do_GET(self):
        parsed = urlparse(self.path)
        path = parsed.path
        query = parse_qs(parsed.query)

        # API Endpoints
        if path == '/api/info':
            self.handle_api_info()
            return
        elif path == '/api/feed':
            tarea_id = query.get('tarea_id', [1])[0]
            self.handle_api_feed(int(tarea_id))
            return
        elif path == '/api/resumen_unidad':
            unidad_id = query.get('unidad_id', [1])[0]
            self.handle_api_resumen_unidad(int(unidad_id))
            return

        # Archivos estáticos y Single Page App
        if path == '/' or path == '/index.html':
            filepath = os.path.join(STATIC_DIR, 'index.html')
        elif path.startswith('/static/'):
            rel_path = path[len('/static/'):]
            filepath = os.path.join(STATIC_DIR, rel_path)
        else:
            filepath = os.path.join(STATIC_DIR, path.lstrip('/'))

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
                self.send_header('Cache-Control', 'public, max-age=3600')
                self.end_headers()
                self.wfile.write(content)
            except Exception as e:
                self.send_error(500, str(e))
        else:
            self.send_error(404, 'File not found')

    def do_POST(self):
        parsed = urlparse(self.path)
        path = parsed.path

        content_length = int(self.headers.get('Content-Length', 0))
        raw_body = self.rfile.read(content_length).decode('utf-8')
        try:
            body = json.loads(raw_body) if raw_body else {}
        except Exception:
            self.send_json({'error': 'JSON invalido'}, status=400)
            return

        if path == '/api/calificar':
            self.handle_api_calificar(body)
        elif path == '/api/docente':
            self.handle_api_guardar_docente(body)
        else:
            self.send_error(404)

    def handle_api_info(self):
        conn = get_connection()
        cur = conn.cursor()

        cur.execute("SELECT * FROM docentes LIMIT 1")
        docente = dict(cur.fetchone() or {'nombre': 'Hesiquio Zarate Landa', 'institucion': 'ITSE'})

        cur.execute("SELECT * FROM materias ORDER BY id ASC")
        materias = [dict(r) for r in cur.fetchall()]

        cur.execute("SELECT * FROM grupos ORDER BY id ASC")
        grupos = [dict(r) for r in cur.fetchall()]

        cur.execute("SELECT * FROM unidades ORDER BY numero ASC")
        unidades = [dict(r) for r in cur.fetchall()]

        cur.execute("SELECT * FROM tareas ORDER BY id ASC")
        tareas = [dict(r) for r in cur.fetchall()]

        conn.close()
        self.send_json({
            'docente': docente,
            'materias': materias,
            'grupos': grupos,
            'unidades': unidades,
            'tareas': tareas
        })

    def handle_api_guardar_docente(self, body):
        nombre = body.get('nombre', '').strip()
        institucion = body.get('institucion', '').strip()
        if not nombre:
            self.send_json({'error': 'El nombre es obligatorio'}, status=400)
            return

        conn = get_connection()
        cur = conn.cursor()
        cur.execute("SELECT id FROM docentes LIMIT 1")
        row = cur.fetchone()
        if row:
            cur.execute("UPDATE docentes SET nombre = ?, institucion = ? WHERE id = ?", (nombre, institucion, row['id']))
        else:
            cur.execute("INSERT INTO docentes (nombre, institucion) VALUES (?, ?)", (nombre, institucion))
        conn.commit()
        conn.close()
        self.send_json({'success': True, 'nombre': nombre, 'institucion': institucion})

    def handle_api_feed(self, tarea_id):
        conn = get_connection()
        cur = conn.cursor()

        # Datos de la tarea
        cur.execute("""
            SELECT t.*, u.grupo_id, u.numero as unidad_numero, g.codigo as grupo_codigo, m.nombre as materia_nombre
            FROM tareas t
            JOIN unidades u ON t.unidad_id = u.id
            JOIN grupos g ON u.grupo_id = g.id
            JOIN materias m ON g.materia_id = m.id
            WHERE t.id = ?
        """, (tarea_id,))
        tarea = cur.fetchone()
        if not tarea:
            conn.close()
            self.send_json({'error': 'Tarea no encontrada'}, status=404)
            return

        tarea_dict = dict(tarea)

        # Estudiantes y entregas ordenados por número de lista
        cur.execute("""
            SELECT 
                e.id as estudiante_id,
                ge.numero_lista,
                e.matricula,
                e.nombre_completo,
                COALESCE(ent.id, 0) as entrega_id,
                ent.pdf_filename,
                ent.total_paginas,
                ent.calificacion,
                ent.observaciones,
                ent.estado,
                ent.fecha_calificacion
            FROM grupo_estudiantes ge
            JOIN estudiantes e ON ge.estudiante_id = e.id
            LEFT JOIN entregas ent ON ent.estudiante_id = e.id AND ent.tarea_id = ?
            WHERE ge.grupo_id = ?
            ORDER BY ge.numero_lista ASC
        """, (tarea_id, tarea['grupo_id']))

        estudiantes = []
        calificados_count = 0
        entregados_count = 0

        for r in cur.fetchall():
            item = dict(r)
            est_id = item['estudiante_id']
            tot_p = item['total_paginas'] or 0

            # URLs de las imágenes de las páginas
            pages = []
            if tot_p > 0 and item['estado'] != 'no_entrego':
                pages = [f'/static/renders/tarea_{tarea_id}/est_{est_id}/page_{p:03d}.png' for p in range(1, tot_p + 1)]
                entregados_count += 1
            elif item['estado'] == 'no_entrego':
                item['calificacion'] = 0.0

            if item['calificacion'] is not None and item['estado'] == 'calificado':
                calificados_count += 1

            item['pages'] = pages
            estudiantes.append(item)

        conn.close()
        self.send_json({
            'tarea': tarea_dict,
            'total_alumnos': len(estudiantes),
            'entregados': entregados_count,
            'calificados': calificados_count,
            'estudiantes': estudiantes
        })

    def handle_api_calificar(self, body):
        tarea_id = body.get('tarea_id')
        estudiante_id = body.get('estudiante_id')
        calificacion = body.get('calificacion')
        observaciones = body.get('observaciones', '').strip()

        if tarea_id is None or estudiante_id is None:
            self.send_json({'error': 'Datos insuficientes'}, status=400)
            return

        try:
            calif_val = float(calificacion) if calificacion is not None and calificacion != '' else None
        except ValueError:
            self.send_json({'error': 'Calificación numérica inválida'}, status=400)
            return

        conn = get_connection()
        cur = conn.cursor()

        nuevo_estado = 'calificado' if calif_val is not None else 'pendiente'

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

        # Unidad y grupo
        cur.execute("""
            SELECT u.*, g.codigo as grupo_codigo, m.nombre as materia_nombre
            FROM unidades u
            JOIN grupos g ON u.grupo_id = g.id
            JOIN materias m ON g.materia_id = m.id
            WHERE u.id = ?
        """, (unidad_id,))
        unidad = cur.fetchone()
        if not unidad:
            conn.close()
            self.send_json({'error': 'Unidad no encontrada'}, status=404)
            return

        # Tareas de esta unidad
        cur.execute("SELECT id, titulo, puntos_maximos FROM tareas WHERE unidad_id = ? ORDER BY id ASC", (unidad_id,))
        tareas = [dict(t) for t in cur.fetchall()]

        # Alumnos y calificaciones
        cur.execute("""
            SELECT e.id as estudiante_id, ge.numero_lista, e.matricula, e.nombre_completo
            FROM grupo_estudiantes ge
            JOIN estudiantes e ON ge.estudiante_id = e.id
            WHERE ge.grupo_id = ?
            ORDER BY ge.numero_lista ASC
        """, (unidad['grupo_id'],))
        alumnos = [dict(a) for a in cur.fetchall()]

        # Obtener notas para cada tarea
        resumen_alumnos = []
        for al in alumnos:
            notas = {}
            suma_unidad = 0.0
            todas_calificadas = True
            for t in tareas:
                cur.execute("""
                    SELECT calificacion, estado, observaciones 
                    FROM entregas 
                    WHERE tarea_id = ? AND estudiante_id = ?
                """, (t['id'], al['estudiante_id']))
                row_e = cur.fetchone()
                calif = row_e['calificacion'] if row_e else None
                obs = row_e['observaciones'] if row_e else ''
                estado = row_e['estado'] if row_e else 'pendiente'
                notas[t['id']] = {
                    'calificacion': calif,
                    'estado': estado,
                    'observaciones': obs
                }
                if calif is not None:
                    suma_unidad += calif
                else:
                    todas_calificadas = False

            resumen_alumnos.append({
                'numero_lista': al['numero_lista'],
                'matricula': al['matricula'],
                'nombre_completo': al['nombre_completo'],
                'notas': notas,
                'suma_unidad': round(suma_unidad, 2),
                'completo': todas_calificadas
            })

        conn.close()
        self.send_json({
            'unidad': dict(unidad),
            'tareas': tareas,
            'alumnos': resumen_alumnos
        })

def run_server(port=PORT):
    server_address = ('', port)
    httpd = ThreadingHTTPServer(server_address, CalificadorHandler)
    print(f"Servidor de Calificación iniciado en http://localhost:{port}")
    httpd.serve_forever()

if __name__ == '__main__':
    run_server()

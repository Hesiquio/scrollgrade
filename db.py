import os
import shutil
import sqlite3
import hashlib
import secrets

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, 'calificaciones.db')


def get_connection():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def hash_password(password: str) -> str:
    if not password:
        return ''
    salt = secrets.token_hex(16)
    dk = hashlib.pbkdf2_hmac('sha256', password.encode('utf-8'), salt.encode('utf-8'), 120000)
    return f"pbkdf2_sha256${salt}${dk.hex()}"


def verify_password(password: str, stored_hash: str) -> bool:
    if not stored_hash:
        return True
    try:
        algo, salt, expected_hex = stored_hash.split('$', 2)
        if algo != 'pbkdf2_sha256':
            return False
        dk = hashlib.pbkdf2_hmac('sha256', (password or '').encode('utf-8'), salt.encode('utf-8'), 120000)
        return secrets.compare_digest(dk.hex(), expected_hex)
    except Exception:
        return False


def _table_exists(cur, table_name: str) -> bool:
    cur.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (table_name,))
    return cur.fetchone() is not None


def _get_columns(cur, table_name: str) -> set:
    cur.execute(f"PRAGMA table_info({table_name})")
    return {row['name'] for row in cur.fetchall()}


def _create_fresh_schema(cur):
    cur.executescript('''
    CREATE TABLE IF NOT EXISTS docentes (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        nombre TEXT NOT NULL,
        usuario TEXT UNIQUE,
        email TEXT,
        institucion TEXT DEFAULT 'ITSE',
        password_hash TEXT DEFAULT '',
        rol TEXT DEFAULT 'docente', -- 'admin', 'docente'
        activo INTEGER DEFAULT 1,
        fecha_creacion DATETIME DEFAULT CURRENT_TIMESTAMP
    );

    CREATE TABLE IF NOT EXISTS sesiones (
        token TEXT PRIMARY KEY,
        docente_id INTEGER NOT NULL REFERENCES docentes(id) ON DELETE CASCADE,
        fecha_creacion DATETIME DEFAULT CURRENT_TIMESTAMP
    );

    CREATE TABLE IF NOT EXISTS materias (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        codigo TEXT,
        nombre TEXT NOT NULL UNIQUE
    );

    CREATE TABLE IF NOT EXISTS grupos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        codigo TEXT NOT NULL,
        periodo TEXT DEFAULT '',
        carrera TEXT DEFAULT '',
        UNIQUE(codigo, periodo)
    );

    CREATE TABLE IF NOT EXISTS cursos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        docente_id INTEGER NOT NULL REFERENCES docentes(id) ON DELETE CASCADE,
        materia_id INTEGER NOT NULL REFERENCES materias(id) ON DELETE CASCADE,
        grupo_id INTEGER NOT NULL REFERENCES grupos(id) ON DELETE CASCADE,
        periodo TEXT DEFAULT '',
        fecha_creacion DATETIME DEFAULT CURRENT_TIMESTAMP,
        UNIQUE(docente_id, materia_id, grupo_id, periodo)
    );

    CREATE TABLE IF NOT EXISTS estudiantes (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        matricula TEXT UNIQUE NOT NULL,
        nombre_completo TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS grupo_estudiantes (
        grupo_id INTEGER NOT NULL REFERENCES grupos(id) ON DELETE CASCADE,
        estudiante_id INTEGER NOT NULL REFERENCES estudiantes(id) ON DELETE CASCADE,
        numero_lista INTEGER,
        PRIMARY KEY (grupo_id, estudiante_id)
    );

    CREATE TABLE IF NOT EXISTS unidades (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        curso_id INTEGER NOT NULL REFERENCES cursos(id) ON DELETE CASCADE,
        numero INTEGER NOT NULL,
        nombre TEXT,
        asistencia_puntos REAL DEFAULT 0.0,
        asistencia_regla TEXT DEFAULT 'proporcional', -- 'proporcional', 'umbral_80'
        fecha_inicio TEXT DEFAULT '',
        fecha_fin TEXT DEFAULT '',
        fecha_entrega TEXT DEFAULT '',
        UNIQUE(curso_id, numero)
    );

    CREATE TABLE IF NOT EXISTS sesiones_asistencia (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        unidad_id INTEGER NOT NULL REFERENCES unidades(id) ON DELETE CASCADE,
        etiqueta TEXT NOT NULL,
        fecha TEXT DEFAULT '',
        orden INTEGER DEFAULT 1
    );

    CREATE TABLE IF NOT EXISTS asistencias (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        sesion_id INTEGER NOT NULL REFERENCES sesiones_asistencia(id) ON DELETE CASCADE,
        estudiante_id INTEGER NOT NULL REFERENCES estudiantes(id) ON DELETE CASCADE,
        estado TEXT NOT NULL DEFAULT 'P', -- 'P' (· Presente), 'F' (/ Falta), 'R' (Retardo), 'J' (Justificada)
        UNIQUE(sesion_id, estudiante_id)
    );

    CREATE TABLE IF NOT EXISTS tareas (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        unidad_id INTEGER NOT NULL REFERENCES unidades(id) ON DELETE CASCADE,
        titulo TEXT NOT NULL,
        descripcion TEXT DEFAULT '',
        tipo TEXT DEFAULT 'tarea', -- 'tarea', 'examen'
        ponderacion REAL DEFAULT 100.0,
        puntos_maximos REAL DEFAULT 100.0,
        fecha_creacion DATETIME DEFAULT CURRENT_TIMESTAMP
    );

    CREATE TABLE IF NOT EXISTS entregas (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        tarea_id INTEGER NOT NULL REFERENCES tareas(id) ON DELETE CASCADE,
        estudiante_id INTEGER NOT NULL REFERENCES estudiantes(id) ON DELETE CASCADE,
        moodle_folder TEXT,
        pdf_filename TEXT,
        total_paginas INTEGER DEFAULT 0,
        calificacion REAL,
        observaciones TEXT,
        fecha_calificacion DATETIME,
        estado TEXT DEFAULT 'pendiente', -- 'pendiente', 'calificado', 'no_entrego'
        fecha_subida TEXT DEFAULT '',
        fecha_subida_origen TEXT DEFAULT '', -- 'moodle_zip', 'pdf_meta'
        pdf_hash TEXT DEFAULT '',
        pdf_autor TEXT DEFAULT '',
        UNIQUE(tarea_id, estudiante_id)
    );
    ''')


def _migrate_v1_to_v2():
    """
    Migra de manera segura el esquema v1 (donde grupos estaba atado a materia_id y unidades a grupo_id)
    al esquema v2 (grupos independientes + tabla cursos que une docente + materia + grupo + periodo).
    Conserva 100% de alumnos, entregas, calificaciones y renders existentes.
    """
    backup_path = DB_PATH + '.bak_v1'
    if os.path.exists(DB_PATH) and not os.path.exists(backup_path):
        shutil.copy2(DB_PATH, backup_path)
        print(f"Respaldo v1 creado en {backup_path}")

    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = OFF")
    cur = conn.cursor()

    try:
        # 1. Actualizar tabla docentes
        doc_cols = _get_columns(cur, 'docentes')
        if 'usuario' not in doc_cols:
            cur.execute("ALTER TABLE docentes ADD COLUMN usuario TEXT")
        if 'password_hash' not in doc_cols:
            cur.execute("ALTER TABLE docentes ADD COLUMN password_hash TEXT DEFAULT ''")
        if 'rol' not in doc_cols:
            cur.execute("ALTER TABLE docentes ADD COLUMN rol TEXT DEFAULT 'docente'")
        if 'activo' not in doc_cols:
            cur.execute("ALTER TABLE docentes ADD COLUMN activo INTEGER DEFAULT 1")
        if 'fecha_creacion' not in doc_cols:
            cur.execute("ALTER TABLE docentes ADD COLUMN fecha_creacion DATETIME")

        cur.execute("SELECT id, nombre, usuario FROM docentes ORDER BY id ASC")
        docentes = cur.fetchall()
        default_docente_id = docentes[0]['id'] if docentes else 1
        for idx, d in enumerate(docentes):
            uname = d['usuario']
            if not uname:
                first_word = (d['nombre'] or f'docente{d["id"]}').split()[0].lower()
                uname = ''.join(ch for ch in first_word if ch.isalnum()) or f'docente{d["id"]}'
            role = 'admin' if idx == 0 else 'docente'
            cur.execute(
                "UPDATE docentes SET usuario = ?, rol = ?, activo = COALESCE(activo, 1), fecha_creacion = COALESCE(fecha_creacion, CURRENT_TIMESTAMP) WHERE id = ?",
                (uname, role, d['id'])
            )
        cur.execute("CREATE UNIQUE INDEX IF NOT EXISTS idx_docentes_usuario ON docentes(usuario)")

        # 2. Tabla sesiones
        cur.execute('''
            CREATE TABLE IF NOT EXISTS sesiones (
                token TEXT PRIMARY KEY,
                docente_id INTEGER NOT NULL REFERENCES docentes(id) ON DELETE CASCADE,
                fecha_creacion DATETIME DEFAULT CURRENT_TIMESTAMP
            )
        ''')

        # 3. Tabla cursos + reconstruir grupos sin materia_id
        cur.execute('''
            CREATE TABLE IF NOT EXISTS cursos (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                docente_id INTEGER NOT NULL REFERENCES docentes(id) ON DELETE CASCADE,
                materia_id INTEGER NOT NULL REFERENCES materias(id) ON DELETE CASCADE,
                grupo_id INTEGER NOT NULL REFERENCES grupos(id) ON DELETE CASCADE,
                periodo TEXT DEFAULT '',
                fecha_creacion DATETIME DEFAULT CURRENT_TIMESTAMP,
                UNIQUE(docente_id, materia_id, grupo_id, periodo)
            )
        ''')

        cur.execute("SELECT id, materia_id, codigo, COALESCE(periodo, '') as periodo FROM grupos ORDER BY id ASC")
        old_grupos = cur.fetchall()

        cur.execute('''
            CREATE TABLE grupos_new (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                codigo TEXT NOT NULL,
                periodo TEXT DEFAULT '',
                carrera TEXT DEFAULT '',
                UNIQUE(codigo, periodo)
            )
        ''')

        # Mapear grupos existentes (mantenemos mismos IDs para no romper grupo_estudiantes ni cursos)
        seen_grupo_key = {}
        old_grupo_to_new_grupo = {}
        old_grupo_to_curso = {}

        for g in old_grupos:
            key = (g['codigo'].strip(), g['periodo'].strip())
            if key not in seen_grupo_key:
                cur.execute(
                    "INSERT INTO grupos_new (id, codigo, periodo, carrera) VALUES (?, ?, ?, '')",
                    (g['id'], g['codigo'].strip(), g['periodo'].strip())
                )
                seen_grupo_key[key] = g['id']
            new_gid = seen_grupo_key[key]
            old_grupo_to_new_grupo[g['id']] = new_gid

            # Crear curso conservando el ID original del grupo para que unidades.curso_id coincida 1:1
            cur.execute(
                "INSERT INTO cursos (id, docente_id, materia_id, grupo_id, periodo) VALUES (?, ?, ?, ?, ?)",
                (g['id'], default_docente_id, g['materia_id'], new_gid, g['periodo'].strip())
            )
            old_grupo_to_curso[g['id']] = g['id']

        # Re-vincular grupo_estudiantes si hubo deduplicacion
        for old_gid, new_gid in old_grupo_to_new_grupo.items():
            if old_gid != new_gid:
                cur.execute(
                    "UPDATE OR IGNORE grupo_estudiantes SET grupo_id = ? WHERE grupo_id = ?",
                    (new_gid, old_gid)
                )
                cur.execute("DELETE FROM grupo_estudiantes WHERE grupo_id = ?", (old_gid,))

        # 4. Reconstruir unidades usando curso_id
        cur.execute('''
            CREATE TABLE unidades_new (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                curso_id INTEGER NOT NULL REFERENCES cursos(id) ON DELETE CASCADE,
                numero INTEGER NOT NULL,
                nombre TEXT,
                UNIQUE(curso_id, numero)
            )
        ''')
        cur.execute("SELECT id, grupo_id, numero, nombre FROM unidades")
        for u in cur.fetchall():
            curso_id = old_grupo_to_curso.get(u['grupo_id'], u['grupo_id'])
            cur.execute(
                "INSERT INTO unidades_new (id, curso_id, numero, nombre) VALUES (?, ?, ?, ?)",
                (u['id'], curso_id, u['numero'], u['nombre'])
            )

        cur.execute("DROP TABLE unidades")
        cur.execute("ALTER TABLE unidades_new RENAME TO unidades")
        cur.execute("DROP TABLE grupos")
        cur.execute("ALTER TABLE grupos_new RENAME TO grupos")

        # 5. Agregar columna descripcion a tareas si no existe
        tarea_cols = _get_columns(cur, 'tareas')
        if 'descripcion' not in tarea_cols:
            cur.execute("ALTER TABLE tareas ADD COLUMN descripcion TEXT DEFAULT ''")

        # Verificar integridad referencial
        cur.execute("PRAGMA foreign_key_check")
        fk_errors = cur.fetchall()
        if fk_errors:
            raise RuntimeError(f"Errores de integridad referencial tras migración: {fk_errors}")

        conn.commit()
        print("Migración de base de datos v1 -> v2 completada exitosamente.")
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.execute("PRAGMA foreign_keys = ON")
        conn.close()


def init_db():
    conn = get_connection()
    cur = conn.cursor()

    has_grupos = _table_exists(cur, 'grupos')
    needs_v1_migration = False
    if has_grupos:
        grupo_cols = _get_columns(cur, 'grupos')
        if 'materia_id' in grupo_cols:
            needs_v1_migration = True
    conn.close()

    if needs_v1_migration:
        _migrate_v1_to_v2()

    conn = get_connection()
    cur = conn.cursor()
    _create_fresh_schema(cur)

    # Migración incremental v2.1 / v2.3: columnas de asistencia y fechas oficiales en unidades
    uni_cols = _get_columns(cur, 'unidades')
    if 'asistencia_puntos' not in uni_cols:
        cur.execute("ALTER TABLE unidades ADD COLUMN asistencia_puntos REAL DEFAULT 0.0")
    if 'asistencia_regla' not in uni_cols:
        cur.execute("ALTER TABLE unidades ADD COLUMN asistencia_regla TEXT DEFAULT 'proporcional'")
    if 'fecha_inicio' not in uni_cols:
        cur.execute("ALTER TABLE unidades ADD COLUMN fecha_inicio TEXT DEFAULT ''")
    if 'fecha_fin' not in uni_cols:
        cur.execute("ALTER TABLE unidades ADD COLUMN fecha_fin TEXT DEFAULT ''")
    if 'fecha_entrega' not in uni_cols:
        cur.execute("ALTER TABLE unidades ADD COLUMN fecha_entrega TEXT DEFAULT ''")

    # Migración incremental v2.2: columna tipo ('tarea' | 'examen') en tareas
    tarea_cols = _get_columns(cur, 'tareas')
    if 'tipo' not in tarea_cols:
        cur.execute("ALTER TABLE tareas ADD COLUMN tipo TEXT DEFAULT 'tarea'")

    # Migración incremental v2.4: metadatos de entrega (fecha de subida, hash SHA-256, autor PDF)
    ent_cols = _get_columns(cur, 'entregas')
    if 'fecha_subida' not in ent_cols:
        cur.execute("ALTER TABLE entregas ADD COLUMN fecha_subida TEXT DEFAULT ''")
    if 'fecha_subida_origen' not in ent_cols:
        cur.execute("ALTER TABLE entregas ADD COLUMN fecha_subida_origen TEXT DEFAULT ''")
    if 'pdf_hash' not in ent_cols:
        cur.execute("ALTER TABLE entregas ADD COLUMN pdf_hash TEXT DEFAULT ''")
    if 'pdf_autor' not in ent_cols:
        cur.execute("ALTER TABLE entregas ADD COLUMN pdf_autor TEXT DEFAULT ''")

    # Asegurar que exista al menos un docente administrador
    cur.execute("SELECT COUNT(*) as count FROM docentes")
    if cur.fetchone()['count'] == 0:
        cur.execute(
            "INSERT INTO docentes (nombre, usuario, institucion, rol, activo) VALUES (?, ?, ?, 'admin', 1)",
            ('Hesiquio Zarate Landa', 'hesiquio', 'Instituto Tecnológico Superior de Escárcega (ITSE)')
        )
    else:
        cur.execute("SELECT COUNT(*) as count FROM docentes WHERE rol = 'admin'")
        if cur.fetchone()['count'] == 0:
            cur.execute("UPDATE docentes SET rol = 'admin' WHERE id = (SELECT MIN(id) FROM docentes)")

    conn.commit()
    conn.close()


if __name__ == '__main__':
    init_db()
    print("Database ready at", DB_PATH)

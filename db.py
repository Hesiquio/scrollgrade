import sqlite3
import os

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, 'calificaciones.db')

def get_connection():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn

def init_db():
    conn = get_connection()
    cur = conn.cursor()
    
    cur.executescript('''
    CREATE TABLE IF NOT EXISTS docentes (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        nombre TEXT NOT NULL,
        email TEXT,
        institucion TEXT DEFAULT 'ITSE'
    );

    CREATE TABLE IF NOT EXISTS materias (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        codigo TEXT,
        nombre TEXT NOT NULL UNIQUE
    );

    CREATE TABLE IF NOT EXISTS grupos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        materia_id INTEGER NOT NULL REFERENCES materias(id) ON DELETE CASCADE,
        codigo TEXT NOT NULL,
        periodo TEXT,
        UNIQUE(materia_id, codigo)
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
        grupo_id INTEGER NOT NULL REFERENCES grupos(id) ON DELETE CASCADE,
        numero INTEGER NOT NULL,
        nombre TEXT,
        UNIQUE(grupo_id, numero)
    );

    CREATE TABLE IF NOT EXISTS tareas (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        unidad_id INTEGER NOT NULL REFERENCES unidades(id) ON DELETE CASCADE,
        titulo TEXT NOT NULL,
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
        UNIQUE(tarea_id, estudiante_id)
    );
    ''')
    
    # Initialize default Docente if empty
    cur.execute("SELECT COUNT(*) as count FROM docentes")
    if cur.fetchone()['count'] == 0:
        cur.execute("INSERT INTO docentes (nombre, institucion) VALUES (?, ?)", 
                    ('Hesiquio Zarate Landa', 'Instituto Tecnológico Superior de Escárcega (ITSE)'))
        
    conn.commit()
    conn.close()

if __name__ == '__main__':
    init_db()
    print("Database initialized successfully at", DB_PATH)
